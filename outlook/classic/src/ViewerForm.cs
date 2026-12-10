using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace EInvoiceViewer.OutlookClassic {
    public sealed class ViewerForm : Form {
        private readonly WebView2 web = new WebView2();
        private readonly ComboBox invoices = new ComboBox();
        private readonly ComboBox files = new ComboBox();
        private readonly Button print = new Button { Text="Rechnung drucken", AutoSize=true, Enabled=false };
        private readonly Button open = new Button { Text="PDF öffnen / Anhang speichern", AutoSize=true, Enabled=false };
        private readonly Label status = new Label {AutoSize=true, MaximumSize=new Size(1000,0)};
        private readonly string stylesheet;
        private readonly string session = Path.Combine(Path.GetTempPath(),"e-invoiceviewer-outlook",Guid.NewGuid().ToString("N"));
        private ulong navigationId;
        private string expectedDocumentUri;
        private string invoiceStatus;
        private bool validInvoice;
        private bool ready;
        public ViewerForm(IList<Invoice> data,string xsl) {
            stylesheet=xsl;
            Text="E-Rechnungsviewer für Outlook";
            WindowBranding.Apply(this);
            Width=1060; Height=850;
            Font=new Font("Segoe UI",9);
            FlowLayoutPanel toolbar=new FlowLayoutPanel {Dock=DockStyle.Top,AutoSize=true,Padding=new Padding(8),WrapContents=true};
            invoices.DropDownStyle=ComboBoxStyle.DropDownList; invoices.Width=360;
            files.DropDownStyle=ComboBoxStyle.DropDownList; files.Width=250;
            toolbar.Controls.AddRange(new Control[]{invoices,print,files,open,status});
            web.Dock=DockStyle.Fill;
            web.CreationProperties=new CoreWebView2CreationProperties {
                UserDataFolder=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"e-InvoiceViewer","Outlook","WebView2"),
                IsInPrivateModeEnabled=true
            };
            Controls.Add(web); Controls.Add(toolbar);
            invoices.DataSource=data;
            invoices.SelectedIndexChanged+=delegate { if (ready) ShowInvoice(); };
            files.SelectedIndexChanged+=delegate {open.Enabled=files.SelectedItem!=null;};
            print.Click+=delegate {
                try { if (ready && print.Enabled) web.CoreWebView2.ShowPrintUI(CoreWebView2PrintDialogKind.Browser); }
                catch {MessageBox.Show(this,"Druck konnte nicht gestartet werden.","Drucken");}
            };
            open.Click+=delegate {SaveOrOpen();};
            Shown+=async delegate {
                try {
                    await web.EnsureCoreWebView2Async();
                    if (IsDisposed) return;
                    web.CoreWebView2.Settings.IsScriptEnabled=false;
                    web.CoreWebView2.Settings.AreHostObjectsAllowed=false;
                    web.CoreWebView2.Settings.IsWebMessageEnabled=false;
                    web.CoreWebView2.Settings.IsGeneralAutofillEnabled=false;
                    web.CoreWebView2.Settings.IsPasswordAutosaveEnabled=false;
                    web.CoreWebView2.NavigationStarting+=(s,e)=>{
                        if(e.Uri!="about:blank" && !String.Equals(e.Uri,expectedDocumentUri,StringComparison.Ordinal)) {
                            e.Cancel=true;
                            status.Text="Vorschau: Nicht erlaubte Navigation blockiert.";
                        } else {navigationId=e.NavigationId;print.Enabled=false;}
                    };
                    web.CoreWebView2.NavigationCompleted+=(s,e)=>{
                        if(IsDisposed || e.NavigationId!=navigationId) return;
                        print.Enabled=validInvoice && e.IsSuccess;
                        status.Text=e.IsSuccess ? invoiceStatus :
                            "Vorschau konnte nicht geladen werden ("+e.WebErrorStatus+"). Anhänge bleiben verfügbar.";
                    };
                    web.CoreWebView2.NewWindowRequested+=(s,e)=>{e.Handled=true;};
                    web.CoreWebView2.DownloadStarting+=(s,e)=>{e.Cancel=true;};
                    web.CoreWebView2.PermissionRequested+=(s,e)=>{e.State=CoreWebView2PermissionState.Deny;};
                    ready=true; ShowInvoice();
                } catch(Exception error) {
                    status.Text="Vorschau nicht verfügbar ("+error.GetType().Name+"). Bitte Microsoft Edge WebView2 Runtime prüfen.";
                }
            };
            FormClosed+=delegate {
                validInvoice=false;
                web.Dispose();
                // Delete only files created in this exact session; do not recurse.
                try { if(Directory.Exists(session)) {foreach(string file in Directory.GetFiles(session)) File.Delete(file); Directory.Delete(session);} }
                catch(IOException) {} catch(UnauthorizedAccessException) {}
            };
        }
        private void ShowInvoice() {
            validInvoice=false;
            expectedDocumentUri=null;
            print.Enabled=false; open.Enabled=false; files.DataSource=null;
            Invoice invoice=invoices.SelectedItem as Invoice;
            if(invoice==null) return;
            status.Text="Lokale Darstellung. Herkunft, Signatur und fachliche Gültigkeit wurden nicht geprüft.";
            if(invoice.OriginalPdf!=null) status.Text="Strukturierte CII-Daten. Das Original-PDF ist unten separat verfügbar; Abweichungen werden nicht automatisch abgeglichen.";
            try {
                string html=InvoiceEngine.Render(invoice,stylesheet);
                try {files.DataSource=InvoiceEngine.Embedded(invoice);}
                catch {status.Text+=" Einige Anhänge sind nicht lesbar oder zu groß.";}
                validInvoice=true;
                invoiceStatus=status.Text;
                NavigateHtml(html);
            } catch(Exception error) {
                Diagnostics.Write("render failed",error);
                validInvoice=false;
                invoiceStatus="Die Rechnung konnte nicht dargestellt werden.";
                NavigateHtml("<html><body>Rechnung kann nicht angezeigt werden.</body></html>");
                status.Text=invoiceStatus; files.DataSource=null; open.Enabled=false;
            }
        }
        private void NavigateHtml(string html) {
            // Some WebView2 versions expose in-memory HTML as a data URL.
            // Authorize exactly our current generated document, never arbitrary data URLs.
            expectedDocumentUri="data:text/html;charset=utf-8;base64,"+Convert.ToBase64String(Encoding.UTF8.GetBytes(html));
            web.CoreWebView2.Navigate(expectedDocumentUri);
        }
        private void SaveOrOpen() {
            EmbeddedFile attachment=files.SelectedItem as EmbeddedFile;
            if(attachment==null) return;
            try {
                if(attachment.Pdf) {
                    if(MessageBox.Show(this,"Datei im externen PDF-Programm öffnen? Anhänge aus E-Mails können unsicher sein.","PDF öffnen",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes) return;
                    Directory.CreateDirectory(session);
                    string path=Path.Combine(session,Guid.NewGuid().ToString("N")+".pdf");
                    File.WriteAllBytes(path,attachment.Bytes);
                    Process.Start(new ProcessStartInfo(path){UseShellExecute=true});
                } else using(SaveFileDialog dialog=new SaveFileDialog {FileName=attachment.Name,Filter="Alle Dateien|*.*",OverwritePrompt=true}) {
                    if(dialog.ShowDialog(this)==DialogResult.OK) File.WriteAllBytes(dialog.FileName,attachment.Bytes);
                }
            } catch {MessageBox.Show(this,"Der Anhang konnte nicht geöffnet oder gespeichert werden.","Anhang");}
        }
    }
}
