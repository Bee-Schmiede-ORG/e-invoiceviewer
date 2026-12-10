using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using Microsoft.Win32;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace EInvoiceViewer.OutlookClassic {
    public sealed class ViewerForm : Form {
        private readonly WebView2 web = new WebView2();
        private readonly SplitContainer comparePane=new SplitContainer {Dock=DockStyle.Fill};
        private readonly PictureBox pdfImage=new PictureBox {Dock=DockStyle.Fill,SizeMode=PictureBoxSizeMode.Zoom,BackColor=Color.WhiteSmoke,TabStop=false,AccessibleName="Original-PDF als Bild"};
        private readonly Label pdfPageInfo=new Label {AutoSize=true,Margin=new Padding(8,7,8,0)};
        private readonly Button pdfPrevious=new Button {Text="Zurück",AutoSize=true,Enabled=false};
        private readonly Button pdfNext=new Button {Text="Weiter",AutoSize=true,Enabled=false};
        private readonly Button compare=new Button {Text="Original-PDF gegenüberstellen",AutoSize=true,Enabled=false};
        private int comparisonGeneration,pdfPage,pdfPages;
        private bool pdfBusy,pdfClosePending,pdfComparisonRequested;
        private bool validationRunning;
        private readonly Button validate=new Button {Text="Rechnung prüfen",AutoSize=true};
        private readonly Label validationState=new Label {Text="Validierung: nicht geprüft",AutoSize=true};
        private readonly ComboBox invoices = new ComboBox();
        private readonly Button previousInvoice=new Button {Text="Vorherige Rechnung",AutoSize=true,Enabled=false};
        private readonly Button nextInvoice=new Button {Text="Nächste Rechnung",AutoSize=true,Enabled=false};
        private readonly ComboBox files = new ComboBox();
        private readonly Button print = new Button { Text="Rechnung drucken", AutoSize=true, Enabled=false };
        private readonly Button saveOriginal = new Button { Text="Original speichern", AutoSize=true, Enabled=false };
        private readonly Button open = new Button { Text="PDF öffnen / Anhang speichern", AutoSize=true, Enabled=false };
        private readonly Label status = new Label {AutoSize=true, MaximumSize=new Size(1000,0)};
        private readonly string stylesheet;
        private readonly string session = Path.Combine(Path.GetTempPath(),"e-invoiceviewer-outlook",Guid.NewGuid().ToString("N"));
        private ulong navigationId;
        private string expectedDocumentUri;
        private string invoiceStatus;
        private bool validInvoice;
        private bool ready;
        private bool checking;
        private bool checkedThisSession;
        internal Guid? OutlookStatusToken {get;set;}
        internal bool ValidateOnOpen {get;set;}
        internal bool PromptForValidationSelection {get;set;}
        private DateTime lastFetch;
        private ReleaseItem cached;
        private readonly Button update=new Button {Text="Nach Updates suchen",AutoSize=true};
        private readonly CheckBox automatic=new CheckBox {Text="Täglich nach Updates suchen",AutoSize=true};

        public ViewerForm(IList<Invoice> data,string xsl) {
            stylesheet=xsl;
            Text=ProductInfo.Title+" "+ProductInfo.Version;
            WindowBranding.Apply(this);
            Width=1060; Height=850;
            Font=new Font("Segoe UI",9);
            FlowLayoutPanel toolbar=new FlowLayoutPanel {Dock=DockStyle.Top,AutoSize=true,Padding=new Padding(8),WrapContents=true};
            invoices.DropDownStyle=ComboBoxStyle.DropDownList; invoices.Width=360;
            files.DropDownStyle=ComboBoxStyle.DropDownList; files.Width=250;
            var help=new Button {Text="Hilfe",AutoSize=true};
            help.Click+=delegate {ShowHelp();};
            toolbar.Controls.AddRange(new Control[]{previousInvoice,invoices,nextInvoice,print,saveOriginal,files,open,compare,validate,validationState,update,automatic,help,status});
            using(var settings=Registry.CurrentUser.OpenSubKey(ProductInfo.Settings))
                automatic.Checked=settings!=null && (int)settings.GetValue("UpdateOptIn",0)==1;
            automatic.CheckedChanged+=delegate {
                try {using(var key=Registry.CurrentUser.CreateSubKey(ProductInfo.Settings)) key.SetValue("UpdateOptIn",automatic.Checked?1:0);}
                catch(Exception error) {Diagnostics.Write("update preference failed",error);}
            };
            update.Click+=async delegate {await CheckUpdates(true);};
            Shown+=async delegate {if(automatic.Checked) await CheckUpdates(false);};
            web.Dock=DockStyle.Fill;
            web.CreationProperties=new CoreWebView2CreationProperties {
                UserDataFolder=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"e-InvoiceViewer","Outlook","WebView2"),
                IsInPrivateModeEnabled=true
            };
            var pdfToolbar=new FlowLayoutPanel {Dock=DockStyle.Bottom,AutoSize=true,WrapContents=true};
            pdfToolbar.Controls.AddRange(new Control[]{pdfPrevious,pdfNext,pdfPageInfo});
            comparePane.Panel1.Controls.Add(pdfImage);
            comparePane.Panel1.Controls.Add(pdfToolbar);
            comparePane.Panel1.Controls.Add(new Label {Text="Original-PDF (Bildvorschau, kein automatischer Abgleich)",
                AutoSize=false,Dock=DockStyle.Top,Height=36});
            comparePane.Panel2.Controls.Add(web);
            var structuredLabel=new Label {Text="Strukturierte Rechnungsdaten",Dock=DockStyle.Top,Height=30,Visible=false};
            comparePane.Panel2.Controls.Add(structuredLabel);
            comparePane.Panel1.VisibleChanged+=delegate {structuredLabel.Visible=!comparePane.Panel1Collapsed;};
            comparePane.Panel1Collapsed=true;
            Controls.Add(comparePane); Controls.Add(toolbar);
            invoices.DataSource=data;
            UpdateOriginalButton();
            invoices.SelectedIndexChanged+=async delegate {
                UpdateOriginalButton(); ResetComparison(); validationState.Text="Validierung: nicht geprüft";
                UpdateInvoiceNavigation();
                if(ready) ShowInvoice();
                if(pdfComparisonRequested && !pdfBusy) await ShowPdfPage(0);
            };
            previousInvoice.Click+=delegate {if(invoices.SelectedIndex>0) invoices.SelectedIndex--;};
            nextInvoice.Click+=delegate {if(invoices.SelectedIndex+1<invoices.Items.Count) invoices.SelectedIndex++;};
            UpdateInvoiceNavigation();
            ResetComparison();
            compare.Click+=async delegate {
                pdfComparisonRequested=comparePane.Panel1Collapsed;
                if(!pdfComparisonRequested) {ResetComparison();return;}
                await ShowPdfPage(0);
            };
            pdfPrevious.Click+=async delegate {await ShowPdfPage(pdfPage-1);};
            pdfNext.Click+=async delegate {await ShowPdfPage(pdfPage+1);};
            validate.Click+=async delegate {await ValidateSelected();};
            Shown+=delegate {
                if(PromptForValidationSelection) {
                    validationState.Text="Bitte gewünschten Rechnungsanhang auswählen und „Rechnung prüfen“ klicken.";
                    validate.Focus();
                } else if(ValidateOnOpen) {
                    // Show the Viewer first. Reuse its same deliberate validation entry point.
                    BeginInvoke(new Action(()=>{if(!IsDisposed) validate.PerformClick();}));
                }
            };
            saveOriginal.Click+=delegate { SaveSelectedOriginal(); };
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
            FormClosing+=(sender,args)=>{
                if(pdfBusy && args.CloseReason==CloseReason.UserClosing) {pdfClosePending=true;args.Cancel=true;}
            };
            FormClosed+=delegate {
                SetPdfImage(null);
                validInvoice=false;
                web.Dispose();
                // Delete only files created in this exact session; do not recurse.
                try { if(Directory.Exists(session)) {foreach(string file in Directory.GetFiles(session)) File.Delete(file); Directory.Delete(session);} }
                catch(IOException) {} catch(UnauthorizedAccessException) {}
            };
        }
        private async System.Threading.Tasks.Task CheckUpdates(bool manual) {
            if(checking) return;
            checking=true;update.Enabled=false;
            try {
                if(!manual) {
                    using(var key=Registry.CurrentUser.CreateSubKey(ProductInfo.Settings)) {
                        DateTime previous;
                        if(DateTime.TryParse(Convert.ToString(key.GetValue("UpdateLastUtc","")),null,System.Globalization.DateTimeStyles.RoundtripKind,out previous) &&
                           previous.ToUniversalTime().AddHours(24)>DateTime.UtcNow) return;
                        key.SetValue("UpdateLastUtc",DateTime.UtcNow.ToString("o"));
                    }
                }
                if(!checkedThisSession || lastFetch.AddMinutes(5)<=DateTime.UtcNow) {
                    cached=await ReleaseUpdates.Check();
                    checkedThisSession=true;lastFetch=DateTime.UtcNow;
                }
                if(IsDisposed || (!manual && !automatic.Checked)) return;
                if(cached==null) {
                    if(manual) MessageBox.Show(this,"Keine neuere passende Version gefunden. Installiert: "+ProductInfo.Version,"Updates");
                    return;
                }
                var choice=OfferUpdate(this,cached);
                if(choice==DialogResult.OK) {
                    Process.Start(new ProcessStartInfo(cached.Url){UseShellExecute=true});
                } else if(choice==DialogResult.Yes) {
                    string prevStatus=status.Text;
                    status.Text="Lade Update "+cached.Version+" herunter und prüfe SHA-256...";
                    try {
                        string setupPath=await ReleaseUpdates.DownloadVerifiedSetupAsync(cached);
                        if(IsDisposed) return;
                        LaunchUpdateAfterOutlookExit(setupPath);
                        MessageBox.Show(this,
                            "Das Update auf Version "+cached.Version+" wurde heruntergeladen und per SHA-256 geprüft.\r\n\r\nBitte schließen Sie jetzt Outlook – die Installation startet danach automatisch.",
                            "Update bereit",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    } finally {
                        if(!IsDisposed) status.Text=prevStatus;
                    }
                }
            } catch(Exception error) {
                Diagnostics.Write("update check failed",error);
                if(manual && !IsDisposed) MessageBox.Show(this,"Updateprüfung oder Download nicht möglich: "+error.Message,"Updates");
            } finally {checking=false;if(!IsDisposed) update.Enabled=true;}
        }
        internal static int RunStandaloneUpdateCheck() {
            try {
                ReleaseItem release=ReleaseUpdates.Check().GetAwaiter().GetResult();
                if(release==null) {
                    MessageBox.Show("Keine neuere passende Version gefunden. Installiert: "+ProductInfo.Version,"Updates",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return 0;
                }
                var choice=OfferUpdate(null,release);
                if(choice==DialogResult.OK) {
                    Process.Start(new ProcessStartInfo(release.Url){UseShellExecute=true});
                } else if(choice==DialogResult.Yes) {
                    string setupPath=ReleaseUpdates.DownloadVerifiedSetupAsync(release).GetAwaiter().GetResult();
                    LaunchUpdateAfterOutlookExit(setupPath);
                    MessageBox.Show("Das Update auf Version "+release.Version+" wurde heruntergeladen und per SHA-256 geprüft.\r\n\r\nBitte schließen Sie jetzt Outlook – die Installation startet danach automatisch.",
                        "Update bereit",MessageBoxButtons.OK,MessageBoxIcon.Information);
                }
                return 0;
            } catch(Exception error) {
                Diagnostics.Write("standalone update check failed",error);
                MessageBox.Show("Updateprüfung oder Download nicht möglich: "+error.Message,"Updates",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                return 1;
            }
        }
        private static void LaunchUpdateAfterOutlookExit(string setupPath) {
            string escaped=setupPath.Replace("'","''");
            string script="$end=(Get-Date).AddMinutes(10); while((Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) -and (Get-Date) -lt $end){ Start-Sleep -Seconds 1 }; Start-Sleep -Seconds 1; Start-Process -FilePath '"+escaped+"'";
            string encoded=Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(script));
            Process.Start(new ProcessStartInfo {
                FileName="powershell.exe",
                Arguments="-NoProfile -WindowStyle Hidden -EncodedCommand "+encoded,
                CreateNoWindow=true,
                UseShellExecute=false
            });
        }
        private static DialogResult OfferUpdate(IWin32Window owner,ReleaseItem release) {
            using(var dialog=new Form {Text="Update verfügbar", Width=565, Height=295,
                StartPosition=owner!=null ? FormStartPosition.CenterParent : FormStartPosition.CenterScreen,
                FormBorderStyle=FormBorderStyle.FixedDialog, MinimizeBox=false, MaximizeBox=false}) {
                var layout=new TableLayoutPanel {Dock=DockStyle.Fill, Padding=new Padding(12), ColumnCount=1, RowCount=3};
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.Controls.Add(new Label {AutoSize=true,Text="Installiert: "+ProductInfo.Version+"  ·  Verfügbar: "+release.Version},0,0);
                layout.Controls.Add(new TextBox {Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill,
                    Text=ReleaseUpdates.PlainNotes(release.Notes)},0,1);
                var buttons=new FlowLayoutPanel {AutoSize=true,Dock=DockStyle.Fill};
                var installNow=new Button {Text="Jetzt installieren",AutoSize=true,DialogResult=DialogResult.Yes};
                var openPage=new Button {Text="Release-Seite öffnen",AutoSize=true,DialogResult=DialogResult.OK};
                var later=new Button {Text="Später",AutoSize=true,DialogResult=DialogResult.Cancel};
                buttons.Controls.Add(installNow);buttons.Controls.Add(openPage);buttons.Controls.Add(later);
                layout.Controls.Add(buttons,0,2);
                dialog.AcceptButton=installNow;
                dialog.CancelButton=later;
                dialog.Controls.Add(layout);
                dialog.Shown+=delegate {installNow.Select();};
                return owner!=null ? dialog.ShowDialog(owner) : dialog.ShowDialog();
            }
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
        private void UpdateInvoiceNavigation() {
            previousInvoice.Enabled=invoices.SelectedIndex>0;
            nextInvoice.Enabled=invoices.SelectedIndex>=0 && invoices.SelectedIndex+1<invoices.Items.Count;
        }
        private void SetPdfImage(Image image) {
            Image old=pdfImage.Image;
            pdfImage.Image=image;
            if(old!=null) old.Dispose();
        }
        private void ResetComparison() {
            comparisonGeneration++;
            comparePane.Panel1Collapsed=true;
            SetPdfImage(null);
            pdfPage=0;pdfPages=0;pdfPageInfo.Text="";
            pdfPrevious.Enabled=false;pdfNext.Enabled=false;
            compare.Enabled=!pdfBusy && (invoices.SelectedItem as Invoice)?.OriginalPdf!=null;
            compare.Text="Original-PDF gegenüberstellen";
        }
        private async System.Threading.Tasks.Task ShowPdfPage(int index) {
            var invoice=invoices.SelectedItem as Invoice;
            if(pdfBusy || index<0 || invoice?.OriginalPdf==null || (pdfPages>0 && index>=pdfPages)) return;
            int request=comparisonGeneration;
            pdfBusy=true;compare.Enabled=false;pdfPrevious.Enabled=false;pdfNext.Enabled=false;
            bool first=comparePane.Panel1Collapsed;
            comparePane.Panel1Collapsed=false;
            if(first && comparePane.Width>=160) comparePane.SplitterDistance=comparePane.Width/2;
            compare.Text="PDF-Vorschau ausblenden";
            pdfPageInfo.Text="PDF-Seite wird geladen …";
            Bitmap result=null;
            try {
                int pages=0;
                result=await System.Threading.Tasks.Task.Run(()=>PdfRaster.ReadPage(invoice.OriginalPdf,index,out pages));
                if(IsDisposed || request!=comparisonGeneration || pdfClosePending) return;
                SetPdfImage(result);result=null;
                pdfPage=index;pdfPages=pages;
                pdfPageInfo.Text="Seite "+(pdfPage+1)+" von "+pdfPages;
            } catch(Exception error) {
                Diagnostics.Write("PDF raster preview failed",error);
                if(!IsDisposed && request==comparisonGeneration) {
                    if(pdfImage.Image!=null) pdfPageInfo.Text="Seite "+(pdfPage+1)+" von "+pdfPages;
                    else pdfPageInfo.Text="Bildvorschau nicht verfügbar.";
                    if(!pdfClosePending) MessageBox.Show(this,"Die PDF-Seite konnte nicht dargestellt werden. Die XML-Ansicht bleibt verfügbar. Das Original kann separat geöffnet werden.","PDF-Vorschau");
                }
            } finally {
                if(result!=null) result.Dispose();
                pdfBusy=false;
                if(!IsDisposed) {
                    if(pdfClosePending) Close();
                    else {
                        compare.Enabled=(invoices.SelectedItem as Invoice)?.OriginalPdf!=null;
                        pdfPrevious.Enabled=pdfPage>0;
                        pdfNext.Enabled=pdfPages>0 && pdfPage<pdfPages-1;
                        // Follow the latest selection only; no concurrent workers or stale page result.
                        if(request!=comparisonGeneration && pdfComparisonRequested && compare.Enabled) {
                            int nextRequest=comparisonGeneration;
                            BeginInvoke(new Action(async ()=>{
                                if(!IsDisposed && nextRequest==comparisonGeneration && pdfComparisonRequested && comparePane.Panel1Collapsed)
                                    await ShowPdfPage(0);
                            }));
                        }
                    }
                }
            }
        }
        private async System.Threading.Tasks.Task ValidateSelected() {
            if(validationRunning) return;
            var invoice=invoices.SelectedItem as Invoice;
            if(invoice==null) return;
            if(!GermanInvoice.IsSupported(invoice.Document.DocumentElement) ||
               (invoice.OriginalPdf==null && !invoice.Name.EndsWith(".xml",StringComparison.OrdinalIgnoreCase))) {
                validationState.Text="Validierung: technisch nicht prüfbar";
                MessageBox.Show(this,"Die optionale Regelprüfung unterstützt XRechnung-XML und Hybrid-PDF, keine Legacy- oder CMS-Dateien.","Rechnung prüfen");
                return;
            }
            validationRunning=true;validate.Enabled=false;validationState.Text="Validierung läuft lokal …";
            try {
                CheckReport report=await System.Threading.Tasks.Task.Run(()=>invoice.OriginalPdf!=null
                    ? HybridValidation.Check(invoice.OriginalPdf)
                    : InvoiceValidation.Run(invoice.OriginalBytes,false,invoice.Document));
                if(IsDisposed || !ReferenceEquals(invoices.SelectedItem,invoice)) return;
                OutlookCheckStatus.Publish(OutlookStatusToken, report.Status==CheckStatus.Valid ? (HybridXmlResult.IsRestrictedReport(report) ? OutlookCheckStatus.Restricted : OutlookCheckStatus.Valid) :
                    report.Status==CheckStatus.Invalid ? OutlookCheckStatus.Invalid :
                    report.Status==CheckStatus.Technical ? OutlookCheckStatus.Technical : OutlookCheckStatus.NotChecked, invoice.OriginalBytes);
                validationState.Text="Validierung: "+report.Summary;
                ValidationReportDialog.Show(this,report,invoice);
            } catch(Exception error) {
                Diagnostics.Write("validation request failed",error);
                if(!IsDisposed && ReferenceEquals(invoices.SelectedItem,invoice)) validationState.Text="Validierung: technisch nicht prüfbar";
            } finally {validationRunning=false;if(!IsDisposed) validate.Enabled=true;}
        }
        private void ShowHelp() {
            using(var dialog=new Form {Text="Hilfe · "+ProductInfo.Title,Width=680,Height=510,StartPosition=FormStartPosition.CenterParent}) {
                var instructions=new StringBuilder("Rechnung anzeigen, drucken oder unverändert speichern. Keine Archivierung.\r\n\r\n");
                foreach(string file in new[]{"INSTALLATION-DE.md","VALIDIERUNG-DE.md"}) {
                    try {
                        string path=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,file);
                        if(File.Exists(path)) instructions.AppendLine(File.ReadAllText(path)).AppendLine();
                    } catch(Exception error) {Diagnostics.Write("help unavailable",error);}
                }
                dialog.Controls.Add(new TextBox {Text=instructions.ToString(),ReadOnly=true,Multiline=true,ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill});
                dialog.ShowDialog(this);
            }
        }
        private void UpdateOriginalButton() {
            Invoice selected = invoices.SelectedItem as Invoice;
            saveOriginal.Enabled = selected != null && selected.OriginalBytes != null;
        }
        private void SaveSelectedOriginal() {
            Invoice selected = invoices.SelectedItem as Invoice;
            if (selected == null || selected.OriginalBytes == null) return;
            try {
                using (SaveFileDialog dialog = new SaveFileDialog {
                    Title="Originalrechnung speichern (keine Überschreibung)",
                    FileName=InvoiceEngine.SafeName(selected.Name),
                    Filter="Originaldatei|*.*", AddExtension=false, OverwritePrompt=false,
                    CheckPathExists=true, ValidateNames=true, RestoreDirectory=true
                }) {
                    if (dialog.ShowDialog(this) != DialogResult.OK) return;
                    InvoiceEngine.SaveOriginal(selected, dialog.FileName);
                    MessageBox.Show(this,"Originaldatei unverändert gespeichert. Dies ist keine Archivierung.","Original speichern");
                }
            } catch (IOException) {
                MessageBox.Show(this,"Datei konnte nicht gespeichert werden. Prüfen Sie den Zielordner und wählen Sie bei einer vorhandenen Datei einen anderen Namen.","Original speichern");
            } catch (UnauthorizedAccessException) {
                MessageBox.Show(this,"Keine Schreibberechtigung am gewählten Ziel.","Original speichern");
            } catch (ArgumentException) {
                MessageBox.Show(this,"Ungültiger Dateiname oder Speicherort.","Original speichern");
            }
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
