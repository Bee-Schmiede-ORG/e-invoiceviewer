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
        private readonly Panel pdfScroll=new Panel {Dock=DockStyle.Fill,AutoScroll=true,BackColor=Color.WhiteSmoke};
        private readonly PictureBox pdfImage=new PictureBox {Dock=DockStyle.Fill,SizeMode=PictureBoxSizeMode.Zoom,BackColor=Color.WhiteSmoke,TabStop=false,AccessibleName="Original-PDF als Bild"};
        private readonly Label pdfPageInfo=new Label {AutoSize=true,Margin=new Padding(8,7,8,0)};
        private readonly Button pdfPrevious=new Button {Text="Zurück",AutoSize=true,Enabled=false};
        private readonly Button pdfNext=new Button {Text="Weiter",AutoSize=true,Enabled=false};
        private readonly Button zoomFit=new Button {Text="Einpassen",AutoSize=true,Enabled=false};
        private readonly Button zoomOut=new Button {Text="−",AutoSize=true,Enabled=false,AccessibleName="Verkleinern"};
        private readonly Button zoomIn=new Button {Text="+",AutoSize=true,Enabled=false,AccessibleName="Vergrößern"};
        private readonly Label zoomInfo=new Label {AutoSize=true,Text="Einpassen",Margin=new Padding(6,7,6,0)};
        private static readonly int[] ZoomLevels={75,100,125,150,200};
        private int zoomIndex=-1;
        private readonly Button compare=new Button {Text="Original-PDF gegenüberstellen",AutoSize=true,Enabled=false};
        private int comparisonGeneration,pdfPage,pdfPages;
        private bool pdfBusy,pdfClosePending,pdfComparisonRequested,reloadingData;
        private bool validationRunning;
        private readonly Button validate=new Button {Text="Rechnung prüfen",AutoSize=true};
        private readonly Button showReport=new Button {Text="Prüfbericht",AutoSize=true,Enabled=false};
        private readonly Label validationState=new Label {Text="Validierung: nicht geprüft",AutoSize=true,Margin=new Padding(0,0,16,0)};
        private readonly ComboBox invoices = new ComboBox();
        private readonly Button previousInvoice=new Button {Text="Zurück",AutoSize=true,Enabled=false};
        private readonly Button nextInvoice=new Button {Text="Weiter",AutoSize=true,Enabled=false};
        private readonly ComboBox files = new ComboBox();
        private readonly Button print = new Button { Text="Rechnung drucken", AutoSize=true, Enabled=false };
        private readonly Button saveOriginal = new Button { Text="Original speichern", AutoSize=true, Enabled=false };
        private const string StorageKey=@"Software\BEE-SCHMIEDE\E-Rechnung\Ablage";
        private readonly Button attachmentList=new Button {Text="Anhangsübersicht",AutoSize=true};
        private readonly Button openFile=new Button {Text="Datei öffnen …",AutoSize=true};
        private readonly Button more=new Button {Text="Mehr ▾",AutoSize=true};
        private readonly ContextMenuStrip moreMenu=new ContextMenuStrip();
        private readonly ToolStripMenuItem copyPaymentItem=new ToolStripMenuItem("Zahlungsdaten kopieren");
        private readonly ToolStripMenuItem storageItem=new ToolStripMenuItem("Ablage einstellen");
        private readonly ToolStripMenuItem updateItem=new ToolStripMenuItem("Nach Updates suchen");
        private readonly ToolStripMenuItem helpItem=new ToolStripMenuItem("Hilfe");
        private readonly Button open = new Button { Text="PDF öffnen / Anhang speichern", AutoSize=true, Enabled=false };
        private readonly Label status = new Label {AutoSize=true, MaximumSize=new Size(1000,0)};
        private IList<Invoice> currentData;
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

        public ViewerForm(IList<Invoice> data,string xsl) {
            stylesheet=xsl;
            currentData=data;
            Text=ProductInfo.Title+" "+ProductInfo.Version;
            WindowBranding.Apply(this);
            Width=1060; Height=850;
            Font=new Font("Segoe UI",9);
            AllowDrop=true;
            FlowLayoutPanel toolbar=new FlowLayoutPanel {Dock=DockStyle.Top,AutoSize=true,Padding=new Padding(8,6,8,6),WrapContents=true,BackColor=WindowBranding.Surface};
            invoices.DropDownStyle=ComboBoxStyle.DropDownList; invoices.Width=245;
            files.DropDownStyle=ComboBoxStyle.DropDownList; files.Width=170;
            files.Visible=false; open.Visible=false;
            moreMenu.Items.AddRange(new ToolStripItem[]{copyPaymentItem,storageItem,updateItem,new ToolStripSeparator(),helpItem});
            copyPaymentItem.Click+=delegate {CopySelectedPayment();};
            storageItem.Click+=delegate {ShowStorageSettings();};
            updateItem.Click+=async delegate {await CheckUpdates();};
            helpItem.Click+=delegate {ShowHelp();};
            more.Click+=delegate {moreMenu.Show(more,new Point(0,more.Height));};
            openFile.Click+=delegate {OpenLocalDialog();};
            showReport.Click+=delegate {
                var selected=invoices.SelectedItem as Invoice;
                if(selected?.LastReport!=null) ValidationReportDialog.Show(this,selected.LastReport,selected);
            };
            toolbar.Controls.AddRange(new Control[]{attachmentList,previousInvoice,invoices,nextInvoice,validate,showReport,saveOriginal,print,compare,openFile,files,open,more});
            foreach(Control item in toolbar.Controls) {
                var button=item as Button;
                if(button!=null) WindowBranding.StyleButton(button,ReferenceEquals(button,validate));
            }
            var statusBorder=new Panel {Dock=DockStyle.Top,Height=1,BackColor=WindowBranding.Line};
            var statusFlow=new FlowLayoutPanel {Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Padding=new Padding(10,5,10,5),BackColor=WindowBranding.Surface};
            statusFlow.Controls.AddRange(new Control[]{validationState,status});
            var statusBar=new Panel {Dock=DockStyle.Bottom,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,BackColor=WindowBranding.Surface};
            statusBar.Controls.Add(statusFlow);
            statusBar.Controls.Add(statusBorder);
            statusBar.SizeChanged+=delegate {
                int w=Math.Max(200,statusBar.ClientSize.Width-24);
                status.MaximumSize=new Size(w,0);
            };
            attachmentList.Click+=delegate {ShowAttachmentList(currentData);};
            DragEnter+=(s,e)=> {
                if(e.Data.GetDataPresent(DataFormats.FileDrop)) {
                    var dropped=e.Data.GetData(DataFormats.FileDrop) as string[];
                    if(dropped!=null && Array.Exists(dropped,IsSupportedLocalFile)) {e.Effect=DragDropEffects.Copy;return;}
                }
                e.Effect=DragDropEffects.None;
            };
            DragDrop+=(s,e)=> {
                var dropped=e.Data.GetData(DataFormats.FileDrop) as string[];
                if(dropped!=null) LoadReplacementFiles(dropped);
            };
            web.Dock=DockStyle.Fill;
            web.CreationProperties=new CoreWebView2CreationProperties {
                UserDataFolder=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"e-InvoiceViewer","Outlook","WebView2"),
                IsInPrivateModeEnabled=true
            };
            var pdfToolbar=new FlowLayoutPanel {Dock=DockStyle.Bottom,AutoSize=true,WrapContents=true};
            pdfToolbar.Controls.AddRange(new Control[]{pdfPrevious,pdfNext,pdfPageInfo,zoomFit,zoomOut,zoomInfo,zoomIn});
            foreach(Control item in pdfToolbar.Controls) {
                var button=item as Button;
                if(button!=null) WindowBranding.StyleButton(button);
            }
            zoomFit.Click+=delegate {zoomIndex=-1;ApplyPdfZoom();};
            zoomOut.Click+=delegate {
                if(zoomIndex<0) zoomIndex=1;
                else if(zoomIndex>0) zoomIndex--;
                ApplyPdfZoom();
            };
            zoomIn.Click+=delegate {
                if(zoomIndex<0) zoomIndex=1;
                else if(zoomIndex<ZoomLevels.Length-1) zoomIndex++;
                ApplyPdfZoom();
            };
            pdfScroll.Controls.Add(pdfImage);
            comparePane.Panel1.Controls.Add(pdfScroll);
            comparePane.Panel1.Controls.Add(pdfToolbar);
            comparePane.Panel1.Controls.Add(new Label {Text="Original-PDF (Bildvorschau, kein automatischer Abgleich)",
                AutoSize=false,Dock=DockStyle.Top,Height=36});
            comparePane.Panel2.Controls.Add(web);
            var structuredLabel=new Label {Text="Strukturierte Rechnungsdaten",Dock=DockStyle.Top,Height=30,Visible=false};
            comparePane.Panel2.Controls.Add(structuredLabel);
            comparePane.Panel1.VisibleChanged+=delegate {structuredLabel.Visible=!comparePane.Panel1Collapsed;};
            comparePane.Panel1Collapsed=true;
            Controls.Add(comparePane); Controls.Add(toolbar); Controls.Add(statusBar);
            invoices.DataSource=data;
            UpdateOriginalButton();
            invoices.SelectedIndexChanged+=async delegate {
                if(reloadingData) return;
                UpdateOriginalButton(); ResetComparison();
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
                moreMenu.Dispose();
                web.Dispose();
                // Delete only files created in this exact session; do not recurse.
                try { if(Directory.Exists(session)) {foreach(string file in Directory.GetFiles(session)) File.Delete(file); Directory.Delete(session);} }
                catch(IOException) {} catch(UnauthorizedAccessException) {}
            };
        }
        private async System.Threading.Tasks.Task CheckUpdates() {
            if(checking) return;
            checking=true;updateItem.Enabled=false;
            try {
                if(!checkedThisSession || lastFetch.AddMinutes(5)<=DateTime.UtcNow) {
                    cached=await ReleaseUpdates.Check();
                    checkedThisSession=true;lastFetch=DateTime.UtcNow;
                }
                if(IsDisposed) return;
                if(cached==null) {
                    MessageBox.Show(this,"Keine neuere passende Version gefunden. Installiert: "+ProductInfo.Version,"Updates · "+ProductInfo.Title);
                    return;
                }
                var choice=OfferUpdate(this,cached);
                if(choice==DialogResult.OK) {
                    Process.Start(new ProcessStartInfo(cached.Url){UseShellExecute=true});
                } else if(choice==DialogResult.Yes) {
                    string prevStatus=status.Text;
                    status.Text="Lade Update "+cached.Version+" herunter und prüfe SHA-256...";
                    string setupPath=null;
                    try {
                        setupPath=await ReleaseUpdates.DownloadVerifiedSetupAsync(cached);
                        if(IsDisposed) return;
                        LaunchUpdateAfterOutlookExit(setupPath);
                        setupPath=null;
                        MessageBox.Show(this,
                            "Das Update auf Version "+cached.Version+" wurde heruntergeladen und per SHA-256 geprüft.\r\n\r\nBitte schließen Sie jetzt Outlook – die Installation startet danach automatisch.",
                            "Update bereit · "+ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Information);
                    } finally {
                        ReleaseUpdates.CleanupDownload(setupPath);
                        if(!IsDisposed) status.Text=prevStatus;
                    }
                }
            } catch(Exception error) {
                Diagnostics.Write("update check failed",error);
                if(!IsDisposed) MessageBox.Show(this,"Updateprüfung oder Download nicht möglich: "+error.Message,"Updates · "+ProductInfo.Title);
            } finally {checking=false;if(!IsDisposed) updateItem.Enabled=true;}
        }
        internal static int RunStandaloneUpdateCheck() {
            try {
                ReleaseItem release=ReleaseUpdates.Check().GetAwaiter().GetResult();
                if(release==null) {
                    MessageBox.Show("Keine neuere passende Version gefunden. Installiert: "+ProductInfo.Version,"Updates · "+ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return 0;
                }
                var choice=OfferUpdate(null,release);
                if(choice==DialogResult.OK) {
                    Process.Start(new ProcessStartInfo(release.Url){UseShellExecute=true});
                } else if(choice==DialogResult.Yes) {
                    string setupPath=ReleaseUpdates.DownloadVerifiedSetupAsync(release).GetAwaiter().GetResult();
                    try { LaunchUpdateAfterOutlookExit(setupPath); }
                    catch { ReleaseUpdates.CleanupDownload(setupPath); throw; }
                    MessageBox.Show("Das Update auf Version "+release.Version+" wurde heruntergeladen und per SHA-256 geprüft.\r\n\r\nBitte schließen Sie jetzt Outlook – die Installation startet danach automatisch.",
                        "Update bereit · "+ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Information);
                }
                return 0;
            } catch(Exception error) {
                Diagnostics.Write("standalone update check failed",error);
                MessageBox.Show("Updateprüfung oder Download nicht möglich: "+error.Message,"Updates · "+ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
                return 1;
            }
        }
        private static void LaunchUpdateAfterOutlookExit(string setupPath) {
            string script=ReleaseUpdates.SetupHandoffScript(setupPath);
            string encoded=Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(script));
            using(var worker=Process.Start(new ProcessStartInfo {
                FileName=Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe"),
                Arguments="-NoProfile -WindowStyle Hidden -EncodedCommand "+encoded,
                CreateNoWindow=true,
                UseShellExecute=false
            })) {
                if(worker==null) throw new IOException("Die Update-Übergabe konnte nicht gestartet werden.");
            }
        }
        private static DialogResult OfferUpdate(IWin32Window owner,ReleaseItem release) {
            using(var dialog=new Form {Text="Update verfügbar · "+ProductInfo.Title, Width=565, Height=295,
                StartPosition=owner!=null ? FormStartPosition.CenterParent : FormStartPosition.CenterScreen,
                FormBorderStyle=FormBorderStyle.FixedDialog, MinimizeBox=false, MaximizeBox=false}) {
                WindowBranding.Apply(dialog);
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
            files.Visible=false; open.Visible=false;
            Invoice invoice=invoices.SelectedItem as Invoice;
            if(invoice==null) return;
            if(invoice.Document==null) {
                validInvoice=false;
                invoiceStatus=invoice.AttachmentNotice ?? (invoice.AttachmentKind??"Kein lesbarer Rechnungsanhang.");
                status.Text=invoiceStatus;
                NavigateHtml("<!doctype html><html lang='de'><head><meta charset='utf-8'><meta http-equiv='Content-Security-Policy' content=\"default-src 'none'\"></head><body><p>Keine strukturierten Rechnungsdaten verfügbar.</p></body></html>");
                return;
            }
            status.Text="Lokale Darstellung. Herkunft, Signatur und fachliche Gültigkeit wurden nicht geprüft.";
            if(invoice.OriginalPdf!=null) status.Text="Strukturierte CII-Daten. Das Original-PDF ist unten separat verfügbar; Abweichungen werden nicht automatisch abgeglichen.";
            try {
                string html=InvoiceEngine.Render(invoice,stylesheet,true);
                try {
                    files.DataSource=InvoiceEngine.Embedded(invoice);
                    open.Visible=files.Visible=files.Items.Count>0;
                }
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
            previousInvoice.Visible=nextInvoice.Visible=invoices.Visible=invoices.Items.Count>1;
            previousInvoice.Enabled=invoices.SelectedIndex>0;
            nextInvoice.Enabled=invoices.SelectedIndex>=0 && invoices.SelectedIndex+1<invoices.Items.Count;
        }
        private static bool IsSupportedLocalFile(string path) {
            if(String.IsNullOrWhiteSpace(path) || path.StartsWith(@"\\",StringComparison.Ordinal)) return false;
            return path.EndsWith(".xml",StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".p7m",StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".eml",StringComparison.OrdinalIgnoreCase);
        }
        private void OpenLocalDialog() {
            using(var picker=new OpenFileDialog {
                Filter="Rechnungen und Nachrichten|*.xml;*.p7m;*.pdf;*.eml",
                Title="Rechnung öffnen",Multiselect=true
            }) {
                if(picker.ShowDialog(this)==DialogResult.OK) LoadReplacementFiles(picker.FileNames);
            }
        }
        private void LoadReplacementFiles(IEnumerable<string> paths) {
            if(validationRunning || pdfBusy) {
                status.Text="Bitte laufende Prüfung oder PDF-Vorschau abwarten.";
                return;
            }
            var supported=new List<string>();
            foreach(string path in paths) if(IsSupportedLocalFile(path)) supported.Add(path);
            if(supported.Count==0) {
                status.Text="Keine unterstützte Datei ausgewählt (.xml, .pdf, .p7m, .eml).";
                return;
            }
            try {
                var loaded=Preview.LoadLocalFiles(supported);
                if(loaded.Count==0) {
                    MessageBox.Show(this,"Keine unterstützte Rechnung gefunden.",ProductInfo.Title);
                    return;
                }
                // Never publish status from manually opened files to a previously linked Outlook message.
                OutlookStatusToken=null;
                pdfComparisonRequested=false;
                currentData=loaded;
                reloadingData=true;
                try {invoices.DataSource=currentData;}
                finally {reloadingData=false;}
                UpdateOriginalButton();
                ResetComparison();
                UpdateInvoiceNavigation();
                if(ready) ShowInvoice();
            } catch(Exception error) {
                Diagnostics.Write("local file load failed",error);
                MessageBox.Show(this,error is InvalidDataException ? error.Message : "Die Datei konnte nicht gelesen werden.",ProductInfo.Title);
            }
        }
        private void CopySelectedPayment() {
            var selected=invoices.SelectedItem as Invoice;
            string summary=selected?.Document==null ? null : GermanInvoice.BuildPaymentSummary(selected.Document.DocumentElement);
            if(String.IsNullOrEmpty(summary)) {
                status.Text="Keine Zahlungsdaten für diese Rechnung verfügbar.";
                return;
            }
            try {
                Clipboard.SetText(summary);
                status.Text="Zahlungsdaten in die Zwischenablage kopiert.";
            } catch(Exception error) {
                Diagnostics.Write("copy payment failed",error);
                status.Text="Zwischenablage derzeit nicht verfügbar.";
            }
        }
        private void ApplyPdfZoom() {
            bool hasImage=pdfImage.Image!=null;
            zoomFit.Enabled=zoomOut.Enabled=zoomIn.Enabled=hasImage;
            zoomInfo.Text=zoomIndex<0 ? "Einpassen" : ZoomLevels[zoomIndex]+" %";
            if(!hasImage) return;
            if(zoomIndex<0) {
                pdfImage.Dock=DockStyle.Fill;
                pdfImage.SizeMode=PictureBoxSizeMode.Zoom;
            } else {
                double scale=ZoomLevels[zoomIndex]/100.0;
                pdfImage.Dock=DockStyle.None;
                pdfImage.SizeMode=PictureBoxSizeMode.StretchImage;
                pdfImage.Location=Point.Empty;
                pdfImage.Size=new Size(Math.Max(1,(int)Math.Round(pdfImage.Image.Width*scale)),
                    Math.Max(1,(int)Math.Round(pdfImage.Image.Height*scale)));
            }
        }
        private void SetPdfImage(Image image) {
            Image old=pdfImage.Image;
            pdfImage.Image=image;
            if(old!=null) old.Dispose();
            ApplyPdfZoom();
        }
        private void ResetComparison() {
            comparisonGeneration++;
            zoomIndex=-1;
            comparePane.Panel1Collapsed=true;
            SetPdfImage(null);
            pdfPage=0;pdfPages=0;pdfPageInfo.Text="";
            pdfPrevious.Enabled=false;pdfNext.Enabled=false;
            bool hasHybrid=(invoices.SelectedItem as Invoice)?.OriginalPdf!=null;
            compare.Visible=hasHybrid;
            compare.Enabled=!pdfBusy && hasHybrid;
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
            if(invoice?.Document==null) return;
            if(!GermanInvoice.IsSupported(invoice.Document.DocumentElement) ||
               (invoice.OriginalPdf==null && !invoice.Name.EndsWith(".xml",StringComparison.OrdinalIgnoreCase))) {
                invoice.ValidationSummary="technisch nicht prüfbar";
                UpdateOriginalButton();
                MessageBox.Show(this,"Die optionale Regelprüfung unterstützt XRechnung-XML und Hybrid-PDF, keine Legacy- oder CMS-Dateien.","Rechnung prüfen");
                return;
            }
            validationRunning=true;validate.Enabled=false;showReport.Enabled=false;invoice.LastReport=null;
            validationState.Text="Validierung läuft lokal …";
            try {
                byte[] originalBytes=invoice.OriginalBytes;
                byte[] originalPdf=invoice.OriginalPdf;
                CheckReport report=await System.Threading.Tasks.Task.Run(()=>{
                    if(originalPdf!=null) return HybridValidation.Check(originalPdf);
                    if(originalBytes==null || originalBytes.Length==0 || originalBytes.Length>InvoiceEngine.MaxFile)
                        return new CheckReport(CheckStatus.Technical,InvoiceValidation.KositProfile,"Originaldatei fehlt oder überschreitet das Größenlimit.");
                    using(var xmlStream=new MemoryStream(originalBytes,false))
                        return InvoiceValidation.Run(originalBytes,false,InvoiceValidation.ReadSafe(xmlStream),BoundedPdfWorker.RunJava);
                });
                if(IsDisposed) return;
                invoice.LastReport=report;
                invoice.ValidationSummary=report.WarningCount>0 ? report.SummaryWithCounts : report.Summary;
                OutlookCheckStatus.Publish(OutlookStatusToken, report.Status==CheckStatus.Valid ? (HybridXmlResult.IsRestrictedReport(report) ? OutlookCheckStatus.Restricted : OutlookCheckStatus.Valid) :
                    report.Status==CheckStatus.Invalid ? OutlookCheckStatus.Invalid :
                    report.Status==CheckStatus.Technical ? OutlookCheckStatus.Technical : OutlookCheckStatus.NotChecked, originalBytes);
                if(ReferenceEquals(invoices.SelectedItem,invoice)) {
                    validationState.Text="Validierung: "+report.Summary;
                    ValidationReportDialog.Show(this,report,invoice);
                }
            } catch(Exception error) {
                Diagnostics.Write("validation request failed",error);
                invoice.LastReport=null;
                invoice.ValidationSummary="technisch nicht prüfbar";
            } finally {validationRunning=false;if(!IsDisposed) UpdateOriginalButton();}
        }
        private void ShowHelp() {
            using(var dialog=new Form {Text="Hilfe · "+ProductInfo.Title,Width=680,Height=510,StartPosition=FormStartPosition.CenterParent}) {
                WindowBranding.Apply(dialog);
                var instructions=new StringBuilder(ProductInfo.Title+" · "+ProductInfo.Subtitle+"\r\n"+ProductInfo.Description+"\r\nRechnung anzeigen, drucken oder unverändert speichern. Keine Archivierung.\r\n\r\n");
                foreach(string file in new[]{"INSTALLATION-DE.md","VALIDIERUNG-DE.md"}) {
                    try {
                        string path=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,file);
                        if(File.Exists(path)) instructions.AppendLine(File.ReadAllText(path)).AppendLine();
                    } catch(Exception error) {Diagnostics.Write("help unavailable",error);}
                }
                dialog.Controls.Add(new TextBox {Text=instructions.ToString(),ReadOnly=true,Multiline=true,ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill});
                using(var logo=typeof(ViewerForm).Assembly.GetManifestResourceStream("Belegvisier.BeeSchmiede.png"))
                using(var image=Image.FromStream(logo)) {
                    dialog.Controls.Add(new PictureBox {Image=image,Dock=DockStyle.Top,Height=65,
                        SizeMode=PictureBoxSizeMode.Zoom,AccessibleName=ProductInfo.Publisher});
                    dialog.ShowDialog(this);
                }
            }
        }
        private void ShowAttachmentList(IList<Invoice> data) {
            using(var dialog=new Form {Text="Anhänge dieser Nachricht",Width=1080,Height=440,StartPosition=FormStartPosition.CenterParent}) {
                WindowBranding.Apply(dialog);
                var list=new ListView {View=View.Details,FullRowSelect=true,GridLines=true,Dock=DockStyle.Fill,MultiSelect=false};
                foreach(var column in new[]{Tuple.Create("Anhang",260),Tuple.Create("Typ",220),Tuple.Create("Lieferant / Nr.",200),Tuple.Create("Prüfstatus",170),Tuple.Create("Hinweis",480)})
                    list.Columns.Add(column.Item1,column.Item2);
                for(int i=0;i<data.Count;i++) {
                    var invoice=data[i];
                    var fields=GermanInvoice.ReadReportMetadata(invoice.Document?.DocumentElement);
                    list.Items.Add(new ListViewItem(new[]{(i+1)+" · "+InvoiceEngine.SafeName(invoice.Name),
                        invoice.AttachmentKind??"Rechnung",(fields[0]+" "+fields[1]).Trim(),
                        invoice.ValidationSummary??(invoice.Document==null?"nicht formal prüfbar":"nicht geprüft"),
                        invoice.AttachmentNotice??""}));
                }
                var actions=new FlowLayoutPanel {Dock=DockStyle.Bottom,AutoSize=true,Padding=new Padding(8)};
                var choose=new Button {Text="Anhang anzeigen",AutoSize=true};
                WindowBranding.StyleButton(choose,true);
                var suggest=new Button {Text="PDF/XML-Zuordnung prüfen",AutoSize=true,Enabled=false};
                WindowBranding.StyleButton(suggest);
                list.SelectedIndexChanged+=delegate {
                    Invoice selected=list.SelectedIndices.Count==1 ? data[list.SelectedIndices[0]] : null;
                    suggest.Enabled=selected?.Document==null && selected?.OriginalPdf!=null;
                };
                suggest.Click+=async delegate {
                    if(!suggest.Enabled || list.SelectedIndices.Count!=1) return;
                    int row=list.SelectedIndices[0];
                    suggest.Enabled=false;list.Enabled=false;choose.Enabled=false;
                    string result="Keine eindeutige Zuordnung. Dateien bleiben getrennt.";
                    try {
                        string text=await System.Threading.Tasks.Task.Run(()=>HybridCompare.ReadVisibleText(data[row].OriginalPdf));
                        int match=InvoiceEngine.SuggestSeparateXml(text,data);
                        if(match>=0) result="Vorschlag: Merkmale stimmen mit Anhang "+(match+1)+" überein. Kein Beleg für Inhaltsgleichheit; Dateien bleiben getrennt.";
                    } catch(Exception error) {Diagnostics.Write("attachment comparison unavailable",error);}
                    if(dialog.IsDisposed) return;
                    data[row].AttachmentNotice=result;list.Items[row].SubItems[4].Text=result;
                    list.Enabled=true;choose.Enabled=true;suggest.Enabled=true;
                    MessageBox.Show(dialog,result,"PDF/XML-Zuordnung");
                };
                Action openSelected=()=>{if(list.SelectedIndices.Count==1) {invoices.SelectedIndex=list.SelectedIndices[0];dialog.Close();}};
                choose.Click+=delegate {openSelected();};
                list.ItemActivate+=delegate {openSelected();};
                actions.Controls.Add(choose);actions.Controls.Add(suggest);dialog.Controls.Add(list);dialog.Controls.Add(actions);
                dialog.AcceptButton=choose;
                dialog.ShowDialog(this);
            }
        }
        private void UpdateOriginalButton() {
            Invoice selected = invoices.SelectedItem as Invoice;
            saveOriginal.Enabled=selected?.OriginalBytes!=null;
            validate.Enabled=!validationRunning && selected?.Document!=null;
            showReport.Enabled=!validationRunning && selected?.LastReport!=null;
            copyPaymentItem.Enabled=selected?.Document!=null && GermanInvoice.IsSupported(selected.Document.DocumentElement);
            validationState.Text="Validierung: "+(selected?.ValidationSummary??(selected?.Document==null?"nicht formal prüfbar":"nicht geprüft"));
        }
        internal static string ReadStorageFolder() {
            return Registry.GetValue(@"HKEY_CURRENT_USER\"+StorageKey,"Ordner","") as string;
        }
        internal static int ReadStoragePattern() {
            object stored=Registry.GetValue(@"HKEY_CURRENT_USER\"+StorageKey,"Namensschema",0);
            return stored is int && (int)stored>=0 && (int)stored<=2 ? (int)stored : 0;
        }
        private void ShowStorageSettings() {
            try {
                using(var dialog=new Form {Text="Ablage einstellen",Width=620,Height=260,StartPosition=FormStartPosition.CenterParent}) {
                    WindowBranding.Apply(dialog);
                    var layout=new FlowLayoutPanel {Dock=DockStyle.Fill,FlowDirection=FlowDirection.TopDown,WrapContents=false,Padding=new Padding(12)};
                    var folder=new TextBox {Width=535,Text=ReadStorageFolder()??""};
                    var pattern=new ComboBox {Width=535,DropDownStyle=ComboBoxStyle.DropDownList};
                    pattern.Items.AddRange(new object[]{"Rechnungsdatum_Lieferant_Rechnungsnummer","Lieferant_Rechnungsnummer","Originalname"});
                    pattern.SelectedIndex=ReadStoragePattern();
                    var browse=new Button {Text="Ordner wählen …",AutoSize=true};
                    var reset=new Button {Text="Zurücksetzen",AutoSize=true};
                    var apply=new Button {Text="Speichern",AutoSize=true};
                    foreach(var button in new[]{browse,reset,apply}) WindowBranding.StyleButton(button,button==apply);
                    browse.Click+=delegate {
                        using(var picker=new FolderBrowserDialog {Description="Lokalen Standard-Ablageordner wählen",ShowNewFolderButton=false}) {
                            if(picker.ShowDialog(dialog)==DialogResult.OK) folder.Text=picker.SelectedPath;
                        }
                    };
                    reset.Click+=delegate {folder.Clear();pattern.SelectedIndex=0;};
                    apply.Click+=delegate {
                        try {
                            string path=folder.Text.Trim();
                            if(path.Length>0) path=JobProtocol.LocalDirectory(path);
                            using(var key=Registry.CurrentUser.CreateSubKey(StorageKey)) {
                                key.SetValue("Ordner",path,RegistryValueKind.String);
                                key.SetValue("Namensschema",pattern.SelectedIndex,RegistryValueKind.DWord);
                            }
                            dialog.DialogResult=DialogResult.OK;
                        } catch(Exception error) when(error is IOException || error is UnauthorizedAccessException || error is ArgumentException || error is System.Security.SecurityException) {
                            MessageBox.Show(dialog,"Einstellung konnte nicht gespeichert werden. Bitte lokalen Ordner und Rechte prüfen.","Ablage");
                        }
                    };
                    var actions=new FlowLayoutPanel {AutoSize=true,WrapContents=false};
                    actions.Controls.AddRange(new Control[]{browse,reset,apply});
                    layout.Controls.AddRange(new Control[]{new Label {Text="Standardordner (optional; z. B. Belegschmiede-Eingang)",AutoSize=true},folder,
                        new Label {Text="Vorschlag für Dateinamen",AutoSize=true},pattern,actions});
                    dialog.AcceptButton=apply;dialog.Controls.Add(layout);dialog.ShowDialog(this);
                }
            } catch(Exception error) when(error is IOException || error is UnauthorizedAccessException || error is System.Security.SecurityException) {
                MessageBox.Show(this,"Lokale Einstellungen sind nicht verfügbar.","Ablage");
            }
        }
        private void SaveSelectedOriginal() {
            Invoice selected = invoices.SelectedItem as Invoice;
            if (selected == null || selected.OriginalBytes == null) return;
            try {
                string folder=ReadStorageFolder();
                if(!String.IsNullOrEmpty(folder)) {
                    try {folder=JobProtocol.LocalDirectory(folder);}
                    catch(Exception error) when(error is IOException || error is UnauthorizedAccessException || error is ArgumentException || error is System.Security.SecurityException) {
                        MessageBox.Show(this,"Der Standard-Ablageordner ist nicht verfügbar. Bitte wählen Sie einen anderen lokalen Ordner.","Original speichern");
                        folder=null;
                    }
                }
                string defaultName=InvoiceEngine.AvailableOriginalName(selected,ReadStoragePattern(),folder);
                using (SaveFileDialog dialog = new SaveFileDialog {
                    Title="Original speichern (keine Überschreibung)",
                    InitialDirectory=folder??Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    FileName=defaultName,
                    Filter="Originaldatei|*.*", AddExtension=true, DefaultExt=Path.GetExtension(defaultName).TrimStart('.'), OverwritePrompt=false,
                    CheckPathExists=true, ValidateNames=true, RestoreDirectory=true
                }) {
                    if (dialog.ShowDialog(this) != DialogResult.OK) return;
                    string targetFolder=JobProtocol.LocalDirectory(Path.GetDirectoryName(dialog.FileName));
                    string destination=Path.Combine(targetFolder,Path.GetFileName(dialog.FileName));
                    if(!String.Equals(Path.GetExtension(destination),Path.GetExtension(defaultName),StringComparison.OrdinalIgnoreCase))
                        throw new ArgumentException("Die Dateiendung des Originals muss erhalten bleiben.");
                    InvoiceEngine.SaveOriginal(selected,destination);
                    MessageBox.Show(this,"Originaldatei unverändert gespeichert. Dies ist keine Archivierung.","Original speichern");
                }
            } catch (IOException) {
                MessageBox.Show(this,"Datei konnte nicht gespeichert werden. Prüfen Sie den lokalen Zielordner und wählen Sie bei einer vorhandenen Datei einen anderen Namen.","Original speichern");
            } catch (UnauthorizedAccessException) {
                MessageBox.Show(this,"Keine Schreibberechtigung am gewählten Ziel.","Original speichern");
            } catch (System.Security.SecurityException) {
                MessageBox.Show(this,"Lokale Speichereinstellungen sind nicht verfügbar.","Original speichern");
            } catch (ArgumentException) {
                MessageBox.Show(this,"Ungültiger Speicherort oder Dateiname. Die Dateiendung des Originals muss erhalten bleiben.","Original speichern");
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
