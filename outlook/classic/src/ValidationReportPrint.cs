using System;
using System.Drawing;
using System.Drawing.Printing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    internal static class ValidationReportPrint {
        private const string PdfPrinter="Microsoft Print to PDF";

        internal static bool IsPdfPrinterAvailable() {
            using(var probe=new PrintDocument()) {
                probe.PrinterSettings.PrinterName=PdfPrinter;
                return probe.PrinterSettings.IsValid;
            }
        }

        internal static void PrintToPdfFile(string body,string targetPath) {
            if(String.IsNullOrWhiteSpace(targetPath))
                throw new ArgumentException("Zielpfad für PDF fehlt.",nameof(targetPath));
            PrintDocumentCore(body,targetPath);
        }

        internal static void SavePdf(Form owner,string body) {
            PrintPdf(owner,body,null);
        }

        internal static void SavePdfFile(Form owner,string body,string defaultName="Prüfbericht.pdf",string initialDirectory=null) {
            try {
                if(!IsPdfPrinterAvailable()) {
                    MessageBox.Show(owner,"Microsoft Print to PDF ist nicht verfügbar. Sie können den Prüfbericht stattdessen als Textdatei speichern.",
                        "Als PDF speichern",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return;
                }
                using(var chooser=new SaveFileDialog {
                    Title="Prüfbericht als PDF speichern (keine Überschreibung)",FileName=defaultName,
                    InitialDirectory=String.IsNullOrEmpty(initialDirectory)?Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments):initialDirectory,
                    Filter="PDF-Datei|*.pdf",OverwritePrompt=false,RestoreDirectory=true
                }) {
                    if(chooser.ShowDialog(owner)!=DialogResult.OK) return;
                    if(File.Exists(chooser.FileName)) {
                        MessageBox.Show(owner,"Die gewählte Datei existiert bereits. Bitte einen neuen Dateinamen wählen.",
                            "Als PDF speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                        return;
                    }
                    ValidationReportExport.SavePdfWithoutOverwrite(chooser.FileName,target=>PrintToPdfFile(body,target));
                }
            } catch(Exception error) {
                Diagnostics.Write("validation report PDF save failed",error);
                MessageBox.Show(owner,"Der Prüfbericht konnte nicht als PDF gespeichert werden. Sie können ihn als Textdatei speichern.",
                    "Als PDF speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }

        internal static void SaveHtmlPdfOrFallback(Form owner,string html,string plainBodyFallback,string defaultName,string initialDirectory) {
            try {
                string fileName=String.IsNullOrWhiteSpace(defaultName) ? "Prüfbericht.pdf" : defaultName;
                string startDir=String.IsNullOrEmpty(initialDirectory) ? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) : initialDirectory;
                using(var chooser=new SaveFileDialog {
                    Title="Als PDF speichern (keine Überschreibung)",FileName=fileName,
                    InitialDirectory=startDir,Filter="PDF-Datei|*.pdf",OverwritePrompt=false,RestoreDirectory=true
                }) {
                    if(chooser.ShowDialog(owner)!=DialogResult.OK) return;
                    if(File.Exists(chooser.FileName) || Directory.Exists(chooser.FileName)) {
                        MessageBox.Show(owner,"Die gewählte Datei existiert bereits. Bitte einen neuen Dateinamen wählen.",
                            "Als PDF speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                        return;
                    }
                    string htmlError=null;
                    if(!String.IsNullOrWhiteSpace(html) && HtmlPdfExporter.TryRenderHtmlToPdf(html,chooser.FileName,out htmlError))
                        return;

                    if(!String.IsNullOrEmpty(htmlError))
                        Diagnostics.Write("HTML PDF export fell back: "+htmlError);

                    if(!String.IsNullOrEmpty(plainBodyFallback) && IsPdfPrinterAvailable()) {
                        if(File.Exists(chooser.FileName) || Directory.Exists(chooser.FileName)) {
                            MessageBox.Show(owner,"Die gewählte Datei existiert bereits. Bitte einen neuen Dateinamen wählen.",
                                "Als PDF speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                            return;
                        }
                        ValidationReportExport.SavePdfWithoutOverwrite(chooser.FileName,target=>PrintToPdfFile(plainBodyFallback,target));
                        MessageBox.Show(owner,"Die PDF-Datei wurde über den Fallback 'Microsoft Print to PDF' gespeichert, da der WebView2-PDF-Export nicht verfügbar war.",
                            "Als PDF speichern",MessageBoxButtons.OK,MessageBoxIcon.Information);
                        return;
                    }

                    string message=String.IsNullOrEmpty(htmlError)
                        ? "Weder der WebView2-PDF-Export noch Microsoft Print to PDF sind verfügbar. Sie können den Bericht stattdessen als Textdatei speichern."
                        : htmlError;
                    MessageBox.Show(owner,message,"Als PDF speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                }
            } catch(Exception error) {
                Diagnostics.Write("validation report HTML PDF save failed",error);
                MessageBox.Show(owner,"Die PDF-Datei konnte nicht gespeichert werden. Sie können den Bericht stattdessen als Textdatei speichern.",
                    "Als PDF speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }

        private static void PrintPdf(Form owner,string body,string targetPath) {
            try {
                if(!IsPdfPrinterAvailable()) {
                    MessageBox.Show(owner,"Microsoft Print to PDF ist nicht verfügbar. Sie können den Prüfbericht stattdessen als Textdatei speichern.",
                        "Als PDF drucken",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return;
                }
                PrintDocumentCore(body,targetPath);
            } catch(System.ComponentModel.Win32Exception error) when(error.NativeErrorCode==1223) {
                // User cancelled the Windows save dialog.
            } catch(Exception error) {
                Diagnostics.Write("validation report PDF print failed",error);
                MessageBox.Show(owner,"Der Prüfbericht konnte nicht als PDF erzeugt werden. Sie können ihn als Textdatei speichern.",
                    "Als PDF drucken",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }

        private static void PrintDocumentCore(string body,string targetPath) {
            using(var document=new PrintDocument {
                DocumentName=ProductInfo.Title+" · Validierungsbericht",PrintController=new StandardPrintController()
            })
            using(var font=new Font(SystemFonts.MessageBoxFont.FontFamily,10))
            using(var title=new Font(SystemFonts.MessageBoxFont.FontFamily,15,FontStyle.Bold)) {
                // Do not fall back to the default printer or to a network queue.
                document.PrinterSettings.PrinterName=PdfPrinter;
                if(!document.PrinterSettings.IsValid)
                    throw new InvalidOperationException("Microsoft Print to PDF ist nicht verfügbar.");
                if(!String.IsNullOrEmpty(targetPath)) {
                    document.PrinterSettings.PrintToFile=true;
                    document.PrinterSettings.PrintFileName=targetPath;
                }
                document.DefaultPageSettings.Margins=new Margins(60,60,55,55);
                int offset=0, page=0;
                document.BeginPrint+=(sender,e)=>{offset=0;page=0;};
                document.PrintPage+=(sender,e)=>{
                    offset=DrawPage(e.Graphics,e.MarginBounds,title,font,body,offset,++page);
                    e.HasMorePages=offset<body.Length;
                };
                // Microsoft Print to PDF's own save dialog chooses the path when targetPath is null.
                document.Print();
                if(!String.IsNullOrEmpty(targetPath)) {
                    var info=new FileInfo(targetPath);
                    if(!info.Exists || info.Length==0)
                        throw new IOException("Die PDF-Datei wurde nicht vollständig geschrieben.");
                }
            }
        }

        // Separate the page layout from the print driver so native CI can verify pagination.
        internal static int DrawPage(Graphics graphics,Rectangle bounds,Font title,Font font,string body,int offset,int page) {
            using(var format=new StringFormat(StringFormat.GenericDefault) {FormatFlags=StringFormatFlags.LineLimit|StringFormatFlags.MeasureTrailingSpaces}) {
                float header=title.GetHeight(graphics)+12, footer=font.GetHeight(graphics)+8;
                var area=new RectangleF(bounds.Left,bounds.Top+header,bounds.Width,bounds.Height-header-footer);
                if(area.Width<60 || area.Height<font.GetHeight(graphics))
                    throw new InvalidOperationException("Die Druckseite ist zu klein.");
                using(var blue=new SolidBrush(WindowBranding.Dark)) {
                    graphics.FillRectangle(blue,bounds.Left,bounds.Top,bounds.Width,header-4);
                    graphics.DrawString("Belegvisier · Prüfbericht",title,Brushes.White,bounds.Left+6,bounds.Top+1);
                }
                graphics.DrawString("Seite "+page.ToString(CultureInfo.GetCultureInfo("de-DE")),font,Brushes.Black,bounds.Left,bounds.Bottom-footer);
                if(offset>=body.Length) return offset;
                string remainder=body.Substring(offset);
                int fits, lines;
                graphics.MeasureString(remainder,font,area.Size,format,out fits,out lines);
                if(fits>0 && fits<remainder.Length && Char.IsHighSurrogate(remainder[fits-1])) fits--;
                if(fits>0 && fits<remainder.Length && remainder[fits-1]=='\r' && remainder[fits]=='\n') fits--;
                if(fits<=0) throw new InvalidOperationException("Kein Text passt in den Druckbereich.");
                graphics.DrawString(remainder.Substring(0,fits),font,Brushes.Black,area,format);
                return offset+fits;
            }
        }
    }
}
