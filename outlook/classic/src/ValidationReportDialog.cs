using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    internal static class ValidationReportDialog {
        private const string Notice="Keine Aussage zu Echtheit, Zahlung, rechtlicher oder steuerlicher Freigabe.";

        internal static void Show(Form owner,CheckReport report,Invoice invoice) {
            var timestamp=DateTime.Now;
            var german=CultureInfo.GetCultureInfo("de-DE");
            string checkedAt=timestamp.ToString("g",german);
            string documentType=invoice.OriginalPdf!=null ? "ZUGFeRD / Factur-X (Hybrid-PDF)" :
                (GermanInvoice.IsCii(invoice.Document.DocumentElement) ? "XML-Rechnung (CII)" : "XML-Rechnung (UBL)");
            string fileName=InvoiceEngine.SafeName(invoice.Name);
            string export="Validierungsbericht\r\n\r\nDatei: "+fileName+"\r\nDokumenttyp: "+documentType+
                "\r\nZeitpunkt: "+timestamp.ToString("yyyy-MM-dd HH:mm:ss zzz",CultureInfo.InvariantCulture)+
                "\r\n\r\n"+report.Text;

            using(var titleFont=new Font(SystemFonts.MessageBoxFont.FontFamily,15,FontStyle.Bold))
            using(var statusFont=new Font(SystemFonts.MessageBoxFont,FontStyle.Bold))
            using(var dialog=new Form {
                Text="Validierungsbericht",ClientSize=new Size(740,535),MinimumSize=new Size(530,465),
                StartPosition=FormStartPosition.CenterParent,MinimizeBox=false,ShowInTaskbar=false,
                AutoScaleMode=AutoScaleMode.Font,Font=SystemFonts.MessageBoxFont
            }) {
                var layout=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=1,RowCount=7,Padding=new Padding(14)};
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                dialog.Controls.Add(layout);
                var title=Heading("Validierungsbericht",titleFont);
                title.Padding=new Padding(12,9,12,9);
                title.BackColor=SystemInformation.HighContrast ? SystemColors.Highlight : Color.FromArgb(21,62,103);
                title.ForeColor=SystemInformation.HighContrast ? SystemColors.HighlightText : Color.White;
                layout.Controls.Add(title,0,0);
                var status=Heading(report.Summary,statusFont);
                status.Padding=new Padding(12,7,12,7);
                if(!SystemInformation.HighContrast) {
                    status.BackColor=report.Status==CheckStatus.Valid ? Color.FromArgb(225,243,231) :
                        (report.Status==CheckStatus.Invalid ? Color.FromArgb(252,232,230) : Color.FromArgb(245,239,222));
                    status.ForeColor=Color.FromArgb(26,32,40);
                }
                layout.Controls.Add(status,0,1);

                var metadata=new TableLayoutPanel {AccessibleName="Basisinformationen",AutoSize=true,Dock=DockStyle.Top,ColumnCount=2,RowCount=4};
                metadata.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                metadata.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
                AddMetadata(metadata,0,"Datei",fileName);
                AddMetadata(metadata,1,"Dokumenttyp",documentType);
                AddMetadata(metadata,2,"Zeitpunkt",checkedAt);
                AddMetadata(metadata,3,"Prüfwerkzeug / Profil",report.Profile);
                layout.Controls.Add(metadata,0,2);
                layout.Controls.Add(Heading("Prüfdetails",statusFont),0,3);
                layout.Controls.Add(new TextBox {
                    AccessibleName="Prüfdetails",Text=report.Details,ReadOnly=true,Multiline=true,
                    ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill
                },0,4);
                layout.Controls.Add(Heading(Notice,SystemFonts.MessageBoxFont),0,5);

                var buttons=new FlowLayoutPanel {AutoSize=true,Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft,WrapContents=false};
                var close=new Button {Text="Schließen",AutoSize=true,DialogResult=DialogResult.Cancel};
                var save=new Button {Text="Prüfbericht speichern …",AutoSize=true};
                save.Click+=delegate {Save(dialog,export);};
                buttons.Controls.Add(close);
                buttons.Controls.Add(save);
                layout.Controls.Add(buttons,0,6);
                dialog.CancelButton=close;
                dialog.ShowDialog(owner);
            }
        }

        private static Label Heading(string text,Font font) {
            return new Label {Text=text,Font=font,AutoSize=true,Dock=DockStyle.Top,UseMnemonic=false};
        }

        private static void AddMetadata(TableLayoutPanel panel,int row,string name,string value) {
            panel.Controls.Add(new Label {Text=name,AutoSize=true,UseMnemonic=false,Margin=new Padding(4,4,12,4)},0,row);
            panel.Controls.Add(new Label {Text=value,AutoEllipsis=true,Dock=DockStyle.Fill,UseMnemonic=false,Margin=new Padding(4,4,4,4)},1,row);
        }

        private static void Save(Form dialog,string contents) {
            try {
                using(var chooser=new SaveFileDialog {
                    Title="Prüfbericht speichern (keine Überschreibung)",FileName="Prüfbericht.txt",
                    Filter="Textdatei|*.txt",OverwritePrompt=false,RestoreDirectory=true
                }) {
                    if(chooser.ShowDialog(dialog)!=DialogResult.OK) return;
                    using(var file=new StreamWriter(new FileStream(chooser.FileName,FileMode.CreateNew))) file.Write(contents);
                }
            } catch(Exception error) {
                Diagnostics.Write("validation report save failed",error);
                MessageBox.Show(dialog,"Prüfbericht konnte nicht gespeichert werden. Bitte einen neuen Namen und einen schreibbaren Ordner wählen.","Prüfbericht");
            }
        }
    }
}
