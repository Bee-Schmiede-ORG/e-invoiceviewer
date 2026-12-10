using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Collections.Generic;
using System.Text;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    internal static class ValidationReportDialog {
        internal static void Show(Form owner,CheckReport report,Invoice invoice) {
            var timestamp=DateTime.Now;
            bool cii=GermanInvoice.IsCii(invoice.Document.DocumentElement);
            string documentType=invoice.OriginalPdf!=null ? "ZUGFeRD / Factur-X (Hybrid-PDF)" : cii ? "XML-Rechnung (CII)" : "XML-Rechnung (UBL)";
            var metadata=new List<KeyValuePair<string,string>>();
            AddField(metadata,"Datei",InvoiceEngine.SafeName(invoice.Name));
            AddField(metadata,"Dokumenttyp",documentType);
            AddField(metadata,"XML-Syntax",cii ? "UN/CEFACT CII" : "OASIS UBL");
            AddField(metadata,"Zeitpunkt",timestamp.ToString("dd.MM.yyyy HH:mm:ss zzz",CultureInfo.InvariantCulture));
            string[] identity=GermanInvoice.ReadReportMetadata(invoice.Document.DocumentElement);
            AddField(metadata,"Rechnungssteller",identity[0]);
            AddField(metadata,"Rechnungsnummer",identity[1]);
            AddField(metadata,"Rechnungsdatum",identity[2]);
            AddField(metadata,"Prüfwerkzeug / Profil",report.Profile);

            var basis=new StringBuilder("Basisinformationen\r\n");
            foreach(var field in metadata) basis.Append(field.Key).Append(": ").AppendLine(field.Value);
            string printBody=basis.ToString()+"\r\nPrüfergebnis\r\n"+report.Text;
            string export="Validierungsbericht\r\n\r\n"+printBody;
            string displayDetails=report.Details+(String.IsNullOrEmpty(report.NextStep)?"":"\r\n\r\nNächster Schritt: "+report.NextStep);

            using(var titleFont=new Font(SystemFonts.MessageBoxFont.FontFamily,15,FontStyle.Bold))
            using(var statusFont=new Font(SystemFonts.MessageBoxFont,FontStyle.Bold))
            using(var dialog=new Form {
                Text="Validierungsbericht",ClientSize=new Size(760,640),MinimumSize=new Size(570,550),
                StartPosition=FormStartPosition.CenterParent,MinimizeBox=false,ShowInTaskbar=false,
                AutoScaleMode=AutoScaleMode.Font,Font=SystemFonts.MessageBoxFont
            }) {
                var layout=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=1,RowCount=8,Padding=new Padding(14)};
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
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

                layout.Controls.Add(Heading("Basisinformationen",statusFont),0,2);
                var fields=new TableLayoutPanel {AccessibleName="Basisinformationen",AutoSize=true,Dock=DockStyle.Top,ColumnCount=2,RowCount=metadata.Count};
                fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
                for(int i=0;i<metadata.Count;i++) AddMetadata(fields,i,metadata[i].Key,metadata[i].Value);
                layout.Controls.Add(fields,0,3);
                string heading=String.IsNullOrEmpty(report.Counts)?"Prüfdetails":"Prüfdetails · "+report.Counts;
                layout.Controls.Add(Heading(heading,statusFont),0,4);
                layout.Controls.Add(new TextBox {
                    AccessibleName="Prüfdetails",Text=displayDetails,ReadOnly=true,Multiline=true,
                    ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill
                },0,5);
                layout.Controls.Add(Heading(CheckReport.Notice,SystemFonts.MessageBoxFont),0,6);

                var buttons=new FlowLayoutPanel {AutoSize=true,Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft,WrapContents=false};
                var close=new Button {Text="Schließen",AutoSize=true,DialogResult=DialogResult.Cancel};
                var save=new Button {Text="Prüfbericht speichern …",AutoSize=true};
                var pdf=new Button {Text="Als PDF drucken …",AutoSize=true};
                pdf.Click+=delegate {ValidationReportPrint.SavePdf(dialog,printBody);};
                save.Click+=delegate {Save(dialog,export,false);};
                var csv=new Button {Text="Befunde als CSV …",AutoSize=true};
                csv.Click+=delegate {Save(dialog,ValidationCsv.Write(report,metadata),true);};
                buttons.Controls.Add(close);
                buttons.Controls.Add(save);
                buttons.Controls.Add(pdf);
                buttons.Controls.Add(csv);
                layout.Controls.Add(buttons,0,7);
                dialog.CancelButton=close;
                dialog.ShowDialog(owner);
            }
        }

        private static void AddField(List<KeyValuePair<string,string>> fields,string key,string raw) {
            if(String.IsNullOrWhiteSpace(raw)) return;
            var clean=new StringBuilder();
            foreach(char c in raw) {
                if(clean.Length>=220) {clean.Append('…');break;}
                clean.Append(Char.IsControl(c) || Char.GetUnicodeCategory(c)==UnicodeCategory.Format ? ' ' : c);
            }
            string value=clean.ToString().Trim();
            if(value.Length!=0) fields.Add(new KeyValuePair<string,string>(key,value));
        }

        private static Label Heading(string text,Font font) {
            return new Label {Text=text,Font=font,AutoSize=true,Dock=DockStyle.Top,UseMnemonic=false};
        }

        private static void AddMetadata(TableLayoutPanel panel,int row,string name,string value) {
            panel.Controls.Add(new Label {Text=name,AutoSize=true,UseMnemonic=false,Margin=new Padding(4,4,12,4)},0,row);
            panel.Controls.Add(new Label {Text=value,AutoEllipsis=true,Dock=DockStyle.Fill,UseMnemonic=false,Margin=new Padding(4,4,4,4)},1,row);
        }

        private static void Save(Form dialog,string contents,bool csv) {
            try {
                using(var chooser=new SaveFileDialog {
                    Title="Prüfbericht speichern (keine Überschreibung)",FileName=csv?"Prüfbefunde.csv":"Prüfbericht.txt",
                    Filter=csv?"CSV-Datei|*.csv":"Textdatei|*.txt",OverwritePrompt=false,RestoreDirectory=true
                }) {
                    if(chooser.ShowDialog(dialog)!=DialogResult.OK) return;
                    using(var file=new StreamWriter(new FileStream(chooser.FileName,FileMode.CreateNew),new UTF8Encoding(csv))) file.Write(contents);
                }
            } catch(Exception error) {
                Diagnostics.Write("validation report save failed",error);
                MessageBox.Show(dialog,"Prüfbericht konnte nicht gespeichert werden. Bitte einen neuen Namen und einen schreibbaren Ordner wählen.","Prüfbericht");
            }
        }
    }
}
