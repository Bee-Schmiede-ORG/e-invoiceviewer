using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Collections.Generic;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    internal static class ValidationReportDialog {
        internal static void Show(Form owner,CheckReport report,Invoice invoice) {
            using(var dialog=BuildDialog(owner,report,invoice)) dialog.ShowDialog(owner);
        }

        internal static Form BuildDialog(Form owner,CheckReport report,Invoice invoice) {
            var timestamp=DateTime.Now;
            bool isHybrid=invoice.OriginalPdf!=null;
            bool cii=GermanInvoice.IsCii(invoice.Document.DocumentElement);
            string documentType=isHybrid ? "ZUGFeRD / Factur-X (Hybrid-PDF)" : cii ? "XML-Rechnung (CII)" : "XML-Rechnung (UBL)";
            var metadata=new List<KeyValuePair<string,string>>();
            AddField(metadata,"Datei",InvoiceEngine.SafeName(invoice.Name));
            AddField(metadata,"SHA-256 (Original)",ComputeSha256(invoice.OriginalBytes??invoice.OriginalPdf));
            AddField(metadata,"Dokumenttyp",documentType);
            AddField(metadata,"XML-Syntax",cii ? "UN/CEFACT CII" : "OASIS UBL");
            AddField(metadata,"Zeitpunkt",timestamp.ToString("dd.MM.yyyy HH:mm:ss zzz",CultureInfo.InvariantCulture));
            string[] identity=GermanInvoice.ReadReportMetadata(invoice.Document.DocumentElement);
            AddField(metadata,"Rechnungssteller",identity[0]);
            AddField(metadata,"Rechnungsnummer",identity[1]);
            AddField(metadata,"Rechnungsdatum",identity[2]);
            AddField(metadata,"Prüfwerkzeug / Profil",report.Profile);
            AddField(metadata,"PDF/XML-Abgleich",isHybrid ? "Nicht automatisch geprüft (keine inhaltliche Gleichheitsprüfung zwischen sichtbarem PDF und XML)" : "Nicht zutreffend (reine XML-Rechnung)");
            AddField(metadata,"PDF-Exportformat","Standard-PDF (WebView2 / Fallback Microsoft Print to PDF, kein PDF/A-2b)");
            AddField(metadata,"Anwendung",ProductInfo.Title+" "+ProductInfo.Version+" · "+ProductInfo.Publisher);

            var basis=new StringBuilder(ProductInfo.Title+" · "+ProductInfo.Version+"\r\n\r\nBasisinformationen\r\n");
            foreach(var field in metadata) basis.Append(field.Key).Append(": ").AppendLine(field.Value);
            var overview=ValidationOverview.Create(report,isHybrid);
            var outcome=new StringBuilder("Prüfübersicht\r\n");
            foreach(var area in overview)
                outcome.Append(area.Name).Append(": ").Append(area.StatusText)
                    .Append(" (").Append(area.Errors).Append(" Fehler · ")
                    .Append(area.Warnings).Append(" Warnungen · ")
                    .Append(area.Hints).AppendLine(" Hinweise)");
            if(report.FindingsTruncated) outcome.AppendLine("Übersicht enthält nur die gespeicherten Befunde.");
            string printBody=basis.ToString()+"\r\n"+outcome+"\r\nPrüfdetails\r\n"+report.Text;
            string reportHtml=HtmlPdfExporter.BuildValidationReportHtml(report,metadata,overview,isHybrid);
            string criteriaNotice=BuildCustomCriteriaNotice(report);
            string export="Validierungsbericht\r\n\r\n"+printBody;
            string displayDetails=report.Details+(String.IsNullOrEmpty(report.NextStep)?"":"\r\n\r\nNächster Schritt: "+report.NextStep);

            Rectangle screen=owner==null ? Screen.FromPoint(Cursor.Position).WorkingArea : Screen.FromControl(owner).WorkingArea;
            var titleFont=new Font(SystemFonts.MessageBoxFont.FontFamily,15,FontStyle.Bold);
            var statusFont=new Font(SystemFonts.MessageBoxFont,FontStyle.Bold);
            var dialog=new Form {
                Text="Validierungsbericht · "+ProductInfo.Title,
                ClientSize=new Size(Math.Min(900,screen.Width-24),Math.Min(780,screen.Height-54)),
                MinimumSize=new Size(470,350),
                StartPosition=FormStartPosition.CenterParent,MinimizeBox=false,ShowInTaskbar=false,
                AutoScaleMode=AutoScaleMode.Dpi,Font=SystemFonts.MessageBoxFont
            };
            dialog.Disposed+=delegate {titleFont.Dispose();statusFont.Dispose();};
            try {
                WindowBranding.Apply(dialog);
                bool hasFindings=report.Findings.Count>0;
                bool hasCriteriaNotice=!String.IsNullOrEmpty(criteriaNotice);
                int rowOffset=hasCriteriaNotice ? 1 : 0;
                int rows=9+rowOffset;
                int detailsRow=7+rowOffset;
                var body=new Panel {AccessibleName="Prüfbericht",Dock=DockStyle.Fill,AutoScroll=true,TabStop=true};
                var layout=new TableLayoutPanel {
                    Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,
                    ColumnCount=1,RowCount=rows,Padding=new Padding(14)
                };
                layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
                for(int row=0;row<rows;row++)
                    layout.RowStyles.Add(new RowStyle(row==detailsRow ? SizeType.Absolute : SizeType.AutoSize,row==detailsRow ? 240 : 0));
                body.Controls.Add(layout);
                dialog.Controls.Add(body);
                var title=Heading("Validierungsbericht",titleFont);
                title.Padding=new Padding(12,9,12,9);
                title.BackColor=SystemInformation.HighContrast ? SystemColors.Highlight : WindowBranding.Dark;
                title.ForeColor=SystemInformation.HighContrast ? SystemColors.HighlightText : Color.White;
                layout.Controls.Add(title,0,0);
                var status=Heading(report.SummaryWithCounts,statusFont);
                status.Padding=new Padding(12,7,12,7);
                if(!SystemInformation.HighContrast) {
                    status.BackColor=report.Status==CheckStatus.Valid ? Color.FromArgb(225,243,231) :
                        (report.Status==CheckStatus.Invalid ? Color.FromArgb(252,232,230) : Color.FromArgb(245,239,222));
                    status.ForeColor=WindowBranding.Ink;
                }
                layout.Controls.Add(status,0,1);

                Label criteriaLabel=null;
                if(hasCriteriaNotice) {
                    criteriaLabel=Heading(criteriaNotice,SystemFonts.MessageBoxFont);
                    criteriaLabel.Padding=new Padding(12,5,12,5);
                    if(!SystemInformation.HighContrast) {
                        criteriaLabel.BackColor=WindowBranding.Surface;
                        criteriaLabel.ForeColor=Color.FromArgb(88,82,71);
                    }
                    layout.Controls.Add(criteriaLabel,0,2);
                }

                layout.Controls.Add(Section("Basisinformationen",statusFont),0,2+rowOffset);
                var fields=new TableLayoutPanel {AccessibleName="Basisinformationen",AutoSize=true,Dock=DockStyle.Top,ColumnCount=2,RowCount=metadata.Count};
                fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
                for(int i=0;i<metadata.Count;i++) AddMetadata(fields,i,metadata[i].Key,metadata[i].Value);
                layout.Controls.Add(fields,0,3+rowOffset);

                layout.Controls.Add(Section(report.FindingsTruncated ? "Prüfübersicht (Befunde gekürzt)" : "Prüfübersicht",statusFont),0,4+rowOffset);
                layout.Controls.Add(OverviewTable(overview),0,5+rowOffset);

                string heading=String.IsNullOrEmpty(report.Counts)?"Prüfdetails":"Prüfdetails · "+report.Counts;
                layout.Controls.Add(Section(heading,statusFont),0,6+rowOffset);
                if(hasFindings) {
                    bool isRestricted=isHybrid && HybridXmlResult.IsRestrictedReport(report);
                    bool isHybridXRechnung=isHybrid && ValidationOverview.IsHybridXRechnung(report);
                    var detailHost=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=1,RowCount=3,Margin=Padding.Empty};
                    detailHost.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                    detailHost.RowStyles.Add(new RowStyle(SizeType.Percent,60));
                    detailHost.RowStyles.Add(new RowStyle(SizeType.Percent,40));

                    var filterBar=new FlowLayoutPanel {AutoSize=true,Dock=DockStyle.Top,WrapContents=false,Margin=new Padding(0,2,0,4)};
                    var filterLabel=new Label {Text="Schweregrad:",AutoSize=true,Margin=new Padding(0,5,6,0)};
                    var filter=new ComboBox {DropDownStyle=ComboBoxStyle.DropDownList,Width=150,AccessibleName="Schweregradfilter"};
                    filter.Items.AddRange(new object[]{"Alle","Fehler","Warnungen","Hinweise"});
                    filter.SelectedIndex=0;
                    var countLabel=new Label {AutoSize=true,Margin=new Padding(10,5,0,0)};
                    filterBar.Controls.AddRange(new Control[]{filterLabel,filter,countLabel});

                    var findingsGrid=FindingsTable(report.Findings,isHybrid,isRestricted,isHybridXRechnung,"Alle",countLabel);
                    filter.SelectedIndexChanged+=delegate {
                        PopulateFindings(findingsGrid,report.Findings,isHybrid,isRestricted,isHybridXRechnung,filter.SelectedItem as string??"Alle",countLabel);
                    };

                    var summaryBox=new TextBox {
                        AccessibleName="Prüfdetails",Text=displayDetails,ReadOnly=true,Multiline=true,
                        ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill
                    };
                    detailHost.Controls.Add(filterBar,0,0);
                    detailHost.Controls.Add(findingsGrid,0,1);
                    detailHost.Controls.Add(summaryBox,0,2);
                    layout.Controls.Add(detailHost,0,detailsRow);
                } else {
                    layout.Controls.Add(new TextBox {
                        AccessibleName="Prüfdetails",Text=displayDetails,ReadOnly=true,Multiline=true,
                        ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill
                    },0,detailsRow);
                }
                var notice=Heading(CheckReport.Notice,SystemFonts.MessageBoxFont);
                layout.Controls.Add(notice,0,8+rowOffset);
                layout.SizeChanged+=delegate {
                    int width=Math.Max(120,layout.ClientSize.Width-layout.Padding.Horizontal-12);
                    notice.MaximumSize=new Size(width,0);
                    status.MaximumSize=new Size(width,0);
                    if(criteriaLabel!=null) criteriaLabel.MaximumSize=new Size(width,0);
                };

                var buttons=new FlowLayoutPanel {
                    AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Bottom,
                    Padding=new Padding(8,4,8,4),FlowDirection=FlowDirection.RightToLeft,
                    WrapContents=true,BackColor=WindowBranding.Surface
                };
                var close=new Button {Text="Schließen",AutoSize=true,DialogResult=DialogResult.Cancel};
                close.Click+=delegate {if(!dialog.Modal) dialog.Close();};
                var save=new Button {Text="Prüfbericht speichern …",AutoSize=true};
                var savePdf=new Button {Text="Als PDF speichern …",AutoSize=true};
                var savePdfA=new Button {Text="Als PDF/A-2b speichern …",AutoSize=true};
                var pdf=new Button {Text="Als PDF drucken …",AutoSize=true};
                var xml=new Button {Text="Validator-XML speichern …",AutoSize=true};
                var csv=new Button {Text="Befunde als CSV …",AutoSize=true};
                var saveBundle=new Button {Text="Rechnung & Prüfbericht speichern …",AutoSize=true};
                saveBundle.Click+=delegate {SaveInvoiceAndReport(dialog,invoice,identity,isHybrid,reportHtml,printBody);};
                savePdf.Click+=delegate {
                    string baseName=ViewerForm.BuildEffectiveBaseName(invoice,identity);
                    ValidationReportPrint.SaveHtmlPdfOrFallback(dialog,reportHtml,printBody,baseName+ValidationReportExport.ReportPdfSuffix,TryConfiguredFolder());
                };
                savePdfA.Click+=delegate {
                    string baseName=ViewerForm.BuildEffectiveBaseName(invoice,identity);
                    SavePdfA2b(dialog,report,metadata,overview,isHybrid,baseName+"_Pruefbericht_PDFA2b.pdf",TryConfiguredFolder());
                };
                pdf.Click+=delegate {ValidationReportPrint.SavePdf(dialog,printBody);};
                save.Click+=delegate {
                    string baseName=ViewerForm.BuildEffectiveBaseName(invoice,identity);
                    Save(dialog,export,false,baseName+"_Pruefbericht.txt",TryConfiguredFolder());
                };
                xml.Click+=delegate {SaveRawReports(dialog,report.RawReports);};
                csv.Click+=delegate {
                    string baseName=ViewerForm.BuildEffectiveBaseName(invoice,identity);
                    Save(dialog,ValidationCsv.Write(report,metadata),true,baseName+"_Pruefbefunde.csv",TryConfiguredFolder());
                };
                foreach(var button in new[]{close,saveBundle,save,savePdf,savePdfA,pdf,xml,csv}) WindowBranding.StyleButton(button,button==close);
                buttons.Controls.Add(close);
                buttons.Controls.Add(saveBundle);
                buttons.Controls.Add(save);
                buttons.Controls.Add(savePdfA);
                buttons.Controls.Add(savePdf);
                buttons.Controls.Add(pdf);
                buttons.Controls.Add(xml);
                buttons.Controls.Add(csv);
                dialog.Controls.Add(buttons);
                dialog.CancelButton=close;
                dialog.Shown+=delegate {
                    close.Focus();
                    body.AutoScrollPosition=Point.Empty;
                };
                return dialog;
            } catch {
                dialog.Dispose();
                throw;
            }
        }

        private static string ComputeSha256(byte[] bytes) {
            if(bytes==null || bytes.Length==0) return "nicht verfügbar";
            using(var sha=SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-","").ToLowerInvariant();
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

        private static Label Section(string text,Font font) {
            var label=Heading(text,font);
            label.Padding=new Padding(8,4,8,4);
            label.BackColor=WindowBranding.AccentSoft;
            label.ForeColor=SystemInformation.HighContrast ? SystemColors.HighlightText : WindowBranding.Ink;
            return label;
        }

        private static void AddMetadata(TableLayoutPanel panel,int row,string name,string value) {
            var left=new Label {Text=name,AutoSize=true,Dock=DockStyle.Fill,UseMnemonic=false,Margin=Padding.Empty,Padding=new Padding(8,3,14,3)};
            var right=new Label {Text=value,AutoEllipsis=true,Dock=DockStyle.Fill,UseMnemonic=false,Margin=Padding.Empty,Padding=new Padding(8,3,4,3)};
            if(!SystemInformation.HighContrast) {
                var shade=row%2==0?WindowBranding.Surface:SystemColors.Window;
                left.BackColor=right.BackColor=shade;left.ForeColor=right.ForeColor=SystemColors.WindowText;
            }
            panel.Controls.Add(left,0,row);panel.Controls.Add(right,1,row);
        }

        private static DataGridView OverviewTable(IList<ValidationAreaSummary> areas) {
            var grid=new DataGridView {
                AccessibleName="Prüfübersicht",Dock=DockStyle.Top,Height=Math.Min(190,34+24*areas.Count),
                AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,ReadOnly=true,RowHeadersVisible=false,
                AllowUserToAddRows=false,AllowUserToDeleteRows=false,AllowUserToResizeRows=false,
                BackgroundColor=SystemColors.Window,AutoGenerateColumns=false
            };
            WindowBranding.StyleGrid(grid);
            grid.Columns.Add(new DataGridViewTextBoxColumn {HeaderText="Prüfbereich",FillWeight=34,SortMode=DataGridViewColumnSortMode.NotSortable});
            grid.Columns.Add(new DataGridViewTextBoxColumn {HeaderText="Status",FillWeight=33,SortMode=DataGridViewColumnSortMode.NotSortable});
            foreach(var header in new[]{"Fehler","Warnungen","Hinweise"})
                grid.Columns.Add(new DataGridViewTextBoxColumn {HeaderText=header,FillWeight=11,
                    MinimumWidth=header=="Warnungen"?72:55,SortMode=DataGridViewColumnSortMode.NotSortable,
                    DefaultCellStyle=new DataGridViewCellStyle {Alignment=DataGridViewContentAlignment.MiddleCenter}});
            foreach(var area in areas) {
                var row=grid.Rows[grid.Rows.Add(area.Name,area.StatusText,area.Errors,area.Warnings,area.Hints)];
                if(SystemInformation.HighContrast) continue;
                Color statusBack=SystemColors.Window;
                switch(area.Status) {
                    case ValidationAreaStatus.Passed: statusBack=Color.FromArgb(235,247,239);break;
                    case ValidationAreaStatus.Failed: statusBack=Color.FromArgb(249,226,228);break;
                    case ValidationAreaStatus.Warnings: statusBack=Color.FromArgb(255,244,211);break;
                    case ValidationAreaStatus.NotChecked: statusBack=Color.FromArgb(245,239,222);break;
                    case ValidationAreaStatus.NotApplicable: statusBack=Color.FromArgb(240,242,245);break;
                }
                row.Cells[1].Style.BackColor=statusBack;
                row.Cells[2].Style.BackColor=area.Errors==0 ? Color.FromArgb(235,247,239) : Color.FromArgb(249,226,228);
                row.Cells[3].Style.BackColor=area.Warnings==0 ? Color.FromArgb(235,247,239) : Color.FromArgb(255,244,211);
                row.Cells[4].Style.BackColor=area.Hints==0 ? Color.FromArgb(235,247,239) : Color.FromArgb(223,241,251);
            }
            grid.ClearSelection();
            return grid;
        }

        private static DataGridView FindingsTable(IList<ValidationFinding> findings,bool isHybrid,bool isRestricted,bool isHybridXRechnung,string filterLevel,Label countLabel) {
            var grid=new DataGridView {
                AccessibleName="Detailbefunde",Dock=DockStyle.Fill,ReadOnly=true,RowHeadersVisible=false,
                AllowUserToAddRows=false,AllowUserToDeleteRows=false,AllowUserToResizeRows=false,
                AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,BackgroundColor=SystemColors.Window,
                AutoGenerateColumns=false
            };
            WindowBranding.StyleGrid(grid);
            grid.Columns.Add(new DataGridViewTextBoxColumn {HeaderText="Schweregrad",FillWeight=12,SortMode=DataGridViewColumnSortMode.NotSortable});
            grid.Columns.Add(new DataGridViewTextBoxColumn {HeaderText="Prüfbereich",FillWeight=22,SortMode=DataGridViewColumnSortMode.NotSortable});
            grid.Columns.Add(new DataGridViewTextBoxColumn {HeaderText="Regel-ID",FillWeight=14,SortMode=DataGridViewColumnSortMode.NotSortable});
            grid.Columns.Add(new DataGridViewTextBoxColumn {HeaderText="Fundstelle / XML-Pfad",FillWeight=20,SortMode=DataGridViewColumnSortMode.NotSortable});
            grid.Columns.Add(new DataGridViewTextBoxColumn {HeaderText="Erläuterung / Meldung",FillWeight=32,SortMode=DataGridViewColumnSortMode.NotSortable});
            PopulateFindings(grid,findings,isHybrid,isRestricted,isHybridXRechnung,filterLevel,countLabel);
            return grid;
        }

        private static void PopulateFindings(DataGridView grid,IList<ValidationFinding> findings,bool isHybrid,bool isRestricted,bool isHybridXRechnung,string filterLevel,Label countLabel) {
            grid.Rows.Clear();
            int shown=0;
            foreach(var f in findings) {
                string level=f.GermanLevel;
                if(filterLevel=="Fehler" && level!="Fehler") continue;
                if(filterLevel=="Warnungen" && level!="Warnung") continue;
                if(filterLevel=="Hinweise" && level!="Hinweis" && level!="Nicht ausgewiesen") continue;
                string area=ValidationOverview.AreaForFinding(f,isHybrid,isRestricted,isHybridXRechnung);
                string text=String.IsNullOrEmpty(f.Explanation) ? f.Message : f.Explanation+" — Original: "+f.Message;
                string rule=String.IsNullOrWhiteSpace(f.Rule) ? "ohne Regelnummer" : f.Rule;
                string loc=String.IsNullOrWhiteSpace(f.Location) ? "nicht ausgewiesen" : f.Location;
                grid.Rows.Add(level,area,rule,loc,text);
                shown++;
            }
            if(countLabel!=null) countLabel.Text=shown+" von "+findings.Count+" Befunden";
            grid.ClearSelection();
        }

        private static string BuildCustomCriteriaNotice(CheckReport report) {
            try {
                WorkflowSettings settings=WorkflowConfigStore.Load();
                ValidationCriteria criteria=settings!=null ? settings.Criteria : null;
                if(!HasCustomCriteria(criteria)) return null;
                WorkflowDecision decision=ValidationDecisionEvaluator.Evaluate(report,criteria);
                var text=new StringBuilder("Eigene Prüfkriterien aktiv: ");
                text.Append(decision.Summary);
                if(decision.Reasons!=null && decision.Reasons.Count>0) {
                    text.Append(" — ");
                    for(int i=0;i<decision.Reasons.Count;i++) {
                        if(i>0) text.Append(' ');
                        text.Append(decision.Reasons[i]);
                    }
                }
                text.Append(" (Offizielles Prüfergebnis oben bleibt unverändert.)");
                return text.ToString();
            } catch(Exception error) when(error is IOException || error is UnauthorizedAccessException || error is ArgumentException || error is InvalidDataException || error is System.Security.SecurityException) {
                Diagnostics.Write("custom validation criteria unavailable",error);
                return null;
            }
        }

        private static bool HasCustomCriteria(ValidationCriteria criteria) {
            if(criteria==null) return false;
            return criteria.TreatWarningsAsErrors ||
                criteria.TreatBasicProfilesAsErrors ||
                criteria.TreatUnsupportedAsErrors ||
                (criteria.IgnoredRuleIds!=null && criteria.IgnoredRuleIds.Count>0);
        }

        private static string TryConfiguredFolder() {
            try {
                return ViewerForm.ReadEffectiveStorageFolder();
            } catch(Exception error) when(error is IOException || error is UnauthorizedAccessException || error is ArgumentException || error is System.Security.SecurityException) {
                return null;
            }
        }

        private static void SaveInvoiceAndReport(Form dialog,Invoice invoice,string[] identity,bool isHybrid,string reportHtml,string printBody) {
            const string title="Rechnung & Prüfbericht speichern";
            byte[] originalBytes=invoice!=null ? (invoice.OriginalBytes??invoice.OriginalPdf) : null;
            if(originalBytes==null || originalBytes.Length==0) {
                MessageBox.Show(dialog,"Für diese Rechnung liegen keine Originaldaten zum Speichern vor.",
                    title,MessageBoxButtons.OK,MessageBoxIcon.Information);
                return;
            }
            bool canViz=invoice.Document!=null && GermanInvoice.IsSupported(invoice.Document.DocumentElement);
            bool canEmbeddedXml=isHybrid && invoice.OriginalPdf!=null && invoice.Document!=null;
            StorageTemplate activeStorage=ViewerForm.TryGetActiveDefaultStorage();
            string configured=TryConfiguredFolder();

            string targetFolderInput;
            bool includeReportPdf=true;
            bool includeVizPdf=activeStorage!=null && activeStorage.SaveDataVisualizationPdf && canViz;
            bool includeEmbeddedXml=activeStorage!=null && activeStorage.SaveEmbeddedZugferdXml && canEmbeddedXml;

            using(var chooser=new Form {
                Text=title,Width=590,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,
                StartPosition=FormStartPosition.CenterParent,FormBorderStyle=FormBorderStyle.FixedDialog,
                MinimizeBox=false,MaximizeBox=false,ShowInTaskbar=false,
                AutoScaleMode=AutoScaleMode.Dpi,Font=SystemFonts.MessageBoxFont
            }) {
                WindowBranding.Apply(chooser);
                var layout=new TableLayoutPanel {
                    Dock=DockStyle.Fill,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,
                    ColumnCount=1,Padding=new Padding(14)
                };
                layout.Controls.Add(new Label {
                    Text="Wählen Sie den Zielordner und die zu speichernden Dateien (keine Überschreibung vorhandener Dateien):",
                    AutoSize=true,MaximumSize=new Size(540,0),Margin=new Padding(0,0,0,8)
                });
                var folderRow=new FlowLayoutPanel {AutoSize=true,WrapContents=false,Margin=new Padding(0,0,0,10)};
                var folderBox=new TextBox {Width=415,Text=configured??"",AccessibleName="Zielordner"};
                var browse=new Button {Text="Ordner wählen …",AutoSize=true};
                WindowBranding.StyleButton(browse);
                browse.Click+=delegate {
                    using(var folderDialog=new FolderBrowserDialog {
                        Description="Zielordner für Rechnungsbündel wählen",
                        ShowNewFolderButton=true,
                        SelectedPath=folderBox.Text
                    }) {
                        if(folderDialog.ShowDialog(chooser)==DialogResult.OK) folderBox.Text=folderDialog.SelectedPath;
                    }
                };
                folderRow.Controls.Add(folderBox);
                folderRow.Controls.Add(browse);
                layout.Controls.Add(folderRow);

                var chkOriginal=new CheckBox {
                    Text="Originalrechnung (unverändert, Pflichtbestandteil)",
                    AutoSize=true,Checked=true,Enabled=false,Margin=new Padding(0,2,0,4)
                };
                var chkReportPdf=new CheckBox {
                    Text="PDF-Prüfbericht (WebView2 / Fallback Microsoft Print to PDF)",
                    AutoSize=true,Checked=includeReportPdf,Margin=new Padding(0,2,0,4)
                };
                var chkVizPdf=new CheckBox {
                    Text=canViz ? "Datenvisualisierung als PDF" : "Datenvisualisierung als PDF (für dieses Format nicht verfügbar)",
                    AutoSize=true,Enabled=canViz,Checked=includeVizPdf,Margin=new Padding(0,2,0,4)
                };
                var chkXml=new CheckBox {
                    Text=canEmbeddedXml ? "Eingebettetes ZUGFeRD-XML (Original-PDF bleibt unverändert)" : "Eingebettetes ZUGFeRD-XML (nur bei Hybrid-PDF verfügbar)",
                    AutoSize=true,Enabled=canEmbeddedXml,Checked=includeEmbeddedXml,Margin=new Padding(0,2,0,8)
                };
                layout.Controls.Add(chkOriginal);
                layout.Controls.Add(chkReportPdf);
                layout.Controls.Add(chkVizPdf);
                layout.Controls.Add(chkXml);

                var buttons=new FlowLayoutPanel {AutoSize=true,FlowDirection=FlowDirection.RightToLeft,Dock=DockStyle.Fill,Margin=new Padding(0,6,0,0)};
                var cancel=new Button {Text="Abbrechen",AutoSize=true,DialogResult=DialogResult.Cancel};
                var confirm=new Button {Text="Speichern",AutoSize=true};
                WindowBranding.StyleButton(confirm,true);
                WindowBranding.StyleButton(cancel);
                confirm.Click+=delegate {
                    if(String.IsNullOrWhiteSpace(folderBox.Text) || !Directory.Exists(folderBox.Text.Trim())) {
                        MessageBox.Show(chooser,"Bitte einen vorhandenen lokalen Zielordner wählen.",
                            title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
                        return;
                    }
                    chooser.DialogResult=DialogResult.OK;
                };
                buttons.Controls.Add(cancel);
                buttons.Controls.Add(confirm);
                layout.Controls.Add(buttons);
                chooser.Controls.Add(layout);
                chooser.AcceptButton=confirm;
                chooser.CancelButton=cancel;
                if(chooser.ShowDialog(dialog)!=DialogResult.OK) return;

                targetFolderInput=folderBox.Text.Trim();
                includeReportPdf=chkReportPdf.Checked;
                includeVizPdf=chkVizPdf.Enabled && chkVizPdf.Checked;
                includeEmbeddedXml=chkXml.Enabled && chkXml.Checked;
            }

            try {
                string targetFolder=JobProtocol.LocalDirectory(targetFolderInput);
                string vizHtml=null;
                if(includeVizPdf) {
                    vizHtml=GermanInvoice.Render(invoice.Document.DocumentElement,false);
                }
                byte[] embeddedXml=null;
                if(includeEmbeddedXml) {
                    embeddedXml=BoundedPdfWorker.ExtractXml(invoice.OriginalPdf);
                }
                string baseName=ViewerForm.BuildEffectiveBaseName(invoice,identity);
                string ext=ValidationReportExport.OriginalExtension(invoice.Name,isHybrid);
                string originalPath, reportPath, visualizationPath, embeddedXmlPath;
                ValidationReportExport.AvailableBundlePaths(targetFolder,baseName,ext,
                    includeReportPdf,includeVizPdf,includeEmbeddedXml,
                    out originalPath,out reportPath,out visualizationPath,out embeddedXmlPath);

                var saved=new List<string>();
                var issues=new List<string>();
                bool usedReportFallback=false;

                ValidationReportExport.SaveBytesWithoutOverwrite(originalPath,originalBytes);
                saved.Add(Path.GetFileName(originalPath));

                if(includeReportPdf && reportPath!=null) {
                    string reportErr=null;
                    if(!String.IsNullOrWhiteSpace(reportHtml) && HtmlPdfExporter.TryRenderHtmlToPdf(reportHtml,reportPath,out reportErr)) {
                        saved.Add(Path.GetFileName(reportPath));
                    } else if(!String.IsNullOrEmpty(printBody) && ValidationReportPrint.IsPdfPrinterAvailable()) {
                        try {
                            ValidationReportExport.SavePdfWithoutOverwrite(reportPath,target=>ValidationReportPrint.PrintToPdfFile(printBody,target));
                            saved.Add(Path.GetFileName(reportPath));
                            usedReportFallback=true;
                        } catch(Exception fallbackError) {
                            Diagnostics.Write("bundle report pdf fallback failed",fallbackError);
                            issues.Add("PDF-Prüfbericht: "+fallbackError.Message);
                        }
                    } else {
                        issues.Add("PDF-Prüfbericht: "+(String.IsNullOrEmpty(reportErr) ? "Weder WebView2-PDF-Export noch Microsoft Print to PDF verfügbar." : reportErr));
                    }
                }

                if(includeVizPdf && visualizationPath!=null) {
                    string vizErr=null;
                    if(!String.IsNullOrWhiteSpace(vizHtml) && HtmlPdfExporter.TryRenderHtmlToPdf(vizHtml,visualizationPath,out vizErr)) {
                        saved.Add(Path.GetFileName(visualizationPath));
                    } else {
                        issues.Add("Datenvisualisierung (PDF): "+(String.IsNullOrEmpty(vizErr) ? "WebView2-PDF-Export nicht verfügbar." : vizErr));
                    }
                }

                if(includeEmbeddedXml && embeddedXmlPath!=null) {
                    try {
                        ValidationReportExport.SaveBytesWithoutOverwrite(embeddedXmlPath,embeddedXml);
                        saved.Add(Path.GetFileName(embeddedXmlPath));
                    } catch(Exception xmlError) {
                        Diagnostics.Write("bundle embedded xml save failed",xmlError);
                        issues.Add("Eingebettetes ZUGFeRD-XML: "+xmlError.Message);
                    }
                }

                var summary=new StringBuilder();
                summary.Append("Folgende Dateien wurden ohne Überschreibung gespeichert:\r\n\r\n");
                foreach(string file in saved) summary.Append("• ").AppendLine(file);
                if(usedReportFallback)
                    summary.AppendLine("\r\nHinweis: Der PDF-Prüfbericht wurde über den Fallback 'Microsoft Print to PDF' erzeugt.");
                if(includeEmbeddedXml && embeddedXmlPath!=null && saved.Contains(Path.GetFileName(embeddedXmlPath)))
                    summary.AppendLine("\r\nHinweis: Das ursprüngliche Hybrid-PDF bleibt vollständig unverändert.");
                if(issues.Count>0) {
                    summary.AppendLine("\r\nNicht gespeicherte Bestandteile:");
                    foreach(string issue in issues) summary.Append("• ").AppendLine(issue);
                }
                MessageBox.Show(dialog,summary.ToString().TrimEnd(),title,MessageBoxButtons.OK,
                    issues.Count>0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
            } catch(Exception error) {
                Diagnostics.Write("validation bundle save failed",error);
                MessageBox.Show(dialog,"Das Rechnungsbündel konnte nicht vollständig gespeichert werden. "+error.Message,
                    title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }

        private static void SaveRawReports(Form dialog,IList<KeyValuePair<string,byte[]>> rawReports) {
            if(rawReports==null || rawReports.Count==0) {
                MessageBox.Show(dialog,"Für diese Prüfung liegt kein maschinenlesbarer Originalbericht des Validators vor.",
                    "Validator-XML speichern",MessageBoxButtons.OK,MessageBoxIcon.Information);
                return;
            }
            foreach(var entry in rawReports) {
                try {
                    using(var chooser=new SaveFileDialog {
                        Title="Originalbericht des Validators speichern (keine Überschreibung)",FileName=entry.Key,
                        Filter="XML-Datei|*.xml",OverwritePrompt=false,RestoreDirectory=true
                    }) {
                        if(chooser.ShowDialog(dialog)!=DialogResult.OK) continue;
                        using(var stream=new FileStream(chooser.FileName,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                            stream.Write(entry.Value,0,entry.Value.Length);
                    }
                } catch(Exception error) {
                    Diagnostics.Write("validator raw xml save failed",error);
                    MessageBox.Show(dialog,"Der Originalbericht konnte nicht gespeichert werden. Bitte einen neuen Namen und einen schreibbaren Ordner wählen.",
                        "Validator-XML speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                }
            }
        }

        internal static void SavePdfA2b(Form owner,CheckReport report,IList<KeyValuePair<string,string>> metadata,IList<ValidationAreaSummary> overview,bool isHybrid,string defaultName,string initialDirectory) {
            try {
                using(var chooser=new SaveFileDialog {
                    Title="Prüfbericht als PDF/A-2b speichern (keine Überschreibung)",
                    FileName=String.IsNullOrWhiteSpace(defaultName) ? "Pruefbericht_PDFA2b.pdf" : defaultName,
                    InitialDirectory=String.IsNullOrEmpty(initialDirectory) ? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) : initialDirectory,
                    Filter="PDF/A-2b-Datei|*.pdf",OverwritePrompt=false,RestoreDirectory=true
                }) {
                    if(chooser.ShowDialog(owner)!=DialogResult.OK) return;
                    if(File.Exists(chooser.FileName) || Directory.Exists(chooser.FileName)) {
                        MessageBox.Show(owner,"Die gewählte Datei existiert bereits. Bitte einen neuen Dateinamen wählen.",
                            "Als PDF/A-2b speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                        return;
                    }
                    PdfPostProcessor.WriteValidationReportPdfA2b(chooser.FileName,report,metadata,overview,isHybrid);
                    MessageBox.Show(owner,"Der Prüfbericht wurde als PDF/A-2b gespeichert (erzeugt mit PDFsharp 6.2.4, MIT).",
                        "Als PDF/A-2b speichern",MessageBoxButtons.OK,MessageBoxIcon.Information);
                }
            } catch(Exception error) {
                Diagnostics.Write("pdf/a-2b export failed",error);
                MessageBox.Show(owner,"Der PDF/A-2b-Prüfbericht konnte nicht erstellt werden: "+error.Message,
                    "Als PDF/A-2b speichern",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }

        private static void Save(Form dialog,string contents,bool csv,string defaultName=null,string initialDirectory=null) {
            try {
                using(var chooser=new SaveFileDialog {
                    Title="Prüfbericht speichern (keine Überschreibung)",
                    FileName=String.IsNullOrEmpty(defaultName)?(csv?"Prüfbefunde.csv":"Prüfbericht.txt"):defaultName,
                    InitialDirectory=String.IsNullOrEmpty(initialDirectory)?Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments):initialDirectory,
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
