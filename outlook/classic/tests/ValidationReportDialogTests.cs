using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using System.Reflection;
using System.Windows.Forms;
using System.Xml;
using EInvoiceViewer.OutlookClassic;

internal static class ValidationReportDialogTests {
    [STAThread] private static int Main() {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        try {
            Test("Valid","Gültig nach geprüftem Profil");
            Test("Invalid","Ungültig nach geprüftem Profil");
            Test("Technical","Technisch nicht prüfbar");
            Test("NotChecked","Nicht geprüft");
            TestPagination();
            TestReadingPaneBar();
            Console.WriteLine("Validation dialog: four states, structured metadata, result summary, CSV action, PDF pagination, ReadingPaneBar, read-only details and Close passed.");
            return 0;
        } catch(Exception error) {Console.Error.WriteLine(error);return 1;}
    }

    private static void TestReadingPaneBar() {
        using(var bar=new ReadingPaneBar()) {
            if(bar.AutoScaleMode!=AutoScaleMode.Dpi)
                throw new InvalidOperationException("ReadingPaneBar must use AutoScaleMode.Dpi.");
            var all=new List<Control>();
            Collect(bar,all);
            Button reportBtn=all.Find(c=>c is Button && c.Text=="Prüfbericht") as Button;
            Button showBtn=all.Find(c=>c is Button && c.Text=="Rechnung anzeigen") as Button;
            Button archiveBtn=all.Find(c=>c is Button && c.Text=="Ablegen") as Button;
            Button checkBtn=all.Find(c=>c is Button && c.Text=="Anlagen prüfen") as Button;
            if(reportBtn==null || showBtn==null || archiveBtn==null || checkBtn==null)
                throw new InvalidOperationException("ReadingPaneBar buttons missing.");
            if(bar.Status!=ReadingPaneStatus.NotChecked || reportBtn.Visible)
                throw new InvalidOperationException("Initial state must be NotChecked with hidden report button.");
            bar.SetStatus(ReadingPaneStatus.Valid,"1 gültige Rechnung");
            if(!reportBtn.Visible || !reportBtn.Enabled || !showBtn.Visible || !archiveBtn.Visible)
                throw new InvalidOperationException("Valid status must show report, invoice, and archive actions.");
            bar.SetStatus(ReadingPaneStatus.NoInvoice,"Keine E-Rechnung erkannt");
            if(reportBtn.Visible || showBtn.Visible || archiveBtn.Visible || !checkBtn.Enabled)
                throw new InvalidOperationException("NoInvoice status must only keep check button.");
        }
    }

    private static void Test(string state,string expectedStatus) {
        const string file="Synthetische-Rechnung.xml", profile="Synthetisches Testprofil",
            details="Synthetische Meldung für diesen Dialogtest.";
        Assembly viewer=typeof(Invoice).Assembly;
        const string ns="EInvoiceViewer.OutlookClassic.";
        Type checkReport=viewer.GetType(ns+"CheckReport",true);
        object status=Enum.Parse(viewer.GetType(ns+"CheckStatus",true),state);
        object report=Activator.CreateInstance(checkReport,BindingFlags.Instance|BindingFlags.NonPublic,
            null,new object[]{status,profile,details},null);
        if(state=="Invalid") {
            Type finding=viewer.GetType(ns+"ValidationFinding",true);
            Array examples=Array.CreateInstance(finding,2);
            examples.SetValue(Activator.CreateInstance(finding,BindingFlags.Instance|BindingFlags.NonPublic,null,
                new object[]{"BR-CO-16","error","Testsumme",null,"XML-Regeln"},null),0);
            examples.SetValue(Activator.CreateInstance(finding,BindingFlags.Instance|BindingFlags.NonPublic,null,
                new object[]{"BR-CO-17","warning","Teststeuer",null,"XML-Regeln"},null),1);
            report=Activator.CreateInstance(checkReport,BindingFlags.Instance|BindingFlags.NonPublic,null,
                new object[]{status,profile,details,null,examples,false},null);
        }
        var doc=new XmlDocument {XmlResolver=null};
        doc.LoadXml("<Invoice xmlns='urn:oasis:names:specification:ubl:schema:xsd:Invoice-2' "+
            "xmlns:cbc='urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2' "+
            "xmlns:cac='urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2'>"+
            "<cbc:ID>TEST-001</cbc:ID><cbc:IssueDate>2026-01-02</cbc:IssueDate>"+
            "<cac:AccountingSupplierParty><cac:Party><cac:PartyLegalEntity><cbc:RegistrationName>Testlieferant</cbc:RegistrationName>"+
            "</cac:PartyLegalEntity></cac:Party></cac:AccountingSupplierParty></Invoice>");
        var invoice=new Invoice {Name=file,Document=doc,OriginalBytes=Encoding.UTF8.GetBytes("<Invoice/>")};
        Type dialogType=viewer.GetType(ns+"ValidationReportDialog",true);
        MethodInfo show=dialogType.GetMethod("Show",BindingFlags.Static|BindingFlags.NonPublic);
        MethodInfo build=dialogType.GetMethod("BuildDialog",BindingFlags.Static|BindingFlags.NonPublic);

        Exception problem=null;
        using(var timer=new Timer {Interval=100}) {
            timer.Tick+=delegate {
                Form dialog=null;
                if(dialog==null) foreach(Form f in Application.OpenForms) if(f.Text=="Validierungsbericht · Belegvisier") {dialog=f;break;}
                if(dialog==null) return;
                timer.Stop();
                try {
                    var all=new List<Control>();
                    Collect(dialog,all);
                    if(!all.Exists(c=>c.Text.StartsWith(expectedStatus,StringComparison.Ordinal)))
                        throw new InvalidOperationException("Missing status: "+expectedStatus);
                    foreach(string expected in new[]{file,profile,"XML-Rechnung (UBL)","OASIS UBL","Zeitpunkt","SHA-256 (Original)","PDF/XML-Abgleich","Prüfdetails","Basisinformationen","Prüfübersicht","Testlieferant","TEST-001","02.01.2026"})
                        if(!all.Exists(c=>c.Text==expected)) throw new InvalidOperationException("Missing: "+expected);
                    if(!all.Exists(c=>c is TextBox && ((TextBox)c).ReadOnly && c.Text.StartsWith(details,StringComparison.Ordinal) && c.Height>0))
                        throw new InvalidOperationException("Missing readable details.");
                    if(!all.Exists(c=>c is Button && c.Text.StartsWith("Prüfbericht speichern",StringComparison.Ordinal)))
                        throw new InvalidOperationException("Missing TXT export.");
                    if(!all.Exists(c=>c is Button && c.Text=="Rechnung & Prüfbericht speichern …"))
                        throw new InvalidOperationException("Missing combined invoice + report export.");
                    if(!all.Exists(c=>c is Button && c.Text.StartsWith("Als PDF speichern",StringComparison.Ordinal)))
                        throw new InvalidOperationException("Missing direct PDF export.");
                    if(!all.Exists(c=>c is Button && c.Text.StartsWith("Als PDF drucken",StringComparison.Ordinal)))
                        throw new InvalidOperationException("Missing PDF print.");
                    if(!all.Exists(c=>c is Button && c.Text.StartsWith("Validator-XML speichern",StringComparison.Ordinal)))
                        throw new InvalidOperationException("Missing raw validator XML export.");
                    if(!all.Exists(c=>c is Button && c.Text.StartsWith("Befunde als CSV",StringComparison.Ordinal)))
                        throw new InvalidOperationException("Missing CSV export.");
                    var grid=all.Find(c=>c is DataGridView && c.AccessibleName=="Prüfübersicht") as DataGridView;
                    if(grid==null || grid.Rows.Count!=5)
                        throw new InvalidOperationException("Prüfübersicht must list all 5 check areas.");
                    if(state=="Invalid") {
                        if(!grid.Rows[1].Cells[0].Value.ToString().Contains("EN 16931") ||
                           grid.Rows[1].Cells[1].Value.ToString()!="Fehlgeschlagen" ||
                           (int)grid.Rows[1].Cells[2].Value!=1 || (int)grid.Rows[1].Cells[3].Value!=1 ||
                           (int)grid.Rows[1].Cells[4].Value!=0)
                            throw new InvalidOperationException("The read-only overview table must count actual outcomes.");
                        var detailsGrid=all.Find(c=>c is DataGridView && c.AccessibleName=="Detailbefunde") as DataGridView;
                        var filter=all.Find(c=>c is ComboBox && c.AccessibleName=="Schweregradfilter") as ComboBox;
                        if(detailsGrid==null || filter==null || detailsGrid.Rows.Count!=2)
                            throw new InvalidOperationException("Missing Detailbefunde grid or severity filter.");
                        filter.SelectedItem="Fehler";
                        if(detailsGrid.Rows.Count!=1 || detailsGrid.Rows[0].Cells[0].Value.ToString()!="Fehler")
                            throw new InvalidOperationException("Severity filter did not filter to errors.");
                        filter.SelectedItem="Warnungen";
                        if(detailsGrid.Rows.Count!=1 || detailsGrid.Rows[0].Cells[0].Value.ToString()!="Warnung")
                            throw new InvalidOperationException("Severity filter did not filter to warnings.");
                        filter.SelectedItem="Alle";
                    } else if(state=="Technical" || state=="NotChecked") {
                        if(grid.Rows[0].Cells[1].Value.ToString()!="Nicht geprüft / technisch unvollständig" ||
                           grid.Rows[3].Cells[1].Value.ToString()!="Nicht zutreffend")
                            throw new InvalidOperationException("Technical/NotChecked must not show false green.");
                    } else if(grid.Rows[0].Cells[1].Value.ToString()!="Bestanden" ||
                              grid.Rows[3].Cells[1].Value.ToString()!="Nicht zutreffend") {
                        throw new InvalidOperationException("Valid XML overview mismatch.");
                    }
                    if(!all.Exists(c=>c is Label && c.Text.Contains("ersetzt keine Prüfung auf Schadsoftware (Virenscan)")))
                        throw new InvalidOperationException("The on-screen report must clarify the scope of validation.");
                    var close=all.Find(c=>c is Button && c.Text=="Schließen") as Button;
                    if(close==null) throw new InvalidOperationException("Missing Close button.");
                    close.PerformClick();
                } catch(Exception error) {problem=error;dialog.Close();}
            };
            timer.Start();
            if(Environment.UserInteractive) show.Invoke(null,new object[]{null,report,invoice});
            else using(var form=(Form)build.Invoke(null,new object[]{null,report,invoice})) Application.Run(form);
        }
        if(problem!=null) throw problem;
    }

    private static void TestPagination() {
        var draw=typeof(Invoice).Assembly.GetType("EInvoiceViewer.OutlookClassic.ValidationReportPrint",true)
            .GetMethod("DrawPage",BindingFlags.Static|BindingFlags.NonPublic);
        using(var surface=new Bitmap(800,1100))
        using(var graphics=Graphics.FromImage(surface))
        using(var font=new Font("Segoe UI",10))
        using(var title=new Font("Segoe UI",15,FontStyle.Bold)) {
            var builder=new StringBuilder("Basisinformationen\r\nPrüfergebnis\r\n");
            for(int i=1;i<=180;i++) builder.Append("Synthetische Meldung ").Append(i).Append(": später prüfen – Testwort ✓.\r\n");
            string body=builder.ToString();
            int offset=0, pages=0;
            while(offset<body.Length) {
                int next=(int)draw.Invoke(null,new object[]{graphics,new Rectangle(40,40,520,710),title,font,body,offset,++pages});
                if(next<=offset || next>body.Length || pages>20)
                    throw new InvalidOperationException("The pagination did not advance correctly.");
                offset=next;
            }
            if(pages<2 || offset!=body.Length) throw new InvalidOperationException("A long report did not use all required pages.");
        }
    }

    private static void Collect(Control parent,List<Control> output) {
        foreach(Control child in parent.Controls) {output.Add(child);Collect(child,output);}
    }
}
