using System;
using System.Collections.Generic;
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
            Console.WriteLine("Validation dialog: four states, metadata, read-only details and Close passed.");
            return 0;
        } catch(Exception error) {Console.Error.WriteLine(error);return 1;}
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
        var doc=new XmlDocument {XmlResolver=null};
        doc.LoadXml("<Invoice xmlns='urn:oasis:names:specification:ubl:schema:xsd:Invoice-2'/>");
        var invoice=new Invoice {Name=file,Document=doc};
        MethodInfo show=viewer.GetType(ns+"ValidationReportDialog",true).GetMethod("Show",BindingFlags.Static|BindingFlags.NonPublic);

        Exception problem=null;
        using(var timer=new Timer {Interval=100}) {
            timer.Tick+=delegate {
                Form dialog=Application.OpenForms["Validierungsbericht"];
                if(dialog==null) foreach(Form f in Application.OpenForms) if(f.Text=="Validierungsbericht") {dialog=f;break;}
                if(dialog==null) return;
                timer.Stop();
                try {
                    var all=new List<Control>();
                    Collect(dialog,all);
                    foreach(string expected in new[]{expectedStatus,file,profile,"XML-Rechnung (UBL)","Zeitpunkt","Prüfdetails"})
                        if(!all.Exists(c=>c.Text==expected)) throw new InvalidOperationException("Missing: "+expected);
                    if(!all.Exists(c=>c is TextBox && ((TextBox)c).ReadOnly && c.Text==details && c.Height>0))
                        throw new InvalidOperationException("Missing readable details.");
                    if(!all.Exists(c=>c is Button && c.Text.StartsWith("Prüfbericht speichern",StringComparison.Ordinal)))
                        throw new InvalidOperationException("Missing TXT export.");
                    var close=all.Find(c=>c is Button && c.Text=="Schließen") as Button;
                    if(close==null) throw new InvalidOperationException("Missing Close button.");
                    close.PerformClick();
                } catch(Exception error) {problem=error;dialog.Close();}
            };
            timer.Start();
            show.Invoke(null,new object[]{null,report,invoice});
        }
        if(problem!=null) throw problem;
    }

    private static void Collect(Control parent,List<Control> output) {
        foreach(Control child in parent.Controls) {output.Add(child);Collect(child,output);}
    }
}
