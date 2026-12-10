using System;
using System.IO;
using System.Collections.Generic;
using System.Text;
using EInvoiceViewer.OutlookClassic;
namespace EInvoiceViewer.OutlookClassic {
    // No Windows logging dependency for the portable report parser tests.
    internal static class Diagnostics { internal static void Write(string stage,Exception e) {} }
}
internal static class ValidationReportTests {
    private static CheckReport From(string xml,bool hybrid) {
        using(var input=new MemoryStream(Encoding.UTF8.GetBytes(xml)))
            return InvoiceValidation.Interpret(InvoiceValidation.ReadSafe(input),hybrid);
    }
    private static void Expect(CheckReport report,CheckStatus status,string detail=null) {
        if(report.Status!=status || (detail!=null && !report.Text.Contains(detail)))
            throw new Exception("Unexpected report: "+report.Text);
    }
    private static void RejectRules(string source,string destination,string manifest) {
        try {
            KositRuleFiles.CopyRules(source,destination,manifest);
            throw new Exception("Accepted a changed rules package.");
        } catch(InvalidDataException) {}
    }
    private static void TestRules() {
        string root=Path.Combine(Path.GetTempPath(),"test-kosit-rules-"+Guid.NewGuid().ToString("N"));
        string input=Path.Combine(root,"input");
        string file=Path.Combine(input,"resources","rule.xsl");
        const string manifest="7369949b47ef2c6ba26fbbee659cedc76123a75c17d321a52d8d1ef35e948042|4|resources/rule.xsl";
        try {
            Directory.CreateDirectory(Path.GetDirectoryName(file));
            File.WriteAllText(file,"rule",new UTF8Encoding(false));
            string good=Path.Combine(root,"good");
            KositRuleFiles.CopyRules(input,good,manifest);
            if(File.ReadAllText(Path.Combine(good,"resources","rule.xsl"))!="rule")
                throw new Exception("Wrong staged content.");
            File.WriteAllText(file,"fake",new UTF8Encoding(false));
            RejectRules(input,Path.Combine(root,"changed"),manifest);
            File.WriteAllText(file,"rule",new UTF8Encoding(false));
            File.WriteAllText(Path.Combine(input,"unexpected.xml"),"unexpected");
            RejectRules(input,Path.Combine(root,"extra"),manifest);
            File.Delete(Path.Combine(input,"unexpected.xml"));
            Directory.CreateDirectory(Path.Combine(input,"extra"));
            RejectRules(input,Path.Combine(root,"extra directory"),manifest);
            Directory.Delete(Path.Combine(input,"extra"));
            File.Delete(file);
            RejectRules(input,Path.Combine(root,"missing"),manifest);
            string official=Environment.GetEnvironmentVariable("KOSIT_TEST_RULES");
            if(!String.IsNullOrEmpty(official)) {
                string staged=Path.Combine(root,"official");
                KositRuleFiles.CopyRules(official,staged);
                if(Directory.GetFiles(staged,"*",SearchOption.AllDirectories).Length!=97)
                    throw new Exception("Wrong number of staged official files.");
                Console.WriteLine("Official KoSIT rule archive: verified all 97 files in staged snapshot.");
            }
        } finally { Directory.Delete(root,true); }
        Console.WriteLine("5 KoSIT package snapshot checks passed (exact, changed, extra file, extra directory, missing).");
    }
    private static void TestCsv() {
        const string prefix="<report xmlns='http://www.xoev.de/de/validator/varl/1'><scenarioMatched>";
        var parsed=From(prefix+"<name>EN16931 (UBL Invoice)</name><validationStepResult>"+
            "<message code='BR-CO-16' level='error' location='/Invoice[1]'>Expected &quot;amount&quot;.</message>"+
            "<message id='TEST' level='warning'> &#13;&#10;=1+1</message>"+
            "</validationStepResult></scenarioMatched><assessment><reject/></assessment></report>",false);
        if(parsed.Findings.Count!=2 || parsed.Findings[0].Location!="/Invoice[1]" ||
           !parsed.Details.Contains("Zahlbetrag passt") || !parsed.Details.Contains("Original: Expected") ||
           !parsed.Profile.Contains("EN16931 (UBL Invoice)"))
            throw new Exception("CSV findings must come from the original rule results.");
        string csv=ValidationCsv.Write(parsed,new[]{new KeyValuePair<string,string>("Datei","\t@Prüfwert;Test.xml")});
        if(!csv.Contains("BR-CO-16") || !csv.Contains("Warnung") || !csv.Contains("Expected \"\"amount\"\".") ||
           !csv.Contains("\"'=1+1\"") || !csv.Contains("\"' @Prüfwert;Test.xml\"") ||
           csv.Split(new[]{"\r\n"},StringSplitOptions.RemoveEmptyEntries).Length!=8)
            throw new Exception("Escape CSV delimiters, lines, quotes and formula markers.");
        string noFindings=ValidationCsv.Write(new CheckReport(CheckStatus.Technical,"Test","Werkzeug fehlt."),new KeyValuePair<string,string>[0]);
        if(!noFindings.Contains("Werkzeug fehlt.") || noFindings.Contains("\"Befund\""))
            throw new Exception("Never invent findings for missing tools.");
        Console.WriteLine("3 report CSV checks passed (structured findings, escaping, no false findings).");
    }
    private static void TestOverview() {
        var validXml=new CheckReport(CheckStatus.Valid,InvoiceValidation.KositProfile,"Keine Meldungen.").WithCounts(0,0,0);
        var validAreas=ValidationOverview.Create(validXml,false);
        if(validAreas.Count!=5 ||
           validAreas[0].Status!=ValidationAreaStatus.Passed ||
           validAreas[1].Status!=ValidationAreaStatus.Passed ||
           validAreas[2].Status!=ValidationAreaStatus.Passed ||
           validAreas[3].Status!=ValidationAreaStatus.NotApplicable ||
           validAreas[4].Status!=ValidationAreaStatus.NotApplicable)
            throw new Exception("Unexpected overview for valid XML invoice.");

        var findings=new[] {
            new ValidationFinding("cvc-complex-type.2.4.a","error","XSD-Fehler","/Invoice[1]","XML-Regeln"),
            new ValidationFinding("BR-CO-16","error","Summenfehler","/Invoice[1]","XML-Regeln"),
            new ValidationFinding("BR-DE-15","warning","Warnung","/Invoice[1]","XML-Regeln")
        };
        var invalidXml=new CheckReport(CheckStatus.Invalid,InvoiceValidation.KositProfile,"Fehler",null,findings,false).WithCounts(2,1,0);
        var invalidAreas=ValidationOverview.Create(invalidXml,false);
        int sumErr=0, sumWarn=0, sumHint=0;
        foreach(var a in invalidAreas) {sumErr+=a.Errors;sumWarn+=a.Warnings;sumHint+=a.Hints;}
        if(sumErr!=2 || sumWarn!=1 || sumHint!=0 ||
           invalidAreas[0].Status!=ValidationAreaStatus.Failed ||
           invalidAreas[1].Status!=ValidationAreaStatus.Failed ||
           invalidAreas[2].Status!=ValidationAreaStatus.Warnings)
            throw new Exception("Overview double-counted or misclassified findings.");

        var techXml=new CheckReport(CheckStatus.Technical,InvoiceValidation.KositProfile,"Java fehlt.");
        foreach(var a in ValidationOverview.Create(techXml,false))
            if(a.Status==ValidationAreaStatus.Passed)
                throw new Exception("Technical report must never show a green area.");

        var containerFail=new CheckReport(CheckStatus.Invalid,"ZUGFeRD / Factur-X","Container ungültig.")
            .WithContainerStatus(CheckStatus.Invalid)
            .WithRawReport("verapdf-report.xml",Encoding.UTF8.GetBytes("<report/>"));
        var cfAreas=ValidationOverview.Create(containerFail,true);
        if(cfAreas[0].Status!=ValidationAreaStatus.NotChecked ||
           cfAreas[3].Status!=ValidationAreaStatus.Failed ||
           cfAreas[4].Status!=ValidationAreaStatus.Failed ||
           containerFail.RawReports.Count!=1)
            throw new Exception("Hybrid container failure must not mark XML as checked or passed.");

        var minimumValid=new CheckReport(CheckStatus.Valid,"FeRD ZUGFeRD 2.5.2 / Factur-X 1.09.2 · MINIMUM","OK")
            .WithContainerStatus(CheckStatus.Valid);
        var minAreas=ValidationOverview.Create(minimumValid,true);
        if(minAreas[1].Status!=ValidationAreaStatus.NotApplicable ||
           minAreas[2].Status!=ValidationAreaStatus.Passed ||
           minAreas[3].Status!=ValidationAreaStatus.Passed)
            throw new Exception("Restricted ZUGFeRD profile must mark EN 16931 as not applicable.");

        Console.WriteLine("5 validation overview checks passed (valid, no double counting, no false green, container fail, restricted profile).");
    }

    internal static void Run(string[] args) {
        TestRules();
        TestCsv();
        TestOverview();
        const string malwareNotice="Auch eine erfolgreiche E-Rechnungsvalidierung ersetzt keine Prüfung auf Schadsoftware (Virenscan).";
        foreach(CheckStatus status in Enum.GetValues(typeof(CheckStatus))) {
            var report=new CheckReport(status,"Testprofil","Synthetische Prüfung");
            if(!report.Text.Contains(malwareNotice) ||
                !ValidationCsv.Write(report,new KeyValuePair<string,string>[0]).Contains(malwareNotice))
                throw new Exception("Missing malware caveat from local report and CSV.");
        }
        Console.WriteLine("All four status variants retain the malware caveat in report text and CSV.");
        const string head="<report xmlns='http://www.xoev.de/de/validator/varl/1'>";
        Expect(From(head+"<scenarioMatched/><assessment><accept/></assessment></report>",false),CheckStatus.Valid);
        Expect(From(head+"<scenarioMatched><validationStepResult><message code='BR-DE-15' level='error'>Käuferreferenz fehlt</message></validationStepResult></scenarioMatched><assessment><reject/></assessment></report>",false),CheckStatus.Invalid,"BR-DE-15");
        Expect(From(head+"<assessment><reject/></assessment></report>",false),CheckStatus.Technical);
        Expect(From("<validation><pdf/><xml/><summary status='valid'/></validation>",true),CheckStatus.Valid,"PDF/A-/Hybridcontainer");
        Expect(From("<validation><pdf/><xml/><summary status='invalid'/></validation>",true),CheckStatus.Invalid);
        Expect(From("<validation><xml/><summary status='valid'/></validation>",true),CheckStatus.Technical);
        try {From("<!DOCTYPE report><report/>",false);throw new Exception("Accepted a DTD");}
        catch(System.Xml.XmlException) {}
        Expect(InvoiceValidation.Run(null,true,null),CheckStatus.NotChecked,"nicht freigegeben");
        var grouped=From(head+"<scenarioMatched><validationStepResult>"+
            "<message code='DE-TEST' level='error'>Synthetischer Fehler A</message>"+
            "<message code='DE-TEST' level='warning'>Synthetische Warnung</message>"+
            "<message code='DE-OTHER' level='fatal'>Synthetischer Fehler B</message>"+
            "</validationStepResult></scenarioMatched><assessment><reject/></assessment></report>",false);
        if(grouped.Counts==null || !grouped.Counts.Contains("2 Fehler · 1 Warnungen · 0 Hinweise") ||
           grouped.Details.IndexOf("DE-TEST")!=grouped.Details.LastIndexOf("DE-TEST") ||
           !grouped.Details.Contains("Synthetische Warnung"))
            throw new Exception("Validator message counts or rule groups were not reported.");
        if(From(head+"<assessment><reject/></assessment></report>",false).Counts!=null)
            throw new Exception("No message counts should be implied without emitted findings.");
        Console.WriteLine("10 validation report classification, release policy and presentation checks passed");
        foreach(string arg in args) {
            var fields=arg.Split(new[]{'='},3);
            using(var src=File.OpenRead(fields[2]))
                Expect(InvoiceValidation.Interpret(InvoiceValidation.ReadSafe(src),fields[0]=="pdf"),(CheckStatus)Enum.Parse(typeof(CheckStatus),fields[1]));
            Console.WriteLine("Verified official validator report: "+Path.GetFileName(fields[2]));
        }
    }
}
