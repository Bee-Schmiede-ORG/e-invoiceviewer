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

        var xrHybridFindings=new[]{new ValidationFinding("BR-DE-15","error","Käuferreferenz fehlt","/rsm:CrossIndustryInvoice[1]","XML-Regeln")};
        var xrHybrid=new CheckReport(CheckStatus.Invalid,"ZUGFeRD / Factur-X · XRECHNUNG ("+InvoiceValidation.KositProfile+")","Fehler",null,xrHybridFindings,false)
            .WithCounts(1,0,0).WithContainerStatus(CheckStatus.Valid);
        var xrAreas=ValidationOverview.Create(xrHybrid,true);
        if(xrAreas[2].Name!=ValidationOverview.AreaXRechnung || xrAreas[2].Status!=ValidationAreaStatus.Failed || xrAreas[2].Errors!=1 ||
           xrAreas[1].Status!=ValidationAreaStatus.Passed || xrAreas[3].Status!=ValidationAreaStatus.Passed)
            throw new Exception("Hybrid XRECHNUNG must route BR-DE errors to XRechnung-Zusatzregeln without false green.");

        Console.WriteLine("6 validation overview checks passed (valid, no double counting, no false green, container fail, restricted profile, hybrid XRECHNUNG).");
    }

    private static void TestBundleExport() {
        string basic=ValidationReportExport.BuildBaseFileName(new[]{"Musterlieferant","RE-001","10.12.2026"},"raw.xml");
        if(basic!="2026-12-10_Musterlieferant_RE-001")
            throw new Exception("Unexpected base filename: "+basic);
        if(ValidationReportExport.BuildBaseFileNameForPattern(new[]{"Musterlieferant","RE-001","10.12.2026"},"raw.xml",1)!="Musterlieferant_RE-001" ||
           ValidationReportExport.BuildBaseFileNameForPattern(new[]{"Musterlieferant","RE-001","10.12.2026"},"raw.xml",2)!="raw")
            throw new Exception("Unexpected pattern-based base filename.");
        if(ValidationReportExport.OriginalExtension("rechnung.pdf",true)!=".pdf" ||
           ValidationReportExport.OriginalExtension("rechnung.xml.p7m",false)!=".p7m" ||
           ValidationReportExport.OriginalExtension("rechnung.xml",false)!=".xml")
            throw new Exception("Unexpected original extension mapping.");

        string sanitized=ValidationReportExport.BuildBaseFileName(
            new[]{"../../Muster:GmbH\u202E*","RE/2026\\01?<>|","2026-12-10"},"fallback.xml");
        if(sanitized.Contains("..") || sanitized.Contains("/") || sanitized.Contains("\\") ||
           sanitized.Contains(":") || sanitized.Contains("*") || sanitized.Contains("\u202E") ||
           !sanitized.StartsWith("2026-12-10_",StringComparison.Ordinal))
            throw new Exception("Filename sanitization failed: "+sanitized);

        foreach(string reserved in new[]{"CON","prn","Aux","NUL","COM1","com9","LPT1","lpt9","NUL.test"}) {
            string safe=ValidationReportExport.BuildBaseFileName(new[]{reserved,"",""},null);
            if(safe.Equals(reserved,StringComparison.OrdinalIgnoreCase) || safe.StartsWith(reserved+".",StringComparison.OrdinalIgnoreCase))
                throw new Exception("Reserved Windows device name was not neutralized: "+safe);
        }

        if(ValidationReportExport.BuildBaseFileName(new string[3],"..\\..\\Rechnung_42.xml")!="Rechnung_42")
            throw new Exception("Fallback filename from invoice name failed.");
        if(ValidationReportExport.BuildBaseFileName(null,"...")!="Rechnung")
            throw new Exception("Default fallback filename failed.");

        string longStem=ValidationReportExport.BuildBaseFileName(new[]{new string('A',140),new string('B',60),"2026-12-10"},null);
        if(longStem.Length>100 || longStem.EndsWith(".",StringComparison.Ordinal) || longStem.EndsWith(" ",StringComparison.Ordinal))
            throw new Exception("Length limit failed: "+longStem.Length);

        string root=Path.Combine(Path.GetTempPath(),"test-bundle-export-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string origPath, pdfPath;
            ValidationReportExport.BuildTargetPaths(root,basic,".xml",out origPath,out pdfPath);
            byte[] payload=new byte[]{0xEF,0xBB,0xBF,60,73,110,118,111,105,99,101,47,62};

            // Collision: existing report PDF prevents writing original.
            File.WriteAllText(pdfPath,"existing");
            bool threwCollision=false;
            try { ValidationReportExport.SavePair(origPath,pdfPath,payload,p=>{}); }
            catch(IOException) { threwCollision=true; }
            if(!threwCollision || File.Exists(origPath) || File.ReadAllText(pdfPath)!="existing")
                throw new Exception("Collision check failed to protect existing files.");
            File.Delete(pdfPath);

            // Failure during PDF generation cleans up the already-written original.
            bool threwPdfFail=false;
            try { ValidationReportExport.SavePair(origPath,pdfPath,payload,p=>{throw new IOException("PDF failed");}); }
            catch(IOException) { threwPdfFail=true; }
            if(!threwPdfFail || File.Exists(origPath) || File.Exists(pdfPath))
                throw new Exception("Failed PDF generation left an incomplete original file behind.");

            // A second writer wins the final PDF filename during rendering.
            bool raced=false;
            try {
                ValidationReportExport.SavePair(origPath,pdfPath,payload,p=>{
                    File.WriteAllText(p,"rendered");
                    File.WriteAllText(pdfPath,"other writer");
                });
            } catch(IOException) { raced=true; }
            if(!raced || File.ReadAllText(pdfPath)!="other writer" || File.Exists(origPath) ||
               Directory.GetDirectories(root).Length!=0)
                throw new Exception("Concurrent report was lost or staging files remain.");
            File.Delete(pdfPath);

            bool standaloneRace=false;
            try {
                ValidationReportExport.SavePdfWithoutOverwrite(pdfPath,p=>{
                    File.WriteAllText(p,"rendered");
                    File.WriteAllText(pdfPath,"other writer");
                });
            } catch(IOException) { standaloneRace=true; }
            if(!standaloneRace || File.ReadAllText(pdfPath)!="other writer" || Directory.GetDirectories(root).Length!=0)
                throw new Exception("Standalone PDF replaced a concurrent file or left residue.");
            File.Delete(pdfPath);

            // Empty (0-byte) PDF is rejected and cleaned up.
            bool threwEmptyPdf=false;
            try { ValidationReportExport.SavePair(origPath,pdfPath,payload,p=>File.WriteAllBytes(p,new byte[0])); }
            catch(IOException) { threwEmptyPdf=true; }
            if(!threwEmptyPdf || File.Exists(origPath) || File.Exists(pdfPath))
                throw new Exception("Empty PDF was not rejected and cleaned up.");

            // Missing original bytes rejected.
            bool threwEmptyOrig=false;
            try { ValidationReportExport.SavePair(origPath,pdfPath,new byte[0],p=>File.WriteAllBytes(p,new byte[]{1})); }
            catch(InvalidOperationException) { threwEmptyOrig=true; }
            if(!threwEmptyOrig)
                throw new Exception("Missing original bytes were not rejected.");

            // Successful pair write preserves exact bytes.
            ValidationReportExport.SavePair(origPath,pdfPath,payload,p=>File.WriteAllBytes(p,new byte[]{37,80,68,70}));
            byte[] written=File.ReadAllBytes(origPath);
            if(written.Length!=payload.Length) throw new Exception("Original byte length mismatch.");
            for(int i=0;i<payload.Length;i++)
                if(written[i]!=payload[i]) throw new Exception("Original bytes were altered.");
            if(!File.Exists(pdfPath) || new FileInfo(pdfPath).Length==0)
                throw new Exception("Report PDF missing after successful SavePair.");

            string nextOrig, nextPdf;
            ValidationReportExport.AvailableTargetPaths(root,basic,".xml",out nextOrig,out nextPdf);
            if(Path.GetFileName(nextOrig)!=basic+" (2).xml" || Path.GetFileName(nextPdf)!=basic+" (2)"+ValidationReportExport.ReportPdfSuffix)
                throw new Exception("AvailableTargetPaths did not pick collision suffix (2): "+nextOrig);
            if(File.ReadAllBytes(origPath).Length!=payload.Length)
                throw new Exception("Original collision target modified.");
        } finally { Directory.Delete(root,true); }

        Console.WriteLine("6 bundle export checks passed (naming, sanitization, reserved names, fallback, collision, integrity/cleanup).");
    }

    internal static void Run(string[] args) {
        TestRules();
        TestCsv();
        TestOverview();
        TestBundleExport();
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
        byte[] accepted=Encoding.UTF8.GetBytes(head+"<scenarioMatched/><assessment><accept/></assessment></report>");
        byte[] rejected=Encoding.UTF8.GetBytes(head+"<scenarioMatched/><assessment><reject/></assessment></report>");
        Expect(InvoiceValidation.InterpretKositRun(0,accepted),CheckStatus.Valid);
        Expect(InvoiceValidation.InterpretKositRun(1,rejected),CheckStatus.Invalid);
        Expect(InvoiceValidation.InterpretKositRun(1,accepted),CheckStatus.Technical);
        Expect(InvoiceValidation.InterpretKositRun(0,rejected),CheckStatus.Technical);
        Expect(InvoiceValidation.InterpretKositRun(-1,accepted),CheckStatus.Technical);
        Expect(InvoiceValidation.InterpretKositRun(2,rejected),CheckStatus.Technical);
        Expect(From(head+"<scenarioMatched/><assessment><accept/><reject/></assessment></report>",false),CheckStatus.Technical);
        Expect(From(head+"<scenarioMatched/><processingError/><assessment><reject/></assessment></report>",false),CheckStatus.Technical);
        if(InvoiceValidation.InterpretKositRun(1,accepted).RawReports.Count!=0 ||
           InvoiceValidation.InterpretKositRun(1,rejected).RawReports.Count!=1)
            throw new Exception("Retain raw reports only for consistent completed validations.");
        Console.WriteLine("KoSIT CLI status, malformed assessment and raw-report binding checks passed.");
        Expect(From("<validation><pdf/><xml/><summary status='valid'/></validation>",true),CheckStatus.Valid,"PDF/A-/Hybridcontainer");
        Expect(From("<validation><pdf/><xml/><summary status='invalid'/></validation>",true),CheckStatus.Invalid);
        Expect(From("<validation><xml/><summary status='valid'/></validation>",true),CheckStatus.Technical);
        try {From("<!DOCTYPE report><report/>",false);throw new Exception("Accepted a DTD");}
        catch(System.Xml.XmlException) {}
        Expect(InvoiceValidation.Run(null,true,null,null),CheckStatus.NotChecked,"nicht freigegeben");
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
