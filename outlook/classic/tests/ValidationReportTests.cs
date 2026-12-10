using System;
using System.IO;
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
    internal static void Run(string[] args) {
        TestRules();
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
