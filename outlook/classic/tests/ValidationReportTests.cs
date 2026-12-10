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
    internal static void Run(string[] args) {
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
        Console.WriteLine("8 validation report / release policy checks passed");
        foreach(string arg in args) {
            var fields=arg.Split(new[]{'='},3);
            using(var src=File.OpenRead(fields[2]))
                Expect(InvoiceValidation.Interpret(InvoiceValidation.ReadSafe(src),fields[0]=="pdf"),(CheckStatus)Enum.Parse(typeof(CheckStatus),fields[1]));
            Console.WriteLine("Verified official validator report: "+Path.GetFileName(fields[2]));
        }
    }
}
