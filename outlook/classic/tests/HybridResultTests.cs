using System;
using System.IO;
using System.Text;
using System.Xml;
using EInvoiceViewer.OutlookClassic;

internal static class HybridResultTests {
    private static CheckReport Read(string markup,string profile) {
        using(var input=new MemoryStream(Encoding.UTF8.GetBytes(markup)))
            return HybridXmlResult.Interpret(input,profile);
    }
    private static void Expect(CheckReport report,CheckStatus status) {
        if(report.Status!=status) throw new Exception("Unerwartetes Hybridprüfergebnis: "+report.Text);
    }
    internal static void Run() {
        foreach(string name in new[]{"MINIMUM","BASIC WL","BASIC","EN16931","EXTENDED"})
            Expect(Read("<hybridXmlResult status='valid' profile='"+name+"'/>",name),CheckStatus.Valid);
        if(!HybridXmlResult.IsRestrictedReport(Read("<hybridXmlResult status='valid' profile='MINIMUM'/>","MINIMUM")) ||
           !HybridXmlResult.IsRestrictedReport(Read("<hybridXmlResult status='valid' profile='BASIC WL'/>","BASIC WL")) ||
           HybridXmlResult.IsRestrictedReport(Read("<hybridXmlResult status='valid' profile='BASIC'/>","BASIC")))
            throw new Exception("Nur eingeschränkte Profile als solche kennzeichnen.");
        Expect(Read("<hybridXmlResult status='valid' profile='MINIMUM'/>","EXTENDED"),CheckStatus.Technical);
        Expect(Read("<hybridXmlResult status='valid' profile='BASIC'><finding rule='BR-CO-16' level='error'/></hybridXmlResult>","BASIC"),CheckStatus.Technical);
        Expect(Read("<hybridXmlResult status='invalid' profile='BASIC'/>","BASIC"),CheckStatus.Technical);
        var invalid=Read("<hybridXmlResult status='invalid' profile='BASIC'><finding rule='BR-CO-16' level='error' location='/rsm:CrossIndustryInvoice[1]' message='Summe\u202E\t stimmt&#10;nicht'/></hybridXmlResult>","BASIC");
        Expect(invalid,CheckStatus.Invalid);
        if(invalid.Findings.Count!=1 || invalid.Findings[0].Rule!="BR-CO-16" ||
           invalid.Findings[0].Location!="/rsm:CrossIndustryInvoice[1]" ||
           invalid.Findings[0].Message!="Summe stimmt nicht" ||
           !invalid.Details.Contains("Original: Summe stimmt nicht"))
            throw new Exception("Regelkennung, Fundstelle oder Originalmeldung fehlen/unsauber.");
        Expect(Read("<hybridXmlResult status='valid' profile='BASIC'><finding rule='BR-DE-19' level='warning'/></hybridXmlResult>","BASIC"),CheckStatus.Valid);
        Expect(Read("<hybridXmlResult status='technical' profile=''/>","BASIC"),CheckStatus.Technical);
        Expect(Read("<hybridXmlResult status='valid' profile='BASIC'><unexpected/></hybridXmlResult>","BASIC"),CheckStatus.Technical);
        Expect(Read("<hybridXmlResult status='valid' profile='XRECHNUNG'/>","XRECHNUNG"),CheckStatus.Technical);
        try {
            Read("<!DOCTYPE hybridXmlResult><hybridXmlResult status='valid' profile='BASIC'/>","BASIC");
            throw new Exception("Unerwartet akzeptiertes DTD.");
        } catch(XmlException) {}
        Console.WriteLine("Hybrid XML protocol: five profiles, mismatches, severity, unsupported and malformed results passed.");
    }
}
