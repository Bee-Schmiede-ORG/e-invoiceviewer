using System;
using System.Xml;
using EInvoiceViewer.OutlookClassic;

internal static class GermanInvoiceSmoke {
    static XmlElement Load(string xml) {
        var doc=new XmlDocument {XmlResolver=null};
        using(var reader=XmlReader.Create(new System.IO.StringReader(xml),new XmlReaderSettings {DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null}))
            doc.Load(reader);
        return doc.DocumentElement;
    }
    static void Check(bool ok,string message) { if(!ok) throw new Exception(message); }
    internal static void Run() {
        string ubl="<Invoice xmlns='urn:oasis:names:specification:ubl:schema:xsd:Invoice-2' xmlns:cbc='urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2' xmlns:cac='urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2'><cbc:ID>TEST-UBL</cbc:ID><cbc:IssueDate>2026-01-02</cbc:IssueDate><cbc:DocumentCurrencyCode>EUR</cbc:DocumentCurrencyCode><cac:LegalMonetaryTotal><cbc:PayableAmount>11.90</cbc:PayableAmount></cac:LegalMonetaryTotal><cac:InvoiceLine><cbc:ID>1</cbc:ID><cac:Item><cbc:Name>&lt;script&gt;Test&lt;/script&gt;</cbc:Name></cac:Item></cac:InvoiceLine></Invoice>";
        string cii="<rsm:CrossIndustryInvoice xmlns:rsm='urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100' xmlns:ram='urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100'><rsm:ExchangedDocument><ram:ID>TEST-CII</ram:ID><ram:TypeCode>381</ram:TypeCode></rsm:ExchangedDocument><rsm:SupplyChainTradeTransaction><ram:ApplicableHeaderTradeSettlement><ram:InvoiceCurrencyCode>EUR</ram:InvoiceCurrencyCode><ram:SpecifiedTradeSettlementHeaderMonetarySummation><ram:DuePayableAmount>11.90</ram:DuePayableAmount></ram:SpecifiedTradeSettlementHeaderMonetarySummation></ram:ApplicableHeaderTradeSettlement></rsm:SupplyChainTradeTransaction></rsm:CrossIndustryInvoice>";
        string html=GermanInvoice.Render(Load(ubl));
        Check(html.Contains("TEST-UBL") && html.Contains("11.90") && html.Contains("EUR") && html.Contains("&lt;script&gt;") && !html.Contains("<script>"),"UBL values / encoding");
        Check(html.Contains("<h2>Basisdaten und Beteiligte</h2>") && html.Contains("aria-label=\"Rechnungspositionen\"") &&
            html.Contains("<h2>Summen und Zahlung</h2>") && html.Contains("default-src 'none'") &&
            !html.Contains("<script>"),"structured safe section styling");
        Check(html.Contains("BEE-SCHMIEDE E-RECHNUNG") && html.Contains("02.01.2026") &&
            html.Contains("<dd class=\"payable\">11.90 EUR</dd>") &&
            html.Contains("<dt>Lieferant</dt><dd>Nicht angegeben</dd>") &&
            html.Contains("<dt>Fällig am</dt><dd>Nicht angegeben</dd>"),"branded summary, missing fields and amount");
        string due=GermanInvoice.Render(Load(ubl.Replace("<cbc:IssueDate>", "<cbc:DueDate>2026-02-11</cbc:DueDate><cbc:IssueDate>")));
        Check(due.Contains("<dt>Fällig am</dt><dd>11.02.2026</dd>"),"UBL due date");
        string credit=GermanInvoice.Render(Load(ubl.Replace("Invoice-2","CreditNote-2").Replace("<Invoice ","<CreditNote ").Replace("</Invoice>","</CreditNote>")));
        Check(credit.Contains("Gutschrift"),"UBL CreditNote");
        string ciiHtml=GermanInvoice.Render(Load(cii));
        Check(ciiHtml.Contains("TEST-CII") && ciiHtml.Contains("11.90") && ciiHtml.Contains("Gutschrift"),"CII values");
        Check(!GermanInvoice.IsSupported(Load("<Invoice xmlns='urn:other'/>")),"wrong namespace");
        try { GermanInvoice.RequireStructure(Load(ubl.Replace("<cbc:ID>TEST-UBL</cbc:ID>",""))); throw new Exception("accepted missing ID"); }
        catch(System.IO.InvalidDataException) {}
        try { Load("<!DOCTYPE Invoice><Invoice/>"); throw new Exception("accepted DTD"); }
        catch(XmlException) {}
        string multi=ubl.Replace("<cac:LegalMonetaryTotal>", "<cac:TaxTotal><cbc:TaxAmount currencyID='USD'>999</cbc:TaxAmount></cac:TaxTotal><cac:TaxTotal><cbc:TaxAmount currencyID='EUR'>1.91</cbc:TaxAmount></cac:TaxTotal><cac:LegalMonetaryTotal>")
            .Replace("</cac:InvoiceLine>","<cac:Price><cbc:PriceAmount>10</cbc:PriceAmount><cbc:BaseQuantity>100</cbc:BaseQuantity></cac:Price></cac:InvoiceLine>");
        string multiHtml=GermanInvoice.Render(Load(multi));
        Check(multiHtml.Contains("1.91") && !multiHtml.Contains("999"),"VAT currency");
        Check(multiHtml.Contains("<th>Preisbasis</th>") && multiHtml.Contains("<td>100</td>"),"price base");
        Console.WriteLine("11 German XML smoke checks passed");
    }
}
