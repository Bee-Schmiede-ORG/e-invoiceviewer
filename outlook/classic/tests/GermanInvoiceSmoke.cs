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
        string rich="<Invoice xmlns='urn:oasis:names:specification:ubl:schema:xsd:Invoice-2' xmlns:cbc='urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2' xmlns:cac='urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2'>"+
            "<cbc:ID>RE-2026-42</cbc:ID><cbc:IssueDate>2026-03-01</cbc:IssueDate><cbc:InvoiceTypeCode>384</cbc:InvoiceTypeCode>"+
            "<cbc:Note>Synthetischer Hinweis</cbc:Note><cbc:BuyerReference>991-12345-67</cbc:BuyerReference><cbc:DocumentCurrencyCode>EUR</cbc:DocumentCurrencyCode>"+
            "<cac:InvoicePeriod><cbc:StartDate>2026-02-01</cbc:StartDate><cbc:EndDate>2026-02-28</cbc:EndDate></cac:InvoicePeriod>"+
            "<cac:OrderReference><cbc:ID>BEST-10</cbc:ID></cac:OrderReference><cac:ContractDocumentReference><cbc:ID>VER-20</cbc:ID></cac:ContractDocumentReference>"+
            "<cac:AccountingSupplierParty><cac:Party><cac:PartyTaxScheme><cbc:CompanyID>DE123456789</cbc:CompanyID><cac:TaxScheme><cbc:ID>VAT</cbc:ID></cac:TaxScheme></cac:PartyTaxScheme><cac:PartyLegalEntity><cbc:RegistrationName>Muster GmbH</cbc:RegistrationName></cac:PartyLegalEntity></cac:Party></cac:AccountingSupplierParty>"+
            "<cac:AllowanceCharge><cbc:ChargeIndicator>false</cbc:ChargeIndicator><cbc:AllowanceChargeReason>Rabatt</cbc:AllowanceChargeReason><cbc:Amount>10.00</cbc:Amount></cac:AllowanceCharge>"+
            "<cac:PaymentMeans><cbc:PaymentMeansCode>58</cbc:PaymentMeansCode><cbc:PaymentID>VZ-42</cbc:PaymentID><cac:PayeeFinancialAccount><cbc:ID>DE89370400440532013000</cbc:ID><cac:FinancialInstitutionBranch><cbc:ID>COBADEFFXXX</cbc:ID></cac:FinancialInstitutionBranch></cac:PayeeFinancialAccount></cac:PaymentMeans>"+
            "<cac:PaymentTerms><cbc:Note>#SKONTO#TAGE=14#PROZENT=2.00#</cbc:Note></cac:PaymentTerms>"+
            "<cac:LegalMonetaryTotal><cbc:TaxExclusiveAmount>100.00</cbc:TaxExclusiveAmount><cbc:TaxInclusiveAmount>119.00</cbc:TaxInclusiveAmount><cbc:PrepaidAmount>19.00</cbc:PrepaidAmount><cbc:PayableAmount>100.00</cbc:PayableAmount></cac:LegalMonetaryTotal>"+
            "<cac:InvoiceLine><cbc:ID>1</cbc:ID><cbc:InvoicedQuantity unitCode='C62'>2</cbc:InvoicedQuantity><cbc:LineExtensionAmount>100.00</cbc:LineExtensionAmount><cac:Item><cbc:Description>Monatspauschale</cbc:Description><cbc:Name>Beratung</cbc:Name></cac:Item></cac:InvoiceLine></Invoice>";
        var richDoc=Load(rich);
        string richHtml=GermanInvoice.Render(richDoc);
        string richDecoded=System.Net.WebUtility.HtmlDecode(richHtml);
        Check(!richHtml.Contains("<script>") && richDecoded.Contains("Korrekturrechnung") && richDecoded.Contains("DE123456789") && richDecoded.Contains("991-12345-67") &&
            richDecoded.Contains("BEST-10") && richDecoded.Contains("VER-20") && richDecoded.Contains("01.02.2026 – 28.02.2026") &&
            richDecoded.Contains("2 Stk.") && richDecoded.Contains("Monatspauschale") && richDecoded.Contains("Abschlag (-) 10.00") &&
            richDecoded.Contains("19.00") && richDecoded.Contains("SEPA-Überweisung (58)") && richDecoded.Contains("COBADEFFXXX") &&
            richDecoded.Contains("Skonto (Rechenhilfe)") && richDecoded.Contains("15.03.2026") && richDecoded.Contains("98.00 EUR"),"extended EN 16931 fields and skonto");
        string payText=GermanInvoice.BuildPaymentSummary(richDoc);
        Check(payText!=null && payText.Contains("DE89370400440532013000") && payText.Contains("COBADEFFXXX") &&
            payText.Contains("VZ-42") && payText.Contains("100.00 EUR"),"payment summary clipboard text");
        string skontoBasis=GermanInvoice.Render(Load(rich.Replace("#SKONTO#TAGE=14#PROZENT=2.00#","#SKONTO#TAGE=14#PROZENT=2.00#BASISBETRAG=50.00#")));
        Check(System.Net.WebUtility.HtmlDecode(skontoBasis).Contains("-1.00 EUR → 99.00 EUR"),"skonto BASISBETRAG respected");
        string skontoBad=GermanInvoice.Render(Load(rich.Replace("#SKONTO#TAGE=14#PROZENT=2.00#","#SKONTO#TAGE=14#PROZENT=2.00#BASISBETRAG=bad#")));
        Check(!skontoBad.Contains("Skonto (Rechenhilfe)"),"malformed BASISBETRAG skipped");
        string extreme=GermanInvoice.Render(Load(rich.Replace("2026-03-01","9999-12-31").Replace("<cbc:PayableAmount>100.00</cbc:PayableAmount>","<cbc:PayableAmount>79228162514264337593543950335</cbc:PayableAmount>")));
        Check(extreme.Contains("RE-2026-42") && !extreme.Contains("Skonto (Rechenhilfe)"),"extreme date/amount does not crash rendering");
        string negativePayable=GermanInvoice.Render(Load(rich.Replace("<cbc:PayableAmount>100.00</cbc:PayableAmount>","<cbc:PayableAmount>-100.00</cbc:PayableAmount>")));
        Check(!negativePayable.Contains("Skonto (Rechenhilfe)"),"negative payable skips skonto");
        string ciiMandate=GermanInvoice.Render(Load(cii.Replace("</ram:ApplicableHeaderTradeSettlement>","<ram:SpecifiedTradePaymentTerms><ram:DirectDebitMandateID>MANDAT-99</ram:DirectDebitMandateID></ram:SpecifiedTradePaymentTerms></ram:ApplicableHeaderTradeSettlement>")));
        Check(ciiMandate.Contains("MANDAT-99"),"CII BT-89 mandate reference path");
        Console.WriteLine("18 German XML smoke checks passed");
    }
}
