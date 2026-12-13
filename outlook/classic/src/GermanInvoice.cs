using System;
using System.IO;
using System.Globalization;
using System.Net;
using System.Text;
using System.Xml;

namespace EInvoiceViewer.OutlookClassic {
    internal static class GermanInvoice {
        private const string UblInvoice="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2";
        private const string UblCredit="urn:oasis:names:specification:ubl:schema:xsd:CreditNote-2";
        private const string Cii="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100";
        private const string Ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100";
        private const string Udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100";
        private const string Cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2";
        private const string Cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2";

        internal static bool IsCii(XmlElement root) {
            return root!=null && root.LocalName=="CrossIndustryInvoice" && root.NamespaceURI==Cii;
        }
        internal static bool IsSupported(XmlElement root) {
            return IsCii(root) || (root!=null && ((root.LocalName=="Invoice" && root.NamespaceURI==UblInvoice) ||
                (root.LocalName=="CreditNote" && root.NamespaceURI==UblCredit)));
        }
        private static XmlNamespaceManager Names(XmlNode root) {
            var n=new XmlNamespaceManager(root.OwnerDocument.NameTable);
            n.AddNamespace("cac",Cac); n.AddNamespace("cbc",Cbc); n.AddNamespace("rsm",Cii);
            n.AddNamespace("ram",Ram); n.AddNamespace("udt",Udt); return n;
        }
        private static string Value(XmlNode node,XmlNamespaceManager n,string path) {
            var value=node.SelectSingleNode(path,n);
            return value==null ? "" : value.InnerText.Trim();
        }
        private static string TaxAmount(XmlNode root,XmlNamespaceManager n,string path,string currency) {
            string unqualified="";
            foreach(XmlNode node in root.SelectNodes(path,n)) {
                var attribute=node.Attributes==null ? null : node.Attributes["currencyID"];
                if(attribute!=null && String.Equals(attribute.Value,currency,StringComparison.OrdinalIgnoreCase)) return node.InnerText.Trim();
                if(attribute==null && unqualified.Length==0) unqualified=node.InnerText.Trim();
            }
            return unqualified;
        }
        private static string E(string value) {return WebUtility.HtmlEncode(value);}
        private static void Field(StringBuilder h,string label,string value) {
            if(value.Length!=0) h.Append("<dt>").Append(label).Append("</dt><dd>").Append(E(value)).Append("</dd>");
        }
        private static void Cells(StringBuilder h,params string[] values) {
            h.Append("<tr>");
            foreach(string v in values) h.Append("<td>").Append(E(v)).Append("</td>");
            h.Append("</tr>");
        }
        internal static void RequireStructure(XmlElement root) {
            var n=Names(root);
            bool c=IsCii(root);
            if(Value(root,n,c ? "rsm:ExchangedDocument/ram:ID" : "cbc:ID").Length==0 ||
                root.SelectSingleNode(c ? "rsm:SupplyChainTradeTransaction/ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeSettlementHeaderMonetarySummation" :
                    "cac:LegalMonetaryTotal",n)==null)
                throw new InvalidDataException("Rechnungsnummer oder Summenblock fehlt. Das XML kann nicht als Rechnung angezeigt werden.");
        }
        private static string UblParty(XmlNode root,XmlNamespaceManager n,string path) {
            return Value(root,n,path+"/cac:PartyLegalEntity/cbc:RegistrationName | "+path+"/cac:PartyName/cbc:Name");
        }
        internal static string[] ReadReportMetadata(XmlElement root) {
            if(!IsSupported(root)) return new string[3];
            var n=Names(root);
            bool c=IsCii(root);
            string d="rsm:ExchangedDocument/";
            string number=Value(root,n,c ? d+"ram:ID" : "cbc:ID");
            string seller=c ? Value(root,n,"rsm:SupplyChainTradeTransaction/ram:ApplicableHeaderTradeAgreement/ram:SellerTradeParty/ram:Name") :
                UblParty(root,n,"cac:AccountingSupplierParty/cac:Party");
            string date=DateLabel(root,n,c ? d+"ram:IssueDateTime/udt:DateTimeString" : "cbc:IssueDate",c);
            return new[]{seller,number,date};
        }
        private static string DateLabel(XmlElement root,XmlNamespaceManager n,string path,bool cii) {
            var dateNode=root.SelectSingleNode(path,n);
            string date=dateNode==null ? "" : dateNode.InnerText.Trim();
            DateTime parsed;
            if((!cii || dateNode?.Attributes?["format"]?.Value=="102") &&
               DateTime.TryParseExact(date,cii?"yyyyMMdd":"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out parsed))
                return parsed.ToString("dd.MM.yyyy",CultureInfo.InvariantCulture);
            return date;
        }
        private static void SummaryField(StringBuilder h,string label,string value) {
            Field(h,label,value.Length==0?"Nicht angegeben":value);
        }
        internal static string[] ReadReportGross(XmlElement root) {
            if(!IsSupported(root)) return new string[2];
            var n=Names(root);
            if(!IsCii(root)) return new[]{Value(root,n,"cac:LegalMonetaryTotal/cbc:TaxInclusiveAmount"),Value(root,n,"cbc:DocumentCurrencyCode")};
            const string settlement="rsm:SupplyChainTradeTransaction/ram:ApplicableHeaderTradeSettlement/";
            return new[]{Value(root,n,settlement+"ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:GrandTotalAmount"),
                Value(root,n,settlement+"ram:InvoiceCurrencyCode")};
        }
        private static string Address(XmlNode root,XmlNamespaceManager n,string p,bool c) {
            string street=Value(root,n,p+(c ? "/ram:LineOne" : "/cbc:StreetName"));
            string zip=Value(root,n,p+(c ? "/ram:PostcodeCode" : "/cbc:PostalZone"));
            string city=Value(root,n,p+(c ? "/ram:CityName" : "/cbc:CityName"));
            string country=Value(root,n,p+(c ? "/ram:CountryID" : "/cac:Country/cbc:IdentificationCode"));
            return (street+" "+zip+" "+city+" "+country).Trim();
        }
        internal static string Render(XmlElement root,bool screenBrand=false) {
            RequireStructure(root);
            var n=Names(root);
            bool c=IsCii(root);
            string d="rsm:ExchangedDocument/", t="rsm:SupplyChainTradeTransaction/",
                agreement=t+"ram:ApplicableHeaderTradeAgreement/", s=t+"ram:ApplicableHeaderTradeSettlement/",
                sum=s+"ram:SpecifiedTradeSettlementHeaderMonetarySummation/";
            bool credit=root.LocalName=="CreditNote" || (c && Value(root,n,d+"ram:TypeCode")=="381");
            string title=credit ? "Gutschrift" : "Rechnung";
            var h=new StringBuilder("<!doctype html><html lang=\"de\"><head><meta charset=\"utf-8\"><meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\"><style>"+
                ":root{color-scheme:light;--surface:#fff;--paper:#f1ece1;--ink:#191b1f;--muted:#585247;--line:#c8bfab;--tint:#f9f6ee;--accent:#f1e2bd}"+
                "body{font:15px/1.45 'Segoe UI',sans-serif;color:var(--ink);background:var(--paper);margin:0}"+
                "main{max-width:1100px;margin:auto;padding:20px} header{padding:10px 14px 14px;background:var(--surface);border-top:4px solid #b8862b;margin:0 0 14px}"+
                "h1{font-size:clamp(24px,4vw,36px);line-height:1.2;margin:3px 0;font-weight:650} header p{margin:4px 0;color:var(--muted)} .brand{font-weight:700;letter-spacing:.07em;font-size:12px}"+
                ".panel{background:var(--surface);border:1px solid var(--line);margin:0 0 14px} h2{color:var(--ink);background:var(--accent);font-size:16px;margin:0;padding:8px 12px}"+
                "dl{display:grid;grid-template-columns:minmax(8em,32%) 1fr;margin:0} dt,dd{margin:0;padding:7px 12px;min-width:0;overflow-wrap:anywhere;border-bottom:1px solid var(--line)} dt{font-weight:600;background:var(--tint)}"+
                ".quick{grid-template-columns:auto minmax(0,1fr) auto minmax(0,1fr);margin-top:9px} .quick dt{background:transparent} .quick dt,.quick dd{padding:5px 8px}"+
                ".quick dd.payable{font-weight:700;font-variant-numeric:tabular-nums}"+
                ".table-wrap{overflow-x:auto} table{width:100%;border-collapse:collapse;font-variant-numeric:tabular-nums}"+
                "th,td{text-align:left;padding:8px;border-bottom:1px solid var(--line);overflow-wrap:anywhere;vertical-align:top} th{background:var(--tint)} tbody tr:nth-child(even){background:var(--tint)}"+
                "th:first-child,td:first-child,th:nth-child(n+3),td:nth-child(n+3){text-align:right;white-space:nowrap} thead{display:table-header-group}tr{break-inside:avoid} .summary dd{font-variant-numeric:tabular-nums}"+
                "@media(max-width:650px){main{padding:10px}.quick{grid-template-columns:42% 1fr}dl{grid-template-columns:42% 1fr}dt,dd,th,td{padding:6px}table{min-width:460px}}"+
                "@media(forced-colors:active){header{border-top-color:CanvasText}.panel,dt,dd,th,td{border-color:CanvasText}}"+
                "@media print{body{background:#fff} main{padding:0} h2{break-after:avoid}.table-wrap{overflow:visible}.panel{border-color:#a6a6a6}table{min-width:0}}"+
                (screenBrand ? ".screen-brand{display:none}@media screen{.screen-brand{display:block}.previous-brand{display:none}}" : "")+
                "</style></head><body><main>");
            string currency=Value(root,n,c ? s+"ram:InvoiceCurrencyCode" : "cbc:DocumentCurrencyCode");
            string due=DateLabel(root,n,c ? s+"ram:SpecifiedTradePaymentTerms/ram:DueDateDateTime/udt:DateTimeString" :
                "cbc:DueDate | cac:PaymentMeans/cbc:PaymentDueDate",c);
            string payment=Value(root,n,c ? sum+"ram:DuePayableAmount" : "cac:LegalMonetaryTotal/cbc:PayableAmount");
            string[] identity=ReadReportMetadata(root);
            h.Append("<header>");
            if(screenBrand) h.Append("<p class=\"brand screen-brand\">").Append(ProductInfo.Title).Append("</p>");
            h.Append(screenBrand ? "<p class=\"brand previous-brand\">" : "<p class=\"brand\">")
                .Append("BEE-SCHMIEDE E-RECHNUNG</p><h1>").Append(title)
                .Append("</h1><p>Strukturierte Rechnungsdaten – keine formale Validierung</p><dl class=\"quick\">");
            SummaryField(h,"Rechnungsnummer",identity[1]);
            SummaryField(h,"Rechnungsdatum",identity[2]);
            SummaryField(h,"Lieferant",identity[0]);
            SummaryField(h,"Fällig am",due);
            h.Append("<dt>Zahlbetrag</dt><dd class=\"payable\">").Append(E(
                payment.Length==0 ? "Nicht angegeben" : payment+(currency.Length==0 ? " (Währung nicht angegeben)" : " "+currency)))
                .Append("</dd></dl></header><section class=\"panel\"><h2>Basisdaten und Beteiligte</h2><dl>");
            Field(h,"Lieferantenanschrift",Address(root,n,c ? agreement+"ram:SellerTradeParty/ram:PostalTradeAddress" : "cac:AccountingSupplierParty/cac:Party/cac:PostalAddress",c));
            Field(h,"Empfänger",c ? Value(root,n,agreement+"ram:BuyerTradeParty/ram:Name") : UblParty(root,n,"cac:AccountingCustomerParty/cac:Party"));
            Field(h,"Empfängeranschrift",Address(root,n,c ? agreement+"ram:BuyerTradeParty/ram:PostalTradeAddress" : "cac:AccountingCustomerParty/cac:Party/cac:PostalAddress",c));
            Field(h,"Währung",currency);
            h.Append("</dl></section><section class=\"panel\"><h2>Positionen</h2><div class=\"table-wrap\" role=\"region\" aria-label=\"Rechnungspositionen\"><table><thead><tr><th>Nr.</th><th>Artikel / Leistung</th><th>Menge</th><th>Preis</th><th>Preisbasis</th><th>Netto</th><th>Steuer %</th></tr></thead><tbody>");
            foreach(XmlNode item in root.SelectNodes(c ? t+"ram:IncludedSupplyChainTradeLineItem" : "cac:InvoiceLine | cac:CreditNoteLine",n)) {
                string ls="ram:SpecifiedLineTradeSettlement/";
                Cells(h,Value(item,n,c ? "ram:AssociatedDocumentLineDocument/ram:LineID" : "cbc:ID"),
                    Value(item,n,c ? "ram:SpecifiedTradeProduct/ram:Name" : "cac:Item/cbc:Name"),
                    Value(item,n,c ? "ram:SpecifiedLineTradeDelivery/ram:BilledQuantity" : "cbc:InvoicedQuantity | cbc:CreditedQuantity"),
                    Value(item,n,c ? "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:ChargeAmount" : "cac:Price/cbc:PriceAmount"),
                    Value(item,n,c ? "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:BasisQuantity" : "cac:Price/cbc:BaseQuantity"),
                    Value(item,n,c ? ls+"ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount" : "cbc:LineExtensionAmount"),
                    Value(item,n,c ? ls+"ram:ApplicableTradeTax/ram:RateApplicablePercent" : "cac:Item/cac:ClassifiedTaxCategory/cbc:Percent"));
            }
            h.Append("</tbody></table></div></section><section class=\"panel summary\"><h2>Summen und Zahlung</h2><dl>");
            Field(h,"Netto gesamt",Value(root,n,c ? sum+"ram:TaxBasisTotalAmount" : "cac:LegalMonetaryTotal/cbc:TaxExclusiveAmount"));
            Field(h,"Steuer gesamt",TaxAmount(root,n,c ? sum+"ram:TaxTotalAmount" : "cac:TaxTotal/cbc:TaxAmount",currency));
            Field(h,"Brutto gesamt",Value(root,n,c ? sum+"ram:GrandTotalAmount" : "cac:LegalMonetaryTotal/cbc:TaxInclusiveAmount"));
            Field(h,"Zahlbetrag",payment);
            foreach(XmlNode tax in root.SelectNodes(c ? s+"ram:ApplicableTradeTax" : "cac:TaxTotal/cac:TaxSubtotal",n)) {
                string rate=Value(tax,n,c ? "ram:RateApplicablePercent" : "cac:TaxCategory/cbc:Percent");
                Field(h,"Steueraufschlüsselung",rate+" % · "+Value(tax,n,c ? "ram:BasisAmount" : "cbc:TaxableAmount")+" → "+Value(tax,n,c ? "ram:CalculatedAmount" : "cbc:TaxAmount"));
            }
            Field(h,"Fällig am",due);
            Field(h,"Zahlungsreferenz",Value(root,n,c ? s+"ram:PaymentReference" : "cac:PaymentMeans/cbc:PaymentID"));
            Field(h,"Zahlungsbedingungen",Value(root,n,c ? s+"ram:SpecifiedTradePaymentTerms/ram:Description" : "cac:PaymentTerms/cbc:Note"));
            foreach(XmlNode pay in root.SelectNodes(c ? s+"ram:SpecifiedTradeSettlementPaymentMeans" : "cac:PaymentMeans",n)) {
                Field(h,"IBAN / Konto",Value(pay,n,c ? "ram:PayeePartyCreditorFinancialAccount/ram:IBANID" : "cac:PayeeFinancialAccount/cbc:ID"));
                Field(h,"Zahlungsart (Code)",Value(pay,n,c ? "ram:TypeCode" : "cbc:PaymentMeansCode"));
            }
            h.Append("</dl></section></main></body></html>");
            if(Encoding.UTF8.GetByteCount(h.ToString())>1400000) throw new InvalidDataException("Vorschau zu groß.");
            return h.ToString();
        }
    }
}
