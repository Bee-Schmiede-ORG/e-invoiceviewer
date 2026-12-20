using System;
using System.Collections.Generic;
using System.IO;
using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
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
        private static readonly Regex SkontoPattern=new Regex(@"#SKONTO#TAGE=([0-9]+)#PROZENT=([0-9]+(?:[.,][0-9]+)?)#(?:BASISBETRAG=([0-9]+(?:[.,][0-9]+)?)#)?",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);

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
        private static string Bound(string value,int limit) {
            if(String.IsNullOrEmpty(value)) return "";
            return value.Length>limit ? value.Substring(0,limit)+"…" : value;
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
        private static string DocumentTitle(XmlElement root,XmlNamespaceManager n,bool cii) {
            string code=Value(root,n,cii ? "rsm:ExchangedDocument/ram:TypeCode" : "cbc:InvoiceTypeCode | cbc:CreditNoteTypeCode");
            switch(code) {
                case "380": return "Rechnung";
                case "381": return "Gutschrift";
                case "384": return "Korrekturrechnung";
                case "389": return "Gutschrift (Selbstfakturierung)";
                case "326": return "Teilrechnung";
                case "751": return "Rechnungsinformation";
                default: return root.LocalName=="CreditNote" ? "Gutschrift" : "Rechnung";
            }
        }
        private static string UnitLabel(string code) {
            switch(code.ToUpperInvariant()) {
                case "C62": case "H87": case "PCE": return "Stk.";
                case "HUR": return "Std.";
                case "DAY": return "Tage";
                case "MON": return "Mon.";
                case "KGM": return "kg";
                case "MTR": return "m";
                case "LTR": return "l";
                case "LS": case "XPP": return "Psch.";
                default: return code;
            }
        }
        private static string PaymentMeansLabel(string code) {
            switch(code) {
                case "10": return "Bar (10)";
                case "30": return "Überweisung (30)";
                case "48": return "Kartenzahlung (48)";
                case "49": return "Lastschrift (49)";
                case "57": return "Dauerauftrag (57)";
                case "58": return "SEPA-Überweisung (58)";
                case "59": return "SEPA-Lastschrift (59)";
                case "97": return "Verrechnung (97)";
                default: return code;
            }
        }
        private static string QuantityWithUnit(XmlNode item,XmlNamespaceManager n,string path) {
            var node=item.SelectSingleNode(path,n);
            if(node==null) return "";
            string qty=node.InnerText.Trim();
            string unit=node.Attributes?["unitCode"]?.Value?.Trim()??"";
            return qty.Length==0 || unit.Length==0 ? qty : qty+" "+UnitLabel(unit);
        }
        private static void TaxIds(StringBuilder h,XmlElement root,XmlNamespaceManager n,bool cii,string partyPath,string vatLabel,string taxLabel) {
            string vat="",tax="";
            if(cii) {
                foreach(XmlNode reg in root.SelectNodes(partyPath+"/ram:SpecifiedTaxRegistration",n)) {
                    var idNode=reg.SelectSingleNode("ram:ID",n);
                    if(idNode==null) continue;
                    string val=idNode.InnerText.Trim();
                    string scheme=idNode.Attributes?["schemeID"]?.Value?.Trim()??"";
                    if(String.Equals(scheme,"VA",StringComparison.OrdinalIgnoreCase) && vat.Length==0) vat=val;
                    else if(String.Equals(scheme,"FC",StringComparison.OrdinalIgnoreCase) && tax.Length==0) tax=val;
                }
            } else {
                foreach(XmlNode pts in root.SelectNodes(partyPath+"/cac:PartyTaxScheme",n)) {
                    string val=Value(pts,n,"cbc:CompanyID");
                    if(val.Length==0) continue;
                    string scheme=Value(pts,n,"cac:TaxScheme/cbc:ID");
                    if(String.Equals(scheme,"VAT",StringComparison.OrdinalIgnoreCase) && vat.Length==0) vat=val;
                    else if(tax.Length==0) tax=val;
                }
            }
            Field(h,vatLabel,vat);
            if(taxLabel!=null) Field(h,taxLabel,tax);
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
        private static void AppendSkonto(StringBuilder h,string terms,string payableText,string currency,string issueDateText) {
            if(String.IsNullOrWhiteSpace(terms) || String.IsNullOrWhiteSpace(payableText)) return;
            const decimal MaxSkontoAmount=1000000000000m;
            decimal payable;
            if(!Decimal.TryParse(payableText,NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out payable) ||
               payable<=0m || payable>MaxSkontoAmount) return;
            DateTime issueDate;
            bool hasIssueDate=DateTime.TryParseExact(issueDateText,"dd.MM.yyyy",CultureInfo.InvariantCulture,DateTimeStyles.None,out issueDate);
            int shown=0;
            foreach(Match m in SkontoPattern.Matches(terms)) {
                if(shown>=3) break;
                if(!m.Groups[3].Success && m.Index+m.Length<terms.Length &&
                   String.Compare(terms,m.Index+m.Length,"BASISBETRAG=",0,12,StringComparison.OrdinalIgnoreCase)==0) continue;
                int days;
                decimal percent;
                if(!Int32.TryParse(m.Groups[1].Value,NumberStyles.None,CultureInfo.InvariantCulture,out days) || days<0 || days>365) continue;
                string pctText=m.Groups[2].Value.Replace(',','.');
                if(!Decimal.TryParse(pctText,NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out percent) || percent<=0m || percent>=100m) continue;
                decimal basis=payable;
                if(m.Groups[3].Success) {
                    string basisText=m.Groups[3].Value.Replace(',','.');
                    if(!Decimal.TryParse(basisText,NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out basis) || basis<=0m || basis>MaxSkontoAmount) continue;
                }
                decimal discount=Math.Round(basis*percent/100m,2,MidpointRounding.AwayFromZero);
                decimal reduced=payable-discount;
                if(reduced<0m) continue;
                string unit=currency.Length==0 ? "" : " "+currency;
                string dueHint=hasIssueDate && issueDate<=DateTime.MaxValue.AddDays(-days)
                    ? " (bis "+issueDate.AddDays(days).ToString("dd.MM.yyyy",CultureInfo.InvariantCulture)+")" : "";
                Field(h,"Skonto (Rechenhilfe)",percent.ToString("0.##",CultureInfo.InvariantCulture)+" % bei Zahlung innerhalb von "+days+" Tagen"+dueHint+
                    ": -"+discount.ToString("0.00",CultureInfo.InvariantCulture)+unit+" → "+reduced.ToString("0.00",CultureInfo.InvariantCulture)+unit);
                shown++;
            }
        }
        internal static string BuildPaymentSummary(XmlElement root) {
            if(!IsSupported(root)) return null;
            var n=Names(root);
            bool c=IsCii(root);
            string s="rsm:SupplyChainTradeTransaction/ram:ApplicableHeaderTradeSettlement/";
            string sum=s+"ram:SpecifiedTradeSettlementHeaderMonetarySummation/";
            string[] identity=ReadReportMetadata(root);
            string currency=Value(root,n,c ? s+"ram:InvoiceCurrencyCode" : "cbc:DocumentCurrencyCode");
            string payment=Value(root,n,c ? sum+"ram:DuePayableAmount" : "cac:LegalMonetaryTotal/cbc:PayableAmount");
            string due=DateLabel(root,n,c ? s+"ram:SpecifiedTradePaymentTerms/ram:DueDateDateTime/udt:DateTimeString" :
                "cbc:DueDate | cac:PaymentMeans/cbc:PaymentDueDate",c);
            string reference=Value(root,n,c ? s+"ram:PaymentReference" : "cac:PaymentMeans/cbc:PaymentID");
            string iban="", bic="", means="";
            foreach(XmlNode pay in root.SelectNodes(c ? s+"ram:SpecifiedTradeSettlementPaymentMeans" : "cac:PaymentMeans",n)) {
                if(iban.Length==0) iban=Value(pay,n,c ? "ram:PayeePartyCreditorFinancialAccount/ram:IBANID" : "cac:PayeeFinancialAccount/cbc:ID");
                if(bic.Length==0) bic=Value(pay,n,c ? "ram:PayeeSpecifiedCreditorFinancialInstitution/ram:BICID" : "cac:PayeeFinancialAccount/cac:FinancialInstitutionBranch/cbc:ID");
                if(means.Length==0) means=PaymentMeansLabel(Value(pay,n,c ? "ram:TypeCode" : "cbc:PaymentMeansCode"));
            }
            var lines=new List<string>();
            if(identity[0].Length!=0) lines.Add("Lieferant: "+identity[0]);
            if(identity[1].Length!=0) lines.Add("Rechnungsnummer: "+identity[1]);
            if(payment.Length!=0) lines.Add("Zahlbetrag: "+payment+(currency.Length==0?"":" "+currency));
            if(due.Length!=0) lines.Add("Fällig am: "+due);
            if(iban.Length!=0) lines.Add("IBAN: "+iban);
            if(bic.Length!=0) lines.Add("BIC: "+bic);
            if(reference.Length!=0) lines.Add("Verwendungszweck: "+reference);
            if(means.Length!=0) lines.Add("Zahlungsart: "+means);
            return lines.Count==0 ? null : String.Join(Environment.NewLine,lines.ToArray());
        }
        internal static string Render(XmlElement root,bool screenBrand=false) {
            RequireStructure(root);
            var n=Names(root);
            bool c=IsCii(root);
            string d="rsm:ExchangedDocument/", t="rsm:SupplyChainTradeTransaction/",
                agreement=t+"ram:ApplicableHeaderTradeAgreement/", s=t+"ram:ApplicableHeaderTradeSettlement/",
                sum=s+"ram:SpecifiedTradeSettlementHeaderMonetarySummation/";
            string title=DocumentTitle(root,n,c);
            var h=new StringBuilder("<!doctype html><html lang=\"de\"><head><meta charset=\"utf-8\"><meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\"><style>"+
                ":root{color-scheme:light;--surface:#fff;--paper:#f1ece1;--ink:#191b1f;--muted:#585247;--line:#c8bfab;--tint:#f9f6ee;--accent:#f1e2bd}"+
                "body{font:15px/1.45 'Segoe UI',sans-serif;color:var(--ink);background:var(--paper);margin:0}"+
                "main{max-width:1100px;margin:auto;padding:20px} header{padding:10px 14px 14px;background:var(--surface);border-top:4px solid #b8862b;margin:0 0 14px}"+
                "h1{font-size:clamp(24px,4vw,36px);line-height:1.2;margin:3px 0;font-weight:650} header p{margin:4px 0;color:var(--muted)} .brand{font-weight:700;letter-spacing:.07em;font-size:12px}"+
                ".panel{background:var(--surface);border:1px solid var(--line);margin:0 0 14px} h2{color:var(--ink);background:var(--accent);font-size:16px;margin:0;padding:8px 12px}"+
                "dl{display:grid;grid-template-columns:minmax(8em,32%) 1fr;margin:0} dt,dd{margin:0;padding:7px 12px;min-width:0;overflow-wrap:anywhere;border-bottom:1px solid var(--line)} dt{font-weight:600;background:var(--tint)}"+
                ".quick{grid-template-columns:auto minmax(0,1fr) auto minmax(0,1fr);margin-top:9px} .quick dt{background:transparent} .quick dt,.quick dd{padding:5px 8px}"+
                ".quick dd.payable{font-weight:700;font-variant-numeric:tabular-nums}"+
                ".sub{color:var(--muted);font-size:13px;margin-top:2px}"+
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
            if(screenBrand) h.Append("<p class=\"brand screen-brand\">").Append(E(ProductInfo.Title)).Append("</p>");
            h.Append(screenBrand ? "<p class=\"brand previous-brand\">" : "<p class=\"brand\">")
                .Append("BEE-SCHMIEDE E-RECHNUNG</p><h1>").Append(E(title))
                .Append("</h1><p>Strukturierte Rechnungsdaten – keine formale Validierung</p><dl class=\"quick\">");
            SummaryField(h,"Rechnungsnummer",identity[1]);
            SummaryField(h,"Rechnungsdatum",identity[2]);
            SummaryField(h,"Lieferant",identity[0]);
            SummaryField(h,"Fällig am",due);
            h.Append("<dt>Zahlbetrag</dt><dd class=\"payable\">").Append(E(
                payment.Length==0 ? "Nicht angegeben" : payment+(currency.Length==0 ? " (Währung nicht angegeben)" : " "+currency)))
                .Append("</dd></dl></header><section class=\"panel\"><h2>Basisdaten und Beteiligte</h2><dl>");
            Field(h,"Lieferantenanschrift",Address(root,n,c ? agreement+"ram:SellerTradeParty/ram:PostalTradeAddress" : "cac:AccountingSupplierParty/cac:Party/cac:PostalAddress",c));
            TaxIds(h,root,n,c,c ? agreement+"ram:SellerTradeParty" : "cac:AccountingSupplierParty/cac:Party","USt-IdNr. (Lieferant)","Steuernummer (Lieferant)");
            Field(h,"Empfänger",c ? Value(root,n,agreement+"ram:BuyerTradeParty/ram:Name") : UblParty(root,n,"cac:AccountingCustomerParty/cac:Party"));
            Field(h,"Empfängeranschrift",Address(root,n,c ? agreement+"ram:BuyerTradeParty/ram:PostalTradeAddress" : "cac:AccountingCustomerParty/cac:Party/cac:PostalAddress",c));
            TaxIds(h,root,n,c,c ? agreement+"ram:BuyerTradeParty" : "cac:AccountingCustomerParty/cac:Party","USt-IdNr. (Empfänger)",null);
            Field(h,"Käuferreferenz / Leitweg-ID",Value(root,n,c ? agreement+"ram:BuyerReference" : "cbc:BuyerReference"));
            Field(h,"Bestellnummer",Value(root,n,c ? agreement+"ram:BuyerOrderReferencedDocument/ram:IssuerAssignedID" : "cac:OrderReference/cbc:ID"));
            Field(h,"Vertragsnummer",Value(root,n,c ? agreement+"ram:ContractReferencedDocument/ram:IssuerAssignedID" : "cac:ContractDocumentReference/cbc:ID"));
            Field(h,"Projektnummer",Value(root,n,c ? agreement+"ram:SpecifiedProcuringProject/ram:ID" : "cac:ProjectReference/cbc:ID"));
            Field(h,"Lieferscheinnummer",Value(root,n,c ? t+"ram:ApplicableHeaderTradeDelivery/ram:DespatchAdviceReferencedDocument/ram:IssuerAssignedID" : "cac:DespatchDocumentReference/cbc:ID"));
            Field(h,"Vorherige Rechnung",Value(root,n,c ? s+"ram:InvoiceReferencedDocument/ram:IssuerAssignedID" : "cac:BillingReference/cac:InvoiceDocumentReference/cbc:ID"));
            Field(h,"Leistungsdatum",DateLabel(root,n,c ? t+"ram:ApplicableHeaderTradeDelivery/ram:ActualDeliverySupplyChainEvent/ram:OccurrenceDateTime/udt:DateTimeString" : "cac:Delivery/cbc:ActualDeliveryDate",c));
            string periodStart=DateLabel(root,n,c ? s+"ram:BillingSpecifiedPeriod/ram:StartDateTime/udt:DateTimeString" : "cac:InvoicePeriod/cbc:StartDate",c);
            string periodEnd=DateLabel(root,n,c ? s+"ram:BillingSpecifiedPeriod/ram:EndDateTime/udt:DateTimeString" : "cac:InvoicePeriod/cbc:EndDate",c);
            if(periodStart.Length!=0 || periodEnd.Length!=0)
                Field(h,"Leistungszeitraum",periodStart.Length!=0 && periodEnd.Length!=0 ? periodStart+" – "+periodEnd : periodStart+periodEnd);
            Field(h,"Währung",currency);
            int notes=0;
            foreach(XmlNode note in root.SelectNodes(c ? d+"ram:IncludedNote/ram:Content" : "cbc:Note",n)) {
                string text=Bound(note.InnerText.Trim(),1000);
                if(text.Length==0) continue;
                Field(h,"Rechnungshinweise",text);
                if(++notes>=10) break;
            }
            h.Append("</dl></section><section class=\"panel\"><h2>Positionen</h2><div class=\"table-wrap\" role=\"region\" aria-label=\"Rechnungspositionen\"><table><thead><tr><th>Nr.</th><th>Artikel / Leistung</th><th>Menge</th><th>Preis</th><th>Preisbasis</th><th>Netto</th><th>Steuer %</th></tr></thead><tbody>");
            foreach(XmlNode item in root.SelectNodes(c ? t+"ram:IncludedSupplyChainTradeLineItem" : "cac:InvoiceLine | cac:CreditNoteLine",n)) {
                string ls="ram:SpecifiedLineTradeSettlement/";
                string lineId=Value(item,n,c ? "ram:AssociatedDocumentLineDocument/ram:LineID" : "cbc:ID");
                string itemName=Value(item,n,c ? "ram:SpecifiedTradeProduct/ram:Name" : "cac:Item/cbc:Name");
                string itemDesc=Bound(Value(item,n,c ? "ram:SpecifiedTradeProduct/ram:Description" : "cac:Item/cbc:Description"),600);
                string sellerId=Value(item,n,c ? "ram:SpecifiedTradeProduct/ram:SellerAssignedID" : "cac:Item/cac:SellersItemIdentification/cbc:ID");
                string qty=QuantityWithUnit(item,n,c ? "ram:SpecifiedLineTradeDelivery/ram:BilledQuantity" : "cbc:InvoicedQuantity | cbc:CreditedQuantity");
                string price=Value(item,n,c ? "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:ChargeAmount" : "cac:Price/cbc:PriceAmount");
                string priceBase=Value(item,n,c ? "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:BasisQuantity" : "cac:Price/cbc:BaseQuantity");
                string lineTotal=Value(item,n,c ? ls+"ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount" : "cbc:LineExtensionAmount");
                string taxRate=Value(item,n,c ? ls+"ram:ApplicableTradeTax/ram:RateApplicablePercent" : "cac:Item/cac:ClassifiedTaxCategory/cbc:Percent");
                h.Append("<tr><td>").Append(E(lineId)).Append("</td><td>").Append(E(itemName));
                if(itemDesc.Length!=0) h.Append("<div class=\"sub\">").Append(E(itemDesc)).Append("</div>");
                if(sellerId.Length!=0) h.Append("<div class=\"sub\">Art.-Nr.: ").Append(E(sellerId)).Append("</div>");
                h.Append("</td><td>").Append(E(qty)).Append("</td><td>").Append(E(price)).Append("</td><td>").Append(E(priceBase))
                    .Append("</td><td>").Append(E(lineTotal)).Append("</td><td>").Append(E(taxRate)).Append("</td></tr>");
            }
            h.Append("</tbody></table></div></section><section class=\"panel summary\"><h2>Summen und Zahlung</h2><dl>");
            foreach(XmlNode ac in root.SelectNodes(c ? s+"ram:SpecifiedTradeAllowanceCharge" : "cac:AllowanceCharge",n)) {
                string indicator=Value(ac,n,c ? "ram:ChargeIndicator/udt:Indicator" : "cbc:ChargeIndicator");
                bool isCharge=String.Equals(indicator,"true",StringComparison.OrdinalIgnoreCase) || indicator=="1";
                string amount=Value(ac,n,c ? "ram:ActualAmount" : "cbc:Amount");
                string reason=Value(ac,n,c ? "ram:Reason" : "cbc:AllowanceChargeReason");
                if(amount.Length==0 && reason.Length==0) continue;
                string detail=(isCharge?"Zuschlag (+) ":"Abschlag (-) ")+amount+(reason.Length==0?"":" · "+reason);
                Field(h,"Zu-/Abschläge (Dokument)",detail.Trim());
            }
            Field(h,"Netto gesamt",Value(root,n,c ? sum+"ram:TaxBasisTotalAmount" : "cac:LegalMonetaryTotal/cbc:TaxExclusiveAmount"));
            Field(h,"Steuer gesamt",TaxAmount(root,n,c ? sum+"ram:TaxTotalAmount" : "cac:TaxTotal/cbc:TaxAmount",currency));
            Field(h,"Brutto gesamt",Value(root,n,c ? sum+"ram:GrandTotalAmount" : "cac:LegalMonetaryTotal/cbc:TaxInclusiveAmount"));
            Field(h,"Vorauszahlungen",Value(root,n,c ? sum+"ram:TotalPrepaidAmount" : "cac:LegalMonetaryTotal/cbc:PrepaidAmount"));
            Field(h,"Rundungsbetrag",Value(root,n,c ? sum+"ram:RoundingAmount" : "cac:LegalMonetaryTotal/cbc:PayableRoundingAmount"));
            Field(h,"Zahlbetrag",payment);
            foreach(XmlNode tax in root.SelectNodes(c ? s+"ram:ApplicableTradeTax" : "cac:TaxTotal/cac:TaxSubtotal",n)) {
                string rate=Value(tax,n,c ? "ram:RateApplicablePercent" : "cac:TaxCategory/cbc:Percent");
                string exemption=Value(tax,n,c ? "ram:ExemptionReason" : "cac:TaxCategory/cbc:TaxExemptionReason");
                Field(h,"Steueraufschlüsselung",rate+" % · "+Value(tax,n,c ? "ram:BasisAmount" : "cbc:TaxableAmount")+" → "+Value(tax,n,c ? "ram:CalculatedAmount" : "cbc:TaxAmount")+
                    (exemption.Length==0?"":" ("+exemption+")"));
            }
            Field(h,"Fällig am",due);
            Field(h,"Zahlungsreferenz",Value(root,n,c ? s+"ram:PaymentReference" : "cac:PaymentMeans/cbc:PaymentID"));
            string terms=Value(root,n,c ? s+"ram:SpecifiedTradePaymentTerms/ram:Description" : "cac:PaymentTerms/cbc:Note");
            Field(h,"Zahlungsbedingungen",terms);
            AppendSkonto(h,terms,payment,currency,identity[2]);
            foreach(XmlNode pay in root.SelectNodes(c ? s+"ram:SpecifiedTradeSettlementPaymentMeans" : "cac:PaymentMeans",n)) {
                Field(h,"IBAN / Konto",Value(pay,n,c ? "ram:PayeePartyCreditorFinancialAccount/ram:IBANID" : "cac:PayeeFinancialAccount/cbc:ID"));
                Field(h,"Kontoinhaber",Value(pay,n,c ? "ram:PayeePartyCreditorFinancialAccount/ram:AccountName" : "cac:PayeeFinancialAccount/cbc:Name"));
                Field(h,"BIC",Value(pay,n,c ? "ram:PayeeSpecifiedCreditorFinancialInstitution/ram:BICID" : "cac:PayeeFinancialAccount/cac:FinancialInstitutionBranch/cbc:ID"));
                Field(h,"Zahlungsart",PaymentMeansLabel(Value(pay,n,c ? "ram:TypeCode" : "cbc:PaymentMeansCode")));
            }
            Field(h,"Mandatsreferenz",Value(root,n,c ? s+"ram:SpecifiedTradePaymentTerms/ram:DirectDebitMandateID" : "cac:PaymentMeans/cac:PaymentMandate/cbc:ID"));
            Field(h,"Gläubiger-ID",Value(root,n,c ? s+"ram:CreditorReferenceID" : "cac:AccountingSupplierParty/cac:Party/cac:PartyIdentification/cbc:ID[@schemeID='SEPA'] | cac:PayeeParty/cac:PartyIdentification/cbc:ID[@schemeID='SEPA']"));
            h.Append("</dl></section></main></body></html>");
            if(Encoding.UTF8.GetByteCount(h.ToString())>1400000) throw new InvalidDataException("Vorschau zu groß.");
            return h.ToString();
        }
    }
}
