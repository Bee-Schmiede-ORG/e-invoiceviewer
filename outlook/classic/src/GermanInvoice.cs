using System;
using System.Collections.Generic;
using System.IO;
using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace EInvoiceViewer.OutlookClassic {
    internal sealed class InvoiceMetadata {
        internal string SellerName = "";
        internal string SellerVatId = "";
        internal string BuyerName = "";
        internal string BuyerReference = "";
        internal string InvoiceNumber = "";
        internal string InvoiceDateDe = "";
        internal string InvoiceDateIso = "";
        internal string DueDateDe = "";
        internal string DueDateIso = "";
        internal string InvoiceKind = "";
        internal string FormatLabel = "";
        internal string SpecificationId = "";
        internal string OrderNumber = "";
        internal string Currency = "";
        internal string NetAmount = "";
        internal string GrossAmount = "";
        internal string PayableAmount = "";
    }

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
            if(node==null) return "";
            var value=node.SelectSingleNode(path,n);
            return value==null ? "" : value.InnerText.Trim();
        }
        private static string Attr(XmlNode node,XmlNamespaceManager n,string path,string attrName) {
            if(node==null) return "";
            var el=node.SelectSingleNode(path,n);
            if(el==null || el.Attributes==null) return "";
            var attr=el.Attributes[attrName];
            return attr==null ? "" : attr.Value.Trim();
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
        private static string ExactCurrencyAmount(XmlNode root,XmlNamespaceManager n,string path,string currency) {
            if(String.IsNullOrEmpty(currency)) return "";
            foreach(XmlNode node in root.SelectNodes(path,n)) {
                var attribute=node.Attributes==null ? null : node.Attributes["currencyID"];
                if(attribute!=null && String.Equals(attribute.Value,currency,StringComparison.OrdinalIgnoreCase))
                    return node.InnerText.Trim();
            }
            return "";
        }
        private static string E(string value) {return WebUtility.HtmlEncode(value);}
        private static void Field(StringBuilder h,string label,string value) {
            if(!String.IsNullOrEmpty(value)) h.Append("<dt>").Append(label).Append("</dt><dd>").Append(E(value)).Append("</dd>");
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
        private static void ReadDatePair(XmlNode root,XmlNamespaceManager n,string path,bool cii,out string dateDe,out string dateIso) {
            dateDe="";
            dateIso="";
            var dateNode=root.SelectSingleNode(path,n);
            string raw=dateNode==null ? "" : dateNode.InnerText.Trim();
            if(raw.Length==0) return;
            dateDe=raw;
            DateTime parsed;
            bool okFormat=!cii || (dateNode.Attributes!=null && dateNode.Attributes["format"]!=null && dateNode.Attributes["format"].Value=="102");
            if(okFormat && DateTime.TryParseExact(raw,cii ? "yyyyMMdd" : "yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out parsed)) {
                dateDe=parsed.ToString("dd.MM.yyyy",CultureInfo.InvariantCulture);
                dateIso=parsed.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
            } else if(DateTime.TryParseExact(raw,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out parsed)) {
                dateIso=parsed.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
            }
        }
        private static string DateLabel(XmlNode root,XmlNamespaceManager n,string path,bool cii) {
            string de,iso;
            ReadDatePair(root,n,path,cii,out de,out iso);
            return de;
        }
        private static string ExtractTaxId(XmlNode root,XmlNamespaceManager n,bool cii,string partyPath,bool wantVat) {
            if(cii) {
                foreach(XmlNode reg in root.SelectNodes(partyPath+"/ram:SpecifiedTaxRegistration",n)) {
                    var idNode=reg.SelectSingleNode("ram:ID",n);
                    if(idNode==null) continue;
                    string val=idNode.InnerText.Trim();
                    string scheme=idNode.Attributes!=null && idNode.Attributes["schemeID"]!=null ? idNode.Attributes["schemeID"].Value.Trim() : "";
                    if(wantVat && String.Equals(scheme,"VA",StringComparison.OrdinalIgnoreCase) && val.Length!=0) return val;
                    if(!wantVat && String.Equals(scheme,"FC",StringComparison.OrdinalIgnoreCase) && val.Length!=0) return val;
                }
            } else {
                foreach(XmlNode pts in root.SelectNodes(partyPath+"/cac:PartyTaxScheme",n)) {
                    string val=Value(pts,n,"cbc:CompanyID");
                    if(val.Length==0) continue;
                    string scheme=Value(pts,n,"cac:TaxScheme/cbc:ID");
                    if(wantVat && String.Equals(scheme,"VAT",StringComparison.OrdinalIgnoreCase)) return val;
                    if(!wantVat && !String.Equals(scheme,"VAT",StringComparison.OrdinalIgnoreCase)) return val;
                }
            }
            return "";
        }
        internal static InvoiceMetadata ReadMetadata(XmlElement root) {
            var meta=new InvoiceMetadata();
            if(!IsSupported(root)) return meta;
            var n=Names(root);
            bool c=IsCii(root);
            string d="rsm:ExchangedDocument/", ctx="rsm:ExchangedDocumentContext/",
                t="rsm:SupplyChainTradeTransaction/", agreement=t+"ram:ApplicableHeaderTradeAgreement/",
                s=t+"ram:ApplicableHeaderTradeSettlement/", sum=s+"ram:SpecifiedTradeSettlementHeaderMonetarySummation/";
            string sellerPath=c ? agreement+"ram:SellerTradeParty" : "cac:AccountingSupplierParty/cac:Party";
            string buyerPath=c ? agreement+"ram:BuyerTradeParty" : "cac:AccountingCustomerParty/cac:Party";
            meta.InvoiceNumber=Value(root,n,c ? d+"ram:ID" : "cbc:ID");
            meta.SellerName=c ? Value(root,n,sellerPath+"/ram:Name") : UblParty(root,n,sellerPath);
            meta.SellerVatId=ExtractTaxId(root,n,c,sellerPath,true);
            meta.BuyerName=c ? Value(root,n,buyerPath+"/ram:Name") : UblParty(root,n,buyerPath);
            meta.BuyerReference=Value(root,n,c ? agreement+"ram:BuyerReference" : "cbc:BuyerReference");
            string invDe,invIso,dueDe,dueIso;
            ReadDatePair(root,n,c ? d+"ram:IssueDateTime/udt:DateTimeString" : "cbc:IssueDate",c,out invDe,out invIso);
            ReadDatePair(root,n,c ? s+"ram:SpecifiedTradePaymentTerms/ram:DueDateDateTime/udt:DateTimeString" :
                "cbc:DueDate | cac:PaymentMeans/cbc:PaymentDueDate",c,out dueDe,out dueIso);
            meta.InvoiceDateDe=invDe;
            meta.InvoiceDateIso=invIso;
            meta.DueDateDe=dueDe;
            meta.DueDateIso=dueIso;
            string typeCode=Value(root,n,c ? d+"ram:TypeCode" : "cbc:InvoiceTypeCode | cbc:CreditNoteTypeCode");
            meta.InvoiceKind=InvoiceCodeLists.DocumentType(typeCode,root.LocalName=="CreditNote");
            meta.SpecificationId=Value(root,n,c ? ctx+"ram:GuidelineSpecifiedDocumentContextParameter/ram:ID" : "cbc:CustomizationID");
            string profile=InvoiceCodeLists.ProfileLabel(meta.SpecificationId);
            meta.FormatLabel=profile.Length!=0 ? profile : (c ? "CII" : (root.LocalName=="CreditNote" ? "UBL Gutschrift" : "UBL Rechnung"));
            meta.OrderNumber=Value(root,n,c ? agreement+"ram:BuyerOrderReferencedDocument/ram:IssuerAssignedID" : "cac:OrderReference/cbc:ID");
            meta.Currency=Value(root,n,c ? s+"ram:InvoiceCurrencyCode" : "cbc:DocumentCurrencyCode");
            meta.NetAmount=Value(root,n,c ? sum+"ram:TaxBasisTotalAmount" : "cac:LegalMonetaryTotal/cbc:TaxExclusiveAmount");
            meta.GrossAmount=Value(root,n,c ? sum+"ram:GrandTotalAmount" : "cac:LegalMonetaryTotal/cbc:TaxInclusiveAmount");
            meta.PayableAmount=Value(root,n,c ? sum+"ram:DuePayableAmount" : "cac:LegalMonetaryTotal/cbc:PayableAmount");
            return meta;
        }
        internal static string[] ReadReportMetadata(XmlElement root) {
            if(!IsSupported(root)) return new string[3];
            var meta=ReadMetadata(root);
            return new[]{meta.SellerName,meta.InvoiceNumber,meta.InvoiceDateDe};
        }
        private static string DocumentTitle(XmlElement root,XmlNamespaceManager n,bool cii) {
            string code=Value(root,n,cii ? "rsm:ExchangedDocument/ram:TypeCode" : "cbc:InvoiceTypeCode | cbc:CreditNoteTypeCode");
            return InvoiceCodeLists.DocumentType(code,root.LocalName=="CreditNote");
        }
        private static string UnitLabel(string code) {
            return InvoiceCodeLists.Unit(code);
        }
        private static string PaymentMeansLabel(string code) {
            return InvoiceCodeLists.PaymentMeans(code);
        }
        private static string QuantityWithUnit(XmlNode item,XmlNamespaceManager n,string path) {
            var node=item.SelectSingleNode(path,n);
            if(node==null) return "";
            string qty=node.InnerText.Trim();
            string unit=node.Attributes!=null && node.Attributes["unitCode"]!=null ? node.Attributes["unitCode"].Value.Trim() : "";
            return qty.Length==0 || unit.Length==0 ? qty : qty+" "+UnitLabel(unit);
        }
        private static string WithScheme(string value,string scheme) {
            if(value.Length==0) return "";
            if(scheme.Length==0) return value;
            string label=InvoiceCodeLists.ElectronicAddressScheme(scheme);
            return label==scheme ? value+" ("+scheme+")" : value+" ("+label+", "+scheme+")";
        }
        private static string MaskCardNumber(string raw) {
            string s=raw.Trim();
            if(s.Length==0) return "";
            if(s.IndexOf('*')>=0 || s.IndexOf('X')>=0 || s.IndexOf('x')>=0 || s.IndexOf('•')>=0) return s;
            int digits=0;
            for(int i=0;i<s.Length;i++) if(s[i]>='0' && s[i]<='9') digits++;
            if(digits<10) return s;
            string tail=s.Length>4 ? s.Substring(s.Length-4) : s;
            return "•••• "+tail;
        }
        private static void TaxIds(StringBuilder h,XmlNode root,XmlNamespaceManager n,bool cii,string partyPath,string vatLabel,string taxLabel) {
            string vat=ExtractTaxId(root,n,cii,partyPath,true);
            string tax=taxLabel==null ? "" : ExtractTaxId(root,n,cii,partyPath,false);
            Field(h,vatLabel,vat);
            if(taxLabel!=null) Field(h,taxLabel,tax);
        }
        private static void SummaryField(StringBuilder h,string label,string value) {
            Field(h,label,value.Length==0 ? "Nicht angegeben" : value);
        }
        internal static string[] ReadReportGross(XmlElement root) {
            if(!IsSupported(root)) return new string[2];
            var meta=ReadMetadata(root);
            return new[]{meta.GrossAmount,meta.Currency};
        }
        private static void AddPart(List<string> parts,string value) {
            if(!String.IsNullOrWhiteSpace(value)) parts.Add(value.Trim());
        }
        private static string Address(XmlNode root,XmlNamespaceManager n,string p,bool c) {
            var addr=root.SelectSingleNode(p,n);
            if(addr==null) return "";
            var lines=new List<string>();
            if(c) {
                AddPart(lines,Value(addr,n,"ram:LineOne"));
                AddPart(lines,Value(addr,n,"ram:LineTwo"));
                AddPart(lines,Value(addr,n,"ram:LineThree"));
            } else {
                AddPart(lines,Value(addr,n,"cbc:StreetName"));
                AddPart(lines,Value(addr,n,"cbc:AdditionalStreetName"));
                foreach(XmlNode extra in addr.SelectNodes("cac:AddressLine/cbc:Line",n))
                    AddPart(lines,extra.InnerText);
            }
            string zip=Value(addr,n,c ? "ram:PostcodeCode" : "cbc:PostalZone");
            string city=Value(addr,n,c ? "ram:CityName" : "cbc:CityName");
            string cityLine=(zip+" "+city).Trim();
            AddPart(lines,cityLine);
            AddPart(lines,Value(addr,n,c ? "ram:CountrySubDivisionName" : "cbc:CountrySubentity"));
            string countryCode=Value(addr,n,c ? "ram:CountryID" : "cac:Country/cbc:IdentificationCode");
            if(countryCode.Length!=0) {
                string countryName=InvoiceCodeLists.Country(countryCode);
                AddPart(lines,countryName==countryCode ? countryCode : countryName+" ("+countryCode+")");
            }
            return String.Join(", ",lines.ToArray());
        }
        private static string FormatPeriod(XmlNode node,XmlNamespaceManager n,bool cii) {
            string start=DateLabel(node,n,cii ? "ram:StartDateTime/udt:DateTimeString" : "cbc:StartDate",cii);
            string end=DateLabel(node,n,cii ? "ram:EndDateTime/udt:DateTimeString" : "cbc:EndDate",cii);
            if(start.Length==0 && end.Length==0) return "";
            return start.Length!=0 && end.Length!=0 ? start+" – "+end : start+end;
        }
        private static string FormatAllowanceCharge(XmlNode ac,XmlNamespaceManager n,bool cii) {
            string indicator=Value(ac,n,cii ? "ram:ChargeIndicator/udt:Indicator" : "cbc:ChargeIndicator");
            bool isCharge=String.Equals(indicator,"true",StringComparison.OrdinalIgnoreCase) || indicator=="1";
            string amount=Value(ac,n,cii ? "ram:ActualAmount" : "cbc:Amount");
            string reason=Value(ac,n,cii ? "ram:Reason" : "cbc:AllowanceChargeReason");
            string reasonCode=Value(ac,n,cii ? "ram:ReasonCode" : "cbc:AllowanceChargeReasonCode");
            if(amount.Length==0 && reason.Length==0 && reasonCode.Length==0) return "";
            string codeLabel=reasonCode.Length==0 ? "" : (isCharge ? InvoiceCodeLists.ChargeReason(reasonCode) : InvoiceCodeLists.AllowanceReason(reasonCode));
            string reasonText=reason;
            if(codeLabel.Length!=0) {
                if(reasonText.Length==0) reasonText=codeLabel+" ("+reasonCode+")";
                else if(!String.Equals(reasonText,codeLabel,StringComparison.OrdinalIgnoreCase))
                    reasonText=reasonText+" ["+codeLabel+"]";
            }
            return ((isCharge ? "Zuschlag (+) " : "Abschlag (-) ")+amount+(reasonText.Length==0 ? "" : " · "+reasonText)).Trim();
        }
        private static string FormatByteEstimate(string base64) {
            if(String.IsNullOrWhiteSpace(base64)) return "";
            int nonWs=0;
            int pad=0;
            for(int i=0;i<base64.Length;i++) {
                char ch=base64[i];
                if(Char.IsWhiteSpace(ch)) continue;
                nonWs++;
                if(ch=='=') pad++;
            }
            if(nonWs==0) return "";
            long bytes=Math.Max(0,((long)nonWs*3)/4 - Math.Min(pad,2));
            if(bytes<1024) return bytes.ToString(CultureInfo.InvariantCulture)+" B";
            return (bytes/1024.0).ToString("0.#",CultureInfo.InvariantCulture)+" KB";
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
            var meta=ReadMetadata(root);
            string reference=Value(root,n,c ? s+"ram:PaymentReference" : "cac:PaymentMeans/cbc:PaymentID");
            string iban="", bic="", means="";
            foreach(XmlNode pay in root.SelectNodes(c ? s+"ram:SpecifiedTradeSettlementPaymentMeans" : "cac:PaymentMeans",n)) {
                if(iban.Length==0) iban=Value(pay,n,c ? "ram:PayeePartyCreditorFinancialAccount/ram:IBANID" : "cac:PayeeFinancialAccount/cbc:ID");
                if(bic.Length==0) bic=Value(pay,n,c ? "ram:PayeeSpecifiedCreditorFinancialInstitution/ram:BICID" : "cac:PayeeFinancialAccount/cac:FinancialInstitutionBranch/cbc:ID");
                if(means.Length==0) means=PaymentMeansLabel(Value(pay,n,c ? "ram:TypeCode" : "cbc:PaymentMeansCode"));
            }
            var lines=new List<string>();
            if(meta.SellerName.Length!=0) lines.Add("Lieferant: "+meta.SellerName);
            if(meta.InvoiceNumber.Length!=0) lines.Add("Rechnungsnummer: "+meta.InvoiceNumber);
            if(meta.PayableAmount.Length!=0) lines.Add("Zahlbetrag: "+meta.PayableAmount+(meta.Currency.Length==0?"":" "+meta.Currency));
            if(meta.DueDateDe.Length!=0) lines.Add("Fällig am: "+meta.DueDateDe);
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
            string d="rsm:ExchangedDocument/", ctx="rsm:ExchangedDocumentContext/", t="rsm:SupplyChainTradeTransaction/",
                agreement=t+"ram:ApplicableHeaderTradeAgreement/", delivery=t+"ram:ApplicableHeaderTradeDelivery/",
                s=t+"ram:ApplicableHeaderTradeSettlement/", sum=s+"ram:SpecifiedTradeSettlementHeaderMonetarySummation/";
            string sellerPath=c ? agreement+"ram:SellerTradeParty" : "cac:AccountingSupplierParty/cac:Party";
            string buyerPath=c ? agreement+"ram:BuyerTradeParty" : "cac:AccountingCustomerParty/cac:Party";
            string title=DocumentTitle(root,n,c);
            var h=new StringBuilder("<!doctype html><html lang=\"de\"><head><meta charset=\"utf-8\"><meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\"><style>"+
                ":root{color-scheme:light;--surface:#fff;--paper:#f1ece1;--ink:#191b1f;--muted:#585247;--line:#c8bfab;--tint:#f9f6ee;--accent:#f1e2bd;--gold:#b8862b}"+
                "body{font:15px/1.45 'Segoe UI',sans-serif;color:var(--ink);background:var(--paper);margin:0}"+
                "main{max-width:1100px;margin:auto;padding:20px} header{padding:10px 14px 14px;background:var(--surface);border-top:4px solid var(--gold);margin:0 0 12px}"+
                "h1{font-size:clamp(24px,4vw,36px);line-height:1.2;margin:3px 0;font-weight:650} header p{margin:4px 0;color:var(--muted)} .brand{font-weight:700;letter-spacing:.07em;font-size:12px}"+
                ".sec-nav{display:flex;flex-wrap:wrap;gap:6px;margin:0 0 14px} .sec-nav a{color:var(--ink);background:var(--surface);border:1px solid var(--line);padding:5px 11px;text-decoration:none;font-size:13px;font-weight:600} .sec-nav a:hover,.sec-nav a:focus{background:var(--accent);outline:2px solid var(--gold);outline-offset:1px}"+
                ".panel{background:var(--surface);border:1px solid var(--line);margin:0 0 14px} h2{color:var(--ink);background:var(--accent);font-size:16px;margin:0;padding:8px 12px}"+
                ".empty-note{margin:0;padding:10px 12px;color:var(--muted);font-size:13px}"+
                "dl{display:grid;grid-template-columns:minmax(8em,32%) 1fr;margin:0} dt,dd{margin:0;padding:7px 12px;min-width:0;overflow-wrap:anywhere;border-bottom:1px solid var(--line)} dt{font-weight:600;background:var(--tint)}"+
                ".quick{grid-template-columns:auto minmax(0,1fr) auto minmax(0,1fr);margin-top:9px} .quick dt{background:transparent} .quick dt,.quick dd{padding:5px 8px}"+
                ".quick dd.payable{font-weight:700;font-variant-numeric:tabular-nums}"+
                ".sub{color:var(--muted);font-size:13px;margin-top:2px} .badge{display:inline-block;padding:0 5px;border:1px solid var(--line);background:var(--tint);font-size:12px;margin-left:3px}"+
                ".table-wrap{overflow-x:auto} table{width:100%;border-collapse:collapse;font-variant-numeric:tabular-nums}"+
                "th,td{text-align:left;padding:8px;border-bottom:1px solid var(--line);overflow-wrap:anywhere;vertical-align:top} th{background:var(--tint)} tbody tr:nth-child(even){background:var(--tint)}"+
                "th:first-child,td:first-child,th:nth-child(n+3),td:nth-child(n+3){text-align:right;white-space:nowrap} thead{display:table-header-group}tr{break-inside:avoid} .summary dd{font-variant-numeric:tabular-nums}"+
                "@media(max-width:650px){main{padding:10px}.quick{grid-template-columns:42% 1fr}dl{grid-template-columns:42% 1fr}dt,dd,th,td{padding:6px}table{min-width:460px}}"+
                "@media(forced-colors:active){header{border-top-color:CanvasText}.panel,dt,dd,th,td,.sec-nav a{border-color:CanvasText}}"+
                "@media print{body{background:#fff} main{padding:0} .sec-nav{display:none} h2{break-after:avoid}.table-wrap{overflow:visible}.panel{border-color:#a6a6a6}table{min-width:0}}"+
                (screenBrand ? ".screen-brand{display:none}@media screen{.screen-brand{display:block}.previous-brand{display:none}}" : "")+
                "</style></head><body><main>");
            var meta=ReadMetadata(root);
            string currency=meta.Currency;
            string due=meta.DueDateDe;
            string payment=meta.PayableAmount;
            string taxCurrency=Value(root,n,c ? s+"ram:TaxCurrencyCode" : "cbc:TaxCurrencyCode");
            h.Append("<header>");
            if(screenBrand) h.Append("<p class=\"brand screen-brand\">").Append(E(ProductInfo.Title)).Append("</p>");
            h.Append(screenBrand ? "<p class=\"brand previous-brand\">" : "<p class=\"brand\">")
                .Append("BEE-SCHMIEDE E-RECHNUNG</p><h1>").Append(E(title))
                .Append("</h1><p>Strukturierte Rechnungsdaten – keine formale Validierung</p><dl class=\"quick\">");
            SummaryField(h,"Rechnungsnummer",meta.InvoiceNumber);
            SummaryField(h,"Rechnungsdatum",meta.InvoiceDateDe);
            SummaryField(h,"Lieferant",meta.SellerName);
            SummaryField(h,"Fällig am",due);
            h.Append("<dt>Zahlbetrag</dt><dd class=\"payable\">").Append(E(
                payment.Length==0 ? "Nicht angegeben" : payment+(currency.Length==0 ? " (Währung nicht angegeben)" : " "+currency)))
                .Append("</dd></dl></header>");
            h.Append("<nav class=\"sec-nav\" aria-label=\"Abschnitte\">"+
                "<a href=\"#basis\">Basisdaten</a>"+
                "<a href=\"#positionen\">Positionen</a>"+
                "<a href=\"#summen\">Summen &amp; Zahlung</a>"+
                "<a href=\"#anlagen\">Anlagen</a></nav>");

            h.Append("<section id=\"basis\" class=\"panel\"><h2>Basisdaten und Beteiligte</h2><dl>");
            Field(h,"Lieferantenanschrift",Address(root,n,sellerPath+(c ? "/ram:PostalTradeAddress" : "/cac:PostalAddress"),c));
            TaxIds(h,root,n,c,sellerPath,"USt-IdNr. (Lieferant)","Steuernummer (Lieferant)");
            string sellerEa=Value(root,n,c ? sellerPath+"/ram:URIUniversalCommunication/ram:URIID" : sellerPath+"/cbc:EndpointID");
            string sellerEaScheme=Attr(root,n,c ? sellerPath+"/ram:URIUniversalCommunication/ram:URIID" : sellerPath+"/cbc:EndpointID","schemeID");
            Field(h,"Elektronische Adresse (Lieferant)",WithScheme(sellerEa,sellerEaScheme));
            // BG-6 Seller contact
            string contactName=Value(root,n,c ? sellerPath+"/ram:DefinedTradeContact/ram:PersonName" : sellerPath+"/cac:Contact/cbc:Name");
            string contactPhone=Value(root,n,c ? sellerPath+"/ram:DefinedTradeContact/ram:TelephoneUniversalCommunication/ram:CompleteNumber" : sellerPath+"/cac:Contact/cbc:Telephone");
            string contactEmail=Value(root,n,c ? sellerPath+"/ram:DefinedTradeContact/ram:EmailURIUniversalCommunication/ram:URIID" : sellerPath+"/cac:Contact/cbc:ElectronicMail");
            var contactParts=new List<string>();
            AddPart(contactParts,contactName);
            if(contactPhone.Length!=0) contactParts.Add("Tel.: "+contactPhone);
            if(contactEmail.Length!=0) contactParts.Add("E-Mail: "+contactEmail);
            Field(h,"Kontakt (Lieferant)",String.Join(" · ",contactParts.ToArray()));

            Field(h,"Empfänger",meta.BuyerName);
            string buyerId=Value(root,n,c ? buyerPath+"/ram:ID" : buyerPath+"/cac:PartyIdentification/cbc:ID");
            string buyerIdScheme=Attr(root,n,c ? buyerPath+"/ram:ID" : buyerPath+"/cac:PartyIdentification/cbc:ID","schemeID");
            if(buyerId.Length==0 && c) {
                buyerId=Value(root,n,buyerPath+"/ram:GlobalID");
                buyerIdScheme=Attr(root,n,buyerPath+"/ram:GlobalID","schemeID");
            }
            Field(h,"Kundennummer / Empfänger-ID",WithScheme(buyerId,buyerIdScheme));
            Field(h,"Empfängeranschrift",Address(root,n,buyerPath+(c ? "/ram:PostalTradeAddress" : "/cac:PostalAddress"),c));
            TaxIds(h,root,n,c,buyerPath,"USt-IdNr. (Empfänger)",null);
            string buyerEa=Value(root,n,c ? buyerPath+"/ram:URIUniversalCommunication/ram:URIID" : buyerPath+"/cbc:EndpointID");
            string buyerEaScheme=Attr(root,n,c ? buyerPath+"/ram:URIUniversalCommunication/ram:URIID" : buyerPath+"/cbc:EndpointID","schemeID");
            Field(h,"Elektronische Adresse (Empfänger)",WithScheme(buyerEa,buyerEaScheme));

            // BG-10 Payee
            string payeePath=c ? s+"ram:PayeeTradeParty" : "cac:PayeeParty";
            string payeeName=Value(root,n,payeePath+(c ? "/ram:Name" : "/cac:PartyName/cbc:Name"));
            string payeeId=Value(root,n,c ? payeePath+"/ram:ID" : payeePath+"/cac:PartyIdentification/cbc:ID");
            if(payeeName.Length!=0 || payeeId.Length!=0) {
                string payeeDisplay=payeeName.Length!=0 && payeeId.Length!=0 ? payeeName+" (ID: "+payeeId+")" : payeeName+payeeId;
                Field(h,"Zahlungsempfänger (BG-10)",payeeDisplay);
            }

            // BG-11 Seller tax representative
            string taxRepPath=c ? agreement+"ram:SellerTaxRepresentativeTradeParty" : "cac:TaxRepresentativeParty";
            string taxRepName=Value(root,n,taxRepPath+(c ? "/ram:Name" : "/cac:PartyName/cbc:Name"));
            string taxRepAddr=Address(root,n,taxRepPath+(c ? "/ram:PostalTradeAddress" : "/cac:PostalAddress"),c);
            string taxRepVat=ExtractTaxId(root,n,c,taxRepPath,true);
            if(taxRepName.Length!=0 || taxRepAddr.Length!=0 || taxRepVat.Length!=0) {
                var repParts=new List<string>();
                AddPart(repParts,taxRepName);
                AddPart(repParts,taxRepAddr);
                if(taxRepVat.Length!=0) repParts.Add("USt-IdNr.: "+taxRepVat);
                Field(h,"Steuervertreter (BG-11)",String.Join(" · ",repParts.ToArray()));
            }

            // BG-13 DeliverTo / ShipTo
            string shipPath=c ? delivery+"ram:ShipToTradeParty" : "cac:Delivery";
            string shipName=Value(root,n,c ? shipPath+"/ram:Name" : shipPath+"/cac:DeliveryParty/cac:PartyName/cbc:Name");
            string shipId=Value(root,n,c ? shipPath+"/ram:ID" : shipPath+"/cac:DeliveryLocation/cbc:ID");
            string shipAddr=Address(root,n,c ? shipPath+"/ram:PostalTradeAddress" : shipPath+"/cac:DeliveryLocation/cac:Address",c);
            if(shipName.Length!=0 || shipId.Length!=0 || shipAddr.Length!=0) {
                var shipParts=new List<string>();
                AddPart(shipParts,shipName);
                if(shipId.Length!=0) shipParts.Add("ID: "+shipId);
                AddPart(shipParts,shipAddr);
                Field(h,"Lieferanschrift / Lieferort (BG-13)",String.Join(" · ",shipParts.ToArray()));
            }

            Field(h,"Käuferreferenz / Leitweg-ID",meta.BuyerReference);
            Field(h,"Buchungsreferenz / Kostenstelle",Value(root,n,c ? s+"ram:ReceivableSpecifiedTradeAccountingAccount/ram:ID" : "cbc:AccountingCost"));
            Field(h,"Bestellnummer",meta.OrderNumber);
            Field(h,"Vertragsnummer",Value(root,n,c ? agreement+"ram:ContractReferencedDocument/ram:IssuerAssignedID" : "cac:ContractDocumentReference/cbc:ID"));
            Field(h,"Ausschreibung / Los (BT-17)",Value(root,n,c ? agreement+"ram:AdditionalReferencedDocument[ram:TypeCode='50']/ram:IssuerAssignedID" : "cac:OriginatorDocumentReference/cbc:ID"));
            string objectId=Value(root,n,c ? agreement+"ram:AdditionalReferencedDocument[ram:TypeCode='130']/ram:IssuerAssignedID" : "cac:AdditionalDocumentReference[cbc:DocumentTypeCode='130']/cbc:ID");
            string objectScheme=c ? Value(root,n,agreement+"ram:AdditionalReferencedDocument[ram:TypeCode='130']/ram:ReferenceTypeCode")
                : Attr(root,n,"cac:AdditionalDocumentReference[cbc:DocumentTypeCode='130']/cbc:ID","schemeID");
            Field(h,"Abrechnungsobjekt (BT-18)",WithScheme(objectId,objectScheme));
            Field(h,"Projektnummer",Value(root,n,c ? agreement+"ram:SpecifiedProcuringProject/ram:ID" : "cac:ProjectReference/cbc:ID"));
            Field(h,"Lieferscheinnummer",Value(root,n,c ? delivery+"ram:DespatchAdviceReferencedDocument/ram:IssuerAssignedID" : "cac:DespatchDocumentReference/cbc:ID"));
            Field(h,"Vorherige Rechnung",Value(root,n,c ? s+"ram:InvoiceReferencedDocument/ram:IssuerAssignedID" : "cac:BillingReference/cac:InvoiceDocumentReference/cbc:ID"));
            Field(h,"Leistungsdatum",DateLabel(root,n,c ? delivery+"ram:ActualDeliverySupplyChainEvent/ram:OccurrenceDateTime/udt:DateTimeString" : "cac:Delivery/cbc:ActualDeliveryDate",c));
            XmlNode hdrPeriod=root.SelectSingleNode(c ? s+"ram:BillingSpecifiedPeriod" : "cac:InvoicePeriod",n);
            if(hdrPeriod!=null) Field(h,"Leistungszeitraum",FormatPeriod(hdrPeriod,n,c));
            Field(h,"Währung",currency);
            if(taxCurrency.Length!=0 && !String.Equals(taxCurrency,currency,StringComparison.OrdinalIgnoreCase))
                Field(h,"Steuerwährung (BT-6)",taxCurrency);
            Field(h,"Geschäftsprozess (BT-23)",Value(root,n,c ? ctx+"ram:BusinessProcessSpecifiedDocumentContextParameter/ram:ID" : "cbc:ProfileID"));
            if(meta.SpecificationId.Length!=0) {
                string profLabel=InvoiceCodeLists.ProfileLabel(meta.SpecificationId);
                Field(h,"Profil / Spezifikation (BT-24)",profLabel==meta.SpecificationId ? meta.SpecificationId : profLabel+" ("+meta.SpecificationId+")");
            }
            int notes=0;
            foreach(XmlNode note in root.SelectNodes(c ? d+"ram:IncludedNote/ram:Content" : "cbc:Note",n)) {
                string text=Bound(note.InnerText.Trim(),1000);
                if(text.Length==0) continue;
                Field(h,"Rechnungshinweise",text);
                if(++notes>=10) break;
            }
            h.Append("</dl></section><section id=\"positionen\" class=\"panel\"><h2>Positionen</h2><div class=\"table-wrap\" role=\"region\" aria-label=\"Rechnungspositionen\"><table><thead><tr><th>Nr.</th><th>Artikel / Leistung</th><th>Menge</th><th>Preis</th><th>Preisbasis</th><th>Netto</th><th>Steuer %</th></tr></thead><tbody>");
            foreach(XmlNode item in root.SelectNodes(c ? t+"ram:IncludedSupplyChainTradeLineItem" : "cac:InvoiceLine | cac:CreditNoteLine",n)) {
                string ls="ram:SpecifiedLineTradeSettlement/";
                string prod=c ? "ram:SpecifiedTradeProduct/" : "cac:Item/";
                string lineId=Value(item,n,c ? "ram:AssociatedDocumentLineDocument/ram:LineID" : "cbc:ID");
                string itemName=Value(item,n,prod+(c ? "ram:Name" : "cbc:Name"));
                string itemDesc=Bound(Value(item,n,prod+(c ? "ram:Description" : "cbc:Description")),600);
                string sellerId=Value(item,n,c ? prod+"ram:SellerAssignedID" : prod+"cac:SellersItemIdentification/cbc:ID");
                string buyerItemId=Value(item,n,c ? prod+"ram:BuyerAssignedID" : prod+"cac:BuyersItemIdentification/cbc:ID");
                string globalId=Value(item,n,c ? prod+"ram:GlobalID" : prod+"cac:StandardItemIdentification/cbc:ID");
                string globalScheme=Attr(item,n,c ? prod+"ram:GlobalID" : prod+"cac:StandardItemIdentification/cbc:ID","schemeID");
                string orderLineRef=Value(item,n,c ? "ram:SpecifiedLineTradeAgreement/ram:BuyerOrderReferencedDocument/ram:LineID" : "cac:OrderLineReference/cbc:LineID");
                string lineObjectId=Value(item,n,c ? ls+"ram:AdditionalReferencedDocument[ram:TypeCode='130']/ram:IssuerAssignedID" : "cac:DocumentReference[cbc:DocumentTypeCode='130']/cbc:ID");
                string lineNote=Bound(Value(item,n,c ? "ram:AssociatedDocumentLineDocument/ram:IncludedNote/ram:Content" : "cbc:Note"),500);
                XmlNode linePeriodNode=item.SelectSingleNode(c ? ls+"ram:BillingSpecifiedPeriod" : "cac:InvoicePeriod",n);
                string linePeriod=linePeriodNode==null ? "" : FormatPeriod(linePeriodNode,n,c);
                string qty=QuantityWithUnit(item,n,c ? "ram:SpecifiedLineTradeDelivery/ram:BilledQuantity" : "cbc:InvoicedQuantity | cbc:CreditedQuantity");
                string price=Value(item,n,c ? "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:ChargeAmount" : "cac:Price/cbc:PriceAmount");
                string priceBase=Value(item,n,c ? "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:BasisQuantity" : "cac:Price/cbc:BaseQuantity");
                string lineTotal=Value(item,n,c ? ls+"ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount" : "cbc:LineExtensionAmount");
                string taxRate=Value(item,n,c ? ls+"ram:ApplicableTradeTax/ram:RateApplicablePercent" : "cac:Item/cac:ClassifiedTaxCategory/cbc:Percent");
                string taxCat=Value(item,n,c ? ls+"ram:ApplicableTradeTax/ram:CategoryCode" : "cac:Item/cac:ClassifiedTaxCategory/cbc:ID");
                string taxCell=taxRate;
                if(taxCat.Length!=0) taxCell=taxCell.Length!=0 ? taxCell+" % ("+taxCat+")" : taxCat;
                h.Append("<tr><td>").Append(E(lineId)).Append("</td><td>").Append(E(itemName));
                if(itemDesc.Length!=0) h.Append("<div class=\"sub\">").Append(E(itemDesc)).Append("</div>");
                if(sellerId.Length!=0) h.Append("<div class=\"sub\">Art.-Nr.: ").Append(E(sellerId)).Append("</div>");
                if(buyerItemId.Length!=0) h.Append("<div class=\"sub\">Käufer-Art.-Nr.: ").Append(E(buyerItemId)).Append("</div>");
                if(globalId.Length!=0) h.Append("<div class=\"sub\">Standard-ID: ").Append(E(WithScheme(globalId,globalScheme))).Append("</div>");
                if(orderLineRef.Length!=0) h.Append("<div class=\"sub\">Bestellpos.: ").Append(E(orderLineRef)).Append("</div>");
                if(lineObjectId.Length!=0) h.Append("<div class=\"sub\">Objekt-ID: ").Append(E(lineObjectId)).Append("</div>");
                if(linePeriod.Length!=0) h.Append("<div class=\"sub\">Zeitraum: ").Append(E(linePeriod)).Append("</div>");
                if(lineNote.Length!=0) h.Append("<div class=\"sub\">Hinweis: ").Append(E(lineNote)).Append("</div>");
                int attrCount=0;
                var attrs=new List<string>();
                foreach(XmlNode prop in item.SelectNodes(c ? prod+"ram:ApplicableProductCharacteristic" : prod+"cac:AdditionalItemProperty",n)) {
                    string pName=Value(prop,n,c ? "ram:Description" : "cbc:Name");
                    string pVal=Value(prop,n,"ram:Value | cbc:Value");
                    if(pName.Length==0 && pVal.Length==0) continue;
                    attrs.Add(pName.Length!=0 && pVal.Length!=0 ? pName+": "+pVal : pName+pVal);
                    if(++attrCount>=20) break;
                }
                if(attrs.Count!=0) h.Append("<div class=\"sub\">Merkmale: ").Append(E(String.Join(" · ",attrs.ToArray()))).Append("</div>");
                int acCount=0;
                foreach(XmlNode lac in item.SelectNodes(c ? ls+"ram:SpecifiedTradeAllowanceCharge" : "cac:AllowanceCharge",n)) {
                    string lacText=FormatAllowanceCharge(lac,n,c);
                    if(lacText.Length==0) continue;
                    h.Append("<div class=\"sub\">").Append(E(lacText)).Append("</div>");
                    if(++acCount>=20) break;
                }
                h.Append("</td><td>").Append(E(qty)).Append("</td><td>").Append(E(price)).Append("</td><td>").Append(E(priceBase))
                    .Append("</td><td>").Append(E(lineTotal)).Append("</td><td>").Append(E(taxCell)).Append("</td></tr>");
            }
            h.Append("</tbody></table></div></section><section id=\"summen\" class=\"panel summary\"><h2>Summen und Zahlung</h2><dl>");
            foreach(XmlNode ac in root.SelectNodes(c ? s+"ram:SpecifiedTradeAllowanceCharge" : "cac:AllowanceCharge",n)) {
                string detail=FormatAllowanceCharge(ac,n,c);
                if(detail.Length!=0) Field(h,"Zu-/Abschläge (Dokument)",detail);
            }
            Field(h,"Netto gesamt",meta.NetAmount);
            Field(h,"Steuer gesamt",TaxAmount(root,n,c ? sum+"ram:TaxTotalAmount" : "cac:TaxTotal/cbc:TaxAmount",currency));
            if(taxCurrency.Length!=0 && !String.Equals(taxCurrency,currency,StringComparison.OrdinalIgnoreCase)) {
                string taxInAcct=ExactCurrencyAmount(root,n,c ? sum+"ram:TaxTotalAmount" : "cac:TaxTotal/cbc:TaxAmount",taxCurrency);
                if(taxInAcct.Length!=0) Field(h,"Steuer in Steuerwährung (BT-111)",taxInAcct+" "+taxCurrency);
            }
            Field(h,"Brutto gesamt",meta.GrossAmount);
            Field(h,"Vorauszahlungen",Value(root,n,c ? sum+"ram:TotalPrepaidAmount" : "cac:LegalMonetaryTotal/cbc:PrepaidAmount"));
            Field(h,"Rundungsbetrag",Value(root,n,c ? sum+"ram:RoundingAmount" : "cac:LegalMonetaryTotal/cbc:PayableRoundingAmount"));
            Field(h,"Zahlbetrag",payment);
            foreach(XmlNode tax in root.SelectNodes(c ? s+"ram:ApplicableTradeTax" : "cac:TaxTotal/cac:TaxSubtotal",n)) {
                string cat=Value(tax,n,c ? "ram:CategoryCode" : "cac:TaxCategory/cbc:ID");
                string rate=Value(tax,n,c ? "ram:RateApplicablePercent" : "cac:TaxCategory/cbc:Percent");
                string exemption=Value(tax,n,c ? "ram:ExemptionReason" : "cac:TaxCategory/cbc:TaxExemptionReason");
                string exCode=Value(tax,n,c ? "ram:ExemptionReasonCode" : "cac:TaxCategory/cbc:TaxExemptionReasonCode");
                string exLabel=exCode.Length==0 ? "" : InvoiceCodeLists.VatExemptionReason(exCode);
                string exDisplay=exemption;
                if(exLabel.Length!=0) {
                    if(exDisplay.Length==0) exDisplay=exLabel;
                    else if(!String.Equals(exDisplay,exLabel,StringComparison.OrdinalIgnoreCase))
                        exDisplay=exDisplay+" – "+exLabel;
                }
                string catDisplay=cat.Length==0 ? "" : InvoiceCodeLists.VatCategory(cat)+" · ";
                Field(h,"Steueraufschlüsselung",catDisplay+rate+" % · "+Value(tax,n,c ? "ram:BasisAmount" : "cbc:TaxableAmount")+" → "+Value(tax,n,c ? "ram:CalculatedAmount" : "cbc:TaxAmount")+
                    (exDisplay.Length==0?"":" ("+exDisplay+")"));
            }
            Field(h,"Fällig am",due);
            Field(h,"Zahlungsreferenz",Value(root,n,c ? s+"ram:PaymentReference" : "cac:PaymentMeans/cbc:PaymentID"));
            string terms=Value(root,n,c ? s+"ram:SpecifiedTradePaymentTerms/ram:Description" : "cac:PaymentTerms/cbc:Note");
            Field(h,"Zahlungsbedingungen",terms);
            AppendSkonto(h,terms,payment,currency,meta.InvoiceDateDe);
            foreach(XmlNode pay in root.SelectNodes(c ? s+"ram:SpecifiedTradeSettlementPaymentMeans" : "cac:PaymentMeans",n)) {
                Field(h,"IBAN / Konto",Value(pay,n,c ? "ram:PayeePartyCreditorFinancialAccount/ram:IBANID" : "cac:PayeeFinancialAccount/cbc:ID"));
                Field(h,"Kontoinhaber",Value(pay,n,c ? "ram:PayeePartyCreditorFinancialAccount/ram:AccountName" : "cac:PayeeFinancialAccount/cbc:Name"));
                Field(h,"BIC",Value(pay,n,c ? "ram:PayeeSpecifiedCreditorFinancialInstitution/ram:BICID" : "cac:PayeeFinancialAccount/cac:FinancialInstitutionBranch/cbc:ID"));
                Field(h,"Zahlungsart",PaymentMeansLabel(Value(pay,n,c ? "ram:TypeCode" : "cbc:PaymentMeansCode")));
                // BG-18 Payment card information
                string cardId=Value(pay,n,c ? "ram:ApplicableTradeSettlementFinancialCard/ram:ID" : "cac:CardAccount/cbc:PrimaryAccountNumberID");
                string cardHolder=Value(pay,n,c ? "ram:ApplicableTradeSettlementFinancialCard/ram:CardholderName" : "cac:CardAccount/cbc:HolderName");
                if(cardId.Length!=0 || cardHolder.Length!=0) {
                    string masked=MaskCardNumber(cardId);
                    Field(h,"Kartenzahlung (BG-18)",(masked+(cardHolder.Length!=0 ? (masked.Length!=0 ? " · " : "")+"Inhaber: "+cardHolder : "")).Trim());
                }
            }
            Field(h,"Mandatsreferenz",Value(root,n,c ? s+"ram:SpecifiedTradePaymentTerms/ram:DirectDebitMandateID" : "cac:PaymentMeans/cac:PaymentMandate/cbc:ID"));
            Field(h,"Gläubiger-ID",Value(root,n,c ? s+"ram:CreditorReferenceID" : "cac:AccountingSupplierParty/cac:Party/cac:PartyIdentification/cbc:ID[@schemeID='SEPA'] | cac:PayeeParty/cac:PartyIdentification/cbc:ID[@schemeID='SEPA']"));
            h.Append("</dl></section>");

            // BG-24 Additional supporting documents / embedded attachments (metadata only, no data/external links)
            h.Append("<section id=\"anlagen\" class=\"panel\"><h2>Eingebettete Anlagen</h2>");
            int attCount=0;
            var attRows=new StringBuilder();
            XmlNodeList docRefs=root.SelectNodes(c ? agreement+"ram:AdditionalReferencedDocument" : "cac:AdditionalDocumentReference",n);
            foreach(XmlNode docRef in docRefs) {
                string docType=Value(docRef,n,c ? "ram:TypeCode" : "cbc:DocumentTypeCode");
                if(docType=="50" || docType=="130") continue;
                string refId=Value(docRef,n,c ? "ram:IssuerAssignedID" : "cbc:ID");
                string refDesc=Bound(Value(docRef,n,c ? "ram:Name" : "cbc:DocumentDescription"),300);
                string extUri=Value(docRef,n,c ? "ram:URIID" : "cac:Attachment/cac:ExternalReference/cbc:URI");
                XmlNode binNode=docRef.SelectSingleNode(c ? "ram:AttachmentBinaryObject" : "cac:Attachment/cbc:EmbeddedDocumentBinaryObject",n);
                string binName=binNode!=null && binNode.Attributes!=null && binNode.Attributes["filename"]!=null ? binNode.Attributes["filename"].Value.Trim() : "";
                string binMime=binNode!=null && binNode.Attributes!=null && binNode.Attributes["mimeCode"]!=null ? binNode.Attributes["mimeCode"].Value.Trim() : "";
                string binSize=binNode==null ? "" : FormatByteEstimate(binNode.InnerText);
                if(docType!="916" && binNode==null && extUri.Length==0 && refDesc.Length==0) continue;
                if(attCount>=50) break;
                attCount++;
                attRows.Append("<dt>").Append(E(refId.Length!=0 ? refId : "Anlage "+attCount.ToString(CultureInfo.InvariantCulture))).Append("</dt><dd>");
                var parts=new List<string>();
                AddPart(parts,refDesc);
                if(binName.Length!=0) parts.Add("Datei: "+binName);
                if(binMime.Length!=0) parts.Add("MIME: "+binMime);
                if(binSize.Length!=0) parts.Add("ca. "+binSize);
                if(extUri.Length!=0) parts.Add("Externe Referenz (nicht geladen): "+Bound(extUri,300));
                attRows.Append(E(parts.Count==0 ? "Metadatenreferenz" : String.Join(" · ",parts.ToArray()))).Append("</dd>");
            }
            if(attCount==0)
                h.Append("<p class=\"empty-note\">Keine eingebetteten Anlagen in dieser Rechnung.</p>");
            else
                h.Append("<dl>").Append(attRows).Append("</dl>");
            h.Append("</section></main></body></html>");
            if(Encoding.UTF8.GetByteCount(h.ToString())>1400000) throw new InvalidDataException("Vorschau zu groß.");
            return h.ToString();
        }
    }
}
