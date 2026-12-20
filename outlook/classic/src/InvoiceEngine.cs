using System;
using System.Collections.Generic;
using System.IO;
using System.Globalization;
using System.Linq;
using System.Net.Mail;
using System.Security.Cryptography.Pkcs;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Xsl;

namespace EInvoiceViewer.OutlookClassic {
    public sealed class Invoice {
        public string Name;
        public XmlDocument Document;
        public bool SenderMatches;
        public bool ContainerSenderMatches;
        public byte[] OriginalPdf;
        public byte[] OriginalBytes;
        public string AttachmentKind;
        public string AttachmentNotice;
        internal string EmbeddedXmlFingerprint;
        internal string ValidationSummary;
        internal CheckReport LastReport;
        public override string ToString() {
            return String.IsNullOrEmpty(AttachmentKind) ? Name : Name+"  |  "+AttachmentKind;
        }
    }
    public sealed class EmbeddedFile {
        public string Name;
        public byte[] Bytes;
        public bool Pdf;
        public override string ToString() { return Name; }
    }
    public static class InvoiceEngine {
        public const int MaxFile = 20 * 1024 * 1024;
        public const int MaxMessage = 32 * 1024 * 1024;
        public const int MaxEmbedded = 10 * 1024 * 1024;
        private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);
        private static readonly HashSet<string> Namespaces = new HashSet<string> {
            "http://www.fatturapa.gov.it/sdi/fatturapa/v1.0",
            "http://www.fatturapa.gov.it/sdi/fatturapa/v1.1",
            "http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.2",
            "http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.0"
        };
        public static bool IsSdiSender(string from) {return MailPolicy.IsSdiSender(from);}
        public static bool IsInvoiceName(string name) {return MailPolicy.IsInvoiceName(name);}
        public static Invoice ReadInvoice(byte[] bytes, string name, bool senderMatches) {
            if (bytes.Length > MaxFile) throw new InvalidDataException("Rechnung größer als 20 MiB.");
            byte[] originalBytes = bytes;
            byte[] originalPdf = name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) ? bytes : null;
            if (originalPdf != null) bytes = BoundedPdfWorker.ExtractXml(originalPdf);
            if (name.EndsWith(".p7m", StringComparison.OrdinalIgnoreCase)) {
                // Decode the CMS envelope only. Deliberately do not call CheckSignature.
                SignedCms cms = new SignedCms();
                cms.Decode(bytes);
                bytes = cms.ContentInfo.Content;
                if (bytes.Length > MaxFile) throw new InvalidDataException("P7M-Inhalt größer als 20 MiB.");
            }
            XmlReaderSettings settings = new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
                MaxCharactersInDocument = MaxFile, MaxCharactersFromEntities = 1024
            };
            XmlDocument doc = new XmlDocument { XmlResolver = null, PreserveWhitespace = true };
            using (MemoryStream stream = new MemoryStream(bytes))
            using (XmlReader reader = XmlReader.Create(stream, settings)) { doc.Load(reader); }
            XmlElement root = doc.DocumentElement;
            if (!GermanInvoice.IsSupported(root) && (root == null || !Namespaces.Contains(root.NamespaceURI) ||
                (root.LocalName != "FatturaElettronica" && root.LocalName != "FatturaElettronicaSemplificata")))
                throw new InvalidDataException("Unbekanntes oder noch nicht unterstütztes Rechnungs-XML.");
            Stack<Tuple<XmlNode,int>> stack = new Stack<Tuple<XmlNode,int>>();
            stack.Push(Tuple.Create((XmlNode)root,0));
            int count = 0;
            while (stack.Count > 0) {
                Tuple<XmlNode,int> item = stack.Pop();
                if (++count > 100000 || item.Item2 > 64) throw new InvalidDataException("Die Rechnung ist zu komplex.");
                foreach (XmlNode child in item.Item1.ChildNodes) stack.Push(Tuple.Create(child,item.Item2+1));
            }
            if (originalPdf != null && !GermanInvoice.IsCii(root)) throw new InvalidDataException("Das eingebettete XML ist keine unterstützte CII-Rechnung.");
            if (GermanInvoice.IsSupported(root)) GermanInvoice.RequireStructure(root);
            return new Invoice { Name = name, Document = doc, SenderMatches = senderMatches, OriginalPdf = originalPdf, OriginalBytes = originalBytes, EmbeddedXmlFingerprint = originalPdf == null ? null : Fingerprint(bytes) };
        }
        internal static string Fingerprint(byte[] bytes) {
            using(var stream=new MemoryStream(bytes,false)) return OutlookCheckStatus.Fingerprint(stream);
        }
        public static string SuggestedOriginalName(Invoice invoice,int pattern) {
            string originalName=invoice.Name??"";
            string safe=SafeName(originalName);
            string extension=originalName.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase) ? ".pdf" :
                originalName.EndsWith(".p7m",StringComparison.OrdinalIgnoreCase) ? ".p7m" : ".xml";
            if(safe.EndsWith(extension,StringComparison.OrdinalIgnoreCase)) safe=safe.Substring(0,safe.Length-extension.Length);
            var fields=GermanInvoice.ReadReportMetadata(invoice.Document?.DocumentElement);
            DateTime date;
            string iso=DateTime.TryParseExact(fields[2],"dd.MM.yyyy",CultureInfo.InvariantCulture,DateTimeStyles.None,out date)
                ? date.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture) : null;
            var parts=new List<string>();
            if(pattern!=2) {
                if(pattern==0 && iso!=null) parts.Add(iso);
                if(!String.IsNullOrWhiteSpace(fields[0])) parts.Add(fields[0]);
                if(!String.IsNullOrWhiteSpace(fields[1])) parts.Add(fields[1]);
            }
            string stem=SafeName(parts.Count==0 ? safe : String.Join("_",parts.ToArray())).TrimEnd(' ','.');
            if(stem.Length>0 && Char.IsHighSurrogate(stem[stem.Length-1])) stem=stem.Substring(0,stem.Length-1).TrimEnd(' ','.');
            if(stem.Length==0) stem="Anhang";
            // Windows ignores text after the first dot for reserved device names.
            if(Regex.IsMatch(stem,@"^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]|CONIN\$|CONOUT\$)(?:\.|$)",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))
                stem="_"+stem;
            return stem+extension;
        }
        public static string AvailableOriginalName(Invoice invoice,int pattern,string folder) {
            string name=SuggestedOriginalName(invoice,pattern);
            if(String.IsNullOrEmpty(folder)) return name;
            string stem=Path.GetFileNameWithoutExtension(name), extension=Path.GetExtension(name);
            for(int i=1;i<=1000;i++) {
                string candidate=i==1 ? name : stem+" ("+i.ToString(CultureInfo.InvariantCulture)+")"+extension;
                string path=Path.Combine(folder,candidate);
                if(!File.Exists(path) && !Directory.Exists(path)) return candidate;
            }
            return stem+"-"+Guid.NewGuid().ToString("N")+extension;
        }

        private static string UniquePdfField(string text,string allowedLabels) {
            var values=Regex.Matches(text,@"^[ \t]*(?:"+allowedLabels+@")[ \t]*:[ \t]*(?<value>[^\r\n]{1,140})$",
                RegexOptions.Multiline|RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
            return values.Count==1 ? values[0].Groups["value"].Value.Trim() : null;
        }
        private static bool HasDuplicateLabel(string text,string allowedLabels) {
            return Regex.Matches(text,@"^[ \t]*(?:"+allowedLabels+@")[ \t]*:",
                RegexOptions.Multiline|RegexOptions.IgnoreCase|RegexOptions.CultureInvariant).Count>1;
        }
        private static readonly HashSet<string> SellerStopWords=new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "gmbh","mbh","ag","kg","ohg","ug","gbr","ev","inc","ltd","corp","llc","se","co","und","der","die","das","van","von","rechnung","lieferant","firma"
        };
        private static bool MatchesSeller(string text,string seller) {
            if(String.IsNullOrWhiteSpace(seller)) return false;
            if(text.IndexOf(seller.Trim(),StringComparison.OrdinalIgnoreCase)>=0) return true;
            var required=new List<string>(3);
            foreach(Match word in Regex.Matches(seller,@"[\p{L}0-9]{4,}")) {
                if(SellerStopWords.Contains(word.Value)) continue;
                required.Add(word.Value);
                if(required.Count>=3) break;
            }
            if(required.Count==0) return false;
            foreach(string token in required) {
                if(!Regex.IsMatch(text,@"(?<![\p{L}0-9])"+Regex.Escape(token)+@"(?![\p{L}0-9])",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))
                    return false;
            }
            return true;
        }
        private static bool MatchesCurrency(string text,string currency) {
            if(String.IsNullOrWhiteSpace(currency)) return true;
            if(Regex.IsMatch(text,@"(?<![A-Za-z])"+Regex.Escape(currency.Trim())+@"(?![A-Za-z])",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))
                return true;
            return String.Equals(currency.Trim(),"EUR",StringComparison.OrdinalIgnoreCase) && text.IndexOf('€')>=0;
        }
        private static bool MatchesAmount(string text,decimal value) {
            string dePlain=value.ToString("0.00",CultureInfo.InvariantCulture).Replace('.',',');
            string deGrouped=value.ToString("#,##0.00",CultureInfo.InvariantCulture).Replace(',','\u0001').Replace('.',',').Replace('\u0001','.');
            string enPlain=value.ToString("0.00",CultureInfo.InvariantCulture);
            string enGrouped=value.ToString("#,##0.00",CultureInfo.InvariantCulture);
            string prefix=value>=0m ? @"(?<![0-9.,\-])" : @"(?<![0-9.,])";
            foreach(string variant in new[]{dePlain,deGrouped,enPlain,enGrouped}) {
                if(Regex.IsMatch(text,prefix+Regex.Escape(variant)+@"(?![0-9])",RegexOptions.CultureInvariant))
                    return true;
            }
            return false;
        }
        public static int SuggestSeparateXml(string text,IList<Invoice> attachments) {
            if(String.IsNullOrWhiteSpace(text) || text.Length>32*1024 || attachments==null) return -1;
            text=text.Replace("\r\n","\n").Replace('\r','\n');
            const string sellerLabels="Lieferant|Rechnungssteller";
            const string numberLabels=@"Rechnungsnummer|Rechnungs[- ]?Nr\.";
            const string dateLabels="Rechnungsdatum";
            const string grossLabels="Bruttobetrag|Brutto gesamt";
            if(HasDuplicateLabel(text,sellerLabels) || HasDuplicateLabel(text,numberLabels) ||
               HasDuplicateLabel(text,dateLabels) || HasDuplicateLabel(text,grossLabels)) return -1;
            string sellerLabel=UniquePdfField(text,sellerLabels);
            string numberLabel=UniquePdfField(text,numberLabels);
            string dateLabel=UniquePdfField(text,dateLabels);
            string grossLabel=UniquePdfField(text,grossLabels);
            if(sellerLabel!=null && numberLabel!=null && dateLabel!=null && grossLabel!=null) {
                DateTime pdfDate;
                if(!DateTime.TryParseExact(dateLabel,new[]{"dd.MM.yyyy","yyyy-MM-dd"},CultureInfo.InvariantCulture,DateTimeStyles.None,out pdfDate)) return -1;
                Match money=Regex.Match(grossLabel,@"^(?<value>-?[0-9]{1,13}[,.][0-9]{2})[ \t]+(?<currency>[A-Z]{3})$");
                decimal pdfAmount;
                if(!money.Success || !Decimal.TryParse(money.Groups["value"].Value.Replace(',','.'),NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out pdfAmount)) return -1;
                int candidate=-1;
                for(int i=0;i<attachments.Count;i++) {
                    var invoice=attachments[i];
                    if(invoice.Document==null || invoice.OriginalPdf!=null || !invoice.Name.EndsWith(".xml",StringComparison.OrdinalIgnoreCase)) continue;
                    var meta=GermanInvoice.ReadReportMetadata(invoice.Document.DocumentElement);
                    var amount=GermanInvoice.ReadReportGross(invoice.Document.DocumentElement);
                    decimal total;
                    if(String.Equals(sellerLabel,meta[0],StringComparison.OrdinalIgnoreCase) && numberLabel==meta[1] &&
                        pdfDate.ToString("dd.MM.yyyy",CultureInfo.InvariantCulture)==meta[2] && money.Groups["currency"].Value==amount[1] &&
                        Decimal.TryParse(amount[0],NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out total) && total==pdfAmount) {
                        if(candidate>=0) return -1;
                        candidate=i;
                    }
                }
                return candidate;
            }
            // Fallback for natural PDF letterheads without all four rigid "Label: Value" rows.
            // Still requires all independent invoice characteristics (incl. currency) and a single unambiguous candidate.
            int fallback=-1;
            for(int i=0;i<attachments.Count;i++) {
                var invoice=attachments[i];
                if(invoice.Document==null || invoice.OriginalPdf!=null || !invoice.Name.EndsWith(".xml",StringComparison.OrdinalIgnoreCase)) continue;
                var meta=GermanInvoice.ReadReportMetadata(invoice.Document.DocumentElement);
                var amount=GermanInvoice.ReadReportGross(invoice.Document.DocumentElement);
                string seller=meta[0], number=meta[1], dateDe=meta[2];
                decimal total;
                DateTime parsedDate;
                if(String.IsNullOrWhiteSpace(seller) || String.IsNullOrWhiteSpace(number) || number.Trim().Length<3 ||
                    !DateTime.TryParseExact(dateDe,"dd.MM.yyyy",CultureInfo.InvariantCulture,DateTimeStyles.None,out parsedDate) ||
                    !Decimal.TryParse(amount[0],NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out total))
                    continue;
                string dateIso=parsedDate.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
                bool hasNumber=Regex.IsMatch(text,@"(?<![A-Za-z0-9\-/])"+Regex.Escape(number.Trim())+@"(?![A-Za-z0-9\-/])",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
                bool hasDate=text.IndexOf(dateDe,StringComparison.Ordinal)>=0 || text.IndexOf(dateIso,StringComparison.Ordinal)>=0;
                if(hasNumber && hasDate && MatchesSeller(text,seller) && MatchesAmount(text,total) && MatchesCurrency(text,amount[1])) {
                    if(fallback>=0) return -1;
                    fallback=i;
                }
            }
            return fallback;
        }
        // Export the received bytes, not a reconstruction of the XML or PDF.
        public static void SaveOriginal(Invoice invoice, string destination) {
            if (invoice == null || invoice.OriginalBytes == null)
                throw new InvalidDataException("Originaldatei nicht verfügbar.");
            string target = Path.GetFullPath(destination);
            string staging = Path.Combine(Path.GetDirectoryName(target),
                ".invoice-" + Guid.NewGuid().ToString("N") + ".tmp");
            bool created = false;
            try {
                using (FileStream output = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                    created = true;
                    output.Write(invoice.OriginalBytes, 0, invoice.OriginalBytes.Length);
                    output.Flush(true);
                }
                // File.Move without overwrite preserves an existing target, including concurrent creation.
                File.Move(staging, target);
                created = false;
            } finally {
                if (created) {
                    try { File.Delete(staging); }
                    catch (IOException) {} catch (UnauthorizedAccessException) {}
                }
            }
        }
        public static string Render(Invoice invoice, string stylesheet) {
            return Render(invoice,stylesheet,false);
        }
        internal static string Render(Invoice invoice, string stylesheet, bool screenBrand) {
            if (GermanInvoice.IsSupported(invoice.Document.DocumentElement)) return GermanInvoice.Render(invoice.Document.DocumentElement,screenBrand);
            XslCompiledTransform transform = new XslCompiledTransform();
            using (XmlReader reader = XmlReader.Create(stylesheet, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                transform.Load(reader, new XsltSettings(false,false), null);
            string html;
            XmlWriterSettings outputSettings=transform.OutputSettings.Clone();
            outputSettings.Encoding=new UTF8Encoding(false);
            using(MemoryStream output=new MemoryStream()) {
                using(XmlWriter writer=XmlWriter.Create(output,outputSettings))
                    transform.Transform(invoice.Document,null,writer);
                html=Encoding.UTF8.GetString(output.ToArray());
            }
            int head = html.IndexOf("<head>",StringComparison.OrdinalIgnoreCase);
            if (head < 0) throw new InvalidDataException("Keine Vorschau erzeugt.");
            string extra = "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\">" +
                "<style>html,body{background:white} @media print{*{print-color-adjust:exact!important;-webkit-print-color-adjust:exact!important}tr{break-inside:avoid}}</style>";
            html = html.Insert(head+6,extra);
            if (Encoding.UTF8.GetByteCount(html) > 1900000) throw new InvalidDataException("Vorschau zu groß.");
            return html;
        }
        private static bool IsVerifiedPdf(byte[] data,string name,string formatOrMime) {
            bool hint=(name!=null && name.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase)) ||
                String.Equals(formatOrMime,"PDF",StringComparison.OrdinalIgnoreCase) ||
                String.Equals(formatOrMime,"application/pdf",StringComparison.OrdinalIgnoreCase);
            return hint && data.Length>=8 && Encoding.ASCII.GetString(data,0,5)=="%PDF-" &&
                Regex.IsMatch(Latin1.GetString(data,Math.Max(0,data.Length-1024),Math.Min(1024,data.Length)),@"%%EOF\s*$");
        }
        private static string MimeExtension(string mime) {
            if(String.IsNullOrWhiteSpace(mime)) return "";
            switch(mime.Trim().ToLowerInvariant()) {
                case "application/pdf": return ".pdf";
                case "text/csv": return ".csv";
                case "image/png": return ".png";
                case "image/jpeg": return ".jpg";
                case "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": return ".xlsx";
                default: return "";
            }
        }
        private static void AddEmbeddedBinary(List<EmbeddedFile> result,string base64,string fileName,string mimeCode) {
            if(result.Count>=200) throw new InvalidDataException("Zu viele Anlagen.");
            if(String.IsNullOrWhiteSpace(base64)) return;
            if(base64.Length>((MaxEmbedded+2)/3)*4+1024*1024) throw new InvalidDataException("Anlage größer als 10 MiB.");
            byte[] data=Convert.FromBase64String(base64);
            if(data.Length==0) throw new InvalidDataException("Anlage ist leer.");
            if(data.Length>MaxEmbedded) throw new InvalidDataException("Anlage größer als 10 MiB.");
            string name=SafeName(fileName);
            if(Path.GetExtension(name).Length==0) {
                string ext=MimeExtension(mimeCode);
                if(ext.Length!=0) name=SafeName(name+ext);
            }
            result.Add(new EmbeddedFile {Name=name,Bytes=data,Pdf=IsVerifiedPdf(data,name,mimeCode)});
        }
        public static IList<EmbeddedFile> Embedded(Invoice invoice) {
            List<EmbeddedFile> result = new List<EmbeddedFile>();
            if (invoice.OriginalPdf != null) result.Add(new EmbeddedFile { Name=SafeName(invoice.Name),Bytes=invoice.OriginalPdf,Pdf=true });
            foreach (XmlNode node in invoice.Document.SelectNodes("//*[local-name()='Allegati']")) {
                if (result.Count >= 200) throw new InvalidDataException("Zu viele Anlagen.");
                Func<string,string> text = key => {
                    foreach (XmlNode child in node.ChildNodes) if (child.LocalName == key) return child.InnerText.Trim();
                    return "";
                };
                string content = text("Attachment");
                if (content.Length > ((MaxEmbedded+2)/3)*4+1024*1024) throw new InvalidDataException("Anlage größer als 10 MiB.");
                byte[] data = Convert.FromBase64String(content);
                if (data.Length > MaxEmbedded) throw new InvalidDataException("Anlage größer als 10 MiB.");
                string name = SafeName(text("NomeAttachment"));
                bool pdf = String.IsNullOrEmpty(text("AlgoritmoCompressione")) && IsVerifiedPdf(data,name,text("FormatoAttachment"));
                result.Add(new EmbeddedFile {Name=name,Bytes=data,Pdf=pdf});
            }
            XmlElement root=invoice.Document.DocumentElement;
            if(GermanInvoice.IsSupported(root)) {
                var n=new XmlNamespaceManager(invoice.Document.NameTable);
                n.AddNamespace("cac","urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2");
                n.AddNamespace("cbc","urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2");
                n.AddNamespace("rsm","urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100");
                n.AddNamespace("ram","urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100");
                if(GermanInvoice.IsCii(root)) {
                    foreach(XmlNode bin in root.SelectNodes("rsm:SupplyChainTradeTransaction/ram:ApplicableHeaderTradeAgreement/ram:AdditionalReferencedDocument/ram:AttachmentBinaryObject",n)) {
                        string file=bin.Attributes?["filename"]?.Value?.Trim();
                        if(String.IsNullOrEmpty(file)) file=bin.ParentNode?.SelectSingleNode("ram:IssuerAssignedID",n)?.InnerText?.Trim();
                        string mime=bin.Attributes?["mimeCode"]?.Value?.Trim();
                        try {AddEmbeddedBinary(result,bin.InnerText.Trim(),file,mime);}
                        catch(FormatException) {} catch(InvalidDataException) {}
                    }
                } else {
                    foreach(XmlNode bin in root.SelectNodes("cac:AdditionalDocumentReference/cac:Attachment/cbc:EmbeddedDocumentBinaryObject",n)) {
                        string file=bin.Attributes?["filename"]?.Value?.Trim();
                        if(String.IsNullOrEmpty(file)) file=bin.ParentNode?.ParentNode?.SelectSingleNode("cbc:ID",n)?.InnerText?.Trim();
                        string mime=bin.Attributes?["mimeCode"]?.Value?.Trim();
                        try {AddEmbeddedBinary(result,bin.InnerText.Trim(),file,mime);}
                        catch(FormatException) {} catch(InvalidDataException) {}
                    }
                }
            }
            return result;
        }
        public static string SafeName(string name) {
            if (String.IsNullOrWhiteSpace(name)) return "Anhang";
            foreach (char c in Path.GetInvalidFileNameChars()) name=name.Replace(c,'_');
            name=Regex.Replace(name,@"[\p{Cc}\p{Cf}]","_").Trim().TrimEnd('.');
            if (name.Length>160) name=name.Substring(0,160);
            return String.IsNullOrWhiteSpace(name) ? "Anhang" : name;
        }
        private sealed class Budget { public int Parts=200; public long Decoded=64L*1024*1024; public Exception AttachmentError; public bool ListAttachments; }
        public static IList<Invoice> ReadEml(byte[] bytes, bool allowAny) {return ReadEml(bytes,allowAny,false);}
        public static IList<Invoice> ReadEml(byte[] bytes, bool allowAny,bool containerMatches) {return ReadEml(bytes,allowAny,containerMatches,false);}
        internal static IList<Invoice> ReadEml(byte[] bytes,bool allowAny,bool containerMatches,bool listAttachments) {
            if (bytes.Length>MaxMessage) throw new InvalidDataException("Nachricht größer als 32 MiB.");
            List<Invoice> result=new List<Invoice>();
            var budget = new Budget {ListAttachments=listAttachments};
            Message(Latin1.GetString(bytes),allowAny,containerMatches,budget,0,result);
            if(result.Count==0 && budget.AttachmentError!=null) throw new InvalidDataException("Kein lesbarer Rechnungsanhang.",budget.AttachmentError);
            return result;
        }
        private static Dictionary<string,string> Headers(string source,out string body) {
            int at=source.IndexOf("\r\n\r\n",StringComparison.Ordinal);
            int sep=4;
            if (at<0) {at=source.IndexOf("\n\n",StringComparison.Ordinal);sep=2;}
            if (at<0 || at>65536) throw new InvalidDataException("MIME-Kopfzeilen fehlen oder sind zu groß.");
            string head=Regex.Replace(source.Substring(0,at),@"\r?\n[ \t]+"," ");
            body=source.Substring(at+sep);
            Dictionary<string,string> fields=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            foreach (string line in head.Split('\n')) {
                int colon=line.IndexOf(':');
                if (colon<=0) continue;
                string key=line.Substring(0,colon).Trim();
                if (fields.ContainsKey(key)) {
                    if (key.Equals("From",StringComparison.OrdinalIgnoreCase) || key.Equals("Content-Type",StringComparison.OrdinalIgnoreCase) ||
                        key.Equals("Content-Transfer-Encoding",StringComparison.OrdinalIgnoreCase) || key.Equals("Content-Disposition",StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("Kritische MIME-Kopfzeile doppelt vorhanden.");
                    continue;
                }
                fields[key]=line.Substring(colon+1).Trim();
            }
            return fields;
        }
        private static string Get(Dictionary<string,string> h,string key,string fallback) {
            string value; return h.TryGetValue(key,out value) ? value : fallback;
        }
        private static string Parameter(string header,string key) {
            Match match=Regex.Match(header,@"(?:^|;)\s*"+Regex.Escape(key)+@"(?<extended>\*)?\s*=\s*(?:""(?<quoted>[^""]*)""|(?<plain>[^;\r\n]*))",RegexOptions.IgnoreCase);
            if (!match.Success) return "";
            string value=(match.Groups["quoted"].Success ? match.Groups["quoted"].Value : match.Groups["plain"].Value).Trim();
            if (match.Groups["extended"].Success) {
                int marker=value.IndexOf("''",StringComparison.Ordinal);
                value=Uri.UnescapeDataString(marker>=0 ? value.Substring(marker+2) : value);
            }
            return Regex.Replace(value,@"=\?([^?]+)\?([bq])\?([^?]*)\?=",m => {
                byte[] data=m.Groups[2].Value.Equals("b",StringComparison.OrdinalIgnoreCase) ?
                    Convert.FromBase64String(m.Groups[3].Value) : QuotedPrintable(m.Groups[3].Value.Replace('_',' '));
                return Encoding.GetEncoding(m.Groups[1].Value).GetString(data);
            },RegexOptions.IgnoreCase);
        }
        private static byte[] QuotedPrintable(string value) {
            value=Regex.Replace(value,@"=\r?\n","");
            using (MemoryStream output=new MemoryStream()) {
                for (int i=0;i<value.Length;i++) {
                    if (value[i]=='=' && i+2<value.Length && Regex.IsMatch(value.Substring(i+1,2),@"^[0-9A-Fa-f]{2}$")) {
                        output.WriteByte(Convert.ToByte(value.Substring(i+1,2),16)); i+=2;
                    } else output.WriteByte((byte)value[i]);
                }
                return output.ToArray();
            }
        }
        private static byte[] Decode(string body,Dictionary<string,string> fields,Budget budget) {
            string encoding=Get(fields,"Content-Transfer-Encoding","7bit").ToLowerInvariant();
            byte[] bytes;
            switch (encoding) {
                case "base64": bytes=Convert.FromBase64String(body); break;
                case "quoted-printable": bytes=QuotedPrintable(body); break;
                case "7bit": case "8bit": case "binary": bytes=Latin1.GetBytes(body); break;
                default: throw new InvalidDataException("MIME-Kodierung wird nicht unterstützt.");
            }
            budget.Decoded-=bytes.Length;
            if (budget.Decoded<0) throw new InvalidDataException("MIME-Nachricht ist zu komplex.");
            return bytes;
        }
        private static void Message(string source,bool any,bool containerMatches,Budget budget,int depth,List<Invoice> result) {
            string body; Dictionary<string,string> headers=Headers(source,out body);
            string from=Get(headers,"From","");
            Part(headers,body,from,any,containerMatches,budget,depth,result);
        }
        private static void Part(Dictionary<string,string> h,string body,string from,bool any,bool containerMatches,Budget budget,int depth,List<Invoice> result) {
            if (--budget.Parts<0 || depth>6) throw new InvalidDataException("Zu viele MIME-Teile oder zu tiefe Verschachtelung.");
            string type=Get(h,"Content-Type","text/plain");
            if (type.StartsWith("multipart/",StringComparison.OrdinalIgnoreCase)) {
                string boundary=Parameter(type,"boundary");
                if (boundary.Length==0 || boundary.Length>200) throw new InvalidDataException("Ungültige MIME-Teilgrenze.");
                MatchCollection markers=Regex.Matches(body,@"(?m)^--"+Regex.Escape(boundary)+@"(?<end>--)?[ \t]*(?:\r?\n|$)");
                if (markers.Count<2 || !markers[markers.Count-1].Groups["end"].Success) throw new InvalidDataException("MIME-Nachricht ist unvollständig.");
                for (int i=0;i<markers.Count-1;i++) {
                    if (markers[i].Groups["end"].Success) break;
                    int start=markers[i].Index+markers[i].Length, end=markers[i+1].Index;
                    if (end>=2 && body.Substring(end-2,2)=="\r\n") end-=2;
                    else if (end>=1 && body[end-1]=='\n') end--;
                    if (end<start) throw new InvalidDataException("Leerer MIME-Teil.");
                    string childBody; Dictionary<string,string> child=Headers(body.Substring(start,end-start),out childBody);
                    Part(child,childBody,from,any,containerMatches,budget,depth+1,result);
                }
                return;
            }
            string name=Parameter(Get(h,"Content-Disposition",""),"filename");
            if (name.Length==0) name=Parameter(type,"name");
            bool nested=type.Split(';')[0].Trim().Equals("message/rfc822",StringComparison.OrdinalIgnoreCase) ||
                name.EndsWith(".eml",StringComparison.OrdinalIgnoreCase);
            if (nested) {
                try {
                    byte[] raw=Decode(body,h,budget);
                    if (raw.Length>MaxMessage) throw new InvalidDataException("Angehängte Nachricht ist zu groß.");
                    Message(Latin1.GetString(raw),any,containerMatches||IsSdiSender(from),budget,depth+1,result);
                } catch(Exception error) when(budget.ListAttachments && budget.Decoded>=0 && budget.Parts>=0 &&
                    (error is InvalidDataException || error is FormatException)) {
                    result.Add(new Invoice {Name=SafeName(name),AttachmentKind="Nicht lesbare eingebettete Nachricht"});
                }
            } else if (IsInvoiceName(name) && (any || containerMatches || IsSdiSender(from))) {
                byte[] raw=null;
                try {
                    raw=Decode(body,h,budget);
                    Invoice invoice=ReadInvoice(raw,name,IsSdiSender(from));
                    invoice.ContainerSenderMatches=containerMatches && !invoice.SenderMatches;
                    result.Add(invoice);
                } catch(Exception error) {
                    if(budget.Decoded<0 || !(error is InvalidDataException || error is XmlException || error is System.Security.Cryptography.CryptographicException || error is FormatException)) throw;
                    if(!budget.ListAttachments && raw==null) throw;
                    if(budget.AttachmentError==null) budget.AttachmentError=error;
                    if(budget.ListAttachments) {
                        bool plain=error is InvalidDataException && error.Message==BoundedPdfWorker.NoXml &&
                            name.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase);
                        result.Add(new Invoice {Name=SafeName(name),AttachmentKind=plain?"PDF ohne Rechnungs-XML":"Nicht klassifizierbarer Anhang",
                            AttachmentNotice=plain?"Nicht formal als E-Rechnung prüfbar.":"Der Anhang konnte nicht sicher gelesen oder als Rechnung erkannt werden.",
                            OriginalPdf=plain?raw:null,OriginalBytes=plain?raw:null});
                    }
                }
            } else if(budget.ListAttachments && name.Length>0) {
                result.Add(new Invoice {Name=SafeName(name),AttachmentKind="Sonstiger Anhang"});
            }
        }
    }
}
