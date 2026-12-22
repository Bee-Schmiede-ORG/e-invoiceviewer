using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace EInvoiceViewer.OutlookClassic {
    internal static class HtmlPdfExporter {
        internal const int DefaultTimeoutMs=20000;
        private const int MaxTimeoutMs=120000;
        private const int MaxDataUriChars=2*1024*1024-1024;
        private const int MaxReportHtmlBytes=1350000;
        private const int MaxMailHtmlBytes=1200000;
        private const int MaxSanitizedTagDepth=64;

        private static readonly HashSet<string> AllowedMailTags=new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "p","br","div","span","b","strong","i","em","u","s","strike","del","ins","small","sub","sup",
            "blockquote","pre","code","hr","h1","h2","h3","h4","h5","h6","ul","ol","li","dl","dt","dd",
            "table","thead","tbody","tfoot","tr","th","td","caption","a","font","center","bdo","abbr","cite","q"
        };

        private static readonly HashSet<string> VoidMailTags=new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "br","hr"
        };

        private static readonly HashSet<string> DroppedSubtreeTags=new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "script","style","iframe","frameset","object","applet","form","button","select","textarea",
            "head","title","noscript","noembed","template","svg","math","video","audio","canvas","portal","xml","xmp"
        };

        private static readonly HashSet<string> AllowedAlignValues=new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "left","right","center","justify"
        };

        internal static string BuildValidationReportHtml(CheckReport report,IEnumerable<KeyValuePair<string,string>> metadata,
            IList<ValidationAreaSummary> overview,bool isHybrid) {
            var h=new StringBuilder(8192);
            h.Append("<!doctype html><html lang=\"de\"><head><meta charset=\"utf-8\">");
            h.Append("<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\">");
            h.Append("<title>Validierungsbericht · ").Append(E(ProductInfo.Title)).Append("</title><style>");
            h.Append(
                "@page{size:A4 portrait;margin:12mm}"+
                ":root{color-scheme:light;--surface:#fff;--paper:#f1ece1;--ink:#191b1f;--muted:#585247;--line:#c8bfab;--tint:#f9f6ee;--accent:#f1e2bd;--brass:#b8862b}"+
                "*{box-sizing:border-box;-webkit-print-color-adjust:exact;print-color-adjust:exact}"+
                "body{font:10.5pt/1.45 'Segoe UI',Arial,sans-serif;color:var(--ink);background:var(--paper);margin:0}"+
                "main{max-width:190mm;margin:0 auto;padding:8px}"+
                "header{background:var(--surface);border:1px solid var(--line);border-top:4px solid var(--brass);padding:12px 16px;margin:0 0 10px}"+
                ".brand{font-weight:700;letter-spacing:.08em;font-size:8.5pt;color:var(--muted);margin:0 0 2px;text-transform:uppercase}"+
                "h1{font-size:18pt;line-height:1.2;margin:0 0 4px;font-weight:700;color:var(--ink)}"+
                ".subtitle{margin:0;color:var(--muted);font-size:9pt}"+
                ".status-banner{padding:9px 14px;border:1px solid var(--line);border-left-width:5px;margin:0 0 10px;font-weight:700;font-size:10.5pt;background:var(--surface);break-inside:avoid}"+
                ".status-valid{background:#e1f3e7;border-left-color:#1e6b3a;color:#144626}"+
                ".status-invalid{background:#fce8e6;border-left-color:#a5281b;color:#6d1a12}"+
                ".status-pending{background:#f5efde;border-left-color:var(--brass);color:var(--ink)}"+
                ".status-counts{display:inline-block;margin-left:8px;font-weight:400;font-size:9.5pt;color:var(--ink)}"+
                "section.panel{background:var(--surface);border:1px solid var(--line);margin:0 0 10px}"+
                "h2{color:var(--ink);background:var(--accent);font-size:10.5pt;margin:0;padding:6px 12px;border-bottom:1px solid var(--line);break-after:avoid}"+
                "table{width:100%;border-collapse:collapse;font-size:9pt;font-variant-numeric:tabular-nums}"+
                "thead{display:table-header-group}tr{break-inside:avoid}"+
                "th,td{text-align:left;padding:5px 8px;border-bottom:1px solid var(--line);vertical-align:top;overflow-wrap:anywhere}"+
                "th{background:var(--tint);font-weight:700;font-size:8.5pt}"+
                "tbody tr:nth-child(even){background:var(--tint)}"+
                "table.meta td.meta-key{width:28%;font-weight:600;background:var(--tint);white-space:nowrap}"+
                "code.sha256{font-family:Consolas,'Courier New',monospace;font-size:8.2pt;word-break:break-all;background:#f4f1ea;padding:1px 4px;border-radius:2px}"+
                "td.num,th.num{text-align:center;width:10%;white-space:nowrap}"+
                "td.st-pass{background:#ebf7ef;color:#144626;font-weight:600}"+
                "td.st-fail{background:#f9e2e4;color:#6d1a12;font-weight:600}"+
                "td.st-warn{background:#fff4d3;color:#6b4e00;font-weight:600}"+
                "td.st-na{background:#f0f2f5;color:#4a4e54}"+
                "td.st-skip{background:#f5efde;color:#585247}"+
                "td.num-err{background:#f9e2e4;color:#6d1a12;font-weight:700}"+
                "td.num-warn{background:#fff4d3;color:#6b4e00;font-weight:700}"+
                "td.num-hint{background:#dff1fb;color:#134e6f;font-weight:700}"+
                "td.num-ok{background:#ebf7ef;color:#144626}"+
                ".pill{display:inline-block;padding:1px 6px;border-radius:3px;font-size:8pt;font-weight:700;white-space:nowrap}"+
                ".pill-err{background:#f9e2e4;color:#6d1a12}.pill-warn{background:#fff4d3;color:#6b4e00}.pill-hint{background:#dff1fb;color:#134e6f}"+
                ".rule-code{font-family:Consolas,'Courier New',monospace;font-size:8.2pt;white-space:nowrap}"+
                ".loc{font-family:Consolas,'Courier New',monospace;font-size:7.8pt;word-break:break-all;color:var(--muted)}"+
                ".orig-msg{display:block;margin-top:2px;font-size:8.2pt;color:var(--muted)}"+
                ".details-box{padding:8px 12px;white-space:pre-wrap;overflow-wrap:anywhere;font-size:9pt;margin:0}"+
                ".note-row{padding:6px 12px;font-size:8.5pt;color:var(--muted);background:var(--tint);border-top:1px solid var(--line);margin:0}"+
                ".legal{background:var(--tint);border:1px solid var(--line);border-left:4px solid var(--brass);padding:8px 12px;font-size:8.5pt;color:var(--ink);margin:0 0 8px;break-inside:avoid}"+
                "footer{font-size:8pt;color:var(--muted);text-align:right;padding:2px 0}"+
                "@media print{body{background:#fff}main{padding:0;max-width:none}header,section.panel{border-color:#b8b2a6}}"
            );
            h.Append("</style></head><body><main>");

            string profile=report!=null && !String.IsNullOrWhiteSpace(report.Profile) ? report.Profile : "Nicht angegeben";
            h.Append("<header><p class=\"brand\">").Append(E(ProductInfo.Publisher)).Append(" · ").Append(E(ProductInfo.Title))
                .Append("</p><h1>Validierungsbericht</h1><p class=\"subtitle\">")
                .Append(E(profile)).Append("</p></header>");

            string statusClass="status-pending";
            string statusTitle="Nicht geprüft";
            string countsText="";
            if(report!=null) {
                statusTitle=report.Summary;
                if(report.Status==CheckStatus.Valid) statusClass="status-valid";
                else if(report.Status==CheckStatus.Invalid) statusClass="status-invalid";
                countsText=report.ErrorCount+" Fehler · "+report.WarningCount+" Warnungen · "+report.HintCount+" Hinweise";
            }
            h.Append("<div class=\"status-banner ").Append(statusClass).Append("\">").Append(E(statusTitle));
            if(countsText.Length>0)
                h.Append(" <span class=\"status-counts\">· ").Append(E(countsText)).Append("</span>");
            h.Append("</div>");

            if(metadata!=null) {
                var metaRows=new StringBuilder();
                foreach(var entry in metadata) {
                    if(String.IsNullOrWhiteSpace(entry.Key)) continue;
                    metaRows.Append("<tr><td class=\"meta-key\">").Append(E(entry.Key)).Append("</td><td>");
                    if(entry.Key.IndexOf("SHA-256",StringComparison.OrdinalIgnoreCase)>=0)
                        metaRows.Append("<code class=\"sha256\">").Append(E(entry.Value??"")).Append("</code>");
                    else
                        metaRows.Append(E(entry.Value??""));
                    metaRows.Append("</td></tr>");
                }
                if(metaRows.Length>0) {
                    h.Append("<section class=\"panel\"><h2>Basisinformationen</h2><table class=\"meta\"><tbody>")
                        .Append(metaRows).Append("</tbody></table></section>");
                }
            }

            IList<ValidationAreaSummary> areas=overview;
            if(areas==null && report!=null) areas=ValidationOverview.Create(report,isHybrid);
            if(areas!=null && areas.Count>0) {
                h.Append("<section class=\"panel\"><h2>")
                    .Append(report!=null && report.FindingsTruncated ? "Prüfübersicht (Befunde gekürzt)" : "Prüfübersicht")
                    .Append("</h2><table><thead><tr><th>Prüfbereich</th><th>Status</th><th class=\"num\">Fehler</th><th class=\"num\">Warnungen</th><th class=\"num\">Hinweise</th></tr></thead><tbody>");
                foreach(var area in areas) {
                    if(area==null) continue;
                    string stClass;
                    switch(area.Status) {
                        case ValidationAreaStatus.Passed: stClass="st-pass";break;
                        case ValidationAreaStatus.Failed: stClass="st-fail";break;
                        case ValidationAreaStatus.Warnings: stClass="st-warn";break;
                        case ValidationAreaStatus.NotApplicable: stClass="st-na";break;
                        default: stClass="st-skip";break;
                    }
                    h.Append("<tr><td>").Append(E(area.Name??"")).Append("</td><td class=\"").Append(stClass).Append("\">")
                        .Append(E(area.StatusText)).Append("</td><td class=\"num ").Append(area.Errors==0?"num-ok":"num-err").Append("\">")
                        .Append(area.Errors.ToString(CultureInfo.InvariantCulture))
                        .Append("</td><td class=\"num ").Append(area.Warnings==0?"num-ok":"num-warn").Append("\">")
                        .Append(area.Warnings.ToString(CultureInfo.InvariantCulture))
                        .Append("</td><td class=\"num ").Append(area.Hints==0?"num-ok":"num-hint").Append("\">")
                        .Append(area.Hints.ToString(CultureInfo.InvariantCulture))
                        .Append("</td></tr>");
                }
                h.Append("</tbody></table>");
                if(report!=null && report.FindingsTruncated)
                    h.Append("<p class=\"note-row\">Die Prüfübersicht basiert auf den gespeicherten Befunden; weitere Meldungen wurden gekürzt.</p>");
                h.Append("</section>");
            }

            string detailsHeading=report!=null && !String.IsNullOrEmpty(report.Counts) ? "Prüfdetails · "+report.Counts : "Prüfdetails";
            h.Append("<section class=\"panel\"><h2>").Append(E(detailsHeading)).Append("</h2>");
            if(report!=null && report.Findings!=null && report.Findings.Count>0) {
                bool isRestricted=isHybrid && HybridXmlResult.IsRestrictedReport(report);
                bool isHybridXRechnung=isHybrid && ValidationOverview.IsHybridXRechnung(report);
                h.Append("<table><thead><tr><th>Schweregrad</th><th>Prüfbereich</th><th>Regel-ID</th><th>Fundstelle</th><th>Erläuterung / Meldung</th></tr></thead><tbody>");
                int renderedBytes=Encoding.UTF8.GetByteCount(h.ToString());
                bool htmlTruncated=false;
                for(int i=0;i<report.Findings.Count;i++) {
                    var f=report.Findings[i];
                    if(f==null) continue;
                    var row=new StringBuilder(512);
                    string level=f.GermanLevel;
                    string pillClass=level=="Fehler" ? "pill-err" : (level=="Warnung" ? "pill-warn" : "pill-hint");
                    string area=ValidationOverview.AreaForFinding(f,isHybrid,isRestricted,isHybridXRechnung);
                    string rule=String.IsNullOrWhiteSpace(f.Rule) ? "ohne Regelnummer" : f.Rule;
                    string loc=String.IsNullOrWhiteSpace(f.Location) ? "nicht ausgewiesen" : f.Location;
                    row.Append("<tr><td><span class=\"pill ").Append(pillClass).Append("\">").Append(E(level)).Append("</span></td>")
                        .Append("<td>").Append(E(area)).Append("</td>")
                        .Append("<td class=\"rule-code\">").Append(E(rule)).Append("</td>")
                        .Append("<td class=\"loc\">").Append(E(loc)).Append("</td><td>");
                    if(!String.IsNullOrEmpty(f.Explanation)) {
                        row.Append(E(f.Explanation));
                        if(!String.IsNullOrEmpty(f.Message))
                            row.Append("<span class=\"orig-msg\">Original: ").Append(E(f.Message)).Append("</span>");
                    } else {
                        row.Append(E(f.Message??""));
                    }
                    row.Append("</td></tr>");
                    string rowText=row.ToString();
                    int rowBytes=Encoding.UTF8.GetByteCount(rowText);
                    if(renderedBytes+rowBytes>MaxReportHtmlBytes) {
                        htmlTruncated=true;
                        break;
                    }
                    h.Append(rowText);
                    renderedBytes+=rowBytes;
                }
                h.Append("</tbody></table>");
                if(htmlTruncated)
                    h.Append("<p class=\"note-row\">Weitere Befunde wurden aus technischen Größengründen in dieser PDF-Ansicht gekürzt. Der vollständige Satz steht als Validator-XML oder CSV zur Verfügung.</p>");
                if(!String.IsNullOrEmpty(report.NextStep))
                    h.Append("<p class=\"note-row\"><strong>Nächster Schritt:</strong> ").Append(E(report.NextStep)).Append("</p>");
            } else {
                string detailText=report!=null ? (report.Details??"") : "Keine Prüfdetails verfügbar.";
                if(report!=null && !String.IsNullOrEmpty(report.NextStep))
                    detailText+="\r\n\r\nNächster Schritt: "+report.NextStep;
                h.Append("<div class=\"details-box\">").Append(E(detailText)).Append("</div>");
            }
            h.Append("</section>");

            h.Append("<div class=\"legal\"><strong>Rechtlicher Hinweis:</strong> ").Append(E(CheckReport.Notice)).Append("</div>");
            h.Append("<footer>").Append(E(ProductInfo.Title)).Append(" ").Append(E(ProductInfo.Version))
                .Append(" · ").Append(E(ProductInfo.Publisher)).Append("</footer>");
            h.Append("</main></body></html>");
            return h.ToString();
        }

        internal static string BuildMailHtml(string subject,string sender,string recipients,string received,string body,bool isHtmlBody) {
            var h=new StringBuilder(4096);
            h.Append("<!doctype html><html lang=\"de\"><head><meta charset=\"utf-8\">");
            h.Append("<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\">");
            h.Append("<title>E-Mail · ").Append(E(String.IsNullOrWhiteSpace(subject) ? "(Ohne Betreff)" : subject)).Append("</title><style>");
            h.Append(
                "@page{size:A4 portrait;margin:12mm}"+
                ":root{color-scheme:light;--surface:#fff;--paper:#f1ece1;--ink:#191b1f;--muted:#585247;--line:#c8bfab;--tint:#f9f6ee;--accent:#f1e2bd;--brass:#b8862b}"+
                "*{box-sizing:border-box;-webkit-print-color-adjust:exact;print-color-adjust:exact}"+
                "body{font:10pt/1.45 'Segoe UI',Arial,sans-serif;color:var(--ink);background:#fff;margin:0}"+
                "main{max-width:190mm;margin:0 auto;padding:6px}"+
                "header.mail-head{background:var(--surface);border:1px solid var(--line);border-top:4px solid var(--brass);padding:10px 14px;margin:0 0 12px;break-inside:avoid}"+
                ".brand{font-weight:700;letter-spacing:.08em;font-size:8pt;color:var(--muted);margin:0 0 4px;text-transform:uppercase}"+
                "h1{font-size:14pt;line-height:1.25;margin:0 0 8px;color:var(--ink);overflow-wrap:anywhere}"+
                "table.mail-meta{width:100%;border-collapse:collapse;font-size:9pt}"+
                "table.mail-meta th{width:18%;text-align:left;padding:3px 8px 3px 0;color:var(--muted);font-weight:600;vertical-align:top}"+
                "table.mail-meta td{padding:3px 0;overflow-wrap:anywhere;vertical-align:top}"+
                ".mail-body{border:1px solid var(--line);padding:12px 14px;background:#fff;overflow-wrap:anywhere}"+
                ".mail-text{white-space:pre-wrap;font-family:'Segoe UI',Arial,sans-serif;font-size:9.5pt;margin:0}"+
                ".mail-body table{border-collapse:collapse;max-width:100%}.mail-body th,.mail-body td{border:1px solid #d5cebe;padding:4px 6px;vertical-align:top}"+
                ".mail-body blockquote{border-left:3px solid var(--line);margin:6px 0;padding:2px 10px;color:var(--muted)}"+
                ".mail-body pre,.mail-body code{font-family:Consolas,'Courier New',monospace;font-size:8.5pt;white-space:pre-wrap}"+
                ".mail-body a{color:#1b4f72;text-decoration:underline}"+
                ".img-placeholder{color:var(--muted);font-style:italic;font-size:8.5pt}"+
                "footer{font-size:8pt;color:var(--muted);margin-top:10px;text-align:right;border-top:1px solid var(--line);padding-top:4px}"
            );
            h.Append("</style></head><body><main>");
            h.Append("<header class=\"mail-head\"><p class=\"brand\">").Append(E(ProductInfo.Publisher)).Append(" · ").Append(E(ProductInfo.Title)).Append(" · E-Mail-Ansicht</p>");
            h.Append("<h1>").Append(E(String.IsNullOrWhiteSpace(subject) ? "(Ohne Betreff)" : subject)).Append("</h1>");
            h.Append("<table class=\"mail-meta\"><tbody>");
            AppendMailMetaRow(h,"Von",sender);
            AppendMailMetaRow(h,"An",recipients);
            AppendMailMetaRow(h,"Empfangen",received);
            h.Append("</tbody></table></header>");

            h.Append("<section class=\"mail-body\">");
            string safeBody=body??"";
            if(isHtmlBody) {
                string sanitized=SanitizeMailHtml(safeBody,MaxMailHtmlBytes);
                if(String.IsNullOrWhiteSpace(sanitized))
                    h.Append("<p class=\"mail-text\">(Kein darstellbarer Nachrichtentext)</p>");
                else
                    h.Append(sanitized);
            } else {
                if(Encoding.UTF8.GetByteCount(safeBody)>MaxMailHtmlBytes)
                    safeBody=TruncateUtf8(safeBody,MaxMailHtmlBytes)+"\r\n[… Nachrichtentext gekürzt]";
                h.Append("<div class=\"mail-text\">").Append(E(safeBody)).Append("</div>");
            }
            h.Append("</section>");
            h.Append("<footer>Externe Ressourcen und Skripte wurden deaktiviert · ").Append(E(ProductInfo.Title)).Append(" ").Append(E(ProductInfo.Version)).Append("</footer>");
            h.Append("</main></body></html>");
            return h.ToString();
        }

        private static void AppendMailMetaRow(StringBuilder h,string label,string value) {
            if(String.IsNullOrWhiteSpace(value)) return;
            h.Append("<tr><th>").Append(E(label)).Append("</th><td>").Append(E(value)).Append("</td></tr>");
        }

        internal static string SanitizeMailHtml(string rawHtml,int maxBytes=MaxMailHtmlBytes) {
            if(String.IsNullOrEmpty(rawHtml)) return "";
            var output=new StringBuilder(Math.Min(rawHtml.Length,65536));
            var openTags=new Stack<string>();
            var dropStack=new Stack<string>();
            int length=rawHtml.Length;
            int i=0;
            int approxUtf8=0;
            bool truncated=false;

            while(i<length) {
                if(approxUtf8>=maxBytes) {truncated=true;break;}
                int lt=rawHtml.IndexOf('<',i);
                if(lt<0) {
                    if(dropStack.Count==0) approxUtf8+=AppendEncodedText(output,rawHtml.Substring(i),maxBytes-approxUtf8);
                    break;
                }
                if(lt>i && dropStack.Count==0) {
                    approxUtf8+=AppendEncodedText(output,rawHtml.Substring(i,lt-i),maxBytes-approxUtf8);
                }

                // HTML comments
                if(lt+3<length && rawHtml[lt+1]=='!' && rawHtml[lt+2]=='-' && rawHtml[lt+3]=='-') {
                    int endComment=rawHtml.IndexOf("-->",lt+4,StringComparison.Ordinal);
                    i=endComment<0 ? length : endComment+3;
                    continue;
                }
                // CDATA section
                if(lt+8<length && String.Compare(rawHtml,lt, "<![CDATA[",0,9,StringComparison.OrdinalIgnoreCase)==0) {
                    int endCdata=rawHtml.IndexOf("]]>",lt+9,StringComparison.Ordinal);
                    i=endCdata<0 ? length : endCdata+3;
                    continue;
                }
                // Doctype / declarations / processing instructions
                if(lt+1<length && (rawHtml[lt+1]=='!' || rawHtml[lt+1]=='?')) {
                    int gtDecl=rawHtml.IndexOf('>',lt+2);
                    i=gtDecl<0 ? length : gtDecl+1;
                    continue;
                }

                // Parse tag end respecting quoted attributes
                int gt=FindTagEnd(rawHtml,lt+1);
                if(gt<0) {
                    if(dropStack.Count==0) approxUtf8+=AppendEncodedText(output,rawHtml.Substring(lt),maxBytes-approxUtf8);
                    break;
                }

                string tagBody=rawHtml.Substring(lt+1,gt-lt-1);
                i=gt+1;

                int pos=0;
                while(pos<tagBody.Length && Char.IsWhiteSpace(tagBody[pos])) pos++;
                bool isClosing=false;
                if(pos<tagBody.Length && tagBody[pos]=='/') {
                    isClosing=true;
                    pos++;
                    while(pos<tagBody.Length && Char.IsWhiteSpace(tagBody[pos])) pos++;
                }

                int nameStart=pos;
                while(pos<tagBody.Length && IsTagNameChar(tagBody[pos])) pos++;
                if(pos==nameStart) continue;
                string tagName=tagBody.Substring(nameStart,pos-nameStart).ToLowerInvariant();
                string attrPart=pos<tagBody.Length ? tagBody.Substring(pos) : "";
                bool selfClosing=!isClosing && IsSelfClosing(attrPart);

                if(DroppedSubtreeTags.Contains(tagName)) {
                    if(isClosing) {
                        if(dropStack.Count>0 && String.Equals(dropStack.Peek(),tagName,StringComparison.Ordinal))
                            dropStack.Pop();
                        else if(dropStack.Contains(tagName)) {
                            while(dropStack.Count>0) {
                                string popped=dropStack.Pop();
                                if(String.Equals(popped,tagName,StringComparison.Ordinal)) break;
                            }
                        }
                    } else if(!selfClosing) {
                        dropStack.Push(tagName);
                    }
                    continue;
                }

                if(dropStack.Count>0) continue;

                // Replace <img> with safe text placeholder without keeping any external URL/src.
                if(tagName=="img" && !isClosing) {
                    string alt=ReadAttributeValue(attrPart,"alt");
                    if(!String.IsNullOrWhiteSpace(alt)) {
                        string snippet="<span class=\"img-placeholder\">[Bild: "+
                            E(alt.Trim().Length>120 ? alt.Trim().Substring(0,120)+"…" : alt.Trim())+
                            "]</span>";
                        int snippetBytes=Encoding.UTF8.GetByteCount(snippet);
                        if(approxUtf8+snippetBytes<=maxBytes) {
                            output.Append(snippet);
                            approxUtf8+=snippetBytes;
                        }
                    }
                    continue;
                }

                if(!AllowedMailTags.Contains(tagName)) continue;

                if(isClosing) {
                    if(VoidMailTags.Contains(tagName)) continue;
                    if(openTags.Contains(tagName)) {
                        while(openTags.Count>0) {
                            string open=openTags.Pop();
                            string closeTag="</"+open+">";
                            output.Append(closeTag);
                            approxUtf8+=closeTag.Length;
                            if(String.Equals(open,tagName,StringComparison.Ordinal)) break;
                        }
                    }
                    continue;
                }

                if(VoidMailTags.Contains(tagName)) {
                    string voidTag="<"+tagName+"/>";
                    output.Append(voidTag);
                    approxUtf8+=voidTag.Length;
                    continue;
                }

                if(openTags.Count>=MaxSanitizedTagDepth) continue;

                var openTag=new StringBuilder();
                openTag.Append('<').Append(tagName);
                AppendSafeAttributes(openTag,tagName,attrPart);
                openTag.Append('>');
                string openText=openTag.ToString();
                output.Append(openText);
                approxUtf8+=Encoding.UTF8.GetByteCount(openText);
                openTags.Push(tagName);
            }

            while(openTags.Count>0) {
                output.Append("</").Append(openTags.Pop()).Append('>');
            }
            if(truncated) {
                output.Append("<p class=\"mail-text\">[… E-Mail-Inhalt aus Größengründen gekürzt]</p>");
            }
            return output.ToString();
        }

        private static bool IsTagNameChar(char c) {
            return (c>='a' && c<='z') || (c>='A' && c<='Z') || (c>='0' && c<='9') || c=='-' || c==':' || c=='_';
        }

        private static bool IsSelfClosing(string attrPart) {
            int p=attrPart.Length-1;
            while(p>=0 && Char.IsWhiteSpace(attrPart[p])) p--;
            return p>=0 && attrPart[p]=='/';
        }

        private static int FindTagEnd(string s,int start) {
            char quote='\0';
            for(int i=start;i<s.Length;i++) {
                char c=s[i];
                if(quote!='\0') {
                    if(c==quote) quote='\0';
                } else {
                    if(c=='"' || c=='\'') quote=c;
                    else if(c=='>') return i;
                }
            }
            return -1;
        }

        private static int AppendEncodedText(StringBuilder output,string rawText,int remainingBytes) {
            if(remainingBytes<=0 || String.IsNullOrEmpty(rawText)) return 0;
            string decoded=WebUtility.HtmlDecode(rawText);
            string encoded=WebUtility.HtmlEncode(decoded);
            int byteCount=Encoding.UTF8.GetByteCount(encoded);
            if(byteCount<=remainingBytes) {
                output.Append(encoded);
                return byteCount;
            }
            string cut=TruncateUtf8(encoded,remainingBytes);
            // Do not slice through an HTML entity (e.g. &amp; or &lt;)
            int amp=cut.LastIndexOf('&');
            if(amp>=0 && cut.IndexOf(';',amp)<0) cut=cut.Substring(0,amp);
            output.Append(cut);
            return Encoding.UTF8.GetByteCount(cut);
        }

        private static void AppendSafeAttributes(StringBuilder output,string tagName,string attrPart) {
            if(String.IsNullOrWhiteSpace(attrPart)) return;
            if(tagName=="a") {
                string href=ReadAttributeValue(attrPart,"href");
                string safeHref=SanitizeMailHref(href);
                if(safeHref!=null)
                    output.Append(" href=\"").Append(E(safeHref)).Append('"');
            }
            if(tagName=="td" || tagName=="th") {
                string colspan=SanitizePositiveInt(ReadAttributeValue(attrPart,"colspan"),100);
                if(colspan!=null) output.Append(" colspan=\"").Append(colspan).Append('"');
                string rowspan=SanitizePositiveInt(ReadAttributeValue(attrPart,"rowspan"),100);
                if(rowspan!=null) output.Append(" rowspan=\"").Append(rowspan).Append('"');
            }
            if(tagName=="ol") {
                string start=SanitizePositiveInt(ReadAttributeValue(attrPart,"start"),10000);
                if(start!=null) output.Append(" start=\"").Append(start).Append('"');
            }
            string align=ReadAttributeValue(attrPart,"align");
            if(!String.IsNullOrWhiteSpace(align)) {
                string trimmed=align.Trim().ToLowerInvariant();
                if(AllowedAlignValues.Contains(trimmed))
                    output.Append(" align=\"").Append(trimmed).Append('"');
            }
        }

        private static string SanitizeMailHref(string rawHref) {
            if(String.IsNullOrWhiteSpace(rawHref)) return null;
            string decoded=WebUtility.HtmlDecode(rawHref);
            var clean=new StringBuilder(decoded.Length);
            foreach(char c in decoded) {
                if(Char.IsControl(c) || Char.GetUnicodeCategory(c)==UnicodeCategory.Format) continue;
                clean.Append(c);
            }
            string value=clean.ToString().Trim();
            if(value.Length==0) return null;
            // Allow only internal anchors (#...) and safe mailto: links; block javascript:, vbscript:, data:, file:, http:, https:, //.
            if(value.StartsWith("mailto:",StringComparison.OrdinalIgnoreCase)) return value;
            if(value.StartsWith("#",StringComparison.Ordinal) && value.Length<=128) return value;
            return null;
        }

        private static string SanitizePositiveInt(string raw,int max) {
            if(String.IsNullOrWhiteSpace(raw)) return null;
            int value;
            if(Int32.TryParse(raw.Trim(),NumberStyles.None,CultureInfo.InvariantCulture,out value) && value>=1 && value<=max)
                return value.ToString(CultureInfo.InvariantCulture);
            return null;
        }

        private static string ReadAttributeValue(string attrPart,string targetName) {
            if(String.IsNullOrEmpty(attrPart)) return null;
            int i=0, len=attrPart.Length;
            while(i<len) {
                while(i<len && (Char.IsWhiteSpace(attrPart[i]) || attrPart[i]=='/')) i++;
                int nameStart=i;
                while(i<len && !Char.IsWhiteSpace(attrPart[i]) && attrPart[i]!='=' && attrPart[i]!='/') i++;
                if(i==nameStart) {i++;continue;}
                string name=attrPart.Substring(nameStart,i-nameStart);
                while(i<len && Char.IsWhiteSpace(attrPart[i])) i++;
                string val="";
                if(i<len && attrPart[i]=='=') {
                    i++;
                    while(i<len && Char.IsWhiteSpace(attrPart[i])) i++;
                    if(i<len && (attrPart[i]=='"' || attrPart[i]=='\'')) {
                        char quote=attrPart[i++];
                        int valStart=i;
                        while(i<len && attrPart[i]!=quote) i++;
                        val=attrPart.Substring(valStart,i-valStart);
                        if(i<len) i++;
                    } else {
                        int valStart=i;
                        while(i<len && !Char.IsWhiteSpace(attrPart[i])) i++;
                        val=attrPart.Substring(valStart,i-valStart);
                    }
                }
                if(String.Equals(name,targetName,StringComparison.OrdinalIgnoreCase))
                    return val;
            }
            return null;
        }

        internal static bool TryRenderHtmlToPdf(string html,string targetPath,out string error) {
            error=null;
            if(String.IsNullOrWhiteSpace(html)) {
                error="Kein HTML-Inhalt für den PDF-Export vorhanden.";
                return false;
            }
            if(String.IsNullOrWhiteSpace(targetPath)) {
                error="Zielpfad für den PDF-Export fehlt.";
                return false;
            }
            Exception captured=null;
            var done=new ManualResetEventSlim(false);
            int refs=2;
            var thread=new Thread((ThreadStart)delegate {
                ApplicationContext context=null;
                try {
                    var sync=new WindowsFormsSynchronizationContext();
                    SynchronizationContext.SetSynchronizationContext(sync);
                    context=new ApplicationContext();
                    Task work=RenderHtmlToPdfAsync(html,targetPath,DefaultTimeoutMs);
                    work.ContinueWith(delegate(Task t) {
                        if(t.IsFaulted && t.Exception!=null)
                            captured=t.Exception.InnerExceptions.Count==1 ? t.Exception.InnerExceptions[0] : t.Exception;
                        else if(t.IsCanceled)
                            captured=new TimeoutException("Der WebView2-PDF-Export wurde abgebrochen.");
                        try { context.ExitThread(); } catch(InvalidOperationException) {}
                    },TaskScheduler.FromCurrentSynchronizationContext());
                    Application.Run(context);
                } catch(Exception ex) {
                    captured=ex;
                } finally {
                    if(context!=null) context.Dispose();
                    try { done.Set(); } catch(ObjectDisposedException) {}
                    if(Interlocked.Decrement(ref refs)==0) done.Dispose();
                }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground=true;
            bool signaled;
            try {
                thread.Start();
                signaled=done.Wait(DefaultTimeoutMs+5000);
            } catch(Exception startError) {
                done.Dispose();
                Diagnostics.Write("html pdf export thread start failed",startError);
                error="WebView2-PDF-Export konnte nicht gestartet werden ("+startError.Message+"). Fallback auf 'Microsoft Print to PDF' oder Textexport möglich.";
                return false;
            }
            if(Interlocked.Decrement(ref refs)==0) done.Dispose();
            if(!signaled) {
                error="Der WebView2-PDF-Export hat das Zeitlimit überschritten. Als Alternative kann 'Microsoft Print to PDF' oder der Textexport verwendet werden.";
                Diagnostics.Write("html pdf export outer timeout");
                return false;
            }
            if(captured!=null) {
                Diagnostics.Write("html pdf export failed",captured);
                error="WebView2-PDF-Export nicht verfügbar ("+captured.Message+"). Fallback auf 'Microsoft Print to PDF' oder Textexport möglich.";
                return false;
            }
            return true;
        }

        internal static async Task RenderHtmlToPdfAsync(string html,string targetPath,int timeoutMs=DefaultTimeoutMs) {
            if(String.IsNullOrWhiteSpace(html))
                throw new ArgumentException("HTML-Inhalt für den PDF-Export fehlt.",nameof(html));
            if(String.IsNullOrWhiteSpace(targetPath))
                throw new ArgumentException("Zielpfad für PDF fehlt.",nameof(targetPath));
            if(timeoutMs<=0) timeoutMs=DefaultTimeoutMs;
            if(timeoutMs>MaxTimeoutMs) timeoutMs=MaxTimeoutMs;

            string fullTarget=Path.GetFullPath(targetPath);
            if(File.Exists(fullTarget) || Directory.Exists(fullTarget))
                throw new IOException("Die gewählte Zieldatei existiert bereits.");
            string targetFolder=Path.GetDirectoryName(fullTarget);
            if(String.IsNullOrEmpty(targetFolder) || !Directory.Exists(targetFolder))
                throw new DirectoryNotFoundException("Der Zielordner für die PDF-Datei existiert nicht.");
            EnsureDirectoryChainSafe(targetFolder);

            byte[] htmlBytes=Encoding.UTF8.GetBytes(html);
            string dataUri="data:text/html;charset=utf-8;base64,"+Convert.ToBase64String(htmlBytes);
            if(dataUri.Length>MaxDataUriChars)
                throw new InvalidDataException("Der HTML-Inhalt ist für die WebView2-PDF-Ausgabe zu groß.");

            string stage=Path.Combine(targetFolder,".bs-pdf-"+Guid.NewGuid().ToString("N").Substring(0,12));
            string stagedPdf=Path.Combine(stage,"output.pdf");
            string userDataFolder=Path.Combine(Path.GetTempPath(),"beeschmiede-wv2-pdf-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(stage);
            if((File.GetAttributes(stage)&FileAttributes.ReparsePoint)!=0)
                throw new IOException("Der Zwischenordner ist umgeleitet.");

            var watch=Stopwatch.StartNew();
            Form host=null;
            WebView2 web=null;
            try {
                host=new Form {
                    ShowInTaskbar=false,
                    FormBorderStyle=FormBorderStyle.None,
                    StartPosition=FormStartPosition.Manual,
                    Location=new Point(-32000,-32000),
                    Size=new Size(1024,768),
                    Opacity=0
                };
                web=new WebView2 {
                    Dock=DockStyle.Fill,
                    CreationProperties=new CoreWebView2CreationProperties {
                        UserDataFolder=userDataFolder,
                        IsInPrivateModeEnabled=true
                    }
                };
                host.Controls.Add(web);
                host.Show();

                await AwaitWithTimeout(web.EnsureCoreWebView2Async(),RemainingMs(watch,timeoutMs),"WebView2-Initialisierung");

                CoreWebView2 core=web.CoreWebView2;
                core.Settings.IsScriptEnabled=false;
                core.Settings.AreHostObjectsAllowed=false;
                core.Settings.IsWebMessageEnabled=false;
                core.Settings.IsGeneralAutofillEnabled=false;
                core.Settings.IsPasswordAutosaveEnabled=false;
                core.Settings.AreDefaultContextMenusEnabled=false;
                core.Settings.AreDevToolsEnabled=false;

                core.AddWebResourceRequestedFilter("*",CoreWebView2WebResourceContext.All);
                core.WebResourceRequested+=(s,e)=>{
                    string uri=e.Request!=null ? e.Request.Uri : null;
                    if(String.Equals(uri,dataUri,StringComparison.Ordinal) || String.Equals(uri,"about:blank",StringComparison.Ordinal))
                        return;
                    e.Response=core.Environment.CreateWebResourceResponse(Stream.Null,403,"Blocked","Content-Type: text/plain");
                };
                core.NewWindowRequested+=(s,e)=>{e.Handled=true;};
                core.DownloadStarting+=(s,e)=>{e.Cancel=true;};
                core.PermissionRequested+=(s,e)=>{e.State=CoreWebView2PermissionState.Deny;};

                var navTcs=new TaskCompletionSource<bool>();
                ulong expectedNavId=0;
                bool hasNavId=false;
                core.NavigationStarting+=(s,e)=>{
                    if(e.Uri!="about:blank" && !String.Equals(e.Uri,dataUri,StringComparison.Ordinal)) {
                        e.Cancel=true;
                        return;
                    }
                    if(String.Equals(e.Uri,dataUri,StringComparison.Ordinal)) {
                        expectedNavId=e.NavigationId;
                        hasNavId=true;
                    }
                };
                core.NavigationCompleted+=(s,e)=>{
                    if(!hasNavId || e.NavigationId!=expectedNavId) return;
                    if(e.IsSuccess) navTcs.TrySetResult(true);
                    else navTcs.TrySetException(new InvalidOperationException("HTML konnte nicht gerendert werden ("+e.WebErrorStatus+")."));
                };

                core.Navigate(dataUri);
                await AwaitWithTimeout(navTcs.Task,RemainingMs(watch,timeoutMs),"HTML-Rendering");

                CoreWebView2PrintSettings printSettings=core.Environment.CreatePrintSettings();
                printSettings.Orientation=CoreWebView2PrintOrientation.Portrait;
                printSettings.PageWidth=8.27;
                printSettings.PageHeight=11.69;
                printSettings.MarginTop=0.4;
                printSettings.MarginBottom=0.4;
                printSettings.MarginLeft=0.4;
                printSettings.MarginRight=0.4;
                printSettings.ShouldPrintBackgrounds=true;
                printSettings.ShouldPrintHeaderAndFooter=false;

                bool printed=await AwaitWithTimeout(core.PrintToPdfAsync(stagedPdf,printSettings),RemainingMs(watch,timeoutMs),"PDF-Druck");
                if(!printed)
                    throw new IOException("WebView2 hat die PDF-Erzeugung abgelehnt.");

                VerifyPdfFile(stagedPdf);
                if(File.Exists(fullTarget) || Directory.Exists(fullTarget))
                    throw new IOException("Die gewählte Zieldatei existiert bereits.");
                File.Move(stagedPdf,fullTarget);
            } finally {
                if(web!=null) {
                    try { web.Dispose(); } catch {}
                }
                if(host!=null) {
                    try { host.Close(); host.Dispose(); } catch {}
                }
                try { if(File.Exists(stagedPdf)) File.Delete(stagedPdf); } catch(IOException) {} catch(UnauthorizedAccessException) {}
                try { if(Directory.Exists(stage)) Directory.Delete(stage); } catch(IOException) {} catch(UnauthorizedAccessException) {}
                try { if(Directory.Exists(userDataFolder)) Directory.Delete(userDataFolder,true); } catch(IOException) {} catch(UnauthorizedAccessException) {}
            }
        }

        private static int RemainingMs(Stopwatch watch,int totalTimeoutMs) {
            int remaining=totalTimeoutMs-(int)watch.ElapsedMilliseconds;
            if(remaining<=0) throw new TimeoutException("Zeitlimit für den WebView2-PDF-Export überschritten.");
            return remaining;
        }

        private static async Task AwaitWithTimeout(Task task,int timeoutMs,string stage) {
            using(var cts=new CancellationTokenSource()) {
                Task delay=Task.Delay(timeoutMs,cts.Token);
                Task completed=await Task.WhenAny(task,delay);
                if(completed!=task) {
                    // Observe late faults so no UnobservedTaskException escapes.
                    var _=task.ContinueWith(t=>{var ignored=t.Exception;},TaskContinuationOptions.OnlyOnFaulted);
                    throw new TimeoutException("Zeitlimit überschritten bei: "+stage+".");
                }
                cts.Cancel();
                await task;
            }
        }

        private static async Task<T> AwaitWithTimeout<T>(Task<T> task,int timeoutMs,string stage) {
            using(var cts=new CancellationTokenSource()) {
                Task delay=Task.Delay(timeoutMs,cts.Token);
                Task completed=await Task.WhenAny(task,delay);
                if(completed!=task) {
                    var _=task.ContinueWith(t=>{var ignored=t.Exception;},TaskContinuationOptions.OnlyOnFaulted);
                    throw new TimeoutException("Zeitlimit überschritten bei: "+stage+".");
                }
                cts.Cancel();
                return await task;
            }
        }

        private static void EnsureDirectoryChainSafe(string folder) {
            string full=Path.GetFullPath(folder);
            for(DirectoryInfo current=new DirectoryInfo(full);current!=null;current=current.Parent) {
                FileAttributes attrs=File.GetAttributes(current.FullName);
                if((attrs&FileAttributes.ReparsePoint)!=0 || (attrs&FileAttributes.Directory)==0)
                    throw new IOException("Der gewählte Zielordner ist umgeleitet oder nicht verfügbar.");
            }
        }

        private static void VerifyPdfFile(string path) {
            var info=new FileInfo(path);
            if(!info.Exists || info.Length<5)
                throw new IOException("Die PDF-Datei wurde nicht vollständig geschrieben.");
            byte[] header=new byte[5];
            using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                int read=stream.Read(header,0,5);
                if(read<5 || header[0]!='%' || header[1]!='P' || header[2]!='D' || header[3]!='F' || header[4]!='-')
                    throw new InvalidDataException("Die erzeugte Datei ist kein gültiges PDF-Dokument.");
            }
        }

        private static string TruncateUtf8(string text,int maxBytes) {
            if(String.IsNullOrEmpty(text)) return "";
            if(Encoding.UTF8.GetByteCount(text)<=maxBytes) return text;
            int len=Math.Min(text.Length,maxBytes);
            while(len>0 && Encoding.UTF8.GetByteCount(text.Substring(0,len))>maxBytes) len--;
            if(len>0 && Char.IsHighSurrogate(text[len-1])) len--;
            return text.Substring(0,len);
        }

        private static string E(string value) {
            return WebUtility.HtmlEncode(value??"");
        }
    }
}
