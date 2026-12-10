using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace EInvoiceViewer.OutlookClassic {
    internal sealed class ValidationFinding {
        internal readonly string Rule, Level, Message, Location, Scope;
        internal ValidationFinding(string rule,string level,string message,string location=null,string scope=null) {
            Rule=Bound(rule,120);Level=Bound(level,40);Message=Bound(message,1500);
            Location=Bound(location,512);Scope=Bound(scope,80);
        }
        private static string Bound(string value,int limit) {
            return value==null ? "" : value.Length>limit ? value.Substring(0,limit)+"…" : value;
        }
        internal string GermanLevel {
            get {
                switch(Level.ToLowerInvariant()) {
                    case "error": case "fatal": return "Fehler";
                    case "warning": case "warn": return "Warnung";
                    case "info": case "information": case "hint": return "Hinweis";
                    default: return "Nicht ausgewiesen";
                }
            }
        }
        // Display-only explanations. Never make a ruling or run a second validator.
        internal string Explanation {
            get {
                switch(Rule) {
                    case "BR-DE-15": return "Die Käuferreferenz (BT-10) fehlt. Bitte die vom Empfänger angegebene Referenz eintragen.";
                    case "BR-DE-19": return "Die angegebene IBAN besteht die formale Prüfung nicht. Bitte IBAN prüfen; das sagt nichts über den Kontoinhaber aus.";
                    case "BR-CL-04": return "Der Währungscode der Rechnung steht nicht in der vorgesehenen Codeliste. Bitte den dreistelligen Währungscode prüfen.";
                    case "BR-DEC-18": return "Der offene Zahlbetrag hat mehr als zwei Nachkommastellen.";
                    case "BR-CO-16": return "Der Zahlbetrag passt nicht zu Bruttosumme, Vorauszahlungen und Rundungsbetrag.";
                    case "BR-CO-17": return "Der Umsatzsteuerbetrag dieser Kategorie passt nicht zu Bemessungsgrundlage und Steuersatz.";
                    default: return "";
                }
            }
        }
    }

    internal enum ValidationAreaStatus { Passed, Failed, Warnings, NotChecked, NotApplicable }

    internal sealed class ValidationAreaSummary {
        internal readonly string Name;
        internal ValidationAreaStatus Status;
        internal int Errors,Warnings,Hints;
        internal ValidationAreaSummary(string name,ValidationAreaStatus status) {Name=name;Status=status;}
        internal string StatusText {
            get {
                switch(Status) {
                    case ValidationAreaStatus.Passed: return "Bestanden";
                    case ValidationAreaStatus.Failed: return "Fehlgeschlagen";
                    case ValidationAreaStatus.Warnings: return "Warnungen";
                    case ValidationAreaStatus.NotApplicable: return "Nicht zutreffend";
                    default: return "Nicht geprüft / technisch unvollständig";
                }
            }
        }
    }

    internal static class ValidationOverview {
        internal const string AreaXsd="XML / XSD-Schema";
        internal const string AreaEn16931="EN 16931 (Geschäftsregeln)";
        internal const string AreaXRechnung="XRechnung-Zusatzregeln";
        internal const string AreaHybridProfile="ZUGFeRD-/Factur-X-Profilregeln";
        internal const string AreaPdfA="PDF/A-Konformität";
        internal const string AreaHybridContainer="Hybridcontainer / Einbettung / Metadaten";

        internal static string AreaForFinding(ValidationFinding finding,bool isHybrid,bool isRestrictedHybrid) {
            if(finding==null) return isHybrid ? AreaHybridProfile : AreaXRechnung;
            string code=finding.Rule??"";
            if(code.StartsWith("cvc-",StringComparison.Ordinal) || code.StartsWith("XSD",StringComparison.OrdinalIgnoreCase))
                return AreaXsd;
            if(isHybrid) {
                if(String.Equals(finding.Scope,"PDF/A-/Hybridcontainer",StringComparison.Ordinal))
                    return code.IndexOf("XMP",StringComparison.OrdinalIgnoreCase)>=0 ? AreaHybridContainer : AreaPdfA;
                if(!isRestrictedHybrid && (code.StartsWith("BR-",StringComparison.Ordinal) || code.StartsWith("PEPPOL-",StringComparison.Ordinal)))
                    return AreaEn16931;
                return AreaHybridProfile;
            }
            if(code.StartsWith("BR-DE",StringComparison.Ordinal)) return AreaXRechnung;
            if(code.StartsWith("BR-",StringComparison.Ordinal)) return AreaEn16931;
            return AreaXRechnung;
        }

        internal static List<ValidationAreaSummary> Create(CheckReport report,bool isHybrid) {
            bool isRestricted=isHybrid && HybridXmlResult.IsRestrictedReport(report);
            var list=new List<ValidationAreaSummary> {
                new ValidationAreaSummary(AreaXsd,ValidationAreaStatus.NotChecked),
                new ValidationAreaSummary(AreaEn16931,isRestricted ? ValidationAreaStatus.NotApplicable : ValidationAreaStatus.NotChecked),
                new ValidationAreaSummary(isHybrid ? AreaHybridProfile : AreaXRechnung,ValidationAreaStatus.NotChecked),
                new ValidationAreaSummary(AreaPdfA,isHybrid ? ValidationAreaStatus.NotChecked : ValidationAreaStatus.NotApplicable),
                new ValidationAreaSummary(AreaHybridContainer,isHybrid ? ValidationAreaStatus.NotChecked : ValidationAreaStatus.NotApplicable)
            };
            var byName=new Dictionary<string,ValidationAreaSummary>(StringComparer.Ordinal);
            foreach(var item in list) byName[item.Name]=item;

            if(report!=null) {
                foreach(var finding in report.Findings) {
                    string areaName=AreaForFinding(finding,isHybrid,isRestricted);
                    ValidationAreaSummary area;
                    if(!byName.TryGetValue(areaName,out area)) continue;
                    switch(finding.GermanLevel) {
                        case "Fehler": area.Errors++;break;
                        case "Warnung": area.Warnings++;break;
                        default: area.Hints++;break;
                    }
                }
                bool xmlNotRun=report.Status==CheckStatus.NotChecked || report.Status==CheckStatus.Technical ||
                    (isHybrid && report.ContainerStatus.HasValue && report.ContainerStatus.Value!=CheckStatus.Valid);
                foreach(var area in list) {
                    if(area.Status==ValidationAreaStatus.NotApplicable) continue;
                    bool isContainerArea=area.Name==AreaPdfA || area.Name==AreaHybridContainer;
                    if(isContainerArea) {
                        if(report.Status==CheckStatus.NotChecked) {area.Status=ValidationAreaStatus.NotChecked;continue;}
                        if(report.ContainerStatus.HasValue) {
                            var cs=report.ContainerStatus.Value;
                            if(cs==CheckStatus.Valid) area.Status=area.Errors>0 ? ValidationAreaStatus.Failed : (area.Warnings>0 ? ValidationAreaStatus.Warnings : ValidationAreaStatus.Passed);
                            else if(cs==CheckStatus.Invalid) area.Status=ValidationAreaStatus.Failed;
                            else area.Status=ValidationAreaStatus.NotChecked;
                            continue;
                        }
                        if(report.Status==CheckStatus.Technical) {area.Status=ValidationAreaStatus.NotChecked;continue;}
                        if(report.Status==CheckStatus.Invalid && area.Errors==0) {area.Status=report.ErrorCount==0 ? ValidationAreaStatus.Failed : ValidationAreaStatus.NotChecked;continue;}
                    } else if(xmlNotRun) {
                        area.Status=ValidationAreaStatus.NotChecked;
                        continue;
                    }
                    if(area.Errors>0) area.Status=ValidationAreaStatus.Failed;
                    else if(area.Warnings>0) area.Status=ValidationAreaStatus.Warnings;
                    else if(report.Status==CheckStatus.Invalid && report.ErrorCount==0) area.Status=ValidationAreaStatus.Failed;
                    else area.Status=ValidationAreaStatus.Passed;
                }
            }
            return list;
        }
    }

    internal sealed class ValidationGroup {
        internal readonly string Name;
        internal int Errors,Warnings,Other;
        private ValidationGroup(string name) {Name=name;}
        private static string Label(ValidationFinding finding) {
            string code=finding.Rule;
            if(code.StartsWith("cvc-",StringComparison.Ordinal) || code.StartsWith("XSD",StringComparison.OrdinalIgnoreCase))
                return "XML-Schema";
            if(code.StartsWith("BR-",StringComparison.Ordinal)) {
                int end=code.LastIndexOf('-');
                string prefix=end>3 ? code.Substring(0,end) : "BR";
                switch(prefix) {
                    case "BR": return "Geschäftsregeln (BR)";
                    case "BR-CO": return "Summen und Berechnungen (BR-CO)";
                    case "BR-DE": return "Deutsche Zusatzregeln (BR-DE)";
                    case "BR-CL": return "Codelisten (BR-CL)";
                    case "BR-DEC": return "Nachkommastellen (BR-DEC)";
                    case "BR-S": return "Umsatzsteuer zum Normalsatz (BR-S)";
                }
            }
            return String.IsNullOrEmpty(finding.Scope) ? "Weitere Befunde" : finding.Scope;
        }
        internal static List<ValidationGroup> Create(IEnumerable<ValidationFinding> findings) {
            var groups=new SortedDictionary<string,ValidationGroup>(StringComparer.Ordinal);
            foreach(var finding in findings) {
                string name=Label(finding);
                ValidationGroup group;
                if(!groups.TryGetValue(name,out group)) groups[name]=group=new ValidationGroup(name);
                switch(finding.GermanLevel) {
                    case "Fehler": group.Errors++;break;
                    case "Warnung": group.Warnings++;break;
                    default: group.Other++;break;
                }
            }
            return new List<ValidationGroup>(groups.Values);
        }
    }

    internal static class ValidationCsv {
        private static string Cell(string input) {
            // Escaping quotes alone does not stop interpretation as a spreadsheet formula.
            // Collapse newlines/control characters first, then protect the leading token.
            var value=new StringBuilder();
            foreach(char c in input??"") {
                var category=Char.GetUnicodeCategory(c);
                value.Append(Char.IsControl(c) || category==UnicodeCategory.Format ||
                    category==UnicodeCategory.LineSeparator || category==UnicodeCategory.ParagraphSeparator ? ' ' : c);
            }
            string text=value.ToString();
            string start=text.TrimStart();
            if(start.Length!=0 && "=+-@".IndexOf(start[0])>=0) text="'"+text;
            return "\"" + text.Replace("\"","\"\"") + "\"";
        }
        private static void Row(StringBuilder output,params string[] columns) {
            for(int i=0;i<columns.Length;i++) {
                if(i!=0) output.Append(';');
                output.Append(Cell(columns[i]));
            }
            output.Append("\r\n");
        }
        internal static string Write(CheckReport report,IEnumerable<KeyValuePair<string,string>> fields) {
            var output=new StringBuilder();
            Row(output,"Zeilentyp","Schlüssel","Wert","Bereich","Regel-ID","Schweregrad (DE)","Schweregrad (Original)","XML-Position","Erläuterung (DE)","Originalmeldung");
            foreach(var field in fields) Row(output,"Bericht",field.Key,field.Value,"","","","","","","");
            Row(output,"Bericht","Status",report.Summary,"","","","","","","");
            Row(output,"Bericht","Prüfwerkzeug / Profil",report.Profile,"","","","","","","");
            Row(output,"Bericht","Anzahl",report.Counts,"","","","","","","");
            Row(output,"Bericht","Hinweis",CheckReport.Notice,"","","","","","","");
            if(report.Findings.Count==0)
                Row(output,"Bericht","Prüfdetails",report.Details,"","","","","","","");
            foreach(var finding in report.Findings)
                Row(output,"Befund","","",finding.Scope,finding.Rule,finding.GermanLevel,finding.Level,finding.Location,finding.Explanation,finding.Message);
            if(report.FindingsTruncated)
                Row(output,"Bericht","Exportgrenze","Nicht alle Meldungen konnten exportiert werden. Die Zählung umfasst weiterhin alle ausgegebenen Meldungen.","","","","","","","");
            return output.ToString();
        }
    }
}
