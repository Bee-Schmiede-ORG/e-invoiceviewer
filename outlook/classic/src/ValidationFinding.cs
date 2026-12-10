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
