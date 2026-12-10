using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace EInvoiceViewer.OutlookClassic {
    internal static class HybridXmlResult {
        private const string Edition="FeRD ZUGFeRD 2.5.2 / Factur-X 1.09.2";
        internal static bool KnownProfile(string value) {
            switch(value) {
                case "MINIMUM": case "BASIC WL": case "BASIC": case "EN16931": case "EXTENDED": return true;
                default: return false;
            }
        }
        internal static bool IsRestrictedReport(CheckReport report) {
            return report!=null && (String.Equals(report.Profile,Edition+" · MINIMUM",StringComparison.Ordinal) ||
                String.Equals(report.Profile,Edition+" · BASIC WL",StringComparison.Ordinal));
        }
        internal static CheckReport Technical(string detail) {
            return new CheckReport(CheckStatus.Technical,Edition,detail);
        }

        // A report from the local helper is a structured protocol, not arbitrary text.
        // Fail closed on missing scope, malformed or contradictory results.
        internal static CheckReport Interpret(Stream stream,string expectedProfile) {
            if(!KnownProfile(expectedProfile)) return Technical("Das angeforderte ZUGFeRD-Profil wird nicht unterstützt.");
            var doc=new XmlDocument {XmlResolver=null};
            using(var reader=XmlReader.Create(stream,new XmlReaderSettings {DtdProcessing=DtdProcessing.Prohibit,
                XmlResolver=null,MaxCharactersInDocument=1024*1024})) doc.Load(reader);
            var root=doc.DocumentElement;
            if(root==null || root.Name!="hybridXmlResult" || root.NamespaceURI.Length!=0)
                return Technical("Der XML-Prüfer lieferte keinen vollständigen strukturierten Bericht.");
            string outcome=root.GetAttribute("status");
            if(outcome=="technical") return Technical("Die XSD-/Schematron-Prüfung konnte nicht abgeschlossen werden.");
            if(!String.Equals(root.GetAttribute("profile"),expectedProfile,StringComparison.Ordinal))
                return Technical("XML-Prüfprofil und PDF-Profil stimmen nicht überein.");
            if(outcome!="valid" && outcome!="invalid")
                return Technical("Das Ergebnis der XML-Prüfung ist nicht eindeutig.");

            const int limit=300;
            int errorCount=0, warningCount=0, infoCount=0;
            var details=new StringBuilder("XML: offizielles XSD und Schematron nach "+Edition+" · "+expectedProfile+".");
            var list=new List<ValidationFinding>();
            foreach(XmlNode child in root.ChildNodes) {
                var node=child as XmlElement;
                if(node==null || node.Name!="finding" || node.NamespaceURI.Length!=0)
                    return Technical("Der XML-Bericht enthält unerwartete Daten.");
                string id=node.GetAttribute("rule"), level=node.GetAttribute("level");
                if(!Regex.IsMatch(id,@"\A[A-Za-z0-9_:.\-]{1,120}\z",RegexOptions.CultureInvariant) ||
                    (level!="error" && level!="warning" && level!="info") || node.HasChildNodes)
                    return Technical("Der XML-Bericht enthält eine nicht erkannte Regelmeldung.");
                if(level=="error") errorCount++;
                if(level=="warning") warningCount++;
                if(level=="info") infoCount++;
                if(list.Count>=limit) continue;
                var f=new ValidationFinding(id,level,"Meldung des offiziellen "+expectedProfile+"-Prüfprofils.",null,"ZUGFeRD-XML");
                list.Add(f);
                details.Append("\r\n").Append(f.GermanLevel).Append(": ").Append(id);
                if(f.Explanation.Length!=0) details.Append(" · ").Append(f.Explanation);
            }
            if((outcome=="valid" && errorCount!=0) || (outcome=="invalid" && errorCount==0))
                return Technical("Gesamtergebnis und ausgewiesene XML-Befunde widersprechen einander.");
            bool truncated=errorCount+warningCount+infoCount>list.Count;
            if(truncated) details.Append("\r\n[Weitere Befunde gekürzt.]");
            string counts="Meldungen der XML-Prüfung: "+errorCount+" Fehler · "+warningCount+" Warnungen · "+infoCount+" Hinweise";
            return new CheckReport(outcome=="valid"?CheckStatus.Valid:CheckStatus.Invalid,
                Edition+" · "+expectedProfile,details.ToString(),counts,list,truncated)
                .WithCounts(errorCount,warningCount,infoCount);
        }
    }
}
