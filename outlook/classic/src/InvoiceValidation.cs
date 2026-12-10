using System;
using System.Diagnostics;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Xml;

namespace EInvoiceViewer.OutlookClassic {
    internal enum CheckStatus { NotChecked, Valid, Invalid, Technical }
    internal sealed class CheckReport {
        internal readonly CheckStatus Status;
        internal readonly string Profile;
        internal readonly string Details;
        internal readonly string Counts;
        internal readonly IList<ValidationFinding> Findings;
        internal readonly bool FindingsTruncated;
        internal readonly int ErrorCount, WarningCount, HintCount;
        internal readonly CheckStatus? ContainerStatus;
        internal readonly IList<KeyValuePair<string,byte[]>> RawReports;
        internal CheckReport(CheckStatus status,string profile,string details) : this(status,profile,details,null) {}
        internal CheckReport(CheckStatus status,string profile,string details,string counts,IList<ValidationFinding> findings=null,bool findingsTruncated=false)
            : this(status,profile,details,counts,findings,findingsTruncated,null,null,null,null) {}
        private CheckReport(CheckStatus status,string profile,string details,string counts,IList<ValidationFinding> findings,bool findingsTruncated,
            int? errors,int? warnings,int? hints,CheckStatus? containerStatus,IList<KeyValuePair<string,byte[]>> rawReports=null) {
            Status=status;Profile=profile;Details=details;Counts=counts;
            Findings=new List<ValidationFinding>(findings??new ValidationFinding[0]).AsReadOnly();
            FindingsTruncated=findingsTruncated;
            ContainerStatus=containerStatus;
            RawReports=new List<KeyValuePair<string,byte[]>>(rawReports??new KeyValuePair<string,byte[]>[0]).AsReadOnly();
            if(errors.HasValue && warnings.HasValue && hints.HasValue) {
                ErrorCount=errors.Value;WarningCount=warnings.Value;HintCount=hints.Value;
            } else {
                foreach(var f in Findings) {
                    switch(f.GermanLevel) {
                        case "Fehler": ErrorCount++;break;
                        case "Warnung": WarningCount++;break;
                        default: HintCount++;break;
                    }
                }
            }
        }
        internal CheckReport WithCounts(int errors,int warnings,int hints) {
            return new CheckReport(Status,Profile,Details,Counts,Findings,FindingsTruncated,errors,warnings,hints,ContainerStatus,RawReports);
        }
        internal CheckReport WithContainerStatus(CheckStatus containerStatus) {
            return new CheckReport(Status,Profile,Details,Counts,Findings,FindingsTruncated,ErrorCount,WarningCount,HintCount,containerStatus,RawReports);
        }
        internal CheckReport WithRawReport(string fileName,byte[] bytes) {
            if(String.IsNullOrWhiteSpace(fileName) || bytes==null || bytes.Length==0) return this;
            var next=new List<KeyValuePair<string,byte[]>>(RawReports);
            next.Add(new KeyValuePair<string,byte[]>(fileName,bytes));
            return new CheckReport(Status,Profile,Details,Counts,Findings,FindingsTruncated,ErrorCount,WarningCount,HintCount,ContainerStatus,next);
        }
        internal string Summary {
            get {
                switch(Status) {
                    case CheckStatus.Valid: return "Gültig nach geprüftem Profil";
                    case CheckStatus.Invalid: return "Ungültig nach geprüftem Profil";
                    case CheckStatus.Technical: return "Technisch nicht prüfbar";
                    default: return "Nicht geprüft";
                }
            }
        }
        internal string SummaryWithCounts {
            get {
                return Summary+" · "+ErrorCount+" Fehler · "+WarningCount+" Warnungen · "+HintCount+" Hinweise";
            }
        }
        internal string NextStep {
            get {
                switch(Status) {
                    case CheckStatus.Invalid: return "Bitte Regelnummer und Meldung prüfen. Falls nötig, eine korrigierte Rechnung beim Absender anfordern.";
                    case CheckStatus.Technical: return "Prüfdetails beachten. Die Rechnung kann deshalb weder als gültig noch als ungültig eingestuft werden.";
                    case CheckStatus.NotChecked: return "Es wurde keine formale Regelprüfung ausgeführt.";
                    default: return "";
                }
            }
        }
        internal const string Notice="Keine Aussage zu Echtheit, Zahlung, rechtlicher oder steuerlicher Freigabe. Auch eine erfolgreiche E-Rechnungsvalidierung ersetzt keine Prüfung auf Schadsoftware (Virenscan).";
        internal string Text {get{return Summary+"\r\n"+Profile+"\r\n"+(String.IsNullOrEmpty(Counts)?"":Counts+"\r\n")+"\r\n"+Details+
            (String.IsNullOrEmpty(NextStep)?"":"\r\n\r\nNächster Schritt: "+NextStep)+"\r\n\r\n"+Notice;}}
    }
    internal static class InvoiceValidation {
        internal const string KositProfile="KoSIT 1.6.3 · XRechnung 3.0.2 · Regelpaket 2026-08-31 · CEN 1.3.16";
        internal const string MustangProfile="Mustangproject 2.26.0 · PDF/A-/Hybridcontainer und XML-Profil";
        private const int ReportLimit=4*1024*1024;
        internal static string ToolDirectory {get{return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"BeeSchmiede","EInvoiceViewer","Validation");}}
        internal static string ResolveJavaExecutable() {
            string bundled=Path.Combine(ToolDirectory,"jre-21","bin","java.exe");
            return File.Exists(bundled) && (File.GetAttributes(bundled)&FileAttributes.ReparsePoint)==0 ? bundled : null;
        }
        internal static XmlDocument ReadSafe(Stream stream) {
            var settings=new XmlReaderSettings {DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=ReportLimit};
            var doc=new XmlDocument {XmlResolver=null};
            using(var reader=XmlReader.Create(stream,settings)) doc.Load(reader);
            return doc;
        }
        internal static CheckReport Interpret(XmlDocument doc,bool hybrid) {
            var root=doc.DocumentElement;
            string profile=hybrid ? MustangProfile : KositProfile;
            string ns="http://www.xoev.de/de/validator/varl/1";
            string result=null;
            XmlNode scenario=null;
            if(hybrid && root!=null && root.LocalName=="validation" && root.NamespaceURI=="") {
                result=(root.SelectSingleNode("summary/@status")??root.SelectSingleNode("xml/summary/@status"))?.Value;
                string selected=root.SelectSingleNode("xml/info/profile")?.InnerText;
                if(!String.IsNullOrWhiteSpace(selected)) profile+=" · "+selected.Trim();
                if(root.SelectSingleNode("pdf") == null || root.SelectSingleNode("xml") == null)
                    return new CheckReport(CheckStatus.Technical,profile,"Der Validator hat nicht beide Prüfbereiche ausgewiesen.");
            }
            if(!hybrid && root!=null && root.LocalName=="report" && root.NamespaceURI==ns) {
                var names=new XmlNamespaceManager(doc.NameTable);names.AddNamespace("r",ns);
                scenario=root.SelectSingleNode("r:scenarioMatched",names);
                if(scenario!=null) {
                    var name=scenario.SelectSingleNode("r:name | r:scenario/r:name",names)?.InnerText;
                    if(!String.IsNullOrWhiteSpace(name)) profile+=" · "+OneLine(name,140);
                    result=root.SelectSingleNode("r:assessment/r:accept",names)!=null ? "valid" :
                        (root.SelectSingleNode("r:assessment/r:reject",names)!=null ? "invalid" : null);
                }
            }
            var detail=new StringBuilder();
            if(hybrid && root!=null) {
                foreach(string part in new[]{"pdf","xml"}) {
                    string state=root.SelectSingleNode(part+"/summary/@status")?.Value;
                    detail.AppendLine((part=="pdf"?"PDF/A-/Hybridcontainer: ":"XML-Profil: ")+
                        (state=="valid"?"gültig":(state=="invalid"?"ungültig":"siehe Gesamturteil des Validators")));
                }
            }
            int errorCount=0, warningCount=0, hintCount=0;
            var groups=new Dictionary<string,List<string>>(StringComparer.Ordinal);
            var order=new List<string>();
            const int MaxFindings=2048;
            var findings=new List<ValidationFinding>();
            bool findingsTruncated=false;
            int captured=0;
            bool truncated=false;
            if(root!=null) foreach(XmlNode entry in root.SelectNodes(hybrid
                ? "./messages/* | ./pdf/messages/* | ./xml/messages/*"
                : ".//*[local-name()='scenarioMatched']/*[local-name()='validationStepResult']/*[local-name()='message']")) {
                if(!hybrid && entry.NamespaceURI!=ns) continue;
                string message=entry.InnerText.Trim();
                if(hybrid && message.StartsWith("Unsupported profile type",StringComparison.OrdinalIgnoreCase)) result=null;
                var id=entry.Attributes?["id"]?.Value ?? entry.Attributes?["code"]?.Value;
                var kind=entry.Attributes?["level"]?.Value ?? entry.LocalName;
                string label;
                if(String.Equals(kind,"error",StringComparison.OrdinalIgnoreCase) || String.Equals(kind,"fatal",StringComparison.OrdinalIgnoreCase)) {label="Fehler";errorCount++;}
                else if(String.Equals(kind,"warning",StringComparison.OrdinalIgnoreCase) || String.Equals(kind,"warn",StringComparison.OrdinalIgnoreCase)) {label="Warnung";warningCount++;}
                else {label="Hinweis";hintCount++;}
                string scope=!hybrid ? "XML-Regeln" : entry.ParentNode.ParentNode.LocalName=="pdf" ? "PDF/A-/Hybridcontainer" :
                    entry.ParentNode.ParentNode.LocalName=="xml" ? "XML-Profil" : "Allgemein";
                string rule=String.IsNullOrWhiteSpace(id) ? "ohne Regelnummer" : OneLine(id,120);
                var finding=new ValidationFinding(id,kind,message,entry.Attributes?["location"]?.Value,scope);
                if(findings.Count<MaxFindings) findings.Add(finding);else findingsTruncated=true;
                if(captured>=20000) {truncated=true;continue;}
                string key=scope+" · "+rule;
                List<string> section;
                if(!groups.TryGetValue(key,out section)) {
                    groups[key]=section=new List<string>();
                    order.Add(key);
                    captured+=key.Length+4;
                }
                string line=label+": "+(String.IsNullOrEmpty(finding.Explanation) ? finding.Message :
                    finding.Explanation+"\r\nOriginal: "+finding.Message);
                section.Add(line);
                captured+=line.Length+2;
            }
            foreach(string key in order) {
                detail.AppendLine().AppendLine(key);
                foreach(string line in groups[key]) detail.AppendLine(line);
            }
            if(truncated) detail.AppendLine("[Weitere Meldungstexte gekürzt; die Zählung umfasst weiterhin alle ausgegebenen Meldungen.]");
            string counts=errorCount+warningCount+hintCount==0 ? null :
                "Meldungen des Prüfwerkzeugs: "+errorCount+" Fehler · "+warningCount+" Warnungen · "+hintCount+" Hinweise";
            CheckStatus status=result=="valid"?CheckStatus.Valid:(result=="invalid"?CheckStatus.Invalid:CheckStatus.Technical);
            if(detail.Length==0) detail.Append(status==CheckStatus.Technical ? "Kein eindeutiges offizielles Prüfergebnis bzw. kein passendes Szenario." : "Der Bericht enthält keine zusätzlichen Meldungen.");
            return new CheckReport(status,profile,detail.ToString(),counts,findings,findingsTruncated)
                .WithCounts(errorCount,warningCount,hintCount);
        }
        private static string OneLine(string text,int limit) {
            text=text.Replace('\r',' ').Replace('\n',' ').Trim();
            return text.Length>limit ? text.Substring(0,limit)+"…" : text;
        }
        private static string Quote(string value) {
            if(value.IndexOf('"')>=0) throw new InvalidDataException("Ungültiger lokaler Werkzeugpfad.");
            return "\""+value.TrimEnd('\\')+"\"";
        }
        private static string ReadOutput(StreamReader input) {
            char[] buf=new char[4096];int n;bool truncated=false;
            var text=new StringBuilder();
            while((n=input.Read(buf,0,buf.Length))>0) {
                if(text.Length+n<=ReportLimit) text.Append(buf,0,n);else truncated=true;
            }
            if(truncated) throw new InvalidDataException("Validator-Ausgabe ist zu groß.");
            return text.ToString();
        }
        internal static CheckReport Run(byte[] original,bool hybrid,XmlDocument invoice) {
            if(hybrid) return new CheckReport(CheckStatus.NotChecked,"ZUGFeRD / Factur-X",
                "Die Hybrid-PDF-Validierung ist in dieser Version nicht freigegeben. Anzeige, Speichern und Druck bleiben verfügbar.");
            string profile=KositProfile;
            if(original==null || original.Length==0 || original.Length>20*1024*1024)
                return new CheckReport(CheckStatus.Technical,profile,"Originaldatei fehlt oder überschreitet das Größenlimit.");
            // Invoice documents are already parsed with DTD prohibited. Reject caller-supplied external hints as well.
            if(invoice==null || invoice.SelectSingleNode("//processing-instruction('xml-stylesheet') | //@*[namespace-uri()='http://www.w3.org/2001/XMLSchema-instance' and (local-name()='schemaLocation' or local-name()='noNamespaceSchemaLocation')]")!=null)
                return new CheckReport(CheckStatus.Technical,profile,"Das XML enthält externe Verarbeitungs- oder Schemahinweise. Diese werden nicht ausgeführt.");
            string tool=ToolDirectory;
            string java=ResolveJavaExecutable();
            if(java==null)
                return new CheckReport(CheckStatus.Technical,profile,"Die private Java-21-Laufzeit für die lokale XRechnung-Prüfung fehlt.");
            string temp=Path.Combine(Path.GetTempPath(),"beeschmiede-validation-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(temp);
            try {
                string rules=Path.Combine(temp,"XRechnung");
                string jar=Path.Combine(temp,KositRuleFiles.JarName);
                try {
                    KositRuleFiles.CopyRules(Path.Combine(tool,"XRechnung"),rules);
                    KositRuleFiles.CopyJar(tool,jar);
                } catch(Exception error) when(error is IOException || error is UnauthorizedAccessException || error is InvalidDataException) {
                    Diagnostics.Write("local validation package rejected",error);
                    return new CheckReport(CheckStatus.Technical,profile,
                        "Das offizielle lokale KoSIT-Paket fehlt, ist nicht zugänglich oder weicht vom freigegebenen Original ab. Es wurde nichts ausgeführt.");
                }
                string scenarios=Path.Combine(rules,"scenarios.xml");
                string input=Path.Combine(temp,"rechnung.xml");
                File.WriteAllBytes(input,original);
                var start=new ProcessStartInfo(java) {UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=temp,
                    RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8,
                    Arguments="-Dfile.encoding=UTF-8 -Djavax.xml.accessExternalDTD= -Djavax.xml.accessExternalSchema=file -Djavax.xml.accessExternalStylesheet=file -Xmx384m -jar "+Quote(jar)+
                        " -s "+Quote(scenarios)+" -r "+Quote(rules)+" -o "+Quote(temp)+" "+Quote(input)};
                foreach(string key in new[]{"JAVA_TOOL_OPTIONS","JDK_JAVA_OPTIONS","_JAVA_OPTIONS","CLASSPATH"}) start.EnvironmentVariables.Remove(key);
                using(var process=Process.Start(start)) {
                    var output=Task.Run(()=>ReadOutput(process.StandardOutput));
                    var errors=Task.Run(()=>ReadOutput(process.StandardError));
                    if(!process.WaitForExit(35000)) {
                        try {process.Kill();process.WaitForExit(3000);} catch(InvalidOperationException) {}
                        return new CheckReport(CheckStatus.Technical,profile,"Zeitlimit der lokalen Validierung überschritten.");
                    }
                    if(!Task.WaitAll(new Task[]{output,errors},3000)) return new CheckReport(CheckStatus.Technical,profile,"Validator-Ausgabe konnte nicht abgeschlossen werden.");
                    string report=Path.Combine(temp,"rechnung-report.xml");
                    if(!File.Exists(report) || new FileInfo(report).Length>ReportLimit)
                        return new CheckReport(CheckStatus.Technical,profile,"Kein vollständiger Prüfbericht erhalten.");
                    byte[] rawReport=File.ReadAllBytes(report);
                    using(var source=new MemoryStream(rawReport))
                        return Interpret(ReadSafe(source),false).WithRawReport("kosit-report.xml",rawReport);
                }
            } catch(Exception error) {
                Diagnostics.Write("local validation failed",error);
                return new CheckReport(CheckStatus.Technical,profile,"Lokaler Validatorstart oder Bericht konnte nicht verarbeitet werden.");
            } finally {
                try {Directory.Delete(temp,true);} catch(IOException) {} catch(UnauthorizedAccessException) {}
            }
        }
    }
}
