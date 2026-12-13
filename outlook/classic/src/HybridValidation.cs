using System;
using System.IO;
using System.Security.Cryptography;

namespace EInvoiceViewer.OutlookClassic {
    internal static class HybridValidation {
        internal const string Profile="ZUGFeRD / Factur-X";
        internal const string RuleZipName="ZUGFeRD-2.5.2-rules.zip";
        internal const string RuleZipSha="5d54c34e4e07ead019f1831be232e1f1b1b4fe522545b0a5a7510fd93a1a6592";
        // Digest of the source shipped by this viewer, not a local program from user settings.
        private const string HelperSha="eb4ac23ef981dc9f0d593c21684787c623d80bd0fc7d1718c3931955fed9ec12";
        private const string HelperFile="HybridXmlCheck.java";
        private const int XmlLimit=2*1024*1024;

        internal static CheckReport Check(byte[] originalPdf) {
            if(originalPdf==null || originalPdf.Length<8 || originalPdf.Length>20*1024*1024)
                return HybridXmlResult.Technical("Die PDF-Datei fehlt oder überschreitet das Größenlimit.");
            try {
                var container=HybridContainer.Check(originalPdf,BoundedPdfWorker.RunJava);
                if(container.Status!=CheckStatus.Valid) {
                    var scope=container.Status==CheckStatus.Invalid ? CheckStatus.Invalid : CheckStatus.Technical;
                    return new CheckReport(scope,Profile,"Hybridcontainer: "+container.Details+"\r\nXML-Regelprüfung nicht als Gesamturteil übernommen.")
                        .WithContainerStatus(container.Status)
                        .WithRawReport("verapdf-report.xml",container.VeraReportXml);
                }
                string canonical=container.Profile=="EN 16931" ? "EN16931" : container.Profile;
                if(!HybridXmlResult.KnownProfile(canonical) || container.Xml==null ||
                    container.Xml.Length==0 || container.Xml.Length>XmlLimit || String.IsNullOrEmpty(container.Flavour))
                    return HybridXmlResult.Technical("Der Hybridcontainer lieferte kein eindeutiges Profil und keine zugehörige XML.")
                        .WithContainerStatus(container.Status)
                        .WithRawReport("verapdf-report.xml",container.VeraReportXml);
                var xml=CheckXml(container.Xml,canonical);
                string restricted=container.Profile=="MINIMUM" || container.Profile=="BASIC WL" ?
                    "\r\nDieses eingeschränkte Profil ist kein EN-16931-Vollprofil." : "";
                var combined=new CheckReport(xml.Status,xml.Profile,
                    "Container: PDF/A "+container.Flavour+" und unterstützte Hybrid-Metadaten/Zuordnung geprüft.\r\n"+
                    xml.Details+restricted+"\r\nKeine inhaltliche Gleichheitsprüfung zwischen sichtbarem PDF und XML.",
                    xml.Counts,xml.Findings,xml.FindingsTruncated)
                    .WithCounts(xml.ErrorCount,xml.WarningCount,xml.HintCount)
                    .WithContainerStatus(container.Status)
                    .WithRawReport("verapdf-report.xml",container.VeraReportXml);
                foreach(var raw in xml.RawReports) combined=combined.WithRawReport(raw.Key,raw.Value);
                return combined;
            } catch(Exception error) when(error is IOException || error is InvalidDataException || error is UnauthorizedAccessException || error is ArgumentException || error is System.Xml.XmlException || error is NotSupportedException) {
                Diagnostics.Write("local hybrid validation failed",error);
                return HybridXmlResult.Technical("Die Hybridprüfung wurde nicht vollständig abgeschlossen. Anzeige und Original bleiben verfügbar.");
            }
        }

        private static CheckReport CheckXml(byte[] bytes,string expectedProfile) {
            string java=InvoiceValidation.ResolveJavaExecutable();
            if(java==null)
                return HybridXmlResult.Technical("Die private Java-21-Laufzeit fehlt.");
            string tools=InvoiceValidation.ToolDirectory;
            string temp=Path.Combine(Path.GetTempPath(),"beeschmiede-hybrid-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(temp);
            try {
                string zip=Path.Combine(temp,RuleZipName), helper=Path.Combine(temp,HelperFile);
                string jar=Path.Combine(temp,KositRuleFiles.JarName);
                try {
                    Snapshot(Path.Combine(tools,"Factur-X",RuleZipName),zip,RuleZipSha,40*1024*1024);
                    Snapshot(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"validators",HelperFile),helper,HelperSha,256*1024);
                    KositRuleFiles.CopyJar(tools,jar);
                } catch(Exception error) when(error is IOException || error is UnauthorizedAccessException || error is InvalidDataException) {
                    Diagnostics.Write("hybrid rule package rejected",error);
                    return HybridXmlResult.Technical("Das offizielle FeRD-Regelpaket, das Prüfhilfsprogramm oder KoSIT fehlt oder stimmt nicht mit der freigegebenen Prüfsumme überein.");
                }
                string input=Path.Combine(temp,"invoice.xml"), result=Path.Combine(temp,"result.xml");
                using(var file=new FileStream(input,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                    file.Write(bytes,0,bytes.Length);
                string arguments="-Xmx192m -Dfile.encoding=UTF-8 -Djavax.xml.accessExternalDTD= -Djavax.xml.accessExternalSchema= "+
                    "-Djavax.xml.accessExternalStylesheet= -cp "+BoundedPdfWorker.Quote(jar)+" "+BoundedPdfWorker.Quote(helper)+
                    " "+BoundedPdfWorker.Quote(zip)+" "+BoundedPdfWorker.Quote(input)+" "+BoundedPdfWorker.Quote(result);
                string stdout,stderr;
                int code=BoundedPdfWorker.RunJava(java,arguments,temp,out stdout,out stderr);
                var info=new FileInfo(result);
                if(code!=0 || !info.Exists || info.Length<1 || info.Length>1024*1024 ||
                    (info.Attributes & FileAttributes.ReparsePoint)!=0)
                    return HybridXmlResult.Technical("Der lokale XML-Prüfer lieferte keinen vollständigen Bericht.");
                byte[] rawResult=File.ReadAllBytes(result);
                using(var file=new MemoryStream(rawResult))
                    return HybridXmlResult.Interpret(file,expectedProfile).WithRawReport("hybrid-xml-report.xml",rawResult);
            } finally {
                try {Directory.Delete(temp,true);} catch(IOException) {} catch(UnauthorizedAccessException) {}
            }
        }

        private static void Snapshot(string source,string destination,string sha,int limit) {
            var info=new FileInfo(source);
            if(!info.Exists || info.Length<1 || info.Length>limit || (info.Attributes&FileAttributes.ReparsePoint)!=0)
                throw new InvalidDataException("Der Hybridprüfbestand konnte nicht verifiziert werden.");
            using(var input=info.Open(FileMode.Open,FileAccess.Read,FileShare.Read))
            using(var target=new FileStream(destination,FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None)) {
                if(input.Length<1 || input.Length>limit) throw new InvalidDataException("Hybridprüfdatei zu groß.");
                var buffer=new byte[32768]; int n;
                while((n=input.Read(buffer,0,buffer.Length))!=0) {
                    if(target.Length+n>limit) throw new InvalidDataException("Hybridprüfdatei zu groß.");
                    target.Write(buffer,0,n);
                }
                target.Position=0;
                using(var hasher=SHA256.Create()) {
                    string actual=BitConverter.ToString(hasher.ComputeHash(target)).Replace("-","");
                    if(!String.Equals(sha,actual,StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("Die Prüfsumme des Hybridprüfbestands stimmt nicht überein.");
                }
            }
        }
    }
}
