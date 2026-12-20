using System;
using System.IO;
using System.Security.Cryptography;

namespace EInvoiceViewer.OutlookClassic {
    internal static class HybridValidation {
        internal const string Profile="ZUGFeRD / Factur-X";
        internal const string RuleZipName="ZUGFeRD-2.5.2-rules.zip";
        internal const string RuleZipSha="6c5497c93c4f5f9c137644ca132544b849a1aff3fe23020408ef7365c88cfb46";
        // Digest of the source shipped by this viewer, not a local program from user settings.
        private const string HelperSha="7e64f4f4a4e41c505b4230bd3f0bb5e64dbc73d054dd634f05293df025444c0c";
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
                if(container.Profile=="XRECHNUNG") {
                    if(container.Xml==null || container.Xml.Length==0 || container.Xml.Length>XmlLimit || String.IsNullOrEmpty(container.Flavour))
                        return HybridXmlResult.Technical("Der Hybridcontainer lieferte kein eindeutiges XRECHNUNG-XML.")
                            .WithContainerStatus(container.Status)
                            .WithRawReport("verapdf-report.xml",container.VeraReportXml);
                    System.Xml.XmlDocument xrechnungDoc;
                    try {
                        using(var xmlStream=new MemoryStream(container.Xml))
                            xrechnungDoc=InvoiceValidation.ReadSafe(xmlStream);
                    } catch(System.Xml.XmlException) {
                        return HybridXmlResult.Technical("Das eingebettete XRECHNUNG-XML ist nicht lesbar.")
                            .WithContainerStatus(container.Status)
                            .WithRawReport("verapdf-report.xml",container.VeraReportXml);
                    }
                    if(!IsXRechnungCii(xrechnungDoc))
                        return HybridXmlResult.Technical("XML-Prüfprofil und PDF-Profil stimmen nicht überein.")
                            .WithContainerStatus(container.Status)
                            .WithRawReport("verapdf-report.xml",container.VeraReportXml);
                    var kosit=InvoiceValidation.Run(container.Xml,false,xrechnungDoc,BoundedPdfWorker.RunJava);
                    bool matchedXRechnung=kosit.Profile!=null &&
                        (kosit.Profile.Contains("EN16931 XRechnung (CII)") || kosit.Profile.Contains("EN16931 XRechnung Extension (CII)"));
                    if(kosit.Status!=CheckStatus.Technical && !matchedXRechnung) {
                        var mismatch=HybridXmlResult.Technical("KoSIT hat kein passendes XRechnung-CII-Szenario zugeordnet.")
                            .WithContainerStatus(container.Status)
                            .WithRawReport("verapdf-report.xml",container.VeraReportXml);
                        foreach(var raw in kosit.RawReports) mismatch=mismatch.WithRawReport(raw.Key,raw.Value);
                        return mismatch;
                    }
                    var xrCombined=new CheckReport(kosit.Status,
                        Profile+" · XRECHNUNG ("+kosit.Profile+")",
                        "Container: PDF/A "+container.Flavour+" und unterstützte Hybrid-Metadaten/Zuordnung geprüft.\r\n"+
                        kosit.Details+"\r\nKeine inhaltliche Gleichheitsprüfung zwischen sichtbarem PDF und XML.",
                        kosit.Counts,kosit.Findings,kosit.FindingsTruncated)
                        .WithCounts(kosit.ErrorCount,kosit.WarningCount,kosit.HintCount)
                        .WithContainerStatus(container.Status)
                        .WithRawReport("verapdf-report.xml",container.VeraReportXml);
                    foreach(var raw in kosit.RawReports) xrCombined=xrCombined.WithRawReport(raw.Key,raw.Value);
                    return xrCombined;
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

        private static bool IsXRechnungCii(System.Xml.XmlDocument doc) {
            if(doc==null || !GermanInvoice.IsCii(doc.DocumentElement)) return false;
            var n=new System.Xml.XmlNamespaceManager(doc.NameTable);
            n.AddNamespace("rsm","urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100");
            n.AddNamespace("ram","urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100");
            var ids=doc.DocumentElement.SelectNodes("rsm:ExchangedDocumentContext/ram:GuidelineSpecifiedDocumentContextParameter/ram:ID",n);
            if(ids==null || ids.Count!=1) return false;
            var node=ids[0];
            foreach(System.Xml.XmlNode child in node.ChildNodes)
                if(child.NodeType!=System.Xml.XmlNodeType.Text && child.NodeType!=System.Xml.XmlNodeType.CDATA) return false;
            string guideline=node.InnerText;
            return guideline=="urn:cen.eu:en16931:2017#compliant#urn:xeinkauf.de:kosit:xrechnung_3.0" ||
                guideline=="urn:cen.eu:en16931:2017#compliant#urn:xeinkauf.de:kosit:xrechnung_3.0#conformant#urn:xeinkauf.de:kosit:extension:xrechnung_3.0";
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
