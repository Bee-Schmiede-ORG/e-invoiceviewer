using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml;

namespace EInvoiceViewer.OutlookClassic {
    internal sealed class HybridContainerResult {
        internal readonly CheckStatus Status;
        internal readonly byte[] Xml;
        internal readonly string Profile,Flavour,Details;
        internal HybridContainerResult(CheckStatus status,byte[] xml,string profile,string flavour,string details) {
            Status=status; Xml=xml; Profile=profile; Flavour=flavour; Details=details;
        }
    }

    internal static class HybridContainer {
        internal delegate int LocalJavaRunner(string java,string arguments,string workingDirectory,out string stdout,out string stderr);
        private const string VeraVersion="1.30.4";
        internal const string VeraJarName="cli-1.30.4.jar";
        internal const string VeraJarSha="61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac";
        private const int VeraJarSize=16057024;
        private const int ReportLimit=1024*1024;
        private const int PdfLimit=20*1024*1024;
        private const int XmlLimit=2*1024*1024;
        private const string InputName="input.pdf", XmlName="embedded.xml", StructureName="structure.txt";

        internal static HybridContainerResult Check(byte[] originalPdf,LocalJavaRunner runJava) {
            if(originalPdf==null || originalPdf.Length<8 || originalPdf.Length>PdfLimit || runJava==null)
                return Technical("PDF-Datei fehlt, ist zu groß oder kann nicht lokal geprüft werden.");
            string work=Path.Combine(Path.GetTempPath(),"beeschmiede-hybrid-"+Guid.NewGuid().ToString("N"));
            string profile=null,flavour=null;
            try {
                RequireLocal(Path.GetTempPath());
                Directory.CreateDirectory(work);
                File.WriteAllBytes(Path.Combine(work,InputName),originalPdf);
                BoundedPdfWorker.Run("--hybrid-container "+BoundedPdfWorker.Quote(work));
                var structureFile=new FileInfo(Path.Combine(work,StructureName));
                if(!structureFile.Exists || structureFile.Length>2048)
                    return Technical("Der Bericht der Container-Vorprüfung ist unvollständig.");
                string[] info=File.ReadAllLines(structureFile.FullName,Encoding.UTF8);
                if(info.Length==2 && info[0]=="invalid") return new HybridContainerResult(CheckStatus.Invalid,null,null,null,info[1]);
                if(info.Length==2 && info[0]=="technical") return Technical(info[1]);
                if(info.Length!=3 || info[0]!="structured" || !IsSupportedProfile(info[1]) || !IsFlavour(info[2]))
                    return Technical("Der Bericht der Container-Vorprüfung ist unvollständig.");
                profile=info[1];flavour=info[2];

                string javaHome=Environment.GetEnvironmentVariable("JAVA_HOME");
                if(String.IsNullOrWhiteSpace(javaHome) || !Path.IsPathRooted(javaHome)) 
                    return Technical("Vertrauenswürdiges lokales Java ist nicht eingerichtet.",profile,flavour);
                string java=Path.GetFullPath(Path.Combine(javaHome,"bin","java.exe"));
                RequireLocal(Path.GetDirectoryName(java));
                if(!File.Exists(java) || (File.GetAttributes(java)&FileAttributes.ReparsePoint)!=0)
                    return Technical("Vertrauenswürdiges lokales Java ist nicht eingerichtet.",profile,flavour);
                StageVera(InvoiceValidation.ToolDirectory,Path.Combine(work,VeraJarName));

                var infoXml=new FileInfo(Path.Combine(work,XmlName));
                if(!infoXml.Exists || infoXml.Length<1 || infoXml.Length>XmlLimit)
                    return Technical("Die eindeutig zugeordnete Rechnungs-XML fehlt.",profile,flavour);
                string args="-Xmx192m -Djava.awt.headless=true -Dfile.encoding=UTF-8 -Duser.home="+BoundedPdfWorker.Quote(work)+
                    " -Djava.io.tmpdir="+BoundedPdfWorker.Quote(work)+" -Djavax.xml.accessExternalDTD= -Djavax.xml.accessExternalSchema="+
                    " -Djavax.xml.accessExternalStylesheet= -jar "+VeraJarName+" --format xml --flavour "+flavour+" "+InputName;
                int exit=runJava(java,args,work,out string stdout,out string stderr);
                string detail;
                var status=ReadVeraReport(stdout,exit,flavour,out detail);
                return new HybridContainerResult(status,status==CheckStatus.Valid ? File.ReadAllBytes(infoXml.FullName) : null,
                    profile,flavour,detail);
            } catch(Exception error) {
                Diagnostics.Write("local hybrid container check incomplete",error);
                return Technical("Die lokale PDF/A-/Containerprüfung konnte nicht abgeschlossen werden. " +
                    "Bitte freigegebenes Java/veraPDF und die Paketdateien prüfen.",profile,flavour);
            } finally {
                try {if(Directory.Exists(work))Directory.Delete(work,true);} catch(IOException) {} catch(UnauthorizedAccessException) {}
            }
        }

        internal static bool TryRun(string[] args,out int code) {
            code=1;
            if(args.Length==0 || args[0]!="--hybrid-container") return false;
            if(args.Length!=2) return true;
            try {
                string work=Path.GetFullPath(args[1]);
                string input=Path.Combine(work,InputName), output=Path.Combine(work,StructureName);
                var info=new FileInfo(input);
                if(!info.Exists || info.Length<8 || info.Length>PdfLimit) return true;
                string[] result;
                try {
                    var pack=HybridStructure.Inspect(File.ReadAllBytes(input));
                    using(var file=new FileStream(Path.Combine(work,XmlName),FileMode.CreateNew,FileAccess.Write,FileShare.None))
                        file.Write(pack.Xml,0,pack.Xml.Length);
                    result=new[]{"structured",pack.Profile,pack.Flavour};
                } catch(InvalidDataException ex) {result=new[]{"invalid",ex.Message};}
                  catch(NotSupportedException ex) {result=new[]{"technical",ex.Message};}
                  catch(XmlException) {result=new[]{"invalid","Die eingebetteten XML-/XMP-Daten sind nicht lesbar."};}
                using(var file=new FileStream(output,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                using(var writer=new StreamWriter(file,new UTF8Encoding(false))) {
                    foreach(var line in result)writer.WriteLine(line);
                }
                code=0;
            } catch(Exception) {}
            return true;
        }

        // See upstream CLI XML reports and acceptance probes; never trust only the exit code.
        internal static CheckStatus ReadVeraReport(string xml,int exit,string flavour,out string details) {
            details="veraPDF-Bericht fehlt, ist widersprüchlich oder enthält kein eindeutiges Prüfurteil.";
            if(xml==null || xml.Length==0 || xml.Length>ReportLimit || !IsFlavour(flavour)) return CheckStatus.Technical;
            try {
                var report=new XmlDocument {XmlResolver=null};
                using(var text=new StringReader(xml))
                using(var reader=XmlReader.Create(text,new XmlReaderSettings {DtdProcessing=DtdProcessing.Prohibit,
                    XmlResolver=null,MaxCharactersInDocument=ReportLimit})) report.Load(reader);
                var versions=report.SelectNodes("/report/buildInformation/releaseDetails");
                var tags=new HashSet<string>(StringComparer.Ordinal) {"core","apps","validation-model"};
                if(versions.Count!=3) return CheckStatus.Technical;
                foreach(XmlElement version in versions)
                    if(version.GetAttribute("version")!=VeraVersion || !tags.Remove(version.GetAttribute("id")))
                        return CheckStatus.Technical;
                var job=Unique(report,"/report/jobs/job");
                var batch=Unique(report,"/report/batchSummary");
                if(job==null || batch==null || batch.GetAttribute("totalJobs")!="1") return CheckStatus.Technical;
                var filename=Unique(job,"item/name");
                if(filename==null || Path.GetFileName(filename.InnerText)!=InputName) return CheckStatus.Technical;
                var result=Unique(job,"validationReport");
                var summary=Unique(batch,"validationReports");
                if(result==null || summary==null || result.GetAttribute("jobEndStatus")!="normal" ||
                   result.GetAttribute("profileName")!="PDF/A-"+flavour+" validation profile" ||
                   new[]{"failedToParse","encrypted","outOfMemory","veraExceptions"}.Any(k=>batch.GetAttribute(k)!="0") ||
                   summary.GetAttribute("failedJobs")!="0") return CheckStatus.Technical;
                bool passing=result.GetAttribute("isCompliant")=="true" && exit==0 &&
                    summary.GetAttribute("compliant")=="1" && summary.GetAttribute("nonCompliant")=="0";
                bool failing=result.GetAttribute("isCompliant")=="false" && exit==1 &&
                    summary.GetAttribute("compliant")=="0" && summary.GetAttribute("nonCompliant")=="1";
                if(passing) {
                    details="PDF/A-"+flavour+
                        " und deutsche Hybrid-Containermerkmale lokal geprüft. Kein Vergleich mit dem sichtbaren Rechnungsinhalt.";
                    return CheckStatus.Valid;
                }
                if(failing) {
                    details="veraPDF meldet einen Verstoß gegen die deklarierte PDF/A-"+flavour+"-Stufe.";
                    return CheckStatus.Invalid;
                }
            } catch(Exception error) when(error is XmlException || error is ArgumentException) {}
            return CheckStatus.Technical;
        }
        private static XmlElement Unique(XmlNode root,string path) {
            var values=root.SelectNodes(path);
            return values.Count==1 ? values[0] as XmlElement : null;
        }
        private static bool IsFlavour(string flavour) {return flavour=="3a" || flavour=="3b" || flavour=="3u";}
        private static bool IsSupportedProfile(string profile) {
            return profile=="MINIMUM" || profile=="BASIC WL" || profile=="BASIC" || profile=="EN 16931" ||
                profile=="EXTENDED" || profile=="XRECHNUNG";
        }
        private static HybridContainerResult Technical(string message,string profile=null,string flavour=null) {
            return new HybridContainerResult(CheckStatus.Technical,null,profile,flavour,message);
        }

        private static void StageVera(string installed,string destination) {
            RequireLocal(installed);
            string source=Path.Combine(installed,VeraJarName);
            if((File.GetAttributes(source)&(FileAttributes.ReparsePoint|FileAttributes.Directory))!=0)
                throw new InvalidDataException("veraPDF-Paket ist keine reguläre lokale Datei.");
            byte[] data=new byte[VeraJarSize];
            using(var file=new FileStream(source,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                if(file.Length!=data.Length) throw new InvalidDataException("veraPDF-Paketgröße stimmt nicht.");
                for(int done=0;done<data.Length;) {
                    int read=file.Read(data,done,data.Length-done);
                    if(read==0) throw new EndOfStreamException();
                    done+=read;
                }
                if(file.ReadByte()!=-1) throw new InvalidDataException("veraPDF-Paketgröße stimmt nicht.");
            }
            using(var sha=SHA256.Create())
                if(!String.Equals(BitConverter.ToString(sha.ComputeHash(data)).Replace("-",""),VeraJarSha,StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("veraPDF-Paketprüfsumme stimmt nicht.");
            using(var file=new FileStream(destination,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                file.Write(data,0,data.Length);
        }
        private static void RequireLocal(string path) {
            var dir=new DirectoryInfo(path);
            if(dir.FullName.StartsWith(@"\\",StringComparison.Ordinal) ||
               new DriveInfo(dir.Root.FullName).DriveType!=DriveType.Fixed)
                throw new InvalidDataException("Nur lokale Festplattenpfade sind zugelassen.");
            for(var current=dir;current!=null;current=current.Parent)
                if(!current.Exists || (current.Attributes&FileAttributes.ReparsePoint)!=0)
                    throw new InvalidDataException("Symbolische Pfadverknüpfungen sind nicht zugelassen.");
        }
    }
}
