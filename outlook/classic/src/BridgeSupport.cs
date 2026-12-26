using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace EInvoiceViewer.OutlookClassic {
    public static class MailPolicy {
        public const int MaxFile=20*1024*1024, MaxMessage=32*1024*1024;
        public static bool IsSdiSender(string from) {
            if(String.IsNullOrWhiteSpace(from) || from.Contains("\r") || from.Contains("\n")) return false;
            Match mailbox=Regex.Match(from.Trim(),@"^(?:""[^""<>]*""|[^""<>,;]*)<(?<mail>[^<>]+)>$");
            string address=(mailbox.Success?mailbox.Groups["mail"].Value:from).Trim();
            return Regex.IsMatch(address,@"^[a-z0-9.!#$%&'*+/=?^_{|}~-]+@pec\.fatturapa\.it$",RegexOptions.IgnoreCase);
        }
        public static bool IsInvoiceName(string name) {
            return !String.IsNullOrEmpty(name) && name.Length<=1024 &&
                name.IndexOfAny(new char[]{'/','\\','\0','\r','\n'})<0 &&
                Regex.IsMatch(name,@"\.(xml|p7m|pdf)$",RegexOptions.IgnoreCase);
        }
    }
    public static class Diagnostics {
        public static string LogPath { get {return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"e-InvoiceViewer","Outlook","Diagnostics","addin.log");} }
        public static void Write(string stage) { Write(stage,null); }
        public static void Write(string stage,Exception error) {
            try {
                string path=LogPath;
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                if(File.Exists(path) && new FileInfo(path).Length>262144) File.WriteAllText(path,"");
                string line=DateTime.UtcNow.ToString("o")+" "+ProductInfo.Version+" "+Process.GetCurrentProcess().Id+" "+stage;
                if(error!=null) line+=" "+error.GetType().Name+" 0x"+error.HResult.ToString("X8");
                File.AppendAllText(path,line+Environment.NewLine,Encoding.UTF8);
            } catch { /* Diagnostics must never interrupt Outlook. */ }
        }
    }
    public sealed class InvoiceJobAttachment {
        public string File {get;set;}
        public string Name {get;set;}
        public string Unavailable {get;set;}
        public bool Eml {get;set;}
        public bool SenderMatches {get;set;}
        public bool ContainerSenderMatches {get;set;}
    }
    public sealed class InvoiceJob {
        public int ProtocolVersion {get;set;}
        public bool AllowAnySender {get;set;}
        // An optional, explicit request from the Outlook “Rechnung prüfen” button.
        public bool CheckOnOpen {get;set;}
        public bool CanCheckImmediately(int displayedCount) {
            if(!CheckOnOpen || displayedCount!=1 || Attachments==null) return false;
            int candidateCount=0;
            InvoiceJobAttachment single=null;
            for(int i=0;i<Attachments.Count;i++) {
                InvoiceJobAttachment item=Attachments[i];
                if(item==null || item.Unavailable=="other") continue;
                candidateCount++;
                single=item;
            }
            return candidateCount==1 && single!=null && !String.IsNullOrEmpty(single.File) && String.IsNullOrEmpty(single.Unavailable);
        }
        public List<InvoiceJobAttachment> Attachments {get;set;}
        public InvoiceJob() {ProtocolVersion=1; Attachments=new List<InvoiceJobAttachment>();}
    }
    public static class JobProtocol {
        public static string Root {get {return Path.GetFullPath(Path.Combine(Path.GetTempPath(),"beeschmiede-einvoice-outlook"));}}
        public static string LocalDirectory(string path) {
            if(String.IsNullOrEmpty(path) || !Regex.IsMatch(path,@"^[A-Za-z]:\\"))
                throw new IOException("Bitte einen lokalen Windows-Ordner auswählen.");
            string full=Path.GetFullPath(path);
            DriveType drive=new DriveInfo(Path.GetPathRoot(full)).DriveType;
            if(drive!=DriveType.Fixed && drive!=DriveType.Removable && drive!=DriveType.Ram)
                throw new IOException("Netzwerkordner sind hier nicht zulässig.");
            for(DirectoryInfo folder=new DirectoryInfo(full);folder!=null;folder=folder.Parent) {
                var attrs=File.GetAttributes(folder.FullName);
                if((attrs&FileAttributes.ReparsePoint)!=0 || (attrs&FileAttributes.Directory)==0)
                    throw new IOException("Der gewählte Ordner ist umgeleitet oder nicht verfügbar.");
            }
            return full;
        }
        public static string CreateFolder() {
            LocalDirectory(Path.GetDirectoryName(Root));
            Directory.CreateDirectory(Root);
            LocalDirectory(Root);
            string path=Path.Combine(Root,Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(path);
            CheckFolder(path);
            return path;
        }
        internal static void CheckFolder(string path) {
            string full=Path.GetFullPath(path);
            string parent=Path.GetDirectoryName(full.TrimEnd(Path.DirectorySeparatorChar));
            Guid id;
            if(!String.Equals(parent,Root,StringComparison.OrdinalIgnoreCase) ||
                !Guid.TryParseExact(Path.GetFileName(full),"N",out id))
                throw new InvalidDataException("Ungültiger Übergabeordner.");
            LocalDirectory(full);
        }
        public static string Write(string folder,InvoiceJob job) {
            CheckFolder(folder);
            string path=Path.Combine(folder,"job.json");
            JavaScriptSerializer json=new JavaScriptSerializer {MaxJsonLength=131072};
            File.WriteAllText(path,json.Serialize(job),Encoding.UTF8);
            return path;
        }
        public static InvoiceJob Read(string path) {
            path=Path.GetFullPath(path);
            CheckFolder(Path.GetDirectoryName(path));
            if(Path.GetFileName(path)!="job.json" || (File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0 || new FileInfo(path).Length>131072)
                throw new InvalidDataException("Ungültiger Vorschauauftrag.");
            JavaScriptSerializer json=new JavaScriptSerializer {MaxJsonLength=131072};
            InvoiceJob job=json.Deserialize<InvoiceJob>(File.ReadAllText(path,Encoding.UTF8));
            if(job==null || job.ProtocolVersion!=1 || job.Attachments==null || job.Attachments.Count>200)
                throw new InvalidDataException("Unbekanntes Übergabeformat.");
            foreach(InvoiceJobAttachment attachment in job.Attachments) {
                if(attachment==null || String.IsNullOrEmpty(attachment.Name) || attachment.Name.Length>1024 ||
                    attachment.Name.IndexOfAny(new[]{'\r','\n','\0'})>=0)
                    throw new InvalidDataException("Ungültiger Übergabeanhang.");
                if(attachment.Unavailable!=null) {
                    if(attachment.File!=null || attachment.Eml ||
                        (attachment.Unavailable!="other" && attachment.Unavailable!="unavailable" && attachment.Unavailable!="limit" && attachment.Unavailable!="message"))
                        throw new InvalidDataException("Ungültiger Anhangshinweis.");
                    continue;
                }
                if(attachment.File==null || !Regex.IsMatch(attachment.File,@"^[0-9a-f]{32}\.bin$"))
                    throw new InvalidDataException("Ungültiger Übergabeanhang.");
                // Physical checks and the aggregate read budget belong to each attachment read.
                // A missing file must not discard the entire manifest.
            }
            return job;
        }
        internal static byte[] ReadAttachment(string folder,InvoiceJobAttachment attachment,long remaining) {
            CheckFolder(folder);
            string path=Path.Combine(folder,attachment.File);
            if((File.GetAttributes(path)&(FileAttributes.ReparsePoint|FileAttributes.Directory))!=0)
                throw new InvalidDataException("Unzulässiger Übergabeanhang.");
            long limit=Math.Min(remaining,attachment.Eml ? MailPolicy.MaxMessage : MailPolicy.MaxFile);
            using(var file=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                if(file.Length>limit || limit<0) throw new InvalidDataException("Die Anhänge überschreiten das Größenlimit.");
                byte[] bytes=new byte[(int)file.Length];
                for(int offset=0;offset<bytes.Length;) {
                    int count=file.Read(bytes,offset,bytes.Length-offset);
                    if(count==0) throw new InvalidDataException("Der Übergabeanhang wurde während des Lesens verändert.");
                    offset+=count;
                }
                if(file.ReadByte()!=-1) throw new InvalidDataException("Der Übergabeanhang wurde während des Lesens verändert.");
                return bytes;
            }
        }
        public static void Clean(string folder) {
            try {
                CheckFolder(folder);
                foreach(string file in Directory.GetFiles(folder)) {
                    string name=Path.GetFileName(file);
                    if(name=="job.json" || Regex.IsMatch(name,@"^[0-9a-f]{32}\.(bin|msg)$")) File.Delete(file);
                }
                Directory.Delete(folder,false);
            } catch { /* Files still locked are kept; no recursive deletion. */ }
        }
    }
}

