using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace EInvoiceViewer.OutlookClassic {
    [DataContract]
    internal sealed class ReleaseAsset {
        [DataMember(Name="name")] public string Name {get;set;}
        [DataMember(Name="browser_download_url")] public string DownloadUrl {get;set;}
    }
    [DataContract]
    internal sealed class ReleaseItem {
        [DataMember(Name="tag_name")] public string Tag {get;set;}
        [DataMember(Name="draft")] public bool Draft {get;set;}
        [DataMember(Name="prerelease")] public bool Prerelease {get;set;}
        [DataMember(Name="published_at")] public string Published {get;set;}
        [DataMember(Name="body")] public string Notes {get;set;}
        [DataMember(Name="assets")] public ReleaseAsset[] Assets {get;set;}
        public Version Version;
        public string Url {get {return "https://github.com/"+ProductInfo.Repository+"/releases/tag/"+Tag;}}
    }
    internal static class ReleaseUpdates {
        private const int PageSize=30, PageLimit=3, ResponseLimit=2*1024*1024;
        private static readonly Regex TagPattern=new Regex(@"\Aviewer-v(0|[1-9][0-9]{0,8})\.(0|[1-9][0-9]{0,8})\.(0|[1-9][0-9]{0,8})\z",RegexOptions.CultureInvariant);
        internal static ReleaseItem Best(ReleaseItem[] releases,Version installed,ReleaseItem best) {
            foreach(ReleaseItem r in releases) {
                if(r==null || r.Draft || r.Prerelease || String.IsNullOrWhiteSpace(r.Published) ||
                    r.Tag==null || !TagPattern.IsMatch(r.Tag)) continue;
                Version candidate;
                if(!Version.TryParse(r.Tag.Substring(8),out candidate) || candidate<=installed ||
                    (best!=null && candidate<=best.Version)) continue;
                r.Version=candidate;best=r;
            }
            return best;
        }
        internal static string PlainNotes(string raw) {
            if(String.IsNullOrWhiteSpace(raw)) return "Keine Versionshinweise hinterlegt.";
            string limited=raw.Length>600 ? raw.Substring(0,600)+"…" : raw;
            return Regex.Replace(limited,@"[\p{Cf}\p{Cc}-[\n\r\t]]","");
        }
        internal static Task<ReleaseItem> Check() {
            return Check(new HttpClientHandler {AllowAutoRedirect=false,UseCookies=false}, TimeSpan.FromSeconds(12));
        }
        internal static async Task<ReleaseItem> Check(HttpMessageHandler handler,TimeSpan timeout) {
            using(var http=new HttpClient(handler))
            using(var cancel=new CancellationTokenSource(timeout)) {
                http.DefaultRequestHeaders.UserAgent.ParseAdd("BeeSchmiede-EInvoiceViewer/"+ProductInfo.Version);
                http.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
                Version current=new Version(ProductInfo.Version);
                ReleaseItem best=null;
                for(int page=1;page<=PageLimit;page++) {
                    var url="https://api.github.com/repos/"+ProductInfo.Repository+"/releases?per_page="+PageSize+"&page="+page;
                    using(var response=await http.GetAsync(url,HttpCompletionOption.ResponseHeadersRead,cancel.Token).ConfigureAwait(false)) {
                        if(response.StatusCode==HttpStatusCode.Forbidden || (int)response.StatusCode==429)
                            throw new IOException("GitHub hat die Abfragen begrenzt. Bitte später erneut versuchen.");
                        if(!response.IsSuccessStatusCode) throw new IOException("GitHub antwortete mit HTTP "+(int)response.StatusCode+".");
                        using(var source=await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                        using(var data=new MemoryStream()) {
                            byte[] buf=new byte[8192];
                            int n;
                            while((n=await source.ReadAsync(buf,0,buf.Length,cancel.Token).ConfigureAwait(false))>0) {
                                if(data.Length+n>ResponseLimit) throw new IOException("Antwort überschreitet das Größenlimit.");
                                data.Write(buf,0,n);
                            }
                            data.Position=0;
                            var rows=(ReleaseItem[])new DataContractJsonSerializer(typeof(ReleaseItem[])).ReadObject(data);
                            if(rows==null) throw new IOException("Ungültige Release-Antwort.");
                            best=Best(rows,current,best);
                            if(rows.Length<PageSize) break;
                        }
                    }
                }
                return best;
            }
        }
        internal static async Task<string> DownloadVerifiedSetupAsync(ReleaseItem release,CancellationToken token=default(CancellationToken)) {
            string exeName="viewer-"+(release==null ? null : release.Version)+"-setup.exe";
            var exeUrl=AssetUri(release,false);
            var shaUrl=AssetUri(release,true);
            string folder=Path.Combine(Path.GetTempPath(),"BeeSchmiedeUpdate-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            string exePath=Path.Combine(folder,exeName);
            try {
                using(var http=new HttpClient(new HttpClientHandler {AllowAutoRedirect=false,UseCookies=false}))
                using(var cancel=CancellationTokenSource.CreateLinkedTokenSource(token)) {
                    cancel.CancelAfter(TimeSpan.FromMinutes(3));
                    http.DefaultRequestHeaders.UserAgent.ParseAdd("BeeSchmiede-EInvoiceViewer/"+ProductInfo.Version);
                    string shaText=await DownloadTextAsync(http,shaUrl,4096,cancel.Token).ConfigureAwait(false);
                    string expected=ExtractSha256(shaText);
                    if(expected==null) throw new IOException("Die SHA-256-Prüfsumme des Updates fehlt oder ist ungültig.");
                    await DownloadFileAsync(http,exeUrl,exePath,100*1024*1024,cancel.Token).ConfigureAwait(false);
                    if(!String.Equals(ComputeSha256(exePath),expected,StringComparison.OrdinalIgnoreCase))
                        throw new IOException("Die SHA-256-Prüfsumme des heruntergeladenen Updates stimmt nicht überein.");
                }
                return exePath;
            } catch {
                CleanupDownload(exePath);
                throw;
            }
        }
        private static string OwnedUpdateFolder(string setupPath) {
            if(String.IsNullOrEmpty(setupPath)) return null;
            string folder=Path.GetDirectoryName(setupPath);
            if(String.IsNullOrEmpty(folder) ||
               !Regex.IsMatch(Path.GetFileName(folder),@"\ABeeSchmiedeUpdate-[0-9a-f]{32}\z") ||
               !Regex.IsMatch(Path.GetFileName(setupPath),@"\Aviewer-[0-9]+\.[0-9]+\.[0-9]+-setup\.exe\z") ||
               !String.Equals(folder,Path.GetFullPath(Path.Combine(Path.GetTempPath(),Path.GetFileName(folder))),
                   StringComparison.OrdinalIgnoreCase)) return null;
            return folder;
        }
        internal static void CleanupDownload(string setupPath) {
            string folder=OwnedUpdateFolder(setupPath);
            if(folder==null) return;
            try {
                if((File.GetAttributes(folder)&FileAttributes.ReparsePoint)!=0) return;
                if(File.Exists(setupPath) && (File.GetAttributes(setupPath)&FileAttributes.ReparsePoint)!=0) return;
                File.Delete(setupPath);
                Directory.Delete(folder,false);
            } catch(IOException) {} catch(UnauthorizedAccessException) {}
        }
        internal static string SetupHandoffScript(string setupPath) {
            string folder=OwnedUpdateFolder(setupPath);
            if(folder==null) throw new ArgumentException("Ungültiger lokaler Updatepfad.");
            // The child owns the just-downloaded installer once launched. Wait until it is no longer
            // in use, and never recurse or follow a reparse point.
            return "$ErrorActionPreference='Stop'; $p='"+setupPath.Replace("'","''")+"'; $folder='"+folder.Replace("'","''")+"'; "+
                "try { $end=(Get-Date).AddMinutes(10); "+
                "while((Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) -and (Get-Date) -lt $end){ Start-Sleep -Seconds 1 }; "+
                "if(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue){ exit 2 }; Start-Process -FilePath $p -Wait } "+
                "finally { try { "+
                "if (([IO.File]::GetAttributes($folder) -band [IO.FileAttributes]::ReparsePoint) -eq 0 -and "+
                "(![IO.File]::Exists($p) -or ([IO.File]::GetAttributes($p) -band [IO.FileAttributes]::ReparsePoint) -eq 0)) { "+
                "[IO.File]::Delete($p); [IO.Directory]::Delete($folder,$false) } } catch {} }";
        }
        internal static Uri AssetUri(ReleaseItem release,bool checksum) {
            if(release==null || release.Version==null || release.Tag==null || !TagPattern.IsMatch(release.Tag) ||
               release.Tag!="viewer-v"+release.Version || release.Draft || release.Prerelease || String.IsNullOrWhiteSpace(release.Published))
                throw new ArgumentException("Ungültige Release-Angaben.");
            return new Uri("https://github.com/"+ProductInfo.Repository+"/releases/download/"+release.Tag+
                "/viewer-"+release.Version+"-setup.exe"+(checksum ? ".sha256" : ""));
        }
        internal static async Task<HttpResponseMessage> GetAssetAsync(HttpClient client,Uri url,CancellationToken token) {
            for(int hop=0;hop<=3;hop++) {
                var response=await client.GetAsync(url,HttpCompletionOption.ResponseHeadersRead,token).ConfigureAwait(false);
                var code=(int)response.StatusCode;
                if(code!=301 && code!=302 && code!=303 && code!=307 && code!=308) return response;
                using(response) {
                    var redirect=response.Headers.Location;
                    if(hop==3 || redirect==null || !redirect.IsAbsoluteUri || redirect.Scheme!=Uri.UriSchemeHttps ||
                        !redirect.IsDefaultPort || redirect.UserInfo.Length!=0 || redirect.Fragment.Length!=0 ||
                        (redirect.Host!="release-assets.githubusercontent.com" && redirect.Host!="objects.githubusercontent.com"))
                        throw new IOException("Nicht zugelassene Weiterleitung beim Update-Download.");
                    url=redirect;
                }
            }
            throw new IOException("Zu viele Weiterleitungen beim Update-Download.");
        }
        private static string ExtractSha256(string content) {
            if(String.IsNullOrWhiteSpace(content)) return null;
            var match=Regex.Match(content.Trim(),@"\A([0-9a-fA-F]{64})(?:\s|$)");
            return match.Success ? match.Groups[1].Value.ToLowerInvariant() : null;
        }
        private static string ComputeSha256(string path) {
            using(var sha=SHA256.Create())
            using(var stream=File.OpenRead(path)) {
                return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-","").ToLowerInvariant();
            }
        }
        private static async Task<string> DownloadTextAsync(HttpClient http,Uri url,int maxBytes,CancellationToken token) {
            using(var response=await GetAssetAsync(http,url,token).ConfigureAwait(false)) {
                if(!response.IsSuccessStatusCode) throw new IOException("Update-Prüfsumme konnte nicht geladen werden (HTTP "+(int)response.StatusCode+").");
                using(var source=await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                using(var data=new MemoryStream()) {
                    byte[] buf=new byte[4096];
                    int n;
                    while((n=await source.ReadAsync(buf,0,buf.Length,token).ConfigureAwait(false))>0) {
                        if(data.Length+n>maxBytes) throw new IOException("Prüfsummendatei ist zu groß.");
                        data.Write(buf,0,n);
                    }
                    return Encoding.ASCII.GetString(data.ToArray());
                }
            }
        }
        private static async Task DownloadFileAsync(HttpClient http,Uri url,string destination,long maxBytes,CancellationToken token) {
            using(var response=await GetAssetAsync(http,url,token).ConfigureAwait(false)) {
                if(!response.IsSuccessStatusCode) throw new IOException("Update-Setup konnte nicht geladen werden (HTTP "+(int)response.StatusCode+").");
                using(var source=await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                using(var target=new FileStream(destination,FileMode.CreateNew,FileAccess.Write,FileShare.None)) {
                    byte[] buf=new byte[32768];
                    long total=0;
                    int n;
                    while((n=await source.ReadAsync(buf,0,buf.Length,token).ConfigureAwait(false))>0) {
                        total+=n;
                        if(total>maxBytes) throw new IOException("Update-Datei überschreitet das Größenlimit.");
                        await target.WriteAsync(buf,0,n,token).ConfigureAwait(false);
                    }
                }
            }
        }
    }
}
