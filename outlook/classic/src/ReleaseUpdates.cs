using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace EInvoiceViewer.OutlookClassic {
    [DataContract]
    internal sealed class ReleaseItem {
        [DataMember(Name="tag_name")] public string Tag {get;set;}
        [DataMember(Name="draft")] public bool Draft {get;set;}
        [DataMember(Name="prerelease")] public bool Prerelease {get;set;}
        [DataMember(Name="published_at")] public string Published {get;set;}
        [DataMember(Name="body")] public string Notes {get;set;}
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
    }
}
