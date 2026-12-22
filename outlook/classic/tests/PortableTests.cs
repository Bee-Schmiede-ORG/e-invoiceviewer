using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using EInvoiceViewer.OutlookClassic;
internal static class PortableTests {
    private static ReleaseItem Row(string tag,bool draft=false,bool pre=false,string published="2026-01-01T10:00:00Z") {
        return new ReleaseItem {Tag=tag,Draft=draft,Prerelease=pre,Published=published};
    }
    private static void Assert(bool value,string label) {if(!value) throw new Exception(label);}
    private sealed class Fake : HttpMessageHandler {
        internal Func<HttpRequestMessage,CancellationToken,Task<HttpResponseMessage>> Respond;
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage req,CancellationToken ct) {return Respond(req,ct);}
    }
    private static HttpResponseMessage Reply(HttpStatusCode code,string data) {
        return new HttpResponseMessage(code) {Content=new StringContent(data)};
    }
    private static async Task Requests() {
        var fake=new Fake { Respond=(req,ct)=> {
            Assert(req.Method==HttpMethod.Get && req.RequestUri.Host=="api.github.com" &&
                req.RequestUri.AbsolutePath=="/repos/Bee-Schmiede-ORG/e-invoiceviewer/releases","fixed HTTPS endpoint");
            return Task.FromResult(Reply(HttpStatusCode.OK,"[{\"tag_name\":\"viewer-v2.0.0\",\"published_at\":\"2026-01-01T10:00:00Z\",\"prerelease\":false,\"draft\":false}]"));
        }};
        Assert((await ReleaseUpdates.Check(fake,TimeSpan.FromSeconds(2))).Version==new Version("2.0.0"),"JSON decode and selection");
        foreach(var code in new[]{(HttpStatusCode)429,HttpStatusCode.Forbidden,HttpStatusCode.BadGateway,HttpStatusCode.Redirect}) {
            try {
                await ReleaseUpdates.Check(new Fake {Respond=(req,ct)=>Task.FromResult(Reply(code,"[]"))},TimeSpan.FromSeconds(2));
                throw new Exception("HTTP error treated as success");
            } catch(IOException) {}
        }
        try {
            await ReleaseUpdates.Check(new Fake {Respond=(req,ct)=>throw new HttpRequestException("offline")},TimeSpan.FromSeconds(2));
            throw new Exception("offline treated as success");
        } catch(HttpRequestException) {}
        try {
            await ReleaseUpdates.Check(new Fake {Respond=async (req,ct)=>{await Task.Delay(1000,ct);return Reply(HttpStatusCode.OK,"[]");}},TimeSpan.FromMilliseconds(20));
            throw new Exception("timeout treated as success");
        } catch(OperationCanceledException) {}
        Console.WriteLine("7 mocked HTTP checks passed (success, rate limit, errors, redirect, offline, timeout)");
        var release=Row("viewer-v2.0.0");
        release.Version=new Version("2.0.0");
        var asset=ReleaseUpdates.AssetUri(release,false);
        Assert(asset.AbsolutePath=="/Bee-Schmiede-ORG/e-invoiceviewer/releases/download/viewer-v2.0.0/viewer-2.0.0-setup.exe","canonical product asset URL");
        int hops=0;
        using(var allowed=new HttpClient(new Fake {Respond=(req,ct)=>{
            if(++hops!=1) {
                Assert(req.RequestUri.Host=="release-assets.githubusercontent.com","known CDN");
                return Task.FromResult(Reply(HttpStatusCode.OK,"fixture"));
            }
            var redir=Reply(HttpStatusCode.Redirect,"");
            redir.Headers.Location=new Uri("https://release-assets.githubusercontent.com/fixture");
            return Task.FromResult(redir);
        }}))
        using(var response=await ReleaseUpdates.GetAssetAsync(allowed,asset,CancellationToken.None))
            Assert(response.IsSuccessStatusCode && hops==2,"permitted download hop");
        using(var blocked=new HttpClient(new Fake {Respond=(req,ct)=>{
            Assert(req.RequestUri.Host=="github.com","no request to unapproved host");
            var redir=Reply(HttpStatusCode.Redirect,"");
            redir.Headers.Location=new Uri("https://example.invalid/fixture");
            return Task.FromResult(redir);
        }})) {
            try { using(await ReleaseUpdates.GetAssetAsync(blocked,asset,CancellationToken.None)) {} }
            catch(IOException) { return; }
            throw new Exception("Unknown download origin accepted");
        }
    }
    private static void Main(string[] args) {
        ValidationReportTests.Run(args);
        HybridResultTests.Run();
        GermanInvoiceSmoke.Run();
        HybridSmoke.Run();
        WorkflowCoreTests.Run();
        var installed=new Version("1.2.0");
        var best=ReleaseUpdates.Best(new[]{Row("viewer-v1.9.9"),Row("viewer-v1.10.0"),Row("archiv-v99.0.0"),Row("viewer-v2.0.0",true),
            Row("viewer-v3.0.0",false,true),Row("viewer-v8.0.0",false,false,null),Row("viewer-v99.0.0-beta"),Row("viewer-v22.0.0\nblah"),
            Row("viewer-v00.2.3"),Row("viewer-v999999999999.0.1")},installed,null);
        Assert(best.Version==new Version("1.10.0"),"numeric comparison and filtering");
        Assert(best.Url=="https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.10.0","known download page");
        Assert(ReleaseUpdates.Best(new[]{Row("viewer-v1.2.0"),Row("viewer-v1.1.9")},installed,null)==null,"same/older");
        Assert(ReleaseUpdates.Best(Array.Empty<ReleaseItem>(),installed,null)==null,"empty list");
        Assert(ReleaseUpdates.Best(new[]{Row("viewer-v1.8.8")},installed,best)==best,"later page keeps best");
        Assert(!ReleaseUpdates.PlainNotes("\u202E"+new string('x',1000)).Contains("\u202E"),"plain bounded notes");
        Console.WriteLine("6 release selection checks passed (no network)");
        Requests().GetAwaiter().GetResult();
        UpdateTempTests.Run();
    }
}
