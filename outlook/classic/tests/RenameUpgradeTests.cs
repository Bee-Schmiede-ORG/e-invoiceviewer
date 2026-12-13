
using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;

internal static class RenameUpgradeTests {
    private const BindingFlags AnyStatic=BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static;
    private static Type TypeOf(Assembly a,string name) {return a.GetType("EInvoiceViewer.OutlookClassic."+name,true);}
    private static object Constant(Assembly a,string type,string field) {
        return TypeOf(a,type).GetField(field,AnyStatic).GetRawConstantValue();
    }
    private static void Check(bool ok,string message) {if(!ok) throw new InvalidOperationException(message);}
    private sealed class Feed : HttpMessageHandler {
        private readonly bool draft;
        internal Feed(bool draft) {this.draft=draft;}
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage req,CancellationToken cancel) {
            Check(req.RequestUri.AbsoluteUri=="https://api.github.com/repos/Bee-Schmiede-ORG/e-invoiceviewer/releases?per_page=30&page=1","release endpoint changed");
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) {
                Content=new StringContent("[{\"tag_name\":\"viewer-v1.5.1\",\"draft\":"+(draft?"true":"false")+
                    ",\"prerelease\":false,\"published_at\":\"2026-12-13T23:00:00Z\",\"body\":\"Belegvisier\"}]")
            });
        }
    }
    private static object ViaFeed(Type updates,bool draft) {
        var check=updates.GetMethod("Check",AnyStatic,null,new[]{typeof(HttpMessageHandler),typeof(TimeSpan)},null);
        object task=check.Invoke(null,new object[]{new Feed(draft),TimeSpan.FromSeconds(5)});
        return task.GetType().GetProperty("Result").GetValue(task,null);
    }
    private static int Main(string[] args) {
        Check(args.Length==4,"Usage: old-preview.exe new-preview.exe candidate-setup.exe manifest.sha256");
        AppDomain.CurrentDomain.AssemblyResolve+=delegate(object sender,ResolveEventArgs e) {
            if(e.RequestingAssembly==null) return null;
            var sibling=Path.Combine(Path.GetDirectoryName(e.RequestingAssembly.Location),new AssemblyName(e.Name).Name+".dll");
            return File.Exists(sibling) ? Assembly.LoadFrom(sibling) : null;
        };
        var oldApp=Assembly.LoadFile(Path.GetFullPath(args[0]));
        var newApp=Assembly.LoadFile(Path.GetFullPath(args[1]));
        Check((string)Constant(oldApp,"ProductInfo","Version")=="1.5.0","expected published 1.5.0 binary");
        Check((string)Constant(newApp,"ProductInfo","Title")=="Belegvisier","candidate branding");
        Check((string)Constant(newApp,"ProductInfo","Version")=="1.5.1","candidate version");
        foreach(var name in new[]{"Clsid","ProgId","Settings","Repository"})
            Check(Equals(Constant(oldApp,"ProductInfo",name),Constant(newApp,"ProductInfo",name)),name+" changed");
        Check(Equals(Constant(oldApp,"ViewerForm","StorageKey"),Constant(newApp,"ViewerForm","StorageKey")),"storage settings path changed");
        Check(Equals(Constant(oldApp,"OutlookCheckStatus","Marker"),Constant(newApp,"OutlookCheckStatus","Marker")),"historical mail dedup marker changed");
        var oldUpdates=TypeOf(oldApp,"ReleaseUpdates");
        Check(ViaFeed(oldUpdates,true)==null,"published 1.5.0 updater offered a draft");
        var selected=ViaFeed(oldUpdates,false);
        Check(selected!=null,"published 1.5.0 updater did not offer compatible synthetic feed");
        var asset=oldUpdates.GetMethod("AssetUri",AnyStatic);
        const string prefix="https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/download/viewer-v1.5.1/";
        Check(((Uri)asset.Invoke(null,new[]{selected,(object)false})).AbsoluteUri==prefix+Path.GetFileName(args[2]),"installer endpoint changed");
        Check(((Uri)asset.Invoke(null,new[]{selected,(object)true})).AbsoluteUri==prefix+Path.GetFileName(args[3]),"checksum endpoint changed");
        var extract=oldUpdates.GetMethod("ExtractSha256",AnyStatic);
        var checksum=oldUpdates.GetMethod("ComputeSha256",AnyStatic);
        Check(Equals(extract.Invoke(null,new[]{File.ReadAllText(args[3])}),checksum.Invoke(null,new[]{args[2]})),"old updater cannot verify exact new setup");
        Console.WriteLine("Published 1.5.0 updater: synthetic feed accepts candidate with unchanged asset paths, skips draft and verifies exact local setup. COM/settings constants unchanged.");
        return 0;
    }
}

