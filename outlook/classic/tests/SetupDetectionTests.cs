using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Security.Principal;
using System.Threading;

internal static class SetupDetectionTests {
    private static void Check(bool value,string label) {if(!value) throw new Exception(label);}
    private static string FakeOutlook(string root,string name,ushort machine) {
        string folder=Path.Combine(root,name);Directory.CreateDirectory(folder);
        string path=Path.Combine(folder,"OUTLOOK.EXE");
        byte[] bytes=new byte[134];
        using(var stream=new MemoryStream(bytes))
        using(var writer=new BinaryWriter(stream)) {
            writer.Write((ushort)0x5a4d);stream.Position=60;writer.Write(128);
            stream.Position=128;writer.Write(0x4550u);writer.Write(machine);
        }
        File.WriteAllBytes(path,bytes);return path;
    }
    private static ushort Resolve(MethodInfo method,params string[] candidates) {
        return (ushort)method.Invoke(null,new object[]{candidates});
    }
    private static void Reject(MethodInfo method,params string[] candidates) {
        try {Resolve(method,candidates);}
        catch(TargetInvocationException ex) {if(ex.InnerException is InvalidOperationException) return;throw;}
        throw new Exception("Expected detection failure");
    }
    // The setup mutex forces an error before any registration or file changes.
    private static void CheckNoninteractiveFailure(string setupPath) {
        string name;
        using(var identity=WindowsIdentity.GetCurrent())
            name=@"Global\BeeSchmiede-Viewer-Setup-"+identity.User.Value;
        using(var guard=new Mutex(false,name)) {
            Check(guard.WaitOne(0),"setup guard in use");
            try {
                foreach(string command in new[]{"--install","--remove-all"}) {
                    using(var child=Process.Start(new ProcessStartInfo(Path.GetFullPath(setupPath),command) {
                        UseShellExecute=false, CreateNoWindow=true
                    })) {
                        if(!child.WaitForExit(5000)) {
                            child.Kill();
                            child.WaitForExit();
                            throw new Exception(command+" did not return promptly");
                        }
                        Check(child.ExitCode==1,command+" should report failure without a dialog");
                    }
                }
            } finally {guard.ReleaseMutex();}
        }
    }
    private static int Main(string[] args) {
        string root=Path.Combine(Path.GetTempPath(),"outlook-machine-"+Guid.NewGuid().ToString("N"));
        try {
            var setup=Assembly.LoadFrom(args[0]).GetType("EInvoiceViewer.OutlookClassic.Setup",true);
            var method=setup.GetMethod("ResolveOutlookMachine",BindingFlags.Static|BindingFlags.NonPublic);
            string x86=FakeOutlook(root,"x86",0x14c),x64=FakeOutlook(root,"x64",0x8664),arm=FakeOutlook(root,"arm",0xaa64);
            string damaged=FakeOutlook(root,"damaged",0x14c);File.WriteAllBytes(damaged,new byte[]{0x4d});
            Check(Resolve(method,x86)==0x14c,"x86");
            Check(Resolve(method,x64)==0x8664,"x64");
            Check(Resolve(method,x86,x86)==0x14c,"same path repeated");
            Check(Resolve(method,Path.Combine(root,"missing","OUTLOOK.EXE"))==0,"missing");
            Reject(method,x86,x64);
            Reject(method,x86,FakeOutlook(root,"second32",0x14c));
            Reject(method,arm);
            Reject(method,damaged);
            CheckNoninteractiveFailure(args[0]);
            Console.WriteLine("8 Outlook architecture detection and 2 noninteractive setup checks passed.");
            return 0;
        } catch(Exception error) {Console.Error.WriteLine(error);return 1;}
        finally {if(Directory.Exists(root)) Directory.Delete(root,true);}
    }
}
