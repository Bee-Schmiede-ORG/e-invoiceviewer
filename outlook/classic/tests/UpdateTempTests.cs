using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using EInvoiceViewer.OutlookClassic;

internal static class UpdateTempTests {
    private static void Assert(bool value,string label) {if(!value) throw new Exception(label);}
    private static string Fixture() {
        string folder=Path.Combine(Path.GetTempPath(),"BeeSchmiedeUpdate-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        string file=Path.Combine(folder,"viewer-2.0.0-setup.exe");
        File.WriteAllText(file,"not an executable");
        return file;
    }
    private static void RemoveFixture(string file) {
        File.Delete(file);
        Directory.Delete(Path.GetDirectoryName(file),false);
    }
    internal static void Run() {
        string setup=Fixture(),folder=Path.GetDirectoryName(setup);
        string foreign=Path.Combine(folder,"fremd.txt");
        File.WriteAllText(foreign,"behalten");
        ReleaseUpdates.CleanupDownload(foreign);
        Assert(File.Exists(foreign),"cleanup must refuse a non-setup filename");
        ReleaseUpdates.CleanupDownload(setup);
        Assert(!File.Exists(setup) && File.ReadAllText(foreign)=="behalten","cleanup must preserve unrelated contents");
        RemoveFixture(foreign);
        setup=Fixture();
        ReleaseUpdates.CleanupDownload(setup);
        Assert(!Directory.Exists(Path.GetDirectoryName(setup)),"own empty folder removed");
        if(Environment.OSVersion.Platform==PlatformID.Win32NT) {
            Handoff(0,"function Get-Process { param($Name,$ErrorAction) }; "+
                "function Start-Process { param($FilePath,[switch]$Wait) if(!$Wait -or ![IO.File]::Exists($FilePath)){throw 'Installer missing during handoff'} }; ");
            Handoff(2,"function Get-Process { param($Name,$ErrorAction) 'OUTLOOK' }; "+
                "$script:called=0; function Get-Date { if($script:called++ -eq 0){[DateTime]::new(2026,1,1)}else{[DateTime]::new(2026,1,2)} }; "+
                "function Start-Process { throw 'Timeout must not start setup' }; ");
            Handoff(1,"function Get-Process { param($Name,$ErrorAction) }; "+
                "function Start-Process { throw 'Synthetic launch error' }; ");
        }
        Console.WriteLine("update temp cleanup: owned/foreign files, handoff, timeout and start failure");
    }
    private static void Handoff(int expectedExit,string prefix) {
        string setup=Fixture();
        string command=Convert.ToBase64String(Encoding.Unicode.GetBytes(prefix+ReleaseUpdates.SetupHandoffScript(setup)));
        using(var worker=Process.Start(new ProcessStartInfo {
            FileName=Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe"),
            Arguments="-NoProfile -NonInteractive -EncodedCommand "+command,UseShellExecute=false,CreateNoWindow=true
        })) {
            Assert(worker.WaitForExit(15000),"handoff must terminate");
            Assert(worker.ExitCode==expectedExit,"handoff expected exit "+expectedExit+" got "+worker.ExitCode);
        }
        Assert(!Directory.Exists(Path.GetDirectoryName(setup)),"handoff left the owned update folder");
    }
}
