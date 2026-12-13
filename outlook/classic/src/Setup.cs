using System;
using System.Diagnostics;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle(EInvoiceViewer.OutlookClassic.ProductInfo.Title+" Setup")]
[assembly: AssemblyVersion(EInvoiceViewer.OutlookClassic.ProductInfo.Version+".0")]
[assembly: AssemblyProduct(EInvoiceViewer.OutlookClassic.ProductInfo.Title)]
[assembly: AssemblyCompany(EInvoiceViewer.OutlookClassic.ProductInfo.Publisher)]
[assembly: AssemblyDescription(EInvoiceViewer.OutlookClassic.ProductInfo.Description)]
[assembly: AssemblyFileVersion(EInvoiceViewer.OutlookClassic.ProductInfo.Version+".0")]

namespace EInvoiceViewer.OutlookClassic {
    internal static class Setup {
        private const string ClassName="EInvoiceViewer.OutlookClassic.Addin";
        private const string Dll="EInvoiceViewer.Outlook.dll";
        private const string OutlookKeys=@"Software\Microsoft\Office\Outlook\Addins\";
        private static string Root {get {return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"BeeSchmiede","EInvoiceViewer","Versions");}}
        private static readonly RegistryView View=Environment.Is64BitProcess?RegistryView.Registry64:RegistryView.Registry32;
        [STAThread] private static int Main(string[] args) {
            if(args.Length>0 && args[0]!="--manage") {
                try {
                    switch(args[0]) {
                        case "--probe":
                            var detected=FindClassic();
                            if(detected==null) return 2;
                            if(args.Length==2) File.WriteAllText(args[1],detected.ToString(),System.Text.Encoding.ASCII);
                            return detected.Machine==0x8664 ? 64 : 32;
                        case "--install": Change("install",false);return 0;
                        case "--remove-all": WithSetupLock(RemoveAll);return 0;
                        case "--verify-validation": return VerifyValidation() ? 0 : 1;
                        default: return 1;
                    }
                } catch(Exception error) {
                    Diagnostics.Write("installer command failed",error);
                    if(args[0]!="--probe" && args[0]!="--verify-validation") MessageBox.Show(error.Message,"Outlook-Einrichtung",MessageBoxButtons.OK,MessageBoxIcon.Error);
                    return 1;
                }
            }
            Application.EnableVisualStyles();
            using(var form=new Form {Text=ProductInfo.Title+" – Einrichtung",Width=640,Height=245}) {
                WindowBranding.Apply(form);
                var panel=new FlowLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(12)};
                panel.Controls.Add(new Label {Text="Version "+ProductInfo.Version+" („"+
                    (Environment.Is64BitProcess?"64":"32")+" Bit“ muss zu Outlook Classic passen)."+
                    "\n"+DetectionSummary()+"\nOutlook vor Installation, Rückfall oder Entfernung vollständig schließen.",AutoSize=true,MaximumSize=new System.Drawing.Size(590,0)});
                if(args.Length==0) AddButton(panel,"Installieren / aktualisieren",()=>Change("install"));
                AddButton(panel,"Vorherige Version wiederherstellen",()=>Change("rollback"));
                AddButton(panel,"Integration entfernen",()=>Change("remove"));
                AddButton(panel,"Diagnose anzeigen",()=> {
                    using(var log=new Form {Text="Outlook-Diagnose",Width=750,Height=480}) {
                        log.Controls.Add(new TextBox {Dock=DockStyle.Fill,Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Both,
                            Text=File.Exists(Diagnostics.LogPath)?File.ReadAllText(Diagnostics.LogPath):"Noch kein Outlook-Diagnoseprotokoll."});
                        log.ShowDialog(form);
                    }
                });
                form.Controls.Add(panel);Application.Run(form);
            }
            return 0;
        }
        private static void AddButton(FlowLayoutPanel panel,string title,Action action) {
            var button=new Button {Text=title,AutoSize=true};
            button.Click+=delegate {try {action();} catch(Exception e) {
                Diagnostics.Write("setup failed",e); MessageBox.Show(e.Message,"Outlook-Einrichtung");
            }};panel.Controls.Add(button);
        }
        // Inspect the actual installed executable, not Windows or registry-view bitness.
        internal static ushort ReadOutlookMachine(string path) {
            using(var file=new BinaryReader(File.Open(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))) {
                if(file.BaseStream.Length<64 || file.ReadUInt16()!=0x5a4d) return 0;
                file.BaseStream.Position=60;int offset=file.ReadInt32();
                if(offset<64 || offset>file.BaseStream.Length-6) return 0;
                file.BaseStream.Position=offset;
                return file.ReadUInt32()==0x4550 ? file.ReadUInt16() : (ushort)0;
            }
        }
        internal static ushort ResolveOutlookMachine(IEnumerable<string> candidates) {
            var path=ResolveOutlookPath(candidates);
            return path==null ? (ushort)0 : ReadOutlookMachine(path);
        }
        internal static string ResolveOutlookPath(IEnumerable<string> candidates) {
            string found=null;
            var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(string candidate in candidates) {
                if(String.IsNullOrWhiteSpace(candidate)) continue;
                string path=Environment.ExpandEnvironmentVariables(candidate.Trim().Trim('"'));
                if(!Path.IsPathRooted(path) || path.StartsWith(@"\\",StringComparison.Ordinal) ||
                   !String.Equals(Path.GetFileName(path),"OUTLOOK.EXE",StringComparison.OrdinalIgnoreCase)) continue;
                path=Path.GetFullPath(path);
                if(!seen.Add(path) || !File.Exists(path)) continue;
                ushort machine=ReadOutlookMachine(path);
                if(machine==0) throw new InvalidOperationException("Eine gefundene Outlook-Datei ist beschädigt oder kein gültiges Windows-Programm.");
                if(machine!=0x8664 && machine!=0x14c)
                    throw new InvalidOperationException("Die gefundene Outlook-Architektur wird nicht unterstützt (nur x86 und x64).");
                if(found!=null)
                    throw new InvalidOperationException("Mehrere Classic-Outlook-Installationen gefunden. Eine eindeutige Auswahl ist nicht möglich.");
                found=path;
            }
            return found;
        }
        internal sealed class DetectedOutlook {
            internal readonly string Path;
            internal readonly ushort Machine;
            internal readonly string Version;
            internal DetectedOutlook(string path) {
                Path=path;Machine=ReadOutlookMachine(path);
                var version=FileVersionInfo.GetVersionInfo(path);
                Version=version.FileMajorPart>0
                    ? version.FileMajorPart+"."+version.FileMinorPart+"."+version.FileBuildPart+"."+version.FilePrivatePart
                    : "Build nicht ermittelbar";
            }
            public override string ToString() {
                return "Outlook Classic "+Version+" ("+(Machine==0x8664?"64":"32")+" Bit)";
            }
        }
        private static void AddUnder(List<string> paths,string folder,string relative) {
            if(!String.IsNullOrWhiteSpace(folder))
                paths.Add(Path.Combine(Environment.ExpandEnvironmentVariables(folder.Trim().Trim('"')),relative));
        }
        internal static DetectedOutlook FindClassic() {
            var registered=new List<string>();
            var fallback=new List<string>();
            var views=Environment.Is64BitOperatingSystem ?
                new[]{RegistryView.Registry32,RegistryView.Registry64} : new[]{RegistryView.Registry32};
            foreach(var hive in new[]{RegistryHive.LocalMachine,RegistryHive.CurrentUser})
            foreach(var view in views) {
                using(var root=RegistryKey.OpenBaseKey(hive,view)) {
                    using(var app=root.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"))
                        if(app!=null) registered.Add(Convert.ToString(app.GetValue("")));
                    // App Paths is preferred. Older MSI / Click-to-Run installations may need a fallback.
                    foreach(string version in new[]{"16.0","15.0"})
                    using(var install=root.OpenSubKey(@"Software\Microsoft\Office\"+version+@"\Outlook\InstallRoot"))
                        if(install!=null) AddUnder(fallback,Convert.ToString(install.GetValue("Path")),"OUTLOOK.EXE");
                    using(var c2r=root.OpenSubKey(@"Software\Microsoft\Office\ClickToRun\Configuration")) {
                        if(c2r!=null) {
                            string path=Convert.ToString(c2r.GetValue("InstallationPath"));
                            AddUnder(fallback,path,@"root\Office16\OUTLOOK.EXE");
                            AddUnder(fallback,path,@"Office16\OUTLOOK.EXE");
                        }
                    }
                }
            }
            string candidate=ResolveOutlookPath(registered) ?? ResolveOutlookPath(fallback);
            return candidate==null ? null : new DetectedOutlook(candidate);
        }
        private static string DetectionSummary() {
            try {
                var outlook=FindClassic();
                return outlook==null ? "Outlook Classic wurde nicht gefunden." : "Erkannt: "+outlook+".";
            } catch(InvalidOperationException e) {return e.Message;}
              catch(Exception e) {Diagnostics.Write("outlook detection failed",e);return "Outlook Classic konnte nicht geprüft werden.";}
        }
        private static void CheckPrerequisites(string source) {
            var outlook=FindClassic();
            if(outlook==null)
                throw new InvalidOperationException("Outlook Classic (x86 oder x64) wurde nicht gefunden. Neues Outlook wird nicht unterstützt.");
            if((outlook.Machine==0x8664)!=Environment.Is64BitProcess)
                throw new InvalidOperationException("Dieses Paket passt nicht zu "+outlook+".");
            using(var net=Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full")) {
                if(net==null || Convert.ToInt32(net.GetValue("Release",0))<528040)
                    throw new InvalidOperationException(".NET Framework 4.8 oder höher ist erforderlich.");
            }
            const string runtimeKey=@"Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}";
            bool evergreen=false;
            foreach(var hive in new[]{RegistryHive.CurrentUser,RegistryHive.LocalMachine})
            foreach(var view in Views())
                using(var root=RegistryKey.OpenBaseKey(hive,view))
                using(var edge=root.OpenSubKey(runtimeKey)) {
                    Version version;
                    if(edge!=null && Version.TryParse(Convert.ToString(edge.GetValue("pv")),out version) &&
                       version>new Version(0,0,0,0)) evergreen=true;
                }
            if(!evergreen) throw new InvalidOperationException("Microsoft Edge WebView2 Runtime fehlt. Das Offline-Setup lädt sie nicht nach.");
            try {
                var api=Assembly.LoadFrom(Path.Combine(source,"Microsoft.Web.WebView2.Core.dll"))
                    .GetType("Microsoft.Web.WebView2.Core.CoreWebView2Environment",true)
                    .GetMethod("GetAvailableBrowserVersionString",new[]{typeof(string)});
                if(api==null || String.IsNullOrWhiteSpace(Convert.ToString(api.Invoke(null,new object[]{null}))))
                    throw new InvalidOperationException();
            } catch {throw new InvalidOperationException("Microsoft Edge WebView2 Runtime fehlt oder ist nicht verfügbar.");}
        }
        private static string FolderName(string path) {
            string full=Path.GetFullPath(path);
            if(!String.Equals(Path.GetDirectoryName(full),Path.GetFullPath(Root),StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Installationsordner liegt außerhalb des Viewer-Verzeichnisses.");
            return full;
        }
        private static string Stage(string source) {
            Directory.CreateDirectory(Root);
            if((File.GetAttributes(Root)&FileAttributes.ReparsePoint)!=0)
                throw new InvalidOperationException("Der Viewer-Installationsordner darf kein Verzeichnislink sein.");
            string target=Path.Combine(Root,ProductInfo.Version+"-"+(Environment.Is64BitProcess?"x64":"x86")+"-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(target);
            foreach(string item in Directory.GetFiles(source)) {
                string name=Path.GetFileName(item);
                if(name.EndsWith(".dll",StringComparison.OrdinalIgnoreCase) || name=="OutlookPreview.exe" ||
                   name=="OutlookSetup.exe" || name.EndsWith(".config",StringComparison.OrdinalIgnoreCase) ||
                   name.EndsWith(".txt",StringComparison.OrdinalIgnoreCase) || name.EndsWith(".md",StringComparison.OrdinalIgnoreCase) ||
                   name=="WEBVIEW2-ORIGIN.json") File.Copy(item,Path.Combine(target,name),false);
            }
            foreach(string relative in new[]{@"shared\assets\assofattura.xsl",@"licenses\AssoInvoice-LICENSE.pdf",
                @"licenses\assosoftware-provenance.json",@"licenses\PdfPig-Apache-2.0.txt",@"licenses\Dotnet-MIT.txt",
                @"licenses\Temurin-NOTICE.txt",@"licenses\Temurin-GPLv2-CE.txt",@"licenses\veraPDF-MPL-2.0.txt",
                @"validators\HybridXmlCheck.java"}) {
                string to=Path.Combine(target,relative);
                Directory.CreateDirectory(Path.GetDirectoryName(to));File.Copy(Path.Combine(source,relative),to,false);
            }
            return target;
        }
        private static void Register(RegistryKey root,string path) {
            path=FolderName(path);
            string dll=Path.Combine(path,Dll);
            if((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0 || !File.Exists(dll) ||
               (File.GetAttributes(dll)&FileAttributes.ReparsePoint)!=0 || !File.Exists(Path.Combine(path,"OutlookPreview.exe")))
                throw new InvalidOperationException("Die ausgewählte Paketkopie ist nicht vollständig.");
            string cls=@"Software\Classes\CLSID\{"+ProductInfo.Clsid+"}";
            using(var key=root.CreateSubKey(cls+@"\ProgId")) key.SetValue("",ProductInfo.ProgId);
            using(var key=root.CreateSubKey(@"Software\Classes\"+ProductInfo.ProgId+@"\CLSID")) key.SetValue("","{"+ProductInfo.Clsid+"}");
            using(var key=root.CreateSubKey(cls+@"\InprocServer32")) {
                key.SetValue("","mscoree.dll");key.SetValue("ThreadingModel","Both");key.SetValue("Class",ClassName);
                key.SetValue("Assembly",AssemblyName.GetAssemblyName(dll).FullName);key.SetValue("RuntimeVersion","v4.0.30319");
                key.SetValue("CodeBase",new Uri(dll).AbsoluteUri);
            }
            using(var key=root.CreateSubKey(OutlookKeys+ProductInfo.ProgId)) {
                key.SetValue("FriendlyName",ProductInfo.Title);key.SetValue("Description","E-Rechnungen lokal anzeigen und drucken");
                key.SetValue("LoadBehavior",3,RegistryValueKind.DWord);
            }
        }
        private static void Unregister(RegistryKey root) {
            root.DeleteSubKeyTree(OutlookKeys+ProductInfo.ProgId,false);
            root.DeleteSubKeyTree(@"Software\Classes\"+ProductInfo.ProgId,false);
            root.DeleteSubKeyTree(@"Software\Classes\CLSID\{"+ProductInfo.Clsid+"}",false);
        }
        private static RegistryView[] Views() {
            return Environment.Is64BitOperatingSystem ? new[]{RegistryView.Registry32,RegistryView.Registry64} : new[]{RegistryView.Registry32};
        }
        private static void RemoveAll() {
            if(Process.GetProcessesByName("OUTLOOK").Length>0) throw new InvalidOperationException("Bitte Outlook zuerst vollständig schließen.");
            foreach(var view in Views()) using(var root=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view)) {
                Unregister(root);
                using(var state=root.OpenSubKey(ProductInfo.Settings+@"\Installation"+(view==RegistryView.Registry64?"64":"32"),true)) {
                    if(state!=null) {state.DeleteValue("Current",false);state.DeleteValue("Previous",false);state.DeleteValue("Previous2",false);}
                }
            }
        }
        private static bool VerifyValidation() {
            string root=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"BeeSchmiede","EInvoiceViewer",ProductInfo.ValidationFolderName);
            var expected=new Dictionary<string,string> {
                {"validator-1.6.3-standalone.jar","799e64befca97d4080e03608c80b85dd5a5ecc5f4ae4f35d1116ec2855b9a7c9"},
                {"cli-1.30.4.jar","61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac"},
                {@"XRechnung\scenarios.xml","3e8161a39dfaa6aea4d990b279aab848be4f4c6169e820f354a159bda7693fb0"},
                {@"Factur-X\ZUGFeRD_2.5.2_DE.zip","4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e"}
            };
            using(var sha=SHA256.Create())
            foreach(var part in expected)
                using(var file=File.OpenRead(Path.Combine(root,part.Key)))
                    if(!String.Equals(BitConverter.ToString(sha.ComputeHash(file)).Replace("-",""),part.Value,StringComparison.OrdinalIgnoreCase))
                        return false;
            string java=Path.Combine(root,@"jre-21\bin\java.exe");
            string release=Path.Combine(root,@"jre-21\release");
            return File.Exists(java) && File.Exists(release) && new FileInfo(release).Length<8192 &&
                File.ReadAllText(release).Contains("JAVA_VERSION=\"21.");
        }
        private static void WithSetupLock(Action action) {
            string name;
            using(var identity=WindowsIdentity.GetCurrent()) name=@"Global\BeeSchmiede-Viewer-Setup-"+identity.User.Value;
            using(var mutex=new Mutex(false,name)) {
                bool acquired;
                try { acquired=mutex.WaitOne(0); }
                catch(AbandonedMutexException) { acquired=true; }
                if(!acquired) throw new InvalidOperationException("Eine andere Viewer-Einrichtung läuft bereits.");
                try { action(); } finally { mutex.ReleaseMutex(); }
            }
        }
        private static void Change(string mode,bool notify=true) {
            WithSetupLock(()=>ChangeLocked(mode,notify));
        }
        private static void ChangeLocked(string mode,bool notify) {
            if(Process.GetProcessesByName("OUTLOOK").Length>0) throw new InvalidOperationException("Bitte Outlook zuerst vollständig schließen.");
            using(var root=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,View))
            using(var state=root.CreateSubKey(ProductInfo.Settings+@"\Installation"+(Environment.Is64BitProcess?"64":"32"))) {
                string current=Convert.ToString(state.GetValue("Current","")),
                    previous=Convert.ToString(state.GetValue("Previous","")),
                    previous2=Convert.ToString(state.GetValue("Previous2",""));
                if(mode=="remove") {
                    Unregister(root);state.DeleteValue("Current",false);state.DeleteValue("Previous",false);state.DeleteValue("Previous2",false);
                    MessageBox.Show("Integration entfernt. Mails, Einstellungen und Paketkopien bleiben erhalten.",ProductInfo.Title);return;
                }
                using(var upstream=root.OpenSubKey(OutlookKeys+"Ghedy.EInvoiceViewer.Outlook"))
                    if(upstream!=null) throw new InvalidOperationException("Die italienische Vorschau ist noch registriert. Bitte mit ihrem ursprünglichen Setup zuerst entfernen.");
                foreach(var view in Views()) {
                    if(view==View) continue;
                    using(var other=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view))
                    using(var otherState=other.OpenSubKey(ProductInfo.Settings+@"\Installation"+(view==RegistryView.Registry64?"64":"32"))) {
                        if(otherState!=null && !String.IsNullOrEmpty(Convert.ToString(otherState.GetValue("Current",""))))
                            throw new InvalidOperationException("Die Office-Bitness hat sich geändert. Bitte den Viewer zuerst über Windows deinstallieren.");
                    }
                }
                string source=AppDomain.CurrentDomain.BaseDirectory;
                string target;
                string nextPrev=current, nextPrev2=previous;
                if(mode=="rollback") {
                    if(String.IsNullOrEmpty(previous)) throw new InvalidOperationException("Keine frühere Paketkopie vorhanden.");
                    target=FolderName(previous);
                    CheckPrerequisites(target);
                    nextPrev=previous2;
                    nextPrev2="";
                } else {
                    if(!String.IsNullOrEmpty(current) && File.Exists(Path.Combine(FolderName(current),Dll)) &&
                        AssemblyName.GetAssemblyName(Path.Combine(current,Dll)).Version>new Version(ProductInfo.Version+".0"))
                        throw new InvalidOperationException("Eine neuere Version ist installiert. Für einen Rückfall bitte die Rückfallfunktion nutzen.");
                    CheckPrerequisites(source);
                    target=Stage(source);
                    if(!IsWorkingPackage(previous)) { nextPrev2=previous2; }
                    if(!IsWorkingPackage(current)) { nextPrev=previous; nextPrev2=previous2; }
                }
                try {
                    Register(root,target);
                    state.SetValue("Current",target);
                    state.SetValue("Previous",nextPrev);
                    state.SetValue("Previous2",nextPrev2);
                }
                catch {
                    try {
                        if(String.IsNullOrEmpty(current)) Unregister(root); else Register(root,current);
                        state.SetValue("Current",current);state.SetValue("Previous",previous);state.SetValue("Previous2",previous2);
                    } catch(Exception error) {Diagnostics.Write("setup recovery failed",error);}
                    throw;
                }
                PruneOldVersions();
                if(notify) MessageBox.Show("Integration eingerichtet. Jetzt Outlook Classic starten.",ProductInfo.Title);
            }
        }
        private static bool IsWorkingPackage(string path) {
            if(String.IsNullOrWhiteSpace(path)) return false;
            try {
                string full=FolderName(path);
                return Directory.Exists(full) && (File.GetAttributes(full)&FileAttributes.ReparsePoint)==0 &&
                    File.Exists(Path.Combine(full,Dll)) && File.Exists(Path.Combine(full,"OutlookPreview.exe"));
            } catch { return false; }
        }
        private static void PruneOldVersions() {
            try {
                if(!Directory.Exists(Root) || (File.GetAttributes(Root)&FileAttributes.ReparsePoint)!=0) return;
                var keep=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach(var view in Views()) using(var root=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view))
                using(var state=root.OpenSubKey(ProductInfo.Settings+@"\Installation"+(view==RegistryView.Registry64?"64":"32"))) {
                    if(state==null) continue;
                    foreach(string name in new[]{"Current","Previous","Previous2"}) {
                        string val=Convert.ToString(state.GetValue(name,""));
                        if(!String.IsNullOrWhiteSpace(val)) try {keep.Add(FolderName(val));} catch {}
                    }
                }
                foreach(string dir in Directory.GetDirectories(Root)) {
                    string full=Path.GetFullPath(dir);
                    if(keep.Contains(full) || (File.GetAttributes(full)&FileAttributes.ReparsePoint)!=0) continue;
                    try {Directory.Delete(full,true);} catch(IOException) {} catch(UnauthorizedAccessException) {}
                }
                PruneLegacyJdkIfUnused(keep);
            } catch(Exception error) {Diagnostics.Write("version prune failed",error);}
        }
        private static void PruneLegacyJdkIfUnused(HashSet<string> keptVersions) {
            string legacyJdk=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "BeeSchmiede","EInvoiceViewer","Validation","jdk-21");
            if(!Directory.Exists(legacyJdk) || (File.GetAttributes(legacyJdk)&FileAttributes.ReparsePoint)!=0) return;
            Version minPrivateJre=new Version(1,3,0,0);
            foreach(string dir in keptVersions) {
                string dll=Path.Combine(dir,Dll);
                if(!File.Exists(dll)) return;
                try { if(AssemblyName.GetAssemblyName(dll).Version<minPrivateJre) return; }
                catch { return; }
            }
            try {Directory.Delete(legacyJdk,true);} catch(IOException) {} catch(UnauthorizedAccessException) {}
        }
    }
}
