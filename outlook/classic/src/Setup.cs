using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle(EInvoiceViewer.OutlookClassic.ProductInfo.Title+" Setup")]
[assembly: AssemblyVersion(EInvoiceViewer.OutlookClassic.ProductInfo.Version+".0")]
[assembly: AssemblyFileVersion(EInvoiceViewer.OutlookClassic.ProductInfo.Version+".0")]

namespace EInvoiceViewer.OutlookClassic {
    internal static class Setup {
        private const string ClassName="EInvoiceViewer.OutlookClassic.Addin";
        private const string Dll="EInvoiceViewer.Outlook.dll";
        private const string OutlookKeys=@"Software\Microsoft\Office\Outlook\Addins\";
        private static string Root {get {return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"BeeSchmiede","EInvoiceViewer","Versions");}}
        private static readonly RegistryView View=Environment.Is64BitProcess?RegistryView.Registry64:RegistryView.Registry32;
        [STAThread] private static void Main() {
            Application.EnableVisualStyles();
            using(var form=new Form {Text=ProductInfo.Title+" – Einrichtung",Width=640,Height=245}) {
                WindowBranding.Apply(form);
                var panel=new FlowLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(12)};
                panel.Controls.Add(new Label {Text="Version "+ProductInfo.Version+" („"+
                    (Environment.Is64BitProcess?"64":"32")+" Bit“ muss zu Outlook Classic passen)."+
                    "\nOutlook vor Installation, Rückfall oder Entfernung vollständig schließen.",AutoSize=true,MaximumSize=new System.Drawing.Size(590,0)});
                AddButton(panel,"Installieren / aktualisieren",()=>Change("install"));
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
        }
        private static void AddButton(FlowLayoutPanel panel,string title,Action action) {
            var button=new Button {Text=title,AutoSize=true};
            button.Click+=delegate {try {action();} catch(Exception e) {
                Diagnostics.Write("setup failed",e); MessageBox.Show(e.Message,"Outlook-Einrichtung");
            }};panel.Controls.Add(button);
        }
        private static bool ExistingClassic(out bool? bitness) {
            bitness=null;
            foreach(var hive in new[]{RegistryHive.LocalMachine,RegistryHive.CurrentUser})
            foreach(var view in new[]{RegistryView.Registry32,RegistryView.Registry64}) {
                using(var root=RegistryKey.OpenBaseKey(hive,view))
                using(var app=root.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE")) {
                    string path=app==null?null:Convert.ToString(app.GetValue(""));
                    if(String.IsNullOrWhiteSpace(path)) continue;
                    path=path.Trim('"');
                    if(!File.Exists(path)) continue;
                    using(var file=new BinaryReader(File.Open(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))) {
                        if(file.ReadUInt16()!=0x5a4d || file.BaseStream.Length<64) continue;
                        file.BaseStream.Position=60;int offset=file.ReadInt32();
                        if(offset<0 || offset>file.BaseStream.Length-6) continue;
                        file.BaseStream.Position=offset;if(file.ReadUInt32()!=0x4550) continue;
                        ushort machine=file.ReadUInt16();
                        if(machine==0x8664 || machine==0x14c) {bitness=machine==0x8664;return true;}
                    }
                }
            }
            return false;
        }
        private static void CheckPrerequisites(string source) {
            bool? bitness;
            if(!ExistingClassic(out bitness))
                throw new InvalidOperationException("Outlook Classic (x86 oder x64) wurde nicht gefunden.");
            if(bitness!=Environment.Is64BitProcess)
                throw new InvalidOperationException("Dieses Paket hat die falsche Bitness für Outlook Classic.");
            using(var net=Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full")) {
                if(net==null || Convert.ToInt32(net.GetValue("Release",0))<528040)
                    throw new InvalidOperationException(".NET Framework 4.8 oder höher ist erforderlich.");
            }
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
                @"licenses\assosoftware-provenance.json",@"licenses\PdfPig-Apache-2.0.txt",@"licenses\Dotnet-MIT.txt"}) {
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
        private static void Change(string mode) {
            if(Process.GetProcessesByName("OUTLOOK").Length>0) throw new InvalidOperationException("Bitte Outlook zuerst vollständig schließen.");
            using(var root=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,View))
            using(var state=root.CreateSubKey(ProductInfo.Settings+@"\Installation"+(Environment.Is64BitProcess?"64":"32"))) {
                string current=Convert.ToString(state.GetValue("Current","")), previous=Convert.ToString(state.GetValue("Previous",""));
                if(mode=="remove") {
                    Unregister(root);state.DeleteValue("Current",false);state.DeleteValue("Previous",false);
                    MessageBox.Show("Integration entfernt. Mails, Einstellungen und Paketkopien bleiben erhalten.",ProductInfo.Title);return;
                }
                using(var upstream=root.OpenSubKey(OutlookKeys+"Ghedy.EInvoiceViewer.Outlook"))
                    if(upstream!=null) throw new InvalidOperationException("Die italienische Vorschau ist noch registriert. Bitte mit ihrem ursprünglichen Setup zuerst entfernen.");
                string source=AppDomain.CurrentDomain.BaseDirectory;
                CheckPrerequisites(source);
                string target;
                if(mode=="rollback") {
                    if(String.IsNullOrEmpty(previous)) throw new InvalidOperationException("Keine frühere Paketkopie vorhanden.");
                    target=FolderName(previous);
                } else {
                    if(!String.IsNullOrEmpty(current) && File.Exists(Path.Combine(FolderName(current),Dll)) &&
                        AssemblyName.GetAssemblyName(Path.Combine(current,Dll)).Version>new Version(ProductInfo.Version+".0"))
                        throw new InvalidOperationException("Eine neuere Version ist installiert. Für einen Rückfall bitte die Rückfallfunktion nutzen.");
                    target=Stage(source);
                }
                try {Register(root,target);state.SetValue("Current",target);state.SetValue("Previous",current);}
                catch {
                    try {
                        if(String.IsNullOrEmpty(current)) Unregister(root); else Register(root,current);
                        state.SetValue("Current",current);state.SetValue("Previous",previous);
                    } catch(Exception error) {Diagnostics.Write("setup recovery failed",error);}
                    throw;
                }
                MessageBox.Show("Integration eingerichtet. Jetzt Outlook Classic starten.",ProductInfo.Title);
            }
        }
    }
}
