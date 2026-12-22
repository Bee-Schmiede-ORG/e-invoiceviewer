using System;
using System.Collections.Generic;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle(EInvoiceViewer.OutlookClassic.ProductInfo.Title)]
[assembly: AssemblyVersion(EInvoiceViewer.OutlookClassic.ProductInfo.Version+".0")]
[assembly: AssemblyProduct(EInvoiceViewer.OutlookClassic.ProductInfo.Title)]
[assembly: AssemblyCompany(EInvoiceViewer.OutlookClassic.ProductInfo.Publisher)]
[assembly: AssemblyDescription(EInvoiceViewer.OutlookClassic.ProductInfo.Description)]
[assembly: AssemblyFileVersion(EInvoiceViewer.OutlookClassic.ProductInfo.Version+".0")]
[assembly: ComVisible(false)]

namespace EInvoiceViewer.OutlookClassic {
    [ComVisible(true)] public enum ConnectMode {AfterStartup=0,Startup=1,External=2,CommandLine=3,Solution=4,UISetup=5}
    [ComVisible(true)] public enum DisconnectMode {HostShutdown=0,UserClosed=1,UISetupComplete=2,SolutionClosed=3}
    [ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual), TypeLibType(4160)]
    public interface IDTExtensibility2 {
        [DispId(1)] void OnConnection([In,MarshalAs(UnmanagedType.IDispatch)] object application,[In] ConnectMode connectMode,
            [In,MarshalAs(UnmanagedType.IDispatch)] object addin,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] DisconnectMode removeMode,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
    }
    [ComVisible(true), Guid("A2C61CEC-C980-4D4B-BF02-430FE42C373E"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCallbacks {
        [DispId(105)] void LoadStatusRibbon([In,MarshalAs(UnmanagedType.IDispatch)] object ribbon);
        [DispId(106)] [return:MarshalAs(UnmanagedType.BStr)] string GetInvoiceStatus([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(107)] void SaveInvoiceNote([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(109)] void CheckInvoice([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(110)] void ShowInvoiceHelp([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(111)] void ShowInvoiceInfo([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(112)] void CheckInvoiceUpdates([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(108)] void CopyInvoiceNote([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(113)] [return:MarshalAs(UnmanagedType.VariantBool)] bool GetNoteEnabled([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(104)] [return:MarshalAs(UnmanagedType.IDispatch)] object LoadRibbonImage([In,MarshalAs(UnmanagedType.BStr)] string imageId);
        [DispId(101)] void OpenInvoice([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(102)] [return:MarshalAs(UnmanagedType.VariantBool)] bool GetAnySender([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(103)] void SetAnySender([In,MarshalAs(UnmanagedType.IDispatch)] object control,[In,MarshalAs(UnmanagedType.VariantBool)] bool pressed);
        [DispId(114)] void OpenWorkflowSettings([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(115)] void RunSetupWizard([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(116)] void ProcessSelectedBatch([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(117)] void ForwardToDatev([In,MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(118)] void AssignStatusCategory([In,MarshalAs(UnmanagedType.IDispatch)] object control);
    }
    [ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility {
        [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }
    [ComVisible(true), Guid(ProductInfo.Clsid),
     ProgId(ProductInfo.ProgId), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonCallbacks))]
    public sealed class Addin : IDTExtensibility2, IRibbonExtensibility, IRibbonCallbacks, _FormRegionStartup {
        private sealed class RibbonPicture : AxHost {
            private RibbonPicture() : base(Guid.Empty.ToString()) {}
            public static object FromImage(Image image) {return GetIPictureDispFromPicture(image);}
        }
        private object ribbonPicture, checkPicture;
        private object application;
        private bool busy;
        private Timer statusTimer;
        private InboxWatcher inboxWatcher;
        private static readonly Guid FormRegionEvents=new Guid("0006305B-0000-0000-C000-000000000046");
        private sealed class FormRegionHost {
            internal object FormRegion;
            internal ReadingPaneBar Bar;
            internal Action CloseHandler;
            internal bool Subscribed;
        }
        private readonly List<FormRegionHost> formRegions=new List<FormRegionHost>();
        private const string ChangeKeyProperty="http://schemas.microsoft.com/mapi/proptag/0x65E20102";
        private const string AccessProperty="http://schemas.microsoft.com/mapi/proptag/0x0FF40003";
        private sealed class StatusTicket : IDisposable {
            internal string MailVersion;
            internal OutlookStatusPipe Pipe;
            internal HashSet<string> Fingerprints=new HashSet<string>(StringComparer.Ordinal);
            internal ConcurrentQueue<KeyValuePair<string,byte>> Incoming=new ConcurrentQueue<KeyValuePair<string,byte>>();
            internal Dictionary<string,byte> Results=new Dictionary<string,byte>(StringComparer.Ordinal);
            internal Process Process;
            internal DateTime Expires=DateTime.UtcNow.AddMinutes(30);
            public void Dispose() {
                if(Pipe!=null) {Pipe.Dispose();Pipe=null;}
                if(Process!=null) {Process.Dispose();Process=null;}
            }
        }
        private readonly List<StatusTicket> runningChecks=new List<StatusTicket>();
        private readonly Dictionary<string,StatusTicket> knownChecks=new Dictionary<string,StatusTicket>(StringComparer.Ordinal);
        private const string SettingsKey=ProductInfo.Settings;
        public Addin() {Diagnostics.Write("construct");}
        public void OnConnection(object app,ConnectMode mode,object addin,ref Array custom) {
            Diagnostics.Write("OnConnection enter");
            try {application=app;} catch(Exception error) {Diagnostics.Write("OnConnection failed",error);}
            Diagnostics.Write("OnConnection exit");
        }
        public void OnDisconnection(DisconnectMode mode,ref Array custom) {
            Diagnostics.Write("OnDisconnection");
            DisposeInboxWatcher();
            DisposeFormRegions();
            StopStatus();
            application=null;
        }
        public void OnAddInsUpdate(ref Array custom) {Diagnostics.Write("OnAddInsUpdate");}
        public void OnStartupComplete(ref Array custom) {
            Diagnostics.Write("OnStartupComplete");
            try {
                if(application!=null) {
                    WorkflowSettings settings=WorkflowConfigStore.Load();
                    EnsureInboxWatcher();
                    if(inboxWatcher!=null) inboxWatcher.Configure(settings);
                }
            } catch(Exception error) {
                Diagnostics.Write("InboxWatcher startup failed",error);
            }
        }
        public void OnBeginShutdown(ref Array custom) {
            Diagnostics.Write("OnBeginShutdown");
            DisposeInboxWatcher();
            DisposeFormRegions();
            StopStatus();
            application=null;
        }
        public object GetFormRegionStorage(string FormRegionName,object Item,int LCID,OlFormRegionMode FormRegionMode,OlFormRegionSize FormRegionSize) {
            return OutlookFormRegion.ResolveFormRegionStorage(FormRegionName,null);
        }
        public object GetFormRegionManifest(string FormRegionName,int LCID) {
            if(!String.Equals(FormRegionName,OutlookFormRegion.RegionName,StringComparison.OrdinalIgnoreCase)) return null;
            return OutlookFormRegion.FormRegionManifestXml(ProductInfo.ProgId);
        }
        public object GetFormRegionIcon(string FormRegionName,int LCID,OlFormRegionIcon Icon) {
            return null;
        }
        public void BeforeFormRegionShow(object FormRegion) {
            // Strictly passive: never inspect attachments or trigger validation on selection.
            if(FormRegion==null) return;
            IntPtr hostHwnd;
            if(!OutlookFormRegion.TryGetFormRegionWindow(FormRegion,out hostHwnd)) return;
            ReadingPaneBar bar=null;
            try {
                bar=new ReadingPaneBar();
                bar.ResetForNewSelection();
                bar.SetButtonEnabled(true,true,false,true);
                if(!bar.BindToHostWindow(hostHwnd)) {
                    bar.Dispose();
                    return;
                }
                var host=new FormRegionHost {FormRegion=FormRegion,Bar=bar};
                bar.SetActions(
                    delegate {OpenFormRegionMail(host,true);},
                    delegate {OpenFormRegionMail(host,false);},
                    delegate {OpenFormRegionMail(host,false);},
                    delegate {ArchiveFormRegionMail(host);});
                if(Marshal.IsComObject(FormRegion)) {
                    host.CloseHandler=delegate {CloseFormRegionHost(host);};
                    try {
                        ComEventsHelper.Combine(FormRegion,FormRegionEvents,61444,host.CloseHandler);
                        host.Subscribed=true;
                    } catch(Exception error) {
                        Diagnostics.Write("FormRegion Close event unavailable",error);
                    }
                }
                if(formRegions.Count>=24) CloseFormRegionHost(formRegions[0]);
                formRegions.Add(host);
                if(knownChecks.Count>0) UpdateFormRegionStatus(host);
            } catch(Exception error) {
                Diagnostics.Write("BeforeFormRegionShow failed",error);
                if(bar!=null) {try {bar.Dispose();} catch {}}
            }
        }
        private void CloseFormRegionHost(FormRegionHost host) {
            if(host==null) return;
            formRegions.Remove(host);
            if(host.Subscribed && host.FormRegion!=null && host.CloseHandler!=null) {
                try {ComEventsHelper.Remove(host.FormRegion,FormRegionEvents,61444,host.CloseHandler);} catch {}
                host.Subscribed=false;
            }
            if(host.Bar!=null) {
                try {host.Bar.DetachFromHostWindow();} catch {}
                try {host.Bar.Dispose();} catch {}
                host.Bar=null;
            }
            host.FormRegion=null;
        }
        private void DisposeFormRegions() {
            foreach(FormRegionHost host in formRegions.ToArray()) CloseFormRegionHost(host);
            formRegions.Clear();
        }
        private void UpdateFormRegionStatus(FormRegionHost host) {
            if(host==null || host.Bar==null || host.Bar.IsDisposed || host.FormRegion==null || knownChecks.Count==0) return;
            object item=null;
            try {
                item=((dynamic)host.FormRegion).Item;
                string key=MailVersion(item);
                StatusTicket ticket;
                if(key!=null && knownChecks.TryGetValue(key,out ticket) && ticket.Results.Count>0) {
                    byte agg=OutlookCheckStatus.Aggregate(ticket.Results.Values);
                    host.Bar.SetStatus(MapCheckByteToReadingPane(agg),OutlookCheckStatus.MailLabel(agg,ticket.Fingerprints.Count));
                }
            } catch {} finally {Release(item);}
        }
        private static ReadingPaneStatus MapCheckByteToReadingPane(byte status) {
            switch(status) {
                case OutlookCheckStatus.Valid: return ReadingPaneStatus.Valid;
                case OutlookCheckStatus.Invalid: return ReadingPaneStatus.Invalid;
                case OutlookCheckStatus.Restricted: return ReadingPaneStatus.Restricted;
                case OutlookCheckStatus.Technical: return ReadingPaneStatus.TechnicalError;
                default: return ReadingPaneStatus.NotChecked;
            }
        }
        private static ReadingPaneStatus MapOutcomeToReadingPane(string outcome) {
            switch(WorkflowCheckOutcomes.Normalize(outcome)) {
                case WorkflowCheckOutcomes.Valid:
                case WorkflowCheckOutcomes.ValidWithWarnings:
                    return ReadingPaneStatus.Valid;
                case WorkflowCheckOutcomes.Invalid:
                    return ReadingPaneStatus.Invalid;
                case WorkflowCheckOutcomes.NoInvoice:
                    return ReadingPaneStatus.NoInvoice;
                case WorkflowCheckOutcomes.NotValidatable:
                case WorkflowCheckOutcomes.Error:
                    return ReadingPaneStatus.TechnicalError;
                default:
                    return ReadingPaneStatus.NotChecked;
            }
        }
        private void OpenFormRegionMail(FormRegionHost host,bool checkOnOpen) {
            if(host==null || host.FormRegion==null) return;
            object item=null;
            try {
                item=((dynamic)host.FormRegion).Item;
                OpenMailItem(item,checkOnOpen);
            } catch(Exception error) {
                Diagnostics.Write("OpenFormRegionMail failed",error);
                MessageBox.Show("Die E-Mail im Lesebereich konnte nicht geöffnet werden.",ProductInfo.Title);
            } finally {Release(item);}
        }
        private void ArchiveFormRegionMail(FormRegionHost host) {
            if(busy || application==null || host==null || host.FormRegion==null) return;
            busy=true;
            object item=null;
            try {
                item=((dynamic)host.FormRegion).Item;
                if(item==null || (int)((dynamic)item).Class!=43) {
                    MessageBox.Show("Es ist keine einzelne E-Mail im Lesebereich verfügbar.",ProductInfo.Title);
                    return;
                }
                WorkflowSettings settings=WorkflowConfigStore.Load();
                EnsureInboxWatcher();
                if(inboxWatcher==null) return;
                var items=new List<object>();
                items.Add(item);
                WorkflowBatchSummary summary=inboxWatcher.ProcessSelectedMails(items,null,settings,"Lesebereich");
                if(host.Bar!=null && !host.Bar.IsDisposed && summary.Results.Count>0) {
                    WorkflowMailRunResult first=summary.Results[0];
                    host.Bar.SetStatus(MapOutcomeToReadingPane(first.Outcome),first.Summary);
                }
                MessageBox.Show(summary.FormatGermanSummary(),ProductInfo.Title,MessageBoxButtons.OK,
                    summary.ErrorCount>0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
            } catch(Exception error) {
                Diagnostics.Write("ArchiveFormRegionMail failed",error);
                MessageBox.Show("Die E-Mail konnte nicht verarbeitet werden: "+error.Message,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            } finally {
                Release(item);
                busy=false;
            }
        }
        private void EnsureInboxWatcher() {
            if(inboxWatcher==null && application!=null) {
                inboxWatcher=new InboxWatcher(application);
            }
        }
        private void DisposeInboxWatcher() {
            if(inboxWatcher!=null) {
                try {inboxWatcher.Dispose();} catch(Exception error) {Diagnostics.Write("InboxWatcher dispose failed",error);}
                inboxWatcher=null;
            }
        }
        private FolderPickResult PickOutlookFolderForUi() {
            string path,entryId,storeId;
            if(OutlookMailActions.PickOutlookFolder(application,out path,out entryId,out storeId)) {
                return new FolderPickResult(path,entryId,storeId);
            }
            return new FolderPickResult {Cancelled=true};
        }
        public string GetCustomUI(string ribbonId) {
            Diagnostics.Write("GetCustomUI");
            string after;
            if(ribbonId=="Microsoft.Outlook.Explorer") after="TabMail";
            else if(ribbonId=="Microsoft.Outlook.Mail.Read") after="TabReadMessage";
            else return null;
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" loadImage=\"LoadRibbonImage\" onLoad=\"LoadStatusRibbon\">"+
                "<ribbon><tabs><tab id=\"beeInvoiceTab\" label=\""+ProductInfo.Title+"\" insertAfterMso=\""+after+"\">"+
                "<group id=\"beeInvoiceActions\" label=\"Anzeige und Prüfung\">"+
                "<button id=\"ghedyOpenInvoice\" label=\"Rechnung anzeigen\" size=\"large\" image=\"InvoiceSearch\" onAction=\"OpenInvoice\" "+
                "screentip=\"Rechnung anzeigen\" supertip=\"Öffnet die Rechnungsanhänge der ausgewählten Mail im lokalen Viewer.\"/>"+
                "<button id=\"beeCheckInvoice\" label=\"Rechnung prüfen\" size=\"large\" image=\"InvoiceCheck\" onAction=\"CheckInvoice\" "+
                "screentip=\"Rechnung prüfen\" supertip=\"Startet die lokale formale Prüfung. Bei mehreren Anhängen wählen Sie die Rechnung im Viewer.\"/>"+
                "</group><group id=\"beeInvoiceResult\" label=\"Prüfstatus und Vermerk\">"+
                "<labelControl id=\"beeInvoiceStatus\" getLabel=\"GetInvoiceStatus\"/>"+
                "<button id=\"beeSaveInvoiceNote\" label=\"Vermerk in E-Mail schreiben\" onAction=\"SaveInvoiceNote\" getEnabled=\"GetNoteEnabled\" "+
                "screentip=\"Vermerk in E-Mail schreiben\" supertip=\"Ändert nach Bestätigung nur eine bearbeitbare, ungeschützte Nur-Text-Mail.\"/>"+
                "<button id=\"beeCopyInvoiceNote\" label=\"Vermerk kopieren\" onAction=\"CopyInvoiceNote\" getEnabled=\"GetNoteEnabled\"/>"+
                "</group><group id=\"beeInvoiceWorkflow\" label=\"Workflow und Ablage\">"+
                "<button id=\"beeProcessSelected\" label=\"Auswahl verarbeiten\" onAction=\"ProcessSelectedBatch\" "+
                "screentip=\"Auswahl verarbeiten\" supertip=\"Prüft und verarbeitet alle ausgewählten E-Mails manuell gemäß Ihren Workflow-Einstellungen.\"/>"+
                "<button id=\"beeForwardDatev\" label=\"An DATEV senden\" onAction=\"ForwardToDatev\" "+
                "screentip=\"An DATEV senden\" supertip=\"Öffnet eine Weiterleitung der ausgewählten E-Mail an die konfigurierte DATEV-Adresse als Entwurf.\"/>"+
                "<button id=\"beeAssignCategory\" label=\"Kategorie setzen\" onAction=\"AssignStatusCategory\" "+
                "screentip=\"Kategorie setzen\" supertip=\"Setzt eine Outlook-Kategorie auf die ausgewählte E-Mail (sicher bei HTML-, RTF- und signierten Mails).\"/>"+
                "<button id=\"beeWorkflowSettings\" label=\"Einstellungen\" onAction=\"OpenWorkflowSettings\" "+
                "screentip=\"Einstellungen\" supertip=\"Öffnet die zentrale Konfiguration für Postfächer, Prüfkriterien, Ablage und Protokoll.\"/>"+
                "<button id=\"beeSetupWizard\" label=\"Assistent\" onAction=\"RunSetupWizard\" "+
                "screentip=\"Einrichtungsassistent\" supertip=\"Startet den geführten 5-Schritte-Assistenten für ein neues Postfach-Profil.\"/>"+
                "</group><group id=\"beeInvoiceHelp\" label=\"Hilfe\">"+
                "<button id=\"beeInvoiceGuide\" label=\"Kurzanleitung\" onAction=\"ShowInvoiceHelp\"/>"+
                "<button id=\"beeInvoiceAbout\" label=\"Info\" onAction=\"ShowInvoiceInfo\"/>"+
                "<button id=\"beeInvoiceUpdates\" label=\"Nach Updates suchen\" onAction=\"CheckInvoiceUpdates\"/>"+
                "</group></tab></tabs></ribbon></customUI>";
        }
        public void OpenWorkflowSettings(object control) {
            if(busy) return;
            busy=true;
            try {
                WorkflowSettings settings=WorkflowConfigStore.Load();
                bool changed=SettingsHubForm.ShowHub(
                    null,
                    settings,
                    delegate {return OutlookMailActions.ListMailboxes(application);},
                    PickOutlookFolderForUi);
                if(changed && application!=null) {
                    WorkflowSettings reloaded=WorkflowConfigStore.Load();
                    EnsureInboxWatcher();
                    if(inboxWatcher!=null) inboxWatcher.Configure(reloaded);
                }
            } catch(Exception error) {
                Diagnostics.Write("OpenWorkflowSettings failed",error);
                MessageBox.Show("Die Einstellungen konnten nicht geöffnet werden: "+error.Message,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            } finally {busy=false;}
        }
        public void RunSetupWizard(object control) {
            if(busy) return;
            busy=true;
            try {
                WorkflowSettings settings=WorkflowConfigStore.Load();
                List<OutlookMailboxInfo> mailboxes=OutlookMailActions.ListMailboxes(application);
                string defaultFolder=settings.DefaultStorage!=null ? settings.DefaultStorage.FolderPath : "";
                using(var wizard=new SetupWizardForm(mailboxes,settings.DatevAddress,defaultFolder,PickOutlookFolderForUi)) {
                    if(wizard.ShowDialog()==DialogResult.OK && wizard.CreatedProfile!=null) {
                        settings.Mailboxes.Add(wizard.CreatedProfile);
                        WorkflowConfigStore.Save(settings);
                        if(application!=null) {
                            EnsureInboxWatcher();
                            if(inboxWatcher!=null) inboxWatcher.Configure(settings);
                        }
                        MessageBox.Show("Postfach-Profil „"+wizard.CreatedProfile.Name+"“ wurde gespeichert.",
                            ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Information);
                    }
                }
            } catch(Exception error) {
                Diagnostics.Write("RunSetupWizard failed",error);
                MessageBox.Show("Der Einrichtungsassistent konnte nicht ausgeführt werden: "+error.Message,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            } finally {busy=false;}
        }
        public void ProcessSelectedBatch(object control) {
            if(busy || application==null) return;
            busy=true;
            object context=null,selection=null;
            var items=new List<object>();
            try {
                context=((dynamic)control).Context;
                bool addedCurrent=false;
                try {
                    object current=((dynamic)context).CurrentItem;
                    if(current!=null) {
                        if((int)((dynamic)current).Class==43) items.Add(current);
                        else Release(current);
                        addedCurrent=true;
                    }
                } catch {}
                if(!addedCurrent) {
                    selection=((dynamic)context).Selection;
                    int count=(int)((dynamic)selection).Count;
                    int limit=Math.Min(count,200);
                    for(int i=1;i<=limit;i++) {
                        object entry=null;
                        try {
                            entry=((dynamic)selection).Item(i);
                            if(entry!=null && (int)((dynamic)entry).Class==43) items.Add(entry);
                            else Release(entry);
                        } catch {Release(entry);}
                    }
                }
                if(items.Count==0) {
                    MessageBox.Show("Bitte mindestens eine E-Mail auswählen.",ProductInfo.Title);
                    return;
                }
                WorkflowSettings settings=WorkflowConfigStore.Load();
                EnsureInboxWatcher();
                if(inboxWatcher==null) return;
                WorkflowBatchSummary summary=inboxWatcher.ProcessSelectedMails(items,null,settings,"Ribbon-Stapelverarbeitung");
                MessageBox.Show(summary.FormatGermanSummary(),ProductInfo.Title,MessageBoxButtons.OK,
                    summary.ErrorCount>0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
            } catch(Exception error) {
                Diagnostics.Write("ProcessSelectedBatch failed",error);
                MessageBox.Show("Die ausgewählten E-Mails konnten nicht verarbeitet werden: "+error.Message,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            } finally {
                for(int i=0;i<items.Count;i++) Release(items[i]);
                Release(selection);
                Release(context);
                busy=false;
            }
        }
        public void ForwardToDatev(object control) {
            if(busy || application==null) return;
            busy=true;
            object context=null,item=null;
            try {
                context=((dynamic)control).Context;
                bool explorer;
                item=RibbonItem(context,out explorer);
                if(item==null || (int)((dynamic)item).Class!=43) {
                    MessageBox.Show("Bitte genau eine E-Mail auswählen.",ProductInfo.Title);
                    return;
                }
                WorkflowSettings settings=WorkflowConfigStore.Load();
                string datev=(settings.DatevAddress ?? "").Trim();
                if(datev.Length==0) {
                    MessageBox.Show("Bitte hinterlegen Sie zuerst eine DATEV-E-Mail-Adresse unter „Einstellungen → Allgemein“.",
                        ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return;
                }
                MailActionResult res=OutlookMailActions.ForwardMail(item,datev,true);
                if(!res.Succeeded) {
                    string err=res.Errors.Count>0 ? String.Join("\r\n",res.Errors.ToArray()) : "Weiterleitung konnte nicht geöffnet werden.";
                    MessageBox.Show(err,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
                }
            } catch(Exception error) {
                Diagnostics.Write("ForwardToDatev failed",error);
                MessageBox.Show("Die Weiterleitung an DATEV konnte nicht geöffnet werden: "+error.Message,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            } finally {
                Release(item);
                Release(context);
                busy=false;
            }
        }
        public void AssignStatusCategory(object control) {
            if(busy || application==null) return;
            busy=true;
            object context=null,item=null;
            try {
                context=((dynamic)control).Context;
                bool explorer;
                item=RibbonItem(context,out explorer);
                if(item==null || (int)((dynamic)item).Class!=43) {
                    MessageBox.Show("Bitte genau eine E-Mail auswählen.",ProductInfo.Title);
                    return;
                }
                string category=ResolveStatusCategoryName(item);
                MailActionResult res=OutlookMailActions.AssignCategory(item,category);
                if(!res.Succeeded) {
                    string err=res.Errors.Count>0 ? String.Join("\r\n",res.Errors.ToArray()) : "Kategorie konnte nicht gesetzt werden.";
                    MessageBox.Show(err,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
                } else {
                    string msg=res.ExecutedActions.Count>0 ? res.ExecutedActions[0] : ("Kategorie gesetzt: "+category);
                    MessageBox.Show(msg,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Information);
                }
            } catch(Exception error) {
                Diagnostics.Write("AssignStatusCategory failed",error);
                MessageBox.Show("Die Kategorie konnte nicht gesetzt werden: "+error.Message,ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            } finally {
                Release(item);
                Release(context);
                busy=false;
            }
        }
        private string ResolveStatusCategoryName(object item) {
            string key=MailVersion(item);
            StatusTicket ticket;
            if(key!=null && knownChecks.TryGetValue(key,out ticket) && ticket.Results.Count>0) {
                byte agg=OutlookCheckStatus.Aggregate(ticket.Results.Values);
                if(agg==OutlookCheckStatus.Valid || agg==OutlookCheckStatus.Restricted) return "E-Rechnung gültig";
                if(agg==OutlookCheckStatus.Invalid) return "E-Rechnung prüfen";
                if(agg==OutlookCheckStatus.Technical) return "E-Rechnung nicht prüfbar";
            }
            return "E-Rechnung";
        }
        public void ShowInvoiceHelp(object control) {
            MessageBox.Show("1. Eine E-Mail auswählen.\r\n"+
                "2. „Rechnung anzeigen“ öffnet die Anlage im Viewer.\r\n"+
                "3. „Rechnung prüfen“ führt eine lokale Regelprüfung aus. Bei mehreren Anhängen wählen Sie im Viewer.\r\n\r\n"+
                "Ohne eingerichtetes oder unterstütztes Prüfwerkzeug bleibt die Anzeige verfügbar. Eine formale Prüfung bestätigt weder Echtheit noch Zahlung.\r\n\r\n"+
                "Ein Prüfvermerk wird nur auf Wunsch übernommen. Bei HTML-Mails verwenden Sie „Vermerk kopieren“.",
                "Kurzanleitung · "+ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Information);
        }
        public void ShowInvoiceInfo(object control) {
            MessageBox.Show(ProductInfo.Title+" "+ProductInfo.Version+"\r\n"+ProductInfo.Description+"\r\n"+
                ProductInfo.Subtitle+"\r\n"+ProductInfo.Publisher+" · "+ProductInfo.Website+"\r\n\r\n"+
                "Für Outlook Classic unter Windows. Die Darstellung und Regelprüfung erfolgen lokal.\r\n"+
                "Der Viewer ist kein Rechnungsarchiv. Originalanhänge separat aufbewahren.",
                "Info · "+ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Information);
        }
        public void CheckInvoiceUpdates(object control) {
            try {
                string folder=Path.GetDirectoryName(typeof(Addin).Assembly.Location);
                Process.Start(new ProcessStartInfo(Path.Combine(folder,"OutlookPreview.exe"),"--check-updates"){UseShellExecute=false});
            } catch(Exception error) {
                Diagnostics.Write("ribbon update launch failed",error);
                MessageBox.Show("Die Updateprüfung konnte nicht gestartet werden.","Updates · "+ProductInfo.Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }
        public object LoadRibbonImage(string imageId) {
            try {
                if(imageId=="InvoiceCheck") {
                    if(checkPicture==null) {
                        using(var image=new Bitmap(32,32))
                        using(var graphics=Graphics.FromImage(image))
                        using(var background=new SolidBrush(Color.FromArgb(21,100,63)))
                        using(var pen=new Pen(Color.White,3.8f)) {
                            graphics.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                            graphics.FillEllipse(background,2,2,28,28);
                            pen.StartCap=pen.EndCap=System.Drawing.Drawing2D.LineCap.Round;
                            pen.LineJoin=System.Drawing.Drawing2D.LineJoin.Round;
                            graphics.DrawLines(pen,new[]{new PointF(8,16),new PointF(13.5f,22),new PointF(24,10)});
                            checkPicture=RibbonPicture.FromImage(image);
                        }
                    }
                    return checkPicture;
                }
                if(imageId!="InvoiceSearch") return null;
                if(ribbonPicture==null) {
                    using(Stream source=typeof(Addin).Assembly.GetManifestResourceStream("EInvoiceViewer.InvoiceSearch.png")) {
                        if(source==null) throw new InvalidDataException("Symbol nicht verfügbar.");
                        using(Bitmap image=new Bitmap(source)) ribbonPicture=RibbonPicture.FromImage(image);
                    }
                }
                return ribbonPicture;
            } catch(Exception error) {Diagnostics.Write("ribbon image failed",error);return null;}
        }
        public bool GetAnySender(object control) {
            try {
                using(RegistryKey key=Registry.CurrentUser.OpenSubKey(SettingsKey))
                    return key!=null && Convert.ToInt32(key.GetValue("AllowAnySender",0))==1;
            } catch(Exception error) {Diagnostics.Write("GetAnySender failed",error);return false;}
        }
        public void SetAnySender(object control,bool pressed) {
            try {using(RegistryKey key=Registry.CurrentUser.CreateSubKey(SettingsKey)) key.SetValue("AllowAnySender",pressed?1:0,RegistryValueKind.DWord);}
            catch {MessageBox.Show("Einstellung konnte nicht gespeichert werden.",ProductInfo.Title);}
        }
        public void OpenInvoice(object control) {OpenSelectedInvoice(control,false);}
        public void CheckInvoice(object control) {OpenSelectedInvoice(control,true);}
        private void OpenSelectedInvoice(object control,bool checkOnOpen) {
            if(busy || application==null) return;
            object context=null, item=null, selection=null;
            try {
                // Use the clicked ribbon's context, not a global last-message cache.
                context=((dynamic)control).Context;
                try {item=((dynamic)context).CurrentItem;}
                catch {
                    selection=((dynamic)context).Selection;
                    if((int)((dynamic)selection).Count==1) item=((dynamic)selection).Item(1);
                }
                OpenMailItem(item,checkOnOpen);
            } catch(Exception error) {
                Diagnostics.Write("OpenInvoice failed",error);
                MessageBox.Show("Die Nachricht konnte nicht gelesen werden. Bitte eine einzelne E-Mail mit lokal verfügbaren Anhängen auswählen.",ProductInfo.Title);
            } finally {
                Release(selection); Release(item); Release(context);
            }
        }
        private void OpenMailItem(object item,bool checkOnOpen) {
            if(busy || application==null) return;
            busy=true;
            string temp=null;
            bool launched=false;
            StatusTicket ticket=null;
            Diagnostics.Write("OpenInvoice enter");
            try {
                if(item==null || (int)((dynamic)item).Class!=43) {
                    MessageBox.Show("Bitte genau eine E-Mail auswählen.",ProductInfo.Title); return;
                }
                string mailVersion=MailVersion(item);
                temp=JobProtocol.CreateFolder();
                InvoiceJob job=new InvoiceJob {AllowAnySender=true,CheckOnOpen=checkOnOpen};
                List<string> failures=new List<string>();
                int budget=200;
                long bytesRemaining=64L*1024*1024;
                var fingerprints=mailVersion==null ? null : new HashSet<string>(StringComparer.Ordinal);
                Collect(item,temp,job.AllowAnySender,false,0,ref budget,ref bytesRemaining,job.Attachments,failures,fingerprints);
                if(job.Attachments.Count==0) {
                    string message="Keine passenden Anhänge gefunden. Unterstützte Dateitypen: XML, P7M, PDF und eingebettete Nachrichten.";
                    if(failures.Count>0) message+="\n\nMindestens ein Anhang konnte nicht gelesen werden: "+String.Join("; ",failures.ToArray());
                    MessageBox.Show(message,ProductInfo.Title); return;
                }
                string directory=Path.GetDirectoryName(typeof(Addin).Assembly.Location);
                string exe=Path.Combine(directory,"OutlookPreview.exe");
                if(!File.Exists(exe)) throw new FileNotFoundException("Vorschauprogramm nicht verfügbar.");
                if(failures.Count>0) job.CheckOnOpen=false;
                string manifest=JobProtocol.Write(temp,job);
                if(fingerprints!=null && fingerprints.Count>0 && mailVersion==MailVersion(item))
                    ticket=StartTicket(mailVersion,fingerprints);
                string args="--job \""+manifest+"\""+(ticket==null?"":" --status-token "+ticket.Pipe.Token.ToString("N"));
                Process process=Process.Start(new ProcessStartInfo(exe,args) {UseShellExecute=false,WorkingDirectory=directory});
                if(process==null) throw new InvalidOperationException("Vorschau konnte nicht gestartet werden.");
                if(ticket==null) process.Dispose();
                else {ticket.Pipe.Expect(process.Id);ticket.Process=process;runningChecks.Add(ticket);}
                launched=true;
                Diagnostics.Write("viewer launched");
                if(failures.Count>0) MessageBox.Show("Einige Anhänge konnten nicht gelesen werden: "+String.Join("; ",failures.ToArray())+
                    (checkOnOpen?"\n\nBitte den gewünschten Anhang im Viewer wählen und „Rechnung prüfen“ klicken.":""),ProductInfo.Title);
            } catch(Exception error) {
                Diagnostics.Write("OpenInvoice failed",error);
                MessageBox.Show("Die Nachricht konnte nicht gelesen werden. Bitte eine einzelne E-Mail mit lokal verfügbaren Anhängen auswählen.",ProductInfo.Title);
            } finally {
                if(!launched && ticket!=null) ticket.Dispose();
                if(!launched && temp!=null) JobProtocol.Clean(temp);
                busy=false;Diagnostics.Write("OpenInvoice exit");
            }
        }
        // Outlook PIA ExplorerEvents_10 and InspectorEvents_10, no additional interop DLL needed.
        private static readonly Guid ExplorerEvents=new Guid("0006300F-0000-0000-C000-000000000046");
        private static readonly Guid InspectorEvents=new Guid("0006302A-0000-0000-C000-000000000046");
        private sealed class StatusWindow {
            internal object Context;
            internal Guid Events;
            internal Action Change,Close;
            internal int ChangeId;
        }
        private readonly List<StatusWindow> statusWindows=new List<StatusWindow>();
        private readonly List<object> statusRibbons=new List<object>();
        public void LoadStatusRibbon(object ribbon) {
            if(ribbon==null || statusRibbons.Count>=12 || statusRibbons.Contains(ribbon)) return;
            statusRibbons.Add(ribbon);
        }
        private bool WatchWindow(object context,bool explorer,out bool ownsContext) {
            ownsContext=false;
            foreach(var tracked in statusWindows) if(ReferenceEquals(tracked.Context,context)) return true;
            if(context==null || !Marshal.IsComObject(context) || statusWindows.Count>=12 || statusRibbons.Count==0) return false;
            var w=new StatusWindow {Context=context,Events=explorer ? ExplorerEvents : InspectorEvents,ChangeId=explorer ? 61447 : 61441};
            w.Change=RefreshStatus;
            w.Close=()=>Unwatch(w);
            try {
                ComEventsHelper.Combine(context,w.Events,w.ChangeId,w.Change);
                try {ComEventsHelper.Combine(context,w.Events,61448,w.Close);}
                catch {ComEventsHelper.Remove(context,w.Events,w.ChangeId,w.Change); throw;}
                statusWindows.Add(w);ownsContext=true;
                return true;
            } catch(Exception error) {Diagnostics.Write("Outlook status subscription unavailable",error);return false;}
        }
        private void Unwatch(StatusWindow w) {
            statusWindows.Remove(w);
            try {ComEventsHelper.Remove(w.Context,w.Events,w.ChangeId,w.Change);} catch {}
            try {ComEventsHelper.Remove(w.Context,w.Events,61448,w.Close);} catch {}
            Release(w.Context);w.Context=null;
        }
        private bool refreshingStatus;
        private void RefreshStatus() {
            if(refreshingStatus) return;
            refreshingStatus=true;
            try {
                foreach(object ribbon in statusRibbons.ToArray()) {
                    try {
                        dynamic r=ribbon;
                        r.InvalidateControl("beeInvoiceStatus");
                        r.InvalidateControl("beeSaveInvoiceNote");
                        r.InvalidateControl("beeCopyInvoiceNote");
                    } catch {statusRibbons.Remove(ribbon);}
                }
                if(knownChecks.Count>0) {
                    foreach(FormRegionHost host in formRegions.ToArray()) UpdateFormRegionStatus(host);
                }
            } finally {refreshingStatus=false;}
        }
        private void StopStatus() {
            if(statusTimer!=null) {statusTimer.Stop();statusTimer.Dispose();statusTimer=null;}
            foreach(var w in statusWindows.ToArray()) Unwatch(w);
            statusRibbons.Clear();
            foreach(var ticket in runningChecks) ticket.Dispose();
            runningChecks.Clear(); knownChecks.Clear();
        }
        private StatusTicket StartTicket(string mailVersion,HashSet<string> fingerprints) {
            if(runningChecks.Count>=4) return null;
            var ticket=new StatusTicket {MailVersion=mailVersion,Fingerprints=fingerprints};
            try {
                ticket.Pipe=new OutlookStatusPipe((fingerprint,status)=>{
                    // Bound both the number of sessions and the messages pending per session.
                    if(ticket.Incoming.Count<32 && ticket.Fingerprints.Contains(fingerprint))
                        ticket.Incoming.Enqueue(new KeyValuePair<string,byte>(fingerprint,status));
                });
                if(statusTimer==null) {
                    statusTimer=new Timer {Interval=500};
                    statusTimer.Tick+=(sender,args)=>ApplyCheckResults();
                }
                statusTimer.Start();
                return ticket;
            } catch(Exception error) {ticket.Dispose();Diagnostics.Write("Outlook status unavailable",error);return null;}
        }
        private void ApplyCheckResults() {
            bool changed=false;
            DateTime now=DateTime.UtcNow;
            for(int i=runningChecks.Count-1;i>=0;i--) {
                StatusTicket ticket=runningChecks[i];
                KeyValuePair<string,byte> value;
                while(ticket.Incoming.TryDequeue(out value)) {
                    ticket.Results[value.Key]=value.Value;
                    if(knownChecks.Count>=32 && !knownChecks.ContainsKey(ticket.MailVersion))
                        foreach(string key in new List<string>(knownChecks.Keys)) {knownChecks.Remove(key);break;}
                    knownChecks[ticket.MailVersion]=ticket;
                    changed=true;
                }
                bool done=now>=ticket.Expires;
                try {done|=ticket.Process.HasExited;} catch {done=true;}
                if(done) {runningChecks.RemoveAt(i);ticket.Dispose();}
            }
            foreach(string key in new List<string>(knownChecks.Keys)) {
                if(now>=knownChecks[key].Expires) {knownChecks.Remove(key);changed=true;}
            }
            if(changed) RefreshStatus();
            if(runningChecks.Count==0 && knownChecks.Count==0) statusTimer.Stop();
        }
        private static object RibbonItem(object context,out bool explorer) {
            explorer=false;
            if(context==null) return null;
            try {return ((dynamic)context).CurrentItem;}
            catch {
                explorer=true;
                object selection=null;
                try {
                    selection=((dynamic)context).Selection;
                    return (int)((dynamic)selection).Count==1 ? ((dynamic)selection).Item(1) : null;
                } finally {Release(selection);}
            }
        }
        private static string MailVersion(object item) {
            object folder=null, props=null;
            try {
                if(item==null || (int)((dynamic)item).Class!=43 || !(bool)((dynamic)item).Saved) return null;
                string entry=(string)((dynamic)item).EntryID;
                folder=((dynamic)item).Parent;
                string store=(string)((dynamic)folder).StoreID;
                props=((dynamic)item).PropertyAccessor;
                var version=(byte[])((dynamic)props).GetProperty(ChangeKeyProperty);
                if(String.IsNullOrEmpty(entry) || String.IsNullOrEmpty(store) || version==null || version.Length<17 || version.Length>24) return null;
                return store+"\u001f"+entry+"\u001f"+Convert.ToBase64String(version);
            } catch {return null;} finally {Release(props);Release(folder);}
        }
        public string GetInvoiceStatus(object control) {
            object context=null,item=null;
            bool retainedContext=false;
            try {
                context=((dynamic)control).Context;
                bool explorer;
                item=RibbonItem(context,out explorer);
                bool watching=WatchWindow(context,explorer,out retainedContext);
                if(item==null || (int)((dynamic)item).Class!=43) return "Keine einzelne E-Mail ausgewählt";
                if(!watching) return OutlookCheckStatus.Label(OutlookCheckStatus.NotChecked);
                string key=MailVersion(item);
                StatusTicket ticket;
                return key!=null && knownChecks.TryGetValue(key,out ticket) ?
                    OutlookCheckStatus.MailLabel(OutlookCheckStatus.Aggregate(ticket.Results.Values),ticket.Fingerprints.Count) :
                    OutlookCheckStatus.Label(OutlookCheckStatus.NotChecked);
            } catch {return OutlookCheckStatus.Label(OutlookCheckStatus.NotChecked);}
            finally {Release(item);if(!retainedContext) Release(context);}
        }
        private static bool MayWriteNote(object item) {
            object props=null, attachments=null;
            try {
                if(!String.Equals((string)((dynamic)item).MessageClass,"IPM.Note",StringComparison.Ordinal) ||
                    (int)((dynamic)item).BodyFormat!=1 || (int)((dynamic)item).Permission!=0 ||
                    !(bool)((dynamic)item).Saved || !(bool)((dynamic)item).Sent) return false;
                props=((dynamic)item).PropertyAccessor;
                // PidTagAccess MAPI_ACCESS_MODIFY.
                if(((int)((dynamic)props).GetProperty(AccessProperty)&1)==0) return false;
                // Refuse MIME signature/protection markers as well as dedicated Outlook classes.
                string headers="";
                try {headers=(string)((dynamic)props).GetProperty("http://schemas.microsoft.com/mapi/proptag/0x007D001F");}
                catch(COMException error) {if(unchecked((uint)error.HResult)!=0x8004010F) return false;}
                if(headers!=null && (headers.IndexOf("multipart/signed",StringComparison.OrdinalIgnoreCase)>=0 ||
                    headers.IndexOf("pkcs7",StringComparison.OrdinalIgnoreCase)>=0 ||
                    headers.IndexOf("pgp-signature",StringComparison.OrdinalIgnoreCase)>=0)) return false;
                attachments=((dynamic)item).Attachments;
                int count=(int)((dynamic)attachments).Count;
                if(count>200) return false;
                for(int i=1;i<=count;i++) {
                    object a=null;
                    try {
                        a=((dynamic)attachments).Item(i);
                        string name=(string)((dynamic)a).FileName ?? "";
                        if(name.EndsWith(".p7s",StringComparison.OrdinalIgnoreCase) || name.Equals("smime.p7m",StringComparison.OrdinalIgnoreCase))
                            return false;
                    } finally {Release(a);}
                }
                return true;
            } catch {return false;} finally {Release(attachments);Release(props);}
        }
        public bool GetNoteEnabled(object control) {
            if(knownChecks.Count==0) return false;
            object context=null,item=null;
            try {
                context=((dynamic)control).Context;
                bool explorer;
                item=RibbonItem(context,out explorer);
                string key=MailVersion(item);
                StatusTicket ticket;
                return key!=null && knownChecks.TryGetValue(key,out ticket) &&
                    ticket.Results.Count==1 && ticket.Fingerprints.Count==1 &&
                    OutlookCheckStatus.Note(OutlookCheckStatus.Aggregate(ticket.Results.Values))!=null;
            } catch {return false;}
            finally {Release(item);Release(context);}
        }
        public void CopyInvoiceNote(object control) {InvoiceNote(control,false);}
        public void SaveInvoiceNote(object control) {InvoiceNote(control,true);}
        private void InvoiceNote(object control,bool save) {
            if(busy || application==null) return;
            busy=true;
            object context=null,item=null;
            try {
                context=((dynamic)control).Context;
                bool explorer;
                item=RibbonItem(context,out explorer);
                string key=MailVersion(item);
                StatusTicket ticket;
                if(key==null || !knownChecks.TryGetValue(key,out ticket) || ticket.Results.Count!=1 || ticket.Fingerprints.Count!=1) {
                    MessageBox.Show("Bitte genau einen direkten Rechnungsanhang der unveränderten E-Mail zuerst prüfen.",ProductInfo.Title);
                    return;
                }
                string note=OutlookCheckStatus.Note(OutlookCheckStatus.Aggregate(ticket.Results.Values));
                if(note==null) {MessageBox.Show("Es liegt kein formales Prüfergebnis zum Vermerken vor.",ProductInfo.Title);return;}
                if(!save) {Clipboard.SetText(note.TrimEnd());return;}
                if(!MayWriteNote(item)) {
                    MessageBox.Show("Der Vermerk kann nur in eine normale, ungeschützte und bearbeitbare Nur-Text-E-Mail geschrieben werden. Für andere Formate: Prüfvermerk kopieren.",ProductInfo.Title);
                    return;
                }
                if(MessageBox.Show("Prüfvermerk oben in diese E-Mail schreiben? Die Änderung kann mit dem Postfach synchronisiert werden. Anhänge bleiben unverändert. Es wird nichts gesendet.",
                    ProductInfo.Title,MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes) return;
                Release(item);item=null;
                item=RibbonItem(context,out explorer);
                if(key!=MailVersion(item) || !MayWriteNote(item)) {
                    MessageBox.Show("E-Mail oder Auswahl wurde geändert. Es wurde nichts gespeichert.",ProductInfo.Title);return;
                }
                string original=(string)((dynamic)item).Body ?? "";
                if(original.IndexOf(OutlookCheckStatus.Marker,StringComparison.Ordinal)>=0) {
                    MessageBox.Show("Diese E-Mail enthält bereits einen Prüfvermerk. Es wurde nichts geändert.",ProductInfo.Title);return;
                }
                ((dynamic)item).Body=note+original;
                try {((dynamic)item).Save();}
                catch {
                    // Do not save again or overwrite a concurrent remote modification.
                    try {((dynamic)item).Body=original;} catch {}
                    throw;
                }
                knownChecks.Remove(key);
                RefreshStatus();
                MessageBox.Show("Prüfvermerk gespeichert. Es wurde nichts gesendet.",ProductInfo.Title);
            } catch(Exception error) {
                Diagnostics.Write("Outlook invoice note unavailable",error);
                MessageBox.Show("Prüfvermerk konnte nicht übernommen werden. Bitte prüfen, ob Outlook Änderungen übernommen hat.",ProductInfo.Title);
            } finally {Release(item);Release(context);busy=false;}
        }
        private void Collect(object item,string temp,bool any,bool containerMatches,int depth,ref int budget,ref long bytesRemaining,List<InvoiceJobAttachment> attachmentsToOpen,List<string> failures,HashSet<string> fingerprints) {
            if(depth>4 || budget<=0) return;
            string sender="";
            try {sender=(string)((dynamic)item).SenderEmailAddress;}
            catch {}
            try {
                if((string)((dynamic)item).SenderEmailType=="EX") {
                    object accessor=((dynamic)item).PropertyAccessor;
                    try {sender=(string)((dynamic)accessor).GetProperty("http://schemas.microsoft.com/mapi/proptag/0x5D01001F");}
                    finally {Release(accessor);}
                }
            } catch {}
            bool trusted=MailPolicy.IsSdiSender(sender);
            object attachments=((dynamic)item).Attachments;
            try {
                int count=(int)((dynamic)attachments).Count;
                for(int i=1;i<=count && budget>0;i++) {
                    budget--;
                    object attachment=null;
                    string name=null;
                    try {
                        attachment=((dynamic)attachments).Item(i);
                        name=(string)((dynamic)attachment).FileName;
                        name=String.IsNullOrWhiteSpace(name) || name.Length>1024
                            ? "Anhang "+i : name.Replace('\r',' ').Replace('\n',' ').Replace('\0',' ');
                        // The bounded metadata hand-off must not grow with unusually long display names.
                        if(name.Length>240) name=name.Substring(0,200)+"…"+name.Substring(name.Length-30);
                        bool embedded=(int)((dynamic)attachment).Type==5;
                        bool nested=embedded || (name!=null && name.EndsWith(".eml",StringComparison.OrdinalIgnoreCase));
                        if(!nested && !(MailPolicy.IsInvoiceName(name) && (any||trusted||containerMatches))) {
                            if(any) attachmentsToOpen.Add(new InvoiceJobAttachment {Name=name,Unavailable="other"});
                            continue;
                        }
                        int max=nested ? MailPolicy.MaxMessage : MailPolicy.MaxFile;
                        int reportedSize=(int)((dynamic)attachment).Size;
                        if(reportedSize<0 || reportedSize>max || reportedSize>bytesRemaining) {
                            if(failures.Count<8) failures.Add("Datei überschreitet das Größenlimit");
                            if(any) attachmentsToOpen.Add(new InvoiceJobAttachment {Name=name,Unavailable="limit"});
                            continue;
                        }
                        string path=Path.Combine(temp,Guid.NewGuid().ToString("N")+(embedded?".msg":".bin"));
                        JobProtocol.CheckFolder(temp);
                        ((dynamic)attachment).SaveAsFile(path);
                        long length=new FileInfo(path).Length;
                        if(length>max || length>bytesRemaining) throw new InvalidDataException();
                        bytesRemaining-=length;
                        if(embedded) {
                            object session=((dynamic)application).Session, inner=null;
                            try {
                                inner=((dynamic)session).OpenSharedItem(path);
                                int before=attachmentsToOpen.Count;
                                if((int)((dynamic)inner).Class==43) Collect(inner,temp,any,containerMatches||trusted,depth+1,ref budget,ref bytesRemaining,attachmentsToOpen,failures,null);
                                if(any && attachmentsToOpen.Count==before)
                                    attachmentsToOpen.Add(new InvoiceJobAttachment {Name=name,Unavailable="message"});
                            } finally {Release(inner);Release(session);}
                        } else {
                            if(depth==0 && !nested && fingerprints!=null) {
                                try {using(var snapshot=File.OpenRead(path)) fingerprints.Add(OutlookCheckStatus.Fingerprint(snapshot));}
                                catch(Exception error) {Diagnostics.Write("attachment fingerprint failed",error);}
                            }
                            attachmentsToOpen.Add(new InvoiceJobAttachment {
                                File=Path.GetFileName(path),Name=name,Eml=nested,SenderMatches=trusted,ContainerSenderMatches=containerMatches
                            });
                        }
                    } catch {
                        if(failures.Count<8) failures.Add("Anhang nicht lesbar oder nicht unterstützt");
                        if(any) attachmentsToOpen.Add(new InvoiceJobAttachment {Name=name??("Anhang "+i),Unavailable="unavailable"});
                    }
                    finally {Release(attachment);}
                }
                if(any && depth==0 && budget<=0 && failures.Count<8) failures.Add("Anhangslimit erreicht: Nicht alle Anhänge konnten untersucht werden.");
            } finally {Release(attachments);}
        }
        private static void Release(object value) {
            try {if(value!=null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);}
            catch(Exception error) {Diagnostics.Write("COM release failed",error);}
        }
    }
}
