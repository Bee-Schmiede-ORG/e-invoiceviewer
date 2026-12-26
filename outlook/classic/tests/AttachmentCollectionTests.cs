using System;
using System.Collections.Generic;
using System.IO;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.InteropServices;
using EInvoiceViewer.OutlookClassic;

public sealed class TestPropertyAccessor {
    public Dictionary<string,object> Properties=new Dictionary<string,object>(StringComparer.OrdinalIgnoreCase);
    public object GetProperty(string schemaName) {
        object value;
        if(Properties.TryGetValue(schemaName,out value)) return value;
        throw new COMException("Property not found",unchecked((int)0x8004010Fu));
    }
}
public sealed class TestAttachment {
    public string FileName {get;set;}
    public int Type {get;set;}
    public int Size {get {return 4;}}
    public TestPropertyAccessor PropertyAccessor {get;set;}
    public void SaveAsFile(string path) {File.WriteAllText(path,"test");}
}
public sealed class TestAttachments {
    public List<TestAttachment> Values=new List<TestAttachment>();
    public int Count {get {return Values.Count;}}
    public TestAttachment Item(int index) {return Values[index-1];}
}
public sealed class TestMail {
    public int Class {get {return 43;}}
    public string SenderEmailAddress {get;set;}
    public string SenderEmailType {get {return "SMTP";}}
    public TestAttachments Attachments {get;set;}
}
public sealed class TestSession {
    public TestMail Inner;
    public TestFolder Folder;
    public TestMail OpenSharedItem(string path) {return Inner;}
    public TestFolder GetFolderFromID(string entryId,object storeId) {return Folder;}
    public TestFolder PickFolder() {return Folder;}
}
public sealed class TestFolder {
    public string FolderPath {get;set;}
    public string EntryID {get;set;}
    public string StoreID {get;set;}
    public List<TestSampleMail> Moved=new List<TestSampleMail>();
}
public sealed class TestSampleAttachment {
    public string SourcePath;
    public string DisplayName;
}
public sealed class TestSampleAttachments {
    public List<TestSampleAttachment> Items=new List<TestSampleAttachment>();
    public TestSampleAttachment Add(string source,int type,int pos,string displayName) {
        if(!File.Exists(source)) throw new Exception("Sample attachment temp file missing: "+source);
        var att=new TestSampleAttachment {SourcePath=source,DisplayName=displayName};
        Items.Add(att);
        return att;
    }
}
public sealed class TestSampleMail {
    public string Subject {get;set;}
    public int BodyFormat {get;set;}
    public string Body {get;set;}
    public TestSampleAttachments Attachments {get;set;}
    public int SavedCount;
    public int SentCount;
    public TestSampleMail() {Attachments=new TestSampleAttachments();}
    public void Save() {SavedCount++;}
    public void Send() {SentCount++; throw new Exception("Send() must NEVER be called for synthetic sample mails!");}
    public TestSampleMail Move(TestFolder folder) {folder.Moved.Add(this); return this;}
}
public sealed class TestApplication {
    public TestSession Session {get;set;}
    public List<TestSampleMail> Created=new List<TestSampleMail>();
    public TestSampleMail CreateItem(int itemType) {
        if(itemType!=0) throw new Exception("Expected olMailItem (0)");
        var mail=new TestSampleMail();
        Created.Add(mail);
        return mail;
    }
}
internal static class AttachmentCollectionTests {
    private static void Check(bool value,string label) {if(!value) throw new Exception(label);}
    private static TestMail Mail(string sender,string name,int type) {
        TestMail mail=new TestMail {SenderEmailAddress=sender,Attachments=new TestAttachments()};
        mail.Attachments.Values.Add(new TestAttachment {FileName=name,Type=type});return mail;
    }
    private static List<InvoiceJobAttachment> Collect(TestMail mail,TestMail inner,bool acceptAll=false) {
        Addin addin=new Addin();Array custom=null;
        addin.OnConnection(new TestApplication {Session=new TestSession {Inner=inner}},ConnectMode.Startup,null,ref custom);
        string folder=JobProtocol.CreateFolder();
        try {
            List<InvoiceJobAttachment> attachments=new List<InvoiceJobAttachment>();
            List<string> failures=new List<string>();
            object[] args={mail,folder,acceptAll,false,0,200,64L*1024*1024,attachments,failures,null};
            typeof(Addin).GetMethod("Collect",BindingFlags.Instance|BindingFlags.NonPublic).Invoke(addin,args);
            Check(failures.Count==0,"attachment collection failure");
            // Validate the very same exchange files consumed by the preview.
            JobProtocol.Read(JobProtocol.Write(folder,new InvoiceJob {Attachments=attachments}));
            return attachments;
        } finally {JobProtocol.Clean(folder);}
    }
    private static int Main() {
        try {
            List<InvoiceJobAttachment> eml=Collect(Mail("sdi01@pec.fatturapa.it","messaggio-originale.eml",1),null);
            Check(eml.Count==1 && eml[0].Eml && eml[0].SenderMatches,"generic EML from PEC");
            TestMail inner=Mail("vendor@example.org","invoice.xml",1);
            List<InvoiceJobAttachment> embedded=Collect(Mail("sdi01@pec.fatturapa.it","originale.msg",5),inner);
            Check(embedded.Count==1 && !embedded[0].Eml && !embedded[0].SenderMatches && embedded[0].ContainerSenderMatches,"embedded Outlook message keeps outer provenance");
            Check(Collect(Mail("other@example.org","originale.msg",5),inner).Count==0,"unrelated outer and inner blocked");
            Check(Collect(inner,null).Count==0,"opening standalone inner does not invent PEC provenance");
            TestMail mixed=Mail("vendor@example.org","invoice.xml",1);
            mixed.Attachments.Values.Add(new TestAttachment {FileName="invoice.xml",Type=1});
            mixed.Attachments.Values.Add(new TestAttachment {FileName="delivery.pdf",Type=1});
            mixed.Attachments.Values.Add(new TestAttachment {FileName="agb.docx",Type=1});
            var rows=Collect(mixed,null,true);
            Check(rows.Count==4 && rows[0].File!=rows[1].File,"same name retains distinct attachment identities");
            Check(rows[2].Unavailable==null && rows[2].Name=="delivery.pdf","PDF retained for process-external classification");
            Check(rows[3].Unavailable=="other" && rows[3].File==null,"non-relevant payload not copied, name remains visible");
            Check(!(new InvoiceJob {CheckOnOpen=true,Attachments=rows}).CanCheckImmediately(1),"mixed mail needs explicit per-attachment selection");

            // #74: Inline CID signature images and PR_ATTACHMENT_HIDDEN attachments are skipped completely.
            TestMail sigMail=Mail("vendor@example.org","rechnung.xml",1);
            var cidProps=new TestPropertyAccessor();
            cidProps.Properties["http://schemas.microsoft.com/mapi/proptag/0x3712001F"]="image001@01DC0001";
            sigMail.Attachments.Values.Add(new TestAttachment {FileName="image001.jpg",Type=1,PropertyAccessor=cidProps});
            var hiddenProps=new TestPropertyAccessor();
            hiddenProps.Properties["http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"]=true;
            sigMail.Attachments.Values.Add(new TestAttachment {FileName="logo.png",Type=1,PropertyAccessor=hiddenProps});
            var sigRows=Collect(sigMail,null,true);
            Check(sigRows.Count==1 && sigRows[0].Name=="rechnung.xml","inline CID and hidden images skipped");
            Check((new InvoiceJob {CheckOnOpen=true,Attachments=sigRows}).CanCheckImmediately(1),"1 XML + signature images allows immediate check");

            // 1 XML + non-inline non-invoice ("other") still allows immediate check on the single real candidate.
            TestMail xmlPlusDoc=Mail("vendor@example.org","rechnung.xml",1);
            xmlPlusDoc.Attachments.Values.Add(new TestAttachment {FileName="agb.docx",Type=1});
            var xmlPlusDocRows=Collect(xmlPlusDoc,null,true);
            Check(xmlPlusDocRows.Count==2 && xmlPlusDocRows[1].Unavailable=="other","other attachment retained as metadata");
            Check((new InvoiceJob {CheckOnOpen=true,Attachments=xmlPlusDocRows}).CanCheckImmediately(1),"single real candidate with other attachment allows immediate check");

            // Mail with only signature images or non-invoice attachments has no candidate.
            TestMail onlySig=new TestMail {SenderEmailAddress="vendor@example.org",Attachments=new TestAttachments()};
            onlySig.Attachments.Values.Add(new TestAttachment {FileName="image001.jpg",Type=1,PropertyAccessor=cidProps});
            onlySig.Attachments.Values.Add(new TestAttachment {FileName="notiz.txt",Type=1});
            var onlySigRows=Collect(onlySig,null,true);
            Check(onlySigRows.Count==1 && onlySigRows[0].Unavailable=="other","only non-invoice metadata remains");
            bool hasCandidate=(bool)typeof(Addin).GetMethod("HasInvoiceCandidate",BindingFlags.Static|BindingFlags.NonPublic).Invoke(null,new object[]{onlySigRows});
            Check(!hasCandidate,"mail with only signature images and txt must not open viewer");

            // #79: CreateSampleTestMails creates 2 synthetic local mails, Save() only, never Send(), cleans temp files.
            TestFolder targetFolder=new TestFolder {FolderPath="\\\\Test\\Entwürfe",EntryID="folder-1",StoreID="store-1"};
            TestApplication sampleApp=new TestApplication {Session=new TestSession {Folder=targetFolder}};
            MailActionResult sampleResult=OutlookMailActions.CreateSampleTestMails(sampleApp,"folder-1","store-1");
            Check(sampleResult.Succeeded && sampleApp.Created.Count==2 && targetFolder.Moved.Count==2,"two synthetic sample mails created locally");
            for(int i=0;i<sampleApp.Created.Count;i++) {
                TestSampleMail m=sampleApp.Created[i];
                Check(m.SavedCount==1 && m.SentCount==0,"sample mail saved locally and never sent");
                Check(m.Attachments.Items.Count==1,"sample mail has one XML attachment");
                Check(!File.Exists(m.Attachments.Items[0].SourcePath),"sample mail temp XML cleaned up");
            }

            // #76: EvaluateOutgoingCheck fast-path, warning thresholds, cancel/override decisions, and log entries.
            string outTemp=Path.Combine(Path.GetTempPath(),"belegvisier-outgoing-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(outTemp);
            try {
                Assembly addinAsm=typeof(Addin).Assembly;
                Type resType=addinAsm.GetType("EInvoiceViewer.OutlookClassic.WorkflowCheckResult",true);
                Type outcomesType=addinAsm.GetType("EInvoiceViewer.OutlookClassic.WorkflowCheckOutcomes",true);
                Type settingsType=addinAsm.GetType("EInvoiceViewer.OutlookClassic.WorkflowSettings",true);
                Type logStoreType=addinAsm.GetType("EInvoiceViewer.OutlookClassic.ProcessingLogStore",true);
                MethodInfo eval=typeof(Addin).GetMethod("EvaluateOutgoingCheck",BindingFlags.Static|BindingFlags.NonPublic);
                Func<string,string,object> makeRes=delegate(string outcome,string summary) {
                    object obj=Activator.CreateInstance(resType);
                    resType.GetProperty("Outcome").SetValue(obj,outcome,null);
                    resType.GetProperty("Summary").SetValue(obj,summary,null);
                    return obj;
                };
                BindingFlags bf=BindingFlags.Public|BindingFlags.NonPublic|BindingFlags.Static;
                string outValid=(string)outcomesType.GetField("Valid",bf).GetRawConstantValue();
                string outWarn=(string)outcomesType.GetField("ValidWithWarnings",bf).GetRawConstantValue();
                string outInv=(string)outcomesType.GetField("Invalid",bf).GetRawConstantValue();
                int modeErr=(int)settingsType.GetField("OutgoingCheckOnErrors",bf).GetRawConstantValue();
                int modeBoth=(int)settingsType.GetField("OutgoingCheckOnErrorsAndWarnings",bf).GetRawConstantValue();
                string logPath=Path.Combine(outTemp,"log.json");

                int workerCalls=0;
                Type funcWorkerType=typeof(Func<>).MakeGenericType(resType);
                Type funcPromptType=typeof(Func<,>).MakeGenericType(resType,typeof(bool));

                Func<object> fnValid=delegate {workerCalls++; return makeRes(outValid,"OK");};
                Func<object> fnWarn=delegate {return makeRes(outWarn,"Warnung");};
                Func<object> fnInv=delegate {return makeRes(outInv,"Fehler");};
                Delegate validWorker=Expression.Lambda(funcWorkerType,Expression.Convert(Expression.Invoke(Expression.Constant(fnValid)),resType)).Compile();
                Delegate warnWorker=Expression.Lambda(funcWorkerType,Expression.Convert(Expression.Invoke(Expression.Constant(fnWarn)),resType)).Compile();
                Delegate invWorker=Expression.Lambda(funcWorkerType,Expression.Convert(Expression.Invoke(Expression.Constant(fnInv)),resType)).Compile();

                ParameterExpression pRes=Expression.Parameter(resType,"r");
                Func<object,bool> fnThrow=delegate {throw new Exception("Mode 1 must not warn on warnings");};
                Func<object,bool> fnCancel=delegate {return true;};
                Func<object,bool> fnOverride=delegate {return false;};
                Delegate dThrow=Expression.Lambda(funcPromptType,Expression.Invoke(Expression.Constant(fnThrow),Expression.Convert(pRes,typeof(object))),pRes).Compile();
                Delegate dCancel=Expression.Lambda(funcPromptType,Expression.Invoke(Expression.Constant(fnCancel),Expression.Convert(pRes,typeof(object))),pRes).Compile();
                Delegate dOverride=Expression.Lambda(funcPromptType,Expression.Invoke(Expression.Constant(fnOverride),Expression.Convert(pRes,typeof(object))),pRes).Compile();

                bool c0=(bool)eval.Invoke(null,new object[]{modeErr,"Test","to@example.invalid",new string[0],validWorker,null,logPath});
                Check(!c0 && workerCalls==0,"outgoing fast-path skips worker when no candidates");
                bool c1=(bool)eval.Invoke(null,new object[]{modeErr,"Test","to@example.invalid",new string[]{"r.xml"},validWorker,null,logPath});
                Check(!c1 && workerCalls==1,"valid outgoing invoice allowed");
                Check(!(bool)eval.Invoke(null,new object[]{modeErr,"Test","to@example.invalid",new string[]{"r.xml"},warnWorker,dThrow,logPath}),"mode 1 allows warnings");
                Check((bool)eval.Invoke(null,new object[]{modeBoth,"Test","to@example.invalid",new string[]{"r.xml"},warnWorker,dCancel,logPath}),"mode 2 warns and can cancel");
                Check((bool)eval.Invoke(null,new object[]{modeErr,"Test","to@example.invalid",new string[]{"r.xml"},invWorker,dCancel,logPath}),"invalid outgoing invoice cancelled");
                Check(!(bool)eval.Invoke(null,new object[]{modeErr,"Test","to@example.invalid",new string[]{"r.xml"},invWorker,dOverride,logPath}),"invalid outgoing invoice override allowed");
                var entries=logStoreType.GetMethod("Load",BindingFlags.Static|BindingFlags.NonPublic,null,new[]{typeof(string)},null).Invoke(null,new object[]{logPath}) as System.Collections.IList;
                Check(entries!=null && entries.Count==5,"outgoing decisions logged");
                object e0=entries[0], e3=entries[3], e4=entries[4];
                Check((string)e0.GetType().GetProperty("Mailbox").GetValue(e0,null)=="Ausgang","mailbox Ausgang logged");
                Check(((string)e3.GetType().GetProperty("Details").GetValue(e3,null)).StartsWith("Versand abgebrochen"),"cancel logged");
                Check(((string)e4.GetType().GetProperty("Details").GetValue(e4,null)).StartsWith("Trotzdem gesendet"),"override logged");
            } finally {Directory.Delete(outTemp,true);}

            Console.WriteLine("Outlook attachment collection passed: "+(IntPtr.Size==8?"x64":"x86"));
            return 0;
        } catch(Exception error) {Console.Error.WriteLine(error);return 1;}
    }
}
