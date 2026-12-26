using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    internal static class Preview {
        [STAThread] private static int Main(string[] args) {
            int workerStatus;
            if(BoundedPdfWorker.TryRun(args,out workerStatus)) return workerStatus;
            if(HybridContainer.TryRun(args,out workerStatus)) return workerStatus;
            if(args.Length==3 && args[0]=="--workflow-check") {
                return RunWorkflowCheckCommand(args[1],args[2]);
            }
            if(args.Length==3 && args[0]=="--render-pdf") {
                try {PdfRaster.Render(args[1],args[2]);return 0;}
                catch(Exception error) {Diagnostics.Write("PDF raster worker failed",error);return 1;}
            }
            if(args.Length==2 && args[0]=="--pdf-preview-test") {
                try {
                    byte[] pdf=File.ReadAllBytes(args[1]);
                    int pages;
                    using(var first=PdfRaster.ReadPage(pdf,0,out pages))
                        if(pages!=2 || first.Height<=first.Width || first.GetPixel(first.Width/2,first.Height/2).R<200 ||
                           first.GetPixel(first.Width/2,first.Height/2).G>50) return 1;
                    using(var second=PdfRaster.ReadPage(pdf,1,out pages))
                        if(pages!=2 || second.Width<=second.Height) return 1;
                    try {using(var ignored=PdfRaster.ReadPage(pdf,2,out pages)) {} return 1;}
                    catch(InvalidDataException) {return 0;}
                } catch(Exception error) {Diagnostics.Write("PDF raster smoke failed",error);return 1;}
            }
            try {
                bool jobMode=args.Length>=2 && args[0]=="--job";
                bool renderOnly=(args.Length==3 && args[1]=="--render") || (jobMode && args.Length==4 && args[2]=="--render");
                // WinForms must be initialized before OpenFileDialog creates any HWND.
                if(!renderOnly) {
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                }
                if(args.Length==1 && args[0]=="--startup-test") {
                    // Exercise native window creation without displaying a window.
                    using(Form probe=new Form()) {
                        IntPtr handle=probe.Handle;
                        if(handle==IntPtr.Zero) throw new InvalidOperationException("Das Fenster konnte nicht geöffnet werden.");
                    }
                    return 0;
                }
                if(args.Length==1 && args[0]=="--check-updates") return ViewerForm.RunStandaloneUpdateCheck();
                if(args.Length==1 && args[0]=="--settings") {
                    WorkflowSettings settings=WorkflowConfigStore.Load();
                    SettingsHubForm.ShowHub(null,settings,null,null);
                    return 0;
                }
                if(args.Length==1 && args[0]=="--samples") {
                    string sampleXsl=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"shared","assets","assofattura.xsl");
                    var sampleList=new List<Invoice>();
                    sampleList.Add(InvoiceEngine.ReadInvoice(Encoding.UTF8.GetBytes(SampleInvoices.SampleUblXml),SampleInvoices.UblFileName,false));
                    sampleList.Add(InvoiceEngine.ReadInvoice(Encoding.UTF8.GetBytes(SampleInvoices.SampleCiiXml),SampleInvoices.CiiFileName,false));
                    sampleList[0].AttachmentKind="XRechnung UBL 3.0 (Beispiel)";
                    sampleList[1].AttachmentKind="ZUGFeRD / CII EN 16931 (Beispiel)";
                    for(int i=0;i<sampleList.Count;i++)
                        sampleList[i].AttachmentNotice="Synthetische Beispielrechnung (keine echten Daten).";
                    var sampleViewer=new ViewerForm(sampleList,sampleXsl) {
                        OpenSettingsHubCallback=owner=>{
                            WorkflowSettings settings=WorkflowConfigStore.Load();
                            SettingsHubForm.ShowHub(owner,settings,null,null);
                        }
                    };
                    Application.Run(sampleViewer);
                    return 0;
                }
                Guid value;
                Guid? statusToken=jobMode && args.Length==4 && args[2]=="--status-token" &&
                    Guid.TryParseExact(args[3],"N",out value) ? (Guid?)value : null;
                IList<Invoice> invoices;
                bool checkOnOpen=false, promptForCheckSelection=false;
                if(jobMode) {
                    Diagnostics.Write("preview job enter");
                    invoices=ReadJob(args[1],out checkOnOpen,out promptForCheckSelection);
                    Diagnostics.Write("preview job loaded");
                } else {
                    string input=null;
                    if(args.Length>0) input=args[0];
                    else using(OpenFileDialog picker=new OpenFileDialog {Filter="Rechnungen und Nachrichten|*.xml;*.p7m;*.pdf;*.eml",Title="Rechnung öffnen"}) {
                        if(picker.ShowDialog()!=DialogResult.OK) return 0;
                        input=picker.FileName;
                    }
                    invoices=LoadLocalFiles(new[]{input});
                }
                if(invoices.Count==0) throw new InvalidDataException("Keine unterstützte Rechnung gefunden.");
                string xsl=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"shared","assets","assofattura.xsl");
                if(renderOnly) {
                    foreach(var invoice in invoices) {
                        if(invoice.Document==null) continue;
                        File.WriteAllText(args[args.Length-1],InvoiceEngine.Render(invoice,xsl));
                        return 0;
                    }
                    throw new InvalidDataException("Keine unterstützte Rechnung gefunden.");
                }
                var viewer=new ViewerForm(invoices,xsl) {
                    OutlookStatusToken=statusToken,
                    ValidateOnOpen=checkOnOpen,
                    PromptForValidationSelection=promptForCheckSelection,
                    OpenSettingsHubCallback=owner=>{
                        WorkflowSettings settings=WorkflowConfigStore.Load();
                        SettingsHubForm.ShowHub(owner,settings,null,null);
                    }
                };
                Application.Run(viewer);
                return 0;
            } catch(Exception error) {
                Diagnostics.Write("preview failed",error);
                if((args.Length>=3 && args[args.Length-2]=="--render") || (args.Length==1 && args[0]=="--startup-test")) {
                    Console.Error.WriteLine(error.Message); return 1;
                }
                MessageBox.Show(error is InvalidDataException ? error.Message : "Die Datei konnte nicht gelesen werden. Bitte eine gültige Rechnungsdatei auswählen.",ProductInfo.Title);
                return 1;
            }
        }
        private static byte[] ReadLocalBounded(string path,long limit) {
            if(String.IsNullOrWhiteSpace(path) || path.StartsWith(@"\\",StringComparison.Ordinal))
                throw new InvalidDataException("Netzwerkpfade sind hier nicht zulässig.");
            string full=Path.GetFullPath(path);
            JobProtocol.LocalDirectory(Path.GetDirectoryName(full));
            FileAttributes attrs=File.GetAttributes(full);
            if((attrs&(FileAttributes.ReparsePoint|FileAttributes.Directory))!=0)
                throw new InvalidDataException("Unzulässige Datei oder symbolische Verknüpfung.");
            using(var stream=new FileStream(full,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                if(limit<0 || stream.Length>limit) throw new InvalidDataException("Die Datei ist zu groß.");
                byte[] buffer=new byte[(int)stream.Length];
                for(int offset=0;offset<buffer.Length;) {
                    int read=stream.Read(buffer,offset,buffer.Length-offset);
                    if(read==0) throw new InvalidDataException("Die Datei wurde während des Lesens verändert.");
                    offset+=read;
                }
                if(stream.ReadByte()!=-1) throw new InvalidDataException("Die Datei wurde während des Lesens verändert.");
                return buffer;
            }
        }
        internal static IList<Invoice> LoadLocalFiles(IEnumerable<string> paths) {
            var pathList=new List<string>();
            if(paths!=null) foreach(string path in paths) if(!String.IsNullOrWhiteSpace(path)) pathList.Add(path);
            var invoices=new List<Invoice>();
            long remaining=64L*1024*1024;
            bool multi=pathList.Count>1;
            foreach(string path in pathList) {
                if(invoices.Count>=200) break;
                bool isEml=path.EndsWith(".eml",StringComparison.OrdinalIgnoreCase);
                long limit=Math.Min(remaining,isEml ? InvoiceEngine.MaxMessage : InvoiceEngine.MaxFile);
                try {
                    byte[] bytes=ReadLocalBounded(path,limit);
                    remaining-=bytes.Length;
                    if(isEml) {
                        foreach(var part in InvoiceEngine.ReadEml(bytes,true,false,true)) {
                            if(invoices.Count>=200) break;
                            invoices.Add(part);
                        }
                    } else {
                        invoices.Add(ReadNamedInvoice(bytes,Path.GetFileName(path),false));
                    }
                } catch(Exception error) when(multi && (error is InvalidDataException || error is IOException || error is UnauthorizedAccessException ||
                    error is System.Xml.XmlException || error is System.Security.Cryptography.CryptographicException)) {
                    invoices.Add(new Invoice {Name=Path.GetFileName(path),AttachmentKind="Nicht klassifizierbarer Anhang",
                        AttachmentNotice="Die Datei konnte nicht sicher gelesen oder als Rechnung erkannt werden."});
                    Diagnostics.Write("local multi-file load skipped entry",error);
                }
            }
            MarkDuplicates(invoices);
            return invoices;
        }
        private static Invoice ReadNamedInvoice(byte[] bytes,string name,bool senderMatches) {
            try {
                Invoice invoice=InvoiceEngine.ReadInvoice(bytes,name,senderMatches);
                invoice.AttachmentKind=invoice.OriginalPdf!=null ? "PDF mit eingebettetem CII-XML" :
                    name.EndsWith(".p7m",StringComparison.OrdinalIgnoreCase) ? "CMS / P7M" :
                    GermanInvoice.IsSupported(invoice.Document.DocumentElement) ? "Rechnungs-XML (UBL/CII)" : "Andere XML-Rechnung";
                return invoice;
            } catch(InvalidDataException error) when(name.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase) && error.Message==BoundedPdfWorker.NoXml) {
                return new Invoice {Name=name,AttachmentKind="PDF ohne Rechnungs-XML",OriginalPdf=bytes,OriginalBytes=bytes,
                    AttachmentNotice="Nicht formal als E-Rechnung prüfbar; PDF-Bildvorschau auf ausdrücklichen Klick."};
            }
        }
        private static void MarkDuplicates(List<Invoice> invoices) {
            var originals=new Dictionary<string,int>(StringComparer.Ordinal);
            var xml=new Dictionary<string,List<int>>(StringComparer.Ordinal);
            for(int i=0;i<invoices.Count;i++) {
                Invoice item=invoices[i];
                if(item.OriginalBytes==null) continue;
                string hash=InvoiceEngine.Fingerprint(item.OriginalBytes);
                int prior;
                if(originals.TryGetValue(hash,out prior)) item.AttachmentNotice=String.Join(" ",new[]{item.AttachmentNotice,"Bytegleich mit Anhang "+(prior+1)+"."}).Trim();
                else originals.Add(hash,i);
                if(item.Document!=null && item.OriginalPdf==null && item.Name.EndsWith(".xml",StringComparison.OrdinalIgnoreCase)) {
                    List<int> indices;
                    if(!xml.TryGetValue(hash,out indices)) xml.Add(hash,indices=new List<int>());
                    indices.Add(i);
                }
            }
            for(int i=0;i<invoices.Count;i++) {
                Invoice item=invoices[i];
                List<int> indices;
                if(item.EmbeddedXmlFingerprint!=null && xml.TryGetValue(item.EmbeddedXmlFingerprint,out indices) && indices.Count==1) {
                    var note="Vorschlag: Eingebettetes XML von Anhang "+(i+1)+" ist bytegleich mit Anhang "+(indices[0]+1)+". PDF-Inhalt nicht abgeglichen.";
                    item.AttachmentNotice=(item.AttachmentNotice+" "+note).Trim();
                    invoices[indices[0]].AttachmentNotice=(invoices[indices[0]].AttachmentNotice+" "+note).Trim();
                }
            }
        }
        private static IList<Invoice> ReadJob(string manifest,out bool checkOnOpen,out bool promptForCheckSelection) {
            List<Invoice> invoices=new List<Invoice>();
            InvoiceJob job=JobProtocol.Read(manifest);
            string folder=Path.GetDirectoryName(Path.GetFullPath(manifest));
            long remaining=64L*1024*1024;
            try {
                foreach(InvoiceJobAttachment attachment in job.Attachments) {
                    if(invoices.Count>=200) break;
                    if(attachment.Unavailable!=null) {
                        string kind=attachment.Unavailable=="other" ? "Sonstiger Anhang" :
                            attachment.Unavailable=="message" ? "Eingebettete Nachricht ohne erkennbare Rechnung" : "Nicht klassifizierbarer Anhang";
                        invoices.Add(new Invoice {Name=attachment.Name,AttachmentKind=kind,
                            AttachmentNotice=attachment.Unavailable=="limit" ? "Größenlimit überschritten." : "Der Anhang bleibt in Outlook verfügbar."});
                        continue;
                    }
                    try {
                        byte[] bytes=JobProtocol.ReadAttachment(folder,attachment,remaining);
                        remaining-=bytes.Length;
                        if(attachment.Eml) {
                            var parts=InvoiceEngine.ReadEml(bytes,job.AllowAnySender,attachment.SenderMatches||attachment.ContainerSenderMatches,true);
                            if(parts.Count==0) invoices.Add(new Invoice {Name=attachment.Name,AttachmentKind="Nachricht ohne erkennbare Rechnung"});
                            else foreach(var part in parts) {
                                if(invoices.Count>=200) break;
                                if(part.Document!=null) part.AttachmentKind=part.OriginalPdf!=null ? "PDF mit eingebettetem CII-XML" :
                                    part.Name.EndsWith(".p7m",StringComparison.OrdinalIgnoreCase) ? "CMS / P7M" :
                                    GermanInvoice.IsSupported(part.Document.DocumentElement) ? "Rechnungs-XML (UBL/CII)" : "Andere XML-Rechnung";
                                invoices.Add(part);
                            }
                        } else if(MailPolicy.IsInvoiceName(attachment.Name) && (job.AllowAnySender || attachment.SenderMatches || attachment.ContainerSenderMatches)) {
                            Invoice invoice=ReadNamedInvoice(bytes,attachment.Name,attachment.SenderMatches);
                            invoice.ContainerSenderMatches=attachment.ContainerSenderMatches && !invoice.SenderMatches;
                            invoices.Add(invoice);
                        }
                    } catch(Exception error) {
                        invoices.Add(new Invoice {Name=attachment.Name,AttachmentKind="Nicht klassifizierbarer Anhang",
                            AttachmentNotice="Der Anhang konnte nicht sicher gelesen oder als Rechnung erkannt werden."});
                        Diagnostics.Write("preview attachment failed",error);
                    }
                }
            } finally {JobProtocol.Clean(folder);}
            MarkDuplicates(invoices);
            int realCount=0;
            Invoice firstReal=null;
            for(int i=0;i<invoices.Count;i++) {
                if(invoices[i]!=null && invoices[i].AttachmentKind!="Sonstiger Anhang") {
                    realCount++;
                    if(firstReal==null) firstReal=invoices[i];
                }
            }
            checkOnOpen=job.CanCheckImmediately(realCount) && firstReal!=null && firstReal.Document!=null;
            promptForCheckSelection=job.CheckOnOpen && !checkOnOpen;
            return invoices;
        }

        private sealed class WorkflowCandidate {
            internal Invoice Invoice;
            internal CheckReport Report;
            internal WorkflowDecision Decision;
            internal WorkflowAttachmentResult AttachmentResult;
            internal int Position;
        }

        private static int RunWorkflowCheckCommand(string requestPath,string resultPath) {
            try {
                WorkflowCheckRequest request=WorkflowCheckProtocol.ReadRequest(requestPath);
                WorkflowCheckResult result=ExecuteWorkflowCheck(request);
                WorkflowCheckProtocol.WriteResult(resultPath,result);
                return 0;
            } catch(Exception error) {
                Diagnostics.Write("workflow-check worker failed",error);
                try {
                    if(!String.IsNullOrWhiteSpace(resultPath))
                        WorkflowCheckProtocol.WriteResult(resultPath,WorkflowCheckResult.CreateError(error.Message));
                } catch(Exception writeError) {
                    Diagnostics.Write("workflow-check error result write failed",writeError);
                }
                return 1;
            }
        }

        private static WorkflowCheckResult ExecuteWorkflowCheck(WorkflowCheckRequest request) {
            request.EnsureDefaults();
            var result=new WorkflowCheckResult {
                ProtocolVersion=WorkflowCheckResult.CurrentProtocolVersion
            };

            string xslPath=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"shared","assets","assofattura.xsl");
            var candidates=new List<WorkflowCandidate>();
            long remainingBytes=64L*1024*1024;
            int position=0;

            for(int i=0;i<request.AttachmentPaths.Count && candidates.Count<WorkflowCheckProtocol.MaxAttachmentEntries;i++) {
                string path=request.AttachmentPaths[i];
                string displayName=i<request.AttachmentNames.Count && !String.IsNullOrWhiteSpace(request.AttachmentNames[i])
                    ? request.AttachmentNames[i]
                    : Path.GetFileName(path);
                bool isEml=displayName.EndsWith(".eml",StringComparison.OrdinalIgnoreCase);
                long limit=Math.Min(remainingBytes,isEml ? InvoiceEngine.MaxMessage : InvoiceEngine.MaxFile);
                try {
                    byte[] bytes=ReadLocalBounded(path,limit);
                    remainingBytes-=bytes.Length;
                    if(isEml) {
                        var parts=InvoiceEngine.ReadEml(bytes,true,false,true);
                        for(int p=0;p<parts.Count && candidates.Count<WorkflowCheckProtocol.MaxAttachmentEntries;p++) {
                            Invoice part=parts[p];
                            if(part==null || part.Document==null) continue;
                            candidates.Add(new WorkflowCandidate {Invoice=part,Position=++position});
                        }
                    } else {
                        Invoice inv=ReadNamedInvoice(bytes,displayName,false);
                        if(inv!=null && inv.Document!=null) {
                            candidates.Add(new WorkflowCandidate {Invoice=inv,Position=++position});
                        }
                    }
                } catch(Exception error) when(error is InvalidDataException || error is IOException || error is UnauthorizedAccessException ||
                    error is System.Xml.XmlException || error is CryptographicException || error is ArgumentException) {
                    Diagnostics.Write("workflow-check skipped non-invoice attachment: "+displayName,error);
                }
            }

            bool anyValidWithWarnings=false;
            for(int i=0;i<candidates.Count;i++) {
                WorkflowCandidate item=candidates[i];
                Invoice inv=item.Invoice;
                result.InvoiceCount++;

                CheckReport report=ValidateWorkflowInvoice(inv);
                WorkflowDecision decision=ValidationDecisionEvaluator.Evaluate(report,request.Criteria);
                string attOutcome=MapDecisionKindToOutcome(decision.Kind);
                item.Report=report;
                item.Decision=decision;

                var attResult=new WorkflowAttachmentResult {
                    AttachmentName=inv.Name??"",
                    Outcome=attOutcome,
                    Profile=report!=null ? (report.Profile??"") : "",
                    ErrorCount=decision.EffectiveErrorCount,
                    WarningCount=decision.EffectiveWarningCount,
                    HintCount=decision.EffectiveHintCount,
                    Summary=BuildAttachmentSummary(decision,report)
                };

                if(inv.Document!=null && GermanInvoice.IsSupported(inv.Document.DocumentElement)) {
                    InvoiceMetadata meta=GermanInvoice.ReadMetadata(inv.Document.DocumentElement);
                    attResult.InvoiceNumber=meta.InvoiceNumber??"";
                    attResult.SellerName=meta.SellerName??"";
                    attResult.InvoiceDateIso=meta.InvoiceDateIso??"";
                    attResult.FormatLabel=meta.FormatLabel??"";
                }

                if(attOutcome==WorkflowCheckOutcomes.Valid) {
                    result.ValidCount++;
                } else if(attOutcome==WorkflowCheckOutcomes.ValidWithWarnings) {
                    result.ValidCount++;
                    anyValidWithWarnings=true;
                } else if(attOutcome==WorkflowCheckOutcomes.Invalid) {
                    result.InvalidCount++;
                } else if(attOutcome==WorkflowCheckOutcomes.NotValidatable) {
                    result.NotValidatableCount++;
                }

                item.AttachmentResult=attResult;
                result.PerAttachmentResults.Add(attResult);
            }

            if(result.InvoiceCount==0) {
                result.Outcome=WorkflowCheckOutcomes.NoInvoice;
            } else if(result.InvalidCount>0) {
                result.Outcome=WorkflowCheckOutcomes.Invalid;
            } else if(result.NotValidatableCount>0) {
                result.Outcome=WorkflowCheckOutcomes.NotValidatable;
            } else if(anyValidWithWarnings) {
                result.Outcome=WorkflowCheckOutcomes.ValidWithWarnings;
            } else if(result.ValidCount>0) {
                result.Outcome=WorkflowCheckOutcomes.Valid;
            } else {
                result.Outcome=WorkflowCheckOutcomes.NoInvoice;
            }

            StorageTemplate activeSaveInvoice=SelectWorkflowInvoiceStorage(request,result.Outcome);
            if(activeSaveInvoice!=null && activeSaveInvoice.Enabled && !String.IsNullOrWhiteSpace(activeSaveInvoice.FolderPath)) {
                SaveWorkflowInvoices(request,result,candidates,activeSaveInvoice,xslPath);
            }

            MailStorageOptions activeSaveMail=SelectWorkflowMailStorage(request,result.Outcome);
            if(request.GenerateMailPdf && activeSaveMail!=null && activeSaveMail.Enabled && activeSaveMail.SaveAsPdf) {
                SaveWorkflowMailPdf(request,result,candidates,activeSaveMail,activeSaveInvoice);
            }

            result.Summary=BuildWorkflowSummary(result);
            result.PlainNote=BuildWorkflowPlainNote(result,request.WriteResultWithDetails);
            result.HtmlBanner=BuildWorkflowHtmlBanner(result,request.WriteResultWithDetails);
            result.EnsureDefaults();
            return result;
        }

        private static CheckReport ValidateWorkflowInvoice(Invoice invoice) {
            try {
                if(invoice.OriginalPdf!=null) {
                    return HybridValidation.Check(invoice.OriginalPdf);
                }
                if(invoice.Document!=null && GermanInvoice.IsSupported(invoice.Document.DocumentElement) &&
                   invoice.Name!=null && invoice.Name.EndsWith(".xml",StringComparison.OrdinalIgnoreCase)) {
                    byte[] bytes=invoice.OriginalBytes;
                    if(bytes==null || bytes.Length==0 || bytes.Length>InvoiceEngine.MaxFile)
                        return new CheckReport(CheckStatus.Technical,InvoiceValidation.KositProfile,"Originaldatei fehlt oder überschreitet das Größenlimit.");
                    using(var stream=new MemoryStream(bytes,false))
                        return InvoiceValidation.Run(bytes,false,InvoiceValidation.ReadSafe(stream),BoundedPdfWorker.RunJava);
                }
                return new CheckReport(CheckStatus.Technical,"Lokale Prüfung",
                    "Die optionale Regelprüfung unterstützt XRechnung-XML und Hybrid-PDF, keine Legacy- oder CMS-Dateien.");
            } catch(Exception error) {
                Diagnostics.Write("workflow-check validation item failed",error);
                return new CheckReport(CheckStatus.Technical,InvoiceValidation.KositProfile,"Die lokale Prüfung konnte nicht abgeschlossen werden.");
            }
        }

        private static string MapDecisionKindToOutcome(WorkflowDecisionKind kind) {
            switch(kind) {
                case WorkflowDecisionKind.Valid: return WorkflowCheckOutcomes.Valid;
                case WorkflowDecisionKind.ValidWithWarnings: return WorkflowCheckOutcomes.ValidWithWarnings;
                case WorkflowDecisionKind.Invalid: return WorkflowCheckOutcomes.Invalid;
                case WorkflowDecisionKind.NotValidatable: return WorkflowCheckOutcomes.NotValidatable;
                default: return WorkflowCheckOutcomes.NoInvoice;
            }
        }

        private static StorageTemplate SelectWorkflowInvoiceStorage(WorkflowCheckRequest request,string outcome) {
            switch(WorkflowCheckOutcomes.Normalize(outcome)) {
                case WorkflowCheckOutcomes.Valid:
                case WorkflowCheckOutcomes.ValidWithWarnings:
                    return request.SaveInvoice;
                case WorkflowCheckOutcomes.Invalid:
                    return request.InvalidSaveInvoice;
                default:
                    return null;
            }
        }

        private static MailStorageOptions SelectWorkflowMailStorage(WorkflowCheckRequest request,string outcome) {
            switch(WorkflowCheckOutcomes.Normalize(outcome)) {
                case WorkflowCheckOutcomes.Valid:
                case WorkflowCheckOutcomes.ValidWithWarnings:
                    return request.SaveMail;
                case WorkflowCheckOutcomes.Invalid:
                    return request.InvalidSaveMail;
                case WorkflowCheckOutcomes.NoInvoice:
                    return request.NoInvoiceSaveMail;
                default:
                    return null;
            }
        }

        private static void SaveWorkflowInvoices(
            WorkflowCheckRequest request,
            WorkflowCheckResult result,
            List<WorkflowCandidate> candidates,
            StorageTemplate template,
            string xslPath) {
            string baseFolder=template.FolderPath.Trim();
            string filePattern=String.IsNullOrWhiteSpace(template.FileNamePattern)
                ? StorageTemplate.DefaultFileNamePattern
                : template.FileNamePattern;

            for(int i=0;i<candidates.Count;i++) {
                WorkflowCandidate cand=candidates[i];
                Invoice inv=cand.Invoice;
                if(inv==null || inv.OriginalBytes==null || inv.OriginalBytes.Length==0) continue;

                try {
                    PlaceholderContext ctx=BuildWorkflowContext(request.OutputBaseContext,inv,cand.AttachmentResult.Outcome,cand.Position);
                    bool isHybrid=inv.OriginalPdf!=null;
                    string ext=ValidationReportExport.OriginalExtension(inv.Name,isHybrid);
                    string resolved=InvoicePlaceholders.ResolveTargetPath(
                        baseFolder,template.SubFolderPattern,filePattern,ext,ctx,inv.Name);
                    string targetDir=Path.GetDirectoryName(resolved);
                    string stem=Path.GetFileNameWithoutExtension(resolved);
                    WorkflowConfigStore.EnsureDirectoryChainSafe(targetDir,true);
                    JobProtocol.LocalDirectory(targetDir);

                    bool wantReport=template.SaveValidationReportPdf && cand.Report!=null;
                    bool wantViz=template.SaveDataVisualizationPdf && inv.Document!=null;
                    bool wantXml=template.SaveEmbeddedZugferdXml && isHybrid;

                    string originalPath,reportPath,vizPath,xmlPath;
                    ValidationReportExport.AvailableBundlePaths(
                        targetDir,stem,ext,wantReport,wantViz,wantXml,
                        out originalPath,out reportPath,out vizPath,out xmlPath);

                    ValidationReportExport.SaveBytesWithoutOverwrite(originalPath,inv.OriginalBytes);
                    AddSavedFile(result,cand.AttachmentResult,originalPath,false);

                    if(wantReport && reportPath!=null) {
                        SaveWorkflowReportPdf(cand.Report,inv,isHybrid,reportPath,result,cand.AttachmentResult);
                    }
                    if(wantViz && vizPath!=null) {
                        string vizHtml=GermanInvoice.IsSupported(inv.Document.DocumentElement)
                            ? GermanInvoice.Render(inv.Document.DocumentElement,false)
                            : InvoiceEngine.Render(inv,xslPath);
                        string vizError;
                        if(HtmlPdfExporter.TryRenderHtmlToPdf(vizHtml,vizPath,out vizError)) {
                            AddSavedFile(result,cand.AttachmentResult,vizPath,false);
                        } else if(!String.IsNullOrEmpty(vizError)) {
                            Diagnostics.Write("workflow-check visualization PDF skipped: "+vizError);
                        }
                    }
                    if(wantXml && xmlPath!=null) {
                        byte[] embeddedXml=BoundedPdfWorker.ExtractXml(inv.OriginalPdf);
                        if(embeddedXml!=null && embeddedXml.Length>0) {
                            ValidationReportExport.SaveBytesWithoutOverwrite(xmlPath,embeddedXml);
                            AddSavedFile(result,cand.AttachmentResult,xmlPath,false);
                        }
                    }
                } catch(Exception error) {
                    Diagnostics.Write("workflow-check save invoice failed",error);
                    if(String.IsNullOrEmpty(cand.AttachmentResult.ErrorMessage))
                        cand.AttachmentResult.ErrorMessage="Ablage fehlgeschlagen: "+error.Message;
                }
            }
        }

        private static void SaveWorkflowReportPdf(
            CheckReport report,
            Invoice invoice,
            bool isHybrid,
            string reportPath,
            WorkflowCheckResult result,
            WorkflowAttachmentResult attResult) {
            bool cii=invoice.Document!=null && GermanInvoice.IsCii(invoice.Document.DocumentElement);
            string documentType=isHybrid ? "ZUGFeRD / Factur-X (Hybrid-PDF)" : cii ? "XML-Rechnung (CII)" : "XML-Rechnung (UBL)";
            var metadata=new List<KeyValuePair<string,string>>();
            metadata.Add(new KeyValuePair<string,string>("Datei",InvoiceEngine.SafeName(invoice.Name)));
            metadata.Add(new KeyValuePair<string,string>("SHA-256 (Original)",ComputeWorkflowSha256(invoice.OriginalBytes??invoice.OriginalPdf)));
            metadata.Add(new KeyValuePair<string,string>("Dokumenttyp",documentType));
            metadata.Add(new KeyValuePair<string,string>("XML-Syntax",cii ? "UN/CEFACT CII" : "OASIS UBL"));
            metadata.Add(new KeyValuePair<string,string>("Zeitpunkt",DateTime.Now.ToString("dd.MM.yyyy HH:mm:ss zzz",CultureInfo.InvariantCulture)));
            string[] identity=invoice.Document!=null ? GermanInvoice.ReadReportMetadata(invoice.Document.DocumentElement) : new string[3];
            if(!String.IsNullOrEmpty(identity[0])) metadata.Add(new KeyValuePair<string,string>("Rechnungssteller",identity[0]));
            if(!String.IsNullOrEmpty(identity[1])) metadata.Add(new KeyValuePair<string,string>("Rechnungsnummer",identity[1]));
            if(!String.IsNullOrEmpty(identity[2])) metadata.Add(new KeyValuePair<string,string>("Rechnungsdatum",identity[2]));
            metadata.Add(new KeyValuePair<string,string>("Prüfwerkzeug / Profil",report.Profile??""));
            metadata.Add(new KeyValuePair<string,string>("Anwendung",ProductInfo.Title+" "+ProductInfo.Version+" · "+ProductInfo.Publisher));

            var overview=ValidationOverview.Create(report,isHybrid);
            string html=HtmlPdfExporter.BuildValidationReportHtml(report,metadata,overview,isHybrid);
            string pdfError;
            if(HtmlPdfExporter.TryRenderHtmlToPdf(html,reportPath,out pdfError)) {
                AddSavedFile(result,attResult,reportPath,true);
                return;
            }
            if(ValidationReportPrint.IsPdfPrinterAvailable()) {
                var plain=new StringBuilder(ProductInfo.Title+" · "+ProductInfo.Version+"\r\n\r\n");
                foreach(var kv in metadata) plain.Append(kv.Key).Append(": ").AppendLine(kv.Value);
                plain.AppendLine().Append(report.Text);
                ValidationReportExport.SavePdfWithoutOverwrite(reportPath,target=>ValidationReportPrint.PrintToPdfFile(plain.ToString(),target));
                AddSavedFile(result,attResult,reportPath,true);
            } else if(!String.IsNullOrEmpty(pdfError)) {
                Diagnostics.Write("workflow-check report PDF unavailable: "+pdfError);
            }
        }

        private static void SaveWorkflowMailPdf(
            WorkflowCheckRequest request,
            WorkflowCheckResult result,
            List<WorkflowCandidate> candidates,
            MailStorageOptions mailOpts,
            StorageTemplate fallbackInvoiceStorage) {
            string folder=!String.IsNullOrWhiteSpace(mailOpts.FolderPath)
                ? mailOpts.FolderPath.Trim()
                : (fallbackInvoiceStorage!=null && !String.IsNullOrWhiteSpace(fallbackInvoiceStorage.FolderPath)
                    ? fallbackInvoiceStorage.FolderPath.Trim()
                    : "");
            if(folder.Length==0) return;

            try {
                Invoice firstInv=candidates.Count>0 ? candidates[0].Invoice : null;
                PlaceholderContext ctx=BuildWorkflowContext(request.OutputBaseContext,firstInv,result.Outcome,1);
                string pattern=!String.IsNullOrWhiteSpace(mailOpts.FileNamePattern) ? mailOpts.FileNamePattern : "{Empfangsdatum}_{Betreff}";
                string fallback=!String.IsNullOrWhiteSpace(request.MailSubject) ? request.MailSubject : "Nachricht";
                string targetPath=InvoicePlaceholders.ResolveTargetPath(folder,mailOpts.SubFolderPattern,pattern,".pdf",ctx,fallback);
                string targetDir=Path.GetDirectoryName(targetPath);
                WorkflowConfigStore.EnsureDirectoryChainSafe(targetDir,true);
                JobProtocol.LocalDirectory(targetDir);

                string mailHtml=HtmlPdfExporter.BuildMailHtml(
                    request.MailSubject,request.MailSender,request.MailRecipients,request.MailReceivedIso,request.MailBody,request.MailIsHtml);
                string err;
                bool embed=mailOpts.EmbedAttachmentsInPdf && request.MailPdfAttachmentPaths!=null && request.MailPdfAttachmentPaths.Count>0;
                if(embed) {
                    string stagedMailPdf=Path.Combine(targetDir,".bs-mail-"+Guid.NewGuid().ToString("N").Substring(0,12)+".pdf");
                    try {
                        if(HtmlPdfExporter.TryRenderHtmlToPdf(mailHtml,stagedMailPdf,out err)) {
                            var attachInputs=new List<PdfAttachmentInput>();
                            for(int i=0;i<request.MailPdfAttachmentPaths.Count && attachInputs.Count<PdfPostProcessor.MaxEmbeddedFiles;i++) {
                                string p=request.MailPdfAttachmentPaths[i];
                                if(String.IsNullOrWhiteSpace(p) || !File.Exists(p)) continue;
                                string n=request.MailPdfAttachmentNames!=null && i<request.MailPdfAttachmentNames.Count && !String.IsNullOrWhiteSpace(request.MailPdfAttachmentNames[i])
                                    ? request.MailPdfAttachmentNames[i] : Path.GetFileName(p);
                                attachInputs.Add(new PdfAttachmentInput {SourcePath=p,FileName=n});
                            }
                            PdfPostProcessor.EmbedAttachmentsToFile(stagedMailPdf,targetPath,attachInputs);
                            AddSavedFile(result,null,targetPath,false);
                        } else if(!String.IsNullOrEmpty(err)) {
                            Diagnostics.Write("workflow-check mail PDF with attachments unavailable: "+err);
                        }
                    } finally {
                        try { if(File.Exists(stagedMailPdf)) File.Delete(stagedMailPdf); } catch(IOException) {} catch(UnauthorizedAccessException) {}
                    }
                } else if(HtmlPdfExporter.TryRenderHtmlToPdf(mailHtml,targetPath,out err)) {
                    AddSavedFile(result,null,targetPath,false);
                } else if(ValidationReportPrint.IsPdfPrinterAvailable()) {
                    string plainMail="Betreff: "+request.MailSubject+"\r\nVon: "+request.MailSender+"\r\nAn: "+request.MailRecipients+
                        "\r\nEmpfangen: "+request.MailReceivedIso+"\r\n\r\n"+(request.MailBody??"");
                    ValidationReportExport.SavePdfWithoutOverwrite(targetPath,target=>ValidationReportPrint.PrintToPdfFile(plainMail,target));
                    AddSavedFile(result,null,targetPath,false);
                } else if(!String.IsNullOrEmpty(err)) {
                    Diagnostics.Write("workflow-check mail PDF unavailable: "+err);
                }
            } catch(Exception error) {
                Diagnostics.Write("workflow-check mail PDF failed",error);
            }
        }

        private static PlaceholderContext BuildWorkflowContext(WorkflowPlaceholderContext baseDto,Invoice invoice,string outcome,int position) {
            PlaceholderContext ctx=baseDto!=null ? baseDto.ToPlaceholderContext() : new PlaceholderContext();
            ctx.ValidationResult=WorkflowCheckOutcomes.GermanLabel(outcome);
            ctx.AttachmentPosition=position.ToString(CultureInfo.InvariantCulture);
            if(invoice!=null) {
                string name=invoice.Name??"";
                ctx.AttachmentName=name;
                string ext=Path.GetExtension(name);
                ctx.AttachmentExtension=String.IsNullOrEmpty(ext) ? "" : ext.TrimStart('.');
                if(invoice.Document!=null && GermanInvoice.IsSupported(invoice.Document.DocumentElement)) {
                    InvoiceMetadata meta=GermanInvoice.ReadMetadata(invoice.Document.DocumentElement);
                    if(!String.IsNullOrWhiteSpace(meta.SellerName)) ctx.SellerName=meta.SellerName;
                    if(!String.IsNullOrWhiteSpace(meta.SellerVatId)) ctx.SellerVatId=meta.SellerVatId;
                    if(!String.IsNullOrWhiteSpace(meta.BuyerName)) ctx.BuyerName=meta.BuyerName;
                    if(!String.IsNullOrWhiteSpace(meta.BuyerReference)) ctx.BuyerReference=meta.BuyerReference;
                    if(!String.IsNullOrWhiteSpace(meta.InvoiceNumber)) ctx.InvoiceNumber=meta.InvoiceNumber;
                    if(!String.IsNullOrWhiteSpace(meta.InvoiceDateIso)) ctx.InvoiceDateIso=meta.InvoiceDateIso;
                    if(!String.IsNullOrWhiteSpace(meta.DueDateIso)) ctx.DueDateIso=meta.DueDateIso;
                    if(!String.IsNullOrWhiteSpace(meta.InvoiceKind)) ctx.InvoiceKind=meta.InvoiceKind;
                    if(!String.IsNullOrWhiteSpace(meta.FormatLabel)) ctx.FormatLabel=meta.FormatLabel;
                    if(!String.IsNullOrWhiteSpace(meta.OrderNumber)) ctx.OrderNumber=meta.OrderNumber;
                    if(!String.IsNullOrWhiteSpace(meta.Currency)) ctx.Currency=meta.Currency;
                    if(!String.IsNullOrWhiteSpace(meta.NetAmount)) ctx.NetAmount=meta.NetAmount;
                    if(!String.IsNullOrWhiteSpace(meta.GrossAmount)) ctx.GrossAmount=meta.GrossAmount;
                    if(!String.IsNullOrWhiteSpace(meta.PayableAmount)) ctx.PayableAmount=meta.PayableAmount;
                }
            }
            return ctx;
        }

        private static void AddSavedFile(WorkflowCheckResult result,WorkflowAttachmentResult attResult,string path,bool isReport) {
            if(String.IsNullOrWhiteSpace(path)) return;
            if(result.SavedFiles.Count<WorkflowCheckProtocol.MaxSavedFiles) result.SavedFiles.Add(path);
            if(isReport && result.ReportFiles.Count<WorkflowCheckProtocol.MaxSavedFiles) result.ReportFiles.Add(path);
            if(attResult!=null && attResult.SavedFiles.Count<WorkflowCheckProtocol.MaxSavedFiles) attResult.SavedFiles.Add(path);
        }

        private static string ComputeWorkflowSha256(byte[] data) {
            if(data==null || data.Length==0) return "";
            using(var sha=SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(data)).Replace("-","").ToLowerInvariant();
        }

        private static string BuildAttachmentSummary(WorkflowDecision decision,CheckReport report) {
            if(decision!=null && decision.Reasons.Count>0) return decision.Summary+": "+String.Join(" ",decision.Reasons);
            return report!=null ? report.SummaryWithCounts : "Keine E-Rechnung";
        }

        private static string BuildWorkflowSummary(WorkflowCheckResult result) {
            if(result.InvoiceCount==0) return "Keine E-Rechnungsanhänge in der E-Mail gefunden.";
            return WorkflowCheckOutcomes.GermanLabel(result.Outcome)+": "+
                result.InvoiceCount+" E-Rechnung(en) ("+
                result.ValidCount+" gültig, "+result.InvalidCount+" ungültig, "+result.NotValidatableCount+" nicht prüfbar).";
        }

        private static string BuildWorkflowPlainNote(WorkflowCheckResult result,bool includeDetails) {
            var sb=new StringBuilder();
            sb.AppendLine(OutlookMailActions.NoteMarker);
            sb.Append(ProductInfo.Title).Append(" · Ergebnis: ").AppendLine(WorkflowCheckOutcomes.GermanLabel(result.Outcome));
            if(!String.IsNullOrWhiteSpace(result.Summary)) sb.AppendLine(result.Summary);
            if(includeDetails && result.PerAttachmentResults.Count>0) {
                foreach(var att in result.PerAttachmentResults) {
                    sb.Append("- ").Append(att.AttachmentName).Append(": ").Append(WorkflowCheckOutcomes.GermanLabel(att.Outcome));
                    if(!String.IsNullOrWhiteSpace(att.Summary)) sb.Append(" (").Append(att.Summary).Append(")");
                    sb.AppendLine();
                }
            }
            sb.Append("Formale Prüfung; keine Aussage zu Echtheit, Zahlung oder rechtlicher Freigabe.");
            return sb.ToString();
        }

        private static string EscapeHtmlText(string text) {
            if(String.IsNullOrEmpty(text)) return "";
            var sb=new StringBuilder(text.Length+16);
            for(int i=0;i<text.Length;i++) {
                char c=text[i];
                switch(c) {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\'': sb.Append("&#39;"); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }

        private static string BuildWorkflowHtmlBanner(WorkflowCheckResult result,bool includeDetails) {
            string borderColor=result.Outcome==WorkflowCheckOutcomes.Valid || result.Outcome==WorkflowCheckOutcomes.ValidWithWarnings
                ? "#15643F"
                : (result.Outcome==WorkflowCheckOutcomes.Invalid ? "#A52424" : "#B8862B");
            string bgColor=result.Outcome==WorkflowCheckOutcomes.Valid || result.Outcome==WorkflowCheckOutcomes.ValidWithWarnings
                ? "#E8F4EE"
                : (result.Outcome==WorkflowCheckOutcomes.Invalid ? "#FBEAEA" : "#F9F6EE");
            var sb=new StringBuilder();
            sb.Append("<div style=\"margin:0 0 12px 0;padding:10px 14px;background:").Append(bgColor)
                .Append(";border:1px solid #C8BFAB;border-left:4px solid ").Append(borderColor)
                .Append(";color:#191B1F;font-family:Segoe UI,Arial,sans-serif;font-size:12px;line-height:1.45;\">");
            sb.Append("<div><strong>").Append(EscapeHtmlText(OutlookMailActions.NoteMarker)).Append("</strong></div>");
            sb.Append("<div>").Append(EscapeHtmlText(ProductInfo.Title+" · "+WorkflowCheckOutcomes.GermanLabel(result.Outcome)))
                .Append("</div>");
            if(!String.IsNullOrWhiteSpace(result.Summary)) {
                sb.Append("<div>").Append(EscapeHtmlText(result.Summary)).Append("</div>");
            }
            if(includeDetails && result.PerAttachmentResults.Count>0) {
                sb.Append("<ul style=\"margin:6px 0 4px 18px;padding:0;\">");
                foreach(var att in result.PerAttachmentResults) {
                    sb.Append("<li>").Append(EscapeHtmlText(att.AttachmentName+": "+WorkflowCheckOutcomes.GermanLabel(att.Outcome)));
                    if(!String.IsNullOrWhiteSpace(att.Summary))
                        sb.Append(" – ").Append(EscapeHtmlText(att.Summary));
                    sb.Append("</li>");
                }
                sb.Append("</ul>");
            }
            sb.Append("<div style=\"font-size:11px;color:#585247;margin-top:4px;\">Formale Prüfung; keine Aussage zu Echtheit, Zahlung oder rechtlicher Freigabe.</div>");
            sb.Append("</div>");
            return sb.ToString();
        }
    }
}
