using System;
using System.Collections.Generic;
using System.IO;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    internal static class Preview {
        [STAThread] private static int Main(string[] args) {
            int workerStatus;
            if(BoundedPdfWorker.TryRun(args,out workerStatus)) return workerStatus;
            if(HybridContainer.TryRun(args,out workerStatus)) return workerStatus;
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
                Application.Run(new ViewerForm(invoices,xsl) {
                    OutlookStatusToken=statusToken, ValidateOnOpen=checkOnOpen, PromptForValidationSelection=promptForCheckSelection
                });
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
            checkOnOpen=job.CanCheckImmediately(invoices.Count) && invoices[0].Document!=null;
            promptForCheckSelection=job.CheckOnOpen && !checkOnOpen;
            return invoices;
        }
    }
}
