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
                    if(new FileInfo(input).Length>InvoiceEngine.MaxMessage) throw new InvalidDataException("Die Datei ist zu groß.");
                    byte[] bytes=File.ReadAllBytes(input);
                    invoices=input.EndsWith(".eml",StringComparison.OrdinalIgnoreCase) ?
                        InvoiceEngine.ReadEml(bytes,true) : new List<Invoice>{InvoiceEngine.ReadInvoice(bytes,Path.GetFileName(input),false)};
                }
                if(invoices.Count==0) throw new InvalidDataException("Keine unterstützte Rechnung gefunden.");
                string xsl=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"shared","assets","assofattura.xsl");
                if(renderOnly) {
                    File.WriteAllText(args[args.Length-1],InvoiceEngine.Render(invoices[0],xsl));
                    return 0;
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
                MessageBox.Show(error is InvalidDataException ? error.Message : "Die Datei konnte nicht gelesen werden. Bitte eine gültige Rechnungsdatei auswählen.","E-Rechnungsviewer");
                return 1;
            }
        }
        private static IList<Invoice> ReadJob(string manifest,out bool checkOnOpen,out bool promptForCheckSelection) {
            List<Invoice> invoices=new List<Invoice>();
            // Validate the entire request before reading or cleaning its files.
            InvoiceJob job=JobProtocol.Read(manifest);
            string folder=Path.GetDirectoryName(Path.GetFullPath(manifest));
            int failures=0;
            string reason=null;
            try {
                foreach(InvoiceJobAttachment attachment in job.Attachments) {
                    try {
                        byte[] bytes=File.ReadAllBytes(Path.Combine(folder,attachment.File));
                        if(attachment.Eml) invoices.AddRange(InvoiceEngine.ReadEml(bytes,job.AllowAnySender,attachment.SenderMatches||attachment.ContainerSenderMatches));
                        else if(MailPolicy.IsInvoiceName(attachment.Name) && (job.AllowAnySender || attachment.SenderMatches || attachment.ContainerSenderMatches)) {
                            Invoice invoice=InvoiceEngine.ReadInvoice(bytes,attachment.Name,attachment.SenderMatches);
                            invoice.ContainerSenderMatches=attachment.ContainerSenderMatches && !invoice.SenderMatches;
                            invoices.Add(invoice);
                        }
                    } catch(Exception error) {failures++; if(error is InvalidDataException) reason=error.Message; Diagnostics.Write("preview attachment failed",error);}
                }
            } finally {JobProtocol.Clean(folder);}
            checkOnOpen=job.CanCheckImmediately(invoices.Count);
            promptForCheckSelection=job.CheckOnOpen && !checkOnOpen;
            if(failures>0 && invoices.Count==0) throw new InvalidDataException(reason ?? "Kein lesbarer Rechnungsanhang.");
            return invoices;
        }

    }
}
