using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Threading.Tasks;
using Windows.Data.Pdf;
using Windows.Storage;
using Windows.Storage.Streams;

namespace EInvoiceViewer.OutlookClassic {
    // The viewer receives only a raster image, never a PDF stream inside WebView2.
    internal static class PdfRaster {
        internal const int MaxEdge=1600;
        private const int MaxPng=12*1024*1024;
        private const string Input="00000000000000000000000000000001.bin";
        private const string Output="00000000000000000000000000000002.bin";
        private const string Metadata="00000000000000000000000000000003.bin";

        internal static Bitmap ReadPage(byte[] pdf,int index,out int pages) {
            if(pdf==null || pdf.Length==0 || pdf.Length>MailPolicy.MaxFile || index<0)
                throw new InvalidDataException("Ungültiger PDF-Vorschauauftrag.");
            string folder=JobProtocol.CreateFolder();
            try {
                File.WriteAllBytes(Path.Combine(folder,Input),pdf);
                BoundedPdfWorker.Run("--render-pdf "+BoundedPdfWorker.Quote(folder)+" "+index.ToString(CultureInfo.InvariantCulture));
                string metadata=Path.Combine(folder,Metadata), png=Path.Combine(folder,Output);
                if(new FileInfo(metadata).Length!=4) throw new InvalidDataException("Die Seitenzahl fehlt.");
                pages=BitConverter.ToInt32(File.ReadAllBytes(metadata),0);
                if(pages<=index) throw new InvalidDataException("Die Seitenzahl ist ungültig.");
                using(var stream=new FileStream(png,FileMode.Open,FileAccess.Read,FileShare.Read)) {
                    byte[] header=new byte[24];
                    if(stream.Length>MaxPng || stream.Read(header,0,header.Length)!=header.Length ||
                        header[0]!=137 || header[1]!=80 || header[2]!=78 || header[3]!=71 ||
                        header[12]!=73 || header[13]!=72 || header[14]!=68 || header[15]!=82 ||
                        !ValidEdge(header,16) || !ValidEdge(header,20))
                        throw new InvalidDataException("Ungültiges Vorschaubild.");
                    stream.Position=0;
                    using(var image=Image.FromStream(stream,false,true)) {
                        if(image.RawFormat.Guid!=ImageFormat.Png.Guid || image.Width>MaxEdge || image.Height>MaxEdge)
                            throw new InvalidDataException("Ungültiges Vorschaubild.");
                        return new Bitmap(image);
                    }
                }
            } finally { JobProtocol.Clean(folder); }
        }

        private static bool ValidEdge(byte[] header,int index) {
            int value=(header[index]<<24)|(header[index+1]<<16)|(header[index+2]<<8)|header[index+3];
            return value>0 && value<=MaxEdge;
        }

        // Called only by the separately launched, resource-bounded worker entry point.
        internal static void Render(string folder,string page) {
            string full=Path.GetFullPath(folder);
            Guid id;
            uint index;
            if(!String.Equals(Path.GetDirectoryName(full),JobProtocol.Root,StringComparison.OrdinalIgnoreCase) ||
                !Guid.TryParseExact(Path.GetFileName(full),"N",out id) ||
                !UInt32.TryParse(page,NumberStyles.None,CultureInfo.InvariantCulture,out index))
                throw new InvalidDataException("Ungültiger Vorschauauftrag.");
            string input=Path.Combine(full,Input);
            foreach(string path in new[]{JobProtocol.Root,full,input})
                if((File.GetAttributes(path)&System.IO.FileAttributes.ReparsePoint)!=0)
                    throw new InvalidDataException("Ungültiger Vorschaupfad.");
            if(new FileInfo(input).Length>MailPolicy.MaxFile) throw new InvalidDataException("Die PDF-Datei ist zu groß.");
            // The thread-pool runs MTA; no WinForms/WebView2 or viewer is started here.
            Task.Run(()=>RenderPageAsync(full,input,index)).GetAwaiter().GetResult();
        }

        private static async Task RenderPageAsync(string folder,string input,uint index) {
            StorageFile file=await StorageFile.GetFileFromPathAsync(input);
            PdfDocument document=await PdfDocument.LoadFromFileAsync(file);
            if(document.IsPasswordProtected || index>=document.PageCount)
                throw new InvalidDataException("Die PDF-Seite ist nicht verfügbar.");
            using(PdfPage page=document.GetPage(index))
            using(var target=new InMemoryRandomAccessStream()) {
                double width=page.Size.Width,height=page.Size.Height;
                double largest=Math.Max(width,height);
                if(Double.IsNaN(largest) || Double.IsInfinity(largest) || Math.Min(width,height)<=0)
                    throw new InvalidDataException("Ungültige Seitengröße.");
                var options=new PdfPageRenderOptions {
                    DestinationWidth=(uint)Math.Max(1,Math.Floor(width/largest*MaxEdge)),
                    DestinationHeight=(uint)Math.Max(1,Math.Floor(height/largest*MaxEdge)),
                    BitmapEncoderId=Windows.Graphics.Imaging.BitmapEncoder.PngEncoderId
                };
                await page.RenderToStreamAsync(target,options);
                if(target.Size==0 || target.Size>MaxPng) throw new InvalidDataException("Das Vorschaubild ist zu groß.");
                using(var reader=new DataReader(target.GetInputStreamAt(0))) {
                    uint size=(uint)target.Size;
                    if(await reader.LoadAsync(size)!=size) throw new EndOfStreamException();
                    var png=new byte[size];
                    reader.ReadBytes(png);
                    WriteNew(Path.Combine(folder,Output),png);
                }
                WriteNew(Path.Combine(folder,Metadata),BitConverter.GetBytes(checked((int)document.PageCount)));
            }
        }

        private static void WriteNew(string path,byte[] content) {
            using(var file=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                file.Write(content,0,content.Length);
        }
    }
}
