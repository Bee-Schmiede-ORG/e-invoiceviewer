using System;
using System.IO;
using System.Text;
using UglyToad.PdfPig;

namespace EInvoiceViewer.OutlookClassic {
    internal static class HybridCompare {
        internal const int MaxPages=12;
        private const int MaxText=24000;
        internal static string ReadVisibleText(byte[] pdf) { return BoundedPdfWorker.ReadVisibleText(pdf); }
        internal static string ReadVisibleTextCore(byte[] pdf) {
            if(pdf==null || pdf.Length==0 || pdf.Length>20*1024*1024)
                throw new InvalidDataException("PDF für den Vergleich fehlt oder ist zu groß.");
            var result=new StringBuilder();
            bool hasText=false;
            using(var doc=PdfDocument.Open(pdf,new ParsingOptions {UseLenientParsing=false,MaxStackDepth=128})) {
                int pages=Math.Min(doc.NumberOfPages,MaxPages);
                for(int i=1;i<=pages && result.Length<MaxText;i++) {
                    string value=doc.GetPage(i).Text;
                    if(!String.IsNullOrWhiteSpace(value)) hasText=true;
                    int count=Math.Min(value.Length,MaxText-result.Length);
                    result.AppendLine().Append("Seite ").Append(i).AppendLine().Append(value,0,count).AppendLine();
                }
                if(doc.NumberOfPages>pages || result.Length>=MaxText)
                    result.AppendLine("[Anzeige gekürzt. Für die vollständige Sichtprüfung Original-PDF separat öffnen.]");
            }
            return hasText ? result.ToString() : "";
        }
    }
}
