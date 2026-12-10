using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using UglyToad.PdfPig;

namespace EInvoiceViewer.OutlookClassic {
    internal static class HybridInvoice {
        private static bool IsInvoiceName(string name) {
            return String.Equals(name,"factur-x.xml",StringComparison.OrdinalIgnoreCase) ||
                String.Equals(name,"zugferd-invoice.xml",StringComparison.OrdinalIgnoreCase) ||
                String.Equals(name,"zugferd.xml",StringComparison.OrdinalIgnoreCase) ||
                String.Equals(name,"xrechnung.xml",StringComparison.OrdinalIgnoreCase);
        }
        internal static byte[] Extract(byte[] pdf) {
            if(pdf.Length>20*1024*1024 || pdf.Length<8 || Encoding.ASCII.GetString(pdf,0,5)!="%PDF-")
                throw new InvalidDataException("Beschädigtes, unbekanntes oder zu großes PDF.");
            byte[] result=null;
            try {
                using(var document=PdfDocument.Open(pdf,new ParsingOptions {UseLenientParsing=false,MaxStackDepth=128})) {
                    IReadOnlyList<UglyToad.PdfPig.Content.EmbeddedFile> files;
                    if(document.Advanced.TryGetEmbeddedFiles(out files)) {
                        if(files.Count>32) throw new InvalidDataException("Zu viele eingebettete PDF-Dateien.");
                        foreach(var file in files) {
                            if(!IsInvoiceName(file.Name)) continue;
                            if(result!=null) throw new InvalidDataException("Das PDF enthält mehrere mögliche Rechnungs-XMLs.");
                            if(file.Memory.Length==0 || file.Memory.Length>2*1024*1024) throw new InvalidDataException("Das eingebettete Rechnungs-XML ist leer oder zu groß.");
                            result=file.Bytes.ToArray();
                        }
                    }
                }
            } catch(InvalidDataException) {throw;}
              catch(Exception e) {throw new InvalidDataException("PDF konnte nicht gelesen werden (beschädigt, verschlüsselt oder nicht unterstützt).",e);}
            if(result==null) throw new InvalidDataException("Normales PDF oder kein unterstütztes eingebettetes Rechnungs-XML gefunden.");
            return result;
        }
    }
}
