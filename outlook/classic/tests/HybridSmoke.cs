using System;
using System.IO;
using System.Text;
using System.Collections.Generic;
using EInvoiceViewer.OutlookClassic;
internal static class HybridSmoke {
    static byte[] Pdf(string[] names,string xml) {
        var entries=new List<string>{
            "<< /Type /Catalog /Pages 2 0 R"+(names.Length>0?" /Names << /EmbeddedFiles << /Names ["+Refs(names)+"] >> >>":"")+" >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Resources << >> >>"
        };
        for(int i=0;i<names.Length;i++) {
            entries.Add("<< /Type /Filespec /F ("+names[i]+") /UF ("+names[i]+") /AFRelationship /Alternative /EF << /F "+(5+i*2)+" 0 R >> >>");
            entries.Add("<< /Type /EmbeddedFile /Length "+xml.Length+" >>\nstream\n"+xml+"\nendstream");
        }
        var pdf=new StringBuilder("%PDF-1.7\n");
        var offsets=new List<int>();
        for(int i=0;i<entries.Count;i++) { offsets.Add(pdf.Length);pdf.Append(i+1).Append(" 0 obj\n").Append(entries[i]).Append("\nendobj\n"); }
        int xref=pdf.Length;
        pdf.Append("xref\n0 ").Append(entries.Count+1).Append("\n0000000000 65535 f \n");
        foreach(int i in offsets) pdf.Append(i.ToString("D10")).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(entries.Count+1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
    static string Refs(string[] names) {var s=new StringBuilder();for(int i=0;i<names.Length;i++)s.Append("(").Append(names[i]).Append(") ").Append(4+i*2).Append(" 0 R ");return s.ToString();}
    static void Reject(byte[] bytes,string term) {
        try {HybridInvoice.Extract(bytes);throw new Exception("Accepted rejected PDF");}
        catch(InvalidDataException e) {if(!e.Message.Contains(term)) throw;}
    }
    internal static void Run() {
        string xml="<Invoice>synthetisch</Invoice>";
        foreach(string name in new[]{"factur-x.xml","zugferd-invoice.xml"})
            if(Encoding.ASCII.GetString(HybridInvoice.Extract(Pdf(new[]{name},xml)))!=xml) throw new Exception("Changed attachment");
        Reject(Pdf(new string[0],xml),"kein");
        Reject(Pdf(new[]{"beliebig.xml"},xml),"kein");
        Reject(Pdf(new[]{"factur-x.xml","zugferd-invoice.xml"},xml),"mehrere");
        Reject(Encoding.ASCII.GetBytes("broken"),"Beschädigtes");
        Console.WriteLine("6 hybrid extraction smoke checks passed");
    }
}
