using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml;
using EInvoiceViewer.OutlookClassic;

internal static class InvoiceEngineTests {
    private static int passed;
    private static string xml;
    private static byte[] Bytes(string value) {return Encoding.UTF8.GetBytes(value);}
    private static void Check(bool value,string message) {if(!value) throw new Exception(message);}
    private static void Reject(Action action) {
        bool rejected=false;
        try {action();} catch {rejected=true;}
        Check(rejected,"Expected rejection");
    }
    private static void Test(string name,Action action) {
        action(); passed++; Console.WriteLine("OK: "+name);
    }
    private static string Eml(string sender,string filename,string payload,string encoding) {
        return "From: "+sender+"\r\nReceived: first\r\nReceived: second\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed;\r\n boundary=\"outer_test\"\r\n\r\n"+
            "--outer_test\r\nContent-Type: application/octet-stream\r\nContent-Disposition: attachment; filename=\""+filename+"\"\r\n"+
            "Content-Transfer-Encoding: "+encoding+"\r\n\r\n"+payload+"\r\n--outer_test--\r\n";
    }
    private static byte[] Ber(int tag,params byte[][] parts) {
        byte[] body=parts.SelectMany(p=>p).ToArray();
        List<byte> result=new List<byte>{(byte)tag};
        if(body.Length<128) result.Add((byte)body.Length);
        else if(body.Length<256) result.AddRange(new byte[]{129,(byte)body.Length});
        else result.AddRange(new byte[]{130,(byte)(body.Length>>8),(byte)body.Length});
        result.AddRange(body);return result.ToArray();
    }
    private static byte[] Cms(byte[] content) {
        byte[] oidSigned=Ber(6,new byte[]{42,134,72,134,247,13,1,7,2});
        byte[] oidData=Ber(6,new byte[]{42,134,72,134,247,13,1,7,1});
        return Ber(48,oidSigned,Ber(160,Ber(48,Ber(2,new byte[]{1}),Ber(49),
            Ber(48,oidData,Ber(160,Ber(4,content))),Ber(49))));
    }
    private static int Main(string[] args) {
        try {
            string root=args[0];
            xml=File.ReadAllText(Path.Combine(root,"tests/fixtures/IT00000000000_TEST01.xml"));
            Test("exact sender mailbox, no display-name or suffix bypass",delegate {
                Check(InvoiceEngine.IsSdiSender("SDI <sdi01@pec.fatturapa.it>"),"valid");
                foreach(string from in new[]{"\"sdi01@pec.fatturapa.it\" <evil@example.org>","a@pec.fatturapa.it.evil.org","a@evil.org, b@pec.fatturapa.it","a@pec.fatturapa.it\r\nBcc:x"})
                    Check(!InvoiceEngine.IsSdiSender(from),from);
            });
            Test("XML native rendering preserves invoice content and blocks scripts",delegate {
                Invoice invoice=InvoiceEngine.ReadInvoice(Bytes(xml),"test.xml",true);
                string html=InvoiceEngine.Render(invoice,Path.Combine(root,"shared/assets/assofattura.xsl"));
                Check(html.Contains("FORNITORE FITTIZIO") && html.Contains("TEST-001"),"content");
                Check(html.Contains("script-src 'none'") && html.Contains("print-color-adjust:exact"),"policy");
            });
            Test("DTD, wrong namespaces, malformed XML and oversized files",delegate {
                Reject(()=>InvoiceEngine.ReadInvoice(Bytes("<!DOCTYPE a [<!ENTITY x 'test'>]>"+xml),"bad.xml",false));
                Reject(()=>InvoiceEngine.ReadInvoice(Bytes(xml.Replace("http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.2","urn:fake")),"bad.xml",false));
                Reject(()=>InvoiceEngine.ReadInvoice(Bytes(xml+"<extra/>"),"bad.xml",false));
                Reject(()=>InvoiceEngine.ReadInvoice(new byte[InvoiceEngine.MaxFile+1],"big.xml",false));
            });
            Test("P7M CMS content extraction and malformed envelopes",delegate {
                byte[] valid=Cms(Bytes(xml));
                Check(InvoiceEngine.ReadInvoice(valid,"invoice.p7m",false).Document.DocumentElement.LocalName=="FatturaElettronica","cms");
                Reject(()=>InvoiceEngine.ReadInvoice(Bytes(xml),"fake.p7m",false));
                Reject(()=>InvoiceEngine.ReadInvoice(valid.Take(valid.Length-8).ToArray(),"truncated.p7m",false));
            });
            Test("invoice export proposal, duplicate names and separate PDF correspondence",delegate {
                string sample="<Invoice xmlns='urn:oasis:names:specification:ubl:schema:xsd:Invoice-2' "+
                    "xmlns:cbc='urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2' "+
                    "xmlns:cac='urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2'>"+
                    "<cbc:ID>TEST/001</cbc:ID><cbc:IssueDate>2026-07-14</cbc:IssueDate><cbc:DocumentCurrencyCode>EUR</cbc:DocumentCurrencyCode>"+
                    "<cac:AccountingSupplierParty><cac:Party><cac:PartyName><cbc:Name>Lieferant &amp; Sohn</cbc:Name></cac:PartyName></cac:Party></cac:AccountingSupplierParty>"+
                    "<cac:LegalMonetaryTotal><cbc:TaxInclusiveAmount>12.50</cbc:TaxInclusiveAmount></cac:LegalMonetaryTotal></Invoice>";
                Invoice item=InvoiceEngine.ReadInvoice(Bytes(sample),"dateiname.xml",false);
                string expected="2026-07-14_Lieferant & Sohn_TEST_001.xml";
                Check(InvoiceEngine.SuggestedOriginalName(item,0)==expected,"UBL date/number sanitized");
                Check(InvoiceEngine.SuggestedOriginalName(new Invoice {Name="CON.pdf"},0)=="_CON.pdf","reserved-name and missing-data fallback");
                Check(InvoiceEngine.SuggestedOriginalName(item,2)=="dateiname.xml","user-selected original-name option");
                Invoice hybrid=new Invoice { Name="dateiname.pdf", Document=item.Document, OriginalPdf=new byte[]{1,2,3} };
                Check(InvoiceEngine.SuggestedOriginalName(hybrid,0)==Path.ChangeExtension(expected,".pdf"),"hybrid naming retains PDF extension");
                string folder=Path.Combine(Path.GetTempPath(),"viewer-name-"+Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(folder);
                try {
                    string occupied=Path.Combine(folder,expected);
                    File.WriteAllText(occupied,"do not replace");
                    string next=InvoiceEngine.AvailableOriginalName(item,0,folder);
                    Check(next=="2026-07-14_Lieferant & Sohn_TEST_001 (2).xml","collision suffix");
                    InvoiceEngine.SaveOriginal(item,Path.Combine(folder,next));
                    Check(File.ReadAllBytes(Path.Combine(folder,next)).SequenceEqual(item.OriginalBytes),"original bytes");
                    Check(File.ReadAllText(occupied)=="do not replace","pre-existing file preserved");
                } finally {Directory.Delete(folder,true);}
                string text="Lieferant: Lieferant & Sohn\nRechnungsnummer: TEST/001\nRechnungsdatum: 14.07.2026\nBruttobetrag: 12,50 EUR";
                Check(InvoiceEngine.SuggestSeparateXml(text,new[]{item})==0,"four independent visible fields");
                Check(InvoiceEngine.SuggestSeparateXml(text,new[]{item,item})==-1,"ambiguous candidate");
                Check(InvoiceEngine.SuggestSeparateXml(text.Replace("12,50","12,51"),new[]{item})==-1,"amount difference");
                Check(InvoiceEngine.SuggestSeparateXml(text.Replace("Lieferant & Sohn","Andere GmbH"),new[]{item})==-1,"same invoice number but different supplier");
                Check(InvoiceEngine.SuggestSeparateXml(text+"\nRechnungsnummer: TEST/999",new[]{item})==-1,"contradictory visible field");
                Check(InvoiceEngine.SuggestSeparateXml("",new[]{item})==-1,"scan without text");
                string natural="Rechnung\nMuster: Lieferant & Sohn GmbH\nNr. TEST/001 vom 14.07.2026\nEndbetrag EUR 12,50 inkl. USt.";
                Check(InvoiceEngine.SuggestSeparateXml(natural,new[]{item})==0,"natural letterhead fallback");
                Check(InvoiceEngine.SuggestSeparateXml(natural,new[]{item,item})==-1,"natural fallback ambiguous");
                Check(InvoiceEngine.SuggestSeparateXml(natural.Replace("12,50","12,51"),new[]{item})==-1,"natural fallback wrong amount");
                Check(InvoiceEngine.SuggestSeparateXml(natural.Replace("Lieferant & Sohn GmbH","Andere AG"),new[]{item})==-1,"natural fallback wrong supplier");
                string labeledPartial="Lieferant & Sohn GmbH\nRechnungsnummer: TEST/001\nDatum 14.07.2026\nEndbetrag 12,50 €";
                Check(InvoiceEngine.SuggestSeparateXml(labeledPartial,new[]{item})==0,"natural fallback works with partial label");
                Check(InvoiceEngine.SuggestSeparateXml(labeledPartial.Replace("12,50 €","12,50 USD"),new[]{item})==-1,"natural fallback rejects wrong currency");
                string telekomSample=sample.Replace("Lieferant &amp; Sohn","Deutsche Telekom Technik GmbH");
                Invoice telekom=InvoiceEngine.ReadInvoice(Bytes(telekomSample),"telekom.xml",false);
                Check(InvoiceEngine.SuggestSeparateXml("Deutsche Bahn AG\nTEST/001\n14.07.2026\n12,50 EUR",new[]{telekom})==-1,"multi-word seller does not false-match single shared token");
            });
            Test("job overview preserves each row and binds identical-content hints",delegate {
                Type preview=typeof(InvoiceEngine).Assembly.GetType("EInvoiceViewer.OutlookClassic.Preview",true);
                string folder=JobProtocol.CreateFolder();
                try {
                    string full=Guid.NewGuid().ToString("N")+".bin";
                    File.WriteAllBytes(Path.Combine(folder,full),Bytes(xml));
                    var job=new InvoiceJob {AllowAnySender=true,CheckOnOpen=true};
                    job.Attachments.Add(new InvoiceJobAttachment {Name="identisch.xml",File=full});
                    job.Attachments.Add(new InvoiceJobAttachment {Name="zweiter Name.xml",File=full});
                    job.Attachments.Add(new InvoiceJobAttachment {Name="AGB.docx",Unavailable="other"});
                    object[] args2={JobProtocol.Write(folder,job),false,false};
                    var rows=(IList<Invoice>)preview.GetMethod("ReadJob",BindingFlags.Static|BindingFlags.NonPublic).Invoke(null,args2);
                    Check(rows.Count==3 && !ReferenceEquals(rows[0],rows[1]),"separate attachment rows");
                    Check(rows[1].AttachmentNotice.Contains("Bytegleich mit Anhang 1"),"byte duplicate explicitly marked");
                    Check(rows[2].Document==null && rows[2].OriginalBytes==null && rows[2].AttachmentKind=="Sonstiger Anhang","metadata-only row");
                    Check(!(bool)args2[1] && (bool)args2[2],"no automatic validation in mixed message");
                } finally {JobProtocol.Clean(folder);}
            });
            Test("original XML and CMS bytes are exported without overwrite",delegate {
                string folder=Path.Combine(Path.GetTempPath(), "invoice-original-test-"+Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(folder);
                try {
                    byte[] xmlBytes=new UTF8Encoding(true).GetPreamble().Concat(Bytes(xml.Replace("\r\n","\n").Replace("\n","\r\n"))).ToArray();
                    byte[] cmsBytes=Cms(Bytes(xml));
                    Invoice first=InvoiceEngine.ReadInvoice(xmlBytes,"invoice.xml",false);
                    Invoice second=InvoiceEngine.ReadInvoice(cmsBytes,"invoice.p7m",false);
                    string target=Path.Combine(folder,"invoice.xml");
                    string other=Path.Combine(folder,"invoice.p7m");
                    InvoiceEngine.SaveOriginal(first,target);
                    Check(File.ReadAllBytes(target).SequenceEqual(xmlBytes),"XML original bytes");
                    Reject(()=>InvoiceEngine.SaveOriginal(second,target));
                    Check(File.ReadAllBytes(target).SequenceEqual(xmlBytes),"existing target preserved");
                    InvoiceEngine.SaveOriginal(second,other);
                    Check(File.ReadAllBytes(other).SequenceEqual(cmsBytes),"CMS original bytes");
                    Reject(()=>InvoiceEngine.SaveOriginal(first,Path.Combine(folder,"missing","test.xml")));
                    Check(Directory.GetFiles(folder).Length==2,"no staging files after success or collision");
                } finally {Directory.Delete(folder,true);}
            });
            Test("synthetic email, folded MIME headers and repeated Received headers",delegate {
                byte[] message=File.ReadAllBytes(Path.Combine(root,"tests/fixtures/synthetic-invoice.eml"));
                Check(InvoiceEngine.ReadEml(message,false).Count==1,"fixture");
            });
            Test("PEC container sender permits nested invoices without claiming inner sender",delegate {
                string inner=Eml("sdi01@pec.fatturapa.it","invoice.xml",Convert.ToBase64String(Bytes(xml)),"base64");
                string wrapper=Eml("provider@example.org","postacert.eml",Convert.ToBase64String(Bytes(inner)),"base64");
                Check(InvoiceEngine.ReadEml(Bytes(wrapper),false).Count==1,"inner trusted");
                string evil=inner.Replace("sdi01@pec.fatturapa.it","evil@example.org");
                wrapper=Eml("sdi01@pec.fatturapa.it","postacert.eml",Convert.ToBase64String(Bytes(evil)),"base64");
                Invoice nested=InvoiceEngine.ReadEml(Bytes(wrapper),false)[0];
                Check(!nested.SenderMatches && nested.ContainerSenderMatches,"container provenance");
                wrapper=wrapper.Replace("From: sdi01@pec.fatturapa.it","From: unrelated@example.org");
                Check(InvoiceEngine.ReadEml(Bytes(wrapper),false).Count==0,"unrelated container blocked");
                Check(InvoiceEngine.ReadEml(Bytes(wrapper),true).Count==1,"explicit option");
            });
            Test("generic EML names and sibling branches keep separate sender contexts",delegate {
                string inner=Eml("vendor@example.org","invoice.xml",Convert.ToBase64String(Bytes(xml)),"base64");
                string wrapper=Eml("sdi01@pec.fatturapa.it","messaggio-originale.eml",Convert.ToBase64String(Bytes(inner)),"base64");
                Check(InvoiceEngine.ReadEml(Bytes(wrapper),false)[0].ContainerSenderMatches,"generic eml");
                Check(InvoiceEngine.ReadEml(Bytes(inner),false).Count==0,"standalone inner remains filtered");
                Check(InvoiceEngine.ReadEml(Bytes(inner),false,true)[0].ContainerSenderMatches,"Outlook outer context");
                string trusted=Eml("sdi01@pec.fatturapa.it","a.xml",Convert.ToBase64String(Bytes(xml)),"base64");
                string siblings="From: unrelated@example.org\r\nContent-Type: multipart/mixed; boundary=siblings\r\n\r\n";
                foreach(string message in new[]{trusted,inner}) siblings+="--siblings\r\nContent-Type: message/rfc822\r\n\r\n"+message+"\r\n";
                siblings+="--siblings--\r\n";
                Check(InvoiceEngine.ReadEml(Bytes(siblings),false).Count==1,"sibling context isolated");
            });
            Test("ordinary PDF must not hide a valid sibling invoice",delegate {
                string message=Eml("vendor@example.org","invoice.xml",Convert.ToBase64String(Bytes(xml)),"base64");
                string pdf="--outer_test\r\nContent-Type: application/pdf\r\nContent-Disposition: attachment; filename=ordinary.pdf\r\nContent-Transfer-Encoding: base64\r\n\r\n"+
                    Convert.ToBase64String(Bytes("%PDF-1.7\n%%EOF\n"))+"\r\n";
                message=message.Replace("--outer_test--",pdf+"--outer_test--");
                Check(InvoiceEngine.ReadEml(Bytes(message),true).Count==1,"invoice sibling retained");
            });
            Test("quoted-printable preserves accented invoice text",delegate {
                string value=String.Concat(Bytes(xml).Select(b=>"="+b.ToString("X2")).ToArray());
                IList<Invoice> data=InvoiceEngine.ReadEml(Bytes(Eml("sdi01@pec.fatturapa.it","invoice.xml",value,"quoted-printable")),false);
                Check(data.Count==1 && data[0].Document.InnerText.Contains("caffè"),"accent");
            });
            Test("extended encoded filenames are recognized",delegate {
                string message=Eml("sdi01@pec.fatturapa.it","invoice.xml",Convert.ToBase64String(Bytes(xml)),"base64");
                message=message.Replace("filename=\"invoice.xml\"","filename*=UTF-8''fattura%20prova.xml");
                Check(InvoiceEngine.ReadEml(Bytes(message),false)[0].Name=="fattura prova.xml","filename");
            });
            Test("truncated MIME, duplicate sender, deep nesting and malformed Base64 are refused",delegate {
                string message=Eml("sdi01@pec.fatturapa.it","invoice.xml",Convert.ToBase64String(Bytes(xml)),"base64");
                Reject(()=>InvoiceEngine.ReadEml(Bytes(message.Replace("--outer_test--","")),false));
                Reject(()=>InvoiceEngine.ReadEml(Bytes("From: evil@example.org\r\n"+message),false));
                Reject(()=>InvoiceEngine.ReadEml(Bytes(Eml("sdi01@pec.fatturapa.it","invoice.xml","!!!!","base64")),false));
                for(int i=0;i<9;i++) message=Eml("sdi01@pec.fatturapa.it","postacert.eml",Convert.ToBase64String(Bytes(message)),"base64");
                Reject(()=>InvoiceEngine.ReadEml(Bytes(message),false));
            });
            Test("PDF recognition does not trust filename alone",delegate {
                string pdf=Convert.ToBase64String(Bytes("%PDF-1.7\n%%EOF\n"));
                string embedded="<Allegati><NomeAttachment>demo.pdf</NomeAttachment><FormatoAttachment>PDF</FormatoAttachment><Attachment>"+pdf+"</Attachment></Allegati>";
                string value=xml.Replace("</FatturaElettronicaBody>",embedded+"</FatturaElettronicaBody>");
                Invoice invoice=InvoiceEngine.ReadInvoice(Bytes(value),"a.xml",false);
                Check(InvoiceEngine.Embedded(invoice)[0].Pdf,"pdf");
                value=value.Replace(pdf,Convert.ToBase64String(Bytes("<html>active</html>")));
                Check(!InvoiceEngine.Embedded(InvoiceEngine.ReadInvoice(Bytes(value),"a.xml",false))[0].Pdf,"fake pdf");
                string ublEmbed="<Invoice xmlns='urn:oasis:names:specification:ubl:schema:xsd:Invoice-2' xmlns:cbc='urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2' xmlns:cac='urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2'>"+
                    "<cbc:ID>EMB-1</cbc:ID><cac:AdditionalDocumentReference><cbc:ID>Lieferschein</cbc:ID><cac:Attachment><cbc:EmbeddedDocumentBinaryObject mimeCode='application/pdf' filename='ls.pdf'>"+pdf+"</cbc:EmbeddedDocumentBinaryObject></cac:Attachment></cac:AdditionalDocumentReference>"+
                    "<cac:AdditionalDocumentReference><cbc:ID>Fake</cbc:ID><cac:Attachment><cbc:EmbeddedDocumentBinaryObject mimeCode='application/pdf' filename='fake.pdf'>"+Convert.ToBase64String(Bytes("<html>x</html>"))+"</cbc:EmbeddedDocumentBinaryObject></cac:Attachment></cac:AdditionalDocumentReference>"+
                    "<cac:AdditionalDocumentReference><cbc:ID>Zeiten</cbc:ID><cac:Attachment><cbc:EmbeddedDocumentBinaryObject mimeCode='text/csv'>"+Convert.ToBase64String(Bytes("a;b\n1;2"))+"</cbc:EmbeddedDocumentBinaryObject></cac:Attachment></cac:AdditionalDocumentReference>"+
                    "<cac:LegalMonetaryTotal><cbc:PayableAmount>1.00</cbc:PayableAmount></cac:LegalMonetaryTotal></Invoice>";
                var ublFiles=InvoiceEngine.Embedded(InvoiceEngine.ReadInvoice(Bytes(ublEmbed),"ubl.xml",false));
                Check(ublFiles.Count==3 && ublFiles[0].Pdf && ublFiles[0].Name=="ls.pdf" && !ublFiles[1].Pdf && ublFiles[2].Name=="Zeiten.csv","UBL BG-24 attachments");
                string ciiEmbed="<rsm:CrossIndustryInvoice xmlns:rsm='urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100' xmlns:ram='urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100'>"+
                    "<rsm:ExchangedDocument><ram:ID>EMB-2</ram:ID></rsm:ExchangedDocument><rsm:SupplyChainTradeTransaction><ram:ApplicableHeaderTradeAgreement><ram:AdditionalReferencedDocument><ram:IssuerAssignedID>BAD</ram:IssuerAssignedID><ram:AttachmentBinaryObject mimeCode='application/pdf' filename='bad.pdf'>!!!!!</ram:AttachmentBinaryObject></ram:AdditionalReferencedDocument><ram:AdditionalReferencedDocument><ram:IssuerAssignedID>D1</ram:IssuerAssignedID><ram:AttachmentBinaryObject mimeCode='application/pdf' filename='d1.pdf'>"+pdf+"</ram:AttachmentBinaryObject></ram:AdditionalReferencedDocument></ram:ApplicableHeaderTradeAgreement>"+
                    "<ram:ApplicableHeaderTradeSettlement><ram:SpecifiedTradeSettlementHeaderMonetarySummation><ram:DuePayableAmount>1.00</ram:DuePayableAmount></ram:SpecifiedTradeSettlementHeaderMonetarySummation></ram:ApplicableHeaderTradeSettlement></rsm:SupplyChainTradeTransaction></rsm:CrossIndustryInvoice>";
                var ciiFiles=InvoiceEngine.Embedded(InvoiceEngine.ReadInvoice(Bytes(ciiEmbed),"cii.xml",false));
                Check(ciiFiles.Count==1 && ciiFiles[0].Pdf && ciiFiles[0].Name=="d1.pdf","CII BG-24 attachment survives corrupt sibling");
            });
            Test("process handoff validates paths, policy and cleanup",delegate {
                string folder=JobProtocol.CreateFolder();
                try {
                    string name=Guid.NewGuid().ToString("N")+".bin";
                    File.WriteAllText(Path.Combine(folder,name),xml);
                    InvoiceJob job=new InvoiceJob();
                    job.Attachments.Add(new InvoiceJobAttachment {File=name,Name="test.xml",SenderMatches=true});
                    string path=JobProtocol.Write(folder,job);
                    Check(JobProtocol.Read(path).Attachments.Count==1,"job round trip");
                    Check(!JobProtocol.Read(path).CanCheckImmediately(1),"view-only request never starts validation");
                    job.CheckOnOpen=true;
                    var check=JobProtocol.Read(JobProtocol.Write(folder,job));
                    Check(check.CanCheckImmediately(1) && !check.CanCheckImmediately(0) && !check.CanCheckImmediately(2),
                        "explicit validation requires exactly one displayed invoice");
                    check.Attachments.Add(check.Attachments[0]);
                    Check(!check.CanCheckImmediately(1),"ambiguous input requires selection even when only one invoice loaded");
                    job.Attachments[0].File="../outside.xml";
                    JobProtocol.Write(folder,job);Reject(()=>JobProtocol.Read(path));
                    job.Attachments[0].File=name;job.ProtocolVersion=9;
                    JobProtocol.Write(folder,job);Reject(()=>JobProtocol.Read(path));
                } finally {JobProtocol.Clean(folder);}
                Check(!Directory.Exists(folder),"temporary cleanup");
            });
            Assembly addinAssembly=Assembly.LoadFrom(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"EInvoiceViewer.Outlook.dll"));
            object addin=Activator.CreateInstance(addinAssembly.GetType("EInvoiceViewer.OutlookClassic.Addin",true));
            Test("COM entry supports the Office add-in and ribbon interfaces",delegate {
                IntPtr unknown=Marshal.GetIUnknownForObject(addin);
                try {
                    foreach(string text in new[]{"B65AD801-ABAF-11D0-BB8B-00A0C90F2744","000C0396-0000-0000-C000-000000000046"}) {
                        Guid id=new Guid(text); IntPtr pointer;
                        int result=Marshal.QueryInterface(unknown,ref id,out pointer);
                        Check(result==0 && pointer!=IntPtr.Zero,"QueryInterface "+text);
                        Marshal.Release(pointer);
                    }
                } finally {Marshal.Release(unknown);}
            });
            Test("ribbon is exposed with 3 compact icon groups and compose checks",delegate {
                MethodInfo method=addin.GetType().GetMethod("GetCustomUI");
                const string ui="http://schemas.microsoft.com/office/2009/07/customui";
                foreach(string context in new[]{"Microsoft.Outlook.Explorer","Microsoft.Outlook.Mail.Read"}) {
                    string markup=(string)method.Invoke(addin,new object[]{context});
                    XmlDocument ribbon=new XmlDocument(); ribbon.LoadXml(markup);
                    var tabs=ribbon.GetElementsByTagName("tab",ui);
                    Check(tabs.Count==1 && ((XmlElement)tabs[0]).GetAttribute("id")=="beeInvoiceTab" &&
                          ((XmlElement)tabs[0]).GetAttribute("label")=="Belegvisier" &&
                          !((XmlElement)tabs[0]).HasAttribute("idMso"),"own invoice tab, not a group in the standard tab");
                    var groups=ribbon.GetElementsByTagName("group",ui);
                    Check(groups.Count==3,"three compact groups: E-Rechnung, Workflow & Status, Hilfe");
                    var splits=ribbon.GetElementsByTagName("splitButton",ui);
                    Check(splits.Count==4,"split buttons for export, settings, DATEV, help");
                    var buttons=ribbon.GetElementsByTagName("button",ui);
                    Check(buttons.Count>=12,"all ribbon actions exposed");
                    for(int i=0;i<buttons.Count;i++) {
                        XmlElement btn=(XmlElement)buttons[i];
                        Check(btn.HasAttribute("image") && btn.GetAttribute("image").Length>0,"missing icon on button "+btn.GetAttribute("id"));
                        string action=btn.GetAttribute("onAction");
                        if(action=="SaveInvoiceNote" || action=="CopyInvoiceNote")
                            Check(btn.GetAttribute("getEnabled")=="GetNoteEnabled","note buttons dynamic enable");
                    }
                    var menus=ribbon.GetElementsByTagName("menu",ui);
                    for(int i=0;i<menus.Count;i++) {
                        XmlElement menu=(XmlElement)menus[i];
                        if(menu.ParentNode.LocalName!="splitButton")
                            Check(menu.HasAttribute("image") && menu.GetAttribute("image").Length>0,"missing icon on menu "+menu.GetAttribute("id"));
                    }
                    var labels=ribbon.GetElementsByTagName("labelControl",ui);
                    Check(labels.Count==1 && ((XmlElement)labels[0]).GetAttribute("getLabel")=="GetInvoiceStatus","ribbon validation state callback");
                    Check(markup.Contains("OpenInvoice") && markup.Contains("Rechnung anzeigen") && !markup.Contains("Consenti qualsiasi mittente"),"callbacks");
                }
                string compose=(string)method.Invoke(addin,new object[]{"Microsoft.Outlook.Mail.Compose"});
                Check(!String.IsNullOrEmpty(compose),"compose ribbon exposed");
                XmlDocument composeDoc=new XmlDocument(); composeDoc.LoadXml(compose);
                var composeTabs=composeDoc.GetElementsByTagName("tab",ui);
                Check(composeTabs.Count==1 && ((XmlElement)composeTabs[0]).GetAttribute("insertAfterMso")=="TabNewMailMessage","compose tab placement");
                var composeButtons=composeDoc.GetElementsByTagName("button",ui);
                Check(composeButtons.Count==2 &&
                    ((XmlElement)composeButtons[0]).GetAttribute("onAction")=="OpenInvoice" &&
                    ((XmlElement)composeButtons[1]).GetAttribute("onAction")=="CheckInvoice" &&
                    ((XmlElement)composeButtons[0]).HasAttribute("image") &&
                    ((XmlElement)composeButtons[1]).HasAttribute("image"),"compose buttons with icons");
                Check(method.Invoke(addin,new object[]{"Microsoft.Outlook.Appointment"})==null,"other windows excluded");
            });
            Test("private jre ignores JAVA_HOME",()=>{
                string prev=Environment.GetEnvironmentVariable("JAVA_HOME");
                string fake=Path.Combine(Path.GetTempPath(),"fake-java-home-"+Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(Path.Combine(fake,"bin"));
                File.WriteAllBytes(Path.Combine(fake,"bin","java.exe"),new byte[]{0x4d,0x5a});
                try {
                    Environment.SetEnvironmentVariable("JAVA_HOME",fake);
                    var validationType=typeof(ViewerForm).Assembly.GetType("EInvoiceViewer.OutlookClassic.InvoiceValidation",true);
                    var resolve=validationType.GetMethod("ResolveJavaExecutable",BindingFlags.Static|BindingFlags.NonPublic);
                    string resolved=(string)resolve.Invoke(null,null);
                    Check(resolved==null || !resolved.StartsWith(fake,StringComparison.OrdinalIgnoreCase),
                        "ResolveJavaExecutable must never fall back to JAVA_HOME");
                } finally {
                    Environment.SetEnvironmentVariable("JAVA_HOME",prev);
                    try {Directory.Delete(fake,true);} catch {}
                }
            });
            Test("net48 PDFsharp PDF/A-2b and byte-identical attachment embedding",delegate {
                string tempDir=Path.Combine(Path.GetTempPath(),"belegvisier-net48-pdf-"+Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tempDir);
                try {
                    Assembly viewerAsm=typeof(ViewerForm).Assembly;
                    Type tCheckStatus=viewerAsm.GetType("EInvoiceViewer.OutlookClassic.CheckStatus",true);
                    Type tCheckReport=viewerAsm.GetType("EInvoiceViewer.OutlookClassic.CheckReport",true);
                    Type tFinding=viewerAsm.GetType("EInvoiceViewer.OutlookClassic.ValidationFinding",true);
                    Type tOverview=viewerAsm.GetType("EInvoiceViewer.OutlookClassic.ValidationOverview",true);
                    Type tProc=viewerAsm.GetType("EInvoiceViewer.OutlookClassic.PdfPostProcessor",true);
                    Type tAtt=viewerAsm.GetType("EInvoiceViewer.OutlookClassic.PdfAttachmentInput",true);
                    Type tHybrid=viewerAsm.GetType("EInvoiceViewer.OutlookClassic.HybridInvoice",true);

                    Array findings=Array.CreateInstance(tFinding,1);
                    findings.SetValue(Activator.CreateInstance(tFinding,BindingFlags.Instance|BindingFlags.NonPublic,null,
                        new object[]{"BR-CO-16","error","Testfehler","/Invoice/Total","EN 16931"},null),0);
                    object report=Activator.CreateInstance(tCheckReport,BindingFlags.Instance|BindingFlags.NonPublic,null,
                        new object[]{Enum.Parse(tCheckStatus,"Invalid"),"XRechnung 3.0","Details","1 Fehler",findings,false},null);
                    var meta=new List<KeyValuePair<string,string>> {
                        new KeyValuePair<string,string>("Datei","Synthetisch.xml"),
                        new KeyValuePair<string,string>("SHA-256 (Original)","0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef")
                    };
                    object overview=tOverview.GetMethod("Create",BindingFlags.Static|BindingFlags.NonPublic).Invoke(null,new object[]{report,false});
                    string reportPdf=Path.Combine(tempDir,"report_pdfa2b.pdf");
                    tProc.GetMethod("WriteValidationReportPdfA2b",BindingFlags.Static|BindingFlags.NonPublic)
                        .Invoke(null,new object[]{reportPdf,report,meta,overview,false});
                    byte[] reportBytes=File.ReadAllBytes(reportPdf);
                    string rawText=Encoding.GetEncoding(28591).GetString(reportBytes);
                    Check(rawText.Contains("<pdfaid:part>2</pdfaid:part>") && rawText.Contains("<pdfaid:conformance>B</pdfaid:conformance>"),
                        "net48 PDF/A-2b XMP markers");

                    byte[] sampleXmlBytes=Bytes("<rsm:CrossIndustryInvoice xmlns:rsm='urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100'/>");
                    string embeddedPdf=Path.Combine(tempDir,"mail_embedded.pdf");
                    Type listType=typeof(List<>).MakeGenericType(tAtt);
                    object list=Activator.CreateInstance(listType);
                    object att=Activator.CreateInstance(tAtt);
                    tAtt.GetProperty("FileName",BindingFlags.Instance|BindingFlags.NonPublic).SetValue(att,"factur-x.xml",null);
                    tAtt.GetProperty("Bytes",BindingFlags.Instance|BindingFlags.NonPublic).SetValue(att,sampleXmlBytes,null);
                    listType.GetMethod("Add").Invoke(list,new object[]{att});
                    tProc.GetMethod("EmbedAttachmentsToFile",BindingFlags.Static|BindingFlags.NonPublic)
                        .Invoke(null,new object[]{reportPdf,embeddedPdf,list});

                    byte[] extracted=(byte[])tHybrid.GetMethod("Extract",BindingFlags.Static|BindingFlags.NonPublic)
                        .Invoke(null,new object[]{File.ReadAllBytes(embeddedPdf)});
                    Check(extracted.SequenceEqual(sampleXmlBytes),"net48 byte-identical embedded XML round-trip");
                } finally {
                    try {Directory.Delete(tempDir,true);} catch {}
                }
            });
            Console.WriteLine(passed+" native tests passed.");
            return 0;
        } catch(Exception error) {Console.Error.WriteLine(error);return 1;}
    }
}
