using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Filters;
using UglyToad.PdfPig.Tokens;

namespace EInvoiceViewer.OutlookClassic {
    // FeRD ZUGFeRD 2.5.2 / FNFE-MPE Factur-X 1.09.2, sections 6.2–6.4 and 7.7.
    // Parse only in the existing bounded Windows PDF worker. This is not a PDF/A validator.
    internal static class HybridStructure {
        internal readonly struct Package {
            internal readonly string Profile,Flavour;
            internal readonly byte[] Xml;
            internal Package(string profile,string flavour,byte[] xml) {Profile=profile;Flavour=flavour;Xml=xml;}
        }
        private const string Fx="urn:factur-x:pdfa:CrossIndustryDocument:invoice:1p0#";
        private const string Zf1="urn:ferd:pdfa:CrossIndustryDocument:invoice:1p0#";
        private const string Zugferd10Message="ZUGFeRD 1.0 erkannt. Dieses veraltete Profil wird von den aktuellen EN-16931-/FeRD-Regeln nicht geprüft; Anzeige und Original bleiben verfügbar.";
        private const string PdfA="http://www.aiim.org/pdfa/ns/id/";
        private const string Rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#";
        private const int XmlLimit=2*1024*1024;
        private const int AttachmentLimit=32;
        private static readonly HashSet<string> InvoiceNames=new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "factur-x.xml","xrechnung.xml","zugferd-invoice.xml","zugferd.xml"
        };
        private static readonly HashSet<string> SupportExtensions=new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            ".pdf",".txt",".gif",".tiff",".tif",".jpg",".jpeg",".csv",".xml",".json",".xls",".xlsx",".ods"
        };

        internal static Package Inspect(byte[] pdf) {
            if(pdf==null || pdf.Length<8 || pdf.Length>20*1024*1024)
                throw new NotSupportedException("PDF fehlt oder überschreitet das Größenlimit.");
            using(var doc=PdfDocument.Open(pdf,new ParsingOptions {UseLenientParsing=false,MaxStackDepth=128})) {
                if(doc.IsEncrypted) throw new NotSupportedException("Geschützte PDF-Datei nicht prüfbar.");
                if(!doc.TryGetXmpMetadata(out var metadata)) {
                    if(HasZugferd10Attachment(doc.Structure)) throw new NotSupportedException(Zugferd10Message);
                    throw Rejected("XMP-Metadaten fehlen.");
                }
                byte[] xmp=metadata.GetXmlMemory().ToArray();
                if(xmp.Length>1024*1024) throw new NotSupportedException("XMP-Metadaten sind zu groß.");
                var data=ReadXml(xmp);
                var declarations=data.GetElementsByTagName("namespaceURI","http://www.aiim.org/pdfa/ns/schema#");
                int namespaces=0;
                bool hasZf1=false;
                foreach(XmlNode entry in declarations) {
                    if(entry.InnerText==Fx) namespaces++;
                    else if(entry.InnerText==Zf1) hasZf1=true;
                }
                // RDF permits simple properties as attributes too. veraPDF checks extension-schema structure itself.
                foreach(XmlNode entry in data.SelectNodes("//*[@*[namespace-uri()='http://www.aiim.org/pdfa/ns/schema#' and local-name()='namespaceURI']]"))
                    foreach(XmlAttribute attr in entry.Attributes)
                        if(attr.NamespaceURI=="http://www.aiim.org/pdfa/ns/schema#" && attr.LocalName=="namespaceURI") {
                            if(attr.Value==Fx) namespaces++;
                            else if(attr.Value==Zf1) hasZf1=true;
                        }
                if(!hasZf1 && (data.GetElementsByTagName("*",Zf1).Count>0 || data.SelectNodes("//@*[namespace-uri()='"+Zf1+"']").Count>0))
                    hasZf1=true;
                if(namespaces==0 && (hasZf1 || HasZugferd10Attachment(doc.Structure)))
                    throw new NotSupportedException(Zugferd10Message);
                if(Meta(data,PdfA,"part",true)!="3") throw Rejected("Kein PDF/A-3 im Dokument deklariert.");
                string conformance=Meta(data,PdfA,"conformance",true);
                if(conformance!="A" && conformance!="B" && conformance!="U")
                    throw Rejected("Keine gültige PDF/A-3-Konformitätsstufe deklariert.");
                if(namespaces!=1) throw Rejected("Das Factur-X-XMP-Erweiterungsschema fehlt oder ist nicht eindeutig.");
                if(Meta(data,Fx,"DocumentType")!="INVOICE") throw Rejected("XMP-Dokumenttyp ist nicht INVOICE.");
                string profile=Meta(data,Fx,"ConformanceLevel");
                bool reference=profile=="XRECHNUNG";
                bool reduced=profile=="MINIMUM" || profile=="BASIC WL";
                if(!reference && !reduced && profile!="BASIC" && profile!="EN 16931" && profile!="EXTENDED")
                    throw new NotSupportedException("Das deklarierte Factur-X-Profil wird nicht unterstützt.");
                string xmpVersion=Meta(data,Fx,"Version");
                if(reference ? (xmpVersion!="3.0" && xmpVersion!="3p0") : xmpVersion!="1.0")
                    throw new NotSupportedException("Die im XMP deklarierte Version wird nicht unterstützt.");
                string fileName=reference?"xrechnung.xml":"factur-x.xml";
                if(Meta(data,Fx,"DocumentFileName")!=fileName)
                    throw Rejected("XMP-Dateiname passt nicht zum deklarierten Profil.");

                var structure=doc.Structure;
                var catalog=structure.Catalog.CatalogDictionary;
                var names=Ref<DictionaryToken>(structure,Get(catalog,"Names"));
                var tree=Ref<DictionaryToken>(structure,Get(names,"EmbeddedFiles"));
                var associated=Ref<ArrayToken>(structure,Get(catalog,"AF"));
                if(tree==null || associated==null)
                    throw Rejected("Rechnungsdatei fehlt in /EmbeddedFiles oder /AF auf Dokumentebene.");
                if(associated.Length>AttachmentLimit) throw new NotSupportedException("Zu viele zugeordnete Dateien.");

                var embedded=new Dictionary<string,IToken>(StringComparer.OrdinalIgnoreCase);
                VisitTree(structure,tree,embedded,0);
                if(!embedded.TryGetValue(fileName,out IToken expected) || embedded.Keys.Count(n=>InvoiceNames.Contains(n))!=1)
                    throw Rejected("Die eingebettete Rechnungs-XML ist nicht eindeutig.");
                // Object identity, not merely a matching filename or structurally equal dictionary.
                var identity=expected as IndirectReferenceToken;
                if(identity==null) throw new NotSupportedException("Die Identität des Rechnungsdateiobjekts ist nicht prüfbar.");
                if(!embedded.Keys.Any(n=>String.Equals(n,fileName,StringComparison.Ordinal)))
                    throw Rejected("Der Name im PDF-Dateibaum stimmt nicht exakt mit dem XMP überein.");
                bool present=false;
                foreach(var item in associated.Data) {
                    var itemRef=item as IndirectReferenceToken;
                    if(itemRef!=null && itemRef.Equals(identity)) {present=true;continue;}
                    var candidate=Ref<DictionaryToken>(structure,item);
                    if(candidate==null) throw Rejected("Ein /AF-Dateieintrag ist beschädigt.");
                    if(itemRef==null || !embedded.Values.Any(value=>value is IndirectReferenceToken link && link.Equals(itemRef)))
                        throw new NotSupportedException("Eine /AF-Datei kann dem PDF-Dateibaum nicht eindeutig zugeordnet werden.");
                    if(InvoiceNames.Contains(PdfString(structure,Get(candidate,"F"))) ||
                       InvoiceNames.Contains(PdfString(structure,Get(candidate,"UF"))))
                        throw Rejected("Ein zweites Rechnungsdateiobjekt ist in /AF referenziert.");
                }
                if(!present) throw Rejected("Die Rechnungsdatei im Dateibaum ist nicht auf Dokumentebene zugeordnet.");
                var spec=Ref<DictionaryToken>(structure,expected);
                if(PdfString(structure,Get(spec,"F"))!=fileName ||
                   (Get(spec,"UF")!=null && PdfString(structure,Get(spec,"UF"))!=fileName))
                    throw Rejected("Die Dateinamen des Rechnungsdateiobjekts passen nicht zum XMP.");
                string relationship=Ref<NameToken>(structure,Get(spec,"AFRelationship"))?.Data;
                if(relationship!=(reduced?"Data":"Alternative")) {
                    if(!reduced && !reference && (relationship=="Source" || relationship=="Data"))
                        throw new NotSupportedException("Die AF-Beziehung kann für französische Profile zulässig sein, nicht für das geprüfte deutsche Profil.");
                    throw Rejected("Die AF-Beziehung passt nicht zum deklarierten deutschen Profil.");
                }
                var invoice=GetXmlStream(structure,spec);
                if(Ref<NameToken>(structure,Get(invoice.StreamDictionary,"Subtype"))?.Data!="text/xml")
                    throw Rejected("Für die Rechnungsdatei ist nicht der geforderte MIME-Typ text/xml angegeben.");
                byte[] xml=Decode(structure,invoice);
                foreach(var extra in embedded) {
                    if(String.Equals(extra.Key,fileName,StringComparison.Ordinal)) continue;
                    var extraSpec=Ref<DictionaryToken>(structure,extra.Value);
                    string extraFile=PdfString(structure,Get(extraSpec,"F"));
                    string extension=Path.GetExtension(extraFile);
                    string extraUnicode=PdfString(structure,Get(extraSpec,"UF"));
                    if(extraSpec==null || extraFile==null || (extraUnicode!=null && extraUnicode!=extraFile) ||
                       InvoiceNames.Contains(extraFile) || !SupportExtensions.Contains(extension))
                        throw new NotSupportedException("Mindestens eine zusätzliche PDF-Anlage hat ein nicht geprüftes Dateiformat.");
                    if(extension.Equals(".xml",StringComparison.OrdinalIgnoreCase)) {
                        var root=ReadXml(Decode(structure,GetXmlStream(structure,extraSpec))).DocumentElement;
                        if(root==null || root.LocalName=="CrossIndustryInvoice" || root.LocalName=="Invoice" || root.LocalName=="CreditNote")
                            throw new NotSupportedException("Eine zusätzliche XML-Datei lässt sich nicht sicher von einer zweiten Rechnung abgrenzen.");
                    }
                }
                return new Package(profile,"3"+conformance.ToLowerInvariant(),xml);
            }
        }

        private static bool HasZugferd10Attachment(Structure structure) {
            try {
                var catalog=structure?.Catalog?.CatalogDictionary;
                var names=Ref<DictionaryToken>(structure,Get(catalog,"Names"));
                var tree=Ref<DictionaryToken>(structure,Get(names,"EmbeddedFiles"));
                if(tree==null) return false;
                var embedded=new Dictionary<string,IToken>(StringComparer.OrdinalIgnoreCase);
                VisitTree(structure,tree,embedded,0);
                return embedded.ContainsKey("zugferd-invoice.xml");
            } catch(InvalidDataException) {
                return false;
            } catch(NotSupportedException) {
                return false;
            }
        }

        private static void VisitTree(Structure structure,DictionaryToken node,
            Dictionary<string,IToken> files,int depth) {
            if(depth>4) throw new NotSupportedException("Der Dateibaum ist zu tief.");
            var names=Ref<ArrayToken>(structure,Get(node,"Names"));
            var children=Ref<ArrayToken>(structure,Get(node,"Kids"));
            if((names==null)==(children==null)) throw Rejected("Der PDF-Dateibaum ist nicht eindeutig.");
            if(names!=null) {
                if(names.Length%2!=0 || names.Length>2*AttachmentLimit) throw Rejected("Ungültige Einträge im PDF-Dateibaum.");
                for(int i=0;i<names.Length;i+=2) {
                    string key=PdfString(structure,names[i]);
                    if(String.IsNullOrEmpty(key) || key.Length>255 || files.ContainsKey(key))
                        throw Rejected("Unklarer oder mehrfacher Name im PDF-Dateibaum.");
                    if(files.Count>=AttachmentLimit) throw new NotSupportedException("Zu viele eingebettete Dateien.");
                    files.Add(key,names[i+1]);
                }
            } else {
                if(children.Length>AttachmentLimit) throw new NotSupportedException("Der PDF-Dateibaum ist zu groß.");
                foreach(var child in children.Data) {
                    var item=Ref<DictionaryToken>(structure,child);
                    if(item==null) throw Rejected("Ungültiger Zweig im PDF-Dateibaum.");
                    VisitTree(structure,item,files,depth+1);
                }
            }
        }
        private static IToken Get(DictionaryToken map,string key) {
            return map!=null && map.Data.TryGetValue(key,out IToken value) ? value : null;
        }
        private static T Ref<T>(Structure structure,IToken token) where T:class,IToken {
            int depth=0;
            while(token is IndirectReferenceToken link) {
                if(++depth>16) throw Rejected("Der PDF-Objektverweis ist nicht eindeutig.");
                token=structure.GetObject(link.Data).Data;
            }
            return token as T;
        }
        private static string PdfString(Structure structure,IToken token) {
            return Ref<StringToken>(structure,token)?.Data ?? Ref<HexToken>(structure,token)?.Data;
        }
        private static StreamToken GetXmlStream(Structure structure,DictionaryToken spec) {
            var files=Ref<DictionaryToken>(structure,Get(spec,"EF"));
            var raw=Get(files,"F");
            var unicode=Get(files,"UF");
            if(raw==null || (unicode!=null && !unicode.Equals(raw)))
                throw Rejected("Die Einbettung des XML-Datenstroms ist nicht eindeutig.");
            return Ref<StreamToken>(structure,raw) ?? throw Rejected("Der eingebettete XML-Datenstrom fehlt.");
        }
        private static byte[] Decode(Structure structure,StreamToken stream) {
            var decoded=stream.Decode(structure.FilterProvider,structure.TokenScanner);
            if(decoded.Length<1 || decoded.Length>XmlLimit)
                throw new NotSupportedException("Eine eingebettete XML-Datei ist leer oder zu groß.");
            return decoded.ToArray();
        }
        private static XmlDocument ReadXml(byte[] bytes) {
            var document=new XmlDocument {XmlResolver=null};
            using(var memory=new MemoryStream(bytes))
            using(var reader=XmlReader.Create(memory,new XmlReaderSettings {
                DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=XmlLimit,MaxCharactersFromEntities=0
            })) document.Load(reader);
            return document;
        }
        private static string Meta(XmlDocument doc,string ns,string name,bool allowPdfAAbout=false) {
            string only=null;
            foreach(XmlElement desc in doc.GetElementsByTagName("Description",Rdf)) {
                if(desc.ParentNode?.NamespaceURI!=Rdf || desc.ParentNode.LocalName!="RDF") continue;
                string about=desc.GetAttribute("about",Rdf);
                if(about!="" && !(allowPdfAAbout && about.StartsWith("PDF/A",StringComparison.OrdinalIgnoreCase))) continue;
                var attr=desc.GetAttributeNode(name,ns);
                if(attr!=null) {
                    if(only!=null) throw Rejected("XMP-Metadaten sind nicht eindeutig.");
                    only=attr.Value;
                }
                foreach(XmlNode child in desc.ChildNodes)
                    if(child.LocalName==name && child.NamespaceURI==ns) {
                        if(only!=null || child.ChildNodes.OfType<XmlElement>().Any())
                            throw Rejected("XMP-Metadaten sind nicht eindeutig.");
                        only=child.InnerText;
                    }
            }
            return only ?? throw Rejected("Vorgeschriebene XMP-Metadaten fehlen.");
        }
        private static InvalidDataException Rejected(string text) {return new InvalidDataException(text);}
    }
}
