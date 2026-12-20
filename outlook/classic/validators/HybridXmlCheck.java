/*
 * Local worker for original ZUGFeRD 2.5.2 / Factur-X 1.09.2 XML rules.
 * The caller must enforce a Windows job timeout/memory bound, run without
 * network access, and pin the source, JDK and KoSIT JAR by provenance.
 * This worker never reads or classifies the PDF container.
 */
import java.io.*;
import java.nio.file.*;
import java.security.*;
import java.util.*;
import java.util.zip.*;
import javax.xml.XMLConstants;
import javax.xml.parsers.*;
import javax.xml.transform.*;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.*;
import javax.xml.validation.*;
import org.w3c.dom.*;
import org.w3c.dom.ls.LSInput;
import org.xml.sax.SAXException;
import net.sf.saxon.TransformerFactoryImpl;
import net.sf.saxon.lib.Feature;

public final class HybridXmlCheck {
    private static final String ZIP_SHA = "6c5497c93c4f5f9c137644ca132544b849a1aff3fe23020408ef7365c88cfb46";
    private static final int XML_LIMIT = 4 * 1024 * 1024;
    private static final int ZIP_LIMIT = 40 * 1024 * 1024;
    private static final int RULE_LIMIT = 8 * 1024 * 1024;
    private static final int REPORT_LIMIT = 2 * 1024 * 1024;
    private static final String RSM = "urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100";
    private static final String RAM = "urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100";
    private static final String SVRL = "http://purl.oclc.org/dsdl/svrl";
    private static final String BASE = "file:/facturx-pinned/";
    private static final String QUALIFIED = "_urn_un_unece_uncefact_data_standard_QualifiedDataType_100.xsd";
    private static final String AGGREGATE = "_urn_un_unece_uncefact_data_standard_ReusableAggregateBusinessInformationEntity_100.xsd";
    private static final String UNQUALIFIED = "_urn_un_unece_uncefact_data_standard_UnqualifiedDataType_100.xsd";
    private record Profile(int index, String key, String label, String stylesheet, String guideline) {}
    private record Finding(String rule, String level, String location, String message) {}
    private record Result(String status, String profile, String detail, List<Finding> findings) {}
    private static final List<Profile> PROFILES = List.of(
        new Profile(0, "MINIMUM", "MINIMUM", "MINIMUM", "urn:factur-x.eu:1p0:minimum"),
        new Profile(1, "BASICWL", "BASIC WL", "BASIC-WL", "urn:factur-x.eu:1p0:basicwl"),
        new Profile(2, "BASIC", "BASIC", "BASIC", "urn:cen.eu:en16931:2017#compliant#urn:factur-x.eu:1p0:basic"),
        new Profile(3, "EN16931", "EN16931", "EN16931", "urn:cen.eu:en16931:2017"),
        new Profile(4, "EXTENDED", "EXTENDED", "EXTENDED", "urn:cen.eu:en16931:2017#conformant#urn:factur-x.eu:1p0:extended")
    );

    private static byte[] readAtMost(InputStream at, int limit) throws IOException {
        byte[] data = at.readNBytes(limit + 1);
        if (data.length == 0 || data.length > limit) throw new IOException("size");
        return data;
    }
    private static byte[] readFile(Path p, int limit) throws IOException {
        // Only the exact bytes hashed below go into the archive reader.
        if (!Files.isRegularFile(p, LinkOption.NOFOLLOW_LINKS)) throw new IOException("not a regular file");
        try (InputStream in = Files.newInputStream(p, LinkOption.NOFOLLOW_LINKS)) { return readAtMost(in, limit); }
    }
    private static Document parse(byte[] bytes) throws Exception {
        DocumentBuilderFactory factory = DocumentBuilderFactory.newDefaultInstance();
        factory.setNamespaceAware(true);
        factory.setExpandEntityReferences(false);
        factory.setXIncludeAware(false);
        factory.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        factory.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
        factory.setFeature("http://xml.org/sax/features/external-general-entities", false);
        factory.setFeature("http://xml.org/sax/features/external-parameter-entities", false);
        factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_DTD, "");
        factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_SCHEMA, "");
        factory.setAttribute("jdk.xml.maxElementDepth", "128");
        factory.setAttribute("jdk.xml.elementAttributeLimit", "64");
        var builder = factory.newDocumentBuilder();
        builder.setEntityResolver((publicId, systemId) -> { throw new SAXException("external input"); });
        builder.setErrorHandler(new org.xml.sax.helpers.DefaultHandler() {
            @Override public void error(org.xml.sax.SAXParseException e) throws SAXException { throw e; }
            @Override public void fatalError(org.xml.sax.SAXParseException e) throws SAXException { throw e; }
        });
        return builder.parse(new ByteArrayInputStream(bytes));
    }
    private static boolean named(Node n, String ns, String name) {
        return n.getNodeType() == Node.ELEMENT_NODE && ns.equals(n.getNamespaceURI()) && name.equals(n.getLocalName());
    }
    private static Node oneChild(Node parent, String ns, String name) {
        if (parent == null) return null;
        Node result = null;
        for (Node node = parent.getFirstChild(); node != null; node = node.getNextSibling())
            if (named(node, ns, name)) {
                if (result != null) return null;
                result = node;
            }
        return result;
    }
    private static boolean hasHints(Node n) {
        if (n.getNodeType() == Node.PROCESSING_INSTRUCTION_NODE && "xml-stylesheet".equalsIgnoreCase(n.getNodeName()))
            return true;
        if (n instanceof Element e &&
            (e.hasAttributeNS(XMLConstants.W3C_XML_SCHEMA_INSTANCE_NS_URI, "schemaLocation")
            || e.hasAttributeNS(XMLConstants.W3C_XML_SCHEMA_INSTANCE_NS_URI, "noNamespaceSchemaLocation")
            || e.hasAttributeNS(XMLConstants.XML_NS_URI, "base")
            || "http://www.w3.org/2001/XInclude".equals(e.getNamespaceURI()))) return true;
        for (Node child = n.getFirstChild(); child != null; child = child.getNextSibling())
            if (hasHints(child)) return true;
        return false;
    }
    private static Profile profile(Document doc) {
        Element root = doc.getDocumentElement();
        if (!named(root, RSM, "CrossIndustryInvoice")) return null;
        Node id = oneChild(oneChild(oneChild(root, RSM, "ExchangedDocumentContext"),
            RAM, "GuidelineSpecifiedDocumentContextParameter"), RAM, "ID");
        if (id == null) return null;
        for (Node child = id.getFirstChild(); child != null; child = child.getNextSibling())
            if (child.getNodeType() != Node.TEXT_NODE && child.getNodeType() != Node.CDATA_SECTION_NODE) return null;
        String guideline = id.getTextContent();
        return PROFILES.stream().filter(p -> p.guideline.equals(guideline)).findFirst().orElse(null);
    }
    private static String schemaName(Profile p) { return "Factur-X_1.09.2_" + p.key; }
    private static String sheetName(Profile p) { return "FACTUR-X_" + p.stylesheet; }
    private static Map<String,byte[]> officialRules(Path archive, Profile p) throws Exception {
        byte[] bytes = readFile(archive, ZIP_LIMIT);
        String digest = HexFormat.of().formatHex(MessageDigest.getInstance("SHA-256").digest(bytes));
        if (!ZIP_SHA.equals(digest)) throw new IOException("rules package mismatch");
        String schema = schemaName(p), sheet = sheetName(p);
        String prefix = "Schema/" + p.index + "_" + schema + "/";
        Map<String,String> allow = Map.of(
            prefix + schema + ".xsd", schema + ".xsd",
            prefix + schema + QUALIFIED, schema + QUALIFIED,
            prefix + schema + AGGREGATE, schema + AGGREGATE,
            prefix + schema + UNQUALIFIED, schema + UNQUALIFIED,
            prefix + "_XSLT_" + p.stylesheet + "/" + sheet + ".xslt", sheet + ".xslt",
            prefix + "_XSLT_" + p.stylesheet + "/" + sheet + "_codedb.xml", sheet + "_codedb.xml"
        );
        Map<String,byte[]> result = new HashMap<>();
        try (ZipInputStream in = new ZipInputStream(new ByteArrayInputStream(bytes))) {
            for (ZipEntry z; (z = in.getNextEntry()) != null;) {
                String name = allow.get(z.getName());
                if (name != null && (z.isDirectory() || result.put(name, readAtMost(in, RULE_LIMIT)) != null))
                    throw new IOException("duplicate rules entry");
                in.closeEntry();
            }
        }
        if (result.size() != allow.size()) throw new IOException("missing rules entry");
        return result;
    }
    private static StreamSource source(Map<String,byte[]> rules, String name) {
        return new StreamSource(new ByteArrayInputStream(rules.get(name)), BASE + name);
    }
    private static void validateXsd(Document xml, Map<String,byte[]> rules, Profile p) throws Exception {
        SchemaFactory sf = SchemaFactory.newDefaultInstance();
        sf.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        sf.setProperty(XMLConstants.ACCESS_EXTERNAL_DTD, "");
        sf.setProperty(XMLConstants.ACCESS_EXTERNAL_SCHEMA, "");
        String name = schemaName(p);
        Set<String> imports = Set.of(name + QUALIFIED, name + AGGREGATE, name + UNQUALIFIED);
        sf.setResourceResolver((type, ns, publicId, systemId, baseURI) -> {
            if (systemId == null || !imports.contains(systemId))
                throw new IllegalStateException("unknown schema resource");
            return new KnownInput(rules.get(systemId), BASE + systemId, publicId);
        });
        Schema schema = sf.newSchema(source(rules, name + ".xsd"));
        Validator validator = schema.newValidator();
        validator.setProperty(XMLConstants.ACCESS_EXTERNAL_DTD, "");
        validator.setProperty(XMLConstants.ACCESS_EXTERNAL_SCHEMA, "");
        try { validator.validate(new DOMSource(xml)); }
        catch (SAXException mismatch) { throw new SchemaMismatch(); }
    }
    private static List<Finding> validateSchematron(Document xml, Map<String,byte[]> rules, Profile p)
            throws Exception {
        String sheet = sheetName(p);
        TransformerFactoryImpl sf = new TransformerFactoryImpl();
        sf.getConfiguration().setConfigurationProperty(Feature.ALLOW_EXTERNAL_FUNCTIONS, false);
        sf.getConfiguration().setUnparsedTextURIResolver((absoluteURI, encoding, config) -> {
            throw new net.sf.saxon.trans.XPathException("unapproved text resource");
        });
        sf.getConfiguration().setCollectionFinder((context, collectionURI) -> {
            throw new net.sf.saxon.trans.XPathException("unapproved collection");
        });
        sf.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        String code = sheet + "_codedb.xml";
        URIResolver resolver = (href, base) -> {
            if (code.equals(href) && (BASE + sheet + ".xslt").equals(base)) return source(rules, code);
            throw new TransformerException("unapproved stylesheet resource");
        };
        sf.setURIResolver(resolver);
        Transformer engine = sf.newTransformer(source(rules, sheet + ".xslt"));
        engine.setURIResolver(resolver);
        engine.setErrorListener(new ErrorListener() {
            @Override public void warning(TransformerException e) {}
            @Override public void error(TransformerException e) throws TransformerException { throw e; }
            @Override public void fatalError(TransformerException e) throws TransformerException { throw e; }
        });
        BoundedOutput result = new BoundedOutput();
        engine.transform(new DOMSource(xml), new StreamResult(result));
        Document svrl = parse(result.bytes.toByteArray());
        if (!named(svrl.getDocumentElement(), SVRL, "schematron-output") ||
                svrl.getElementsByTagNameNS(SVRL, "fired-rule").getLength() == 0)
            throw new IOException("incomplete Schematron verdict");
        NodeList failed = svrl.getElementsByTagNameNS(SVRL, "failed-assert");
        NodeList reported = svrl.getElementsByTagNameNS(SVRL, "successful-report");
        if (failed.getLength() + reported.getLength() > 2000) throw new IOException("too many findings");
        List<Finding> findings = new ArrayList<>();
        for (int pass = 0; pass <= 1; pass++) {
            NodeList entries = pass == 0 ? failed : reported;
            for (int i = 0; i < entries.getLength(); i++) {
                Element entry = (Element)entries.item(i);
                String rule = entry.getAttribute("id");
                if (!rule.matches("[A-Za-z0-9][A-Za-z0-9_.-]{0,119}")) rule = "UNSPECIFIED";
                String flag = entry.hasAttribute("flag") ? entry.getAttribute("flag") : entry.getAttribute("role");
                String level = switch(flag.toLowerCase(Locale.ROOT)) {
                    case "warning", "warn" -> "warning";
                    case "information", "info" -> "info";
                    case "error", "fatal" -> "error";
                    default -> pass == 0 ? "error" : "info";
                };
                String location = boundText(entry.getAttribute("location"), 400);
                String message = "";
                NodeList texts = entry.getElementsByTagNameNS(SVRL, "text");
                if (texts.getLength() > 0) message = boundText(texts.item(0).getTextContent(), 800);
                findings.add(new Finding(rule, level, location, message));
            }
        }
        return findings;
    }
    private static final class SchemaMismatch extends Exception {}
    private static final class BoundedOutput extends OutputStream {
        final ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        @Override public void write(int val) throws IOException {
            if (bytes.size() >= REPORT_LIMIT) throw new IOException("report limit");
            bytes.write(val);
        }
        @Override public void write(byte[] buffer, int off, int len) throws IOException {
            if (len > REPORT_LIMIT - bytes.size()) throw new IOException("report limit");
            bytes.write(buffer, off, len);
        }
    }
    private static final class KnownInput implements LSInput {
        private InputStream bytes;
        private String id, publicId, base, encoding;
        KnownInput(byte[] data, String id, String publicId) {
            this.bytes = new ByteArrayInputStream(data); this.id = id; this.publicId = publicId; this.base = id;
        }
        public InputStream getByteStream() { return bytes; }
        public void setByteStream(InputStream x) { bytes = x; }
        public Reader getCharacterStream() { return null; }
        public void setCharacterStream(Reader x) { throw new UnsupportedOperationException(); }
        public String getStringData() { return null; }
        public void setStringData(String x) { throw new UnsupportedOperationException(); }
        public String getSystemId() { return id; }
        public void setSystemId(String x) { id = x; }
        public String getPublicId() { return publicId; }
        public void setPublicId(String x) { publicId = x; }
        public String getBaseURI() { return base; }
        public void setBaseURI(String x) { base = x; }
        public String getEncoding() { return encoding; }
        public void setEncoding(String x) { encoding = x; }
        public boolean getCertifiedText() { return false; }
        public void setCertifiedText(boolean x) {}
    }
    private static Result check(Path rules, Path input) {
        Document xml;
        try { xml = parse(readFile(input, XML_LIMIT)); }
        catch (Exception problem) { return new Result("technical", "", "xml_unreadable", List.of()); }
        if (hasHints(xml)) return new Result("technical", "", "external_hint", List.of());
        Profile p = profile(xml);
        if (p == null) return new Result("technical", "", "unknown_profile", List.of());
        Map<String,byte[]> manifest;
        try { manifest = officialRules(rules, p); }
        catch (Exception problem) { return new Result("technical", p.label, "rules_unavailable_or_mismatched", List.of()); }
        try {
            validateXsd(xml, manifest, p);
            List<Finding> findings = validateSchematron(xml, manifest, p);
            boolean valid = findings.stream().noneMatch(f -> "error".equals(f.level));
            return new Result(valid ? "valid" : "invalid", p.label, "schematron", findings);
        } catch (SchemaMismatch mismatch) {
            return new Result("invalid", p.label, "xsd", List.of(new Finding("XSD", "error", "", "")));
        } catch (Exception problem) { return new Result("technical", p.label, "engine_error", List.of()); }
    }
    private static String boundText(String raw, int limit) {
        if (raw == null || raw.isEmpty()) return "";
        StringBuilder out = new StringBuilder(Math.min(raw.length(), limit));
        boolean prevSpace = true;
        for (int i = 0; i < raw.length(); i++) {
            char c = raw.charAt(i);
            int type = Character.getType(c);
            boolean ws = Character.isWhitespace(c) || Character.isISOControl(c) || type == Character.FORMAT;
            if (ws) {
                if (!prevSpace) {
                    if (out.length() >= limit) break;
                    out.append(' ');
                    prevSpace = true;
                }
                continue;
            }
            if (out.length() >= limit) break;
            out.append(c);
            prevSpace = false;
        }
        if (out.length() > 0 && Character.isHighSurrogate(out.charAt(out.length() - 1))) {
            out.setLength(out.length() - 1);
        }
        return out.toString().trim();
    }
    private static String escapeXml(String raw) {
        StringBuilder out = new StringBuilder(raw.length());
        for (int i = 0; i < raw.length(); i++) {
            char c = raw.charAt(i);
            switch (c) {
                case '&': out.append("&amp;"); break;
                case '<': out.append("&lt;"); break;
                case '>': out.append("&gt;"); break;
                case '"': out.append("&quot;"); break;
                case '\'': out.append("&apos;"); break;
                default: out.append(c); break;
            }
        }
        return out.toString();
    }
    private static void write(Result result, Path destination) throws IOException {
        // Bounded structured report; keep optional location/message only for the first 300 findings within 900 KiB UTF-8.
        final int detailCountLimit = 300;
        final int outputBudget = 900 * 1024;
        StringBuilder s = new StringBuilder("<hybridXmlResult status=\"").append(escapeXml(result.status))
            .append("\" profile=\"").append(escapeXml(result.profile)).append("\" detail=\"").append(escapeXml(result.detail)).append("\">");
        int usedBytes = s.toString().getBytes(java.nio.charset.StandardCharsets.UTF_8).length + "</hybridXmlResult>".length();
        for (int i = 0; i < result.findings.size(); i++) {
            Finding finding = result.findings.get(i);
            StringBuilder base = new StringBuilder("<finding rule=\"").append(escapeXml(finding.rule))
                .append("\" level=\"").append(escapeXml(finding.level)).append('"');
            int baseBytes = base.toString().getBytes(java.nio.charset.StandardCharsets.UTF_8).length + 2;
            if (i < detailCountLimit) {
                StringBuilder extra = new StringBuilder();
                if (!finding.location.isEmpty()) extra.append(" location=\"").append(escapeXml(finding.location)).append('"');
                if (!finding.message.isEmpty()) extra.append(" message=\"").append(escapeXml(finding.message)).append('"');
                int extraBytes = extra.toString().getBytes(java.nio.charset.StandardCharsets.UTF_8).length;
                if (usedBytes + baseBytes + extraBytes <= outputBudget) {
                    base.append(extra);
                    baseBytes += extraBytes;
                }
            }
            base.append("/>");
            s.append(base);
            usedBytes += baseBytes;
        }
        s.append("</hybridXmlResult>");
        Files.writeString(destination, s.toString(), java.nio.charset.StandardCharsets.UTF_8,
            StandardOpenOption.CREATE_NEW, StandardOpenOption.WRITE);
    }
    public static void main(String[] args) {
        if (args.length != 3) { System.exit(2); return; }
        try { write(check(Path.of(args[0]), Path.of(args[1])), Path.of(args[2])); }
        catch (Exception unavailable) { System.exit(3); }
    }
}
