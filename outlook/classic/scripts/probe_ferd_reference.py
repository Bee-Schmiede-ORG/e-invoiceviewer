#!/usr/bin/env python3
"""Replay the five official ZUGFeRD 2.5.2 samples; not production code."""
import argparse
import io
from pathlib import Path, PurePosixPath
import re
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile

from probe_facturx_reference import KOSIT_SHA256, XSD_SOURCE, rule_failures
from probe_verapdf import JAR_SHA256, JAR_SIZE_LIMIT, run_case, verified_bytes

FERD_SHA256 = "4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e"
PDF_A = "http://www.aiim.org/pdfa/ns/id/"
FX = "urn:factur-x:pdfa:CrossIndustryDocument:invoice:1p0#"
RSM = "urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
RAM = "urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
GUIDE = f"{{{RSM}}}ExchangedDocumentContext/{{{RAM}}}GuidelineSpecifiedDocumentContextParameter/{{{RAM}}}ID"
FIXTURES = [
    ("MINIMUM", "MINIMUM", "0. MINIMUM/MINIMUM_Rechnung/MINIMUM_Rechnung", "urn:factur-x.eu:1p0:minimum"),
    ("BASICWL", "BASIC-WL", "1. BASIC WL/BASIC-WL_Einfach/BASIC-WL_Einfach", "urn:factur-x.eu:1p0:basicwl"),
    ("BASIC", "BASIC", "2. BASIC/B01_Einfach/B01_01_Einfach", "urn:cen.eu:en16931:2017#compliant#urn:factur-x.eu:1p0:basic"),
    ("EN16931", "EN16931", "3. EN16931/E05_Einfach/E05_01_Einfach", "urn:cen.eu:en16931:2017"),
    ("EXTENDED", "EXTENDED", "4. EXTENDED/X19_Warenrechnung/X19_01_Warenrechnung",
     "urn:cen.eu:en16931:2017#conformant#urn:factur-x.eu:1p0:extended"),
]


def safe_text(raw):
    if len(raw) > 1024 * 1024 or b"\0" in raw or b"<!DOCTYPE" in raw.upper() or b"<!ENTITY" in raw.upper():
        raise ValueError("unexpected fixture XML")
    return raw.decode("utf-8-sig")


def peek(command, cwd):
    return subprocess.run(command, cwd=cwd, timeout=20, check=True, stdout=subprocess.PIPE).stdout


def field(root, ns, name):
    key = f"{{{ns}}}{name}"
    values = [element.attrib[key] for element in root.iter() if key in element.attrib]
    values += [element.text for element in root.iter(key)]
    if len(values) != 1 or not values[0]:
        raise ValueError(f"missing or ambiguous XMP {name}")
    return values[0]


def check_metadata(meta, pdf, profile, work, flavour, xmp_expected):
    root = ET.fromstring(safe_text(peek([meta, "-meta", pdf], work)))
    if field(root, PDF_A, "part") != "3" or field(root, PDF_A, "conformance") != flavour[-1].upper():
        raise ValueError(f"{profile}: PDF/A metadata differs")
    if not xmp_expected:
        if any(f"{{{FX}}}ConformanceLevel" in element.attrib or element.tag == f"{{{FX}}}ConformanceLevel"
               for element in root.iter()):
            raise ValueError(f"{profile}: publisher metadata changed")
        return
    expected = {
                (FX, "DocumentFileName"): "factur-x.xml", (FX, "Version"): "1.0",
                (FX, "DocumentType"): "INVOICE",
                (FX, "ConformanceLevel"): {"BASICWL": "BASIC WL", "EN16931": "EN 16931"}.get(profile, profile)}
    for (ns, name), value in expected.items():
        if field(root, ns, name) != value:
            raise ValueError(f"{profile}: XMP {name} differs from test case")


def xml_checks(java, xsd, xsl, source, work):
    subprocess.run([java, "-Xmx384m", "ValidateXml.java", xsd, source],
                   cwd=work, timeout=35, check=True)
    svrl = work / "official-result.svrl.xml"
    subprocess.run([java, "-Xmx384m", "-Djavax.xml.accessExternalDTD=",
                    "-Djavax.xml.accessExternalStylesheet=file", "-cp", "kosit.jar",
                    "net.sf.saxon.Transform", f"-s:{source}", f"-xsl:{xsl}", f"-o:{svrl}"],
                   cwd=work, timeout=35, check=True)
    return rule_failures(svrl)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("java", "pdfdetach", "pdfinfo", "vera-jar", "kosit-jar", "ferd-zip"):
        parser.add_argument("--" + name, required=True, type=Path)
    args = parser.parse_args()
    java, detach, meta = (p.resolve(strict=True) for p in (args.java, args.pdfdetach, args.pdfinfo))
    with tempfile.TemporaryDirectory(prefix="viewer-ferd-reference-") as directory:
        work = Path(directory)
        (work / "vera-cli.jar").write_bytes(verified_bytes(args.vera_jar, JAR_SHA256, JAR_SIZE_LIMIT))
        (work / "kosit.jar").write_bytes(verified_bytes(args.kosit_jar, KOSIT_SHA256, 150 * 1024 * 1024))
        (work / "ValidateXml.java").write_text(XSD_SOURCE, encoding="utf-8")
        with zipfile.ZipFile(io.BytesIO(verified_bytes(args.ferd_zip, FERD_SHA256, 40 * 1024 * 1024))) as archive:
            for index, (profile, xsl_id, example, guidance) in enumerate(FIXTURES):
                schema_name = f"Factur-X_1.09.2_{profile}"
                prefix = f"Schema/{index}_{schema_name}/"
                rules = work / profile
                rules.mkdir()
                paths = [name for name in archive.namelist() if name.startswith(prefix)
                         and name.endswith(".xsd") and len(PurePosixPath(name[len(prefix):]).parts) == 1]
                if len(paths) != 4:
                    raise ValueError(f"{profile}: mismatched XSD manifest")
                for name in paths:
                    (rules / PurePosixPath(name).name).write_bytes(archive.read(name))
                for ext in (".xslt", "_codedb.xml"):
                    name = f"FACTUR-X_{xsl_id}{ext}"
                    (rules / name).write_bytes(archive.read(f"{prefix}_XSLT_{xsl_id}/{name}"))
                pdf = work / (profile + ".pdf")
                pdf.write_bytes(archive.read(f"Beispiele/{example}_fx.pdf"))
                counterpart = archive.read(f"Beispiele/{example}.xml")
                flavour = "3b" if index < 2 else "3u"
                result, violations = run_case(java, work, profile, flavour)
                if not result or violations:
                    raise ValueError(f"{profile}: PDF/A verdict differed")
                check_metadata(meta, pdf, profile, work, flavour, index < 2)
                attachments = peek([detach, "-list", pdf], work).decode("utf-8")
                if len(re.findall(r"^\d+: factur-x\.xml\s*$", attachments, re.M)) != 1:
                    raise ValueError(f"{profile}: missing or duplicate factur-x.xml attachment")
                xml = work / (profile + ".xml")
                subprocess.run([detach, "-savefile", "factur-x.xml", "-o", xml, pdf],
                               cwd=work, timeout=20, check=True)
                extracted = safe_text(xml.read_bytes())
                if (ET.canonicalize(extracted, strip_text=True, rewrite_prefixes=True)
                        != ET.canonicalize(safe_text(counterpart), strip_text=True, rewrite_prefixes=True)):
                    raise ValueError(f"{profile}: embedded XML differs from official standalone XML")
                invoice = ET.fromstring(extracted)
                if invoice.tag != f"{{{RSM}}}CrossIndustryInvoice" or invoice.findtext(GUIDE) != guidance:
                    raise ValueError(f"{profile}: unexpected official XML profile")
                xsd, xsl = rules / (schema_name + ".xsd"), rules / f"FACTUR-X_{xsl_id}.xslt"
                if xml_checks(java, xsd, xsl, xml, work):
                    raise ValueError(f"{profile}: official rules reported findings")
                xmp = "Factur-X XMP fields match" if index < 2 else "Factur-X XMP ConformanceLevel absent (not full hybrid conformance)"
                print(f"{profile}: PDF/A-{flavour}, attachment, XSD and Schematron passed; {xmp}", flush=True)
                if profile == "EN16931":
                    due = invoice.find(f".//{{{RAM}}}SpecifiedTradeSettlementHeaderMonetarySummation/{{{RAM}}}DuePayableAmount")
                    if due is None:
                        raise ValueError("EN16931 sample lacks expected payable amount")
                    due.text = "999999.99"
                    negative = work / "negative.xml"
                    ET.ElementTree(invoice).write(negative, encoding="utf-8", xml_declaration=True)
                    if "BR-CO-16" not in xml_checks(java, xsd, xsl, negative, work):
                        raise ValueError("expected BR-CO-16 for the synthetic changed total")
                    print("EN16931 changed detached XML amount: BR-CO-16 rejected", flush=True)


if __name__ == "__main__":
    main()
