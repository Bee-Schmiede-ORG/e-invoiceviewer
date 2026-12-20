#!/usr/bin/env python3
"""Replay the FeRD XML worker with publisher fixtures and safe mutations."""
import argparse
import io
from pathlib import Path
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile

from probe_facturx_reference import KOSIT_SHA256
from probe_verapdf import verified_bytes
from pack_ferd_rules import SOURCE_SHA, rule_paths

RULES_SHA = "6c5497c93c4f5f9c137644ca132544b849a1aff3fe23020408ef7365c88cfb46"
XML_NS = "urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
RAM = "urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
XSI = "http://www.w3.org/2001/XMLSchema-instance"
FIXTURES = {
    "MINIMUM": "0. MINIMUM/MINIMUM_Rechnung/MINIMUM_Rechnung",
    "BASIC WL": "1. BASIC WL/BASIC-WL_Einfach/BASIC-WL_Einfach",
    "BASIC": "2. BASIC/B01_Einfach/B01_01_Einfach",
    "EN16931": "3. EN16931/E05_Einfach/E05_01_Einfach",
    "EXTENDED": "4. EXTENDED/X19_Warenrechnung/X19_01_Warenrechnung",
}


def run(java, worker, jar, rules, case, xml, work):
    input_xml = work / (case + "-input.xml")
    report_xml = work / (case + "-report.xml")
    input_xml.write_bytes(xml)
    command = [str(java), "-Xmx208m", "-Djava.awt.headless=true", "-Djavax.xml.accessExternalDTD=",
               "-Djavax.xml.accessExternalSchema=", "-Djavax.xml.accessExternalStylesheet=",
               "-cp", str(jar), str(worker), str(rules), str(input_xml), str(report_xml)]
    subprocess.run(command, cwd=work, timeout=35, check=True)
    raw_report = report_xml.read_bytes()
    if len(raw_report) >= 1024 * 1024:
        raise ValueError(f"{case}: report exceeded 1 MiB budget ({len(raw_report)} bytes)")
    root = ET.fromstring(raw_report)
    if root.tag != "hybridXmlResult" or set(root.attrib) != {"status", "profile", "detail"}:
        raise ValueError(f"{case}: worker protocol did not match contract")
    findings = [(x.get("rule"), x.get("level")) for x in root.findall("./finding")]
    details = [(x.get("rule"), x.get("level"), x.get("location", ""), x.get("message", "")) for x in root.findall("./finding")]
    print(f"{case}: {root.get('status')}, {root.get('profile')}, {root.get('detail')}, {findings}", flush=True)
    return root.get("status"), root.get("profile"), root.get("detail"), findings, details


def require(result, status, profile, detail, finding=None):
    if result[:3] != (status, profile, detail) or (finding is not None and finding not in result[3]):
        raise ValueError(f"mismatched verdict: {result}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("java", "kosit-jar", "ferd-zip", "ferd-source"):
        parser.add_argument("--" + name, required=True, type=Path)
    parser.add_argument("--worker", type=Path,
                        default=Path(__file__).resolve().parents[1] / "validators" / "HybridXmlCheck.java")
    args = parser.parse_args()
    java, worker = args.java.resolve(strict=True), args.worker.resolve(strict=True)
    with tempfile.TemporaryDirectory(prefix="viewer-hybrid-xml-") as directory:
        work = Path(directory)
        jar, rules, mismatch = work / "kosit.jar", work / "ferd.zip", work / "other.zip"
        jar.write_bytes(verified_bytes(args.kosit_jar, KOSIT_SHA256, 150 * 1024 * 1024))
        rules_data = verified_bytes(args.ferd_zip, RULES_SHA, 40 * 1024 * 1024)
        rules.write_bytes(rules_data)
        mismatch.write_bytes(b"not the approved package")
        with zipfile.ZipFile(io.BytesIO(verified_bytes(args.ferd_source, SOURCE_SHA, 40 * 1024 * 1024))) as z, zipfile.ZipFile(io.BytesIO(rules_data)) as slim:
            expected = set(rule_paths())
            if set(slim.namelist()) != expected | {"LICENSE-Apache-2.0.txt", "NOTICE.txt"} or len(slim.namelist()) != 32:
                raise ValueError("unexpected files in FeRD runtime package")
            if any(slim.read(name) != z.read(name) for name in expected):
                raise ValueError("technical rules differ from the publisher files")
            print("All 30 runtime rules byte-identical; only rules, license and notice packaged.")
            invoice = {}
            for i, (profile, case) in enumerate(FIXTURES.items()):
                raw = z.read(f"Beispiele/{case}.xml")
                invoice[profile] = raw
                result = run(java, worker, jar, rules, f"publisher-{i}", raw, work)
                require(result, "valid", profile, "schematron")
        original = invoice["EN16931"]

        def mutated(name, edit, status, profile, detail, finding=None):
            root = ET.fromstring(original)
            edit(root)
            raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            result = run(java, worker, jar, rules, name, raw, work)
            require(result, status, profile, detail, finding)
            return result

        def amount(root):
            node = root.find(f".//{{{RAM}}}SpecifiedTradeSettlementHeaderMonetarySummation/{{{RAM}}}DuePayableAmount")
            node.text = "999999.99"

        def missing(root):
            doc = root.find(f"{{{XML_NS}}}ExchangedDocument")
            doc.remove(doc.find(f"{{{RAM}}}TypeCode"))

        def other_profile(root):
            root.find(f"{{{XML_NS}}}ExchangedDocumentContext/{{{RAM}}}GuidelineSpecifiedDocumentContextParameter/{{{RAM}}}ID").text = "urn:example:unsupported"

        wrong = mutated("wrong-total", amount, "invalid", "EN16931", "schematron", ("BR-CO-16", "error"))
        if not any(r == "BR-CO-16" and loc and msg for r, _, loc, msg in wrong[4]):
            raise ValueError(f"Expected location and message for BR-CO-16: {wrong[4]}")
        mutated("missing-required-field", missing, "invalid", "EN16931", "xsd", ("XSD", "error"))
        mutated("unknown-profile", other_profile, "technical", "", "unknown_profile")
        mutated("unapproved-hint", lambda r: r.set(f"{{{XSI}}}schemaLocation", "urn:example:unused urn:example:local"),
                "technical", "", "external_hint")
        require(run(java, worker, jar, mismatch, "wrong-package", original, work),
                "technical", "EN16931", "rules_unavailable_or_mismatched")
        require(run(java, worker, jar, work / "missing.zip", "no-package", original, work),
                "technical", "EN16931", "rules_unavailable_or_mismatched")
        require(run(java, worker, jar, rules, "malformed-xml", b"<invoice>", work), "technical", "", "xml_unreadable")


if __name__ == "__main__":
    main()
