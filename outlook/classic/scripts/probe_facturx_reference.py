#!/usr/bin/env python3
"""Replay three synthetic official Factur-X 1.09.2 reference fixtures.

Engineering-only: does not run from the viewer, does not download and does not
certify Factur-X container metadata or prove Windows isolation. Requires local
trusted Java 21 and Poppler pdfdetach. Tests just the known exact publisher ZIP.
"""
import argparse
import io
from pathlib import Path, PurePosixPath
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile

from probe_verapdf import JAR_SHA256, JAR_SIZE_LIMIT, run_case, verified_bytes

FNFE_SHA256 = "8728ce11486d4aa6db24c6fd653ba0c655f0fc47f8d6f69b065f2922cc595467"
KOSIT_SHA256 = "799e64befca97d4080e03608c80b85dd5a5ecc5f4ae4f35d1116ec2855b9a7c9"
FNFE_ROOT = "France_RFE-97ba0f3d4ef2abed5780e9490d5c3a2be832ab1d/FNFE_RFE_INVOICE/"
FIXTURES = {
    "BASICWL": ("Facture_F20260023-LE_FOURNISSEUR-POUR-LE_CLIENT_BASICWL_FX.pdf", "BASIC-WL"),
    "EN16931": ("UC13_AUTOF202600028_EN16931_FX.pdf", "EN16931"),
    "EXTENDED": ("UC10_F202600004_MULTI-VENDEUR_EXTENDED_FX.pdf", "EXTENDED"),
}
SVRL = "http://purl.oclc.org/dsdl/svrl"
XSD_SOURCE = """import java.io.File;
import javax.xml.XMLConstants;
import javax.xml.transform.stream.StreamSource;
import javax.xml.validation.SchemaFactory;
class ValidateXml {
  public static void main(String[] args) throws Exception {
    var sf = SchemaFactory.newInstance(XMLConstants.W3C_XML_SCHEMA_NS_URI);
    sf.setProperty(XMLConstants.ACCESS_EXTERNAL_DTD, "");
    sf.setProperty(XMLConstants.ACCESS_EXTERNAL_SCHEMA, "file");
    var v = sf.newSchema(new File(args[0])).newValidator();
    v.setProperty(XMLConstants.ACCESS_EXTERNAL_DTD, "");
    v.setProperty(XMLConstants.ACCESS_EXTERNAL_SCHEMA, "");
    v.validate(new StreamSource(new File(args[1])));
  }
}
"""


def write_entry(archive, member, file):
    # No blanket extraction or caller-controlled path. Only known signed content.
    file.write_bytes(archive.read(FNFE_ROOT + member))


def stage_profile(archive, profile, filename, rules_file, work):
    prefix = f"Factur-X/{profile}/1xsd/"
    destination = work / profile
    destination.mkdir()
    xsd_files = []
    for member in archive.namelist():
        if member.startswith(FNFE_ROOT + prefix) and member.endswith(".xsd"):
            relative = PurePosixPath(member.removeprefix(FNFE_ROOT + prefix))
            if len(relative.parts) != 1 or relative.name in {"", ".", ".."}:
                raise ValueError("unexpected schema path")
            write_entry(archive, prefix + relative.name, destination / relative.name)
            xsd_files.append(relative.name)
    if len(xsd_files) != 4:
        raise ValueError("unexpected schema count for " + profile)
    for extension in (".xslt", "_codedb.xml"):
        name = f"FACTUR-X_{rules_file}{extension}"
        write_entry(archive, f"Factur-X/{profile}/2xslt/{name}", destination / name)
    write_entry(archive, f"Z.example/TEST/FX/{profile}/{filename}", work / (profile + ".pdf"))
    return destination


def rule_failures(svrl_path):
    with svrl_path.open("rb") as stream:
        raw = stream.read((1024 * 1024) + 1)
    if len(raw) > 1024 * 1024 or b"\0" in raw or b"<!DOCTYPE" in raw.upper():
        raise ValueError("unsupported report format")
    root = ET.fromstring(raw.decode("utf-8"))
    if root.tag != f"{{{SVRL}}}schematron-output" or root.find(f".//{{{SVRL}}}fired-rule") is None:
        raise ValueError("incomplete SVRL evidence")
    return [node.get("id") for node in root.findall(f".//{{{SVRL}}}failed-assert")]


def xml_component(java, profile, xsl_profile, work, source):
    dest = work / profile
    svrl = work / "result.svrl.xml"
    subprocess.run([java, "-Xmx384m", "ValidateXml.java", dest / f"Factur-X_{profile}.xsd", source],
                   cwd=work, timeout=35, check=True)
    subprocess.run([java, "-Xmx384m", "-Djavax.xml.accessExternalDTD=",
                    "-Djavax.xml.accessExternalStylesheet=file", "-cp", "kosit.jar",
                    "net.sf.saxon.Transform", f"-s:{source}", f"-xsl:{dest}/FACTUR-X_{xsl_profile}.xslt",
                    f"-o:{svrl}"], cwd=work, timeout=35, check=True)
    return rule_failures(svrl)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("java", "pdfdetach", "vera-jar", "kosit-jar", "fnfe-zip"):
        parser.add_argument("--" + name, required=True, type=Path)
    args = parser.parse_args()
    java, detach = (p.resolve(strict=True) for p in (args.java, args.pdfdetach))
    with tempfile.TemporaryDirectory(prefix="viewer-facturx-reference-") as directory:
        work = Path(directory)
        (work / "vera-cli.jar").write_bytes(verified_bytes(args.vera_jar, JAR_SHA256, JAR_SIZE_LIMIT))
        (work / "kosit.jar").write_bytes(verified_bytes(args.kosit_jar, KOSIT_SHA256, 150 * 1024 * 1024))
        (work / "ValidateXml.java").write_text(XSD_SOURCE, encoding="utf-8")
        with zipfile.ZipFile(io.BytesIO(verified_bytes(args.fnfe_zip, FNFE_SHA256, 50 * 1024 * 1024))) as archive:
            for profile, (filename, xsl_profile) in FIXTURES.items():
                stage_profile(archive, profile, filename, xsl_profile, work)
                pdfa, container_findings = run_case(java, work, profile)
                xml = work / (profile + ".xml")
                subprocess.run([detach, "-savefile", "factur-x.xml", "-o", xml, profile + ".pdf"],
                               cwd=work, timeout=20, check=True)
                findings = xml_component(java, profile, xsl_profile, work, xml)
                if not pdfa or container_findings or findings:
                    raise ValueError(f"{profile}: reference verdict differs")
                print(f"{profile}: PDF/A-3b conformant; XSD success; no failed Schematron assertion")
            # Arithmetic-only change in the detached synthetic XML. The PDF is
            # intentionally unmodified: both components have independent verdicts.
            sample = ET.parse(work / "EN16931.xml")
            due = sample.find(".//{*}SpecifiedTradeSettlementHeaderMonetarySummation/{*}DuePayableAmount")
            if due is None:
                raise ValueError("reference document has no payable amount")
            due.text = "999999.99"
            negative = work / "negative.xml"
            sample.write(negative, encoding="utf-8", xml_declaration=True)
            findings = xml_component(java, "EN16931", "EN16931", work, negative)
            if "BR-CO-16" not in findings:
                raise ValueError("the official rules did not reject the changed amount as expected")
            print("EN16931 synthetic wrong total: official BR-CO-16 reported")


if __name__ == "__main__":
    main()
