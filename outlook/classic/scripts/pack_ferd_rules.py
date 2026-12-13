
"""Create the pinned technical FeRD subset, byte-for-byte, without non-runtime content."""
import hashlib
from pathlib import Path
import zipfile

SOURCE_SHA = "4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e"
PROFILES = (("MINIMUM", "MINIMUM"), ("BASICWL", "BASIC-WL"), ("BASIC", "BASIC"),
            ("EN16931", "EN16931"), ("EXTENDED", "EXTENDED"))
XSD_SUFFIXES = ("", "_urn_un_unece_uncefact_data_standard_QualifiedDataType_100",
                "_urn_un_unece_uncefact_data_standard_ReusableAggregateBusinessInformationEntity_100",
                "_urn_un_unece_uncefact_data_standard_UnqualifiedDataType_100")
NOTICE = """ZUGFeRD 2.5.2 / Factur-X 1.09.2 (2026-08-04)
Origin: FeRD (AWV e.V.) and FNFE-MPE, ZUGFeRD 2.5.2 DE.
https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-252-deutsch
https://www.ferd-net.de/ueber-uns/ressourcen-1/veroeffentlichungen/haftungsausschluss-und-nutzungsrechte

Belegvisier is an application of the EN 16931 publication through ZUGFeRD.
Reproduction of these technical contents is with permission of CEN and DIN
as copyright holders of the standard, under the published FeRD conditions.
This does not imply endorsement by CEN, DIN, FeRD or FNFE-MPE.

The XML schemas and Schematron runtime (compiled XSLT and their required
machine-readable CodeDB files) are used unmodified under Apache License 2.0.
See LICENSE-Apache-2.0.txt; original headers and attributions are preserved.
Specifications, examples, uncompiled rules, spreadsheets and logos are not included.
"""


def rule_paths():
    for index, (profile, sheet) in enumerate(PROFILES):
        schema = f"Factur-X_1.09.2_{profile}"
        directory = f"Schema/{index}_{schema}"
        yield from (f"{directory}/{schema}{suffix}.xsd" for suffix in XSD_SUFFIXES)
        prefix = f"{directory}/_XSLT_{sheet}/FACTUR-X_{sheet}"
        yield prefix + ".xslt"
        yield prefix + "_codedb.xml"


def pack(source, target):
    if hashlib.sha256(source.read_bytes()).hexdigest() != SOURCE_SHA:
        raise ValueError("Unexpected FeRD source archive")
    license_file = Path(__file__).resolve().parents[1] / "licenses/FeRD-Apache-2.0.txt"
    with zipfile.ZipFile(source) as source_zip, zipfile.ZipFile(target, "w") as output:
        for name in sorted(rule_paths()):
            if source_zip.namelist().count(name) != 1:
                raise ValueError(f"Missing or duplicate entry: {name}")
            output.writestr(zipfile.ZipInfo(name), source_zip.read(name))
        output.writestr(zipfile.ZipInfo("LICENSE-Apache-2.0.txt"), license_file.read_bytes())
        output.writestr(zipfile.ZipInfo("NOTICE.txt"), NOTICE.encode("ascii"))


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("target", type=Path)
    args = parser.parse_args()
    pack(args.source, args.target)

