#!/usr/bin/env python3
"""Generate a factual local inventory from verified official validation archives."""
import argparse
from collections import Counter
import csv
import hashlib
from pathlib import Path
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

KOSIT = "2530cd107c414511c5d0462ec10f886910395abfca820db82e83d70bf01221a8"
FNFE = "85efcfbe1d6022501ba4a939586cc9cc92bb91e1c0fc1e707976e2208b905e34"
CEN = {
    "UBL": "bf02a0e3f6cbe692a4a28e70be7bdcaded5612b4169b543e13d6cb4f33c29e92",
    "CII": "e5f3235824b6b38454b1d54cf3f14e01efb5b33971fbefc4e64997d0ef619e89",
}
SCH = "{http://purl.oclc.org/dsdl/schematron}"
SVRL = "{http://purl.oclc.org/dsdl/svrl}"
XSL = "{http://www.w3.org/1999/XSL/Transform}"
PROFILES = ("EXTENDED", "EN16931", "BASIC WL", "BASIC", "MINIMUM")

def verified(path, digest):
    if not re.fullmatch(r"[a-fA-F0-9]{64}", digest):
        raise ValueError("A full SHA-256 digest is required")
    with path.open("rb") as stream:
        actual = hashlib.file_digest(stream, "sha256").hexdigest()
    if actual.lower() != digest.lower():
        raise ValueError(f"{path.name}: unexpected SHA-256 {actual}")
    return zipfile.ZipFile(path)

def parse(archive, member):
    with archive.open(member) as stream:
        data = stream.read(20 * 1024**2 + 1)
    if len(data) > 20 * 1024**2 or b"<!DOCTYPE" in data.replace(b"\0", b"").upper():
        raise ValueError(f"Refusing oversized XML or DTD: {member}")
    return ET.fromstring(data)

def conditions(root):
    parents = {child: node for node in root.iter() for child in node}
    runtime = root.tag in {XSL+"transform", XSL+"stylesheet"}
    if not runtime and any(root.iter(SCH+"include")):
        raise ValueError("Provide a flattened/preprocessed Schematron without include")
    types = {SVRL+"failed-assert", SVRL+"successful-report"} if runtime else {SCH+"assert", SCH+"report"}
    for node in root.iter():
        if node.tag not in types:
            continue
        ancestors = []
        p = node
        while p in parents:
            p = parents[p]
            ancestors.append(p)
        if runtime:
            rule = next((p for p in ancestors if p.tag == XSL+"template"), None)
            when = next((x for p in ancestors if p.tag == XSL+"choose" for x in p if x.tag == XSL+"when"),None)
            test = (when.get("test","") if when is not None else node.get("test",""))
            context = rule.get("match","") if rule is not None else ""
        else:
            rule = next((p for p in ancestors if p.tag == SCH+"rule"), None)
            test = node.get("test","")
            context = rule.get("context","") if rule is not None else ""
        def attr(key):
            return node.get(key) or next(("".join(n.itertext()).strip() for n in node if n.tag == XSL+"attribute" and n.get("name") == key), "")
        yield (node.tag.split("}")[-1], attr("id"), attr("flag") or attr("role"), context, test)

def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--kosit",type=Path,required=True)
    cli.add_argument("--cen-ubl",type=Path,required=True)
    cli.add_argument("--cen-cii",type=Path,required=True)
    cli.add_argument("--fnfe",type=Path,help="Public FNFE France_RFE 1.4.0.03 ZIP; three base profiles only")
    cli.add_argument("--ferd",type=Path,help="Locally obtained FeRD 2.5.2 ZIP, all five profiles")
    cli.add_argument("--ferd-sha256")
    cli.add_argument("--out",type=Path,required=True)
    args = cli.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)
    rows, matrix = [], []
    def add(archive, member, name, syntax, version, status):
        entries = list(conditions(parse(archive,member)))
        if not entries:
            raise ValueError("No rules in "+member)
        for i, entry in enumerate(entries,1):
            rows.append((name,syntax,version,member,i,*entry))
        matrix.append((name,syntax,version,status,len(entries),len({entry[1] for entry in entries if entry[1]}),member))
    with verified(args.kosit,KOSIT) as pkg:
        rules = parse(pkg,"scenarios.xml")
        with (args.out/"scenarios.csv").open("w",encoding="utf-8",newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(("scenario","match","resources"))
            for scenario in rules.iter():
                if scenario.tag.rsplit("}",1)[-1] != "scenario":
                    continue
                names = [(x.tag.rsplit("}",1)[-1],x.text or "") for x in scenario]
                name = next((v for k,v in names if k=="name"),"")
                match = next((v for k,v in names if k=="match"),"").strip()
                if not match:
                    continue
                locations = [(x.text or "").strip() for x in scenario.iter() if x.tag.rsplit("}",1)[-1] in {"location","uri","href"}]
                if not locations:
                    locations = [x.get("location") or x.get("href") for x in scenario.iter() if x.get("location") or x.get("href")]
                writer.writerow((name,match," | ".join(x for x in locations if x)))
        for syntax,prefix,source in (("UBL","ubl/2.1","ubl"),("CII","cii/16b","cii")):
            add(pkg,f"resources/{prefix}/xsl/EN16931-{syntax}-validation.xsl","EN16931",syntax,"1.3.16","configured-kosit")
            add(pkg,f"resources/xrechnung/3.0.2/xsl/XRechnung-{syntax}-validation.xsl","XRechnung",syntax,"3.0.2@2026-08-31","configured-kosit")
            with verified(getattr(args,"cen_"+source),CEN[syntax]) as current:
                add(current,f"schematron/preprocessed/EN16931-{syntax}-validation-preprocessed.sch","EN16931",syntax,"1.3.17","reference-not-active")
    for profile in PROFILES:
        if not args.ferd and (not args.fnfe or profile not in ("EXTENDED","EN16931","BASIC WL")):
            matrix.append(("Factur-X "+profile,"CII","1.09.2","not-inventoried-no-official-archive","","",""))
    if args.ferd:
        with verified(args.ferd,args.ferd_sha256 or "") as pkg:
            groups = {profile:[] for profile in PROFILES}
            for member in pkg.namelist():
                name = Path(member).stem.upper()
                if not member.lower().endswith(".sch") or not ("FACTUR" in name or "ZUGFERD" in name):
                    continue
                group = next((profile for profile in PROFILES if re.sub("[^A-Z0-9]","",name).endswith(profile.replace(" ",""))), None)
                if group:
                    groups[group].append(member)
            for profile, members in groups.items():
                if len(members) != 1:
                    raise ValueError(f"Expected one official Schematron for {profile}; found {members}")
                root = parse(pkg,members[0])
                title = root.findtext(SCH+"title",default="")
                if "1.09.2" not in title:
                    raise ValueError(f"Not the supported FeRD reference version: {members[0]}: {title}")
                add(pkg,members[0],"Factur-X "+profile,"CII","1.09.2","reference-runtime-not-verified")
    elif args.fnfe:
        with verified(args.fnfe,FNFE) as pkg:
            for profile,folder,suffix in (("BASIC WL","BASICWL","BASIC-WL"),("EN16931","EN16931","EN16931"),("EXTENDED","EXTENDED","EXTENDED")):
                path = f"/FNFE_RFE_INVOICE/Factur-X/{folder}/schematron/FACTUR-X_{suffix}.sch"
                matches = [f for f in pkg.namelist() if f.endswith(path)]
                if len(matches) != 1:
                    raise ValueError("Missing or repeated FNFE base-profile source: "+path)
                add(pkg,matches[0],"Factur-X "+profile,"CII","1.09.2","fnfe-base-rules-reference-not-active")
    # Comparison is index-only: compiled XSL and source SCH can express the
    # same condition differently. Especially for recurring IDs, the catalog
    # rows retain context and operators for independent review.
    gaps=[]
    for syntax in ("UBL","CII"):
        counts = {
            version:Counter(row[6] for row in rows
                            if row[:3]==("EN16931",syntax,version) and row[6])
            for version in ("1.3.16","1.3.17")
        }
        active, reference = counts["1.3.16"], counts["1.3.17"]
        for rule_id in sorted(active.keys() | reference.keys()):
            left, right=active[rule_id],reference[rule_id]
            status=("in-both-context-equivalence-not-verified" if left and right else
                    "older-koSIT-only" if left else "newer-reference-only")
            gaps.append((syntax,rule_id,left,right,status))
    columns = [
        ("cen-version-gap.csv",("syntax","rule_id","kosit_1_3_16_occurrences","reference_1_3_17_occurrences","status"),gaps),
        ("catalog.csv",("standard","syntax","version","member","position","kind","rule_id","severity_raw","context","test"),rows),
        ("coverage.csv",("standard","syntax","version","status","conditions","distinct_rule_ids","member"),matrix),
    ]
    for filename, header, values in columns:
        with (args.out/filename).open("w",encoding="utf-8",newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(header)
            writer.writerows(values)
    for line in matrix:
        print(" | ".join(map(str,line[:6])))

if __name__ == "__main__":
    try:
        main()
    except (OSError,ValueError,KeyError,zipfile.BadZipFile,ET.ParseError) as error:
        sys.exit(str(error))
