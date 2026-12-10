#!/usr/bin/env python3
"""Exercise the pinned KoSIT rule package with public synthetic test invoices."""
import argparse
import csv
import hashlib
from pathlib import Path
import re
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile

from rule_inventory import KOSIT, verified

JAR_SHA = "799e64befca97d4080e03608c80b85dd5a5ecc5f4ae4f35d1116ec2855b9a7c9"
UBL_SHA = "74fb09c609d5fba15a8c543060998d3b92858f56a81fb5b0ed244d6794e498d1"
CII_SHA = "727b51982a84c9b406599a7384783570910440ed405c9bb6d918b22442636886"

def load(path,digest):
    value=path.read_bytes()
    if hashlib.sha256(value).hexdigest()!=digest:
        raise ValueError(f"{path.name}: unexpected digest")
    return value

def swap(xml, pattern, replacement):
    new, count=re.subn(pattern,replacement,xml,count=1)
    if count!=1:
        raise ValueError(f"Mutation did not find the fixture element: {pattern!r}")
    return new

def run(args):
    ubl=load(args.ubl,UBL_SHA)
    cii=load(args.cii,CII_SHA)
    load(args.jar,JAR_SHA)
    cases=[
        ("valid-ubl",ubl,"accept",None),
        ("valid-cii",cii,"accept",None),
        ("missing-buyer-reference",swap(ubl,rb'<cbc:BuyerReference>[^<]+</cbc:BuyerReference>',b''),"reject","BR-DE-15"),
        # The official configuration reports this checksum finding as warning and accepts.
        ("iban-checksum",swap(ubl,rb'DE79000000001234567890',b'DE00000000001234567890'),"accept","BR-DE-19"),
        ("sums",swap(ubl,rb'(<cbc:PayableAmount[^>]*>)[^<]+',rb'\g<1>999999.99'),"reject","BR-CO-16"),
        ("tax",swap(ubl,rb'(<cac:TaxSubtotal>\s*<cbc:TaxableAmount[^>]*>[^<]+</cbc:TaxableAmount>\s*<cbc:TaxAmount[^>]*>)[^<]+',rb'\g<1>99.99'),"reject","BR-CO-17"),
        ("rounding",swap(ubl,rb'(<cbc:PayableAmount[^>]*>)[^<]+',rb'\g<1>336.901'),"reject","BR-DEC-18"),
        ("currency-codelist",swap(ubl,rb'(<cbc:DocumentCurrencyCode>)[^<]+',rb'\g<1>ZZZ'),"reject","BR-CL-04"),
    ]
    args.out.parent.mkdir(parents=True,exist_ok=True)
    results=[]
    missing=[]
    with tempfile.TemporaryDirectory(prefix="xrechnung-regression-") as raw:
        directory=Path(raw)
        rules=directory/"rules"
        with verified(args.kosit,KOSIT) as pkg:
            pkg.extractall(rules)  # Only the exact pinned KoSIT bytes.
        for label, invoice, expected, code in cases:
            work=directory/label
            work.mkdir()
            path=work/"invoice.xml"
            path.write_bytes(invoice)
            process=subprocess.run(["java","-Dfile.encoding=UTF-8","-Djavax.xml.accessExternalDTD=",
                "-Djavax.xml.accessExternalSchema=file","-Djavax.xml.accessExternalStylesheet=file",
                "-Xmx384m","-jar",str(args.jar.resolve()),"-s",str(rules/"scenarios.xml"),
                "-r",str(rules),"-o",str(work),str(path)],capture_output=True,timeout=60)
            report=work/"invoice-report.xml"
            if not report.is_file() or report.stat().st_size>4*1024**2:
                raise RuntimeError(f"{label}: no readable report, process exit {process.returncode}")
            root=ET.parse(report).getroot()
            outcome=next((x.tag.rsplit("}",1)[-1] for x in root.iter() if x.tag.rsplit("}",1)[-1] in {"accept","reject"}),"no-verdict")
            emitted=sorted({
                (x.get("code") or x.get("id"),x.get("level") or x.get("severity") or x.get("flag") or "")
                for x in root.iter() if x.tag.rsplit("}",1)[-1]=="message" and (x.get("code") or x.get("id"))
            })
            rules_with_severity=" | ".join(f"{rule}:{severity}" for rule,severity in emitted)
            print(f"{label}: {outcome}, expected={expected or 'observation'}, rule={code or '-'}, found={rules_with_severity}")
            results.append((label,expected or "observation",outcome,code or "",rules_with_severity,process.returncode))
            if expected and (outcome!=expected or (code and not any(rule==code for rule,_ in emitted)) or
                    (label=="iban-checksum" and ("BR-DE-19","warning") not in emitted)):
                missing.append(label)
    with args.out.open("w",encoding="utf-8",newline="") as stream:
        writer=csv.writer(stream)
        writer.writerow(("fixture","expected","actual","expected_rule","reported_rules_with_severity","exit_code"))
        writer.writerows(results)
    if missing:
        raise SystemExit("Failed expectations (see CSV/log): "+", ".join(missing))

if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    for name in ("jar","kosit","ubl","cii","out"):
        cli.add_argument("--"+name,type=Path,required=True)
    run(cli.parse_args())
