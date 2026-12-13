"""Build the single-user NSIS installer from the tested Windows job's ZIP."""
import argparse
import hashlib
import os
from pathlib import Path, PurePosixPath
import re
import stat
import struct
import subprocess
import tempfile
import zipfile

HERE = Path(__file__).resolve().parent

def pe_machine(path):
    body = path.read_bytes()
    offset = struct.unpack_from("<I", body, 0x3c)[0]
    if body[:2] != b"MZ" or body[offset:offset+4] != b"PE\0\0":
        raise ValueError(f"{path.name}: keine PE-Datei")
    return struct.unpack_from("<H", body, offset+4)[0]

def sha(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path)
    parser.add_argument("--out", type=Path, default=Path("candidate"))
    args = parser.parse_args()
    if os.environ.get("BELEGVISIER_INTERNAL_FERD_REVIEW") != "1":
        raise SystemExit("FeRD #71: package is internal only; no external distribution.")
    version = re.search(r'Version="([0-9]+\.[0-9]+\.[0-9]+)"',
                        (HERE.parent / "src/ProductInfo.cs").read_text(encoding="utf-8")).group(1)
    if args.archive.name != f"viewer-{version}-windows.zip":
        raise ValueError("Versionsname der Archivdatei stimmt nicht überein")
    expected = args.archive.with_suffix(".zip.sha256").read_text(encoding="ascii").split()[0]
    if sha(args.archive) != expected:
        raise ValueError("Die SHA-256-Prüfsumme des Windows-Builds stimmt nicht überein")
    output = args.out.resolve()
    output.mkdir(parents=True, exist_ok=True)
    target = output / f"viewer-{version}-setup.exe"
    with tempfile.TemporaryDirectory(prefix="viewer-payload-") as work:
        payload = Path(work)
        with zipfile.ZipFile(args.archive) as source:
            names = set()
            for item in source.infolist():
                name = PurePosixPath(item.filename)
                if (name.is_absolute() or ".." in name.parts or "\\" in item.filename or ":" in item.filename
                        or item.filename.casefold() in names or stat.S_ISLNK(item.external_attr >> 16)):
                    raise ValueError("Nicht erlaubter oder doppelter ZIP-Eintrag")
                names.add(item.filename.casefold())
            if source.testzip() is not None:
                raise ValueError("Beschädigtes Windows-ZIP")
            source.extractall(payload)
        for folder, machine in (("x86", 0x14c), ("x64", 0x8664)):
            for name in ("OutlookSetup.exe", "OutlookPreview.exe", "WebView2Loader.dll"):
                if pe_machine(payload / folder / name) != machine:
                    raise ValueError(f"{folder}/{name}: falsche Architektur")
            for name in ("EInvoiceViewer.Outlook.dll", "UglyToad.PdfPig.dll", "OutlookPreview.exe.config",
                         "INSTALLATION-DE.md", "VALIDIERUNG-DE.md", "VALIDIERUNG-VERSIONEN.json", "validators/HybridXmlCheck.java"):
                if not (payload / folder / name).is_file():
                    raise ValueError(f"{folder}/{name}: fehlt")
        if pe_machine(payload / "Validation/jre-21/bin/java.exe") != 0x8664:
            raise ValueError("Validation/jre-21/bin/java.exe: falsche Architektur")
        expected_validation = {
            "Validation/validator-1.6.3-standalone.jar": "799e64befca97d4080e03608c80b85dd5a5ecc5f4ae4f35d1116ec2855b9a7c9",
            "Validation/cli-1.30.4.jar": "61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac",
            "Validation/XRechnung/scenarios.xml": "3e8161a39dfaa6aea4d990b279aab848be4f4c6169e820f354a159bda7693fb0",
            "Validation/Factur-X/ZUGFeRD-2.5.2-rules.zip": "5d54c34e4e07ead019f1831be232e1f1b1b4fe522545b0a5a7510fd93a1a6592",
        }
        for rel, digest in expected_validation.items():
            item = payload / rel
            if not item.is_file() or sha(item) != digest:
                raise ValueError(f"{rel}: fehlt oder SHA-256 stimmt nicht überein")
        subprocess.run(["makensis", "-VERSION"], check=True)
        subprocess.run(["makensis", f"-DPAYLOAD={payload}", f"-DVERSION={version}",
                        f"-DOUTPUT={target}", str(HERE / "ViewerSetup.nsi")], check=True)
    if pe_machine(target) not in (0x14c, 0x8664):
        raise ValueError("Das Installationsprogramm ist keine unterstützte Windows-EXE")
    target.with_suffix(".exe.sha256").write_text(f"{sha(target)}  {target.name}\n", encoding="ascii")
    print("Einzelner Windows-Installer:", target)

if __name__ == "__main__":
    main()
