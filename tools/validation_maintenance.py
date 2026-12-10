#!/usr/bin/env python3
"""Offline verification/staging and read-only upstream discovery. No installation."""
import argparse
import datetime as dt
import hashlib
from html.parser import HTMLParser
import io
import json
import os
from pathlib import Path, PurePosixPath
import re
import shutil
import stat
import sys
import urllib.request
import zipfile

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "outlook/classic/validation-versions.json"
TARGET_REPO = "Bee-Schmiede-ORG/e-invoiceviewer"
FERD = "https://www.ferd-net.de/en/downloads/publications"
API = "https://api.github.com"
MAX_RESPONSE = 2 * 1024 * 1024
MAX_JAR = 128 * 1024 * 1024
MAX_RULES = 32 * 1024 * 1024
MAX_VIEWER = 128 * 1024 * 1024
MAX_EXTRACTED = 96 * 1024 * 1024
IDENT = re.compile(r"[a-z0-9][a-z0-9-]{0,40}")
REPO = re.compile(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+")
VERSION = r"(?:0|[1-9][0-9]{0,4})(?:\.(?:0|[1-9][0-9]{0,4})){1,3}"


def version_key(value, kind="number"):
    if kind == "date":
        if not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value):
            raise ValueError(f"Unerwartete Kalender-Version: {value!r}")
        return dt.date.fromisoformat(value)
    if kind != "number" or not re.fullmatch(VERSION, value):
        raise ValueError(f"Unerwartete numerische Version: {value!r}")
    parts = tuple(map(int, value.split(".")))
    return parts + (0,) * (4 - len(parts))


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *args, **kwargs):
        return None


NETWORK = urllib.request.build_opener(NoRedirect())


def http(url, method="GET", token=None, data=None, accept="application/vnd.github+json"):
    # Never send the GitHub token anywhere except the official GitHub API.
    if token and not url.startswith(API + "/"):
        raise ValueError("Token außerhalb der GitHub API nicht erlaubt.")
    headers = {"Accept": accept, "User-Agent": "Bee-Schmiede-Validation-Monitor/1"}
    if token:
        headers["Authorization"] = "Bearer " + token
    if data is not None:
        headers["Content-Type"] = "application/json"
        data = json.dumps(data).encode("utf-8")
    request = urllib.request.Request(url, data=data, method=method, headers=headers)
    with NETWORK.open(request, timeout=20) as response:
        payload = response.read(MAX_RESPONSE + 1)
    if len(payload) > MAX_RESPONSE:
        raise ValueError("Upstream-Antwort überschreitet das Größenlimit.")
    return payload


class FerdTitles(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.inside = False
        self.heading = []
        self.versions = set()

    def handle_starttag(self, tag, _attrs):
        if tag == "h4":
            self.inside = True
            self.heading = []

    def handle_endtag(self, tag):
        if tag == "h4" and self.inside:
            self.inside = False
            heading = " ".join("".join(self.heading).split())
            match = re.fullmatch(rf"ZUGFeRD ({VERSION}) (?:deutsch|english)", heading, re.I)
            if match:
                self.versions.add(match[1])

    def handle_data(self, data):
        if self.inside:
            self.heading.append(data)


def ferd_latest(content):
    parser = FerdTitles()
    parser.feed(content)
    if not parser.versions:
        raise ValueError("Keine ZUGFeRD-Publikation erkannt; FeRD-Quelle prüfen.")
    return max(sorted(parser.versions), key=version_key)


def latest(source, get=http, token=None):
    if source["kind"] == "ferd-publications":
        return ferd_latest(get(FERD, accept="text/html").decode("utf-8")), FERD
    repo = source.get("upstream", "")
    if source["kind"] != "github-release" or not REPO.fullmatch(repo):
        raise ValueError("Unbekannte Katalogquelle.")
    result = json.loads(get(f"{API}/repos/{repo}/releases/latest", token=token))
    tag = result["tag_name"]
    prefix = source["tag_prefix"]
    if result.get("draft") or result.get("prerelease") or not tag.startswith(prefix):
        raise ValueError("Keine erwartete stabile Veröffentlichung.")
    value = tag[len(prefix):]
    version_key(value, source.get("version_kind", "number"))
    return value, f"https://github.com/{repo}/releases/latest"


def review_entry(source, value, url):
    identifier = source["id"]
    if not IDENT.fullmatch(identifier):
        raise ValueError("Ungültige Quellenkennung.")
    version_key(value, source.get("version_kind", "number"))
    marker = f"<!-- validation-rule-watch:{identifier}:{value} -->"
    title = f"Validierungsquelle prüfen: {source['name']} {value}"
    body = (
        f"{marker}\n\nOffizielle Quelle: {url}\n"
        f"Zuletzt im Manifest vermerkt: {source['observed']}; neu beobachtet: {value}.\n\n"
        "- [ ] Herkunft, SHA-256, Lizenz und Sicherheitslage dokumentieren.\n"
        "- [ ] Validator-Kompatibilität, fachliche Unterschiede und Regressionen prüfen.\n"
        "- [ ] Offline-Verhalten und Rückfall auf den bisherigen Stand nachweisen.\n\n"
        "Nur Prüfanstoß. Das installierte Regelwerk wurde nicht geändert. "
        "Kein Download, keine Übernahme und keine Freigabe. Siehe #44 und #34."
    )
    return marker, {"title": title, "body": body}


def check(manifest, get=http, token=None, write=False):
    found, failures = [], []
    for source in manifest["watch"]:
        try:
            value, url = latest(source, get, token)
            kind = source.get("version_kind", "number")
            newer = version_key(value, kind) > version_key(source["observed"], kind)
            print(f"{source['id']}: {value}; Manifest {source['observed']}")
            if newer:
                found.append(review_entry(source, value, url))
        except (ValueError, KeyError, TypeError, OSError) as exc:
            failures.append(f"{source.get('id', '?')}: {type(exc).__name__}")
    if failures:
        # Wait for an intact inspection before issuing any new external report.
        raise ValueError("Quellenprüfung unvollständig: " + "; ".join(failures))
    if not write:
        for _, issue in found:
            print("Trockenlauf: " + issue["title"])
        return len(found)
    if not token:
        raise ValueError("GitHub-Token für Issue-Erstellung fehlt.")
    if not found:
        return 0
    existing = []
    for page in range(1, 21):
        payload = json.loads(get(f"{API}/repos/{TARGET_REPO}/issues?state=all&per_page=100&page={page}", token=token))
        existing.extend(x for x in payload if "pull_request" not in x)
        if len(payload) < 100:
            break
    else:
        raise ValueError("Issue-Liste unvollständig; keine Erstellung ohne Duplikatprüfung.")
    created = 0
    for marker, issue in found:
        if any(marker in (x.get("body") or "") or issue["title"] == x.get("title") for x in existing):
            print("Bereits erfasst: " + issue["title"])
            continue
        result = json.loads(get(f"{API}/repos/{TARGET_REPO}/issues", method="POST", token=token, data=issue))
        print(f"Erstellt: #{int(result['number'])} {issue['title']}")
        created += 1
    return created


def verified_bytes(path, expected, limit):
    if not re.fullmatch(r"[a-f0-9]{64}", expected):
        raise ValueError("Ungültige erwartete SHA-256-Prüfsumme.")
    if path.is_symlink() or not path.is_file():
        raise ValueError("Keine reguläre lokale Datei.")
    with path.open("rb") as src:
        content = src.read(limit + 1)
    if len(content) > limit or hashlib.sha256(content).hexdigest() != expected:
        raise ValueError("Dateigröße oder SHA-256 passt nicht zum freigegebenen Stand.")
    return content


def unpack_rules(zip_bytes, output):
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as archive:
        entries = archive.infolist()
        if len(entries) > 1024 or sum(f.file_size for f in entries) > MAX_EXTRACTED:
            raise ValueError("ZIP-Größenlimits überschritten.")
        seen = set()
        for entry in entries:
            name = entry.filename.rstrip("/")
            parts = name.split("/")
            if (
                not name or "\x00" in name or PurePosixPath(name).is_absolute()
                or any(not re.fullmatch(r"[A-Za-z0-9_ .()+@=-]+", p) or p in {".", ".."} or p.endswith((" ", "."))
                       or re.fullmatch(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", p, re.I)
                       for p in parts)
                or stat.S_ISLNK(entry.external_attr >> 16)
                or name.casefold() in seen
            ):
                raise ValueError("Unsicherer oder doppelter ZIP-Pfad.")
            seen.add(name.casefold())
            destination = output.joinpath(*parts)
            if entry.is_dir():
                destination.mkdir(parents=True, exist_ok=True)
            else:
                destination.parent.mkdir(parents=True, exist_ok=True)
                with archive.open(entry) as src, destination.open("xb") as out:
                    shutil.copyfileobj(src, out)
        if not (output / "scenarios.xml").is_file():
            raise ValueError("KoSIT-Szenariodatei fehlt.")


def stage(manifest, rules_file, jar_file, output):
    baseline = manifest["baseline"]
    pins = baseline["artifacts"]
    jar = verified_bytes(jar_file, pins["jar"]["sha256"], MAX_JAR)
    rules = verified_bytes(rules_file, pins["rules"]["sha256"], MAX_RULES)
    # Only a new staging directory is ever written. Existing installations are untouched.
    output.mkdir()
    try:
        unpack_rules(rules, output / "XRechnung")
        with (output / pins["jar"]["name"]).open("xb") as stream:
            stream.write(jar)
    except Exception:
        shutil.rmtree(output)
        raise
    print(f"Geprüfter Regelstand bereitgestellt: {baseline['rules_profile']}")


def verify_viewer(manifest, path):
    expected = manifest["baseline"]["viewer"]
    verified_bytes(path, expected["sha256"], MAX_VIEWER)
    print(f"Archiviertes Viewer-Setup {expected['version']} stimmt mit SHA-256 überein.")


def load_manifest():
    result = json.loads(MANIFEST.read_text(encoding="utf-8"))
    if result["schema"] != 1:
        raise ValueError("Unbekannte Manifest-Version.")
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    command = parser.add_subparsers(dest="command", required=True)
    check_cmd = command.add_parser("check")
    check_cmd.add_argument("--create-issues", action="store_true")
    stage_cmd = command.add_parser("stage")
    stage_cmd.add_argument("--rules", type=Path, required=True)
    stage_cmd.add_argument("--jar", type=Path, required=True)
    stage_cmd.add_argument("--output", type=Path, required=True)
    verify_cmd = command.add_parser("verify-viewer")
    verify_cmd.add_argument("setup", type=Path)
    args = parser.parse_args()
    try:
        manifest = load_manifest()
        if args.command == "check":
            if args.create_issues and (os.environ.get("GITHUB_REPOSITORY") != TARGET_REPO
                                       or os.environ.get("GITHUB_ACTIONS") != "true"):
                raise ValueError("Issue-Erstellung ist nur im vorgesehenen Repository-Workflow erlaubt.")
            check(manifest, token=os.environ.get("GH_TOKEN"), write=args.create_issues)
        elif args.command == "stage":
            stage(manifest, args.rules, args.jar, args.output)
        else:
            verify_viewer(manifest, args.setup)
        return 0
    except (ValueError, KeyError, OSError, zipfile.BadZipFile) as exc:
        print(f"Fehler: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
