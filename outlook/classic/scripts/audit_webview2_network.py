"""Diagnostic only; does not alter the Windows payload or disable protections."""
import base64
import collections
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import time
from urllib.parse import urlsplit

root = Path(__file__).resolve().parents[3]
case = sys.argv[1]
if case not in {"empty", "synthetic", "synthetic-repeat"}:
    raise SystemExit("unknown case")
marker = "BEESCAN_SYNTHETIC_9F440CE27D"
work = root / ".test-artifacts"
work.mkdir(exist_ok=True)
log = Path(os.environ["RUNNER_TEMP"]) / (case + "-webview2-netlog.json")
profile = work / (case + "-isolated-profile")
harness = root / "outlook/classic/tests/PreviewRenderTests.cs"
fixture = root / "tests/fixtures/IT00000000000_TEST01.xml"
original = harness.read_bytes()
original_fixture = fixture.read_bytes()
expected_anchor = "new[]{invoice}"
source = original.decode("utf-8-sig")
if expected_anchor not in source:
    raise RuntimeError("Harness input anchor missing")
if case == "empty":
    source = source.replace(expected_anchor, "new Invoice[0]")
    source = source.replace("if(ready && print.Enabled)", "if(ready)")
    source = source.replace('metrics.Contains("\\"supplier\\":true")', '!metrics.Contains("\\"supplier\\":true")')
else:
    if b"FORNITORE FITTIZIO" not in original_fixture:
        raise RuntimeError("No marker anchor in fixture")
    fixture.write_bytes(original_fixture.replace(b"FORNITORE FITTIZIO", ("FORNITORE FITTIZIO " + marker).encode("ascii")))
source = source.replace("Console.WriteLine(metrics);",
    "Console.WriteLine(metrics); await Task.Delay(15000);")
if case != "empty":
    source = source.replace("textLength: document.body.innerText.length", "marker: document.body.innerText.indexOf('" + marker + "') >= 0")
    source = source.replace('&& metrics.Contains("\\"encoding', '&& metrics.Contains("\\"marker\\":true") && metrics.Contains("\\"encoding')
if any(c.isspace() for c in str(log)):
    raise RuntimeError("Unexpected whitespace in diagnostic log path")
source = source.replace("observed.CoreWebView2InitializationCompleted+=",
    'observed.CreationProperties.AdditionalBrowserArguments="--log-net-log=' +
    str(log).replace(chr(92), "/") + ' --net-log-capture-mode=Everything";\n            ' +
    'observed.CoreWebView2InitializationCompleted+=')
source = source.replace("if(e.IsSuccess) {",
    'if(e.IsSuccess) { Console.WriteLine("WebView2 runtime: " + observed.CoreWebView2.Environment.BrowserVersionString);')
harness.write_text(source, encoding="utf-8")
try:
    env = dict(os.environ, WEBVIEW2_USER_DATA_FOLDER=str(profile),
               WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS='--log-net-log=' + str(log).replace(chr(92), "/") + ' --net-log-capture-mode=Everything')
    binary = root / "dist/viewer-1.2.0/x64/OutlookPreview.exe"
    print("case", case, "exact payload SHA-256", hashlib.sha256(binary.read_bytes()).hexdigest(), flush=True)
    subprocess.run([sys.executable, str(root / "outlook/classic/scripts/test_preview.py"), "x64"],
                   env=env, check=True, timeout=100)
finally:
    harness.write_bytes(original)
    fixture.write_bytes(original_fixture)

for i in range(12):
    try:
        log_data = json.loads(log.read_bytes())
        break
    except (OSError, ValueError):
        time.sleep(1)
else:
    print("NetLog path exists:", log.exists(), "bytes:", log.stat().st_size if log.exists() else 0)
    print("Related diagnostic paths:", [(x.name, x.is_dir()) for x in log.parent.glob(log.name + "*")])
    raise RuntimeError("NetLog was not finalized")
log.unlink()
names = {v: k for k, v in log_data["constants"]["logEventTypes"].items()}
counts = collections.Counter()
external = collections.Counter()
marker_hits = []
for event in log_data["events"]:
    name = names.get(event["type"], str(event["type"]))
    counts[name] += 1
    p = event.get("params", {})
    for k in ("url", "host", "hostname", "address", "remote_address", "endpoint", "destination"):
        value = p.get(k)
        if not isinstance(value, str) or len(value) > 1024:
            continue
        if value.startswith(("https://", "http://", "wss://", "ws://")):
            url = urlsplit(value)
            if marker in value:
                marker_hits.append(name)
            external[(name, str(event["source"]["id"]), url.scheme + "://" + (url.hostname or "") + url.path, str(p.get("method", "")))] += 1
        elif k != "url" and re.fullmatch(r"[a-zA-Z0-9_.:\\[\\]-]{1,253}", value):
            external[(name, str(event["source"]["id"]), value, "")] += 1
    if ("SEND" in name or "SENT" in name) and not str(p.get("url", "")).startswith("data:"):
        payload = p.get("bytes")
        if isinstance(payload, str):
            try:
                if marker.encode("ascii") in base64.b64decode(payload, validate=True):
                    marker_hits.append(name)
            except ValueError:
                pass
        if marker in json.dumps(p):
            marker_hits.append(name)
print("events", len(log_data["events"]), "URL_REQUEST_START_JOB", counts["URL_REQUEST_START_JOB"],
      "SSL_SOCKET_BYTES_SENT", counts["SSL_SOCKET_BYTES_SENT"])
for (name, source_id, target, method), count in sorted(external.items()):
    print("NETLOG", name, "source=" + source_id, method, target, count)
print("outbound synthetic marker hits:", marker_hits)
if not log_data["events"]:
    raise RuntimeError("Empty network log; no inference possible")
if marker_hits:
    raise RuntimeError("Synthetic marker observed in outgoing network fields")
