#!/usr/bin/env python3
"""Developer acceptance probe for the PDF/A-3 component, not a hybrid invoice validator.

Only the two checked-in-by-reference synthetic upstream corpus fixtures are accepted.
No network operations, downloads, email actions or report persistence.
"""
import argparse
import hashlib
import os
from pathlib import Path
import signal
import subprocess
import tempfile
import xml.etree.ElementTree as ET

JAR_SHA256 = "61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac"
FIXTURES = (
    ("pass", "5b8fdee7090f0a0fb7266d10dd0f6f1f8a37d286e3c06b1aa82e01d6d4f0a8a4", True),
    ("fail", "0dc9b74e825a504226bf95a768eb171cf11b9c880a43cfc275f49c2a934312e4", False),
)
REPORT_SIZE_LIMIT = 1024 * 1024
JAR_SIZE_LIMIT = 40 * 1024 * 1024
FIXTURE_SIZE_LIMIT = 1024 * 1024


def verified_bytes(path, expected, limit):
    if path.is_symlink() or not path.is_file():
        raise ValueError(f"{path.name}: expected a regular local file")
    with path.open("rb") as stream:
        data = stream.read(limit + 1)
    if len(data) > limit or hashlib.sha256(data).hexdigest() != expected:
        raise ValueError(f"{path.name}: not the reviewed artifact")
    return data


def interpret(report_bytes, exit_code, expected_filename, flavour="3b"):
    if (len(report_bytes) > REPORT_SIZE_LIMIT or b"\0" in report_bytes
            or b"<!DOCTYPE" in report_bytes.upper() or b"<!ENTITY" in report_bytes.upper()):
        raise ValueError("unapproved report format")
    root = ET.fromstring(report_bytes.decode("utf-8"))
    if root.tag != "report":
        raise ValueError("unexpected report root")
    release = root.findall("./buildInformation/releaseDetails")
    versions = {e.attrib.get("id"): e.attrib.get("version") for e in release}
    if len(release) != 3 or versions != {"core": "1.30.4", "apps": "1.30.4", "validation-model": "1.30.4"}:
        raise ValueError("unexpected veraPDF components or versions")
    jobs = root.findall("./jobs/job")
    batch = root.findall("./batchSummary")
    if len(jobs) != 1 or len(batch) != 1:
        raise ValueError("expected exactly one PDF/A result")
    job = jobs[0]
    if Path(job.findtext("./item/name", "")).name != expected_filename:
        raise ValueError("report did not identify the fixture")
    findings = job.findall("./validationReport")
    summary = batch[0].findall("./validationReports")
    if len(findings) != 1 or len(summary) != 1:
        raise ValueError("missing or duplicate validation status")
    result = findings[0]
    attrs = result.attrib
    metrics = batch[0].attrib
    if (attrs.get("jobEndStatus") != "normal" or attrs.get("profileName") != f"PDF/A-{flavour} validation profile"
            or metrics.get("totalJobs") != "1" or any(metrics.get(k) != "0"
            for k in ("failedToParse", "encrypted", "outOfMemory", "veraExceptions"))
            or summary[0].attrib.get("failedJobs") != "0"):
        raise ValueError("incomplete or unexpected PDF/A verdict")
    state = attrs.get("isCompliant")
    expected = {"true": (0, "1", "0"), "false": (1, "0", "1")}.get(state)
    actual = (exit_code, summary[0].attrib.get("compliant"), summary[0].attrib.get("nonCompliant"))
    if expected is None or actual != expected:
        raise ValueError("conflicting process and report status")
    rules = [(
        rule.attrib.get("specification"), rule.attrib.get("clause"), rule.attrib.get("testNumber")
    ) for rule in result.findall("./details/rule") if rule.attrib.get("status") == "failed"]
    return state == "true", rules


def run_case(java, work, name, flavour="3b"):
    if flavour not in ("3b", "3u"):
        raise ValueError("unsupported reference flavour")
    # This is intentionally a Linux test only. Process-group cleanup / output size
    # enforcement here are not the application's Windows production isolation.
    import resource

    def cap_output():
        resource.setrlimit(resource.RLIMIT_FSIZE, (REPORT_SIZE_LIMIT, REPORT_SIZE_LIMIT))
        resource.setrlimit(resource.RLIMIT_CORE, (0, 0))

    env = {"LANG": "C.UTF-8", "HOME": str(work), "TMPDIR": str(work)}
    command = [str(java), "-Xmx384m", "-Djava.io.tmpdir=" + str(work), "-Djava.awt.headless=true",
               "-Djavax.xml.accessExternalDTD=", "-Djavax.xml.accessExternalSchema=",
               "-Djavax.xml.accessExternalStylesheet=", "-jar", "vera-cli.jar",
               "--format", "xml", "--flavour", flavour, name + ".pdf"]
    with tempfile.TemporaryFile(dir=work) as stdout, tempfile.TemporaryFile(dir=work) as stderr:
        proc = subprocess.Popen(command, cwd=work, env=env, stdin=subprocess.DEVNULL,
                                stdout=stdout, stderr=stderr, start_new_session=True,
                                preexec_fn=cap_output)
        try:
            code = proc.wait(timeout=35)
        except subprocess.TimeoutExpired as e:
            os.killpg(proc.pid, signal.SIGKILL)
            proc.wait()
            raise ValueError("veraPDF exceeded the synthetic test deadline") from e
        stdout.seek(0)
        return interpret(stdout.read(REPORT_SIZE_LIMIT + 1), code, name + ".pdf", flavour)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--java", required=True, type=Path)
    parser.add_argument("--jar", required=True, type=Path)
    parser.add_argument("--pass-fixture", required=True, type=Path)
    parser.add_argument("--fail-fixture", required=True, type=Path)
    args = parser.parse_args()
    if os.name != "posix":
        parser.error("this research probe is only for a controlled POSIX test system")
    try:
        java = args.java.resolve(strict=True)
        if not java.is_file() or not os.access(java, os.X_OK):
            raise ValueError("a local trusted Java executable is required")
        with tempfile.TemporaryDirectory(prefix="viewer-pdfa-reference-") as directory:
            work = Path(directory)
            (work / "vera-cli.jar").write_bytes(verified_bytes(args.jar, JAR_SHA256, JAR_SIZE_LIMIT))
            for name, digest, valid in FIXTURES:
                fixture = args.pass_fixture if valid else args.fail_fixture
                (work / (name + ".pdf")).write_bytes(verified_bytes(fixture, digest, FIXTURE_SIZE_LIMIT))
                actual, rules = run_case(java, work, name)
                if actual != valid or (not valid and ("ISO 19005-3:2012", "6.8", "4") not in rules):
                    raise ValueError(f"{name}: PDF/A verdict or expected upstream rule differed")
                print(f"{name}: verified PDF/A-3b verdict {actual}; rejected rules: {rules}")
    except (OSError, ValueError, ET.ParseError) as e:
        parser.exit(1, f"Probe failed (no formal result): {e}\n")


if __name__ == "__main__":
    main()
