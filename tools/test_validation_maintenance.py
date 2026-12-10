import hashlib
import io
import json
from pathlib import Path
import tempfile
import unittest
import zipfile

import validation_maintenance as vm


class ManifestTests(unittest.TestCase):
    def test_existing_runtime_pins_agree_with_manifest(self):
        manifest = vm.load_manifest()
        baseline = manifest["baseline"]
        installed = baseline["installed"]
        source = (vm.ROOT / "outlook/classic/src/KositRuleFiles.cs").read_text(encoding="utf-8")
        for value in (baseline["artifacts"]["rules"]["sha256"], baseline["artifacts"]["jar"]["sha256"],
                      baseline["artifacts"]["jar"]["name"]):
            self.assertIn(value, source)
        report = (vm.ROOT / "outlook/classic/src/InvoiceValidation.cs").read_text(encoding="utf-8")
        for key in ("kosit", "xrechnung", "configuration"):
            self.assertIn(installed[key], report)
        # Rule pack contains the embedded EN build, but does not execute the separately monitored one.
        self.assertLessEqual(vm.version_key(installed["embedded_cen"]), vm.version_key(next(w["observed"] for w in manifest["watch"] if w["id"] == "cen-en16931")))
        self.assertRegex(baseline["viewer"]["sha256"], r"^[0-9a-f]{64}$")
        self.assertEqual(len(set(w["id"] for w in manifest["watch"])), len(manifest["watch"]))

    def test_version_parsing_and_order(self):
        self.assertGreater(vm.version_key("1.10.0"), vm.version_key("1.9.9"))
        self.assertEqual(vm.version_key("2.6.0"), vm.version_key("2.6"))
        self.assertGreater(vm.version_key("2026-12-01", "date"), vm.version_key("2026-08-31", "date"))
        for bad in ("v2.2", "2.6-rc.1", "2.06", "2.0\n"):
            with self.assertRaises(ValueError):
                vm.version_key(bad)

    def test_ferd_only_matches_structured_publication_headings(self):
        html = ("<p>ZUGFeRD 9.9 english</p><h4>Factur-X 8.8 english</h4>"
                "<h4>ZUGFeRD 2.5.2 deutsch</h4><h4>ZUGFeRD <span>2.6</span> english</h4>")
        self.assertEqual(vm.ferd_latest(html), "2.6")
        with self.assertRaises(ValueError):
            vm.ferd_latest("<p>layout changed</p>")


class MonitorTests(unittest.TestCase):
    SOURCE = {"id": "test", "name": "Synthetic upstream", "kind": "github-release", "upstream": "example/example",
              "observed": "1.2.3", "tag_prefix": "v"}

    def mock(self, tag="v1.2.4", issues=None):
        calls = []

        def get(url, method="GET", token=None, data=None, accept=None):
            calls.append((url, method, token, data))
            if url.endswith("/releases/latest"):
                body = {"tag_name": tag, "prerelease": False, "draft": False}
            elif "?state=all" in url:
                body = issues or []
            elif method == "POST":
                body = {"number": 123}
            else:
                self.fail(f"unexpected request: {url}")
            return json.dumps(body).encode()

        return calls, get

    def test_new_release_creates_one_review_issue_not_an_upgrade(self):
        calls, get = self.mock()
        self.assertEqual(vm.check({"watch": [self.SOURCE]}, get, "fake", True), 1)
        request = calls[-1]
        self.assertEqual(request[1], "POST")
        self.assertIn("validation-rule-watch:test:1.2.4", request[-1]["body"])
        self.assertIn("Kein Download", request[-1]["body"])

    def test_existing_closed_issue_prevents_recreation(self):
        calls, get = self.mock(issues=[{"body": "<!-- validation-rule-watch:test:1.2.4 -->", "state": "closed"}])
        self.assertEqual(vm.check({"watch": [self.SOURCE]}, get, "fake", True), 0)
        self.assertEqual([x[1] for x in calls], ["GET", "GET"])

    def test_no_write_when_unchanged_dry_or_failed(self):
        for tag, write, expected in (("v1.2.3", True, 0), ("v1.2.4", False, 1)):
            calls, get = self.mock(tag)
            self.assertEqual(vm.check({"watch": [self.SOURCE]}, get, "fake", write), expected)
            self.assertEqual([x[1] for x in calls], ["GET"])
        calls, get = self.mock("v1.2.4-rc1")
        with self.assertRaises(ValueError):
            vm.check({"watch": [self.SOURCE]}, get, "fake", True)
        self.assertEqual([x[1] for x in calls], ["GET"])


def digest(content):
    return hashlib.sha256(content).hexdigest()


class StagingTests(unittest.TestCase):
    def fixture(self, path, text):
        archive = io.BytesIO()
        with zipfile.ZipFile(archive, "w") as file:
            file.writestr("scenarios.xml", text)
            file.writestr("resources/extra.xsd", b"official-ish synthetic fixture")
        path.write_bytes(archive.getvalue())
        return digest(archive.getvalue())

    def test_rollback_restages_identical_previously_pinned_rule_bytes(self):
        with tempfile.TemporaryDirectory() as directory:
            p = Path(directory)
            jar = p / "test.jar"
            jar.write_bytes(b"synthetic.jar")
            old = p / "previous.zip"
            new = p / "candidate.zip"
            old_hash = self.fixture(old, "previous rules")
            new_hash = self.fixture(new, "candidate rules")

            def manifest(expected):
                return {"baseline": {"rules_profile":"synthetic", "artifacts": {
                    "rules":{"sha256":expected},
                    "jar":{"name":"validator.jar", "sha256":digest(jar.read_bytes())}}}}

            vm.stage(manifest(old_hash), old, jar, p / "before")
            vm.stage(manifest(new_hash), new, jar, p / "candidate")
            vm.stage(manifest(old_hash), old, jar, p / "after")
            self.assertNotEqual((p / "candidate/XRechnung/scenarios.xml").read_bytes(),
                                (p / "after/XRechnung/scenarios.xml").read_bytes())
            before = {str(f.relative_to(p / "before")): f.read_bytes()
                      for f in (p / "before").rglob("*") if f.is_file()}
            after = {str(f.relative_to(p / "after")): f.read_bytes()
                     for f in (p / "after").rglob("*") if f.is_file()}
            self.assertEqual(before, after)
            with self.assertRaises(ValueError):
                vm.stage(manifest(old_hash), new, jar, p / "rejected")
            self.assertFalse((p / "rejected").exists())
            with self.assertRaises(FileExistsError):
                vm.stage(manifest(old_hash), old, jar, p / "candidate")
            self.assertEqual((p / "candidate/XRechnung/scenarios.xml").read_text(), "candidate rules")


if __name__ == "__main__":
    unittest.main()
