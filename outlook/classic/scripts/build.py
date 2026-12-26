"""Windows-only prototype build. Does not register or run the Outlook add-in."""
import hashlib
import io
import json
import os
import re
from pathlib import Path
import shutil
import subprocess
import sys
import struct
import urllib.request
import zipfile
from pack_ferd_rules import pack as pack_ferd_rules

project = Path(__file__).resolve().parents[1]
root = project.parents[1]
lock = json.loads((project / "webview2-lock.json").read_text(encoding="utf-8-sig"))
cache = root / ".test-artifacts" / "webview2"
cache.mkdir(parents=True, exist_ok=True)
package = cache / "package.nupkg"
if not package.exists():
    package.write_bytes(urllib.request.urlopen(lock["url"], timeout=30).read())
assert hashlib.sha256(package.read_bytes()).hexdigest() == lock["sha256"], "WebView2 package hash mismatch"
compiler = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
if not compiler.exists():
    compiler = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework/v4.0.30319/csc.exe"
assert compiler.exists(), ".NET Framework compiler not available"
provenance = json.loads((root / "licenses/assosoftware-provenance.json").read_text(encoding="utf-8-sig"))
assert hashlib.sha256((root / provenance["file"]).read_bytes()).hexdigest() == provenance["sha256"], "AssoSoftware XSL was modified"
assert hashlib.sha256((root / provenance["license_file"]).read_bytes()).hexdigest() == provenance["license_sha256"], "AssoSoftware license was modified"
helper_sha = re.search(r'private const string HelperSha="([0-9a-f]{64})";', (project / "src/HybridValidation.cs").read_text(encoding="utf-8")).group(1)
assert hashlib.sha256((project / "validators/HybridXmlCheck.java").read_bytes()).hexdigest() == helper_sha, "HybridXmlCheck.java SHA-256 does not match HybridValidation.HelperSha"
version = re.search(r'Version="([0-9]+\.[0-9]+\.[0-9]+)"', (project / "src/ProductInfo.cs").read_text(encoding="utf-8")).group(1)
output = root / "dist" / ("viewer-" + version)
sdk = cache / "sdk"
sdk.mkdir(exist_ok=True)
with zipfile.ZipFile(package) as archive:
    for name in ("Microsoft.Web.WebView2.Core.dll", "Microsoft.Web.WebView2.WinForms.dll"):
        (sdk / name).write_bytes(archive.read("lib/net462/" + name))
    license_text = archive.read("LICENSE.txt")
    refs = ["System.dll", "System.Core.dll", "System.Xml.dll", "System.Security.dll",
            "System.Windows.Forms.dll", "System.Drawing.dll", "Microsoft.CSharp.dll", "System.Web.Extensions.dll",
            "System.Runtime.Serialization.dll",
            str(sdk / "Microsoft.Web.WebView2.Core.dll"),
            str(sdk / "Microsoft.Web.WebView2.WinForms.dll")]
    addin_refs = ["System.dll", "System.Core.dll", "System.Windows.Forms.dll", "System.Drawing.dll",
                  "Microsoft.CSharp.dll", "System.Web.Extensions.dll", "System.Runtime.Serialization.dll"]
    def compile_file(destination, sources, target, platform, viewer=True):
        is_addin = "Addin.cs" in sources
        command = [str(compiler), "/nologo", "/codepage:65001", "/utf8output", "/optimize+", "/target:" + target,
                   "/platform:" + platform, "/out:" + str(destination)]
        if is_addin:
            command += ["/warnaserror+", "/define:OUTLOOK_ADDIN"]
            selected_refs = addin_refs
        else:
            selected_refs = refs if viewer else refs[:-2]
        command += ["/reference:" + ref for ref in selected_refs]
        icon = str(project / "artwork/belegvisier.ico")
        if is_addin:
            command.append("/resource:" + str(root / "icons/invoice-64.png") + ",EInvoiceViewer.InvoiceSearch.png")
            command.append("/resource:" + icon + ",EInvoiceViewer.Invoice.ico")
        if "Preview.cs" in sources or "Setup.cs" in sources:
            command += ["/win32icon:" + icon, "/resource:" + icon + ",EInvoiceViewer.Invoice.ico"]
        command += [str(project / "src" / source) for source in sources]
        subprocess.run(command, check=True)
    viewer_project = project / "Viewer.csproj"
    subprocess.run(["dotnet", "restore", str(viewer_project), "--locked-mode", "-p:RuntimeIdentifier="], check=True)
    bundled = set()
    for arch in ("x86", "x64"):
        folder = output / arch
        folder.mkdir(parents=True, exist_ok=True)
        for name in ("Microsoft.Web.WebView2.Core.dll", "Microsoft.Web.WebView2.WinForms.dll"):
            shutil.copyfile(sdk / name, folder / name)
        (folder / "WebView2Loader.dll").write_bytes(archive.read("runtimes/win-" + arch + "/native/WebView2Loader.dll"))
        compile_file(folder / "EInvoiceViewer.Outlook.dll", [
            "Addin.cs", "BridgeSupport.cs", "OutlookCheckStatus.cs", "ProductInfo.cs", "WindowBranding.cs", "RibbonIcons.cs",
            "WorkflowConfig.cs", "InvoicePlaceholders.cs", "ProcessingLog.cs", "SampleInvoices.cs",
            "OutlookFormRegion.cs", "OutlookMailActions.cs",
            "PlaceholderEditorControl.cs", "SettingsHubForm.cs", "SetupWizardForm.cs", "InboxWatcher.cs"
        ], "library", "anycpu", viewer=False)
        viewer_output = cache / ("viewer-" + arch)
        subprocess.run(["dotnet", "build", str(viewer_project), "--no-restore", "-p:RuntimeIdentifier=", "-c", "Release", "-o", str(viewer_output),
                        "-p:WebViewSdk=" + str(sdk), "-p:PlatformTarget=" + arch, "-p:Version=" + version,
                        "-p:IntermediateOutputPath=" + str(cache / ("viewer-obj-" + arch)) + "/"], check=True)
        with (viewer_output / "OutlookPreview.exe").open("rb") as binary:
            binary.seek(0x3c)
            binary.seek(struct.unpack("<I", binary.read(4))[0] + 4)
            assert struct.unpack("<H", binary.read(2))[0] == (0x8664 if arch == "x64" else 0x14c), "Viewer PE architecture mismatch"
        for item in viewer_output.iterdir():
            if item.suffix.lower() == ".dll" or item.name in ("OutlookPreview.exe", "OutlookPreview.exe.config"):
                shutil.copyfile(item, folder / item.name)
                bundled.add(item.name)
        compile_file(folder / "OutlookSetup.exe", ["Setup.cs", "WindowBranding.cs", "BridgeSupport.cs", "ProductInfo.cs"], "winexe", arch, viewer=False)
        setup_test = cache / ("SetupDetectionTests-" + arch + ".exe")
        subprocess.run([str(compiler), "/nologo", "/codepage:65001", "/target:exe", "/platform:" + arch,
                        "/out:" + str(setup_test), str(project / "tests/SetupDetectionTests.cs")], check=True)
        subprocess.run([str(setup_test), str(folder / "OutlookSetup.exe")], check=True, timeout=30)
        com_test = cache / ("ComStartupTests-" + arch + ".exe")
        subprocess.run([str(compiler), "/nologo", "/target:exe", "/platform:" + arch,
                        "/out:" + str(com_test), "/reference:" + str(folder / "EInvoiceViewer.Outlook.dll"),
                        str(project / "tests/ComStartupTests.cs")], check=True)
        shutil.copyfile(folder / "EInvoiceViewer.Outlook.dll", cache / "EInvoiceViewer.Outlook.dll")
        subprocess.run([str(com_test)], check=True, timeout=30)
        collection_test = cache / ("AttachmentCollectionTests-" + arch + ".exe")
        subprocess.run([str(compiler), "/nologo", "/target:exe", "/platform:" + arch,
                        "/out:" + str(collection_test), "/reference:" + str(folder / "EInvoiceViewer.Outlook.dll"),
                        str(project / "tests/AttachmentCollectionTests.cs")], check=True)
        subprocess.run([str(collection_test)], check=True, timeout=30)
        status_test = cache / ("OutlookCheckStatusTests-" + arch + ".exe")
        subprocess.run([str(compiler), "/nologo", "/codepage:65001", "/target:exe", "/platform:" + arch,
                        "/out:" + str(status_test), "/reference:System.Core.dll", "/reference:System.Web.Extensions.dll",
                        str(project / "src/OutlookCheckStatus.cs"), str(project / "src/BridgeSupport.cs"),
                        str(project / "src/ProductInfo.cs"), str(project / "tests/OutlookCheckStatusTests.cs")], check=True)
        subprocess.run([str(status_test)], check=True, timeout=30)
        subprocess.run([str(folder / "OutlookPreview.exe"), "--startup-test"], check=True, timeout=30)
        print(arch + ": native WinForms startup passed")
        subprocess.run([sys.executable, str(project / "scripts/test_pdf_raster.py"), str(folder / "OutlookPreview.exe")],
                       check=True, timeout=60)
        worker_test = cache / ("BoundedPdfWorkerTests-" + arch + ".exe")
        subprocess.run([str(compiler), "/nologo", "/codepage:65001", "/target:exe", "/platform:" + arch,
                        "/out:" + str(worker_test), str(project / "tests/BoundedPdfWorkerTests.cs")], check=True)
        subprocess.run([str(worker_test), str(folder / "OutlookPreview.exe")], check=True, timeout=30)
        java_test = cache / ("BoundedJavaWorkerTests-" + arch + ".exe")
        subprocess.run([str(compiler), "/nologo", "/codepage:65001", "/target:exe", "/platform:" + arch,
                        "/out:" + str(java_test), str(project / "tests/BoundedJavaWorkerTests.cs")], check=True)
        subprocess.run([str(java_test), str(folder / "OutlookPreview.exe")], check=True, timeout=85)
        report_test = folder / "ValidationReportDialogTests.exe"
        subprocess.run([str(compiler), "/nologo", "/codepage:65001", "/target:exe", "/platform:" + arch,
                        "/out:" + str(report_test), "/reference:System.Xml.dll", "/reference:System.Windows.Forms.dll", "/reference:System.Drawing.dll",
                        "/reference:" + str(folder / "OutlookPreview.exe"),
                        str(project / "tests/ValidationReportDialogTests.cs")], check=True)
        subprocess.run([str(report_test)], check=True, timeout=30)
        report_test.unlink()
        (folder / "shared/assets").mkdir(parents=True,exist_ok=True)
        (folder / "licenses").mkdir(exist_ok=True)
        (folder / "validators").mkdir(exist_ok=True)
        shutil.copyfile(root / "shared/assets/assofattura.xsl", folder / "shared/assets/assofattura.xsl")
        for source, destination in (
            (root / "licenses/AssoInvoice-LICENSE.pdf", "licenses/AssoInvoice-LICENSE.pdf"),
            (root / "licenses/assosoftware-provenance.json", "licenses/assosoftware-provenance.json"),
            (project / "THIRD_PARTY_NOTICES.md", "THIRD_PARTY_NOTICES.md"),
            (project / "licenses/PdfPig-Apache-2.0.txt", "licenses/PdfPig-Apache-2.0.txt"),
            (project / "licenses/PdfSharp-MIT.txt", "licenses/PdfSharp-MIT.txt"),
            (project / "licenses/Dotnet-MIT.txt", "licenses/Dotnet-MIT.txt"),
            (project / "licenses/Temurin-NOTICE.txt", "licenses/Temurin-NOTICE.txt"),
            (project / "licenses/Temurin-GPLv2-CE.txt", "licenses/Temurin-GPLv2-CE.txt"),
            (project / "licenses/veraPDF-MPL-2.0.txt", "licenses/veraPDF-MPL-2.0.txt"),
            (root / "LICENSE", "LICENSE"),
            (project / "WINDOWS-DE.md", "INSTALLATION-DE.md"),
            (project / "VALIDIERUNG-DE.md", "VALIDIERUNG-DE.md"),
            (project / "validation-versions.json", "VALIDIERUNG-VERSIONEN.json"),
            (project / "validators/HybridXmlCheck.java", "validators/HybridXmlCheck.java"),
            (project / "README.md", "LEGGIMI.md"),
            (project / "PRIVACY.md", "PRIVACY.md"),
        ):
            shutil.copyfile(source, folder / destination)
        (folder / "WEBVIEW2-LICENSE.txt").write_bytes(license_text)
        (folder / "WEBVIEW2-ORIGIN.json").write_text(json.dumps(lock, indent=2) + "\n", encoding="utf-8")
    shutil.copyfile(root / "tests/fixtures/IT00000000000_TEST01.xml", output / "FATTURA-DI-PROVA.xml")

def fetch_verified(url, dest, expected_sha):
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.is_file() and hashlib.sha256(dest.read_bytes()).hexdigest() == expected_sha:
        return dest
    part = dest.with_suffix(dest.suffix + ".part")
    with urllib.request.urlopen(url, timeout=180) as resp, part.open("wb") as out:
        shutil.copyfileobj(resp, out)
    actual = hashlib.sha256(part.read_bytes()).hexdigest()
    assert actual == expected_sha, f"SHA-256 mismatch for {dest.name}: {actual} != {expected_sha}"
    part.replace(dest)
    return dest

val_versions = json.loads((project / "validation-versions.json").read_text(encoding="utf-8-sig"))
val_artifacts = val_versions["baseline"]["artifacts"]
val_cache = root / ".test-artifacts" / "validation-cache"
val_out = output / "Validation"
if val_out.exists():
    shutil.rmtree(val_out)
val_out.mkdir(parents=True, exist_ok=True)

jdk_info = val_artifacts["temurin_jdk21"]
jdk_zip = fetch_verified(jdk_info["source"], val_cache / jdk_info["name"], jdk_info["sha256"])
jdk_tag = val_versions["baseline"]["installed"]["java_runtime"].replace("+", "_")
jdk_dir = val_cache / f"jdk-{jdk_tag}-{jdk_info['sha256'][:12]}"
jdk_marker = jdk_dir / ".source-sha256"
if not ((jdk_dir / "bin/java.exe").is_file() and jdk_marker.is_file() and jdk_marker.read_text(encoding="ascii").strip() == jdk_info["sha256"]):
    if jdk_dir.exists():
        shutil.rmtree(jdk_dir)
    jdk_extract = val_cache / f"jdk-extract-{jdk_info['sha256'][:12]}"
    if jdk_extract.exists():
        shutil.rmtree(jdk_extract)
    with zipfile.ZipFile(jdk_zip) as zf:
        zf.extractall(jdk_extract)
    inner = next(jdk_extract.iterdir())
    inner.replace(jdk_dir)
    jdk_marker.write_text(jdk_info["sha256"] + "\n", encoding="ascii")
    shutil.rmtree(jdk_extract)

jre_out = val_out / "jre-21"
subprocess.run([
    str(jdk_dir / "bin/jlink.exe"),
    "--add-modules", "java.base,java.compiler,java.desktop,java.logging,java.management,java.xml,jdk.compiler,jdk.crypto.ec",
    "--strip-debug", "--no-man-pages", "--no-header-files", "--compress=zip-6",
    "--output", str(jre_out)
], check=True)

kosit_info = val_artifacts["jar"]
kosit_jar = fetch_verified(kosit_info["source"], val_cache / kosit_info["name"], kosit_info["sha256"])
shutil.copyfile(kosit_jar, val_out / kosit_info["name"])

rules_info = val_artifacts["rules"]
rules_zip = fetch_verified(rules_info["source"], val_cache / rules_info["name"], rules_info["sha256"])
xr_out = val_out / "XRechnung"
with zipfile.ZipFile(rules_zip) as zf:
    zf.extractall(xr_out)

vera_info = val_artifacts["verapdf"]
vera_cached_jar = val_cache / vera_info["cli_jar"]
if not (vera_cached_jar.is_file() and hashlib.sha256(vera_cached_jar.read_bytes()).hexdigest() == vera_info["cli_jar_sha256"]):
    vera_zip = fetch_verified(vera_info["source"], val_cache / vera_info["name"], vera_info["sha256"])
    vera_extract = val_cache / "verapdf-extract"
    if vera_extract.exists():
        shutil.rmtree(vera_extract)
    with zipfile.ZipFile(vera_zip) as zf:
        zf.extractall(vera_extract)
    installer_jar = next(vera_extract.rglob("verapdf-izpack-installer-*.jar"))
    vera_installed = vera_extract / "installed"
    auto_xml = vera_extract / "auto-install.xml"
    auto_xml.write_text(
        '<AutomatedInstallation langpack="eng">\n'
        '  <com.izforge.izpack.panels.htmlhello.HTMLHelloPanel id="welcome"/>\n'
        f'  <com.izforge.izpack.panels.target.TargetPanel id="install_dir"><installpath>{vera_installed}</installpath></com.izforge.izpack.panels.target.TargetPanel>\n'
        '  <com.izforge.izpack.panels.packs.PacksPanel id="sdk_pack_select">\n'
        '    <pack index="0" name="veraPDF GUI" selected="false"/>\n'
        '    <pack index="1" name="veraPDF CLI" selected="true"/>\n'
        '    <pack index="2" name="veraPDF Documentation" selected="false"/>\n'
        '    <pack index="3" name="veraPDF Sample Plugins" selected="false"/>\n'
        '  </com.izforge.izpack.panels.packs.PacksPanel>\n'
        '  <com.izforge.izpack.panels.install.InstallPanel id="install"/>\n'
        '  <com.izforge.izpack.panels.finish.FinishPanel id="finish"/>\n'
        '</AutomatedInstallation>\n',
        encoding="utf-8"
    )
    subprocess.run([str(jdk_dir / "bin/java.exe"), "-jar", str(installer_jar), str(auto_xml)], check=True)
    cli_jar = next(vera_extract.rglob(vera_info["cli_jar"]))
    assert hashlib.sha256(cli_jar.read_bytes()).hexdigest() == vera_info["cli_jar_sha256"], "veraPDF CLI JAR SHA-256 mismatch"
    shutil.copyfile(cli_jar, vera_cached_jar)
    shutil.rmtree(vera_extract)
shutil.copyfile(vera_cached_jar, val_out / vera_info["cli_jar"])

zugferd_out = val_out / "Factur-X"
zugferd_out.mkdir(parents=True, exist_ok=True)
zugferd_src = root / "tools/ZUGFeRD_2.5.2_DE.zip"
if not zugferd_src.is_file():
    raise SystemExit("Obtain ZUGFeRD 2.5.2 DE from FeRD and place it at tools/ZUGFeRD_2.5.2_DE.zip (local build input only).")
pack_ferd_rules(zugferd_src, zugferd_out / "ZUGFeRD-2.5.2-rules.zip")
assert hashlib.sha256((zugferd_out / "ZUGFeRD-2.5.2-rules.zip").read_bytes()).hexdigest() == "6c5497c93c4f5f9c137644ca132544b849a1aff3fe23020408ef7365c88cfb46", "Unexpected technical FeRD ZIP"
test_exe = output / "x64" / "InvoiceEngineTests.exe"
test_cfg = output / "x64" / "InvoiceEngineTests.exe.config"
command = [str(compiler), "/nologo", "/codepage:65001", "/utf8output", "/target:exe", "/out:" + str(test_exe),
           "/reference:System.dll", "/reference:System.Core.dll", "/reference:System.Xml.dll",
           "/reference:System.Security.dll", "/reference:System.Web.Extensions.dll", "/reference:" + str(output / "x64" / "OutlookPreview.exe"),
           str(project / "tests/InvoiceEngineTests.cs")]
subprocess.run(command, check=True)
shutil.copyfile(output / "x64" / "OutlookPreview.exe.config", test_cfg)
try:
    subprocess.run([str(test_exe), str(root)], check=True, timeout=30)
finally:
    if test_cfg.exists():
        test_cfg.unlink()
    if test_exe.exists():
        test_exe.unlink()
archive_path = root / "dist" / ("viewer-" + version + "-windows.zip")
# Include only the files produced for this prototype, never arbitrary folder contents.
payload_names = [
    "EInvoiceViewer.Outlook.dll", "OutlookPreview.exe", "OutlookSetup.exe",
    "Microsoft.Web.WebView2.Core.dll", "Microsoft.Web.WebView2.WinForms.dll",
    "WebView2Loader.dll", "shared/assets/assofattura.xsl",
    "licenses/AssoInvoice-LICENSE.pdf", "licenses/assosoftware-provenance.json",
    "THIRD_PARTY_NOTICES.md", "LICENSE", "INSTALLATION-DE.md", "VALIDIERUNG-DE.md", "VALIDIERUNG-VERSIONEN.json", "LEGGIMI.md", "PRIVACY.md",
    "validators/HybridXmlCheck.java", "WEBVIEW2-LICENSE.txt", "WEBVIEW2-ORIGIN.json", "licenses/PdfPig-Apache-2.0.txt", "licenses/PdfSharp-MIT.txt", "licenses/Dotnet-MIT.txt",
    "licenses/Temurin-NOTICE.txt", "licenses/Temurin-GPLv2-CE.txt", "licenses/veraPDF-MPL-2.0.txt",
]
with zipfile.ZipFile(archive_path, "w", zipfile.ZIP_DEFLATED) as archive:
    archive.write(output / "FATTURA-DI-PROVA.xml", "FATTURA-DI-PROVA.xml")
    for item in sorted(val_out.rglob("*")):
        if item.is_file():
            archive.write(item, "Validation/" + item.relative_to(val_out).as_posix())
    for arch in ("x86", "x64"):
        for name in sorted(set(payload_names) | bundled):
            archive.write(output / arch / name, arch + "/" + name)
with zipfile.ZipFile(archive_path) as archive:
    assert archive.testzip() is None, "Damaged ZIP"
    for arch in ("x86", "x64"):
        missing = {arch + "/" + name for name in bundled} - set(archive.namelist())
        assert not missing, "Missing runtime files: " + ", ".join(sorted(missing))
        assert arch + "/UglyToad.PdfPig.dll" in archive.namelist(), "Missing PDF parser"
        assert arch + "/PdfSharp.dll" in archive.namelist(), "Missing PDFsharp library"
archive_path.with_suffix(".zip.sha256").write_text(
    hashlib.sha256(archive_path.read_bytes()).hexdigest() + "  " + archive_path.name + "\n", encoding="ascii"
)
print("Prototype built:", archive_path)
print("Outlook integration has NOT been registered or tested in a real Outlook session.")
