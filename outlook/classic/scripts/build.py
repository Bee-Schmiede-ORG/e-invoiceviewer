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
            str(sdk / "Microsoft.Web.WebView2.Core.dll"),
            str(sdk / "Microsoft.Web.WebView2.WinForms.dll")]
    def compile_file(destination, sources, target, platform, viewer=True):
        command = [str(compiler), "/nologo", "/codepage:65001", "/utf8output", "/optimize+", "/target:" + target,
                   "/platform:" + platform, "/out:" + str(destination)]
        command += ["/reference:" + ref for ref in (refs if viewer else refs[:-2])]
        if "Addin.cs" in sources:
            command.append("/resource:" + str(root / "icons/invoice-64.png") + ",EInvoiceViewer.InvoiceSearch.png")
        if "Preview.cs" in sources or "Setup.cs" in sources:
            icon = str(project / "artwork/invoice.ico")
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
        compile_file(folder / "EInvoiceViewer.Outlook.dll", ["Addin.cs", "BridgeSupport.cs", "OutlookCheckStatus.cs", "ProductInfo.cs"], "library", "anycpu", viewer=False)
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
            (project / "licenses/Dotnet-MIT.txt", "licenses/Dotnet-MIT.txt"),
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
test_exe = output / "x64" / "InvoiceEngineTests.exe"
command = [str(compiler), "/nologo", "/codepage:65001", "/utf8output", "/target:exe", "/out:" + str(test_exe),
           "/reference:System.dll", "/reference:System.Core.dll", "/reference:System.Xml.dll",
           "/reference:System.Security.dll", "/reference:System.Web.Extensions.dll", "/reference:" + str(output / "x64" / "OutlookPreview.exe"),
           str(project / "tests/InvoiceEngineTests.cs")]
subprocess.run(command, check=True)
subprocess.run([str(test_exe), str(root)], check=True, timeout=30)
test_exe.unlink()
archive_path = root / "dist" / ("viewer-" + version + "-windows.zip")
# Include only the files produced for this prototype, never arbitrary folder contents.
payload_names = [
    "EInvoiceViewer.Outlook.dll", "OutlookPreview.exe", "OutlookSetup.exe",
    "Microsoft.Web.WebView2.Core.dll", "Microsoft.Web.WebView2.WinForms.dll",
    "WebView2Loader.dll", "shared/assets/assofattura.xsl",
    "licenses/AssoInvoice-LICENSE.pdf", "licenses/assosoftware-provenance.json",
    "THIRD_PARTY_NOTICES.md", "LICENSE", "INSTALLATION-DE.md", "VALIDIERUNG-DE.md", "VALIDIERUNG-VERSIONEN.json", "LEGGIMI.md", "PRIVACY.md",
    "validators/HybridXmlCheck.java", "WEBVIEW2-LICENSE.txt", "WEBVIEW2-ORIGIN.json", "licenses/PdfPig-Apache-2.0.txt", "licenses/Dotnet-MIT.txt",
]
with zipfile.ZipFile(archive_path, "w", zipfile.ZIP_DEFLATED) as archive:
    archive.write(output / "FATTURA-DI-PROVA.xml", "FATTURA-DI-PROVA.xml")
    for arch in ("x86", "x64"):
        for name in sorted(set(payload_names) | bundled):
            archive.write(output / arch / name, arch + "/" + name)
with zipfile.ZipFile(archive_path) as archive:
    assert archive.testzip() is None, "Damaged ZIP"
    for arch in ("x86", "x64"):
        missing = {arch + "/" + name for name in bundled} - set(archive.namelist())
        assert not missing, "Missing runtime files: " + ", ".join(sorted(missing))
        assert arch + "/UglyToad.PdfPig.dll" in archive.namelist(), "Missing PDF parser"
archive_path.with_suffix(".zip.sha256").write_text(
    hashlib.sha256(archive_path.read_bytes()).hexdigest() + "  " + archive_path.name + "\n", encoding="ascii"
)
print("Prototype built:", archive_path)
print("Outlook integration has NOT been registered or tested in a real Outlook session.")
