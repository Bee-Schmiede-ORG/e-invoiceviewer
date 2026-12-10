"""Exercise native Windows PDF thumbnail rendering with a built-in synthetic PDF."""
from pathlib import Path
import subprocess
import sys
import tempfile


def vector_pdf():
    # Two pages with different orientations, no text, no embedded files or links.
    stream = b"1 0 0 rg\n0 0 200 200 re f\n"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 300] /Resources << >> /Contents 5 0 R >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Resources << >> /Contents 5 0 R >>",
        b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"endstream",
    ]
    content = bytearray(b"%PDF-1.4\n")
    offsets = []
    for index, obj in enumerate(objects, 1):
        offsets.append(len(content))
        content.extend(b"%d 0 obj\n" % index + obj + b"\nendobj\n")
    xref = len(content)
    content.extend(b"xref\n0 6\n0000000000 65535 f \n")
    for offset in offsets:
        content.extend(b"%010d 00000 n \n" % offset)
    content.extend(b"trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % xref)
    return bytes(content)


def smoke(executable):
    with tempfile.TemporaryDirectory(prefix="viewer-pdf-smoke-") as folder:
        fixture = Path(folder) / "two-vector-pages.pdf"
        fixture.write_bytes(vector_pdf())
        subprocess.run(
            [str(Path(executable).resolve()), "--pdf-preview-test", str(fixture)],
            check=True,
            timeout=55,
        )
    print("Windows PDF image preview: 2 raster pages and out-of-range rejection passed")


if __name__ == "__main__":
    smoke(sys.argv[1])
