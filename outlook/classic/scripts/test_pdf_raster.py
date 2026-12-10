"""Exercise native Windows PDF thumbnail rendering with a built-in synthetic PDF."""
from pathlib import Path
import subprocess
import sys
import tempfile


def vector_pdf(invoice_xml=None):
    # Two synthetic pages (no OCR or links), optionally with a local CII fixture.
    stream = b"1 0 0 rg\n0 0 200 200 re f\n"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 300] /Resources << >> /Contents 5 0 R >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Resources << >> /Contents 5 0 R >>",
        b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"endstream",
    ]
    if invoice_xml is not None:
        objects[0] = (b"<< /Type /Catalog /Pages 2 0 R /AF [6 0 R] "
                      b"/Names << /EmbeddedFiles << /Names [(factur-x.xml) 6 0 R] >> >> >>")
        objects.extend([
            b"<< /Type /Filespec /F (factur-x.xml) /AFRelationship /Alternative /EF << /F 7 0 R >> >>",
            b"<< /Type /EmbeddedFile /Length %d >>\nstream\n" % len(invoice_xml) + invoice_xml + b"\nendstream",
        ])
    content = bytearray(b"%PDF-1.7\n")
    offsets = []
    for index, obj in enumerate(objects, 1):
        offsets.append(len(content))
        content.extend(b"%d 0 obj\n" % index + obj + b"\nendobj\n")
    xref = len(content)
    content.extend(b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1))
    for offset in offsets:
        content.extend(b"%010d 00000 n \n" % offset)
    content.extend(b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objects) + 1, xref))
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
        # Exercise the shipping entry point with a benign synthetic hybrid PDF,
        # not just the individual raster process. This tests display, not conformity.
        hybrid = Path(folder) / "hybrid.pdf"
        out = Path(folder) / "invoice.html"
        hybrid.write_bytes(vector_pdf(
            b"<rsm:CrossIndustryInvoice xmlns:rsm='urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100' "
            b"xmlns:ram='urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100'>"
            b"<rsm:ExchangedDocument><ram:ID>TEST-HYBRID-CI</ram:ID><ram:TypeCode>380</ram:TypeCode>"
            b"</rsm:ExchangedDocument><rsm:SupplyChainTradeTransaction>"
            b"<ram:ApplicableHeaderTradeSettlement><ram:InvoiceCurrencyCode>EUR</ram:InvoiceCurrencyCode>"
            b"<ram:SpecifiedTradeSettlementHeaderMonetarySummation><ram:DuePayableAmount>11.90</ram:DuePayableAmount>"
            b"</ram:SpecifiedTradeSettlementHeaderMonetarySummation>"
            b"</ram:ApplicableHeaderTradeSettlement></rsm:SupplyChainTradeTransaction></rsm:CrossIndustryInvoice>"
        ))
        subprocess.run([str(Path(executable).resolve()), str(hybrid), "--render", str(out)], check=True, timeout=40)
        if "TEST-HYBRID-CI" not in out.read_text(encoding="utf-8-sig"):
            raise AssertionError("The shipping viewer did not display the embedded CII invoice")
    print("Windows synthetic hybrid extraction and CII display passed")
    print("Windows PDF image preview: 2 raster pages and out-of-range rejection passed")


if __name__ == "__main__":
    smoke(sys.argv[1])
