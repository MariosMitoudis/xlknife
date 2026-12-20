from __future__ import annotations

from collections.abc import Callable, Sequence
from pathlib import Path

import pytest
from openpyxl import Workbook

WriteXlsx = Callable[..., Path]


@pytest.fixture
def write_xlsx(tmp_path: Path) -> WriteXlsx:
    """Create an .xlsx from rows; the first row is the header."""

    def _write(
        name: str,
        rows: Sequence[Sequence[object]],
        sheet: str = "Sheet1",
        extra_sheets: dict[str, Sequence[Sequence[object]]] | None = None,
    ) -> Path:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
        for row in rows:
            ws.append(list(row))
        for title, sheet_rows in (extra_sheets or {}).items():
            extra = wb.create_sheet(title)
            for row in sheet_rows:
                extra.append(list(row))
        path = tmp_path / name
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)
        return path

    return _write


@pytest.fixture
def write_csv(tmp_path: Path) -> Callable[[str, str], Path]:
    def _write(name: str, text: str, encoding: str = "utf-8") -> Path:
        path = tmp_path / name
        path.write_bytes(text.encode(encoding))  # exact bytes, no \r\n translation
        return path

    return _write


@pytest.fixture
def write_pdf(tmp_path: Path) -> Callable[..., Path]:
    """Create a PDF with lines of text and/or a table; ``scanned`` drops the text layer."""
    pytest.importorskip("reportlab")

    def _write(
        name: str,
        lines: Sequence[str] = (),
        table: Sequence[Sequence[str]] | None = None,
        ruled: bool = True,
        more_tables: Sequence[Sequence[Sequence[str]]] = (),
        scanned: bool = False,
        password: str | None = None,
    ) -> Path:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

        path = tmp_path / name
        path.parent.mkdir(parents=True, exist_ok=True)
        doc = SimpleDocTemplate(str(path), pagesize=A4, encrypt=password)
        story: list[object] = [Paragraph(line, getSampleStyleSheet()["Normal"]) for line in lines]
        for rows in ([table] if table is not None else []) + list(more_tables):
            t = Table([list(r) for r in rows], repeatRows=1)
            if ruled:
                t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
            story += [t, Paragraph("Notes", getSampleStyleSheet()["Normal"])]
        doc.build(story)
        if scanned:
            import pypdfium2 as pdfium

            pdf = pdfium.PdfDocument(str(path))
            images = [page.render(scale=200 / 72).to_pil().convert("L") for page in pdf]
            pdf.close()
            images[0].save(path, save_all=True, append_images=images[1:], resolution=200)
        return path

    return _write


@pytest.fixture
def write_signed_pdf(tmp_path: Path) -> Callable[..., Path]:
    """A one-page PDF with signed signature fields, as signing software writes them.

    Each signer is a dict of ``cn`` (certificate name) plus optional ``Name``,
    ``M``, ``Reason`` and ``Location`` entries. The byte range is not real, so
    the signature would not verify; xlknife only reads it.
    """
    import datetime

    from cryptography import x509
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.asymmetric import ec
    from cryptography.hazmat.primitives.serialization import Encoding, pkcs7
    from cryptography.x509.oid import NameOID

    def pkcs7_blob(cn: str) -> bytes:
        key = ec.generate_private_key(ec.SECP256R1())
        name = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, cn)])
        now = datetime.datetime.now(datetime.timezone.utc)
        cert = (
            x509.CertificateBuilder()
            .subject_name(name)
            .issuer_name(name)
            .public_key(key.public_key())
            .serial_number(x509.random_serial_number())
            .not_valid_before(now)
            .not_valid_after(now + datetime.timedelta(days=1))
            .sign(key, hashes.SHA256())
        )
        return (
            pkcs7.PKCS7SignatureBuilder()
            .set_data(b"signed bytes")
            .add_signer(cert, key, hashes.SHA256())
            .sign(Encoding.DER, [pkcs7.PKCS7Options.DetachedSignature])
        )

    def _write(name: str, signers: Sequence[dict[str, str]]) -> Path:
        n = len(signers)
        text = b"BT /F1 12 Tf 72 720 Td (Contract) Tj ET"
        field_ids = [6 + 2 * i for i in range(n)]
        objects = [
            b"<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R"
            b" /Resources << /Font << /F1 << /Type /Font /Subtype /Type1"
            b" /BaseFont /Helvetica >> >> >> >>",
            b"<< /Length %d >>\nstream\n%s\nendstream" % (len(text), text),
            b"<< /Fields [" + b" ".join(b"%d 0 R" % f for f in field_ids) + b"] /SigFlags 3 >>",
        ]
        for i, signer in enumerate(signers):
            blob = pkcs7_blob(signer["cn"]) + bytes(256)  # zero padding, as in real files
            entries = b"".join(
                b"/%s (%s) " % (k.encode(), v.encode()) for k, v in signer.items() if k != "cn"
            )
            objects += [
                b"<< /FT /Sig /T (Signature%d) /V %d 0 R >>" % (i + 1, field_ids[i] + 1),
                b"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached "
                + entries
                + b"/ByteRange [0 0 0 0] /Contents <"
                + blob.hex().encode()
                + b"> >>",
            ]
        out = bytearray(b"%PDF-1.7\n")
        offsets = []
        for number, body in enumerate(objects, start=1):
            offsets.append(len(out))
            out += b"%d 0 obj\n" % number + body + b"\nendobj\n"
        xref = len(out)
        out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1)
        out += b"".join(b"%010d 00000 n \n" % o for o in offsets)
        out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (
            len(objects) + 1,
            xref,
        )
        path = tmp_path / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(bytes(out))
        return path

    return _write


# Where write_invoice puts things, as (x0, top, x1, bottom) boxes in PDF points from the
# top-left, drawn a little loose the way a user would draw them.
INVOICE_BOXES = {
    "Invoice No": (465, 70, 560, 86),
    "Total": (465, 100, 560, 116),
    "Customer": (45, 172, 330, 232),
    "Notes": (45, 70, 300, 86),  # on page 2, when there is one
}


@pytest.fixture
def write_invoice(tmp_path: Path) -> Callable[..., Path]:
    """A one-layout invoice with a diagonal PAID watermark across the customer address."""
    pytest.importorskip("reportlab")

    def _write(
        name: str,
        number: str,
        total: str,
        customer: Sequence[str] = ("Test Business", "123 Somewhere St", "Melbourne 3000"),
        notes: str | None = None,
        scanned: bool = False,
    ) -> Path:
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfgen import canvas

        path = tmp_path / name
        path.parent.mkdir(parents=True, exist_ok=True)
        height = A4[1]
        pdf = canvas.Canvas(str(path), pagesize=A4)

        def at(x: float, top: float, text: str, size: int = 10) -> None:
            pdf.setFont("Helvetica", size)
            pdf.drawString(x, height - top - size, text)  # reportlab measures from the bottom

        at(400, 72, "Invoice No")
        at(470, 72, number)
        at(400, 102, "Total")
        at(470, 102, total)
        at(50, 160, "To:")
        for i, line in enumerate(customer):
            at(50, 178 + 16 * i, line)
        pdf.saveState()
        pdf.setFillGray(0.85)
        pdf.translate(120, height - 300)
        pdf.rotate(45)
        pdf.setFont("Helvetica-Bold", 90)
        pdf.drawString(0, 0, "PAID")
        pdf.restoreState()
        if notes is not None:
            pdf.showPage()
            at(50, 72, notes)
        pdf.save()
        if scanned:
            import pypdfium2 as pdfium

            doc = pdfium.PdfDocument(str(path))
            images = [page.render(scale=200 / 72).to_pil().convert("L") for page in doc]
            doc.close()
            images[0].save(path, save_all=True, append_images=images[1:], resolution=200)
        return path

    return _write
