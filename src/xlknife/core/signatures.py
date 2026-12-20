"""Describe the digital signatures in a PDF: who signed, when, why and where.

The signatures are read, not verified: a PDF changed after signing still shows
its signer here. Verifying needs trusted certificates, which is a separate job.
"""

from __future__ import annotations

import re
from typing import Any

from cryptography.hazmat.primitives.serialization import pkcs7
from cryptography.x509.oid import NameOID
from pdfminer.pdfdocument import PDFDocument
from pdfminer.pdftypes import resolve1
from pdfminer.psparser import PSLiteral
from pdfminer.utils import decode_text

_DATE_RE = re.compile(
    r"D:(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})(?:(Z)|([+-])(\d{2})'?(?:(\d{2})'?)?)?"
)


def read_signatures(doc: PDFDocument) -> str:
    """One line per signature field that has been signed; empty if there is none."""
    form = resolve1(doc.catalog.get("AcroForm"))
    if not isinstance(form, dict):
        return ""
    return "\n".join(_describe(value) for value in _signed_values(resolve1(form.get("Fields"))))


def _signed_values(fields: Any, field_type: Any = None) -> list[dict[str, Any]]:
    values = []
    for ref in fields if isinstance(fields, list) else []:
        node = resolve1(ref)
        if not isinstance(node, dict):
            continue
        kind = node.get("FT", field_type)  # the type can be set on a parent field
        value = resolve1(node.get("V"))
        if isinstance(kind, PSLiteral) and kind.name == "Sig" and isinstance(value, dict):
            values.append(value)
        values += _signed_values(resolve1(node.get("Kids")), kind)
    return values


def _describe(value: dict[str, Any]) -> str:
    parts = {
        "Signer": _signer(value) or _text(value.get("Name")),
        "Signed": _date(_text(value.get("M"))),
        "Reason": _text(value.get("Reason")),
        "Location": _text(value.get("Location")),
    }
    return "; ".join(f"{k}: {v}" for k, v in parts.items() if v) or "Signed (no details)"


def _signer(value: dict[str, Any]) -> str:
    """Common name of the signing certificate inside the PKCS#7 blob."""
    contents = resolve1(value.get("Contents"))
    try:
        certs = pkcs7.load_der_pkcs7_certificates(_der(contents))
    except Exception:  # not PKCS#7, or no certificates: fall back to /Name
        return ""
    # The signer's certificate is the one that issued no other in the chain.
    leaf = next(
        (c for c in certs if not any(o is not c and o.issuer == c.subject for o in certs)),
        None,
    )
    if leaf is None:
        return ""
    names = leaf.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
    return str(names[0].value) if names else leaf.subject.rfc4514_string()


def _der(data: Any) -> bytes:
    """The DER structure without the zero padding a PDF reserves around it."""
    if not isinstance(data, bytes) or len(data) < 2:
        return b""
    if data[1] < 0x80:  # short form: the length fits in one byte
        return data[: 2 + data[1]]
    size = data[1] & 0x7F
    return data[: 2 + size + int.from_bytes(data[2 : 2 + size], "big")]


def _text(value: Any) -> str:
    value = resolve1(value)
    if isinstance(value, bytes):
        return decode_text(value).strip()
    return str(value).strip() if isinstance(value, str) else ""


def _date(raw: str) -> str:
    """``D:20260323231527+02'00'`` -> ``2026-03-23 23:15:27 +02:00``."""
    m = _DATE_RE.match(raw)
    if not m:
        return raw.removeprefix("D:")
    y, mo, d, h, mi, s, z, sign, tzh, tzm = m.groups()
    zone = " UTC" if z else f" {sign}{tzh}:{tzm or '00'}" if sign else ""
    return f"{y}-{mo}-{d} {h}:{mi}:{s}{zone}"
