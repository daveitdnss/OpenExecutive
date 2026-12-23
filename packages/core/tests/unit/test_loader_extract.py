"""Text extraction for company-doc / intake ingestion.

Covers the formats added for client-intake attachments (xlsx + csv) and the
``extract_text_from_file`` dispatcher's behavior on an unsupported suffix.
"""
from __future__ import annotations

import zlib
from pathlib import Path

from openexecutive.knowledge.loader import (
    extract_text_from_file,
    extract_text_from_pdf,
    extract_text_from_xlsx,
)


def _pdf_with_text(text: str, *, abbreviated_flate: bool = False) -> bytes:
    """Build a one-page Helvetica PDF, optionally labeling Flate as ``/Fl``."""
    raw = f"BT /F1 18 Tf 20 80 Td ({text}) Tj ET".encode("ascii")
    if abbreviated_flate:
        payload = zlib.compress(raw)
        stream_dict = f"<< /Length {len(payload)} /Filter /Fl >>".encode("ascii")
    else:
        payload = raw
        stream_dict = f"<< /Length {len(payload)} >>".encode("ascii")

    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 144] /Contents 4 0 R "
        b"/Resources << /Font << /F1 5 0 R >> >> >>",
        stream_dict + b" stream\n" + payload + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]

    body = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for index, obj in enumerate(objects, start=1):
        offsets.append(len(body))
        body.extend(f"{index} 0 obj ".encode("ascii"))
        body.extend(obj)
        body.extend(b" endobj\n")

    xref_pos = len(body)
    body.extend(f"xref\n0 {len(objects) + 1}\n".encode("ascii"))
    body.extend(b"0000000000 65535 f \n")
    for offset in offsets[1:]:
        body.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
    body.extend(
        f"trailer << /Size {len(objects) + 1} /Root 1 0 R >>\n"
        f"startxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return bytes(body)


def test_extract_text_from_xlsx(tmp_path: Path) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Financials"
    ws.append(["Metric", "Value"])
    ws.append([None, None])  # all-empty row is skipped
    ws.append(["ARR", 1200000])
    # A fully-blank second sheet must contribute no heading.
    wb.create_sheet("Empty")
    path = tmp_path / "sheet.xlsx"
    wb.save(str(path))

    text = extract_text_from_xlsx(path)
    assert "## Financials" in text
    assert "Metric\tValue" in text
    assert "ARR\t1200000" in text
    # Blank rows and blank sheets contribute nothing.
    assert "## Empty" not in text
    assert "\n\n" not in text

    # Routed through the dispatcher identically.
    assert extract_text_from_file(path) == text


def test_extract_text_from_xlsx_respects_char_cap(tmp_path: Path) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    for i in range(100):
        ws.append([f"row{i}", "x" * 50])
    path = tmp_path / "big.xlsx"
    wb.save(str(path))

    capped = extract_text_from_xlsx(path, max_chars=200)
    assert len(capped) < 1000  # stopped well before flattening all 100 rows


def test_extract_text_from_csv(tmp_path: Path) -> None:
    path = tmp_path / "roster.csv"
    path.write_text("name,role\nDana Reyes,CEO\n", encoding="utf-8")
    assert "Dana Reyes,CEO" in extract_text_from_file(path)


def test_extract_text_unsupported_suffix(tmp_path: Path) -> None:
    path = tmp_path / "thing.bin"
    path.write_bytes(b"\x00\x01\x02")
    assert extract_text_from_file(path) == ""


def test_extract_text_from_pdf(tmp_path: Path) -> None:
    path = tmp_path / "hello.pdf"
    path.write_bytes(_pdf_with_text("Hello pypdf 7"))
    assert "Hello pypdf 7" in extract_text_from_pdf(path)
    assert extract_text_from_file(path) == extract_text_from_pdf(path)


def test_extract_text_from_pdf_abbreviated_filter_returns_empty(tmp_path: Path) -> None:
    # pypdf 7 raises DeprecationError for abbreviated stream filters such as
    # /Fl. Extraction must not escape to upload / view / intake callers.
    path = tmp_path / "abbr.pdf"
    path.write_bytes(_pdf_with_text("Hello abbreviated filter", abbreviated_flate=True))
    assert extract_text_from_pdf(path) == ""
    assert extract_text_from_file(path) == ""
