"""Tests for the ReportLab PDF generator."""
from __future__ import annotations

from pathlib import Path

import pytest
from pypdf import PdfReader

from app.services.excel_parser import parse_workbook
from app.services.pdf_generator import PDFOptions, build_pdf

FIXTURE = Path(__file__).parent / "fixtures" / "sample.xlsx"


@pytest.fixture(scope="module")
def rendered_pdf(tmp_path_factory):
    doc = parse_workbook(FIXTURE)
    out = tmp_path_factory.mktemp("pdf") / "out.pdf"
    build_pdf(doc, PDFOptions(), out)
    return out


def test_pdf_file_is_valid(rendered_pdf: Path) -> None:
    assert rendered_pdf.exists()
    assert rendered_pdf.stat().st_size > 5_000
    with rendered_pdf.open("rb") as fh:
        assert fh.read(5) == b"%PDF-"


def test_pdf_page_count_matches_reference(rendered_pdf: Path) -> None:
    reader = PdfReader(str(rendered_pdf))
    # Reference document is 14 pages; ours can be within a couple of pages.
    assert 12 <= len(reader.pages) <= 18


def test_pdf_contains_key_fields(rendered_pdf: Path) -> None:
    text = "\n".join(p.extract_text() or "" for p in PdfReader(str(rendered_pdf)).pages)
    assert "XFJ2026-1016" in text
    assert "OL26-05-245H" in text
    assert "TKJW630-1.0-VVVF" in text
    assert "PACKING LIST" in text


def test_pdf_contains_footer(rendered_pdf: Path) -> None:
    text = "\n".join(p.extract_text() or "" for p in PdfReader(str(rendered_pdf)).pages)
    # The default footer now uses the editable "Customer Contract Number" label.
    assert "Customer Contract Number" in text
    assert "Manufacturing No." in text
    assert "Page 1" in text


def test_pdf_has_no_stringified_none(rendered_pdf: Path) -> None:
    for page in PdfReader(str(rendered_pdf)).pages:
        text = page.extract_text() or ""
        assert "None" not in text
        assert " nan " not in f" {text} "


def test_pdf_has_no_blank_page(rendered_pdf: Path) -> None:
    for i, page in enumerate(PdfReader(str(rendered_pdf)).pages, 1):
        text = (page.extract_text() or "").strip()
        # Every page carries at least the footer so short text still means it is used.
        assert len(text) >= 40, f"Page {i} looks empty ({text!r})"


def test_generation_without_cover(tmp_path: Path) -> None:
    doc = parse_workbook(FIXTURE)
    out = tmp_path / "no-cover.pdf"
    build_pdf(doc, PDFOptions(include_cover=False), out)
    reader = PdfReader(str(out))
    assert len(reader.pages) >= doc.package_count - 1
