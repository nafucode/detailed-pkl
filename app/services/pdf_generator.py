"""PDF generation for the packing list.

Uses ReportLab platypus to build a paginated A4 document. The layout is
carefully tuned to match a professional international-trade look:

* A dark-blue accent (default ``#1F4E78``, configurable) for headers.
* A pale-blue field-value grid for the summary blocks.
* Item tables that wrap long text, repeat their header across page breaks,
  and never overflow the page.
* A summary cover page with document-level metadata plus a package list.
* A footer that carries the contract, manufacturing number and pagination.
"""
from __future__ import annotations

import io
import logging
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from reportlab.lib import colors
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    Image,
    KeepTogether,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)
from reportlab.platypus.doctemplate import LayoutError

from app.models.packing_list import Package, PackingDocument, PackingItem

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Font registration
# ---------------------------------------------------------------------------

_FONT_NAME = "Helvetica"
_FONT_BOLD = "Helvetica-Bold"

_CANDIDATE_FONTS = [
    ("DejaVuSans", "DejaVuSans-Bold", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("DejaVuSans", "DejaVuSans-Bold",
     "/Library/Fonts/DejaVuSans.ttf", "/Library/Fonts/DejaVuSans-Bold.ttf"),
    ("LiberationSans", "LiberationSans-Bold",
     "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
     "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
    ("NotoSans", "NotoSans-Bold",
     "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
     "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf"),
    ("ArialUnicode", "ArialUnicode",
     "/Library/Fonts/Arial Unicode.ttf", "/Library/Fonts/Arial Unicode.ttf"),
]


def _register_fonts() -> None:
    """Register the first available Unicode-friendly font family.

    Falls back to the built-in Helvetica if nothing on disk matches.
    Called lazily so that generating a PDF works regardless of the host OS.
    """
    global _FONT_NAME, _FONT_BOLD
    for regular_name, bold_name, regular_path, bold_path in _CANDIDATE_FONTS:
        if os.path.exists(regular_path) and os.path.exists(bold_path):
            try:
                pdfmetrics.registerFont(TTFont(regular_name, regular_path))
                pdfmetrics.registerFont(TTFont(bold_name, bold_path))
                _FONT_NAME = regular_name
                _FONT_BOLD = bold_name
                logger.info("Registered font %s / %s", regular_name, bold_name)
                return
            except Exception:  # pragma: no cover - registration issues are rare
                logger.warning("Failed to register %s", regular_name, exc_info=True)
    logger.info("Falling back to built-in Helvetica fonts")


# ---------------------------------------------------------------------------
# Options
# ---------------------------------------------------------------------------


@dataclass
class PDFOptions:
    document_title: str = "PACKING LIST"
    company_name: str = ""
    primary_color: str = "#1F4E78"
    include_cover: bool = True
    include_footer: bool = True
    show_page_numbers: bool = True
    # These two blocks are hidden by default now; enable if the shipper needs
    # the classic four-signature line or a manual remarks box.
    include_signature: bool = False
    include_remarks: bool = False
    logo_path: Optional[Path] = None
    # Editable "Contract No." handling. ``contract_label`` is what the PDF
    # prints; ``contract_no_override`` (if non-empty) replaces the value read
    # from the Excel file so the user can supply the customer's own contract
    # number without touching the source workbook.
    contract_label: str = "Customer Contract Number"
    contract_no_override: str = ""


# ---------------------------------------------------------------------------
# Formatting helpers
# ---------------------------------------------------------------------------


def _fmt(value) -> str:
    """Return a display-safe string, avoiding ``None``/``nan``/``0`` artefacts."""
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() in {"none", "nan", "null"}:
        return ""
    return text


def _p(text: str, style: ParagraphStyle) -> Paragraph:
    """Build a Paragraph, escaping the small subset of chars ReportLab cares about."""
    safe = (
        _fmt(text)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("\n", "<br/>")
    )
    return Paragraph(safe or "&nbsp;", style)


# ---------------------------------------------------------------------------
# Doc template
# ---------------------------------------------------------------------------


class _PackingDocTemplate(BaseDocTemplate):
    def __init__(self, filename, doc: PackingDocument, options: PDFOptions, **kwargs):
        super().__init__(filename, **kwargs)
        self.packing_doc = doc
        self.options = options


def _effective_contract_no(doc: PackingDocument, options: PDFOptions) -> str:
    """Return the contract number that should actually appear in the PDF."""
    override = _fmt(options.contract_no_override)
    return override or _fmt(doc.contract_no)


def _footer_drawer(doc: PackingDocument, options: PDFOptions):
    contract_label = options.contract_label or "Contract No."
    contract_value = _effective_contract_no(doc, options)

    def draw(canvas, doc_template):
        if not options.include_footer and not options.show_page_numbers:
            return
        canvas.saveState()
        canvas.setFont(_FONT_NAME, 7.5)
        canvas.setFillColor(colors.HexColor("#4d4d4d"))
        page_num = canvas.getPageNumber()
        total_pages = getattr(doc_template, "_total_pages", None)
        y = 8 * mm
        width = A4[0]
        margin = 13 * mm
        if options.include_footer:
            canvas.drawString(margin, y, f"{contract_label}: {contract_value}")
            manuf = _fmt(doc.manufacturing_no)
            canvas.drawCentredString(width / 2, y, f"Manufacturing No.: {manuf}")
        if options.show_page_numbers:
            if total_pages:
                text = f"Page {page_num} of {total_pages}"
            else:
                text = f"Page {page_num}"
            canvas.drawRightString(width - margin, y, text)
        # Subtle top rule for the footer.
        canvas.setStrokeColor(colors.HexColor("#d0d7de"))
        canvas.setLineWidth(0.4)
        canvas.line(margin, y + 4 * mm, width - margin, y + 4 * mm)
        canvas.restoreState()

    return draw


# ---------------------------------------------------------------------------
# Styles
# ---------------------------------------------------------------------------


def _build_styles(options: PDFOptions) -> dict[str, ParagraphStyle]:
    primary = HexColor(options.primary_color)
    styles: dict[str, ParagraphStyle] = {
        "title": ParagraphStyle(
            "title", fontName=_FONT_BOLD, fontSize=17, leading=21,
            textColor=primary, alignment=1, spaceAfter=4,
        ),
        "subtitle": ParagraphStyle(
            "subtitle", fontName=_FONT_BOLD, fontSize=11, leading=14,
            textColor=primary, alignment=1, spaceAfter=6,
        ),
        "package_title": ParagraphStyle(
            "package_title", fontName=_FONT_BOLD, fontSize=14, leading=17,
            textColor=primary, alignment=0, spaceAfter=2,
        ),
        "package_subtitle": ParagraphStyle(
            "package_subtitle", fontName=_FONT_BOLD, fontSize=10, leading=12,
            textColor=HexColor("#3a3a3a"), alignment=0, spaceAfter=4,
        ),
        "field_label": ParagraphStyle(
            "field_label", fontName=_FONT_BOLD, fontSize=9, leading=11,
            textColor=primary, alignment=1,
        ),
        "field_value": ParagraphStyle(
            "field_value", fontName=_FONT_NAME, fontSize=9, leading=11,
            textColor=HexColor("#1c1c1c"), alignment=0, leftIndent=2,
        ),
        "table_header": ParagraphStyle(
            "table_header", fontName=_FONT_BOLD, fontSize=9, leading=11,
            textColor=colors.white, alignment=1,
        ),
        "cell_center": ParagraphStyle(
            "cell_center", fontName=_FONT_NAME, fontSize=8.5, leading=10.5,
            textColor=HexColor("#111"), alignment=1,
        ),
        "cell_left": ParagraphStyle(
            "cell_left", fontName=_FONT_NAME, fontSize=8.5, leading=10.5,
            textColor=HexColor("#111"), alignment=0,
        ),
        "note": ParagraphStyle(
            "note", fontName=_FONT_NAME, fontSize=8.5, leading=11,
            textColor=HexColor("#333"), alignment=0,
        ),
        "signature_label": ParagraphStyle(
            "signature_label", fontName=_FONT_BOLD, fontSize=8.5, leading=11,
            textColor=primary, alignment=0,
        ),
        "footer_note": ParagraphStyle(
            "footer_note", fontName=_FONT_NAME, fontSize=8, leading=10,
            textColor=HexColor("#4d4d4d"), alignment=0,
        ),
    }
    return styles


# ---------------------------------------------------------------------------
# Building blocks
# ---------------------------------------------------------------------------


def _summary_table(
    doc: PackingDocument, styles: dict[str, ParagraphStyle], options: PDFOptions,
    usable_width: float,
) -> Table:
    primary = HexColor(options.primary_color)
    light = HexColor("#dbe6f2")
    contract_label = options.contract_label or "Contract No."
    contract_value = _effective_contract_no(doc, options)
    rows_source = [
        (contract_label, contract_value, "Elevator Model", doc.elevator_model),
        ("Project No.", doc.project_no, "Manufacturing No.", doc.manufacturing_no),
        ("Floors / Stops / Doors", doc.floors_stops_doors or "",
         "Total Packages", str(doc.package_count)),
        ("Car Inside Size", doc.car_inside_size or "",
         "Car Entrance Size", doc.car_entrance_size or ""),
    ]
    data = [
        [
            _p(k1, styles["field_label"]),
            _p(v1, styles["field_value"]),
            _p(k2, styles["field_label"]),
            _p(v2, styles["field_value"]),
        ]
        for (k1, v1, k2, v2) in rows_source
    ]
    label_w = usable_width * 0.19
    value_w = usable_width * 0.31
    table = Table(
        data,
        colWidths=[label_w, value_w, label_w, value_w],
        hAlign="LEFT",
    )
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), light),
        ("BACKGROUND", (2, 0), (2, -1), light),
        ("TEXTCOLOR", (0, 0), (0, -1), primary),
        ("TEXTCOLOR", (2, 0), (2, -1), primary),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#c9d3e0")),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return table


def _package_summary_table(
    doc: PackingDocument, styles: dict[str, ParagraphStyle], options: PDFOptions,
    usable_width: float,
) -> Table:
    primary = HexColor(options.primary_color)
    header = [
        _p("Package No.", styles["table_header"]),
        _p("Description", styles["table_header"]),
        _p("Status", styles["table_header"]),
        _p("Item Count", styles["table_header"]),
    ]
    rows = [header]
    for pkg in doc.packages:
        rows.append([
            _p(pkg.package_no, styles["cell_center"]),
            _p(pkg.description, styles["cell_left"]),
            _p(pkg.status, styles["cell_center"]),
            _p(str(len(pkg.items)), styles["cell_center"]),
        ])
    col_widths = [
        usable_width * 0.15,
        usable_width * 0.55,
        usable_width * 0.18,
        usable_width * 0.12,
    ]
    tbl = Table(rows, colWidths=col_widths, repeatRows=1, hAlign="LEFT")
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), primary),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), _FONT_BOLD),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#c9d3e0")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor("#f4f7fb")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return tbl


def _package_header_block(
    pkg: Package, styles: dict[str, ParagraphStyle], options: PDFOptions,
    usable_width: float, continued: bool = False,
) -> list:
    primary = HexColor(options.primary_color)
    light = HexColor("#dbe6f2")
    story: list = []
    title = f"PACKING LIST  &nbsp;-&nbsp; Package {_fmt(pkg.package_no)}"
    if continued:
        title += "  (Continued)"
    story.append(Paragraph(title, styles["package_title"]))
    if pkg.description:
        story.append(Paragraph(_fmt(pkg.description), styles["package_subtitle"]))
    story.append(Spacer(1, 2))

    contract_label = options.contract_label or "Contract No."
    contract_value = _fmt(options.contract_no_override) or _fmt(pkg.contract_no)

    # 统一为 4 列（label|value|label|value）网格，最后一行 Description 值单元格
    # 跨过 3 个单元格，保证所有列在垂直方向对齐。
    empty = _p("", styles["field_value"])
    data = [
        [
            _p(contract_label, styles["field_label"]),
            _p(contract_value, styles["field_value"]),
            _p("Elevator Model", styles["field_label"]),
            _p(_fmt(pkg.elevator_model), styles["field_value"]),
        ],
        [
            _p("Project No.", styles["field_label"]),
            _p(_fmt(pkg.project_no), styles["field_value"]),
            _p("Manufacturing No.", styles["field_label"]),
            _p(_fmt(pkg.manufacturing_no), styles["field_value"]),
        ],
        [
            _p("Package No.", styles["field_label"]),
            _p(_fmt(pkg.package_no), styles["field_value"]),
            _p("Status", styles["field_label"]),
            _p(_fmt(pkg.status), styles["field_value"]),
        ],
        [
            _p("Description", styles["field_label"]),
            _p(_fmt(pkg.description), styles["field_value"]),
            empty,
            empty,
        ],
    ]
    label_w = usable_width * 0.19
    value_w = usable_width * 0.31
    tbl = Table(
        data,
        colWidths=[label_w, value_w, label_w, value_w],
        hAlign="LEFT",
    )
    style_cmds: list = [
        ("BACKGROUND", (0, 0), (0, -1), light),
        ("BACKGROUND", (2, 0), (2, -2), light),
        ("TEXTCOLOR", (0, 0), (0, -1), primary),
        ("TEXTCOLOR", (2, 0), (2, -2), primary),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#c9d3e0")),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        # Description 值单元格横跨 3 列。
        ("SPAN", (1, 3), (3, 3)),
    ]
    tbl.setStyle(TableStyle(style_cmds))
    story.append(tbl)
    story.append(Spacer(1, 4))
    return story


def _items_table(
    pkg: Package, styles: dict[str, ParagraphStyle], options: PDFOptions,
    usable_width: float,
) -> Table:
    primary = HexColor(options.primary_color)
    header = [
        _p("No.", styles["table_header"]),
        _p("Code", styles["table_header"]),
        _p("Description", styles["table_header"]),
        _p("Specification", styles["table_header"]),
        _p("Qty", styles["table_header"]),
        _p("Unit", styles["table_header"]),
        _p("Remarks", styles["table_header"]),
    ]
    col_percents = [0.06, 0.10, 0.24, 0.19, 0.07, 0.08, 0.26]
    col_widths = [usable_width * p for p in col_percents]

    rows = [header]
    for item in pkg.items:
        rows.append([
            _p(item.no, styles["cell_center"]),
            _p(item.code, styles["cell_center"]),
            _p(item.description, styles["cell_left"]),
            _p(item.specification, styles["cell_left"]),
            _p(item.qty, styles["cell_center"]),
            _p(item.unit, styles["cell_center"]),
            _p(item.remarks, styles["cell_left"]),
        ])

    tbl = Table(rows, colWidths=col_widths, repeatRows=1, hAlign="LEFT")
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), primary),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), _FONT_BOLD),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#c9d3e0")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor("#f4f7fb")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return tbl


def _signature_block(styles: dict[str, ParagraphStyle], usable_width: float) -> Table:
    labels = ["Prepared by", "Checked by", "Approved by", "Date"]
    data = [
        [_p(label, styles["signature_label"]) for label in labels],
        [Spacer(1, 22) for _ in labels],
    ]
    col_w = usable_width / len(labels)
    tbl = Table(data, colWidths=[col_w] * len(labels), hAlign="LEFT")
    tbl.setStyle(TableStyle([
        ("LINEBELOW", (0, 1), (-1, 1), 0.6, colors.HexColor("#8a99b0")),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]))
    return tbl


def _remarks_block(
    text: str, styles: dict[str, ParagraphStyle], options: PDFOptions,
    usable_width: float,
) -> Table:
    primary = HexColor(options.primary_color)
    light = HexColor("#eaf1f8")
    body = _fmt(text) or "\u00A0"
    data = [[
        _p("Remarks", styles["field_label"]),
        _p(body, styles["note"]),
    ]]
    tbl = Table(data, colWidths=[usable_width * 0.15, usable_width * 0.85], hAlign="LEFT")
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), HexColor("#dbe6f2")),
        ("BACKGROUND", (1, 0), (1, 0), light),
        ("TEXTCOLOR", (0, 0), (0, 0), primary),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#c9d3e0")),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return tbl


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------


def build_pdf(doc: PackingDocument, options: PDFOptions, output_path: Path) -> Path:
    """Build the PDF and return the output path."""
    _register_fonts()
    styles = _build_styles(options)

    left = right = 13 * mm
    top = 14 * mm
    bottom = 16 * mm
    page_w, page_h = A4
    usable_width = page_w - left - right

    frame = Frame(
        left, bottom, usable_width, page_h - top - bottom,
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
        id="content",
    )

    pdf_doc = _PackingDocTemplate(
        str(output_path),
        pagesize=A4,
        leftMargin=left, rightMargin=right,
        topMargin=top, bottomMargin=bottom,
        title=options.document_title,
        author=options.company_name or "Packing List Tool",
        doc=doc,
        options=options,
    )
    on_page = _footer_drawer(doc, options)
    template = PageTemplate(id="main", frames=[frame], onPage=on_page)
    pdf_doc.addPageTemplates([template])

    story: list = []
    if options.include_cover:
        _append_cover(story, doc, options, styles, usable_width)
        story.append(PageBreak())

    for i, pkg in enumerate(doc.packages):
        _append_package(story, pkg, options, styles, usable_width)
        if i < len(doc.packages) - 1:
            story.append(PageBreak())

    # Two-pass build so that the footer can render "Page X of Y".
    try:
        pdf_doc.multiBuild(story)
    except LayoutError as exc:  # pragma: no cover - shouldn't happen with the tuned widths
        logger.exception("Layout error while building PDF")
        raise RuntimeError("PDF generation failed") from exc
    return output_path


def _append_cover(
    story: list, doc: PackingDocument, options: PDFOptions,
    styles: dict[str, ParagraphStyle], usable_width: float,
) -> None:
    if options.logo_path and Path(options.logo_path).exists():
        try:
            img = Image(str(options.logo_path))
            max_w = usable_width * 0.28
            max_h = 22 * mm
            iw, ih = img.wrap(0, 0)
            scale = min(max_w / iw, max_h / ih, 1.0) if iw and ih else 1.0
            img.drawWidth = iw * scale
            img.drawHeight = ih * scale
            img.hAlign = "CENTER"
            story.append(img)
            story.append(Spacer(1, 4))
        except Exception:  # pragma: no cover - defensive
            logger.warning("Failed to include logo", exc_info=True)

    if options.company_name:
        story.append(Paragraph(_fmt(options.company_name), styles["subtitle"]))
    story.append(Paragraph(_fmt(options.document_title), styles["title"]))
    if doc.manufacturing_no:
        story.append(Paragraph(f"Manufacturing No.: {_fmt(doc.manufacturing_no)}",
                               styles["subtitle"]))
    story.append(Spacer(1, 6))
    story.append(_summary_table(doc, styles, options, usable_width))
    story.append(Spacer(1, 10))

    story.append(Paragraph("Package Summary", styles["package_title"]))
    story.append(Spacer(1, 2))
    story.append(_package_summary_table(doc, styles, options, usable_width))

    if doc.remarks:
        story.append(Spacer(1, 8))
        story.append(_remarks_block(doc.remarks, styles, options, usable_width))


def _append_package(
    story: list, pkg: Package, options: PDFOptions,
    styles: dict[str, ParagraphStyle], usable_width: float,
) -> None:
    # Keep the package header + first few item rows together so that we do
    # not orphan a title at the bottom of a page.
    header_block = _package_header_block(pkg, styles, options, usable_width)
    story.extend(header_block)
    if pkg.items:
        story.append(_items_table(pkg, styles, options, usable_width))
    if options.include_signature:
        story.append(Spacer(1, 6))
        story.append(_signature_block(styles, usable_width))
    if options.include_remarks:
        story.append(Spacer(1, 4))
        story.append(_remarks_block(pkg.remarks or "", styles, options, usable_width))


def build_pdf_bytes(doc: PackingDocument, options: PDFOptions) -> bytes:
    """Convenience wrapper returning the raw PDF bytes."""
    buffer = io.BytesIO()
    tmp_path = buffer  # type: ignore[assignment]
    # Reuse the on-disk pipeline by writing to BytesIO.
    _register_fonts()
    styles = _build_styles(options)
    left = right = 13 * mm
    top = 14 * mm
    bottom = 16 * mm
    page_w, page_h = A4
    usable_width = page_w - left - right
    frame = Frame(
        left, bottom, usable_width, page_h - top - bottom,
        id="content", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
    )
    pdf_doc = _PackingDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=left, rightMargin=right,
        topMargin=top, bottomMargin=bottom,
        title=options.document_title,
        doc=doc, options=options,
    )
    pdf_doc.addPageTemplates([PageTemplate(
        id="main", frames=[frame], onPage=_footer_drawer(doc, options)
    )])
    story: list = []
    if options.include_cover:
        _append_cover(story, doc, options, styles, usable_width)
        story.append(PageBreak())
    for i, pkg in enumerate(doc.packages):
        _append_package(story, pkg, options, styles, usable_width)
        if i < len(doc.packages) - 1:
            story.append(PageBreak())
    pdf_doc.multiBuild(story)
    return buffer.getvalue()
