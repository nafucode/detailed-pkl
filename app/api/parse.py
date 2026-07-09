"""FastAPI endpoints for parsing an uploaded workbook and generating a PDF."""
from __future__ import annotations

import logging
import re
import tempfile
import uuid
from pathlib import Path
from typing import Optional

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse

from app.services.excel_parser import (
    ExcelParseError,
    find_packing_sheet,
    list_candidate_sheets,
    list_sheets,
    parse_workbook,
)
from app.services.pdf_generator import PDFOptions, build_pdf
from app.services.validators import (
    MAX_UPLOAD_BYTES,
    ValidationError,
    sanitize_filename,
    validate_upload,
)

logger = logging.getLogger(__name__)
router = APIRouter()

_HEX_COLOR = re.compile(r"^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$")


def _save_upload(upload: UploadFile) -> tuple[Path, str, int]:
    """Persist an ``UploadFile`` into a temporary path and return metadata."""
    safe_name = sanitize_filename(upload.filename or "upload.xlsx")
    tmp_dir = Path(tempfile.mkdtemp(prefix="pklst_"))
    dest = tmp_dir / safe_name
    size = 0
    with dest.open("wb") as fh:
        while True:
            chunk = upload.file.read(1024 * 1024)
            if not chunk:
                break
            size += len(chunk)
            if size > MAX_UPLOAD_BYTES:
                fh.close()
                _cleanup(dest.parent)
                raise ValidationError("File exceeds 20 MB")
            fh.write(chunk)
    return dest, safe_name, size


def _cleanup(path: Path) -> None:
    """Remove a temporary directory and everything under it."""
    try:
        if path.exists():
            for entry in path.iterdir():
                try:
                    entry.unlink()
                except IsADirectoryError:
                    _cleanup(entry)
                except FileNotFoundError:
                    pass
            path.rmdir()
    except Exception:
        logger.exception("Failed to clean up %s", path)


def _bad_request(message: str) -> HTTPException:
    return HTTPException(status_code=400, detail=message)


@router.post("/parse")
async def parse_endpoint(
    file: UploadFile = File(...),
    sheet_name: Optional[str] = Form(None),
):
    """Upload a workbook, return parsed metadata + package summaries."""
    try:
        tmp_path, _, size = _save_upload(file)
    except ValidationError as exc:
        raise _bad_request(str(exc))

    try:
        try:
            validate_upload(file.filename or "", size, tmp_path)
        except ValidationError as exc:
            raise _bad_request(str(exc))

        try:
            sheets = list_sheets(tmp_path)
        except ExcelParseError as exc:
            raise _bad_request(str(exc))

        chosen = sheet_name or find_packing_sheet(sheets)
        candidates = list_candidate_sheets(sheets)
        if not chosen:
            return JSONResponse(
                {
                    "success": False,
                    "error": "No packing list worksheet found",
                    "sheets": sheets,
                    "candidates": candidates,
                },
                status_code=200,
            )

        try:
            doc = parse_workbook(tmp_path, sheet_name=chosen)
        except ExcelParseError as exc:
            raise _bad_request(str(exc))
        except Exception:
            logger.exception("Unexpected error while parsing workbook")
            raise _bad_request("Unable to identify the item table")

        response = {
            "success": True,
            "document": doc.to_dict(),
            "packages": [pkg.to_dict() for pkg in doc.packages],
            "sheets": sheets,
            "candidates": candidates,
        }
        return JSONResponse(response)
    finally:
        _cleanup(tmp_path.parent)


@router.post("/generate-pdf")
async def generate_pdf_endpoint(
    file: UploadFile = File(...),
    sheet_name: Optional[str] = Form(None),
    document_title: str = Form("PACKING LIST"),
    company_name: str = Form(""),
    primary_color: str = Form("#1F4E78"),
    include_cover: bool = Form(True),
    include_footer: bool = Form(True),
    show_page_numbers: bool = Form(True),
    include_signature: bool = Form(False),
    include_remarks: bool = Form(False),
    contract_label: str = Form("Customer Contract Number"),
    contract_no_override: str = Form(""),
    logo: Optional[UploadFile] = File(None),
):
    if not _HEX_COLOR.match(primary_color):
        raise _bad_request("Invalid primary color")

    try:
        tmp_path, _, size = _save_upload(file)
    except ValidationError as exc:
        raise _bad_request(str(exc))

    logo_path: Optional[Path] = None
    if logo is not None and logo.filename:
        try:
            saved_logo, _, _ = _save_upload(logo)
            logo_path = saved_logo
        except ValidationError:
            logo_path = None

    output_dir: Optional[Path] = None
    try:
        try:
            validate_upload(file.filename or "", size, tmp_path)
        except ValidationError as exc:
            raise _bad_request(str(exc))

        try:
            doc = parse_workbook(tmp_path, sheet_name=sheet_name or None)
        except ExcelParseError as exc:
            raise _bad_request(str(exc))
        except Exception:
            logger.exception("Failed to parse workbook for PDF generation")
            raise _bad_request("Unable to identify the item table")

        options = PDFOptions(
            document_title=document_title[:60] or "PACKING LIST",
            company_name=company_name[:120],
            primary_color=primary_color,
            include_cover=include_cover,
            include_footer=include_footer,
            show_page_numbers=show_page_numbers,
            include_signature=include_signature,
            include_remarks=include_remarks,
            contract_label=(contract_label[:60].strip() or "Contract No."),
            contract_no_override=contract_no_override[:120].strip(),
            logo_path=logo_path,
        )

        manuf = re.sub(r"[^A-Za-z0-9._-]+", "_", doc.manufacturing_no or "packing_list")

        def _clean_part(text: str) -> str:
            # 去掉不适合出现在文件名里的字符，保留字母/数字/中文/常见符号。
            cleaned = re.sub(r"[\\/:*?\"<>|\r\n\t]+", " ", text or "").strip()
            cleaned = re.sub(r"\s+", " ", cleaned)
            return cleaned

        customer = _clean_part(contract_no_override.strip() or doc.contract_no or "")
        project = _clean_part(doc.project_no or "")
        parts = [p for p in (customer, project) if p]
        if parts:
            pdf_name = "Packing List-" + "-".join(parts) + ".pdf"
        else:
            pdf_name = f"Packing List-{manuf}.pdf"
        output_dir = Path(tempfile.mkdtemp(prefix="pklst_out_"))
        # 落盘用一个安全的临时文件名，避免特殊字符导致 IO 问题；
        # 下载时再通过 Content-Disposition 使用真正的展示名。
        safe_disk_name = re.sub(r"[^A-Za-z0-9._-]+", "_", pdf_name) or "packing_list.pdf"
        pdf_path = output_dir / safe_disk_name

        try:
            build_pdf(doc, options, pdf_path)
        except Exception:
            logger.exception("Failed to generate PDF")
            raise _bad_request("PDF generation failed")

        response = FileResponse(
            path=pdf_path,
            filename=pdf_name,
            media_type="application/pdf",
            background=_deferred_cleanup([tmp_path.parent, output_dir,
                                          logo_path.parent if logo_path else None]),
        )
        return response
    except HTTPException:
        _cleanup(tmp_path.parent)
        if output_dir is not None:
            _cleanup(output_dir)
        if logo_path is not None:
            _cleanup(logo_path.parent)
        raise


def _deferred_cleanup(paths: list[Optional[Path]]):
    """Return a starlette BackgroundTask that removes temp dirs after the response."""
    from starlette.background import BackgroundTask

    def _run():
        for p in paths:
            if p is not None:
                _cleanup(p)

    return BackgroundTask(_run)
