"""Upload and workbook validation helpers."""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

MAX_UPLOAD_BYTES = 20 * 1024 * 1024  # 20 MB
ALLOWED_EXTENSIONS = {".xlsx"}
_SAFE_NAME = re.compile(r"[^A-Za-z0-9._-]+")


class ValidationError(Exception):
    """Raised when an uploaded file fails validation."""


def sanitize_filename(name: str) -> str:
    """Return a filename safe for use in temporary directories."""
    base = Path(name).name  # strip any directory component
    base = _SAFE_NAME.sub("_", base)
    if not base or base in {".", ".."}:
        base = "upload.xlsx"
    return base[:120]


def validate_extension(filename: str) -> None:
    ext = Path(filename).suffix.lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise ValidationError("Unsupported file format")


def validate_size(size: int) -> None:
    if size <= 0:
        raise ValidationError("Uploaded file is empty")
    if size > MAX_UPLOAD_BYTES:
        raise ValidationError("File exceeds 20 MB")


def validate_xlsx_signature(path: Path) -> None:
    """Ensure the file is actually an OOXML zip container.

    .xlsx files are ZIP archives that contain ``xl/workbook.xml``. This guards
    against renamed binaries and legacy .xls files masquerading as .xlsx.
    """
    if not zipfile.is_zipfile(path):
        raise ValidationError("Unsupported file format")
    try:
        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
    except zipfile.BadZipFile:
        raise ValidationError("The workbook is encrypted or damaged")
    if "xl/workbook.xml" not in names:
        raise ValidationError("Unsupported file format")


def validate_upload(filename: str, size: int, tmp_path: Path) -> None:
    validate_extension(filename)
    validate_size(size)
    validate_xlsx_signature(tmp_path)
