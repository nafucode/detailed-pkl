"""Excel workbook parser for elevator packing lists.

The parser is content-driven: it never relies on fixed cell coordinates.
Every field is located by matching text labels (case- and punctuation-
insensitive) so that layouts with shifted columns still work.
"""
from __future__ import annotations

import logging
import re
from pathlib import Path
from typing import Iterable, Optional

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.models.packing_list import Package, PackingDocument, PackingItem

logger = logging.getLogger(__name__)


# --- Text helpers -----------------------------------------------------------

_INVISIBLE_CHARS = "".join(
    chr(c) for c in list(range(0x00, 0x20)) + [0x7F, 0x200B, 0x200C, 0x200D, 0xFEFF]
    if chr(c) not in ("\n", "\t", "\r")
)
_INVIS_RE = re.compile(f"[{re.escape(_INVISIBLE_CHARS)}]")
_MULTI_SPACE_RE = re.compile(r"[ \t]+")


def _clean_value(value) -> str:
    """Convert a raw openpyxl cell value into a clean, printable string."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (int, float)):
        # Integers appear as ints in the model; keep floats compact.
        if isinstance(value, float) and value.is_integer():
            value = int(value)
        return str(value)
    text = str(value)
    text = _INVIS_RE.sub("", text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    # Strip trailing whitespace on each line but keep newlines meaningful.
    lines = [_MULTI_SPACE_RE.sub(" ", ln).strip() for ln in text.split("\n")]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def _normalize_label(text: str) -> str:
    """Lower-cased, punctuation-stripped label for fuzzy comparisons."""
    if text is None:
        return ""
    t = str(text).strip().lower()
    t = t.rstrip(":：")
    t = t.replace("\u3000", " ")
    t = t.replace("\n", " ").replace("\r", " ").replace("\t", " ")
    t = _MULTI_SPACE_RE.sub(" ", t).strip()
    return t


# --- Merged cell handling ---------------------------------------------------


class _MergedIndex:
    """Fast lookup of the origin cell for any position inside a merged range."""

    def __init__(self, ws: Worksheet):
        self._map: dict[tuple[int, int], tuple[int, int]] = {}
        for merged in ws.merged_cells.ranges:
            top = (merged.min_row, merged.min_col)
            for r in range(merged.min_row, merged.max_row + 1):
                for c in range(merged.min_col, merged.max_col + 1):
                    self._map[(r, c)] = top

    def origin(self, row: int, col: int) -> tuple[int, int]:
        return self._map.get((row, col), (row, col))


# --- Sheet selection --------------------------------------------------------


def find_packing_sheet(sheet_names: Iterable[str]) -> Optional[str]:
    """Return the best matching sheet name, or ``None`` if nothing matches."""
    names = list(sheet_names)
    exact_priority = ["装箱单", "Packing List", "PACKING LIST", "packing list"]
    for target in exact_priority:
        for n in names:
            if _normalize_label(n) == _normalize_label(target):
                return n
    for n in names:
        lower = str(n).lower()
        if "装箱" in n or "packing" in lower:
            return n
    return None


def list_candidate_sheets(sheet_names: Iterable[str]) -> list[str]:
    """Return all sheets that look like packing-list candidates."""
    candidates: list[str] = []
    for n in sheet_names:
        if "装箱" in n or "packing" in str(n).lower() or "list" in str(n).lower():
            candidates.append(n)
    return candidates


# --- Row helpers ------------------------------------------------------------


def _row_values(ws: Worksheet, merged: _MergedIndex, row: int) -> list[str]:
    """Return cleaned values for a row honoring merged-cell origins.

    Non-origin cells inside a merged range return the empty string so that
    downstream logic does not see the same label repeated across the row.
    """
    values: list[str] = []
    for col in range(1, ws.max_column + 1):
        origin_row, origin_col = merged.origin(row, col)
        if (origin_row, origin_col) != (row, col):
            values.append("")
            continue
        raw = ws.cell(row=row, column=col).value
        values.append(_clean_value(raw))
    return values


def _row_is_empty(values: list[str]) -> bool:
    return not any(v.strip() for v in values)


# --- Label -> value lookup for the summary block ---------------------------

_HEADER_ALIASES: dict[str, tuple[str, ...]] = {
    "contract_no": ("contract no", "contract no.", "contract number"),
    "project_no": ("project no", "project no.", "project number"),
    "manufacturing_no": (
        "manufacturing no",
        "manufacturing no.",
        "manuf no",
        "manuf no.",
        "manufacture no",
        "equipment no",
        "equipment no.",
    ),
    "elevator_model": ("elevator model", "model", "elevator type"),
    "floors_stops_doors": (
        "floors/stops/doors",
        "floors stops doors",
        "f/s/d",
        "floors / stops / doors",
    ),
    "car_inside_size": ("car inside size", "car inside size cw x cd x ch", "car inside"),
    "car_entrance_size": ("car entrance size", "car entrance"),
    "remarks": ("remarks", "remark", "note", "notes"),
}


def _match_field(label: str) -> Optional[str]:
    """Map a raw label to a canonical field key."""
    norm = _normalize_label(label)
    if not norm:
        return None
    # Some cells fold multi-line labels; keep only the first meaningful line.
    first_line = norm.split(" ")[0]  # noqa: F841 - kept for future logic
    for key, aliases in _HEADER_ALIASES.items():
        for alias in aliases:
            if norm == alias:
                return key
        # Substring match for merged labels like "car inside size cw x cd x ch".
        for alias in aliases:
            if alias in norm and len(alias) >= 6:
                return key
    return None


def _extract_value_after_label(
    ws: Worksheet,
    merged: _MergedIndex,
    row: int,
    col: int,
    label_text: str,
) -> str:
    """Return the value cell corresponding to a label.

    Handles three layouts:
    - label and value share the same cell (e.g. ``"CONTRACT NO.: XYZ"``)
    - value is the immediate right-hand cell (possibly through merge)
    - value is one or two cells further right
    """
    # Case 1: inline value ("Contract No.: XYZ"). Ignore if the right-hand
    # side is itself just another label alias.
    if ":" in label_text or "：" in label_text:
        parts = re.split(r"[:：]", label_text, maxsplit=1)
        if len(parts) == 2:
            right = parts[1].strip()
            if right and not _match_field(right):
                return right
    # Case 2/3: scan the right-hand cells until a non-empty one is found.
    label_origin = merged.origin(row, col)
    seen_origins: set[tuple[int, int]] = {label_origin}
    for offset in range(1, 8):
        target_col = col + offset
        if target_col > ws.max_column:
            break
        origin = merged.origin(row, target_col)
        if origin in seen_origins:
            continue  # still inside the label's merged range or already visited
        seen_origins.add(origin)
        raw = ws.cell(row=origin[0], column=origin[1]).value
        cleaned = _clean_value(raw)
        if not cleaned:
            continue
        # Skip cells that are themselves labels (avoid consuming next field).
        if _match_field(cleaned):
            break
        return cleaned
    return ""


# --- Item-table header detection -------------------------------------------

_ITEM_HEADERS = {
    "no": {"no", "no.", "s/n", "sn", "item", "序号"},
    "code": {"code", "material code", "part code", "编码", "编号"},
    "description": {"description", "name", "item name", "product", "名称", "描述"},
    "specification": {"specification", "spec", "model", "规格"},
    "qty": {"qty", "quantity", "数量"},
    "unit": {"unit", "单位"},
    "remarks": {"remarks", "remark", "note", "notes", "备注"},
}


def _detect_header_columns(values: list[str]) -> Optional[dict[str, int]]:
    """Return a mapping of item-field -> column index for a header row."""
    mapping: dict[str, int] = {}
    for idx, raw in enumerate(values):
        norm = _normalize_label(raw)
        if not norm:
            continue
        for field, aliases in _ITEM_HEADERS.items():
            if norm in aliases and field not in mapping:
                mapping[field] = idx
                break
    if {"no", "description", "qty"}.issubset(mapping.keys()):
        return mapping
    return None


# --- Package-block detection -----------------------------------------------


def _is_signature_row(text: str) -> bool:
    norm = _normalize_label(text)
    return any(
        marker in norm
        for marker in (
            "prepared by",
            "checked by",
            "approved by",
            "inspected by",
            "装箱员",
            "装箱主管",
        )
    )


def _row_has_label(values: list[str], target: str) -> bool:
    target_norm = _normalize_label(target)
    return any(_normalize_label(v) == target_norm for v in values)


def _find_label_value(values: list[str], target_key: str) -> str:
    """Find a value inside a row given a canonical key from _HEADER_ALIASES."""
    aliases = _HEADER_ALIASES[target_key]
    for idx, val in enumerate(values):
        norm = _normalize_label(val)
        if norm in aliases or any(a in norm for a in aliases if len(a) >= 6):
            # Value is the next non-empty, non-label cell.
            for j in range(idx + 1, len(values)):
                candidate = values[j].strip()
                if not candidate:
                    continue
                if _match_field(candidate) and _match_field(candidate) != target_key:
                    break
                return candidate
    return ""


def _find_package_no(values: list[str]) -> tuple[str, str]:
    """Return (package_no, status) parsed from a header row like ``Project No.``.

    In the sample file this row contains: ``Project No. | Wonder ...``,
    empty cells, ``Package No.``, empty, ``12-1``, ``Status``, ``Wooden Case``.
    """
    package_no = ""
    status = ""
    for idx, val in enumerate(values):
        norm = _normalize_label(val)
        if norm in {"package no", "package no.", "package number"} and not package_no:
            for j in range(idx + 1, len(values)):
                if values[j].strip():
                    if _normalize_label(values[j]) in {"status", "packing status"}:
                        break
                    package_no = values[j].strip()
                    break
        if norm in {"status", "packing status"} and not status:
            for j in range(idx + 1, len(values)):
                if values[j].strip():
                    status = values[j].strip()
                    break
    return package_no, status


# --- Top-level document parsing --------------------------------------------


def _parse_summary(
    ws: Worksheet, merged: _MergedIndex, doc: PackingDocument, stop_row: int
) -> None:
    """Fill top-level fields (contract, model, sizes, remarks) from rows 1..stop_row."""
    for row in range(1, stop_row):
        for col in range(1, ws.max_column + 1):
            origin_row, origin_col = merged.origin(row, col)
            if (origin_row, origin_col) != (row, col):
                continue  # only scan origin cells
            raw = _clean_value(ws.cell(row=row, column=col).value)
            if not raw:
                continue
            key = _match_field(raw)
            if not key:
                continue
            value = _extract_value_after_label(ws, merged, row, col, raw)
            if not value:
                continue
            current = getattr(doc, key, None)
            if not current:
                setattr(doc, key, value)


def _parse_item_row(values: list[str], columns: dict[str, int]) -> PackingItem:
    def get(field: str) -> str:
        idx = columns.get(field)
        if idx is None:
            return ""
        return values[idx].strip() if idx < len(values) else ""

    return PackingItem(
        no=get("no"),
        code=get("code"),
        description=get("description"),
        specification=get("specification"),
        qty=get("qty"),
        unit=get("unit"),
        remarks=get("remarks"),
    )


def _item_is_meaningful(item: PackingItem) -> bool:
    """Return True if the row deserves to be kept as a packing item.

    A row is considered meaningful either when it carries item data
    (description/code/qty/spec/remarks) **or** when the ``No.`` column has a
    positive integer sequence number.  The latter preserves rows the
    supplier deliberately left blank as reserved line items.
    """
    if item.description or item.code or item.qty or item.specification or item.remarks:
        return True
    no = item.no.strip()
    if not no:
        return False
    # Accept plain integer sequence numbers ("11", "12"); reject stray text.
    return no.isdigit()


def _parse_packages(ws: Worksheet, merged: _MergedIndex) -> list[Package]:
    """Walk the sheet and collect every package block."""
    packages: list[Package] = []
    current: Optional[Package] = None
    columns: Optional[dict[str, int]] = None
    consecutive_blank = 0
    last_seen_item_row: Optional[list[str]] = None  # noqa: F841 - reserved
    prev_item: Optional[PackingItem] = None

    def flush_current() -> None:
        nonlocal current
        if current is not None and current.items:
            packages.append(current)
        current = None

    row = 1
    while row <= ws.max_row:
        values = _row_values(ws, merged, row)

        if _row_is_empty(values):
            consecutive_blank += 1
            if consecutive_blank >= 4 and current is not None:
                # A large gap ends the current package.
                flush_current()
                columns = None
                consecutive_blank = 0
            row += 1
            continue
        consecutive_blank = 0

        # Detect a new PACKING LIST title -> potential new package.
        first_non_empty = next((v for v in values if v.strip()), "")
        if _normalize_label(first_non_empty) == "packing list":
            # Look ahead: this is only a package title if a "Package No." row
            # appears within a few rows.
            look_ahead_range = range(row + 1, min(row + 6, ws.max_row + 1))
            for la in look_ahead_range:
                la_values = _row_values(ws, merged, la)
                if any(_normalize_label(v) in {"package no", "package no.", "package number"} for v in la_values):
                    flush_current()
                    columns = None
                    current = Package()
                    row += 1
                    break
            else:
                row += 1
            continue

        # Skip signature / remarks-only markers (they end the item block).
        if _is_signature_row(first_non_empty):
            columns = None
            row += 1
            continue

        if current is not None and columns is None:
            # We are inside a package header block; try to gather metadata.
            contract = _find_label_value(values, "contract_no")
            if contract and not current.contract_no:
                current.contract_no = contract
            model = _find_label_value(values, "elevator_model")
            if model and not current.elevator_model:
                current.elevator_model = model
            project = _find_label_value(values, "project_no")
            if project and not current.project_no:
                current.project_no = project
            manuf = _find_label_value(values, "manufacturing_no")
            if manuf and not current.manufacturing_no:
                current.manufacturing_no = manuf
            pkg_no, status = _find_package_no(values)
            if pkg_no and not current.package_no:
                current.package_no = pkg_no
            if status and not current.status:
                current.status = status
            # Package description is the value paired with the "Description"
            # label on the third header row.
            for idx, val in enumerate(values):
                if _normalize_label(val) == "description" and idx + 1 < len(values):
                    for j in range(idx + 1, len(values)):
                        if values[j].strip():
                            if not current.description:
                                current.description = values[j].strip()
                            break

            header_cols = _detect_header_columns(values)
            if header_cols:
                columns = header_cols
            row += 1
            continue

        if current is not None and columns is not None:
            # Item row (or Remarks marker that ends the section).
            if _normalize_label(first_non_empty) == "remarks":
                # Collect remark text from cells to the right on this row.
                remark_text = " ".join(
                    v.strip()
                    for v in values
                    if v.strip() and _normalize_label(v) != "remarks"
                )
                if remark_text:
                    current.remarks = remark_text
                columns = None
                row += 1
                continue
            item = _parse_item_row(values, columns)
            if _item_is_meaningful(item):
                current.items.append(item)
                prev_item = item  # noqa: F841
        row += 1

    flush_current()
    return packages


# --- Public API -------------------------------------------------------------


def _disambiguate_package_numbers(packages: list[Package]) -> None:
    """当同一个 package_no 出现多次时，按顺序改成 ``N-A``, ``N-B`` ...

    仅在真的出现重复时才追加后缀；单独出现的编号保持原样。
    """
    counts: dict[str, int] = {}
    for pkg in packages:
        key = (pkg.package_no or "").strip()
        if not key:
            continue
        counts[key] = counts.get(key, 0) + 1

    seen: dict[str, int] = {}
    for pkg in packages:
        key = (pkg.package_no or "").strip()
        if not key or counts.get(key, 0) <= 1:
            continue
        idx = seen.get(key, 0)
        suffix = chr(ord("A") + idx)  # A, B, C, ...
        pkg.package_no = f"{key}-{suffix}"
        seen[key] = idx + 1


class ExcelParseError(Exception):
    """Raised when parsing fails in a way meaningful to the end-user."""


def parse_workbook(path: Path, sheet_name: Optional[str] = None) -> PackingDocument:
    """Parse an .xlsx file and return a :class:`PackingDocument`.

    ``sheet_name`` may be ``None`` in which case the parser guesses the
    correct sheet using :func:`find_packing_sheet`.
    """
    try:
        wb = load_workbook(filename=str(path), data_only=True, read_only=False)
    except Exception as exc:  # openpyxl raises many types
        logger.exception("openpyxl failed to open workbook")
        raise ExcelParseError("The workbook is encrypted or damaged") from exc

    chosen = sheet_name or find_packing_sheet(wb.sheetnames)
    if not chosen or chosen not in wb.sheetnames:
        raise ExcelParseError("No packing list worksheet found")

    ws = wb[chosen]
    merged = _MergedIndex(ws)

    doc = PackingDocument(sheet_name=chosen)

    # Find the first "PACKING LIST" row that has a Package No. shortly after.
    first_package_row = ws.max_row + 1
    for row in range(1, ws.max_row + 1):
        values = _row_values(ws, merged, row)
        first_non_empty = next((v for v in values if v.strip()), "")
        if _normalize_label(first_non_empty) == "packing list":
            for la in range(row + 1, min(row + 6, ws.max_row + 1)):
                la_values = _row_values(ws, merged, la)
                if any(
                    _normalize_label(v) in {"package no", "package no.", "package number"}
                    for v in la_values
                ):
                    first_package_row = row
                    break
            if first_package_row != ws.max_row + 1:
                break

    _parse_summary(ws, merged, doc, stop_row=first_package_row)

    doc.packages = _parse_packages(ws, merged)

    if not doc.packages:
        raise ExcelParseError("No package information found")

    # 对重复的 package_no 追加 -A / -B / -C 后缀，保留出现顺序。
    _disambiguate_package_numbers(doc.packages)

    # Fill missing package metadata from the document-level values, and
    # backfill document-level values from the first package when the header
    # summary block did not carry them.
    for pkg in doc.packages:
        if not pkg.contract_no:
            pkg.contract_no = doc.contract_no
        if not pkg.project_no:
            pkg.project_no = doc.project_no
        if not pkg.manufacturing_no:
            pkg.manufacturing_no = doc.manufacturing_no
        if not pkg.elevator_model:
            pkg.elevator_model = doc.elevator_model

    if doc.packages:
        first = doc.packages[0]
        if not doc.contract_no and first.contract_no:
            doc.contract_no = first.contract_no
        if not doc.project_no and first.project_no:
            doc.project_no = first.project_no
        if not doc.manufacturing_no and first.manufacturing_no:
            doc.manufacturing_no = first.manufacturing_no
        if not doc.elevator_model and first.elevator_model:
            doc.elevator_model = first.elevator_model
        # Second pass to propagate the newly-known values back into packages.
        for pkg in doc.packages:
            if not pkg.project_no and doc.project_no:
                pkg.project_no = doc.project_no

    return doc


def list_sheets(path: Path) -> list[str]:
    """Return the list of sheet names in a workbook."""
    try:
        wb = load_workbook(filename=str(path), data_only=True, read_only=True)
    except Exception as exc:
        raise ExcelParseError("The workbook is encrypted or damaged") from exc
    return list(wb.sheetnames)
