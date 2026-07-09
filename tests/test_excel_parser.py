"""End-to-end tests for the Excel parser using the sample workbook."""
from __future__ import annotations

from pathlib import Path

import pytest

from app.services.excel_parser import (
    ExcelParseError,
    find_packing_sheet,
    list_sheets,
    parse_workbook,
)

FIXTURE = Path(__file__).parent / "fixtures" / "sample.xlsx"


@pytest.fixture(scope="module")
def doc():
    return parse_workbook(FIXTURE)


def test_sample_fixture_exists() -> None:
    assert FIXTURE.exists(), "Sample fixture is missing"


def test_find_packing_sheet_prefers_chinese_label():
    sheets = list_sheets(FIXTURE)
    assert find_packing_sheet(sheets) == "装箱单"


def test_manufacturing_no(doc) -> None:
    assert doc.manufacturing_no == "XFJ2026-1016"


def test_contract_no(doc) -> None:
    assert doc.contract_no == "OL26-05-245H"


def test_elevator_model(doc) -> None:
    assert doc.elevator_model == "TKJW630-1.0-VVVF"


def test_project_no(doc) -> None:
    assert "Wonder lifts" in doc.project_no


def test_car_sizes(doc) -> None:
    assert doc.car_inside_size == "1150X1250X2200"
    assert doc.car_entrance_size == "700X2000"


def test_floors_stops_doors(doc) -> None:
    assert doc.floors_stops_doors == "3F/3S/3D"


def test_package_count_is_13(doc) -> None:
    assert doc.package_count == 13


def test_package_12_1_has_two_items(doc) -> None:
    pkgs = [p for p in doc.packages if p.package_no == "12-1"]
    assert len(pkgs) == 1
    assert len(pkgs[0].items) == 2


def test_package_12_2_has_twelve_items(doc) -> None:
    pkgs = [p for p in doc.packages if p.package_no == "12-2"]
    assert len(pkgs) == 1
    assert len(pkgs[0].items) == 12


def test_package_12_3_split_across_two_blocks(doc) -> None:
    pkgs = [p for p in doc.packages if p.package_no in ("12-3-A", "12-3-B")]
    assert len(pkgs) == 2, "Sample sheet stores 12-3 across two continuation blocks"
    assert [p.package_no for p in pkgs] == ["12-3-A", "12-3-B"]


def test_all_packages_have_headers(doc) -> None:
    for pkg in doc.packages:
        assert pkg.manufacturing_no == "XFJ2026-1016"
        assert pkg.contract_no == "OL26-05-245H"
        assert pkg.elevator_model == "TKJW630-1.0-VVVF"


def test_no_item_row_contains_none_strings(doc) -> None:
    for pkg in doc.packages:
        for it in pkg.items:
            for field in (it.no, it.code, it.description, it.specification, it.qty, it.unit, it.remarks):
                assert "None" not in field
                assert "nan" not in field


def test_missing_sheet_raises() -> None:
    fake = Path(__file__).parent / "fixtures" / "sample.xlsx"
    with pytest.raises(ExcelParseError):
        parse_workbook(fake, sheet_name="__does_not_exist__")


def test_original_file_not_modified() -> None:
    """The parser opens the workbook read-only-ish; the file mtime and size must be unchanged."""
    stat_before = FIXTURE.stat()
    parse_workbook(FIXTURE)
    stat_after = FIXTURE.stat()
    assert stat_before.st_size == stat_after.st_size
    assert stat_before.st_mtime == stat_after.st_mtime
