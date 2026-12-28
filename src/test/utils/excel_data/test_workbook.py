"""Tests for ``ExcelDataWorkbook`` registration, precedence, and saving."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, cast

import pytest
from openpyxl import load_workbook

from simple_facs_processor.utils.excel_data import (
    ExcelDataSheet,
    ExcelDataWorkbook,
    RangedWorksheetData,
)

if TYPE_CHECKING:
    from collections.abc import Iterable
    from pathlib import Path

    from openpyxl.worksheet.worksheet import Worksheet


def _merged_ranges(ws: Worksheet) -> set[str]:
    ranges = cast("Iterable[Any]", ws.merged_cells.ranges)
    return {str(cell_range) for cell_range in ranges}


def test_excel_workbook_rejects_duplicate_sheet_name_and_index() -> None:
    wb = ExcelDataWorkbook()
    wb.register_sheet(ExcelDataSheet("Summary", 0))

    with pytest.raises(ValueError, match="already registered"):
        wb.register_sheet(ExcelDataSheet("Summary", 1))

    with pytest.raises(ValueError, match="already occupied"):
        wb.register_sheet(ExcelDataSheet("Details", 0))


def test_excel_workbook_allows_multiple_unindexed_sheets() -> None:
    wb = ExcelDataWorkbook()
    wb.register_sheet(ExcelDataSheet("First", None))
    wb.register_sheet(ExcelDataSheet("Second", None))


def test_three_level_option_precedence_lower_always_wins(tmp_path: Path) -> None:
    excel_wb = ExcelDataWorkbook(
        include_columns=False,
        include_row_index=False,
        merge_index=False,
    )

    s_inherit = ExcelDataSheet("InheritWB", 0)
    s_inherit.register_range(
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((10, 20),),
            columns=(("G", "a"), ("G", "b")),
            row_index=("r1",),
        )
    )

    s_override = ExcelDataSheet("SheetOverrides", 1, include_columns=True)
    s_override.register_range(
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2),),
            columns=(("G", "a"), ("G", "b")),
            row_index=("r1",),
        )
    )
    s_override.register_range(
        RangedWorksheetData(
            start_row=5,
            start_col=1,
            data=((3, 4),),
            columns=(("G", "a"), ("G", "b")),
            row_index=("r1",),
            write_with_row_index=True,
            merge_index=True,
        )
    )

    excel_wb.register_sheet(s_inherit)
    excel_wb.register_sheet(s_override)

    out_path = tmp_path / "precedence.xlsx"
    excel_wb.save(out_path)

    loaded = load_workbook(out_path)
    try:
        ws1 = loaded["InheritWB"]
        assert ws1["A1"].value == 10
        assert ws1["B1"].value == 20
        assert _merged_ranges(ws1) == set()

        ws2 = loaded["SheetOverrides"]
        assert ws2["A1"].value == "G"
        assert ws2["B1"].value == "G"
        assert ws2["A2"].value == "a"
        assert ws2["B2"].value == "b"
        assert ws2["A3"].value == 1
        assert ws2["B3"].value == 2
        assert "A1:B1" not in _merged_ranges(ws2)

        assert "B5:C5" in _merged_ranges(ws2)
        assert ws2["B5"].value == "G"
        assert ws2["A7"].value == "r1"
        assert ws2["B7"].value == 3
        assert ws2["C7"].value == 4
    finally:
        loaded.close()


def test_excel_workbook_save_writes_valid_xlsx_creates_parents_and_orders_sheets(
    tmp_path: Path,
) -> None:
    excel_wb = ExcelDataWorkbook()

    s_third = ExcelDataSheet("Third", 2)
    s_third.register_range(
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((3, 4),),
            columns=("c", "d"),
        )
    )
    s_first = ExcelDataSheet("First", 0)
    s_first.register_range(
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2),),
            columns=(("G", "a"), ("G", "b")),
        )
    )
    s_append = ExcelDataSheet("Append", None)
    s_append.register_range(
        RangedWorksheetData(start_row=1, start_col=1, data=((9,),))
    )

    excel_wb.register_sheet(s_third)
    excel_wb.register_sheet(s_first)
    excel_wb.register_sheet(s_append)

    out_path = tmp_path / "nested" / "dir" / "report.xlsx"
    excel_wb.save(str(out_path))

    loaded = load_workbook(out_path)
    try:
        assert loaded.sheetnames == ["First", "Third", "Append"]
        assert loaded["First"]["A1"].value == "G"
        assert loaded["First"]["A3"].value == 1
        assert _merged_ranges(loaded["First"]) == {"A1:B1"}
        assert loaded["Third"]["A2"].value == 3
        assert loaded["Append"]["A1"].value == 9
    finally:
        loaded.close()
