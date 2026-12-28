"""Tests for ``ExcelDataSheet`` validation, overlaps, and styling hierarchy."""

from __future__ import annotations

from typing import TYPE_CHECKING

import pytest
from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side

from simple_facs_processor.utils.excel_data import (
    ExcelDataSheet,
    Range,
    RangedDataOverlappingWarning,
    RangedWorksheetData,
)

if TYPE_CHECKING:
    from openpyxl.cell.cell import Cell
    from openpyxl.worksheet.worksheet import Worksheet


@pytest.mark.parametrize(
    "bad_name",
    [
        "",
        "a" * 32,
        "bad:name",
        "bad\\name",
        "bad/name",
        "bad?name",
        "bad*name",
        "bad[name]",
        "'leading",
        "trailing'",
    ],
)
def test_excel_data_sheet_rejects_invalid_sheet_names(bad_name: str) -> None:
    with pytest.raises(ValueError, match="sheet name"):
        ExcelDataSheet(bad_name)


def test_excel_data_sheet_rejects_negative_sheet_index() -> None:
    with pytest.raises(ValueError, match="non-negative"):
        ExcelDataSheet("Valid", -1)


def test_excel_data_sheet_overlap_warning_and_error() -> None:
    sheet = ExcelDataSheet("overlap", 0)
    rd1 = RangedWorksheetData(start_row=1, start_col=1, data=((1, 2), (3, 4)))
    rd2 = RangedWorksheetData(start_row=2, start_col=2, data=((5, 6),))

    sheet.register_range(rd1)

    with pytest.raises(ValueError, match="Overlapping data range"):
        sheet.register_range(rd2, raise_if_overlapping=True)

    with pytest.warns(RangedDataOverlappingWarning):
        sheet.register_range(rd2, warning_if_overlapping=True)


def test_excel_data_sheet_multiple_patches_and_existing_sheet_reuse() -> None:
    wb = Workbook()
    existing = wb.active
    assert existing is not None
    existing.title = "Report"
    existing["A1"] = "KeepMe"

    sheet = ExcelDataSheet("Report", 0)
    sheet.register_range(
        RangedWorksheetData(
            start_row=3,
            start_col=1,
            data=((1, 2),),
            columns=("x", "y"),
        )
    )
    sheet.register_range(
        RangedWorksheetData(
            start_row=3,
            start_col=5,
            data=((10, 20),),
            columns=("p", "q"),
        )
    )

    ws = sheet.write(wb)
    assert ws is existing
    assert ws["A1"].value == "KeepMe"
    assert ws["A3"].value == "x"
    assert ws["B4"].value == 2
    assert ws["E3"].value == "p"
    assert ws["F4"].value == 20


def test_styling_hierarchy_sheet_called_once_before_ranged_and_custom() -> None:
    execution_order: list[str] = []

    def sheet_mod(ws: Worksheet) -> None:
        execution_order.append("sheet")
        red = Side(style="medium", color="FF0000")
        for row in ws.iter_rows():
            for cell in row:
                cell.font = Font(name="SheetFont")
                cell.fill = PatternFill("solid", fgColor="EEEEEE")
                cell.border = Border(left=red, right=red, top=red, bottom=red)

    def ranged_data_stylizer(cell: Cell) -> None:
        execution_order.append(f"ranged_data:{cell.coordinate}")
        cell.font = Font(name="RangedDataFont")

    def ranged_col_stylizer(cell: Cell) -> None:
        execution_order.append(f"ranged_col:{cell.coordinate}")
        blue = Side(style="thick", color="0000FF")
        cell.border = Border(left=blue, right=blue, top=blue, bottom=blue)

    def custom_mod(
        ws: Worksheet,
        data_range: Range,
        row_index_range: Range | None = None,
        column_range: Range | None = None,
    ) -> None:
        _ = (row_index_range, column_range)
        execution_order.append(f"custom:{data_range.start_row}")
        ws.cell(row=data_range.start_row, column=data_range.start_col).font = Font(
            name="CustomFinalFont"
        )

    rd1 = RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((10, 20),),
        columns=(("Top", "c1"), ("Top", "c2")),
        row_index=("r1",),
    )
    rd1.set_default_data_cell_stylizer(ranged_data_stylizer)
    rd1.set_default_column_cell_stylizer(ranged_col_stylizer)
    rd1.set_default_row_index_cell_stylizer(None)
    rd1.add_modification_func(custom_mod)

    rd2 = RangedWorksheetData(start_row=6, start_col=1, data=((30,),))
    rd2.set_default_data_cell_stylizer(None)

    sheet = ExcelDataSheet("hierarchy", 0, modification_callable=sheet_mod)
    sheet.register_range(rd1)
    sheet.register_range(rd2)

    wb = Workbook()
    ws = sheet.write(wb)

    assert execution_order.count("sheet") == 1
    assert execution_order[0] == "sheet"
    assert execution_order[-1] == "custom:3"

    assert ws["B3"].fill.fgColor.rgb == "00EEEEEE"
    assert ws["B3"].font.name == "CustomFinalFont"
    assert ws["C3"].fill.fgColor.rgb == "00EEEEEE"
    assert ws["C3"].font.name == "RangedDataFont"

    assert ws["B1"].font.name == "SheetFont"
    assert ws["B1"].fill.fgColor.rgb == "00EEEEEE"
    assert ws["B1"].border.left.color.rgb == "000000FF"
    assert ws["C1"].border.right.color.rgb == "000000FF"
    assert ws["C1"].border.left.style is None

    assert ws["A3"].font.name == "SheetFont"
    assert ws["A3"].border.left.color.rgb == "00FF0000"

    assert ws["A6"].value == 30
    assert ws["A6"].font.name == "SheetFont"
    assert ws["A6"].border.left.color.rgb == "00FF0000"
