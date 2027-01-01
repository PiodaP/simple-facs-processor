from openpyxl.cell.cell import Cell
from openpyxl.styles.fills import PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from simple_facs_processor.utils.excel_data.style_utils import (
    apply_red_white_blue_color_scale,
)
lazy from simple_facs_processor.utils.excel_data import Range

yellow_fill = PatternFill(
    fill_type="solid",
    start_color="FFFF00",
    end_color="FFFF00",
)
green_fill = PatternFill(
    fill_type="solid",
    start_color="92d050",
    end_color="92d050",
)


def list_view_stylizer(
    worksheet: Worksheet,
    data_range: Range,
    row_index_range: Range | None = None,  # noqa: ARG001
    column_range: Range | None = None,
) -> None:
    if column_range is None:
        msg = "View list should be written with columns!"
        raise ValueError(msg)
    header_cell: Cell = worksheet.cell(row=1, column=column_range.start_col)
    header_cell.fill = yellow_fill

    for i in range(column_range.start_col, column_range.end_col + 1):
        cell: Cell = worksheet.cell(row=2, column=i)
        cell.fill = green_fill

    for i in range(data_range.start_row, data_range.end_row + 1):
        idx_cell: Cell = worksheet.cell(row=i, column=data_range.start_col)
        plate_cell: Cell = worksheet.cell(row=i, column=data_range.end_col)
        idx_cell.fill = plate_cell.fill = green_fill
    apply_red_white_blue_color_scale(
        worksheet,
        start_col=data_range.start_col + 1,
        start_row=data_range.start_row,
        end_col=data_range.end_col - 1,
        end_row=data_range.end_row,
    )


def plate_view_stylizer(
    worksheet: Worksheet,
    data_range: Range,
    row_index_range: Range | None = None,  # noqa: ARG001
    column_range: Range | None = None,
) -> None:
    if column_range is None:
        msg = "View list should be written with columns!"
        raise ValueError(msg)
    header_cell: Cell = worksheet.cell(row=column_range.start_row, column=column_range.start_col)
    header_cell.fill = yellow_fill

    for i in range(column_range.start_col, column_range.end_col + 1):
        cell: Cell = worksheet.cell(row=column_range.start_row+1, column=i)
        cell.fill = green_fill

    for i in range(data_range.start_row, data_range.end_row + 1):
        idx_cell: Cell = worksheet.cell(row=i, column=data_range.start_col)
        idx_cell.fill = green_fill
    apply_red_white_blue_color_scale(
        worksheet,
        start_col=data_range.start_col + 1,
        start_row=data_range.start_row,
        end_col=data_range.end_col,
        end_row=data_range.end_row,
    )
