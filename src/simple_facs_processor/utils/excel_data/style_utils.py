from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet


def apply_red_white_blue_color_scale(
    ws: Worksheet,
    start_col: int,
    start_row: int,
    end_col: int,
    end_row: int,
):
    """1-indexed col and row, apply red-white-blue color scale to the range in the worksheet."""
    rule = ColorScaleRule(
        start_type="min",
        start_color="F8696B",
        mid_type="percent",
        mid_value=50,
        mid_color="FFFFFF",
        end_type="max",
        end_color="5A8AC6",
    )
    ws.conditional_formatting.add(
        f"{get_column_letter(start_col)}{start_row}:{get_column_letter(end_col)}{end_row}",
        rule,
    )
