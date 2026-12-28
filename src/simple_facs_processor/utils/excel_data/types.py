"""Core types, protocols, warnings, and default cell style for Excel export."""

from typing import NamedTuple, Protocol

from openpyxl.cell.cell import Cell
from openpyxl.styles.borders import Border, Side
from openpyxl.worksheet.worksheet import Worksheet

RangedDataIndex = tuple[str | None, ...] | str | None

_THIN_BLACK_SIDE = Side(style="thin", color="000000")
_DEFAULT_THIN_BORDER = Border(
    left=_THIN_BLACK_SIDE,
    right=_THIN_BLACK_SIDE,
    top=_THIN_BLACK_SIDE,
    bottom=_THIN_BLACK_SIDE,
)


class RangedDataOverlappingWarning(UserWarning):
    """Warning emitted when a registered range overlaps previously occupied cells."""


class Range(NamedTuple):
    """Inclusive 1-based rectangular cell range on a worksheet."""

    start_row: int
    end_row: int
    start_col: int
    end_col: int


class CustomWorksheetModificationCallable(Protocol):
    """Callback invoked on a worksheet after a patch is written and cell-styled."""

    def __call__(
        self,
        worksheet: Worksheet,
        data_range: Range,
        row_index_range: Range | None = None,
        column_range: Range | None = None,
        /,
    ) -> None: ...


class SheetModificationCallable(Protocol):
    """Sheet-wide callback invoked once after all patch values are written."""

    def __call__(self, worksheet: Worksheet, /) -> None: ...


class DefaultCellStylizer(Protocol):
    """Callback that applies styling directly to an individual worksheet cell."""

    def __call__(self, cell: Cell, /) -> None: ...


def default_cell_style(cell: Cell) -> None:
    """Apply a thin black border to all four sides of a cell."""
    cell.border = _DEFAULT_THIN_BORDER
