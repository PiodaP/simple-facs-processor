"""Sheet-level container planning and writing one or more data patches."""

import warnings
from typing import TYPE_CHECKING, cast

from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from simple_facs_processor.utils.excel_data.types import (
    RangedDataOverlappingWarning,
    SheetModificationCallable,
)
from simple_facs_processor.utils.excel_data.utils import validate_sheet_name

if TYPE_CHECKING:
    from simple_facs_processor.utils.excel_data.ranged_data import RangedWorksheetData


class ExcelDataSheet:
    """
    Planned Excel worksheet containing positioned ``RangedWorksheetData`` patches.

    Tracks cell occupancy to detect overlaps, runs an optional sheet-level
    modification callable once before per-patch styling, and delegates writing
    to each registered patch while letting lower-level options take precedence.
    """

    def __init__(  # noqa: PLR0913
        self,
        sheet_name: str,
        sheet_index: int | None = None,
        modification_callable: SheetModificationCallable | None = None,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
        merge_index: bool | None = None,
    ) -> None:
        validate_sheet_name(sheet_name)
        if sheet_index is not None and sheet_index < 0:
            msg = f"sheet_index must be non-negative, got {sheet_index}."
            raise ValueError(msg)
        self._occupied_cells: set[str] = set()
        self._sheet_name = sheet_name
        self._data_patches: list[RangedWorksheetData] = []
        self._sheet_index = sheet_index
        self._modification_callable = modification_callable
        self.include_row_index = include_row_index
        self.include_columns = include_columns
        self.merge_index = merge_index

    @property
    def sheet_name(self) -> str:
        """Excel worksheet title."""
        return self._sheet_name

    @property
    def sheet_index(self) -> int | None:
        """Optional 0-based position of this sheet in the workbook."""
        return self._sheet_index

    def register_range(
        self,
        data: RangedWorksheetData,
        *,
        raise_if_overlapping: bool = False,
        warning_if_overlapping: bool = True,
    ) -> None:
        """
        Register a ``RangedWorksheetData`` patch on this sheet.

        Checks against previously registered cells and raises or warns on
        overlap according to *raise_if_overlapping* and *warning_if_overlapping*.
        """
        effective = data.resolve_effective_data(
            include_row_index=self.include_row_index,
            include_columns=self.include_columns,
        )
        to_register = set(effective.occupied_cell_coords)
        occupied = self._occupied_cells.intersection(to_register)
        if occupied:
            if raise_if_overlapping:
                msg = f"Overlapping data range is being registered. {occupied}"
                raise ValueError(msg)
            if warning_if_overlapping:
                msg = (
                    "Overlapping data range is being registered, data in the "
                    f"range registered earlier will be overwritten. {occupied}"
                )
                warnings.warn(msg, RangedDataOverlappingWarning, stacklevel=2)
        self._occupied_cells.update(to_register)
        self._data_patches.append(data)

    def write(
        self,
        workbook: Workbook,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
        merge_index: bool | None = None,
    ) -> Worksheet:
        """
        Write all registered patches to *workbook* and return the worksheet.

        Styling order: sheet ``modification_callable`` (once) -> each patch's
        default cell stylizers -> each patch's custom modification callables.
        """
        resolved_row_index = (
            self.include_row_index
            if self.include_row_index is not None
            else include_row_index
        )
        resolved_columns = (
            self.include_columns
            if self.include_columns is not None
            else include_columns
        )
        resolved_merge = (
            self.merge_index if self.merge_index is not None else merge_index
        )

        ws = (
            workbook.create_sheet(self._sheet_name, self._sheet_index)
            if self._sheet_name not in workbook.sheetnames
            else workbook[self._sheet_name]
        )
        ws = cast("Worksheet", ws)

        written_patches = [
            patch.write_content(
                ws=ws,
                include_row_index=resolved_row_index,
                include_columns=resolved_columns,
                merge_index=resolved_merge,
            )
            for patch in self._data_patches
        ]

        if self._modification_callable is not None:
            self._modification_callable(ws)

        for written in written_patches:
            written.patch.apply_styles(ws, written)

        return ws
