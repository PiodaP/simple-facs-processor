"""Workbook-level container coordinating sheets and saving to an .xlsx file."""

from pathlib import Path
from typing import TYPE_CHECKING

from openpyxl.workbook.workbook import Workbook

if TYPE_CHECKING:
    from simple_facs_processor.utils.excel_data.sheet import ExcelDataSheet


class ExcelDataWorkbook:
    """
    Planned Excel workbook holding ordered ``ExcelDataSheet`` instances.

    Workbook-level ``include_row_index``, ``include_columns``, and
    ``merge_index`` options act as defaults when lower levels leave them ``None``.
    """

    def __init__(
        self,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
        merge_index: bool | None = None,
    ) -> None:
        self._sheets: list[ExcelDataSheet] = []
        self._sheet_names: set[str] = set()
        self._sheet_index: set[int] = set()
        self.include_row_index = include_row_index
        self.include_columns = include_columns
        self.merge_index = merge_index

    def register_sheet(self, sheet: ExcelDataSheet) -> None:
        """Register *sheet*, rejecting duplicate sheet names or explicit indices."""
        if sheet.sheet_name in self._sheet_names:
            msg = f"Sheet {sheet.sheet_name} was already registered."
            raise ValueError(msg)
        if sheet.sheet_index in self._sheet_index:
            occupied = next(
                s for s in self._sheets if s.sheet_index == sheet.sheet_index
            )
            msg = (
                f"Sheet {sheet.sheet_name} tries to register at index of "
                f"{sheet.sheet_index}, but position was already occupied by "
                f"{occupied.sheet_name}."
            )
            raise ValueError(msg)
        self._sheets.append(sheet)
        self._sheet_names.add(sheet.sheet_name)
        if sheet.sheet_index is not None:
            self._sheet_index.add(sheet.sheet_index)

    def save(self, save_path: str | Path) -> None:
        """Write all registered sheets in index order and save to *save_path*."""
        wb = Workbook()
        sorted_sheets = sorted(
            self._sheets,
            key=lambda s: (
                s.sheet_index is None,
                s.sheet_index if s.sheet_index is not None else 0,
            ),
        )
        path = Path(save_path)
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            if sorted_sheets and wb.active is not None:
                wb.remove(wb.active)
            for sheet in sorted_sheets:
                sheet.write(
                    wb,
                    include_row_index=self.include_row_index,
                    include_columns=self.include_columns,
                    merge_index=self.merge_index,
                )
            wb.save(path)
        finally:
            wb.close()
