"""Patch-level model representing a positioned rectangular table on a worksheet."""

from typing import Any, Literal, NamedTuple

import pandas as pd
import polars as pl
from openpyxl.cell.cell import Cell
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict, Field, PrivateAttr, model_validator

from simple_facs_processor.utils.excel_data.types import (
    CustomWorksheetModificationCallable,
    DefaultCellStylizer,
    Range,
    RangedDataIndex,
    default_cell_style,
)
from simple_facs_processor.utils.excel_data.utils import (
    convert_pandas_index,
    get_index_depth,
    group_level_spans,
    is_default_pandas_range_index,
    is_pandas_dataframe,
    is_polars_dataframe,
    make_index_span,
    resolve_option,
    sanitize_cell_value,
    sync_merged_span_borders,
    unmerge_overlapping_cells,
    validate_index,
    write_merged_span,
)

_STYLIZER_ATTR_NAMES = frozenset(
    {
        "default_data_cell_stylizer",
        "default_column_cell_stylizer",
        "default_row_index_cell_stylizer",
    }
)


class WrittenPatch(NamedTuple):
    """Layout metadata returned by ``RangedWorksheetData.write_content`` for styling."""

    patch: RangedWorksheetData
    effective_data: RangedWorksheetData
    col_spans: list[Range]
    row_spans: list[Range]


class RangedWorksheetData(BaseModel):
    """
    Immutable 2D table patch with optional hierarchical column/row indexes.

    Handles coordinate calculation, index writing/merging, cell-level default
    stylizers, and custom worksheet modification callbacks.
    """

    model_config = ConfigDict(frozen=True, arbitrary_types_allowed=True)

    start_col: int = Field(ge=1)
    start_row: int = Field(ge=1)
    data: tuple[tuple[Any, ...], ...]
    columns: tuple[RangedDataIndex, ...] | None = None
    row_index: tuple[RangedDataIndex, ...] | None = None
    write_with_columns: bool | None = None
    write_with_row_index: bool | None = None
    merge_index: bool | None = None
    _custom_callables: list[CustomWorksheetModificationCallable] = PrivateAttr(
        default_factory=list
    )
    _default_data_cell_stylizer: DefaultCellStylizer | None = PrivateAttr(
        default_factory=lambda: default_cell_style
    )
    _default_column_cell_stylizer: DefaultCellStylizer | None = PrivateAttr(
        default_factory=lambda: default_cell_style
    )
    _default_row_index_cell_stylizer: DefaultCellStylizer | None = PrivateAttr(
        default_factory=lambda: default_cell_style
    )

    def __setattr__(self, name: str, value: Any) -> None:
        if name in _STYLIZER_ATTR_NAMES:
            object.__setattr__(self, name, value)
            return
        super().__setattr__(name, value)

    @classmethod
    def from_pandas(  # noqa: PLR0913
        cls,
        df: pd.DataFrame,
        *,
        start_row: int = 1,
        start_col: int = 1,
        write_with_columns: bool | None = None,
        write_with_row_index: bool | None = None,
        merge_index: bool | None = None,
    ) -> RangedWorksheetData:
        """Create a ``RangedWorksheetData`` patch from a pandas DataFrame."""
        row_index = (
            None
            if is_default_pandas_range_index(df.index)
            else convert_pandas_index(df.index)
        )
        return cls(
            start_row=start_row,
            start_col=start_col,
            data=tuple(df.itertuples(index=False, name=None)),
            columns=convert_pandas_index(df.columns),
            row_index=row_index,
            write_with_columns=write_with_columns,
            write_with_row_index=write_with_row_index,
            merge_index=merge_index,
        )

    @classmethod
    def from_polars(
        cls,
        df: pl.DataFrame,
        *,
        start_row: int = 1,
        start_col: int = 1,
        write_with_columns: bool | None = None,
        merge_index: bool | None = None,
    ) -> RangedWorksheetData:
        """Create a ``RangedWorksheetData`` patch from a polars DataFrame."""
        columns = tuple(str(col) for col in df.columns) if df.columns else None
        return cls(
            start_row=start_row,
            start_col=start_col,
            data=tuple(df.rows()),
            columns=columns,
            row_index=None,
            write_with_columns=write_with_columns,
            write_with_row_index=None,
            merge_index=merge_index,
        )

    @model_validator(mode="before")
    @classmethod
    def _coerce_dataframe_input(cls, values: Any) -> Any:
        if not isinstance(values, dict):
            return values

        raw_data = values.get("data")
        if is_pandas_dataframe(raw_data):
            updated = dict(values)
            updated["data"] = tuple(raw_data.itertuples(index=False, name=None))
            if "columns" not in updated:
                updated["columns"] = convert_pandas_index(raw_data.columns)
            if "row_index" not in updated and not is_default_pandas_range_index(
                raw_data.index
            ):
                updated["row_index"] = convert_pandas_index(raw_data.index)
            return updated

        if is_polars_dataframe(raw_data):
            updated = dict(values)
            updated["data"] = tuple(raw_data.rows())
            if "columns" not in updated:
                updated["columns"] = (
                    tuple(str(col) for col in raw_data.columns)
                    if raw_data.columns
                    else None
                )
            return updated

        return values

    @model_validator(mode="after")
    def _validate_dimensions(self) -> RangedWorksheetData:
        if self.data:
            expected_row_len = len(self.data[0])
            if any(len(row) != expected_row_len for row in self.data):
                msg = f"All rows in data must have the same length (expected {expected_row_len})."
                raise ValueError(msg)
            expected_col_index_len: int | None = expected_row_len
        else:
            expected_col_index_len = None

        validate_index(self.columns, expected_length=expected_col_index_len, side="col")
        validate_index(self.row_index, expected_length=len(self.data), side="row")
        return self

    @property
    def _columns_depth(self) -> int:
        return 0 if self.write_with_columns is False else get_index_depth(self.columns)

    @property
    def _row_index_depth(self) -> int:
        return (
            0 if self.write_with_row_index is False else get_index_depth(self.row_index)
        )

    @property
    def custom_callables(self) -> tuple[CustomWorksheetModificationCallable, ...]:
        """Registered custom modification callbacks (executed last)."""
        return tuple(self._custom_callables)

    @property
    def default_data_cell_stylizer(self) -> DefaultCellStylizer | None:
        """Per-cell stylizer applied to data cells (or ``None`` to skip)."""
        return self._default_data_cell_stylizer

    @default_data_cell_stylizer.setter
    def default_data_cell_stylizer(self, stylizer: DefaultCellStylizer | None) -> None:
        self._default_data_cell_stylizer = stylizer

    @property
    def default_column_cell_stylizer(self) -> DefaultCellStylizer | None:
        """Per-cell stylizer applied to column header cells (or ``None`` to skip)."""
        return self._default_column_cell_stylizer

    @default_column_cell_stylizer.setter
    def default_column_cell_stylizer(
        self,
        stylizer: DefaultCellStylizer | None,
    ) -> None:
        self._default_column_cell_stylizer = stylizer

    @property
    def default_row_index_cell_stylizer(self) -> DefaultCellStylizer | None:
        """Per-cell stylizer applied to row index cells (or ``None`` to skip)."""
        return self._default_row_index_cell_stylizer

    @default_row_index_cell_stylizer.setter
    def default_row_index_cell_stylizer(
        self,
        stylizer: DefaultCellStylizer | None,
    ) -> None:
        self._default_row_index_cell_stylizer = stylizer

    @property
    def occupied_cell_coords(self) -> tuple[str, ...]:
        """Excel cell coordinates (e.g. ``'B3'``) covered by this patch's bounding box."""
        return tuple(
            f"{get_column_letter(col)}{row}"
            for row in range(self.start_row, self.start_row + self.total_col_length)
            for col in range(self.start_col, self.start_col + self.total_row_length)
        )

    @property
    def total_col_length(self) -> int:
        """Total row count occupied, including column header levels."""
        return self.data_col_length + self._columns_depth

    @property
    def total_row_length(self) -> int:
        """Total column count occupied, including row index levels."""
        return self.data_row_length + self._row_index_depth

    @property
    def data_col_length(self) -> int:
        """Number of data rows (excluding column headers)."""
        return len(self.data)

    @property
    def data_row_length(self) -> int:
        """Number of data columns (excluding row index)."""
        if self.data:
            return len(self.data[0])
        if self.columns and self.write_with_columns is not False:
            return len(self.columns)
        return 0

    @property
    def start_row_index(self) -> int:
        """1-based index of the first occupied row."""
        return self.start_row

    @property
    def end_row_index(self) -> int:
        """1-based index of the last occupied row."""
        return self.start_row + self.total_col_length - 1

    @property
    def start_col_index(self) -> int:
        """1-based index of the first occupied column."""
        return self.start_col

    @property
    def end_col_index(self) -> int:
        """1-based index of the last occupied column."""
        return self.start_col + self.total_row_length - 1

    @property
    def shape(self) -> tuple[int, int]:
        """Data dimensions as ``(data_row_length, data_col_length)``."""
        return (self.data_row_length, self.data_col_length)

    @property
    def columns_range(self) -> Range | None:
        """Worksheet range occupied by column headers, or ``None`` if omitted."""
        if self.write_with_columns is False or not self.columns:
            return None
        start_col = self.start_col + self._row_index_depth
        return Range(
            start_row=self.start_row,
            end_row=self.start_row + self._columns_depth - 1,
            start_col=start_col,
            end_col=start_col + len(self.columns) - 1,
        )

    @property
    def row_index_range(self) -> Range | None:
        """Worksheet range occupied by the row index, or ``None`` if omitted."""
        if self.write_with_row_index is False or not self.row_index:
            return None
        start_row = self.start_row + self._columns_depth
        return Range(
            start_row=start_row,
            end_row=start_row + len(self.row_index) - 1,
            start_col=self.start_col,
            end_col=self.start_col + self._row_index_depth - 1,
        )

    @property
    def data_range(self) -> Range | None:
        """Worksheet range occupied by data cells, or ``None`` if data is empty."""
        if self.data_col_length == 0 or self.data_row_length == 0:
            return None
        start_row = self.start_row + self._columns_depth
        start_col = self.start_col + self._row_index_depth
        return Range(
            start_row=start_row,
            end_row=start_row + self.data_col_length - 1,
            start_col=start_col,
            end_col=start_col + self.data_row_length - 1,
        )

    def add_modification_func(self, func: CustomWorksheetModificationCallable) -> None:
        """Append a custom modification callback to run after cell stylizers."""
        self._custom_callables.append(func)

    def resolve_effective_data(
        self,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
    ) -> RangedWorksheetData:
        """Return a view with column/row-index flags resolved against higher defaults."""
        effective_columns = resolve_option(
            lower=self.write_with_columns,
            higher=include_columns,
        )
        effective_row_index = resolve_option(
            lower=self.write_with_row_index,
            higher=include_row_index,
        )
        if (
            effective_columns == self.write_with_columns
            and effective_row_index == self.write_with_row_index
        ):
            return self
        return self.model_copy(
            update={
                "write_with_columns": effective_columns,
                "write_with_row_index": effective_row_index,
            }
        )

    def write(
        self,
        ws: Worksheet,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
        merge_index: bool | None = None,
    ) -> None:
        """Write values, merge indexes, and apply cell/custom styles onto *ws*."""
        written = self.write_content(
            ws,
            include_row_index=include_row_index,
            include_columns=include_columns,
            merge_index=merge_index,
        )
        self.apply_styles(ws, written)

    def write_content(
        self,
        ws: Worksheet,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
        merge_index: bool | None = None,
    ) -> WrittenPatch:
        """Write index and data values (and index merges) without applying styles."""
        effective_data = self.resolve_effective_data(
            include_row_index=include_row_index,
            include_columns=include_columns,
        )
        effective_merge = resolve_option(lower=self.merge_index, higher=merge_index)

        for region in (
            effective_data.columns_range,
            effective_data.row_index_range,
            effective_data.data_range,
        ):
            if region is not None:
                unmerge_overlapping_cells(ws, region)

        col_spans = self._write_index(ws, effective_data, "col", merge_index=effective_merge)
        row_spans = self._write_index(ws, effective_data, "row", merge_index=effective_merge)
        if effective_data.data_range is not None:
            self._write_data_values(ws, effective_data.data_range, effective_data.data)

        return WrittenPatch(
            patch=self,
            effective_data=effective_data,
            col_spans=col_spans,
            row_spans=row_spans,
        )

    def apply_styles(self, ws: Worksheet, written: WrittenPatch) -> None:
        """Apply this patch's cell stylizers followed by its custom callables."""
        effective_data = written.effective_data
        data_range = effective_data.data_range

        self._apply_index_stylizer(ws, written.col_spans, self.default_column_cell_stylizer)
        self._apply_index_stylizer(ws, written.row_spans, self.default_row_index_cell_stylizer)

        if data_range is not None:
            self._apply_data_stylizer(ws, data_range, self.default_data_cell_stylizer)
            for modification_func in self.custom_callables:
                modification_func(
                    ws,
                    data_range,
                    effective_data.row_index_range,
                    effective_data.columns_range,
                )

    @staticmethod
    def _write_data_values(
        ws: Worksheet,
        data_range: Range,
        data: tuple[tuple[Any, ...], ...],
    ) -> None:
        for row_offset, row_values in enumerate(data):
            excel_row = data_range.start_row + row_offset
            for col_offset, value in enumerate(row_values):
                cell_value = sanitize_cell_value(value)
                col = data_range.start_col + col_offset
                try:
                    ws.cell(row=excel_row, column=col, value=cell_value)
                except ValueError:
                    ws.cell(row=excel_row, column=col, value=str(cell_value))

    @classmethod
    def _write_index(
        cls,
        ws: Worksheet,
        ranged_data: RangedWorksheetData,
        side: Literal["row", "col"],
        *,
        merge_index: bool = True,
    ) -> list[Range]:
        range_ = ranged_data.columns_range if side == "col" else ranged_data.row_index_range
        index = ranged_data.columns if side == "col" else ranged_data.row_index
        if range_ is None or not index:
            return []

        levels = [entry if isinstance(entry, tuple) else (entry,) for entry in index]
        if not merge_index:
            return cls._write_unmerged_index(ws, range_, levels, side)

        spans: list[Range] = []
        parent_spans = [(0, len(levels) - 1)]
        for level in range(len(levels[0])):
            grouped = group_level_spans(levels, level, parent_spans)
            for run_start, run_end, run_val in grouped:
                span = make_index_span(range_, side, level, run_start, run_end)
                write_merged_span(ws, span, run_val)
                spans.append(span)
            parent_spans = [(start, end) for start, end, _ in grouped]
        return spans

    @staticmethod
    def _write_unmerged_index(
        ws: Worksheet,
        range_: Range,
        levels: list[tuple[str | None, ...]],
        side: Literal["row", "col"],
    ) -> list[Range]:
        spans: list[Range] = []
        for idx, entry in enumerate(levels):
            for level, val in enumerate(entry):
                row = range_.start_row + (level if side == "col" else idx)
                col = range_.start_col + (idx if side == "col" else level)
                ws.cell(row=row, column=col, value=val)
                spans.append(Range(row, row, col, col))
        return spans

    @staticmethod
    def _apply_index_stylizer(
        ws: Worksheet,
        spans: list[Range],
        cell_stylizer: DefaultCellStylizer | None,
    ) -> None:
        if cell_stylizer is None:
            return
        for span in spans:
            cell = ws.cell(row=span.start_row, column=span.start_col)
            if isinstance(cell, Cell):
                cell_stylizer(cell)
                if span.end_row > span.start_row or span.end_col > span.start_col:
                    sync_merged_span_borders(ws, span, cell.border)

    @staticmethod
    def _apply_data_stylizer(
        ws: Worksheet,
        data_range: Range,
        cell_stylizer: DefaultCellStylizer | None,
    ) -> None:
        if cell_stylizer is None:
            return
        for row in range(data_range.start_row, data_range.end_row + 1):
            for col in range(data_range.start_col, data_range.end_col + 1):
                cell = ws.cell(row=row, column=col)
                if isinstance(cell, Cell):
                    cell_stylizer(cell)
