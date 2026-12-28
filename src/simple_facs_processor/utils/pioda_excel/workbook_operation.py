import math
import warnings
from copy import copy
from datetime import datetime, time
from pathlib import Path
from typing import Any, Literal, NamedTuple, Protocol, cast

import pandas as pd
import polars as pl
from openpyxl.cell.cell import Cell
from openpyxl.styles.borders import Border, Side
from openpyxl.utils.cell import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict, Field, PrivateAttr, model_validator

RangedDataIndex = tuple[str | None, ...] | str | None

_MAX_SHEET_NAME_LENGTH = 31
_FORBIDDEN_SHEET_NAME_CHARS = frozenset(":\\/?*[]")
_STYLIZER_ATTR_NAMES = frozenset(
    {
        "default_data_cell_stylizer",
        "default_column_cell_stylizer",
        "default_row_index_cell_stylizer",
    }
)


class RangedDataOverlappingWarning(UserWarning):
    pass


class Range(NamedTuple):
    start_row: int
    end_row: int
    start_col: int
    end_col: int


class CustomWorksheetModificationCallable(Protocol):
    def __call__(
        self,
        worksheet: Worksheet,
        data_range: Range,
        row_index_range: Range | None = None,
        column_range: Range | None = None,
        /,
    ) -> None: ...


class SheetModificationCallable(Protocol):
    def __call__(self, worksheet: Worksheet, /) -> None: ...


class DefaultCellStylizer(Protocol):
    def __call__(self, cell: Cell, /) -> None: ...


class _WrittenPatch(NamedTuple):
    patch: RangedWorksheetData
    effective_data: RangedWorksheetData
    col_spans: list[Range]
    row_spans: list[Range]


def _is_pandas_dataframe(obj: Any) -> bool:
    return pd is not None and isinstance(obj, pd.DataFrame)


def _is_polars_dataframe(obj: Any) -> bool:
    return pl is not None and isinstance(obj, pl.DataFrame)


def _convert_pandas_index(index: Any) -> tuple[RangedDataIndex, ...] | None:
    if len(index) == 0:
        return None
    if isinstance(index, pd.MultiIndex):
        return tuple(
            tuple(None if pd.isna(level) else str(level) for level in item)
            for item in index
        )
    return tuple(None if pd.isna(item) else str(item) for item in index)


def _is_default_pandas_range_index(index: Any) -> bool:
    return (
        isinstance(index, pd.RangeIndex)
        and index.name is None
        and index.start == 0
        and index.step == 1
    )


def _get_index_depth(index: tuple[RangedDataIndex, ...] | None) -> int:
    if not index:
        return 0
    first = index[0]
    if isinstance(first, str) or first is None:
        return 1
    return len(first)


def _validate_index(
    index: tuple[RangedDataIndex, ...] | None,
    *,
    expected_length: int | None,
    side: Literal["col", "row"],
) -> None:
    if not index:
        return

    is_tuple_flags = {isinstance(v, tuple) for v in index}
    if len(is_tuple_flags) > 1:
        msg = f"Mixing str and tuple entries in {side}_index is forbidden: {index}."
        raise ValueError(msg)

    depths = {1 if isinstance(v, str) or v is None else len(v) for v in index}
    if len(depths) > 1:
        msg = f"Mixing length index is forbidden in {side}_index: {index}."
        raise ValueError(msg)
    if depths == {0}:
        msg = f"Empty tuple index entries are forbidden in {side}_index: {index}."
        raise ValueError(msg)

    if expected_length is not None and len(index) != expected_length:
        msg = (
            f"Mismatching len between data and {side}_index. "
            f"len of {side}_index: {len(index)}, len of data: {expected_length}."
        )
        raise ValueError(msg)


def _validate_sheet_name(sheet_name: str) -> None:
    if not sheet_name:
        msg = "Excel sheet name must not be empty."
        raise ValueError(msg)
    if len(sheet_name) > _MAX_SHEET_NAME_LENGTH:
        msg = (
            f"Excel sheet name '{sheet_name}' exceeds {_MAX_SHEET_NAME_LENGTH} "
            f"characters (got {len(sheet_name)})."
        )
        raise ValueError(msg)
    invalid_chars = sorted(set(sheet_name).intersection(_FORBIDDEN_SHEET_NAME_CHARS))
    if invalid_chars:
        msg = (
            f"Excel sheet name '{sheet_name}' contains forbidden characters: "
            f"{invalid_chars}."
        )
        raise ValueError(msg)
    if sheet_name.startswith("'") or sheet_name.endswith("'"):
        msg = f"Excel sheet name '{sheet_name}' must not start or end with a single quote."
        raise ValueError(msg)


def _sanitize_cell_value(value: Any) -> Any:
    if value is None or value is pd.NA or value is pd.NaT:
        return None
    if isinstance(value, pd.Timestamp):
        naive_ts = value.tz_localize(None) if value.tzinfo is not None else value
        return naive_ts.to_pydatetime()
    if isinstance(value, datetime):
        return value.replace(tzinfo=None) if value.tzinfo is not None else value
    if isinstance(value, time):
        return value.replace(tzinfo=None) if value.tzinfo is not None else value
    if isinstance(value, float) and math.isnan(value):
        return None
    return value


def _ranges_overlap(first: Range, second: Range) -> bool:
    return (
        first.start_row <= second.end_row
        and second.start_row <= first.end_row
        and first.start_col <= second.end_col
        and second.start_col <= first.end_col
    )


def _subtract_range(merged: Range, overlap: Range) -> list[Range]:
    """Return disjoint rectangles covering `merged` minus `overlap`."""
    remainders: list[Range] = []
    if merged.start_row < overlap.start_row:
        remainders.append(
            Range(
                start_row=merged.start_row,
                end_row=overlap.start_row - 1,
                start_col=merged.start_col,
                end_col=merged.end_col,
            )
        )
    if overlap.end_row < merged.end_row:
        remainders.append(
            Range(
                start_row=overlap.end_row + 1,
                end_row=merged.end_row,
                start_col=merged.start_col,
                end_col=merged.end_col,
            )
        )
    mid_start_row = max(merged.start_row, overlap.start_row)
    mid_end_row = min(merged.end_row, overlap.end_row)
    if merged.start_col < overlap.start_col:
        remainders.append(
            Range(
                start_row=mid_start_row,
                end_row=mid_end_row,
                start_col=merged.start_col,
                end_col=overlap.start_col - 1,
            )
        )
    if overlap.end_col < merged.end_col:
        remainders.append(
            Range(
                start_row=mid_start_row,
                end_row=mid_end_row,
                start_col=overlap.end_col + 1,
                end_col=merged.end_col,
            )
        )
    return remainders


def _copy_cell_style(source: Cell, target: Cell) -> None:
    if source.has_style:
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.number_format = source.number_format
        target.protection = copy(source.protection)


def _unmerge_overlapping_cells(ws: Worksheet, target: Range) -> None:
    merged_ranges = list(cast("set[Any]", ws.merged_cells.ranges))
    for merged_range in merged_ranges:
        merged = Range(
            start_row=merged_range.min_row,
            end_row=merged_range.max_row,
            start_col=merged_range.min_col,
            end_col=merged_range.max_col,
        )
        if not _ranges_overlap(merged, target):
            continue

        orig_cell = ws.cell(row=merged.start_row, column=merged.start_col)
        orig_value = orig_cell.value
        orig_snapshot = orig_cell if isinstance(orig_cell, Cell) else None

        ws.unmerge_cells(
            start_row=merged.start_row,
            start_column=merged.start_col,
            end_row=merged.end_row,
            end_column=merged.end_col,
        )

        for rem in _subtract_range(merged, target):
            rem_cell = ws.cell(
                row=rem.start_row,
                column=rem.start_col,
                value=orig_value,
            )
            if orig_snapshot is not None and isinstance(rem_cell, Cell):
                _copy_cell_style(orig_snapshot, rem_cell)
            if rem.end_row > rem.start_row or rem.end_col > rem.start_col:
                ws.merge_cells(
                    start_row=rem.start_row,
                    start_column=rem.start_col,
                    end_row=rem.end_row,
                    end_column=rem.end_col,
                )


def default_cell_style(cell: Cell) -> None:
    side = Side(style="thin", color="000000")
    cell.border = Border(
        left=side,
        right=side,
        top=side,
        bottom=side,
    )


def _group_level_spans(
    levels: list[tuple[str | None, ...]],
    level: int,
    parent_spans: list[tuple[int, int]],
) -> list[tuple[int, int, str | None]]:
    spans: list[tuple[int, int, str | None]] = []
    for span_start, span_end in parent_spans:
        run_start = span_start
        run_val = levels[span_start][level]
        for idx in range(span_start + 1, span_end + 1):
            val = levels[idx][level]
            if val is not None and val != run_val:
                spans.append((run_start, idx - 1, run_val))
                run_start = idx
                run_val = val
        spans.append((run_start, span_end, run_val))
    return spans


def _resolve_option(
    *,
    lower: bool | None,
    higher: bool | None,
    default: bool = True,
) -> bool:
    if lower is not None:
        return lower
    if higher is not None:
        return higher
    return default


class RangedWorksheetData(BaseModel):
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
        default_factory=lambda: default_cell_style,
    )
    _default_column_cell_stylizer: DefaultCellStylizer | None = PrivateAttr(
        default_factory=lambda: default_cell_style,
    )
    _default_row_index_cell_stylizer: DefaultCellStylizer | None = PrivateAttr(
        default_factory=lambda: default_cell_style,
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
        row_index = (
            None
            if _is_default_pandas_range_index(df.index)
            else _convert_pandas_index(df.index)
        )
        return cls(
            start_row=start_row,
            start_col=start_col,
            data=tuple(df.itertuples(index=False, name=None)),
            columns=_convert_pandas_index(df.columns),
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
        if _is_pandas_dataframe(raw_data):
            updated = dict(values)
            updated["data"] = tuple(raw_data.itertuples(index=False, name=None))
            if "columns" not in updated:
                updated["columns"] = _convert_pandas_index(raw_data.columns)
            if "row_index" not in updated and not _is_default_pandas_range_index(
                raw_data.index
            ):
                updated["row_index"] = _convert_pandas_index(raw_data.index)
            return updated

        if _is_polars_dataframe(raw_data):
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

        _validate_index(
            self.columns,
            expected_length=expected_col_index_len,
            side="col",
        )
        _validate_index(
            self.row_index,
            expected_length=len(self.data),
            side="row",
        )
        return self

    @property
    def _columns_depth(self) -> int:
        if self.write_with_columns is False:
            return 0
        return _get_index_depth(self.columns)

    @property
    def _row_index_depth(self) -> int:
        if self.write_with_row_index is False:
            return 0
        return _get_index_depth(self.row_index)

    @property
    def custom_callables(
        self,
    ) -> tuple[CustomWorksheetModificationCallable, ...]:
        return tuple(self._custom_callables)

    @property
    def default_data_cell_stylizer(self) -> DefaultCellStylizer | None:
        return self._default_data_cell_stylizer

    @default_data_cell_stylizer.setter
    def default_data_cell_stylizer(
        self,
        stylizer: DefaultCellStylizer | None,
    ) -> None:
        self._default_data_cell_stylizer = stylizer

    @property
    def default_column_cell_stylizer(self) -> DefaultCellStylizer | None:
        return self._default_column_cell_stylizer

    @default_column_cell_stylizer.setter
    def default_column_cell_stylizer(
        self,
        stylizer: DefaultCellStylizer | None,
    ) -> None:
        self._default_column_cell_stylizer = stylizer

    @property
    def default_row_index_cell_stylizer(self) -> DefaultCellStylizer | None:
        return self._default_row_index_cell_stylizer

    @default_row_index_cell_stylizer.setter
    def default_row_index_cell_stylizer(
        self,
        stylizer: DefaultCellStylizer | None,
    ) -> None:
        self._default_row_index_cell_stylizer = stylizer

    @property
    def occupied_cell_coords(self) -> tuple[str, ...]:
        return tuple(
            f"{get_column_letter(col)}{row}"
            for row in range(self.start_row, self.start_row + self.total_col_length)
            for col in range(self.start_col, self.start_col + self.total_row_length)
        )

    @property
    def total_col_length(self) -> int:
        """How long a col is with the col index."""
        return self.data_col_length + self._columns_depth

    @property
    def total_row_length(self) -> int:
        """How long a row is with the row index."""
        return self.data_row_length + self._row_index_depth

    @property
    def data_col_length(self) -> int:
        """How long a col is without the col index."""
        return len(self.data)

    @property
    def data_row_length(self) -> int:
        """How long a row is without the row index."""
        if self.data:
            return len(self.data[0])
        if self.columns and self.write_with_columns is not False:
            return len(self.columns)
        return 0

    @property
    def start_row_index(self) -> int:
        return self.start_row

    @property
    def end_row_index(self) -> int:
        """The index of the last row."""
        return self.start_row + self.total_col_length - 1

    @property
    def start_col_index(self) -> int:
        return self.start_col

    @property
    def end_col_index(self) -> int:
        """The index of the last col."""
        return self.start_col + self.total_row_length - 1

    @property
    def shape(self) -> tuple[int, int]:
        return (self.data_row_length, self.data_col_length)

    @property
    def columns_range(self) -> Range | None:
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

    def add_modification_func(
        self,
        func: CustomWorksheetModificationCallable,
    ) -> None:
        self._custom_callables.append(func)

    def _resolve_effective_data(
        self,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
    ) -> RangedWorksheetData:
        effective_columns = _resolve_option(
            lower=self.write_with_columns,
            higher=include_columns,
        )
        effective_row_index = _resolve_option(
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
    ) -> _WrittenPatch:
        effective_data = self._resolve_effective_data(
            include_row_index=include_row_index,
            include_columns=include_columns,
        )
        effective_merge = _resolve_option(
            lower=self.merge_index,
            higher=merge_index,
        )

        for region in (
            effective_data.columns_range,
            effective_data.row_index_range,
            effective_data.data_range,
        ):
            if region is not None:
                _unmerge_overlapping_cells(ws, region)

        col_spans = self._write_index(
            ws=ws,
            ranged_data=effective_data,
            side="col",
            merge_index=effective_merge,
        )
        row_spans = self._write_index(
            ws=ws,
            ranged_data=effective_data,
            side="row",
            merge_index=effective_merge,
        )
        if effective_data.data_range is not None:
            self._write_data_values(ws, effective_data.data_range, effective_data.data)

        return _WrittenPatch(
            patch=self,
            effective_data=effective_data,
            col_spans=col_spans,
            row_spans=row_spans,
        )

    def apply_styles(self, ws: Worksheet, written: _WrittenPatch) -> None:
        effective_data = written.effective_data
        columns_range = effective_data.columns_range
        row_index_range = effective_data.row_index_range
        data_range = effective_data.data_range

        # 1. RangedWorksheetData cell stylizers
        self._apply_index_stylizer(
            ws,
            written.col_spans,
            self.default_column_cell_stylizer,
        )
        self._apply_index_stylizer(
            ws,
            written.row_spans,
            self.default_row_index_cell_stylizer,
        )
        if data_range is not None:
            self._apply_data_stylizer(
                ws,
                data_range,
                self.default_data_cell_stylizer,
            )

        # 2. User custom modification callables (highest priority)
        if data_range is not None:
            for modification_func in self.custom_callables:
                modification_func(
                    ws,
                    data_range,
                    row_index_range,
                    columns_range,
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
                cell_value = _sanitize_cell_value(value)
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
        if side == "col":
            range_ = ranged_data.columns_range
            index = ranged_data.columns
        else:
            range_ = ranged_data.row_index_range
            index = ranged_data.row_index

        if range_ is None or not index:
            return []

        levels: list[tuple[str | None, ...]] = [
            entry if isinstance(entry, tuple) else (entry,) for entry in index
        ]

        if not merge_index:
            return cls._write_unmerged_index(ws, range_, levels, side)

        spans: list[Range] = []
        parent_spans: list[tuple[int, int]] = [(0, len(levels) - 1)]
        for level in range(len(levels[0])):
            grouped = _group_level_spans(levels, level, parent_spans)
            for run_start, run_end, run_val in grouped:
                span = cls._make_index_span(range_, side, level, run_start, run_end)
                cls._write_merged_span(ws, span, run_val)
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
                spans.append(
                    Range(start_row=row, end_row=row, start_col=col, end_col=col)
                )
        return spans

    @staticmethod
    def _make_index_span(
        range_: Range,
        side: Literal["row", "col"],
        level: int,
        run_start: int,
        run_end: int,
    ) -> Range:
        if side == "col":
            row = range_.start_row + level
            return Range(
                start_row=row,
                end_row=row,
                start_col=range_.start_col + run_start,
                end_col=range_.start_col + run_end,
            )
        col = range_.start_col + level
        return Range(
            start_row=range_.start_row + run_start,
            end_row=range_.start_row + run_end,
            start_col=col,
            end_col=col,
        )

    @staticmethod
    def _write_merged_span(
        ws: Worksheet,
        span: Range,
        value: str | None,
    ) -> None:
        ws.cell(row=span.start_row, column=span.start_col, value=value)
        if span.end_row > span.start_row or span.end_col > span.start_col:
            ws.merge_cells(
                start_row=span.start_row,
                start_column=span.start_col,
                end_row=span.end_row,
                end_column=span.end_col,
            )

    @classmethod
    def _apply_index_stylizer(
        cls,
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
                    cls._sync_merged_span_borders(ws, span, cell.border)

    @staticmethod
    def _sync_merged_span_borders(
        ws: Worksheet,
        span: Range,
        border: Border,
    ) -> None:
        for row in range(span.start_row, span.end_row + 1):
            for col in range(span.start_col, span.end_col + 1):
                if row == span.start_row and col == span.start_col:
                    continue
                ws.cell(row=row, column=col).border = Border(
                    left=border.left if col == span.start_col else Side(),
                    right=border.right if col == span.end_col else Side(),
                    top=border.top if row == span.start_row else Side(),
                    bottom=border.bottom if row == span.end_row else Side(),
                )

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


class ExcelDataSheet:
    def __init__(  # noqa: PLR0913
        self,
        sheet_name: str,
        sheet_index: int | None = None,
        modification_callable: SheetModificationCallable | None = None,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
        merge_index: bool | None = None,
    ):
        _validate_sheet_name(sheet_name)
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
        return self._sheet_name

    @property
    def sheet_index(self) -> int | None:
        return self._sheet_index

    def register_range(
        self,
        data: RangedWorksheetData,
        *,
        raise_if_overlapping: bool = False,
        warning_if_overlapping: bool = True,
    ) -> None:
        effective = data._resolve_effective_data(  # noqa: SLF001
            include_row_index=self.include_row_index,
            include_columns=self.include_columns,
        )
        to_be_registered_cells = set(effective.occupied_cell_coords)
        occupied = self._occupied_cells.intersection(to_be_registered_cells)
        if len(occupied) != 0:
            if raise_if_overlapping:
                msg = f"Overlapping data range is being registered. {occupied}"
                raise ValueError(msg)
            if warning_if_overlapping:
                msg = f"Overlapping data range is being registered, data in the range registered earlier will be overwritten. {occupied}"
                warnings.warn(msg, RangedDataOverlappingWarning, stacklevel=2)
        self._occupied_cells = self._occupied_cells.union(to_be_registered_cells)
        self._data_patches.append(data)

    def write(
        self,
        workbook: Workbook,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
        merge_index: bool | None = None,
    ) -> Worksheet:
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

        if self._sheet_name not in workbook.sheetnames:
            ws = workbook.create_sheet(self._sheet_name, self._sheet_index)
        else:
            ws = workbook[self._sheet_name]
        ws = cast("Worksheet", ws)

        written_patches = [
            ranged_data.write_content(
                ws=ws,
                include_row_index=resolved_row_index,
                include_columns=resolved_columns,
                merge_index=resolved_merge,
            )
            for ranged_data in self._data_patches
        ]

        # Sheet-level modification callable runs once before lower-level patch styling
        if self._modification_callable is not None:
            self._modification_callable(ws)

        for written in written_patches:
            written.patch.apply_styles(ws, written)

        return ws


class FACSDataWorkbook:
    def __init__(
        self,
        *,
        include_row_index: bool | None = None,
        include_columns: bool | None = None,
        merge_index: bool | None = None,
    ):
        self._sheets: list[ExcelDataSheet] = []
        self._sheet_names: set[str] = set()
        self._sheet_index: set[int] = set()
        self.include_row_index = include_row_index
        self.include_columns = include_columns
        self.merge_index = merge_index

    def register_sheet(self, sheet: ExcelDataSheet) -> None:
        if sheet.sheet_name in self._sheet_names:
            msg = f"Sheet {sheet.sheet_name} was already registered."
            raise ValueError(msg)
        if sheet.sheet_index in self._sheet_index:
            occupied_sheet = next(
                x for x in self._sheets if x.sheet_index == sheet.sheet_index
            )
            msg = f"Sheet {sheet.sheet_name} tries to register at index of {sheet.sheet_index}, but position was already occupied by {occupied_sheet.sheet_name}."
            raise ValueError(msg)
        self._sheets.append(sheet)
        self._sheet_names.add(sheet.sheet_name)
        if sheet.sheet_index is not None:
            self._sheet_index.add(sheet.sheet_index)

    def save(self, save_path: str | Path) -> None:
        wb = Workbook()
        sorted_sheets = sorted(
            self._sheets,
            key=lambda sheet: (
                sheet.sheet_index is None,
                sheet.sheet_index if sheet.sheet_index is not None else 0,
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
