"""Pure helper utilities for index handling, validation, sanitization, and merging."""

import math
from copy import copy
from datetime import datetime, time
from typing import TYPE_CHECKING, Any, Literal, cast

import pandas as pd
import polars as pl
from openpyxl.cell.cell import Cell
from openpyxl.styles.borders import Border, Side
from openpyxl.worksheet.worksheet import Worksheet

from simple_facs_processor.utils.excel_data.types import Range, RangedDataIndex

if TYPE_CHECKING:
    from collections.abc import Sequence

_MAX_SHEET_NAME_LENGTH = 31
_FORBIDDEN_SHEET_NAME_CHARS = frozenset(":\\/?*[]")


def resolve_option(
    *,
    lower: bool | None,
    higher: bool | None,
    default: bool = True,
) -> bool:
    """Resolve a tri-state boolean option where the lower level takes precedence."""
    if lower is not None:
        return lower
    if higher is not None:
        return higher
    return default


def is_pandas_dataframe(obj: Any) -> bool:
    """Return True if *obj* is a pandas DataFrame."""
    return isinstance(obj, pd.DataFrame)


def is_polars_dataframe(obj: Any) -> bool:
    """Return True if *obj* is a polars DataFrame."""
    return isinstance(obj, pl.DataFrame)


def convert_pandas_index(index: Any) -> tuple[RangedDataIndex, ...] | None:
    """Convert a pandas Index or MultiIndex into string/None tuple entries."""
    if len(index) == 0:
        return None
    if isinstance(index, pd.MultiIndex):
        return tuple(
            tuple(None if pd.isna(level) else str(level) for level in item)
            for item in index
        )
    return tuple(None if pd.isna(item) else str(item) for item in index)


def is_default_pandas_range_index(index: Any) -> bool:
    """Return True if *index* is pandas' unnamed default 0-based RangeIndex."""
    return (
        isinstance(index, pd.RangeIndex)
        and index.name is None
        and index.start == 0
        and index.step == 1
    )


def get_index_depth(index: tuple[RangedDataIndex, ...] | None) -> int:
    """Return the number of hierarchical levels in an index (0 if absent/empty)."""
    if not index:
        return 0
    first = index[0]
    return 1 if isinstance(first, str) or first is None else len(first)


def validate_index(
    index: tuple[RangedDataIndex, ...] | None,
    *,
    expected_length: int | None,
    side: Literal["col", "row"],
) -> None:
    """Validate uniform structure, non-empty depth, and length of an index."""
    if not index:
        return

    if len({isinstance(v, tuple) for v in index}) > 1:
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


def validate_sheet_name(sheet_name: str) -> None:
    """Validate an Excel worksheet title against Excel's naming restrictions."""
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
        msg = (
            f"Excel sheet name '{sheet_name}' must not start or end with a "
            "single quote."
        )
        raise ValueError(msg)


def sanitize_cell_value(value: Any) -> Any:
    """Normalize NA/NaN and strip timezone info so openpyxl can write native types."""
    if value is None or value is pd.NA or value is pd.NaT:
        return None
    if isinstance(value, pd.Timestamp):
        naive_ts = value.tz_localize(None) if value.tzinfo is not None else value
        return naive_ts.to_pydatetime()
    if isinstance(value, (datetime, time)):
        return value.replace(tzinfo=None) if value.tzinfo is not None else value
    if isinstance(value, float) and math.isnan(value):
        return None
    return value


def group_level_spans(
    levels: Sequence[tuple[str | None, ...]],
    level: int,
    parent_spans: Sequence[tuple[int, int]],
) -> list[tuple[int, int, str | None]]:
    """
    Group consecutive equivalent values at *level* within each parent span.

    ``None`` entries continue the active run's value; any distinct non-``None``
    value starts a new run.
    """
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


def make_index_span(
    range_: Range,
    side: Literal["row", "col"],
    level: int,
    run_start: int,
    run_end: int,
) -> Range:
    """Convert an index level and entry run into a 1-based worksheet Range."""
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


def write_merged_span(
    ws: Worksheet,
    span: Range,
    value: str | None,
) -> None:
    """Write *value* to *span*'s top-left cell and merge if *span* covers >1 cell."""
    ws.cell(row=span.start_row, column=span.start_col, value=value)
    if span.end_row > span.start_row or span.end_col > span.start_col:
        ws.merge_cells(
            start_row=span.start_row,
            start_column=span.start_col,
            end_row=span.end_row,
            end_column=span.end_col,
        )


def ranges_overlap(first: Range, second: Range) -> bool:
    """Return True if two inclusive 1-based ranges share at least one cell."""
    return (
        first.start_row <= second.end_row
        and second.start_row <= first.end_row
        and first.start_col <= second.end_col
        and second.start_col <= first.end_col
    )


def subtract_range(merged: Range, overlap: Range) -> list[Range]:
    """Decompose *merged* minus *overlap* into disjoint remainder rectangles."""
    remainders: list[Range] = []
    if merged.start_row < overlap.start_row:
        remainders.append(
            Range(merged.start_row, overlap.start_row - 1, merged.start_col, merged.end_col)
        )
    if overlap.end_row < merged.end_row:
        remainders.append(
            Range(overlap.end_row + 1, merged.end_row, merged.start_col, merged.end_col)
        )
    mid_start_row = max(merged.start_row, overlap.start_row)
    mid_end_row = min(merged.end_row, overlap.end_row)
    if merged.start_col < overlap.start_col:
        remainders.append(
            Range(mid_start_row, mid_end_row, merged.start_col, overlap.start_col - 1)
        )
    if overlap.end_col < merged.end_col:
        remainders.append(
            Range(mid_start_row, mid_end_row, overlap.end_col + 1, merged.end_col)
        )
    return remainders


def copy_cell_style(source: Cell, target: Cell) -> None:
    """Copy openpyxl styling attributes from *source* to *target*."""
    if source.has_style:
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.number_format = source.number_format
        target.protection = copy(source.protection)


def unmerge_overlapping_cells(ws: Worksheet, target: Range) -> None:
    """Unmerge any merged ranges intersecting *target* and re-merge their remainders."""
    for merged_range in list(cast("set[Any]", ws.merged_cells.ranges)):
        merged = Range(
            start_row=merged_range.min_row,
            end_row=merged_range.max_row,
            start_col=merged_range.min_col,
            end_col=merged_range.max_col,
        )
        if not ranges_overlap(merged, target):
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

        for rem in subtract_range(merged, target):
            rem_cell = ws.cell(row=rem.start_row, column=rem.start_col, value=orig_value)
            if orig_snapshot is not None and isinstance(rem_cell, Cell):
                copy_cell_style(orig_snapshot, rem_cell)
            if rem.end_row > rem.start_row or rem.end_col > rem.start_col:
                ws.merge_cells(
                    start_row=rem.start_row,
                    start_column=rem.start_col,
                    end_row=rem.end_row,
                    end_column=rem.end_col,
                )


def sync_merged_span_borders(
    ws: Worksheet,
    span: Range,
    border: Border,
) -> None:
    """Propagate outer edge sides of *border* onto non-top-left cells of *span*."""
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
