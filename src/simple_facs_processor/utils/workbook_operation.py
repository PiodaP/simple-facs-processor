import warnings
from collections.abc import Callable
from pathlib import Path
from typing import Any, Literal, NamedTuple
from uuid import UUID, uuid7

import pandas as pd
import polars as pl
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict, Field, PrivateAttr, model_validator

RangedDataIndex = tuple[str | None, ...] | str | None


class RangedDataOverlappingWarning(UserWarning):
    pass


class Range(NamedTuple):
    start_row: int
    end_row: int
    start_col: int
    end_col: int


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
    if index is None:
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

    is_str_flags = {isinstance(v, str) for v in index}
    if len(is_str_flags) > 1:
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


class RangedWorksheetData(BaseModel):
    model_config = ConfigDict(frozen=True, arbitrary_types_allowed=True)

    start_col: int = Field(ge=1)
    start_row: int = Field(ge=1)
    data: tuple[tuple[Any, ...], ...]
    columns: tuple[RangedDataIndex, ...] | None = None
    row_index: tuple[RangedDataIndex, ...] | None = None
    write_with_columns: bool
    write_with_row_index: bool
    custom_callables: list[Callable[[Worksheet, Range], None]] = PrivateAttr(default=[])

    @model_validator(mode="before")
    @classmethod
    def _coerce_dataframe_input(cls, values: Any) -> Any:
        if not isinstance(values, dict):
            return values

        raw_data = values.get("data")
        if _is_pandas_dataframe(raw_data):
            updated = dict(values)
            updated["data"] = tuple(raw_data.itertuples(index=False, name=None))
            if "col_index" not in updated:
                updated["col_index"] = _convert_pandas_index(raw_data.columns)
            if "row_index" not in updated and not _is_default_pandas_range_index(
                raw_data.index
            ):
                updated["row_index"] = _convert_pandas_index(raw_data.index)
            return updated

        if _is_polars_dataframe(raw_data):
            updated = dict(values)
            updated["data"] = tuple(raw_data.rows())
            if "col_index" not in updated:
                updated["col_index"] = (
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
    def occupied_cell_coords(self) -> tuple[str, ...]:
        return tuple(
            f"{get_column_letter(col)}{row}"
            for row in range(self.start_row, self.start_row + self.total_col_length)
            for col in range(self.start_col, self.start_col + self.total_row_length)
        )

    @property
    def total_col_length(self) -> int:
        """How long a col is with the col index."""
        return self.data_col_length + _get_index_depth(self.columns)

    @property
    def total_row_length(self) -> int:
        """How long a row is with the row index."""
        return self.data_row_length + _get_index_depth(self.row_index)

    @property
    def data_col_length(self) -> int:
        """How long a col is without the col index."""
        return len(self.data)

    @property
    def data_row_length(self) -> int:
        """How long a row is without the row index."""
        if self.data:
            return len(self.data[0])
        if self.columns:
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

    def add_modification_func(self, func: Callable[[Worksheet, Range], None]) -> None:
        self.custom_callables.append(func)


class FACSDataSheet:
    def __init__(
        self,
        sheet_name: str,
    ):
        self._occupied_cells: set[str] = set()
        self._sheet_name = sheet_name
        self._data_patches: dict[UUID, RangedWorksheetData] = {}

    def register_range(
        self,
        data: RangedWorksheetData,
        *,
        raise_if_overlapping: bool = False,
        warning_if_overlapping: bool = True,
    ) -> None:
        to_be_registered_cells = set(data.occupied_cell_coords)
        occupied = self._occupied_cells.intersection(to_be_registered_cells)
        if len(occupied) != 0:
            if raise_if_overlapping:
                msg = f"Overlapping data range is being registered. {occupied}"
                raise ValueError(msg)
            if warning_if_overlapping:
                msg = f"Overlapping data range is being registered, data in the range registered ealier will be overwritten. {occupied}"
                warnings.warn(msg, RangedDataOverlappingWarning, stacklevel=2)
        self._occupied_cells = self._occupied_cells.union(to_be_registered_cells)
        self._data_patches[uuid7()] = data


class FACSDataWorkbook:
    def __init__(self, save_path: Path):
        self._save_path = save_path
        self.sheets = []
