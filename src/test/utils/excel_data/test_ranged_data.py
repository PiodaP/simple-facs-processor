"""Tests for ``RangedWorksheetData`` validation, ranges, merging, and styling."""

from __future__ import annotations

from datetime import UTC, datetime, time
from pathlib import Path
from typing import TYPE_CHECKING, Any, cast
from unittest.mock import MagicMock
from uuid import UUID

import numpy as np
import pandas as pd
import polars as pl
import pytest
from openpyxl import Workbook
from openpyxl.styles import Font
from pydantic import ValidationError

from simple_facs_processor.utils.excel_data import Range, RangedWorksheetData

if TYPE_CHECKING:
    from collections.abc import Iterable

    from openpyxl.cell.cell import Cell
    from openpyxl.worksheet.worksheet import Worksheet


def _merged_ranges(ws: Worksheet) -> set[str]:
    ranges = cast("Iterable[Any]", ws.merged_cells.ranges)
    return {str(cell_range) for cell_range in ranges}


def test_ranged_data_basic_construction_frozen_and_stylizer_setters() -> None:
    rd = RangedWorksheetData(
        start_row=2,
        start_col=3,
        data=((1, 2), (3, 4)),
    )
    assert rd.start_row == 2
    assert rd.start_col == 3
    assert rd.columns is None
    assert rd.row_index is None
    assert rd.write_with_columns is None
    assert rd.write_with_row_index is None
    assert rd.merge_index is None

    with pytest.raises(ValidationError):
        rd.start_row = 5

    def custom_style(cell: Cell) -> None:
        cell.font = Font(bold=True)

    rd.set_default_data_cell_stylizer(custom_style)
    rd.set_default_column_cell_stylizer(None)
    rd.set_default_row_index_cell_stylizer(custom_style)

    assert rd.default_data_cell_stylizer is custom_style
    assert rd.default_column_cell_stylizer is None
    assert rd.default_row_index_cell_stylizer is custom_style


@pytest.mark.parametrize(
    ("start_row", "start_col"),
    [(0, 1), (1, 0), (-1, 1), (1, -3)],
)
def test_ranged_data_rejects_non_positive_start_coords(
    start_row: int,
    start_col: int,
) -> None:
    with pytest.raises(ValidationError):
        RangedWorksheetData(
            start_row=start_row,
            start_col=start_col,
            data=((1,),),
        )


def test_ranged_data_rejects_jagged_rows() -> None:
    with pytest.raises(ValidationError, match="same length"):
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2), (3,)),
        )


def test_ranged_data_rejects_mismatched_columns_and_row_index_lengths() -> None:
    with pytest.raises(ValidationError, match="col_index"):
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2), (3, 4)),
            columns=("a", "b", "c"),
        )

    with pytest.raises(ValidationError, match="row_index"):
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2), (3, 4)),
            row_index=("r1",),
        )


def test_ranged_data_rejects_invalid_index_structures() -> None:
    with pytest.raises(ValidationError, match="Mixing str and tuple"):
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2),),
            columns=(("g", "a"), "b"),
        )

    with pytest.raises(ValidationError, match="Mixing str and tuple"):
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2),),
            columns=(("g", "a"), None),
        )

    with pytest.raises(ValidationError, match="Mixing length index"):
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2),),
            columns=(("g", "a"), ("g", "b", "c")),
        )

    with pytest.raises(ValidationError, match="Empty tuple index"):
        RangedWorksheetData(
            start_row=1,
            start_col=1,
            data=((1, 2),),
            columns=((), ()),
        )


def test_ranged_data_allows_none_in_1d_and_multi_level_indexes() -> None:
    rd = RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((1, 2, 3), (4, 5, 6)),
        columns=("a", None, "c"),
        row_index=(("r1", None), (None, "x")),
    )
    assert rd.columns == ("a", None, "c")
    assert rd.row_index == (("r1", None), (None, "x"))


def test_ranged_data_custom_callables_isolated_per_instance() -> None:
    rd1 = RangedWorksheetData(start_row=1, start_col=1, data=((1,),))
    rd2 = RangedWorksheetData(start_row=1, start_col=1, data=((2,),))
    cb = MagicMock()

    rd1.add_modification_func(cb)
    assert rd1.custom_callables == (cb,)
    assert rd2.custom_callables == ()


def test_from_pandas_factory_default_and_multi_index() -> None:
    df_default = pd.DataFrame({"A": [1, 2], "B": [3, 4]})
    rd_default = RangedWorksheetData.from_pandas(df_default, start_row=2, start_col=3)
    assert rd_default.start_row == 2
    assert rd_default.start_col == 3
    assert rd_default.data == ((1, 3), (2, 4))
    assert rd_default.columns == ("A", "B")
    assert rd_default.row_index is None

    df_multi = pd.DataFrame(
        [[10, 20], [30, 40]],
        columns=pd.MultiIndex.from_tuples([("G1", "A"), ("G1", np.nan)]),
        index=pd.Index(["row1", None]),
    )
    rd_multi = RangedWorksheetData.from_pandas(
        df_multi,
        start_row=1,
        start_col=1,
        write_with_columns=True,
        write_with_row_index=False,
        merge_index=False,
    )
    assert rd_multi.data == ((10, 20), (30, 40))
    assert rd_multi.columns == (("G1", "A"), ("G1", None))
    assert rd_multi.row_index == ("row1", None)
    assert rd_multi.write_with_columns is True
    assert rd_multi.write_with_row_index is False
    assert rd_multi.merge_index is False


def test_from_polars_factory() -> None:
    df = pl.DataFrame({"x": [1, 2], "y": [3, 4]})
    rd = RangedWorksheetData.from_polars(
        df,
        start_row=3,
        start_col=2,
        write_with_columns=False,
        merge_index=True,
    )
    assert rd.start_row == 3
    assert rd.start_col == 2
    assert rd.data == ((1, 3), (2, 4))
    assert rd.columns == ("x", "y")
    assert rd.row_index is None
    assert rd.write_with_columns is False
    assert rd.merge_index is True


def test_coerce_dataframe_via_constructor_still_works() -> None:
    pdf = pd.DataFrame({"A": [1], "B": [2]})
    rd_none_cols = RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=pdf,  # type: ignore[arg-type]
        columns=None,
    )
    assert rd_none_cols.columns is None
    assert rd_none_cols.columns_range is None

    pldf = pl.DataFrame({"x": [5], "y": [6]})
    rd_pl = RangedWorksheetData(start_row=1, start_col=1, data=pldf)  # type: ignore[arg-type]
    assert rd_pl.columns == ("x", "y")
    assert rd_pl.data == ((5, 6),)


def test_range_properties_single_level_indexes() -> None:
    rd = RangedWorksheetData(
        start_row=3,
        start_col=2,
        data=((1, 2, 3), (4, 5, 6)),
        columns=("c1", "c2", "c3"),
        row_index=("r1", "r2"),
    )

    assert rd.data_col_length == 2
    assert rd.data_row_length == 3
    assert rd.total_col_length == 3
    assert rd.total_row_length == 4
    assert rd.shape == (3, 2)
    assert rd.start_row_index == 3
    assert rd.end_row_index == 5
    assert rd.start_col_index == 2
    assert rd.end_col_index == 5
    assert rd.columns_range == Range(start_row=3, end_row=3, start_col=3, end_col=5)
    assert rd.row_index_range == Range(start_row=4, end_row=5, start_col=2, end_col=2)
    assert rd.data_range == Range(start_row=4, end_row=5, start_col=3, end_col=5)
    assert len(rd.occupied_cell_coords) == 12
    assert rd.occupied_cell_coords[0] == "B3"
    assert rd.occupied_cell_coords[-1] == "E5"


def test_range_properties_multi_level_indexes_and_write_flags() -> None:
    def make_rd(
        *,
        write_with_columns: bool,
        write_with_row_index: bool,
    ) -> RangedWorksheetData:
        return RangedWorksheetData(
            start_row=5,
            start_col=4,
            data=((1, 2), (3, 4), (5, 6), (7, 8)),
            columns=(("a", "b", "c"), ("a", "b", "d")),
            row_index=(("x", "1"), ("x", "2"), ("y", "1"), ("y", "2")),
            write_with_columns=write_with_columns,
            write_with_row_index=write_with_row_index,
        )

    both = make_rd(write_with_columns=True, write_with_row_index=True)
    assert both.columns_range == Range(5, 7, 6, 7)
    assert both.row_index_range == Range(8, 11, 4, 5)
    assert both.data_range == Range(8, 11, 6, 7)
    assert len(both.occupied_cell_coords) == 28

    only_rows = make_rd(write_with_columns=False, write_with_row_index=True)
    assert only_rows.columns_range is None
    assert only_rows.row_index_range == Range(5, 8, 4, 5)
    assert only_rows.data_range == Range(5, 8, 6, 7)
    assert len(only_rows.occupied_cell_coords) == 16

    only_cols = make_rd(write_with_columns=True, write_with_row_index=False)
    assert only_cols.columns_range == Range(5, 7, 4, 5)
    assert only_cols.row_index_range is None
    assert only_cols.data_range == Range(8, 11, 4, 5)
    assert len(only_cols.occupied_cell_coords) == 14

    neither = make_rd(write_with_columns=False, write_with_row_index=False)
    assert neither.columns_range is None
    assert neither.row_index_range is None
    assert neither.data_range == Range(5, 8, 4, 5)
    assert len(neither.occupied_cell_coords) == 8


def test_range_properties_empty_data_and_empty_rows() -> None:
    headers_only = RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=(),
        columns=("A", "B"),
        write_with_columns=True,
    )
    assert headers_only.columns_range == Range(1, 1, 1, 2)
    assert headers_only.row_index_range is None
    assert headers_only.data_range is None
    assert headers_only.occupied_cell_coords == ("A1", "B1")

    suppressed_headers = RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=(),
        columns=("A", "B"),
        write_with_columns=False,
    )
    assert suppressed_headers.columns_range is None
    assert suppressed_headers.row_index_range is None
    assert suppressed_headers.data_range is None
    assert suppressed_headers.occupied_cell_coords == ()

    empty_rows = RangedWorksheetData(
        start_row=2,
        start_col=3,
        data=((), ()),
        row_index=("r1", "r2"),
    )
    assert empty_rows.columns_range is None
    assert empty_rows.row_index_range == Range(2, 3, 3, 3)
    assert empty_rows.data_range is None
    assert empty_rows.occupied_cell_coords == ("C2", "C3")


def test_write_merge_index_four_levels_different_leaves() -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None

    RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((10, 20),),
        columns=(("1", "1", "1", "1"), ("1", "1", "1", "2")),
    ).write(ws)

    assert _merged_ranges(ws) == {"A1:B1", "A2:B2", "A3:B3"}
    assert ws["A1"].value == "1"
    assert ws["A2"].value == "1"
    assert ws["A3"].value == "1"
    assert ws["A4"].value == "1"
    assert ws["B4"].value == "2"
    assert ws["A5"].value == 10
    assert ws["B5"].value == 20


def test_write_merge_index_none_continues_previous_levels_and_merges_leaves() -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None

    RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((10, 20),),
        columns=(("1", "1", "1", "1"), (None, None, None, "1")),
    ).write(ws)

    assert _merged_ranges(ws) == {"A1:B1", "A2:B2", "A3:B3", "A4:B4"}
    assert all(ws.cell(row=r, column=1).value == "1" for r in range(1, 5))


def test_write_merge_index_branch_splits_at_changed_level() -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None

    RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((10, 20, 30),),
        columns=(
            ("1", "1", "1", "1"),
            (None, None, None, "2"),
            (None, None, "2", "1"),
        ),
    ).write(ws)

    assert _merged_ranges(ws) == {"A1:C1", "A2:C2", "A3:B3"}
    assert ws["A1"].value == "1"
    assert ws["A2"].value == "1"
    assert ws["A3"].value == "1"
    assert ws["C3"].value == "2"
    assert [ws.cell(row=4, column=c).value for c in range(1, 4)] == ["1", "2", "1"]


def test_write_merge_index_merges_first_three_leaves_leaves_fourth_alone() -> None:
    index_entries = (
        ("1", "1", "1", "1"),
        ("1", "1", "1", "1"),
        (None, None, None, None),
        ("1", "1", "1", "2"),
    )

    wb_col = Workbook()
    ws_col = wb_col.active
    assert ws_col is not None
    RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((10, 20, 30, 40),),
        columns=index_entries,
    ).write(ws_col)
    assert _merged_ranges(ws_col) == {"A1:D1", "A2:D2", "A3:D3", "A4:C4"}
    assert ws_col["A4"].value == "1"
    assert ws_col["D4"].value == "2"

    wb_row = Workbook()
    ws_row = wb_row.active
    assert ws_row is not None
    RangedWorksheetData(
        start_row=2,
        start_col=2,
        data=((10,), (20,), (30,), (40,)),
        columns=("val",),
        row_index=index_entries,
    ).write(ws_row)
    assert _merged_ranges(ws_row) == {"B3:B6", "C3:C6", "D3:D6", "E3:E5"}
    assert ws_row["F2"].value == "val"
    assert ws_row["E3"].value == "1"
    assert ws_row["E6"].value == "2"
    assert [ws_row.cell(row=r, column=6).value for r in range(3, 7)] == [10, 20, 30, 40]


def test_write_merge_index_does_not_cross_parent_boundaries() -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None

    RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((1, 2, 3),),
        columns=(("A", "X"), ("B", "X"), ("B", "X")),
    ).write(ws)

    assert _merged_ranges(ws) == {"B1:C1", "B2:C2"}
    assert ws["A1"].value == "A"
    assert ws["A2"].value == "X"
    assert ws["B1"].value == "B"
    assert ws["B2"].value == "X"


def test_write_merge_index_false_writes_cells_without_merging() -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None

    RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((1, 2), (3, 4)),
        columns=(("1", "1"), ("1", "1")),
        row_index=("r", "r"),
    ).write(ws, merge_index=False)

    assert _merged_ranges(ws) == set()
    assert ws["B1"].value == "1"
    assert ws["C1"].value == "1"
    assert ws["A3"].value == "r"
    assert ws["A4"].value == "r"


def test_write_sanitizes_tz_aware_datetimes_na_nan_and_unsupported_types() -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None

    tz_dt = datetime(2026, 12, 28, 10, 30, tzinfo=UTC)
    tz_ts = pd.Timestamp("2026-12-28 14:45:00", tz="UTC")
    tz_time = time(8, 15, tzinfo=UTC)
    sample_uuid = UUID("12345678-1234-5678-1234-567812345678")

    RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=(
            (tz_dt, tz_ts, tz_time, pd.NA),
            (pd.NaT, float("nan"), sample_uuid, Path("reports/a.xlsx")),
        ),
    ).write(ws)

    assert ws["A1"].value == datetime(2026, 12, 28, 10, 30)  # noqa: DTZ001
    assert ws["A1"].value.tzinfo is None
    assert ws["B1"].value == datetime(2026, 12, 28, 14, 45)  # noqa: DTZ001
    assert ws["B1"].value.tzinfo is None
    assert ws["C1"].value == time(8, 15)
    assert ws["C1"].value.tzinfo is None
    assert ws["D1"].value is None
    assert ws["A2"].value is None
    assert ws["B2"].value is None
    assert ws["C2"].value == str(sample_uuid)
    assert ws["D2"].value == "reports/a.xlsx"


def test_write_unmerges_and_remerges_overlapped_horizontal_and_vertical_cells() -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None

    # Horizontal merge A1:E1 overlapped on right (D1:E1) -> re-merges A1:C1
    RangedWorksheetData(
        start_row=1,
        start_col=1,
        data=((1, 2, 3, 4, 5),),
        columns=(
            ("Grp", "c1"),
            ("Grp", "c2"),
            ("Grp", "c3"),
            ("Grp", "c4"),
            ("Grp", "c5"),
        ),
    ).write(ws)
    assert _merged_ranges(ws) == {"A1:E1"}

    RangedWorksheetData(start_row=1, start_col=4, data=((99, 100),)).write(ws)
    assert _merged_ranges(ws) == {"A1:C1"}
    assert ws["A1"].value == "Grp"
    assert ws["C1"].border.right.style == "thin"
    assert ws["D1"].value == 99
    assert ws["E1"].value == 100

    # Middle overlap (B1) splits A1:C1 into unmerged A1 and C1
    RangedWorksheetData(start_row=1, start_col=2, data=((77,),)).write(ws)
    assert _merged_ranges(ws) == set()
    assert ws["A1"].value == "Grp"
    assert ws["B1"].value == 77
    assert ws["C1"].value == "Grp"

    # Vertical merge A5:A9 overlapped on bottom (A8:A9) -> re-merges A5:A7
    RangedWorksheetData(
        start_row=5,
        start_col=1,
        data=((1,), (2,), (3,), (4,), (5,)),
        row_index=("RowGrp", "RowGrp", "RowGrp", "RowGrp", "RowGrp"),
    ).write(ws)
    assert "A5:A9" in _merged_ranges(ws)

    RangedWorksheetData(start_row=8, start_col=1, data=((88,), (89,))).write(ws)
    assert "A5:A7" in _merged_ranges(ws)
    assert "A5:A9" not in _merged_ranges(ws)
    assert ws["A5"].value == "RowGrp"
    assert ws["A8"].value == 88
    assert ws["A9"].value == 89

    # Left-side overlap on A12:D12 at A12:B12 -> re-merges C12:D12
    RangedWorksheetData(
        start_row=12,
        start_col=1,
        data=((1, 2, 3, 4),),
        columns=("H", "H", "H", "H"),
    ).write(ws)
    assert "A12:D12" in _merged_ranges(ws)
    RangedWorksheetData(start_row=12, start_col=1, data=((11, 12),)).write(ws)
    assert "C12:D12" in _merged_ranges(ws)
    assert "A12:D12" not in _merged_ranges(ws)
    assert ws["A12"].value == 11
    assert ws["B12"].value == 12
    assert ws["C12"].value == "H"


def test_write_default_cell_borders_and_merged_outer_border_sync() -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None

    RangedWorksheetData(
        start_row=2,
        start_col=2,
        data=((1, 2), (3, 4)),
        columns=(("G", "A"), ("G", "B")),
        row_index=(("R", "1"), ("R", "2")),
    ).write(ws)

    assert ws["D2"].border.left.style == "thin"
    assert ws["D2"].border.top.style == "thin"
    assert ws["E2"].border.right.style == "thin"
    assert ws["E2"].border.top.style == "thin"
    assert ws["E2"].border.bottom.style == "thin"
    assert ws["E2"].border.left.style is None

    assert ws["B4"].border.top.style == "thin"
    assert ws["B5"].border.bottom.style == "thin"
    assert ws["B5"].border.left.style == "thin"
    assert ws["B5"].border.right.style == "thin"
    assert ws["B5"].border.top.style is None

    for row in (4, 5):
        for col in (4, 5):
            b = ws.cell(row=row, column=col).border
            assert (
                b.left.style,
                b.right.style,
                b.top.style,
                b.bottom.style,
            ) == ("thin", "thin", "thin", "thin")

    assert ws["B2"].border.left.style is None
