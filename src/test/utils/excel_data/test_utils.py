"""Unit tests for pure helper utilities in ``excel_data.utils``."""

from __future__ import annotations

from datetime import UTC, datetime, time

import pandas as pd
import pytest

from simple_facs_processor.utils.excel_data.types import Range
from simple_facs_processor.utils.excel_data.utils import (
    group_level_spans,
    ranges_overlap,
    resolve_option,
    sanitize_cell_value,
    subtract_range,
    validate_sheet_name,
)


@pytest.mark.parametrize(
    ("lower", "higher", "expected"),
    [
        (True, False, True),
        (False, True, False),
        (None, False, False),
        (None, True, True),
        (None, None, True),
    ],
)
def test_resolve_option_precedence(
    *,
    lower: bool | None,
    higher: bool | None,
    expected: bool,
) -> None:
    assert resolve_option(lower=lower, higher=higher) is expected


@pytest.mark.parametrize(
    "bad_name",
    [
        "",
        "a" * 32,
        "bad:name",
        "bad\\name",
        "bad/name",
        "bad?name",
        "bad*name",
        "bad[name]",
        "'leading",
        "trailing'",
    ],
)
def test_validate_sheet_name_rejects_invalid_names(bad_name: str) -> None:
    with pytest.raises(ValueError, match="sheet name"):
        validate_sheet_name(bad_name)


def test_validate_sheet_name_accepts_valid_name() -> None:
    validate_sheet_name("Summary_2026 (Plate 1)")


def test_sanitize_cell_value_handles_na_nan_and_timezones() -> None:
    assert sanitize_cell_value(None) is None
    assert sanitize_cell_value(pd.NA) is None
    assert sanitize_cell_value(pd.NaT) is None
    assert sanitize_cell_value(float("nan")) is None

    naive_dt = sanitize_cell_value(datetime(2026, 12, 28, 10, 30, tzinfo=UTC))
    assert naive_dt == datetime(2026, 12, 28, 10, 30)  # noqa: DTZ001
    assert naive_dt.tzinfo is None

    naive_ts = sanitize_cell_value(pd.Timestamp("2026-12-28 14:45:00", tz="UTC"))
    assert naive_ts == datetime(2026, 12, 28, 14, 45)  # noqa: DTZ001
    assert naive_ts.tzinfo is None

    naive_time = sanitize_cell_value(time(8, 15, tzinfo=UTC))
    assert naive_time == time(8, 15)
    assert naive_time.tzinfo is None


def test_ranges_overlap_and_subtract_range() -> None:
    merged = Range(1, 1, 1, 5)
    assert ranges_overlap(merged, Range(1, 1, 4, 6))
    assert not ranges_overlap(merged, Range(2, 2, 1, 5))

    # Right-side overlap leaves A1:C1
    assert subtract_range(merged, Range(1, 1, 4, 5)) == [Range(1, 1, 1, 3)]
    # Middle overlap leaves A1:B1 and D1:E1
    assert subtract_range(merged, Range(1, 1, 3, 3)) == [
        Range(1, 1, 1, 2),
        Range(1, 1, 4, 5),
    ]
    # Full overlap leaves nothing
    assert subtract_range(merged, Range(1, 1, 1, 5)) == []


def test_group_level_spans_none_continuation_and_parent_bounds() -> None:
    levels = [
        ("1", "a"),
        (None, "a"),
        ("2", "a"),
    ]
    lvl0 = group_level_spans(levels, 0, [(0, 2)])
    assert lvl0 == [(0, 1, "1"), (2, 2, "2")]
    lvl1 = group_level_spans(levels, 1, [(s, e) for s, e, _ in lvl0])
    assert lvl1 == [(0, 1, "a"), (2, 2, "a")]
