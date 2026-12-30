from decimal import Decimal
from typing import Annotated

import pandas as pd
from pydantic import BaseModel, BeforeValidator

from simple_facs_processor.utils.is_value_empty import is_value_empty

possible_statistics = [
    "mean",
    "geomean",
    "median",
    "rcv",
    "rsd",
    "cv",
    "sd",
    "events",
    "hpcv",
    "frequency_of_parent",
    "frequency_of_grandparent",
    "frequency_of_total",
]


class FACSStatistics(BaseModel):
    sample_name: str
    plate: int
    row: int
    col: int
    data: Annotated[
        Decimal | None,
        BeforeValidator(lambda v: v if not is_value_empty(v) else None),
    ]
    channel: str | None
    statistics: str
    gate: str



