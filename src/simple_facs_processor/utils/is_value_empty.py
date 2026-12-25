from typing import Any

import pandas as pd


def is_value_empty(value: Any) -> bool:
    return bool(
        value is None
        or pd.isna(value)
        or (
            isinstance(value, str)
            and (
                value.strip() == ""
                or value.strip()
                in {
                    "/",
                    "\\",
                    "N/A",
                    "N\\A",
                }
            )
        )
    )
