from pathlib import Path
from typing import Any


class FACSDataRangedData:
    def __init__(
        self,
        start_col: int,
        start_row: int,
    ):
        """start_col and start_row are 1-based index."""
        self._start_col = start_col
        self._start_row = start_row
        self._end_row: int = start_row
        self._end_col = start_col
        self.data: list[list[Any]] = []


class FACSDataSheet:
    def __init__(
        self,
        sheet_name: str,
        order: int,
    ):
        self._sheet_name = sheet_name
        self._order = order
        self._data_patches: list[FACSDataRangedData] = []


class FACSDataWorkbook:
    def __init__(self, save_path: Path):
        self._save_path = save_path
        self.sheets = []
