from abc import ABC, abstractmethod
from pathlib import Path
from typing import Any

from openpyxl.utils.cell import get_column_letter
lazy import pandas as pd

lazy from simple_facs_processor.statistics.types import FACSStatistics
lazy from simple_facs_processor.utils.excel_data import (
    ExcelDataSheet,
    RangedWorksheetData,
)


class FACSStatisticsParserBase(ABC):
    def __init__(self):
        self._df: pd.DataFrame | None = None
        self._statistics_dtos: list[FACSStatistics] = []
        self._raw_data: list[tuple[Any, ...]] | None = None
        self._plate_view_sheet: ExcelDataSheet | None = None
        self._vertical_view_sheet: ExcelDataSheet | None = None
        self._horizontal_view_sheet: ExcelDataSheet | None = None

    @property
    @abstractmethod
    def file_path(self) -> Path: ...

    @abstractmethod
    def parse(
        self,
        rows: list[tuple[Any, ...]],
    ) -> list[FACSStatistics]: ...

    @abstractmethod
    def read_raw(self, path: Path) -> list[tuple[Any, ...]]: ...

    @classmethod
    @abstractmethod
    def machine_classifier(
        cls,
        file_path: Path,
        head_rows: list[tuple],
    ) -> bool:
        """Takes first 5 rows and recognize if it belongs to the parser."""

    @property
    def raw_data(self) -> list[tuple[Any, ...]]:
        if self._raw_data is None:
            self._raw_data = self.read_raw(self.file_path)
        return self._raw_data


    def reconstruct(self) -> ExcelDataSheet:
        ranged_data = RangedWorksheetData(start_col=1, start_row=1, data=self.raw_data)
        ranged_data.set_default_data_cell_stylizer(None)
        sheet_data = ExcelDataSheet(sheet_name="Statistics")
        sheet_data.register_range(ranged_data)
        return sheet_data

    @property
    def statistics(self) -> list[FACSStatistics]:
        if len(self._statistics_dtos) == 0:
            self._statistics_dtos = self.parse(self.raw_data)
        return self._statistics_dtos

    @property
    def statistics_df(self) -> pd.DataFrame:
        if self._df is None:
            data = [d.model_dump() for d in self.statistics]
            self._df = pd.DataFrame(data)
        return self._df

    def _compile_view_sheets(self):
        df = self.statistics_df
        plate_views = []
        vertical_view: pd.DataFrame | None = None
        horizontal_view: pd.DataFrame | None = None
        df["row"] = df["row"].apply(get_column_letter)
        for plate, plate_df in df.groupby("row", sort=True):
            plate_view_df = plate_df.pivot_table(
                values="data", index="row", columns="col"
            )
