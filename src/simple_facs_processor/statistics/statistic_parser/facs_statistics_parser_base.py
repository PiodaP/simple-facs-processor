from abc import ABC, abstractmethod
from collections.abc import Hashable
from pathlib import Path
from typing import Any, Literal

from openpyxl.utils.cell import get_column_letter
lazy import pandas as pd

from simple_facs_processor.statistics.statistic_parser.excel_style_callables import (
    list_view_stylizer,
    plate_view_stylizer,
)
lazy from simple_facs_processor.statistics.types import FACSStatistics
lazy from simple_facs_processor.utils.excel_data import (
    ExcelDataSheet,
    ExcelDataWorkbook,
    RangedWorksheetData,
)


class FACSStatisticsParserBase(ABC):
    def __init__(self):
        self._df: pd.DataFrame | None = None
        self._statistics_dtos: list[FACSStatistics] = []
        self._raw_data: list[tuple[Any, ...]] | None = None
        self._plate_view_ranged_excel_data: list[RangedWorksheetData] | None = None
        self._vertical_view_ranged_excel_data: list[RangedWorksheetData] | None = None
        self._horizontal_view_ranged_excel_data: list[RangedWorksheetData] | None = None

    @property
    def plate_view_ranged_excel_data(self) -> list[RangedWorksheetData]:
        if self._plate_view_ranged_excel_data is None:
            self._init_view_sheets()
        if self._plate_view_ranged_excel_data is None:
            raise ValueError("Plate view is still none after initialization.")
        return self._plate_view_ranged_excel_data

    @property
    def vertical_view_ranged_excel_data(self) -> list[RangedWorksheetData]:
        if self._vertical_view_ranged_excel_data is None:
            self._init_view_sheets()
        if self._vertical_view_ranged_excel_data is None:
            raise ValueError("Vertical view is still none after initialization.")
        return self._vertical_view_ranged_excel_data

    @property
    def horizontal_view_ranged_excel_data(self) -> list[RangedWorksheetData]:
        if self._horizontal_view_ranged_excel_data is None:
            self._init_view_sheets()
        if self._horizontal_view_ranged_excel_data is None:
            raise ValueError("Horizontal view is still none after initialization.")
        return self._horizontal_view_ranged_excel_data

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

    def _init_view_sheets(self) -> None:
        df = self.statistics_df
        df["data"] = df["data"].fillna("/")
        plate_views = []
        vertical_views = []
        horizontal_views = []
        last_vertical_view_end_col = 0
        last_horizontal_view_end_col = 0
        last_plate_view_end_col = 0
        for (channel, statistics, gate), statistics_df in df.groupby(
            ["channel", "statistics", "gate"],
            sort=True,
            dropna=False,
        ):
            vertical_view_ranged_data = self._prepare_list_view_ranged_excel_data(
                statistics_df,
                channel=channel,
                statistics=statistics,
                gate=gate,
                idx_col="col",
                last_written_col=last_vertical_view_end_col,
            )
            last_vertical_view_end_col = (
                vertical_view_ranged_data.total_col_length
                + last_vertical_view_end_col
                + 1
            )

            vertical_views.append(vertical_view_ranged_data)
            horizontal_view_ranged_data = self._prepare_list_view_ranged_excel_data(
                statistics_df,
                channel=channel,
                statistics=statistics,
                gate=gate,
                idx_col="row",
                last_written_col=last_horizontal_view_end_col,
            )
            last_horizontal_view_end_col = (
                horizontal_view_ranged_data.total_col_length
                + last_horizontal_view_end_col
                + 1
            )
            horizontal_views.append(horizontal_view_ranged_data)
            last_plate_view_end_row = 0
            longest_plate_length = 0
            for plate, plate_df in statistics_df.groupby("plate", sort=True):
                plate_view_ranged_excel_data = (
                    self._prepare_plate_view_ranged_excel_data(
                        plate_df,
                        channel=channel,
                        statistics=statistics,
                        gate=gate,
                        plate=plate,
                        last_written_col=last_plate_view_end_col,
                        last_written_row=last_plate_view_end_row,
                    )
                )
                longest_plate_length = max(
                    longest_plate_length, plate_view_ranged_excel_data.total_col_length
                )
                last_plate_view_end_row = (
                    last_plate_view_end_row
                    + plate_view_ranged_excel_data.total_row_length
                    + 1
                )
                plate_views.append(plate_view_ranged_excel_data)
            last_plate_view_end_col = last_plate_view_end_col + longest_plate_length + 1
        self._plate_view_ranged_excel_data = plate_views
        self._vertical_view_ranged_excel_data = vertical_views
        self._horizontal_view_ranged_excel_data = horizontal_views

    def _prepare_list_view_ranged_excel_data(  # noqa: PLR0913, PLR0917
        self,
        df: pd.DataFrame,
        channel: str | Hashable | None,
        statistics: str | Hashable,
        gate: str | Hashable,
        idx_col: Literal["row", "col"],
        last_written_col: int,
    ) -> RangedWorksheetData:
        list_view_df = df.pivot(  # noqa: PD010
            values="data",
            index=["plate", idx_col],
            columns="row" if idx_col == "col" else "col",
        )
        index_frame = list_view_df.index.to_frame()
        if idx_col == "row":
            index_frame[idx_col] = index_frame[idx_col].apply(
                lambda v: str(get_column_letter(v)),
            )
        elif idx_col == "col":
            transformed_header = [
                str(get_column_letter(col)) for col in list_view_df.columns
            ]
            list_view_df.columns = transformed_header
        index_frame = index_frame.rename(columns={idx_col: "IDX"})
        new_cols = ["IDX", *list_view_df.columns, "plate"]
        whole_df = pd.concat([index_frame, list_view_df], axis=1)
        whole_df = whole_df[new_cols]
        header_col = (
            f"{gate} {statistics}"
            if channel is None
            else f"{gate} {statistics} {channel}"
        )
        missing_cols = []
        expected_whole_cols = []
        if idx_col == "row" and len(whole_df) != 14:
            missing_cols = [x for x in range(1, 13) if x not in whole_df.columns]
            expected_whole_cols = ["IDX", *list(range(1, 13)), "plate"]
        elif idx_col == "col" and len(whole_df) != 10:
            row_letters = [str(get_column_letter(x)) for x in range(1, 9)]
            missing_cols = [x for x in row_letters if x not in whole_df.columns]
            expected_whole_cols = ["IDX", *row_letters, "plate"]
        if missing_cols:
            whole_df[missing_cols] = [["/"] * len(missing_cols)] * len(whole_df)
            whole_df = whole_df[expected_whole_cols]
        multiindex_new_cols = pd.MultiIndex.from_tuples(
            [(header_col, col) for col in whole_df.columns],
        )
        whole_df.columns = multiindex_new_cols
        whole_df = whole_df.fillna("/")
        ranged_data = RangedWorksheetData.from_pandas(
            whole_df,
            start_row=1,
            start_col=last_written_col + 1,
            write_with_columns=True,
            write_with_row_index=False,
            merge_index=True,
            include_df_row_index=False,
        )
        ranged_data.add_modification_func(list_view_stylizer)
        return ranged_data

    def _prepare_plate_view_ranged_excel_data(  # noqa: PLR0913, PLR0917
        self,
        df: pd.DataFrame,
        channel: str | Hashable | None,
        statistics: str | Hashable,
        gate: str | Hashable,
        plate: int | Hashable,
        last_written_col: int,
        last_written_row: int,
    ) -> RangedWorksheetData:
        header = f"Plate {plate} {gate} {statistics}"
        if channel is not None:
            header = header + f" {channel}"
        plate_df = df.pivot(values="data", index="row", columns="col")  # noqa: PD010
        index_frame = plate_df.index.to_frame()
        index_frame = index_frame.rename(columns={"row": "IDX"})
        plate_df = pd.concat([index_frame, plate_df], axis=1)
        if len(plate_df) != 8:
            current_rows = plate_df["IDX"].astype(int).unique()
            missing = [x for x in range(1, 9) if x not in current_rows]
            new_rows = pd.DataFrame(
                [["/"] * len(plate_df.columns)] * len(missing),
                columns=plate_df.columns,
            )
            new_rows["IDX"] = missing
            plate_df = pd.concat(
                [plate_df, new_rows], axis=0, ignore_index=True
            ).sort_values(["IDX"], ascending=True)

        if len(plate_df.columns) != 13:
            missing_cols = [x for x in range(1, 13) if x not in plate_df.columns]
            plate_df[missing_cols] = [["/"] * len(missing_cols)] * len(plate_df)
            sorted_cols = ["IDX", *list(range(1, 13))]
            plate_df = plate_df[sorted_cols]
        plate_df["IDX"] = plate_df["IDX"].apply(get_column_letter)
        new_cols = pd.MultiIndex.from_tuples(
            [(header, col) for col in plate_df.columns],
        )
        plate_df.columns = new_cols
        ranged_data = RangedWorksheetData.from_pandas(
            plate_df,
            start_row=last_written_row + 1,
            start_col=last_written_col + 1,
            write_with_columns=True,
            include_df_row_index=False,
            write_with_row_index=False,
        )
        ranged_data.add_modification_func(plate_view_stylizer)
        return ranged_data

    def write_to_sorted(self, save_path: Path | None = None) -> None:
        save_path = self._clean_sorted_save_path(save_path=save_path)
        raw_sheet = ExcelDataSheet("Statistics", sheet_index=1)
        plate_view_sheet = ExcelDataSheet("Plate View", sheet_index=2)
        vertical_view_sheet = ExcelDataSheet("Vertical View", sheet_index=3)
        horizontal_view_sheet = ExcelDataSheet("Horizontal View", sheet_index=4)
        workbook = ExcelDataWorkbook()
        raw_sheet.register_range(
            RangedWorksheetData(
                start_col=1,
                start_row=1,
                data=self.raw_data,
            )
        )
        for pv in self.plate_view_ranged_excel_data:
            plate_view_sheet.register_range(pv, warning_if_overlapping=False)
        for vv in self.vertical_view_ranged_excel_data:
            vertical_view_sheet.register_range(vv, warning_if_overlapping=False)
        for hv in self.horizontal_view_ranged_excel_data:
            horizontal_view_sheet.register_range(hv, warning_if_overlapping=False)
        workbook.register_sheet(raw_sheet)
        workbook.register_sheet(plate_view_sheet)
        workbook.register_sheet(vertical_view_sheet)
        workbook.register_sheet(horizontal_view_sheet)
        workbook.save(save_path)

    def _clean_sorted_save_path(self, save_path: Path | None) -> Path:
        if save_path is not None and save_path.suffix != ".xlsx":
            if save_path.is_dir():
                file_name = self._get_sorted_file_name(self.file_path.name)
                save_path = save_path / file_name
            elif save_path.is_file():
                file_name = self._get_sorted_file_name(save_path.name)
                save_path = save_path.parent / file_name
            elif not save_path.is_file():
                msg = f"Invalid save excel save path, it's neither a dir nor a file: {save_path}"
                raise ValueError(msg)
        elif save_path is None:
            file_name = self._get_sorted_file_name(self.file_path.name)
            save_path = self.file_path.parent / file_name
        return save_path

    def _get_sorted_file_name(self, file_name: str) -> str:
        name = file_name.split(".", maxsplit=1)[0]
        return f"{name}_SORTED.xlsx"
