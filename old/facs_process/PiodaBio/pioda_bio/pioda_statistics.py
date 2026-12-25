import csv
import os
import re

import pandas as pd
from openpyxl.utils import get_column_letter
from pioda_utils import SheetBuilder, writeToExcel

from pioda_bio.const import *
from pioda_bio.pioda_fcm import CytoflexRawData
from pioda_bio.pioda_mpr import TecanRawData


def merge_header_for_plate_and_list_views(excel_sheet, position, df):
    target_range = excel_sheet.range(position)
    outer_header_row_range = excel_sheet.range(position).resize(1, len(df.columns))
    start_cell = outer_header_row_range(1, 1)
    last_col = outer_header_row_range.columns.count

    for j in range(1, last_col + 1):
        current_cell = outer_header_row_range(1, j)
        next_cell = outer_header_row_range(1, j + 1) if j < last_col else None
        if next_cell is None or current_cell.value != next_cell.value:
            if current_cell != start_cell:
                excel_sheet.range(start_cell, current_cell).api.Merge()
            start_cell = next_cell


class PiodaStatistics:
    def __init__(self, file_path):
        self.file_path = file_path
        self.machine = self.__getMachine(file_path)
        self.standard_df = None
        self.ori_df = None
        self.sheets_data = []

    def getSorted(self):
        self.plate_views = self._plate_views()
        self.vertical_list_views, self.horizontal_list_views = self._list_views()
        if isinstance(self.ori_df, dict):
            self.sheets_data = [
                SheetBuilder(f"Plate {k} Stat", "A1", v) for k, v in self.ori_df.items()
            ] + self.sheets_data
        else:
            self.sheets_data = [
                SheetBuilder("Stat", "A1", self.ori_df)
            ] + self.sheets_data

    def save(self, save_path: str = None, exclude_sheets: list[str] = None, wb=None):
        """
        Save the original data, plate list and two list view list to an excel file.
        Original data's sheet is appended inside of this function, the plate list and two list view list are
        appended in the _plate_views() and _list_views() function.
        :param save_path: the path to save the excel file, string type. If None, save to the same path with _sorted as suffix.
        :param exclude_sheets: A list of sheet name(string type), the sheets to exclude from the excel file.
        :param wb: A xlwings workbook object. If None, create a new workbook. If not None, the sheet and data will be appended to that workbook.
        """
        if len(self.sheets_data) == 0:
            return
        if save_path is None:
            file_name = os.path.basename(self.file_path)
            file_name = file_name.split(".")[0] + "_SORTED.xlsx"
            save_path = os.path.join(os.path.dirname(self.file_path), file_name)

        write_data = (
            self.sheets_data
            if exclude_sheets is None
            else [
                x
                for x in self.sheets_data
                if not any(re.match(x.sheet, y, re.IGNORECASE) for y in exclude_sheets)
            ]
        )
        writeToExcel(save_path, write_data, wb)

    def getSheetNames(self):
        return list({x.sheet: "" for x in self.sheets_data}.keys())

    def __getMachine(self, file_path):
        if ".csv" in os.path.basename(file_path):
            return self.__csvFileMatchMachine(file_path)
        elif ".xlsx" in os.path.basename(file_path):
            return self.__xlsxFileMatchMachine(file_path)
        else:
            raise TypeError(
                "PiodaStatistics.getMachine: file must be a csv or xlsx file!"
            )

    def __csvFileMatchMachine(self, file_path):
        validators = MACHINE_VALIDATORS["csv"]
        with open(file_path, encoding="utf-8") as f:
            csv_reader = csv.reader(f)
            for i, row in enumerate(csv_reader):
                if i > 5:
                    return None
                for validator in validators:
                    machine = self.__machineValidation(row, validator)
                    if machine is not None:
                        return machine

    def __xlsxFileMatchMachine(self, file_path):
        validators = MACHINE_VALIDATORS["xlsx"]
        df = pd.read_excel(file_path, header=None, nrows=5)
        for validator in validators:
            machine = self.__machineValidation(df, validator)
            if machine is not None:
                return machine
        return None

    def __machineValidation(
        self, check_obj: pd.DataFrame | list, validator: AnchorNameWrapper
    ):
        if isinstance(check_obj, list):
            mask = pd.Series(check_obj).map(
                lambda x: validator.simpleMatch(str(x)) is not None
            )
            if mask.isin([True]).any():
                return validator.name
            else:
                return None
        elif isinstance(check_obj, pd.DataFrame):
            mask = check_obj.map(lambda x: validator.simpleMatch(str(x)) is not None)
            if mask.isin([True]).any().any():
                return validator.name
            else:
                return None
        else:
            raise NotImplementedError(
                f"PiodaStatistics.machineValidation: {type(check_obj)} is not supported"
            )

    def _plate_views(self) -> dict[str, pd.DataFrame]:
        df = self.standard_df.copy()
        plate_dfs = []
        gate_param_count = 0
        group = ["gate", "param"] if df["gate"].notna().any() else ["param"]
        for gate_param, gate_param_df in df.groupby(group):
            plate_count = 0
            for plate, plate_df in gate_param_df.groupby("plate"):
                if len(gate_param) == 2:
                    outer_header = f"Plate{plate}_{gate_param[0]} {gate_param[1]}"
                else:
                    outer_header = f"Plate{plate}_{gate_param[0]}"
                plate_excel_col_map = get_column_letter(gate_param_count * 15 + 1)
                plate_excel_row_map = plate_count * 13 + 1
                plate_count += 1
                plate_view_df = self.__getPlate(plate_df, outer_header)
                self.sheets_data.append(
                    SheetBuilder(
                        "Plate View",
                        f"{plate_excel_col_map}{plate_excel_row_map}",
                        plate_view_df,
                        other_process_func=merge_header_for_plate_and_list_views,
                    )
                )
                plate_dfs.append(plate_view_df)
            gate_param_count += 1
        return [plate_dfs]

    def __getPlate(self, _df: pd.DataFrame, outer_header):
        rows = ["A", "B", "C", "D", "E", "F", "G", "H"]
        cols = [str(x + 1) for x in range(12)]
        t = pd.DataFrame(columns=cols, index=rows)
        t.fillna(value="/", inplace=True)

        for _row, _row_df in _df.groupby("plate_row"):
            t.loc[_row:_row, tuple(_row_df["plate_col"])] = [x for x in _row_df["data"]]
        t["IDX"] = rows
        t = t[["IDX"] + cols]
        _new_col = pd.MultiIndex.from_product([[outer_header], t.columns])
        t.columns = _new_col
        return t

    def _list_views(self) -> dict[dict[str, pd.DataFrame]]:
        df = self.standard_df.copy()
        vertical_sheet_name = "V List"
        horizontal_sheet_name = "H List"
        list_views = {"vertical": [], "horizontal": []}
        gate_param_counter = 0
        group = ["gate", "param"] if df["gate"].notna().any() else ["param"]
        for gate_param, gate_param_df in df.groupby(group):
            if len(gate_param) == 2:
                outer_header = f"{gate_param[0]} {gate_param[1]}"
            else:
                outer_header = f"{gate_param[0]}"
            vertical_list = self.__getList(
                gate_param_df, "plate_col", "plate_row", outer_header
            )
            horizontal_list = self.__getList(
                gate_param_df, "plate_row", "plate_col", outer_header
            )
            vertical_list_excel_position = (
                get_column_letter(
                    gate_param_counter * (len(vertical_list.columns) + 3) + 1
                )
                + "1"
            )
            horizontal_list_excel_position = (
                get_column_letter(
                    gate_param_counter * (len(horizontal_list.columns) + 3) + 1
                )
                + "1"
            )
            list_views["vertical"].append(vertical_list)
            self.sheets_data.append(
                SheetBuilder(
                    vertical_sheet_name,
                    vertical_list_excel_position,
                    vertical_list,
                    other_process_func=merge_header_for_plate_and_list_views,
                )
            )
            list_views["horizontal"].append(horizontal_list)
            self.sheets_data.append(
                SheetBuilder(
                    horizontal_sheet_name,
                    horizontal_list_excel_position,
                    horizontal_list,
                    other_process_func=merge_header_for_plate_and_list_views,
                )
            )
            gate_param_counter += 1
        return list_views["vertical"], list_views["horizontal"]

    def __getList(
        self, df: pd.DataFrame, row_col: str, col_col: str, outer_header: str
    ):
        cols = (
            ["IDX"]
            + df[col_col].sort_values(ascending=True).unique().tolist()
            + ["plate"]
        )
        _list_df = pd.DataFrame()
        for col_grouped_df in df.groupby(row_col):
            pivot_df = col_grouped_df[1].pivot_table(
                index=["plate", row_col],
                columns=col_col,
                values="data",
                aggfunc="first",
            )
            pivot_df = pivot_df.reset_index()
            if _list_df.empty:
                _list_df = pivot_df.copy()
            else:
                _list_df = pd.concat([_list_df, pivot_df], axis=0)
            _list_df = _list_df.sort_values(by=["plate", row_col])

        _list_df.rename(columns={row_col: "IDX"}, inplace=True)
        _list_df = _list_df[cols]
        _list_df.columns.name = None
        _list_df.reset_index(inplace=True, drop=True)
        _list_df = _list_df.astype(str)
        _list_df.replace("nan", "/", inplace=True)
        _new_col = pd.MultiIndex.from_product([[outer_header], _list_df.columns])
        _list_df.columns = _new_col
        return _list_df


class PiodaDataMagic(PiodaStatistics):
    def __init__(self, file_path):
        super().__init__(file_path)
        self._getData()

    def _getData(self):
        if self.machine == "tecan":
            pkg = TecanRawData(self.file_path)
        elif self.machine == "cytoflex":
            pkg = CytoflexRawData(self.file_path)

        else:
            raise TypeError(
                "PiodaMPR.__getData: machine is Not supported or Raw data has been changed!"
            )

        self.standard_df, self.ori_df = pkg.standard_df, pkg.ori_df
