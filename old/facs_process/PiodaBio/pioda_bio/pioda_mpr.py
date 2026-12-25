from pioda_bio.const import StatisticRawData,STANDARD_HEADER
import pandas as pd
from pioda_utils import AnchorNameWrapper
import re
from datetime import timedelta, datetime


class TecanRawData(StatisticRawData):
    def __init__(self, file_path):
        super().__init__(file_path)
        self.ori_df = self._getOri()
        self.standard_df = self._getStandard()
        self.sheet_plate = {}

    def _getOri(self):
        wb = pd.ExcelFile(self.file_path)
        try:
            sheets = [x for x in wb.sheet_names if re.findall(r'plate[\W_]*(\d+)', x, re.IGNORECASE)]
            determine_plate_by_time = False
            ori_data = {}
            time_order = []
            if not sheets:
                sheets = wb.sheet_names
                determine_plate_by_time = True
            for sheet in sheets:
                sheet_df = wb.parse(sheet, header=None)
                if sheet_df.empty:
                    continue
                plate = self.__getPlate(sheet, sheet_df.iloc[:7, :3])
                if determine_plate_by_time:
                    time_order.append(plate)
                ori_data[plate] = sheet_df
            if determine_plate_by_time:
                time_order = list(sorted(time_order))
                time_order = {x: i + 1 for i, x in enumerate(time_order)}
                ori_data = {time_order[x]: ori_data[x] for x in ori_data.keys()}
            order = list(sorted(ori_data.keys()))
            ori_data = {x: ori_data[x] for x in order}
        except Exception as e:
            raise e
        finally:
            wb.close()
        return ori_data


    def __getPlate(self, sheet_name, df=None):
        _match = re.findall(r'plate[\W_]*(\d+)', sheet_name, re.IGNORECASE)
        if _match:
            plate = _match[0]
            return int(plate)
        date_row, date_col = AnchorNameWrapper([r'Date:'], 'original name').dfGetAnchorPosition(df)
        time_row, time_col = AnchorNameWrapper([r'Time:'], 'original name').dfGetAnchorPosition(df)
        date = df.iloc[date_row][date_col + 1]
        time = df.iloc[time_row][time_col + 1]
        assert isinstance(date, datetime) and isinstance(time, str)
        h, m, s = time.split(':')
        time = timedelta(hours=int(h), minutes=int(m), seconds=int(s))
        time = date + time
        return time

    def _getStandard(self):

        standardized_df = pd.DataFrame()
        for plate, sheet_df in self.ori_df.items():
            sheet_df = sheet_df.copy()
            plate_modes = self.tecanMode(sheet_df)
            plate_melted_df = self.tecanPlateMelter(sheet_df, plate_modes, plate)
            if not standardized_df.empty:
                standardized_df = pd.concat([standardized_df, plate_melted_df], axis=0, ignore_index=True)
            else:
                standardized_df = plate_melted_df

        standardized_df = standardized_df.sort_values(by=['param', 'plate', 'plate_col', 'plate_row']).reset_index(
            drop=True)
        standardized_df['plate_col'] = standardized_df['plate_col'].astype(str)
        standardized_df = standardized_df[STANDARD_HEADER]
        return standardized_df

    def tecanMode(self, df: pd.DataFrame) -> dict[str, tuple[int, int]]:
        modes = df.loc[df.isin(['Mode']).any(axis=1)].copy().dropna(axis=1)
        modes = modes.iloc[:, 1].to_dict()
        modes = {value: key for key, value in modes.items()}
        spacers = [x for x in modes.values()]
        for mode, spacer in modes.items():
            try:
                modes[mode] = (spacer, spacers[spacers.index(spacer) + 1] - 1)
            except:
                modes[mode] = (spacer, -1)
        return modes

    def tecanPlateMelter(self, df: pd.DataFrame, modes: dict, plate: int) -> pd.DataFrame:
        melted_plate_df = pd.DataFrame()
        plate_anchor = ["<>"]
        plate_row_anchor = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']
        for mode, spacer in modes.items():
            mode_df = df.iloc[spacer[0]:spacer[1], :].copy().reset_index(drop=True)
            plate_header_index = mode_df.loc[mode_df.isin(plate_anchor).any(axis=1)].index[
                -1]  # This one ensures only the last anchor in a mode is selected, so no worry about absorbtion test.
            plate_df = mode_df.iloc[plate_header_index + 1:, :].reset_index(drop=True)
            plate_df.columns = mode_df.iloc[plate_header_index, :].tolist()
            plate_df.dropna(axis=1, how='all', inplace=True)
            plate_df.dropna(axis=0, how='all', inplace=True)
            plate_df = plate_df.loc[plate_df['<>'].isin(plate_row_anchor)]
            melted_df = plate_df.melt(id_vars='<>', var_name='plate_col', value_name='data')
            melted_df['plate_col'] = melted_df['plate_col'].astype(int)
            melted_df['plate'], melted_df['param'] = plate, mode
            melted_df.rename(columns={'<>': 'plate_row'}, inplace=True)
            melted_df['data'] = pd.to_numeric(melted_df['data'], errors='coerce')
            if melted_plate_df.empty:
                melted_plate_df = melted_df
            else:
                melted_plate_df = pd.concat([melted_plate_df, melted_df], axis=0, ignore_index=True)
        melted_plate_df[['gate', 'channel']] = pd.NA
        return melted_plate_df