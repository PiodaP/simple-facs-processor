import os.path
from functools import reduce
import pandas as pd
import numpy as np
from pioda_utils import SheetBuilder, writeToExcel, AnchorNameWrapper

from PiodaFuseTools import FuseDataGeneralSettings, ParseName, gating_order, para_order
from PiodaFuseTools.FuseCell.FuseStatistics import FuseStatistics
from PiodaFuseTools.FuseCell.FusePlan import FuseCellPlan, planMappingGen
from openpyxl.utils import column_index_from_string, get_column_letter
from PiodaFuseTools.FuseConst.FuseAssayConstant import fetchNormalizedData
from decimal import Decimal, ROUND_HALF_UP


def temp_part_parser(part_string: str|int):
    if isinstance(part_string, int):
        return part_string
    if part_string.isnumeric():
        return int(part_string)
    return int(part_string.replace("PART", "").strip())


def gating_para_sort_key(data_col:str) -> tuple[int, int]:
    _, gating, para = [x.strip() for x in data_col.split("|")]
    gating_index = gating_order.index(gating)
    para_index = para_order.index(para)
    return (para_index, gating_index)

def to_significant_string(
    number: Decimal, digits_if_gt_one: int = 2, digits_if_lt_one: int = 3
) -> str:
    if not isinstance(number, Decimal):
        raise TypeError(f"Can only process Decimal type, got {type(number)}")

    # Handle zero cleanly
    if number.is_zero():
        return "0.0"

    # Determine significant figures using absolute value magnitude (adjusted >= 0 means >= 1)
    sig_figs = int(digits_if_gt_one) if abs(number).adjusted() >= 0 else int(digits_if_lt_one)

    # Calculate quantum and apply rounding map universally
    rounding_map = Decimal("1").scaleb(number.adjusted() - sig_figs + 1)
    rounded = number.quantize(rounding_map, rounding=ROUND_HALF_UP)
    
    # Universal Fixed-Point String Formatting (Suppresses scientific notation)
    raw_str = f"{rounded:f}"

    # Handle custom decimal tracking rules
    if "." in raw_str:
        left, right = raw_str.split(".")
        # Rule 1: If the decimal part is all zeros, preserve exactly one zero (e.g., 12.0000 -> 12.0)
        if all(c == "0" for c in right):
            return f"{left}.0"
        
        # Rule 2: Clean up trailing zeros from active decimals (e.g., 0.000220 -> 0.00022)
        right_clean = right.rstrip("0")
        return f"{left}.{right_clean}"
    return raw_str

class FuseResult:
    settings = FuseDataGeneralSettings

    def __init__(self, plan_path: str = None, stat_paths: list[str] = None, group: str = None):
        self.redo = False
        self.plan = FuseCellPlan(plan_path, group)
        self.stats = reduce(lambda x, y: x + y, [FuseStatistics(path, group) for path in stat_paths])
        self.stats.getSorted()
        self.standard_df, self.redundant_data, self.redundant_plan = self.__mergePlanAndStats()
        self.result_sheets = self.__constructExcelSheets()

    def __constructExcelSheets(self):
        self.sorted_data_cols = self.__constructDataCols()
        self.sorted_assayInfo_col = self.__constructAssayInfo()
        result_sheets = self.__resultSheet()
        stats_sheets = [x for x in self.stats.sheets_data if 'List' not in x.sheet]
        return stats_sheets + result_sheets

    def __mergePlanAndStats(self):
        plan_df = self.plan.dilution_df.copy()
        statistic_df = self.stats.standard_df.copy()
        # statistic_df.to_excel("statistic_df_itreg.xlsx")
        statistic_df['gate'] = statistic_df['gate'].map(
            lambda x: x if str(x) == 'nan' else x.replace('+', '+/').replace('-', '-/').rstrip('/'))
        param_alias = self.settings.param_alias
        statistic_df['param'] = statistic_df['param'].map(lambda x: self.__renameParam(x, param_alias))
        # Normalize the position index of plan_df
        plan_df['merge_helper_position_idx'] = plan_df['position_idx'].apply(
            lambda x: int(x) if str(x).isnumeric() else int(column_index_from_string(x)))
        # Normalize the plate_col and plate_row of statistic_df, plate_row should be all str in the original, convert it with column_index_from_string from openpyxl
        statistic_df['merge_helper_plate_col'] = statistic_df['plate_col'].astype(int)
        statistic_df['merge_helper_plate_row'] = statistic_df['plate_row'].apply(
            lambda x: int(column_index_from_string(x)))

        # Build merge helper
        plan_df['merge_helper_horizontal'] = plan_df.loc[
            plan_df['orientation'] == 'horizontal', 'merge_helper_position_idx']
        plan_df['merge_helper_vertical'] = plan_df.loc[
            plan_df['orientation'] == 'vertical', 'merge_helper_position_idx']
        statistic_df['merge_helper_horizontal'] = statistic_df['merge_helper_plate_row']
        statistic_df['merge_helper_vertical'] = statistic_df['merge_helper_plate_col']
        res_df = None
        unused_plan = None
        for i in range(plan_df.shape[0]):
            plan_record = plan_df.iloc[i:i + 1, :]
            orientation = plan_record["orientation"].tolist()[0]
            if orientation == 'horizontal':
                statistic_fetch_col = 'merge_helper_horizontal'
                conc_col = 'merge_helper_plate_col'
                mapping_idx_col = 'plate_row'
            elif orientation == 'vertical':
                statistic_fetch_col = 'merge_helper_vertical'
                conc_col = 'merge_helper_plate_row'
                mapping_idx_col = 'plate_col'
            else:
                raise NotImplementedError(f'FuseResult.mergePlanAndStats: Unsupported orientation: {orientation}')
            plan_record.loc[:, statistic_fetch_col] = plan_record[statistic_fetch_col].astype(int)
            temp_df = pd.merge(plan_record, statistic_df, how='inner', on=[statistic_fetch_col, 'plate'])
            
            if temp_df.empty:
                if unused_plan is None:
                    unused_plan = plan_record
                else:
                    unused_plan = pd.concat([unused_plan, plan_record])
                continue
            temp_df['conc'] = temp_df[conc_col]
            # Build a list of fetching rows based on start and end

            temp_df = self.__handleStartEnd(temp_df)
            self.__handleConc(temp_df)
            temp_df['mapping_loc'] = temp_df[['plate', mapping_idx_col]].apply(
                lambda x: f'{x["plate"]}-{x[mapping_idx_col]}', axis=1)
            
            if res_df is None:
                res_df = temp_df
            else:
                res_df = pd.concat([res_df, temp_df])
        cols = res_df.columns.tolist()
        cols = [x for x in cols if 'merge_helper' not in x]
        res_df = res_df[cols]
        redundant_check_cols = ['plate', 'plate_row', 'plate_col', 'assay_obj', 'gate', 'param', 'channel']
        redundant_check = res_df[redundant_check_cols + ['mapping_loc']]
        redundant_check = pd.merge(statistic_df, redundant_check, on=redundant_check_cols, how='outer')
        redundant_check = redundant_check.loc[redundant_check['mapping_loc'].isnull()]
        redundant_check['mapping'] = redundant_check['plate'].astype(str) + '-' + redundant_check['plate_row'].astype(
            str) + redundant_check['plate_col'].astype(str)
        redundant_check = redundant_check.drop(['mapping_loc', 'plate', 'plate_row', 'plate_col'], axis=1)
        return res_df, redundant_check, unused_plan

    def __renameParam(self, param, param_alias: list[AnchorNameWrapper]):
        res = [x.simpleMatch(param) for x in param_alias if x.simpleMatch(param) is not None]
        if res:
            assert len(res) == 1
            return res[0]
        else:
            return param

    def __handleStartEnd(self, df: pd.DataFrame):
        _start = df['start'].tolist()[0]
        _end = df['end'].tolist()[0]
        if str(_start).isalpha():
            _start = column_index_from_string(_start)
        _start = int(_start) if int(_start) != 0 else df['conc'].min()
        if str(_end).isalpha():
            _end = column_index_from_string(_end)
        _end = int(_end) if int(_end) != 0 else df['conc'].max()
        if _start > _end:
            c = _start
            _start = _end
            _end = c
        fetch_rows = list([x for x in range(_start, _end + 1)])
        return df[df['conc'].isin(fetch_rows)]

    def __handleConc(self, df: pd.DataFrame):
        max_conc = df['working_conc'].tolist()[0]
        max_conc = self.__handleDecimalConc(max_conc)
        single_repeat = df['single_repeat'].tolist()[0]
        single_repeat = True if single_repeat == 'True' else False
        if single_repeat:
            df['conc'] = max_conc
            return df

        serial_dilution_factor = Decimal(df['serial_dilution_factor'].tolist()[0])
        serial_dilution_orientation = df['serial_dilution_orientation'].tolist()[0]
        conc_list = sorted(df['conc'].tolist())
        min_conc = min(conc_list)
        delta = min_conc - Decimal(1)
        conc_dict = {x: self.__handleDecimalConc(max_conc / (serial_dilution_factor ** (x - delta - Decimal(1)))) for x in
                     conc_list}
        if serial_dilution_orientation == 'bigger':
            reverse_key_set = {k: v for k, v in zip(conc_list, sorted(conc_list, reverse=True))}
            conc_dict = {reverse_key_set[k]: v for k, v in conc_dict.items()}

        special_neg_position = df['special_neg_position'].tolist()[0]
        if special_neg_position != 'None':
            if special_neg_position == '-1':
                changing_conc = list(conc_dict.keys())[-1]
                conc_dict[changing_conc] = Decimal(0.0)
            else:
                raise NotImplementedError(
                    f'FuseResult.__handleConc: Unsupported special_neg_position: {special_neg_position}! File: {self.plan.file_info.file_name}')

        df['conc'] = df['conc'].map(conc_dict)
        # if any(x == Decimal(0.0) for x in conc_dict.values()):
        #     print(self.__handleDecimalConc(max_conc / (serial_dilution_factor ** (Decimal(11) - delta - Decimal(1))), debug=True))
        return df

    def __handleDecimalConc(self, conc:Decimal, debug=False):
        # conc = '{:.20f}'.format(float(conc))
        # if '.' not in conc:
        #     raise ValueError(f'FuseResult.__handleDecimalConc: Invalid conc: {conc}, conc should be a float number')
        # decimal_part = conc.split('.')[1]
        # if len(decimal_part) == 1:
        #     return float(conc)
        # if len(decimal_part) > 5:
        #     if all(x == '0' for x in decimal_part[:-1]):
        #         if not conc.split('.')[0].strip() == '0':
        #             return round(float(conc), 1)
        #     if all(x == '9' for x in decimal_part[:-1]):
        #         return round(float(conc), 1)
        # first_non_zero_idx = next(i for i, c in enumerate(decimal_part) if c != '0')
        try:
            sig_string = to_significant_string(conc)
            return Decimal(sig_string)
        except Exception as e:
            print("sig_string: ",sig_string)
            print(f"Can't convert {conc} to decimal.", e)
        return np.nan

    def __resultSheet(self):
        data_cols = self.sorted_data_cols.copy()
        assay_info_col: pd.DataFrame = self.sorted_assayInfo_col.copy()
        assay_info_col['mapping_loc'] = assay_info_col['mapping_loc'].map(lambda x: f' {x}')
        assay_info_multilevel = pd.MultiIndex.from_tuples([('Assay Info', x) for x in assay_info_col.columns])
        assay_info_col.columns = assay_info_multilevel
        sheets = ['Summary', 'Normalized']
        # sheets = ['Summary', 'Normalized'] if not self.redo else ["Summary_redo", "Normalized_redo"]
        res = []
        assay_info_start_col = 1
        assay_info_start_position = 'A1'
        normalized_info_fetch_cols = [('Assay Info',x) for x in ['control_type','primary_id', 'secondary_id', 'protein_description','blocker', 'co_stimulant', 'co_assay_object', 'note']]
        normalized_info_fetch_cols = [x for x in normalized_info_fetch_cols if x in assay_info_col.columns]
        for sheet in sheets:
            assay_info_to_excel = assay_info_col if sheet == 'Summary' else assay_info_col[normalized_info_fetch_cols]
            assay_info_col_len = assay_info_to_excel.shape[1]
            if self.redo:
                if sheet == 'Normalized' or "Normalized_redo":
                    res.append(SheetBuilder(sheet, assay_info_start_position, assay_info_to_excel, handleAssayInfoInExcel))
                elif sheet == 'Summary' or "Summary_redo":
                    res.append(SheetBuilder(sheet, assay_info_start_position, assay_info_to_excel, handleAssayInfoInExcel_simple))
            else:
                res.append(SheetBuilder(sheet, assay_info_start_position, assay_info_to_excel, handleAssayInfoInExcel_simple))
            op_data_cols = data_cols[sheet.replace("_redo", "")]
            total_len = assay_info_start_col - 1 + assay_info_col_len
            sorted_second_levels = sorted(op_data_cols, key=gating_para_sort_key)
            for second_level in sorted_second_levels:
                data_df = op_data_cols[second_level]
                data_df_col_len = data_df.shape[1]
                data_df_multilevel = pd.MultiIndex.from_tuples([(second_level, x) for x in data_df.columns])
                data_df.columns = data_df_multilevel
                data_col_position = get_column_letter(total_len + 1) + '1'
                res.append(SheetBuilder(sheet, data_col_position, data_df, handleDataInExcel))
                total_len = total_len + data_df_col_len + 1
        if not self.redundant_data.empty:
            res.append(SheetBuilder('Redundant', 'A1', self.redundant_data))
        if self.redundant_plan is not None:
            res.append(SheetBuilder('Redundant Plan', 'A1', self.redundant_plan))
        return res

    def __constructAssayInfo(self):
        fetch_cols = ['control_type', 'project_id', 'primary_id', 'secondary_id', 'protein_description', 'blocker',
             'co_stimulant', 'co_assay_object', 'mapping_loc', 'part', 'note']
        
        df = self.standard_df[fetch_cols].copy()
        df = df.drop_duplicates(subset=['mapping_loc']).reset_index(drop=True)
        df = self.__sortByPlanOrder(df).reset_index(drop=True)
        cols_to_drop = df.columns[df.isin(['N/A']).all()].tolist() + ['project_id']
        df = df.drop(cols_to_drop, axis=1)
        return df

    def __constructDataCols(self):
        df = self.standard_df[
            ['control_type', 'assay_obj', 'gate', 'param', 'conc', 'unit', 'plate', 'data', 'single_repeat',
             'mapping_loc']].copy()
        df['data_col_name'] = df.apply(lambda x: self.__constructDataColName(x['assay_obj'], x['gate'], x['param']),
                                       axis=1)
        do_normalization = any([(x in ["P", "N"]) for x in df["control_type"].tolist()])
        df['sheet_conc'] = df['conc'].apply(lambda x: f"{x:.10f}".rstrip('0') if not all(
            x == '0' for x in f"{x:.10f}".split('.')[1]) else f'{x:.1f}') + '(' + df['unit'] + ')'
        df['pivot_index'] = df['mapping_loc']
        df: pd.DataFrame = df.drop(['assay_obj', 'gate', 'param', 'unit'], axis=1).reset_index(drop=True)
        res = {'Summary': {}, 'Normalized': {}}
        for data_col, data_df in df.groupby('data_col_name'):
            last_pos = None
            last_neg = None
            summary_data_df = None
            normalized_data_df = None
            group_plate_dfs = data_df.groupby('plate')
            min_plate = data_df['plate'].min()
            first_pos_df = None
            first_neg_df = None
            for plate, plate_df in group_plate_dfs:
                if first_pos_df is None and 'P' in plate_df['control_type'].tolist():
                    first_pos_df = plate_df
                    first_pos_df = first_pos_df.loc[(first_pos_df["control_type"]=="P")&(first_pos_df["data"].notna()),:]
                    first_pos_df = first_pos_df.sort_values(by='conc', ascending=False)
                    last_pos = first_pos_df["data"].values[0]
                if first_neg_df is None and 'N' in plate_df['control_type'].tolist():
                    first_neg_df = plate_df
                    first_neg_df = first_neg_df.loc[(first_neg_df["control_type"]=="N")&(first_neg_df["data"].notna()),:]
                if first_pos_df is not None and first_neg_df is not None:
                    break
            if first_pos_df is None or first_neg_df is None:
                raise TypeError(f"Can't initiate normalization at {data_col}")
            
            for plate, plate_df in group_plate_dfs:
                if plate == min_plate:
                    if last_pos is None:
                        _, last_pos, _ = fetchNormalizedData(first_pos_df, last_pos, last_neg,
                                                                              self.plan.file_info.group,
                                                                              self.plan.file_info.assay,
                                                                              self.plan.file_info.assayObj,
                                                                              self.plan.file_info.note)
                    if last_neg is None:
                        _,_,last_neg = fetchNormalizedData(first_neg_df, last_pos, last_neg,
                                                                              self.plan.file_info.group,
                                                                              self.plan.file_info.assay,
                                                                              self.plan.file_info.assayObj,
                                                                              self.plan.file_info.note)
                plate_df = plate_df.sort_values(by='conc').reset_index(drop=True)
                summary_plate_df = self.__pivotDataCol(plate_df)

                normalized_plate_df, last_pos, last_neg = fetchNormalizedData(plate_df, last_pos, last_neg,
                                                                              self.plan.file_info.group,
                                                                              self.plan.file_info.assay,
                                                                              self.plan.file_info.assayObj,
                                                                              self.plan.file_info.note)
                normalized_plate_df = self.__pivotDataCol(normalized_plate_df)
                if summary_data_df is None:
                    summary_data_df = summary_plate_df
                else:
                    summary_data_df = pd.concat([summary_data_df, summary_plate_df], axis=0)
                if normalized_data_df is None:
                    normalized_data_df = normalized_plate_df
                else:
                    normalized_data_df = pd.concat([normalized_data_df, normalized_plate_df], axis=0)

            summary_data_df = self.__sortByPlanOrder(summary_data_df).reset_index(drop=True)
            normalized_data_df = self.__sortByPlanOrder(normalized_data_df).reset_index(drop=True)
            summary_data_df = summary_data_df.drop('mapping_loc', axis=1)
            normalized_data_df = normalized_data_df.drop('mapping_loc', axis=1)

            unorder_cols = summary_data_df.columns.tolist()
            ordered_cols = sorted(unorder_cols, key=lambda x: float(x.split('(')[0]), reverse=True)
            summary_data_df = summary_data_df[ordered_cols]
            normalized_data_df = normalized_data_df[ordered_cols]
            summary_data_df = summary_data_df.fillna('/')
            normalized_data_df = normalized_data_df.fillna('/')
            res['Summary'][data_col] = summary_data_df
            res['Normalized'][data_col] = normalized_data_df
        return res

    def __constructDataColName(self, assay_obj, gate, param):
        res = f'{assay_obj} | {param}'
        if str(gate) != 'nan':
            res = f'{assay_obj} | {gate} | {param}'
        return res

    def __pivotDataCol(self, df):
        try:
            res_df = df.pivot(index='pivot_index', columns='sheet_conc', values='data')
        except Exception as e:
            df.to_excel("pivot_failed_df.xlsx")
            raise e
        conc_cols = list(sorted(df['sheet_conc'].unique().tolist(), reverse=True, key=lambda x: float(x.split('(')[0])))
        res_df = res_df[conc_cols]
        res_df['mapping_loc'] = res_df.index
        res_df = res_df.reset_index(drop=True)
        return res_df

    def __sortByPlanOrder(self, df):
        order = self.plan.plan_order
        df = df.copy()
        df['sort_helper'] = df['mapping_loc'].map(lambda x: order.index(x))
        return df.sort_values(['sort_helper'], ascending=True).drop('sort_helper', axis=1)

    def saveToExcel(self, with_sorted=False, serialization=False, serialized_result: pd.DataFrame | None = None):
        info_pack = self.stats.file_info.copy()
        info_pack.data_type = 'RESULT'
        info_pack.part = None
        # batches = self.standard_df.loc[self.standard_df['control_type'].isna()&self.standard_df['primary_id'].notna(), 'primary_id'].apply(lambda x: int(x.split('-')[0])).unique().tolist()
        # batches = ','.join(f'#{batch}' for batch in sorted(batches))
        # file_name = info_pack.standard_name + f'_BATCHES {batches}' + '.xlsx'
        file_name = info_pack.standard_name + '.xlsx'
        save_path = os.path.dirname(self.plan.file_path)
        excel_save_path = os.path.join(save_path, file_name)
        writeToExcel(excel_save_path, self.result_sheets)
        if with_sorted:
            info_pack.data_type = 'SORTED'
            file_name = info_pack.standard_name + '.xlsx'
            excel_save_path = os.path.join(save_path, file_name)
            writeToExcel(excel_save_path, self.stats.sheets_data)
        if serialization:
            assert serialized_result is not None
            info_pack.data_type = None
            serialization_file = info_pack.standard_name + '.piodafuse'
            if os.path.exists(os.path.join(save_path, serialization_file)):
                os.remove(os.path.join(save_path, serialization_file))
            serialized_result.to_pickle(os.path.join(save_path, serialization_file))

    @classmethod
    def readResult(cls, result_path):
        path = result_path
        result_df = pd.read_excel(path, sheet_name='Summary', header=None, dtype=str)
        result_df = result_df.dropna(axis=1, how='all')
        first_layer_header_anchor = AnchorNameWrapper(['Assay Info'], 'yes')
        row, col = first_layer_header_anchor.dfGetAnchorPosition(result_df)
        first_layer = result_df.iloc[row, :]
        second_layer = result_df.iloc[row + 1, :]
        multi_layer = []
        last_first = None
        for first, second in zip(first_layer, second_layer):
            if str(first) != 'nan':
                last_first = first
            multi_layer.append((last_first, second))
        big_cols = [x for x in first_layer if str(x) != 'nan' and str(x) != 'Assay Info']
        multilevel_header = pd.MultiIndex.from_tuples(multi_layer)
        result_df.columns = multilevel_header
        result_df: pd.DataFrame = result_df.iloc[row + 2:, :].reset_index(drop=True)
        res_df = pd.DataFrame()
        for row, series in result_df.iterrows():
            total_data_entry = series.to_frame().T
            for col in big_cols:
                small_data_entry = total_data_entry[['Assay Info', col]]
                id_cols = small_data_entry['Assay Info'].columns.tolist() + ['assay_obj', 'gate', 'param']
                small_data_entry.columns = small_data_entry.columns.droplevel(0)
                if col.count('|') == 2:
                    assay_obj, gate, param = col.split('|')
                    assay_obj, gate, param = assay_obj.strip(), gate.strip(), param.strip()
                elif col.count('|') == 1:
                    assay_obj, param = col.split('|')
                    assay_obj, param = assay_obj.strip(), param.strip()
                    gate = pd.NA
                else:
                    raise ValueError(f'Invalid col: {col}')
                small_data_entry = small_data_entry.assign(assay_obj=assay_obj, gate=gate, param=param)
                small_data_entry = pd.melt(small_data_entry, id_vars=id_cols, var_name='conc', value_name='data')
                small_data_entry[['conc', 'unit']] = small_data_entry['conc'].str.split('(', expand=True)
                small_data_entry['unit'] = small_data_entry['unit'].str.replace(')', '')
                small_data_entry['conc'] = small_data_entry['conc'].apply(Decimal)
                if "part" in small_data_entry.columns:
                    small_data_entry["part"] = small_data_entry["part"].apply(temp_part_parser)
                small_data_entry['mapping_loc'] = small_data_entry['mapping_loc'].str.strip()
                if not small_data_entry['gate'].dropna().unique().tolist():
                    small_data_entry['gate'] = pd.NA
                res_df = pd.concat([res_df, small_data_entry], axis=0)
        res_df = res_df.dropna(subset=['data'], axis=0)
        return res_df


    def reconstructData(self, result_path):
        def get_real_data_if_valid(row: pd.Series ,real_data_df: pd.DataFrame, col: list[str]):
            row_dict = {c: row[c] for c in col}
            last_query = None
            for k, v in row_dict.items():
                if v is np.nan:
                    this_query = real_data_df.loc[real_data_df[k].isna()]
                else:
                    this_query = real_data_df.loc[real_data_df[k] == v]
                if isinstance(v, str) and v == "N/A" and len(this_query) == 0:
                    this_query = real_data_df.loc[real_data_df[k].isna()]

                if len(this_query) != 0:
                    last_query = this_query
                else:
                    print(f"{k}: {v}, dtype: {type(v)}")
                    print("failed, last_query is :")
                    print(last_query)
                    raise TypeError("Failed query")
        self.redo = True
        standard_df = self.standard_df.copy()
        # standard_df.to_excel("standard.xlsx")
        real_result = self.readResult(result_path)
        # real_result.to_excel("real_result.xlsx")
        real_result = real_result.rename(columns={'data': 'if_validate'})
        fillna_cols = [x for x in real_result.columns if x in ['blocker', 'note']]
        cols = [x for x in real_result.columns if x in standard_df.columns.tolist()]
        real_result[fillna_cols] = real_result[fillna_cols].fillna('N/A')
        if "part" in standard_df.columns:
            standard_df["part"] = standard_df["part"].apply(temp_part_parser)
        real_check_cols = ["co_stimulant"]
        for check_col in real_check_cols:
            if check_col not in real_result.columns:
                continue
            real_result[check_col] = real_result[check_col].fillna("N/A")
        standard_df.apply(lambda x: get_real_data_if_valid(x, real_result, cols), axis=1)
        standard_df = pd.merge(standard_df, real_result, on=cols, how='outer')
        # standard_df.to_excel("standard_merge.xlsx")
        standard_df = standard_df.loc[standard_df['data'].notna()].reset_index(drop=True)
        standard_df['if_validate'] = pd.to_numeric(standard_df['if_validate'], errors='coerce')
        standard_df['if_validate'] = standard_df['if_validate'].apply(lambda x: 1 if str(x) != 'nan' else 0)
        false_data = standard_df[standard_df['if_validate'] == 0].copy()
        standard_df = standard_df.drop('if_validate', axis=1)
        false_data = false_data[['conc', 'unit', 'mapping_loc', 'if_validate']]
        merge_cols = ['conc', 'unit', 'mapping_loc']
        standard_df = pd.merge(standard_df, false_data, on=merge_cols, how='left')
        # standard_df.to_excel("before_drop_duplicate.xlsx")
        standard_df = standard_df.drop_duplicates(keep='first').reset_index(drop=True)
        standard_df['if_validate'] = standard_df['if_validate'].fillna(1)
        self.standard_df = standard_df.loc[standard_df['if_validate'] == 1].drop('if_validate', axis=1).reset_index(
            drop=True)
        # self.standard_df.to_excel("standard_after_drop.xlsx")
        self.result_sheets = self.__constructExcelSheets()
        self.saveToExcel(serialization=True, serialized_result=standard_df)
        return standard_df


def mergeOuterHeaderAndAddBorder(excel_sheet, position, df):
    target_range = excel_sheet.range(position)
    start_col, start_row = target_range.column, target_range.row
    header_thickness = df.columns.nlevels
    end_col, end_row = start_col + len(df.columns) - 1, start_row + len(df) + header_thickness - 1
    data_range = excel_sheet.range((start_row, start_col), (end_row, end_col))
    data_range.api.HorizontalAlignment = -4108
    data_range.api.VerticalAlignment = -4108
    for border_id in range(7,
                           13):  # xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal
        data_range.api.Borders(border_id).LineStyle = 1  # Continuous line style
        data_range.api.Borders(border_id).Weight = 2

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


def mergeAssayInfoCol(excel_sheet, col, start_row, end_row, right_expand: int, check_spam: int):
    col_range = excel_sheet.range((start_row, col), (end_row, col))
    values = col_range.value
    if check_spam != 1:
        for i in range(check_spam):
            i += 1
            new_range = excel_sheet.range((start_row, col + i), (end_row, col + i))
            new_values = new_range.value
            values = [str(x) + str(y) for x, y in zip(values, new_values)]

    merge_start_row = None
    for i in range(len(values) - 1):
        if values[i] == values[i + 1]:
            if values[i] != 'N/A' and merge_start_row is None:
                merge_start_row = i
        else:
            if merge_start_row is not None:
                merge_end_row = i
                excel_sheet.range((merge_start_row + start_row, col), (merge_end_row + start_row, col)).api.Merge()
                if right_expand > 0:
                    for expand_col in [x + 1 for x in range(right_expand)]:
                        expand_col = col + expand_col
                        excel_sheet.range((merge_start_row + start_row, expand_col),
                                          (merge_end_row + start_row, expand_col)).api.Merge()
                merge_start_row = None

    if merge_start_row is not None:
        excel_sheet.range((merge_start_row + start_row, col), (end_row, col)).api.Merge()


def handleAssayInfoInExcel(excel_sheet, position, df: pd.DataFrame):
    mergeOuterHeaderAndAddBorder(excel_sheet, position, df)
    left_align_cols = ['protein_description', 'blocker', 'co_stimulant', 'co_assay_object']
    left_align_cols = [('Assay Info', x) for x in left_align_cols if ('Assay Info', x) in df.columns]
    start_col, start_row = excel_sheet.range(position).column, excel_sheet.range(position).row
    for col in left_align_cols:
        left_align_start_col = left_align_end_col = start_col + df.columns.get_loc(col)
        left_align_start_row = 3
        left_align_end_row = start_row + 1 + len(df)
        excel_sheet.range((left_align_start_row, left_align_start_col),
                          (left_align_end_row, left_align_end_col)).api.HorizontalAlignment = -4131

    df = df.copy()
    merging_cols = ['primary_id']
    merging_cols = [('Assay Info',x) for x in merging_cols if ('Assay Info',x) in df.columns]
    for col in merging_cols:
        col_data = [x for x in df.loc[df[col].duplicated()&df[('Assay Info','control_type')].isna(), col].tolist() if str(x) != 'N/A']
        # col_data = [x for x in df.loc[df[col].duplicated().isna(), col].tolist() if str(x) != 'N/A']
        if col_data:
            start_row = 3
            end_row = start_row+1 + len(df)
            excel_col = start_col + df.columns.get_loc(col)
            expand_ = 0 if 'primary_id' not in col else 2
            check_spam = 1 if 'primary_id' not in col else 2
            mergeAssayInfoCol(excel_sheet, excel_col, start_row, end_row, expand_, check_spam)

def handleAssayInfoInExcel_simple(excel_sheet, position, df: pd.DataFrame):
    mergeOuterHeaderAndAddBorder(excel_sheet, position, df)
    left_align_cols = ['protein_description', 'blocker', 'co_stimulant', 'co_assay_object']
    left_align_cols = [('Assay Info', x) for x in left_align_cols if ('Assay Info', x) in df.columns]
    start_col, start_row = excel_sheet.range(position).column, excel_sheet.range(position).row
    for col in left_align_cols:
        left_align_start_col = left_align_end_col = start_col + df.columns.get_loc(col)
        left_align_start_row = 3
        left_align_end_row = start_row + 1 + len(df)
        excel_sheet.range((left_align_start_row, left_align_start_col),
                          (left_align_end_row, left_align_end_col)).api.HorizontalAlignment = -4131
        
def handleDataInExcel(excel_sheet, position, df):
    mergeOuterHeaderAndAddBorder(excel_sheet, position, df)

    def decodeHexColor(hex_color):
        return int(hex_color[4:6] + hex_color[2:4] + hex_color[0:2], 16)

    start_range = excel_sheet.range(position)
    start_col, start_row = start_range.column, start_range.row
    end_col, end_row = start_col + len(df.columns) - 1, 2
    fill_range = excel_sheet.range((start_row, start_col), (end_row, end_col))
    fill_range.api.Interior.Color = decodeHexColor('FFFF00')

    color_scale_start_col, color_scale_start_row = start_col, start_row + 2
    color_scale_end_col, color_scale_end_row = end_col, color_scale_start_row + len(df) - 1
    range_to_format = excel_sheet.range((color_scale_start_row, color_scale_start_col),
                                        (color_scale_end_row, color_scale_end_col))
    color_scale = range_to_format.api.FormatConditions.AddColorScale(ColorScaleType=3)
    color_scale.ColorScaleCriteria(1).FormatColor.Color = decodeHexColor('F8696B')
    color_scale.ColorScaleCriteria(2).FormatColor.Color = decodeHexColor('FCFCFF')
    color_scale.ColorScaleCriteria(3).FormatColor.Color = decodeHexColor('5A8AC6')


if __name__ == '__main__':
    folder_path = r'D:\coding_related\Codes\Python\for_lab\FileSysMonitor\DataArchive - Copy\Activated CD8 Grz B\Date20240829_Activated CD8_Grz B_AF2800'
    import os
    import pandas as pd
    from PiodaFuseTools import ParseName, FuseResult

    plan = None
    stats = []
    for file in os.listdir(folder_path):
        if '~$' in file:
            continue
        pkg = ParseName(file, 'CellBiology:Screening', all_nullable=True)
        if pkg.data_type == 'PLAN':
            if plan is None:
                plan = os.path.join(folder_path, file)
            else:
                raise TypeError('More than one plan found!')
        elif pkg.data_type == 'STATISTIC':
            stats.append(os.path.join(folder_path, file))
    pkg = FuseResult(plan, stats, 'CellBiology:Screening')
    pkg.saveToExcel(with_sorted=True)
    planMappingGen(pkg.standard_df, plan)