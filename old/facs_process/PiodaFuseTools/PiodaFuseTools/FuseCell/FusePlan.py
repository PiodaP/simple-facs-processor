import re, os
from pioda_utils import clean_string, AnchorNameWrapper, SheetBuilder, writeToExcel
from openpyxl.utils import column_index_from_string, get_column_letter
from PiodaFuseTools.FuseCell.FuseCellDataBlueprint import FuseCellData
from PiodaFuseTools.FuseConst import FusePlanSettings
import pandas as pd
from decimal import Decimal

class FuseCellPlan(FuseCellData):
    plan_settings = FusePlanSettings()
    def __init__(self, file_path:str, group:str):
        super().__init__(file_path, group)
        self.checkDataType('PLAN')
        self.init()

    def init(self):
        self.wb = self.__getOri()
        self.dilution_df, self.plan_order = self.getDilutionStandard()
        self.wb.close()

    def __getOri(self):
        expected_sheets = self.plan_settings.expected_sheets
        file_path = self.file_path
        wb = pd.ExcelFile(file_path)
        if any(sheet not in wb.sheet_names for sheet in expected_sheets.values()):
            raise ValueError(f'FusePlan.__getOri: File {self.file_name} does not contain all expected sheets {expected_sheets}. File path: {file_path}')
        return wb


    def getDilutionStandard(self):
        wb = self.wb
        dilution_sheet = self.plan_settings.expected_sheets['dilution']
        header_anchor = self.plan_settings.header_anchor

        df = wb.parse(dilution_sheet, header=None, dtype=str)
        df:pd.DataFrame = df.map(clean_string).dropna(axis=1, how='all').dropna(axis=0, how='all')
        header_anchor_row, header_anchor_col = header_anchor.dfGetAnchorPosition(df)
        cols = df.iloc[header_anchor_row, :].tolist()
        ori_cols = cols.copy()
        if 'ID' in cols:
            secondary_idx = cols.index('ID')
            cols[secondary_idx] = 'Secondary ID'
            cols[secondary_idx-1] = 'Primary ID'
        
        cols, null_cols, fetch_cols = self.renameCols(cols, self.plan_settings.expected_cols, self.plan_settings.additional_cols)
        df.columns = cols
        df = df.iloc[header_anchor_row+1:, :].reset_index(drop=True)
        plan_order = df['mapping'].dropna().tolist()
        df = df.loc[df['primary_id'].notna()]
        df = df[fetch_cols]
        df = self.__handleInitialDilutionFactor_Unit_WorkingConc(df)
        df = self.__handlePlatePositionRelatedCols(df)
        df = self.__handleSerialDilutionRelatedCols(df)
        df = self.__handleAssayRelatedCols(df)
        null_cols = [x for x in null_cols if x not in df.columns]

        if null_cols:
            raise ValueError(f'FusePlan.getDilutionStandard: {null_cols} is not specified! Check your col const!')
        df = self.__handleProperPrimaryID(df)
        return df, plan_order

    def __handleProperPrimaryID(self, df:pd.DataFrame):
        df = df.copy()
        id_pattern = r'\d+\-\d+'
        def match_id(primary_id, secondary_id, control_type: str):
            primary_id = str(primary_id).strip()
            assert len(primary_id) > 0
            id_part = re.findall(id_pattern, primary_id)
            match len(id_part):
                case 0:
                    if control_type in {"P", "N", "O"}:
                        return primary_id, secondary_id
                    raise ValueError(f'FusePlan.__handleProperPrimaryID: Primary ID {primary_id} is not in the expected format!')
                case 1:
                    redundant_part = primary_id.split(id_part[0])
                    redundant_part = [x for x in redundant_part if x.strip() != '']
                    match len(redundant_part):
                        case 0:
                            redundant_part = None
                        case 1:
                            redundant_part = redundant_part[0]
                        case _:
                            redundant_part = ','.join([x for x in redundant_part])

                    if redundant_part is None:
                        return id_part[0], secondary_id

                    if str(secondary_id) == 'nan' or str(secondary_id).strip() == '':
                        secondary_id = redundant_part
                    else:
                        secondary_id = secondary_id + ',' + redundant_part
                    return id_part[0], secondary_id
                case _:
                    if control_type in {"P", "N", "O"}:
                        return primary_id, secondary_id
                    raise ValueError(f'FusePlan.__handleProperPrimaryID: Primary ID {primary_id} is not in the expected format!')
        df['primary_id'], df['secondary_id'] = zip(*df.apply(lambda x: match_id(x['primary_id'], x['secondary_id'], x["control_type"]), axis=1))
        return df



    def __handleInitialDilutionFactor_Unit_WorkingConc(self, df:pd.DataFrame):
        df = df.copy()
        cols = df.columns
        target_col = [x for x in cols if AnchorNameWrapper([r'\d+[\W]*\*[\W]*concentration[\W]*\(.*\)'], 'original_name').simpleMatch(x) is not None][0]
        general_info = {'initial_dilution_factor':Decimal(str(target_col.split('*')[0]).strip()),
                        'unit':str(target_col.split('(')[-1]).replace(')','').strip(),
                        'working_conc': None}
        special_df = None
        checking_cols = ['initial_dilution_factor','unit','working_conc']
        # Handle special cases
        for col in checking_cols:
            if col in cols:
                special_df = df[df[col].notna()]
                df = df[df[col].isna()]
            if general_info[col] is not None:
                df[col] = general_info[col]
            else:
                df[col] = df[target_col]
            if special_df is not None:
                df = pd.concat([df,special_df])
                special_df = None
        df['working_conc'] = df['working_conc'].apply(Decimal)/df['initial_dilution_factor'].apply(Decimal)
        df['working_conc'] = df[['unit','working_conc']].apply(lambda x: self.__unitConverter(x.iloc[0], x.iloc[1]), axis=1)
        df['unit'] = 'nM'
        df = df.drop([target_col],axis=1)
        return df


    def __unitConverter(self, unit:str, value:Decimal):
        unit = unit.lower()
        if not isinstance(value, (Decimal)):
            return value
        if unit in ['um', 'μm']:
            mul = Decimal(1000.0)
        elif unit == 'nm':
            mul = Decimal(1.0)
        elif unit == 'pm':
            mul = Decimal(0.001)
        else:
            raise NotImplementedError(f'unitConverter: Unit {unit} is not supported')
        return Decimal(value * mul)
    def __handlePlatePositionRelatedCols(self, df:pd.DataFrame):
        df = df.copy()
        target_col = 'mapping'
        try:
            df[['plate','position_idx']] = df[target_col].str.split('-',expand=True)
        except Exception as e:
            raise f"mapping col contains invalid data!\n {e}"
        df['orientation'] = df['position_idx'].apply(lambda x: 'vertical' if str(x).isnumeric() else 'horizontal')
        df = df.drop([target_col],axis=1)
        df['plate'] = df['plate'].astype(int)
        df['position_idx'] = df[['position_idx','orientation']].apply(lambda x: x['position_idx'] if x['orientation']=='horizontal' else str(int(x['position_idx'])),axis=1)
        df = df.sort_values(['plate','position_idx']).reset_index(drop=True)
        return df

    def __handleSerialDilutionRelatedCols(self, df:pd.DataFrame):
        df = df.copy()
        cols = df.columns
        check_cosl = ['start', 'end', 'serial_dilution_factor']
        special_df = None
        for col in check_cosl:
            default_val = self.plan_settings.customization_cols[col]
            if col in cols:
                special_df = df[df[col].notna()]
                df = df[df[col].isna()]
            df[col] = str(default_val)
            if special_df is not None:
                df = pd.concat([df,special_df])
                special_df = None
        df['serial_dilution_orientation'] = df[['start', 'end']].apply(lambda x: self.__getSerialDilutionOrientation(x['start'], x['end']), axis=1)
        return df

    def __getSerialDilutionOrientation(self, start:str, end:str):
        if start == end:
            return 'smaller'
        if all(x.isalpha() for x in str(start)):
            start = column_index_from_string(start)
            end = column_index_from_string(end)
        start = int(start)
        end = int(end)
        if start == 0 or end == 0:
            return 'smaller'
        if start < end:
            return 'smaller'
        else:
            return 'bigger'

    def __handleAssayRelatedCols(self, df:pd.DataFrame):
        df = df.copy()
        cols = df.columns
        check_cols = ['blocker', 'co_stimulant', 'co_assay_object', 'special_neg_position', 'single_repeat', 'note']
        special_df = None
        for col in check_cols:
            default_val = self.plan_settings.customization_cols[col]
            if col in cols:
                special_df = df[df[col].notna()]
                if isinstance(default_val, bool):
                    special_df[col] = not default_val
                df = df[df[col].isna()]
            df[col] = str(default_val)
            if special_df is not None:
                df = pd.concat([df,special_df])
                special_df = None
        return df
    def serialize(self):
        df = self.dilution_df.copy()
        _dict = df.to_dict(orient='list')
        return _dict

def planMappingGen(result_standard_df, plan_path):
    df:pd.DataFrame = result_standard_df.copy()
    def getPlate(_df: pd.DataFrame, outer_header):
        rows = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']
        cols = [str(x + 1) for x in range(12)]
        t = pd.DataFrame(columns=cols,
                        index=rows)
        t.fillna(value='/', inplace=True)

        for _row, _row_df in _df.groupby('plate_row'):
            t.loc[_row: _row, tuple(_row_df['plate_col'])] = [x for x in _row_df['well_name']]
        t['IDX'] = rows
        t = t[['IDX'] + cols]
        _new_col = pd.MultiIndex.from_product([[outer_header], t.columns])
        t.columns = _new_col
        return t

    def assignWellName(primary_id,secondary_id,blocker,co_stimulant,co_assay_object,conc,unit):
        name_part = [primary_id,secondary_id,blocker,co_stimulant,co_assay_object]
        name_part = [str(x).strip() for x in name_part if str(x).strip() != '' and str(x) != 'nan' and str(x) != 'N/A']
        name_part = '|'.join(name_part)
        return f'{name_part}_({conc}[{unit}])'

    def mergeAndColor(excel_sheet, position, df:pd.DataFrame):
        def decodeHexColor(hex_color):
            return int(hex_color[4:6] + hex_color[2:4] + hex_color[0:2], 16)
        target_range = excel_sheet.range(position)
        target_range.api.Interior.Color = decodeHexColor('FFFF00')
        border_start_col, border_start_row = target_range.column, target_range.row
        header_thickness = df.columns.nlevels
        border_end_col, border_end_row = border_start_col + len(df.columns) - 1, border_start_row + len(df) + header_thickness - 1
        data_range = excel_sheet.range((border_start_row, border_start_col), (border_end_row, border_end_col))
        data_range.api.HorizontalAlignment = -4108
        data_range.api.VerticalAlignment = -4108
        for border_id in range(7,13):
            data_range.api.Borders(border_id).LineStyle = 1
            data_range.api.Borders(border_id).Weight = 2

        header_start_col, header_start_row = border_start_col, border_start_row+1
        header_end_col, header_end_row = border_end_col, header_start_row
        header_range = excel_sheet.range((header_start_row, header_start_col), (header_end_row, header_end_col))
        header_range.api.Interior.Color = decodeHexColor('F4B084')

        idx_start_col, idx_start_row = border_start_col, border_start_row+2
        idx_end_col, idx_end_row = idx_start_col, border_end_row
        idx_range = excel_sheet.range((idx_start_row, idx_start_col), (idx_end_row, idx_end_col))
        idx_range.api.Interior.Color = decodeHexColor('F4B084')

        outer_header_row_range = excel_sheet.range(position).resize(1, len(df.columns))
        merge_start_cell = outer_header_row_range(1, 1)
        last_col = outer_header_row_range.columns.count
        for j in range(1, last_col + 1):
            current_cell = outer_header_row_range(1, j)
            next_cell = outer_header_row_range(1, j + 1) if j < last_col else None
            if next_cell is None or current_cell.value != next_cell.value:
                if current_cell != merge_start_cell:
                    excel_sheet.range(merge_start_cell, current_cell).api.Merge()
                start_cell = next_cell

    mappings = []
    row = 1
    col = 1
    count = 0
    for plate, plate_df in df.groupby('plate'):
        outer_header = f'Plate{plate}'
        switch = True
        agg_group = ['param', 'assay_obj'] if not plate_df['gate'].dropna().unique().tolist() else ['gate', 'param', 'assay_obj']
        for gate, gate_df in plate_df.groupby(agg_group):
            if switch:
                switch = False
                gate_df = gate_df.assign(well_name=pd.NA)
                gate_df['well_name'] = gate_df.apply(lambda x: assignWellName(x['primary_id'], x['secondary_id'], x['blocker'], x['co_stimulant'], x['co_assay_object'], x['conc'], x['unit']), axis=1)
                mapping_df = getPlate(gate_df, outer_header)
                position = get_column_letter(col) + str(row)
                count += 1
                if count % 3 == 0:
                    row += 11
                    col = 1
                else:
                    col += 15
                mappings.append(SheetBuilder('plate_mappings', position, mapping_df, mergeAndColor))

    writeToExcel(plan_path, mappings)






if __name__ == '__main__':
    plan_path = r"D:\Lab\data\Data storage\20241026 Fresh PBMC pSTAT5\Date20241025_Fresh PBMC_pSTAT5_Project AF2800_PLAN.xlsx"
    plan_pkg = FuseCellPlan(plan_path, 'CellBiology:Screening')
    json_path = os.path.join(os.path.dirname(plan_path), 'plan.json')
    ser = {'plan':plan_pkg.serialize()}
    plan_df = plan_pkg.dilution_df
    plan_order = plan_pkg.plan_order
    # import json
    # with open(json_path, 'w') as f:
    #     json.dump(ser, f)