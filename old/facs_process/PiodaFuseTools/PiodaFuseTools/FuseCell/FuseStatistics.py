from tokenize import group

import pandas as pd
from pioda_bio import PiodaDataMagic
from pioda_utils import SheetBuilder, AnchorNameWrapper
from PiodaFuseTools.FuseCell.FuseCellDataBlueprint import FuseCellData
from PiodaFuseTools.FuseConst.FuseAssayConstant import getAssayParams

class FuseStatistics(FuseCellData, PiodaDataMagic):
    def __init__(self, file_path:str, group:str):
        FuseCellData.__init__(self, file_path, group)
        PiodaDataMagic.__init__(self, file_path)
        self.checkDataType('STATISTIC')
        self.standard_df = self.__modifyStandard()

    def __modifyStandard(self):
        def checkParam(gate, param, param_packs:list[AnchorNameWrapper]):
            checking = f'{gate}|{param}'
            for param_pack in param_packs:
                if param_pack.simpleMatch(checking) is not None:
                    return True
            return False
        standard_df = self.standard_df
        standard_df.to_excel("standard_df_itreg.xlsx")
        standard_df['assay_obj'] = self.file_info.assayObj
        assay_params = getAssayParams(self.file_info.group, self.file_info.assayObj, self.file_info.assay)
        standard_df['param_helper'] = standard_df[['gate', 'param']].apply(lambda x:checkParam(x['gate'],x['param'],assay_params), axis=1)
        standard_df = standard_df[standard_df['param_helper'] == True].drop('param_helper', axis=1).reset_index(drop=True)

        standard_df['part'] = self.file_info.part if self.file_info.part is not None else 1
        return standard_df


    def __add__(self, other):
        if not isinstance(other, FuseStatistics):
            raise TypeError(f'FuseStatistics.__add__: Only FuseStatistics can be added: adding {self.file_info.file_name} {type(self)} and {other.file_info.file_name} {type(other)}')
        if self.file_info.group != other.file_info.group:
            raise ValueError(f'FuseStatistics.__add__: Groups do not match: adding {self.file_info.file_name} and {other.file_info.file_name}')
        if self.file_info.part is None or other.file_info.part is None:
            raise ValueError(f'FuseStatistics.__add__: Part is None: adding {self.file_info.file_name} and {other.file_info.file_name}')
        if self.file_info.file_type != 'csv' or other.file_info.file_type != 'csv':
            raise TypeError(f'FuseStatistics.__add__: Only csv files can be added: adding {self.file_info.file_name} and {other.file_info.file_name}')
        if self.file_info.assayObj != other.file_info.assayObj:
            raise ValueError(f'FuseStatistics.__add__: Assay objects do not match: adding {self.file_info.file_name} and {other.file_info.file_name}')
        if self.file_info.assay != other.file_info.assay:
            raise TypeError(f'FuseStatistics.__add__: Assays do not match: adding {self.file_info.file_name} and {other.file_info.file_name}')

        order = sorted([self, other], key=lambda x: x.file_info.part)
        _first = order[0]
        _second = order[1]
        first_df: pd.DataFrame = _first.standard_df
        second_df: pd.DataFrame = _second.standard_df
        max_plate = first_df['plate'].max()
        second_df['plate'] = second_df['plate'] + max_plate
        new_standard_df = pd.concat([first_df, second_df], ignore_index=True)

        _first.standard_df = new_standard_df
        if isinstance(_first.ori_df, pd.DataFrame):
            _first.ori_df = [_first.ori_df, _second.ori_df]
        elif isinstance(_first.ori_df, list):
            _first.ori_df.append(_second.ori_df)
        else:
            raise TypeError(f'FuseStatistics.__add__: Error when adding: type of ori df is not supported, {_first.file_info.file_name} get ori df type {type(_first.ori_df)} and {_second.file_info.file_name} get ori df type {type(_second.ori_df)}')
        _first.getSorted = _first.__getSorted_adding
        _first.file_info.part = 0
        return _first

    def __getSorted_adding(self):
        self.plate_views = self._plate_views()
        self.vertical_list_views, self.horizontal_list_views = self._list_views()
        if isinstance(self.ori_df, dict):
            self.sheets_data = [SheetBuilder(f'Plate {k} Stat', 'A1', v) for k, v in self.ori_df.items()] + self.sheets_data
        elif isinstance(self.ori_df, list):
            # self.sheets_data = [SheetBuilder('_'.join([self.__sheet_prefix]+[f'PART{i+1}_Statistics']), 'A1', ori_df) for i, ori_df in enumerate(self.ori_df)] + self.sheets_data
            self.sheets_data = [SheetBuilder(f'PART{i+1}_Stat', 'A1', ori_df) for i, ori_df in enumerate(self.ori_df)] + self.sheets_data
        else:
            self.sheets_data = [SheetBuilder('Stat', 'A1', self.ori_df)] + self.sheets_data
            # self.sheets_data = [SheetBuilder('_'.join([self.__sheet_prefix]+['Stat']), 'A1', self.ori_df)] + self.sheets_data


if __name__ == '__main__':
    path = r"D:\coding_related\Codes\Python\for_lab\FileSysMonitor\DataArchive - Copy\Activated CD8 Grz B\Date20240829_Activated CD8_Grz B_AF2800\Date20240829_Activated CD8_Grz B_AF2800_STATISTIC.csv"
    # path = r"D:\coding_related\Codes\Python\for_lab\FileSysMonitor\DataArchive - Copy\Activated PBMC pSTAT5\Date20240914_Activated PBMC_pSTAT5_AF2800\Date20240914_Activated PBMC_pSTAT5_AF2800_STATISTIC.csv"
    path = r"D:\Lab\data\Data storage\Date20240705 Exhausted CD8 Proliferation\Date20240705_Exhausted CD8_Proliferation_Project FB2800\Date20240705_Exhausted CD8_Proliferation_Project FB2800_STATISTIC.xlsx"
    pkg = FuseStatistics(path, 'CellBiology:Screening')
    standard_df = pkg.standard_df
    # pkg.getSorted()
    # sheets = pkg.sheets_data
    # _ori_df = pkg.ori_df
    # # Adding test
    # path_1 = r"D:\coding_related\Codes\Python\for_lab\FileSysMonitor\DataArchive - Copy\Activated CD8 Grz B\Date20240829_Activated CD8_Grz B_AF2800\Date20240829_Activated CD8_Grz B_AF2800_PART2_STATISTIC.csv"
    # path_2 = r"D:\coding_related\Codes\Python\for_lab\FileSysMonitor\DataArchive - Copy\Activated CD8 Grz B\Date20240829_Activated CD8_Grz B_AF2800\Date20240829_Activated CD8_Grz B_AF2800_PART1_STATISTIC.csv"
    # pkg1 = FuseStatistics(path_1, 'CellBiology:Screening')
    # pkg2 = FuseStatistics(path_2, 'CellBiology:Screening')
    # pkg = pkg1 + pkg2
    # statistic_df = pkg.standard_df
    # pkg.getSorted()
    # sheets = pkg.sheets_data
    # pkg.save()