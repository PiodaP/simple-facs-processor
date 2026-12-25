import os
from pioda_utils import AnchorNameWrapper
from PiodaFuseTools import FuseDataGeneralSettings, ParseName


class FuseCellData:
    general_settings = FuseDataGeneralSettings()
    def __init__(self, file_path:str, group:str):
        if group not in self.general_settings.fuse_groups:
            raise TypeError(f'FuseData: group {group} not in FuseDataGeneralSettings.fuse_groups')
        self.file_path = file_path
        self.file_name = os.path.basename(file_path)
        self.file_info = ParseName(self.file_name, group)

    def checkDataType(self, data_type:str):
        """
        This method checks if the file is correct. Should be called in the early stage.
        :param data_type: string, it comes from the file types used in ParseName (STANDARD_SUFFIX)
        """
        if self.file_info.data_type != data_type:
            raise ValueError(f'File {self.file_name} is not a {data_type} file')

    def renameCols(self, current_cols:list, expected_cols:tuple[AnchorNameWrapper], additional_cols:tuple[AnchorNameWrapper]=None):
        renamed_cols = current_cols
        expected_cols =list(expected_cols)
        total_cols = expected_cols.copy()
        if additional_cols is not None:
            total_cols.extend(list(additional_cols))
        checked_cols = []
        nullable_names = None if additional_cols is None else [x.name for x in additional_cols]
        fetch_cols = []
        for i, col in enumerate(renamed_cols):
            new_name = [{'wrapper':x, 'new_name':x.simpleMatch(col)} for x in total_cols if x.simpleMatch(col) is not None and x not in checked_cols]
            if len(new_name) > 1:
                sorted_new_name = list(sorted(new_name, key = lambda x: len(x["new_name"]), reverse=True))
                new_name = [sorted_new_name[0]]
        
                # raise ValueError(f'FuseData.renameCols: {col} multiple matches in expected_cols {expected_cols}')
            if len(new_name) == 0:
                continue
            checked_cols.append(new_name[0]['wrapper'])
            renamed_cols[i] = new_name[0]['new_name']
            fetch_cols.append(new_name[0]['new_name'])
        if not all(x in checked_cols for x in expected_cols):
            raise ValueError(f'FuseData.renameCols: Expected_cols {[x for x in expected_cols if x not in checked_cols]} is not in file {self.file_name}, File path: {self.file_path}')
        null_cols = None if nullable_names is None else [x for x in nullable_names if x not in renamed_cols]
        return renamed_cols, null_cols, fetch_cols
