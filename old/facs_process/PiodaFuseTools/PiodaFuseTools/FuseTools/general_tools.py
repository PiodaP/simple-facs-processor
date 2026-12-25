from pioda_utils import AnchorNameWrapper, clean_string
import re
from PiodaFuseTools.FuseConst.FuseDataConstant import ScreeningDataGeneralSettings, FuseDataGeneralSettings

class ParseName:
    """
    Class to parse the name of a file
    To add new attributes:
    1. Create a list of matching rules with list or tuple
    2. Declare the new attribute in the __init__ method with None as the default value
    3. Declare a new method to match the new attribute
    4. Assign the new value to the new attribute in the new method, and new method will crop the matching part from the string and return it.
    5. Call the method in the _parse method
    """
    assay_to_eln_book = FuseDataGeneralSettings().assay_to_eln_book
    def __init__(self,file_name:str, group:str, all_nullable=False):
        self.all_nullable = all_nullable
        if group is None:
            raise TypeError(f'ParseName: group is None!')
        self.file_name = file_name
        self.file_type = file_name.split('.')[-1] if '.' in file_name else None
        self.date = None
        self.assay = None
        self.assayObj = None
        self.group = group

        self.project_id = None
        self.data_type = None
        self.note = None
        self.machine = None
        self.part = None
        self.eln_book = None
        self.__getConst()
        self._parse()
        self._setAlias()

    def __getConst(self):
        pkg = FuseDataGeneralSettings()
        self.date_pattern = pkg.general_file_patterns['date']
        self.supported_suffix = pkg.standard_suffix
        self.supported_project_id = pkg.supported_project_ids
        self.supported_machines = pkg.supported_machines
        self.note_pattern = pkg.general_file_patterns['note']
        self.part_pattern = pkg.general_file_patterns['file_part']

        if self.group == 'CellBiology:Screening':
            pkg = ScreeningDataGeneralSettings()
            self.supported_assays = pkg.supported_assays
            self.supported_cells = self.supported_assayObj = pkg.supported_cells
            self.strict_attrs = ('date', 'assay', 'primary_cell')
        else:
            raise NotImplementedError(f'ParseName.__getConst: Unsupported group: {self.group}')

    def _setAlias(self):
        if self.group == 'CellBiology:Screening':
            self.primary_cell = self.assayObj


    def __repr__(self):
        attrs = ', '.join([f'{k}={v}' for k, v in self.__dict__.items()])
        # return f'ParseName(date:{self.date}, assay:{self.assay}, primary_cell:{self.primary_cell})'
        return f'ParseName({attrs})'

    def copy(self):
        return ParseName(self.file_name, self.group, all_nullable=self.all_nullable)

    def _parse(self):
        filename = clean_string(self.file_name.lower())
        # Add nonsense prefix and suffix to avoid beginning and ending matching errors
        filename = '_'+filename+'_'
        filename = filename.replace('^', '')
        filename = self.getNote(filename)
        filename = self.getDate(filename)
        filename = self.getAssay(filename)
        filename = self.getAssayObj(filename)
        filename = self.getProjectID(filename)
        filename = self.getSuffix(filename)
        filename = self.getMachine(filename)
        filename = self.getPart(filename)
        self.eln_book = self.__getElnBook()

    def getDate(self,string:str):
        """
        Get date from filename, then proceed to remove it from the filename.
        """
        pattern = self.date_pattern
        _match = re.findall(pattern, string)
        if len(_match) > 1:
            _match = [x for x in _match if str(x).startswith("20")]
        if len(_match) == 1:
            self.date = _match[0]
            return string.replace(_match[0], ' ')
        elif len(_match) > 1:
            raise ValueError('ParseName.getDate: Multiple dates found in filename {}'.format(self.file_name))
        else:
            if not self.all_nullable:
                raise ValueError('ParseName.getDate: Date not found in filename {}'.format(self.file_name))
            return string
    def getSuffix(self, string:str):
        """
        Get suffix from filename, then proceed to remove it from the filename.
        """
        remaining_string, name = self.parseMatch(string, self.supported_suffix, nullable=True)
        self.data_type = name
        return remaining_string

    def getAssay(self, string:str):
        """
        Get assay from filename, then proceed to remove it from the filename.
        """
        remaining_string, name = self.parseMatch(string, self.supported_assays)
        self.assay = name
        return remaining_string

    def getPart(self, string:str):
        """
        Get part from filename, then proceed to remove it from the filename.
        """
        pattern = self.part_pattern
        _match = re.findall(pattern, string, flags=re.IGNORECASE)
        if len(_match) > 1:
            raise ValueError(f'ParseName.getPart: Multiple parts found in filename: {self.file_name}')
        if len(_match) == 0:
            return string
        remaining_string = string
        name = _match[0]
        if name is not None:
            idx = re.findall(r'\d+', name)
            idx = int(idx[0])
            self.part = idx
        return remaining_string

    def getAssayObj(self, string:str):
        """
        Get primary cell from filename, then proceed to remove it from the filename.
        """
        remaining_string, name = self.parseMatch(string, self.supported_assayObj,unique=False)
        if isinstance(name, str):
            name = [name]
        self.assayObj = '&'.join(name) if name is not None else None
        return remaining_string

    def getProjectID(self, string:str):
        """
        Get project id from filename, then proceed to remove it from the filename.
        """
        results = []
        remaining_string = string
        for _id in self.supported_project_id:
            project_id = _id.simpleMatch(string)
            if project_id is not None:
                remaining_string = remaining_string.replace(project_id.lower(), ' ')
                results.append(project_id)

        if len(results) == 1:
            if results[0] == 'AZ0001':
                if '(' in string:
                    front, back = remaining_string.split('(')
                    remaining_string = front+'(For AZ,'+back
                else:
                    remaining_string = '(For AZ) ' + remaining_string
            self.project_id = results[0]
            return remaining_string
        elif len(results) > 1:
            raise ValueError('ParseName.getProjectID: Multiple project ids found in filename: {}'.format(results))
        else:
            return remaining_string

    def getNote(self, string:str):
        """
        Get note from filename, then proceed to remove it from the filename.
        """
        pattern = self.note_pattern
        _match = re.findall(pattern, string)
        if len(_match) == 1:
            note = _match[0]
            note = note.split('(')[1].split(')')[0]
            self.note = f'{note}'
            return string.replace(_match[0], ' ')
        elif len(_match) > 1:
            raise ValueError('ParseName.getNote: Multiple notes found in filename: {}'.format(_match))
        else:
            return string


    def getMachine(self, string:str):
        """
        Get machine from filename, then proceed to remove it from the filename.
        """
        results = []
        remaining_string = string
        for machine in self.supported_machines:
            if machine.name.lower() in string:
                remaining_string = remaining_string.replace(machine.name.lower(), ' ')
                results.append(machine.name)

        if len(results) == 1:
            self.machine = results[0]
            return remaining_string
        elif len(results) > 1:
            raise ValueError('ParseName.getMachine: Multiple machines found in filename: {}'.format(results))
        else:
            return remaining_string
    def __getElnBook(self):
        assay = self.assay
        assayObj = self.assayObj
        if assay is None or assayObj is None:
            return None
        string = f"{assayObj} {assay}"
        eln_book = self.assay_to_eln_book.get(string)
        return eln_book

    def parseMatch(self, string:str, anchorPack:list[AnchorNameWrapper],
                       unique:bool = True, cropString:bool = True, nullable:bool = False):
        """
        Parse the string based on the anchorPack
        :param string: accept lowercase filename(cropped or not cropped depending on the anchorPack)
        :param anchorPack: A list of AnchorNameWrapper
        :param unique: if True, it will check if the match is unique, default is True
        :param cropString: if True, it will remove the matched part from the string, default is True
        :param nullable: if True, it will return None if no match is found, default is False
        :return: None|str|list[str] depending on the unique and cropString and nullable
        """

        results = []
        cropped_string = string
        for wrapper in anchorPack:
            string_name = wrapper.matchAndRemove(cropped_string)
            if string_name[1] is not None:
                cropped_string = string_name[0]
                name = string_name[1]
                if name is not None and name != '':
                    results.append(name)


        if len(results) == 0:
            if not nullable:
                if not self.all_nullable:
                    raise ValueError(f'ParseName.parseMatch: No match found in the filename: {self.file_name}, using anchorPack: {anchorPack}')
                else:
                    if not cropString:
                        return None
                    else:
                        return string, None
            else:
                if not cropString:
                    return None
                else:
                    return cropped_string, None
        elif len(results) > 1:
            if unique:
                raise ValueError(f'ParseName.parseMatch: Multiple matches found in the filename, using anchorPack: {anchorPack}')
            if not cropString:
                return results
            else:
                return cropped_string, results

        else:
            if not cropString:
                return results[0]
            else:
                return cropped_string, results[0]

    @property
    def standard_name(self):
        date = f'Date{self.date}'
        formatted_name = f'{date}_{self.primary_cell}_{self.assay}'
        if self.project_id is not None:
            formatted_name = f'{formatted_name}_Project {self.project_id}'
        if self.note is not None:
            formatted_name = f'{formatted_name}_({self.note})'
        if self.machine is not None:
            formatted_name = f'{formatted_name}_{self.machine}'
        if self.part is not None and self.part != 0:
            formatted_name = f'{formatted_name}_PART{self.part}'
        if self.data_type is not None:
            formatted_name = f'{formatted_name}_{self.data_type.upper()}'
        return formatted_name

    @property
    def standard_eln_name(self):
        formatted_name = f'{self.project_id}_{self.date}_{self.primary_cell}_{self.assay}'
        if self.note is not None:
            formatted_name = f'{formatted_name}_({self.note})'
        return formatted_name