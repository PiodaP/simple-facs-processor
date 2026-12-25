import re
from abc import ABC, abstractmethod

from pioda_utils import AnchorNameWrapper

PARAMS = {
    "cytoflex": [
        "GeoMean",
        "Mean",
        "Median",
        "rCV",
        "rSD",
        "CV",
        "SD",
        "颗粒数",
        "%父群",
        "%总数",
        "Events",
        "% Parent",
        "% Total",
        "Ratio",
    ],
    "tecan": ["Fluorescence Top Reading", "Luminescence", "Absorbance"],
    "agilent": [
        "Count",
        "Parent",
        "Grandparent",
        "All",
        "Mean",
        "rCV",
        "CV",
        "HPCV",
        "rSD",
        "SD",
        "Median",
        "Stain Index",
    ],
    "flowjo": ["Count", "Freq. of Total", "Freq. of Parent", "Mean"],
}


HEADER_ANCHOR = {
    "cytoflex": AnchorNameWrapper([r"试管名称：|Tube Name:"], "original name"),
    "tecan": AnchorNameWrapper([r"Application: Tecan i-control"], "tecan"),
    # 'agilent': AnchorNameWrapper('Mean'),
    # "flowjo": AnchorNameWrapper('Mean')
}


MACHINE_VALIDATORS = {
    "csv": [
        AnchorNameWrapper([r"试管名称：|Tube Name:"], "cytoflex"),
    ],
    "xlsx": [
        AnchorNameWrapper([r"Application: Tecan i-control"], "tecan"),
        AnchorNameWrapper([r"\|"], "flowjo"),
    ],
}


PLATE_WELL_PATTERNS = {"cytoflex": r"\d+\-.+\-[A-Z]+\d+"}

STANDARD_HEADER = [
    "plate",
    "plate_row",
    "plate_col",
    "gate",
    "param",
    "channel",
    "data",
]


class StatisticRawData(ABC):
    def __init__(self, file_path):
        self.file_path = file_path
        self.standard_df = None
        self.ori_df = None

    @abstractmethod
    def _getOri(self): ...

    @abstractmethod
    def _getStandard(self): ...

    def extractPlateWell(self, x: str, plate_well_pattern):
        try:
            assert isinstance(x, str)
            _match = re.findall(plate_well_pattern, x)
            assert len(_match) == 1
            _match = _match[0]
            assert x.replace(_match, "") == ""
            plate, _, well = _match.split("-")
            return int(plate), well
        except Exception as e:
            msg = f"StatisticRawData.extractPlateWell: Failed sample name validation! Error:{x} {e}"
            raise ValueError(msg)

    def extractPlateRowCol(self, x: str):
        try:
            assert isinstance(x, str)
            _row, _col = re.search(r"([A-Z]+)(\d+)", x).groups()
            return _row, str(int(_col))
        except Exception as e:
            raise ValueError(
                f"StatisticRawData.extractPlateRowCol: Failed extract plate row and col! Error:{x} {e}"
            )
