from abc import ABC, abstractmethod
from pathlib import Path

from simple_facs_processor.utils.excel_data import ExcelDataSheet


class FACSStatisticsBase(ABC):
    @abstractmethod
    def parse_result(self, file_path: Path): ...
    @abstractmethod
    def plate_view_sheet(self) -> ExcelDataSheet: ...
    @abstractmethod
    def vertical_view_sheet(self) -> ExcelDataSheet: ...
    @abstractmethod
    def horizontal_view_sheet(self) -> ExcelDataSheet: ...
