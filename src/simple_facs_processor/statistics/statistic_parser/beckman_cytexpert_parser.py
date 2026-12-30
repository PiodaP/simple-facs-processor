from pathlib import Path
from typing import Any

from simple_facs_processor.statistics.statistic_parser.facs_statistics_parser_base import (
    FACSStatisticsParserBase,
)
lazy from simple_facs_processor.statistics.types import FACSStatistics


class BeckmanCytExpertFACSStatisticsParser(FACSStatisticsParserBase):
    header_classifier_const = ("Experiment Name:", "实验名称：")
    column_classifier_const = ("试管名称：", "Tube Name:")

    def __init__(self, file_path: Path) -> None:
        super().__init__()
        self._file_path = file_path

    @property
    def file_path(self) -> Path:
        return self._file_path

    @classmethod
    def matchine_classifier(
        cls,
        file_path: Path,
        head_rows: list[tuple[Any, ...]],
    ) -> bool:
        if file_path.suffix != ".csv":
            return False
        if len(head_rows) >= 3:
            header_first_value = None if len(head_rows[0]) == 0 else head_rows[0][0]
            column_first_value = None if len(head_rows[2]) == 0 else head_rows[2][0]
            if (
                header_first_value in cls.header_classifier_const
                and column_first_value in cls.column_classifier_const
            ):
                return True
        return False

    def read_raw(self, path: Path) -> list[tuple[Any, ...]]:
        with path.open("r") as f:
            lines = f.readlines()
            return [tuple(x.split(",")) for x in lines]

