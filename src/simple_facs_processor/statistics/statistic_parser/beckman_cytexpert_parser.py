import csv
import re
from decimal import Decimal
from pathlib import Path
from typing import Any, ClassVar, TypedDict, cast

from openpyxl.utils.cell import column_index_from_string

from simple_facs_processor.const.statistics.allowed_statistics import AllowedStatistics
from simple_facs_processor.statistics.statistic_parser.facs_statistics_parser_base import (
    FACSStatisticsParserBase,
)
from simple_facs_processor.utils.anchor_name_wrapper import AnchorNameWrapper
lazy from simple_facs_processor.statistics.types import FACSStatistics


class GateChannelStatistics(TypedDict, total=True):
    gate: str
    channel: str | None
    statistics: str


class BeckmanCytExpertFACSStatisticsParser(FACSStatisticsParserBase):
    header_classifier_const = ("Experiment Name:", "实验名称：")  # noqa: RUF001
    column_classifier_const = ("试管名称：", "Tube Name:")  # noqa: RUF001
    header_translation: ClassVar[dict[str, str]] = {
        "颗粒数": AllowedStatistics.COUNT,
        "%父群": AllowedStatistics.PERCENT_PARENT,
        "%总数": AllowedStatistics.PERCENT_TOTAL,
        "Events": AllowedStatistics.COUNT,
        "试管名称：": "Tube Name:",  # noqa: RUF001
    }
    gated_channel_specific_data = AnchorNameWrapper(
        "Gated channel specific data",
        str_pattern=f"^(.*) ({AllowedStatistics.MEAN}|{AllowedStatistics.GEOMEAN}|{AllowedStatistics.MEDIAN}|{AllowedStatistics.CV}|{AllowedStatistics.SD}|{AllowedStatistics.RCV}|{AllowedStatistics.RSD}) (.*)$",
        canonical_name_builder=lambda res: res.full_match,
    )
    gate_specific_data = AnchorNameWrapper(
        "Gate specific data",
        str_pattern=f"^(.*) ({AllowedStatistics.PERCENT_PARENT}|{AllowedStatistics.PERCENT_TOTAL}|{AllowedStatistics.COUNT})$",
        canonical_name_builder=lambda res: res.full_match,
    )
    tube_name_pattern = AnchorNameWrapper(
        "Beckman Tube Name Parser",
        re.compile(r"^(\d+)-.*-([A-Z])(\d+)$"),
        canonical_name_builder=lambda res: res.full_match,
    )

    def __init__(self, file_path: Path) -> None:
        super().__init__()
        self._file_path = file_path

    @property
    def file_path(self) -> Path:
        return self._file_path

    @classmethod
    def machine_classifier(
        cls,
        file_path: Path,
        head_rows: list[tuple[Any, ...]],
    ) -> bool:
        if file_path.suffix != ".csv":
            return False
        if len(head_rows) >= 3:  # noqa: PLR2004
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
            reader = csv.reader(f.readlines())
            lines = [tuple(x) for x in reader]
        total_len = len(lines[3])
        first_line_padding = [None] * (total_len - len(lines[0]))
        second_line = [None] * total_len
        first_line = (*lines[0], *first_line_padding)
        lines = [first_line, tuple(second_line), *lines[2:]]
        return lines

    def parse(
        self,
        rows: list[tuple[Any, ...]],
    ) -> list[FACSStatistics]:
        results = []
        columns = [self._translate_column(x) for x in rows[2]]
        column_parse_map = {
            col: self._parse_gate_channel_statistics(col) for col in columns
        }
        for row in rows[3:]:
            this_row = dict(zip(columns, row, strict=True))
            tube_name = this_row.pop("Tube Name:")
            tube_name_match = self.tube_name_pattern.match_text(tube_name)
            if tube_name_match.match.groups is not None:
                plate, plate_row, plate_col = tube_name_match.match.groups
            else:
                msg = f"Can't parse tube name: {tube_name}"
                raise ValueError(msg)
            plate = int(plate)
            plate_row = int(column_index_from_string(plate_row))
            plate_col = int(plate_col)
            for col, data in this_row.items():
                parsed_col = column_parse_map.get(col)
                if parsed_col is None:
                    continue
                this_data = str(data).replace(",", "").replace("%", "").strip()
                results.append(
                    FACSStatistics(
                        sample_name=tube_name,
                        plate=plate,
                        row=plate_row,
                        col=plate_col,
                        data=Decimal(this_data)
                        if this_data.replace(".", "").isnumeric()
                        else None,
                        channel=parsed_col["channel"],
                        statistics=parsed_col["statistics"],
                        gate=parsed_col["gate"],
                    )
                )
        return results

    def _translate_column(self, col: Any) -> str:
        if not isinstance(col, str):
            return str(col)
        col = cast("str", col)
        this_col = col
        for ori, translate in self.header_translation.items():
            this_col = this_col.replace(ori, translate)
        return this_col

    def _parse_gate_channel_statistics(self, col: str) -> GateChannelStatistics | None:
        first_match = self.gated_channel_specific_data.match_text(
            col,
            raise_if_not_found=False,
        )
        if first_match is not None and first_match.match.groups is not None:
            gate, statistics, channel = first_match.match.groups
            return GateChannelStatistics(
                gate=gate, channel=channel, statistics=statistics
            )
        second_match = self.gate_specific_data.match_text(col, raise_if_not_found=False)
        if second_match is not None and second_match.match.groups is not None:
            gate, statistics = second_match.match.groups
            return GateChannelStatistics(gate=gate, channel=None, statistics=statistics)
        return None
