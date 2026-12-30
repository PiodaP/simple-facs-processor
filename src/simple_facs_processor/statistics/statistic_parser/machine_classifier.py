from pathlib import Path

from simple_facs_processor.statistics.statistic_parser.bd_flowjo_parser import (
    BDFACSStatisticParser,
)
from simple_facs_processor.statistics.statistic_parser.beckman_cytexpert_parser import (
    BeckmanCytExpertFACSStatisticsParser,
)
from simple_facs_processor.statistics.statistic_parser.beckman_flowjo_parser import (
    BeckmanFlowjoFACSSTATISTICSParser,
)
lazy from simple_facs_processor.statistics.statistic_parser.facs_statistics_parser_base import (
    FACSStatisticsParserBase,
)

parsers = [
    BeckmanCytExpertFACSStatisticsParser,
    BeckmanFlowjoFACSSTATISTICSParser,
    BDFACSStatisticParser,
]


def get_parser(
    file_path: Path, head_rows: list[tuple]
) -> type[FACSStatisticsParserBase]:
    valid_parsers = []
    for parser in parsers:
        if parser.machine_classifier(
            file_path=file_path,
            head_rows=head_rows,
        ):
            valid_parsers.append(parser)
    if len(valid_parsers) == 0:
        raise ValueError("Unrecognizable statistics format, please check your data.")
    if len(valid_parsers) > 1:
        msg = f"Multiple parser matched, please update the parsers: {', '.join(x.__name__ for x in valid_parsers)}."
        raise ValueError(msg)
    return valid_parsers[0]
