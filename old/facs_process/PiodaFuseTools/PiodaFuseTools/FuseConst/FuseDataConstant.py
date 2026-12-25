from decimal import Decimal

import numpy as np
import pandas as pd
from pioda_utils import AnchorNameWrapper

from PiodaFuseTools.FuseConst.FuseGeneralConstant import GeneralSettings


class FuseDataGeneralSettings(GeneralSettings):
    fuse_groups = ("CellBiology:Screening",)
    supported_project_ids = (
        AnchorNameWrapper([r"(?:^|[\W_]+)AF2800(?:$|[\W_]+)"], "AF2800"),
        AnchorNameWrapper([r"(?:^|[\W_]+)AF8000(?:$|[\W_]+)"], "AF8000"),
        AnchorNameWrapper([r"(?:^|[\W_]+)AF2801(?:$|[\W_]+)"], "AF2801"),
        AnchorNameWrapper([r"(?:^|[\W_]+)AF1022(?:$|[\W_]+)"], "AF1022"),
        AnchorNameWrapper([r"(?:^|[\W_]+)AF3000(?:$|[\W_]+)"], "AF3000"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB8000(?:$|[\W_]+)"], "FB8000"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB2000(?:$|[\W_]+)"], "FB2000"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB3000(?:$|[\W_]+)"], "FB3000"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB2400(?:$|[\W_]+)"], "FB2400"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB5000(?:$|[\W_]+)"], "FB5000"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB2100(?:$|[\W_]+)"], "FB2100"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB2800(?:$|[\W_]+)"], "FB2800"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB2821(?:$|[\W_]+)"], "FB2821"),
        AnchorNameWrapper([r"(?:^|[\W_]+)FB2825(?:$|[\W_]+)"], "FB2825"),
        AnchorNameWrapper([r"(?:^|[\W_]+)AZ0001(?:$|[\W_]+)"], "AZ0001"),
    )
    standard_suffix = (
        AnchorNameWrapper([r"(?:^|[\W_]+)plan(?:$|[\W_]+)"], "PLAN"),
        AnchorNameWrapper([r"(?:^|[\W_]+)sorted(?:$|[\W_]+)"], "SORTED"),
        AnchorNameWrapper([r"(?:^|[\W_]+)statistic(?:$|[\W_]+)"], "STATISTIC"),
        AnchorNameWrapper([r"(?:^|[\W_]+)result(?:$|[\W_]+)"], "RESULT"),
        AnchorNameWrapper([r"(?:^|[\W_]+)serial(?:$|[\W_]+)"], "SERIAL"),
        AnchorNameWrapper([r"(?:^|[\W_]+)raw[\W_]*data(?:$|[\W_]+)"], "RAWDATA"),
    )
    supported_machines = (
        AnchorNameWrapper([r"(?:^|[\W_]+)cytoflex(?:$|[\W_]+)"], "cytoflex"),
        AnchorNameWrapper([r"(?:^|[\W_]+)tecan(?:$|[\W_]+)"], "tecan"),
        AnchorNameWrapper([r"(?:^|[\W_]+)flowjo(?:$|[\W_]+)"], "flowjo"),
    )

    assay_to_eln_book = {
        "Activated PBMC pSTAT5": "N240725",
        "Activated Cyno PBMC pSTAT5": "N240725",
        "Fresh PBMC pSTAT5": "N240749",
        "CMV stimulated PBMC pSTAT5": "N240827",
        "Activated PBMC pSTAT3": "N240790",
        "Activated Cyno PBMC pSTAT3": "N240790",
        "Fresh PBMC pSTAT3": "N240790",
        "CMV stimulated PBMC pSTAT3": "N240827",
        "Activated PBMC pSTAT4": "N250836",
        "Activated Cyno PBMC pSTAT4": "N250836",
        "Fresh PBMC pSTAT4": "N250836",
        "CMV stimulated PBMC pSTAT4": "N250836",
        "Activated PBMC pSTAT1": "N240802",
        "Activated CD8 Grz B": "N240750",
        "Exhausted CD8 Proliferation": "N240751",
        "Fresh Pan T Grz B": "N240777",
        "Activated PBMC pSMAD": "N240786",
    }
    assay_to_eln_template = {
        "Activated PBMC pSTAT5": "Activated PBMC pSTAT5 (auto)",
        "Activated Cyno PBMC pSTAT5": "Activated Cyno PBMC pSTAT (auto)",
        "Fresh PBMC pSTAT5": "Fresh PBMC pSTAT5 (auto)",
        "CMV stimulated PBMC pSTAT5": "CMV stimulated PBMC pSTAT5 (auto)",
        "Activated PBMC pSTAT3": "Activated PBMC pSTAT3 (auto)",
        "Activated Cyno PBMC pSTAT3": "Activated Cyno PBMC pSTAT (auto)",
        "Fresh PBMC pSTAT3": "Fresh PBMC pSTAT3 (auto)",
        "CMV stimulated PBMC pSTAT3": "CMV stimulated PBMC pSTAT3 (auto)",
        "Activated PBMC pSTAT4": "Activated PBMC pSTAT4 (auto)",
        "Activated Cyno PBMC pSTAT4": "Activated Cyno PBMC pSTAT (auto)",
        "Fresh PBMC pSTAT4": "Fresh PBMC pSTAT4 (auto)",
        "CMV stimulated PBMC pSTAT4": "CMV stimulated PBMC pSTAT4 (auto)",
        "Activated PBMC pSTAT1": "Activated PBMC pSTAT1 (auto)",
        "Activated CD8 Grz B": "Activated CD8 Grz B (auto)",
        "Exhausted CD8 Proliferation": "Exhausted CD8 Proliferation (auto)",
        "Fresh Pan T Grz B": "Fresh PanT Grz B (auto)",
        "Activated PBMC pSMAD": "Activated PBMC pSMAD (auto)",
    }
    param_alias = [
        AnchorNameWrapper([r"MFI|Mean|Median|GeoMean"], "MFI"),
        AnchorNameWrapper([r"Event|颗粒数"], "Event"),
        AnchorNameWrapper([r"parent|父群"], "% Parent"),
    ]

    @property
    def eln_book_to_assays(self):
        _res = {}
        for k, v in self.assay_to_eln_book.items():
            if v not in _res:
                _res[v] = [k]
            _res[v].append(k)
        return _res


class FusePlanSettings:
    expected_sheets = {"dilution": "plan", "cell_info": "cell_info"}
    header_anchor = AnchorNameWrapper(
        [
            ["protein", "description"],
        ],
        "protein_description",
    )
    expected_cols = (
        header_anchor,
        AnchorNameWrapper(
            [
                ["project", "id"],
            ],
            "project_id",
        ),
        AnchorNameWrapper([r"mapping"], "mapping"),
        AnchorNameWrapper(
            [r"\d+[\W]*\*[\W]*concentration[\W]*\(.*\)"], "original_name"
        ),
        AnchorNameWrapper([["concentration", "um"]], "conc_uM"),
        AnchorNameWrapper(
            [["concentration", "mg"], ["final", "mg", "ml"]], "conc_mgML"
        ),
        AnchorNameWrapper(
            [["diluent", "volume"], ["protein", "volume"]], "diluent_volume"
        ),
        AnchorNameWrapper([["primary", "id"]], "primary_id"),
        AnchorNameWrapper([["secondary", "id"]], "secondary_id"),
        AnchorNameWrapper([["control", "type"], ["if", "control"]], "control_type"),
    )
    additional_cols = (
        AnchorNameWrapper(
            [r"serial[\W_]+dilution[\W_]+factor"], "serial_dilution_factor"
        ),
        AnchorNameWrapper([r"start"], "start"),
        AnchorNameWrapper([r"end"], "end"),
        AnchorNameWrapper(
            [r"serial[\W_]+dilution[\W_]+orientation"], "serial_dilution_orientation"
        ),
        AnchorNameWrapper(
            [r"initial[\W_]+dilution[\W_]+factor"], "initial_dilution_factor"
        ),
        AnchorNameWrapper([r"unit"], "unit"),
        AnchorNameWrapper([r"working[\W_]+conc"], "working_conc"),
        AnchorNameWrapper([r"plate"], "plate"),
        AnchorNameWrapper([r"position[\W_]+idx"], "position_idx"),
        AnchorNameWrapper(["orientation"], "orientation"),
        AnchorNameWrapper([r"block"], "blocker"),
        AnchorNameWrapper([r"note"], "note"),
        AnchorNameWrapper([r"co[\W_]+stimulant"], "co_stimulant"),
        AnchorNameWrapper(
            [r"co[\W_]+assay[\W_]+object|co[\W_]+culture[\W_]+cell"], "co_assay_object"
        ),
        AnchorNameWrapper([r"special[\W_]+neg[\W_]+position"], "special_neg_position"),
        AnchorNameWrapper(
            [r"single[\W_]+repeat|single[\W_]+parallel|not[\W_]+include[\W_]+conc"],
            "single_repeat",
        ),
    )
    customization_cols = {
        "serial_dilution_factor": Decimal(5),
        "blocker": "N/A",
        "co_stimulant": "N/A",
        "co_assay_object": "N/A",
        "initial_dilution_factor": "NOT NULLABLE",
        "unit": "NOT NULLABLE",
        "working_conc": "NOT NULLABLE",
        "plate": "NOT NULLABLE",
        "position_idx": "NOT NULLABLE",
        "orientation": "vertical",
        "start": 0,
        "end": 0,
        "serial_dilution_orientation": "NOT NULLABLE",
        "special_neg_position": None,
        "single_repeat": False,
        "note": "N/A",
    }


class ScreeningDataGeneralSettings:
    supported_assays = (
        AnchorNameWrapper([r"(?:^|[\W_]+)pstat5(?:$|[\W_]+)"], "pSTAT5"),
        AnchorNameWrapper([r"(?:^|[\W_]+)pstat4(?:$|[\W_]+)"], "pSTAT4"),
        AnchorNameWrapper([r"(?:^|[\W_]+)pstat3(?:$|[\W_]+)"], "pSTAT3"),
        AnchorNameWrapper([r"(?:^|[\W_]+)pstat1(?:$|[\W_]+)"], "pSTAT1"),
        AnchorNameWrapper([r"(?:^|[\W_]+)psmad(?:$|[\W_]+)"], "pSMAD"),
        AnchorNameWrapper([r"(?:^|[\W_]+)itreg(?:$|[\W_]+)"], "iTreg"),
        AnchorNameWrapper([r"(?:^|[\W_]+)proliferation(?:$|[\W_]+)"], "Proliferation"),
        AnchorNameWrapper(
            [
                r"(?:^|[\W_]+)granzyme[\W_]+b(?:$|[\W_]+)",
                r"(?:^|[\W_]+)grz[\W_]+b(?:$|[\W_]+)",
            ],
            "Grz B",
        ),
    )
    supported_cells = (
        AnchorNameWrapper(
            [
                r"(?:^|[\W_]+)(?:fresh\+activated|activated\+fresh)[\W_]+pbmc(?:$|[\W_]+)"
            ],
            "Fresh+Activated PBMC",
        ),
        AnchorNameWrapper(
            [r"(?:^|[\W_]+)(?:ac|activated)[\W_]+pbmc(?:$|[\W_]+)"], "Activated PBMC"
        ),
        AnchorNameWrapper(
            [r"(?:^|[\W_]+)(?:ac|activated)[\W_]+cyno[\W_]+pbmc(?:$|[\W_]+)"],
            "Activated Cyno PBMC",
        ),
        AnchorNameWrapper(
            [r"(?:^|[\W_]+)(?:ac|activated)[\W_]+b[\W_]+cell(?:$|[\W_]+)"],
            "Activated B Cell",
        ),
        AnchorNameWrapper([r"(?:^|[\W_]+)fresh[\W_]+pbmc(?:$|[\W_]+)"], "Fresh PBMC"),
        AnchorNameWrapper(
            [r"(?:^|[\W_]+)fresh[\W_]+cyno[\W_]+pbmc(?:$|[\W_]+)"], "Fresh Cyno PBMC"
        ),
        AnchorNameWrapper([r"(?:^|[\W_]+)fresh[\W_]+cd4(?:$|[\W_]+)"], "Fresh CD4"),
        AnchorNameWrapper(
            [r"(?:^|[\W_]+)exhausted[\W_]+cd8(?:$|[\W_]+)"], "Exhausted CD8"
        ),
        AnchorNameWrapper(
            [r"(?:^|[\W_]+)activated[\W_]+cd8(?:$|[\W_]+)"], "Activated CD8"
        ),
        AnchorNameWrapper([r"(?:^|[\W_]+)pan[\W_]+t(?:$|[\W_]+)"], "Fresh Pan T"),
        AnchorNameWrapper(
            [r"(?:^|[\W_]+)cmv(?:[\W_]+|[\W_]+stimulated[\W_]+)pbmc(?:$|[\W_]+)"],
            "CMV stimulated PBMC",
        ),
        AnchorNameWrapper([r"(?:^|[\W_]+)cell[\W_]+line(?:$|[\W_]+)"], "Cell Line"),
        AnchorNameWrapper(
            [
                r"(?:^|[\W_]+)fresh[\W_]+mouse[\W_]+(?:spleen|pbmc|splenocyte)(?:$|[\W_]+)"
            ],
            "Fresh Mouse Splenocyte",
        ),
        AnchorNameWrapper(
            [
                r"(?:^|[\W_]+)(?:ac|activated)[\W_]+mouse[\W_]+(?:spleen|pbmc|splenocyte)(?:$|[\W_]+)"
            ],
            "Activated Mouse Splenocyte",
        ),
    )


gating_order = [
    "CD19+",
    "CD3-/CD16-",
    "CD4+",
    "CD3+/CD8-",
    "CD4+/FOXP3-",
    "CD3+/CD8-/FOXP3-",
    "CD8+",
    "CD3+/CD4-",
    "CD8+/TET+",
    "CD3+/CD4-/TET+",
    "CD8+/TET-",
    "CD3+/CD4-/TET-",
    "CD3-/CD56+",
    "CD3-/CD16+",
    "CD4+/FOXP3+",
    "CD3+/CD8-/FOXP3+",
    "myeloid",
    "myeloid+",
]
percentile_suffixes = [
    "pSTAT5+",
    "pSTAT4+",
    "pSTAT3+",
    "pSTAT1+",
    "pSMAD+",
]
gating_order = gating_order + [
    f"{prefix}/{suffix}" for prefix in gating_order for suffix in percentile_suffixes
]

para_order = [
    "MFI",
    "% Parent",
]
