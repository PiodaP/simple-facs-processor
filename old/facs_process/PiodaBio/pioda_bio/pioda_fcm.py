import csv
import os.path

import pandas as pd

from pioda_bio.const import *


class CytoflexRawData(StatisticRawData):
    def __init__(self, file_path):
        super().__init__(file_path)
        if ".csv" not in os.path.basename(file_path):
            raise TypeError(
                "CytoflexRawData.__init__: cytoflex file must be a csv file!"
            )
        self.ori_df = self._getOri()
        self.standard_df = self._getStandard()

    def _getOri(self):
        data_li = []
        with open(self.file_path, encoding="utf-8") as f:
            reader = csv.reader(f)
            for row in reader:
                data_li.append(row)
        df = pd.DataFrame(data_li)
        return df

    def _getStandard(self):
        header_anchor = HEADER_ANCHOR["cytoflex"]
        params = PARAMS["cytoflex"]
        plate_well_pattern = PLATE_WELL_PATTERNS["cytoflex"]
        final_header = STANDARD_HEADER
        df = self.ori_df.copy()

        header_row, header_col = header_anchor.dfGetAnchorPosition(df)
        header = df.iloc[header_row, :].tolist()
        df = df.iloc[header_row + 1 :, :]
        header[header_col] = "sample"
        df.columns = header
        data_cols = [x for x in header if any(y in str(x) for y in params)]
        if len(data_cols) == 0:
            raise ValueError(
                "CytoflexRawData.__getStandard: raw data has been changed or parameter in the raw data is not supported!"
            )
        header = ["sample"] + data_cols
        df = df[header]
        df = pd.melt(
            df,
            id_vars=["sample"],
            value_vars=data_cols,
            var_name="gate_param_channel",
            value_name="data",
        )
        df["gate"] = df["gate_param_channel"].map(
            lambda x: self._separateGateParamChannel(x)
        )
        df[["gate", "param", "channel"]] = pd.DataFrame(
            df["gate"].tolist(), index=df.index
        )
        df["plate"], df["well"] = zip(
            *df["sample"].map(lambda x: self.extractPlateWell(x, plate_well_pattern))
        )
        df["plate_row"], df["plate_col"] = zip(*df["well"].map(self.extractPlateRowCol))
        df = df.sort_values(
            by=["gate", "param", "plate", "plate_col", "plate_row"]
        ).reset_index(drop=True)
        df = df[final_header]
        return df

    def _separateGateParamChannel(self, x):
        gate = seperator = channel = None
        if x == "All Events ":
            gate = "All Events"
            seperator = "Events"
            channel = ""
            return gate, seperator, channel
        params = PARAMS["cytoflex"]
        seperator = None
        for param in params:
            if param in str(x):
                if (
                    "All Events" in str(x)
                    and param == "Events"
                    and str(x).split(" ").count("Events") == 1
                ):
                    continue
                seperator = param
                break
        gate, channel = str(x).split(seperator)
        gate, channel = gate.strip(), channel.strip()
        return gate, seperator, channel
