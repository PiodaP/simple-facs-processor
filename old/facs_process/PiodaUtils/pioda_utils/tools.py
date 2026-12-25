import os
import re
from collections.abc import Callable

import pandas as pd
import xlwings as xw


def alphabetTokenizer(string: str, decode: bool = False) -> str:
    """
    Convert alphabetical string to numerical string, every character is a two-digit number,
    with A as 01, B as 02, C as 03, etc.
    :param string:
    :param decode: if True, convert numerical string to alphabetical string
    :return:
    """
    alphabet_enc = {
        "A": "01",
        "B": "02",
        "C": "03",
        "D": "04",
        "E": "05",
        "F": "06",
        "G": "07",
        "H": "08",
        "I": "09",
        "J": "10",
        "K": "11",
        "L": "12",
        "M": "13",
        "N": "14",
        "O": "15",
        "P": "16",
        "Q": "17",
        "R": "18",
        "S": "19",
        "T": "20",
        "U": "21",
        "V": "22",
        "W": "23",
        "X": "24",
        "Y": "25",
        "Z": "26",
    }
    alphabet_dec = {
        "01": "A",
        "02": "B",
        "03": "C",
        "04": "D",
        "05": "E",
        "06": "F",
        "07": "G",
        "08": "H",
        "09": "I",
        "10": "J",
        "11": "K",
        "12": "L",
        "13": "M",
        "14": "N",
        "15": "O",
        "16": "P",
        "17": "Q",
        "18": "R",
        "19": "S",
        "20": "T",
        "21": "U",
        "22": "V",
        "23": "W",
        "24": "X",
        "25": "Y",
        "26": "Z",
    }
    if not isinstance(string, str):
        return string
    num_check = [1, 2, 3, 4, 5, 6, 7, 8, 9, 0]
    if not decode:
        if any(str(x) in string for x in num_check):
            raise ValueError(
                f"alphabetTokenizer: In encoding mode, input string must be all alphabetical, but got {string}"
            )
    if decode:
        if any(x in str(string) for x in alphabet_enc.keys()):
            raise ValueError(
                f"alphabetTokenizer: In decoding mode, iInput string must be all numerical, but got {string}"
            )
    _dict = alphabet_enc if not decode else alphabet_dec
    string = string.upper()

    return "".join([_dict.get(x, x) for x in string])


def concToNm(unit: str, value: float) -> float:
    """
    Convert concentration to nano molar
    :param unit:
    :param value:
    :return:
    """
    unit = unit.lower()
    if not isinstance(value, (int, float)):
        return value
    if unit in ["um", "μm"]:
        mul = 1000.0
    elif unit == "nm":
        mul = 1.0
    elif unit == "pm":
        mul = 0.001
    elif unit == "mm":
        mul = 1000000.0
    elif unit == "m":
        mul = 1000000000.0
    else:
        raise NotImplementedError(f"unitConverter: Unit {unit} is not supported")
    return float(value * mul)


def extractDigits(string: str):
    """
    Extract all digits from a string
    :param string:
    :return:
    """
    if not isinstance(string, str):
        if isinstance(string, int | float):
            return string
        else:
            return None
    digit_part = [x for x in string if x.isdigit()]
    if not digit_part:
        return None
    return int("".join(digit_part))


def uniform_punc(string: str):
    if not isinstance(string, str):
        return string

    need_change_indicators = [
        "·",
        "１",
        "２",
        "３",
        "４",
        "５",
        "６",
        "７",
        "８",
        "９",
        "０",
        "－",
        "＝",
        "～",
        "！",
        "＠",
        "＃",
        "￥",
        "％",
        "…",
        "＆",
        "＊",
        "（",
        "）",
        "—",
        "＋",
        "【",
        "】",
        "、",
        "｛",
        "｝",
        "｜",
        "；",
        "：",
        "，",
        "。",
        "／",
        "《",
        "》",
        "？",
        "‘",
        "’",
        "“",
        "”",
        "｀",
        "＄",
        "＾",
        "＿",
        "［",
        "］",
        "＼",
        "．",
        "＜",
        "＞",
        "＂",
        "〝",
        "〞",
        "　",
        " ",
    ]

    if not any(x.lower() in string.lower() for x in need_change_indicators):
        return string

    special_handling = {"……": "^", "——": "_"}
    for old, new in special_handling.items():
        if old.lower() in string.lower():
            string = string.replace(old, new)

    double_quotations = ["“", "”", "＂", "〝", "〞"]
    single_quotations = ["‘", "’"]
    for old in double_quotations:
        if old.lower() in string.lower():
            string = string.replace(old, '"')

    for old in single_quotations:
        if old.lower() in string.lower():
            string = string.replace(old, "'")

    char_trans_table = {
        "·": "",
        "１": "1",
        "２": "2",
        "３": "3",
        "４": "4",
        "５": "5",
        "６": "6",
        "７": "7",
        "８": "8",
        "９": "9",
        "０": "0",
        "－": "-",
        "＝": "=",
        "～": "~",
        "！": "!",
        "＠": "@",
        "＃": "#",
        "￥": "$",
        "％": "%",
        "…": "",
        "＆": "&",
        "＊": "*",
        "（": "(",
        "）": ")",
        "—": "_",
        "＋": "+",
        "【": "[",
        "】": "]",
        "、": "\\",
        "｛": "{",
        "｝": "}",
        "｜": "|",
        "；": ";",
        "：": ":",
        "，": ",",
        "。": ".",
        "／": "/",
        "《": "<",
        "》": ">",
        "？": "?",
        "｀": "`",
        "＄": "$",
        "＾": "^",
        "＿": "_",
        "［": "[",
        "］": "]",
        "＼": "\\",
        "．": ".",
        "＜": "<",
        "＞": ">",
        "　": " ",
        " ": " ",
    }
    for old, new in char_trans_table.items():
        if old.lower() in string.lower():
            string = string.replace(old, new)
    return string


def strip_quotations(string: str):
    if not isinstance(string, str):
        return string
    quotations = ["'", '"']
    if isinstance(string, str) and any(y in string for y in quotations):
        for y in quotations:
            if y in str(string):
                string = string.replace(y, "")
        string = string.strip()
        string = clean_string(string)
    return string


def clean_string(string: str, quotationless: bool = True):
    """
    Returns string with no extra whitespace, and all universal punctuations
    :param string:
    :param quotationless: If True, removes all quotation marks
    :return:
    """
    if not isinstance(string, str):
        return string
    string = uniform_punc(string)
    if quotationless:
        string = strip_quotations(string)
    string_parts = string.split(" ")
    cleaned_parts = [x.strip() for x in string_parts if str(x).strip() != ""]
    return " ".join(cleaned_parts)


class SheetBuilder:
    def __init__(
        self,
        sheet: str,
        position: str,
        data: pd.DataFrame,
        other_process_func: Callable | None = None,
    ):
        """
        SheetBuilder stores all the information to build a sheet with pd.Dataframe, it's based on xlwings, if you're going
        to use additional_process, the function must be based on xlwings, and it must has excel_sheet, position and df arguments!
        :param sheet:
        :param position:
        :param data:
        :param other_process_func:
        """
        self.sheet = sheet
        self.position = position
        self.data = data
        self.other_process_func = other_process_func

    def additional_process(self, excel_sheet):
        """
        Additional process function must be based on xlwings!
        :param excel_sheet:
        :return:
        """
        if self.other_process_func:
            return self.other_process_func(
                excel_sheet=excel_sheet, position=self.position, df=self.data
            )
        return





def writeToExcel(save_path, sheet_data: list[SheetBuilder], other_wb=None):
    if len(sheet_data) == 0:
        return
    sheets = list({x.sheet: "" for x in sheet_data}.keys())
    sheets = sheets[::-1]
    if other_wb is None:
        app = xw.App(visible=False)
        app.api.DisplayAlerts = False
        if os.path.exists(save_path):
            wb = xw.Book(save_path)
        else:
            wb = xw.Book()
    else:
        wb = other_wb

    existing_sheets = [
        x for x in wb.sheet_names if "sheet1" not in str(x).replace(" ", "").lower()
    ]

    try:
        for sheet in sheets:
            if sheet in existing_sheets:
                continue
            if existing_sheets:
                wb.sheets.add(name=sheet, after=wb.sheets[-1])
            else:
                wb.sheets.add(name=sheet)

        for sheet in sheet_data:
            excel_sheet = wb.sheets[sheet.sheet]
            target_range = excel_sheet.range(sheet.position)
            target_range.options(pd.DataFrame, index=False).value = sheet.data
            if sheet.other_process_func:
                sheet.additional_process(excel_sheet=excel_sheet)
        if wb is not None:
            deleting_sheets = [
                x for x in wb.sheets if "sheet1" in str(x).replace(" ", "").lower()
            ]
            # for s in existing_sheets:
            #     wb.sheets[s].api.Move(Before=wb.sheets[0].api)
            for s in deleting_sheets:
                wb.sheets[s].delete()
            wb.save(save_path)
    except Exception as e:
        raise e
    finally:
        if other_wb is None:
            wb.close()
            app.quit()


# if __name__ == '__main__':
#     l = ['control type', 'Project ID' 'ID', 'Protein description', 'Final Concentration(M mol/L) uM', 'Final MG/ML', '3*concentration(μM)', 'PBS volume(μL)', 'mapping', 'Proteins volume(μL)', 'serial dilution factor']
#     anchor = AnchorNameWrapper([r'\d+[\W]*\*[\W]*concentration[\W]*\(.*\)'], 'original_name')
#     new_l = [anchor.simpleMatch(x) for x in l if anchor.simpleMatch(x) is not None]
#     print(new_l)
