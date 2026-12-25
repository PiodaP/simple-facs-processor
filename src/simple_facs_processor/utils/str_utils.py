import re
import unicodedata

PUNCT_MAP = str.maketrans(
    {
        # Quotes & Apostrophes
        "‘": "'",
        "’": "'",
        "‚": "'",
        "‛": "'",
        "＇": "'",
        "“": '"',
        "”": '"',
        "„": '"',
        "‟": '"',
        "＂": '"',
        "«": '"',
        "»": '"',
        "‹": "'",
        "›": "'",
        "「": '"',
        "」": '"',
        "『": '"',
        "』": '"',
        # Dashes & Hyphens
        "‐": "-",
        "‑": "-",
        "‒": "-",
        "–": "-",
        "—": "-",
        "―": "-",
        "−": "-",
        # CJK & Miscellaneous Punctuation
        "。": ".",
        "．": ".",
        "｡": ".",
        "、": ",",
        "，": ",",
        "､": ",",
        "：": ":",
        "；": ";",
        "！": "!",
        "？": "?",
        "（": "(",
        "）": ")",
        "【": "[",
        "】": "]",
        "［": "[",
        "］": "]",
        "｛": "{",
        "｝": "}",
        "〜": "~",
        "～": "~",
        "・": ".",
        "·": ".",
        "•": "*",
        "…": "...",
        "‥": "..",
        # Math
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
        "＝": "=",
        "＠": "@",
        "＃": "#",
        "％": "%",
        "＆": "&",
        "＊": "*",
        "＋": "+",
        "｜": "|",
        "＄": "$",
        "＾": "^",
        "＜": "<",
        "＞": ">",
        "　": " ",
        " ": " ",
        "＼": "\\",
        "／": "/",
        "《": "<",
        "》": ">",
        "｀": "`",
    }
)


def normalize_string(text: str, *, collapse_spaces: bool = False) -> str:
    # 1. NFKC converts full-width ASCII variants and non-breaking spaces (\xa0, \u2000-\u200a, \u3000)
    text = unicodedata.normalize("NFKC", text)

    # 2. Map remaining Unicode punctuation to ASCII equivalents
    text = text.translate(PUNCT_MAP)

    # 3. Normalize remaining exotic whitespace (like zero-width spaces) to standard ASCII space
    text = re.sub(r"[^\S\r\n]+", " ", text)

    if collapse_spaces:
        text = re.sub(r" +", " ", text).strip()

    return text
