from dataclasses import dataclass, field
from typing import Optional

from xlsx_json_python.common import CompressPrimitiveList


@dataclass
class XlsxJsonAlignment:
    horizontal: Optional[str] = field(default=None)
    vertical: Optional[str] = field(default=None)


@dataclass
class XlsxJsonSide:
    style: Optional[str] = field(default=None)
    color: Optional[str] = field(default=None)


@dataclass
class XlsxJsonBorder:
    top: Optional[XlsxJsonSide] = field(default=None)
    bottom: Optional[XlsxJsonSide] = field(default=None)
    left: Optional[XlsxJsonSide] = field(default=None)
    right: Optional[XlsxJsonSide] = field(default=None)


@dataclass
class XlsxJsonColor:
    type: str
    value: Optional[int] = field(default=None)
    rgb: Optional[str] = field(default=None)  # type = "rgb"
    tint: Optional[float] = field(default=None)  # 明暗補正 type = "theme"


@dataclass
class XlsxJsonFill:
    bg_color: Optional[XlsxJsonColor] = field(default=None)
    fg_color: Optional[XlsxJsonColor] = field(default=None)
    pattern_type: Optional[str] = field(default=None)


@dataclass
class XlsxJsonFont:
    name: str = ""
    font_size: Optional[float] = None
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    strike: Optional[bool] = None  # 取り消し線
    outline: Optional[bool] = None  # 輪郭のみ表示
    shadow: Optional[bool] = None  # 影付き文字
    condense: Optional[bool] = None  # 文字間を狭める
    extend: Optional[bool] = None  # 文字間を広げる
    underline: Optional[str] = None  # "oubleAccounting", "double", "single", "singleAccounting"
    vert_align: Optional[str] = None  # 縦位置：上付き・下付き。"baseline", "superscript"(上付き), "subscript"(下付き)
    scheme: Optional[str] = None  # フォントスキーム。 "major"(見出し用フォント),"minor"(本文用フォント)


@dataclass
class XlsxJsonCell:
    alignment: Optional[XlsxJsonAlignment] = field(default=None)
    border: Optional[XlsxJsonBorder] = field(default=None)
    fill: Optional[XlsxJsonFill] = field(default=None)
    font: Optional[XlsxJsonFont] = field(default=None)
    value: Optional[str] = field(default=None)
    value_type: Optional[str] = field(default=None)


@dataclass
class XlsxJsonMergeCell:
    tl_address: str = ""  # top-left
    br_address: str = ""  # bottom-right


@dataclass
class XlsxJsonWorksheet:
    sheet_name: str = ""
    cell_map: Optional[dict[str, XlsxJsonCell]] = field(default=None)
    column_width_list: Optional[CompressPrimitiveList] = field(default=None)  # 0始まり
    row_height_list: Optional[CompressPrimitiveList] = field(default=None)  # 0始まり
    merge_cell_list: Optional[XlsxJsonMergeCell] = field(default=None)


@dataclass
class XlsxJsonWorkbook:
    default_font: Optional[bool] = None
    default_font_size: Optional[float] = None
    default_row_height: Optional[float] = None
    default_col_width: Optional[float] = None


@dataclass
class XlsxJson:
    worksheet_vec: list[XlsxJsonWorksheet] = field(default_factory=list)
