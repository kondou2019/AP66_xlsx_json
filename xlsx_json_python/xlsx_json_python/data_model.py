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
class XlsxJsonCell:
    alignment: Optional[XlsxJsonAlignment] = field(default=None)
    border: Optional[XlsxJsonBorder] = field(default=None)
    fill: Optional[XlsxJsonFill] = field(default=None)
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
class XlsxJson:
    worksheet_vec: list[XlsxJsonWorksheet] = field(default_factory=list)
