import json
import re
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Optional

import click
import openpyxl
from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles.colors import Color
from openpyxl.styles.fonts import Font
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.worksheet import Worksheet

from xlsx_json_python.common import compress_primitive_list
from xlsx_json_python.data_model import (
    XlsxJson,
    XlsxJsonAlignment,
    XlsxJsonBorder,
    XlsxJsonCell,
    XlsxJsonColor,
    XlsxJsonFill,
    XlsxJsonFont,
    XlsxJsonMergeCell,
    XlsxJsonSide,
    XlsxJsonWorksheet,
)


def custom_value_list(ctx: click.core.Context, param: click.Option, value: Optional[str]) -> tuple[str]:
    """!
    @brief 独自のチェックを行う関数。値のリスト形式のチェックを行う。
    """
    if value is None:
        return tuple()
    if not re.match(r"!?[^,]+", value):  # a,漢字,!c
        # if not re.match(r'\[\w+(,\w+)*\]', value): # "[a,b,c]"
        # if not re.match(r"^(\w+(\[\d+\])?)(,(\w+(\[\d+\])?))*$", value): # a,b[1],c
        raise click.BadParameter('値は"[value[,...]]"の形式である必要があります。')
    return tuple([v for v in value.split(",")])


def remove_empty_elements(d):
    """recursively remove empty lists, empty dicts, or None elements from a dictionary"""

    def empty(x):
        # return x is None or x == {} or x == [] or x == ""
        return x is None or x == {} or x == []
        # return x is None

    if not isinstance(d, (dict, list)):
        return d
    elif isinstance(d, list):
        return [v for v in (remove_empty_elements(v) for v in d) if not empty(v)]
    else:
        return {k: v for k, v in ((k, remove_empty_elements(v)) for k, v in d.items()) if not empty(v)}


def make_XlsxJsonColor(color: Color) -> Optional[XlsxJsonColor]:
    xjcolor = XlsxJsonColor(type=color.type)
    if color.type == "indexed":
        if color.value in [64, 65]:  # 63まで。64はforeground。65はbackground。
            return None
        xjcolor.value = color.value  # インデックス
    elif color.type == "rgb":
        if color.value == "00000000":
            return None
        xjcolor.rgb = color.value  # rgb
    elif color.type == "theme":
        xjcolor.value = color.value  # テーマ番号
        xjcolor.tint = color.tint
    elif color.type == "auto":
        pass
    else:
        raise NotImplementedError(f"color.type:{color.type}")
    return xjcolor


def make_XlsxJsonFont(font: Font) -> Optional[XlsxJsonFont]:
    xjfont = XlsxJsonFont()
    assert font.name is not None  # Noneもあるらしい。
    xjfont.name = font.name
    xjfont.font_size = font.sz
    #
    xjfont.bold = True if font.bold is True else None
    xjfont.italic = True if font.italic is True else None
    xjfont.strike = True if font.strike is True else None
    xjfont.outline = True if font.outline is True else None
    xjfont.shadow = True if font.shadow is True else None
    xjfont.condense = True if font.condense is True else None
    xjfont.extend = True if font.extend is True else None
    #
    xjfont.underline = font.u
    xjfont.vert_align = font.vertAlign
    xjfont.scheme = font.scheme
    return xjfont


@dataclass
class CellSelectItem:
    alignment: bool = False
    border: bool = False
    fill: bool = False
    font: bool = False
    merge_cell: bool = False
    value: bool = False


def make_XlsxJsonCell(c: Cell, *, csi: Optional[CellSelectItem] = None) -> XlsxJsonCell:
    """!
    @brief openpyxl.cell.cell.Cell オブジェクトから XlsxJsonCell を作成
    """
    xjc = XlsxJsonCell()
    #
    if csi is None or csi.alignment == True:
        if c.alignment is not None:
            xjc.alignment = XlsxJsonAlignment(horizontal=c.alignment.horizontal, vertical=c.alignment.vertical)
    if csi is None or csi.border == True:
        if c.border is not None:
            xjc.border = XlsxJsonBorder()
            if c.border.top is not None:
                xjc.border.top = XlsxJsonSide(style=c.border.top.style)
            if c.border.bottom is not None:
                xjc.border.bottom = XlsxJsonSide(style=c.border.bottom.style)
            if c.border.left is not None:
                xjc.border.left = XlsxJsonSide(style=c.border.left.style)
            if c.border.right is not None:
                xjc.border.right = XlsxJsonSide(style=c.border.right.style)
    if csi is None or csi.fill == True:
        if c.fill is not None:
            if c.fill.patternType is not None:
                xjc.fill = XlsxJsonFill()
                xjc.fill.pattern_type = c.fill.patternType
                if c.fill.bgColor is not None:
                    xjc.fill.bg_color = make_XlsxJsonColor(c.fill.bgColor)
                if c.fill.fgColor is not None:
                    xjc.fill.fg_color = make_XlsxJsonColor(c.fill.fgColor)
    if csi is None or csi.font == True:
        if c.font is not None:
            xjc.font = make_XlsxJsonFont(c.font)
    if csi is None or csi.value == True:
        if c.value is not None:
            xjc.value_type = c.data_type
            if c.data_type == "s":
                xjc.value = c.value
            elif c.data_type == "d":
                xjc.value = str(c.value)  # datetime.datetime(),datetime.time()

    return xjc


def match_worksheet(worksheet_list: list[str], patterns: list[str]) -> list[str]:
    """worksheetオプションによるフィルタリング"""
    if len(patterns) == 0:
        return []
    result: list[str] = []
    for w in worksheet_list:
        for p in patterns:
            if p.startswith("!"):
                if w != p[1:]:
                    result.append(w)
                    break
            else:
                if w == p:
                    result.append(w)
                    break
    return result


@click.command(name="export", help=".xlsx ファイルを.jsonファイルに出力")
@click.option("--xlsx", type=str, required=True, help=".xlsxファイル")
@click.option("--worksheet", type=str, callback=custom_value_list, help="シート名のリスト。省略時は全シート。 Worksheet1,Worksheet2...")
@click.option("--cell-range", type=str, help="範囲。省略時は全範囲 ex)A1:D5")
@click.option("--export-item", type=str, callback=custom_value_list, help="exportする項目リスト。省略時は全項目。alignment,border,fill,font,merge_cell,value,column_width,row_height")
@click.option("--json", "json_path", type=str, help=".jsonファイル")
def cmd_export(xlsx: str, worksheet: tuple[str], cell_range: Optional[str], export_item: tuple[str], json_path: Optional[str]) -> None:
    wb1: Workbook = openpyxl.load_workbook(filename=xlsx)
    # worksheet
    worksheet_list: list[str] = []
    if len(worksheet) == 0:  # 省略時は全worksheetが対象
        for worksheet_name in wb1.sheetnames:
            worksheet_list.append(worksheet_name)
    else:
        worksheet_list = match_worksheet(wb1.sheetnames, worksheet)
    # 範囲
    if cell_range is not None:
        column = cell_range.split(":")
        row_start, col_start = openpyxl.utils.coordinate_to_tuple(column[0])
        row_ended, col_ended = openpyxl.utils.coordinate_to_tuple(column[1])
    else:
        pass
    # --export-item
    csi: Optional[CellSelectItem] = None
    if len(export_item) != 0:
        csi = CellSelectItem()
        for item_name in export_item:
            if item_name == "alignment":
                csi.alignment = True
            elif item_name == "border":
                csi.border = True
            elif item_name == "fill":
                csi.fill = True
            elif item_name == "font":
                csi.font = True
            elif item_name == "merge_cell":
                csi.merge_cell = True
            elif item_name == "value":
                csi.value = True
            # else:
            #    raise click.BadParameter(f"--export-itemに指定できません。{item_name}")
    # data_modelの構築
    xj = XlsxJson()
    for worksheet_name in worksheet_list:
        ws1: Worksheet = wb1[worksheet_name]
        xjws = XlsxJsonWorksheet(sheet_name=worksheet_name)
        # 範囲
        if cell_range is None:
            row_start = 1
            row_ended = ws1.max_row
            col_start = 1
            col_ended = ws1.max_column
        # セル
        cell_map: dict[str, XlsxJsonCell] = {}
        for row_index in range(row_start, row_ended + 1):
            for col_index in range(col_start, col_ended + 1):
                c1 = ws1.cell(row=row_index, column=col_index)
                xjc = make_XlsxJsonCell(c1, csi=csi)
                # k = f'{row_index}:{col_index}'
                col_s = openpyxl.utils.get_column_letter(col_index)
                k = f"{col_s}{row_index}"
                cell_map[k] = xjc
        if len(cell_map) != 0:
            xjws.cell_map = cell_map
        ## カラム幅
        if len(export_item) == 0 or "column_width" in export_item:
            column_width_list: list[float] = []
            for col_index in range(1, ws1.max_column + 1):
                col_s = openpyxl.utils.get_column_letter(col_index)
                width: Optional[float] = ws1.column_dimensions[col_s].width
                if width is None:  # デフォルト値?
                    width = 8.38
                column_width_list.append(width)
            xjws.column_width_list = compress_primitive_list(column_width_list)
        ## 行の高さ
        if len(export_item) == 0 or "row_height" in export_item:
            row_height_list: list[float] = []
            for row_index in range(1, ws1.max_row + 1):
                height: Optional[float] = ws1.row_dimensions[row_index].height
                if height is None:  # デフォルト値?
                    height = 13.5
                row_height_list.append(height)
            xjws.row_height_list = compress_primitive_list(row_height_list)
        ## セル結合
        if len(export_item) == 0 or "merged_cell" in export_item:
            merge_cell_list: list[XlsxJsonMergeCell] = []
            for x in ws1.merged_cells.ranges:
                columns = x.coord.split(":")  # "C2:C3"
                xjmc = XlsxJsonMergeCell(tl_address=columns[0], br_address=columns[1])
                merge_cell_list.append(xjmc)
            if len(merge_cell_list) > 0:
                xjws.merge_cell_list = merge_cell_list
        # data_modelに追加
        xj.worksheet_vec.append(xjws)
    # JSON出力
    json_dict = asdict(xj)
    json_dict = remove_empty_elements(json_dict)
    if json_path is not None:
        json_path = Path(json_path)
        with json_path.open("w", encoding="utf8") as fp:
            json.dump(json_dict, fp, indent=2, ensure_ascii=False)
            fp.write("\n")
    else:
        print(json.dumps(json_dict, indent=2, ensure_ascii=False))
    pass
