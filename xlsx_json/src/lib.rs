use std::collections::HashMap;
use anyhow::{Result, bail};

// 再公開
pub mod lib_json;
pub use crate::lib_json::{
    json_read,
    json_read_path,
};
pub mod lib_xlsx_read;
pub use crate::lib_xlsx_read::xlsx_read;
pub mod lib_xlsx_write;
pub use crate::lib_xlsx_write::xlsx_write;

#[derive(serde::Serialize, serde::Deserialize)]
pub struct CompressPrimitiveList {
    pub max_count: u32,
    pub default:Option<f32>,
    pub overrides: Option<HashMap<String, f32>>,
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonAlignment {
    pub horizontal: Option<String>, // "center", "right", "centerContinuous"("選択範囲内で中央")
    pub vertical: Option<String>, // "top", "center"
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonSide {
    pub style: Option<String>, // "thin","medium","double"
    pub color: Option<String>,
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonBorder {
    pub top: Option<XlsxJsonSide>,
    pub bottom: Option<XlsxJsonSide>,
    pub left: Option<XlsxJsonSide>,
    pub right: Option<XlsxJsonSide>,
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonColor {
    #[serde(rename = "type")]
    pub type0: String, // "rgb", "theme"
    pub rgb: Option<String>, // type0 == "rgb";"FFFFFF00", "FF8F397D"
    pub value: Option<u32>, // type0 == "theme"
    pub tint: Option<f32>, // type0 == "theme";明暗補正。
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonFill {
    pub bg_color: Option<XlsxJsonColor>,
    pub fg_color: Option<XlsxJsonColor>,
    pub pattern_type: Option<String>, // "solid", "darkGray", "mediumGray", "lightGray", "gray125", "gray0625", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", 
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonFont {
    pub name: String,
    pub font_size: Option<f32>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub strike: Option<bool>, // 取り消し線
    pub outline: Option<bool>, // 輪郭のみ表示
    pub shadow: Option<bool>, // 影付き文字
    pub condense: Option<bool>, // 文字間を狭める
    pub extend: Option<bool>, // 文字間を広げる
    pub underline: Option<String>, // "doubleAccounting", "double", "single", "singleAccounting"
    pub vert_align: Option<String>, // 縦位置：上付き・下付き。"baseline", "superscript"(上付き), "subscript"(下付き)
    pub scheme: Option<String>, // フォントスキーム。 "major"(見出し用フォント),"minor"(本文用フォント)
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonCell {
    pub alignment: Option<XlsxJsonAlignment>,
    pub border: Option<XlsxJsonBorder>,
    pub fill: Option<XlsxJsonFill>,
    pub font: Option<XlsxJsonFont>,
    pub value: Option<String>,
    pub value_type: Option<String>,
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonMergeCell {
    pub tl_address: String, // top-left,"A1"
    pub br_address: String, // bottom-right, "B2"
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonWorksheet {
    pub sheet_name: String,
    pub cell_map: Option<HashMap<String, XlsxJsonCell>>,
    pub column_width_list: Option<CompressPrimitiveList>,
    pub row_height_list: Option<CompressPrimitiveList>,
    pub merge_cell_list: Option<Vec<XlsxJsonMergeCell>>,
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJsonWorkbook {
    pub default_font: Option<String>, // "Yu Gothic"
    pub default_font_size:Option<f32>, // 11.0
    pub default_row_height: Option<f32>,
    pub default_col_width: Option<f32>,
}

#[derive(serde::Serialize, serde::Deserialize)]
pub struct XlsxJson {
    pub workbook: Option<XlsxJsonWorkbook>,
    pub worksheet_vec: Vec<XlsxJsonWorksheet>,
}

impl XlsxJsonCell {
    pub fn new() -> Self {
        XlsxJsonCell{alignment: None, border:None, fill: None, font: None, value: None, value_type: None}
    } 
}

impl XlsxJsonWorksheet {
    pub fn new(sheet_name: String) -> Self {
        XlsxJsonWorksheet{sheet_name: sheet_name, cell_map: None, column_width_list: None, row_height_list: None, merge_cell_list: None}
    } 
}

impl CompressPrimitiveList {
    pub fn get_value(&self, index:u32) -> Result<f32> {
        if index > self.max_count {
            bail!("インデックスの範囲を超えています. index={}, max_count={}", index, self.max_count);
        }
        //
        if let Some(x) = &self.overrides {
            let k = index.to_string();
            let v = x.get(&k);
            if v != None {
                return Ok(*v.unwrap());
            } else {
                if let Some(x) = self.default {
                    return Ok(x);
                }
                bail!("値がありません。overridesあり。defaultなし。");
            }
        } else {
            if let Some(x) = self.default {
                return Ok(x);
            }
            bail!("値がありません。overridesなし。defaultなし。");
        }
    }
}
