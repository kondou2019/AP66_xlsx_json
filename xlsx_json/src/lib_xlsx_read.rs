use std::path::Path;
use std::collections::HashMap;
use anyhow::Context;
use calamine::Reader;
use calamine::Data;

pub use crate::{
    XlsxJson,
    XlsxJsonWorksheet,
    XlsxJsonCell,
};

/***
 * @brief .xlsx入力
 * @param[in] xlsx_path .xlsxファイル
 * @param[in] xj XlsxJson
 */
pub fn xlsx_read(xlsx_path: &Path) -> anyhow::Result<XlsxJson> {
    let mut wb: calamine::Xlsx<_> = calamine::open_workbook(xlsx_path).with_context(|| format!("calamine::open_workbook(). path={}", xlsx_path.to_str().unwrap()))?;

    let mut xj = XlsxJson{workbook: None, worksheet_vec: Vec::new()};
    for sheet_name in wb.sheet_names() {
        let mut xjws = XlsxJsonWorksheet::new(sheet_name.to_string());
        if let Ok(range) = wb.worksheet_range(&sheet_name) {
            // for row in range.rows() {
            let mut cell_map:HashMap<String, XlsxJsonCell> = HashMap::new();
            for cell in range.cells() {
                let row = cell.0;
                let col = cell.1;
                let data_type = cell.2;
                // value
                match data_type {
                    Data::Int(n) => println!("{} という整数値セルです", n),
                    Data::Float(f) => println!("{} という浮動小数点数セルです", f),
                    Data::String(s) => {
                        let mut xjc = XlsxJsonCell::new();
                        xjc.value = Some(s.to_string());
                        cell_map.insert(format!("{}:{}", row, col).to_string(), xjc);
                        //println!("{} という文字列セルです", s)
                    },
                    Data::Bool(b) => println!("{} という真偽値セルです", b),
                    Data::DateTime(d) => println!("{} という日時セルです", d),
                    Data::DateTimeIso(d) => println!("{} という日時セルです", d),
                    Data::DurationIso(d) => println!("{} という日時セルです", d),
                    Data::Error(e) => println!("ERROR: {}", e),
                    Data::Empty => println!("空っぽのセルです"),
                }
            }
            xjws.cell_map = Some(cell_map);
        }
        //
        xj.worksheet_vec.push(xjws);
    }
    Ok(xj)
}

