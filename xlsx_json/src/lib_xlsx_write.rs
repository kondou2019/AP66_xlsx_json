use std::path::Path;
use rust_xlsxwriter::{
    Workbook,
    RowNum,
    ColNum,
    Color,
    Format,
    FontScheme,
    FormatAlign,
    FormatBorder,
    FormatPattern,
    FormatScript,
    FormatUnderline,
};
use anyhow::{Result, bail};

pub use crate::{
    XlsxJson,
    XlsxJsonAlignment,
    XlsxJsonBorder,
    XlsxJsonCell,
    XlsxJsonFill,
    XlsxJsonFont,
    XlsxJsonWorksheet,
};

/***
 * @brief ExcelのA1形式の文字列から、インデックスに変換する
 * @param[in] reader JSON文字列のreader
 * @retval Fs2jFileSystem
 */
pub fn excel_a1_to_r1c1(cell_address: &str) -> Result<(usize, usize)> {
    let mut col_part = String::new();
    let mut row_part = String::new();

    for c in cell_address.chars() {
        if c.is_ascii_alphabetic() {
            col_part.push(c.to_ascii_uppercase());
        } else if c.is_ascii_digit() {
            row_part.push(c);
        } else {
            bail!("Invalid character '{}' in cell reference: {}", c, cell_address);
        }
    }

    if col_part.is_empty() {
        bail!("Missing column part in cell reference: {}", cell_address);
    }

    if row_part.is_empty() {
        bail!("Missing row part in cell reference: {}", cell_address);
    }

    // --- カラム変換 ("A"->1, "B"->2, ..., "AA"->27)
    let mut col_index = 0usize;
    for ch in col_part.chars() {
        col_index = col_index * 26 + (ch as usize - 'A' as usize + 1);
    }

    // --- 行変換 ("1"->1, "2"->2, ...)
    let row_index: usize = row_part
        .parse()
        .map_err(|_| anyhow::anyhow!("Invalid row number in cell reference: {}", cell_address))?;

    Ok((row_index, col_index))
}

pub fn set_xj_alignment(fmt:Format, xja:&XlsxJsonAlignment) -> Format {
    let mut fmt = fmt;
    if let Some(x) = &xja.horizontal { // XlsxJsonAlignment
        match x.as_str() {
        "center" => {
            fmt = fmt.set_align(FormatAlign::Center);
        },
        "right" => {
            fmt = fmt.set_align(FormatAlign::Right);
        },
        "centerContinuous" => { // 
            fmt = fmt.set_align(FormatAlign::CenterAcross);
        },
        _ => {},
        };
    }
    if let Some(x) = &xja.vertical { // XlsxJsonAlignment
        match x.as_str() {
        "center" => {
            fmt = fmt.set_align(FormatAlign::VerticalCenter);
        }
        "top" => {
            fmt = fmt.set_align(FormatAlign::Top);
        }
        _ => {},
        };
    }
    fmt
}

pub fn set_xj_border(fmt:Format, xjb:&XlsxJsonBorder) -> Format {
    let mut fmt = fmt;
    if let Some(xjs) = &xjb.top { // XlsxJsonSide
        if let Some(style) = &xjs.style { // XlsxJsonSide
            match style.as_str() {
            "thin" => {
                fmt = fmt.set_border_top(FormatBorder::Thin);
            }
            "medium" => {
                fmt = fmt.set_border_top(FormatBorder::Medium);
            },
            "double" => {
                fmt = fmt.set_border_top(FormatBorder::Double);
            },
            _ => {},
            };
        }
    }
    if let Some(xjs) = &xjb.bottom { // XlsxJsonSide
        if let Some(style) = &xjs.style { // XlsxJsonSide
            match style.as_str() {
            "thin" => {
                fmt = fmt.set_border_bottom(FormatBorder::Thin);
            }
            "medium" => {
                fmt = fmt.set_border_bottom(FormatBorder::Medium);
            },
            "double" => {
                fmt = fmt.set_border_bottom(FormatBorder::Double);
            },
            _ => {},
            };
        }
    }
    if let Some(xjs) = &xjb.left { // XlsxJsonSide
        if let Some(style) = &xjs.style { // XlsxJsonSide
            match style.as_str() {
            "thin" => {
                fmt = fmt.set_border_left(FormatBorder::Thin);
            }
            "medium" => {
                fmt = fmt.set_border_left(FormatBorder::Medium);
            },
            "double" => {
                fmt = fmt.set_border_left(FormatBorder::Double);
            },
            _ => {},
            };
        }
    }
    if let Some(xjs) = &xjb.right { // XlsxJsonSide
        if let Some(style) = &xjs.style { // XlsxJsonSide
            match style.as_str() {
            "thin" => {
                fmt = fmt.set_border_right(FormatBorder::Thin);
            }
            "medium" => {
                fmt = fmt.set_border_right(FormatBorder::Medium);
            },
            "double" => {
                fmt = fmt.set_border_right(FormatBorder::Double);
            },
            _ => {},
            };
        }
    }
    fmt
}

pub fn get_rgb(rgb:&str) -> Color {
    let rgb_u32 = u32::from_str_radix(&rgb[2..8], 16).unwrap();
    Color::RGB(rgb_u32)
}


pub fn set_xj_fill(fmt:Format, xjf:&XlsxJsonFill) -> Format {
    let mut fmt = fmt;
    if let Some(x) = &xjf.bg_color { // XlsxJsonFill
        match x.type0.as_str() {
        "rgb" => {
            if let Some(rgb) = &x.rgb { // XlsxJsonColor
                let rgb = get_rgb(&rgb);
                fmt = fmt.set_background_color(rgb);
            }
        }
        "theme" => {
            if let Some(_v) = &x.value { // XlsxJsonColor
            }
        }
        _ => {},
        };
    }
    if let Some(x) = &xjf.fg_color { // XlsxJsonFill
        match x.type0.as_str() {
        "rgb" => {
            if let Some(rgb) = &x.rgb { // XlsxJsonColor
                let rgb = get_rgb(&rgb);
                fmt = fmt.set_foreground_color(rgb);
            }
        }
        "theme" => {
            if let Some(v) = &x.value { // XlsxJsonColor
                let color:u8 = *v as u8; // 0-9
                let shade:u8 = if let Some(tint) = &x.tint {
                    match (color, tint) {
                    (0, 0.0) => 0,
                    (1, 0.0) => 0,
                    (2, 0.0) => 0,
                    (3, 0.0) => 0,
                    (4, 0.0) => 0,
                    (5, 0.0) => 0,
                    (6, 0.0) => 0,
                    (7, 0.0) => 0,
                    (8, 0.0) => 0,
                    (9, 0.0) => 0,

                    (0,-0.0499893185216834) => 1,
                    (1, 0.499984740745262) => 1,
                    (2, -0.0999786370433668) => 1,
                    (3, 0.7999816888943144) => 1,
                    (4, 0.7999816888943144) => 1,
                    (5, 0.7999816888943144) => 1,
                    (6, 0.7999816888943144) => 1,
                    (7, 0.7999816888943144) => 1,
                    (8, 0.7999816888943144) => 1,
                    (9, 0.7999816888943144) => 1,

                    (0, -0.1499984740745262) => 2,
                    (1, 0.3499862666707358) => 2,
                    (2, -0.249977111117893) => 2,
                    (3, 0.5999938962981048) => 2,
                    (4, 0.5999938962981048) => 2,
                    (5, 0.5999938962981048) => 2,
                    (6, 0.5999938962981048) => 2,
                    (7, 0.5999938962981048) => 2,
                    (8, 0.5999938962981048) => 2,
                    (9, 0.5999938962981048) => 2,

                    (0, -0.249977111117893) => 3,
                    (1, 0.249977111117893) => 3,
                    (2, -0.499984740745262) => 3,
                    (3, 0.3999755851924192) => 3,
                    (4, 0.3999755851924192) => 3,
                    (5, 0.3999755851924192) => 3,
                    (6, 0.3999755851924192) => 3,
                    (7, 0.3999755851924192) => 3,
                    (8, 0.3999755851924192) => 3,
                    (9, 0.3999755851924192) => 3,

                    (0, -0.3499862666707358) => 4,
                    (1, 0.1499984740745262) => 4,
                    (2, -0.749992370372631) => 4,
                    (3, -0.249977111117893) => 4,
                    (4, -0.249977111117893) => 4,
                    (5, -0.249977111117893) => 4,
                    (6, -0.249977111117893) => 4,
                    (7, -0.249977111117893) => 4,
                    (8, -0.249977111117893) => 4,
                    (9, -0.249977111117893) => 4,

                    (0, -0.499984740745262) => 5,
                    (1, 0.0499893185216834) => 5,
                    (2, -0.8999908444471572) => 5,
                    (3, -0.499984740745262) => 5,
                    (4, -0.499984740745262) => 5,
                    (5, -0.499984740745262) => 5,
                    (6, -0.499984740745262) => 5,
                    (7, -0.499984740745262) => 5,
                    (8, -0.499984740745262) => 5,
                    (9, -0.499984740745262) => 5,
                    _ => 0,
                    }
                } else {
                    0
                };
                 // 0-5
                fmt = fmt.set_foreground_color(Color::Theme(color, shade));
            }
        }
        _ => {},
        };
    }
    if let Some(x) = &xjf.pattern_type { // XlsxJsonFill
        match x.as_str() {
        "solid" => {
            fmt = fmt.set_pattern(FormatPattern::Solid);
        },
        "darkGray" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::DarkGray);
        },
        "mediumGray" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::MediumGray);
        },
        "lightGray" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::LightGray);
        },
        "gray125" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::Gray125);
        },
        "gray0625" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::Gray0625);
        },
        "darkHorizontal" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::DarkHorizontal);
        },
        "darkVertical" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::DarkVertical);
        },
        "darkDown" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::DarkDown);
        },
        "darkUp" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::DarkUp);
        },
        "darkGrid" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::DarkGrid);
        },
        "darkTrellis" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::DarkTrellis);
        },
        "lightHorizontal" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::LightHorizontal);
        },
        "lightVertical" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::LightVertical);
        },
        "lightDown" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::LightDown);
        },
        "lightUp" => {
            //fmt = fmt.set_background_color(Color::Default);
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::LightUp);
        },
        "lightGrid" => {
            //fmt = fmt.set_background_color(Color::Automatic);
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::LightGrid);
        },
        "lightTrellis" => {
            fmt = fmt.set_background_color(Color::White);
            fmt = fmt.set_pattern(FormatPattern::LightTrellis);
        }, 
        _ => {},
        }
    }
    fmt
}

pub fn set_xj_font(fmt:Format, xjf:&XlsxJsonFont) -> Format {
    let mut fmt = fmt;
    fmt = fmt.set_font_name(&xjf.name);
    if let Some(x) = &xjf.font_size {
        fmt = fmt.set_font_size(*x);
    }
    if let Some(_x) = &xjf.bold {
        fmt = fmt.set_bold();
    }
    if let Some(_x) = &xjf.italic {
        fmt = fmt.set_italic();
    }
    if let Some(_x) = &xjf.strike {
        fmt = fmt.set_font_strikethrough();
    }
    if let Some(_x) = &xjf.outline {
        // 未サポート
    }
    if let Some(_x) = &xjf.shadow {
        // 未サポート
    }
    if let Some(_x) = &xjf.condense {
        // 未サポート
    }
    if let Some(_x) = &xjf.extend {
        // 未サポート
    }
    if let Some(x) = &xjf.underline {
        match x.as_str() {
        "single" => {
            fmt = fmt.set_underline(FormatUnderline::Single);
        },
        "singleAccounting" => {
            fmt = fmt.set_underline(FormatUnderline::SingleAccounting);
        },
        "double" => {
            fmt = fmt.set_underline(FormatUnderline::Double);
        },
        "doubleAccounting" => {
            fmt = fmt.set_underline(FormatUnderline::DoubleAccounting);
        },
        _ => {},
        }
    }
    if let Some(x) = &xjf.vert_align {
        match x.as_str() {
        "baseline" => {
        },
        "superscript" => {
            fmt = fmt.set_font_script(FormatScript::Superscript);
        },
        "subscript" => {
            fmt = fmt.set_font_script(FormatScript::Subscript);
        },
        _ => {},
        }
    }
    if let Some(x) = &xjf.scheme {
        match x.as_str() {
        "major" => {
            fmt = fmt.set_font_scheme(FontScheme::Headings);
        },
        "minor" => {
            fmt = fmt.set_font_scheme(FontScheme::Body);
        },
        _ => {},
        }
    }
    fmt
}

/***
 * @brief XlsxJsonCellからFormatを作成する
 */
pub fn make_format(xjc: &XlsxJsonCell) -> (Option<String>, Format) {
    let mut fmt = Format::new();
    // alignment
    if let Some(xja) = &xjc.alignment { // XlsxJsonAlignment
        fmt = set_xj_alignment(fmt, xja);
    }
    // border
    if let Some(xjb) = &xjc.border { // XlsxJsonBorder
        fmt = set_xj_border(fmt, xjb);
    }
    // fill
    if let Some(xjf) = &xjc.fill { // XlsxJsonFill
        fmt = set_xj_fill(fmt, xjf);
    }
    // font
    if let Some(xjf) = &xjc.font { // XlsxJsonFont
        fmt = set_xj_font(fmt, xjf);
    }
    // value
    if let Some(x) = &xjc.value {
        return (Some(x.clone()), fmt);
    }
    (None, fmt)
}

/***
 * @brief .xlsx出力
 * @param[in] xlsx_path .xlsxファイル
 * @param[in] xj XlsxJson
 */
pub fn xlsx_write(xlsx_path: &Path, xj: &XlsxJson) -> anyhow::Result<()> {
    let mut wb = Workbook::new();
    // "work_book"
    if let Some(xjb) = &xj.workbook { // XlsxJsonWorkbook
        let mut fmt = Format::new();
        if let Some(x) = &xjb.default_font {
            fmt = fmt.set_font_name(x);
        }
        if let Some(x) = &xjb.default_font_size {
            fmt = fmt.set_font_size(*x);
        }
        let row_height:f32 = if let Some(x) = &xjb.default_row_height {
            *x
        } else {
            18.75
        };
        let col_width:f32 = if let Some(x) = &xjb.default_col_width {
            *x
        } else {
            8.38
        };
        wb.set_default_format(&fmt, row_height as u32, col_width as u32)?; // 18.75,8.38;
    }
    //
    for xjws in xj.worksheet_vec.iter() {
        let ws = wb.add_worksheet().set_name(&xjws.sheet_name)?;
        if let Some(cell_map) = &xjws.cell_map {
            for (cell_index, xjc) in cell_map.iter() {
                let (row, col) = excel_a1_to_r1c1(&cell_index)?;
                let rn:RowNum = (row as RowNum) - 1;
                let cn:ColNum = (col as ColNum) - 1;
                //let columns:Vec<&str> = cell_index.split(':').collect(); 
                //let row: RowNum = columns[0].parse()?;
                //let col: ColNum = columns[1].parse()?;
                // 書式作成
                let (value, fmt) = make_format(xjc);
                // worksheet更新
                if let Some(x) = &value {
                    ws.write_string_with_format(rn , cn, x, &fmt)?;
                } else {
                    ws.write_blank(rn , cn, &fmt)?;
                }
            }
        }
        // column_width_list
        if let Some(cpl) = &xjws.column_width_list {
            for cell_index in 0..cpl.max_count {
                let width = cpl.get_value(cell_index)?;
                ws.set_column_width(cell_index as ColNum, width)?;
            }
        }
        // row_height_list
        if let Some(cpl) = &xjws.row_height_list {
            for row_index in 0..cpl.max_count {
                let height = cpl.get_value(row_index)?;
                ws.set_row_height(row_index as RowNum, height)?;
            }
        }
        // merge_cell_list
        if let Some(mcl) = &xjws.merge_cell_list {
            for mc in mcl {
                let (row, col) = excel_a1_to_r1c1(&mc.tl_address)?;
                let first_rn:RowNum = (row as RowNum) - 1;
                let first_cn:ColNum = (col as ColNum) - 1;
                // 先頭のセルの内容
                //let mut value = String::from("");
                //let mut merge_format = Format::new();
                //if let Some(xjc) = xjws.cell_map.get(&mc.tl_address) {
                //    let (value0, merge_format) = make_format(xjc);
                //    //if let Some(x) = &xjc.value {
                //    //    value = x.clone();
                //    //}
                //}
                //let (value: String, merge_format: Format) = if let Some(xjc) = xjws.cell_map.get(&mc.tl_address) {
                if let Some(cell_map) = &xjws.cell_map {
                    let (value, merge_format): (String, Format) = if let Some(xjc) = cell_map.get(&mc.tl_address) {
                        let (value0, fmt) = make_format(xjc);
                        if let Some(x) = &value0 {
                            (x.clone(), fmt)
                        } else {
                            ("".to_string(), fmt)
                        }
                    } else {
                        ("".to_string(), Format::new())
                    };
                    // セル結合
                    let (row, col) = excel_a1_to_r1c1(&mc.br_address)?;
                    let last_rn:RowNum = (row as RowNum) - 1;
                    let last_cn:ColNum = (col as ColNum) - 1;
                    ws.merge_range(first_rn, first_cn, last_rn, last_cn, &value, &merge_format)?;
                } else {
                    // セル結合
                    let (row, col) = excel_a1_to_r1c1(&mc.br_address)?;
                    let last_rn:RowNum = (row as RowNum) - 1;
                    let last_cn:ColNum = (col as ColNum) - 1;
                    let fmt = Format::new();
                    ws.merge_range(first_rn, first_cn, last_rn, last_cn, "", &fmt)?;
                }
            }
        }
    }
    //
    wb.save(xlsx_path)?;

    Ok(())
}
