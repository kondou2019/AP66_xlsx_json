use std::io::Write;
use std::collections::HashMap;
use xlsx_json::*; // テスト対象の参照

#[test]
fn test_0000_n0101() {
    let mut c = XlsxJsonCell::new();
    c.value = Some("v1".to_string());
    let mut xjws = XlsxJsonWorksheet::new("sheet1".to_string());
    let mut cell_map:HashMap<String, XlsxJsonCell> = HashMap::new();
    cell_map.insert("1:1".to_string(), c);
    xjws.cell_map = Some(cell_map);
    //
    let mut xj = XlsxJson{workbook: None, worksheet_vec: Vec::new()};
    xj.worksheet_vec.push(xjws);
    //
    let content = serde_json::to_string_pretty(&xj).unwrap();
    //println!("{}", &content);
    // テキスト出力
    let mut file = std::io::BufWriter::new(std::fs::OpenOptions::new().write(true).create(true).truncate(true).open("file.json").unwrap());
    write!(file, "{}", &content).unwrap();
    return;
}

#[test]
fn test_compress_primitive_list_get_value_n0101() {
    // 初期化
    let overrides:HashMap<String, f32> = HashMap::from([
        ("0".to_string(), 1.0),
        ("1".to_string(), 1.1),
    ]);
    let cpl = CompressPrimitiveList{max_count:4, default: Some(1.9), overrides:Some(overrides)};
    // テスト
    let result = cpl.get_value(0).unwrap();
    assert_eq!(result, 1.0);
    let result = cpl.get_value(1).unwrap();
    assert_eq!(result, 1.1);
    let result = cpl.get_value(3).unwrap();
    assert_eq!(result, 1.9);
}