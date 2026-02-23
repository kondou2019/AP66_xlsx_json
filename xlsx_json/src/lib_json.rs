use std::path::Path;
use anyhow::Context;


pub use crate::{
    XlsxJson,
};

/***
 * @brief jsonの読み込み(Read)
 * @param[in] reader JSON文字列のreader
 * @retval Fs2jFileSystem
 */
pub fn json_read(reader: &mut dyn std::io::Read) -> anyhow::Result<XlsxJson> {
    // JSON文字列を構造体にデシリアライズ
    let parsed_data: XlsxJson = serde_json::from_reader(reader)?;
    Ok(parsed_data)
}

/***
 * @brief jsonの読み込み(Path)
 * @param[in] json_path JSONファイル
 * @retval Fs2jFileSystem
 */
pub fn json_read_path(json_path: &Path) -> anyhow::Result<XlsxJson> {
    let mut file = std::fs::File::open(Path::new(json_path)).with_context(|| format!("std::fs::File::open(). path={}", json_path.to_str().unwrap()))?;
    let fs = json_read(&mut file)?;
    Ok(fs)
}
