use std::path::{Path, PathBuf};
use std::io::Write;

use xlsx_json::*; 

#[derive(clap::Parser)]
#[clap(author, version, about="fs json", long_about=None)]
struct AppArg {
    #[clap(subcommand)]
    action: Action,
}

#[derive(clap::Subcommand)]
enum Action {
    #[command(about = ".xlsxから.json出力")]
    Export(ExportAction),
    #[command(about = ".jsonを.xlsxに出力")]
    Import(ImportAction),
    #[command(about = "デバッグ")]
    Debug(DebugAction),
}

#[derive(Debug, clap::Args)]
struct DebugAction {
}

#[derive(Debug, clap::Args)]
struct ExportAction {
    #[clap(long, help = ".jsonファイル 省略時は標準出力")]
    json: Option<PathBuf>,

    #[clap(long, help = ".xlsxファイル")]
    xlsx: PathBuf,
}

#[derive(Debug, clap::Args)]
struct ImportAction {
    #[clap(long, help = "JSONファイル 省略時は標準入力")]
    json: Option<PathBuf>,

    #[clap(long, help = ".xlsxファイル")]
    xlsx: PathBuf,
}

fn command_debug() -> anyhow::Result<()> {
    Ok(())
}
fn command_export(json_path: Option<&Path>, xlsx_path: &Path) -> anyhow::Result<()> {
    // .xlsx読み込み
    let xj = xlsx_read(xlsx_path)?;
    // .json出力
    let writer: Box<dyn Write> = match json_path {
        Some(path) => Box::new(std::fs::File::create(path)?),
        None => Box::new(std::io::stdout().lock()),
    };
    serde_json::to_writer_pretty(writer, &xj)?;
    Ok(())
}

fn command_import(json_path: Option<&Path>, xlsx_path: &Path) -> anyhow::Result<()> {
    let xj = if let Some(x) = json_path {
        json_read_path(x)?
    } else {
        let mut stdin = std::io::stdin().lock();
        json_read(&mut stdin)?
    };
    xlsx_write(xlsx_path, &xj)?;
    Ok(())
}

fn main() -> std::process::ExitCode {
    let cli: AppArg = clap::Parser::parse();
    /***
     * サブコマンド別処理
     */
    let result = match cli.action {
        Action::Debug(_x) => command_debug(),
        Action::Export(x) => command_export(x.json.as_deref(), &x.xlsx),
        Action::Import(x) => command_import(x.json.as_deref(), &x.xlsx),
    };
    if result.is_err() {
        eprintln!("{:?}", result);
        return std::process::ExitCode::FAILURE;
    }
    std::process::ExitCode::SUCCESS
}
