import click


@click.command(name="import", help=".xlsx ファイルに.jsonファイルを入力")
def cmd_import() -> None:
    raise NotImplementedError("importサブコマンドは実装していません")
