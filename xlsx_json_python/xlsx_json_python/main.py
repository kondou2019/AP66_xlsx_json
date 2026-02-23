#!/usr/bin/env python3

import sys

import click

from xlsx_json_python.cmd_export import cmd_export
from xlsx_json_python.cmd_import import cmd_import
from xlsx_json_python.cmd_test_json import cmd_test_json

__VERSION__ = "0.1.255"


@click.group(help=".xlxsファイルと.jsonファイルの相互変換ツール")
@click.version_option(version=__VERSION__)
def cli() -> None:
    pass


cli.add_command(cmd_export)
cli.add_command(cmd_import)
cli.add_command(cmd_test_json)


def main(_argv: list[str]) -> None:
    """!
    @brief 主入口点
    @param _argv コマンドラインオプション
    @retval 0 成功
    @retval 1 失敗
    """
    cli(standalone_mode=False)
    # cli()
    pass


if __name__ == "__main__":
    sys.exit(main(sys.argv))
