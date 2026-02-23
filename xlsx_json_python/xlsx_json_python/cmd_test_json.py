import io
import json
import sys
from typing import Optional

import click
from dacite import from_dict

from xlsx_json_python.data_model import XlsxJson


@click.command(name="test-json", help=".json ファイルのテスト data_modelに展開可能か確認する")
@click.option("--json", "json_path", type=str, help=".jsonファイル")
def cmd_test_json(json_path: Optional[str]) -> None:
    # 辞書データの作成
    if json_path is None:
        stdin = io.TextIOWrapper(sys.stdin.buffer, encoding="utf-8")
        json_dic = json.load(stdin)
    else:
        with open(json_path, mode="r", encoding="utf-8") as f:
            json_dic = json.load(f)
    # 辞書をdataclassに変換
    _xj = from_dict(data_class=XlsxJson, data=json_dic)
    pass
