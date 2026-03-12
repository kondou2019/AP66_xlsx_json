import json
from dataclasses import asdict
from pathlib import Path

import pytest

from xlsx_json_python.data_model import XlsxJson, XlsxJsonCell, XlsxJsonWorksheet


@pytest.mark.skip
def test_data_model_n0000():
    xj = XlsxJson()
    xjws = XlsxJsonWorksheet(sheet_name="sheet1")
    xj.worksheet_vec.append(xjws)
    xjc = XlsxJsonCell()
    xjc.value = "a"
    xjws.cell_map["0:0"] = xjc
    #
    # s = json.dumps(xj, indent=4, sort_keys=True, ensure_ascii=False)
    # s = json.dumps(xjc)
    # json_str = xj.to_json(indent=4)
    #
    json_path = Path("sample.json")
    with json_path.open("w", encoding="utf8") as fp:
        json_dict = asdict(xj)
        json.dump(json_dict, fp, indent=4, ensure_ascii=False)
        fp.write("\n")
    pass
