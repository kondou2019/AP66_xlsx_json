import pytest

from xlsx_json_python.common import CompressPrimitiveList, compress_primitive_list


def test_data_model_n0000():
    values: list[float] = [1.0, 1.0, 2.0]
    result = compress_primitive_list(values)
    assert result == CompressPrimitiveList(max_count=3, default=1.0, overrides={2: 2.0})
    pass
