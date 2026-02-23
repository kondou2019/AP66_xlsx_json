import pytest

from xlsx_json_python.cmd_export import match_worksheet


@pytest.mark.parametrize(
    "_test_id, worksheet_list, patterns, expected",
    [
        ("n0101", ["w01", "w02"], ["w01"], ["w01"]),
        ("n0102", ["w01", "w02"], ["!w01"], ["w02"]),
        ("n0103", ["w01", "w02", "w03"], ["w01", "!w02"], ["w01", "w03"]),
    ],
)
def test_match_worksheet_x0100(_test_id: str, worksheet_list: list[str], patterns: list[str], expected: list[str]):
    result = match_worksheet(worksheet_list, patterns)
    assert result == expected
    pass
