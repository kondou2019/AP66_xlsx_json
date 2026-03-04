# xlsx_json_python

## 開発環境

### 環境構築

```shell
poetry install
npm install --save-dev markdownlint-cli2
```

### pre-commit

```shell
bash pre-commit.sh
```

## テスト

### export

```shell
poetry run xlsx_json_python export --help
poetry run xlsx_json_python export --xlsx tmp/test_data/value1.xlsx --worksheet Sheet1 --cell-range A1:B2 --export-item value --json sample.json
# all1.xlsx
poetry run xlsx_json_python export --xlsx tmp/test_data/all1.xlsx
poetry run xlsx_json_python export --xlsx tmp/test_data/all1.xlsx --json tmp/output/all1.json
poetry run xlsx_json_python export --xlsx tmp/test_data/all1.xlsx --worksheet Sheet1 --cell-range A1:G5 --export-item value
poetry run xlsx_json_python export --xlsx tmp/test_data/all1.xlsx --worksheet color --cell-range A1:K12 --export-item value
cp /mnt/d/tmp3/test_data/all1.xlsx tmp/test_data
## --worksheet
poetry run xlsx_json_python export --xlsx tmp/test_data/all1.xlsx --worksheet '!Sheet1' --cell-range A1:A1 --export-item value
```

### test-json

```shell
poetry run xlsx_json_python test-json --json tmp/sample.json
# 標準入力から.jsonデータを入力
cat tmp2/sample.json | poetry run xlsx_json_python test-json
```