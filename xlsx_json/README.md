# xlsx_json

## デバッグ

```shell
cargo run -- --help
# import
cargo run -- import --json tmp/test_data/sample01.json --xlsx tmp/output/sample01.xlsx
cargo run -- import --json tmp/test_data/sample02.json --xlsx tmp/output/sample02.xlsx
# export
cargo run -- export --xlsx tmp/test_data/sample02.xlsx
cargo run -- export --xlsx tmp/test_data/sample02.xlsx --json tmp2/output/sample02.json
cargo run -- export --xlsx tmp/test_data/value1.xlsx
```

all1.json

```shell
cargo run -- import --json tmp/test_data/all1.json --xlsx tmp/output/output_all1.xlsx
#
cp ../xlsx_json_python/tmp/output/all1.json tmp/test_data
cp tmp/output/output_all1.xlsx /mnt/d/tmp3
```

## CONTRIBUTE

```shell
mkdir -p tmp/{test_data,output}
```
