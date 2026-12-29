# xlharvest

複数の Excel ファイルから指定したセルの値を抽出し、1 ファイル 1 レコードの CSV または JSON（list of objects）にまとめるコマンドラインツールです。抽出するセルと出力のフィールド名は YAML の設定ファイルで指定します。

- 対象は `.xlsx` / `.xlsm`（旧形式の `.xls` とパスワード付きファイルは対象外）
- 数式セルは Excel が保存した計算結果を読みます。Excel で保存されていないファイル（スクリプトなどで作ったもの）で計算結果がない数式セルを読むと、空欄にせずその項目をエラーにします

## インストール

Python 3.10 以上が必要です。

```sh
pipx install git+https://github.com/unaguna/xlharvest
# または
pip install git+https://github.com/unaguna/xlharvest
```

## 使い方

```sh
xlharvest -c form.yaml -o answers.csv collected/*.xlsx
xlharvest -c form.yaml -o answers.json collected/
xlharvest -c form.yaml --check collected/      # 出力せず、記入漏れなどの検証だけ

# 記入漏れのあるファイルも一覧に残し、エラーの一覧を別の CSV に書き出す
xlharvest -c form.yaml -o answers.csv --on-error keep --error-report errors.csv collected/
```

オプション、エラーのあるファイルの扱い、終了コードは[コマンドの使い方](docs/cli.md)を見てください。

設定ファイルには、どのセルをどのフィールドとして読むかを書きます。

```yaml
version: 1
sheet: 回答用紙
fields:
  - name: name
    cell: C3
    required: true
  - name: department
    cell:
      find: {match: "^所属"}   # 「所属」で始まるセルの
      offset: {col: 2}         # 2 つ右
```

[examples/form.yaml](examples/form.yaml) が、[examples/collected/](examples/collected/) のサンプル回答用紙に対応した例です。

```sh
xlharvest -c examples/form.yaml -f json examples/collected
```

## ドキュメント

[公開サイト](https://unaguna.github.io/xlharvest/)では、検索とバージョンの切り替えができます。このリポジトリの中でも読めます。

- [インストール](docs/install.md)
- [チュートリアル](docs/tutorial.md)
- [やりたいこと別の設定例](docs/recipes.md)
- [設定ファイル](docs/config.md)
- [コマンドの使い方](docs/cli.md)
- [出力の形式](docs/output.md)
- [変更履歴](docs/changelog.md)

## 開発

```sh
pip install -e ".[test]"
pytest
python examples/make_samples.py   # サンプル回答用紙を作り直す
```

### ドキュメント

`docs/` を [Sphinx](https://www.sphinx-doc.org/) でビルドします（Python 3.13 以降）。

```sh
pip install -r docs/requirements.txt
sphinx-build -W docs docs/_build/html
python -m http.server -d docs/_build/html
```

公開用のファイルは、GitHub Actions が `gh-pages` ブランチにバージョンごとのフォルダーで追加します。`v0.2.0` のようなタグはそのバージョンと `stable`、`develop` ブランチは `dev` になります。公開済みのほかのバージョンはビルドし直しません。

### ブランチとリリース

- 開発は `develop` ブランチで行います。プルリクエストは `develop` に向けて出してください
- `main` は最新のリリース版です。次のバージョンを出すときに `develop` を `main` へマージし、`v0.1.0` の形式のタグを付けます
- バージョン番号は `pyproject.toml` と `src/xlharvest/__init__.py` の両方を更新します
- 利用者に影響する変更は `docs/changelog.md` の「未リリース」に書き、リリースするときに見出しをバージョン番号と日付に変えます

## ライセンス

[MIT License](LICENSE)
