# コマンドの使い方

```sh
xlharvest -c form.yaml -o answers.csv collected/*.xlsx
xlharvest -c form.yaml -o answers.json collected/
xlharvest -c form.yaml --check collected/      # 出力せず、記入漏れなどの検証だけ

# 記入漏れのあるファイルも一覧に残し、エラーの一覧を別の CSV に書き出す
xlharvest -c form.yaml -o answers.csv --on-error keep --error-report errors.csv collected/
```

| オプション | 説明 |
| --- | --- |
| `-c, --config` | 設定ファイル（必須） |
| `-o, --output` | 出力先。省略時は標準出力 |
| `-f, --format` | `csv` / `json`。省略時は出力ファイルの拡張子から判定（標準出力なら csv） |
| 位置引数 | 入力ファイルまたはディレクトリ（複数可）。ディレクトリはサブフォルダも含めて中の `.xlsx` / `.xlsm` を対象にし、`~$` で始まる一時ファイルと、Mac で作った zip を展開したときにできる `__MACOSX` フォルダ・`._` で始まるファイルは除外。名前が `.` で始まるファイル・フォルダも既定では除外（`--include-hidden`）。`*` などのワイルドカードは Windows のコマンドプロンプトでも使えます |
| `--include-hidden` | ディレクトリとワイルドカードの指定で、名前が `.` で始まるファイル・フォルダも対象にする（[詳細](#隠しファイル隠しフォルダ--include-hidden)） |
| `--on-error` | `skip`（既定: 問題のあるファイルを飛ばして続行）/ `keep`（問題のあるファイルも、エラーの項目を空欄にして出力。[詳細](#エラーのあるファイルも出力に残す--on-error-keep)）/ `fail`（最初のエラーで停止し、回答を出力しない）。どれも、最後にエラーの一覧を標準エラーに表示 |
| `--error-report` | エラーの一覧を書き出す CSV ファイル（[詳細](#エラーの一覧を-csv-に書き出す--error-report)）。`--check` でも使えます |
| `--change-report` | 記入欄以外の変更の一覧を書き出す CSV ファイル（[詳細](#記入欄以外の変更を-csv-に書き出す--change-report)）。設定ファイルの `template` が必要。`--check` でも使えます |
| `--on-duplicate` | 設定ファイルの `key` が同じ値のファイルが複数あったときの扱い。`error` / `warn`（[詳細](config.md#重複提出の検出key--on_duplicate)）。省略時は設定ファイルの `on_duplicate` |
| `--check` | 出力せずに、各ファイルの検証結果（OK / NG と理由）だけを表示 |
| `--encoding` | 出力の文字コード（`--error-report` と `--change-report` にも適用。こちらの既定は `utf-8-sig`）。既定は CSV をファイルに出すとき（`-o` のほか、`> out.csv` のようなリダイレクトも含む）は `utf-8-sig`（BOM 付きで Excel でも文字化けしない）、JSON と、端末やパイプへの出力は `utf-8` |

## 終了コード

終了コードは、すべて成功なら 0、エラーのあるファイルがあれば 1（`--on-error keep` で出力に残したときも）、設定ファイルや引数の誤りなら 2 です。

## 隠しファイル・隠しフォルダ（`--include-hidden`）

ディレクトリやワイルドカードで指定したときは、名前が `.` で始まるファイルと、`.` で始まるフォルダの中のファイルを除外します。`--include-hidden` を付けると対象になります。

```sh
xlharvest -c form.yaml -o answers.csv --include-hidden collected/
xlharvest -c form.yaml -o answers.csv --include-hidden 'collected/*.xlsx'
```

- bash などのシェルは、ワイルドカードを `.` 始まりを除いて展開してから渡します。`--include-hidden` と一緒に使うときは、上の例のように引用符で囲んでください
- `collected/.1.xlsx` のように直接指定したファイル、`.collected/` のように直接指定したフォルダ、`.*.xlsx` のように `.` を明記したワイルドカードは、オプションがなくても対象になります
- `~$` や `._` で始まるファイルと `__MACOSX` フォルダは、オプションを付けても除外します
- Windows の隠し属性は見ません。名前だけで判定します

## エラーのあるファイルも出力に残す（`--on-error keep`）

`skip` では、1 か所でも記入漏れがあるとそのファイルは出力に載りません。`keep` を指定すると、エラーのあった項目だけを空欄にして出力し、最後に `_errors` 列を追加して理由を入れます。

| _file | name | age | _errors |
| --- | --- | --- | --- |
| collected/1.xlsx | 山田 | 30 | |
| collected/2.xlsx | 佐藤 | | age: integer に変換できません: '二十' |

- `_errors` は、エラーが 1 件もないときも出力します。値はリストで、JSON では配列（エラーがなければ `[]`）、CSV では `list_separator` 区切りです
- 開けないファイルや `.xls` も出力に残します。セルから読む項目は空欄になり、ファイル名などから取る項目（`file`）は埋まります
- 指定したファイルがない、ワイルドカードに一致するファイルがない、というエラーは行を作らず、エラーの一覧にだけ出します
- 設定ファイルで `_errors` という名前のフィールドは使えません

## エラーの一覧を CSV に書き出す（`--error-report`）

`--error-report errors.csv` で、エラー 1 件を 1 行にした CSV を書き出します。列は `file`（ファイル）、`field`（フィールド名。ファイル全体のエラーなら空）、`reason`（理由）です。エラーがなければ見出しだけのファイルになります。`--on-error fail` では、停止するまでに見つかったエラーだけが入ります。

## 記入欄以外の変更を CSV に書き出す（`--change-report`）

設定ファイルに [`template`](config.md#記入欄以外の変更の検出template) を書いておくと、`--change-report changes.csv` で、変更 1 か所を 1 行にした CSV を書き出します。`on_change` が `warn` でも `error` でも同じです。

| 列 | 内容 |
| --- | --- |
| `file` | ファイル |
| `sheet` | シート名 |
| `cell` | 回答ファイルでの位置（`B8`、結合や図形なら `C3:E3`、行なら `8:9`、列なら `G:G`）。行や列の削除だけは原本での位置。図形などの削除は、原本での位置。シートの追加・削除では空 |
| `kind` | 変更の種類。`値`、`数式`、`セルの結合`、`結合の解除`、`行の挿入（1 行）`、`行の削除（1 行）`、`列の挿入（1 列）`、`列の削除（1 列）`、`シートの追加`、`シートの削除`、`図形の追加`、`コメントの変更` など |
| `before` / `after` | 原本と回答ファイルの中身。`値`、`数式`、コメント、図形などのときに入る（図形などの移動では、もとの位置と今の位置） |

変更がなければ見出しだけのファイルになります。`--on-error fail` では、停止するまでに比べたファイルの変更だけが入ります。
