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

| オプション | 説明 |
| --- | --- |
| `-c, --config` | 設定ファイル（必須） |
| `-o, --output` | 出力先。省略時は標準出力 |
| `-f, --format` | `csv` / `json`。省略時は出力ファイルの拡張子から判定（標準出力なら csv） |
| 位置引数 | 入力ファイルまたはディレクトリ（複数可）。ディレクトリはサブフォルダも含めて中の `.xlsx` / `.xlsm` を対象にし、`~$` で始まる一時ファイルと、Mac で作った zip を展開したときにできる `__MACOSX` フォルダ・`._` で始まるファイルは除外。`*` などのワイルドカードは Windows のコマンドプロンプトでも使えます |
| `--on-error` | `skip`（既定: 問題のあるファイルを飛ばして続行）/ `keep`（問題のあるファイルも、エラーの項目を空欄にして出力。下記）/ `fail`（最初のエラーで停止し、回答を出力しない）。どれも、最後にエラーの一覧を標準エラーに表示 |
| `--error-report` | エラーの一覧を書き出す CSV ファイル（下記）。`--check` でも使えます |
| `--on-duplicate` | 設定ファイルの `key` が同じ値のファイルが複数あったときの扱い。`error` / `warn`（下記）。省略時は設定ファイルの `on_duplicate` |
| `--check` | 出力せずに、各ファイルの検証結果（OK / NG と理由）だけを表示 |
| `--encoding` | 出力の文字コード（`--error-report` にも適用。こちらの既定は `utf-8-sig`）。既定は CSV をファイルに出すとき（`-o` のほか、`> out.csv` のようなリダイレクトも含む）は `utf-8-sig`（BOM 付きで Excel でも文字化けしない）、JSON と、端末やパイプへの出力は `utf-8` |

終了コードは、すべて成功なら 0、エラーのあるファイルがあれば 1（`--on-error keep` で出力に残したときも）、設定ファイルや引数の誤りなら 2 です。

### エラーのあるファイルも出力に残す（`--on-error keep`）

`skip` では、1 か所でも記入漏れがあるとそのファイルは出力に載りません。`keep` を指定すると、エラーのあった項目だけを空欄にして出力し、最後に `_errors` 列を追加して理由を入れます。

| _file | name | age | _errors |
| --- | --- | --- | --- |
| collected/1.xlsx | 山田 | 30 | |
| collected/2.xlsx | 佐藤 | | age: integer に変換できません: '二十' |

- `_errors` は、エラーが 1 件もないときも出力します。値はリストで、JSON では配列（エラーがなければ `[]`）、CSV では `list_separator` 区切りです
- 開けないファイルや `.xls` も出力に残します。セルから読む項目は空欄になり、ファイル名などから取る項目（`file`）は埋まります
- 指定したファイルがない、ワイルドカードに一致するファイルがない、というエラーは行を作らず、エラーの一覧にだけ出します
- 設定ファイルで `_errors` という名前のフィールドは使えません

### エラーの一覧を CSV に書き出す（`--error-report`）

`--error-report errors.csv` で、エラー 1 件を 1 行にした CSV を書き出します。列は `file`（ファイル）、`field`（フィールド名。ファイル全体のエラーなら空）、`reason`（理由）です。エラーがなければ見出しだけのファイルになります。`--on-error fail` では、停止するまでに見つかったエラーだけが入ります。

## 設定ファイル

[examples/form.yaml](examples/form.yaml) が、[examples/collected/](examples/collected/) のサンプル回答用紙に対応した例です。

```sh
xlharvest -c examples/form.yaml -f json examples/collected
```

```yaml
version: 1
sheet: 回答用紙          # 既定のシート。シート名 or 0 始まりの番号（下記）
source_field: _file      # 元ファイルのパスを入れるフィールド名（既定 _file）。null で出力しない
list_separator: "; "     # CSV でリスト値をつなぐ区切り（既定 "; "）
key: employee_id         # 回答者を識別するフィールド（下記）。複数なら [department, employee_id]
on_duplicate: error      # key が重複したときの扱い。error（既定）/ warn
form_check:              # 想定した用紙かどうかの確認（下記）
  - cell: A1
    expect: 社員アンケート 回答用紙

fields:
  - name: name           # 出力のキー名 / CSV の列名
    cell: C3             # 番地だけなら短縮形で書ける
    required: true       # 空欄ならそのファイルをエラーにする

  - name: department
    cell:
      find: {match: "^所属"}   # 中身が正規表現に一致するセルの
      offset: {col: 2}         # 2 つ右

  - name: employee_id    # collected/営業部/12345_山田太郎.xlsx → 12345
    file: stem
    extract: {match: "^(\\d{5})_"}
```

`sheet` を省略したときは、セルから読むフィールドすべてに `cell.sheet` が必要です。

シート番号は Excel のタブの並び（非表示のシートやグラフシートも含む）で 0 から数えます。番号がグラフシートに当たるとエラーになります。

フィールドは「取得元（`cell` か `file`）」→「加工（`extract`）」→「型変換（`type`）」の順に処理します。

### 想定外の用紙の検出（`form_check`）

別の用紙や古い版で提出されたファイルから、ずれた値を読まないようにします。用紙の題名や版の番号など、回答者が書き換えないセルを確認項目に書いてください。

```yaml
form_check:
  - cell: A1
    expect: 2026年度 調査票 v2                  # 値全体がこのとおりであること
  - cell: {sheet: 別紙, address: A1}
    expect: {match: "^希望勤務地"}              # 正規表現などのパターンでも書ける
```

- 項目が複数あれば、すべてに一致する必要があります。1 つでも一致しなければ、そのファイルをエラーにします
- エラーになったファイルのセルは読みません。`--on-error keep` では、セルから読む項目がすべて空欄になり、`_errors` 列に理由が入ります
- `cell` の書き方はフィールドの `cell` と同じです（`range` / `size` は使えません）。シートや名前の定義、`find` の見出しが見つからないときもエラーにします
- `expect` に値をそのまま書くと全体一致、`{match: …}` / `{text: …}` なら下記の「パターン」と同じ規則（既定は部分一致）です。どちらもセルの前後の空白は無視します。`2.10` のような小数や日付は `"2.10"` のように引用符で囲んでください

### 重複提出の検出（`key` / `on_duplicate`）

`key` に回答者を識別するフィールド（社員番号など）を書くと、そのフィールドの値が同じファイルが複数あったときに知らせます。複数のフィールドを書くと、すべての値が同じときだけ重複とみなします。

| `on_duplicate` | 動作 |
| --- | --- |
| `error`（既定） | 重複したファイルを、どれが正しいか決められないのですべてエラーにする。`--on-error skip` なら出力から除外して続行、`keep` なら値を残したまま `_errors` 列に理由を入れて出力（どちらも終了コード 1）、`fail` なら回答を出力せずに中断 |
| `warn` | 標準エラーに警告を出し、すべて出力する（終了コードは変えない） |

- `key` のフィールドが空欄のファイルは、回答者を特定できないので重複を調べません。空欄を許さないなら、そのフィールドに `required: true` を付けてください
- 比較するのは型変換後の値です（`type: integer` なら `012345` と `12345` は同じ）
- `range` / `size` のフィールドはキーにできません
- ほかのエラーがあるファイルは、`--on-error keep` で出力に残すときだけ重複を調べます。`skip` では出力されないので調べません
- `--check` でも同じように検出します（`warn` なら警告の行を表示）

### フィールドの項目

| 項目 | 説明 |
| --- | --- |
| `name` | 出力上のキー名（必須、重複不可） |
| `cell` / `file` | 取得元。どちらか 1 つ（下記） |
| `extract` | 取得した値の一部をパターンで切り出す |
| `type` | `string`（既定）/ `integer` / `number` / `boolean` / `date` / `datetime`。`date` / `datetime` は日付セルのほか、`2026/4/1`・`2026年4月1日` のような文字列や、`令和8年4月1日`・`令和元年5月1日`・`R8.4.1` のような和暦（明治〜令和）も読める |
| `required` | `true` なら空欄をエラーにする（既定 `false`）。`default` や、`true_values` / `false_values` の `""` とは一緒に使えない |
| `default` | 空欄のときに入れる値 |
| `strip` | 前後の空白を除去する（既定 `true`） |
| `keep_empty` | `true` なら `range` / `size` の空欄を詰めずに残す（既定 `false`。下記） |
| `true_values` / `false_values` | `boolean` と `cell.labels` の判定に使う値。`boolean` では `""` を入れると空欄もその値として扱う |

### セルから取得（`cell`）

位置の決め方をどれか 1 つと、必要なら補助の項目を書きます。

| キー | 種類 | 意味 |
| --- | --- | --- |
| `address` | 位置 | セル番地 |
| `defined_name` | 位置 | Excel の「名前の定義」が指すセル（範囲ならその左上） |
| `find` | 位置 | 中身がパターンに一致するセル。`within`（検索範囲）と `nth`（何番目の一致を使うか）も書ける。`nth` を省略して一致が 0 件や複数件ならエラー |
| `range` | 位置 | 範囲。値は空セルを除いたリスト（複数列なら 1 行目の左から右、2 行目…の順に 1 列に並べる） |
| `offset` | 補助 | 位置からのずらし量 `{row: 下へ, col: 右へ}`。負数で上・左 |
| `offset_from` | 補助 | 位置が結合セルのとき、`start`（既定: 左上）と `end`（右下）のどちらから数えるか。ずらした先が同じ結合セルの内側に入るとエラー（見出しを値として読まないため） |
| `size` | 補助 | 位置から範囲で取るとき `{rows: 5, cols: 1}`。値はリスト |
| `labels` | 補助 | `range` / `size` の各セルから選択肢の見出しへのずらし量 `{row: 下へ, col: 右へ}`。値は選択された見出しのリスト（下記） |
| `sheet` | 補助 | このフィールドだけ別シートから読む。最上位の `sheet` を省略したときは必須 |

結合セルの一部を指したときは、結合範囲の左上の値を読みます。

#### 選ばれた選択肢を見出しで取り出す（`labels`）

チェック欄の範囲に `labels` を付けると、「○」などの印が付いたセルの見出しをリストにします。

```yaml
  - name: interests
    cell:
      range: C13:C17
      labels: {col: -1}   # 見出しは各セルの 1 つ左。横に並ぶ選択肢の上に見出しがあるなら {row: -1}
```

C 列の 2 行目と 4 行目に「○」があれば、`["○", "○"]` ではなく `["データ分析", "プレゼン"]` のようになります。

- 選択かどうかは `type: boolean` と同じ値（`○`・`✓`・`はい` など）で判定し、`true_values` / `false_values` で変えられます。空欄は非選択です。どちらでもない記入（「△」など）はエラーにします
- 選択されたセルの見出しが空のときもエラーにします
- 1 つも選択されていなければ空欄として扱います（`required` や `default` が効きます）
- `extract` は見出しにかけます。`type` は `string` だけです
- 使えるのは 1 列か 1 行の範囲だけです

#### 空欄の位置を残す（`keep_empty`）

`range` / `size` は空欄を詰めるので、何番目のセルの値かは分かりません。設問ごとの点数欄のように並び順に意味があるときは、`keep_empty: true` を付けます。

```yaml
  - name: scores
    cell: {range: C13:C15}
    type: integer
    keep_empty: true      # 5、空欄、3 → JSON は [5, null, 3]、CSV は「5; ; 3」
```

- リストの長さは範囲のセル数と同じになります。複数列の範囲でも、列数から元の位置が分かります
- 結合セルの左上以外は空欄として残ります
- `type: boolean` で `false_values` に `""` を入れると、空欄は `false` になります
- すべて空欄のときは `required` や `default` が効きます。どちらもなければ `null` が並びます
- `labels` とは一緒に使えません

### ファイルから取得（`file`）

| 値 | 例（`collected/営業部/12345_山田太郎.xlsx` を `collected` で指定） |
| --- | --- |
| `stem` | `12345_山田太郎` |
| `name` | `12345_山田太郎.xlsx` |
| `parent` | `営業部` |
| `path` | `営業部/12345_山田太郎.xlsx`（入力として指定した位置からの相対パス） |

### パターン（`find`・`extract`・`form_check` で共通）

| キー | 意味 |
| --- | --- |
| `match` | 正規表現（部分一致。全体一致にしたいときは `^…$` か `full: true`） |
| `text` | 文字列。正規表現の記号を特別扱いせず、書いたとおりに照合する |
| `full` | `true` なら値全体と一致するものだけ（既定 `false`） |
| `group` | `extract` のみ。使うキャプチャグループの番号か名前。省略時はグループがあればグループ 1、なければ一致部分全体 |
| `on_no_match` | `extract` のみ。値があるのに一致しなかったときの扱い。`empty`（既定、空欄として扱う）か `error`（エラーにする） |

`extract` は空欄にはかけません。値があるのに一致しなかったときは、`on_no_match` の指定どおりに扱います。ただし `required: true` のフィールドでは常に「パターンに一致しません: '…'」のエラーにします（`on_no_match: empty` とは一緒に使えません）。

## 出力

- フィールドの順は設定ファイルの `fields` の順（先頭に `source_field`、`--on-error keep` なら末尾に `_errors`）
- 空欄は JSON で `null`、CSV で空文字。日付は ISO 形式（`2026-04-01`）
- リスト値（`range` / `size`）は JSON で配列、CSV で `list_separator` 区切り
- boolean は JSON で `true` / `false`、CSV で `true` / `false`

## 開発

```sh
pip install -e ".[test]"
pytest
python examples/make_samples.py   # サンプル回答用紙を作り直す
```

### ブランチとリリース

- 開発は `develop` ブランチで行います。プルリクエストは `develop` に向けて出してください
- `main` は最新のリリース版です。次のバージョンを出すときに `develop` を `main` へマージし、`v0.1.0` の形式のタグを付けます
- バージョン番号は `pyproject.toml` と `src/xlharvest/__init__.py` の両方を更新します
