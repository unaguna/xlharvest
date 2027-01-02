# やりたいこと別の設定例

用紙の形や目的ごとの書き方です。断りのない例は、`fields` の下に書く 1 項目分です。各項目の詳しい説明は[設定ファイル](config.md)にあります。

## セルの位置

### 見出しの隣のセルを読む

```yaml
- name: phone
  cell:
    find: {text: 電話番号, full: true}
    offset: {col: 1}
```

見出しが結合セルなら、`offset_from: end` を付けると右端（下にずらすなら下端）から数えます。同じ見出しが 2 か所以上あるとエラーになるので、`within` で探す範囲を絞るか、`nth` で何番目かを指定します。

```yaml
- name: emergency_phone
  cell:
    find: {text: 電話番号, full: true, within: "A20:F30"}
    offset: {col: 1}
```

### 別のシートから読む

```yaml
- name: location
  cell: {sheet: 別紙, at: B1}
```

## 値の形

### 文字の一部だけを取り出す

「営業部(S01)」から `S01` を取り出します。

```yaml
- name: dept_code
  cell: C4
  extract: {match: "\\((\\w+)\\)"}
```

一致しなかった値は空欄になります。書き間違いに気づきたいときは、エラーにします。

```yaml
- name: dept_code
  cell: C4
  extract: {match: "\\((\\w+)\\)", on_no_match: error}
```

### 書き方がばらばらな日付をそろえる

日付セル、`2026/4/1`、`2026年4月1日`、`令和8年4月1日`、`R8.4.1` のどれも `2026-04-01` になります。

```yaml
- name: joined_on
  cell: C8
  type: date
```

### 「はい」「いいえ」を true / false にする

空欄を「いいえ」とみなすなら、`false_values` に `""` を入れます。

```yaml
- name: agree
  cell: E10
  type: boolean
  true_values: ["はい", "○"]
  false_values: ["いいえ", "×", ""]
```

### 数値を計算に使う

既定では `1,234` や `50%` のように Excel の見た目どおりの文字列になります。集計する項目には `type: number` か `integer` を指定します。

```yaml
- name: budget
  cell: C9
  type: number
```

## 複数のセル

### 「○」を付けた選択肢を取り出す

B13〜B17 に選択肢、C13〜C17 に「○」を書く欄がある用紙です。選ばれた選択肢の名前がリストになります。

```yaml
- name: interests
  cell:
    range: C13:C17
    labels: {col: -1}
```

### 設問ごとの点数を順番どおりに取り出す

`keep_empty: true` がないと空欄が詰められ、どの設問の点数か分からなくなります。

```yaml
- name: scores
  cell: {range: D13:D17}
  type: integer
  keep_empty: true
```

設問ごとに列を分けたいときは、フィールドを 1 つずつ書きます。

```yaml
- name: q1
  cell: D13
  type: integer
- name: q2
  cell: D14
  type: integer
```

## ファイル名とフォルダー

### ファイル名から社員番号を取る

`12345_山田太郎.xlsx` から `12345` を取り出します。

```yaml
- name: employee_id
  file: stem
  extract: {match: "^(\\d{5})_"}
  required: true
```

### フォルダー名を部署名にする

```yaml
- name: team
  file: parent
```

## 回収時のミスに気づく

ここの設定は `fields` の下ではなく、設定ファイルの最上位に書きます。

### 古い版や別の用紙が混ざっていたらエラーにする

```yaml
form_check:
  - cell: A1
    expect: 2026年度 調査票 v2
```

### 見出しや数式の書き換え、図形の追加がないか確かめる

配布した原本を設定ファイルと同じフォルダーに置いて、ファイル名を書きます。記入欄（`fields` が読むセル）以外の変更を警告します（[詳細](config.md#記入欄以外の変更の検出template)）。

```yaml
template: 原本.xlsx
```

変更の一覧は CSV に書き出せます。

```sh
xlharvest -c form.yaml --check --change-report changes.csv collected/
```

### 同じ人が 2 回提出していたら知らせる

`error` なら重複したファイルをすべてエラーにし、`warn` なら警告を出してすべて出力します。

```yaml
key: employee_id
on_duplicate: warn
```

### 記入漏れのある人の一覧を作る

エラーの一覧を CSV に書き出します。`--check` を付けると、回答は出力しません。

```sh
xlharvest -c form.yaml --check --error-report errors.csv collected/
```
