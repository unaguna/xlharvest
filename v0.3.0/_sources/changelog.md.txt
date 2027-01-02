# 変更履歴

## 0.3.0（2027-01-02）

### 設定の書き換えが必要な変更

- `cell` の `address` と `defined_name` を廃止し、`at` にまとめました。`{address: C3}` は `{at: C3}` に、`{defined_name: 氏名}` は `{at: 氏名}` に書き換えてください。`cell: C3` の短縮形はそのまま使えます（[名前の定義で指定する](config.md#名前の定義で指定する)）
- 複数のセルを指す名前を 1 つのセルとして読むと、左上を読まずにエラーにするようになりました。範囲全体を読むには `{range: 回答欄}` と書いてください。離れた複数の範囲を指す名前もエラーにします

### 追加

- 配布した原本と比べて、見出しの書き換え、行・列の挿入、図形やコメントの追加など、記入欄以外の変更を知らせる [`template`](config.md#記入欄以外の変更の検出template) と、変更の一覧を CSV に書き出す [`--change-report`](cli.md#記入欄以外の変更を-csv-に書き出す--change-report)
- `range` に「名前の定義」の名前を書いて、範囲全体をリストで読めるようになりました
- `find` の `within` にも「名前の定義」の名前を書けるようになりました
- 短縮形でも `cell: 氏名` のように名前を書けるようになりました

## 0.2.0（2026-12-29）

### 結果が変わる変更

- `type: string`（既定）のフィールドで、数値のセルを Excel の表示形式どおりの文字列にするようになりました。たとえば `00000` の書式で「00123」と見えるセルは、`123` ではなく `00123` になります。`extract` と `find` も同じ文字列で照合します。中身の値が必要な項目には `type: number` か `integer` を指定してください（[数値の表示形式](output.md#数値の表示形式)、[#9](https://github.com/unaguna/xlharvest/issues/9)）
- 数値を Excel と同じ有効 15 桁に丸めるようになりました（[#9](https://github.com/unaguna/xlharvest/issues/9)）
- ディレクトリやワイルドカードで指定したとき、名前が `.` で始まるファイルとフォルダを除外するようになりました。対象にするには `--include-hidden` を付けます（[#22](https://github.com/unaguna/xlharvest/issues/22)）

### 追加

- 想定した用紙かどうかを確認する [`form_check`](config.md#想定外の用紙の検出form_check)（[#17](https://github.com/unaguna/xlharvest/issues/17)）
- 選ばれた選択肢を見出しで取り出す [`labels`](config.md#選ばれた選択肢を見出しで取り出すlabels) と、空欄の位置を残す [`keep_empty`](config.md#空欄の位置を残すkeep_empty)（[#8](https://github.com/unaguna/xlharvest/issues/8)）
- このドキュメントサイト
- ライセンス（[MIT License](https://github.com/unaguna/xlharvest/blob/develop/LICENSE)）

## 0.1.0（2026-12-23）

最初のバージョンです。このバージョンの説明は、[当時の README](https://github.com/unaguna/xlharvest/blob/v0.1.0/README.md) を見てください。
