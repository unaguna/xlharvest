# 変更履歴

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
