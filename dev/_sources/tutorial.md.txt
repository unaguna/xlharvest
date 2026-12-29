# チュートリアル

サンプルの回答用紙 3 枚から回答を抽出し、CSV にまとめるまでを試します。先に[インストール](install.md)を済ませてください。

## サンプルを用意する

[リポジトリの ZIP](https://github.com/unaguna/xlharvest/archive/refs/heads/main.zip) をダウンロードして展開し、ターミナルで展開したフォルダーに移動します。`examples/collected/` に、回収した回答用紙が部署ごとに入っています。

```text
examples/collected/
├── 営業部/
│   └── 12345_山田太郎.xlsx
└── 開発部/
    ├── 23456_佐藤花子.xlsx
    └── 34567_鈴木一郎.xlsx
```

どのファイルも同じ用紙で、「回答用紙」シートの上のほうは次のようになっています。Excel で開いて見比べながら進めると分かりやすくなります。

| | B | C | D |
| --- | --- | --- | --- |
| **3** | 氏名 | 山田 太郎 | |
| **4** | 所属 | 営業部(S01) | |
| **5** | 年齢 | 34 | |
| **6** | メールアドレス（C6 まで結合） | | yamada@example.com |
| **7** | | | |
| **8** | 入社日 | 2015/04/01 | |

## 氏名を取り出す

次の内容を `survey.yaml` という名前で、文字コードを UTF-8 にして保存します。「回答用紙」シートの C3 を、`name` というフィールドにする設定です。

```yaml
version: 1
sheet: 回答用紙
fields:
  - name: name
    cell: C3
```

`-o` を付けずに実行すると、結果が画面に出ます。

```sh
xlharvest -c survey.yaml examples/collected
```

```text
_file,name
examples/collected/営業部/12345_山田太郎.xlsx,山田 太郎
examples/collected/開発部/23456_佐藤花子.xlsx,佐藤 花子
examples/collected/開発部/34567_鈴木一郎.xlsx,鈴木 一郎
```

1 ファイルが 1 行になり、先頭の `_file` 列に元のファイルが入ります。

## 値を加工する

C4 は「営業部(S01)」のように、部署名とコードが一緒に書かれています。`extract` を使うと、正規表現の `( )` で囲んだ部分だけを取り出せます。年齢は `type` で整数にします。`fields` に 2 つ追加してください。

```yaml
version: 1
sheet: 回答用紙
fields:
  - name: name
    cell: C3
  - name: dept_code
    cell: C4
    extract: {match: "\\((\\w+)\\)"}
  - name: age
    cell: C5
    type: integer
```

```text
_file,name,dept_code,age
examples/collected/営業部/12345_山田太郎.xlsx,山田 太郎,S01,34
examples/collected/開発部/23456_佐藤花子.xlsx,佐藤 花子,D02,29
examples/collected/開発部/34567_鈴木一郎.xlsx,鈴木 一郎,D02,41
```

## 見出しを手がかりに探す

番地の代わりに、見出しの文字からセルを探すこともできます。回答者が行を挿入しても、読む位置がずれません。`find` で見出しを探し、`offset` でそこから右へ何列ずらすかを指定します。

「メールアドレス」の見出しは B6 と C6 の結合セルなので、`offset_from: end` を付けて、結合セルの右端から数えます。社員番号はファイル名から取り出します。

```yaml
version: 1
sheet: 回答用紙
fields:
  - name: employee_id
    file: stem                      # 拡張子を除いたファイル名
    extract: {match: "^(\\d{5})_"}
  - name: name
    cell: C3
  - name: dept_code
    cell: C4
    extract: {match: "\\((\\w+)\\)"}
  - name: age
    cell: C5
    type: integer
  - name: email
    cell:
      find: {match: "^メール"}
      offset: {col: 1}
      offset_from: end
  - name: joined_on
    cell:
      find: {text: 入社日, full: true}
      offset: {col: 1}
    type: date
```

```text
_file,employee_id,name,dept_code,age,email,joined_on
examples/collected/営業部/12345_山田太郎.xlsx,12345,山田 太郎,S01,34,yamada@example.com,2015-04-01
examples/collected/開発部/23456_佐藤花子.xlsx,23456,佐藤 花子,D02,29,sato@example.com,2020-10-01
examples/collected/開発部/34567_鈴木一郎.xlsx,34567,鈴木 一郎,D02,41,,2008-04-01
```

佐藤さんは入社日を「2020年10月1日」という文字列で記入していますが、`type: date` によって同じ形式にそろいます。

## 記入漏れを見つける

鈴木さんのメールアドレスは空欄です。必ず記入してほしい項目には `required: true` を付けます。あわせて、別の用紙が混ざったときに気づけるように `form_check` を、同じ人が 2 回提出したときに気づけるように `key` を書いておきます。

```yaml
version: 1
sheet: 回答用紙
key: employee_id
form_check:
  - cell: A1
    expect: 社員アンケート 回答用紙
fields:
  - name: employee_id
    file: stem                      # 拡張子を除いたファイル名
    extract: {match: "^(\\d{5})_"}
    required: true
  - name: name
    cell: C3
    required: true
  - name: dept_code
    cell: C4
    extract: {match: "\\((\\w+)\\)"}
  - name: age
    cell: C5
    type: integer
  - name: email
    cell:
      find: {match: "^メール"}
      offset: {col: 1}
      offset_from: end
    required: true
  - name: joined_on
    cell:
      find: {text: 入社日, full: true}
      offset: {col: 1}
    type: date
```

`--check` を付けると、出力はせずに検証結果だけを表示します。

```sh
xlharvest -c survey.yaml --check examples/collected
```

```text
OK  examples/collected/営業部/12345_山田太郎.xlsx
OK  examples/collected/開発部/23456_佐藤花子.xlsx
NG  examples/collected/開発部/34567_鈴木一郎.xlsx: email: 必須項目が空欄です
3 件中 OK 2 件、エラー 1 件
```

## CSV に書き出す

何も指定しないと、エラーのあるファイルは出力に載りません。記入漏れがある人も一覧に残したいときは `--on-error keep` を付けます。

```sh
xlharvest -c survey.yaml -o answers.csv --on-error keep examples/collected
```

`answers.csv` を Excel で開くと、鈴木さんの行もあり、最後の `_errors` 列に理由が入っています。出力ファイルの名前を `answers.json` にすれば、JSON になります。

## 次に読むもの

- [やりたいこと別の設定例](recipes.md)：チェック欄や点数欄など、用紙の形に合わせた書き方です。
- [設定ファイル](config.md)：すべての項目の説明です。
- [コマンドの使い方](cli.md)：エラーの一覧を別のファイルに書き出す方法などです。
