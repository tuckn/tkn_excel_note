# フォルダを継続的に同期する

設定ファイルに登録したフォルダのブックを、代理ノートとして管理する手順を説明します。
AI エージェントに頼む方法と、導入の手順は [README](../../README.md) を参照してください。
競合の解決、名前変更、状態の一覧などの規則は「[同期の仕様](../reference/synchronization.md)」にあります。

同期では、設定ファイルに登録した source ごとに、ブックと代理ノートを対応付けて管理します。
Excel の更新をノートへ取り込み（`pull`）、ノートの Frontmatter の編集を Excel の文書プロパティへ反映します（`push`）。
どちらの方向でも、Excel が原本です。セルや図形の内容を Markdown から Excel へ書き戻すことはできません。
変更の方向は、ブックとノートの対応と、前回両者が一致した値を保存したファイル（同期記録 `sync-state.json`）と比べて判定します。

`pull` と `push` は、実行したときに一度だけ処理します。
フォルダを常に監視する機能はないため、定期的に取り込む場合はタスクスケジューラーなどから `pull` を実行します。

```mermaid
flowchart LR
    config[("設定ファイル<br/>config.yaml")]
    books[("Excel ブック<br/>入力フォルダ・原本")]
    notes[("代理ノート<br/>Frontmatter・本文")]
    state[("同期記録<br/>sync-state.json")]
    pull["pull --source library<br/>Excel の更新を取り込む"]
    edit["ノートの Frontmatter を編集"]
    push["push --source library<br/>Frontmatter の変更を反映"]

    config -.->|入力フォルダ・ノート保存先| pull
    config -.->|同期対象| push
    books -->|Excel を保存して実行| pull
    pull -->|作成・更新| notes
    notes --> edit
    edit -->|編集後に実行| push
    push -->|対応する文書プロパティのみ更新| books
    state <-.->|前回一致した値を比較・更新| pull
    state <-.->|前回一致した値を比較・更新| push
```

## 設定ファイルを作る

設定ファイルのひな形を作成します。

```shell
tkn-excel-note config init
```

`~/.tkn/excel_note/config.yaml` が作成され、そのパスが結果の `configPath` に表示されます。
内容の異なるファイルが既にある場合は、エラーになり置き換えません。

作成したファイルの `sources` を、自分の入力フォルダとノート保存先に書き換えます。
ひな形にはサンプルの source `personal-excel` があります。
次の例では、source の ID を `library` に変えています。
`sources` 以外の項目はそのまま残します。

```yaml
sources:
  library:
    workbooks:
      dir: 'C:\path\to\workbooks'
      recursive: true
      include: ['*.xlsx', '*.xlsm']
    notes:
      dir: 'C:\path\to\notes'
      frontmatter_term_format: plain
```

| 設定キー | 意味 |
| --- | --- |
| `workbooks.dir` | 入力ブックのフォルダです。 |
| `workbooks.recursive` | `true` でサブフォルダも対象にし、フォルダ構成をノート側にも再現します。 |
| `workbooks.include` | 対象にするファイルのパターンです。 |
| `notes.dir` | 代理ノートを保存するフォルダです。Obsidian の Vault 内のフォルダを指定できます。 |
| `notes.frontmatter_term_format` | `plain` で `keywords` と `categories` を通常の文字列に、既定の `obsidian-link` で `[[...]]` のリンクにします。 |

Windows のパスは、例のようにシングルクォートで囲みます。
編集後、読み込まれた設定を確認します。

```shell
tkn-excel-note config list
```

`config list` は `config.cover.mode=auto` のように1行ずつ表示します。
Windows パスはそのままコピーできます。
JSON が必要な場合は `tkn-excel-note config list --json` を使います。

ほかの設定キーと、設定ファイルの優先順位は「[設定リファレンス](../reference/configuration.md)」を参照してください。

## 最初の取り込み

`--dry-run` で、作成される代理ノートを確認してから実行します。

```shell
tkn-excel-note pull --source library --dry-run
tkn-excel-note pull --source library
```

`notes.dir` に、ブックごとの代理ノート `<ファイル名>.md` が作成されます。
`recursive: true` の場合、入力フォルダの `2026/example.xlsx` は `notes.dir` の `2026/example.xlsx.md` になります。
代理ノートの Frontmatter には、`noteId`（ノートの識別子）や `sourceFileName`（入力フォルダからの相対パス）など、同期に使う項目が入ります。
`--context` で使った文章の profile 名は、Frontmatter の `contextProfiles` に一覧で残ります。
複数の profile を使った場合は、すべての名前を重複なく残します。

代理ノートの Frontmatter は `type: Excel`・`schemaVersion: "4.0.0"` の形式です。
項目の並び、日時の表記、各項目の意味は「[ノートの形式](../reference/note-format.md)」を参照してください。

結果は画面に表示され、処理ごとのレポートが `~/.tkn/excel_note/state/runs/<run-id>/` に保存されます。
作成されたノートは `created` と表示されます。
状態の意味は「[実行結果の読み方](../reference/synchronization.md#状態と次の操作)」を参照してください。

AI の説明も生成する場合は、`--context` を付けます。
送信する情報と呼び出し回数は「[AI による説明を付ける](export.md#ai-による説明を付ける)」と同じです。

```shell
tkn-excel-note pull --source library --context --dry-run
tkn-excel-note pull --source library --context
```

`pull` は `--source <id>` または `--all-sources` のどちらかを指定します。
2つは併用できません。
source 内の1ブックだけを取り込む場合は、ファイル名を指定します。
相対パスは `workbooks.dir` が基準です。
`workbooks.dir` 配下の絶対パスも使えます。
ファイルを指定した場合も、`workbooks` の `recursive`・`include`・`ignore` の設定を適用します。
ファイルの指定は `--all-sources` と併用できません。

```shell
tkn-excel-note pull --source library "example.xlsx" --dry-run
tkn-excel-note pull --source library "example.xlsx" --sheet "概要" --context
```

登録済みのすべての source をまとめて取り込む場合は、次のように実行します。
`--context` や cover のオプションも組み合わせられます。

```shell
tkn-excel-note pull --all-sources --dry-run
tkn-excel-note pull --all-sources
tkn-excel-note pull --all-sources --context
```

## Excel の更新を取り込む

Excel を保存した後、同じ `pull` を実行します。

```shell
tkn-excel-note pull --source library --context
```

`--context` を付けた `pull` は、変更のないシートの説明を再利用し、変更されたシートだけを AI で解析し直します。
すべての説明を再利用できる場合、AI の呼び出しは0回です。
補足文の内容や文章の profile を変えた場合は、該当するシートとブック要約を生成し直します。

`--context` を付けずに `pull` を実行すると、既存の説明はそのまま残します。
説明の生成後に Excel の内容が変わっていれば、Frontmatter の `contextStatus` を `stale` にして、説明が古いことを示します。

| `contextStatus` | 意味 |
| --- | --- |
| `not-generated` | 説明をまだ生成していません。 |
| `current` | すべてのシートの説明が、保存済みの Excel と対応しています。人が内容を確認したという意味ではありません。 |
| `partial` | 説明を生成していないシートがあります。 |
| `stale` | 説明の生成後に Excel の内容が変わりました。`--context` を付けて `pull` すると更新します。 |
| `unverified` | 手直しされた説明などがあり、Excel との対応を確認できません。 |

代理ノートの本文のうち、ツールが管理する範囲は `<!-- excel-catalog:begin ... -->` と `<!-- excel-catalog:end ... -->` のマーカーで囲まれています。
マーカーの外に書いた文章と、ツールが知らない Frontmatter 項目は保持します。
マーカー内の説明を手直しした場合、`--context` はその説明を上書きせずに停止します。
意図して生成し直す場合だけ `--context --force` を指定します。

## Frontmatter の変更を Excel に反映する

代理ノートの次の項目を編集すると、Excel の文書プロパティへ反映できます。

| 代理ノートの項目 | Excel の文書プロパティ |
| --- | --- |
| `title` | タイトル |
| `subject` | 件名 |
| `author` | 作成者 |
| `keywords` | キーワード |
| `categories` | 分類 |
| `comments` | コメント |

```shell
tkn-excel-note push --source library --dry-run
tkn-excel-note push --source library
```

特定のノートだけを反映する場合は、`--note "book.xlsx.md"` のようにノート名を指定します。

`push` は、ブックをバックアップしてから文書プロパティだけを書き換え、書き込み後に内容を検証します。
セル、図形、AI の説明、ノートの本文は Excel へ書き戻しません。
バックアップは `~/.tkn/excel_note/state/backups/` に保存されます。

Excel とノートで同じ項目を別々の値に変えていた場合、そのブックへの反映を見送り、`conflict` として報告します。
どちらの値を採用するかを指定して解決する方法は、「[競合の判定と解決](../reference/synchronization.md#競合の判定と解決)」を参照してください。

## カード表示用の画像（cover）を作る

`pull` は、Frontmatter の `cover` に、ブックの画像へのリンクを設定します。
Obsidian Bases のカードビューで、この画像をサムネイルとして表示できます。

cover 用の画像は既定で `notes.dir/thumbnails/` に WebP（可逆圧縮）で保存します。
`cover.image` の設定でサイズ・形式・品質・可逆圧縮を変更できます（[設定リファレンス](../reference/configuration.md#画像ファイルの形式)）。
既存の自動管理の cover は次回の `pull` で更新し、旧画像と手動指定の cover は保持します。

既定では、Excel が保存時に埋め込んだサムネイル画像を使います。
サムネイルがないブックや、特定の範囲を表示したい場合は、シートの指定範囲を画像化できます。
この画像化は Excel を使いますが、AI は使いません。
Excel の進捗ウィンドウは画面に表示されません（「[画像化中の進捗ウィンドウ](sheet-content.md#画像化中の進捗ウィンドウ)」）。

```shell
tkn-excel-note pull --source library --cover sheet --cover-range "A1:Q50"
```

一度成功した条件はブックごとに記録され、次回からはオプションを省略しても同じ条件で更新します。
手動で設定した `cover` は上書きしません。
設定方法とカードビューの例は、「[代理ノートの管理](catalog-operations.md)」を参照してください。

## 失敗した後に再実行する

一部のブックで失敗しても、ほかのブックの処理結果は残ります。
原因を解消した後、同じコマンドを再実行してください。
`pull --context` と `export --context` は、完了したシートの説明を再利用して、残りから続けます。

ブックを移動・名前変更した場合や、元のブックを削除した場合の扱いは、「[同期の仕様](../reference/synchronization.md#名前変更と移動)」と「[元ブックがない代理ノートを削除する](catalog-operations.md#元ブックがない代理ノートを削除する)」を参照してください。
通常の同期で、ブックや代理ノートを削除することはありません。
