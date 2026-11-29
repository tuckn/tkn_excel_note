# ノートの形式

`export` で書き出す Markdown と、同期で作成する代理ノートの Frontmatter・本文の構成を定義します。
ノートを読み取るスクリプトや Obsidian の Bases を作るときに参照してください。
使い方は [README](../../README.md) を参照してください。

## 書き出しと代理ノートの違い

| 観点 | 書き出し（`export`） | 代理ノート（`pull`） |
| --- | --- | --- |
| `type` | `ExcelExport` | `Excel` |
| `schemaVersion` | `"2.0"` | `"4.0.0"` |
| 保存先 | 既定は各ブックの隣。`--output-dir` で別のフォルダ（入力フォルダからの相対パスを保持）、単体のブックは `--output` でファイル名も変更可能。`--layout split` では、目次の隣のフォルダ `<ファイル名>.d` にシートごとのファイルも作成 | `sources.<id>.notes.dir` |
| 管理マーカー | なし | ツールが管理する本文を `excel-catalog` マーカーで囲む |
| 更新 | `--force` で全体を置き換え | 管理マーカー内と同期対象の Frontmatter だけを更新 |
| `push` の対象 | 対象外 | 対象 |

## 代理ノートの Frontmatter

代理ノートは、同梱のテンプレート `tkn-obsidian-v1` から作成します。
テンプレートにない Frontmatter 項目を追加した場合、ツールはその値を保持し、末尾の共通項目より前に配置します。

| 項目 | 内容 | 更新するコマンド |
| --- | --- | --- |
| `type` | 常に `Excel`（引用符なし）。以前の `excel` も代理ノートとして読み取れます | ノート更新時 |
| `schemaVersion` | 代理ノートの形式の版。引用符付きの文字列 `"4.0.0"` | ノート更新時 |
| `title`、`subject`、`author`、`keywords`、`categories`、`comments` | Excel の文書プロパティ。編集すると `push` で Excel へ反映できます。対応は「[メタデータの対応](synchronization.md#メタデータの対応)」を参照してください。 | `pull` / `push` |
| `description` | ノート全体の概要。Excel には反映しません。 | 利用者 |
| `cover` | カード表示用の画像へのリンク | `pull` |
| `sourceRoot` | source の ID | `pull` |
| `sourceFileName` | 入力フォルダからの相対パス。編集すると名前変更・移動の要求になります。 | `pull` |
| `sourceFullPath` | 元ブックの絶対パス | `pull` |
| `sourceId` | `<source の ID>:<ブックの固定 ID または相対パス>` | `pull` |
| `sourceCreated` / `sourceModified` | Excel の作成日時・更新日時 | `pull` |
| `tags` | ノートのタグ。空の場合は `[]` | 利用者 |
| `created` / `updated` | ノートの作成日時・更新日時。旧 `date` は値を引き継いで `created` に変換 | ノート更新時 |
| `noteId` | ノートの識別子（UUID）。作成後は変わりません。 | 作成時のみ |
| `contextStatus` | AI の説明の状態。値の意味は「[説明の状態](../guides/sheet-content.md#説明の状態)」を参照してください。 | `pull` |

`--context` で説明を生成すると、次の項目も追加します。

| 項目 | 内容 |
| --- | --- |
| `contextProfiles` | ノート内のシート説明・ブック要約の生成に使った文章の profile 名の一覧（例: `[default-ja]`）。重複を除き、名前順に記録 |
| `contextAnalyzedSheets` | 説明があるシートの一覧 |
| `contextOmittedSheets` | 説明をまだ生成していないシートの一覧 |
| `contextStaleSheets` | 説明の生成後に内容が変わったシートの一覧 |
| `contextUnverifiedSheets` | 手直しや記録の欠落により、Excel との対応を確認できないシートの一覧 |
| `contextGeneratedAt` | ブック要約の生成日時 |
| `contextSourceFingerprint` | ブック要約の生成時点のブックの内容のハッシュ値 |

いずれも、直近の実行で選んだシートだけでなく、それまでに生成した説明全体を表します。
これらの項目は Excel へ書き戻しません。

`contextProfiles` は `context_profiles/` 内のディレクトリ名（`default-ja`、`default-en`、独自 profile 名など）を記録します。
シートごとに異なる profile を使った場合は、保持している説明とブック要約に使った名前をすべて含めます。
通常の `pull` では値を保持し、次回の `pull --context` ではキャッシュを利用する場合も生成記録から更新します。
生成記録が欠けている説明の profile は推測しません。AI による説明を生成していない新規ノートには追加しません。

先頭は `type → schemaVersion → title → description → cover`、末尾は `tags → created → updated → noteId` に固定します。
中央は、文書情報（`subject`、`author`、`keywords`、`categories`、`comments`）、元ファイルの識別・所在（`sourceId`、`sourceRoot`、`sourceFileName`、`sourceFullPath`）、元ファイルの日時、AI生成情報の順です。
AI生成情報は `contextStatus → contextProfiles → contextAnalyzedSheets → contextOmittedSheets → contextStaleSheets → contextUnverifiedSheets → contextSourceFingerprint → contextGeneratedAt` の順で、存在する項目だけを出力します。
階層構造を追加せず、空行とコメントで区切ります。終端の `---` と本文の間には空行を入れます。
通常の取り込み・書き戻しによるノート更新・AI生成後の更新で、同じ並びと日時形式を使います。

日時は `"2026-06-21T05:44:56+09:00"` のように、ダブルクォート付き・日本時間・秒単位に統一します。
UTCなどは同じ瞬間の日本時間に変換し、小数秒は省略します。時刻不明の日付だけの値は維持します。
タイムゾーンがない日時、不正な日時、値の異なる `date` と `created` の併存はエラーにし、推測で補完しません。
空文字列は `""`、空配列は `[]` です。
`type` は引用符なしの `type: Excel` と書きます。
`type` 以外の先頭4項目・日時・ハッシュ値（`contextSourceFingerprint`）・Obsidianリンクは、値によらずダブルクォートで囲みます。`sourceFullPath` はシングルクォートで囲みます。
その他の文字列は引用符なしで書き、`yes`・`1.0`・`1e3`・`2026-10-11`・`[x]` のように、YAML 1.1 または 1.2 で真偽値・数値・日付・YAMLの構文として読まれる値だけをダブルクォートで囲みます。
引用符が必要な値のうち、バックスラッシュを含むものは、エスケープとして解釈されないようシングルクォートで囲みます。
`description` はノートの概要、`comments` はExcelの文書プロパティであり、別々に保持します。
`keywords` と `categories` は、`sources.<id>.notes.frontmatter_term_format` が `obsidian-link` なら `[[...]]` 形式のリンク、`plain` なら通常の文字列の一覧です。
`files` 項目は同期に使いません。
既存のノートにある場合は、その値を保持します。

## 既存代理ノートのYAMLだけを移行する

Excelや同期記録に触れず、Frontmatterだけを新形式へ揃える補助コマンドです。
まず `--dry-run` で全対象を検証します。通常実行では、新しいバックアップ先を必ず指定します。

```powershell
uv run python -m excel_catalog_pipeline.note_migration --root "C:\path\to\notes\Excel" --dry-run
uv run python -m excel_catalog_pipeline.note_migration --root "C:\path\to\notes\Excel" --backup-dir "C:\path\to\private-backups\excel-frontmatter-v4"
```

- 対象フォルダ配下のExcel代理ノートだけを更新します。FrontmatterのないMarkdownや別typeはスキップします。
- `--dry-run` はノート・バックアップ・レポートを作成しません。
- 全件の変換・本文保持を検証し、変更前の全ファイルをバックアップしてから書き込みます。
- 本文・BOM・改行形式・`noteId`・独自項目の値を保持します。既存の `date` を `created` へ引き継ぎ、`updated` は移行日時へ置き換えません。
- YAMLのコメント・引用符・項目間の空行は新形式へ再整形します。独自項目の値は維持します。
- 同時編集を検出した場合は停止します。途中失敗では、今回書いた内容のままのノートだけを復元します。
- バックアップ先の `files/` に元ファイル、`recovery-index.json` に復元用の相対パスとハッシュ、`report.json` に件数を保存します。バックアップには元の私的情報が含まれるため、privateな保存先を使ってください。
- 進捗は標準エラー、結果は標準出力に1行ごとの `key=value` で表示します。`--json` を付けると JSON で表示します。同じノートへの再実行は追加変更を生みません。

## 書き出しの Frontmatter

| 項目 | 内容 |
| --- | --- |
| `type` / `schemaVersion` | `ExcelExport` / `"2.0"`。`"2.0"` で本文の「Extracted Text」の形式を変更し（非互換）、`layout` を追加。`"1.1"` では `lastModifiedBy` と、`--context` なしの本文の1行を追加 |
| `title`、`subject`、`author`、`keywords`、`categories`、`comments` | Excel の文書プロパティ。タイトルが空の場合はファイル名（拡張子なし） |
| `lastModifiedBy` | Excel の文書プロパティの最終更新者（`docProps/core.xml`）。ないときは `""` |
| `sourceFileName` | 拡張子付きのファイル名 |
| `sourceFullPath` | 元ブックの絶対パス |
| `sourceCreated` / `sourceModified` | Excel の作成日時・更新日時 |
| `sourceSnapshotSha256` | 読み取ったブックのファイルの SHA-256 ハッシュ値 |
| `generatedAt` | 書き出した日時（UTC） |
| `generationMethod` | `--context` ありなら `context`、なしなら `text` |
| `contextStatus` | AI の説明の状態。`--context` なしでは `not-generated` |
| `layout` | `single`（1つの Markdown）または `split`（目次と、フォルダ `<ファイル名>.d` のファイル） |
| `extractedSheets` | 文字を抽出したワークシートの一覧 |
| `unsupportedSheets` | チャートシートなど、抽出に対応していないシートの一覧 |

`--context` を指定した場合は、代理ノートと同じ `context` で始まる項目と、説明を反映した日時 `updated`（UTC）も記録します。
`sourceId`、`noteId`、`sourceRoot` は持たないため、同期の対象として識別されません。

次は `--context` なしで書き出した Frontmatter の例です（値は架空）。

```markdown
---
type: ExcelExport
schemaVersion: "2.0"
title: example
subject: ""
author: Example User
lastModifiedBy: Example Editor
keywords: ""
categories: ""
comments: ""
sourceFileName: example.xlsx
sourceFullPath: 'C:\path\to\example.xlsx'
sourceCreated: "2025-12-01T00:00:00Z"
sourceModified: "2026-09-30T18:20:00+09:00"
sourceSnapshotSha256: "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08"
generatedAt: "2026-10-01T03:00:00.123456+00:00"
generationMethod: text
contextStatus: not-generated
layout: single
extractedSheets:
- Data
unsupportedSheets: []
---
```

日時（`sourceCreated`、`sourceModified`、`generatedAt`、`--context` で追加する `updated`・`contextGeneratedAt`）、`schemaVersion`、ハッシュ値（`sourceSnapshotSha256`、`--context` で追加する `contextSourceFingerprint`）はダブルクォート、`sourceFullPath` はシングルクォートで囲みます。
`sourceCreated` / `sourceModified` は Excel の文書プロパティの値をそのまま記録し、代理ノートと異なり日本時間・秒単位へ変換しません。
`generatedAt` などツールが記録する日時は、UTC・マイクロ秒付きです。
空文字列は `""`、空配列は `[]` です。`type`・`title` などその他の文字列は、代理ノートと同じく引用符が必要な値だけをダブルクォート（バックスラッシュを含む値はシングルクォート）で囲みます。

## 本文の構成

`--context` で説明を生成した代理ノートは、次の構成になります。
書き出しの場合も同じ構成で、管理マーカーだけを除きます。

```markdown
# <タイトル>

## Workbook Map

## ブック要約

## シート

### <シート名>
使用profile: default-ja

#### シート要約
#### 結論
#### 要点
#### 内容
##### <内容に応じた見出し>
#### 不確実な点
#### 出典画像

#### Extracted Text
```

見出しの文言と言語は、文章の profile のテンプレートが定義します。
上記は既定の `default-ja` の場合です。

- シートは、ブック内のシートの並び順に配置します。
- 「シート要約」は必ず出力します。「結論」「要点」「内容」「不確実な点」は、該当する内容がなければ省略します。
- 「内容」の下の見出しは、シートの内容に応じて AI が構成します。
- 「出典画像」には、AI に送ったシート画像へのリンクを置きます。画像はノートと同じフォルダの `img/` にあり、相対パスで参照します。
- `--context` なしの新規出力では、「シート」の下にシート名と `#### Extracted Text` を置き、「Workbook Map」はタイトル直下に置きます。ブック要約・使用profile・シート要約などのAI生成欄は作りません。
- `export` を `--context` なしで実行した場合は、タイトルと「Workbook Map」の間に、AI の説明がなく文字の抽出だけであることを示す1行 `No AI descriptions: this note has extracted text only (exported without --context).` を置きます。代理ノート（`pull`）と、`--context` で書き出した Markdown には置きません。
- 通常の `pull` は、過去のcontextと使用profile表示を保持して抽出テキストだけ更新します。手編集した要約も保持します。
- 一部シートだけ `--context` で生成した場合も、各シートの枠と抽出欄は共通です。未解析シートにはAI生成欄を追加しません。

「Extracted Text」は各シートの最後に置きます。AI生成欄とは別の管理領域で、AIを使わずに更新します。
`export` と代理ノートの `pull` は同じ抽出を使い、ワークシートの1行を1項目として、`セル位置: 値` を ` | ` でつないで出力します。
`export` は、これに書式の印・セルの中の改行・Excel のテーブルの表を加えます（「[書き出しで加える内容](#書き出しで加える内容)」）。

```markdown
- A1: 2026-01-15 | B1: 予算の比較
- B3: 案A | C3: 1200 (`=500+700`)
- Shape at J29: 図形の文字
- Comment at B1: コメントの文字
- Thread at C3 [resolved]: Example Reviewer (2026-01-20T01:15Z): 金額の根拠を確認してください
  Reply: Example User (2026-01-21T00:02Z): 見積書の番号を追記しました
```

- 値は保存済みの値で、数式は再計算しません。数式は値の後ろにコードとして添えます。
- 日付・時刻の表示形式のセルは、シリアル値ではなく `2026-10-03`・`12:00` の形で出力します。そのほかの数値は、保存時の誤差を除いた15桁までの値にします。
- ふりがな（ルビ）は含めません。エラー値（`#N/A` など）はコードとして出力し、Obsidian のタグにしません。
- セルの後ろに、図形・図形グループの文字、画像の代替テキスト、グラフのタイトル、古い形式（VML）のテキストボックスの文字、セルのコメントを、上から下・左から右の位置の順に出力します。
- スレッド形式のコメントは `Thread at <セル>` で始め、書いた人の表示名・日時・本文を出力し、返信を次の行から `Reply:` で続けます。解決済みのスレッドには `[resolved]` を付けます。日時は、ブックに保存された UTC の値を分まで出力します。アカウントの ID（メールアドレスなど）は出力しません。メモ（旧形式のコメント）は `Comment at <セル>` です。
- Excel がスレッド形式のコメントごとに保存する互換用のメモ（`[Threaded comment]` で始まる定型文付きの写し）は、スレッドを読めたセルでは出力しません。スレッドを読めない場合だけ、定型文を除いて `Comment at` で出力します。
- 同じ値も省略せずに出力します。表の行と列の対応を保つためです。

非表示のシートも対象です。
代理ノートでは、1シートあたりの文字数を `sync.max_extracted_text_chars`（既定 12,000 文字）で打ち切ります。
上限はシートごとに適用し、前のシートの文字数で後ろのシートが省略されることはありません。
セルと図形・コメントの両方が上限を超える場合は、図形・コメントに上限の半分まで割り当てます。
上限に達したシートには省略を明示します。抽出結果が空の場合や、抽出に対応していないシートとは区別します。
書き出しではこの文字数上限による打ち切りはありません。

### 書き出しで加える内容

`export` の「Extracted Text」は、上の形式に次の内容を加えます。
代理ノート（`pull`）には加えません。

```markdown
- B2: 要件と参照先の対応
- B3: {color:C00000}2026-11-20 の指摘を反映{/color}

**Table: Requirements (B5:E8)**

| Row | No (B) | 要件 (C) | 参照先 (D) | 備考 (E) |
| ---: | --- | --- | --- | --- |
| 6 | 1 | ログインできる | 画面設計書 3.1 | 1行目<br>2行目 |
| 7 | 2 | 一覧を出力する | A\|B 区切り | ~~廃止~~ |
| 8 | 3 | ~~旧記述~~{color:FF0000}新記述{/color} | 機能一覧 F-003 | 2026-11-27 (`=E6+7`) |

- Thread at C7 [resolved]: Example Reviewer (2026-11-20T01:15Z): 区切り文字を確認してください
```

書式の印：

- 取り消し線の文字を `~~…~~`、既定以外の色の文字を `{color:RRGGBB}…{/color}` で囲みます。セル全体の書式と、セルの一部だけの書式の両方を示します。
- 色は RGB の16進6桁です。テーマの色と濃淡、番号で指定した色も RGB に直します。
- 自動・黒・テーマの既定の文字色・ハイパーリンクの色には、印を付けません。
- 塗りの色、太字・下線・斜体、条件付き書式による書式は示しません。保存された文字の書式だけを見ます。
- セルの文字に `~~`・`{color:`・`{/color}` がある場合は、`\` を前に付けて印と区別します。
- 数式は、印の外に置きます。数式の中の空白は変えず、改行だけを空白1つにします（文字列の中の空白を保つため）。
- `--no-marks` を指定すると、印を付けません。

セルの中の改行：

- セルの中の改行を `<br>` で示します（代理ノートでは空白1つ）。セルの文字にある `<br` は `&lt;br` にします。

Excel のテーブル：

- Excel のテーブル（「テーブルとして書式設定」で作る表）を、Markdown の表にします。表の上に、テーブルの名前と範囲を示します。
- `Row` の列は Excel の行番号、列名の後ろの括弧は列の記号です。`E7` のようにセルを特定できます。
- セルの中の `|` は `\|` にします。集計の行と、フィルターで隠れた行も出力します。値が1つもない行は出力しません。
- 見出しのセルの書式の印は、表の見出しに残します。
- 表にしたセルは、`セル位置: 値` の行には出力しません。表の外のセル（題名、説明、表の横のメモ）は、そのまま出力します。
- 罫線だけで作った表など、Excel のテーブルでない表は、`セル位置: 値` の行のままです。

### 分けて書き出す（`--layout split`）

`--layout split` を指定すると、Markdown を目次にし、同じ場所のフォルダ `<ファイル名>.d` にシートごとのファイルを作成します。
`--output` で名前を指定した場合は、その名前の `.md` を `.d` に替えたフォルダです。

| ファイル | 内容 |
| --- | --- |
| `<ファイル名>.md` | 目次。Frontmatter（`layout: split`）、Workbook Map、ブック要約、シートの一覧 |
| `<ファイル名>.d/sheets/NN_<シート名>.md` | シートごとの AI の説明と「Extracted Text」。`NN` はブック内の順番。シート名のうちファイル名に使えない文字は空白にし、80字で切ります |
| `<ファイル名>.d/tables/<テーブル名>.jsonl` | 大きい表（データが30行を超える、または8,000字を超える Excel のテーブル）の全行。Windows の予約名（`CON` など）のテーブルは、名前の後ろに `_` を付けます |
| `<ファイル名>.d/changes.md` | 取り消し線のセル、色の付いた文字のセル、スレッドとコメントの一覧（シートごと） |
| `<ファイル名>.d/img/` | 出典画像（`--context` を指定した場合）。目次の隣の `img/` は使いません |
| `<ファイル名>.d/manifest.json` | このコマンドが作成したファイルと、その内容のハッシュ値の一覧（`files`） |

目次のシートの一覧には、シートのファイルへのリンク、文字数、表の名前と行数、出典画像の数、取り消し線・色・コメントの件数、シート要約を示します。
出典画像の数とシート要約は、AI で説明したシートがある場合だけ示します。

大きい表は、シートのファイルに名前・範囲・列・行数とファイルへのリンクだけを載せ、全行を JSONL に書き出します。

```json
{"_table":"Requirements","_sheet":"要件","_range":"B5:E120","_columns":{"No":"B","要件":"C","参照先":"D","備考":"E"}}
{"_row":6,"No":"1","要件":"ログインできる","参照先":"画面設計書 3.1","備考":"1行目\n2行目"}
{"_row":8,"No":"3","要件":"~~旧記述~~{color:FF0000}新記述{/color}","備考":"2026-11-27","_formulas":{"備考":"=E6+7"}}
```

- 1行目は表の説明で、`_columns` が列名と列の記号の対応です。2行目からは、表の1行が1つの JSON です。
- キーは列名、`_row` は Excel の行番号です。値は「Extracted Text」と同じ文字（日付は `2026-11-20` の形、書式の印付き）で、セルの中の改行は改行文字です。Markdown のためのエスケープ（`&lt;br`、`\|` など）は付けず、書式の印と紛れる文字（`~~` など）だけ `\` を付けます。
- 数式は `_formulas` に、保存されたとおりの文字で分けます。空のセルのキーは省きます。
- 列名が重なる場合と、列名が `_row` などこの形式が使うキーと同じ場合は、`列名 [列の記号]` をキーにします。

`--force` で書き出し直す場合は、目次と、前回このコマンドが書いたままのファイルだけを置き換えます。
前回書いたままかどうかは、`manifest.json` に記録した内容のハッシュ値で確かめます。

- 置き換えるファイルが、`manifest.json` にない、または書き出した後に変更されている場合は、そのブックを `export-error` にして何も書き込みません。変更を残す場合は、ファイルを別の名前にしてから実行してください。
- このコマンドが書いた `manifest.json` のないフォルダにファイルがある場合も、何も書き込みません。
- シート名の変更などで不要になったファイルは、前回書いたままであれば削除します。変更されていれば残します。削除は、新しい目次に置き換えた後に行います。
- 上のどれにも当たらないファイル（フォルダに置いたメモなど）は、変更も削除もしません。
- 書き込みの途中で失敗して目次を置き換えられなかった場合は、置き換えたファイルを元の内容に戻し、新しく作ったファイルを削除します。以前の目次が、以前のファイルを指したままになるようにするためです。
- 出典画像は、これまでどおり以前の生成分を残します。

## Workbook Map

Workbook Map はタイトル直下に配置し、シートごとの範囲や要素の数を最初に確認できる表です。
保存済みのブックのファイルから直接集計するため、Excel の起動や AI は使いません。
非表示のシートも集計し、文字の抽出上限には影響されません。

| 列 | 意味 |
| --- | --- |
| `Sheet` / `ID` / `State` | シート名、シートの内部 ID、表示状態（`visible`、`hidden` など） |
| `Stored range` | ブックに保存されている使用範囲。書式だけのセルを含む場合があります。 |
| `Content range` | 値または数式があるセルを囲む最小の矩形。空白だけの文字列も値として扱います。 |
| `Populated cells` | 値または数式があるセルの数。0、`FALSE`、結果が保存されていない数式も数えます。書式だけのセルは数えません。 |
| `Tables` | Excel で定義したテーブルの数。見た目だけの表は数えません。 |
| `Shapes` | 図形とコネクタの数。グループは、中の要素を個別に数えます。 |
| `Images` / `Charts` | シート上に配置した画像とグラフの数。同じ画像を複数か所に配置した場合は、それぞれ数えます。 |
| `Notes` | 取得に失敗した項目や、対応していない項目の理由 |

値の表記は次のとおりです。

| 表記 | 意味 |
| --- | --- |
| `0` | 対象が存在しないことを確認しました。 |
| `—` | 範囲が空です。 |
| `unknown` | 取得できなかった、または対応していません。 |

VML（セルのコメント、古い形式のフォームコントロール・テキストボックス）、OLE オブジェクト、ActiveX コントロールは数えません。
これらを検出したシートでも図形・画像・グラフの数は表示し、`Notes` に数えていない要素があることを示します。
描画データの読み取りに失敗した場合や、数え方に対応していない描画要素がある場合は、`unknown` にします。
チャートシートなど、ワークシート以外のシートは未対応として記録します。

## 同期記録のシート情報

同期では、Workbook Map と同じ集計結果を、同期記録 `~/.tkn/excel_note/state/sync-state.json` のブックごとの `sheetInventory` にも保存します。

```json
{
  "schemaVersion": 1,
  "sheets": [
    {
      "name": "手順",
      "sheetId": "1",
      "state": "visible",
      "path": "xl/worksheets/sheet1.xml",
      "stored_range": "A1:H40",
      "content_range": "B2:G38",
      "populated_cells": 52,
      "tables": 0,
      "shapes": 14,
      "images": 0,
      "charts": 0,
      "warnings": []
    }
  ]
}
```

`path` はブックのファイル（ZIP 形式）内のシートの位置です。
取得できなかった値は `null`、空であることを確認した範囲は空文字列です。
上記の値は説明用の例です。
