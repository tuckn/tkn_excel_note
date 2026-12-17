# Tkn Excel Note — Excel ブックを Markdown ノートにする CLI

`tkn-excel-note` は、Excel ブック（`.xlsx` / `.xlsm`）を、Frontmatter 付きの Markdown に変換するコマンドラインツールです。
セルの値や数式に加えて、図形・矢印・テキストボックスで描いたシートも、生成 AI で画像として読み取り、文章で説明できます。
Obsidian などのノート、全文検索、RAG（検索結果を生成 AI の入力に使う仕組み）から Excel の内容を参照しやすくすることが目的です。

初めて使う場合は、「[これは何か](#1-これは何か)」から「[1つのブックを Markdown にする](#3-1つのブックを-markdown-にする)」までを順に読んでください。
フォルダを継続的に同期する場合は、続けて「[フォルダを継続的に同期する](#4-フォルダを継続的に同期する)」を読みます。
「[コマンド一覧](#5-コマンド一覧)」以降は、必要になったときに参照する内容です。

## 1. これは何か

| 目的 | コマンド | AI を呼ぶ回数（1冊・初回） | 時間の目安 | 向いている場面 |
| --- | --- | --- | --- | --- |
| 文字の抽出 | `export` | 0回 | 文字の読み取りと書き込みにかかる時間 | セル番地や用語を検索する |
| 概要の把握 | `export --mode overview` | 1回 | 1冊30〜80秒（2〜13シートの3冊での実測） | 数十冊の目的を見比べ、詳しく読むものを選ぶ |
| 文脈の完全な把握 | `export --mode full` または `export --context` | 対象シートごとに1回＋ブック要約1回 | 13シートの例で約430秒。設計書の利用例では1冊800〜2,500秒 | 図や表の意味をシートごとに確かめ、レビューする |

呼び出し回数は失敗時のやり直しを除きます。保存した説明をすべて再利用できれば、どのモードでも0回です。
時間は、AI の接続先とモデル、シートの数、図のあるシートの数で変わります。

### 1.1. 得られる結果の例

次は、手順書をシート上の図形で描いたブックを、AI の説明付きで書き出した例です。
内容は架空の説明例で、Frontmatter と本文の一部を省略しています。

```shell
tkn-excel-note export "C:\path\to\移行手順.xlsx" --context
```

同じフォルダに `移行手順.xlsx.md` が作成されます。

```markdown
---
type: ExcelExport
schemaVersion: "3.0"
title: 移行手順
author: Example User
lastModifiedBy: Example Editor
sourceFileName: 移行手順.xlsx
sourceFullPath: 'C:\path\to\移行手順.xlsx'
sourceModified: "2026-09-30T18:20:00+09:00"
generatedAt: "2026-10-01T03:00:00.123456+00:00"
generationMethod: context
contextStatus: current
---

# 移行手順

## Workbook Map

| Sheet | ID | State | Stored range | Content range | Range with drawings | Populated cells | Tables | Shapes | ...
| --- | --- | --- | --- | --- | --- | ---: | ---: | ---: | ...
| 手順 | 1 | visible | A1:H40 | B2:G38 | B2:L42 | 52 | 0 | 14 | ...

## ブック要約

旧ファイルサーバーから新ストレージへ移行する手順と、切り戻しの判断基準をまとめたブックです。
「手順」シートの作業順序と、「判定表」シートの判断基準で構成されています。

## シート

### 手順

#### シート要約

移行作業を、事前準備・データ複製・切り替え・確認の4段階に分けたフロー図です。
複製の検証に失敗した場合は、切り替えに進まず事前準備へ戻る矢印が描かれています。

#### Extracted Text

- B2:C2: 移行手順 | D2: ~~2026-09-30~~ {color:FF0000}2026-10-07{/color}
- B4: ==未確定：切り替えの時刻==
- Shape at C5: データ複製（差分同期を2回実施）
- Image at H30:L42
- Connector: データ複製（差分同期を2回実施） → 検証
- Thread at D2 [resolved]: Example Reviewer (2026-09-29T01:15Z): 実施日を確認してください
  Reply: Example User (2026-09-30T00:02Z): 1週間延期しました

```

文字の抽出モード（`export` の既定）では、AI を使わずに表示中のシートの「Extracted Text」（セル位置付きの値・数式・図形の文字・コメント、取り消し線・赤の文字・黄色の塗りの印、Excel のテーブル）と「Workbook Map」（シートごとの範囲や図形数の表）を書き出します。非表示シートはWorkbook Mapに状態を示し、内容は既定では抽出しません。`pull` も同じ既定動作です。

### 1.2. 2つの使い方

用途に応じて、次の2つの方法を使い分けます。

| 使い方 | コマンド | 向いている用途 | 出力 |
| --- | --- | --- | --- |
| 書き出し | `export` | 1つのブックやフォルダを、その場で Markdown にする | 各ブックの隣（または `--output-dir` のフォルダ）の `<ファイル名>.md`（`type: ExcelExport`） |
| 同期 | `pull` / `push` | 決まったフォルダのブックを、ノートとして継続的に管理する | ノート用フォルダの代理ノート（`type: Excel`） |

書き出しは、実行のたびに新しい Markdown を作ります。
概要とシートの説明は、内容と生成条件が同じなら保存済みの答えを再利用します。

同期では、Excel の更新をノートへ取り込み（`pull`）、ノートの Frontmatter の編集を Excel の文書プロパティへ反映します（`push`）。
変更のないシートの AI 説明は再利用します。
どちらの方向でも、Excel が原本です。
セルや図形の内容を Markdown から Excel へ書き戻すことはできません。

### 1.3. 用語

| 用語 | 意味 |
| --- | --- |
| 代理ノート | 同期で作成・更新する Markdown ノートです。1つのブックに1つのノートが対応します。 |
| source | 入力フォルダと代理ノートの保存先を組にした同期対象です。設定ファイルの `sources.<id>` に定義し、`--source <id>` で選びます。 |
| 同期記録 | ブックとノートの対応と、前回両者が一致した値を保存したファイル（`sync-state.json`）です。変更の方向を判定するために使います。 |
| context | AI が生成するシートごとの説明（シート説明）と、ブック全体の説明（ブック要約）です。`--context` を指定したときだけ生成します。 |
| generator | AI の接続先・文章の profile・補足文の組に名前を付けた設定です。`--generator <id>` で切り替えます。 |

出力の形を選ぶ設定は、次の3つです。

| 種類 | 設定する場所 | 選ぶもの | その実行だけ変える方法 |
| --- | --- | --- | --- |
| 文章の profile | `generation.prompt_profile`、または generator の `prompt_profile` | context の構成と言語（既定 `default-ja`、英語は `default-en`） | `--profile <名前>` |
| AI 接続 profile | `generation.genai_profile`、または generator の `genai_profile` | AI の接続先・モデル・認証（この CLI の `genai_profiles` に定義） | `--generator <id>` で別の generator を選ぶ |
| ノートのテンプレート | `sources.<id>.notes.template` | 代理ノートの Frontmatter と本文の枠（既定 `tkn-obsidian-v1`） | なし |

### 1.4. 全体像

長方形は処理、円筒形はデータ、六角形は外部の AI サービスを表します。
破線は、`--context` を指定したときだけ使う経路です。

```mermaid
flowchart LR
    book[("Excel ブック<br/>（原本）")]
    export["export<br/>書き出す"]
    exported[("書き出した Markdown<br/>type: ExcelExport")]
    pull["pull<br/>Excel の更新を取り込む"]
    note[("代理ノート<br/>type: Excel")]
    push["push<br/>Frontmatter を反映する"]
    ai{{"生成 AI<br/>GenAI Bridge 経由"}}

    book --> export --> exported
    book --> pull --> note
    note -->|Frontmatter の編集| push
    push -->|文書プロパティだけを更新| book
    export -.->|シート画像・抽出文字| ai
    pull -.->|シート画像・抽出文字| ai
```

AI の呼び出しは、画像対応モデルへの接続を共通化するライブラリ [GenAI Bridge](https://github.com/tuckn/tkn_genai_bridge)（`tkn_genai_bridge`）を通して行います。
接続先・モデル・認証は、GenAI Bridge の共有設定ではなく、この CLI の設定ファイルの `genai_profiles` で管理します（「[AI 接続を準備する](#23-ai-接続を準備する--context-を使う場合)」）。

## 2. セットアップ

### 2.1. 前提

使う機能によって、必要な環境が異なります。

| 使う機能 | 必要なもの |
| --- | --- |
| AI を使わない書き出し・同期 | Python 3.11 以降、[uv](https://docs.astral.sh/uv/) |
| `--context`（AI による説明の生成） | 上記に加えて、Windows、デスクトップ版 Microsoft Excel、GenAI Bridge で設定した画像対応の AI 接続先 |
| `--cover sheet`（シート画像のカバー） | 上記の Python・uv に加えて、Windows、デスクトップ版 Microsoft Excel |

`--context` と `--cover sheet` 以外の処理は、ブックのファイルを直接読み取るため、Excel を起動しません。
動作確認は Windows で行っています。
Windows 以外での動作は未検証です。

### 2.2. インストール

ターミナルでリポジトリのフォルダへ移動し、CLI をインストールします。
依存ライブラリの GenAI Bridge は、インストール時に GitHub から取得します。

```shell
cd "C:\path\to\tkn_excel_note"
uv tool install .
# 更新時は uv tool install . --reinstall
tkn-excel-note --version
```

コマンド名に続けてバージョン番号が表示されれば、インストールは完了です。
コマンドとオプションの一覧は `tkn-excel-note --help`、各コマンドの詳細は `tkn-excel-note export --help` のように確認できます。

### 2.3. AI 接続を準備する（概要またはシートの説明を付ける場合）

AI を使わない場合、この手順は不要です。

`--context` は、この CLI の `config.yaml` の `genai_profiles` に定義した接続先を使います。
GenAI Bridge の共有設定は読み込みません。
既定の接続先 `codex-default` は、ログイン済みの Codex CLI を使います。
`tkn-excel-note config init` で専用設定を作成し、`genai_profiles` のモデルや実行ファイルを設定します。
設定項目は、[設定リファレンス](docs/reference/configuration.md#ai-生成の設定)を参照してください。
GitHub Copilot を使う場合は Copilot CLI 1.0.105 以降が必要です。
接続先には、画像入力に対応するモデルを指定します。

接続先の切り替え方法と、このツール側の設定は「[AI によるシート説明とブック要約](docs/guides/sheet-content.md#準備)」で説明しています。

## 3. 1つのブックを Markdown にする

`export` は、設定ファイルを用意せずに使えます。
Excel で編集中のブックは、先に保存してから実行します。
保存されていない編集は読み取りません。

### 3.1. 最初の書き出し

まず AI を使わずに書き出し、出力を確認します。

```shell
tkn-excel-note export "C:\path\to\book.xlsx"
```

ブックと同じフォルダに `book.xlsx.md` が作成されます。
出力のファイル名は、拡張子を含む元のファイル名に `.md` を付けたものです。

完了すると、標準出力に1行ごとの `key=value` で結果が表示されます。
`status=success` と `exported=1` が表示されれば、書き出しは成功しています。
作成した Markdown には、次の内容が入ります。

- Frontmatter：タイトル・作成者・最終更新者（`lastModifiedBy`）などの文書プロパティ、元ファイルのパス、元ファイルの内容のハッシュ値（`sourceSnapshotSha256`）、生成日時。
- タイトルの下に、AI の説明がなく文字の抽出だけであることを示す1行（`No AI descriptions: …`）。`--context` で書き出した場合は置きません。
- Workbook Map：シートごとの使用範囲、図形や画像を含む範囲、値のあるセル数、テーブル・図形・画像・グラフの数。
- Extracted Text：セル位置付きの保存値、数式、読み取れる図形の文字、コメント。数式は再計算しません。
  - 結合セルは `B2:C2: 移行手順` のように範囲で示します。字下げやタブを残し、画像・グラフの範囲と、両端の分かる線のつながりも示します。
  - 取り消し線の文字は `~~…~~`、赤の文字は `{color:RRGGBB}…{/color}`、黄色の塗りのセル・図形の文字は `==…==` で示します（セルの一部だけの書式と、図形の中の文字も示します）。ほかの色には、印を付けません。
  - 赤以外の文字の色も示す場合は `--all-colors` を、印を付けない場合は `--no-marks` を指定します。
  - Excel のテーブルは、Excel の行番号と列の記号を付けた Markdown の表にします。
  - スレッド形式のコメントは、書いた人・日時（UTC）・返信・解決済みか（`[resolved]`）を示します。
  - 形式の詳細は「[ノートの形式](docs/reference/note-format.md)」を参照してください。

出力先を指定する場合は `--output` を使います。

```shell
tkn-excel-note export "C:\path\to\book.xlsx" --output "C:\path\to\notes\book.md"
```

ファイル名を既定の `<ファイル名>.md` のまま、別のフォルダに出す場合は `--output-dir` を使います。
次の例では `C:\path\to\notes\book.xlsx.md` が作成されます。
フォルダがなければ作成します（`--dry-run` では作成しません）。
`--output` と `--output-dir` は同時に指定できません。

```shell
tkn-excel-note export "C:\path\to\book.xlsx" --output-dir "C:\path\to\notes"
```

### 3.2. AI による説明を付ける

`--context` を付けると、シートを画像化して AI で解析し、シート説明とブック要約を Markdown に追加します。
図形や矢印で描いたフロー図など、セルの値だけでは意味が分からないシートで役立ちます。

> [!IMPORTANT]
> `--context` は、選択したシートの画像・抽出した文字・配置の情報を、設定した AI 接続先へ送信します。
> `export` では、最初の実行で「選択したシート数 + 1」回（シートごとに1回とブック要約に1回）AI を呼び出し、接続先によっては費用や利用枠を消費します。
> 書き出し直すときは、内容の変わっていないシートの説明を再利用し、AI を呼びません（「[書き出し直す](#36-書き出し直す)」）。
> 送信先と費用の扱いを確認してから実行してください。

最初は `--dry-run` で、入力・設定・出力先を検証します。
`--dry-run` は Excel の起動、AI の呼び出し、ファイルの保存を行いません。

```shell
tkn-excel-note export "C:\path\to\book.xlsx" --context --dry-run
tkn-excel-note export "C:\path\to\book.xlsx" --context
```

画像化には、デスクトップ版 Excel を裏で起動します。
ブックの一時コピーを開いて描画するため、元のブックや作業中の Excel は変更しません。
Excel は画面に映らない専用のデスクトップで起動するため、Excel のウィンドウと PDF 出力の進捗ウィンドウ（「Publishing...」など）は画面に表示されません（「[画像化中の進捗ウィンドウ](docs/guides/sheet-content.md#画像化中の進捗ウィンドウ)」）。
画像と抽出の根拠データは、Markdown と同じフォルダの `img/` に保存されます。
Markdown を移動・共有するときは、`img/` も一緒に扱ってください。

既定では、表示中のすべてのワークシートを解析します。
データの行が50行以上ある表は、AI の入力を減らすため、見出しと最初の10行・最後の3行を画像とセルで送り、残りの行を列ごとの要約にします。取り消し線やコメントなど、要約では失われる内容のある行は、文字で送ります（「[長いデータの表を要約する](docs/guides/sheet-content.md#長いデータの表を要約する)」）。
1シートの画像が24枚、またはセルが10,000件を超える場合は、さらに短くします。
それでも上限を超えるシートと、オブジェクトが10,000件を超えるシートは、対象を切り詰めずにそのシートだけを飛ばし、残りのシートの解析を続けます。
100 MiB を超えるブックは、Excel で開かずに画像なしで解析します。
上限は設定で変更できます（「[設定リファレンス](docs/reference/configuration.md#ai-生成の設定)」）。

生成した説明には AI の解釈が含まれます。
小さな文字や矢印の接続先は誤読される場合があるため、重要な箇所は元のシートと見比べてください。

### 3.3. 対象シートと出力言語を選ぶ

`--sheet` で解析するシートを名前で指定できます。
繰り返し指定でき、非表示のシートも名前を指定すれば解析します。
シート名は `workbook list-sheets` で確認できます。

```shell
tkn-excel-note workbook list-sheets --workbook "C:\path\to\book.xlsx"
tkn-excel-note export "C:\path\to\book.xlsx" --context --sheet "手順" --sheet "判定表"
```

`--profile` で、説明の構成と言語を選びます。
既定は日本語の `default-ja` で、英語にする場合は `default-en` を指定します。

```shell
tkn-excel-note export "C:\path\to\book.xlsx" --context --profile default-en
```

### 3.4. 補足文を添える

ブックの背景や社内用語など、シートから読み取れない情報を補足文として AI に渡せます。
`--reference` で文章を直接、`--reference-file` で UTF-8 のファイルを指定します。
どちらも繰り返し指定でき、併用もできます。

```shell
tkn-excel-note export "C:\path\to\book.xlsx" --context --reference "移行方式の比較検討メモです。" --reference-file "C:\path\to\background.md"
```

AI には、Excel の記載を優先し、補足文だけにある事実をブックの記載として書かないよう指示します。
補足文は、シート説明とブック要約の両方に渡します。
よく使う補足文は、設定ファイルの generator に保存できます（「[名前付き generator と補足文](docs/reference/configuration.md#名前付き-generator-と補足文)」）。

### 3.5. フォルダをまとめて書き出す

フォルダを指定すると、サブフォルダを含むすべての `.xlsx` / `.xlsm` を書き出します。
各ブックの隣に `<ファイル名>.md` を作成します。
Excel の一時ファイル（`~$` で始まるファイル）は対象外です。

```shell
tkn-excel-note export "C:\path\to\workbooks" --dry-run
tkn-excel-note export "C:\path\to\workbooks"
```

フォルダを指定した場合、`--output` は使えません。
ブックの隣に書けない場合（共有フォルダで、ほかの人が編集中など）は、`--output-dir` で出力先のフォルダを指定します。
入力フォルダからの相対パスを保ち、`<出力先>\<サブフォルダ>\<ファイル名>.md` に作成します。
`img/` も、出力先の各 Markdown の隣に作成します。

```shell
tkn-excel-note export "C:\path\to\workbooks" --output-dir "C:\path\to\notes" --dry-run
tkn-excel-note export "C:\path\to\workbooks" --output-dir "C:\path\to\notes"
```

一部のブックで失敗しても、ほかのブックの出力は保存し、失敗したブックを結果の `results` に `export-error` として報告します。

### 3.6. 書き出し直す

既存の Markdown は、既定では上書きしません。
同じ出力先に書き出し直す場合は `--force` を指定します。

```shell
tkn-excel-note export "C:\path\to\book.xlsx" --context --force
```

置き換えは、そのブックのすべての生成が成功した後に行います。
生成に失敗した場合や、処理中にブックか Markdown が変更された場合は、既存の Markdown を残します。
`--force` で置き換えても、以前の `img/` の画像は削除しません。
出力先にある代理ノート（`type: Excel`）は、`--force` を付けても置き換えません。

`--context` で作った説明は、シートごとに保存し、次の書き出しで再利用します。
`--force` は、出力の上書きを許すだけで、説明を作り直すかどうかには関係しません。

- 内容と生成条件（文章の profile、AI の接続先・モデル、補足文、画像化の設定）が同じシートは、Excel での画像化も AI の呼び出しもしません（結果は `cached`）。条件は `pull` の再利用と同じです（「[source 同期での更新と再利用](docs/guides/sheet-content.md#source-同期での更新と再利用)」）。
- 再利用の判定に、ブックのパスやファイル名は使いません。文書プロパティや表示の位置だけが違う別の版のブックでも、内容が同じシートは再利用します。
- 説明は、シートが1枚成功するたびに保存します。途中のシートで失敗した場合は、同じコマンドを再実行すると、成功したシートを再利用して、残りのシートから続けます。出力の Markdown は、すべての生成が成功するまで書きません。
- 一時的な失敗（手元の入出力や通信の失敗、AI の答えが不完全だった場合）は、間を空けて2回まで自動でやり直します（「[失敗した呼び出しのやり直し](docs/reference/configuration.md#失敗した呼び出しのやり直し)」）。

| オプション | 動作 |
| --- | --- |
| （なし） | 保存済みの説明があれば使い、作った説明は保存します。 |
| `--regenerate` | 保存済みの説明を使わずに作り直し、保存済みの説明を新しいもので置き換えます。 |
| `--no-cache` | 保存済みの説明を使わず、作った説明も保存しません。 |
| `--cache-dir <フォルダ>` | 説明を保存するフォルダを変えます。 |

説明は、既定で `~/.cache/excel_note/export/` に保存します。
保存するものには、シートの画像、抽出した文字、AI の説明が含まれます。
ブックの内容を出力先のほかに残したくない場合は、`--cache-dir` で案件のフォルダの中などを指定するか、`--no-cache` を使ってください。
保存場所は、自分だけが書き込めるフォルダにしてください。
30日使わなかった説明は、次の `export --context` のときに削除します。削除するのは、このツールが保存した説明だけです。

再利用した説明の画像は、前回と同じ `img/` のフォルダに置きます。
そのフォルダのファイルが書き換えられていた場合は、上書きせずにエラーで止まります。フォルダを削除するか、`--regenerate` で作り直してください。

### 3.7. 大きなブックを分けて書き出す

シートや表が多く、1つの Markdown が AI のエージェントや人が一度に読める量を超える場合は、`--layout split` で分けて書き出します。

```shell
tkn-excel-note export "C:\path\to\book.xlsx" --layout split
```

Markdown は目次になり、同じ場所のフォルダ `<ファイル名>.d`（`book.xlsx.d`）に、シートごとのファイルを作成します。

```text
book.xlsx.md                 目次：Workbook Map、ブック要約、シートの一覧
book.xlsx.d/
  sheets/01_<シート名>.md    シートごと：AI の説明、Extracted Text
  tables/<テーブル名>.jsonl  大きい表の全行（1行が1つの JSON）
  drawings.jsonl             全シートの図形・画像・グラフ・グループ・コネクタ（ある場合）
  changes.md                 取り消し線・赤の文字・黄色の塗り・コメントの一覧
  img/                       出典画像（--context を付けた場合）
  manifest.json              このコマンドが作成したファイルの一覧
```

- 目次のシートの一覧から、読むシートと表を選べます。一覧には、シートごとの文字数、表の名前と行数、取り消し線・色・コメントの件数を示します。
- データが30行または8,000字を超える Excel のテーブルは、シートのファイルに載せず、`tables/` の JSONL に全行を書き出します。キーは列名で、`_row` が Excel の行番号です。
- `--force` で書き出し直すと、目次と、前回このコマンドが書いたままのファイル（`manifest.json` に記録した内容のハッシュ値で確かめます）だけを置き換えます。フォルダに置いたほかのファイルは変更しません。書き出した後に手で変更したファイルがある場合と、`manifest.json` のないフォルダの場合は、書き込まずに `export-error` にします。

書き出した Markdown（`type: ExcelExport`）は、`push` で Excel へ反映する対象になりません。
Frontmatter の編集を Excel に反映したい場合は、次の同期を使います。

### 3.8. 概要を読んで、詳しく見るブックを選ぶ

1冊なら、次のコマンドでタイトルの下に「概要」を付けます。目的、各シートの役割、本文に名前がある資料、版の手がかりを読めます。セル番地付きの抽出結果はその下に続きます。

```shell
tkn-excel-note export "C:\path\to\example.xlsx" --mode overview
tkn-excel-note export "C:\path\to\books" --mode overview --output-dir "C:\path\to\notes"
```

フォルダを渡すと、各ノートへのリンク、目的、更新者、処理結果をまとめた `excel-overview.md` を出力先の直下に作ります。`--layout split` では、各ブックの概要を目次のノートに置きます。`--dry-run` で書き込み前に予定を確認できます。

AI には、ファイル名、タイトル・件名・キーワード・コメント、表示中のシート名・件数・抽出した文字、指定した補足文を送ります。非表示シートの名前や内容は既定ではAIへ送りません。長いテーブルは先頭5行と末尾3行を送ります。図形・画像・グラフがある表示中のワークシートだけに縮小図を添えます。対象がなければ Excel は起動しません。1ページに収まらないシートは左上の範囲を写し、画像化できなかったシートは文字で説明します。文書プロパティの作成者・最終更新者は AI に送らず、最終更新者と更新日時はツールがノートに記入します。

同じノートを更新するときは `--force` を付けます。保存した概要があれば再利用します。`--regenerate` は概要を作り直し、`--no-cache` は保存と再利用を止めます。`--cache-dir` で保存場所を変えられます。同じブックに詳しい説明を付けたノート（`--mode full`）がある場合は、概要で上書きせず、一覧に `kept` と表示します。出力先にあるのが別のブックの詳しいノートの場合は、置き換えずにそのブックをエラーにします。

一覧 `excel-overview.md` は、書き出し直すたびに表だけを新しくします。表の前後に書いたメモ（読むブックの印など）は残ります。

## 4. フォルダを継続的に同期する

同期では、設定ファイルに登録した source ごとに、ブックと代理ノートを対応付けて管理します。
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

### 4.1. 設定ファイルを作る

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

ほかの設定キーと、設定ファイルの優先順位は「[設定リファレンス](docs/reference/configuration.md)」を参照してください。

### 4.2. 最初の取り込み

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
項目の並び、日時の表記、各項目の意味は「[ノートの形式](docs/reference/note-format.md)」を参照してください。

結果は画面に表示され、処理ごとのレポートが `~/.tkn/excel_note/state/runs/<run-id>/` に保存されます。
作成されたノートは `created` と表示されます。
状態の意味は「[実行結果の読み方](#6-実行結果の読み方)」を参照してください。

AI の説明も生成する場合は、`--context` を付けます。
送信する情報と呼び出し回数は「[AI による説明を付ける](#32-ai-による説明を付ける)」と同じです。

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

### 4.3. Excel の更新を取り込む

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

### 4.4. Frontmatter の変更を Excel に反映する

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
どちらの値を採用するかを指定して解決する方法は、「[競合の判定と解決](docs/reference/synchronization.md#競合の判定と解決)」を参照してください。

### 4.5. カード表示用の画像（cover）を作る

`pull` は、Frontmatter の `cover` に、ブックの画像へのリンクを設定します。
Obsidian Bases のカードビューで、この画像をサムネイルとして表示できます。

cover 用の画像は既定で `notes.dir/thumbnails/` に WebP（可逆圧縮）で保存します。
`cover.image` の設定でサイズ・形式・品質・可逆圧縮を変更できます（[設定リファレンス](docs/reference/configuration.md#画像ファイルの形式)）。
既存の自動管理の cover は次回の `pull` で更新し、旧画像と手動指定の cover は保持します。

既定では、Excel が保存時に埋め込んだサムネイル画像を使います。
サムネイルがないブックや、特定の範囲を表示したい場合は、シートの指定範囲を画像化できます。
この画像化は Excel を使いますが、AI は使いません。
Excel の進捗ウィンドウは画面に表示されません（「[画像化中の進捗ウィンドウ](docs/guides/sheet-content.md#画像化中の進捗ウィンドウ)」）。

```shell
tkn-excel-note pull --source library --cover sheet --cover-range "A1:Q50"
```

一度成功した条件はブックごとに記録され、次回からはオプションを省略しても同じ条件で更新します。
手動で設定した `cover` は上書きしません。
設定方法とカードビューの例は、「[代理ノートの管理](docs/guides/catalog-operations.md)」を参照してください。

### 4.6. 失敗した後に再実行する

一部のブックで失敗しても、ほかのブックの処理結果は残ります。
原因を解消した後、同じコマンドを再実行してください。
`pull --context` と `export --context` は、完了したシートの説明を再利用して、残りから続けます。

ブックを移動・名前変更した場合や、元のブックを削除した場合の扱いは、「[同期の仕様](docs/reference/synchronization.md#名前変更と移動)」と「[元ブックがない代理ノートを削除する](docs/guides/catalog-operations.md#元ブックがない代理ノートを削除する)」を参照してください。
通常の同期で、ブックや代理ノートを削除することはありません。

## 5. コマンド一覧

| 目的 | コマンド | 詳細 |
| --- | --- | --- |
| ブックまたはフォルダを Markdown に書き出す | `export <ファイルまたはフォルダ> [--mode text/overview/full]`（`--context` は full） | [1つのブックを Markdown にする](#3-1つのブックを-markdown-にする) |
| 設定ファイルを作成・確認する | `config init` / `config list` | [設定リファレンス](docs/reference/configuration.md) |
| Excel の更新を代理ノートへ取り込む | `pull (--source <id> または --all-sources) [--context]` | [最初の取り込み](#42-最初の取り込み) |
| Frontmatter の編集を Excel へ反映する | `push --source <id> [--note <ノート>]` | [Frontmatter の変更を Excel に反映する](#44-frontmatter-の変更を-excel-に反映する) |
| 同期の状況を確認する（変更なし） | `status --source <id>` | [同期の仕様](docs/reference/synchronization.md#状態と次の操作) |
| 保存済みブックのシート名を一覧する | `workbook list-sheets --workbook <パス>` | [対象シートと出力言語を選ぶ](#33-対象シートと出力言語を選ぶ) |
| ブックに移動を追跡するための固定 ID を付ける | `adopt --source <id>` | [名前変更と移動](docs/reference/synchronization.md#名前変更と移動) |
| 元ブックがない代理ノートを削除する | `delete-notes --source <id> --note <ノート>` | [代理ノートの管理](docs/guides/catalog-operations.md#元ブックがない代理ノートを削除する) |

書き込みを伴うコマンド（`export`、`pull`、`push`、`adopt`、`delete-notes`）は、`--dry-run` で変更予定だけを確認できます。
次のオプションは、サブコマンドより前に指定します。

| オプション | 動作 |
| --- | --- |
| `--config <パス>` | 指定した設定ファイルを、ほかの設定ファイルより優先して読み込みます。 |
| `-v` / `--verbose` | 比較した値や変更予定の方向などの詳細を表示します。 |
| `-q` / `--quiet` | 情報ログを表示しません。 |
| `--no-color` | ログを色なしで表示します。 |
| `--report-dir <パス>` | 実行レポートの保存先を変更します。 |

## 6. 実行結果の読み方

コマンドの結果は、標準出力に1行ごとの `key=value` で表示します。
入れ子のキーは `.`、配列の要素は `[0]` のような番号でつなぎます。
空の配列・mapping は `[]` / `{}`、真偽値は `true` / `false`、未設定値は `null` と表示します。
文字列は引用符で囲みません。
Windows パスは省略や二重エスケープをせずに表示し、制御文字だけをエスケープします。
進捗・警告・診断は、常に標準エラーへ出力します。

`--json` を付けると、標準出力を1つの JSON document に切り替えます。
変更のない対象や skip した対象の詳細は件数にまとめ、省略した場合は `detailsHint` に確認方法を示します。
失敗した対象と要確認の対象は `results` に残り、パスと理由を別の項目で確認できます。
`--full-output` を付けると、どちらの形式でも全対象の詳細を表示します。
`--json` と `--full-output` は、コマンドの前後のどちらにも、多段のサブコマンドの途中にも指定できます。
`--quiet` / `--verbose` が変えるのはログの量だけです。
端末・パイプ・リダイレクトのどれに出力しても、結果の形式は変わりません。

```shell
tkn-excel-note pull --source library --dry-run
tkn-excel-note --json pull --source library --dry-run
tkn-excel-note pull --source library --dry-run --full-output --json
```

`.xls` を変換する PowerShell スクリプト（「[旧 `.xls` を変換する](docs/guides/catalog-operations.md#旧-xls-を変換する)」）では、同じ切り替えに `-Json` / `-FullOutput` / `-Quiet` を使います。
出力の項目と形式の詳細は「[CLI 出力契約](docs/reference/cli-output.md)」を参照してください。
スクリプトから利用する場合は、標準出力の JSON と終了コードで結果を判定できます。

| 終了コード | 意味 |
| --- | --- |
| `0` | 成功しました。`rename-required` などの確認が必要な状態が残る場合もあるため、結果 JSON の `statusCounts` も確認します。 |
| `1` | 一部またはすべての対象で、読み取り・生成・書き込みに失敗しました。 |
| `2` | 未解決の競合があります。コマンドの引数に誤りがある場合も `2` になります。 |
| `3` | 設定ファイルや対象の指定に誤りがあります。 |

`status` と、`--dry-run` を付けない同期コマンドは、実行レポートを `~/.tkn/excel_note/state/runs/<run-id>/` に保存します。
ファイルごとの結果は `actions.csv`、項目ごとの比較は `differences.csv` で確認できます。
`export` はレポートを保存しません。
状態の一覧と対応方法は「[状態と次の操作](docs/reference/synchronization.md#状態と次の操作)」を参照してください。

## 7. 保存場所

| 保存場所 | 内容 | 失った場合の影響 |
| --- | --- | --- |
| `~/.tkn/excel_note/config.yaml` | 設定ファイル | 入力フォルダと保存先の指定を作り直す必要があります。 |
| `notes.dir`（source ごと） | 代理ノートと、その `img/`・`thumbnails/` の画像 | 手書きの本文と生成済みの説明を失います。ブックからは復元できません。 |
| `~/.tkn/excel_note/state/sync-state.json` | 同期記録 | 既存の差分が競合として扱われることがあります。 |
| `~/.tkn/excel_note/state/backups/` | `push` などで書き換える前のブック、削除前のノート | 過去の状態に戻せなくなります。 |
| `~/.tkn/excel_note/state/context/` | 説明の再利用・保護の記録と AI の使用量 | 説明を再利用できなくなります。手直しの有無を確認できないため、既存の説明の置き換えが止まる場合があります。 |
| `~/.tkn/excel_note/state/runs/` | 実行レポート | 過去の実行を調べられなくなります。 |
| 出力先の `excel-overview.md` | 概要モードでフォルダを書き出したときの一覧 | 同じフォルダを書き出すと作り直します。 |
| `~/.tkn/excel_note/state/export/usage/` | 概要とシート説明の AI 使用量 | 使用量の記録を失います。書き出し結果には影響しません。 |
| `~/.cache/excel_note/export/`（`--cache-dir` で変更可） | 概要の AI の答えと、full の説明（シートの画像、抽出した文字、AI の出力） | 次の概要・シート説明の書き出しで作り直します。書き出し済みの Markdown には影響しません。 |

別の PC へ移す場合は、ブック、代理ノートと画像、`~/.tkn/excel_note/` を一緒に移します。
ノートとレポート、`export --context` で保存した説明には、元ファイルのパスや抽出した本文が含まれます。
公開するリポジトリなどに含めないよう注意してください。

## 8. 対応範囲と制限

- 入力は `.xlsx` と `.xlsm` です。旧形式の `.xls` は、同梱のスクリプトで変換してから使います（「[旧 `.xls` を変換する](docs/guides/catalog-operations.md#旧-xls-を変換する)」）。
- 保存済みの内容だけを読み取ります。Excel で開いたまま保存していない編集は対象外です。
- 数式は再計算せず、保存されている値を使います。
- チャートシートなど、ワークシート以外のシートは内容を抽出せず、未対応として記録します。
- Excel へ書き戻せるのは、[Frontmatter の変更を Excel に反映する](#44-frontmatter-の変更を-excel-に反映する)で示した文書プロパティだけです。
- デジタル署名付きのブックへの書き込みは拒否します。
- AI の説明は解釈を含みます。`contextStatus: current` は、説明と Excel の対応を示すもので、内容の正確さを保証しません。
- Windows で長いパスが有効でない場合（`LongPathsEnabled` が 1 でない、Windows の既定）、`export` が作るファイルのパスは 259 字までです。超える場合は、書き出す前に、作ろうとした最も長いパスと字数を示してエラーにします（`--dry-run` でも確かめます）。`--layout split` のシートごとのファイルや、`--context` の `img/` の画像は、ノートより深い場所に作るため、先に上限に達します。数えるのは、指定したパスの字数です。実際の場所が深いフォルダでも、ドライブ文字やジャンクションなどの短いパスから指定すれば書き出せます。

## 9. 更新

リポジトリを更新した後は、CLI を再インストールします。

```shell
cd "C:\path\to\tkn_excel_note"
uv tool install . --reinstall
tkn-excel-note --version
```

バージョンごとの変更内容と必要な対応は [CHANGELOG.md](CHANGELOG.md) を参照してください。
以前の形式（`type: excel` など）の代理ノートを現在の形式へ移す方法は、「[既存代理ノートのYAMLだけを移行する](docs/reference/note-format.md#既存代理ノートのyamlだけを移行する)」で説明しています。

## 10. 開発と検証

開発用の依存関係をインストールし、テストと静的検査を実行します。

```shell
uv sync --locked
uv run pytest
uv run ruff check .
uv run mypy src
uv build
```

シート画像を使う機能の実機テストは、Windows とデスクトップ版 Excel がある環境で、環境変数を設定したときだけ実行されます。
テストは架空データのブックを作成し、非表示の専用 Excel インスタンスで描画します。

```powershell
$env:TKN_EXCEL_NOTE_NATIVE_TESTS = '1'
uv run pytest tests/test_sheet_cover_native.py
Remove-Item Env:TKN_EXCEL_NOTE_NATIVE_TESTS
```

コードの変更をインストール済みの CLI へすぐに反映する場合は、`uv tool install -e . --reinstall` で編集可能モードでインストールします。
依存関係、パッケージのメタデータ、同梱リソースを変更した場合は、再インストールが必要です。
テストと設定例には、架空のデータだけを使います。

Python パッケージ名は `excel_catalog_pipeline` です。
主な実装の入口は次のとおりです。

| ファイル | 担当 |
| --- | --- |
| [cli.py](src/excel_catalog_pipeline/cli.py) | コマンドと引数の定義 |
| [export.py](src/excel_catalog_pipeline/export.py) | `export` の書き出し |
| [export_layout.py](src/excel_catalog_pipeline/export_layout.py) | `export` の本文と、分けて書き出すファイルの組み立て |
| [adapters/sheet_text.py](src/excel_catalog_pipeline/adapters/sheet_text.py) | Extracted Text の抽出（`export` と `pull` で共通） |
| [pipeline.py](src/excel_catalog_pipeline/pipeline.py) | `pull` / `push` などの同期処理 |
| [ai_pull.py](src/excel_catalog_pipeline/ai_pull.py) | 同期と AI 生成の統合 |
| [context.py](src/excel_catalog_pipeline/context.py) | シートの画像化と説明の生成 |
| [note_profiles/](src/excel_catalog_pipeline/note_profiles/tkn-obsidian-v1/template.md) | 代理ノートのテンプレート |
| [context_profiles/](src/excel_catalog_pipeline/context_profiles/) | 文章の profile（プロンプト・出力スキーマ・テンプレート） |

## 11. 関連ドキュメント

| 文書 | 読む目的 |
| --- | --- |
| [AI によるシート説明とブック要約](docs/guides/sheet-content.md) | AI 接続の準備、説明の再利用と保護、独自の文章 profile の作成 |
| [多数のブックに AI の説明を付ける](docs/guides/bulk-context.md) | 一括実行の前に決める設定、進め方、止まったときの対処、処理に手間のかかるブックの形 |
| [代理ノートの管理](docs/guides/catalog-operations.md) | cover 画像の設定、元ブックがないノートの削除、`.xls` の変換 |
| [設定リファレンス](docs/reference/configuration.md) | すべての設定キー、既定値、設定ファイルの優先順位 |
| [同期の仕様](docs/reference/synchronization.md) | 項目の対応、競合の解決、名前変更、状態と終了コード、レポート |
| [ノートの形式](docs/reference/note-format.md) | Frontmatter の項目、本文の構成、Workbook Map の各列の意味 |
| [AI エージェント用の Skill](skills/use-excel-notes/SKILL.md) | Claude Code・Codex などの AI エージェントが、このコマンドでブックを読む・書き出す・説明を付ける手順（[説明](skills/use-excel-notes/README.md)） |
| [変更履歴](CHANGELOG.md) | バージョンごとの変更点 |
| [ライセンス](LICENSE) | 利用許諾 |
