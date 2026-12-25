# Tkn Excel Note — Excel ブックの内容を、検索や AI への質問に使える Markdown ノートにする

Excel ブック（`.xlsx` / `.xlsm`）について AI エージェントに質問したり、ブックを Markdown ノートにするよう頼んだりできます。
セルの値や数式のほか、図形・矢印・テキストボックスで描いたシートも、画像として AI に読ませて文章で説明できます。
できたノートは Frontmatter 付きの Markdown なので、Obsidian や全文検索、RAG（検索結果を生成 AI の入力に使う仕組み）からも使えます。

このリポジトリは、次の2つの組です。

- Skill `use-excel-notes`：Claude Code・Codex などの AI エージェントが従う手順です。
- CLI `tkn-excel-note`：ブックを読み、ノートを書くコマンドです。AI エージェントが Skill の手順に従って動かします。

初めて使う場合は、「[できること](#1-できること)」を読んで用途に合うかを確かめてから、「[導入と更新](#4-導入と更新)」へ進んでください。
導入が済んだら、「[Skill の使い方](#2-skill-の使い方)」を読めば頼めます。
「[CLI の説明](#3-cli-の説明)」と、「[対応範囲と制限](#5-対応範囲と制限)」以降は、必要になったときに参照する内容です。

## 1. できること

| 頼めること | 得られるもの | CLI が AI を呼ぶ回数（1冊・初回） | 時間の目安 |
| --- | --- | --- | --- |
| ブックの内容について質問する | セルの値、AI の説明、推測を分けた答え | 0回。図や配置の意味が要るときは、そのシートごとに1回とブック要約に1回 | 下の行のうち、答えに要る処理の時間 |
| ブックを Markdown にする | セル位置付きの値・数式・図形の文字・コメントのノート | 0回 | 文字の読み取りと書き込みにかかる時間 |
| 何冊もあるブックから、読むものを選ぶ | 1冊ごとの概要と、一覧 `excel-overview.md` | 1回 | 1冊30〜80秒（2〜13シートの3冊での実測） |
| 図・配置・色の意味まで説明する | シートごとの説明と、ブック全体の要約 | 対象シートごとに1回とブック要約に1回 | 13シートの例で約430秒。設計書の利用例では1冊800〜2,500秒 |
| 決まったフォルダのブックを、ノートで管理し続ける | ブックごとの代理ノート。変更のないシートの説明は再利用 | 0回。説明も付けるときは上の行と同じ | 上の行と同じ |

回数は、失敗したときのやり直しを除きます。保存した説明をすべて再利用できれば0回です。
時間は、AI の接続先とモデル、シートの数、図のあるシートの数で変わります。

### 1.1. 得られる結果の例

次は、手順書をシート上の図形で描いたブックについて質問した例です。
内容は架空です。

```text
あなた：
「移行手順.xlsx」で、切り替えの日はいつ？ 検証に失敗したらどうする？

AI エージェント：
切り替えの日は 2026-10-07 です。
- セルの値：「手順」シートの D2。2026-09-30 が取り消され、赤字で 2026-10-07 と書かれています。
  切り替えの時刻は、B4 に「未確定」とあります。

検証に失敗したら、切り替えに進まず、事前準備へ戻ります。
- AI の説明：「手順」シートの説明（2026-10-01 に生成。今のブックに対応）。
```

答えの元になるノートは、次のような Markdown です。
Frontmatter と本文の一部を省略しています。

```markdown
---
type: ExcelExport
schemaVersion: "3.0"
title: 移行手順
author: Example User
sourceFileName: 移行手順.xlsx
sourceModified: "2026-09-30T18:20:00+09:00"
generatedAt: "2026-10-01T03:00:00.123456+00:00"
contextStatus: current
---

# 移行手順

## Workbook Map

| Sheet | ID | State | Stored range | Content range | Range with drawings | Populated cells | Tables | Shapes | ...
| --- | --- | --- | --- | --- | --- | ---: | ---: | ---: | ...
| 手順 | 1 | visible | A1:H40 | B2:G38 | B2:L42 | 52 | 0 | 14 | ...

## ブック要約

旧ファイルサーバーから新ストレージへ移行する手順と、切り戻しの判断基準をまとめたブックです。

## シート

### 手順

#### シート要約

移行作業を、事前準備・データ複製・切り替え・確認の4段階に分けたフロー図です。
複製の検証に失敗した場合は、切り替えに進まず事前準備へ戻る矢印が描かれています。

#### Extracted Text

- B2:C2: 移行手順 | D2: ~~2026-09-30~~ {color:FF0000}2026-10-07{/color}
- B4: ==未確定：切り替えの時刻==
- Shape at C5: データ複製（差分同期を2回実施）
- Connector: データ複製（差分同期を2回実施） → 検証
```

「Workbook Map」はシートごとの範囲と図形などの数の表、「Extracted Text」は AI を使わずに抽出した文字です。
「ブック要約」と「シート要約」は、AI の説明を付けたときだけ入ります。
記号の意味と全項目は「[ノートの形式](docs/reference/note-format.md)」にあります。

### 1.2. 対象範囲と、頼む前に知っておくこと

> [!IMPORTANT]
> シートの説明や概要を作ると、シートの画像、抽出した文字、文書プロパティの一部などを、設定した AI の接続先へ送ります。接続先によっては、費用や利用枠を消費します。
> 質問に答えるときは、AI エージェント自身もノートの本文を読みます。その内容は、使っている AI エージェントのサービスにも渡ります。
> 社外に出せないブックを扱う前に、両方の送信先を確かめてください。

- 元のブックは書き換えません。例外は、ノートで直した文書プロパティをブックへ反映するよう頼んだときと、ブックに固定 ID を付けるよう頼んだときです。どちらも、先に変更予定が示され、書き換える前にブックの控えを取ります。
- セルの値・書式・数式の編集と、Excel ファイルの新規作成は対象外です。
- 読むのは、保存済みの内容です。Excel で開いたまま保存していない編集は読みません。数式は再計算せず、保存されている値を使います。
- 非表示のシートは、シート名を指定して頼んだときだけ読みます。
- AI の説明は解釈を含みます。小さな文字や矢印の接続先は読み違えることがあるため、重要な箇所は元のシートと見比べてください。

ほかの制限は「[対応範囲と制限](#5-対応範囲と制限)」にあります。

### 1.3. 用語と全体像

| 用語 | 意味 |
| --- | --- |
| 代理ノート | 登録したフォルダのブックに、1冊に1つずつ対応する Markdown ノートです。ブックが新しくなると、差分を取り込んで更新します。 |
| source | ブックのフォルダと、代理ノートの保存先の組です。設定ファイルに名前（source ID）を付けて登録します。 |
| 書き出し | source に登録していないブックを、独立した Markdown にすることです。更新は、もう一度書き出して行います。 |
| シート説明・ブック要約 | シートの画像と文字から、AI が書いた文章です。CLI のオプションや設定では context と呼びます。 |

次の図は、ブックがノートになり、答えに使われるまでのデータの流れです。
長方形は処理、円筒形はデータ、六角形は AI を表します。
破線は、図や配置の意味が要るときだけ通る経路です。

```mermaid
flowchart LR
    book[("Excel ブック（原本）")]
    pull["pull：代理ノートを作る・更新する"]
    export["export：書き出す"]
    note[("代理ノート")]
    exported[("書き出した Markdown")]
    vision{{"画像を読む AI"}}
    agent{{"AI エージェント"}}
    answer[("答え")]

    book -->|source の中| pull --> note
    book -->|source の外| export --> exported
    pull <-.->|画像・文字と説明| vision
    export <-.->|画像・文字と説明| vision
    note --> agent
    exported --> agent
    agent --> answer
```

どちらの経路でも、Excel ブックが原本です。

## 2. Skill の使い方

### 2.1. 頼み方

コマンドを覚える必要はありません。AI エージェントに、日常の言葉で頼みます。

| したいこと | 依頼文の例 |
| --- | --- |
| 内容について質問する | 「`C:\path\to\移行手順.xlsx` で、切り替えの判断基準は何？」 |
| 登録したフォルダのブックを探す | 「ストレージの比較をまとめた Excel はどれ？ 結論も教えて」 |
| 数値を集計する | 「`売上.xlsx` の月別シートから、四半期ごとの合計を出して」 |
| Markdown にする | 「`C:\path\to\books` のブックを Markdown にして、`C:\path\to\notes` に置いて」 |
| 読むブックを選ぶ | 「`C:\path\to\books` のブックの概要を作って、移行に関係するものを選んで」 |
| 図の意味を説明する | 「`構成図.xlsx` の『全体構成』シートの図を説明して」 |
| 文書プロパティを直す | 「代理ノートで直したタイトルとキーワードを、ブックに反映して」 |

頼むときに、次のことを伝えると、確認の往復が減ります。

- ブックのパスか名前。登録したフォルダのブックなら、内容の手がかりだけでも探せます。
- 見てほしいシートの名前。非表示のシートは、名前を伝えたときだけ読みます。
- Markdown の置き場所。伝えなければ、AI エージェントが作業ファイルの置き場所を選びます。
- ブックから読み取れない背景や社内用語。説明を作る AI に、補足文として渡せます。

### 2.2. 頼んだ後に起きること

次の順に進みます。
「担当」が CLI の工程は、AI の判断を挟まずに処理します。

| 順序 | 起きること | 担当 | あなたが確かめること |
| --- | --- | --- | --- |
| 1 | 設定を読み、ブックが登録したフォルダの中か外かを見分けます。 | AI エージェントと CLI | 候補のブックが複数あれば、どれかを答えます。 |
| 2 | 中なら、ブックより古い代理ノートを更新します。ノートがなければ作ります。外なら、Markdown に書き出します。どちらも AI は使いません。 | CLI | なし |
| 3 | 表示中のシートだけを対象に、質問に関わる部分を読みます。 | AI エージェント | なし |
| 4 | 図・配置・色の意味が要るのに説明がない、または古いときは、シートを画像にして AI に説明を書かせます。 | CLI と画像を読む AI | ブックの全シートか複数のブックが対象なら、対象と見込みの時間を見て、進めてよいかを答えます。 |
| 5 | 数値はセルの値から計算し、出典を分けて答えます。 | AI エージェント | AI の説明や推測に基づく部分は、重要なら元のシートと見比べます。 |

次の処理は、頼んだときだけ行います。
`push`・`adopt`・`delete-notes` では、AI エージェントが先に変更予定を示します。

| 処理 | 変わるもの |
| --- | --- |
| 文書プロパティの反映（`push`） | ブックのタイトル・件名・作成者・キーワード・分類・コメントです。頼めば、ブックの名前の変更・移動もできます。 |
| 固定 ID の付与（`adopt`） | ブックに、移動や名前変更を追跡するための ID を書き込みます。 |
| 不要なノートの削除（`delete-notes`） | 元のブックがなくなった代理ノートを、控えを取ってから消します。ブックは消しません。 |
| 説明の作り直し | 手直しした説明や、保存済みの説明を、新しいもので置き換えます。 |

途中で失敗しても、完了したシートの説明は残ります。
原因を直してからもう一度頼むと、残りのシートから続けます。
AI エージェントと CLI の細かいやり取りは、[Skill の説明](skills/use-excel-notes/README.md)の図で確かめられます。

### 2.3. 設定で変えられること

設定ファイル `~/.tkn/excel_note/config.yaml` で、次のことを変えられます。
自分で書き換えても、「説明の言語を英語にして」のように AI エージェントに頼んでもかまいません。

| 変えたいこと | 設定項目 | 既定値 | 変わる工程と影響 |
| --- | --- | --- | --- |
| 管理するブックのフォルダ | `sources.<id>.workbooks.dir` | なし（必須） | 工程1で「登録したフォルダの中」と見分ける範囲が変わります。 |
| サブフォルダも管理するか | `sources.<id>.workbooks.recursive` | `false` | `true` にすると、サブフォルダのブックも工程2の対象にし、同じフォルダ構成でノートを作ります。 |
| 代理ノートの保存先 | `sources.<id>.notes.dir` | なし（必須） | 工程2でノートを書く場所です。Obsidian の Vault の中も指定できます。 |
| キーワードと分類の書き方 | `sources.<id>.notes.frontmatter_term_format` | `obsidian-link` | 工程2で、`[[...]]` のリンクにするか、`plain` で通常の文字列にするかが変わります。 |
| 代理ノートに入れる文字の量 | `sync.max_extracted_text_chars` | `12000` | 工程2で、1シートあたりの文字数の上限になります。超えた分は末尾を省きます。書き出しには適用しません。 |
| 説明を書く AI の接続先 | `generation.generators.<id>.genai_profile` | `codex-default` | 工程4の送信先が変わります。接続先やモデルを変えると、次に説明を付けるときに作り直します。 |
| 説明の構成と言語 | `generation.generators.<id>.prompt_profile` | `default-ja` | 工程4の文章が変わります。英語は `default-en` です。変えると、次に説明を付けるときに作り直します。 |
| いつも渡す補足文 | `generation.generators.<id>.reference.text` | なし | 工程4で、背景や用語として AI に渡します。変えると、次に説明を付けるときに作り直します。 |
| 1シートの画像の枚数の上限 | `generation.limits.max_images` | `24` | 工程4で、超えるシートは表を要約するか、写す範囲を広げて減らします。それでも超えれば、そのシートを飛ばします。 |
| カード表示用の画像の作り方 | `cover.mode` | `auto` | 工程2で作る `cover` 画像です。`sheet` にすると、シートの範囲を Excel で画像にします。 |

今の値は、AI エージェントに「Excel ノートの設定を見せて」と頼むか、`tkn-excel-note config list` で確かめられます。
ほかの項目と、型・許容値・優先順位は「[設定リファレンス](docs/reference/configuration.md)」にあります。

### 2.4. 代理ノートを読む・書き足す

代理ノートは、Obsidian などで直接開いて使えます。

- 自分の文章は、ツールが管理する範囲（`<!-- excel-catalog:begin ... -->` から `<!-- excel-catalog:end ... -->` まで）の外に書きます。外の文章と、自分で足した Frontmatter の項目は、更新しても残ります。
- 範囲の中のシート説明を手直しすると、次の説明の生成は、上書きせずに止まります。作り直すときは、置き換えてよいことを伝えて頼みます。
- Frontmatter の `title`・`subject`・`author`・`keywords`・`categories`・`comments` は、直した後に頼めば、ブックの文書プロパティに反映できます。ブックとノートの両方で同じ項目を変えていた場合は、反映せずに競合として知らせます。
- `cover` の画像は、Obsidian Bases のカード表示に使えます。

AI の説明が今のブックに対応しているかは、Frontmatter の `contextStatus` で分かります。

| `contextStatus` | 意味 | すること |
| --- | --- | --- |
| `not-generated` | 説明をまだ作っていません。 | 要るときに、説明を付けるよう頼みます。 |
| `current` | すべてのシートの説明が、保存済みのブックに対応しています。内容の正しさを保証するものではありません。 | なし |
| `partial` | 説明のないシートがあります。 | 要るシートがあれば、名前を伝えて頼みます。 |
| `stale` | 説明を作った後に、ブックの内容が変わりました。 | 説明を更新するよう頼みます。変わったシートだけを作り直します。 |
| `unverified` | 手直しなどがあり、ブックとの対応を確かめられません。 | 元のシートと見比べます。 |

同期の手順は「[フォルダを継続的に同期する](docs/guides/sync.md)」、カード表示は「[代理ノートの管理](docs/guides/catalog-operations.md)」にあります。

### 2.5. 定期的に動かす

CLI は、起動したときに一度だけ処理します。フォルダを監視し続ける機能はありません。
代理ノートをいつも新しくしておきたい場合は、Windows のタスク スケジューラなどから次のコマンドを動かします。
登録したすべての source を、AI を使わずに更新します。判断が要らないため、AI エージェントを通しません。

```shell
tkn-excel-note pull --all-sources
```

失敗を知らせる機能はありません。
次のどちらかで確かめてください。

- 終了コード：`0` 以外なら、失敗・競合・設定の誤りがあります（「[実行結果の読み方](#34-実行結果の読み方)」）。
- 実行レポート：`~/.tkn/excel_note/state/runs/<run-id>/` の `summary.json` で、エラーと競合の件数を確かめます。

> [!NOTE]
> 同期の記録にはロックがありません。同じ時刻に、別の `pull` や `push` を動かさないでください。

`--context` を付けると説明も更新しますが、変わったシートの分だけ AI を呼びます。
数百冊に説明を付ける場合は、先に「[多数のブックに AI の説明を付ける](docs/guides/bulk-context.md)」を読んでください。

## 3. CLI の説明

### 3.1. CLI の役割

Skill の中で、CLI `tkn-excel-note` は次の処理を受け持ちます。

- ブックのファイルを直接読み、値・数式・図形の文字・コメントを抽出する。Excel は起動しません。
- シートを画像にして AI に送り、説明を受け取る。このときだけ、デスクトップ版 Excel を画面に出さずに起動します。
- ノートを書き、ブックとノートの対応と、再利用する説明を記録する。

AI の呼び出しには、接続を共通化するライブラリ [GenAI Bridge](https://github.com/tuckn/tkn_genai_bridge) を使います。

次のような場合は、Skill を通さずに直接動かします。

| 場面 | コマンドの例 |
| --- | --- |
| 今の設定を確かめる | `tkn-excel-note config list` |
| ブックとノートの差を、何も変えずに調べる | `tkn-excel-note status --source library` |
| 定期的に代理ノートを更新する | `tkn-excel-note pull --all-sources` |

### 3.2. 直接動かす

`export` は、設定ファイルがなくても使えます。
次のコマンドは、AI を使わずに、ブックと同じフォルダに `book.xlsx.md` を作ります。

```shell
tkn-excel-note export "C:\path\to\book.xlsx" --dry-run
tkn-excel-note export "C:\path\to\book.xlsx"
```

`--dry-run` は、入力・設定・出力先を確かめるだけです。Excel の起動、AI の呼び出し、ファイルの保存は行いません。
`status=success` と `exported=1` が表示されれば、成功です。
既にある Markdown は上書きしません。置き換えるときは `--force` を付けます。

`pull` は、設定ファイルに登録した source の代理ノートを作り、更新します（「[最初の設定](#43-最初の設定)」）。

```shell
tkn-excel-note pull --source library --dry-run
tkn-excel-note pull --source library
```

どちらも、`--context` を付けると AI の説明を加えます。
送信する情報と費用の条件は、「[対象範囲と、頼む前に知っておくこと](#12-対象範囲と頼む前に知っておくこと)」と同じです。

### 3.3. コマンド一覧

| 目的 | コマンド | 詳細 |
| --- | --- | --- |
| ブックやフォルダを Markdown に書き出す | `export <ファイルまたはフォルダ> [--mode text/overview/full]`（`--context` は full と同じ） | [ブックを Markdown に書き出す](docs/guides/export.md) |
| ブックの更新を代理ノートへ取り込む | `pull (--source <id> または --all-sources) [--context]` | [フォルダを継続的に同期する](docs/guides/sync.md#最初の取り込み) |
| Frontmatter の編集をブックへ反映する | `push --source <id> [--note <ノート>]` | [Frontmatter の変更を Excel に反映する](docs/guides/sync.md#frontmatter-の変更を-excel-に反映する) |
| 同期の状況を確認する（変更なし） | `status --source <id>` | [状態と次の操作](docs/reference/synchronization.md#状態と次の操作) |
| ブックのシート名を一覧する（変更なし） | `workbook list-sheets --workbook <パス>` | [対象シートと出力言語を選ぶ](docs/guides/export.md#対象シートと出力言語を選ぶ) |
| 設定ファイルを作る・有効な設定を見る | `config init` / `config list` | [設定リファレンス](docs/reference/configuration.md) |
| ブックに固定 ID を付ける | `adopt --source <id>` | [名前変更と移動](docs/reference/synchronization.md#名前変更と移動) |
| 元のブックがない代理ノートを削除する | `delete-notes --source <id> --note <ノート>` | [代理ノートの管理](docs/guides/catalog-operations.md#元ブックがない代理ノートを削除する) |

`export`・`pull`・`push`・`adopt`・`delete-notes` は、`--dry-run` で変更予定だけを確認できます。
各コマンドのすべてのオプションは、`tkn-excel-note export --help` のように確認します。
次のオプションは、サブコマンドより前に指定します。

| オプション | 動作 |
| --- | --- |
| `--config <パス>` | 指定した設定ファイルを、ほかの設定ファイルより優先して読み込みます。 |
| `--report-dir <パス>` | 実行レポートの保存先を変更します。 |
| `--no-color` | ログを色なしで表示します。 |

### 3.4. 実行結果の読み方

結果は標準出力に、1行ごとの `key=value` で表示します。進捗と警告は標準エラーへ出します。
次のオプションは、サブコマンドの前後どちらにも指定できます。短い形の `-v` と `-q` は、サブコマンドより前だけです。

| オプション | 動作 |
| --- | --- |
| `--json` | 結果を1つの JSON にします。スクリプトや AI エージェントから使うときに指定します。 |
| `--full-output` | 変更のなかった対象も、省略せずに表示します。 |
| `-v` / `--verbose`、`-q` / `--quiet` | ログの量だけを変えます。結果は変わりません。 |

| 終了コード | 意味 | 次の操作 |
| --- | --- | --- |
| `0` | 成功しました。 | `rename-required` など、確認が必要な状態が残る場合があります。結果の `statusCounts` を確かめます。 |
| `1` | 一部またはすべての対象で、読み取り・生成・書き込みに失敗しました。 | `results` の `message` で原因を確かめ、直してから同じコマンドを実行します。成功した対象は残っています。 |
| `2` | 未解決の競合があるか、引数に誤りがあります。 | 競合は「[競合の判定と解決](docs/reference/synchronization.md#競合の判定と解決)」に従って解決します。 |
| `3` | 設定ファイルや対象の指定に誤りがあります。 | `message` が示す設定ファイルや引数を直します。 |

`status` と、`--dry-run` を付けない同期コマンドは、`~/.tkn/excel_note/state/runs/<run-id>/` に実行レポートを保存します。`export` は保存しません。
出力の全項目は「[CLI 出力契約](docs/reference/cli-output.md)」、状態の一覧とレポートの読み方は「[同期の仕様](docs/reference/synchronization.md#実行結果の読み方)」にあります。

### 3.5. 設定ファイルの場所と優先順位

設定は次の順に読み、後に読んだ値を優先します。

1. 組み込みの既定値。
2. ユーザー共通の `~/.tkn/excel_note/config.yaml`。
3. コマンドを実行したフォルダの `.tkn/excel_note/config.yaml`。
4. `--config` で指定したファイル。

`sources` は、後のファイルに書くと全体を置き換えます。
すべての設定項目と既定値は「[設定リファレンス](docs/reference/configuration.md)」にあります。

## 4. 導入と更新

### 4.1. 動作環境

| 使う機能 | 必要なもの |
| --- | --- |
| 抽出した文字での質問、書き出し、代理ノートの管理 | Python 3.11 以降、[uv](https://docs.astral.sh/uv/)、Git、Skill を読み込める AI エージェント |
| シート説明（`--context`） | 上記に加えて、Windows、デスクトップ版 Microsoft Excel、画像対応の AI の接続先 |
| 概要（`--mode overview`） | 上記の1行目に加えて、AI の接続先。Windows とデスクトップ版 Excel があれば、図のあるシートの縮小図も使います。 |
| シート画像の cover（`cover.mode: sheet`） | 上記の1行目に加えて、Windows、デスクトップ版 Microsoft Excel |

動作確認は Windows で行っています。Windows 以外での動作は未検証です。

既定の AI の接続先は、ログイン済みの Codex CLI です。
Claude Code、GitHub Copilot、Antigravity、Ollama、Azure OpenAI にも変えられます（「[AI 接続の準備](docs/guides/sheet-content.md#準備)」）。

### 4.2. Skill と CLI を入れる

まず、CLI を GitHub からインストールします。
`tkn-excel-note` コマンドが、uv が管理する専用の環境に入ります。

```shell
uv tool install git+https://github.com/tuckn/tkn_excel_note
```

バージョンを確かめます。
`tkn-excel-note 6.1.1` のように表示されれば、CLI の導入は完了です。

```shell
tkn-excel-note --version
```

次に、Skill のフォルダ `skills/use-excel-notes` を、使う AI エージェントの Skill の置き場所へ写します。
次は、PowerShell で Claude Code に入れる例です。一時フォルダにリポジトリを取得し、Skill だけを写します。

```powershell
git clone --depth 1 https://github.com/tuckn/tkn_excel_note "$env:TEMP\tkn_excel_note"
New-Item -ItemType Directory -Force "$HOME\.claude\skills\use-excel-notes"
Copy-Item "$env:TEMP\tkn_excel_note\skills\use-excel-notes\SKILL.md" "$HOME\.claude\skills\use-excel-notes\"
```

Codex では、写し先を `$HOME\.codex\skills\use-excel-notes` に替えます。
写した後は、AI エージェントの新しい会話を始めてください。

AI エージェントに導入を頼むこともできます。
次の依頼では、CLI が uv の環境に、Skill が AI エージェントの Skill の置き場所に入ります。

```text
https://github.com/tuckn/tkn_excel_note の README の「導入と更新」に従って、
CLI tkn-excel-note と Skill use-excel-notes を入れて。設定ファイルはまだ作らないで。
```

### 4.3. 最初の設定

ブックを指定して質問する・書き出すだけなら、設定ファイルは要りません。
決まったフォルダのブックを代理ノートで管理する場合と、AI の接続先を変える場合に作ります。

```shell
tkn-excel-note config init
```

`~/.tkn/excel_note/config.yaml` ができます。内容の異なるファイルが既にある場合は、置き換えずにエラーになります。
ひな形にある見本の source `personal-excel` を、自分のフォルダに書き換えます。
次は `sources` の部分だけの例で、ほかの項目はそのまま残します。

```yaml
sources:
  library:
    workbooks:
      dir: 'C:\path\to\workbooks'
      recursive: true
    notes:
      dir: 'C:\path\to\notes'
      frontmatter_term_format: plain
```

`library` は、自分で決める source ID です。`workbooks.dir` にブックのフォルダ、`notes.dir` にノートの保存先を書きます。
Windows のパスは、例のようにシングルクォートで囲みます。

AI の接続先を変える場合は、同じファイルの `generation.generators.my-codex-def.genai_profile` を、`claude-default`・`copilot-default`・`antigravity-default` などに替えます。

編集したら、設定が読めることを確かめます。
`config.sources.library.workbooks.dir` などに、書いた値が表示されれば完了です。

```shell
tkn-excel-note config list
```

### 4.4. 使えることを確かめる

保存済みのブックを1つ選び、AI エージェントに次のように頼みます。

```text
「C:\path\to\book.xlsx」には何が書いてある？ シートごとに教えて。
```

シートの名前とセル位置を添えた答えが返れば、Skill と CLI が動いています。
CLI が使えないという答えなら `tkn-excel-note --version` を、Skill が使われていないようなら `SKILL.md` を写した場所を確かめてください。

source を登録した場合は、続けて「登録した Excel のフォルダの代理ノートを作って」と頼みます。
`notes.dir` に `<ブックのファイル名>.md` ができれば完了です。

### 4.5. 更新する

CLI と Skill は、一緒に更新します。片方だけが新しいと、手順とコマンドが合わなくなることがあるためです。
Skill が求める CLI の版は、`SKILL.md` の Frontmatter の `requires-cli-tkn-excel-note` にあり、合わないときは AI エージェントが知らせます。

```shell
uv tool install --reinstall git+https://github.com/tuckn/tkn_excel_note
tkn-excel-note --version
```

続けて、「[Skill と CLI を入れる](#42-skill-と-cli-を入れる)」と同じ方法で、新しい `SKILL.md` を写します。一時フォルダに前に取得したリポジトリが残っている場合は、先に `git -C "$env:TEMP\tkn_excel_note" pull` で新しくします。
この方法で入るのは、GitHub の既定ブランチに公開されている内容です。

バージョンごとの変更と必要な対応は [CHANGELOG.md](CHANGELOG.md) にあります。
以前の形式（`type: excel` など）の代理ノートは、「[既存代理ノートのYAMLだけを移行する](docs/reference/note-format.md#既存代理ノートのyamlだけを移行する)」の方法で今の形式にできます。

## 5. 対応範囲と制限

- 入力は `.xlsx` と `.xlsm` です。旧形式の `.xls` は、同梱のスクリプトで変換してから使います（「[旧 `.xls` を変換する](docs/guides/catalog-operations.md#旧-xls-を変換する)」）。
- グラフシートなど、ワークシート以外のシートは内容を抽出せず、未対応として記録します。
- ブックへ書き戻せるのは、「[Frontmatter の変更を Excel に反映する](docs/guides/sync.md#frontmatter-の変更を-excel-に反映する)」で示した文書プロパティだけです。セルや図形の内容は、Markdown から書き戻せません。
- デジタル署名付きのブックへの書き込みは拒否します。
- 長いデータの表は、AI に説明させるときに途中の行を要約します。画像・セル・オブジェクトの数が上限を超えるシートは、説明を作らずに飛ばします（「[AI による説明を付ける](docs/guides/export.md#ai-による説明を付ける)」）。
- Windows で長いパスが有効でない場合（Windows の既定）、`export` が作るファイルのパスは 259 字までです。超える場合は、書き出す前にエラーにします（「[長いパスの制限](docs/guides/export.md#長いパスの制限)」）。

## 6. 保存場所

| 保存場所 | 内容 | 失った場合の影響 |
| --- | --- | --- |
| `~/.tkn/excel_note/config.yaml` | 設定ファイル | 入力フォルダと保存先の指定を作り直す必要があります。 |
| `notes.dir`（source ごと） | 代理ノートと、その `img/`・`thumbnails/` の画像 | 手書きの本文と生成済みの説明を失います。ブックからは復元できません。 |
| `~/.tkn/excel_note/state/sync-state.json` | ブックとノートの対応と、前回一致した値（同期記録） | 既存の差分が競合として扱われることがあります。 |
| `~/.tkn/excel_note/state/backups/` | 書き換える前のブック、削除する前のノート | 過去の状態に戻せなくなります。 |
| `~/.tkn/excel_note/state/context/` | 説明の再利用・保護の記録と AI の使用量 | 説明を再利用できなくなります。手直しの有無を確認できないため、既存の説明の置き換えが止まる場合があります。 |
| `~/.tkn/excel_note/state/runs/` | 実行レポート | 過去の実行を調べられなくなります。 |
| `~/.tkn/excel_note/state/export/usage/` | 書き出しでの AI の使用量 | 使用量の記録を失います。書き出しの結果には影響しません。 |
| `~/.cache/excel_note/export/`（`--cache-dir` で変更可） | 書き出しで再利用する概要と説明（シートの画像、抽出した文字、AI の出力） | 次に書き出すときに作り直すため、時間と費用がかかります。書き出し済みの Markdown には影響しません。 |

書き出した Markdown、`img/`、`excel-overview.md` は、指定した出力先にできます。
Markdown を移動・共有するときは、`img/` も一緒に扱ってください。

別の PC へ移す場合は、ブック、代理ノートと画像、`~/.tkn/excel_note/` を一緒に移します。
ノートとレポート、保存した説明には、元ファイルのパスや抽出した本文が含まれます。
公開するリポジトリなどに含めないよう注意してください。

## 7. 開発と検証

リポジトリのフォルダで、開発用の依存関係をインストールし、テストと静的検査を実行します。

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

作業中のコードをインストール済みの CLI へ反映する場合は、`uv tool install -e . --reinstall` で編集可能モードでインストールします。
依存関係、パッケージのメタデータ、同梱リソースを変更した場合は、再インストールが必要です。
テストと設定例には、架空のデータだけを使います。

README と `docs/guides/` のコマンド例、上の「[設定で変えられること](#23-設定で変えられること)」の項目名と既定値、文書間のリンクは、`tests/test_docs.py` が実装と照らして確かめます。
CLI の版を上げるときは、同じ変更で `SKILL.md` の `requires-cli-tkn-excel-note` の範囲も直します。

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

## 8. 関連ドキュメント

| 文書 | 読む目的 |
| --- | --- |
| [Skill の説明](skills/use-excel-notes/README.md) | AI エージェントと CLI のやり取りの図、依存するものと、ないときの動き |
| [Skill の手順](skills/use-excel-notes/SKILL.md) | AI エージェントが従う手順の正本 |
| [ブックを Markdown に書き出す](docs/guides/export.md) | `export` の出力先、対象シート、補足文、概要、書き出し直し、大きなブックの分割 |
| [フォルダを継続的に同期する](docs/guides/sync.md) | `pull` と `push` の手順、cover 画像、失敗した後の再実行 |
| [AI によるシート説明とブック要約](docs/guides/sheet-content.md) | AI 接続の準備、送信する情報、説明の再利用と保護、独自の文章 profile の作成 |
| [多数のブックに AI の説明を付ける](docs/guides/bulk-context.md) | 一括実行の前に決める設定、進め方、止まったときの対処、処理に手間のかかるブックの形 |
| [代理ノートの管理](docs/guides/catalog-operations.md) | cover 画像の設定、元ブックがないノートの削除、`.xls` の変換 |
| [設定リファレンス](docs/reference/configuration.md) | すべての設定キー、既定値、設定ファイルの優先順位 |
| [同期の仕様](docs/reference/synchronization.md) | 項目の対応、競合の解決、名前変更、状態と終了コード、レポート |
| [ノートの形式](docs/reference/note-format.md) | Frontmatter の項目、本文の構成、Workbook Map の各列の意味 |
| [CLI 出力契約](docs/reference/cli-output.md) | 標準出力・標準エラー・終了コード・JSON の項目 |
| [変更履歴](CHANGELOG.md) | バージョンごとの変更点 |
| [ライセンス](LICENSE) | 利用許諾 |
