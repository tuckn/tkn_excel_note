# use-excel-notes — Excelブックを、tkn-excel-note を通して使う

Excelブックの内容を問いに使う・Markdownにする・説明を付けるときに、AIエージェントがCLI `tkn-excel-note` を使う手順のSkill。
設定のsourceに入ったブックは代理ノートを先に読み、古ければAIを使わずに更新する。sourceの外のブックは `export` でMarkdownにする。
このファイルは、正本を読む人のための説明で、配る先へはコピーしない。
AIが従う手順の正本は [SKILL.md](SKILL.md) にある。

## 流れ

図の枠は、推論するもの（AI）、推論しないもの（CLI・アプリ。同じ入力なら同じ結果になる）、データを分ける。

```mermaid
sequenceDiagram
    actor U as 利用者
    box rgba(255, 88, 0, 0.12) 推論する
        participant A as AIエージェント
        participant L as 画像を読むAI
    end
    box rgba(128, 128, 128, 0.12) 推論しない
        participant T as tkn-excel-note
        participant X as Excel（デスクトップ版）
    end
    box rgba(0, 120, 255, 0.10) データ
        participant N as 代理ノート・書き出し
        participant W as 元のブック
    end

    U->>A: ブック「…」で、〜は？
    A->>T: config list --json で、sourceの場所を確かめる
    alt ブックがsourceの中にある
        A->>W: 更新日時を見て、ノートの sourceModified と比べる
        opt ブックの方が新しい、またはノートがない
            A->>T: pull（AIを使わない）
            T->>W: 読む
            T->>N: 管理領域を書き直す（本人の文章と手直しした説明は残す）
        end
    else sourceの外
        A->>T: export --output-dir（既定はAIを使わない）
        T->>W: 読む
        T->>N: 作業ファイルの置き場所に書き出す
    end
    A->>N: FrontmatterとWorkbook Mapを読み、hidden・veryHiddenシートを除く
    opt 図・配置・色・階層の意味が要り、シート説明がない・古い
        Note over A,U: 全シート・複数のブックなら、対象と時間を示して確かめる
        A->>T: pull --context --sheet、または export --mode full --sheet
        T->>X: シートを画像にする
        T->>L: シートの画像と内容を送る
        L-->>T: シート説明
        T->>N: シート説明を書く
    end
    opt Extracted Textの末尾が省かれている
        A->>W: 一時フォルダへ写し、openpyxlで要る範囲だけを読む
    end
    A-->>U: セルの値・AIの説明・推測を分けた答え
```

元のブックは書き換えない。
`push`・`adopt`・`delete-notes` は、利用者が頼んだときだけ、`--dry-run` の結果を示してから使う。

## 依存するもの

「ないとき」は、SKILL.mdに書いてある動きである。
書いていないものは、その手順の前で止めて、何がないかを利用者に伝える（「止めて伝える（既定）」）。

| 依存するもの | 種類・場所 | 使う処理 | ないとき |
| --- | --- | --- | --- |
| `tkn-excel-note` | CLI（このリポジトリ）。ブックとノートの場所は、このCLIの設定（`~/.tkn/excel_note/config.yaml`、作業フォルダの `.tkn/excel_note/config.yaml`）にある | 場所の確認、ノートの更新、書き出し、シート説明の作成。求める版は `SKILL.md` のFrontmatterの `metadata` の `requires-cli-tkn-excel-note` | 代理ノートの場所が指示から分かれば、既にあるノートで答え、鮮度を確かめていないことと `sourceModified` を添える。分からなければ止めて伝える。下限より古いとき、設定の誤りで止まるときも同じ。上限以上なら、使ったうえで、Skillの写しが古いかもしれないことを伝える |
| デスクトップ版のExcel | アプリ（Windows） | シートを画像にする | 既にある説明と抽出した文字だけで答え、説明が足りないことを伝える |
| 画像を読むAI | 設定の `genai_profiles` で選んだ接続先（`tkn-excel-note` が呼ぶ） | シート説明・概要を作る | 失敗したら、結果のJSONの `message` を伝える |
| Pythonのopenpyxl | ライブラリ | 省かれた範囲のセルを読む | 止めて伝える（既定） |
| 代理ノート | sourceの `notes.dir` の `<ブックのファイル名>.md` | 探す、答えの材料にする | `pull` で作る。sourceがなければ `export` で書き出す |
| 元のブック | sourceの `workbooks.dir`、または利用者が示した場所 | 鮮度を比べる、書き出す、省かれたセルを読む | 候補を示して確かめる |

CLIの版を上げたら、同じ変更で `SKILL.md` の `requires-cli-tkn-excel-note` の範囲も直す（`tests/test_skill.py` が確かめる）。

## 配り方

このフォルダは、Skillの正本である。
作者の環境では、別のリポジトリ（ハーネスの管理用）が、このフォルダを各AIエージェントのSkillの置き場所へ写して配る。
ほかの環境で使うときは、このフォルダを、使うAIエージェントのSkillの置き場所（例：`~/.claude/skills/use-excel-notes/`）へ写す。`README.md` は写さなくてよい。
