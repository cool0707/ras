---
title: AI エージェントと使う
description: AI エージェントに RAS のコードを書かせるときの手順（ras book dump → ras check → ras run / ras test → ras book diff）と資料。
---

RAS は Excel が無い環境でも `ras` だけで「書く → 動かす → 確かめる」を回せるので、AI エージェント（Claude Code など）に作業を任せやすくなっています。`ras init` は、AI エージェント向けの手引き `AGENTS.md`（作業の手順、書き方の決まり、使えないもの）をプロジェクトに作ります。

## 作業の手順

1. **ブックを知る:** `ras book dump`（シート・コード名・使用範囲・数式・名前・テーブル）、`ras book dump --sheet Sheet1 --range A1:F20`（セルの値と数式）。シートの構成やセルの内容を推測で書かせない。
2. **書く:** `src/*.ras`（ユーザーフォームは `forms/`）。構文は `ras cheatsheet` で確かめる。
3. **検査する:** `ras check`。エラーのコードは `ras explain E0301` で説明と直し方を見られる。`ras check --fix` は機械的に直せる警告を直す。`--message-format json` で JSON。Excel・VBA のメンバーは推測で書かず、`ras doc Range.find`（`--list Excel.Worksheet` でメンバーの一覧）で確かめる。
4. **動かす:** `ras run Module.func`。`debug.print` の出力、実行時エラー（番号・説明・`.ras` の位置）、変更されたセルの差分が出る。ダイアログの応答は `--msgbox vbYes --inputbox "..."`。
5. **確かめる:** `ras test`（`test/*.test.ras`）。実行結果のブックは `ras book diff 元のブック build/debug/workbooks/ブック名` で比べる。人に見せるときは `ras run ... --view` / `ras book view`（グリッド表示の HTML）。

互換レイヤーに無い機能を使っていないかは `ras check --target stand-in` で分かります。実際の Excel で確かめるときは（Windows のみ）`ras excel run Module.func` / `ras excel compile` を使います。ブックのコピーで実行し、ダイアログを読み取って閉じ、エラーの位置を `.ras` で示します。

## 資料

| 資料 | 内容 |
|---|---|
| [AGENTS.md](../../../crates/ras/templates/AGENTS.md) | `ras init` がプロジェクトに置く手引き |
| [早見表](cheatsheet.md) | TypeScript との違い・型・構文・Excel の操作・テスト・コマンド（`ras cheatsheet` でも表示。コード例はすべて `ras check` を通る） |
| [llms.txt](../../../llms.txt) | 仕様書の節の一覧（AI 向け） |
| [言語仕様](spec.md) | すべての規則 |
