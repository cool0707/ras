---
title: Excel との同期と取り込み
description: ras pack（Excel を起動せずに書き込む）・ras sync（開いているブックへ反映）・ras unpack と、手書きの VBA の取り込み。
---

## ブックに書き込む

| コマンド | 内容 |
|---|---|
| `ras pack` | Excel を起動せず、ブックの VBA プロジェクトへ直接書き込む。ブックが Excel で開かれていると書き込まない |
| `ras sync` | Excel で開いているブックへ反映する（Windows のみ）。VS Code では保存のたびに自動で、「RAS: ブックと同期」でも |
| `ras watch` | 変更を監視して再ビルドする（ブックが閉じていれば pack も行う） |
| `ras unpack` | ブック内の手書き VBA を `vba/` に取り出す |
| `ras build` | `build/` に `.bas` / `.cls` / `.rasmap` を出力する（手で VBE にインポートするとき） |

- ブックに RAS が生成したものではない同名のモジュールがある場合や、手書きのイベントプロシージャ（`Workbook_Open` など）と生成コードの名前が重なる場合は、書き込まずにエラーにします（前者は `--overwrite` で置き換えられます）。
- 置き換え前のブックは `build/backup/` に保存されます。
- `ras sync` は COM 経由で VBE のコードモジュールを書き換えます。Excel → ローカル方向の同期（`ras sync --pull`）は未実装です（[実装状況](status.md)）。VS Code での同期の設定とステータスバーの表示は [VS Code 拡張](vscode.md#excel-とのライブ同期windows) にあります。

## 既存のブックの取り込み

`ras sync`（`ras watch`、VS Code の同期）と `ras pack` は、書き込む前にブックの VBA を読み、RAS がまだ管理していない手書きのコードを RAS に変換してプロジェクトに取り込みます（仕様 §14.7.1）。

| ブックにあるもの | 取り込み先 |
|---|---|
| 標準モジュール `Module1` | `src/Module1.ras` |
| シート `Sheet1` / `ThisWorkbook` のコード | `objects/Sheet1.ras` / `objects/ThisWorkbook.ras`（`Worksheet_Change` などは `@on("Worksheet.Change")` のハンドラに、`Me` と修飾なしの `Range(...)` は `this.range(...)` に変換。`Public` のプロシージャは `export function` になり、`Sheet1.Foo` のまま呼べます） |
| VBE で作ったユーザーフォーム `frmInput` | `forms/frmInput.form.json` と `forms/frmInput.ras`（`ras form pull` と同じ） |

- 元の VBA は `vba/` に保存します。クラスモジュールは取り込みません。
- 取り込んだものは、同じ同期でブック側を RAS の生成コードに置き換えます（上書きの指定は不要です）。シート・`ThisWorkbook` のモジュールも、モジュール全体を `objects/` のファイルから生成したコードに置き換えます。
- VBA から RAS に変換できなかった行（`GoTo`・`ReDim` など）は `// TODO(VBA):` のコメントとして残ります。この行が残っているファイルについては、ブックのコードを置き換えずにそのまま残します。直して `// TODO(VBA):` の行を消すと、次の同期で置き換えます。
- 変換したコードにコンパイル エラーがあると、ほかのビルド エラーと同じく同期しません（エディタに表示されるエラーを直してください）。
- RAS が生成したモジュールに VBE でプロシージャや変数を足した場合も、次の同期（`ras pack`）で RAS に変換して、そのモジュールのファイルの末尾に取り込みます（仕様 §14.7.3）。RAS が生成したプロシージャを書き換えた・消した場合は、ドリフトとして警告します。
- 取り込みを止めるには、`ras.toml` に `[sync]` `pull-unmanaged = false` を書きます。

## VBA のまま書く

RAS に変換しにくいコードは、`vba` ブロックで VBA のまま書けます（[早見表](cheatsheet.md) の「VBA のまま書く」）。
