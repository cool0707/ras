---
title: Excel との同期と取り込み
description: ras pack（Excel を起動せずに書き込む）・ras sync（開いているブックへ反映）・ras unpack と、手書きの VBA の取り込み。
---

## ブックに書き込む

| コマンド | 内容 |
|---|---|
| `ras pack` | Excel を起動せず、ブックの VBA プロジェクトへ直接書き込む。ブックが Excel で開かれていると書き込まない |
| `ras sync` | Excel で開いているブックへ反映する（Windows のみ）。VS Code では保存のたびに自動で、「RAS: ブックと同期」でも |
| `ras pack --via-excel` | 画面に表示しない Excel を起動し、`ras sync` と同じ方法で書き込んで保存する（Windows のみ。ブックのマクロは実行しない） |
| `ras setup` | Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にする（`ras sync` と `--via-excel` に必要。Windows のみ。`--check` で今の設定を表示） |
| `ras watch` | 変更を監視して再ビルドする（ブックが閉じていれば pack も行う） |
| `ras unpack` | ブック内の手書き VBA を `vba/` に取り出す |
| `ras build` | `build/` に `.bas` / `.cls` / `.rasmap` を出力する（手で VBE にインポートするとき） |

- ブックに RAS が生成したものではない同名のモジュールがある場合や、手書きのイベントプロシージャ（`Workbook_Open` など）と生成コードの名前が重なる場合は、書き込まずにエラーにします（前者は `--overwrite` で置き換えられます）。
- 置き換え前のブックは `build/backup/` に保存されます。
- `ras sync` は COM 経由で VBE のコードモジュールを書き換えます。`ras sync --pull` は Excel → ローカル方向で、保存されたブックのファイルから手書きの VBA を `vba/` に取り込みます（下の「手書きの VBA を `vba/` のまま管理する」）。VS Code での同期の設定とステータスバーの表示は [VS Code 拡張](vscode.md#excel-とのライブ同期windows) にあります。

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
- 取り込みを止めるには、`ras.toml` に `[sync]` `pull-unmanaged = false` を書きます（次の節）。

## VBA のまま書く

RAS に変換しにくいコードは、`vba` ブロックで VBA のまま書けます（[早見表](cheatsheet.md) の「VBA のまま書く」）。

## 手書きの VBA を `vba/` のまま管理する

`[sync]` `pull-unmanaged = false` のプロジェクトでは、手書きの VBA を RAS に変換せず、`vba/` のファイルとして持ちます（仕様 §14.7.5）。

```toml
[sync]
pull-unmanaged = false
```

- `ras unpack` / `ras sync --pull` でブックから `vba/` に取り出し、`vba/` の `.bas`（標準モジュール）と `.cls`（クラスモジュール）は `ras pack` でブックに書き戻します。シート・`ThisWorkbook` のモジュールとフォーム（`.frm`）は書き戻しません。
- どちらで変えたかは、前回の同期の内容（`build/unmanaged/`）と比べて決めます。VBE だけで変えたモジュールは `ras pack` で上書きせず、`ras sync --pull` で `vba/` に取り込みます。`vba/` だけで変えたものは `ras pack` で書き込みます。両方で変えたものはエラーになり、`--overwrite` でどちらを残すかを決めます（`ras pack --overwrite` は `vba/`、`ras sync --pull --overwrite` はブックの内容）。

RAS のコードからは、`vba:` インポートで `vba/` の標準モジュールの公開の手続き・定数・変数・列挙型を型付きで呼べます（仕様 §14.7.6）。

```ts
import { Tax, RATE } from "vba:Legacy";   // vba/Legacy.bas

export function total(price: int): double {
    return price + Tax(price, RATE);        // Legacy.Tax(price, Legacy.RATE)
}
```
