---
title: シートとブックのコード
description: objects/ のファイルに書くシート・ThisWorkbook のコードと、イベントの受け取り方（@on・on / addEventListener）、ras sheet。
---

`src/` のファイルは標準モジュールに、プロジェクト直下の `objects/` のファイルは、シートと `ThisWorkbook` のモジュール（VBE の「Microsoft Excel Objects」）になります。RAS のファイルと VBA のモジュールは一対一に対応し（仕様 §12.1.1）、ファイルがそのモジュール全体になります（仕様 §12.2）。

```typescript
// objects/Sheet1.ras（コード名 Sheet1 のシートのモジュール）
@on("Worksheet.Change")
function onChange(target: Excel.Range) {
    this.range("D1").value = target.address;      // this はこのシート（VBA の Me）
}

/** ほかのモジュールから Sheet1.clearInput() で呼べる。 */
export function clearInput() {
    this.range("A2:C100").clearContents();
}
```

- ファイル名はシートのコード名です（シートの見出しの名前ではなく、VBE のプロジェクトに表示される名前）。ブックにそのコード名のシートが無いとエラーになります。ブックのモジュールは `objects/ThisWorkbook.ras` です。
- イベントは、シートのファイルでは `@on("Worksheet.<イベント>")`、`ThisWorkbook.ras` では `@on("Workbook.<イベント>")` で受け取ります。`src/` のファイルには書けません。`Worksheet_Change` という名前の関数は書きません。
- シートの上の ActiveX コントロールのイベントは `@on("CommandButton1.Click")`、図形・フォーム コントロールは `@on("ボタン 1.Click")` です。
- VBA がドキュメントモジュールに置けないもの（`export` した変数・定数、構造体・クラス、`@udf` など）はエラーになります。共有するものは `src/` のモジュールに置いて `import` します。

## 実行時に付けるイベントハンドラ

同じ処理を多くのコントロールに付ける、条件で付け外しするときは、どのファイルからでも `対象.on("イベント", ハンドラ)` で付けます（`addEventListener` も同じ）。戻り値の `off()` で外します（[RAS_Listener](../api/errors.md)。仕様 §12.2.3）。シートのファイルでは、シートの上のコントロールに `this.CommandButton1.on("Click", ...)` とも書けます。

```typescript
// src/watch.ras
export function startWatch() {
    Sheet1.on("Change", (target) => {
        debug.print(target.address);
    });
    application.on("SheetActivate", (sh) => {
        debug.print("activate");
    });
}
```

フォームでは `this.controls.on("Change", (c) => { … })` のように、コレクションのすべてのメンバーに付けられます。図形やフォーム コントロールのボタンには `shape.on("Click", reload)` でマクロを登録します（`OnAction`）。

## シートの追加・複製・削除・名前の変更

`objects/` のファイルを直接作ったり消したりせず、`ras sheet`（VS Code では「RAS: シートを追加」など）で、ブックのシートとファイルを一緒に変えます（仕様 §14.16）。

```sh
ras sheet list                                   # シートの一覧（見出しの名前・コード名・ファイル）
ras sheet add 集計 --after Sheet1                # シートを追加し、objects/Sheet3.ras を作る
ras sheet copy Sheet1 4月                        # シートを複製し、objects/Sheet1.ras も複製する
ras sheet rename Sheet1 --name 売上 --code-name Sales   # ファイル名とソースの参照（Sheet1.…）も変える
ras sheet remove Sheet3                          # コードや参照があると理由を表示して止まる（--force で削除）
```

ブックが閉じていればブックのファイルを書き換え、Excel で開いていれば Excel を操作します（Windows のみ）。

同期（`ras sync`、`ras watch`、VS Code）と `ras pack`（VS Code でプロジェクトを作成したときを含みます）では、ブックの各シートと `ThisWorkbook` について、ファイル `objects/Sheet1.ras` / `objects/ThisWorkbook.ras` が無ければ作成します（仕様 §14.7.2。`ras.toml` の `[sync]` `sheet-files = false` で止められます）。作成されるファイルは書き方の例のコメントだけで、コードを書くまではブックのモジュールを変えません。
