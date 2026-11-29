---
title: デバッグ
description: VS Code でブレークポイント・ステップ実行。実際の Excel か Excel 互換レイヤーに対して動かす仕組みと、debugger 文。
---

VS Code 拡張を入れた状態で `.ras` ファイルにブレークポイントを置き、F5（または「RAS: デバッグを開始」）で実行します。ステップ実行、変数・ウォッチ式の確認、例外での停止が使えます。

仕組みは VBA のデバッグではありません。プログラムを JavaScript に変換して VS Code 同梱のランタイムで動かし、Excel の操作だけを Excel に対して行います。

- **Windows:** 拡張に同梱の `ras_com.node` を通じて、実際の Excel に対して操作します。対象のブック（`ras.toml` の `workbook`）が Excel で開かれていればそこに接続し、開かれていなければ開きます。
- **Mac・Linux や Excel の無い Windows:** [Excel 互換レイヤー](run.md#excel-互換レイヤー) でブックを読み込んで、そのセルを読み書きします。プログラムが変更したブックは、終了時に `build/debug/workbooks/` に保存します（元のブックは書き換えません）。Windows でも設定 `ras.debug.excel` を `standIn` にするとこの方法で実行できます。ブレークポイントで止まるたびに、そのときのシートをパネルに表示し、前回から変わったセルを強調します（設定 `ras.debug.sheetView`）。
- プログラムが Excel の応答を待っている間に Excel がダイアログを出すと、その内容を VS Code に通知し、ダイアログを前面に出します。`launch.json` の `"dialogs": "dismiss"` を指定すると、キャンセルに相当するボタンで自動的に閉じます。
- 実行できるのは引数なしの関数とトップレベルの文、およびユーザーフォームです。ユーザーフォームは VS Code のパネルに表示され、クリックや入力でフォームのイベントが起き、そのハンドラをステップ実行できます。

関数の上の CodeLens「▶ Excelで実行 | デバッグ実行」から、その関数を直接起動することもできます。「Excelで実行」はブックへ同期してから Excel 本体でマクロとして実行し（Windows のみ）、「デバッグ実行」はデバッグ実行をその関数で開始します。`launch.json` で関数を固定することもできます。

```json
{ "type": "ras", "request": "launch", "name": "RAS: rebuildReport", "entry": "Report.rebuildReport" }
```

## debugger 文

ソースに `debugger;` を書くと、デバッグ実行がその行で止まります。VBA には何も出力しません。

```typescript
export function inspect() {
    const last = Sheet1.lastRow();
    debugger;                        // ここで止まる
    debug.print(last);
}
```

[プレイグラウンド](playground.md) では、ブラウザの開発者ツール（F12）の「ソース」で `ras://project/…` の `.ras` ファイルにブレークポイントを置いてデバッグできます。
