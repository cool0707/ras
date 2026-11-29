---
title: デバッグ
description: VS Code でブレークポイント・ステップ実行。実際の Excel か Excel 互換レイヤーに対して動かす仕組みと、debugger 文。
---

VS Code 拡張を入れた状態で `.ras` ファイルにブレークポイントを置き、F5（または「RAS: デバッグを開始」）で実行します。ステップ実行、変数・ウォッチ式の確認、例外での停止が使えます。

仕組みは VBA のデバッグではありません。プログラムを JavaScript に変換して VS Code 同梱のランタイムで動かし、Excel の操作だけを Excel に対して行います（仕様 §14.10）。

- **Windows:** 拡張に同梱の `ras_com.node` を通じて、実際の Excel に対して操作します。対象のブック（`ras.toml` の `workbook`）が Excel で開かれていればそこに接続し、開かれていなければ開きます。
- **Mac・Linux や Excel の無い Windows:** [Excel 互換レイヤー](run.md#excel-互換レイヤー) でブックを読み込んで、そのセルを読み書きします。プログラムが変更したブックは、終了時に `build/debug/workbooks/` に保存します（元のブックは書き換えません）。Windows でも設定 `ras.debug.excel` を `standIn` にするとこの方法で実行できます。ブレークポイントで止まるたびに、そのときのシートをパネルに表示し、前回から変わったセルを強調します（設定 `ras.debug.sheetView`）。
- プログラムが Excel の応答を待っている間に Excel がダイアログ（手書き VBA の実行時エラー・コンパイル エラー・`MsgBox`、Excel 自身の確認）を出すと、その内容を VS Code に通知し、ダイアログを前面に出します。`launch.json` の `"dialogs": "dismiss"` を指定すると、キャンセルに相当するボタンで自動的に閉じます（仕様 §14.10.6）。
- 実行できるのは引数なしの関数とトップレベルの文、およびユーザーフォームです。ブック・シートの `@on` のイベントハンドラや UDF のように Excel から呼ばれる関数は起動できません。Excel を使わない実行では、プログラムの操作（セルの書き込み、シートの切り替え、保存など）で起きるイベントのハンドラが呼ばれ、ステップ実行できます。
- ユーザーフォームは VS Code のパネルに表示され、クリックや入力でフォームのイベント（`Click`・`Change`・`Exit` など）が起き、そのハンドラをステップ実行できます。フォームの見た目はブラウザーでの近似で、キー入力・マウスのイベントは起きません（対応範囲は仕様 §14.10.7）。
- VBA ビルドの最適化（一括転送・インライン展開など）は通らないため、実行タイミングや速度は実機と異なります。`long` / `currency` / `decimal` の精度、未対応の VBA 標準関数など、実機との違いは仕様 §14.10.5 にまとめています。

関数の上の CodeLens「▶ Excelで実行 | デバッグ実行」から、その関数を直接起動することもできます。「Excelで実行」はブックへ同期してから Excel 本体でマクロとして実行し（Windows のみ）、「デバッグ実行」はデバッグ実行をその関数で開始します。`launch.json` で関数を固定することもできます。

```json
{ "type": "ras", "request": "launch", "name": "RAS: rebuildReport", "entry": "Report.rebuildReport" }
```

## debugger 文

ソースに `debugger;` を書くと、デバッグ実行がその行で止まります。VBA には何も出力しません（仕様 §14.10.9）。

```typescript
export function inspect() {
    const last = Sheet1.lastRow();
    debugger;                        // ここで止まる
    debug.print(last);
}
```

[プレイグラウンド](playground.md) では、ブラウザの開発者ツール（F12）の「ソース」で `ras://project/…` の `.ras` ファイルにブレークポイントを置いてデバッグできます（仕様 §14.10.10）。

`launch.json` の項目・デバッグ関係の設定・テストの生成など、VS Code での操作の詳細は [VS Code 拡張](vscode.md#デバッグ) にあります。
