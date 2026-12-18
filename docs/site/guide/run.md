---
title: Excel なしで動かす
description: ras run で関数を Excel なしで実行し、出力・ダイアログ・実行時エラー・変更されたセルを確かめる。Excel 互換レイヤーの範囲。
---

Mac・Linux や Excel の無い Windows、CI、AI エージェントの作業では、`ras` だけで「書く → 動かす → 確かめる」を回せます。どれも Excel を起動せず、`ras.toml` の `workbook` を読み込んだ **Excel 互換レイヤー**（仕様 §14.10.8。VS Code の Excel を使わないデバッグ実行と同じもの）に対して実行し、元のブックは書き換えません。

## ras run

```sh
ras run --list                                        # 実行できる関数の一覧
ras run Report.rebuildReport                          # 実行する（モジュール名は、1 つに決まれば省ける）
ras run ask --msgbox vbYes --inputbox "2026/4"        # ダイアログの応答を、表示される順に指定する
ras run Report.rebuildReport --json                   # 結果を JSON で出力する
ras run Report.rebuildReport --view                   # 実行後のブックをグリッドで表示する HTML も作る
ras run --vba Legacy.xlsm Module1.Main                # プロジェクトなしで、ブックの VBA を変換して実行する（試験的）
```

`debug.print` の出力、表示したダイアログと応答、実行時エラー（VBA のエラー番号・説明・`.ras` の位置）に続けて、変更されたセルを表示します。変更されたブックは `build/debug/workbooks/` に保存します。

`--vba <ブック>` は、RAS のプロジェクトではなく、ブックに入っている VBA を RAS に変換して動かします（試験的。仕様 §14.10.12）。変換できなかった文は、そこに届いたときに実行時エラーになり、それまでの処理は動きます。変換の結果（動かないプロシージャ・文の一覧）は、実行の前に標準エラーに出ます。変換したプロジェクトは一時フォルダーに書きます（`--vba-dir <フォルダー>` で場所を指定できます）。元のブックは書き換えません。

```
rows 3
変更されたセル（Book.xlsx → build/debug/workbooks/Book.xlsx）:
Sheet1:
  D2	（空） → 6
  D3	（空） → 10
  D4	（空） → 4
差分 3 件（構造 0、セル 3、名前 0）
```

- 応答を指定しなかった `msgBox` は `vbOK`、`inputBox` は既定値（無ければキャンセル）で応答します。
- 引数のある関数（`@udf` も）は `ras run Calc.add --arg 3 --arg 1.5` で呼べます。戻り値と `byref` の引数の値を表示します。
- `@on` のハンドラは、利用者の操作を `--event` で与えて動かせます（`ras run --event open --event "enter:Sheet1!A2=10" --event "click:Sheet1!btnRun"`）。テストでは `simulate("enter:Sheet1!A2=10")` です。
- `application.run` で呼ぶ手書き VBA と、互換レイヤーに無い COM オブジェクトは、プロジェクトの関数・クラスで置き換えられます（`--replace-run Legacy=Mocks.legacy`、`--replace-object ADODB.Connection=Mocks.FakeConnection`）。
- 終了コードは、正常に終われば 0、実行時エラーで終われば 1、実行できなければ 2 です（仕様 §14.13）。

## Excel 互換レイヤー

Excel の代わりにブックのファイルを読み込み、そのセルを読み書きします。`ras run`・`ras test`・プレイグラウンド・VS Code の Excel を使わないデバッグ実行で同じものを使います。

- 数式は xljs と同じ GridCraft の計算エンジンで計算し、セルを書き換えると Excel の自動計算と同じく再計算します。
- セルの挿入・削除、切り取り・コピー・貼り付け、並べ替え・フィルター、書式（保存します。描画はしません）、ハイパーリンク（`Follow` で `FollowHyperlink` のハンドラも呼びます）、手動計算に対応し、プログラムの操作で起きるブック・シートのイベントは `@on` のハンドラを呼び出します。
- `Scripting.FileSystemObject`・`Scripting.Dictionary`・`VBScript.RegExp` も使えます（ほかの COM オブジェクトは作れません）。
- 手書きの VBA の呼び出し、ファイルの選択ダイアログなど、Excel そのものが必要な操作はエラーになります。`Application.OnTime` で予約したマクロは、関数が終わった後にその時刻まで待って呼びます。`CreateObject("Excel.Application")` は、同じプログラムを動かす別の Excel を起動します（この Excel のシートやセルを `Run` の引数に渡せます）。`GetObject(, "Excel.Application")` はこの Excel、`GetObject("ファイル")` はそのブック（開いていなければウィンドウを表示せずに開く）です。

使っている API が互換レイヤーにあるかは、実行する前に確かめられます。

```sh
ras check --target stand-in               # 互換レイヤーに無いメンバー（W0510）・Excel が必要な操作（W0511）・作れない COM オブジェクト（W0512）・ブックに保存されない書式（W0513）・使えない引数の値（W0514）を警告
```

`ras.toml` の `[lint]` に `stand-in = true` と書くと、常に警告します。対応するメンバーの一覧は [言語仕様](spec.md) の §14.10.8 にあります。

VBA ビルドの最適化（一括転送・インライン展開など）は通らないため、実行タイミングや速度は実機と異なります。`long` / `currency` / `decimal` の精度、未対応の VBA 標準関数など、実機との違いは §14.10.5 にまとめています。
