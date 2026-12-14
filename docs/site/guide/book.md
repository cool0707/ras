---
title: ブックを見る・比べる
description: ras book dump / diff / grep / view で、Excel なしにブックの中身を確かめ、実行の前後を比べ、全シートを検索し、シートをグリッドで表示する。
---

`ras book` のコマンドは Excel を使わずにブックのファイルを読みます。Mac・Linux・CI でも使え、AI エージェントがブックの中身を推測せずに知るのにも使えます。セルを編集するコマンド（`ras book edit`）は [ブックを編集する](book-edit.md) にあります。

| コマンド | 内容 |
|---|---|
| `ras book dump` | シート・使用範囲・数式・名前・テーブル・入力規則・条件付き書式・ハイパーリンク・図形とコントロール、セルの値をテキスト・JSON・CSV・Markdown で出力する |
| `ras book diff` | 2 つのブックのセル・構造・リンクと図形などの差分を出力する |
| `ras book grep` | 全シートのセルを検索して、見つかったセルと内容を出力する |
| `ras book view` | シートを Excel に近い見た目のグリッドで表示する HTML を作る |
| `ras book edit` | セルを Excel と同じように編集してファイルに書き込む（[ブックを編集する](book-edit.md)） |
| `ras book replay` | RAS on web で記録した編集を、ブックに順に行い直す |

## 中身を見る（ras book dump）

```sh
ras book dump Book.xlsm                                   # シートの一覧、使用範囲、数式、名前、テーブル、入力規則、条件付き書式、リンク、図形
ras book dump Book.xlsm --sheet Sheet1 --range A1:F20     # セルの値・数式（--formats で表示形式とセルの表示も）
ras book dump Book.xlsm --sheet Sheet1 --format csv       # text（既定）/ json / csv / markdown
ras book dump Book.xlsm --sheet Sheet1 --styles           # 書式（フォント・塗りつぶし・罫線）も
```

```
Book.xlsx
シート:
  1. Sheet1（コード名 Sheet1）  使用範囲 A1:C5、値のあるセル 13 個（うち数式 4 個）
     数式: C2:C4 =B2*100（同じ形の数式 3 個）
     数式: C5 =SUM(C2:C4)
名前:
  合計 = Sheet1!$C$5
```

下や右へコピーされた同じ形の数式は 1 行にまとめます。ハイパーリンク、図形とコントロール（名前・左上と右下のセル・文字。`ras book edit` の `object` や `find` に使う名前）、ウィンドウ枠の固定などの表示、アウトライン（グループ化した行と列）、ページ設定（既定と違うもの）、スレッド形式のコメント、シートの保護、外部リンク、ブックの保護も出力します（例: `オブジェクト: 図形 「正方形/長方形 1」 H2:J4 （VBA では「Rectangle 1」） 文字 "見出し"`）。大きなシートは既定で 200 行 × 50 列まで出力し、打ち切った範囲を示します（`--max-rows` / `--max-cols` / `--all`）。

`--styles` を付けると、セルの値の後に、書式（フォント・塗りつぶし・罫線）がブックの既定と違うセルを、同じ書式のセルをまとめて出力します。既定と違うところだけを出すので、書式の多いシートでも短く済みます。

```
書式（既定のフォント 游ゴシック 11 と違うもの）:
  A1:C1	bold, fill #FFFF00, border-bottom thin
  C5	color #FF0000
  E2:F4	border thin
```

`json` では `styles`（`range` と `style`）、`markdown` では「書式」の節に出します（仕様 §14.14）。

## 比べる（ras book diff）

```sh
ras book diff Book.xlsm build/debug/workbooks/Book.xlsm   # セル（値・数式・表示形式）と構造の差分
ras book diff before.xlsx after.xlsx --styles             # 書式（フォント・塗りつぶし・罫線）の差分も
```

シートの追加・削除・名前の変更と、行・列の挿入・削除（複数箇所も。推定）、ハイパーリンク・図形とコントロール・表示・アウトライン・ページ設定・コメント・シートの保護・外部リンク・ブックの保護の追加（`+`）・削除（`-`）・変更（`~`）も出力します。図形は描画の番号で対応付けるので、名前を変えた図形は「変更」になります。差分が無ければ終了コード 0、あれば 1 です（仕様 §14.14）。

`--styles` を付けると、書式の変わったセルも出力します（値のない、書式だけのセルも比べます）。

```
Sheet1:
  A1	"商品"	書式 fill #FFFF00 → #00B0F0
  C5	=SUM(C2:C4)（1000）	書式 color なし → #FF0000
```

## 検索する（ras book grep）

```sh
ras book grep りんご                        # 表示されているすべてのシートの数式・入力した値から
ras book grep "*合計" --whole               # セルの内容全体が一致するもの（* は任意の文字列、? は 1 文字）
ras book grep 1,000 --look-in values        # セルの表示から（notes でメモから）
ras book grep SUM --match-case --format json
```

```
Sheet1!A2	りんご
'売上 2026'!B2	りんごジュース
```

シートプレビューの検索（Ctrl+F）と同じ条件で検索し、見つかったセルをシートの順・行の順に出力します。`--sheet` でシートを指定し、`--hidden` で非表示のシートも検索します。見つからなければ終了コード 1 です（仕様 §14.14）。

## 目で見る（ras book view）

```sh
ras book view Book.xlsx --open                                 # グリッド表示の HTML（build/view/Book.html）を作ってブラウザーで開く
ras book view build/debug/workbooks/Book.xlsx --diff Book.xlsx # 変更されたセルを強調する
ras run Report.rebuildReport --view                            # 実行して、結果のブックを変更つきで表示する
```

値・数式・主な書式（フォント・塗りつぶし・罫線・配置・表示形式）・列幅と行の高さ・結合セル・フィルターを、Excel に近い見た目のグリッドで表示します。データのない範囲にも枠線を引き、スクロールに合わせてグリッドが続きます。図形・テキストボックス・ワードアート・SmartArt・画像（EMF も）・グラフ・埋め込みオブジェクトと、フォームコントロール・ActiveX コントロール（ボタン・チェックボックスなど）もセルの上に描きます（クリックすると名前と登録されたマクロを表示）。グラフの値は参照するセルの今の値から読むので、実行で変わった値もグラフに出ます。数式のセルを選ぶと参照先を色付きの枠で示し、「数式の表示」（Ctrl+`）でセルに数式を表示します。`--diff` を付けると、変更されたセルに印が付き、変更の一覧からそのセルへ移動できます。条件付き書式（セルの値・数式・上位／下位・重複・文字列・日付などの規則、カラースケール、データバー、アイコン セット。同じセルのカラースケール・データバー・アイコンは Excel と同じく重ねて描く）と、テーブルのスタイル（見出し行・縞模様・集計行）も描きます。

Excel と同じく、ウィンドウ枠の固定（固定した行・列はスクロールしても残ります）、メモ（赤い三角。マウスを置くと本文）、入力規則のリストのボタンと入力時メッセージを表示します。名前ボックスにセル番地・範囲・定義された名前を入力するとそこへ移動し（Ctrl+G、編集できるグリッドでは F5 でも「ジャンプ」）、Ctrl+F で検索できます（シート・ブック、数式・値・メモ、ワイルドカード）。2 つ以上のセルを選ぶと、ステータスバーにデータの個数と、数値の平均・合計を表示します。ハイパーリンクのセルはクリックでリンク先に移動し（ブックの中の場所、http・https・mailto）、ステータスバーの右（または Ctrl+ホイール）でズームできます。

VS Code では「RAS: ブックをシートプレビューで表示」（エクスプローラーのブックの右クリックにもあります）で同じ表示をパネルに出せます。シートのファイル（`objects/Sheet1.ras`）では、エディターのタイトルバーのボタンやエクスプローラーの右クリックの「RAS: シートプレビューを表示」で、プロジェクトのブックをそのシートで開けます（`ras book view --sheet Sheet1` と同じ）。Excel を使わないデバッグ実行では、ブレークポイントやステップ実行で止まるたびに、そのときのシートをパネルに表示し、前回から変わったセルを強調します。実行・デバッグ実行が終わったときは、プログラムが変えたブック（`build/debug/workbooks/`）を、元のブックから変わったセルを強調して表示します（設定 `ras.debug.sheetView`）。失敗したテストのブックは、テスト エクスプローラーから同じように開けます（[テスト](test.md#vs-code-で実行する)）。

グリッドでの編集（VS Code のシートプレビュー・プレイグラウンド）と `ras book edit` は [ブックを編集する](book-edit.md) を参照してください。

## CSV・JSON からブックを作る（ras book new）

テストの入力にするブックを CSV・JSON から作ります。シートの名前とコード名はプロジェクトのブックに合わせるので、`useWorkbook` でそのまま使えます。

```sh
ras book new test/fixtures/sales.xlsx --sheet Sheet1=data/sales.csv --sheet マスタ=data/master.json
```

## テストの入力を作る（ras book samples）

実際のブックを書き換えたサンプル（誤りを入れたもの、シートの足りないものなど）を、レシピ（JSON）からまとめて作ります。Excel は要りません。

```sh
ras book samples test/fixtures/samples.json           # 作る
ras book samples test/fixtures/samples.json --check   # ファイルがレシピどおりか確かめる
```

```json
{
  "source": "実際の報告書.xlsx",
  "samples": [
    { "output": "誤り.xlsx", "edits": [
      { "sheet": "台帳", "set": { "S14": "X", "N29": "20200" } },
      { "sheet": "台帳", "clear": ["A80:AG80"] },
      { "op": "sheet", "action": "remove", "sheet": "基本" }
    ] }
  ]
}
```

`edits` には `ras book edit --op` の編集も書けます。数式は計算し直します。

## 記録した編集を行い直す（ras book replay）

[RAS on web](web.md) の［ファイル］の［編集の記録を保存］で保存した記録（`*.edits.jsonl`）を、ブックに順に行い直します。元に戻す・やり直しも記録のとおりに行います。不具合の報告や、ページでの操作をテストで繰り返すのに使います。

```sh
ras book replay Book.edits.jsonl                 # 記録にあるブック（記録と同じフォルダー）に行い、build/replay/Book.xlsm に書く
ras book replay Book.edits.jsonl Book.xlsm -o after.xlsm
ras book replay Book.edits.jsonl --check         # 手順ごとに、ここまでの編集をファイルに行ったブックと同じか確かめる
```

記録は 1 行に 1 手順の JSON Lines です。1 行目は記録の見出し（`{"ras":"edits","version":1,"workbook":"Book.xlsm"}`）、続く行は `{"edit": [...]}`（`ras book edit --op` と同じ編集）・`{"undo": true}`・`{"redo": true}` です。`--check` で違いがあると、手順の番号と違い（`ras book diff` と同じ形）を出して終了コード 1 で終わります。

マクロが変えた内容は記録しません。記録の間にマクロがブックを変えると、見出しに `"macros": true` が付き、`ras book replay` は警告を出します（行い直したブックは、ページのブックと同じになりません）。
