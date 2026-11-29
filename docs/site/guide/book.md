---
title: ブックを見る・比べる・編集する
description: ras book dump / diff / view / edit で、Excel なしにブックの中身を確かめ、実行の前後を比べ、セルを編集する。
---

## 中身を見る（ras book dump）

```sh
ras book dump Book.xlsm                                   # シートの一覧、使用範囲、数式、名前、テーブル、入力規則、条件付き書式
ras book dump Book.xlsm --sheet Sheet1 --range A1:F20     # セルの値・数式（--formats で表示形式とセルの表示も）
ras book dump Book.xlsm --sheet Sheet1 --format csv       # text（既定）/ json / csv / markdown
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

下や右へコピーされた同じ形の数式は 1 行にまとめます。大きなシートは既定で 200 行 × 50 列まで出力し、打ち切った範囲を示します（`--max-rows` / `--max-cols` / `--all`）。

## 比べる（ras book diff）

```sh
ras book diff Book.xlsm build/debug/workbooks/Book.xlsm   # セル（値・数式・表示形式）と構造の差分
```

シートの追加・削除・名前の変更と、行・列の挿入・削除（ひとまとまりのもの。推定）も出力します。差分が無ければ終了コード 0、あれば 1 です。

## 目で見る（ras book view）

```sh
ras book view Book.xlsx --open                                 # グリッド表示の HTML（build/view/Book.html）を作ってブラウザーで開く
ras book view build/debug/workbooks/Book.xlsx --diff Book.xlsx # 変更されたセルを強調する
```

値・数式・主な書式・列幅と行の高さ・結合セル・フィルター・条件付き書式・テーブルのスタイルを、Excel に近い見た目のグリッドで表示します。図形・画像・グラフ・フォームコントロール・ActiveX コントロールもセルの上に描きます。VS Code では「RAS: ブックをシートプレビューで表示」で同じ表示をパネルに出せます。

## 編集する（ras book edit）

VS Code のシートプレビューとプレイグラウンドの「ブック」タブでは、ブックを Excel と同じ操作（リボン・ショートカット）で編集できます。同じ編集をコマンドラインから行えます（AI エージェントがブックのデータを直すときにも使えます）。

```sh
ras book edit Book.xlsm --sheet Sheet1 --set B2=100 --set "C2==B2*2"   # セルに入力する（数式・日付も Excel の入力と同じに読みます）
ras book edit Book.xlsm --sheet Sheet1 --clear A1:C3                    # 数式と値をクリアする
ras book edit Book.xlsm --sheet Sheet1 --insert 3:4                     # 行を挿入する（B:C は列、B2:C3 はセル）
ras book edit Book.xlsm --sheet Sheet1 --delete B:B                     # 列を削除する
ras book edit Book.xlsm --op '{"op":"format","sheet":"Sheet1","range":"A1:D1","set":{"bold":true,"fill":"#DDEEFF","border":"all"}}'   # 書式
ras book edit Book.xlsm --op '{"op":"sort","sheet":"Sheet1","range":"A1","by":"B","desc":true}'    # 並べ替え
ras book edit Book.xlsm --set A1=x -o build/edited.xlsm                 # 別のファイルに書く（元のブックは変えない）
```

- 変わったセルだけを元のブックの XML に書き戻します。VBA プロジェクト（署名も）、図形・画像・コントロール、スタイル、変更のないシートは、元のバイト列のまま残ります。
- 行・列・セルを挿入・削除すると、Excel と同じく、全シートの数式・名前の定義・結合セル・条件付き書式・入力規則などが付いていきます。結合セルの一部だけを動かす挿入など、Excel が拒む操作は理由を表示して何も変えません。
- Excel で開いているブックは書き換えません。プロジェクトのブックは、前のファイルを `build/backup/` に残します。

`--op` の操作（`copy`・`fill`・`table`・`link`・`note`・`conditional`・`validation`・`shape`・`picture`・`control` など）のすべては、リポジトリの [README](../../../README.md#ブックを編集するras-book-editvs-code-のシートプレビュー) にあります。
