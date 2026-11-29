---
title: Excel
description: RAS に同梱の Excel オブジェクト モデルの型定義（Application・Workbook・Worksheet・Range など）と、Excel のグローバル。
api: Excel, excel.d.ras
---

RAS に同梱している Excel オブジェクト モデルの型定義（抜粋）です。補完・型チェックに使われ、ここに無いメンバーはエラーになります（`object` 型の値のメンバーは遅延バインディングになり、検査しません）。

- メンバーとグローバルは、RAS のソースでは camelCase で書きます（`ws.cells(r, 1).value`、`application.screenUpdating`）。生成される VBA にはタイプ ライブラリの綴り（`Cells`、`ScreenUpdating`）が出力されます。各項目の「VBA:」がその綴りです。VBA の綴りで書いても動きますが警告になり、`ras check --fix` で書き換えられます。
- 型の名前は `Excel.Range` のように名前空間を付けて書きます。列挙型の定数（`xlUp`、`xlSheetVisible`）は修飾なしで書けます。
- VBA で引数を取れるプロパティ（`Cells`・`Range`・`Offset` など）はメソッドとして宣言しています。引数がすべて省略できるものは括弧なしでも書けます（`ws.cells`）。
- Excel なしの実行（`ras run` / `ras test`・プレイグラウンド）で使えるメンバーは一部です。`ras check --target stand-in` で、使えないメンバーを実行前に警告できます。

拡張メソッド（`range.lastRow()`・`ws.find()`・`book.sheet()` など）は [Range・シート・ブック](../api/range.md) にあります。
