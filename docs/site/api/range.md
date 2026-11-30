---
title: Range・シート・ブック
description: Range・Worksheet・Workbook の拡張メソッド（探す・たどる・最終行・見出しで表を読み書き・シートのコピー）。
api: ras_range, ras_sheet, ras_book
---

Excel の `Range`・`Worksheet`・`Workbook`・`Workbooks` に足される拡張メソッドです（RAS標準ライブラリの `ras_range` / `ras_sheet` / `ras_book`）。インポートしなくても使えます。使ったメソッドだけが VBA のモジュール `RAS_Range`・`RAS_Sheet`・`RAS_Book` に出力されます。Excel 自身のメンバー（`cells`・`end`・`currentRegion` など）は [Excel の型定義](../types/excel.md) にあります。

```typescript
export function salesTotal(): double {
    const ws = Sheet1;
    const last = ws.lastRow();                         // 値のある最後の行
    const header = ws.find("金額");                     // 見出しのセル（無ければ null）
    if (header == null) return 0.0;
    let total = 0.0;
    for (let r = header.row + 1; r <= last; r++) {
        const v = ws.cells(r, header.column).value;
        if (isError(v)) continue;                       // #N/A などのエラー値
        total += v as double;
    }
    return total;
}

export function copyByHeaders() {
    // 見出しで列を選んで読み、別のシートに書く
    const rows = Sheet1.range("A1").readTable(["商品", "金額"]);
    Sheet2.range("A1").writeTable(rows);
}

export function monthSheet(): Excel.Worksheet {
    const book = thisWorkbook;
    return book.sheet(/^\d+月$/);                       // 名前・正規表現でシートを探す
}
```

セルを 1 つずつ読み書きするループは、そのまま書けば配列との一括転送に変換されます（仕様書 §9）。上下左右に広げた範囲 `range.extend(…)`、番号で指定する範囲 `ws.range(上, 左, 下, 右)`、右下のセル `range.lastCell` はコンパイラ組み込みです（§9.4）。
