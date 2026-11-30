---
title: Range, sheets and workbooks
description: Extension methods for Range, Worksheet and Workbook (find, navigate, last row, read and write tables by heading, copy sheets).
api: ras_range, ras_sheet, ras_book
---

These are extension methods added to Excel's `Range`, `Worksheet`, `Workbook` and `Workbooks` (`ras_range` / `ras_sheet` / `ras_book` of the RAS standard library). You can use them without importing anything. Only the methods you use are emitted into the VBA modules `RAS_Range`, `RAS_Sheet` and `RAS_Book`. Excel's own members (`cells`, `end`, `currentRegion`, etc.) are in the [Excel type definitions](../types/excel.md).

```typescript
export function salesTotal(): double {
    const ws = Sheet1;
    const last = ws.lastRow();                         // the last row that has a value
    const header = ws.find("Amount");                  // the heading cell (null if not found)
    if (header == null) return 0.0;
    let total = 0.0;
    for (let r = header.row + 1; r <= last; r++) {
        const v = ws.cells(r, header.column).value;
        if (isError(v)) continue;                       // error values such as #N/A
        total += v as double;
    }
    return total;
}

export function copyByHeaders() {
    // pick columns by heading, read them, and write them to another sheet
    const rows = Sheet1.range("A1").readTable(["Product", "Amount"]);
    Sheet2.range("A1").writeTable(rows);
}

export function monthSheet(): Excel.Worksheet {
    const book = thisWorkbook;
    return book.sheet(/^Month \d+$/);                   // find a sheet by name or regular expression
}
```

A loop that reads and writes cells one by one is converted into a bulk transfer to and from an array if you simply write it (specification §9). The range extended up, down, left or right `range.extend(…)`, the range given by numbers `ws.range(top, left, bottom, right)` and the bottom-right cell `range.lastCell` are compiler built-ins (§9.4).
