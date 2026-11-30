---
title: CSV (csv)
description: Parse and write CSV. Tables are passed as 2-D arrays (the same shape as range.toArray).
api: csv
---

The RAS standard library module for reading and writing CSV. Tables are passed as 2-D arrays (rows × columns; the same shape as `range.toArray()` / `range.fromArray()`). It is emitted into the VBA module `RAS_Csv`.

```typescript
import * as csv from "csv";

export function importSales(src: string) {
    const rows = csv.read(src, cast: true);                    // detects the encoding; converts to numbers, dates and TRUE/FALSE
    Sheet1.range("A1").fromArray(rows);
    const data = Sheet1.range("A1").currentRegion.toArray();
    csv.write(src + ".out.csv", data);                         // UTF-8 with BOM (no garbled text when opened in Excel)
    csv.write(src + ".sjis.csv", data, "shift_jis");
    const tsv = csv.stringify(data, delimiter: "\t");          // a tab-delimited string
    const back = csv.parse(tsv, delimiter: "\t");              // any[][]
    debug.print(back.rows, back.cols);
}
```

The default encoding for writing is UTF-8 with a BOM (no garbled text when Excel opens the file by double-click). To use Shift_JIS, the same as Excel's "CSV (Comma delimited)", specify `"shift_jis"`. The encoding names are the same as in [fs](fs.md#encoding-names).
