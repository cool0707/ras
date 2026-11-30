---
title: CSV（csv）
description: CSV の解析と書き出し。表は 2 次元配列（range.toArray と同じ形）で受け渡します。
api: csv
---

CSV を読み書きする RAS標準ライブラリです。表は 2 次元配列（行 × 列。`range.toArray()` / `range.fromArray()` と同じ形）で受け渡します。VBA のモジュール `RAS_Csv` に出力されます。

```typescript
import * as csv from "csv";

export function importSales(src: string) {
    const rows = csv.read(src, cast: true);                    // 文字コードは判定する。数値・日付・TRUE/FALSE に変換
    Sheet1.range("A1").fromArray(rows);
    const data = Sheet1.range("A1").currentRegion.toArray();
    csv.write(src + ".out.csv", data);                         // BOM 付き UTF-8（Excel で開いても化けない）
    csv.write(src + ".sjis.csv", data, "shift_jis");
    const tsv = csv.stringify(data, delimiter: "\t");          // タブ区切りの文字列
    const back = csv.parse(tsv, delimiter: "\t");              // any[][]
    debug.print(back.rows, back.cols);
}
```

書く既定の文字コードは BOM 付きの UTF-8 です（Excel がダブルクリックで開いても文字化けしません）。Excel の「CSV（コンマ区切り）」と同じ Shift_JIS にするなら `"shift_jis"` を指定します。文字コードの名前は [fs](fs.md#文字コードの名前) と同じです。
