---
title: パス（path）
description: パスの文字列の操作（つなぐ・ファイル名・フォルダー・拡張子）。
api: path
---

パスの文字列だけを扱う RAS標準ライブラリです。ファイルには触りません（あるかどうかは確かめません）。区切りは `\` と `/` のどちらも受け付け、つなぐときは `\` を使います。VBA のモジュール `RAS_Path` に出力されます。

```typescript
import * as path from "path";

export function outputPath(src: string): string {
    const dir = path.dirname(src);                         // C:\data
    const name = path.basename(src, path.extname(src));    // 売上
    return path.join(dir, "out", name + ".csv");           // C:\data\out\売上.csv
}
```
