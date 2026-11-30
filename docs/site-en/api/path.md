---
title: Paths (path)
description: Manipulate path strings (join, file name, folder, extension).
api: path
---

The RAS standard library module that deals only with path strings. It never touches files (it does not check whether they exist). Both `\` and `/` are accepted as separators, and `\` is used when joining. It is emitted into the VBA module `RAS_Path`.

```typescript
import * as path from "path";

export function outputPath(src: string): string {
    const dir = path.dirname(src);                         // C:\data
    const name = path.basename(src, path.extname(src));    // sales
    return path.join(dir, "out", name + ".csv");           // C:\data\out\sales.csv
}
```
