---
title: 配列
description: 配列の拡張メソッド（重複の除去・2 次元配列を 1 次元に）。インポートなしで使えます。
api: ras_array
---

配列の拡張メソッドです（RAS標準ライブラリの `ras_array`）。インポートしなくても使えます。使ったメソッドだけが VBA のモジュール `RAS_Array` に出力されます。

```typescript
export function customerNames(): string[] {
    const values = Sheet1.range("A2:A100").toArray().flat();   // 2 次元配列 → 1 次元
    return values.map(v => `${v}`).filter(s => s != "").unique();
}
```

`map` / `filter` / `reduce` / `sort` / `includes` などの組み込みのメソッドは、コンパイラがループに展開します（仕様書 §4）。範囲 `xs[1..^1]`・末尾からの位置 `xs[^1]`・`step(n)`・`toReversed()`・`transpose()` は [早見表](../guide/cheatsheet.md) を参照してください。
