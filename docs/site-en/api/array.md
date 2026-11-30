---
title: Arrays
description: Array extension methods (removing duplicates, flattening a 2-D array to 1-D). Usable without an import.
api: ras_array
---

These are array extension methods (`ras_array` of the RAS standard library). You can use them without importing anything. Only the methods you use are emitted into the VBA module `RAS_Array`.

```typescript
export function customerNames(): string[] {
    const values = Sheet1.range("A2:A100").toArray().flat();   // 2-D array → 1-D
    return values.map(v => `${v}`).filter(s => s != "").unique();
}
```

Built-in methods such as `map` / `filter` / `reduce` / `sort` / `includes` are expanded into loops by the compiler (specification §4). For the range `xs[1..^1]`, the from-end index `xs[^1]`, `step(n)`, `toReversed()` and `transpose()`, see the [cheat sheet](../guide/cheatsheet.md).
