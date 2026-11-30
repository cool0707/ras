---
title: Strings
description: String extension methods (width, conversion to values, common characters). Usable without an import.
api: ras_text
---

These are string extension methods (`ras_text` of the RAS standard library). You can call them from any module without importing anything, as in `s.width()`. Only the methods you use are emitted into the VBA module `RAS_Text`.

```typescript
export function fixedWidth(name: string, price: int): string {
    // count half-width as 1 and full-width as 2, cut to 20 columns and pad the right with spaces
    const head = name.leftWidth(20);
    return head + " ".repeat(20 - head.width()) + `${price}`;
}

export function similar(a: string, b: string): boolean {
    return a.countMatchChars(b) * 2 >= a.length;
}
```

For the built-in string methods (`split`, `trim`, `includes`, `replace`, etc.), see the [cheat sheet](../guide/cheatsheet.md) and §15.4.1 of the specification. `split` can also split on a regular expression (`s.split(/\s*,\s*/)`), and `trim` accepts the characters to remove (`"　 x 　".trim("　 ")`).
