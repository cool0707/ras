---
title: 文字列
description: 文字列の拡張メソッド（幅・値への変換・共通部分）。インポートなしで使えます。
api: ras_text
---

文字列の拡張メソッドです（RAS標準ライブラリの `ras_text`）。インポートしなくても、どのモジュールからも `s.width()` のように呼べます。使ったメソッドだけが VBA のモジュール `RAS_Text` に出力されます。

```typescript
export function fixedWidth(name: string, price: int): string {
    // 半角 1・全角 2 で数えて、20 桁に切って右を空白で埋める
    const head = name.leftWidth(20);
    return head + " ".repeat(20 - head.width()) + `${price}`;
}

export function similar(a: string, b: string): boolean {
    return a.countMatchChars(b) * 2 >= a.length;
}
```

組み込みの文字列のメソッド（`split`・`trim`・`includes`・`replace` など）は [早見表](../guide/cheatsheet.md) と仕様書の §15.4.1 を参照してください。`split` は正規表現（`s.split(/\s*,\s*/)`）でも区切れ、`trim` は取り除く文字を指定できます（`"　 x 　".trim("　 ")`）。
