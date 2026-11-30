---
title: JSON（json）
description: JSON の解析と書き出し。オブジェクトは Map<string, any>、配列は any[] で表します。
api: json
---

JSON を読み書きする RAS標準ライブラリです。オブジェクトは `Map<string, any>`（`Scripting.Dictionary`。キーの順を保つ）、配列は `any[]`（0 始まり）、文字列・数値（`int` / `double`）・真偽値はそのまま、`null` は `null`（`Empty`）で表します。VBA のモジュール `RAS_Json` に出力されます。

```typescript
import * as json from "json";

export function loadSettings(p: string): string {
    const v = json.read(p);                                    // 文字コードは判定する
    if (!json.isMap(v)) return "";
    const settings = v as Map<string, any>;                    // オブジェクトは Map<string, any>
    const items = settings.get("items") as any[];              // 配列は any[]（0 始まり）
    debug.print(items.length, json.get(v, "items[0].name"), json.get(v, "owner.mail") ?? "（なし）");
    settings.set("updated", now());
    json.write(p, settings);                                   // 字下げ 2、BOM なしの UTF-8
    return json.stringify(settings);                           // 1 行の JSON
}
```

値は `any` なので、`as Map<string, any>` / `as any[]` で型を付けて使います。`instanceof` では `Map` を絞り込めないため、オブジェクトかどうかは `json.isMap(v)`、配列かどうかは `isArray(v)` で確かめます。
