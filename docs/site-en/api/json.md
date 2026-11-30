---
title: JSON (json)
description: Parse and write JSON. Objects are represented as Map<string, any> and arrays as any[].
api: json
---

The RAS standard library module for reading and writing JSON. An object is represented as `Map<string, any>` (a `Scripting.Dictionary` that keeps key order), an array as `any[]` (0-based), strings, numbers (`int` / `double`) and booleans as themselves, and `null` as `null` (`Empty`). It is emitted into the VBA module `RAS_Json`.

```typescript
import * as json from "json";

export function loadSettings(p: string): string {
    const v = json.read(p);                                    // detects the encoding
    if (!json.isMap(v)) return "";
    const settings = v as Map<string, any>;                    // an object is a Map<string, any>
    const items = settings.get("items") as any[];              // an array is an any[] (0-based)
    debug.print(items.length, json.get(v, "items[0].name"), json.get(v, "owner.mail") ?? "(none)");
    settings.set("updated", now());
    json.write(p, settings);                                   // indent 2, UTF-8 without BOM
    return json.stringify(settings);                           // single-line JSON
}
```

Values are `any`, so give them a type with `as Map<string, any>` / `as any[]` before use. `instanceof` cannot narrow to `Map`, so check for an object with `json.isMap(v)` and for an array with `isArray(v)`.
