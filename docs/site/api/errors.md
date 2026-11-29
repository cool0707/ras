---
title: エラーとイベントハンドラ
description: catch で受け取るエラー（RAS_Error）と、on / addEventListener の戻り値（RAS_Listener）。
api: core.d.ras
---

コンパイラに組み込まれている型です。

```typescript
export function safeDivide(a: int, b: int): int {
    try {
        if (b == 0) throw new Error("0 では割れません");
        return a / b;
    } catch (e) {
        debug.print(e.code, e.description, e.rasFile, e.rasLine);
        return 0;
    }
}

export function watchInput() {
    const listener = Sheet1.on("Change", (target) => {
        debug.print(target.address);
    });
    listener.off();                       // 外す
}
```

VBA の `On Error Resume Next` は `try { … } catch { resume; }` と書きます。`finally`・`using` は仕様書 §5 を参照してください。
