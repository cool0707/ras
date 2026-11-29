---
title: Errors and event handlers
description: The error received by catch (RAS_Error) and the return value of on / addEventListener (RAS_Listener).
api: core.d.ras
---

These are types built into the compiler.

```typescript
export function safeDivide(a: int, b: int): int {
    try {
        if (b == 0) throw new Error("Cannot divide by 0");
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
    listener.off();                       // detach
}
```

VBA's `On Error Resume Next` is written as `try { … } catch { resume; }`. For `finally` and `using`, see specification §5.
