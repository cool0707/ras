---
title: Win32 API (win32)
description: Declarations for commonly used Win32 APIs (Sleep, etc.). They become Declares that work in both 32-bit and 64-bit Office.
api: kernel32, user32
---

Declarations for commonly used Win32 APIs. When you import them, as in `import { Sleep } from "win32";`, only the declarations you use are emitted, as `Declare` statements (`#If VBA7`) that work in both 32-bit and 64-bit Office. Functions in other DLLs can be declared yourself with `declare module` (specification §11).

```typescript
import { Sleep } from "win32";

export function waitASecond() {
    Sleep(1000);
}
```
