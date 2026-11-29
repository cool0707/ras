---
title: Win32 API（win32）
description: よく使う Win32 API の宣言（Sleep など）。32bit / 64bit の両方の Office で動く Declare になります。
api: kernel32, user32
---

よく使う Win32 API の宣言です。`import { Sleep } from "win32";` のように取り込むと、使った宣言だけが 32bit / 64bit の両方の Office で動く `Declare`（`#If VBA7`）として出力されます。ほかの DLL の関数は `declare module` で自分で宣言できます（仕様書 §11）。

```typescript
import { Sleep } from "win32";

export function waitASecond() {
    Sleep(1000);
}
```
