---
title: Files and folders (fs)
description: List and search files and folders, and read and write text with a specified encoding (UTF-8, Shift_JIS, etc.).
api: fs
---

The RAS standard library module for working with files and folders. It creates one `Scripting.FileSystemObject` and reuses it, and uses `ADODB.Stream` for reading and writing with a specified encoding. It is emitted into the VBA module `RAS_Fs`.

```typescript
import * as fs from "fs";

export function convertFiles(dir: string) {
    for (const p of fs.walk(dir, "*.txt")) {                // searches subfolders too
        const text = fs.readText(p);                        // detected in the order BOM → UTF-8 → Shift_JIS
        fs.writeText(p + ".sjis", text, "shift_jis");
    }
    fs.writeText(dir + "\\log.txt", "Done\r\n", append: true);   // append to the end
    for (const line of fs.readLines(dir + "\\list.txt", "utf8")) {
        debug.print(line);
    }
}
```

## Encoding names

Case, `_` and `-` are ignored.

| Name | Aliases | When reading | When writing |
|---|---|---|---|
| `"auto"` | `""` | Detected from the BOM and whether the data is valid UTF-8; if neither, Shift_JIS | Same as `"utf8"` |
| `"utf8"` | `"utf-8"` | The BOM may or may not be present | No BOM |
| `"utf8bom"` | `"utf-8-bom"`, `"utf-8-sig"`, etc. | Same as `"utf8"` | With BOM |
| `"cp932"` | `"shift_jis"`, `"sjis"`, `"windows-31j"`, `"ms932"`, etc. | Shift_JIS (CP932, including Windows extension characters) | Same |
| `"eucjp"` | `"euc-jp"` | EUC-JP | Same |
| `"iso2022jp"` | `"iso-2022-jp"`, `"jis"` | JIS (ISO-2022-JP) | Same |
| `"utf16le"` | `"utf-16"`, `"unicode"` | UTF-16 LE (the BOM may or may not be present) | With BOM |
| `"utf16be"` | `"utf-16be"`, `"unicodeFFFE"` | UTF-16 BE (same as above) | With BOM |

Any other name is passed as is to the `charset` of `ADODB.Stream` (`"big5"`, `"iso-8859-1"`, etc.).

For reading and writing with VBA's `Open` / `Print #` / `Close` (ANSI and UTF-16 only), see the [cheat sheet](../guide/cheatsheet.md).
