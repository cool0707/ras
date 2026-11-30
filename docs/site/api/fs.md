---
title: ファイルとフォルダー（fs）
description: ファイル・フォルダーの一覧と検索、文字コード（UTF-8・Shift_JIS など）を指定したテキストの読み書き。
api: fs
---

ファイルとフォルダーを扱う RAS標準ライブラリです。`Scripting.FileSystemObject` を 1 つ作って使い回し、文字コードを指定した読み書きには `ADODB.Stream` を使います。VBA のモジュール `RAS_Fs` に出力されます。

```typescript
import * as fs from "fs";

export function convertFiles(dir: string) {
    for (const p of fs.walk(dir, "*.txt")) {                // サブフォルダーも探す
        const text = fs.readText(p);                        // BOM → UTF-8 → Shift_JIS の順に判定して読む
        fs.writeText(p + ".sjis", text, "shift_jis");
    }
    fs.writeText(dir + "\\log.txt", "完了\r\n", append: true);   // 末尾に足す
    for (const line of fs.readLines(dir + "\\list.txt", "utf8")) {
        debug.print(line);
    }
}
```

## 文字コードの名前

大文字小文字と `_` / `-` は区別しません。

| 名前 | 別名 | 読むとき | 書くとき |
|---|---|---|---|
| `"auto"` | `""` | BOM、UTF-8 として正しいか、で判定し、どちらでもなければ Shift_JIS | `"utf8"` と同じ |
| `"utf8"` | `"utf-8"` | BOM はあってもなくてもよい | BOM なし |
| `"utf8bom"` | `"utf-8-bom"`・`"utf-8-sig"` など | `"utf8"` と同じ | BOM 付き |
| `"cp932"` | `"shift_jis"`・`"sjis"`・`"windows-31j"`・`"ms932"` など | Shift_JIS（Windows の拡張文字を含む CP932） | 同左 |
| `"eucjp"` | `"euc-jp"` | EUC-JP | 同左 |
| `"iso2022jp"` | `"iso-2022-jp"`・`"jis"` | JIS（ISO-2022-JP） | 同左 |
| `"utf16le"` | `"utf-16"`・`"unicode"` | UTF-16 LE（BOM はあってもなくてもよい） | BOM 付き |
| `"utf16be"` | `"utf-16be"`・`"unicodeFFFE"` | UTF-16 BE（同上） | BOM 付き |

ほかの名前は `ADODB.Stream` の `charset` にそのまま渡します（`"big5"`、`"iso-8859-1"` など）。

VBA の `Open` / `Print #` / `Close` で読み書きする方法は [早見表](../guide/cheatsheet.md) にあります（ANSI と UTF-16 だけ）。
