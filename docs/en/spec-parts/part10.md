## 15. Project layout

### 15.1 Directories

```
myproject/
  ras.toml
  src/            *.ras (standard modules; one per file. §12.1.1)
  objects/        modules for sheets and ThisWorkbook (<code name>.ras, ThisWorkbook.ras). Corresponds to "Microsoft Excel Objects" in the VBE (§12.2)
  vba/            unmanaged VBA modules and user forms (two-way sync)
  forms/          user form designs (*.form.json) and code-behind (*.ras) (§14.11)
  types/          additional type definitions (*.d.ras)
  test/           tests (*.test.ras) and test helpers and fixtures. Not included in the build (§14.12)
  build/          generated output (.bas / .cls / .rasmap)
  build/sync/     the code last written by sync / ras pack (used to import code added in the VBE. §14.7.3)
  build/debug/    JavaScript and source maps for debug runs (§14.10)
  build/test/     JavaScript for test runs, and the workbooks of failed tests (§14.12)
```

### 15.2 `ras.toml`

```toml
[project]
name = "SalesReport"
workbook = "C:/work/SalesReport.xlsm"

[target]
host = "excel"          # currently only "excel"
vba6 = true             # also emit Declare statements for VBA6 (32-bit Office 2007 and earlier)
codepage = 932

[build]
opt-level = 1           # 0: no inlining / 1: automatic inlining in loops / 2: aggressive
inline-threshold = 40
erl = true              # add line numbers

[pack]
backup-generations = 5
# sign = "cert:CurrentUser/My/<thumbprint>"   # certificate used to re-sign

[doevents]
enabled = true
interval-ms = 100       # minimum interval between DoEvents calls
loop-threshold = 10000  # minimum iteration count for a constant-count loop to get an insertion

[sync]
enabled = true
compileCheck = true
shared-memory-mb = 64
pull-unmanaged = true   # on sync / ras pack, convert hand-written VBA in the workbook to RAS and import it (§14.7.1)
sheet-files = true      # on sync, create objects/<code name>.ras and objects/ThisWorkbook.ras for sheets and ThisWorkbook that have no file (§14.7.2)

[test]                  # §14.12.9
include = ["test/**/*.test.ras"]
timeout-ms = 10000
```

### 15.3 Host type definitions

* Type definitions for the Excel object model (`Excel.Range`, `Excel.Worksheet`, etc.) and for the Office and VBA standard functions are bundled.
* Other COM libraries (ADODB, etc.) are generated from their type libraries with `ras typegen`. Code that uses the generated types is emitted with late binding (`Object` + `CreateObject`) by default, to avoid depending on references (`@earlyBinding` switches to early binding).
* **Scripting Runtime and VBScript regular expressions (added in v0.9):** Type definitions for `Scripting` (`FileSystemObject`, `File`, `Folder`, `Files`, `Folders`, `TextStream`, `Dictionary`) and `VBScript` (`RegExp`, `MatchCollection`, `Match`, `SubMatches`) are also bundled. Neither library is in the references, so **the generated VBA uses late binding** (variables are `Object`; no reference is needed).
  * **Creating:** Write `new Scripting.FileSystemObject()` / `new Scripting.Dictionary()` / `new VBScript.RegExp()`. A regular expression can also be created with a literal such as `/abc/i` (§2.8). They are emitted to VBA as `CreateObject("Scripting.FileSystemObject")` and so on. Other types (`File`, `TextStream`, etc.) cannot be created with `new`.
  * **Type of `createObject`:** A `createObject` call that passes one of these 3 ProgIDs as a string literal, such as `createObject("Scripting.FileSystemObject")`, has that type instead of `object` (case-insensitive). Member completion and type checking work. When the ProgID is passed in a variable, or for any other ProgID, the type is `object` as before.
  * **Enum values:** `forReading` / `forWriting` / `forAppending` (`IOMode`), `tristateTrue` / `tristateFalse` / `tristateUseDefault` (`Tristate`), and `windowsFolder` / `systemFolder` / `temporaryFolder` (`SpecialFolderConst`) are available. Without the reference, VBA has no such constants, so they are emitted to VBA as numbers (`fso.openTextFile(path, forReading)` becomes `fso.OpenTextFile(path, 1&)`). For attributes (`attributes`) and compare methods (`compareMode`), use the VBA constants (`vbReadOnly`, `vbTextCompare`, etc.).
  * **Collections:** `folder.files` / `folder.subFolders` / the result of `RegExp.execute` / a `Dictionary` (its keys) can be enumerated with `for...of` and the methods in §4.4.
  * **Dictionaries:** For a key-value dictionary, normally use `Map<K, V>` (§13.3). The `Scripting.Dictionary` type exists for existing code that uses `CreateObject("Scripting.Dictionary")` as is (values are `any`; set with `d[key] = value`, read with `d(key)` / `d.item(key)`).
  * **Importing hand-written VBA (§14.7.1):** `Dim fso As New FileSystemObject`, `As Dictionary`, `New RegExp`, `ForReading`, etc. are converted to these types and enum values.
  * See §14.10.5 for how debug runs handle them.
* **ADO Stream (added in v0.9):** Type definitions for `ADODB` (`Stream` and the enums `StreamTypeEnum`, `SaveOptionsEnum`, `StreamReadEnum`, `StreamWriteEnum`, `LineSeparatorEnum`) are also bundled. It is used to read and write text with a specified character encoding (set `charset` to `"utf-8"`, `"shift_jis"`, etc.). As with `Scripting`, it uses late binding, and is created with `new ADODB.Stream()` / `createObject("ADODB.Stream")` (which has that type). Enum values (`adTypeBinary`, `adTypeText`, `adSaveCreateOverWrite`, `adReadLine`, etc.) are emitted as numbers. The bundled library's `fs.readText` / `fs.writeText` (§15.4.4) use it, so normally use those instead.

#### 15.3.1 Name spelling (added in v0.9)

The Excel / VBA / Office type libraries define member names in PascalCase (`Cells`, `ScreenUpdating`). In RAS source, they are referenced as follows, to match JavaScript naming conventions. Completion, quick info, and diagnostic messages also show this spelling.

| Target | Spelling in RAS | Examples |
|---|---|---|
| Properties and methods | camelCase | `ws.cells(r, 1).value`, `application.screenUpdating`, `range.interior.color` |
| Global objects and functions | camelCase | `application`, `thisWorkbook`, `activeSheet`, `worksheets`, `msgBox(...)`, `left(s, 1)`, `debug.print(...)`, `err.number` |
| Types (interfaces and enums) and namespaces | stay PascalCase | `Excel.Worksheet`, `XlCalculation`, `VBA.ErrObject` |
| Enum constants | as in the type library | `xlUp`, `vbCrLf`, `msoTrue` |

* **Conversion rule:** Lowercase the leading run of uppercase letters as one word. If another word follows, its first letter stays uppercase. `Value` → `value`, `VBProject` → `vbProject`, `RGB` → `rgb`, `UBound` → `uBound`, `CStr` → `cStr`, `FormulaR1C1` → `formulaR1C1`.
* **Globals that collide with keywords:** A global whose converted name would be a RAS keyword keeps its VBA spelling (`Switch(...)`). Members are written after a `.`, so they may collide with keywords (`range.delete()`, `ws.select()`).
* **Generated VBA:** Emitted with the type library's spelling (`ws.Cells(r, 1).Value`). Members of an untyped value (`any` / `object`) are also emitted with that spelling when the bundled type definitions have a member of the same name (`activeSheet.cells(1, 1)` → `ActiveSheet.Cells(1, 1)`).
* **When written in the VBA spelling:** VBA is case-insensitive, so writing `ws.Cells(r, 1).Value` resolves to the same member. However, it produces a warning (`W0304`). `ras check --fix` and the editor's quick fix rewrite it to camelCase.
* **Names declared by the project stay as they are:** Sheet code names (`Sheet1`) and names declared in `types/*.d.ras` are referenced as written and emitted as is. Only names in the bundled type definitions are converted.
* **Writing the bundled type definitions:** The `.d.ras` files themselves are written in the type library's spelling (the same form as the output of `ras typegen`). The element type of a collection is expressed with a type argument (`interface Sheets<T>`). A host type used without type arguments gets its default type argument if it has one (`Excel.Sheets` is `Excel.Sheets<Excel.Worksheet | Excel.Chart>`; §2.6.5), and otherwise its elements are `object`. Even for members that the type library declares as returning Object / Variant, when the value's type is known it is written as a union type (§2.6.5).

#### 15.3.2 File operations that use file numbers (added in v0.9)

VBA's `Open` / `Close` / `Print #` / `Write #` / `Input #` / `Line Input #` / `Get` / `Put` / `Seek` / `Lock` / `Unlock` / `Width #` / `Name` / `Reset` are statements with their own syntax and cannot be called as functions. In RAS, they are written as built-in functions. Names and argument order follow VB.NET's `Microsoft.VisualBasic.FileSystem`, which turned the same statements into functions (`FileOpen`, `PrintLine`, `LineInput`, etc.). The generated VBA contains the original statements.

```typescript
export function writeLines(path: string, lines: string[]) {
    const f = freeFile();
    fileOpen(f, path, forOutput);
    for (const line of lines) printLine(f, line);
    fileClose(f);
}

export function readLines(path: string): string[] {
    const lines: string[] = [];
    const f = freeFile();
    fileOpen(f, path, forInput, accessRead, lockShared);
    while (!eof(f)) lines.push(lineInput(f));
    fileClose(f);
    return lines;
}
```

**Output VBA code (excerpt):**
```vba
    f = FreeFile()
    Open path_ For Output As #f
    For ras_i = 0 To RAS_Len(lines) - 1&
        line = lines(ras_i)
        Print #f, line
    Next ras_i
    Close #f
    ...
    Open path_ For Input Access Read Shared As #f
    ...
    Do While Not EOF(f)
        Line Input #f, ras_t1
        ...
        lines(ras_len_lines) = ras_t1
        ...
    Loop
    ...
    Close #f
```

| RAS | VBA | Description |
|---|---|---|
| `fileOpen(n, path, mode, access?, share?, recordLength?)` | `Open path For mode [Access …] [Lock …] As #n [Len = …]` | Opens a file. `mode` is `forInput` / `forOutput` / `forAppend` / `forBinary` / `forRandom` (`FileIO.OpenMode`), `access` is `accessRead` / `accessWrite` / `accessReadWrite` (`FileIO.OpenAccess`), and `share` is `lockShared` / `lockRead` / `lockWrite` / `lockReadWrite` (`FileIO.OpenShare`). When not specified, use `accessDefault` / `lockDefault` (placeholders for writing the later arguments) |
| `fileClose(n1, n2, …)` / `fileClose()` | `Close #n1, #n2` / `Close` | Closes files. With no arguments, closes all of them |
| `reset()` | `Reset` | Closes all files |
| `printLine(n, a, b, …)` | `Print #n, a; b` | Writes the values one after another, then a line break (`printLine(n)` is an empty line) |
| `print(n, a, b, …)` | `Print #n, a; b;` | Writes the values one after another, with no line break |
| `writeLine(n, a, b, …)` | `Write #n, a, b` | Writes comma-separated values, then a line break (strings are enclosed in `"`; the format that `Input #` can read) |
| `write(n, a, b, …)` | `Write #n, a, b,` | Same, with no line break |
| `input(n, v1, v2, …)` | `Input #n, v1, v2` | Reads comma-separated values into variables |
| `lineInput(n)` | `Line Input #n, v` | Reads one line and returns it (`string`) |
| `inputString(n, count)` | `Input$(count, #n)` | Reads `count` characters and returns them |
| `fileGet(n, v, record?)` | `Get #n, record, v` | Reads from a `forBinary` / `forRandom` file into a variable |
| `filePut(n, value, record?)` | `Put #n, record, value` | Writes to a `forBinary` / `forRandom` file |
| `seek(n)` / `seek(n, position)` | `Seek(n)` / `Seek #n, position` | Returns / moves the position of the next read or write (bytes or records, 1-based) |
| `lock(n, from?, to?)` / `unlock(n, from?, to?)` | `Lock #n, from To to` / `Unlock …` | Prohibits / allows reads and writes by other processes |
| `fileWidth(n, width)` | `Width #n, width` | The line width (the number of columns at which `Print #` wraps; 0 means unlimited) |
| `rename(oldPath, newPath)` | `Name oldPath As newPath` | Renames (moves) a file or folder |

* **Functions that take a file number:** `freeFile()`, `eof(n)`, `lof(n)`, `loc(n)`, and `fileAttr(n, 1)` are used as the VBA standard functions (camelCase per §15.3.1). The value of `fileAttr(n, 1)` is the same as the values of `FileIO.OpenMode` (`fileAttr(n, 1) == forBinary`).
* **Functions that do not take a file number:** `dir`, `kill`, `fileCopy`, `fileLen`, `fileDateTime`, `getAttr` / `setAttr`, `mkDir`, `rmDir`, `chDir`, `chDrive`, and `curDir` are called as VBA standard functions (`kill(folder + "\\*.tmp")`, `dir(path, vbDirectory)`).
* **Constant arguments:** The mode, access, and lock of `fileOpen` become keywords of the VBA `Open` statement, so write the constants directly (a variable or expression is error `E0416`). The `FileIO` enums do not exist in VBA, so when used as values (in comparisons, etc.) they are emitted as numbers.
* **Values to write:** `print` / `printLine` convert each value to a string by the same rules as `${}` before writing (unlike VBA's `Print #`, no spaces are added around numbers; `true` is `true`). `write` / `writeLine` pass values through as they are, so the result has the VBA `Write #` format (strings as `"…"`, booleans as `#TRUE#`, dates as `#2024-01-31#`). Numbers, strings, booleans, and dates (including `any`) can be written; an object or array is an error (`E0381`).
* **Read targets:** The targets of `input` and `fileGet` are variables, fields, or array elements (the same rules as a `byref` argument; a literal or expression is `E0406`). VBA's `Input #` / `Get` can read only into variables, so when reading into a field or element, RAS reads into a temporary variable and then assigns. `fileGet` / `filePut` handle variables of number, string, boolean, and date types, and one-dimensional arrays of them (an array is read or written for as many elements as it has). When an expression is passed to `filePut`, it is put in a temporary variable of the expression's type before writing (so that the byte count is determined by the RAS type; `filePut(f, 1)` writes the 4 bytes of a `Long`).
* **Debug runs:** In debug runs, tests, and the playground, which have no Excel, the runtime (`ras-scripting.js`) keeps a table of file numbers and reads and writes in the same formats as VBA on Japanese Windows (text is ANSI (Shift_JIS) with CR LF, the `Write #` format, the byte sequences of `Get` / `Put`, and the string length of `forRandom` (2 bytes)). Errors also use the VBA numbers (52 bad file name or number, 53 file not found, 54 bad file mode, 55 file already open, 59 bad record length, 62 input past end of file, 63 bad record number, 67 too many files, 75 path/file access error). `lock` / `unlock` only check that the file is open and do not lock. `Variant` and objects with `Get` / `Put` are not supported (error 445).
* **Importing hand-written VBA (§14.7.1):** These statements are converted to the functions above (`Open p For Input As #1` → `fileOpen(1, p, forInput)`, `Line Input #1, s` → `s = lineInput(1)`, `Input(5, #1)` → `inputString(1, 5)`). The `,` of `Print #` (next tab position) and `Spc` / `Tab` are not converted (left as TODO).

#### 15.3.3 The `Like` operator and `Null` (`like` / `dbNull`) (added in v0.9)

VBA's `Like` operator and `Null` are keywords, neither functions nor variables. In RAS, they are written as the built-in function `like` and the constant `dbNull`.

```typescript
export function isCode(s: string): boolean {
    return like(s, "[A-Z]##-*");
}

export function clearMemo(rs: object) {
    rs.fields("memo").value = dbNull;
    if (isNull(rs.fields("note").value)) {
        rs.fields("note").value = "";
    }
}
```

```vba
Public Function isCode(ByVal s As String) As Boolean
    isCode = s Like "[A-Z]##-*"
End Function

Public Sub clearMemo(ByVal rs As Object)
    rs.fields("memo").Value = Null
    If IsNull(rs.fields("note").Value) Then
        rs.fields("note").Value = ""
    End If
End Sub
```

* **`like(text: string, pattern: string): boolean`:** Emits `text Like pattern`. The pattern is VBA's: `?` is any single character, `*` is zero or more characters, `#` is a single digit, `[abc]` / `[a-z]` is any one of the listed characters (range), and `[!abc]` is any one character other than those. `[*]`, `[?]`, `[#]`, and `[[]` are the characters themselves. The generated module has `Option Compare Binary`, so it distinguishes case and full-width from half-width (for a case-insensitive comparison, normalize first, as in `like(s.toUpperCase(), "A*")`). When the pattern is invalid (an unclosed `[`, or a reversed range), it is run-time error 93. If the project declares a function named `like`, that one takes precedence.
* **`dbNull` (`any`):** Emits VBA's `Null`. Use it to put `Null` into a database field or control value, or to return `Null`. Check whether a value is `Null` with `isNull(v)`.
  * RAS's `null` is not `Null`: put into an `any`, it becomes `Empty`, and for an object type it becomes `Nothing` (§13.2). `v == null` and `v ?? x` treat `Empty`, `Nothing`, and `Null` alike as no value (`RAS_IsNullish`).
  * `dbNull` is not an object, so an assignment to an `any` is emitted as `v = Null`, without the `Set` check (`RAS_Assign`). Putting `Null` into a variable of a number, string, or similar type causes run-time error 94 (Invalid use of Null), as in VBA. Converting to a string in a template string or with `+` gives an empty string (`RAS_Str`).
* **Debug runs (§14.10):** The runtime evaluates `like` by the same rules. `dbNull` is a dedicated value distinct from `Empty` (`null`): `isNull(dbNull)` is `true`, `isEmpty(dbNull)` is `false`, `typeName(dbNull)` is `"Null"`, and `varType(dbNull)` is `1` (`vbNull`). Comparing with `==` gives `false` (in VBA the result is `Null`, which is false as a condition). In a run connected to Excel, it is passed to COM as `Null` (`VT_NULL`); the Excel stand-in makes assigning it to a cell an empty cell (as Excel does). A `Null` received from COM is still read as `null` (`Empty`), as before.

### 15.4 Strings, arrays, paths, files, CSV, JSON, XML, and timing (bundled libraries) (added in v0.9)

#### 15.4.1 Strings

Extension methods (`ras_text`; usable without an import. §3.2.4) and the arguments of the built-in `split` / `trim`.

| Member | Description |
|---|---|
| `s.width(): int` | The width, counting half-width characters as 1 and full-width characters as 2 (the same as the Shift_JIS byte count; used for the columns of fixed-length text) |
| `s.leftWidth(n)` / `s.rightWidth(n)` | The part from the start / end that fits in width `n` (a full-width character is not included if only half of it would fit) |
| `s.midWidth(start, n = -1)` | The part that fits in width `n`, starting from position `start` counted by width (from 0); omit `n` to go to the end |
| `s.toValue(): any` | A value of the type that fits the content: `"TRUE"` / `"FALSE"` become a boolean, a number (including full-width digits and digit separators) becomes a `double`, a date becomes a `date`, and anything else stays the original string |
| `s.countMatchChars(other): int` | The number of shared characters (regardless of order; a character counts as many times as it occurs in both) |
| `s.longestCommonSubsequence(other): string` | The longest common subsequence |
| `s.split(re)` | Splits at the places that match a regular expression (`/\s*,\s*/`) (`RAS_SplitRegExp`; always all matches, regardless of `global`) |
| `s.trim(chars)` / `trimStart(chars)` / `trimEnd(chars)` | Removes the characters contained in `chars` from both ends / the start / the end (`RAS_TrimChars`; `"　 x 　".trim("　 ")`). With no argument, only half-width spaces, as with VBA's `Trim$` |

* **Width:** Half-width characters are ASCII characters (`U+0000` to `U+007E`) and half-width katakana and punctuation (`U+FF61` to `U+FF9F`). A surrogate pair counts as 2.
* **`toValue`:** Decided by applying `IsNumeric` / `IsDate` to `StrConv(s, vbNarrow)` (read with the regional settings of Japanese Windows). An empty string stays an empty string.

#### 15.4.2 Arrays

Extension methods (`ras_array`; usable without an import).

* **`xs.unique(): T[]`:** A new array with duplicates removed (in order of first appearance; compared with `==`, as `includes` does).
* **`m.flat(): T[]`:** Turns a 2-D array into a 1-D array, laid out row by row from the left (`range.toArray().flat()`).

#### 15.4.3 Paths (`path`)

Used with `import * as path from "path";` (`RAS_Path`). It handles path strings only and does not touch files. Both `\` and `/` are accepted as separators; when joining, `\` is used.

* **`path.join(...parts)`:** Joins with a single separator between parts (empty parts are skipped; `path.join("C:\\data", "2026", "sales.xlsx")`).
* **`path.basename(p, ext = "")` / `path.dirname(p)` / `path.extname(p)`:** The last part (with `ext` removed if it ends with it), the folder without it (`"."` if there is no separator; `C:\` for `C:\sales.xlsx`), and the extension (from the `.`; `.gitignore` gives `""`). A trailing separator is ignored.
* **`path.root(p)`:** The root (`"C:\\"`, `"\\\\server\\share\\"`, `"\\"`; `""` for a relative path).
* **`path.sep`:** `"\\"`.

#### 15.4.4 Files and folders (`fs`)

Used with `import * as fs from "fs";` (`RAS_Fs`; creates one `Scripting.FileSystemObject` and reuses it).

* **`fs.exists(p)` / `fs.isFile(p)` / `fs.isDirectory(p)`:** Whether it exists / is a file / is a folder.
* **`fs.list(dir, hidden = false): string[]`:** The paths of the folders and files directly under it (folders first).
* **`fs.walk(dir, pattern = "*", directories = false, files = true, hidden = false): string[]`:** The paths of the files (and of folders with `directories`) whose names match `pattern`, including subfolders. `pattern` is a wildcard (a `like` pattern; case-insensitive) or a regular expression.
* **Hidden items:** When `hidden` is `false` (the default), hidden and system files (attributes), names that start with `.`, and Office lock files (`~$`) are excluded, and the inside of hidden folders is not searched.
* If the folder does not exist, `list` / `walk` return an empty array.

**Reading and writing text files with a specified character encoding:** The `TextStream` of `Scripting.FileSystemObject` and the `Open` statement (§15.3.2) handle only ANSI (Shift_JIS on Japanese Windows) or UTF-16, so reading and writing is done with `ADODB.Stream` (§15.3).

```typescript
import * as fs from "fs";

export function convert(src: string, dest: string) {
    const text = fs.readText(src);                        // detect the encoding and read (BOM → UTF-8 → Shift_JIS)
    fs.writeText(dest, text, "shift_jis");                // write as Shift_JIS
    fs.writeText(dest + ".txt", text, "utf8bom");         // UTF-8 with BOM
    fs.writeText(dest + ".log", "appended\r\n", append: true); // append to the end (no BOM is written)
    for (const line of fs.readLines(src, "utf8")) {      // array of lines (line breaks are CR LF, LF, or CR)
        debug.print(line);
    }
    debug.print(fs.detectEncoding(src));                  // "utf8bom" / "utf8" / "cp932" / "utf16le" / "utf16be"
}
```

* **`fs.readText(p, encoding = "auto"): string`:** Reads the whole file. A leading BOM is removed, and line breaks stay as in the file. If the file does not exist, error 53.
* **`fs.writeText(p, text, encoding = "utf8", append = false)`:** Recreates the file and writes (with `append`, appends to the end; no BOM is written when appending). Line breaks stay as in `text`. Characters that cannot be represented become `?`.
* **`fs.readLines(p, encoding = "auto"): string[]` / `fs.writeLines(p, lines, encoding = "utf8", newline = "\r\n", append = false)`:** Read and write as an array of lines. `readLines` splits at CR LF, LF, or CR, and does not include the empty line after the last line break. `writeLines` adds `newline` after each line.
* **`fs.detectEncoding(p): string`:** `"utf8bom"` / `"utf16le"` / `"utf16be"` if there is a BOM; otherwise `"utf8"` if the bytes are valid UTF-8 (including ASCII-only and empty files); otherwise `"cp932"`.
* **`fs.encodingName(name): string`:** Normalizes an encoding name to the canonical name (see the table below). Other names are returned in lowercase.
* **Encoding names** (case-insensitive; `_` and `-` are not distinguished; the names are the same as xljs's `encoding`):

  | Name | Aliases | When reading | When writing |
  |---|---|---|---|
  | `"auto"` | `""` | Decided by the BOM and by whether the bytes are valid UTF-8; if neither applies, Shift_JIS | Same as `"utf8"` |
  | `"utf8"` | `"utf-8"` | A BOM may or may not be present | No BOM |
  | `"utf8bom"` | `"utf-8-bom"`, `"utf-8-sig"`, etc. | Same as `"utf8"` | With BOM |
  | `"cp932"` | `"shift_jis"`, `"sjis"`, `"windows-31j"`, `"ms932"`, etc. | Shift_JIS (CP932, including Windows extension characters) | Same |
  | `"eucjp"` | `"euc-jp"` | EUC-JP | Same |
  | `"iso2022jp"` | `"iso-2022-jp"`, `"jis"` | JIS (ISO-2022-JP) | Same |
  | `"utf16le"` | `"utf-16"`, `"unicode"` | UTF-16 LE (a BOM may or may not be present) | With BOM |
  | `"utf16be"` | `"utf-16be"`, `"unicodeFFFE"` | UTF-16 BE (same) | With BOM |

  Other names are passed as is to the `charset` of `ADODB.Stream` (`"big5"`, `"iso-8859-1"`, etc.; names found under `MIME\Database\Charset` in the Windows registry).
* **VBA:** Emitted to `RAS_ReadText` and others in `RAS_Fs`. The file is read into a binary `ADODB.Stream`, the BOM and whether the bytes are valid UTF-8 are checked using a `Byte` array, and then it is read with a text stream whose `charset` is set. When writing, what was written to a text stream is turned into binary, and it is saved without the BOM that ADO adds (`SaveToFile` overwrites; with `append`, the new text is added after the file's existing content and then saved).

#### 15.4.5 CSV (`csv`)

Used with `import * as csv from "csv";` (`RAS_Csv`). Tables are passed as 2-D arrays (rows × columns; the same form as `range.toArray()` / `range.fromArray()`. §9.2.1).

```typescript
import * as csv from "csv";

export function importSales(src: string) {
    const rows = csv.read(src, cast: true);                    // detects the encoding; converts to numbers, dates, TRUE/FALSE
    Sheet1.range("A1").fromArray(rows);
    const data = Sheet1.range("A1").currentRegion.toArray();
    csv.write(src + ".out.csv", data);                         // UTF-8 with BOM (no garbled text when opened in Excel)
    csv.write(src + ".sjis.csv", data, "shift_jis");
    const tsv = csv.stringify(data, delimiter: "\t");          // tab-separated string
    const back = csv.parse(tsv, delimiter: "\t");              // any[][]
    debug.print(back.rows, back.cols);
}
```

* **`csv.parse(text, delimiter = ",", cast = false, trim = false, skipEmptyLines = true, comment = ""): any[][]`:** Turns a CSV string into a 2-D array. A value enclosed in quotes (`"`) can contain the delimiter, line breaks, and `""` (a single quote). Characters between a closing quote and the next delimiter are appended to the value as they are. Line breaks may be CR LF, LF, or CR. In rows with fewer columns than the others, the missing columns are filled with `""` (`null` with `cast`). `trim` removes whitespace around values, `skipEmptyLines` skips empty lines, and `comment` (such as `"#"`) skips lines that start with that string. A leading BOM (`U+FEFF`) is removed. The delimiter is a single character other than a quote or a line break.
* **`cast` (`csv.castValue(s)`):** An empty value becomes `null`; `TRUE` / `FALSE` (case-insensitive) become a boolean; a number (including thousands separators such as `1,234`, and exponents) becomes an `int` (no decimal point or exponent, up to 9 digits) or a `double`; a date (`2026/4/1`, `2026-04-01`, `2026/4/1 9:30`, `2026/04/01 09:30:15`) becomes a `date`; anything else stays a string. Digit strings with a leading 0 (`007`; codes) and digit strings of 16 or more digits stay strings so that their digits do not change. Quoted values are converted too (as when opened in Excel).
* **`csv.stringify(rows: T[][], delimiter = ",", newline = "\r\n", quoteAll = false): string`:** Turns a 2-D array into CSV. `newline` is added after each row (an empty array gives `""`). Values are written with `csv.formatValue(v, delimiter, quoteAll)`: `null` is empty, booleans are `TRUE` / `FALSE`, dates are `2026/04/01` (`2026/04/01 09:30:00` if there is a time), cell error values are `#N/A` and so on, and anything else is the same as `${v}`. Values that contain the delimiter, a quote, or a line break (all values with `quoteAll`) are enclosed in quotes, and quotes inside become `""`.
* **`csv.read(p, encoding = "auto", …)` / `csv.write(p, rows, encoding = "utf8bom", …, append = false)`:** Reads a file and `parse`s it / `stringify`s and writes it. Encoding names are those in §15.4.4. The default for writing is UTF-8 with BOM (no garbled text when Excel opens the file by double-click); for the same Shift_JIS as Excel's "CSV (Comma delimited)", use `"shift_jis"`.

#### 15.4.6 JSON (`json`)

Used with `import * as json from "json";` (`RAS_Json`).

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

* **`json.parse(text): any`:** Values map as follows: an object → `Map<string, any>` (`Scripting.Dictionary`; keeps key order; if the same key appears twice, the later one wins), an array → `any[]` (0-based), a number → `int` (no decimal point or exponent, up to 9 digits) or `double`, a string (including escapes such as `\uXXXX`) and a boolean stay as they are, and `null` → `null` (`Empty`). A syntax error is an error with the line, column, and the character at that position (the same number as `throw new Error(…)`). A leading BOM is skipped.
* **Getting values out:** A value is `any`, so give it a type with `as Map<string, any>` / `as any[]` before use (`instanceof` cannot narrow to `Map`, so check for an object with `json.isMap(v)` and for an array with `isArray(v)`). `json.get(v, path)` returns the value at the position where keys are joined with `.` and array elements are written as `[0]` or `.0` (`null` if anything on the way is missing; `json.get(v, "items[1].price") ?? 0`). A 2-D array (such as `range.toArray()`) is addressed with two indexes, row and column (`json.get(table, "[1][2]")`). An out-of-range index (including one that does not fit in an `int`) and arrays of 3 or more dimensions give `null`.
* **`json.stringify(value, indent = 0): string`:** A `Map<K, V>` and a `Scripting.Dictionary` become an object (keys are converted to strings); arrays (1-D, arrays of arrays, and `Collection`) become an array; a 2-D array (`T[][]`, `range.toArray()`, the `range.value` of multiple cells, a 2-D `redim`) becomes an array of arrays of rows; strings, numbers, and booleans stay as they are; a date becomes `"2026-04-01"` (`"2026-04-01T09:30:00"` if there is a time; in local time, with no time zone offset); and `null`, `dbNull`, `Nothing`, and cell error values become `null`. Specifying a number of spaces in `indent` adds line breaks and indentation. Other objects, such as structs and class instances, are an error (naming the type). Strings escape `"`, `\`, control characters, and `U+2028`/`U+2029`, and Japanese and similar text is written as is.
* **`json.read(p, encoding = "auto"): any` / `json.write(p, value, indent = 2, encoding = "utf8")`:** Reads a file and `parse`s it / `stringify`s and writes it (with a line break at the end).
* **VBA:** Reading is recursive descent, and strings are extracted by jumping to the delimiter with `InStr`. Writing collects partial strings into an array (doubling it when it runs out) and `Join`s them at the end (so long JSON does not get slow from repeated `&`).

#### 15.4.7 XML (`xml`)

Used with `import * as xml from "xml";` (`RAS_Xml`). It does not use MSXML; RAS parses and writes the XML itself (so debug runs and tests give the same results). A document is represented as a tree of `xml.XmlNode`.

```typescript
import * as xml from "xml";

export function readOrders(p: string) {
    const root = xml.read(p);                                    // the root element; the encoding is decided by the BOM and the XML declaration
    for (const order of root.elements("order")) {               // child elements
        debug.print(order.attr("id"), order.childText("customer/name"), order.element("total").text);
    }
    debug.print(root.descendants("item").length);               // descendant elements

    const doc = xml.element("orders");                           // a new document
    const o = doc.addElement("order").setAttr("id", "A-1");
    o.addElement("name", "apples & oranges");                    // & and the like become &amp; when written
    o.addComment("memo");
    xml.write(p + ".out.xml", doc);                              // <?xml version="1.0" encoding="UTF-8"?> and indent 2
    debug.print(xml.stringify(doc, 0));                          // single line
}
```

* **`XmlNode`:** `type` (`"element"`, `"text"`, `"cdata"`, `"comment"`); for an element, `name` (`ns:item` if there is a prefix), `attributes` (`Map<string, string>`; in the order written), `children` (a copy of the array of child nodes), and `childCount`; for text, CDATA, and comments, `value`; and `isElement`.
  * **Attributes:** `attr(name, fallback = "")`, `hasAttr(name)`, `setAttr(name, value)` (returns this node), `removeAttr(name)`.
  * **Text:** `text` is the descendants' text and CDATA joined together (comments are not included; for a node that is not an element, `value`). Assigning to it replaces the children with that one string. `childText(path, fallback = "")` is `element(path).text` (`fallback` if there is no such element).
  * **Searching:** `elements(path = "*")` is an array of child elements, and `element(path)` is the first of them (`null` if none). `path` can be joined with `/` to specify grandchildren and below (`"order/item"`). `descendants(name = "*")` returns the descendant elements in document order. `"*"` matches any name, and a name without a prefix is also compared with the names with their prefixes removed (`"item"` also matches `<ns:item>`; namespace URIs are not examined).
  * **Modifying:** `addElement(name, text = "")` (returns the added element), `addText(text)`, `addCData(text)`, `addComment(text)`, `append(node)` (these return this node), and `remove(node)` (`true` if it was removed).
* **`xml.element(name, text = ""): XmlNode`:** Creates an element (the root of a new document, or an element to `append` later).
* **`xml.parse(text): XmlNode`:** Parses and returns the root element. The XML declaration, `<!DOCTYPE>` (including the internal subset), processing instructions, and comments outside the root are skipped. The entity references `&lt;` `&gt;` `&amp;` `&quot;` `&apos;` and the character references `&#…;` / `&#x…;` are turned back into characters (other entity references, and character references beyond the Unicode range (`0x10FFFF`), are left as they are). Text nodes that consist only of whitespace (line breaks and indentation) are discarded. Errors such as a mismatched end tag are errors with the line and column.
* **`xml.stringify(node, indent = 2, declaration = false, encoding = "utf8"): string`:** Writes out. `indent` is the number of indentation spaces (0 means no line breaks). Inside an element that has text or CDATA as children, no indentation is added so that the text does not change (`<name>a<b>b</b>c</name>` is one line). An element with no children is `<a/>`. `&` `<` `>` in text, and `"`, line breaks, and tabs in attribute values, are turned into references. With `declaration`, an XML declaration is added at the start (`encoding` is the name for `encoding`: `UTF-8`, `Shift_JIS`, `EUC-JP`, `ISO-2022-JP`, `UTF-16`).
* **`xml.read(p, encoding = "auto"): XmlNode`:** With `encoding` `"auto"`, the encoding is decided in this order: the BOM, the `encoding` of the XML declaration (`Shift_JIS`, etc.), and whether the bytes are valid UTF-8.
* **`xml.write(p, node, indent = 2, encoding = "utf8")`:** Writes with an XML declaration.
* **VBA:** `XmlNode` is a class module (children are held in an array whose capacity doubles, and `children` returns a copy of it), and the functions are emitted to `RAS_Xml`.

#### 15.4.8 Timing (`console.time` / `timeLog` / `timeEnd`)

```typescript
console.time("Totals");
// …
console.timeLog("Totals");     // Totals: 125.0ms (keeps timing)
console.timeEnd("Totals");     // Totals: 310.0ms (ends)
```

* If the label is omitted, it is `"default"`. The time elapsed since `console.time` is written in the form "label: 12.3ms" to the Immediate window (`Debug.Print`; the debug console in debug runs). `timeEnd` ends that label. For a label that was not started: "Timer 'label' does not exist".
* In VBA, the runtime's `RAS_ConsoleTime` / `RAS_ConsoleTimeLog` are used (measured with `Timer`; resolution of a few milliseconds; it works across midnight).


---

## 16. Editor support (IntelliSense) and documentation comments

### 16.1 Documentation comments (JSDoc style)

Documentation comments use the JSDoc style (`/** ... */`).

```typescript
/**
 * Returns the last row of the given column.
 *
 * Returns `1` for an empty column.
 * @param col Column number (1-based; matches Excel's column numbers)
 * @returns The row number of the last row
 * @example
 * const last = Sheet1.lastRow(2);
 * @see {@link firstEmptyRow}
 */
export function lastRow(this: Excel.Worksheet, col: int = 1): int { ... }
```

#### 16.1.1 Targets

A `/** */` written immediately before a declaration is treated as that declaration's documentation. The declarations are functions, extension methods, classes, class members, interfaces, module-level `const` / `let`, external functions declared with `declare`, and declarations in type definitions (`.d.ras`).

#### 16.1.2 Supported tags

| Tag | Purpose |
|---|---|
| (body) | The summary. The first paragraph is shown as the summary in the completion list, and the full text in quick info. Markdown can be used |
| `@param name description` | Describes an argument. Shown as the description of that argument in parameter info |
| `@returns description` | Describes the return value |
