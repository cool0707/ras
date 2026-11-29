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
