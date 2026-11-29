## 8. Optimization: inline expansion and automatic expansion in loops

Function calls carry a large overhead in VBA (especially when arguments are `Variant` or the call crosses modules). RAS reduces calls with the following two mechanisms.

### 8.1 The `inline` keyword (explicit inlining)

```typescript
inline function clamp(v: double, lo: double, hi: double): double {
    return v < lo ? lo : (v > hi ? hi : v);
}
```

* Every call to an `inline` function is expanded into the caller. It is always expanded regardless of the optimization level (except at `-O0`, where debuggability takes priority and a normal call is made).
* For `export inline function`, a normal function definition is also emitted so that it can be called from other modules and from the macro list. A non-exported inline function does not have its definition emitted at all (all calls are already expanded).
* Direct or indirect recursion is a compile error.
* `noinline function` suppresses automatic expansion (§8.2).

### 8.2 Automatic expansion in loops

At `-O1` and above, calls inside a loop body (including nested loops) that satisfy all of the following are expanded automatically.

* The callee is a RAS function in the same project and its source is available
* It is not recursive and not `noinline`
* The cost of its body (number of HIR nodes) is at or below the threshold (`-O1`: 40, `-O2`: 120; configurable in `ras.toml`)
* The callee contains no `On Error Resume Next`-style try, no `Static`-equivalent state, and no `using` (if it did, the error state of the expanded code would leak into the caller)
* The callee does not reference a `Private` module variable or function of another module (it would not be visible from the expansion site)
* The expansion does not bring the calling procedure close to VBA's 64KB limit (§13.8; if it would, expansion is stopped and a Hint is shown)

Calls outside loops are expanded only at `-O2` and only when the body is very small (cost 10 or less).

### 8.3 Semantics of expansion (guarantees)

After expansion, the evaluation order, side effects, and by-value / by-reference semantics of the source are preserved exactly.

* **By-value arguments:** The actual argument is evaluated exactly once and assigned to a temporary variable. However, if the actual argument is a "simple variable or literal without side effects" and the formal parameter is not reassigned in the body, it is substituted directly and the temporary variable is omitted.
* **`byref` arguments:** Substituted with the actual argument's lvalue. If the lvalue's subscripts contain expressions (such as `a(f(i))`), the subscripts are first evaluated into temporary variables and fixed.
* **Local variables:** Renamed to `ras_inl{N}_{name}`, their declarations are hoisted to the top of the calling procedure, and they are explicitly initialized at the expansion site (§13.1).
* **Early `return`:** A `return` that is not at the end of the body is converted into an assignment to the result variable plus a `GoTo` to a label `RAS_InlEnd_{N}` that is unique per expansion.
* **Calls within expressions:** When a call to be expanded appears inside an expression, the compiler converts that statement to A-normal form (ANF) and expands it into a sequence of statements while preserving the evaluation timing of short-circuit evaluation (`&&`, `||`), the ternary operator, and loop conditions. A call inside a loop condition is converted to the form `Do ... If Not cond Then Exit Do ... Loop`.

### 8.4 Code conversion example

**RAS code:**
```typescript
for (let i = 0; i < n; i++) {
    total += clamp(values[i], 0, 100);
}
```

**Output VBA code:**
```vba
    For i = 0 To n - 1
        ' @inline clamp (util.ras:1)
        If values(i) < 0 Then
            ras_inl1_ret = 0
        ElseIf values(i) > 100 Then
            ras_inl1_ret = 100
        Else
            ras_inl1_ret = values(i)
        End If
        total = total + ras_inl1_ret
    Next i
```

### 8.5 Other loop optimizations

* **Converting `for` to `For...Next`:** `for (let i = a; i < b; i++)` is converted to `For i = a To b - 1` when `i` and `b` are not modified in the body and the step is constant (VBA's `For` evaluates the upper bound only once, so the compiler verifies the conditions under which this matches JS's per-iteration evaluation). When the conditions are not met, it is converted to `Do While`.
* **Loop-invariant hoisting:** `arr.length`, `obj.count`, and property chains on the same object (such as `ws.range("A1").font`) that can be determined to be invariant inside the loop are saved to temporary variables before the loop. A COM object's properties are considered invariant only when there is no write, method call, or unknown function call on that object inside the loop.
* **`With` blocks:** Consecutive member accesses on the same object expression are converted to `With`.
* **String concatenation:** `s += ...` inside a loop is automatically converted to the runtime's string buffer (a scheme that reserves space with `Space$` and writes into it with `Mid$`) (`-O2`).
* **Functions with `$`:** `Left`, `Mid`, `Trim`, etc. are emitted as the `$` versions that return a `String` type (`Left$`, etc.).

---

## 9. Automatic bulk conversion between Range and 2D arrays

Reading and writing cells one by one costs one COM call each time and is extremely slow. RAS detects cell-access patterns in loops and automatically converts them to **bulk transfers between a Range and a 2D array**.

### 9.1 Writing (loop → array → bulk assignment to Range)

**RAS code:**
```typescript
const ws = Sheet1;
for (let r = 2; r <= last; r++) {
    for (let c = 1; c <= 5; c++) {
        ws.cells(r, c).value = r * c;
    }
}
```

**Output VBA code:**
```vba
    If last >= 2 Then
        ReDim ras_buf1(0 To last - 2, 0 To 4)
        For r = 2 To last
            For c = 1 To 5
                ras_buf1(r - 2, c - 1) = r * c
            Next c
        Next r
        ws.Range(ws.Cells(2, 1), ws.Cells(last, 5)).Value = ras_buf1
    End If
```

### 9.2 Reading (bulk fetch of a Range → array reference)

**RAS code:**
```typescript
let sum = 0;
for (let r = 2; r <= last; r++) {
    sum += ws.cells(r, 1).value;
}
```

**Output VBA code:**
```vba
    If last >= 2 Then
        ras_src1 = RAS_Read2D(ws.Range(ws.Cells(2, 1), ws.Cells(last, 1)))
        For r = 2 To last
            sum = sum + ras_src1(r - 2, 0)
        Next r
    End If
```

`RAS_Read2D` absorbs the VBA trap that "`.Value` of a single-cell Range returns a scalar, not an array", and always returns a **0-based** 2D array.

### 9.2.1 Subscript rules (0-based)

* All RAS arrays are 0-based (§13.3), and 2D arrays derived from a Range are no exception. For both the automatic conversion (§9.1, §9.2) and the explicit API (§9.4), the subscripts visible to RAS code are 0-based `[row - first row][column - first column]`.
* **Zero-copy rebasing:** The array returned by `Range.Value` is 1-based. Copying the elements again would carry a non-negligible cost for large ranges, so `RAS_Read2D` does not copy the array body; it directly rewrites the `SAFEARRAY` descriptor's `rgsabound[].lLbound` to 0 (using `RtlMoveMemory`. Obtaining the `SAFEARRAY*` inside a `Variant` and the 32-bit / 64-bit difference in offsets within the descriptor are emitted for both, following the rules in §11).
  * The rewrite is done only when `cLocks = 0`, `cDims = 2`, and neither `FADF_STATIC` nor `FADF_FIXEDSIZE` is set in `fFeatures`. When the conditions are not met, it falls back to copying the elements.
  * In the write direction no conversion is needed, because assigning to `Range.Value` accepts a lower-bound-0 array as is.
* **Single row / single column:** A one-column Range is also treated as a 2D array (`n × 1`). When you want a 1D array, use `range.toColumn()` / `range.toRow()` (these involve a copy).

### 9.3 Conditions for applying the conversion

The compiler converts automatically only when all of the following are satisfied (otherwise it does not convert and shows the reason as a Hint).

1. **The target sheet expression is invariant within the loop** (a `const` variable, a code name, or an object fixed outside the loop).
2. **The subscripts are linear expressions of the induction variable** (the forms `r + k`, `c - k`, where `k` is loop-invariant), and the rectangular region is statically determined from the loop range (before the loop starts).
3. **The property accessed is one of `value` / `value2` / `formula` / `formulaR1C1`**, and the same property is used before and after the conversion (`.Value` is never silently changed to `.Value2`, because dates and currency values would change).
4. **There are no other operations on the same sheet inside the loop:** no formatting changes, `Select`, row/column insertion or deletion, other cell accesses, or unknown function calls that might touch the sheet (calls that could not be expanded, `Application.Run`, COM method calls).
5. **For writes, every cell in the rectangle is written unconditionally** (no conditional writes, `continue`, or `break`). Bulk-writing partial writes would overwrite the formulas of the cells that are not written with values.
6. **The written region is not read back in the same loop** (reading back is allowed only when it can be replaced by an array reference).
7. **There is no early exit by `break` / `return` / exception** (for writes; reads may exit early).

### 9.4 Explicit control

* Attaching `@bulk` to a loop converts it while ignoring, at the user's responsibility, some of conditions 4–6 (those that the side-effect analysis conservatively judged unacceptable). If condition 5 is not met, use the approach of first reading the existing contents with `.Formula` and then writing them back.
* `@nobulk` suppresses the conversion.
* Explicit APIs are also provided:
  * `range.toArray(): any[][]` — always a 0-based 2D array (§9.2.1)
  * `range.fromArray(arr)` — resizes the Range to the array size and assigns in bulk (the array's lower bound does not matter)
  * `sheet.usedTable(): any[][]` — fetches the used range in bulk

#### 9.4.1 A range extended up, down, left, and right (`extend`)

`range.extend(up?: int, down?: int, left?: int, right?: int): Excel.Range` returns a range with `up` rows added above, `down` rows below, `left` columns to the left, and `right` columns to the right (saving the trouble of combining `Offset` and `Resize`).

```typescript
const r = Sheet1.range("B3:C3");
r.extend(1, 1, 1, 1);          // A2:D4
r.extend(down: 2);             // B3:C5 (named argument; §3.3)
r.extend(left: 1, right: 2);   // A3:E3
r.extend(undefined, 1);        // B3:C4 (undefined leaves that side unspecified)
Sheet1.range("A1:D4").extend(-1, -1, -1, -1);   // B2:C3 (negative numbers shrink)
```

* **Arguments:** All can be omitted, and an omitted side is 0 (not extended). Each takes an `int` and can be passed either by named argument (`up` / `down` / `left` / `right`) or by position. A nonexistent argument name is `E0412`, and 5 or more arguments is `E0402`.
* **The original range:** Not changed (a new `Range` is returned). The number of rows and columns is counted on the first area (same as `Resize`).
* **Out of bounds:** If the result goes past the edge of the sheet or the number of rows or columns becomes 0 or less, it is run-time error 1004 (same as Excel's `Offset` / `Resize`). It is not clipped at the edge.
* **Transpilation:** Calls the runtime's `RAS_RangeExtend(rng, up, down, left, right)` (`rng.Offset(-up, -left).Resize(rng.Rows.Count + up + down, rng.Columns.Count + left + right)`). The range expression is evaluated only once.
* **Editor:** Completion, hover, and parameter info show the signature and a description of each argument, and the named-argument names (such as `up:`) are completed.

#### 9.4.2 A range specified by row and column numbers (`ws.range(top, left, bottom, right)`)

The `range` of `Excel.Worksheet` can also be called with four row/column numbers. `ws.range(top, left, bottom, right)` returns the range from the cell (`top`, `left`) to the cell (`bottom`, `right`).

```typescript
Sheet1.range(2, 4, 8, 9);              // D2:I8
Sheet1.range(1, 1, last, 0cE);         // A1:E{last} (can be combined with column-number literals, §2.2)
```

* **Arguments:** All four are `int` (none can be omitted). Calls with 1 or 2 arguments work as before (`range("A1")`, `range("A1", "B2")`), and 3 arguments is an error (`E0402`).
* **Out of bounds:** A number of 0 or less, or beyond the number of rows or columns of the sheet, is run-time error 1004 (same as `Cells`). Even if top/bottom or left/right are reversed, the result is the range containing the two cells (same as `Range(Cell1, Cell2)`).
* **Transpilation:** Emits `ws.Range(ws.Cells(top, left), ws.Cells(bottom, right))`. The sheet expression is evaluated only once (if it is not a variable or code name, it is put in a temporary variable).
* **Editor:** Hover and completion details show `range(top: int, left: int, bottom: int, right: int): Excel.Range` as the other way to call it (parameter info is in §16.2).


#### 9.4.3 The bottom-right cell of a range (`lastCell`)

`range.lastCell: Excel.Range` is a read-only property that returns the bottom-right cell of a range (the cell in the last row and last column).

```typescript
const last = Sheet1.usedRange.lastCell;           // bottom-right cell of the used range
const lastRow = Sheet1.usedRange.lastCell.row;    // last used row
Sheet1.range("B3:D9").lastCell;                   // D9
```

* **Multiple areas:** The bottom-right cell of the first area (counted on the first area, like `Rows.Count` / `Columns.Count`). For a single cell, the cell itself.
* **Misuse:** Calling it with `()` (`lastCell()`) is `E0382`, and assigning to it is `E0325`. Properties of the returned cell can be assigned to (`lastCell.value = 1`).
* **Transpilation:** Calls the runtime's `RAS_LastCell(rng)` (`rng.Cells(rng.Rows.Count, rng.Columns.Count)`). The range expression is evaluated only once.
* **Editor:** Shown as a property in completion and hover.

### 9.5 Extension methods for Range, sheet, and workbook (bundled library) (added in v0.9)

Frequently written Excel macro tasks — finding a table's headings, following merged cells as a single cell, counting the last row, and reading and writing a table by selecting columns by heading — are provided as extension methods of the bundled library (§3.2.4; usable without an import). Names and arguments match the APIs of xljs (`cool0707/xljs`) that do the same thing (`sheet.find` / `findAll`, `lastRow`, `pick` / `untilBlank` of `toRowObjects`, `book.sheet`, `book.copySheet`).

| Member | Description |
|---|---|
| `ws.find(what, match?, strict?, visibleOnly?, order?): Excel.Range` | The first matching cell in the sheet (`null` if none) |
| `ws.findAll(…)` / `range.findAll(…): Excel.Range[]` | All matching cells |
| `ws.findByHeaders(column, row, strict?, visibleOnly?)` / `range.findByHeaders(…)` | The cell where a column heading and a row heading intersect |
| `range.stepOffset(rows?, columns?, visibleOnly = true)` | The cell moved to, counting a merged cell as one and skipping hidden rows and columns |
| `range.stepResize(rows = 1, columns = 1, visibleOnly = true, withinBorders = false)` | The range extended with the same way of counting |
| `ws.lastRow(skipBlank?)` / `ws.lastColumn(skipBlank?)`, `range.lastRow(…)` / `range.lastColumn(…)`: `int` | The number of the last row / column with a value or formula (0 if none) |
| `cell.readTable(pick?, untilBlank?): cellValue[][]` | The table data starting from the top-left cell of the heading row |
| `cell.writeTable(values, pick?)` | Writes below the table's headings |
| `book.sheet(name)` / `book.copySheet(sheet, name?, before?, after?)` | Returns a sheet by name or regular expression / copies a sheet |
| `workbooks.opened(path)` / `workbooks.ensureOpen(path, readOnly?, updateLinks?)` | The open workbook / opens it if it is not open |

#### 9.5.1 Finding (`find` / `findAll` / `findByHeaders`)

```typescript
const name = Sheet1.find("氏名");                          // also matches "氏　名" (with a full-width space)
const total = Sheet1.find(/^Total/);                        // regular expression
const codes = Sheet1.columns(1).findAll(/^A-\d+$/, visibleOnly: true);
const april = Sheet1.findByHeaders("Apr", "Sales");         // the cell where the column heading "Apr" and the row heading "Sales" intersect
```

* **Cells searched:** Cells that have a value (for a sheet, its used range; for a range, the used range within it). A merged cell is found only once, as its top-left cell (because the cells other than the top-left one have empty values). Cells with error values are not found. A range made of multiple areas is searched in area order.
* **`what`:** A string is compared with the cell's text (for a number or date cell, both the value converted to text (`"1200"`) and the displayed text (`"1,200"`)). A regular expression (`VBScript.RegExp`, §2.8) is applied to the cell's text. A number or date is compared by value (`CDbl`), and a boolean with the value of a boolean cell.
* **`match`:** `"whole"` (default; the whole cell) or `"partial"` (part of the cell). Any other string is an exception.
* **`strict`:** With `false` (default), strings are compared after converting full-width to half-width, upper case to lower case, and removing whitespace (full-width spaces, tabs, line breaks) (`StrConv(…, vbNarrow)`; katakana also becomes half-width). A regular expression is applied to the original text, and if it does not match, also to the text with full-width converted to half-width. With `true`, they are compared as is.
* **`visibleOnly`:** If `true`, cells whose row or column is hidden (including rows hidden by a filter) are excluded. The default is `false`.
* **`order`:** `"rows"` (default; row by row, from the left) or `"columns"` (column by column, from the top).
* **`findByHeaders(column, row)`:** In the range (sheet), searches for the heading `column` in row-by-row order and the heading `row` in column-by-column order, and returns the cell where the column of `column` and the row of `row` intersect. `null` if either is missing.
* **`find` on a Range:** Because Excel has `Range.Find`, searching within a range is done with `findAll` (the first one is `findAll(…)[0]`, or Excel's `find`).

#### 9.5.2 Following cells (`stepOffset` / `stepResize`)

```typescript
const value = Sheet1.find("Name").stepOffset(0, 1).value;   // right of the heading (one to the right even for a merged input field)
const body = Sheet1.find("Details").stepOffset(1, 0).stepResize(5, 3);
const box = Sheet1.range("B2").stepResize(10, 10, withinBorders: true);   // only inside the border frame
```

* **How it counts:** A merged cell is counted as one cell (if `A1:B1` is merged, one column to the right of A1 is C1), and if the cell reached is a merged cell, its top-left cell is returned. With `visibleOnly` (default `true`), hidden rows and columns are skipped without being counted. Unlike `Offset` / `Resize`, this lets you move as things look on screen even in forms with merged cells and hidden rows and columns.
* **`stepOffset(rows, columns)`:** Moves one step at a time, columns first and then rows. If the range has multiple cells, the result is the range combining each moved cell (`Union`). Going outside the sheet is run-time error 1004.
* **`stepResize(rows, columns)`:** The range combining the cells reached by moving `columns` cells to the right and `rows` cells down from the range's top-left cell (or the top-left of it, if merged). Skipped rows and columns are not included (the result becomes multiple areas). With `withinBorders`, it extends only while the border frame continues: for cells to the right, while the top and bottom borders are the same as the first cell's and the left border is the same as the first cell's right border; for rows below, while the top border is the same as the first cell's bottom border and the left-edge and right-edge borders are the same as the first row's (color, line style, and weight are compared).

#### 9.5.3 Last row and last column (`lastRow` / `lastColumn`)

```typescript
const last = Sheet1.lastRow();                          // last row with a value or formula in the sheet
const lastA = Sheet1.columns(1).lastRow();              // last row of column A
const lastHead = Sheet1.rows(1).lastColumn();           // last column of row 1
const filled = Sheet1.columns(3).lastRow(skipBlank: true);   // do not count formulas that result in ""
```

* **Cells counted:** Cells that have a value or formula (`Find("*", LookIn:=xlFormulas, SearchDirection:=xlPrevious)`; formulas that result in `""` are also counted). Unlike `End(xlUp)`, hidden rows and rows hidden by a filter are also counted, and a column with nothing returns 0 (not 1). A merged cell with a value is counted up to the last row (column) of the merge. Cells with formatting only are not counted.
* **`skipBlank`:** Does not count cells whose value is empty or only whitespace (including full-width spaces) (including formulas that result in `""`).
* **Range:** Counted within the used range inside the range. A sheet's `lastRow()` is `usedRange.lastRow()`.

#### 9.5.4 Reading and writing a table (`readTable` / `writeTable`)

```typescript
// From the top-left cell of the heading row, read the table's columns selected by heading (a 2D array; the heading row is not included)
const rows = Sheet1.find("Code").readTable(["Code", /Amount|Sales/, null, 3], untilBlank: true);
// Below the headings, write columns selected by heading (other columns are left as they are)
Sheet2.range("A1").writeTable(rows, ["Code", "Amount"]);
```

* **The table:** The heading row runs from this cell (the top-left cell, for a range) to the right, up to just before the first empty cell. The data runs from the row below the headings to the last row (`lastRow`) of the table's columns. If there is no table, an array with 0 rows.
* **`pick`:** The columns to read (write) and their order. A heading string (like `find` with `strict: false`, it ignores differences between full-width and half-width, upper and lower case, and whitespace), a regular expression, a position from the left edge of the table (`int`; from 0), or `null` (an empty column when reading, skipped when writing). A heading that is not found is an exception (the message lists the table's headings). If omitted, all the table's columns.
* **`untilBlank`:** Treats a row in which all the table's columns are empty as the end of the table, and does not read what is below it (totals, notes).
* **`writeTable(values, pick)`:** Writes column `j` of `values` to the column `pick[j]`, starting immediately below the heading (one write per column). If `pick` is omitted, `values` is written as is from the left edge of the table (`fromArray`). `values` is a typed 2D array (`T[][]`).

#### 9.5.5 Sheets and workbooks (`sheet` / `copySheet` / `opened` / `ensureOpen`)

```typescript
const ws = thisWorkbook.sheet(/^\d{4}-\d{2}$/);        // the first worksheet whose name matches (null if none)
const next = thisWorkbook.copySheet(Sheet1, "May");     // copy right after the source sheet and give it a name
const src = workbooks.ensureOpen(path, readOnly: true); // the workbook if open, otherwise open it
const book = workbooks.opened("sales.xlsx");            // null if not open
```

* **`book.sheet(name)`:** A string is the worksheet with the same name. If there is none, compares ignoring differences between full-width and half-width, upper and lower case, and whitespace, and if exactly one matches, that sheet. A regular expression is applied to the name (and to the name converted from full-width to half-width), and the first matching sheet is returned. `null` if none. Chart sheets are not targeted.
* **`book.copySheet(sheet, name, before, after)`:** Copies with `Worksheet.Copy` and returns the copied sheet (not `ActiveSheet`, but the sheet at the position where it was placed). If `before` / `after` are omitted, the copy goes right after the source sheet for the same workbook, or at the end for another workbook. When `name` cannot be set (a sheet with the same name exists, or it contains unusable characters), the copied sheet is deleted without confirmation and that error is thrown.
* **`workbooks.opened(path)`:** Among the open workbooks, the one whose name (`Workbook.Name`) is the same as the last part of `path` (case-insensitive). Because Excel cannot open two workbooks with the same name, it is determined by name.
* **`workbooks.ensureOpen(path, readOnly, updateLinks)`:** Returns `opened(path)` if there is one, otherwise the workbook opened with `workbooks.open(path, updateLinks:, readOnly:)` (an exception if `path` is empty).

---

## 10. Controlling application state (one-line API)

A runtime API is provided that stops and resumes screen updating, events, automatic calculation, and so on in one line.

### 10.1 API list

| RAS | Description |
|---|---|
| `using _ = fastMode();` | Stops screen updating, events, automatic calculation, alert display, and status bar display, and restores the original state when leaving the scope (even on error) |
| `using _ = fastMode({ calc: false });` | Individual items can be excluded (`screen`, `events`, `calc`, `alerts`, `statusBar`, `cursor`). `interactive: false` additionally blocks user input (by default it is not blocked; §10.4.5) |
| `@fast export function f() {...}` | A decorator that applies `fastMode()` to the whole function |
| `suspendScreen()` / `resumeScreen()` | `ScreenUpdating` |
| `suspendEvents()` / `resumeEvents()` | `EnableEvents` |
| `suspendCalc()` / `resumeCalc()` | `Calculation` (`xlCalculationManual` ⇔ the original value) |
| `suspendAlerts()` / `resumeAlerts()` | `DisplayAlerts` |
| `suspendAll()` / `resumeAll()` | All of the above |
| `status("Processing 50%")` | Shows text in the `StatusBar` (reset to `False` when `fastMode` ends) |

### 10.2 Runtime behavior

* **Nesting support:** A depth counter is kept for each item. The original state is saved and the item is stopped only when the depth goes 0→1, and the saved state is restored only when it goes 1→0. Even if a function that uses `fastMode` calls another function that uses `fastMode`, screen updating is not resumed when the inner one ends.
* **Saves and restores the original state:** It does not always restore to `True` / `xlCalculationAutomatic`; it restores to the value before stopping.
* **Avoiding the calculation-mode trap:** Setting `Application.Calculation` while no workbook is open causes an error, so the runtime guards against it.
* **Guaranteed restoration on error:** `using` always restores via `finally`. In addition, the top-level handler at the macro entry (§12.3) resets all counters to 0 and restores the state, so an uncaught error cannot leave `EnableEvents = False` behind.

### 10.3 Code conversion example

**RAS code:**
```typescript
@fast
export function rebuildReport() {
    // ...
}
```

**Output VBA code:**
```vba
Public Sub rebuildReport()
    RAS_EnsureInit
    On Error GoTo RAS_Handler
    RAS_SuspendAll
    ' ... body ...
RAS_Finally_0:
    RAS_ResumeAll
    Exit Sub
RAS_Handler:
    RAS_ResetAppState
    RAS_ReportError "Report.rebuildReport", Err
End Sub
```

---

### 10.4 Automatic insertion of `DoEvents`

To keep Excel from showing "Not Responding" during long loops and to let the user interrupt with the Esc key, the compiler **automatically inserts `DoEvents`, thinned out, at places where things are likely to stall**. Users do not need to write `DoEvents`.

#### 10.4.1 Insertion points

It is inserted at the end of a loop (just before returning to the next iteration). The target is a loop that falls under any of the following.

* `while` / `do-while` / an infinite loop (`for (;;)`)
* A `for` / `for-of` whose iteration count is not determined until run time
* A `for` whose iteration count is known at compile time and is at or above the threshold (default 10,000)
* A loop whose body contains a COM call, file I/O, or a call to a function that contains a loop

Handling of nested loops:

* In principle it goes in the innermost target loop.
* However, if the innermost loop's iteration count is a small constant (such as `for (let c = 0; c < 5; c++)`), it goes in the next loop out.
* Only one place is used per nest of loops.

Outside loops, the standard library's `sleep(ms)` / `waitUntil(...)` split the wait into short pieces and call `DoEvents` between them.

#### 10.4.2 Thinning out

A single `DoEvents` call is heavy, so it is thinned out in two stages.

1. **Counter check (expanded inside the loop):** A check consisting only of one addition and a bit operation. The call to `RAS_Yield` is limited to once every N iterations.
2. **Time / input check (inside `RAS_Yield`):**
   * `DoEvents` is called only when a certain time (default 100ms) has passed since the previous `DoEvents`, or when `GetInputState()` reports pending input (mouse or keyboard).
   * `RAS_Yield` looks at the time elapsed since the previous call and adjusts N automatically. N is increased or decreased in powers of 2 so that it is called roughly every 10ms.

**Output VBA code (loop side):**
```vba
    Do While ras_cond1
        ' ... body ...
        ras_y1 = ras_y1 + 1&
        If (ras_y1 And ras_yieldMask) = 0& Then RAS_Yield
    Loop
```

**Output VBA code (runtime side, outline):**
```vba
Public Sub RAS_Yield()
    Dim now_ As Double
    now_ = RAS_TickMs()                ' GetTickCount value corrected for its 49.7-day wraparound
    RAS_AdjustYieldMask now_           ' raise or lower ras_yieldMask by the interval since the previous call
    If GetInputState() <> 0 Or now_ - ras_lastYield >= RAS_YIELD_MS Then
        ras_lastYield = now_
        DoEvents
    End If
End Sub
```

* `GetTickCount` returns a `Long`, so subtracting directly would overflow (error 6) at wraparound. The runtime converts it to `double` and corrects for the wraparound.
* The `Declare`s of `GetInputState` / `GetTickCount` are emitted for both 32-bit / 64-bit following the rules in §11.

#### 10.4.3 Where it is not inserted

* **Worksheet functions (UDFs, `@udf`) and functions that can be called from them:** Calling `DoEvents` during cell calculation causes recalculation inconsistencies or abnormal termination. This is determined with the call graph.
* **Event handlers (`@on`) and functions that can be called from them:** To prevent reentry during event processing. It is inserted if `@doevents` is attached.
* **`@init`, and a class's `Class_Terminate`**
* **Loops converted to the bulk transfer of §9:** After conversion they consist only of array operations and are often fast enough. If the iteration count is at or above the threshold, it is inserted following the rules of §10.4.1.

#### 10.4.4 Explicit control

* `@nodoevents`: Attach to a function or loop to suppress insertion.
* `@doevents`: Attach to a function or loop to force insertion.
* `yieldNow()`: Calls `RAS_Yield` right there.
* The `[doevents]` section of `ras.toml` sets whether it is enabled overall, the interval, and the count threshold (§15.2).
* The LSP shows the inserted places with CodeLens.

#### 10.4.5 Reentry and interruption during `DoEvents`

During `DoEvents`, user operations and events are processed, so the runtime automatically takes the following measures.

* **Preventing macro reentry:** A running flag `RAS_Busy` is kept. If another macro entry (§12.4) is called from a button or the ribbon while running, it is not executed, and "Processing" is shown in the status bar. Macros marked `@reentrant` are excluded.
* **Events:** If events are stopped by `events` of `fastMode`, no events occur. If they are not stopped, handlers of events that occur during `DoEvents` run as usual. However, reentry into a handler that is itself running is ignored by the reentry prevention of §12.2.
* **Interruption with the Esc key:** `Application.EnableCancelKey = xlErrorHandler` is set at the macro entry. If Esc is pressed during `DoEvents`, it reaches the top-level handler as error 18, which restores the application state, shows "Interrupted by user", and ends. `using` / `finally` also run on interruption. Interruption can be disabled with `@nocancel`.
* **Conflict with cell edit mode:** If the user starts editing a cell during `DoEvents`, later sheet operations may fail. Specifying `fastMode({ interactive: false })` (`Application.Interactive = False`) accepts no user input and only avoids redraw problems and "Not Responding".

## 11. 32-bit / 64-bit support for `declare` (external DLL functions)

### 11.1 Syntax

The TS `declare module` syntax is reused.

```typescript
declare module "user32" {
    function GetForegroundWindow(): ptr;
    @alias("GetWindowTextW")
    function GetWindowText(hWnd: ptr, lpString: wstr, nMaxCount: int): int;
}
declare module "kernel32" {
    function Sleep(dwMilliseconds: int): void;
    function GetTickCount64(): long;  // 64-bit only → §11.3
}
```

### 11.2 Types for declarations

| RAS type | VBA7 side | VBA6 side | Notes |
|---|---|---|---|
| `ptr` | `ByVal x As LongPtr` | `ByVal x As Long` | Handles and pointers |
| `int` | `ByVal x As Long` | same as left | |
| `short` | `ByVal x As Integer` | same as left | |
| `byte` | `ByVal x As Byte` | same as left | |
| `long` | `ByVal x As LongLong` | not available | |
| `float` | `ByVal x As Single` | same as left | |
| `double` | `ByVal x As Double` | same as left | |
| `wstr` | `ByVal x As LongPtr` | `ByVal x As Long` | `StrPtr(s)` is passed automatically on the calling side (for W-version APIs) |
| `astr` | `ByVal x As String` | same as left | ANSI string (for A-version APIs) |
| `byref T` | `ByRef x As T` | same as left | Output arguments and structures |

### 11.3 Output

For every `declare`, the compiler emits both the VBA7 form (PtrSafe, `LongPtr`) and the VBA6 form using conditional compilation.

```vba
#If VBA7 Then
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowText Lib "user32" Alias "GetWindowTextW" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
#Else
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextW" (ByVal hWnd As Long, ByVal lpString As Long, ByVal nMaxCount As Long) As Long
#End If
```

* Declarations that contain `long` are emitted only inside `#If Win64 Then`, and if called in a 32-bit environment they become a run-time error (or the alternative implementation specified with `@fallback`). The linter warns if one is called outside an `if (Platform.is64bit)` guard.
* A `Dim` of a `ptr`-typed variable in user code also emits `LongPtr` / `Long` separately with `#If VBA7` when VBA6 compatibility is enabled.
* `target.vba6 = false` in `ras.toml` omits the VBA6 output (default is `true`).
* For structures (`declare struct`), the compiler takes the alignment difference on 64-bit into account and prepares both computations, at compile time, for things such as `LenB` that depend on the pointer size.
* Frequently used APIs (`Sleep`, `GetTickCount`, `CopyMemory`, etc.) are provided by the standard library as `import { Sleep } from "win32";`, and only the ones used are emitted.

---

