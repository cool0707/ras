## 14. Excel sync (live sync / offline writing)

### 14.1 Purpose and approach

* Even while Excel is running, a `.ras` save is reflected in the target workbook's VBA project within a few hundred milliseconds.
* The conventional "export to a file → `VBComponents.Import`" approach is slow because of disk I/O and one COM call per module. Instead, we use **bulk transfer through shared memory (a memory-mapped file), with an add-in inside Excel rewriting the code modules directly from the VBA side**.

### 14.2 Components

> **Implementation note (current version):** The current implementation uses neither RASBridge nor shared memory. ras (`ras sync` / `ras watch` / the sync thread of the LSP server) operates the VBE object model (`VBComponents`, `CodeModule`) directly through COM. The connection (step 1 of §14.3), the application rules (§14.6), and the handling of drift (§14.7) are as described in this section and the following ones; read "Bridge" as "ras's sync thread". The transfer through shared memory (§14.4) and the Bridge-side polling (§14.5) will be added later as a speed-up of the same rules.

* **`ras watch` (or the sync thread inside the LSP server):** Detects changes, builds incrementally, and writes the diff to shared memory.
* **RASBridge.xlam:** An Excel add-in installed by `ras setup` (written and built with RAS itself). It reads shared memory, rewrites the `VBProject`, and writes the result back to shared memory.
* **Prerequisite:** "Trust access to the VBA project object model" must be enabled. `ras setup` sets it with the user's consent.

### 14.3 Connection

1. Find the workbook given in the `workbook` key of `ras.toml` (full path) by enumerating the running Excel instances from the COM ROT (Running Object Table). Multiple instances are supported.
2. If it is found, create the shared memory `Local\RAS.<workspaceId>` (`workspaceId` is generated from the workbook's full path and a random session token) and call `Application.Run "RASBridge.xlam!RAS_Connect", <name>, <token>` through COM.
3. If the workbook is not open: `ras watch` waits and connects when the workbook is opened (notified from RASBridge's `Application.WorkbookOpen` event). `ras pack` writes directly to the file (§14.9).

### 14.4 Shared memory layout

```
Offset  Size  Contents
0       4     magic "RAS1"
4       4     protocol version
8       8     writer sequence number (incremented by ras)
16      8     acknowledged sequence number (incremented by the Bridge)
24      4     state (0=empty, 1=sent, 2=applying, 3=done, 4=failed)
28      4     payload length (bytes)
32      ...   payload
```

* The default size is 64 MB (changeable in `ras.toml`).
* The payload is UTF-16LE. On the VBA side it is copied with `OpenFileMappingW` / `MapViewOfFile` / `RtlMoveMemory` directly into the `StrPtr` area of a `String` allocated with `Space$(n)`, so the string conversion cost is almost zero.
* The payload is a sequence of per-module records: `{operation (create/update/delete), module kind, module name, content hash, body}`.

### 14.5 Notification

* **Push (primary):** After writing, ras calls `Application.Run "RASBridge.xlam!RAS_Pull"` through COM. If the call is rejected because Excel is in cell-edit mode or showing a modal dialog (`RPC_E_CALL_REJECTED`, etc.), it is retried with exponential backoff.
* **Polling (secondary):** The Bridge checks only the sequence number every second with `Application.OnTime`, so nothing is missed even if pushes keep failing.
* Only a short notification is sent through COM; the code itself is always passed through shared memory.
* The macro name passed to `Application.Run` must always carry the workbook name, in the form `'<workbook name>'!<procedure>` (a `'` in the workbook name is doubled to `''`). Without it, error 1004 occurs when another workbook is active.
* `Application.Run` does not return while a modal dialog is displayed. The caller must always combine it with the dialog monitoring of §14.10.6 and report the contents of the dialog.

### 14.6 Application by the Bridge

* **Standard modules and existing class modules:** `CodeModule.DeleteLines 1, CountOfLines` → `CodeModule.AddFromString body`. Do not use `VBComponents.Remove` → `Import` (`Remove` is deferred until the macro ends, so re-creating a module with the same name leads to the trap of getting a different name such as `Module11`).
* **Always delete all lines before writing, even for new modules:** On PCs where the VBE option "Require Variable Declaration" is enabled, a module created with `VBComponents.Add` already contains one `Option Explicit` line (it is empty on PCs where the option is disabled). Calling `AddFromString` as is would duplicate the `Option Explicit` of the generated code and cause a compile error. So, whether the module is new or existing, if `CountOfLines > 0`, call `DeleteLines` before writing. This does not depend on the user's VBE settings.
* **New classes and classes involving attribute changes:** `AddFromString` cannot set `Attribute` lines (`VB_PredeclaredId`, etc.), so only in this case the module is `Import`ed through a temporary file. The temporary file is written with **CRLF** and the **ANSI code page of the running Windows** (`GetACP()`, not `target.codepage`). A `.cls` with LF only is imported as a standard module, and a different code page garbles the text (§13.7).
* **Check the result of `Import` / `Remove`:** If the component name after `Import` differs from the requested name (for example because a component with the same name remained and the new one became `Foo1`), delete the imported component and treat it as a failure. If `Remove` fails, do not proceed to `Import`.
* **Document modules (`ThisWorkbook`, sheets):** As with standard modules, delete all lines of the code module, then write the code generated from the corresponding file (§12.2). (`Attribute` lines do not appear in the `CodeModule`, so they stay unchanged.) The RAS-managed region that rewrote only part of a module (`'--- RAS BEGIN ---` / `'--- RAS END ---`) has been removed.
  * **Files without code:** A module with a `RAS-GENERATED` line (one RAS generated earlier) has all its lines deleted and becomes empty.
  * **Sheets without a file:** Among modules with a `RAS-GENERATED` line, one that this project's sync wrote earlier (`build/sync/<code name>.vba` exists; §14.7.3) is regarded as having had its file deleted, and all its lines are deleted so it becomes empty. Any other is regarded as belonging to a duplicated sheet (`Worksheet.Copy` also duplicates the module's code), and the source file is duplicated (§14.7.2). If the source cannot be determined, the module is left as is without writing, and shown in the sync result (the code is never deleted).
  * **Modules with hand-written code remaining:** A module with no `RAS-GENERATED` line that has code other than `Option` statements and comments first becomes a candidate for import (§14.7.1). If import is disabled, or the corresponding file already has code so it cannot be imported, it is an error just like a hand-written standard module with the same name, and nothing is written (specifying overwrite replaces it; §14.9.3). A module whose corresponding file has no code and which has no boilerplate to add (§12.3) is left as is.
  * **Modules written by RAS v0.9 or earlier:** The managed region (`'--- RAS BEGIN ---` to `'--- RAS END ---`) is removed together with its contents, and then the rules above are applied (if code remains outside the region it is hand-written code; if not, it is a module without code).
* **Differential application:** A module whose content hash equals the current hash on the Excel side (computed and cached by the Bridge with `RtlComputeCrc32`) is skipped.
* **Atomicity:** When one sync updates multiple modules, the Bridge keeps the bodies from before the application and restores them if it fails midway.
* **Not applied while running or in break mode:** Rewriting code during macro execution or break mode causes a state reset or abnormal termination, so the Bridge defers application until Excel is idle and returns the status "pending".
* **Compile check after application (optional):** If `sync.compileCheck = true` in `ras.toml`, the Bridge runs the VBE's "Compile VBAProject"; if there are errors, it converts the locations to RAS-side positions with the source map and shows them in VS Code as diagnostics.
  * The compile command is looked up in the VBE **menu bar** with `FindControl(Id:=578)` (it is not necessarily on the "Debug" toolbar). A control that is disabled (`Enabled = False`) means "already compiled", not a failure.
  * A compile error appears as a modal dialog in the VBE, so run it under the dialog monitoring of §14.10.6. Before closing the dialog, read the module and line from the VBE selection (`ActiveCodePane.GetSelection`). Even if they cannot be read, the closing of the dialog and the classification of the result do not change.
* **Notification of state reset:** The status shows that rewriting the code resets the VBA state (global variables). `@init` (§12.3) reinitializes it at the next macro entry.

### 14.7 Excel → local direction (`--pull` / automatic)

* **RAS-managed modules:** One direction only (RAS → Excel). A `' RAS-GENERATED hash=<CRC32>` line is recorded at the top of the generated code. If it is edited in the VBE (hash mismatch), procedures and declarations added in the VBE are imported into the RAS files (§14.7.3), and other edits (rewriting or deleting generated code) are warned about as **drift**, letting the user choose among "overwrite with RAS", "show diff", and "save the VBE-side edits as `.vba.patch`". Generated code is not reverse-transpiled. Document modules (§12.2) are treated the same way: when a sheet module that RAS generated is edited in the VBE, added code is imported and everything else becomes drift.
* **Unmanaged modules (hand-written VBA, user forms):** Synchronized in both directions. They are saved in the `vba/` directory as `.bas` / `.cls` / `.frm` + `.frx`. The Bridge computes each module's CRC32 every 1 to 2 seconds and sends back only the changed ones through shared memory (the user form designer information `.frx` is binary, so it is `Export`ed through a temporary file only when a change is detected). It also syncs when the workbook is saved (`Application.WorkbookBeforeSave`).
* **Referencing unmanaged modules from RAS:** The public signatures of the VBA modules in `vba/` are analyzed so that they can be called from RAS with types (`import { Foo } from "vba:Module1";`).

> **Implementation note (current version):** Two-way sync of unmanaged modules (saving to `vba/` and detecting changes) and the `vba:` import are not implemented. Instead, on every sync, the workbook's hand-written VBA is converted to RAS, imported into the project, and moved under RAS management (§14.7.1).

#### 14.7.1 Importing hand-written VBA (moving to RAS management) (added in v0.9)

Live sync (`ras sync`, `ras watch`, the VS Code language server) and `ras pack` read the workbook's VBA project before writing, convert the hand-written code that RAS does not yet manage into RAS, and import it into the project. This feature moves an existing workbook as is into a RAS project, and can be disabled with `[sync] pull-unmanaged = false` in `ras.toml`.

| In the workbook | Imported into | Condition |
|---|---|---|
| Standard module `Module1` | `src/Module1.ras` | No `RAS-GENERATED` line, and it has code. The project has no module (file) with the same name |
| Hand-written code in the module of sheet `Sheet1` / `ThisWorkbook` | `objects/Sheet1.ras` / `objects/ThisWorkbook.ras` (§12.2) | No `RAS-GENERATED` line, and it has code (modules with only `Option` statements and comments are excluded). The corresponding file does not exist, or exists without code (a file left as created by §14.7.2 is replaced with the imported content) |
| User form `frmInput` created in the VBE | `forms/frmInput.form.json` and `forms/frmInput.ras` (same as §14.11.6) | No marker line (`' RAS-FORM`). `forms/` has no file with the same name |
| Class module `Equipment` | `export class Equipment` in `src/Equipment.ras` | No `RAS-GENERATED` line, and it has code. The project has no module (file) with the same name |

* **Class modules:** Module variables become fields (`Private` becomes `private`), procedures become methods, `Property` becomes accessors (§3.6), and `Class_Initialize` becomes `constructor()`. Unqualified references inside the class get `this.`. Constants and enums are placed before the class (at the top level of the file). Because the file name equals the class name, the name of that file's standard module becomes `Equipment_` (§12.1.1). Custom events (`Event` / `RaiseEvent`) become an `event` declaration and its invocations (§12.2.2). `Class_Terminate` and `Implements` are not supported (`// TODO(VBA):`).
* **What stays VBA:** What cannot be written in RAS (`Declare`, declarations and procedures enclosed in `#If … #End If`, procedures containing statements that cannot be converted, and procedures that do not compile even after conversion) is not left as `// TODO(VBA):` but imported as is, as a `vba` block (§14.7.4).
* **Conversion:** The same VBA → RAS conversion as `ras form pull` (§14.11.6) is used. In standard modules, `Public` (or omitted) procedures, variables, constants, and enums are `export`ed, and `Private` ones stay inside that module. For references among the modules being imported, unqualified calls become `import`s (`Total(1)` → `import { Total } from "src/Module1"`). Calls qualified with the module name (`Module1.Total(1)`) are used as is without an `import` (§12.1.2).
* **Sheets and `ThisWorkbook`:** Converted into the module's file (§12.2). They are not moved to standard modules, so calls to `Sheet1.Foo` from other modules and macro names registered on buttons (`Sheet1.Foo`) keep working as they are.
  * Event procedures (`Worksheet_Change`, `Workbook_Open`, etc.) become functions with `@on("Worksheet.Change")` / `@on("Workbook.Open")`.
  * `Me` becomes `this`. Members of the sheet (workbook) used without qualification (`Range("A1")`, `Cells(1, 1)`, `Name`) get `this.` (`this.range("A1")`; in VBA, `Range` inside a sheet module refers to that sheet).
  * `Public` procedures become `export function`.
  * Event procedures of ActiveX controls on a sheet (`CommandButton1_Click`) become functions with `@on("CommandButton1.Click")`, and references to the control (`Me.CommandButton1`, unqualified `CommandButton1`) become `this.CommandButton1` (§12.2.1).
  * `Private WithEvents app As Application` becomes the variable `let app: Excel.Application;`, and its event procedures (`app_SheetChange`) become functions with `@on("app.SheetChange")` (§12.2.2).
  * Things treated as not convertible (TODO): events that `@on` does not handle (`Workbook_SheetPivotTableUpdate`, etc.), and things that cannot be written in a document module file, such as `Public` variables and constants (`E0650` in §12.2).
* **Code written later in the VBE:** If code is written in the VBE in a sheet that had no RAS code (a sheet with no file, or with a file without code), it is imported at the next sync according to the rules above. Code added in the VBE to a module that has RAS-generated code is imported by §14.7.3.
* **Module names:** The VBA name of an imported module is determined by the file name (§12.1.1). A name containing `_` such as `mod_Util` becomes `ModUtil`, and the workbook's `mod_Util` is deleted when replaced. If a name collides with another module or sheet, it is not imported (a message is shown). The modules of sheets and `ThisWorkbook` are imported into a file named after the code name, without renaming (`Sheet_Data` → `objects/Sheet_Data.ras`).
* **Original VBA:** The code at the time of import is saved to `vba/<name>.bas` (`.cls` for sheets, `.frm` for forms) as UTF-8 with LF (excluding the RAS-managed region of v0.9 or earlier).
* **Form design:** Live sync reads the `.frm` / `.frx` written out with `VBComponent.Export` (including changes Excel has not saved). `ras pack` reads from the workbook file.

**Replacement:** The first line of an imported file gets the marker `// RAS-IMPORTED <name>`. Sync treats files with the marker as follows.

| Imported file | The workbook's hand-written code |
|---|---|
| Has no `// TODO(VBA):` line | Replaced with the code generated from that file (no overwrite option needed). Standard modules, forms, and sheet / `ThisWorkbook` modules are all replaced as a whole module |
| Has a `// TODO(VBA):` line | Left as is, not replaced. The module generated from that file is not written (for `ThisWorkbook`, the boilerplate to add (§12.3) is not written either). It is shown in the sync result as "not replaced" |

* If replacement happened with lines that could not be converted (§14.11.6) remaining, that processing would be lost from the workbook, so no replacement is made while `// TODO(VBA):` lines remain. Fix them and delete the `// TODO(VBA):` lines, and the next sync replaces the code.
* When replacement succeeds, the marker line is rewritten as a normal comment (`// ブックの VBA（<name>）から変換したファイルです。…` — "This file was converted from the workbook's VBA (<name>). …"). From then on it is treated as a normal RAS module. The number of lines does not change (so that the generated code with line numbers does not change).
* Imported files are included in the project build. If the conversion result has a compile error, sync does not happen, as with any other build error (the workbook does not change).
* If there is no marker and a project module and a hand-written workbook module collide on the same name, it is an error as before (specifying overwrite replaces it; §14.9.3).
* `ras pack` does not import when the workbook is open in Excel (when an owner file exists) or when `--output` is specified.

#### 14.7.2 Creating a file for each sheet

Live sync (`ras sync`, `ras watch`, the VS Code language server) creates, for each worksheet of the workbook and for `ThisWorkbook`, the module's file `objects/<code name>.ras` (`objects/Sheet1.ras`) / `objects/ThisWorkbook.ras` (§12.2) if it does not exist. This runs after the import of §14.7.1. It can be disabled with `[sync] sheet-files = false` in `ras.toml`.

```typescript
// This is the module of the sheet "Sales" (code name Sheet1) (created during sync).
// The code written in this file becomes the module of sheet Sheet1 in the workbook (spec §12.2).
// Events are received by functions with @on("Worksheet.<event name>"). Example:
//
//   @on("Worksheet.Change")
//   function onChange(target: Excel.Range) {
//       // When a cell value changes. This sheet is represented by this: this.range("A1")
//   }
```

* The created file contains only comments, so the workbook's module does not change until you write code (a file without code in §12.2).
* **Duplicated sheets:** If the module of a sheet with no file has a `RAS-GENERATED` line, it is regarded as a sheet duplicated together with its code by duplication in Excel (right-click the tab → "Move or Copy", `Worksheet.Copy`), and instead of a comment-only file, **a copy of the source file** is created. The generated code is not converted back into RAS; the RAS file that generated the same code is copied.
  * **How the source is determined:** The module's code is compared with the code last written to each sheet (`build/sync/<code name>.vba`; if absent, the code generated from the current file), and the sheet that matches is the source. The comparison is the same as in §14.7.3 (differences in whitespace, letter case, and line numbers are ignored). Sheets whose `RAS-GENERATED` line has the same hash are checked first.
  * **Duplication:** `objects/<source code name>.ras` is copied as `objects/<target code name>.ras` without changing its content. The sheet itself is written as `this`, so the copied file works as the code of the target sheet. Places that write the source's code name (`Sheet1.range(...)`) are not rewritten (they continue to point to the source sheet).
  * **Code added in the VBE after duplication:** If something was added compared with the source's code, it is imported into the copied file by the rules of §14.7.3. If something from the source's code was rewritten or deleted, the file is copied and then the module is treated as drift (§14.7).
  * **Source unknown:** A module that matches no sheet's code (a sheet duplicated from another workbook, a sheet whose source file has been deleted, etc.) gets no file created, the module is left as is, and it is shown in the sync result.
  * With `sheet-files = false` and in `ras pack`, no duplication is done either. The module is left as is and shown in the result.
  * A sheet duplicated by a macro at run time does not go through sync, so it runs with the duplicated code as is (`this` points to that sheet). If you sync after saving that workbook, the file is created by the rules above.
* A file is not created in these cases: a file with the same name exists; or `objects/` has a file that corresponds to no sheet (it is regarded as a sheet whose code name was changed, so nothing is created, and the `E0610` message points out that the file name should be changed).
* Chart sheets are not covered.
* A file deleted while its sheet remains is re-created at the next sync (a comment-only file; generated code remaining in the module is removed by the rule of §14.6). If it is not wanted, set `sheet-files = false`. To delete a sheet itself, use `ras sheet remove` (§14.16).
* `ras pack` does not create files.

#### 14.7.3 Importing code added in the VBE (added in v0.9)

When a module that RAS generated (one with a `RAS-GENERATED` line) is edited in the VBE, sync compares the generated code with the current module and imports **what was added** into the RAS file. This is to bring edits such as adding a sheet event procedure in the VBE (choosing from the object and procedure lists) or appending a procedure to a standard module back into the RAS file.

* **Targets:** Standard modules, and the modules of sheets and `ThisWorkbook`. Class modules and forms (§14.11.7) are not covered. It runs in live sync and `ras pack` (same conditions as §14.7.1), and is disabled by `[sync] pull-unmanaged = false`.
* **What it is compared with:** The previously written code. Sync and `ras pack` save the code written to a module in `build/sync/<module name>.vba`. If it does not exist (synced on another PC, `build/` was deleted), the comparison is with the code generated from the current source.
* **How it is compared:** The module is divided into the statements of the declaration section (before the first procedure) and procedures (`Sub` / `Function` / `Property`, including the comment right before). The VBE keeps code in a formatted form, so differences in whitespace and letter case and the presence of line numbers (for `Erl`) are ignored.

  | What is in the current module | Treatment |
  |---|---|
  | A procedure whose name is not in the previous code | **Added.** Converted to RAS and imported |
  | A declaration-section statement not in the previous code (variable, constant, `Declare`, etc.) | **Added.** Converted to RAS and imported |
  | A procedure or declaration identical to the previous code | Stays as generated |
  | A procedure with the same name as in the previous code but different contents, or a procedure or declaration that has disappeared | **Drift.** Not imported (the warning and choices of §14.7) |

* **Import:** The added items are converted to RAS by the same conversion as §14.7.1 and appended to the end of that module's file with the comment `// VBE で追加されたコードを取り込みました（<hash>）: <name>` ("Imported code added in the VBE (<hash>): <name>"). The hash is of the added code and serves as a marker to avoid appending the same thing twice (the same comparison is made at every sync, even while a `// TODO(VBA):` remains and is waiting for replacement). The original added VBA is saved to `vba/<name>.bas` (`.cls` for sheets).
  * An event procedure added to the module of a sheet or `ThisWorkbook` becomes an `@on` handler (`Worksheet_Activate` → `@on("Worksheet.Activate")`, `CommandButton2_Click` → `@on("CommandButton2.Click")`). If that file already has a handler for the same event, this counts as a "procedure with the same name but different contents" (drift), because two procedures with the same name cannot be written in the VBE.
  * While the appended code has a `// TODO(VBA):` line, as in §14.7.1, nothing is written to that module (the workbook's code is kept).
  * If the appended file gets a compile error (it collides with a name in the file, it calls a hand-written procedure that is not in the project, etc.), the file is restored to its content before the append and treated as drift.
* **Writing:** The module is rewritten with the code generated from the file after the import (no overwrite option needed). For a module in which drift remains, only the added items are imported and nothing is written to the module (it waits for the drift choice; choosing "overwrite with RAS" rewrites it with the code generated from the file after the import).
* The sync result shows the names of the imported procedures and the files they were appended to.

#### 14.7.4 Blocks written as VBA (`vba`), and type-based rewriting in import (added in v0.9)

**`vba` blocks:** Writing `` vba`…` `` at the top level of a file outputs the VBA inside the backticks as is into that file's module. It is for keeping, inside the project, VBA that cannot be written in RAS (`As Any` in `Declare`, conditional compilation, a backward `GoTo`, etc.).

```typescript
// src/Util.ras
vba`
Private Declare PtrSafe Function SafeArrayAllocDescriptor Lib "oleaut32" ( _
        ByVal cDims As Long, ByRef ppsaOut() As Any) As Long
`;

vba`
Public Function EmptyLongArray() As Long()
    If SafeArrayAllocDescriptor(1, EmptyLongArray) <> 0 Then Err.Raise 5
End Function
`;
export declare function EmptyLongArray(): any;

export function demo(): int {
    return uBound(EmptyLongArray());   // -1
}
```

* **Where it can be written:** At the top level of modules in `src/`, files in `objects/`, and form code-behind. It cannot be written in type definition files (`.d.ras`) or inside a class.
* **Contents:** Output exactly as written. Escapes (`\n`) and `${…}` are not interpreted. `` ` `` cannot be written. Line numbers (for `Erl`) are not added.
* **Output position:** Blocks that contain procedures (`Sub` / `Function` / `Property`) are output after the procedures generated in that module, and blocks that do not (`Declare`, variables, declarations enclosed in `#If`) are output in the declaration section.
* **Calling from RAS:** Procedures inside a block are not visible to RAS. To call one, write `declare function name(arguments): return type;` in the same file (`void` for a `Sub`; add `export` if other modules also use it). The declared name is output as is (even if it has the same name as a VBA function such as `Trim`, no `_` is added). A name declared with `export declare function` in a sheet or form file becomes a member of that sheet or form, just like `export function` (`Foo(...)` / `this.Foo(...)` from inside the file, `Sheet1.Foo(...)` from other modules). When you write an event procedure (`Worksheet_Change`, etc.) in a block, do not write a declaration (Excel calls it). `Workbook_Open` of `ThisWorkbook` cannot be written in a block because the compiler generates it (§12.3) (to keep it as VBA in an import, rename it to `Workbook_Open_VBA`, place it in a block, and call it from an `@on("Workbook.Open")` handler).
* **When calling RAS code from inside a block:** Use the generated VBA names. An enum member is `Enum_Member` (`Level_lvHigh`), and a function or variable with the same name as a VBA function gets a trailing `_` (`Trim_`).
* **Module visibility:** A module with a `vba` block does not get `Option Private Module`.
* **Running without Excel (`ras run` / `ras test`):** Blocks are not executed. Calling a declared function causes a run-time error.

**Handling in import (§14.7.1):** After conversion (VBA → RAS), import finishes in the following order.

1. **Type-based rewriting:** Among the things VBA does implicitly, those that cannot be decided without knowing types are rewritten from the result of type-checking the imported files as a project. Rewrites are limited to those that give the same result as VBA.

   | Converted RAS | Type | Rewrite |
   |---|---|---|
   | `if (n)`, `while (n)` | number, enum | `n != 0` |
   | `!n` | integer | `~n` (VBA's `Not` is a bitwise operation) |
   | `a && b`, `a \|\| b` | integer (one side may be `any`) | `a & b`, `a \| b` |
   | A `Range` used as a value (comparison, assignment, embedding in a string, condition) | `Excel.Range` | Add `.value` (default member) |
   | `f(…) = v` (the function returns a `Range`) | `Excel.Range` | `f(…).value = v` |
   | Assignment among numbers, strings, dates, and booleans | — | `cStr(x)`, `cLng(x)`, `x as int`, etc. Boolean → number is `(x ? -1 : 0)`, number → boolean is `x != 0` |
   | Comparison of a number with a string or boolean | — | `cDbl(x)` for a string, `-1` / `0` for `true` / `false` |
   | `letValue(x)` (the right side of an assignment without `Set`) | `x.value` for `Range`, `x` for numbers, strings, etc. | Where the type is unknown (`any`, `object`), it remains `letValue(x)` |

   The mechanical fixes of `ras check --fix` (spelling of Excel / VBA members, etc.) are also applied at the same time.
2. **Procedures that do not compile:** A procedure in which errors remain after step 1 is replaced, for that procedure only, with a `vba` block (and a `declare function`), and imported again. A procedure whose original VBA is wrong (VBA does not compile until use, so errors in unused procedures tend to remain) is also kept as is this way. Within a block, project names (enum members, names like `Trim_`) are rewritten to the generated VBA names. Class methods and `Property` cannot be made `vba` blocks, so they remain as errors.
3. The sync result shows the names of the procedures left as VBA.

Other things kept as VBA at the conversion stage (`vba` blocks) are: `Declare`; ranges of conditional compilation; procedures containing statements that cannot be converted (error handling with `Resume <label>`, a forward `GoTo`, etc.); arrays with a specified size at module level (`Private a(1 To 8) As String`); a `Type` with a fixed-size array field; and `Type`s in sheets, `ThisWorkbook`, and forms (`struct` cannot be written in those files). Procedures that use them are also kept as VBA, and the argument types of the `declare function` are `any`. Other `Type`s become `struct`.

Separately from import, a function in a sheet or `ThisWorkbook` file whose name equals a hidden member of `Worksheet` / `Workbook` (the Excel 5 events `OnSheetActivate`, `OnDoubleClick`, `OnEntry`, `OnCalculate`, etc., and drawing-object collections such as `Buttons`) is output in VBA with a trailing `_` (as is, it would not compile, with "This member identifier already exists in the object module").

**Built-ins used by import:**

| Name | Meaning | VBA |
|---|---|---|
| `letValue(x)` | The value that VBA's `v = x` (without `Set`) stores. If `x` is an object, the value of its default member (`v = ws.Range("A1")` is the cell value); otherwise `x` | `RAS_LetValue(x)` |
| `dynamicArray()` | The array with no elements yet that `Dim a()` declares (`isArray` is true, and `uBound` is run-time error 9 until `redim`). Used as the initial value of an `any` variable (§4.6) | `RAS_DynamicArray()` |
| `isAllocated(a)` | Whether the array has space to hold elements (false for an array still at `dynamicArray()` and after `erase`). `Not Not a` (an array variable) in VBA code becomes this, and `Not a` becomes `(isAllocated(a) ? 1 : -1)` | `RAS_IsAllocated(a)` |

VBA arrays are handled with their declared lower bound, so import makes them `any` (§4.6) (`Dim a() As String` → `let a: any = dynamicArray();`, `ReDim a(1 To n)` → `redim(a, 1, n);`, `a(i, j)` → `a[i, j]`).

### 14.8 Source maps and debugging

* The correspondence between each statement of the generated VBA and the RAS source position is saved in `build/*.rasmap`.
* With the `--erl` option (default for debug builds), line numbers are added to the generated VBA, and the RAS source position is restored and shown from the `Erl` of a run-time error.
* In the VS Code extension's "Show generated VBA", the VBA line corresponding to the cursor position is highlighted.
* Debugging with breakpoints is done on the JavaScript runtime, not in VBA (§14.10). The `debugger;` statement (§14.10.9) that stops inside the source also outputs nothing in a VBA build.

### 14.9 Offline writing (Excel not running)

Without starting Excel, ras reads and writes the VBA project inside the workbook file directly. It is supported from the first release. It is used for builds and generating deliverables in CI, for working in environments without Excel, and for reflecting changes while the workbook is closed.

#### 14.9.1 Target files

| Format | Support |
|---|---|
| `.xlsm` / `.xltm` / `.xlam` | Supported (`xl/vbaProject.bin` inside the OPC zip) |
| `.xlsb` | Supported (same) |
| `.xlsx` | Converted to `.xlsm` and output at `ras pack` time (`--convert`). The original file is not rewritten |
| `.xls` (BIFF8) | Not supported |

#### 14.9.2 File structure and write procedure

`vbaProject.bin` is a compound file (CFB), and the following are rewritten according to [MS-OVBA].

1. **`VBA/<module>` stream:** The module source is encoded in the target's code page (§13.7) and stored in the MS-OVBA compression format. P-code (the performance cache) is not written, and the stream contains only the source (`MODULEOFFSET = 0`).
2. **`VBA/_VBA_PROJECT` stream:** Replaced with the minimal form that indicates no performance cache (7-byte header, Version = `0xFFFF`). As a result, Office recompiles from the source on the next open, and no P-code inconsistency occurs even between Office versions with different build numbers (including 32-bit / 64-bit).
3. **`VBA/dir` stream (compressed):** `PROJECTCODEPAGE` and the module records (name, Unicode name, stream name, kind, `MODULEOFFSET`, `MODULEPRIVATE`, etc.) are regenerated to match additions, deletions, and renames.
4. **`PROJECT` stream:** The `Module=` / `Class=` / `Document=` / `BaseClass=` lines and the `[Workspace]` section are regenerated. Existing values such as `ID`, `CMG` / `DPB` / `GC` (protection information), and `HelpFile` are preserved.
5. **`PROJECTwm` stream:** The MBCS / Unicode name mapping table of the module names is regenerated.
6. **Class attributes:** `Attribute` lines such as `VB_PredeclaredId` are stored at the beginning of the source (the constraint that required `Import` in live sync does not exist offline).
7. **Document modules:** `ThisWorkbook` and sheet modules are rewritten only if they correspond to `workbookPr/@codeName` in `xl/workbook.xml` and `sheetPr/@codeName` of each sheet. The whole module source is replaced with code generated from the corresponding file (§12.2) (the leading `Attribute` lines are left as they were. Handling of modules with hand-written code remaining, etc., is the same as §14.6). `ras pack` and sync do not create or delete sheets (adding, duplicating, and deleting sheets is `ras sheet`; §14.16). If the workbook has no sheet corresponding to a file in `objects/`, it is an error (`E0610`; §12.2).
8. **User forms and other storages:** Unmanaged forms (designer storage) are reconstructed from `.frm` / `.frx` in `vba/`. For forms in `forms/`, the designer storage is generated from the FormSpec and written (§14.11). Storages with no changes are preserved byte for byte.
9. **OPC package:** The `vbaProject.bin` part, relationships, and `[Content_Types].xml` (`application/vnd.ms-office.vbaProject`, with the workbook's main content type changed to the macro-enabled version) are made consistent. Other parts are copied as zip entries without recompression.

#### 14.9.3 Safety

* **Atomic writing:** Written to a temporary file in the same directory and swapped in after verification (described below). The file from before the replacement is kept in `build/backup/` (the number of generations is specified in `ras.toml`).
* **Lock detection:** If the target workbook is open in Excel (the file is locked, or it exists in the ROT), offline writing is not performed and it switches to live sync (§14.1 to 14.8). There is no `--force-offline`.
* **Verification after writing:** The written `vbaProject.bin` is read again by ras itself, and it is confirmed that the sources of all modules match.
* **Digital signature:** If the VBA project is signed, rewriting invalidates the signature. ras shows a warning and then deletes the signature part (`vbaProjectSignature*.bin`). If a signing certificate is specified with `pack.sign` in `ras.toml`, it re-signs.
* **Password-protected projects:** If the project is protected (`DPB`), both writing and reading are errors.
* **Leftover owner files:** Lock detection also looks for the owner file (`~$Book.xlsm`). If Excel terminates abnormally, this file remains and the workbook keeps being judged "open" even though it is not, so the error message points out the file to delete.
* **Never silently replace hand-written modules:** If the workbook has a standard module, class, or form with the same name that RAS did not generate (it has no `RAS-GENERATED` line), or if the module of a sheet or `ThisWorkbook` whose file has code contains hand-written code (§14.6), it is an error and nothing is written (name comparison is case-insensitive). `--overwrite` allows the replacement.
* **Detect in advance compile errors that only the VBE would find:** Offline writing does not compile, so kinds of mistakes that would only be found in a VBE dialog after opening the workbook are checked before writing. Because document modules are generated as a whole (§14.6), the duplication of names between a RAS-generated event procedure and a hand-written procedure ("Ambiguous name detected"), which existed in v0.9 and earlier, does not occur.
* **`Option` statements of document modules:** Because the whole module is generated, `Option Explicit` / `Option Compare Binary` are output at the beginning, as with other modules (§12.2). In v0.9 and earlier they were not output, so as not to collide with the `Option` statements of hand-written code.

#### 14.9.4 Offline reading (`ras unpack`)

* The source part of the `VBA/<module>` stream is decompressed and extracted, converted from the code page to UTF-8. Unmanaged modules and forms go to `vba/`, and RAS-managed modules are used only for drift detection (the same `RAS-GENERATED hash` as §14.7).
* If a file in a "VBA stomping" state, where the source part does not match the P-code, is detected, a warning is shown (the source side is taken as authoritative).
* Files in `vba/` are saved as UTF-8 with LF (to make diffs easy). This is not the VBE export format (ANSI code page, CRLF), so they cannot be used with the VBE's "Import File".

---
