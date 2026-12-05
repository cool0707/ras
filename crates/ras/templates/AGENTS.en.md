# Guide for AI agents (RAS project)

This project is written in RAS (a language with TypeScript-like syntax that is compiled to VBA and runs in Excel). Even without Excel, the `ras` command alone lets you go round "write → run → verify".

## Work flow

1. **Know the workbook**: `ras book dump` (sheets, code names, used ranges, formulas, names, tables), `ras book dump --sheet Sheet1 --range A1:F20` (cell values and formulas), `ras book grep Heading` (find in every sheet). Do not guess the layout of the sheets or the contents of cells. To fix data in the workbook, use `ras book edit --sheet Sheet1 --set B2=100` (`--clear` / `--insert 3:4` / `--delete B:B`; a workbook open in Excel is not rewritten).
2. **Write**: `src/*.ras` (user forms in `forms/`). Check the syntax with `ras cheatsheet`.
3. **Check**: `ras check`. `ras explain E0301` explains an error code and how to fix it. `ras check --fix` fixes the warnings that can be fixed mechanically. `--message-format json` gives JSON. Do not guess members of Excel and VBA: look them up with `ras doc Range.find` (`--list Excel.Worksheet` lists the members).
4. **Run**: `ras run Module.func`. It prints the `debug.print` output, run-time errors (number, description, position in the `.ras`) and a diff of the cells that changed. Answers to dialogs: `--msgbox vbYes --inputbox "..."`.
5. **Verify**: `ras test` (`test/*.test.ras`). Compare the resulting workbook with `ras book diff <original workbook> build/debug/workbooks/<workbook name>`. To show a person, use `ras run ... --view` / `ras book view` (an HTML grid view).

`ras run` and `ras test` run on the "Excel stand-in", which loads the `workbook` of `ras.toml` instead of Excel. The original workbook is not modified. `ras check --target stand-in` tells you whether you use features the stand-in does not have. To check in the real Excel (Windows only), use `ras excel run Module.func` / `ras excel compile`: they run on a copy of the workbook, read and close the MsgBox, run-time error and compile error dialogs, and show where the errors are in the `.ras` sources, so nothing stops at a VBE dialog.

## Rules for writing code

- Excel / VBA members and globals are camelCase (`ws.cells(r, 1).value`, `msgBox`, `xlUp`, `vbYes`). VBA spellings (`Cells`, `MsgBox`) are warnings.
- Refer to sheets by code name (`Sheet1`). Do not use `range("A1")` / `cells(...)` / `activeSheet` without a sheet (they depend on the selected sheet).
- Numbers are `int` (integers) and `double` (reals). There is no `number`. `/` between integers truncates.
- Conditions must be `boolean` (`if (n != 0)`, `if (s != "")`, `if (obj != null)`).
- Use `const` by default, and `let` only for what is reassigned.
- Names that differ only in case are not distinguished (a type `Rect` and a variable `rect` cannot be used together).
- Do not reassign outer variables from inside an arrow function (use `for...of` or `reduce`). They can be reassigned inside test files and inside event handlers passed to `on` (module variables only).
- Loops that read or write cells one at a time can be written as they are (they are converted to bulk transfers with arrays). To stop screen updating and the like, put `@fast` on the function.
- To add, delete or rename sheets, do not create or delete files in `objects/` directly; use `ras sheet add` / `copy` / `remove` / `rename` (they change the workbook's sheets and the files together).
- Code of a sheet and of `ThisWorkbook` goes in `objects/<sheet code name>.ras` / `objects/ThisWorkbook.ras` (the file is the whole module; `this` is that sheet or workbook). Events are received in that file by functions marked `@on("Worksheet.Change")` / `@on("Workbook.Open")`. `@on` cannot be written in files in `src/`. Do not write a function named `Worksheet_Change`.
- To attach an event handler at run time (the same handler on many controls, attaching and detaching by a condition), use `target.on("Event", handler)` (`addEventListener` is the same). The target is a control, a sheet, a workbook or `application`; the handler is an arrow function or the name of a function. The returned `off()` detaches it. It also works on arrays and collections (`this.controls.on("Change", (c) => { ... })`: it is attached to every member that has the event, the handler receives the member as its first argument, and nothing is returned). For shapes: `shape.on("Click", nameOfTheFunctionToUseAsMacro)`. Events of a fixed control are written with `@on("btnOK.Click")`.
- Error handling is `try` / `catch (e)` (`e.code`, `e.description`). VBA's `On Error Resume Next` is `try { ... } catch { resume; }`.

## What cannot be used

- TypeScript's `number`, `undefined`, `?.`, spread (`...`), `async` / `await`, class inheritance (`extends` / `super`), `function` inside a function, overloads.
- VBA syntax (`Dim`, `Set`, `End If`, `GoTo`, `ReDim`).
- When running without Excel: calls to hand-written VBA, file selection dialogs, COM objects other than `Scripting.FileSystemObject`, `Scripting.Dictionary`, `VBScript.RegExp` and `Excel.Application` (another Excel), and showing user forms. In tests they can be replaced with `mockRun` / `mockGetOpenFilename` / `mockCreateObject`, and in `ras run` with `--replace-run` / `--open-file` / `--replace-object`.

## Writing tests

```typescript
// test/report.test.ras
import { rebuildReport } from "../src/report";

describe("rebuildReport", () => {
    beforeEach(() => useWorkbook("test/fixtures/sales.xlsx"));

    test("writes double the value in column C", () => {
        rebuildReport();
        expect(Sheet1.cells(2, 3).value).toBe(4);
    });
});
```

- The workbook is restored after each test. Write the names of `describe` / `test` as string literals.
- `ras test -t "name"` filters the tests, and `ras test --reporter json` gives the results as JSON. The workbooks of failed tests are saved in `build/test/workbooks/`.

## What not to do

- Do not edit files in `build/` directly (`ras build` / `ras run` / `ras test` recreate them).
- Do not rewrite the VBA in the workbook (`.xlsm`) directly. `ras pack` writes it into the workbook (close the workbook in Excel before running it).
- Do not fix run-time errors by guessing without checking. Reproduce them with `ras run` and look at the cells with `ras book dump`.
