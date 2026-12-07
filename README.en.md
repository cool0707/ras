<img src="editors/vscode/images/icon.png" alt="RAS" width="96" align="right">

[日本語](README.md) | **English**

# RAS

A language with TypeScript-like syntax that compiles to VBA and runs in Excel. Type checking, tests, and running without Excel let you develop Excel macros from VS Code and the command line.

**[▶ Try it in the browser (playground)](https://cool0707.github.io/ras/playground/)** ・ [Reference](https://cool0707.github.io/ras/en/) ・ [Getting started with RAS](https://cool0707.github.io/ras/en/guide/first-steps-vscode.html) ・ [Cheat sheet](https://cool0707.github.io/ras/en/guide/cheatsheet.html)

## What is RAS

VBA macros are usually written inside the VBE, type mistakes only show up when you run them, and tests mean operating Excel by hand. With RAS, you write code in a typed language, convert it to readable VBA (`.bas` / `.cls`), and write it into the workbook.

- Write: use completion and type checking in VS Code, with syntax close to TypeScript
- Verify: run and test without starting Excel (on Mac, Linux, and CI too)
- Deliver: write the converted VBA into the workbook. The people who use the macro don't need RAS

## Code example

```typescript
// src/report.ras
@fast
export function rebuildReport() {
    const ws = Sheet1;
    const last = ws.lastRow();
    for (let r = 2; r <= last; r++) {
        ws.cells(r, 3).value = r * 2;      // each loop is converted to a bulk Range <-> array transfer
    }
}

// collections can be used like arrays (expanded to For Each loops)
export function visibleSheetNames(): string[] {
    return worksheets.filter(ws => ws.visible == xlSheetVisible).map(ws => ws.name);
}
```

The VBA generated from `rebuildReport` (the output of `ras build`):

```vba
Public Sub rebuildReport()
    Dim ws As Worksheet
    Dim last As Long
    Dim r As Long
    Dim ras_buf1() As Variant

    If Not RAS_Enter("Report.rebuildReport") Then Exit Sub
    On Error GoTo RAS_Handler
    RAS_SuspendAll
4   Set ws = Sheet1
5   last = RAS_Sheet.RAS_LastRow(ws, False)
6   If last >= 2& Then
        ReDim ras_buf1(0 To last - 2&, 0 To 0)
        For r = 2 To last
7           ras_buf1(r - 2&, 0) = r * 2&
        Next r
        ws.Range(ws.Cells(2, 3), ws.Cells(last, 3)).Value = ras_buf1
    End If
RAS_Exit:
    RAS_ResumeAll
    RAS_Leave
    Exit Sub
RAS_Handler:
    RAS_ErrCapture Err.Number, Err.Source, Err.Description, Erl, "src/report.ras"
    If RAS_Fail("Report.rebuildReport") Then Resume RAS_Exit
    RAS_ResumeAll
    RAS_Leave
    RAS_Rethrow
End Sub
```

- A loop that writes cells one at a time becomes a form that writes to an array first and then to the range in one go.
- `@fast` turns off screen updating, events, automatic calculation, and so on, and restores them at the end (also on error).
- The line numbers are `.ras` lines, and run-time errors are reported together with the `.ras` position.

Excel / VBA members are written with JavaScript naming conventions (camelCase), and the VBA output uses their original spelling (`ws.Cells(r, 1).Value`).

## Key features

| Feature | Description |
|---|---|
| **Type checking and completion** | Bundled Excel and VBA type definitions. Implicit type conversions, a forgotten `Set`, nonexistent methods, and the like are reported before you run (see the [cheat sheet](https://cool0707.github.io/ras/en/guide/cheatsheet.html) and the [type definitions](https://cool0707.github.io/ras/en/types/excel.html)) |
| **Optimized VBA** | Bulk transfers, expansion of `map` / `filter` into loops, inlining, automatic insertion of `DoEvents` (see the [language specification](https://cool0707.github.io/ras/en/guide/spec.html)) |
| **Writing to Excel and sync** | `ras pack` writes into the workbook without starting Excel, and `ras sync` applies changes to an open workbook on every save (see [Syncing with Excel and importing](https://cool0707.github.io/ras/en/guide/sync.html)) |
| **Importing existing VBA** | Converts hand-written VBA, sheet code, and user forms in a workbook to RAS and imports them (see [the same page](https://cool0707.github.io/ras/en/guide/sync.html#importing-an-existing-workbook)) |
| **Running and testing without Excel** | `ras run` and `ras test` (the same shape as vitest) run on an Excel stand-in that loads the workbook (see [Running without Excel](https://cool0707.github.io/ras/en/guide/run.html) and [Testing](https://cool0707.github.io/ras/en/guide/test.html)) |
| **Debugging** | Breakpoints and stepping in VS Code, running against real Excel or the stand-in (see [Debugging](https://cool0707.github.io/ras/en/guide/debug.html)) |
| **User forms** | Forms built in the designer with RAS code-behind, dialogs built from code alone, input validation (see [User forms](https://cool0707.github.io/ras/en/guide/forms.html) and [Dialogs](https://cool0707.github.io/ras/en/api/dialog.html)) |
| **Workbook tools** | Inspect, compare, and show workbooks in a grid, and edit them with the same operations as Excel (see [Viewing and comparing workbooks](https://cool0707.github.io/ras/en/guide/book.html) and [Editing workbooks](https://cool0707.github.io/ras/en/guide/book-edit.html)) |
| **RAS standard library** | Range extension methods, files, CSV, JSON, XML, strings, and arrays (see the [libraries](https://cool0707.github.io/ras/en/api/range.html)) |
| **For AI agents** | The `AGENTS.md` guide, JSON diagnostics, `ras explain` (see [Using it with AI agents](https://cool0707.github.io/ras/en/guide/ai.html)) |

## Try it in the browser

In the [playground](https://cool0707.github.io/ras/playground/) you can write RAS without installing anything, see the VBA it converts to, and run and test it without Excel. You can also download the code you wrote as an `.xlsm`. Everything runs in the browser, and neither your source nor your workbooks are sent anywhere (see [what you can do](https://cool0707.github.io/ras/en/guide/playground.html)). A workbook written with `ras pack --web`, which embeds the sources, opens with its macros running in [RAS on web](https://cool0707.github.io/ras/en/guide/web.html), where there is no Excel.

## Installation

Download the prebuilt `ras` (CLI) and the VS Code extension from [Releases](https://github.com/cool0707/ras/releases/latest).

1. Open the [latest release](https://github.com/cool0707/ras/releases/latest)
2. From **Assets**, download the one for your platform, such as `ras-v0.3.0-windows-x64.zip`, and `ras-vscode-0.3.0.vsix` for the VS Code extension, and extract the zip
3. Put `ras` somewhere on your PATH (or point to it with the VS Code setting `ras.path`), and install the extension from the Extensions view's `…` → "Install from VSIX"

The list of files, and what `ras run` / `ras test` need (Node.js and `ras_book.node`), are in [Getting started with RAS (command line)](https://cool0707.github.io/ras/en/guide/first-steps-cli.html#download).

## Quick start

```sh
ras init myproject --workbook Book.xlsm   # create ras.toml, src/main.ras, and an empty macro-enabled workbook
cd myproject
ras check                                 # type check and lint
ras run Main.hello                        # run without Excel and show the output, dialogs, and changed cells
ras pack                                  # write the VBA into Book.xlsm without starting Excel
```

Open Book.xlsm in Excel and run the macro from Developer → Macros. In VS Code, you can do the same by opening an empty folder and using "Create a new RAS project" in the Explorer. For more, see [Getting started with RAS (command line)](https://cool0707.github.io/ras/en/guide/first-steps-cli.html), [Getting started with RAS (VS Code)](https://cool0707.github.io/ras/en/guide/first-steps-vscode.html), and the sample project [examples/sales-report](examples/sales-report).

## Documentation

| What you want to know | Pages |
|---|---|
| First steps | [Getting started with RAS (VS Code)](https://cool0707.github.io/ras/en/guide/first-steps-vscode.html) ・ [Getting started with RAS (command line)](https://cool0707.github.io/ras/en/guide/first-steps-cli.html) ・ [Playground](https://cool0707.github.io/ras/en/guide/playground.html) ・ [Cheat sheet](https://cool0707.github.io/ras/en/guide/cheatsheet.html) |
| Language | [Project layout](https://cool0707.github.io/ras/en/guide/project.html) ・ [Language specification](https://cool0707.github.io/ras/en/guide/spec.html) ([Markdown](docs/en/RAS_Language_Specification.md)) |
| Working with Excel | [Sync and import](https://cool0707.github.io/ras/en/guide/sync.html) ・ [Sheet and workbook code](https://cool0707.github.io/ras/en/guide/sheets.html) |
| User forms | [User forms](https://cool0707.github.io/ras/en/guide/forms.html) ・ [Dialogs](https://cool0707.github.io/ras/en/api/dialog.html) ・ [Input validation](https://cool0707.github.io/ras/en/api/validation.html) |
| Running, testing, debugging | [Running without Excel](https://cool0707.github.io/ras/en/guide/run.html) ・ [Testing](https://cool0707.github.io/ras/en/guide/test.html) ・ [Debugging](https://cool0707.github.io/ras/en/guide/debug.html) |
| Workbook tools | [View and compare](https://cool0707.github.io/ras/en/guide/book.html) ・ [Edit](https://cool0707.github.io/ras/en/guide/book-edit.html) |
| Tools | [VS Code extension](https://cool0707.github.io/ras/en/guide/vscode.html) ・ [Commands](https://cool0707.github.io/ras/en/guide/commands.html) ・ [Using it with AI agents](https://cool0707.github.io/ras/en/guide/ai.html) |
| API | [RAS standard library](https://cool0707.github.io/ras/en/api/range.html) ・ [Excel and VBA type definitions](https://cool0707.github.io/ras/en/types/excel.html) |
| Status and plans | [Implementation status and verification](https://cool0707.github.io/ras/en/guide/status.html) ・ [Planned features](docs/ROADMAP.md) |

The sources of the reference are in [docs/site-en](docs/site-en). For developing RAS itself, see [CONTRIBUTING.md](CONTRIBUTING.md).

## Requirements

- Running the generated VBA: Excel for Windows (Office 2007 or later, 32-bit / 64-bit). It has been verified on Excel 2021 (64-bit) and is untested on 32-bit Office (see [verification status](https://cool0707.github.io/ras/en/guide/status.html#verification-status))
- Development: Windows, macOS (arm64), and Linux (x64). Syncing with an open workbook and debugging against real Excel work on Windows only
- VS Code 1.90 or later (if you use the extension)

## License

[MIT](LICENSE)
