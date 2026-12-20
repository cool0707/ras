---
title: Your first RAS project (VS Code)
description: Install the VS Code extension, create a project, write a macro, debug it, and write it to a workbook, all from the UI.
---

To try RAS without installing anything, the quickest way is to open the [playground](playground.md) in your browser. This page explains how to create a RAS project using only the VS Code UI and write a macro to an Excel workbook. For the same steps on the command line, see [Your first RAS project (command line)](first-steps-cli.md).

## Download

The prebuilt `ras` and the VS Code extension can be downloaded from [Releases](https://github.com/cool0707/ras/releases/latest).

1. Open the [latest release](https://github.com/cool0707/ras/releases/latest)
2. From **Assets**, download the zip for your environment and the VS Code extension `ras-vscode-0.4.0.vsix`, and extract the zip

| File | Contents |
|---|---|
| `ras-v0.4.0-windows-x64.zip` | `ras.exe`, `ras_com.node`, `ras_book.node` (Windows x64) |
| `ras-v0.4.0-windows-arm64.zip` | `ras.exe`, `ras_com.node`, `ras_book.node` (Windows arm64) |
| `ras-v0.4.0-linux-x64.zip` | `ras` and `ras_book.node` (Linux x64. For debugging without Excel and offline writing) |
| `ras-v0.4.0-macos-arm64.zip` | `ras` and `ras_book.node` (macOS arm64. Same as above) |
| `ras-vscode-0.4.0.vsix` | VS Code extension (`.vsix`) |

## Install the extension

In the Extensions view (Ctrl+Shift+X), choose **Install from VSIX…** from the `…` menu at the top right and select the `.vsix` you downloaded.

<figure class="shot"><img src="../images/vscode/install-vsix.png" alt="The … menu of the Extensions view. &quot;Install from VSIX…&quot; is at the bottom" width="760" height="330" loading="lazy"></figure>

Put `ras` (`ras.exe` on Windows) somewhere on your PATH, or search for `ras.path` in the settings (Ctrl+,) and specify its location. The extension launches `ras` as a language server, and `ras` does everything: completion, error display, debugging, and writing to the workbook.

## Create a project

Choose **File** → **Open Folder…** and open an empty folder. **Create RAS Project** appears in the status bar; click it. (The **Create RAS Project** button (the RAS logo) on the folder-name row in the Explorer and "Create RAS Project" in the Command Palette (Ctrl+Shift+P) do the same thing.)

<figure class="shot"><img src="../images/vscode/empty-folder.png" alt="VS Code with an empty folder open. &quot;Create RAS Project&quot; is in the status bar at the lower left" width="480" height="600" loading="lazy"><figcaption>When you open an empty folder, **Create RAS Project** appears in the status bar.</figcaption></figure>

Choose the workbook to use. To create a new one, choose **Create a new empty workbook**; to use an existing workbook, choose **Import a workbook from elsewhere…** (workbooks in the folder are also listed).

<figure class="shot"><img src="../images/vscode/pick-workbook.png" alt="The choices for &quot;New RAS project: Workbook&quot;. Create a new empty workbook, Import a workbook from elsewhere" width="960" height="190" loading="lazy"></figure>

Enter a name for the new workbook and press Enter (the default is the folder name).

<figure class="shot"><img src="../images/vscode/workbook-name.png" alt="The input box for &quot;New RAS project: Workbook name&quot;. myproject.xlsm" width="960" height="190" loading="lazy"></figure>

When the project is created, `src/main.ras` containing a sample macro and the workbook's sheet preview open. The sample has already been written to the workbook.

<figure class="shot"><img src="../images/vscode/project-created.png" alt="The created project. The Explorer on the left, src/main.ras in the center, and the workbook's sheet preview on the right" width="1440" height="900" loading="lazy"></figure>

| File | Contents |
|---|---|
| `ras.toml` | Project settings (workbook location, etc.) |
| `src/main.ras` | Standard module Main |
| `AGENTS.md` | Guide for AI agents |
| `myproject.xlsm` | The workbook the macros are written to |

For the full structure, see [Project structure](project.md). For the "Normal" font of a new empty workbook, Excel picks the one it uses for new workbooks according to this PC's display language (Yu Gothic 11 for Japanese).

## Write a macro

Rewrite `src/main.ras` as follows. An `export`ed function with no arguments becomes a macro you can run from Excel's Macro dialog.

```typescript
// src/main.ras
/** Writes 1 to 10 and their squares in columns A and B of Sheet 1. */
export function squares() {
    for (let i = 1; i <= 10; i++) {
        Sheet1.cells(i, 1).value = i;
        Sheet1.cells(i, 2).value = i * i;
    }
    msgBox("Written");
}
```

When you type `.` as in `Sheet1.cells(i, 3).`, Excel members appear as suggestions. The type is shown to the right of the selected suggestion.

<figure class="shot"><img src="../images/vscode/completion.png" alt="After typing Sheet1.cells(i, 3)., suggestions such as activate, address, and autoFill appear" width="1440" height="900" loading="lazy"></figure>

- Sheets are referenced by their code name (`Sheet1`).
- Excel members and globals are written in camelCase (`cells`, `value`, `msgBox`).
- How to write types and how RAS differs from TypeScript are summarized in the [cheat sheet](cheatsheet.md).

## Find mistakes

Type checking runs as you type, and errors get a squiggly underline. They are listed in the **Problems** panel (Ctrl+Shift+M); click one to jump to its location. The example below calls a function `squre` that does not exist anywhere.

<figure class="shot"><img src="../images/vscode/problems.png" alt="A red squiggle under squre. The Problems panel shows &quot;Name squre not found ras(E0201)&quot;" width="1440" height="900" loading="lazy"></figure>

## Debug

Click **Debug** above a function to run it. If you place a breakpoint first by clicking the left edge of a line or pressing F9 on it, execution stops there.

<figure class="shot"><img src="../images/vscode/codelens.png" alt="Above squares: &quot;Run (Excel stand-in) | Debug | Generate test&quot;. A red-dot breakpoint to the left of line 5" width="1440" height="900" loading="lazy"></figure>

When execution stops at a breakpoint, the **Variables** view on the left shows values such as `i`, and the sheet preview on the right shows the sheet at that moment. Cells that changed since the last stop are highlighted with a border and listed under **Changed cells**. F5 (Continue) runs to the next stop, and F10 / F11 step one line at a time.

<figure class="shot"><img src="../images/vscode/breakpoint.png" alt="Stopped on line 5. Variable i = 3. The sheet preview shows A1 to A3 and B1 to B2 written, with the changed cells B2 and A3 highlighted" width="1440" height="900" loading="lazy"></figure>

When the run finishes, the **Debug Console** shows the `msgBox` message and where the resulting workbook was saved.

<figure class="shot"><img src="../images/vscode/debug-finished.png" alt="After the run finished. A1:B10 of the sheet preview shows 1 to 10 and their squares. The Debug Console shows [MsgBox] Written" width="1440" height="900" loading="lazy"></figure>

Where debugging runs depends on your environment (see [Debugging](debug.md) for details).

- **Windows:** It opens the workbook in the real Excel and runs there (using the bundled `ras_com.node`).
- **Mac, Linux, and Windows without Excel:** It loads the workbook into the Excel stand-in and runs there. The original workbook is not modified; the changed workbook is saved in `build/debug/workbooks/`. The screenshots above are from this mode.

On Windows, **Run in Excel** also appears above functions. It syncs to the workbook and then runs the macro in Excel.

## Write to the workbook

**On Windows, when the workbook is open in Excel**, every time you save a `.ras` file the change is applied automatically to the open workbook. **RAS: workbook name** in the status bar shows the sync state. If the workbook is not open, you can open it and sync with **Open in Excel** in the status bar ("RAS: Open in Excel" in the Command Palette).

**When the workbook is not open** (including on Mac and Linux), the **Sync with Workbook** button on the folder-name row in the Explorer ("RAS: Sync with Workbook" in the Command Palette) writes directly to the workbook file without launching Excel.

<figure class="shot"><img src="../images/vscode/sync-now.png" alt="After running &quot;RAS: Sync with Workbook&quot;. A notification at the lower right: &quot;RAS: Wrote to …/myproject.xlsm&quot;" width="1440" height="900" loading="lazy"></figure>

After writing, open the workbook in Excel and run `squares` from **Developer** → **Macros**. On Windows you can also choose a macro from the list with "RAS: Run Macro" in the Command Palette and run it in Excel. If a module was edited in the VBE on the Excel side, you are asked whether to overwrite it ([Syncing with Excel](sync.md)).

## What to read next

- [Cheat sheet](cheatsheet.md): syntax and Excel operations
- [VS Code extension](vscode.md): commands, settings, sheet preview, designer
- [Debugging](debug.md): breakpoints, `launch.json`, the `debugger` statement
- [User forms](forms.md): the form designer and code-behind
- [Sheet and workbook code](sheets.md): how to receive events (such as `Worksheet.Change`)
- [Testing](test.md): `test/*.test.ras` tests
- [RAS standard library](../api/range.md): Range extension methods, files, CSV, JSON
