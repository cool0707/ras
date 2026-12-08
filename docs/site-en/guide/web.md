---
title: RAS on web
description: A page that opens a macro-enabled workbook written with ras pack --web in a browser and runs its macros, without Excel.
---

**[Open RAS on web](/playground/app/)**

A page that opens a macro-enabled workbook made with RAS (`.xlsm`) in the browser of a computer without Excel (a Mac, Linux, Windows without Excel) or a tablet, and runs it with its macros. It runs on the same compiler and Excel stand-in as the playground, and sends the workbook nowhere.

One file runs as VBA in Excel, and in the browser as JavaScript made from the RAS sources embedded in the workbook.

## Making the workbook

With `--web`, `ras pack` embeds the RAS sources other than the tests in the workbook when it writes the VBA.

```sh
ras pack --web
```

To embed them every time, put it in `ras.toml` (`--no-web` leaves them out once):

```toml
[pack]
web = true
```

- What is embedded is the files of `src/`, `objects/`, `types/` and `forms/`, and part of `ras.toml` (not the path of `workbook`). **The sources go into the workbook as they are, comments included.** Do not write in comments what the people you give the workbook to should not see.
- The embedding is data Excel does not show (a custom XML part): nothing changes in Excel, and it stays when Excel saves the workbook.
- A `ras pack` without `--web` removes it (no sources older than the VBA are left).
- The warnings of `ras check --target stand-in` (APIs that cannot be used without Excel) are shown when it is written. Code that only Excel runs is fine, but in the browser that line is an error.
- In the playground, “Download as .xlsm for RAS on web” in the ▼ next to “Download as .xlsm” makes one.
- When the sources are lost, `ras unpack --web --out <folder>` extracts the embedding as a project.

## Opening and running

1. Open the workbook with “Open…” (Ctrl+O), or drop it on the page (on the sheet too). Opening it does not run its macros. Hidden sheets have no tabs, as in Excel (“Unhide…” of a tab's context menu shows them).
2. “Enable macros” on the bar “Security warning: this workbook has macros” runs them (`Workbook_Open` is raised). Enable them only for a workbook you trust. With “Don't ask again for this workbook”, a workbook of the same content is not asked about again.
3. Pressing the buttons and controls on the sheets, typing into cells and switching sheets run the macros and events as in Excel. “Macros…” (Alt+F8) runs a macro chosen from the list.
4. “Save” (Ctrl+S, on the sheet too) saves it. Browsers that support it (Chrome, Edge) save over the file opened; others download it. The macros of the saved workbook run in Excel as before.

With the macros running, the workbook can be edited as it is: formats, pastes, inserted rows, sorts, new sheets and the like (Ctrl+Z undoes them). Typing into cells, and pastes and fills that change the contents of cells, raise the `Change` event. When a macro changes the workbook, the edits made before it can no longer be undone (as in Excel).

The switch at the right end of the ribbon turns to “Design” mode, where clicking a button or a shape does not run its macro: it is selected, to be moved or resized (as Excel's design mode). The macros do not stop: back in “Run” mode, they go on where they were.

The bar at the top of the page (the question about the macros, notes) closes with the × at its right end.

### The ribbon, keys and files

- When the workbook has the ribbon of a `ribbon.xml`, its tabs are on the ribbon. Its buttons run the `@ribbon` functions, and what `getLabel` and the like give changes as in Excel (`ribbonUI().invalidate()` draws them again). The pictures of the buttons (`imageMso`) are not drawn: they all have the same mark.
- A key given to `Application.OnKey`, pressed on the sheet, runs its macro (before the page's keys such as Ctrl+S).
- When a macro chooses a file with `Application.GetOpenFilename` or `FileDialog`, a dialog says “The macro wants to open a file”: choose it with “Choose…”. The file is only used in the page.
- The files a macro makes with `SaveAs`, `SaveCopyAs` and the like can be downloaded from “Files” at the top of the page. A file named with `GetSaveAsFilename` is downloaded when it is saved. A macro's `ThisWorkbook.Save` is the page's “Save”.

The output of `debug.print` and the errors of the macros are in “Output”.

## Notes on the bar

| Note | Meaning |
|---|---|
| The VBA comes from another write than the embedded sources | the VBA was written by a `ras pack` without `--web`, or by another project. The macros Excel runs differ from those that run here |
| The VBA was edited in Excel after it was written | it was fixed in the VBE and saved. The sources before the fix run here |
| Modules of hand-written VBA do not run on the web | there are modules not made with RAS. Calling them is an error |
| Cannot be compiled by this RAS on web | sources written by an older `ras` do not fit the language now. Write it again with `ras pack --web` of a newer `ras` |
| The macros of this workbook do not run on the web | a workbook without an embedding. It can still be edited and saved as a spreadsheet |

## What it cannot do

- `@udf` functions called from cell formulas are not available (they are `#NAME?`).
- Hand-written VBA does not run. What the Excel stand-in does not have is an error, as with `ras run` ([stand-in coverage](standin.md)).
- Saving on the web removes the VBA signature. Formats the stand-in does not handle (theme colors and the like) may be lost.
- A large sheet is shown up to 500 rows × 100 columns.

## Safety

It runs the macros of other people's workbooks, so RAS on web:

- runs only what this page compiles from the RAS sources embedded in the workbook. Neither the VBA nor any JavaScript in the workbook is run.
- runs the macros in a Web Worker that has no network (the content of the workbook cannot be sent anywhere).
- keeps JavaScript itself (`constructor` and the like) out of the macros' reach.
- keeps nothing in the browser but the hashes of the workbooks it does not ask about.

The specification is in §14.9.7 (embedding) and §14.10.11 (RAS on web) of the [language specification](spec.md).
