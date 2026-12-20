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

1. Open the workbook with “Open…” of the ribbon's “File” (Ctrl+O), or drop it on the page (on the sheet too). Opening it does not run its macros. Hidden sheets have no tabs, as in Excel (“Unhide…” of a tab's context menu shows them).
2. “Enable macros” on the bar “Security warning: this workbook has macros” runs them (`Workbook_Open` is raised). Enable them only for a workbook you trust. With “Don't ask again for this workbook”, a workbook of the same content is not asked about again.
3. Pressing the buttons and controls on the sheets, typing into cells and switching sheets run the macros and events as in Excel. “Macros…” of “File” (Alt+F8) runs a macro chosen from the list.
4. “Save” of “File” (Ctrl+S, on the sheet too) saves it (“Save As…”: Ctrl+Shift+S). Browsers that support it (Chrome, Edge) save over the file opened; others download it. The macros of the saved workbook run in Excel as before.

With the macros running, the workbook can be edited as it is: formats, pastes, inserted rows, sorts, new sheets and the like (Ctrl+Z undoes them). Typing into cells, and pastes and fills that change the contents of cells, raise the `Change` event. When a macro changes the workbook, the edits made before it can no longer be undone (as in Excel).

The switch at the right end of the ribbon turns to “Design” mode, where clicking a button or a shape does not run its macro: it is selected, to be moved or resized (as Excel's design mode). The macros do not stop: back in “Run” mode, they go on where they were.

The bar at the top of the page (the question about the macros, notes) closes with the × at its right end.

### The ribbon, keys and files

- When the workbook has the ribbon of a `ribbon.xml`, its tabs are on the ribbon. Its buttons run the `@ribbon` functions, and what `getLabel` and the like give changes as in Excel (`ribbonUI().invalidate()` draws them again). The pictures of the buttons (`imageMso`) are not drawn: they all have the same mark.
- A user form a macro shows is moved by dragging its title bar. What the code of its buttons and the like writes on the sheets is shown at once, without waiting for the form to close (as in Excel).
- A key given to `Application.OnKey`, pressed on the sheet, runs its macro (before the page's keys such as Ctrl+S).
- When a macro chooses a file with `Application.GetOpenFilename` or `FileDialog`, a dialog says “The macro wants to open a file”: choose it with “Choose…”. The file is only used in the page, read when the macro reads it.
- When a macro chooses a folder with `FileDialog`, “Choose a folder” lets you choose a folder of this computer: the macro can read the files in it and in its subfolders (to check all the files of a folder, for example). The files are read only when the macro reads them, so a big folder starts at once. In Chrome and Edge, the files the macro writes in that folder (the CSV of a batch check, for example) are saved in it (the browser asks for the permission to edit the folder when it is chosen). In other browsers, download them from “Files the macros made” below.
- The folder chosen is remembered: the next time a macro asks for a folder, “Choose the last folder (name)” chooses it again. With the page [installed as an app](#using-it-as-an-app), choose “Allow on every visit” when Chrome or Edge asks for the permission, and it is used without asking from then on.
- The paths a macro sees are Windows paths, as in Excel (a file chosen is `C:\files\report.xlsx`, a folder chosen `C:\files\<folder name>`).
- When a macro starts another Excel with `CreateObject("Excel.Application")`, another Excel runs in the page (one that opens the macro's workbook and runs it, for example). It sees the same files as the macro that started it.
- The files a macro makes with `SaveAs`, `SaveCopyAs` and the like can be downloaded from “Files the macros made” of the ribbon's “File”. A file named with `GetSaveAsFilename` is downloaded when it is saved. A macro's `ThisWorkbook.Save` is the page's “Save”.

The output of `debug.print` and the errors of the macros are in “Show Output” of “File”.

The edits made on the page (undo and redo too), and the workbook as the macros changed it (only the parts that changed, such as its sheets), are recorded from when it is opened. The recording “Save the Edits Recorded” of “File” downloads (`*.edits.jsonl`) is made again with [`ras book replay`](book.md#making-recorded-edits-again-ras-book-replay).

“Compare with Another Workbook…” of “File” shows what differs between the workbook chosen (before) and the one open (as it is now; after), compared as [`ras book diff`](book.md#comparing-ras-book-diff) does. It opens at the rows of the differences, as GitHub shows a diff (a changed row as its old line, −, red, over its new line, +, green); [Grid] in the list on the right shows the grid with the changed cells marked (the headers of inserted rows and columns green, a red line on the headers where rows and columns were deleted). “Swap” compares the other way, and “Export…” downloads the differences as a CSV, Markdown, text, JSON or HTML file. The comparison is read-only; “Close” goes back to editing.

### Editing the sources of the macros (Code)

As in Excel's VBE, the RAS sources embedded in the workbook can be edited on the spot. Open the editor with “Code” on the title bar, View > Code of the ribbon, or Alt+F11.

- The editor is shown left of the workbook, or in a tab of its own. Switch with the button at the top right of the editor: it opens that way from then on (drag the border to change its width beside the workbook).
- It is the playground's editor, with completion, hovers, problems and the form designer. “Immediate” below shows the output of `debug.print` and the errors (click the `src/…:line` of an error to go to the line). “VBA” shows the VBA written into the workbook when it is saved.
- “Run” (F5) runs the function at the cursor (outside a function, choose one from the list). “Debug Run (Developer Tools)” (F8) under the ▼ of “Run” pauses at the first line of the function when the browser's developer tools (F12) are open (step through it and set breakpoints from there).
- As in Excel's VBE, an edit takes effect at once (while the macros are enabled: they are started again with the sources edited; `Workbook_Open` does not run, and the variables of the modules start again from their first values). While a form is shown or a macro is running, it takes effect when they are done. While the sources have errors, the macros as before keep running. “Restart Macros” (Ctrl+Shift+F5) runs them again from `Workbook_Open`.
- “Save” (Ctrl+S) compiles the sources to VBA, writes it into the workbook and embeds the sources again, as `ras pack --web` does. The workbook saved runs the macros as edited in Excel too. It is not saved while the sources have errors.
- In a workbook without RAS macros (a blank one and the like), “Create Macros” starts writing macros. A `.xlsx` is saved as a `.xlsm`.
- Tests (`test/`) are not embedded in the workbook, so they cannot be made here. The sources converted from VBA are shown read-only (forms in the designer). Develop as before in VS Code with the project's folder, and write the workbook with `ras pack --web` (the sources edited here are taken out with `ras unpack --web`).

#### Editing the VBA macros

In a workbook whose macros are VBA (one not written with `ras pack --web`), “VBA” above the project shows the workbook's VBA project as the VBE does, and it is edited there (“RAS” shows the RAS sources it converts to).

- It is written as in the VBE. A `.` after `Cells(1, 2)`, `ws.Range("A1")` or in a `With` completes the members of the object before it (the type of a variable is that of its `Dim … As`, else of what was `Set` into it, else of the elements of what its `For Each` goes over; `CreateObject("Scripting.Dictionary")` is known too). While a name is typed, the variables, procedures, constants and keywords usable there are offered; after `As`, the types; in arguments and after `=`, the values of the enum (`vbYesNo`, `xlUp` and the like).
- Pointing at a name shows its declaration and description. While the arguments of a call are written, its parameters are shown (also without parentheses: `MsgBox "a", `). F12 (or Ctrl+click) goes to where a procedure or a variable of the project is declared.
- Enter on a line `Sub Main` adds `()` and `End Sub` (and the end of a block not closed: `If … Then`, `For`, `Do`, `With`, `Select Case` and the like). Lines are indented as in the VBE, and when the cursor leaves a line, its keywords and names are spelled as VBA spells them (as declared). Procedures and blocks can be folded.
- As the VBA is edited, it is converted to RAS again, and the macros take it at once (after the form shown or the macro running, if any). “RAS” below shows what the module open converts to (with the part of the procedure at the cursor selected).
- Statements and procedures that cannot be converted are warnings on their lines of the VBA (and in Problems).
- “Run” (F5) runs the procedure at the cursor, as converted. With “Debug Run (Developer Tools)” (F8), the Sources of the developer tools show the VBA modules (`VBAProject/Module1.bas` and the like): it pauses on the line of the VBA, and stepping and breakpoints are on the lines of the VBA too.
- “Save” (Ctrl+S) writes the VBA edited into the workbook. Excel then runs the VBA edited too.
- Modules cannot be added, renamed or deleted here (use Excel's VBE).

### Printing

- Check the pages as the page setup makes them in the print preview of “File” (Ctrl+P), and print them from the browser's print dialog with “Print” (they can be saved as a PDF too).
- A macro's `Worksheet.PrintOut` prints the sheet (the browser's print dialog opens), and `PrintPreview` shows the print preview.

### Using it as an app

- In Chrome and Edge, the install button of the address bar installs the page as an app. Installed, it opens `.xlsm` and `.xlsx` files with “Open with” RAS on web.
- A page opened once opens and runs macros offline too.
- A large sheet (up to 100,000 rows × 1,000 columns) opens at once: what is in view is drawn first. When a macro changes cells, only the sheets that changed are drawn again (where it is scrolled to and the selection stay as they are).

### Workbooks made with an earlier RAS

A workbook carries the version of `ras` that wrote it. The site keeps a page for each earlier version (0.3 and so on), and a workbook written by an earlier `ras` is opened in that version's page (its macros run with that version's compiler, so they keep working when the language changes). The page it was opened in says “it was opened in the page of RAS 0.3”. The pages of the versions are made from the releases after this was added.

## Notes on the bar

| Note | Meaning |
|---|---|
| The VBA comes from another write than the embedded sources | the VBA was written by a `ras pack` without `--web`, or by another project. The macros Excel runs differ from those that run here |
| The VBA was edited in Excel after it was written | it was fixed in the VBE and saved. The sources before the fix run here |
| Modules of hand-written VBA do not run on the web | there are modules not made with RAS. Calling them is an error |
| Cannot be compiled by this RAS on web | sources written by an older `ras` do not fit the language now. Write it again with `ras pack --web` of a newer `ras` |
| The macros of this workbook do not run on the web | a workbook without an embedding. It can still be edited and saved as a spreadsheet |

## What it cannot do

- Hand-written VBA does not run. What the Excel stand-in does not have is an error, as with `ras run` ([stand-in coverage](standin.md)).
- Saving on the web removes the VBA signature. Formats the stand-in does not handle (theme colors and the like) may be lost.
- A large sheet is shown up to 100,000 rows × 1,000 columns.
- Only sheets are printed (`Worksheet.PrintOut`): `Range.PrintOut` and `Workbook.PrintOut` are errors.

## Safety

It runs the macros of other people's workbooks, so RAS on web:

- runs as macros only what this page compiles from the RAS sources embedded in the workbook. The VBA in the workbook is not run (a workbook with VBA and without an embedding has its VBA converted as it is opened: the page converts the VBA to RAS and runs what it compiles from that; this is experimental: §14.10.12 of the specification).
- runs the macros in a Web Worker that has no network (the content of the workbook cannot be sent anywhere).
- keeps JavaScript itself (`constructor` and the like) out of the macros' reach.
- shows an Excel canvas (an interactive page made of HTML) by running the script of its page, as Excel does. The page runs in a frame of its own that reaches neither the network, nor this page, nor the macros, nor other cells: all it can read is the values of the cells bound to the canvas.
- keeps nothing in the browser but the hashes of the workbooks it does not ask about.

The specification is in §14.9.7 (embedding) and §14.10.11 (RAS on web) of the [language specification](spec.md).
