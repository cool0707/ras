---
title: Viewing and comparing workbooks
description: Use ras book dump / diff / grep / view to check the contents of a workbook without Excel, compare before and after a run, find in every sheet, and show sheets as a grid.
---

The `ras book` commands read workbook files without using Excel. They work on Mac, Linux and CI, and also let an AI agent learn what is in a workbook instead of guessing. The command that edits cells (`ras book edit`) is described in [Editing workbooks](book-edit.md).

| Command | Description |
|---|---|
| `ras book dump` | Prints sheets, used ranges, formulas, names, tables, data validation, conditional formatting, hyperlinks, shapes and controls, and cell values as text, JSON, CSV or Markdown |
| `ras book diff` | Prints the differences in cells, structure, links, shapes and the like between two workbooks |
| `ras book grep` | Finds in the cells of every sheet, and prints the cells found with their contents |
| `ras book view` | Makes an HTML that shows sheets as a grid that looks close to Excel |
| `ras book edit` | Edits cells as Excel does and writes them to the file ([Editing workbooks](book-edit.md)) |
| `ras book replay` | Makes the edits recorded on RAS on web again on a workbook, in their order |

## Viewing contents (ras book dump)

```sh
ras book dump Book.xlsm                                   # list of sheets, used ranges, formulas, names, tables, data validation, conditional formatting, links, shapes
ras book dump Book.xlsm --sheet Sheet1 --range A1:F20     # cell values and formulas (--formats adds number formats and displayed cell text)
ras book dump Book.xlsm --sheet Sheet1 --format csv       # text (default) / json / csv / markdown
ras book dump Book.xlsm --sheet Sheet1 --styles           # also the formats (font, fill, borders)
```

```
Book.xlsx
Sheets:
  1. Sheet1 (code name Sheet1)  used range A1:C5, 13 cells with values (4 of them formulas)
     Formula: C2:C4 =B2*100 (3 formulas of the same shape)
     Formula: C5 =SUM(C2:C4)
Names:
  Total = Sheet1!$C$5
```

Formulas of the same shape that were copied down or to the right are combined into one line. Hyperlinks, shapes and controls (the name, the top-left and bottom-right cells and the text: the names `object` and `find` of `ras book edit` take), the view such as frozen panes, the outline (the grouped rows and columns), the page setup (where not the default), the threaded comments, the sheet protection, the external links and the protection of the workbook are printed too (for example `Object: shape "Rectangle 1" H2:J4 text "Heading"`). A large sheet is printed by default up to 200 rows × 50 columns, and the range where it was cut off is shown (`--max-rows` / `--max-cols` / `--all`).

With `--styles`, the cells whose format (font, fill, borders) differs from the workbook's default are printed after the cell values, cells with the same format together. Only what differs from the default is printed, so even a heavily formatted sheet stays short.

```
Formats (what differs from the default font 游ゴシック 11):
  A1:C1	bold, fill #FFFF00, border-bottom thin
  C5	color #FF0000
  E2:F4	border thin
```

`json` gives them as `styles` (`range` and `style`), `markdown` as a "Formats" section (spec §14.14).

## Comparing (ras book diff)

```sh
ras book diff Book.xlsm build/debug/workbooks/Book.xlsm   # differences in cells (values, formulas, number formats) and structure
ras book diff before.xlsx after.xlsx --styles             # also the differences in formats (font, fill, borders)
ras book diff before.xlsx after.xlsx -o diff.csv          # write the differences into a file (.csv / .md / .json / .html)
```

It also prints the addition, deletion and renaming of sheets, the insertion and deletion of rows and columns (at several places too; inferred), and hyperlinks, shapes and controls, views, outlines, page setups, comments, sheet protection, external links and the protection of the workbook added (`+`), deleted (`-`) and changed (`~`). Shapes are matched by their number in the drawing, so a renamed shape is a change. The exit code is 0 if there is no difference and 1 if there is (spec §14.14).

Rows and columns are matched even when both were inserted or deleted at once. Cells that merely shifted are not differences. A cell that shifted and changed is shown with its address in the first workbook too (`E7 (← D7)`), and the cells of deleted rows and columns are listed under them with their addresses in the first workbook and their contents.

```
~ Data: Row 4 inserted (inferred)
~ Data: Row 6 deleted (inferred; Row 5 of the first workbook)
    A5	4
    B5	"durian"
~ Data: Column C inserted (inferred)
Data:
  C1	(empty) → "kind"
  E7 (← D7)	4 → 40
```

`-o` (`--output`) writes into a file. The format is `--format`, else the file's extension.

| Format | Contents |
|---|---|
| `text` (default) | As above |
| `csv` | A change on each line (`kind,sheet,address,from,before,beforeFormula,after,afterFormula,detail`), with a BOM for Excel to open it |
| `markdown` | The structure as a list, and the cells of each sheet as a table |
| `json` | `structure`, `cells`, `names`, `others` (as the differences of `ras run` and the like) |
| `html` | The grid with the changes marked (as `ras book view AFTER --diff BEFORE`) |

Text and markdown have the first 200 cells (`--max-cells`; `--all` for no limit).

Workbooks are compared in the sheet preview too: in VS Code with "RAS: Compare Workbooks" (select two workbooks in the Explorer and right-click, or right-click one and choose the other), in RAS on web with File, Compare with Another Workbook…. Compared workbooks open at the rows of the differences, as GitHub shows a diff: for each sheet, a changed row as its old line (−, red) over its new line (+, green), inserted rows green and deleted rows red, with the row numbers of both workbooks, and the rows that did not change folded (click “⋯ Rows 9–28 (20 rows)” to open them). Switch to [Grid] above the list on the right for the grid as Excel draws it, with the changed cells marked, the headers of inserted rows and columns green and a red line on the headers where rows and columns were deleted. The list's [Export…] writes the differences into a file of the formats above. The page of `ras book diff -o diff.html` opens at the rows too.

With `--styles`, cells whose format changed are printed too (cells that have only a format and no value are compared as well).

```
Sheet1:
  A1	"Product"	format fill #FFFF00 → #00B0F0
  C5	=SUM(C2:C4) (1000)	format color none → #FF0000
```

## Finding (ras book grep)

```sh
ras book grep apple                         # in the formulas and typed values of every visible sheet
ras book grep "*Total" --whole              # cells whose whole contents match (* any characters, ? one)
ras book grep 1,000 --look-in values        # in what the cells show (notes: in the notes)
ras book grep SUM --match-case --format json
```

```
Sheet1!A2	apple
'Sales 2026'!B2	apple juice
```

It finds as the sheet preview's Find (Ctrl+F) does, and prints the cells found in the order of the sheets and by rows. Give sheets with `--sheet`, and search the hidden sheets too with `--hidden`. The exit code is 1 when nothing is found (spec §14.14).

## Seeing it (ras book view)

```sh
ras book view Book.xlsx --open                                 # makes an HTML grid view (build/view/Book.html) and opens it in the browser
ras book view build/debug/workbooks/Book.xlsx --diff Book.xlsx # highlights changed cells
ras run Report.rebuildReport --view                            # runs, then shows the resulting workbook with the changes
```

It shows values, formulas, the main formatting (font, fill, borders, alignment, number format), column widths and row heights, merged cells and filters as a grid that looks close to Excel. Gridlines are drawn even in ranges with no data, and the grid continues as you scroll. Shapes, text boxes, WordArt, SmartArt, images (EMF too), charts, embedded objects, and form controls and ActiveX controls (buttons, check boxes and so on) are also drawn over the cells (clicking one shows its name and registered macro). Chart values are read from the current values of the cells they refer to, so values changed by a run also show up in the charts. An Excel canvas (an interactive page made of HTML) is shown by running its page, as Excel does (filling the sheet on a chart sheet), and given the current values of the cells bound to it. Selecting a formula cell outlines its referenced cells with colored frames, and "Show formulas" (Ctrl+`) displays formulas in the cells. With `--diff`, changed cells are marked and you can jump to each from the list of changes. It also draws conditional formatting (rules on cell value, formula, top/bottom, duplicates, text, dates and so on; color scales, data bars and icon sets; as in Excel, color scales, data bars and icons on the same cell are layered) and table styles (header row, banded rows, total row).

As in Excel, it shows frozen panes (frozen rows and columns stay put when you scroll), notes (a red triangle; the text appears on hover), and the drop-down buttons and input messages of data validation lists. Typing a cell address, range or defined name in the Name Box jumps there (Ctrl+G, and F5 too in an editable grid, give "Go To"), and Ctrl+F searches (sheet or workbook; formulas, values or notes; wildcards). Selecting two or more cells shows in the status bar the count of data and the average and sum of the numbers. Clicking a hyperlink cell goes to its target (a place in the workbook, http, https, mailto), and you can zoom at the right of the status bar (or with Ctrl+wheel).

In VS Code, "RAS: Show workbook in sheet preview" (also in the right-click menu of a workbook in the Explorer) shows the same view in a panel. For a sheet file (`objects/Sheet1.ras`), the button in the editor's title bar or "RAS: Show sheet preview" in the Explorer's right-click menu opens the project's workbook at that sheet (the same as `ras book view --sheet Sheet1`). In debug runs without Excel, each time execution stops at a breakpoint or step, the sheet at that moment is shown in a panel, with the cells that changed since last time highlighted. When a run or debug run ends, the workbook the program changed (`build/debug/workbooks/`) is shown, with the cells changed from the original workbook highlighted (setting `ras.debug.sheetView`). The workbook of a failed test opens the same way from the Test Explorer ([Testing](test.md#running-in-vs-code)).

For editing in the grid (the sheet preview in VS Code and the playground) and `ras book edit`, see [Editing workbooks](book-edit.md).

## Making a workbook from CSV and JSON (ras book new)

Makes a workbook for the input of tests from CSV and JSON files. The sheet names and code names follow the project's workbook, so `useWorkbook` takes it as it is.

```sh
ras book new test/fixtures/sales.xlsx --sheet Sheet1=data/sales.csv --sheet Master=data/master.json
```

## Making inputs for tests (ras book samples)

Makes samples by editing a real workbook (with mistakes put in, with sheets missing, and so on) from a recipe (JSON), all at once. Excel is not needed.

```sh
ras book samples test/fixtures/samples.json           # make them
ras book samples test/fixtures/samples.json --check   # check that the files are as the recipe makes them
```

```json
{
  "source": "real-report.xlsx",
  "samples": [
    { "output": "wrong.xlsx", "edits": [
      { "sheet": "Ledger", "set": { "S14": "X", "N29": "20200" } },
      { "sheet": "Ledger", "clear": ["A80:AG80"] },
      { "op": "sheet", "action": "remove", "sheet": "Basics" }
    ] }
  ]
}
```

`edits` can also hold the edits of `ras book edit --op`. Formulas are calculated again.

## Making recorded edits again (ras book replay)

Makes the edits of a recording (`*.edits.jsonl`), saved with “Save the Edits Recorded” of [RAS on web](web.md)'s “File”, again on a workbook in their order, undo and redo as recorded too, and takes the recorded workbook where the macros changed it. Use it to report a bug, or to repeat what was done on the page in a test.

```sh
ras book replay Book.edits.jsonl                 # on the workbook the recording names (in its folder), written to build/replay/Book.xlsm
ras book replay Book.edits.jsonl Book.xlsm -o after.xlsm
ras book replay Book.edits.jsonl --check         # after each step, check that the workbook is the one the edits so far made on the file give
```

A recording is JSON Lines, a step a line. The first line is its header (`{"ras":"edits","version":2,"workbook":"Book.xlsm"}`), the lines after it `{"edit": [...]}` (the edits of `ras book edit --op`), `{"undo": true}`, `{"redo": true}` and `{"book": ...}`. With `--check`, what differs is printed with the number of its step (as `ras book diff` prints it), and the exit code is 1.

When the macros change the workbook, the workbook they left is recorded as a `{"book": ...}` step: not the whole workbook, but the parts of its file that changed since the last `book` (the first, since the workbook opened and written as it is), the other parts by their CRC-32 only. The strings of the sheets are put in their cells (not told by the numbers of the shared strings), so that only the parts of the sheets the macros changed change, and the styles and the like when they added a format. At that step, `ras book replay` takes the recorded workbook in place of the one played again, and prints what differs between them as what the macros changed (as `ras book diff` prints it; the playground's “Changed cells” compare the same way). The steps after it are made on it. Played on a workbook other than the one recorded (another workbook, or one written by another version of RAS), the parts do not match the recording, and the step's line is named in an error.

A recording of version 1 (without what the macros changed) has `"macros": true` in its header when the macros ran, and `ras book replay` warns.
