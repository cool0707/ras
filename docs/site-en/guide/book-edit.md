---
title: Editing workbooks
description: Excel-like operations in the grid of the VS Code sheet preview and the playground, and editing from the command line with ras book edit (--set, --op).
---

You can edit workbook files without using Excel. In the VS Code sheet preview ("RAS: Show workbook in sheet preview", "RAS: Show sheet preview") and the playground's "Workbook" tab, you edit with the same operations as Excel; on the command line, you edit with `ras book edit`. Both use the same mechanism and write back only what changed to the workbook file ([How writing works and its limits](#how-writing-works-and-its-limits)).

The commands that view, compare and display the contents of a workbook are in [Viewing and comparing workbooks](book.md).

## Operations in the grid

In the VS Code sheet preview ("RAS: Show workbook in sheet preview", "RAS: Show sheet preview"), you can edit a workbook file with the same operations as Excel. The operations are laid out like Excel's ribbon (the Home, Insert, Formulas, Data, View and Developer tabs; the Print Area and Breaks of Excel's Page Layout tab are on the View tab), and double-clicking a tab collapses the ribbon. As in Excel, volatile functions such as RAND and NOW are recalculated when a cell is edited, and are not recalculated when moving or resizing shapes, changing text or formatting, or switching the display (the editing view shows the values saved in the file. The read-only `ras book view` recalculates, as when you open the workbook in Excel).

| Operation | Keys and mouse |
|---|---|
| Selection | Click, Shift+click, drag; row numbers and column headings (whole rows and columns); arrow keys, Tab, Enter, Home, Ctrl+Home, Ctrl+arrow, PageUp / PageDown, Ctrl+A. Ctrl+click and Ctrl+drag add separate ranges (formatting, clearing and Ctrl+Enter entry are applied range by range) |
| Entering in cells | Type (overwrite), F2, double-click, or the formula bar (edit the current content). Enter / Tab to commit, Ctrl+Enter to enter in all cells of the selection, Alt+Enter for a line break in the cell, Esc to cancel |
| Formula references | While entering a formula, click a cell, row number or column heading (drag or Shift+click for a range), or use the arrow keys (with Shift for a range) to insert a reference. F4 toggles `$` |
| Function suggestions | While entering a formula, a list of functions and names starting with the typed characters (choose with ↑↓ and enter with Tab), and hints for the function's arguments |
| Today's date, current time | Ctrl+; / Ctrl+: |
| Data validation lists | Choose from the button at the right of the cell (Alt+↓). Values not in a "Stop" list cannot be entered |
| Navigating, finding, replacing | Name Box (cell address, range, defined name), F5 / Ctrl+G (Go To), Ctrl+F (find), Ctrl+H (replace. "Replace All" can be undone in one step) |
| Defining names | Formulas > Defined Names: "Name Manager" (Ctrl+F3. The same dialog as Excel: a list of name, value, refers-to, scope and comment; New, Edit (also by double-click) and Delete; changing the refers-to range of the selected name. OK writes everything at once) and "Define Name" (new name: name, scope (workbook / sheet), comment, refers-to (default: the selection)). When a name is renamed, formulas that use it are rewritten with the new name (an edit of `name`) |
| Clearing | Delete / Backspace (formulas and values. Formatting remains) |
| Copy, cut, paste | Ctrl+C / Ctrl+X / Ctrl+V (formula references shift as in Excel, and formatting is pasted too. Tab-separated text from other applications can also be pasted). Drag the border of the selection to move (Ctrl to copy) |
| Paste Special | The ▾ of Home > Paste, right-click "Paste Values" and "Paste Special…", Ctrl+Alt+V (values, formulas, formats, column widths and so on; operations; skip blanks; transpose) |
| Fill down / right | Home > Fill, Ctrl+D / Ctrl+R |
| Inserting and deleting rows, columns and cells | Home > Insert and Delete, the right-click menu of row numbers, column headings and cells, Ctrl++ / Ctrl+- (with cells selected, a dialog asks which way to shift) |
| Formatting | Home > Font, Alignment and Number (font name (from the system fonts. In the playground, the browser asks for permission to access fonts when you first open the list), size, increase and decrease size, bold, italic, underline, borders, fill color, font color, alignment, wrap text, number format, currency, percent, thousands separator, decimal places) and "Clear", Ctrl+B / Ctrl+I / Ctrl+U / Ctrl+5 (strikethrough). "Format Cells" (Ctrl+1, right-click, the button at the bottom right of the Font, Alignment and Number groups, "More Number Formats…" in the number format list), like the shape format pane, opens in the right pane (the width can be changed by dragging its left edge) and shows the same items as Excel's dialog in icon tabs, writing each changed item immediately: Number (number, currency, date, time, percentage, custom and so on, with a sample. Dates support Japanese eras too. Can also be set on empty cells), Text (Font: font name, style, size, underline, color, normal font; Effects: strikethrough, superscript, subscript; a preview that also reflects the fill; Alignment: horizontal, indent, vertical, wrap, shrink to fit, merge cells, vertical text and angle, text direction), Fill and Border (background color, pattern color and type; for borders, the line style and color, none / outline / inside, and each side and diagonal lines by buttons or by clicking the preview), and Properties (protection (locked, hidden), the conditional formatting rules applied to the selection (click to open Manage Rules), the defined names that refer to the selection (click to select that range)). The order of the tabs (Text → Fill → Properties) and the item names match the shape and control panes. Japanese-era dates can be displayed (`ggge`, the gannen "元年" in `[$-ja-JP-x-gannen]`, the built-in Japanese-era formats) and entered (`R1/5/1`, `令和元年5月1日`), and in a Japanese-era cell the formula bar also shows `R1/5/1` |
| Merging | Home > Merge & Center (from the ▾: Merge Across, Merge Cells, Unmerge Cells) |
| Column width, row height | Drag the border between column headings or row numbers (double-click to fit the content). Home > Format and the right-click menu of the headings: enter a value, AutoFit, hide, unhide |
| Grouping, outline | Data > Group (Shift+Alt+Right), Ungroup (Shift+Alt+Left; Clear Outline from its ▾), Show Detail, Hide Detail. With whole rows or columns selected, those are grouped; with cells selected, a dialog asks rows or columns. Grouped rows get Excel's lines and buttons left of the row numbers (columns: above the column headings): − collapses, + expands, 1 2 3 show down to that level. The button at the corner of the Outline group sets whether the summary rows are below the detail and the summary columns to its right (not on a sheet with a table, as in Excel). A protected sheet cannot be grouped or collapsed |
| Sorting, filtering | Home > Sort & Filter; Data > Sort A to Z / Z to A, Sort (by multiple columns), Filter (Ctrl+Shift+L), Clear; from the ▾ on a heading: sort, filter by choosing values, Number Filters and Text Filters (up to two conditions), Top 10. Data > Advanced (Advanced Filter: the list range, the criteria range and where to copy to, in place or to another location, unique records only; Clear shows the rows filtered in place again). Data > Remove Duplicates (the columns, and whether the first row is headings; how many were removed and how many remain, in Excel's message) |
| Sheets | Right-click a tab (Insert…, Delete, Rename, Move or Copy, Tab Color…), double-click a tab to rename in place, ＋ at the right end to insert (sheet name, code name and tab color in one dialog) |
| Data validation | Data > Data Validation (Settings: Any value, Whole number, Decimal, List, Date, Time, Text length, Custom, with conditions such as between, Ignore blank, In-cell dropdown; Input Message; Error Alert (Stop, Warning, Information); IME mode (Japanese input). Clear All; apply to all cells with the same validation). Entered cells are checked as in Excel, and a value that does not match a rule is handled with "Retry / Cancel" or "Continue?" (conditions written as formulas, custom rules and formula entry are checked when written, and only the Stop style is rejected). From the ▾: "Circle Invalid Data" (red circles) and "Clear Validation Circles" |
| Freeze panes | View > Freeze Panes (above and left of the active cell, top row, first column, unfreeze) |
| How the sheet is shown | View > Normal, Page Break Preview (also the buttons left of the zoom in the status bar), Gridlines, Headings, and the zoom (the slider, Ctrl+wheel and so on). Saved in the workbook as Excel saves them, and not undone. The page break preview shows what is not printed in gray, frames the pages in blue, draws the breaks worked out dashed and those set by hand solid, and "Page 1" in the middle of each page (the breaks are worked out from the paper size, the orientation, the margins and the scaling or fit to pages. With A4 and the default margins they are where Excel 2021 puts them; with other fonts and settings they can be a row or a column off) |
| Print area, page breaks | View > Print Area (Set Print Area: the ranges selected, several too; Clear Print Area), Breaks (Insert Page Break above and left of the active cell, Remove Page Break, Reset All Page Breaks) |
| Tables | Insert > Table, Ctrl+T / Ctrl+L (choose the range and whether the first row is the header. If there is no header, a row of "Column1"… is inserted) |
| Hyperlinks | Insert > Link, Ctrl+K, right-click "Link" (a web page, file or e-mail, or a cell or name in the workbook. Display text and tip). Right-click "Edit Hyperlink" and "Remove Hyperlink" |
| Notes | Insert > Note, Shift+F2, right-click "New Note", "Edit Note" and "Delete Note" (Ctrl+Enter to commit) |
| Symbols and special characters | Insert > Symbols and Special Characters (inserted at the cursor in a cell being edited, or, if not editing, after the content of the active cell, starting editing) |
| Shapes, text boxes | Choose Insert > Shapes (lines, rectangles, basic shapes, block arrows, stars, callouts) or Text Box, then drag on the sheet to draw (click for the default size. Shift to keep width and height equal. Esc to cancel). For a text box, type the text after drawing |
| Pictures | Insert > Pictures (PNG, JPEG, GIF, BMP. Inserted at the position of the active cell), and pasting an image from the clipboard (such as a screenshot) with Ctrl+V |
| Moving and deleting shapes, pictures and charts | Click to select, drag to move, the surrounding handles to resize (the corners of a picture keep the aspect ratio), the yellow adjustment handle to change the shape's form (corner radius, arrow thickness, callout tip and so on), arrow keys to move by 1 pixel (Ctrl for 10), Delete to delete. For a shape's text: F2, Enter, double-click, or right-click "Edit Text…" |
| Form controls | With Insert > Controls, choose a button, check box, option button, label, group box, list box, combo box, spin button or scroll bar, then drag on the sheet to draw (click for the default size). Form controls and ActiveX controls are created, as in the form designer, in the system UI font (Yu Gothic UI on Japanese Windows 10 or later) at 10pt. As with shapes, select and drag to move, handles to resize, Delete to delete. Right-click "Format Control" opens the right pane (not a dialog; the same form as the form designer's properties) for text, on / off, input range, linked cell, selected item, current value and range, and F2 for text. ActiveX controls can also be drawn with the same "Controls", in 10 kinds including command buttons and text boxes (named `CommandButton1` and so on; events are received with `@on("CommandButton1.Click")` in the sheet's file); they can be moved, resized and deleted, and the right-click "Properties" pane offers Caption, Value, LinkedCell, ListFillRange, Min, Max, SmallChange, LargeChange and so on (inserted ones have been verified in Excel 2021 for display and clicking) |
| Shape format, rotation, stacking order | The "Shape Format" tab that appears while a shape is selected (shape fill, shape outline and weight; Bring Forward, Bring to Front, Send Backward, Send to Back; Selection Pane; Align (Align Left, Align Center, Align Right, Align Top, Align Middle, Align Bottom, Distribute Horizontally, Distribute Vertically, Snap to Grid (also by dragging with Alt held)); Rotate: right / left 90 degrees, Flip Vertical, Flip Horizontal; Size: height and width (cm); View Code). The format also appears in the right pane (tabs: Text, Fill & Line, Effects, Size & Properties, Code; "Name" under Code renames the object. Text has font, alignment and margins; Size & Properties has size, rotation, positioning and print / protection, and control settings; Code has events). You can also rotate by dragging the round handle at the top (Shift for 15° steps) or with Alt+← / Alt+→. The right-click menu also has the stacking order and "Rotate". Ctrl / Shift+click (also in the Selection Pane list) selects several, and you can move (drag, arrow keys), delete, format, rotate, reorder and resize them together |
| Series (fill handle) | Drag the ■ at the bottom right of the selection (numbers, dates and numbered text such as "No. 1" continue the series; formulas are entered with their references shifted). Double-click to fill down to the end of the adjacent column |
| Undo, redo | Home > Undo and Redo, Ctrl+Z / Ctrl+Y (in VS Code, 50 steps per workbook. When Excel or a sync changes the file, the history is cleared) |
| Shape and control events | Right-click a shape or control, "View Code" in the shape format tab, the events in the right pane, or double-click (the default event). Events are written in the sheet's file (`objects/<code name>.ras`). In VS Code this works only for the project's workbook ([VS Code extension](vscode.md#editing-in-the-sheet-preview)) |

When you insert or delete rows, columns or cells, as in Excel, formulas on all sheets, defined names, merged cells, conditional formatting, data validation, filters, notes, the positions of shapes and charts, and chart references all follow along, and formulas that depend on the edited cells are recalculated. Operations Excel refuses, such as an insertion that moves only part of a merged cell, show the reason and change nothing.

Operations specific to VS Code (checking events in run mode, the shortcuts the sheet preview receives, how to write shape and control events) are in the [VS Code extension](vscode.md#editing-in-the-sheet-preview).

## Editing from the command line (ras book edit)

The same editing can be done from the command line (it can also be used when an AI agent fixes workbook data).

### Which to use

| To | Use |
|---|---|
| Enter and clear cells, insert and delete rows, columns and cells | `--set` / `--clear` / `--insert` / `--delete` (the same edits as `set`, `clear`, `insert` and `delete` of `--op`; the flags are shorter to type) |
| Make the other edits (formats, column widths and row heights, fitting them, sorting, shapes...) | `--op` (the table below). Many edits: put them in a file for `--ops-file` |
| Add, copy, remove and rename the sheets of the project's workbook | `ras sheet add` / `copy` / `remove` / `rename`, which also make, delete and rename the sheets' files in `objects/` |
| Add, copy, remove and rename the sheets of a workbook without files in `objects/` (such as one for tests) | `sheet` of `--op` (changes only the workbook; on the project's workbook it warns) |
| Edit while running or testing without Excel | The Excel stand-in from the program (`Range.value`, `Range.autoFit`...). To make many input workbooks, `ras book samples` |

With both flags and `--op`, the edits of the flags (`--set` → `--clear` → `--insert` → `--delete`) come first, those of `--op` after, written at once. What each of the ways can do is in [the table of workbook operations](../../book-operations.md) (Japanese).

### Entering, clearing, inserting and deleting cells

```sh
ras book edit Book.xlsm --sheet Sheet1 --set B2=100 --set "C2==B2*2"   # enter in cells (formulas and dates are read the same as when typed in Excel)
ras book edit Book.xlsm --sheet Sheet1 --clear A1:C3                    # clear formulas and values
ras book edit Book.xlsm --sheet Sheet1 --insert 3:4                     # insert rows (B:C is columns, B2:C3 is cells. --shift right shifts to the right)
ras book edit Book.xlsm --sheet Sheet1 --delete B:B                     # delete a column
ras book edit Book.xlsm --set A1=x -o build/edited.xlsm                 # write to another file (the original workbook is unchanged)
```

### --op operations

For `--op`, write the edit as JSON (one edit, or an array of them; `--op` can be given more than once. To read from a file, use `--ops-file <file>`, and `-` for standard input). The operations you can write in `"op"` are as follows.

| Category | Operations |
|---|---|
| Cells | `set` (enter), `values` (paste values row by row), `clear`, `insert` / `delete`, `copy`, `move`, `fill`, `autofill`, `pasteSpecial` |
| Formatting | `format`, `clearFormats`, `merge` / `unmerge`, `conditional`, `conditionalRules` |
| Rows and columns | `size`, `fit`, `hide`, `freeze`, `split`, `group` / `ungroup`, `outline` |
| Data | `sort`, `filter`, `filterBy`, `advancedFilter`, `showAll`, `removeDuplicates`, `table`, `validation`, `validate`, `name` (define a name) |
| Links and notes | `link`, `note`, `externalLink` (break, change or update a link to another workbook) |
| Shapes, pictures, controls | `shape`, `picture`, `object`, `control`, `activeX`, `macro` (Assign Macro) |
| Sheets | `sheet` (`add` / `copy` / `remove` / `rename`), `tabColor`, `sheetVisible`, `moveSheet`, `protect`, `standardWidth`, `view` (how it is shown), `printArea`, `pageBreak` |

Examples:

```sh
ras book edit Book.xlsm --op '{"op":"copy","sheet":"Sheet1","from":"A1:B2","to":"D1"}'   # edits specified as JSON (copy / move / fill / values and so on)
ras book edit Book.xlsm --op '{"op":"format","sheet":"Sheet1","range":"A1:D1","set":{"bold":true,"fill":"#DDEEFF","border":"all"}}'   # formatting
ras book edit Book.xlsm --op '{"op":"sort","sheet":"Sheet1","range":"A1","by":"B","desc":true}'    # sort (filter / filterBy / size / hide / merge / autofill are similar)
ras book edit Book.xlsm --op '{"op":"freeze","sheet":"Sheet1","at":"B2"}'    # freeze panes (row 1 and column A. "off":true unfreezes)
ras book edit Book.xlsm --op '{"op":"split","sheet":"Sheet1","at":"C4"}'    # split the window (3 rows and 2 columns from the top left shown. "off":true removes it)
ras book edit Book.xlsm --op '{"op":"externalLink","action":"break","link":"source.xlsx"}'   # break a link to another workbook ("change" with "to" changes it, "update" reads its values again)
ras book edit Book.xlsm --op '{"op":"table","sheet":"Sheet1","range":"A1:D20"}'    # make a table ("header":false inserts a header row, "name" gives the name)
ras book edit Book.xlsm --op '{"op":"link","sheet":"Sheet1","range":"B2","url":"https://example.com"}'   # hyperlink ("to":"Sheet2!A1" for a place in the workbook, "off":true removes it)
ras book edit Book.xlsm --op '{"op":"note","sheet":"Sheet1","at":"B2","text":"Checked"}'   # note ("off":true removes it)
ras book edit Book.xlsm --op '{"op":"conditional","sheet":"Sheet1","range":"D2:D20","type":"cellIs","operator":"greaterThan","values":["1000"],"format":{"color":"#9C0006","fill":"#FFC7CE"}}'   # conditional formatting (also dataBar, colorScale, iconSet, expression and so on. "clear":true clears the rules. conditionalRules reorders, deletes and edits)
ras book edit Book.xlsm --op '{"op":"validation","sheet":"Sheet1","range":"C2:C20","type":"whole","operator":"between","formula1":"1","formula2":"100","error":"Enter a number from 1 to 100"}'   # data validation (also list, date, custom and so on. "formula1":"\"red,blue\"" gives the values of a list, "clear":true clears. Putting {"op":"validate","range":"C2"} after an entry stops the edit on a value that does not match the rule)
ras book edit Book.xlsm --op '{"op":"shape","sheet":"Sheet1","shape":"roundRect","at":"B2","width":120,"height":40,"text":"Total"}'   # shape ("range":"B2:D4" lays it over a range. Also textBox, line, arrow and so on)
ras book edit Book.xlsm --op '{"op":"picture","sheet":"Sheet1","file":"logo.png","at":"F2","width":200}'   # picture (or base64 in "data". If the size is omitted, the picture's own size is used)
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"Picture 2","at":"H2"}'   # move a shape, picture or chart ("width" and "height" resize, "text" sets the shape's text, "delete":true deletes)
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"Rectangle 2","rename":"Heading frame"}'   # rename a shape, picture, chart or control (an ActiveX control's name is its VBA name, so fix @on("Name.Event") too)
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","find":{"text":"No.3","in":"A1:H40"},"text":"No.4"}'   # choose among shapes of the same name by text and place ("at": the top left cell, "nth": which)
ras book edit Book.xlsm --op '{"op":"duplicate","sheet":"Sheet1","name":"Line Callout 2 117","at":"F20"}'   # duplicate a shape or picture (12 points right and down without a position; "find" chooses too; "rename" names it)
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"Oval 1","fill":"#FF0000","line":null,"rotation":30,"order":"front"}'   # fill, line ("lineWidth" for the weight), rotation ("flipH" and "flipV" flip), text alignment ("textAnchor": t / ctr / b, "textWrap", "inset": {"left": 0} and so on, in points), effects ("shadow": {"angle": 45, "distance": 3}, "glow": {"color": "#FFC000", "size": 8}, "reflection": {"size": 35}. null for none), properties ("placement": twoCell / oneCell / absolute, "print", "locked", "lockText"), adjustment values ("adjust": {"adj": 25000}), stacking order (front / forward / backward / back)
ras book edit Book.xlsm --op '{"op":"control","sheet":"Sheet1","control":"button","at":"B2","text":"Total","macro":"Module1.run"}'   # form control (checkBox, listBox and so on. "link" for the linked cell, "items" for the list range)
ras book edit Book.xlsm --op '{"op":"activeX","sheet":"Sheet1","control":"commandButton","at":"B4"}'   # ActiveX control (textBox, comboBox and so on. The name is CommandButton1 and so on; it can also be given with "name")
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","shape":1025,"at":"D2"}'   # move a form control ("delete":true deletes. It can also be specified by name)
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"Check Box 2","text":"Checked","link":"$C$2","checked":true}'   # text, linked cell and state (also "items", "selected", "value", "min", "max", "step", "page". The linked cell is also filled in. The same for ActiveX controls)
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"CommandButton1","font":{"name":"Yu Gothic","size":11,"bold":true},"foreColor":"#C00000","backColor":"#FFF2CC"}'   # properties of an ActiveX control ("backStyle": opaque / transparent, "enabled", "wordWrap", "autoSize", also "placement", "print", "locked", "altText". A null color means the default color)
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"Button 1","font":{"size":12,"bold":true},"foreColor":"#0070C0","textAlign":"center","textVAlign":"center","inset":{"left":3.6}}'   # font, alignment and margins of a form control button ("insetAuto": true for automatic. "lockText", "placement", "print", "locked", "altText" work on all form controls)
ras book edit Book.xlsm --op '{"op":"sort","sheet":"Sheet1","range":"A1","keys":[{"by":"C"},{"by":"D","desc":true}]}'    # sort by multiple columns
ras book edit Book.xlsm --op '{"op":"filterBy","sheet":"Sheet1","column":"D","criteria":[[">=","100"],["<","500"]]}'   # number filter ("top":10 for Top 10)
ras book edit Book.xlsm --op '{"op":"removeDuplicates","sheet":"Sheet1","range":"A1","columns":["A","C"]}'   # remove duplicates (the rows whose A and C repeat a row before them; "header" says whether the first row is headings, guessed without it)
ras book edit Book.xlsm --op '{"op":"advancedFilter","sheet":"Sheet1","range":"A1:D20","criteria":"F1:G2"}'   # advanced filter (by the criteria range; "copyTo":"Sheet2!A1" copies the rows, "unique":true leaves out repeats; {"op":"showAll"} shows the rows again)
ras book edit Book.xlsm --op '{"op":"view","sheet":"Sheet1","view":"pageBreakPreview","zoom":70,"gridlines":false,"headings":false}'   # how the sheet is shown ("view": normal / pageBreakPreview / pageLayout)
ras book edit Book.xlsm --op '{"op":"printArea","sheet":"Sheet1","range":"A1:H40"}'   # print area ("A1:H40 J1:K5" for several, "off":true clears it)
ras book edit Book.xlsm --op '{"op":"pageBreak","sheet":"Sheet1","at":"A21"}'   # page break (above and left of the cell; "off":true removes it, "reset":true removes them all)
ras book edit Book.xlsm --op '{"op":"fit","sheet":"Sheet1","range":"A:D"}'   # AutoFit column widths ("3:10" for row heights; "range":"A1:D20","columns":true fits to those cells only; text widths are estimated from the font's name and size)
ras book edit Book.xlsm --op '{"op":"group","sheet":"Sheet1","range":"2:9"}'   # group rows ("B:D" for columns; grouping again goes one level deeper, 8 levels at most; {"op":"ungroup",…} ungroups)
ras book edit Book.xlsm --op '{"op":"outline","sheet":"Sheet1","range":"10:10","show":false}'   # hide the detail (one summary row or column, or one row or column inside the group; "show":true shows it)
ras book edit Book.xlsm --op '{"op":"outline","sheet":"Sheet1","rowLevels":2,"columnLevels":1}'   # show the rows down to level 2 and the columns down to level 1 (the outline's 1 2 3 buttons; one of them is enough)
ras book edit Book.xlsm --op '{"op":"outline","sheet":"Sheet1","clear":true}'   # clear the outline ("range":"A5:C9" for those rows and columns only). Also "range":"3:5","level":2 (sets the level; 1 is no group) and "summaryBelow":false / "summaryRight":false (summary rows above, summary columns to the left)
```

## How writing works and its limits

- The file is written by putting back into the original workbook's XML only the cells that changed. The VBA project (including its signature), shapes, pictures, controls, styles and unchanged sheets remain as the original bytes (when a shape or picture is inserted, moved or deleted, only the sheet's drawing part and the image parts are rewritten). Formulas that cannot be calculated without Excel, such as formulas that call VBA functions, are also kept as formulas.
- Before writing, the rewritten file is read back to confirm that the cells match the result of the edits. For the project's workbook, the previous file is kept in `build/backup/`.
- A workbook that is open in Excel is not rewritten (it is an error; close it in Excel first).
- Inserting or deleting columns that span a table's columns, and inserting or deleting on a sheet that has a PivotTable, cannot be done by rewriting the file (do them in Excel).
- New formatting is added to the end of the original styles (`xl/styles.xml`). The numbers of existing formats do not change.
- The following cannot be done yet: creating icon sets where each icon is chosen individually in conditional formatting, filtering by color or icon, editing threaded comments, shape gradients, line types, shadows (outer), effects other than glow and reflection (blur, 3-D and so on), text formatting, inserting charts, and clicking cells on other sheets to insert references while entering a formula. The HTML made by `ras book view` (opened in the browser) is read-only. What each of the grid, `ras book edit` and the Excel stand-in (programs run by `ras run` and `ras test`) can do is summarized in the [table of workbook operations](../../book-operations.md) (Japanese).
