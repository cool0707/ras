---
title: Commands
description: List of ras commands (init, check, build, pack, sync, run, test, book, sheet, form, explain and more).
---

`ras <command> --help` shows the options of each. From outside the project folder, specify it with `ras --project <folder> <command>`.

## Project

| Command | Description |
|---|---|
| `ras init [<folder>] [--workbook Book.xlsm]` | Creates `ras.toml`, `src/main.ras`, `AGENTS.md` and an empty macro-enabled workbook |
| `ras check [--fix]` | Type check and lint. `--fix` writes mechanically fixable warnings (such as names spelled the VBA way) back to the source. `--target stand-in` also warns about APIs that cannot be used in runs without Excel |
| `ras project rename <name>` | Renames the project (`name` in `ras.toml`, the workbook's file name and `workbook`, the folder's name; `--keep-folder`, `--keep-workbook`, `--dry-run`) |
| `ras fmt` | Formats the code |
| `ras typegen <type library>` | Makes type definitions in `types/<library name>.d.ras` from a COM type library (`.tlb` / `.dll` / `.olb`; `-o`, `--stdout`; [Project structure](project.md)) |
| `ras build [--release]` | Writes `.bas` / `.cls` / `.rasmap` files to `build/`. With `--target js`, writes JavaScript for debug runs to `build/debug/` |
| `ras watch` | Watches for changes and rebuilds (also packs if the workbook is closed) |

## Writing to the workbook ([Syncing with and importing from Excel](sync.md))

| Command | Description |
|---|---|
| `ras pack [<workbook>] [--overwrite]` | Writes directly into the workbook's VBA project without starting Excel |
| `ras pack --web` | Embeds the sources other than the tests in the workbook with the VBA (a workbook [RAS on web](web.md) can run; `--no-web` leaves them out) |
| `ras pack --via-excel` | Starts an Excel that is not shown, writes through it and saves (Windows only; the workbook's macros do not run) |
| `ras setup [--check] [--yes] [--disable]` | Turns on Excel's "Trust access to the VBA project object model" (needed by `ras sync` and `--via-excel`; Windows only) |
| `ras unpack [<workbook>]` | Extracts the handwritten VBA in the workbook into `vba/` |
| `ras unpack --web [--out <folder>] <workbook>` | Extracts the sources `ras pack --web` embedded as a project folder |
| `ras sync --pull` | Takes the handwritten VBA of the workbook file into `vba/` (keeping changes made only in `vba/`; [Sync](sync.md#keeping-handwritten-vba-in-vba)) |
| `ras sync` | Applies to the workbook open in Excel (Windows only) |
| `ras form new <name>` / `ras form pull` / `ras form check` | Create a user form skeleton, extract forms from the workbook, and check them ([User forms](forms.md)) |
| `ras sheet list` / `add` / `copy` / `rename` / `remove` | List, add, copy, rename and delete sheets, in the workbook and the `objects/` files together ([Sheets and workbook code](sheets.md)) |

## Running and verifying without Excel

| Command | Description |
|---|---|
| `ras run [<Module.func>]` | Runs a function without Excel and shows the output, errors and changed cells ([Running without Excel](run.md)) |
| `ras test [<file>...]` | Runs the tests in `test/**/*.test.ras` without Excel ([Testing](test.md)) |
| `ras book dump` / `diff` / `grep` / `view` / `edit` | Print the contents of a workbook as text, compare two workbooks, find in every sheet, show it as a grid, and edit cells ([Viewing, comparing and editing workbooks](book.md)) |

## Looking things up

| Command | Description |
|---|---|
| `ras explain <code>` | Explanation, typical causes and fixes for an error or warning code (such as `E0301`) |
| `ras doc <name>` | Signature, description, VBA name and stand-in support of an API of Excel, VBA or a library (`--list` lists the members, `--stand-in` the [stand-in support](standin.md)) |
| `ras cheatsheet` | Cheat sheet of syntax and Excel operations ([Cheat sheet](cheatsheet.md)) |
| `ras lsp --stdio` | Starts as a language server (used by the VS Code extension) |

`check`, `build`, `pack`, `run` and `test` print diagnostics as JSON, one per line, with `--message-format json`.

```sh
ras check --message-format json
ras explain E0320
ras doc Range.find
ras doc --list Excel.Worksheet
```

The implementation status of each command is in [Status and verification](status.md#commands).
