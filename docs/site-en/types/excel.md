---
title: Excel
description: The bundled type definitions for the Excel object model (Application, Workbook, Worksheet, Range, etc.) and the Excel globals.
api: Excel, excel.d.ras
---

These are the type definitions (an excerpt) of the Excel object model bundled with RAS. They are used for completion and type checking, and members not listed here are errors (members of a value of type `object` are late-bound and are not checked).

- In RAS source, members and globals are written in camelCase (`ws.cells(r, 1).value`, `application.screenUpdating`). The generated VBA uses the type library spelling (`Cells`, `ScreenUpdating`). The "VBA:" of each entry gives that spelling. Writing the VBA spelling also works, but it produces a warning and can be rewritten with `ras check --fix`.
- Type names are written with the namespace, as in `Excel.Range`. Enum constants (`xlUp`, `xlSheetVisible`) can be written without qualification.
- Properties that take arguments in VBA (`Cells`, `Range`, `Offset`, etc.) are declared as methods. Those whose arguments are all optional can also be written without parentheses (`ws.cells`).
- Only some members work when running without Excel (`ras run` / `ras test` and the playground). `ras check --target stand-in` warns about members that cannot be used before you run.

Extension methods (`range.lastRow()`, `ws.find()`, `book.sheet()`, etc.) are in [Range, sheets and workbooks](../api/range.md).
