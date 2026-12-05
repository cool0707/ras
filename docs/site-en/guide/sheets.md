---
title: Sheet and workbook code
description: Sheet and ThisWorkbook code written in files under objects/, how to receive events (@on, on / addEventListener), the ribbon (ribbon.xml, @ribbon), and ras sheet.
---

Files in `src/` become standard modules, and files in `objects/` directly under the project become the modules of sheets and `ThisWorkbook` (the "Microsoft Excel Objects" in the VBE). RAS files and VBA modules correspond one to one (spec §12.1.1), and the file becomes the whole module (spec §12.2).

```typescript
// objects/Sheet1.ras (the module of the sheet with code name Sheet1)
@on("Worksheet.Change")
function onChange(target: Excel.Range) {
    this.range("D1").value = target.address;      // this is this sheet (VBA's Me)
}

/** Can be called from other modules as Sheet1.clearInput(). */
export function clearInput() {
    this.range("A2:C100").clearContents();
}
```

- The file name is the sheet's code name (not the name on the sheet tab, but the name shown in the VBE project). If the workbook has no sheet with that code name, it is an error. The workbook's module is `objects/ThisWorkbook.ras`.
- Events are received with `@on("Worksheet.<event>")` in a sheet file and `@on("Workbook.<event>")` in `ThisWorkbook.ras`. They cannot be written in files in `src/`. Do not write a function named `Worksheet_Change`.
- Events of ActiveX controls on a sheet are `@on("CommandButton1.Click")`; for shapes and Form controls, `@on("Button 1.Click")`.
- Things that VBA cannot place in a document module (`export`ed variables and constants, structs and classes, `@udf`, etc.) are errors. Put shared things in a module in `src/` and `import` them.

## Event handlers attached at run time

To attach the same handling to many controls, or to attach and detach it conditionally, attach it from any file with `target.on("event", handler)` (`addEventListener` is the same). Detach it with the `off()` it returns ([RAS_Listener](../api/errors.md). Spec §12.2.3). In a sheet file, you can also write `this.CommandButton1.on("Click", ...)` for a control on the sheet.

```typescript
// src/watch.ras
export function startWatch() {
    Sheet1.on("Change", (target) => {
        debug.print(target.address);
    });
    application.on("SheetActivate", (sh) => {
        debug.print("activate");
    });
}
```

In a form, you can attach to all members of a collection, as in `this.controls.on("Change", (c) => { … })`. For a shape or Form control button, register a macro with `shape.on("Click", reload)` (`OnAction`).

## The ribbon

The ribbon of the workbook is written in `ribbon.xml` at the root of the project (Office's Custom UI XML), and the functions its buttons call are written in files under `src/` with `@ribbon` (spec §12.5). `ras pack` writes `ribbon.xml` into the workbook.

```xml
<!-- ribbon.xml -->
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="onLoad">
  <ribbon><tabs><tab id="rasTab" label="Reports">
    <group id="main" label="Run">
      <button id="run" label="Run" size="large" imageMso="HappyFace" onAction="run"/>
      <button id="clear" getLabel="getLabel" onAction="clear"/>
    </group>
  </tab></tabs></ribbon>
</customUI>
```

```typescript
// src/ribbon.ras
@ribbon
function onLoad(ribbon: Office.IRibbonUI) {
}

@ribbon
function run(control: Office.IRibbonControl) {
    Sheet1.range("A1").value = "Summary";
    ribbonUI().invalidate();          // makes getLabel and the like be called again
}

@ribbon
function clear(control: Office.IRibbonControl) {
    Sheet1.range("A2:C100").clearContents();
}

@ribbon
function getLabel(control: Office.IRibbonControl): string {
    return `Clear (${Sheet1.usedRange.rows.count} rows)`;
}
```

- Arguments follow the shape of the Office callback (`(control, pressed: boolean)` for the `onAction` of a toggle button). Callbacks that give a value, such as `getLabel` and `getEnabled`, return it.
- Like macros, callbacks get the error dialog and the restoring of the application state.
- `ribbonUI()` returns the `IRibbonUI` that `onLoad` received. It keeps working after VBA is reset, for example when you fix code in the VBE (`null` in runs without Excel).
- When a callback written in the XML is no `@ribbon` function, `ras pack` warns.
- `ras unpack` extracts the ribbon of the workbook into `ribbon.xml` (when the project has none).

## Adding, copying, deleting, and renaming sheets

Instead of creating or deleting files in `objects/` directly, use `ras sheet` ("RAS: Add Sheet" and so on in VS Code) to change the workbook's sheets and the files together (spec §14.16).

```sh
ras sheet list                                   # list of sheets (tab name, code name, file)
ras sheet add Summary --after Sheet1             # adds a sheet and creates objects/Sheet3.ras
ras sheet copy Sheet1 April                      # copies the sheet and also copies objects/Sheet1.ras
ras sheet rename Sheet1 --name Revenue --code-name Sales   # also changes the file name and source references (Sheet1.…)
ras sheet remove Sheet3                          # stops with the reason if there is code or references (--force deletes)
```

If the workbook is closed, it rewrites the workbook file; if it is open in Excel, it operates Excel (Windows only).

On sync (`ras sync`, `ras watch`, VS Code) and `ras pack` (including when VS Code creates a project), for each sheet and `ThisWorkbook` in the workbook, the file `objects/Sheet1.ras` / `objects/ThisWorkbook.ras` is created if it does not exist (spec §14.7.2. It can be turned off with `[sync]` `sheet-files = false` in `ras.toml`). The created file contains only comments with examples of how to write, and does not change the workbook's module until you write code.
