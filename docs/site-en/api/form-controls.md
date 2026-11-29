---
title: Form controls
description: The progress bar (ProgressBar) and the file / folder picker (FilePicker) you can place on a user form.
api: progressbar, filepicker
---

These are controls provided by RAS that you can place in a user form design (`forms/<name>.form.json`). They are built by combining labels, text boxes and buttons, for things MSForms does not have. The form holds an object of this class under the control's name (`this.pbWork`), and you operate it by reading and writing properties, like any other control.

## Progress bar (ProgressBar)

```json
{ "id": "pb", "name": "pbWork", "type": "ProgressBar", "caption": "Working", "value": 0,
  "left": 12, "top": 12, "width": 240, "height": 24 }
```

When written, it becomes four labels (`<name>_Track`, `<name>_Bar`, `<name>_Caption`, `<name>_Value`). If the design does not specify the bar color (`barColor`), the Windows accent color is used when the form is loaded.

## File / folder picker (FilePicker)

```json
{ "id": "fp", "name": "fpBook", "type": "FilePicker", "left": 12, "top": 12, "width": 240,
  "title": "Select a workbook", "filters": [{ "description": "Excel workbooks", "extensions": "*.xlsx; *.xlsm" }] }
```

It becomes a text box `<name>_Text` that holds the path, with a button `<name>_Button` attached to its right. Pressing the button shows `Application.FileDialog` and puts the chosen path in the field. You can also type or paste into the field directly.

```typescript
// forms/frmImport.ras
@on("fpBook.Change")                       // the field's event (typing, pasting, or choosing with the button)
function changed() {
    this.btnOK.enabled = this.fpBook.path != "";
}

@on("btnOK.Click")
function ok() {
    this.pbWork.caption = "Importing";
    this.pbWork.value = 50;
    this.close(this.fpBook.path);           // the (first) path in the field
}
```
