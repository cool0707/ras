---
title: Dialogs (dialog)
description: Dialogs built purely in code, without designing a form (choose, Dialog, Progress).
api: dialog
---

Build a dialog that just picks a button, a dialog with input fields plus OK / Cancel, and a modeless progress bar that shows how far a task has got, all in code without creating a form design (`forms/`). The bundled empty form `RAS_Dialog` is written into the workbook and lays out the controls at run time (only when you use this module).

```typescript
import { Dialog, choose, Progress } from "dialog";
import * as z from "validation";

// A dialog with arbitrary buttons: the index (from 0) of the button pressed. × and Esc give -1
export function confirmClear(): boolean {
    return choose("Clear the input?", ["Clear", "Cancel"], title: "Confirm", cancel: 1) == 0;
}

// A dialog with input fields (the default buttons are OK and Cancel)
export function askExport() {
    const d = new Dialog("Export", "Choose the output settings");
    const kind = d.select("Format", ["CSV", "TSV"]);
    const file = d.file("Output file", dialogType: 2).required("Choose an output file");
    const head = d.checkbox("Include headings", true);
    const memo = d.text("Memo", "", multiline: true).rule(z.string().max(200));
    if (d.show() != 0) return;                               // 0: OK, 1: Cancel, -1: ×
    debug.print(kind.text, file.text, head.checked, memo.text);
}

// A modeless progress bar (shown as soon as it is created; cancelled is set by the stop button or ×)
export function rebuildAll() {
    const last = Sheet1.lastRow();
    const p = new Progress("Totaling", max: last);
    for (let r = 1; r <= last; r++) {
        if (p.cancelled) break;
        p.value = r;
        p.message = `Row ${r} / ${last}`;
    }
    p.close();
}
```

For user forms that have a form design, see [User forms](../guide/forms.md).
