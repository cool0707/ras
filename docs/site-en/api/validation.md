---
title: Input validation (validation)
description: Validate form input with zod-style rules and show errors under the controls (FormValidator).
api: validation
---

Validates user form input with zod-style rules and shows errors in the label under each control. A control is validated when its input is committed (focus leaves it), and once a control has been committed it is validated again on every later change (the error disappears as soon as you fix the input).

If you put a `FormValidator` in a module variable of the form's code-behind, the compiler connects the `Exit` (input commit) and `Change` events of the form's input controls to its `commit` / `edit`.

```typescript
// forms/frmOrder.ras
import * as z from "validation";

const form = new z.FormValidator();       // placed in a module variable, so the controls' events are connected

function constructor() {
    form.rule(this.txtName, z.string().required("Enter a name").max(20));
}

@on("btnOK.Click")
function ok() {
    if (!form.validateAll()) return;      // validates everything, shows the errors and moves focus to the first error
    this.close(this.txtName.text);
}
```

Build a schema (`ValidationSchema`) with `z.string()` / `z.int()` / `z.number()` / `z.date()` / `z.boolean()` and chain rule methods onto it (they all return the same schema). The message you pass to `int` / `number` / `date` becomes the error for input of the wrong type (`"abc"`). When you want to change the rules depending on earlier input, you can call `form.rule` / `form.remove` again at any time.

The same schema can also be passed to `rule()` of a [dialog](dialog.md) item.
