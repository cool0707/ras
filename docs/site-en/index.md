---
title: RAS
description: Reference for RAS, a language with TypeScript-like syntax that converts to VBA and runs in Excel. Develop Excel macros with type checking, tests, and execution without Excel.
---

<div class="hero">
<div class="hero-text">
<div class="badges"><span class="badge strong">TypeScript-like syntax</span><span class="badge">Converts to VBA (.bas / .cls)</span><span class="badge">Run and test without Excel</span></div>
<h1 class="hero-title">Another language<br>for Excel VBA.</h1>
<p class="lead">RAS is a scripting language you develop in with TypeScript-like syntax and compile to Excel VBA code.</p>
<div class="cta"><a class="button primary" href="/playground/">Try it in the browser</a><a class="button" href="guide/first-steps-vscode.md">Your first RAS project</a><a class="button" href="guide/cheatsheet.md">Cheat sheet</a></div>
</div>
<img class="hero-logo" src="../../editors/vscode/images/icon.png" alt="">
</div>

```typescript
// src/report.ras
@fast
export function rebuildReport() {
    const ws = Sheet1;
    const last = ws.lastRow();
    for (let r = 2; r <= last; r++) {
        ws.cells(r, 3).value = r * 2;      // Each loop is converted to a bulk Range ⇔ array transfer
    }
}

// Collections can be handled like arrays (expanded to For Each loops)
export function visibleSheetNames(): string[] {
    return worksheets.filter(ws => ws.visible == xlSheetVisible).map(ws => ws.name);
}
```

Excel / VBA members and globals are written with JavaScript naming conventions (camelCase): `ws.cells(r, 1).value`, `msgBox(...)`. The generated VBA uses the original spelling (`ws.Cells(r, 1).Value`).

<div class="cards">
<div class="card"><h3><a href="/playground/">Playground</a></h3><p>Without installing anything, write RAS in the browser, convert it to VBA, and run and test it without Excel. You can also download the result as .xlsm.</p></div>
<div class="card"><h3><a href="guide/first-steps-vscode.md">Your first RAS project (VS Code)</a></h3><p>Install the VS Code extension, create a project from the UI, debug it, and write it to a workbook.</p></div>
<div class="card"><h3><a href="guide/first-steps-cli.md">Your first RAS project (command line)</a></h3><p>Create a project and write it to a workbook with <code>ras init</code>, <code>ras check</code>, <code>ras run</code>, and <code>ras pack</code>.</p></div>
<div class="card"><h3><a href="guide/cheatsheet.md">Cheat sheet</a></h3><p>Differences from TypeScript, types, syntax, Excel operations, tests, and commands on a single page.</p></div>
<div class="card"><h3><a href="guide/run.md">Run without Excel</a></h3><p>With <code>ras run</code>, <code>ras test</code>, and <code>ras book</code>, write, run, and verify even on Mac, Linux, and CI.</p></div>
<div class="card"><h3><a href="api/range.md">Bundled libraries</a></h3><p>Range extension methods, fs, csv, json, xml, dialogs built in code, and input validation.</p></div>
<div class="card"><h3><a href="types/excel.md">Excel and VBA type definitions</a></h3><p>A list of the Excel, VBA, Office, MSForms, and Scripting members used for completion and type checking.</p></div>
</div>

## What you can do with RAS

<section class="feature">

### Excel VBA development, made comfortable from end to end.

<p class="feature-lead">Write, verify, put it in the workbook, fix it. The development flow that was manual work in the VBE becomes one continuous process in VS Code and the command line.</p>

<div class="points">
<div class="point"><h4>Type checking</h4><p>Types such as <code>int</code> / <code>string</code> and Excel object types reveal mistakes before you run. It also warns about VBA pitfalls such as implicit type conversion, a forgotten <code>Set</code>, and reliance on the selected sheet.</p></div>
<div class="point"><h4>Completion</h4><p>Completion of Excel and VBA members, hovers with types and descriptions, argument information, go to definition, rename, and automatic <code>import</code> of names you have not imported yet. The playground offers the same completion.</p></div>
<div class="point"><h4>Compilation</h4><p>Converts to readable VBA (.bas / .cls). Loops that read and write cells one by one become bulk Range and array transfers, and <code>map</code> / <code>filter</code> become loops. <code>ras pack</code> writes to a workbook without launching Excel, and <code>ras sync</code> applies changes to an open workbook.</p></div>
<div class="point"><h4>Testing</h4><p>Write tests in the same form as vitest in <code>test/*.test.ras</code> and run them with <code>ras test</code>. The workbook is restored to its original state for every test, and dialogs such as <code>msgBox</code> are replaced.</p></div>
<div class="point"><h4>Debugging</h4><p>In VS Code, set breakpoints in <code>.ras</code> files, step through the code, and inspect variables and watch expressions. On Windows it runs against the real Excel; elsewhere it runs against the Excel stand-in.</p></div>
<div class="point"><h4>From existing VBA</h4><p>Handwritten VBA and user forms in a workbook can be converted to RAS and imported. Lines that could not be converted are kept as comments and reported as warnings.</p></div>
</div>

<p class="more"><a href="guide/first-steps-vscode.md">Your first RAS project (VS Code)</a> ・ <a href="guide/first-steps-cli.md">Your first RAS project (command line)</a> ・ <a href="guide/test.md">Testing</a> ・ <a href="guide/debug.md">Debugging</a> ・ <a href="guide/sync.md">Syncing and importing with Excel</a></p>

</section>

<section class="feature">

### Building and using forms, made simpler.

<p class="feature-lead">Design by drag and drop. Build purely in code. With RAS you can create forms freely to suit the purpose. Event handling and input validation are written in code you are used to.</p>

<div class="split">
<div class="split-col">
<p class="split-title">Build in the designer</p>
<figure class="shot"><img src="images/form-designer.png" alt="The user form designer. Place controls from the toolbox on the left and edit properties in the panel on the right" width="887" height="470" loading="lazy"></figure>

```typescript
// forms/frmEntry.ras — form code
import * as z from "validation";

const form = new z.FormValidator();

function constructor() {
    form.rule(this.txtName,
        z.string().required("Enter a name").max(20));
}

@on("btnOK.Click")
function ok() {
    if (!form.validateAll()) return;  // Show errors under the fields
    this.close(this.txtName.text);
}
```

</div>
<div class="split-col">
<p class="split-title">Build purely in code</p>

```typescript
// src/settings.ras — a dialog built without a designer
import { Dialog, choose } from "dialog";
import * as z from "validation";

export function askExport() {
    const d = new Dialog("Export");
    const kind = d.select("Format", ["CSV", "TSV"]);
    const file = d.file("Output", dialogType: 2)
        .required("Choose an output location");
    const memo = d.text("Memo").rule(z.string().max(200));
    if (d.show() != 0) return;        // 0 is OK
    debug.print(kind.text, file.text, memo.text);
}

export function confirmClear(): boolean {
    const buttons = ["Clear", "Cancel"];
    return choose("Clear the input?", buttons, cancel: 1) == 0;
}
```

</div>
</div>

<p class="more"><a href="guide/forms.md">User forms</a> ・ <a href="api/dialog.md">Dialogs</a> ・ <a href="api/validation.md">Input validation</a> ・ <a href="api/form-controls.md">Form controls</a></p>

</section>

<section class="feature">

### Develop even without Excel.

<p class="feature-lead">The Excel stand-in loads workbooks, so you can run the write, run, verify cycle on Mac, Linux, and CI too. The original workbook is never modified.</p>

<div class="points">
<div class="point"><h4>Run</h4><p><code>ras run</code> runs a function and shows the output of <code>debug.print</code>, the <code>.ras</code> location of run-time errors, and the cells that changed. You can also specify responses to dialogs.</p></div>
<div class="point"><h4>Test</h4><p><code>ras test</code> does not launch Excel, so it works on CI as is. Formulas are recalculated every time a cell is rewritten.</p></div>
<div class="point"><h4>Edit workbooks</h4><p>With <code>ras book</code>, look inside a workbook (<code>dump</code> / <code>view</code>), compare before and after a run (<code>diff</code>), and edit cells, rows, and formatting (<code>edit</code>). You can also edit in the sheet preview in VS Code.</p></div>
</div>

```sh
$ ras run Report.rebuildReport
Changed cells (Book.xlsx → build/debug/workbooks/Book.xlsx):
Sheet1:
  D2	(empty) → 6
  D3	(empty) → 10
2 differences (structure 0, cells 2, names 0)
```

<p class="note">The stand-in supports only some Excel features. Operations that need Excel itself, such as calling handwritten VBA or <code>Application.OnTime</code>, do not work. <code>ras check --target stand-in</code> tells you before you run whether the APIs you use are supported.</p>

<p class="more"><a href="guide/run.md">Run without Excel</a> ・ <a href="guide/book.md">Inspect and compare workbooks</a> ・ <a href="guide/book-edit.md">Edit workbooks</a> ・ <a href="/playground/">Playground</a></p>

</section>

<section class="feature">

### Develop together with AI agents.

<p class="feature-lead">A typed language, a specification that writes everything down, and a CLI that lets you verify results without Excel. AI agents (such as Claude Code) can write and verify on their own without relying on guesses.</p>

<div class="points">
<div class="point"><h4>Guide and specification</h4><p><code>ras init</code> places <code>AGENTS.md</code>, a guide for agents. Look up syntax with <code>ras cheatsheet</code>, and every rule in the language specification and <code>llms.txt</code>.</p></div>
<div class="point"><h4>Type definitions</h4><p>The members of Excel, VBA, Office, and MSForms are type definitions, so <code>ras check</code> points out nonexistent methods and wrong arguments right away. Plausible mistakes never reach the workbook.</p></div>
<div class="point"><h4>Machine-readable CLI</h4><p>Diagnostics come as one JSON object per line with <code>--message-format json</code>. <code>ras explain</code> explains how to fix an error, and <code>ras check --fix</code> fixes the warnings that can be fixed mechanically.</p></div>
</div>

An agent can learn about the workbook without guessing, check what it wrote, and verify the cells that result from running it.

```sh
ras book dump --sheet Sheet1 --range A1:F20   # 1. Learn about the workbook
ras check --message-format json               # 2. Check
ras run Report.rebuildReport                  # 3. Run
ras test                                      # 4. Verify
```

<p class="more"><a href="guide/ai.md">Using RAS with AI agents</a> ・ <a href="guide/cheatsheet.md">Cheat sheet</a> ・ <a href="guide/spec.md">Language specification</a></p>

</section>

It targets Excel for Windows (Office 2007 and later, 32-bit / 64-bit).
