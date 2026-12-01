---
title: Using with AI agents
description: The procedure for having an AI agent write RAS code (ras book dump → ras check → ras run / ras test → ras book diff) and the reference material.
---

Because RAS lets you go around the "write → run → verify" loop with `ras` alone, even where there is no Excel, it is easy to hand work to an AI agent (such as Claude Code). `ras init` creates `AGENTS.md` in the project, a guide for AI agents (work procedure, writing conventions, what cannot be used).

## Work procedure

1. **Know the workbook:** `ras book dump` (sheets, code names, used ranges, formulas, names, tables), `ras book dump --sheet Sheet1 --range A1:F20` (cell values and formulas). Do not let the agent guess the sheet layout or cell contents.
2. **Write:** `src/*.ras` (user forms go in `forms/`). Check the syntax with `ras cheatsheet`.
3. **Check:** `ras check`. For an error code, `ras explain E0301` shows the explanation and how to fix it. `ras check --fix` fixes mechanically fixable warnings. `--message-format json` gives JSON. Do not guess members of Excel and VBA: look them up with `ras doc Range.find` (`--list Excel.Worksheet` lists the members).
4. **Run:** `ras run Module.func`. It prints the output of `debug.print`, run-time errors (number, description, position in the `.ras`) and the diff of changed cells. Respond to dialogs with `--msgbox vbYes --inputbox "..."`.
5. **Verify:** `ras test` (`test/*.test.ras`). Compare the resulting workbook with `ras book diff original-workbook build/debug/workbooks/workbook-name`. To show it to a person, use `ras run ... --view` / `ras book view` (HTML grid view).

`ras check --target stand-in` tells you whether you are using features the stand-in lacks. To check in the real Excel (Windows only), use `ras excel run Module.func` / `ras excel compile`: they run on a copy of the workbook, read and close the dialogs, and show where the errors are in the `.ras` sources.

## Reference material

| Material | Contents |
|---|---|
| [AGENTS.md](../../../crates/ras/templates/AGENTS.md) | The guide `ras init` puts in the project |
| [Cheat sheet](cheatsheet.md) | Differences from TypeScript, types, syntax, Excel operations, tests, commands (also shown by `ras cheatsheet`; all code examples pass `ras check`) |
| [llms.txt](../../../llms.txt) | List of the sections of the specification (for AI) |
| [Language specification](spec.md) | All the rules |
