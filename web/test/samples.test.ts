// The samples as the page opens them (web/samples/<id>): their workbook (book.json), its buttons and
// controls clicked in the book tab's run mode, their forms and dialogs answered, their tests run.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { test } from "node:test";
import { initSync } from "../pkg/ras_wasm.js";
import { web } from "./sampleHarness";
import * as scenarios from "./sampleScenarios";

initSync({ module: readFileSync(join(web, "pkg", "ras_wasm_bg.wasm")) });

test("each sample compiles, and its buttons run its macros", () => scenarios.compilesWithItsButtons("ja"));
test("Hello: the report's buttons and the tests", () => scenarios.hello("ja"));
test("OrderSheet: ActiveX controls, the sheet's events and a form control's macro", () => scenarios.sheetApp("ja"));
test("Forms: the user form's validation, its value and its cancel", () => scenarios.forms("ja"));
test("Dialogs: msgBox, inputBox, choose, Dialog, Progress and a run-time error", () => scenarios.dialogs("ja"));
test("DataTools: CSV, regular expressions, tables, Map and JSON", () => scenarios.data("ja"));
