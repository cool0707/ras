// The playground's compiler and runs, without a browser: the samples are compiled with the wasm
// module (web/pkg, `npm run wasm`) and run on its stand-in for Excel, as the page does
// (`npm test`, which bundles this file with esbuild and runs it with node --test).
import assert from "node:assert/strict";
import { readFileSync, readdirSync, statSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { Book, compile, diffText, editBook, explain, format, generateTest, initSync, keepParts, recordBook, recordForm } from "../pkg/ras_wasm.js";
import { type FileHost, type RunResult, runJob, ServeSession, type WasmBookClass } from "../src/runtime/run";

const web = join(fileURLToPath(import.meta.url), "..", "..");
initSync({ module: readFileSync(join(web, "pkg", "ras_wasm_bg.wasm")) });

function project(dir: string) {
    const files: { path: string; text: string }[] = [];
    const walk = (d: string, rel: string) => {
        for (const n of readdirSync(d)) {
            const p = join(d, n);
            if (statSync(p).isDirectory()) walk(p, `${rel}${n}/`);
            else if (n.endsWith(".ras")) files.push({ path: `${rel}${n}`, text: readFileSync(p, "utf8") });
        }
    };
    for (const sub of ["src", "types", "objects", "test"]) {
        try {
            walk(join(dir, sub), `${sub}/`);
        } catch {
            // not in this project
        }
    }
    return { files, toml: readFileSync(join(dir, "ras.toml"), "utf8") };
}

function build(dir: string) {
    const p = project(dir);
    const out = JSON.parse(compile(JSON.stringify({ files: p.files, toml: p.toml, sheets: ["Sheet1"], js: true })));
    return { ...p, out };
}

const book = () => Book.create().toBytes();

/** `workbook` of the project's ras.toml (the samples' are named after the project: Hello.xlsx). */
const workbookOf = (toml: string) => /^\s*workbook\s*=\s*"([^"]+)"/m.exec(toml)![1];

function run(dir: string, kind: "run" | "test", target: string, ask?: Parameters<typeof runJob>[3]): { r: RunResult; before: Uint8Array } {
    const { files, toml, out } = build(dir);
    const before = book();
    const r = runJob(Book as unknown as WasmBookClass, { kind, js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: workbookOf(toml), data: before }], target }, undefined, ask);
    return { r, before };
}

const hello = join(web, "samples", "hello");
const dialogs = join(web, "samples", "dialogs");

test("compiles the sample to VBA without the tests", () => {
    const { out } = build(hello);
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const names = out.vba.map((f: { fileName: string }) => f.fileName);
    assert.ok(names.includes("Main.bas"), names.join());
    assert.ok(!names.some((n: string) => n.startsWith("T_")), names.join());
    assert.ok(out.tests);
    assert.deepEqual(out.entries, ["Main.makeReport", "Main.clearReport"]);
});

test("reports errors at their positions, with the explanation of the code", () => {
    const out = JSON.parse(compile(JSON.stringify({ files: [{ path: "src/main.ras", text: 'export function f() {\n    let x: int = "a";\n}\n' }], toml: '[project]\nname = "P"\n' })));
    const e = out.diagnostics.find((d: { severity: string }) => d.severity === "error");
    assert.equal(e.path, "src/main.ras");
    assert.equal(e.line, 1);
    assert.match(explain(e.code) ?? "", new RegExp(e.code));
    assert.deepEqual(out.vba, []);
});

test("formats, and leaves what does not parse", () => {
    assert.equal(format("export function f() {\nreturn;\n}\n"), "export function f() {\n    return;\n}\n");
    assert.equal(format("export function ("), undefined);
});

test("runs a function on the stand-in and reports the cells it changed", () => {
    const { r, before } = run(hello, "run", "Main.makeReport");
    assert.equal(r.exitCode, 0, JSON.stringify(r.output));
    const printed = r.output.map((o) => o.text).join("");
    assert.match(printed, /合計: 2060 円/);
    const saved = r.saved.find((s) => s.path === "build/debug/workbooks/Hello.xlsx");
    assert.ok(saved);
    assert.match(diffText(before, saved.data, 100), /D5\t（空） → =SUM\(D2:D4\)（2060）/);
});

test("runs the tests of a test file", () => {
    const { r } = run(hello, "test", "test/main.test.ras");
    const results = r.events.filter((e) => (e as { type: string }).type === "test") as { status: string; name: string[] }[];
    assert.equal(results.length, 4);
    assert.ok(results.every((t) => t.status === "passed"), JSON.stringify(results));
    assert.equal(r.exitCode, 0);
});

test("puts the run / debug lenses above the entry points", () => {
    const { out } = build(hello);
    const targets = out.runTargets as { path: string; name: string; line: number }[];
    assert.ok(targets.length > 0);
    // The entry points of the run, and nothing of the tests or the bundled library.
    assert.deepEqual([...new Set(targets.map((t) => t.name))].sort(), [...out.entries].sort());
    assert.ok(targets.every((t) => !t.path.startsWith("test/") && !t.path.startsWith("<stdlib>/")));
    // On the line of the declaration.
    const file = (build(hello).files as { path: string; text: string }[]).find((f) => f.path === targets[0].path)!;
    assert.match(file.text.split("\n")[targets[0].line], new RegExp(`function ${targets[0].name.split(".").pop()}\\b|^@`));
});

test("generates the skeleton of a test, which compiles and runs", () => {
    const { files, toml, out } = build(hello);
    assert.deepEqual(
        out.testTargets.map((t: { path: string; name: string; testPath: string }) => [t.path, t.name, t.testPath]),
        [["src/main.ras", "makeReport", "test/main.test.ras"], ["src/main.ras", "clearReport", "test/main.test.ras"], ["src/main.ras", "sumTo", "test/main.test.ras"]],
    );
    const input = (fs: { path: string; text: string }[]) => JSON.stringify({ files: fs, toml, sheets: ["Sheet1"], js: true });
    // Into the test file of the sample: at the end of its describe("sumTo").
    const added = JSON.parse(generateTest(input(files), "src/main.ras", "sumTo"));
    assert.equal(added.path, "test/main.test.ras");
    assert.equal(added.created, false);
    assert.match(added.text.split("\n")[added.line], /^ {4}test\("sumTo の戻り値", \(\) => \{$/);
    // Without the test file: a new one.
    const others = files.filter((f) => f.path !== "test/main.test.ras");
    const created = JSON.parse(generateTest(input(others), "src/main.ras", "makeReport"));
    assert.equal(created.created, true);
    assert.ok(created.text.startsWith('import { makeReport } from "src/main";\n'), created.text);
    const next = [...others, { path: created.path, text: created.text }];
    const compiled = JSON.parse(compile(input(next)));
    assert.deepEqual(compiled.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const r = runJob(Book as unknown as WasmBookClass, { kind: "test", js: compiled.js, files: [...next.map((f) => ({ path: f.path, data: f.text })), { path: workbookOf(toml), data: book() }], target: created.path });
    const results = r.events.filter((e) => (e as { type: string }).type === "test") as { status: string }[];
    assert.deepEqual(results.map((t) => t.status), ["passed"]);
    assert.deepEqual(JSON.parse(generateTest(input(files), "src/main.ras", "nothing")).error !== undefined, true);
});

test("asks the dialogs, and reports a run-time error at its line of RAS", () => {
    const asked: string[] = [];
    const { r } = run(dialogs, "run", "Main.ask", (d) => {
        asked.push(d.kind);
        return d.kind === "inputBox" ? "山田" : 6;
    });
    assert.deepEqual(asked, ["inputBox", "msgBox"]);
    assert.match(r.output.map((o) => o.text).join(""), /書き込みました/);
    const failed = run(dialogs, "run", "Main.oops").r;
    assert.equal(failed.exitCode, 1);
    const error = (failed.report as { error: { code: number; file: string; line: number } }).error;
    assert.equal(error.code, 9);
    assert.equal(error.file, "src/main.ras");
    assert.equal(error.line, 66);
});

test("writes the VBA into a workbook (.xlsx → .xlsm)", async () => {
    const { packBook } = await import("../pkg/ras_wasm.js");
    const p = project(hello);
    const packed = packBook(JSON.stringify({ files: p.files, toml: p.toml }), book(), "Hello.xlsx", false);
    assert.equal(packed.name, "Hello.xlsm");
    const report = JSON.parse(packed.report);
    assert.ok(report.created.includes("Main"), packed.report);
    assert.ok(packed.bytes.length > 1000);
});

test("edits the workbook as the page of the book tab posts (ras book edit)", async () => {
    const { diffText, editBook, viewPage } = await import("../pkg/ras_wasm.js");
    const before = book();
    const page = viewPage(before, "Book.xlsx", undefined, "", true);
    assert.match(page, /"editable":true/);
    assert.match(page, /"host":"parent"/);
    const after = editBook(before, JSON.stringify([{ op: "set", range: "B2", text: "100" }, { op: "format", range: "B2", set: { bold: true } }]));
    assert.match(diffText(before, after, 10), /B2/);
    assert.throws(() => editBook(before, JSON.stringify({ op: "nope", range: "A1" })));
});

/** A project with a form (forms/frmInput.form.json and its code-behind) that a function shows. */
async function formProject() {
    const { newFormSpec } = await import("../pkg/ras_wasm.js");
    const spec = JSON.parse(newFormSpec("frmInput"));
    spec.controls = [
        { id: "c1", name: "txtName", type: "TextBox", left: 12, top: 12, width: 150, height: 18.75 },
        { id: "c2", name: "btnOK", type: "CommandButton", caption: "OK", left: 12, top: 50, width: 72, height: 24 },
    ];
    return {
        toml: '[project]\nname = "P"\nworkbook = "Book.xlsx"\n',
        files: [
            { path: "src/main.ras", text: 'export function go() {\n    frmInput.show();\n    debug.print(Sheet1.range("A1").value);\n}\n' },
            { path: "forms/frmInput.form.json", text: JSON.stringify(spec, null, 2) },
            { path: "forms/frmInput.ras", text: '@on("btnOK.Click")\nfunction ok() {\n    Sheet1.range("A1").value = this.txtName.text;\n    unload(this);\n}\n' },
        ],
    };
}

test("compiles, checks and writes the forms of forms/", async () => {
    const { packBook } = await import("../pkg/ras_wasm.js");
    const p = await formProject();
    const out = JSON.parse(compile(JSON.stringify({ files: p.files, toml: p.toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics, []);
    assert.ok(out.entries.includes("frmInput.show"), out.entries.join(", "));
    assert.ok(out.vba.some((v: { name: string }) => v.name === "frmInput"));
    // A problem of a form's design is reported at its place in the .form.json.
    const broken = p.files.map((f) => (f.path.endsWith(".form.json") ? { ...f, text: f.text.replace('"name": "txtName"', '"name": "btnOK"') } : f));
    const bad = JSON.parse(compile(JSON.stringify({ files: broken, toml: p.toml, sheets: ["Sheet1"], js: true })));
    assert.ok(bad.diagnostics.some((d: { path: string; severity: string }) => d.path === "forms/frmInput.form.json" && d.severity === "error"), JSON.stringify(bad.diagnostics));
    const packed = packBook(JSON.stringify({ files: p.files, toml: p.toml }), book(), "Book.xlsx", false);
    assert.ok(JSON.parse(packed.report).created.includes("frmInput"), packed.report);
});

test("shows a form through the page's host and runs its handlers", async () => {
    const p = await formProject();
    const out = JSON.parse(compile(JSON.stringify({ files: p.files, toml: p.toml, sheets: ["Sheet1"], js: true })));
    const sent: { t: string; name?: string }[] = [];
    const actions = [
        { t: "input", control: "txtName", text: "山田", seq: 1 },
        { t: "click", control: "btnOK" },
    ];
    const forms = {
        send: (m: unknown) => void sent.push(m as { t: string }),
        receive: () => {
            const a = actions.shift();
            return a ? { ...a, id: (sent.find((m) => m.t === "show") as { id?: number } | undefined)?.id } : { t: "disconnected" };
        },
    };
    const r = runJob(Book as unknown as WasmBookClass, { kind: "run", js: out.js, files: [...p.files.map((f) => ({ path: f.path, data: f.text })), { path: "Book.xlsx", data: book() }], target: "Main.go" }, undefined, undefined, forms);
    assert.equal(r.exitCode, 0, JSON.stringify(r.output));
    assert.equal(sent[0].t, "show");
    assert.equal(sent[0].name, "frmInput");
    assert.ok(sent.some((m) => m.t === "unload"));
    assert.match(r.output.map((o) => o.text).join(""), /山田/);
});

test("reads the ActiveX controls of the sheets for @on(\"<control>.<event>\")", async () => {
    const { sheetControls } = await import("../pkg/ras_wasm.js");
    assert.deepEqual(JSON.parse(sheetControls(book())), []);
    assert.equal(sheetControls(new Uint8Array([1, 2, 3])), "null");
    const files = [{ path: "objects/Sheet1.ras", text: '@on("CommandButton1.Click")\nfunction c() {\n}\n' }];
    const toml = '[project]\nname = "P"\n';
    const known = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], sheetControls: [{ name: "Sheet1", controls: [{ name: "CommandButton1", type: "CommandButton" }] }] })));
    assert.deepEqual(known.diagnostics, []);
    // Another name's Click is a shape's or a form control's (its macro); its other events are no control's.
    const shape = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], sheetControls: [] })));
    assert.deepEqual(shape.diagnostics, []);
    const other = [{ path: "objects/Sheet1.ras", text: '@on("CommandButton1.MouseDown")\nfunction c() {\n}\n' }];
    const missing = JSON.parse(compile(JSON.stringify({ files: other, toml, sheets: ["Sheet1"], sheetControls: [] })));
    assert.ok(missing.diagnostics.some((d: { code: string }) => d.code === "E0613"), JSON.stringify(missing.diagnostics));
});

test("the run mode of the book tab: the program serves what is done on the sheet", () => {
    const toml = '[project]\nname = "Serve"\nworkbook = "Serve.xlsx"\n';
    const files = [
        {
            path: "objects/Sheet1.ras",
            text: '@on("Worksheet.Change")\nfunction changed(target: Excel.Range) {\n    Sheet1.range("B1").value = `changed ${target.address}`;\n    console.log("changed");\n}\n@on("Worksheet.SelectionChange")\nfunction selected(target: Excel.Range) {\n    Sheet1.range("C1").value = target.address;\n}\n',
        },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const printed: string[] = [];
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Serve.xlsx", data: book() }], target: "" }, (_s, t) => printed.push(t));
    const start = session.request({ op: "start" });
    assert.equal(start.reply.ok, true, JSON.stringify(start.reply));
    assert.equal(start.reply.where?.sheet, "Sheet1");
    assert.ok(start.snapshot, "the first answer has the workbook");
    const entered = session.request({ op: "enter", sheet: "Sheet1", ranges: ["A1"], text: "1" });
    assert.equal(entered.reply.ok, true, JSON.stringify(entered.reply));
    assert.deepEqual(entered.reply.errors, []);
    assert.ok(entered.snapshot, "the workbook changed");
    assert.match(diffText(start.snapshot!.bytes, entered.snapshot!.bytes, 20), /changed \$A\$1/);
    assert.ok(printed.join("").includes("changed"), printed.join(""));
    // (The answers are not printed.)
    assert.ok(!printed.join("").includes("\u001eRAS"), printed.join(""));
    const selected = session.request({ op: "select", sheet: "Sheet1", range: "D4", active: "D4" });
    assert.equal(selected.reply.ok, true, JSON.stringify(selected.reply));
    assert.match(diffText(entered.snapshot!.bytes, selected.snapshot!.bytes, 20), /\$D\$4/);
    // Nothing changed: no workbook.
    const again = session.request({ op: "activate", sheet: "Sheet1" });
    assert.equal(again.snapshot, null);
    assert.equal(session.exited, null);
});

test("RAS on web: the workbook edited on the page is read again, its objects kept", () => {
    const toml = '[project]\nname = "Reload"\nworkbook = "Reload.xlsx"\n';
    const files = [
        {
            path: "objects/Sheet1.ras",
            text: '@on("Worksheet.Change")\nfunction changed(target: Excel.Range) {\n    if (target.column == 8) return;\n    this.range("H1").value = `changed ${target.address}`;\n}\n',
        },
        {
            path: "src/main.ras",
            text: 'let held: Excel.Worksheet;\nexport function hold() {\n    held = Sheet1;\n}\nexport function tell() {\n    held.range("H2").value = held.name;\n}\n',
        },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Reload.xlsx", data: book() }], target: "" }, () => {});
    const start = session.request({ op: "start" });
    assert.equal(start.reply.ok, true, JSON.stringify(start.reply));
    assert.equal(session.request({ op: "run", entry: "Main.hold" }).reply.ok, true);
    // The page's edit: the sheet renamed, A1:A2 filled in, a bold format (made on the file).
    const edited = editBook(start.snapshot!.bytes, JSON.stringify([
        { op: "set", sheet: "Sheet1", range: "A1", text: "1" },
        { op: "fill", sheet: "Sheet1", range: "A1:A2", dir: "down" },
        { op: "format", sheet: "Sheet1", range: "A1", set: { bold: true } },
        { op: "sheet", action: "rename", sheet: "Sheet1", name: "売上" },
    ]));
    const file = session.put("edit-1.xlsx", edited);
    const reloaded = session.request({ op: "reload", file, changes: [{ sheet: "売上", ranges: ["A1:A2"] }] });
    assert.equal(reloaded.reply.ok, true, JSON.stringify(reloaded.reply));
    assert.equal(typeof (reloaded.reply as { reloaded?: unknown }).reloaded, "number");
    assert.ok(reloaded.snapshot, "the workbook changed");
    const diff = diffText(start.snapshot!.bytes, reloaded.snapshot!.bytes, 20);
    // The edit is in the program's workbook, and `Change` was raised for the cells it filled.
    assert.match(diff, /A2\t.*1/);
    assert.match(diff, /H1\t.*changed \$A\$1:\$A\$2/);
    // The sheet the program held is the same object, renamed.
    const told = session.request({ op: "run", entry: "Main.tell" });
    assert.equal(told.reply.ok, true, JSON.stringify(told.reply));
    assert.match(diffText(reloaded.snapshot!.bytes, told.snapshot!.bytes, 20), /H2\t.*売上/);
    // Typing into it still raises its `Change`.
    const typed = session.request({ op: "enter", sheet: "売上", ranges: ["C3"], text: "x" });
    assert.match(diffText(told.snapshot!.bytes, typed.snapshot!.bytes, 20), /changed \$C\$3/);
    assert.equal(session.request({ op: "reload", file: "/tmp/nowhere.xlsx", changes: [] }).reply.ok, false);
});

test("RAS on web: the program's workbook is drawn by the worker, its cells typed into and formatted in place", () => {
    const toml = '[project]\nname = "Shown"\nworkbook = "Shown.xlsx"\n';
    const files = [
        {
            path: "objects/Sheet1.ras",
            text: '@on("Worksheet.Change")\nfunction changed(target: Excel.Range) {\n    if (target.address == "$B$2") this.range("H1").value = "elsewhere";\n}\n',
        },
        {
            path: "src/main.ras",
            text: 'export function fill() {\n    Sheet1.range("A3").value = "filled";\n}\n\nexport function tell() {\n    Sheet1.range("H3").value = Sheet1.name + " " + cStr(thisWorkbook.worksheets.count);\n}\n',
        },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const file = book();
    const view = { name: "Shown.xlsx", excel: true, run: true, drawings: file };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Shown.xlsx", data: file }], target: "" }, () => {}, undefined, undefined, undefined, view);
    type Sheet = { name: string; cells: { r: number; c: number; t: string; s?: number }[]; restyled?: number[]; styles?: string[]; stylesFrom?: number };
    const sheets = (json: string) => (JSON.parse(json) as { sheets: Sheet[] }).sheets;
    const shown = (sheet: Sheet, r: number, c: number) => sheet.cells.find((x) => x.r === r && x.c === c);
    // (Of cells that only look otherwise, told as four numbers each: the number of the style.)
    const styleOf = (sheet: Sheet, r: number, c: number) => {
        const re = sheet.restyled ?? [];
        for (let i = 0; i < re.length; i += 4) if (re[i] === r && re[i + 1] === c) return re[i + 2];
        return undefined;
    };
    // The workbook as the page draws it, not its file.
    const start = session.request({ op: "start" });
    assert.equal(start.reply.ok, true, JSON.stringify(start.reply));
    assert.equal(start.snapshot!.view!.full, true);
    assert.equal(start.snapshot!.bytes.length, 0);
    assert.equal(sheets(start.snapshot!.view!.json)[0].name, "Sheet1");
    // Typed: only the cell, and the number to take it back with.
    const typed = session.request({ op: "edit", edits: JSON.stringify([{ op: "set", sheet: "Sheet1", range: "A1", text: "typed" }]), changes: [{ sheet: "Sheet1", ranges: ["A1"] }] });
    assert.equal(typed.snapshot!.view!.full, false);
    assert.deepEqual(sheets(typed.snapshot!.view!.json)[0].cells.map((x) => [x.r, x.c, x.t]), [[0, 0, "typed"]]);
    assert.equal(typeof typed.undo, "number");
    const back = session.request({ op: "restore", undo: typed.undo });
    assert.equal(back.reply.ok, true, JSON.stringify(back.reply));
    assert.equal(shown(sheets(back.snapshot!.view!.json)[0], 0, 0), undefined);
    assert.equal(session.request({ op: "restore", undo: back.undo }).reply.ok, true);
    // A handler that writes elsewhere: no step takes the typing back.
    const handled = session.request({ op: "edit", edits: JSON.stringify([{ op: "set", sheet: "Sheet1", range: "B2", text: "x" }]), changes: [{ sheet: "Sheet1", ranges: ["B2"] }] });
    assert.equal(shown(sheets(handled.snapshot!.view!.json)[0], 0, 7)?.t, "elsewhere");
    assert.equal(handled.undo, null);
    // A format given to cells: on the workbook itself, and taken back.
    const bold = session.request({ op: "edit", edits: JSON.stringify([{ op: "format", sheet: "Sheet1", range: "A1:B1", set: { bold: true } }]) });
    assert.equal(bold.reply.ok, true, JSON.stringify(bold.reply));
    assert.equal(bold.snapshot!.view!.full, false);
    // (Only how the cells look: not the cells, the numbers of their styles.)
    const patch = sheets(bold.snapshot!.view!.json)[0];
    assert.equal(patch.cells, undefined);
    assert.match(patch.styles![styleOf(patch, 0, 0)! - (patch.stylesFrom ?? 0)], /font-weight:bold/);
    assert.equal(typeof bold.undo, "number");
    const plain = session.request({ op: "restore", undo: bold.undo });
    const undone = sheets(plain.snapshot!.view!.json)[0];
    assert.notEqual(styleOf(undone, 0, 0), undefined);
    assert.notEqual(styleOf(undone, 0, 0), styleOf(patch, 0, 0));
    assert.equal(session.request({ op: "restore", undo: plain.undo }).reply.ok, true);
    // The format of a whole column too (the column's own), and taken back.
    const column = session.request({ op: "edit", edits: JSON.stringify([{ op: "format", sheet: "Sheet1", range: "A:A", set: { italic: true } }]) });
    assert.equal(column.reply.ok, true, JSON.stringify(column.reply));
    assert.equal(column.snapshot!.view!.full, false);
    const slanted = sheets(column.snapshot!.view!.json)[0];
    assert.match(slanted.styles![styleOf(slanted, 0, 0)! - (slanted.stylesFrom ?? 0)], /font-style:italic/);
    assert.equal(session.request({ op: "restore", undo: column.undo }).reply.ok, true);
    // The other edits too (RAS ROADMAP #77): a row inserted on the workbook itself, and taken back.
    const inserted = session.request({ op: "edit", edits: JSON.stringify([{ op: "set", sheet: "Sheet1", range: "A6", text: "below" }, { op: "insert", sheet: "Sheet1", range: "5:5" }]) });
    assert.equal(inserted.reply.ok, true, JSON.stringify(inserted.reply));
    assert.equal(typeof inserted.undo, "number");
    assert.match(diffText(file, session.bytes()!, 20), /A7\t.*below/);
    const uninserted = session.request({ op: "restore", undo: inserted.undo });
    assert.equal(uninserted.reply.ok, true, JSON.stringify(uninserted.reply));
    assert.doesNotMatch(diffText(file, session.bytes()!, 20), /below/);
    // A sheet renamed and one added: the program finds its sheets again (the one it held, renamed).
    const renamed = session.request({
        op: "edit",
        edits: JSON.stringify([
            { op: "sheet", action: "rename", sheet: "Sheet1", name: "売上" },
            { op: "sheet", action: "add", sheet: "売上", name: "New" },
        ]),
    });
    assert.equal(renamed.reply.ok, true, JSON.stringify(renamed.reply));
    assert.deepEqual(sheets(renamed.snapshot!.view!.json).map((x) => x.name), ["売上", "New"]);
    const told = session.request({ op: "run", entry: "Main.tell" });
    assert.equal(told.reply.ok, true, JSON.stringify(told.reply));
    assert.match(diffText(file, session.bytes()!, 20), /H3\t.*売上 2/);
    // Taken back: one sheet, its name again, what the macro wrote kept.
    const unrenamed = session.request({ op: "restore", undo: renamed.undo });
    assert.equal(unrenamed.reply.ok, true, JSON.stringify(unrenamed.reply));
    assert.deepEqual(sheets(session.redraw(true)!.view!.json).map((x) => x.name), ["Sheet1"]);
    const again = session.request({ op: "run", entry: "Main.tell" });
    assert.equal(again.reply.ok, true, JSON.stringify(again.reply));
    assert.match(diffText(file, session.bytes()!, 20), /H3\t.*Sheet1 1/);
    // A macro: the cells it wrote to.
    const ran = session.request({ op: "run", entry: "Main.fill" });
    assert.equal(shown(sheets(ran.snapshot!.view!.json)[0], 2, 0)?.t, "filled");
    // The file, when it is asked for, has it all; and the workbook drawn whole again.
    const bytes = session.bytes()!;
    const text = diffText(file, bytes, 20);
    assert.match(text, /A1\t.*typed/);
    assert.match(text, /A3\t.*filled/);
    assert.match(text, /H1\t.*elsewhere/);
    const whole = session.redraw(true)!;
    assert.equal(whole.view!.full, true);
    const sheet = sheets(whole.view!.json)[0];
    assert.match(sheet.styles![shown(sheet, 0, 0)!.s!], /font-weight:bold/);
    assert.equal(session.exited, null);
});

test("RAS on web: cells pasted, moved and rows hidden on the program's workbook, its Change raised", () => {
    const toml = '[project]\nname = "Pasted"\nworkbook = "Pasted.xlsx"\n';
    const files = [
        {
            path: "objects/Sheet1.ras",
            text: '@on("Worksheet.Change")\nfunction changed(target: Excel.Range) {\n    this.range("H2").value = "changed " + target.address;\n    if (target.address == "$B$2") this.range("H1").value = "elsewhere";\n}\n',
        },
        { path: "src/main.ras", text: "export function nothing() {}\n" },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const file = editBook(book(), JSON.stringify([{ op: "values", sheet: "Sheet1", at: "A1", rows: [["1"], ["2"], ["3"], ["4"]] }, { op: "set", sheet: "Sheet1", range: "C1", text: "=SUBTOTAL(109,A1:A4)" }]));
    const view = { name: "Pasted.xlsx", excel: true, run: true, drawings: file };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Pasted.xlsx", data: file }], target: "" }, () => {}, undefined, undefined, undefined, view);
    type Sheet = { name: string; cells?: { r: number; c: number; t: string; f?: string }[]; head?: Record<string, unknown> };
    const sheets = (json: string) => (JSON.parse(json) as { sheets: Sheet[] }).sheets;
    const shown = (sheet: Sheet, r: number, c: number) => (sheet.cells ?? []).find((x) => x.r === r && x.c === c);
    const edit = (ops: unknown[], changes: unknown[] = []) => session.request({ op: "edit", edits: JSON.stringify(ops), changes });
    const start = session.request({ op: "start" });
    assert.equal(start.reply.ok, true, JSON.stringify(start.reply));
    // Pasted: in part, the cells pasted and the `Change` its handler wrote; taken back.
    const pasted = edit([{ op: "copy", sheet: "Sheet1", from: "A1:A2", to: "E1" }], [{ sheet: "Sheet1", ranges: ["E1:E2"] }]);
    assert.equal(pasted.reply.ok, true, JSON.stringify(pasted.reply));
    assert.equal(pasted.snapshot!.view!.full, false);
    const p = sheets(pasted.snapshot!.view!.json)[0];
    assert.equal(shown(p, 1, 4)?.t, "2");
    assert.equal(shown(p, 1, 7)?.t, "changed $E$1:$E$2");
    // (Its handler wrote to the workbook: no step takes the paste back.)
    assert.equal(pasted.undo, null);
    // Moved: the formula that reads them follows; the cells it leaves are emptied.
    const moved = edit([{ op: "move", sheet: "Sheet1", fromSheet: "Sheet1", from: "A3:A4", to: "B3" }]);
    assert.equal(moved.reply.ok, true, JSON.stringify(moved.reply));
    assert.equal(moved.snapshot!.view!.full, false);
    const m = sheets(moved.snapshot!.view!.json)[0];
    assert.equal(shown(m, 2, 1)?.t, "3");
    assert.equal(shown(m, 0, 2)?.f, "=SUBTOTAL(109,A1:A4)");
    assert.equal(typeof moved.undo, "number");
    const back = session.request({ op: "restore", undo: moved.undo });
    assert.equal(back.reply.ok, true, JSON.stringify(back.reply));
    assert.equal(shown(sheets(back.snapshot!.view!.json)[0], 2, 0)?.t, "3");
    // Rows hidden: what SUBTOTAL leaves out, and the heights of the rows.
    const hidden = edit([{ op: "hide", sheet: "Sheet1", range: "1:2", hidden: true }]);
    assert.equal(hidden.reply.ok, true, JSON.stringify(hidden.reply));
    assert.equal(hidden.snapshot!.view!.full, false);
    const h = sheets(hidden.snapshot!.view!.json)[0];
    assert.equal(shown(h, 0, 2)?.t, "7");
    assert.ok(h.head && "rowHeights" in h.head, JSON.stringify(h.head));
    const shownAgain = session.request({ op: "restore", undo: hidden.undo });
    assert.equal(shown(sheets(shownAgain.snapshot!.view!.json)[0], 0, 2)?.t, "10");
    // Other edits too (a row inserted, taken back); an edit refused changes nothing.
    const other = edit([{ op: "insert", sheet: "Sheet1", range: "2:2" }]);
    assert.equal(other.reply.ok, true, JSON.stringify(other.reply));
    assert.equal(typeof other.undo, "number");
    assert.equal(session.request({ op: "restore", undo: other.undo }).reply.ok, true);
    const refused = edit([{ op: "values", sheet: "Sheet1", at: "J1", rows: [["=SUM("]] }]);
    assert.equal(typeof refused.reply.refused, "string");
    assert.equal(refused.snapshot, null);
    // The file, when it is asked for, has it all.
    const text = diffText(file, session.bytes()!, 20);
    assert.match(text, /E2\t.*2/);
    assert.equal(session.exited, null);
});

test("RAS on web: the cell a check box is linked to, written by the program, draws its sheet's objects again, not the workbook", () => {
    const toml = '[project]\nname = "Checked"\nworkbook = "Checked.xlsx"\n';
    const files = [{ path: "src/main.ras", text: 'export function check() {\n    Sheet1.range("A1").value = true;\n}\nexport function other() {\n    Sheet1.range("D9").value = 4;\n}\n' }];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1", "Sheet2"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const file = editBook(
        book(),
        JSON.stringify([
            { op: "set", sheet: "Sheet1", range: "A1", text: "FALSE" },
            { op: "control", sheet: "Sheet1", control: "checkBox", at: "C3", width: 100, height: 22, link: "$A$1", text: "済み" },
            { op: "sheet", action: "add", name: "Sheet2" },
            { op: "set", sheet: "Sheet2", range: "A1", text: "other" },
        ]),
    );
    const view = { name: "Checked.xlsx", excel: true, run: true, drawings: file };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Checked.xlsx", data: file }], target: "" }, () => {}, undefined, undefined, undefined, view);
    type Sheet = { name: string; objects?: { html: string }[]; cells?: { r: number; c: number; t: string }[]; head?: { objects?: { html: string }[] } };
    const sheets = (json: string) => (JSON.parse(json) as { sheets: Sheet[] }).sheets;
    const start = session.request({ op: "start" });
    assert.equal(start.reply.ok, true, JSON.stringify(start.reply));
    const box = sheets(start.snapshot!.view!.json)[0].objects![0];
    assert.ok(box);
    // Checked: the cell and the check box, of its sheet only.
    const checked = session.request({ op: "run", entry: "Main.check" });
    assert.equal(checked.reply.ok, true, JSON.stringify(checked.reply));
    assert.equal(checked.snapshot!.view!.full, false);
    const patch = sheets(checked.snapshot!.view!.json);
    assert.deepEqual(
        patch.map((s) => s.name),
        ["Sheet1"],
    );
    assert.equal(patch[0].cells!.find((c) => c.r === 0 && c.c === 0)?.t, "TRUE");
    assert.ok(patch[0].head!.objects, JSON.stringify(patch[0].head));
    assert.notEqual(patch[0].head!.objects![0].html, box.html);
    // A cell no control reads: the cell alone.
    const other = session.request({ op: "run", entry: "Main.other" });
    assert.equal(other.snapshot!.view!.full, false);
    assert.equal(sheets(other.snapshot!.view!.json)[0].head?.objects, undefined);
    assert.equal(session.exited, null);
});

test("RAS on web: a check box put on a sheet is named, checked by the program, and its sheet's objects drawn again", () => {
    const toml = '[project]\nname = "Boxed"\nworkbook = "Boxed.xlsx"\n';
    const files = [{ path: "src/main.ras", text: 'export function check() {\n    Sheet1.shapes(1).controlFormat.value = xlOn;\n}\n' }];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1", "Sheet2"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const file = editBook(
        book(),
        JSON.stringify([
            { op: "control", sheet: "Sheet1", control: "checkBox", at: "C3", width: 100, height: 22, text: "済み" },
            { op: "sheet", action: "add", name: "Sheet2" },
            { op: "set", sheet: "Sheet2", range: "A1", text: "other" },
        ]),
    );
    // (Named, as Excel 2010 and later save it.)
    const controls = JSON.parse(Book.controls(file, JSON.stringify(["Sheet1"]))) as Record<string, { name: string }[]>;
    assert.deepEqual(
        controls.Sheet1.map((c) => c.name),
        ["チェック 1"],
    );
    const view = { name: "Boxed.xlsx", excel: true, run: true, drawings: file };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Boxed.xlsx", data: file }], target: "" }, () => {}, undefined, undefined, undefined, view);
    type Sheet = { name: string; objects?: { name?: string; html: string }[]; head?: { objects?: { name?: string; html: string }[] } };
    const sheets = (json: string) => (JSON.parse(json) as { sheets: Sheet[] }).sheets;
    const start = session.request({ op: "start" });
    assert.equal(start.reply.ok, true, JSON.stringify(start.reply));
    const box = sheets(start.snapshot!.view!.json)[0].objects![0];
    const checked = session.request({ op: "run", entry: "Main.check" });
    assert.equal(checked.reply.ok, true, JSON.stringify(checked.reply));
    assert.equal(checked.snapshot!.view!.full, false);
    const patch = sheets(checked.snapshot!.view!.json);
    assert.deepEqual(
        patch.map((s) => s.name),
        ["Sheet1"],
    );
    assert.ok(patch[0].head!.objects, JSON.stringify(patch[0].head));
    assert.notEqual(patch[0].head!.objects![0].html, box.html);
});

test("RAS on web: the controls the program adds and moves are drawn while it runs", () => {
    const toml = '[project]\nname = "Added"\nworkbook = "Added.xlsx"\n';
    const files = [
        {
            path: "src/main.ras",
            text: [
                "export function add() {",
                "    const c = Sheet1.shapes.addFormControl(xlCheckBox, 100, 30, 80, 18);",
                '    c.controlFormat.linkedCell = "A1";',
                '    Sheet1.oleObjects.add("Forms.CommandButton.1", undefined, undefined, undefined, undefined, undefined, undefined, 100, 80, 90, 24);',
                "}",
                "export function move() {",
                "    Sheet1.shapes(1).left = 200;",
                "}",
                "",
            ].join("\n"),
        },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const file = book();
    const view = { name: "Added.xlsx", excel: true, run: true, drawings: file };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Added.xlsx", data: file }], target: "" }, () => {}, undefined, undefined, undefined, view);
    type Obj = { name?: string; left?: number; html: string };
    type Sheet = { name: string; objects?: Obj[]; head?: { objects?: Obj[] } };
    const objects = (r: ReturnType<typeof session.request>) => {
        const s = (JSON.parse(r.snapshot!.view!.json) as { sheets: Sheet[] }).sheets.find((x) => x.name === "Sheet1")!;
        return (s.head?.objects ?? s.objects)!;
    };
    assert.equal(session.request({ op: "start" }).reply.ok, true);
    const added = session.request({ op: "run", entry: "Main.add" });
    assert.equal(added.reply.ok, true, JSON.stringify(added.reply));
    const drawn = objects(added);
    assert.deepEqual(
        drawn.map((o) => o.name),
        ["Check Box 1", "CommandButton1"],
        JSON.stringify(drawn).slice(0, 2000),
    );
    // Clicked on the page: the program's control.
    const clicked = session.request({ op: "macro", sheet: "Sheet1", object: "Check Box 1", macro: "", action: null });
    assert.equal(clicked.reply.ok, true, JSON.stringify(clicked.reply));
    const moved = session.request({ op: "run", entry: "Main.move" });
    assert.equal(moved.reply.ok, true, JSON.stringify(moved.reply));
    assert.equal(moved.snapshot!.view!.full, false);
    const now = objects(moved);
    assert.notDeepEqual(now[0], drawn[0]);
    assert.equal(session.exited, null);
});

test("RAS on web: the shapes the program turns, hides and deletes are drawn while it runs", () => {
    const toml = '[project]\nname = "Shaped"\nworkbook = "Shaped.xlsx"\n';
    const files = [
        {
            path: "src/main.ras",
            text: [
                "export function turn() {",
                "    Sheet1.shapes(1).rotation = 30;",
                "}",
                "export function hide() {",
                "    Sheet1.shapes(2).visible = msoFalse;",
                "}",
                "export function remove() {",
                "    Sheet1.shapes(1).delete();",
                "}",
                "",
            ].join("\n"),
        },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const file = editBook(
        book(),
        JSON.stringify([
            { op: "shape", sheet: "Sheet1", shape: "rect", at: "E2", text: "前" },
            { op: "shape", sheet: "Sheet1", shape: "ellipse", at: "E8" },
        ]),
    );
    const view = { name: "Shaped.xlsx", excel: true, run: true, drawings: file };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Shaped.xlsx", data: file }], target: "" }, () => {}, undefined, undefined, undefined, view);
    type Obj = { name?: string; rot?: number; hidden?: boolean; html: string };
    type Sheet = { name: string; objects?: Obj[]; head?: { objects?: Obj[] } };
    const objects = (r: ReturnType<typeof session.request>) => {
        const s = (JSON.parse(r.snapshot!.view!.json) as { sheets: Sheet[] }).sheets.find((x) => x.name === "Sheet1")!;
        return (s.head?.objects ?? s.objects ?? []).map((o) => `${o.name} ${o.rot ?? 0}${o.hidden ? " hidden" : ""}`);
    };
    assert.equal(session.request({ op: "start" }).reply.ok, true);
    const turned = session.request({ op: "run", entry: "Main.turn" });
    assert.equal(turned.reply.ok, true, JSON.stringify(turned.reply));
    // (Only the objects of its sheet drawn again.)
    assert.equal(turned.snapshot!.view!.full, false);
    assert.deepEqual(objects(turned), ["正方形/長方形 1 30", "楕円 2 0"]);
    const hidden = session.request({ op: "run", entry: "Main.hide" });
    assert.equal(hidden.reply.ok, true, JSON.stringify(hidden.reply));
    // (A hidden one stays listed for the Selection Pane, not drawn.)
    assert.deepEqual(objects(hidden), ["正方形/長方形 1 30", "楕円 2 0 hidden"]);
    const removed = session.request({ op: "run", entry: "Main.remove" });
    assert.equal(removed.reply.ok, true, JSON.stringify(removed.reply));
    assert.deepEqual(objects(removed), ["楕円 2 0 hidden"]);
    assert.equal(session.exited, null);
});

test("RAS on web: cells typed into the program's workbook are made in place as without it: its input rules, Calculate then Change", () => {
    const toml = '[project]\nname = "Typed"\nworkbook = "Typed.xlsx"\n';
    const files = [
        {
            path: "objects/Sheet1.ras",
            text: '@on("Worksheet.Calculate")\nfunction calculated() {\n    console.log("calculate");\n}\n@on("Worksheet.Change")\nfunction changed(target: Excel.Range) {\n    console.log(`change ${target.address}`);\n}\n',
        },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const file = editBook(
        book(),
        JSON.stringify([
            { op: "set", sheet: "Sheet1", range: "C1", text: "=A1*2" },
            { op: "validation", sheet: "Sheet1", range: "A5", type: "whole", operator: "between", formula1: "1", formula2: "100" },
        ]),
    );
    const printed: string[] = [];
    const view = { name: "Typed.xlsx", excel: true, run: true, drawings: file };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Typed.xlsx", data: file }], target: "" }, (_s, t) => printed.push(t), undefined, undefined, undefined, view);
    assert.equal(session.request({ op: "start" }).reply.ok, true);
    printed.length = 0;
    const typed = session.request({ op: "edit", edits: JSON.stringify([{ op: "set", sheet: "Sheet1", range: "A1", text: "3" }]), changes: [{ sheet: "Sheet1", ranges: ["A1"] }] });
    assert.equal(typed.reply.ok, true, JSON.stringify(typed.reply));
    assert.deepEqual(printed.join("").trim().split("\n"), ["calculate", "change $A$1"]);
    const cells = (JSON.parse(typed.snapshot!.view!.json) as { sheets: { cells: { r: number; c: number; t: string }[] }[] }).sheets[0].cells;
    assert.equal(cells.find((x) => x.r === 0 && x.c === 2)?.t, "6");
    assert.equal(typeof typed.undo, "number");
    // What its input rule does not take: refused, nothing changed, no event.
    printed.length = 0;
    const refused = session.request({ op: "edit", edits: JSON.stringify([{ op: "set", sheet: "Sheet1", range: "A5", text: "abc" }, { op: "validate", sheet: "Sheet1", range: "A5" }]), changes: [{ sheet: "Sheet1", ranges: ["A5"] }] });
    assert.equal(refused.reply.taken, false);
    assert.ok(refused.reply.refused, JSON.stringify(refused.reply));
    assert.equal(printed.join(""), "");
    assert.equal(session.exited, null);
});

test("RAS on web: file dialogs, OnKey, the ribbon and the files the macros write", () => {
    const toml = '[project]\nname = "Entry"\nworkbook = "Entry.xlsx"\n';
    const files = [
        {
            path: "src/main.ras",
            text: [
                "let detail = false;",
                "export function setup() {",
                '    application.onKey("^m", "Main.marked");',
                '    application.onKey("+{F2}", "");',
                "}",
                "export function marked() {",
                '    Sheet1.range("A1").value = "key";',
                "}",
                "export function pick() {",
                '    const f = application.getOpenFilename("Excel (*.xlsx),*.xlsx");',
                '    if (typeof f == "Boolean") return;',
                "    const wb = workbooks.open(f);",
                '    Sheet1.range("B1").value = wb.worksheets(1).range("A2").value;',
                "    wb.close(false);",
                "}",
                "export function saveCopy() {",
                '    const name = application.getSaveAsFilename("out.xlsx");',
                '    if (typeof name == "Boolean") return;',
                "    thisWorkbook.saveCopyAs(name);",
                "}",
                "export function saveIt() {",
                "    thisWorkbook.save();",
                "}",
                "@ribbon",
                "function onLoad(ribbon: Office.IRibbonUI) {",
                '    Sheet1.range("C1").value = "loaded";',
                "}",
                "@ribbon",
                "function run(control: Office.IRibbonControl) {",
                '    Sheet1.range("C2").value = `${control.id}:${control.tag}`;',
                "}",
                "@ribbon",
                "function toggle(control: Office.IRibbonControl, pressed: boolean) {",
                "    detail = pressed;",
                "    const r = ribbonUI();",
                '    if (r !== null) { r.invalidateControl("detail"); }',
                "}",
                "@ribbon",
                "function label(control: Office.IRibbonControl): string {",
                '    return detail ? "on" : "off";',
                "}",
                "@ribbon",
                "function count(control: Office.IRibbonControl): int {",
                "    return 2;",
                "}",
                "@ribbon",
                "function itemLabel(control: Office.IRibbonControl, index: int): string {",
                "    return `item ${index}`;",
                "}",
            ].join("\n"),
        },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const data = editBook(book(), JSON.stringify([{ op: "set", sheet: "Sheet1", range: "A2", text: "42" }]));
    const asked: string[] = [];
    const printed: string[] = [];
    // The page's answers: a workbook chosen (read 1000 bytes at a time), "copy.xlsx" to save as.
    const host: FileHost = {
        open: (d) => {
            asked.push(`open ${d.filter}`);
            return [{ name: "data.xlsx", size: data.length, id: 7 }];
        },
        read: (id, offset) => (id === 7 ? data.subarray(offset, offset + 1000) : new Uint8Array()),
        saveAs: (d) => {
            asked.push(`saveAs ${d.initial}`);
            return "copy.xlsx";
        },
    };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Entry.xlsx", data: book() }], target: "" }, (_s, text) => printed.push(text), undefined, undefined, host);
    const start = session.request({ op: "start" });
    assert.equal(start.reply.ok, true, `${JSON.stringify(start.reply)}\n${printed.join("")}`);
    assert.deepEqual(start.reply.keys, []);
    assert.equal(start.reply.ribbonRev, 0);
    // OnKey: the keys told, a key pressed runs its macro; "" takes the key and does nothing.
    const setup = session.request({ op: "run", entry: "Main.setup" });
    assert.deepEqual(setup.reply.keys, ["ctrl+M", "shift+F2"]);
    const key = session.request({ op: "key", key: "ctrl+M" });
    assert.equal((key.reply as { handled?: boolean }).handled, true);
    assert.match(diffText(start.snapshot!.bytes, key.snapshot!.bytes, 20), /A1\t.*key/);
    assert.equal((session.request({ op: "key", key: "shift+F2" }).reply as { handled?: boolean }).handled, true);
    assert.equal((session.request({ op: "key", key: "ctrl+Q" }).reply as { handled?: boolean }).handled, false);
    // The file chosen to open is read into the program's world.
    const picked = session.request({ op: "run", entry: "Main.pick" });
    assert.equal(picked.reply.ok, true, JSON.stringify(picked.reply));
    assert.match(diffText(key.snapshot!.bytes, picked.snapshot!.bytes, 20), /B1\t.*42/);
    assert.equal(picked.reply.files, undefined, "a file read in is not one the program wrote");
    // Saved under the name chosen: told, to be downloaded.
    const copied = session.request({ op: "run", entry: "Main.saveCopy" });
    assert.equal(copied.reply.ok, true, JSON.stringify(copied.reply));
    assert.deepEqual(asked, ["open Excel (*.xlsx),*.xlsx", "saveAs out.xlsx"]);
    assert.deepEqual(copied.reply.files?.map((f) => [f.path, f.chosen]), [["/files/copy.xlsx", true]]);
    Book.fromBytes(copied.reply.files![0].bytes).free();
    // `ThisWorkbook.Save`: the page saves the workbook (not a file of the list).
    const saved = session.request({ op: "run", entry: "Main.saveIt" });
    assert.equal(saved.reply.saved, true);
    assert.equal(saved.reply.files, undefined);
    // The ribbon: `onLoad` once, the values of the callbacks, a list's items; a click.
    const calls = [
        { key: "0:getLabel", callback: "label", id: "detail", tag: "" },
        { key: "1:items", id: "list", tag: "", items: { count: "count", label: "itemLabel", itemId: null } },
    ];
    const loaded = session.request({ op: "ribbon", onLoad: "onLoad", calls });
    assert.equal(loaded.reply.ok, true, JSON.stringify(loaded.reply));
    assert.deepEqual(loaded.reply.values, { "0:getLabel": "off", "1:items": { count: 2, labels: ["item 0", "item 1"], ids: null } });
    assert.match(diffText(saved.snapshot?.bytes ?? picked.snapshot!.bytes, loaded.snapshot!.bytes, 20), /C1\t.*loaded/);
    const clicked = session.request({ op: "ribbon", action: { callback: "run", id: "go", tag: "t1", args: [] } });
    assert.match(diffText(loaded.snapshot!.bytes, clicked.snapshot!.bytes, 20), /C2\t.*go:t1/);
    // A toggle's callback asks for the callbacks again (`InvalidateControl`), which now give another label.
    const toggled = session.request({ op: "ribbon", action: { callback: "toggle", id: "detail", tag: "", args: [true] } });
    assert.equal(toggled.reply.ok, true, JSON.stringify(toggled.reply));
    assert.equal(toggled.reply.ribbonRev, 1);
    assert.deepEqual(session.request({ op: "ribbon", calls: calls.slice(0, 1) }).reply.values, { "0:getLabel": "on" });
    assert.equal(session.request({ op: "ribbon", action: { callback: "nope", id: "x", tag: "", args: [] } }).reply.ok, false);
});

test("RAS on web: the sheets printed, and the workbook's data drawn as far as it reaches", async () => {
    const { viewPageData, viewPageOf, viewRunData } = await import("../pkg/ras_wasm.js");
    const toml = '[project]\nname = "Prints"\nworkbook = "Prints.xlsx"\n';
    const files = [
        {
            path: "src/main.ras",
            text: ["export function printIt() {", "    Sheet1.printOut(2, 3);", "}", "export function preview() {", "    Sheet1.printPreview();", "}"].join("\n"),
        },
    ];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    // A sheet of 2000 rows: more than `ras book view` draws, all of it on RAS on web's page.
    const rows = Array.from({ length: 2000 }, (_, i) => [i + 1, `row ${i + 1}`]);
    const bytes = editBook(book(), JSON.stringify([{ op: "values", sheet: "Sheet1", at: "A1", rows }]));
    const host: FileHost = { open: () => false, read: () => new Uint8Array(), saveAs: () => false };
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Prints.xlsx", data: bytes }], target: "" }, () => {}, undefined, undefined, host);
    assert.equal(session.request({ op: "start" }).reply.ok, true);
    // Printed: told to the page, which prints (or previews) the sheet.
    const printed = session.request({ op: "run", entry: "Main.printIt" });
    assert.equal(printed.reply.ok, true, JSON.stringify(printed.reply));
    assert.deepEqual(printed.reply.prints, [{ sheet: "Sheet1", how: "print", pages: { from: 2, to: 3 } }]);
    assert.deepEqual(session.request({ op: "run", entry: "Main.preview" }).reply.prints, [{ sheet: "Sheet1", how: "preview", pages: null }]);
    assert.equal(session.request({ op: "run", entry: "Main.preview" }).reply.prints?.length, 1, "told once");
    // The page's data: every row on RAS on web's page (`excel`), 500 on the others.
    const web = JSON.parse(viewPageData(bytes, "Prints.xlsx", undefined, "", true, true));
    assert.equal(web.sheets[0].rows, 2000);
    assert.equal(web.sheets[0].truncated, false);
    assert.equal(JSON.parse(viewPageData(bytes, "Prints.xlsx", undefined, "", true, false)).sheets[0].rows, 500);
    const run = JSON.parse(viewRunData(bytes, "Prints.xlsx", bytes, "Sheet1", undefined, true, true));
    assert.equal(run.focus, true);
    assert.equal(run.run, true);
    // The page made from the data draws it.
    const html = viewPageOf(JSON.stringify(web));
    assert.match(html, /<script>window\.DATA = /);
    assert.match(html, /row 2000/);
});

test("RAS on web: a workbook drawn first, its page made around its data, its pages again, read ahead", async () => {
    const { readAhead, setFontDigits, viewPageData, viewPageFirst, viewPageOf, viewPageParts, viewPagesAgain } = await import("../pkg/ras_wasm.js");
    // (Text that would end the page's script element, put in it as JSON.)
    const rows = Array.from({ length: 300 }, (_, i) => [i + 1, i === 4 ? "</script><!-- x" : `row ${i + 1}`]);
    const bytes = editBook(book(), JSON.stringify([{ op: "values", sheet: "Sheet1", at: "A1", rows }]));
    // The data with the index of its sheets, which the host reads instead of the data.
    const [data, index] = viewPageFirst(bytes, "First.xlsx", true);
    const sheets = JSON.parse(data).sheets as { name: string; visible?: string; pending?: boolean }[];
    assert.deepEqual(JSON.parse(index), sheets.map((x) => ({ name: x.name, visible: x.visible ?? null, pending: x.pending ?? null })));
    assert.equal(sheets[0].name, "Sheet1");
    // The page made of its parts around the data, as RAS on web puts it in: the same page.
    const [head, tail] = viewPageParts("First.xlsx");
    const embedded = data.replace(/<\/|<!--/g, (m) => (m === "</" ? "\\u003c/" : "\\u003c!--"));
    assert.equal(head + embedded + tail, viewPageOf(data));
    assert.doesNotMatch(embedded, /<\/script|<!--/);
    // The pages worked out again once the fonts' digits are told: by the sheets drawn.
    setFontDigits(JSON.stringify({ Calibri: 0.6 }));
    const pages = JSON.parse(viewPagesAgain(bytes, true));
    assert.deepEqual(Object.keys(pages), ["Sheet1"]);
    // (As the workbook drawn whole again gives them.)
    assert.deepEqual(pages.Sheet1, JSON.parse(viewPageData(bytes, "First.xlsx", undefined, "", true, true)).sheets[0].pages);
    assert.throws(() => viewPagesAgain(book(), true), /drawn changed/);
    setFontDigits(JSON.stringify({}));
    // Read ahead: the program's workbook of the same file is the one read, of another its own.
    readAhead(bytes);
    const other = Book.fromBytes(book());
    const cell = (b: Book, row: number, col: number) => (JSON.parse(b.call("get", JSON.stringify(["Sheet1", row, col, row, col, "Value2"]))) as unknown[][])[0][0];
    assert.equal(cell(other, 5, 2) ?? null, null);
    const same = Book.fromBytes(bytes);
    assert.equal(cell(same, 5, 2), "</script><!-- x");
    assert.equal(cell(Book.fromBytes(bytes), 5, 2), "</script><!-- x", "read again");
});

test("RAS on web: the embedded sources are read, run by name and kept when saved", async () => {
    const { keepParts, packBook, readWeb } = await import("../pkg/ras_wasm.js");
    const toml = '[project]\nname = "Web"\nworkbook = "C:/work/Web.xlsx"\n';
    const files = [{ path: "src/main.ras", text: 'export function fill() {\n    Sheet1.range("B2").value = "filled";\n}\n' }];
    const packed = packBook(JSON.stringify({ files, toml }), book(), "Web.xlsx", true);
    assert.equal(JSON.parse(packed.report).web, "written");
    const original = packed.bytes;
    const info = JSON.parse(readWeb(original));
    assert.equal(info.embedded, true);
    assert.equal(info.vba, true);
    assert.match(info.sha256, /^[0-9a-f]{64}$/);
    assert.equal(info.freshness.fresh, true, JSON.stringify(info.freshness));
    assert.deepEqual(info.files.map((f: { path: string }) => f.path), ["ras.toml", "src/main.ras"]);
    // The workbook's path on the machine that wrote it is not embedded.
    const embeddedToml = info.files[0].text as string;
    assert.ok(!embeddedToml.includes("workbook"), embeddedToml);
    // As the page compiles and runs them: with `workbook` naming the workbook opened.
    const runToml = embeddedToml.replace(/^\[project\][^\n]*\n/m, (h) => `${h}workbook = "Web.xlsm"\n`);
    const out = JSON.parse(compile(JSON.stringify({ files: info.files.filter((f: { path: string }) => f.path.endsWith(".ras")), toml: runToml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [{ path: "ras.toml", data: runToml }, ...files.map((f) => ({ path: f.path, data: f.text })), { path: "Web.xlsm", data: original }], target: "" }, () => {});
    const start = session.request({ op: "start" });
    assert.equal(start.reply.ok, true, JSON.stringify(start.reply));
    assert.ok(((start.reply as { entries?: string[] }).entries ?? []).includes("Main.fill"), JSON.stringify(start.reply));
    const ran = session.request({ op: "run", entry: "Main.fill" });
    assert.equal(ran.reply.ok, true, JSON.stringify(ran.reply));
    assert.ok(ran.snapshot, "the macro changed the workbook");
    assert.match(diffText(original, ran.snapshot!.bytes, 20), /B2\t.*filled/);
    // An unknown macro is an error of the request, not of the session.
    assert.equal(session.request({ op: "run", entry: "Main.nope" }).reply.ok, false);
    // Saved: the stand-in's workbook with the VBA project and the sources of the original.
    const saved = keepParts(original, ran.snapshot!.bytes);
    const after = JSON.parse(readWeb(saved));
    assert.equal(after.vba, true);
    assert.equal(after.sha256, info.sha256);
    assert.equal(after.freshness.fresh, true, JSON.stringify(after.freshness));
    assert.match(diffText(original, saved, 20), /B2\t.*filled/);
    // A workbook without them is read as such.
    assert.equal(JSON.parse(readWeb(packBook(JSON.stringify({ files, toml }), book(), "Web.xlsx", false).bytes)).embedded, false);
});

test("RAS on web: what the macros changed is recorded as the parts of the workbook's file that differ", () => {
    const toml = '[project]\nname = "Rec"\nworkbook = "Rec.xlsx"\n';
    const files = [{ path: "src/main.ras", text: 'export function fill() {\n    Sheet1.range("A3").value = "filled";\n    Sheet1.range("B3").value = 3;\n}\n' }];
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
    assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
    const file = editBook(
        book(),
        JSON.stringify([
            { op: "sheet", action: "add", sheet: "Sheet1", name: "Other" },
            { op: "set", sheet: "Other", range: "A1", text: "other" },
        ]),
    );
    const session = new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Rec.xlsx", data: file }], target: "" }, () => {}, undefined, undefined, undefined, { name: "Rec.xlsx", excel: true, run: true, drawings: file });
    assert.equal(session.request({ op: "start" }).reply.ok, true);
    const lines = [JSON.stringify({ ras: "edits", version: 2, workbook: "Rec.xlsx" })];
    const edit = (ops: unknown[]) => {
        const r = session.request({ op: "edit", edits: JSON.stringify(ops), changes: [] });
        assert.equal(r.reply.ok, true, JSON.stringify(r.reply));
        lines.push(JSON.stringify({ edit: ops }));
    };
    edit([{ op: "set", sheet: "Sheet1", range: "A1", text: "typed" }]);
    assert.equal(session.request({ op: "run", entry: "Main.fill" }).reply.ok, true);
    // The file as the page takes it (`current`), in the form the recording holds.
    const now = recordForm(keepParts(file, session.bytes()!));
    const line = recordBook(file, undefined, now)!;
    const step = JSON.parse(line).book as { parts: [string, string][]; changed: Record<string, string> };
    assert.deepEqual(Object.keys(step.changed), ["xl/worksheets/sheet1.xml"]);
    assert.match(step.changed["xl/worksheets/sheet1.xml"], /<c r="A3" t="inlineStr"><is><t>filled<\/t>/);
    assert.ok(step.parts.some(([name]) => name === "xl/worksheets/sheet2.xml"));
    assert.equal(recordBook(file, now, now), undefined);
    lines.push(line);
    edit([{ op: "set", sheet: "Sheet1", range: "B4", text: "=B3*2" }]);
    // (`ras book replay` plays it again: tests/offline.rs.)
    if (process.env.RAS_RECORDING_OUT) {
        writeFileSync(`${process.env.RAS_RECORDING_OUT}/Rec.edits.jsonl`, lines.join("\n") + "\n");
        writeFileSync(`${process.env.RAS_RECORDING_OUT}/Rec.xlsx`, file);
        writeFileSync(`${process.env.RAS_RECORDING_OUT}/page.xlsx`, keepParts(file, session.bytes()!));
    }
});

