// What a person does with each sample in the playground, in Japanese or in English (the same
// programs; samples.test.ts and english.test.ts run them): its buttons and controls clicked in the
// book tab's run mode, its forms and dialogs answered, its tests run.
import assert from "node:assert/strict";
import { join } from "node:path";
import { Book } from "../pkg/ras_wasm.js";
import { type Ask, runJob, type ServeReply, type WasmBookClass } from "../src/runtime/run";
import { build, type Sample, sample, serve, sheetInfo, valueAt, web } from "./sampleHarness";

export type Lang = "ja" | "en";

export const SAMPLES = ["hello", "sheet-app", "forms", "dialogs", "data"];

export function sampleDir(lang: Lang, id: string): string {
    return lang === "ja" ? join(web, "samples", id) : join(web, "samples", "en", id);
}

/** A session of the run mode with what the program printed and asked, and the workbook as it last was. */
function session(s: Sample, answers: { ask?: Ask; forms?: unknown[] } = {}) {
    const printed: string[] = [];
    const asked: string[] = [];
    const actions = [...(answers.forms ?? [])];
    const sent: { t: string; id?: number }[] = [];
    const forms = {
        send: (m: unknown) => void sent.push(m as { t: string }),
        receive: () => {
            const a = actions.shift() as object | undefined;
            const id = [...sent].reverse().find((m) => m.t === "show")?.id;
            return a ? { id, ...a } : { t: "disconnected" };
        },
        poll: () => null,
    };
    const ask: Ask = (d) => {
        asked.push(d.prompt);
        return answers.ask ? answers.ask(d) : d.kind === "inputBox" ? "RAS" : 6;
    };
    const serving = serve(s, (_s, t) => void printed.push(t), ask, forms);
    let bytes = s.book;
    const sheets = sheetInfo(s.book);
    const request = (r: Record<string, unknown>): ServeReply => {
        const x = serving.request(r);
        if (x.snapshot) bytes = x.snapshot.bytes;
        return x.reply;
    };
    const ok = (r: Record<string, unknown>) => {
        const reply = request(r);
        assert.equal(reply.ok, true, `${JSON.stringify(r)}: ${JSON.stringify(reply)}\n${printed.join("")}`);
        assert.deepEqual(reply.errors, [], `${JSON.stringify(r)}: ${printed.join("")}`);
        return reply;
    };
    /** The name of the sheet of a code name (the requests name sheets as the page shows them). */
    const sheet = (codeName: string) => sheets.find((x) => x.codeName === codeName)!.name;
    const index = (codeName: string) => sheets.findIndex((x) => x.codeName === codeName);
    return {
        printed,
        asked,
        sent,
        request,
        ok,
        sheet,
        value: (codeName: string, row: number, col: number) => valueAt(bytes, index(codeName), row, col),
        macro: (codeName: string, macro: string) => ok({ op: "macro", sheet: sheet(codeName), object: "", macro }),
        click: (codeName: string, object: string, more: Record<string, unknown> = {}) => ok({ op: "control", sheet: sheet(codeName), object, events: [{ event: "Click" }], ...more }),
    };
}

/** Runs the tests of a sample's test file: all of them pass. */
function passes(s: Sample, file: string, count: number) {
    const out = build(s);
    const r = runJob(Book as unknown as WasmBookClass, { kind: "test", js: out.js, files: [...s.files.map((f) => ({ path: f.path, data: f.text })), { path: s.workbook, data: s.book }], target: file });
    const results = r.events.filter((e) => (e as { type: string }).type === "test") as { status: string; name: string[] }[];
    assert.equal(results.length, count, `${file}: ${JSON.stringify(results)}\n${r.output.map((o) => o.text).join("")}`);
    assert.ok(results.every((t) => t.status === "passed"), `${file}: ${JSON.stringify(results)}`);
}

/** Every sample: compiles with no problem at all (its 問題 tab empty), and each button of its workbook runs a macro there is. */
export function compilesWithItsButtons(lang: Lang) {
    for (const id of SAMPLES) {
        const s = sample(sampleDir(lang, id));
        assert.ok(s.ops, `${id}: book.json`);
        const out = build(s);
        assert.deepEqual(out.diagnostics, [], `${lang}/${id}`);
        const macros = s.ops!.filter((o) => o.op === "control" && o.macro).map((o) => o.macro!);
        assert.ok(macros.length > 0, `${lang}/${id}: no buttons`);
        for (const m of macros) assert.ok(out.entries.includes(m), `${lang}/${id}: ${m} is not a macro (${out.entries.join(", ")})`);
    }
}

export function hello(lang: Lang) {
    const s = sample(sampleDir(lang, "hello"));
    const run = session(s);
    run.ok({ op: "start" });
    run.macro("Sheet1", "Main.makeReport");
    assert.equal(run.value("Sheet1", 5, 4), 2060);
    assert.match(run.printed.join(""), lang === "ja" ? /合計: 2060 円/ : /Total: 2060 \(3 items\)/);
    run.macro("Sheet1", "Main.clearReport");
    assert.equal(run.value("Sheet1", 1, 1), null);
    passes(s, "test/main.test.ras", 4);
}

export function sheetApp(lang: Lang) {
    const s = sample(sampleDir(lang, "sheet-app"));
    const run = session(s);
    run.ok({ op: "start" });
    // Workbook.Open filled the combo box from the products' sheet.
    run.click("Sheet1", "cboItem", { action: { index: 2 }, text: lang === "ja" ? "ぶどう" : "Grapes" });
    assert.match(String(run.value("Sheet1", 3, 4)), /450/);
    run.click("Sheet1", "spnQty", { action: { part: "more" } });
    assert.equal(run.value("Sheet1", 5, 2), 2);
    run.click("Sheet1", "chkTax");
    run.click("Sheet1", "btnAdd");
    assert.equal(run.value("Sheet1", 11, 1), lang === "ja" ? "ぶどう" : "Grapes");
    assert.equal(run.value("Sheet1", 11, 5), 990);
    // The quantity typed into the line: its amount again (Worksheet.Change).
    run.ok({ op: "enter", sheet: run.sheet("Sheet1"), ranges: ["C11"], text: "5" });
    assert.equal(run.value("Sheet1", 11, 5), 2475);
    assert.equal(run.value("Sheet1", 8, 2), 2475);
    run.ok({ op: "select", sheet: run.sheet("Sheet1"), range: "A11", active: "A11" });
    run.macro("Sheet1", "Summary.showSummary");
    assert.match(run.asked.at(-1)!, /2,475/);
    // A line double-clicked: deleted (the msgBox answered Yes).
    const r = run.ok({ op: "doubleClick", sheet: run.sheet("Sheet1"), range: "A11" });
    assert.equal(r.cancel, false);
    assert.equal(run.value("Sheet1", 11, 1), null);
    run.macro("Sheet1", "Sheet1.clearLines");
    passes(s, "test/products.test.ras", 4);
}

export function forms(lang: Lang) {
    const s = sample(sampleDir(lang, "forms"));
    const run = session(s, {
        forms: [
            { t: "click", control: "btnOK" },
            { t: "input", control: "txtName", text: "Taro", seq: 1 },
            { t: "input", control: "txtMail", text: "taro@example.com", seq: 2 },
            { t: "input", control: "txtSeats", text: "3", seq: 3 },
            { t: "click", control: "btnOK" },
        ],
    });
    run.ok({ op: "start" });
    run.macro("Sheet1", "Members.register");
    // The empty name was refused under its box, then the form closed with the member.
    const errors = run.sent.filter((m) => m.t === "update").flatMap((m) => (m as unknown as { controls: { name: string; state: { Caption?: string } }[] }).controls);
    assert.ok(errors.some((c) => c.name === "txtNameError" && c.state.Caption), JSON.stringify(errors.map((c) => c.name)));
    assert.equal(run.value("Sheet1", 6, 1), "Taro");
    assert.equal(run.value("Sheet1", 6, 4), 3);
    // Cancelled: nothing added.
    const cancelled = session(s, { forms: [{ t: "click", control: "btnCancel" }] });
    cancelled.ok({ op: "start" });
    cancelled.macro("Sheet1", "Members.register");
    assert.equal(cancelled.value("Sheet1", 6, 1), null);
    cancelled.macro("Sheet1", "Members.clearMembers");
}

export function dialogs(lang: Lang) {
    const s = sample(sampleDir(lang, "dialogs"));
    const run = session(s, {
        forms: [
            // choose: the second button.
            { t: "click", control: "btn1" },
            // Dialog: an age out of its range refused, then put right.
            { t: "input", control: "f1", text: "200", seq: 1 },
            { t: "click", control: "btn0" },
            { t: "input", control: "f1", text: "42", seq: 2 },
            { t: "click", control: "f2_1" },
            { t: "click", control: "btn0" },
        ],
    });
    run.ok({ op: "start" });
    run.macro("Sheet1", "Main.ask");
    assert.match(String(run.value("Sheet1", 2, 2)), /RAS/);
    run.macro("Sheet1", "Main.pickColor");
    assert.ok(run.value("Sheet1", 4, 2));
    run.macro("Sheet1", "Main.editProfile");
    assert.equal(run.value("Sheet1", 7, 2), 42);
    assert.equal(run.value("Sheet1", 8, 2), lang === "ja" ? "法人" : "Company");
    run.macro("Sheet1", "Main.countUp");
    assert.equal(run.value("Sheet1", 12, 2), 1000);
    const failed = run.request({ op: "macro", sheet: run.sheet("Sheet1"), object: "", macro: "Main.oops" });
    assert.equal(failed.ok, false);
    assert.equal(failed.error?.code, 9);
    assert.equal(failed.error?.file, "src/main.ras");
}

export function data(lang: Lang) {
    const s = sample(sampleDir(lang, "data"));
    const run = session(s);
    run.ok({ op: "start" });
    run.macro("Sheet1", "Data.importCsv");
    assert.equal(run.value("Sheet1", 11, 6), 900);
    run.macro("Sheet1", "Data.checkCodes");
    assert.match(run.asked.at(-1)!, /1/);
    run.macro("Sheet1", "Data.summarize");
    assert.equal(run.value("Sheet2", 2, 1), lang === "ja" ? "渋谷" : "Shibuya");
    assert.equal(run.value("Sheet2", 2, 3), 2480);
    assert.equal(run.value("Sheet2", 5, 3), 6070);
    run.macro("Sheet1", "Data.exportJson");
    assert.match(run.printed.join(""), /"amount": 2480/);
    passes(s, "test/totals.test.ras", 3);
}
