// The English page: the English samples (web/samples/en) compiled and run with the compiler and
// the run time in English, as the page does for a browser whose language is not Japanese. Its own
// file, so its own process (`node --test`): the language is global.
import assert from "node:assert/strict";
import { existsSync, readFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { Book, compile, initSync, set_language } from "../pkg/ras_wasm.js";
import { lang, setLang, t } from "../src/i18n";
import { type RunResult, runJob, type WasmBookClass } from "../src/runtime/run";
import { build as buildSample, sample } from "./sampleHarness";
import * as scenarios from "./sampleScenarios";

const web = join(fileURLToPath(import.meta.url), "..", "..");
initSync({ module: readFileSync(join(web, "pkg", "ras_wasm_bg.wasm")) });
// As the worker starts (src/worker.ts).
(globalThis as { RAS_LANG?: string }).RAS_LANG = "en";
setLang("en");
assert.equal(set_language("en-US"), "en");

function project(dir: string) {
    const files: { path: string; text: string }[] = [];
    const walk = (d: string, rel: string) => {
        for (const n of readdirSync(d)) {
            const p = join(d, n);
            if (statSync(p).isDirectory()) walk(p, `${rel}${n}/`);
            else if (n.endsWith(".ras") || n.endsWith(".form.json")) files.push({ path: `${rel}${n}`, text: readFileSync(p, "utf8") });
        }
    };
    for (const sub of ["src", "types", "objects", "forms", "test"]) if (existsSync(join(dir, sub))) walk(join(dir, sub), `${sub}/`);
    return { files, toml: readFileSync(join(dir, "ras.toml"), "utf8") };
}

function build(dir: string) {
    const p = project(dir);
    return { ...p, out: JSON.parse(compile(JSON.stringify({ files: p.files, toml: p.toml, sheets: ["Sheet1"], js: true }))) };
}

function run(dir: string, kind: "run" | "test", target: string, ask?: Parameters<typeof runJob>[3]): RunResult {
    const { files, toml, out } = build(dir);
    const workbook = /^\s*workbook\s*=\s*"([^"]+)"/m.exec(toml)![1];
    return runJob(Book as unknown as WasmBookClass, { kind, js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: workbook, data: Book.create().toBytes() }], target }, undefined, ask);
}

const en = (name: string) => join(web, "samples", "en", name);
const printed = (r: RunResult) => r.output.map((o) => o.text).join("");

test("the display language is the one set", () => {
    assert.equal(lang, "en");
    assert.equal(t("日本語", "English"), "English");
});

test("every Japanese sample has an English one with the same files, in code page 1252", () => {
    for (const name of readdirSync(join(web, "samples"))) {
        if (name === "en") continue;
        const ja = project(join(web, "samples", name));
        const english = project(en(name));
        assert.deepEqual(english.files.map((f) => f.path).sort(), ja.files.map((f) => f.path).sort(), name);
        assert.match(english.toml, /^codepage = 1252$/m, name);
        for (const f of english.files) assert.doesNotMatch(f.text, /[぀-ヿ一-鿿]/, `${name}/${f.path}`);
        // The workbook made for it (its sheets, buttons and notes) too.
        assert.equal(existsSync(join(en(name), "book.json")), existsSync(join(web, "samples", name, "book.json")), `${name}/book.json`);
        if (existsSync(join(en(name), "book.json"))) assert.doesNotMatch(readFileSync(join(en(name), "book.json"), "utf8"), /[぀-ヿ一-鿿]/, `${name}/book.json`);
        // (With the sheets and controls of its workbook.)
        const out = buildSample(sample(en(name)));
        assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), [], name);
    }
});

test("runs the English samples", () => {
    const hello = run(en("hello"), "run", "Main.makeReport");
    assert.equal(hello.exitCode, 0, printed(hello));
    assert.match(printed(hello), /Total: 2060 \(3 items\)/);
    const tests = run(en("hello"), "test", "test/main.test.ras");
    const results = tests.events.filter((e) => (e as { type: string }).type === "test") as { status: string }[];
    assert.equal(results.length, 4);
    assert.ok(results.every((r) => r.status === "passed"), JSON.stringify(results));
    const asked = run(en("dialogs"), "run", "Main.ask", (d) => (d.kind === "inputBox" ? "Smith" : 6));
    assert.match(printed(asked), /Written/);
    // The playground's own lines in the output are English too.
    const cancelled = run(en("dialogs"), "run", "Main.ask", (d) => (d.kind === "inputBox" ? false : 1));
    assert.match(printed(cancelled), /\[InputBox\] What is your name\? → \(cancelled\)/);
});

// The same as the Japanese samples (samples.test.ts), in English.
test("each English sample compiles, and its buttons run its macros", () => scenarios.compilesWithItsButtons("en"));
test("Hello in English", () => scenarios.hello("en"));
test("OrderSheet in English", () => scenarios.sheetApp("en"));
test("Forms in English", () => scenarios.forms("en"));
test("Dialogs in English", () => scenarios.dialogs("en"));
test("DataTools in English", () => scenarios.data("en"));
