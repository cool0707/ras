// The samples as the page opens them (web/samples/<id>, web/samples/en/<id>): their workbook made
// from book.json, compiled with its sheets and controls, and run in the book tab's run mode.
import { existsSync, readFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { Book, compile, editBook, sheetControls } from "../pkg/ras_wasm.js";
import { type Ask, type FormChannel, ServeSession, type WasmBookClass } from "../src/runtime/run";

export const web = join(fileURLToPath(import.meta.url), "..", "..");

export interface Sample {
    dir: string;
    files: { path: string; text: string }[];
    toml: string;
    /** The edits of book.json (null: none). */
    ops: { op: string; sheet?: string; macro?: string; control?: string; name?: string }[] | null;
    workbook: string;
    book: Uint8Array;
}

export function sample(dir: string): Sample {
    const files: { path: string; text: string }[] = [];
    const walk = (d: string, rel: string) => {
        for (const n of readdirSync(d).sort()) {
            const p = join(d, n);
            if (statSync(p).isDirectory()) walk(p, `${rel}${n}/`);
            else if (n.endsWith(".ras") || n.endsWith(".form.json")) files.push({ path: `${rel}${n}`, text: readFileSync(p, "utf8") });
        }
    };
    for (const sub of ["src", "types", "objects", "forms", "test"]) if (existsSync(join(dir, sub))) walk(join(dir, sub), `${sub}/`);
    const toml = readFileSync(join(dir, "ras.toml"), "utf8");
    const ops = existsSync(join(dir, "book.json")) ? JSON.parse(readFileSync(join(dir, "book.json"), "utf8")) : null;
    const fresh = Book.create();
    let book = fresh.toBytes();
    fresh.free();
    if (ops) book = editBook(book, JSON.stringify(ops));
    const workbook = /^\s*workbook\s*=\s*"([^"]+)"/m.exec(toml)![1];
    return { dir, files, toml, ops, workbook, book };
}

/** The sheets of a workbook: their names and code names. */
export function sheetInfo(bytes: Uint8Array): { name: string; codeName: string }[] {
    const b = Book.fromBytes(bytes);
    try {
        const n = JSON.parse(b.call("sheetCount", "[]")) as number;
        return Array.from({ length: n }, (_, i) => JSON.parse(b.call("sheetInfo", `[${i}]`)) as { name: string; codeName: string });
    } finally {
        b.free();
    }
}

/** The code names of the sheets of a workbook. */
export function sheetsOf(bytes: Uint8Array): string[] {
    return sheetInfo(bytes).map((s) => s.codeName);
}

export function build(s: Sample) {
    return JSON.parse(compile(JSON.stringify({ files: s.files, toml: s.toml, sheets: sheetsOf(s.book), sheetControls: JSON.parse(sheetControls(s.book)), js: true })));
}

/** The run mode of the book tab on the sample's workbook. */
export function serve(s: Sample, print: (stream: string, text: string) => void, ask?: Ask, forms?: FormChannel) {
    const out = build(s);
    return new ServeSession(Book as unknown as WasmBookClass, { kind: "serve", js: out.js, files: [...s.files.map((f) => ({ path: f.path, data: f.text })), { path: s.workbook, data: s.book }], target: "" }, print, ask, forms);
}

/** The value of a cell of a workbook (`sheet`: its index, from 0; `row`, `col`: from 1). */
export function valueAt(bytes: Uint8Array, sheet: number, row: number, col: number): unknown {
    const b = Book.fromBytes(bytes);
    try {
        return (JSON.parse(b.call("get", JSON.stringify([sheet, row, col, row, col, "Value2"]))) as unknown[][])[0][0];
    } finally {
        b.free();
    }
}
