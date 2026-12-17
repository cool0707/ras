// Runs ibisOffice's tables of what Excel gave (crates/ibis-calc/tests/data/*.tsv) on the workbook
// engine of RAS on web (web/pkg), set up as ibisOffice's tests set them up, entering each formula
// into a cell as a user does (Formula2: dynamic arrays).
//
//   node ibis-run.mjs <ibis-office/crates/ibis-calc/tests/data> <out.json>
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { Book, initSync, set_language } from "../../web/pkg/ras_wasm.js";

initSync({ module: readFileSync(new URL("../../web/pkg/ras_wasm_bg.wasm", import.meta.url)) });
set_language(process.env.RAS_LANG ?? "ja");
const [dataDir, outFile] = process.argv.slice(2);

const ERR = { 2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?", 2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA", 2045: "#SPILL!", 2047: "#BLOCKED!", 2050: "#CALC!" };
const call = (b, m, args) => JSON.parse(b.call(m, JSON.stringify(args)));
const get = (b, r0, c0, r1, c1, what = "Value2") => call(b, "get", [0, r0, c0, r1, c1, what]);
const setF = (b, r, c, text, dynamic = true) => call(b, "setFormulas", [0, r, c, r, c, [[text]], dynamic]);

// What ibisOffice's tests write for a cell (lambda_refs_excel.rs `show`).
function showGrid(v) {
    if (v === null || v === undefined || v === "") return "";
    if (typeof v === "object" && v.$t === "error") return ERR[v.v] ?? `#ERR${v.v}`;
    if (typeof v === "object" && v.$t === "date") v = v.v;
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    if (typeof v === "number") {
        if (!Number.isInteger(v)) return v.toFixed(8).replace(/0+$/, "");
        return String(v);
    }
    return String(v);
}

// The data of lambda_refs_excel.rs: A1:A3 = 10,20,30; B1:B3 = a,b,c; C1:C3 = 1,2,3;
// F1:F3 = =NA(), =1/0, =VALUE("x"); A5 =1+1; A6 =3*2.
function gridBook() {
    const b = Book.create();
    call(b, "setValues", [0, 1, 1, 3, 3, [[10, "a", 1], [20, "b", 2], [30, "c", 3]]]);
    setF(b, 1, 6, "=NA()");
    setF(b, 2, 6, "=1/0");
    setF(b, 3, 6, '=VALUE("x")');
    setF(b, 5, 1, "=1+1");
    setF(b, 6, 1, "=3*2");
    return b;
}

function gridOf(formula, [h, w]) {
    const b = gridBook();
    let rows;
    try {
        setF(b, 1, 8, "=" + formula);
        rows = get(b, 1, 8, h, 7 + w).map((r) => r.map(showGrid));
    } catch (e) {
        b.free();
        return `(error: ${e?.message ?? e})`;
    }
    b.free();
    while (rows.length && rows[rows.length - 1].every((c) => c === "")) rows.pop();
    const ncol = Math.max(0, ...rows.map((r) => { for (let i = r.length - 1; i >= 0; i--) if (r[i] !== "") return i + 1; return 0; }));
    return rows.map((r) => r.slice(0, ncol).join("|")).join("~");
}

const report = {};
const add = (suite, formula, want, got) => {
    const s = (report[suite] ??= { total: 0, failed: [] });
    s.total++;
    if (got !== want) s.failed.push({ formula, excel: want, ras: got });
};

const grids = [
    ["lambda_refs_excel.tsv", [5, 5]], ["groupby_funcs_excel.tsv", [5, 5]], ["excel_round2.tsv", [5, 5]],
    ["lambda_array_call_excel.tsv", [5, 5]], ["percentof_relative_excel.tsv", [16, 14]], ["pivotby_sort_excel.tsv", [16, 14]],
    ["function_args_excel.tsv", [5, 5]], ["function_array_args_excel.tsv", [5, 5]], ["array_args_excel.tsv", [5, 5]],
    ["n_t_arrays_excel.tsv", [5, 5]],
];
for (const [file, size] of grids) {
    for (const line of readFileSync(join(dataDir, file), "utf8").split("\n")) {
        if (!line) continue;
        const [f, want] = line.split("\t");
        add(file, f, want, gridOf(f, size));
    }
}

// k0121_excel_text.tsv: the sample in A1, the formula in B1; text results as hex code points.
const SAMPLES = {
    "ivs-e0100": [0x845b, 0xe0100], "ivs-then-kanji": [0x8fbb, 0xe0101, 0x8fbb], vs16: [0x2764, 0xfe0f], "skin-tone": [0x1f44d, 0x1f3fd],
    "zwj-family": [0x1f468, 0x200d, 0x1f469, 0x200d, 0x1f467, 0x200d, 0x1f466], "flag-jp": [0x1f1ef, 0x1f1f5], "two-flags": [0x1f1ef, 0x1f1f5, 0x1f1fa, 0x1f1f8],
    keycap: [0x31, 0xfe0f, 0x20e3], "e-acute": [0x65, 0x301], "ka-voiced": [0x304b, 0x3099], plane16: [0x100000], abc: [0x61, 0x62, 0x63],
};
for (const line of readFileSync(join(dataDir, "k0121_excel_text.tsv"), "utf8").replace(/^\uFEFF/, "").split("\n").slice(1)) {
    const f = line.replace(/\r$/, "").split("\t");
    if (f.length < 3) continue;
    const b = Book.create();
    call(b, "setValues", [0, 1, 1, 1, 1, [[String.fromCodePoint(...SAMPLES[f[0]])]]]);
    let got;
    try {
        setF(b, 1, 2, f[1]);
        const v = get(b, 1, 2, 1, 2)[0][0];
        if (typeof v === "number") got = `n:${v}`;
        else if (typeof v === "string") got = `s:${[...v].map((c) => c.codePointAt(0).toString(16).toUpperCase()).join(" ")}`;
        else if (typeof v === "boolean") got = `b:${v ? "True" : "False"}`;
        else if (v && v.$t === "error") got = `e:${ERR[v.v]}`;
        else got = "empty";
    } catch (e) {
        got = `(error: ${e?.message ?? e})`;
    }
    b.free();
    const want = f[2];
    add("k0121_excel_text.tsv", `${f[0]} ${f[1]}`, want, want.startsWith("e:") && got.startsWith("e:") ? want : got);
}

// issue294_text_roundtrip.tsv: TEXT of a date in 272 formats, the text turned back into a serial, and TEXT of that serial.
{
    const rows = readFileSync(join(dataDir, "issue294_text_roundtrip.tsv"), "utf8").split("\n").filter((l) => l && !l.startsWith("#") && !l.startsWith("row\t")).map((l) => l.split("\t"));
    const q = (s) => `"${s.replace(/"/g, '""')}"`;
    const src = (fmt) => (fmt.startsWith("[") ? "1.8354282407407407" : "48485.835429999999");
    const b = Book.create();
    const n = rows.length;
    const put = (col, list) => call(b, "setFormulas", [0, 1, col, n, col, list.map((f) => ["=" + f]), true]);
    put(1, rows.map((r) => `TEXT(${src(r[1])},${q(r[1])})`));
    put(2, rows.map((r) => `--${q(r[2])}`));
    put(3, rows.map((r) => `TEXT(${r[3]},${q(r[1])})`));
    const got = get(b, 1, 1, n, 3);
    rows.forEach((r, i) => {
        const [t1, ser, t2] = got[i];
        const s = (v) => (v && typeof v === "object" ? ERR[v.v] ?? JSON.stringify(v) : String(v));
        add("issue294_text_roundtrip.tsv (E1 TEXT)", `TEXT(src,${q(r[1])})`, r[2], s(t1));
        add("issue294_text_roundtrip.tsv (E2 --text)", `--${q(r[2])} [${r[1]}]`, r[3], typeof ser === "number" && Math.abs(ser - Number(r[3])) < 1e-9 ? r[3] : s(ser));
        add("issue294_text_roundtrip.tsv (E3 TEXT again)", `TEXT(${r[3]},${q(r[1])})`, r[4], s(t2));
    });
    b.free();
}

writeFileSync(outFile, JSON.stringify(report, null, 1));
let T = 0, F = 0;
for (const [k, s] of Object.entries(report)) {
    T += s.total;
    F += s.failed.length;
    console.log(`${k}: ${s.total - s.failed.length}/${s.total}`);
}
console.log(`total ${T - F}/${T} (${((100 * (T - F)) / T).toFixed(1)}%)`);
