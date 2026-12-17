// Runs ONLYOFFICE's formula tests (sdkjs tests/cell/spreadsheet-calculation/FormulaTests.js, the
// last tag that has them) on the workbook engine of RAS on web (web/pkg).
//
// The test file is run as it is, in a context where ONLYOFFICE's `parserFormula` and worksheet are
// stand-ins that enter the formula into a cell of a RAS workbook (as a user enters it) and give
// back what RAS calculated in the shape ONLYOFFICE's objects have (`getValue()`, booleans as
// "TRUE"/"FALSE", errors as their text, `getElementRowCol` for array formulas). ONLYOFFICE's own
// internals that a test calls (WorkbookView, yearFrac, defined-name objects, ...) are not there:
// such a test stops where it calls one and is counted as "not runnable" (the asserts before are
// counted).
//
//   node oo-run.mjs <FormulaTests.js> <out.json>
import { readFileSync, writeFileSync } from "node:fs";
import vm from "node:vm";
import { Book, initSync, set_language } from "../../web/pkg/ras_wasm.js";

initSync({ module: readFileSync(new URL("../../web/pkg/ras_wasm_bg.wasm", import.meta.url)) });
set_language(process.env.RAS_LANG ?? "ja");
const [testFile, outFile] = process.argv.slice(2);

class Unsupported extends Error {}
const ERR = { 2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?", 2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA", 2045: "#SPILL!", 2047: "#BLOCKED!", 2050: "#CALC!" };

// ---- the RAS workbook
let book = Book.create();
const call = (m, args) => JSON.parse(book.call(m, JSON.stringify(args)));
const SCRATCH = 15000; // the column the formulas are entered in (on the row of their cell)

function colNum(s) {
    let n = 0;
    for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
    return n;
}
function parseRef(ref) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(ref).trim());
    if (!m) throw new Unsupported(`range ${ref}`);
    const r0 = +m[2], c0 = colNum(m[1]);
    return { r0, c0, r1: m[4] ? +m[4] : r0, c1: m[3] ? colNum(m[3]) : c0 };
}

// ---- ONLYOFFICE's value objects
const T = { number: 0, string: 1, bool: 2, error: 3, empty: 4, cellsRange: 5, cell: 6, date: 7, name: 8, func: 9, operator: 10, cellsRange3D: 11, array: 12, cell3D: 13, name3D: 14, table: 15 };
function element(v) {
    let type, value, shown;
    if (v === null || v === undefined || v === "") { type = T.empty; value = ""; shown = ""; }
    else if (typeof v === "object" && v.$t === "error") { type = T.error; value = shown = ERR[v.v] ?? `#ERR${v.v}`; }
    else if (typeof v === "object" && v.$t === "date") { type = T.number; value = shown = v.v; }
    else if (typeof v === "boolean") { type = T.bool; value = v; shown = v ? "TRUE" : "FALSE"; }
    else if (typeof v === "number") { type = T.number; value = shown = v; }
    else { type = T.string; value = shown = String(v); }
    const el = { type, value, getValue: () => shown, toString: () => String(shown), tocNumber: () => { throw new Unsupported("tocNumber"); } };
    // (A single value given to an array formula fills its cells.)
    el.getElementRowCol = () => el;
    return el;
}
function arrayOf(rows) {
    const els = rows.map((r) => r.map(element));
    return {
        type: T.array,
        array: els,
        getElementRowCol: (r, c) => els[r]?.[c],
        getElement: (i) => els.flat()[i],
        getRowCount: () => els.length,
        getCountElementInRow: () => els[0]?.length ?? 0,
        getValue: () => els[0]?.[0]?.getValue(),
        toString: () => els.map((r) => r.map((e) => e.toString()).join(",")).join(";"),
    };
}

// ---- parserFormula
class ParserFormula {
    constructor(formula, cell, ws) {
        if (ws !== WS) throw new Unsupported("another worksheet");
        this.formula = String(formula);
        this.row = typeof cell === "string" ? parseRef(cell).r0 : (() => { throw new Unsupported("cell object"); })();
        this.arrayRef = null;
        this.entered = null;
        last = this;
    }
    setArrayFormulaRef() { this.arrayRef = true; }
    enter() {
        if (this.entered) return this.entered;
        const r = this.row, c = SCRATCH;
        call("clear", [0, r, c, r + 199, c + 199, false]);
        try {
            call("setFormulas", [0, r, c, r, c, [["=" + this.formula]], true]);
        } catch (e) {
            // (Some tests give a formula as a locale with ";" between the arguments writes it.)
            const local = this.formula.replace(/"[^"]*"|\{[^}]*\}|;/g, (m) => (m === ";" ? "," : m));
            if (local === this.formula) return (this.entered = { error: e?.message ?? String(e) });
            try {
                call("setFormulas", [0, r, c, r, c, [["=" + local]], true]);
                this.formula = local;
            } catch (e2) {
                return (this.entered = { error: e2?.message ?? String(e2) });
            }
        }
        const text = call("get", [0, r, c, r, c, "Formula2"])[0][0];
        this.text = typeof text === "string" && text.startsWith("=") ? text.slice(1) : String(text);
        let result;
        {
            // The size of what spilled is that of the formula's value (Evaluate gives it whole).
            const whole = call("evaluate", [0, this.formula]);
            const h = Array.isArray(whole) ? Math.min(whole.length, 200) : 1;
            const w = Array.isArray(whole) ? Math.min(whole[0]?.length ?? 1, 200) : 1;
            const grid = call("get", [0, r, c, r + h - 1, c + w - 1, "Value2"]);
            // An array is ONLYOFFICE's array of the formula's value: an empty element is empty
            // (where the cell it spills into shows 0).
            if (h <= 1 && w <= 1) result = element(grid[0][0]);
            else result = arrayOf(grid.map((row, i) => row.map((v, j) => (v === 0 && whole[i]?.[j] === null ? null : v))));
        }
        call("clear", [0, r, c, r + 199, c + 199, false]);
        return (this.entered = { result });
    }
    parse(local) {
        // (A formula given as the user's locale writes it: ";" between the arguments.)
        if (local && !this.entered) this.formula = this.formula.replace(/"[^"]*"|;/g, (m) => (m === ";" ? "," : m));
        return !this.enter().error;
    }
    assemble() {
        const e = this.enter();
        if (e.error) throw new Error(`not entered: ${e.error}`);
        return this.text;
    }
    calculate() {
        const e = this.enter();
        if (e.error) return element({ $t: "error", v: 2029 });
        return e.result;
    }
}

// ---- the worksheet
function range(ref) {
    const a = parseRef(ref);
    const bbox = { r1: a.r0 - 1, c1: a.c0 - 1, r2: a.r1 - 1, c2: a.c1 - 1 };
    return {
        bbox,
        getBBox0: () => bbox,
        setValue(v) {
            const rows = [];
            for (let r = a.r0; r <= a.r1; r++) rows.push(Array(a.c1 - a.c0 + 1).fill(String(v)));
            call("setFormulas", [0, a.r0, a.c0, a.r1, a.c1, rows, false]);
        },
        getValue() {
            const v = call("get", [0, a.r0, a.c0, a.r0, a.c0, "Value2"])[0][0];
            return element(v).getValue();
        },
        getValueWithFormat() {
            return String(call("get", [0, a.r0, a.c0, a.r0, a.c0, "Text"])[0][0] ?? "");
        },
        getFormula() {
            const f = call("get", [0, a.r0, a.c0, a.r0, a.c0, "Formula"])[0][0];
            return typeof f === "string" && f.startsWith("=") ? f.slice(1) : "";
        },
        cleanAll() {
            call("clear", [0, a.r0, a.c0, a.r1, a.c1, true]);
        },
        setNumFormat(code) {
            call("setNumberFormat", [0, a.r0, a.c0, a.r1, a.c1, code]);
        },
    };
}
let loading = true; // (while the file is read, what it sets up of ONLYOFFICE's is let be)
const strict = (name, obj) => new Proxy(obj, {
    get(t, k) {
        if (k in t) return t[k];
        if (typeof k === "symbol" || k === "then" || k === "toJSON") return undefined;
        if (loading) return noop();
        throw new Unsupported(`${name}.${String(k)}`);
    },
});
const noop = () => new Proxy(function () {}, { get: (t, k) => (k === Symbol.toPrimitive ? () => 0 : noop()), apply: () => undefined });
const WS = strict("ws", {
    getRange2: (ref) => strict("range", range(ref)),
    getRange3: (r1, c1, r2, c2) => strict("range", range(`${colName(c1 + 1)}${r1 + 1}:${colName(c2 + 1)}${r2 + 1}`)),
    getName: () => "Sheet1",
    getId: () => "ws1",
});
function colName(n) {
    let s = "";
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; }
    return s;
}
const WB = strict("wb", { dependencyFormulas: noop(), getWorksheet: () => WS, getActive: () => 0, getActiveWs: () => WS });

class CDate extends Date {
    isLeapYear() { const y = this.getUTCFullYear(); return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0; }
    getExcelDate() { return Math.floor((this.getTime() - Date.UTC(1899, 11, 30)) / 86400000); }
    getExcelDateWithTime() { return (this.getTime() - Date.UTC(1899, 11, 30)) / 86400000; }
    addYears(n) { this.setUTCFullYear(this.getUTCFullYear() + n); return this; }
    addMonths(n) { this.setUTCMonth(this.getUTCMonth() + n); return this; }
    addDays(n) { this.setUTCDate(this.getUTCDate() + n); return this; }
    getDate() { return this.getUTCDate(); }
    getMonth() { return this.getUTCMonth(); }
    getFullYear() { return this.getUTCFullYear(); }
    setFullYear(y) { return this.setUTCFullYear(y); }
    static getDateFromExcel(n) { return new CDate(Date.UTC(1899, 11, 30) + n * 86400000); }
}

Object.assign(Math, {
    fact: (n) => { let f = 1; for (let i = 2; i <= n; i++) f *= i; return f; },
    binomCoeff: (n, k) => { let r = 1; for (let i = 1; i <= k; i++) r = (r * (n - k + i)) / i; return r; },
    ln: Math.log,
    approxEqual: (a, b, eps = 1e-15) => Math.abs(a - b) <= eps * Math.max(Math.abs(a), Math.abs(b)) || a === b,
});
const ERROR_TYPES = { null_value: "#NULL!", division_by_zero: "#DIV/0!", wrong_value_type: "#VALUE!", bad_reference: "#REF!", wrong_name: "#NAME?", not_numeric: "#NUM!", not_available: "#N/A", getting_data: "#GETTING_DATA", spill: "#SPILL!", calc: "#CALC!" };
function CError(text) { return element(text); }
const AscCommonExcel = strict("AscCommonExcel", {
    cError: CError,
    cErrorType: ERROR_TYPES,
    parserFormula: ParserFormula,
    cElementType: T,
    c_msPerDay: 86400000,
    cExcelSignificantDigits: 15,
    g_cCalcRecursion: noop(),
    bIsSupportDynamicArrays: true,
    GetDiffDate360: undefined,
});
const AscCommon = strict("AscCommon", {
    getEmpty: () => "",
    c_oSerFormat: { Signature: "XLSY" },
    fSortAscending: (a, b) => a - b,
    g_oIdCounter: noop(),
    setCurrentCultureInfo: () => { throw new Unsupported("setCurrentCultureInfo"); },
});
const Asc = strict("Asc", { cDate: CDate });

// ---- QUnit
const tests = [];
const QUnit = { module() {}, test: (name, fn) => tests.push({ name, fn }) };

let source = readFileSync(testFile, "utf8");
// The workbook ONLYOFFICE makes from an empty file is ours.
source = source.replace("wb.dependencyFormulas.lockRecal();", "wb = __wb; ws = __ws;");
const window = { Asc, AscCommonExcel, AscCommon };
const context = vm.createContext({ $: (f) => f(), QUnit, Asc, AscCommon, AscCommonExcel, window, __wb: WB, __ws: WS, console, Math, Date, JSON, Number, String, Array, Object, isNaN, parseFloat, parseInt, Infinity, NaN, undefined });
vm.runInContext(source, context, { filename: "FormulaTests.js" });

loading = false;
const report = [];
for (const t of tests) {
    book.free();
    book = Book.create();
    const rec = { name: t.name, asserts: 0, failed: [], stopped: null };
    const assert = {
        ok(v, msg) { rec.asserts++; if (!v) rec.failed.push({ kind: "ok", msg, formula: last?.formula }); },
        notOk(v, msg) { rec.asserts++; if (v) rec.failed.push({ kind: "notOk", msg, formula: last?.formula }); },
        strictEqual(a, b, msg) { rec.asserts++; if (a !== b) rec.failed.push({ kind: "strictEqual", got: a, want: b, msg, formula: last?.formula }); },
        equal(a, b, msg) { rec.asserts++; if (a != b) rec.failed.push({ kind: "equal", got: a, want: b, msg, formula: last?.formula }); },
        deepEqual(a, b, msg) { rec.asserts++; if (JSON.stringify(a) !== JSON.stringify(b)) rec.failed.push({ kind: "deepEqual", got: a, want: b, msg, formula: last?.formula }); },
        notStrictEqual(a, b, msg) { rec.asserts++; if (a === b) rec.failed.push({ kind: "notStrictEqual", got: a, msg, formula: last?.formula }); },
        notEqual(a, b, msg) { rec.asserts++; if (a == b) rec.failed.push({ kind: "notEqual", got: a, msg, formula: last?.formula }); },
        expect() {},
    };
    try {
        t.fn(assert);
    } catch (e) {
        if (e instanceof Unsupported) rec.stopped = `unsupported: ${e.message}`;
        else {
            rec.stopped = `exception: ${e?.message ?? e}`;
            rec.asserts++;
            rec.failed.push({ kind: "exception", msg: String(e?.message ?? e), formula: last?.formula });
        }
    }
    report.push(rec);
}
// (The last formula made, for the report.)
var last;
writeFileSync(outFile, JSON.stringify(report, null, 1));
const A = report.reduce((a, r) => a + r.asserts, 0), F = report.reduce((a, r) => a + r.failed.length, 0);
console.log(`tests ${report.length}: ran to the end ${report.filter((r) => !r.stopped).length}, stopped at ONLYOFFICE internals ${report.filter((r) => r.stopped?.startsWith("unsupported")).length}, stopped at an exception ${report.filter((r) => r.stopped?.startsWith("exception")).length}`);
console.log(`asserts ${A}, failed ${F} (${((100 * (A - F)) / A).toFixed(1)}% passed); tests without a failure ${report.filter((r) => !r.failed.length && !r.stopped).length}`);
