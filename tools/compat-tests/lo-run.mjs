// Runs LibreOffice's function tests (sc/qa/unit/data/functions, converted to xlsx by LibreOffice)
// on the workbook engine of RAS on web (web/pkg, the same wasm the page uses), checking them as
// LibreOffice's functions_test.cxx does: Sheet1!B3 is the result of the whole file; on the other
// sheets, every non-empty cell of the "Correct" column must be 1 (TRUE).
//
//   node lo-run.mjs <dir of converted xlsx> <dir of the same with the formulas' values stripped> <out.json>
import { readFileSync, readdirSync, statSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import { Book, initSync, set_language } from "../../web/pkg/ras_wasm.js";

initSync({ module: readFileSync(new URL("../../web/pkg/ras_wasm_bg.wasm", import.meta.url)) });
set_language(process.env.RAS_LANG ?? "ja");
const [origDir, strippedDir, outFile] = process.argv.slice(2);

const ERR = { 2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?", 2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA", 2045: "#SPILL!", 2047: "#BLOCKED!", 2050: "#CALC!" };
const show = (v) => (v && typeof v === "object" && v.$t === "error" ? ERR[v.v] ?? `#ERR${v.v}` : v && typeof v === "object" && v.$t === "date" ? v.v : v);
const isOne = (v) => v === true || v === 1;
const empty = (v) => v === null || v === undefined || v === "";

function files(dir) {
    const out = [];
    for (const n of readdirSync(dir)) {
        const p = join(dir, n);
        if (statSync(p).isDirectory()) out.push(...files(p));
        else if (n.endsWith(".xlsx")) out.push(p);
    }
    return out.sort();
}

const call = (b, m, args) => JSON.parse(b.call(m, JSON.stringify(args)));
const get = (b, si, r0, c0, r1, c1, what = "Value2") => call(b, "get", [si, r0, c0, r1, c1, what]);

const results = [];
for (const orig of files(origDir)) {
    const rel = relative(origDir, orig);
    const res = { file: rel, ok: null, loOk: null, rows: 0, failed: [], loFailed: 0, error: null };
    results.push(res);
    let lo, ras;
    try {
        lo = Book.fromBytes(readFileSync(orig));
        const t0 = Date.now();
        ras = Book.fromBytes(readFileSync(join(strippedDir, rel)));
        res.ms = Date.now() - t0;
    } catch (e) {
        res.error = `open: ${e?.message ?? e}`;
        continue;
    }
    try {
        res.ok = isOne(get(ras, 0, 3, 2, 3, 2)[0][0]);
        res.loOk = isOne(get(lo, 0, 3, 2, 3, 2)[0][0]);
        const n = call(ras, "sheetCount", []);
        for (let si = 1; si < n; si++) {
            const used = call(ras, "usedRange", [si]);
            if (!used) continue;
            const [, , bottom, right] = used;
            const head = get(ras, si, 1, 1, 1, right)[0];
            let exp = 0, cor = 0, fs = 0;
            for (let c = 0; c < head.length; c++) {
                if (head[c] === "Expected") exp = c;
                else if (head[c] === "Correct") cor = c;
                else if (head[c] === "FunctionString") { fs = c; break; }
            }
            if (!exp || !cor) continue;
            const name = call(ras, "sheetInfo", [si]).name;
            const width = Math.max(cor + 1, fs + 1);
            const vals = get(ras, si, 2, 1, bottom, width);
            const loVals = get(lo, si, 2, 1, bottom, width);
            const forms = get(ras, si, 2, 1, bottom, exp, "Formula");
            for (let i = 0; i < vals.length; i++) {
                const v = vals[i][cor];
                if (empty(v)) continue;
                const loPass = isOne(loVals[i][cor]);
                if (!loPass) { res.loFailed++; continue; } // not a test LibreOffice passes after the conversion
                res.rows++;
                if (isOne(v)) continue;
                res.failed.push({
                    at: `${name}!A${i + 2}`,
                    formula: forms[i].filter((f) => !empty(f)).join(" | "),
                    ras: vals[i].slice(0, exp).map(show),
                    expected: vals[i].slice(exp, cor).map(show),
                    lo: loVals[i].slice(0, exp).map(show),
                    check: show(v),
                });
            }
        }
    } catch (e) {
        res.error = `check: ${e?.message ?? e}`;
    }
    lo.free();
    ras.free();
}
writeFileSync(outFile, JSON.stringify(results, null, 1));
const tot = results.reduce((a, r) => a + r.rows, 0), bad = results.reduce((a, r) => a + r.failed.length, 0);
console.log(`files ${results.length}, files whose Sheet1!B3 is TRUE: ${results.filter((r) => r.ok).length} (LibreOffice: ${results.filter((r) => r.loOk).length}), errors ${results.filter((r) => r.error).length}`);
console.log(`rows ${tot}, failed ${bad} (${((100 * (tot - bad)) / tot).toFixed(1)}% passed), rows LibreOffice itself fails after the conversion: ${results.reduce((a, r) => a + r.loFailed, 0)}`);
