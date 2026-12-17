// Sorts the failures of oo-run.mjs: numbers within 1e-9 (relative) of what ONLYOFFICE expects, and the others.
import { readFileSync } from "node:fs";
const r = JSON.parse(readFileSync(process.argv[2], "utf8"));
const near = (a, b) => typeof a === "number" && typeof b === "number" && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(b));
let prec = 0, other = 0;
const by = {};
for (const t of r) for (const f of t.failed) {
    const k = near(f.got, f.want) ? "precision" : f.kind === "exception" ? "exception" : f.kind === "ok" && f.formula && f.got === undefined ? "ok" : "value";
    f.cat = k;
    if (k === "precision") prec++; else other++;
    (by[t.name] ??= { asserts: t.asserts, precision: 0, value: 0, ok: 0, exception: 0 })[k]++;
}
const A = r.reduce((a, t) => a + t.asserts, 0);
console.log(`asserts ${A}, failed ${prec + other}: within 1e-9 ${prec}, other ${other}; passed with the 1e-9 ones counted: ${((100 * (A - other)) / A).toFixed(1)}%`);
if (process.argv[3] === "--list") for (const t of r) for (const f of t.failed) if (f.cat !== "precision") console.log(t.name.replace(/^Test: /, ""), "|", f.cat, JSON.stringify(f.formula), "got", JSON.stringify(f.got), "want", JSON.stringify(f.want), (f.msg || "").slice(0, 40));
if (process.argv[3] === "--tests") for (const [k, v] of Object.entries(by).sort((a, b) => b[1].value + b[1].ok + b[1].exception - a[1].value - a[1].ok - a[1].exception)) console.log(k, JSON.stringify(v));
