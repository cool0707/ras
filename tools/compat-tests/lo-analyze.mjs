// Sorts the failures of lo-run.mjs into kinds.
//   node lo-analyze.mjs results/lo.json
import { readFileSync } from "node:fs";

const r = JSON.parse(readFileSync(process.argv[2], "utf8"));
const LO_ONLY = /\b(ORG\.LIBREOFFICE|ORG\.OPENOFFICE|COM\.SUN\.STAR)\./i;
const empty = (v) => v === null || v === undefined || v === "";
const num = (v) => typeof v === "number";
function kind(f) {
    if (LO_ONLY.test(f.formula)) return "LibreOffice-only function";
    const pairs = f.ras.map((v, i) => [v, f.lo[i] ?? f.expected[i]]);
    if (pairs.every(([a, b]) => empty(a)) && pairs.some(([, b]) => !empty(b))) return "not calculated (unknown to RAS)";
    if (pairs.every(([a, b]) => a === b || (num(a) && num(b) && Math.abs(a - b) <= 1e-6 * Math.max(1, Math.abs(b)))))
        return pairs.every(([a, b]) => a === b) ? "same value as LibreOffice, check differs" : "within 1e-6 of LibreOffice";
    if (pairs.some(([a]) => typeof a === "string" && a.startsWith("#")) && pairs.some(([, b]) => !(typeof b === "string" && b.startsWith("#")))) return "error where LibreOffice has a value";
    if (pairs.some(([, b]) => typeof b === "string" && b.startsWith("#")) && pairs.every(([a]) => !(typeof a === "string" && a.startsWith("#")))) return "value where LibreOffice has an error";
    return "different value";
}
const kinds = {}, byFile = {};
for (const file of r) {
    for (const f of file.failed) {
        const k = kind(f);
        f.kind = k;
        kinds[k] = (kinds[k] ?? 0) + 1;
        (byFile[file.file] ??= {})[k] = (byFile[file.file][k] ?? 0) + 1;
    }
}
console.log(kinds);
const total = r.reduce((a, f) => a + f.rows, 0);
const loOnly = kinds["LibreOffice-only function"] ?? 0;
const fails = r.reduce((a, f) => a + f.failed.length, 0);
console.log(`rows ${total}; without LibreOffice-only functions: ${total - loOnly}, failed ${fails - loOnly} (${((100 * (total - fails)) / (total - loOnly)).toFixed(1)}% passed)`);
if (process.argv[3] === "--files")
    for (const [k, v] of Object.entries(byFile).sort((a, b) => Object.values(b[1]).reduce((x, y) => x + y) - Object.values(a[1]).reduce((x, y) => x + y)))
        console.log(k, JSON.stringify(v));
if (process.argv[3] === "--kind")
    for (const file of r) for (const f of file.failed) if (f.kind === process.argv[4]) console.log(file.file, f.at, f.formula, "| ras", JSON.stringify(f.ras), "| lo", JSON.stringify(f.lo), "| exp", JSON.stringify(f.expected));
