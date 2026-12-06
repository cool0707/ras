// Lists what the stand-in for Excel of the debug run time has (spec §14.10.8): the members of
// its objects, those that need Excel itself (error 445), and the VBA functions the run time
// implements. The compiler warns about the rest (`ras check --target stand-in`).
//
//   RAS_BOOK_ADDON=<ras_book.node> node tools/standin/members.js <build/debug of any project>
//
// The output is crates/ras-compiler/stdlib/standin.json; a test keeps the two the same
// (`cargo test -p ras --test offline stand_in`; RAS_UPDATE_STANDIN=1 rewrites the file).
"use strict";
const path = require("path");

const dir = path.resolve(process.argv[2] || "build/debug");
const $rt = require(path.join(dir, "ras-runtime.js"));
$rt.configure({ manifest: {}, root: dir, addon: null, book: process.env.RAS_BOOK_ADDON, saveOnExit: false });
$rt.hooks.note = () => {};
const host = $rt.standIn();

const out = {};
function list(protos, own) {
    const members = new Set(own);
    const excel = new Set();
    for (let p of protos) for (; p && p !== Object.prototype; p = Object.getPrototypeOf(p)) {
        for (const key of Object.getOwnPropertyNames(p)) {
            // (Excel's type library spells `progID` with a small letter first.)
            if (key === "constructor" || key.startsWith("$") || !(/^[A-Z]/.test(key) || key === "progID")) continue;
            members.add(key);
            const d = Object.getOwnPropertyDescriptor(p, key);
            const source = String(d.value || d.get || "");
            // A member that ends by saying it needs Excel has no other way out.
            if (/needsExcel\([^;]*\);\s*}$/.test(source)) excel.add(key);
        }
    }
    return { members: [...members].sort(), excel: [...excel].sort() };
}
for (const [name, cls] of Object.entries(host.classes)) {
    const protos = [cls.prototype, ...(name === "Shape" ? host.listed.shapes.map((c) => c.prototype) : [])];
    out[name] = list(protos, []);
}
// The objects it makes as it goes (not of a class), from one of each.
for (const [name, sample] of Object.entries(host.listed.samples())) out[name] = list([sample], []);
const dialog = host.listed.fileDialog();
out.FileDialog = list([Object.getPrototypeOf(dialog)], Object.keys(dialog).filter((k) => /^[A-Z]/.test(k)));
// The formats take every setting; only these are saved in the workbook.
for (const [name, saved] of Object.entries(host.listed.saved)) out[name] = { saved: [...saved].sort() };
out.VBA = { members: Object.keys($rt.vba).filter((k) => /^[A-Za-z]/.test(k)).sort(), excel: [] };
process.stdout.write(`${JSON.stringify(out, null, 1)}\n`);
