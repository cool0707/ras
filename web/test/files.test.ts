// RAS on web's files: the program's paths as Windows paths, the user's files read when the
// program reads them (a folder chosen too), and the files shared with another Excel the
// program starts (a worker that asks for them on shared memory: runtime/channel.ts, sharedfs.ts).
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { isMainThread, parentPort, Worker, workerData } from "node:worker_threads";
import { Caller, Hub, type LineBuffers } from "../src/runtime/channel";
import { MemFs } from "../src/runtime/memfs";
import { fsHandler, SharedFs } from "../src/runtime/sharedfs";
import { toPosix, toWin, win32Path } from "../src/runtime/winpath";

/** The size of the file read in parts through the line (bigger than its buffer). */
const BIG = 9 << 20;

if (!isMainThread) {
    // Another Excel's end: its files are the main thread's, but those under /own.
    const { line } = workerData as { line: LineBuffers };
    const caller = new Caller(line);
    const fs = new SharedFs(caller, "/own", "/project");
    const r: Record<string, unknown> = {};
    r.exists = fs.existsSync("C:\\files\\a.txt");
    r.text = fs.readFileSync("C:\\files\\a.txt", "utf8");
    r.bigSize = fs.statSync("/files/big.bin").size;
    const big = fs.readFileSync("/files/big.bin") as Uint8Array;
    r.big = [big.length, big[0], big[BIG - 1]];
    fs.mkdirSync("C:\\files\\out", { recursive: true });
    fs.writeFileSync("C:\\files\\out\\b.txt", "written");
    fs.appendFileSync("C:\\files\\out\\b.txt", "!");
    r.entries = (fs.readdirSync("/files", { withFileTypes: true }) as { name: string; isDirectory(): boolean }[]).map((d) => `${d.name}${d.isDirectory() ? "/" : ""}`);
    try {
        fs.readFileSync("/files/none.txt");
    } catch (e) {
        r.error = (e as { code?: string }).code;
    }
    fs.put("/own/x.js", "kept here");
    r.own = fs.readFileSync("/own/x.js", "utf8");
    // (Gone: the hub forgets the line and stops serving.)
    caller.close();
    parentPort!.postMessage(r);
} else {
    test("the program's paths are Windows paths; MemFs keeps them as POSIX ones", () => {
        assert.equal(toPosix("C:\\files\\a b\\c.xlsx"), "/files/a b/c.xlsx");
        assert.equal(toWin("/files/a.xlsx"), "C:\\files\\a.xlsx");
        const p = win32Path(() => "/project");
        assert.equal(p.join("C:\\files", "sub", "a.xlsx"), "C:\\files\\sub\\a.xlsx");
        assert.equal(p.join("/project/build/debug", "ras-excel.js"), "C:\\project\\build\\debug\\ras-excel.js");
        assert.equal(p.resolve("Book.xlsm"), "C:\\project\\Book.xlsm");
        assert.equal(p.dirname("C:\\files\\a.xlsx"), "C:\\files");
        assert.equal(p.basename("C:\\files\\a.xlsx", ".xlsx"), "a");
        assert.equal(p.relative("C:\\project", "C:\\project\\build\\x.js"), "build\\x.js");
        const fs = new MemFs("/project");
        fs.put("C:\\files\\a.txt", "x");
        assert.equal(fs.existsSync("/files/a.txt"), true);
    });

    test("a file of the user's is read when the program reads it", () => {
        const fs = new MemFs("/project");
        fs.written = new Set();
        let reads = 0;
        fs.putLazy("/files/r.xlsx", 3, () => {
            reads++;
            return new Uint8Array([1, 2, 3]);
        });
        assert.equal(fs.statSync("C:\\files\\r.xlsx").size, 3);
        assert.equal(reads, 0);
        assert.deepEqual([...(fs.readFileSync("/files/r.xlsx") as Uint8Array)], [1, 2, 3]);
        fs.readFileSync("/files/r.xlsx");
        assert.equal(reads, 1);
        assert.deepEqual([...fs.written], [], "not one the program wrote");
    });

    test("another Excel's files are those of the worker that started it", async () => {
        const fs = new MemFs("/project");
        fs.written = new Set();
        fs.put("/files/a.txt", "hello");
        const big = new Uint8Array(BIG);
        big[0] = 7;
        big[BIG - 1] = 9;
        let loaded = 0;
        fs.putLazy("/files/big.bin", BIG, () => {
            loaded++;
            return big;
        });
        const hub = new Hub();
        const line = hub.open(fsHandler(fs));
        const worker = new Worker(fileURLToPath(import.meta.url), { workerData: { line } });
        const r = await new Promise<Record<string, unknown>>((resolve, reject) => {
            worker.on("message", resolve);
            worker.on("error", reject);
        });
        await worker.terminate();
        assert.equal(r.exists, true);
        assert.equal(r.text, "hello");
        assert.equal(r.bigSize, BIG);
        assert.deepEqual(r.big, [BIG, 7, 9]);
        assert.equal(loaded, 1);
        assert.deepEqual(r.entries, ["a.txt", "big.bin", "out/"]);
        assert.equal(r.error, "ENOENT");
        assert.equal(r.own, "kept here");
        // What it wrote is here, as written by the program.
        assert.equal(fs.readFileSync("/files/out/b.txt", "utf8"), "written!");
        assert.ok(fs.written.has("/files/out/b.txt"));
        assert.equal(fs.existsSync("/own/x.js"), false);
    });

    test("RAS on web: a folder of the user's chosen, its files read when the program reads them", async () => {
        const web = join(fileURLToPath(import.meta.url), "..", "..");
        const { Book, compile, diffText, editBook, initSync } = await import("../pkg/ras_wasm.js");
        const { ServeSession } = await import("../src/runtime/run");
        initSync({ module: readFileSync(join(web, "pkg", "ras_wasm_bg.wasm")) });
        const toml = '[project]\nname = "Folders"\nworkbook = "Folders.xlsx"\n';
        const files = [
            {
                path: "src/main.ras",
                text: [
                    'import * as fs from "fs";',
                    "export function pickFolder() {",
                    "    const dlg = application.fileDialog(msoFileDialogFolderPicker);",
                    "    if (dlg.show() != -1) {",
                    "        return;",
                    "    }",
                    "    const folder = cStr(dlg.selectedItems.item(1));",
                    '    const found = fs.walk(folder, "*.xlsx");',
                    "    found.sort();",
                    '    Sheet1.range("A1").value = folder;',
                    '    Sheet1.range("A2").value = found.join("|");',
                    "    const wb = workbooks.open(found[1]);",
                    '    Sheet1.range("A3").value = wb.worksheets(1).range("A2").value;',
                    "    wb.close(false);",
                    '    fs.writeLines(folder + "\\\\result.csv", ["done"], "utf8");',
                    "}",
                ].join("\n"),
            },
        ];
        const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1"], js: true })));
        assert.deepEqual(out.diagnostics.filter((d: { severity: string }) => d.severity === "error"), []);
        const report = editBook(Book.create().toBytes(), JSON.stringify([{ op: "set", sheet: "Sheet1", range: "A2", text: "42" }]));
        const read: number[] = [];
        const host = {
            open: (d: { folder: boolean }) => {
                assert.equal(d.folder, true);
                return {
                    folder: "Reports",
                    files: [
                        { name: "Reports/a.xlsx", size: report.length, id: 1 },
                        { name: "Reports/sub/b.xlsx", size: report.length, id: 2 },
                        { name: "Reports/notes.txt", size: 1, id: 3 },
                    ],
                };
            },
            read: (id: number, offset: number) => {
                read.push(id);
                return report.subarray(offset, offset + 4096);
            },
            saveAs: () => false as const,
        };
        const printed: string[] = [];
        const session = new ServeSession(Book as never, { kind: "serve", js: out.js, files: [...files.map((f) => ({ path: f.path, data: f.text })), { path: "Folders.xlsx", data: Book.create().toBytes() }], target: "" }, (_s, text) => printed.push(text), undefined, undefined, host);
        const start = session.request({ op: "start" });
        assert.equal(start.reply.ok, true, printed.join(""));
        const r = session.request({ op: "run", entry: "Main.pickFolder" });
        assert.equal(r.reply.ok, true, `${JSON.stringify(r.reply)}\n${printed.join("")}`);
        const diff = diffText(start.snapshot!.bytes, r.snapshot!.bytes, 20);
        // The folder and its files (in its subfolders too) as Windows paths; the file opened read.
        // (diffText writes the values as JSON.)
        assert.ok(diff.includes(JSON.stringify("C:\\files\\Reports")), diff);
        assert.ok(diff.includes(JSON.stringify("C:\\files\\Reports\\a.xlsx|C:\\files\\Reports\\sub\\b.xlsx")), diff);
        assert.match(diff, /A3\t.*42/);
        // Only the file the program opened was read.
        assert.deepEqual([...new Set(read)], [2]);
        assert.deepEqual(r.reply.files?.map((f) => f.path), ["/files/Reports/result.csv"]);
        const text = new TextDecoder().decode(r.reply.files![0].bytes);
        assert.match(text, /done/);
    });
}
