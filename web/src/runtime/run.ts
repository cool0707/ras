// Runs the debug build of a RAS program in the browser as `ras run` and `ras test` run it with
// Node: the launcher `ras-main.js` (or `ras-test-main.js`) on the stand-in for Excel, whose
// workbook is the WebAssembly `Book` of crates/ras-wasm.

import { Buffer } from "buffer";
import * as path from "path-browserify";
import { MemFs } from "./memfs";
import { lang, t } from "../i18n";
import { NodeWorld, formatConsole } from "./node";
import { STARTS } from "./starts";
import { toWin } from "./winpath";
import { Caller, Hub, type LineBuffers } from "./channel";
import { fsHandler, SharedFs } from "./sharedfs";

/** The `Book` class of the wasm module (crates/ras-wasm/src/lib.rs). */
export interface WasmBook {
    toBytes(): Uint8Array;
    saveBytes(path: string): Uint8Array;
    readonly savedPath: string;
    call(method: string, args: string): string;
    free(): void;
    /** What the page draws of the workbook as it is now (`ServeSession` in its view mode: crates/ras-wasm, `Book.viewData`). */
    viewData(name: string, drawings: Uint8Array, sheet?: string, controls?: string, run?: boolean, excel?: boolean): string;
    /** What changed of it since it was drawn, for the page to draw again in part; undefined when it has to be drawn again. */
    viewChanges(controls?: string, excel?: boolean): string | undefined;
    /** The print of the sheets a page was given of the workbook, or drawn ahead of the program (`drawAhead`). */
    viewPrint(): string | undefined;
    /** Undoes the edits `editCells` gave the number `undo` for (or makes them again): the number to make them again with (to undo them again). */
    restoreCells(undo: number): number;
    /** Makes the page's edits `ops` (JSON) on the workbook itself, as on the workbook the page keeps open without a program (`editLive`): cells, formats, rows and columns, objects, and the others too (cells inserted, sheets added, names...): the number to undo them with (`restoreCells`). Throws when one is refused (an input rule, one that cannot be made), having changed nothing. */
    editCells(ops: string): number;
    /** Whether the page's edits (or undoing them) changed the sheets, cells inserted or deleted, or the names since this was last asked: the sheets as they were before (JSON, `[[name, codeName], ...]`), for the program to find its sheets again in the workbook; undefined when they did not. */
    takeStructureEdited(): string | undefined;
    /** Whether the page's edits (or undoing them) changed the objects drawn over the sheets since this was last asked: the program reads them again. */
    takeObjectsEdited(): boolean;
}
export interface WasmBookClass {
    fromBytes(data: Uint8Array): WasmBook;
    create(): WasmBook;
    isFunction(name: string): boolean;
    setUserFunctions(names: string[]): void;
    methods(): string;
    controls(data: Uint8Array, sheets: string): string;
    shapes(data: Uint8Array, sheets: string): string;
    textSize(text: string, font: string, size: number, wrap?: number | null): Float64Array | number[];
}

export const ROOT = "/project";
export const DEBUG_DIR = `${ROOT}/build/debug`;

/**
 * The `ras_book` addon as the run time requires it (crates/ras-book/src/node.rs): a workbook's
 * `call`, `toBytes` and `save`; the run time gives its methods (`runtime.js`, `bookClass`).
 */
/**
 * `held`: the workbooks the run time would write for the page after each request (`saveSnapshot`
 * of the stand-in), kept here by the names of their files instead (`keep`): the page is given
 * what it draws of them, not their files (`ServeSession` in its view mode).
 */
export function bookAddon(Book: WasmBookClass, fs: MemFs, held?: Map<string, WasmBook>) {
    const wrap = (w: WasmBook) => ({
        call: (method: string, args: unknown[]) => JSON.parse(w.call(method, JSON.stringify(args, (_k, v) => (v === undefined ? null : v)))),
        toBytes: () => Buffer.from(w.toBytes()),
        ...(held ? { keep: (file: string) => void held.set(file, w) } : {}),
        save: (p: string) => {
            const bytes = w.saveBytes(fs.abs(p));
            const written = w.savedPath;
            fs.mkdirSync(path.dirname(written), { recursive: true });
            fs.writeFileSync(written, bytes);
            return written;
        },
    });
    return {
        Book: {
            open: (p: string) => wrap(Book.fromBytes(new Uint8Array(fs.readFileSync(p) as Buffer))),
            fromBytes: (data: Uint8Array) => wrap(Book.fromBytes(new Uint8Array(data))),
            create: () => wrap(Book.create()),
            methods: () => JSON.parse(Book.methods()) as string[],
            isFunction: (name: string) => Book.isFunction(String(name)),
            // The project's `@udf` functions, which the formulas of the workbooks call.
            setUserFunctions: (names: string[]) => Book.setUserFunctions(names.map(String)),
            // The controls of the sheets of a workbook file (their state, kept while the program runs).
            controls: (p: string, sheets: string[]) => JSON.parse(Book.controls(new Uint8Array(fs.readFileSync(p) as Buffer), JSON.stringify(sheets))),
            // The drawing objects of the sheets (pictures, shapes, charts) and the cells they are on.
            shapes: (p: string, sheets: string[]) => JSON.parse(Book.shapes(new Uint8Array(fs.readFileSync(p) as Buffer), JSON.stringify(sheets))),
            // The size of a shape's text in points, as Excel sizes the shape to it.
            textSize: (text: string, font: string, size: number, wrap: number | null) => [...Book.textSize(String(text), String(font), Number(size), wrap ?? undefined)],
        },
    };
}

export interface RunJob {
    /** `serve`: the run mode of the book tab (`ras-main.js --serve`, see `ServeSession`). */
    kind: "run" | "test" | "serve";
    /** The debug build: paths relative to build/debug. */
    js: { path: string; text: string }[];
    /** The project's files (sources, the workbook): paths relative to the project. */
    files: { path: string; data: string | Uint8Array }[];
    /** `run`: the entry point (`Module.proc`); `test`: the test file (`test/a.test.ras`). */
    target: string;
    /** `ras run`'s answers of the dialogs (RAS_ANSWERS). */
    answers?: unknown;
    /** `ras test`'s filter of test names. */
    filter?: string;
    /** `run`: the debug run, which pauses at the entry point's first statement while DevTools is open. */
    debug?: boolean;
    /**
     * Sources converted from others (the VBA of a workbook converted to RAS, spec §14.10.12):
     * DevTools show the code they were converted from instead (`MappedSource`).
     */
    mapped?: MappedSource[];
}

/**
 * A source file of the project (`path`, `src/Module1.ras`) converted from another (the VBA of a
 * component, `text`): what the source maps of the debug build give of its line `n` (1-based) is
 * given of the line `lines[n - 1]` of `text` instead, shown as `url`
 * (`ras://VBAProject/Module1.bas`). A line of no line there (0) stays the converted file's.
 */
export interface MappedSource {
    path: string;
    url: string;
    text: string;
    lines: number[];
}

/** Where the files chosen in the program's file dialogs are (RAS on web, `FileHost`). */
export const FILES_DIR = "/files";

/** A file of the user's the page gives the program: `id` reads it (`FileHost.read`). */
export interface ChosenFile {
    /** Its name; in a folder chosen, its path in it (`folder/sub/report.xlsx`, `/` between). */
    name: string;
    size: number;
    id: number;
    /** What the file was when it was chosen: chosen again as it was, a workbook the program has open stays. */
    stamp?: string;
}

/** A file the program was given that changed since (RAS on web, `ServeSession.renew`). */
export interface RenewedFile {
    /** Its path (POSIX). */
    path: string;
    bytes: Uint8Array;
    /** What the file is now (`ChosenFile.stamp`); null: it is not of the file but of the tab that shows the workbook. */
    stamp: string | null;
    /** It has changes not saved (made in its tab). */
    unsaved?: boolean;
}

/** The workbooks read again as their files changed, by their paths (in lower case), until the page is told: `tab`: the page has them so. */
type Renewed = Map<string, { rev: number; tab: boolean }>;
/**
 * What the program was given of the user's files: `stamps` what the files were then, `tabbed`
 * those given last as the tab that shows them has them, by their paths (in lower case).
 */
interface GivenBooks {
    hooks: BookHooks;
    stamps: Map<string, string>;
    tabbed: Set<string>;
    renewed: Renewed;
}
/** The run time's hooks for the workbooks open (excel.js). */
interface BookHooks {
    bookOpen?(file: string): boolean;
    renewBook?(file: string, rev: number | null, unsaved: boolean): number | false | null;
}

/**
 * What the user chose in a folder dialog: a folder of theirs (`folder` its name, `files` the
 * files in it and its subfolders).
 */
export type ChosenFolder = { folder: string; files: ChosenFile[] };

/**
 * The program's file dialogs answered by the page (RAS on web): `GetOpenFilename`,
 * `GetSaveAsFilename`, `FileDialog`. The files chosen to open are put into `FILES_DIR` (a
 * folder chosen too, with what is in it), read only when the program reads them; the program
 * saves there under the names chosen to save as.
 */
export interface FileHost {
    /** The files the user chose, or false when cancelled. `folder`: a folder is asked for. */
    open(d: { title: string | null; filter: string | null; multiSelect: boolean; folder: boolean }): ChosenFile[] | ChosenFolder | false;
    /** The bytes from `offset` of the file `id` (as many as the page gives at once; none at the end). */
    read(id: number, offset: number): Uint8Array;
    /** The name to save as, or false when cancelled. */
    saveAs(d: { title: string | null; filter: string | null; initial: string | null }): string | false;
}

/** A dialog the program shows (`msgBox`, `inputBox`, `application.inputBox`). */
export type Dialog =
    | { kind: "msgBox"; prompt: string; title: string | null; buttons: number }
    | { kind: "inputBox"; prompt: string; title: string | null; default: string | null };

/**
 * Asks the person running the program: the button of a `msgBox` (`vbYes` = 6, ...), the text
 * typed into an `inputBox` (false: cancelled). Undefined: the answer `ras run` gives without one.
 */
export type Ask = (dialog: Dialog) => number | string | false | undefined;

/**
 * The host that draws the user forms of a run (spec §14.10.7), as the runtime's ras-forms.js
 * uses it: `send` a form's state (`show` / `update` / `hide` / `unload` / `error` / `blocked`),
 * `receive` what the user does next (waiting for it). The page is the host in the playground.
 */
export interface FormChannel {
    send(message: unknown): void;
    receive(): unknown;
    /** What the user has done meanwhile, without waiting (null: nothing). */
    poll?(): unknown;
}

const BUTTON_NAMES = ["", "vbOK", "vbCancel", "vbAbort", "vbRetry", "vbIgnore", "vbYes", "vbNo"];

/** Puts `ask` before the dialogs of `ras run` (main.js sets `hooks.msgBox` / `hooks.inputBox`). */
function askingHooks(hooks: Record<string, unknown>, ask: Ask, say: (text: string) => void) {
    for (const name of ["msgBox", "inputBox"] as const) {
        let given: ((...a: unknown[]) => unknown) | undefined = hooks[name] as never;
        Object.defineProperty(hooks, name, {
            configurable: true,
            enumerable: true,
            set(f) {
                given = f;
            },
            get() {
                return (...args: unknown[]) => {
                    const answer =
                        name === "msgBox"
                            ? ask({ kind: "msgBox", prompt: String(args[0]), buttons: Number(args[1]) || 0, title: args[2] === undefined ? null : String(args[2]) })
                            : ask({ kind: "inputBox", prompt: String(args[0]), title: args[1] === undefined ? null : String(args[1]), default: args[2] === undefined || args[2] === null ? null : String(args[2]) });
                    if (answer === undefined) return given ? given(...args) : undefined;
                    if (name === "msgBox") say(`[MsgBox] ${args[0]} → ${BUTTON_NAMES[answer as number] || answer}`);
                    else say(`[InputBox] ${args[0]} → ${answer === false ? t("（キャンセル）", "(cancelled)") : answer}`);
                    return answer;
                };
            },
        });
    }
}

/** A file name with no folder in it (the page's own, which may hold anything). */
function baseName(name: string): string {
    const base = name.split(/[\\/]/).pop() || "";
    return base === "." || base === ".." || base === "" ? "file" : base;
}

/**
 * The program's file dialogs answered by `host` (RAS on web): the files chosen are read into
 * `FILES_DIR`; their paths are the answers (an array when several can be chosen). `chosen`:
 * the paths given to save as. `books`: what the files were when they were given (one chosen
 * again after it changed is read again where the program has it open).
 */
function fileHooks(hooks: Record<string, unknown>, host: FileHost, fs: MemFs, chosen: Set<string>, books: GivenBooks) {
    const text = (v: unknown) => (v === undefined || v === null || v === "" ? null : String(v));
    /** The bytes of the file `id`, read from the page as the program reads them. */
    const load = (id: number) => () => {
        const parts: Uint8Array[] = [];
        let got = 0;
        // (To its end: it may have grown since it was chosen.)
        for (;;) {
            const part = host.read(id, got);
            if (part.length === 0) break;
            parts.push(part);
            got += part.length;
        }
        const bytes = new Uint8Array(got);
        let at = 0;
        for (const part of parts) {
            bytes.set(part, at);
            at += part.length;
        }
        return bytes;
    };
    /** A file of the user's put at `file` (POSIX), read when it is read. */
    const put = (file: string, f: ChosenFile) => {
        const { bookOpen, renewBook } = hooks as BookHooks;
        const key = file.toLowerCase();
        const open = !!bookOpen?.(toWin(file));
        // (The same file: the workbook open of it stays, the program's or its tab's, with what was changed in it.)
        if (f.stamp !== undefined && books.stamps.get(key) === f.stamp && (open || books.tabbed.has(key))) return;
        fs.putLazy(file, f.size, load(f.id));
        books.tabbed.delete(key);
        if (f.stamp !== undefined) books.stamps.set(key, f.stamp);
        const rev = open ? renewBook?.(toWin(file), null, false) : null;
        if (typeof rev === "number") books.renewed.set(key, { rev, tab: false });
    };
    const open = (filter: unknown, _index: unknown, title: unknown, _button: unknown, multiSelect: unknown, kind: unknown) => {
        const folder = kind === "folder";
        const picked = host.open({ title: text(title), filter: text(filter), multiSelect: !!multiSelect, folder });
        if (picked === false) return false;
        fs.mkdirSync(FILES_DIR, { recursive: true });
        if (!Array.isArray(picked)) {
            // A folder of the user's, with what is in it (the files are read when the program reads them).
            const top = baseName(picked.folder);
            for (const f of picked.files) {
                const rel = f.name.split("/").filter((s) => s !== "" && s !== "." && s !== "..");
                // (Its paths start with the folder's name.)
                if (rel[0] === top) rel.shift();
                if (rel.length) put(path.join(FILES_DIR, top, ...rel), f);
            }
            fs.mkdirSync(path.join(FILES_DIR, top), { recursive: true });
            return toWin(path.join(FILES_DIR, top));
        }
        const paths = picked.map((f) => {
            const file = `${FILES_DIR}/${baseName(f.name)}`;
            put(file, f);
            return toWin(file);
        });
        return multiSelect ? paths : paths[0];
    };
    const saveAs = (initial: unknown, filter: unknown, _index: unknown, title: unknown) => {
        const name = host.saveAs({ title: text(title), filter: text(filter), initial: text(initial) === null ? null : baseName(String(initial)) });
        if (name === false) return false;
        fs.mkdirSync(FILES_DIR, { recursive: true });
        const file = `${FILES_DIR}/${baseName(name)}`;
        chosen.add(file);
        return toWin(file);
    };
    for (const [name, f] of [
        ["getOpenFilename", open],
        ["getSaveAsFilename", saveAs],
    ] as const) {
        // (Set before main.js sets its own, which answer as `ras run` does.)
        Object.defineProperty(hooks, name, { configurable: true, enumerable: true, get: () => f, set() {} });
    }
}

export interface RunResult {
    exitCode: number;
    /** What was printed, in order. */
    output: { stream: "stdout" | "stderr"; text: string }[];
    /** `ras run`'s report (ras-main.js), or null. */
    report: unknown;
    /** `ras test`'s events (ras-test-main.js), one object each. */
    events: unknown[];
    /** The workbooks the program saved: paths relative to the project. */
    saved: { path: string; data: Uint8Array }[];
}

/** Without cross-origin isolation there is no `SharedArrayBuffer`: `sleep` waits busily then. */
function allowWaiting() {
    const g = globalThis as Record<string, unknown>;
    if (typeof g.SharedArrayBuffer === "undefined") g.SharedArrayBuffer = ArrayBuffer;
    const original = Atomics.wait as (arr: Int32Array, index: number, value: number, timeout?: number) => string;
    Atomics.wait = ((arr: Int32Array, index: number, value: number, timeout?: number) => {
        try {
            return original.call(Atomics, arr, index, value, timeout);
        } catch {
            const end = Date.now() + Math.min(timeout ?? 0, 60_000);
            while (Date.now() < end) {
                // waiting
            }
            return "timed-out";
        }
    }) as typeof Atomics.wait;
}

let waiting = false;

/** The program's world: the project in a `MemFs`, `ras-main.js` (or `ras-test-main.js`) to run. */
function prepare(Book: WasmBookClass, job: RunJob, onOutput?: (stream: "stdout" | "stderr", text: string) => void, ask?: Ask, forms?: FormChannel, files?: FileHost, held?: Map<string, WasmBook>) {
    if (!waiting) {
        allowWaiting();
        waiting = true;
    }
    const fs = new MemFs(ROOT);
    fs.mkdirSync("/tmp", { recursive: true });
    for (const f of job.files) fs.put(path.join(ROOT, f.path), f.data);
    for (const f of job.js) fs.put(path.join(DEBUG_DIR, f.path), f.text);
    const output: RunResult["output"] = [];
    const out = (stream: "stdout" | "stderr", text: string) => {
        const last = output[output.length - 1];
        if (last && last.stream === stream) last.text += text;
        else output.push({ stream, text });
        if (onOutput) onOutput(stream, text);
    };
    const reportFile = "/tmp/ras-run-report.json";
    const eventsFile = "/tmp/ras-test-events.jsonl";
    // RAS_LANG: the run time's messages in the display language (as `ras run` passes it to Node).
    const env: Record<string, string> = { RAS_BOOK_ADDON: "ras_book", RAS_DIALOGS: "off", RAS_LANG: lang };
    let argv: string[];
    let script: string;
    if (job.kind === "run") {
        script = `${DEBUG_DIR}/ras-main.js`;
        argv = [script, job.target];
        env.RAS_RUN_REPORT = reportFile;
        if (job.answers) env.RAS_ANSWERS = JSON.stringify(job.answers);
        // The debug run: the `debugger;` at the first statement of the entry point (in its .ras).
        if (job.debug) env.RAS_BREAK_ON_ENTRY = "1";
    } else if (job.kind === "serve") {
        script = `${DEBUG_DIR}/ras-main.js`;
        argv = [script, "--serve", SERVE_DIR];
    } else {
        script = `${DEBUG_DIR}/ras-test-main.js`;
        argv = [script, job.target];
        env.RAS_TEST_EVENTS = eventsFile;
        env.RAS_TEST_OPTIONS = JSON.stringify({ filter: job.filter || null, saveWorkbooks: false });
    }
    const loaded = (id: string, exports: unknown) => {
        if (id !== `${DEBUG_DIR}/ras-runtime.js`) return;
        const hooks = (exports as { hooks: Record<string, unknown> }).hooks;
        if (ask) askingHooks(hooks, ask, (text) => out("stdout", `${text}\n`));
        if (forms) hooks.formHost = forms;
        books.hooks = hooks as BookHooks;
        if (files) fileHooks(hooks, files, fs, chosen, books);
        // A sheet of the project's workbook printed (`PrintOut`, `PrintPreview`): the page prints it (RAS on web).
        if (files)
            hooks.printSheet = (p: PrintRequest) => {
                if (!p || !p.project) return undefined;
                printed.push({ sheet: p.sheet, how: p.how, pages: p.pages ?? null });
                return true;
            };
        // The project's workbook saved by the program (`ThisWorkbook.Save`): RAS on web saves it as the page does.
        hooks.saved = (info: { project?: boolean }) => {
            if (info && info.project) savedProject.saved = true;
        };
        anotherExcels(hooks, fs, job.js);
    };
    const chosen = new Set<string>();
    const books: GivenBooks = { hooks: {}, stamps: new Map(), tabbed: new Set(), renewed: new Map() };
    const savedProject = { saved: false };
    const printed: PrintRequest[] = [];
    const mapped = new Map((job.mapped ?? []).map((m) => [path.join(ROOT, m.path), m]));
    const world = new NodeWorld({ fs, out, env, argv, extra: { ras_book: bookAddon(Book, fs, held) }, loaded, mapped });
    return { fs, world, script, output, out, reportFile, eventsFile, chosen, savedProject, printed, books };
}

// ---------------------------------------------------------------------------- another Excel

/**
 * Starts another Excel of the program (`CreateObject("Excel.Application")`): a worker that runs
 * `ras-main.js --excel-instance <dir>` of the debug build `js` (`runExcelInstance`), with the
 * files of this one (asked for on `line`). `{ alive, kill }` of it. Set by the worker the program
 * runs in (worker.ts); none: the program cannot start one (as in the playground's tests).
 */
export type ExcelStarter = (o: { dir: string; env: Record<string, string> }, js: RunJob["js"], line: LineBuffers) => { alive(): boolean; kill(): void };
let excelStarter: ExcelStarter | null = null;
export function setExcelStarter(f: ExcelStarter | null) {
    excelStarter = f;
}

/**
 * The run time's hooks for the other Excels the program starts (`startExcel`), whose requests
 * of the files (`fs`, shared with them) are answered while it waits (`pause`) or is idle.
 */
function anotherExcels(hooks: Record<string, unknown>, fs: MemFs, js: RunJob["js"]) {
    const start = excelStarter;
    if (!start) return;
    const hub = new Hub();
    hooks.pause = (ms: number) => hub.wait(ms);
    hooks.startExcel = (o: { dir: string; env: Record<string, string> }) => start(o, js, hub.open(fsHandler(fs)));
}

/**
 * Another Excel of the program (RAS on web): `ras-main.js --excel-instance <dir>` of the debug
 * build `js`, with the files of the worker that started it (`line`; its own program kept here).
 * It goes on answering the program that started it (on timers) after this returns. Its output
 * goes to `out`. The exit code when it ended at once, else undefined.
 */
export function runExcelInstance(Book: WasmBookClass, js: RunJob["js"], o: { dir: string; env: Record<string, string> }, line: LineBuffers, out: (stream: "stdout" | "stderr", text: string) => void): number | undefined {
    if (!waiting) {
        allowWaiting();
        waiting = true;
    }
    const fs = new SharedFs(new Caller(line), DEBUG_DIR, ROOT);
    for (const f of js) fs.put(path.join(DEBUG_DIR, f.path), f.text);
    const script = `${DEBUG_DIR}/ras-main.js`;
    const env: Record<string, string> = { ...o.env, RAS_BOOK_ADDON: "ras_book", RAS_DIALOGS: "off", RAS_LANG: lang };
    const loaded = (id: string, exports: unknown) => {
        if (id !== `${DEBUG_DIR}/ras-runtime.js`) return;
        const hooks = (exports as { hooks: Record<string, unknown> }).hooks;
        hooks.instanceOfWorker = true;
        // (It can start others too: they share these files.)
        anotherExcels(hooks, fs, js);
    };
    const world = new NodeWorld({ fs, out, env, argv: [script, "--excel-instance", o.dir], extra: { ras_book: bookAddon(Book, fs) }, loaded });
    return world.start(script);
}

/** Calls `f` with `console` printing into `out` (as the program's standard output and error). */
function printing<T>(out: (stream: "stdout" | "stderr", text: string) => void, f: () => T): T {
    const c = console as unknown as Record<string, (...a: unknown[]) => void>;
    const saved: Record<string, (...a: unknown[]) => void> = {};
    for (const [name, stream] of [
        ["log", "stdout"],
        ["info", "stdout"],
        ["debug", "stdout"],
        ["warn", "stderr"],
        ["error", "stderr"],
    ] as const) {
        saved[name] = c[name];
        c[name] = (...a: unknown[]) => out(stream, `${formatConsole(a)}\n`);
    }
    try {
        return f();
    } finally {
        Object.assign(c, saved);
    }
}

export function runJob(Book: WasmBookClass, job: RunJob, onOutput?: (stream: "stdout" | "stderr", text: string) => void, ask?: Ask, forms?: FormChannel): RunResult {
    const { fs, world, script, output, out, reportFile, eventsFile } = prepare(Book, job, onOutput, ask, forms);
    const exitCode = printing(out, () => world.run(script));
    let report: unknown = null;
    if (fs.existsSync(reportFile)) {
        try {
            report = JSON.parse(fs.readFileSync(reportFile, "utf8") as string);
        } catch {
            report = null;
        }
    }
    const events: unknown[] = [];
    if (fs.existsSync(eventsFile)) {
        for (const line of (fs.readFileSync(eventsFile, "utf8") as string).split("\n")) {
            if (!line.trim()) continue;
            try {
                events.push(JSON.parse(line));
            } catch {
                // not an event
            }
        }
    }
    const savedBooks: RunResult["saved"] = [];
    for (const [rel, data] of fs.filesUnder(`${ROOT}/build/debug/workbooks`)) {
        savedBooks.push({ path: `build/debug/workbooks/${rel}`, data });
    }
    return { exitCode, output, report, events, saved: savedBooks };
}

// ---------------------------------------------------------------------------- the run mode

/** Where `ras-main.js --serve` writes the workbooks after each request. */
const SERVE_DIR = "/tmp/ras-serve";
/** Where the workbooks the page edited are put for the program (`ServeSession.put`). */
const EDIT_DIR = "/tmp/ras-edit";
/** What starts an answer of `ras-main.js --serve` on its standard output. */
const SERVE_MARK = "\u001eRAS ";

/** What the program answers a request with (`$rt.serve` of the run time). */
export interface ServeReply {
    id: number;
    ok: boolean;
    error?: { code: number; description: string; file: string | null; line: number };
    /** The errors the event handlers did not catch (the program goes on, as in Excel). */
    errors?: { handler: string; code: number; description: string; file: string | null; line: number }[];
    /** The sheet active and its selection, as the program left them. */
    where?: { sheet: string | null; cell: string | null; selection: string | null };
    /** The revision of the project's workbook (it changes with each change of its cells). */
    rev?: number;
    /** The revision of the state of the controls (their values, captions, items). */
    controlsRev?: number;
    cancel?: boolean;
    /** The `format` and `edit` requests: false when the edits are not ones made on the workbook itself. */
    taken?: boolean;
    /**
     * The `edit` request: why an edit was refused (an input rule), nothing being changed. The
     * `refresh` request the edit is told with answers it too, for an input rule that waited for
     * `@udf` functions: the edit is taken back then.
     */
    refused?: string;
    /** The `refresh` request: the revision of the workbook before the program was told of the cells the edits changed (`Change`). */
    refreshed?: number;
    snapshotError?: string;
    /** A reply that answers no request: the macros `Application.OnTime` asked for were called. */
    onTime?: boolean;
    /** The files the program wrote meanwhile (RAS on web; not those of the run time itself). */
    files?: WrittenFile[];
    /** The program saved the project's workbook (`ThisWorkbook.Save`; RAS on web). */
    saved?: boolean;
    /** The other workbooks the program left open, opened or changed since they were last told of (RAS on web). */
    opened?: OpenedBook[];
    /** The files given again with the request (`ServeSession.renew`) that the program has so now, by their paths. */
    renewed?: string[];
    /** The keys `Application.OnKey` was asked for (`ctrl+shift+A`): the `key` request presses one. */
    keys?: string[];
    /** The revision of the workbook's ribbon: its callbacks are to be called again when it changes (`IRibbonUI.Invalidate`). */
    ribbonRev?: number;
    /** The tab of the ribbon the program asked to show (`IRibbonUI.ActivateTab`; `mso:` and the `idMso` of Excel's). */
    ribbonTab?: string;
    /** The `ribbon` request: what the callbacks gave, by the keys of the calls. */
    values?: Record<string, unknown>;
    /** The sheets of the project's workbook the program printed meanwhile (`PrintOut`, `PrintPreview`; RAS on web). */
    prints?: PrintRequest[];
}

/**
 * A workbook the program left open: its path (POSIX), its file as the program changed it (null:
 * as its file is, or `same`: as the page was told last), and whether the program did not save that.
 */
export interface OpenedBook {
    path: string;
    bytes: Uint8Array | null;
    unsaved: boolean;
    same?: boolean;
}

/** A workbook the program has open, as the run time lists it (`snapshot.json`). */
interface ListedBook {
    file: string;
    project: boolean;
    rev: number;
    /** How many times the program activated it. */
    shows: number;
    source: string | null;
    visible: boolean;
    dirty: boolean;
}

/** A sheet printed: `how` "print" (`PrintOut`) or "preview" (`PrintPreview`, `PrintOut Preview:=True`), `pages` its pages `from` to `to` (1-based; `to` null: to the end). */
export interface PrintRequest {
    project?: boolean;
    sheet: string;
    how: "print" | "preview";
    pages?: { from: number; to: number | null } | null;
}

/** A file the program wrote (`SaveAs`, `SaveCopyAs`, `fs`, `Open … For Output`). */
export interface WrittenFile {
    /** Its path in the program's world. */
    path: string;
    bytes: Uint8Array;
    /** Written under a name chosen to save as (`GetSaveAsFilename`, `FileDialog`): the page downloads it. */
    chosen: boolean;
}

/** The project's workbook as the program has it after a request (when it changed). */
export interface ServeSnapshot {
    /** As a file (empty in the view mode, where the page asks for it when it needs it: `ServeSession.bytes`). */
    bytes: Uint8Array;
    /** The controls as the program has them (JSON, as `Book.controls` gives it), or null. */
    controls: string | null;
    /**
     * The view mode (RAS on web): what the page draws of the workbook, as JSON. `full`: all of
     * it (as `viewRunData` gives it, without `run`); else what changed since it was last given
     * (`{ sheets }`, which the page takes as `{ type: "patch" }`).
     */
    view?: { full: boolean; json: string };
}

/**
 * The view mode of a `ServeSession`: the workbook's name (the title of its page), whether it is
 * drawn as Excel draws it (RAS on web), and whether its page is in the run mode (false: its
 * design mode, where the objects are edited).
 */
export interface ServeView {
    name: string;
    excel: boolean;
    run: boolean;
    /**
     * RAS on web, whose page shows the workbook already when the program starts: the print of
     * the sheets it drew (`viewPrint`) and the sheet it shows. When the program's workbook was
     * drawn ahead with the same print (`drawAhead`) and that sheet is the active one, the page
     * is given only what the program changed of it at its start (`ServeSnapshot.view`, not
     * `full`), and stays as it is.
     */
    shown?: { print: string; sheet: string | null };
}

/**
 * The run mode of the book tab: `ras-main.js --serve`, kept running in this world. A request
 * (what is done on the sheet, as the page posts it) goes to its standard input; its answer is
 * what it writes on its standard output after the `SERVE_MARK`.
 */
/** The sheets of the program's workbook as they were before the page's edits changed them (`[[name, codeName], ...]`, for `refresh`), or null when they did not. */
function sheetsBefore(own: WasmBook): [string, string | null][] | null {
    const before = own.takeStructureEdited();
    return typeof before === "string" ? (JSON.parse(before) as [string, string | null][]) : null;
}

export class ServeSession {
    private readonly world: NodeWorld;
    private readonly fs: MemFs;
    private readonly out: (stream: "stdout" | "stderr", text: string) => void;
    private readonly print: (stream: "stdout" | "stderr", text: string) => void;
    private readonly input = new Map<string, ((...a: unknown[]) => void)[]>();
    private reply: ServeReply | null = null;
    /** What was printed of a line not ended yet. */
    private pending = "";
    private next = 1;
    private rev = -1;
    private controlsRev = -1;
    /** The exit code when the program ended (by itself), or null. */
    exited: number | null = null;
    /** Told when the program says what changed without being asked (`Application.OnTime`), with the workbook when it changed. */
    onTime: ((reply: ServeReply, snapshot: ServeSnapshot | null) => void) | null = null;
    private readonly chosen: Set<string>;
    private readonly savedProject: { saved: boolean };
    private readonly printed: PrintRequest[];
    /**
     * The view mode (RAS on web): the page is given what it draws of the project's workbook as
     * the program has it (`ServeSnapshot.view`), drawn here of the workbook itself, and no
     * file of it, which is written only when the page asks (`bytes`). Null: its file after each
     * request (the playground).
     */
    private readonly view: ServeView | null;
    /** The workbooks of the program, by the names the run time lists them under (`snapshot.json`). */
    private readonly held = new Map<string, WasmBook>();
    /** The other workbooks the page was told of (`opened`), and their revisions then. */
    private readonly told = new WeakMap<WasmBook, number>();
    /** The revisions at which they are as their files are (0 as they are opened; `renew`). */
    private readonly asFile = new WeakMap<WasmBook, number>();
    /** How many times the program had activated them, by their paths. */
    private readonly shows = new Map<string, number>();
    /** The run time's hooks for the workbooks open, and those read again. */
    private readonly books: GivenBooks;
    /** The workbook the page has the drawing of, and the sheet active then. */
    private viewed: WasmBook | null = null;
    private sheet: string | null = null;
    /** The file the drawings of the workbook are read from: the project's, then that of each edit the page made (`put`). */
    private drawings: Uint8Array = new Uint8Array(0);

    constructor(Book: WasmBookClass, job: RunJob, onOutput: (stream: "stdout" | "stderr", text: string) => void, ask?: Ask, forms?: FormChannel, files?: FileHost, view?: ServeView & { drawings: Uint8Array }) {
        this.out = onOutput;
        this.view = view ? { name: view.name, excel: view.excel, run: view.run, shown: view.shown } : null;
        if (view) this.drawings = view.drawings;
        // (The answers are not printed: they are taken from the lines written.)
        const print = (stream: "stdout" | "stderr", text: string) => (stream === "stdout" ? this.lines(text) : onOutput(stream, text));
        const p = prepare(Book, { ...job, kind: "serve" }, print, ask, forms, files, view ? this.held : undefined);
        this.world = p.world;
        this.fs = p.fs;
        this.chosen = p.chosen;
        this.savedProject = p.savedProject;
        this.printed = p.printed;
        this.books = p.books;
        this.fs.written = new Set();
        const input = this.input;
        const stdin = {
            setEncoding: () => stdin,
            on(event: string, f: (...a: unknown[]) => void) {
                input.set(event, [...(input.get(event) || []), f]);
                return stdin;
            },
            once(event: string, f: (...a: unknown[]) => void) {
                return stdin.on(event, f);
            },
            resume: () => stdin,
            pause: () => stdin,
        };
        this.world.process.stdin = stdin;
        this.print = print;
        const code = printing(print, () => this.world.start(p.script));
        if (code !== undefined) this.exited = this.world.finish(code);
    }

    private line(text: string) {
        const at = text.indexOf(SERVE_MARK);
        if (at < 0) {
            this.out("stdout", `${text}\n`);
            return;
        }
        if (at > 0) this.out("stdout", `${text.slice(0, at)}\n`);
        try {
            const reply = this.wrote(JSON.parse(text.slice(at + SERVE_MARK.length)) as ServeReply);
            if (reply.onTime === true) this.onTime?.(reply, this.snapshot(reply));
            else this.reply = reply;
        } catch {
            // (Not an answer after all.)
        }
    }

    /**
     * Hands the program a request; gives its answer, with the workbook when it changed.
     *
     * In the view mode, the page's edits are made in place as they are without a program
     * (`editLive`): an `edit` request `{ op: "edit", edits, changes }` (the page's edits, as
     * JSON) makes them on the workbook itself (RAS ROADMAP #77: every edit, cells typed into
     * and formats as cells inserted, sheets added or names given), then the program is told of
     * the cells whose contents they changed (`changes`, as `reload` takes them: its `Calculate`
     * and `Change` events); `undo` is the number to take them back with, which a `restore`
     * request `{ op: "restore", undo }` does (answering the number to make them again with).
     * `undo` is null when the program's handlers wrote to the workbook (no step of the page
     * takes that back). It answers `taken: false`, having done nothing, when it has no workbook
     * of its own (the page makes the edits on the file, then `reload`), and `refused` for an
     * edit refused (an input rule, one that cannot be made).
     *
     * Edits of the objects drawn over the sheets (a shape moved, sized, formatted, deleted; a
     * shape or a picture put) make the program read its shapes and controls of the workbook
     * again; edits of its sheets, of the cells inserted or deleted and of its names make it
     * find its sheets again in it (`refresh` with `structure`).
     */
    request(m: Record<string, unknown>): { reply: ServeReply; snapshot: ServeSnapshot | null; undo?: number | null } {
        const ended = (description: string): { reply: ServeReply; snapshot: null } => ({ reply: { id: 0, ok: false, error: { code: 0, description, file: null, line: 0 } }, snapshot: null });
        if (this.exited !== null) return ended(t(`プログラムが終了しました（終了コード ${this.exited}）。`, `The program ended (exit code ${this.exited}).`));
        let undo: number | null = null;
        let edited = false;
        // The number that takes back the cells typed into, until their input rules allowed them.
        let typed: number | null = null;
        const own = this.view ? this.own() : null;
        if (own && m.op === "restore" && typeof m.undo === "number") {
            // (Put back on the workbook itself; the program is told that it changed.)
            try {
                undo = own.restoreCells(m.undo);
            } catch (e) {
                return ended(String((e as Error).message || e));
            }
            edited = true;
            m = { op: "refresh", formats: true, objects: own.takeObjectsEdited(), structure: sheetsBefore(own) };
        } else if (m.op === "edit") {
            // (Made on the workbook itself.)
            if (!own || typeof m.edits !== "string") return { reply: { id: 0, ok: true, taken: false }, snapshot: null };
            let made: number;
            try {
                made = own.editCells(m.edits);
            } catch (e) {
                return { reply: { id: 0, ok: true, taken: false, refused: String((e as Error).message || e) }, snapshot: null };
            }
            undo = made;
            typed = made;
            edited = true;
            m = { op: "refresh", formats: true, changes: m.changes ?? [], objects: own.takeObjectsEdited(), structure: sheetsBefore(own) };
        }
        this.reply = null;
        const code = printing(this.print, () =>
            this.world.guard(() => {
                for (const f of this.input.get("data") || []) f(`${JSON.stringify({ ...m, id: this.next++ })}\n`);
            }),
        );
        if (code !== undefined) {
            this.exited = this.world.finish(code);
            if (this.reply === null) return ended(t(`プログラムが終了しました（終了コード ${this.exited}）。`, `The program ended (exit code ${this.exited}).`));
        }
        const reply: ServeReply = this.reply ?? { id: 0, ok: false, error: { code: 0, description: t("プログラムから応答がありませんでした。", "The program did not answer."), file: null, line: 0 } };
        if (own && typed !== null && typeof reply.refused === "string") {
            // An input rule that calls `@udf` functions refused what was typed once they had
            // run (the entry stayed on the workbook for them to read): it is taken back, as an
            // edit refused at once changes nothing.
            try {
                own.restoreCells(typed);
            } catch {
                // (Nothing to take back.)
            }
            return { reply: { id: 0, ok: true, taken: false, refused: reply.refused }, snapshot: null };
        }
        const snapshot = this.snapshot(reply);
        if (!this.view) return { reply, snapshot };
        const opened = this.opened(STARTS.has(String(m.op)));
        if (opened.length) reply.opened = opened;
        // (The edit is undone by its cells only when the handlers of its events wrote nothing.)
        if (edited && reply.refreshed !== reply.rev) undo = null;
        return { reply, snapshot, undo };
    }

    /** The project's workbook as the program has it (the view mode), once the run time listed it. */
    private own(): WasmBook | null {
        try {
            const list = JSON.parse(this.fs.readFileSync(`${SERVE_DIR}/snapshot.json`, "utf8") as string) as { books: { file: string; project: boolean }[] };
            const own = list.books.find((b) => b.project);
            return (own && this.held.get(own.file)) || null;
        } catch {
            return null;
        }
    }

    /**
     * Files the program was given that changed since (edited in their tabs, or saved by Excel):
     * what it reads from now on, the workbooks it has open of them read again. One it changed
     * itself and did not save stays as it is, unless the page was told of those changes and
     * took them into the file. Gives the paths of those the program has so.
     */
    renew(files: RenewedFile[]): string[] {
        const done: string[] = [];
        const list = this.listed();
        for (const f of files) {
            const key = f.path.toLowerCase();
            const had = list.find((b) => b.source !== null && this.fs.abs(b.source).toLowerCase() === key);
            const w = had && this.held.get(had.file);
            const told = f.stamp === null && w ? (this.told.get(w) ?? null) : null;
            this.fs.putLazy(f.path, f.bytes.length, () => f.bytes);
            if (f.stamp === null) this.books.tabbed.add(key);
            else {
                this.books.tabbed.delete(key);
                this.books.stamps.set(key, f.stamp);
            }
            let rev: number | false | null;
            try {
                rev = this.books.hooks.renewBook?.(toWin(f.path), told, !!f.unsaved) ?? null;
            } catch {
                // (Not a workbook that can be read: the program has the one it opened.)
                rev = false;
            }
            if (rev === false) continue;
            if (rev !== null) this.books.renewed.set(key, { rev, tab: f.stamp === null });
            done.push(f.path);
        }
        return done;
    }

    /** The workbooks the program had open after the last request. */
    private listed(): ListedBook[] {
        try {
            return (JSON.parse(this.fs.readFileSync(`${SERVE_DIR}/snapshot.json`, "utf8") as string) as { books: ListedBook[] }).books;
        } catch {
            return [];
        }
    }

    /** The other workbooks the program has open in a window, not told of yet, or (`changed`) changed or activated since. */
    private opened(changed: boolean): OpenedBook[] {
        const list: OpenedBook[] = [];
        try {
            for (const b of this.listed()) {
                const w = this.held.get(b.file);
                if (b.project || !b.source || !w) continue;
                const file = this.fs.abs(b.source);
                const key = file.toLowerCase();
                const again = this.books.renewed.get(key);
                if (again && this.told.get(w) === undefined) (again.tab ? this.told : this.asFile).set(w, again.rev);
                const shown = this.shows.get(key) !== b.shows;
                this.shows.set(key, b.shows);
                if (!b.visible) continue;
                const before = this.told.get(w);
                const same = before === b.rev;
                if (before !== undefined && (!changed || (same && !shown))) continue;
                // (Its revision is 0 as it is opened.)
                const asFile = b.rev === (this.asFile.get(w) ?? 0);
                list.push({ path: file, bytes: same || asFile ? null : w.toBytes(), unsaved: b.dirty, ...(same ? { same } : {}) });
                this.told.set(w, b.rev);
            }
            this.books.renewed.clear();
        } catch {
            // (None listed, or one that cannot be written.)
        }
        return list;
    }

    /** The project's workbook as a file, as the program has it now (the view mode: the page saves it, edits it); null when there is none. */
    bytes(): Uint8Array | null {
        const own = this.own();
        return own ? own.toBytes() : null;
    }

    /** All the page draws of the project's workbook as it is now (the view mode: the page is made again), in the run mode or not (`run`). */
    redraw(run: boolean): ServeSnapshot | null {
        const own = this.own();
        if (!own || !this.view) return null;
        this.view.run = run;
        return this.drawn(own, this.controls());
    }

    private controls(): string | null {
        const file = `${SERVE_DIR}/controls.json`;
        return this.fs.existsSync(file) ? (this.fs.readFileSync(file, "utf8") as string) : null;
    }

    private drawn(own: WasmBook, controls: string | null): ServeSnapshot {
        const json = own.viewData(this.view!.name, this.drawings, this.sheet ?? undefined, controls ?? undefined, this.view!.run, this.view!.excel);
        this.viewed = own;
        return { bytes: new Uint8Array(0), controls, view: { full: true, json } };
    }

    /**
     * Puts a file where the program can read it: the workbook the page edited, which the
     * `reload` request reads again (RAS on web). Its path.
     */
    put(name: string, bytes: Uint8Array): string {
        const file = `${EDIT_DIR}/${name}`;
        this.fs.mkdirSync(EDIT_DIR, { recursive: true });
        this.fs.writeFileSync(file, bytes);
        // (The workbook is read again from it: drawn of that file from now on.)
        if (this.view) this.drawings = bytes;
        return file;
    }

    /**
     * `reply` with the files the program wrote since the last reply (not the run time's own: the
     * workbooks for the page, the files under /tmp) and whether it saved the project's workbook.
     */
    private wrote(reply: ServeReply): ServeReply {
        const written = this.fs.written;
        if (written === null) return reply;
        this.fs.written = new Set();
        const files: WrittenFile[] = [];
        for (const file of written) {
            this.books.tabbed.delete(file.toLowerCase());
            if (file.startsWith("/tmp/") || (file.startsWith(`${DEBUG_DIR}/`) && !file.startsWith(`${DEBUG_DIR}/workbooks/`)) || !this.fs.existsSync(file)) continue;
            // (The project's workbook saved: the page saves it, as `saved` tells.)
            if (this.savedProject.saved && file.startsWith(`${DEBUG_DIR}/workbooks/`) && this.projectCopy(file)) continue;
            try {
                files.push({ path: file, bytes: new Uint8Array(this.fs.readFileSync(file) as Buffer), chosen: this.chosen.has(file) });
            } catch {
                // (A folder.)
            }
        }
        if (files.length) reply.files = files;
        if (this.savedProject.saved) {
            reply.saved = true;
            this.savedProject.saved = false;
        }
        if (this.printed.length) reply.prints = this.printed.splice(0);
        return reply;
    }

    /** Whether `file` is where the run time saves the project's workbook (build/debug/workbooks/<its name>). */
    private projectCopy(file: string): boolean {
        try {
            const list = JSON.parse(this.fs.readFileSync(`${SERVE_DIR}/snapshot.json`, "utf8") as string) as { books: { name?: string; project: boolean }[] };
            const own = list.books.find((b) => b.project);
            return !!own && !!own.name && path.basename(file).toLowerCase() === own.name.toLowerCase();
        } catch {
            return false;
        }
    }

    /** What the program printed on its standard output: its answers, and the rest (shown). */
    private lines(text: string) {
        this.pending += text;
        for (let i = this.pending.indexOf("\n"); i >= 0; i = this.pending.indexOf("\n")) {
            this.line(this.pending.slice(0, i));
            this.pending = this.pending.slice(i + 1);
        }
    }

    private snapshot(reply: ServeReply): ServeSnapshot | null {
        if (reply.rev === undefined) return null;
        const controlsRev = reply.controlsRev ?? this.controlsRev;
        if (this.view) {
            // The view mode: what the page draws, of the workbook itself. Only what changed
            // when the page has the drawing of this workbook at this sheet (the objects of the
            // sheets whose controls changed drawn again with it).
            const sheet = reply.where?.sheet ?? this.sheet;
            if (reply.rev === this.rev && controlsRev === this.controlsRev && sheet === this.sheet) return null;
            try {
                const own = this.own();
                if (!own) return null;
                const controls = this.controls();
                // (The first time: the page that shows the workbook as it was drawn ahead here.)
                const shown = this.viewed === null && this.rev < 0 ? this.view.shown : undefined;
                if (shown && (sheet === null || sheet === shown.sheet) && own.viewPrint() === shown.print) {
                    this.viewed = own;
                    this.sheet = sheet;
                }
                const same = own === this.viewed && sheet === this.sheet;
                this.rev = reply.rev;
                this.controlsRev = controlsRev;
                this.sheet = sheet;
                const excel = this.view.excel;
                const json = same ? own.viewChanges(controls ?? undefined, excel) : undefined;
                if (json !== undefined) return { bytes: new Uint8Array(0), controls, view: { full: false, json } };
                return this.drawn(own, controls);
            } catch (e) {
                reply.snapshotError = String((e as Error).message || e);
                return null;
            }
        }
        if (reply.rev === this.rev && controlsRev === this.controlsRev) return null;
        try {
            const list = JSON.parse(this.fs.readFileSync(`${SERVE_DIR}/snapshot.json`, "utf8") as string) as { books: { file: string; project: boolean }[] };
            const own = list.books.find((b) => b.project);
            if (!own) return null;
            const bytes = new Uint8Array(this.fs.readFileSync(`${SERVE_DIR}/${own.file}`) as Buffer);
            const controlsFile = `${SERVE_DIR}/controls.json`;
            const controls = this.fs.existsSync(controlsFile) ? (this.fs.readFileSync(controlsFile, "utf8") as string) : null;
            this.rev = reply.rev;
            this.controlsRev = controlsRev;
            return { bytes, controls };
        } catch {
            return null;
        }
    }
}
