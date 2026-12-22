// The worker the playground runs programs in, so that a long or endless run does not stop the
// page (it is terminated instead). It is given the compiled WebAssembly module and a run.
//
// Dialogs: when the page is cross-origin isolated (see sw.js), the worker waits on a shared
// buffer while the page shows the dialog; otherwise they get the answers `ras run` gives.

import init, { Book, compile, drawAhead, readAhead, recordBook, recordForm, setFontDigits, set_language as setLanguage, sheetControls } from "../pkg/ras_wasm.js";
import { setLang } from "./i18n";
import { waitAnswered } from "./runtime/channel";
import { runExcelInstance, runJob, ServeSession, setExcelStarter, type Ask, type Dialog, type FileHost, type FormChannel, type RenewedFile, type RunJob, type ServeReply, type ServeSnapshot, type ServeView, type WasmBookClass } from "./runtime/run";
import type { LineBuffers } from "./runtime/channel";
import { ProcessExit } from "./runtime/node";

/**
 * `shared`: the dialogs' answers; `forms`: what the user does on the forms (both as `asker` lays
 * them out); `lang`: the page's display language ("ja" / "en").
 */
export type ToWorker =
    | { type: "run"; module: WebAssembly.Module; job: RunJob; shared: SharedArrayBuffer | null; forms: SharedArrayBuffer | null; lang: string }
    /** The run mode of the book tab: the program started (`ras-main.js --serve`), then its `start` request. */
    /**
     * `view`: the page is given what it draws of the workbook, not its file (RAS on web, `ServeSession`'s
     * view mode): `name` the workbook's, `drawings` the file its drawings are read from, `run`
     * whether its page is in the run mode.
     */
    /** `open: false`: the program is started without opening the workbook (`Workbook_Open` is not raised: RAS on web started it again with the sources edited). */
    | { type: "serve"; module: WebAssembly.Module; job: RunJob; shared: SharedArrayBuffer | null; forms: SharedArrayBuffer | null; lang: string; files?: boolean; view?: ServeView & { drawings: Uint8Array }; open?: boolean }
    /**
     * What was done on the sheet in run mode (`$rt.serve`'s requests). `file`: a workbook put
     * where the program reads it first (`ServeSession.put`), its path given to the request as
     * `request.file` (RAS on web's `reload`). `renew`: files given to the program that changed
     * since, given again first (`ServeSession.renew`; the reply's `renewed`).
     */
    | { type: "request"; id: number; request: Record<string, unknown>; file?: { name: string; bytes: Uint8Array }; renew?: RenewedFile[] }
    /** The view mode: the project's workbook as a file, as the program has it now (answered by `bytes`). */
    | { type: "bytes"; id: number }
    /** The view mode: all the page draws of the workbook as it is now (answered by `view`). */
    | { type: "view"; id: number; run: boolean }
    /** The widths of the digits of fonts the page measured (`{ name: em }` as JSON): the printed pages worked out with them. */
    | { type: "fontDigits"; digits: string }
    /**
     * A step of RAS on web's edits' recording, worked out here not to keep the page waiting (a
     * second or more for a large workbook): the workbook `bytes` as the macros left it, as
     * `recordBook` takes it of the workbook as it was opened (`base`) and the file of the step
     * before (`last`). Answered by `recorded`. This worker runs no program.
     */
    | { type: "record"; id: number; module: WebAssembly.Module; lang: string; base: Uint8Array; last: Uint8Array | null; bytes: Uint8Array }
    /**
     * Made ready ahead of `serve` (RAS on web, as the workbook is shown, before its macros are
     * enabled): the wasm module started, and the workbook `bytes` read (`readAhead`), which the
     * program opening the same file then takes. `compile`: its embedded sources compiled too
     * (what `compile` takes, but the controls of its sheets and `js`, added here), answered by
     * `compiled`. `name`: the workbook drawn too, as the page drew it (`drawAhead`; `digits`:
     * the widths of the fonts' digits the page told, as `fontDigits`), so that the program
     * gives the page only what it changes of it at its start (`ServeView.shown`).
     */
    | { type: "prepare"; module: WebAssembly.Module; lang: string; bytes: Uint8Array; compile?: Record<string, unknown>; name?: string; digits?: string | null }
    /**
     * From the worker of a program: be another Excel it started (`CreateObject("Excel.Application")`,
     * `runExcelInstance`), with the files of that worker (`line`). `alive[0]` is set to 0 when it ends.
     */
    | { type: "instance"; module: WebAssembly.Module; lang: string; js: RunJob["js"]; dir: string; env: Record<string, string>; line: LineBuffers; alive: SharedArrayBuffer };
export type FromWorker =
    | { type: "output"; stream: "stdout" | "stderr"; text: string }
    | { type: "dialog"; dialog: Dialog }
    /**
     * A file dialog of the program (RAS on web, `FileHost`): `open` answered with the files chosen
     * (`[{ name, size, id }]`), a folder (`{ folder, files }`) or false,
     * `saveAs` with the name; `read` with the bytes of the file `id`, from `offset` (as many as
     * fit; `answerBytes`).
     */
    | { type: "files"; ask: "open"; title: string | null; filter: string | null; multiSelect: boolean; folder: boolean }
    | { type: "files"; ask: "saveAs"; title: string | null; filter: string | null; initial: string | null }
    | { type: "files"; ask: "read"; id: number; offset: number }
    /** A form's state for the page to draw (spec §14.10.7). */
    | { type: "form"; message: unknown }
    /** The run waits for what the user does next on the forms. */
    | { type: "formWait" }
    | { type: "formPoll" }
    | { type: "done"; result: ReturnType<typeof runJob>; ms: number }
    /** The sources `prepare` was given, compiled (`compile`'s answer as JSON); null when they could not be. */
    | { type: "compiled"; out: string | null }
    | { type: "failed"; message: string }
    /**
     * The answer of a request of the run mode (`id`: the request's; 0 for `start`). `file`: the
     * file of the program's workbook, when the request edited the objects drawn over its sheets.
     */
    | { type: "reply"; id: number; reply: ServeReply; snapshot: ServeSnapshot | null; exited?: boolean; undo?: number | null }
    | { type: "bytes"; id: number; bytes: Uint8Array | null; error?: string }
    | { type: "view"; id: number; snapshot: ServeSnapshot | null; error?: string }
    /** What the macros `Application.OnTime` asked for did between the requests of the run mode. */
    | { type: "onTime"; reply: ServeReply; snapshot: ServeSnapshot | null }
    /** The step of the recording (`record`): `line` none when nothing changed; `form` the file in the form the next takes as `last`. */
    | { type: "recorded"; id: number; line: string | null; form: Uint8Array | null; error?: string }
    /**
     * Start another Excel the program started (`CreateObject("Excel.Application")`): a worker of
     * this script, posted `instance` (the page starts it: excels.ts). `endExcel`: end it (`Quit`).
     * A worker it started asks the same of the page.
     */
    | { type: "startExcel"; id: number; instance: Extract<ToWorker, { type: "instance" }> }
    | { type: "endExcel"; id: number };

const post = (m: FromWorker, transfer: Transferable[] = []) => (self as unknown as Worker).postMessage(m, transfer);

/** The shared buffer: [0] the state (0 waiting, 1 answered), [1] the length of the answer's JSON, then its bytes. */
function asker(shared: SharedArrayBuffer): Ask {
    const state = new Int32Array(shared, 0, 2);
    const bytes = new Uint8Array(shared, 8);
    return (dialog) => {
        Atomics.store(state, 0, 0);
        post({ type: "dialog", dialog });
        waitAnswered(state);
        const text = new TextDecoder().decode(bytes.slice(0, state[1]));
        const answer = JSON.parse(text) as { value: number | string | false | null };
        return answer.value === null ? undefined : answer.value;
    };
}

/** The file dialogs answered by the page (RAS on web), on the dialogs' shared buffer. */
function fileHost(shared: SharedArrayBuffer): FileHost {
    const state = new Int32Array(shared, 0, 2);
    const bytes = new Uint8Array(shared, 8);
    const wait = (m: FromWorker) => {
        Atomics.store(state, 0, 0);
        post(m);
        waitAnswered(state);
        return bytes.slice(0, state[1]);
    };
    const json = (m: FromWorker) => JSON.parse(new TextDecoder().decode(wait(m))) as { value: unknown };
    return {
        open: (d) => json({ type: "files", ask: "open", ...d }).value as ReturnType<FileHost["open"]>,
        saveAs: (d) => json({ type: "files", ask: "saveAs", ...d }).value as string | false,
        read: (id, offset) => wait({ type: "files", ask: "read", id, offset }),
    };
}

/** The forms are drawn by the page: their states are posted, the user's actions waited for. */
function formChannel(shared: SharedArrayBuffer): FormChannel {
    const state = new Int32Array(shared, 0, 2);
    const bytes = new Uint8Array(shared, 8);
    return {
        send: (message) => post({ type: "form", message }),
        receive: () => {
            Atomics.store(state, 0, 0);
            post({ type: "formWait" });
            waitAnswered(state);
            return JSON.parse(new TextDecoder().decode(bytes.slice(0, state[1])));
        },
        // What the user has done, without waiting for more (DoEvents with a modeless form shown).
        poll: () => {
            Atomics.store(state, 0, 0);
            post({ type: "formPoll" });
            waitAnswered(state);
            return JSON.parse(new TextDecoder().decode(bytes.slice(0, state[1])));
        },
    };
}

let session: ServeSession | null = null;
/** The other Excels the program started (their ids). */
let excelIds = 0;

/**
 * The wasm module started, in the page's language: the run time's messages (`globalThis.RAS_LANG`,
 * which crates/ras-compiler/src/js reads), the stand-in's and this worker's own.
 */
async function start(m: { module: WebAssembly.Module; lang: string }) {
    // (Once: made ready ahead, `prepare`.)
    if (started) return started;
    started = begin(m);
    return started;
}
let started: Promise<void> | null = null;

async function begin(m: { module: WebAssembly.Module; lang: string }) {
    const lang = m.lang === "ja" ? "ja" : "en";
    (globalThis as { RAS_LANG?: string }).RAS_LANG = lang;
    setLang(lang);
    await init({ module_or_path: m.module });
    setLanguage(lang);
    // Another Excel the program starts: a worker of this script that the page starts (this one,
    // waiting for it, could not), told what it is (`instance`).
    setExcelStarter((o, js, line) => {
        const alive = new Int32Array(new SharedArrayBuffer(4));
        alive[0] = 1;
        const id = ++excelIds;
        post({ type: "startExcel", id, instance: { type: "instance", module: m.module, lang, js, dir: o.dir, env: o.env, line, alive: alive.buffer as SharedArrayBuffer } });
        return {
            alive: () => Atomics.load(alive, 0) === 1,
            kill: () => {
                alive[0] = 0;
                post({ type: "endExcel", id });
            },
        };
    });
}

/**
 * This worker is another Excel of a program (`instance`): it runs until the program quits it
 * (its `process.exit`, from a timer) or ends.
 */
async function instance(m: Extract<ToWorker, { type: "instance" }>) {
    const alive = new Int32Array(m.alive);
    const end = () => {
        Atomics.store(alive, 0, 0);
        self.close();
    };
    // (`Quit` ends it with `process.exit()`, thrown out of a timer of the run time.)
    self.addEventListener("error", (e) => {
        e.preventDefault();
        if (!(e.error instanceof ProcessExit)) post({ type: "output", stream: "stderr", text: `${String((e.error && e.error.stack) || e.message)}\n` });
        end();
    });
    self.addEventListener("unhandledrejection", (e) => {
        e.preventDefault();
        end();
    });
    await start(m);
    const out = (stream: "stdout" | "stderr", text: string) => {
        // (Its `debug.print` goes nowhere, as in Excel; its errors are told.)
        if (stream === "stderr") post({ type: "output", stream, text });
    };
    const c = console as unknown as Record<string, (...a: unknown[]) => void>;
    c.error = c.warn = (...a: unknown[]) => out("stderr", `${a.map(String).join(" ")}\n`);
    c.log = c.info = c.debug = () => {};
    const code = runExcelInstance(Book as unknown as WasmBookClass, m.js, { dir: m.dir, env: m.env }, m.line, out);
    if (code !== undefined) end();
}

function reply(id: number, request: Record<string, unknown>, renew: RenewedFile[] = []) {
    const renewed = renew.length ? session!.renew(renew) : [];
    const r = session!.request(request);
    if (renewed.length) r.reply.renewed = renewed;
    post({ type: "reply", id, ...r, exited: session!.exited !== null }, r.snapshot ? [r.snapshot.bytes.buffer] : []);
}

const message = (err: unknown) => String((err && (err as Error).message) || err);

self.onmessage = async (e: MessageEvent<ToWorker>) => {
    const m = e.data;
    if (m.type === "request") {
        try {
            reply(m.id, m.file ? { ...m.request, file: session!.put(m.file.name, m.file.bytes) } : m.request, m.renew);
        } catch (err) {
            post({ type: "reply", id: m.id, reply: { id: 0, ok: false, error: { code: 0, description: String((err && (err as Error).message) || err), file: null, line: 0 } }, snapshot: null });
        }
        return;
    }
    if (m.type === "bytes") {
        try {
            const bytes = session!.bytes();
            post({ type: "bytes", id: m.id, bytes }, bytes ? [bytes.buffer] : []);
        } catch (err) {
            post({ type: "bytes", id: m.id, bytes: null, error: message(err) });
        }
        return;
    }
    if (m.type === "prepare") {
        try {
            await start(m);
        } catch {
            if (m.compile) post({ type: "compiled", out: null });
            return;
        }
        if (m.compile) {
            let out: string | null = null;
            try {
                out = compile(JSON.stringify({ ...m.compile, sheetControls: JSON.parse(sheetControls(m.bytes)) ?? undefined, js: true }));
            } catch {
                // (Compiled by the page.)
            }
            post({ type: "compiled", out });
        }
        try {
            readAhead(m.bytes);
            if (m.name !== undefined) {
                if (m.digits) setFontDigits(m.digits);
                drawAhead(m.name, true);
            }
        } catch {
            // (Read when the program opens it; drawn when the page asks.)
        }
        return;
    }
    if (m.type === "record") {
        try {
            await start(m);
            const form = recordForm(m.bytes);
            const line = recordBook(m.base, m.last ?? undefined, form) ?? null;
            post({ type: "recorded", id: m.id, line, form }, [form.buffer]);
        } catch (err) {
            post({ type: "recorded", id: m.id, line: null, form: null, error: message(err) });
        }
        return;
    }
    if (m.type === "fontDigits") {
        try {
            setFontDigits(m.digits);
        } catch {
            // (Worked out as before.)
        }
        return;
    }
    if (m.type === "view") {
        try {
            post({ type: "view", id: m.id, snapshot: session!.redraw(m.run) });
        } catch (err) {
            post({ type: "view", id: m.id, snapshot: null, error: message(err) });
        }
        return;
    }
    if (m.type === "serve") {
        try {
            await start(m);
            const output = (stream: "stdout" | "stderr", text: string) => post({ type: "output", stream, text });
            // `files`: the file dialogs answered by the page (RAS on web), on the dialogs' buffer.
            const files = m.files && m.shared ? fileHost(m.shared) : undefined;
            session = new ServeSession(Book as unknown as WasmBookClass, m.job, output, m.shared ? asker(m.shared) : undefined, m.forms ? formChannel(m.forms) : undefined, files, m.view);
            session.onTime = (r, snapshot) => post({ type: "onTime", reply: r, snapshot }, snapshot ? [snapshot.bytes.buffer] : []);
            reply(0, { op: "start", open: m.open !== false });
        } catch (err) {
            post({ type: "failed", message: String((err && (err as Error).stack) || err) });
        }
        return;
    }
    if (m.type === "instance") {
        await instance(m);
        return;
    }
    if (m.type !== "run") return;
    try {
        await start(m);
        const started = performance.now();
        const result = runJob(
            Book as unknown as WasmBookClass,
            m.job,
            (stream, text) => post({ type: "output", stream, text }),
            m.shared ? asker(m.shared) : undefined,
            m.forms ? formChannel(m.forms) : undefined,
        );
        post({ type: "done", result, ms: performance.now() - started }, result.saved.map((s) => s.data.buffer));
    } catch (err) {
        post({ type: "failed", message: String((err && (err as Error).stack) || err) });
    }
};
