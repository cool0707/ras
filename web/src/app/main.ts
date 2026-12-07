// RAS on web (spec §14.10.11): a macro-enabled workbook that `ras pack --web` wrote, opened and
// run in the browser. Its embedded sources are compiled here (the debug build, JavaScript) and the
// program runs in a worker on the stand-in for Excel, as the run mode of the playground's book tab
// runs it (`ras-main.js --serve`): what is done on the sheet raises its events, its buttons and
// controls run its macros, and the list of macros (Alt+F8) runs one by name. The workbook is
// saved with its VBA project, its ribbon and the embedded sources kept.
//
// The macros run only after the user enables them (the trust bar), and in a worker that the
// service worker (sw.js) gives a Content-Security-Policy without network access.

import init, { Book, compile, editBook, keepParts, rasVersion, readWeb, set_language as setLanguage, sheetControls, viewPage, viewRunPage } from "../../pkg/ras_wasm.js";
import type { RuntimeMessage } from "../../../editors/vscode/src/formRunner/protocol";
import { FormPanels } from "../forms";
import { lang, t, translatePage } from "../i18n";
import type { ServeReply, ServeSnapshot } from "../runtime/run";
import { $, answer, download, el, pick, showDialog } from "../ui";
import { versioned } from "../versioned";
import type { FromWorker, ToWorker } from "../worker";

/** What `readWeb` tells of a workbook. */
interface WebInfo {
    error?: string;
    embedded?: boolean;
    vba?: boolean;
    handwritten?: string[];
    files?: ({ path: string; text: string } | { path: string; bytes: number[] })[];
    manifest?: { project?: string; codepage?: number };
    ras?: string;
    sha256?: string;
    freshness?: { fresh: boolean; stale: string[]; edited: string[]; missing: string[]; handwritten: string[] };
}

/** The workbook open in the page. */
interface OpenBook {
    name: string;
    /** As it is now (the edits made with the macros disabled, what the program left in it). */
    bytes: Uint8Array;
    /** As it was read: the parts a save keeps (the embedded sources, the ribbon) come from it. */
    original: Uint8Array;
    /** Where it came from, where the browser can write it back (File System Access API). */
    handle: FileSystemFileHandle | null;
    web: WebInfo;
}

/** The program running (the macros enabled), as the playground's run mode of the book tab. */
interface Session {
    id: number;
    worker: Worker;
    /** The workbook as the program has it, its controls and the sheet it made active. */
    bytes: Uint8Array;
    controls: string | null;
    sheet: string | null;
    waiting: Map<number, (r: Extract<FromWorker, { type: "reply" }>) => void>;
    next: number;
    /** The errors to show on the page drawn again. */
    report: string[];
}

const TRUSTED = "ras-web:trusted";
const XLSM = "application/vnd.ms-excel.sheet.macroEnabled.12";

let wasmModule: WebAssembly.Module;
let book: OpenBook | null = null;
/** The macros of the open workbook: compiled (enabled) or not. */
let program: { js: { path: string; text: string }[]; entries: string[] } | null = null;
let session: Session | null = null;
let sessionIds = 0;
let formPanels: FormPanels | null = null;
let dirty = false;
const history: { undo: Uint8Array[]; redo: Uint8Array[] } = { undo: [], redo: [] };

// ---------------------------------------------------------------------------- the bars

let toastTimer = 0;
function toast(text: string) {
    const box = $("toast");
    box.textContent = text;
    box.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = window.setTimeout(() => (box.hidden = true), 5000);
}

/** The bar under the header: its text, its kind and its buttons (none: hidden). */
function notice(text: string | null, kind: "" | "error" | "ok" = "", buttons: HTMLElement[] = []) {
    const bar = $("notice");
    bar.hidden = text === null;
    bar.className = `notice${kind ? ` ${kind}` : ""}`;
    $("notice-text").textContent = text ?? "";
    $("notice-buttons").replaceChildren(...buttons);
}

function button(label: string, onclick: () => void, primary = false): HTMLButtonElement {
    const b = el("button", primary ? "primary" : undefined, label);
    b.type = "button";
    b.onclick = onclick;
    return b;
}

function print(text: string, stream: "stdout" | "stderr" = "stdout") {
    $("output").append(el("span", stream === "stderr" ? "stderr" : undefined, text));
    const out = $("output");
    out.scrollTop = out.scrollHeight;
}

function showOutput(on: boolean) {
    $("output-panel").hidden = !on;
    $("output-toggle").setAttribute("aria-pressed", String(on));
}

function setDirty(on: boolean) {
    dirty = on;
    renderTitle();
}

function renderTitle() {
    const name = book ? `${book.name}${dirty ? " *" : ""}` : "";
    $("book-name").textContent = book
        ? session
            ? t(`${name}（マクロ有効・実行モード）`, `${name} (macros enabled, run mode)`)
            : program
              ? t(`${name}（マクロ有効・編集モード）`, `${name} (macros enabled, edit mode)`)
              : name
        : "";
    document.title = book ? `${name} - RAS on web` : "RAS on web";
    $<HTMLButtonElement>("save").disabled = !book;
    $<HTMLButtonElement>("macros").disabled = !program;
}

// ---------------------------------------------------------------------------- opening

function trustedList(): string[] {
    try {
        const list = JSON.parse(localStorage.getItem(TRUSTED) || "[]");
        return Array.isArray(list) ? list.filter((x): x is string => typeof x === "string") : [];
    } catch {
        return [];
    }
}

function trust(sha: string) {
    const list = trustedList().filter((x) => x !== sha);
    list.push(sha);
    try {
        localStorage.setItem(TRUSTED, JSON.stringify(list.slice(-200)));
    } catch {
        // Then it is asked again next time.
    }
}

async function openFile(file: File, handle: FileSystemFileHandle | null = null) {
    if (dirty && !confirm(t(`${book?.name} の変更は保存されていません。破棄して ${file.name} を開きますか？`, `The changes to ${book?.name} are not saved. Discard them and open ${file.name}?`))) return;
    const bytes = new Uint8Array(await file.arrayBuffer());
    try {
        Book.fromBytes(bytes).free();
    } catch (e) {
        toast(t(`ブックを読み込めません: ${(e as Error).message}`, `Cannot read the workbook: ${(e as Error).message}`));
        return;
    }
    endSession(null, false);
    program = null;
    history.undo = [];
    history.redo = [];
    let web: WebInfo;
    try {
        web = JSON.parse(readWeb(bytes)) as WebInfo;
    } catch (e) {
        web = { error: String((e as Error).message || e) };
    }
    book = { name: file.name, bytes, original: bytes, handle, web };
    dirty = false;
    $("output").textContent = "";
    $("welcome").hidden = true;
    $("book-frames").hidden = false;
    renderTitle();
    renderBook();
    if (web.embedded && web.sha256 && trustedList().includes(web.sha256)) await enableMacros(false);
    else showTrustBar();
}

/** What the bar says of the workbook's macros before they are enabled. */
function showTrustBar() {
    const web = book?.web;
    if (!book || !web) return notice(null);
    if (web.error) {
        notice(t(`このブックのマクロは動かせません。埋め込まれたソースを読めません: ${web.error}`, `The macros of this workbook cannot run: the embedded sources cannot be read: ${web.error}`), "error");
        return;
    }
    if (!web.embedded) {
        if (web.vba)
            notice(
                t(
                    "このブックのマクロは Web では動きません。ras pack --web で書き込んだブックのマクロが動きます。マクロなしで表示しています。",
                    "The macros of this workbook do not run on the web: those of a workbook written with ras pack --web do. It is shown without its macros.",
                ),
            );
        else notice(null);
        return;
    }
    const lines = [t(`セキュリティの警告: このブックにはマクロが含まれています（RAS ${web.ras} が書き込んだソース）。信頼できるブックのときだけ有効にしてください。`, `Security warning: this workbook has macros (sources written by RAS ${web.ras}). Enable them only if you trust the workbook.`)];
    lines.push(...freshnessLines(web));
    const remember = el("input");
    remember.type = "checkbox";
    const label = el("label");
    label.append(remember, t("次からこのブックでは確認しない", "Don't ask again for this workbook"));
    notice(lines.join("\n"), "", [button(t("マクロを有効にする", "Enable macros"), () => void enableMacros(remember.checked), true), label]);
}

/** What the bar tells of how the VBA of the workbook stands to the embedded sources. */
function freshnessLines(web: WebInfo): string[] {
    const f = web.freshness;
    const lines: string[] = [];
    if (!f) return lines;
    const list = (xs: string[]) => xs.join(", ");
    if (f.stale.length)
        lines.push(t(`注意: 次のモジュールの VBA は、埋め込まれたソースと別の書き込みのものです（Excel で動くマクロと、ここで動くマクロが違います）: ${list(f.stale)}`, `Note: the VBA of these modules comes from another write than the embedded sources (the macros Excel runs differ from those that run here): ${list(f.stale)}`));
    if (f.edited.length) lines.push(t(`注意: 次のモジュールの VBA は、書き込みの後に Excel で編集されています（ここでは編集前のソースが動きます）: ${list(f.edited)}`, `Note: the VBA of these modules was edited in Excel after it was written (the sources before the edit run here): ${list(f.edited)}`));
    if (f.missing.length) lines.push(t(`注意: 埋め込まれたソースのモジュールがブックにありません: ${list(f.missing)}`, `Note: modules of the embedded sources are not in the workbook: ${list(f.missing)}`));
    if (f.handwritten.length) lines.push(t(`注意: 手書きの VBA のモジュールは Web では動きません: ${list(f.handwritten)}`, `Note: modules of hand-written VBA do not run on the web: ${list(f.handwritten)}`));
    return lines;
}

/** `ras.toml` of the embedded sources with `workbook` set to the workbook's name (where the run finds it). */
function withWorkbook(text: string, name: string): string {
    const line = `workbook = "${name.replace(/["\\]/g, "")}"`;
    const old = /^[ \t]*workbook[ \t]*=[^\r\n]*/m;
    if (old.test(text)) return text.replace(old, line);
    if (/^\[project\][^\n]*\n/m.test(text)) return text.replace(/^\[project\][^\n]*\n/m, (h) => `${h}${line}\n`);
    return `[project]\n${line}\n${text}`;
}

/** The code names of the sheets of `bytes` (what `Sheet1` and objects/Sheet1.ras refer to). */
function sheetCodeNames(bytes: Uint8Array): string[] {
    const sheets: string[] = [];
    const b = Book.fromBytes(bytes);
    try {
        const n = JSON.parse(b.call("sheetCount", "[]")) as number;
        for (let i = 0; i < n; i++) sheets.push((JSON.parse(b.call("sheetInfo", `[${i}]`)) as { codeName: string }).codeName);
    } finally {
        b.free();
    }
    return sheets;
}

/** The embedded sources compiled, then the program started (`Workbook_Open`). */
async function enableMacros(remember: boolean) {
    if (!book || !book.web.embedded || !book.web.files) return;
    // (Without the service worker's headers, the dialogs could not wait for their answers and the
    // worker would have no Content-Security-Policy: the macros do not run then.)
    if (!crossOriginIsolated) {
        notice(
            t("このページはまだマクロを動かす準備ができていません（強制再読み込みや開発者ツールの「キャッシュを無効にする」の後に起こります）。ページを再読み込みしてください。", "This page is not ready to run macros yet (this happens after a hard reload or with “Disable cache” in the developer tools). Reload the page."),
            "error",
            [button(t("再読み込み", "Reload"), () => location.reload())],
        );
        return;
    }
    const web = book.web;
    const texts = web.files!.filter((f): f is { path: string; text: string } => "text" in f);
    // (The program finds its workbook by ras.toml's `workbook`, which the embedding leaves out.)
    const toml = withWorkbook(tomlOf(book) ?? "", book.name);
    const input = {
        files: texts.filter((f) => f.path.endsWith(".ras") || /^forms\/[^/]+\.form\.json$/i.test(f.path)),
        toml,
        sheets: sheetCodeNames(book.bytes),
        sheetControls: JSON.parse(sheetControls(book.bytes)) ?? undefined,
        js: true,
    };
    const out = JSON.parse(compile(JSON.stringify(input))) as {
        diagnostics: { path: string | null; line: number; col: number; severity: string; code: string; message: string }[];
        js: { path: string; text: string }[] | null;
        entries: string[];
    };
    const errors = out.diagnostics.filter((d) => d.severity === "error");
    if (errors.length || !out.js) {
        const shown = errors.slice(0, 5).map((d) => `${d.path ?? ""}${d.path ? `:${d.line + 1}:${d.col + 1}: ` : ""}${d.code} ${d.message}`);
        notice(
            [
                t(
                    `このブックのマクロは、今の RAS on web（RAS ${rasVersion()}）ではコンパイルできません（RAS ${web.ras} が書き込みました）。新しい ras で ras pack --web し直すと直ります。マクロなしで表示しています。`,
                    `The macros of this workbook cannot be compiled by this RAS on web (RAS ${rasVersion()}; RAS ${web.ras} wrote them). Writing it again with ras pack --web of a newer ras fixes it. It is shown without its macros.`,
                ),
                ...shown,
            ].join("\n"),
            "error",
        );
        return;
    }
    if (remember && web.sha256) trust(web.sha256);
    program = { js: out.js, entries: out.entries };
    const warnings = freshnessLines(web);
    notice(warnings.length ? warnings.join("\n") : null);
    renderTitle();
    try {
        await startSession();
    } catch (e) {
        notice(t(`マクロを開始できませんでした: ${String((e as Error).message || e)}`, `Could not start the macros: ${String((e as Error).message || e)}`), "error");
        showOutput(true);
    }
}

// ---------------------------------------------------------------------------- the program

/** `ras.toml` of the embedded sources. */
function tomlOf(b: OpenBook): string | undefined {
    const f = b.web.files?.find((x) => x.path === "ras.toml");
    return f && "text" in f ? f.text : undefined;
}

/** The files of the run: the embedded sources, and the workbook where ras.toml says. */
function runFiles(b: OpenBook): { path: string; data: string | Uint8Array }[] {
    const files: { path: string; data: string | Uint8Array }[] = (b.web.files ?? []).map((f) => ("text" in f ? { path: f.path, data: f.path === "ras.toml" ? withWorkbook(f.text, b.name) : f.text } : { path: f.path, data: new Uint8Array(f.bytes) }));
    files.push({ path: b.name, data: b.bytes });
    return files;
}

/** The program started on the workbook as it is now (`ras-main.js --serve`). */
async function startSession() {
    if (!book || !program || session) return;
    const opened = book;
    const shared = new SharedArrayBuffer(8 + 65536);
    const forms = new SharedArrayBuffer(8 + 65536);
    formPanels?.end();
    formPanels = new FormPanels((action) => answer(forms, action), () => tomlOf(opened));
    const panels = formPanels;
    // (The page's own worker URL under app/: sw.js gives it the Content-Security-Policy of RAS on web.)
    const worker = new Worker(versioned("app/worker.js"), { type: "module" });
    const s: Session = { id: ++sessionIds, worker, bytes: opened.bytes, controls: null, sheet: null, waiting: new Map(), next: 1, report: [] };
    const started = new Promise<Extract<FromWorker, { type: "reply" }>>((resolve, reject) => {
        s.waiting.set(0, resolve);
        worker.onmessage = async (e: MessageEvent<FromWorker>) => {
            const m = e.data;
            if (m.type === "output") {
                print(m.text, m.stream);
            } else if (m.type === "dialog") {
                answer(shared, { value: await showDialog(m.dialog) });
            } else if (m.type === "form") {
                panels.receive(m.message as RuntimeMessage);
            } else if (m.type === "formWait") {
                panels.wait();
            } else if (m.type === "formPoll") {
                panels.poll();
            } else if (m.type === "onTime") {
                if (session === s) changed(s, m.reply, m.snapshot, null);
            } else if (m.type === "reply") {
                const done = s.waiting.get(m.id);
                s.waiting.delete(m.id);
                done?.(m);
            } else if (m.type === "failed") {
                reject(new Error(m.message));
                if (session === s) endSession(t(`マクロのプログラムが止まりました: ${m.message}`, `The program of the macros stopped: ${m.message}`));
            }
        };
        worker.onerror = (e) => {
            reject(new Error(e.message));
            if (session === s) endSession(t(`マクロのプログラムが止まりました: ${e.message}`, `The program of the macros stopped: ${e.message}`));
        };
    });
    worker.postMessage({ type: "serve", module: wasmModule, job: { kind: "serve", js: program.js, files: runFiles(opened), target: "" }, shared, forms, lang } satisfies ToWorker);
    let r: Extract<FromWorker, { type: "reply" }>;
    try {
        r = await started;
    } catch (e) {
        worker.terminate();
        panels.end();
        throw e;
    }
    const errors = runReport(r.reply);
    if (!r.reply.ok || r.exited) {
        worker.terminate();
        panels.end();
        throw new Error(errors.join("\n") || t("プログラムが終了しました。", "The program ended."));
    }
    // (Another workbook opened meanwhile.)
    if (book !== opened) {
        worker.terminate();
        panels.end();
        return;
    }
    const entries = (r.reply as ServeReply & { entries?: unknown }).entries;
    if (Array.isArray(entries) && program) program.entries = entries.filter((x): x is string => typeof x === "string");
    session = s;
    changed(s, r.reply, r.snapshot, null);
    s.report.push(...errors);
    renderTitle();
    renderBook();
}

/** What the program reported: the error that ended a request, those of its handlers. */
function runReport(reply: ServeReply): string[] {
    const at = (file: string | null, line: number) => (file ? t(`（${file}:${line}）`, ` (${file}:${line})`) : "");
    const runError = t("実行時エラー", "Run-time error");
    const list: string[] = [];
    if (!reply.ok && reply.error) list.push(`${runError} ${reply.error.code ? `${reply.error.code}: ` : ""}${reply.error.description}${at(reply.error.file, reply.error.line)}`);
    for (const e of reply.errors ?? []) list.push(`${e.handler}: ${runError} ${e.code}: ${e.description}${at(e.file, e.line)}`);
    if (reply.snapshotError) list.push(t(`ブックを書き出せませんでした: ${reply.snapshotError}`, `Could not write out the workbook: ${reply.snapshotError}`));
    return list;
}

/**
 * What a reply changed: the workbook as the program has it (then unsaved), the sheet it made
 * active. True when the page has to be drawn again (`frame`: the page to tell the errors
 * otherwise).
 */
function changed(s: Session, reply: ServeReply, snapshot: ServeSnapshot | null, frame: Window | null): boolean {
    const errors = runReport(reply);
    for (const e of errors) print(`${e}\n`, "stderr");
    const sheet = reply.where?.sheet ?? s.sheet;
    const redraw = !!snapshot || sheet !== s.sheet;
    if (snapshot) {
        if (s.controls !== null || s.bytes !== book?.bytes) setDirty(true);
        s.bytes = snapshot.bytes;
        s.controls = snapshot.controls;
    }
    s.sheet = sheet;
    if (redraw) {
        s.report.push(...errors);
        if (session === s) renderBook();
    } else if (errors.length && frame) {
        frame.postMessage({ type: "error", message: errors.join("\n") }, "*");
    } else if (errors.length) {
        toast(errors.join("\n"));
    }
    return redraw;
}

/** A request to the program (what was done on the sheet, a macro run from the list). */
function request(s: Session, req: Record<string, unknown>): Promise<Extract<FromWorker, { type: "reply" }>> {
    const n = s.next++;
    return new Promise((resolve) => {
        s.waiting.set(n, resolve);
        s.worker.postMessage({ type: "request", id: n, request: req } satisfies ToWorker);
    });
}

/**
 * The program stopped (the run mode left, another workbook, an error). What it did to the
 * workbook stays in it, as a macro's changes stay in Excel's.
 */
function endSession(message: string | null, render = true) {
    const s = session;
    if (!s) return;
    session = null;
    s.worker.terminate();
    formPanels?.end();
    if (book && s.bytes !== book.bytes) {
        book.bytes = s.bytes;
        history.undo = [];
        history.redo = [];
    }
    if (message) print(`${message}\n`);
    renderTitle();
    if (render) renderBook();
}

async function runMacro() {
    if (!program) return;
    const entries = program.entries;
    if (!entries.length) {
        toast(t("このブックには、一覧から実行できるマクロがありません。", "This workbook has no macros to run from the list."));
        return;
    }
    const i = await pick(t("マクロ", "Macros"), entries.map((e) => ({ label: e })));
    if (i === undefined) return;
    if (!session) await startSession();
    const s = session;
    if (!s) return;
    const r = await request(s, { op: "run", entry: entries[i] });
    if (session !== s) return;
    if (r.exited) {
        endSession(t("マクロのプログラムが終了しました。", "The program of the macros ended."));
        return;
    }
    changed(s, r.reply, r.snapshot, null);
}

// ---------------------------------------------------------------------------- the workbook's page

/** The page drawn again, made under the one shown: it takes its place when it is drawn. */
let incoming: HTMLIFrameElement | null = null;

function renderBook() {
    if (!book) return;
    let html: string;
    try {
        html = session ? viewRunPage(session.bytes, book.name, book.bytes, session.sheet ?? undefined, session.controls ?? undefined) : viewPage(book.bytes, book.name, undefined, "", true);
    } catch (e) {
        html = `<p style="font-family:sans-serif">${t("ブックを表示できません", "Cannot show the workbook")}: ${String((e as Error).message).replace(/[<&]/g, (c) => (c === "<" ? "&lt;" : "&amp;"))}</p>`;
    }
    const shown = $<HTMLIFrameElement>("book");
    incoming?.remove();
    incoming = null;
    if (!shown.srcdoc || !shown.offsetParent) {
        shown.srcdoc = html;
        return;
    }
    const next = shown.cloneNode(false) as HTMLIFrameElement;
    next.removeAttribute("id");
    next.classList.add("incoming");
    next.addEventListener(
        "load",
        () => {
            if (incoming !== next) return;
            incoming = null;
            const focused = document.activeElement === shown;
            shown.remove();
            next.id = "book";
            next.classList.remove("incoming");
            if (focused) next.contentWindow?.focus();
        },
        { once: true },
    );
    next.srcdoc = html;
    incoming = next;
    shown.after(next);
}

function frameOf(source: MessageEventSource | null): Window | null {
    const shown = $<HTMLIFrameElement>("book").contentWindow;
    if (source && source === shown) return shown;
    if (source && incoming && source === incoming.contentWindow) return incoming.contentWindow;
    return null;
}

/** An edit made with the macros not running: on the workbook's bytes, as a step to undo. */
function edit(ops: unknown) {
    if (!book) return;
    const bytes = editBook(book.bytes, JSON.stringify(ops));
    const shownOnly = Array.isArray(ops) && ops.length > 0 && ops.every((o) => (o as { op?: unknown }).op === "view");
    if (!shownOnly) {
        history.undo.push(book.bytes);
        if (history.undo.length > 50) history.undo.shift();
        history.redo = [];
        setDirty(true);
    }
    book.bytes = bytes;
    renderBook();
}

/** What the workbook's page posts (as `{ rasView: message }`). */
async function bookMessage(m: { type?: string; ops?: unknown; url?: string; run?: unknown; [key: string]: unknown }, frame: Window) {
    const fail = (message: string) => frame.postMessage({ type: "error", message }, "*");
    if (m.type === "link") {
        if (typeof m.url === "string" && /^(https?:\/\/|mailto:)/i.test(m.url)) window.open(m.url, "_blank", "noopener,noreferrer");
        return;
    }
    if (m.type === "ready") {
        // With the macros enabled, the ribbon has the switch of the run mode.
        if (program) {
            frame.postMessage({ type: "events", on: true, run: !!session, session: session?.id }, "*");
            if (session && session.report.length) fail(session.report.splice(0).join("\n"));
        }
        return;
    }
    if (m.type === "mode") {
        if (m.run === true) {
            if (session) return frame.postMessage({ type: "idle" }, "*");
            try {
                await startSession();
            } catch (e) {
                fail(String((e as Error).message || e));
            }
        } else if (session) {
            endSession(t("実行モードを終了しました（マクロが変えたブックはそのまま残ります）。", "Left run mode (what the macros changed stays in the workbook)."));
        } else {
            frame.postMessage({ type: "idle" }, "*");
        }
        return;
    }
    if (m.type === "run") {
        const s = session;
        if (!s) return fail(t("実行モードではありません。", "Not in run mode."));
        const { type: _type, id, ...req } = m;
        const r = await request(s, req);
        if (session !== s) return;
        if (r.exited) {
            endSession(t("マクロのプログラムが終了しました。編集モードに戻ります。", "The program of the macros ended. Back to edit mode."));
            return;
        }
        if (!changed(s, r.reply, r.snapshot, frame)) frame.postMessage({ type: "runDone", id, cancel: r.reply.cancel === true }, "*");
        return;
    }
    if (session) return fail(t("実行モードでは編集できません。リボンの右端のスイッチで「編集」モードに切り替えてください。", "You cannot edit in run mode. Switch to edit mode with the switch at the right end of the ribbon."));
    if (m.type === "event") {
        return fail(
            program
                ? t("マクロは実行モードで動きます。リボンの右端のスイッチで「実行」モードに切り替えてください。", "The macros run in run mode. Switch to run mode with the switch at the right end of the ribbon.")
                : t("このブックのマクロは有効になっていません。", "The macros of this workbook are not enabled."),
        );
    }
    if (m.type === "undo" || m.type === "redo") {
        if (!book) return;
        const [from, to] = m.type === "redo" ? [history.redo, history.undo] : [history.undo, history.redo];
        const bytes = from.pop();
        if (!bytes) return fail(m.type === "redo" ? t("やり直す操作はありません。", "Nothing to redo.") : t("元に戻す操作はありません。", "Nothing to undo."));
        to.push(book.bytes);
        book.bytes = bytes;
        setDirty(true);
        renderBook();
        return;
    }
    try {
        if (m.type === "sheet") {
            const s = m as unknown as { action: string; sheet: string; name?: string; codeName?: string; color?: string | null; before?: string; after?: string };
            if (s.action === "remove" && !confirm(t(`シート「${s.sheet}」を削除しますか？`, `Delete the sheet "${s.sheet}"?`))) return frame.postMessage({ type: "idle" }, "*");
            const ops: unknown[] = [{ op: "sheet", action: s.action, sheet: s.sheet, name: s.name ?? "", codeName: s.action === "add" ? (s.codeName ?? "") : "", before: s.before ?? "", after: s.after ?? "" }];
            if (s.action === "add" && s.name && s.color) ops.push({ op: "tabColor", sheet: s.name, color: s.color });
            edit(ops);
        } else if (m.type === "edit") {
            edit(m.ops ?? []);
        }
    } catch (e) {
        fail(String((e as Error).message || e));
    }
}

// ---------------------------------------------------------------------------- saving

/** The workbook as it is saved: as it is now, with the parts of the file it was read from kept. */
function savedBytes(): Uint8Array | null {
    if (!book) return null;
    const now = session ? session.bytes : book.bytes;
    return keepParts(book.original, now);
}

async function saveBook(as = false) {
    if (!book) return;
    let bytes: Uint8Array | null;
    try {
        bytes = savedBytes();
    } catch (e) {
        toast(t(`保存できませんでした: ${(e as Error).message}`, `Could not save: ${(e as Error).message}`));
        return;
    }
    if (!bytes) return;
    const picker = (window as unknown as { showSaveFilePicker?: (o: unknown) => Promise<FileSystemFileHandle> }).showSaveFilePicker;
    try {
        let handle = as ? null : book.handle;
        if (!handle && picker) {
            handle = await picker({ suggestedName: book.name, types: [{ description: t("Excel マクロ有効ブック", "Excel Macro-Enabled Workbook"), accept: { [XLSM]: [".xlsm"] } }] });
        }
        if (handle) {
            const w = await (handle as unknown as { createWritable(): Promise<{ write(d: BufferSource): Promise<void>; close(): Promise<void> }> }).createWritable();
            await w.write(bytes as BufferSource);
            await w.close();
            book.handle = handle;
            book.name = handle.name;
        } else {
            download(book.name, bytes, XLSM);
        }
    } catch (e) {
        if ((e as Error).name === "AbortError") return;
        toast(t(`保存できませんでした: ${(e as Error).message}`, `Could not save: ${(e as Error).message}`));
        return;
    }
    setDirty(false);
    toast(t(`${book.name} を保存しました`, `Saved ${book.name}`));
}

// ---------------------------------------------------------------------------- the page

async function chooseFile() {
    const opener = (window as unknown as { showOpenFilePicker?: (o: unknown) => Promise<FileSystemFileHandle[]> }).showOpenFilePicker;
    if (!opener) return $("file").click();
    try {
        const [handle] = await opener({ types: [{ description: t("Excel ブック", "Excel workbooks"), accept: { [XLSM]: [".xlsm", ".xltm"], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] } }] });
        await openFile(await handle.getFile(), handle);
    } catch (e) {
        if ((e as Error).name !== "AbortError") toast(String((e as Error).message || e));
    }
}

/** The page cross-origin isolated by sw.js (which also gives the worker its policy). */
async function isolate() {
    if (crossOriginIsolated || !("serviceWorker" in navigator) || !window.isSecureContext) return;
    try {
        const reg = await navigator.serviceWorker.register("sw.js");
        if (navigator.serviceWorker.controller) return;
        const last = Number(localStorage.getItem("ras-isolate"));
        if (last && Math.abs(Date.now() - last) < 10_000) return;
        localStorage.setItem("ras-isolate", String(Date.now()));
        await navigator.serviceWorker.ready;
        if (reg.active) location.reload();
    } catch {
        // Then the macros do not run (enableMacros says so).
    }
}

async function main() {
    translatePage();
    void isolate();
    const response = fetch(versioned("ras_wasm_bg.wasm"));
    wasmModule = await (WebAssembly.compileStreaming ? WebAssembly.compileStreaming(response) : response.then((r) => r.arrayBuffer()).then((b) => WebAssembly.compile(b)));
    await init({ module_or_path: wasmModule });
    setLanguage(lang);
    renderTitle();
    $("open").onclick = () => void chooseFile();
    $("welcome-open").onclick = () => void chooseFile();
    $("save").onclick = () => void saveBook();
    $("macros").onclick = () => void runMacro();
    $("output-toggle").onclick = () => showOutput($("output-panel").hidden);
    $("output-close").onclick = () => showOutput(false);
    $("output-clear").onclick = () => ($("output").textContent = "");
    $<HTMLInputElement>("file").onchange = (e) => {
        const input = e.target as HTMLInputElement;
        const file = input.files?.[0];
        input.value = "";
        if (file) void openFile(file);
    };
    window.addEventListener("message", (e) => {
        const frame = frameOf(e.source);
        if (!frame) return;
        const m = e.data && (e.data as { rasView?: unknown }).rasView;
        if (m && typeof m === "object") bookMessage(m as Parameters<typeof bookMessage>[0], frame).catch((err) => frame.postMessage({ type: "error", message: String((err as Error).message || err) }, "*"));
    });
    document.addEventListener("keydown", (e) => {
        const mod = e.ctrlKey || e.metaKey;
        if (mod && !e.altKey && e.key.toLowerCase() === "o") {
            e.preventDefault();
            void chooseFile();
        } else if (mod && !e.altKey && e.key.toLowerCase() === "s") {
            e.preventDefault();
            void saveBook(e.shiftKey);
        } else if (e.altKey && e.key === "F8") {
            e.preventDefault();
            void runMacro();
        }
    });
    // A workbook dropped on the page.
    const body = document.body;
    body.addEventListener("dragover", (e) => {
        if (!e.dataTransfer?.types.includes("Files")) return;
        e.preventDefault();
        body.classList.add("dragging");
    });
    body.addEventListener("dragleave", (e) => {
        if (e.relatedTarget === null) body.classList.remove("dragging");
    });
    body.addEventListener("drop", (e) => {
        body.classList.remove("dragging");
        const file = e.dataTransfer?.files[0];
        if (!file) return;
        e.preventDefault();
        void openFile(file);
    });
    // The workbook opened from the system (an installed page's file handler).
    const launch = (window as unknown as { launchQueue?: { setConsumer(f: (p: { files: FileSystemFileHandle[] }) => void): void } }).launchQueue;
    launch?.setConsumer(async (p) => {
        const handle = p.files[0];
        if (handle) await openFile(await handle.getFile(), handle);
    });
    window.addEventListener("beforeunload", (e) => {
        if (dirty) e.preventDefault();
    });
}

main().catch((e) => {
    notice(t(`ページを開始できませんでした: ${String((e as Error).message || e)}`, `Could not start the page: ${String((e as Error).message || e)}`), "error");
});
