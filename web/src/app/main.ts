// RAS on web (spec §14.10.11): a macro-enabled workbook that `ras pack --web` wrote, opened and
// run in the browser. Its embedded sources are compiled here (the debug build, JavaScript) and the
// program runs in a worker on the stand-in for Excel, as the run mode of the playground's book tab
// runs it (`ras-main.js --serve`): what is done on the sheet raises its events, its buttons and
// controls run its macros, and the list of macros (Alt+F8) runs one by name. While it runs, the
// page's edits are made on the workbook it runs on (typed in, or made on the file and read again),
// without stopping it. The workbook is saved with its VBA project, its ribbon, its drawings and
// the embedded sources kept.
//
// The macros run only after the user enables them (the trust bar), and in a worker that the
// service worker (sw.js) gives a Content-Security-Policy without network access.

import init, { compile, editBook, editLive, forgetLive, keepParts, liveBytes, liveBytesUnchecked, prepareLive, rasVersion, readWeb, release, setFontDigits, set_language as setLanguage, sheetCodeNames, sheetControls, takeEditPatch, takeLiveData, takeLiveFile, undoLive, viewPageData, viewPageFirst, viewPageOf, viewPageSheets, viewRunData } from "../../pkg/ras_wasm.js";
import type { RuntimeMessage } from "../../../editors/vscode/src/formRunner/protocol";
import { FormPanels } from "../forms";
import { lang, t, translatePage } from "../i18n";
import type { PrintRequest, ServeReply, ServeSnapshot, WrittenFile } from "../runtime/run";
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
    /** Counted: each workbook opened has its own. */
    id: number;
    name: string;
    /**
     * As it is now, as a file; while the program runs, the file of the last edit made on the
     * page: what the program does not write (its drawings, its VBA project) comes from it, its
     * cells from the program (`current`). Without the program, what was typed into the cells
     * since is not in it (`typed`): `settle` writes it.
     */
    bytes: Uint8Array;
    /**
     * Cells were typed into since `bytes` was read or written: the edits are kept in the workbook
     * the page's wasm has open (`editLive`), not in a file, which is written only when it is
     * needed (`settle`: to save, for an edit of another kind, to enable the macros).
     */
    typed: boolean;
    /** Where it came from, where the browser can write it back (File System Access API). */
    handle: FileSystemFileHandle | null;
    web: WebInfo;
}

/** The program running (the macros enabled), as the playground's run mode of the book tab. */
interface Session {
    id: number;
    worker: Worker;
    /**
     * The workbook as the program had it when its file was last taken (`fresh`), its controls
     * and the sheet it made active. The program's worker gives what the page draws of the
     * workbook, not its file: `stale` when the workbook changed since `bytes` (`changes` counts).
     */
    bytes: Uint8Array;
    stale: boolean;
    changes: number;
    controls: string | null;
    sheet: string | null;
    waiting: Map<number, (r: Extract<FromWorker, { type: "reply" }>) => void>;
    /** What the worker is asked besides the program's requests (the file, the page's data), by number. */
    asked: Map<number, (m: Extract<FromWorker, { type: "bytes" | "view" }> | null) => void>;
    /** The file being taken, while it is. */
    taking: Promise<void> | null;
    /** The timer of the file taken once the workbook is left alone for a while. */
    idle: number;
    /** The worker stopped by itself (an error): it answers nothing more. */
    dead: boolean;
    /** The pages asked of the worker, counted: only the last one is drawn. */
    redraws: number;
    /** Nothing was drawn of the program's workbook yet (what `Workbook_Open` left is not a change of the user's). */
    first: boolean;
    /** The file the program's workbook was just read again from (`reload`), when nothing changed it since: `changed` keeps it as its file. */
    same: Uint8Array | null;
    next: number;
    /** The errors to show on the page drawn again. */
    report: string[];
    /** The keys the program's `Application.OnKey` takes (`ctrl+shift+A`): the sheet's page tells when one is pressed. */
    keys: string[];
    /**
     * The workbook's ribbon: what its callbacks gave (null: to be asked again, as the program's
     * `Invalidate` asks) and what the user changed of its controls (a toggle pressed, an item
     * chosen; the page takes back what a callback answers again), whether its `onLoad` was called, the revision the program told last.
     */
    ribbon: { values: Record<string, unknown> | null; local: Record<string, unknown>; loaded: boolean; rev: number };
    /** The sheets the program printed (`PrintOut`, `PrintPreview`), for the page drawn to print once it is ready. */
    prints: PrintRequest[];
}

const TRUSTED = "ras-web:trusted";
const XLSM = "application/vnd.ms-excel.sheet.macroEnabled.12";

let wasmModule: WebAssembly.Module;
let book: OpenBook | null = null;
let bookIds = 0;
/** The macros of the open workbook: compiled (enabled) or not. */
let program: { js: { path: string; text: string }[]; entries: string[] } | null = null;
let session: Session | null = null;
let sessionIds = 0;
let formPanels: FormPanels | null = null;
let dirty = false;
/**
 * What the sheet's page keeps when it is drawn again (the tab of the ribbon, where it was
 * scrolled to…): it cannot keep it itself (the frame is sandboxed, without storage), so it
 * posts it here, and it is given to the next page drawn (`window.RAS_VIEW_STATE`).
 */
let viewState: unknown = null;
/**
 * The workbook as it was before each edit (as a file), to undo and redo. What the macros change
 * (a macro run, a button clicked, the handler of an event other than `Change`) clears them, as
 * a macro clears Excel's.
 */
const history: { undo: Step[]; redo: Step[] } = { undo: [], redo: [] };
/**
 * A step to undo: the workbook as it was, as a file; or the number of an edit made in place
 * (`kept`: `inPlace`), which `undoInPlace` takes back, on the workbook kept open or, while the
 * program runs, on the program's (its worker keeps it; the steps are dropped when the program
 * starts and ends).
 */
type Step = { bytes: Uint8Array } | { kept: number };

/** The steps to undo and to redo dropped (those of the workbook kept open too). */
function clearHistory(which: "all" | "redo" = "all") {
    const steps = which === "all" ? [...history.undo, ...history.redo] : history.redo;
    forgetKept(steps);
    if (which === "all") history.undo = [];
    history.redo = [];
}

/**
 * The workbook's file with what was typed into its cells since it was read (`typed`), written
 * now: before anything that takes the file (saving, an edit of another kind, the macros).
 */
function settle(unchecked = false): Uint8Array {
    if (!book) throw new Error("no workbook");
    if (book.typed) {
        const was = book.bytes;
        // (`unchecked`: written without being read back, which takes most of the time for a
        // large workbook: before an edit made on it at once. Read back when next asked for.)
        book.bytes = unchecked ? liveBytesUnchecked(was) : liveBytes(was);
        book.typed = unchecked;
        // (The sheets still to be read are read of the same workbook.)
        if (filling && filling.bytes === was) filling.bytes = book.bytes;
    }
    return book.bytes;
}
/** While the program runs: the run mode of the page (what is done raises its events), else its design mode (the objects are edited). */
let running = true;
/** The files of the edits handed to the program (`reload`), counted. */
let editFiles = 0;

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
}

// ---------------------------------------------------------------------------- the busy circle

/**
 * The circle shown over the workbook while a long task runs (a workbook read and drawn, saved,
 * its macros compiled). Most of them run on the page's thread, which draws nothing meanwhile:
 * the circle turns all the same (an animation of `transform`, which the browser runs apart from
 * the page), once it was painted before the task starts (`busy`).
 */
let busyCount = 0;
function busyOn(text = "") {
    // (A task within another one keeps what the first one says, unless it says something.)
    if (text || !busyCount) $("busy-text").textContent = text;
    busyCount++;
    $("busy").hidden = false;
}
function busyOff() {
    busyCount = Math.max(0, busyCount - 1);
    if (!busyCount) $("busy").hidden = true;
}
/** Once what was shown is painted (before a task that keeps the page's thread). */
const painted = () => new Promise<void>((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));
/** `task` run with the circle shown (painted first). */
async function busy<T>(task: () => T | Promise<T>, text = ""): Promise<T> {
    busyOn(text);
    try {
        await painted();
        return await task();
    } finally {
        busyOff();
    }
}
/** How long a task goes on before the circle is shown: what is done sooner shows none. */
const BUSY_AFTER = 1000;
/** `task` (one that waits, the page staying free: the program's worker) with the circle shown once it takes a while. */
async function busyLater<T>(task: Promise<T>, after = BUSY_AFTER): Promise<T> {
    let on = false;
    const timer = window.setTimeout(() => {
        on = true;
        busyOn();
    }, after);
    try {
        return await task;
    } finally {
        clearTimeout(timer);
        if (on) busyOff();
    }
}
/**
 * How long the last task of each kind that keeps the page's thread took (`busyWhenSlow`): no
 * timer shows the circle while such a task runs, so it is shown before the task, when the one
 * before took a while.
 */
const tookLast = new Map<string, number>();
/**
 * `task` (of the kind `kind`: an edit made on the workbook's file, an undo of one), which keeps
 * the page's thread: with the circle shown when the last one of its kind took a while (the
 * first: when the workbook is large), else as it is, without the frame the circle costs.
 */
async function busyWhenSlow<T>(kind: string, task: () => T | Promise<T>): Promise<T> {
    const last = tookLast.get(kind);
    const slow = last !== undefined ? last >= BUSY_AFTER : (book?.bytes.length ?? 0) > 4_000_000;
    const from = performance.now();
    try {
        return slow ? await busy(task) : await task();
    } finally {
        tookLast.set(kind, performance.now() - from);
    }
}
/**
 * The page of the workbook being made (`renderBook`), with the circle shown when it takes a
 * while to say it is ready (parsing a large workbook's page does): at most a minute.
 */
let busyFrame: { frame: Window | null; timer: number; shown: number; on: boolean } | null = null;
function busyUntilReady(frame: Window | null) {
    if (busyFrame) {
        busyFrame.frame = frame;
        return;
    }
    const b = { frame, timer: 0, shown: 0, on: false };
    b.shown = window.setTimeout(() => {
        b.on = true;
        busyOn();
    }, BUSY_AFTER / 2);
    b.timer = window.setTimeout(() => readyFrame(b.frame), 60000);
    busyFrame = b;
}
function readyFrame(frame: Window | null) {
    const b = busyFrame;
    if (!b || (frame !== b.frame && frame !== null)) return;
    clearTimeout(b.timer);
    clearTimeout(b.shown);
    busyFrame = null;
    if (b.on) busyOff();
}

// ---------------------------------------------------------------------------- the ファイル menu

/** The ribbon's ファイル menu, opened under its tab (`x`, `y` in the workbook's page `frame`). */
function openFileMenu(frame: Window, x: number, y: number) {
    const box = $("file-menu");
    const iframe = [...document.querySelectorAll("iframe")].find((f) => f.contentWindow === frame);
    const at = iframe?.getBoundingClientRect();
    const item = (label: string, key: string, act: () => void, disabled = false) => {
        const b = el("button", "file-item");
        b.type = "button";
        b.setAttribute("role", "menuitem");
        b.append(el("span", "file-label", label));
        if (key) b.append(el("span", "file-key", key));
        b.disabled = disabled;
        b.onclick = () => {
            closeFileMenu();
            act();
        };
        return b;
    };
    const sep = () => el("div", "file-sep");
    const items: HTMLElement[] = [
        item(t("開く…", "Open…"), "Ctrl+O", () => void chooseFile()),
        item(t("保存", "Save"), "Ctrl+S", () => void saveBook(), !book),
        item(t("名前を付けて保存…", "Save As…"), "Ctrl+Shift+S", () => void saveBook(true), !book),
        item(t("印刷…", "Print…"), "Ctrl+P", () => frame.postMessage({ type: "print", sheet: null, how: "preview", pages: null }, "*"), !book),
        sep(),
        item(t("マクロ…", "Macros…"), "Alt+F8", () => void runMacro(), !program),
    ];
    if (macroFiles.size) items.push(item(t(`マクロが作ったファイル（${macroFiles.size}）…`, `Files the macros made (${macroFiles.size})…`), "", () => void downloadFiles()));
    items.push(
        item($("output-panel").hidden ? t("出力を表示", "Show Output") : t("出力を隠す", "Hide Output"), "", () => showOutput($("output-panel").hidden)),
        sep(),
        item(t("プレイグラウンド", "Playground"), "", () => window.open("./", "_blank", "noopener")),
    );
    box.replaceChildren(...items);
    box.hidden = false;
    const left = (at?.left ?? 0) + x;
    const top = (at?.top ?? 0) + y + 2;
    box.style.left = `${Math.max(4, Math.min(left, window.innerWidth - box.offsetWidth - 4))}px`;
    box.style.top = `${Math.max(4, Math.min(top, window.innerHeight - box.offsetHeight - 4))}px`;
    (box.querySelector("button:not(:disabled)") as HTMLElement | null)?.focus();
}

function closeFileMenu() {
    const box = $("file-menu");
    if (box.hidden) return;
    box.hidden = true;
}

function setDirty(on: boolean) {
    dirty = on;
    renderTitle();
}

function renderTitle() {
    const name = book ? `${book.name}${dirty ? " *" : ""}` : "";
    $("book-name").textContent = book
        ? session
            ? running
                ? t(`${name}（マクロ有効・実行モード）`, `${name} (macros enabled, run mode)`)
                : t(`${name}（マクロ有効・デザイン モード）`, `${name} (macros enabled, design mode)`)
            : program
              ? t(`${name}（マクロ有効・停止中）`, `${name} (macros enabled, stopped)`)
              : name
        : "";
    // (The URL first: the browser keeps the title of the page's URL in its history, which is
    // then the workbook's own, not that of the page for every workbook.)
    showInUrl(book ? book.name : null);
    document.title = book ? `${name} - RAS on web` : "RAS on web";
}

/**
 * The workbook open in the page's URL (`?book=<name>`, the page's other parameters kept), so
 * that the browser's history and the address bar's suggestions tell the workbooks apart. The
 * entry is replaced, not added: Back does not go to another workbook. (Opened from the URL
 * again, the page asks for the workbook: the file is not kept.)
 */
function showInUrl(name: string | null) {
    try {
        const url = new URL(location.href);
        if (name) url.searchParams.set("book", name);
        else url.searchParams.delete("book");
        if (url.href !== location.href) window.history.replaceState(window.history.state, "", url);
    } catch {
        // (A page that cannot change its URL keeps it.)
    }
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
    busyOn(t(`${file.name} を開いています…`, `Opening ${file.name}…`));
    try {
        await painted();
        await readFile(file, handle);
    } finally {
        busyOff();
    }
}

async function readFile(file: File, handle: FileSystemFileHandle | null) {
    const bytes = new Uint8Array(await file.arrayBuffer());
    // (Read as the page draws it: a file that cannot be read is refused before the workbook open
    // is left, and the page drawn first is drawn of what was read.)
    let data: string;
    try {
        // (The sheet shown first with its cells, the others read once it is drawn: `filling`.)
        data = viewPageFirst(bytes, file.name, true);
    } catch (e) {
        toast(t(`ブックを読み込めません: ${(e as Error).message}`, `Cannot read the workbook: ${(e as Error).message}`));
        return;
    }
    void endSession(null, false, false);
    program = null;
    clearHistory();
    macroFiles.clear();
    chosenFiles = [];
    renderFiles();
    viewState = null;
    let web: WebInfo;
    try {
        web = JSON.parse(readWeb(bytes)) as WebInfo;
    } catch (e) {
        web = { error: String((e as Error).message || e) };
    }
    // Packed by an earlier version whose page the site keeps: opened there (as that version compiles it).
    const page = pageFor(web);
    if (page && (await handOver(page, file.name, bytes, handle))) return;
    book = { id: ++bookIds, name: file.name, bytes, typed: false, handle, web };
    prepared = { bytes, data };
    dirty = false;
    $("output").textContent = "";
    $("welcome").hidden = true;
    $("book-frames").hidden = false;
    renderTitle();
    renderBook();
    if (web.embedded && web.sha256 && trustedList().includes(web.sha256)) await enableMacros(false);
    else showTrustBar();
}

// ---------------------------------------------------------------------------- the pages of the versions

/**
 * The pages of RAS on web of the earlier versions the site keeps (`app/versions.json`, made where
 * the site is built: web/scripts/versions.mjs): by the minor version, the page (from app/).
 */
let versions: Record<string, { version: string; page: string }> = {};
const minorOf = (v: string) => v.split(".").slice(0, 2).join(".");

async function loadVersions() {
    try {
        const r = await fetch("app/versions.json", { cache: "no-cache" });
        if (r.ok) versions = ((await r.json()) as { versions?: typeof versions }).versions ?? {};
    } catch {
        // (None: the page of this version only.)
    }
}

/** The page of the version that packed the workbook (its manifest.json's `ras`), when it is not this one and the site keeps it. */
function pageFor(web: WebInfo): string | null {
    if (!web.embedded || !web.ras) return null;
    const v = minorOf(web.ras);
    if (v === minorOf(rasVersion())) return null;
    return versions[v]?.page ?? null;
}

const HANDOVER_DB = "ras-web";
const HANDOVER = "handover";

function handoverDb(): Promise<IDBDatabase> {
    return new Promise((resolve, reject) => {
        const open = indexedDB.open(HANDOVER_DB, 1);
        open.onupgradeneeded = () => open.result.createObjectStore(HANDOVER);
        open.onsuccess = () => resolve(open.result);
        open.onerror = () => reject(open.error);
    });
}

/** A workbook handed to another version's page (`page`, from app/): kept for it (same origin), then that page opened. False if it cannot be. */
async function handOver(page: string, name: string, bytes: Uint8Array, handle: FileSystemFileHandle | null): Promise<boolean> {
    try {
        const db = await handoverDb();
        const key = crypto.randomUUID();
        await new Promise<void>((resolve, reject) => {
            const tx = db.transaction(HANDOVER, "readwrite");
            tx.objectStore(HANDOVER).put({ name, bytes, handle, at: Date.now() }, key);
            tx.oncomplete = () => resolve();
            tx.onerror = () => reject(tx.error);
        });
        db.close();
        dirty = false;
        location.assign(`app/${page}${location.search}#open=${key}`);
        return true;
    } catch {
        return false;
    }
}

/** The workbook another version's page handed to this one (`#open=<key>`), taken out of where it was kept. */
async function takeHandedOver(key: string): Promise<{ name: string; bytes: Uint8Array; handle: FileSystemFileHandle | null } | null> {
    try {
        const db = await handoverDb();
        const got = await new Promise<{ name: string; bytes: Uint8Array; handle: FileSystemFileHandle | null; at: number } | undefined>((resolve, reject) => {
            const tx = db.transaction(HANDOVER, "readwrite");
            const store = tx.objectStore(HANDOVER);
            const req = store.get(key);
            req.onsuccess = () => {
                // (Taken once; and what was left there by a page that did not open, dropped.)
                store.delete(key);
                resolve(req.result);
            };
            tx.onerror = () => reject(tx.error);
        });
        db.close();
        return got ? { name: got.name, bytes: got.bytes, handle: got.handle ?? null } : null;
    } catch {
        return null;
    }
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
function codeNames(bytes: Uint8Array): string[] {
    return JSON.parse(sheetCodeNames(bytes)) as string[];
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
    const of = book;
    const out = (await busy(() => {
        const input = {
            files: texts.filter((f) => f.path.endsWith(".ras") || /^forms\/[^/]+\.form\.json$/i.test(f.path)),
            toml,
            sheets: codeNames(settle()),
            sheetControls: JSON.parse(sheetControls(of.bytes)) ?? undefined,
            js: true,
        };
        return JSON.parse(compile(JSON.stringify(input)));
    }, t("マクロを準備しています…", "Preparing the macros…"))) as {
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
    if (book !== of) return;
    try {
        await busy(() => startSession(), t("マクロを開始しています…", "Starting the macros…"));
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
    if (ending) await ending;
    if (!book || !program || session) return;
    const opened = book;
    // (The program runs on the workbook's file: with what was typed into it. The steps to undo
    // of the workbook kept open are not the program's.)
    settle();
    clearHistory();
    const shared = new SharedArrayBuffer(8 + 65536);
    const forms = new SharedArrayBuffer(8 + 65536);
    formPanels?.end();
    formPanels = new FormPanels((action) => answer(forms, action), () => tomlOf(opened));
    const panels = formPanels;
    // (The page's own worker URL under app/: sw.js gives it the Content-Security-Policy of RAS on web.)
    const worker = new Worker(versioned("app/worker.js"), { type: "module" });
    const s: Session = { id: ++sessionIds, worker, bytes: opened.bytes, stale: false, changes: 0, controls: null, sheet: null, waiting: new Map(), asked: new Map(), taking: null, idle: 0, dead: false, redraws: 0, first: true, same: null, next: 1, report: [], keys: [], ribbon: { values: null, local: {}, loaded: false, rev: 0 }, prints: [] };
    const started = new Promise<Extract<FromWorker, { type: "reply" }>>((resolve, reject) => {
        s.waiting.set(0, resolve);
        worker.onmessage = async (e: MessageEvent<FromWorker>) => {
            const m = e.data;
            if (m.type === "output") {
                print(m.text, m.stream);
            } else if (m.type === "dialog") {
                answer(shared, { value: await showDialog(m.dialog) });
            } else if (m.type === "files") {
                await fileDialog(shared, m);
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
            } else if (m.type === "bytes" || m.type === "view") {
                const done = s.asked.get(m.id);
                s.asked.delete(m.id);
                done?.(m);
            } else if (m.type === "failed") {
                s.dead = true;
                reject(new Error(m.message));
                if (session === s) void endSession(t(`マクロのプログラムが止まりました: ${m.message}`, `The program of the macros stopped: ${m.message}`));
            }
        };
        worker.onerror = (e) => {
            s.dead = true;
            reject(new Error(e.message));
            if (session === s) void endSession(t(`マクロのプログラムが止まりました: ${e.message}`, `The program of the macros stopped: ${e.message}`));
        };
    });
    // (`view`: the worker gives what the page draws of the workbook as the program has it, and
    // its file only when it is asked for.)
    worker.postMessage({ type: "serve", module: wasmModule, job: { kind: "serve", js: program.js, files: runFiles(opened), target: "" }, shared, forms, lang, files: true, view: { name: opened.name, excel: true, run: true, drawings: opened.bytes } } satisfies ToWorker);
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
    running = true;
    const redrawn = changed(s, r.reply, r.snapshot, null);
    renderTitle();
    // (Drawn once: with the workbook as the program left it, when it gave it.)
    if (!redrawn) {
        s.report.push(...errors);
        renderBook();
    }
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
 * otherwise). `edited`: the reply of an edit made on the page (it does not clear the steps to
 * undo, as what the macros did does).
 */
function changed(s: Session, reply: ServeReply, snapshot: ServeSnapshot | null, frame: Window | null, edited = false): boolean {
    if (reply.files) for (const f of reply.files) wrote(f);
    const sheetPage = () => (session === s ? $<HTMLIFrameElement>("book").contentWindow : null);
    const keys = reply.keys;
    if (Array.isArray(keys) && keys.join("\n") !== s.keys.join("\n")) {
        s.keys = keys;
        sheetPage()?.postMessage({ type: "keys", keys }, "*");
    }
    // The program asked for the ribbon's callbacks again (`Invalidate`), or for one of its tabs.
    const invalid = reply.ribbonRev !== undefined && reply.ribbonRev !== s.ribbon.rev;
    if (invalid) {
        s.ribbon.rev = reply.ribbonRev!;
        s.ribbon.values = null;
    }
    if (invalid || reply.ribbonTab) sheetPage()?.postMessage({ type: "ribbonState", values: s.ribbon.values, tab: reply.ribbonTab ?? null }, "*");
    // `ThisWorkbook.Save`: saved as the page saves it, once the workbook is as the program left it.
    if (reply.saved && session === s) setTimeout(() => void saveBook(false, true), 0);
    const errors = runReport(reply);
    for (const e of errors) print(`${e}\n`, "stderr");
    if (reply.prints?.length) s.prints.push(...reply.prints);
    const sheet = reply.where?.sheet ?? s.sheet;
    const redraw = !!snapshot || sheet !== s.sheet;
    const same = s.same;
    s.same = null;
    if (snapshot) {
        if (!edited) clearHistory();
        if (edited || !s.first) setDirty(true);
        s.first = false;
        s.changes++;
        clearTimeout(s.idle);
        if (same) {
            // (Read again from a file, and nothing changed since: its file is that one.)
            s.bytes = same;
            s.stale = false;
        } else {
            // Its file is the worker's to give: taken when it is needed, or once the workbook
            // is left alone for a while, so that it is here should the worker stop.
            s.stale = true;
            s.idle = window.setTimeout(() => {
                if (session === s) void fresh(s);
            }, IDLE_MS);
        }
        s.controls = snapshot.controls;
    }
    s.sheet = sheet;
    if (redraw) {
        s.report.push(...errors);
        if (session === s) {
            const view = snapshot?.view;
            if (view && !view.full) showPatch(s, view.json);
            else renderBook(view ? view.json : null);
        }
    } else if (errors.length && frame) {
        frame.postMessage({ type: "error", message: errors.join("\n") }, "*");
    } else if (errors.length) {
        toast(errors.join("\n"));
    }
    if (session === s) flushPrints();
    return redraw;
}

/** The sheets the program printed, printed by the page drawn once it is ready. */
function flushPrints() {
    const s = session;
    if (!s || !s.prints.length || !drawn || !drawn.ready || !drawn.frame) return;
    for (const p of s.prints.splice(0)) drawn.frame.postMessage({ type: "print", sheet: p.sheet, how: p.how, pages: p.pages ?? null }, "*");
}

/**
 * A request to the program (what was done on the sheet, a macro run from the list); `file`: a
 * workbook put where the program reads it, its path given as `req.file`.
 */
function request(s: Session, req: Record<string, unknown>, file?: { name: string; bytes: Uint8Array }): Promise<Extract<FromWorker, { type: "reply" }>> {
    const n = s.next++;
    return new Promise((resolve) => {
        s.waiting.set(n, resolve);
        s.worker.postMessage({ type: "request", id: n, request: req, file } satisfies ToWorker);
    });
}

/** How long the program's workbook is left alone before its file is taken from the worker (`fresh`). */
const IDLE_MS = 10000;

/** Asks the program's worker for something else than a request of the program: answered null when the worker stopped. */
function ask<T extends "bytes" | "view">(s: Session, m: T extends "bytes" ? { type: "bytes" } : { type: "view"; run: boolean }): Promise<Extract<FromWorker, { type: T }> | null> {
    if (s.dead) return Promise.resolve(null);
    const id = s.next++;
    return new Promise((resolve) => {
        s.asked.set(id, resolve as (m: Extract<FromWorker, { type: "bytes" | "view" }> | null) => void);
        s.worker.postMessage({ ...m, id } as ToWorker);
    });
}

/**
 * The file of the program's workbook as it is now, taken from its worker when the workbook
 * changed since it was taken (`s.bytes`): the worker writes it then, and only then.
 */
function fresh(s: Session): Promise<void> {
    if (!s.stale || s.dead) return Promise.resolve();
    if (s.taking) return s.taking;
    const mark = s.changes;
    clearTimeout(s.idle);
    const taking = (async () => {
        const m = await ask<"bytes">(s, { type: "bytes" });
        s.taking = null;
        if (!m || !m.bytes) return;
        s.bytes = m.bytes;
        if (s.changes === mark) s.stale = false;
    })();
    s.taking = taking;
    return taking;
}

/**
 * The workbook as it is now, as a file: while the program runs, its cells as the program has
 * them (`fresh`), with what it does not write (the drawings, the VBA project, the embedded
 * sources) from the file of the last edit.
 */
async function current(): Promise<Uint8Array> {
    if (!book) throw new Error("no workbook");
    const s = session;
    const of = book;
    if (!s) return settle();
    await fresh(s);
    if (book !== of) throw new Error(t("ブックが閉じられました。", "The workbook was closed."));
    return s.bytes === of.bytes ? of.bytes : keepParts(of.bytes, s.bytes);
}

/** What changed of the sheets drawn, as the page takes it (`{ type: "patch" }`). */
type Patch = { sheets: { name: string; restyled?: number[] | Uint32Array }[] };

/**
 * Posts `patch` to the page. The numbers of the cells that only look otherwise (`restyled`:
 * four for each cell, hundreds of thousands of cells when a whole sheet is given a format) go as
 * a typed array that is handed over, not copied: as an array of numbers they took longer to
 * reach the page than to work out.
 */
function postPatch(frame: Window, patch: Patch) {
    const moved: ArrayBuffer[] = [];
    for (const p of patch.sheets) {
        if (!Array.isArray(p.restyled) || p.restyled.length < 4096) continue;
        const numbers = Uint32Array.from(p.restyled);
        p.restyled = numbers;
        moved.push(numbers.buffer);
    }
    frame.postMessage({ type: "patch", patch }, "*", moved);
}

/**
 * What changed of the program's workbook (`ServeSnapshot.view`, not `full`), posted to the page
 * drawn, which draws it again in place; the page made again when it is not there to take it.
 */
function showPatch(s: Session, json: string) {
    const d = drawn;
    const shown = $<HTMLIFrameElement>("book");
    if (!d || d.key !== pageKey() || !d.ready || !d.frame || incoming || !shown.offsetParent || shown.contentWindow !== d.frame) return renderBook();
    const patch = JSON.parse(json) as Patch;
    // (No longer the sheets posted: compared again when the workbook is.)
    for (const p of patch.sheets) d.sheets.delete(p.name);
    postPatch(d.frame, patch);
    if (s.report.length) d.frame.postMessage({ type: "error", message: s.report.splice(0).join("\n") }, "*");
}

/** The page of the program's workbook, made again of what its worker draws of it now. */
async function redrawSession(s: Session) {
    const n = ++s.redraws;
    const m = await ask<"view">(s, { type: "view", run: running });
    if (session !== s || n !== s.redraws || !book) return;
    const view = m?.snapshot?.view;
    if (view) s.controls = m!.snapshot!.controls;
    // (The worker cannot draw it: of the file last taken.)
    renderBook(view ? view.json : viewRunData(s.bytes, book.name, book.bytes, s.sheet ?? undefined, s.controls ?? undefined, running, true));
}

/** The program's workbook read again from `bytes` (an edit, an undo), then `Change` for `changes`. */
async function reload(s: Session, bytes: Uint8Array, changes: { sheet: string; ranges: string[] }[]): Promise<Extract<FromWorker, { type: "reply" }>> {
    book!.bytes = bytes;
    const ext = /\.xl[st]m$/i.test(book!.name) ? ".xlsm" : ".xlsx";
    const r = await request(s, { op: "reload", changes }, { name: `edit-${++editFiles}${ext}`, bytes: bytes.slice() });
    // (Its handlers changed nothing: the program's workbook is this file, which `changed` keeps.)
    const reloaded = (r.reply as ServeReply & { reloaded?: unknown }).reloaded;
    s.same = r.reply.ok && typeof reloaded === "number" && reloaded === r.reply.rev ? bytes : null;
    return r;
}

/**
 * The program stopped (it ended, another workbook, an error). What it did to the workbook
 * stays in it, as a macro's changes stay in Excel's.
 */
/**
 * `keep` false: the workbook is left too (another one is opened): its file is not taken.
 * Otherwise the file is taken from the worker first when the program changed the workbook since
 * (`ending` while it is: what is done on the page waits for it).
 */
function endSession(message: string | null, render = true, keep = true): Promise<void> {
    const s = session;
    if (!s) return ending ?? Promise.resolve();
    const of = book;
    session = null;
    clearTimeout(s.idle);
    formPanels?.end();
    // (The steps kept by the worker go with it.)
    clearHistory();
    const end = () => {
        if (of && book === of && keep && s.bytes !== of.bytes) {
            try {
                of.bytes = keepParts(of.bytes, s.bytes);
            } catch {
                of.bytes = s.bytes;
            }
        }
        s.worker.terminate();
        for (const done of s.asked.values()) done(null);
        s.asked.clear();
        if (message) print(`${message}\n`);
        renderTitle();
        if (render && book === of) renderBook();
    };
    if (!of || !keep || !s.stale || s.dead) {
        end();
        return Promise.resolve();
    }
    // (A worker that does not answer, in a macro that does not end, is not waited for.)
    const taken = Promise.race([fresh(s), new Promise<void>((resolve) => setTimeout(resolve, 15000))]);
    const done = taken.then(() => {
        if (ending === done) ending = null;
        end();
    });
    ending = done;
    return done;
}
/** The program's session being ended (`endSession`), while its workbook's file is taken from the worker. */
let ending: Promise<void> | null = null;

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
    const r = await busyLater(request(s, { op: "run", entry: entries[i] }));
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
/**
 * The page drawn last: what for (`key`: the workbook, the program, its mode), its window, whether
 * it said it is ready, its sheets as JSON by name. Drawn again for the same, it is given the data
 * instead of being made again (`{ type: "data", data }`; the sheets that did not change only by
 * their names), and draws again in place what changed.
 */
let drawn: { key: string; frame: Window | null; ready: boolean; sheets: Map<string, string> } | null = null;

/** What the last edit no longer needs, dropped once the page is drawn (it takes a while for a large workbook). */
let releasing = false;
function releaseLater() {
    if (releasing) return;
    releasing = true;
    const go = () => {
        releasing = false;
        release();
    };
    if (typeof requestIdleCallback === "function") requestIdleCallback(go, { timeout: 2000 });
    else setTimeout(go, 200);
}

/**
 * The workbook drawn readied for its first edit to be written (`prepareLive`), once the page is
 * idle and all its sheets are read: a while for a large workbook, which writing what was typed
 * into it would else take (and more: the file read again). Not while the program runs.
 */
let preparing = false;
function prepareLater() {
    if (preparing) return;
    preparing = true;
    const go = () => {
        preparing = false;
        if (book && !session && !filling && !book.typed) prepareLive(book.bytes);
    };
    if (typeof requestIdleCallback === "function") requestIdleCallback(go, { timeout: 5000 });
    else setTimeout(go, 1000);
}

/** The data of the page of a workbook just read (`viewPageFirst`), drawn first. */
let prepared: { bytes: Uint8Array; data: string } | null = null;

/**
 * The sheets of the workbook drawn first (`viewPageFirst`) still to be read (`pending` on the
 * page), read one at a time once it is drawn and posted to it (`{ type: "sheets", ... }`), the
 * page staying usable in between. Left when the workbook changes.
 */
let filling: { bytes: Uint8Array; names: string[]; timer: number } | null = null;

function fillLater(first = false) {
    const f = filling;
    if (!f || f.timer) return;
    // (The first after the page is painted.)
    if (first) f.timer = requestAnimationFrame(() => (f.timer = window.setTimeout(fillStep, 0)));
    else f.timer = window.setTimeout(fillStep, 0);
}

function fillStep() {
    const f = filling;
    if (!f) return;
    f.timer = 0;
    const d = drawn;
    if (!book || book.bytes !== f.bytes || session || !d || !d.ready || !d.frame) {
        filling = null;
        return;
    }
    const name = f.names.shift();
    if (name === undefined) {
        filling = null;
        prepareLater();
        return;
    }
    let part: { sheets: { name: string }[]; images: string[]; imagesFrom: number };
    try {
        part = JSON.parse(viewPageSheets(f.bytes, [name], true));
    } catch {
        // (Out of step: drawn again whole.)
        filling = null;
        drawn = null;
        renderBook();
        return;
    }
    for (const s of part.sheets) d.sheets.set(s.name, JSON.stringify(s));
    d.frame.postMessage({ type: "sheets", ...part }, "*");
    if (f.names.length) fillLater();
    else {
        filling = null;
        prepareLater();
    }
}

/** `given`: the data to draw, when an edit made on the workbook kept open gave it (`takeLiveData`). */
function renderBook(given: string | null = null) {
    if (!book) return;
    // (While the program runs, its worker draws the workbook: asked, then drawn here.)
    if (given === null && session) return void redrawSession(session);
    releaseLater();
    prepareLater();
    const key = pageKey();
    let json: string | null = null;
    let html: string;
    const ready = given ?? (prepared && !session && prepared.bytes === book.bytes ? prepared.data : null);
    prepared = null;
    if (filling) clearTimeout(filling.timer);
    filling = null;
    try {
        json = ready ?? viewPageData(settle(), book.name, undefined, "", true, true);
        html = "";
    } catch (e) {
        html = `<p style="font-family:sans-serif">${t("ブックを表示できません", "Cannot show the workbook")}: ${String((e as Error).message).replace(/[<&]/g, (c) => (c === "<" ? "&lt;" : "&amp;"))}</p>`;
    }
    const shown = $<HTMLIFrameElement>("book");
    let sheets = new Map<string, string>();
    if (json !== null) {
        const data = JSON.parse(json) as { sheets: { name: string; pending?: boolean; visible?: string }[] };
        sheets = new Map(data.sheets.map((x) => [x.name, JSON.stringify(x)]));
        // (Drawn first: the visible sheets read first, in the order of their tabs.)
        const pending = data.sheets.filter((x) => x.pending);
        if (ready && pending.length) filling = { bytes: book.bytes, names: [...pending.filter((x) => x.visible === "visible"), ...pending.filter((x) => x.visible !== "visible")].map((x) => x.name), timer: 0 };
        const was = drawn;
        if (was && was.key === key && was.ready && was.frame && !incoming && shown.offsetParent && shown.contentWindow === was.frame) {
            const before = was.sheets;
            // (A sheet that changed as its JSON: text is posted sooner than the cells it holds.)
            const out = { ...data, sheets: data.sheets.map((x) => (before.get(x.name) === sheets.get(x.name) ? { name: x.name, same: true } : { name: x.name, text: sheets.get(x.name) })) };
            was.sheets = sheets;
            was.frame.postMessage({ type: "data", data: out }, "*");
            if (session && session.report.length) was.frame.postMessage({ type: "error", message: session.report.splice(0).join("\n") }, "*");
            return;
        }
        html = viewPageOf(json);
    }
    // (Before the page's own script: what it kept when it was drawn last; the ribbon's ファイル
    // tab, whose menu this page opens.)
    const state = viewState !== null ? `window.RAS_VIEW_STATE = ${JSON.stringify(viewState).replace(/</g, "\\u003c")}; ` : "";
    html = html.replace('<script id="ras-data" ', () => `<script>${state}window.RAS_FILE_MENU = true;</script>\n<script id="ras-data" `);
    incoming?.remove();
    incoming = null;
    if (!shown.srcdoc || !shown.offsetParent) {
        shown.srcdoc = html;
        drawn = { key, frame: shown.contentWindow, ready: false, sheets };
        if (json !== null) busyUntilReady(shown.contentWindow);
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
    drawn = { key, frame: next.contentWindow, ready: false, sheets };
    if (json !== null) busyUntilReady(next.contentWindow);
}

/** What the page drawn is for: the workbook, the program, its mode. */
function pageKey(): string {
    return `${book?.id}:${session ? `${session.id}:${running}` : "-"}`;
}

/**
 * What an edit made on the workbook kept open (`editLive`, `undoLive`) answered, drawn: the
 * cells that changed posted to the page (`{ type: "patch" }`), which draws them again in place;
 * else the workbook drawn again.
 */
function showLive(out: { patch?: Patch; data?: boolean }) {
    const d = drawn;
    const shown = $<HTMLIFrameElement>("book");
    if (out.patch && d && d.key === pageKey() && d.ready && d.frame && !incoming && shown.offsetParent && shown.contentWindow === d.frame) {
        // (No longer the sheets posted: compared again when the workbook is.)
        for (const p of out.patch.sheets) d.sheets.delete(p.name);
        postPatch(d.frame, out.patch);
        releaseLater();
        return;
    }
    const data = out.data ? takeLiveData() : undefined;
    // (The page is not there to take the cells: drawn again of the workbook's file.)
    if (!data) drawn = null;
    renderBook(data ?? null);
}

/**
 * What an edit of the workbook's file (`editBook`, which made `bytes`) changed of the sheets
 * drawn, posted to the page as `showLive` does when the edit left the cells where they are and
 * changed few of them (rows hidden, a filter, cells moved): false when the workbook is to be
 * drawn again.
 */
function showEdit(bytes: Uint8Array): boolean {
    const d = drawn;
    const shown = $<HTMLIFrameElement>("book");
    // (Not while sheets are still to be read: they are read of the file drawn.)
    if (filling || !d || d.key !== pageKey() || !d.ready || !d.frame || incoming || !shown.offsetParent || shown.contentWindow !== d.frame) return false;
    const json = takeEditPatch(bytes);
    if (!json) return false;
    const patch = JSON.parse(json) as Patch;
    // (No longer the sheets posted: compared again when the workbook is.)
    for (const p of patch.sheets) d.sheets.delete(p.name);
    postPatch(d.frame, patch);
    releaseLater();
    return true;
}

function frameOf(source: MessageEventSource | null): Window | null {
    const shown = $<HTMLIFrameElement>("book").contentWindow;
    if (source && source === shown) return shown;
    if (source && incoming && source === incoming.contentWindow) return incoming.contentWindow;
    return null;
}

/** An edit of the page's: `{ op, sheet, ... }` (as `ras book edit` takes them). */
interface EditOp {
    op?: string;
    sheet?: string;
    range?: string;
    text?: string;
    from?: string;
    to?: string;
    at?: string;
    rows?: unknown[][];
}

/** A1 as (row, column), from 0. */
function cellOf(a: string): [number, number] | null {
    const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(a.trim());
    if (!m) return null;
    const col = [...m[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
    return [Number(m[2]) - 1, col];
}

function addressOf(r: number, c: number): string {
    let col = "";
    for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) col = String.fromCharCode(65 + ((n - 1) % 26)) + col;
    return `${col}${r + 1}`;
}

/** The range of `rows` × `cols` cells from the cell `at` (`A1:B2`), or null. */
function rangeFrom(at: string, rows: number, cols: number): string | null {
    const a = cellOf(at.split(":")[0]);
    if (!a || rows < 1 || cols < 1) return null;
    return `${addressOf(a[0], a[1])}:${addressOf(a[0] + rows - 1, a[1] + cols - 1)}`;
}

/** The size of a range (`A1:B3`: 3 × 2), or null (whole rows or columns). */
function sizeOf(range: string): [number, number] | null {
    const [a, b] = range.split(":");
    const p = cellOf(a);
    const q = cellOf(b ?? a);
    if (!p || !q) return null;
    return [Math.abs(q[0] - p[0]) + 1, Math.abs(q[1] - p[1]) + 1];
}

/**
 * The cells whose contents an edit made on the file changes, by sheet: the program is told
 * of them by `Change`, as Excel tells of a paste, a fill, rows inserted or a sort.
 */
function changesOf(ops: EditOp[]): { sheet: string; ranges: string[] }[] {
    const by = new Map<string, string[]>();
    const add = (sheet: string | undefined, range: string | null | undefined) => {
        if (!sheet || !range) return;
        by.set(sheet, [...(by.get(sheet) ?? []), range]);
    };
    for (const o of ops) {
        switch (o.op) {
            case "set":
            case "clear":
            case "insert":
            case "delete":
            case "fill":
            case "sort":
            case "removeDuplicates":
            case "textToColumns":
                add(o.sheet, o.range);
                break;
            case "values":
                if (o.at && Array.isArray(o.rows)) add(o.sheet, rangeFrom(o.at, o.rows.length, Math.max(0, ...o.rows.map((r) => (Array.isArray(r) ? r.length : 0)))));
                break;
            case "copy":
            case "pasteSpecial":
            case "autofill":
                add(o.sheet, o.to);
                break;
            case "move": {
                const size = o.from ? sizeOf(o.from) : null;
                add((o as { fromSheet?: string }).fromSheet ?? o.sheet, o.from);
                if (size && o.to) add(o.sheet, rangeFrom(o.to, size[0], size[1]));
                break;
            }
        }
    }
    // (The cells of one sheet in one `Change`, as a paste raises one.)
    return [...by].map(([sheet, ranges]) => ({ sheet, ranges: [ranges.join(",")] }));
}

/** A step to undo: the workbook as it was before an edit, or what takes the edit back. */
function remember(before: Step) {
    history.undo.push(before);
    if (history.undo.length > 50) {
        const old = history.undo.shift()!;
        forgetKept([old]);
    }
    clearHistory("redo");
    setDirty(true);
}

/** Where the summaries of a sheet's groups are (`outline` with `summaryBelow` or `summaryRight`): what the sheet has besides its cells (`setting`), not its rows and columns grouped (`typing`). */
function summary(o: EditOp): boolean {
    return o.op === "outline" && ("summaryBelow" in o || "summaryRight" in o);
}

/** Cells typed into, pasted into, moved, cleared or given formats, rows and columns given a size, hidden or grouped, rows sorted or filtered, duplicates taken out, texts taken apart: the edits made in place (`inPlace`), which tells whether it made them. */
function typing(ops: EditOp[]): boolean {
    const cells = ["set", "values", "clear", "format", "size", "fit", "copy", "pasteSpecial", "fill", "autofill", "clearFormats", "merge", "unmerge", "move", "hide", "sort", "filter", "filterBy", "group", "ungroup", "outline", "standardWidth", "removeDuplicates", "textToColumns"];
    const cell = (o: EditOp) => cells.includes(o.op ?? "") && !summary(o);
    return ops.some(cell) && ops.every((o) => cell(o) || o.op === "validate");
}

/**
 * Edits of the objects drawn over the sheets only (a shape or a picture put, an object moved,
 * sized, formatted, deleted, copied, given a macro): made in place too (`inPlace`), on the parts
 * of the workbook's file that hold them, the workbook kept open (or the program's) staying as it
 * is; only the objects of their sheets are drawn again.
 */
function placing(ops: EditOp[]): boolean {
    return ops.length > 0 && ops.every((o) => ["object", "shape", "picture", "duplicate", "macro"].includes(o.op ?? ""));
}

/**
 * Objects put over the sheets that are drawn from the cells, or are controls (a chart put or
 * changed, a form control or an ActiveX control added), with edits of the objects or without:
 * made in place as those (`placing`), a chart of the cells the workbook kept open has. Not
 * while the program runs.
 */
function putting(ops: EditOp[]): boolean {
    return ops.length > 0 && ops.every((o) => ["chart", "control", "activeX", "object", "shape", "picture", "duplicate", "macro"].includes(o.op ?? ""));
}

/**
 * Edits of controls only, which may write the cells they are linked to (a check box checked, a
 * spin button given a value): made in place too when they do, as `filing` edits are.
 */
function linking(ops: EditOp[]): boolean {
    return ops.length > 0 && ops.every((o) => o.op === "object" || o.op === "control");
}

/**
 * Edits of what the sheets have besides their cells only (panes frozen or split, how a sheet is
 * shown, whether it is, the color of its tab, its protection and the workbook's, its page setup,
 * print area and page breaks, where the summaries of its groups are, its conditional formats, an
 * input rule, a hyperlink, a note or a comment, a name defined): made in place too (`inPlace`), on the
 * parts of the workbook's file that hold them, and read back into the workbook kept open without
 * its cells; only what they changed of the sheets is drawn again. Not while the program runs: its
 * workbook is not the file's then (the edit is made on the file, which the program reads again).
 */
function setting(ops: EditOp[]): boolean {
    const settings = ["freeze", "split", "view", "tabColor", "sheetVisible", "protect", "protectWorkbook", "validation", "conditional", "conditionalRules", "link", "note", "comment", "printArea", "pageBreak", "pageSetup", "name"];
    return ops.length > 0 && ops.every((o) => settings.includes(o.op ?? "") || summary(o));
}

/**
 * One insertion or one deletion of cells (of rows, of columns), a table made of cells or given
 * another range: made in place too (`inPlace`),
 * on the workbook kept open and at once in its file (which says where the objects, the input
 * rules and the conditional formats of the cells are), without the workbook being read again
 * nor the file read back (it is when it is next asked for, `settle`). What undoes it is the file
 * before it. Not while the program runs.
 */
function shifting(ops: EditOp[]): boolean {
    return ops.length === 1 && ["insert", "delete", "table", "tableResize"].includes(ops[0].op ?? "");
}

/** The workbook's file is `bytes` from now on: an edit made in place on its parts, which left its cells as they are. */
function fileEdited(bytes: Uint8Array) {
    if (!book) return;
    const was = book.bytes;
    book.bytes = bytes;
    // (The sheets still to be read are read of the same workbook.)
    if (filling && filling.bytes === was) filling.bytes = bytes;
}

/**
 * An edit made on the page, as a step to undo. Cells typed into, pasted, filled, merged, moved
 * or given formats, rows and columns sized or hidden, rows sorted or filtered are made in place
 * (`inPlace`), with the program or without it, and so are cells inserted or deleted without it
 * (`shifting`); the other edits are made on the workbook's file, which the program
 * (when it runs) reads again (keeping its objects), then told of the cells they changed.
 */
async function edit(ops: unknown, frame: Window | null) {
    if (!book) return;
    const list = (Array.isArray(ops) ? ops : [ops]) as EditOp[];
    const shownOnly = list.length > 0 && list.every((o) => o.op === "view");
    const s = session;
    // (Cells inserted or deleted write the file: a while for a large workbook.)
    if (!s && shifting(list)) {
        if (await busyWhenSlow("shift", () => inPlace(s, list, frame))) return;
    } else if ((typing(list) || placing(list) || (!s && (setting(list) || putting(list)))) && (await inPlace(s, list, frame))) return;
    if (session !== s) return;
    // (Made on the workbook's file, written and read again: a while for a large workbook.)
    await busyWhenSlow("edit", () => editFile(s, list, shownOnly, frame));
}

async function editFile(s: Session | null, list: EditOp[], shownOnly: boolean, frame: Window | null) {
    if (!book || session !== s) return;
    if (!s) {
        const before = settle();
        const bytes = editBook(before, JSON.stringify(list));
        if (!shownOnly) remember({ bytes: before });
        book.bytes = bytes;
        if (!showEdit(bytes)) renderBook();
        return;
    }
    const before = await current();
    if (session !== s) return;
    // (Made on the file first: an edit it refuses throws before anything is changed.)
    const next = editBook(before, JSON.stringify(list));
    const r = await reload(s, next, changesOf(list));
    if (session !== s) return;
    if (r.exited) return void endSession(t("マクロのプログラムが終了しました。", "The program of the macros ended."));
    const redrawn = changed(s, r.reply, r.snapshot, frame, true);
    if (!shownOnly) remember({ bytes: before });
    if (!redrawn) frame?.postMessage({ type: "idle" }, "*");
}

/**
 * The edits `list` made in place on the workbook, without its file being written and read
 * again, and only what they changed drawn again: on the workbook kept open (`editLive`), or,
 * while the program runs (`s`), on the program's (its worker's `edit` request), which is then
 * told of the cells whose contents they changed (`Calculate`, `Change`). False when the
 * workbook does not take them in place (they are made on its file); an edit refused (an input
 * rule) throws, having changed nothing.
 */
async function inPlace(s: Session | null, list: EditOp[], frame: Window | null): Promise<boolean> {
    if (!book) return false;
    if (!s) {
        // (Cells inserted or deleted are made on what was typed, written first.)
        type Made = { live: boolean; undo: number; patch?: Patch; data?: boolean; file?: boolean; step?: "file" };
        let before = shifting(list) ? settle(true) : book.bytes;
        let out = JSON.parse(editLive(before, JSON.stringify(list), book.name, true)) as Made;
        // (A control that writes its linked cell: made as those are, on what was typed, written first.)
        if (!out.live && linking(list)) {
            before = settle(true);
            out = JSON.parse(editLive(before, JSON.stringify(list), book.name, true)) as Made;
        }
        if (!out.live) return false;
        // (Of the objects: the file is another one, with nothing typed more than before.)
        const file = out.file ? takeLiveFile() : undefined;
        if (file) fileEdited(file);
        else book.typed = true;
        if (out.step === "file") {
            // (The file was not read back: it is when it is asked for. Undone by the file before.)
            book.typed = true;
            remember({ bytes: before });
        } else remember({ kept: out.undo });
        showLive(out);
        return true;
    }
    const r = await busyLater(request(s, { op: "edit", edits: JSON.stringify(list), changes: changesOf(list) }));
    if (session !== s) return true;
    if (r.reply.refused) throw new Error(r.reply.refused);
    if (!r.exited && r.reply.taken === false) return false;
    if (r.exited) {
        void endSession(t("マクロのプログラムが終了しました。", "The program of the macros ended."));
        return true;
    }
    // (Of the objects: the file they are drawn from is another one.)
    if (r.file) fileEdited(r.file);
    const redrawn = changed(s, r.reply, r.snapshot, frame, true);
    if (typeof r.undo === "number") remember({ kept: r.undo });
    // (The program wrote to other cells too: no step takes that back, as a macro clears Excel's.)
    else if (r.snapshot) clearHistory();
    if (!redrawn) frame?.postMessage({ type: "idle" }, "*");
    return true;
}

/**
 * Undoes the edit made in place that `kept` is the number of (`inPlace`), or makes it again:
 * the number to make it again with (to undo it again with). Its cells are put back on the
 * workbook kept open, or on the program's while it runs (which is told that it changed).
 */
async function undoInPlace(kept: number, frame: Window): Promise<number | null> {
    if (!book) return null;
    const s = session;
    if (!s) {
        const out = JSON.parse(undoLive(book.bytes, kept, book.name, true)) as { undo: number; patch?: Patch; data?: boolean; file?: boolean };
        const file = out.file ? takeLiveFile() : undefined;
        if (file) fileEdited(file);
        else book.typed = true;
        setDirty(true);
        showLive(out);
        return out.undo;
    }
    const r = await request(s, { op: "restore", undo: kept });
    if (session !== s) return null;
    if (r.exited) {
        void endSession(t("マクロのプログラムが終了しました。", "The program of the macros ended."));
        return null;
    }
    if (!r.reply.ok) throw new Error(r.reply.error?.description ?? t("この操作はもう元に戻せません。", "This step can no longer be undone."));
    if (r.file) fileEdited(r.file);
    setDirty(true);
    if (!changed(s, r.reply, r.snapshot, frame, true)) frame.postMessage({ type: "idle" }, "*");
    return typeof r.undo === "number" ? r.undo : null;
}

/** The steps of edits made in place among `steps`, forgotten (of the workbook kept open: the program's go with its worker). */
function forgetKept(steps: Step[]) {
    if (session) return;
    const kept = steps.flatMap((x) => ("kept" in x ? [x.kept] : []));
    if (kept.length) forgetLive(new Uint32Array(kept));
}

/**
 * The workbook's ribbon, drawn by the sheet's page: what its callbacks give (`calls`, with its
 * `onLoad` the first time), kept until the program asks for them again; a control clicked
 * (`action`).
 */
async function ribbon(m: Record<string, unknown>, frame: Window) {
    const s = session;
    if (!s) return frame.postMessage({ type: "error", message: t("このブックのマクロが有効になっていないため、リボンのボタンは動きません。", "The buttons of the ribbon do not work: the macros of this workbook are not enabled.") }, "*");
    // (What the click changed of the control, kept for the page drawn again.)
    if (m.state && typeof m.state === "object") {
        for (const [k, v] of Object.entries(m.state)) {
            if (v === null) delete s.ribbon.local[k];
            else s.ribbon.local[k] = v;
        }
    }
    if (m.action) {
        const r = await busyLater(request(s, { op: "ribbon", action: m.action }));
        if (session !== s) return;
        if (r.exited) return endSession(t("マクロのプログラムが終了しました。", "The program of the macros ended."));
        changed(s, r.reply, r.snapshot, frame);
        return;
    }
    if (!Array.isArray(m.calls)) return;
    const onLoad = !s.ribbon.loaded && typeof m.onLoad === "string" ? m.onLoad : null;
    s.ribbon.loaded = true;
    const r = await request(s, { op: "ribbon", onLoad, calls: m.calls });
    if (session !== s) return;
    if (r.exited) return endSession(t("マクロのプログラムが終了しました。", "The program of the macros ended."));
    // (The values are those of the ribbon as the program has it now: `onLoad`'s `Invalidate` is answered by them.)
    if (r.reply.ribbonRev !== undefined) s.ribbon.rev = r.reply.ribbonRev;
    s.ribbon.values = r.reply.ok ? (r.reply.values ?? {}) : {};
    // (A page made again is given them as it starts; one drawn again in place, or not, now.)
    const redrawn = changed(s, r.reply, r.snapshot, frame);
    if (!redrawn || (drawn && drawn.frame === frame && drawn.ready)) frame.postMessage({ type: "ribbonState", values: s.ribbon.values, tab: r.reply.ribbonTab ?? null }, "*");
}

/** Undo (redo): the workbook as it was before the last edit (after the one undone). */
async function undo(redo: boolean, frame: Window) {
    if (!book) return;
    const [from, to] = redo ? [history.redo, history.undo] : [history.undo, history.redo];
    const step = from.pop();
    if (!step) return frame.postMessage({ type: "error", message: redo ? t("やり直す操作はありません。", "Nothing to redo.") : t("元に戻す操作はありません。", "Nothing to undo.") }, "*");
    const s = session;
    if ("kept" in step) {
        let again: number | null;
        try {
            again = await undoInPlace(step.kept, frame);
        } catch (e) {
            from.push(step);
            throw e;
        }
        if (again !== null) to.push({ kept: again });
        return;
    }
    await busyWhenSlow("undo", () => undoFile(step.bytes, s, to, from, step, frame));
}

/** Undo (redo) of an edit made on the workbook's file: the file before it read again. */
async function undoFile(bytes: Uint8Array, s: Session | null, to: Step[], from: Step[], step: Step, frame: Window) {
    if (!book) return;
    let now: Uint8Array;
    try {
        now = await current();
    } catch (e) {
        from.push(step);
        throw e;
    }
    to.push({ bytes: now });
    setDirty(true);
    if (!s) {
        book.bytes = bytes;
        book.typed = false;
        renderBook();
        return;
    }
    if (session !== s) return;
    const r = await reload(s, bytes, []);
    if (session !== s) return;
    if (r.exited) return void endSession(t("マクロのプログラムが終了しました。", "The program of the macros ended."));
    if (!changed(s, r.reply, r.snapshot, frame, true)) frame.postMessage({ type: "idle" }, "*");
}

/** What the workbook's page posts (as `{ rasView: message }`). */
async function bookMessage(m: { type?: string; ops?: unknown; url?: string; run?: unknown; [key: string]: unknown }, frame: Window) {
    // (A program being ended: the workbook is as it left it once its file is here.)
    if (ending) await ending;
    const fail = (message: string) => frame.postMessage({ type: "error", message }, "*");
    if (m.type === "link") {
        if (typeof m.url === "string" && /^(https?:\/\/|mailto:)/i.test(m.url)) window.open(m.url, "_blank", "noopener,noreferrer");
        return;
    }
    if (m.type === "state") {
        viewState = m.state ?? null;
        return;
    }
    if (m.type === "fileMenu") {
        openFileMenu(frame, Number(m.x) || 0, Number(m.y) || 0);
        return;
    }
    if (m.type === "shortcut") {
        // (Ctrl+S, Ctrl+Shift+S, Ctrl+O, Alt+F8 pressed on the sheet: the page's, not the browser's.)
        if (m.key === "save" || m.key === "saveAs") await saveBook(m.key === "saveAs");
        else if (m.key === "open") await chooseFile();
        else if (m.key === "macros") await runMacro();
        return;
    }
    if (m.type === "openFile") {
        if (m.file instanceof File) await openFile(m.file);
        return;
    }
    if (m.type === "ribbon") {
        await ribbon(m, frame);
        return;
    }
    if (m.type === "key") {
        // A key `Application.OnKey` takes, pressed on the sheet: its macro runs.
        const s = session;
        if (!s || typeof m.key !== "string") return;
        const r = await busyLater(request(s, { op: "key", key: m.key }));
        if (session !== s) return;
        if (r.exited) return endSession(t("マクロのプログラムが終了しました。", "The program of the macros ended."));
        changed(s, r.reply, r.snapshot, frame);
        return;
    }
    if (m.type === "fontDigits") {
        // The width of the digits of the workbook's font, as the page draws it: the printed
        // pages worked out again with it (by the program's worker too, while it runs).
        if (!m.digits || typeof m.digits !== "object") return;
        const digits = JSON.stringify(m.digits);
        try {
            setFontDigits(digits);
        } catch {
            return;
        }
        const s = session;
        if (s) {
            if (!s.dead) s.worker.postMessage({ type: "fontDigits", digits } satisfies ToWorker);
            void redrawSession(s);
            return;
        }
        drawn = null;
        renderBook();
        return;
    }
    if (m.type === "redraw") {
        // (The page drawn in place was out of step: made again.)
        drawn = null;
        renderBook();
        return;
    }
    if (m.type === "needSheet") {
        // (A sheet not read yet shown: read before the others.)
        const f = filling;
        if (f && typeof m.name === "string" && f.names.includes(m.name)) f.names = [m.name, ...f.names.filter((n) => n !== m.name)];
        return;
    }
    if (m.type === "ready") {
        readyFrame(frame);
        if (drawn && drawn.frame === frame) {
            drawn.ready = true;
            fillLater(true);
            if (!filling) prepareLater();
        }
        // With the macros enabled, the ribbon has the switch of the run mode.
        // (While the program runs, every edit is made on the workbook it runs on, in both modes.)
        if (program) {
            frame.postMessage({ type: "events", on: true, run: !!session && running, session: session?.id, edits: !!session, keys: session?.keys ?? [], ribbon: session?.ribbon.values ?? null, ribbonLocal: session?.ribbon.local ?? {} }, "*");
            if (session && session.report.length) fail(session.report.splice(0).join("\n"));
        }
        flushPrints();
        return;
    }
    if (m.type === "mode") {
        // The design mode and the run mode: the program keeps running in both (the objects are
        // edited in one, clicked in the other, as Excel's design mode).
        if (m.run === true && !session) {
            try {
                await startSession();
            } catch (e) {
                fail(String((e as Error).message || e));
            }
        } else if (session) {
            running = m.run === true;
            renderTitle();
            renderBook();
        } else {
            frame.postMessage({ type: "idle" }, "*");
        }
        return;
    }
    if (m.type === "run") {
        const s = session;
        if (!s) return fail(t("実行モードではありません。", "Not in run mode."));
        const { type: _type, id, ...req } = m;
        const r = await busyLater(request(s, req));
        if (session !== s) return;
        if (r.exited) {
            endSession(t("マクロのプログラムが終了しました。マクロを止めて編集を続けます。", "The program of the macros ended. Editing goes on with the macros stopped."));
            return;
        }
        if (!changed(s, r.reply, r.snapshot, frame)) frame.postMessage({ type: "runDone", id, cancel: r.reply.cancel === true }, "*");
        return;
    }
    if (m.type === "event") {
        return fail(
            program
                ? t("マクロは実行モードで動きます。リボンの右端のスイッチで「実行」モードに切り替えてください。", "The macros run in run mode. Switch to run mode with the switch at the right end of the ribbon.")
                : t("このブックのマクロは有効になっていません。", "The macros of this workbook are not enabled."),
        );
    }
    if (m.type === "undo" || m.type === "redo") {
        try {
            await undo(m.type === "redo", frame);
        } catch (e) {
            fail(String((e as Error).message || e));
        }
        return;
    }
    try {
        if (m.type === "sheet") {
            const s = m as unknown as { action: string; sheet: string; name?: string; codeName?: string; color?: string | null; before?: string; after?: string };
            if (s.action === "remove" && !confirm(t(`シート「${s.sheet}」を削除しますか？`, `Delete the sheet "${s.sheet}"?`))) return frame.postMessage({ type: "idle" }, "*");
            const ops: unknown[] = [{ op: "sheet", action: s.action, sheet: s.sheet, name: s.name ?? "", codeName: s.action === "add" ? (s.codeName ?? "") : "", before: s.before ?? "", after: s.after ?? "" }];
            if (s.action === "add" && s.name && s.color) ops.push({ op: "tabColor", sheet: s.name, color: s.color });
            await edit(ops, frame);
        } else if (m.type === "edit") {
            await edit(m.ops ?? [], frame);
        }
    } catch (e) {
        fail(String((e as Error).message || e));
    }
}

// ---------------------------------------------------------------------------- the program's files

/** The files the program wrote (`SaveAs`, `SaveCopyAs`, `fs`…), by their path: the page's ［ファイル］ lists them to download. */
const macroFiles = new Map<string, { name: string; bytes: Uint8Array }>();
/** The files chosen in the program's last open file dialog. */
let chosenFiles: Uint8Array[] = [];

function baseName(p: string): string {
    return p.split("/").pop() || p;
}

/** A file the program wrote: listed; downloaded at once when it was saved under a name the user chose to save as. */
function wrote(f: WrittenFile) {
    const name = baseName(f.path);
    macroFiles.set(f.path, { name, bytes: f.bytes });
    if (f.chosen) download(name, f.bytes, "application/octet-stream");
    renderFiles();
}

/** (The ファイル menu lists them when it is opened.) */
function renderFiles() {}

/** ［ファイル］: one of the files the program wrote, downloaded. */
async function downloadFiles() {
    const list = [...macroFiles.entries()];
    if (!list.length) return;
    const size = (n: number) => (n < 1024 ? `${n} B` : n < 1048576 ? `${(n / 1024).toFixed(1)} KB` : `${(n / 1048576).toFixed(1)} MB`);
    const i = await pick(
        t("マクロが作ったファイル（選ぶとダウンロードします）", "Files the macros made (choose one to download it)"),
        list.map(([p, f]) => ({ label: f.name, description: size(f.bytes.length), detail: p })),
    );
    if (i === undefined) return;
    const [, f] = list[i];
    download(f.name, f.bytes, "application/octet-stream");
}

/** The extensions of an Excel filter (`"CSV (*.csv),*.csv"`) as the file input's `accept`: "" when one is not a plain `*.ext`. */
function acceptOf(filter: string | null): string {
    if (!filter) return "";
    const parts = filter.split(",");
    const exts: string[] = [];
    for (let i = 1; i < parts.length; i += 2) {
        for (const p of parts[i].split(";")) {
            const x = p.trim();
            if (x === "*.*" || x === "*") return "";
            const m = /^\*(\.[^.*?]+)$/.exec(x);
            if (!m) return "";
            exts.push(m[1]);
        }
    }
    return exts.join(",");
}

/**
 * Asks with the page's dialog: `title`, `prompt`, then its buttons (the first one the default).
 * `act`: what clicking one does (resolving with its value, or not yet when it returns false).
 */
function askWith<T>(title: string, prompt: string, buttons: { label: string; value: T; primary?: boolean; act?: (done: (v: T) => void) => boolean }[], cancel: T): Promise<T> {
    const dialog = $<HTMLDialogElement>("dialog");
    $<HTMLInputElement>("dialog-input").hidden = true;
    const row = $("dialog-buttons");
    row.textContent = "";
    $("dialog-title").textContent = title;
    $("dialog-prompt").textContent = prompt;
    return new Promise((resolve) => {
        const done = (v: T) => {
            dialog.oncancel = null;
            dialog.close();
            resolve(v);
        };
        for (const b of buttons) {
            const button = el("button", b.primary ? "primary" : undefined, b.label);
            button.type = "button";
            button.onclick = () => {
                if (!b.act || b.act(done)) done(b.value);
            };
            row.append(button);
        }
        dialog.oncancel = (e) => {
            e.preventDefault();
            done(cancel);
        };
        dialog.showModal();
        setTimeout(() => (row.firstElementChild as HTMLElement | null)?.focus(), 0);
    });
}

/** A file dialog of the program (`GetOpenFilename`, `GetSaveAsFilename`, `FileDialog`), answered on `shared`. */
async function fileDialog(shared: SharedArrayBuffer, m: Extract<FromWorker, { type: "files" }>) {
    if (m.ask === "read") {
        const file = chosenFiles[m.index] ?? new Uint8Array(0);
        answerBytes(shared, file.subarray(m.offset, m.offset + 65536));
        return;
    }
    if (m.ask === "saveAs") {
        const name = await showDialog({
            kind: "inputBox",
            title: m.title || t("名前を付けて保存", "Save As"),
            prompt: t("マクロが保存するファイルの名前を指定してください。保存されたファイルはダウンロードされます。", "Name the file the macro saves. The file saved is downloaded."),
            default: m.initial,
        });
        answer(shared, { value: name === false || String(name).trim() === "" ? false : String(name).trim() });
        return;
    }
    if (m.folder) {
        const ok = await askWith(
            m.title || t("フォルダーの選択", "Choose a folder"),
            t("マクロがフォルダーを選ぼうとしています。ブラウザーではページの中のフォルダーを使います。マクロが作ったファイルは［ファイル］からダウンロードできます。", "The macro asks for a folder. In the browser it uses a folder in the page: the files the macro makes can be downloaded from Files."),
            [
                { label: "OK", value: true, primary: true },
                { label: t("キャンセル", "Cancel"), value: false },
            ],
            false,
        );
        answer(shared, { value: ok });
        return;
    }
    const input = el("input") as HTMLInputElement;
    input.type = "file";
    input.multiple = m.multiSelect;
    input.accept = acceptOf(m.filter);
    const picked = await askWith<File[] | false>(
        m.title || t("ファイルを開く", "Open"),
        t("マクロがファイルを開こうとしています。［選ぶ］で開くファイルを選んでください。ファイルはこのページの中でだけ使われます。", "The macro wants to open a file. Choose it with Choose. The file is only used in this page."),
        [
            {
                label: t("選ぶ…", "Choose…"),
                value: false,
                primary: true,
                // (The browser's file chooser needs the click: it is opened from it.)
                act: (done) => {
                    input.onchange = () => {
                        if (input.files && input.files.length) done([...input.files]);
                    };
                    input.click();
                    return false;
                },
            },
            { label: t("キャンセル", "Cancel"), value: false },
        ],
        false,
    );
    if (picked === false) {
        answer(shared, { value: false });
        return;
    }
    chosenFiles = await Promise.all(picked.map(async (f) => new Uint8Array(await f.arrayBuffer())));
    answer(shared, { value: picked.map((f, i) => ({ name: f.name, size: chosenFiles[i].length })) });
}

/** Hands the run (waiting on `shared`) bytes as they are: [0] 1 when given, [1] their length, then them. */
function answerBytes(shared: SharedArrayBuffer, bytes: Uint8Array) {
    const state = new Int32Array(shared, 0, 2);
    const n = Math.min(bytes.length, shared.byteLength - 8);
    new Uint8Array(shared, 8).set(bytes.subarray(0, n));
    state[1] = n;
    Atomics.store(state, 0, 1);
    Atomics.notify(state, 0);
}

// ---------------------------------------------------------------------------- saving

/**
 * The workbook as it is saved: as it is now, with the parts of the file it was read from kept
 * (the edits keep them: the embedded sources, the VBA project, the ribbon).
 */
function savedBytes(): Promise<Uint8Array> | null {
    if (!book) return null;
    return current();
}

/**
 * Saves the workbook. `byMacro`: the program asked (`ThisWorkbook.Save`): written back over its
 * file when the browser can, else downloaded (no dialog in the middle of a macro).
 */
async function saveBook(as = false, byMacro = false) {
    if (ending) await ending;
    if (!book) return;
    const of = book;
    const picker = (window as unknown as { showSaveFilePicker?: (o: unknown) => Promise<FileSystemFileHandle> }).showSaveFilePicker;
    try {
        // (Chosen first: the dialog opens only right after what the user did, and the file of a
        // workbook the program changed takes a while to come from its worker.)
        let handle = as ? null : book.handle;
        if (!handle && picker && !byMacro) {
            handle = await picker({ suggestedName: book.name, types: [{ description: t("Excel マクロ有効ブック", "Excel Macro-Enabled Workbook"), accept: { [XLSM]: [".xlsm"] } }] });
        }
        const saved = await busy(async () => {
            const bytes = await savedBytes();
            if (!bytes || book !== of) return false;
            if (handle) {
                const w = await (handle as unknown as { createWritable(): Promise<{ write(d: BufferSource): Promise<void>; close(): Promise<void> }> }).createWritable();
                await w.write(bytes as BufferSource);
                await w.close();
                of.handle = handle;
                of.name = handle.name;
            } else {
                download(of.name, bytes, XLSM);
            }
            return true;
        }, t("保存しています…", "Saving…"));
        if (!saved) return;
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
    await loadVersions();
    renderTitle();
    $("welcome-open").onclick = () => void chooseFile();
    // The ファイル menu closes with a click elsewhere (in the workbook's page too: this one is left), Esc.
    document.addEventListener("mousedown", (e) => {
        if (!$("file-menu").contains(e.target as Node)) closeFileMenu();
    });
    window.addEventListener("blur", closeFileMenu);
    window.addEventListener("resize", closeFileMenu);
    $("file-menu").addEventListener("keydown", (e) => {
        const list = [...$("file-menu").querySelectorAll<HTMLButtonElement>("button:not(:disabled)")];
        const i = list.indexOf(document.activeElement as HTMLButtonElement);
        if (e.key === "Escape") {
            e.preventDefault();
            closeFileMenu();
            $<HTMLIFrameElement>("book").contentWindow?.focus();
        } else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
            e.preventDefault();
            list[(i + (e.key === "ArrowDown" ? 1 : list.length - 1)) % list.length]?.focus();
        }
    });
    $("output-close").onclick = () => showOutput(false);
    $("notice-close").onclick = () => ($("notice").hidden = true);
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
    // A workbook handed over by the page of another version (it was packed by this one).
    const handed = /^#open=([\w-]+)$/.exec(location.hash);
    if (handed) {
        window.history.replaceState(null, "", location.pathname + location.search);
        const got = await takeHandedOver(handed[1]);
        if (got) {
            await openFile(new File([got.bytes as Uint8Array<ArrayBuffer>], got.name), got.handle);
            toast(t(`このブックは RAS ${book?.web.ras ?? ""} で書き込まれているため、RAS ${rasVersion()} のページで開きました。`, `This workbook was written by RAS ${book?.web.ras ?? ""}: it was opened in the page of RAS ${rasVersion()}.`));
        }
    }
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
