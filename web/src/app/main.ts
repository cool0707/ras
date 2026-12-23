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

import init, { Book, compile, convertVba, vbaModules, writeVba, packBook, debugFormula, diffExport, viewPage, editBook, editLive, forgetLive, keepParts, learnLive, liveBytes, moreLive, rasVersion, readWeb, release, setFontDigits, set_language as setLanguage, sheetCodeNames, sheetControls, takeLiveData, undoLive, viewPageData, viewPageFirst, viewPageOf, viewPageParts, viewPageSheets, viewPagesAgain, viewPrint, viewRunData } from "../../pkg/ras_wasm.js";
import type { RuntimeMessage } from "../../../editors/vscode/src/formRunner/protocol";
import { FormPanels } from "../forms";
import { lang, t, translatePage } from "../i18n";
import type { ChosenFolder, MappedSource, OpenedBook, PrintRequest, RenewedFile, ServeReply, ServeSnapshot, WrittenFile } from "../runtime/run";
import { STARTS } from "../runtime/starts";
import { toWin } from "../runtime/winpath";
import { $, answer, download, el, pick, showDialog } from "../ui";
import { versioned } from "../versioned";
import type { FromWorker, ToWorker } from "../worker";
import { otherExcels } from "../excels";
import { lastFolder, mayEdit, mount, remember as rememberFolder, unmountAll, writeBack } from "./folders";
import { isWorkbook, linkedFile, type LinkedFile } from "./links";
import { addRecent, mayRead, recentBooks, removeRecent, whenOpened, type Recent } from "./recent";
import { VbeHost } from "./vbeHost";
import type { ToVbe, VbaConversion, VbaModule, VbaProject, VbeFile, VbeState } from "./vbeProtocol";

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
    /** The sources are the workbook's VBA converted here (`convertVba`, spec §14.10.12), with what tells of the conversion. */
    converted?: string[];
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
    /** The key it was handed over with, when a link of another page opened it (`openLinked`). */
    linked?: string;
    /** What its file was once it was saved over (`stampOf`), for the page that handed it over. */
    savedStamp?: string;
    /** Its unsaved changes are only those it was handed over with (a program's), not made here. */
    handedUnsaved?: boolean;
    /** Counts the changes made to it here. */
    edits: number;
    web: WebInfo;
    /**
     * Its sources were edited in the code editor (`vbe`): `web.files` are those edited, which
     * saving compiles and writes into the workbook (`packSources`).
     */
    sourcesEdited: boolean;
    /** Its VBA was converted to RAS as it was opened (`convertMacros`), or that was tried. */
    convertTried?: boolean;
    /**
     * Its VBA project as the code editor shows and edits it (a workbook whose macros are VBA):
     * undefined until it is read, null without one (or with RAS sources).
     */
    vba?: OpenVba | null;
}

/**
 * The VBA project of the workbook open: its components as in `bytes` (which keeps them as they
 * were read: the edits are written into the file saved, `writeVba`), the code edited since, and
 * the last conversion to RAS (spec §14.10.12).
 */
interface OpenVba {
    workbook: string;
    base: VbaModule[];
    /** The code of the components edited (by name), as it differs from `base`. */
    edits: Record<string, string>;
    conversion: VbaConversion | null;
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
    /** The requests waiting for the files given again before one of them (`renewals`), to be posted in their order. */
    posting: Promise<void> | null;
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
    /**
     * The sheets the page made active (`activate`) not answered yet: the page drawn again
     * meanwhile keeps the sheet it shows, chosen after what the program made active then.
     */
    activating: number;
}

const TRUSTED = "ras-web:trusted";
const XLSM = "application/vnd.ms-excel.sheet.macroEnabled.12";
const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

let wasmModule: WebAssembly.Module;
let book: OpenBook | null = null;
let bookIds = 0;
/** The macros of the open workbook: compiled (enabled) or not. */
/** The program of the macros: compiled, its entries, and its sources converted from the VBA (`mappedSources`). */
let program: { js: { path: string; text: string }[]; entries: string[]; mapped: MappedSource[] } | null = null;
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

/** The steps to undo and to redo dropped (those of the workbook kept open too): the macros ran on the workbook, or changed it. */
function clearHistory(which: "all" | "redo" = "all") {
    const steps = which === "all" ? [...history.undo, ...history.redo] : history.redo;
    forgetKept(steps);
    if (which === "all") history.undo = [];
    history.redo = [];
}

/**
 * The edits made on the page since the workbook was opened, undone and made again, a line each
 * (RAS ROADMAP #77): ［ファイル］ saves them (`*.edits.jsonl`), which `ras book replay` plays
 * again on the workbook as it was opened (and checks against the same edits made on the
 * file). What the macros changed is in it as the workbook they left (`{ book }`, `recordBook`):
 * the parts of its file that differ from the file of the last (`last`; the first, from the
 * workbook as it was opened, `base`), taken once the workbook is left alone for a while, or
 * before the next edit (`captureBook`). `macros`: what they changed could not be taken.
 */
const recording: {
    lines: string[];
    macros: boolean;
    /** The workbook's file as it was opened. */
    base: Uint8Array | null;
    /** The file of the last `{ book }` (`recordForm`). */
    last: Uint8Array | null;
    /** The macros changed the workbook since the last `{ book }`. */
    pending: boolean;
    capturing: Promise<void> | null;
    /** The steps `{ book }` still being worked out (`recordStep`), one after the other. */
    working: Promise<void>;
    timer: number;
} = { lines: [], macros: false, base: null, last: null, pending: false, capturing: null, working: Promise.resolve(), timer: 0 };

/** The recording started again, on the workbook as it is now opened (`base`). */
function startRecording(base: Uint8Array) {
    clearTimeout(recording.timer);
    Object.assign(recording, { lines: [], macros: false, base, last: null, pending: false, capturing: null, working: Promise.resolve(), timer: 0 });
}

/** The worker the steps `{ book }` of the recording are worked out in (`recordStep`): a second or more for a large workbook, which the page does not wait for. */
let recorder: { worker: Worker; asked: Map<number, (m: Extract<FromWorker, { type: "recorded" }>) => void>; next: number } | null = null;

function recordStep(base: Uint8Array, last: Uint8Array | null, bytes: Uint8Array): Promise<Extract<FromWorker, { type: "recorded" }>> {
    if (!recorder) {
        const worker = new Worker(versioned("app/worker.js"), { type: "module" });
        const r = (recorder = { worker, asked: new Map(), next: 1 });
        worker.onmessage = (e: MessageEvent<FromWorker>) => {
            const m = e.data;
            if (m.type !== "recorded") return;
            const done = r.asked.get(m.id);
            r.asked.delete(m.id);
            done?.(m);
        };
        worker.onerror = () => {
            for (const done of r.asked.values()) done({ type: "recorded", id: 0, line: null, form: null, error: "the worker stopped" });
            r.asked.clear();
            if (recorder === r) recorder = null;
        };
    }
    const r = recorder;
    const id = r.next++;
    return new Promise((resolve) => {
        r.asked.set(id, resolve);
        r.worker.postMessage({ type: "record", id, module: wasmModule, lang, base, last, bytes } satisfies ToWorker);
    });
}

/**
 * The macros changed the workbook: the workbook they left is taken into the recording once it is
 * left alone for a while (or before the next edit). `soon`: they did as something done on the page
 * raised their events (an edit, a click), taken soon, while the next is typed: before the next
 * edit, the page waits for the worker to write the workbook's file (a second for a large
 * workbook). Else (`Application.OnTime`, which may change it every second) once it is left alone.
 */
function macrosChanged(soon = false) {
    if (!book) return;
    recording.pending = true;
    clearTimeout(recording.timer);
    recording.timer = window.setTimeout(() => void captureBook(), soon ? SOON_MS : IDLE_MS);
}

/** How long the workbook the macros changed as something done on the page raised their events is left alone before it is taken into the recording. */
const SOON_MS = 300;

/** The workbook as the macros left it, as a step of the recording (`{ book }`), when they changed it since the last. */
async function captureBook(): Promise<void> {
    for (;;) {
        if (recording.capturing) {
            await recording.capturing;
            continue;
        }
        if (!recording.pending || !book || !recording.base) return;
        recording.pending = false;
        clearTimeout(recording.timer);
        const of = book;
        // (The recording of this workbook: not one started since.)
        const base = recording.base;
        const same = () => book === of && recording.base === base;
        recording.capturing = (async () => {
            try {
                const bytes = await current();
                if (!same()) return;
                // (Its place among the steps kept now, what it is worked out after: the page goes
                // on meanwhile.)
                const lines = recording.lines;
                const at = lines.push("") - 1;
                recording.working = recording.working.then(async () => {
                    if (!same()) return;
                    const m = await recordStep(base, recording.last, bytes);
                    if (!same()) return;
                    if (m.error || !m.form) {
                        // (Not taken: the steps after it may not be played again as they were made.)
                        recording.macros = true;
                        return;
                    }
                    if (m.line) lines[at] = m.line;
                    recording.last = m.form;
                });
            } catch {
                // (Not taken: the steps after it may not be played again as they were made.)
                if (same()) recording.macros = true;
            }
        })().finally(() => {
            if (recording.base === base) recording.capturing = null;
        });
    }
}

/** A step of the recording: `{ edit }`, `{ undo: true }` or `{ redo: true }`. */
function record(step: { edit: unknown } | { undo: true } | { redo: true }) {
    recording.lines.push(JSON.stringify(step));
}

/** ［ファイル］ > 編集の記録を保存: the recording, downloaded as `<workbook>.edits.jsonl` (with the workbook as the macros left it). */
async function saveRecording() {
    if (!book) return;
    await captureBook();
    await recording.working;
    const lines = recording.lines.filter(Boolean);
    if (!book || !lines.length) return;
    const header: Record<string, unknown> = { ras: "edits", version: 2, workbook: book.name };
    if (recording.macros) header.macros = true;
    const stem = book.name.replace(/\.[^.]+$/, "");
    download(`${stem}.edits.jsonl`, [JSON.stringify(header), ...lines].join("\n") + "\n", "application/jsonl");
}

/**
 * The workbook's file with what was typed into its cells since it was read (`typed`), written
 * now: before anything that takes the file (saving, an edit of another kind, the macros).
 */
function settle(): Uint8Array {
    if (!book) throw new Error("no workbook");
    if (book.typed) {
        const was = book.bytes;
        book.bytes = liveBytes(was);
        book.typed = false;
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
    vbe?.print(text, stream);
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
/**
 * The page opened with a workbook (a link's, or a file of the system): the home is hidden and the
 * circle shown alone, from the page's first paint (app/index.html sets the class) until the
 * workbook is read, or cannot be (then the home).
 */
const OPENING = "opening";
function startOpening() {
    document.documentElement.classList.add(OPENING);
    $("busy-text").textContent = t("ブックを開いています…", "Opening the workbook…");
}
function endOpening() {
    document.documentElement.classList.remove(OPENING);
    // (Reloaded, the page is not given the file again: the home at once.)
    const url = new URL(location.href);
    if (!url.searchParams.has("launch")) return;
    url.searchParams.delete("launch");
    window.history.replaceState(window.history.state, "", url);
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
        item(t("空白のブックを作成", "Create a Blank Workbook"), "", () => void newBook()),
        item(t("開く…", "Open…"), "Ctrl+O", () => void chooseFile()),
        item(t("保存", "Save"), "Ctrl+S", () => void saveBook(), !book),
        item(t("名前を付けて保存…", "Save As…"), "Ctrl+Shift+S", () => void saveBook(true), !book),
        item(t("ほかのブックと比較…", "Compare with Another Workbook…"), "", () => $<HTMLInputElement>("compare-file").click(), !book),
        item(t("印刷…", "Print…"), "Ctrl+P", () => frame.postMessage({ type: "print", sheet: null, how: "preview", pages: null }, "*"), !book),
        item(t(`編集の記録を保存（${recording.lines.filter(Boolean).length} 手順）`, `Save the Edits Recorded (${recording.lines.filter(Boolean).length} steps)`), "", () => void saveRecording(), !book || (!recording.lines.length && !recording.pending)),
        sep(),
        item(t("マクロ…", "Macros…"), "Alt+F8", () => void runMacro(), !program),
        item(t("コード（マクロのソースの編集）", "Code (Edit the Sources of the Macros)"), "Alt+F11", () => vbe.open(), !book),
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
    if (book) {
        book.handedUnsaved = false;
        if (on) book.edits++;
    }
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
    $("vbe-toggle").hidden = !book;
    vbe?.state();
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
    let index: string;
    try {
        // (The sheet shown first with its cells, the others read once it is drawn: `filling`.)
        [data, index] = viewPageFirst(bytes, file.name, true);
    } catch (e) {
        toast(t(`ブックを読み込めません: ${(e as Error).message}`, `Cannot read the workbook: ${(e as Error).message}`));
        return;
    }
    void endSession(null, false, false);
    program = null;
    clearHistory();
    macroFiles.clear();
    userFiles = [];
    linkFiles.clear();
    placeToShow = null;
    unmountAll();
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
    book = { id: ++bookIds, name: file.name, bytes, typed: false, handle, web, sourcesEdited: false, edits: 0 };
    if (handle) void addRecent(handle);
    dropSpare();
    startRecording(bytes);
    prepared = { bytes, data, index: JSON.parse(index) as SheetIndex };
    dirty = false;
    $("output").textContent = "";
    $("welcome").hidden = true;
    endOpening();
    $("book-frames").hidden = false;
    renderTitle();
    renderBook();
    vbe.reload();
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

/** A workbook handed from a page to another. `link`: opened from a link, at the place `to` ("" for none). `unsaved`: with changes of a program's not saved. */
interface Handed {
    name: string;
    bytes: Uint8Array;
    handle: FileSystemFileHandle | null;
    link?: { to: string };
    unsaved?: boolean;
}

/** Keeps a workbook for the page that opens it (`#open=<key>`): its key. */
async function keepHanded(handed: Handed): Promise<string> {
    const db = await handoverDb();
    const key = crypto.randomUUID();
    await new Promise<void>((resolve, reject) => {
        const tx = db.transaction(HANDOVER, "readwrite");
        tx.objectStore(HANDOVER).put({ ...handed, at: Date.now() }, key);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
    });
    db.close();
    return key;
}

/** The page is being left for another version's (`handOver`): the circle stays until then. */
let leaving = false;

/** A workbook handed to another version's page (`page`, from app/): kept for it (same origin), then that page opened. False if it cannot be. */
async function handOver(page: string, name: string, bytes: Uint8Array, handle: FileSystemFileHandle | null): Promise<boolean> {
    try {
        const key = await keepHanded({ name, bytes, handle });
        dirty = false;
        leaving = true;
        location.assign(`app/${page}${location.search}#open=${key}`);
        return true;
    } catch {
        return false;
    }
}

/** The workbook another page handed to this one (`#open=<key>`), taken out of where it was kept. */
async function takeHandedOver(key: string): Promise<Handed | null> {
    try {
        const db = await handoverDb();
        const got = await new Promise<Handed | undefined>((resolve, reject) => {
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
        return got ? { name: got.name, bytes: got.bytes, handle: got.handle ?? null, link: got.link, unsaved: got.unsaved } : null;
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
        if (!web.vba) return notice(null);
        // (A workbook whose macros are VBA: converted to RAS as it is opened, without asking. The
        // bar then tells what it became, and asks whether to enable the macros.)
        if (!book.convertTried) {
            book.convertTried = true;
            void convertMacros();
            return;
        }
        notice(t("このブックのマクロは VBA で書かれていますが、RAS に変換できませんでした。マクロなしで表示しています。", "The macros of this workbook are written in VBA, but they could not be converted to RAS. It is shown without its macros."), "error");
        return;
    }
    const lines = [
        web.converted
            ? t(
                  "セキュリティの警告: このブックのマクロは VBA で書かれているため、RAS に変換して動かします（試験的）。信頼できるブックのときだけ有効にしてください。",
                  "Security warning: the macros of this workbook are written in VBA: they are converted to RAS and run so (experimental). Enable them only if you trust the workbook.",
              )
            : t(`セキュリティの警告: このブックにはマクロが含まれています（RAS ${web.ras} が書き込んだソース）。信頼できるブックのときだけ有効にしてください。`, `Security warning: this workbook has macros (sources written by RAS ${web.ras}). Enable them only if you trust the workbook.`),
    ];
    lines.push(...freshnessLines(web));
    const remember = el("input");
    remember.type = "checkbox";
    const label = el("label");
    label.append(remember, t("次からこのブックでは確認しない", "Don't ask again for this workbook"));
    notice(lines.join("\n"), "", [button(t("マクロを有効にする", "Enable macros"), () => void enableMacros(remember.checked), true), label]);
}

/** What the bar tells of how the VBA of the workbook stands to the embedded sources. */
function freshnessLines(web: WebInfo): string[] {
    if (web.converted) return web.converted;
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

/**
 * The VBA of a workbook without embedded sources converted to a RAS project (`convertVba`,
 * spec §14.10.12): the project then stands for embedded sources, and the bar asks whether to
 * enable its macros, with what of the VBA cannot run.
 */
async function convertMacros() {
    const of = book;
    if (!of || of.web.embedded) return;
    let out: ConvertedVba;
    try {
        out = JSON.parse(await busy(() => convertVba(settle(), of.name, JSON.stringify(vbaOf(of)?.edits ?? {})), t("VBA を変換しています…", "Converting the VBA…")));
    } catch (e) {
        out = { error: String((e as Error).message || e) };
    }
    if (book !== of) return;
    const v = vbaOf(of);
    if (v) v.conversion = out;
    if (out.error || !out.files || out.errors?.length) {
        vbe.converted(of, out);
        notice([t("このブックの VBA は変換できませんでした。マクロなしで表示しています。", "The VBA of this workbook could not be converted. It is shown without its macros."), ...(out.error ? [out.error] : (out.messages ?? []).slice(0, 12))].join("\n"), "error");
        return;
    }
    of.web = { ...of.web, embedded: true, files: out.files, ras: rasVersion(), converted: convertedLines(out, true) };
    showTrustBar();
    vbe.reload();
}

/** What `convertVba` returns. */
type ConvertedVba = VbaConversion & { files?: { path: string; text: string }[]; messages?: string[] };

/** What the bar tells of a conversion: the first of what cannot run (`printed`: all of it in the output pane). */
function convertedLines(out: ConvertedVba, printed: boolean): string[] {
    const lines = out.messages ?? [];
    const shown = lines.slice(0, 8);
    if (lines.length > shown.length) shown.push(printed ? t(`…ほか ${lines.length - shown.length} 行（［出力］に表示しています）`, `… and ${lines.length - shown.length} more lines (shown in the output)`) : t(`…ほか ${lines.length - shown.length} 行`, `… and ${lines.length - shown.length} more lines`));
    if (printed && lines.length > 8) print(`${lines.join("\n")}\n`);
    return shown;
}

/**
 * The VBA project of `b` as the code editor shows it: for a workbook whose macros are VBA (it has
 * no RAS sources of its own: the sources it has are converted from the VBA, or none).
 */
function vbaOf(b: OpenBook): OpenVba | null {
    if (b.vba !== undefined) return b.vba;
    b.vba = null;
    const web = b.web;
    if (!web.vba || web.error || (web.embedded && !web.converted)) return null;
    try {
        const out = JSON.parse(vbaModules(b.bytes)) as { error?: string; workbook: string; modules: VbaModule[] };
        if (!out.error) b.vba = { workbook: out.workbook, base: out.modules, edits: {}, conversion: null };
    } catch {
        // (Not shown: the editor tells of the workbook's sources only.)
    }
    return b.vba;
}

/** The VBA edited in the editor: kept (saved with the workbook: `writeVba`), and converted to RAS again. */
function vbaEdit(id: number, modules: Record<string, string>) {
    const b = book;
    if (!b || b.id !== id) return;
    const v = vbaOf(b);
    if (!v) return;
    const edits: Record<string, string> = {};
    for (const m of v.base) if (typeof modules[m.name] === "string" && modules[m.name] !== m.code) edits[m.name] = modules[m.name];
    if (JSON.stringify(edits) === JSON.stringify(v.edits)) return;
    v.edits = edits;
    setDirty(true);
    reconvert(b);
}

/** The VBA of `b` (with its edits) converted to RAS again: the sources the macros run, as Excel would run the VBA edited. */
function reconvert(b: OpenBook) {
    const v = vbaOf(b);
    if (!v) return;
    let out: ConvertedVba;
    try {
        out = JSON.parse(convertVba(b.bytes, b.name, JSON.stringify(v.edits)));
    } catch (e) {
        out = { error: String((e as Error).message || e) };
    }
    v.conversion = out;
    if (!out.error && out.files) {
        const before = b.web.converted;
        b.web = { ...b.web, embedded: true, files: out.files, ras: rasVersion(), converted: convertedLines(out, false) };
        // (The worker made ready compiled the sources before the edit.)
        dropSpare();
        if (program) reloadSoon();
        if (!before) {
            // (Converted the first time: the editor takes the sources as read-only ones.)
            showTrustBar();
            vbe.reload();
            return;
        }
        vbe.state();
    }
    vbe.converted(b, out);
}

/**
 * The sources of `b` converted from its VBA, each with the VBA it was converted from and the line
 * of the VBA of each of its lines: the browser's developer tools show the VBA (and its
 * breakpoints are set there) when the program is debugged (spec §14.10.12).
 */
function mappedSources(b: OpenBook): MappedSource[] {
    const v = b.web.converted ? vbaOf(b) : null;
    const out: MappedSource[] = [];
    for (const m of v?.conversion?.modules ?? []) {
        const base = v!.base.find((x) => x.name.toLowerCase() === m.name.toLowerCase());
        if (!base || !m.lines?.length) continue;
        const ext = base.kind === "standard" ? "bas" : base.kind === "form" ? "frm" : "cls";
        out.push({ path: m.path, url: `ras://VBAProject/${base.name}.${ext}`, text: v!.edits[base.name] ?? base.code, lines: m.lines });
    }
    return out;
}

/** The workbook's file `bytes` with the VBA edited in the editor written into it. */
function withVba(of: OpenBook, bytes: Uint8Array): Uint8Array {
    const edits = of.vba?.edits;
    if (!edits || !Object.keys(edits).length) return bytes;
    const packed = writeVba(bytes, of.name, JSON.stringify(edits));
    try {
        return packed.bytes;
    } finally {
        packed.free();
    }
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
    const of = book;
    const out = (await busy(async () => {
        const bytes = settle();
        // (Compiled ahead by the worker made ready for this file: `prepareMacros`.)
        const ahead = spare && spare.of === of && spare.bytes === bytes ? await spare.compiled : null;
        if (ahead !== null) return JSON.parse(ahead);
        return JSON.parse(compile(JSON.stringify({ ...compileInput(of, bytes), sheetControls: JSON.parse(sheetControls(bytes)) ?? undefined, js: true })));
    }, t("マクロを準備しています…", "Preparing the macros…"))) as {
        diagnostics: { path: string | null; line: number; col: number; severity: string; code: string; message: string }[];
        js: { path: string; text: string }[] | null;
        entries: string[];
    };
    const errors = out.diagnostics.filter((d) => d.severity === "error");
    if (errors.length || !out.js) {
        const shown = errors.slice(0, 5).map((d) => `${d.path ?? ""}${d.path ? `:${d.line + 1}:${d.col + 1}: ` : ""}${d.code} ${d.message}`);
        // (Sources edited here: their errors are the user's, shown in the editor's 問題 too.)
        if (of.sourcesEdited) {
            notice([t("ソースにエラーがあるため、マクロを開始できません。エディターの［問題］を見てください。", "The macros cannot start: the sources have errors. See Problems in the editor."), ...shown].join("\n"), "error");
            renderTitle();
            return;
        }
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
    program = { js: out.js, entries: out.entries, mapped: mappedSources(of) };
    programSources = sourcesKey(of);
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

/**
 * What compiling the embedded sources of `b` takes of them and of its file `bytes` (the controls
 * of its sheets and `js` are added where they are compiled).
 */
function compileInput(b: OpenBook, bytes: Uint8Array): Record<string, unknown> {
    const texts = (b.web.files ?? []).filter((f): f is { path: string; text: string } => "text" in f);
    return {
        files: texts.filter((f) => f.path.endsWith(".ras") || /^forms\/[^/]+\.form\.json$/i.test(f.path)),
        // (The program finds its workbook by ras.toml's `workbook`, which the embedding leaves out.)
        toml: withWorkbook(tomlOf(b) ?? "", b.name),
        sheets: codeNames(bytes),
    };
}

/** The files of the run: the embedded sources, and the workbook where ras.toml says. */
function runFiles(b: OpenBook): { path: string; data: string | Uint8Array }[] {
    const files: { path: string; data: string | Uint8Array }[] = (b.web.files ?? []).map((f) => ("text" in f ? { path: f.path, data: f.path === "ras.toml" ? withWorkbook(f.text, b.name) : f.text } : { path: f.path, data: new Uint8Array(f.bytes) }));
    files.push({ path: b.name, data: b.bytes });
    return files;
}

/**
 * The worker of the macros of the workbook shown (`of`) made ready before they are enabled: its
 * wasm module started and the workbook's file as it was then (`bytes`) read (`prepare`), which
 * the program then takes when it opens the same file (a second for a large workbook); the
 * embedded sources compiled (`compiled`: `compile`'s answer, null when they are to be compiled
 * here); and the workbook drawn as its page shows it, with the widths of the fonts' digits the
 * page told (`digits`), so that the page stays as it is when the program starts (`startSession`).
 * Others would take what the user does next.
 */
let spare: { worker: Worker; of: OpenBook; bytes: Uint8Array; compiled: Promise<string | null>; digits: string | null } | null = null;

/** The widths of the digits of the fonts the pages told (`fontDigits`), as JSON; null: none yet. */
let digitsTold: string | null = null;
const digitsOf: Record<string, unknown> = {};

/** A workbook with macros shown, theirs not enabled: their worker made ready (`spare`). */
function prepareMacros() {
    const b = book;
    if (!b || session || program || spare?.of === b || !b.web.embedded || !b.web.files || !crossOriginIsolated) return;
    makeSpare(b, true);
}

/**
 * The worker of the macros of `b` made ready (`spare`): the workbook's file read and drawn as
 * the page shows it, the sources compiled too with `compile` (else `compiled` is null, they
 * are compiled by the page).
 */
function makeSpare(b: OpenBook, compile: boolean) {
    dropSpare();
    const worker = new Worker(versioned("app/worker.js"), { type: "module" });
    let done: (out: string | null) => void = () => {};
    const compiled = new Promise<string | null>((resolve) => (done = resolve));
    worker.onmessage = (e: MessageEvent<FromWorker>) => {
        if (e.data.type === "compiled") done(e.data.out);
    };
    worker.onerror = () => done(null);
    // (Typed into since it was read: the macros run on another file, which this one is only read for.)
    let input: Record<string, unknown> | undefined;
    try {
        input = b.typed || !compile ? undefined : compileInput(b, b.bytes);
    } catch {
        input = undefined;
    }
    if (!input) done(null);
    worker.postMessage({ type: "prepare", module: wasmModule, lang, bytes: b.bytes, compile: input, name: b.typed ? undefined : b.name, digits: digitsTold } satisfies ToWorker);
    spare = { worker, of: b, bytes: b.bytes, compiled, digits: digitsTold };
}

/** `prepareMacros`, once the page drawn had the time to tell the widths of its fonts' digits (which the worker draws with). */
function prepareMacrosSoon() {
    setTimeout(prepareMacros, 150);
}

function dropSpare() {
    spare?.worker.terminate();
    spare = null;
}

/** The worker made ready for the workbook `of` (`prepareMacros`), taken. */
function takeSpare(of: OpenBook): Worker | null {
    const s = spare;
    spare = null;
    if (s && s.of === of) {
        s.worker.onmessage = null;
        s.worker.onerror = null;
        return s.worker;
    }
    s?.worker.terminate();
    return null;
}

/**
 * The program started on the workbook as it is now (`ras-main.js --serve`). `quiet`: started
 * again with the sources edited (`reloadMacros`): the workbook is not opened again
 * (`Workbook_Open` is not raised), and the mode (run or design) stays.
 */
async function startSession(quiet = false) {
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
    // The page as it is stays when the worker made ready drew the same workbook ahead
    // (`prepareMacros`: the same file, the same widths of digits) and the program left it as it
    // is drawn, or changed cells of it: the page is told what changed and that the program
    // runs, instead of being made again of the whole workbook (most of what enabling the
    // macros of a large workbook took). `kept`: the page, the print of what it drew, its sheet.
    let kept: { frame: Window; print: string; sheet: string | null } | null = null;
    // (The rows left out of a large sheet drawn first, given now: the page then has what the
    // worker drew.)
    if (filling && filling.rows && filling.book === opened) {
        while (moreRows());
        filling.rows = false;
        if (!filling.names.length) {
            clearTimeout(filling.timer);
            filling = null;
        }
    }
    const d = drawn;
    if (spare && spare.of === opened && spare.bytes === opened.bytes && spare.digits === digitsTold && d && d.frame && pageShown(d) && !filling && !prepared) {
        const print = viewPrint(opened.bytes);
        const sheet = (viewState as { sheet?: unknown } | null)?.sheet;
        if (print !== undefined) kept = { frame: d.frame, print, sheet: typeof sheet === "string" ? sheet : null };
    }
    // (The page's own worker URL under app/: sw.js gives it the Content-Security-Policy of RAS on web.)
    const worker = takeSpare(opened) ?? new Worker(versioned("app/worker.js"), { type: "module" });
    const excels = otherExcels(worker, versioned("app/worker.js"), (text, stream) => print(text, stream));
    const s: Session = { id: ++sessionIds, worker, bytes: opened.bytes, stale: false, changes: 0, controls: null, sheet: null, waiting: new Map(), posting: null, asked: new Map(), taking: null, idle: 0, dead: false, redraws: 0, first: true, same: null, next: 1, report: [], keys: [], ribbon: { values: null, local: {}, loaded: false, rev: 0 }, prints: [], activating: 0 };
    const started = new Promise<Extract<FromWorker, { type: "reply" }>>((resolve, reject) => {
        s.waiting.set(0, resolve);
        worker.onmessage = async (e: MessageEvent<FromWorker>) => {
            const m = e.data;
            if (excels.handle(m)) return;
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
                if (session === s) changed(s, m.reply, m.snapshot, null, false, true);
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
    worker.postMessage({ type: "serve", module: wasmModule, job: { kind: "serve", js: program.js, files: runFiles(opened), target: "", mapped: program.mapped }, open: !quiet, shared, forms, lang, files: true, view: { name: opened.name, excel: true, run: quiet ? running : true, drawings: opened.bytes, shown: kept ? { print: kept.print, sheet: kept.sheet } : undefined } } satisfies ToWorker);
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
    if (!quiet) running = true;
    const view = r.snapshot?.view;
    if (kept && view && !view.full && drawn && drawn.frame === kept.frame && pageShown(drawn, false)) {
        // (The program's worker had the workbook as the page shows it: the page stays.)
        drawn.key = pageKey();
        s.sheet = r.reply.where?.sheet ?? null;
        changed(s, r.reply, r.snapshot, kept.frame);
        tellProgram(kept.frame);
        renderTitle();
        return;
    }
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
 * undo, as what the macros did does). `asked`: the sheet the page made active itself (`activate`),
 * already shown there, or another sheet by then: the page is not drawn again for it, and is not
 * told to show it when it is drawn again for what the program changed.
 */
function changed(s: Session, reply: ServeReply, snapshot: ServeSnapshot | null, frame: Window | null, edited = false, background = false, asked?: string): boolean {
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
    // `ThisWorkbook.Save`: saved over its file (`saveBook`), once the workbook is as the program left it.
    // (The workbooks it left open are shown after that: a page behind another tab draws nothing, and would not save.)
    if ((reply.saved || reply.opened) && session === s)
        setTimeout(async () => {
            if (reply.saved) await saveBook(false, true);
            if (reply.opened && session === s) await showOpened(reply.opened);
        }, 0);
    const errors = runReport(reply);
    for (const e of errors) print(`${e}\n`, "stderr");
    if (reply.prints?.length) s.prints.push(...reply.prints);
    const sheet = reply.where?.sheet ?? s.sheet;
    // (A sheet the page made active is not shown again: a tab clicked meanwhile would be lost.)
    const own = asked !== undefined && sheet === asked;
    const redraw = !!snapshot || (!own && sheet !== s.sheet);
    const same = s.same;
    s.same = null;
    if (snapshot) {
        if (!edited) {
            clearHistory();
            macrosChanged(!background);
        }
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
            else renderBook(view ? view.json : null, own);
        }
    } else if (errors.length && frame) {
        frame.postMessage({ type: "error", message: errors.join("\n") }, "*");
    } else if (errors.length) {
        toast(errors.join("\n"));
    }
    if (session === s) flushPrints();
    // (Edits not taken while the program was busy: taken now that it is done.)
    if (notReloaded === "busy" && session === s) reloadSoon(50);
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
 * workbook put where the program reads it, its path given as `req.file`. Before what the user
 * starts, the program is given again the files that changed since it was given them (`renewals`).
 */
function request(s: Session, req: Record<string, unknown>, file?: { name: string; bytes: Uint8Array }): Promise<Extract<FromWorker, { type: "reply" }>> {
    const n = s.next++;
    return new Promise((resolve) => {
        s.waiting.set(n, resolve);
        const post = (renew: RenewedFile[]) => {
            if (renew.length)
                s.waiting.set(n, (r) => {
                    renewed(renew, r.reply.renewed ?? []);
                    resolve(r);
                });
            s.worker.postMessage({ type: "request", id: n, request: req, file, renew: renew.length ? renew : undefined } satisfies ToWorker);
        };
        const start = STARTS.has(String(req.op)) && [...linkFiles.values()].some((f) => f.read);
        if (!start && !s.posting) return post([]);
        const posting = (s.posting ?? Promise.resolve())
            .then(() => (start ? renewals() : []))
            .catch(() => [])
            .then((renew) => {
                if (s.posting === posting) s.posting = null;
                post(renew);
            });
        s.posting = posting;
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
type Patch = { sheets: { name: string; restyled?: number[] | Uint32Array; cells?: unknown[] | string; cellsText?: number }[] };

/**
 * The rows the page showed with their cells when it posted its last edit or step to undo (its
 * `near`, as JSON): what the edit changes there is drawn first (`editLive`), the cells far from
 * them when the page asks for them (`{ type: "more" }`, `moreLive`).
 */
let shownNear: string | undefined;

/**
 * What the wasm answered of an edit (`editLive`, `undoLive`: `patch` under that key) or of what
 * a program changed (`viewChanges`: the patch itself), read: JSON on the first line; the lines
 * after it are the JSON text of the cells of the sheets that have many (`cellsText`: which
 * line), given to the page as text (`cells`), which reads it itself. Read here, tens of thousands
 * of cells took longer to reach the page (read, then copied to it one by one) than to calculate.
 */
function readPatch<T>(text: string, patchOf: (v: T) => Patch | undefined): T {
    const end = text.indexOf("\n");
    if (end < 0) return JSON.parse(text) as T;
    const v = JSON.parse(text.slice(0, end)) as T;
    const parts = text.slice(end + 1).split("\n");
    for (const p of patchOf(v)?.sheets ?? []) {
        if (typeof p.cellsText !== "number") continue;
        p.cells = parts[p.cellsText];
        delete p.cellsText;
    }
    return v;
}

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

/** Whether the page drawn `d` is the one shown, ready to take what changes (`keyed`: drawn for what is shown now, `pageKey`). */
function pageShown(d: NonNullable<typeof drawn>, keyed = true): boolean {
    const shown = $<HTMLIFrameElement>("book");
    return (!keyed || d.key === pageKey()) && d.ready && !!d.frame && !incoming && !!shown.offsetParent && shown.contentWindow === d.frame;
}

/** Tells the page `frame` of the program: whether it runs, its mode, the keys and the ribbon's state it has. */
function tellProgram(frame: Window) {
    frame.postMessage({ type: "events", on: true, run: !!session && running, session: session?.id, edits: !!session, keys: session?.keys ?? [], ribbon: session?.ribbon.values ?? null, ribbonLocal: session?.ribbon.local ?? {} }, "*");
}

/**
 * What changed of the program's workbook (`ServeSnapshot.view`, not `full`), posted to the page
 * drawn, which draws it again in place; the page made again when it is not there to take it.
 */
function showPatch(s: Session, json: string) {
    const d = drawn;
    if (!d || !pageShown(d)) return renderBook();
    const patch = readPatch<Patch>(json, (p) => p);
    // (No longer the sheets posted: compared again when the workbook is.)
    for (const p of patch.sheets) d.sheets.delete(p.name);
    postPatch(d.frame!, patch);
    if (s.report.length) d.frame!.postMessage({ type: "error", message: s.report.splice(0).join("\n") }, "*");
}

/** The page of the program's workbook, made again of what its worker draws of it now. */
async function redrawSession(s: Session, kept = false) {
    const n = ++s.redraws;
    const m = await ask<"view">(s, { type: "view", run: running });
    if (session !== s || n !== s.redraws || !book) return;
    const view = m?.snapshot?.view;
    if (view) s.controls = m!.snapshot!.controls;
    // (The worker cannot draw it: of the file last taken.)
    renderBook(view ? view.json : viewRunData(s.bytes, book.name, book.bytes, s.sheet ?? undefined, s.controls ?? undefined, running, true), kept);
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
    await runEntry(entries[i]);
}

/** A macro run by its name (`Module.name`), the program started first when it is not running; `debug`: the debug run. */
async function runEntry(entry: string, debug = false) {
    if (!program) return;
    if (!program.entries.includes(entry)) {
        toast(t(`${entry} は実行できるマクロではありません。`, `${entry} is not a macro that can be run.`));
        return;
    }
    if (!session) await startSession();
    const s = session;
    if (!s) return;
    const r = await busyLater(request(s, debug ? { op: "run", entry, debug } : { op: "run", entry }));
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
let drawn: { key: string; frame: Window | null; ready: boolean; sheets: SheetTexts } | null = null;

/**
 * The sheets of the page drawn as the JSON text each was posted as, to post again only those
 * that changed. Of a workbook just read (`viewPageFirst`), its data is only read for them when
 * they are first needed: megabytes for a large sheet, a second or so to read and write again.
 */
class SheetTexts {
    private map = new Map<string, string>();
    /** (The sheets given before, read again since, then changed: not taken of `raw`.) */
    private gone = new Set<string>();
    constructor(private raw: string | null = null) {}
    static of(map: Map<string, string>): SheetTexts {
        const t = new SheetTexts();
        t.map = map;
        return t;
    }
    get(name: string): string | undefined {
        this.load();
        return this.map.get(name);
    }
    set(name: string, text: string) {
        this.map.set(name, text);
    }
    delete(name: string) {
        this.map.delete(name);
        if (this.raw !== null) this.gone.add(name);
    }
    private load() {
        if (this.raw === null) return;
        const data = JSON.parse(this.raw) as { sheets: { name: string }[] };
        this.raw = null;
        for (const x of data.sheets) if (!this.map.has(x.name) && !this.gone.has(x.name)) this.map.set(x.name, JSON.stringify(x));
        this.gone.clear();
    }
}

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

/** The data of the page of a workbook just read (`viewPageFirst`), drawn first. */
let prepared: { bytes: Uint8Array; data: string; index: SheetIndex } | null = null;

/** The sheets of the data of a page: their names, whether they are visible and still to be read. */
type SheetIndex = { name: string; pending?: boolean; visible?: string; later?: boolean }[];

/**
 * The sheets of the workbook drawn first (`viewPageFirst`) still to be read (`pending` on the
 * page), read one at a time once it is drawn and posted to it (`{ type: "sheets", ... }`), the
 * page staying usable in between. Left when the workbook changes.
 *
 * Before them, `rows`: the cells of the rows of a large sheet drawn first that it left out
 * (`later` in its index: it drew those shown first), given a part at a time (`moreLive`, a patch
 * the page takes whatever it is doing). Of the workbook `book`: what is typed into it meanwhile
 * is given with them (and those cells, where the edits moved them).
 */
let filling: { bytes: Uint8Array; names: string[]; timer: number; rows: boolean; book: OpenBook } | null = null;

/** The cells (as places, rows by columns) of the rows left out given at a time (`filling.rows`): some tens of milliseconds. */
const ROWS_STEP = 20_000;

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
    if (f.rows) {
        if (!book || book !== f.book || session || !d || !d.ready || !d.frame) {
            filling = null;
            return;
        }
        if (moreRows()) return fillLater();
        f.rows = false;
    }
    if (!book || book.bytes !== f.bytes || session || !d || !d.ready || !d.frame) {
        filling = null;
        return;
    }
    const name = f.names.shift();
    if (name === undefined) {
        filling = null;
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
    else filling = null;
}

/**
 * The formulas with INDIRECT, OFFSET and the like of the workbook drawn, whose references the
 * wasm learns (`learnLive`) a few at a time while the page is idle, once its sheets are read:
 * until they are learnt, every edit calculates them all (the first edit of a workbook with
 * twenty thousand of them took a third of a second more). Left when the workbook changes, and
 * once an edit calculated them.
 */
let learning: { bytes: Uint8Array; handle: number } | null = null;

/** The formulas learnt at a time (some milliseconds). */
const LEARN_STEP = 256;

function learnLater() {
    if (!book || session || (learning && learning.bytes === book.bytes)) return;
    learning = { bytes: book.bytes, handle: 0 };
    learnNext();
}

function learnNext() {
    const l = learning;
    if (!l) return;
    if (typeof requestIdleCallback === "function") l.handle = requestIdleCallback(learnStep, { timeout: 3000 });
    else l.handle = window.setTimeout(() => learnStep(null), 50);
}

function learnStep(deadline: IdleDeadline | null) {
    const l = learning;
    if (!l) return;
    if (!book || book.bytes !== l.bytes || session) {
        learning = null;
        return;
    }
    // (The sheets still to be read first: the page shows them.)
    if (filling) return learnNext();
    const until = performance.now() + Math.min(deadline ? deadline.timeRemaining() : 10, 40);
    do {
        let left: number;
        try {
            left = learnLive(l.bytes, LEARN_STEP);
        } catch {
            left = 0;
        }
        if (left === 0) {
            learning = null;
            return;
        }
    } while (performance.now() < until - 5);
    learnNext();
}

/**
 * Of the rows of a large sheet left out when it was drawn, or of the cells an edit changed far
 * from those shown (`moreLive`), a part given to the page: whether there are more.
 */
function moreRows(): boolean {
    if (!book || session) return false;
    const rest = moreLive(book.bytes, book.name, true, ROWS_STEP);
    if (rest === undefined) return false;
    const out = readPatch<{ patch?: Patch & { more?: boolean }; data?: boolean }>(rest, (o) => o.patch);
    showLive(out);
    return !!out.patch?.more;
}

/** The sheets of `index` still to be read (`pending`), read once the page is drawn: the visible ones first, in the order of their tabs; before them, the rows left out of the sheet drawn first (`later`). */
function startFilling(index: SheetIndex) {
    const pending = index.filter((x) => x.pending);
    const rows = index.some((x) => x.later);
    if (book && (pending.length || rows)) filling = { bytes: book.bytes, names: [...pending.filter((x) => x.visible === "visible"), ...pending.filter((x) => x.visible !== "visible")].map((x) => x.name), timer: 0, rows, book };
}

/**
 * `given`: the data to draw, when an edit made on the workbook kept open gave it (`takeLiveData`).
 * `kept`: the page drawn again in place keeps the sheet it shows, not told to show the active one
 * (as it does while a sheet it made active is not answered yet).
 */
function renderBook(given: string | null = null, kept = false) {
    if (!book) return;
    // (While the program runs, its worker draws the workbook: asked, then drawn here.)
    if (given === null && session) return void redrawSession(session, kept);
    releaseLater();
    const key = pageKey();
    let json: string | null = null;
    let html: string;
    const first = given === null && prepared && !session && prepared.bytes === book.bytes ? prepared : null;
    const ready = given ?? first?.data ?? null;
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
    let sheets = new SheetTexts();
    const was = drawn;
    const inPlace = !!was && was.key === key && was.ready && !!was.frame && !incoming && !!shown.offsetParent && shown.contentWindow === was.frame;
    if (json !== null && !inPlace) {
        // (A new page: its data, megabytes for a large sheet, put in it as it is, not read here.
        // Only that of a workbook just read has sheets still to be read.)
        sheets = new SheetTexts(json);
        if (first) startFilling(first.index);
        const [head, tail] = viewPageParts(book.name);
        html = head + json.replace(/<\/|<!--/g, (m) => (m === "</" ? "\\u003c/" : "\\u003c!--")) + tail;
    } else if (json !== null) {
        const data = JSON.parse(json) as { sheets: SheetIndex; focus?: boolean };
        if (kept || (session && session.activating > 0)) delete data.focus;
        const texts = new Map(data.sheets.map((x) => [x.name, JSON.stringify(x)]));
        sheets = SheetTexts.of(texts);
        if (ready) startFilling(data.sheets);
        if (was && inPlace) {
            const before = was.sheets;
            // (A sheet that changed as its JSON: text is posted sooner than the cells it holds.)
            const out = { ...data, sheets: data.sheets.map((x) => (before.get(x.name) === texts.get(x.name) ? { name: x.name, same: true } : { name: x.name, text: texts.get(x.name) })) };
            was.sheets = sheets;
            was.frame!.postMessage({ type: "data", data: out }, "*");
            if (session && session.report.length) was.frame!.postMessage({ type: "error", message: session.report.splice(0).join("\n") }, "*");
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

// ---------------------------------------------------------------------------- comparing workbooks

/** A workbook as compared: its name and its file. */
interface Compared {
    name: string;
    bytes: Uint8Array;
}

/** The workbooks compared (ファイル > ほかのブックと比較…): `after` shown, with what differs from `before` marked. */
let comparing: { before: Compared; after: Compared } | null = null;

/** The workbook open compared with `file` (chosen): the workbook open as it is now is the one shown. */
async function compareWith(file: File) {
    if (!book) return;
    const of = book;
    const other = { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) };
    const now = { name: of.name, bytes: await current() };
    comparing = { before: other, after: now };
    await showComparison();
}

async function showComparison() {
    const c = comparing;
    if (!c) return;
    let html: string;
    try {
        html = await busy(() => viewPage(c.after.bytes, c.after.name, c.before.bytes, c.before.name, false, undefined), t("ブックを比較しています…", "Comparing the workbooks…"));
    } catch (e) {
        comparing = null;
        toast(t(`ブックを比較できません: ${(e as Error).message}`, `Cannot compare the workbooks: ${(e as Error).message}`));
        return;
    }
    $("compare-title").textContent = t(`比較: ${c.before.name}（変更前）→ ${c.after.name}（変更後）`, `Compare: ${c.before.name} (before) → ${c.after.name} (after)`);
    // (Opened at the differences row by row, as GitHub shows a diff, unless the grid was chosen there.)
    $<HTMLIFrameElement>("compare-frame").srcdoc = html.replace('<script id="ras-data" ', () => '<script>window.RAS_DIFF_VIEW = "rows";</script>\n<script id="ras-data" ');
    $("compare").hidden = false;
}

function closeComparison() {
    comparing = null;
    $("compare").hidden = true;
    $<HTMLIFrameElement>("compare-frame").srcdoc = "";
    $<HTMLIFrameElement>("book").contentWindow?.focus();
}

/** The extension and the type of the file each format of the differences is written as. */
const DIFF_FILES: Record<string, [string, string]> = {
    csv: ["csv", "text/csv"],
    markdown: ["md", "text/markdown"],
    text: ["txt", "text/plain"],
    json: ["json", "application/json"],
    html: ["html", "text/html"],
};

/** The differences of the workbooks compared, downloaded as `format` says (as `ras book diff -o` writes them). */
async function exportComparison(format: string) {
    const c = comparing;
    if (!c) return;
    const [ext, type] = DIFF_FILES[format] ?? DIFF_FILES.csv;
    const stem = (n: string) => n.replace(/\.[^.]+$/, "");
    try {
        const text = await busy(() => (format === "html" ? viewPage(c.after.bytes, c.after.name, c.before.bytes, c.before.name, false, undefined) : diffExport(c.before.bytes, c.after.bytes, c.before.name, c.after.name, format)));
        download(`${stem(c.before.name)}-${stem(c.after.name)}.diff.${ext}`, text, `${type};charset=utf-8`);
    } catch (e) {
        toast(t(`差分を書き出せません: ${(e as Error).message}`, `Cannot export the differences: ${(e as Error).message}`));
    }
}

/** The formats offered by the bar's 書き出す…. */
async function chooseExport() {
    const formats: [string, string][] = [
        ["csv", t("CSV（Excel で開ける表）", "CSV (a table for Excel)")],
        ["markdown", t("Markdown（シートごとの表）", "Markdown (a table for each sheet)")],
        ["text", t("テキスト", "Text")],
        ["json", "JSON"],
        ["html", t("HTML（このグリッドのページ）", "HTML (this grid as a page)")],
    ];
    const chosen = await pick(
        t("差分を書き出す形式", "Export the differences as"),
        formats.map(([, label]) => ({ label })),
    );
    if (chosen !== undefined) await exportComparison(formats[chosen][0]);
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

/** One insertion or one deletion of cells (of rows, of columns), a table made of cells or given another range, a pivot table made, changed, refreshed or deleted: a while for a large workbook. */
function shifting(ops: EditOp[]): boolean {
    return ops.length === 1 && ["insert", "delete", "table", "tableResize", "pivot", "pivotEdit", "pivotRefresh", "pivotDelete"].includes(ops[0].op ?? "");
}

/**
 * An edit made on the page, as a step to undo. Every edit is made in place (`inPlace`): on the
 * workbook kept open without the program, its file written only when it is needed (`settle`);
 * while the program runs, on the program's workbook (RAS ROADMAP #77), which is then told of
 * what changed (the cells: `Calculate`, `Change`; its sheets found again when they changed).
 * Only when the program has no workbook of its own is an edit made on the workbook's file,
 * which the program reads again (`editFile`).
 */
async function edit(ops: unknown, frame: Window | null) {
    if (!book) return;
    const list = (Array.isArray(ops) ? ops : [ops]) as EditOp[];
    const shownOnly = list.length > 0 && list.every((o) => o.op === "view");
    // (What the macros changed before it, first.)
    if (!shownOnly) await captureBook();
    if (!book) return;
    const s = session;
    // (Cells inserted or deleted move what is under them: a while for a large workbook. The
    // program's workbook tells it is busy itself, `busyLater`.)
    const made = !s && shifting(list) ? await busyWhenSlow("shift", () => inPlace(s, list, frame, shownOnly)) : await inPlace(s, list, frame, shownOnly);
    if (!made && s && session === s) {
        // (Made on the workbook's file, written and read again: a while for a large workbook.)
        await busyWhenSlow("edit", () => editFile(s, list, shownOnly, frame));
    }
    // (How the sheets are shown is no step.)
    if (!shownOnly) record({ edit: list });
}

/** The edits `list` made on the file of the program's workbook (`s`), which reads it again. */
async function editFile(s: Session, list: EditOp[], shownOnly: boolean, frame: Window | null) {
    if (!book || session !== s) return;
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
 * told of what they changed (`Calculate`, `Change`; its sheets found again). False when the
 * program has no workbook of its own (they are made on its file); an edit refused (an input
 * rule) throws, having changed nothing. `shownOnly`: no step to undo (how the sheets are shown).
 */
async function inPlace(s: Session | null, list: EditOp[], frame: Window | null, shownOnly = false): Promise<boolean> {
    if (!book) return false;
    if (!s) {
        const out = readPatch<{ undo: number; patch?: Patch; data?: boolean }>(editLive(book.bytes, JSON.stringify(list), book.name, true, shownNear), (o) => o.patch);
        book.typed = true;
        if (shownOnly) forgetLive(new Uint32Array([out.undo]));
        else remember({ kept: out.undo });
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
    const redrawn = changed(s, r.reply, r.snapshot, frame, true);
    if (typeof r.undo === "number") remember({ kept: r.undo });
    // (The program wrote to other cells too: no step takes that back, as a macro clears Excel's.)
    else if (r.snapshot) {
        clearHistory();
        macrosChanged(true);
    }
    if (!redrawn) frame?.postMessage({ type: "idle" }, "*");
    return true;
}

/**
 * Undoes the edit made in place that `kept` is the number of (`inPlace`), or makes it again:
 * the number to make it again with (to undo it again with). It is undone on the workbook kept
 * open, or on the program's while it runs (which is told that it changed).
 */
async function undoInPlace(kept: number, frame: Window): Promise<number | null> {
    if (!book) return null;
    const s = session;
    if (!s) {
        const out = readPatch<{ undo: number; patch?: Patch; data?: boolean }>(undoLive(book.bytes, kept, book.name, true, shownNear), (o) => o.patch);
        book.typed = true;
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
        record(redo ? { redo: true } : { undo: true });
        return;
    }
    await busyWhenSlow("undo", () => undoFile(step.bytes, s, to, from, step, frame));
    record(redo ? { redo: true } : { undo: true });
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
    if (m.type === "debug") {
        // The formula bar's debugging: the values of the parts of a formula, as if they were in
        // its cell (of the workbook edited in place).
        if (!book) return;
        try {
            frame.postMessage({ type: "debug", id: m.id, values: JSON.parse(debugFormula(book.bytes, String(m.sheet), String(m.at), JSON.stringify(m.exprs))) }, "*");
        } catch (e) {
            frame.postMessage({ type: "debug", id: m.id, error: String((e as Error).message || e) }, "*");
        }
        return;
    }
    if (m.type === "link") {
        if (typeof m.url === "string" && /^(https?:\/\/|mailto:)/i.test(m.url)) window.open(m.url, "_blank", "noopener,noreferrer");
        else if (typeof m.url === "string") await followFile(m.url, typeof m.sub === "string" ? m.sub : "", frame);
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
    if (m.type === "fileMenuClose") {
        closeFileMenu();
        return;
    }
    if (m.type === "shortcut") {
        // (Ctrl+S, Ctrl+Shift+S, Ctrl+O, Alt+F8 pressed on the sheet: the page's, not the browser's.)
        if (m.key === "save" || m.key === "saveAs") await saveBook(m.key === "saveAs");
        else if (m.key === "open") await chooseFile();
        else if (m.key === "macros") await runMacro();
        else if (m.key === "vbe") vbe.toggle();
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
        // (The worker made ready draws the workbook with them too: made ready again when it was not told these.)
        Object.assign(digitsOf, m.digits);
        digitsTold = JSON.stringify(digitsOf);
        if (spare && spare.digits !== digitsTold) {
            dropSpare();
            prepareMacrosSoon();
        }
        const s = session;
        if (s) {
            if (!s.dead) s.worker.postMessage({ type: "fontDigits", digits } satisfies ToWorker);
            void redrawSession(s);
            return;
        }
        // (The pages of the sheets drawn are worked out again and given to the page, which keeps
        // its cells; the sheets it reads later are drawn with them. Drawn again whole when the
        // sheets kept are not those it drew.)
        const d = drawn;
        if (book && d && d.frame === frame && d.ready) {
            try {
                frame.postMessage({ type: "pages", pages: JSON.parse(viewPagesAgain(book.bytes, true)) }, "*");
                return;
            } catch {
                // Drawn again whole.
            }
        }
        drawn = null;
        renderBook();
        return;
    }
    if (m.type === "more") {
        // (The cells the last edit changed far from the rows shown, now that those near them
        // are drawn. Nothing when they were given with what changed since.)
        // (A part at a time, the others after it: `filling.rows`.)
        if (!moreRows() || !book) return;
        if (filling) {
            filling.rows = true;
            filling.book = book;
        } else filling = { bytes: book.bytes, names: [], timer: 0, rows: true, book };
        fillLater();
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
            learnLater();
            prepareMacrosSoon();
            if (placeToShow !== null) showPlace(placeToShow);
        }
        // With the macros enabled, the ribbon has the switch of the run mode.
        // (While the program runs, every edit is made on the workbook it runs on, in both modes.)
        if (program) {
            tellProgram(frame);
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
        const asked = req.op === "activate" && typeof req.sheet === "string" ? req.sheet : undefined;
        if (asked !== undefined) s.activating++;
        const r = await busyLater(request(s, req)).finally(() => {
            if (asked !== undefined) s.activating--;
        });
        if (session !== s) return;
        if (r.exited) {
            endSession(t("マクロのプログラムが終了しました。マクロを止めて編集を続けます。", "The program of the macros ended. Editing goes on with the macros stopped."));
            return;
        }
        if (!changed(s, r.reply, r.snapshot, frame, false, false, asked)) frame.postMessage({ type: "runDone", id, cancel: r.reply.cancel === true }, "*");
        return;
    }
    if (m.type === "event") {
        return fail(
            program
                ? t("マクロは実行モードで動きます。リボンの右端のスイッチで「実行」モードに切り替えてください。", "The macros run in run mode. Switch to run mode with the switch at the right end of the ribbon.")
                : t("このブックのマクロは有効になっていません。", "The macros of this workbook are not enabled."),
        );
    }
    if (m.type === "edit" || m.type === "undo" || m.type === "redo") shownNear = m.near ? JSON.stringify(m.near) : undefined;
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
/** The user's files given to the program in its file dialogs, by their ids (`FileHost.read`): read when it reads them. */
let userFiles: (File | FileSystemFileHandle)[] = [];

function baseName(p: string): string {
    return p.split("/").pop() || p;
}

/**
 * A file the program wrote: listed; downloaded at once when it was saved under a name the user
 * chose to save as; written into the folder of the user's it is in (one chosen in a folder
 * dialog, `folders.ts`), in the order written.
 */
function wrote(f: WrittenFile) {
    const name = baseName(f.path);
    macroFiles.set(f.path, { name, bytes: f.bytes });
    const before = linkFiles.get(f.path.toLowerCase());
    const entry: LinkSource = { ...before, path: before?.path ?? f.path, name, source: f.bytes, handle: before?.handle ?? null, at: undefined, unsaved: undefined, fromTab: false };
    linkFiles.set(f.path.toLowerCase(), entry);
    if (f.chosen) download(name, f.bytes, "application/octet-stream");
    renderFiles();
    writing = writing.then(async () => {
        const r = await writeBack(f.path, f.bytes);
        // (Not a change of the user's.)
        if (r.result === "written" && entry.handle) entry.disk = await entry.handle.getFile().then(stampOf, () => entry.disk);
        if (r.result === "written") toast(t(`${toWin(f.path)} を書きました`, `Wrote ${toWin(f.path)}`));
        else if (r.result === "denied")
            toast(t(`「${r.folder}」に書く許可がありません。${name} は［ファイル］の［マクロが作ったファイル］からダウンロードしてください。`, `No permission to write into “${r.folder}”: download ${name} from Files, Files the macros made.`));
        else if (r.result === "failed") toast(t(`「${r.folder}」に ${name} を書けませんでした: ${r.error}`, `Could not write ${name} into “${r.folder}”: ${r.error}`));
    });
}

/** The files being written into the folders of the user's, one after another. */
let writing: Promise<void> = Promise.resolve();

/** (The ファイル menu lists them when it is opened.) */
function renderFiles() {}

/** ［ファイル］: one of the files the program wrote, downloaded. */
async function downloadFiles() {
    const list = [...macroFiles.entries()];
    if (!list.length) return;
    const size = (n: number) => (n < 1024 ? `${n} B` : n < 1048576 ? `${(n / 1024).toFixed(1)} KB` : `${(n / 1048576).toFixed(1)} MB`);
    const i = await pick(
        t("マクロが作ったファイル（選ぶとダウンロードします）", "Files the macros made (choose one to download it)"),
        list.map(([p, f]) => ({ label: f.name, description: size(f.bytes.length), detail: toWin(p) })),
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
        let bytes = new Uint8Array(0);
        try {
            const given = userFiles[m.id];
            const file = given instanceof File ? given : given ? await given.getFile() : null;
            if (file && m.offset === 0) {
                // (What the program has of it from now on: `renewals`.)
                for (const f of linkFiles.values()) {
                    if (f.file !== given) continue;
                    f.read = true;
                    f.disk = stampOf(file);
                }
            }
            // (As much as the shared buffer holds at once.)
            if (file) bytes = new Uint8Array(await file.slice(m.offset, m.offset + shared.byteLength - 8).arrayBuffer());
        } catch {
            // read as empty: the program sees the file end there
        }
        answerBytes(shared, bytes);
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
        answer(shared, { value: await chooseFolder(m.title) });
        return;
    }
    const input = el("input") as HTMLInputElement;
    input.type = "file";
    input.multiple = m.multiSelect;
    input.accept = acceptOf(m.filter);
    type Picked = { file: File; from: File | FileSystemFileHandle }[];
    const picker = (window as unknown as { showOpenFilePicker?: (o: unknown) => Promise<FileSystemFileHandle[]> }).showOpenFilePicker;
    const picked = await askWith<Picked | false>(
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
                        if (input.files && input.files.length) done([...input.files].map((file) => ({ file, from: file })));
                    };
                    if (!picker) {
                        input.click();
                        return false;
                    }
                    // (Chosen so, the page can read the file again once it was saved in Excel.)
                    const types = input.accept ? [{ accept: { "application/octet-stream": input.accept.split(",") } }] : undefined;
                    picker({ multiple: m.multiSelect, types })
                        .then((handles) => Promise.all(handles.map(async (from) => ({ file: await from.getFile(), from }))))
                        .then(done, (e) => {
                            // (Cancelled: the dialog stays.)
                            if ((e as Error).name !== "AbortError") input.click();
                        });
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
    for (const f of picked) given(`/files/${f.file.name}`, f.from, stampOf(f.file));
    answer(shared, { value: picked.map((f) => ({ name: f.file.name, size: f.file.size, id: userFiles.push(f.from) - 1, stamp: stampOf(f.file) })) });
}

/**
 * A folder dialog of the program: a folder of the user's (with the files in it and its
 * subfolders, read only when the program reads them), or false.
 */
async function chooseFolder(title: string | null): Promise<ChosenFolder | false> {
    const directoryPicker = (window as unknown as { showDirectoryPicker?: (o: unknown) => Promise<FileSystemDirectoryHandle> }).showDirectoryPicker;
    const input = el("input") as HTMLInputElement;
    input.type = "file";
    (input as HTMLInputElement & { webkitdirectory: boolean }).webkitdirectory = true;
    type Picked = { folder: string; files: { path: string; file: File | FileSystemFileHandle; size: number; stamp: string }[]; handle?: FileSystemDirectoryHandle };
    // The folder chosen last (Chrome, Edge): chosen again without the picker.
    const last = directoryPicker ? await lastFolder() : null;
    const take = async (dir: FileSystemDirectoryHandle): Promise<Picked> => {
        const files: Picked["files"] = [];
        await walkFolder(dir, dir.name, files);
        return { folder: dir.name, files, handle: dir };
    };
    const buttons: Parameters<typeof askWith<Picked | false>>[2] = [
        {
            label: t("フォルダーを選択", "Choose a folder"),
            value: false,
            primary: true,
            // (The browser's folder chooser needs the click: it is opened from it.)
            act: (done) => {
                if (directoryPicker) {
                    // (Read and written: the files the macros write there are written into it.)
                    directoryPicker({ id: "ras-macro-folder", mode: "readwrite", ...(last ? { startIn: last } : {}) }).then(
                        async (dir) => done(await take(dir)),
                        () => {
                            // cancelled: the dialog stays
                        },
                    );
                    return false;
                }
                input.onchange = () => {
                    const list = [...(input.files || [])];
                    if (!list.length) return;
                    const rel = (f: File) => (f as File & { webkitRelativePath: string }).webkitRelativePath || f.name;
                    done({ folder: rel(list[0]).split("/")[0], files: list.map((f) => ({ path: rel(f), file: f, size: f.size, stamp: stampOf(f) })) });
                };
                input.click();
                return false;
            },
        },
    ];
    if (last)
        buttons.push({
            label: t(`前回のフォルダー（${last.name}）を選択`, `Choose the last folder (${last.name})`),
            value: false,
            // (Asked again on the click when the permission was not kept.)
            act: (done) => {
                mayEdit(last, true).then(
                    async (ok) => {
                        if (ok) done(await take(last));
                        else toast(t(`「${last.name}」を使う許可がありません。［フォルダーを選択］で選んでください。`, `No permission to use “${last.name}”: choose it with Choose a folder.`));
                    },
                    () => toast(t(`「${last.name}」が見つかりません。［フォルダーを選択］で選んでください。`, `“${last.name}” is not found: choose it with Choose a folder.`)),
                );
                return false;
            },
        });
    buttons.push({ label: t("キャンセル", "Cancel"), value: false });
    const picked = await askWith<Picked | false>(
        title || t("フォルダーを選択", "Choose a folder"),
        directoryPicker
            ? t(
                  "選択したフォルダー内のファイルを、サブフォルダーも含めて読み込みます。\n処理結果が、選択したフォルダー内に保存・上書きされる場合があります。\nフォルダーへのアクセス許可を求められた場合は「許可」を選択してください。",
                  "The files in the folder you choose are read, those in its subfolders too.\nThe results may be saved in the folder you choose, replacing files there.\nIf you are asked for access to the folder, choose “Allow”.",
              )
            : // (This browser cannot write into the folder: the results are downloaded.)
              t(
                  "選択したフォルダー内のファイルを、サブフォルダーも含めて読み込みます。\n処理結果は、［ファイル］の［マクロが作ったファイル］からダウンロードしてください。",
                  "The files in the folder you choose are read, those in its subfolders too.\nDownload the results from Files, Files the macros made.",
              ),
        buttons,
        false,
    );
    if (picked === false) return false;
    if (picked.handle) {
        // Where the program sees it (as runtime/run.ts puts it): what it writes there is written into it.
        mount(`/files/${picked.folder}`, picked.handle);
        void rememberFolder(picked.handle);
    }
    for (const f of picked.files) given(`/files/${f.path}`, f.file, f.stamp);
    return { folder: picked.folder, files: picked.files.map((f) => ({ name: f.path, size: f.size, id: userFiles.push(f.file) - 1, stamp: f.stamp })) };
}

/** The files of a folder chosen (`showDirectoryPicker`) and of its subfolders, with their paths from it (`folder/sub/name`). */
async function walkFolder(dir: FileSystemDirectoryHandle, at: string, out: { path: string; file: File | FileSystemFileHandle; size: number; stamp: string }[]) {
    for await (const entry of (dir as unknown as { values(): AsyncIterable<FileSystemHandle> }).values()) {
        const p = `${at}/${entry.name}`;
        if (entry.kind === "directory") await walkFolder(entry as FileSystemDirectoryHandle, p, out);
        else {
            const file = await (entry as FileSystemFileHandle).getFile();
            out.push({ path: p, file: entry as FileSystemFileHandle, size: file.size, stamp: stampOf(file) });
        }
    }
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

// ---------------------------------------------------------------------------- links to files

/** A file a link can open: what it is read from, and its handle (to save over it). */
interface LinkSource {
    /** Where the program has it (`/files/…`). */
    path: string;
    name: string;
    source: Uint8Array | File | FileSystemFileHandle;
    handle: FileSystemFileHandle | null;
    /** The user gave it (not a file only the program wrote). */
    given?: boolean;
    /** `source` is the workbook as the program had it open then (`showOpened`): the file, when it was saved over since. */
    at?: number;
    /** `source` has changes not saved (the program's, or those of its tab). */
    unsaved?: boolean;
    /** `source` is the workbook as its tab had it, which the program was given (`renewals`). */
    fromTab?: boolean;
    /** The user's file itself. */
    file?: File | FileSystemFileHandle;
    /** What it was when the program was given it (`stampOf`). */
    disk?: string;
    /** The program read it. */
    read?: boolean;
    /** It can no longer be read (it changed since it was chosen, without a handle): the user was told. */
    lost?: boolean;
}

/** The files the program was given and wrote, as they are now, by their paths (`/files/…`, in lower case): what the links open. */
const linkFiles = new Map<string, LinkSource>();

/** A file of the user's given to the page, at the path the program (or the link) has it; `disk`: what it is now (`stampOf`). */
function given(path: string, file: File | FileSystemFileHandle, disk?: string): LinkSource {
    const handle = file instanceof File ? null : file;
    const had = linkFiles.get(path.toLowerCase());
    // (Chosen again, as `tellLost` asks.)
    if (had?.lost) notice(null);
    if (had && had.at !== undefined && disk !== undefined && had.disk === disk) {
        // (The same file, which the program or its tab has open: with what was changed in it.)
        return Object.assign(had, { file, handle: handle ?? had.handle, lost: false });
    }
    const s: LinkSource = { path, name: file.name, source: file, handle, given: true, file, disk };
    linkFiles.set(path.toLowerCase(), s);
    return s;
}

/** A page of RAS on web opened from a link, asked about the workbook handed to it as `key` (it may have another now). */
type LinkedWindow = Window & {
    /** Shows a place of it (false: it has another). */
    rasShowPlace?: (key: string, to: string) => boolean;
    /** What its file was once the page saved over it. */
    rasSavedStamp?: (key: string) => string | undefined;
    /** Opens the workbook kept as `next` in its place (false: it has another, or changes made there not saved, but those up to `taken`, which `next` has). */
    rasOpenHanded?: (key: string, next: string, taken: number) => boolean;
    /** The workbook as it is now, when it was changed there since `edits` (its count of changes); null when not. */
    rasContent?: (key: string, edits: number) => { edits: number; unsaved: boolean; bytes: Promise<Uint8Array> } | null;
};
/** What a file is, to tell whether it changed. */
const stampOf = (f: File) => `${f.name}:${f.size}:${f.lastModified}`;
/**
 * The tabs opened from the links, by the files' paths. `stamp`: what the file was then; `edits`:
 * the changes made there (their count) this page took of it last, `taken` those the program has.
 */
const linkedTabs = new Map<string, { win: LinkedWindow; key: string; stamp: unknown; at: number; edits: number; taken: number }>();

/**
 * The workbooks the program read that changed since (the report corrected and checked again), to
 * be given to it again: as the tab that shows one has it, saved or not, or as its file is now
 * (saved in Excel).
 */
async function renewals(): Promise<RenewedFile[]> {
    // (The files the macros wrote are not changes of the user's.)
    await writing;
    const list = await Promise.all([...linkFiles].filter(([, f]) => f.read && isWorkbook(f.name)).map(([id, f]) => renewal(id, f).catch(() => null)));
    return list.filter((f) => f !== null);
}

async function renewal(id: string, f: LinkSource): Promise<RenewedFile | null> {
    const known = linkedTabs.get(id);
    const tab = known && !known.win.closed ? known : null;
    const now = await fileNow(f);
    const disk = now ? stampOf(now) : f.disk;
    if (tab) {
        try {
            const content = tab.win.rasContent?.(tab.key, tab.edits);
            if (content) {
                // (Copied: the other page's goes with it.)
                const bytes = new Uint8Array(await content.bytes);
                tab.edits = content.edits;
                tab.stamp = bytes;
                Object.assign(f, { source: bytes, at: Date.now(), unsaved: content.unsaved, fromTab: true, disk });
                return { path: f.path, bytes, stamp: null, unsaved: content.unsaved };
            }
            if (disk !== undefined && tab.win.rasSavedStamp?.(tab.key) === disk) {
                f.disk = disk;
                return null;
            }
        } catch {
            // (The tab went to another site, or was closed.)
        }
    }
    // (What was changed in a tab closed without saving is gone: the file again.)
    const dropped = f.fromTab && !tab;
    if (!now || (disk === f.disk && !dropped)) return null;
    f.disk = disk;
    f.fromTab = false;
    return { path: f.path, bytes: new Uint8Array(await now.arrayBuffer()), stamp: stampOf(now) };
}

/** The user's file `f` as it is now; null when it cannot be read. */
async function fileNow(f: LinkSource): Promise<File | null> {
    if (!f.file) return null;
    try {
        if (!(f.file instanceof File)) return await f.file.getFile();
        await f.file.slice(0, 1).arrayBuffer();
        return f.file;
    } catch {
        // (The browser no longer reads a file that changed, unless the page has its handle.)
        if (f.file instanceof File && !f.lost) {
            f.lost = true;
            tellLost(f);
        }
        return null;
    }
}

/** Tells that the program goes on with what the file `f` was when it was chosen. */
function tellLost(f: LinkSource) {
    notice(
        t(`「${f.name}」は選んだあとに変更されています。マクロは変更前の内容を使います。変更後の内容を使うには、マクロのファイル選択でもう一度選んでください。`, `“${f.name}” changed since it was chosen, and the macro uses it as it was: choose it again in the macro's file dialog to use it as it is now.`),
        "",
        [button(t("閉じる", "Close"), () => notice(null))],
    );
}

/** The files `list` were given to the program again; it has those of `paths` so (not those it changed itself). */
function renewed(list: RenewedFile[], paths: string[]) {
    for (const r of list) {
        const id = r.path.toLowerCase();
        const f = linkFiles.get(id);
        const tab = linkedTabs.get(id);
        if (!f || !paths.includes(r.path)) continue;
        if (r.stamp === null) {
            if (tab) tab.taken = tab.edits;
        } else {
            if (f.file) Object.assign(f, { source: f.file, at: undefined, unsaved: undefined });
            if (tab) tab.taken = -1;
        }
    }
}

/** The place to show once the workbook is drawn (it was opened from a link). */
let placeToShow: string | null = null;

/** Shows a place (`Sheet1!A1`, a name; "" for none) of the workbook, once it is drawn. */
function showPlace(to: string) {
    placeToShow = null;
    if (!to) return;
    if (drawn && drawn.ready && drawn.frame) drawn.frame.postMessage({ type: "goto", to }, "*");
    else placeToShow = to;
}

/** The files being opened from a link (a double click follows it twice). */
const linksOpening = new Set<string>();

/** A link of the workbook to a file: opened if the page has the file, else the user is asked for it. */
async function followFile(url: string, sub: string, frame: Window) {
    const link = linkedFile(url, sub);
    const same = (name: string) => name.toLowerCase() === link.name.toLowerCase();
    if (book && link.path.toLowerCase() === `/project/${book.name}`.toLowerCase()) {
        if (link.place) frame.postMessage({ type: "goto", to: link.place }, "*");
        return;
    }
    let found = linkFiles.get(link.path.toLowerCase()) ?? null;
    if (!found && !link.path.startsWith("/files/")) {
        // (A link made in Excel, to where the file is on a computer: the file of its name.)
        const named = [...linkFiles.values()].filter((f) => same(f.name));
        if (named.length === 1) found = named[0];
    }
    if (!found && !isWorkbook(link.name)) {
        frame.postMessage({ type: "error", message: t(`リンク先 ${url} は開けません（ブックと、このページで選んだファイルだけを開きます）。`, `Cannot open the link ${url} (only workbooks and the files chosen in this page are opened).`) }, "*");
        return;
    }
    const id = link.path.toLowerCase();
    if (linksOpening.has(id)) return;
    linksOpening.add(id);
    try {
        found ??= await askLinked(link);
        if (found) await openLinked(link, found);
    } finally {
        linksOpening.delete(id);
    }
}

/** The file of `link` in the folder chosen last, when that is where it was (`/files/<folder>/…`). */
async function inFolder(folder: FileSystemDirectoryHandle, link: LinkedFile): Promise<FileSystemFileHandle> {
    const parts = link.path.split("/").slice(3);
    let dir = folder;
    for (const p of parts.slice(0, -1)) dir = await dir.getDirectoryHandle(p);
    return dir.getFileHandle(parts[parts.length - 1]);
}

/** Asks the user for the file of a link the page does not have: that of the last folder or of the workbooks opened lately, or one chosen. */
async function askLinked(link: LinkedFile): Promise<LinkSource | null> {
    const last = await lastFolder();
    const folder = last && link.path.toLowerCase().startsWith(`/files/${last.name}/`.toLowerCase()) ? last : null;
    if (folder) {
        // (The page may still read the folder: not asked.)
        try {
            if (await mayRead(folder, false)) return given(link.path, await inFolder(folder, link));
        } catch {
            // (No longer there: asked.)
        }
    }
    const recent = (await recentBooks()).find((r) => r.name.toLowerCase() === link.name.toLowerCase());
    const buttons: Parameters<typeof askWith<LinkSource | null>>[2] = [];
    // (The browser asks to read a file or a folder again on the click.)
    const again = (label: string, handle: FileSystemHandle, file: () => Promise<FileSystemFileHandle>) =>
        buttons.push({
            label,
            value: null,
            act: (done) => {
                void (async () => {
                    try {
                        if (!(await mayRead(handle))) return toast(t(`「${handle.name}」を読む許可がありません。`, `No permission to read “${handle.name}”.`));
                        const f = await file();
                        await f.getFile();
                        done(given(link.path, f));
                    } catch {
                        toast(t(`${link.name} が見つかりません。［ファイルを選ぶ…］で選んでください。`, `${link.name} is not found: choose it with Choose the file.`));
                    }
                })();
                return false;
            },
        });
    if (folder) again(t(`前回のフォルダー（${folder.name}）から開く`, `Open from the last folder (${folder.name})`), folder, () => inFolder(folder, link));
    if (recent) again(t(`最近開いた ${recent.name} を開く`, `Open the recent ${recent.name}`), recent.handle, async () => recent.handle);
    buttons.push({
        label: t("ファイルを選ぶ…", "Choose the file…"),
        value: null,
        act: (done) => {
            const opener = (window as unknown as { showOpenFilePicker?: (o: unknown) => Promise<FileSystemFileHandle[]> }).showOpenFilePicker;
            if (opener) {
                opener({ types: [{ description: t("Excel ブック", "Excel workbooks"), accept: { [XLSX]: [".xlsx"], [XLSM]: [".xlsm", ".xltm"] } }] }).then(
                    ([f]) => done(given(link.path, f)),
                    () => {
                        // cancelled: the dialog stays
                    },
                );
                return false;
            }
            const input = el("input") as HTMLInputElement;
            input.type = "file";
            input.accept = ".xlsx,.xlsm,.xltm";
            input.onchange = () => {
                if (input.files?.length) done(given(link.path, input.files[0]));
            };
            input.click();
            return false;
        },
    });
    buttons[0].primary = true;
    buttons.push({ label: t("キャンセル", "Cancel"), value: null });
    return askWith<LinkSource | null>(
        t("リンク先のブックを開く", "Open the linked workbook"),
        t(
            `リンク先の「${link.name}」を開くには、ファイルへのアクセスを許可してください。\nファイルはブラウザーの中でだけ使われます。`,
            `To open the linked “${link.name}”, give access to the file.\nThe file is only used in the browser.`,
        ),
        buttons,
        null,
    );
}

/** Opens the workbook kept as `key` for this page by the one it was opened from. */
async function openHanded(key: string) {
    const got = await takeHandedOver(key);
    if (!got) return;
    await openFile(new File([got.bytes as Uint8Array<ArrayBuffer>], got.name), got.handle);
    if (got.link) {
        if (book) {
            book.linked = key;
            if (got.unsaved) {
                setDirty(true);
                book.handedUnsaved = true;
            }
            book.edits = 0;
        }
        showPlace(got.link.to);
    } else {
        toast(t(`このブックは RAS ${book?.web.ras ?? ""} で書き込まれているため、RAS ${rasVersion()} のページで開きました。`, `This workbook was written by RAS ${book?.web.ras ?? ""}: it was opened in the page of RAS ${rasVersion()}.`));
    }
}

/** What the browser did not let the page do without a click: open a tab, or bring one to the front (`shown`: it is open). False when it cannot be done. */
interface Blocked {
    name: string;
    shown: boolean;
    go: () => boolean;
}
const popupsBlocked = () => toast(t("タブを開けませんでした。ブラウザーでこのページのポップアップを許可してください。", "Could not open the tab: allow the pop-ups of this page in the browser."));

/**
 * The workbooks the program left open once it ended, of the user's files (Excel shows them in
 * windows of their own): each in its tab, the one it is already open in brought to the front.
 */
async function showOpened(opened: OpenedBook[]) {
    const blocked: Blocked[] = [];
    for (const o of opened) {
        const path = o.path.toLowerCase();
        const from = linkFiles.get(path);
        if (!from?.given || !isWorkbook(from.name)) continue;
        if (o.bytes) {
            // (With what the program changed in it: what its links open from now on too.)
            Object.assign(from, { source: o.bytes, at: Date.now(), unsaved: o.unsaved, fromTab: false });
        } else if (!o.same && from.at !== undefined && !from.fromTab && from.file) {
            // (Closed without saving what was changed, and opened again: the file.)
            Object.assign(from, { source: from.file, at: undefined, unsaved: undefined });
        }
        if (linksOpening.has(path)) continue;
        linksOpening.add(path);
        try {
            const b = await openTab({ path: o.path, name: from.name, place: "" }, from);
            if (b) blocked.push(b);
        } finally {
            linksOpening.delete(path);
        }
    }
    const lost = opened.map((o) => linkFiles.get(o.path.toLowerCase())).find((f) => f?.lost);
    if (lost) return tellLost(lost);
    if (!blocked.length) return;
    // (The browser lets a page open a tab only right after a click: a bar, which does not keep
    // the user from this workbook.)
    const names = blocked.map((b) => b.name).join(t("、", ", "));
    const left = new Set(blocked);
    const buttons = blocked.map((b) => {
        const label = b.shown ? t("表示", "Show") : t("開く", "Open");
        const one = button(
            blocked.length > 1 ? `${b.name}: ${label}` : label,
            () => {
                if (!b.go()) return popupsBlocked();
                one.remove();
                left.delete(b);
                if (!left.size) notice(null);
            },
            true,
        );
        return one;
    });
    notice(
        blocked.every((b) => b.shown) ? t(`マクロが開いた「${names}」は別のタブで開いています。`, `“${names}”, which the macro opened, is open in another tab.`) : t(`マクロが「${names}」を開きました。別のタブで表示できます。`, `The macro opened “${names}”: it can be shown in another tab.`),
        "",
        [...buttons, button(t("閉じる", "Close"), () => notice(null))],
    );
}

/** Opens the file of a link the user clicked (`openTab`), asking for another click when the browser wants one. */
async function openLinked(link: LinkedFile, from: LinkSource) {
    const blocked = await openTab(link, from);
    if (!blocked || blocked.shown) return;
    // The pop-up was blocked (too long after the click): opened from a click of its own.
    await askWith<null>(
        t("リンク先のブックを開く", "Open the linked workbook"),
        t(`「${from.name}」を新しいタブで開きます。`, `“${from.name}” is opened in a new tab.`),
        [
            {
                label: t("開く", "Open"),
                value: null,
                primary: true,
                act: () => {
                    if (!blocked.go()) popupsBlocked();
                    return true;
                },
            },
            { label: t("キャンセル", "Cancel"), value: null },
        ],
        null,
    );
}

/** Brings the tab of a workbook to the front; what is left to a click when the browser did not. */
async function bringUp(win: Window, name: string): Promise<Blocked | null> {
    const go = () => {
        win.focus();
        try {
            // (That takes the focus off the workbook there: back to it, so that what is typed goes to its cells.)
            const { activeElement, body } = win.document;
            if (!activeElement || activeElement === body) (win.document.getElementById("book") as HTMLIFrameElement | null)?.contentWindow?.focus();
        } catch {
            // (The tab went to another site.)
        }
        return true;
    };
    go();
    await new Promise((resolve) => setTimeout(resolve, 400));
    return document.visibilityState === "visible" && document.hasFocus() ? { name, shown: true, go } : null;
}

/**
 * Opens a file in a tab of its own (the macros of this one go on), at the place of the link: in
 * the tab it is already open in, read again there when the file changed since (unless that tab
 * has changes not saved: another one then). What the browser did not allow is given back.
 */
async function openTab(link: LinkedFile, from: LinkSource): Promise<Blocked | null> {
    const id = link.path.toLowerCase();
    let file: File | null = null;
    try {
        if (from.source instanceof File) file = from.source;
        else if (!(from.source instanceof Uint8Array)) file = await from.source.getFile();
        else if (from.at !== undefined && from.handle) {
            // (The file, once it was saved over since the program had it.)
            const now = await from.handle.getFile().catch(() => null);
            if (now && now.lastModified > from.at) file = now;
        }
    } catch (e) {
        // (Moved or deleted, or no longer allowed: asked for the next time.)
        linkFiles.delete(id);
        toast(t(`${from.name} を読み込めません: ${(e as Error).message}`, `Cannot read ${from.name}: ${(e as Error).message}`));
        return null;
    }
    const stamp = file ? stampOf(file) : from.source;
    const known = linkedTabs.get(id);
    const tab = known && !known.win.closed ? known : null;
    try {
        if (tab && (tab.stamp === stamp || tab.win.rasSavedStamp?.(tab.key) === stamp)) {
            if (tab.win.rasShowPlace?.(tab.key, link.place)) return await bringUp(tab.win, from.name);
            // (A double click: the tab is still opening.)
            if (Date.now() - tab.at < 1500) return null;
        }
    } catch {
        // (The tab went to another site.)
    }
    let key: string;
    try {
        const bytes = file ? new Uint8Array(await file.arrayBuffer()) : (from.source as Uint8Array);
        if (!isWorkbook(from.name)) {
            download(from.name, bytes, "application/octet-stream");
            return null;
        }
        key = await keepHanded({ name: from.name, bytes, handle: from.handle, link: { to: link.place }, unsaved: !file && from.unsaved });
    } catch (e) {
        toast(t(`${from.name} を開けません: ${(e as Error).message}`, `Cannot open ${from.name}: ${(e as Error).message}`));
        return null;
    }
    try {
        if (tab?.win.rasOpenHanded?.(tab.key, key, tab.taken)) {
            linkedTabs.set(id, { win: tab.win, key, stamp, at: Date.now(), edits: 0, taken: 0 });
            return await bringUp(tab.win, from.name);
        }
    } catch {
        // (The tab went to another site.)
    }
    const url = new URL(location.href);
    url.searchParams.delete("book");
    url.hash = `open=${key}`;
    const open = () => {
        const win = window.open(url.href, "_blank");
        if (win) linkedTabs.set(id, { win, key, stamp, at: Date.now(), edits: 0, taken: 0 });
        return !!win;
    };
    return open() ? null : { name: from.name, shown: false, go: open };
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
 * file when the page has it, else left unsaved for the user to save (neither a download nor a
 * dialog nobody asked for).
 */
async function saveBook(as = false, byMacro = false) {
    if (ending) await ending;
    if (!book) return;
    const of = book;
    const picker = (window as unknown as { showSaveFilePicker?: (o: unknown) => Promise<FileSystemFileHandle> }).showSaveFilePicker;
    // Sources edited in the code editor are compiled and written into the workbook with its
    // VBA (`ras pack --web`): not saved while they have errors. A .xlsx becomes a .xlsm.
    const pack = of.sourcesEdited && !!of.web.embedded;
    if (pack) {
        const errors = sourceErrors(of);
        if (errors.length) {
            toast(t(`ソースにエラーがあるため保存できません: ${errors[0]}`, `Cannot save: the sources have errors: ${errors[0]}`));
            vbe.open();
            return;
        }
    }
    const macroName = (name: string) => name.replace(/\.xlsx$/i, ".xlsm").replace(/\.xltx$/i, ".xltm");
    const renamed = pack && macroName(of.name) !== of.name;
    try {
        // (Chosen first: the dialog opens only right after what the user did, and the file of a
        // workbook the program changed takes a while to come from its worker.)
        let handle = as || renamed ? null : book.handle;
        if (!handle && byMacro) {
            setDirty(true);
            toast(t(`${of.name} はまだファイルに保存していません。残すときは［保存］を押してください。`, `${of.name} is not saved to a file yet: press Save to keep it.`));
            return;
        }
        if (!handle && picker) {
            // (A workbook without macros, as a blank one, is saved as .xlsx first.)
            const xlsm = { description: t("Excel マクロ有効ブック", "Excel Macro-Enabled Workbook"), accept: { [XLSM]: [".xlsm"] } };
            const xlsx = { description: t("Excel ブック", "Excel Workbook"), accept: { [XLSX]: [".xlsx"] } };
            try {
                handle = await picker({ suggestedName: pack ? macroName(book.name) : book.name, types: /\.xlsx$/i.test(book.name) && !pack ? [xlsx, xlsm] : [xlsm] });
            } catch (e) {
                // (Asked from the editor's tab, where the user clicked: the dialog cannot open on
                // this page. The workbook is downloaded.)
                const name = (e as Error).name;
                if (name !== "SecurityError" && name !== "NotAllowedError") throw e;
                handle = null;
            }
        }
        const saved = await busy(async () => {
            let bytes = await savedBytes();
            if (!bytes || book !== of) return false;
            // (The VBA edited in the editor: the file read keeps the VBA it had, `bytes` too.)
            bytes = withVba(of, bytes);
            if (pack) {
                const packed = packSources(of, bytes);
                bytes = packed.bytes;
                if (!handle) of.name = packed.name;
            }
            if (handle) {
                const w = await (handle as unknown as { createWritable(): Promise<{ write(d: BufferSource): Promise<void>; close(): Promise<void> }> }).createWritable();
                await w.write(bytes as BufferSource);
                await w.close();
                of.handle = handle;
                of.name = handle.name;
                if (of.linked) of.savedStamp = stampOf(await handle.getFile());
                void addRecent(handle);
            } else {
                download(of.name, bytes, /\.xlsx$/i.test(of.name) ? XLSX : XLSM);
            }
            if (pack) packed(of, bytes);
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

// ---------------------------------------------------------------------------- the code editor

/** The code editor (as Excel's VBE: Alt+F11), beside the workbook or in a tab of its own. */
let vbe: VbeHost;
/** The sources the program running (or stopped) was compiled from (`sourcesKey`). */
let programSources: string | null = null;

/** The text files of the embedded sources (those of `bytes` are not edited here). */
function textFiles(web: WebInfo): VbeFile[] {
    return (web.files ?? []).filter((f): f is VbeFile => "text" in f);
}

/** The sources of `b` as they are now, to tell whether the program was compiled from them. */
function sourcesKey(b: OpenBook): string {
    return JSON.stringify(textFiles(b.web));
}

function vbeState(): VbeState {
    const stale = !!book && !!program && programSources !== sourcesKey(book);
    return { macros: session ? "running" : program ? "stopped" : "off", stale, dirty, waiting: stale ? (reloading ? "reloading" : notReloaded) : null };
}

/** The workbook open, as the editor loads it: its sources, and why they cannot be edited. */
function vbeLoad(): Omit<Extract<ToVbe, { type: "load" }>, "type" | "layout" | "view"> {
    const b = book;
    const immediate = $("output").textContent ?? "";
    if (!b) return { book: -1, name: "", files: null, readOnly: null, empty: null, sheets: [], sheetControls: undefined, state: vbeState(), immediate, vba: null };
    const web = b.web;
    let readOnly: string | null = null;
    let empty: string | null = null;
    if (web.error) {
        readOnly = t(`このブックに埋め込まれたソースを読めません: ${web.error}`, `The sources embedded in this workbook cannot be read: ${web.error}`);
        empty = readOnly;
    } else if (web.converted) {
        readOnly = t("ブックの VBA を変換したソースです（読み取り専用。変換したものはブックに保存されません）。VBA を編集すると、変換し直します。", "These are the sources converted from the workbook's VBA (read-only; what was converted is not saved in the workbook). Edited, the VBA is converted again.");
    } else if (web.files?.some((f) => "bytes" in f)) {
        readOnly = t("このブックのソースには、ここでは書き込めないファイル（フォームの画像など）があるため、読み取り専用で表示しています。", "The sources of this workbook have files that cannot be written here (such as the pictures of forms): they are shown read-only.");
    } else if (!web.embedded && web.vba) {
        empty = t(
            "このブックのマクロは VBA で書かれています（RAS のソースはありません）が、RAS に変換できませんでした。［VBA］で VBA を編集できます（編集すると RAS に変換し直します）。RAS で新しくマクロを作ることもできます（VBA のモジュールはそのまま残ります）。",
            "The macros of this workbook are written in VBA (it has no RAS sources), but they could not be converted to RAS. VBA shows the VBA to edit (edited, it is converted to RAS again). Macros can also be made in RAS (the VBA modules stay as they are).",
        );
    }
    let sheets: string[] = [];
    let controls: unknown = undefined;
    try {
        sheets = codeNames(b.bytes);
        controls = JSON.parse(sheetControls(b.bytes)) ?? undefined;
    } catch {
        // (Sheets unknown: the compiler takes the code names it is told.)
    }
    const v = vbaOf(b);
    const vba: VbaProject | null = v && { workbook: v.workbook, modules: v.base.map((m) => ({ ...m, code: v.edits[m.name] ?? m.code })), conversion: v.conversion };
    return { book: b.id, name: b.name, files: web.embedded || web.converted ? textFiles(web).map((f) => ({ path: f.path, text: f.text })) : [], readOnly, empty, sheets, sheetControls: controls, state: vbeState(), immediate, vba };
}

/** The sources edited in the editor, kept as the workbook's (saved with it: `packSources`). */
function vbeEdit(id: number, files: VbeFile[]) {
    const b = book;
    if (!b || b.id !== id || b.web.error || b.web.converted) return;
    const before = sourcesKey(b);
    const list = files.filter((f) => typeof f.path === "string" && typeof f.text === "string").map((f) => ({ path: f.path, text: f.text }));
    b.web = { ...b.web, embedded: list.length > 0, files: list };
    if (sourcesKey(b) === before) return;
    b.sourcesEdited = true;
    // (The worker made ready compiled the sources before the edit.)
    dropSpare();
    setDirty(true);
    if (program) reloadSoon();
}

/** The macros started again with the sources as they are now (`Workbook_Open` is raised again). */
async function restartMacros(id: number): Promise<boolean> {
    const b = book;
    if (!b || b.id !== id) return false;
    if (!b.web.embedded || !textFiles(b.web).length) {
        toast(t("このブックにはマクロのソースがありません。", "This workbook has no sources of macros."));
        return false;
    }
    if (session) await endSession(null);
    else if (ending) await ending;
    if (book !== b) return false;
    program = null;
    programSources = null;
    notReloaded = null;
    clearTimeout(reloadTimer);
    await enableMacros(false);
    return !!program && !!session && book === b;
}

/**
 * Why the program does not run the sources edited yet (`reloadMacros`): `busy`, it runs a macro
 * or shows a form (they are taken once it is done); `errors`, they do not compile. Null: it
 * runs them, or there is no program.
 */
let notReloaded: "busy" | "errors" | null = null;
/** `reloadMacros` at work. */
let reloading: Promise<boolean> | null = null;
let reloadTimer = 0;

/** The sources edited taken by the program soon (after the edits stop for a moment). */
function reloadSoon(delay = 700) {
    clearTimeout(reloadTimer);
    reloadTimer = window.setTimeout(() => void reloadMacros(), delay);
}

/** Whether the program is in the middle of something: a request (a macro, an event) not answered, or a form shown. */
function programBusy(s: Session): boolean {
    return s.waiting.size > 0 || (formPanels?.shown ?? 0) > 0;
}

/**
 * The sources edited taken by the program as Excel takes the VBA edited in the VBE: at once,
 * without `Workbook_Open` and with the workbook as it is (the program is started again on it,
 * `startSession(true)`; what its variables held is lost, as when the VBE resets the project).
 * Not while it runs a macro or shows a form (`notReloaded` "busy": taken when it is done), nor
 * while the sources have errors ("errors": the program goes on with the sources before the
 * edits). True when the program runs the sources as they are now. `quiet`: without telling why
 * it did not.
 */
function reloadMacros(quiet = true): Promise<boolean> {
    clearTimeout(reloadTimer);
    if (reloading) return reloading.then(() => (vbeState().stale ? reloadMacros(quiet) : true));
    const b = book;
    if (!b || !program || !b.web.embedded || !textFiles(b.web).length || !vbeState().stale) {
        notReloaded = null;
        vbe?.state();
        return Promise.resolve(!!program && !vbeState().stale);
    }
    const s = session;
    if (s && programBusy(s)) {
        notReloaded = "busy";
        vbe?.state();
        if (!quiet) toast(t("実行中のマクロ（表示中のフォーム）があるため、編集はその後で反映します。", "A macro is running (or a form is shown): the edits are taken once it is done."));
        return Promise.resolve(false);
    }
    const work = (async () => {
        const key = sourcesKey(b);
        let out: { diagnostics: { severity: string }[]; js: { path: string; text: string }[] | null; entries: string[] };
        try {
            out = JSON.parse(compile(JSON.stringify({ ...compileInput(b, b.bytes), sheetControls: JSON.parse(sheetControls(b.bytes)) ?? undefined, js: true })));
        } catch {
            out = { diagnostics: [{ severity: "error" }], js: null, entries: [] };
        }
        if (book !== b) return false;
        if (out.diagnostics.some((d) => d.severity === "error") || !out.js) {
            notReloaded = "errors";
            vbe?.state();
            if (!quiet) toast(t("ソースにエラーがあるため、編集前のソースのまま動いています。［問題］を見てください。", "The sources have errors: the macros run the sources before the edits. See Problems."));
            return false;
        }
        // (Something began meanwhile: taken once it is done.)
        if (session && programBusy(session)) {
            notReloaded = "busy";
            vbe?.state();
            return false;
        }
        if (session) await endSession(null, false);
        if (book !== b) return false;
        program = { js: out.js, entries: out.entries, mapped: mappedSources(b) };
        programSources = key;
        notReloaded = null;
        if (s) {
            // (The page stays as it is when the new worker drew the workbook as it shows it.)
            makeSpare(b, false);
            try {
                await startSession(true);
            } catch (e) {
                notice(t(`マクロを開始できませんでした: ${String((e as Error).message || e)}`, `Could not start the macros: ${String((e as Error).message || e)}`), "error");
                showOutput(true);
            }
        }
        renderTitle();
        // (Edited again meanwhile: those edits too.)
        if (book === b && sourcesKey(b) !== key) reloadSoon(0);
        return programSources === sourcesKey(b) && (!s || !!session);
    })();
    reloading = work;
    void work.finally(() => {
        if (reloading === work) reloading = null;
        vbe?.state();
    });
    return work;
}

/**
 * A macro run from the editor (F5): with the sources edited, the program takes them first
 * (`reloadMacros`). `debug`: the debug run (it pauses at the macro's first line while the
 * browser's developer tools are open, in the VBA for a workbook whose VBA is converted).
 */
async function vbeRun(id: number, entry: string, debug = false) {
    const b = book;
    if (!b || b.id !== id) return;
    if (!program && !(await restartMacros(id))) return;
    if (vbeState().stale && !(await reloadMacros(false))) return;
    await runEntry(entry, debug);
}

/** The errors of the sources of `b` (as `path:line: message`), which keep them from being saved. */
function sourceErrors(b: OpenBook): string[] {
    const bytes = settle();
    const out = JSON.parse(compile(JSON.stringify({ ...compileInput(b, bytes), sheetControls: JSON.parse(sheetControls(bytes)) ?? undefined }))) as { diagnostics: { path: string | null; line: number; severity: string; message: string }[]; error: string | null };
    if (out.error) return [out.error];
    return out.diagnostics.filter((d) => d.severity === "error").map((d) => `${d.path ?? ""}${d.path ? `:${d.line + 1}: ` : ""}${d.message}`);
}

/**
 * The workbook `bytes` with the sources of `of` compiled to VBA and written into it, the sources
 * embedded (`ras pack --web`, spec §14.9.7): its name `.xlsm` for a `.xlsx`.
 */
function packSources(of: OpenBook, bytes: Uint8Array): { bytes: Uint8Array; name: string } {
    const packed = packBook(JSON.stringify(compileInput(of, bytes)), bytes, of.name, true);
    try {
        return { bytes: packed.bytes, name: packed.name };
    } finally {
        packed.free();
    }
}

/** Saved with its sources written in: what the page tells of them is the file's now. */
function packed(of: OpenBook, bytes: Uint8Array) {
    let web: WebInfo;
    try {
        web = JSON.parse(readWeb(bytes)) as WebInfo;
    } catch {
        return;
    }
    if (web.error || !web.embedded) return;
    // (A workbook trusted stays trusted with the sources its user wrote.)
    if (of.web.sha256 && web.sha256 && trustedList().includes(of.web.sha256)) trust(web.sha256);
    of.web = { ...web, files: of.web.files };
}

const vbeHooks = {
    load: vbeLoad,
    state: vbeState,
    edit: vbeEdit,
    vba: vbaEdit,
    run: (id: number, entry: string, debug: boolean) => void vbeRun(id, entry, debug),
    macros: () => void runMacro(),
    apply: (id: number) => void restartMacros(id),
    save: (as: boolean) => void saveBook(as),
    focusWorkbook: () => $<HTMLIFrameElement>("book").contentWindow?.focus(),
    message: toast,
    shown: (on: boolean) => $("vbe-toggle").setAttribute("aria-pressed", String(on)),
};

// ---------------------------------------------------------------------------- the page

async function chooseFile() {
    const opener = (window as unknown as { showOpenFilePicker?: (o: unknown) => Promise<FileSystemFileHandle[]> }).showOpenFilePicker;
    if (!opener) return $("file").click();
    try {
        const [handle] = await opener({ types: [{ description: t("Excel ブック", "Excel workbooks"), accept: { [XLSM]: [".xlsm", ".xltm"], [XLSX]: [".xlsx"] } }] });
        await openFile(await handle.getFile(), handle);
    } catch (e) {
        if ((e as Error).name !== "AbortError") toast(String((e as Error).message || e));
    }
}

/** Blank workbooks made in this page (their names: Book1, Book2, … as Excel's). */
let blanks = 0;

/** A blank workbook (one sheet), opened as a workbook read: saved, it asks where (.xlsx). */
async function newBook() {
    const b = Book.create();
    let bytes: Uint8Array;
    try {
        bytes = b.toBytes();
    } finally {
        b.free();
    }
    await openFile(new File([bytes as Uint8Array<ArrayBuffer>], `Book${++blanks}.xlsx`, { type: XLSX }));
}

// ---------------------------------------------------------------------------- the home

/** The workbooks opened lately, listed on the home (those of the filter's text). */
let recents: Recent[] = [];

async function loadRecent() {
    recents = await recentBooks();
    renderRecent();
}

function renderRecent() {
    const filter = $<HTMLInputElement>("recent-filter");
    const words = filter.value.trim().toLowerCase();
    const shown = recents.filter((r) => !words || r.name.toLowerCase().includes(words));
    const list = $("recent-list");
    list.replaceChildren(
        ...shown.map((r) => {
            const row = el("tr");
            row.tabIndex = 0;
            row.title = r.name;
            const name = el("td");
            const box = el("div", "recent-name");
            const macro = /\.xl[st]m$/i.test(r.name);
            box.append(el("span", macro ? "recent-icon xlsm" : "recent-icon", "X"), el("span", "recent-file", r.name));
            name.append(box);
            const when = el("td", "recent-when", whenOpened(r.at, lang === "ja"));
            const x = el("td", "recent-x");
            const remove = el("button", "recent-remove", "×");
            remove.type = "button";
            remove.title = t("一覧から削除", "Remove from the list");
            remove.setAttribute("aria-label", remove.title);
            remove.onclick = (e) => {
                e.stopPropagation();
                void removeRecent(r.handle).then(loadRecent);
            };
            x.append(remove);
            row.append(name, when, x);
            row.onclick = () => void openRecent(r);
            row.onkeydown = (e) => {
                if (e.key === "Enter" && e.target === row) void openRecent(r);
            };
            return row;
        }),
    );
    $("recent").hidden = !shown.length;
    filter.hidden = !recents.length;
    $("recent-empty").hidden = recents.length > 0;
}

/** A workbook of the list opened again (the browser may ask to read it). */
async function openRecent(r: Recent) {
    let file: File;
    try {
        if (!(await mayRead(r.handle))) return;
        file = await r.handle.getFile();
    } catch (e) {
        const gone = (e as Error).name === "NotFoundError";
        toast(gone ? t(`${r.name} が見つかりません。移動または削除された可能性があります。`, `${r.name} was not found: it may have been moved or deleted.`) : String((e as Error).message || e));
        if (gone) void removeRecent(r.handle).then(loadRecent);
        return;
    }
    await openFile(file, r.handle);
}

/** How long a page opened for a file of the system waits for it before it shows the home (ms). */
const LAUNCH_WAIT = 3000;

/**
 * The workbooks opened from the system (an installed page's file handler), each once the page can
 * read it (`ready`). Asked for as the page starts, so that the home is not shown meanwhile.
 */
function takeLaunched(ready: Promise<void>) {
    const launch = (window as unknown as { launchQueue?: { setConsumer(f: (p: { files: FileSystemFileHandle[] }) => void): void } }).launchQueue;
    const expected = new URLSearchParams(location.search).get("launch") === "file";
    const none = () => {
        if (expected) endOpening();
    };
    if (!launch) return none();
    const timer = setTimeout(none, LAUNCH_WAIT);
    launch.setConsumer(async (p) => {
        clearTimeout(timer);
        const handle = p.files[0];
        if (!handle) return none();
        if (!book) startOpening();
        await ready;
        try {
            await openFile(await handle.getFile(), handle);
        } catch (e) {
            toast(t(`${handle.name} を開けません: ${(e as Error).message}`, `Cannot open ${handle.name}: ${(e as Error).message}`));
        } finally {
            if (!leaving) endOpening();
        }
    });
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
    if (document.documentElement.classList.contains(OPENING)) startOpening();
    void isolate();
    let ready = () => {};
    takeLaunched(new Promise((resolve) => (ready = resolve)));
    // (Back to this page from the one the workbook was handed to, kept as it was left.)
    window.addEventListener("pageshow", (e) => {
        if (!e.persisted) return;
        leaving = false;
        endOpening();
    });
    const response = fetch(versioned("ras_wasm_bg.wasm"));
    wasmModule = await (WebAssembly.compileStreaming ? WebAssembly.compileStreaming(response) : response.then((r) => r.arrayBuffer()).then((b) => WebAssembly.compile(b)));
    await init({ module_or_path: wasmModule });
    setLanguage(lang);
    await loadVersions();
    vbe = new VbeHost(vbeHooks);
    $("vbe-toggle").onclick = () => vbe.toggle();
    renderTitle();
    $("welcome-open").onclick = () => void chooseFile();
    $("welcome-new").onclick = () => void newBook();
    $("recent-filter").oninput = renderRecent;
    void loadRecent();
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
    $<HTMLInputElement>("compare-file").onchange = (e) => {
        const input = e.target as HTMLInputElement;
        const file = input.files?.[0];
        input.value = "";
        if (file) void compareWith(file);
    };
    $("compare-close").onclick = () => closeComparison();
    $("compare-export").onclick = () => void chooseExport();
    $("compare-swap").onclick = () => {
        if (!comparing) return;
        comparing = { before: comparing.after, after: comparing.before };
        void showComparison();
    };
    $<HTMLInputElement>("file").onchange = (e) => {
        const input = e.target as HTMLInputElement;
        const file = input.files?.[0];
        input.value = "";
        if (file) void openFile(file);
    };
    window.addEventListener("message", (e) => {
        if (vbe.handle(e)) return;
        const m = e.data && (e.data as { rasView?: unknown }).rasView;
        // (The page of the workbooks compared: only its export.)
        if (e.source && e.source === $<HTMLIFrameElement>("compare-frame").contentWindow) {
            const x = m as { type?: string; format?: unknown } | undefined;
            if (x && x.type === "exportDiff") void exportComparison(String(x.format ?? "csv"));
            else if (x && x.type === "link" && typeof (x as { url?: unknown }).url === "string" && /^(https?:\/\/|mailto:)/i.test(String((x as { url?: unknown }).url))) window.open(String((x as { url?: unknown }).url), "_blank", "noopener,noreferrer");
            return;
        }
        const frame = frameOf(e.source);
        if (!frame) return;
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
        } else if (e.altKey && e.key === "F11") {
            e.preventDefault();
            if (book) vbe.toggle();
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
    (window as LinkedWindow).rasShowPlace = (key, to) => {
        if (!book || book.linked !== key) return false;
        showPlace(to);
        return true;
    };
    (window as LinkedWindow).rasSavedStamp = (key) => (book?.linked === key ? book.savedStamp : undefined);
    (window as LinkedWindow).rasContent = (key, edits) => (book?.linked === key && book.edits !== edits ? { edits: book.edits, unsaved: dirty, bytes: current() } : null);
    (window as LinkedWindow).rasOpenHanded = (key, next, taken) => {
        if (!book || book.linked !== key || (dirty && !book.handedUnsaved && book.edits !== taken)) return false;
        dirty = false;
        void openHanded(next);
        return true;
    };
    // A workbook handed over by the page of another version (it was packed by this one), or by
    // the page a link to it was followed in.
    const handed = /^#open=([\w-]+)$/.exec(location.hash);
    if (handed) {
        window.history.replaceState(null, "", location.pathname + location.search);
        try {
            await openHanded(handed[1]);
        } finally {
            if (!leaving) endOpening();
        }
    }
    ready();
    window.addEventListener("beforeunload", (e) => {
        if (dirty) e.preventDefault();
    });
}

main().catch((e) => {
    endOpening();
    notice(t(`ページを開始できませんでした: ${String((e as Error).message || e)}`, `Could not start the page: ${String((e as Error).message || e)}`), "error");
});
