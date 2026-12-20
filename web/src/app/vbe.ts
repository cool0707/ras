// RAS on web's code editor (app/editor.html), as Excel's VBE: the embedded sources of the
// workbook open in RAS on web, edited with the playground's editor (the compiler's completion,
// hovers, parameter information and problems; the form designer), in a pane of RAS on web's
// page or in a tab of its own (`vbeProtocol.ts`). The page keeps the sources: every edit is
// sent to it, and it compiles them when the macros are started again and writes them into the
// workbook when it is saved (`vbeHost.ts`).

import { autocompletion, closeBrackets, closeBracketsKeymap, completionKeymap } from "@codemirror/autocomplete";
import { defaultKeymap, history as undoHistory, historyKeymap, indentWithTab } from "@codemirror/commands";
import { javascript } from "@codemirror/lang-javascript";
import { indentOnInput } from "@codemirror/language";
import { type Diagnostic as LintDiagnostic, lintGutter, setDiagnostics } from "@codemirror/lint";
import { searchKeymap } from "@codemirror/search";
import { Compartment, EditorState, type Extension } from "@codemirror/state";
import { EditorView, highlightActiveLine, keymap } from "@codemirror/view";
import "@vscode/codicons/dist/codicon.css";
import init, { Analysis, compile, format, newFormSpec, set_language as setLanguage, VbaAnalysis } from "../../pkg/ras_wasm.js";
import { newModuleSource } from "../../../editors/vscode/src/moduleNames";
import { type Ask, type Item, rasCompletions } from "../complete";
import { codeBehindPath, type DesignerHooks, FormDesigner } from "../designer";
import { common } from "../editorTheme";
import { Explorer } from "../explorer";
import { rasLanguage } from "../formula";
import { type Asks, type HoverInfo, rasHints, type SignatureInfo } from "../hover";
import { lang, t, translatePage } from "../i18n";
import { rasIcons } from "../icons";
import { closeMenu, showMenu, type MenuItem } from "../menu";
import { $, el, pick } from "../ui";
import { vbaHighlighting, vbaLanguage, type VbaAsks, type VbaLocation } from "../vba";
import { versioned } from "../versioned";
import type { FromVbe, ToVbe, VbaConversion, VbaProject, VbeFile, VbeLayout, VbeState, VbeView } from "./vbeProtocol";

interface Diag {
    path: string | null;
    line: number;
    col: number;
    endLine: number;
    endCol: number;
    severity: "error" | "warning" | "info" | "hint";
    code: string;
    message: string;
}
interface Compiled {
    diagnostics: Diag[];
    vba: { name: string; fileName: string; text: string }[];
    runTargets: { path: string; name: string; line: number }[];
    error: string | null;
}

// ---------------------------------------------------------------------------- state

let files: VbeFile[] = [];
let book = -1;
let bookName = "";
/** Why the sources cannot be edited (null: they can). */
let readOnly: string | null = null;
/** What to tell when there are no sources (null: the editor's own words). */
let emptyText: string | null = null;
let sheets: string[] = [];
let sheetControls: unknown = undefined;
let state: VbeState = { macros: "off", stale: false, dirty: false };
let layout: VbeLayout = "side";
/** The page answered: the editor has its workbook (false: it waits, or the page is gone). */
let connected = false;
let openTabs: string[] = [];
let active = "";
const states = new Map<string, EditorState>();
const formsAsText = new Set<string>();
let compiled: Compiled | null = null;
/** The workbook's VBA project (a workbook whose macros are VBA), null without one. */
let vbaProject: VbaProject | null = null;
/** Its components as files of the editor (`vbaPath`), edited here. */
let vbaFiles: VbeFile[] = [];
/** The last conversion of the VBA to RAS (null: not converted yet). */
let conversion: VbaConversion | null = null;
/** What the conversion tells, on the lines of the VBA (and of the RAS it became). */
let conversionDiags: Diag[] = [];
/** What the project (the tree) shows: the VBA project or the RAS sources. */
let mode: "vba" | "ras" = "ras";
let editor: EditorView;
let vbaView: EditorView;
/** The language of the panel under the editor: VBA (what RAS compiles to) or RAS (what the VBA converts to). */
const bottomLanguage = new Compartment();
let bottomIsRas = false;
let explorer: Explorer;
let designer: FormDesigner;

const isForm = (path: string) => /^forms\/[^/]+\.form\.json$/i.test(path);
/** The root of the VBA project in the tree (paths of the VBA components start with it). */
const VBA_ROOT = "VBAProject";
const isVba = (path: string) => path.startsWith(`${VBA_ROOT}/`);
/** A file of the editor: of the RAS sources, or a component of the VBA project. */
const fileOf = (path: string) => (isVba(path) ? vbaFiles : files).find((f) => f.path === path);
/** The component of the VBA project a file of the editor is. */
const vbaName = (path: string) => path.slice(path.lastIndexOf("/") + 1).replace(/\.(bas|cls|frm)$/i, "");
/** The path of a component of the VBA project in the tree, by its folder as the VBE shows it. */
function vbaPath(m: { name: string; kind: string }): string {
    const folder = m.kind === "document" ? "Microsoft Excel Objects" : m.kind === "form" ? t("フォーム", "Forms") : m.kind === "class" ? t("クラス モジュール", "Class Modules") : t("標準モジュール", "Modules");
    return `${VBA_ROOT}/${folder}/${m.name}.${m.kind === "standard" ? "bas" : m.kind === "form" ? "frm" : "cls"}`;
}
const toml = () => files.find((f) => f.path === "ras.toml")?.text ?? "";
const MOD = /Mac|iPhone|iPad/.test(navigator.platform) ? "⌘" : "Ctrl+";

// ---------------------------------------------------------------------------- the page of the workbook

/** The page of RAS on web: the one this editor is a frame of, or the one that opened its tab. */
function host(): Window | null {
    if (window.parent !== window) return window.parent;
    const o = window.opener as Window | null;
    return o && !o.closed ? o : null;
}

function post(m: FromVbe) {
    host()?.postMessage({ rasVbe: m }, location.origin);
}

let sendTimer = 0;
/** The sources sent to the page (soon after an edit, or now). */
function sendFiles(now = false) {
    clearTimeout(sendTimer);
    if (readOnly !== null || book < 0) return;
    const send = () => post({ type: "edit", book, files: files.map((f) => ({ path: f.path, text: f.text })) });
    if (now) send();
    else sendTimer = window.setTimeout(send, 300);
}

let vbaTimer = 0;
/** The VBA sent to the page (soon after an edit, or now), which converts it to RAS again. */
function sendVba(now = false) {
    clearTimeout(vbaTimer);
    vbaTimer = 0;
    if (!vbaProject || book < 0) return;
    const send = () => {
        vbaTimer = 0;
        post({ type: "vba", book, modules: Object.fromEntries(vbaFiles.map((f) => [vbaName(f.path), f.text])) });
    };
    if (now) send();
    else vbaTimer = window.setTimeout(send, 400);
}

/** Whether edits were not sent yet: sent before what the page does with them. */
function flush() {
    if (sendTimer) {
        clearTimeout(sendTimer);
        sendTimer = 0;
        sendFiles(true);
    }
    if (vbaTimer) sendVba(true);
}

function received(m: ToVbe) {
    if (m.type === "load") {
        waiting = false;
        answered = true;
        const same = m.book === book;
        book = m.book;
        bookName = m.name;
        readOnly = m.readOnly;
        emptyText = m.empty;
        sheets = m.sheets;
        sheetControls = m.sheetControls ?? undefined;
        layout = m.layout;
        connected = m.files !== null;
        const view = m.view ?? (same ? { tabs: openTabs, active } : null);
        // (What is being typed is kept: the file open is opened again below.)
        if (same && active && editor && !$("editor").hidden) states.set(active, editor.state);
        // (The same workbook loaded again keeps what is being typed, unless the page's sources are others.)
        const incoming = m.files ?? [];
        if (!same || JSON.stringify(incoming) !== JSON.stringify(files)) {
            files = incoming.map((f) => ({ ...f }));
            for (const p of [...states.keys()]) if (!isVba(p)) states.delete(p);
        }
        const vba = (m.vba?.modules ?? []).map((x) => ({ path: vbaPath(x), text: x.code }));
        if (!same || JSON.stringify(vba) !== JSON.stringify(vbaFiles)) {
            vbaFiles = vba;
            for (const p of [...states.keys()]) if (isVba(p)) states.delete(p);
        }
        vbaProject = m.vba;
        setConversion(m.vba?.conversion ?? null);
        if (!vbaProject) mode = "ras";
        else if (!same) mode = savedMode() ?? "vba";
        renderMode();
        $("immediate").textContent = "";
        if (m.immediate) printed(m.immediate, "stdout");
        setState(m.state);
        renderLayout();
        openTabs = (view?.tabs ?? []).filter((p) => fileOf(p));
        const first = view && fileOf(view.active) ? view.active : (openTabs[0] ?? (mode === "vba" ? (vbaFiles.find((f) => f.path.endsWith(".bas")) ?? vbaFiles.find((f) => f.text.trim()))?.path : undefined) ?? files.find((f) => f.path.startsWith("src/"))?.path ?? files.find((f) => f.path.endsWith(".ras"))?.path ?? "");
        active = "";
        if (first) openFile(first);
        else showEmpty();
        runCompile();
        document.title = bookName ? `${bookName} - ${t("RAS エディター", "RAS Editor")}` : t("RAS エディター", "RAS Editor");
        noteOfMode();
        return;
    }
    if (m.type === "converted") {
        if (m.book !== book) return;
        const was = new Map(files.map((f) => [f.path, f.text]));
        files = m.files.map((f) => ({ ...f }));
        for (const f of files) if (was.get(f.path) !== f.text) states.delete(f.path);
        setConversion(m.conversion);
        // (The RAS file open shows what the VBA became now.)
        if (active && !isVba(active) && was.get(active) !== fileOf(active)?.text) {
            const at = active;
            active = "";
            if (fileOf(at)) openFile(at);
            else showEmpty();
        }
        runCompile();
        return;
    }
    if (m.type === "state") return setState(m.state);
    if (m.type === "print") return printed(m.text, m.stream);
    if (m.type === "reveal") {
        if (!files.some((f) => f.path === m.path)) return;
        active = "";
        openFile(m.path, { line: Math.max(0, m.line - 1), col: 0 });
        return;
    }
    if (m.type === "bye") gone();
}

/**
 * The page of the workbook closed or reloaded: nothing can be done here until it is back (a tab
 * of its own asks the page that opened it again: one reloaded takes it).
 */
let waiting = false;
/** The page answered (`load`) since the editor was opened or the page was back. */
let answered = false;
function gone() {
    waiting = window.parent === window;
    if (!connected && book < 0) return;
    connected = false;
    book = -1;
    note(t("ブックのページとの接続が切れました（ページが閉じられたか、読み込み直されました）。", "The page of the workbook is gone (it was closed or reloaded)."));
    setState({ macros: "off", stale: false, dirty: false });
    for (const b of ["vbe-run", "vbe-run-more", "vbe-apply", "vbe-save"]) $<HTMLButtonElement>(b).disabled = true;
}

function setState(s: VbeState) {
    state = s;
    const label = $("vbe-state");
    // (The edits are taken at once, as Excel takes those of the VBE: but not while a macro runs or
    // a form is shown, nor while they have errors.)
    const behind = s.stale && s.macros !== "off" && (s.waiting === "busy" || s.waiting === "errors");
    label.textContent =
        s.macros === "running"
            ? behind
                ? s.waiting === "busy"
                    ? t("マクロ実行中（終わると編集を反映）", "Macros running (the edits are taken when done)")
                    : t("マクロ実行中（エラーのため編集前のソース）", "Macros running (sources before the edits: errors)")
                : t("マクロ実行中", "Macros running")
            : s.macros === "stopped"
              ? t("マクロ停止中", "Macros stopped")
              : t("マクロ無効", "Macros disabled");
    label.className = `vbe-state ${s.macros}${behind ? " stale" : ""}`;
    label.title = behind
        ? s.waiting === "busy"
            ? t("実行中のマクロか表示中のフォームがあります。それが終わると、編集したソースをすぐに反映します。", "A macro runs or a form is shown. Once it is done, the sources edited are taken at once.")
            : t("ソースにエラーがあるため、編集前のソースで動いています。［問題］のエラーを直すと反映します。", "The sources have errors: the macros run the sources before the edits. Fixing the errors in Problems takes the edits.")
        : s.macros === "running"
          ? t("編集はすぐにマクロに反映します（Workbook_Open は動きません。モジュールの変数は初期化されます）。", "Edits are taken by the macros at once (Workbook_Open does not run again; the variables of the modules start over).")
          : "";
    $<HTMLButtonElement>("vbe-apply").classList.toggle("primary", behind);
    const edit = connected && readOnly === null;
    $<HTMLButtonElement>("vbe-run").disabled = !connected;
    $<HTMLButtonElement>("vbe-run-more").disabled = !connected;
    $<HTMLButtonElement>("vbe-apply").disabled = !connected || !files.length;
    $<HTMLButtonElement>("vbe-run").title = mode === "vba" ? t("カーソルのあるプロシージャを実行する（F5）。VBA は RAS に変換したもので動きます", "Run the procedure at the cursor (F5). The VBA runs as converted to RAS") : t("カーソルのある関数を実行する（F5）", "Run the function at the cursor (F5)");
    $<HTMLButtonElement>("vbe-save").disabled = !connected;
    for (const b of ["explorer-new-module", "explorer-new-file", "explorer-new-form"]) {
        $<HTMLButtonElement>(b).disabled = !edit;
        $(b).hidden = mode === "vba";
    }
}

function renderLayout() {
    const b = $("vbe-layout");
    const side = layout === "side";
    b.title = side ? t("別のタブで開く", "Open in a tab of its own") : t("ブックのページの中に表示する", "Show in the page of the workbook");
    b.setAttribute("aria-label", b.title);
    b.firstElementChild!.className = `codicon codicon-${side ? "link-external" : "layout-sidebar-left"}`;
    document.body.classList.toggle("vbe-window", !side);
}

/** The bar under the title (null: hidden). */
function note(text: string | null, buttons: HTMLElement[] = []) {
    $("vbe-note").hidden = !text;
    $("vbe-note-text").textContent = text ?? "";
    $("vbe-note-buttons").replaceChildren(...buttons);
}

// ---------------------------------------------------------------------------- the immediate panel

/** What the macros print (`debug.print`, the errors of their handlers), as the VBE's イミディエイト. */
function printed(text: string, stream: "stdout" | "stderr") {
    const out = $("immediate");
    const span = el("span", stream === "stderr" ? "stderr" : undefined);
    // (`src/x.ras:12` of the errors: a link to the line.)
    let last = 0;
    for (const m of text.matchAll(/((?:src|objects|forms|types)\/[^\s:()（）]+\.ras):(\d+)/g)) {
        span.append(text.slice(last, m.index));
        // (Of a source converted from the VBA: the line of the VBA it was converted from.)
        const vba = vbaProject ? vbaPlace(m[1], Number(m[2])) : null;
        const a = el("a", "vbe-link", vba ? `${vbaName(vba.path)}:${vba.line}` : m[0]);
        if (vba) a.title = `${m[0]} (RAS)`;
        a.href = "#";
        const path = vba?.path ?? m[1];
        const line = vba?.line ?? Number(m[2]);
        a.onclick = (e) => {
            e.preventDefault();
            if (!fileOf(path)) return;
            if (vba && mode !== "vba") setMode("vba");
            active = "";
            openFile(path, { line: Math.max(0, line - 1), col: 0 });
        };
        span.append(a);
        last = (m.index ?? 0) + m[0].length;
    }
    span.append(text.slice(last));
    out.append(span);
    out.scrollTop = out.scrollHeight;
    if (stream === "stderr") showBottom("immediate");
}

function showBottom(name: string) {
    for (const tab of document.querySelectorAll<HTMLButtonElement>(".vbe-bottom [role=tab]")) tab.setAttribute("aria-selected", String(tab.dataset.tab === name));
    for (const body of document.querySelectorAll<HTMLElement>(".vbe-bottom .tab-body")) body.hidden = body.dataset.body !== name;
    $("immediate-clear").hidden = name !== "immediate";
    $("vba-module").hidden = name !== "vba";
    if (name === "vba") renderVba();
}

// ---------------------------------------------------------------------------- the editor

function language(path: string): Extension {
    if (path.endsWith(".toml")) return [];
    if (isVba(path)) return vbaLanguage(vbaAsks, gotoVba);
    if (path.endsWith(".json")) return javascript();
    return [rasLanguage(rasCompletions(asks.completions)), rasHints(asks)];
}

function editorState(f: VbeFile): EditorState {
    return EditorState.create({
        doc: f.text,
        extensions: [
            common,
            undoHistory(),
            highlightActiveLine(),
            indentOnInput(),
            closeBrackets(),
            autocompletion(),
            lintGutter(),
            language(f.path),
            EditorState.readOnly.of(isVba(f.path) ? false : readOnly !== null),
            keymap.of([{ key: "Shift-Alt-f", run: () => (formatActive(), true) }, indentWithTab, ...closeBracketsKeymap, ...defaultKeymap, ...searchKeymap, ...historyKeymap, ...completionKeymap]),
            EditorView.updateListener.of((u) => {
                if (u.selectionSet && !u.docChanged && isVba(active)) followVba();
                if (!u.docChanged) return;
                const file = fileOf(active);
                if (!file) return;
                file.text = u.state.doc.toString();
                if (isVba(file.path)) return sendVba();
                if (isForm(file.path)) designer.changed(file.path);
                edited();
            }),
        ],
    });
}

/** The sources changed here: checked again, and sent to the page. */
function edited() {
    scheduleCompile();
    sendFiles();
}

function openFile(path: string, at?: { line: number; col: number }) {
    const f = fileOf(path);
    if (!f) return;
    if (active && !$("editor").hidden) states.set(active, editor.state);
    if (!openTabs.includes(path)) openTabs.splice(active && openTabs.includes(active) ? openTabs.indexOf(active) + 1 : openTabs.length, 0, path);
    active = path;
    explorer.reveal(path);
    $("editor-empty").hidden = true;
    if (isForm(path) && at) formsAsText.add(path);
    if (isForm(path) && !formsAsText.has(path)) {
        $("editor").hidden = true;
        designer.show(path);
        renderFiles();
        return;
    }
    designer.hide();
    $("editor").hidden = false;
    let s = states.get(path);
    if (!s || s.doc.toString() !== f.text) s = editorState(f);
    editor.setState(s);
    applyDiagnostics();
    if (at) {
        const doc = editor.state.doc;
        const line = doc.line(Math.min(Math.max(at.line + 1, 1), doc.lines));
        editor.dispatch({ selection: { anchor: Math.min(line.from + at.col, line.to) }, scrollIntoView: true });
    }
    editor.focus();
    renderFiles();
    if (!$<HTMLElement>("vba").closest<HTMLElement>(".tab-body")!.hidden) renderVba();
    else renameBottom();
}

/** No file open: why, and what can be done. */
function showEmpty() {
    active = "";
    designer.hide();
    $("editor").hidden = true;
    $("editor-empty").hidden = false;
    const buttons = $("editor-empty-buttons");
    buttons.replaceChildren();
    if (!connected) {
        $("editor-empty-text").textContent = waiting || !answered ? t("ブックのページに接続しています…", "Connecting to the page of the workbook…") : t("ブックが開かれていません。", "No workbook is open.");
    } else if (mode === "vba" && vbaFiles.length) {
        $("editor-empty-text").textContent = t("開いているモジュールはありません。左の VBA プロジェクトからモジュールを開いてください。", "No modules are open. Open a module from the VBA project on the left.");
    } else if (!files.length) {
        $("editor-empty-text").textContent = emptyText ?? t("このブックには RAS のマクロがありません。", "This workbook has no RAS macros.");
        if (readOnly === null) {
            const b = el("button", "primary", t("マクロを作る", "Create Macros"));
            b.title = t("ras.toml と標準モジュール src/module1.ras を作ります。保存すると、VBA に変換してブックに書き込み、ソースを埋め込みます（.xlsx は .xlsm になります）", "Makes ras.toml and the standard module src/module1.ras. Saved, they are compiled to VBA and written into the workbook with the sources embedded (a .xlsx becomes a .xlsm)");
            b.onclick = newProject;
            buttons.append(b);
        }
    } else {
        $("editor-empty-text").textContent = t("開いているファイルはありません。左のプロジェクトからファイルを開いてください。", "No files are open. Open a file from the project on the left.");
    }
    renderFiles();
}

/** The first sources of a workbook without macros: ras.toml and a standard module. */
function newProject() {
    if (readOnly !== null || !connected) return;
    const stem = bookName.replace(/\.[^.]*$/, "");
    let name = stem.replace(/[^A-Za-z0-9_]/g, "");
    if (!/^[A-Za-z]/.test(name)) name = `Book${name}`;
    files = [
        { path: "ras.toml", text: `[project]\nname = "${name.slice(0, 31)}"\n${lang === "ja" ? "" : "\n[target]\ncodepage = 1252\n"}` },
        {
            path: "src/module1.ras",
            text: t("/**\n * マクロ。［実行］（F5）や、ブックの［マクロ］（Alt+F8）から実行できます。\n */\n", "/**\n * A macro. Run it with Run (F5), or from Macros (Alt+F8) of the workbook.\n */\n") + `export function hello() {\n    msgBox(${JSON.stringify(t("こんにちは、RAS!", "Hello, RAS!"))});\n}\n`,
        },
    ];
    states.clear();
    active = "";
    openFile("src/module1.ras", { line: 4, col: 0 });
    setState(state);
    edited();
}

function closeTab(path: string) {
    const i = openTabs.indexOf(path);
    if (i < 0) return;
    openTabs.splice(i, 1);
    if (active !== path) return renderFiles();
    if (!$("editor").hidden) states.set(path, editor.state);
    const next = openTabs[Math.min(i, openTabs.length - 1)];
    active = "";
    if (next) openFile(next);
    else showEmpty();
}

function renderFiles() {
    openTabs = openTabs.filter((p) => fileOf(p));
    explorer.render();
    const nav = $("files");
    nav.textContent = "";
    const errors = errorCounts();
    for (const path of openTabs) {
        const b = el("button", `file${errors.has(path) ? " has-error" : ""}`);
        b.setAttribute("aria-selected", String(path === active));
        b.title = isVba(path) ? `${vbaName(path)} (VBA)` : path;
        const name = path.slice(path.lastIndexOf("/") + 1);
        b.append(name);
        if (openTabs.some((p) => p !== path && p.slice(p.lastIndexOf("/") + 1) === name) && path.includes("/") && !isVba(path)) b.append(el("span", "dir", path.slice(0, path.lastIndexOf("/"))));
        const x = el("span", "x codicon codicon-close");
        x.title = t("閉じる", "Close");
        x.onclick = (e) => {
            e.stopPropagation();
            closeTab(path);
        };
        b.append(x);
        b.onclick = () => {
            if (path === active && isForm(path)) {
                if (formsAsText.has(path)) formsAsText.delete(path);
                else formsAsText.add(path);
                active = "";
            }
            openFile(path);
        };
        b.onauxclick = (e) => {
            if (e.button !== 1) return;
            e.preventDefault();
            closeTab(path);
        };
        nav.append(b);
        if (path === active) b.scrollIntoView({ block: "nearest", inline: "nearest" });
    }
}

function formatActive() {
    const f = files.find((x) => x.path === active);
    if (!f || !f.path.endsWith(".ras") || readOnly !== null) return;
    const out = format(f.text);
    if (out === undefined) return toast(t("構文エラーがあるため整形できません", "Cannot format: the file has syntax errors"));
    if (out !== f.text) editor.dispatch({ changes: { from: 0, to: editor.state.doc.length, insert: out } });
}

// ---------------------------------------------------------------------------- the project's files

/** Why a file cannot be made or edited here (the sources are read-only, or the page is gone). */
function cannotEdit(): boolean {
    if (mode === "vba") {
        toast(t("VBA のモジュールの追加・名前の変更・削除はできません（Excel の VBE で行ってください）", "VBA modules cannot be added, renamed or deleted here (use Excel's VBE)"));
        return true;
    }
    if (readOnly !== null) {
        toast(readOnly);
        return true;
    }
    if (!connected) {
        toast(t("ブックのページに接続していません", "Not connected to the page of the workbook"));
        return true;
    }
    return false;
}

function validPath(p: string, except?: VbeFile): string | null {
    const path = p.trim().replace(/\\/g, "/").replace(/^\/+/, "");
    // (Not test/: the tests are not embedded in the workbook, spec §14.9.7.)
    if (!/^(src|objects|types)\/[^/].*\.ras$/.test(path)) {
        toast(t("src/・objects/・types/ の下の .ras ファイルにしてください（例: src/util.ras）。テストはブックに埋め込まれません", "Use a .ras file under src/, objects/ or types/ (e.g. src/util.ras). Tests are not embedded in the workbook"));
        return null;
    }
    if (files.some((f) => f !== except && f.path.toLowerCase() === path.toLowerCase())) {
        toast(t(`${path} はもうあります`, `${path} already exists`));
        return null;
    }
    return path;
}

function templateOf(path: string): string {
    return path.startsWith("objects/")
          ? '@on("Worksheet.Change")\nfunction onChange(target: Excel.Range) {\n    debug.print(target.address);\n}\n'
          : path.startsWith("types/")
            ? ""
            : "export function example() {\n}\n";
}

function newModuleName(path: string): { vbaName: string; error: string | null } {
    const stem = path.slice(path.lastIndexOf("/") + 1).replace(/\.ras$/i, "");
    return JSON.parse(analysis().newModuleName(stem)) as { vbaName: string; error: string | null };
}

function moduleNameError(path: string): string | undefined {
    if (files.some((f) => f.path.toLowerCase() === path.toLowerCase())) return t(`${path} はもうあります`, `${path} already exists`);
    return newModuleName(path).error ?? undefined;
}

/** A project for the first file of a workbook without one: its ras.toml first. */
function ensureProject() {
    if (files.some((f) => f.path === "ras.toml")) return;
    const stem = bookName.replace(/\.[^.]*$/, "").replace(/[^A-Za-z0-9_]/g, "");
    const name = /^[A-Za-z]/.test(stem) ? stem : `Book${stem}`;
    files.push({ path: "ras.toml", text: `[project]\nname = "${name.slice(0, 31)}"\n${lang === "ja" ? "" : "\n[target]\ncodepage = 1252\n"}` });
}

function addForm(name: string): boolean {
    if (!/^[A-Za-z][A-Za-z0-9_]{0,30}$/.test(name)) {
        toast(t(`${name} はフォーム名に使えません（英字で始まり、英数字と _ からなる 31 文字以内の名前にしてください）`, `${name} cannot be a form name (use up to 31 letters, digits and _, starting with a letter)`));
        return false;
    }
    if (files.some((f) => f.path.toLowerCase().startsWith(`forms/${name.toLowerCase()}.`))) {
        toast(t(`フォーム ${name} はもうあります`, `The form ${name} already exists`));
        return false;
    }
    ensureProject();
    const spec = `forms/${name}.form.json`;
    files.push({ path: spec, text: newFormSpec(name) });
    files.push({
        path: codeBehindPath(spec),
        text: t(
            `// フォーム ${name} のコードビハインド。\`this\` がフォームで、コントロールは \`this.<名前>\` で参照します。\n// イベントは @on("<コントロール名>.<イベント>") を付けた関数で受け取ります（フォーム自身は UserForm）。\n// 表示するには、ほかのモジュールから ${name}.show() を呼びます。\n`,
            `// The code-behind of the form ${name}. \`this\` is the form; its controls are \`this.<name>\`.\n// Events are received by functions with @on("<control name>.<event>") (the form itself is UserForm).\n// To show the form, call ${name}.show() from another module.\n`,
        ),
    });
    openFile(spec);
    edited();
    return true;
}

function createFile(typed: string, module = false): boolean {
    if (cannotEdit()) return false;
    if (module) {
        const path = /\.ras$/i.test(typed) ? typed : `${typed}.ras`;
        const error = moduleNameError(path);
        if (error) {
            toast(error);
            return false;
        }
        ensureProject();
        files.push({ path, text: newModuleSource(newModuleName(path).vbaName, lang === "ja") });
        openFile(path);
        edited();
        return true;
    }
    if (/^forms\//i.test(typed)) return addForm(typed.slice(6).replace(/(\.form\.json|\.json|\.ras)$/i, ""));
    const path = validPath(/\.[^/]*$/.test(typed) ? typed : `${typed}.ras`);
    if (!path) return false;
    ensureProject();
    files.push({ path, text: templateOf(path) });
    openFile(path);
    edited();
    return true;
}

function renameFile(from: string, to: string): boolean {
    if (cannotEdit()) return false;
    const f = files.find((x) => x.path === from);
    if (!f) return false;
    if (to === from) return true;
    const path = validPath(to, f);
    if (!path) return false;
    states.delete(f.path);
    const wasActive = active === f.path;
    openTabs = openTabs.map((p) => (p === f.path ? path : p));
    f.path = path;
    if (wasActive) {
        active = "";
        openFile(path);
    }
    renderFiles();
    edited();
    return true;
}

function removeFile(path: string) {
    if (cannotEdit()) return;
    const removed = isForm(path) ? [path, codeBehindPath(path)] : [path];
    files = files.filter((f) => !removed.includes(f.path));
    for (const p of removed) {
        states.delete(p);
        closeTab(p);
    }
    renderFiles();
    edited();
}

// ---------------------------------------------------------------------------- the compiler

let compileTimer = 0;
function scheduleCompile(delay = 250) {
    clearTimeout(compileTimer);
    compileTimer = window.setTimeout(runCompile, delay);
}

function compileInput() {
    return {
        files: files.filter((f) => f.path.endsWith(".ras") || isForm(f.path)),
        toml: toml(),
        sheets,
        sheetControls,
    };
}

let analysed: { input: string; analysis: Analysis } | null = null;
function analysis(): Analysis {
    const input = JSON.stringify({ ...compileInput(), js: false });
    if (analysed?.input !== input) {
        analysed?.analysis.free();
        analysed = null;
        analysed = { input, analysis: new Analysis(input) };
    }
    return analysed.analysis;
}

/** The VBA project as `VbaAnalysis` takes it: its modules as edited, the controls of its forms and sheets. */
function vbaInput(): string {
    const sheets = (Array.isArray(sheetControls) ? sheetControls : []) as { name: string; controls: { name: string; type: string }[] }[];
    const modules = vbaFiles.map((f) => {
        const name = vbaName(f.path);
        const m = vbaProject?.modules.find((x) => x.name.toLowerCase() === name.toLowerCase());
        const kind = m?.kind ?? (f.path.endsWith(".bas") ? "standard" : "class");
        const controls = kind === "form" ? (m?.controls ?? []) : kind === "document" ? (sheets.find((x) => x.name.toLowerCase() === name.toLowerCase())?.controls.map((c) => [c.name, c.type]) ?? []) : [];
        return { name, kind, code: f.text, controls };
    });
    return JSON.stringify({ workbook: vbaProject?.workbook ?? "ThisWorkbook", modules });
}

let vbaAnalysed: { input: string; analysis: VbaAnalysis; spellings?: Record<string, string> } | null = null;
function vbaAnalysis(): VbaAnalysis {
    const input = vbaInput();
    if (vbaAnalysed?.input !== input) {
        vbaAnalysed?.analysis.free();
        vbaAnalysed = null;
        vbaAnalysed = { input, analysis: new VbaAnalysis(input) };
    }
    return vbaAnalysed.analysis;
}

const vbaAsks: VbaAsks = {
    completions: (line, col, auto) => JSON.parse(vbaAnalysis().completions(vbaName(active), line, col, auto)) as Item[],
    hover: (line, col) => JSON.parse(vbaAnalysis().hover(vbaName(active), line, col)) as HoverInfo | null,
    signature: (line, col) => JSON.parse(vbaAnalysis().signatureHelp(vbaName(active), line, col)) as SignatureInfo | null,
    definition: (line, col) => JSON.parse(vbaAnalysis().definition(vbaName(active), line, col)) as VbaLocation | null,
    spellings: () => {
        try {
            const a = vbaAnalysis();
            vbaAnalysed!.spellings ??= JSON.parse(a.spellings()) as Record<string, string>;
            return vbaAnalysed!.spellings;
        } catch {
            return null;
        }
    },
};

/** Opens where a name of the VBA project is declared. */
function gotoVba(at: VbaLocation) {
    const f = vbaFiles.find((x) => vbaName(x.path).toLowerCase() === at.module.toLowerCase());
    if (f) openFile(f.path, { line: at.line, col: at.col });
}

const asks: Asks & { completions: Ask } = {
    completions: (line, col, namedOnly) => JSON.parse(analysis().completions(active, line, col, namedOnly)) as Item[],
    hover: (line, col) => JSON.parse(analysis().hover(active, line, col)) as HoverInfo | null,
    signature: (line, col) => JSON.parse(analysis().signatureHelp(active, line, col)) as SignatureInfo | null,
};

function runCompile() {
    clearTimeout(compileTimer);
    if (!files.length) {
        compiled = null;
    } else {
        compiled = JSON.parse(compile(JSON.stringify(compileInput()))) as Compiled;
        if (compiled.error) compiled.diagnostics = [{ path: "ras.toml", line: 0, col: 0, endLine: 0, endCol: 0, severity: "error", code: "toml", message: compiled.error }];
    }
    const diags = allDiags();
    const errors = diags.filter((d) => d.severity === "error").length;
    const warnings = diags.filter((d) => d.severity === "warning").length;
    const count = $("problem-count");
    count.textContent = diags.length ? String(diags.length) : "";
    count.className = `count${errors ? " e" : warnings ? " w" : ""}`;
    applyDiagnostics();
    renderProblems();
    renderFiles();
    if (!$<HTMLElement>("vba").closest<HTMLElement>(".tab-body")!.hidden) renderVba();
}

/** What the compiler tells of the RAS sources, and what the conversion tells of the VBA. */
function allDiags(): Diag[] {
    return [...conversionDiags, ...(compiled?.diagnostics ?? [])];
}

function errorCounts(): Map<string, number> {
    const counts = new Map<string, number>();
    for (const d of allDiags()) if ((d.severity === "error" || (d.severity === "warning" && isVba(d.path ?? ""))) && d.path) counts.set(d.path, (counts.get(d.path) || 0) + 1);
    return counts;
}

function position(doc: EditorState["doc"], line: number, col: number): number {
    if (line + 1 > doc.lines) return doc.length;
    const l = doc.line(line + 1);
    return Math.min(l.from + col, l.to);
}

function applyDiagnostics() {
    if (!editor || $("editor").hidden) return;
    const doc = editor.state.doc;
    const list: LintDiagnostic[] = allDiags()
        .filter((d) => d.path === active)
        .map((d) => {
            const from = position(doc, d.line, d.col);
            let to = position(doc, d.endLine, d.endCol);
            if (to <= from) to = Math.min(from + 1, doc.length);
            return { from, to, severity: d.severity === "hint" ? "hint" : d.severity, message: d.code ? `${d.message} [${d.code}]` : d.message, source: "ras" };
        });
    editor.dispatch(setDiagnostics(editor.state, list));
}

function renderProblems() {
    const ul = $("problems");
    ul.textContent = "";
    const diags = allDiags();
    if (!diags.length) {
        ul.append(el("li", "empty", files.length || vbaFiles.length ? t("問題はありません。", "No problems.") : ""));
        return;
    }
    for (const d of diags) {
        const li = el("li", d.severity);
        li.append(el("span", "sev", d.severity === "error" ? t("エラー", "Error") : d.severity === "warning" ? t("警告", "Warning") : t("情報", "Info")), el("span", "msg", d.code ? `${d.message} [${d.code}]` : d.message));
        if (d.path) li.append(el("span", "where", isVba(d.path) ? `${vbaName(d.path)} (VBA):${d.line + 1}` : `${d.path}:${d.line + 1}:${d.col + 1}`));
        li.onclick = () => {
            if (!d.path || !fileOf(d.path)) return;
            active = "";
            openFile(d.path, { line: d.line, col: d.col });
        };
        ul.append(li);
    }
}

/** The RAS file the VBA component open was converted to (null: the file open is not VBA). */
function convertedPath(): string | null {
    if (!isVba(active)) return null;
    const name = vbaName(active).toLowerCase();
    return conversion?.modules?.find((m) => m.name.toLowerCase() === name)?.path ?? "";
}

/**
 * The place in the VBA that the line `line` (1-based) of the RAS file `path` was converted from
 * (the line before it that has one, for a line the conversion added), null when `path` is not
 * converted from the VBA.
 */
function vbaPlace(path: string, line: number): { path: string; line: number } | null {
    const m = conversion?.modules?.find((x) => x.path === path);
    const f = m && vbaFiles.find((x) => vbaName(x.path).toLowerCase() === m.name.toLowerCase());
    if (!m?.lines?.length || !f) return null;
    for (let i = Math.min(line, m.lines.length) - 1; i >= 0; i--) if (m.lines[i] > 0) return { path: f.path, line: m.lines[i] };
    return { path: f.path, line: 1 };
}

/** The panel under the editor named for what it shows: the RAS of the VBA open, else the VBA of the RAS. */
function renameBottom() {
    const tab = document.querySelector<HTMLButtonElement>('.vbe-bottom [data-tab="vba"]')!;
    const ras = isVba(active);
    tab.textContent = ras ? "RAS" : "VBA";
    tab.title = ras ? t("この VBA を変換した RAS（編集すると変換し直します）", "The RAS this VBA converts to (converted again as it is edited)") : t("保存したときにブックに書き込む VBA", "The VBA written into the workbook when it is saved");
}

/** The text of the panel under the editor, in the language it is in. */
function showBottomText(text: string, ras: boolean) {
    if (bottomIsRas !== ras) {
        bottomIsRas = ras;
        vbaView.dispatch({ effects: bottomLanguage.reconfigure(ras ? rasLanguage(rasCompletions(() => [])) : vbaHighlighting()) });
    }
    if (vbaView.state.doc.toString() !== text) vbaView.dispatch({ changes: { from: 0, to: vbaView.state.doc.length, insert: text } });
}

/** The VBA the sources compile to (what saving writes into the workbook); for the VBA open, the RAS it converts to. */
function renderVba() {
    renameBottom();
    const select = $<HTMLSelectElement>("vba-module");
    const ras = convertedPath();
    if (ras !== null) {
        select.hidden = true;
        const text = fileOf(ras)?.text ?? (conversion?.error ? `// ${conversion.error}` : conversion ? t("// このモジュールは変換されません", "// This module is not converted") : t("// まだ変換していません（ブックを開いたときに変換します）", "// Not converted yet (it is converted as the workbook is opened)"));
        showBottomText(text, true);
        followVba();
        return;
    }
    select.hidden = false;
    const list = compiled?.vba ?? [];
    const was = select.value;
    select.textContent = "";
    for (const v of list) select.append(Object.assign(el("option", undefined, v.fileName), { value: v.fileName }));
    // (The module of the file open, when it has one of the same name.)
    const stem = active.slice(active.lastIndexOf("/") + 1).replace(/\.ras$/i, "").toLowerCase();
    const pick = list.find((v) => v.fileName === was) && !stem ? was : (list.find((v) => v.name.toLowerCase() === stem)?.fileName ?? (list.some((v) => v.fileName === was) ? was : list[0]?.fileName ?? ""));
    select.value = pick;
    const text = list.find((v) => v.fileName === pick)?.text ?? (files.length ? t("' エラーがあるため VBA を作れません", "' The VBA cannot be made: there are errors") : "");
    showBottomText(text, false);
}

/** The procedure of the VBA at line `line` (0-based) of `text`: its name and the line it starts on. */
function procedureAt(text: string, line: number): { name: string; line: number; args: boolean } | null {
    const lines = text.split("\n");
    for (let i = Math.min(line, lines.length - 1); i >= 0; i--) {
        const l = lines[i];
        if (i < line && /^\s*End\s+(Sub|Function|Property)\b/i.test(l)) return null;
        const m = /^\s*(?:(?:Public|Private|Friend|Static)\s+)*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_\p{L}][\w\p{L}]*)\s*\(([^)]*)\)/iu.exec(l);
        if (m) return { name: m[1], line: i, args: m[2].trim() !== "" };
    }
    return null;
}

/** The RAS under the editor scrolled to what the procedure at the cursor of the VBA became. */
function followVba() {
    if (!isVba(active) || $("editor").hidden || $<HTMLElement>("vba").closest<HTMLElement>(".tab-body")!.hidden) return;
    const doc = editor.state.doc;
    const at = doc.lineAt(editor.state.selection.main.head).number;
    const ras = vbaView.state.doc;
    // (The lines the line of the VBA at the cursor became, when the conversion tells them.)
    const lines = conversion?.modules?.find((m) => m.path === convertedPath())?.lines;
    const first = lines ? lines.indexOf(at) : -1;
    if (lines && first >= 0 && first < ras.lines) {
        let last = first;
        while (last + 1 < lines.length && last + 1 < ras.lines && (lines[last + 1] === at || lines[last + 1] === 0)) last++;
        while (last > first && lines[last] === 0) last--;
        const from = ras.line(first + 1);
        const to = ras.line(last + 1);
        const p = procedureAt(doc.toString(), at - 1);
        // (Scrolled to the function it is in, if it fits.)
        let top = first + 1;
        if (p) {
            const head = lines.findIndex((l) => l === p.line + 1);
            if (head >= 0 && first - head < 12) top = head + 1;
        }
        vbaView.dispatch({ selection: { anchor: from.from, head: to.to }, effects: EditorView.scrollIntoView(ras.line(Math.max(1, top)).from, { y: "start", yMargin: 20 }) });
        return;
    }
    const p = procedureAt(doc.toString(), at - 1);
    if (!p) return;
    const name = p.name.replace(/[$]/g, "");
    const re = new RegExp(`\\b(?:function|get|set)\\s+${name}\\b`, "i");
    for (let i = 1; i <= ras.lines; i++) {
        const l = ras.line(i);
        if (!re.test(l.text)) continue;
        // (Its doc comment above it, if any.)
        let top = i;
        while (top > 1 && /^\s*(\/\/|\/\*|\*|@)/.test(ras.line(top - 1).text)) top--;
        vbaView.dispatch({ selection: { anchor: l.from, head: l.to }, effects: EditorView.scrollIntoView(ras.line(top).from, { y: "start" }) });
        return;
    }
}

// ---------------------------------------------------------------------------- the VBA project

const MODE = "ras-web:vbe-mode";

function savedMode(): "vba" | "ras" | null {
    try {
        const m = localStorage.getItem(MODE);
        return m === "vba" || m === "ras" ? m : null;
    } catch {
        return null;
    }
}

/** The project shown as the VBA project, or as the RAS sources it converts to. */
function setMode(to: "vba" | "ras") {
    if (!vbaProject) to = "ras";
    if (mode === to) return;
    mode = to;
    try {
        localStorage.setItem(MODE, to);
    } catch {
        // Not kept.
    }
    renderMode();
    noteOfMode();
    setState(state);
    // (The file open stays open: the tree shows the other side.)
    if (!active) showEmpty();
    renderFiles();
}

function renderMode() {
    const box = $("explorer-mode");
    box.hidden = !vbaProject;
    for (const b of box.querySelectorAll<HTMLButtonElement>("button")) b.setAttribute("aria-pressed", String(b.dataset.mode === mode));
    $("explorer").classList.toggle("vba-mode", mode === "vba");
}

/** The bar under the title: why the sources cannot be edited, or what is done to the VBA edited. */
function noteOfMode() {
    if (mode === "vba" && connected)
        note(t("VBA のプロジェクトです。編集すると RAS に変換し直し（下の［RAS］）、それでマクロが動きます。保存すると、編集した VBA をブックに書き込みます。", "The VBA project. Edited, it is converted to RAS again (RAS below), which the macros run. Saved, the VBA edited is written into the workbook."));
    else note(readOnly);
}

/** The conversion of the VBA to RAS taken in: what it tells, on the lines it is about. */
function setConversion(c: VbaConversion | null) {
    conversion = c;
    const out: Diag[] = [];
    const diag = (path: string | null, line: number, severity: Diag["severity"], message: string): Diag => ({ path, line, col: 0, endLine: line, endCol: 1000, severity, code: "", message });
    if (c?.error) out.push(diag(null, 0, "error", t(`VBA を変換できません: ${c.error}`, `The VBA cannot be converted: ${c.error}`)));
    for (const m of c?.modules ?? []) {
        const f = vbaFiles.find((x) => vbaName(x.path).toLowerCase() === m.name.toLowerCase());
        const lines = f?.text.split("\n") ?? [];
        const declared = (name: string) => {
            const i = lines.findIndex((l) => {
                const p = procedureAt(l, 0);
                return p?.name.toLowerCase() === name.toLowerCase();
            });
            return Math.max(i, 0);
        };
        for (const name of m.kept) out.push(diag(f?.path ?? m.path, declared(name), "warning", t(`${name} は RAS に変換できないため、ここでは動きません（呼び出すとエラーになります）`, `${name} cannot be converted to RAS and does not run here (calling it raises an error)`)));
        for (const p of m.partial) {
            const from = declared(p.procedure);
            for (const stub of p.stubs) {
                const want = stub.source.trim().toLowerCase();
                // (The line the conversion tells, else the line of the same text.)
                const mapped = m.lines?.[stub.line - 1] ?? 0;
                const at = mapped > 0 ? mapped - 1 : lines.findIndex((l, i) => i >= from && l.trim().toLowerCase() === want);
                const msg = stub.raises ? t(`\`${stub.source.trim()}\` は動きません（ここでエラーになります）: ${stub.reason}`, `\`${stub.source.trim()}\` cannot run (it raises an error there): ${stub.reason}`) : stub.reason;
                out.push(diag(f?.path ?? m.path, at < 0 ? from : at, "warning", msg));
            }
        }
        for (const n of m.notes) {
            const vba = vbaPlace(m.path, n.line);
            out.push(vba ? diag(vba.path, vba.line - 1, "info", n.message) : diag(m.path, Math.max(n.line - 1, 0), "info", n.message));
        }
    }
    for (const e of c?.errors ?? []) {
        const m = /^([^:\s]+\.ras):(\d+):\s*(.*)$/.exec(e);
        // (On the line of the VBA it was converted from.)
        const vba = m ? vbaPlace(m[1], Number(m[2])) : null;
        out.push(vba ? diag(vba.path, vba.line - 1, "error", m![3]) : m ? diag(m[1], Number(m[2]) - 1, "error", m[3]) : diag(null, 0, "error", e));
    }
    for (const sk of c?.skipped ?? []) out.push(diag(null, 0, "info", sk));
    conversionDiags = out;
}

// ---------------------------------------------------------------------------- running

/** The function the cursor is in (the last entry point that starts above it), as `Module.name`. */
function entryAtCursor(): string | null {
    if (!compiled || $("editor").hidden) return null;
    const line = editor.state.doc.lineAt(editor.state.selection.main.head).number - 1;
    if (isVba(active)) {
        // (The procedure of the VBA at the cursor, as the RAS it was converted to has it.)
        const p = procedureAt(editor.state.doc.toString(), line);
        const path = convertedPath();
        if (!p || !path) return null;
        return compiled.runTargets.find((r) => r.path === path && r.name.slice(r.name.lastIndexOf(".") + 1).toLowerCase() === p.name.toLowerCase())?.name ?? null;
    }
    const here = compiled.runTargets.filter((r) => r.path === active && r.line <= line).sort((a, b) => b.line - a.line);
    return here[0]?.name ?? null;
}

/** F5: the function at the cursor run, else one chosen; `debug`: the debug run (the browser's developer tools). */
async function runHere(choose = false, debug = false) {
    if (!connected) return;
    runCompile();
    if (compiled?.diagnostics.some((d) => d.severity === "error")) {
        showBottom("problems");
        return toast(t("エラーがあるため実行できません。［問題］のエラーを直してください", "Cannot run because of errors. Fix the errors in Problems"));
    }
    let entry = choose ? null : entryAtCursor();
    if (!entry) {
        const list = compiled?.runTargets ?? [];
        if (!list.length) return toast(mode === "vba" && !conversion ? t("VBA を RAS に変換できていません。［問題］を確かめてください", "The VBA is not converted to RAS. See Problems") : t("実行できる関数がありません（引数のない export function がマクロになります）", "There are no functions to run (an export function without arguments is a macro)"));
        const i = await pick(t("マクロ", "Macros"), list.map((r) => ({ label: r.name, description: r.path })));
        if (i === undefined) return;
        entry = list[i].name;
    }
    flush();
    if (debug)
        toast(
            mode === "vba"
                ? t("ブラウザーの開発者ツール（F12）が開いていれば、プロシージャの最初の行で一時停止します（ソースの VBAProject/ に VBA が出ます）", "With the browser's developer tools (F12) open, it pauses at the first line of the procedure (the VBA is under VBAProject/ in Sources)")
                : t("ブラウザーの開発者ツール（F12）が開いていれば、関数の最初の行で一時停止します", "With the browser's developer tools (F12) open, it pauses at the first line of the function"),
        );
    post({ type: "run", book, entry, debug });
}

function restartMacros() {
    if (!connected) return;
    flush();
    post({ type: "apply", book });
}

// ---------------------------------------------------------------------------- the page

let toastTimer = 0;
function toast(text: string) {
    const box = $("toast");
    box.textContent = text;
    box.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = window.setTimeout(() => (box.hidden = true), 4000);
}

/** The border between the editor and the panel under it. */
function setUpSplitter() {
    const panes = document.querySelector<HTMLElement>(".vbe-panes")!;
    const splitter = $("vbe-splitter");
    const KEY = "ras-web:vbe-bottom";
    const apply = (px: number, keep: boolean) => {
        const v = Math.round(Math.min(Math.max(px, 60), Math.max(60, panes.clientHeight - 120)));
        panes.style.setProperty("--bottom", `${v}px`);
        if (keep) {
            try {
                localStorage.setItem(KEY, String(v));
            } catch {
                // Not kept.
            }
        }
    };
    let saved = NaN;
    try {
        saved = parseFloat(localStorage.getItem(KEY) || "");
    } catch {
        // The default.
    }
    if (Number.isFinite(saved)) apply(saved, false);
    const current = () => parseFloat(panes.style.getPropertyValue("--bottom")) || 180;
    splitter.addEventListener("pointerdown", (e) => {
        if (e.button !== 0) return;
        e.preventDefault();
        splitter.setPointerCapture(e.pointerId);
        document.body.classList.add("splitting", "splitting-rows");
        const rect = panes.getBoundingClientRect();
        const move = (ev: PointerEvent) => apply(rect.bottom - ev.clientY, false);
        const up = () => {
            splitter.removeEventListener("pointermove", move);
            splitter.removeEventListener("pointerup", up);
            splitter.removeEventListener("pointercancel", up);
            document.body.classList.remove("splitting", "splitting-rows");
            apply(current(), true);
        };
        splitter.addEventListener("pointermove", move);
        splitter.addEventListener("pointerup", up);
        splitter.addEventListener("pointercancel", up);
    });
    splitter.addEventListener("keydown", (e) => {
        if (e.key === "ArrowUp") apply(current() + 20, true);
        else if (e.key === "ArrowDown") apply(current() - 20, true);
        else return;
        e.preventDefault();
    });
}

/** The border between the project (the explorer) and the code: dragged, or moved with the arrow keys. */
function setUpExplorerSplitter() {
    const explorerPane = $("explorer");
    const splitter = $("explorer-splitter");
    const KEY = "ras-web:vbe-explorer";
    const DEFAULT = 220;
    const apply = (px: number, keep: boolean) => {
        const v = Math.round(Math.min(Math.max(px, 120), Math.max(120, window.innerWidth - 200)));
        document.body.style.setProperty("--explorer-width", `${v}px`);
        if (keep) {
            try {
                localStorage.setItem(KEY, String(v));
            } catch {
                // Not kept.
            }
        }
    };
    let saved = NaN;
    try {
        saved = parseFloat(localStorage.getItem(KEY) || "");
    } catch {
        // The default.
    }
    if (Number.isFinite(saved)) apply(saved, false);
    const current = () => explorerPane.getBoundingClientRect().width;
    splitter.addEventListener("pointerdown", (e) => {
        if (e.button !== 0) return;
        e.preventDefault();
        splitter.setPointerCapture(e.pointerId);
        document.body.classList.add("splitting");
        const left = explorerPane.getBoundingClientRect().left;
        const move = (ev: PointerEvent) => apply(ev.clientX - left, false);
        const up = () => {
            splitter.removeEventListener("pointermove", move);
            splitter.removeEventListener("pointerup", up);
            splitter.removeEventListener("pointercancel", up);
            document.body.classList.remove("splitting");
            apply(current(), true);
        };
        splitter.addEventListener("pointermove", move);
        splitter.addEventListener("pointerup", up);
        splitter.addEventListener("pointercancel", up);
    });
    splitter.addEventListener("dblclick", () => apply(DEFAULT, true));
    splitter.addEventListener("keydown", (e) => {
        const step = e.shiftKey ? 60 : 20;
        if (e.key === "ArrowLeft") apply(current() - step, true);
        else if (e.key === "ArrowRight") apply(current() + step, true);
        else return;
        e.preventDefault();
    });
    window.addEventListener("resize", () => apply(current(), false));
}

const designerHooks: DesignerHooks = {
    text: (path) => files.find((f) => f.path === path)?.text,
    write(path, text) {
        if (readOnly !== null || !connected) return;
        const f = files.find((x) => x.path === path);
        if (f) f.text = text;
        else files.push({ path, text });
        states.delete(path);
        if (active === path && !$("editor").hidden) {
            active = "";
            openFile(path);
        }
        renderFiles();
        edited();
    },
    openText(path, at) {
        formsAsText.add(path);
        active = "";
        openFile(path, at);
    },
    openCode(path, line) {
        if (active === path) states.delete(path);
        active = "";
        const text = designerHooks.text(path) ?? "";
        openFile(path, { line, col: text.split("\n")[line]?.length ?? 0 });
    },
    pick,
    // (The sources converted from VBA: the form is shown in the designer, not edited.)
    readOnly: () => readOnly !== null,
};

async function main() {
    translatePage();
    document.title = t("RAS エディター", "RAS Editor");
    const response = fetch(versioned("ras_wasm_bg.wasm"));
    const module = await (WebAssembly.compileStreaming ? WebAssembly.compileStreaming(response) : response.then((r) => r.arrayBuffer()).then((b) => WebAssembly.compile(b)));
    await init({ module_or_path: module });
    setLanguage(lang);
    editor = new EditorView({ parent: $("editor") });
    vbaView = new EditorView({
        parent: $("vba"),
        state: EditorState.create({ doc: "", extensions: [common, bottomLanguage.of(vbaHighlighting()), EditorState.readOnly.of(true), EditorView.editable.of(false)] }),
    });
    explorer = new Explorer($("tree"), {
        files: () => (mode === "vba" ? vbaFiles : files).map((f) => f.path),
        active: () => active,
        errors: errorCounts,
        open: (path) => openFile(path),
        create: createFile,
        moduleName: (folder) => {
            for (let i = 1; ; i++) {
                const stem = `module${i}`;
                if (moduleNameError(`${folder}/${stem}.ras`) === undefined) return stem;
            }
        },
        rename: renameFile,
        remove: removeFile,
        fixed: (path) =>
            isVba(path)
                ? { rename: t("VBA のモジュールの名前は変えられません", "VBA modules cannot be renamed here"), remove: t("VBA のモジュールは削除できません", "VBA modules cannot be deleted here") }
                : readOnly !== null
                ? { rename: readOnly, remove: readOnly }
                : path === "ras.toml"
                  ? { rename: t("ras.toml はプロジェクトの設定のため、名前の変更や削除はできません", "ras.toml is the project settings: it cannot be renamed or deleted"), remove: t("ras.toml はプロジェクトの設定のため、名前の変更や削除はできません", "ras.toml is the project settings: it cannot be renamed or deleted") }
                  : path.startsWith("forms/")
                    ? { rename: t("フォームのファイルの名前は変えられません", "A form's files cannot be renamed") }
                    : {},
        message: toast,
        title: (path) => (isVba(path) ? vbaName(path) : undefined),
        menu: (path) => {
            if (!isVba(path)) return [];
            const name = vbaName(path).toLowerCase();
            const ras = conversion?.modules?.find((m) => m.name.toLowerCase() === name)?.path;
            const form = path.endsWith(".frm") ? files.find((f) => f.path.toLowerCase() === `forms/${name}.form.json`)?.path : undefined;
            return [
                ...(form ? [{ label: t("オブジェクトの表示（デザイナー）", "View Object (Designer)"), icon: "window", run: () => openFile(form) }] : []),
                ...(ras && fileOf(ras) ? [{ label: t("変換した RAS を開く", "Open the RAS Converted"), icon: "file-code", run: () => openFile(ras) }] : []),
            ];
        },
    });
    for (const b of $("explorer-mode").querySelectorAll<HTMLButtonElement>("button")) b.onclick = () => setMode(b.dataset.mode as "vba" | "ras");
    for (const i of document.querySelectorAll<HTMLElement>(".ras-icon[data-icon]")) i.innerHTML = rasIcons[i.dataset.icon!]?.(`ras-icon-${i.dataset.icon}`) ?? "";
    $("explorer-new-module").onclick = () => !cannotEdit() && explorer.newModule();
    $("explorer-new-file").onclick = () => !cannotEdit() && explorer.newFile();
    $("explorer-new-form").onclick = () => !cannotEdit() && explorer.newFile("forms");
    $("explorer-collapse").onclick = () => explorer.collapseAll();
    designer = new FormDesigner($<HTMLIFrameElement>("designer"), designerHooks);
    setUpSplitter();
    setUpExplorerSplitter();
    for (const tab of document.querySelectorAll<HTMLButtonElement>(".vbe-bottom [role=tab]")) tab.onclick = () => showBottom(tab.dataset.tab!);
    $("immediate-clear").onclick = () => ($("immediate").textContent = "");
    $("vba-module").onchange = () => {
        const v = compiled?.vba.find((x) => x.fileName === $<HTMLSelectElement>("vba-module").value);
        if (v) vbaView.dispatch({ changes: { from: 0, to: vbaView.state.doc.length, insert: v.text } });
    };
    $("vbe-run").onclick = () => void runHere();
    $("vbe-run-more").onclick = () => {
        const b = $("vbe-run-more");
        const r = b.getBoundingClientRect();
        b.setAttribute("aria-expanded", "true");
        const items: MenuItem[] = [
            { label: t("カーソルのある関数を実行", "Run the Function at the Cursor"), icon: "play", key: "F5", run: () => void runHere() },
            { label: t("実行するマクロを選ぶ…", "Choose a Macro to Run…"), icon: "list-selection", run: () => void runHere(true) },
            { label: t("デバッグ実行（開発者ツール）", "Debug Run (Developer Tools)"), icon: "debug-alt", key: "F8", run: () => void runHere(false, true) },
            { label: t("ブックの［マクロ］…", "The Workbook's Macros…"), icon: "list-flat", key: "Alt+F8", run: () => post({ type: "macros" }) },
        ];
        showMenu(r.left, r.bottom + 2, [...items, "-", { label: t("マクロを再起動", "Restart Macros"), icon: "debug-restart", key: `${MOD}Shift+F5`, run: restartMacros }], { closed: () => b.setAttribute("aria-expanded", "false") });
    };
    $("vbe-apply").onclick = restartMacros;
    $("vbe-save").onclick = () => {
        flush();
        post({ type: "save", as: false });
    };
    $("vbe-layout").onclick = () => {
        flush();
        if (active && !$("editor").hidden) states.set(active, editor.state);
        post({ type: "layout", to: layout === "side" ? "window" : "side", view: { tabs: openTabs, active } satisfies VbeView });
    };
    $("vbe-close").onclick = () => {
        flush();
        post({ type: "close" });
    };
    $("vbe-workbook").onclick = () => post({ type: "workbook" });
    document.addEventListener(
        "keydown",
        (e) => {
            const mod = e.ctrlKey || e.metaKey;
            const key = e.key.toLowerCase();
            if (e.key === "F5" && !e.altKey) {
                e.preventDefault();
                if (mod && e.shiftKey) restartMacros();
                else if (!mod) void runHere();
            } else if (e.key === "F8" && !e.altKey && !mod && !e.shiftKey) {
                // (As the VBE's F8 steps into the macro: the debug run.)
                e.preventDefault();
                void runHere(false, true);
            } else if (e.key === "F11" && e.altKey) {
                e.preventDefault();
                post({ type: "workbook" });
            } else if (e.key === "F8" && e.altKey && !mod) {
                e.preventDefault();
                post({ type: "macros" });
            } else if (mod && !e.altKey && key === "s") {
                e.preventDefault();
                flush();
                post({ type: "save", as: e.shiftKey });
            } else if (e.key === "Escape") {
                closeMenu();
            }
        },
        true,
    );
    window.addEventListener("message", (e) => {
        if (e.origin !== location.origin) return;
        const m = e.data && (e.data as { rasVbe?: unknown }).rasVbe;
        // (What a page posts as it is left comes without its window: only that it is gone.)
        if (!e.source && m && (m as { type?: unknown }).type === "bye") return gone();
        if (!e.source || e.source !== host()) return;
        if (m && typeof m === "object") received(m as ToVbe);
    });
    // Edits not sent yet go before the editor is left (closed, reloaded, or its layout switched).
    window.addEventListener("pagehide", flush);
    showBottom("problems");
    showEmpty();
    setState(state);
    renderLayout();
    if (!host()) {
        gone();
        note(t("このページは、RAS on web のブックのページ（［表示］>［コード］、Alt+F11）から開きます。", "This page is opened from a workbook's page of RAS on web (View > Code, Alt+F11)."));
        return;
    }
    post({ type: "ready" });
    // A tab of its own: told when the page of the workbook is gone (it may not say so).
    if (window.parent === window) {
        setInterval(() => {
            if (!host() && connected) gone();
            else if (waiting && host()) post({ type: "ready" });
        }, 1500);
    }
}

main().catch((e) => {
    document.body.innerHTML = "";
    const p = el("pre", undefined, `${t("エディターを起動できませんでした。", "Could not start the editor.")}\n\n${(e && e.stack) || e}`);
    p.style.padding = "16px";
    document.body.append(p);
});
