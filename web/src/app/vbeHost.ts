// The code editor of RAS on web's page (as Excel's VBE, Alt+F11): app/editor.html (`vbe.ts`),
// shown beside the workbook (a pane of the page, left of the workbook as the playground's source
// is) or in a tab of its own, which the user switches between (the choice is kept). The page
// keeps the sources; the editor sends them back as they are edited (`vbeProtocol.ts`).

import { t, withLang } from "../i18n";
import { $ } from "../ui";
import type { FromVbe, ToVbe, VbaConversion, VbeFile, VbeLayout, VbeState, VbeView } from "./vbeProtocol";

/** What the editor asks of the page. */
export interface VbeHooks {
    /** The workbook open, as the editor loads it. */
    load(): Omit<Extract<ToVbe, { type: "load" }>, "type" | "layout" | "view">;
    state(): VbeState;
    edit(book: number, files: VbeFile[]): void;
    /** The VBA edited (the code of its components, by name). */
    vba(book: number, modules: Record<string, string>): void;
    run(book: number, entry: string, debug: boolean): void;
    macros(): void;
    apply(book: number): void;
    save(as: boolean): void;
    /** The workbook's page given the focus (Alt+F11 in the editor). */
    focusWorkbook(): void;
    message(text: string): void;
    /** The editor shown or hidden: the page tells it (the title bar's button). */
    shown(on: boolean): void;
}

const LAYOUT = "ras-web:vbe-layout";
const WIDTH = "ras-web:vbe-width";

export class VbeHost {
    private layoutChosen: VbeLayout = "side";
    /** The tab of its own (layout "window"), while it is open. */
    private win: Window | null = null;
    private watch = 0;
    /** The tabs to open in the editor that is loading (from the one before a switch of the layout). */
    private view: VbeView | null = null;
    /** The name of this page's editor tab (another page of RAS on web has its own). */
    private readonly name = `ras-vbe-${Math.random().toString(36).slice(2)}`;

    constructor(private readonly hooks: VbeHooks) {
        try {
            if (localStorage.getItem(LAYOUT) === "window") this.layoutChosen = "window";
        } catch {
            // The pane.
        }
        this.setUpSplitter();
        // (The tab of its own is left without its workbook.)
        window.addEventListener("pagehide", () => this.send({ type: "bye" }));
    }

    get layout(): VbeLayout {
        return this.layoutChosen;
    }

    /** Whether the editor is shown (the pane, or its tab open). */
    get shown(): boolean {
        return !$("vbe-pane").hidden || (this.win !== null && !this.win.closed);
    }

    private frame(): HTMLIFrameElement {
        return $<HTMLIFrameElement>("vbe-frame");
    }

    /** The editor's window. */
    private target(): Window | null {
        if (!$("vbe-pane").hidden) return this.frame().contentWindow;
        return this.win && !this.win.closed ? this.win : null;
    }

    private url(): string {
        return withLang(new URL("app/editor.html", document.baseURI).href);
    }

    /** Shows the editor (in the layout chosen last, or `layout`), or brings it to the front. */
    open(layout: VbeLayout = this.layoutChosen, view: VbeView | null = null) {
        if (layout !== this.layoutChosen) {
            this.layoutChosen = layout;
            try {
                localStorage.setItem(LAYOUT, layout);
            } catch {
                // Not kept.
            }
        }
        this.view = view;
        if (layout === "side") {
            this.closeWindow();
            const pane = $("vbe-pane");
            if (!pane.hidden) {
                if (view) this.reload();
                this.frame().focus();
                return;
            }
            pane.hidden = false;
            $("vbe-splitter").hidden = false;
            document.body.classList.add("vbe-side");
            const frame = this.frame();
            if (!frame.src || frame.src === "about:blank") frame.src = this.url();
            else this.reload();
            frame.focus();
        } else {
            this.hidePane();
            if (this.win && !this.win.closed) {
                if (view) this.reload();
                this.win.focus();
            } else {
                const w = window.open(this.url(), this.name);
                if (!w) {
                    this.hooks.message(t("エディターのタブを開けませんでした（ポップアップがブロックされました）。ページの中に表示します。", "Could not open the editor's tab (the pop-up was blocked). It is shown in the page."));
                    this.open("side", view);
                    return;
                }
                this.win = w;
                clearInterval(this.watch);
                this.watch = window.setInterval(() => {
                    if (this.win && this.win.closed) {
                        this.win = null;
                        clearInterval(this.watch);
                        this.hooks.shown(this.shown);
                    }
                }, 1000);
            }
        }
        this.hooks.shown(true);
    }

    /** Hides the editor (the pane), or closes its tab. */
    close() {
        this.hidePane();
        this.closeWindow();
        this.hooks.shown(false);
    }

    toggle() {
        if (this.shown) {
            // (A tab of its own is brought to the front, as Alt+F11 goes to the VBE.)
            if (this.win && !this.win.closed && $("vbe-pane").hidden) this.win.focus();
            else this.close();
        } else this.open();
    }

    private hidePane() {
        const pane = $("vbe-pane");
        if (pane.hidden) return;
        pane.hidden = true;
        $("vbe-splitter").hidden = true;
        document.body.classList.remove("vbe-side");
        // (The editor goes: the next one loads the sources as they are then.)
        this.frame().src = "about:blank";
    }

    private closeWindow() {
        if (this.win && !this.win.closed) this.win.close();
        this.win = null;
        clearInterval(this.watch);
    }

    send(m: ToVbe) {
        this.target()?.postMessage({ rasVbe: m }, location.origin);
    }

    /** The workbook open sent to the editor again (another workbook opened, its sources converted…). */
    reload() {
        if (!this.target()) return;
        this.send({ type: "load", ...this.hooks.load(), layout: this.layoutChosen, view: this.view });
        this.view = null;
    }

    /** The VBA of the workbook `b` converted again (`files`: what it became). */
    converted(b: { id: number; web: { files?: ({ path: string; text: string } | { path: string; bytes: number[] })[] } }, conversion: VbaConversion & { files?: unknown; messages?: unknown }) {
        const files = (b.web.files ?? []).filter((f): f is VbeFile => "text" in f).map((f) => ({ path: f.path, text: f.text }));
        const { error, modules, skipped, errors } = conversion;
        this.send({ type: "converted", book: b.id, files, conversion: { error, modules, skipped, errors } });
    }

    /** The macros' state told to the editor. */
    state() {
        this.send({ type: "state", state: this.hooks.state() });
    }

    print(text: string, stream: "stdout" | "stderr") {
        this.send({ type: "print", text, stream });
    }

    /**
     * A message of the editor (true), else not the editor's. An editor tab that this page did not
     * open itself is taken too when it is of this page's window (the page was reloaded).
     */
    handle(e: MessageEvent): boolean {
        const m = e.data && (e.data as { rasVbe?: unknown }).rasVbe;
        if (!m || typeof m !== "object" || e.origin !== location.origin || !e.source) return false;
        const source = e.source as Window;
        const ours = source === this.frame().contentWindow || source === this.win;
        if (!ours) {
            let opened = false;
            try {
                opened = source.opener === window;
            } catch {
                opened = false;
            }
            if (!opened) return false;
            this.hidePane();
            this.win = source;
            this.layoutChosen = "window";
            this.hooks.shown(true);
        }
        this.received(m as FromVbe);
        return true;
    }

    private received(m: FromVbe) {
        switch (m.type) {
            case "ready":
                this.reload();
                return;
            case "edit":
                this.hooks.edit(m.book, m.files);
                return;
            case "vba":
                this.hooks.vba(m.book, m.modules);
                return;
            case "run":
                this.hooks.run(m.book, m.entry, m.debug === true);
                return;
            case "macros":
                this.hooks.macros();
                return;
            case "apply":
                this.hooks.apply(m.book);
                return;
            case "save":
                this.hooks.save(m.as);
                return;
            case "layout":
                this.open(m.to, m.view);
                return;
            case "close":
                this.close();
                return;
            case "workbook":
                if (this.win && $("vbe-pane").hidden) window.focus();
                this.hooks.focusWorkbook();
                return;
        }
    }

    /** The border between the editor's pane and the workbook: dragged, or moved with the arrow keys. */
    private setUpSplitter() {
        const splitter = $("vbe-splitter");
        const pane = $("vbe-pane");
        const apply = (px: number, keep: boolean) => {
            const w = Math.round(Math.min(Math.max(px, 280), Math.max(280, window.innerWidth - 320)));
            document.body.style.setProperty("--vbe-width", `${w}px`);
            if (keep) {
                try {
                    localStorage.setItem(WIDTH, String(w));
                } catch {
                    // Not kept.
                }
            }
        };
        let saved = NaN;
        try {
            saved = parseFloat(localStorage.getItem(WIDTH) || "");
        } catch {
            // Half the page.
        }
        if (Number.isFinite(saved)) apply(saved, false);
        const current = () => pane.getBoundingClientRect().width;
        splitter.addEventListener("pointerdown", (e) => {
            if (e.button !== 0) return;
            e.preventDefault();
            splitter.setPointerCapture(e.pointerId);
            document.body.classList.add("splitting");
            const left = pane.getBoundingClientRect().left;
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
        splitter.addEventListener("dblclick", () => apply(window.innerWidth / 2, true));
        splitter.addEventListener("keydown", (e) => {
            const step = e.shiftKey ? 100 : 20;
            if (e.key === "ArrowLeft") apply(current() - step, true);
            else if (e.key === "ArrowRight") apply(current() + step, true);
            else return;
            e.preventDefault();
        });
        window.addEventListener("resize", () => {
            if (!pane.hidden) apply(current(), false);
        });
    }
}
