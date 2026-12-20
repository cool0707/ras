// The user forms of a run in the playground (spec §14.10.7): the page is the host that draws
// them, as the VS Code extension's FormHost (editors/vscode/src/formRunner/host.ts) is. The run
// (in the worker) posts the state of each form; each form is drawn by the extension's form
// panel (webview/formRunner) in a frame of its own over the page, and what the user does there
// is handed back to the run, which waits for it on a shared buffer.

import { applyUpdate, initialState, px } from "../../editors/vscode/src/formRunner/protocol";
import type { FormState, PanelMessage, RuntimeMessage, UserAction } from "../../editors/vscode/src/formRunner/protocol";
import { versioned } from "./versioned";
import { contentLanguage, lang, t, withLang } from "./i18n";

interface Panel {
    frame: HTMLIFrameElement;
    box: HTMLElement;
    state: FormState;
    ready: boolean;
    pending: PanelMessage[];
    /** Where the user moved it from where the page puts it (pixels). */
    at: { x: number; y: number };
    /** Where it was when the user began to move it by its title bar. */
    from: { x: number; y: number } | null;
}

export class FormPanels {
    private readonly panels = new Map<number, Panel>();
    /** What the user did, not yet taken by the run. */
    private readonly queue: (UserAction & { id: number })[] = [];
    private waiting = false;
    private readonly layer: HTMLElement;

    /**
     * `answer` hands the run what the user did (it is waiting for it); `rasToml`: the project's
     * ras.toml (its code page is the forms' content language).
     */
    constructor(
        private readonly answer: (action: unknown) => void,
        private readonly rasToml: () => string | undefined = () => undefined,
    ) {
        this.layer = document.createElement("div");
        this.layer.className = "form-layer";
        this.layer.hidden = true;
        document.body.append(this.layer);
        window.addEventListener("message", (e) => {
            const panel = [...this.panels.entries()].find(([, p]) => p.frame.contentWindow === e.source);
            if (!panel) return;
            const m = e.data && (e.data as { rasFrame?: { type?: string; action?: UserAction; phase?: string; dx?: number; dy?: number } }).rasFrame;
            if (!m) return;
            const [id, p] = panel;
            if (m.type === "drag") {
                this.drag(p, m.phase, m.dx, m.dy);
            } else if (m.type === "ready") {
                p.ready = true;
                for (const x of p.pending) p.frame.contentWindow?.postMessage(x, "*");
                p.pending = [];
            } else if (m.type === "action" && m.action) {
                this.queue.push({ ...m.action, id });
                this.flush();
            }
        });
    }

    /** How many forms are shown. */
    get shown(): number {
        return this.panels.size;
    }

    /** A message of the run (`show`, `update`, ...). */
    receive(msg: RuntimeMessage): void {
        switch (msg.t) {
            case "show": {
                const p = this.panels.get(msg.id);
                if (p) {
                    p.state = initialState(msg);
                    this.post(p, { type: "state", state: p.state });
                    this.layout(p);
                } else this.open(msg.id, initialState(msg));
                break;
            }
            case "update": {
                const p = this.panels.get(msg.id);
                if (!p) break;
                p.state = applyUpdate(p.state, msg);
                this.post(p, { type: "state", state: p.state, focus: msg.focus });
                this.layout(p);
                break;
            }
            case "hide":
            case "unload":
                this.close(msg.id);
                break;
            case "error": {
                const p = this.panels.get(msg.id);
                if (p) this.post(p, { type: "error", message: msg.message });
                break;
            }
            case "blocked": {
                const p = this.panels.get(msg.id);
                if (p) this.post(p, { type: "blocked" });
                break;
            }
        }
    }

    /** The run waits for what the user does next. */
    wait(): void {
        this.waiting = true;
        this.flush();
    }

    /** The run asks what the user has done, without waiting (null: nothing). */
    poll(): void {
        this.answer(this.queue.shift() ?? null);
    }

    /** The run has ended: its forms are gone. */
    end(): void {
        for (const id of [...this.panels.keys()]) this.close(id);
        this.queue.length = 0;
        this.waiting = false;
    }

    private flush(): void {
        if (!this.waiting || !this.queue.length) return;
        this.waiting = false;
        this.answer(this.queue.shift());
    }

    private post(p: Panel, message: PanelMessage): void {
        if (p.ready) p.frame.contentWindow?.postMessage(message, "*");
        else if (message.type === "state") p.pending = [...p.pending.filter((m) => m.type !== "state"), message];
        else p.pending.push(message);
    }

    private open(id: number, state: FormState): void {
        const box = document.createElement("div");
        box.className = "form-box";
        const frame = document.createElement("iframe");
        frame.title = t(`フォーム ${state.name}`, `Form ${state.name}`);
        frame.src = withLang(versioned("runner.html"));
        box.append(frame);
        // Forms shown later are on top of the earlier ones, a little to the lower right.
        const n = this.panels.size;
        this.layer.append(box);
        this.layer.hidden = false;
        // The languages first: the frame's texts (display) and the defaults of the form (content).
        const language: PanelMessage = { type: "language", language: lang, contentLanguage: contentLanguage(this.rasToml()) };
        const p: Panel = { frame, box, state, ready: false, pending: [language, { type: "state", state }], at: { x: n * 24, y: n * 24 }, from: null };
        this.place(p);
        this.panels.set(id, p);
        this.layout(p);
    }

    /**
     * The user moves the form by its title bar (runner.html tells how far the pointer went):
     * the frame follows, its title bar kept on the page so that it can be moved back.
     */
    private drag(p: Panel, phase: string | undefined, dx: number | undefined, dy: number | undefined): void {
        if (phase === "start") {
            p.from = { ...p.at };
        } else if (phase === "move" && p.from && typeof dx === "number" && typeof dy === "number") {
            p.at = { x: p.from.x + dx, y: p.from.y + dy };
            this.place(p);
        } else if (phase === "end") {
            p.from = null;
        }
    }

    /** The frame where the user put it (`at`), its title bar kept within the page. */
    private place(p: Panel): void {
        p.box.style.transform = `translate(${p.at.x}px, ${p.at.y}px)`;
        const r = p.box.getBoundingClientRect();
        if (!r.width) return;
        const keep = 48;
        let x = p.at.x;
        let y = p.at.y;
        if (r.right < keep) x += keep - r.right;
        if (r.left > window.innerWidth - keep) x -= r.left - (window.innerWidth - keep);
        if (r.top < 0) y -= r.top;
        if (r.top > window.innerHeight - 32) y -= r.top - (window.innerHeight - 32);
        if (x !== p.at.x || y !== p.at.y) {
            p.at = { x, y };
            p.box.style.transform = `translate(${x}px, ${y}px)`;
        }
    }

    /** The frame is the form's window: its size (points) with the border and the title bar. */
    private layout(p: Panel): void {
        const w = parseFloat(px(p.state.form.Width)) || 300;
        const h = parseFloat(px(p.state.form.Height)) || 200;
        p.frame.style.width = `${Math.ceil(w) + 2}px`;
        p.frame.style.height = `${Math.ceil(h) + 32}px`;
        this.layer.classList.toggle("modal", [...this.panels.values()].some((x) => x.state.modal));
    }

    private close(id: number): void {
        const p = this.panels.get(id);
        if (!p) return;
        p.box.remove();
        this.panels.delete(id);
        if (!this.panels.size) this.layer.hidden = true;
        else this.layer.classList.toggle("modal", [...this.panels.values()].some((x) => x.state.modal));
    }
}
