// The UserForm Designer of the playground: the VS Code extension's Designer (its webview,
// editors/vscode/webview/userFormDesigner) in a frame of the page, over a form's
// forms/<Name>.form.json held in memory. What the extension's provider (src/userForm/vscode/provider.ts)
// does with VS Code's documents is done here with the playground's files: every edit of the
// Designer becomes new text of the file, and its events become handlers of forms/<Name>.ras.

import { DesignerClipboard } from "../../editors/vscode/src/userForm/designerClipboard";
import { DesignerSession } from "../../editors/vscode/src/userForm/designerHost";
import type { TextRange } from "../../editors/vscode/src/userForm/designerHost";
import { bodyIndent, findHandler, handlerText } from "../../editors/vscode/src/userForm/events";
import type { EventDescriptor } from "../../editors/vscode/src/userForm/events";
import { formNameOfPath } from "../../editors/vscode/src/userForm/formFiles";
import { versioned } from "./versioned";
import { contentLanguage, withLang } from "./i18n";

/** What the Designer needs from the page. */
export interface DesignerHooks {
    /** The text of a file of the project (undefined: there is none). */
    text(path: string): string | undefined;
    /** Writes a file of the project (made when there is none). */
    write(path: string, text: string): void;
    /** Shows the form's JSON in the text editor, `at` (to `end`) selected. */
    openText(path: string, at?: { line: number; col: number; end?: { line: number; col: number } }): void;
    /** Opens a file of the project at a line (0-based), the cursor at its end. */
    openCode(path: string, line: number): void;
    /** Asks for one of the items (its index), or undefined when cancelled. */
    pick(title: string, items: { label: string; description?: string; detail?: string }[]): Promise<number | undefined>;
    /** The forms are only shown (RAS on web's sources converted from VBA): nothing is edited. */
    readOnly?(): boolean;
}

/** The code-behind of a form: `forms/<Name>.ras` for `forms/<Name>.form.json`. */
export const codeBehindPath = (spec: string) => spec.replace(/\.form\.json$/i, ".ras");

/**
 * The Designer of the page: one frame, showing one form at a time; the host of the Designer
 * (`DesignerSession`, shared with the extension) over the page's files, with an undo of its own.
 */
export class FormDesigner {
    /** The form shown (its `.form.json`), or "" when the Designer is hidden. */
    private path = "";
    private version = 0;
    private session: DesignerSession | undefined;
    /** The texts before (undo) and after (redo) the Designer's edits, per form. */
    private readonly history = new Map<string, { undo: string[]; redo: string[] }>();
    private readonly clipboard = new DesignerClipboard();

    constructor(
        private readonly frame: HTMLIFrameElement,
        private readonly hooks: DesignerHooks,
    ) {
        window.addEventListener("message", (e) => {
            if (e.source !== this.frame.contentWindow) return;
            const m = e.data && (e.data as { rasFrame?: unknown }).rasFrame;
            void this.session?.receive(m);
        });
    }

    get shown(): string {
        return this.path;
    }

    /** Shows the form of `path` (`forms/<Name>.form.json`). */
    show(path: string): void {
        this.frame.hidden = false;
        if (this.path === path && this.session) {
            this.session.changed();
            return;
        }
        const first = !this.frame.src;
        this.path = path;
        this.version++;
        const loaded = this.session?.connected ?? false;
        this.session?.dispose();
        this.session = this.newSession();
        if (first) {
            this.frame.src = withLang(versioned("designer.html"));
        } else if (loaded) {
            // A Designer that showed another form starts over (its selection and history are that form's).
            this.frame.contentWindow?.location.reload();
        }
    }

    hide(): void {
        this.frame.hidden = true;
        this.path = "";
    }

    /** The text of a form changed (in the text editor, or the file was renamed or removed). */
    changed(path: string): void {
        if (path !== this.path) return;
        this.version++;
        if (this.hooks.text(path) !== undefined) this.session?.changed();
    }

    /** A form renamed: its history goes with it. */
    renamed(from: string, to: string): void {
        const h = this.history.get(from);
        if (h) {
            this.history.delete(from);
            this.history.set(to, h);
        }
        if (this.path === from) this.path = to;
    }

    private newSession(): DesignerSession {
        const hooks = this.hooks;
        const formPath = () => this.path;
        const code = () => codeBehindPath(formPath());
        const undo = () => this.history.get(formPath());
        const session: DesignerSession = new DesignerSession({
            text: () => hooks.text(formPath()) ?? "",
            version: () => this.version,
            write: async (text) => {
                if (hooks.readOnly?.()) return false;
                const form = formPath();
                const before = hooks.text(form);
                if (before === undefined) return false;
                if (before === text) return true;
                const h = this.history.get(form) ?? { undo: [], redo: [] };
                h.undo.push(before);
                if (h.undo.length > 100) h.undo.shift();
                h.redo = [];
                this.history.set(form, h);
                this.version++;
                hooks.write(form, text);
                session.changed();
                return true;
            },
            dirty: () => false,
            canUndo: () => !!undo()?.undo.length,
            canRedo: () => !!undo()?.redo.length,
            history: async (action) => {
                const form = formPath();
                const h = undo();
                const text = hooks.text(form);
                if (!h || text === undefined) return;
                const [from, to] = action === "redo" ? [h.redo, h.undo] : [h.undo, h.redo];
                const next = from.pop();
                if (next === undefined) return;
                to.push(text);
                this.version++;
                hooks.write(form, next);
                session.changed();
            },
            save: async () => undefined,
            post: (message) => this.frame.contentWindow?.postMessage(message, "*"),
            openText: async (range?: TextRange) =>
                hooks.openText(formPath(), range ? { line: range.start.line, col: range.start.character, end: { line: range.end.line, col: range.end.character } } : undefined),
            confirm: async (message) => confirm(message),
            pick: (title, items) => hooks.pick(title, items),
            codeText: async () => hooks.text(code()) ?? "",
            appendCode: async (text) => hooks.write(code(), (hooks.text(code()) ?? "") + text),
            openCode: async (line) => hooks.openCode(code(), line),
            codeStyle: () => ({ indent: "    ", newline: "\n" }),
            get formName() {
                return formNameOfPath(formPath());
            },
            get formKey() {
                return formPath();
            },
            // The page holds one project.
            projectKey: "",
            clipboard: this.clipboard,
            uuid: () => crypto.randomUUID(),
            // The defaults of what the designer makes (fonts, captions) follow the project's code page.
            contentLanguage: () => contentLanguage(hooks.text("ras.toml")),
            readOnly: () => hooks.readOnly?.() ?? false,
        });
        return session;
    }
}

/** Opens the `@on("<object>.<event>")` handler of a file, appended when there is none. */
export function openHandler(hooks: DesignerHooks, file: string, objectName: string, event: EventDescriptor): void {
    let text = hooks.text(file) ?? "";
    let handler = findHandler(text, objectName, event.name);
    if (!handler) {
        text += handlerText(text, objectName, event, bodyIndent(text, "    "), "\n");
        hooks.write(file, text);
        handler = findHandler(text, objectName, event.name);
    }
    hooks.openCode(file, handler?.bodyLine ?? 0);
}
