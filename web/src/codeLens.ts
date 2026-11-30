// The code lenses of the editor: a line above a function with its buttons, as the CodeLens of
// the VS Code extension. "実行" / "デバッグ実行" above the functions a run can start with
// (spec §14.10.10) and "テストを生成" above those a test can be generated for (§14.12.10).

import { type Extension, RangeSetBuilder, StateEffect, StateField } from "@codemirror/state";
import { Decoration, type DecorationSet, EditorView, WidgetType } from "@codemirror/view";

/** A button of a lens: its codicon, its text, its tooltip and what it does. */
export interface LensButton {
    icon: string;
    label: string;
    title: string;
    run: () => void;
}

/** The buttons above a line (from 0) of the file. */
export interface CodeLens {
    line: number;
    buttons: LensButton[];
}

const setLenses = StateEffect.define<CodeLens[]>();

class LensWidget extends WidgetType {
    constructor(
        readonly lens: CodeLens,
        readonly indent: string,
    ) {
        super();
    }

    eq(other: LensWidget): boolean {
        const a = this.lens.buttons;
        const b = other.lens.buttons;
        return other.indent === this.indent && a.length === b.length && a.every((x, i) => x.icon === b[i].icon && x.label === b[i].label && x.title === b[i].title);
    }

    toDOM(): HTMLElement {
        const div = document.createElement("div");
        div.className = "cm-code-lens";
        div.style.paddingLeft = `${this.indent.length}ch`;
        div.append(...this.buttons());
        return div;
    }

    private buttons(): Node[] {
        const nodes: Node[] = [];
        this.lens.buttons.forEach((x, i) => {
            if (i) {
                const sep = document.createElement("span");
                sep.className = "cm-code-lens-sep";
                sep.textContent = " | ";
                nodes.push(sep);
            }
            const a = document.createElement("button");
            a.type = "button";
            a.title = x.title;
            const icon = document.createElement("i");
            icon.className = `codicon codicon-${x.icon}`;
            icon.setAttribute("aria-hidden", "true");
            a.append(icon, ` ${x.label}`);
            a.onmousedown = (e) => e.preventDefault();
            a.onclick = (e) => {
                e.preventDefault();
                x.run();
            };
            nodes.push(a);
        });
        return nodes;
    }

    ignoreEvent(): boolean {
        return true;
    }
}

function build(state: EditorView["state"], lenses: CodeLens[]): DecorationSet {
    // The buttons of the lenses of a line, in one line (in the order given).
    const byLine = new Map<number, LensButton[]>();
    for (const l of lenses) byLine.set(l.line, [...(byLine.get(l.line) || []), ...l.buttons]);
    const b = new RangeSetBuilder<Decoration>();
    const doc = state.doc;
    for (const [line, buttons] of [...byLine].sort((x, y) => x[0] - y[0])) {
        if (line + 1 > doc.lines || !buttons.length) continue;
        const l = doc.line(line + 1);
        const indent = /^\s*/.exec(l.text)?.[0] ?? "";
        b.add(l.from, l.from, Decoration.widget({ widget: new LensWidget({ line, buttons }, indent), block: true, side: -1 }));
    }
    return b.finish();
}

/** The lenses of the editor. */
export function codeLenses(): Extension {
    const field = StateField.define<DecorationSet>({
        create: () => Decoration.none,
        update(value, tr) {
            for (const e of tr.effects) if (e.is(setLenses)) return build(tr.state, e.value);
            return value.map(tr.changes);
        },
        provide: (f) => EditorView.decorations.from(f),
    });
    return [
        field,
        EditorView.baseTheme({
            ".cm-code-lens": { fontSize: "0.85em", lineHeight: "1.6", color: "var(--muted)", userSelect: "none" },
            ".cm-code-lens button": {
                font: "inherit",
                color: "inherit",
                background: "none",
                border: "none",
                padding: "0",
                cursor: "pointer",
            },
            ".cm-code-lens button:hover": { color: "var(--accent)", textDecoration: "underline" },
            ".cm-code-lens .codicon": { fontSize: "inherit", verticalAlign: "-1px" },
        }),
    ];
}

/** Shows the lenses of the file in the editor (replacing the previous ones). */
export function showCodeLenses(view: EditorView, lenses: CodeLens[]): void {
    view.dispatch({ effects: setLenses.of(lenses) });
}
