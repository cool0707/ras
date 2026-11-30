// The buttons at the left of the line numbers of a test file that run a `describe` or a `test`,
// and that show how it went the last time it ran (as the Testing of VS Code shows them).

import { type Extension, RangeSet, StateEffect, StateField } from "@codemirror/state";
import { EditorView, gutter, GutterMarker } from "@codemirror/view";
import { t } from "./i18n";

/** A `describe` or a `test` of a test file as the compiler lists it (`line` from 1). */
export interface TestNode {
    suite: boolean;
    name: string;
    line: number;
    /** Made by `.each` from a table that is not an array literal: `name` is the template. */
    each: boolean;
    children: TestNode[];
}

/** A result of `ras test` (its `test` event). */
export interface TestOutcome {
    name: string[];
    status: string;
    message?: string;
}

export type Status = "passed" | "failed" | "skipped" | "running" | null;

/** A button of the gutter: its line (from 0), the filter that runs it, and its last status. */
export interface GutterTest {
    line: number;
    suite: boolean;
    label: string;
    filter: string;
    status: Status;
    message: string;
}

/** A name of the tree: the name itself, or a pattern of the names `.each` makes of a template. */
type Matcher = (name: string) => boolean;

function matcher(n: TestNode): Matcher {
    if (!n.each) return (name) => name === n.name;
    const source = n.name
        .split(/(%%|%[sidfjo#]|\$[A-Za-z_][A-Za-z0-9_]*)/)
        .map((part, i) => (i % 2 === 0 ? part.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") : part === "%%" ? "%" : ".*"))
        .join("");
    const re = new RegExp(`^${source}$`);
    return (name) => re.test(name);
}

/** The text of the name up to its first placeholder (all a filter can say of a template). */
function literalPart(n: TestNode): string {
    return n.each ? n.name.split(/%[%sidfjo#]|\$[A-Za-z_]/)[0] : n.name;
}

/**
 * The buttons of a file: `outcomes` its results so far (`fatal` when the file could not run),
 * `running` the filter that is running now (null: none; "": the whole file).
 */
export function gutterTests(nodes: TestNode[], outcomes: TestOutcome[], fatal: string | null, running: string | null): GutterTest[] {
    const out: GutterTest[] = [];
    const walk = (list: TestNode[], path: Matcher[], filterPath: string[], exact: boolean) => {
        for (const n of list) {
            const here = [...path, matcher(n)];
            // (After a template, the names below it cannot be said exactly: its literal part is the filter.)
            const filter = exact ? [...filterPath, literalPart(n)] : filterPath;
            const mine = outcomes.filter((o) => (n.suite ? o.name.length > here.length : o.name.length === here.length) && here.every((m, i) => m(o.name[i])));
            const filterText = filter.join(" > ");
            let status: Status = null;
            let message = "";
            if (running !== null && filterText.includes(running)) status = "running";
            else if (fatal !== null) [status, message] = ["failed", fatal];
            else if (mine.some((o) => o.status === "failed")) {
                status = "failed";
                message = mine
                    .filter((o) => o.status === "failed")
                    .map((o) => (n.suite ? `${o.name.slice(here.length).join(" > ")}: ` : "") + (o.message || ""))
                    .join("\n");
            } else if (mine.some((o) => o.status === "passed")) status = "passed";
            else if (mine.length) status = "skipped";
            out.push({ line: n.line - 1, suite: n.suite, label: n.name, filter: filterText, status, message });
            walk(n.children, here, filter, exact && !n.each);
        }
    };
    walk(nodes, [], [], true);
    return out;
}

const setTests = StateEffect.define<GutterTest[]>();

const ICONS: Record<Exclude<Status, null>, string> = {
    passed: "pass-filled",
    failed: "error",
    skipped: "circle-slash",
    running: "loading codicon-modifier-spin",
};

class TestMarker extends GutterMarker {
    constructor(readonly test: GutterTest) {
        super();
    }

    eq(other: TestMarker): boolean {
        const a = this.test;
        const b = other.test;
        return a.status === b.status && a.message === b.message && a.filter === b.filter && a.suite === b.suite;
    }

    toDOM(): Node {
        const { status, suite, label, message } = this.test;
        const icon = document.createElement("i");
        icon.className = `codicon codicon-${status ? ICONS[status] : suite ? "run-all" : "play"} cm-test-run${status ? ` ${status}` : ""}`;
        const what = suite ? t(`「${label}」のテストを実行`, `Run the tests of “${label}”`) : t(`テスト「${label}」を実行`, `Run the test “${label}”`);
        const how = status === "passed" ? t("成功", "Passed") : status === "failed" ? t("失敗", "Failed") : status === "skipped" ? t("スキップ", "Skipped") : status === "running" ? t("実行中", "Running") : "";
        icon.title = [how && `${how}${message ? `: ${message}` : ""}`, what].filter(Boolean).join("\n");
        return icon;
    }
}

/** The gutter; `onRun` is called with the filter of the button clicked. */
export function testGutter(onRun: (filter: string) => void): Extension {
    const field = StateField.define<RangeSet<TestMarker>>({
        create: () => RangeSet.empty,
        update(value, tr) {
            for (const e of tr.effects) {
                if (!e.is(setTests)) continue;
                const doc = tr.state.doc;
                const markers = e.value
                    .filter((g) => g.line + 1 <= doc.lines)
                    .sort((a, b) => a.line - b.line)
                    .map((g) => new TestMarker(g).range(doc.line(g.line + 1).from));
                return RangeSet.of(markers, true);
            }
            return value.map(tr.changes);
        },
    });
    return [
        field,
        EditorView.baseTheme({
            ".cm-test-gutter .cm-gutterElement": { display: "flex", alignItems: "center", justifyContent: "center", width: "18px", padding: "0 0 0 2px" },
            ".cm-test-run": { fontSize: "14px", cursor: "pointer", color: "var(--ok)", opacity: "0.75" },
            ".cm-test-run:hover": { opacity: "1" },
            ".cm-test-run.passed": { color: "var(--ok)", opacity: "1" },
            ".cm-test-run.failed": { color: "var(--error)", opacity: "1" },
            ".cm-test-run.skipped": { color: "var(--muted)", opacity: "1" },
            ".cm-test-run.running": { color: "var(--muted)", cursor: "default", opacity: "1" },
        }),
        gutter({
            class: "cm-test-gutter",
            markers: (view) => view.state.field(field),
            domEventHandlers: {
                mousedown(view, line) {
                    let found: GutterTest | null = null;
                    view.state.field(field).between(line.from, line.from, (_from, _to, m) => {
                        found ??= m.test;
                    });
                    if (!found || (found as GutterTest).status === "running") return false;
                    onRun((found as GutterTest).filter);
                    return true;
                },
            },
        }),
    ];
}

/** Shows the buttons of the file in the editor (replacing the previous ones). */
export function showTestGutter(view: EditorView, tests: GutterTest[]): void {
    view.dispatch({ effects: setTests.of(tests) });
}
