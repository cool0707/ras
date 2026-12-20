// VBA in RAS on web's code editor (src/vba.ts): the completion from the compiler's `VbaAnalysis`
// (web/pkg, `npm run wasm`), the indentation of the blocks, the end of a block added on Enter, the
// re-casing of a line and the highlighting (`npm test`).
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { CompletionContext, type CompletionResult } from "@codemirror/autocomplete";
import { ensureSyntaxTree, getIndentation, indentUnit } from "@codemirror/language";
import { EditorState } from "@codemirror/state";
import type { EditorView } from "@codemirror/view";
import { highlightTree, tagHighlighter, tags } from "@lezer/highlight";
import { initSync, VbaAnalysis } from "../pkg/ras_wasm.js";
import type { Item } from "../src/complete";
import { enter, recase, vbaCompletions, vbaIndent, vbaSyntax } from "../src/vba";

const web = join(fileURLToPath(import.meta.url), "..", "..");
initSync({ module: readFileSync(join(web, "pkg", "ras_wasm_bg.wasm")) });

const CLASS = "Public Count As Long\n\nPublic Function Add(ByVal n As Long) As Long\n    Count = Count + n\n    Add = Count\nEnd Function\n";

function project(code: string): VbaAnalysis {
    return new VbaAnalysis(
        JSON.stringify({
            workbook: "ThisWorkbook",
            modules: [
                { name: "Module1", kind: "standard", code },
                { name: "Counter", kind: "class", code: CLASS },
                { name: "UserForm1", kind: "form", code: "", controls: [["txtName", "TextBox"]] },
                { name: "ThisWorkbook", kind: "document", code: "" },
            ],
        }),
    );
}

/** The completion at `|` of `text` (Module1), as the editor asks. */
function complete(text: string, explicit = false): CompletionResult | null {
    const pos = text.indexOf("|");
    const doc = text.replace("|", "");
    const a = project(doc);
    const source = vbaCompletions({
        completions: (line, col, auto) => JSON.parse(a.completions("Module1", line, col, auto)) as Item[],
        hover: () => null,
        signature: () => null,
        definition: () => null,
        spellings: () => null,
    });
    const r = source(new CompletionContext(EditorState.create({ doc }), pos, explicit)) as CompletionResult | null;
    a.free();
    return r;
}

const labels = (r: CompletionResult | null) => (r?.options ?? []).map((o) => o.label);
const has = (r: CompletionResult | null, ...want: string[]) => {
    for (const w of want) assert.ok(labels(r).includes(w), `${w} in ${labels(r).slice(0, 40).join()}`);
};

test("after a dot: the members of what is before it", () => {
    has(complete("Sub A()\n    Cells(1, 2).|\nEnd Sub\n"), "Value", "Offset", "Font");
    has(complete("Sub A()\n    Dim ws As Worksheet\n    Set ws = ThisWorkbook.Worksheets(\"Data\")\n    ws.Range(\"A1\").|\nEnd Sub\n"), "Value", "CurrentRegion");
    has(complete("Sub A()\n    With Worksheets(1)\n        .|\n    End With\nEnd Sub\n"), "Cells", "Name");
    has(complete("Sub A()\n    Set d = CreateObject(\"Scripting.Dictionary\")\n    d.|\nEnd Sub\n"), "Exists", "Keys");
    has(complete("Sub A()\n    Dim c As New Counter\n    c.|\nEnd Sub\n"), "Add", "Count");
    has(complete("Sub A()\n    UserForm1.|\nEnd Sub\n"), "txtName", "Show");
    assert.equal(complete("Sub A()\n    x = 1.|\nEnd Sub\n"), null);
});

test("words: the names, the keywords; after a space only what follows", () => {
    has(complete("Sub A()\n    Dim total As Long\n    to|\nEnd Sub\n"), "total", "MsgBox");
    has(complete("Sub A()\n    Dim r As |\nEnd Sub\n"), "Range", "Long", "Counter");
    has(complete("Sub A()\n    Application.Calculation = |\nEnd Sub\n"), "xlCalculationManual");
    has(complete("Sub A()\n    Range(\"A1\").End(|\nEnd Sub\n"), "xlUp");
    assert.equal(complete("Sub A()\n    x = |\nEnd Sub\n"), null);
    assert.ok(!labels(complete("Sub A()\n    MsgBox \"a\", |\nEnd Sub\n")).includes("Title:="));
    has(complete("Sub A()\n    MsgBox \"a\", |\nEnd Sub\n", true), "Title:=", "vbYesNo");
    assert.equal(complete("Sub A()\n    ' Cells(1, 2).|\nEnd Sub\n"), null);
});

function indentAt(text: string): number | null {
    const pos = text.indexOf("|");
    const doc = text.replace("|", "");
    const state = EditorState.create({ doc, extensions: [vbaIndent, indentUnit.of("    ")] });
    return getIndentation(state, pos);
}

test("the indentation follows the blocks", () => {
    assert.equal(indentAt("Sub A()\n|\nEnd Sub\n"), 4);
    assert.equal(indentAt("Sub A()\n    If x Then\n|"), 8);
    assert.equal(indentAt("Sub A()\n    If x Then y = 1\n|"), 4);
    assert.equal(indentAt("Sub A()\n    If x Then\n        y = 1\n|End If"), 4);
    assert.equal(indentAt("Sub A()\n    If x Then\n        y = 1\n|Else"), 4);
    assert.equal(indentAt("Sub A()\n    Select Case x\n|Case 1"), 8);
    assert.equal(indentAt("Sub A()\n    Select Case x\n        Case 1\n|"), 12);
    assert.equal(indentAt("Sub A()\n    Select Case x\n        Case 1\n            y = 1\n|End Select"), 4);
    assert.equal(indentAt("Sub A()\n    For Each c In r ' a comment: Then\n        With c\n|"), 12);
    assert.equal(indentAt("Sub A()\n    MsgBox \"a\", _\n|"), 8);
    assert.equal(indentAt("Sub A()\nEnd Sub\n|"), 0);
});

/** The text after Enter at `|`, with `|` where the cursor is. */
function pressEnter(text: string): string | null {
    const pos = text.indexOf("|");
    let state = EditorState.create({ doc: text.replace("|", ""), selection: { anchor: pos }, extensions: [indentUnit.of("    ")] });
    const view = { get state() { return state; }, dispatch: (spec: Parameters<EditorState["update"]>[0]) => void (state = state.update(spec).state) };
    if (!enter(view as unknown as EditorView)) return null;
    const head = state.selection.main.head;
    const doc = state.doc.toString();
    return doc.slice(0, head) + "|" + doc.slice(head);
}

test("Enter after a block opened: its end is added, once", () => {
    assert.equal(pressEnter("Sub Main|"), "Sub Main()\n    |\nEnd Sub");
    assert.equal(pressEnter("Private Function F(x As Long) As Long|"), "Private Function F(x As Long) As Long\n    |\nEnd Function");
    assert.equal(pressEnter("Sub A()\n    If x > 1 Then|\nEnd Sub\n"), "Sub A()\n    If x > 1 Then\n        |\n    End If\nEnd Sub\n");
    assert.equal(pressEnter("Sub A()\n    For i = 1 To 3|\nEnd Sub\n"), "Sub A()\n    For i = 1 To 3\n        |\n    Next\nEnd Sub\n");
    assert.equal(pressEnter("Sub A()\n    Select Case x|\nEnd Sub\n"), "Sub A()\n    Select Case x\n        Case |\n    End Select\nEnd Sub\n");
    assert.equal(pressEnter("Sub A()\n    If x Then|\n        y\n    End If\nEnd Sub\n"), null);
    assert.equal(pressEnter("Sub A()|\nEnd Sub\n"), null);
    assert.equal(pressEnter("Sub A()\n    If x Then y = 1|\nEnd Sub\n"), null);
    assert.equal(pressEnter("Sub A()\n    For i = 1 To 3\n        If x Then|\n    Next\nEnd Sub\n"), "Sub A()\n    For i = 1 To 3\n        If x Then\n            |\n        End If\n    Next\nEnd Sub\n");
});

test("a line is re-cased as VBA spells its words", () => {
    const doc = 'sub a()\n    dim myValue as long\n    msgbox "dim x" & myvalue \' dim\n';
    let state = EditorState.create({ doc });
    const view = { get state() { return state; }, dispatch: (spec: Parameters<EditorState["update"]>[0]) => void (state = state.update(spec).state) };
    const a = project(doc);
    const map = JSON.parse(a.spellings()) as Record<string, string>;
    a.free();
    for (let n = 1; n <= 3; n++) recase(view as unknown as EditorView, state.doc.line(n).from, () => map);
    assert.equal(state.doc.toString(), 'Sub a()\n    Dim myValue As Long\n    MsgBox "dim x" & myValue \' dim\n');
});

test("the highlighting tells keywords, types, functions, constants and comments", () => {
    const doc = "Private Sub Go(ByVal r As Range)\n    MsgBox \"x\", vbOKOnly ' note\n    r.Value = &HFF\nRetry:\nEnd Sub\n";
    const state = EditorState.create({ doc, extensions: [vbaSyntax] });
    const tree = ensureSyntaxTree(state, doc.length, 5000)!;
    const found: Record<string, string> = {};
    const h = tagHighlighter([
        { tag: tags.keyword, class: "keyword" },
        { tag: tags.typeName, class: "type" },
        { tag: tags.definition(tags.function(tags.variableName)), class: "def" },
        { tag: tags.function(tags.variableName), class: "function" },
        { tag: tags.constant(tags.variableName), class: "constant" },
        { tag: tags.comment, class: "comment" },
        { tag: tags.number, class: "number" },
        { tag: tags.propertyName, class: "property" },
        { tag: tags.labelName, class: "label" },
    ]);
    highlightTree(tree, h, (from, to, cls) => {
        found[doc.slice(from, to)] = cls;
    });
    assert.equal(found["Private"], "keyword");
    assert.equal(found["Go"], "def");
    assert.equal(found["Range"], "type");
    assert.equal(found["MsgBox"], "function");
    assert.equal(found["vbOKOnly"], "constant");
    assert.equal(found["' note"], "comment");
    assert.equal(found["Value"], "property");
    assert.equal(found["&HFF"], "number");
    assert.equal(found["Retry"], "label");
});
