// The look of the code editors of the playground and of RAS on web's editor (app/editor.html):
// the colors of the highlighting (the page's variables), and the extensions every editor has.

import { bracketMatching, defaultHighlightStyle, foldGutter, HighlightStyle, indentUnit, syntaxHighlighting } from "@codemirror/language";
import { highlightSelectionMatches } from "@codemirror/search";
import { EditorState, type Extension } from "@codemirror/state";
import { drawSelection, EditorView, highlightActiveLineGutter, lineNumbers } from "@codemirror/view";
import { tags } from "@lezer/highlight";

const highlight = HighlightStyle.define([
    { tag: tags.keyword, color: "var(--hl-keyword, #7c3aed)" },
    { tag: [tags.string, tags.special(tags.string)], color: "var(--hl-string, #a1460a)" },
    { tag: tags.number, color: "var(--hl-number, #0b7a75)" },
    { tag: tags.comment, color: "var(--hl-comment, #6a7a72)", fontStyle: "italic" },
    { tag: [tags.typeName, tags.className], color: "var(--hl-type, #1f6feb)" },
    { tag: tags.function(tags.variableName), color: "var(--hl-fn, #b4235a)" },
    { tag: tags.meta, color: "var(--hl-meta, #9d5d00)" },
    // Excel formulas (`fx`…``): references and sheets.
    { tag: tags.special(tags.variableName), color: "var(--hl-ref, #0b6bcb)" },
    { tag: tags.namespace, color: "var(--hl-type, #1f6feb)" },
]);

const theme = EditorView.theme({
    "&": { color: "var(--text)", backgroundColor: "var(--code-bg)" },
    ".cm-content": { caretColor: "var(--text)" },
    ".cm-gutters": { backgroundColor: "var(--panel)", color: "var(--muted)", borderRight: "1px solid var(--line)" },
    ".cm-activeLine": { backgroundColor: "color-mix(in srgb, var(--accent-soft) 45%, transparent)" },
    ".cm-activeLineGutter": { backgroundColor: "var(--accent-soft)" },
    "&.cm-focused .cm-selectionBackground, .cm-selectionBackground, ::selection": { backgroundColor: "var(--selection) !important" },
    ".cm-tooltip": { backgroundColor: "var(--panel)", color: "var(--text)", border: "1px solid var(--line)" },
});

export const common: Extension[] = [
    lineNumbers(),
    highlightActiveLineGutter(),
    foldGutter(),
    drawSelection(),
    indentUnit.of("    "),
    EditorState.tabSize.of(4),
    bracketMatching(),
    highlightSelectionMatches(),
    syntaxHighlighting(highlight),
    syntaxHighlighting(defaultHighlightStyle, { fallback: true }),
    theme,
];

