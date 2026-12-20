// VBA in RAS on web's code editor (app/editor.html, spec §14.10.11): its highlighting, its
// indentation as the VBE's (the blocks of `If`, `For`, `With`, `Select Case`…), the `End Sub`
// added when a procedure is begun (and the end of a block not closed yet), the keywords and the
// names re-cased as the VBE does when the cursor leaves a line, the folding of the procedures
// and the blocks; and, from the compiler's `VbaAnalysis` (crates/ras-compiler `vbalang`), the
// completion (the members of what is before a `.`: `Cells(1, 2).`, a variable `Set` from a
// workbook, the object of a `With`…), the hovers, the parameter information (also of a call
// without parentheses: `MsgBox "a", |`) and the definition of a name (F12, Ctrl+click).

import { type CompletionContext, type CompletionResult, type CompletionSource } from "@codemirror/autocomplete";
import { foldService, HighlightStyle, indentService, indentUnit, LanguageSupport, StreamLanguage, type StringStream, syntaxHighlighting } from "@codemirror/language";
import { type EditorState, type Extension, Prec, Transaction } from "@codemirror/state";
import { EditorView, keymap, ViewPlugin, type ViewUpdate } from "@codemirror/view";
import { tags } from "@lezer/highlight";
import { completionOption, type Item } from "./complete";
import { type Asks, hints } from "./hover";

// ---------------------------------------------------------------------------------------------
// Words

const words = (s: string) => new Set(s.toLowerCase().split(/\s+/).filter(Boolean));

const KEYWORDS = words(`
    AddressOf Alias And Any Append As Base Binary ByRef ByVal Call Case Close Compare Const Database
    Declare DefBool DefByte DefCur DefDate DefDbl DefInt DefLng DefLngLng DefLngPtr DefObj DefSng DefStr
    DefVar Dim Do Each Else ElseIf End Enum Eqv Erase Error Event Exit Explicit For Friend Function Get
    Global GoSub GoTo If Imp Implements In Input Is Let Lib Like Line Lock Loop LSet Mod Module New Next
    Not On Open Option Optional Or Output ParamArray Preserve Print Private Property PtrSafe Public Put
    RaiseEvent Random Read ReDim Rem Resume Return RSet Seek Select Set Shared Static Step Stop Sub
    Then To Type TypeOf Unlock Until Wend While With WithEvents Write Xor`);

const TYPES = words(`Boolean Byte Currency Date Decimal Double Integer Long LongLong LongPtr Object Single String Variant Collection`);

const ATOMS = words(`Nothing Empty Null`);

/** The functions of the VBA library (coloured as functions). */
const FUNCTIONS = words(`
    Abs Array Asc AscB AscW Atn CallByName CBool CByte CCur CDate CDbl CDec Choose Chr ChrB ChrW CInt
    CLng CLngLng CLngPtr Command Cos CreateObject CSng CStr CurDir CVar CVDate CVErr Date DateAdd
    DateDiff DatePart DateSerial DateValue Day DDB Dir DoEvents Environ EOF Error Exp FileAttr
    FileDateTime FileLen Filter Fix Format FormatCurrency FormatDateTime FormatNumber FormatPercent
    FreeFile FV GetAllSettings GetAttr GetObject GetSetting Hex Hour IIf IMEStatus Input InputB InputBox
    InStr InStrB InStrRev Int IPmt IRR IsArray IsDate IsEmpty IsError IsMissing IsNull IsNumeric
    IsObject Join LBound LCase Left LeftB Len LenB Loc LOF Log LTrim Mid MidB Minute MIRR Month
    MonthName MsgBox Now NPer NPV Oct Partition Pmt PPmt PV QBColor Rate Replace RGB Right RightB Rnd
    Round RTrim Second Seek Sgn Shell Sin SLN Space Spc Split Sqr Str StrComp StrConv String StrReverse
    Switch SYD Tab Tan Time Timer TimeSerial TimeValue Trim TypeName UBound UCase Val VarType Weekday
    WeekdayName Year AppActivate Beep ChDir ChDrive FileCopy Kill Load MkDir Name Randomize Reset RmDir
    SaveSetting SendKeys SetAttr Unload Width DeleteSetting`);

/** The objects every module has (coloured as the host's). */
const OBJECTS = words(`
    Application ActiveCell ActiveChart ActiveSheet ActiveWindow ActiveWorkbook Cells Columns Debug Err
    Evaluate Names Range Rows Selection Sheets ThisWorkbook Workbooks Worksheets WorksheetFunction
    Intersect Union Charts VBA Excel Me UserForms Forms`);

const PROC = /^\s*(?:(?:public|private|friend|global)\s+)?(?:static\s+)?(sub|function|property\s+(?:get|let|set))\s+([\p{L}_][\p{L}\p{N}_]*)/iu;

// ---------------------------------------------------------------------------------------------
// The highlighting

interface ScanState {
    /** At the start of a statement (a label, `Rem`, a directive can come). */
    start: boolean;
    /** The line goes on on the next (` _`). */
    continued: boolean;
    /** After `As`, `New`, `Implements`: a type. */
    type: boolean;
    /** After `Sub`, `Function`, `Property Get`…, `Enum`, `Type`, `Event`: the name declared. */
    def: boolean;
    /** The statement so far is modifiers (`Public`, `Private Static`, `Property`…). */
    mods: boolean;
    /** The token before was a `.` (a member). */
    member: boolean;
}

function token(stream: StringStream, state: ScanState): string | null {
    if (stream.sol()) {
        state.start = !state.continued;
        state.continued = false;
        if (state.start) {
            state.type = false;
            state.def = false;
        }
        state.mods = state.start;
        state.member = false;
    }
    if (stream.eatSpace()) return null;
    const ch = stream.peek()!;
    if (ch === "'") {
        stream.skipToEnd();
        return "comment";
    }
    if (state.start && ch === "#" && stream.match(/^#\s*(?:if|elseif|else|end\s+if|const)\b/i, false)) {
        stream.skipToEnd();
        return "meta";
    }
    if (ch === '"') {
        stream.next();
        while (!stream.eol()) {
            if (stream.next() === '"') {
                if (stream.eat('"')) continue;
                break;
            }
        }
        state.start = false;
        return "string";
    }
    if (ch === "#" && stream.match(/^#[^#\n]*\d[^#\n,]*#/)) {
        state.start = false;
        return "number";
    }
    if (stream.match(/^&[hH][0-9a-fA-F]+[&%^]?/) || stream.match(/^&[oO][0-7]+[&%^]?/) || (!state.member && stream.match(/^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?[%&!#@^]?/))) {
        // (A line number at the start of a statement is a label.)
        const label = state.start && /^\d+$/.test(stream.current());
        state.start = false;
        return label ? "labelName" : "number";
    }
    if (ch === "_" && stream.match(/^_\s*$/)) {
        state.continued = true;
        return "meta";
    }
    if (stream.match(/^\[[^\]\n]*\]/) || stream.match(/^[\p{L}_][\p{L}\p{N}_]*[$%&!#@^]?/u)) {
        const text = stream.current();
        const word = text.replace(/[$%&!#@^]$/, "").toLowerCase();
        const start = state.start;
        state.start = false;
        const member = state.member;
        state.member = false;
        if (start && word === "rem") {
            stream.skipToEnd();
            return "comment";
        }
        // `Retry:` at the start of a statement (not `x:=`).
        if (start && stream.match(/^\s*:(?!=)/, false) && !KEYWORDS.has(word)) return "labelName";
        if (member) return state.type ? "typeName" : "propertyName";
        if (KEYWORDS.has(word)) {
            const mods = state.mods || start;
            state.mods = mods && /^(public|private|friend|global|static|declare|ptrsafe|property|withevents|dim|const)$/.test(word);
            if (word === "as" || word === "new" || word === "implements") state.type = true;
            // The name declared: after `Sub`, `Function`, `Property Get`, `Enum`, `Type`, `Event` (not `Exit Sub`, `Set x`).
            else if (mods && /^(sub|function|enum|type|event)$/.test(word)) state.def = true;
            else if (mods && /^(get|let|set)$/.test(word) && !start) state.def = true;
            return "keyword";
        }
        state.mods = false;
        if (word === "true" || word === "false") return "bool";
        if (ATOMS.has(word)) return "atom";
        if (word === "me") return "self";
        if (state.type) {
            if (!stream.match(/^\s*\./, false)) state.type = false;
            return "typeName";
        }
        if (state.def) {
            state.def = false;
            return "variableName.definition.function";
        }
        if (TYPES.has(word) && !stream.match(/^\s*\(/, false)) return "typeName";
        if (/^(vb|xl|mso|fm|ad)[A-Z0-9]/.test(text)) return "variableName.constant";
        if (FUNCTIONS.has(word)) return "variableName.function";
        if (OBJECTS.has(word)) return "variableName.standard";
        return "variableName";
    }
    if (stream.match(/^(?::=|<>|<=|>=|[-+*/\\^&=<>])/)) {
        state.start = false;
        state.type = false;
        return "operator";
    }
    const c = stream.next()!;
    if (c === ".") state.member = true;
    else if (c === ":") state.start = true;
    else if (c === "," || c === "(" || c === ")") {
        state.type = false;
        state.start = false;
    } else state.start = false;
    return null;
}

const vbaParser = {
    name: "vba",
    startState: (): ScanState => ({ start: true, continued: false, type: false, def: false, mods: true, member: false }),
    copyState: (s: ScanState): ScanState => ({ ...s }),
    token,
    languageData: {
        commentTokens: { line: "'" },
        // The line is indented again when it becomes one that closes a block.
        indentOnInput: /^\s*(?:end\s+(?:sub|function|property|if|with|select|type|enum)|next|loop|wend|else|elseif|case)\b/i,
    },
};

/** The VBA language, highlighting only (the panel of the VBA a RAS file compiles to). */
export const vbaSyntax = StreamLanguage.define(vbaParser);

const vbaHighlight = HighlightStyle.define([
    { tag: [tags.bool, tags.atom, tags.self], color: "var(--hl-keyword, #7c3aed)" },
    { tag: tags.constant(tags.variableName), color: "var(--hl-number, #0b7a75)" },
    { tag: tags.standard(tags.variableName), color: "var(--hl-type, #1f6feb)" },
    { tag: tags.labelName, color: "var(--hl-meta, #9d5d00)", fontWeight: "bold" },
    { tag: tags.definition(tags.function(tags.variableName)), color: "var(--hl-fn, #b4235a)", fontWeight: "bold" },
]);

/** The highlighting of VBA (for a read-only view). */
export function vbaHighlighting(): Extension {
    return [vbaSyntax, syntaxHighlighting(vbaHighlight)];
}

// ---------------------------------------------------------------------------------------------
// The blocks: indentation, folding, the end of a block added

type Block = "proc" | "if" | "for" | "do" | "while" | "with" | "select" | "type" | "enum";

/** What a statement is for the blocks. */
interface Shape {
    open?: Block;
    close?: Block;
    /** `Else`, `ElseIf … Then`: closes the branch before and opens another. */
    branch?: boolean;
    /** `Case …` of a `Select Case`. */
    case?: boolean;
    /** The words that end the block it opens (`End Sub`, `Next`). */
    end?: string;
}

/** A line's code: without its comment, its label and its strings (which may hold `'`). */
export function code(line: string): string {
    let out = "";
    for (let i = 0; i < line.length; i++) {
        const c = line[i];
        if (c === '"') {
            let j = i + 1;
            while (j < line.length && !(line[j] === '"' && line[j + 1] !== '"')) j += line[j] === '"' ? 2 : 1;
            out += '""';
            i = j;
        } else if (c === "'") break;
        else out += c;
    }
    return out.replace(/^\s*(?:[\p{L}_][\p{L}\p{N}_]*|\d+):(?!=)\s*/u, (m) => (/^\s*(?:else|end)\b/i.test(m) ? m : " ")).trim();
}

export function shape(line: string): Shape {
    const c = code(line);
    if (!c || /^rem\b/i.test(c)) return {};
    const proc = PROC.exec(c);
    if (proc && !/^\s*(?:public|private|friend|global)?\s*declare\b/i.test(c)) {
        const kind = proc[1].toLowerCase().startsWith("property") ? "Property" : proc[1].toLowerCase() === "sub" ? "Sub" : "Function";
        return { open: "proc", end: `End ${kind}` };
    }
    const first = /^[\p{L}_]+(?:\s+[\p{L}_]+)?/u.exec(c)?.[0].toLowerCase().replace(/\s+/g, " ") ?? "";
    const one = first.split(" ")[0];
    if (one === "end") {
        const what = first.split(" ")[1];
        const closes: Record<string, Block> = { sub: "proc", function: "proc", property: "proc", if: "if", with: "with", select: "select", type: "type", enum: "enum" };
        return what && closes[what] ? { close: closes[what] } : {};
    }
    if (one === "next") return { close: "for" };
    if (one === "loop") return { close: "do" };
    if (one === "wend") return { close: "while" };
    if (one === "else") return { branch: true };
    if (one === "elseif") return { branch: true };
    if (one === "case") return { case: true };
    if (one === "if") {
        // A block `If` ends with `Then` (`If x Then y` is one line).
        return /\bthen$/i.test(c) ? { open: "if", end: "End If" } : {};
    }
    if (one === "for") return { open: "for", end: "Next" };
    if (one === "do") return { open: "do", end: "Loop" };
    if (one === "while") return { open: "while", end: "Wend" };
    if (one === "with") return { open: "with", end: "End With" };
    if (first === "select case") return { open: "select", end: "End Select" };
    const decl = /^(?:(?:public|private)\s+)?(type|enum)\s+[\p{L}_]/iu.exec(c);
    if (decl) return decl[1].toLowerCase() === "type" ? { open: "type", end: "End Type" } : { open: "enum", end: "End Enum" };
    return {};
}

interface Open {
    block: Block;
    /** A `Case` came (the statements of a `Select Case` are a level deeper than its `Case`s). */
    cased: boolean;
    line: number;
}

const depth = (stack: Open[]) => stack.reduce((n, o) => n + (o.block === "select" && o.cased ? 2 : 1), 0);

/** The line (1-based) of the procedure (or the start of the module) a scan of the blocks starts at. */
function scanStart(state: EditorState, line: number): number {
    for (let n = line - 1, k = 0; n >= 1 && k < 3000; n--, k++) {
        const s = shape(state.doc.line(n).text);
        if (s.open === "proc") return n;
        if (s.close === "proc") return n + 1;
    }
    return Math.max(1, line - 3000);
}

/** Whether the line (1-based) goes on from the one before (` _`). */
function continues(state: EditorState, line: number): boolean {
    return line > 1 && /(?:^|\s)_$/.test(code(state.doc.line(line - 1).text));
}

/** The level (in indent units) of the line `line` whose text is `text`, from the blocks open above it. */
function level(state: EditorState, line: number, text: string): number {
    const stack: Open[] = [];
    for (let n = scanStart(state, line); n < line; n++) {
        if (continues(state, n)) continue;
        step(stack, shape(state.doc.line(n).text), n);
    }
    const s = shape(text);
    if (s.close) {
        const i = stack.map((o) => o.block).lastIndexOf(s.close);
        if (i >= 0) stack.length = i;
        return depth(stack);
    }
    if (s.case) {
        const top = stack[stack.length - 1];
        if (top?.block === "select") return depth(stack) - (top.cased ? 1 : 0);
    }
    if (s.branch && stack[stack.length - 1]?.block === "if") return depth(stack) - 1;
    if (s.open === "proc") return 0;
    return depth(stack);
}

function step(stack: Open[], s: Shape, line: number) {
    if (s.open === "proc") stack.length = 0;
    if (s.close) {
        const i = stack.map((o) => o.block).lastIndexOf(s.close);
        if (i >= 0) stack.length = i;
    }
    if (s.case) {
        const top = stack[stack.length - 1];
        if (top?.block === "select") top.cased = true;
    }
    if (s.open) stack.push({ block: s.open, cased: false, line });
}

export const vbaIndent = indentService.of((cx, pos) => {
    const state = cx.state;
    const line = state.doc.lineAt(pos);
    // A line that goes on: one unit deeper than the statement it continues.
    if (continues(state, line.number)) {
        let first = line.number - 1;
        while (continues(state, first)) first--;
        return cx.lineIndent(state.doc.line(first).from) + cx.unit;
    }
    const text = cx.textAfterPos(pos);
    return level(state, line.number, text) * cx.unit;
});

/** The line (1-based) that closes the block the line `line` opens, or 0 when it is not closed. */
function closing(state: EditorState, line: number): number {
    const opened = shape(state.doc.line(line).text);
    if (!opened.open) return 0;
    const stack: Open[] = [{ block: opened.open, cased: false, line }];
    for (let n = line + 1; n <= state.doc.lines && n < line + 5000; n++) {
        if (continues(state, n)) continue;
        const s = shape(state.doc.line(n).text);
        if (s.open === "proc") return 0;
        if (s.close) {
            const blocks = stack.map((o) => o.block);
            const i = blocks.lastIndexOf(s.close);
            // A block inside closed by the end of one around it: ours is not closed.
            if (i < 0) continue;
            if (i === 0 && stack.length > 1) return 0;
            stack.length = i;
            if (!stack.length) return n;
        }
        if (s.open) stack.push({ block: s.open, cased: false, line: n });
    }
    return 0;
}

const vbaFold = foldService.of((state, from) => {
    const line = state.doc.lineAt(from);
    const s = shape(line.text);
    if (!s.open) return null;
    const end = closing(state, line.number);
    if (end <= line.number + 1) return null;
    return { from: line.to, to: state.doc.line(end - 1).to };
});

/**
 * Enter at the end of a line that opens a block not closed: the line of its end is added (as
 * the VBE adds `End Sub`), and `()` after the name of a procedure written without it.
 */
export function enter(view: EditorView): boolean {
    const state = view.state;
    const sel = state.selection.main;
    if (!sel.empty || state.selection.ranges.length > 1) return false;
    const line = state.doc.lineAt(sel.head);
    if (line.text.slice(sel.head - line.from).trim()) return false;
    const s = shape(line.text);
    if (!s.open || !s.end || closing(state, line.number)) return false;
    const unit = state.facet(indentUnit);
    const indent = /^\s*/.exec(line.text)![0];
    let head = line.text.slice(0, sel.head - line.from).trimEnd();
    if (s.open === "proc" && !/\(/.test(code(head))) head = head.replace(PROC, (m) => `${m}()`);
    const inner = s.open === "select" ? `${indent}${unit}Case ` : indent + unit;
    const insert = `${head}\n${inner}\n${indent}${s.end}`;
    view.dispatch({
        changes: { from: line.from, to: sel.head, insert },
        selection: { anchor: line.from + head.length + 1 + inner.length },
        scrollIntoView: true,
        userEvent: "input",
    });
    return true;
}

// ---------------------------------------------------------------------------------------------
// The spellings: a line is re-cased when the cursor leaves it

/** The words of the line of `pos` spelled as VBA spells them (keywords, declared names). */
export function recase(view: EditorView, pos: number, spellings: () => Record<string, string> | null) {
    const state = view.state;
    if (pos > state.doc.length) return;
    const line = state.doc.lineAt(pos);
    const map = spellings();
    if (!map) return;
    const changes: { from: number; to: number; insert: string }[] = [];
    const text = line.text;
    const re = /"(?:[^"]|"")*"?|'.*$|\[[^\]]*\]|[\p{L}_][\p{L}\p{N}_]*/gu;
    for (let m = re.exec(text); m; m = re.exec(text)) {
        const w = m[0];
        if (w[0] === '"' || w[0] === "'" || w[0] === "[") continue;
        if (/^rem$/i.test(w) && !text.slice(0, m.index).trim()) break;
        const spelled = map[w.toLowerCase()];
        if (spelled && spelled !== w && spelled.length === w.length) changes.push({ from: line.from + m.index, to: line.from + m.index + w.length, insert: spelled });
    }
    if (changes.length) view.dispatch({ changes, userEvent: "input.recase", annotations: Transaction.addToHistory.of(false) });
}

function recasing(spellings: () => Record<string, string> | null): Extension {
    return ViewPlugin.fromClass(
        class {
            /** A position in the line typed in, not re-cased yet. */
            pending: number | null = null;

            constructor(readonly view: EditorView) {}

            update(u: ViewUpdate) {
                if (u.docChanged) {
                    let typed: number | null = null;
                    for (const tr of u.transactions) {
                        if (this.pending !== null) this.pending = tr.changes.mapPos(this.pending);
                        if (typed !== null) typed = tr.changes.mapPos(typed);
                        if (tr.isUserEvent("input.type") || tr.isUserEvent("input.paste") || tr.isUserEvent("input.complete") || tr.isUserEvent("delete")) {
                            tr.changes.iterChangedRanges((_a, _b, fromB) => {
                                typed = fromB;
                            });
                        }
                    }
                    if (typed !== null) {
                        // A new line typed: the one it was typed in is left.
                        if (this.pending !== null && u.state.doc.lineAt(this.pending).number !== u.state.doc.lineAt(typed).number) this.leave(this.pending);
                        this.pending = typed;
                    }
                }
                if (this.pending === null) return;
                const head = u.state.selection.main.head;
                if (u.state.doc.lineAt(this.pending).number !== u.state.doc.lineAt(head).number || (u.focusChanged && !u.view.hasFocus)) {
                    const at = this.pending;
                    this.pending = null;
                    this.leave(at);
                }
            }

            leave(at: number) {
                // Not during an update of the view.
                queueMicrotask(() => {
                    try {
                        recase(this.view, at, spellings);
                    } catch {
                        // (Nothing re-cased.)
                    }
                });
            }
        },
    );
}

// ---------------------------------------------------------------------------------------------
// The compiler's answers

/** Where a name is declared (`VbaAnalysis.definition`). */
export interface VbaLocation {
    module: string;
    line: number;
    col: number;
}

/** What the editor asks `VbaAnalysis` for, at a position of the module being edited (from 0). */
export interface VbaAsks extends Asks {
    completions(line: number, col: number, auto: boolean): Item[];
    definition(line: number, col: number): VbaLocation | null;
    /** Lower-cased → as VBA spells it; null when the project cannot be analysed. */
    spellings(): Record<string, string> | null;
}

const WORD = /[\p{L}\p{N}_]*$/u;

export function vbaCompletions(asks: VbaAsks): CompletionSource {
    return (context: CompletionContext): CompletionResult | null => {
        const doc = context.state.doc;
        const line = doc.lineAt(context.pos);
        const before = line.text.slice(0, context.pos - line.from);
        const word = WORD.exec(before)![0];
        const from = context.pos - word.length;
        const prev = before[before.length - word.length - 1] ?? "";
        if (/^[0-9]/.test(word)) return null;
        // (In a comment or a string the compiler answers nothing, but the ProgIDs of `CreateObject("`.)
        const lead = before.slice(0, before.length - word.length);
        if (prev === "." && /(?:^|[^\p{L}\p{N}_])[0-9]+\.$/u.test(lead)) return null;
        // Without a word: after a `.` (the members), or what follows a space, a `(`, a `,`, an `=`
        // (the members of an enum, the words after a keyword, the types after `As`).
        const auto = !word && !context.explicit && prev !== "." && prev !== '"';
        if (auto && !(prev === " " || prev === "(" || prev === "," || prev === "=")) return null;
        if (auto && !lead.trim()) return null;
        let items: Item[];
        try {
            items = asks.completions(line.number - 1, context.pos - line.from, auto);
        } catch {
            return null;
        }
        if (!items.length) return null;
        return {
            from,
            options: items.map((i) => completionOption(i, doc)),
            validFor: /^[\p{L}\p{N}_]*$/u,
        };
    };
}

function definition(view: EditorView, pos: number, asks: VbaAsks, goto: (at: VbaLocation) => void): boolean {
    const line = view.state.doc.lineAt(pos);
    let at: VbaLocation | null = null;
    try {
        at = asks.definition(line.number - 1, pos - line.from);
    } catch {
        at = null;
    }
    if (at) goto(at);
    return !!at;
}

/** The VBA of a module of the project, with the compiler's answers; `goto` opens where a name is declared. */
export function vbaLanguage(asks: VbaAsks, goto: (at: VbaLocation) => void): Extension {
    return [
        new LanguageSupport(vbaSyntax, [vbaSyntax.data.of({ autocomplete: vbaCompletions(asks) }), vbaIndent, vbaFold]),
        syntaxHighlighting(vbaHighlight),
        hints(asks, { anchor: (_state, pos) => pos, trigger: /^\(|[(, ]$/ }),
        recasing(() => asks.spellings()),
        Prec.high(
            keymap.of([
                { key: "Enter", run: enter },
                { key: "F12", run: (view) => (definition(view, view.state.selection.main.head, asks, goto), true) },
            ]),
        ),
        EditorView.domEventHandlers({
            mousedown(e, view) {
                if (!(e.ctrlKey || e.metaKey) || e.button !== 0) return false;
                const pos = view.posAtCoords({ x: e.clientX, y: e.clientY });
                if (pos === null) return false;
                if (!definition(view, pos, asks, goto)) return false;
                e.preventDefault();
                return true;
            },
        }),
    ];
}
