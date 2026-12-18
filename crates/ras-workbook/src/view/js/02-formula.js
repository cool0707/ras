    // ---- formulas typed: what every box a formula is typed in has, the formula bar's and the
    // dialogs' (条件付き書式, データの入力規則, 名前の定義, 名前の管理: `formulaField`): the layout
    // over several lines, the debugging, the functions and names that complete what is typed and
    // the arguments of the call the caret is in.

    // ---- formulas laid out over several lines (the formula bar's ▾, as Excel for the web's,
    // and the boxes of the dialogs): a formula is laid out there, a call that holds others (or
    // is held by one), of two arguments or more, and longer than the box is wide, broken into an
    // argument a line, indented. The layout is only shown: the whitespace it put in, and what is
    // more than one space, goes when the formula is entered (`entry.laid`, `formulaField`).

    const FX_INDENT = "    ";
    // A formula as tokens: { k: "atom" } (a string, a quoted name, [...] of a table, {...} of an
    // array, kept as they are), { k: "ws" } (whitespace), { k: "ch" } (any other character).
    function formulaTokens(text) {
        const out = [];
        let i = 0;
        while (i < text.length) {
            const ch = text[i];
            let j = i + 1;
            let k = "ch";
            if (ch === '"' || ch === "'") {
                k = "atom";
                while (j < text.length) {
                    if (text[j] !== ch) j++;
                    else if (text[j + 1] === ch) j += 2;
                    else {
                        j++;
                        break;
                    }
                }
            } else if (ch === "[" || ch === "{") {
                k = "atom";
                const close = ch === "[" ? "]" : "}";
                let depth = 1;
                while (j < text.length && depth > 0) {
                    const c = text[j];
                    if (ch === "[" && c === "'") j += 2;
                    else if (ch === "{" && c === '"') {
                        j++;
                        while (j < text.length && !(text[j] === '"' && text[j + 1] !== '"')) j += text[j] === '"' ? 2 : 1;
                        j++;
                    } else {
                        if (c === ch) depth++;
                        else if (c === close) depth--;
                        j++;
                    }
                }
            } else if (/\s/.test(ch)) {
                k = "ws";
                while (j < text.length && /\s/.test(text[j])) j++;
            }
            j = Math.min(j, text.length);
            out.push({ k, t: text.slice(i, j), at: i });
            i = j;
        }
        return out;
    }
    const isCh = (tk, set) => !!tk && tk.k === "ch" && set.includes(tk.t);
    // The formula as it is entered: the whitespace next to an operator, a parenthesis or a comma
    // (and at its ends) out, the rest one space (an intersection's).
    function compactFormula(text) {
        if (!/^=/.test(text)) return text;
        const toks = formulaTokens(text);
        return toks
            .map((tk, i) => {
                if (tk.k !== "ws") return tk.t;
                const [prev, next] = [toks[i - 1], toks[i + 1]];
                return !prev || !next || isCh(prev, "(,;+-*/^&=<>:") || isCh(next, "),;+-*/^&=<>:%") ? "" : " ";
            })
            .join("");
    }
    // The formula laid out for a bar of `width` characters.
    function fxLayout(text, width) {
        if (!/^=/.test(text)) return text;
        // (What is typed keeps its spaces; only those at the places of the layout go.)
        const toks = formulaTokens(text).filter((tk, i, all) => {
            if (tk.k !== "ws") return true;
            const [prev, next] = [all[i - 1], all[i + 1]];
            return !(isCh(prev, "(,") || isCh(next, "),") || !next);
        });
        // The calls: { parts: [text | group] }, a group { args: [seq], closed }.
        const root = { parts: [] };
        const stack = [];
        let seq = root;
        let group = null;
        const put = (t) => {
            const last = seq.parts.length - 1;
            if (typeof seq.parts[last] === "string") seq.parts[last] += t;
            else seq.parts.push(t);
        };
        for (const tk of toks) {
            if (isCh(tk, "(")) {
                const g = { args: [{ parts: [] }], closed: false };
                seq.parts.push(g);
                stack.push([seq, group]);
                group = g;
                seq = g.args[0];
            } else if (group && isCh(tk, ",")) {
                seq = { parts: [] };
                group.args.push(seq);
            } else if (group && isCh(tk, ")")) {
                group.closed = true;
                [seq, group] = stack.pop();
            } else put(tk.k === "ws" && /\n/.test(tk.t) ? " " : tk.t);
        }
        const flatSeq = (s) => s.parts.map((p) => (typeof p === "string" ? p : flatGroup(p))).join("");
        const flatGroup = (g) => `(${g.args.map(flatSeq).join(",")}${g.closed ? ")" : ""}`;
        const nests = (s) => s.parts.some((p) => typeof p !== "string");
        function lay(s, depth, col, inside) {
            let out = "";
            for (const p of s.parts) {
                if (typeof p === "string") {
                    out += p;
                    col += p.length;
                    continue;
                }
                const breaks = p.args.length >= 2 && (inside || p.args.some(nests)) && col + flatGroup(p).length > width;
                out += "(";
                col++;
                if (!breaks) {
                    p.args.forEach((a, i) => {
                        if (i) {
                            out += ",";
                            col++;
                        }
                        const r = lay(a, depth, col, true);
                        out += r.out;
                        col = r.col;
                    });
                    if (p.closed) {
                        out += ")";
                        col++;
                    }
                    continue;
                }
                const pad = FX_INDENT.repeat(depth + 1);
                p.args.forEach((a, i) => {
                    const r = lay(a, depth + 1, pad.length, true);
                    out += `\n${pad}${r.out}${i < p.args.length - 1 ? "," : ""}`;
                    col = r.col + 1;
                });
                if (p.closed) {
                    out += `\n${FX_INDENT.repeat(depth)})`;
                    col = depth * FX_INDENT.length + 1;
                }
            }
            return { out, col };
        }
        return lay(root, 0, 0, false).out;
    }


    // ---- the debugging of a formula (the bar's bug button, a box's), with a page the editor or
    // the web drew, which works formulas out: the formula laid out an argument a line, every call
    // of arguments other than constants broken, and beside the lines, as a debugger shows the
    // values of a line, the value of each argument and what each call gives (and the formula),
    // worked out as if in the cell (`{ type: "debug" }`, answered by the host:
    // `formula_debug.rs`). Names of a LET are worked out with the names before them; what is
    // inside a LAMBDA is not (its parameters have no values). An array shows its first values,
    // and the rest under its triangle.

    const BUG_ICON =
        '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m8 2 1.88 1.88"/><path d="M14.12 3.88 16 2"/><path d="M9 7.13v-1a3 3 0 1 1 6 0v1"/><path d="M12 20c-3.3 0-6-2.7-6-6v-3a4 4 0 0 1 4-4h4a4 4 0 0 1 4 4v3c0 3.3-2.7 6-6 6"/><path d="M12 20v-9"/><path d="M6.53 9C4.6 8.8 3 7.1 3 5"/><path d="M6 13H2"/><path d="M3 21c0-2.1 1.7-3.9 3.8-4"/><path d="M20.97 5c0 2.1-1.6 3.8-3.5 4"/><path d="M22 13h-4"/><path d="M17.2 17c2.1.1 3.8 1.9 3.8 4"/></svg>';
    const DEBUG_PREVIEW = 5;
    const isConstant = (t) => /^\s*(-?\d+(\.\d*)?(E[+-]?\d+)?%?|"(?:[^"]|"")*"|TRUE|FALSE)?\s*$/i.test(t);
    // The lines of the formula, and the parts to work out: { lines: [{ text, notes: [{ i, name }] }],
    // exprs: [formula] } (`i`: the part's place in exprs; `name`: the call it is what of).
    function debugLines(text) {
        const toks = formulaTokens(compactFormula(text));
        const root = { parts: [] };
        const stack = [];
        let seq = root;
        let group = null;
        const put = (t) => {
            const last = seq.parts.length - 1;
            if (typeof seq.parts[last] === "string") seq.parts[last] += t;
            else seq.parts.push(t);
        };
        for (const tk of toks) {
            if (isCh(tk, "(")) {
                const g = { args: [{ parts: [] }], closed: false };
                seq.parts.push(g);
                stack.push([seq, group]);
                group = g;
                seq = g.args[0];
            } else if (group && isCh(tk, ",")) {
                seq = { parts: [] };
                group.args.push(seq);
            } else if (group && isCh(tk, ")")) {
                group.closed = true;
                [seq, group] = stack.pop();
            } else put(tk.t);
        }
        const flatSeq = (s) => s.parts.map((p) => (typeof p === "string" ? p : flatGroup(p))).join("");
        const flatGroup = (g) => `(${g.args.map(flatSeq).join(",")}${g.closed ? ")" : ""}`;
        const lines = [{ text: "", notes: [] }];
        const exprs = [];
        const index = new Map();
        const part = (t, ctx) => {
            const key = `=${ctx.length ? `LET(${ctx.join(",")},${t})` : t}`;
            if (!index.has(key)) {
                index.set(key, exprs.length);
                exprs.push(key);
            }
            return index.get(key);
        };
        const cur = () => lines[lines.length - 1];
        const note = (n) => {
            const notes = cur().notes;
            if (!notes.some((x) => x.i === n.i)) notes.push(n);
        };
        function lay(s, depth, ctx, off) {
            for (const p of s.parts) {
                if (typeof p === "string") {
                    cur().text += p;
                    continue;
                }
                const m = /([\p{L}_][\p{L}\p{N}_.]*)$/u.exec(cur().text);
                const name = m ? m[1] : "";
                const upper = name.toUpperCase().replace(/^_XLFN\./, "");
                if (!p.closed || p.args.every((a) => isConstant(flatSeq(a)))) {
                    cur().text += flatGroup(p);
                    continue;
                }
                // A call of no other calls (SUM(A1:A10)): kept on its line, the values of its
                // arguments (named by their text) and what it gives beside it.
                if (p.args.every((a) => a.parts.every((x) => typeof x === "string"))) {
                    cur().text += flatGroup(p);
                    if (off || upper === "LAMBDA") continue;
                    const ctxHere = ctx;
                    p.args.forEach((a, i) => {
                        const t = flatSeq(a);
                        if (upper === "LET" ? i % 2 === 1 || i === p.args.length - 1 : true) {
                            if (!isConstant(t)) note({ i: part(t, ctxHere), label: t });
                        }
                    });
                    note({ i: part(name + flatGroup(p), ctx), name: name || "( )" });
                    continue;
                }
                const inner = off || upper === "LAMBDA";
                const let_ = upper === "LET";
                const pad = FX_INDENT.repeat(depth + 1);
                const bound = [];
                cur().text += "(";
                p.args.forEach((a, i) => {
                    lines.push({ text: pad, notes: [] });
                    const t = flatSeq(a);
                    const ctxHere = let_ ? ctx.concat(bound) : ctx;
                    lay(a, depth + 1, ctxHere, inner);
                    const aName = let_ && i % 2 === 0 && i < p.args.length - 1;
                    if (!inner && !aName && !isConstant(t)) note({ i: part(t, ctxHere) });
                    if (let_ && i % 2 === 1) bound.push(flatSeq(p.args[i - 1]), t);
                    if (i < p.args.length - 1) cur().text += ",";
                });
                lines.push({ text: `${FX_INDENT.repeat(depth)})`, notes: [] });
                if (!off) note({ i: part(name + flatGroup(p), ctx), name: name || "( )" });
            }
        }
        lay(root, 0, [], false);
        const whole = compactFormula(text).replace(/^=/, "");
        if (whole) {
            const i = part(whole, []);
            if (!lines.some((l) => l.notes.some((n) => n.i === i))) cur().notes.push({ i, name: "=" });
        }
        return { lines, exprs };
    }

    // A value as a debugger shows it: { text } of a few spans, an array's first values, the
    // rest under the triangle.
    // A text cut at `n` characters (… after it).
    const clipText = (t, n) => ([...t].length > n ? `${[...t].slice(0, n - 1).join("")}…` : t);
    function debugValue(v, into) {
        // (A long text cut: 24 characters alone, 10 in an array's first values, 200 opened; the
        // whole of it on the mouse. A chip longer than its room is cut too, …: `.dchip`.)
        let room = 24;
        const one = (x) => {
            if (x === null || x === undefined) return el("span", "dv-empty", T("(空)", "(empty)"));
            if (typeof x === "number") return el("span", "dv-num", String(Number(x.toPrecision(15))));
            if (typeof x === "string") {
                const s = el("span", "dv-str", `"${clipText(x, room)}"`);
                if ([...x].length > room) s.title = x;
                return s;
            }
            if (typeof x === "boolean") return el("span", "dv-bool", x ? "TRUE" : "FALSE");
            if (x.e) return el("span", "dv-err", x.e);
            return el("span", "dv-empty", "?");
        };
        if (!v || typeof v !== "object" || !Array.isArray(v.a)) return into.appendChild(one(v));
        const { rows, cols, a } = v;
        const wrap = into.appendChild(el("span", "dv-arr"));
        const head = wrap.appendChild(el("span", "dv-head"));
        head.appendChild(el("span", "dv-tri"));
        head.appendChild(el("span", "dv-size", rows === 1 || cols === 1 ? `(${rows * cols})` : `(${rows}×${cols})`));
        const line = rows === 1 || cols === 1;
        const items = line ? (rows === 1 ? a[0] || [] : a.map((r) => r[0])) : a;
        const preview = head.appendChild(el("span", "dv-preview"));
        room = 10;
        preview.append("[");
        items.slice(0, DEBUG_PREVIEW).forEach((x, k) => {
            if (k) preview.append(", ");
            if (line) preview.appendChild(one(x));
            else {
                preview.append("[");
                x.slice(0, DEBUG_PREVIEW).forEach((y, j) => {
                    if (j) preview.append(", ");
                    preview.appendChild(one(y));
                });
                if (cols > DEBUG_PREVIEW) preview.append(", …");
                preview.append("]");
            }
        });
        if ((line ? rows * cols : rows) > DEBUG_PREVIEW) preview.append(", …");
        preview.append("]");
        // (Opened: the values one a line, a table for two dimensions.)
        head.addEventListener("mousedown", (e) => {
            e.preventDefault();
            e.stopPropagation();
            const open = wrap.classList.toggle("open");
            const chip = wrap.closest(".dchip");
            if (chip) chip.classList.toggle("open", open);
            let more = wrap.querySelector(":scope > .dv-more");
            if (!open) {
                if (more) more.remove();
                return;
            }
            more = wrap.appendChild(el("div", "dv-more"));
            room = 200;
            if (line) {
                items.forEach((x, k) => {
                    const row = more.appendChild(el("div", "dv-item"));
                    row.appendChild(el("span", "dv-key", `${k + 1}: `));
                    row.appendChild(one(x));
                });
            } else {
                const table = more.appendChild(el("table", "dv-table"));
                const tr = table.appendChild(el("tr"));
                tr.appendChild(el("th"));
                for (let j = 0; j < cols; j++) tr.appendChild(el("th", null, String(j + 1)));
                a.forEach((r, k) => {
                    const row = table.appendChild(el("tr"));
                    row.appendChild(el("th", null, String(k + 1)));
                    for (const y of r) row.appendChild(el("td")).appendChild(one(y));
                });
            }
            const shown = line ? items.length : a.length;
            const all = line ? rows * cols : rows;
            if (shown < all) more.appendChild(el("div", "dv-key", T(`…ほか ${all - shown} 件`, `… ${all - shown} more`)));
        });
        return wrap;
    }

    // What was asked of the host, by its id: the slots of the values ([slot, index]); and the
    // last asked for each box shown in (only the answer to it is taken).
    let debugAsked = 0;
    const debugSlots = new Map();
    const debugOf = new WeakMap();
    // The formula `formula` of the cell `r`, `c` of `sheet` debugged, its lines put into `into`.
    function showFormulaDebug(into, sheet, formula, r, c) {
        const { lines, exprs } = debugLines(formula);
        const box = into.appendChild(el("div", "fxdbg"));
        const slots = [];
        for (const l of lines) {
            const row = box.appendChild(el("div", "dl"));
            // (A long string of the formula cut, as the values.)
            const code = row.appendChild(el("span", "dc", l.text.replace(/"(?:[^"]|"")*"/g, (m) => ([...m].length > 26 ? `${clipText(m.slice(0, -1), 24)}"` : m))));
            if (code.textContent !== l.text) code.title = l.text.trim();
            if (!l.notes.length) continue;
            const vals = row.appendChild(el("span", "dvals"));
            for (const n of l.notes) {
                const chip = vals.appendChild(el("span", "dchip"));
                if (n.name) chip.appendChild(el("span", "dname", n.name === "=" ? "=" : `${n.name} →`));
                else if (n.label) chip.appendChild(el("span", "dname", `${clipText(n.label, 24)} =`)).title = n.label;
                const slot = chip.appendChild(el("span", "dslot", "…"));
                slots.push([slot, n.i]);
            }
        }
        const id = ++debugAsked;
        if (debugOf.has(into)) debugSlots.delete(debugOf.get(into));
        debugOf.set(into, id);
        debugSlots.set(id, slots);
        vscode.postMessage({ type: "debug", id, sheet: sheet.name, at: address(r, c), exprs });
        return box;
    }
    window.addEventListener("message", (e) => {
        const m = e.data;
        if (!m || m.type !== "debug" || !debugSlots.has(m.id)) return;
        const slots = debugSlots.get(m.id);
        debugSlots.delete(m.id);
        for (const [slot, i] of slots) {
            slot.textContent = "";
            slot.classList.remove("dslot");
            if (m.error) {
                slot.appendChild(el("span", "dv-err", m.error));
                break;
            }
            debugValue((m.values || [])[i], slot);
        }
    });

    // ---- the functions (and names) that begin with what is typed, and the arguments of the
    // function the caret is in, as Excel shows them (in the box `assist.input`)

    const FUNCTIONS = (data.functions || []).map(([name, sig, desc]) => ({ name, sig, desc }));
    const byName = new Map(FUNCTIONS.map((f) => [f.name, f]));
    // The values arguments take, by `FUNCTION:index` of the argument: [[value, what it means]].
    const CHOICES = data.fnChoices || {};
    const fnlist = el("div", "fnlist");
    const fnhint = el("div", "fnhint");
    fnlist.hidden = fnhint.hidden = true;
    document.body.append(fnlist, fnhint);
    // The list shown: { items: [{ name, fn, sig, desc }], at (the one chosen), start, end (of the
    // word), input (the box) }.
    let assist = null;
    function closeAssist() {
        assist = null;
        fnlist.hidden = fnhint.hidden = true;
    }
    // What the text before the caret is: outside strings, the word being typed and the calls
    // still open ([{ name, arg }], the innermost last).
    function scanFormula(before) {
        const calls = [];
        let inString = false;
        let word = "";
        let wordStart = 0;
        for (let i = 0; i < before.length; i++) {
            const ch = before[i];
            if (inString) {
                if (ch === '"') inString = false;
                continue;
            }
            if (ch === '"') {
                inString = true;
                word = "";
                continue;
            }
            if (/[\p{L}\p{N}_.]/u.test(ch)) {
                if (!word) wordStart = i;
                word += ch;
                continue;
            }
            if (ch === "(") calls.push({ name: word.toUpperCase(), arg: 0, at: i + 1 });
            else if (ch === ")") calls.pop();
            else if (ch === "," && calls.length) {
                calls[calls.length - 1].arg++;
                calls[calls.length - 1].at = i + 1;
            }
            // ("{" "}" of array constants: commas there are not arguments.)
            else if (ch === "{") calls.push({ name: "{", arg: 0 });
            else if (ch === "}" && calls.length && calls[calls.length - 1].name === "{") calls.pop();
            word = "";
        }
        return { inString, word, wordStart, calls };
    }
    // The text of a box (a formula box's as it is typed: `formulaField`).
    const typedText = (input) => (input.fxRaw ? input.fxRaw() : input.value);
    // The list and the arguments for what is typed in `input` (a formula of `sheet`).
    function assistFor(input, sheet) {
        if (!FUNCTIONS.length || !sheet) return closeAssist();
        const text = typedText(input);
        if (!/^[=+-]/.test(text) || input.selectionStart !== input.selectionEnd) return closeAssist();
        const caret = input.selectionStart;
        const scan = scanFormula(text.slice(0, caret));
        const r = input.getBoundingClientRect();
        // The functions (then the names) that begin with the word, unless it is a reference
        // or a number, or follows a sheet's name.
        const w = scan.word;
        const prev = text[scan.wordStart - 1] || "";
        const items = [];
        // The values the argument the caret is in takes (MATCH's 1, 0, -1…), while it is empty
        // or begins one of them: in place of the functions.
        const inCall = [...scan.calls].reverse().find((c) => c.name !== "{");
        const choices = !scan.inString && inCall && CHOICES[`${inCall.name.replace(/^_XLFN\./, "")}:${inCall.arg}`];
        let start = scan.wordStart;
        if (choices && scan.calls[scan.calls.length - 1] === inCall) {
            const typed = text.slice(inCall.at, caret);
            const lead = typed.length - typed.trimStart().length;
            const so = typed.trim().toUpperCase();
            if (!/^[\p{L}\p{N}_."-]/u.test(text[caret] || "")) {
                for (const [value, what] of choices) if (value.toUpperCase().startsWith(so)) items.push({ name: value, fn: false, choice: true, desc: what });
                start = inCall.at + lead;
            }
        }
        if (!items.length && !scan.inString && w && /^[\p{L}_]/u.test(w) && prev !== "!" && prev !== "$" && !/^[A-Z]{1,3}\d+$/i.test(w) && caret === scan.wordStart + w.length && !/^[\p{L}\p{N}_.]/u.test(text[caret] || "")) {
            const up = w.toUpperCase();
            for (const f of FUNCTIONS) if (f.name.startsWith(up)) items.push({ name: f.name, fn: true, desc: f.desc });
            for (const n of namesOf(sheet)) if (n.name.toUpperCase().startsWith(up)) items.push({ name: n.name, fn: false, desc: n.ref });
        }
        if (items.length) {
            const was = assist && assist.items[assist.at] && assist.items[assist.at].name;
            const at = Math.max(0, items.findIndex((x) => x.name === was));
            assist = { items, at, start, end: caret, input };
            drawList(r);
        } else {
            assist = null;
            fnlist.hidden = true;
        }
        // The arguments of the innermost call to a function.
        const call = [...scan.calls].reverse().find((c) => c.name !== "{");
        const f = call && byName.get(call.name.replace(/^_XLFN\./, ""));
        if (f && !scan.inString) {
            fnhint.textContent = "";
            const m = /^([^(]*)\((.*)\)$/.exec(f.sig);
            const args = m ? splitArgs(m[2]) : [];
            fnhint.appendChild(document.createTextNode(`${m ? m[1] : f.name}(`));
            // Past the last named argument of a function that takes more: the last named one.
            const named = args.filter((a) => a !== "...");
            const current = call.arg < named.length ? call.arg : args.includes("...") ? named.length - 1 : -1;
            args.forEach((a, i) => {
                if (i) fnhint.appendChild(document.createTextNode(", "));
                const span = fnhint.appendChild(el("span", i === current ? "on" : null, a));
                span.title = a;
            });
            fnhint.appendChild(document.createTextNode(")"));
            fnhint.hidden = false;
            Object.assign(fnhint.style, { left: `${Math.max(0, r.left)}px`, top: `${r.bottom + 2}px` });
            if (!fnlist.hidden) fnlist.style.top = `${r.bottom + 4 + fnhint.offsetHeight}px`;
        } else {
            fnhint.hidden = true;
        }
    }
    // The arguments of a signature, split at the commas outside brackets.
    function splitArgs(list) {
        const out = [];
        let depth = 0;
        let cur = "";
        for (const ch of list) {
            if (ch === "[" || ch === "(") depth++;
            if (ch === "]" || ch === ")") depth--;
            if (ch === "," && depth === 0) {
                out.push(cur.trim());
                cur = "";
            } else cur += ch;
        }
        if (cur.trim()) out.push(cur.trim());
        return out;
    }
    function drawList(r) {
        fnlist.textContent = "";
        const shown = assist.items.slice(0, 200);
        // (As Excel for the web lists them: the description of the one chosen beside it; a
        // value's meaning beside each.)
        shown.forEach((item, i) => {
            const row = fnlist.appendChild(el("div", i === assist.at ? "item on" : "item"));
            row.appendChild(el("span", item.fn ? "fx" : item.choice ? "cv" : "nm", item.fn ? "fx" : item.choice ? "" : T("名", "N")));
            row.appendChild(el("span", "name", item.name));
            if (item.choice || (i === assist.at && item.desc)) row.appendChild(el("span", "what", item.desc));
            row.addEventListener("mousedown", (e) => {
                e.preventDefault();
                assist.at = i;
                complete();
            });
        });
        fnlist.hidden = false;
        Object.assign(fnlist.style, { left: `${Math.max(0, r.left)}px`, top: `${r.bottom + (fnhint.hidden ? 2 : 4 + fnhint.offsetHeight)}px` });
        const row = fnlist.querySelector(".item.on");
        if (row) row.scrollIntoView({ block: "nearest" });
    }
    // Tab (or a click): the function chosen, with its parenthesis, in place of the word.
    function complete() {
        const a = assist;
        if (!a) return;
        const item = a.items[a.at];
        const input = a.input;
        // (Before the ( of a call already there, as RAND|(: the name alone, the caret past the ( .)
        const paren = typedText(input)[a.end] === "(";
        const text = item.fn && !paren ? `${item.name}(` : item.name;
        input.setRangeText(text, a.start, a.end, "end");
        if (item.fn && paren) {
            const at = a.start + text.length + 1;
            input.setSelectionRange(at, at);
        }
        input.dispatchEvent(new Event("input"));
    }
    // The keys of the list while it is open: true when one was taken.
    function assistKey(e) {
        if (!assist) return false;
        if (e.key === "ArrowDown" || e.key === "ArrowUp") {
            assist.at = Math.max(0, Math.min(assist.items.length - 1, assist.at + (e.key === "ArrowDown" ? 1 : -1)));
            assist.chosen = true;
            drawList(assist.input.getBoundingClientRect());
            return true;
        }
        // (Enter as Tab once one was chosen with the arrows; else it enters the cell, as in Excel.)
        if (e.key === "Tab" || (e.key === "Enter" && assist.chosen && !e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey)) {
            complete();
            return true;
        }
        if (e.key === "Escape") {
            assist = null;
            fnlist.hidden = true;
            return true;
        }
        return false;
    }

    // ---- a box a formula is typed in (of a dialog: 条件付き書式, データの入力規則, 名前): a
    // textarea `input` (put where it goes) with what the formula bar has: the formula laid out
    // over several lines as it grows longer than the box, its references and parentheses in
    // colors, the functions and names that complete what is typed and the arguments of the call
    // the caret is in, and its debugging (its bug button: the values worked out as if in the
    // cell `opts.cell()`, [r, c], of `opts.sheet()`; the active cell of the sheet shown when
    // they are not given). Its `value` is the formula as it is entered (without the layout);
    // Enter submits its form.
    const FIELD_LINES = 10;
    const textareaValue = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value");
    let fieldDebug = null;
    function formulaField(input, opts) {
        opts = opts || {};
        const raw = () => textareaValue.get.call(input);
        const setRaw = (v) => textareaValue.set.call(input, v);
        const isFormula = () => /^=/.test(raw());
        const sheetOf = () => (opts.sheet ? opts.sheet() : view && view.sheet);
        input.fxRaw = raw;
        input.rows = 1;
        input.wrap = "off";
        input.spellcheck = false;
        input.setAttribute("autocomplete", "off");
        input.classList.add("fxfield");
        const wrap = el("span", "fxwrap");
        input.parentNode.insertBefore(wrap, input);
        wrap.appendChild(input);
        const paint = el("div", "paint");
        // How many characters a line holds (of the box's font).
        let charW = 0;
        const width = () => {
            if (!charW) {
                const ctx = document.createElement("canvas").getContext("2d");
                ctx.font = getComputedStyle(input).font;
                charW = ctx.measureText("0".repeat(20)).width / 20 || 7;
            }
            const s = getComputedStyle(input);
            return Math.max(20, Math.floor((input.clientWidth - parseFloat(s.paddingLeft) - parseFloat(s.paddingRight)) / charW) - 1);
        };
        // As tall as its lines (FIELD_LINES at most, then scrolled).
        const fit = () => {
            input.style.height = "auto";
            const s = getComputedStyle(input);
            const line = parseFloat(s.lineHeight) || 16;
            const pad = parseFloat(s.paddingTop) + parseFloat(s.paddingBottom) + parseFloat(s.borderTopWidth) + parseFloat(s.borderBottomWidth);
            const lines = raw().split("\n").length;
            input.style.height = lines > 1 ? `${Math.min(lines, FIELD_LINES) * line + pad}px` : "";
            input.style.overflowY = lines > FIELD_LINES ? "auto" : "hidden";
        };
        // Laid out again (the caret kept where it was in it).
        const relay = () => {
            if (isFormula() && input.clientWidth) {
                const focused = document.activeElement === input;
                const n = fxCount(raw(), input.selectionStart);
                const laid = fxLayout(raw(), width());
                if (laid !== raw()) {
                    setRaw(laid);
                    if (focused) {
                        const at = fxPos(laid, n);
                        input.setSelectionRange(at, at);
                    }
                }
            }
            fit();
            draw();
        };
        // Its references and parentheses in colors: a layer over it, of its font.
        const draw = () => {
            const text = raw();
            const on = /^[=+-]/.test(text) && input.isConnected;
            const refs = on ? references(text) : [];
            const colors = new Map();
            for (const ref of refs) {
                const key = `${ref.sheet || ""}!${ref.area.join(",")}`;
                if (!colors.has(key)) colors.set(key, REF_COLORS[colors.size % REF_COLORS.length]);
                ref.color = colors.get(key);
            }
            const caret = document.activeElement === input && input.selectionStart === input.selectionEnd ? input.selectionStart : null;
            const parens = on ? parenMarks(text, caret) : [];
            const shown = refs.length > 0 || parens.length > 0;
            input.classList.toggle("painted", shown);
            if (!shown) {
                paint.remove();
                return;
            }
            if (paint.previousSibling !== input) input.after(paint);
            refSpans(paint, text, refs, "", parens);
            paintOver(paint, input);
        };
        // The debugging, over the box while it has the focus (its bug button on).
        let pop = null;
        let timer = 0;
        const hideDebug = () => {
            clearTimeout(timer);
            if (pop) pop.remove();
            pop = null;
        };
        const showDebugOf = () => {
            clearTimeout(timer);
            if (!bug || !bug.classList.contains("on") || document.activeElement !== input || !isFormula() || !sheetOf()) return hideDebug();
            const cell = opts.cell ? opts.cell() : sel ? [sel.ar, sel.ac] : [0, 0];
            if (!pop) pop = document.body.appendChild(el("div", "fxfielddbg"));
            pop.textContent = "";
            showFormulaDebug(pop, sheetOf(), input.value, cell[0], cell[1]);
            const r = wrap.getBoundingClientRect();
            Object.assign(pop.style, { left: `${Math.max(4, r.left)}px`, width: `${Math.max(240, r.width)}px` });
            pop.style.top = `${Math.max(4, r.top - pop.offsetHeight - 4)}px`;
        };
        const laterDebug = () => {
            clearTimeout(timer);
            if (bug && bug.classList.contains("on")) timer = setTimeout(showDebugOf, 300);
        };
        let bug = null;
        if (vscode) {
            bug = wrap.appendChild(el("button", "fxbug"));
            bug.type = "button";
            bug.tabIndex = -1;
            bug.innerHTML = BUG_ICON;
            const mark = (on) => {
                bug.classList.toggle("on", on);
                bug.title = on ? T("数式のデバッグを終える", "Stop debugging the formula") : T("数式をデバッグする（引数と戻り値の値を表示）", "Debug the formula (show the values of its arguments and what its calls return)");
                bug.setAttribute("aria-label", bug.title);
                bug.setAttribute("aria-pressed", on ? "true" : "false");
            };
            mark(fieldDebug === null ? !!saved.fieldDebug : fieldDebug);
            bug.addEventListener("mousedown", (e) => e.preventDefault());
            bug.addEventListener("click", (e) => {
                e.preventDefault();
                e.stopPropagation();
                fieldDebug = !bug.classList.contains("on");
                remember({ fieldDebug });
                mark(fieldDebug);
                input.focus();
                showDebugOf();
            });
        }
        Object.defineProperty(input, "value", {
            configurable: true,
            get: () => (/\n/.test(raw()) ? compactFormula(raw()) : raw()),
            set: (v) => {
                setRaw(v);
                relay();
            },
        });
        const sheetNow = () => sheetOf();
        input.addEventListener("input", (e) => {
            // (A call opened or closed, an argument begun, something pasted: laid out again.)
            if ((e.inputType === "insertText" && /[(),]/.test(e.data || "")) || e.inputType === "insertFromPaste" || !e.inputType) relay();
            else {
                fit();
                draw();
            }
            assistFor(input, sheetNow());
            laterDebug();
        });
        input.addEventListener("focus", () => {
            relay();
            showDebugOf();
        });
        input.addEventListener("blur", () => {
            if (assist && assist.input === input) closeAssist();
            hideDebug();
            draw();
        });
        input.addEventListener("scroll", () => paintOver(paint, input));
        input.addEventListener("click", () => {
            assistFor(input, sheetNow());
            draw();
        });
        input.addEventListener("keyup", (e) => {
            if (/^(ArrowLeft|ArrowRight|ArrowUp|ArrowDown|Home|End)$/.test(e.key)) {
                if (!assist || assist.input !== input) assistFor(input, sheetNow());
                draw();
            }
        });
        input.addEventListener("keydown", (e) => {
            if (assist && assist.input === input && assistKey(e)) {
                e.preventDefault();
                e.stopPropagation();
                return;
            }
            if (e.key === "Enter" && e.altKey) {
                e.preventDefault();
                input.setRangeText("\n", input.selectionStart, input.selectionEnd, "end");
                input.dispatchEvent(new Event("input"));
            } else if (e.key === "Enter" && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
                // (As a box of one line: its form submitted.)
                e.preventDefault();
                if (input.form) input.form.requestSubmit();
            }
        });
        if (typeof ResizeObserver === "function") {
            let w = 0;
            new ResizeObserver(() => {
                if (input.clientWidth && input.clientWidth !== w) {
                    w = input.clientWidth;
                    relay();
                }
            }).observe(input);
        }
        relay();
        return input;
    }
    // A formula box (`formulaField`) put into `into`, holding `value`.
    function formulaBox(into, value, opts) {
        const input = into.appendChild(el("textarea"));
        formulaField(input, opts);
        input.value = value || "";
        return input;
    }
    // The layer of colors `paint` where the box `input` is, of its font, scrolled as it is
    // (`borders`: as thick as the box's, for a box that has them).
    function paintOver(paint, input, borders = true) {
        if (paint.previousSibling !== input) return;
        const s = getComputedStyle(input);
        Object.assign(paint.style, {
            left: `${input.offsetLeft}px`,
            top: `${input.offsetTop}px`,
            width: `${input.offsetWidth}px`,
            height: `${input.offsetHeight}px`,
            padding: s.padding,
            ...(borders ? { borderWidth: s.borderWidth, borderStyle: "solid", borderColor: "transparent", boxSizing: "border-box" } : {}),
            fontFamily: s.fontFamily,
            fontSize: s.fontSize,
            fontWeight: s.fontWeight,
            fontStyle: s.fontStyle,
            lineHeight: s.lineHeight,
            letterSpacing: s.letterSpacing,
            textAlign: s.textAlign,
            whiteSpace: s.whiteSpace,
            overflowWrap: s.overflowWrap,
        });
        paint.scrollLeft = input.scrollLeft;
        paint.scrollTop = input.scrollTop;
    }
