    // ---- typing into cells
    //
    // The box typed into is always there, on the active cell: it has the focus while the grid is
    // worked on, so that what is typed (through an input method too), copied and pasted comes to it.

    const ed = el("textarea", "editor");
    const bar = el("textarea", "barinput");
    for (const t of [ed, bar]) {
        t.rows = 1;
        t.wrap = "off";
        t.spellcheck = false;
        t.setAttribute("autocomplete", "off");
    }
    ed.setAttribute("aria-label", T("セル", "Cell"));

    // ---- the formula bar over several lines (its ▾, as Excel for the web's): a formula is laid
    // out there, a call that holds others (or is held by one), of two arguments or more, and
    // longer than the bar is wide, broken into an argument a line, indented. The layout is only
    // shown: the whitespace it put in, and what is more than one space, goes when the formula is
    // entered (`entry.laid`).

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
    // How many characters a line of the bar holds.
    let fxCharW = 0;
    function fxWidth() {
        const fx = $("fx");
        if (!fxCharW) {
            const probe = fx.appendChild(el("span", null, "0".repeat(20)));
            fxCharW = probe.getBoundingClientRect().width / 20 || 7;
            probe.remove();
        }
        return Math.max(20, Math.floor((fx.clientWidth - 16) / fxCharW) - 1);
    }
    const fxOpen = () => $("bar").classList.contains("open");
    // The formula shown in the bar: laid out while it is open.
    const fxShown = (text) => (fxOpen() && /^=/.test(text) ? fxLayout(text, fxWidth()) : text);
    // Where the caret goes in a text laid out again: after as many characters of it that are not
    // the layout's whitespace (and past the indent of the line it then begins).
    function fxCount(text, pos) {
        let n = 0;
        for (const tk of formulaTokens(text)) {
            if (tk.at >= pos) break;
            if (tk.k !== "ws") n += Math.min(tk.t.length, pos - tk.at);
        }
        return n;
    }
    function fxPos(text, n) {
        const toks = formulaTokens(text);
        for (let i = 0; i < toks.length; i++) {
            const tk = toks[i];
            if (tk.k === "ws") continue;
            if (n < tk.t.length) return tk.at + n;
            if (n === tk.t.length) {
                const next = toks[i + 1];
                return next && next.k === "ws" && /\n/.test(next.t) ? next.at + next.t.length : tk.at + n;
            }
            n -= tk.t.length;
        }
        return text.length;
    }
    // The bar as tall as what is typed into it (while it is open).
    function fitBar() {
        if (!fxOpen()) {
            bar.style.height = "";
            return;
        }
        bar.style.height = "auto";
        bar.style.height = `${bar.scrollHeight}px`;
    }
    // The formula typed in the bar laid out again (the caret kept where it was in it).
    function relayBar() {
        if (!entry || entry.where !== "bar" || !fxOpen() || !/^=/.test(bar.value)) return;
        const n = fxCount(bar.value, bar.selectionStart);
        const laid = fxLayout(bar.value, fxWidth());
        entry.laid = true;
        if (laid !== bar.value) {
            bar.value = laid;
            const at = fxPos(laid, n);
            bar.setSelectionRange(at, at);
        }
        fitBar();
    }
    // The ▾ (▴): the bar spread over several lines, or one again. (Kept, and its height.)
    const fxMore = $("fxmore");
    function setFxOpen(open) {
        $("bar").classList.toggle("open", open);
        fxMore.title = open ? T("数式バーを折りたたむ", "Collapse the formula bar") : T("数式バーを展開する", "Expand the formula bar");
        fxMore.setAttribute("aria-label", fxMore.title);
        fxMore.setAttribute("aria-expanded", open ? "true" : "false");
        if (saved.fxh) $("fxbox").style.setProperty("--fxh", `${saved.fxh}px`);
    }
    setFxOpen(!!saved.fxOpen);
    fxMore.addEventListener("mousedown", (e) => e.preventDefault());
    fxMore.addEventListener("click", () => {
        const open = !fxOpen();
        setFxOpen(open);
        remember({ fxOpen: open });
        if (!open && debugging()) {
            setDebug(false);
            remember({ fxDebug: false });
        }
        if (entry && entry.where === "bar") {
            if (open) relayBar();
            else if (entry.laid) {
                const n = fxCount(bar.value, bar.selectionStart);
                bar.value = compactFormula(bar.value);
                const at = fxPos(bar.value, n);
                bar.setSelectionRange(at, at);
                fitBar();
            }
            entryRefs();
            bar.focus();
        } else if (!entry && view && sel) showCell(view.sheet, activeTd && activeTd.cell, sel.ar, sel.ac);
        else if (entry) {
            fitBar();
            entryInput().focus();
        }
    });
    // ---- the formula bar's debugging (its bug button, with a page the editor or the web
    // drew, which works formulas out): the formula of the active cell laid out an argument a
    // line, every call of arguments other than constants broken, and beside the lines, as a
    // debugger shows the values of a line, the value of each argument and what each call gives
    // (and the formula), worked out as if in the cell (`{ type: "debug" }`, answered by the
    // host: `formula_debug.rs`). Names of a LET are worked out with the names before them; what
    // is inside a LAMBDA is not (its parameters have no values). An array shows its first values,
    // and the rest under its triangle.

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

    // The debugging shown, and what was asked for it (the answer to the last question alone is taken).
    let debugAsked = 0;
    let debugShown = null;
    const fxDebug = $("fxdebug");
    const debugging = () => fxDebug.classList.contains("on");
    // The formula of the cell `r`, `c` of `sheet` in the bar, debugged.
    function showDebug(sheet, formula, r, c) {
        const fx = $("fx");
        const { lines, exprs } = debugLines(formula);
        const box = fx.appendChild(el("div", "fxdbg"));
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
        debugShown = { id, slots };
        vscode.postMessage({ type: "debug", id, sheet: sheet.name, at: address(r, c), exprs });
    }
    window.addEventListener("message", (e) => {
        const m = e.data;
        if (!m || m.type !== "debug" || !debugShown || m.id !== debugShown.id) return;
        for (const [slot, i] of debugShown.slots) {
            slot.textContent = "";
            slot.classList.remove("dslot");
            if (m.error) {
                slot.appendChild(el("span", "dv-err", m.error));
                break;
            }
            debugValue((m.values || [])[i], slot);
        }
    });
    if (vscode) {
        fxDebug.hidden = false;
        fxDebug.innerHTML =
            '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m8 2 1.88 1.88"/><path d="M14.12 3.88 16 2"/><path d="M9 7.13v-1a3 3 0 1 1 6 0v1"/><path d="M12 20c-3.3 0-6-2.7-6-6v-3a4 4 0 0 1 4-4h4a4 4 0 0 1 4 4v3c0 3.3-2.7 6-6 6"/><path d="M12 20v-9"/><path d="M6.53 9C4.6 8.8 3 7.1 3 5"/><path d="M6 13H2"/><path d="M3 21c0-2.1 1.7-3.9 3.8-4"/><path d="M20.97 5c0 2.1-1.6 3.8-3.5 4"/><path d="M22 13h-4"/><path d="M17.2 17c2.1.1 3.8 1.9 3.8 4"/></svg>';
    }
    function setDebug(on) {
        fxDebug.classList.toggle("on", on);
        fxDebug.title = on ? T("数式のデバッグを終える", "Stop debugging the formula") : T("数式をデバッグする（引数と戻り値の値を表示）", "Debug the formula (show the values of its arguments and what its calls return)");
        fxDebug.setAttribute("aria-label", fxDebug.title);
        fxDebug.setAttribute("aria-pressed", on ? "true" : "false");
    }
    setDebug(!!saved.fxDebug && !!vscode);
    fxDebug.addEventListener("mousedown", (e) => e.preventDefault());
    fxDebug.addEventListener("click", () => {
        const on = !debugging();
        setDebug(on);
        remember({ fxDebug: on });
        if (on && !fxOpen()) {
            setFxOpen(true);
            remember({ fxOpen: true });
        }
        if (!entry && view && sel) showCell(view.sheet, activeTd && activeTd.cell, sel.ar, sel.ac);
    });

    // (The height dragged to is kept.)
    if (typeof ResizeObserver === "function") {
        new ResizeObserver(() => {
            if (!fxOpen()) return;
            const h = Math.round($("fxbox").getBoundingClientRect().height);
            if (h && h !== saved.fxh) {
                $("fxbox").style.setProperty("--fxh", `${h}px`);
                remember({ fxh: h });
            }
        }).observe($("fxbox"));
    }
    // Text whose characters are formatted (some of them red, bigger, struck through, as Excel
    // formats the characters of a cell typed into): typed into a box that shows them, `red`, in
    // place of `ed`. What it holds is `entry.runs` ([{ t, f }]); the box is drawn from them, and
    // what is typed changes them (the browser's own editing is not let to change the box).
    const red = el("div", "editor rich");
    red.contentEditable = "true";
    red.spellcheck = false;
    red.setAttribute("aria-label", T("セル", "Cell"));
    red.setAttribute("role", "textbox");
    const runsText = (runs) => runs.map((r) => r.t).join("");
    const sameFont = (a, b) => JSON.stringify(a || null) === JSON.stringify(b || null);
    // (Runs of one font are one; runs without text go.)
    function tidyRuns(runs) {
        const out = [];
        for (const r of runs) {
            if (!r.t) continue;
            const last = out[out.length - 1];
            if (last && sameFont(last.f, r.f)) last.t += r.t;
            else out.push({ t: r.t, f: r.f ? { ...r.f } : null });
        }
        return out;
    }
    // The font of the character at `pos` (past the end: the last one's).
    function fontOfChar(runs, pos) {
        let n = 0;
        for (const r of runs) {
            if (pos < n + r.t.length) return r.f;
            n += r.t.length;
        }
        return runs.length ? runs[runs.length - 1].f : null;
    }
    // The font what is typed at `pos` gets, as in Excel: that of the character before it (the
    // first's at the start).
    const fontAt = (runs, pos) => fontOfChar(runs, Math.max(0, pos - 1));
    // `text` (of the font `f`) in place of the characters start..end.
    function spliceRuns(runs, start, end, text, f) {
        const out = [];
        let n = 0;
        let placed = false;
        const put = () => {
            if (!placed && text) out.push({ t: text, f });
            placed = true;
        };
        for (const r of runs) {
            const a = n;
            const b = (n += r.t.length);
            if (b <= start && !(b === start && a === start)) {
                out.push(r);
                continue;
            }
            if (a >= end) {
                put();
                out.push(r);
                continue;
            }
            if (a < start) out.push({ t: r.t.slice(0, start - a), f: r.f });
            put();
            if (b > end) out.push({ t: r.t.slice(end - a), f: r.f });
        }
        put();
        return tidyRuns(out);
    }
    // The characters start..end changed by `change(font)` (the font of the cell for those of it).
    function restyleRuns(runs, start, end, change, base) {
        const out = [];
        let n = 0;
        for (const r of runs) {
            const a = n;
            const b = (n += r.t.length);
            const from = Math.max(a, start) - a;
            const to = Math.min(b, end) - a;
            if (to <= from) {
                out.push(r);
                continue;
            }
            if (from > 0) out.push({ t: r.t.slice(0, from), f: r.f });
            out.push({ t: r.t.slice(from, to), f: change({ ...(r.f || base) }) });
            if (to < r.t.length) out.push({ t: r.t.slice(to), f: r.f });
        }
        return tidyRuns(out);
    }
    // The runs kept as the text changes from `was` to `now` (in a box that does not show them:
    // the formula bar): what is typed gets the font of the character before it.
    function followRuns(runs, was, now) {
        if (was === now) return runs;
        let a = 0;
        while (a < was.length && a < now.length && was[a] === now[a]) a++;
        let z = 0;
        while (z < was.length - a && z < now.length - a && was[was.length - 1 - z] === now[now.length - 1 - z]) z++;
        return spliceRuns(runs, a, was.length - z, now.slice(a, now.length - z), fontAt(runs, a));
    }
    // The font of the active cell, as a run's (what its characters have unless given another).
    function cellFont() {
        const fm = formatAt(sel.ar, sel.ac);
        const book = bookFont(view.sheet);
        const f = { name: fm.font || book.name, size: fm.size || book.size };
        if (fm.b) f.b = true;
        if (fm.i) f.i = true;
        if (fm.u && fm.u !== "none") f.u = fm.u === true ? "single" : fm.u;
        if (fm.st) f.s = true;
        if (fm.color) f.color = fm.color;
        if (fm.va) f.va = fm.va;
        return f;
    }
    // Whether a format given now is the characters' (selected, or to be typed): while the cell
    // itself is typed into, not a formula (whose characters Excel does not format).
    const charTarget = () => !!entry && entry.where === "cell" && !!view && !!sel && !/^=/.test(entryInput().value);

    // ---- the box: where its caret is, as characters of the text
    function richOffset(node, offset) {
        const r = document.createRange();
        r.selectNodeContents(red);
        try {
            r.setEnd(node, offset);
        } catch (x) {
            return 0;
        }
        return r.toString().length;
    }
    function richSel() {
        const s = document.getSelection();
        if (s && s.rangeCount && red.contains(s.anchorNode) && red.contains(s.focusNode)) {
            const a = richOffset(s.anchorNode, s.anchorOffset);
            const b = richOffset(s.focusNode, s.focusOffset);
            return [Math.min(a, b), Math.max(a, b)];
        }
        return entry && entry.sel ? entry.sel.slice() : [0, 0];
    }
    function richPlace(a, b) {
        const len = runsText(entry.runs).length;
        a = Math.max(0, Math.min(a, len));
        b = Math.max(a, Math.min(b === undefined ? a : b, len));
        entry.sel = [a, b];
        const find = (pos) => {
            const walk = document.createTreeWalker(red, NodeFilter.SHOW_TEXT);
            let n = 0;
            let last = null;
            for (let t = walk.nextNode(); t; t = walk.nextNode()) {
                if (pos <= n + t.data.length) return [t, pos - n];
                n += t.data.length;
                last = t;
            }
            return last ? [last, last.data.length] : [red, 0];
        };
        const s = document.getSelection();
        if (!s) return;
        const r = document.createRange();
        r.setStart(...find(a));
        r.setEnd(...find(b));
        s.removeAllRanges();
        s.addRange(r);
    }
    // The box drawn from the runs, its caret at a..b.
    function richDraw(a, b) {
        red.textContent = "";
        const deco = entry.deco || "";
        for (const r of entry.runs) {
            const span = red.appendChild(el("span", null, r.t));
            span.style.cssText = runCss(r.f, deco);
        }
        // (A line break at the end shows a line after it only with something there.)
        if (/\n$/.test(runsText(entry.runs))) red.appendChild(document.createElement("br"));
        if (document.activeElement === red) richPlace(a, b);
        else entry.sel = [a, b === undefined ? a : b];
    }
    // What was typed (in place of start..end): the box drawn again, the rest as after typing.
    function richReplace(start, end, text) {
        const runs = entry.runs;
        text = text.replace(/\r\n?/g, "\n");
        const p = entry.pending;
        const f = p && p.at === start && start === end ? p.f : end > start ? fontOfChar(runs, start) : fontAt(runs, start);
        entry.undo.push({ runs, sel: richSel() });
        entry.redo = [];
        entry.runs = spliceRuns(runs, start, end, text, f);
        entry.pending = null;
        richDraw(start + text.length);
        richTyped();
    }
    // After the text changed: as `ed`'s input.
    function richTyped() {
        const text = runsText(entry.runs);
        // A formula: its characters are not formatted; typed on in the plain box.
        if (/^=/.test(text)) {
            toPlain();
            return;
        }
        entry.point = null;
        $("fx").textContent = text;
        placeEditor();
        entryRefs();
        showMode();
        updateAssist();
    }
    // The box `entryInput` gives while the characters are formatted (as a textarea's).
    const richBox = {
        get value() {
            return entry && entry.runs ? runsText(entry.runs) : "";
        },
        get selectionStart() {
            return richSel()[0];
        },
        get selectionEnd() {
            return richSel()[1];
        },
        setSelectionRange: (a, b) => richPlace(a, b),
        setRangeText: (text, a, b) => richReplace(a, b, text),
        focus: () => red.focus({ preventScroll: true }),
        select: () => richPlace(0, runsText(entry.runs).length),
        dispatchEvent: () => true,
        getBoundingClientRect: () => red.getBoundingClientRect(),
    };
    // The cell typed into in the box of formats (from the plain box, its text and its caret).
    function toRich() {
        const [a, b] = [ed.selectionStart, ed.selectionEnd];
        if (!entry.runs) entry.runs = tidyRuns([{ t: ed.value, f: null }]);
        entry.rich = true;
        entry.undo = entry.undo || [];
        entry.redo = entry.redo || [];
        ed.value = "";
        ed.classList.remove("on");
        placeEditor();
        red.focus({ preventScroll: true });
        richDraw(a, b);
        richPlace(a, b);
    }
    // Back to the plain box (a formula typed), the runs kept for the text that stays.
    function toPlain() {
        const [a, b] = richSel();
        const text = runsText(entry.runs);
        entry.rich = false;
        entry.lastText = text;
        red.classList.remove("on");
        red.textContent = "";
        ed.value = text;
        placeEditor();
        ed.focus({ preventScroll: true });
        ed.setSelectionRange(a, b);
        $("fx").textContent = text;
        entryRefs();
        showMode();
        updateAssist();
    }
    // Ctrl+Z, Ctrl+Y in the box.
    function richHistory(back) {
        const from = back ? entry.undo : entry.redo;
        const to = back ? entry.redo : entry.undo;
        const step = from.pop();
        if (!step) return;
        to.push({ runs: entry.runs, sel: richSel() });
        entry.runs = step.runs;
        richDraw(step.sel[0], step.sel[1]);
        richTyped();
    }
    red.addEventListener("beforeinput", (e) => {
        if (!entry || !entry.rich) {
            e.preventDefault();
            return;
        }
        // (An input method composes in the box; what it gives is taken when it ends.)
        if (e.inputType === "insertCompositionText" || e.isComposing) return;
        e.preventDefault();
        const t = e.inputType;
        if (t === "historyUndo" || t === "historyRedo") {
            richHistory(t === "historyUndo");
            return;
        }
        let [a, b] = richSel();
        const ranges = e.getTargetRanges ? e.getTargetRanges() : [];
        if (ranges.length && red.contains(ranges[0].startContainer)) {
            const x = richOffset(ranges[0].startContainer, ranges[0].startOffset);
            const y = richOffset(ranges[0].endContainer, ranges[0].endOffset);
            [a, b] = [Math.min(x, y), Math.max(x, y)];
        }
        const text = runsText(entry.runs);
        const paste = () => (e.dataTransfer && e.dataTransfer.getData("text/plain")) || "";
        if (t === "insertText" || t === "insertReplacementText") richReplace(a, b, e.data !== null && e.data !== undefined ? e.data : paste());
        else if (t === "insertLineBreak" || t === "insertParagraph") richReplace(a, b, "\n");
        else if (t === "insertFromPaste" || t === "insertFromDrop" || t === "insertFromYank") richReplace(a, b, paste());
        else if (t.startsWith("delete")) {
            if (a === b) {
                // (Without the ranges: a character, a code point whole.)
                if (/Backward/.test(t) && a > 0) a -= a > 1 && /[\uDC00-\uDFFF]/.test(text[a - 1]) ? 2 : 1;
                else if (/Forward/.test(t) && b < text.length) b += /[\uD800-\uDBFF]/.test(text[b]) ? 2 : 1;
            }
            if (a !== b) richReplace(a, b, "");
        }
    });
    let richComposing = null;
    red.addEventListener("compositionstart", () => {
        if (!entry || !entry.rich) return;
        const [a, b] = richSel();
        const p = entry.pending;
        richComposing = { a, b, text: runsText(entry.runs), runs: entry.runs, f: p && p.at === a && a === b ? p.f : b > a ? fontOfChar(entry.runs, a) : fontAt(entry.runs, a) };
    });
    red.addEventListener("input", () => {
        if (!entry || !entry.rich || !richComposing) return;
        $("fx").textContent = red.textContent;
        placeEditor();
    });
    red.addEventListener("compositionend", () => {
        const c = richComposing;
        richComposing = null;
        if (!entry || !entry.rich || !c) return;
        // What was composed: the box's text between what was before and after the characters
        // it replaced.
        const now = richOffsetText();
        const tail = c.text.length - c.b;
        const ok = now.length >= c.a + tail && now.slice(0, c.a) === c.text.slice(0, c.a) && now.slice(now.length - tail) === c.text.slice(c.b);
        entry.undo.push({ runs: c.runs, sel: [c.a, c.b] });
        entry.redo = [];
        if (ok) {
            const typed = now.slice(c.a, now.length - tail);
            entry.runs = spliceRuns(c.runs, c.a, c.b, typed, c.f);
            entry.pending = null;
            richDraw(c.a + typed.length);
        } else {
            entry.runs = followRuns(c.runs, c.text, now);
            richDraw(now.length);
        }
        richTyped();
    });
    // The box's text as it is now (an input method has typed into it).
    function richOffsetText() {
        const r = document.createRange();
        r.selectNodeContents(red);
        return r.toString();
    }
    // Cut: what is selected goes to the clipboard as text, and from the box.
    red.addEventListener("cut", (e) => {
        if (!entry || !entry.rich) return;
        const [a, b] = richSel();
        e.preventDefault();
        if (a === b) return;
        if (e.clipboardData) e.clipboardData.setData("text/plain", runsText(entry.runs).slice(a, b));
        richReplace(a, b, "");
    });
    red.addEventListener("copy", (e) => {
        if (!entry || !entry.rich) return;
        const [a, b] = richSel();
        e.preventDefault();
        if (e.clipboardData && b > a) e.clipboardData.setData("text/plain", runsText(entry.runs).slice(a, b));
    });
    // Where the caret is, kept (a format chosen from the toolbar, which takes the focus, is the
    // characters selected then); a caret moved away loses the format waiting for what is typed.
    document.addEventListener("selectionchange", () => {
        if (!entry || !entry.rich || document.activeElement !== red || richComposing) return;
        entry.sel = richSel();
        if (entry.pending && (entry.sel[0] !== entry.pending.at || entry.sel[1] !== entry.pending.at)) entry.pending = null;
        // (The toolbar shows the font of the characters there.)
        if (!richToolsSoon) {
            richToolsSoon = true;
            requestAnimationFrame(() => {
                richToolsSoon = false;
                if (entry && entry.rich) showTools();
            });
        }
    });
    let richToolsSoon = false;

    // A format given to the characters selected (none selected: to those typed next), as
    // `format(set)` gives it to the cells: false when it is not one of a character's.
    const CHAR_FORMATS = {
        bold: (f, v) => (v ? (f.b = true) : delete f.b),
        italic: (f, v) => (v ? (f.i = true) : delete f.i),
        underline: (f, v) => (v && v !== "none" ? (f.u = v === true ? "single" : v) : delete f.u),
        strike: (f, v) => (v ? (f.s = true) : delete f.s),
        fontName: (f, v) => v && (f.name = v),
        fontSize: (f, v) => v && (f.size = v),
        color: (f, v) => (v ? (f.color = v) : delete f.color),
        superscript: (f, v) => (v ? (f.va = "superscript") : f.va === "superscript" && delete f.va),
        subscript: (f, v) => (v ? (f.va = "subscript") : f.va === "subscript" && delete f.va),
    };
    function formatChars(set) {
        const keys = Object.keys(set);
        if (!keys.length || !keys.every((k) => CHAR_FORMATS[k]) || !charTarget()) return false;
        if (!entry.rich) toRich();
        const [a, b] = document.activeElement === red || !entry.sel ? richSel() : entry.sel;
        const change = (f) => {
            for (const k of keys) CHAR_FORMATS[k](f, set[k]);
            return f;
        };
        const base = cellFont();
        if (a === b) {
            // What is typed here next.
            entry.pending = { at: a, f: change({ ...(entry.pending && entry.pending.at === a ? entry.pending.f : fontAt(entry.runs, a) || base) }) };
        } else {
            entry.undo.push({ runs: entry.runs, sel: [a, b] });
            entry.redo = [];
            entry.runs = restyleRuns(entry.runs, a, b, change, base);
        }
        red.focus({ preventScroll: true });
        richDraw(a, b);
        richPlace(a, b);
        placeEditor();
        showTools();
        return true;
    }
    // The font of the characters a format is given to (the first selected, or what is typed
    // next), as a run's.
    function charFont() {
        if (!entry.rich) return fontAt(tidyRuns([{ t: entryInput().value, f: null }]), 0) || cellFont();
        const [a, b] = document.activeElement === red || !entry.sel ? richSel() : entry.sel;
        if (a === b && entry.pending && entry.pending.at === a) return entry.pending.f;
        return (a === b ? fontAt(entry.runs, a) : fontOfChar(entry.runs, a)) || cellFont();
    }
    // Ctrl+1 while a cell is typed into: "セルの書式設定" of its characters, the フォント page
    // only (as Excel's): for those selected, or those typed next.
    function askCharFont() {
        if (!entry || !charTarget()) return;
        if (!entry.rich) toRich();
        const kept = richSel();
        entry.sel = kept;
        const f = { ...cellFont(), ...charFont() };
        const form = openDialog(T("セルの書式設定", "Format Cells"), "charfont");
        form.appendChild(el("div", "tabs1 tablist")).appendChild(el("span", "on", T("フォント", "Font")));
        const name = field(form, T("フォント名:", "Font:"));
        name.value = f.name || "";
        name.dataset.field = "fontName";
        const styleLine = form.appendChild(el("label"));
        styleLine.appendChild(el("span", "lbl", T("スタイル:", "Font style:")));
        const style = styleLine.appendChild(el("select"));
        for (const [v, label] of [["normal", T("標準", "Regular")], ["italic", T("斜体", "Italic")], ["bold", T("太字", "Bold")], ["boldItalic", T("太字 斜体", "Bold Italic")]]) style.appendChild(el("option", null, label)).value = v;
        style.value = f.b && f.i ? "boldItalic" : f.b ? "bold" : f.i ? "italic" : "normal";
        style.dataset.field = "fontStyle";
        const size = field(form, T("サイズ:", "Size:"), "number");
        size.min = "1";
        size.max = "409";
        size.step = "0.5";
        size.value = String(f.size || 11);
        size.dataset.field = "fontSize";
        const uLine = form.appendChild(el("label"));
        uLine.appendChild(el("span", "lbl", T("下線:", "Underline:")));
        const under = uLine.appendChild(el("select"));
        for (const [v, label] of UNDERLINES) under.appendChild(el("option", null, label)).value = v;
        under.value = f.u || "none";
        under.dataset.field = "underline";
        // 色: the palette's (自動: the cell's color).
        let color = f.color || null;
        const cLine = form.appendChild(el("div", "crow"));
        cLine.appendChild(el("span", "lbl", T("色:", "Color:")));
        const pick = cLine.appendChild(el("button", "pcolor"));
        pick.type = "button";
        pick.dataset.field = "fontColor";
        const swatch = pick.appendChild(el("span", "sw"));
        const label = pick.appendChild(el("span", null));
        const showColor = () => {
            swatch.style.background = color || "#000000";
            label.textContent = color || T("自動", "Automatic");
        };
        showColor();
        pick.addEventListener("click", () =>
            openColors(pick, "color", T("自動", "Automatic"), (c) => {
                color = c;
                showColor();
            }),
        );
        form.appendChild(el("div", "sub", T("文字飾り", "Effects")));
        const strike = check(form, T("取り消し線", "Strikethrough"), !!f.s);
        const sup = check(form, T("上付き", "Superscript"), f.va === "superscript");
        const sub = check(form, T("下付き", "Subscript"), f.va === "subscript");
        sup.addEventListener("change", () => sup.checked && (sub.checked = false));
        sub.addEventListener("change", () => sub.checked && (sup.checked = false));
        const preview = form.appendChild(el("div", "charpreview"));
        const sample = preview.appendChild(el("span", null, T("Aaあぁアァ亜宇", "AaBbCcYyZz")));
        const showSample = () => {
            sample.style.cssText = runCss({
                name: name.value.trim() || f.name,
                size: Math.min(26, +size.value || 11),
                b: /bold/.test(style.value),
                i: /italic/i.test(style.value),
                u: under.value === "none" ? undefined : under.value,
                s: strike.checked,
                color: color || undefined,
                va: sup.checked ? "superscript" : sub.checked ? "subscript" : undefined,
            });
        };
        for (const x of [name, style, size, under, strike, sup, sub]) x.addEventListener("input", showSample);
        pick.addEventListener("click", showSample);
        showSample();
        dialogButtons(form);
        form.cancel = () => {
            closeDialog();
            if (entry) richPlace(kept[0], kept[1]);
        };
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const pt = Number(size.value);
            if (!(pt >= 1 && pt <= 409)) {
                size.setCustomValidity(T("1 から 409 の数値を指定してください", "Enter a number from 1 to 409"));
                size.reportValidity();
                return;
            }
            closeDialog();
            if (!entry) return;
            entry.sel = kept;
            formatChars({
                fontName: name.value.trim() || f.name,
                fontSize: pt,
                bold: /bold/.test(style.value),
                italic: /italic/i.test(style.value),
                underline: under.value,
                color,
                strike: strike.checked,
                superscript: sup.checked,
                subscript: sub.checked && !sup.checked,
            });
        });
        size.addEventListener("input", () => size.setCustomValidity(""));
        name.focus();
        name.select();
    }
    // The runs a cell is entered with (none: plain text).
    function entryRuns(e, text) {
        if (!e.runs || /^=/.test(text)) return null;
        const runs = tidyRuns(e.runs);
        if (runsText(runs) !== text || !runs.some((r) => r.f)) return null;
        return runs.map((r) => (r.f ? { t: r.t, f: r.f } : { t: r.t }));
    }
    // The dialog open (Excel's), and a dialog over it (the format of a conditional format's rule).
    let dialog = null;
    let subDialog = null;
    // (Not while a dialog is open: it keeps the focus.)
    const focusGrid = () => {
        if (dialog) return;
        if (entry && entry.rich) {
            if (document.activeElement !== red) {
                red.focus({ preventScroll: true });
                if (entry.sel) richPlace(entry.sel[0], entry.sel[1]);
            }
        } else if (!entry || entry.where === "cell") ed.focus({ preventScroll: true });
    };
    const onGrid = () => {
        const a = document.activeElement;
        return !a || a === document.body || a === ed || a === red || a === bar || a === $("grid");
    };

    function placeEditor() {
        if (!view || !sel) return;
        const o = ownerOf(sel.ar, sel.ac) || [sel.ar, sel.ac, sel.ar, sel.ac];
        // (In ページ レイアウト, over the cell on its page.)
        const onPage = pagedBox(o[0], o[1]);
        for (const t of [ed, red]) {
            if (onPage ? t.parentNode === onPage.body : homeOf(t) === view.wrap) continue;
            const focused = document.activeElement === t;
            if (onPage) onPage.body.appendChild(t);
            else view.wrap.insertBefore(t, view.refs);
            if (focused) t.focus({ preventScroll: true });
        }
        const b = onPage || boxOf(o[0], o[1], o[2], o[3]);
        if (!b) return;
        const on = !!entry && entry.where === "cell";
        const rich = on && !!entry.rich;
        // (The box typed into: of the characters' formats, or the plain one.)
        const box = rich ? red : ed;
        ed.classList.toggle("on", on && !rich);
        red.classList.toggle("on", rich);
        for (const t of [ed, red]) {
            Object.assign(t.style, { left: `${b.x}px`, top: `${b.y}px`, width: "", height: "", font: "", paddingTop: "", color: "" });
            pinTo(t, onPage ? "" : pinOf(view, b));
        }
        view.selbox.classList.remove("overx", "overy");
        if (!on) return;
        const style = activeTd ? getComputedStyle(activeTd) : null;
        if (style) box.style.font = cssFont(style);
        if (style && rich) box.style.color = style.color;
        // As wide and as tall as what is typed, the cell at least.
        box.style.width = `${b.w + SPX()}px`;
        box.style.width = `${Math.max(b.w + SPX(), box.scrollWidth + 10)}px`;
        // What is typed stands where the cell shows it (at the bottom, unless the cell says
        // otherwise): it does not move when it is entered.
        box.style.paddingTop = "0px";
        box.style.height = "0px";
        const textH = box.scrollHeight;
        const valign = style ? style.verticalAlign : "bottom";
        const room = b.h - textH;
        const pad = room <= 0 || valign === "top" ? 0 : valign === "middle" ? room / 2 : room;
        box.style.paddingTop = `${pad}px`;
        box.style.height = `${pad > 0 ? b.h + SPX() : Math.max(b.h + SPX(), textH + 2)}px`;
        // (Not filled from while typed into: the fill handle is not there.)
        view.fillh.hidden = true;
        // What is typed past the cell runs over the right (bottom) side of its border, as Excel
        // shows it: the border stays on the cell.
        view.selbox.classList.toggle("overx", parseFloat(box.style.width) > b.w + 1);
        view.selbox.classList.toggle("overy", parseFloat(box.style.height) > b.h + 1);
        placePaint();
    }

    // What is typed in a formula, its references in their colors in the cell and in the bar (as
    // Excel colors them while one is typed): a layer over the box typed into, of the same text in
    // the same place, the box's own text not seen (its caret and its selection are).
    const edPaint = el("div", "paint");
    // (The references last painted: painted again as the caret moves, for the parentheses it is at.)
    let lastRefs = [];
    document.addEventListener("selectionchange", () => {
        const a = document.activeElement;
        if (entry && !composing && (a === ed || a === bar)) paintEntry(lastRefs);
    });
    const barPaint = el("div", "paint");
    // While an input method composes, the box shows its own text (the layer would not have it).
    let composing = false;
    function paintEntry(refs) {
        const input = entry && entryInput();
        lastRefs = refs;
        const parens = input && input !== richBox ? parenMarks(input.value, input.selectionStart === input.selectionEnd ? input.selectionStart : null) : [];
        if (entry && entry.where === "cell" && input !== richBox) refSpans($("fx"), input.value, refs, "ref", parens);
        const on = !!input && input !== richBox && !composing && (refs.length > 0 || parens.length > 0);
        for (const t of [ed, bar]) t.classList.toggle("painted", on && t === input);
        const paint = input === bar ? barPaint : edPaint;
        for (const p of [edPaint, barPaint]) if (!on || p !== paint) p.remove();
        if (!on) return;
        if (paint.previousSibling !== input) input.after(paint);
        refSpans(paint, input.value, refs, "", parens);
        placePaint();
    }
    // The layer where the box is, of its font, scrolled as it is.
    function placePaint() {
        const input = entry && entryInput();
        const paint = input === bar ? barPaint : edPaint;
        if (!input || paint.previousSibling !== input) return;
        const s = getComputedStyle(input);
        Object.assign(paint.style, {
            left: `${input.offsetLeft}px`,
            top: `${input.offsetTop}px`,
            width: `${input.offsetWidth}px`,
            height: `${input.offsetHeight}px`,
            padding: s.padding,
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
        // (On the panes frozen, as the box.)
        if (input.dataset.pin) pinTo(paint, input.dataset.pin);
        else pinTo(paint, "");
        paint.scrollLeft = input.scrollLeft;
        paint.scrollTop = input.scrollTop;
    }
    for (const t of [ed, bar]) {
        t.addEventListener("scroll", placePaint);
        t.addEventListener("compositionstart", () => {
            composing = true;
            if (entry) paintEntry([]);
        });
        t.addEventListener("compositionend", () => {
            composing = false;
            if (entry) entryRefs();
        });
    }

    function beginEntry(mode, text, where) {
        if (!editable || busy || !sel || !view) return false;
        if (view.sheet.protection && lockedAt(sel.ar, sel.ac)) {
            showError(PROTECTED);
            return false;
        }
        closeMenu();
        const cell = (activeTd && activeTd.cell) || {};
        const original = cell.f || cell.v || cell.t || "";
        // `point`: the reference being pointed at (clicked, or moved to by the arrows) while a
        // formula is typed: { start, end } in the text, `anchor` and `cur` its corners [r, c].
        entry = { mode, where, original, point: null };
        // The characters' formats of the text edited (not of a text typed over the cell).
        if (text === null && cell.rt && !cell.f) {
            entry.runs = tidyRuns(cell.rt.map((r) => ({ t: r.t, f: r.f || null })));
            entry.originalRuns = JSON.stringify(entry.runs);
            entry.lastText = runsText(entry.runs);
        }
        entry.undo = [];
        entry.redo = [];
        entry.deco = activeTd ? activeTd.style.textDecoration || "" : "";
        if (entry.deco === "none") entry.deco = "";
        if (text === null) text = original;
        const fx = $("fx");
        fx.textContent = "";
        if (where === "bar") {
            fx.appendChild(bar);
            // (Open, a formula laid out.)
            if (fxOpen() && /^=/.test(text)) {
                text = fxLayout(text, fxWidth());
                entry.laid = true;
            }
            bar.value = text;
            fitBar();
            bar.focus();
            bar.setSelectionRange(text.length, text.length);
        } else {
            fx.textContent = text;
            reveal(sel.ar, sel.ac);
            if (entry.runs && entry.runs.some((r) => r.f)) {
                ed.value = "";
                entry.rich = true;
                placeEditor();
                red.focus({ preventScroll: true });
                richDraw(text.length);
                richPlace(text.length);
                placeEditor();
            } else {
                // (What an input method is composing in the box stays as it is.)
                if (ed.value !== text) ed.value = text;
                placeEditor();
                ed.focus({ preventScroll: true });
                ed.setSelectionRange(text.length, text.length);
            }
        }
        document.body.classList.add("typing");
        entryRefs();
        placeList();
        placeCard();
        showMode();
        return true;
    }

    function endEntry() {
        const was = entry;
        // (Typed while another sheet was shown to point at its cells: back to the sheet of the
        // cell typed into.)
        if (was && was.home && view && view.sheet !== was.home) {
            draw(was.home);
            return;
        }
        entry = null;
        richComposing = null;
        red.classList.remove("on");
        red.textContent = "";
        if (was && was.rich && document.activeElement === red) ed.focus({ preventScroll: true });
        closeAssist();
        showMode();
        ed.value = "";
        bar.remove();
        bar.style.height = "";
        paintEntry([]);
        document.body.classList.remove("typing");
        if (view && sel) paint(false);
        focusGrid();
    }
    const cancelEntry = endEntry;

    // Enters what was typed: `how` is { move: [rows, columns] } (Enter, Tab), { fill: true }
    // (Ctrl+Enter: into every cell of the selection) or null (the cell is left by the mouse).
    function commit(how) {
        let e = entry;
        if (!e || !sel) return;
        // (Entered while another sheet is shown: into the cell of its own sheet.)
        if (e.home && view.sheet !== e.home) {
            const b = entryInput();
            showEntryOn(e.home, b.value, b.selectionStart, b.selectionStart);
            e = entry;
        }
        const box = entryInput();
        let text = box.value;
        // (Laid out in the bar: as it is without the layout; as it was when only that changed.)
        if (e.laid && box === bar) {
            text = compactFormula(text);
            if (text === compactFormula(e.original)) text = e.original;
        }
        // What the rule of the cell (データの入力規則) says of it, as Excel checks it: a value it
        // does not allow is asked about (再試行: typed on; キャンセル: undone); one worked out by
        // the editor (a formula, a rule of a formula) is checked there, after it is entered.
        const rule = listAt(sel.ar, sel.ac);
        const verdict = rule && rule.showError && text !== e.original ? judge(rule, text) : null;
        if (verdict === "no") {
            askRefused(rule, (answer) => {
                if (answer === "enter") enter(e, how, text, false);
                else if (answer === "retry") {
                    box.focus();
                    box.select();
                } else cancelEntry();
            });
            return;
        }
        enter(e, how, text, verdict === "editor" && rule.errorStyle === "stop");
    }
    // Enters `text` (`validate`: the editor checks it against the cell's rule).
    function enter(e, how, text, validate) {
        if (!sel || !view) return;
        const fill = !!(how && how.fill) && (!single(sel) || areas.length > 0);
        const at = address(sel.ar, sel.ac);
        const ranges = fill ? allAreas().map(rangeText) : [at];
        const sheet = view.sheet.name;
        // The characters' formats, and whether they changed.
        if (e.runs && e.where === "bar") e.runs = followRuns(e.runs, e.lastText, text);
        const runs = entryRuns(e, text);
        const runsChanged = JSON.stringify(runs ? tidyRuns(runs.map((r) => ({ t: r.t, f: r.f || null }))) : null) !== (e.originalRuns || "null");
        const [ar, ac] = [sel.ar, sel.ac];
        endEntry();
        if (how && how.move) move(how.move[0], how.move[1], false);
        if (text === e.original && !fill && !runsChanged) return;
        const ops = ranges.map((range) => (text === "" ? { op: "clear", sheet, range } : runs ? { op: "set", sheet, range, text, runs } : { op: "set", sheet, range, text }));
        if (!fill && text !== "") tableEntry(ops, ar, ac, text);
        if (validate && text !== "") ops.push({ op: "validate", sheet, range: at });
        // A line break typed (Alt+Enter) into a cell that does not wrap its text turns on 折り返して
        // 全体を表示する, as Excel does.
        const v = view.sheet;
        const css = (c) => (c.s ? v.styles[c.s] : "");
        const mine = cellOf(ar, ac);
        let myCss = mine ? css(mine) : cssOf(v, ar, ac, null);
        const breaks = !fill && /[\r\n]/.test(text);
        const merged = (v.merges || []).some(([r1, c1, r2, c2]) => ar >= r1 && ar <= r2 && ac >= c1 && ac <= c2);
        if (breaks && !/pre-wrap/.test(myCss)) {
            ops.push({ op: "format", sheet, range: at, set: { wrap: true } });
            myCss += "white-space:pre-wrap;";
        }
        // A row Excel fits (not given a height by hand) fits to the fonts of the characters too,
        // and to the lines of the text the cell wraps (not a merged cell's).
        if ((runs || (breaks && !merged)) && !(v.protection && !(v.protection.allow || {}).formatRows)) {
            const cells = (v.cells || []).filter((c) => c.r === ar && !(c.c === ac));
            let px = merged ? fitOfRuns(v, myCss, runs) : fitOfCell(v, myCss, runs, text, ac, phoneticShown(mine) && mine.ph);
            for (const c of cells) px = Math.max(px, fitOfCell(v, css(c), c.rt, c.t, c.c, phoneticShown(c) && c.ph));
            if (!(v.customRows || []).includes(ar) && height(v, ar) > 0 && px > height(v, ar)) ops.push({ op: "fit", sheet, rows: [[ar, px]] });
        }
        // (A formula the editor cannot read: typed on, as Excel goes back to it after its
        // message, `retype`.)
        if (postEdit(ops) && !fill && /^[=+\-]/.test(text)) retype = { sheet: v, r: ar, c: ac, text, where: e.where === "bar" ? "bar" : "cell" };
    }

    // What Excel does to a table when a cell is typed into (オートコレクトの「テーブルに新しい行と
    // 列を含める」「数式をテーブルに入力して集計列を作成する」): typed in the row just below it
    // (without a row of totals) or the column just right of it, the table grows over it (the
    // calculated columns go on into the new row: `tableResize`); a formula typed into a column
    // of the table whose other rows are empty fills the whole column.
    function tableEntry(ops, r, c, text) {
        const sheet = view.sheet.name;
        for (const t of view.sheet.tables || []) {
            const [r1, c1, r2, c2] = t.ref;
            const first = r1 + (t.header ? 1 : 0);
            const last = r2 - (t.totals || 0);
            const ref = (a, b, x, y) => `${address(a, b)}:${address(x, y)}`;
            if (r === r2 + 1 && !t.totals && c >= c1 && c <= c2) {
                // (Grown first: then what was typed takes the place of a calculated column's
                // formula in that cell.)
                ops.unshift({ op: "tableResize", sheet, table: t.name, range: ref(r1, c1, r2 + 1, c2) });
                return;
            }
            if (c === c2 + 1 && r >= r1 && r <= last) {
                // (A formula in a row of data: the new column is a calculated one.)
                if (text.startsWith("=") && r >= first) {
                    let empty = true;
                    for (let y = first; y <= last && empty; y++) if (y !== r && view.filled.has(y * KEY + c)) empty = false;
                    if (empty) ops[0].range = ref(first, c, last, c);
                }
                ops.push({ op: "tableResize", sheet, table: t.name, range: ref(r1, c1, r2, c2 + 1) });
                return;
            }
            if (text.startsWith("=") && c >= c1 && c <= c2 && r >= first && r <= last && last > first) {
                let empty = true;
                for (let y = first; y <= last && empty; y++) if (y !== r && view.filled.has(y * KEY + c)) empty = false;
                if (empty) ops[0].range = ref(first, c, last, c);
                return;
            }
        }
    }
    // A reference to cells of a table as Excel puts it into a formula pointed at (構造化参照):
    // cells of the row the formula is typed into, of the same table, `[@列]`; all the rows of
    // data of columns, `テーブル[列]` (without the table's name inside it). Null: an A1 one.
    function structuredRef(a, b, kind) {
        if (kind && kind !== "cells" || !sel) return null;
        const [y1, y2] = [Math.min(a[0], b[0]), Math.max(a[0], b[0])];
        const [x1, x2] = [Math.min(a[1], b[1]), Math.max(a[1], b[1])];
        // (A name with what a reference cannot hold as it is in brackets of its own; ' [ ] # are
        // written after a ' .)
        const quote = (n) => String(n).replace(/['#[\]]/g, "'$&");
        const plain = (n) => /^[\p{L}\p{N}_]+$/u.test(n);
        for (const t of view.sheet.tables || []) {
            const [r1, c1, r2, c2] = t.ref;
            if (x1 < c1 || x2 > c2 || !t.names) continue;
            const first = r1 + (t.header ? 1 : 0);
            const last = r2 - (t.totals || 0);
            const n1 = t.names[x1 - c1];
            const n2 = t.names[x2 - c1];
            if (n1 === undefined || n2 === undefined) continue;
            const inside = sel.ar >= r1 && sel.ar <= r2 && sel.ac >= c1 && sel.ac <= c2;
            // (From outside the table, in the same row: with the table's name.)
            if (y1 === y2 && y1 === sel.ar && y1 >= first && y1 <= last) {
                const name = inside ? "" : t.name;
                if (x1 === x2) return name + (plain(n1) ? `[@${quote(n1)}]` : `[@[${quote(n1)}]]`);
                return `${name}[@[${quote(n1)}]:[${quote(n2)}]]`;
            }
            if (y1 === first && y2 === last && last >= first) {
                const cols = x1 === x2 ? `[${quote(n1)}]` : `[[${quote(n1)}]:[${quote(n2)}]]`;
                return (inside ? "" : t.name) + cols;
            }
        }
        return null;
    }

    ed.addEventListener("input", () => {
        if (!entry) {
            // The first character typed starts an entry that replaces the cell's content.
            if (!beginEntry("enter", ed.value, "cell")) ed.value = "";
            return;
        }
        // Typing ends the pointing.
        entry.point = null;
        if (entry.runs) {
            entry.runs = followRuns(entry.runs, entry.lastText || "", ed.value);
            entry.lastText = ed.value;
        }
        $("fx").textContent = ed.value;
        placeEditor();
        entryRefs();
        showMode();
        updateAssist();
    });
    bar.addEventListener("input", (e) => {
        if (!entry) return;
        entry.point = null;
        // (A call opened or closed, an argument begun, something pasted: laid out again.)
        if ((e.inputType === "insertText" && /[(),]/.test(e.data || "")) || e.inputType === "insertFromPaste") relayBar();
        fitBar();
        entryRefs();
        showMode();
        updateAssist();
    });
    // The caret moved: the arguments it is in.
    for (const t of [ed, bar]) {
        t.addEventListener("click", () => entry && updateAssist());
        t.addEventListener("keyup", (e) => {
            if (entry && /^(ArrowLeft|ArrowRight|Home|End)$/.test(e.key)) updateAssist();
        });
    }
    ed.addEventListener("compositionstart", () => {
        if (!entry && !beginEntry("enter", ed.value, "cell")) ed.blur();
    });
    $("fx").addEventListener("mousedown", (e) => {
        if (!editable || busy || !sel || e.target === bar) return;
        e.preventDefault();
        if (entry && entry.where === "cell") {
            // Goes on in the bar (the characters' formats follow what is typed there).
            const text = entryInput().value;
            if (entry.rich) {
                entry.rich = false;
                entry.lastText = text;
                red.classList.remove("on");
                red.textContent = "";
            }
            entry.where = "bar";
            entry.mode = "edit";
            ed.value = "";
            placeEditor();
            $("fx").textContent = "";
            $("fx").appendChild(bar);
            bar.value = text;
            relayBar();
            fitBar();
            bar.focus();
            entryRefs();
        } else if (!entry) {
            beginEntry("edit", null, "bar");
        }
    });

    // ---- formulas typed: pointing at cells (a click, a drag, the arrows), F4, the references

    const entryInput = () => (entry && entry.where === "bar" ? bar : entry && entry.rich ? richBox : ed);
    // A reference may be pointed at: in a formula, after an operator, a parenthesis or a comma.
    function pointable() {
        if (!entry || !view) return false;
        const input = entryInput();
        const text = input.value;
        if (!/^[=+-]/.test(text)) return false;
        if (entry.point) return true;
        if (input.selectionStart !== input.selectionEnd) return false;
        return /[=(,+\-*/^&<>:;\s]$/.test(text.slice(0, input.selectionStart));
    }
    // The text of a reference from the corner a to the corner b ([r, c]); `kind`: cells, rows, cols.
    function refText(a, b, kind) {
        const [r1, r2] = [Math.min(a[0], b[0]), Math.max(a[0], b[0])];
        const [c1, c2] = [Math.min(a[1], b[1]), Math.max(a[1], b[1])];
        if (kind === "rows") return `${r1 + 1}:${r2 + 1}`;
        if (kind === "cols") return `${colName(c1)}:${colName(c2)}`;
        // A merged cell whole.
        const o1 = ownerOf(r1, c1) || [r1, c1, r1, c1];
        const o2 = ownerOf(r2, c2) || [r2, c2, r2, c2];
        const [x1, y1, x2, y2] = [Math.min(o1[0], o2[0]), Math.min(o1[1], o2[1]), Math.max(o1[2], o2[2]), Math.max(o1[3], o2[3])];
        return x1 === x2 && y1 === y2 ? address(x1, y1) : `${address(x1, y1)}:${address(x2, y2)}`;
    }
    function pointTo(anchor, cur, kind) {
        const input = entryInput();
        let p = entry.point;
        if (!p) {
            const at = input.selectionStart;
            p = entry.point = { start: at, end: at };
        }
        const away = awayPrefix();
        const text = away ? away + refText(anchor, cur, kind || "cells") : structuredRef(anchor, cur, kind) || refText(anchor, cur, kind || "cells");
        input.setRangeText(text, p.start, p.end, "end");
        Object.assign(p, { end: p.start + text.length, anchor, cur, kind: kind || "cells" });
        if (entry.where === "cell") $("fx").textContent = input.value;
        placeEditor();
        entryRefs();
        showMode();
        updateAssist();
    }
    // ---- a reference to a cell of another sheet, as Excel makes it: the tab of another sheet
    // clicked while a formula is typed shows that sheet with the formula in the bar, the
    // sheet's name put where the reference goes ("=SUM(Sheet2!"); its cells clicked (dragged,
    // pointed at with the arrows) go in with it ("Sheet2!B3:C4"). Enter (Tab, Ctrl+Enter)
    // enters the formula into the cell it was typed into, on its own sheet, which is shown
    // again; Esc too goes back there. The tab of that sheet clicked: its cells again, without
    // the sheet's name.

    // The name of the sheet shown before a reference typed while another sheet is shown.
    const awayPrefix = () => (entry && entry.home && view && view.sheet !== entry.home ? sheetPrefix(view.sheet.name) : "");
    // The tab of `sheet` clicked: true when the formula being typed goes on with it shown.
    function pointAway(sheet) {
        if (!entry || !view || sheet === view.sheet || !pointable()) return false;
        const input = entryInput();
        const text = input.value;
        if (!entry.home) entry.home = view.sheet;
        // (The reference pointed at on the sheet left gives way to the name of this one.)
        const p = entry.point || { start: input.selectionStart, end: input.selectionEnd };
        const prefix = sheet === entry.home ? "" : sheetPrefix(sheet.name);
        const value = text.slice(0, p.start) + prefix + text.slice(p.end);
        showEntryOn(sheet, value, p.start, p.start + prefix.length);
        if (prefix) entry.point = { start: p.start, end: p.start + prefix.length };
        return true;
    }
    // `sheet` shown with the formula being typed in the bar (`value`, the caret from `start` to
    // `end`); draw drops what is typed: it is put back.
    function showEntryOn(sheet, value, start, end) {
        const kept = entry;
        draw(sheet);
        entry = Object.assign(kept, { where: "bar", rich: false, point: null });
        const fx = $("fx");
        fx.textContent = "";
        fx.appendChild(bar);
        bar.value = value;
        fitBar();
        bar.focus();
        bar.setSelectionRange(end, end);
        document.body.classList.add("typing");
        entryRefs();
        showMode();
        updateAssist();
    }

    // The references of what is typed, as boxes in their colors; the one pointed at dashed.
    // (In the cell and in the bar, the references in the same colors.)
    function entryRefs() {
        if (!view || !entry) return;
        view.refs.textContent = "";
        const text = entryInput().value;
        const refs = /^[=+-]/.test(text) ? colorRefs(view.sheet, text, references(text), entry.home) : [];
        const p = entry.point;
        const ref = p && refs.find((r) => r.start === p.start && r.end === p.end);
        if (ref && ref.box) ref.box.classList.add("pointing");
        paintEntry(refs);
    }
    // F4: the reference at the caret, $ by $ (A1, $A$1, A$1, $A1).
    function toggleAbsolute() {
        const input = entryInput();
        const text = input.value;
        if (!/^[=+-]/.test(text)) return;
        const at = input.selectionStart;
        const refs = references(text);
        const ref = refs.find((r) => at >= r.start && at <= r.end) || refs.filter((r) => r.end <= at).pop();
        if (!ref) return;
        const part = text.slice(ref.start, ref.end);
        const bang = part.lastIndexOf("!");
        const head = part.slice(0, bang + 1);
        const ends = part.slice(bang + 1).split(":").map((t) => /^(\$?)([A-Z]*)(\$?)([0-9]*)$/.exec(t));
        if (ends.some((m) => !m)) return;
        const [m] = ends;
        let state;
        if (m[2] && m[4]) {
            // Both: column and row; next as Excel goes round.
            const now = `${m[1] ? 1 : 0}${m[3] ? 1 : 0}`;
            state = { "00": [1, 1], "11": [0, 1], "01": [1, 0], "10": [0, 0] }[now];
        } else {
            const abs = m[2] ? !!m[1] : !!m[3];
            state = [abs ? 0 : 1, abs ? 0 : 1];
        }
        const body = ends.map((e) => `${e[2] && state[0] ? "$" : ""}${e[2]}${e[4] && state[1] ? "$" : ""}${e[4]}`).join(":");
        const next = head + body;
        input.setRangeText(next, ref.start, ref.end, "end");
        if (entry.point && entry.point.start === ref.start) entry.point.end = ref.start + next.length;
        if (entry.where === "cell") $("fx").textContent = input.value;
        placeEditor();
        entryRefs();
    }

    // ---- formulas typed: the functions (and names) that begin with what is typed, and the
    // arguments of the function the caret is in, as Excel shows them

    const FUNCTIONS = (data.functions || []).map(([name, sig, desc]) => ({ name, sig, desc }));
    const byName = new Map(FUNCTIONS.map((f) => [f.name, f]));
    // The values arguments take, by `FUNCTION:index` of the argument: [[value, what it means]].
    const CHOICES = data.fnChoices || {};
    const fnlist = el("div", "fnlist");
    const fnhint = el("div", "fnhint");
    fnlist.hidden = fnhint.hidden = true;
    document.body.append(fnlist, fnhint);
    // The list shown: { items: [{ name, fn, sig, desc }], at (the one chosen), start, end (of the word) }.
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
    function updateAssist() {
        if (!entry || !view || !FUNCTIONS.length) return closeAssist();
        const input = entryInput();
        const text = input.value;
        if (!/^[=+-]/.test(text) || input.selectionStart !== input.selectionEnd) return closeAssist();
        const caret = input.selectionStart;
        const scan = scanFormula(text.slice(0, caret));
        const r = entryInput().getBoundingClientRect();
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
            for (const n of namesOf(view.sheet)) if (n.name.toUpperCase().startsWith(up)) items.push({ name: n.name, fn: false, desc: n.ref });
        }
        if (items.length) {
            const was = assist && assist.items[assist.at] && assist.items[assist.at].name;
            const at = Math.max(0, items.findIndex((x) => x.name === was));
            assist = { items, at, start, end: caret };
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
        if (!a || !entry) return;
        const item = a.items[a.at];
        const input = entryInput();
        // (Before the ( of a call already there, as RAND|(: the name alone, the caret past the ( .)
        const paren = input.value[a.end] === "(";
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
            drawList((entry.where === "bar" ? bar : ed).getBoundingClientRect());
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

