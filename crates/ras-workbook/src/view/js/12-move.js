    // ---- the selection's border dragged: the cells moved there (Ctrl: copied), as in Excel;
    // with Shift, put in between the cells where the gray I-beam is (the edge of the cell under
    // the mouse nearest to it), those there going down (right) to make room: 切り取ったセルの挿入
    // (the cells left close up after them), with Ctrl コピーしたセルの挿入

    let moving = null;
    // The pointer on the border of the cells selected (not on the fill handle).
    function onBorder(e) {
        if (!editable || busy || !view || !sel || areas.length || selected || entry || sel.kind !== "cells") return false;
        const tl = tdAt(sel.r1, sel.c1);
        const br = tdAt(sel.r2, sel.c2);
        if (!tl || !br) return false;
        const [a, b] = [tl.getBoundingClientRect(), br.getBoundingClientRect()];
        const [x, y] = [e.clientX, e.clientY];
        const near = 3;
        if (x < a.left - near || x > b.right + near || y < a.top - near || y > b.bottom + near) return false;
        // The fill handle's corner is the fill handle's.
        if (x > b.right - 8 && y > b.bottom - 8) return false;
        return x <= a.left + near || x >= b.right - near || y <= a.top + near || y >= b.bottom - near;
    }
    function beginMove(e, hit) {
        moving = { r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c2, dr: hit.r - sel.r1, dc: hit.c - sel.c1, to: [sel.r1, sel.c1], copy: false };
        moveTo(e);
    }
    function moveTo(e) {
        const m = moving;
        const hit = hitOf(document.elementFromPoint(e.clientX, e.clientY));
        if (hit && hit.kind === "cells") {
            const s = view.sheet;
            m.to = [Math.max(0, Math.min(s.maxRows - 1 - (m.r2 - m.r1), hit.r - m.dr)), Math.max(0, Math.min(s.maxCols - 1 - (m.c2 - m.c1), hit.c - m.dc))];
        }
        m.copy = e.ctrlKey || e.metaKey;
        m.insert = e.shiftKey ? insertPlace(e, hit, m) || m.insert : null;
        const box = view.fillbox;
        box.classList.add("moving");
        if (m.insert) {
            // The I-beam: along the edge the cells go in at, as long as them.
            const { down, r, c } = m.insert;
            const [h, w] = [m.r2 - m.r1, m.c2 - m.c1];
            const b = down ? boxOf(Math.max(r - 1, 0), c, Math.max(r - 1, 0), c + w) : boxOf(r, Math.max(c - 1, 0), r + h, Math.max(c - 1, 0));
            box.hidden = !b;
            box.classList.add("inserting");
            box.classList.toggle("across", !down);
            if (b) {
                const t = 5 * SPX();
                const edge = down ? (r === 0 ? b.y : b.y + b.h) : c === 0 ? b.x : b.x + b.w;
                if (down) Object.assign(box.style, { left: `${b.x}px`, top: `${edge - t / 2}px`, width: `${b.w + SPX()}px`, height: `${t}px` });
                else Object.assign(box.style, { left: `${edge - t / 2}px`, top: `${b.y}px`, width: `${t}px`, height: `${b.h + SPX()}px` });
            }
            pinTo(box, pinOf(view, b));
        } else {
            box.classList.remove("inserting", "across");
            const b = boxOf(m.to[0], m.to[1], m.to[0] + m.r2 - m.r1, m.to[1] + m.c2 - m.c1);
            box.hidden = !b;
            if (b) Object.assign(box.style, { left: `${b.x}px`, top: `${b.y}px`, width: `${b.w + SPX()}px`, height: `${b.h + SPX()}px` });
            pinTo(box, pinOf(view, b));
        }
        document.body.classList.toggle("copying", m.copy);
    }
    function endMove() {
        const m = moving;
        moving = null;
        document.body.classList.remove("copying");
        if (!view) return;
        view.fillbox.hidden = true;
        view.fillbox.classList.remove("moving", "inserting", "across");
        if (m.insert) return insertMoved(m);
        const [r, c] = m.to;
        if (r === m.r1 && c === m.c1) return;
        const sheet = view.sheet.name;
        const from = m.r1 === m.r2 && m.c1 === m.c2 ? address(m.r1, m.c1) : `${address(m.r1, m.c1)}:${address(m.r2, m.c2)}`;
        const [h, w] = [m.r2 - m.r1, m.c2 - m.c1];
        const go = () => {
            setSel(areaSel(r, c, r + h, c + w), false);
            postEdit([{ op: m.copy ? "copy" : "move", sheet, from, fromSheet: sheet, to: address(r, c) }]);
        };
        // Moved over cells with content (outside the cells moved): asked first, as Excel asks.
        let filled = false;
        for (let y = r; y <= r + h && !filled; y++)
            for (let x = c; x <= c + w; x++) {
                const own = y >= m.r1 && y <= m.r2 && x >= m.c1 && x <= m.c2;
                if (!own && view.filled.has(y * KEY + x)) {
                    filled = true;
                    break;
                }
            }
        if (filled && !m.copy) askReplace(go);
        else go();
    }
    // Where cells dragged with Shift go in: the edge of the cell under the mouse nearest to it
    // (its top or bottom: in between the rows, those below going down; its left or right: in
    // between the columns, those right going right), the cells as wide (high) as those dragged
    // from where the mouse holds them. { down, r, c }: the cell the first of them goes to.
    function insertPlace(e, hit, m) {
        if (!hit || hit.kind !== "cells") return null;
        const td = tdAt(hit.r, hit.c);
        if (!td) return null;
        const b = td.getBoundingClientRect();
        const d = { top: e.clientY - b.top, bottom: b.bottom - e.clientY, left: e.clientX - b.left, right: b.right - e.clientX };
        const near = Object.keys(d).reduce((a, k) => (d[k] < d[a] ? k : a));
        const s = view.sheet;
        const clamp = (x, hi) => Math.max(0, Math.min(hi, x));
        if (near === "top" || near === "bottom") return { down: true, r: hit.r + (near === "bottom" ? 1 : 0), c: clamp(hit.c - m.dc, s.maxCols - 1 - (m.c2 - m.c1)) };
        return { down: false, r: clamp(hit.r - m.dr, s.maxRows - 1 - (m.r2 - m.r1)), c: hit.c + (near === "right" ? 1 : 0) };
    }
    // The cells dragged with Shift put in: room made where they go (insert, the cells there
    // going down or right), the cells moved (copied) into it, and where they were closed up
    // (delete, the cells after them coming up or left), one edit as Excel makes it.
    function insertMoved(m) {
        const { down, r, c } = m.insert;
        const [h, w] = [m.r2 - m.r1, m.c2 - m.c1];
        const sheet = view.sheet.name;
        const text = (r1, c1, r2, c2) => (r1 === r2 && c1 === c2 ? address(r1, c1) : `${address(r1, c1)}:${address(r2, c2)}`);
        // The cells dragged, after the room made for them: down (right) as far, when they are
        // in the same columns (rows) below (right of) it. Partly in them: Excel cannot either.
        let [r1, c1] = [m.r1, m.c1];
        const [lo, hi, at, from, size] = down ? [c, c + w, r, m.r1, h] : [r, r + h, c, m.c1, w];
        const [mlo, mhi] = down ? [m.c1, m.c2] : [m.r1, m.r2];
        const crosses = mlo <= hi && mhi >= lo;
        const same = mlo === lo && mhi === hi;
        // (Along the cells themselves, or at their edges: they stay where they are.)
        if (same && at > from && at <= from + size) return;
        if (same && !m.copy && (at === from || at === from + size + 1)) return;
        if (crosses && !same && (at <= from + size || !m.copy)) {
            showError(T("この操作は、一部だけが重なるセルには使用できません。", "This operation cannot be done on cells that partly overlap."));
            return;
        }
        if (same && at <= from) {
            if (down) r1 += h + 1;
            else c1 += w + 1;
        }
        const dragged = text(r1, c1, r1 + h, c1 + w);
        const ops = [
            { op: "insert", sheet, range: text(r, c, r + h, c + w), shift: down ? "down" : "right" },
            { op: m.copy ? "copy" : "move", sheet, from: dragged, fromSheet: sheet, to: address(r, c) },
        ];
        let [tr, tc] = [r, c];
        if (!m.copy) {
            ops.push({ op: "delete", sheet, range: dragged, shift: down ? "up" : "left" });
            // (Where they went, after the cells closed up: up (left) as far, past them.)
            if (same && from < at) {
                if (down) tr -= h + 1;
                else tc -= w + 1;
            }
        }
        setSel(areaSel(tr, tc, tr + h, tc + w), false);
        postEdit(ops);
    }
    function askReplace(then) {
        closeDialog();
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("div", "msg", T("ここには既にデータがあります。置き換えますか?", "There's already data here. Do you want to replace it?")));
        const buttons = form.appendChild(el("div", "buttons"));
        const ok = buttons.appendChild(el("button", "ok", "OK"));
        ok.type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", closeDialog);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            then();
        });
        ok.focus();
    }

    // ---- the fill handle: the cells selected, drawn out over the cells next to them

    let filling = null;
    // The cells the handle is drawn out to: [r1, c1, r2, c2], along the way the mouse went further.
    function fillTarget(e) {
        const f = filling;
        const hit = hitOf(document.elementFromPoint(e.clientX, e.clientY));
        if (!hit || hit.kind !== "cells") return f.to;
        const down = Math.abs(e.clientY - f.y) >= Math.abs(e.clientX - f.x);
        if (down) return [Math.min(f.r1, hit.r), f.c1, Math.max(f.r2, hit.r), f.c2];
        return [f.r1, Math.min(f.c1, hit.c), f.r2, Math.max(f.c2, hit.c)];
    }
    // What the fill puts in the cell it is drawn out to (shown by the mouse, as Excel shows it):
    // the same series the workbook continues (`autofill` in patch.rs), for the first cell across
    // the end of the fill. null: nothing to show (a formula, an empty cell, the cells drawn in).
    const fillTip = el("div", "sizetip filltip");
    function numbered(text) {
        const m = /^([\s\S]*?)([0-9]+)([^0-9]*)$/.exec(text);
        if (!m || m[2].length > 15) return null;
        return { head: m[1], n: Number(m[2]), digits: m[2].length, tail: m[3] };
    }
    function fillPreview(f, to) {
        const down = to[1] === f.c1 && to[3] === f.c2;
        const [lo, hi, toLo, toHi] = down ? [f.r1, f.r2, to[0], to[2]] : [f.c1, f.c2, to[1], to[3]];
        const n = hi - lo + 1;
        // The line along the fill: after the cells (down, right), else before them.
        const k = toHi > hi ? toHi - lo : toLo < lo ? toLo - lo : null;
        if (k === null) return null;
        const at = (i) => view.cells.get(down ? (lo + i) * KEY + f.c1 : f.r1 * KEY + lo + i);
        const cells = [];
        for (let i = 0; i < n; i++) cells.push(at(i) || {});
        if (cells.some((c) => c.f)) return null;
        const src = cells[((k % n) + n) % n];
        const code = src.sn || src.n;
        const shown = (x) => statText(Math.round(x * 1e10) / 1e10, code);
        if (cells.every((c) => (c.k === "number" || c.k === "date") && typeof c.x === "number")) {
            const xs = cells.map((c) => c.x);
            if (n >= 2) {
                // The line through the numbers (least squares).
                const mk = (n - 1) / 2;
                const mx = xs.reduce((a, b) => a + b, 0) / n;
                let num = 0,
                    den = 0;
                xs.forEach((x, i) => {
                    num += (i - mk) * (x - mx);
                    den += (i - mk) ** 2;
                });
                const slope = num / den;
                return shown(mx - slope * mk + slope * k);
            }
            if (cells[0].k === "date") return shown(xs[0] + k);
        } else if (cells.every((c) => c.k === "string")) {
            const ts = cells.map((c) => numbered(c.t || ""));
            if (ts.every(Boolean)) {
                const step = n >= 2 ? ts[1].n - ts[0].n : 1;
                const regular = ts.every((t, i) => i === 0 || (t.head === ts[i - 1].head && t.tail === ts[i - 1].tail && t.n - ts[i - 1].n === step));
                if (regular) {
                    const t = ts[0];
                    return t.head + String(Math.abs(t.n + step * k)).padStart(t.digits, "0") + t.tail;
                }
            }
        }
        return src.t === undefined || src.t === "" ? null : src.t;
    }
    function moveFill(e) {
        const f = filling;
        f.to = fillTarget(e);
        const b = boxOf(f.to[0], f.to[1], f.to[2], f.to[3]);
        view.fillbox.hidden = !b;
        if (b) Object.assign(view.fillbox.style, { left: `${b.x}px`, top: `${b.y}px`, width: `${b.w + SPX()}px`, height: `${b.h + SPX()}px` });
        pinTo(view.fillbox, pinOf(view, b));
        const text = b ? fillPreview(f, f.to) : null;
        if (text === null) {
            fillTip.remove();
            return;
        }
        document.body.appendChild(fillTip);
        fillTip.textContent = text;
        // At the bottom right of the cells drawn out to.
        const r = view.fillbox.getBoundingClientRect();
        const w = fillTip.offsetWidth;
        const h = fillTip.offsetHeight;
        Object.assign(fillTip.style, { left: `${Math.max(0, Math.min(r.right + 6, window.innerWidth - w - 2))}px`, top: `${Math.max(0, Math.min(r.bottom + 6, window.innerHeight - h - 2))}px` });
    }
    function autofill(f, to) {
        if (to[0] === f.r1 && to[1] === f.c1 && to[2] === f.r2 && to[3] === f.c2) return;
        const text = (r1, c1, r2, c2) => (r1 === r2 && c1 === c2 ? address(r1, c1) : `${address(r1, c1)}:${address(r2, c2)}`);
        setSel(areaSel(to[0], to[1], to[2], to[3]), false);
        postEdit([{ op: "autofill", sheet: view.sheet.name, from: text(f.r1, f.c1, f.r2, f.c2), to: text(to[0], to[1], to[2], to[3]) }]);
    }
    function endFill() {
        const f = filling;
        filling = null;
        fillTip.remove();
        if (!view) return;
        view.fillbox.hidden = true;
        autofill(f, f.to);
    }
    $("grid").addEventListener("mousedown", (e) => {
        if (!view || e.target !== view.dropbtn || e.button !== 0) return;
        e.preventDefault();
        e.stopPropagation();
        if (menu && menu.classList.contains("listpop")) closeMenu();
        else openList();
    });
    $("grid").addEventListener("mousedown", (e) => {
        if (!view || e.target !== view.fillh || e.button !== 0 || busy || !sel) return;
        e.preventDefault();
        e.stopPropagation();
        closeMenu();
        filling = { r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c2, x: e.clientX, y: e.clientY, to: [sel.r1, sel.c1, sel.r2, sel.c2] };
    });
    // Double-click: down as far as the column next to the cells has content.
    $("grid").addEventListener("dblclick", (e) => {
        if (!view || e.target !== view.fillh || busy || !sel) return;
        e.stopPropagation();
        const v = view;
        const has = (r, c) => c >= 0 && v.filled.has(r * KEY + c);
        const beside = [sel.c1 - 1, sel.c2 + 1].find((c) => has(sel.r2 + 1, c));
        if (beside === undefined) return;
        let r = sel.r2;
        while (has(r + 1, beside)) r++;
        autofill(sel, [sel.r1, sel.c1, r, sel.c2]);
    });

    // ---- the name box and "ジャンプ" (F5, Ctrl+G): a cell, a range or a name to go to

    const sheetByName = (name) => data.sheets.find((s) => s.name === name) || data.sheets.find((s) => s.name.toLowerCase() === String(name).toLowerCase());
    // The names a sheet sees: its own, then the workbook's.
    function namesOf(sheet) {
        const all = data.names || [];
        const own = all.filter((n) => n.sheet === sheet.name);
        return own.concat(all.filter((n) => !n.sheet && !own.some((o) => o.name.toLowerCase() === n.name.toLowerCase())));
    }
    function fillNames(sheet) {
        const list = $("names");
        list.textContent = "";
        for (const n of namesOf(sheet)) list.appendChild(el("option")).value = n.name;
    }
    // A reference as it is typed: { sheet, kind, r1, c1, r2, c2 } or null.
    function parseRef(text, sheet) {
        let t = String(text).trim().replace(/^=/, "");
        if (!t) return null;
        const named = namesOf(sheet).find((n) => n.name.toLowerCase() === t.toLowerCase());
        // (A name with several areas: its first.)
        if (named) t = named.ref.split(",")[0];
        let on = sheet;
        const bang = t.lastIndexOf("!");
        if (bang >= 0) {
            on = sheetByName(t.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'"));
            if (!on) return null;
            t = t.slice(bang + 1);
        }
        t = t.replace(/\$/g, "").toUpperCase();
        const ok = (r, c) => r >= 0 && r < MAXR && c >= 0 && c < MAXC;
        let m;
        if ((m = /^([A-Z]{1,3})(\d{1,7})(?::([A-Z]{1,3})(\d{1,7}))?$/.exec(t))) {
            const [r1, c1] = [+m[2] - 1, colNumber(m[1])];
            const [r2, c2] = m[3] ? [+m[4] - 1, colNumber(m[3])] : [r1, c1];
            if (!ok(r1, c1) || !ok(r2, c2)) return null;
            return { sheet: on, kind: "cells", r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
        }
        if ((m = /^(\d{1,7}):(\d{1,7})$/.exec(t))) {
            const [a, b] = [+m[1] - 1, +m[2] - 1];
            if (!ok(a, 0) || !ok(b, 0)) return null;
            return { sheet: on, kind: "rows", r1: Math.min(a, b), c1: 0, r2: Math.max(a, b), c2: MAXC - 1 };
        }
        if ((m = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(t))) {
            const [a, b] = [colNumber(m[1]), colNumber(m[2])];
            if (!ok(0, a) || !ok(0, b)) return null;
            return { sheet: on, kind: "cols", r1: 0, c1: Math.min(a, b), r2: MAXR - 1, c2: Math.max(a, b) };
        }
        return null;
    }
    // Where `goTo` went on a sheet still to be read: gone to once it is (`afterDrawn`).
    let placeLater = null;
    // Selects what a reference points at (on its sheet): false when it points at nothing.
    function goTo(text) {
        if (!view) return false;
        const ref = parseRef(text, view.sheet);
        if (!ref) return false;
        if (entry) commit(null);
        if (ref.sheet !== view.sheet) draw(ref.sheet);
        placeLater = ref.sheet.pending ? { sheet: ref.sheet.name, text } : null;
        if (placeLater) return true;
        if (ref.kind === "rows") setSel({ kind: "rows", nr: ref.r1, nc: 0, fr: ref.r2, fc: 0 }, false);
        else if (ref.kind === "cols") setSel({ kind: "cols", nr: 0, nc: ref.c1, fr: 0, fc: ref.c2 }, false);
        else setSel(areaSel(ref.r1, ref.c1, ref.r2, ref.c2), false);
        // (Its first cell is shown, as Excel shows it: not its last one, which may be the
        // last of the sheet.)
        reveal(sel.kind === "cols" ? null : sel.ar, sel.kind === "rows" ? null : sel.ac);
        drawBoxes();
        placeEditor();
        return true;
    }
    // The name box: the active cell, or the name of the cells selected when they have one.
    function showName(sheet, r, c) {
        const box = $("name");
        if (document.activeElement === box) return;
        let shown = address(r, c);
        if (sel && !single(sel)) {
            const here = rangeText(sel);
            const named = namesOf(sheet).find((n) => {
                const ref = parseRef(n.ref, sheet);
                return ref && ref.sheet === sheet && ref.kind === sel.kind && rangeText(ref) === here;
            });
            if (named) shown = named.name;
        }
        box.value = shown;
    }
    const nameBox = $("name");
    nameBox.addEventListener("focus", () => nameBox.select());
    nameBox.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
            e.preventDefault();
            e.stopPropagation();
            const text = nameBox.value;
            if (!text.trim()) return;
            nameBox.blur();
            if (!goTo(text)) showError(T(`参照 \`${text}\` が正しくありません（A1、B2:D5、3:5、B:D、Sheet2!A1、定義された名前で指定してください）。`, `The reference \`${text}\` is invalid (give A1, B2:D5, 3:5, B:D, Sheet2!A1, or a defined name).`));
            focusGrid();
        } else if (e.key === "Escape") {
            e.preventDefault();
            e.stopPropagation();
            nameBox.blur();
            focusGrid();
        }
    });
    nameBox.addEventListener("blur", () => {
        if (view && sel) showName(view.sheet, sel.ar, sel.ac);
    });

    // Excel's "ジャンプ": the names to go to, or a reference.
    function askGoTo() {
        if (!view) return;
        if (entry) commit(null);
        closeMenu();
        closeDialog();
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg goto"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, T("ジャンプ", "Go To")));
        form.appendChild(el("div", "lbl", T("移動先:", "Go to:")));
        const list = form.appendChild(el("select"));
        list.size = 8;
        for (const n of namesOf(view.sheet)) list.appendChild(el("option", null, n.name)).value = n.name;
        const line = form.appendChild(el("label"));
        line.appendChild(document.createTextNode(T("参照先:", "Reference:")));
        const input = line.appendChild(el("input"));
        input.type = "text";
        input.spellcheck = false;
        list.addEventListener("change", () => (input.value = list.value));
        list.addEventListener("dblclick", () => form.requestSubmit());
        const buttons = form.appendChild(el("div", "buttons"));
        buttons.appendChild(el("button", "ok", "OK")).type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", closeDialog);
        dialog.addEventListener("mousedown", (e) => {
            if (e.target === dialog) closeDialog();
        });
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const text = input.value.trim();
            if (!text) return;
            if (!parseRef(text, view.sheet)) {
                input.setCustomValidity(T("参照が正しくありません", "Invalid reference"));
                input.reportValidity();
                return;
            }
            closeDialog();
            goTo(text);
        });
        input.addEventListener("input", () => input.setCustomValidity(""));
        input.focus();
    }

    // ---- 数式 > 定義された名前: "名前の管理" (Ctrl+F3: the names of the workbook, new ones,
    // edited and deleted; what the one chosen refers to changed below the list; OK writes the
    // changes, an edit `name` each) and "名前の定義" (a new name, written at once).

    // A cell's address (A1, XFD1048576), or R1C1 (R, C, R1C, RC1, ...): no name.
    function cellLike(text) {
        const m = /^([A-Za-z]{1,3})([1-9]\d{0,6})$/.exec(text);
        return (!!m && colNumber(m[1].toUpperCase()) < MAXC && +m[2] <= MAXR) || /^[Rr]\d*[Cc]?\d*$/.test(text) || /^[Cc]\d*$/.test(text);
    }
    // Why a name cannot be one (as Excel takes them), or "".
    function nameError(name) {
        if (!name) return T("名前を入力してください。", "Enter a name.");
        if (name.length > 255 || !/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name) || cellLike(name)) {
            return T("入力した名前は正しくありません（先頭は文字か _ か \\、ほかは文字・数字・_・.・\\ で、セルの番地と同じ名前は使えません）。", "The name you entered is not valid (it starts with a letter, _ or \\, the rest are letters, digits, _, . and \\, and it cannot be a cell address).");
        }
        return "";
    }
    // A sheet's name in a reference: quoted when it must be ('My Sheet'!A1).
    const sheetPrefix = (name) => `${/^[A-Za-z_　-鿿＀-￯][\w.　-鿿＀-￯]*$/.test(name) && !cellLike(name) ? name : `'${name.replace(/'/g, "''")}'`}!`;
    // An area as an absolute reference ($A$1:$B$5, $3:$5, $B:$D).
    function absArea(a) {
        if (a.kind === "rows") return `$${a.r1 + 1}:$${a.r2 + 1}`;
        if (a.kind === "cols") return `$${colName(a.c1)}:$${colName(a.c2)}`;
        if (a.kind === "all") return `$1:$${MAXR}`;
        const one = `$${colName(a.c1)}$${a.r1 + 1}`;
        return a.r1 === a.r2 && a.c1 === a.c2 ? one : `${one}:$${colName(a.c2)}$${a.r2 + 1}`;
    }
    // The cells selected as 参照範囲 has them (=Sheet1!$A$1:$B$5,Sheet1!$D$2).
    const selectionRef = () => `=${allAreas().map((a) => sheetPrefix(view.sheet.name) + absArea(a)).join(",")}`;
    // What a name comes to, as 名前の管理 lists it (値): the text of its cell, the texts of its
    // cells as an array ({"1","2";"3","4"}), or its constant; "" when it is worked out.
    function nameValue(n) {
        const areas = refAreas(n);
        const ref = String(n.ref).replace(/^=/, "");
        if (!areas) return /^-?\d+(\.\d+)?(E[+-]?\d+)?$/i.test(ref) ? ref : /^"([^"]|"")*"$/.test(ref) ? ref.slice(1, -1).replace(/""/g, '"') : /^(TRUE|FALSE)$/i.test(ref) ? ref.toUpperCase() : "";
        if (areas.length !== 1) return "";
        const a = areas[0];
        const rows = a.r2 - a.r1 + 1;
        const cols = a.c2 - a.c1 + 1;
        if (rows * cols > 200) return "";
        const texts = new Map();
        for (const c of a.sheet.cells || []) if (c.r >= a.r1 && c.r <= a.r2 && c.c >= a.c1 && c.c <= a.c2) texts.set(c.r * KEY + c.c, c.t || "");
        const at = (r, c) => texts.get(r * KEY + c) || "";
        if (rows === 1 && cols === 1) return at(a.r1, a.c1);
        const out = [];
        for (let r = a.r1; r <= a.r2; r++) {
            const row = [];
            for (let c = a.c1; c <= a.c2; c++) row.push(`"${at(r, c)}"`);
            out.push(row.join(","));
        }
        return `{${out.join(";")}}`;
    }
    const scopeLabel = (sheet) => sheet || T("ブック", "Workbook");
    const sameName = (a, b) => a.toLowerCase() === b.toLowerCase();

    // "新しい名前" / "名前の編集": `o.item` ({ name, sheet, ref, comment }) edited, or a new one;
    // `o.others`: the names it must not be the same as; `o.done(item)`, `o.back` (キャンセル).
    function askName(o) {
        const it = o.item || {};
        const form = openDialog(o.item ? T("名前の編集", "Edit Name") : T("新しい名前", "New Name"), "namedlg", o.back);
        const name = field(form, T("名前:", "Name:"));
        name.dataset.field = "name";
        // (New: the active cell's text, when it is a name, as Excel suggests it.)
        const active = !o.item && sel ? String((cellOf(sel.ar, sel.ac) || {}).t || "").trim().replace(/\s+/g, "_") : "";
        name.value = o.item ? it.name : active && !nameError(active) ? active : "";
        const scopeLine = form.appendChild(el("label"));
        scopeLine.appendChild(el("span", "lbl", T("範囲:", "Scope:")));
        const scope = scopeLine.appendChild(el("select"));
        scope.dataset.field = "scope";
        scope.appendChild(el("option", null, T("ブック", "Workbook"))).value = "";
        for (const sh of data.sheets) scope.appendChild(el("option", null, sh.name)).value = sh.name;
        scope.value = it.sheet || "";
        // (As Excel's: a name keeps its scope.)
        scope.disabled = !!o.item;
        const comment = field(form, T("コメント:", "Comment:"), "textarea");
        comment.dataset.field = "comment";
        comment.rows = 3;
        comment.value = it.comment || "";
        const ref = field(form, T("参照範囲:", "Refers to:"), "formula");
        ref.dataset.field = "ref";
        ref.value = o.item ? `=${String(it.ref).replace(/^=/, "")}` : selectionRef();
        for (const box of [name, ref]) box.addEventListener("input", () => box.setCustomValidity(""));
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const n = name.value.trim();
            const sheet = scope.value || undefined;
            const wrong = nameError(n) || ((o.others || []).some((x) => sameName(x.name, n) && (x.sheet || "") === (sheet || "")) ? T("入力された名前は既に存在します。一意の名前を入力してください。", "The name entered already exists. Enter a unique name.") : "");
            if (wrong) {
                name.setCustomValidity(wrong);
                name.reportValidity();
                return;
            }
            const r = ref.value.trim().replace(/^=/, "").trim();
            if (!r) {
                ref.setCustomValidity(T("参照範囲を入力してください", "Enter what the name refers to"));
                ref.reportValidity();
                return;
            }
            o.done({ name: n, sheet, ref: r, comment: comment.value });
        });
        name.focus();
        name.select();
    }
    // 名前の定義: a new name of the cells selected, written at once.
    function defineName() {
        if (!editable || busy || !view || !sel) return;
        if (entry) commit(null);
        askName({
            others: data.names || [],
            done: (item) => {
                closeDialog();
                postEdit([{ op: "name", sheet: view.sheet.name, name: item.name, scope: item.sheet || null, ref: `=${item.ref}`, comment: item.comment }]);
            },
        });
    }
    // `state`: the names as the dialog has them (kept while one is edited in its own dialog).
    function manageNames(state) {
        if (!editable || busy || !view) return;
        if (entry) commit(null);
        if (!state) {
            const list = (data.names || []).map((n) => ({ was: n, name: n.name, sheet: n.sheet, ref: n.ref, comment: n.comment || "" }));
            state = { list, deleted: [], chosen: list.length ? 0 : -1, changed: false };
        }
        const reopen = () => manageNames(state);
        const form = openDialog(T("名前の管理", "Name Manager"), "namemgr");
        const tools = form.appendChild(el("div", "condtools"));
        const tool = (label, key, act) => {
            const b = tools.appendChild(el("button", null, label));
            b.type = "button";
            b.dataset.act = key;
            b.addEventListener("click", act);
            return b;
        };
        const others = (except) => state.list.filter((x) => x !== except);
        tool(T("新規作成…", "New…"), "new", () =>
            askName({
                others: others(null),
                back: reopen,
                done: (item) => {
                    state.list.push(Object.assign({ was: null }, item));
                    state.chosen = state.list.length - 1;
                    state.changed = true;
                    reopen();
                },
            }),
        );
        const edit = tool(T("編集…", "Edit…"), "edit", () => {
            const it = state.list[state.chosen];
            if (!it) return;
            askName({
                item: it,
                others: others(it),
                back: reopen,
                done: (item) => {
                    Object.assign(it, { name: item.name, ref: item.ref, comment: item.comment });
                    state.changed = true;
                    reopen();
                },
            });
        });
        const del = tool(T("削除", "Delete"), "delete", () => {
            const it = state.list[state.chosen];
            if (!it) return;
            if (it.was) state.deleted.push(it.was);
            state.list.splice(state.chosen, 1);
            state.chosen = Math.min(state.chosen, state.list.length - 1);
            state.changed = true;
            draw();
        });
        const table = form.appendChild(el("div", "namelist"));
        const refLine = form.appendChild(el("label", "nameref"));
        refLine.appendChild(el("span", "lbl", T("参照範囲:", "Refers to:")));
        const refBox = formulaBox(refLine, "");
        refBox.dataset.field = "ref";
        refBox.addEventListener("input", () => refBox.setCustomValidity(""));
        refBox.addEventListener("change", () => {
            const it = state.list[state.chosen];
            const r = refBox.value.trim().replace(/^=/, "").trim();
            if (!it) return;
            if (!r) {
                refBox.setCustomValidity(T("参照範囲を入力してください", "Enter what the name refers to"));
                refBox.reportValidity();
                return;
            }
            if (r === it.ref) return;
            it.ref = r;
            state.changed = true;
            draw();
        });
        function draw() {
            table.textContent = "";
            const head = table.appendChild(el("div", "namehead"));
            for (const t of [T("名前", "Name"), T("値", "Values"), T("参照範囲", "Refers To"), T("範囲", "Scope"), T("コメント", "Comment")]) head.appendChild(el("span", null, t));
            // (In the order of their names, as Excel lists them.)
            const order = state.list.map((x, i) => i).sort((a, b) => state.list[a].name.localeCompare(state.list[b].name, "ja") || scopeLabel(state.list[a].sheet).localeCompare(scopeLabel(state.list[b].sheet), "ja"));
            for (const i of order) {
                const it = state.list[i];
                const row = table.appendChild(el("div", `namerow${i === state.chosen ? " on" : ""}`));
                row.dataset.name = it.name;
                const cells = [it.name, nameValue(it), `=${it.ref}`, scopeLabel(it.sheet), it.comment || ""];
                cells.forEach((t, k) => {
                    const c = row.appendChild(el("span", null, t));
                    c.title = t;
                    if (k === 0) c.className = "nm";
                });
                row.addEventListener("mousedown", () => {
                    state.chosen = i;
                    for (const x of table.querySelectorAll(".namerow.on")) x.classList.remove("on");
                    row.classList.add("on");
                    showChosen();
                });
                row.addEventListener("dblclick", () => edit.click());
            }
            if (!state.list.length) table.appendChild(el("div", "condnone", T("名前は定義されていません。［新規作成］で、セルや値に名前を付けられます。", "No names are defined. With New, you can give names to cells and values.")));
            showChosen();
        }
        function showChosen() {
            const it = state.list[state.chosen];
            refBox.value = it ? `=${it.ref}` : "";
            refBox.disabled = !it;
            edit.disabled = del.disabled = !it;
        }
        draw();
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            // (The reference being typed, not yet taken.)
            if (document.activeElement === refBox) refBox.dispatchEvent(new Event("change"));
            if (!refBox.checkValidity()) return;
            closeDialog();
            if (!state.changed) return;
            const sheet = view.sheet.name;
            const ops = state.deleted.map((n) => ({ op: "name", sheet, delete: true, name: n.name, scope: n.sheet || null }));
            // (Those changed before those added, whose names they may free.)
            const added = [];
            for (const it of state.list) {
                const w = it.was;
                if (w && w.name === it.name && w.ref === it.ref && (w.comment || "") === it.comment) continue;
                const op = { op: "name", sheet, name: it.name, scope: it.sheet || null, ref: `=${it.ref}`, comment: it.comment };
                if (w) {
                    op.old = { name: w.name, scope: w.sheet || null };
                    ops.push(op);
                } else added.push(op);
            }
            ops.push(...added);
            if (ops.length) postEdit(ops);
        });
        if (state.chosen >= 0) {
            const on = table.querySelector(".namerow.on");
            if (on) on.scrollIntoView({ block: "nearest" });
        }
    }

