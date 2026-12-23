    // ---- edits: posted to the editor, which writes the workbook and draws the page again

    // The rows of the sheet shown that are drawn with their cells (`{ sheet, rows: [[first,
    // last], ...] }`, in their order), told with an edit: RAS on web gives what the edit changed
    // there first, and the cells far from them after they were drawn (`patchSheets`). (The rows
    // of a sheet that has few drawn all have their cells; those not drawn yet have none.)
    function nearRows() {
        const v = view;
        if (!v || !v.wets || !v.nrows) return null;
        if (v.nrows <= DRY * 8) return { sheet: v.sheet.name, rows: [[0, v.nrows - 1]] };
        const rows = [];
        for (const b of [...v.wets].sort((a, b) => a - b)) {
            const last = rows[rows.length - 1];
            if (last && last[1] + 1 === b * DRY) last[1] = (b + 1) * DRY - 1;
            else rows.push([b * DRY, (b + 1) * DRY - 1]);
        }
        return { sheet: v.sheet.name, rows };
    }
    function postEdit(ops, keepClip) {
        if (!editable || busy) return false;
        retype = null;
        // (ブックの保護: the sheets stay as they are.)
        if (bookProtection && ops.some((o) => STRUCTURE_OPS.includes(o.op))) {
            showError(BOOK_PROTECTED);
            return false;
        }
        if (refusedByProtection(ops)) {
            showError(PROTECTED);
            return false;
        }
        if (runLocked()) return runEdit(ops);
        if (!keepClip) setClip(null);
        setBusy(true);
        lastSets = ops.filter((o) => o.op === "set" && typeof o.range === "string").map((o) => ({ sheet: o.sheet, range: o.range }));
        vscode.postMessage({ type: "edit", ops, near: nearRows() });
        return true;
    }
    function postHistory(type) {
        if (!editable || busy) return;
        lastSets = [];
        retype = null;
        if (runLocked()) {
            showError(T("実行モードでは、元に戻す・やり直しはできません。", "Undo and redo are not available in run mode."));
            return;
        }
        setClip(null);
        // The points of a freeform being edited: the edit goes on after the step undone (or
        // done again), the points selected still so where they are.
        if (pointsEdit && view) {
            const pe = pointsEdit;
            remember({ pickObj: { sheet: view.sheet.name, keys: [keyOf(pe.obj)], points: pe.sel, more: pe.more, kinds: {} } });
        }
        // (A picture being cropped: the same.)
        if (cropEdit && view) remember({ pickObj: { sheet: view.sheet.name, keys: [keyOf(cropEdit.obj)], crop: true } });
        setBusy(true);
        vscode.postMessage({ type, near: nearRows() });
    }
    // (The page shows that it waits, `body.busy`, only once it has waited a while: the class
    // gives every cell another cursor, and putting it and taking it off for an edit answered at
    // once was a quarter of what typing into a cell of a large sheet took.)
    const BUSY_SHOWN_AFTER = 200;
    let busyShown = 0;
    function setBusy(on) {
        busy = on;
        clearTimeout(busyShown);
        busyShown = 0;
        if (on) busyShown = setTimeout(() => document.body.classList.add("busy"), BUSY_SHOWN_AFTER);
        else if (document.body.classList.contains("busy")) document.body.classList.remove("busy");
    }
    function setClip(c) {
        clip = c;
        remember({ clip });
        drawBoxes();
    }

    // The cells the last edit entered something into (`{ sheet, range }`): those an error of the
    // editor's is about.
    let lastSets = [];
    // The formula the last edit entered (`{ sheet, r, c, text, where }`): refused by the editor,
    // it is typed on in its cell, as Excel does after its message.
    let retype = null;
    // The cells the error shown is about, with what they held when it was shown: once one of them
    // holds something else (its formula entered again, cleared, undone), the error goes.
    let errorCells = null;
    // What the cells of `range` on the sheet named `name` hold (their formulas or their text).
    function heldIn(name, range) {
        const sheet = data.sheets.find((s) => s.name === name);
        const ref = sheet && parseRef(range, sheet);
        if (!ref || ref.kind !== "cells") return null;
        const out = [];
        for (const c of sheet.cells || []) if (c.r >= ref.r1 && c.r <= ref.r2 && c.c >= ref.c1 && c.c <= ref.c2) out.push(`${c.r},${c.c}:${c.f || ""}\u0000${c.t || ""}`);
        return out.sort().join("\n");
    }
    // After the workbook was drawn again: the error goes when its cells changed.
    function followError() {
        // (The edit was made: an error told later is not of its cells.)
        lastSets = [];
        retype = null;
        const box = $("error");
        if (!errorCells || !box || box.hidden) return;
        if (errorCells.some((w) => heldIn(w.sheet, w.range) !== w.held)) {
            errorCells = null;
            box.hidden = true;
        }
    }

    // What the editor could not do (Excel would show a dialog).
    function showError(message, cells) {
        errorCells = cells && cells.length ? cells.map((w) => ({ ...w, held: heldIn(w.sheet, w.range) })) : null;
        let box = $("error");
        if (!box) {
            box = el("div");
            box.id = "error";
            // (Under the ribbon, over the formula bar, as Excel's message bar.)
            document.body.insertBefore(box, $("bar"));
        }
        box.textContent = "";
        box.classList.remove("hint");
        box.appendChild(el("span", null, message));
        const close = box.appendChild(el("button", null, "×"));
        close.type = "button";
        close.title = T("閉じる", "Close");
        close.addEventListener("click", () => {
            box.hidden = true;
            // (Typed on: back to what is typed.)
            if (entry) entryInput().focus({ preventScroll: true });
            else focusGrid();
        });
        box.hidden = false;
    }
    window.addEventListener("message", (e) => {
        const m = e.data;
        if (m && m.type === "events") {
            if (m.on) enableEvents();
            // (The host makes every edit on the workbook the program runs on: RAS on web.)
            runEdits = !!m.edits;
            if (Array.isArray(m.keys)) onKeys = new Set(m.keys);
            setRunMode(!!m.run, m.session);
        } else if (m && m.type === "keys") {
            // The keys `Application.OnKey` was asked for (RAS on web): pressed, the host is told.
            onKeys = new Set(Array.isArray(m.keys) ? m.keys : []);
        } else if (m && m.type === "runDone") {
            runDone(m);
        } else if (m && m.type === "goto") {
            // (A link of another workbook to a place in this one: RAS on web.)
            follow({ to: String(m.to) });
            focusGrid();
        } else if (m && m.type === "fonts") {
            if (Array.isArray(m.names)) takeFonts(m.names);
        } else if (m && m.type === "idle") {
            // Nothing was done (a question of the editor's was cancelled).
            setBusy(false);
            dragNotMade();
            focusGrid();
        } else if (m && m.type === "error") {
            setBusy(false);
            dragNotMade();
            remember({ pickObj: null, notice: null });
            // (Where it is: the cells the edit entered into, as the message does not say.)
            const cells = lastSets;
            lastSets = [];
            const where = cells.length ? `${cells.map((w) => `${/^[A-Za-z_][\w.]*$/.test(w.sheet) ? w.sheet : `'${w.sheet.replace(/'/g, "''")}'`}!${w.range}`).join(", ")}: ` : "";
            showError(where + String(m.message || T("変更できませんでした。", "Could not make the change.")), cells);
            focusGrid();
            // (A formula refused: in its cell again, as it was typed, as Excel does.)
            const again = retype;
            retype = null;
            if (again && view && data.sheets.includes(again.sheet)) {
                if (view.sheet !== again.sheet) draw(again.sheet);
                setSel({ kind: "cells", nr: again.r, nc: again.c, fr: again.r, fc: again.c }, true);
                beginEntry("edit", again.text, again.where);
            }
        }
    });

    // ---- copy, cut and paste

    // The cells of the selection as the clipboard takes them: tab-separated, as they are shown.
    function tsvOf(s) {
        const v = view;
        const quote = (t) => (/["\t\n\r]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
        const r2 = Math.min(s.r2, Math.max(v.sheet.rows - 1, s.r1)),
            c2 = Math.min(s.c2, Math.max(v.sheet.cols - 1, s.c1));
        const lines = [];
        for (let r = s.r1; r <= r2; r++) {
            const line = [];
            for (let c = s.c1; c <= c2; c++) {
                const o = ownerOf(r, c);
                const cell = !o || (o[0] === r && o[1] === c) ? v.cells.get(r * KEY + c) : null;
                line.push(quote((cell && cell.t) || ""));
            }
            lines.push(line.join("\t"));
        }
        return lines.join("\r\n") + "\r\n";
    }
    // Clipboard text as rows of cells (quoted cells hold line breaks and tabs, as Excel writes them).
    function parseTsv(text) {
        const rows = [[]];
        let cell = "";
        let i = 0;
        const n = text.length;
        while (i < n) {
            if (cell === "" && text[i] === '"') {
                // A quoted cell, when its closing quote ends the cell.
                let j = i + 1;
                let s = "";
                let closed = false;
                while (j < n) {
                    if (text[j] === '"') {
                        if (text[j + 1] === '"') {
                            s += '"';
                            j += 2;
                            continue;
                        }
                        closed = true;
                        j++;
                        break;
                    }
                    s += text[j++];
                }
                if (closed && (j >= n || text[j] === "\t" || text[j] === "\n" || text[j] === "\r")) {
                    cell = s.replace(/\r\n/g, "\n");
                    i = j;
                    if (i >= n) break;
                }
            }
            const ch = text[i];
            if (ch === "\t") {
                rows[rows.length - 1].push(cell);
                cell = "";
            } else if (ch === "\n" || ch === "\r") {
                if (ch === "\r" && text[i + 1] === "\n") i++;
                rows[rows.length - 1].push(cell);
                cell = "";
                rows.push([]);
            } else {
                cell += ch;
            }
            i++;
        }
        if (cell !== "" || rows[rows.length - 1].length) rows[rows.length - 1].push(cell);
        else rows.pop();
        const wide = Math.max(0, ...rows.map((r) => r.length));
        for (const r of rows) while (r.length < wide) r.push("");
        return rows;
    }
    const sameText = (a, b) => a.replace(/\r\n?/g, "\n").replace(/\n$/, "") === b.replace(/\r\n?/g, "\n").replace(/\n$/, "");

    function copySel(cut) {
        if (!sel || !view) return "";
        const text = tsvOf(sel);
        setClip({ sheet: view.sheet.name, kind: sel.kind, r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c2, cut: !!cut && editable, text });
        return text;
    }

    function pasteText(text) {
        if (!editable || busy || !sel || !view || !oneArea()) return;
        const sheet = view.sheet.name;
        const one = single(sel);
        if (clip && sameText(text, clip.text)) {
            // The cells copied in this grid: formulas and formats go with them.
            const [h, w] = [clip.r2 - clip.r1 + 1, clip.c2 - clip.c1 + 1];
            const from = rangeText(clip);
            const fromSheet = clip.sheet;
            const [r, c] = [sel.r1, sel.c1];
            if (clip.kind === "all") return;
            if (clip.cut) {
                const to = clip.kind === "rows" ? address(r, 0) : clip.kind === "cols" ? address(0, c) : address(r, c);
                setSel(clip.kind === "rows" ? { kind: "rows", nr: r, nc: 0, fr: r + h - 1, fc: 0 } : clip.kind === "cols" ? { kind: "cols", nr: 0, nc: c, fr: 0, fc: c + w - 1 } : areaSel(r, c, r + h - 1, c + w - 1), false);
                postEdit([{ op: "move", sheet, from, fromSheet, to }]);
                return;
            }
            let to = rangeText(sel);
            if (clip.kind === "rows" && (one || (sel.kind === "rows" && sel.r1 === sel.r2))) {
                to = address(r, 0);
                setSel({ kind: "rows", nr: r, nc: 0, fr: r + h - 1, fc: 0 }, false);
            } else if (clip.kind === "cols" && (one || (sel.kind === "cols" && sel.c1 === sel.c2))) {
                to = address(0, c);
                setSel({ kind: "cols", nr: 0, nc: c, fr: 0, fc: c + w - 1 }, false);
            } else if (one) {
                to = address(r, c);
                setSel(areaSel(r, c, r + h - 1, c + w - 1), false);
            }
            postEdit([{ op: "copy", sheet, from, fromSheet, to }], true);
            return;
        }
        const rows = parseTsv(text);
        if (!rows.length || !rows[0].length) return;
        if (rows.length === 1 && rows[0].length === 1) {
            const range = rangeText(sel);
            postEdit([rows[0][0] === "" ? { op: "clear", sheet, range } : { op: "set", sheet, range, text: rows[0][0] }]);
            return;
        }
        const [r, c] = [sel.r1, sel.c1];
        setSel(areaSel(r, c, r + rows.length - 1, c + rows[0].length - 1), false);
        postEdit([{ op: "values", sheet, at: address(r, c), rows }]);
    }

    // "形式を選択して貼り付け": what of the cells copied in this grid goes where the selection is.
    const PASTES = [
        ["all", T("すべて", "All")],
        ["formulas", T("数式", "Formulas")],
        ["values", T("値", "Values")],
        ["formats", T("書式", "Formats")],
        ["allExceptBorders", T("罫線を除くすべて", "All except borders")],
        ["columnWidths", T("列幅", "Column widths")],
        ["formulasAndNumberFormats", T("数式と数値の書式", "Formulas and number formats")],
        ["valuesAndNumberFormats", T("値と数値の書式", "Values and number formats")],
    ];
    const OPERATIONS = [
        ["none", T("しない", "None")],
        ["add", T("加算", "Add")],
        ["subtract", T("減算", "Subtract")],
        ["multiply", T("乗算", "Multiply")],
        ["divide", T("除算", "Divide")],
    ];
    function pasteSpecial(how) {
        if (!editable || busy || !sel || !view || !clip || !oneArea()) return;
        if (clip.cut) {
            showError(T("切り取ったセルは、形式を選択して貼り付けできません。", "Cut cells cannot be pasted with Paste Special."));
            return;
        }
        if (clip.kind === "all") return;
        const sheet = view.sheet.name;
        const [r, c] = [sel.r1, sel.c1];
        const [h, w] = how.transpose ? [clip.c2 - clip.c1 + 1, clip.r2 - clip.r1 + 1] : [clip.r2 - clip.r1 + 1, clip.c2 - clip.c1 + 1];
        let to = rangeText(sel);
        if (single(sel) || how.transpose) {
            to = address(r, c);
            if (clip.kind === "cells") setSel(areaSel(r, c, r + h - 1, c + w - 1), false);
        }
        postEdit([Object.assign({ op: "pasteSpecial", sheet, from: rangeText(clip), fromSheet: clip.sheet, to }, how)], true);
    }
    function askPasteSpecial() {
        if (!editable || busy || !sel || !view || !oneArea()) return;
        if (!clip) {
            showError(T("形式を選択して貼り付けは、このグリッドでコピーしたセルに対して行えます。", "Paste Special works on cells copied in this grid."));
            return;
        }
        if (clip.cut) {
            showError(T("切り取ったセルは、形式を選択して貼り付けできません。", "Cut cells cannot be pasted with Paste Special."));
            return;
        }
        if (entry) commit(null);
        closeMenu();
        closeDialog();
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg pastespecial"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, T("形式を選択して貼り付け", "Paste Special")));
        const group = (title, name, options) => {
            const box = form.appendChild(el("fieldset"));
            box.appendChild(el("legend", null, title));
            options.forEach(([value, label], i) => {
                const line = box.appendChild(el("label"));
                const radio = line.appendChild(el("input"));
                radio.type = "radio";
                radio.name = name;
                radio.value = value;
                radio.checked = i === 0;
                line.appendChild(document.createTextNode(label));
            });
        };
        group(T("貼り付け", "Paste"), "paste", PASTES);
        group(T("演算", "Operation"), "operation", OPERATIONS);
        const checks = form.appendChild(el("div", "checks"));
        const check = (name, label) => {
            const line = checks.appendChild(el("label"));
            const box = line.appendChild(el("input"));
            box.type = "checkbox";
            box.name = name;
            line.appendChild(document.createTextNode(label));
        };
        check("skipBlanks", T("空白セルを無視する", "Skip blanks"));
        check("transpose", T("行列を入れ替える", "Transpose"));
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
            const f = new FormData(form);
            const how = { paste: f.get("paste"), operation: f.get("operation"), skipBlanks: f.has("skipBlanks"), transpose: f.has("transpose") };
            closeDialog();
            pasteSpecial(how);
        });
        form.querySelector("input:checked").focus();
    }

    document.addEventListener("copy", (e) => {
        if (entry || !onGrid() || !sel || selected) return;
        if (!oneArea()) {
            e.preventDefault();
            return;
        }
        e.clipboardData.setData("text/plain", copySel(false));
        e.preventDefault();
    });
    document.addEventListener("cut", (e) => {
        if (entry || !onGrid() || !sel || selected) return;
        if (!oneArea()) {
            e.preventDefault();
            return;
        }
        e.clipboardData.setData("text/plain", copySel(true));
        e.preventDefault();
    });
    document.addEventListener("paste", (e) => {
        if (entry || !onGrid()) return;
        e.preventDefault();
        if (pastedPicture(e)) return;
        pasteText(e.clipboardData.getData("text/plain"));
    });
    // From the menu: through the clipboard where the page may use it.
    function menuCopy(cut) {
        if (!oneArea()) return;
        const text = copySel(cut);
        const write = navigator.clipboard && navigator.clipboard.writeText ? navigator.clipboard.writeText(text) : Promise.reject();
        write.catch(() => {
            // The copy event of the page takes it.
            ed.value = " ";
            ed.select();
            try {
                document.execCommand(cut ? "cut" : "copy");
            } catch (x) {
                // Pasting in this grid still works.
            }
            ed.value = "";
        });
    }
    function menuPaste() {
        const read = navigator.clipboard && navigator.clipboard.readText ? navigator.clipboard.readText() : Promise.reject();
        read.then(pasteText, () => {
            if (clip) pasteText(clip.text);
            else showError(T("クリップボードを読み取れませんでした。Ctrl+V で貼り付けてください。", "Could not read the clipboard. Paste with Ctrl+V."));
        });
    }

    // ---- insert, delete, clear, fill

    function clearSel() {
        if (sel && view) postEdit(allAreas().map((a) => ({ op: "clear", sheet: view.sheet.name, range: rangeText(a) })));
    }

    // `how`: "shift" (the cells move right or down / left or up), "rows", "cols".
    // The rows (columns) of the areas selected as runs of lines, from the last to the first: an
    // insertion or a deletion of each leaves those before it where they are. Those that overlap
    // are one run (`touching`: those next to each other too, deleted as one).
    function lineRuns(rows, touching) {
        const runs = allAreas()
            .map((a) => (rows ? [a.r1, a.r2] : [a.c1, a.c2]))
            .sort((a, b) => a[0] - b[0]);
        const out = [];
        for (const [from, to] of runs) {
            const last = out[out.length - 1];
            if (last && from <= last[1] + (touching ? 1 : 0)) last[1] = Math.max(last[1], to);
            else out.push([from, to]);
        }
        return out.reverse();
    }
    function structure(insert, how, across) {
        if (!sel || !view || sel.kind === "all") return;
        // Whole rows or columns of several areas are inserted and deleted, as Excel does; cells
        // of one area only.
        const several = areas.length > 0 && (how === "rows" || how === "cols");
        if (!several && !oneArea()) return;
        const sheet = view.sheet.name;
        const rows = `${sel.r1 + 1}:${sel.r2 + 1}`;
        const cols = `${colName(sel.c1)}:${colName(sel.c2)}`;
        const op = insert ? "insert" : "delete";
        const range = how === "rows" ? rows : how === "cols" ? cols : rangeText(sel);
        const shift = how === "rows" ? (insert ? "down" : "up") : how === "cols" ? (insert ? "right" : "left") : insert ? (across ? "right" : "down") : across ? "left" : "up";
        if (several) {
            const lines = ([a, b]) => (how === "rows" ? `${a + 1}:${b + 1}` : `${colName(a)}:${colName(b)}`);
            postEdit(lineRuns(how === "rows", !insert).map((run) => ({ op, sheet, range: lines(run), shift })));
            return;
        }
        // The rows and columns stay selected, as Excel leaves them.
        if (how === "rows" && sel.kind === "cells") setSel({ kind: "rows", nr: sel.r1, nc: 0, fr: sel.r2, fc: 0 }, false);
        if (how === "cols" && sel.kind === "cells") setSel({ kind: "cols", nr: 0, nc: sel.c1, fr: 0, fc: sel.c2 }, false);
        postEdit([{ op, sheet, range, shift }]);
    }
    function insertOrDelete(insert) {
        if (!editable || busy || !sel || sel.kind === "all") return;
        // (Several areas: whole rows, or whole columns.)
        if (areas.length && !allAreas().every((a) => a.kind === sel.kind && (a.kind === "rows" || a.kind === "cols")) && !oneArea()) return;
        if (sel.kind === "rows") structure(insert, "rows");
        else if (sel.kind === "cols") structure(insert, "cols");
        else askShift(insert);
    }

    // Excel's dialog: which way the cells move.
    function closeDialog() {
        closeSubDialog();
        if (dialog) dialog.remove();
        dialog = null;
        focusGrid();
    }
    function askShift(insert) {
        closeMenu();
        closeDialog();
        const options = insert
            ? [["right", T("右方向にシフト", "Shift cells right")], ["down", T("下方向にシフト", "Shift cells down")], ["rows", T("行全体", "Entire row")], ["cols", T("列全体", "Entire column")]]
            : [["left", T("左方向にシフト", "Shift cells left")], ["up", T("上方向にシフト", "Shift cells up")], ["rows", T("行全体", "Entire row")], ["cols", T("列全体", "Entire column")]];
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, insert ? T("挿入", "Insert") : T("削除", "Delete")));
        options.forEach(([value, label], i) => {
            const line = form.appendChild(el("label"));
            const radio = line.appendChild(el("input"));
            radio.type = "radio";
            radio.name = "shift";
            radio.value = value;
            radio.checked = i === 1;
            line.appendChild(document.createTextNode(label));
        });
        const buttons = form.appendChild(el("div", "buttons"));
        const ok = buttons.appendChild(el("button", "ok", "OK"));
        ok.type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", closeDialog);
        dialog.addEventListener("mousedown", (e) => {
            if (e.target === dialog) closeDialog();
        });
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const value = new FormData(form).get("shift");
            closeDialog();
            if (value === "rows" || value === "cols") structure(insert, value);
            else structure(insert, "shift", value === "right" || value === "left");
        });
        form.querySelector("input:checked").focus();
    }

    // Ctrl+D / Ctrl+R: the first row (column) of the selection into the rest; of one row
    // (column), the cells above (to the left) into it.
    function fill(dir) {
        if (!sel || !view || sel.kind === "all" || !oneArea()) return;
        let { r1, c1, r2, c2 } = sel;
        const s = { kind: sel.kind, r1, c1, r2, c2 };
        if (dir === "down" && r1 === r2) {
            if (r1 === 0 || sel.kind === "cols") return;
            s.r1 = r1 - 1;
        }
        if (dir === "right" && c1 === c2) {
            if (c1 === 0 || sel.kind === "rows") return;
            s.c1 = c1 - 1;
        }
        const range = s.kind === "cells" ? `${address(s.r1, s.c1)}:${address(s.r2, s.c2)}` : rangeText(s);
        postEdit([{ op: "fill", sheet: view.sheet.name, range, dir }]);
    }

    // ---- 挿入: tables, hyperlinks, notes and symbols, as Excel puts them on a sheet

    const noteAt = (r, c) => (view ? (view.sheet.notes || []).find((n) => n.r === r && n.c === c) : null);
    const linkAt = (r, c) => (view ? (view.sheet.links || []).find((l) => l.r === r && l.c === c) : null);
    const cellOf = (r, c) => (view ? view.cells.get(r * KEY + c) : null);
    const filledAt = (r, c) => {
        const x = cellOf(r, c);
        return !!x && ((x.t !== undefined && x.t !== "") || !!x.f);
    };
    // The data around a cell (Excel's current region): reached through cells with something in
    // them, across the diagonals too.
    function regionAround(r, c) {
        let [r1, c1, r2, c2] = [r, c, r, c];
        const any = (a, b, x, y) => {
            for (let i = Math.max(0, a); i <= x; i++) for (let j = Math.max(0, b); j <= y; j++) if (filledAt(i, j)) return true;
            return false;
        };
        for (let more = true; more; ) {
            more = false;
            if (r1 > 0 && any(r1 - 1, c1 - 1, r1 - 1, c2 + 1)) (r1--, (more = true));
            if (r2 < MAXR - 1 && any(r2 + 1, c1 - 1, r2 + 1, c2 + 1)) (r2++, (more = true));
            if (c1 > 0 && any(r1 - 1, c1 - 1, r2 + 1, c1 - 1)) (c1--, (more = true));
            if (c2 < MAXC - 1 && any(r1 - 1, c2 + 1, r2 + 1, c2 + 1)) (c2++, (more = true));
        }
        return { r1, c1, r2, c2 };
    }
    // A text typed in as it is (a number, a date or a formula would be taken for one).
    const asText = (text) => (/^[=+\-@']/.test(text) || (text.trim() !== "" && !isNaN(+text.replace(/[,¥$%\s]/g, ""))) || /^\d+[/-]\d+/.test(text) || /^\s*(明治|大正|昭和|平成|令和|[明大昭平令MTSHRmtshr])(\d+|元)[/.\-年]/.test(text) ? `'${text}` : text);

    // A dialog of the page: its form, its buttons (OK and キャンセル), closed by a click beside it.
    // `cancel`: what closing it without OK does (a dialog opened from another goes back to it).
    function openDialog(title, cls, cancel) {
        closeMenu();
        closeDialog();
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", `dlg${cls ? ` ${cls}` : ""}`));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, title));
        form.cancel = cancel || closeDialog;
        dialog.addEventListener("mousedown", (e) => {
            if (e.target === dialog) form.cancel();
        });
        return form;
    }
    function dialogButtons(form, okText) {
        const buttons = form.appendChild(el("div", "buttons"));
        const ok = buttons.appendChild(el("button", "ok", okText || "OK"));
        ok.type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", () => (form.cancel || closeDialog)());
        return buttons;
    }
    // (`type` "formula": a formula box, as the formula bar is.)
    function field(form, label, type) {
        const line = form.appendChild(el("label"));
        line.appendChild(el("span", "lbl", label));
        if (type === "formula") return formulaBox(line, "");
        const input = line.appendChild(el(type === "textarea" ? "textarea" : "input"));
        if (type !== "textarea") input.type = type || "text";
        input.spellcheck = false;
        return input;
    }
    function check(form, label, on) {
        const line = form.appendChild(el("label"));
        const box = line.appendChild(el("input"));
        box.type = "checkbox";
        box.checked = on;
        line.appendChild(document.createTextNode(label));
        return box;
    }
    const absText = (s) => (s.r1 === s.r2 && s.c1 === s.c2 ? `=$${colName(s.c1)}$${s.r1 + 1}` : `=$${colName(s.c1)}$${s.r1 + 1}:$${colName(s.c2)}$${s.r2 + 1}`);

    // Ctrl+T: "テーブルの作成" — the data (the selection, or the cells around the active cell),
    // and whether its first row is the headings.
    function askTable() {
        if (!editable || busy || !sel || !view || sel.kind === "all" || !oneArea()) return;
        if (entry) commit(null);
        // One cell stands for the sheet's filter it is in, else for the data around it.
        const filter = view.sheet.filter ? parseRef(view.sheet.filter, view.sheet) : null;
        const inFilter = filter && sel.ar >= filter.r1 && sel.ar <= filter.r2 && sel.ac >= filter.c1 && sel.ac <= filter.c2;
        const s = sel.kind !== "cells" || !single(sel) ? sel : inFilter ? filter : regionAround(sel.ar, sel.ac);
        const form = openDialog(T("テーブルの作成", "Create Table"), "tabledlg");
        const input = field(form, T("テーブルに変換するデータ範囲を指定してください:", "Where is the data for your table?"));
        input.value = sel.kind === "cells" ? absText(s) : `=${rangeText(sel).replace(/([A-Z]+|\d+)/g, "$$$1")}`;
        // Headings guessed as Excel 2021 guesses them: a column with a text (typed or a formula's)
        // over something that is not one (a number, a date, ...).
        let guess = false;
        if (sel.kind === "cells" && s.r2 > s.r1) {
            for (let c = s.c1; c <= s.c2 && !guess; c++) {
                const x = cellOf(s.r1, c);
                const y = cellOf(s.r1 + 1, c);
                if (x && x.k === "string" && y && y.k !== "string" && (y.t ?? "") !== "") guess = true;
            }
        }
        const head = check(form, T("先頭行をテーブルの見出しとして使用する", "My table has headers"), guess);
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const ref = parseRef(input.value, view.sheet);
            if (!ref || ref.sheet !== view.sheet) {
                input.setCustomValidity(T("参照が正しくありません", "Invalid reference"));
                input.reportValidity();
                return;
            }
            closeDialog();
            postEdit([{ op: "table", sheet: view.sheet.name, range: rangeText(ref), header: head.checked }]);
        });
        input.addEventListener("input", () => input.setCustomValidity(""));
        input.focus();
        input.select();
    }

    // Ctrl+K: "ハイパーリンクの挿入" (of a cell that has one, "ハイパーリンクの編集"): a web
    // page or a file, or a place in the workbook; what the cell shows, and the tip.
    function askLink() {
        if (!editable || busy || !sel || !view || sel.kind !== "cells" || !oneArea()) return;
        if (entry) commit(null);
        const sheet = view.sheet;
        const now = linkAt(sel.ar, sel.ac);
        const cell = cellOf(sel.ar, sel.ac) || {};
        const one = single(sel);
        const form = openDialog(now ? T("ハイパーリンクの編集", "Edit Hyperlink") : T("ハイパーリンクの挿入", "Insert Hyperlink"), "linkdlg");
        const kinds = form.appendChild(el("div", "kinds"));
        const kind = (value, label) => {
            const line = kinds.appendChild(el("label"));
            const radio = line.appendChild(el("input"));
            radio.type = "radio";
            radio.name = "kind";
            radio.value = value;
            line.appendChild(document.createTextNode(label));
            return radio;
        };
        const web = kind("url", T("ファイル、Web ページ", "Existing File or Web Page"));
        const place = kind("to", T("このドキュメント内", "Place in This Document"));
        const shown = field(form, T("表示文字列:", "Text to display:"));
        shown.value = one ? (cell.f ? "" : cell.t || "") : T("<<選択範囲内の文字列>>", "<<Selection in Document>>");
        shown.disabled = !one || !!cell.f;
        const addr = field(form, T("アドレス:", "Address:"));
        addr.placeholder = "https://";
        const where = form.appendChild(el("div", "where"));
        const sheets = where.appendChild(el("label"));
        sheets.appendChild(el("span", "lbl", T("場所:", "Place:")));
        const list = sheets.appendChild(el("select"));
        for (const s of data.sheets) list.appendChild(el("option", null, s.name)).value = `s:${s.name}`;
        for (const n of namesOf(sheet)) list.appendChild(el("option", null, T(`名前: ${n.name}`, `Name: ${n.name}`))).value = `n:${n.name}`;
        const refLine = where.appendChild(el("label"));
        refLine.appendChild(el("span", "lbl", T("セル参照:", "Cell reference:")));
        const ref = refLine.appendChild(el("input"));
        ref.type = "text";
        ref.spellcheck = false;
        ref.value = "A1";
        const tip = field(form, T("ヒント:", "ScreenTip:"));
        if (now) {
            tip.value = now.tip || "";
            if (now.to !== undefined) {
                place.checked = true;
                const t = now.to;
                const bang = t.lastIndexOf("!");
                const named = namesOf(sheet).find((n) => n.name.toLowerCase() === t.toLowerCase());
                if (named) list.value = `n:${named.name}`;
                else if (bang >= 0) {
                    list.value = `s:${t.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'")}`;
                    ref.value = t.slice(bang + 1);
                }
            } else {
                web.checked = true;
                addr.value = now.url || "";
            }
        } else {
            web.checked = true;
            list.value = `s:${sheet.name}`;
        }
        const showKind = () => {
            addr.closest("label").hidden = !web.checked;
            where.hidden = web.checked;
            ref.disabled = list.value.startsWith("n:");
        };
        web.addEventListener("change", showKind);
        place.addEventListener("change", showKind);
        list.addEventListener("change", showKind);
        showKind();
        const buttons = dialogButtons(form);
        if (now) {
            const off = buttons.insertBefore(el("button", null, T("リンクの解除", "Remove Link")), buttons.firstChild);
            off.type = "button";
            off.addEventListener("click", () => {
                closeDialog();
                removeLinks();
            });
        }
        const range = rangeText(sel);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const op = { op: "link", sheet: sheet.name, range };
            let target;
            if (web.checked) {
                target = addr.value.trim();
                if (!target) {
                    addr.setCustomValidity(T("アドレスを入力してください", "Enter an address"));
                    addr.reportValidity();
                    return;
                }
                // A web address typed without its scheme, as Excel takes it.
                if (/^www\./i.test(target)) target = `http://${target}`;
                op.url = target;
            } else if (list.value.startsWith("n:")) {
                target = list.value.slice(2);
                op.to = target;
            } else {
                const name = list.value.slice(2);
                const at = ref.value.trim().replace(/\$/g, "").toUpperCase() || "A1";
                const on = sheetByName(name);
                const r = on && parseRef(at, on);
                if (!r) {
                    ref.setCustomValidity(T("セル参照が正しくありません", "Invalid cell reference"));
                    ref.reportValidity();
                    return;
                }
                target = `${/^[A-Za-z_　-鿿][\w.　-鿿]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`}!${at}`;
                op.to = target;
            }
            if (tip.value.trim()) op.tip = tip.value.trim();
            closeDialog();
            const ops = [];
            if (one && !shown.disabled) {
                const text = shown.value || (cell.t ? "" : target);
                if (text && text !== (cell.t || "")) ops.push({ op: "set", sheet: sheet.name, range: address(sel.ar, sel.ac), text: asText(text) });
            }
            // A new link gets Excel's cell style ハイパーリンク (blue, underlined).
            if (!now) ops.push({ op: "format", sheet: sheet.name, range, set: { style: "Hyperlink" } });
            ops.push(op);
            postEdit(ops);
        });
        addr.addEventListener("input", () => addr.setCustomValidity(""));
        ref.addEventListener("input", () => ref.setCustomValidity(""));
        (now && place.checked ? ref : web.checked ? addr : shown).focus();
    }
    // The links of the selection as Excel's "ハイパーリンクの削除" takes them (of one area, those that
    // hold it or lie in it; of several areas, those that lie in an area): { r1, c1, r2, c2 }, and
    // the areas of the selection.
    function selectedLinks() {
        const areas = allAreas().map((a) => ({
            r1: a.kind === "cols" || a.kind === "all" ? 0 : a.r1,
            r2: a.kind === "cols" || a.kind === "all" ? MAXR - 1 : a.r2,
            c1: a.kind === "rows" || a.kind === "all" ? 0 : a.c1,
            c2: a.kind === "rows" || a.kind === "all" ? MAXC - 1 : a.c2,
        }));
        const holds = (o, i) => o.r1 <= i.r1 && o.c1 <= i.c1 && o.r2 >= i.r2 && o.c2 >= i.c2;
        const links = new Map();
        for (const l of (view && view.sheet.links) || []) {
            if (!l.range) continue;
            const [r1, c1, r2, c2] = l.range;
            links.set(l.range.join(), { r1, c1, r2, c2 });
        }
        const of = [...links.values()].filter((l) => (areas.length === 1 ? holds(l, areas[0]) || holds(areas[0], l) : areas.some((a) => holds(a, l))));
        return { of, areas };
    }
    // "ハイパーリンクの削除", as Excel does it: the links of the selection go, and their cells (not
    // the others selected) get the style 標準.
    function removeLinks() {
        if (!editable || busy || !sel || !view) return;
        const sheet = view.sheet.name;
        const { of, areas } = selectedLinks();
        const text = (l) => (l.r1 === l.r2 && l.c1 === l.c2 ? address(l.r1, l.c1) : `${address(l.r1, l.c1)}:${address(l.r2, l.c2)}`);
        // (One area: the edit takes the same links; several: each link, not those around it.)
        const ops = areas.length === 1 ? [{ op: "link", sheet, range: rangeText(allAreas()[0]), off: true }] : of.map((l) => ({ op: "link", sheet, range: text(l), off: true, exact: true }));
        postEdit(ops.concat(of.map((l) => ({ op: "format", sheet, range: text(l), set: { style: "Normal" } }))));
    }
    const linksIn = () => selectedLinks().of.length > 0;

    // ---- ホーム > ふりがなの表示/非表示 (ROADMAP 81): ふりがなの表示, ふりがなの編集 and
    // ふりがなの設定, as Excel's, on the cells selected (the editing of one cell, the active one).
    // The kinds and alignments are named as the edit names them, in the order of Excel's numbers.
    const PHONETIC_KINDS = ["halfwidthKatakana", "katakana", "hiragana", "noConversion"];
    const PHONETIC_ALIGNS = ["noControl", "left", "center", "distributed"];
    // ふりがなの表示: shown on the cells selected when the active cell does not show them, else
    // hidden; the rows Excel fits (not given a height) fit to them.
    function togglePhonetic(on) {
        if (!editable || busy || !sel || !view) return;
        if (entry) commit(null);
        const sheet = view.sheet.name;
        if (on === undefined) on = !phoneticShown(cellOf(sel.ar, sel.ac));
        const list = allAreas();
        const ops = list.map((a) => ({ op: "phonetic", sheet, range: areaText(a), visible: on }));
        const rows = refit(view.sheet, list, null, on);
        if (rows.length) ops.push({ op: "fit", sheet, rows });
        postEdit(ops);
    }
    // ふりがなの編集 (Alt+Shift+↑): the readings of the active cell's text, one for each part of it
    // that has one, or one for the whole text. (Without the IME of Windows the page cannot read the
    // text for them, as Excel does for a cell without any: they are typed.)
    function askPhoneticEdit() {
        if (!editable || busy || !sel || !view) return;
        if (entry) commit(null);
        const sheet = view.sheet.name;
        const [r, c] = [sel.ar, sel.ac];
        const cell = cellOf(r, c);
        const at = address(r, c);
        if (!cell || cell.k !== "string" || cell.f) {
            showError(T("ふりがなを編集できるのは、文字列が入力されたセルだけです。", "Only a cell with text typed into it has furigana to edit."));
            return;
        }
        const text = cell.t;
        const now = (cell.ph && cell.ph.r) || [];
        const form = openDialog(T("ふりがなの編集", "Edit Phonetic Field"), "phoneticdlg");
        form.appendChild(el("p", "phtext", text));
        const inputs = [];
        for (const [s, e, reading] of now) {
            const input = field(form, T(`「${text.slice(s, e)}」:`, `"${text.slice(s, e)}":`));
            input.value = reading;
            inputs.push([s, e, input]);
        }
        const whole = field(form, now.length ? T("文字列全体を 1 つのふりがなにする:", "One reading for the whole text:") : T("ふりがな:", "Reading:"));
        whole.placeholder = now.length ? T("（空のときは上のふりがな）", "(empty: the readings above)") : "";
        const shown = check(form, T("ふりがなを表示する", "Show the furigana"), true);
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            const op = { op: "phonetic", sheet, range: at };
            if (whole.value.trim() || !now.length) op.reading = whole.value.trim();
            else op.readings = inputs.filter(([, , i]) => i.value.trim()).map(([s, e, i]) => ({ start: s + 1, length: e - s, text: i.value.trim() }));
            const ops = [op];
            if (shown.checked !== phoneticShown(cell)) {
                ops.push({ op: "phonetic", sheet, range: at, visible: shown.checked });
                const rows = refit(view.sheet, [{ r1: r, c1: c, r2: r, c2: c }], null, shown.checked);
                if (rows.length) ops.push({ op: "fit", sheet, rows });
            }
            postEdit(ops);
        });
        (inputs.length ? inputs[0][2] : whole).focus();
    }
    // ふりがなの設定: the characters of the furigana of the cells selected (ひらがな, 全角カタカナ,
    // 半角カタカナ), how they are aligned over their text, and their font (Excel's フォント tab,
    // on the same page here): only what is changed is given.
    function askPhoneticSettings() {
        if (!editable || busy || !sel || !view) return;
        if (entry) commit(null);
        const sheet = view.sheet.name;
        const cell = cellOf(sel.ar, sel.ac);
        const ph = (cell && cell.ph) || { k: 1, al: 1 };
        const f0 = ph.f || { name: bookFont(view.sheet).name, size: 6 };
        const form = openDialog(T("ふりがなの設定", "Phonetic Properties"), "phoneticdlg");
        const radios = (title, name, options, value) => {
            const box = form.appendChild(el("fieldset"));
            box.appendChild(el("legend", null, title));
            const out = [];
            for (const [n, label] of options) {
                const line = box.appendChild(el("label"));
                const radio = line.appendChild(el("input"));
                radio.type = "radio";
                radio.name = name;
                radio.value = String(n);
                radio.checked = n === value;
                line.appendChild(document.createTextNode(label));
                out.push(radio);
            }
            return out;
        };
        const kinds = radios(T("種類", "Type"), "kind", [[2, T("ひらがな", "Hiragana")], [1, T("全角カタカナ", "Full-width Katakana")], [0, T("半角カタカナ", "Half-width Katakana")]], ph.k);
        const aligns = radios(T("配置", "Alignment"), "align", [[0, T("標準", "No Control")], [1, T("左寄せ", "Left")], [2, T("中央揃え", "Center")], [3, T("均等割り付け", "Distributed")]], ph.al);
        // フォント: name, size, style, underline, color, and a sample of them.
        const box = form.appendChild(el("fieldset", "phfont"));
        box.appendChild(el("legend", null, T("フォント", "Font")));
        const labeled = (label, node) => {
            const line = box.appendChild(el("label"));
            line.appendChild(el("span", "lbl", label));
            return line.appendChild(node);
        };
        // The font: a box typed into and the list of every font under it, and the sizes, as the
        // ribbon's.
        const combo = labeled(T("フォント名:", "Font:"), el("span", "pcombo"));
        const name = combo.appendChild(el("input"));
        name.type = "text";
        name.spellcheck = false;
        name.autocomplete = "off";
        name.value = f0.name;
        const drop = combo.appendChild(el("button", "pdrop"));
        drop.appendChild(el("span", "chev"));
        drop.type = "button";
        drop.title = T("フォントの一覧", "List of fonts");
        const openNames = () => {
            openFontList(
                combo,
                (n) => {
                    name.value = n;
                    closeMenu();
                    showSample();
                    name.focus();
                },
                name.value.trim(),
            );
            // (Over the dialog.)
            if (menu) menu.classList.add("overdlg");
        };
        drop.addEventListener("click", openNames);
        name.addEventListener("keydown", (e) => {
            if (e.key === "ArrowDown" && e.altKey) {
                e.preventDefault();
                openNames();
            }
        });
        const size = labeled(T("サイズ:", "Size:"), el("select"));
        for (const n of FONT_SIZES.includes(f0.size) ? FONT_SIZES : FONT_SIZES.concat([f0.size]).sort((a, b) => a - b)) size.appendChild(el("option", null, String(n))).value = String(n);
        size.value = String(f0.size);
        const flag = (label, on) => {
            const line = box.appendChild(el("label"));
            const b = line.appendChild(el("input"));
            b.type = "checkbox";
            b.checked = !!on;
            line.appendChild(document.createTextNode(label));
            return b;
        };
        const bold = flag(T("太字", "Bold"), f0.b);
        const italic = flag(T("斜体", "Italic"), f0.i);
        // 下線: of the kinds of セルの書式設定.
        const under = labeled(T("下線:", "Underline:"), el("select"));
        for (const [v, label] of UNDERLINES) under.appendChild(el("option", null, label)).value = v;
        const u0 = f0.u || "none";
        under.value = u0;
        const auto = flag(T("色: 自動", "Color: Automatic"), !f0.color);
        const color = box.appendChild(el("input"));
        color.type = "color";
        color.title = T("色", "Color");
        color.value = f0.color || "#000000";
        const sample = box.appendChild(el("div", "phsample", T("アア亜Ａａ", "アア亜Ａａ")));
        const now = () => ({ name: name.value.trim() || f0.name, size: +size.value || f0.size, b: bold.checked, i: italic.checked, u: under.value, color: auto.checked ? null : color.value.toUpperCase() });
        const showSample = () => {
            const f = now();
            sample.style.cssText = phoneticCss(f);
            color.disabled = auto.checked;
        };
        for (const i of [name, size, bold, italic, under, auto, color]) i.addEventListener("input", showSample);
        for (const s of [size, under]) s.addEventListener("change", showSample);
        color.addEventListener("input", () => (auto.checked = false));
        showSample();
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            const kind = kinds.find((r) => r.checked);
            const align = aligns.find((r) => r.checked);
            const set = {};
            if (kind && +kind.value !== ph.k) set.kind = PHONETIC_KINDS[+kind.value];
            if (align && +align.value !== ph.al) set.alignment = PHONETIC_ALIGNS[+align.value];
            const f = now();
            const font = {};
            if (f.name !== f0.name) font.name = f.name;
            if (f.size !== f0.size) font.size = f.size;
            if (f.b !== !!f0.b) font.bold = f.b;
            if (f.i !== !!f0.i) font.italic = f.i;
            if (f.u !== u0) font.underline = f.u;
            if ((f.color || null) !== ((f0.color || "").toUpperCase() || null)) font.color = f.color;
            if (Object.keys(font).length) set.font = font;
            if (!Object.keys(set).length) return;
            const list = allAreas();
            const ops = list.map((a) => ({ op: "phonetic", sheet, range: areaText(a), ...set }));
            // A font of another size fits the rows the furigana are shown in.
            if (font.size !== undefined || font.name !== undefined) {
                const rows = refit(view.sheet, list, null, { f });
                if (rows.length) ops.push({ op: "fit", sheet, rows });
            }
            postEdit(ops);
        });
    }

    // ---- コメント（スレッド形式）, as Excel 365 shows them: the card of the active cell's thread
    // beside the cell while it is selected (not over the sheet: the cells are worked on with it
    // shown), and 校閲 > コメントの表示, the pane of all the comments of the sheet (where they are
    // shown instead of the card). A resolved thread is replied to as well, and stays resolved, as
    // in Excel. Each change is an edit of its own; the author is the user of the computer.
    const threadAt = (r, c) => (view ? (view.sheet.threads || []).find((t) => t.r === r && t.c === c) : null);
    // The threads of the sheet in its order: by rows, then by columns.
    const sheetThreads = () => (view ? (view.sheet.threads || []).slice().sort((a, b) => a.r - b.r || a.c - b.c) : []);
    // The cell whose new comment is being written (新しいコメント on a cell without one): "Sheet!A1".
    let newComment = null;
    const cellKey = (r, c) => `${view.sheet.name}!${address(r, c)}`;
    const THREAD_ICONS = {
        resolve: '<path d="m3 8.5 3 3 7-7"/>',
        reopen: '<path d="M4 6.5h6.5a3 3 0 0 1 0 6H7.5"/><path d="M6.5 4 4 6.5 6.5 9"/>',
        trash: '<path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.6 8.5h5.8l.6-8.5M6.5 7v4M9.5 7v4"/>',
        edit: '<path d="m10.5 2.5 3 3-7.5 7.5H3v-3z"/><path d="m9 4 3 3"/>',
        send: '<path d="M2.5 7.8 13.5 2.5l-3.2 11-2.6-4.4z"/><path d="m7.7 9.1 5.8-6.6"/>',
        close: '<path d="m4 4 8 8M12 4l-8 8"/>',
    };
    function threadButton(into, name, title, act) {
        const b = into.appendChild(el("button", `tbtn ${name}`));
        b.type = "button";
        b.title = title;
        b.setAttribute("aria-label", title);
        b.innerHTML = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${THREAD_ICONS[name]}</svg>`;
        b.addEventListener("click", act);
        return b;
    }
    // The text of a comment with the people it mentions (`@name`) marked, as Excel shows them.
    function mentionText(into, text, mentions) {
        let at = 0;
        for (const m of (mentions || []).slice().sort((a, b) => a.start - b.start)) {
            if (m.start < at || m.start + m.length > text.length) continue;
            if (m.start > at) into.appendChild(document.createTextNode(text.slice(at, m.start)));
            const span = into.appendChild(el("span", "tmention", text.slice(m.start, m.start + m.length)));
            span.title = m.name;
            at = m.start + m.length;
        }
        if (at < text.length) into.appendChild(document.createTextNode(text.slice(at)));
        return into;
    }
    // The names a text mentions of those picked: each whose `@name` is still in it.
    const mentionsIn = (text, names) => [...new Set(names)].filter((n) => n && text.includes(`@${n}`));
    // A box to write a comment in: its 投稿 (or Ctrl+Enter) gives `post` the text and the names
    // of the people it mentions, its キャンセル (or Esc) calls `cancel`. "@" lists the people of
    // the workbook to mention (↑↓ and Enter or Tab pick one, as in Excel; what follows the "@"
    // narrows the list). (Its keys are its own, not the grid's.)
    function threadBox(into, placeholder, value, post, cancel, mentioned) {
        const wrap = into.appendChild(el("div", "treply"));
        const text = wrap.appendChild(el("textarea"));
        text.rows = 1;
        text.placeholder = placeholder;
        text.value = value || "";
        text.spellcheck = false;
        // The people picked (those the text had mentioned, when it is written again).
        const picked = [...(mentioned || [])];
        const list = wrap.appendChild(el("div", "tpeople"));
        list.hidden = true;
        let found = [];
        let pick = 0;
        // The "@" being typed before the caret, and what follows it.
        const typing = () => {
            const before = text.value.slice(0, text.selectionStart);
            const m = /(^|[\s(（、。,])@([^\s@]*)$/.exec(before);
            return m ? { from: before.length - m[2].length - 1, query: m[2] } : null;
        };
        const showPeople = () => {
            const at = typing();
            const people = (data.people && data.people.people) || [];
            found = at ? people.filter((n) => n.toLowerCase().includes(at.query.toLowerCase())).slice(0, 8) : [];
            list.textContent = "";
            list.hidden = !found.length;
            list.style.top = `${text.offsetTop + text.offsetHeight + 2}px`;
            pick = Math.min(pick, Math.max(found.length - 1, 0));
            found.forEach((name, i) => {
                const row = list.appendChild(el("div", `tperson${i === pick ? " on" : ""}`));
                row.appendChild(authorMark(name));
                row.appendChild(el("span", null, name));
                row.addEventListener("mousedown", (e) => {
                    e.preventDefault();
                    choose(name);
                });
            });
        };
        const choose = (name) => {
            const at = typing();
            if (!at) return;
            const end = text.selectionStart;
            const put = `@${name} `;
            text.value = text.value.slice(0, at.from) + put + text.value.slice(end);
            const caret = at.from + put.length;
            text.setSelectionRange(caret, caret);
            picked.push(name);
            list.hidden = true;
            found = [];
            typed();
        };
        const foot = wrap.appendChild(el("div", "tfoot"));
        foot.appendChild(el("span", "thint", T("ヒント: Ctrl+Enter を押して投稿します。@ でメンションします。", "Tip: Press Ctrl+Enter to post. Type @ to mention someone.")));
        const send = threadButton(foot, "send", T("投稿する（Ctrl+Enter）", "Post (Ctrl+Enter)"), () => {
            if (text.value.trim() !== "") post(text.value, mentionsIn(text.value, picked));
        });
        send.classList.add("primary");
        threadButton(foot, "close", T("キャンセル", "Cancel"), () => cancel(text));
        // (It grows with what is written in it.)
        const typed = () => {
            wrap.classList.toggle("typed", text.value !== "");
            send.disabled = text.value.trim() === "";
            text.style.height = "auto";
            if (text.scrollHeight) text.style.height = `${Math.min(text.scrollHeight + 2, 160)}px`;
        };
        text.addEventListener("input", () => {
            typed();
            pick = 0;
            showPeople();
        });
        text.addEventListener("focus", typed);
        text.addEventListener("blur", () => (list.hidden = true));
        text.addEventListener("click", showPeople);
        text.addEventListener("keydown", (e) => {
            e.stopPropagation();
            if (e.isComposing) return;
            if (!list.hidden && found.length) {
                if (e.key === "ArrowDown" || e.key === "ArrowUp") {
                    e.preventDefault();
                    pick = (pick + (e.key === "ArrowDown" ? 1 : found.length - 1)) % found.length;
                    showPeople();
                    return;
                }
                if ((e.key === "Enter" && !(e.ctrlKey || e.metaKey)) || e.key === "Tab") {
                    e.preventDefault();
                    choose(found[pick]);
                    return;
                }
                if (e.key === "Escape") {
                    e.preventDefault();
                    list.hidden = true;
                    found = [];
                    return;
                }
            }
            if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
                e.preventDefault();
                send.click();
            } else if (e.key === "Escape") {
                e.preventDefault();
                cancel(text);
            }
        });
        typed();
        return text;
    }
    // A reply box emptied and left: the grid has the keys again.
    const leaveBox = (text) => {
        text.value = "";
        text.dispatchEvent(new Event("input"));
        focusGrid();
    };
    // The round mark of an author: the first letter of the name, in a color of the name.
    function authorMark(name) {
        const mark = el("span", "tavatar", [...name.trim()][0] || "?");
        let h = 0;
        for (const ch of name) h = (h * 31 + ch.codePointAt(0)) >>> 0;
        mark.style.background = ["#0f6cbd", "#5c2e91", "#c239b3", "#498205", "#ca5010", "#038387", "#8764b8", "#986f0b"][h % 8];
        return mark;
    }
    // A thread as the card and the pane show it: whether it is resolved (解決 / もう一度開く,
    // スレッドの削除), the comment and its replies (each edited, a reply deleted), and the box to
    // reply in (also to a resolved thread).
    function threadView(into, thread, sheet) {
        const a1 = address(thread.r, thread.c);
        const post = (change) => postEdit([{ op: "comment", sheet, range: a1, ...change }]);
        const card = into.appendChild(el("div", `tthread${thread.resolved ? " resolved" : ""}`));
        if (thread.resolved || editable) {
            const head = card.appendChild(el("div", "tchead"));
            head.appendChild(el("span", "tstate", thread.resolved ? T("✓ 解決済み", "✓ Resolved") : ""));
            if (editable) {
                if (thread.resolved) threadButton(head, "reopen", T("スレッドをもう一度開く", "Reopen thread"), () => post({ resolved: false }));
                else threadButton(head, "resolve", T("スレッドを解決する", "Resolve thread"), () => post({ resolved: true }));
                threadButton(head, "trash", T("スレッドの削除", "Delete thread"), () => post({ off: true }));
            }
        }
        [thread, ...thread.replies].forEach((entry, i) => {
            const node = card.appendChild(el("div", `tentry${i ? " reply" : ""}`));
            const name = entry.author || T("(作成者なし)", "(no author)");
            node.appendChild(authorMark(name));
            const main = node.appendChild(el("div", "tmain"));
            const head = main.appendChild(el("div", "thead"));
            head.appendChild(el("b", null, name));
            if (i === 0) head.appendChild(el("span", "tcell", a1));
            main.appendChild(el("div", "tdate", threadDate(entry.date)));
            const text = mentionText(main.appendChild(el("div", "ttext")), entry.text, entry.mentions);
            if (!editable) return;
            const tools = head.appendChild(el("span", "ttools"));
            threadButton(tools, "edit", T("コメントの編集", "Edit comment"), () => {
                if (main.querySelector(".treply")) return;
                text.hidden = true;
                const back = () => {
                    box.parentNode.remove();
                    text.hidden = false;
                };
                const had = (entry.mentions || []).map((m) => m.name);
                const same = (value, mentions) => value === entry.text && mentions.join("\n") === mentionsIn(entry.text, had).join("\n");
                const box = threadBox(main, "", entry.text, (value, mentions) => (same(value, mentions) ? back() : post(i === 0 ? { text: value, mentions } : { text: value, mentions, replyIndex: i })), back, had);
                box.focus();
                box.setSelectionRange(box.value.length, box.value.length);
            });
            if (i > 0) threadButton(tools, "trash", T("返信の削除", "Delete reply"), () => post({ off: true, replyIndex: i }));
        });
        if (editable) threadBox(card, T("返信", "Reply"), "", (value, mentions) => post({ reply: value, mentions }), leaveBox);
        return card;
    }
    // The first comment of a thread, written on the cell `key` ("Sheet!A1").
    function newThreadView(into, r, c) {
        const sheet = view.sheet.name;
        const card = into.appendChild(el("div", "tthread new"));
        const head = card.appendChild(el("div", "tchead"));
        head.appendChild(el("span", "tstate", T(`新しいコメント（${address(r, c)}）`, `New comment (${address(r, c)})`)));
        threadBox(card, T("会話を始める", "Start a conversation"), "", (value, mentions) => postEdit([{ op: "comment", sheet, range: address(r, c), text: value, mentions }]), () => {
            newComment = null;
            placeCard();
            if (paneMode() === "comments") renderPane();
            focusGrid();
        });
        return card;
    }

    const commentCard = el("div", "tcard");
    commentCard.hidden = true;
    document.body.appendChild(commentCard);
    // The card beside the active cell, drawn again only when what it shows changes (what is
    // being written in it stays while the selection moves in the cell, or the page scrolls).
    function placeCard() {
        const v = view;
        const one = !!(v && sel && sel.kind === "cells" && !selected && !entry && !paged);
        const key = one ? cellKey(sel.ar, sel.ac) : null;
        if (newComment && newComment !== key && !(paneMode() === "comments" && document.activeElement && $("pane") && $("pane").contains(document.activeElement))) newComment = null;
        if (paneMode() === "comments" && v) {
            markThreads();
            commentCard.hidden = true;
            return;
        }
        const thread = one ? threadAt(sel.ar, sel.ac) : null;
        if (!thread && !(one && newComment === key)) {
            commentCard.hidden = true;
            commentCard.dataset.key = "";
            return;
        }
        const what = `${key}|${editable}|${JSON.stringify(thread || "new")}`;
        if (commentCard.dataset.key !== what) {
            commentCard.dataset.key = what;
            commentCard.textContent = "";
            if (thread) threadView(commentCard, thread, v.sheet.name);
            else newThreadView(commentCard, sel.ar, sel.ac);
        }
        moveCard();
    }
    // Beside the cell, at its right (at its left where the window ends); not while the cell is
    // scrolled away.
    function moveCard() {
        if (commentCard.dataset.key === "" || !view || !sel) return;
        const td = tdAt(sel.ar, sel.ac);
        const g = $("grid").getBoundingClientRect();
        const b = td && td.getBoundingClientRect();
        const away = !b || b.right <= g.left || b.left >= g.right || b.bottom <= g.top || b.top >= g.bottom;
        commentCard.hidden = away;
        if (away) return;
        // (The thread shown while the mouse is on the cell gives way to it.)
        notebox.hidden = true;
        const [w, h] = [commentCard.offsetWidth, commentCard.offsetHeight];
        let x = b.right + 10;
        if (x + w > window.innerWidth - 4) x = Math.max(4, b.left - w - 10);
        const y = Math.max(4, Math.min(Math.max(b.top, g.top), window.innerHeight - h - 4));
        Object.assign(commentCard.style, { left: `${x}px`, top: `${y}px` });
    }
    $("grid").addEventListener("scroll", moveCard, { passive: true });
    window.addEventListener("resize", moveCard);

    // 校閲 > 新しいコメント (Ctrl+Shift+F2): the box of the card (or of the pane) to write in —
    // the first comment of a cell without one, or a reply.
    function askComment() {
        if (!editable || busy || !sel || !view || sel.kind !== "cells") return;
        if (entry) commit(null);
        if (entry) return;
        const [r, c] = [sel.ar, sel.ac];
        const thread = threadAt(r, c);
        if (!thread && noteAt(r, c)) {
            showError(T("このセルにはメモがあります。コメントを付けるには、先にメモを削除してください。", "This cell has a note. Delete the note before adding a comment."));
            return;
        }
        if (!thread) newComment = cellKey(r, c);
        let into = commentCard;
        if (paneMode() === "comments") {
            renderPane();
            into = $("pane");
        } else placeCard();
        const card = into && (thread ? into.querySelector(`.tthread[data-cell="${r},${c}"]`) || into : into.querySelector(".tthread.new"));
        const box = card && [...card.querySelectorAll(".treply textarea")].pop();
        if (!box) return;
        if (into !== commentCard) card.scrollIntoView({ block: "nearest" });
        // (After the ribbon or the menu gives the grid the focus back.)
        box.focus();
        setTimeout(() => box.isConnected && box.focus(), 0);
    }
    // 校閲 > 前のコメント / 次のコメント: the cell of the thread before or after the active cell.
    function stepComment(dir) {
        const list = sheetThreads();
        if (!list.length || !sel) return;
        const at = (t) => t.r - sel.ar || t.c - sel.ac;
        const t = dir > 0 ? list.find((x) => at(x) > 0) || list[0] : list.slice().reverse().find((x) => at(x) < 0) || list[list.length - 1];
        goTo(address(t.r, t.c));
        focusGrid();
    }
    // 校閲 > コメントの表示: the pane of the comments, opened or closed.
    function toggleComments() {
        if (paneMode() === "comments") closePane();
        else openPane("comments");
        placeCard();
    }
    // The pane: 新規, how many, and every thread of the sheet (a click on one selects its cell).
    function commentsPane(body) {
        const bar = body.appendChild(el("div", "ptbar"));
        if (editable) {
            const b = bar.appendChild(el("button", "pnew", T("＋ 新規", "＋ New")));
            b.type = "button";
            b.title = T("新しいコメント（Ctrl+Shift+F2）", "New Comment (Ctrl+Shift+F2)");
            b.addEventListener("click", askComment);
        }
        const list = sheetThreads();
        bar.appendChild(el("span", "pcount", T(`${list.length} 個のアイテム`, list.length === 1 ? "1 item" : `${list.length} items`)));
        const fresh = newComment && newComment.startsWith(`${view.sheet.name}!`) && sel && newComment === cellKey(sel.ar, sel.ac);
        if (fresh) newThreadView(body, sel.ar, sel.ac).classList.add("pthread");
        if (!list.length && !fresh) body.appendChild(el("div", "pnone", T("このシートにはコメントがありません", "There are no comments on this sheet")));
        for (const t of list) {
            const card = threadView(body, t, view.sheet.name);
            card.classList.add("pthread");
            card.dataset.cell = `${t.r},${t.c}`;
            card.addEventListener("click", (e) => {
                if (e.target.closest("button, textarea")) return;
                if (!(sel && sel.ar === t.r && sel.ac === t.c && sel.kind === "cells")) goTo(address(t.r, t.c));
            });
        }
        markThreads();
    }
    // The thread of the active cell, marked in the pane (and scrolled to when it changes).
    function markThreads() {
        const pane = $("pane");
        if (!pane || pane.hidden) return;
        const at = sel && sel.kind === "cells" ? `${sel.ar},${sel.ac}` : "";
        for (const card of pane.querySelectorAll(".pthread[data-cell]")) {
            const on = card.dataset.cell === at;
            if (on && !card.classList.contains("on")) card.scrollIntoView({ block: "nearest" });
            card.classList.toggle("on", on);
        }
    }
    // "コメントの削除": the threads of the cells selected.
    const threadsIn = () => !!(view && sel && (view.sheet.threads || []).some((t) => allAreas().some((a) => t.r >= a.r1 && t.r <= a.r2 && t.c >= a.c1 && t.c <= a.c2)));
    function removeComments() {
        if (!editable || busy || !sel || !view) return;
        const sheet = view.sheet.name;
        const ops = (view.sheet.threads || [])
            .filter((t) => allAreas().some((a) => t.r >= a.r1 && t.r <= a.r2 && t.c >= a.c1 && t.c <= a.c2))
            .map((t) => ({ op: "comment", sheet, range: address(t.r, t.c), off: true }));
        if (ops.length) postEdit(ops);
    }
    // Shift+F2: "新しいメモ" (of a cell that has one, "メモの編集").
    function askNote() {
        if (!editable || busy || !sel || !view || sel.kind !== "cells") return;
        if (entry) commit(null);
        const [r, c] = [sel.ar, sel.ac];
        if (threadAt(r, c)) {
            showError(T("このセルにはコメントがあります。メモは付けられません。", "This cell has a comment and cannot take a note."));
            return;
        }
        const now = noteAt(r, c);
        const form = openDialog(T(`${now ? "メモの編集" : "新しいメモ"}（${address(r, c)}）`, `${now ? "Edit Note" : "New Note"} (${address(r, c)})`), "notedlg");
        const text = form.appendChild(el("textarea"));
        text.rows = 6;
        text.value = now ? now.text : "";
        const buttons = dialogButtons(form);
        if (now) {
            const off = buttons.insertBefore(el("button", null, T("削除", "Delete")), buttons.firstChild);
            off.type = "button";
            off.addEventListener("click", () => {
                closeDialog();
                removeNote();
            });
        }
        const sheet = view.sheet.name;
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            if (now && text.value === now.text) return;
            postEdit([{ op: "note", sheet, at: address(r, c), text: text.value }]);
        });
        // Ctrl+Enter enters the note (Enter starts a new line in it).
        text.addEventListener("keydown", (e) => {
            if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
                e.preventDefault();
                form.requestSubmit();
            }
        });
        text.focus();
        text.setSelectionRange(text.value.length, text.value.length);
    }
    // "メモの削除": the notes of the cells selected.
    function removeNote() {
        if (!editable || busy || !sel || !view) return;
        const sheet = view.sheet.name;
        const ops = (view.sheet.notes || []).filter((n) => allAreas().some((a) => n.r >= a.r1 && n.r <= a.r2 && n.c >= a.c1 && n.c <= a.c2)).map((n) => ({ op: "note", sheet, at: address(n.r, n.c), off: true }));
        if (ops.length) postEdit(ops);
    }
    const notesIn = () => allAreas().some((a) => (view.sheet.notes || []).some((n) => n.r >= a.r1 && n.r <= a.r2 && n.c >= a.c1 && n.c <= a.c2));

