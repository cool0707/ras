    // ---- find and replace (Ctrl+F, Ctrl+H)

    // The state of the box, kept while the page is drawn again (after a replacement).
    const finder = Object.assign({ open: false, replace: false, what: "", with: "", matchCase: false, whole: false, lookIn: "formulas", within: "sheet" }, saved.finder || {});
    let findBox = null;
    // `what` as Excel reads it: * any characters, ? one, ~ the next as it is.
    function finderRegex(f, global) {
        let src = "";
        for (let i = 0; i < f.what.length; i++) {
            const ch = f.what[i];
            if (ch === "~" && i + 1 < f.what.length) src += f.what[++i].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
            else if (ch === "*") src += "[\\s\\S]*";
            else if (ch === "?") src += "[\\s\\S]";
            else src += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        }
        if (f.whole) src = `^(?:${src})$`;
        return new RegExp(src, (f.matchCase ? "" : "i") + (global ? "g" : ""));
    }
    // What a cell is searched by: its formula (or what was typed), its value as shown, its note.
    function searchedText(sheet, c, f) {
        if (f.lookIn === "values") return c.t || "";
        return c.f || c.v || c.t || "";
    }
    // The cells that match, in Excel's order (by rows), from the sheet shown when `within` is the workbook.
    function findAll(f) {
        if (!f.what) return [];
        const re = finderRegex(f, false);
        const sheets = f.within === "book" ? data.sheets.filter((s) => s.visible === "visible") : [view.sheet];
        const out = [];
        for (const sheet of sheets) {
            const items = [];
            if (f.lookIn === "notes") {
                for (const n of sheet.notes || []) if (re.test(n.text)) items.push({ sheet, r: n.r, c: n.c, text: n.text });
            } else {
                for (const c of sheet.cells) {
                    const text = searchedText(sheet, c, f);
                    if (text !== "" && re.test(text)) items.push({ sheet, r: c.r, c: c.c, text, cell: c });
                }
            }
            items.sort((a, b) => a.r - b.r || a.c - b.c);
            out.push(...items);
        }
        return out;
    }
    function findNext(back) {
        const found = findAll(finder);
        if (!found.length) {
            findStatus(T(`「${finder.what}」が見つかりません。`, `Cannot find "${finder.what}".`));
            return null;
        }
        // After (before) the active cell, on to the next sheet and round again.
        const order = data.sheets.indexOf(view.sheet);
        const key = (x) => [data.sheets.indexOf(x.sheet), x.r, x.c];
        const here = [order, sel ? sel.ar : 0, sel ? sel.ac : 0];
        const cmp = (a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2];
        let hit = back ? [...found].reverse().find((x) => cmp(key(x), here) < 0) : found.find((x) => cmp(key(x), here) > 0);
        hit = hit || (back ? found[found.length - 1] : found[0]);
        showFound(hit);
        findStatus(T(`${found.length} 件見つかりました。`, `${found.length} cell(s) found.`));
        return hit;
    }
    function showFound(hit) {
        if (hit.sheet !== view.sheet) draw(hit.sheet);
        setSel(cellSel(hit.r, hit.c), true);
    }
    function findStatus(text) {
        if (findBox) findBox.querySelector(".status").textContent = text;
    }
    // The cell's content with what matches replaced: the text to enter, or null (no match, or
    // nothing to replace in a value a formula gives).
    function replaced(cell) {
        const text = cell.f || cell.v || cell.t || "";
        if (!text) return null;
        const f = Object.assign({}, finder, { lookIn: "formulas" });
        if (!finderRegex(f, false).test(text)) return null;
        // (The text replacing: what it says, `$` included.)
        const next = text.replace(finderRegex(f, true), () => finder.with);
        return next === text ? null : next;
    }
    function replaceOne() {
        if (!editable || busy || !view || !sel) return;
        const cell = view.cells.get(sel.ar * KEY + sel.ac);
        const next = cell && finderRegex(Object.assign({}, finder, { lookIn: "formulas" }), false).test(cell.f || cell.v || cell.t || "") ? replaced(cell) : null;
        if (next === null) {
            findNext(false);
            return;
        }
        remember({ finder, findAfter: true });
        postEdit([{ op: "set", sheet: view.sheet.name, range: address(sel.ar, sel.ac), text: next }]);
    }
    function replaceAll() {
        if (!editable || busy || !view) return;
        const f = Object.assign({}, finder, { lookIn: "formulas" });
        const ops = [];
        for (const hit of findAll(f)) {
            const next = hit.cell ? replaced(hit.cell) : null;
            if (next !== null) ops.push({ op: "set", sheet: hit.sheet.name, range: address(hit.r, hit.c), text: next });
        }
        if (!ops.length) {
            findStatus(T(`「${finder.what}」が見つかりません。`, `Cannot find "${finder.what}".`));
            return;
        }
        remember({ finder, findReplaced: ops.length });
        postEdit(ops);
    }
    function closeFind() {
        if (findBox) findBox.remove();
        findBox = null;
        finder.open = false;
        remember({ finder });
        focusGrid();
    }
    function openFind(replace) {
        if (!view) return;
        if (entry) commit(null);
        closeMenu();
        finder.open = true;
        finder.replace = replace && editable;
        remember({ finder });
        if (findBox) findBox.remove();
        const box = (findBox = document.body.appendChild(el("form", "findbox")));
        box.setAttribute("role", "dialog");
        box.dataset.vscodeContext = JSON.stringify({ preventDefaultContextMenuItems: false });
        const tabs = box.appendChild(el("div", "findtabs"));
        const tabList = tabs.appendChild(el("div", "tablist"));
        const tab = (label, on, act) => {
            const b = tabList.appendChild(el("button", on ? "on" : null, label));
            b.type = "button";
            b.addEventListener("click", act);
        };
        tab(T("検索", "Search"), !finder.replace, () => openFind(false));
        if (editable) tab(T("置換", "Replace"), finder.replace, () => openFind(true));
        const close = tabs.appendChild(el("button", "x iconbtn", "×"));
        close.type = "button";
        close.title = T("閉じる（Esc）", "Close (Esc)");
        close.addEventListener("click", closeFind);
        const field = (label, key) => {
            const line = box.appendChild(el("label", "field"));
            line.appendChild(el("span", null, label));
            const input = line.appendChild(el("input"));
            input.type = "text";
            input.spellcheck = false;
            input.value = finder[key];
            input.addEventListener("input", () => {
                finder[key] = input.value;
                remember({ finder });
            });
            return input;
        };
        const what = field(T("検索する文字列:", "Find what:"), "what");
        if (finder.replace) field(T("置換後の文字列:", "Replace with:"), "with");
        const opts = box.appendChild(el("div", "opts"));
        const check = (label, key) => {
            const line = opts.appendChild(el("label"));
            const input = line.appendChild(el("input"));
            input.type = "checkbox";
            input.checked = !!finder[key];
            input.addEventListener("change", () => {
                finder[key] = input.checked;
                remember({ finder });
            });
            line.appendChild(document.createTextNode(label));
        };
        const choose = (label, key, options) => {
            const line = opts.appendChild(el("label"));
            line.appendChild(document.createTextNode(label));
            const s = line.appendChild(el("select"));
            for (const [value, text] of options) s.appendChild(el("option", null, text)).value = value;
            s.value = finder[key];
            s.addEventListener("change", () => {
                finder[key] = s.value;
                remember({ finder });
            });
        };
        choose(T("検索場所:", "Within:"), "within", [["sheet", T("シート", "Sheet")], ["book", T("ブック", "Workbook")]]);
        if (!finder.replace) choose(T("検索対象:", "Look in:"), "lookIn", [["formulas", T("数式", "Formulas")], ["values", T("値", "Values")], ["notes", T("メモ", "Notes")]]);
        check(T("大文字と小文字を区別する", "Match case"), "matchCase");
        check(T("セル内容が完全に同一であるものを検索する", "Match entire cell contents"), "whole");
        const buttons = box.appendChild(el("div", "buttons"));
        const button = (label, act, cls) => {
            const b = buttons.appendChild(el("button", cls || null, label));
            b.type = "button";
            b.addEventListener("click", () => {
                if (!finder.what) {
                    what.focus();
                    return;
                }
                act();
            });
            return b;
        };
        if (finder.replace) {
            button(T("すべて置換", "Replace All"), replaceAll);
            button(T("置換", "Replace"), replaceOne);
        }
        button(T("すべて検索", "Find All"), () => listFound(findAll(finder)));
        button(T("次を検索", "Find Next"), () => findNext(false), "ok");
        box.appendChild(el("div", "status"));
        box.appendChild(el("div", "found"));
        box.addEventListener("submit", (e) => e.preventDefault());
        box.addEventListener("keydown", (e) => {
            if (e.key === "Escape") {
                e.preventDefault();
                e.stopPropagation();
                closeFind();
            } else if (e.key === "Enter" && e.target.tagName === "INPUT") {
                e.preventDefault();
                e.stopPropagation();
                if (finder.what) findNext(e.shiftKey);
            }
        });
        what.focus();
        what.select();
    }
    function listFound(found) {
        if (!findBox) return;
        const list = findBox.querySelector(".found");
        list.textContent = "";
        findStatus(found.length ? T(`${found.length} 件見つかりました。`, `${found.length} cell(s) found.`) : T(`「${finder.what}」が見つかりません。`, `Cannot find "${finder.what}".`));
        for (const hit of found.slice(0, 1000)) {
            const row = list.appendChild(el("div", "hit"));
            row.appendChild(el("span", "where", `${hit.sheet.name}!${address(hit.r, hit.c)}`));
            row.appendChild(el("span", "what", hit.text));
            row.title = hit.text;
            row.addEventListener("click", () => showFound(hit));
        }
    }

    // ---- the panes frozen: the toolbar's menu

    function freeze(at) {
        if (!editable || !view) return;
        const sheet = view.sheet.name;
        postEdit([at ? { op: "freeze", sheet, at } : { op: "freeze", sheet, off: true }]);
    }
    function openFreeze(anchor) {
        const pop = openPop(anchor, "freezes");
        const v = view;
        if (v.fr || v.fc) popItem(pop, T("ウィンドウ枠固定の解除", "Unfreeze Panes"), () => freeze(null)).dataset.freeze = "off";
        else if (sel && (sel.ar > 0 || sel.ac > 0)) popItem(pop, T("ウィンドウ枠の固定", "Freeze Panes"), () => freeze(address(sel.ar, sel.ac))).dataset.freeze = "here";
        popItem(pop, T("先頭行の固定", "Freeze Top Row"), () => freeze("A2")).dataset.freeze = "row";
        popItem(pop, T("先頭列の固定", "Freeze First Column"), () => freeze("B1")).dataset.freeze = "col";
    }

    // ---- 表示 > 分割: the window split above and to the left of the active cell (counted from
    // the top left cell the workbook shows), or no longer

    function toggleSplit() {
        if (!editable || busy || !view) return;
        const sheet = view.sheet.name;
        if (view.sheet.split) postEdit([{ op: "split", sheet, off: true }]);
        else if (sel && (sel.ar > 0 || sel.ac > 0)) postEdit([{ op: "split", sheet, at: address(sel.ar, sel.ac) }]);
    }

    // ---- データ > リンクの編集: the other workbooks the workbook links to — 値の更新, リンク元の
    // 変更, リンクの解除 (as Excel's dialog; one link at a time)

    function editLinks(chosen) {
        if (!editable || busy || !view) return;
        const links = data.externalLinks || [];
        if (!links.length) return;
        let at = Math.min(chosen || 0, links.length - 1);
        const form = openDialog(T("リンクの編集", "Edit Links"), "namemgr linkmgr");
        const table = form.appendChild(el("div", "namelist"));
        const head = table.appendChild(el("div", "namehead"));
        for (const t of [T("リンク元", "Source"), T("種類", "Type"), T("状態", "Status")]) head.appendChild(el("span", null, t));
        const state = (s) => (s === 0 ? "OK" : s === 1 ? T("エラー: ソースが見つかりません", "Error: Source not found") : T("不明", "Unknown"));
        links.forEach((l, i) => {
            const row = table.appendChild(el("div", `namerow${i === at ? " on" : ""}`));
            row.dataset.link = l.path;
            for (const t of [l.path, T("ワークシート", "Worksheet"), state(l.status)]) row.appendChild(el("span", null, t)).title = t;
            row.addEventListener("mousedown", () => {
                at = i;
                for (const x of table.querySelectorAll(".namerow.on")) x.classList.remove("on");
                row.classList.add("on");
            });
        });
        const tools = form.appendChild(el("div", "condtools"));
        const tool = (label, key, act) => {
            const b = tools.appendChild(el("button", null, label));
            b.type = "button";
            b.dataset.act = key;
            b.addEventListener("click", act);
            return b;
        };
        const sheet = view.sheet.name;
        tool(T("値の更新", "Update Values"), "update", () => {
            closeDialog();
            postEdit([{ op: "externalLink", sheet, action: "update", link: links[at].path }]);
        });
        tool(T("リンク元の変更…", "Change Source…"), "change", () => {
            const was = links[at].path;
            const ask = openDialog(T("リンク元の変更", "Change Source"), "linkchange", () => editLinks(at));
            const input = field(ask, T("新しいリンク元のブック（パス）:", "The workbook to link to (its path):"));
            input.value = was;
            dialogButtons(ask);
            ask.addEventListener("submit", (e) => {
                e.preventDefault();
                const to = input.value.trim();
                if (!to) return;
                closeDialog();
                if (to !== was) postEdit([{ op: "externalLink", sheet, action: "change", link: was, to }]);
            });
            input.focus();
            input.select();
        });
        tool(T("リンクの解除", "Break Link"), "break", () => {
            const was = links[at].path;
            const ask = openDialog(T("リンクの解除", "Break Links"), "linkbreak", () => editLinks(at));
            ask.appendChild(el("p", null, T("リンクを解除すると、そのブックを参照する数式と外部参照はすべて現在の値に変換されます。この操作は元に戻せないので、ブックを別の名前で保存しておくことをお勧めします。", "Breaking links permanently converts formulas and external references to their existing values. Because this cannot be undone, you may want to save a version of this file with a new name.")));
            ask.appendChild(el("p", null, was));
            dialogButtons(ask, T("リンクの解除", "Break Links"));
            ask.addEventListener("submit", (e) => {
                e.preventDefault();
                closeDialog();
                postEdit([{ op: "externalLink", sheet, action: "break", link: was }]);
            });
        });
        const buttons = form.appendChild(el("div", "buttons"));
        const close = buttons.appendChild(el("button", null, T("閉じる", "Close")));
        close.type = "button";
        close.addEventListener("click", () => closeDialog());
    }

    // ---- the keys

    // The rows a page key moves by.
    function pageRows() {
        const g = $("grid");
        const room = g.clientHeight / Z() - rowTop(view, view.fr);
        return Math.max(1, Math.floor(room / Math.max(1, view.sheet.defaultHeight)) - 1);
    }

    function entryKey(e) {
        const input = entryInput();
        const ctrl = e.ctrlKey || e.metaKey;
        // (An input method takes its own keys.)
        if (e.isComposing || e.keyCode === 229) return;
        // The characters' formats: Ctrl+B, I, U, 5 (取り消し線), Ctrl+1 (セルの書式設定: フォント).
        const k = e.key.length === 1 ? e.key.toLowerCase() : e.key;
        if (ctrl && !e.altKey && !e.shiftKey && charTarget() && (["b", "i", "u", "5", "1"].includes(k) || e.code === "Digit5" || e.code === "Digit1" || e.code === "Numpad1")) {
            e.preventDefault();
            if (k === "1" || e.code === "Digit1" || e.code === "Numpad1") askCharFont();
            else toggleFormat({ b: "bold", i: "italic", u: "underline" }[k] || "strike");
            return;
        }
        if (entry.rich && ctrl && !e.altKey && (k === "z" || k === "y")) {
            e.preventDefault();
            richHistory(k === "z" && !e.shiftKey);
            return;
        }
        if (assistKey(e)) {
            e.preventDefault();
            return;
        }
        if (e.key === "Enter") {
            e.preventDefault();
            if (e.altKey) {
                input.setRangeText("\n", input.selectionStart, input.selectionEnd, "end");
                input.dispatchEvent(new Event("input"));
            } else if (ctrl) commit({ fill: true });
            else commit({ move: [e.shiftKey ? -1 : 1, 0] });
        } else if (e.key === "Tab") {
            e.preventDefault();
            commit({ move: [0, e.shiftKey ? -1 : 1] });
        } else if (e.key === "Escape") {
            e.preventDefault();
            cancelEntry();
        } else if (e.key === "F2") {
            e.preventDefault();
            entry.mode = entry.mode === "edit" ? "enter" : "edit";
            entry.point = null;
            showMode();
        } else if (e.key === "F4") {
            e.preventDefault();
            toggleAbsolute();
        } else if (ctrl && !e.altKey && ((e.key === ";" && !e.shiftKey) || e.key === ":")) {
            // Today's date, the time, at the caret.
            e.preventDefault();
            input.setRangeText(nowText(e.key === ":"), input.selectionStart, input.selectionEnd, "end");
            input.dispatchEvent(new Event("input"));
        } else if (entry.mode === "enter" && /^Arrow/.test(e.key) && !e.altKey && pointable()) {
            // Pointing with the arrows: from the cell pointed at (the active cell at first).
            e.preventDefault();
            const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
            const p = entry.point;
            const from = p && p.kind === "cells" ? p.cur : [sel.ar, sel.ac];
            const next = (ctrl ? jump : step)(from[0], from[1], d[0], d[1]);
            grow(next[0], next[1]);
            pointTo(e.shiftKey ? (p && p.kind === "cells" ? p.anchor : from) : next, next, "cells");
            reveal(next[0], next[1]);
        } else if (entry.mode === "enter" && entry.where === "cell" && /^Arrow/.test(e.key) && !ctrl && !e.shiftKey && !e.altKey) {
            // An entry that was typed over the cell is entered by the arrows, as in Excel.
            e.preventDefault();
            const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
            commit({ move: d });
        } else if (entry.point && !["Shift", "Control", "Alt", "Meta"].includes(e.key)) {
            // Any other key (the caret moved, a character typed) ends the pointing.
            entry.point = null;
            showMode();
        }
    }

    document.addEventListener("keydown", (e) => {
        if (dialog) {
            // (As キャンセル: a dialog opened from another goes back to it; a menu over it
            // closes alone.)
            if (e.key === "Escape" && menu) {
                e.preventDefault();
                closeMenu();
            } else if (e.key === "Escape") {
                e.preventDefault();
                const form = subDialog ? subDialog.querySelector("form") : dialog.querySelector("form");
                ((form && form.cancel) || closeDialog)();
            }
            return;
        }
        if (menu && e.key === "Escape") {
            e.preventDefault();
            closeMenu();
            return;
        }
        if (entry) {
            entryKey(e);
            return;
        }
        const ctrl = e.ctrlKey || e.metaKey;
        const key = e.key;
        // Find, replace, go to: from the grid and from the boxes of the page.
        if (view && ctrl && !e.altKey && !e.shiftKey && (key === "f" || key === "F" || key === "h" || key === "H")) {
            e.preventDefault();
            openFind((key === "h" || key === "H") && editable);
            return;
        }
        // Ctrl+P: 印刷プレビュー.
        if (view && ctrl && !e.altKey && !e.shiftKey && (key === "p" || key === "P")) {
            e.preventDefault();
            openPrint();
            return;
        }
        // Ctrl+F3: 名前の管理.
        if (view && editable && ctrl && key === "F3" && !e.altKey && !e.shiftKey) {
            e.preventDefault();
            manageNames();
            return;
        }
        // Alt+Shift+↑: ふりがなの編集.
        if (view && editable && e.altKey && e.shiftKey && !ctrl && key === "ArrowUp" && sel && !dialog) {
            e.preventDefault();
            askPhoneticEdit();
            return;
        }
        // Alt+F10: オブジェクトの選択と表示, opened or closed.
        if (view && editable && e.altKey && !ctrl && !e.shiftKey && key === "F10" && !dialog) {
            e.preventDefault();
            if (paneMode() === "list" && $("pane") && !$("pane").hidden) closePane();
            else openPane("list");
            return;
        }
        // F9: 再計算実行 (what waits to be calculated, in manual calculation).
        if (view && editable && key === "F9" && !e.altKey && !ctrl && !dialog) {
            e.preventDefault();
            calculateNow();
            return;
        }
        // (F5 only where cells are edited: elsewhere it reloads the page, or goes on debugging.)
        if (view && ((key === "F5" && editable && !e.altKey && !ctrl && !e.shiftKey) || (ctrl && !e.altKey && !e.shiftKey && (key === "g" || key === "G")))) {
            e.preventDefault();
            askGoTo();
            return;
        }
        // A curve or a freeform being drawn: Ctrl+Z takes its last point back, Ctrl+Y (or
        // Ctrl+Shift+Z) puts it again.
        if (drawingShape && ctrl && !e.altKey && (key === "z" || key === "Z" || key === "y" || key === "Y")) {
            e.preventDefault();
            freeformHistory(key === "y" || key === "Y" || e.shiftKey);
            return;
        }
        // A freeform being drawn: Enter ends it.
        if (drawingShape && drawingShape.points && key === "Enter") {
            e.preventDefault();
            finishFreeform(false);
            return;
        }
        // The points of a freeform being edited: Esc and Enter end it, Delete deletes the point
        // selected.
        if (pointsEdit && (key === "Escape" || key === "Enter")) {
            e.preventDefault();
            endPoints();
            return;
        }
        // A picture being cropped: Esc and Enter end it.
        if (cropEdit && (key === "Escape" || key === "Enter")) {
            e.preventDefault();
            endCrop();
            return;
        }
        if (pointsEdit && pointsEdit.sel && (key === "Delete" || key === "Backspace")) {
            e.preventDefault();
            deletePoints(selectedPoints());
            return;
        }
        // A shape being drawn: Esc stops.
        if (drawingShape && key === "Escape") {
            e.preventDefault();
            stopDrawing();
            return;
        }
        // The object selected: Delete deletes it, the arrows move it, F2 and Enter edit its text,
        // Esc goes back to the cells.
        if (view && selectedObj && selected && onGrid() && e.altKey && !ctrl && (key === "ArrowLeft" || key === "ArrowRight")) {
            // Alt+← / Alt+→: turned by 15°, as Excel turns a shape.
            e.preventDefault();
            editSelected((o) => turnChange(o, key === "ArrowRight" ? 15 : -15));
            return;
        }
        if (view && selectedObj && selected && onGrid() && !e.altKey) {
            const obj = selectedObj;
            const moves = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
            if (key === "Escape") {
                e.preventDefault();
                clearSelection();
                if (sel) setSel(sel, false);
                return;
            }
            // A character typed: into the shape's text (the input method's too).
            if (!ctrl && editable && !busy && obj.textBox && movable(obj) && (key.length === 1 || key === "Process" || e.keyCode === 229)) {
                editShapeText(obj);
                return;
            }
            if (!ctrl || moves[key]) {
                e.preventDefault();
                if (key === "Delete" || key === "Backspace") deleteObject(obj);
                else if (moves[key]) nudgeObjects(moves[key][0], moves[key][1], ctrl);
                else if (key === "F2" || key === "Enter") editObjectText(obj);
                return;
            }
        }
        if (!view || !sel || !onGrid()) return;
        // A character typed while the box of the active cell has lost the focus (the page drawn
        // again in a frame that was not focused, an input method started while an edit was
        // posted): the box takes it, so that it is typed into the cell, not lost.
        if (editable && !busy && !ctrl && !e.altKey && document.activeElement !== ed && (key.length === 1 || key === "Process" || e.keyCode === 229)) {
            ed.focus({ preventScroll: true });
            return;
        }
        const arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
        let done = true;
        if (e.altKey && ctrl && (key === "v" || key === "V")) askPasteSpecial();
        else if (e.altKey && key === "ArrowDown" && (listAt(sel.ar, sel.ac) || {}).type === "list") openList();
        // (Excel's Shift+Alt+→ and Shift+Alt+←.)
        else if (e.altKey && e.shiftKey && !ctrl && (key === "ArrowRight" || key === "ArrowLeft")) groupSel(key === "ArrowRight");
        else if (e.altKey) done = false;
        else if (arrows[key]) move(arrows[key][0], arrows[key][1], e.shiftKey, ctrl);
        else if (key === "Tab") move(0, e.shiftKey ? -1 : 1, false);
        else if (key === "Enter" && !ctrl) move(e.shiftKey ? -1 : 1, 0, false);
        else if (key === "Home") {
            const [r, c] = ctrl ? [0, 0] : [sel.kind === "cells" ? sel.fr : sel.ar, 0];
            if (e.shiftKey) setSel({ kind: "cells", nr: sel.nr, nc: sel.nc, fr: r, fc: c }, true);
            else setSel(cellSel(r, c), true);
        } else if (key === "PageDown" || key === "PageUp") {
            const n = pageRows() * (key === "PageDown" ? 1 : -1);
            const from = e.shiftKey && sel.kind === "cells" ? sel.fr : sel.ar;
            const r = Math.max(0, Math.min(view.sheet.maxRows - 1, from + n));
            if (e.shiftKey) setSel({ kind: "cells", nr: sel.nr, nc: sel.nc, fr: r, fc: sel.fc }, true);
            else setSel(cellSel(r, sel.ac), true);
        } else if (ctrl && (key === "a" || key === "A")) setSel({ kind: "all", nr: 0, nc: 0, fr: 0, fc: 0 }, false);
        else if (key === "Escape") setClip(null);
        else if (key === "F2" && e.shiftKey && ctrl) askComment();
        else if (key === "F2" && e.shiftKey && !ctrl) askNote();
        else if (key === "F2") beginEntry("edit", null, "cell");
        else if (key === "Delete" || key === "Backspace") clearSel();
        else if (ctrl && !e.shiftKey && (key === "z" || key === "Z")) postHistory("undo");
        else if (ctrl && (key === "y" || key === "Y" || (e.shiftKey && (key === "z" || key === "Z")))) postHistory("redo");
        else if (ctrl && !e.shiftKey && (key === "b" || key === "B")) toggleFormat("bold");
        else if (ctrl && !e.shiftKey && (key === "i" || key === "I")) toggleFormat("italic");
        else if (ctrl && !e.shiftKey && (key === "u" || key === "U")) toggleFormat("underline");
        else if (ctrl && !e.shiftKey && (key === "5" || e.code === "Digit5")) toggleFormat("strike");
        else if (ctrl && e.shiftKey && (key === "l" || key === "L")) toggleFilter();
        else if (ctrl && !e.shiftKey && (key === "t" || key === "T" || key === "l" || key === "L")) askTable();
        else if (ctrl && !e.shiftKey && (key === "k" || key === "K")) askLink();
        else if (ctrl && !e.shiftKey && (key === "1" || e.code === "Digit1" || e.code === "Numpad1")) openCellPane();
        else if (ctrl && !e.shiftKey && (key === "d" || key === "D")) fill("down");
        else if (ctrl && !e.shiftKey && (key === "r" || key === "R")) fill("right");
        else if (ctrl && !e.shiftKey && key === ";") typeNow(false);
        else if (ctrl && key === ":") typeNow(true);
        else if (ctrl && (key === "+" || e.code === "NumpadAdd" || (e.shiftKey && (key === ";" || e.code === "Semicolon" || e.code === "Equal")))) insertOrDelete(true);
        else if (ctrl && (key === "-" || e.code === "NumpadSubtract" || e.code === "Minus")) insertOrDelete(false);
        else done = false;
        if (done) e.preventDefault();
    });
    // A click on the page outside a control gives the keys back to the grid.
    document.addEventListener("mouseup", (e) => {
        // (Nor while a control of the run mode is typed into.)
        if (!entry && !dialog && !runAskBox && !(e.target.closest && e.target.closest("button, input, select, label, textarea, .menu, #side"))) focusGrid();
    });

    // More rows and columns while the sheet is scrolled to its end.
    let pending = false;
    const more = () => {
        if (pending || !view) return;
        pending = true;
        requestAnimationFrame(() => {
            pending = false;
            if (!view) return;
            const before = [view.nrows, view.ncols, view.head];
            view.fill();
            view.hydrateNear();
            if (view.ncols !== before[1]) refreshOverflow(view, before[1]);
            // Wider row headers (more digits) move the columns: the objects follow.
            if (view.head !== before[2]) placeObjects(view);
            if (view.nrows !== before[0] || view.ncols !== before[1] || view.head !== before[2]) placeFrozenLines(view);
            // Whole rows and columns selected reach as far as the grid is drawn.
            if (view.nrows !== before[0] || view.ncols !== before[1] || view.head !== before[2]) drawBoxes();
            if (view.nrows !== before[0] || view.ncols !== before[1] || view.head !== before[2]) placeOutline(view);
            if (view.nrows !== before[0] || view.ncols !== before[1]) placePages(view);
            remember({ scroll: { sheet: view.sheet.name, x: $("grid").scrollLeft, y: $("grid").scrollTop } });
        });
    };
    $("grid").addEventListener("scroll", more, { passive: true });
    $("grid").addEventListener("scroll", liftSelection, { passive: true });
    $("grid").addEventListener("scroll", followOutline, { passive: true });
    window.addEventListener("resize", more);
    // Drawn before the page was laid out (RAS on web: its frame not given its size yet), every
    // place read as 0: the rows and columns as far as the window shows, the text that runs over
    // empty cells, the frozen rows, the objects, the selection. Drawn again once it has its size.
    function drawLaidOut() {
        const g = $("grid");
        if (!view || !view.unlaid || !g.clientWidth) return;
        const at = [g.scrollLeft, g.scrollTop];
        draw(view.sheet);
        scrollTo(at[0], at[1]);
        afterDrawn(view.sheet);
    }
    if (typeof ResizeObserver === "function") new ResizeObserver(drawLaidOut).observe($("grid"));

    // Columns added after text that runs over them: their gridlines too.
    function refreshOverflow(v, from) {
        for (const key of v.noRight) {
            const c = key % KEY;
            if (c < from) continue;
            const tr = v.trs.get(Math.floor(key / KEY));
            const td = tr && Array.from(tr.children).find((x) => x.c === c);
            if (td) {
                td.classList.add("nogr");
                v.paintBorders(td);
            }
        }
    }

    /**
     * A path of a text warp (flat x,y in pt; k px per pt) measured along its length: at(s) is the
     * point and the unit tangent at the length s (px).
     */
    function track(flat, k) {
        const pts = [];
        for (let i = 0; i + 1 < flat.length; i += 2) pts.push([flat[i] * k, flat[i + 1] * k]);
        const len = [0];
        for (let i = 1; i < pts.length; i++) len.push(len[i - 1] + Math.hypot(pts[i][0] - pts[i - 1][0], pts[i][1] - pts[i - 1][1]));
        const total = len[len.length - 1];
        const at = (s) => {
            s = Math.max(0, Math.min(total, s));
            let i = 1;
            while (i < pts.length - 1 && len[i] < s) i++;
            // The tangent of the segment (skipping empty ones).
            let j = i;
            while (j < pts.length - 1 && len[j] - len[j - 1] < 1e-9) j++;
            const [a, b] = [pts[j - 1], pts[j]];
            const d = Math.hypot(b[0] - a[0], b[1] - a[1]) || 1;
            const seg = len[i] - len[i - 1];
            const f = seg > 1e-9 ? (s - len[i - 1]) / seg : 0;
            const [p, q] = [pts[i - 1], pts[i]];
            return { x: p[0] + (q[0] - p[0]) * f, y: p[1] + (q[1] - p[1]) * f, tx: (b[0] - a[0]) / d, ty: (b[1] - a[1]) / d };
        };
        return { total, at, frac: (u) => at(u * total) };
    }

    /**
     * WordArt's text warps (bodyPr's prstTxWarp), as xljs prints them: the lines of a .warp box
     * are laid out along the warp's paths (data-warp: { w, h, paths } in pt), each character with
     * its own affine transform. Paths in pairs are the top and bottom of a band, and the band's
     * lines are stretched to fill it; a single path (an arch, a circle, the lines of a button)
     * carries its lines standing on it, stretched along it, on the side of the box's center.
     * Lines are shared out among the bands (or single paths) in order.
     */
    function warpText(root) {
        for (const box of root.querySelectorAll(".warp")) {
            let spec;
            try {
                spec = JSON.parse(box.dataset.warp);
            } catch (e) {
                continue;
            }
            const k = box.offsetWidth / spec.w;
            if (!(k > 0) || !spec.paths || !spec.paths.length) continue;
            const paths = spec.paths.map((p) => track(p, k));
            // The lines: paragraphs, split at <br>.
            const lines = [];
            for (const p of box.querySelectorAll("p")) {
                let line = [];
                lines.push(line);
                for (const node of p.childNodes) {
                    if (node.nodeName === "BR") lines.push((line = []));
                    else if (node.nodeType === 1 && node.textContent) line.push(node);
                }
            }
            // Each character as a span of its run, measured on a row as it is set.
            const meas = document.createElement("div");
            meas.style.cssText = "position:absolute;left:0;top:0;visibility:hidden";
            box.append(meas);
            const laid = lines.map((runs) => {
                const row = document.createElement("div");
                row.style.cssText = "position:absolute;left:0;top:0;white-space:pre";
                meas.append(row);
                const chars = [];
                for (const run of runs) {
                    // A run with an inner &nbsp; (empty paragraph) is a blank line.
                    if (run.textContent === " ") continue;
                    for (const ch of Array.from(run.textContent)) {
                        const s = run.cloneNode(false);
                        s.textContent = ch;
                        row.append(s);
                        chars.push(s);
                    }
                }
                const xs = chars.map((s) => s.offsetLeft);
                for (const s of chars) Object.assign(s.style, { position: "absolute", left: "0", top: "0", margin: "0", transformOrigin: "0 0", whiteSpace: "pre" });
                const items = chars.map((s, i) => ({ s, x: xs[i], w: s.offsetWidth, h: s.offsetHeight }));
                const W = Math.max(0, ...items.map((c) => c.x + c.w));
                const H = Math.max(0, ...items.map((c) => c.h));
                return { items, W, H };
            });
            meas.remove();
            if (!laid.some((l) => l.items.length)) continue;
            const pairs = paths.length % 2 === 0;
            const slots = pairs ? paths.length / 2 : paths.length;
            const groups = Array.from({ length: slots }, () => []);
            laid.forEach((l, i) => groups[Math.min(slots - 1, Math.floor((i * slots) / laid.length))].push(l));
            const out = [];
            // Puts the character c (or its part from u0 to u1, clipped to it) with the corners
            // tl, tr (of that part) and bl.
            const place = (c, tl, tr, bl, u0 = 0, u1 = c.w) => {
                if (!(c.w > 0 && c.h > 0 && u1 > u0)) return;
                const a = (tr.x - tl.x) / (u1 - u0),
                    b = (tr.y - tl.y) / (u1 - u0);
                const m = [a, b, (bl.x - tl.x) / c.h, (bl.y - tl.y) / c.h, tl.x - a * u0, tl.y - b * u0];
                if (!m.every(Number.isFinite)) return;
                const s = u0 > 0 || u1 < c.w ? c.s.cloneNode(true) : c.s;
                s.style.transform = `matrix(${m.join(",")})`;
                if (s !== c.s) {
                    // Strips overlap a little so that no seam shows; the outer ones (and all
                    // above and below) are open for outlines, shadows and glows.
                    const l = u0 > 0 ? `${u0 - 0.4}px` : "-100%",
                        r = u1 < c.w ? `${c.w - u1 - 0.4}px` : "-100%";
                    s.style.clipPath = `inset(-100% ${r} -100% ${l})`;
                }
                // A gradient spans the line, not each character.
                if (s.style.backgroundImage) {
                    s.style.backgroundSize = `${c.lineW}px ${c.lineH}px`;
                    s.style.backgroundPosition = `${-c.x}px ${-(c.lineH - c.h)}px`;
                }
                out.push(s);
            };
            const cx = (spec.w * k) / 2,
                cy = (spec.h * k) / 2;
            groups.forEach((group, g) => {
                const m = group.length;
                group.forEach((line, li) => {
                    const { W, H } = line;
                    if (!(W > 0 && H > 0)) return;
                    for (const c of line.items) Object.assign(c, { lineW: W, lineH: H });
                    if (pairs) {
                        // Between the top and bottom paths, this line's share of the band.
                        const [top, bottom] = [paths[2 * g], paths[2 * g + 1]];
                        const pt = (x, y) => {
                            const a = top.frac(x / W),
                                b = bottom.frac(x / W);
                            const t = (li + y / H) / m;
                            return { x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t };
                        };
                        for (const c of line.items) {
                            // In vertical strips (about 5pt wide), each through its middle: its
                            // center line and its width at half height.
                            const y0 = H - c.h;
                            const n = Math.max(1, Math.min(16, Math.round(c.w / (5 * k))));
                            for (let i = 0; i < n; i++) {
                                const u0 = (c.w * i) / n,
                                    u1 = (c.w * (i + 1)) / n,
                                    xm = c.x + (u0 + u1) / 2;
                                const tm = pt(xm, y0),
                                    bm = pt(xm, H),
                                    l = pt(c.x + u0, y0 + c.h / 2),
                                    r = pt(c.x + u1, y0 + c.h / 2);
                                const hx = (r.x - l.x) / 2,
                                    hy = (r.y - l.y) / 2;
                                place(c, { x: tm.x - hx, y: tm.y - hy }, { x: tm.x + hx, y: tm.y + hy }, { x: bm.x - hx, y: bm.y - hy }, u0, u1);
                            }
                        }
                        return;
                    }
                    // Standing on the path, stretched along it.
                    const path = paths[g];
                    const kx = path.total / W;
                    const mid = path.at(path.total / 2);
                    const side = mid.ty * (cx - mid.x) - mid.tx * (cy - mid.y);
                    // The distance of the line's top from the path, along "up".
                    const a = side > H / 2 ? (m - li) * H : side < -H / 2 ? -li * H : (m / 2 - li) * H;
                    for (const c of line.items) {
                        // Centered on the path's point under the character's middle, across it
                        // as wide as the chord it takes, upright to it.
                        const p0 = path.at(c.x * kx),
                            p1 = path.at((c.x + c.w) * kx),
                            pm = path.at((c.x + c.w / 2) * kx);
                        const up = { x: pm.ty, y: -pm.tx };
                        const half = Math.hypot(p1.x - p0.x, p1.y - p0.y) / 2;
                        const hx = pm.tx * half,
                            hy = pm.ty * half;
                        const top = a - (H - c.h);
                        const tx = pm.x + up.x * top,
                            ty = pm.y + up.y * top;
                        place(c, { x: tx - hx, y: ty - hy }, { x: tx + hx, y: ty + hy }, { x: tx - hx - up.x * c.h, y: ty - hy - up.y * c.h });
                    }
                });
            });
            box.replaceChildren(...out);
        }
    }

    $("formulas").classList.toggle("on", formulas);
    $("formulas").setAttribute("aria-pressed", String(formulas));
    // Ctrl+` (Ctrl+Shift+@ on a Japanese keyboard), as in Excel.
    document.addEventListener("keydown", (e) => {
        if (e.ctrlKey && !e.altKey && (e.key === "`" || e.code === "Backquote")) {
            e.preventDefault();
            e.stopPropagation();
            showFormulas(!formulas);
        }
    });

    // Where the workbook is used as in Excel (`data.excel`: RAS on web), the page that holds
    // this one saves it, opens another, lists the macros and shows the code (Alt+F11), as Excel's keys do (not the
    // browser: Ctrl+S would save this page), and opens a workbook dropped on the sheet.
    if (data.excel && vscode) {
        // A key as `Application.OnKey` names it (`ctrl+alt+shift+` those held, then `A`, `1`, `F2`, `ENTER`).
        const NAMED = {
            Enter: "ENTER", Tab: "TAB", Escape: "ESCAPE", Delete: "DELETE", Backspace: "BACKSPACE", Home: "HOME", End: "END", PageUp: "PAGEUP", PageDown: "PAGEDOWN",
            ArrowUp: "UP", ArrowDown: "DOWN", ArrowLeft: "LEFT", ArrowRight: "RIGHT", Insert: "INSERT", CapsLock: "CAPSLOCK", NumLock: "NUMLOCK", ScrollLock: "SCROLLLOCK",
            Pause: "BREAK", Help: "HELP", Clear: "CLEAR",
        };
        const keyName = (e) => {
            let key = NAMED[e.key] || (/^F([1-9]|1[0-5])$/.test(e.key) ? e.key : null);
            if (!key) {
                const m = /^(?:Key([A-Z])|Digit([0-9]))$/.exec(e.code || "");
                key = m ? m[1] || m[2] : e.key.length === 1 ? e.key.toUpperCase() : null;
            }
            return key && `${e.ctrlKey || e.metaKey ? "ctrl+" : ""}${e.altKey ? "alt+" : ""}${e.shiftKey ? "shift+" : ""}${key}`;
        };
        window.addEventListener(
            "keydown",
            (e) => {
                // A key the program's `OnKey` takes, on the sheet (not while a cell or a box is edited), runs its macro.
                if (onKeys.size && runMode && !e.isComposing && !entry && onGrid()) {
                    const name = keyName(e);
                    if (name && onKeys.has(name)) {
                        e.preventDefault();
                        e.stopPropagation();
                        vscode.postMessage({ type: "key", key: name });
                        return;
                    }
                }
                const mod = e.ctrlKey || e.metaKey;
                const k = e.key.toLowerCase();
                const key = mod && !e.altKey && k === "s" ? (e.shiftKey ? "saveAs" : "save") : mod && !e.altKey && !e.shiftKey && k === "o" ? "open" : e.altKey && !mod && e.key === "F8" ? "macros" : e.altKey && !mod && e.key === "F11" ? "vbe" : null;
                if (!key) return;
                e.preventDefault();
                e.stopPropagation();
                vscode.postMessage({ type: "shortcut", key });
            },
            true,
        );
        const files = (e) => !!e.dataTransfer && [...e.dataTransfer.types].includes("Files");
        document.addEventListener("dragover", (e) => {
            if (!files(e)) return;
            e.preventDefault();
            e.dataTransfer.dropEffect = "copy";
            document.body.classList.add("dropping");
        });
        document.addEventListener("dragleave", (e) => {
            if (!e.relatedTarget) document.body.classList.remove("dropping");
        });
        document.addEventListener("drop", (e) => {
            document.body.classList.remove("dropping");
            const file = e.dataTransfer && e.dataTransfer.files[0];
            if (!file) return;
            e.preventDefault();
            vscode.postMessage({ type: "openFile", file });
        });
    }

    const total = Object.values(changes).reduce((n, list) => n + list.length, 0);
    if (data.diff) {
        $("summary").textContent = total || data.diff.structure.length ? T(`${data.diff.before} からの変更: セル ${total} 個`, `Changes since ${data.diff.before}: ${total} cells`) : T(`${data.diff.before} からの変更はありません`, `No changes since ${data.diff.before}`);
    }
    // ---- the tabs of the sheets: a click shows one. Where the workbook is edited, their menu
    // inserts, removes, renames and copies sheets and colors a tab, a double click on one
    // renames it there, and ＋ inserts a sheet, as Excel's tabs do. The editor makes the change
    // (in the project's workbook, with the files of objects/) and draws the page again.

    // What is wrong with `name` for a sheet's tab (`but`: the sheet that has it now).
    function sheetNameProblem(name, but) {
        if (!name) return T("シート名を入力してください。", "Enter a sheet name.");
        if ([...name].length > 31 || /[:\\/?*[\]]/.test(name) || name.startsWith("'") || name.endsWith("'")) return T("シート名は 31 文字までで、: \\ / ? * [ ] は使えません（前後を ' にもできません）。", "A sheet name has at most 31 characters and cannot contain : \\ / ? * [ ] (nor begin or end with ').");
        if (data.sheets.some((s) => s !== but && s.name.toLowerCase() === name.toLowerCase())) return T(`「${name}」という名前のシートは既にあります。`, `A sheet named "${name}" already exists.`);
        return "";
    }
    function codeNameProblem(code) {
        if (!code) return "";
        if (!/^\p{L}[\p{L}\p{N}_]*$/u.test(code) || [...code].length > 31) return T("コード名は、文字で始まり、文字・数字・_ だけの 31 文字までの名前にしてください。", "A code name starts with a letter and has only letters, digits and _, up to 31 characters.");
        if (data.sheets.some((s) => (s.codeName || "").toLowerCase() === code.toLowerCase())) return T(`コード名 ${code} は、ほかのシートが使っています。`, `The code name ${code} is used by another sheet.`);
        return "";
    }
    const takenName = (name) => data.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase() || (s.codeName || "").toLowerCase() === name.toLowerCase());
    // `m`: { action: "add" | "copy" | "remove" | "rename", sheet, name, codeName, color };
    // `show`: the sheet shown when the page is drawn again.
    function postSheet(m, show) {
        if (!editable || busy) return;
        if (structureLocked()) return;
        if (runLocked()) {
            showError(RUN_ONLY);
            return;
        }
        setClip(null);
        setBusy(true);
        if (show) remember({ sheet: show });
        vscode.postMessage({ type: "sheet", ...m });
    }
    // "挿入": a new sheet after `after`, its name, code name and color asked at once.
    function askNewSheet(after) {
        if (structureLocked()) return;
        if (!editable || busy) return;
        if (entry) commit(null);
        const form = openDialog(T("シートの挿入", "Insert Sheet"), "sheetdlg");
        let n = data.sheets.length + 1;
        while (takenName(`Sheet${n}`)) n++;
        const name = field(form, T("シート名", "Sheet name"));
        name.value = `Sheet${n}`;
        name.maxLength = 31;
        const code = field(form, T("コード名", "Code name"));
        code.placeholder = T("空欄なら自動で付けます", "Given automatically when left blank");
        code.maxLength = 31;
        const line = form.appendChild(el("div", "tabcolor"));
        line.appendChild(el("span", "lbl", T("見出しの色", "Tab color")));
        const swatches = line.appendChild(el("div", "swatches"));
        let color = null;
        const swatch = (c, title) => {
            const b = swatches.appendChild(el("button", c ? "swatch" : "swatch none"));
            b.type = "button";
            b.title = title;
            if (c) b.style.background = c;
            b.classList.toggle("on", c === color);
            b.addEventListener("click", () => {
                color = c;
                for (const x of swatches.children) x.classList.toggle("on", x === b);
            });
        };
        swatch(null, T("色なし", "No Color"));
        for (const c of PALETTE) swatch(c.toUpperCase(), c.toUpperCase());
        form.appendChild(el("div", "hint", T("コード名は、プログラムからシートを指す名前です（Sheet1.Range(\"A1\") の Sheet1、objects/Sheet1.ras）。", "The code name is the name a program uses for the sheet (Sheet1 of Sheet1.Range(\"A1\"), objects/Sheet1.ras).")));
        dialogButtons(form);
        const validate = () => {
            name.setCustomValidity(sheetNameProblem(name.value.trim()));
            code.setCustomValidity(codeNameProblem(code.value.trim()));
        };
        name.addEventListener("input", validate);
        code.addEventListener("input", validate);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            validate();
            if (!form.reportValidity()) return;
            closeDialog();
            const n = name.value.trim();
            postSheet({ action: "add", sheet: after.name, name: n, codeName: code.value.trim(), color }, n);
        });
        name.focus();
        name.select();
    }
    // "名前の変更" (a double click on the tab): the name edited on the tab; Enter (or a click
    // elsewhere) changes it, Esc does not.
    function renameTab(b) {
        if (structureLocked()) return;
        if (!editable || busy || b.querySelector("input")) return;
        if (entry) commit(null);
        closeMenu();
        const sheet = b.sheet;
        const input = el("input", "tabname");
        input.type = "text";
        input.value = sheet.name;
        input.maxLength = 31;
        input.spellcheck = false;
        const fit = () => (input.style.width = `${Math.max(3, [...input.value].length + 1)}em`);
        fit();
        b.textContent = "";
        b.appendChild(input);
        let done = false;
        const finish = (change) => {
            if (done) return;
            const name = input.value.trim();
            const problem = change && name !== sheet.name ? sheetNameProblem(name, sheet) : "";
            if (problem && change === "enter") {
                input.setCustomValidity(problem);
                input.reportValidity();
                return;
            }
            done = true;
            labelTab(b);
            if (problem) showError(problem);
            else if (change && name !== sheet.name) {
                b.firstChild.textContent = name;
                postSheet({ action: "rename", sheet: sheet.name, name }, name);
            }
            focusGrid();
        };
        input.addEventListener("keydown", (e) => {
            e.stopPropagation();
            if (e.isComposing || e.keyCode === 229) return;
            if (e.key === "Enter") {
                e.preventDefault();
                finish("enter");
            } else if (e.key === "Escape") {
                e.preventDefault();
                finish(null);
            }
        });
        input.addEventListener("input", () => {
            input.setCustomValidity("");
            fit();
        });
        input.addEventListener("blur", () => finish("blur"));
        for (const type of ["click", "dblclick", "mousedown", "contextmenu"]) input.addEventListener(type, (e) => e.stopPropagation());
        input.focus();
        input.select();
    }
    function removeSheet(sheet) {
        if (structureLocked()) return;
        if (data.sheets.filter((s) => s !== sheet && s.visible === "visible").length === 0) {
            showError(T("表示されているシートがほかに無いため、削除できません。", "There are no other visible sheets, so this one cannot be deleted."));
            return;
        }
        const others = data.sheets.filter((s) => s !== sheet);
        const next = others[Math.min(data.sheets.indexOf(sheet), others.length - 1)];
        postSheet({ action: "remove", sheet: sheet.name, codeName: sheet.codeName || "" }, next && next.name);
    }
    function copySheet(sheet) {
        let n = 2;
        const base = (k) => `${sheet.name.slice(0, 31 - ` (${k})`.length)} (${k})`;
        while (takenName(base(n))) n++;
        postSheet({ action: "copy", sheet: sheet.name }, base(n));
    }
    function openTabMenu(x, y, b) {
        const sheet = b.sheet;
        showMenu(x, y, [
            [T("挿入…", "Insert…"), () => askNewSheet(sheet), ""],
            [T("削除", "Delete"), () => removeSheet(sheet), ""],
            [T("名前の変更", "Rename"), () => renameTab(b), ""],
            [T("コピーを作成", "Make a copy"), () => copySheet(sheet), ""],
            [T("移動またはコピー…", "Move or Copy…"), () => askMoveOrCopy(sheet), ""],
            null,
            sheet.protection ? [T("シート保護の解除…", "Unprotect Sheet…"), () => askUnprotect(sheet), ""] : [T("シートの保護…", "Protect Sheet…"), () => askProtect(sheet), ""],
            [T("シート見出しの色…", "Tab Color…"), () => openColors(b, "tab", T("色なし", "No Color"), (color) => postEdit([{ op: "tabColor", sheet: sheet.name, color }])), ""],
            [T("シートの設定…", "Sheet Settings…"), () => openSheetPane("general"), ""],
            null,
            [T("非表示", "Hide"), () => hideSheet(sheet), ""],
            ...(data.sheets.some(unhidable) ? [[T("再表示…", "Unhide…"), askUnhideSheets, ""]] : []),
        ]);
    }
    // A tab colored: filled with its color made a little lighter (the name in black or white,
    // whichever reads), the tab shown with a tint of it (underlined, as every tab shown, in the accent).
    function paintTab(b, color) {
        const m = /^#?([0-9a-f]{6})$/i.exec(color || "");
        if (!m) return;
        const rgb = [0, 2, 4].map((i) => parseInt(m[1].slice(i, i + 2), 16));
        const mix = (t) => "#" + rgb.map((c) => Math.round(c + (255 - c) * t).toString(16).padStart(2, "0")).join("");
        const light = rgb.map((c) => c + (255 - c) * 0.25);
        const lum = light.map((c) => ((c /= 255) <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)).reduce((a, c, i) => a + c * [0.2126, 0.7152, 0.0722][i], 0);
        b.style.setProperty("--tab-bg", mix(0.25));
        b.style.setProperty("--tab-ink", lum > 0.4 ? "#222" : "#fff");
        b.style.setProperty("--tab-tint", mix(0.88));
        b.classList.add("colored");
    }
    // The tab's name, and the number of the cells changed.
    function labelTab(b) {
        const sheet = b.sheet;
        b.textContent = "";
        b.appendChild(el("span", null, sheet.name));
        if (sheet.visible !== "visible") b.appendChild(document.createTextNode(T("（非表示）", "(hidden)")));
        const n = (changes[sheet.name] || []).length;
        if (n) b.appendChild(el("span", "badge", String(n)));
    }
    // The tabs of the sheets (again when the workbook is drawn again in place).
    function makeTabs() {
    $("tabs").textContent = "";
    // ☰ at the left end (kept in view while the tabs scroll): the sheets in a list, one chosen
    // shown, as Excel's list of the sheets (the right click on its arrows) does.
    const list = $("tabs").appendChild(el("button", "sheetlist"));
    list.type = "button";
    list.title = T("シートの一覧", "All sheets");
    list.setAttribute("aria-label", T("シートの一覧", "All sheets"));
    list.innerHTML = '<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" aria-hidden="true"><path d="M2.5 4h11M2.5 8h11M2.5 12h11"/></svg>';
    list.addEventListener("click", () => {
        const sheets = data.sheets.filter(hasTab);
        const r = list.getBoundingClientRect();
        showMenu(r.left, r.top, sheets.map((sheet) => [sheet.visible === "visible" ? sheet.name : T(`${sheet.name}（非表示）`, `${sheet.name} (hidden)`), () => pointAway(sheet) || draw(sheet), ""]));
        if (!menu) return;
        menu.classList.add("sheetlist");
        sheets.forEach((sheet, i) => menu.children[i].classList.toggle("on", !!view && view.sheet === sheet));
        // (Above the button.)
        menu.style.top = `${Math.max(0, r.top - menu.offsetHeight - 2)}px`;
        const on = menu.querySelector("button.on");
        if (on) on.scrollIntoView({ block: "nearest" });
    });
    for (const sheet of data.sheets) {
        // (Where the workbook is used as in Excel, a hidden sheet has no tab.)
        if (!hasTab(sheet)) continue;
        const b = el("button", sheet.visible === "visible" ? null : "hidden");
        b.type = "button";
        b.sheet = sheet;
        labelTab(b);
        if (sheet.tabColor) {
            paintTab(b, sheet.tabColor);
        }
        // (While a formula is typed: its references to that sheet's cells, pointAway.)
        b.addEventListener("mousedown", (e) => {
            if (entry && pointable()) e.preventDefault();
        });
        b.addEventListener("click", () => {
            if (!b.querySelector("input") && !pointAway(b.sheet)) draw(b.sheet);
        });
        if (editable) {
            b.title = T("ダブルクリックで名前を変更", "Double-click to rename");
            b.dataset.vscodeContext = JSON.stringify({ preventDefaultContextMenuItems: true });
            b.addEventListener("dblclick", (e) => {
                e.preventDefault();
                renameTab(b);
            });
            b.addEventListener("contextmenu", (e) => {
                e.preventDefault();
                e.stopPropagation();
                if (busy) return;
                if (view && view.sheet !== b.sheet) draw(b.sheet);
                openTabMenu(e.clientX, e.clientY, b);
            });
        }
        $("tabs").appendChild(b);
    }
    if (editable) {
        // Excel's ⊕ right after the last tab (kept in view while the tabs scroll): the new sheet
        // goes at the right end of the tabs ("挿入…" of a tab's menu puts it after that tab).
        const add = $("tabs").appendChild(el("button", "addsheet"));
        add.type = "button";
        add.title = T("新しいシート", "New sheet");
        add.setAttribute("aria-label", T("新しいシート", "New sheet"));
        add.innerHTML = '<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linecap="round" aria-hidden="true"><circle cx="8" cy="8" r="6.5"/><path d="M8 4.5v7M4.5 8h7"/></svg>';
        add.addEventListener("click", () => {
            const after = data.sheets[data.sheets.length - 1];
            if (after) askNewSheet(after);
        });
    }
    }
    makeTabs();
    const side = $("side");
    if (data.diff && (total || data.diff.structure.length)) {
        const head = side.appendChild(el("div", "diffhead"));
        head.appendChild(el("h2", null, T("変更されたセル", "Changed cells")));
        // Written into a file by the page that holds this one (the editor, RAS on web), which
        // knows both workbooks: as CSV, Markdown, text, JSON, or this page as HTML.
        if (vscode) {
            const b = head.appendChild(el("button", null, T("書き出す…", "Export…")));
            b.type = "button";
            b.title = T("差分をファイルに書き出す", "Write the differences into a file");
            b.addEventListener("click", () => {
                const r = b.getBoundingClientRect();
                const exp = (format) => () => vscode.postMessage({ type: "exportDiff", format });
                showMenu(r.left, r.bottom + 2, [
                    [T("CSV（Excel で開ける表）", "CSV (a table for Excel)"), exp("csv")],
                    [T("Markdown（シートごとの表）", "Markdown (a table for each sheet)"), exp("markdown")],
                    [T("テキスト", "Text"), exp("text")],
                    ["JSON", exp("json")],
                    null,
                    [T("HTML（このグリッドのページ）", "HTML (this grid as a page)"), exp("html")],
                ]);
            });
        }
        const lines = data.diff.lines || {};
        // (The rows and columns inserted and deleted are listed with their sheet's cells.)
        const ofSheets = new Set(Object.values(lines).flatMap((list) => list.map((x) => x.text)));
        for (const line of data.diff.structure) if (!ofSheets.has(line)) side.appendChild(el("div", "structure", line));
        for (const sheet of data.sheets) {
            const list = changes[sheet.name] || [];
            const moved = lines[sheet.name] || [];
            if (!list.length && !moved.length) continue;
            side.appendChild(el("div", "sheet", sheet.name));
            // The rows and columns inserted and deleted: a click shows where; the cells deleted
            // with them, as they were.
            for (const x of moved) {
                const row = el("div", "change");
                row.textContent = x.text.replace(/^~ [^:]*: /, "");
                row.title = x.text;
                const at = x.c ? `${colName(x.at)}1` : `A${x.at + 1}`;
                row.addEventListener("click", () => go(sheet.name, at));
                side.appendChild(row);
                if (x.removed && x.removed.length) {
                    const box = side.appendChild(el("details", "removed"));
                    box.appendChild(el("summary", null, T(`削除されたセル ${x.removed.length} 個`, `${x.removed.length} cells deleted`)));
                    for (const [a, v] of x.removed) {
                        const d = box.appendChild(el("div", null, `${a}: ${v}`));
                        d.title = `${a}: ${v}`;
                    }
                }
            }
            for (const x of list.slice(0, 500)) {
                const row = el("div", "change");
                row.appendChild(el("b", null, x.a));
                if (x.from) row.appendChild(el("span", "from", `← ${x.from}`));
                row.appendChild(document.createTextNode(`${x.before} → ${x.after}`));
                row.title = x.from ? `${x.a} (← ${x.from}): ${x.before} → ${x.after}` : `${x.a}: ${x.before} → ${x.after}`;
                row.addEventListener("click", () => go(sheet.name, x.a));
                side.appendChild(row);
            }
            if (list.length > 500) side.appendChild(el("div", "structure", T(`…ほか ${list.length - 500} 個`, `… ${list.length - 500} more`)));
        }
    } else {
        side.hidden = true;
    }
    // The sheet asked for, else the one shown last time, else the first with changes, else the active one.
    const tabbed = data.sheets.filter(hasTab);
    const first =
        (data.focus && tabbed.find((s) => s.name === data.active)) ||
        tabbed.find((s) => s.name === saved.sheet) ||
        tabbed.find((s) => (changes[s.name] || []).length) ||
        tabbed.find((s) => s.name === data.active) ||
        tabbed.find((s) => s.visible === "visible") ||
        tabbed[0] ||
        data.sheets[0];
    if (first) {
        const again = saved.sheet === first.name && saved.scroll && saved.scroll.sheet === first.name ? saved.scroll : null;
        draw(first);
        const list = changes[first.name] || [];
        if (list.length && saved.sheet !== first.name) go(first.name, list[0].a);
        // Drawn again (after an edit, at a stop of the debugger): where it was.
        if (again) scrollTo(again.x, again.y);
        afterDrawn(first);
    } else {
        $("grid").appendChild(el("div", "empty", T("シートがありません", "No sheets")));
    }
    // What the page does once the sheet is drawn, the first time or again (after an edit).
    function afterDrawn(first) {
        if (placeLater && !first.pending) {
            const { sheet, text } = placeLater;
            placeLater = null;
            if (sheet === first.name) goTo(text);
        }
        if (view && !runMode) pickObject(view);
        focusGrid();
        // The box of find and replace, open again after a replacement.
        if (finder.open) {
            openFind(finder.replace);
            if (saved.findAfter) findNext(false);
            if (saved.findReplaced) findStatus(T(`${saved.findReplaced} 件を置換しました。`, `Replaced ${saved.findReplaced} cell(s).`));
            remember({ findAfter: false, findReplaced: 0 });
        }
        if (saved.notice) {
            const notice = saved.notice;
            remember({ notice: null });
            infoBox(notice);
        }
        // Fonts that come late change the heights of rows: the objects follow them.
        if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => view && view.sheet === first && placeObjects(view));
        if (document.fonts && document.fonts.ready) document.fonts.ready.then(tellFontDigits);
        else tellFontDigits();
    }

    // The width of the widest digit of the workbook's font (em), as this browser draws it (a
    // font the computer does not have: the one drawn in its place, as Excel draws it): given to
    // the host when the pages were worked out without it, or with another, for it to work them
    // out again (the columns print as wide as the digits are). Once for a width: the host may
    // not take it.
    function tellFontDigits() {
        if (!vscode) return;
        const s = data.sheets.find((x) => x.pages);
        if (!s) return;
        const f = bookFont(s);
        // (A font this computer does not have is not told: the browser draws it in another than
        // Excel draws it in, whose widths the workbook's pages are worked out with.)
        const quote = (n) => `'${n.replace(/['\\;"]/g, "")}'`;
        const own = quote(f.name) + (FONT_ALIASES[f.name] ? `,${quote(FONT_ALIASES[f.name])}` : "");
        const width = (family, text) => {
            measurer.font = `1000px ${family}`;
            return measurer.measureText(text).width;
        };
        if (width(`${own},monospace`, "0123456789abcxyz") !== width(`${own},serif`, "0123456789abcxyz")) return;
        let w = 0;
        for (const d of "0123456789") w = Math.max(w, width(`${own},monospace`, d));
        const em = Math.round(w) / 1000;
        const told = (saved.fontDigits || {})[f.name];
        if (!(em > 0) || told === em || (s.pages.digit != null && Math.abs(s.pages.digit - em) < 0.0015)) return;
        remember({ fontDigits: { ...(saved.fontDigits || {}), [f.name]: em } });
        vscode.postMessage({ type: "fontDigits", digits: { [f.name]: em } });
    }
