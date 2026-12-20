    // ---- the pane at the right: the format of the object selected (as the form designer's
    // properties), the objects of the sheet (オブジェクトの選択と表示), or its comments
    // (コメントの表示, also where the workbook is only shown)
    // `saved.pane`: "format", "cells", "list", "comments", "page" (ページ設定), "sheet"
    // (シートの設定), "pivot" (ピボットテーブルのフィールド, which "format" shows too while the
    // active cell is in a pivot table), or null (closed);
    // the format is shown until it is closed.

    function paneMode() {
        return saved.pane === undefined ? "format" : saved.pane;
    }
    function openPane(mode, focus) {
        remember({ pane: mode });
        renderPane(focus);
    }
    function closePane() {
        remember({ pane: null });
        renderPane();
        placeCard();
        focusGrid();
    }
    function objectLabel(obj) {
        // (A form control may have no name: its text, as it shows.)
        return obj.name || (isControl(obj) && obj.text ? obj.text : obj.shapeId !== undefined ? `_x0000_s${obj.shapeId}` : T("（名前なし）", "(no name)"));
    }
    // The last press on a stop of a gradient's bar (`{ i, at }`), for its double click.
    let gradientPress = null;
    function renderPane(focus) {
        let pane = $("pane");
        // The field to focus when the pane is drawn again after an edit (`saved.paneFocus`).
        if (!focus && saved.paneFocus) {
            focus = saved.paneFocus;
            remember({ paneFocus: null });
        }
        const mode = paneMode();
        const obj = selected && movable(selectedObj) ? selectedObj : null;
        // "cells": セルの書式設定, which gives way to the format of an object selected.
        const shape = !!obj && (mode === "format" || mode === "cells");
        const cells = !obj && mode === "cells" && !!sel;
        const comments = mode === "comments";
        // "page": ページ設定 (of the sheet shown).
        const page = mode === "page" && editable && !runLocked();
        // "sheet": シートの設定 (of the sheet shown).
        const sheetSet = mode === "sheet" && editable && !runLocked();
        // "pivot": the fields of the pivot table of the active cell.
        const pivot = !obj && (mode === "pivot" || mode === "format") && editable && !runLocked() && !!view && activePivot();
        const on = !!view && (comments || page || sheetSet || !!pivot || (editable && (mode === "list" || shape || cells)));
        if (tools.showComments) tools.showComments.classList.toggle("on", on && comments);
        if (!on) {
            if (pane) pane.hidden = true;
            return;
        }
        if (!pane) {
            pane = el("div");
            pane.id = "pane";
            pane.dataset.vscodeContext = JSON.stringify({ preventDefaultContextMenuItems: true });
            $("main").insertBefore(pane, $("gridbox").nextSibling);
        }
        // (A field being typed into keeps what is typed until the object changes; the cells'
        // formats change only as the page is drawn again.)
        const key = pivot ? `pivot:${view.sheet.name}:${JSON.stringify(pivot)}` : page ? pageSetupKey(view.sheet) : sheetSet ? sheetSettingsKey(view.sheet) : comments ? `comments:${view.sheet.name}:${newComment}:${JSON.stringify(view.sheet.threads || [])}` : mode === "list" ? listKey() : shape ? `format:${view.sheet.name}:${keyOf(obj)}` : `cells:${view.sheet.name}:${[sel.r1, sel.c1, sel.r2, sel.c2, sel.ar, sel.ac, areas.length].join(",")}`;
        if (!pane.hidden && pane.dataset.key === key && (cells || comments || page || sheetSet || pivot || pane.contains(document.activeElement)) && !focus) {
            if (mode === "list") markListed(pane);
            if (comments) markThreads();
            return;
        }
        pane.hidden = false;
        pane.dataset.key = key;
        pane.textContent = "";
        paneGrip(pane);
        const head = pane.appendChild(el("div", "phd"));
        const title = pivot ? T("ピボットテーブルのフィールド", "PivotTable Fields") : page ? T("ページ設定", "Page Setup") : sheetSet ? T("シートの設定", "Sheet Settings") : comments ? T("コメント", "Comments") : mode === "list" ? T("選択", "Select") : cells ? T("セルの書式設定", "Format Cells") : isActiveX(obj) ? T("プロパティ", "Properties") : isControl(obj) ? T("コントロールの書式設定", "Format Control") : T("図形の書式設定", "Format Shape");
        head.appendChild(el("span", "ptitle", title));
        const close = head.appendChild(el("button", "pclose", "×"));
        close.type = "button";
        close.title = T("閉じる", "Close");
        close.addEventListener("click", closePane);
        const body = pane.appendChild(el("div", "pbody"));
        if (pivot) pivotPane(body, pivot);
        else if (page) pageSetupPane(body, focus);
        else if (sheetSet) sheetSettingsPane(body, focus);
        else if (comments) commentsPane(body);
        else if (mode === "list") listPane(body);
        else if (cells) cellPane(body, focus);
        else formatPane(body, obj, focus);
        // Where it was scrolled to, as long as it shows the same (the page is drawn again at
        // each edit).
        const scroll = saved.paneScroll;
        if (scroll && scroll.key === key) body.scrollTop = scroll.top;
        body.addEventListener("scroll", () => remember({ paneScroll: { key, top: body.scrollTop } }), { passive: true });
        const target = focus && body.querySelector(`[data-field="${focus}"]`);
        if (target) {
            target.focus({ preventScroll: !!(scroll && scroll.key === key) });
            if (target.select && target.tagName === "INPUT") target.select();
        }
    }
    // The left edge of the pane, dragged: its width (kept with the page's state; a double
    // click: the width it had at first).
    const PANE_WIDTH = 270;
    function paneGrip(pane) {
        const fit = (w) => Math.round(Math.max(220, Math.min(w, Math.max(220, window.innerWidth * 0.6))));
        pane.style.width = `${fit(saved.paneWidth || PANE_WIDTH)}px`;
        const grip = pane.appendChild(el("div", "pgrip"));
        grip.title = T("ドラッグで幅を変更（ダブルクリックで元の幅）", "Drag to change the width (double-click for the original width)");
        grip.addEventListener("pointerdown", (e) => {
            if (e.button !== 0) return;
            e.preventDefault();
            grip.setPointerCapture(e.pointerId);
            const [x0, w0] = [e.clientX, pane.getBoundingClientRect().width];
            document.body.classList.add("panesizing");
            // (The grid fills what it is given more of.)
            const move = (ev) => {
                pane.style.width = `${fit(w0 + x0 - ev.clientX)}px`;
                window.dispatchEvent(new Event("resize"));
            };
            const up = () => {
                grip.removeEventListener("pointermove", move);
                grip.removeEventListener("pointerup", up);
                grip.removeEventListener("pointercancel", up);
                document.body.classList.remove("panesizing");
                remember({ paneWidth: parseFloat(pane.style.width) });
            };
            grip.addEventListener("pointermove", move);
            grip.addEventListener("pointerup", up);
            grip.addEventListener("pointercancel", up);
        });
        grip.addEventListener("dblclick", () => {
            pane.style.width = `${PANE_WIDTH}px`;
            remember({ paneWidth: PANE_WIDTH });
        });
    }
    // ---- オブジェクトの選択と表示 (the selection pane): the objects of the sheet, the front one
    // first (as Excel lists them), the objects of a group under it (folded by its triangle).
    // A click selects one (Ctrl or Shift: added to those selected); the eye hides it or shows
    // it again; a double click (or F2) renames it; ▲▼ (or a row dragged) put it in front of
    // or behind the others of its level; すべて表示 / すべて非表示 show or hide them all.
    // An object of a group selects its group on the sheet, the pane acting on it.

    // The groups folded (by their row's key), kept with the page's state.
    const listFolded = new Set(saved.listFolded || []);
    // The row the pane acts on (its key) in place of the objects selected: one of a group
    // (its group selected on the sheet), or a hidden one (none selected). Kept with the page's
    // state (an edit draws the page again); dropped when the objects selected are others.
    let listCurrent = saved.listCurrent || null;
    const setCurrent = (key) => {
        listCurrent = key;
        remember({ listCurrent: key });
    };
    // While the pane (or an edit's object picked again) selects an object.
    let listPicking = false;
    // The row being renamed (its key), and the row focused, kept as the pane is drawn again.
    let listRenaming = null;
    let listFocus = null;
    const EYE_OPEN = '<path d="M1.5 8s2.4-4.5 6.5-4.5S14.5 8 14.5 8 12.1 12.5 8 12.5 1.5 8 1.5 8z"/><circle cx="8" cy="8" r="2.25"/>';
    const EYE_SHUT = '<path d="M2 6.5c1.3 1.6 3.4 3 6 3s4.7-1.4 6-3"/><path d="m4 8.6-1.2 1.6M8 9.6v2M12 8.6l1.2 1.6"/>';
    const listIcon = (path) => `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${path}</svg>`;
    // The rows of the pane: `{ key, obj (the sheet's object, or the group a member is of),
    // member (one of a group: { id, name, el, hidden, items }), name, hidden, shut (hidden by a
    // group it is in), depth, parent (the key of its group's row), items (the rows of a group),
    // siblings (the rows of its level, front first) }`.
    function listRows() {
        const objects = (view.sheet.objects || []).filter((o) => o.name || o.shapeId !== undefined);
        const members = (list, obj, depth, parent, shut) => {
            const rows = list
                .slice()
                .reverse()
                .map((m) => {
                    const key = `m${m.id}`;
                    const row = { key, obj, member: m, name: m.name || T("（名前なし）", "(no name)"), hidden: !!m.hidden, shut, depth, parent };
                    if (m.el === "grpSp") row.items = members(m.items || [], obj, depth + 1, key, shut || !!m.hidden);
                    return row;
                });
            for (const r of rows) r.siblings = rows;
            return rows;
        };
        const top = objects
            .slice()
            .reverse()
            .map((obj) => {
                const key = `o${keyOf(obj)}#${obj.id || ""}`;
                const row = { key, obj, member: null, name: objectLabel(obj), hidden: !!obj.hidden, shut: false, depth: 0, parent: null };
                if (obj.members) row.items = members(obj.members, obj, 1, key, !!obj.hidden);
                return row;
            });
        for (const r of top) r.siblings = top;
        return top;
    }
    // The rows as they are shown (those of a folded group not).
    function shownRows(rows, out = []) {
        for (const r of rows) {
            out.push(r);
            if (r.items && !listFolded.has(r.key)) shownRows(r.items, out);
        }
        return out;
    }
    function allRows(rows, out = []) {
        for (const r of rows) {
            out.push(r);
            if (r.items) allRows(r.items, out);
        }
        return out;
    }
    // What the pane draws, as text: drawn again when it changes.
    function listKey() {
        const of = (rows) => rows.map((r) => [r.key, r.name, r.hidden, r.items ? of(r.items) : 0]);
        return `list:${view.sheet.name}:${JSON.stringify(of(listRows()))}`;
    }
    // An edit of the object of a row (the `object` edit of its name and id: that of a group's
    // object finds it in its group).
    function rowOp(row, change) {
        const sheet = view.sheet.name;
        if (row.member) return { op: "object", sheet, name: row.member.name, id: row.member.id, ...change };
        const t = target(row.obj);
        if (!isControl(row.obj) && row.obj.id) t.id = row.obj.id;
        return { op: "object", sheet, ...t, ...change };
    }
    // The rows the buttons act on: the current one, else those of the objects selected.
    function actedRows(rows) {
        const all = allRows(rows);
        const current = listCurrent && all.find((r) => r.key === listCurrent);
        if (current) return [current];
        return all.filter((r) => !r.member && isSelected(r.obj));
    }
    // A row may be put elsewhere among the others: not a control's (Excel orders them apart).
    const orderable = (row) => !!row.member || !isControl(row.obj);
    // The edits `ops` made; `pick`: the object selected after them (else those selected stay
    // so).
    function postListEdit(ops, pick) {
        if (!ops.length || busy || !view) return;
        if (pick) {
            clearSelection();
            pickAfter(keyOf(pick));
        } else if (selected) pickAfter(keyOf(selectedObj));
        postEdit(ops);
    }
    function listPane(body) {
        const rows = listRows();
        const tools = body.appendChild(el("div", "plisttools"));
        const all = allRows(rows);
        const showAll = tools.appendChild(el("button", "pnew", T("すべて表示", "Show All")));
        showAll.type = "button";
        showAll.title = T("非表示のオブジェクトをすべて表示します", "Shows all the hidden objects");
        showAll.disabled = !all.some((r) => r.hidden);
        showAll.addEventListener("click", () => postListEdit(all.filter((r) => r.hidden).map((r) => rowOp(r, { hidden: false }))));
        const hideAll = tools.appendChild(el("button", "pnew", T("すべて非表示", "Hide All")));
        hideAll.type = "button";
        hideAll.title = T("シートのオブジェクトをすべて非表示にします", "Hides all the objects of the sheet");
        hideAll.disabled = !rows.some((r) => !r.hidden);
        hideAll.addEventListener("click", () => {
            setCurrent(null);
            postListEdit(rows.filter((r) => !r.hidden).map((r) => rowOp(r, { hidden: true })));
        });
        tools.appendChild(el("span", "pgap"));
        const orders = [];
        for (const [how, cls, label] of [
            ["forward", "chev up", T("前面へ移動", "Bring Forward")],
            ["backward", "chev", T("背面へ移動", "Send Backward")],
        ]) {
            const b = tools.appendChild(el("button", "pside porder"));
            b.type = "button";
            b.dataset.how = how;
            b.appendChild(el("span", cls));
            b.title = label;
            b.setAttribute("aria-label", label);
            b.addEventListener("click", () => {
                const acted = actedRows(listRows());
                if (acted.length && acted.every(orderable)) postListEdit(acted.map((r) => rowOp(r, { order: how })));
            });
            orders.push(b);
        }
        if (!rows.length) {
            body.appendChild(el("div", "pnone", T("このシートには図形・コントロールがありません", "There are no shapes or controls on this sheet")));
            markListed(body.parentNode);
            return;
        }
        const tree = body.appendChild(el("div", "plist ptree"));
        tree.setAttribute("role", "tree");
        tree.setAttribute("aria-label", T("シートのオブジェクト", "Objects of the sheet"));
        for (const row of shownRows(rows)) tree.appendChild(listRow(row));
        markListed(body.parentNode);
        const focus = listFocus && tree.querySelector(`.pitem[data-key="${CSS.escape(listFocus)}"]`);
        const renaming = listRenaming && tree.querySelector(`.pitem[data-key="${CSS.escape(listRenaming)}"]`);
        if (renaming) renameRow(renaming);
        else if (focus) focus.focus({ preventScroll: true });
    }
    function listRow(row) {
        const item = el("div", "pitem pobj");
        item.dataset.key = row.key;
        item.row = row;
        item.obj = row.obj;
        item.tabIndex = -1;
        item.setAttribute("role", "treeitem");
        item.setAttribute("aria-level", String(row.depth + 1));
        item.style.paddingLeft = `${4 + row.depth * 16}px`;
        item.classList.toggle("off", row.hidden || row.shut);
        const twist = item.appendChild(el("span", "ptwist"));
        if (row.items) {
            const folded = listFolded.has(row.key);
            item.setAttribute("aria-expanded", String(!folded));
            twist.appendChild(el("span", folded ? "chev right" : "chev"));
            twist.addEventListener("click", (e) => {
                e.stopPropagation();
                foldRow(row, !listFolded.has(row.key));
            });
        }
        const name = item.appendChild(el("span", "pobjname", row.name));
        const obj = row.obj;
        name.title = !row.member && obj.macro ? T(`${row.name}（${eventName(obj)}イベント: ${obj.macro}）`, `${row.name} (${eventName(obj)} event: ${obj.macro})`) : row.name;
        const eye = item.appendChild(el("button", "peye"));
        eye.type = "button";
        eye.tabIndex = -1;
        const label = row.hidden ? T("表示する", "Show") : T("非表示にする", "Hide");
        eye.title = label;
        eye.setAttribute("aria-label", `${label}: ${row.name}`);
        eye.setAttribute("aria-pressed", String(!row.hidden));
        eye.innerHTML = listIcon(row.hidden ? EYE_SHUT : EYE_OPEN);
        eye.addEventListener("click", (e) => {
            e.stopPropagation();
            toggleRow(row);
        });
        item.addEventListener("click", (e) => pickRow(row, e.ctrlKey || e.metaKey || e.shiftKey));
        item.addEventListener("dblclick", (e) => {
            if (e.target.closest(".peye, .ptwist") || !renamable(row)) return;
            renameRow(item);
        });
        item.addEventListener("keydown", (e) => rowKey(e, item));
        item.addEventListener("focus", () => (listFocus = row.key));
        // Dragged up or down among the rows of its level: put there.
        if (orderable(row)) {
            item.draggable = true;
            item.addEventListener("dragstart", (e) => {
                if (listRenaming) return e.preventDefault();
                listDrag = row;
                e.dataTransfer.effectAllowed = "move";
                e.dataTransfer.setData("text/plain", row.name);
                item.classList.add("dragging");
            });
            item.addEventListener("dragend", () => {
                listDrag = null;
                item.classList.remove("dragging");
                for (const r of document.querySelectorAll("#pane .pitem.dropbefore, #pane .pitem.dropafter")) r.classList.remove("dropbefore", "dropafter");
            });
        }
        item.addEventListener("dragover", (e) => {
            const at = dropAt(row, item, e);
            for (const r of item.parentNode.querySelectorAll(".dropbefore, .dropafter")) if (r !== item) r.classList.remove("dropbefore", "dropafter");
            item.classList.toggle("dropbefore", !!at && at.before);
            item.classList.toggle("dropafter", !!at && !at.before);
            if (at) e.preventDefault();
        });
        item.addEventListener("dragleave", () => item.classList.remove("dropbefore", "dropafter"));
        item.addEventListener("drop", (e) => {
            const at = dropAt(row, item, e);
            item.classList.remove("dropbefore", "dropafter");
            if (!at || !listDrag) return;
            e.preventDefault();
            moveRow(listDrag, at.index);
        });
        return item;
    }
    // The row being dragged.
    let listDrag = null;
    // Where the row dragged goes when dropped on `row` (its index among its level, front
    // first, as it will be): on the upper half, before it; else after it. None for a row of
    // another level.
    function dropAt(row, item, e) {
        const drag = listDrag;
        if (!drag || drag.parent !== row.parent || drag.siblings !== row.siblings || drag === row) return null;
        const r = item.getBoundingClientRect();
        const before = e.clientY < r.top + r.height / 2;
        const from = row.siblings.indexOf(drag);
        let to = row.siblings.indexOf(row) + (before ? 0 : 1);
        if (to > from) to--;
        return to === from ? null : { before, index: to };
    }
    // The row put at `index` among its level (front first): brought forward or sent backward
    // one step at a time, as many as it goes.
    function moveRow(row, index) {
        const from = row.siblings.indexOf(row);
        const steps = Math.abs(index - from);
        if (!steps) return;
        const how = index < from ? "forward" : "backward";
        const ops = Array.from({ length: steps }, () => rowOp(row, { order: how }));
        // (It is selected, as when it is clicked.)
        const visible = !row.hidden && !row.shut && !!row.obj.box;
        setCurrent(row.member || !visible ? row.key : null);
        postListEdit(ops, visible ? row.obj : null);
    }
    function renamable(row) {
        return row.member ? !!row.member.id : !!row.obj.name && movable(row.obj);
    }
    // A row clicked: its object selected on the sheet (one of a group: the group, the row the
    // pane acts on), a hidden one the row the pane acts on.
    function pickRow(row, add) {
        listFocus = row.key;
        const obj = row.obj;
        if (row.member || !obj.box) {
            // (Set first: the pane is drawn again as the selection changes.)
            setCurrent(row.key);
            if (obj.box) {
                listPicking = true;
                try {
                    if (!isSelected(obj) || others.length) selectObject(obj.box, obj);
                } finally {
                    listPicking = false;
                }
                obj.box.scrollIntoView({ block: "nearest", inline: "nearest" });
            } else if (selected) {
                clearSelection();
                if (sel) setSel(sel, false);
            }
        } else {
            setCurrent(null);
            // (Ctrl or Shift: added to the objects selected, or taken out of them.)
            selectObject(obj.box, obj, add);
            obj.box.scrollIntoView({ block: "nearest", inline: "nearest" });
        }
        const pane = $("pane");
        markListed(pane);
        const item = pane && pane.querySelector(`.pitem[data-key="${CSS.escape(row.key)}"]`);
        if (item) item.focus({ preventScroll: true });
    }
    function toggleRow(row) {
        // (The eye of the current row, or of one of those selected: all of them, as Excel.)
        const acted = actedRows(listRows());
        const rows = acted.some((r) => r.key === row.key) ? acted : [row];
        // A visible object hidden: its row stays the current one.
        if (!row.hidden && !row.member && rows.length === 1) setCurrent(row.key);
        postListEdit(rows.map((r) => rowOp(r, { hidden: !row.hidden })));
    }
    function foldRow(row, fold) {
        if (fold) listFolded.add(row.key);
        else listFolded.delete(row.key);
        remember({ listFolded: [...listFolded] });
        listFocus = row.key;
        const pane = $("pane");
        if (pane) pane.dataset.key = "";
        renderPane();
    }
    // The name of a row typed over it: Enter (or leaving it) renames the object, Esc does not.
    function renameRow(item) {
        const row = item.row;
        if (!renamable(row) || item.querySelector("input")) return;
        listRenaming = row.key;
        const label = item.querySelector(".pobjname");
        const input = el("input", "prename");
        input.type = "text";
        input.value = row.member ? row.member.name : row.obj.name;
        input.spellcheck = false;
        input.setAttribute("aria-label", T("名前", "Name"));
        label.replaceWith(input);
        item.draggable = false;
        let done = false;
        const end = (take) => {
            if (done) return;
            done = true;
            listRenaming = null;
            const n = input.value.trim();
            const was = row.member ? row.member.name : row.obj.name;
            if (take && n && n !== was && !busy && view) {
                listFocus = row.key.startsWith("o") ? `o${isControl(row.obj) ? keyOf(row.obj) : n}#${row.obj.id || ""}` : row.key;
                // (Selected, it is picked again by its new name.)
                if (!row.member && isSelected(row.obj)) pickAfter(isControl(row.obj) ? keyOf(row.obj) : n);
                postEdit([rowOp(row, { rename: n })]);
                return;
            }
            const pane = $("pane");
            if (pane) pane.dataset.key = "";
            renderPane();
        };
        input.addEventListener("keydown", (e) => {
            e.stopPropagation();
            if (e.key === "Enter") {
                e.preventDefault();
                end(true);
            } else if (e.key === "Escape") {
                e.preventDefault();
                end(false);
            }
        });
        input.addEventListener("click", (e) => e.stopPropagation());
        input.addEventListener("dblclick", (e) => e.stopPropagation());
        input.addEventListener("blur", () => end(true));
        input.focus();
        input.select();
    }
    // ↑↓: the rows; ←→: a group folded or opened (← on one of a group: its group); Enter or
    // Space: selected; F2: renamed; Esc: back to the sheet.
    function rowKey(e, item) {
        const row = item.row;
        const items = [...item.parentNode.querySelectorAll(".pitem")];
        const at = items.indexOf(item);
        const go = (i) => {
            const next = items[Math.max(0, Math.min(items.length - 1, i))];
            if (next) next.focus();
        };
        if (e.key === "ArrowDown") go(at + 1);
        else if (e.key === "ArrowUp") go(at - 1);
        else if (e.key === "Home") go(0);
        else if (e.key === "End") go(items.length - 1);
        else if (e.key === "ArrowRight" && row.items) {
            if (listFolded.has(row.key)) foldRow(row, false);
            else go(at + 1);
        } else if (e.key === "ArrowLeft") {
            if (row.items && !listFolded.has(row.key)) foldRow(row, true);
            else if (row.parent) go(items.findIndex((x) => x.row.key === row.parent));
        } else if (e.key === "Enter" || e.key === " ") pickRow(row, e.ctrlKey || e.metaKey || e.shiftKey);
        else if (e.key === "F2") renameRow(item);
        else if (e.key === "Escape") focusGrid();
        else return;
        e.preventDefault();
        e.stopPropagation();
    }
    // The rows of the objects selected, and the current one, marked; the buttons ▲▼ for what
    // they act on.
    function markListed(pane) {
        if (!pane || !view) return;
        const rows = listRows();
        const all = allRows(rows);
        // (The current row goes when the objects selected are others: one of a group stays
        // while its group alone is selected, or none when the group is hidden; a hidden one
        // while none is.)
        const current = listCurrent && all.find((r) => r.key === listCurrent);
        const keep = !!current && (current.obj.box ? selectedObjects().length === 1 && isSelected(current.obj) : !selected);
        if (listCurrent && !keep && !listPicking && !saved.pickObj) setCurrent(null);
        for (const b of pane.querySelectorAll(".pitem")) {
            if (!b.row) {
                b.classList.toggle("on", isSelected(b.obj));
                continue;
            }
            const on = listCurrent ? b.row.key === listCurrent : !b.row.member && isSelected(b.row.obj);
            b.classList.toggle("on", on);
            b.setAttribute("aria-selected", String(on));
        }
        const acted = actedRows(rows);
        for (const b of pane.querySelectorAll(".porder")) {
            b.disabled =
                !acted.length ||
                !acted.every(orderable) ||
                acted.every((r) => {
                    const i = r.siblings.indexOf(r);
                    return b.dataset.how === "forward" ? i === 0 : i === r.siblings.length - 1;
                });
        }
    }
    // The format of an object, as Excel's 図形の書式設定: its pages by the icons of one row of tabs
    // (文字, 塗りつぶしと線, 効果, サイズとプロパティ: 文字 before 塗りつぶし, as the pages of
    // セルの書式設定 are), their sections folded by their headings; each value is set as it is
    // changed.
    // The icons of the pane's tabs (and of the other panes': セルの書式設定, ページ設定), as the
    // ribbon's (Material Symbols, outlined, in the text's colour only) but on a 20 × 20 grid, as
    // they are drawn (`paneTabSvg`): their lines 1 px wide on the half pixels. (The bar under
    // 文字 and 塗りつぶし, the colour's, is 2 px: on the whole pixels.)
    const PANE_ICONS = {
        fill: '<path d="m6.5 2 2 2"/><path d="M8.5 3.5 13.5 8.5 9.6 12.4a1.5 1.5 0 0 1-2.2 0L3.6 9.6a1.5 1.5 0 0 1 0-2.2z"/><path d="M3.5 8.5h10"/><path d="M16 9.5c.8 1.2 1.3 2 1.3 2.6a1.3 1.3 0 0 1-2.6 0c0-.6.5-1.4 1.3-2.6z" fill="currentColor"/><path d="M3 16h14" stroke-width="2" stroke-linecap="butt"/>',
        effects: '<path d="m10 2.5 7.5 5.5-2.9 8.5H5.4L2.5 8z"/>',
        size: '<rect x="7.5" y="7.5" width="9" height="9" rx="1"/><path d="M3.5 7.5v9M2.5 7.5h2M2.5 16.5h2M7.5 3.5h9M7.5 2.5v2M16.5 2.5v2"/>',
        text: '<path d="m5.5 13.5 4.5-11 4.5 11M7.2 9.5h5.6"/><path d="M3 16h14" stroke-width="2" stroke-linecap="butt"/>',
        code: '<path d="M7 6 3 10l4 4M13 6l4 4-4 4M11.5 4l-3 12"/>',
    };
    const paneTabSvg = (body) => `<svg viewBox="0 0 20 20" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${body}</svg>`;
    const PANE_PAGES = [
        ["text", T("文字", "Text")],
        ["fill", T("塗りつぶしと線", "Fill & Line")],
        ["effects", T("効果", "Effects")],
        ["size", T("サイズとプロパティ", "Size & Properties")],
        ["code", T("コード", "Code")],
    ];
    // The sections folded (by their heading), as long as the page is open.
    const paneFolded = new Set();
    // The properties of an object as the object model (VBA's Shape) has them, as Chrome's
    // developer tools list an element's: a name and its value, an object (Fill, Line, ...)
    // opened by its triangle; what is opened stays so while the pane is.
    const propsOpen = new Set();
    const MSO_SHAPES = { rect: 1, parallelogram: 2, trapezoid: 3, diamond: 4, roundRect: 5, octagon: 6, triangle: 7, rtTriangle: 8, ellipse: 9, hexagon: 10, plus: 11, pentagon: 51, chevron: 52, star5: 92, rightArrow: 33, leftArrow: 34, upArrow: 35, downArrow: 36, can: 13, cube: 14, smileyFace: 17, donut: 18, heart: 21, lightningBolt: 22, sun: 23, moon: 24, cloud: 179, wedgeRectCallout: 105, wedgeRoundRectCallout: 106, wedgeEllipseCallout: 107 };
    function objectModel(obj) {
        const pt = (px) => Math.round(px * 0.75 * 100) / 100;
        const b = obj.box ? boxOfObject(obj.box) : null;
        const p = obj.paint || {};
        const pr = obj.props || {};
        const f = obj.form || {};
        const ax = isActiveX(obj);
        const enumOf = (name, n) => ({ enum: name, n });
        const rgb = (c) => (c ? { color: c } : undefined);
        const tri = (on) => enumOf(on ? "msoTrue" : "msoFalse", on ? -1 : 0);
        const cell = (m) => (m ? { range: `$${colName(m[0])}$${m[2] + 1}` } : undefined);
        const type = obj.kind === "chart" ? enumOf("msoChart", 3) : obj.el === "pic" ? enumOf("msoPicture", 13) : obj.el === "grpSp" || obj.kind === "group" ? enumOf("msoGroup", 6) : obj.el === "cxnSp" ? enumOf("msoLine", 9) : ax ? enumOf("msoOLEControlObject", 12) : isControl(obj) ? enumOf("msoFormControl", 8) : enumOf("msoAutoShape", 1);
        const m = {
            Name: obj.name || "",
            Type: type,
        };
        if (obj.adjust && obj.adjust.prst) {
            const prst = obj.adjust.prst;
            m.AutoShapeType = MSO_SHAPES[prst] ? enumOf(`msoShape${prst[0].toUpperCase()}${prst.slice(1)}`, MSO_SHAPES[prst]) : prst;
        }
        if (b) Object.assign(m, { Left: pt(b.x), Top: pt(b.y), Width: pt(b.w), Height: pt(b.h) });
        m.Rotation = obj.rot || 0;
        if (canTurn(obj)) Object.assign(m, { HorizontalFlip: tri(!!obj.flipH), VerticalFlip: tri(!!obj.flipV) });
        m.Visible = tri(true);
        if (obj.props) {
            m.Placement = { twoCell: enumOf("xlMoveAndSize", 1), oneCell: enumOf("xlMove", 2), absolute: enumOf("xlFreeFloating", 3) }[pr.placement];
            m.Locked = !!pr.locked;
            if (isControl(obj)) m.PrintObject = !!pr.print;
        }
        if (isControl(obj) && f.altText !== undefined) m.AlternativeText = f.altText || "";
        m.TopLeftCell = cell(obj.from);
        m.BottomRightCell = cell(obj.to);
        if (obj.onAction) m.OnAction = obj.macro || "";
        const z = (view.sheet.objects || []).indexOf(obj);
        if (z >= 0) m.ZOrderPosition = z + 1;
        if ("fill" in p && obj.el !== "cxnSp") m.Fill = { Visible: tri(!!p.fill), ForeColor: { RGB: rgb(p.fill || "#FFFFFF") } };
        if ("line" in p) m.Line = { Visible: tri(!!p.line), ForeColor: { RGB: rgb(p.line || "#000000") }, Weight: p.lineWidth };
        if ("shadow" in p) {
            const sh = p.shadow;
            const rad = sh ? (sh.angle * Math.PI) / 180 : 0;
            m.Shadow = sh
                ? { Visible: tri(true), Type: enumOf("msoShadowOuter", 25), ForeColor: { RGB: rgb(sh.color) }, Transparency: sh.transparency / 100, Blur: sh.blur, OffsetX: Math.round(sh.distance * Math.cos(rad) * 100) / 100, OffsetY: Math.round(sh.distance * Math.sin(rad) * 100) / 100 }
                : { Visible: tri(false) };
            m.Glow = p.glow ? { Radius: p.glow.size, Color: { RGB: rgb(p.glow.color) }, Transparency: p.glow.transparency / 100 } : { Radius: 0 };
            m.Reflection = p.reflection ? { Type: enumOf("msoReflectionTypeMixed", -2), Transparency: p.reflection.transparency / 100, Size: p.reflection.size, Offset: p.reflection.distance, Blur: p.reflection.blur } : { Type: enumOf("msoReflectionTypeNone", 0) };
        }
        const tb = obj.textBox;
        if (tb) {
            m.TextFrame2 = {
                HasText: tri(!!obj.text),
                TextRange: { Text: obj.text || "" },
                VerticalAnchor: { t: enumOf("msoAnchorTop", 1), ctr: enumOf("msoAnchorMiddle", 3), b: enumOf("msoAnchorBottom", 4) }[tb.anchor],
                WordWrap: tri(!!tb.wrap),
                MarginLeft: tb.inset[0],
                MarginTop: tb.inset[1],
                MarginRight: tb.inset[2],
                MarginBottom: tb.inset[3],
            };
        }
        if (obj.adjust && obj.adjust.adj) {
            const vals = Object.values(obj.adjust.adj);
            if (vals.length) {
                const a = { Count: vals.length };
                vals.forEach((v, i) => (a[`Item(${i + 1})`] = Math.round((v / 100000) * 10000) / 10000));
                m.Adjustments = a;
            }
        }
        if (isControl(obj) && obj.form) {
            const t = f.type;
            const c = {};
            if (["CheckBox", "Radio", "OptionButton", "ToggleButton"].includes(t)) c.Value = ax ? !!f.checked : f.checked ? enumOf("xlOn", 1) : enumOf("xlOff", -4146);
            if (f.link !== undefined) c.LinkedCell = f.link || "";
            if (["List", "Drop", "ListBox", "ComboBox"].includes(t)) c.ListFillRange = f.items || "";
            if (t === "List" || t === "Drop") c.ListIndex = f.sel || 0;
            if (["Spin", "Scroll", "SpinButton", "ScrollBar"].includes(t)) {
                Object.assign(c, { Value: f.val || 0, Min: f.min || 0, Max: f.max || 0, SmallChange: f.inc || 1 });
                if (t === "Scroll" || t === "ScrollBar") c.LargeChange = f.page || 1;
            }
            if (obj.text !== undefined) c[ax ? (["TextBox", "ListBox", "ComboBox"].includes(t) ? "Text" : "Caption") : "Caption"] = obj.text;
            if (ax && f.enabled !== undefined) {
                if (f.font) c.Font = { Name: f.font.name, Size: f.font.size, Bold: !!f.font.bold, Italic: !!f.font.italic, Underline: !!f.font.underline, Strikethrough: !!f.font.strike };
                c.ForeColor = rgb(f.foreColor);
                c.BackColor = rgb(f.backColor);
                if (!["SpinButton", "ScrollBar"].includes(t)) c.BackStyle = f.opaque ? enumOf("fmBackStyleOpaque", 1) : enumOf("fmBackStyleTransparent", 0);
                c.Enabled = !!f.enabled;
                if (!["ListBox", "ComboBox", "SpinButton", "ScrollBar"].includes(t)) c.WordWrap = !!f.wordWrap;
                if (!["ListBox", "SpinButton", "ScrollBar"].includes(t)) c.AutoSize = !!f.autoSize;
            }
            if (ax) m.OLEFormat = { ProgId: `Forms.${obj.activex || t}.1`, Object: c };
            else m.ControlFormat = c;
        }
        return m;
    }
    function propertyTree(sec, obj) {
        const tree = sec.appendChild(el("div", "pprops"));
        tree.setAttribute("role", "tree");
        const value = (v) => {
            const span = el("span", "pv");
            if (v && v.color) {
                span.appendChild(el("span", "psw")).style.background = v.color;
                const n = parseInt(v.color.slice(1), 16);
                span.appendChild(document.createTextNode(`RGB(${(n >> 16) & 255}, ${(n >> 8) & 255}, ${n & 255})`));
            } else if (v && v.enum) {
                span.textContent = `${v.enum} (${v.n})`;
                span.classList.add("penum");
            } else if (v && v.range) {
                span.textContent = v.range;
            } else if (typeof v === "string") {
                span.textContent = JSON.stringify(v);
                span.classList.add("pstr");
            } else if (typeof v === "boolean") {
                span.textContent = v ? "True" : "False";
                span.classList.add("pbool");
            } else {
                span.textContent = String(v);
                span.classList.add("pnum");
            }
            return span;
        };
        const leaf = (v) => v === null || typeof v !== "object" || v.color || v.enum || v.range;
        const add = (into, model, path, depth) => {
            for (const [k, v] of Object.entries(model)) {
                if (v === undefined) continue;
                const row = into.appendChild(el("div", "prop"));
                row.style.paddingLeft = `${depth * 12 + 4}px`;
                row.setAttribute("role", "treeitem");
                const tw = row.appendChild(el("span", "ptw"));
                // (The values in one column, whatever the depth.)
                row.appendChild(el("span", "pk", k)).style.minWidth = `${Math.max(40, 112 - depth * 12)}px`;
                if (leaf(v)) {
                    row.appendChild(value(v)).title = row.lastChild.textContent;
                    continue;
                }
                const key = `${path}.${k}`;
                const kids = into.appendChild(el("div", "pkids"));
                const open = (on) => {
                    row.classList.toggle("open", on);
                    row.setAttribute("aria-expanded", String(on));
                    kids.hidden = !on;
                    if (on && !kids.firstChild) add(kids, v, key, depth + 1);
                };
                // (Its first values, as the tools preview an object.)
                const brief = (x) => (leaf(x) ? (x && x.color ? x.color : x && x.enum ? x.enum : x && x.range ? x.range : typeof x === "string" ? JSON.stringify(x) : String(x)) : "{…}");
                const preview = `{${Object.entries(v)
                    .filter(([, x]) => x !== undefined)
                    .map(([n, x]) => `${n}: ${brief(x)}`)
                    .join(", ")}}`;
                row.appendChild(el("span", "pv pobj", preview)).title = preview;
                row.classList.add("pbranch");
                tw.classList.add("chev", "right");
                row.addEventListener("click", () => {
                    const on = !row.classList.contains("open");
                    if (on) propsOpen.add(key);
                    else propsOpen.delete(key);
                    open(on);
                });
                open(propsOpen.has(key));
            }
        };
        add(tree, objectModel(obj), "", 0);
    }
    // The parts of a pane of formats (図形の書式設定, セルの書式設定): its pages, shown by the icons
    // of one row of tabs, their sections folded by their headings, and the controls in them.
    function paneKit(body) {
        const tabs = body.parentNode.insertBefore(el("div", "ptabs"), body);
        tabs.setAttribute("role", "tablist");
        const pages = {};
        const page = (key) => {
            if (!pages[key]) pages[key] = body.appendChild(el("div", "ppage"));
            return pages[key];
        };
        const section = (pg, label) => {
            const sec = page(pg).appendChild(el("section", "psec"));
            const h = sec.appendChild(el("button", "phead"));
            h.type = "button";
            h.appendChild(el("span", "pchev"));
            h.appendChild(el("span", null, label));
            const inner = sec.appendChild(el("div", "pinner"));
            const fold = (on) => {
                sec.classList.toggle("folded", on);
                h.setAttribute("aria-expanded", String(!on));
            };
            fold(paneFolded.has(label));
            h.addEventListener("click", () => {
                const on = !sec.classList.contains("folded");
                if (on) paneFolded.add(label);
                else paneFolded.delete(label);
                fold(on);
            });
            return inner;
        };
        const line = (sec, label) => {
            const row = sec.appendChild(el("label", "prow"));
            row.appendChild(el("span", "plabel", label));
            return row;
        };
        // A box committed when it changes (Enter: back to the grid; Esc: what it had).
        const box = (sec, label, field, value, take, type) => {
            const input = line(sec, label).appendChild(el("input"));
            input.type = type || "text";
            input.dataset.field = field;
            input.spellcheck = false;
            input.autocomplete = "off";
            input.value = value;
            input.addEventListener("change", () => take(input.value));
            input.addEventListener("keydown", (e) => {
                if (e.key === "Enter") {
                    e.preventDefault();
                    e.stopPropagation();
                    input.blur();
                    focusGrid();
                } else if (e.key === "Escape") {
                    e.preventDefault();
                    input.value = value;
                    focusGrid();
                }
            });
            return input;
        };
        // Options of one choice, as Excel's radio buttons (塗りつぶしなし, 塗りつぶし (単色), ...).
        let radios = 0;
        const choices = (sec, list, now, pick) => {
            const name = `pr${++radios}`;
            const wrap = sec.appendChild(el("div", "pradios"));
            for (const [value, label] of list) {
                const row = wrap.appendChild(el("label", "pradio"));
                const r = row.appendChild(el("input"));
                r.type = "radio";
                r.name = name;
                r.checked = value === now;
                row.appendChild(el("span", null, label));
                r.addEventListener("change", () => r.checked && pick(value));
            }
        };
        // The button of a color and its palette: `color` null is `none` (自動, 色なし), when
        // the palette has it.
        const colorRow = (sec, label, color, none, set, field) => {
            const row = sec.appendChild(el("div", "prow"));
            row.appendChild(el("span", "plabel", label));
            const cb = row.appendChild(el("button", "pcolor"));
            cb.type = "button";
            cb.title = T(`${label}の選択`, `Select ${label}`);
            if (field) cb.dataset.field = field;
            const sw = cb.appendChild(el("span", "sw"));
            if (color) sw.style.background = color;
            else {
                // (自動 is black; 色なし is crossed out.)
                if (none === T("自動", "Automatic")) sw.style.background = "#000000";
                else sw.classList.add("none");
                cb.appendChild(el("span", "pctext", none || ""));
            }
            cb.appendChild(el("span", "pdrop chev"));
            cb.addEventListener("click", () => openColors(cb, null, none, set));
            return cb;
        };
        const checkRow = (sec, label, on, field, take) => {
            const row = sec.appendChild(el("label", "prow pcheck"));
            const input = row.appendChild(el("input"));
            input.type = "checkbox";
            input.checked = !!on;
            input.dataset.field = field;
            row.appendChild(el("span", null, label));
            input.addEventListener("change", () => take(input.checked));
            return input;
        };
        // A list to choose from: [value, label] each.
        const selectRow = (sec, label, list, now, field, take, cls) => {
            const pick = line(sec, label).appendChild(el("select", cls || null));
            pick.dataset.field = field;
            for (const [value, text] of list) pick.appendChild(el("option", null, text)).value = value;
            pick.value = now;
            pick.addEventListener("change", () => take(pick.value));
            return pick;
        };
        // A block of a label over what it has (サンプル, 種類), and a box of a number with its
        // spin buttons.
        const block = (sec, label) => {
            const b = sec.appendChild(el("div", "pblock"));
            if (label) b.appendChild(el("div", "plabel", label));
            return b;
        };
        const spin = (sec, label, field, now, take, unit) => {
            const b = sizeBox(line(sec, label), label, take, unit);
            b.input.dataset.field = field;
            b.setCm(now);
            return b;
        };
        // The tabs of the pages it has (`order`: [key, label], `icons` by key): the one shown
        // last (`savedKey` in the page's state), or that of the field asked for.
        const finish = (order, icons, savedKey, focus) => {
            const shown = order.filter(([key]) => pages[key]);
            const target = focus && body.querySelector(`[data-field="${focus}"]`);
            let now = target ? Object.keys(pages).find((k) => pages[k].contains(target)) : pages[focus] ? focus : saved[savedKey];
            if (target && target.closest(".psec")) target.closest(".psec").classList.remove("folded");
            if (!pages[now]) now = shown[0] && shown[0][0];
            const show = (key) => {
                for (const [k] of shown) {
                    pages[k].hidden = k !== key;
                    tabs.querySelector(`[data-page="${k}"]`).classList.toggle("on", k === key);
                    tabs.querySelector(`[data-page="${k}"]`).setAttribute("aria-selected", String(k === key));
                }
            };
            for (const [key, label] of shown) {
                const tb = tabs.appendChild(el("button", "ptab"));
                tb.type = "button";
                tb.dataset.page = key;
                tb.title = label;
                tb.setAttribute("role", "tab");
                tb.setAttribute("aria-label", label);
                tb.innerHTML = paneTabSvg(icons[key]);
                tb.addEventListener("click", () => {
                    remember({ [savedKey]: key });
                    show(key);
                });
            }
            if (now) {
                if (pages[focus]) remember({ [savedKey]: now });
                show(now);
            }
        };
        return { tabs, pages, page, section, line, box, choices, colorRow, checkRow, selectRow, block, spin, finish };
    }
    function formatPane(body, obj, focus) {
        const ax = isActiveX(obj);
        const f = obj.form || {};
        const t = f.type;
        const paint = obj.paint || {};
        const edit = (change) => objectEdit(obj, change);
        const kit = paneKit(body);
        const { section, line, box, choices } = kit;
        body.appendChild(el("div", "pname", objectLabel(obj)));
        // 色: the button of a color and its palette (the color used last when it has none).
        const colorRow = (sec, key, color, none, set) =>
            kit.colorRow(sec, T("色", "Color"), color || lastShape[key], none, (c) => {
                if (c) lastShape[key] = c;
                set(c);
            });

        // 塗りつぶし (グラデーション): 種類 (線形, 放射, 四角, パス), 角度 (線形), and its
        // 分岐点 (the color and the position of each; 追加, 削除); the whole gradient is given on
        // each change.
        const gradientRows = (sec, g) => {
            const stops = g.stops.map((s) => [...s]);
            const kind = g.path || "linear";
            const put = (change) => edit({ gradient: { stops, ...(kind === "linear" ? { angle: g.angle || 0 } : { path: kind }), ...change } });
            kit.selectRow(sec, T("種類", "Type"), [["linear", T("線形", "Linear")], ["circle", T("放射", "Radial")], ["rect", T("四角", "Rectangular")], ["shape", T("パス", "Path")]], kind, "gradientType", (v) => edit({ gradient: { stops, ...(v === "linear" ? { angle: 90 } : { path: v }) } }));
            if (kind === "linear") {
                const a = sizeBox(line(sec, T("角度", "Angle")), T("グラデーションの角度", "Gradient angle"), (deg) => put({ angle: ((Math.round(deg) % 360) + 360) % 360 }), { name: "°", step: 1, min: -360, max: 720 });
                a.input.dataset.field = "gradientAngle";
                a.setCm(Math.round(g.angle || 0));
            }
            // The bar of the stops, as Excel's: the gradient left to right, a tab under each stop
            // to pick it (dragged: its position; a double click: its color; Delete: removed), a
            // click on the bar between them a stop added there.
            let chosen = Math.min(saved.gradientStop || 0, stops.length - 1);
            const bar = sec.appendChild(el("div", "pgradbar"));
            bar.title = T("グラデーションの分岐点", "Gradient stops");
            const paint = () => (bar.style.background = `linear-gradient(to right,${stops.map(([p, c]) => `${c} ${p}%`).join(",")})`);
            paint();
            // The stop `i` chosen again, focused when the pane is drawn again after the edit.
            const putChosen = (i) => {
                remember({ gradientStop: i, paneFocus: `gradientStop-${i}` });
                put({});
            };
            const remove = (i) => {
                if (stops.length <= 2) return;
                stops.splice(i, 1);
                putChosen(Math.max(0, i - 1));
            };
            const percentAt = (x) => {
                const r = bar.getBoundingClientRect();
                return Math.round(Math.min(1, Math.max(0, (x - r.left) / (r.width || 1))) * 100);
            };
            stops.forEach(([p], i) => {
                const tab = bar.appendChild(el("button", "pgradstop" + (i === chosen ? " on" : "")));
                tab.type = "button";
                tab.style.left = `${p}%`;
                tab.style.background = stops[i][1];
                tab.title = T(`分岐点 ${i + 1} / ${stops.length}（ドラッグで位置、ダブルクリックで色、Delete で削除）`, `Stop ${i + 1} of ${stops.length} (drag: position, double-click: color, Delete: remove)`);
                tab.dataset.field = `gradientStop-${i}`;
                tab.addEventListener("pointerdown", (e) => {
                    if (e.button !== 0) return;
                    e.preventDefault();
                    e.stopPropagation();
                    // A second press on the same stop soon after: its color (the pane is drawn
                    // again at the first, so the browser's dblclick does not come).
                    const now = Date.now();
                    const last = gradientPress;
                    gradientPress = { i, at: now };
                    if (last && last.i === i && now - last.at < 500) {
                        gradientPress = null;
                        const cb = sec.querySelector('[data-field="gradientColor"]');
                        if (cb) cb.click();
                        return;
                    }
                    tab.setPointerCapture(e.pointerId);
                    const x0 = e.clientX;
                    let moved = false;
                    const move = (ev) => {
                        if (!moved && Math.abs(ev.clientX - x0) < 3) return;
                        moved = true;
                        gradientPress = null;
                        stops[i][0] = percentAt(ev.clientX);
                        tab.style.left = `${stops[i][0]}%`;
                        const order = stops.map((s, k) => [s, k]).sort((a, b) => a[0][0] - b[0][0] || a[1] - b[1]);
                        bar.style.background = `linear-gradient(to right,${order.map(([[p, c]]) => `${c} ${p}%`).join(",")})`;
                        const pos = sec.querySelector('[data-field="gradientPosition"]');
                        if (pos && i === chosen) pos.value = `${stops[i][0]}%`;
                    };
                    const up = () => {
                        tab.removeEventListener("pointermove", move);
                        tab.removeEventListener("pointerup", up);
                        tab.removeEventListener("pointercancel", up);
                        if (moved) {
                            const it = stops[i];
                            stops.sort((a, b) => a[0] - b[0]);
                            putChosen(stops.indexOf(it));
                        } else {
                            remember({ gradientStop: i });
                            renderPane(`gradientStop-${i}`);
                        }
                    };
                    tab.addEventListener("pointermove", move);
                    tab.addEventListener("pointerup", up);
                    tab.addEventListener("pointercancel", up);
                });
                tab.addEventListener("click", (e) => {
                    // (Enter or Space: picked; a click of the mouse is taken on the press.)
                    if (e.detail) return;
                    remember({ gradientStop: i });
                    renderPane(`gradientStop-${i}`);
                });
                tab.addEventListener("keydown", (e) => {
                    if (e.key === "Delete" || e.key === "Backspace") {
                        e.preventDefault();
                        e.stopPropagation();
                        remove(i);
                    } else if (e.key === "ArrowLeft" || e.key === "ArrowRight") {
                        e.preventDefault();
                        e.stopPropagation();
                        const it = stops[i];
                        it[0] = Math.min(100, Math.max(0, it[0] + (e.key === "ArrowLeft" ? -1 : 1)));
                        stops.sort((a, b) => a[0] - b[0]);
                        putChosen(stops.indexOf(it));
                    }
                });
            });
            // A click on the bar: a stop there, in the color the gradient has there.
            bar.addEventListener("pointerdown", (e) => {
                if (e.button !== 0 || e.target !== bar) return;
                e.preventDefault();
                if (stops.length >= 10) return;
                const p = percentAt(e.clientX);
                const after = stops.findIndex((s) => s[0] > p);
                const a = stops[after < 0 ? stops.length - 1 : Math.max(0, after - 1)];
                const b = stops[after < 0 ? stops.length - 1 : after];
                const t = b[0] === a[0] ? 0 : (p - a[0]) / (b[0] - a[0]);
                const mix = (k) => Math.round(parseInt(a[1].slice(k, k + 2), 16) * (1 - t) + parseInt(b[1].slice(k, k + 2), 16) * t);
                const color = `#${[1, 3, 5].map((k) => mix(k).toString(16).padStart(2, "0")).join("").toUpperCase()}`;
                const it = [p, color];
                stops.push(it);
                stops.sort((x, y) => x[0] - y[0]);
                putChosen(stops.indexOf(it));
            });
            const btns = sec.appendChild(el("div", "pbtns"));
            const add = btns.appendChild(el("button", null, T("分岐点を追加", "Add gradient stop")));
            add.type = "button";
            add.dataset.field = "gradientAdd";
            add.disabled = stops.length >= 10;
            add.addEventListener("click", () => {
                // Halfway to the next stop (or the one before, at the end), in its color.
                const [p, c] = stops[chosen];
                const next = stops[chosen + 1] || stops[chosen - 1];
                stops.splice(chosen + 1, 0, [Math.round((p + next[0]) / 2), c]);
                stops.sort((a, b) => a[0] - b[0]);
                remember({ gradientStop: chosen + 1 });
                put({});
            });
            const del = btns.appendChild(el("button", null, T("分岐点を削除", "Remove gradient stop")));
            del.type = "button";
            del.dataset.field = "gradientRemove";
            del.disabled = stops.length <= 2;
            del.addEventListener("click", () => remove(chosen));
            kit.colorRow(sec, T("色", "Color"), stops[chosen][1], null, (c) => {
                if (!c) return;
                stops[chosen][1] = c;
                put({});
            }, "gradientColor");
            const pos = sizeBox(line(sec, T("位置", "Position")), T("分岐点の位置", "Stop position"), (v) => {
                stops[chosen][0] = v;
                const moved = stops[chosen];
                stops.sort((a, b) => a[0] - b[0]);
                remember({ gradientStop: stops.indexOf(moved) });
                put({});
            }, { name: "%", step: 1, max: 100 });
            pos.input.dataset.field = "gradientPosition";
            pos.setCm(stops[chosen][0]);
        };
        // 文字 > フォント: フォント名, スタイル, サイズ, 下線, 色 (`fn` as `paint.font` and a
        // control's font have it); `color` and `setColor` its color (`none` its label for none).
        const fontSection = (fn, color, none, setColor) => {
            const font = (v) => edit({ font: v });
            const sec = section("text", T("フォント", "Font"));
            const row = line(sec, T("フォント名", "Font"));
            const combo = row.appendChild(el("span", "pcombo"));
            const input = combo.appendChild(el("input"));
            input.type = "text";
            input.value = fn.name || "";
            input.placeholder = fn.name ? "" : T("（テーマのフォント）", "(Theme font)");
            input.dataset.field = "fontName";
            input.spellcheck = false;
            input.autocomplete = "off";
            const take = (v) => {
                v = v.trim();
                if (v && v !== fn.name) font({ name: v });
            };
            input.addEventListener("change", () => take(input.value));
            input.addEventListener("keydown", (e) => {
                if (e.key === "Enter") {
                    e.preventDefault();
                    e.stopPropagation();
                    input.blur();
                    focusGrid();
                } else if (e.key === "Escape") {
                    e.preventDefault();
                    input.value = fn.name || "";
                    focusGrid();
                }
            });
            const drop = combo.appendChild(el("button", "pdrop"));
            drop.appendChild(el("span", "chev"));
            drop.type = "button";
            drop.title = T("フォントの一覧", "List of fonts");
            drop.addEventListener("click", () => openFontList(combo, take, fn.name || ""));
            const style = fn.bold && fn.italic ? "boldItalic" : fn.bold ? "bold" : fn.italic ? "italic" : "normal";
            kit.selectRow(sec, T("スタイル", "Style"), [["normal", T("標準", "Regular")], ["italic", T("斜体", "Italic")], ["bold", T("太字", "Bold")], ["boldItalic", T("太字 斜体", "Bold Italic")]], style, "fontStyle", (v) => font({ bold: v.startsWith("bold"), italic: /italic/i.test(v) }));
            const size = sizeBox(line(sec, T("サイズ", "Size")), T("フォント サイズ", "Font size"), (n) => n > 0 && n !== fn.size && font({ size: n }), { name: "pt", step: 1, min: 1, max: 409 });
            size.input.dataset.field = "fontSize";
            size.setCm(fn.size);
            // (Underlined with one line or not.)
            kit.selectRow(sec, T("下線", "Underline"), UNDERLINES.slice(0, 2), fn.underline ? "single" : "none", "underline", (v) => font({ underline: v === "single" }));
            kit.colorRow(sec, T("色", "Color"), color, none, setColor, "foreColor");
        };

        // 塗りつぶしと線
        if (canFill(obj)) {
            const sec = section("fill", T("塗りつぶし", "Fill"));
            const fill = paint.fill || null;
            const g = fill && paint.gradient && paint.gradient.stops && paint.gradient.stops.length > 1 ? paint.gradient : null;
            // A new gradient: from white to the color (as Excel's 淡色バリエーション, top to bottom).
            const fresh = () => ({ stops: [[0, "#FFFFFF"], [100, fill || lastShape.fill]], angle: 90 });
            choices(
                sec,
                [["none", T("塗りつぶしなし", "No fill")], ["solid", T("塗りつぶし (単色)", "Solid fill")], ["gradient", T("塗りつぶし (グラデーション)", "Gradient fill")]],
                g ? "gradient" : fill ? "solid" : "none",
                (v) => edit(v === "gradient" ? { gradient: fresh() } : { fill: v === "none" ? null : fill || lastShape.fill }),
            );
            if (fill && !g) colorRow(sec, "fill", fill, T("塗りつぶしなし", "No fill"), (c) => edit({ fill: c }));
            if (g) gradientRows(sec, g);
        }
        // An ActiveX control's 背景 (BackStyle, BackColor): 透明 or 不透明 in its color.
        if (ax && f.backColor !== undefined && t !== "SpinButton" && t !== "ScrollBar") {
            const sec = section("fill", T("背景（BackStyle・BackColor）", "Background (BackStyle, BackColor)"));
            choices(sec, [["transparent", T("透明（fmBackStyleTransparent）", "Transparent (fmBackStyleTransparent)")], ["opaque", T("不透明（fmBackStyleOpaque）", "Opaque (fmBackStyleOpaque)")]], f.opaque ? "opaque" : "transparent", (v) => edit({ backStyle: v }));
            if (f.opaque) kit.colorRow(sec, T("色", "Color"), f.backColor || null, T("既定の色", "Default color"), (c) => edit({ backColor: c }), "backColor");
        } else if (ax && f.backColor !== undefined) {
            kit.colorRow(section("fill", T("背景（BackColor）", "Background (BackColor)")), T("色", "Color"), f.backColor || null, T("既定の色", "Default color"), (c) => edit({ backColor: c }), "backColor");
        }
        if (canLine(obj)) {
            const sec = section("fill", T("線", "Line"));
            const color = paint.line || null;
            choices(sec, [["none", T("線なし", "No line")], ["solid", T("線 (単色)", "Solid line")]], color ? "solid" : "none", (v) => edit({ line: v === "none" ? null : color || lastShape.line }));
            if (color) {
                colorRow(sec, "line", color, T("線なし", "No line"), (c) => edit({ line: c }));
                const w = sizeBox(line(sec, T("幅", "Width")), T("線の幅", "Line width"), (pt) => edit({ lineWidth: pt }), { name: "pt", step: 0.25, max: 1584 });
                w.input.dataset.field = "lineWidth";
                w.setCm(paint.lineWidth ?? 0.75);
                if (paint.dash !== undefined) {
                    const dashes = [
                        ["solid", T("実線", "Solid")],
                        ["sysDot", T("丸点線", "Round Dot")],
                        ["sysDash", T("角点線", "Square Dot")],
                        ["dash", T("破線", "Dash")],
                        ["dashDot", T("一点鎖線", "Dash Dot")],
                        ["lgDash", T("長破線", "Long Dash")],
                        ["lgDashDot", T("長鎖線", "Long Dash Dot")],
                        ["lgDashDotDot", T("長二点鎖線", "Long Dash Dot Dot")],
                    ];
                    const now = dashes.some(([d]) => d === paint.dash) ? paint.dash : "";
                    const pick = kit.selectRow(sec, T("実線/点線", "Dash type"), now ? dashes : [...dashes, ["", T("ユーザー設定", "Custom")]], now, "lineDash", (v) => v && edit({ lineDash: v }), "pwide");
                    if (!now) pick.lastChild.disabled = true;
                }
            }
        }

        // 効果: those the grid draws (影 (外側), 反射, 光彩), each by its 標準スタイル and its
        // values; the others the file has (内側の影, ぼかし, 3-D, ...) stay as they are.
        if (canLine(obj) && "shadow" in paint) {
            const effectSection = (key, label, presets, values) => {
                const sec = section("effects", label);
                const now = paint[key] || null;
                const row = line(sec, T("標準スタイル", "Preset styles"));
                const pick = row.appendChild(el("select", "pwide"));
                pick.dataset.field = `${key}-preset`;
                const same = (p) => now && Object.keys(p).every((k) => k === "color" || Math.abs((now[k] ?? 0) - p[k]) < 0.01);
                let chosen = now ? "" : "none";
                presets.forEach(([label, p], i) => {
                    pick.appendChild(el("option", null, label)).value = String(i);
                    if (!chosen && same(p)) chosen = String(i);
                });
                pick.insertBefore(el("option", null, T("なし", "None")), pick.firstChild).value = "none";
                if (!chosen) {
                    const custom = pick.appendChild(el("option", null, T("ユーザー設定", "Custom")));
                    custom.value = "";
                    custom.disabled = true;
                }
                pick.value = chosen;
                pick.addEventListener("change", () => {
                    if (pick.value === "none") return edit({ [key]: null });
                    const p = { ...presets[+pick.value][1] };
                    if (key !== "reflection") p.color = (now && now.color) || lastShape[key];
                    edit({ [key]: p });
                });
                if (!now) return;
                for (const [field, label, unit] of values) {
                    if (field === "color") {
                        colorRow(sec, key, now.color, null, (c) => c && edit({ [key]: { color: c } }));
                        continue;
                    }
                    const b = sizeBox(line(sec, label), label, (v) => edit({ [key]: { [field]: v } }), unit);
                    b.input.dataset.field = `${key}-${field}`;
                    b.setCm(now[field] ?? 0);
                }
            };
            const pct = { name: "%", step: 1, max: 100 };
            const pts = (max) => ({ name: "pt", step: 1, max });
            const shadow = (angle, distance = 3, blur = 4) => ({ transparency: 60, blur, angle, distance });
            effectSection(
                "shadow",
                T("影", "Shadow"),
                [
                    [T("オフセット: 右下", "Offset: Bottom Right"), shadow(45)],
                    [T("オフセット: 下", "Offset: Bottom"), shadow(90)],
                    [T("オフセット: 左下", "Offset: Bottom Left"), shadow(135)],
                    [T("オフセット: 右", "Offset: Right"), shadow(0)],
                    [T("オフセット: 中央", "Offset: Center"), shadow(0, 0, 5)],
                    [T("オフセット: 左", "Offset: Left"), shadow(180)],
                    [T("オフセット: 右上", "Offset: Top Right"), shadow(315)],
                    [T("オフセット: 上", "Offset: Top"), shadow(270)],
                    [T("オフセット: 左上", "Offset: Top Left"), shadow(225)],
                ],
                [
                    ["color", T("色", "Color")],
                    ["transparency", T("透明度", "Transparency"), pct],
                    ["blur", T("ぼかし", "Blur"), pts(100)],
                    ["angle", T("角度", "Angle"), { name: "°", step: 1, max: 359 }],
                    ["distance", T("距離", "Distance"), pts(200)],
                ],
            );
            effectSection(
                "reflection",
                T("反射", "Reflection"),
                [
                    [T("反射 (弱): 接触", "Tight Reflection: Touching"), { transparency: 48, size: 35, distance: 0 }],
                    [T("反射 (中): 接触", "Half Reflection: Touching"), { transparency: 50, size: 55, distance: 0 }],
                    [T("反射 (強): 接触", "Full Reflection: Touching"), { transparency: 50, size: 90, distance: 0 }],
                    [T("反射 (弱): 4 pt オフセット", "Tight Reflection: 4 pt offset"), { transparency: 48, size: 35, distance: 4 }],
                    [T("反射 (中): 4 pt オフセット", "Half Reflection: 4 pt offset"), { transparency: 50, size: 55, distance: 4 }],
                    [T("反射 (強): 4 pt オフセット", "Full Reflection: 4 pt offset"), { transparency: 50, size: 90, distance: 4 }],
                    [T("反射 (弱): 8 pt オフセット", "Tight Reflection: 8 pt offset"), { transparency: 48, size: 35, distance: 8 }],
                    [T("反射 (中): 8 pt オフセット", "Half Reflection: 8 pt offset"), { transparency: 50, size: 55, distance: 8 }],
                    [T("反射 (強): 8 pt オフセット", "Full Reflection: 8 pt offset"), { transparency: 50, size: 90, distance: 8 }],
                ],
                [
                    ["transparency", T("透明度", "Transparency"), pct],
                    ["size", T("サイズ", "Size"), pct],
                    ["distance", T("距離", "Distance"), pts(200)],
                ],
            );
            effectSection(
                "glow",
                T("光彩", "Glow"),
                [5, 8, 11, 18].map((size) => [T(`光彩: ${size} pt`, `Glow: ${size} pt`), { transparency: 60, size }]),
                [
                    ["color", T("色", "Color")],
                    ["size", T("サイズ", "Size"), pts(150)],
                    ["transparency", T("透明度", "Transparency"), pct],
                ],
            );
        }
        // ぼかし (its 標準スタイル and its size) and 3-D 書式 > 面取り: 上 (its kind, 幅, 高さ).
        if (canLine(obj) && "softEdge" in paint) {
            const sec = section("effects", T("ぼかし", "Soft Edges"));
            const now = paint.softEdge;
            const sizes = [1, 2.5, 5, 10, 25, 50];
            const pick = kit.selectRow(sec, T("標準スタイル", "Preset styles"), [["none", T("なし", "No Soft Edges")], ...sizes.map((n) => [String(n), T(`${n} pt`, `${n} Point`)]), ...(now !== null && !sizes.includes(now) ? [["", T("ユーザー設定", "Custom")]] : [])], now === null ? "none" : sizes.includes(now) ? String(now) : "", "softEdge-preset", (v) => v && edit({ softEdge: v === "none" ? null : +v }), "pwide");
            if (pick.value === "") pick.lastChild.disabled = true;
            const b = sizeBox(line(sec, T("サイズ", "Size")), T("ぼかしのサイズ", "Soft edge size"), (v) => edit({ softEdge: v > 0 ? v : null }), { name: "pt", step: 1, max: 100 });
            b.input.dataset.field = "softEdge";
            b.setCm(now ?? 0);
        }
        if (canFill(obj) && "bevel" in paint) {
            const sec = section("effects", T("3-D 書式", "3-D Format"));
            const now = paint.bevel;
            const kinds = [
                ["circle", T("丸", "Circle")],
                ["relaxedInset", T("額縁", "Relaxed Inset")],
                ["cross", T("十字", "Cross")],
                ["coolSlant", T("クールな傾斜", "Cool Slant")],
                ["angle", T("角度", "Angle")],
                ["softRound", T("ソフト ラウンド", "Soft Round")],
                ["convex", T("凸型", "Convex")],
                ["slope", T("スロープ", "Slope")],
                ["divot", T("ディボット", "Divot")],
                ["riblet", T("リブレット", "Riblet")],
                ["hardEdge", T("ハード エッジ", "Hard Edge")],
                ["artDeco", T("アール デコ", "Art Deco")],
            ];
            kit.selectRow(sec, T("面取り: 上", "Top bevel"), [["none", T("なし", "No Bevel")], ...kinds], now ? now.type : "none", "bevel-type", (v) => edit({ bevel: v === "none" ? null : { type: v, width: now ? now.width : 6, height: now ? now.height : 6 } }), "pwide");
            if (now) {
                for (const [key, label] of [["width", T("幅", "Width")], ["height", T("高さ", "Height")]]) {
                    const b = sizeBox(line(sec, label), T(`面取りの${label}`, `Bevel ${label}`), (v) => edit({ bevel: { ...now, [key]: v } }), { name: "pt", step: 0.5, max: 1584 });
                    b.input.dataset.field = `bevel-${key}`;
                    b.setCm(now[key]);
                }
            }
        }

        // サイズ (cm), 回転 (°)
        const size = section("size", T("サイズ", "Size"));
        const b = boxOfObject(selected);
        for (const [field, label, px] of [["height", T("高さ", "Height"), b.h], ["width", T("幅", "Width"), b.w]]) {
            const row = line(size, label);
            const spin = sizeBox(row, T(`図形の${label}`, `Shape ${label}`), (cm) => {
                const now = boxOfObject(obj.box || selected);
                const v = (cm * 96) / 2.54;
                moveObject(obj, field === "height" ? { ...now, h: v } : { ...now, w: v });
            });
            spin.input.dataset.field = field;
            spin.setCm(cmOf(px));
        }
        if (canTurn(obj)) {
            const turn = sizeBox(line(size, T("回転", "Rotation")), T("図形の回転", "Shape rotation"), (deg) => edit({ rotation: ((Math.round(deg) % 360) + 360) % 360 }), { name: "°", step: 1, min: -3600, max: 3600 });
            turn.input.dataset.field = "rotation";
            turn.setCm(Math.round(obj.rot || 0));
            const flips = size.appendChild(el("div", "pbtns"));
            for (const [label, vertical] of [[T("左右反転", "Flip Horizontal"), false], [T("上下反転", "Flip Vertical"), true]]) {
                const fb = flips.appendChild(el("button", null, label));
                fb.type = "button";
                fb.addEventListener("click", () => objectEdit(obj, flipChange(obj, vertical)));
            }
        }
        // (An ActiveX control's AutoSize: its size by what it shows.)
        if (ax && f.enabled !== undefined && !["ListBox", "SpinButton", "ScrollBar"].includes(t)) kit.checkRow(size, T("自動サイズ（AutoSize）", "Auto size (AutoSize)"), f.autoSize, "autoSize", (on) => edit({ autoSize: on }));

        // プロパティ (オブジェクトの位置関係, オブジェクトを印刷する) and 保護 (ロック, 文字列のロック),
        // named as the cells' 保護 is.
        const props = obj.props;
        if (props) {
            const sec = section("size", T("プロパティ", "Properties"));
            choices(
                sec,
                [
                    ["twoCell", T("セルに合わせて移動やサイズ変更をする", "Move and size with cells")],
                    ["oneCell", T("セルに合わせて移動するがサイズ変更はしない", "Move but don't size with cells")],
                    ["absolute", T("セルに合わせて移動やサイズ変更をしない", "Don't move or size with cells")],
                ],
                props.placement,
                (v) => edit({ placement: v }),
            );
            kit.checkRow(sec, T("オブジェクトを印刷する", "Print object"), props.print, "print", (on) => edit({ print: on }));
            const lock = section("size", T("保護", "Protection"));
            kit.checkRow(lock, T("ロック", "Locked"), props.locked, "locked", (on) => edit({ locked: on }));
            if (props.lockText !== null && props.lockText !== undefined) kit.checkRow(lock, T("文字列のロック", "Lock text"), props.lockText, "lockText", (on) => edit({ lockText: on }));
        }
        // 代替テキスト (a control's)
        if (isControl(obj) && f.altText !== undefined) {
            const sec = section("size", T("代替テキスト", "Alt Text"));
            const alt = sec.appendChild(el("textarea", "ptext"));
            alt.rows = 3;
            alt.value = f.altText || "";
            alt.dataset.field = "altText";
            alt.title = T("Ctrl+Enter で確定", "Ctrl+Enter to confirm");
            alt.addEventListener("change", () => alt.value !== (f.altText || "") && edit({ altText: alt.value }));
            alt.addEventListener("keydown", (e) => {
                if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
                    e.preventDefault();
                    alt.blur();
                    focusGrid();
                } else if (e.key === "Escape") {
                    e.preventDefault();
                    alt.value = f.altText || "";
                    focusGrid();
                }
            });
        }

        // コントロール: what its kind has (the linked cell, the items, the state, the values)
        if (isControl(obj) && obj.form) {
            const sec = section("size", T("コントロール", "Control"));
            if (["CheckBox", "Radio", "OptionButton", "ToggleButton"].includes(t)) {
                const row = sec.appendChild(el("label", "prow pcheck"));
                const on = row.appendChild(el("input"));
                on.type = "checkbox";
                on.checked = !!f.checked;
                on.dataset.field = "checked";
                row.appendChild(el("span", null, T("オン（チェックする）", "Checked")));
                on.addEventListener("change", () => edit({ checked: on.checked }));
            }
            const ref = (label, key) => {
                const input = box(sec, label, key, f[key] || "", (v) => {
                    v = v.trim().replace(/^=/, "");
                    if (v !== (f[key] || "")) edit({ [key]: v || null });
                });
                input.placeholder = key === "items" ? "$A$1:$A$5" : "$B$2";
            };
            if (["List", "Drop", "ListBox", "ComboBox"].includes(t)) ref(ax ? "ListFillRange" : T("入力範囲", "Input range"), "items");
            if (["CheckBox", "Radio", "List", "Drop", "Spin", "Scroll", "OptionButton", "ToggleButton", "TextBox", "ListBox", "ComboBox", "SpinButton", "ScrollBar"].includes(t)) ref(ax ? "LinkedCell" : T("リンクするセル", "Cell link"), "link");
            const number = (label, key, op, limits) => {
                const input = box(sec, label, op, String(f[key] || 0), (v) => {
                    const n = Math.round(+v);
                    if (v.trim() !== "" && isFinite(n) && n !== (f[key] || 0)) edit({ [op]: n });
                }, "number");
                Object.assign(input, limits ? { min: "0", max: "30000", step: "1" } : { step: "1" });
            };
            // The item selected (a form control's list or combo box: its number; 0 none).
            if (t === "List" || t === "Drop") number(T("選択している項目", "Selected item"), "sel", "selected", true);
            if (["Spin", "Scroll", "SpinButton", "ScrollBar"].includes(t)) {
                const numbers = ax
                    ? [["Value", "val", "value"], ["Min", "min", "min"], ["Max", "max", "max"], ["SmallChange", "inc", "step"]]
                    : [[T("現在値", "Current value"), "val", "value"], [T("最小値", "Minimum value"), "min", "min"], [T("最大値", "Maximum value"), "max", "max"], [T("変化の増分", "Incremental change"), "inc", "step"]];
                if (t === "Scroll" || t === "ScrollBar") numbers.push([ax ? "LargeChange" : T("ページ単位の変化", "Page change"), "page", "page"]);
                for (const [label, key, op] of numbers) number(label, key, op, !ax);
            }
            // An ActiveX control's Enabled (WordWrap is 文字の制御's, AutoSize サイズ's).
            if (ax && f.enabled !== undefined) kit.checkRow(sec, T("有効（Enabled）", "Enabled (Enabled)"), f.enabled, "enabled", (on) => edit({ enabled: on }));
            if (!sec.querySelector(".prow")) sec.parentNode.remove();
        }

        // コード: its name and how the code refers to it, its events, its properties (オブジェクト
        // モデル: as the object model has them, as a browser's developer tools list an element's)
        {
            const sec = section("code", T("オブジェクト", "Object"));
            const named = (label, value, title) => {
                const row = sec.appendChild(el("div", "prow"));
                row.appendChild(el("span", "plabel", label));
                const v = row.appendChild(el("span", "pcode", value));
                v.title = title;
            };
            // Its name: changed here where the file keeps one (an edit `object` with
            // `rename`). An object of the drawing is told from the others by its name, so it is
            // picked again by the new one.
            if (obj.name && movable(obj)) {
                const input = box(sec, T("名前", "Name"), "rename", obj.name, (v) => {
                    const n = v.trim();
                    if (!n || n === obj.name || busy || !view) return;
                    pickAfter(isControl(obj) ? keyOf(obj) : n);
                    postEdit([{ op: "object", sheet: view.sheet.name, ...target(obj), rename: n }]);
                });
                input.title = obj.activex !== undefined
                    ? T("オブジェクトの名前（Name）。コードはこの名前で参照するので、変えたらシートのファイルの @on(\"名前.イベント\") も直します", "The name of the object (Name). Code refers to it by this name: after changing it, fix @on(\"Name.Event\") in the sheet's file too")
                    : T("オブジェクトの名前（Name）", "The name of the object (Name)");
            } else {
                named(T("名前", "Name"), obj.name || (obj.shapeId !== undefined ? `_x0000_s${obj.shapeId}` : ""), T("オブジェクトの名前（Name）", "The name of the object (Name)"));
            }
            const code = view.sheet.codeName || "Sheet1";
            named(T("コード", "Code"), obj.activex !== undefined && obj.name ? `${code}.${obj.name}` : `${code}.shapes(${JSON.stringify(obj.name || "")})`, T("コードからこのオブジェクトを参照する書き方", "How code refers to this object"));
        }
        const items = eventItems(obj);
        if (items.length) {
            const sec = section("code", T("イベント", "Events"));
            if (!ax) sec.appendChild(el("div", "pnote", obj.macro ? T(`${eventName(obj)}イベント: ${obj.macro}`, `${eventName(obj)} event: ${obj.macro}`) : T(`${eventName(obj)}イベントは登録されていません`, `No ${eventName(obj)} event is registered`)));
            const btns = sec.appendChild(el("div", "pbtns"));
            for (const [label, act] of items) {
                const mb = btns.appendChild(el("button", null, label));
                mb.type = "button";
                mb.addEventListener("click", act);
            }
        }
        propertyTree(section("code", T("オブジェクト モデル", "Object model")), obj);

        // 文字: the text of a control (its caption or value), then what the cells' 文字 has, in
        // its order and by its names: フォント, 文字飾り, 文字の配置, 文字の制御, and 余白. (A
        // shape's text is typed in the shape.)
        const tb = obj.textBox;
        if (obj.text !== undefined && !tb) {
            const sec = section("text", ax ? (["TextBox", "ListBox", "ComboBox"].includes(t) ? T("文字（Value）", "Text (Value)") : T("文字（Caption）", "Text (Caption)")) : T("文字", "Text"));
            const text = sec.appendChild(el("textarea", "ptext"));
            text.rows = 4;
            text.value = obj.text;
            text.dataset.field = "text";
            text.title = T("Ctrl+Enter で確定", "Ctrl+Enter to confirm");
            const commit = () => {
                if (text.value !== obj.text) edit({ text: text.value });
            };
            text.addEventListener("change", commit);
            text.addEventListener("keydown", (e) => {
                if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
                    e.preventDefault();
                    text.blur();
                    focusGrid();
                } else if (e.key === "Escape") {
                    e.preventDefault();
                    text.value = obj.text;
                    focusGrid();
                }
            });
        }

        // 文字 > フォント, 文字飾り: a control's font (an ActiveX control's Font, a form button's)
        // and its color (ForeColor)
        if (isControl(obj) && f.font) {
            const fn = f.font;
            fontSection(fn, f.foreColor || null, ax ? T("既定の色", "Default color") : T("自動", "Automatic"), (c) => edit({ foreColor: c }));
            kit.checkRow(section("text", T("文字飾り", "Effects")), T("取り消し線", "Strikethrough"), fn.strike, "strike", (on) => edit({ font: { strike: on } }));
        } else if (tb && paint.font) {
            // A shape's text (all of it, as Excel's when the shape is selected): its color, its
            // own or the style's (自動).
            fontSection(paint.font, paint.font.color, T("自動", "Automatic"), (c) => c && edit({ font: { color: c } }));
        }

        // 文字 > 文字の配置: a shape's text box (縦位置), a form button's (横位置, 縦位置)
        const button = isControl(obj) && !ax && f.textAlign !== undefined;
        if (tb) {
            kit.selectRow(section("text", T("文字の配置", "Text alignment")), T("縦位置", "Vertical"), [["t", T("上揃え", "Align Top")], ["ctr", T("上下中央揃え", "Align Middle")], ["b", T("下揃え", "Align Bottom")]], tb.anchor, "textAnchor", (v) => edit({ textAnchor: v }), "pwide");
        } else if (button) {
            const sec = section("text", T("文字の配置", "Text alignment"));
            const ends = [["justify", T("両端揃え", "Justify")], ["distributed", T("均等割り付け", "Distributed")]];
            kit.selectRow(sec, T("横位置", "Horizontal"), [["left", T("左揃え", "Align Left")], ["center", T("中央揃え", "Center")], ["right", T("右揃え", "Align Right")], ...ends], f.textAlign, "textAlign", (v) => edit({ textAlign: v }), "pwide");
            kit.selectRow(sec, T("縦位置", "Vertical"), [["top", T("上揃え", "Align Top")], ["center", T("上下中央揃え", "Align Middle")], ["bottom", T("下揃え", "Align Bottom")], ...ends], f.textVAlign, "textVAlign", (v) => edit({ textVAlign: v }), "pwide");
        }
        // 文字 > 文字の制御: 図形内でテキストを折り返す (a shape's text box), an ActiveX control's
        // WordWrap
        if (tb) {
            // (Sized to its text, the shape shows all of it: the text is not let out, as Excel
            // has it, and the check box is off.)
            const sec = section("text", T("文字の制御", "Text control"));
            kit.checkRow(sec, T("テキストに合わせて図形のサイズを調整する", "Resize shape to fit text"), tb.autoFit, "textAutoFit", (on) => edit(on ? { textAutoFit: true, ...fittedHeight(obj) } : { textAutoFit: false }));
            const out = kit.checkRow(sec, T("テキストを図形からはみ出して表示する", "Allow text to overflow shape"), tb.overflow && !tb.autoFit, "textOverflow", (on) => edit({ textOverflow: on }));
            out.disabled = !!tb.autoFit;
            kit.checkRow(sec, T("図形内でテキストを折り返す", "Wrap text in shape"), tb.wrap, "textWrap", (on) => edit({ textWrap: on }));
        } else if (ax && f.enabled !== undefined && !["ListBox", "ComboBox", "SpinButton", "ScrollBar"].includes(t)) kit.checkRow(section("text", T("文字の制御", "Text control")), T("折り返し（WordWrap）", "Word wrap (WordWrap)"), f.wordWrap, "wordWrap", (on) => edit({ wordWrap: on }));
        // 文字 > 余白: 左・右・上・下 (cm) of a shape's text box, or of a form button (自動, or its own)
        if (tb || button) {
            const sec = section("text", T("余白", "Margins"));
            const inset = tb ? tb.inset : f.inset;
            if (button) kit.checkRow(sec, T("自動", "Automatic"), f.insetAuto, "insetAuto", (on) => edit(on ? { insetAuto: true } : { inset: { left: inset[0], top: inset[1], right: inset[2], bottom: inset[3] } }));
            if (tb || !f.insetAuto) {
                const cm = (pt) => Math.round(((pt * 2.54) / 72) * 100) / 100;
                [["left", T("左", "Left"), 0], ["right", T("右", "Right"), 2], ["top", T("上", "Top"), 1], ["bottom", T("下", "Bottom"), 3]].forEach(([key, label, i]) => {
                    const m = sizeBox(line(sec, label), T(`${label}余白`, `${label} margin`), (v) => edit({ inset: { [key]: Math.round(((v * 72) / 2.54) * 100) / 100 } }), { step: 0.05, max: 50 });
                    m.input.dataset.field = `inset-${key}`;
                    m.setCm(cm(inset[i]));
                });
            }
        }

        kit.finish(PANE_PAGES, PANE_ICONS, "panePage", focus);
    }

    // ---- セルの書式設定 (Ctrl+1): the formats of the cells selected in the pane at the right, as
    // Excel's dialog has them (表示形式, 配置, フォント, 罫線, 塗りつぶし, 保護) but with the
    // controls of 図形の書式設定 and its pages: 表示形式, 文字 (フォント and 配置, as an object's
    // 文字), 塗りつぶしと罫線 (as an object's 塗りつぶしと線), プロパティ; each is set as it is
    // changed. Shown for the active cell (the borders: for the range), as Excel's dialog opens.
    // プロパティ has 保護 and what the cells selected are in: the rules of 条件付き書式 and the
    // names defined.

    const CELL_PAGES = [
        ["number", T("表示形式", "Number")],
        ["font", T("文字", "Font")],
        ["fill", T("塗りつぶしと罫線", "Fill & Border")],
        ["props", T("プロパティ", "Properties")],
    ];
    const CELL_ICONS = {
        number: '<path d="M8.5 3.5 7 16.5M13.5 3.5 12 16.5M3.5 7.5h13M3 12.5h13"/>',
        font: PANE_ICONS.text,
        fill: PANE_ICONS.fill,
        props: '<rect x="4.5" y="2.5" width="11" height="15" rx="1.5"/><path d="M7 6.5h1M7 10.5h1M7 14.5h1M10 6.5h3M10 10.5h3M10 14.5h3"/>',
    };
    const H_ALIGNS = [
        ["general", T("標準", "General")],
        ["left", T("左揃え", "Align Left")],
        ["center", T("中央揃え", "Center")],
        ["right", T("右揃え", "Align Right")],
        ["fill", T("繰り返し", "Fill")],
        ["justify", T("両端揃え", "Justify")],
        ["centerContinuous", T("選択範囲内で中央", "Center Across Selection")],
        ["distributed", T("均等割り付け", "Distributed")],
    ];
    const V_ALIGNS = [
        ["top", T("上揃え", "Align Top")],
        ["center", T("上下中央揃え", "Align Middle")],
        ["bottom", T("下揃え", "Align Bottom")],
        ["justify", T("両端揃え", "Justify")],
        ["distributed", T("均等割り付け", "Distributed")],
    ];
    const UNDERLINES = [
        ["none", T("なし", "None")],
        ["single", T("一重線", "Single")],
        ["double", T("二重線", "Double")],
        ["singleAccounting", T("一重線 (会計)", "Single Accounting")],
        ["doubleAccounting", T("二重線 (会計)", "Double Accounting")],
    ];
    // The patterns of 塗りつぶし > パターンの種類 (as Excel lists them) and their tiles (as the
    // grid draws them: a row of pixels per string, '1' the pattern's color).
    const FILL_PATTERNS = [
        ["solid", T("単色", "Solid"), null],
        ["darkGray", T("75% 灰色", "75% Gray"), ["0111", "1101"]],
        ["mediumGray", T("50% 灰色", "50% Gray"), ["10", "01"]],
        ["lightGray", T("25% 灰色", "25% Gray"), ["1000", "0010"]],
        ["gray125", T("12.5% 灰色", "12.5% Gray"), ["1000", "0000", "0010", "0000"]],
        ["gray0625", T("6.25% 灰色", "6.25% Gray"), ["10000000", "00000000", "00001000", "00000000"]],
        ["darkHorizontal", T("横 縞", "Horizontal Stripe"), ["1", "1", "0", "0"]],
        ["darkVertical", T("縦 縞", "Vertical Stripe"), ["1100"]],
        ["darkDown", T("右下がり斜線 縞", "Reverse Diagonal Stripe"), ["1100", "0110", "0011", "1001"]],
        ["darkUp", T("左下がり斜線 縞", "Diagonal Stripe"), ["0011", "0110", "1100", "1001"]],
        ["darkGrid", T("斜線 格子", "Diagonal Crosshatch"), ["1100", "1100", "0011", "0011"]],
        ["darkTrellis", T("極太 斜線 格子", "Thick Diagonal Crosshatch"), ["1100", "1111", "0011", "1111"]],
        ["lightHorizontal", T("実線 横 縞", "Thin Horizontal Stripe"), ["1", "0", "0", "0"]],
        ["lightVertical", T("実線 縦 縞", "Thin Vertical Stripe"), ["1000"]],
        ["lightDown", T("実線 右下がり斜線 縞", "Thin Reverse Diagonal Stripe"), ["1000", "0100", "0010", "0001"]],
        ["lightUp", T("実線 左下がり斜線 縞", "Thin Diagonal Stripe"), ["0001", "0010", "0100", "1000"]],
        ["lightGrid", T("実線 横 格子", "Thin Horizontal Crosshatch"), ["1111", "1000", "1000", "1000"]],
        ["lightTrellis", T("実線 斜線 格子", "Thin Diagonal Crosshatch"), ["1001", "0110", "0110", "1001"]],
    ];
    // A fill as CSS: its color, or its pattern in `fg` (black without one) over `bg` (white).
    function fillCss(pattern, fg, bg) {
        if (pattern === "none") return "";
        if (pattern === "solid") return fg ? `background:${fg};` : "";
        const tile = (FILL_PATTERNS.find((p) => p[0] === pattern) || [])[2];
        if (!tile) return "";
        let d = "";
        tile.forEach((row, y) => [...row].forEach((b, x) => b === "1" && (d += `M${x} ${y}h1v1h-1z`)));
        const svg = `<svg xmlns='http://www.w3.org/2000/svg' width='${tile[0].length}' height='${tile.length}' shape-rendering='crispEdges'><path fill='${fg || "#000000"}' d='${d}'/></svg>`;
        return `background:${bg || "#FFFFFF"} url("data:image/svg+xml,${encodeURIComponent(svg)}");`;
    }
    // The formats of a cell (the sheet's `formats`): its own, else its row's or its column's.
    function formatAt(r, c) {
        const s = view.sheet;
        const list = s.formats || [{}];
        const cell = cellOf(r, c);
        const i = cell ? cell.fm || 0 : s.rowFormats && s.rowFormats[r] !== undefined ? s.rowFormats[r] : colRun(s.colFormats, c) !== undefined ? colRun(s.colFormats, c) : 0;
        return list[i] || {};
    }
    // The number format of a cell, [as in the file, as Japanese Excel shows it (when not the
    // same)]: a value's, else (an empty cell) that of its formats, its row's or its column's.
    function numberCodeAt(r, c) {
        const cell = cellOf(r, c);
        const f = cell && cell.t !== undefined ? cell : formatAt(r, c);
        return [f.n, f.sn];
    }
    // The borders of the cells selected, as Excel's 罫線 shows them: the sides of the range (or
    // those its neighbors draw there), the lines between its cells, and the diagonals of its
    // first cell. Each { s: the line's name, c: its color (null: automatic) } or null.
    function bordersOf(s) {
        const at = (r, c) => (r >= 0 && c >= 0 ? formatAt(r, c).borders || {} : {});
        const one = single(s);
        const tl = at(s.r1, s.c1);
        const br = at(s.r2, s.c2);
        return {
            left: tl.left || at(s.r1, s.c1 - 1).right || null,
            top: tl.top || at(s.r1 - 1, s.c1).bottom || null,
            right: br.right || at(s.r2, s.c2 + 1).left || null,
            bottom: br.bottom || at(s.r2 + 1, s.c2).top || null,
            insideV: !one && s.c2 > s.c1 ? tl.right || at(s.r1, s.c1 + 1).left || null : null,
            insideH: !one && s.r2 > s.r1 ? tl.bottom || at(s.r1 + 1, s.c1).top || null : null,
            diagDown: tl.diagDown || null,
            diagUp: tl.diagUp || null,
        };
    }
    // The 線のスタイル and 線の色 the borders are drawn with (the ribbon's menu and the pane's 罫線
    // share them; kept with the page's state, as the page is drawn again at each edit).
    function setPen(change) {
        Object.assign(borderPen, change);
        remember({ borderPen: { ...borderPen } });
        const line = tools.borderLine;
        if (line) {
            const label = (BORDER_LINES.find((l) => l[0] === borderPen.line) || BORDER_LINES[0])[1];
            line.querySelector(".sample").innerHTML = lineSample(borderPen.line, 28);
            line.title = T(`線のスタイル（${label}）`, `Line style (${label})`);
        }
        const color = tools.borderColor;
        if (color) {
            color.querySelector(".bar").style.background = borderPen.color || "#000000";
            color.title = T(`線の色（${borderPen.color || "自動"}）`, `Line color (${borderPen.color || "Automatic"})`);
        }
    }
    // 表示形式 of "セルの書式設定" in the section `sec` of a pane's kit: 分類, サンプル, and what
    // the kind has (as the dialog's page). `o.now`: the format (as the dialog shows it; null:
    // none, with `o.unset`), `o.cell` what サンプル shows, `o.at` where it is (the kind chosen
    // last there is kept); `o.put(code)` sets a format (as in the file), `o.redraw(field)` draws
    // it all again. Gives the list of 種類 ({ list, where }) when it has one.
    function numberSection(kit, sec, o) {
        const { block, spin, selectRow, checkRow } = kit;
        const { cell, at } = o;
        let numberList = null;
        if (o.now === null) {
            const pick = selectRow(sec, T("分類", "Category"), [["", T("（設定なし）", "(not set)")]].concat(FORMAT_KINDS.map((k) => [k.key, k.label])), "", "numberKind", (key) => {
                const next = FORMAT_KINDS.find((k) => k.key === key);
                if (!next) return;
                const code = next.code ? next.code({ places: 2, comma: false, symbol: "¥", negative: "minus" }) : next.custom ? "G/標準" : next.list[0];
                remember({ numKind: { at, code, kind: key } });
                o.put(fileCode(code));
            });
            pick.options[0].hidden = true;
            return null;
        }
        {
            const now = o.now;
            // The kind chosen last for this cell, while its format is what it made (ユーザー定義
            // stays so, as the format is one of another kind too).
            const was = saved.numKind;
            const start = kindOf(now);
            let kind = was && was.at === at && was.code === now ? FORMAT_KINDS.find((k) => k.key === was.kind) || start.kind : start.kind;
            const state = { ...start.state };
            const apply = (code, kindKey) => {
                code = code.trim();
                remember({ numKind: { at, code, kind: kindKey || kind.key } });
                if (!code) return;
                if (fileCode(code) !== fileCode(now)) o.put(fileCode(code));
                else o.redraw("numberKind");
            };
            selectRow(sec, T("分類", "Category"), FORMAT_KINDS.map((k) => [k.key, k.label]), kind.key, "numberKind", (key) => {
                const next = FORMAT_KINDS.find((k) => k.key === key);
                // ユーザー定義 starts from the format so far, the others from their first.
                const code = next.code ? next.code(next.key === start.kind.key ? state : { places: 2, comma: false, symbol: "¥", negative: "minus" }) : next.custom ? now : next.list.includes(now) ? now : next.list[0];
                apply(code, key);
            });
            const sample = block(sec, T("サンプル", "Sample")).appendChild(el("div", "psample"));
            const t = sampleText(cell, now);
            sample.textContent = t === null ? T("（ここでは表示できません）", "(cannot be shown here)") : t === "" ? " " : t;
            if (kind.places) {
                spin(sec, T("小数点以下の桁数", "Decimal places"), "places", state.places, (n) => apply(kind.code({ ...state, places: Math.round(n) })), { name: "", step: 1, max: 30 });
            }
            if (kind.symbol) selectRow(sec, T("記号", "Symbol"), [["¥", "¥"], ["$", "$"], ["", T("なし", "None")]], state.symbol, "symbol", (v) => apply(kind.code({ ...state, symbol: v })));
            if (kind.comma) checkRow(sec, T("桁区切り (,) を使用する", "Use 1000 Separator (,)"), state.comma, "comma", (on) => apply(kind.code({ ...state, comma: on })));
            if (kind.negative) {
                const list = block(sec, T("負の数の表示形式", "Negative numbers")).appendChild(el("select", "plistbox"));
                list.size = NEGATIVES.length;
                list.dataset.field = "negative";
                for (const [v, l] of NEGATIVES) {
                    const opt = list.appendChild(el("option", null, kind.key === "currency" ? l.replace(/1,234/, `${state.symbol}1,234`) : l));
                    opt.value = v;
                    if (v.includes("red")) opt.className = "red";
                }
                list.value = state.negative;
                list.addEventListener("change", () => apply(kind.code({ ...state, negative: list.value })));
            }
            if (kind.list) {
                const b = block(sec, kind.custom ? null : T("種類", "Type"));
                let typed = null;
                if (kind.custom) {
                    typed = kit.box(b, T("種類", "Type"), "numberCode", now, (v) => apply(v));
                    typed.classList.add("pcode");
                    typed.placeholder = "G/標準";
                }
                const codes = kind.custom && !kind.list.includes(now) ? [now].concat(kind.list) : kind.list;
                const list = b.appendChild(el("select", "plistbox"));
                list.size = 8;
                list.dataset.field = "numberList";
                // Each by its name, or as Excel's sample (2012/3/14 13:30:55.2) shows in it (* before
                // those of the system), or as it is (ユーザー定義).
                const x = 40982 + 48655.2 / 86400;
                codes.forEach((c, i) => {
                    const file = fileCode(c);
                    const shown = kind.custom ? c : kind.names ? kind.names[i] : (SYSTEM_CODES.includes(c) ? "*" : "") + (formatNumber(/\[[hms]+\]/i.test(file) ? 1 + (x % 1) : x, file === "m/d/yyyy" ? "yyyy/m/d" : file === "m/d/yyyy h:mm" ? "yyyy/m/d h:mm" : file) ?? c);
                    const opt = list.appendChild(el("option", null, shown));
                    opt.value = c;
                    opt.title = c;
                });
                list.value = codes.includes(now) ? now : "";
                const where = `${at}:${kind.key}`;
                numberList = { list, where };
                list.addEventListener("scroll", () => remember({ numberListTop: { where, top: list.scrollTop } }), { passive: true });
                list.addEventListener("change", () => {
                    if (typed) typed.value = list.value;
                    remember({ numberListTop: { where, top: list.scrollTop } });
                    apply(list.value);
                });
            }
            if (kind.note) sec.appendChild(el("div", "pnote", kind.note));
        }
        return numberList;
    }
    function openCellPane(page) {
        if (!editable || !view || !sel) return;
        if (entry) commit(null);
        openPane("cells", page);
    }
    function cellPane(body, focus) {
        const kit = paneKit(body);
        const { section, line, colorRow, checkRow, selectRow, block, spin } = kit;
        const fm = formatAt(sel.ar, sel.ac);
        const range = allAreas()
            .map((a) => areaText(a))
            .join(",");
        body.appendChild(el("div", "pname", range));
        // (A list of the pane is chosen from by a click: the grid then has the focus.)
        const set = (change) => format(change);

        // The list of 種類 (drawn again as a format is chosen in it): where it was scrolled to.
        let numberList = null;
        // 表示形式: 分類, サンプル, and what the kind has (as the dialog's page).
        {
            const [n, sn] = numberCodeAt(sel.ar, sel.ac);
            const now = localCode(/^\[\$-F[48]00\]/i.test(n || "") ? n : sn || n || "General");
            numberList = numberSection(kit, section("number", T("表示形式", "Number")), {
                now,
                cell: cellOf(sel.ar, sel.ac) || {},
                at: `${view.sheet.name}!${sel.ar}:${sel.ac}`,
                put: (code) => set({ numberFormat: code }),
                redraw: renderPane,
            });
        }

        // 文字: フォント (フォント名, スタイル, サイズ, 下線, 色, 標準フォント), 文字飾り, and
        // プレビュー of them over the fill (set below, with 塗りつぶし).
        const preview = el("div", "ppreview");
        {
            const book = bookFont(view.sheet);
            const name = fm.font || book.name;
            const size = fm.size || book.size;
            const sec = section("font", T("フォント", "Font"));
            const row = line(sec, T("フォント名", "Font"));
            const combo = row.appendChild(el("span", "pcombo"));
            const input = combo.appendChild(el("input"));
            input.type = "text";
            input.value = name;
            input.dataset.field = "fontName";
            input.spellcheck = false;
            input.autocomplete = "off";
            const take = (v) => {
                v = v.trim();
                if (v && v !== name) set({ fontName: v });
            };
            input.addEventListener("change", () => take(input.value));
            input.addEventListener("keydown", (e) => {
                if (e.key === "Enter") {
                    e.preventDefault();
                    e.stopPropagation();
                    input.blur();
                    focusGrid();
                } else if (e.key === "Escape") {
                    e.preventDefault();
                    input.value = name;
                    focusGrid();
                }
            });
            const drop = combo.appendChild(el("button", "pdrop"));
            drop.appendChild(el("span", "chev"));
            drop.type = "button";
            drop.title = T("フォントの一覧", "List of fonts");
            drop.addEventListener("click", () => openFontList(combo, take, name));
            const style = fm.b && fm.i ? "boldItalic" : fm.b ? "bold" : fm.i ? "italic" : "normal";
            selectRow(sec, T("スタイル", "Style"), [["normal", T("標準", "Regular")], ["italic", T("斜体", "Italic")], ["bold", T("太字", "Bold")], ["boldItalic", T("太字 斜体", "Bold Italic")]], style, "fontStyle", (v) => set({ bold: v.startsWith("bold"), italic: /italic/i.test(v) }));
            spin(sec, T("サイズ", "Size"), "fontSize", size, (n) => set({ fontSize: n }), { name: "pt", step: 1, min: 1, max: 409 });
            selectRow(sec, T("下線", "Underline"), UNDERLINES, fm.u || "none", "underline", (v) => set({ underline: v }));
            colorRow(sec, T("色", "Color"), fm.color || null, T("自動", "Automatic"), (c) => set({ color: c }), "fontColor");
            const standard = name === book.name && size === book.size && !fm.b && !fm.i && !fm.u && !fm.st && !fm.va && !fm.color;
            const std = checkRow(sec, T("標準フォント", "Normal font"), standard, "standardFont", (on) => {
                if (on) set({ fontName: book.name, fontSize: book.size, bold: false, italic: false, underline: "none", strike: false, superscript: false, color: null });
                else std.checked = true;
            });
            const deco = section("font", T("文字飾り", "Effects"));
            checkRow(deco, T("取り消し線", "Strikethrough"), fm.st, "strike", (on) => set({ strike: on }));
            checkRow(deco, T("上付き", "Superscript"), fm.va === "superscript", "superscript", (on) => set({ superscript: on }));
            checkRow(deco, T("下付き", "Subscript"), fm.va === "subscript", "subscript", (on) => set({ subscript: on }));
            const text = preview.appendChild(el("span", null, name));
            Object.assign(text.style, {
                fontFamily: fontFamily(name),
                fontSize: `${Math.min(size, 26)}pt`,
                fontWeight: fm.b ? "bold" : "normal",
                fontStyle: fm.i ? "italic" : "normal",
                textDecoration: [fm.u ? "underline" : "", fm.st ? "line-through" : ""].join(" ").trim() || "none",
                textDecorationStyle: /double/i.test(fm.u || "") ? "double" : "solid",
                color: fm.color || "#000000",
                verticalAlign: fm.va === "superscript" ? "super" : fm.va === "subscript" ? "sub" : "baseline",
            });
            section("font", T("プレビュー", "Preview")).appendChild(preview);
        }

        // 文字 > 配置: 文字の配置, 文字の制御, 方向, 右から左
        {
            const sec = section("font", T("文字の配置", "Text alignment"));
            const h = fm.h || "general";
            selectRow(sec, T("横位置", "Horizontal"), H_ALIGNS, h, "hAlign", (v) => set({ align: v }), "pwide");
            // (An indent makes 標準 and 中央揃え 左揃え, as in Excel.)
            const indented = ["left", "right", "distributed"].includes(h);
            spin(sec, T("インデント", "Indent"), "indent", fm.indent || 0, (n) => set(indented ? { indent: Math.round(n) } : { align: "left", indent: Math.round(n) }), { name: "", step: 1, max: 250 });
            selectRow(sec, T("縦位置", "Vertical"), V_ALIGNS, fm.v || "bottom", "vAlign", (v) => set({ valign: v === "center" ? "middle" : v }), "pwide");
            const ctl = section("font", T("文字の制御", "Text control"));
            checkRow(ctl, T("折り返して全体を表示する", "Wrap text"), fm.wrap, "wrap", (on) => set({ wrap: on }));
            checkRow(ctl, T("縮小して全体を表示する", "Shrink to fit"), fm.shrink, "shrink", (on) => set({ shrink: on })).disabled = !!fm.wrap;
            const merged = mergedIn(sel);
            const m = checkRow(ctl, T("セルを結合する", "Merge cells"), merged, "merge", (on) => merge(on ? "merge" : "unmerge"));
            m.disabled = sel.kind === "all" || areas.length > 0 || (!merged && single(sel));
            const dir = section("font", T("方向", "Orientation"));
            const rot = fm.rot || 0;
            const vertical = rot === 255;
            checkRow(dir, T("縦書き", "Vertical text"), vertical, "vertical", (on) => set({ orientation: on ? "vertical" : 0 }));
            const angle = spin(dir, T("角度", "Angle"), "orientation", vertical ? 0 : rot <= 90 ? rot : 90 - rot, (d) => set({ orientation: Math.round(d) }), { name: "°", step: 1, min: -90, max: 90 });
            angle.input.disabled = vertical;
            const rtl = section("font", T("右から左", "Right-to-left"));
            selectRow(rtl, T("文字の方向", "Text direction"), [["context", T("コンテキスト", "Context")], ["ltr", T("左から右", "Left-to-Right")], ["rtl", T("右から左", "Right-to-left")]], ["context", "ltr", "rtl"][fm.ro || 0] || "context", "readingOrder", (v) => set({ readingOrder: v }), "pwide");
        }

        // 塗りつぶしと罫線 > 塗りつぶし: 背景色, パターンの色, パターンの種類 (shown in 文字's
        // プレビュー too)
        {
            const fill = fm.fill || null;
            const pattern = fill ? fill.pattern : "none";
            const plain = pattern === "none" || pattern === "solid";
            const bg = !fill ? null : pattern === "solid" ? fill.fg : fill.bg;
            const fg = plain ? (saved.patternColor ?? null) : fill.fg;
            const put = (p, color, background) => set({ pattern: { pattern: p, color, background } });
            const sec = section("fill", T("塗りつぶし", "Fill"));
            colorRow(sec, T("背景色", "Background Color"), bg, T("色なし", "No Color"), (c) => (plain ? put(c ? "solid" : "none", c, null) : put(pattern, fg, c)), "fillColor");
            colorRow(sec, T("パターンの色", "Pattern Color"), fg, T("自動", "Automatic"), (c) => {
                if (!plain) return put(pattern, c, bg);
                // (No pattern yet: the one chosen next is drawn in it.)
                remember({ patternColor: c });
                renderPane("patternColor");
            }, "patternColor");
            const row = line(sec, T("パターンの種類", "Pattern Style"));
            const kind = row.appendChild(el("button", "pcolor"));
            kind.type = "button";
            kind.dataset.field = "pattern";
            const name = plain ? T("なし", "None") : (FILL_PATTERNS.find((p) => p[0] === pattern) || [, pattern])[1];
            kind.title = T(`パターンの種類（${name}）`, `Pattern Style (${name})`);
            const sw = kind.appendChild(el("span", "sw ptile"));
            if (plain) {
                sw.classList.add("none");
                kind.appendChild(el("span", "pctext", T("なし", "None")));
            } else sw.style.cssText = fillCss(pattern, fg, bg);
            kind.appendChild(el("span", "pdrop chev"));
            kind.addEventListener("click", () => {
                const pop = openPop(kind, "patterns");
                const tiles = pop.appendChild(el("div", "swatches"));
                for (const [key, label] of FILL_PATTERNS) {
                    const b = tiles.appendChild(el("button", "swatch"));
                    b.type = "button";
                    b.title = label;
                    b.dataset.pattern = key;
                    b.style.cssText = key === "solid" ? "background:#FFFFFF" : fillCss(key, "#000000", "#FFFFFF");
                    b.classList.toggle("on", key === pattern || (key === "solid" && plain));
                    b.addEventListener("click", () => {
                        closeMenu();
                        focusGrid();
                        if (key === "solid") put(bg ? "solid" : "none", bg, null);
                        else put(key, fg, bg);
                    });
                }
            });
            preview.style.cssText = fillCss(pattern, pattern === "solid" ? bg : fg, bg);
        }

        // 罫線: one section, as each effect of 図形の書式設定 is: the line and its color (what the
        // borders are drawn with), then where they are drawn: by a preset, by the buttons around
        // the picture of the cells, or by the picture itself clicked.
        {
            const sides = bordersOf(sel);
            const many = { v: !single(sel) && sel.c2 > sel.c1, h: !single(sel) && sel.r2 > sel.r1 };
            const box = section("fill", T("罫線", "Border"));
            const row = line(box, T("スタイル", "Style"));
            const pick = row.appendChild(el("button", "pcolor pline"));
            pick.type = "button";
            pick.dataset.field = "borderLine";
            pick.title = T(`線のスタイル（${(BORDER_LINES.find((l) => l[0] === borderPen.line) || BORDER_LINES[0])[1]}）`, `Line style (${(BORDER_LINES.find((l) => l[0] === borderPen.line) || BORDER_LINES[0])[1]})`);
            pick.appendChild(el("span", "sample")).innerHTML = lineSample(borderPen.line, 56);
            pick.appendChild(el("span", "pdrop chev"));
            pick.addEventListener("click", () => {
                const pop = openPop(pick, "linestyles");
                for (const [key, label] of BORDER_LINES) {
                    const b = popItem(pop, "", () => {
                        setPen({ line: key });
                        renderPane("borderLine");
                    });
                    b.title = label;
                    b.classList.toggle("on", borderPen.line === key);
                    b.querySelector("span").innerHTML = lineSample(key, 96);
                }
            });
            colorRow(box, T("色", "Color"), borderPen.color, T("自動", "Automatic"), (c) => {
                setPen({ color: c });
                renderPane("borderColor");
            }, "borderColor");
            const pen = () => ({ line: borderPen.line, color: borderPen.color });
            const presets = box.appendChild(el("div", "prow pborderpresets"));
            presets.appendChild(el("span", "plabel", T("プリセット", "Presets")));
            const preset = (label, icon, change, off) => {
                const b = presets.appendChild(el("button", "pside"));
                b.type = "button";
                b.title = label;
                b.setAttribute("aria-label", label);
                b.appendChild(borderIcon(icon));
                b.disabled = !!off;
                b.addEventListener("click", () => set({ borders: change() }));
            };
            preset(T("なし", "None"), {}, () => ({ left: null, top: null, right: null, bottom: null, insideV: null, insideH: null, diagDown: null, diagUp: null }));
            preset(T("外枠", "Outline"), { t: "s", b: "s", l: "s", r: "s" }, () => ({ left: pen(), top: pen(), right: pen(), bottom: pen() }));
            preset(T("内側", "Inside"), { h: "s", v: "s" }, () => Object.assign(many.v ? { insideV: pen() } : {}, many.h ? { insideH: pen() } : {}), !many.v && !many.h);

            const grid = box.appendChild(el("div", "pborders"));
            // A side clicked: drawn with the pen, or taken away when it is drawn so already.
            const toggle = (k) => {
                const now = sides[k];
                const same = now && now.s === borderPen.line && (now.c || "").toUpperCase() === (borderPen.color || "").toUpperCase();
                set({ borders: { [k]: same ? null : pen() } });
            };
            const ICONS = {
                top: { t: "s" },
                insideH: { h: "s" },
                bottom: { b: "s" },
                diagUp: { du: "s" },
                left: { l: "s" },
                insideV: { v: "s" },
                right: { r: "s" },
                diagDown: { dd: "s" },
            };
            const NAMES = { top: T("上罫線", "Top border"), insideH: T("内側横罫線", "Inside horizontal border"), bottom: T("下罫線", "Bottom border"), diagUp: T("斜め罫線（／）", "Diagonal border (/)"), left: T("左罫線", "Left border"), insideV: T("内側縦罫線", "Inside vertical border"), right: T("右罫線", "Right border"), diagDown: T("斜め罫線（＼）", "Diagonal border (\\)") };
            const sideButton = (into, k) => {
                const b = into.appendChild(el("button", "pside"));
                b.type = "button";
                b.title = NAMES[k];
                b.setAttribute("aria-label", NAMES[k]);
                b.setAttribute("aria-pressed", String(!!sides[k]));
                b.dataset.side = k;
                b.classList.toggle("on", !!sides[k]);
                b.appendChild(borderIcon(ICONS[k]));
                b.disabled = (k === "insideV" && !many.v) || (k === "insideH" && !many.h);
                b.addEventListener("click", () => toggle(k));
            };
            const left = grid.appendChild(el("div", "pbcol"));
            for (const k of ["top", "insideH", "bottom"]) sideButton(left, k);
            // The picture: a square of the cells (two when the range has more) and their sides.
            const [W, H, M] = [128, 128, 12];
            const [x1, y1, x2, y2] = [M, M, W - M, H - M];
            const [xm, ym] = [(x1 + x2) / 2, (y1 + y2) / 2];
            const stroke = (side, x, y, X, Y) => {
                const b = sides[side];
                if (!b) return "";
                const [w, dash, double] = (BORDER_LINES.find((l) => l[0] === b.s) || BORDER_LINES[0])[2];
                const c = b.c || "#000000";
                if (double) {
                    const [dx, dy] = y === Y ? [0, 1.5] : x === X ? [1.5, 0] : [1.1, -1.1];
                    return `<path d="M${x - dx} ${y - dy}L${X - dx} ${Y - dy}M${x + dx} ${y + dy}L${X + dx} ${Y + dy}" stroke="${c}" stroke-width="1"/>`;
                }
                return `<path d="M${x} ${y}L${X} ${Y}" stroke="${c}" stroke-width="${w}"${dash ? ` stroke-dasharray="${dash}"` : ""}/>`;
            };
            const xs = many.v ? [[x1, xm], [xm, x2]] : [[x1, x2]];
            const ys = many.h ? [[y1, ym], [ym, y2]] : [[y1, y2]];
            let svg = "";
            // The corners and the middles, as Excel marks them.
            for (const [x, y] of [[x1, y1], [x2, y1], [x1, y2], [x2, y2]].concat(many.v ? [[xm, y1], [xm, y2]] : [], many.h ? [[x1, ym], [x2, ym]] : [])) {
                svg += `<path d="M${x - 6} ${y}h-4M${x + 6} ${y}h4M${x} ${y - 6}v-4M${x} ${y + 6}v4" stroke="#9a9a9a" stroke-width="1"/>`;
            }
            for (const [a, b] of xs)
                for (const [c, d] of ys) {
                    svg += stroke("diagDown", a, c, b, d);
                    svg += stroke("diagUp", a, d, b, c);
                }
            svg += stroke("top", x1, y1, x2, y1) + stroke("bottom", x1, y2, x2, y2) + stroke("left", x1, y1, x1, y2) + stroke("right", x2, y1, x2, y2);
            if (many.v) svg += stroke("insideV", xm, y1, xm, y2);
            if (many.h) svg += stroke("insideH", x1, ym, x2, ym);
            const pic = grid.appendChild(el("div", "pbpic"));
            pic.title = T("クリックすると、その罫線を引きます（引いてある罫線は消します）", "Click to draw that border (a border already drawn is removed)");
            pic.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" fill="none" aria-hidden="true">${svg}</svg>`;
            pic.addEventListener("click", (e) => {
                const r = pic.firstChild.getBoundingClientRect();
                const [x, y] = [((e.clientX - r.left) * W) / r.width, ((e.clientY - r.top) * H) / r.height];
                // The nearest line (within 8 px): a side, a line between the cells, a diagonal.
                const near = [
                    ["top", Math.abs(y - y1)],
                    ["bottom", Math.abs(y - y2)],
                    ["left", Math.abs(x - x1)],
                    ["right", Math.abs(x - x2)],
                ];
                if (many.v) near.push(["insideV", Math.abs(x - xm)]);
                if (many.h) near.push(["insideH", Math.abs(y - ym)]);
                const cw = (x2 - x1) / xs.length;
                const ch = (y2 - y1) / ys.length;
                const [u, v] = [(((x - x1) % cw) + cw) % cw, (((y - y1) % ch) + ch) % ch];
                const k = Math.hypot(cw, ch);
                near.push(["diagDown", Math.abs(u * ch - v * cw) / k], ["diagUp", Math.abs(u * ch + v * cw - cw * ch) / k]);
                near.sort((a, b) => a[1] - b[1]);
                if (near[0][1] <= 8) toggle(near[0][0]);
            });
            // ／ in the corner under the buttons of the rows, ＼ at the end of those of the columns.
            sideButton(grid.appendChild(el("div", "pbcorner")), "diagUp");
            const bottom = grid.appendChild(el("div", "pbrow"));
            for (const k of ["left", "insideV", "right", "diagDown"]) sideButton(bottom, k);
            box.appendChild(el("div", "pnote", T("選んだスタイルと色で、プリセットや周りのボタン、図のクリックで罫線を引きます（同じ罫線をもう一度クリックすると消えます）。", "Draw borders with the style and color chosen by clicking a preset, the buttons around, or the diagram (click the same border again to remove it).")));
        }

        // プロパティ > 保護: ロック, 表示しない (what they do on a protected sheet)
        {
            const sec = section("props", T("保護", "Protection"));
            checkRow(sec, T("ロック", "Locked"), !fm.unlocked, "locked", (on) => set({ locked: on }));
            checkRow(sec, T("表示しない", "Hidden"), fm.hidden, "hidden", (on) => set({ hidden: on }));
            sec.appendChild(el("div", "pnote", T("ワークシートを保護しなければ、セルをロックしたり数式を表示しないようにした効果はありません（［校閲］タブの［シートの保護］で保護します）。", "Locking cells or hiding formulas has no effect until you protect the worksheet (Review tab, Protect Sheet).")));
        }

        // プロパティ > 条件付き書式: the rules on the cells selected, in their order of priority
        // (one clicked: chosen in "条件付き書式ルールの管理").
        {
            const sec = section("props", T("条件付き書式", "Conditional Formatting"));
            const rules = view.sheet.condRules || [];
            const on = rules.map((r, i) => i).filter((i) => touchesSelection(condAreas(rules[i].range)));
            const list = sec.appendChild(el("div", "plist"));
            for (const i of on) {
                const r = rules[i];
                const what = condText(r);
                const where = String(r.range).split(/\s+/).filter(Boolean).join(",");
                const b = list.appendChild(el("button", "pitem pcond"));
                b.type = "button";
                b.dataset.rule = String(i);
                b.title = T(`${what}\n適用先: ${where}${r.stop ? "\n条件を満たす場合は停止" : ""}`, `${what}\nApplies to: ${where}${r.stop ? "\nStop If True" : ""}`);
                const top = b.appendChild(el("span", "pctop"));
                top.appendChild(condSample(r));
                top.appendChild(el("span", "pcwhat", what));
                b.appendChild(el("span", "pcwhere", T(`適用先: ${where}`, `Applies to: ${where}`)));
                b.addEventListener("click", () => {
                    const state = condManageState();
                    state.chosen = i;
                    manageCond(state);
                });
            }
            if (!on.length) list.appendChild(el("div", "pnone", T("選択範囲に条件付き書式はありません。", "The selection has no conditional formats.")));
            const btns = sec.appendChild(el("div", "pbtns"));
            const manage = btns.appendChild(el("button", null, T("ルールの管理…", "Manage Rules…")));
            manage.type = "button";
            manage.dataset.field = "condManage";
            manage.addEventListener("click", () => manageCond());
        }

        // プロパティ > 名前の定義: the names that refer to the cells selected (one clicked: what it
        // refers to selected).
        {
            const sec = section("props", T("名前の定義", "Define Name"));
            const named = (data.names || []).map((n) => ({ n, areas: nameAreas(n) })).filter((x) => touchesSelection(x.areas));
            const list = sec.appendChild(el("div", "plist"));
            for (const { n, areas: at } of named) {
                const scope = n.sheet || T("ブック", "Workbook");
                const b = list.appendChild(el("button", "pitem pdefname"));
                b.type = "button";
                b.dataset.name = n.name;
                b.title = T(`${n.name}（範囲: ${scope}）\n参照範囲: =${n.ref}`, `${n.name} (scope: ${scope})\nRefers to: =${n.ref}`);
                const top = b.appendChild(el("span", "pctop"));
                top.appendChild(el("span", "pnname", n.name));
                top.appendChild(el("span", "pnscope", scope));
                b.appendChild(el("span", "pcwhere", `=${n.ref}`));
                b.addEventListener("click", () => {
                    selectAreas(at);
                    focusGrid();
                });
            }
            if (!named.length) list.appendChild(el("div", "pnone", T("選択範囲を参照する名前はありません。", "No names refer to the selection.")));
        }

        // (The pages that were 配置, 罫線 and 保護 are those that have them now.)
        const was = { align: "font", border: "fill", protect: "props" }[saved.cellPage];
        if (was) remember({ cellPage: was });
        kit.finish(CELL_PAGES, CELL_ICONS, "cellPage", focus);
        // (Once its page shows: a list hidden is not scrolled.)
        const top = saved.numberListTop;
        if (numberList && top && top.where === numberList.where) numberList.list.scrollTop = top.top;
    }

    // 挿入 > 画像: a picture from a file, at the active cell (shrunk to the window when larger).
    function askPicture() {
        if (!editable || busy || !view || !sel) return;
        if (entry) commit(null);
        const input = document.body.appendChild(el("input"));
        input.type = "file";
        input.accept = "image/png,image/jpeg,image/gif,image/bmp,.png,.jpg,.jpeg,.gif,.bmp";
        input.hidden = true;
        input.addEventListener("change", () => {
            const file = input.files && input.files[0];
            input.remove();
            if (file) putPicture(file);
        });
        input.click();
    }
    function putPicture(file) {
        if (!view || !sel) return;
        if (file.size > 64 * 1024 * 1024) {
            showError(T("画像が大きすぎます（64 MB まで）。", "The picture is too large (at most 64 MB)."));
            return;
        }
        const sheet = view.sheet.name;
        const at = { at: address(sel.ar, sel.ac) };
        const reader = new FileReader();
        reader.addEventListener("load", () => {
            const url = String(reader.result);
            const img = new Image();
            const post = (size) => {
                pickAfter(null);
                postEdit([{ op: "picture", sheet, ...at, ...size, data: url.slice(url.indexOf(",") + 1) }]);
            };
            img.addEventListener("load", () => {
                const g = $("grid");
                const z = Z();
                const [maxW, maxH] = [Math.max(100, g.clientWidth / z - 60), Math.max(100, g.clientHeight / z - 40)];
                const k = Math.min(1, maxW / img.naturalWidth, maxH / img.naturalHeight);
                post(k < 1 ? { width: Math.round(img.naturalWidth * k), height: Math.round(img.naturalHeight * k) } : {});
            });
            // (A format the page cannot show, BMP in some browsers: its own size.)
            img.addEventListener("error", () => post({}));
            img.src = url;
        });
        reader.readAsDataURL(file);
    }
    // The pictures of the clipboard (a screenshot, an image copied), when it has no text.
    function pastedPicture(e) {
        const d = e.clipboardData;
        if (!editable || !d || d.getData("text/plain")) return false;
        const file = Array.from(d.files || []).find((f) => /^image\/(png|jpeg|gif|bmp)$/.test(f.type));
        if (!file) return false;
        putPicture(file);
        return true;
    }

    // "記号と特殊文字": a symbol typed where the cell is being typed in (or after what the active
    // cell has). The dialog stays open, as Excel's.
    const SYMBOLS = [
        [T("記号", "Symbol"), "、。・：；？！゛゜´｀¨＾￣＿ヽヾゝゞ〃仝々〆〇ー―‐／＼～∥｜…‥‘’“”（）〔〕［］｛｝〈〉《》「」『』【】＋－±×÷＝≠＜＞≦≧∞∴♂♀°′″℃￥＄￠￡％＃＆＊＠§☆★○●◎◇◆□■△▲▽▼※〒→←↑↓〓"],
        [T("数学", "Math"), "∈∋⊆⊇⊂⊃∪∩∧∨￢⇒⇔∀∃∠⊥⌒∂∇≡≒≪≫√∽∝∵∫∬∑∮√⊿∟"],
        [T("ギリシャ", "Greek"), "ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρστυφχψω"],
        [T("単位", "Units"), "㍉㌔㌢㍍㌘㌧㌃㌶㍑㍗㌍㌦㌣㌫㍊㌻㎜㎝㎞㎎㎏㏄㎡㍻№㏍℡㊤㊥㊦㊧㊨㈱㈲㈹㍾㍽㍼"],
        [T("囲み数字", "Enclosed numbers"), "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅰⅱⅲⅳⅴⅵⅶⅷⅸⅹ"],
        [T("罫線", "Border"), "─│┌┐┘└├┬┤┴┼━┃┏┓┛┗┣┳┫┻╋┠┯┨┷┿┝┰┥┸╂"],
    ];
    let lastSymbols = Array.isArray(saved.symbols) ? saved.symbols : [];
    function typeSymbol(sym) {
        if (!entry && !beginEntry("edit", null, "cell")) return;
        const box = entry.where === "bar" ? bar : ed;
        const [a, b] = [box.selectionStart ?? box.value.length, box.selectionEnd ?? box.value.length];
        box.setRangeText(sym, a, b, "end");
        box.dispatchEvent(new Event("input"));
        lastSymbols = [sym].concat(lastSymbols.filter((s) => s !== sym)).slice(0, 16);
        remember({ symbols: lastSymbols });
    }
    function askSymbol() {
        if (!editable || busy || !sel || !view || sel.kind !== "cells") return;
        const form = openDialog(T("記号と特殊文字", "Symbols and Special Characters"), "symboldlg");
        const tabs = form.appendChild(el("div", "symtabs tablist"));
        const grid = form.appendChild(el("div", "symgrid"));
        const recent = form.appendChild(el("div", "symrecent"));
        const showRecent = () => {
            recent.textContent = "";
            recent.appendChild(el("span", "lbl", T("最近使用した記号:", "Recently used symbols:")));
            for (const s of lastSymbols) symbolButton(recent, s);
        };
        const symbolButton = (into, s) => {
            const b = into.appendChild(el("button", "sym", s));
            b.type = "button";
            b.title = `U+${s.codePointAt(0).toString(16).toUpperCase().padStart(4, "0")}`;
            b.addEventListener("click", () => {
                typeSymbol(s);
                showRecent();
            });
        };
        const show = (i) => {
            grid.textContent = "";
            [...tabs.children].forEach((t, j) => t.classList.toggle("on", i === j));
            for (const s of SYMBOLS[i][1]) symbolButton(grid, s);
        };
        SYMBOLS.forEach(([name], i) => {
            const t = tabs.appendChild(el("button", "symtab", name));
            t.type = "button";
            t.addEventListener("click", () => show(i));
        });
        show(0);
        showRecent();
        const buttons = form.appendChild(el("div", "buttons"));
        const close = buttons.appendChild(el("button", "ok", T("閉じる", "Close")));
        close.type = "submit";
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
        });
        close.focus();
    }

