    // ---- the menu of the cells and the headers

    let menu = null;
    function closeMenu() {
        if (menu) menu.remove();
        menu = null;
    }
    function openMenu(x, y, kind) {
        closeMenu();
        const items = [[T("コピー", "Copy"), () => menuCopy(false), "Ctrl+C"]];
        if (editable) {
            const header = kind === "rows" || kind === "cols";
            items.unshift([T("切り取り", "Cut"), () => menuCopy(true), "Ctrl+X"]);
            items.push([T("貼り付け", "Paste"), menuPaste, "Ctrl+V"]);
            if (clip && !clip.cut && clip.kind !== "all") {
                items.push([T("値の貼り付け", "Paste Values"), () => pasteSpecial({ paste: "values", operation: "none", skipBlanks: false, transpose: false }), ""]);
                items.push([T("形式を選択して貼り付け…", "Paste Special…"), askPasteSpecial, "Ctrl+Alt+V"]);
            }
            if (kind !== "all") {
                items.push(null);
                items.push([header ? T("挿入", "Insert") : T("挿入…", "Insert…"), () => insertOrDelete(true), "Ctrl++"]);
                items.push([header ? T("削除", "Delete") : T("削除…", "Delete…"), () => insertOrDelete(false), "Ctrl+-"]);
            }
            items.push([T("数式と値のクリア", "Clear Contents"), clearSel, "Delete"]);
            items.push([T("書式のクリア", "Clear Formats"), clearFormats, ""]);
            items.push([T("セルの書式設定…", "Format Cells…"), () => openCellPane(), "Ctrl+1"]);
            const pivot = kind === "cells" && pivotAt(sel.ar, sel.ac);
            if (pivot) {
                items.push(null);
                items.push([T("更新", "Refresh"), () => postEdit([{ op: "pivotRefresh", sheet: view.sheet.name, table: pivot.name }]), "Alt+F5"]);
                items.push([T("フィールド リストを表示する", "Show Field List"), () => openPane("pivot"), ""]);
                items.push([T("ピボットテーブルの削除", "Delete PivotTable"), () => postEdit([{ op: "pivotDelete", sheet: view.sheet.name, table: pivot.name }]), ""]);
            }
            if (kind === "cells") {
                items.push(null);
                const note = noteAt(sel.ar, sel.ac);
                const thread = threadAt(sel.ar, sel.ac);
                if (!note) items.push([thread ? T("コメントに返信", "Reply to Comment") : T("新しいコメント", "New Comment"), askComment, "Ctrl+Shift+F2"]);
                if (threadsIn()) items.push([T("コメントの削除", "Delete Comment"), removeComments, ""]);
                if (!thread) items.push([note ? T("メモの編集", "Edit Note") : T("新しいメモ", "New Note"), askNote, "Shift+F2"]);
                if (notesIn()) items.push([T("メモの削除", "Delete Note"), removeNote, ""]);
                items.push([linkAt(sel.ar, sel.ac) ? T("リンクの編集", "Edit Link") : T("リンク", "Link"), askLink, "Ctrl+K"]);
                if (linksIn()) items.push([T("リンクの削除", "Remove Link"), removeLinks, ""]);
                items.push(null);
                if (mergedIn(sel)) items.push([T("結合の解除", "Unmerge Cells"), () => merge("unmerge"), ""]);
                if (!single(sel)) items.push([T("セルの結合", "Merge Cells"), () => merge("merge"), ""]);
                items.push([T("昇順で並べ替え", "Sort Ascending"), () => sortBy(false), ""]);
                items.push([T("降順で並べ替え", "Sort Descending"), () => sortBy(true), ""]);
                items.push([T("選択したセルの色を上に表示", "Put Selected Cell Color On Top"), () => sortByLook("fill"), ""]);
                items.push([T("選択したセルのフォントの色を上に表示", "Put Selected Font Color On Top"), () => sortByLook("font"), ""]);
                items.push([T("選択したセルのアイコンを上に表示", "Put Selected Cell Icon On Top"), () => sortByLook("icon"), ""]);
                items.push([T("ユーザー設定の並べ替え…", "Custom Sort…"), askSort, ""]);
            } else {
                items.push(null);
                if (kind === "cols") items.push([T("列の幅…", "Column Width…"), () => askSize(true), ""]);
                if (kind === "rows") items.push([T("行の高さ…", "Row Height…"), () => askSize(false), ""]);
                if (kind !== "all") items.push([T("非表示", "Hide"), () => hide(true), ""]);
                items.push([T("再表示", "Unhide"), () => hide(false), ""]);
            }
        }
        showMenu(x, y, items);
    }
    // `items`: [label, act, key] or null (a line between them).
    function showMenu(x, y, items) {
        closeMenu();
        menu = document.body.appendChild(el("div", "menu"));
        menu.setAttribute("role", "menu");
        menu.dataset.vscodeContext = JSON.stringify({ preventDefaultContextMenuItems: true });
        for (const item of items) {
            if (!item) {
                menu.appendChild(el("hr"));
                continue;
            }
            const b = menu.appendChild(el("button"));
            b.type = "button";
            b.setAttribute("role", "menuitem");
            b.appendChild(el("span", null, item[0]));
            if (item[2]) b.appendChild(el("kbd", null, item[2]));
            // (A choice: `item[3]` true or false, checked or not.)
            if (item[3] !== undefined) {
                b.setAttribute("role", "menuitemradio");
                b.setAttribute("aria-checked", String(!!item[3]));
                b.classList.add("choice");
                b.classList.toggle("checked", !!item[3]);
            }
            b.disabled = busy && item[0] !== T("コピー", "Copy");
            b.addEventListener("click", () => {
                closeMenu();
                focusGrid();
                item[1]();
            });
        }
        menu.style.left = `${Math.max(0, Math.min(x, window.innerWidth - menu.offsetWidth - 4))}px`;
        menu.style.top = `${Math.max(0, Math.min(y, window.innerHeight - menu.offsetHeight - 4))}px`;
    }
    $("grid").dataset.vscodeContext = JSON.stringify({ preventDefaultContextMenuItems: true });
    $("grid").addEventListener("contextmenu", (e) => {
        const hit = hitOf(e.target);
        if (!hit || e.target === ed) return;
        e.preventDefault();
        e.stopPropagation();
        // Run mode: `BeforeRightClick` first; the menu opens unless a handler cancels.
        if (runMode && view && sel) {
            const [x, y, kind] = [e.clientX, e.clientY, sel.kind];
            postRun({ op: "rightClick", sheet: view.sheet.name, range: allAreas().map(rangeText).join(",") }, (m) => {
                if (!m.cancel) openMenu(x, y, kind);
            });
            return;
        }
        openMenu(e.clientX, e.clientY, sel ? sel.kind : hit.kind);
    });
    document.addEventListener("mousedown", (e) => {
        if (menu && !menu.contains(e.target)) closeMenu();
    });
    window.addEventListener("blur", closeMenu);

    // ---- the events of the objects: their handlers in the sheet's file, written by the editor
    // An ActiveX control's events are `@on("CommandButton1.Click")` functions of the sheet's
    // file; a shape or a form control runs the macro assigned to it (`OnAction`): the one the
    // compiler generates for its `@on("ボタン 1.Click")` functions, or another one. The editor says
    // whether the workbook shown is the project's (`events`), whose sheets have files.

    let events = false;
    const hasEvents = (obj) => events && !!obj && (obj.activex !== undefined || !!obj.onAction);
    // The event a shape's or a form control's function (its OnAction) runs on: a click; a
    // change of the item selected (a list or combo box); of the value (a spin button, a scroll bar).
    function eventName(obj) {
        const t = obj && obj.form && obj.form.type;
        return t === "List" || t === "Drop" ? T("選択", "Select") : t === "Spin" || t === "Scroll" ? T("変更", "Change") : T("クリック", "Click");
    }
    function openEvent(obj, choose) {
        if (!hasEvents(obj) || busy || !view) return;
        closeMenu();
        vscode.postMessage({
            type: "event",
            sheet: view.sheet.name,
            codeName: view.sheet.codeName || "",
            object: obj.name || "",
            shape: obj.shapeId,
            activex: obj.activex,
            macro: obj.macro || "",
            eventName: eventName(obj),
            choose,
        });
    }
    function eventItems(obj) {
        if (!hasEvents(obj)) return [];
        if (obj.activex !== undefined) {
            return [
                [T("コードの表示", "View Code"), () => openEvent(obj, false), ""],
                [T("イベントの登録…", "Register Event…"), () => openEvent(obj, true), ""],
            ];
        }
        const ev = T(`${eventName(obj)}イベント`, `${eventName(obj)} event`);
        return obj.macro
            ? [
                  [T("コードの表示", "View Code"), () => openEvent(obj, false), ""],
                  [T(`${ev}の登録…`, `Register ${ev}…`), () => openEvent(obj, true), ""],
              ]
            : [
                  [T(`${ev}の登録`, `Register ${ev}`), () => openEvent(obj, false), ""],
                  [T(`${ev}に関数を登録…`, `Register a function for ${ev}…`), () => openEvent(obj, true), ""],
              ];
    }
    // The menu of an object: its text, deleting it, its events.
    function objectItems(obj) {
        const items = [];
        if (movable(obj)) {
            if (obj.text !== undefined) items.push([T("テキストの編集", "Edit Text"), () => editObjectText(obj), "F2"]);
            if (canEditPoints(obj)) items.push([T("頂点の編集", "Edit Points"), () => editPoints(obj), ""]);
            if (canCrop(obj)) items.push([T("トリミング", "Crop"), () => cropPicture(obj), ""]);
            items.push([isActiveX(obj) ? T("プロパティ", "Properties") : isControl(obj) ? T("コントロールの書式設定", "Format Control") : T("図形の書式設定", "Format Shape"), () => openPane("format"), ""]);
            items.push([T("削除", "Delete"), () => deleteObject(obj), "Delete"]);
            if (!isControl(obj)) {
                items.push(null);
                for (const [how, label] of ORDERS) items.push([label, () => (isSelected(obj) ? editSelected((o) => !isControl(o) && { order: how }) : objectEdit(obj, { order: how })), ""]);
            }
            if (canTurn(obj)) items.push([T("回転", "Rotation"), () => openPane("format", "rotation"), ""]);
        }
        const more = eventItems(obj);
        if (items.length && more.length) items.push(null);
        return items.concat(more);
    }
    // The button of the bar: the events of the object selected (a menu).
    // (Only where the objects have events: the project's workbook.)
    function refreshEventButton() {
        const b = $("event");
        if (!b) return;
        const on = hasEvents(selectedObj);
        b.disabled = !on;
        if (tools.macroGroup) tools.macroGroup.hidden = !events;
        if (tools.modeSwitch) tools.modeSwitch.hidden = !events;
    }
    function enableEvents() {
        events = true;
        refreshEventButton();
        renderPane();
    }

    // ---- the run mode: what is done on the sheet raises the events of the program
    // The switch at the right end of the ribbon's tabs (with the project's workbook): 編集 edits
    // the workbook file; 実行 runs the program on the stand-in for Excel, where what the user does
    // raises its events (spec §14.10.10): a sheet chosen (`Deactivate`, `Activate`), cells
    // selected (`SelectionChange`), typed into or cleared (`Change`), double-clicked and
    // right-clicked (`BeforeDoubleClick`, `BeforeRightClick`), an ActiveX control clicked
    // (`GotFocus`, `MouseDown`, `MouseUp`, `Click`, then `LostFocus`), a shape or a form control
    // clicked (its macro). The editor draws the page again when the program changed the workbook.

    let runMode = !!(data.run && editable);
    // The host takes every edit in run mode too (RAS on web, where the program runs on the
    // workbook as it is edited); otherwise only cells typed into and cleared (`runEdit`).
    let runEdits = false;
    /** The keys the program's `Application.OnKey` takes (named as `keyName` names them; RAS on web). */
    let onKeys = new Set();
    function runLocked() {
        return runMode && !runEdits;
    }
    // The object pressed (the mouse down on it), and the ActiveX control that has the focus.
    let runPress = null;
    // What waits for its answer: { id, after }.
    let runWait = null;
    let runIds = 0;
    let runTimer = 0;
    const RUN_ONLY = T("実行モードでは、セルへの入力と削除だけができます。ほかの編集は、リボンの右端のスイッチで「編集」モードに切り替えてから行ってください。", "In run mode you can only enter and delete cell values. For other edits, switch to edit mode with the switch at the right end of the ribbon.");
    function setRunMode(on, session) {
        runMode = on && editable;
        document.body.classList.toggle("run-mode", runMode);
        showMode();
        if (tools.modeSwitch) {
            for (const b of tools.modeSwitch.querySelectorAll("button")) {
                const pressed = (b.dataset.mode === "run") === runMode;
                b.classList.toggle("on", pressed);
                b.setAttribute("aria-pressed", String(pressed));
                // Where the program keeps running in both (RAS on web), the other is its design
                // mode, as Excel's: the objects are edited there, clicked in the run mode.
                if (!runEdits) continue;
                if (b.dataset.mode === "run") {
                    b.title = T("実行モード: セルの選択・入力、シートの切り替え、ボタン・コントロールのクリックでマクロのイベントを起こします。書式などの編集も、動いているブックにそのまま加わります", "Run mode: selecting and entering cells, switching sheets, and clicking buttons and controls raise the macros' events. Other edits, such as formats, are made on the running workbook too");
                } else {
                    b.title = T("デザイン モード: 図形・ボタン・コントロールを選択して動かせます。マクロは動いたままです", "Design mode: shapes, buttons and controls can be selected and moved. The macros keep running");
                    b.lastChild.textContent = T("デザイン", "Design");
                }
            }
        }
        if (!runMode) return;
        // A new run: what the program was told (the sheet, the selection, the focus) is told again.
        if (session !== undefined && saved.runSession !== session) remember({ runSession: session, runSheet: null, runSel: null, runFocus: null });
        // (No object stays selected: they are clicked now.)
        if (selectedObj) {
            clearSelection();
            if (sel) paint(false);
        }
        runSelectSoon();
    }
    function askMode(run) {
        if (run === runMode || busy || !events) return;
        if (entry) cancelEntry();
        closeMenu();
        setBusy(true);
        vscode.postMessage({ type: "mode", run });
    }
    // `after`: the page waits for the answer (busy), then calls it with it ({ cancel }).
    function postRun(m, after) {
        // What was selected is told first: `SelectionChange` comes before what is done there.
        // (Not before cells typed into: Enter moved the selection after them, and Excel raises
        // `Change` before that `SelectionChange`.)
        if (m.op !== "select" && m.op !== "activate" && m.op !== "enter") runSelectNow();
        const id = ++runIds;
        if (after) {
            runWait = { id, after };
            setBusy(true);
        }
        vscode.postMessage({ type: "run", id, ...m });
    }
    function runDone(m) {
        if (!runWait || runWait.id !== m.id) return;
        const after = runWait.after;
        runWait = null;
        setBusy(false);
        // (Not while a control is typed into.)
        if (!runAskBox) focusGrid();
        after(m);
    }
    // Cells typed into or cleared (one text for all the ranges); the other edits are refused.
    function runEdit(ops) {
        const cells = ops.filter((o) => o.op !== "validate");
        const text = (o) => (o.op === "clear" ? "" : o.text);
        if (!cells.length || !cells.every((o) => (o.op === "set" || o.op === "clear") && o.sheet === cells[0].sheet && text(o) === text(cells[0]))) {
            showError(RUN_ONLY);
            return false;
        }
        postRun({ op: "enter", sheet: cells[0].sheet, ranges: cells.map((o) => o.range), text: text(cells[0]) }, () => {});
        return true;
    }
    // The selection, told when it has settled (not while the mouse drags it).
    function runSelectSoon() {
        clearTimeout(runTimer);
        runTimer = setTimeout(runSelectNow, 150);
    }
    function runSelectNow() {
        clearTimeout(runTimer);
        if (!runMode || !view || !sel) return;
        if (drag) {
            runSelectSoon();
            return;
        }
        const sheet = view.sheet.name;
        const range = allAreas().map(rangeText).join(",");
        const active = address(sel.ar, sel.ac);
        const key = `${range}|${active}`;
        if (saved.runSheet !== sheet) {
            // Another sheet: `Activate` (its selection is the one it had: no `SelectionChange`).
            remember({ runSheet: sheet, runSel: key, runFocus: null });
            postRun({ op: "activate", sheet });
            return;
        }
        if (saved.runSel === key) return;
        remember({ runSel: key });
        runBlur();
        postRun({ op: "select", sheet, range, active });
    }
    // A sheet chosen here and not told to the program yet (`runSelectSoon` waits): it comes
    // before the one the program made active, told after it.
    function runUntold() {
        return runMode && !!view && saved.runSheet !== view.sheet.name;
    }
    // The sheet the program made active, shown (the page drawn again): the program has it and its
    // selection already, not told them again (an `Activate` that raises nothing, and the
    // `SelectionChange` of the next cell selected taken for it).
    function runFollow() {
        if (!runMode || !view || !sel) return;
        clearTimeout(runTimer);
        remember({ runSheet: view.sheet.name, runSel: `${allAreas().map(rangeText).join(",")}|${address(sel.ar, sel.ac)}`, runFocus: null });
    }
    // The ActiveX control that had the focus loses it.
    function runBlur(next) {
        const had = saved.runFocus;
        if (!had || had === next || !view) return;
        remember({ runFocus: next || null });
        postRun({ op: "control", sheet: view.sheet.name, object: had, events: [{ event: "LostFocus" }] });
    }
    // What a click on a control changes, by where it is on it: the part of a spin button or a
    // scroll bar (`more` / `less`, `pageMore` / `pageLess`), the item of a list box.
    function runAction(obj, e) {
        const type = (obj.form && obj.form.type) || "";
        const r = obj.box.getBoundingClientRect();
        const horizontal = r.width > r.height;
        // (Along the axis, from where the value is least: left, or top.)
        const len = horizontal ? r.width : r.height;
        const at = horizontal ? e.clientX - r.left : e.clientY - r.top;
        if (type === "SpinButton" || type === "Spin") {
            // Up (top) and right are more.
            return { part: horizontal ? (at > len / 2 ? "more" : "less") : at < len / 2 ? "more" : "less" };
        }
        if (type === "ScrollBar" || type === "Scroll") {
            const arrow = Math.min(r.width, r.height);
            if (at < arrow) return { part: "less" };
            if (at > len - arrow) return { part: "more" };
            const f = obj.form;
            const span = (f.max || 0) - (f.min || 0);
            const thumb = arrow + (len - 2 * arrow) * (span ? ((f.val || 0) - (f.min || 0)) / span : 0);
            return { part: at < thumb ? "pageLess" : "pageMore" };
        }
        if (type === "ListBox" || type === "List") {
            const span = e.target.closest && e.target.closest(".ctl.list > span");
            if (span) return { index: [...span.parentNode.children].indexOf(span) };
        }
        return null;
    }
    // A text typed into a control, or an item chosen from its list, in a box under it.
    function runAsk(obj, opts, done) {
        closeRunAsk();
        const r = obj.box.getBoundingClientRect();
        const pop = (runAskBox = document.body.appendChild(el("div", "runask")));
        pop.style.left = `${Math.round(r.left)}px`;
        pop.style.top = `${Math.round(r.bottom + 1)}px`;
        pop.style.minWidth = `${Math.round(r.width)}px`;
        let input = null;
        if (opts.text) {
            input = pop.appendChild(el("input"));
            input.type = "text";
            input.value = obj.text || "";
            input.addEventListener("keydown", (e) => {
                e.stopPropagation();
                if (e.key === "Enter") {
                    closeRunAsk();
                    done({ text: input.value });
                } else if (e.key === "Escape") {
                    closeRunAsk();
                    focusGrid();
                }
            });
        }
        (opts.items || []).forEach((item, index) => {
            const b = pop.appendChild(el("button", item === obj.text ? "on" : null, item || " "));
            b.type = "button";
            b.addEventListener("mousedown", (e) => e.preventDefault());
            b.addEventListener("click", () => {
                closeRunAsk();
                done({ index });
            });
        });
        if (input) {
            input.focus();
            input.select();
        }
    }
    let runAskBox = null;
    function closeRunAsk() {
        if (runAskBox) runAskBox.remove();
        runAskBox = null;
    }
    document.addEventListener("mousedown", (e) => {
        if (runAskBox && !runAskBox.contains(e.target)) closeRunAsk();
    });
    // An object clicked: an ActiveX control's events (and what the click changes), a shape's or
    // a form control's macro (a form control changed first: a check box turned on, ...).
    function runClick(obj, e) {
        if (busy || !view) return;
        const sheet = view.sheet.name;
        const type = (obj.form && obj.form.type) || "";
        if (obj.activex !== undefined && obj.name) {
            // Where on it, in points (Excel's X, Y), and the keys held (Shift 1, Ctrl 2, Alt 4).
            const r = obj.box.getBoundingClientRect();
            const scale = obj.box.offsetWidth ? obj.box.offsetWidth / (r.width || 1) : 1;
            const x = Math.round((e.clientX - r.left) * scale * 0.75 * 100) / 100;
            const y = Math.round((e.clientY - r.top) * scale * 0.75 * 100) / 100;
            const shift = (e.shiftKey ? 1 : 0) | (e.ctrlKey ? 2 : 0) | (e.altKey ? 4 : 0);
            const list = [];
            if (saved.runFocus !== obj.name) {
                runBlur(obj.name);
                remember({ runFocus: obj.name });
                list.push({ event: "GotFocus" });
            }
            list.push({ event: "MouseDown", args: [1, shift, x, y] }, { event: "MouseUp", args: [1, shift, x, y] }, { event: "Click" });
            const post = (more) => postRun({ op: "control", sheet, object: obj.name, events: list, ...more }, () => {});
            // A text box is typed into, a combo box's item chosen (or its text typed).
            if (type === "TextBox" || type === "ComboBox") {
                post({ events: list.filter((x) => x.event !== "Click") });
                runAsk(obj, { text: true, items: type === "ComboBox" ? obj.form.list || [] : [] }, (answer) =>
                    postRun({ op: "control", sheet, object: obj.name, events: answer.index !== undefined ? [{ event: "Click" }] : [], action: answer.index !== undefined ? { index: answer.index } : null, text: answer.text }, () => {}),
                );
                return;
            }
            post({ action: runAction(obj, e) });
            return;
        }
        const form = ["CheckBox", "Radio", "List", "Drop", "Spin", "Scroll"].includes(type) && !(obj.form && obj.form.activex);
        if (!form && !obj.onAction && !obj.macro) return;
        runBlur();
        const post = (action) => postRun({ op: "macro", sheet, object: obj.name || "", macro: obj.macro || "", action }, () => {});
        if (type === "Drop") {
            runAsk(obj, { items: obj.form.list || [] }, (answer) => post(answer));
            return;
        }
        post(form ? runAction(obj, e) : null);
    }
    document.addEventListener("mouseup", () => {
        runPress = null;
    });
    if (editable) vscode.postMessage({ type: "ready" });

