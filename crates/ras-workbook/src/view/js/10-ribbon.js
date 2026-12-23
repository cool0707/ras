    // ---- 表示: the view of the sheet (標準 / 改ページ プレビュー), its gridlines and headings
    // and its zoom, saved with the workbook as Excel saves them. Where the workbook cannot be
    // edited (or in run mode), they change on the page only.

    const viewModes = saved.viewModes || {};
    const viewMode = (sheet) => viewModes[sheet.name] || sheet.view || "normal";
    function saveView(change) {
        if (!view) return;
        const sheet = view.sheet;
        if (editable && !runLocked() && !busy) {
            if (change.view) {
                // (The view chosen shows at the zoom the workbook keeps for it.)
                delete zooms[sheet.name];
                remember({ zooms });
            }
            postEdit([{ op: "view", sheet: sheet.name, ...change }]);
            return;
        }
        if (change.view) {
            viewModes[sheet.name] = change.view;
            delete zooms[sheet.name];
            remember({ viewModes, zooms });
            sheet.zoom = change.view === "pageBreakPreview" ? 60 : 100;
        }
        if (change.gridlines !== undefined) sheet.gridLines = change.gridlines;
        if (change.headings !== undefined) sheet.headings = change.headings;
        if (change.view || change.gridlines !== undefined || change.headings !== undefined) {
            const g = $("grid");
            const at = [g.scrollLeft, g.scrollTop];
            draw(sheet);
            scrollTo(at[0], at[1]);
        }
    }
    // The buttons of the view (the ribbon's, the status bar's) and the boxes of 表示.
    function showViewMode() {
        if (!view) return;
        const mode = viewMode(view.sheet);
        for (const b of document.querySelectorAll("[data-view]")) {
            b.classList.toggle("on", b.dataset.view === mode);
            b.setAttribute("aria-pressed", String(b.dataset.view === mode));
        }
        if (tools.showGrid) tools.showGrid.checked = view.sheet.gridLines !== false;
        if (tools.showHeadings) tools.showHeadings.checked = view.sheet.headings !== false;
        if (tools.protectSheet) {
            tools.protectSheet.classList.toggle("on", !!view.sheet.protection);
            tools.protectSheet.setAttribute("aria-pressed", String(!!view.sheet.protection));
        }
        showPageTools();
    }
    // 改ページ プレビュー: the cells outside the areas printed (td.pbout), which show their text
    // and borders on the gray without their fills and gridlines, as Excel's. `areas`: null when
    // the sheet is not shown so.
    function markOutside(v, areas) {
        const list = areas ? areas.map((a) => [a.r1, a.c1, a.r2, a.c2]) : null;
        const key = list ? JSON.stringify(list) : "";
        if ((v.pbKey || "") === key) return;
        v.pbKey = key;
        v.pbAreas = list;
        for (const td of v.wrap.querySelectorAll("tbody td")) td.classList.toggle("pbout", !!list && outsidePages(v, td.r, td.c));
    }
    function outsidePages(v, r, c) {
        return !v.pbAreas.some(([r1, c1, r2, c2]) => r >= r1 && r <= r2 && c >= c1 && c <= c2);
    }
    // 改ページ プレビュー: outside the pages gray; the pages framed in blue, the breaks Excel
    // works out dashed and those set by hand solid, "1 ページ" in the middle of each (numbered
    // down, then across, as the page order says).
    function placePages(v) {
        const layer = v.pages;
        if (!layer) return;
        layer.textContent = "";
        const on = viewMode(v.sheet) === "pageBreakPreview";
        v.wrap.classList.toggle("pbview", on);
        markOutside(v, on ? (v.sheet.pages || { areas: [] }).areas : null);
        if (!on || !v.nrows || !v.ncols) return;
        const [x0, y0] = [columnLeft(v, 0), rowTop(v, 0)];
        const [W, H] = [columnLeft(v, v.ncols) - x0, rowTop(v, v.nrows) - y0];
        const put = (cls, x, y, w, h) => {
            const d = layer.appendChild(el("div", cls));
            Object.assign(d.style, { left: `${x}px`, top: `${y}px`, width: `${w}px`, height: `${h}px` });
            return d;
        };
        const shade = put("pbshade", x0, y0, W, H);
        const p = v.sheet.pages || { areas: [], manualRows: [], manualCols: [] };
        // What is dragged (the breaks, the edges of the areas printed), over the lines.
        const grabs = [];
        const drags = editable && !runLocked();
        // (Fitted to a number of pages, Excel works the breaks out itself.)
        const [fitWide, fitTall] = p.fit || [0, 0];
        let holes = "";
        let n = 0;
        p.areas.forEach((a, index) => {
            const b = boxOf(a.r1, a.c1, a.r2, a.c2);
            if (!b) return;
            holes += ` M${b.x - x0} ${b.y - y0}h${b.w}v${b.h}h${-b.w}z`;
            for (const r of a.rows.filter((r) => r < v.nrows)) {
                put(`pbbreak h${p.manualRows.includes(r) ? " man" : ""}`, b.x, rowTop(v, r), b.w, 0);
                if (!fitTall) grabs.push(["pbgrab h", b.x, rowTop(v, r), b.w, 0, { kind: "break", columns: false, at: r, area: index }]);
            }
            for (const c of a.cols.filter((c) => c < v.ncols)) {
                put(`pbbreak v${p.manualCols.includes(c) ? " man" : ""}`, columnLeft(v, c), b.y, 0, b.h);
                if (!fitWide) grabs.push(["pbgrab v", columnLeft(v, c), b.y, 0, b.h, { kind: "break", columns: true, at: c, area: index }]);
            }
            for (const [cls, x, y, w, h, columns, end] of [["h", b.x, b.y, b.w, 0, false, false], ["h", b.x, b.y + b.h, b.w, 0, false, true], ["v", b.x, b.y, 0, b.h, true, false], ["v", b.x + b.w, b.y, 0, b.h, true, true]])
                grabs.push([`pbgrab edge ${cls}`, x, y, w, h, { kind: "edge", columns, end, area: index }]);
            // (Its corners: both edges there at once.)
            for (const [right, bottom] of [[false, false], [true, false], [false, true], [true, true]])
                grabs.push([`pbgrab corner ${bottom ? "s" : "n"}${right ? "e" : "w"}`, right ? b.x + b.w : b.x, bottom ? b.y + b.h : b.y, 0, 0, { kind: "corner", right, bottom, area: index }]);
            put("pbarea", b.x, b.y, b.w, b.h);
            const spans = (starts, last) => starts.map((x, i) => [x, (i + 1 < starts.length ? starts[i + 1] : last + 1) - 1]);
            const rows = spans([a.r1, ...a.rows], a.r2);
            const cols = spans([a.c1, ...a.cols], a.c2);
            const order = p.across ? rows.flatMap((r) => cols.map((c) => [r, c])) : cols.flatMap((c) => rows.map((r) => [r, c]));
            for (const [[r1, r2], [c1, c2]] of order) {
                n++;
                const pb = boxOf(r1, c1, r2, c2);
                if (pb) put("pblabel", pb.x, pb.y, pb.w, pb.h).textContent = T(`${n} ページ`, `Page ${n}`);
            }
        });
        shade.style.clipPath = `path(evenodd, "M0 0H${W}V${H}H0Z${holes}")`;
        if (drags)
            for (const [cls, x, y, w, h, what] of grabs) {
                const g = put(cls, x, y, w, h);
                g.title = what.kind !== "break" ? T("ドラッグして印刷範囲を変更", "Drag to change the print area") : T("ドラッグして改ページを移動（範囲の外へドラッグすると解除）", "Drag to move the page break (off the area to remove it)");
                g.addEventListener("mousedown", (e) => (what.kind === "corner" ? dragPageCorner : dragPageLine)(e, v, p, what));
            }
    }
    // 改ページ プレビュー: a break, or an edge of an area printed, dragged to another row or
    // column, as in Excel. A break moved becomes one set by hand (those it passes go); moved
    // down or right past what a page holds, the sheet is printed smaller; dragged off the area,
    // it goes. An edge dragged changes the print area.
    function dragPageLine(e, v, p, what) {
        if (e.button !== 0 || busy) return;
        e.preventDefault();
        e.stopPropagation();
        if (entry) commit(null);
        if (entry) return;
        const a = p.areas[what.area];
        const sheet = v.sheet;
        const columns = what.columns;
        // Where each row (column) starts, from the first one drawn to after the last.
        const count = columns ? v.ncols : v.nrows;
        const starts = [columns ? columnLeft(v, 0) : rowTop(v, 0)];
        for (let i = 0; i < count; i++) starts.push(starts[i] + Math.max(0, (columns ? width : height)(sheet, i)));
        // A break stays in its area (one line past it: off); an edge goes anywhere on the sheet.
        const [first, last] = columns ? [a.c1, a.c2] : [a.r1, a.r2];
        const [lo, hi] = what.kind === "break" ? [first, Math.min(count, last + 1)] : [0, count];
        const box = boxOf(a.r1, a.c1, a.r2, a.c2);
        const guide = v.pages.appendChild(el("div", `pbguide ${columns ? "v" : "h"}`));
        const from = what.kind === "break" ? what.at : what.end ? last + 1 : first;
        let at = from;
        const show = () => {
            const [x0, y0] = [columnLeft(v, 0), rowTop(v, 0)];
            const whole = what.kind === "edge";
            if (columns) Object.assign(guide.style, { left: `${starts[at]}px`, top: `${whole ? y0 : box.y}px`, width: "0", height: `${whole ? rowTop(v, v.nrows) - y0 : box.h}px` });
            else Object.assign(guide.style, { top: `${starts[at]}px`, left: `${whole ? x0 : box.x}px`, height: "0", width: `${whole ? columnLeft(v, v.ncols) - x0 : box.w}px` });
        };
        const move = (ev) => {
            const r = v.wrap.getBoundingClientRect();
            const k = v.wrap.offsetWidth ? r.width / v.wrap.offsetWidth : 1;
            const pos = columns ? (ev.clientX - r.left) / k : (ev.clientY - r.top) / k;
            // The line nearest the mouse.
            let best = lo;
            for (let i = lo; i <= hi; i++) if (Math.abs(starts[i] - pos) < Math.abs(starts[best] - pos)) best = i;
            at = best;
            show();
        };
        const stop = (ev, cancel) => {
            document.removeEventListener("mousemove", move);
            document.removeEventListener("mouseup", up);
            document.removeEventListener("keydown", key, true);
            document.body.classList.remove("pbdragging", "v", "h");
            guide.remove();
            if (cancel || at === from) return;
            const cellOf = (i) => (columns ? address(a.r1, i) : address(i, a.c1));
            if (what.kind === "break") {
                const op = { op: "pageBreak", sheet: sheet.name, move: columns ? "column" : "row", from: cellOf(from) };
                // (Past the last line of the area: off it. At its first: the break goes too.)
                if (at > last) op.off = true;
                else op.to = cellOf(at);
                postEdit([op]);
                return;
            }
            // An edge: the area from the line it was dragged to (not past its other edge).
            const now = { r1: a.r1, c1: a.c1, r2: a.r2, c2: a.c2 };
            if (columns && what.end) now.c2 = Math.max(a.c1, at - 1);
            else if (columns) now.c1 = Math.min(a.c2, at);
            else if (what.end) now.r2 = Math.max(a.r1, at - 1);
            else now.r1 = Math.min(a.r2, at);
            const text = (x) => `${address(x.r1, x.c1)}:${address(x.r2, x.c2)}`;
            postEdit([{ op: "printArea", sheet: sheet.name, range: p.areas.map((x, i) => text(i === what.area ? now : x)).join(" ") }]);
        };
        const up = (ev) => stop(ev, false);
        const key = (ev) => {
            if (ev.key !== "Escape") return;
            ev.preventDefault();
            ev.stopPropagation();
            stop(ev, true);
        };
        document.addEventListener("mousemove", move);
        document.addEventListener("mouseup", up);
        document.addEventListener("keydown", key, true);
        document.body.classList.add("pbdragging", columns ? "v" : "h");
        show();
    }

    // 改ページ プレビュー: a corner of an area printed dragged, as in Excel: the two edges that
    // meet there go to the row and column it is dragged to (not past the other edges).
    function dragPageCorner(e, v, p, what) {
        if (e.button !== 0 || busy) return;
        e.preventDefault();
        e.stopPropagation();
        if (entry) commit(null);
        if (entry) return;
        const a = p.areas[what.area];
        const sheet = v.sheet;
        // Where each column and row starts, from the first one drawn to after the last.
        const starts = (columns) => {
            const count = columns ? v.ncols : v.nrows;
            const out = [columns ? columnLeft(v, 0) : rowTop(v, 0)];
            for (let i = 0; i < count; i++) out.push(out[i] + Math.max(0, (columns ? width : height)(sheet, i)));
            return out;
        };
        const [xs, ys] = [starts(true), starts(false)];
        const nearest = (list, pos) => {
            let best = 0;
            for (let i = 1; i < list.length; i++) if (Math.abs(list[i] - pos) < Math.abs(list[best] - pos)) best = i;
            return best;
        };
        // The area as it is with the corner at the line `col`, `row` (the line after the last
        // column, row of the area when it is the right, bottom corner).
        const areaAt = (col, row) => ({
            c1: what.right ? a.c1 : Math.min(a.c2, col),
            c2: what.right ? Math.max(a.c1, col - 1) : a.c2,
            r1: what.bottom ? a.r1 : Math.min(a.r2, row),
            r2: what.bottom ? Math.max(a.r1, row - 1) : a.r2,
        });
        const from = [what.right ? a.c2 + 1 : a.c1, what.bottom ? a.r2 + 1 : a.r1];
        let [col, row] = from;
        const guide = v.pages.appendChild(el("div", "pbguide box"));
        const show = () => {
            const n = areaAt(col, row);
            Object.assign(guide.style, { left: `${xs[n.c1]}px`, top: `${ys[n.r1]}px`, width: `${xs[n.c2 + 1] - xs[n.c1]}px`, height: `${ys[n.r2 + 1] - ys[n.r1]}px` });
        };
        const move = (ev) => {
            const r = v.wrap.getBoundingClientRect();
            const k = v.wrap.offsetWidth ? r.width / v.wrap.offsetWidth : 1;
            col = nearest(xs, (ev.clientX - r.left) / k);
            row = nearest(ys, (ev.clientY - r.top) / k);
            show();
        };
        const cursor = what.right === what.bottom ? "nwse" : "nesw";
        const stop = (ev, cancel) => {
            document.removeEventListener("mousemove", move);
            document.removeEventListener("mouseup", up);
            document.removeEventListener("keydown", key, true);
            document.body.classList.remove("pbdragging", cursor);
            guide.remove();
            if (cancel || (col === from[0] && row === from[1])) return;
            const now = areaAt(col, row);
            const text = (x) => `${address(x.r1, x.c1)}:${address(x.r2, x.c2)}`;
            postEdit([{ op: "printArea", sheet: sheet.name, range: p.areas.map((x, i) => text(i === what.area ? now : x)).join(" ") }]);
        };
        const up = (ev) => stop(ev, false);
        const key = (ev) => {
            if (ev.key !== "Escape") return;
            ev.preventDefault();
            ev.stopPropagation();
            stop(ev, true);
        };
        document.addEventListener("mousemove", move);
        document.addEventListener("mouseup", up);
        document.addEventListener("keydown", key, true);
        document.body.classList.add("pbdragging", cursor);
        show();
    }

    // ---- ページ レイアウト: the print area and the page breaks

    function setPrintArea(clear) {
        if (!view || !sel) return;
        const sheet = view.sheet.name;
        if (clear) postEdit([{ op: "printArea", sheet, off: true }]);
        else postEdit([{ op: "printArea", sheet, range: allAreas().map(rangeText).join(" ") }]);
    }
    // 改ページの挿入: above and left of the active cell; 改ページの解除: the breaks there.
    function pageBreak(how) {
        if (!view || !sel) return;
        const sheet = view.sheet.name;
        if (how === "reset") postEdit([{ op: "pageBreak", sheet, reset: true }]);
        else postEdit([{ op: "pageBreak", sheet, at: address(sel.kind === "cols" ? 0 : sel.ar, sel.kind === "rows" ? 0 : sel.ac), off: how === "remove" }]);
    }
    // Whether a break set by hand is above or left of the active cell (改ページの解除 is offered).
    function breakAtActive() {
        const p = view && view.sheet.pages;
        return !!(p && sel && (p.manualRows.includes(sel.ar) || p.manualCols.includes(sel.ac)));
    }

    // ---- データ > 重複の削除 / 詳細設定 (フィルター オプションの設定)

    // A message of Excel's, with OK: after the page is drawn again when it says what an edit
    // did.
    function infoBox(message) {
        const form = openDialog("Microsoft Excel", "infodlg");
        form.appendChild(el("p", null, message));
        const buttons = form.appendChild(el("div", "buttons"));
        const ok = buttons.appendChild(el("button", "ok", "OK"));
        ok.type = "submit";
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
        });
        ok.focus();
    }
    // The cells of the selection, or of one cell the data around it.
    function dataArea() {
        if (!single(sel) && sel.kind === "cells") return [sel.r1, sel.c1, sel.r2, sel.c2];
        if (sel.kind !== "cells") {
            const s = view.sheet;
            const r2 = Math.min(sel.r2, Math.max(0, s.rows - 1));
            const c2 = Math.min(sel.c2, Math.max(0, s.cols - 1));
            return [sel.r1, sel.c1, r2, c2];
        }
        return currentRegion(sel.ar, sel.ac);
    }
    // A first row of texts over the rest (as Excel guesses headings).
    function guessHeadings(r1, c1, r2, c2) {
        let texts = 0;
        let other = false;
        for (let c = c1; c <= c2; c++) {
            const cell = view.cells.get(r1 * KEY + c);
            if (cell && cell.t) {
                if (cell.k === "string") texts++;
                else other = true;
            }
        }
        return texts > 0 && !other && r2 > r1;
    }
    function askRemoveDuplicates() {
        if (!editable || busy || !sel || !view || sel.kind === "all" || !oneArea()) return;
        if (entry) commit(null);
        const v = view;
        const [r1, c1, r2, c2] = dataArea();
        if (r2 <= r1 && !v.filled.has(r1 * KEY + c1)) {
            showError(T("このコマンドは、選択した範囲に対して実行できません。範囲内のセルを 1 つ選択して、コマンドをもう一度実行してください。", "The command could not be completed by using the range specified. Select a single cell within the range and try the command again."));
            return;
        }
        setSel(areaSel(r1, c1, r2, c2), false);
        const heads = [];
        for (let c = c1; c <= c2; c++) {
            const cell = v.cells.get(r1 * KEY + c);
            heads.push((cell && cell.t) || "");
        }
        const form = openDialog(T("重複の削除", "Remove Duplicates"), "dupdlg");
        form.appendChild(el("div", "lbl", T("重複する値を削除するには、重複が含まれている列を 1 つ以上選択します。", "To delete duplicate values, select one or more columns that contain duplicates.")));
        const tools = form.appendChild(el("div", "duptools"));
        const all = tools.appendChild(el("button", null, T("すべて選択", "Select All")));
        all.type = "button";
        const none = tools.appendChild(el("button", null, T("すべて選択解除", "Unselect All")));
        none.type = "button";
        const headLine = tools.appendChild(el("label"));
        const head = headLine.appendChild(el("input"));
        head.type = "checkbox";
        head.checked = guessHeadings(r1, c1, r2, c2);
        headLine.appendChild(document.createTextNode(T("先頭行をデータの見出しとして使用する", "My data has headers")));
        const list = form.appendChild(el("div", "duplist"));
        list.appendChild(el("div", "duphead", T("列", "Columns")));
        const boxes = [];
        const label = (c) => (head.checked && heads[c - c1] ? heads[c - c1] : T(`列 ${colName(c)}`, `Column ${colName(c)}`));
        for (let c = c1; c <= c2; c++) {
            const line = list.appendChild(el("label"));
            const box = line.appendChild(el("input"));
            box.type = "checkbox";
            box.checked = true;
            box.value = colName(c);
            line.appendChild(el("span", null, label(c)));
            boxes.push(box);
        }
        const ok = dialogButtons(form).querySelector(".ok");
        const sync = () => (ok.disabled = !boxes.some((b) => b.checked));
        for (const b of boxes) b.addEventListener("change", sync);
        all.addEventListener("click", () => {
            for (const b of boxes) b.checked = true;
            sync();
        });
        none.addEventListener("click", () => {
            for (const b of boxes) b.checked = false;
            sync();
        });
        head.addEventListener("change", () => boxes.forEach((b, i) => (b.nextSibling.textContent = label(c1 + i))));
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const columns = boxes.filter((b) => b.checked).map((b) => b.value);
            if (!columns.length) return;
            // What Excel says it did: the rows that repeat one before them, in those columns.
            const keyOf = (r) =>
                columns
                    .map((name) => {
                        const cell = v.cells.get(r * KEY + colNumber(name));
                        if (!cell || cell.t === undefined || cell.t === "") return "o";
                        if (cell.k === "string") return `t${cell.t.toLowerCase()}`;
                        return cell.x !== undefined ? `n${cell.x}` : `o${cell.t}`;
                    })
                    .join("\u0000");
            const seen = new Set();
            let removed = 0;
            const first = head.checked ? r1 + 1 : r1;
            for (let r = first; r <= r2; r++) {
                const k = keyOf(r);
                if (seen.has(k)) removed++;
                else seen.add(k);
            }
            closeDialog();
            const range = `${address(r1, c1)}:${address(r2, c2)}`;
            remember({ notice: removed ? T(`${removed} 個の重複する値が見つかり、削除されました。${seen.size} 個の一意の値が残っています。`, `${removed} duplicate values found and removed; ${seen.size} unique values remain.`) : T("重複する値は見つかりませんでした。", "No duplicate values found.") });
            if (!postEdit([{ op: "removeDuplicates", sheet: v.sheet.name, range, columns, header: head.checked }])) remember({ notice: null });
        });
        ok.focus();
    }
    // A reference typed into a dialog (Excel's: `$A$1:$D$20`, `Sheet2!$E$1:$E$2`), as `ras book
    // edit` takes it; null when it is not one.
    function refOf(text) {
        const ref = text.trim() ? parseRef(text.trim(), view.sheet) : null;
        if (!ref) return null;
        const area = ref.r1 === ref.r2 && ref.c1 === ref.c2 ? address(ref.r1, ref.c1) : `${address(ref.r1, ref.c1)}:${address(ref.r2, ref.c2)}`;
        return { ref, text: ref.sheet === view.sheet ? area : `${sheetPrefix(ref.sheet.name)}${area}` };
    }
    function askAdvancedFilter() {
        if (!editable || busy || !sel || !view || sel.kind === "all" || !oneArea()) return;
        if (entry) commit(null);
        const v = view;
        const [r1, c1, r2, c2] = dataArea();
        const form = openDialog(T("フィルター オプションの設定", "Advanced Filter"), "advdlg");
        form.appendChild(el("div", "lbl", T("抽出先", "Action")));
        const where = (value, text, on) => {
            const line = form.appendChild(el("label", "radio"));
            const radio = line.appendChild(el("input"));
            radio.type = "radio";
            radio.name = "action";
            radio.value = value;
            radio.checked = on;
            line.appendChild(document.createTextNode(text));
            return radio;
        };
        where("in", T("選択範囲内", "Filter the list, in-place"), true);
        const elsewhere = where("copy", T("指定した範囲", "Copy to another location"), false);
        const list = field(form, T("リスト範囲:", "List range:"));
        list.value = absText({ r1, c1, r2, c2 }).slice(1);
        const criteria = field(form, T("検索条件範囲:", "Criteria range:"));
        const copy = field(form, T("抽出範囲:", "Copy to:"));
        const unique = check(form, T("重複するレコードは無視する", "Unique records only"), false);
        const sync = () => (copy.disabled = !elsewhere.checked);
        for (const r of form.querySelectorAll("input[type=radio]")) r.addEventListener("change", sync);
        sync();
        dialogButtons(form);
        const wrong = (input, message) => {
            input.setCustomValidity(message);
            input.reportValidity();
        };
        for (const input of [list, criteria, copy]) input.addEventListener("input", () => input.setCustomValidity(""));
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const l = refOf(list.value);
            if (!l || l.ref.sheet !== v.sheet) return wrong(list, T("リスト範囲が正しくありません。", "The list range is not valid."));
            const op = { op: "advancedFilter", sheet: v.sheet.name, range: l.text };
            if (criteria.value.trim()) {
                const c = refOf(criteria.value);
                if (!c) return wrong(criteria, T("検索条件範囲が正しくありません。", "The criteria range is not valid."));
                op.criteria = c.text;
            }
            if (elsewhere.checked) {
                const c = refOf(copy.value);
                if (!c) return wrong(copy, T("抽出範囲が正しくありません。", "The extract range is not valid."));
                op.copyTo = c.text;
            }
            if (unique.checked) op.unique = true;
            closeDialog();
            postEdit([op]);
        });
        list.focus();
        list.select();
    }

    // fx (数式の表示): the formula bar's, an italic f with its tail and an x (`#fxlabel` in
    // view.rs draws the same).
    const FX = '<path d="M10.5 3.2c-.8-.9-2.4-.6-2.7.9L6.2 11.9c-.3 1.5-1.9 1.8-2.7.9M5 6.5h4.5"/><path d="m9.5 8.5 4 5M13.5 8.5l-4 5"/>';
    // The icons of the ribbon, after Material Symbols (outlined): drawn with lines on a 16 × 16
    // grid, one pixel inside its edge, their ends and corners rounded, in the text's colour
    // only (what is emphasized is filled, not coloured). Where two shapes would cross, one is
    // cut short instead of being painted over. The lines are on the half pixels, so that they
    // are sharp; the line is 1 px wide at both sizes (`ribbonSvg`). No `stroke-width` of their own.
    // What is filled keeps its outline, on the half pixels too (a fill alone, without it, has
    // its edges on the half pixels of the large icons, and is blurred there).
    // A sheet's grid open at its top right (挿入, 削除: the badge there), and at its bottom right.
    const GRID_TR = '<path d="M7.5 2.5h-4a1 1 0 0 0-1 1v9a1 1 0 0 0 1 1h9a1 1 0 0 0 1-1v-4"/><path d="M2.5 8.5h11M7.5 2.5v11"/>';
    const GRID_BR = '<path d="M13.5 6.5v-3a1 1 0 0 0-1-1h-9a1 1 0 0 0-1 1v9a1 1 0 0 0 1 1h3"/><path d="M2.5 6.5h11M2.5 10h4M6.5 6.5v7"/>';
    // A speech bubble (the comments), and a padlock at the bottom right (the protections).
    const BUBBLE = '<path d="M2.5 3.5a1 1 0 0 1 1-1h9a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H7.5l-3 2.5v-2.5h-1a1 1 0 0 1-1-1z"/>';
    const LOCK = '<rect x="9.5" y="10.5" width="5" height="4" rx="1"/><path d="M10.5 10.5V9a1.5 1.5 0 0 1 3 0v1.5"/>';
    // A funnel (the filters), and the letters A and Z (the sorts) at the top or the bottom.
    const FUNNEL = '<path d="M2 2.5h9L7.5 7v5.5l-2-1V7z"/>';
    const LETTER_A = (y) => `<path d="M1.5 ${y + 5.5}l2-5.5 2 5.5M2.2 ${y + 3.8}h2.6"/>`;
    const LETTER_Z = (y) => `<path d="M1.5 ${y}h4l-4 5.5h4"/>`;
    const ICON_PATHS = {
        undo: '<path d="M5.5 3 2.5 6l3 3"/><path d="M2.5 6h7.25a3.75 3.75 0 0 1 0 7.5H5"/>',
        redo: '<path d="m10.5 3 3 3-3 3"/><path d="M13.5 6H6.25a3.75 3.75 0 0 0 0 7.5H11"/>',
        paste: '<path d="M5.5 2.5h-2a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h3"/><path d="M10.5 2.5h2a1 1 0 0 1 1 1v2"/><rect x="5.5" y="1.5" width="5" height="2.5" rx=".75"/><rect x="8.5" y="7.5" width="6" height="7" rx="1"/><path d="M10.5 10h2M10.5 12.5h2"/>',
        cut: '<circle cx="4.5" cy="12" r="2.25"/><circle cx="11.5" cy="12" r="2.25"/><path d="M5.8 10.2 11 1.5M10.2 10.2 5 1.5"/>',
        copy: '<rect x="5.5" y="1.5" width="8" height="10" rx="1.5"/><path d="M2.5 4.5V13a1.5 1.5 0 0 0 1.5 1.5h6.5"/>',
        grow: '<path d="m1.5 13.5 4-10 4 10M3 10h5"/><path d="m11 6.5 2-2.5 2 2.5"/>',
        shrink: '<path d="m1.5 13.5 4-10 4 10M3 10h5"/><path d="m11 4 2 2.5 2-2.5"/>',
        fill: '<path d="m5.5 1.5 2 2"/><path d="M7.5 3.5 12 8l-4 4a1.4 1.4 0 0 1-2 0L2.5 8.5a1.4 1.4 0 0 1 0-2z"/><path d="M2.5 8h9"/><path d="M14 9.5c.7 1 1 1.7 1 2.2a1 1 0 0 1-2 0c0-.5.3-1.2 1-2.2z" fill="currentColor"/>',
        fontColor: '<path d="m4 12.5 4-10 4 10M5.6 8.5h4.8"/>',
        top: '<path d="M2.5 2.5h11"/><path d="M8 13.5v-8M5 8.5l3-3 3 3"/>',
        middle: '<path d="M2.5 8h11"/><path d="M8 1.5v4M6 3.5l2 2 2-2M8 14.5v-4M6 12.5l2-2 2 2"/>',
        bottom: '<path d="M2.5 13.5h11"/><path d="M8 2.5v8M5 7.5l3 3 3-3"/>',
        left: '<path d="M2.5 3.5h11M2.5 6.5h7M2.5 9.5h11M2.5 12.5h7"/>',
        center: '<path d="M2.5 3.5h11M4.5 6.5h7M2.5 9.5h11M4.5 12.5h7"/>',
        right: '<path d="M2.5 3.5h11M6.5 6.5h7M2.5 9.5h11M6.5 12.5h7"/>',
        wrap: '<path d="M2.5 3.5h11M2.5 7.5H11a2.5 2.5 0 0 1 0 5H8.5"/><path d="M10 11 8.5 12.5 10 14"/><path d="M2.5 12.5h3"/>',
        merge: '<rect x="1.5" y="3.5" width="13" height="9" rx="1.5"/><path d="M4.5 8h7M6 6.5 4.5 8 6 9.5M10 6.5 11.5 8 10 9.5"/>',
        currency: '<path d="M4.5 2.5 8 7.5l3.5-5M8 7.5v6M5.5 8.5h5M5.5 11h5"/>',
        percent: '<circle cx="4.5" cy="4.5" r="2"/><circle cx="11.5" cy="11.5" r="2"/><path d="m12.5 3.5-9 9"/>',
        comma: '<path d="M4.5 11.5v.5c0 1-.6 1.9-1.5 2.5"/><circle cx="3.75" cy="11.25" r=".75" fill="currentColor"/><rect x="6.5" y="4.5" width="3" height="7" rx="1.5"/><rect x="11.5" y="4.5" width="3" height="7" rx="1.5"/>',
        decUp: '<circle cx="2.75" cy="12.75" r=".75" fill="currentColor"/><rect x="5.5" y="7.5" width="3" height="6" rx="1.5"/><rect x="10.5" y="7.5" width="3" height="6" rx="1.5"/><path d="M13.5 3.5h-8M7.5 1.5l-2 2 2 2"/>',
        decDown: '<circle cx="2.75" cy="12.75" r=".75" fill="currentColor"/><rect x="5.5" y="7.5" width="3" height="6" rx="1.5"/><rect x="10.5" y="7.5" width="3" height="6" rx="1.5"/><path d="M5.5 3.5h8M11.5 1.5l2 2-2 2"/>',
        insert: `${GRID_TR}<path d="M11.5 2v5M9 4.5h5"/>`,
        delete: `${GRID_TR}<path d="m9.75 2.75 3.5 3.5M13.25 2.75l-3.5 3.5"/>`,
        cellFormat: `${GRID_BR}<path d="M9.5 14.5V13l4-4a1.06 1.06 0 0 1 1.5 1.5l-4 4z"/>`,
        fillDown: '<rect x="3.5" y="1.5" width="9" height="4" rx="1"/><path d="M8 7.5v7M5 11.5l3 3 3-3"/>',
        clear: '<path d="M5.5 13.5 2.4 10.4a1.4 1.4 0 0 1 0-2L8.9 2a1.4 1.4 0 0 1 2 0L14 5.1a1.4 1.4 0 0 1 0 2L7.6 13.5z"/><path d="m5.6 5.3 5.1 5.1"/><path d="M9.5 13.5h4"/>',
        sortFilter: '<path d="M3.5 2.5v11M1.5 11.5l2 2 2-2"/><path d="M7 3.5h7.5L11.5 7v5.5l-1.5-1V7z"/>',
        find: '<circle cx="6.5" cy="6.5" r="4.5"/><path d="m10 10 4.5 4.5"/>',
        sortAsc: `${LETTER_A(1.5)}${LETTER_Z(9)}<path d="M11.5 2.5v11M9 11l2.5 2.5L14 11"/>`,
        sortDesc: `${LETTER_Z(1.5)}${LETTER_A(9)}<path d="M11.5 2.5v11M9 11l2.5 2.5L14 11"/>`,
        sort: '<path d="M2.5 3.5h7M2.5 8h5M2.5 12.5h3"/><path d="M12 2.5v11M9.5 11l2.5 2.5 2.5-2.5"/>',
        filter: '<path d="M2.5 2.5h11L9.5 8v5.5l-3 1V8z"/>',
        filterClear: `${FUNNEL}<path d="m10.5 10.5 3 3M13.5 10.5l-3 3"/>`,
        advancedFilter: `${FUNNEL}<path d="M10.5 8.5h4M10.5 11.5h4M10.5 14.5h4"/>`,
        validation: `${GRID_BR}<path d="m8.5 11.5 2 2 4-4.5"/>`,
        formulas: FX,
        nameManager: '<rect x="1.5" y="2.5" width="13" height="11" rx="1.5"/><path d="M1.5 5.5h13M4 8.5h1.5M7.5 8.5h4.5M4 11h1.5M7.5 11h4.5"/>',
        defineName: '<path d="M2.5 4.5h8l3 3-3 3h-8a1 1 0 0 1-1-1v-4a1 1 0 0 1 1-1z"/><path d="M4 7.5h4.5"/>',
        zoom: '<circle cx="6.5" cy="6.5" r="4.5"/><path d="m10 10 4.5 4.5M4.5 6.5h4M6.5 4.5v4"/>',
        zoom100: '<path d="M1.5 5.5l2-1.5v8"/><rect x="5.5" y="4" width="3.5" height="8" rx="1.75"/><rect x="11" y="4" width="3.5" height="8" rx="1.75"/>',
        zoomSel: '<path d="M1.5 5V3a1.5 1.5 0 0 1 1.5-1.5h2M11 1.5h2A1.5 1.5 0 0 1 14.5 3v2M14.5 11v2a1.5 1.5 0 0 1-1.5 1.5h-2M5 14.5H3A1.5 1.5 0 0 1 1.5 13v-2"/><rect x="4.5" y="4.5" width="7" height="7" rx="1"/>',
        freeze: '<rect x="1.5" y="1.5" width="13" height="13" rx="1.5"/><path d="M1.5 5.5h13M5.5 1.5v13"/><path d="M1.5 3A1.5 1.5 0 0 1 3 1.5h2.5v4h-4z" fill="currentColor"/>',
        split: '<rect x="1.5" y="1.5" width="5" height="5" rx="1"/><rect x="9.5" y="1.5" width="5" height="5" rx="1"/><rect x="1.5" y="9.5" width="5" height="5" rx="1"/><rect x="9.5" y="9.5" width="5" height="5" rx="1"/>',
        editLinks: '<rect x="1.5" y="1.5" width="5" height="7" rx="1"/><rect x="9.5" y="7.5" width="5" height="7" rx="1"/><path d="M4 8.5V10a1 1 0 0 0 1 1h4.5"/>',
        code: '<path d="M5 4.5 1.5 8 5 11.5M11 4.5 14.5 8 11 11.5M9.5 2.5l-3 11"/>',
        macros: '<rect x="1.5" y="2.5" width="13" height="11" rx="1.5"/><path d="M1.5 5.5h13"/><path d="M6.5 7.5v4l3.5-2z" fill="currentColor"/>',
        gotoCell: '<path d="M1.5 7.5h9M7 4l3.5 3.5L7 11"/><path d="M13.5 2.5v10"/>',
        table: '<rect x="1.5" y="2.5" width="13" height="11" rx="1.5"/><path d="M1.5 4a1.5 1.5 0 0 1 1.5-1.5h10A1.5 1.5 0 0 1 14.5 4v2.5h-13z" fill="currentColor"/><path d="M1.5 10h13M5.5 6.5v7M10.5 6.5v7"/>',
        pivot: '<rect x="1.5" y="1.5" width="13" height="13" rx="1.5"/><path d="M1.5 5.5h13M5.5 1.5v13"/><path d="M8.5 12.5v-2a2 2 0 0 1 2-2h2"/><path d="m11 7 1.5 1.5L11 10M7 11l1.5 1.5L10 11"/>',
        link: '<path d="M6.5 11H5a3.5 3.5 0 0 1 0-7h1.5M9.5 4H11a3.5 3.5 0 0 1 0 7H9.5M5.5 7.5h5"/>',
        note: '<path d="M9.5 13.5h-6a1 1 0 0 1-1-1v-9a1 1 0 0 1 1-1h9a1 1 0 0 1 1 1v6z"/><path d="M9.5 13.5v-3a1 1 0 0 1 1-1h3"/><path d="M5 5.5h6M5 8h3.5"/>',
        symbol: '<path d="M2.5 13.5h3v-1.4a4.75 4.75 0 1 1 5 0v1.4h3"/>',
        picture: '<rect x="1.5" y="2.5" width="13" height="11" rx="1.5"/><circle cx="5.5" cy="6.5" r="1.25"/><path d="m1.5 12 4-3.5 2.5 2L11 7.5l3.5 3.5"/>',
        shapes: '<path d="M8 1.5 11.5 7h-7z"/><circle cx="4.5" cy="11.5" r="3"/><rect x="8.5" y="8.5" width="6" height="6" rx="1"/>',
        textBox: '<rect x="1.5" y="2.5" width="13" height="11" rx="1.5"/><path d="M5 5.5h6M8 5.5v5.5"/>',
        shapeLine: '<path d="M2.5 13.5V11L11 2.5a1.4 1.4 0 0 1 2 0l.5.5a1.4 1.4 0 0 1 0 2L5 13.5z"/><path d="m9.5 4 2.5 2.5"/>',
        forward: '<path d="M5 9.5H2.5a1 1 0 0 1-1-1v-6a1 1 0 0 1 1-1h6a1 1 0 0 1 1 1V5"/><rect x="6.5" y="6.5" width="8" height="8" rx="1" fill="currentColor"/>',
        backward: '<rect x="1.5" y="1.5" width="8" height="8" rx="1"/><path d="M10.5 6.5h3a1 1 0 0 1 1 1v6a1 1 0 0 1-1 1h-6a1 1 0 0 1-1-1v-3h4z" fill="currentColor"/>',
        rotate: '<path d="M13.5 8.5a5.5 5.5 0 1 1-1.6-3.9"/><path d="M12.5 1.5V5H9"/>',
        crop: '<path d="M4 1v11h11M1 4h11v11"/>',
        editShape: '<path d="M3 13C4 6 10 11 13 3"/><rect x="1.5" y="11.5" width="3" height="3" rx=".5" fill="currentColor"/><rect x="11.5" y="1.5" width="3" height="3" rx=".5" fill="currentColor"/><rect x="6.5" y="7.5" width="3" height="3" rx=".5" style="fill: var(--surface, #fff)"/>',
        selectionPane: '<rect x="1.5" y="1.5" width="13" height="13" rx="1.5"/><path d="M9.5 1.5v13M11.5 4.5h1M11.5 7h1M11.5 9.5h1"/><path d="M3.5 4.5 7 8.2l-1.6.3.9 2-1 .4-.9-2L3.5 10z" fill="currentColor"/>',
        align: '<path d="M2.5 1.5v13"/><rect x="2.5" y="3.5" width="10" height="3" rx="1"/><rect x="2.5" y="9.5" width="7" height="3" rx="1"/>',
        alignLeft: '<path d="M2.5 1.5v13"/><rect x="4.5" y="3.5" width="9" height="3" rx="1"/><rect x="4.5" y="9.5" width="6" height="3" rx="1"/>',
        alignCenter: '<path d="M8 1.5v2M8 6.5v3M8 12.5v2"/><rect x="3" y="3.5" width="10" height="3" rx="1"/><rect x="5" y="9.5" width="6" height="3" rx="1"/>',
        alignRight: '<path d="M13.5 1.5v13"/><rect x="2.5" y="3.5" width="9" height="3" rx="1"/><rect x="5.5" y="9.5" width="6" height="3" rx="1"/>',
        alignTop: '<path d="M1.5 2.5h13"/><rect x="3.5" y="4.5" width="3" height="9" rx="1"/><rect x="9.5" y="4.5" width="3" height="6" rx="1"/>',
        alignMiddle: '<path d="M1.5 8h2M6.5 8h3M12.5 8h2"/><rect x="3.5" y="3" width="3" height="10" rx="1"/><rect x="9.5" y="5" width="3" height="6" rx="1"/>',
        alignBottom: '<path d="M1.5 13.5h13"/><rect x="3.5" y="2.5" width="3" height="9" rx="1"/><rect x="9.5" y="5.5" width="3" height="6" rx="1"/>',
        spreadH: '<path d="M1.5 1.5v13M14.5 1.5v13"/><rect x="6.5" y="4.5" width="3" height="7" rx="1"/>',
        spreadV: '<path d="M1.5 1.5h13M1.5 14.5h13"/><rect x="4.5" y="6.5" width="7" height="3" rx="1"/>',
        snapGrid: '<path d="M1.5 5.5h13M1.5 10.5h13M5.5 1.5v13M10.5 1.5v13"/><path d="M6.5 6.5h3v3h-3z" fill="currentColor"/>',
        height: '<path d="M8 2.5v11M6 4.5l2-2 2 2M6 11.5l2 2 2-2M3.5 1.5h9M3.5 14.5h9"/>',
        width: '<path d="M2.5 8h11M4.5 6l-2 2 2 2M11.5 6l2 2-2 2M1.5 3.5v9M14.5 3.5v9"/>',
        condFormat: '<rect x="1.5" y="1.5" width="13" height="13" rx="1.5"/><path d="M1.5 5.5h13M1.5 10.5h13M5.5 1.5v13"/><path d="M7.5 3.5h5M7.5 8.5h2.5M7.5 12.5h4"/>',
        removeDuplicates: `${GRID_BR}<path d="m9.5 9.5 4 4M13.5 9.5l-4 4"/>`,
        normalView: '<rect x="1.5" y="1.5" width="13" height="13" rx="1.5"/><path d="M1.5 5.5h13M1.5 10.5h13M5.5 1.5v13M10.5 1.5v13"/>',
        pageBreakView: '<rect x="1.5" y="1.5" width="13" height="13" rx="1.5"/><path d="M9.5 1.5v13M1.5 9.5h13" stroke-linecap="butt" stroke-dasharray="2 1.5"/>',
        pageLayoutView: '<rect x="2.5" y="1.5" width="11" height="13" rx="1.5"/><path d="M2.5 4.5h11"/><path d="M5 7.5h6M5 10h6M5 12.5h3.5"/>',
        margins: '<rect x="2.5" y="1.5" width="11" height="13" rx="1.5"/><path d="M5.5 1.5v13M10.5 1.5v13M2.5 4.5h11M2.5 11.5h11" stroke-linecap="butt" stroke-dasharray="1 1.5"/>',
        orientation: '<path d="M4.5 13.5h-2a1 1 0 0 1-1-1v-10a1 1 0 0 1 1-1h5a1 1 0 0 1 1 1v5"/><rect x="5.5" y="8.5" width="9" height="6" rx="1"/>',
        paperSize: '<path d="M3.5 2.5a1 1 0 0 1 1-1h5l3 3v9a1 1 0 0 1-1 1h-7a1 1 0 0 1-1-1z"/><path d="M9.5 1.5v3h3"/><path d="M5.5 11.5h5M6.5 10.5l-1 1 1 1M9.5 10.5l1 1-1 1"/>',
        printTitles: '<rect x="2.5" y="1.5" width="11" height="13" rx="1.5"/><path d="M2.5 3A1.5 1.5 0 0 1 4 1.5h8A1.5 1.5 0 0 1 13.5 3v1.5h-8v10H4A1.5 1.5 0 0 1 2.5 13z" fill="currentColor"/><path d="M7.5 7.5h4M7.5 9.5h4M7.5 11.5h2.5"/>',
        printPreview: '<path d="M4.5 5.5v-4h7v4"/><path d="M4.5 11.5h-2a1 1 0 0 1-1-1v-4a1 1 0 0 1 1-1h11a1 1 0 0 1 1 1v4a1 1 0 0 1-1 1h-2"/><rect x="4.5" y="9.5" width="7" height="5" rx=".5"/><circle cx="12" cy="7.5" r=".5" fill="currentColor"/>',
        comment: `${BUBBLE}<path d="M8 4.5v5M5.5 7h5"/>`,
        commentPrev: `${BUBBLE}<path d="M9 5 7 7l2 2"/>`,
        commentNext: `${BUBBLE}<path d="m7 5 2 2-2 2"/>`,
        comments: '<path d="M1.5 3a1 1 0 0 1 1-1h7a1 1 0 0 1 1 1v4.5a1 1 0 0 1-1 1h-4l-2.5 2v-2h-.5a1 1 0 0 1-1-1z"/><path d="M12.5 5.5h1a1 1 0 0 1 1 1V11a1 1 0 0 1-1 1H13v2l-2.5-2h-3a1 1 0 0 1-1-1v-.5"/>',
        commentDelete: `${BUBBLE}<path d="m6 5 4 4M10 5 6 9"/>`,
        protectSheet: '<path d="M7.5 13.5h-4a1 1 0 0 1-1-1v-9a1 1 0 0 1 1-1h7a1 1 0 0 1 1 1V6"/><path d="M2.5 5.5h9M5.5 5.5v8"/>' + LOCK,
        protectBook: '<path d="M7.5 13.5H4a1.5 1.5 0 0 1-1.5-1.5V3A1.5 1.5 0 0 1 4 1.5h6.5a1 1 0 0 1 1 1V6"/><path d="M5.5 1.5v12"/>' + LOCK,
        printArea: '<rect x="2.5" y="1.5" width="11" height="13" rx="1.5"/><rect x="4.5" y="3.5" width="7" height="6" stroke-linecap="butt" stroke-dasharray="1.5 1"/><path d="M4.5 12h7"/>',
        pageBreaks: '<path d="M3.5 6.5v-4a1 1 0 0 1 1-1h7a1 1 0 0 1 1 1v4M3.5 10.5v3a1 1 0 0 0 1 1h7a1 1 0 0 0 1-1v-3"/><path d="M1.5 8.5h13" stroke-linecap="butt" stroke-dasharray="2 1.5"/>',
        chart: '<path d="M1.5 1.5V13A1.5 1.5 0 0 0 3 14.5h11.5"/><path d="M4.5 8.5h1v4h-1zM8.5 3.5h1v9h-1zM12.5 6.5h1v6h-1z" fill="currentColor"/>',
        chartData: '<rect x="1.5" y="2.5" width="8" height="11" rx="1"/><path d="M1.5 6h8M1.5 9.5h8M5.5 2.5v11"/><path d="M11.5 5.5h3M11.5 8h3M11.5 10.5h3"/>',
        chartTitle: '<rect x="1.5" y="1.5" width="13" height="13" rx="1.5"/><path d="M4.5 4.5h7"/><path d="M4.5 12V9.5M7 12V8M9.5 12v-2M12 12V9"/>',
        chartLegend: '<rect x="1.5" y="1.5" width="13" height="13" rx="1.5"/><path d="M4.5 11.5v-3M7 11.5v-6M9.5 11.5v-4"/><path d="M11.5 4.5h1v1h-1zM11.5 8.5h1v1h-1z" fill="currentColor"/>',
        textToColumns: '<rect x="1.5" y="2.5" width="5" height="11" rx="1"/><path d="M1.5 6h5M1.5 9.5h5"/><path d="M8 8h2.5M9.3 6.6 10.7 8 9.3 9.4"/><rect x="11.5" y="2.5" width="3" height="11" rx="1"/><path d="M11.5 6h3M11.5 9.5h3"/>',
        group: '<path d="M6.5 3.5h8M6.5 6.5h8M6.5 9.5h8M6.5 12.5h8"/><path d="M4 6.5H2.5v6H4"/><path d="M1 3h3M2.5 1.5v3"/>',
        ungroup: '<path d="M6.5 3.5h8M6.5 6.5h8M6.5 9.5h8M6.5 12.5h8"/><path d="M4 6.5H2.5v6H4"/><path d="M1 3h3"/>',
        showDetail: '<rect x="1.5" y="1.5" width="6" height="6" rx="1"/><path d="M3 4.5h3M4.5 3v3"/><path d="M10 4.5h4.5M10 9h4.5M10 13h4.5M4.5 9v4H7"/>',
        hideDetail: '<rect x="1.5" y="1.5" width="6" height="6" rx="1"/><path d="M3 4.5h3"/><path d="M10 4.5h4.5"/>',
        controls: '<rect x="1.5" y="2.5" width="6" height="4" rx="1"/><rect x="9.5" y="2.5" width="5" height="5" rx="1"/><path d="m10.75 5 1 1 1.75-2"/><circle cx="4.5" cy="11.5" r="2.5"/><rect x="9" y="9.5" width="5.5" height="4" rx="1"/>',
    };
    // An icon's SVG: 16 px on the small buttons, 32 px on the large ones, its line 1 px wide on
    // both. (The large one is moved a quarter of the grid, so that its lines on the half
    // pixels of the grid are on the half pixels of the screen too.)
    function ribbonSvg(body, large) {
        const [box, s, w] = large ? ["-.25 -.25 16 16", 32, 0.5] : ["0 0 16 16", 16, 1];
        return `<svg viewBox="${box}" width="${s}" height="${s}" fill="none" stroke="currentColor" stroke-width="${w}" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${body}</svg>`;
    }
    function icon(name, large) {
        const span = el("span", "ico");
        span.innerHTML = ribbonSvg(ICON_PATHS[name] || "", large);
        return span;
    }

    // The ribbon, as Excel's: its tabs, their groups, and the buttons (by what they do). The
    // buttons that edit are off where the workbook cannot be edited.
    const tools = {};
    const lastColor = { color: "#FF0000", fill: "#FFFF00" };
    // The colors of 図形の塗りつぶし and 図形の枠線 used last.
    const lastShape = { fill: "#4472C4", line: "#000000", shadow: "#000000", glow: "#4472C4" };
    let lastBorder = "all";
    // The 線の色 (null: automatic) and the 線のスタイル the borders of the menu are drawn with.
    const borderPen = { color: null, line: "thin", ...(saved.borderPen || {}) };
    function borderSet(preset) {
        return { border: borderPen.color || borderPen.line !== "thin" ? { preset, line: borderPen.line, color: borderPen.color } : preset };
    }
    function makeRibbon() {
        const ribbon = $("ribbon");
        const tabs = ribbon.appendChild(el("div", "rtabs"));
        tabs.setAttribute("role", "tablist");
        const body = ribbon.appendChild(el("div", "rbody"));
        // ファイル (RAS on web, `window.RAS_FILE_MENU`): the page that holds this one opens its
        // menu (open, save, the macros…) under the tab, as Excel's ファイル.
        if (window.RAS_FILE_MENU && vscode) {
            const file = tabs.appendChild(el("button", "rtab file", T("ファイル", "File")));
            file.type = "button";
            file.setAttribute("aria-haspopup", "menu");
            file.addEventListener("click", () => {
                if (entry) commit(null);
                const r = file.getBoundingClientRect();
                vscode.postMessage({ type: "fileMenu", x: r.left, y: r.bottom });
            });
            // A click anywhere on this page (another tab, the grid…) closes that menu: the ribbon
            // keeps the focus here, so the page that holds this one sees no blur.
            document.addEventListener("mousedown", () => vscode.postMessage({ type: "fileMenuClose" }), true);
        }
        // The grid keeps the keys: a click on a button does not take them.
        ribbon.addEventListener("mousedown", (e) => {
            if (!e.target.closest("select, input")) e.preventDefault();
        });
        const panels = {};
        let shown = saved.ribbonTab || "home";
        let collapsed = saved.ribbonCollapsed === undefined ? !editable : saved.ribbonCollapsed;
        // `keep`: the tab chosen stays remembered (a contextual tab hidden for a while).
        // A tab wider than the window scrolls: a fade marks each side with buttons out of view,
        // and the wheel scrolls it sideways (its scroll bar is a thin one shown under the mouse).
        const edges = () => {
            const max = body.scrollWidth - body.clientWidth;
            body.classList.toggle("more-l", max > 1 && body.scrollLeft > 1);
            body.classList.toggle("more-r", max > 1 && body.scrollLeft < max - 1);
        };
        body.addEventListener("scroll", edges, { passive: true });
        // `hover` (overflow-x: scroll) repaints the bar; set only while the tab overflows, so nothing moves.
        body.addEventListener("mouseenter", () => body.classList.toggle("hover", body.scrollWidth > body.clientWidth));
        body.addEventListener("mouseleave", () => body.classList.remove("hover"));
        if (typeof ResizeObserver === "function") new ResizeObserver(edges).observe(body);
        body.addEventListener(
            "wheel",
            (e) => {
                if (e.ctrlKey || Math.abs(e.deltaX) >= Math.abs(e.deltaY) || body.scrollWidth <= body.clientWidth) return;
                if (e.target.closest("select")) return;
                e.preventDefault();
                body.scrollLeft += e.deltaMode === 1 ? e.deltaY * 16 : e.deltaY;
            },
            { passive: false },
        );
        const show = (key, keep) => {
            shown = key;
            for (const [k, p] of Object.entries(panels)) {
                p.panel.hidden = k !== key;
                p.tab.classList.toggle("on", k === key);
                p.tab.setAttribute("aria-selected", String(k === key));
            }
            if (!keep) remember({ ribbonTab: key });
            edges();
        };
        const setCollapsed = (on) => {
            collapsed = on;
            ribbon.classList.toggle("collapsed", on);
            ribbon.classList.remove("open");
            remember({ ribbonCollapsed: on });
        };
        // A collapsed ribbon opens over the grid while a tab is clicked, and closes after a command.
        const closeOpen = () => ribbon.classList.remove("open");
        document.addEventListener("mousedown", (e) => {
            if (ribbon.classList.contains("open") && !ribbon.contains(e.target) && !(menu && menu.contains(e.target))) closeOpen();
        });
        const tab = (key, label) => {
            const t = tabs.appendChild(el("button", "rtab", label));
            t.type = "button";
            t.setAttribute("role", "tab");
            t.dataset.tab = key;
            t.title = T("ダブルクリックでリボンを折りたたむ／展開する", "Double-click to collapse or expand the ribbon");
            t.addEventListener("click", () => {
                if (collapsed) ribbon.classList.toggle("open", !(ribbon.classList.contains("open") && shown === key));
                show(key);
            });
            t.addEventListener("dblclick", () => {
                setCollapsed(!collapsed);
                show(key);
                focusGrid();
            });
            const panel = body.appendChild(el("div", "rpanel"));
            panel.setAttribute("role", "tabpanel");
            panel.dataset.tab = key;
            panels[key] = { tab: t, panel };
            return panel;
        };
        let into = null;
        const group = (panel, label) => {
            const g = panel.appendChild(el("div", "rgroup"));
            into = g.appendChild(el("div", "rcontent"));
            g.appendChild(el("div", "rlabel", label));
            return into;
        };
        // A column of small buttons (Excel stacks up to three), a row of them.
        const stack = () => (into = into.closest(".rgroup").querySelector(".rcontent").appendChild(el("div", "rstack")));
        const row = (where) => (into = (where || into).appendChild(el("div", "rrow")));
        const run = (b, act, edits, keep) => {
            if (busy && edits) return;
            if (edits && !sel) return;
            if (entry && !keep) commit(null);
            if (entry && !keep) return;
            act(b);
            if (!menu) closeOpen();
            focusGrid();
        };
        // `o`: { label, title, icon, large, edits, menu: (anchor) => fill it, split, cls, text,
        // keepEntry (what is being typed in the cell stays) }. A large button's label is on the
        // lines `\n` breaks it into, as Excel's ("条件付き\n書式"), its ▾ after the last.
        const button = (key, o) => {
            const wrap = o.split ? into.appendChild(el("div", `rsplit${o.large ? " large" : ""}`)) : into;
            const b = wrap.appendChild(el("button", `rbtn${o.large ? " large" : ""}${o.cls ? ` ${o.cls}` : ""}`));
            b.type = "button";
            b.title = o.title || (o.label || "").replace(/\n/g, "");
            b.dataset.tool = key;
            if (o.icon) b.appendChild(icon(o.icon, o.large));
            if (o.text) b.appendChild(el("span", "glyph", o.text));
            const lbl = o.label && (o.large || o.showLabel) ? b.appendChild(el("span", "lbl", o.large ? o.label : o.label.replace(/\n/g, ""))) : null;
            if (o.menu && !o.split) (o.large && lbl ? lbl : b).appendChild(el("span", "caret chev"));
            if (o.edits && !editable) b.disabled = true;
            const openMenuOf = (anchor) => {
                if (o.edits && busy) return;
                const keep = o.chars && charTarget();
                if (entry && !keep) commit(null);
                if (entry && !keep) return;
                o.menu(anchor);
            };
            if (o.menu && !o.split) b.addEventListener("click", () => openMenuOf(wrap === into ? b : wrap));
            else b.addEventListener("click", () => run(b, o.act, o.edits, o.keepEntry || (o.chars && charTarget())));
            if (o.split) {
                const more = wrap.appendChild(el("button", "rbtn more"));
                // A large one's label of two lines (データの\n入力規則): its last line on the lower
                // half, before the ▾, as Excel's (the upper half has room for one line only).
                const lines = o.large && lbl ? o.label.split("\n") : [];
                if (lines.length > 1) {
                    lbl.textContent = lines.slice(0, -1).join("\n");
                    more.appendChild(el("span", "lbl", lines[lines.length - 1]));
                }
                more.appendChild(el("span", "chev"));
                more.type = "button";
                more.title = o.moreTitle || o.title || (o.label || "").replace(/\n/g, "");
                more.dataset.tool = `${key}More`;
                if (o.edits && !editable) more.disabled = true;
                more.addEventListener("click", () => openMenuOf(wrap));
                tools[`${key}More`] = more;
            }
            tools[key] = b;
            return b;
        };
        const select = (key, title, options, cls) => {
            const s = into.appendChild(el("select", cls || null));
            s.title = title;
            s.dataset.tool = key;
            for (const [value, label] of options) s.appendChild(el("option", null, label)).value = value;
            if (!editable) s.disabled = true;
            tools[key] = s;
            return s;
        };
        const sep = () => into.appendChild(el("span", "rsep"));
        // A check box (表示 > 目盛線, 見出し).
        const checkbox = (key, label, title, act) => {
            const line = into.appendChild(el("label", "rcheck"));
            line.title = title;
            const box = line.appendChild(el("input"));
            box.type = "checkbox";
            box.dataset.tool = key;
            line.appendChild(el("span", null, label));
            box.addEventListener("change", () => {
                act(box.checked);
                closeOpen();
                focusGrid();
            });
            tools[key] = box;
            return box;
        };
        // The small button at the corner of a group's label (Excel's dialog box launcher).
        const launcher = (title, act) => {
            const label = into.closest(".rgroup").querySelector(".rlabel");
            const b = label.appendChild(el("button", "launch"));
            b.type = "button";
            b.title = title;
            b.innerHTML = '<svg viewBox="0 0 8 8" width="8" height="8" fill="none" stroke="currentColor" stroke-width="1" aria-hidden="true"><path d="M.5 3.5V.5h3M7.5 3.5v4h-4M3 3l4.2 4.2M7.5 5v2.5H5"/></svg>';
            b.addEventListener("click", () => {
                if (entry) commit(null);
                act();
            });
            return b;
        };
        const item = (pop, label, act, kbd) => {
            const b = popItem(pop, label, () => {
                act();
                closeOpen();
            });
            if (kbd) b.appendChild(el("kbd", null, kbd));
            return b;
        };
        const head = (pop, text) => pop.appendChild(el("div", "phead", text));

        // ---- ホーム
        const home = tab("home", T("ホーム", "Home"));
        group(home, T("履歴", "History"));
        stack();
        button("undo", { icon: "undo", label: T("元に戻す", "Undo"), title: T("元に戻す（Ctrl+Z）", "Undo (Ctrl+Z)"), edits: true, act: () => postHistory("undo") });
        button("redo", { icon: "redo", label: T("やり直し", "Redo"), title: T("やり直し（Ctrl+Y）", "Redo (Ctrl+Y)"), edits: true, act: () => postHistory("redo") });

        group(home, T("クリップボード", "Clipboard"));
        button("paste", {
            icon: "paste",
            label: T("貼り付け", "Paste"),
            title: T("貼り付け（Ctrl+V）", "Paste (Ctrl+V)"),
            moreTitle: T("貼り付けのオプション", "Paste Options"),
            large: true,
            split: true,
            edits: true,
            act: menuPaste,
            menu: (anchor) => {
                const pop = openPop(anchor, "pastes");
                item(pop, T("貼り付け", "Paste"), menuPaste, "Ctrl+V");
                const special = clip && !clip.cut && clip.kind !== "all";
                item(pop, T("値の貼り付け", "Paste Values"), () => pasteSpecial({ paste: "values", operation: "none", skipBlanks: false, transpose: false })).disabled = !special;
                item(pop, T("書式の貼り付け", "Paste Formatting"), () => pasteSpecial({ paste: "formats", operation: "none", skipBlanks: false, transpose: false })).disabled = !special;
                item(pop, T("行列を入れ替える", "Transpose"), () => pasteSpecial({ paste: "all", operation: "none", skipBlanks: false, transpose: true })).disabled = !special;
                pop.appendChild(el("hr"));
                item(pop, T("形式を選択して貼り付け…", "Paste Special…"), askPasteSpecial, "Ctrl+Alt+V").disabled = !special;
            },
        });
        stack();
        button("cut", { icon: "cut", label: T("切り取り", "Cut"), title: T("切り取り（Ctrl+X）", "Cut (Ctrl+X)"), edits: true, act: () => menuCopy(true) });
        button("copy", { icon: "copy", label: T("コピー", "Copy"), title: T("コピー（Ctrl+C）", "Copy (Ctrl+C)"), act: () => menuCopy(false) });

        group(home, T("フォント", "Font"));
        const fontRows = into.appendChild(el("div", "rstack wide"));
        row(fontRows);
        launcher(T("フォント: 右にセルの書式設定（フォント）を表示します", "Font: shows Format Cells (Font) at the right"), () => openCellPane("font"));
        // A box typed into and a list of every font (a datalist would show only the fonts
        // matching what the box has).
        const fontBox = into.appendChild(el("span", "fontbox"));
        const fontName = fontBox.appendChild(el("input", "fontname"));
        fontName.type = "text";
        fontName.title = T("フォント", "Font");
        fontName.dataset.tool = "fontName";
        fontName.spellcheck = false;
        fontName.autocomplete = "off";
        const fontDrop = fontBox.appendChild(el("button", "fontdrop"));
        fontDrop.appendChild(el("span", "chev"));
        fontDrop.type = "button";
        fontDrop.title = T("フォントの一覧", "List of fonts");
        fontDrop.dataset.tool = "fontNameMore";
        if (!editable) fontName.disabled = fontDrop.disabled = true;
        tools.fontName = fontName;
        const applyFont = () => {
            const name = fontName.value.trim();
            if (name && editable && sel) format({ fontName: name });
            focusGrid();
        };
        fontName.addEventListener("change", applyFont);
        const openFonts = () => {
            if (busy) return;
            if (entry && !charTarget()) commit(null);
            openFontList(fontBox, (name) => {
                fontName.value = name;
                applyFont();
            });
        };
        fontDrop.addEventListener("click", openFonts);
        fontName.addEventListener("keydown", (e) => {
            if (e.key === "Escape") {
                e.preventDefault();
                showTools();
                focusGrid();
            } else if (e.key === "ArrowDown" && e.altKey) {
                e.preventDefault();
                openFonts();
            }
        });
        const size = select("fontSize", T("フォント サイズ", "Font size"), FONT_SIZES.map((n) => [String(n), String(n)]), "fontsize");
        size.addEventListener("change", () => {
            format({ fontSize: +size.value });
            focusGrid();
        });
        button("fontGrow", { icon: "grow", title: T("フォント サイズの拡大", "Increase Font Size"), edits: true, chars: true, act: () => stepFontSize(true) });
        button("fontShrink", { icon: "shrink", title: T("フォント サイズの縮小", "Decrease Font Size"), edits: true, chars: true, act: () => stepFontSize(false) });
        row(fontRows);
        button("bold", { text: "B", title: T("太字（Ctrl+B）", "Bold (Ctrl+B)"), cls: "b", edits: true, chars: true, act: () => toggleFormat("bold") });
        button("italic", { text: "I", title: T("斜体（Ctrl+I）", "Italic (Ctrl+I)"), cls: "i", edits: true, chars: true, act: () => toggleFormat("italic") });
        button("underline", { text: "U", title: T("下線（Ctrl+U）", "Underline (Ctrl+U)"), cls: "u", edits: true, chars: true, act: () => toggleFormat("underline") });
        sep();
        // The button shows the border used last (格子 at first) and gives it again, as Excel's.
        const showBorder = (value) => {
            const [, label, sides] = BORDERS.flat().find((b) => b[0] === value);
            const b = tools.border;
            b.title = T(`罫線（${label}）`, `Borders (${label})`);
            const old = b.querySelector(".ico");
            if (old) old.replaceWith(borderIcon(sides));
            else b.insertBefore(borderIcon(sides), b.firstChild);
        };
        button("border", {
            title: T("罫線", "Border"),
            moreTitle: T("罫線の種類", "Borders"),
            split: true,
            edits: true,
            act: () => format(borderSet(lastBorder)),
            menu: (anchor) => {
                const pop = openPop(anchor, "borders");
                head(pop, T("罫線", "Border"));
                BORDERS.forEach((group, i) => {
                    if (i) pop.appendChild(el("hr"));
                    for (const [value, label, sides] of group) {
                        const b = item(pop, label, () => {
                            lastBorder = value;
                            showBorder(value);
                            format(borderSet(value));
                        });
                        b.insertBefore(borderIcon(sides), b.firstChild);
                        b.dataset.border = value;
                    }
                });
            },
        });
        showBorder(lastBorder);
        // 線の色 and 線のスタイル: what the borders of the menu are drawn with (Excel has them in
        // the menu).
        const penColor = button("borderColor", {
            icon: "shapeLine",
            title: T("線の色", "Line Color"),
            cls: "color",
            edits: true,
            menu: (anchor) =>
                openColors(anchor, "borderColor", T("自動", "Automatic"), (color) => {
                    setPen({ color });
                    renderPane(true);
                }),
        });
        penColor.querySelector(".ico").appendChild(el("span", "bar")).style.background = borderPen.color || "#000000";
        penColor.title = T(`線の色（${borderPen.color || "自動"}）`, `Line color (${borderPen.color || "Automatic"})`);
        const penLine = button("borderLine", {
            title: T("線のスタイル（細線）", "Line Style (Thin)"),
            cls: "linestyle",
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "linestyles");
                head(pop, T("線のスタイル", "Line Style"));
                for (const [name, label] of BORDER_LINES) {
                    const b = item(pop, "", () => {
                        setPen({ line: name });
                        renderPane(true);
                    });
                    b.title = label;
                    b.dataset.line = name;
                    b.classList.toggle("on", borderPen.line === name);
                    b.querySelector("span").innerHTML = lineSample(name, 96);
                }
            },
        });
        penLine.insertBefore(el("span", "sample"), penLine.firstChild).innerHTML = lineSample(borderPen.line, 28);
        penLine.title = T(`線のスタイル（${(BORDER_LINES.find((l) => l[0] === borderPen.line) || BORDER_LINES[0])[1]}）`, `Line style (${(BORDER_LINES.find((l) => l[0] === borderPen.line) || BORDER_LINES[0])[1]})`);
        sep();
        const colorButton = (key, iconName, title, none) => {
            const b = button(key, {
                icon: iconName,
                title,
                moreTitle: T(`${title}の選択`, `Select ${title}`),
                split: true,
                edits: true,
                cls: "color",
                chars: key === "color",
                act: () => format({ [key]: lastColor[key] }),
                menu: (anchor) => openColors(anchor, key, none),
            });
            b.querySelector(".ico").appendChild(el("span", "bar")).style.background = lastColor[key];
        };
        colorButton("fill", "fill", T("塗りつぶしの色", "Fill Color"), T("塗りつぶしなし", "No fill"));
        colorButton("color", "fontColor", T("フォントの色", "Font Color"), T("自動", "Automatic"));
        // ふりがなの表示/非表示, its menu ふりがなの表示・ふりがなの編集・ふりがなの設定 (ROADMAP 81).
        button("phonetic", {
            text: "亜",
            title: T("ふりがなの表示/非表示", "Show/Hide Phonetic Field"),
            moreTitle: T("ふりがな", "Phonetic Guide"),
            split: true,
            edits: true,
            act: () => togglePhonetic(),
            menu: (anchor) => {
                const pop = openPop(anchor, "phonetics");
                item(pop, T("ふりがなの表示", "Show Phonetic Field"), () => togglePhonetic()).classList.toggle("on", !!sel && phoneticShown(cellOf(sel.ar, sel.ac)));
                item(pop, T("ふりがなの編集", "Edit Phonetic Field"), askPhoneticEdit, "Alt+Shift+↑");
                item(pop, T("ふりがなの設定", "Phonetic Settings…"), askPhoneticSettings);
            },
        });

        group(home, T("配置", "Alignment"));
        const alignRows = into.appendChild(el("div", "rstack wide"));
        row(alignRows);
        launcher(T("配置の設定: 右にセルの書式設定（配置）を表示します", "Alignment Settings: shows Format Cells (Alignment) at the right"), () => openCellPane("hAlign"));
        for (const [value, ic, title] of [["top", "top", T("上揃え", "Align Top")], ["middle", "middle", T("上下中央揃え", "Align Middle")], ["bottom", "bottom", T("下揃え", "Align Bottom")]]) button(`valign-${value}`, { icon: ic, title, edits: true, act: () => format({ valign: value }) });
        sep();
        button("wrap", { icon: "wrap", label: T("折り返して全体を表示する", "Wrap text"), title: T("折り返して全体を表示する", "Wrap text"), edits: true, act: () => toggleFormat("wrap") });
        row(alignRows);
        for (const [value, ic, title] of [["left", "left", T("左揃え", "Align Left")], ["center", "center", T("中央揃え", "Center")], ["right", "right", T("右揃え", "Align Right")]]) button(`align-${value}`, { icon: ic, title, edits: true, act: () => format({ align: value }) });
        sep();
        button("merge", {
            icon: "merge",
            label: T("セルを結合して中央揃え", "Merge & Center"),
            title: T("セルを結合して中央揃え（結合したセルでは結合の解除）", "Merge & Center (Unmerge Cells on merged cells)"),
            moreTitle: T("セルの結合", "Merge Cells"),
            split: true,
            edits: true,
            act: () => merge(sel && single(sel) && mergedIn(sel) ? "unmerge" : "center"),
            menu: (anchor) => {
                const pop = openPop(anchor, "merges");
                for (const [how, label] of [["center", T("セルを結合して中央揃え", "Merge & Center")], ["across", T("横方向に結合", "Merge Across")], ["merge", T("セルの結合", "Merge Cells")], ["unmerge", T("セル結合の解除", "Unmerge Cells")]]) item(pop, label, () => merge(how)).dataset.merge = how;
            },
        });

        group(home, T("数値", "Number"));
        const numberRows = into.appendChild(el("div", "rstack wide"));
        row(numberRows);
        launcher(T("表示形式: 右にセルの書式設定（表示形式）を表示します (Ctrl+1)", "Number Format: shows Format Cells (Number) at the right (Ctrl+1)"), () => openCellPane("number"));
        const number = select("numberFormat", T("表示形式", "Number"), [["", T("ユーザー定義", "Custom")]].concat(NUMBER_FORMATS, [["more", T("その他の表示形式…", "More Number Formats…")]]), "numberformat");
        number.addEventListener("change", () => {
            if (number.value === "more") {
                showTools();
                openCellPane("number");
                return;
            }
            if (number.value) format({ numberFormat: number.value });
            focusGrid();
        });
        row(numberRows);
        button("currency", { icon: "currency", title: T("通貨表示形式", "Accounting Number Format"), edits: true, act: () => format({ numberFormat: "¥#,##0" }) });
        button("percent", { icon: "percent", title: T("パーセント スタイル", "Percent Style"), edits: true, act: () => format({ numberFormat: "0%" }) });
        button("comma", { icon: "comma", title: T("桁区切りスタイル", "Comma Style"), edits: true, act: () => format({ numberFormat: "#,##0" }) });
        sep();
        const decimals = (up) => {
            if (!sel) return;
            const code = stepDecimals(numberCodeAt(sel.ar, sel.ac)[0] || "General", up);
            if (code) format({ numberFormat: code });
        };
        button("decUp", { icon: "decUp", title: T("小数点以下の表示桁数を増やす", "Increase Decimal"), edits: true, act: () => decimals(true) });
        button("decDown", { icon: "decDown", title: T("小数点以下の表示桁数を減らす", "Decrease Decimal"), edits: true, act: () => decimals(false) });

        group(home, T("スタイル", "Style"));
        button("condFormat", {
            icon: "condFormat",
            label: T("条件付き\n書式", "Conditional\nFormatting"),
            large: true,
            cls: "two",
            edits: true,
            menu: (anchor) => {
                // As Excel's: the kinds of rules, each a submenu.
                const pop = openPop(anchor, "condmenu");
                const ask = (sub, label, o) => item(sub, label, () => askCond(Object.assign({ title: label.replace(/…$/, "") }, o)));
                // "その他のルール…": "新しい書式ルール", the kind of the submenu chosen.
                const more = (sub, o) => {
                    sub.appendChild(el("hr"));
                    item(sub, T("その他のルール…", "More Rules…"), () => askCond(o));
                };
                const swatch = (where, title, html, act) => {
                    const b = where.appendChild(el("button", "condswatch"));
                    b.type = "button";
                    b.title = title;
                    b.innerHTML = html;
                    b.addEventListener("click", () => {
                        closeMenu();
                        closeOpen();
                        focusGrid();
                        act();
                    });
                    return b;
                };
                const grid = (sub, title, columns) => {
                    if (title) sub.appendChild(el("div", "subhead", title));
                    const g = sub.appendChild(el("div", "condgrid"));
                    g.style.gridTemplateColumns = `repeat(${columns}, auto)`;
                    return g;
                };
                subMenu(pop, T("セルの強調表示ルール", "Highlight Cells Rules"), (sub) => {
                    ask(sub, T("指定の値より大きい…", "Greater Than…"), { kind: "cellIs", operator: "greaterThan", prompt: T("次の値より大きいセルを書式設定:", "Format cells that are GREATER THAN:") });
                    ask(sub, T("指定の値より小さい…", "Less Than…"), { kind: "cellIs", operator: "lessThan", prompt: T("次の値より小さいセルを書式設定:", "Format cells that are LESS THAN:") });
                    ask(sub, T("指定の範囲内…", "Between…"), { kind: "cellIs", operator: "between", prompt: T("次の値の間にあるセルを書式設定:", "Format cells that are BETWEEN:") });
                    ask(sub, T("指定の値に等しい…", "Equal To…"), { kind: "cellIs", operator: "equal", prompt: T("次の値に等しいセルを書式設定:", "Format cells that are EQUAL TO:") });
                    ask(sub, T("文字列…", "Text that Contains…"), { kind: "text", prompt: T("次の文字列を含むセルを書式設定:", "Format cells that contain the text:") });
                    ask(sub, T("日付…", "A Date Occurring…"), { kind: "timePeriod", prompt: T("次の日付を含むセルを書式設定:", "Format cells that contain a date occurring:") });
                    ask(sub, T("重複する値…", "Duplicate Values…"), { kind: "duplicateValues", prompt: T("次の値を含むセルを書式設定:", "Format cells that contain:") });
                    more(sub, { startKind: "contains" });
                });
                subMenu(pop, T("上位/下位ルール", "Top/Bottom Rules"), (sub) => {
                    ask(sub, T("上位 10 項目…", "Top 10 Items…"), { kind: "top10", prompt: T("上位に入るセルを書式設定（項目数）:", "Format cells that rank in the TOP (items):") });
                    ask(sub, T("上位 10%…", "Top 10%…"), { kind: "top10", percent: true, prompt: T("上位に入るセルを書式設定（%）:", "Format cells that rank in the TOP (%):") });
                    ask(sub, T("下位 10 項目…", "Bottom 10 Items…"), { kind: "top10", bottom: true, prompt: T("下位に入るセルを書式設定（項目数）:", "Format cells that rank in the BOTTOM (items):") });
                    ask(sub, T("下位 10%…", "Bottom 10%…"), { kind: "top10", bottom: true, percent: true, prompt: T("下位に入るセルを書式設定（%）:", "Format cells that rank in the BOTTOM (%):") });
                    ask(sub, T("平均より上…", "Above Average…"), { kind: "aboveAverage", prompt: T("選択範囲の平均値より上のセルを書式設定:", "Format cells that are ABOVE AVERAGE for the selected range:") });
                    ask(sub, T("平均より下…", "Below Average…"), { kind: "aboveAverage", below: true, prompt: T("選択範囲の平均値より下のセルを書式設定:", "Format cells that are BELOW AVERAGE for the selected range:") });
                    more(sub, { startKind: "top10" });
                });
                pop.appendChild(el("hr"));
                subMenu(pop, T("データ バー", "Data Bar"), (sub) => {
                    let g = grid(sub, T("塗りつぶし (グラデーション)", "Gradient Fill"), 3);
                    for (const [color, name] of COND_BARS) swatch(g, T(`${name}のデータ バー`, `${name} Data Bar`), `<span class="bar" style="background:linear-gradient(to right, ${color}, #fff);border-color:${color}"></span>`, () => postCond({ type: "dataBar", colors: [color] })).dataset.bar = color;
                    sub.appendChild(el("hr"));
                    g = grid(sub, T("塗りつぶし (単色)", "Solid fill"), 3);
                    for (const [color, name] of COND_BARS) swatch(g, T(`${name}のデータ バー (単色)`, `${name} Data Bar (Solid Fill)`), `<span class="bar" style="background:${color}"></span>`, () => postCond({ type: "dataBar", colors: [color], solid: true })).dataset.solid = color;
                    more(sub, { startKind: "scale", startStyle: "dataBar" });
                });
                subMenu(pop, T("カラー スケール", "Color Scales"), (sub) => {
                    const g = grid(sub, null, 4);
                    for (const [lo, mid, hi, name] of COND_SCALES) {
                        const colors = mid ? [lo, mid, hi] : [lo, hi];
                        // (The menu shows the greatest first, the scale is written from the least.)
                        swatch(g, T(`${name}のカラー スケール`, `${name} Color Scale`), `<span class="scale" style="background:linear-gradient(to bottom, ${colors.join(", ")})"></span>`, () => postCond({ type: "colorScale", colors: colors.slice().reverse() })).dataset.scale = colors.join(" ");
                    }
                    more(sub, { startKind: "scale", startStyle: "colorScale2" });
                });
                subMenu(pop, T("アイコン セット", "Icon Sets"), (sub) => {
                    // (As Excel's, in its groups, the greatest first.)
                    for (const [title, sets] of COND_ICON_MENU) {
                        const g = grid(sub, title, 2);
                        for (const set of sets) swatch(g, iconName(set), iconsHtml(set, true), () => postCond({ type: "iconSet", icons: set })).dataset.icons = set;
                    }
                    more(sub, { startKind: "scale", startStyle: "iconSet" });
                });
                pop.appendChild(el("hr"));
                item(pop, T("新しいルール…", "New Rule…"), () => askCond());
                subMenu(pop, T("ルールのクリア", "Clear Rules"), (sub) => {
                    item(sub, T("選択したセルからルールをクリア", "Clear Rules from Selected Cells"), () => clearCond(false));
                    item(sub, T("シート全体からルールをクリア", "Clear Rules from Entire Sheet"), () => clearCond(true));
                });
                item(pop, T("ルールの管理…", "Manage Rules…"), () => manageCond());
            },
        });

        group(home, T("セル", "Cell"));
        stack();
        button("insert", {
            icon: "insert",
            label: T("挿入", "Insert"),
            showLabel: true,
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "inserts");
                item(pop, T("セルの挿入…", "Insert Cells…"), () => insertOrDelete(true), "Ctrl++");
                item(pop, T("シートの行を挿入", "Insert Sheet Rows"), () => structure(true, "rows"));
                item(pop, T("シートの列を挿入", "Insert Sheet Columns"), () => structure(true, "cols"));
            },
        });
        button("delete", {
            icon: "delete",
            label: T("削除", "Delete"),
            showLabel: true,
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "deletes");
                item(pop, T("セルの削除…", "Delete Cells…"), () => insertOrDelete(false), "Ctrl+-");
                item(pop, T("シートの行を削除", "Delete Sheet Rows"), () => structure(false, "rows"));
                item(pop, T("シートの列を削除", "Delete Sheet Columns"), () => structure(false, "cols"));
            },
        });
        button("cellFormat", {
            icon: "cellFormat",
            label: T("書式", "Formats"),
            showLabel: true,
            edits: true,
            menu: (anchor) => {
                // (As Excel's ホーム > 書式.)
                const pop = openPop(anchor, "cellformats");
                const sheet = view && view.sheet;
                head(pop, T("セルのサイズ", "Cell Size"));
                item(pop, T("行の高さ…", "Row Height…"), () => askSize(false));
                item(pop, T("行の高さの自動調整", "AutoFit Row Height"), () => autofitSel(false));
                item(pop, T("列の幅…", "Column Width…"), () => askSize(true));
                item(pop, T("列の幅の自動調整", "AutoFit Column Width"), () => autofitSel(true));
                item(pop, T("既定の幅…", "Default Width…"), askStandardWidth);
                head(pop, T("表示設定", "Visibility"));
                subMenu(pop, T("非表示/再表示", "Hide & Unhide"), (sub) => {
                    item(sub, T("行を表示しない", "Hide Rows"), () => hideWhole(false, true));
                    item(sub, T("列を表示しない", "Hide Columns"), () => hideWhole(true, true));
                    item(sub, T("シートを表示しない", "Hide Sheet"), () => sheet && hideSheet(sheet));
                    sub.appendChild(el("hr"));
                    item(sub, T("行の再表示", "Unhide Rows"), () => hideWhole(false, false));
                    item(sub, T("列の再表示", "Unhide Columns"), () => hideWhole(true, false));
                    item(sub, T("シートの再表示…", "Unhide Sheet…"), askUnhideSheets).disabled = !data.sheets.some(unhidable);
                });
                head(pop, T("シートの整理", "Organize Sheets"));
                item(pop, T("シート名の変更", "Rename Sheet"), () => {
                    const b = [...$("tabs").children].find((t) => t.sheet === sheet);
                    if (b) renameTab(b);
                });
                item(pop, T("シートの移動またはコピー…", "Move or Copy Sheet…"), () => sheet && askMoveOrCopy(sheet));
                subMenu(pop, T("シート見出しの色", "Tab Color"), (sub) => {
                    sub.classList.add("colors");
                    fillColors(sub, "tab", T("色なし", "No Color"), (color) => sheet && postEdit([{ op: "tabColor", sheet: sheet.name, color }]));
                });
                item(pop, T("シートの設定…", "Sheet Settings…"), () => openSheetPane("general"));
                head(pop, T("保護", "Protection"));
                if (sheet && sheet.protection) item(pop, T("シート保護の解除…", "Unprotect Sheet…"), () => askUnprotect(sheet));
                else item(pop, T("シートの保護…", "Protect Sheet…"), () => sheet && askProtect(sheet));
                const lock = item(pop, T("セルのロック", "Lock Cell"), toggleLock);
                lock.classList.add("chk");
                lock.classList.toggle("on", cellLocked());
                lock.disabled = !!(sheet && sheet.protection);
                const show = item(pop, T("ロックされたセルを表示", "Show Locked Cells"), () => showLockedCells(!showLocked));
                show.classList.add("chk");
                show.classList.toggle("on", showLocked);
                item(pop, T("セルの書式設定…", "Format Cells…"), () => openCellPane("number"), "Ctrl+1");
            },
        });

        group(home, T("編集", "Editing"));
        stack();
        button("fillDown", {
            icon: "fillDown",
            label: T("フィル", "Fill"),
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "fills");
                item(pop, T("下方向へコピー", "Down"), () => fill("down"), "Ctrl+D");
                item(pop, T("右方向へコピー", "Right"), () => fill("right"), "Ctrl+R");
            },
        });
        button("clear", {
            icon: "clear",
            label: T("クリア", "Clear"),
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "clears");
                item(pop, T("すべてクリア", "Clear All"), () => {
                    if (sel && view) postEdit(allAreas().flatMap((a) => [{ op: "clear", sheet: view.sheet.name, range: rangeText(a) }, { op: "clearFormats", sheet: view.sheet.name, range: areaText(a) }]));
                });
                item(pop, T("書式のクリア", "Clear Formats"), clearFormats);
                item(pop, T("数式と値のクリア", "Clear Contents"), clearSel, "Delete");
            },
        });
        stack();
        button("sortFilter", {
            icon: "sortFilter",
            label: T("並べ替えとフィルター", "Sort & Filter"),
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "sorts");
                item(pop, T("昇順", "Sort Ascending"), () => sortBy(false));
                item(pop, T("降順", "Sort Descending"), () => sortBy(true));
                item(pop, T("ユーザー設定の並べ替え…", "Custom Sort…"), askSort);
                pop.appendChild(el("hr"));
                item(pop, T("フィルター", "Filter"), toggleFilter, "Ctrl+Shift+L").classList.toggle("on", !!(view && view.sheet.filter));
                item(pop, T("クリア", "Clear"), clearFilters).disabled = !(view && (view.sheet.advancedFilter || (view.sheet.filter && Object.keys(view.sheet.filterColumns || {}).length)));
            },
        });
        button("findSelect", {
            icon: "find",
            label: T("検索と選択", "Find & Select"),
            menu: (anchor) => {
                const pop = openPop(anchor, "finds");
                item(pop, T("検索…", "Find…"), () => openFind(false), "Ctrl+F");
                if (editable) item(pop, T("置換…", "Replace…"), () => openFind(true), "Ctrl+H");
                item(pop, T("ジャンプ…", "Go To…"), askGoTo, "Ctrl+G");
            },
        });

        // ---- 挿入
        const insertTab = tab("insert", T("挿入", "Insert"));
        group(insertTab, T("テーブル", "Tables"));
        button("table", { icon: "table", label: T("テーブル", "Tables"), large: true, title: T("テーブル（Ctrl+T）: データの範囲をテーブルにします", "Table (Ctrl+T): makes a table of the range of data"), edits: true, act: askTable });
        button("pivot", { icon: "pivot", label: T("ピボットテーブル", "PivotTable"), large: true, title: T("ピボットテーブル: データの範囲やテーブルを集計するピボットテーブルを作成します", "PivotTable: makes a PivotTable that sums up a range of data or a table"), edits: true, act: askPivot });
        group(insertTab, T("図", "Illustrations"));
        button("picture", { icon: "picture", label: T("画像", "Pictures"), large: true, title: T("画像: ファイルの画像（PNG・JPEG・GIF・BMP）をアクティブなセルの位置に挿入します（画像の貼り付けでも挿入できます）", "Pictures: inserts a picture file (PNG, JPEG, GIF, BMP) at the active cell (pasting a picture inserts it too)"), edits: true, act: askPicture });
        button("shapes", {
            icon: "shapes",
            label: T("図形", "Shapes"),
            large: true,
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "shapes");
                for (const [title, list] of SHAPE_GROUPS) {
                    head(pop, title);
                    const row = pop.appendChild(el("div", "shaperow"));
                    for (const [kind, name, path] of list) {
                        const b = row.appendChild(el("button", "shapebtn"));
                        b.type = "button";
                        b.title = name;
                        b.dataset.shape = kind;
                        b.innerHTML = `<svg viewBox="0 0 20 20" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true">${path}</svg>`;
                        b.addEventListener("click", () => {
                            closeMenu();
                            closeOpen();
                            startDrawing(kind);
                        });
                    }
                }
            },
        });
        group(insertTab, T("グラフ", "Charts"));
        button("chart", {
            icon: "chart",
            label: T("グラフ", "Charts"),
            large: true,
            edits: true,
            title: T("グラフ: 選択したセル（セルが 1 つならその周りのデータ）のグラフを挿入します", "Charts: inserts a chart of the selected cells (of one cell: the data around it)"),
            menu: (anchor) => chartMenu(openPop(anchor, "charts"), insertChart, null),
        });
        // The controls of a sheet (Excel's 開発 > 挿入): their events are in the sheet's file.
        group(insertTab, T("コントロール", "Control"));
        button("controlInsert", {
            icon: "controls",
            label: T("コントロール", "Control"),
            large: true,
            cls: "two",
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "shapes");
                // A row of buttons a group: [heading, controls, what is drawn, what the tip adds].
                const groups = [
                    [T("フォーム コントロール", "Form Controls"), FORM_CONTROLS, "control", T("フォーム コントロール", "Form Controls")],
                    [T("ActiveX コントロール", "ActiveX Controls"), ACTIVEX_CONTROLS, "activeX", T("ActiveX コントロール。イベントはシートのファイルの @on で受け取ります", "ActiveX controls. Their events are received with @on in the sheet's file")],
                ];
                for (const [heading, list, how, tip] of groups) {
                    head(pop, heading);
                    const row = pop.appendChild(el("div", "shaperow"));
                    for (const [kind, name, path] of list) {
                        const b = row.appendChild(el("button", "shapebtn"));
                        b.type = "button";
                        b.title = T(`${name}（${tip}）`, `${name} (${tip})`);
                        b.dataset.control = `${how}:${kind}`;
                        b.innerHTML = `<svg viewBox="0 0 20 20" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true">${path}</svg>`;
                        b.addEventListener("click", () => {
                            closeMenu();
                            closeOpen();
                            startDrawing(`${how}:${kind}`);
                        });
                    }
                }
            },
        });
        group(insertTab, T("テキスト", "Text"));
        button("textBox", { icon: "textBox", label: T("テキスト\nボックス", "Text\nBox"), large: true, cls: "two", title: T("テキスト ボックス: シートをドラッグして描きます", "Text Box: drag on the sheet to draw it"), edits: true, act: () => startDrawing("textBox") });
        group(insertTab, T("リンク", "Link"));
        button("link", { icon: "link", label: T("リンク", "Link"), large: true, title: T("リンク（Ctrl+K）: Web ページ・ファイル・ブック内の場所へのハイパーリンクを挿入します", "Link (Ctrl+K): inserts a hyperlink to a web page, a file or a place in the workbook"), edits: true, act: askLink });
        group(insertTab, T("メモ", "Notes"));
        button("note", {
            icon: "note",
            label: T("メモ", "Notes"),
            large: true,
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "notes");
                const has = !!(sel && noteAt(sel.ar, sel.ac));
                item(pop, has ? T("メモの編集", "Edit Note") : T("新しいメモ", "New Note"), askNote, "Shift+F2");
                item(pop, T("メモの削除", "Delete Note"), removeNote).disabled = !(sel && view && notesIn());
            },
        });
        group(insertTab, T("記号と特殊文字", "Symbols and Special Characters"));
        button("symbol", { icon: "symbol", label: T("記号と\n特殊文字", "Symbols &\nSpecial Characters"), large: true, cls: "two", title: T("記号と特殊文字: 入力中のセル（またはアクティブなセル）に記号を入力します", "Symbols & Special Characters: enters a symbol into the cell being edited (or the active cell)"), edits: true, keepEntry: true, act: askSymbol });

        // ---- ページ レイアウト
        const layoutTab = tab("layout", T("ページ レイアウト", "Page Layout"));
        group(layoutTab, T("ページ設定", "Page Setup"));
        launcher(T("ページ設定: 用紙・余白・ヘッダーとフッター・印刷タイトルなど、印刷の設定をまとめて行います", "Page Setup: the paper, the margins, the header and footer, the print titles and the other settings of printing"), () => askPageSetup("page"));
        button("margins", {
            icon: "margins",
            label: T("余白", "Margins"),
            large: true,
            edits: true,
            title: T("余白: 印刷するページの余白を設定します", "Margins: sets the margins of the printed pages"),
            menu: (anchor) => {
                const pop = openPop(anchor, "margins");
                const now = pageOf(view.sheet).margins;
                for (const [key, label, m] of MARGINS) {
                    const text = T(`${label}（上下 ${cm(m[2])} cm、左右 ${cm(m[0])} cm、ヘッダー・フッター ${cm(m[4])} cm）`, `${label} (top and bottom ${cm(m[2])} cm, left and right ${cm(m[0])} cm, header and footer ${cm(m[4])} cm)`);
                    const b = item(pop, text, () => setPage({ margins: key }));
                    if (m.every((x, i) => Math.abs(x - now[i]) < 1e-6)) b.classList.add("on");
                }
                item(pop, T("ユーザー設定の余白…", "Custom Margins…"), () => askPageSetup("margins"));
            },
        });
        button("orientation", {
            icon: "orientation",
            label: T("印刷の\n向き", "Orientation"),
            large: true,
            cls: "two",
            edits: true,
            title: T("印刷の向き: ページを縦にするか横にするかを切り替えます", "Orientation: portrait or landscape pages"),
            menu: (anchor) => {
                const pop = openPop(anchor, "orientations");
                const now = pageOf(view.sheet).orientation === "landscape";
                for (const [value, label] of [["portrait", T("縦", "Portrait")], ["landscape", T("横", "Landscape")]]) {
                    const b = item(pop, label, () => setPage({ orientation: value }));
                    if ((value === "landscape") === now) b.classList.add("on");
                }
            },
        });
        button("paperSize", {
            icon: "paperSize",
            label: T("サイズ", "Size"),
            large: true,
            edits: true,
            title: T("サイズ: 印刷する用紙のサイズを選びます", "Size: the size of the paper"),
            menu: (anchor) => {
                const pop = openPop(anchor, "papers");
                const now = pageOf(view.sheet).paperSize;
                for (const [n, key, label] of PAPERS) {
                    const b = item(pop, label, () => setPage({ paperSize: key }));
                    if (n === now) b.classList.add("on");
                }
                item(pop, T("その他の用紙サイズ…", "More Paper Sizes…"), () => askPageSetup("page"));
            },
        });
        button("printArea", {
            icon: "printArea",
            label: T("印刷範囲", "Print\nArea"),
            large: true,
            edits: true,
            title: T("印刷範囲: 印刷するシートの範囲を設定します", "Print Area: marks the area of the sheet to print"),
            menu: (anchor) => {
                const pop = openPop(anchor, "printareas");
                item(pop, T("印刷範囲の設定", "Set Print Area"), () => setPrintArea(false));
                item(pop, T("印刷範囲のクリア", "Clear Print Area"), () => setPrintArea(true));
            },
        });
        button("pageBreaks", {
            icon: "pageBreaks",
            label: T("改ページ", "Breaks"),
            large: true,
            edits: true,
            title: T("改ページ: 選択したセルの上と左で次のページを始めます", "Breaks: starts a new page above and to the left of the selected cell"),
            menu: (anchor) => {
                const pop = openPop(anchor, "breaks");
                item(pop, T("改ページの挿入", "Insert Page Break"), () => pageBreak("insert")).disabled = !!(sel && sel.ar === 0 && sel.ac === 0);
                item(pop, T("改ページの解除", "Remove Page Break"), () => pageBreak("remove")).disabled = !breakAtActive();
                item(pop, T("すべての改ページを解除", "Reset All Page Breaks"), () => pageBreak("reset")).disabled = !(view && view.sheet.pages && (view.sheet.pages.manualRows.length || view.sheet.pages.manualCols.length));
            },
        });
        button("printTitles", { icon: "printTitles", label: T("印刷\nタイトル", "Print\nTitles"), large: true, cls: "two", edits: true, title: T("印刷タイトル: すべてのページに繰り返して印刷する行と列を設定します", "Print Titles: the rows and columns repeated on every printed page"), act: askPrintTitles });
        group(layoutTab, T("拡大縮小印刷", "Scale to Fit"));
        launcher(T("ページ設定: ページ", "Page Setup: Page"), () => askPageSetup("page"));
        stack();
        const fitOptions = [["0", T("自動", "Automatic")]].concat([1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => [String(n), T(`${n} ページ`, n === 1 ? "1 page" : `${n} pages`)]));
        const fitted = () => {
            const [wide, tall] = [Number(tools.fitWide.value), Number(tools.fitTall.value)];
            setPage(wide || tall ? { fitToPages: { wide, tall } } : { fitToPages: false });
            closeOpen();
            focusGrid();
        };
        const labeled = (text, make) => {
            const was = into;
            into = was.appendChild(el("label", "rfield"));
            into.appendChild(el("span", null, text));
            const made = make();
            into = was;
            return made;
        };
        labeled(T("横:", "Width:"), () => select("fitWide", T("横: 印刷を横何ページに収めるか", "Width: the pages across the printout is shrunk to fit"), fitOptions, "rfit")).addEventListener("change", fitted);
        labeled(T("縦:", "Height:"), () => select("fitTall", T("縦: 印刷を縦何ページに収めるか", "Height: the pages down the printout is shrunk to fit"), fitOptions, "rfit")).addEventListener("change", fitted);
        labeled(T("拡大/縮小:", "Scale:"), () => {
            const input = into.appendChild(el("input", "rfit"));
            Object.assign(input, { type: "number", min: "10", max: "400", step: "5", title: T("拡大/縮小: 印刷する倍率（%）。横・縦が「自動」のときに指定できます", "Scale: the percentage the printout is scaled to, with Width and Height automatic") });
            input.dataset.tool = "printScale";
            if (!editable) input.disabled = true;
            tools.printScale = input;
            into.appendChild(el("span", null, "%"));
            input.addEventListener("change", () => {
                const n = Math.floor(Number(input.value));
                if (n >= 10 && n <= 400) setPage({ scale: n });
                else showPageTools();
                closeOpen();
                focusGrid();
            });
            return input;
        });
        group(layoutTab, T("シートのオプション", "Sheet Options"));
        launcher(T("ページ設定: シート", "Page Setup: Sheet"), () => askPageSetup("sheet"));
        stack();
        into.appendChild(el("div", "rhead", T("枠線", "Gridlines")));
        checkbox("viewGrid", T("表示", "View"), T("セルの間の線を表示します", "Shows the lines between the cells"), (on) => saveView({ gridlines: on }));
        checkbox("printGrid", T("印刷", "Print"), T("セルの間の線を印刷します", "Prints the lines between the cells"), (on) => setPage({ printGridlines: on })).disabled = !editable;
        stack();
        into.appendChild(el("div", "rhead", T("見出し", "Headings")));
        checkbox("viewHeadings", T("表示", "View"), T("行と列の見出しを表示します", "Shows the row and column headings"), (on) => saveView({ headings: on }));
        checkbox("printHeadings", T("印刷", "Print"), T("行と列の見出しを印刷します", "Prints the row and column headings"), (on) => setPage({ printHeadings: on })).disabled = !editable;
        group(layoutTab, T("印刷", "Print"));
        button("printPreview", { icon: "printPreview", label: T("印刷\nプレビュー", "Print\nPreview"), large: true, cls: "two", title: T("印刷プレビュー（Ctrl+P）: 印刷されるページを確認し、印刷します", "Print Preview (Ctrl+P): shows the pages as they are printed, and prints them"), act: () => openPrint() });

        // ---- 数式
        const formulasTab = tab("formulas", T("数式", "Formulas"));
        group(formulasTab, T("ワークシート分析", "Formula Auditing"));
        const f = button("formulas", { icon: "formulas", label: T("数式の表示", "Show Formulas"), large: true, title: T("セルに値ではなく数式を表示します（Ctrl+` / Ctrl+Shift+@）", "Shows formulas instead of values in the cells (Ctrl+` / Ctrl+Shift+@)"), act: () => showFormulas(!formulas) });
        f.id = "formulas";
        f.setAttribute("aria-pressed", "false");
        group(formulasTab, T("定義された名前", "Defined Names"));
        button("nameManager", { icon: "nameManager", label: T("名前の\n管理", "Name\nManager"), large: true, cls: "two", title: T("名前の管理（Ctrl+F3）: ブックの名前の一覧を表示し、新しい名前の作成・編集・削除をします", "Name Manager (Ctrl+F3): lists the names of the workbook, and creates, edits and deletes names"), edits: true, act: () => manageNames() });
        stack();
        button("defineName", { icon: "defineName", label: T("名前の定義", "Define Name"), showLabel: true, title: T("名前の定義: 選択したセル（または値や数式）に名前を付けます", "Define Name: gives a name to the selected cells (or a value or formula)"), edits: true, act: defineName });

        // ---- データ
        const dataTab = tab("data", T("データ", "Data"));
        group(dataTab, T("並べ替えとフィルター", "Sort & Filter"));
        stack();
        button("sortAsc", { icon: "sortAsc", title: T("昇順で並べ替え", "Sort Ascending"), edits: true, act: () => sortBy(false) });
        button("sortDesc", { icon: "sortDesc", title: T("降順で並べ替え", "Sort Descending"), edits: true, act: () => sortBy(true) });
        into = into.parentNode;
        button("sortMore", { icon: "sort", label: T("並べ替え", "Sort"), large: true, title: T("ユーザー設定の並べ替え（複数の列で並べ替える）", "Custom Sort (sort by several columns)"), edits: true, act: askSort });
        button("filter", { icon: "filter", label: T("フィルター", "Filter"), large: true, title: T("フィルター（Ctrl+Shift+L）", "Filter (Ctrl+Shift+L)"), edits: true, act: toggleFilter });
        stack();
        button("filterClear", { icon: "filterClear", label: T("クリア", "Clear"), showLabel: true, title: T("フィルターの条件をすべてクリア", "Clear all filter criteria"), edits: true, act: clearFilters });
        button("advancedFilter", { icon: "advancedFilter", label: T("詳細設定", "Advanced"), showLabel: true, title: T("詳細設定: 検索条件範囲の条件で行を絞り込むか、ほかの場所に抽出します", "Advanced: filters the rows by the criteria of a range, or copies them to another place"), edits: true, act: askAdvancedFilter });
        group(dataTab, T("クエリと接続", "Queries & Connections"));
        button("editLinks", { icon: "editLinks", label: T("リンクの\n編集", "Edit\nLinks"), large: true, cls: "two", title: T("リンクの編集: このブックがリンクしているほかのブックの値を更新し、リンク元を変更し、リンクを解除します", "Edit Links: updates the values from the other workbooks this workbook links to, changes their source, breaks the links"), edits: true, act: () => editLinks() });
        group(dataTab, T("データ ツール", "Data Tools"));
        button("textToColumns", { icon: "textToColumns", label: T("区切り位置", "Text to\nColumns"), large: true, title: T("区切り位置: 1 列の文字列を、コンマ・タブなどの区切り文字や固定の幅で複数の列に分けます", "Text to Columns: splits the text of one column into several columns at delimiters such as commas and tabs, or at fixed widths"), edits: true, act: askTextToColumns });
        button("removeDuplicates", { icon: "removeDuplicates", label: T("重複の\n削除", "Remove\nDuplicates"), large: true, cls: "two", title: T("重複の削除: 選択した列で、前の行と同じ値の行を削除します", "Remove Duplicates: deletes the rows whose values in the columns chosen repeat a row before them"), edits: true, act: askRemoveDuplicates });
        button("validation", {
            icon: "validation",
            label: T("データの\n入力規則", "Data\nValidation"),
            large: true,
            split: true,
            cls: "two",
            title: T("データの入力規則: セルに入力できる値（整数・リスト・日付など）を制限し、入力時メッセージやエラー メッセージを設定します", "Data Validation: limits the values that can be entered into cells (whole numbers, lists, dates, etc.), and sets input and error messages"),
            moreTitle: T("データの入力規則", "Data Validation"),
            edits: true,
            act: askValidation,
            menu: (anchor) => {
                const pop = openPop(anchor, "validations");
                item(pop, T("データの入力規則…", "Data Validation…"), askValidation);
                item(pop, T("無効データのマーク", "Circle Invalid Data"), () => markInvalid(true));
                item(pop, T("入力規則マークのクリア", "Clear Validation Circles"), () => markInvalid(false));
            },
        });
        group(dataTab, T("アウトライン", "Outline"));
        launcher(T("アウトラインの設定: 集計行・集計列をデータの下・右に置くかどうかを設定します", "Outline settings: whether the summary rows and columns are below and to the right of the detail"), askOutlineSettings);
        button("group", {
            icon: "group",
            label: T("グループ化", "Group"),
            large: true,
            split: true,
            edits: true,
            title: T("グループ化（Shift+Alt+→）: 選択した行または列をグループにまとめ、折りたたんだり展開したりできるようにします", "Group (Shift+Alt+Right): groups the selected rows or columns so that they can be collapsed and expanded"),
            moreTitle: T("グループ化", "Group"),
            act: () => groupSel(true),
            menu: (anchor) => {
                const pop = openPop(anchor, "groups");
                item(pop, T("グループ化…", "Group…"), () => groupSel(true), "Shift+Alt+→");
            },
        });
        button("ungroup", {
            icon: "ungroup",
            label: T("グループ\n解除", "Ungroup"),
            large: true,
            split: true,
            cls: "two",
            edits: true,
            title: T("グループ解除（Shift+Alt+←）: 選択した行または列のグループを解除します", "Ungroup (Shift+Alt+Left): ungroups the selected rows or columns"),
            moreTitle: T("グループ解除", "Ungroup"),
            act: () => groupSel(false),
            menu: (anchor) => {
                const pop = openPop(anchor, "groups");
                item(pop, T("グループ解除…", "Ungroup…"), () => groupSel(false), "Shift+Alt+←");
                item(pop, T("アウトラインのクリア", "Clear Outline"), clearOutline).disabled = !(view && view.sheet.outline);
            },
        });
        stack();
        button("showDetail", { icon: "showDetail", label: T("詳細データの表示", "Show Detail"), showLabel: true, title: T("詳細データの表示: 折りたたまれているグループの行・列を表示します", "Show Detail: shows the rows or columns of a collapsed group"), edits: true, act: () => showDetail(true) });
        button("hideDetail", { icon: "hideDetail", label: T("詳細を表示しない", "Hide Detail"), showLabel: true, title: T("詳細を表示しない: グループの行・列を折りたたみます", "Hide Detail: collapses the rows or columns of a group"), edits: true, act: () => showDetail(false) });

        // ---- 校閲
        const reviewTab = tab("review", T("校閲", "Review"));
        group(reviewTab, T("コメント", "Comments"));
        button("newComment", {
            icon: "comment",
            label: T("新しい\nコメント", "New\nComment"),
            large: true,
            cls: "two",
            edits: true,
            title: T("新しいコメント（Ctrl+Shift+F2）: 選択したセルにコメントを付けて、返信でやり取りします（コメントのあるセルでは、セルの横のコメントに返信を書きます）", "New Comment (Ctrl+Shift+F2): adds a comment to the selected cell, to be replied to (on a cell with a comment: writes a reply in the comment beside the cell)"),
            act: askComment,
        });
        button("deleteComment", { icon: "commentDelete", label: T("削除", "Delete"), large: true, edits: true, title: T("コメントの削除: 選択したセルのコメントを返信ごと削除します", "Delete Comment: deletes the comments of the selected cells, with their replies"), act: removeComments });
        stack();
        button("prevComment", { icon: "commentPrev", label: T("前のコメント", "Previous Comment"), showLabel: true, title: T("前のコメント: シートの 1 つ前のコメントのセルを選択します", "Previous Comment: selects the cell of the comment before this one on the sheet"), act: () => stepComment(-1) });
        button("nextComment", { icon: "commentNext", label: T("次のコメント", "Next Comment"), showLabel: true, title: T("次のコメント: シートの次のコメントのセルを選択します", "Next Comment: selects the cell of the next comment on the sheet"), act: () => stepComment(1) });
        into = into.closest(".rcontent");
        button("showComments", { icon: "comments", label: T("コメントの\n表示", "Show\nComments"), large: true, cls: "two", title: T("コメントの表示: シートのすべてのコメントを右のウィンドウに表示します（もう一度押すと閉じます）", "Show Comments: lists all the comments of the sheet in the pane at the right (press again to close it)"), act: toggleComments });
        group(reviewTab, T("メモ", "Notes"));
        button("reviewNote", {
            icon: "note",
            label: T("メモ", "Notes"),
            large: true,
            edits: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "notes");
                const has = !!(sel && noteAt(sel.ar, sel.ac));
                item(pop, has ? T("メモの編集", "Edit Note") : T("新しいメモ", "New Note"), askNote, "Shift+F2");
                item(pop, T("メモの削除", "Delete Note"), removeNote).disabled = !(sel && view && notesIn());
            },
        });
        group(reviewTab, T("保護", "Protect"));
        button("protectSheet", {
            icon: "protectSheet",
            label: T("シートの\n保護", "Protect\nSheet"),
            large: true,
            cls: "two",
            edits: true,
            title: T("シートの保護: ロックしたセルの内容をほかの人が変更できないようにします（保護しているシートでは、保護を解除します）", "Protect Sheet: keeps others from changing the locked cells (on a protected sheet: takes the protection off)"),
            act: () => {
                const sheet = view && view.sheet;
                if (!sheet) return;
                if (sheet.protection) askUnprotect(sheet);
                else askProtect(sheet);
            },
        });
        button("protectBook", {
            icon: "protectBook",
            label: T("ブックの\n保護", "Protect\nWorkbook"),
            large: true,
            cls: "two",
            edits: true,
            title: T("ブックの保護: シートの追加・削除・名前の変更・移動・コピー・非表示など、ブックの構成をほかの人が変更できないようにします（保護しているブックでは、保護を解除します）", "Protect Workbook: keeps others from changing the structure of the workbook, such as adding, deleting, renaming, moving, copying and hiding sheets (on a protected workbook: takes the protection off)"),
            act: askProtectBook,
        });
        tools.protectBook.classList.toggle("on", !!bookProtection);
        tools.protectBook.setAttribute("aria-pressed", String(!!bookProtection));

        // ---- 表示
        const viewTab = tab("view", T("表示", "View"));
        group(viewTab, T("ブックの表示", "Workbook Views"));
        button("normalView", { icon: "normalView", label: T("標準", "Normal"), large: true, title: T("標準: シートを標準の表示で表示します", "Normal: shows the sheet in the normal view"), act: () => saveView({ view: "normal" }) }).dataset.view = "normal";
        button("pageBreakView", { icon: "pageBreakView", label: T("改ページ\nプレビュー", "Page Break\nPreview"), large: true, cls: "two", title: T("改ページ プレビュー: 印刷したときにページが区切られる位置を表示します", "Page Break Preview: shows where the pages break when the sheet is printed"), act: () => saveView({ view: "pageBreakPreview" }) }).dataset.view = "pageBreakPreview";
        button("pageLayoutView", { icon: "pageLayoutView", label: T("ページ\nレイアウト", "Page\nLayout"), large: true, cls: "two", title: T("ページ レイアウト: 印刷されるページの形でシートを表示します。ヘッダーとフッターをクリックして編集できます", "Page Layout: shows the sheet as its printed pages; click the header or the footer to edit it"), act: () => saveView({ view: "pageLayout" }) }).dataset.view = "pageLayout";
        group(viewTab, T("表示", "Show"));
        stack();
        checkbox("showGrid", T("目盛線", "Gridlines"), T("セルの間の線を表示します", "Shows the lines between the cells"), (on) => saveView({ gridlines: on }));
        checkbox("showHeadings", T("見出し", "Headings"), T("行と列の見出しを表示します", "Shows the row and column headings"), (on) => saveView({ headings: on }));
        group(viewTab, T("ズーム", "Zoom"));
        // (And in the status bar, left of the zoom, as Excel's.)
        for (const [mode, name, label] of [
            ["pageBreakPreview", "pageBreakView", T("改ページ プレビュー", "Page Break Preview")],
            ["pageLayout", "pageLayoutView", T("ページ レイアウト", "Page Layout")],
            ["normal", "normalView", T("標準", "Normal")],
        ]) {
            const b = $("zoom").insertBefore(el("button", "viewbtn"), $("zoom").firstChild);
            b.type = "button";
            b.title = label;
            b.dataset.view = mode;
            b.appendChild(icon(name, false));
            b.addEventListener("click", () => {
                saveView({ view: mode });
                focusGrid();
            });
        }
        button("zoomBox", { icon: "zoom", label: T("ズーム", "Zoom"), large: true, act: askZoom });
        button("zoom100", { icon: "zoom100", label: "100%", large: true, title: T("100% に戻す", "Reset to 100%"), act: () => setZoom(100) });
        button("zoomSel", { icon: "zoomSel", label: T("選択範囲に合わせて\n拡大/縮小", "Zoom to\nSelection"), large: true, cls: "two", act: zoomToSelection });
        group(viewTab, T("ウィンドウ", "Window"));
        button("freeze", { icon: "freeze", label: T("ウィンドウ枠の\n固定", "Freeze\nPanes"), large: true, cls: "two", edits: true, menu: (anchor) => openFreeze(anchor) });
        button("split", { icon: "split", label: T("分割", "Split"), large: true, title: T("分割: ウィンドウを選択したセルの上と左で分割します（もう一度押すと分割を解除します）", "Split: splits the window above and to the left of the selected cell (press again to remove the split)"), edits: true, act: () => toggleSplit() });
        // マクロ (RAS on web, as Excel's 表示 > マクロ; コード stands for 開発 > Visual Basic): the page that holds
        // this one lists the macros and shows the code editor.
        if (window.RAS_FILE_MENU && vscode) {
            group(viewTab, T("マクロ", "Macros"));
            button("code", { icon: "code", label: T("コード", "Code"), large: true, title: T("コード: マクロのソースを編集します（Alt+F11）", "Code: edits the sources of the macros (Alt+F11)"), act: () => vscode.postMessage({ type: "shortcut", key: "vbe" }) });
            button("macros", { icon: "macros", label: T("マクロ", "Macros"), large: true, title: T("マクロ: 実行するマクロを一覧から選びます（Alt+F8）", "Macros: chooses a macro to run from the list (Alt+F8)"), act: () => vscode.postMessage({ type: "shortcut", key: "macros" }) });
        }

        // ---- 図形の書式 (shown while a shape, a picture or a chart is selected)
        const shapeTab = tab("shapeFormat", T("図形の書式", "Shape Format"));
        panels.shapeFormat.tab.hidden = true;
        panels.shapeFormat.tab.classList.add("context");
        // (What is chosen is done to each of the objects selected.)
        const onObjs = (changeOf) => () => editSelected(changeOf);
        // 図形の挿入 > 図形の編集: 頂点の編集 (a freeform's).
        group(shapeTab, T("図形の挿入", "Insert Shapes"));
        button("editShape", {
            icon: "editShape",
            label: T("図形の編集", "Edit Shape"),
            showLabel: true,
            menu: (anchor) => {
                const pop = openPop(anchor, "editshape");
                const obj = selectedObj;
                const b = item(pop, T("頂点の編集", "Edit Points"), () => editPoints(obj));
                b.disabled = !canEditPoints(obj) || others.length > 0;
            },
        });
        group(shapeTab, T("図形のスタイル", "Shape Styles"));
        const shapeColor = (key, iconName, label, none, more) => {
            const pick = (color) => {
                if (color) {
                    lastShape[key] = color;
                    const bar = tools[key === "fill" ? "shapeFill" : "shapeLine"].querySelector(".bar");
                    if (bar) bar.style.background = color;
                }
                editSelected((obj) => (key === "fill" ? canFill(obj) : canLine(obj)) && { [key]: color });
            };
            const b = button(key === "fill" ? "shapeFill" : "shapeLine", {
                icon: iconName,
                label,
                showLabel: true,
                title: label,
                moreTitle: T(`${label}の選択`, `Select ${label}`),
                split: true,
                cls: "color",
                act: () => pick(lastShape[key]),
                menu: (anchor) => {
                    openColors(anchor, key, none, pick);
                    if (more) more(menu);
                },
            });
            b.querySelector(".ico").appendChild(el("span", "bar")).style.background = lastShape[key];
        };
        stack();
        shapeColor("fill", "fill", T("図形の塗りつぶし", "Shape Fill"), T("塗りつぶしなし", "No fill"));
        shapeColor("line", "shapeLine", T("図形の枠線", "Shape Outline"), T("枠線なし", "No Border"), (pop) => {
            head(pop, T("太さ", "Weight"));
            for (const w of LINE_WIDTHS) item(pop, `${w} pt`, onObjs((obj) => canLine(obj) && { lineWidth: w }));
        });
        group(shapeTab, T("配置", "Alignment"));
        stack();
        const orderButton = (key, iconName, label, one, all) => {
            button(key, {
                icon: iconName,
                label,
                showLabel: true,
                split: true,
                title: label,
                act: onObjs((obj) => !isControl(obj) && { order: one }),
                menu: (anchor) => {
                    const pop = openPop(anchor, "orders");
                    for (const [how, text] of ORDERS.filter(([how]) => how === one || how === all)) item(pop, text, onObjs((obj) => !isControl(obj) && { order: how }));
                },
            });
        };
        orderButton("forward", "forward", T("前面へ移動", "Bring Forward"), "forward", "front");
        orderButton("backward", "backward", T("背面へ移動", "Send Backward"), "backward", "back");
        button("selectionPane", { icon: "selectionPane", label: T("オブジェクトの選択と表示", "Selection Pane"), showLabel: true, title: T("オブジェクトの選択と表示 (Alt+F10): シートの図形・コントロールの一覧を右に表示し、選択・表示と非表示・順序の変更・名前の変更をします", "Selection Pane (Alt+F10): lists the shapes and controls of the sheet at the right, to select them, show or hide them, change their order and rename them"), act: () => openPane("list") });
        stack();
        button("align", {
            icon: "align",
            label: T("配置", "Alignment"),
            title: T("オブジェクトの配置", "Align"),
            menu: (anchor) => {
                const pop = openPop(anchor, "aligns");
                // (Two or more objects selected: lined up; three or more: spread. The points of
                // a freeform being edited: those selected.)
                const n = pointsEdit ? selectedPoints().length : alignable().length;
                ALIGNS.forEach((group, i) => {
                    if (i) pop.appendChild(el("hr"));
                    for (const [how, iconName, label, title] of group) {
                        const b = item(pop, label, () => alignObjects(how));
                        b.insertBefore(icon(iconName), b.firstChild);
                        b.title = title;
                        b.disabled = n < (how.startsWith("spread") ? 3 : 2);
                    }
                });
                pop.appendChild(el("hr"));
                const snap = item(pop, T("枠線に合わせる", "Snap to Grid"), () => remember({ snapGrid: !saved.snapGrid }));
                snap.insertBefore(icon("snapGrid"), snap.firstChild);
                snap.classList.toggle("on", !!saved.snapGrid);
                snap.setAttribute("aria-pressed", String(!!saved.snapGrid));
                snap.title = T("移動・サイズの変更でセルの枠線に合わせます（Alt を押しながらドラッグしても合わせます）", "Snaps moving and resizing to the cell gridlines (dragging with Alt held down snaps too)");
            },
        });
        button("rotate", {
            icon: "rotate",
            label: T("回転", "Rotation"),
            menu: (anchor) => {
                const pop = openPop(anchor, "rotates");
                item(pop, T("右へ 90 度回転", "Rotate Right 90°"), onObjs((obj) => turnChange(obj, 90)));
                item(pop, T("左へ 90 度回転", "Rotate Left 90°"), onObjs((obj) => turnChange(obj, -90)));
                item(pop, T("上下反転", "Flip Vertical"), onObjs((obj) => flipChange(obj, true)));
                item(pop, T("左右反転", "Flip Horizontal"), onObjs((obj) => flipChange(obj, false)));
                pop.appendChild(el("hr"));
                item(pop, T("その他の回転オプション…", "More Rotation Options…"), () => selectedObj && openPane("format", "rotation"));
            },
        });

        // グラフ: the chart selected (Excel's グラフのデザイン).
        group(shapeTab, T("グラフ", "Chart"));
        tools.chartGroup = into.closest(".rgroup");
        tools.chartGroup.hidden = true;
        button("chartType", {
            icon: "chart",
            label: T("グラフの種類\nの変更", "Change\nChart Type"),
            large: true,
            cls: "two",
            edits: true,
            title: T("グラフの種類の変更: 選択したグラフを別の種類にします（色・フォントなどの書式は新しいグラフのものに戻ります）", "Change Chart Type: makes the selected chart another kind (colors, fonts and other formats go back to those of a new chart)"),
            menu: (anchor) => chartMenu(openPop(anchor, "charts"), (kind) => changeChart({ type: kind }), (chartModel(selectedObj) || {}).type),
        });
        button("chartData", { icon: "chartData", label: T("データの\n選択", "Select\nData"), large: true, cls: "two", edits: true, title: T("データの選択: グラフにするセル範囲と、系列を行・列のどちらにするかを変更します", "Select Data: changes the cells charted, and whether the series are their rows or columns"), act: askChartData });
        stack();
        button("chartTitle", { icon: "chartTitle", label: T("グラフ タイトル", "Chart Title"), showLabel: true, edits: true, menu: (anchor) => chartTitleMenu(openPop(anchor, "charttitles")) });
        button("chartLegend", { icon: "chartLegend", label: T("凡例", "Legend"), showLabel: true, edits: true, menu: (anchor) => chartLegendMenu(openPop(anchor, "chartlegends")) });

        // サイズ: the height and the width (cm, as Excel shows them in Japanese).
        group(shapeTab, T("サイズ", "Size"));
        launcher(T("書式設定: 右に図形・コントロールの書式設定を表示します", "Format: shows the formatting of shapes and controls at the right"), () => openPane("format", "height"));
        button("crop", {
            icon: "crop",
            label: T("トリミング", "Crop"),
            large: true,
            split: true,
            edits: true,
            title: T("トリミング: 画像の周りの不要な部分を隠します。黒いハンドルのドラッグで範囲を、画像のドラッグで見える部分を変えます（Esc か Enter で終わり）", "Crop: hides the parts of a picture you do not need. Drag the black handles to change the area, drag the picture to change what shows in it (Esc or Enter to end)"),
            moreTitle: T("トリミングのオプション", "Crop options"),
            act: () => (cropEdit ? endCrop() : cropPicture(selectedObj)),
            menu: (anchor) => {
                const pop = openPop(anchor, "crops");
                const obj = selectedObj;
                item(pop, T("トリミング", "Crop"), () => (cropEdit ? endCrop() : cropPicture(obj)));
                item(pop, T("トリミングの解除", "Remove Crop"), () => uncropPicture(obj)).disabled = !obj || !obj.crop;
            },
        });
        tools.crop.parentNode.hidden = true;
        stack().classList.add("sizes");
        for (const [key, iconName, label] of [["objHeight", "height", T("図形の高さ", "Shape Height")], ["objWidth", "width", T("図形の幅", "Shape Width")]]) {
            row();
            into.appendChild(icon(iconName)).title = label;
            // (Several selected: each made as high, or as wide.)
            const box = sizeBox(into, label, (cm) => {
                const px = (cm * 96) / 2.54;
                moveObjects(alignable().map((obj) => {
                    const b = boxOfObject(obj.box);
                    return [obj, key === "objHeight" ? { ...b, h: px } : { ...b, w: px }];
                }));
            });
            box.dataset.tool = key;
            tools[key] = box;
            into = into.parentNode;
        }

        // コード: the events of the object selected (in the sheet's file; with a project's workbook).
        group(shapeTab, T("コード", "Code"));
        const ev = button("event", {
            icon: "code",
            label: T("コードの表示", "View Code"),
            large: true,
            cls: "two",
            title: T("選択した図形・コントロールのイベント（クリック・選択など）のコードを開きます。シートのファイルにハンドラーを追加します（図形をダブルクリックすると既定のイベント）", "Opens the code of an event (click, select, etc.) of the selected shape or control. Adds a handler to the sheet's file (double-clicking a shape opens its default event)"),
            menu: (anchor) => {
                const items = eventItems(selectedObj);
                if (!items.length) return;
                const r = anchor.getBoundingClientRect();
                showMenu(r.left, r.bottom + 1, items);
            },
        });
        ev.id = "event";
        ev.disabled = true;
        tools.macroGroup = ev.closest(".rgroup");

        // The mode, at the right end of the tabs (with the project's workbook): 編集 edits the
        // workbook file, 実行 raises the program's events for what is done on the sheet.
        const mode = tabs.appendChild(el("div", "rmode"));
        mode.hidden = true;
        mode.setAttribute("role", "group");
        mode.setAttribute("aria-label", T("モード", "Mode"));
        for (const [key, label, title] of [
            ["edit", T("編集", "Edit"), T("編集モード: ブックのファイルを編集します。図形・コントロールは選択して動かせます（ダブルクリックでイベントのコード）", "Edit mode: edits the workbook's file. Shapes and controls can be selected and moved (double-click for the code of an event)")],
            ["run", T("実行", "Run"), T("実行モード: プログラムを RAS 上で実行し、セルの選択・入力、シートの切り替え、コントロール・図形のクリックでイベントを起こします（ブックのファイルは変えません）", "Run mode: runs the program on RAS. Selecting and entering cells, switching sheets, and clicking controls and shapes raise events (the workbook's file is not changed)")],
        ]) {
            const b = mode.appendChild(el("button", `mode-${key}`));
            b.type = "button";
            b.dataset.mode = key;
            b.title = title;
            b.appendChild(el("span", "mico", key === "run" ? "▶" : "✎"));
            b.appendChild(el("span", null, label));
            b.addEventListener("click", () => askMode(key === "run"));
        }
        tools.modeSwitch = mode;
        // For the workbook's own ribbon (`customRibbon`): its tabs added after these.
        ribbon.api = { tab, show, panels, tabs, closeOpen, shown: () => shown };

        if (!panels[shown] || panels[shown].tab.hidden) shown = "home";
        show(shown, true);
        ribbon.classList.toggle("collapsed", collapsed);
        edges();
        ribbon.showShapeTab = (on) => {
            panels.shapeFormat.tab.hidden = !on;
            if (on && saved.ribbonTab === "shapeFormat" && shown !== "shapeFormat") show("shapeFormat", true);
            if (!on && shown === "shapeFormat") show("home", true);
        };
    }
    // The buttons show the format of the active cell.
    function showTools() {
        if (!tools.bold || !view) return;
        const css = activeCss();
        const cell = (activeTd && activeTd.cell) || {};
        for (const name of ["bold", "italic", "underline", "wrap"]) tools[name].classList.toggle("on", STATE[name](css));
        // While characters are formatted: theirs.
        if (entry && entry.rich && charTarget()) {
            const f = charFont();
            tools.bold.classList.toggle("on", !!f.b);
            tools.italic.classList.toggle("on", !!f.i);
            tools.underline.classList.toggle("on", !!f.u);
            const size = String(f.size || fontOfCss(view.sheet, css).pt);
            if (![...tools.fontSize.options].some((o) => o.value === size)) tools.fontSize.appendChild(el("option", null, size)).value = size;
            tools.fontSize.value = size;
            if (document.activeElement !== tools.fontName) tools.fontName.value = f.name || fontOfCss(view.sheet, css).name;
            return;
        }
        const align = (/text-align:(\w+)/.exec(css) || [])[1];
        for (const a of ["left", "center", "right"]) tools[`align-${a}`].classList.toggle("on", align === a);
        const valign = (/vertical-align:(\w+)/.exec(css) || [])[1];
        for (const a of ["top", "middle", "bottom"]) tools[`valign-${a}`].classList.toggle("on", valign === a);
        const font = fontOfCss(view.sheet, css);
        const size = String(font.pt);
        if (![...tools.fontSize.options].some((o) => o.value === size)) tools.fontSize.appendChild(el("option", null, size)).value = size;
        tools.fontSize.value = size;
        if (document.activeElement !== tools.fontName) tools.fontName.value = font.name;
        const code = (sel ? numberCodeAt(sel.ar, sel.ac)[0] : cell.n) || "General";
        tools.numberFormat.value = NUMBER_FORMATS.some(([c]) => c === code) ? code : "";
        tools.merge.classList.toggle("on", !!sel && single(sel) && mergedIn(sel));
        tools.phonetic.classList.toggle("on", !!sel && phoneticShown(cellOf(sel.ar, sel.ac)));
        tools.filter.classList.toggle("on", !!view.sheet.filter);
        tools.filterClear.disabled = !editable || !(view.sheet.advancedFilter || (view.sheet.filter && Object.keys(view.sheet.filterColumns || {}).length));
        tools.freeze.classList.toggle("on", !!(view.fr || view.fc));
        tools.split.classList.toggle("on", !!view.sheet.split);
        tools.editLinks.disabled = !editable || !(data.externalLinks || []).length;
    }
    makeRibbon();
    setRunMode(runMode);

