    // ---- データ > アウトライン: the groups of rows and columns. Left of the row headers and
    // above the column headers, as Excel draws them: the buttons of the levels (1 2 3), a line
    // along each group and, at the row (column) that sums it up, a button that hides (−) or
    // shows (+) its rows. The gutters are outside what the grid scrolls, and follow it.

    // The width of a level in a gutter (px).
    const OL = 16;
    // The outline of one direction of the sheet: the level of a line, the summaries marked
    // collapsed, and its groups ({ lo, hi, depth, summary }): the lines side by side that are at
    // least `depth` deep, summed up by the line after them (before them, with the summaries
    // above or to the left).
    function outlineOf(sheet, columns) {
        const o = sheet.outline;
        const levels = new Map();
        const collapsed = new Set();
        let deepest = 0;
        for (const [i, level, shut] of (o && (columns ? o.cols : o.rows)) || []) {
            if (level) levels.set(i, level);
            if (shut) collapsed.add(i);
            deepest = Math.max(deepest, level);
        }
        const after = !o || (columns ? o.right !== false : o.below !== false);
        const end = columns ? MAXC : MAXR;
        const groups = [];
        for (let depth = 1; depth <= deepest; depth++) {
            let lo = null;
            let hi = null;
            const close = () => {
                if (lo === null) return;
                const summary = after ? hi + 1 : lo - 1;
                groups.push({ lo, hi, depth, summary: summary >= 0 && summary < end ? summary : null });
            };
            for (const [i, level] of levels) {
                if (level < depth) continue;
                if (lo !== null && i === hi + 1) {
                    hi = i;
                    continue;
                }
                close();
                lo = hi = i;
            }
            close();
        }
        return { level: (i) => levels.get(i) || 0, collapsed, deepest, after, groups, end };
    }
    // The group `ShowDetail` of the line `at` is about (as Excel takes it): the lines `at` sums
    // up, else those of the group it is in; null for a line in no group that sums none up.
    function detailGroup(o, at) {
        const sums = (line) => o.groups.filter((g) => g.summary === line && g.depth === o.level(line) + 1)[0] || null;
        const own = sums(at);
        if (own) return own;
        const depth = o.level(at);
        if (!depth) return null;
        const inside = o.groups.find((g) => g.depth === depth && g.lo <= at && at <= g.hi);
        return inside && inside.summary !== null ? sums(inside.summary) : null;
    }

    // The gutters of the sheet drawn: again when its rows or columns move, or its zoom changes.
    function placeOutline(v) {
        const sheet = v.sheet;
        const z = v.zoom || 1;
        const head = [v.table.tHead.offsetHeight * z, v.head * z];
        const boxes = [$("olrows"), $("olcols")];
        v.outline = [outlineOf(sheet, false), outlineOf(sheet, true)];
        $("olcorner").hidden = !(v.outline[0].deepest && v.outline[1].deepest);
        v.outline.forEach((o, n) => {
            const columns = n === 1;
            const box = boxes[n];
            box.textContent = "";
            box.hidden = !o.deepest;
            if (!o.deepest) return;
            // Along the gutter (`at`, `long`) and across it (`side`, `thick`).
            const [at, long, side, thick] = columns ? ["left", "width", "top", "height"] : ["top", "height", "left", "width"];
            box.style[thick] = `${(o.deepest + 1) * OL + 4}px`;
            box.style[long] = "";
            // The buttons of the levels, beside the headers.
            const levels = box.appendChild(el("div", "ollevels"));
            levels.style[long] = `${head[n]}px`;
            for (let level = 1; level <= o.deepest + 1; level++) {
                const b = levels.appendChild(el("button", "ollevel", String(level)));
                b.type = "button";
                b.title = T(`レベル ${level} まで表示します`, `Shows the detail down to level ${level}`);
                b.style[side] = `${(level - 1) * OL + 2}px`;
                b.disabled = !editable;
                b.addEventListener("click", () => {
                    postEdit([{ op: "outline", sheet: sheet.name, [columns ? "columnLevels" : "rowLevels"]: level }]);
                    focusGrid();
                });
            }
            // The lines and buttons of the groups: those of the lines frozen stay, the others
            // move as the grid is scrolled.
            const lane = box.appendChild(el("div", "ollane"));
            lane.style[at] = `${head[n]}px`;
            const moving = lane.appendChild(el("div", "olmoving"));
            const frozen = lane.appendChild(el("div", "olfrozen"));
            const nfrozen = columns ? v.fc : v.fr;
            const drawn = (i) => (columns ? v.ths.has(i) : v.trs.has(i));
            // Where a line starts and how long it is, from the end of the headers (screen px).
            const start = (i) => (i < nfrozen ? (columns ? v.lefts[i] + v.head : v.tops[i]) : columns ? columnLeft(v, i) : rowTop(v, i)) * z - head[n];
            const size = (i) => (columns ? width(sheet, i) : height(sheet, i)) * z;
            if (nfrozen) frozen.style[long] = `${start(nfrozen - 1) + size(nfrozen - 1)}px`;
            const last = (columns ? v.ncols : v.nrows) - 1;
            for (const g of o.groups) {
                if (g.lo > last) continue;
                const layer = g.hi < nfrozen ? frozen : moving;
                const across = (g.depth - 1) * OL + 2;
                let first = g.lo;
                while (first <= g.hi && first <= last && !drawn(first)) first++;
                let end = Math.min(g.hi, last);
                while (end >= first && !drawn(end)) end--;
                const open = first <= end;
                const shown = g.summary !== null && g.summary <= last && drawn(g.summary);
                if (open) {
                    // From the end away from the summary to the button (to the other end
                    // without one).
                    let [a, b] = [start(first), start(end) + size(end)];
                    if (shown && o.after) b = start(g.summary) + size(g.summary) / 2;
                    else if (shown) a = start(g.summary) + size(g.summary) / 2;
                    const line = layer.appendChild(el("div", `olline${o.after ? "" : " before"}`));
                    line.style[at] = `${a}px`;
                    line.style[long] = `${Math.max(0, b - a)}px`;
                    line.style[side] = `${across + 6}px`;
                }
                if (!shown) continue;
                const b = (g.summary < nfrozen ? frozen : moving).appendChild(el("button", "olbtn", open ? "−" : "+"));
                b.type = "button";
                b.title = open ? T("詳細を表示しない", "Hide Detail") : T("詳細データの表示", "Show Detail");
                b.style[at] = `${start(g.summary) + size(g.summary) / 2 - 6.5}px`;
                b.style[side] = `${across}px`;
                b.disabled = !editable;
                b.addEventListener("click", () => {
                    toggleDetail(sheet, columns, o, g, !open);
                    focusGrid();
                });
            }
        });
        followOutline();
    }
    // The gutters follow the grid as it is scrolled.
    function followOutline() {
        const g = $("grid");
        const [rows, cols] = [$("olrows").querySelector(".olmoving"), $("olcols").querySelector(".olmoving")];
        if (rows) rows.style.transform = `translateY(${-g.scrollTop}px)`;
        if (cols) cols.style.transform = `translateX(${-g.scrollLeft}px)`;
    }
    const lineRange = (columns, lo, hi) => (columns ? `${colName(lo)}:${colName(hi)}` : `${lo + 1}:${hi + 1}`);
    // The button of a group: its lines hidden, or shown again. (A group whose lines were hidden
    // or shown without its summary being marked so is hidden and shown as rows and columns are.)
    function toggleDetail(sheet, columns, o, g, show) {
        if (g.summary !== null && o.collapsed.has(g.summary) === show && detailGroup(o, g.summary) === g) {
            postEdit([{ op: "outline", sheet: sheet.name, range: lineRange(columns, g.summary, g.summary), show }]);
        } else postEdit([{ op: "hide", sheet: sheet.name, range: lineRange(columns, g.lo, g.hi), hidden: !show }]);
    }

    // グループ化 / グループ解除: of whole rows or columns selected; of cells, the rows or the
    // columns as the dialog asks (Excel's).
    function groupSel(on) {
        if (!editable || busy || !sel || !view || !oneArea()) return;
        if (entry) commit(null);
        const sheet = view.sheet.name;
        const post = (columns) => postEdit([{ op: on ? "group" : "ungroup", sheet, range: columns ? wholeCols() : wholeRows() }]);
        if (sel.kind === "rows" || sel.kind === "cols") {
            post(sel.kind === "cols");
            return;
        }
        const form = openDialog(on ? T("グループ化", "Group") : T("グループ解除", "Ungroup"), "groupdlg");
        const pick = (value, text, checked) => {
            const line = form.appendChild(el("label", "radio"));
            const radio = line.appendChild(el("input"));
            radio.type = "radio";
            radio.name = "lines";
            radio.value = value;
            radio.checked = checked;
            line.appendChild(document.createTextNode(text));
            return radio;
        };
        const rows = pick("rows", T("行", "Rows"), true);
        pick("cols", T("列", "Columns"), false);
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const columns = !rows.checked;
            closeDialog();
            post(columns);
        });
        rows.focus();
    }
    // 詳細データの表示 / 詳細を表示しない: of the group the active cell's row sums up or is in
    // (else its column's).
    function showDetail(show) {
        if (!editable || busy || !sel || !view) return;
        if (entry) commit(null);
        const sheet = view.sheet;
        const pick = (columns) => {
            const g = detailGroup(outlineOf(sheet, columns), columns ? sel.ac : sel.ar);
            return g && { columns, g };
        };
        const hit = (sel.kind !== "cols" && pick(false)) || (sel.kind !== "rows" && pick(true));
        if (!hit) {
            showError(T("アクティブ セルの行・列には、表示・非表示を切り替えられる詳細データがありません。グループの中のセルか、集計行・集計列のセルを選択してください。", "The row and column of the active cell have no detail to show or hide. Select a cell inside a group, or in its summary row or column."));
            return;
        }
        postEdit([{ op: "outline", sheet: sheet.name, range: lineRange(hit.columns, hit.g.summary, hit.g.summary), show }]);
    }
    function clearOutline() {
        if (!editable || busy || !sel || !view) return;
        const op = { op: "outline", sheet: view.sheet.name, clear: true };
        // (Of one cell: of the sheet, as in Excel.)
        if (!single(sel) && sel.kind !== "all" && oneArea()) op.range = areaText(sel);
        postEdit([op]);
    }
    // The dialog of アウトライン (its launcher): where the summaries are.
    function askOutlineSettings() {
        if (!editable || busy || !view) return;
        const sheet = view.sheet;
        const o = sheet.outline || {};
        const form = openDialog(T("設定", "Settings"), "outlinedlg");
        form.appendChild(el("div", "lbl", T("集計の位置", "Direction")));
        const below = check(form, T("集計行をデータの下に置く", "Summary rows below detail"), o.below !== false);
        const right = check(form, T("集計列をデータの右に置く", "Summary columns to right of detail"), o.right !== false);
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            if (below.checked !== (o.below !== false) || right.checked !== (o.right !== false)) postEdit([{ op: "outline", sheet: sheet.name, summaryBelow: below.checked, summaryRight: right.checked }]);
        });
        below.focus();
    }
