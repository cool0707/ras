    // ---- the differences row by row, as GitHub shows a diff: for each sheet, the rows that
    // changed with a few rows around them, the rows deleted (−, red) and inserted (+, green), a
    // changed row as its old line (−) over its new line (+) with the cells that changed marked,
    // the columns inserted and deleted marked in their cells. The rows not shown are folded
    // (⋯, a click shows them). With the grid, one of the two views of a workbook compared
    // (`data.diff`), switched at the top of the list of changes.

    // The rows shown around a changed one.
    const DIFF_CONTEXT = 2;
    // The rows of a sheet drawn at most (the others folded, shown by a click).
    const DIFF_ROWS = 2000;

    let diffView = "grid";
    // The folds opened, by sheet: Set of the first new row of each.
    const diffOpened = new Map();

    // Where the line `x` of the workbook shown was in the one compared with (null: inserted),
    // by the blocks of the axis (`at` of each in the lines of the workbook shown).
    function oldLine(blocks, x) {
        let shift = 0;
        for (const b of blocks) {
            if (b.ins) {
                if (x >= b.at + b.n) shift -= b.n;
                else if (x >= b.at) return null;
            } else if (x >= b.at) shift += b.n;
        }
        return x + shift;
    }

    // What the view of a sheet draws: the cells of both sides by row, the columns.
    function diffModel(sheet) {
        const blocks = lineChanges[sheet.name] || [];
        const rowBlocks = blocks.filter((b) => !b.c);
        const colBlocks = blocks.filter((b) => b.c);
        const added = (data.diff.added || []).includes(sheet.name);
        // The cells of the workbook shown: text by row, then column.
        const now = new Map();
        let maxCol = -1;
        let maxRow = -1;
        for (const c of sheet.cells || []) {
            const t = c.t !== undefined && c.t !== null ? String(c.t) : c.v !== undefined && c.v !== null ? String(c.v) : "";
            if (t === "" && !c.f) continue;
            if (!now.has(c.r)) now.set(c.r, new Map());
            now.get(c.r).set(c.c, { t, f: c.f });
            maxCol = Math.max(maxCol, c.c);
            maxRow = Math.max(maxRow, c.r);
        }
        // The cells changed (by the row and the column shown), as they were.
        const changed = new Map();
        for (const x of changes[sheet.name] || []) {
            const at = parse(x.a);
            if (!at) continue;
            if (!changed.has(at[0])) changed.set(at[0], new Map());
            changed.get(at[0]).set(at[1], x);
            maxCol = Math.max(maxCol, at[1]);
            maxRow = Math.max(maxRow, at[0]);
        }
        // The cells of the lines deleted, by their address in the workbook compared with.
        const gone = new Map();
        for (const b of blocks) if (!b.ins) for (const [a, shown, plain] of b.removed || []) gone.set(a, { t: plain !== undefined ? plain : shown, shown });
        // The columns: those of the workbook shown, with the ones deleted where they were.
        const cols = [];
        const lastCol = Math.max(maxCol, ...colBlocks.filter((b) => b.ins).map((b) => b.at + b.n - 1));
        const deletedBefore = (c) => colBlocks.filter((b) => !b.ins && b.at === c);
        for (let c = 0; c <= lastCol + 1; c++) {
            for (const b of deletedBefore(c)) for (let k = 0; k < b.n; k++) cols.push({ n: null, o: b.from + k });
            if (c <= lastCol) cols.push({ n: c, o: oldLine(colBlocks, c) });
        }
        return { blocks, rowBlocks, colBlocks, added, now, changed, gone, cols, maxRow };
    }

    // The rows of one sheet, as entries in order: `{ kind: "row", r }` (a row of the workbook
    // shown), `{ kind: "del", o }` (a row deleted, by its row in the workbook compared with),
    // `{ kind: "fold", from, to }` (rows not shown).
    function diffEntries(sheet, m) {
        const touched = new Set();
        for (const r of m.changed.keys()) touched.add(r);
        for (const b of m.rowBlocks) if (b.ins) for (let k = 0; k < b.n; k++) touched.add(b.at + k);
        // (A column deleted: the rows that had cells in it, by their row in the workbook shown.)
        const deletedCols = m.colBlocks.filter((b) => !b.ins && (b.removed || []).length);
        if (deletedCols.length) {
            const newOf = new Map();
            const extra = m.rowBlocks.reduce((n, b) => n + b.n, 0);
            for (let r = 0; r <= m.maxRow + extra + 1; r++) {
                const o = oldLine(m.rowBlocks, r);
                if (o !== null) newOf.set(o, r);
            }
            for (const b of deletedCols)
                for (const [a] of b.removed) {
                    const at = parse(a);
                    if (at && newOf.has(at[0])) touched.add(newOf.get(at[0]));
                }
        }
        const opened = diffOpened.get(sheet.name) || new Set();
        const deletedAt = new Map();
        for (const b of m.rowBlocks) if (!b.ins) deletedAt.set(b.at, [...(deletedAt.get(b.at) || []), b]);
        for (const at of deletedAt.keys()) touched.add(Math.min(at, m.maxRow + 1));
        const last = Math.max(m.maxRow, ...[...touched]);
        const shown = new Set();
        for (const r of touched) for (let k = r - DIFF_CONTEXT; k <= r + DIFF_CONTEXT; k++) if (k >= 0 && k <= last) shown.add(k);
        // (The sheet added: every row.)
        if (m.added) for (let r = 0; r <= last; r++) shown.add(r);
        const out = [];
        let fold = null;
        const flush = () => {
            if (fold) out.push({ kind: "fold", from: fold.from, to: fold.to });
            fold = null;
        };
        for (let r = 0; r <= last + 1; r++) {
            for (const b of deletedAt.get(r) || []) {
                flush();
                for (let k = 0; k < b.n; k++) out.push({ kind: "del", o: b.from + k });
            }
            if (r > last) break;
            if (shown.has(r) || [...opened].some((f) => f.from <= r && r <= f.to)) {
                flush();
                out.push({ kind: "row", r });
            } else if (fold) fold.to = r;
            else fold = { from: r, to: r };
        }
        // (Rows after the last one shown are not told.)
        if (fold && fold.to < last) flush();
        return out;
    }

    // The table of one sheet.
    function diffTable(sheet, m) {
        const table = el("table", "dtable");
        const head = table.appendChild(el("thead")).appendChild(el("tr"));
        // The row numbers: in the workbook compared with (前), in the one shown (後).
        head.appendChild(el("th", "dnum", T("前", "Old"))).title = T("比較元（変更前）のブックの行番号", "The row numbers of the first workbook (before)");
        head.appendChild(el("th", "dnum", T("後", "New"))).title = T("表示しているブック（変更後）の行番号", "The row numbers of the workbook shown (after)");
        head.appendChild(el("th", "dsign", ""));
        for (const col of m.cols) {
            const th = head.appendChild(el("th", col.n === null ? "dgone" : col.o === null ? "dnew" : null, col.n === null ? colName(col.o) : colName(col.n)));
            th.title =
                col.n === null
                    ? T(`削除された列（比較元の ${colName(col.o)} 列）`, `A column deleted (column ${colName(col.o)} of the first workbook)`)
                    : col.o === null
                      ? T("挿入された列", "A column inserted")
                      : col.o !== col.n
                        ? T(`比較元の ${colName(col.o)} 列`, `Column ${colName(col.o)} of the first workbook`)
                        : "";
        }
        const body = table.appendChild(el("tbody"));
        let plus = 0,
            minus = 0;
        const line = (cls, oldNo, newNo, sign) => {
            const tr = body.appendChild(el("tr", cls));
            tr.appendChild(el("td", "dnum", oldNo === null ? "" : String(oldNo + 1)));
            const n = tr.appendChild(el("td", "dnum", newNo === null ? "" : String(newNo + 1)));
            if (newNo !== null) {
                n.classList.add("dgo");
                n.title = T("グリッドで表示", "Show in the grid");
                n.addEventListener("click", () => showDiffGrid(sheet.name, `A${newNo + 1}`));
            }
            tr.appendChild(el("td", "dsign", sign));
            return tr;
        };
        const cell = (tr, text, cls, title) => {
            const td = tr.appendChild(el("td", cls || null, text));
            if (title) td.title = title;
            return td;
        };
        for (const e of diffEntries(sheet, m)) {
            if (e.kind === "fold") {
                const tr = body.appendChild(el("tr", "dfold"));
                const td = tr.appendChild(el("td", null, e.from === e.to ? T(`⋯ 行 ${e.from + 1}`, `⋯ Row ${e.from + 1}`) : T(`⋯ 行 ${e.from + 1}〜${e.to + 1}（${e.to - e.from + 1} 行）`, `⋯ Rows ${e.from + 1}–${e.to + 1} (${e.to - e.from + 1} rows)`)));
                td.colSpan = m.cols.length + 3;
                td.title = T("クリックで表示", "Click to show");
                tr.addEventListener("click", () => {
                    const set = diffOpened.get(sheet.name) || new Set();
                    // (At most DIFF_ROWS rows at a time.)
                    set.add({ from: e.from, to: Math.min(e.to, e.from + DIFF_ROWS - 1) });
                    diffOpened.set(sheet.name, set);
                    drawDiffRows(sheet.name);
                });
                continue;
            }
            if (e.kind === "del") {
                minus++;
                const tr = line("ddel", e.o, null, "−");
                for (const col of m.cols) {
                    const was = col.o === null ? null : m.gone.get(address(e.o, col.o));
                    if (col.o === null) cell(tr, "", "dvoid");
                    else cell(tr, was ? was.t : "", null, was ? `${address(e.o, col.o)}: ${was.shown}` : "");
                }
                continue;
            }
            const r = e.r;
            const o = oldLine(m.rowBlocks, r);
            const row = m.now.get(r) || new Map();
            const ch = m.changed.get(r) || new Map();
            // A row inserted (or of a sheet added): its new line only.
            if (o === null || m.added) {
                plus++;
                const tr = line("dadd", null, r, "+");
                for (const col of m.cols) {
                    if (col.n === null) cell(tr, "", "dvoid");
                    else {
                        const c = row.get(col.n);
                        cell(tr, c ? c.t : "", null, c && c.f ? `=${c.f}` : "");
                    }
                }
                continue;
            }
            // The cells changed in place (not those of a column inserted or deleted).
            const inPlace = [...ch.keys()].filter((c) => {
                const col = m.cols.find((x) => x.n === c);
                return col && col.o !== null;
            });
            if (!inPlace.length) {
                // Unchanged (or only its inserted and deleted columns): one line.
                const tr = line(null, o, r, " ");
                for (const col of m.cols) {
                    if (col.n === null) {
                        const was = m.gone.get(address(o, col.o));
                        cell(tr, was ? was.t : "", was ? "dcut" : "dvoid", was ? T(`削除: ${was.shown}`, `Deleted: ${was.shown}`) : "");
                    } else if (col.o === null) {
                        const c = row.get(col.n);
                        cell(tr, c ? c.t : "", c ? "dput" : "dvoid", c && c.f ? `=${c.f}` : "");
                    } else {
                        const c = row.get(col.n);
                        cell(tr, c ? c.t : "", null, c && c.f ? `=${c.f}` : "");
                    }
                }
                continue;
            }
            // Changed: the old line over the new one.
            minus++;
            plus++;
            const before = line("ddel", o, null, "−");
            const after = line("dadd", null, r, "+");
            for (const col of m.cols) {
                if (col.n === null) {
                    const was = m.gone.get(address(o, col.o));
                    cell(before, was ? was.t : "", was ? "dword" : null);
                    cell(after, "", "dvoid");
                    continue;
                }
                const c = row.get(col.n);
                const x = ch.get(col.n);
                if (col.o === null) {
                    cell(before, "", "dvoid");
                    cell(after, c ? c.t : "", c ? "dword" : null);
                } else if (x) {
                    cell(before, x.bt !== undefined ? x.bt : x.before, "dword", x.bf ? `=${x.bf}` : x.from ? T(`比較元の ${x.from}`, `${x.from} of the first workbook`) : "");
                    cell(after, c ? c.t : x.at || "", "dword", c && c.f ? `=${c.f}` : "");
                } else {
                    cell(before, c ? c.t : "", null);
                    cell(after, c ? c.t : "", null);
                }
            }
        }
        return { table, plus, minus };
    }

    // The bar of five squares GitHub draws after the counts.
    function diffBar(plus, minus) {
        const bar = el("span", "dbar");
        const total = plus + minus;
        const green = total ? Math.round((plus / total) * 5) : 0;
        const red = total ? Math.min(5 - green, Math.round((minus / total) * 5)) : 0;
        for (let i = 0; i < 5; i++) bar.appendChild(el("i", i < green ? "g" : i < green + red ? "r" : null));
        return bar;
    }

    // Draws the view (`only`: the section of that sheet alone, after a fold was opened).
    function drawDiffRows(only) {
        let pane = $("diffrows");
        if (!pane) {
            pane = el("div");
            pane.id = "diffrows";
            $("gridbox").after(pane);
        }
        const sheets = data.sheets.filter((s) => (changes[s.name] || []).length || (lineChanges[s.name] || []).length);
        if (only) {
            const sheet = data.sheets.find((s) => s.name === only);
            const old = sheet && pane.querySelector(`section[data-sheet="${CSS.escape(only)}"]`);
            if (old) {
                old.replaceWith(diffSection(sheet));
                return;
            }
        }
        pane.textContent = "";
        // The sheets added, removed and renamed.
        const lines = new Set(Object.values(lineChanges).flatMap((list) => list.map((x) => x.text)));
        const others = data.diff.structure.filter((t) => !lines.has(t));
        if (others.length) {
            const box = pane.appendChild(el("div", "dsummary"));
            for (const t of others) box.appendChild(el("div", /^\+/.test(t) ? "dadd" : /^-/.test(t) ? "ddel" : null, t));
        }
        if (!sheets.length) pane.appendChild(el("div", "dempty", T("セルの違いはありません", "No cells differ")));
        for (const sheet of sheets) pane.appendChild(diffSection(sheet));
    }

    function diffSection(sheet) {
        const box = el("section", "dfile");
        box.dataset.sheet = sheet.name;
        const head = box.appendChild(el("header"));
        const toggle = head.appendChild(el("button", "dtoggle", "▾"));
        toggle.type = "button";
        head.appendChild(el("span", "dname", sheet.name));
        const m = diffModel(sheet);
        const { table, plus, minus } = diffTable(sheet, m);
        const stat = head.appendChild(el("span", "dstat"));
        stat.appendChild(el("span", "dplus", `+${plus}`));
        stat.appendChild(el("span", "dminus", `−${minus}`));
        stat.appendChild(diffBar(plus, minus));
        for (const b of m.blocks) head.appendChild(el("span", "dtag", b.text.replace(/^~ [^:]*: /, "")));
        const wrap = box.appendChild(el("div", "dwrap"));
        wrap.appendChild(table);
        toggle.addEventListener("click", () => {
            wrap.hidden = !wrap.hidden;
            toggle.textContent = wrap.hidden ? "▸" : "▾";
        });
        return box;
    }

    // Switches between the grid and the rows of the differences.
    function setDiffView(mode) {
        diffView = mode;
        remember({ diffView: mode });
        document.body.classList.toggle("diffrows", mode === "rows");
        for (const b of document.querySelectorAll("#side .dview button")) b.setAttribute("aria-pressed", String(b.dataset.mode === mode));
        if (mode === "rows") drawDiffRows();
        else focusGrid();
    }

    // The grid, at a cell (a row of the differences clicked).
    function showDiffGrid(sheetName, a) {
        setDiffView("grid");
        go(sheetName, a);
    }

    // The switch, at the top of the list of changes, and the view the page opens with: the one
    // chosen last, else the rows for workbooks compared (`data.diff.view`, RAS_DIFF_VIEW).
    if (data.diff && $("side") && !$("side").hidden) {
        const head = $("side").querySelector(".diffhead");
        if (head) {
            const sw = el("div", "dview");
            sw.setAttribute("role", "group");
            for (const [mode, label] of [
                ["grid", T("グリッド", "Grid")],
                ["rows", T("行の差分", "Rows")],
            ]) {
                const b = sw.appendChild(el("button", null, label));
                b.type = "button";
                b.dataset.mode = mode;
                b.addEventListener("click", () => setDiffView(mode));
            }
            head.after(sw);
            setDiffView(saved.diffView || data.diff.view || window.RAS_DIFF_VIEW || "grid");
        }
    }
