    // ---- the widths of columns and the heights of rows: the edges of the headers

    // How near an edge of a header the mouse takes it (px).
    const EDGE = 4;
    let resizing = null;
    const guide = el("div", "guide");
    const sizeTip = el("div", "sizetip");
    // The edge of a header under the mouse: { cols, index } (the column or row before the edge).
    function edgeOf(e) {
        if (!editable || !view || busy) return null;
        const th = e.target.closest && e.target.closest("th");
        if (!th || !view.table.contains(th) || (th.r === undefined && th.c === undefined)) return null;
        const b = th.getBoundingClientRect();
        if (th.c !== undefined) {
            if (b.right - e.clientX <= EDGE) return { cols: true, index: th.c, th };
            const i = view.cols.indexOf(th.c);
            if (e.clientX - b.left <= EDGE && i > 0) {
                // Right of a line with hidden columns before it: the last of them, which the
                // drag shows again (as Excel).
                if (th.c - 1 > view.cols[i - 1]) return { cols: true, index: th.c - 1, th, from: b.left };
                return { cols: true, index: view.cols[i - 1], th: view.ths.get(view.cols[i - 1]) };
            }
            if (i === 0 && th.c > 0 && e.clientX - b.left <= EDGE) return { cols: true, index: th.c - 1, th, from: b.left };
            return null;
        }
        if (b.bottom - e.clientY <= EDGE) return { cols: false, index: th.r, th };
        const i = view.rows.findIndex((x) => x[0] === th.r);
        if (e.clientY - b.top <= EDGE && i > 0) {
            // Under a line with hidden rows above it: the last of them.
            if (th.r - 1 > view.rows[i - 1][0]) return { cols: false, index: th.r - 1, th, from: b.top };
            return { cols: false, index: view.rows[i - 1][0], th: view.rows[i - 1][1].firstChild };
        }
        // The first rows (columns) hidden: under (right of) the headers' line.
        if (i === 0 && th.r > 0 && e.clientY - b.top <= EDGE) return { cols: false, index: th.r - 1, th, from: b.top };
        return null;
    }
    function hoverEdge(e) {
        if (!editable || !view) return;
        const edge = edgeOf(e);
        view.table.classList.toggle("ew", !!edge && edge.cols);
        view.table.classList.toggle("ns", !!edge && !edge.cols);
    }
    // The columns (rows) an edge sizes: those selected whole when it is one of them, else its own.
    function sized(edge) {
        const kind = edge.cols ? "cols" : "rows";
        const [lo, hi] = edge.cols ? [sel && sel.c1, sel && sel.c2] : [sel && sel.r1, sel && sel.r2];
        if (sel && sel.kind === kind && edge.index >= lo && edge.index <= hi) return rangeText(sel);
        return edge.cols ? `${colName(edge.index)}:${colName(edge.index)}` : `${edge.index + 1}:${edge.index + 1}`;
    }
    function beginResize(edge, e) {
        const b = edge.th.getBoundingClientRect();
        const start = edge.from !== undefined ? edge.from : edge.cols ? b.left : b.top;
        resizing = Object.assign(edge, { start, at: edge.cols ? e.clientX : e.clientY, moved: false });
        document.body.appendChild(guide);
        document.body.appendChild(sizeTip);
        guide.className = edge.cols ? "guide v" : "guide h";
        moveResize(e);
    }
    // The size the edge dragged to gives (px at 100%; columns are drawn twice as wide while
    // formulas are shown).
    const resizedPx = (r) => Math.round((r.now - r.start) / (r.cols && formulas ? 2 : 1) / Z());
    // A column width as Excel gives it (characters: 8 px a digit and 5 px of padding).
    const widthChars = (px) => Math.max(0, Math.trunc((px < 13 ? px / 13 : (px - 5) / 8) * 100 + 0.5) / 100);
    function moveResize(e) {
        const r = resizing;
        const at = Math.max(r.start, r.cols ? e.clientX : e.clientY);
        if (Math.abs(at - r.at) > 1) r.moved = true;
        r.now = at;
        // The line across the grid (from its headers), not over the ribbon or the tabs.
        const g = $("grid").getBoundingClientRect();
        if (r.cols) Object.assign(guide.style, { left: `${at}px`, top: `${g.top}px`, height: `${g.height}px`, width: "" });
        else Object.assign(guide.style, { left: `${g.left}px`, top: `${at}px`, width: `${g.width}px`, height: "" });
        // The size, as Excel shows it: 幅: 8.38 (72 ピクセル) / 高さ: 18.75 (25 ピクセル).
        const px = resizedPx(r);
        sizeTip.textContent = r.cols ? T(`幅: ${widthChars(px).toFixed(2)} (${px} ピクセル)`, `Width: ${widthChars(px).toFixed(2)} (${px} pixels)`) : T(`高さ: ${(px * 0.75).toFixed(2)} (${px} ピクセル)`, `Height: ${(px * 0.75).toFixed(2)} (${px} pixels)`);
        const w = sizeTip.offsetWidth;
        const h = sizeTip.offsetHeight;
        if (r.cols) Object.assign(sizeTip.style, { left: `${Math.min(at + 4, window.innerWidth - w - 2)}px`, top: `${Math.max(0, g.top - h - 2)}px` });
        else Object.assign(sizeTip.style, { left: `${g.left + 2}px`, top: `${Math.min(at + 4, window.innerHeight - h - 2)}px` });
    }
    function endResize() {
        const r = resizing;
        resizing = null;
        guide.remove();
        sizeTip.remove();
        if (!r.moved || !view) return;
        const px = resizedPx(r);
        const sheet = view.sheet.name;
        const range = sized(r);
        postEdit([px <= 0 ? { op: "hide", sheet, range, hidden: true } : { op: "size", sheet, range, px }]);
    }
    // As wide as the widest text of the column's cells, as tall as the tallest content of the row's.
    function autofit(edge) {
        postEdit([{ op: "size", sheet: view.sheet.name, range: sized(edge), px: Math.round(fitPx(edge.cols, edge.index)) }]);
    }
    function fitPx(cols, index) {
        const v = view;
        const sheet = v.sheet;
        const edge = { cols, index };
        let px = 0;
        if (edge.cols) {
            const ctx = document.createElement("canvas").getContext("2d");
            for (const [, tr] of v.rows) {
                for (const td of tr.children) {
                    if (td.c !== edge.index || td.colSpan > 1 || !td.cell || !td.textContent) continue;
                    ctx.font = cssFont(getComputedStyle(td));
                    for (const line of td.textContent.split("\n")) px = Math.max(px, ctx.measureText(line).width);
                }
            }
            // The padding of a cell and its gridline.
            px = px > 0 ? Math.ceil(px) + 8 : sheet.defaultWidth;
        } else {
            const tr = v.trs.get(edge.index);
            const probe = v.wrap.appendChild(el("div", "probe"));
            for (const td of tr ? tr.children : []) {
                if (td.r === undefined || td.rowSpan > 1 || !td.cell || !td.textContent) continue;
                const cs = getComputedStyle(td);
                Object.assign(probe.style, { font: cs.font, whiteSpace: cs.whiteSpace === "pre-wrap" ? "pre-wrap" : "pre", width: `${td.clientWidth}px` });
                probe.textContent = td.textContent;
                px = Math.max(px, probe.offsetHeight + 1);
            }
            probe.remove();
            px = px > 0 ? px : sheet.defaultHeight;
        }
        return px;
    }
    // The width (height) of the columns (rows) selected, asked for in px.
    function askSize(cols) {
        if (!sel || !view) return;
        closeMenu();
        closeDialog();
        const sheet = view.sheet;
        const now = cols ? width(sheet, sel.c1) / (formulas ? 2 : 1) : height(sheet, sel.r1);
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, cols ? T("列の幅", "Column Width") : T("行の高さ", "Row Height")));
        const line = form.appendChild(el("label"));
        line.appendChild(document.createTextNode(cols ? T("幅（ピクセル）", "Width (pixels)") : T("高さ（ピクセル）", "Height (pixels)")));
        const input = line.appendChild(el("input"));
        input.type = "number";
        input.min = "0";
        input.max = cols ? "1790" : "545";
        input.step = "1";
        input.value = String(Math.round(now));
        const buttons = form.appendChild(el("div", "buttons"));
        buttons.appendChild(el("button", "ok", "OK")).type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", closeDialog);
        dialog.addEventListener("mousedown", (e) => {
            if (e.target === dialog) closeDialog();
        });
        // The whole columns (rows) of the cells selected.
        const range = sel.kind === (cols ? "cols" : "rows") ? rangeText(sel) : cols ? wholeCols() : wholeRows();
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const px = Math.round(+input.value);
            closeDialog();
            if (!(px >= 0)) return;
            postEdit([px === 0 ? { op: "hide", sheet: sheet.name, range, hidden: true } : { op: "size", sheet: sheet.name, range, px }]);
        });
        input.focus();
        input.select();
    }

    // ---- the filter: the buttons of its headings

    const BLANK = T("(空白セル)", "(Blanks)");
    // The button (▾) of a heading of the filter under the mouse: { r, c }.
    function filterButton(e) {
        if (!editable || busy || !view) return null;
        const td = e.target.closest && e.target.closest("td.filter, td.tfilter");
        if (!td || !view.table.contains(td)) return null;
        const b = td.getBoundingClientRect();
        if (b.right - e.clientX > 20) return null;
        // (The button of a table's heading: the table's filter.)
        const table = td.classList.contains("tfilter") ? (view.sheet.tables || []).find((t) => t.range && t.range[0] === td.r && td.c >= t.range[1] && td.c <= t.range[3]) || null : null;
        if (td.classList.contains("tfilter") && !table) return null;
        return { r: td.r, c: td.c, td, table };
    }
    // The table whose filter the menu open is of (its name), or null for the sheet's filter;
    // the edits `filterBy` of the menu and its dialogs name it.
    let filterTable = null;
    const filterEdit = (op) => (filterTable ? { ...op, table: filterTable } : op);
    // The icons of the filter's menu (as Excel's).
    const FILTER_ICONS = {
        asc: '<text x="1" y="7" font-size="7.5" font-weight="bold" fill="currentColor" stroke="none">A</text><text x="1" y="15" font-size="7.5" font-weight="bold" fill="currentColor" stroke="none">Z</text><path d="M12 2v11.5M9.5 11 12 13.5 14.5 11"/>',
        desc: '<text x="1" y="7" font-size="7.5" font-weight="bold" fill="currentColor" stroke="none">Z</text><text x="1" y="15" font-size="7.5" font-weight="bold" fill="currentColor" stroke="none">A</text><path d="M12 2v11.5M9.5 11 12 13.5 14.5 11"/>',
        clear: '<path d="M1.5 2.5h10L8 7v5.5l-2.5-1.5V7z"/><path d="m10 9.5 4 4M14 9.5l-4 4"/>',
    };
    const filterIcon = (name) => {
        const i = el("i", "fico");
        if (name) i.innerHTML = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.1" font-family="Segoe UI, Arial, sans-serif">${FILTER_ICONS[name]}</svg>`;
        return i;
    };
    // An item of the filter's menu: its icon, its label and the key (`(S)`) that chooses it.
    const filterItem = (pop, icon, label, key, act) => {
        const b = act ? popItem(pop, label, act) : pop.appendChild(el("button"));
        if (!act) {
            b.type = "button";
            b.disabled = true;
            b.appendChild(el("span", null, label));
        }
        b.insertBefore(filterIcon(icon), b.firstChild);
        if (key) {
            b.querySelector("span").append("(", el("u", null, key), ")");
            b.dataset.key = key.toLowerCase();
        }
        return b;
    };
    // An item that opens a submenu (`fill`), or one shown disabled (without `fill`).
    const filterSub = (pop, label, key, fill) => {
        let b;
        if (fill) b = subMenu(pop, label, fill);
        else {
            b = pop.appendChild(el("button", "hassub"));
            b.type = "button";
            b.disabled = true;
            b.appendChild(el("span", null, label));
            b.appendChild(el("i", "subarrow"));
        }
        b.insertBefore(filterIcon(null), b.firstChild);
        if (key) {
            const span = b.querySelector("span");
            span.append("(", el("u", null, key), ")");
            b.dataset.key = key.toLowerCase();
        }
        return b;
    };
    // What a cell looks like (with what the conditional formats give it): its fill and its
    // font's color (#RRGGBB, null: none / automatic) and its icon ("set:index from 0").
    function looksOf(sheet, r, c, cell) {
        const css = cssOf(sheet, r, c, cell);
        const fill = /(?:^|;)background:(#[0-9A-Fa-f]{6})/.exec(css);
        const font = /(?:^|;)color:(#[0-9A-Fa-f]{6})/.exec(css);
        return { fill: fill ? fill[1].toUpperCase() : null, font: font ? font[1].toUpperCase() : null, icon: (cell && cell.ic) || null };
    }
    // The fills, the font colors and the icons the cells of rows r1..r2 of column `c` show, as
    // Excel offers them to filter and sort by.
    function looksIn(v, r1, r2, c) {
        const shows = { fills: new Set(), fonts: new Set(), icons: new Set(), noFill: false, autoFont: false, noIcon: false };
        for (let r = r1; r <= r2; r++) {
            const look = looksOf(v.sheet, r, c, v.cells.get(r * KEY + c));
            if (look.fill) shows.fills.add(look.fill);
            else shows.noFill = true;
            if (look.font) shows.fonts.add(look.font);
            else shows.autoFont = true;
            if (look.icon) shows.icons.add(look.icon);
            else shows.noIcon = true;
        }
        return shows;
    }
    // What a look is to the `sort` and `filterBy` edits (`kind`: "fill", "font", "icon").
    function lookEdit(kind, value) {
        if (kind === "fill") return { fillColor: value || "none" };
        if (kind === "font") return { fontColor: value || "auto" };
        if (!value) return { icon: "none" };
        const [set, index] = value.split(":");
        return { icon: { set, index: Number(index) + 1 } };
    }
    // The colors or icons of `shows` to choose from, in the menu `sub` (as "色フィルター" and
    // "色で並べ替え" list them); `pick(kind, value)`, `on(kind, value)`: the one chosen now.
    function lookItems(sub, sheet, shows, titles, pick, on) {
        sub.classList.add("colorfilters");
        const section = (title) => sub.appendChild(el("div", "phead", title));
        const swatch = (label, color, kind, value) => {
            const b = popItem(sub, label, () => pick(kind, value));
            const mark = el("i", "swatch");
            if (color) mark.style.background = color;
            else mark.classList.add("none");
            b.insertBefore(mark, b.firstChild);
            if (on(kind, value)) b.classList.add("on");
            return b;
        };
        if (shows.fills.size > 0) {
            section(titles[0]);
            for (const c of shows.fills) swatch(c, c, "fill", c);
            if (shows.noFill) swatch(T("塗りつぶしなし", "No Fill"), null, "fill", null);
        }
        if (shows.fonts.size > 0) {
            section(titles[1]);
            for (const c of shows.fonts) swatch(c, c, "font", c);
            if (shows.autoFont) swatch(T("自動", "Automatic"), "#000000", "font", null);
        }
        if (shows.icons.size > 0) {
            section(titles[2]);
            for (const key of [...shows.icons].sort()) {
                const index = Number(key.split(":")[1]);
                const b = popItem(sub, T(`アイコン ${index + 1}`, `Icon ${index + 1}`), () => pick("icon", key));
                const mark = el("i", "swatch icon");
                mark.innerHTML = (sheet.icons || {})[key] || "";
                b.insertBefore(mark, b.firstChild);
                if (on("icon", key)) b.classList.add("on");
            }
            if (shows.noIcon) swatch(T("セルのアイコンなし", "No Cell Icon"), null, "icon", null);
        }
    }
    const colored = (shows) => shows.fills.size > 0 || shows.fonts.size > 0 || shows.icons.size > 0;
    function openFilter(at) {
        const v = view;
        const sheet = v.sheet;
        const table = at.table || null;
        filterTable = table ? table.name : null;
        const [[r1, c1], [r2]] = table ? [[table.range[0], table.range[1]], [table.range[2], table.range[3]]] : v.filter;
        const filterRange = table ? `${address(r1, c1)}:${address(r2, table.range[3])}` : sheet.filter;
        const column = colName(at.c);
        const now = ((table ? table.columns : sheet.filterColumns) || {})[at.c - c1] || null;
        // The texts the column shows, each once; empty cells last. Dates go by year, month, day.
        const texts = new Set();
        const days = new Map(); // "yyyy-mm-dd" → { y, m, d, texts }
        // (With a comparison or a top ten, the values checked are the ones of the rows shown.)
        const seen = new Set();
        let blanks = false;
        let seenBlanks = false;
        let numbers = 0;
        for (let r = r1 + 1; r <= r2; r++) {
            const cell = v.cells.get(r * KEY + at.c);
            if (cell && (cell.k === "number" || cell.k === "date")) numbers++;
            if (!cell || !cell.t) {
                blanks = true;
                if (height(sheet, r) > 0) seenBlanks = true;
                continue;
            }
            if (height(sheet, r) > 0) seen.add(cell.t);
            if (cell.k === "date" && typeof cell.x === "number" && cell.x >= 1) {
                const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(cell.x) * 864e5);
                const key = d.toISOString().slice(0, 10);
                if (!days.has(key)) days.set(key, { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), texts: new Set() });
                days.get(key).texts.add(cell.t);
            } else texts.add(cell.t);
        }
        const list = [...texts].sort((a, b) => a.localeCompare(b, "ja", { numeric: true }));
        const dated = days.size > 0 && days.size * 2 >= texts.size + days.size;
        const numeric = !dated && numbers * 2 > texts.size && numbers > 0;
        const allTexts = list.concat([...days.values()].flatMap((x) => [...x.texts]));
        const pop = openPop(at.td, "filterpop");
        const sort = (desc) => postEdit([{ op: "sort", sheet: sheet.name, range: filterRange, by: column, desc, header: true }]);
        filterItem(pop, "asc", T("昇順", "Sort Ascending"), "S", () => sort(false)).dataset.sort = "asc";
        filterItem(pop, "desc", T("降順", "Sort Descending"), "O", () => sort(true)).dataset.sort = "desc";
        // 色で並べ替え: the cells that show the color or the icon chosen go first.
        const shows = looksIn(v, r1 + 1, r2, at.c);
        const sortMenu = filterSub(
            pop,
            T("色で並べ替え", "Sort by Color"),
            "T",
            colored(shows)
                ? (sub) =>
                      lookItems(
                          sub,
                          sheet,
                          shows,
                          [T("セルの色で並べ替え", "Sort by Cell Color"), T("フォントの色で並べ替え", "Sort by Font Color"), T("セルのアイコンで並べ替え", "Sort by Cell Icon")],
                          (kind, value) => postEdit([{ op: "sort", sheet: sheet.name, range: filterRange, keys: [{ by: column, ...lookEdit(kind, value) }], header: true }]),
                          () => false,
                      )
                : null,
        );
        sortMenu.dataset.sort = "color";
        pop.appendChild(el("hr"));
        filterSub(pop, T("シート ビュー", "Sheet View"), "V");
        pop.appendChild(el("hr"));
        const head = v.cells.get(r1 * KEY + at.c);
        const name = head && head.t ? `"${head.t}"` : T(`"(列 ${column})"`, `"(Column ${column})"`);
        const clear = filterItem(pop, "clear", T(`${name} からフィルターをクリア`, `Clear Filter From ${name}`), "C", now ? () => postEdit([filterEdit({ op: "filterBy", sheet: sheet.name, column, clear: true })]) : null);
        if (now) clear.dataset.clear = "1";
        // 色フィルター: the fills, the font colors and the icons the cells of the column show
        // (with what the conditional formats give them), as Excel offers them.
        const colorMenu = filterSub(
            pop,
            T("色フィルター", "Filter by Color"),
            "I",
            colored(shows) && !table
                ? (sub) =>
                      lookItems(
                          sub,
                          sheet,
                          shows,
                          [T("セルの色でフィルター", "Filter by Cell Color"), T("フォントの色でフィルター", "Filter by Font Color"), T("セルのアイコンでフィルター", "Filter by Cell Icon")],
                          (kind, value) => postEdit([filterEdit({ op: "filterBy", sheet: sheet.name, column, ...lookEdit(kind, value) })]),
                          (kind, value) => {
                              if (!now) return false;
                              if (kind === "fill") return now.fill === value;
                              if (kind === "font") return now.font === value;
                              if (value === null) return now.icon === null;
                              const [set, index] = value.split(":");
                              return !!now.icon && now.icon.set === set && now.icon.index === Number(index);
                          },
                      )
                : null,
        );
        if (now && (now.fill !== undefined || now.font !== undefined || now.icon !== undefined)) colorMenu.classList.add("set");
        // The filters of the column's kind, as Excel's submenu: each opens the comparisons
        // ("オートフィルター オプション") with its comparison chosen.
        const custom = (preset) => () => askCustomFilter(column, now, allTexts, preset);
        const kinds = dated
            ? [
                  [T("指定の値に等しい…", "Equal To…"), ["eq"]],
                  [T("指定の値より前…", "Before…"), ["lt"]],
                  [T("指定の値より後…", "After…"), ["gt"]],
                  [T("指定の範囲内…", "Between…"), ["ge", "le"]],
              ]
            : numeric
              ? [
                    [T("指定の値に等しい…", "Equal To…"), ["eq"]],
                    [T("指定の値に等しくない…", "Does Not Equal…"), ["ne"]],
                    [T("指定の値より大きい…", "Greater Than…"), ["gt"]],
                    [T("指定の値以上…", "Greater Than Or Equal To…"), ["ge"]],
                    [T("指定の値より小さい…", "Less Than…"), ["lt"]],
                    [T("指定の値以下…", "Less Than Or Equal To…"), ["le"]],
                    [T("指定の範囲内…", "Between…"), ["ge", "le"]],
                ]
              : [
                    [T("指定の値に等しい…", "Equal To…"), ["eq"]],
                    [T("指定の値に等しくない…", "Does Not Equal…"), ["ne"]],
                    [T("指定の値で始まる…", "Begins With…"), ["begins"]],
                    [T("指定の値で終わる…", "Ends With…"), ["ends"]],
                    [T("指定の値を含む…", "Contains…"), ["contains"]],
                    [T("指定の値を含まない…", "Does Not Contain…"), ["notContains"]],
                ];
        const kindMenu = filterSub(pop, dated ? T("日付フィルター", "Date Filters") : numeric ? T("数値フィルター", "Number Filters") : T("テキスト フィルター", "Text Filters"), "F", (sub) => {
            for (const [label, preset] of kinds) popItem(sub, label, custom(preset));
            if (numeric) {
                sub.appendChild(el("hr"));
                popItem(sub, T("トップテン…", "Top 10…"), () => askTop10(column, now)).dataset.top = "1";
            }
            sub.appendChild(el("hr"));
            popItem(sub, T("ユーザー設定フィルター…", "Custom Filter…"), custom(null)).dataset.custom = "1";
        });
        kindMenu.dataset.kinds = dated ? "date" : numeric ? "number" : "text";
        if (now && (now.custom || now.top)) kindMenu.classList.add("set");
        // The search and the values: a tree, (すべて選択) first, the dates under their year and month.
        const form = pop.appendChild(el("form"));
        const search = form.appendChild(el("input", "search"));
        search.type = "search";
        search.placeholder = T("(すべて) の検索", "Search (All)");
        search.setAttribute("aria-label", T("検索", "Search"));
        const box = form.appendChild(el("div", "values"));
        box.setAttribute("role", "tree");
        const leaves = [];
        const parents = [];
        const shown = (text) => (!now ? true : now.values ? now.values.some((x) => x.toLowerCase() === text.toLowerCase()) : seen.has(text));
        const row = (parent, label, depth, node) => {
            const line = parent.appendChild(el("div", "node"));
            line.style.paddingLeft = `${2 + depth * 14}px`;
            const twist = line.appendChild(el("span", "twist"));
            const lab = line.appendChild(el("label"));
            const cb = lab.appendChild(el("input"));
            cb.type = "checkbox";
            lab.appendChild(document.createTextNode(label));
            Object.assign(node, { line, box: cb, label });
            if (!node.kids) twist.classList.add("none");
            else {
                const kids = parent.appendChild(el("div", "kids"));
                node.group = kids;
                twist.classList.add("open");
                // `open`: as the user left it; a search shows every parent open for the time.
                const toggle = (open) => {
                    node.open = open;
                    show(open);
                };
                const show = (open) => {
                    twist.classList.toggle("open", open);
                    kids.hidden = !open;
                };
                Object.assign(node, { open: true, toggle, show });
                twist.addEventListener("click", () => toggle(kids.hidden));
                parents.push(node);
            }
            return node;
        };
        const leaf = (parent, label, depth, values, blank) => {
            const node = row(parent, label, depth, { values, blank, search: values.join("\n") || label });
            node.box.checked = blank ? (!now ? true : now.values ? !!now.blanks : seenBlanks) : values.some(shown);
            leaves.push(node);
            return node;
        };
        const all = row(box, T("(すべて選択)", "(Select All)"), 0, { kids: [] });
        all.line.classList.add("all");
        all.group.className = "top";
        all.toggle = all.show = () => {};
        all.line.querySelector(".twist").className = "twist none";
        const walk = (node, f) => {
            f(node);
            for (const k of node.kids || []) walk(k, f);
        };
        // The dates: years, months, days (Excel's grouping of dates).
        const years = new Map();
        for (const day of [...days.values()].sort((a, b) => a.y - b.y || a.m - b.m || a.d - b.d)) {
            if (!years.has(day.y)) years.set(day.y, new Map());
            const months = years.get(day.y);
            if (!months.has(day.m)) months.set(day.m, []);
            months.get(day.m).push(day);
        }
        for (const text of list) all.kids.push(leaf(all.group, text, 0, [text]));
        for (const [y, months] of years) {
            const year = row(all.group, T(`${y}年`, `${y}`), 0, { kids: [] });
            all.kids.push(year);
            for (const [m, list] of months) {
                const month = row(year.group, T(`${m}月`, `${["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"][m - 1] || m}`), 1, { kids: [] });
                year.kids.push(month);
                month.toggle(false);
                for (const day of list) month.kids.push(leaf(month.group, String(day.d).padStart(2, "0"), 2, [...day.texts]));
            }
        }
        if (blanks) all.kids.push(leaf(all.group, BLANK, 0, [], true));
        const buttons = form.appendChild(el("div", "buttons"));
        const ok = buttons.appendChild(el("button", "ok", "OK"));
        ok.type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", () => {
            closeMenu();
            focusGrid();
        });
        const visible = (n) => !n.line.hidden;
        const sync = () => {
            // Each parent from its children, the deepest first.
            for (const p of [...parents].reverse()) {
                const kids = p.kids.filter(visible);
                const on = kids.filter((k) => k.box.checked && !k.box.indeterminate).length;
                const some = kids.some((k) => k.box.checked || k.box.indeterminate);
                p.box.checked = kids.length > 0 && on === kids.length;
                p.box.indeterminate = some && on < kids.length;
            }
            ok.disabled = !leaves.some((l) => visible(l) && l.box.checked);
        };
        box.addEventListener("change", (e) => {
            const node = [...parents, ...leaves].find((n) => n.box === e.target);
            if (node && node.kids) walk(node, (n) => {
                if (n.line.hidden) return;
                n.box.checked = node.box.checked;
                n.box.indeterminate = false;
            });
            sync();
        });
        // The search: only the values with the text are listed, all of them checked (Excel's
        // search); an empty search gives the list back as it was.
        const before = new Map(leaves.map((l) => [l, l.box.checked]));
        search.addEventListener("input", () => {
            const q = search.value.trim().toLowerCase();
            for (const l of leaves) {
                const hit = !q || l.search.toLowerCase().includes(q) || l.label.toLowerCase().includes(q);
                l.line.hidden = !hit;
                l.box.checked = q ? hit : before.get(l);
            }
            for (const p of [...parents].reverse()) {
                if (p === all) continue;
                p.line.hidden = !p.kids.some(visible);
                p.show(!!q || p.open);
            }
            all.line.querySelector("label").lastChild.textContent = q ? T("(検索結果をすべて選択)", "(Select All Search Results)") : T("(すべて選択)", "(Select All)");
            sync();
        });
        sync();
        // The keys of the items: (S), (O), …
        pop.addEventListener("keydown", (e) => {
            if (e.target === search || e.ctrlKey || e.altKey || e.metaKey) return;
            const b = pop.querySelector(`:scope > button[data-key="${CSS.escape(e.key.toLowerCase())}"]:not(:disabled)`);
            if (!b) return;
            e.preventDefault();
            b.click();
        });
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const on = leaves.filter((l) => visible(l) && l.box.checked);
            closeMenu();
            focusGrid();
            if (!on.length) return;
            if (on.length === leaves.length) {
                if (now) postEdit([filterEdit({ op: "filterBy", sheet: sheet.name, column, clear: true })]);
                return;
            }
            const op = filterEdit({ op: "filterBy", sheet: sheet.name, column, values: on.filter((l) => !l.blank).flatMap((l) => l.values) });
            if (on.some((l) => l.blank)) op.blanks = true;
            postEdit([op]);
        });
        requestAnimationFrame(() => search.focus());
    }

    // Excel's "オートフィルター オプション": one or two comparisons, by what they are called.
    const COMPARISONS = [
        ["eq", T("と等しい", "equals")],
        ["ne", T("と等しくない", "does not equal")],
        ["gt", T("より大きい", "is greater than")],
        ["ge", T("以上", "equal or above")],
        ["lt", T("より小さい", "is less than")],
        ["le", T("以下", "equal or below")],
        ["begins", T("で始まる", "begins with")],
        ["notBegins", T("で始まらない", "does not begin with")],
        ["ends", T("で終わる", "ends with")],
        ["notEnds", T("で終わらない", "does not end with")],
        ["contains", T("を含む", "contains")],
        ["notContains", T("を含まない", "does not contain")],
    ];
    // A comparison as the filter keeps it ([op, value]), and back.
    function comparisonOf(kind, value) {
        const ops = { eq: "=", ne: "<>", gt: ">", ge: ">=", lt: "<", le: "<=" };
        if (ops[kind]) return [ops[kind], value];
        const not = kind.startsWith("not");
        const k = not ? kind.slice(3).toLowerCase() : kind;
        const v = k === "begins" ? `${value}*` : k === "ends" ? `*${value}` : `*${value}*`;
        return [not ? "<>" : "=", v];
    }
    function kindOf([op, value]) {
        const wild = op === "=" || op === "<>";
        const not = op === "<>" ? "not" : "";
        const cap = (s) => (not ? s[0].toUpperCase() + s.slice(1) : s);
        if (wild && value.length > 1 && value.startsWith("*") && value.endsWith("*")) return [not + cap("contains"), value.slice(1, -1)];
        if (wild && value.length > 0 && value.endsWith("*") && !value.endsWith("~*")) return [not + cap("begins"), value.slice(0, -1)];
        if (wild && value.length > 0 && value.startsWith("*")) return [not + cap("ends"), value.slice(1)];
        return [{ "=": "eq", "<>": "ne", ">": "gt", ">=": "ge", "<": "lt", "<=": "le" }[op] || "eq", value];
    }
    // `preset`: the comparisons chosen first (Excel's 数値フィルター > 指定の値より大きい…).
    function askCustomFilter(column, now, values, preset) {
        const sheet = view.sheet.name;
        closeDialog();
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg customfilter"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, T("オートフィルター オプション", "Custom AutoFilter")));
        form.appendChild(el("div", "lbl", T(`抽出条件の指定: 列 ${column}`, `Show rows where: column ${column}`)));
        const list = form.appendChild(el("datalist"));
        list.id = "filtervalues";
        for (const v of values.slice(0, 500)) list.appendChild(el("option")).value = v;
        const had = preset ? preset.map((k) => [k, ""]) : now && now.custom ? [now.custom.a, now.custom.b].filter(Boolean).map(kindOf) : [];
        const line = (i) => {
            const row = form.appendChild(el("div", "cond"));
            const input = row.appendChild(el("input"));
            input.type = "text";
            input.name = `v${i}`;
            input.setAttribute("list", "filtervalues");
            input.value = had[i] ? had[i][1] : "";
            const kind = row.appendChild(el("select"));
            kind.name = `k${i}`;
            if (i) kind.appendChild(el("option", null, "")).value = "";
            for (const [value, label] of COMPARISONS) kind.appendChild(el("option", null, label)).value = value;
            kind.value = had[i] ? had[i][0] : i ? "" : "eq";
            return input;
        };
        const first = line(0);
        const join = form.appendChild(el("div", "join"));
        for (const [value, label] of [["and", "AND"], ["or", "OR"]]) {
            const l = join.appendChild(el("label"));
            const radio = l.appendChild(el("input"));
            radio.type = "radio";
            radio.name = "join";
            radio.value = value;
            radio.checked = value === (now && now.custom && now.custom.and === false ? "or" : "and");
            l.appendChild(document.createTextNode(label));
        }
        line(1);
        form.appendChild(el("div", "hint", T("? を任意の 1 文字、* を任意の文字列の代わりに使えます。", "Use ? to represent any single character. Use * to represent any series of characters.")));
        const buttons = form.appendChild(el("div", "buttons"));
        buttons.appendChild(el("button", "ok", "OK")).type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", closeDialog);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const f = new FormData(form);
            const criteria = [];
            for (const i of [0, 1]) {
                const kind = f.get(`k${i}`);
                if (kind) criteria.push(comparisonOf(kind, String(f.get(`v${i}`) || "")));
            }
            closeDialog();
            if (criteria.length) postEdit([filterEdit({ op: "filterBy", sheet, column, criteria, and: f.get("join") !== "or" })]);
        });
        first.focus();
    }
    function askTop10(column, now) {
        const sheet = view.sheet.name;
        const had = (now && now.top) || { bottom: false, percent: false, count: 10 };
        closeDialog();
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg top10"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, T("トップテン オートフィルター", "Top 10 AutoFilter")));
        const row = form.appendChild(el("div", "cond"));
        const which = row.appendChild(el("select"));
        which.name = "which";
        for (const [value, label] of [["top", T("上位", "Top")], ["bottom", T("下位", "Bottom")]]) which.appendChild(el("option", null, label)).value = value;
        which.value = had.bottom ? "bottom" : "top";
        const count = row.appendChild(el("input"));
        count.type = "number";
        count.name = "count";
        count.min = "1";
        count.max = "500";
        count.value = String(had.count);
        const unit = row.appendChild(el("select"));
        unit.name = "unit";
        for (const [value, label] of [["items", T("項目", "Items")], ["percent", T("パーセント", "Percent")]]) unit.appendChild(el("option", null, label)).value = value;
        unit.value = had.percent ? "percent" : "items";
        const buttons = form.appendChild(el("div", "buttons"));
        buttons.appendChild(el("button", "ok", "OK")).type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", closeDialog);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const n = Math.round(+count.value);
            const percent = unit.value === "percent";
            if (!(n >= 1 && n <= (percent ? 100 : 500))) {
                count.setCustomValidity(percent ? T("1〜100 を指定してください", "Enter 1 to 100") : T("1〜500 を指定してください", "Enter 1 to 500"));
                count.reportValidity();
                return;
            }
            closeDialog();
            postEdit([filterEdit({ op: "filterBy", sheet, column, [which.value]: n, percent })]);
        });
        count.addEventListener("input", () => count.setCustomValidity(""));
        count.focus();
        count.select();
    }

    // ---- "並べ替え": several keys, as Excel's dialog

    // The data around a cell, as Excel's "アクティブ セル領域": grown while cells next to it
    // (corners too) have content.
    function currentRegion(r, c) {
        const has = (a, b) => a >= 0 && b >= 0 && view.filled.has(a * KEY + b);
        const rowHas = (row, a, b) => {
            for (let x = Math.max(0, a); x <= b; x++) if (has(row, x)) return true;
            return false;
        };
        const colHas = (col, a, b) => {
            for (let y = Math.max(0, a); y <= b; y++) if (has(y, col)) return true;
            return false;
        };
        let [r1, c1, r2, c2] = [r, c, r, c];
        for (let grew = true; grew; ) {
            grew = false;
            if (r1 > 0 && rowHas(r1 - 1, c1 - 1, c2 + 1)) [r1, grew] = [r1 - 1, true];
            if (rowHas(r2 + 1, c1 - 1, c2 + 1)) [r2, grew] = [r2 + 1, true];
            if (c1 > 0 && colHas(c1 - 1, r1 - 1, r2 + 1)) [c1, grew] = [c1 - 1, true];
            if (colHas(c2 + 1, r1 - 1, r2 + 1)) [c2, grew] = [c2 + 1, true];
        }
        return [r1, c1, r2, c2];
    }
    // ---- the number formats of "セルの書式設定" (表示形式, in the pane at the right)

    // The colors of a format as Japanese Excel spells them ([赤]), and as the file does ([Red]).
    const FORMAT_COLORS = [["Black", "黒"], ["Blue", "青"], ["Cyan", "水"], ["Green", "緑"], ["Magenta", "紫"], ["Red", "赤"], ["White", "白"], ["Yellow", "黄"]];
    // A format as the dialog shows it (Japanese Excel's NumberFormatLocal).
    function localCode(code) {
        if (code === "General") return "G/標準";
        let out = code.replace(/General/gi, "G/標準");
        for (const [en, ja] of FORMAT_COLORS) out = out.replace(new RegExp(`\\[${en}\\]`, "gi"), `[${ja}]`);
        return out;
    }
    // A format typed into the dialog as the file keeps it: the system's short date is Excel's
    // built-in one (`m/d/yyyy`, shown `yyyy/m/d`), as when Japanese Excel is given it.
    function fileCode(code) {
        if (/^(G\/標準|general)$/i.test(code)) return "General";
        if (code === "yyyy/m/d") return "m/d/yyyy";
        if (code === "yyyy/m/d h:mm") return "m/d/yyyy h:mm";
        let out = code.split("G/標準").join("General");
        for (const [en, ja] of FORMAT_COLORS) out = out.split(`[${ja}]`).join(`[${en}]`);
        return out;
    }
    // The formats of the 日付 and 時刻 lists (as Japanese Excel 2021 offers them, eras too; not
    // those of 午前/午後, which the cells do not show as Excel does). Those of the system (Excel
    // marks them with *): its short date (`yyyy/m/d`, `m/d/yyyy` in the file), its long date and
    // its time.
    const SYSTEM_CODES = ["yyyy/m/d", "[$-F800]dddd, mmmm dd, yyyy", "[$-F400]h:mm:ss AM/PM"];
    const DATE_CODES = ["yyyy/m/d", "[$-F800]dddd, mmmm dd, yyyy", 'yyyy"年"m"月"d"日"', 'yyyy"年"m"月"', 'm"月"d"日"', "[$-411]ge.m.d", '[$-411]ggge"年"m"月"d"日"', '[$-ja-JP-x-gannen]ggge"年"m"月"d"日"', '[$-411]gge"年"m"月"d"日"', "[$-411]ge/m/d", "yyyy/m/d(aaa)", 'yyyy"年"m"月"d"日"(aaaa)', "m/d", "yy/m/d", "yyyy/mm/dd", "yyyy-mm-dd", "m/d/yy", "d-mmm", "d-mmm-yy", "mmm-yy", "yyyy/m/d h:mm", "yyyy/m/d h:mm AM/PM"];
    const TIME_CODES = ["[$-F400]h:mm:ss AM/PM", "h:mm", "[$-409]h:mm AM/PM", "h:mm:ss", "[$-409]h:mm:ss AM/PM", "[$-409]yyyy/m/d h:mm AM/PM", "yyyy/m/d h:mm", 'h"時"mm"分"', 'h"時"mm"分"ss"秒"', "mm:ss.0", "[h]:mm:ss"];
    // The 分数 and the その他 (Japanese) lists: their formats and the names Excel gives them.
    const FRACTION_CODES = [
        ["# ?/?", T("1 桁増加 (1/4)", "Up to one digit (1/4)")],
        ["# ??/??", T("2 桁増加 (21/25)", "Up to two digits (21/25)")],
        ["# ???/???", T("3 桁増加 (312/943)", "Up to three digits (312/943)")],
        ["# ?/2", T("2 分の 1 (1/2)", "As halves (1/2)")],
        ["# ?/4", T("4 分の 1 (2/4)", "As quarters (2/4)")],
        ["# ?/8", T("8 分の 1 (4/8)", "As eighths (4/8)")],
        ["# ??/16", T("16 分の 1 (8/16)", "As sixteenths (8/16)")],
        ["# ?/10", T("10 分の 1 (3/10)", "As tenths (3/10)")],
        ["# ??/100", T("100 分の 1 (30/100)", "As hundredths (30/100)")],
    ];
    const SPECIAL_CODES = [
        ["[<=999]000;[<=9999]000-00;000-0000", T("郵便番号", "Postal code")],
        ["[<=99999999]####-####;(00) ####-####", T("電話番号 (東京)", "Phone number (Tokyo)")],
        ["[DBNum1][$-411]G/標準", T("漢数字 (十二万三千四百)", "Kanji numerals (十二万三千四百)")],
        ["[DBNum2][$-411]G/標準", T("大字 (壱拾弐萬参阡四百)", "Formal kanji numerals (壱拾弐萬参阡四百)")],
        ["[DBNum3][$-411]0", T("全角 (１２３４５)", "Full-width (１２３４５)")],
        ["[DBNum3][$-411]#,##0", T("全角 桁区切り (１２,３４５)", "Full-width with separators (１２,３４５)")],
    ];
    const CUSTOM_CODES = ["G/標準", "0", "0.00", "#,##0", "#,##0.00", "#,##0;-#,##0", "#,##0;[赤]-#,##0", "#,##0.00;[赤]-#,##0.00", "¥#,##0;¥-#,##0", "¥#,##0;[赤]¥-#,##0", "0%", "0.00%", "0.00E+00", "##0.0E+0", "# ?/?", "# ??/??", "@"]
        .concat(DATE_CODES, TIME_CODES.filter((c) => !DATE_CODES.includes(c)), SPECIAL_CODES.map((c) => c[0]));
    // The numbers: the places, the separators, and how a negative number shows.
    const NEGATIVES = [
        ["minus", "-1,234", (p) => `${p};-${p}`],
        ["red", T("1,234 (赤)", "1,234 (red)"), (p) => `${p};[赤]${p}`],
        ["redminus", T("-1,234 (赤)", "-1,234 (red)"), (p) => `${p};[赤]-${p}`],
        ["tri", "△ 1,234", (p) => `${p};"△ "${p}`],
        ["blacktri", "▲ 1,234", (p) => `${p};"▲ "${p}`],
    ];
    const places = (n) => (n > 0 ? `.${"0".repeat(n)}` : "");
    const FORMAT_KINDS = [
        { key: "general", label: T("標準", "General"), note: T("標準の表示形式では、特定の書式は設定されません。", "General format cells have no specific number format."), code: () => "G/標準" },
        {
            key: "number",
            label: T("数値", "Number"),
            note: T("数値の表示形式は一般的な数値を表すのに使用します。", "Number is used for general display of numbers."),
            places: true,
            comma: true,
            negative: true,
            code: (s) => {
                const p = `${s.comma ? "#,##0" : "0"}${places(s.places)}`;
                return s.negative === "minus" ? p : NEGATIVES.find((n) => n[0] === s.negative)[2](p);
            },
        },
        {
            key: "currency",
            label: T("通貨", "Currency"),
            note: T("通貨の表示形式は一般的な金額を表すのに使用します。", "Currency formats are used for general monetary values."),
            places: true,
            symbol: true,
            negative: true,
            code: (s) => {
                const p = `${s.symbol}#,##0${places(s.places)}`;
                const neg = { minus: `${s.symbol}-#,##0${places(s.places)}`, red: `[赤]${p}`, redminus: `[赤]${s.symbol}-#,##0${places(s.places)}`, tri: `"△ "${p}`, blacktri: `"▲ "${p}` }[s.negative];
                return `${p};${neg}`;
            },
        },
        {
            key: "accounting",
            label: T("会計", "Accounting"),
            note: T("会計の表示形式は、通貨記号と小数点の位置をそろえて表示します。", "Accounting formats line up the currency symbols and decimal points in a column."),
            places: true,
            symbol: true,
            code: (s) => {
                const sym = `${s.symbol}* `;
                const n = `#,##0${places(s.places)}`;
                return `_ ${sym}${n}_ ;_ ${sym}-${n}_ ;_ ${sym}"-"${"?".repeat(s.places)}_ ;_ @_ `;
            },
        },
        { key: "date", label: T("日付", "Date"), note: T("日付の表示形式は日付/時刻のシリアル値を日付として表示します。", "Date formats display date and time serial numbers as date values."), list: DATE_CODES },
        { key: "time", label: T("時刻", "Time"), note: T("時刻の表示形式は日付/時刻のシリアル値を時刻として表示します。", "Time formats display date and time serial numbers as time values."), list: TIME_CODES },
        { key: "percent", label: T("パーセンテージ", "Percentage"), note: T("セルの値を 100 倍し、パーセント記号 (%) を付けて表示します。", "Percentage formats multiply the cell value by 100 and display the result with a percent symbol."), places: true, code: (s) => `0${places(s.places)}%` },
        { key: "fraction", label: T("分数", "Fraction"), note: "", list: FRACTION_CODES.map((c) => c[0]), names: FRACTION_CODES.map((c) => c[1]) },
        { key: "scientific", label: T("指数", "Scientific"), note: T("数値を指数で表示します。", "Shows the number in scientific notation."), places: true, code: (s) => `0${places(s.places)}E+00` },
        { key: "text", label: T("文字列", "Text"), note: T("文字列として扱われます。数値も文字列として扱われ、入力したとおりに表示されます。", "Text format cells are treated as text even when a number is in the cell. The cell is displayed exactly as entered."), code: () => "@" },
        { key: "special", label: T("その他", "Special"), note: T("その他の表示形式は、郵便番号や電話番号などを表示するときに使用します。", "Special formats are useful for tracking list and database values, like postal codes and phone numbers."), list: SPECIAL_CODES.map((c) => c[0]), names: SPECIAL_CODES.map((c) => c[1]) },
        { key: "custom", label: T("ユーザー定義", "Custom"), note: T("基になる組み込みの表示形式を選択し、新しい表示形式に変更します。", "Type the number format code, using one of the existing codes as a starting point."), list: CUSTOM_CODES, custom: true },
    ];
    // The kind (and its settings) a format is one of, as the dialog opens on it.
    function kindOf(code) {
        const state = { places: 2, comma: false, symbol: "¥", negative: "minus" };
        for (const kind of FORMAT_KINDS) {
            if (kind.list) {
                if (!kind.custom && kind.list.includes(code)) return { kind, state, code };
                continue;
            }
            const tries = [{}];
            if (kind.places) for (let p = 0; p <= 10; p++) tries.push({ places: p });
            for (const t of tries) {
                for (const comma of kind.comma ? [false, true] : [false]) {
                    for (const symbol of kind.symbol ? ["¥", "$", ""] : ["¥"]) {
                        for (const [negative] of kind.negative ? NEGATIVES : [["minus"]]) {
                            const s = { ...state, ...t, comma, symbol, negative };
                            if (kind.code(s) === code) return { kind, state: s, code };
                        }
                    }
                }
            }
        }
        return { kind: FORMAT_KINDS[FORMAT_KINDS.length - 1], state, code };
    }
    // What a format shows of the active cell (null when it is not drawn here).
    function sampleText(cell, code) {
        const file = fileCode(code);
        const x = typeof cell.x === "number" ? cell.x : null;
        if (x === null) return cell.t ?? "";
        if (file === "@") return cell.t ?? String(x);
        const shown = formatNumber(x, file === "m/d/yyyy" ? "yyyy/m/d" : file === "m/d/yyyy h:mm" ? "yyyy/m/d h:mm" : file);
        return shown !== null ? shown : /^general$/i.test(file) ? generalFit(x, () => true) || String(x) : null;
    }
    function askSort() {
        if (!editable || busy || !sel || !view || sel.kind === "all" || !oneArea()) return;
        if (entry) commit(null);
        const v = view;
        const sheetName = v.sheet.name;
        // What is sorted: the cells selected, or the filter's range, or the data around the cell.
        let area;
        if (!single(sel) && sel.kind === "cells") area = [sel.r1, sel.c1, sel.r2, sel.c2];
        else if (v.filter && sel.ar >= v.filter[0][0] && sel.ar <= v.filter[1][0] && sel.ac >= v.filter[0][1] && sel.ac <= v.filter[1][1]) area = [v.filter[0][0], v.filter[0][1], v.filter[1][0], v.filter[1][1]];
        else area = currentRegion(sel.ar, sel.ac);
        const [r1, c1, r2, c2] = area;
        if (r2 - r1 < 1 && !v.filled.has(r1 * KEY + c1)) return;
        setSel(areaSel(r1, c1, r2, c2), false);
        // Headings: a first row of texts (as Excel guesses it).
        const firstTexts = [];
        let texts = 0;
        let other = false;
        for (let c = c1; c <= c2; c++) {
            const cell = v.cells.get(r1 * KEY + c);
            firstTexts.push((cell && cell.t) || "");
            if (cell && cell.t) {
                if (cell.k === "string") texts++;
                else other = true;
            }
        }
        const guess = texts > 0 && !other;
        closeMenu();
        closeDialog();
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg sortdlg"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, T("並べ替え", "Sort")));
        const tools = form.appendChild(el("div", "sorttools"));
        const add = tools.appendChild(el("button", null, T("レベルの追加", "Add Level")));
        add.type = "button";
        const del = tools.appendChild(el("button", null, T("レベルの削除", "Delete Level")));
        del.type = "button";
        const headLine = tools.appendChild(el("label"));
        const head = headLine.appendChild(el("input"));
        head.type = "checkbox";
        head.checked = guess && r2 > r1;
        headLine.appendChild(document.createTextNode(T("先頭行をデータの見出しとして使用する", "My data has headers")));
        const levels = form.appendChild(el("div", "levels"));
        const columnLabel = (c) => (head.checked && firstTexts[c - c1] ? firstTexts[c - c1] : T(`列 ${colName(c)}`, `Column ${colName(c)}`));
        let chosen = null;
        const level = (c, desc) => {
            const row = levels.appendChild(el("div", "level"));
            row.appendChild(el("span", "lbl", levels.children.length === 1 ? T("最優先されるキー", "Sort by") : T("次に優先されるキー", "Then by")));
            const col = row.appendChild(el("select"));
            col.className = "col";
            for (let x = c1; x <= c2; x++) col.appendChild(el("option", null, columnLabel(x))).value = colName(x);
            col.value = colName(c);
            // 並べ替えのキー: the values, or a color or an icon (as Excel's dialog).
            const on = row.appendChild(el("select"));
            on.className = "on";
            for (const [value, label] of [["values", T("セルの値", "Cell Values")], ["fill", T("セルの色", "Cell Color")], ["font", T("フォントの色", "Font Color")], ["icon", T("条件付き書式のアイコン", "Conditional Formatting Icon")]]) on.appendChild(el("option", null, label)).value = value;
            const order = row.appendChild(el("select"));
            order.className = "order";
            for (const [value, label] of [["asc", T("昇順", "Sort Ascending")], ["desc", T("降順", "Sort Descending")]]) order.appendChild(el("option", null, label)).value = value;
            order.value = desc ? "desc" : "asc";
            // By a color or an icon: the one (of those the column's cells show) and where it goes.
            const mark = row.appendChild(el("i", "swatch"));
            const look = row.appendChild(el("select"));
            look.className = "look";
            const place = row.appendChild(el("select"));
            place.className = "place";
            for (const [value, label] of [["top", T("上", "On Top")], ["bottom", T("下", "On Bottom")]]) place.appendChild(el("option", null, label)).value = value;
            const showMark = () => {
                const o = look.selectedOptions[0];
                mark.className = "swatch";
                mark.innerHTML = "";
                mark.style.background = "";
                if (!o) return;
                if (on.value === "icon") {
                    mark.classList.add("icon");
                    if (o.value) mark.innerHTML = (v.sheet.icons || {})[o.value] || "";
                    else mark.classList.add("none");
                } else if (o.value) mark.style.background = o.value;
                else if (on.value === "font") mark.style.background = "#000000";
                else mark.classList.add("none");
            };
            const fillLooks = () => {
                const shows = looksIn(v, head.checked ? r1 + 1 : r1, r2, colNumber(col.value));
                look.textContent = "";
                const add = (value, label) => (look.appendChild(el("option", null, label)).value = value);
                if (on.value === "fill") {
                    for (const c of shows.fills) add(c, c);
                    if (shows.noFill || shows.fills.size === 0) add("", T("塗りつぶしなし", "No Fill"));
                } else if (on.value === "font") {
                    for (const c of shows.fonts) add(c, c);
                    if (shows.autoFont || shows.fonts.size === 0) add("", T("自動", "Automatic"));
                } else if (on.value === "icon") {
                    for (const key of [...shows.icons].sort()) add(key, T(`アイコン ${Number(key.split(":")[1]) + 1}`, `Icon ${Number(key.split(":")[1]) + 1}`));
                    if (shows.noIcon || shows.icons.size === 0) add("", T("セルのアイコンなし", "No Cell Icon"));
                }
                showMark();
            };
            const showKind = () => {
                const byValues = on.value === "values";
                order.hidden = !byValues;
                mark.hidden = look.hidden = place.hidden = byValues;
                if (!byValues) fillLooks();
            };
            on.addEventListener("change", showKind);
            col.addEventListener("change", () => on.value !== "values" && fillLooks());
            look.addEventListener("change", showMark);
            row.refill = () => on.value !== "values" && fillLooks();
            showKind();
            row.addEventListener("mousedown", () => {
                if (chosen) chosen.classList.remove("on");
                chosen = row;
                row.classList.add("on");
            });
            return row;
        };
        level(sel.ac >= c1 && sel.ac <= c2 ? sel.ac : c1, false);
        head.addEventListener("change", () => {
            for (const s of levels.querySelectorAll("select.col")) for (const o of s.options) o.textContent = columnLabel(colNumber(o.value));
            for (const row of levels.children) row.refill();
        });
        add.addEventListener("click", () => {
            if (levels.children.length < 64) level(c1, false);
        });
        del.addEventListener("click", () => {
            const row = chosen || levels.lastChild;
            if (row && levels.children.length > 1) row.remove();
            chosen = null;
            levels.querySelectorAll(".level .lbl").forEach((l, i) => (l.textContent = i ? T("次に優先されるキー", "Then by") : T("最優先されるキー", "Sort by")));
        });
        const buttons = form.appendChild(el("div", "buttons"));
        buttons.appendChild(el("button", "ok", "OK")).type = "submit";
        const cancel = buttons.appendChild(el("button", null, T("キャンセル", "Cancel")));
        cancel.type = "button";
        cancel.addEventListener("click", closeDialog);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const keys = [...levels.children].map((row) => {
                const k = { by: row.querySelector("select.col").value };
                const on = row.querySelector("select.on").value;
                if (on === "values") {
                    if (row.querySelector("select.order").value === "desc") k.desc = true;
                    return k;
                }
                Object.assign(k, lookEdit(on, row.querySelector("select.look").value || null));
                if (row.querySelector("select.place").value === "bottom") k.desc = true;
                return k;
            });
            closeDialog();
            const range = r1 === r2 && c1 === c2 ? address(r1, c1) : `${address(r1, c1)}:${address(r2, c2)}`;
            postEdit([{ op: "sort", sheet: sheetName, range, keys, header: head.checked }]);
        });
        levels.querySelector("select").focus();
    }

