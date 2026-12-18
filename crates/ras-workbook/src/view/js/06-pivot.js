    // ---- pivot tables: 挿入 > ピボットテーブル, and the list of the fields of the pivot table of
    // the active cell (ピボットテーブルのフィールド) in the pane at the right, as Excel shows it
    // while a cell of one is selected. What they show is what the workbook tells of them
    // (`view.sheet.pivots`); what is changed goes as the edits `pivot`, `pivotEdit`,
    // `pivotRefresh` and `pivotDelete`.

    // The pivot table of the cell (r, c) (from 0) of the sheet shown, its filters with it.
    function pivotAt(r, c) {
        if (!view) return null;
        return (view.sheet.pivots || []).find((p) => p.whole && r >= p.whole[0] && r <= p.whole[2] && c >= p.whole[1] && c <= p.whole[3]) || null;
    }
    // The pivot table of the active cell (none while an object is selected).
    function activePivot() {
        return sel && !selected && pivotAt(sel.ar, sel.ac);
    }
    // The pane follows the active cell into and out of a pivot table (and what it shows when it
    // was changed): drawn again only then.
    let pivotShown = null;
    function placePivotList() {
        const p = view && activePivot();
        const key = p ? `${view.sheet.name}\n${JSON.stringify(p)}` : null;
        if (key === pivotShown) return;
        pivotShown = key;
        if (paneMode() === "pivot" || paneMode() === "format") renderPane();
    }
    // A pivot table with no field on it yet (none on its rows, columns or values) shows, as
    // Excel's does, a box over its cells: its name, a picture of the fields put on a table, and
    // what to do. (Under the objects; the cells under it are clicked through it.)
    const PIVOT_HOLD_ART =
        '<svg viewBox="0 0 120 96" aria-hidden="true"><g fill="none" stroke-width="1.5">' +
        '<rect x="4" y="8" width="44" height="30" rx="2" fill="#dbe8f7" stroke="#7ea6d6"/>' +
        '<path d="M4 18h44M4 28h44M19 8v30M33 8v30" stroke="#7ea6d6"/>' +
        '<rect x="62" y="4" width="54" height="88" rx="2" fill="#f4f7fb" stroke="#9aa9bb"/>' +
        '<path d="M70 14h38M70 22h30" stroke="#9aa9bb"/>' +
        '<rect x="70" y="30" width="7" height="7" stroke="#9aa9bb"/><rect x="70" y="42" width="7" height="7" fill="#fff" stroke="#9aa9bb"/><rect x="70" y="54" width="7" height="7" stroke="#9aa9bb"/>' +
        '<path d="M71.5 45.5l2 2 3.5-4" stroke="#3a7d44"/><path d="M82 33.5h26M82 45.5h26M82 57.5h20" stroke="#a9c6ea" stroke-width="3"/>' +
        '<rect x="70" y="68" width="17" height="9" stroke="#9aa9bb"/><rect x="91" y="68" width="17" height="9" stroke="#9aa9bb"/><rect x="70" y="80" width="17" height="9" stroke="#9aa9bb"/><rect x="91" y="80" width="17" height="9" stroke="#9aa9bb"/>' +
        '<circle cx="50" cy="44" r="14" fill="#fff" stroke="#9aa9bb"/><path d="M44 44l4 4 8-8" stroke="#3a7d44" stroke-width="2"/>' +
        "</g></svg>";
    const pivotEmpty = (p) => !p.rows.length && !p.columns.length && !p.values.length;
    function placePivotHolds() {
        const v = view;
        if (!v) return;
        const holds = v.pivotHolds || (v.pivotHolds = new Map());
        const empty = (v.sheet.pivots || []).filter((p) => p.cells && pivotEmpty(p));
        for (const [name, div] of holds)
            if (!empty.some((p) => p.name === name)) {
                div.remove();
                holds.delete(name);
            }
        if (!empty.length) return;
        const layer = v.pivotLayer || (v.pivotLayer = v.wrap.insertBefore(el("div", "pvholds"), v.wrap.querySelector(".objs")));
        for (const p of empty) {
            let div = holds.get(p.name);
            if (!div) {
                div = layer.appendChild(el("div", "pvhold"));
                div.appendChild(el("div", "pvholdname"));
                div.appendChild(el("div", "pvholdart")).innerHTML = PIVOT_HOLD_ART;
                div.appendChild(el("div", "pvholdtip"));
                holds.set(p.name, div);
            }
            div.firstChild.textContent = p.name;
            div.lastChild.textContent = editable
                ? T("レポートを作成するには、[ピボットテーブルのフィールド] リストからフィールドを選択してください", "To build a report, choose fields from the PivotTable Field List")
                : "";
            const [r1, c1, r2, c2] = p.cells;
            const b = boxOf(r1, c1, r2, c2);
            div.hidden = !b;
            if (b) Object.assign(div.style, { left: `${b.x}px`, top: `${b.y}px`, width: `${b.w}px`, height: `${b.h}px` });
            pinTo(div, pinOf(v, b));
        }
    }
    const pivotSheetText = (name) => `'${name.replace(/'/g, "''")}'!`;
    // The functions of the values, by the names the edits take, with the names Excel gives them.
    function pivotFunctions() {
        return [
            ["sum", T("合計", "Sum")],
            ["count", T("個数", "Count")],
            ["average", T("平均", "Average")],
            ["max", T("最大", "Max")],
            ["min", T("最小", "Min")],
            ["product", T("積", "Product")],
            ["countNums", T("数値の個数", "Count Numbers")],
            ["stdDev", T("標本標準偏差", "StdDev")],
            ["stdDevp", T("標準偏差", "StdDevp")],
            ["var", T("標本分散", "Var")],
            ["varp", T("分散", "Varp")],
        ];
    }
    // The name Excel gives a value field (`合計 / 売上`, `Sum of Sales`), in the table's language.
    function pivotValueName(fn, field, japanese) {
        const ja = { sum: "合計", count: "個数", average: "平均", max: "最大", min: "最小", product: "積", countNums: "数値の個数", stdDev: "標本標準偏差", stdDevp: "標準偏差", var: "標本分散", varp: "分散" };
        const en = { sum: "Sum", count: "Count", average: "Average", max: "Max", min: "Min", product: "Product", countNums: "Count", stdDev: "StdDev", stdDevp: "StdDevp", var: "Var", varp: "Varp" };
        return japanese ? `${ja[fn] || ja.sum} / ${field}` : `${en[fn] || en.sum} of ${field}`;
    }
    // The values of a pivot table as the edits take them (their names only when not Excel's).
    function pivotValues(p) {
        return p.values.map((v) => ({
            field: v.field,
            function: v.function,
            name: v.name === pivotValueName(v.function, v.field, p.japanese) ? undefined : v.name,
            format: v.numberFormat || undefined,
        }));
    }
    // Its axes as the edits take them: the names of their fields (`Σ 値` among them for the values).
    function pivotAxes(p) {
        const axes = { rows: [...p.rows], columns: [...p.columns], filters: p.filters.map((f) => f.field) };
        // (Two values or more: `Σ 値` is on the columns, or the rows, as Excel shows it.)
        if (p.values.length > 1 && !axes.rows.concat(axes.columns).some(isValuesName)) (p.valuesOnRows ? axes.rows : axes.columns).push(p.japanese ? "Σ 値" : "Σ Values");
        return axes;
    }
    const isValuesName = (n) => n.startsWith("Σ");
    // A field whose items are numbers (or that has none to list) sums; any other counts.
    const pivotSums = (f) => !!f && f.numbers;

    // 挿入 > ピボットテーブル: the data (a table, or the cells around the active cell) and where
    // to put it: on a new sheet (A3 of it, the sheet put before the one shown, as Excel puts
    // it), or at a cell of a sheet there is; it is made empty, and its fields are then chosen
    // in the pane.
    function askPivot() {
        if (!editable || busy || !sel || !view || sel.kind !== "cells" || !oneArea()) return;
        if (entry) commit(null);
        if (pivotAt(sel.ar, sel.ac)) {
            showError(T("ピボットテーブルの中には、ピボットテーブルを作成できません。", "A PivotTable cannot be made inside a PivotTable."));
            return;
        }
        const sheet = view.sheet;
        const table = (sheet.tables || []).find((t) => t.ref && sel.ar >= t.ref[0] && sel.ar <= t.ref[2] && sel.ac >= t.ref[1] && sel.ac <= t.ref[3]);
        const s = single(sel) ? regionAround(sel.ar, sel.ac) : sel;
        const form = openDialog(T("ピボットテーブルの作成", "Create PivotTable"), "pivotdlg pivotnew");
        form.appendChild(el("div", "pvq", T("分析するデータを選択してください", "Choose the data that you want to analyze")));
        const source = field(form, T("テーブル/範囲:", "Table/Range:"));
        source.value = table ? table.name : pivotSheetText(sheet.name) + absText(s).slice(1);
        form.appendChild(el("div", "pvq", T("ピボットテーブル レポートを配置する場所を選択してください", "Choose where you want the PivotTable report to be placed")));
        const place = (value, label, on) => {
            const line = form.appendChild(el("label", "radio"));
            const radio = line.appendChild(el("input"));
            radio.type = "radio";
            radio.name = "pvplace";
            radio.value = value;
            radio.checked = on;
            line.appendChild(document.createTextNode(label));
            return radio;
        };
        // (A new sheet, as Excel chooses unless the structure of the workbook is protected.)
        const newSheet = place("new", T("新しいワークシート", "New Worksheet"), !bookProtection);
        const existing = place("existing", T("既存のワークシート", "Existing Worksheet"), !!bookProtection);
        newSheet.disabled = !!bookProtection;
        const at = field(form, T("場所:", "Location:"));
        at.parentElement.classList.add("pvat");
        // (By the data, a column away from it, as there is room there.)
        at.value = pivotSheetText(sheet.name) + `$${colName(Math.min(s.c2 + 2, MAXC - 1))}$${s.r1 + 1}`;
        const onNew = () => newSheet.checked;
        const placing = () => {
            at.disabled = onNew();
            at.setCustomValidity("");
        };
        for (const r of [newSheet, existing])
            r.addEventListener("change", () => {
                placing();
                if (!onNew()) {
                    at.focus();
                    at.select();
                }
            });
        placing();
        form.appendChild(el("div", "hint", T("場所は、ピボットテーブルの左上のセルです。", "The location is the top left cell of the PivotTable.")));
        dialogButtons(form);
        const sourceText = () => {
            const t = source.value.trim().replace(/^=/, "");
            const ref = parseRef(t, sheet);
            if (ref && ref.kind === "cells") return { text: pivotSheetText(ref.sheet.name) + rangeText(ref), ref };
            // (A table or a name: the workbook looks it up.)
            return t && !t.includes("!") ? { text: t, ref: null } : null;
        };
        // The name Excel gives the new sheet: Sheet<n>, the first n not taken.
        const newSheetName = () => {
            const taken = (name) => data.sheets.some((x) => x.name.toLowerCase() === name.toLowerCase() || (x.codeName || "").toLowerCase() === name.toLowerCase());
            let n = data.sheets.length + 1;
            while (taken(`Sheet${n}`)) n++;
            return `Sheet${n}`;
        };
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const src = sourceText();
            if (!src) {
                source.setCustomValidity(T("参照が正しくありません", "Invalid reference"));
                source.reportValidity();
                return;
            }
            if (onNew()) {
                closeDialog();
                const name = newSheetName();
                // (The new sheet is shown, A3 of it selected: its fields are listed.)
                sels[name] = { kind: "cells", nr: 2, nc: 0, fr: 2, fc: 0, areas: [] };
                remember({ sheet: name, sels });
                if (paneMode() === null) remember({ pane: "pivot" });
                postEdit([
                    { op: "sheet", action: "add", sheet: sheet.name, name },
                    { op: "moveSheet", sheet: name, before: sheet.name },
                    { op: "pivot", sheet: name, range: "A3", source: src.text },
                ]);
                return;
            }
            const dest = parseRef(at.value, sheet);
            const inside = dest && src.ref && dest.sheet === src.ref.sheet && dest.r1 >= src.ref.r1 && dest.r1 <= src.ref.r2 && dest.c1 >= src.ref.c1 && dest.c1 <= src.ref.c2;
            if (!dest || dest.kind !== "cells" || inside) {
                at.setCustomValidity(inside ? T("ソースのデータに重なる場所には置けません", "It cannot be put over its data") : T("参照が正しくありません", "Invalid reference"));
                at.reportValidity();
                return;
            }
            closeDialog();
            const cell = `${colName(dest.c1)}${dest.r1 + 1}`;
            // (The new table's cell is selected: its fields are listed.)
            goTo(pivotSheetText(dest.sheet.name) + cell);
            if (paneMode() === null) remember({ pane: "pivot" });
            postEdit([{ op: "pivot", sheet: dest.sheet.name, range: cell, source: src.text }]);
        });
        for (const input of [source, at]) input.addEventListener("input", () => input.setCustomValidity(""));
        source.focus();
        source.select();
    }

    // The pane: the fields of the source (a check puts one on the table, as Excel does: a field
    // of numbers among the values, any other on the rows), the four areas (フィルター, 列, 行,
    // 値), whose fields are dragged between them or moved with their menus, and the table's
    // layout, grand totals and style; 更新 and 削除.
    function pivotPane(body, p) {
        const sheet = view.sheet.name;
        const edit = (change) => postEdit([{ op: "pivotEdit", sheet, table: p.name, ...change }]);
        const axes = pivotAxes(p);
        const values = pivotValues(p);
        const placed = (name) => axes.rows.includes(name) || axes.columns.includes(name) || axes.filters.includes(name) || values.some((v) => v.field === name);
        const top = body.appendChild(el("div", "pvtop"));
        top.appendChild(el("b", null, p.name));
        top.appendChild(el("span", "pvsource", T(`ソース: ${p.source}`, `Source: ${p.source}`)));
        // ---- the fields
        body.appendChild(el("div", "pvhead", T("レポートに追加するフィールドを選択してください:", "Choose fields to add to report:")));
        const list = body.appendChild(el("div", "pvfields"));
        for (const f of p.fields) {
            const line = list.appendChild(el("label", "pvfield"));
            line.draggable = !f.grouped;
            const box = line.appendChild(el("input"));
            box.type = "checkbox";
            box.checked = placed(f.name);
            box.disabled = f.grouped;
            line.appendChild(el("span", null, f.name));
            if (f.hidden.length && f.place !== "hidden") line.appendChild(el("span", "pvfiltered", "▼")).title = T("アイテムを絞り込んでいます", "Some items are hidden");
            box.addEventListener("change", () => {
                if (box.checked) {
                    if (pivotSums(f)) edit({ values: [...values, { field: f.name, function: "sum" }] });
                    else edit({ rows: [...axes.rows, f.name] });
                } else {
                    const drop = (list) => list.filter((n) => n !== f.name);
                    edit({ rows: drop(axes.rows), columns: drop(axes.columns), filters: drop(axes.filters), values: values.filter((v) => v.field !== f.name) });
                }
            });
            line.addEventListener("dragstart", (e) => e.dataTransfer.setData("text/x-pivot", JSON.stringify({ name: f.name })));
        }
        // ---- the areas
        body.appendChild(el("div", "pvhead", T("次のボックス間でフィールドをドラッグしてください:", "Drag fields between areas below:")));
        const grid = body.appendChild(el("div", "pvareas"));
        const AREAS = [
            ["filters", T("フィルター", "Filters")],
            ["columns", T("列", "Columns")],
            ["rows", T("行", "Rows")],
            ["values", T("値", "Values")],
        ];
        // `name` (or the value field `at`) moved from the area `from` to `to` at `index` (the end: null).
        const move = (from, name, to, index, at) => {
            const next = { rows: [...axes.rows], columns: [...axes.columns], filters: [...axes.filters] };
            let vals = values.map((v) => ({ ...v }));
            const sigma = isValuesName(name);
            if (to === "values") {
                if (sigma) return;
                if (from === "values") {
                    const [v] = vals.splice(at, 1);
                    vals.splice(index === null ? vals.length : Math.min(index, vals.length), 0, v);
                    return edit({ values: vals });
                }
                const f = p.fields.find((x) => x.name === name);
                for (const k of Object.keys(next)) next[k] = next[k].filter((n) => n !== name);
                vals.push({ field: name, function: f && !pivotSums(f) ? "count" : "sum" });
                return edit({ ...next, values: vals });
            }
            if (sigma && to === "filters") return;
            if (from === "values") {
                vals.splice(at, 1);
                // (A value field dragged to an axis: its field goes there, as in Excel.)
                for (const k of Object.keys(next)) next[k] = next[k].filter((n) => n !== name);
            } else {
                for (const k of Object.keys(next)) {
                    const i = next[k].indexOf(name);
                    if (i < 0) continue;
                    next[k].splice(i, 1);
                    if (k === to && index !== null && i < index) index--;
                }
            }
            next[to].splice(index === null ? next[to].length : Math.min(index, next[to].length), 0, name);
            edit(from === "values" ? { ...next, values: vals } : next);
        };
        const remove = (from, name, at) => {
            if (from === "values") return edit({ values: values.filter((_, i) => i !== at) });
            if (isValuesName(name)) return;
            edit({ [from]: axes[from].filter((n) => n !== name) });
        };
        for (const [key, label] of AREAS) {
            const area = grid.appendChild(el("div", `pvarea pv-${key}`));
            area.appendChild(el("div", "pvlabel", label));
            const chips = area.appendChild(el("div", "pvchips"));
            const items = key === "values" ? values.map((v, i) => ({ name: p.values[i].name, field: v.field, at: i })) : axes[key].map((n) => ({ name: n, field: n }));
            items.forEach((it, i) => {
                const chip = chips.appendChild(el("div", "pvchip"));
                chip.draggable = true;
                chip.appendChild(el("span", null, it.name));
                const f = p.fields.find((x) => x.name === it.field);
                if (key !== "values" && f && f.hidden.length) chip.appendChild(el("span", "pvfiltered", "▼"));
                if (key === "filters") {
                    const pf = p.filters.find((x) => x.field === it.name);
                    chip.appendChild(el("span", "pvpage", pf && pf.item !== null ? pf.item : T("(すべて)", "(All)")));
                }
                const more = chip.appendChild(el("button", "pvmore"));
                more.type = "button";
                more.title = T("フィールドの設定", "Field settings");
                more.appendChild(el("span", "chev"));
                more.addEventListener("click", () => {
                    const pop = openPop(more, "pvmenu");
                    const last = items.length - 1;
                    if (i > 0) popItem(pop, T("上へ移動", "Move Up"), () => move(key, it.name, key, i - 1, it.at));
                    if (i < last) popItem(pop, T("下へ移動", "Move Down"), () => move(key, it.name, key, i + 2, it.at));
                    for (const [to, text] of [
                        ["filters", T("レポート フィルターに移動", "Move to Report Filter")],
                        ["rows", T("行ラベルに移動", "Move to Row Labels")],
                        ["columns", T("列ラベルに移動", "Move to Column Labels")],
                        ["values", T("値に移動", "Move to Values")],
                    ]) {
                        if (to === key || (isValuesName(it.name) && (to === "filters" || to === "values"))) continue;
                        popItem(pop, text, () => move(key, key === "values" ? it.field : it.name, to, null, it.at));
                    }
                    if (!isValuesName(it.name)) popItem(pop, T("フィールドの削除", "Remove Field"), () => remove(key, it.name, it.at));
                    if (key === "values") popItem(pop, T("値フィールドの設定…", "Value Field Settings…"), () => askPivotValue(p, it.at));
                    else if (f && key === "filters") popItem(pop, T("表示するアイテム…", "Item to Show…"), () => askPivotPage(p, f));
                    else if (f) {
                        popItem(pop, T("表示するアイテム…", "Items to Show…"), () => askPivotItems(p, f));
                        popItem(pop, T("昇順で並べ替え", "Sort A to Z"), () => edit({ sort: { [f.name]: "ascending" } }));
                        popItem(pop, T("降順で並べ替え", "Sort Z to A"), () => edit({ sort: { [f.name]: "descending" } }));
                        popItem(pop, f.subtotals ? T("小計を表示しない", "Do Not Show Subtotals") : T("小計を表示する", "Show Subtotals"), () => edit({ subtotals: { [f.name]: !f.subtotals } }));
                    }
                });
                chip.addEventListener("dragstart", (e) => e.dataTransfer.setData("text/x-pivot", JSON.stringify({ from: key, name: key === "values" ? it.field : it.name, at: it.at })));
                chip.dataset.index = i;
            });
            area.addEventListener("dragover", (e) => {
                if (!e.dataTransfer.types.includes("text/x-pivot")) return;
                e.preventDefault();
                area.classList.add("over");
            });
            area.addEventListener("dragleave", () => area.classList.remove("over"));
            area.addEventListener("drop", (e) => {
                area.classList.remove("over");
                const text = e.dataTransfer.getData("text/x-pivot");
                if (!text) return;
                e.preventDefault();
                const d = JSON.parse(text);
                const onChip = e.target.closest && e.target.closest(".pvchip");
                const index = onChip && onChip.parentNode === chips ? Number(onChip.dataset.index) : null;
                if (!d.from) {
                    // (From the list of fields: where it is now, if anywhere, leaves it.)
                    const from = ["rows", "columns", "filters"].find((k) => axes[k].includes(d.name)) || "list";
                    if (from === "list" && key === "values") return edit({ values: [...values, { field: d.name, function: pivotSums(p.fields.find((x) => x.name === d.name)) ? "sum" : "count" }] });
                    if (from === "list") return edit({ [key]: index === null ? [...axes[key], d.name] : [...axes[key].slice(0, index), d.name, ...axes[key].slice(index)] });
                    return move(from, d.name, key, index);
                }
                move(d.from, d.name, key, index, d.at);
            });
        }
        // ---- the layout, the grand totals, the style
        const opts = body.appendChild(el("div", "pvopts"));
        const row = (label) => {
            const line = opts.appendChild(el("label", "pvopt"));
            line.appendChild(el("span", "lbl", label));
            return line;
        };
        const layout = row(T("レポートのレイアウト", "Report Layout")).appendChild(el("select"));
        for (const [v, text] of [["compact", T("コンパクト形式", "Compact Form")], ["outline", T("アウトライン形式", "Outline Form")], ["tabular", T("表形式", "Tabular Form")]]) layout.appendChild(el("option", null, text)).value = v;
        layout.value = p.layout;
        layout.addEventListener("change", () => edit({ layout: layout.value }));
        const style = row(T("スタイル", "Style")).appendChild(el("select"));
        style.appendChild(el("option", null, T("なし", "None"))).value = "";
        for (const family of ["Light", "Medium", "Dark"]) for (let n = 1; n <= 28; n++) style.appendChild(el("option", null, `PivotStyle${family}${n}`)).value = `PivotStyle${family}${n}`;
        style.value = p.style || "";
        style.addEventListener("change", () => edit({ style: style.value }));
        const grand = (label, key, on) => {
            const line = opts.appendChild(el("label", "pvcheck"));
            const box = line.appendChild(el("input"));
            box.type = "checkbox";
            box.checked = on;
            line.appendChild(document.createTextNode(label));
            box.addEventListener("change", () => edit({ grandTotals: { [key]: box.checked } }));
        };
        grand(T("行の総計を表示する（右端の列）", "Grand totals for rows (the last column)"), "rows", p.rowGrandTotals);
        grand(T("列の総計を表示する（下端の行）", "Grand totals for columns (the last row)"), "columns", p.columnGrandTotals);
        // ---- when it is refreshed (of its cache: every pivot table of the same source)
        opts.appendChild(el("div", "pvhead", T("更新のタイミング", "When to refresh")));
        const when = (label, title, key, on) => {
            const line = opts.appendChild(el("label", "pvcheck"));
            line.title = title;
            const box = line.appendChild(el("input"));
            box.type = "checkbox";
            box.checked = on;
            line.appendChild(document.createTextNode(label));
            box.addEventListener("change", () => edit({ [key]: box.checked }));
        };
        when(
            T("自動更新（ソースのデータが変わったら更新する）", "Auto Refresh (when the source data changes)"),
            T("ソースのセルを変えると、このピボットテーブルを更新します", "Changing a cell of the source refreshes the PivotTable"),
            "autoRefresh",
            !!p.autoRefresh,
        );
        when(
            T("ファイルを開くときにデータを更新する", "Refresh data when opening the file"),
            T("Excel やマクロの実行でブックを開くときに更新します", "Excel, and a macro run, refresh it when they open the workbook"),
            "refreshOnLoad",
            !!p.refreshOnLoad,
        );
        const buttons = body.appendChild(el("div", "pvbuttons"));
        const button = (label, title, act) => {
            const b = buttons.appendChild(el("button", "pnew", label));
            b.type = "button";
            b.title = title;
            b.addEventListener("click", act);
        };
        button(T("更新", "Refresh"), T("ソースのデータを読み直します", "Reads the data of the source again"), () => postEdit([{ op: "pivotRefresh", sheet, table: p.name }]));
        button(T("名前の変更…", "Rename…"), T("ピボットテーブルの名前を変えます", "Renames the PivotTable"), () => askPivotName(p));
        button(T("削除", "Delete"), T("ピボットテーブルを削除します（セルは空になります）", "Deletes the PivotTable (its cells are emptied)"), () => postEdit([{ op: "pivotDelete", sheet, table: p.name }]));
    }

    // 値フィールドの設定: its name, how it sums, the format of its numbers.
    function askPivotValue(p, at) {
        const v = p.values[at];
        const form = openDialog(T("値フィールドの設定", "Value Field Settings"), "pivotdlg");
        form.appendChild(el("div", "hint", T(`ソース名: ${v.field}`, `Source Name: ${v.field}`)));
        const name = field(form, T("名前の指定:", "Custom Name:"));
        name.value = v.name;
        const line = form.appendChild(el("label"));
        line.appendChild(el("span", "lbl", T("集計の方法:", "Summarize value field by:")));
        const fn = line.appendChild(el("select"));
        for (const [k, text] of pivotFunctions()) fn.appendChild(el("option", null, text)).value = k;
        fn.value = v.function;
        // (The name Excel gave follows the function chosen.)
        fn.addEventListener("change", () => {
            if (name.value === pivotValueName(v.function, v.field, p.japanese) || name.value === pivotValueName(fn.dataset.was || v.function, v.field, p.japanese)) name.value = pivotValueName(fn.value, v.field, p.japanese);
            fn.dataset.was = fn.value;
        });
        const format = field(form, T("表示形式:", "Number Format:"));
        format.value = v.numberFormat || "";
        format.placeholder = T("G/標準（例: #,##0）", "General (e.g. #,##0)");
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            const list = pivotValues(p);
            const n = name.value.trim();
            list[at] = { field: v.field, function: fn.value, name: !n || n === pivotValueName(fn.value, v.field, p.japanese) ? undefined : n, format: format.value.trim() || undefined };
            postEdit([{ op: "pivotEdit", sheet: view.sheet.name, table: p.name, values: list }]);
        });
        name.focus();
        name.select();
    }
    // The items a field of the rows or the columns shows (as its filter's check boxes).
    function askPivotItems(p, f) {
        const form = openDialog(T(`表示するアイテム: ${f.name}`, `Items to show: ${f.name}`), "pivotdlg pvitems");
        const box = form.appendChild(el("div", "pvitemlist"));
        const all = box.appendChild(el("label", "pvall"));
        const allBox = all.appendChild(el("input"));
        allBox.type = "checkbox";
        all.appendChild(document.createTextNode(T("(すべて選択)", "(Select All)")));
        const boxes = f.items.map((item) => {
            const line = box.appendChild(el("label"));
            const b = line.appendChild(el("input"));
            b.type = "checkbox";
            b.checked = !f.hidden.includes(item);
            line.appendChild(document.createTextNode(item === "" ? T("(空白)", "(blank)") : item));
            b.addEventListener("change", sync);
            return b;
        });
        function sync() {
            const on = boxes.filter((b) => b.checked).length;
            allBox.checked = on === boxes.length;
            allBox.indeterminate = on > 0 && on < boxes.length;
        }
        sync();
        allBox.addEventListener("change", () => {
            for (const b of boxes) b.checked = allBox.checked;
            sync();
        });
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const shown = f.items.filter((_, i) => boxes[i].checked);
            if (!shown.length) {
                allBox.setCustomValidity(T("少なくとも 1 つのアイテムを選んでください", "Choose at least one item"));
                allBox.reportValidity();
                return;
            }
            closeDialog();
            postEdit([{ op: "pivotEdit", sheet: view.sheet.name, table: p.name, show: { [f.name]: shown.length === f.items.length ? null : shown } }]);
        });
        allBox.addEventListener("change", () => allBox.setCustomValidity(""));
    }
    // The item a filter shows ((すべて): all of them).
    function askPivotPage(p, f) {
        const form = openDialog(T(`フィルター: ${f.name}`, `Filter: ${f.name}`), "pivotdlg");
        const line = form.appendChild(el("label"));
        line.appendChild(el("span", "lbl", T("表示するアイテム:", "Item to show:")));
        const pick = line.appendChild(el("select"));
        pick.appendChild(el("option", null, T("(すべて)", "(All)"))).value = "\u0000";
        for (const item of f.items) pick.appendChild(el("option", null, item === "" ? T("(空白)", "(blank)") : item)).value = item;
        const now = p.filters.find((x) => x.field === f.name);
        pick.value = now && now.item !== null ? now.item : "\u0000";
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            postEdit([{ op: "pivotEdit", sheet: view.sheet.name, table: p.name, filter: { [f.name]: pick.value === "\u0000" ? null : pick.value } }]);
        });
        pick.focus();
    }
    function askPivotName(p) {
        const form = openDialog(T("ピボットテーブル名", "PivotTable Name"), "pivotdlg");
        const name = field(form, T("名前:", "Name:"));
        name.value = p.name;
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const n = name.value.trim();
            if (!n) return;
            closeDialog();
            if (n !== p.name) postEdit([{ op: "pivotEdit", sheet: view.sheet.name, table: p.name, rename: n }]);
        });
        name.focus();
        name.select();
    }
