    // ---- 挿入 > グラフ: a chart of the cells selected; and, for the chart selected (図形の書式 >
    // グラフ), its kind, its data, its title and its legend changed. The charts are the kinds
    // the grid draws; the edit (`chart`) writes them as Excel's ribbon does.

    // The kinds of charts as Excel's menus group them: [heading, [[kind, name]]].
    const CHART_KINDS = [
        [T("縦棒", "Column"), [["column", T("集合縦棒", "Clustered Column")], ["columnStacked", T("積み上げ縦棒", "Stacked Column")], ["columnStacked100", T("100% 積み上げ縦棒", "100% Stacked Column")]]],
        [T("横棒", "Bar"), [["bar", T("集合横棒", "Clustered Bar")], ["barStacked", T("積み上げ横棒", "Stacked Bar")], ["barStacked100", T("100% 積み上げ横棒", "100% Stacked Bar")]]],
        [
            T("折れ線", "Line"),
            [
                ["line", T("折れ線", "Line")],
                ["lineStacked", T("積み上げ折れ線", "Stacked Line")],
                ["lineStacked100", T("100% 積み上げ折れ線", "100% Stacked Line")],
                ["lineMarkers", T("マーカー付き折れ線", "Line with Markers")],
                ["lineMarkersStacked", T("マーカー付き積み上げ折れ線", "Stacked Line with Markers")],
                ["lineMarkersStacked100", T("マーカー付き 100% 積み上げ折れ線", "100% Stacked Line with Markers")],
            ],
        ],
        [T("円", "Pie"), [["pie", T("円", "Pie")], ["doughnut", T("ドーナツ", "Doughnut")]]],
        [T("面", "Area"), [["area", T("面", "Area")], ["areaStacked", T("積み上げ面", "Stacked Area")], ["areaStacked100", T("100% 積み上げ面", "100% Stacked Area")]]],
        [
            T("散布図", "Scatter"),
            [
                ["scatter", T("散布図", "Scatter")],
                ["scatterSmooth", T("散布図 (平滑線とマーカー)", "Scatter with Smooth Lines and Markers")],
                ["scatterSmoothNoMarkers", T("散布図 (平滑線)", "Scatter with Smooth Lines")],
                ["scatterLines", T("散布図 (直線とマーカー)", "Scatter with Straight Lines and Markers")],
                ["scatterLinesNoMarkers", T("散布図 (直線)", "Scatter with Straight Lines")],
            ],
        ],
        [T("レーダー", "Radar"), [["radar", T("レーダー", "Radar")], ["radarMarkers", T("マーカー付きレーダー", "Radar with Markers")], ["radarFilled", T("塗りつぶしレーダー", "Filled Radar")]]],
    ];
    // The menu of the kinds: `pick(kind)` for the one chosen; `now`: the kind checked.
    function chartMenu(pop, pick, now) {
        for (const [heading, kinds] of CHART_KINDS) {
            pop.appendChild(el("div", "phead", heading));
            for (const [kind, name] of kinds) {
                const b = popItem(pop, name, () => pick(kind));
                b.dataset.chart = kind;
                if (kind === now) b.classList.add("on");
            }
        }
    }
    // 挿入 > グラフ: of the cells selected (of one cell: the data around it), in the middle of
    // what the window shows, as Excel puts a new chart; it is selected then.
    function insertChart(kind) {
        if (!editable || busy || !sel || !view) return;
        if (entry) commit(null);
        const v = view;
        const [r1, c1, r2, c2] = sel.kind === "all" ? [0, 0, Math.max(0, v.sheet.rows - 1), Math.max(0, v.sheet.cols - 1)] : dataArea();
        let filled = false;
        for (const key of v.filled) {
            const [r, c] = [Math.floor(key / KEY), key % KEY];
            if (r >= r1 && r <= r2 && c >= c1 && c <= c2) {
                filled = true;
                break;
            }
        }
        if (!filled) {
            showError(T("グラフを作成するには、データの入っているセルを選択してください。", "To create a chart, select cells that contain data."));
            return;
        }
        const g = $("grid");
        const z = Z();
        const round = (n) => Math.round(Math.max(0, n));
        const dx = round((g.scrollLeft + g.clientWidth / 2) / z - v.head - 240);
        const dy = round((g.scrollTop + g.clientHeight / 2) / z - v.table.tHead.offsetHeight - 144);
        pickAfter(null);
        postEdit([{ op: "chart", sheet: v.sheet.name, type: kind, source: `${address(r1, c1)}:${address(r2, c2)}`, at: "A1", dx, dy }]);
    }
    // The chart selected, as `chart` changes it ({ type, series, title, legend }); null for
    // another object, and for a chart of a kind that is not changed here.
    function chartModel(obj) {
        return (obj && obj.chart && obj.chart.model) || null;
    }
    function changeChart(change) {
        const obj = selectedObj;
        if (!editable || busy || !view || !chartModel(obj)) return;
        pickAfter(keyOf(obj));
        postEdit([{ op: "chart", sheet: view.sheet.name, chart: obj.name, ...change }]);
    }
    // The cells of the chart's series (all of them on one sheet): what データの選択 shows as
    // the range of the data, and whether the series are its rows.
    function chartSource(model) {
        let on = null;
        let box = null;
        // (Values along a row: the series are rows.)
        let [wide, tall] = [0, 0];
        for (const s of model.series) {
            for (const text of [s.name, s.categories, s.values]) {
                if (!text) continue;
                const ref = parseRef(text, view.sheet);
                if (!ref || (on && ref.sheet !== on)) return null;
                on = ref.sheet;
                box = box ? { r1: Math.min(box.r1, ref.r1), c1: Math.min(box.c1, ref.c1), r2: Math.max(box.r2, ref.r2), c2: Math.max(box.c2, ref.c2) } : { r1: ref.r1, c1: ref.c1, r2: ref.r2, c2: ref.c2 };
                if (text === s.values && ref.r1 === ref.r2 && ref.c1 !== ref.c2) wide++;
                if (text === s.values && ref.r1 !== ref.r2) tall++;
            }
        }
        if (!box) return null;
        return { text: `=${sheetPrefix(on.name)}${absText(box).slice(1)}`, rows: wide > tall };
    }
    // データの選択: the range of the chart's data, and whether its series are rows or columns.
    function askChartData() {
        const obj = selectedObj;
        const model = chartModel(obj);
        if (!editable || busy || !view || !model) return;
        const now = chartSource(model);
        const form = openDialog(T("データ ソースの選択", "Select Data Source"), "chartdlg");
        const range = field(form, T("グラフ データの範囲:", "Chart data range:"));
        range.value = now ? now.text : "";
        form.appendChild(el("div", "lbl", T("系列", "Series in")));
        const pick = (value, text, checked) => {
            const line = form.appendChild(el("label", "radio"));
            const radio = line.appendChild(el("input"));
            radio.type = "radio";
            radio.name = "plotBy";
            radio.value = value;
            radio.checked = checked;
            line.appendChild(document.createTextNode(text));
            return radio;
        };
        const rows = pick("rows", T("行", "Rows"), !!(now && now.rows));
        pick("columns", T("列", "Columns"), !(now && now.rows));
        dialogButtons(form);
        range.addEventListener("input", () => range.setCustomValidity(""));
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const ref = range.value.trim() ? parseRef(range.value.trim(), view.sheet) : null;
            if (!ref || ref.kind !== "cells") {
                range.setCustomValidity(T("グラフ データの範囲が正しくありません。", "The chart data range is not valid."));
                range.reportValidity();
                return;
            }
            closeDialog();
            const area = ref.r1 === ref.r2 && ref.c1 === ref.c2 ? address(ref.r1, ref.c1) : `${address(ref.r1, ref.c1)}:${address(ref.r2, ref.c2)}`;
            changeChart({ source: ref.sheet === view.sheet ? area : `${sheetPrefix(ref.sheet.name)}${area}`, plotBy: rows.checked ? "rows" : "columns" });
        });
        range.focus();
        range.select();
    }
    // グラフ タイトル: none, Excel's own, or a text typed.
    function askChartTitle() {
        const model = chartModel(selectedObj);
        if (!editable || busy || !model) return;
        const form = openDialog(T("グラフ タイトル", "Chart Title"), "chartdlg");
        const text = field(form, T("タイトル:", "Title:"));
        text.value = typeof model.title === "string" ? model.title : "";
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            changeChart({ title: text.value.trim() === "" ? true : text.value });
        });
        text.focus();
        text.select();
    }
    function chartTitleMenu(pop) {
        const model = chartModel(selectedObj) || {};
        popItem(pop, T("なし", "None"), () => changeChart({ title: false })).classList.toggle("on", model.title === false);
        popItem(pop, T("グラフの上（自動）", "Above Chart (automatic)"), () => changeChart({ title: true })).classList.toggle("on", model.title === true);
        popItem(pop, T("タイトルを入力…", "Enter the Title…"), askChartTitle).classList.toggle("on", typeof model.title === "string");
    }
    function chartLegendMenu(pop) {
        const model = chartModel(selectedObj) || {};
        const now = model.legend || null;
        for (const [value, name] of [[false, T("なし", "None")], ["right", T("右", "Right")], ["top", T("上", "Top")], ["left", T("左", "Left")], ["bottom", T("下", "Bottom")]]) popItem(pop, name, () => changeChart({ legend: value })).classList.toggle("on", (value || null) === now);
    }
