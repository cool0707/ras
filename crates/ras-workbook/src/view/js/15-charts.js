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
    // A small picture of a kind of chart (as Excel's gallery draws them), `w` × `h` px: two
    // series (three slices of a pie) in the colors of a new chart.
    const CHART_COLORS = ["#4472C4", "#ED7D31", "#A5A5A5"];
    function chartPicture(kind, w, h) {
        const [A, B, G] = CHART_COLORS;
        const n = (x) => +x.toFixed(2);
        const pts = (list) => list.map(([x, y]) => `${n(x)},${n(y)}`).join(" ");
        const rect = (x, y, rw, rh, fill) => `<rect x="${n(x)}" y="${n(y)}" width="${n(rw)}" height="${n(rh)}" fill="${fill}"/>`;
        const line = (list, color) => `<polyline points="${pts(list)}" fill="none" stroke="${color}" stroke-width="1.4" stroke-linejoin="round" stroke-linecap="round"/>`;
        const dots = (list, color) => list.map(([x, y]) => `<circle cx="${n(x)}" cy="${n(y)}" r="1.5" fill="${color}"/>`).join("");
        const poly = (list, fill) => `<polygon points="${pts(list)}" fill="${fill}"/>`;
        // A curve through the points (Catmull–Rom as cubic Béziers).
        const smooth = (p, color) => {
            let d = `M${n(p[0][0])} ${n(p[0][1])}`;
            for (let i = 0; i < p.length - 1; i++) {
                const [p0, p1, p2, p3] = [p[Math.max(0, i - 1)], p[i], p[i + 1], p[Math.min(p.length - 1, i + 2)]];
                d += `C${n(p1[0] + (p2[0] - p0[0]) / 6)} ${n(p1[1] + (p2[1] - p0[1]) / 6)} ${n(p2[0] - (p3[0] - p1[0]) / 6)} ${n(p2[1] - (p3[1] - p1[1]) / 6)} ${n(p2[0])} ${n(p2[1])}`;
            }
            return `<path d="${d}" fill="none" stroke="${color}" stroke-width="1.4" stroke-linecap="round"/>`;
        };
        const axes = `<path d="M3.5 2v19.5H30" fill="none" stroke="${G}" stroke-width=".8"/>`;
        // The plot: x 4–30, y from 21 (0) up to 3 (18).
        const base = 21;
        const stacked = /Stacked(?!100)/.test(kind);
        const full = /Stacked100/.test(kind);
        // Two series of values; stacked, the second on the first; 100%: as shares of 18.
        const tops = (a, b, scale) => {
            if (full) return [a.map((v, i) => (v / (v + b[i])) * 18), a.map(() => 18)];
            if (stacked) return [a.map((v) => v * scale), a.map((v, i) => (v + b[i]) * scale)];
            return [a, b];
        };
        let body = "";
        if (kind.startsWith("column") || kind.startsWith("bar")) {
            const a = [9, 14, 11];
            const b = [13, 8, 16];
            const [ta, tb] = tops(a, b, 0.66);
            // A bar of the category at `from` (its side along the axis) and `size` wide, from
            // `low` to `high` of the values (columns up, bars to the right).
            const bar = (from, size, low, high, color) => (kind.startsWith("bar") ? rect(4 + low * 1.4, base - (from + size) * 0.66, (high - low) * 1.4, size * 0.66, color) : rect(4 + from, base - high, size, high - low, color));
            body = axes;
            for (let i = 0; i < 3; i++) {
                if (stacked || full) body += bar(2 + i * 9, 5, 0, ta[i], A) + bar(2 + i * 9, 5, ta[i], tb[i], B);
                else body += bar(1 + i * 9, 3.5, 0, a[i], A) + bar(4.5 + i * 9, 3.5, 0, b[i], B);
            }
        } else if (kind.startsWith("line") || kind.startsWith("area")) {
            const xs = [4.5, 13, 21.5, 29.5];
            const area = kind.startsWith("area");
            const a = area ? [8, 12, 10, 15] : [6, 10, 8, 13];
            const b = area ? [5, 8, 5, 7] : [10, 6, 12, 9];
            const [ta, tb] = tops(a, b, 0.8);
            const pa = xs.map((x, i) => [x, base - ta[i]]);
            const pb = xs.map((x, i) => [x, base - tb[i]]);
            body = axes;
            if (area) {
                const down = [[xs[3], base], [xs[0], base]];
                if (stacked || full) body += poly([...pb, ...pa.slice().reverse()], B) + poly([...pa, ...down], A);
                else body += poly([...pa, ...down], A) + poly([...pb, ...down], B);
            } else {
                body += line(pa, A) + line(pb, B);
                if (kind.includes("Markers")) body += dots(pa, A) + dots(pb, B);
            }
        } else if (kind === "pie" || kind === "doughnut") {
            // Slices of 50%, 30% and 20% from 12 o'clock, clockwise.
            const [cx, cy, r] = [16, 12, 9.5];
            let at = 0;
            for (const [share, color] of [[0.5, A], [0.3, B], [0.2, G]]) {
                if (kind === "pie") {
                    const p = (t) => [cx + r * Math.sin(t * 2 * Math.PI), cy - r * Math.cos(t * 2 * Math.PI)];
                    const [x1, y1] = p(at);
                    const [x2, y2] = p(at + share);
                    body += `<path d="M${cx} ${cy}L${n(x1)} ${n(y1)}A${r} ${r} 0 ${share > 0.5 ? 1 : 0} 1 ${n(x2)} ${n(y2)}Z" fill="${color}" stroke="#fff" stroke-width=".6"/>`;
                } else {
                    const rr = 7;
                    const c = 2 * Math.PI * rr;
                    body += `<circle cx="${cx}" cy="${cy}" r="${rr}" fill="none" stroke="${color}" stroke-width="5" stroke-dasharray="${n(share * c - 0.5)} ${n(c)}" stroke-dashoffset="${n(-at * c)}" transform="rotate(-90 ${cx} ${cy})"/>`;
                }
                at += share;
            }
        } else if (kind.startsWith("scatter")) {
            const pa = [[6, 17], [10, 12], [15, 14], [20, 8], [27, 5]];
            const pb = [[5, 12], [11, 15], [17, 10], [23, 13], [28, 9]];
            body = axes;
            if (kind === "scatter") body += dots(pa, A) + dots(pb, B);
            else {
                const draw = kind.startsWith("scatterSmooth") ? smooth : line;
                body += draw(pa, A) + draw(pb, B);
                if (!kind.endsWith("NoMarkers")) body += dots(pa, A) + dots(pb, B);
            }
        } else if (kind.startsWith("radar")) {
            const [cx, cy, r] = [16, 12.5, 10];
            const at = (k, v) => [cx + r * v * Math.sin((k * 2 * Math.PI) / 5), cy - r * v * Math.cos((k * 2 * Math.PI) / 5)];
            const shape = (vs) => vs.map((v, k) => at(k, v));
            const pa = shape([0.9, 0.6, 0.8, 0.5, 0.7]);
            const pb = shape([0.5, 0.95, 0.45, 0.85, 0.6]);
            body = `<polygon points="${pts(shape([1, 1, 1, 1, 1]))}" fill="none" stroke="${G}" stroke-width=".8"/>`;
            body += [0, 1, 2, 3, 4].map((k) => `<path d="M${cx} ${cy}L${pts([at(k, 1)])}" stroke="${G}" stroke-width=".5"/>`).join("");
            if (kind === "radarFilled") body += poly(pb, B) + poly(pa, A);
            else {
                body += line([...pa, pa[0]], A) + line([...pb, pb[0]], B);
                if (kind === "radarMarkers") body += dots(pa, A) + dots(pb, B);
            }
        }
        const span = el("span", "chpic");
        span.innerHTML = `<svg viewBox="0 0 32 24" width="${w}" height="${h}" aria-hidden="true">${body}</svg>`;
        return span;
    }
    // The menu of the kinds, as Excel's: an item of each group (with its picture) opens a
    // gallery of its kinds, each a tile with its picture and name. `pick(kind)` for the one
    // chosen; `now`: the kind marked (and its group).
    function chartMenu(pop, pick, now) {
        for (const [heading, kinds] of CHART_KINDS) {
            const b = subMenu(pop, heading, (sub) => {
                sub.classList.add("charttiles");
                for (const [kind, name] of kinds) {
                    const t = sub.appendChild(el("button", "charttile"));
                    t.type = "button";
                    t.title = name;
                    t.dataset.chart = kind;
                    t.appendChild(chartPicture(kind, 64, 48));
                    t.appendChild(el("span", null, name));
                    if (kind === now) t.classList.add("cur");
                    t.addEventListener("click", () => {
                        closeMenu();
                        focusGrid();
                        pick(kind);
                    });
                }
            });
            b.dataset.charts = kinds[0][0];
            b.insertBefore(chartPicture(kinds[0][0], 24, 18), b.firstChild);
            if (kinds.some(([kind]) => kind === now)) b.classList.add("cur");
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
