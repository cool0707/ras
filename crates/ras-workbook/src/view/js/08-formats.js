    // ---- formats, merged cells, sorting and the filter: the toolbar, the menus, the keys

    const rangeOrCell = () => (single(sel) ? address(sel.ar, sel.ac) : rangeText(sel));
    // The cells selected, a merged cell with all its cells (its format is that of all of them).
    const areaText = (s) => (s.kind !== "cells" ? rangeText(s) : s.r1 === s.r2 && s.c1 === s.c2 ? address(s.r1, s.c1) : `${address(s.r1, s.c1)}:${address(s.r2, s.c2)}`);
    // The CSS the active cell is drawn with (its format, as far as the page knows it).
    const activeCss = () => (view && activeTd ? cssOf(view.sheet, activeTd.r, activeTd.c, activeTd.cell) : "");
    // The CSS of a cell: its own format, or (empty, without one) its row's or column's.
    function cssOf(sheet, r, c, cell) {
        if (cell) return (cell.s && sheet.styles[cell.s]) || "";
        let s = sheet.rowStyles && sheet.rowStyles[r] !== undefined ? sheet.rowStyles[r] : colRun(sheet.colStyles, c);
        // (Else the Normal style's fill.)
        if (s === undefined && sheet.baseStyle) s = sheet.baseStyle;
        return (s !== undefined && sheet.styles[s]) || "";
    }
    const STATE = {
        bold: (css) => /font-weight:bold/.test(css),
        italic: (css) => /font-style:italic/.test(css),
        underline: (css) => /text-decoration:[^;]*underline/.test(css),
        strike: (css) => /text-decoration:[^;]*line-through/.test(css),
        wrap: (css) => /white-space:pre-wrap/.test(css),
    };
    function format(set) {
        if (!sel || !view) return;
        // While a cell is typed into: the characters'.
        if (formatChars(set)) return;
        const list = allAreas();
        const ops = list.map((a) => ({ op: "format", sheet: view.sheet.name, range: areaText(a), set }));
        // A new font fits the rows to it, as Excel does (those not given a height).
        const font =
            set.style === "Normal"
                ? () => ""
                : set.fontName !== undefined || set.fontSize !== undefined
                  ? (css) => {
                        let out = css || "";
                        const put = (prop, value) => (out = new RegExp(`${prop}:[^;]*;?`).test(out) ? out.replace(new RegExp(`${prop}:[^;]*;?`), `${prop}:${value};`) : `${out}${prop}:${value};`);
                        if (set.fontName !== undefined) put("font-family", fontFamily(set.fontName));
                        if (set.fontSize !== undefined) put("font-size", `${set.fontSize}pt`);
                        return out;
                    }
                  : null;
        postEdit(ops.concat(fitOps(list, font)));
    }
    // The edit that fits the rows of `list` to the font `font` gives their cells (none without one).
    function fitOps(list, font) {
        if (!font || !view) return [];
        const rows = refit(view.sheet, list, font);
        return rows.length ? [{ op: "fit", sheet: view.sheet.name, rows }] : [];
    }
    function toggleFormat(name) {
        if (editable && CHAR_FORMATS[name] && charTarget()) {
            const f = charFont();
            formatChars({ [name]: !{ bold: f.b, italic: f.i, underline: f.u, strike: f.s }[name] });
            return;
        }
        if (editable) format({ [name]: !STATE[name](activeCss()) });
    }
    function clearFormats() {
        if (sel && view) postEdit(allAreas().map((a) => ({ op: "clearFormats", sheet: view.sheet.name, range: areaText(a) })).concat(fitOps(allAreas(), () => "")));
    }
    // ---- ホーム > 条件付き書式: rules put on the cells selected, as Excel's menu and dialogs
    // put them (the first in priority), and cleared from them or from the sheet.

    // The formats Excel offers in its quick dialogs ("書式:"); "ユーザー設定の書式…" opens
    // "セルの書式設定".
    const COND_FORMATS = [
        ["red", T("濃い赤の文字、明るい赤の背景", "Light Red Fill with Dark Red Text"), { color: "#9C0006", fill: "#FFC7CE" }],
        ["yellow", T("濃い黄色の文字、黄色の背景", "Yellow Fill with Dark Yellow Text"), { color: "#9C5700", fill: "#FFEB9C" }],
        ["green", T("濃い緑の文字、緑の背景", "Green Fill with Dark Green Text"), { color: "#006100", fill: "#C6EFCE" }],
        ["redFill", T("明るい赤の背景", "Light Red Fill"), { fill: "#FFC7CE" }],
        ["redText", T("赤の文字", "Red Text"), { color: "#9C0006" }],
        ["redBorder", T("赤の罫線", "Red Border"), { border: "#FF0000" }],
        ["custom", T("ユーザー設定の書式…", "Custom Format…"), null],
    ];
    // The kinds of rules of "新しい書式ルール", named and ordered as Excel's.
    const COND_KINDS = [
        ["scale", T("セルの値に基づいてすべてのセルを書式設定", "Format all cells based on their values")],
        ["contains", T("指定の値を含むセルだけを書式設定", "Format only cells that contain")],
        ["top10", T("上位または下位に入る値だけを書式設定", "Format only top or bottom ranked values")],
        ["aboveAverage", T("平均より上または下の値だけを書式設定", "Format only values that are above or below average")],
        ["duplicateValues", T("一意の値または重複する値だけを書式設定", "Format only unique or duplicate values")],
        ["expression", T("数式を使用して、書式設定するセルを決定", "Use a formula to determine which cells to format")],
    ];
    // "セルの値に基づいてすべてのセルを書式設定": its 書式スタイル.
    const COND_STYLES = [
        ["colorScale2", T("2 色スケール", "2-Color Scale")],
        ["colorScale3", T("3 色スケール", "3-Color Scale")],
        ["dataBar", T("データ バー", "Data Bar")],
        ["iconSet", T("アイコン セット", "Icon Sets")],
    ];
    // "指定の値を含むセルだけを書式設定": what of the cells.
    const COND_CONTAINS = [
        ["cellIs", T("セルの値", "Cell Value")],
        ["text", T("特定の文字列", "Specific Text")],
        ["timePeriod", T("日付", "Dates Occurring")],
        ["containsBlanks", T("空白", "Blanks")],
        ["notContainsBlanks", T("空白なし", "No Blanks")],
        ["containsErrors", T("エラー", "Errors")],
        ["notContainsErrors", T("エラーなし", "No Errors")],
    ];
    const COND_OPERATORS = [
        ["between", T("次の値の間", "between")],
        ["notBetween", T("次の値の間以外", "not between")],
        ["equal", T("次の値に等しい", "equal to")],
        ["notEqual", T("次の値に等しくない", "not equal to")],
        ["greaterThan", T("次の値より大きい", "greater than")],
        ["lessThan", T("次の値より小さい", "less than")],
        ["greaterThanOrEqual", T("次の値以上", "greater than or equal to")],
        ["lessThanOrEqual", T("次の値以下", "less than or equal to")],
    ];
    const COND_TEXTS = [
        ["containsText", T("次の値を含む", "containing")],
        ["notContainsText", T("次の値を含まない", "not containing")],
        ["beginsWith", T("次の値で始まる", "beginning with")],
        ["endsWith", T("次の値で終わる", "ending with")],
    ];
    const COND_PERIODS = [
        ["yesterday", T("昨日", "Yesterday")],
        ["today", T("今日", "Today")],
        ["tomorrow", T("明日", "Tomorrow")],
        ["last7Days", T("過去 7 日間", "In the last 7 days")],
        ["lastWeek", T("先週", "Last week")],
        ["thisWeek", T("今週", "This week")],
        ["nextWeek", T("来週", "Next week")],
        ["lastMonth", T("先月", "Last month")],
        ["thisMonth", T("今月", "This month")],
        ["nextMonth", T("来月", "Next month")],
    ];
    // "平均より上または下の値だけを書式設定": above or below the average (by standard deviations).
    const COND_AVERAGES = [
        ["above", T("より上", "above")],
        ["below", T("より下", "below")],
        ["aboveEq", T("以上", "equal or above")],
        ["belowEq", T("以下", "equal or below")],
        ["above1", T("標準偏差 1 上", "1 std dev above")],
        ["below1", T("標準偏差 1 下", "1 std dev below")],
        ["above2", T("標準偏差 2 上", "2 std dev above")],
        ["below2", T("標準偏差 2 下", "2 std dev below")],
        ["above3", T("標準偏差 3 上", "3 std dev above")],
        ["below3", T("標準偏差 3 下", "3 std dev below")],
    ];
    // The data bars and color scales of the menu (Excel's first ones).
    const COND_BARS = [["#638EC6", T("青", "Blue")], ["#63C384", T("緑", "Green")], ["#FF555A", T("赤", "Red")], ["#FFB628", T("オレンジ", "Orange")], ["#008AEF", T("水色", "Light Blue")], ["#D6007B", T("紫", "Purple")]];
    const COND_SCALES = [
        ["#63BE7B", "#FFEB84", "#F8696B", T("緑、黄、赤", "Green - Yellow - Red")],
        ["#F8696B", "#FFEB84", "#63BE7B", T("赤、黄、緑", "Red - Yellow - Green")],
        ["#63BE7B", "#FCFCFF", "#F8696B", T("緑、白、赤", "Green - White - Red")],
        ["#F8696B", "#FCFCFF", "#63BE7B", T("赤、白、緑", "Red - White - Green")],
        ["#5A8AC6", "#FCFCFF", "#F8696B", T("青、白、赤", "Blue - White - Red")],
        ["#F8696B", "#FCFCFF", "#5A8AC6", T("赤、白、青", "Red - White - Blue")],
        ["#FCFCFF", null, "#F8696B", T("白、赤", "White - Red")],
        ["#F8696B", null, "#FCFCFF", T("赤、白", "Red - White")],
        ["#63BE7B", null, "#FCFCFF", T("緑、白", "Green - White")],
        ["#FCFCFF", null, "#63BE7B", T("白、緑", "White - Green")],
        ["#63BE7B", null, "#FFEF9C", T("緑、黄", "Green - Yellow")],
        ["#FFEF9C", null, "#63BE7B", T("黄、緑", "Yellow - Green")],
    ];
    // The icon sets in the order of Excel's dialog ("アイコン スタイル"), named as Excel names
    // them (3 つの星・3 つの三角形・5 つのボックス: of Excel 2010, written in the sheet's extLst).
    const COND_ICONS = [
        ["3Arrows", T("3 つの矢印 (色分け)", "3 Arrows (Colored)")],
        ["3ArrowsGray", T("3 つの矢印 (灰色)", "3 Arrows (Gray)")],
        ["3Flags", T("3 つのフラグ", "3 Flags")],
        ["3TrafficLights1", T("3 つの信号 (枠なし)", "3 Traffic Lights (Unrimmed)")],
        ["3TrafficLights2", T("3 つの信号 (枠あり)", "3 Traffic Lights (Rimmed)")],
        ["3Signs", T("3 つの図形", "3 Signs")],
        ["3Symbols", T("3 つの記号 (丸囲み)", "3 Symbols (Circled)")],
        ["3Symbols2", T("3 つの記号 (丸囲みなし)", "3 Symbols (Uncircled)")],
        ["3Stars", T("3 つの星", "3 Stars")],
        ["3Triangles", T("3 つの三角形", "3 Triangles")],
        ["4Arrows", T("4 つの矢印 (色分け)", "4 Arrows (Colored)")],
        ["4ArrowsGray", T("4 つの矢印 (灰色)", "4 Arrows (Gray)")],
        ["4RedToBlack", T("赤から黒", "Red To Black")],
        ["4Rating", T("4 つの評価", "4 Ratings")],
        ["4TrafficLights", T("4 つの信号", "4 Traffic Lights")],
        ["5Arrows", T("5 つの矢印 (色分け)", "5 Arrows (Colored)")],
        ["5ArrowsGray", T("5 つの矢印 (灰色)", "5 Arrows (Gray)")],
        ["5Rating", T("5 つの評価", "5 Ratings")],
        ["5Quarters", T("5 つの四分円", "5 Quarters")],
        ["5Boxes", T("5 つのボックス", "5 Boxes")],
    ];
    // Those of the menu, in Excel's groups and order.
    const COND_ICON_MENU = [
        [T("方向", "Orientation"), ["3Arrows", "3ArrowsGray", "3Triangles", "4ArrowsGray", "4Arrows", "5ArrowsGray", "5Arrows"]],
        [T("図形", "Shapes"), ["3TrafficLights1", "3TrafficLights2", "3Signs", "4TrafficLights", "4RedToBlack"]],
        [T("インジケーター", "Indicators"), ["3Symbols", "3Symbols2", "3Flags"]],
        [T("評価", "Ratings"), ["3Stars", "4Rating", "5Quarters", "5Rating", "5Boxes"]],
    ];
    const iconName = (set) => (COND_ICONS.find(([k]) => k === set) || [, set])[1];
    // The icons of a set as the grid draws them in the cells (`data.iconSets`, from the icon of
    // the lowest values): the `i`-th, or all of them from the least (`high`: from the greatest).
    const iconSvg = (set, i) => {
        const svg = data.iconSets && data.iconSets[set] && data.iconSets[set][i];
        return svg ? `<span class="ic">${svg}</span>` : "";
    };
    function iconsHtml(set, high) {
        const n = (data.iconSets && data.iconSets[set] && data.iconSets[set].length) || 0;
        const list = Array.from({ length: n }, (_, i) => iconSvg(set, i));
        if (high) list.reverse();
        return `<span class="icons">${list.join("")}</span>`;
    }
    // The cells a rule goes on: every area selected.
    const condRange = () => allAreas().map((a) => (a.kind === "cells" ? areaText(a) : rangeText(a))).join(" ");
    // A rule's range as the dialogs show it (`A1:B5 D2` → `=$A$1:$B$5,$D$2`).
    const condRefText = (range) => `=${String(range).split(/\s+/).filter(Boolean).map((a) => a.replace(/([A-Z]+|\d+)/g, "$$$1")).join(",")}`;
    // `range`: the cells (else those selected).
    function postCond(rule, range) {
        if (!editable || busy || !sel || !view) return;
        if (entry) commit(null);
        postEdit([Object.assign({ op: "conditional", sheet: view.sheet.name, range: range || condRange() }, rule)]);
    }
    // "ルールのクリア": of the cells selected, or (`all`) of the whole sheet.
    function clearCond(all) {
        if (!editable || busy || !view || (!all && !sel)) return;
        if (entry) commit(null);
        const op = { op: "conditional", sheet: view.sheet.name, clear: true };
        if (!all) op.range = condRange();
        postEdit([op]);
    }
    // The value of the active cell, to start a dialog's box with (as Excel does).
    function activeValue() {
        const cell = sel ? cellOf(sel.ar, sel.ac) : null;
        return cell && cell.t !== undefined && !cell.f ? String(cell.v !== undefined ? cell.v : cell.t) : "";
    }

    // The boxes of the dialogs: a text, a list, whether a text is there (said where it is not).
    // (A value or a formula: a formula box, as the formula bar is; a range, a text: a box of text.)
    function condInput(where, value, name) {
        const formula = ["value1", "value2", "formula"].includes(name);
        const input = formula ? formulaBox(where, "") : where.appendChild(el("input"));
        if (!formula) input.type = "text";
        input.spellcheck = false;
        input.dataset.field = name;
        input.value = value || "";
        input.addEventListener("input", () => input.setCustomValidity(""));
        return input;
    }
    function condSelect(where, options, value, name) {
        const s = where.appendChild(el("select"));
        s.dataset.field = name;
        for (const [v, label] of options) s.appendChild(el("option", null, label)).value = v;
        if (value !== undefined && value !== null) s.value = value;
        return s;
    }
    function condNeeded(input) {
        if (input.value.trim()) return true;
        input.setCustomValidity(T("値を入力してください", "Enter a value"));
        input.reportValidity();
        return false;
    }
    // What the format of a rule `f` draws, on the element `t`: what it sets, over what the
    // element has.
    function condStyle(t, f) {
        t.style.color = f.color || "";
        t.style.background = "";
        if (f.pattern) t.style.cssText += fillCss(f.pattern, f.patternColor || "#000000", f.fill || "#FFFFFF");
        else t.style.background = f.fill || "";
        t.style.fontWeight = f.bold === true ? "bold" : f.bold === false ? "normal" : "";
        t.style.fontStyle = f.italic === true ? "italic" : f.italic === false ? "normal" : "";
        const under = f.underline === true || (typeof f.underline === "string" && f.underline !== "none");
        t.style.textDecoration = [under && "underline", f.strike === true && "line-through"].filter(Boolean).join(" ") || (f.underline === "none" || f.underline === false || f.strike === false ? "none" : "");
        t.style.textDecorationStyle = /double/i.test(typeof f.underline === "string" ? f.underline : "") ? "double" : "";
        t.style.outline = f.border ? `1px solid ${f.border}` : "";
        for (const side of ["left", "right", "top", "bottom"]) {
            const line = f.borders && f.borders[side];
            const css = side[0].toUpperCase() + side.slice(1);
            t.style[`border${css}`] = line ? `1px ${{ hair: "dotted", dotted: "dotted", dashDotDot: "dotted", dashDot: "dashed", dashed: "dashed" }[line.style] || "solid"} ${line.color || "#000000"}` : "";
        }
    }

    function closeSubDialog() {
        if (subDialog) subDialog.remove();
        subDialog = null;
    }
    // A dialog over the dialog open (its form): キャンセル, Escape and a click beside it close
    // it alone (`cancelled()` then).
    function openSubDialog(title, cls, cancelled) {
        closeSubDialog();
        const back = (subDialog = document.body.appendChild(el("div", "dlgback sub")));
        const form = back.appendChild(el("form", `dlg ${cls}`));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, title));
        form.cancel = () => {
            closeSubDialog();
            if (cancelled) cancelled();
        };
        back.addEventListener("mousedown", (e) => {
            if (e.target === back) form.cancel();
        });
        return form;
    }
    // "セルの書式設定" of a rule's format, over the rule's dialog, as the pane's of the cells has
    // it: 表示形式; 文字 (フォント (スタイル・下線・色), 文字飾り (取り消し線)); 塗りつぶしと罫線
    // (塗りつぶし (背景色・パターン), 罫線 (each side, of a line and its color)). Each item is 設定なし (the cell's own
    // shows) until it is set, and taken back to it by the button at the end of its row; クリア
    // takes all back. (As Excel's: a rule's font and size are not set; nor 上付き・下付き.)
    // `done(f)`: the format set (null: none); `cancelled()`: closed without it.
    const COND_FMT_PAGES = [
        ["number", T("表示形式", "Number")],
        ["font", T("文字", "Font")],
        ["fill", T("塗りつぶしと罫線", "Fill & Border")],
    ];
    // The lines a rule's border can have (as Excel's dialog of a rule lists them).
    const COND_LINES = ["thin", "hair", "dotted", "dashDotDot", "dashDot", "dashed"];
    const RESET_ICON = '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3.5 6.5A5 5 0 1 1 3 9.5"/><path d="M3.2 3v3.6h3.6"/></svg>';
    function askCondFormat(f0, done, cancelled) {
        const f = JSON.parse(JSON.stringify(f0 || {}));
        // (A border of each side's, as the outline of Excel 2007's is.)
        if (f.border) {
            f.borders = f.borders || {};
            for (const k of ["left", "right", "top", "bottom"]) if (!f.borders[k]) f.borders[k] = { style: "thin", color: f.border };
            delete f.border;
        }
        const form = openSubDialog(T("セルの書式設定", "Format Cells"), "condfmtdlg", cancelled);
        const holder = form.appendChild(el("div", "pfmt"));
        const sampleBox = form.appendChild(el("fieldset", "condfmtsample"));
        sampleBox.appendChild(el("legend", null, T("プレビュー", "Preview")));
        const sample = sampleBox.appendChild(el("span", null, T("Aaあぁアァ亜宇", "AaBbCcYyZz")));
        // What the borders are drawn with (as the pane's 線のスタイル and 線の色).
        const pen = { line: "thin", color: null };
        const has = (k) => f[k] !== undefined && f[k] !== null;
        // Items set (null: back to 設定なし), and all drawn again (`focus`: the field focused then).
        const put = (change, focus) => {
            for (const [k, v] of Object.entries(change)) {
                if (v === undefined || v === null) delete f[k];
                else f[k] = v;
            }
            if (f.borders && !Object.keys(f.borders).length) delete f.borders;
            draw(focus);
        };
        const sideNames = { top: T("上罫線", "Top border"), bottom: T("下罫線", "Bottom border"), left: T("左罫線", "Left border"), right: T("右罫線", "Right border") };
        const putSide = (k, line) => {
            const b = Object.assign({}, f.borders || {});
            if (line) b[k] = line;
            else delete b[k];
            put({ borders: b }, k);
        };
        let scrollTop = 0;
        const draw = (focus) => {
            const a = document.activeElement;
            if (!focus && a && holder.contains(a)) focus = a.dataset.field || (a.dataset.side && `side:${a.dataset.side}`);
            const old = holder.querySelector(".pbody");
            if (old) scrollTop = old.scrollTop;
            holder.textContent = "";
            const body = holder.appendChild(el("div", "pbody"));
            const kit = paneKit(body);
            const { section, line, colorRow, checkRow, selectRow } = kit;
            // The button at the end of an item's row that takes it back to 設定なし (shown when
            // the item is set).
            const reset = (control, on, label, change) => {
                const row = control.closest(".prow") || control.parentNode;
                const b = row.appendChild(el("button", "preset"));
                b.type = "button";
                b.title = T(`${label}を設定なしに戻す`, `Reset ${label} to not set`);
                b.setAttribute("aria-label", b.title);
                b.dataset.reset = control.dataset.field;
                b.innerHTML = RESET_ICON;
                b.disabled = !on;
                b.addEventListener("click", () => put(change, control.dataset.field));
                return b;
            };

            // 表示形式
            {
                const sec = section("number", T("表示形式", "Number"));
                const now = has("numberFormat") ? localCode(f.numberFormat) : null;
                const list = numberSection(kit, sec, {
                    now,
                    cell: (sel && cellOf(sel.ar, sel.ac)) || {},
                    at: "condFormat",
                    put: (code) => put({ numberFormat: code }),
                    redraw: (field) => draw(field),
                });
                reset(sec.querySelector('[data-field="numberKind"]'), now !== null, T("表示形式", "Number"), { numberFormat: null });
                if (now === null) sec.appendChild(el("div", "pnote", T("表示形式は設定されていません（セルの表示形式のまま表示します）。分類を選ぶと設定します。", "No number format is set (the cells show as their own number format). Choose a category to set one.")));
                const top = saved.numberListTop;
                if (list && top && top.where === list.where) requestAnimationFrame(() => (list.list.scrollTop = top.top));
            }

            // フォント: スタイル, 下線, 色
            {
                const sec = section("font", T("フォント", "Font"));
                const style = !has("bold") && !has("italic") ? "" : f.bold && f.italic ? "boldItalic" : f.bold ? "bold" : f.italic ? "italic" : "normal";
                const st = selectRow(sec, T("スタイル", "Style"), [["", T("（設定なし）", "(not set)")], ["normal", T("標準", "Regular")], ["italic", T("斜体", "Italic")], ["bold", T("太字", "Bold")], ["boldItalic", T("太字 斜体", "Bold Italic")]], style, "fontStyle", (v) =>
                    put(v ? { bold: v.startsWith("bold"), italic: /italic/i.test(v) } : { bold: null, italic: null }),
                );
                st.options[0].hidden = true;
                reset(st, style !== "", T("スタイル", "Style"), { bold: null, italic: null });
                const u = f.underline === true ? "single" : f.underline === false ? "none" : f.underline || "";
                const us = selectRow(sec, T("下線", "Underline"), [["", T("（設定なし）", "(not set)")]].concat(UNDERLINES), u, "underline", (v) => put({ underline: v || null }));
                us.options[0].hidden = true;
                reset(us, u !== "", T("下線", "Underline"), { underline: null });
                const fc = colorRow(sec, T("色", "Color"), f.color || null, T("設定なし", "Not set"), (c) => put({ color: c }, "fontColor"), "fontColor");
                reset(fc, has("color"), T("色", "Color"), { color: null });
                const deco = section("font", T("文字飾り", "Effects"));
                const strike = checkRow(deco, T("取り消し線", "Strikethrough"), f.strike === true, "strike", (on) => put({ strike: on }));
                strike.indeterminate = !has("strike");
                reset(strike, has("strike"), T("取り消し線", "Strikethrough"), { strike: null });
            }

            // 塗りつぶし: 背景色, パターンの色, パターンの種類
            {
                const sec = section("fill", T("塗りつぶし", "Fill"));
                const pattern = f.pattern || null;
                const bg = colorRow(sec, T("背景色", "Background Color"), f.fill || null, T("設定なし", "Not set"), (c) => put({ fill: c }, "fillColor"), "fillColor");
                reset(bg, has("fill"), T("背景色", "Background Color"), { fill: null });
                const pc = colorRow(sec, T("パターンの色", "Pattern Color"), f.patternColor || null, T("設定なし", "Not set"), (c) => put({ patternColor: c }, "patternColor"), "patternColor");
                reset(pc, has("patternColor"), T("パターンの色", "Pattern Color"), { patternColor: null });
                const row = line(sec, T("パターンの種類", "Pattern Style"));
                const kind = row.appendChild(el("button", "pcolor"));
                kind.type = "button";
                kind.dataset.field = "pattern";
                const name = pattern ? (FILL_PATTERNS.find((p) => p[0] === pattern) || [, pattern])[1] : T("設定なし", "Not set");
                kind.title = T(`パターンの種類（${name}）`, `Pattern Style (${name})`);
                const sw = kind.appendChild(el("span", "sw ptile"));
                if (!pattern) {
                    sw.classList.add("none");
                    kind.appendChild(el("span", "pctext", T("設定なし", "Not set")));
                } else sw.style.cssText = fillCss(pattern, f.patternColor || "#000000", f.fill || "#FFFFFF");
                kind.appendChild(el("span", "pdrop chev"));
                kind.addEventListener("click", () => {
                    const pop = openPop(kind, "patterns");
                    const tiles = pop.appendChild(el("div", "swatches"));
                    for (const [key, label] of FILL_PATTERNS) {
                        const b = tiles.appendChild(el("button", "swatch"));
                        b.type = "button";
                        // (単色: no pattern, the background color alone.)
                        b.title = key === "solid" ? T("なし（背景色のみ）", "None (background color only)") : label;
                        b.dataset.pattern = key;
                        b.style.cssText = key === "solid" ? "background:#FFFFFF" : fillCss(key, "#000000", "#FFFFFF");
                        b.classList.toggle("on", key === pattern || (key === "solid" && !pattern));
                        b.addEventListener("click", () => {
                            closeMenu();
                            put({ pattern: key === "solid" ? null : key }, "pattern");
                        });
                    }
                });
                reset(kind, !!pattern, T("パターンの種類", "Pattern Style"), { pattern: null });
                if (has("patternColor") && !pattern) sec.appendChild(el("div", "pnote", T("パターンの色は、パターンの種類を選ぶと使われます。", "The pattern color is used once a pattern style is chosen.")));
            }

            // 罫線: the line and its color (what the sides are drawn with), then where: by a
            // preset, by the buttons around the picture of the cell, or by the picture clicked.
            {
                const sides = f.borders || {};
                const box = section("fill", T("罫線", "Border"));
                const row = line(box, T("スタイル", "Style"));
                const pick = row.appendChild(el("button", "pcolor pline"));
                pick.type = "button";
                pick.dataset.field = "borderLine";
                pick.title = T(`線のスタイル（${(BORDER_LINES.find((l) => l[0] === pen.line) || BORDER_LINES[0])[1]}）`, `Line style (${(BORDER_LINES.find((l) => l[0] === pen.line) || BORDER_LINES[0])[1]})`);
                pick.appendChild(el("span", "sample")).innerHTML = lineSample(pen.line, 56);
                pick.appendChild(el("span", "pdrop chev"));
                pick.addEventListener("click", () => {
                    const pop = openPop(pick, "linestyles");
                    for (const [key, label] of BORDER_LINES.filter((l) => COND_LINES.includes(l[0]))) {
                        const b = pop.appendChild(el("button"));
                        b.type = "button";
                        b.appendChild(el("span")).innerHTML = lineSample(key, 96);
                        b.title = label;
                        b.classList.toggle("on", pen.line === key);
                        b.addEventListener("click", () => {
                            closeMenu();
                            pen.line = key;
                            draw("borderLine");
                        });
                    }
                });
                colorRow(box, T("色", "Color"), pen.color, T("自動", "Automatic"), (c) => {
                    pen.color = c;
                    draw("borderColor");
                }, "borderColor");
                const now = () => (pen.color ? { style: pen.line, color: pen.color } : { style: pen.line });
                const presets = box.appendChild(el("div", "prow pborderpresets"));
                presets.appendChild(el("span", "plabel", T("プリセット", "Presets")));
                const preset = (label, icon, act) => {
                    const b = presets.appendChild(el("button", "pside"));
                    b.type = "button";
                    b.title = label;
                    b.setAttribute("aria-label", label);
                    b.dataset.field = `preset:${label}`;
                    b.appendChild(borderIcon(icon));
                    b.addEventListener("click", act);
                };
                preset(T("なし（設定なし）", "None (not set)"), {}, () => put({ borders: null }, T("preset:なし（設定なし）", "preset:None (not set)")));
                preset(T("外枠", "Outline"), { t: "s", b: "s", l: "s", r: "s" }, () => put({ borders: { left: now(), right: now(), top: now(), bottom: now() } }, T("preset:外枠", "preset:Outline")));
                // A side clicked: drawn with the pen, or back to 設定なし when it is drawn so already.
                const toggle = (k) => {
                    const s = sides[k];
                    const same = s && s.style === pen.line && (s.color || "").toUpperCase() === (pen.color || "").toUpperCase();
                    putSide(k, same ? null : now());
                };
                const grid = box.appendChild(el("div", "pborders"));
                const sideButton = (into, k, icon) => {
                    const b = into.appendChild(el("button", "pside"));
                    b.type = "button";
                    b.title = sideNames[k];
                    b.setAttribute("aria-label", sideNames[k]);
                    b.setAttribute("aria-pressed", String(!!sides[k]));
                    b.dataset.side = k;
                    b.dataset.field = `side:${k}`;
                    b.classList.toggle("on", !!sides[k]);
                    b.appendChild(borderIcon(icon));
                    b.addEventListener("click", () => toggle(k));
                };
                const left = grid.appendChild(el("div", "pbcol"));
                sideButton(left, "top", { t: "s" });
                sideButton(left, "bottom", { b: "s" });
                const [W, H, M] = [128, 96, 14];
                const [x1, y1, x2, y2] = [M, M, W - M, H - M];
                const stroke = (k, x, y, X, Y) => {
                    const b = sides[k];
                    if (!b) return "";
                    const [w, dash] = (BORDER_LINES.find((l) => l[0] === b.style) || BORDER_LINES[0])[2];
                    return `<path d="M${x} ${y}L${X} ${Y}" stroke="${b.color || "#000000"}" stroke-width="${w}"${dash ? ` stroke-dasharray="${dash}"` : ""}/>`;
                };
                let svg = "";
                for (const [x, y] of [[x1, y1], [x2, y1], [x1, y2], [x2, y2]]) svg += `<path d="M${x - 6} ${y}h-4M${x + 6} ${y}h4M${x} ${y - 6}v-4M${x} ${y + 6}v4" stroke="#9a9a9a" stroke-width="1"/>`;
                svg += T(`<text x="${W / 2}" y="${H / 2 + 4}" text-anchor="middle" font-size="11" fill="#777">文字列</text>`, `<text x="${W / 2}" y="${H / 2 + 4}" text-anchor="middle" font-size="11" fill="#777">Text</text>`);
                svg += stroke("top", x1, y1, x2, y1) + stroke("bottom", x1, y2, x2, y2) + stroke("left", x1, y1, x1, y2) + stroke("right", x2, y1, x2, y2);
                const pic = grid.appendChild(el("div", "pbpic"));
                pic.title = T("クリックすると、その罫線を引きます（引いてある罫線は設定なしに戻します）", "Click to draw that border (a border already drawn is reset to not set)");
                pic.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" fill="none" aria-hidden="true">${svg}</svg>`;
                pic.addEventListener("click", (e) => {
                    const r = pic.firstChild.getBoundingClientRect();
                    const [x, y] = [((e.clientX - r.left) * W) / r.width, ((e.clientY - r.top) * H) / r.height];
                    const near = [["top", Math.abs(y - y1)], ["bottom", Math.abs(y - y2)], ["left", Math.abs(x - x1)], ["right", Math.abs(x - x2)]].sort((a, b) => a[1] - b[1]);
                    if (near[0][1] <= 10) toggle(near[0][0]);
                });
                grid.appendChild(el("div", "pbcorner"));
                const bottom = grid.appendChild(el("div", "pbrow"));
                sideButton(bottom, "left", { l: "s" });
                sideButton(bottom, "right", { r: "s" });
                box.appendChild(el("div", "pnote", T("選んだスタイルと色で、プリセットや周りのボタン、図のクリックで罫線を引きます（同じ罫線をもう一度クリックすると設定なしに戻ります）。", "Draw borders with the style and color chosen by clicking a preset, the buttons around, or the diagram (click the same border again to reset it to not set).")));
            }

            kit.finish(COND_FMT_PAGES, CELL_ICONS, "condFmtPage", focus);
            body.scrollTop = scrollTop;
            condStyle(sample, f);
            const target = focus && holder.querySelector(`[data-field="${focus}"]`);
            if (target) target.focus({ preventScroll: true });
        };
        draw();
        const buttons = dialogButtons(form);
        const clear = buttons.insertBefore(el("button", "clear", T("クリア", "Clear")), buttons.firstChild);
        clear.type = "button";
        clear.title = T("すべての項目を設定なしに戻します", "Resets every item to not set");
        clear.addEventListener("click", () => {
            for (const k of Object.keys(f)) delete f[k];
            draw();
        });
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeSubDialog();
            done(Object.keys(f).length ? JSON.parse(JSON.stringify(f)) : null);
        });
        const first = holder.querySelector(".ptab.on") || holder.querySelector(".ptab");
        if (first) first.focus();
    }

    // "負の値と軸の設定" of a data bar, over the rule's dialog, as Excel's: the negative values'
    // fill and border (their own colors, or the positive's), the axis and its color. `n`: the
    // settings ({ negativeFill, negativeFillSame, negativeBorder, negativeBorderSame, axis,
    // axisColor }), `bordered`: whether the bar has a border; `done(n)` with them changed.
    function askBarNegative(n, bordered, done, cancelled) {
        const form = openSubDialog(T("負の値と軸の設定", "Negative Value and Axis Settings"), "condnegdlg", cancelled);
        const group = (title) => {
            const box = form.appendChild(el("fieldset"));
            box.appendChild(el("legend", null, title));
            return box;
        };
        const radio = (box, name, value, label, on) => {
            const line = box.appendChild(el("label"));
            const r = line.appendChild(el("input"));
            r.type = "radio";
            r.name = name;
            r.value = value;
            r.checked = on;
            line.appendChild(document.createTextNode(label));
            return line;
        };
        const colorAfter = (line, value, field) => {
            const pick = line.appendChild(colorInput(value));
            pick.dataset.field = field;
            return pick;
        };
        // Its own color, or the positive's.
        const choice = (title, name, own, same, color, field, sameLabel) => {
            const box = group(title);
            const pick = colorAfter(radio(box, name, "own", own, !same), color, field);
            radio(box, name, "same", sameLabel, same);
            const sync = () => (pick.disabled = form.querySelector(`input[name=${name}]:checked`).value === "same");
            box.addEventListener("change", sync);
            pick.addEventListener("input", () => {
                form.querySelector(`input[name=${name}][value=own]`).checked = true;
            });
            sync();
            return { box, pick, same: () => form.querySelector(`input[name=${name}]:checked`).value === "same" };
        };
        const fill = choice(T("負の値のバーの塗りつぶしの色", "Negative bar fill color"), "negFill", T("塗りつぶしの色:", "Fill color:"), n.negativeFillSame, n.negativeFill, "negativeFill", T("正の値のバーと同じ塗りつぶしの色を適用する", "Apply same fill color as positive bar"));
        const border = choice(T("負の値のバーの枠線の色", "Negative bar border color"), "negBorder", T("枠線の色:", "Border color:"), n.negativeBorderSame, n.negativeBorder, "negativeBorder", T("正の値のバーと同じ枠線の色を適用する", "Apply same border color as positive bar"));
        // (Of a bar with a border only.)
        if (!bordered) for (const x of border.box.querySelectorAll("input, .colorinput")) x.disabled = true;
        const axisBox = group(T("軸の設定", "Axis settings"));
        axisBox.appendChild(el("div", "hint", T("負の値のバーの外観を変更するには、セルの軸の位置を選択してください:", "Select axis position in cell to change the appearance of bars for negative values:")));
        radio(axisBox, "axis", "automatic", T("セルの値に基づく自動調整 (可変の位置に表示)", "Automatic (display at variable position based on negative values)"), n.axis === "automatic");
        radio(axisBox, "axis", "middle", T("セルの中点", "Cell midpoint"), n.axis === "middle");
        radio(axisBox, "axis", "none", T("なし (負の値のバーを正の値のバーと同じ方向に表示)", "None (show negative value bars in same direction as positive)"), n.axis === "none");
        const axisLine = axisBox.appendChild(el("label", "axiscolor"));
        axisLine.appendChild(el("span", null, T("軸の色:", "Axis color:")));
        const axisColor = colorAfter(axisLine, n.axisColor, "axisColor");
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeSubDialog();
            done({
                negativeFill: fill.pick.value.toUpperCase(),
                negativeFillSame: fill.same(),
                negativeBorder: border.pick.value.toUpperCase(),
                negativeBorderSame: bordered ? border.same() : n.negativeBorderSame,
                axis: form.querySelector("input[name=axis]:checked").value,
                axisColor: axisColor.value.toUpperCase(),
            });
        });
        form.querySelector("input[name=negFill]:checked").focus();
    }

    // The values a bar, a scale or an icon set goes by (`cfvo`): their kinds, as Excel names them.
    const POINT_KINDS = { auto: T("自動", "Automatic"), min: T("最小値", "Minimum value"), max: T("最大値", "Maximum value"), num: T("数値", "Number"), percent: T("パーセント", "Percent"), formula: T("数式", "Formulas"), percentile: T("百分位", "Percentile") };
    const POINT_LEAST = ["min", "num", "percent", "formula", "percentile"];
    const POINT_BETWEEN = ["num", "percent", "formula", "percentile"];
    const POINT_GREATEST = ["max", "num", "percent", "formula", "percentile"];
    // A data bar's (Excel 2010's 自動 first).
    const POINT_BAR_LEAST = ["auto"].concat(POINT_LEAST);
    const POINT_BAR_GREATEST = ["auto"].concat(POINT_GREATEST);
    // The boxes of a value: its kind (`type`), its value (`value`: none for the least and the
    // greatest), and a color (`pick`) when `color` is given; the caller lays them out.
    // `read()`: `{ type, value }`, or null (said where) when the value is missing.
    function pointFields(kinds, t, color) {
        const type = el("select");
        type.dataset.field = "pointType";
        for (const k of kinds) type.appendChild(el("option", null, POINT_KINDS[k])).value = k;
        type.value = kinds.includes(t.type) ? t.type : kinds[0];
        const value = el("input");
        value.type = "text";
        value.spellcheck = false;
        value.dataset.field = "pointValue";
        value.value = t.value === undefined || t.value === null ? "" : String(t.value);
        const sync = () => {
            const none = type.value === "min" || type.value === "max" || type.value === "auto";
            value.disabled = none;
            value.placeholder = none ? `(${POINT_KINDS[type.value]})` : type.value === "formula" ? "=$A$1" : "";
            if (none) value.value = "";
        };
        type.addEventListener("change", () => {
            if (type.value === "formula" && value.value && !value.value.startsWith("=")) value.value = `=${value.value}`;
            sync();
        });
        value.addEventListener("input", () => value.setCustomValidity(""));
        sync();
        let pick = null;
        if (color) {
            pick = colorInput(color);
            pick.dataset.field = "pointColor";
        }
        const now = () => ({ type: type.value, value: value.value.trim() });
        return {
            type,
            value,
            pick,
            now,
            read: () => {
                const v = value.value.trim();
                if (!value.disabled && !v.replace(/^=/, "").trim()) {
                    value.setCustomValidity(T("値を入力してください", "Enter a value"));
                    value.reportValidity();
                    return null;
                }
                if (!value.disabled && !v.startsWith("=") && type.value !== "formula" && !isFinite(+v)) {
                    value.setCustomValidity(T("数値か、= で始まる数式を入力してください", "Enter a number or a formula starting with ="));
                    value.reportValidity();
                    return null;
                }
                return now();
            },
            color: () => pick && pick.value.toUpperCase(),
        };
    }

    // The icon of a line of an icon set chosen one by one, as Excel's list under it: every icon
    // of every set (each once, by its look), and "セルのアイコンなし". `then([set, index])`.
    function pickOneIcon(b, then) {
        const was = dialog.querySelector(".condonelist");
        if (was) {
            was.remove();
            return;
        }
        const list = dialog.appendChild(el("div", "condiconlist condonelist"));
        list.setAttribute("role", "listbox");
        const seen = new Set();
        const close = () => {
            list.remove();
            document.removeEventListener("mousedown", outside, true);
            b.focus();
        };
        const outside = (e) => {
            if (!list.contains(e.target) && !b.contains(e.target)) close();
        };
        const grid = list.appendChild(el("div", "oneicons"));
        for (const [set] of COND_ICONS) {
            (data.iconSets[set] || []).forEach((svg, i) => {
                // (The same icon in another set: once.)
                if (seen.has(svg)) return;
                seen.add(svg);
                const o = grid.appendChild(el("button", "opt"));
                o.type = "button";
                o.setAttribute("role", "option");
                o.innerHTML = iconSvg(set, i);
                o.dataset.value = `${set}:${i}`;
                o.addEventListener("click", () => {
                    close();
                    then([set, i]);
                });
            });
        }
        const none = list.appendChild(el("button", "opt noicon", T("セルのアイコンなし", "No Cell Icon")));
        none.type = "button";
        none.dataset.value = "NoIcons:0";
        none.addEventListener("click", () => {
            close();
            then(["NoIcons", 0]);
        });
        list.addEventListener("keydown", (e) => {
            e.stopPropagation();
            if (e.key === "Escape") {
                e.preventDefault();
                close();
            }
        });
        const r = b.getBoundingClientRect();
        list.style.left = `${r.left}px`;
        list.style.top = `${r.bottom + list.offsetHeight > window.innerHeight - 4 ? Math.max(4, r.top - list.offsetHeight) : r.bottom}px`;
        document.addEventListener("mousedown", outside, true);
        const first = list.querySelector(".opt");
        if (first) first.focus();
    }

    // "アイコン スタイル" as Excel's: a list of the icon sets that shows their icons (from the
    // least). The button's `value` is the set chosen; `change` when another is chosen.
    function iconPicker(where, value) {
        const b = where.appendChild(el("button", "condiconpick"));
        b.type = "button";
        b.dataset.field = "icons";
        b.setAttribute("aria-haspopup", "listbox");
        const show = () => {
            b.innerHTML = `${iconsHtml(b.value)}<span class="chev"></span>`;
            b.title = iconName(b.value);
        };
        b.value = value;
        show();
        let list = null;
        const outside = (e) => {
            if (list && !list.contains(e.target) && !b.contains(e.target)) close(false);
        };
        const close = (focus) => {
            if (list) list.remove();
            list = null;
            document.removeEventListener("mousedown", outside, true);
            if (focus) b.focus();
        };
        const choose = (v) => {
            close(true);
            if (v === b.value) return;
            b.value = v;
            show();
            b.dispatchEvent(new Event("change"));
        };
        const step = (by) => {
            const at = COND_ICONS.findIndex(([k]) => k === b.value);
            const to = COND_ICONS[Math.max(0, Math.min(COND_ICONS.length - 1, at + by))][0];
            if (to !== b.value) choose(to);
        };
        const open = () => {
            list = dialog.appendChild(el("div", "condiconlist"));
            list.setAttribute("role", "listbox");
            list.tabIndex = -1;
            let at = Math.max(0, COND_ICONS.findIndex(([k]) => k === b.value));
            const items = COND_ICONS.map(([k, name], i) => {
                const o = list.appendChild(el("div", "opt"));
                o.setAttribute("role", "option");
                o.dataset.value = k;
                o.title = name;
                o.innerHTML = iconsHtml(k);
                o.addEventListener("mousemove", () => mark(i));
                o.addEventListener("click", () => choose(k));
                return o;
            });
            const mark = (i) => {
                at = i;
                items.forEach((o, j) => o.setAttribute("aria-selected", String(j === i)));
            };
            mark(at);
            const r = b.getBoundingClientRect();
            list.style.left = `${r.left}px`;
            list.style.minWidth = `${r.width}px`;
            list.style.top = `${r.bottom + list.offsetHeight > window.innerHeight - 4 ? Math.max(4, r.top - list.offsetHeight) : r.bottom}px`;
            items[at].scrollIntoView({ block: "nearest" });
            list.addEventListener("keydown", (e) => {
                // (Not the dialog's keys: Escape closes the list alone.)
                e.stopPropagation();
                if (e.key === "ArrowDown" || e.key === "ArrowUp") {
                    e.preventDefault();
                    mark(Math.max(0, Math.min(items.length - 1, at + (e.key === "ArrowDown" ? 1 : -1))));
                    items[at].scrollIntoView({ block: "nearest" });
                } else if (e.key === "Enter" || e.key === " ") {
                    e.preventDefault();
                    choose(COND_ICONS[at][0]);
                } else if (e.key === "Escape" || e.key === "Tab") {
                    e.preventDefault();
                    close(true);
                }
            });
            document.addEventListener("mousedown", outside, true);
            list.focus();
        };
        b.addEventListener("click", () => (list ? close(true) : open()));
        // As a list box's: ↑↓ choose, Alt+↓ (F4) opens the list.
        b.addEventListener("keydown", (e) => {
            if ((e.altKey && e.key === "ArrowDown") || e.key === "F4") open();
            else if (e.key === "ArrowDown" || e.key === "ArrowUp") step(e.key === "ArrowDown" ? 1 : -1);
            else return;
            e.preventDefault();
        });
        return b;
    }

    // The kind of rule of "新しい書式ルール" a rule is of; its 書式スタイル (of "セルの値に基づいて…");
    // what of the cells it is about (of "指定の値を含むセルだけ…").
    const condKind = (r) =>
        ["dataBar", "colorScale", "iconSet"].includes(r.type)
            ? "scale"
            : ["top10", "aboveAverage", "expression"].includes(r.type)
              ? r.type
              : r.type === "duplicateValues" || r.type === "uniqueValues"
                ? "duplicateValues"
                : "contains";
    const condStyleOf = (r) => (r.type === "colorScale" ? ((r.colors || []).length === 3 ? "colorScale3" : "colorScale2") : r.type);
    const condWhatOf = (r) => (COND_TEXTS.some(([t]) => t === r.type) ? "text" : r.type);

    // Excel's dialogs of 条件付き書式: one of the quick ones of the menu (`o.kind` given), or
    // "新しい書式ルール" / "書式ルールの編集".
    function askCond(o) {
        if (!editable || busy || !sel || !view) return;
        if (entry) commit(null);
        o = o || {};
        if (o.kind) askQuickCond(o);
        else askCondRule(o);
    }

    // The quick dialogs of the menu (セルの強調表示ルール, 上位/下位ルール): `o.kind` the rule (with
    // `o.operator`, `o.bottom`, `o.percent`, `o.below`), `o.prompt` what it asks, `o.title`; the
    // format one of Excel's, or "ユーザー設定の書式…".
    function askQuickCond(o) {
        const form = openDialog(o.title, "conddlg quick");
        form.appendChild(el("div", "condprompt", o.prompt));
        const line = form.appendChild(el("div", "condline"));
        let read = () => ({});
        let first = null;
        if (o.kind === "cellIs") {
            const two = o.operator === "between" || o.operator === "notBetween";
            const a = (first = condInput(line, activeValue(), "value1"));
            let b = null;
            if (two) {
                line.appendChild(el("span", null, T("と", "and")));
                b = condInput(line, "", "value2");
            }
            read = () => (!condNeeded(a) || (b && !condNeeded(b)) ? null : { type: "cellIs", operator: o.operator, values: b ? [a.value, b.value] : [a.value] });
        } else if (o.kind === "text") {
            const t = (first = condInput(line, "", "text"));
            read = () => (condNeeded(t) ? { type: "containsText", text: t.value } : null);
        } else if (o.kind === "timePeriod") {
            const p = (first = condSelect(line, COND_PERIODS, "yesterday", "period"));
            read = () => ({ type: "timePeriod", period: p.value });
        } else if (o.kind === "duplicateValues") {
            const d = (first = condSelect(line, [["duplicateValues", T("重複", "duplicate")], ["uniqueValues", T("一意", "unique")]], "duplicateValues", "duplicate"));
            read = () => ({ type: d.value });
        } else if (o.kind === "top10") {
            const n = (first = line.appendChild(el("input")));
            n.type = "number";
            n.min = 1;
            n.max = o.percent ? 100 : 1000;
            n.value = 10;
            n.dataset.field = "rank";
            n.addEventListener("input", () => n.setCustomValidity(""));
            if (o.percent) line.appendChild(el("span", null, "%"));
            read = () => {
                const rank = Math.round(+n.value);
                if (!(rank >= 1 && rank <= +n.max)) {
                    n.setCustomValidity(T(`1〜${n.max} の数を入力してください`, `Enter a number from 1 to ${n.max}`));
                    n.reportValidity();
                    return null;
                }
                const r = { type: "top10", rank };
                if (o.bottom) r.bottom = true;
                if (o.percent) r.percent = true;
                return r;
            };
        } else if (o.kind === "aboveAverage") {
            read = () => (o.below ? { type: "aboveAverage", below: true } : { type: "aboveAverage" });
        }
        const fmtLine = line.appendChild(el("label", "condfmt"));
        fmtLine.appendChild(el("span", null, T("書式:", "Format:")));
        const fmtSel = condSelect(fmtLine, COND_FORMATS, "red", "format");
        // "ユーザー設定の書式…": the format made in "セルの書式設定" (back to the one chosen before
        // when none is made).
        let custom = null;
        let last = fmtSel.value;
        const customize = () =>
            askCondFormat(
                custom,
                (f) => {
                    custom = f;
                    fmtSel.value = f ? "custom" : last;
                    if (f) last = "custom";
                    fmtSel.focus();
                },
                () => {
                    fmtSel.value = last;
                    fmtSel.focus();
                },
            );
        fmtSel.addEventListener("change", () => {
            fmtSel.setCustomValidity("");
            if (fmtSel.value === "custom") customize();
            else last = fmtSel.value;
        });
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const rule = read();
            if (!rule) return;
            const preset = COND_FORMATS.find(([v]) => v === fmtSel.value);
            const f = preset && preset[2] ? preset[2] : custom;
            if (!f) {
                fmtSel.setCustomValidity(T("書式を選んでください", "Choose a format"));
                fmtSel.reportValidity();
                return;
            }
            rule.format = f;
            closeDialog();
            postCond(rule);
        });
        (first || fmtSel).focus();
        if (first && first.select) first.select();
    }

    // "新しい書式ルール" (`o.rule`: "書式ルールの編集" of that rule; `o.startKind`, `o.startStyle`: the
    // kind of rule, the 書式スタイル to start with), as Excel's: the kind of rule
    // from Excel's list, the settings of that kind, the format ("書式…"), and (not in Excel's:
    // there a new rule goes on the cells selected) the cells it goes on, "適用先". `o.range`:
    // those cells to start with (else the cells selected); `o.done(rule, range)`: what is done
    // with the rule made (else it is put on the cells); `o.back`: what キャンセル does.
    function askCondRule(o) {
        const init = o.rule || {};
        const initKind = o.rule ? condKind(o.rule) : o.startKind || "scale";
        const initSub = o.rule ? (initKind === "scale" ? condStyleOf(init) : condWhatOf(init)) : null;
        // A setting of the rule edited, for the fields of its kind (and of its `sub`: 書式スタイル,
        // or what of the cells).
        const given = (kind, key, value, sub) => (initKind === kind && (!sub || sub === initSub) && init[key] !== undefined && init[key] !== null ? init[key] : value);
        const form = openDialog(o.rule ? T("書式ルールの編集", "Edit Formatting Rule") : T("新しい書式ルール", "New Formatting Rule"), "conddlg", o.back);
        const whereLine = form.appendChild(el("label", "condtop"));
        whereLine.appendChild(el("span", "lbl", T("適用先:", "Applies to:")));
        const where = condInput(whereLine, condRefText(o.range || condRange()), "range");
        where.title = T("ルールを適用するセル（=$A$1:$B$10,$D$2 のように , で区切って複数の範囲も）", "The cells the rule applies to (several ranges separated by , too, like =$A$1:$B$10,$D$2)");
        const kindLine = form.appendChild(el("label", "condtop"));
        kindLine.appendChild(el("span", "lbl", T("ルールの種類:", "Select a Rule Type:")));
        const kinds = condSelect(kindLine, COND_KINDS, initKind, "kind");
        form.appendChild(el("div", "condcaption", T("ルールの内容を編集してください:", "Edit the Rule Description:")));
        const body = form.appendChild(el("div", "condbody"));

        // The format, of all the kinds but "セルの値に基づいて…" (kept as the kind changes).
        let fmt = init.format && Object.keys(init.format).length ? Object.assign({}, init.format) : null;
        const foot = body.appendChild(el("div", "condfoot"));
        foot.appendChild(el("span", "lbl", T("プレビュー:", "Preview:")));
        const preview = foot.appendChild(el("span", "condpreview"));
        const fmtButton = foot.appendChild(el("button", null, T("書式…", "Format…")));
        fmtButton.type = "button";
        fmtButton.dataset.act = "format";
        const fmtNote = body.appendChild(el("div", "condnote", T("書式を設定してください（書式…）。", "Set a format (Format…).")));
        const showFmt = () => {
            preview.textContent = fmt ? T("Aaあぁアァ亜宇", "AaBbCcYyZz") : T("書式が設定されていません", "No Format Set");
            preview.classList.toggle("none", !fmt);
            condStyle(preview, fmt || {});
        };
        showFmt();
        fmtNote.hidden = true;
        fmtButton.addEventListener("click", () =>
            askCondFormat(
                fmt,
                (f) => {
                    fmt = f;
                    fmtNote.hidden = true;
                    showFmt();
                    fmtButton.focus();
                },
                () => fmtButton.focus(),
            ),
        );

        const prompt = (box, text) => box.appendChild(el("div", "condprompt", text));
        const lineOf = (box) => box.appendChild(el("div", "condline"));
        // The kinds of rules: each fills its box, and gives `read()` (the rule's settings, or null:
        // something is missing, said where).
        const KINDS = {
            scale(box) {
                prompt(box, T("セルの値に基づいてすべてのセルを書式設定:", "Format all cells based on their values:"));
                const top = lineOf(box);
                const styleLine = top.appendChild(el("label"));
                styleLine.appendChild(el("span", "lbl", T("書式スタイル:", "Format Style:")));
                const style = condSelect(styleLine, COND_STYLES, (initKind === "scale" && initSub) || o.startStyle || "colorScale2", "style");
                // Each 書式スタイル's boxes, made when first chosen (and kept as it changes).
                const styles = {};
                const showStyle = () => {
                    if (!styles[style.value]) styles[style.value] = STYLES[style.value](box.appendChild(el("div", "condstyle")), top);
                    for (const [k, s] of Object.entries(styles)) {
                        s.box.hidden = k !== style.value;
                        for (const x of s.top) x.hidden = k !== style.value;
                    }
                };
                style.addEventListener("change", showStyle);
                showStyle();
                return { read: () => styles[style.value].read(), focus: () => style.focus() };
            },
            contains(box) {
                prompt(box, T("次のセルのみを書式設定:", "Format only cells with:"));
                const line = lineOf(box);
                const what = condSelect(line, COND_CONTAINS, initKind === "contains" ? initSub : "cellIs", "what");
                const op = condSelect(line, COND_OPERATORS, given("contains", "operator", "between", "cellIs"), "operator");
                const values = given("contains", "values", null, "cellIs");
                const a = condInput(line, values ? values[0] : "", "value1");
                const and = line.appendChild(el("span", null, T("と", "and")));
                const b = condInput(line, values ? values[1] || "" : "", "value2");
                const how = condSelect(line, COND_TEXTS, initSub === "text" ? init.type : "containsText", "textKind");
                const t = condInput(line, given("contains", "text", "", "text"), "text");
                const period = condSelect(line, COND_PERIODS, given("contains", "period", "yesterday", "timePeriod"), "period");
                const two = () => op.value === "between" || op.value === "notBetween";
                const show = () => {
                    const w = what.value;
                    op.hidden = a.hidden = w !== "cellIs";
                    and.hidden = b.hidden = w !== "cellIs" || !two();
                    how.hidden = t.hidden = w !== "text";
                    period.hidden = w !== "timePeriod";
                };
                what.addEventListener("change", show);
                op.addEventListener("change", show);
                show();
                return {
                    read: () => {
                        const w = what.value;
                        if (w === "cellIs") return !condNeeded(a) || (two() && !condNeeded(b)) ? null : { type: "cellIs", operator: op.value, values: two() ? [a.value, b.value] : [a.value] };
                        if (w === "text") return condNeeded(t) ? { type: how.value, text: t.value } : null;
                        if (w === "timePeriod") return { type: "timePeriod", period: period.value };
                        return { type: w };
                    },
                    focus: () => what.focus(),
                };
            },
            top10(box) {
                prompt(box, T("次に入る値を書式設定:", "Format values that rank in the:"));
                const line = lineOf(box);
                const which = condSelect(line, [["top", T("上位", "Top")], ["bottom", T("下位", "Bottom")]], given("top10", "bottom", false) ? "bottom" : "top", "which");
                const n = line.appendChild(el("input"));
                n.type = "number";
                n.min = 1;
                n.max = 1000;
                n.value = given("top10", "rank", 10);
                n.dataset.field = "rank";
                n.addEventListener("input", () => n.setCustomValidity(""));
                const pct = check(line, T("% (選択範囲に占める割合)", "% of the selected range"), !!given("top10", "percent", false));
                pct.dataset.field = "percent";
                return {
                    read: () => {
                        const rank = Math.round(+n.value);
                        const max = pct.checked ? 100 : 1000;
                        if (!(rank >= 1 && rank <= max)) {
                            n.setCustomValidity(T(`1〜${max} の数を入力してください`, `Enter a number from 1 to ${max}`));
                            n.reportValidity();
                            return null;
                        }
                        const r = { type: "top10", rank };
                        if (which.value === "bottom") r.bottom = true;
                        if (pct.checked) r.percent = true;
                        return r;
                    },
                    focus: () => which.focus(),
                };
            },
            aboveAverage(box) {
                prompt(box, T("次の値を書式設定:", "Format values that are:"));
                const line = lineOf(box);
                line.appendChild(el("span", null, T("選択範囲の平均値", "the average for the selected range")));
                const sd = given("aboveAverage", "stdDev", 0);
                const dir = given("aboveAverage", "below", false) ? "below" : "above";
                const avg = condSelect(line, COND_AVERAGES, sd ? `${dir}${sd}` : `${dir}${given("aboveAverage", "equal", false) ? "Eq" : ""}`, "average");
                return {
                    read: () => {
                        const [, d, x] = /^(above|below)(Eq|\d)?$/.exec(avg.value);
                        const r = { type: "aboveAverage" };
                        if (d === "below") r.below = true;
                        if (x === "Eq") r.equal = true;
                        else if (x) r.stdDev = +x;
                        return r;
                    },
                    focus: () => avg.focus(),
                };
            },
            duplicateValues(box) {
                prompt(box, T("すべての値を書式設定:", "Format all:"));
                const line = lineOf(box);
                const d = condSelect(line, [["duplicateValues", T("重複", "duplicate")], ["uniqueValues", T("一意", "unique")]], initKind === "duplicateValues" ? init.type : "duplicateValues", "duplicate");
                line.appendChild(el("span", null, T("値 (選択範囲内)", "values in the selected range")));
                return { read: () => ({ type: d.value }), focus: () => d.focus() };
            },
            expression(box) {
                prompt(box, T("次の数式を満たす場合に値を書式設定:", "Format values where this formula is true:"));
                const f = condInput(box, given("expression", "formula", ""), "formula");
                f.classList.add("wide");
                f.placeholder = "=$A1>100";
                return {
                    read: () => {
                        if (f.value.trim().replace(/^=/, "").trim()) return { type: "expression", formula: f.value.trim() };
                        f.setCustomValidity(T("数式を入力してください", "Enter a formula"));
                        f.reportValidity();
                        return null;
                    },
                    focus: () => f.focus(),
                };
            },
        };
        // A setting of the 書式スタイル `k` of the rule edited.
        const scaleGiven = (k, key, value) => given("scale", key, value, k);
        // The values (`cfvo`) of a scale or a bar in columns (最小値・中間点・最大値), their
        // 種類・値 (and 色) in rows, as Excel lays them out.
        const columns = (where, heads, fields, withColor) => {
            const grid = where.appendChild(el("div", "condcols"));
            grid.style.gridTemplateColumns = `auto repeat(${heads.length}, minmax(0, 1fr))`;
            grid.appendChild(el("span"));
            for (const h of heads) grid.appendChild(el("span", "head", h));
            const rows = [[T("種類:", "Type:"), "type"], [T("値:", "Value:"), "value"]].concat(withColor ? [[T("色:", "Color:"), "pick"]] : []);
            for (const [label, key] of rows) {
                grid.appendChild(el("span", "lbl", label));
                for (const f of fields) grid.appendChild(f[key]);
            }
            return grid;
        };
        const previewLine = (where) => {
            const l = where.appendChild(el("div", "condline condscalepreview"));
            l.appendChild(el("span", "lbl", T("プレビュー:", "Preview:")));
            return l.appendChild(el("span", "condscalebar"));
        };
        const colorScale = (three) => (box) => {
            const k = three ? "colorScale3" : "colorScale2";
            // (Excel's colors to start with.)
            const was = scaleGiven(k, "colors", null) || (three ? ["#F8696B", "#FFEB84", "#63BE7B"] : ["#FF7128", "#FFEF9C"]);
            const t = scaleGiven(k, "thresholds", null) || (three ? [{ type: "min" }, { type: "percentile", value: "50" }, { type: "max" }] : [{ type: "min" }, { type: "max" }]);
            const fields = [pointFields(POINT_LEAST, t[0], was[0])];
            if (three) fields.push(pointFields(POINT_BETWEEN, t[1], was[1]));
            fields.push(pointFields(POINT_GREATEST, t[t.length - 1], was[was.length - 1]));
            columns(box, three ? [T("最小値", "Minimum value"), T("中間点", "Midpoint"), T("最大値", "Maximum value")] : [T("最小値", "Minimum value"), T("最大値", "Maximum value")], fields, true);
            const bar = previewLine(box);
            const paint = () => (bar.style.background = `linear-gradient(to right, ${fields.map((f) => f.color()).join(", ")})`);
            for (const f of fields) f.pick.addEventListener("input", paint);
            paint();
            return {
                box,
                top: [],
                read: () => {
                    const points = fields.map((f) => f.read());
                    if (points.includes(null)) return null;
                    return { type: "colorScale", colors: fields.map((f) => f.color()), thresholds: points };
                },
            };
        };
        const STYLES = {
            colorScale2: colorScale(false),
            colorScale3: colorScale(true),
            dataBar(box, top) {
                const only = check(top, T("棒のみ表示", "Show Bar Only"), !!scaleGiven("dataBar", "barOnly", false));
                only.dataset.field = "barOnly";
                const t = scaleGiven("dataBar", "thresholds", null) || [{ type: "auto" }, { type: "auto" }];
                const fields = [pointFields(POINT_BAR_LEAST, t[0]), pointFields(POINT_BAR_GREATEST, t[1])];
                columns(box, [T("最小値", "Minimum value"), T("最大値", "Maximum value")], fields, false);
                // バーの外観: 塗りつぶし and its color, 枠線 and its color (as Excel's, a border of
                // the bar's color to start with).
                box.appendChild(el("div", "condsub", T("バーの外観:", "Bar Appearance:")));
                const look = box.appendChild(el("div", "condcols"));
                look.style.gridTemplateColumns = "minmax(0, 2.1fr) minmax(0, .8fr) minmax(0, 1.4fr) minmax(0, .8fr)";
                for (const h of [T("塗りつぶし", "Fill"), T("色", "Color"), T("枠線", "Border"), T("色", "Color")]) look.appendChild(el("span", "head", h));
                const fill = condSelect(look, [["gradient", T("塗りつぶし (グラデーション)", "Gradient Fill")], ["solid", T("塗りつぶし (単色)", "Solid fill")]], scaleGiven("dataBar", "solid", false) ? "solid" : "gradient", "barFill");
                const color = (value, name) => {
                    const pick = look.appendChild(colorInput(value));
                    pick.dataset.field = name;
                    return pick;
                };
                const c = color((scaleGiven("dataBar", "colors", null) || ["#638EC6"])[0], "barColor");
                const given = scaleGiven("dataBar", "barBorder", undefined);
                const line = condSelect(look, [["none", T("枠線なし", "No Border")], ["solid", T("枠線 (実線)", "Solid Border")]], given === false ? "none" : "solid", "barBorder");
                const bc = color(typeof given === "string" ? given : c.value, "barBorderColor");
                // (The border's color follows the bar's until it is chosen.)
                let follow = typeof given !== "string";
                bc.addEventListener("input", () => (follow = false));
                // "負の値と軸…" (its own dialog) and "棒の方向".
                let neg = {
                    negativeFill: scaleGiven("dataBar", "negativeFill", "#FF0000"),
                    negativeFillSame: !!scaleGiven("dataBar", "negativeFillSame", false),
                    negativeBorder: scaleGiven("dataBar", "negativeBorder", "#FF0000"),
                    negativeBorderSame: !!scaleGiven("dataBar", "negativeBorderSame", false),
                    axis: scaleGiven("dataBar", "axis", "automatic"),
                    axisColor: scaleGiven("dataBar", "axisColor", "#000000"),
                };
                const more = box.appendChild(el("div", "condline condbarmore"));
                const negButton = more.appendChild(el("button", null, T("負の値と軸…", "Negative Value and Axis…")));
                negButton.type = "button";
                negButton.dataset.act = "negative";
                negButton.addEventListener("click", () =>
                    askBarNegative(
                        neg,
                        line.value !== "none",
                        (n) => {
                            neg = n;
                            negButton.focus();
                        },
                        () => negButton.focus(),
                    ),
                );
                const dirLine = more.appendChild(el("label"));
                dirLine.appendChild(el("span", null, T("棒の方向:", "Bar Direction:")));
                const direction = condSelect(dirLine, [["context", T("コンテキスト", "Context")], ["leftToRight", T("左から右", "Left-to-Right")], ["rightToLeft", T("右から左", "Right-to-left")]], scaleGiven("dataBar", "direction", "context"), "direction");
                // (The bar in its box, as in a cell.)
                const bar = previewLine(box).appendChild(el("span", "barfill"));
                const paint = () => {
                    if (follow) bc.value = c.value;
                    bc.disabled = line.value === "none";
                    const rtl = direction.value === "rightToLeft";
                    bar.style.background = fill.value === "solid" ? c.value : `linear-gradient(to ${rtl ? "left" : "right"}, ${c.value}, #fff)`;
                    bar.style.borderColor = line.value === "none" ? "transparent" : bc.value;
                    bar.style.marginLeft = rtl ? "auto" : "";
                };
                for (const x of [fill, c, line, bc, direction]) x.addEventListener(x.tagName === "SELECT" ? "change" : "input", paint);
                paint();
                return {
                    box,
                    top: [only.parentNode],
                    read: () => {
                        const points = fields.map((f) => f.read());
                        if (points.includes(null)) return null;
                        const r = Object.assign({ type: "dataBar", colors: [c.value.toUpperCase()], thresholds: points, barBorder: line.value === "none" ? false : bc.value.toUpperCase(), direction: direction.value }, neg);
                        if (fill.value === "solid") r.solid = true;
                        if (only.checked) r.barOnly = true;
                        return r;
                    },
                };
            },
            iconSet(box, top) {
                const rev = top.appendChild(el("button", "condreverse", T("アイコンの順序を逆にする", "Reverse Icon Order")));
                rev.type = "button";
                rev.dataset.act = "reverse";
                let reversed = !!scaleGiven("iconSet", "reverse", false);
                // "アイコンを個別に指定" (the icon of a line chosen from all the icons): the icons
                // from the least, [set, index] (["NoIcons", 0]: none), as the file keeps them;
                // null: those of the style. (Reversed, they are reversed; another style chosen,
                // they go.)
                let custom = scaleGiven("iconSet", "customIcons", null);
                if (custom) {
                    custom = custom.map((x) => x.slice());
                    if (reversed) custom.reverse();
                    reversed = false;
                }
                const line = lineOf(box);
                const sl = line.appendChild(el("label"));
                sl.appendChild(el("span", "lbl", T("アイコン スタイル:", "Icon Style:")));
                const s = iconPicker(sl, scaleGiven("iconSet", "icons", "3TrafficLights1"));
                const only = check(line, T("アイコンのみ表示", "Show Icon Only"), !!scaleGiven("iconSet", "iconOnly", false));
                only.dataset.field = "iconOnly";
                box.appendChild(el("div", "condsub", T("次のルールに従って各アイコンを表示:", "Display each icon according to these rules:")));
                const grid = box.appendChild(el("div", "condicongrid"));
                // The values of the icons (the first: where the least starts), kept as the set
                // changes when it has as many icons.
                let points = scaleGiven("iconSet", "thresholds", null);
                let rows = [];
                const draw = () => {
                    const n = data.iconSets[s.value].length;
                    if (rows.length) points = [points[0]].concat(rows.map((r) => r.now()).reverse());
                    if (!points || points.length !== n) points = Array.from({ length: n }, (_, i) => ({ type: "percent", value: String(Math.round((i * 100) / n)), gte: true }));
                    if (custom && custom.length !== n) custom = null;
                    // The icon of the k-th line (the greatest first).
                    const icon = (k) => {
                        if (!custom) return iconSvg(s.value, reversed ? k : n - 1 - k);
                        const [set, i] = custom[n - 1 - k];
                        return set === "NoIcons" ? `<span class="ic none">${T("なし", "None")}</span>` : iconSvg(set, i);
                    };
                    // (The style: "ユーザー設定" while icons are chosen one by one, as Excel says.)
                    s.classList.toggle("custom", !!custom);
                    s.innerHTML = `${custom ? `<span class="icons customname">${T("ユーザー設定", "Custom")}</span>` : iconsHtml(s.value)}<span class="chev"></span>`;
                    s.title = custom ? T("ユーザー設定", "Custom") : iconName(s.value);
                    rev.setAttribute("aria-pressed", String(reversed));
                    grid.textContent = "";
                    for (const h of [T("アイコン", "Icon"), "", "", T("値", "Values"), T("種類", "Type")]) grid.appendChild(el("span", "head", h));
                    rows = [];
                    const texts = [];
                    // What the icon below one is for: under its value.
                    const relabel = () => {
                        for (let k = 1; k < n; k++) {
                            const p = rows[k - 1].now();
                            texts[k].textContent = T(`値 ${p.gte ? "<" : "<="} ${p.value === "" ? "?" : p.value}${k < n - 1 ? " および" : ""}`, `value ${p.gte ? "<" : "<="} ${p.value === "" ? "?" : p.value}${k < n - 1 ? " and" : ""}`);
                        }
                    };
                    // The greatest first, as Excel lists them.
                    for (let k = 0; k < n; k++) {
                        const pick = grid.appendChild(el("button", "icon"));
                        pick.type = "button";
                        pick.innerHTML = `${icon(k)}<span class="chev"></span>`;
                        pick.title = T("アイコンを選ぶ", "Choose the icon");
                        pick.addEventListener("click", () =>
                            pickOneIcon(pick, (one) => {
                                // (From the icons shown: those of the style, in their order.)
                                if (!custom) custom = Array.from({ length: n }, (_, i) => [s.value, reversed ? n - 1 - i : i]);
                                reversed = false;
                                custom[n - 1 - k] = one;
                                draw();
                            }),
                        );
                        texts.push(grid.appendChild(el("span", "what", k === 0 ? T("値が", "when value is") : "")));
                        if (k === n - 1) {
                            texts[k].classList.add("last");
                            break;
                        }
                        const t = points[n - 1 - k];
                        const op = condSelect(grid, [["1", ">="], ["0", ">"]], t.gte === false ? "0" : "1", "gte");
                        const point = pointFields(POINT_BETWEEN, t);
                        grid.appendChild(point.value);
                        grid.appendChild(point.type);
                        for (const x of [op, point.type]) x.addEventListener("change", relabel);
                        point.value.addEventListener("input", relabel);
                        rows.push({
                            read: () => {
                                const x = point.read();
                                return x && Object.assign(x, { gte: op.value === "1" });
                            },
                            now: () => Object.assign(point.now(), { gte: op.value === "1" }),
                        });
                    }
                    relabel();
                };
                s.addEventListener("change", () => {
                    custom = null;
                    draw();
                });
                rev.addEventListener("click", () => {
                    if (custom) custom.reverse();
                    else reversed = !reversed;
                    draw();
                });
                draw();
                return {
                    box,
                    top: [rev],
                    read: () => {
                        const read = rows.map((r) => r.read());
                        if (read.includes(null)) return null;
                        const r = { type: "iconSet", icons: s.value, thresholds: [points[0]].concat(read.reverse()) };
                        if (custom) r.customIcons = custom.map((x) => x.slice());
                        else if (reversed) r.reverse = true;
                        if (only.checked) r.iconOnly = true;
                        return r;
                    },
                };
            },
        };

        // Each kind's box, made when first chosen (and kept, as Excel keeps what was set).
        const panes = {};
        const showKind = () => {
            const k = kinds.value;
            if (!panes[k]) {
                const box = body.insertBefore(el("div", "condpane"), foot);
                panes[k] = Object.assign({ box }, KINDS[k](box));
            }
            for (const [key, p] of Object.entries(panes)) p.box.hidden = key !== k;
            foot.hidden = k === "scale";
            fmtNote.hidden = true;
        };
        kinds.addEventListener("change", showKind);
        showKind();
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const areas = condAreas(where.value);
            if (!areas) {
                where.setCustomValidity(T("このシートのセル範囲を指定してください（例: =$A$1:$B$10）", "Give a range of cells of this sheet (e.g. =$A$1:$B$10)"));
                where.reportValidity();
                return;
            }
            const pane = panes[kinds.value];
            const rule = pane.read();
            if (!rule) return;
            if (kinds.value !== "scale") {
                if (!fmt) {
                    fmtNote.hidden = false;
                    fmtButton.focus();
                    return;
                }
                rule.format = fmt;
            }
            const range = condRangeText(areas);
            if (o.done) return o.done(rule, range);
            closeDialog();
            postCond(rule, range);
        });
        kinds.focus();
    }

