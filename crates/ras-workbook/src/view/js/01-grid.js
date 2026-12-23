// The grid of `ras book view` (and of the editor's sheet panel): draws the sheets of DATA.
// (A sheet: `filter` is its filter's range, `filterColumns` { offset: { values, blanks } | { other } } the columns filtered.)
// DATA = { editable?: true, host?: "parent", functions?, iconSets?: { set: [SVG] }, file, sheets: [sheet_view...], images: [data URL], diff: { before, structure: [text], changes: { sheet: [{ a, before, after }] } } | null, active: name | null, focus?: true }
// (`focus`: `active` was asked for (`ras book view --sheet`) and comes before the sheet shown last time.)
//
// The grid goes on past the cells as Excel's does: empty rows and columns are added while the
// sheet is scrolled to its end. The objects of the sheet's drawing (shapes, pictures, controls)
// lie over the cells, placed by their anchors on the grid as it is drawn.
"use strict";
(function () {
    // The display language: the page's `<html lang>` (set by `view::page` from the display
    // language of RAS), Japanese or English. `T(ja, en)`: the text in it.
    const LANG = /^ja\b/i.test(document.documentElement.lang || "ja") ? "ja" : "en";
    const T = (ja, en) => (LANG === "ja" ? ja : en);
    const data = window.DATA;
    const $ = (id) => document.getElementById(id);
    const el = (tag, cls, text) => {
        const e = document.createElement(tag);
        if (cls) e.className = cls;
        if (text !== undefined) e.textContent = text;
        return e;
    };
    const colName = (c) => {
        let s = "";
        for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
        return s;
    };
    const address = (r, c) => colName(c) + (r + 1);
    const parse = (a) => {
        const m = /^([A-Z]+)(\d+)$/.exec(a);
        if (!m) return null;
        let c = 0;
        for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64;
        return [+m[2] - 1, c - 1];
    };
    // What a list of runs of columns (`[first, last, value]`, in order: a sheet's `colStyles`,
    // `colFormats`) gives the column `c`.
    const colRun = (runs, c) => {
        if (!runs) return undefined;
        let [lo, hi] = [0, runs.length - 1];
        while (lo <= hi) {
            const mid = (lo + hi) >> 1;
            const [a, b, v] = runs[mid];
            if (c < a) hi = mid - 1;
            else if (c > b) lo = mid + 1;
            else return v;
        }
        return undefined;
    };
    const changes = (data.diff && data.diff.changes) || {};
    // The rows and columns inserted and deleted since the workbook compared with, by sheet.
    const lineChanges = (data.diff && data.diff.lines) || {};
    // The headers of `sheet` to mark: `{ rows, cols }`, each a Map of the line to its mark
    // (`{ ins, del, title }`: inserted, deleted before it).
    function headMarks(sheet) {
        const out = { rows: new Map(), cols: new Map() };
        for (const x of lineChanges[sheet.name] || []) {
            const map = x.c ? out.cols : out.rows;
            if (x.ins) {
                for (let i = x.at; i < x.at + x.n; i++) map.set(i, { ins: true, title: x.text });
            } else {
                const was = (x.removed || []).map(([a, v]) => `${a}: ${v}`);
                const title = [x.text, ...was.slice(0, 20), ...(was.length > 20 ? [T(`…ほか ${was.length - 20} 個`, `… ${was.length - 20} more`)] : [])].join("\n");
                const mark = map.get(x.at) || {};
                map.set(x.at, { ...mark, del: true, title: mark.title ? `${mark.title}\n${title}` : title });
            }
        }
        return out;
    }
    // A header marked as `headMarks` says.
    function markHead(th, mark) {
        if (!mark) return;
        if (mark.ins) th.classList.add("ins");
        if (mark.del) th.classList.add("delb");
        th.title = mark.title;
    }
    const KEY = 16384;
    // The height of the column headers, until it is measured (px).
    const HEAD_H = 24;
    // How far past the visible part the grid is kept drawn (px).
    const AHEAD = 400;
    // The rows of a block drawn with or without its cells together (see `v.hydrate`).
    const DRY = 64;

    // What is kept when the page is drawn again (the editor redraws it at every stop).
    // The editor is VS Code's (its webview), or, with `host: "parent"`, the page that holds this
    // one in a frame (the playground): what is posted goes to it as `{ rasView: message }`, and
    // what is kept is kept in the session's storage. In a frame without storage (RAS on web's,
    // sandboxed), the page that holds it keeps it: posted (`{ type: "state", state }`), and
    // given back to the page drawn again (`window.RAS_VIEW_STATE`).
    const parentHost = () => {
        const key = "ras-view-state";
        return {
            postMessage: (m) => window.parent.postMessage({ rasView: m }, "*"),
            getState: () => {
                try {
                    return JSON.parse(sessionStorage.getItem(key) || "null");
                } catch {
                    return window.RAS_VIEW_STATE || null;
                }
            },
            setState: (state) => {
                try {
                    sessionStorage.setItem(key, JSON.stringify(state));
                } catch {
                    window.parent.postMessage({ rasView: { type: "state", state } }, "*");
                }
            },
        };
    };
    const vscode =
        typeof acquireVsCodeApi === "function" ? acquireVsCodeApi() : data.host === "parent" && window.parent !== window ? parentHost() : null;
    const saved = (vscode && vscode.getState()) || {};
    const remember = (patch) => {
        Object.assign(saved, patch);
        if (vscode) vscode.setState(saved);
    };

    let current = null;
    // The object (a shape, a control) selected, and the cell of the active cell.
    let selected = null;
    let selectedObj = null;
    // The points of a freeform being edited (頂点の編集: `editPoints`).
    let pointsEdit = null;
    // The picture being cropped (トリミング: `cropPicture`).
    let cropEdit = null;
    // The other objects selected with it (Ctrl or Shift and a click), as Excel selects several.
    let others = [];
    let activeTd = null;
    // The sheet as drawn: its table, the rows and columns so far, where they are.
    let view = null;

    // Cells are edited only in the editor's panel, on a page made for it: the editor writes the
    // workbook file and draws the page again.
    const editable = !!(data.editable && vscode);
    const MAXR = 1048576;
    const MAXC = 16384;
    // The selection: { kind: "cells" | "rows" | "cols" | "all", nr, nc (where it was started), fr, fc
    // (where it reaches), ar, ac (the active cell), r1, c1, r2, c2 }. Kept by sheet.
    let sel = null;
    // The other areas of a selection made with Ctrl: [{ kind, r1, c1, r2, c2 }] (sel is the last).
    let areas = [];
    const sels = saved.sels || {};
    // What is being typed: { mode: "enter" | "edit", where: "cell" | "bar", original }.
    let entry = null;
    // An edit was posted: nothing more until the page is drawn again, or the edit is refused.
    let busy = false;
    let drag = null;
    // An object moved or sized and sent, until the sheet is drawn again: it back as it was if the
    // edit is not made.
    let undrag = null;
    // The cells copied or cut: { sheet, kind, r1, c1, r2, c2, cut, text }.
    let clip = saved.clip || null;

    function clearSelection() {
        pointsEdit = null;
        cropEdit = null;
        for (const box of [selected, ...others.map((o) => o.box)]) unmark(box);
        selected = null;
        selectedObj = null;
        others = [];
        refreshEventButton();
        refreshShapeTools();
        if (activeTd) activeTd.classList.remove("sel");
        activeTd = null;
        if (view) {
            view.refs.textContent = "";
            view.selbox.hidden = view.selshade.hidden = true;
            view.fillh.hidden = true;
            for (const th of view.hl) th.classList.remove("hs");
            view.hl = [];
        }
    }

    // ---- formulas: the references in them, colored as Excel colors them while one is edited

    const REF_COLORS = ["#2f6fdb", "#d64545", "#7b3fb8", "#2e9e4f", "#c46a00", "#0097a7", "#c0398a"];
    const REF = /(?<![\p{L}\p{N}_.$\]])((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[0-9]+:\$?[0-9]+)(?![\p{L}\p{N}_(!])/gu;
    const colNumber = (letters) => {
        let c = 0;
        for (const ch of letters) c = c * 26 + ch.charCodeAt(0) - 64;
        return c - 1;
    };
    // A reference as rows and columns: [r1, c1, r2, c2] (whole columns and rows to the ends).
    function area(text) {
        const ends = text.replace(/\$/g, "").split(":");
        const one = (t) => {
            const m = /^([A-Z]*)([0-9]*)$/.exec(t);
            return m ? [m[2] ? +m[2] - 1 : null, m[1] ? colNumber(m[1]) : null] : [null, null];
        };
        const [a, b] = [one(ends[0]), one(ends[1] || ends[0])];
        const rows = [a[0], b[0]].map((x, i) => (x === null ? (i ? 1048575 : 0) : x));
        const cols = [a[1], b[1]].map((x, i) => (x === null ? (i ? 16383 : 0) : x));
        return [Math.min(...rows), Math.min(...cols), Math.max(...rows), Math.max(...cols)];
    }
    // The references of a formula outside its strings: [{ start, end, sheet, area }].
    function references(formula) {
        const out = [];
        // Strings ("..." with "" inside) are left out.
        const masked = formula.replace(/"(?:[^"]|"")*"/g, (m) => " ".repeat(m.length));
        for (const m of masked.matchAll(REF)) {
            const sheet = m[1] ? m[1].slice(0, -1).replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : null;
            out.push({ start: m.index, end: m.index + m[0].length, sheet, area: area(m[2]) });
        }
        return out;
    }

    // The colors of the references of a formula, and their boxes on the grid (those of this sheet).
    // (`home`: the sheet of the formula when another is shown, whose references without a
    // sheet's name are not boxed.)
    function colorRefs(sheet, formula, refs, home) {
        const colors = new Map();
        for (const ref of refs) {
            const key = `${ref.sheet || ""}!${ref.area.join(",")}`;
            if (!colors.has(key)) colors.set(key, REF_COLORS[colors.size % REF_COLORS.length]);
            ref.color = colors.get(key);
            if ((!ref.sheet && (!home || home === sheet)) || ref.sheet === sheet.name) ref.box = outline(ref.area, ref.color);
        }
        return refs;
    }

    // `text` into `box`, its references (colorRefs) in their colors (spans of the class `cls`),
    // and its parentheses (parenMarks) in the colors of their depths.
    function refSpans(box, text, refs, cls, parens) {
        box.textContent = "";
        const marks = [...refs.map((r) => ({ start: r.start, end: r.end, cls, color: r.color })), ...(parens || [])].sort((a, b) => a.start - b.start);
        let at = 0;
        for (const m of marks) {
            if (m.start < at) continue;
            box.appendChild(document.createTextNode(text.slice(at, m.start)));
            const span = box.appendChild(el("span", m.cls, text.slice(m.start, m.end)));
            if (m.color) span.style.color = m.color;
            at = m.end;
        }
        box.appendChild(document.createTextNode(text.slice(at)));
    }
    // The parentheses of a formula outside its strings, as an editor of code colors them: by
    // their depth (three colors round), a ) without its ( as wrong; the pair at the caret (a
    // parenthesis just before it, else just after it) marked. [{ start, end, cls }]
    function parenMarks(text, caret) {
        if (!/^[=+-]/.test(text)) return [];
        const out = [];
        const open = [];
        for (const tk of formulaTokens(text)) {
            if (tk.k !== "ch") continue;
            if (tk.t === "(") {
                const m = { start: tk.at, end: tk.at + 1, depth: open.length, pair: null };
                open.push(m);
                out.push(m);
            } else if (tk.t === ")") {
                const o = open.pop();
                const m = { start: tk.at, end: tk.at + 1, depth: o ? o.depth : -1, pair: o || null };
                if (o) o.pair = m;
                out.push(m);
            }
        }
        const at = caret === null || caret === undefined ? -1 : caret;
        const hit = out.find((m) => m.start === at - 1) || out.find((m) => m.start === at);
        for (const m of out) {
            m.cls = m.depth < 0 ? "par bad" : `par p${m.depth % 3}`;
            if (hit && hit.pair && (m === hit || m === hit.pair)) m.cls += " match";
        }
        return out;
    }

    // The name box and the formula bar for the active cell.
    function showCell(sheet, cell, r, c) {
        cell = cell || {};
        view.refs.textContent = "";
        showName(sheet, r, c);
        const fx = $("fx");
        fx.textContent = "";
        const spill = !cell.f && spillAt(sheet, r, c);
        const anchor = spill && view && view.cells.get(spill[0] * KEY + spill[1]);
        if (cell.f) {
            // (Its references in colors, and boxed on the grid, only while it is edited, as
            // Excel shows them.)
            if (debugging() && /^=/.test(cell.f)) showDebug(sheet, cell.f, r, c);
            else {
                const shown = fxShown(cell.f);
                refSpans(fx, shown, [], "", parenMarks(shown, null));
            }
        } else if (anchor && anchor.f) {
            // A cell a formula spilled into: the formula, grayed, as Excel shows it.
            fx.appendChild(el("span", "spilled", fxShown(anchor.f)));
        } else {
            fx.textContent = cell.v || cell.t || "";
        }
        const was = (changes[sheet.name] || []).find((x) => x.a === address(r, c));
        if (was) fx.appendChild(el("span", "was", was.from ? T(`変更前（${was.from}）: ${was.before}`, `Before (${was.from}): ${was.before}`) : T(`変更前: ${was.before}`, `Before: ${was.before}`)));
    }

    // The range a dynamic-array formula spilled into that holds the cell: [r1, c1, r2, c2].
    function spillAt(sheet, r, c) {
        return (sheet.spills || []).find(([r1, c1, r2, c2]) => r >= r1 && r <= r2 && c >= c1 && c <= c2) || null;
    }

    // A box around the cells of a reference on the grid (as far as it is drawn).
    function outline([r1, c1, r2, c2], color) {
        const v = view;
        if (!v || r1 >= v.nrows || c1 >= v.ncols) return;
        r2 = Math.min(r2, v.nrows - 1);
        c2 = Math.min(c2, v.ncols - 1);
        const x = columnLeft(v, c1),
            y = rowTop(v, r1);
        const x2 = columnLeft(v, c2 + 1),
            y2 = rowTop(v, r2 + 1);
        const box = v.refs.appendChild(el("div", "refbox"));
        Object.assign(box.style, { left: `${x}px`, top: `${y}px`, width: `${Math.max(2 * SPX(), x2 - x + SPX())}px`, height: `${Math.max(2 * SPX(), y2 - y + SPX())}px`, borderColor: color, background: `${color}14` });
        pinTo(box, pinOf(v, { x, y, w: x2 - x, h: y2 - y }));
        return box;
    }

    // ---- the formula view (Excel's 数式の表示): formulas in the cells, columns twice as wide

    let formulas = !!saved.formulas;
    function showFormulas(on) {
        formulas = on;
        remember({ formulas: on });
        $("formulas").classList.toggle("on", on);
        $("formulas").setAttribute("aria-pressed", String(on));
        if (current) {
            const grid = $("grid");
            const [x, y] = [grid.scrollLeft, grid.scrollTop];
            draw(current);
            scrollTo(x, y);
        }
    }

    // `add` (Ctrl or Shift held): added to the objects selected, or taken out of them if it is
    // one (as Excel selects several shapes and controls; only those that can be moved).
    function selectObject(box, obj, add) {
        // (Selected on the sheet: the selection pane acts on the objects selected again.)
        if (!listPicking && listCurrent) setCurrent(null);
        if (add && selected && selectedObj && movable(selectedObj) && movable(obj)) {
            if (entry) cancelEntry();
            if (obj === selectedObj || others.includes(obj)) {
                unmark(box);
                if (obj === selectedObj) {
                    const next = others.pop();
                    [selected, selectedObj] = next ? [next.box, next] : [null, null];
                } else others = others.filter((o) => o !== obj);
                if (!selectedObj) {
                    clearSelection();
                    if (sel) setSel(sel, false);
                    return;
                }
            } else {
                others.push(selectedObj);
                [selected, selectedObj] = [box, obj];
                mark(box, obj);
            }
            refreshEventButton();
            refreshShapeTools();
            showObjectName();
            return;
        }
        if (entry) cancelEntry();
        clearSelection();
        selected = box;
        selectedObj = obj;
        mark(box, obj);
        refreshEventButton();
        refreshShapeTools();
        showObjectName();
    }
    function mark(box, obj) {
        box.classList.add("on");
        addHandles(box, obj);
    }
    function unmark(box) {
        if (!box) return;
        box.classList.remove("on");
        box.classList.remove("framed");
        box.classList.remove("pointsdrag");
        box.classList.remove("cropping");
        for (const f of box.querySelectorAll(".objframe")) f.remove();
    }
    function showObjectName() {
        const obj = selectedObj;
        $("name").value = obj.name || "";
        $("fx").textContent = obj.macro ? T(`${eventName(obj)}イベント: ${obj.macro}`, `${eventName(obj)} event: ${obj.macro}`) : "";
    }
    // The objects selected (the one selected last first); `isSelected`: one of them.
    const selectedObjects = () => (selected && selectedObj ? [selectedObj, ...others] : []);
    const isSelected = (obj) => !!selected && (obj === selectedObj || others.includes(obj));

    // The width of a column and the height of a row (px), drawn or not.
    function width(sheet, c) {
        const k = formulas ? 2 : 1;
        if (c < sheet.cols) return sheet.colWidths[c] * k;
        const w = sheet.moreWidths && sheet.moreWidths[c];
        return (w !== undefined ? w : sheet.defaultWidth) * k;
    }
    function height(sheet, r) {
        if (r < sheet.rows) {
            const h = sheet.rowHeights[r];
            return h === null ? fitHeight(sheet, r) : h;
        }
        const h = sheet.moreHeights && sheet.moreHeights[r];
        return h !== undefined ? h : sheet.rowStyles && sheet.rowStyles[r] !== undefined ? fitHeight(sheet, r) : sheet.defaultHeight;
    }

    // ---- the fonts of the cells, and the heights of the rows Excel fits to them

    // The CSS font-family of an Excel font name (as the workbook writes it: Japanese names also
    // by their English names).
    const FONT_ALIASES = {
        "游ゴシック": "Yu Gothic",
        "游ゴシック Light": "Yu Gothic Light",
        "游ゴシック Medium": "Yu Gothic Medium",
        "游明朝": "Yu Mincho",
        "ＭＳ Ｐゴシック": "MS PGothic",
        "ＭＳ ゴシック": "MS Gothic",
        "ＭＳ Ｐ明朝": "MS PMincho",
        "ＭＳ 明朝": "MS Mincho",
        "メイリオ": "Meiryo",
        "BIZ UDゴシック": "BIZ UDGothic",
        "BIZ UDPゴシック": "BIZ UDPGothic",
        "BIZ UD明朝 Medium": "BIZ UDMincho Medium",
        "BIZ UDP明朝 Medium": "BIZ UDPMincho Medium",
    };
    function fontFamily(name) {
        const quote = (s) => `'${s.replace(/['\\;"]/g, "")}'`;
        let out = quote(name);
        if (FONT_ALIASES[name]) out += `,${quote(FONT_ALIASES[name])}`;
        // (Aptos, which a browser does not have: Corbel is about as wide; see font_family in Rust.)
        if (/^Aptos/.test(name)) out += ",Corbel,Calibri";
        return out + (/明朝|Mincho/.test(name) ? ",'Yu Mincho',serif" : ",'Yu Gothic',Meiryo,sans-serif");
    }
    // The workbook's font: that of the cells without one of their own.
    const bookFont = (sheet) => sheet.font || { name: "游ゴシック", size: 11, css: fontFamily("游ゴシック") };
    // The font of the cells drawn with the CSS `css`: { family, pt, name }.
    function fontOfCss(sheet, css) {
        const f = bookFont(sheet);
        const family = (/font-family:([^;]+)/.exec(css || "") || [])[1] || f.css;
        const pt = +(/font-size:([\d.]+)pt/.exec(css || "") || [])[1] || f.size;
        const name = (/font-family:'([^']*)'/.exec(css || "") || [])[1] || f.name;
        return { family, pt, name };
    }
    // The ascent and descent of a font `px` high (as the browser rounds them).
    const fontMetrics = new Map();
    function metricsOf(family, px) {
        const k = `${px}|${family}`;
        let m = fontMetrics.get(k);
        if (!m) {
            measurer.font = `${px}px ${family}`;
            const t = measurer.measureText("x");
            m = t.fontBoundingBoxAscent !== undefined ? [t.fontBoundingBoxAscent, t.fontBoundingBoxDescent] : [Math.round(px * 0.9), Math.round(px * 0.25)];
            fontMetrics.set(k, m);
        }
        return m;
    }
    // The height of a line of the cells drawn with `css` (px): the rows Excel fits are no taller,
    // so the text does not make the row grow.
    function lineHeight(sheet, css) {
        const { family, pt } = fontOfCss(sheet, css);
        const [a, d] = metricsOf(family, (pt * 96) / 72);
        return a + d;
    }
    // The height Excel fits a row to for a cell with `css` (px): the font's ascent and descent at
    // its size in whole pixels, and 2 px (Calibri 11: 20, Arial 11: 19, Arial 10: 17). The
    // workbook's font: the sheet's default height.
    // (Kept by the CSS and the workbook's font: a sheet has few of them, hundreds of thousands
    // of cells.)
    const fitsOfCss = new Map();
    function fitOfCss(sheet, css) {
        const f = bookFont(sheet);
        const k = `${f.css}\u0001${f.size}\u0001${sheet.defaultHeight}\u0001${css || ""}`;
        let px = fitsOfCss.get(k);
        if (px === undefined) {
            const { family, pt } = fontOfCss(sheet, css);
            if (family === f.css && pt === f.size) px = sheet.defaultHeight;
            else {
                const [a, d] = metricsOf(family, Math.round((pt * 96) / 72));
                px = Math.min(545, a + d + 2);
            }
            fitsOfCss.set(k, px);
        }
        return px;
    }
    // The height Excel fits a row to for a cell with `css` whose text is in `runs` (its
    // characters' fonts, the tallest counts).
    function fitOfRuns(sheet, css, runs) {
        let px = fitOfCss(sheet, css);
        for (const r of runs || []) if (r.f && (r.f.name || r.f.size) && !r.f.va) px = Math.max(px, fitOfCss(sheet, withRunFont(css, r.f)));
        return px;
    }
    // The CSS of a cell with the font name and size of a run.
    const runFonts = new Map();
    function withRunFont(css, f) {
        const k = `${css || ""}\u0001${f.name || ""}\u0001${f.size || ""}`;
        let out = runFonts.get(k);
        if (out === undefined) runFonts.set(k, (out = runFontCss(css, f)));
        return out;
    }
    function runFontCss(css, f) {
        let out = css || "";
        const put = (prop, value) => (out = new RegExp(`${prop}:[^;]*;?`).test(out) ? out.replace(new RegExp(`${prop}:[^;]*;?`), `${prop}:${value};`) : `${out}${prop}:${value};`);
        if (f.name) put("font-family", fontFamily(f.name));
        if (f.size) put("font-size", `${f.size}pt`);
        return out;
    }
    // ---- text whose characters have formats of their own (rich text): its runs, [{ t, f }],
    // `f` the font of the run ({ name, size, b, i, u, s, color, va }; none: the cell's)

    // The CSS of a run (`deco`: the cell's text-decoration, for the runs of its font: a span
    // cannot take off what its cell draws).
    function runCss(f, deco) {
        if (!f) return deco ? `text-decoration:${deco};` : "";
        let css = "";
        if (f.name) css += `font-family:${fontFamily(f.name)};`;
        if (f.va) css += `vertical-align:${f.va === "subscript" ? "sub" : "super"};font-size:${f.size ? `${(f.size * 0.75).toFixed(2)}pt` : "75%"};`;
        else if (f.size) css += `font-size:${f.size}pt;`;
        css += `font-weight:${f.b ? "bold" : "normal"};font-style:${f.i ? "italic" : "normal"};`;
        const lines = [f.u ? "underline" : "", f.s ? "line-through" : ""].filter(Boolean).join(" ");
        css += `text-decoration:${lines || "none"};`;
        if (f.u && /double/i.test(f.u)) css += "text-decoration-style:double;";
        if (f.color) css += `color:${f.color};`;
        return css;
    }
    // Furigana shown over the text of a cell (ふりがなの表示, ROADMAP 81): `cell.ph`, { on, r,
    // k, al, f }, its readings `r` as [[start, end, reading]] in UTF-16 code units, `al` how they
    // are aligned (XlPhoneticAlignment: 0 標準, 1 左寄せ, 2 中央揃え, 3 均等割り付け), `f` their
    // font ({ name, size, b, i, u, color }, as a run's).
    const RUBY_ALIGN = ["start", "start", "center", "space-around"];
    const phoneticShown = (cell) => !!(cell && cell.ph && cell.ph.on);
    // The CSS of the furigana in the font `f` (none: 6 points to the 11 of the text).
    function phoneticCss(f) {
        if (!f) return "font-size:55%;";
        let css = `font-family:${fontFamily(f.name)};font-size:${f.size}pt;font-weight:${f.b ? "bold" : "normal"};font-style:${f.i ? "italic" : "normal"};`;
        if (f.u && f.u !== "none") css += `text-decoration:underline${/double/i.test(f.u) ? " double" : ""};`;
        if (f.color) css += `color:${f.color};`;
        return css;
    }
    // The text of a cell into `node`: its runs as spans (`td`: the cell, whose underline and
    // strikethrough then go to the runs of its font), its furigana shown over it (<ruby>), else
    // as it is.
    // (`flat`: on one line, as Excel shows the text of a cell that does not wrap it: its line
    // breaks left out.)
    function putText(node, text, cell, td, flat) {
        const own = cell && !formulas && !cell.hv && text === cell.t;
        const runs = own && cell.rt ? cell.rt : null;
        const ph = own && phoneticShown(cell) && cell.ph.r.length ? cell.ph : null;
        const line = (t) => (flat && typeof t === "string" ? t.replace(/\r\n|\r|\n/g, "") : t);
        if (!runs && !ph) {
            node.textContent = line(text);
            return node;
        }
        const deco = runs && td ? td.style.textDecoration || td.style.textDecorationLine : "";
        if (td && deco) td.style.textDecoration = "none";
        node.textContent = "";
        // The characters `from` to `to` into `into` (as the spans of their runs).
        const part = (into, from, to) => {
            if (from >= to) return;
            if (!runs) {
                into.appendChild(document.createTextNode(line(text.slice(from, to))));
                return;
            }
            let at = 0;
            for (const r of runs) {
                const [s, e] = [Math.max(from, at), Math.min(to, at + r.t.length)];
                if (s < e) into.appendChild(el("span", null, line(r.t.slice(s - at, e - at)))).style.cssText = runCss(r.f, deco && deco !== "none" ? deco : "");
                at += r.t.length;
            }
        };
        if (!ph) {
            part(node, 0, text.length);
            return node;
        }
        let at = 0;
        for (const [s, e, reading] of ph.r) {
            if (s < at || e > text.length || s >= e) continue;
            part(node, at, s);
            const ruby = node.appendChild(el("ruby"));
            ruby.style.rubyAlign = RUBY_ALIGN[ph.al] || "start";
            part(ruby, s, e);
            ruby.appendChild(el("rt", null, reading)).style.cssText = phoneticCss(ph.f);
            at = e;
        }
        part(node, at, text.length);
        return node;
    }
    // The lines wrapped text takes in a column `px` wide: those it is broken into, each as many
    // as it takes of the column less the cell's padding (measured in its font: a word is not
    // kept whole, so an estimate).
    function wrappedLines(sheet, css, text, px) {
        const { family, pt } = fontOfCss(sheet, css);
        measurer.font = `${(pt * 96) / 72}px ${family}`;
        const room = Math.max(1, px - 3);
        let n = 0;
        for (const line of String(text).split(/\r\n|\r|\n/)) n += Math.max(1, Math.ceil(measurer.measureText(line).width / room));
        return n;
    }
    // The height of the line of furigana over the text of a cell with `css` (px): in their font
    // `f` (the font of `phoneticPr`), else 6 points to the 11 of its text.
    function phoneticHeight(sheet, css, f) {
        if (f) {
            const [a, d] = metricsOf(fontFamily(f.name), Math.round((f.size * 96) / 72));
            return Math.round(a + d);
        }
        const { family, pt } = fontOfCss(sheet, css);
        const [a, d] = metricsOf(family, Math.round((pt * 6 * 96) / (11 * 72)));
        return Math.round(a + d);
    }
    // The height Excel fits a row to for a cell (`text` in its column `c`): its font's line (with
    // the line of its furigana when they are shown: `ph`, true or the cell's `ph`), as many times
    // as the lines it takes when it wraps its text.
    function fitOfCell(sheet, css, runs, text, c, ph) {
        const px = fitOfRuns(sheet, css, runs) + (ph && text ? phoneticHeight(sheet, css, ph.f) : 0);
        return text && /pre-wrap/.test(css || "") ? Math.min(545, px * wrappedLines(sheet, css, text, width(sheet, c))) : px;
    }
    // A row not given a height: as tall as the tallest font of its cells (merged cells left out,
    // as Excel), or the default height without cells.
    // Every cell of the merged ranges: Excel fits a row's height to none of them.
    function mergedCells(sheet) {
        const out = new Set();
        for (const [r1, c1, r2, c2] of sheet.merges) for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.add(r * KEY + c);
        return out;
    }
    function fitHeight(sheet, r) {
        if (!sheet.fits) {
            const fits = (sheet.fits = new Map());
            const merged = mergedCells(sheet);
            const take = (row, px) => fits.set(row, Math.max(fits.get(row) || 0, px));
            for (const cell of sheet.cells) if (!merged.has(cell.r * KEY + cell.c)) take(cell.r, fitOfCell(sheet, cell.s ? sheet.styles[cell.s] : "", cell.rt, cell.t, cell.c, phoneticShown(cell) && cell.ph));
            for (const [row, s] of Object.entries(sheet.rowStyles || {})) take(+row, fitOfRuns(sheet, sheet.styles[s]));
        }
        return sheet.fits.get(r) || sheet.defaultHeight;
    }
    // The heights the rows `rows` are fitted to, worked out again of their cells as they are now
    // (those `fitHeight` keeps, once it worked them out).
    function refitRows(sheet, rows) {
        const fits = sheet.fits;
        if (!fits) return;
        const merged = sheet.merges.length ? mergedCells(sheet) : null;
        const cells = sheet.cells;
        for (const r of rows) {
            let [lo, hi] = [0, cells.length];
            while (lo < hi) {
                const mid = (lo + hi) >> 1;
                if (cells[mid].r < r) lo = mid + 1;
                else hi = mid;
            }
            let fit = 0;
            for (let i = lo; i < cells.length && cells[i].r === r; i++) {
                const cell = cells[i];
                if (!merged || !merged.has(r * KEY + cell.c)) fit = Math.max(fit, fitOfCell(sheet, cell.s ? sheet.styles[cell.s] : "", cell.rt, cell.t, cell.c, phoneticShown(cell) && cell.ph));
            }
            const s = (sheet.rowStyles || {})[r];
            if (s !== undefined) fit = Math.max(fit, fitOfRuns(sheet, sheet.styles[s]));
            if (fit) fits.set(r, fit);
            else fits.delete(r);
        }
    }
    // The rows a change of the font of `areas` fits again: [[row, px]] of those it makes taller
    // or shorter. `font(css)` is the CSS of a cell after the change (`null`: as it is); `ph`
    // whether the furigana of its cells are shown after it (undefined: as they are; `{ f }`: as
    // they are, in the font `f`).
    function refit(sheet, areaList, font, ph) {
        if (!font) font = (css) => css;
        const custom = new Set(sheet.customRows || []);
        const cells = new Map();
        for (const cell of sheet.cells) {
            if (!cells.has(cell.r)) cells.set(cell.r, []);
            cells.get(cell.r).push(cell);
        }
        const merged = mergedCells(sheet);
        const last = Math.max(sheet.rows, view ? view.nrows : 0) - 1;
        const rows = new Set();
        for (const a of areaList) for (let r = a.r1; r <= Math.min(a.r2, last); r++) rows.add(r);
        const out = [];
        for (const r of rows) {
            const now = height(sheet, r);
            if (custom.has(r) || !(now > 0) || (r >= sheet.rows && sheet.moreHeights && sheet.moreHeights[r] !== undefined)) continue;
            const inside = (c) => areaList.some((a) => r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2);
            const rowCss = sheet.rowStyles && sheet.rowStyles[r] !== undefined ? sheet.styles[sheet.rowStyles[r]] : "";
            let px = 0;
            const had = new Set();
            for (const cell of cells.get(r) || []) {
                had.add(cell.c);
                if (merged.has(r * KEY + cell.c)) continue;
                const css = cell.s ? sheet.styles[cell.s] : "";
                px = Math.max(px, fitOfCell(sheet, inside(cell.c) ? font(css) : css, cell.rt, cell.t, cell.c, !inside(cell.c) || ph === undefined ? phoneticShown(cell) && cell.ph : typeof ph === "object" ? phoneticShown(cell) && ph : ph && cell.k === "string" && (cell.ph || true)));
            }
            // The empty cells changed: formatted now, they count.
            const empty = areaList.some((a) => r >= a.r1 && r <= a.r2 && a.c2 - a.c1 + 1 > [...had].filter((c) => c >= a.c1 && c <= a.c2).length);
            if (empty) px = Math.max(px, fitOfCss(sheet, font(rowCss)));
            else if (rowCss) px = Math.max(px, fitOfCss(sheet, rowCss));
            if (!px) px = sheet.defaultHeight;
            if (px !== now) out.push([r, px]);
        }
        return out;
    }

    // Numbers that do not fit their column, as Excel shows them: the General format with fewer
    // digits, the others (and General when nothing fits) as #### across the cell.
    const measurer = document.createElement("canvas").getContext("2d");
    const fonts = new Map(); // sheet and style -> the CSS font of its cells
    // The font of a computed style as the `font` shorthand (which reads "" from a cell:
    // `font-variant-emoji` is not one of the shorthand's values).
    function cssFont(style) {
        return `${style.fontStyle} ${style.fontWeight} ${style.fontSize} ${style.fontFamily}`;
    }
    function textWidth(td, cell, text) {
        const k = `${current.name}\u0000${cell.s || 0}`;
        let font = fonts.get(k);
        if (font === undefined) {
            font = cssFont(getComputedStyle(td));
            fonts.set(k, font);
        }
        measurer.font = font;
        return measurer.measureText(text).width;
    }
    // The room for text in the cell at column c (merged: to its last column): a column n
    // characters wide has n digits' room, the rest is the cell's padding.
    function roomOf(c, merged) {
        let px = 0;
        for (let x = c; x <= (merged ? merged[1] : c); x++) px += width(current, x);
        return px - 5;
    }
    // "Shrink to fit": a smaller font, until the text fits the cell.
    function shrinkToFit(td, cell, text, c, merged) {
        const w = textWidth(td, cell, text);
        const room = roomOf(c, merged);
        if (w > room && w > 0) td.style.fontSize = `${(parseFloat(getComputedStyle(td).fontSize) * room) / w}px`;
    }
    function fitNumber(td, cell, c, merged) {
        const room = roomOf(c, merged);
        const fits = (s) => textWidth(td, cell, s) <= room;
        if (fits(cell.t)) return;
        const shown = typeof cell.x === "number" && !cell.n ? generalFit(cell.x, fits) : null;
        if (shown !== null) {
            td.textContent = shown;
            return;
        }
        const n = Math.max(0, Math.floor(room / textWidth(td, cell, "#")));
        td.textContent = "#".repeat(n);
        td.style.textAlign = "left";
    }
    // What the General format shows of n where `fits` says what fits: fewer decimals, then
    // scientific notation, then 0 (as Excel narrows it); null when nothing fits. At most 11
    // characters besides the sign; under 1E-4 fixed notation only with all the digits.
    function generalFit(n, fits) {
        if (n === 0) return fits("0") ? "0" : null;
        const sign = n < 0 ? "-" : "";
        const a = Number(Math.abs(n).toPrecision(15));
        const trim = (s) => (s.includes(".") ? s.replace(/0+$/, "").replace(/\.$/, "") : s);
        const ok = (s) => s.length - sign.length <= 11 && fits(s);
        const [mant, ex] = a.toExponential(14).split("e");
        const e = Number(ex);
        if (e >= -4) {
            for (let d = Math.max(0, 10 - Math.max(e, 0)); d >= 0; d--) {
                const s = sign + trim(a.toFixed(d));
                if (/[1-9]/.test(s) && ok(s)) return s;
            }
        } else {
            const s = `${sign}0.${"0".repeat(-e - 1)}${mant.replace(".", "").replace(/0+$/, "")}`;
            if (ok(s)) return s;
        }
        for (let d = 5; d >= 0; d--) {
            const [m, x] = a.toExponential(d).split("e");
            const s = `${sign}${trim(m)}E${Number(x) < 0 ? "-" : "+"}${String(Math.abs(Number(x))).padStart(2, "0")}`;
            if (ok(s)) return s;
        }
        if (a < 1 && fits(`${sign}0`)) return `${sign}0`;
        return null;
    }

    function draw(sheet) {
        // What was being typed on the sheet shown before is dropped.
        entry = null;
        red.classList.remove("on");
        red.textContent = "";
        ed.value = "";
        bar.remove();
        if (sheet !== current) others = [];
        current = sheet;
        selected = null;
        activeTd = null;
        remember({ sheet: sheet.name });
        const grid = $("grid");
        grid.textContent = "";
        // (A sheet that is nothing but a canvas: the canvas fills the window, `placeCanvas`.)
        grid.classList.toggle("canvas-sheet", canvasSheet(sheet));
        // (From its first cell: the box typed into, left where the active cell was, would keep
        // the grid scrolled that far, and every row down to there would be drawn with its cells.)
        Object.assign(ed.style, { left: "0px", top: "0px" });
        grid.scrollLeft = grid.scrollTop = 0;
        $("name").value = "";
        fillNames(sheet);
        $("fx").textContent = "";
        $("note").hidden = !sheet.truncated;
        const all = data.excel ? "" : T("（--all ですべて表示します）", " (--all shows everything)");
        $("note").textContent = sheet.truncated ? T(`使用範囲 ${sheet.usedRange} のうち、${sheet.rows} 行 × ${sheet.cols} 列までを表示しています${all}`, `Showing up to ${sheet.rows} rows × ${sheet.cols} columns of the used range ${sheet.usedRange}${all}`) : "";
        if (sheet.pending) {
            // (Not read yet: the host reads it first, and posts it to be drawn.)
            $("note").hidden = false;
            $("note").textContent = T("シートを読み込んでいます…", "Loading the sheet…");
            vscode.postMessage({ type: "needSheet", name: sheet.name });
        }
        for (const b of $("tabs").children) b.classList.toggle("on", b.sheet === sheet);
        const cells = new Map();
        const filled = new Set();
        for (const c of sheet.cells) {
            cells.set(c.r * KEY + c.c, c);
            if (c.t !== undefined && c.t !== "") filled.add(c.r * KEY + c.c);
        }
        // Cells covered by a merged cell are not drawn; its first cell spans them.
        const span = new Map();
        const covered = new Set();
        // Every cell of a merged cell -> the merged cell.
        const owner = new Map();
        for (const m of sheet.merges) {
            const [r1, c1, r2, c2] = m;
            span.set(r1 * KEY + c1, [r2, c2]);
            for (let r = r1; r <= r2; r++)
                for (let c = c1; c <= c2; c++) {
                    owner.set(r * KEY + c, m);
                    if (r !== r1 || c !== c1) covered.add(r * KEY + c);
                }
        }
        const changed = new Map((changes[sheet.name] || []).map((x) => [x.a, x]));
        const headMarked = headMarks(sheet);
        const filter = sheet.filter ? sheet.filter.split(":").map(parse) : null;
        const notes = new Map((sheet.notes || []).map((n) => [n.r * KEY + n.c, n]));
        // スレッド形式のコメント (校閲 > 新しいコメント): a mark at the corner of the cell.
        const threads = new Map((sheet.threads || []).map((t) => [t.r * KEY + t.c, t]));
        const links = new Map((sheet.links || []).map((l) => [l.r * KEY + l.c, l]));
        // The buttons of the tables' headings (drawn; the grid filters only the sheet's filter).
        const tableButtons = new Map((sheet.tableFilters || []).map(([r, c, f]) => [r * KEY + c, f]));
        // The panes frozen: the rows above fr and the columns left of fc stay on the screen.
        const [fr, fc] = sheet.frozen || [0, 0];

        const wrap = el("div", "sheetwrap");
        const table = el("table");
        // The workbook's font, for the cells without one of their own.
        const lines = new Map();
        const lineOf = (css) => {
            if (!lines.has(css)) lines.set(css, lineHeight(sheet, css));
            return lines.get(css);
        };
        table.style.font = `${bookFont(sheet).size}pt ${bookFont(sheet).css}`;
        table.style.lineHeight = `${lineOf("")}px`;
        if (sheet.gridLines === false) table.classList.add("nogrid");
        // 表示 > 見出し off: no row and column headers, as Excel draws the sheet then.
        const noHeads = sheet.headings === false;
        if (noHeads) table.classList.add("noheads");
        const group = el("colgroup");
        const corner = group.appendChild(el("col"));
        table.appendChild(group);
        const head = table.appendChild(el("thead")).appendChild(el("tr"));
        head.appendChild(el("th", "corner"));
        const body = table.appendChild(el("tbody"));
        wrap.appendChild(table);
        // 改ページ プレビュー: the pages, over the cells and under the objects.
        const pages = wrap.appendChild(el("div", "pbpages"));
        const layer = wrap.appendChild(el("div", "objs"));
        const refs = wrap.appendChild(el("div", "refs"));
        const marks = wrap.appendChild(el("div", "refs"));
        // (The shade of the range: all of it but the active cell, which stays as it is, as Excel's.)
        const selshade = marks.appendChild(el("div", "selshade"));
        // (The border of the range a formula spilled into, while one of its cells is active.)
        const spillbox = marks.appendChild(el("div", "spillbox"));
        const selbox = marks.appendChild(el("div", "selbox"));
        const clipbox = marks.appendChild(el("div", "clipbox"));
        const fillbox = marks.appendChild(el("div", "fillbox"));
        const fillh = marks.appendChild(el("div", "fillhandle"));
        // The button of a list (an input rule) and its message, at the active cell.
        const dropbtn = marks.appendChild(el("div", "dropbtn"));
        dropbtn.appendChild(el("span", "chev"));
        const promptbox = marks.appendChild(el("div", "promptbox"));
        // The lines under the rows and right of the columns frozen.
        const frzh = marks.appendChild(el("div", "frzline h"));
        const frzv = marks.appendChild(el("div", "frzline v"));
        selshade.hidden = spillbox.hidden = selbox.hidden = clipbox.hidden = fillbox.hidden = fillh.hidden = dropbtn.hidden = promptbox.hidden = true;
        frzh.hidden = !fr;
        frzv.hidden = !fc;
        // (Under the marks: the border of the selection stays on the cell while what is typed runs over.)
        wrap.insertBefore(ed, refs);
        grid.appendChild(wrap);

        const v = (view = {
            sheet,
            wrap,
            table,
            body,
            cells,
            filled,
            owner,
            selbox,
            selshade,
            spillbox,
            clipbox,
            fillbox,
            fillh,
            dropbtn,
            promptbox,
            frzh,
            frzv,
            notes,
            fr,
            fc,
            filter, // the filter's corners: [[r, c], [r, c]]
            hl: [], // the headers of the selection

            layer,
            pages,
            cols: [], // the visible columns drawn, in order
            rows: [], // the visible rows drawn: [row, tr]
            trs: new Map(), // row -> tr
            ths: new Map(), // column -> its header
            ncols: 0, // columns drawn (visible or not)
            nrows: 0,
            width: 0, // of the cells (without the row headers)
            refs, // the boxes of the references of the selected formula
            head: 28, // the width of the row headers
            // Where the frozen rows start (px from the table's top, under the column headers),
            // and the frozen columns (px from the row headers).
            tops: [],
            lefts: [],
            byAddress: new Map(),
            // Right gridlines hidden under text that runs over empty cells: key -> true.
            noRight: new Set(),
            pats: new Set(), // the cells of pattern fills (td.pat)
            wraps: new Set(), // the boxes of wrapped text (placeWraps)
        });
        // (Again when the cells move: a row or a column of another size, shown or hidden.)
        if (typeof ResizeObserver === "function")
            new ResizeObserver(() => {
                alignPatterns(v);
                placeWraps(v);
                placePages(v);
                placeOutline(v);
            }).observe(table);

        function makeCell(tr, r, c, i) {
            const key = r * KEY + c;
            if (covered.has(key)) return;
            const cell = cells.get(key);
            const td = tr.appendChild(el("td"));
            td.cell = cell;
            td.r = r;
            td.c = c;
            if (v.pbAreas && outsidePages(v, r, c)) td.classList.add("pbout");
            if (r < fr || c < fc) {
                td.classList.add("frz");
                if (r < fr) td.classList.add("fzr");
                if (c < fc) td.classList.add("fzc");
            }
            if (notes.has(key)) {
                td.classList.add("hasnote");
                td.note = notes.get(key);
            }
            if (threads.has(key)) {
                td.classList.add("hasthread");
                td.thread = threads.get(key);
            }
            td.link = links.get(key) || formulaLink(cell);
            if (td.link) td.classList.add("haslink");
            if (cell) {
                if (cell.s) td.style.cssText = sheet.styles[cell.s];
                // The formula view: formulas (left, as text) and the values as they are typed.
                const shown = formulas ? cell.f || cell.v || cell.t : cell.hv ? "" : cell.t;
                if (formulas && cell.f) {
                    td.style.textAlign = "left";
                    td.classList.add("fml");
                }
                if (shown !== undefined) {
                    // Text runs over the empty cells to its right (right-aligned text, to its
                    // left), as in Excel: a cell with a format but no value does not stop it.
                    const next = v.cols[i + 1] !== undefined ? v.cols[i + 1] : c + 1;
                    const prev = i > 0 ? v.cols[i - 1] : c - 1;
                    const filled = (k) => {
                        const x = cells.get(k);
                        return !!x && x.t !== undefined && x.t !== "";
                    };
                    const text = cell.k === "string" || (formulas && cell.f);
                    // (A heading of the filter keeps its text by its button.)
                    const head = (filter && filter[0] && filter[1] && r === filter[0][0] && c >= filter[0][1] && c <= filter[1][1]) || tableButtons.has(key);
                    const plain = text && !head && !/pre-wrap|--shrink|--rot/.test(td.style.cssText) && !span.has(key);
                    if (plain && (!/text-align/.test(td.style.cssText) || (formulas && cell.f)) && !filled(r * KEY + next)) {
                        td.classList.add("ov");
                        td.appendChild(el("div", "ovt")).appendChild(putText(el("span"), shown, cell, td, true));
                    } else if (plain && !formulas && /text-align:\s*right/.test(td.style.cssText) && prev >= 0 && !filled(r * KEY + prev)) {
                        td.classList.add("ov", "ovl");
                        td.appendChild(el("div", "ovt")).appendChild(putText(el("span"), shown, cell, td, true));
                    } else if (/pre-wrap/.test(td.style.cssText)) {
                        // Wrapped text is cut at the row's height (a table row would grow to it),
                        // from its first line, as Excel draws it.
                        let h = 0;
                        for (let x = r; x <= (span.has(key) ? span.get(key)[0] : r); x++) h += height(sheet, x);
                        const box = td.appendChild(putText(el("div", "wr"), shown, cell, td));
                        box.style.maxHeight = `${Math.max(0, h - 1)}px`;
                        v.wraps.add(box);
                        placeWraps(v);
                    } else {
                        putText(td, shown, cell, td, true);
                        const rot = td.style.getPropertyValue("--rot");
                        if (rot) {
                            td.textContent = "";
                            td.appendChild(putText(el("span", "rot"), shown, cell, td)).style.transform = `rotate(${-Number(rot)}deg)`;
                        } else if (td.style.getPropertyValue("--shrink")) {
                            shrinkToFit(td, cell, shown, c, span.get(key));
                        } else if (!formulas && (cell.k === "number" || cell.k === "date")) {
                            fitNumber(td, cell, c, span.get(key));
                        }
                    }
                }
                if (cell.bar && !formulas) {
                    // A data bar under the value, 2px in from the cell's edges.
                    td.classList.add("cfb");
                    const bar = td.appendChild(el("div", "cfbar"));
                    bar.style.left = `calc(2px + (100% - 4px) * ${cell.bar.x})`;
                    bar.style.width = `calc((100% - 4px) * ${cell.bar.w})`;
                    bar.style.background = cell.bar.bg;
                    if (cell.bar.bd) bar.style.border = `1px solid ${cell.bar.bd}`;
                    if (typeof cell.bar.axis === "number") {
                        const axis = td.appendChild(el("div", "cfaxis"));
                        axis.style.left = `calc(2px + (100% - 4px) * ${cell.bar.axis})`;
                        if (cell.bar.ac) axis.style.borderLeftColor = cell.bar.ac;
                    }
                }
                if (td.link) td.title = T(`${td.link.tip || td.link.url || td.link.to} - クリックするとリンク先に移動します。\nクリックしたままにすると、セルを選択します。`, `${td.link.tip || td.link.url || td.link.to} - Click once to follow. Click and hold to select this cell.`);
                if (cell.ic && !formulas && sheet.icons && sheet.icons[cell.ic]) {
                    // An icon of an icon set, at the left of the cell, as high as the text.
                    td.classList.add("cfi");
                    const icon = td.appendChild(el("span", "cficon"));
                    const valign = td.style.verticalAlign;
                    if (valign === "middle" || valign === "top") icon.classList.add(valign === "top" ? "top" : "mid");
                    icon.innerHTML = sheet.icons[cell.ic];
                }
                if (cell.f && !formulas && !td.title) td.title = cell.f;
            }
            // Empty cells have their row's or column's format; the lines of text are no taller
            // than the font (not as tall as the browser's "normal") nor than the row.
            const css = cell ? (cell.s && sheet.styles[cell.s]) || "" : cssOf(sheet, r, c, null);
            if (!cell && css) td.style.cssText = css;
            // (Shaded by "ロックされたセルを表示" unless unlocked.)
            if (/--unlocked:1/.test(css)) td.classList.add("unlk");
            // A pattern fill, drawn over the gridlines above and left of it (see view.css), its
            // tiles from the table's corner.
            if (/--fill:/.test(css)) {
                td.classList.add("pat");
                v.pats.add(td);
                alignPatterns(v);
            }
            const merged = span.get(key);
            let line = lineOf(css);
            if (!(merged && merged[0] > r)) line = Math.max(0, Math.min(line, height(sheet, r) - 1));
            if (line !== lineOf("")) td.style.lineHeight = `${line}px`;
            if (v.noRight.has(key)) td.classList.add("nogr");
            if (merged) {
                td.rowSpan = merged[0] - r + 1;
                td.colSpan = v.cols.filter((x) => x >= c && x <= merged[1]).length || 1;
            }
            const a = address(r, c);
            const was = changed.get(a);
            if (was) {
                td.classList.add("chg");
                td.title = was.from ? T(`変更前（${was.from}）: ${was.before}`, `Before (${was.from}): ${was.before}`) : T(`変更前: ${was.before}`, `Before: ${was.before}`);
            }
            if (filter && filter[0] && filter[1] && r === filter[0][0] && c >= filter[0][1] && c <= filter[1][1]) {
                td.classList.add("filter");
                if ((sheet.filterColumns || {})[c - filter[0][1]]) td.classList.add("filtered");
            } else if (tableButtons.has(key)) {
                td.classList.add("tfilter");
                if (tableButtons.get(key)) td.classList.add("filtered");
            }
            if (td.note) td.appendChild(el("span", "notemark"));
            if (td.thread) td.appendChild(el("span", `threadmark${td.thread.resolved ? " done" : ""}`));
            // Excel's error check: a formula giving an error value is marked at its corner.
            if (cell && cell.f && cell.k === "error" && !formulas) {
                td.classList.add("haserr");
                td.appendChild(el("span", "errmark"));
            }
            if (r < fr || c < fc) pinCell(td);
            paintBorders(td);
            if (cell || was || merged || td.note || td.thread) v.byAddress.set(a, td);
        }

        // The borders are drawn by the cells as images over their gridlines, as Excel draws them
        // on the gridlines: a cell draws the line on its right and bottom edges (its own border
        // there, or the left or top one of the cell next to it), on its last pixels, where its
        // gridlines are; a thick or double line also takes the first pixels of the cell after
        // (a cell draws that part of the lines on its left and top edges); the whole of the
        // left and top lines only at a printed page's edges (at the sheet's, Excel draws them
        // under the headers).
        // (The borders of a table whose borders collapse would be drawn a pixel off the
        // gridlines, the gridline left beside them, and over the text that runs over a cell.)
        // Two borders on one edge: the one of the stronger kind (RANK), else the one of the cell
        // right or below, as Excel shows them.
        const scratch = document.createElement("div");
        const sidesCache = new Map();
        const RANK = { hair: 0, dashDotDot: 1, dashDot: 2, dotted: 3, dashed: 4, thin: 5, mediumDashDotDot: 6, slantDashDot: 7, mediumDashDot: 8, mediumDashed: 9, medium: 10, thick: 11, double: 12 };
        // The dashes of the kinds of lines that have them: pixels drawn, left out, drawn...
        // A length of a line, in the screen's pixels at any zoom (1/z of the sheet's: --pz, setZoom).
        const lp = (n) => (n ? `calc(${n}px * var(--pz, 1))` : "0px");
        const DASHES = { hair: [1, 1], dotted: [2, 2], dashed: [3, 1], dashDot: [9, 3, 3, 3], dashDotDot: [9, 3, 3, 3, 3, 3], mediumDashed: [9, 3], mediumDashDot: [9, 3, 3, 3], mediumDashDotDot: [9, 3, 3, 3, 3, 3], slantDashDot: [11, 1, 5, 1] };
        // (CSS without Excel's kind: from its width and style.)
        const kindOfCss = (style, width) => (style === "double" ? "double" : style === "dotted" ? "hair" : style === "dashed" ? (width > 1 ? "mediumDashed" : "dashed") : width >= 3 ? "thick" : width >= 2 ? "medium" : "thin");
        function sideOf(style, side) {
            const css = style[`border${side}Style`];
            if (!css || css === "none" || css === "hidden") return null;
            const kind = style.getPropertyValue(`--xl-${side.toLowerCase()}`).trim();
            return { kind: kind in RANK ? kind : kindOfCss(css, parseFloat(style[`border${side}Width`]) || 1), color: style[`border${side}Color`] || "#000" };
        }
        // The four sides of a cell's CSS.
        function sidesOf(css) {
            let sides = sidesCache.get(css);
            if (!sides) {
                scratch.style.cssText = css;
                sides = {};
                for (const side of ["Top", "Right", "Bottom", "Left"]) sides[side] = sideOf(scratch.style, side);
                sidesCache.set(css, sides);
            }
            return sides;
        }
        const sideAt = (r, c, side) => (r === undefined || c === undefined ? null : sidesOf(cssOf(sheet, r, c, cells.get(r * KEY + c)))[side]);
        // The rows and columns shown next to one (hidden ones are skipped).
        const nextCol = (c, step = 1) => {
            for (let n = c + step; n >= 0 && n < sheet.maxCols && Math.abs(n - c) < 256; n += step) if (width(sheet, n) > 0) return n;
        };
        const nextRow = (r, step = 1) => {
            for (let n = r + step; n >= 0 && n < sheet.maxRows && Math.abs(n - r) < 1024; n += step) if (height(sheet, n) > 0) return n;
        };
        const pick = (mine, next) => (!next ? mine : !mine ? next : RANK[mine.kind] > RANK[next.kind] ? mine : next);
        // The pixels of a line: the cell's last ones, on the gridline (offset 0) and before it,
        // and those it takes of the cell after.
        const WIDE = new Set(["medium", "mediumDashed", "mediumDashDot", "mediumDashDotDot", "slantDashDot", "thick", "double"]);
        const before = (b) => (WIDE.has(b.kind) ? 2 : 1);
        const spills = (b) => b && (b.kind === "thick" || b.kind === "double");
        // The line on each edge of a cell (merged: of its cells at the edge, from its first row
        // and column). `ends`: the whole of the lines on its left and top edges (a printed page's).
        function edgesOf(td, ends) {
            const [r, c] = [td.r, td.c];
            const [r2, c2] = span.get(r * KEY + c) || [r, c];
            const below = nextRow(r2);
            const right = nextCol(c2);
            const above = nextRow(r, -1);
            const left = nextCol(c, -1);
            return {
                Right: v.noRight.has(r * KEY + c) || (c2 !== c && v.noRight.has(r * KEY + c2)) ? null : pick(sideAt(r, c2, "Right"), sideAt(r, right, "Left")),
                Bottom: pick(sideAt(r2, c, "Bottom"), sideAt(below, c, "Top")),
                // (Those the cells before draw, for the fills that would cover them.)
                Left: v.noRight.has(r * KEY + left) ? null : pick(sideAt(r, left, "Right"), sideAt(r, c, "Left")),
                Top: pick(sideAt(above, c, "Bottom"), sideAt(r, c, "Top")),
                ends: ends || { left: false, top: false },
            };
        }
        // A line as layers of a background: [image, position, size] (the image a gradient, dashes
        // a repeating one). `at`: its pixels from the edge (0: the gridline, the last pixel).
        function lineLayers(b, side, at = 0, n = null) {
            const vertical = side === "Right" || side === "Left";
            const edge = side.toLowerCase();
            const w = n || (b.kind === "double" ? 1 : before(b));
            const dashes = DASHES[b.kind];
            let image = `linear-gradient(${b.color}, ${b.color})`;
            if (dashes) {
                let stops = [];
                let x = 0;
                dashes.forEach((len, i) => {
                    stops.push(`${i % 2 ? "transparent" : b.color} ${lp(x)} ${lp(x + len)}`);
                    x += len;
                });
                image = `repeating-linear-gradient(${vertical ? "to bottom" : "to right"}, ${stops.join(", ")})`;
            }
            const pos = vertical ? `${edge} ${lp(at)} top 0px` : `left 0px ${edge} ${lp(at)}`;
            const size = vertical ? `${lp(w)} 100%` : `100% ${lp(w)}`;
            return [[image, pos, size]];
        }
        // The lines a cell draws on its right or bottom edge: on its last pixels (a double line:
        // its first line before the gridline, which is left as the cell's background).
        function edgeLayers(td, b, side) {
            if (b.kind !== "double") return lineLayers(b, side);
            const vertical = side === "Right";
            const gap = td.style.backgroundColor && td.style.backgroundColor !== "initial" && td.style.backgroundColor !== "transparent" ? td.style.backgroundColor : "#fff";
            const solid = (c) => `linear-gradient(${c}, ${c})`;
            return [
                [solid(b.color), vertical ? `right ${lp(1)} top 0px` : `left 0px bottom ${lp(1)}`, vertical ? `${lp(1)} 100%` : `100% ${lp(1)}`],
                [solid(gap), vertical ? "right 0px top 0px" : "left 0px bottom 0px", vertical ? `${lp(1)} 100%` : `100% ${lp(1)}`],
            ];
        }
        // The corner at the end of a cell's last pixels, where the line on the right edge of the
        // cell below meets the one on the bottom edge of the cell on its right (the top left
        // corner of a box): neither is this cell's, and without it they would not join. (Excel
        // starts a line a pixel before its cell, on the gridline there: one of them alone also
        // takes the corner.)
        function cornerLayers(td, e) {
            const [r, c] = [td.r, td.c];
            const [r2, c2] = span.get(r * KEY + c) || [r, c];
            const below = nextRow(r2);
            const right = nextCol(c2);
            // (A cell inside a merged one: at most one of the two lines goes along it.)
            if (below === undefined || right === undefined || covered.has(below * KEY + right)) return [];
            const down = v.noRight.has(below * KEY + c2) ? null : pick(sideAt(below, c2, "Right"), sideAt(below, right, "Left"));
            const across = pick(sideAt(r2, right, "Bottom"), sideAt(below, right, "Top"));
            if (!down && !across) return [];
            const [w, h] = [down ? before(down) : 1, across ? before(across) : 1];
            // (Its own lines, as wide, go through the corner.)
            if ((e.Right && before(e.Right) >= w && e.Right.kind !== "double") || (e.Bottom && before(e.Bottom) >= h && e.Bottom.kind !== "double")) return [];
            const image = (b) => `linear-gradient(${b.color}, ${b.color})`;
            if (!down) return across.kind === "double" ? [[image(across), `right 0px bottom ${lp(1)}`, `${lp(1)} ${lp(1)}`]] : [[image(across), "right 0px bottom 0px", `${lp(1)} ${lp(h)}`]];
            if (!across) return down.kind === "double" ? [[image(down), `right ${lp(1)} bottom 0px`, `${lp(1)} ${lp(1)}`]] : [[image(down), "right 0px bottom 0px", `${lp(w)} ${lp(1)}`]];
            // (Double lines: their first lines meet in it, the gap left at the gridlines.)
            if (down.kind === "double" || across.kind === "double") {
                const layers = [];
                if (across.kind === "double") layers.push([image(across), `right 0px bottom ${lp(1)}`, `${lp(down.kind === "double" ? 2 : w)} ${lp(1)}`]);
                if (down.kind === "double") layers.push([image(down), `right ${lp(1)} bottom 0px`, `${lp(1)} ${lp(across.kind === "double" ? 2 : h)}`]);
                if (across.kind !== "double") layers.push([image(across), "right 0px bottom 0px", `${lp(2)} ${lp(h)}`]);
                if (down.kind !== "double") layers.push([image(down), "right 0px bottom 0px", `${lp(w)} ${lp(2)}`]);
                return layers;
            }
            return [[image(across), "right 0px bottom 0px", `${lp(w)} ${lp(h)}`]];
        }
        // Draws a cell's borders (again: when the text that runs over it hides its right edge).
        // `ends`: { left, top }, the edges to draw the whole lines of on its first pixels (a
        // printed page's edges).
        function paintBorders(td, ends) {
            const own = td.style;
            const e = edgesOf(td, ends);
            const layers = [];
            if (e.Right) layers.push(...edgeLayers(td, e.Right, "Right"));
            if (e.Bottom) layers.push(...edgeLayers(td, e.Bottom, "Bottom"));
            layers.push(...cornerLayers(td, e));
            if (e.ends.left && e.Left) layers.push(...lineLayers(e.Left, "Left", 0, e.Left.kind === "double" ? 3 : null));
            else if (spills(e.Left)) layers.push(...lineLayers(e.Left, "Left", 0, 1));
            if (e.ends.top && e.Top) layers.push(...lineLayers(e.Top, "Top", 0, e.Top.kind === "double" ? 3 : null));
            else if (spills(e.Top)) layers.push(...lineLayers(e.Top, "Top", 0, 1));
            own.borderStyle = "hidden";
            if (layers.length) {
                own.setProperty("--bdi", layers.map((l) => l[0]).join(", "));
                own.setProperty("--bdp", layers.map((l) => l[1]).join(", "));
                own.setProperty("--bds", layers.map((l) => l[2]).join(", "));
            } else for (const p of ["--bdi", "--bdp", "--bds"]) own.removeProperty(p);
            // A cell with a background of its own (a fill, which hides the gridlines; diagonal
            // lines): the borders over it.
            if (td.ownImage === undefined) {
                const image = own.backgroundImage;
                td.ownImage = image && image !== "initial" && image !== "none" ? [image, own.backgroundPosition && own.backgroundPosition !== "initial" ? own.backgroundPosition : "0 0", own.backgroundSize && own.backgroundSize !== "initial" ? own.backgroundSize : "auto"] : image ? [] : null;
            }
            if (td.ownImage) {
                const all = [...layers, ...(td.ownImage.length ? [td.ownImage] : [])];
                own.backgroundImage = all.map((l) => l[0]).join(", ") || "none";
                own.backgroundPosition = all.map((l) => l[1]).join(", ") || "0 0";
                own.backgroundSize = all.map((l) => l[2]).join(", ") || "auto";
                own.backgroundRepeat = "no-repeat";
            }
            // A fill drawn over the gridlines left and above it leaves the lines there (the
            // cells before drew them).
            td.classList.toggle("bl", !!e.Left);
            td.classList.toggle("bt", !!e.Top);
            if (td.spill === undefined) td.spill = /box-shadow:\s*-1px 0/.test(own.cssText) ? own.backgroundColor : null;
            if (td.spill) {
                const c = td.spill;
                const shadows = [!e.Left && `${lp(-1)} 0 ${c}`, !e.Top && `0 ${lp(-1)} ${c}`, !e.Left && !e.Top && `${lp(-1)} ${lp(-1)} ${c}`].filter(Boolean);
                own.boxShadow = shadows.join(", ") || "none";
            }
        }
        v.paintBorders = paintBorders;

        // A cell of the panes frozen: where it stays (known once the cells before it are drawn).
        function pinCell(td) {
            if (td.r < fr) td.style.top = `${v.tops[td.r] || 0}px`;
            if (td.c < fc) td.style.left = `${(v.lefts[td.c] || 0) + v.head}px`;
        }

        // ---- a large sheet: the rows far from the window without their cells (`dry`), drawn
        // with them again as they come near it (`v.wet`), so that the grid stays as light as what
        // is seen whatever was scrolled through. By blocks of DRY rows; never the blocks a merged
        // cell reaches into from another one, nor those of the frozen rows.
        const keepWet = new Set();
        for (const m of sheet.merges) {
            const [b1, b2] = [Math.floor(m[0] / DRY), Math.floor(m[2] / DRY)];
            if (b1 !== b2) for (let b = b1; b <= b2; b++) keepWet.add(b);
        }
        for (let b = 0; b * DRY < fr; b++) keepWet.add(b);
        v.ys = []; // the top of each row from the first's (as far as drawn)
        v.tall = 0; // of the rows drawn
        v.wets = new Set(); // the blocks with rows drawn with their cells
        // A block whose rows are all without their cells is laid out as one row (`v.flat`: by
        // block, its first row drawn, made as tall as all of them): what the browser lays out of
        // the table when a cell changes is then what is near the window, however far the sheet
        // was scrolled (a row each, typing into a cell 10,000 rows down took four times as long
        // as into one at the top). Its other rows are not made at all (`v.lazy`: their numbers;
        // made when the block is drawn with its cells, `bring`; and no longer made when it is
        // drawn without them again, `flatten`): a jump 15,000 rows down makes the rows near the
        // window and one for each block before them, not 15,000, and the grid has no more rows
        // than that however far it was scrolled. Where such a row is is worked out from its
        // block's first row and the heights of the rows (`rowTop`).
        v.flat = new Map(); // block → { head: its first row drawn, r: that row's, tall }
        v.lazy = new Map(); // block → the rows of it not made (shown rows, in order)
        // The rows a hidden row follows, not made: marked (`gap`) once they are.
        const gapAfter = new Set();
        let lastShown = -1;
        // The block the last row was added to, and whether all its rows so far are without their
        // cells: those after its first are then not made until the block is laid out as one row
        // (`flatten`), or one of its rows is added with its cells (`bring`).
        const adding = { b: -1, dry: false };
        // The row r (h px tall) as the grid draws it, without its cells.
        function makeRow(r, h) {
            const tr = el("tr");
            tr.style.height = `${h}px`;
            tr.tall = h;
            const th = tr.appendChild(el("th", null, String(r + 1)));
            th.r = r;
            markHead(th, headMarked.rows.get(r));
            if (r < fr) {
                th.classList.add("fzr");
                th.style.top = `${v.tops[r] || 0}px`;
            }
            if (gapAfter.has(r)) tr.classList.add("gap");
            return tr;
        }
        // Where the row r is in `v.rows` (or would be).
        function rowIndex(r) {
            let [lo, hi] = [0, v.rows.length];
            while (lo < hi) {
                const mid = (lo + hi) >> 1;
                if (v.rows[mid][0] < r) lo = mid + 1;
                else hi = mid;
            }
            return lo;
        }
        // The rows of the block b not made, made (without their cells) after the row before them.
        function bring(b) {
            const list = v.lazy.get(b);
            if (!list) return;
            v.lazy.delete(b);
            const at = rowIndex(list[0]);
            const made = list.map((r) => {
                const tr = makeRow(r, height(sheet, r));
                tr.dry = true;
                v.trs.set(r, tr);
                return [r, tr];
            });
            v.rows[at - 1][1].after(...made.map(([, tr]) => tr));
            v.rows.splice(at, 0, ...made);
            // (The headers of the selection: marked as those made before.)
            if (sel && !selected && v.hl) {
                const all = allAreas();
                for (const [r, tr] of made)
                    if (all.some((a) => r >= a.r1 && r <= a.r2)) {
                        tr.firstChild.classList.add("hs");
                        v.hl.push(tr.firstChild);
                    }
            }
        }
        function flatten(b) {
            if (v.flat.has(b) || keepWet.has(b)) return;
            const rows = [];
            for (let r = b * DRY; r < (b + 1) * DRY && r < v.nrows; r++) {
                const tr = v.trs.get(r);
                if (!tr) continue;
                if (!tr.dry) return;
                rows.push([r, tr]);
            }
            const lazy = v.lazy.get(b) || [];
            if (!rows.length || rows.length + lazy.length < 2) return;
            const f = { head: rows[0][1], r: rows[0][0], tall: 0 };
            for (const [, tr] of rows) f.tall += tr.tall;
            for (const r of lazy) f.tall += height(sheet, r);
            // (Its other rows no longer made.)
            if (rows.length > 1) {
                const gone = rows.slice(1);
                for (const [r, tr] of gone) {
                    tr.remove();
                    v.trs.delete(r);
                }
                v.rows.splice(rowIndex(gone[0][0]), gone.length);
                v.lazy.set(b, gone.map(([r]) => r).concat(lazy).sort((x, y) => x - y));
            }
            f.head.style.height = `${f.tall}px`;
            f.head.classList.add("flat");
            v.flat.set(b, f);
        }
        // The rows shown as far as the grid goes (made or not), in order.
        let shownRows = { n: -1, list: [] };
        v.rowNumbers = () => {
            if (shownRows.n !== v.nrows) {
                const list = [];
                for (let r = 0; r < v.nrows; r++) if (height(sheet, r) > 0) list.push(r);
                shownRows = { n: v.nrows, list };
            }
            return shownRows.list;
        };
        // Whether the row r is shown as far as the grid goes (made or not).
        v.hasRow = (r) => v.trs.has(r) || (r >= 0 && r < v.nrows && (v.lazy.get(Math.floor(r / DRY)) || []).includes(r));
        function unflatten(b) {
            const f = v.flat.get(b);
            if (!f) return;
            v.flat.delete(b);
            bring(b);
            f.head.style.height = `${f.head.tall}px`;
            f.head.classList.remove("flat");
        }

        // The rows r1..r2 drawn with their cells (those drawn without them).
        function wet(r1, r2) {
            for (let b = Math.floor(Math.max(0, r1) / DRY); b <= Math.floor(r2 / DRY); b++) unflatten(b);
            if (adding.dry && !v.flat.has(adding.b)) v.rowsAdded();
            let lo = -1;
            for (let r = Math.max(0, r1); r <= r2 && r < v.nrows; r++) {
                const tr = v.trs.get(r);
                if (!tr || !tr.dry) continue;
                tr.dry = false;
                v.cols.forEach((c, i) => makeCell(tr, r, c, i));
                v.wets.add(Math.floor(r / DRY));
                if (lo < 0) lo = r;
            }
            if (lo >= 0 && v.drawn) overflow(v, lo, r2);
        }
        // The block b's rows without their cells.
        function dry(b) {
            for (let r = b * DRY; r < (b + 1) * DRY && r < v.nrows; r++) {
                const tr = v.trs.get(r);
                if (!tr || tr.dry) continue;
                while (tr.lastChild && tr.lastChild !== tr.firstChild) {
                    const td = tr.lastChild;
                    v.byAddress.delete(address(td.r, td.c));
                    v.pats.delete(td);
                    td.remove();
                }
                tr.dry = true;
            }
            v.wets.delete(b);
            flatten(b);
        }
        // The rows `list` drawn again with their cells as they are now (`patchSheets`: the cells
        // of `v.cells` that changed, on a sheet whose rows and columns are where they were).
        v.redraw = (list) => {
            let [lo, hi] = [Infinity, -1];
            for (const r of list) {
                const tr = v.trs.get(r);
                if (!tr || tr.dry) continue;
                while (tr.lastChild && tr.lastChild !== tr.firstChild) {
                    const td = tr.lastChild;
                    v.byAddress.delete(address(td.r, td.c));
                    v.pats.delete(td);
                    td.remove();
                }
                // (The gridlines under the text that ran over its empty cells: found again.)
                for (const c of v.cols) v.noRight.delete(r * KEY + c);
                v.cols.forEach((c, i) => makeCell(tr, r, c, i));
                [lo, hi] = [Math.min(lo, r), Math.max(hi, r)];
            }
            if (hi >= 0 && v.drawn) overflow(v, lo, hi);
        };
        // The rows added (`addRow`, some without their cells) are all there: the last block's
        // kept out of the table are in it, unless it is laid out as one row.
        v.rowsAdded = () => {
            if (adding.dry && !v.flat.has(adding.b)) bring(adding.b);
            adding.dry = false;
        };
        // The row r drawn with its cells.
        v.wetRow = (r) => wet(r, r);
        v.wetRows = wet;
        // The blocks near the window drawn with their cells (`by`: those as far as that from it,
        // in px; a window and AHEAD past it by default), those far from it without.
        v.hydrate = function hydrate(by) {
            if (v.nrows <= DRY * 8) return;
            const z = v.zoom || 1;
            const [top, bottom] = [grid.scrollTop / z, (grid.scrollTop + grid.clientHeight) / z];
            const screen = grid.clientHeight / z;
            const near = (b, by) => {
                const e = (b + 1) * DRY;
                return (e < v.nrows ? v.ys[e] : v.tall) >= top - by && v.ys[b * DRY] <= bottom + by;
            };
            // (The rows there, not whole blocks: a jump draws the cells of the rows it shows and
            // of a few more, not of the blocks they are in.)
            const reach = by === undefined ? screen + AHEAD : by;
            const rowAt = (y) => {
                let [lo, hi] = [0, v.nrows - 1];
                while (lo < hi) {
                    const mid = (lo + hi + 1) >> 1;
                    if (v.ys[mid] <= y) lo = mid;
                    else hi = mid - 1;
                }
                return lo;
            };
            wet(rowAt(top - reach), rowAt(bottom + reach));
            // (Not the active cell's, nor the one typed into.)
            const pinned = new Set();
            if (sel) pinned.add(Math.floor((sel.ar !== undefined ? sel.ar : sel.nr) / DRY));
            if (activeTd) pinned.add(Math.floor(activeTd.r / DRY));
            for (const b of [...v.wets]) if (!keepWet.has(b) && !pinned.has(b) && !near(b, 4 * screen + AHEAD)) dry(b);
        };
        // As the grid is scrolled (or a cell far from where it was is shown): the rows in the
        // window (and a little past it) drawn with their cells now, those further ahead once the
        // scrolling stopped. A jump draws the cells it shows, not three windows of them: what
        // is drawn ahead of the window is drawn after the cells shown are on the screen.
        let soon = 0;
        v.hydrateNear = () => {
            v.hydrate(AHEAD / 2);
            clearTimeout(soon);
            soon = setTimeout(() => {
                if (view === v) requestAnimationFrame(() => view === v && v.hydrate());
            }, 120);
        };

        // `dry`: without its cells (a row far from the window).
        function addRow(r, dry = false) {
            // (The block before, when all its rows were added without their cells.)
            if (r > 0 && r % DRY === 0) flatten(r / DRY - 1);
            v.nrows = r + 1;
            v.ys[r] = v.tall;
            const h = height(sheet, r);
            if (!(h > 0)) {
                // A hidden row: the row before it is marked (once made).
                if (lastShown >= 0) {
                    const last = v.trs.get(lastShown);
                    if (last) last.classList.add("gap");
                    gapAfter.add(lastShown);
                }
                return;
            }
            v.tall += h;
            lastShown = r;
            const b = Math.floor(r / DRY);
            const first = adding.b !== b;
            let tr;
            if (dry && !keepWet.has(b)) {
                if (first) Object.assign(adding, { b, dry: true });
                // (After the first of a block whose rows are all without their cells: not made.)
                else if (adding.dry && !v.flat.has(b)) {
                    if (!v.lazy.has(b)) v.lazy.set(b, []);
                    v.lazy.get(b).push(r);
                    return;
                }
                tr = makeRow(r, h);
                tr.dry = true;
                body.appendChild(tr);
            } else {
                if (!first && adding.dry) bring(b);
                unflatten(b);
                Object.assign(adding, { b, dry: false });
                tr = makeRow(r, h);
                body.appendChild(tr);
                v.cols.forEach((c, i) => makeCell(tr, r, c, i));
                v.wets.add(b);
            }
            v.rows.push([r, tr]);
            v.trs.set(r, tr);
        }

        function addCol(c) {
            v.ncols = c + 1;
            const w = width(sheet, c);
            if (!(w > 0)) {
                const last = head.lastChild;
                if (last && last !== head.firstChild) last.classList.add("gap");
                return;
            }
            group.appendChild(el("col")).style.width = `${w}px`;
            const th = head.appendChild(el("th", null, colName(c)));
            th.c = c;
            markHead(th, headMarked.cols.get(c));
            if (c < fc) {
                th.classList.add("fzc");
                th.style.left = `${(v.lefts[c] || 0) + v.head}px`;
            }
            v.ths.set(c, th);
            const i = v.cols.length;
            v.cols.push(c);
            v.width += w;
            for (const [r, tr] of v.rows) if (!tr.dry) makeCell(tr, r, c, i);
        }

        // The row headers as wide as Excel draws them for the largest row number: 29 px with their
        // line up to 3 digits, 8 px more for each digit after that (Excel 2021 at 100%).
        function sizeHead() {
            const digits = String(v.nrows).length;
            const was = v.head;
            v.head = noHeads ? 0 : 28 + 8 * Math.max(0, digits - 3);
            corner.style.width = `${v.head}px`;
            table.style.width = `${v.head + v.width}px`;
            // The frozen columns stay right of the row headers.
            if (fc && v.head !== was) for (const x of table.querySelectorAll("td.fzc, th.fzc")) x.style.left = `${(v.lefts[x.c] || 0) + v.head}px`;
        }

        // The frozen rows and columns: where each starts (hidden ones take no room).
        for (let r = 0, y = noHeads ? 0 : HEAD_H; r < fr; r++) {
            v.tops[r] = y;
            y += Math.max(0, height(sheet, r));
        }
        for (let c = 0, x = 0; c < fc; c++) {
            v.lefts[c] = x;
            x += Math.max(0, width(sheet, c));
        }
        // As many rows and columns as the window shows (of the cells, then empty ones), more as
        // the sheet is scrolled: a large sheet is drawn as far as it is seen.
        sizeHead();
        Object.assign(v, { addRow, addCol, sizeHead });
        v.fill = function fill() {
            let more = false;
            const rowsBefore = v.nrows;
            const z = v.zoom || 1;
            const right = (grid.scrollLeft + grid.clientWidth + AHEAD) / z;
            while (v.ncols < sheet.maxCols && v.head + v.width < right) {
                addCol(v.ncols);
                more = true;
            }
            const bottom = (grid.scrollTop + grid.clientHeight + AHEAD) / z;
            // (Of a large sheet, those past the window and a little more: without their cells,
            // drawn with them once the scrolling stopped, `hydrateNear`.)
            const seen = (grid.scrollTop + grid.clientHeight + AHEAD / 2) / z;
            let tall = table.offsetHeight;
            while (v.nrows < sheet.maxRows && tall < bottom) {
                const h = height(sheet, v.nrows);
                addRow(v.nrows, v.nrows > DRY * 8 && tall > seen);
                if (h > 0) tall += h;
                more = true;
            }
            v.rowsAdded();
            if (more) sizeHead();
            // (Text of the rows added runs over their empty cells; at the first drawing, after it.)
            if (v.nrows !== rowsBefore && v.drawn) overflow(v, rowsBefore);
        };
        v.fill();
        // The frozen rows start under the column headers, as tall as they are drawn.
        const headH = table.tHead.offsetHeight;
        if (fr && headH !== HEAD_H) {
            for (let r = 0, y = headH; r < fr; r++) {
                v.tops[r] = y;
                y += Math.max(0, height(sheet, r));
            }
            for (const x of table.querySelectorAll("td.fzr, th.fzr")) x.style.top = `${v.tops[x.r] || 0}px`;
        }
        overflow(v);
        v.drawn = true;
        // (The page not laid out yet: drawn again once it is, `drawLaidOut`.)
        v.unlaid = !grid.clientWidth;
        placeObjects(v);
        placeFrozenLines(v);
        placePages(v);
        placeOutline(v);
        placePaged(v);
        showViewMode();
        // The zoom the sheet had here, else the file's.
        const zoom = zooms[sheet.name] || sheet.zoom || 100;
        if (zoom !== 100) setZoom(zoom, false, true);
        else showZoom();
        draw.find = (a) => {
            const at = !v.byAddress.has(a) && parse(a);
            if (at) v.wetRow(at[0]);
            return v.byAddress.get(a);
        };
        // The selection the sheet had (at first, the one saved in the file, else A1).
        let was = sels[sheet.name];
        if (!was && sheet.selection) {
            const [ar, ac, r1, c1, r2, c2] = sheet.selection;
            was = { kind: "cells", nr: ar, nc: ac, fr: ar === r1 ? r2 : r1, fc: ac === c1 ? c2 : c1 };
        }
        setSel(was || { kind: "cells", nr: 0, nc: 0, fr: 0, fc: 0 }, false);
    }

    // Text that runs over empty cells hides their gridlines, as far as it reaches; it stops at the
    // first cell that is not empty.
    // `from`: the rows from it (those drawn after the others), to `to`.
    function overflow(v, from = 0, to = Infinity) {
        const sheet = v.sheet;
        const cells = v.filled;
        const runs = [];
        for (const [r, tr] of v.rows) {
            if (r < from || r > to || tr.dry) continue;
            for (const td of tr.querySelectorAll("td.ov")) {
                const c = td.c;
                const left = td.classList.contains("ovl");
                let room = width(sheet, c) - 6;
                const over = [];
                const step = left ? -1 : 1;
                for (let n = c + step; n >= 0 && n < Math.min(sheet.maxCols, c + 60) && n > c - 60 && !cells.has(r * KEY + n); n += step) {
                    room += width(sheet, n);
                    over.push(n);
                }
                const div = td.firstChild;
                div.style.width = `${Math.max(0, room)}px`;
                // (Right-aligned: the box reaches out to the left, its text at the cell's right.)
                if (left) div.style.marginLeft = `${-Math.max(0, room - (width(sheet, c) - 6))}px`;
                runs.push({ r, c, td, span: div.firstChild, over, left });
            }
        }
        // Read every width, then mark the cells.
        for (const run of runs) run.text = run.span.offsetWidth;
        for (const { r, c, td, text, over, left } of runs) {
            let reach = width(sheet, c) - 3;
            if (text <= reach) continue;
            if (left) {
                // The gridlines right of the cells it runs over to the left.
                for (const n of over) {
                    v.noRight.add(r * KEY + n);
                    const cell = v.trs.get(r) && Array.from(v.trs.get(r).children).find((x) => x.c === n);
                    if (cell) {
                        cell.classList.add("nogr");
                        v.paintBorders(cell);
                    }
                    reach += width(sheet, n);
                    if (text <= reach) break;
                }
                continue;
            }
            td.classList.add("nogr");
            v.noRight.add(r * KEY + c);
            v.paintBorders(td);
            for (const n of over) {
                reach += width(sheet, n);
                if (text <= reach) break;
                v.noRight.add(r * KEY + n);
                const next = v.trs.get(r) && Array.from(v.trs.get(r).children).find((x) => x.c === n);
                if (next) {
                    next.classList.add("nogr");
                    v.paintBorders(next);
                }
            }
        }
    }

    // The tiles of the pattern fills, from one point (the table's corner) for all the cells, so
    // that a pattern runs on from a cell to the next as Excel draws it: where each cell's box of
    // the pattern (1px above and left of the cell) is, the other way. (Once the cells are laid.)
    // Wrapped text taller than its cell, as Excel shows it: from its first line at the top, its
    // middle in the middle, and at the bottom moved up a line at most (Excel 2021: the second
    // line shows, however many there are).
    function placeWraps(v) {
        if (v.placingWraps) return;
        v.placingWraps = true;
        requestAnimationFrame(() => {
            v.placingWraps = false;
            const at = [];
            for (const box of v.wraps) {
                if (!box.isConnected) v.wraps.delete(box);
                else if (box.scrollHeight > box.clientHeight) at.push([box, box.scrollHeight - box.clientHeight]);
            }
            for (const [box, over] of at) {
                const td = box.parentNode;
                const va = td.style.verticalAlign;
                box.scrollTop = va === "top" ? 0 : va === "middle" ? over / 2 : Math.min(over, lineHeight(v.sheet, td.style.cssText));
            }
        });
    }

    function alignPatterns(v) {
        if (v.aligning) return;
        v.aligning = true;
        requestAnimationFrame(() => {
            v.aligning = false;
            const at = [];
            for (const td of v.pats) {
                if (!td.isConnected) v.pats.delete(td);
                else at.push([td, td.offsetLeft + td.clientLeft - 1, td.offsetTop + td.clientTop - 1]);
            }
            for (const [td, x, y] of at) {
                td.style.setProperty("--px", `${-x}px`);
                td.style.setProperty("--py", `${-y}px`);
            }
        });
    }

    // ---- zoom: the sheet drawn larger or smaller (CSS zoom on it). Inside it, sizes are those at
    // 100%; the window's scrolling is zoomed: z turns one into the other.

    const ZOOMS = [10, 25, 50, 75, 100, 125, 150, 200, 300, 400];
    const zooms = saved.zooms || {};
    const Z = () => (view && view.zoom) || 1;
    // A pixel of the screen, in the sheet's (at 100%): the lines over the cells (gridlines,
    // borders, the selection's box, the handles) keep their pixels at any zoom, as Excel's
    // (CSS: --pz).
    const SPX = () => 1 / Z();
    // `quiet`: as the sheet is drawn (the workbook keeps the zoom it has); else the workbook is
    // given it once it has settled, as Excel saves it.
    function setZoom(pct, keep, quiet) {
        const v = view;
        if (!v) return;
        pct = Math.max(10, Math.min(400, Math.round(pct)));
        if (!quiet) saveZoomSoon(pct);
        const g = $("grid");
        const was = Z();
        const z = pct / 100;
        // The cell at the top left stays there.
        const [x, y] = [g.scrollLeft / was, g.scrollTop / was];
        v.zoom = z;
        v.wrap.style.zoom = z === 1 ? "" : String(z);
        // (Pattern fills keep their pixels: their tiles are drawn 1/z as large.)
        if (z === 1) v.wrap.style.removeProperty("--pz");
        else v.wrap.style.setProperty("--pz", String(1 / z));
        // (Below 40%, Excel draws no gridlines.)
        v.table.classList.toggle("lowzoom", pct < 40);
        zooms[v.sheet.name] = pct;
        remember({ zooms });
        showZoom();
        placeOutline(v);
        zoomPaged();
        // (The boxes over the cells: their lines' pixels are the zoom's.)
        placeFrozenLines(v);
        drawBoxes();
        if (keep !== false) scrollTo(x * z, y * z);
        // (Smaller: more of the grid in the window.)
        else more();
    }
    let zoomTimer = 0;
    function saveZoomSoon(pct) {
        clearTimeout(zoomTimer);
        if (!editable || runLocked()) return;
        const sheet = view.sheet;
        zoomTimer = setTimeout(() => {
            if (view && view.sheet === sheet && (sheet.zoom || 100) !== pct && !busy && !entry && !moving) saveView({ zoom: pct });
        }, 1200);
    }
    function showZoom() {
        const pct = Math.round(Z() * 100);
        $("zoomlabel").textContent = `${pct}%`;
        const range = $("zoomrange");
        range.value = String(pct);
        // (The track filled up to the knob: --fill, view.css.)
        range.style.setProperty("--fill", `${((+range.value - +range.min) / (+range.max - +range.min)) * 100}%`);
    }
    function zoomStep(up) {
        const pct = Math.round(Z() * 100);
        const next = up ? ZOOMS.find((x) => x > pct) : [...ZOOMS].reverse().find((x) => x < pct);
        if (next) setZoom(next);
    }
    (function makeZoom() {
        const box = $("zoom");
        const minus = box.appendChild(el("button", null, "−"));
        minus.type = "button";
        minus.title = T("縮小", "Zoom Out");
        minus.addEventListener("click", () => zoomStep(false));
        const range = box.appendChild(el("input"));
        range.id = "zoomrange";
        range.type = "range";
        range.min = "10";
        range.max = "400";
        range.step = "5";
        range.title = T("ズーム", "Zoom");
        range.addEventListener("input", () => setZoom(+range.value));
        const plus = box.appendChild(el("button", null, "+"));
        plus.type = "button";
        plus.title = T("拡大", "Zoom In");
        plus.addEventListener("click", () => zoomStep(true));
        const label = box.appendChild(el("button", "pct", "100%"));
        label.id = "zoomlabel";
        label.type = "button";
        label.title = T("ズーム", "Zoom");
        // (The dialog of 表示 > ズーム, as Excel's.)
        label.addEventListener("click", () => askZoom());
        for (const b of box.querySelectorAll("button, input")) b.addEventListener("mouseup", () => setTimeout(focusGrid));
    })();
    // Ctrl+wheel, as in Excel.
    $("grid").addEventListener(
        "wheel",
        (e) => {
            if (!(e.ctrlKey || e.metaKey) || !view) return;
            e.preventDefault();
            setZoom(Z() * 100 + (e.deltaY < 0 ? 10 : -10));
        },
        { passive: false },
    );

