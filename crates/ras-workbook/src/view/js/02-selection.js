    // ---- the panes frozen: their cells are sticky; the boxes over them (objects, the selection,
    // references) are too, marked by `data-pin` ("y": in the frozen rows, "x": in the frozen
    // columns): they are put in a pane of their layer (`.pinpane`) that sticks to the top (left)
    // of the grid as the cells frozen do. (Moved by the browser as it scrolls, with the cells: not
    // after it, by the scroll event, which would draw them a frame late and shake them.)

    // (A box of the cells is pinned when it is all on the pane; an object (`top`), when its top
    // (its left) is: it stands over the pane next to it as it scrolls. Excel cuts it at the line
    // the panes are frozen at.)
    function pinOf(v, b, top) {
        if (!b) return "";
        const fy = v.fr > 0 && (top ? b.y < rowTop(v, v.fr) - 0.5 : b.y + b.h <= rowTop(v, v.fr) + 1);
        const fx = v.fc > 0 && (top ? b.x < columnLeft(v, v.fc) - 0.5 : b.x + b.w <= columnLeft(v, v.fc) + 1);
        return (fy ? "y" : "") + (fx ? "x" : "");
    }
    // The layer of a box: where it is put back when it is not pinned.
    function homeOf(div) {
        const p = div.parentNode;
        return p && p.classList && p.classList.contains("pinpane") ? p.parentNode : p;
    }
    function paneOf(home, pin) {
        for (const c of home.children) if (c.classList.contains("pinpane") && c.dataset.p === pin) return c;
        // (Before the others: where the layer starts, as the boxes are placed from there.)
        const pane = home.insertBefore(el("div", "pinpane"), home.firstChild);
        pane.dataset.p = pin;
        return pane;
    }
    // Where a box stands among those of its layer (pinned or not): to put another before it.
    function spotOf(div) {
        if (!div || !div.parentNode || !div.parentNode.classList.contains("pinpane")) return div;
        // (In a pane: by the mark it left there, or that of the next one in the pane.)
        const home = homeOf(div);
        while (div && !(div.pinMark && div.pinMark.parentNode === home)) div = div.nextElementSibling;
        return div ? div.pinMark : null;
    }
    function pinTo(div, pin) {
        if (pin) div.dataset.pin = pin;
        else delete div.dataset.pin;
        const home = homeOf(div);
        if (!home) return;
        const into = pin ? paneOf(home, pin) : home;
        if (div.parentNode === into) return;
        // (The focus and the text selected in it stay: moved, they would be lost.)
        const a = document.activeElement;
        const focused = a && div.contains(a) ? a : null;
        const typed = focused && "selectionStart" in focused ? [focused.selectionStart, focused.selectionEnd, focused.selectionDirection] : null;
        const s = focused && !typed ? getSelection() : null;
        const ranges = s && s.rangeCount ? [...Array(s.rangeCount)].map((_, i) => s.getRangeAt(i).cloneRange()) : [];
        // (Where it stood among the layer's boxes is kept by a mark there: drawn in that order
        // in its pane, and put back there.)
        if (!div.pinMark || div.pinMark.parentNode !== home) {
            div.pinMark = document.createComment("");
            home.insertBefore(div.pinMark, div.parentNode === home ? div : spotOf(div.nextElementSibling));
        }
        if (into === home) {
            home.insertBefore(div, div.pinMark);
            div.pinMark.remove();
            div.pinMark = null;
        } else {
            let next = null;
            for (const c of into.children) {
                if (c !== div && c.pinMark && c.pinMark.parentNode === home && div.pinMark.compareDocumentPosition(c.pinMark) & Node.DOCUMENT_POSITION_FOLLOWING) {
                    next = c;
                    break;
                }
            }
            into.insertBefore(div, next);
        }
        if (focused && document.activeElement !== focused) {
            focused.focus({ preventScroll: true });
            if (typed) focused.setSelectionRange(typed[0], typed[1], typed[2] || "none");
            else if (ranges.length) {
                s.removeAllRanges();
                for (const r of ranges) s.addRange(r);
            }
        }
    }
    function placeFrozenLines(v) {
        if (v.fr) {
            Object.assign(v.frzh.style, { top: `${rowTop(v, v.fr) - SPX()}px`, width: `${v.head + v.width}px` });
            pinTo(v.frzh, "y");
        }
        if (v.fc) {
            Object.assign(v.frzv.style, { left: `${columnLeft(v, v.fc) - SPX()}px`, height: `${v.table.offsetHeight}px` });
            pinTo(v.frzv, "x");
        }
    }

    // Where a column starts and a row starts on the grid (px from its top left corner).
    //
    // (Where they are drawn, to the fraction of a pixel: the collapsed borders of the headers put
    // the cells half a pixel off, which offsetLeft and offsetTop round away, and the boxes drawn
    // over the cells, a pixel off theirs, would not stand on the gridlines.)
    function exact(v, node) {
        const w = v.wrap.getBoundingClientRect();
        const r = node.getBoundingClientRect();
        // (The grid's zoom: as getBoundingClientRect has it, whichever way the browser zooms.)
        const k = v.wrap.offsetWidth ? w.width / v.wrap.offsetWidth : 1;
        return { x: (r.left - w.left) / k, y: (r.top - w.top) / k, w: r.width / k, h: r.height / k };
    }
    function columnLeft(v, c) {
        const th = v.ths.get(c);
        if (th) return exact(v, th).x;
        // Hidden or not drawn: after the column drawn before it.
        let k = c - 1;
        while (k >= 0 && !v.ths.has(k)) k--;
        const before = k >= 0 && exact(v, v.ths.get(k));
        let x = before ? before.x + before.w : v.head;
        for (let i = k + 1; i < c; i++) x += width(v.sheet, i);
        return x;
    }
    // (A row of a block laid out as one row, `v.flat`: from where the block starts, by the
    // heights of the rows before it.)
    function rowBox(v, r) {
        const tr = v.trs.get(r);
        const f = v.flat.get(Math.floor(r / DRY));
        if (!f) return exact(v, tr);
        const at = exact(v, f.head);
        return { y: at.y + (v.ys[r] - v.ys[f.r]), h: tr.tall };
    }
    function rowTop(v, r) {
        if (v.trs.has(r)) return rowBox(v, r).y;
        // Hidden or not drawn: after the row drawn before it.
        let k = r - 1;
        while (k >= 0 && !v.trs.has(k)) k--;
        const before = k >= 0 && rowBox(v, k);
        let y = before ? before.y + before.h : v.table.tHead.offsetHeight;
        for (let i = k + 1; i < r; i++) y += height(v.sheet, i);
        return y;
    }

    // Text not let out of its shape (テキストを図形からはみ出して表示する off: `data-clip`, down
    // "v", across "h"): the lines that do not fit in the text box of its geometry less its
    // margins are not drawn, as Excel draws them (no line cut in the middle; an oval's or a pie's
    // text kept in the box inside it); across, the text is cut at the sides of that box.
    function clipShapeText(box) {
        for (const t of box.querySelectorAll(".stext[data-clip]")) {
            const how = t.dataset.clip;
            const r = t.getBoundingClientRect();
            if (!t.offsetHeight || !r.height) continue;
            const k = r.height / t.offsetHeight;
            // (The text box of the geometry less the margins, `data-clip-in` in points.)
            const [mt, mr, mb, ml] = (t.dataset.clipIn || "").split(" ").map((v) => ((parseFloat(v) || 0) * 4 * k) / 3);
            const inner = { top: r.top + (mt || 0), bottom: r.bottom - (mb || 0), left: r.left + (ml || 0), right: r.right - (mr || 0) };
            const range = document.createRange();
            // Written down (縦書き): the lines are columns, right to left; what is down for
            // lines across is across for them.
            const down = getComputedStyle(t).writingMode.startsWith("vertical");
            const [start, end] = down ? ["left", "right"] : ["top", "bottom"];
            let [lo, hi] = [Infinity, -Infinity];
            // A line fits by its line box (its line height, about the middle of its glyphs), not
            // by its glyphs: a Japanese font's glyphs stand over the line above and below it, and
            // a line just fitting (as a shape sized to its text has it) would be taken for one
            // that does not. It is cut off there too: not at its glyphs, which would leave the
            // bottom of the line above it that is not drawn.
            const walk = document.createTreeWalker(t, NodeFilter.SHOW_TEXT);
            for (let node = walk.nextNode(); node; node = walk.nextNode()) {
                const ps = getComputedStyle(node.parentElement);
                const lh = (parseFloat(ps.lineHeight) || (parseFloat(ps.fontSize) || 0) * 1.2) * k;
                range.selectNodeContents(node);
                for (const q of range.getClientRects()) {
                    const size = down ? q.width : q.height;
                    if (!size) continue;
                    const mid = (q[start] + q[end]) / 2;
                    const h = Math.min(lh || size, size);
                    if (mid - h / 2 < inner[start] - 1 || mid + h / 2 > inner[end] + 1) continue;
                    lo = Math.min(lo, mid - h / 2);
                    hi = Math.max(hi, mid + h / 2);
                }
            }
            const px = (v) => `${Math.round((v / k) * 100) / 100}px`;
            const far = "-100000px";
            // (The lines cut off; across them, the sides of the box.)
            const [lineLo, lineHi] = !how.includes("v") ? [far, far] : lo > hi ? ["50%", "50%"] : [px(lo - r[start]), px(r[end] - hi)];
            const [sideLo, sideHi] = !how.includes("h") ? [far, far] : down ? [px(inner.top - r.top), px(r.bottom - inner.bottom)] : [px(inner.left - r.left), px(r.right - inner.right)];
            const [top, right, bottom, left] = down ? [sideLo, lineHi, sideHi, lineLo] : [lineLo, sideHi, lineHi, sideLo];
            t.style.clipPath = `inset(${top} ${right} ${bottom} ${left})`;
        }
    }
    // ---- Excel canvases (挿入 > キャンバス): an HTML page of the workbook, drawn in a frame of
    // its own (sandboxed: no access to this page, no network), whose script reads the cells
    // bound to it with `getDataBindingValue(name)` (the cells as JSON, rows of values) and is
    // told when they change by the event `dataBindingKeyChanged` ({ detail: { key: name } }).

    // A sheet that is nothing but a canvas (a chart sheet of one): the canvas fills the window,
    // without the grid, as Excel shows it.
    const canvasSheet = (sheet) => {
        const shown = (sheet.objects || []).filter((o) => !o.hidden);
        return shown.length === 1 && !!shown[0].canvas && !shown[0].from && !(sheet.cells || []).length;
    };
    // The values of the bindings of a canvas: { name: the JSON of its cells }.
    const canvasValues = (canvas) => Object.fromEntries((canvas.bindings || []).map((b) => [b.name, JSON.stringify(b.values || [])]));
    // The page of a canvas: its HTML, with what it reads the bindings with put first.
    function canvasPage(html, values) {
        const csp = `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; media-src data: blob:">`;
        const boot =
            "<script>(function(){var v=" +
            JSON.stringify(values).replace(/</g, "\\u003c") +
            ";var own=function(k){return Object.prototype.hasOwnProperty.call(v,k)};" +
            "window.getDataBindingValue=function(k){return own(k)?Promise.resolve(v[k]):Promise.reject(new Error('No data binding named '+k))};" +
            "window.addEventListener('message',function(e){var d=e.data;if(e.source!==parent||!d||d.rasCanvas!=='data')return;var keys=[];" +
            "for(var k in d.values)if(Object.prototype.hasOwnProperty.call(d.values,k)&&v[k]!==d.values[k]){v[k]=d.values[k];keys.push(k)}" +
            "keys.forEach(function(k){window.dispatchEvent(new CustomEvent('dataBindingKeyChanged',{detail:{key:k}}))})})})();<\/script>";
        const head = /<head\b[^>]*>/i.exec(html) || /<!doctype[^>]*>/i.exec(html);
        const at = head ? head.index + head[0].length : 0;
        return html.slice(0, at) + csp + boot + html.slice(at);
    }
    // The canvases drawn of the view `v` before, by what they are (kept while they stay the
    // same: the frame is not loaded again, and keeps what was chosen in it).
    function takeCanvases(v) {
        const kept = new Map();
        for (const box of v.canvases || []) kept.set(box.rasCanvas.key, box);
        v.canvases = [];
        return kept;
    }
    // The canvas `obj` in the box `[x, y, x2, y2]` of the sheet (filling the window on a sheet
    // that is nothing else): the one drawn before if it is the same, given the cells as they
    // are now.
    function placeCanvas(v, obj, kept, [x, y, x2, y2]) {
        const full = canvasSheet(v.sheet);
        const key = `${full ? 1 : 0}\n${obj.name}\n${obj.canvas.html}`;
        const values = canvasValues(obj.canvas);
        let box = kept.get(key);
        kept.delete(key);
        if (box) {
            const c = box.rasCanvas;
            c.values = values;
            if (c.loaded) sendCanvas(c);
        } else {
            box = el("div", `obj chart canvas${full ? " full" : ""}`);
            const frame = box.appendChild(el("iframe"));
            frame.setAttribute("sandbox", "allow-scripts");
            frame.title = obj.name || T("キャンバス", "Canvas");
            const c = (box.rasCanvas = { key, frame, values, sent: values, loaded: false });
            frame.addEventListener("load", () => {
                c.loaded = true;
                sendCanvas(c);
            });
            frame.srcdoc = canvasPage(obj.canvas.html, values);
            (full ? $("grid") : v.layer).appendChild(box);
        }
        if (!full) Object.assign(box.style, { left: `${x}px`, top: `${y}px`, width: `${x2 - x}px`, height: `${y2 - y}px` });
        if (obj.name) box.title = obj.name;
        obj.box = box;
        v.canvases.push(box);
    }
    // Tells a canvas's page the cells that changed since it was given them.
    function sendCanvas(c) {
        const changed = Object.fromEntries(Object.entries(c.values).filter(([k, x]) => c.sent[k] !== x));
        if (!Object.keys(changed).length || !c.frame.contentWindow) return;
        c.sent = c.values;
        c.frame.contentWindow.postMessage({ rasCanvas: "data", values: changed }, "*");
    }

    function placeObjects(v) {
        undrag = null;
        const objects = v.sheet.objects || [];
        const layer = v.layer;
        const kept = takeCanvases(v);
        // (None now: those drawn before go.)
        if (!objects.length) {
            if (layer.children.length) layer.textContent = "";
            for (const box of kept.values()) box.remove();
            return;
        }
        for (const x of [...layer.children]) if (!x.rasCanvas) x.remove();
        // (Drawn again as they are now, a sheet's objects are others: those selected stay so,
        // a control by its shape, another object by its name.)
        const same = (x, o) => x.kind === o.kind && (o.shapeId !== undefined ? x.shapeId === o.shapeId : !!o.name && x.name === o.name);
        const now = (o) => (o && !objects.includes(o) ? objects.find((x) => same(x, o)) || o : o);
        selectedObj = now(selectedObj);
        others = others.map(now);
        const at = (m) => [columnLeft(v, m[0]) + m[1], rowTop(v, m[2]) + m[3]];
        for (const obj of objects) {
            // (Hidden: listed by オブジェクトの選択と表示 alone.)
            if (obj.hidden) continue;
            let x, y;
            if (obj.from) [x, y] = at(obj.from);
            else if (obj.pos) [x, y] = [v.head + obj.pos[0], v.table.tHead.offsetHeight + obj.pos[1]];
            else continue;
            let x2, y2;
            if (obj.to) [x2, y2] = at(obj.to);
            else if (obj.ext) [x2, y2] = [x + obj.ext[0], y + obj.ext[1]];
            else continue;
            if (!(x2 >= x && y2 >= y)) continue;
            // Turned sideways (45° to 135°, 225° to 315°): Excel anchors its box turned a quarter.
            const r = (((obj.rot || 0) % 360) + 360) % 360;
            if ((r >= 45 && r < 135) || (r >= 225 && r < 315)) {
                const [cx, cy, hw, hh] = [(x + x2) / 2, (y + y2) / 2, (x2 - x) / 2, (y2 - y) / 2];
                [x, y, x2, y2] = [cx - hh, cy - hw, cx + hh, cy + hw];
            }
            if (obj.canvas) {
                placeCanvas(v, obj, kept, [x, y, x2, y2]);
                continue;
            }
            const box = layer.appendChild(el("div", `obj ${obj.kind}`));
            Object.assign(box.style, { left: `${x}px`, top: `${y}px`, width: `${x2 - x}px`, height: `${y2 - y}px` });
            pinTo(box, pinOf(v, { x, y, w: x2 - x, h: y2 - y }, true));
            box.innerHTML = obj.html;
            clipShapeText(box);
            if (obj.chart && window.rasChart) {
                try {
                    window.rasChart.draw(box.querySelector(".chartbox") || box, obj.chart);
                } catch (e) {
                    // A chart that cannot be drawn leaves its box empty.
                }
            }
            if (obj.name) box.title = obj.macro ? T(`${obj.name}（${eventName(obj)}イベント: ${obj.macro}）`, `${obj.name} (${eventName(obj)} event: ${obj.macro})`) : obj.name;
            obj.box = box;
            if (movable(obj)) box.classList.add("movable");
            box.addEventListener("click", (e) => {
                e.stopPropagation();
                if (runMode) return;
                // (Ctrl or Shift: the mouse going down added it or took it out. One of several
                // selected stays so, as it was dragged with them.)
                if (e.ctrlKey || e.metaKey || e.shiftKey || (isSelected(obj) && others.length)) return;
                selectObject(box, obj);
            });
            // Dragged: moved (in the panel that edits the workbook).
            box.addEventListener("mousedown", (e) => {
                // Run mode: pressed, as a button is (its events when the mouse goes up on it).
                if (runMode) {
                    if (e.button === 0) {
                        e.preventDefault();
                        runPress = obj;
                        box.classList.add("pressed");
                    }
                    return;
                }
                if (e.button !== 0 || drawingShape) return;
                // Ctrl or Shift: added to the objects selected (or taken out of them).
                if ((e.ctrlKey || e.metaKey || e.shiftKey) && movable(obj) && selected && movable(selectedObj)) {
                    e.preventDefault();
                    selectObject(box, obj, true);
                    focusGrid();
                    return;
                }
                // (What cannot be moved is selected all the same: Delete and the arrows are not
                // for the object selected before it.)
                if (!movable(obj)) {
                    if (selectedObj !== obj) selectObject(box, obj);
                    return;
                }
                e.preventDefault();
                // (One of several selected: moved with the others.)
                if (!isSelected(obj)) selectObject(box, obj);
                focusGrid();
                beginObjectDrag(e, box, obj, "move");
            });
            // As the form designer: a double click opens the default event, the menu the others.
            // Without events, a shape's text is edited.
            box.addEventListener("mouseup", (e) => {
                box.classList.remove("pressed");
                if (!runMode || e.button !== 0 || runPress !== obj) return;
                runPress = null;
                runClick(obj, e);
            });
            box.addEventListener("mouseleave", () => box.classList.remove("pressed"));
            box.addEventListener("dblclick", (e) => {
                e.stopPropagation();
                if (runMode) {
                    e.preventDefault();
                    return;
                }
                if (!hasEvents(obj)) {
                    if (movable(obj) && obj.text !== undefined) {
                        e.preventDefault();
                        selectObject(box, obj);
                        editObjectText(obj, true);
                    }
                    return;
                }
                e.preventDefault();
                selectObject(box, obj);
                openEvent(obj, false);
            });
            box.addEventListener("contextmenu", (e) => {
                e.preventDefault();
                e.stopPropagation();
                if (runMode) return;
                if (!isSelected(obj)) selectObject(box, obj);
                const items = objectItems(obj);
                if (items.length) showMenu(e.clientX, e.clientY, items);
            });
            // Drawn again (the rows grew, the fonts came): still selected.
            if (selectedObj === obj) selected = box;
            if (selectedObj === obj || others.includes(obj)) mark(box, obj);
        }
        // (Those no longer drawn go.)
        for (const box of kept.values()) box.remove();
        for (const img of layer.querySelectorAll("img[data-img]")) {
            const src = (data.images || [])[+img.dataset.img];
            if (src) img.src = src;
        }
        warpText(layer);
    }

    function go(sheetName, a) {
        const sheet = data.sheets.find((s) => s.name === sheetName);
        if (!sheet) return;
        if (sheet !== current) draw(sheet);
        const td = draw.find && draw.find(a);
        const at = parse(a);
        if (td && at) {
            td.scrollIntoView({ block: "center", inline: "center" });
            setSel({ kind: "cells", nr: at[0], nc: at[1], fr: at[0], fc: at[1] }, false);
        }
    }
    // ---- the selection: the active cell and a range, whole rows or columns, as in Excel

    const ownerOf = (r, c) => (view && view.owner.get(r * KEY + c)) || null;

    // Draws the grid as far as the row r and the column c.
    function grow(r, c) {
        const v = view;
        const before = [v.nrows, v.ncols, v.head];
        while (v.ncols <= c && v.ncols < v.sheet.maxCols) v.addCol(v.ncols);
        // (The rows far before r without their cells: drawn with them as they are scrolled to.
        // Those a window holds before r are drawn with them now, the others near it once it is
        // shown, `hydrateNear`.)
        let wet = r;
        for (let room = $("grid").clientHeight / (v.zoom || 1); wet > v.nrows && room > 0; wet--) room -= Math.max(0, height(v.sheet, wet));
        while (v.nrows <= r && v.nrows < v.sheet.maxRows) v.addRow(v.nrows, v.nrows < wet);
        v.rowsAdded();
        if (v.nrows === before[0] && v.ncols === before[1]) return;
        v.sizeHead();
        if (v.ncols !== before[1]) refreshOverflow(v, before[1]);
        if (v.nrows !== before[0]) overflow(v, before[0]);
        if (v.head !== before[2]) placeObjects(v);
    }

    function tdAt(r, c) {
        const o = ownerOf(r, c);
        if (o) [r, c] = o;
        // (A row of a block whose rows are not made: made with the block's cells.)
        if (!view.trs.has(r) && view.hasRow(r)) view.wetRow(r);
        const tr = view.trs.get(r);
        if (!tr) return null;
        if (tr.dry) view.wetRow(r);
        for (const td of tr.children) if (td.c === c) return td;
        return null;
    }

    // Where cells are on the grid (as far as it is drawn): { x, y, w, h } or null.
    function boxOf(r1, c1, r2, c2) {
        const v = view;
        if (r1 >= v.nrows || c1 >= v.ncols) return null;
        r2 = Math.min(r2, v.nrows - 1);
        c2 = Math.min(c2, v.ncols - 1);
        const x = columnLeft(v, c1),
            y = rowTop(v, r1);
        return { x, y, w: columnLeft(v, c2 + 1) - x, h: rowTop(v, r2 + 1) - y };
    }

    // A range as it is written: B2, B2:C5, 3:5, B:D.
    function rangeText(s) {
        if (s.kind === "all") return `1:${MAXR}`;
        if (s.kind === "rows") return `${s.r1 + 1}:${s.r2 + 1}`;
        if (s.kind === "cols") return `${colName(s.c1)}:${colName(s.c2)}`;
        const a = address(s.r1, s.c1);
        return single(s) ? a : `${a}:${address(s.r2, s.c2)}`;
    }
    // One cell (or one merged cell).
    function single(s) {
        if (s.kind !== "cells") return false;
        const o = ownerOf(s.r1, s.c1) || [s.r1, s.c1, s.r1, s.c1];
        return o[0] === s.r1 && o[1] === s.c1 && o[2] === s.r2 && o[3] === s.c2;
    }

    function setSel(s, scroll) {
        if (!view) return;
        const sheet = view.sheet;
        const lim = (x, max) => Math.max(0, Math.min(max - 1, x));
        const kind = s.kind || "cells";
        const [nr, nc, fr, fc] = [lim(s.nr, sheet.maxRows), lim(s.nc, sheet.maxCols), lim(s.fr, sheet.maxRows), lim(s.fc, sheet.maxCols)];
        let [r1, c1, r2, c2] = [Math.min(nr, fr), Math.min(nc, fc), Math.max(nr, fr), Math.max(nc, fc)];
        let [ar, ac] = [nr, nc];
        if (kind === "all") [r1, c1, r2, c2, ar, ac] = [0, 0, MAXR - 1, MAXC - 1, 0, 0];
        else if (kind === "rows") [c1, c2, ac] = [0, MAXC - 1, 0];
        else if (kind === "cols") [r1, r2, ar] = [0, MAXR - 1, 0];
        else {
            // Merged cells are taken whole.
            for (let more = true; more; ) {
                more = false;
                for (const [a, b, c, d] of sheet.merges) {
                    if (a > r2 || c < r1 || b > c2 || d < c1 || (a >= r1 && c <= r2 && b >= c1 && d <= c2)) continue;
                    [r1, c1, r2, c2] = [Math.min(r1, a), Math.min(c1, b), Math.max(r2, c), Math.max(c2, d)];
                    more = true;
                }
            }
            const o = ownerOf(ar, ac);
            if (o) [ar, ac] = o;
        }
        sel = { kind, nr, nc, fr, fc, ar, ac, r1, c1, r2, c2 };
        // The other areas stay while they are added to (`keep`), or as they were kept (`areas`).
        if (s.areas) areas = s.areas;
        else if (!s.keep) areas = [];
        // (Not that of a sheet still to be read, whose grid is one cell: the one it had, or the
        // file's, is taken once it is.)
        if (!sheet.pending) {
            sels[sheet.name] = { kind, nr, nc, fr, fc, areas };
            remember({ sels });
        }
        paint(scroll);
        if (runMode) runSelectSoon();
    }
    // Every area of the selection, the last one (that of the active cell) last.
    const allAreas = () => (sel ? areas.concat([{ kind: sel.kind, r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c2 }]) : []);
    // Excel refuses most edits of several areas.
    function oneArea() {
        if (!areas.length) return true;
        showError(T("この操作は複数の選択範囲に対して実行できません。", "This action won't work on multiple selections."));
        return false;
    }

    function paint(scroll) {
        const v = view;
        if (!v || !sel) return;
        clearSelection();
        grow(sel.ar, sel.ac);
        if (scroll) grow(sel.kind === "cols" ? 0 : sel.fr, sel.kind === "rows" ? 0 : sel.fc);
        activeTd = tdAt(sel.ar, sel.ac);
        if (activeTd) activeTd.classList.add("sel");
        showCell(v.sheet, activeTd && activeTd.cell, sel.ar, sel.ac);
        drawBoxes();
        if (scroll) reveal(sel.kind === "cols" ? null : sel.fr, sel.kind === "rows" ? null : sel.fc);
        placeEditor();
        showTools();
        showStats();
        showMode();
        markPaged(!!scroll);
    }

    // The border of the cells selected (one cell too), 2px as Excel's: 1px over the gridline
    // around them, 1px outside it. (The gridlines are the right and bottom pixels of the cells:
    // those left and above them are the cells' before.) Around the cell while it is typed into
    // too: what is typed past it is shown over the cells next to it, as Excel shows it.
    // (Pixels of the screen at any zoom: SPX.)
    function borderOf(box) {
        const p = SPX();
        return { x: box.x - 2 * p, y: box.y - 2 * p, w: box.w + 2 * p, h: box.h + 2 * p };
    }
    // The box of the selection over the headers, as Excel draws it on the first row or column
    // (its border on their gridlines): while it is where the cells are seen, not scrolled
    // under the headers. (Not with panes frozen: the box keeps to its pane.)
    function liftSelection() {
        const v = view;
        if (!v) return;
        const box = v.selbox;
        let lift = !box.hidden && !box.dataset.pin && !v.fr && !v.fc;
        if (lift) {
            const g = $("grid");
            const z = Z();
            const head = v.table.tHead ? v.table.tHead.offsetHeight : 0;
            lift = parseFloat(box.style.left) >= g.scrollLeft / z + v.head - 3 && parseFloat(box.style.top) >= g.scrollTop / z + head - 3;
        }
        box.classList.toggle("lift", lift);
    }

    // The box of the range, its headers, and the dashed box of the cells copied.
    function drawBoxes() {
        const v = view;
        if (!v) return;
        const put = (div, b) => {
            div.hidden = !b;
            if (b) Object.assign(div.style, { left: `${b.x}px`, top: `${b.y}px`, width: `${b.w + SPX()}px`, height: `${b.h + SPX()}px` });
            pinTo(div, pinOf(v, b));
        };
        for (const th of v.hl) th.classList.remove("hs");
        v.hl = [];
        for (const box of v.wrap.querySelectorAll(".selbox.more")) box.remove();
        if (sel && !selected) {
            const all = allAreas();
            for (const [c, th] of v.ths) if (all.some((a) => c >= a.c1 && c <= a.c2)) v.hl.push(th);
            for (const [r, tr] of v.rows) if (all.some((a) => r >= a.r1 && r <= a.r2)) v.hl.push(tr.firstChild);
            for (const th of v.hl) th.classList.add("hs");
            const one = single(sel) && !areas.length;
            const box = boxOf(sel.r1, sel.c1, sel.r2, sel.c2);
            const range = one ? null : box;
            put(v.selbox, box && !areas.length ? borderOf(box) : range);
            if (!entry) v.selbox.classList.remove("overx", "overy");
            liftSelection();
            v.selbox.classList.toggle("multi", areas.length > 0);
            put(v.selshade, range);
            const o = ownerOf(sel.ar, sel.ac) || [sel.ar, sel.ac, sel.ar, sel.ac];
            const a = range && boxOf(o[0], o[1], o[2], o[3]);
            if (range) {
                const [W, H] = [range.w + SPX(), range.h + SPX()];
                v.selshade.style.clipPath = a
                    ? `polygon(evenodd, 0 0, ${W}px 0, ${W}px ${H}px, 0 ${H}px, 0 0, ${a.x - range.x}px ${a.y - range.y}px, ${a.x - range.x + a.w}px ${a.y - range.y}px, ${a.x - range.x + a.w}px ${a.y - range.y + a.h}px, ${a.x - range.x}px ${a.y - range.y + a.h}px, ${a.x - range.x}px ${a.y - range.y}px)`
                    : "";
            }
        } else {
            put(v.selshade, null);
            for (const a of areas) {
                const box = v.selbox.parentNode.insertBefore(el("div", "selbox multi more"), v.selbox);
                put(box, boxOf(a.r1, a.c1, a.r2, a.c2));
            }
        }
        // The border of the range the active cell's formula spilled into (or spilled it).
        const sp = sel && !selected && !entry && spillAt(v.sheet, sel.ar, sel.ac);
        const sb = sp && boxOf(sp[0], sp[1], Math.min(sp[2], v.nrows - 1), Math.min(sp[3], v.ncols - 1));
        put(v.spillbox, sb && { x: sb.x - SPX(), y: sb.y - SPX(), w: sb.w, h: sb.h });
        // (Where the border of the cells is drawn when they are selected, as Excel: over it.)
        const cb = clip && clip.sheet === v.sheet.name ? boxOf(clip.r1, clip.c1, clip.r2, clip.c2) : null;
        put(v.clipbox, cb && borderOf(cb));
        // The fill handle: at the bottom right corner of the cells selected.
        const b = editable && sel && !selected && !entry && sel.kind === "cells" && !areas.length ? boxOf(sel.r1, sel.c1, sel.r2, sel.c2) : null;
        v.fillh.hidden = !b || sel.r2 >= v.nrows || sel.c2 >= v.ncols;
        // (Centred on the corner of the border.)
        if (b) Object.assign(v.fillh.style, { left: `${b.x + b.w - 3 * SPX()}px`, top: `${b.y + b.h - 3 * SPX()}px` });
        pinTo(v.fillh, pinOf(v, b));
        placeList();
        placeCard();
        placeInvalid();
        placePivotList();
        placePivotHolds();
    }

    // Scrolls a cell out from under the headers and into the window (null: that way stays).
    function reveal(r, c) {
        const v = view;
        const g = $("grid");
        const o = (r !== null && c !== null && ownerOf(r, c)) || [r || 0, c || 0, r || 0, c || 0];
        const inner = boxOf(o[0], o[1], o[2], o[3]);
        if (!inner) return;
        // (In the window's units.)
        const z = Z();
        const b = { x: inner.x * z, y: inner.y * z, w: inner.w * z, h: inner.h * z };
        // (Under the column headers and the rows frozen; right of the columns frozen. A cell
        // frozen is always in the window that way.)
        const top = rowTop(v, v.fr) * z;
        const left = columnLeft(v, v.fc) * z;
        if (c !== null && o[1] >= v.fc) {
            if (b.x - left < g.scrollLeft) g.scrollLeft = b.x - left;
            else if (b.x + b.w + 1 > g.scrollLeft + g.clientWidth) g.scrollLeft = Math.min(b.x - left, b.x + b.w + 1 - g.clientWidth);
        }
        if (r !== null && o[0] >= v.fr) {
            if (b.y - top < g.scrollTop) g.scrollTop = b.y - top;
            else if (b.y + b.h + 1 > g.scrollTop + g.clientHeight) g.scrollTop = Math.min(b.y - top, b.y + b.h + 1 - g.clientHeight);
        }
    }

    // Scrolls to where the grid was, drawing it that far.
    function scrollTo(x, y) {
        const v = view;
        const g = $("grid");
        const before = [v.nrows, v.ncols, v.head];
        const z = Z();
        // (Read once: asked for again after a column or a row was added, the size of the grid
        // has the browser lay all of them out each time, thousands of times far down a sheet.)
        const [wide, high] = [g.clientWidth, g.clientHeight];
        while (v.ncols < v.sheet.maxCols && v.head + v.width < (x + wide) / z) v.addCol(v.ncols);
        let tall = v.table.offsetHeight;
        while (v.nrows < v.sheet.maxRows && tall < (y + high) / z) {
            // (Those far above where it was without their cells.)
            v.addRow(v.nrows, tall < y / z - 2 * high / z - AHEAD);
            tall += Math.max(0, height(v.sheet, v.nrows - 1));
        }
        v.sizeHead();
        if (v.nrows !== before[0]) overflow(v, before[0]);
        g.scrollLeft = x;
        g.scrollTop = y;
        v.fill();
        v.hydrateNear();
        if (v.ncols !== before[1]) refreshOverflow(v, before[1]);
        if (v.head !== before[2]) placeObjects(v);
        drawBoxes();
        placeEditor();
    }

    // The next cell that is shown, from a cell (or from the edge of its merged cell).
    function step(r, c, dr, dc) {
        const s = view.sheet;
        const o = ownerOf(r, c) || [r, c, r, c];
        let nr = dr > 0 ? o[2] + 1 : dr < 0 ? o[0] - 1 : r;
        let nc = dc > 0 ? o[3] + 1 : dc < 0 ? o[1] - 1 : c;
        while (dr && nr >= 0 && nr < s.maxRows && !(height(s, nr) > 0)) nr += dr;
        while (dc && nc >= 0 && nc < s.maxCols && !(width(s, nc) > 0)) nc += dc;
        return nr < 0 || nc < 0 || nr >= s.maxRows || nc >= s.maxCols ? [r, c] : [nr, nc];
    }

    // Ctrl+arrow: to the edge of the cells with content (past them: as far as the grid is drawn).
    function jump(r, c, dr, dc) {
        const v = view;
        const has = (a, b) => v.filled.has(a * KEY + b);
        const inside = (a, b) => a >= 0 && b >= 0 && a < v.nrows && b < v.ncols;
        let [nr, nc] = [r + dr, c + dc];
        if (!inside(nr, nc)) return [r, c];
        if (has(r, c) && has(nr, nc)) {
            while (inside(nr + dr, nc + dc) && has(nr + dr, nc + dc)) [nr, nc] = [nr + dr, nc + dc];
            return [nr, nc];
        }
        while (inside(nr, nc) && !has(nr, nc)) [nr, nc] = [nr + dr, nc + dc];
        return [Math.max(0, Math.min(v.nrows - 1, nr)), Math.max(0, Math.min(v.ncols - 1, nc))];
    }

    function move(dr, dc, extend, far) {
        if (!sel) return;
        const next = far ? jump : step;
        if (extend) {
            const [r, c] = sel.kind === "cells" ? next(sel.fr, sel.fc, dr, dc) : next(sel.ar, sel.ac, dr, dc);
            const [nr, nc] = sel.kind === "cells" ? [sel.nr, sel.nc] : [sel.ar, sel.ac];
            setSel({ kind: "cells", nr, nc, fr: r, fc: c, keep: true }, true);
        } else {
            const [r, c] = next(sel.ar, sel.ac, dr, dc);
            setSel({ kind: "cells", nr: r, nc: c, fr: r, fc: c }, true);
        }
    }
    const cellSel = (r, c) => ({ kind: "cells", nr: r, nc: c, fr: r, fc: c });
    const areaSel = (r1, c1, r2, c2) => ({ kind: "cells", nr: r1, nc: c1, fr: r2, fc: c2 });

    // What the mouse is on: a cell, a header.
    function hitOf(t) {
        if (!t || !t.closest || !view || !view.table.contains(t)) return null;
        const td = t.closest("td");
        if (td && td.r !== undefined) return { kind: "cells", r: td.r, c: td.c };
        const th = t.closest("th");
        if (!th) return null;
        if (th.r !== undefined) return { kind: "rows", r: th.r, c: 0 };
        if (th.c !== undefined) return { kind: "cols", r: 0, c: th.c };
        return { kind: "all", r: 0, c: 0 };
    }
    const inSel = (hit) =>
        sel &&
        (hit.kind === "cells" ? hit.r >= sel.r1 && hit.r <= sel.r2 && hit.c >= sel.c1 && hit.c <= sel.c2 : hit.kind === sel.kind && (hit.kind === "all" || (hit.kind === "rows" ? hit.r >= sel.r1 && hit.r <= sel.r2 : hit.c >= sel.c1 && hit.c <= sel.c2)));

    $("grid").addEventListener("mousedown", (e) => {
        if (e.button !== 0 && e.button !== 2) return;
        if (e.target === ed || red.contains(e.target)) return;
        const hit = hitOf(e.target);
        if (!hit) return;
        e.preventDefault();
        const edge = e.button === 0 ? edgeOf(e) : null;
        const button = e.button === 0 && filterButton(e);
        closeMenu();
        // A formula being typed: the cell (the rows, the columns) clicked goes into it.
        if (entry && !edge && !button && hit.kind !== "all" && e.button === 0 && pointable()) {
            const at = [hit.r, hit.c];
            const p = entry.point;
            pointTo(e.shiftKey && p ? p.anchor : at, at, hit.kind);
            drag = `point:${hit.kind}`;
            return;
        }
        if (entry) {
            commit(null);
            // (What was typed is asked about: the cell stays as it is.)
            if (entry) return;
        }
        focusGrid();
        if (edge) {
            beginResize(edge, e);
            return;
        }
        if (e.button === 0 && hit.kind === "cells" && onBorder(e)) {
            beginMove(e, hit);
            return;
        }
        if (button) {
            setSel(cellSel(button.r, button.c), false);
            // (After this click, which closes what is open.)
            setTimeout(() => openFilter(button));
            return;
        }
        // A right click inside the selection keeps it for the menu.
        if (e.button === 2 && inSel(hit)) return;
        const td = e.target.closest && e.target.closest("td");
        if (e.button === 0 && td && td.link && !e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey) {
            const press = (linkPress = { td, held: false });
            press.timer = setTimeout(() => {
                press.held = true;
                setSel(cellSel(td.r, td.c), false);
            }, 600);
            return;
        }
        if (e.shiftKey && sel && sel.kind === hit.kind && hit.kind !== "all") setSel({ kind: hit.kind, nr: sel.nr, nc: sel.nc, fr: hit.r, fc: hit.c, keep: true }, false);
        else if ((e.ctrlKey || e.metaKey) && e.button === 0 && sel && hit.kind !== "all" && sel.kind !== "all") {
            // Ctrl: one more area (Excel: up to the limit of its formulas; here 64).
            if (areas.length < 63) areas = allAreas();
            setSel({ kind: hit.kind, nr: hit.r, nc: hit.c, fr: hit.r, fc: hit.c, keep: true }, false);
        } else setSel({ kind: hit.kind, nr: hit.r, nc: hit.c, fr: hit.r, fc: hit.c }, false);
        if (e.button === 0 && hit.kind !== "all") drag = hit.kind;
    });
    document.addEventListener("mousemove", (e) => {
        if (resizing) {
            moveResize(e);
            return;
        }
        if (filling) {
            moveFill(e);
            return;
        }
        if (moving) {
            moveTo(e);
            return;
        }
        if (!drag) {
            hoverEdge(e);
            if (view) view.table.classList.toggle("mv", onBorder(e));
        }
        if (!drag || !sel) return;
        if (!(e.buttons & 1)) {
            drag = null;
            return;
        }
        if (drag.startsWith("point:")) {
            const kind = drag.slice(6);
            const hit = hitOf(document.elementFromPoint(e.clientX, e.clientY));
            const p = entry && entry.point;
            if (!p || !hit || hit.kind === "all" || (kind !== "cells" && hit.kind !== kind && hit.kind !== "cells")) return;
            if (kind === "cells" && hit.kind !== "cells") return;
            if (p.cur && p.cur[0] === hit.r && p.cur[1] === hit.c) return;
            pointTo(p.anchor, [hit.r, hit.c], kind);
            return;
        }
        const hit = hitOf(document.elementFromPoint(e.clientX, e.clientY));
        if (!hit || hit.kind === "all") return;
        // Along the headers, the cells under the mouse count by their row or column.
        if (drag !== "cells" && hit.kind !== drag && hit.kind !== "cells") return;
        if (drag === "cells" && hit.kind !== "cells") return;
        if (hit.r === sel.fr && hit.c === sel.fc) return;
        setSel({ kind: drag, nr: sel.nr, nc: sel.nc, fr: hit.r, fc: hit.c, keep: true }, false);
    });
    document.addEventListener("mouseup", (e) => {
        if (linkPress) {
            const press = linkPress;
            linkPress = null;
            clearTimeout(press.timer);
            const td = e.target.closest && e.target.closest("td");
            if (!press.held && td === press.td && e.button === 0) follow(td.link);
        }
        drag = null;
        if (resizing) endResize(e);
        if (filling) endFill();
        if (moving) endMove();
    });
    $("grid").addEventListener("dblclick", (e) => {
        const edge = edgeOf(e);
        if (edge) {
            autofit(edge);
            return;
        }
        if (filterButton(e)) return;
        const hit = hitOf(e.target);
        if (hit && hit.kind === "cells" && !entry) {
            // Run mode: `BeforeDoubleClick` first; the cell is typed into unless a handler cancels.
            if (runMode && view && sel) {
                postRun({ op: "doubleClick", sheet: view.sheet.name, range: address(sel.ar, sel.ac) }, (m) => {
                    if (!m.cancel && !entry) beginEntry("edit", null, "cell");
                });
                return;
            }
            beginEntry("edit", null, "cell");
        }
    });

