    // ---- shapes and pictures: put on the sheet (挿入 > 図), moved, sized, given a text and
    // deleted with the mouse and the keys as in Excel (`shape`, `picture` and `object` edits)

    // The shapes of 挿入 > 図形 as Excel's gallery groups them: [heading, [[kind, name, icon]]]
    // (the page's SHAPE_MENU: the icon the inside of an SVG of 20 × 20 drawn with lines).
    const SHAPE_GROUPS = (window.SHAPE_MENU || []).map(([ja, en, list]) => [T(ja, en), list.map(([kind, kja, ken, icon]) => [kind, T(kja, ken), icon])]);
    // The connectors (drawn as lines, from where the mouse goes down to where it goes up).
    const LINES = new Set(["line", "arrow", "doubleArrow", "elbowConnector", "elbowArrow", "elbowDoubleArrow", "curvedConnector", "curvedArrow", "curvedDoubleArrow"]);
    // The freeforms of 線, drawn point by point (`freeform` edits): 曲線 a curve through the points
    // clicked, フリーフォーム straight lines between them (a drag pulls out the handles of a curve,
    // as a pen draws Bézier curves), フリーハンド what is drawn with the mouse down.
    const FREEFORMS = new Set(["curve", "freeform", "scribble"]);
    // The size Excel 2021 gives a shape put with a click (a line goes across a square of 96).
    const clickSize = (kind) =>
        ({ textBox: [144, 36], verticalTextBox: [36, 144], triangle: [111.36, 96], rightArrow: [102.72, 50.88], leftArrow: [102.72, 50.88], upArrow: [50.88, 102.72], downArrow: [50.88, 102.72] })[kind] || [96, 96];
    // The shape being drawn: { kind, start: [x, y], ghost } (with the mouse down).
    let drawingShape = null;
    // An object being moved or sized: { obj, how: "move" | "n" | "ne" | ..., x, y (where the
    // mouse went down), box (the object's: x, y, w, h), ghost, now }.
    let objDrag = null;
    // A click that ends drawing or dragging is not one on the object or the cell under it.
    let swallowClick = false;
    // The mouse went down drawing: the click (and double-click) after it are not on what is
    // under it (another shape, a cell) either.
    let pressDrawing = false;
    // The objects that can be moved, sized and deleted here: not the controls (they are drawn
    // from the sheet's controls and their VML shapes too).
    // A form control too, by its shape (not an ActiveX control, nor an embedded object, which
    // have no macro).
    const isForm = (obj) => !!obj && obj.kind === "control" && obj.shapeId !== undefined && !!obj.onAction && obj.activex === undefined;
    // An ActiveX control of Microsoft Forms (one whose settings the page has).
    const isActiveX = (obj) => !!obj && obj.kind === "control" && obj.shapeId !== undefined && obj.activex !== undefined && !!obj.form;
    // A control: by its shape; its settings and place change, not its format.
    const isControl = (obj) => isForm(obj) || isActiveX(obj);
    const movable = (obj) => editable && !!obj && (isControl(obj) || (!!obj.name && obj.kind !== "control"));
    // How an edit names an object: a form control by its shape.
    const target = (obj) => (isControl(obj) ? { shape: obj.shapeId } : { name: obj.name });
    // What tells an object from the others after the page is drawn again.
    const keyOf = (obj) => (isControl(obj) ? `#${obj.shapeId}` : obj.name || "");

    // The form controls of 開発 > 挿入: [kind, name, icon (16 × 16)].
    const FORM_CONTROLS = [
        ["button", T("ボタン", "Button"), '<rect x="1.5" y="4" width="13" height="8" rx="1"/><path d="M4 10.5h8" stroke-opacity=".4"/>'],
        ["comboBox", T("コンボ ボックス", "Combo Box"), '<rect x="1.5" y="5" width="13" height="6"/><path d="M10.5 5v6M11.8 7.3l.7.9.7-.9"/>'],
        ["checkBox", T("チェック ボックス", "Check Box"), '<rect x="2.5" y="4.5" width="7" height="7"/><path d="m3.8 8 1.7 1.7 2.7-3.4"/><path d="M11 8h3.5" stroke-opacity=".5"/>'],
        ["spinner", T("スピン ボタン", "Spin Button"), '<rect x="5" y="1.5" width="6" height="13"/><path d="M5 8h6M6.8 5.3 8 4l1.2 1.3M6.8 10.7 8 12l1.2-1.3"/>'],
        ["listBox", T("リスト ボックス", "List Box"), '<rect x="1.5" y="2.5" width="13" height="11"/><path d="M3.5 5.5h6M3.5 8h6M3.5 10.5h6M11 2.5v11"/>'],
        ["optionButton", T("オプション ボタン", "Option Button"), '<circle cx="6" cy="8" r="3.5"/><circle cx="6" cy="8" r="1.3" fill="currentColor"/><path d="M11 8h3.5" stroke-opacity=".5"/>'],
        ["groupBox", T("グループ ボックス", "Group Box"), '<path d="M5 3.5H1.5v10h13v-10H11"/><path d="M6 3.5h4" stroke-opacity=".5"/>'],
        ["label", T("ラベル", "Label"), '<text x="2" y="12" font-size="10" stroke="none" fill="currentColor" font-family="sans-serif">Aa</text>'],
        ["scrollBar", T("スクロール バー", "Scroll Bar"), '<rect x="1.5" y="5" width="13" height="6"/><path d="M4 5v6M12 5v6M6.5 7h3v2h-3z"/>'],
    ];
    // The ActiveX controls (Microsoft Forms 2.0) of 開発 > 挿入, in Excel's order: [kind, name,
    // icon (16 × 16)]. Their events are then handled in the sheet's file (`@on`).
    const ACTIVEX_CONTROLS = [
        ["commandButton", T("コマンド ボタン", "Command Button"), '<rect x="1.5" y="4" width="13" height="8" rx="1"/><path d="M4 10.5h8" stroke-opacity=".4"/>'],
        ["comboBox", T("コンボ ボックス", "Combo Box"), '<rect x="1.5" y="5" width="13" height="6"/><path d="M10.5 5v6M11.8 7.3l.7.9.7-.9"/>'],
        ["checkBox", T("チェック ボックス", "Check Box"), '<rect x="2.5" y="4.5" width="7" height="7"/><path d="m3.8 8 1.7 1.7 2.7-3.4"/><path d="M11 8h3.5" stroke-opacity=".5"/>'],
        ["listBox", T("リスト ボックス", "List Box"), '<rect x="1.5" y="2.5" width="13" height="11"/><path d="M3.5 5.5h6M3.5 8h6M3.5 10.5h6M11 2.5v11"/>'],
        ["textBox", T("テキスト ボックス", "Text Box"), '<rect x="1.5" y="4.5" width="13" height="7"/><path d="M4 6.5v3"/>'],
        ["scrollBar", T("スクロール バー", "Scroll Bar"), '<rect x="1.5" y="5" width="13" height="6"/><path d="M4 5v6M12 5v6M6.5 7h3v2h-3z"/>'],
        ["spinButton", T("スピン ボタン", "Spin Button"), '<rect x="5" y="1.5" width="6" height="13"/><path d="M5 8h6M6.8 5.3 8 4l1.2 1.3M6.8 10.7 8 12l1.2-1.3"/>'],
        ["optionButton", T("オプション ボタン", "Option Button"), '<circle cx="6" cy="8" r="3.5"/><circle cx="6" cy="8" r="1.3" fill="currentColor"/><path d="M11 8h3.5" stroke-opacity=".5"/>'],
        ["label", T("ラベル", "Label"), '<text x="2" y="12" font-size="10" stroke="none" fill="currentColor" font-family="sans-serif">A</text>'],
        ["toggleButton", T("トグル ボタン", "Toggle Button"), '<rect x="1.5" y="4" width="13" height="8" rx="1"/><rect x="3.5" y="6" width="9" height="4" fill="currentColor" fill-opacity=".35" stroke="none"/>'],
    ];
    // What is drawn: `control:<kind>` a form control, `activeX:<kind>` an ActiveX control.
    const isControlKind = (kind) => kind.startsWith("control:") || kind.startsWith("activeX:");

    // A point of the sheet (px at 100% from the top left of the grid, as the objects are placed).
    function sheetPoint(e) {
        const r = view.wrap.getBoundingClientRect();
        const z = Z();
        return [(e.clientX - r.left) / z, (e.clientY - r.top) / z];
    }
    // The drawn column (row) a point is in: the last whose start is not after it.
    function lineAt(list, start, x) {
        let [lo, hi, best] = [0, list.length - 1, list.length ? list[0] : 0];
        while (lo <= hi) {
            const mid = (lo + hi) >> 1;
            if (start(list[mid]) <= x) {
                best = list[mid];
                lo = mid + 1;
            } else hi = mid - 1;
        }
        return best;
    }
    // Where a point of the sheet is for an edit: the cell, and the pixels right of and below its
    // top left corner (the columns are drawn twice as wide while formulas are shown).
    function anchorOf(x, y) {
        const v = view;
        const c = lineAt(v.cols, (i) => columnLeft(v, i), x);
        const r = lineAt(v.rowNumbers(), (i) => rowTop(v, i), y);
        const round = (n) => Math.round(n * 100) / 100;
        return { at: address(r, c), dx: round(Math.max(0, x - columnLeft(v, c)) / (formulas ? 2 : 1)), dy: round(Math.max(0, y - rowTop(v, r))) };
    }
    // After the page is drawn again: the object the edit made or changed is selected.
    // `key`: the object's (`keyOf`), or null for the one the edit adds. (One of several
    // selected: all of them stay selected.)
    function pickAfter(key) {
        if (!view) return;
        const all = selectedObjects().map(keyOf);
        const keys = key ? (all.includes(key) ? all : [key]) : null;
        remember({ pickObj: { sheet: view.sheet.name, keys, before: key ? null : (view.sheet.objects || []).map(keyOf) } });
    }
    function pickObject(v) {
        const p = saved.pickObj;
        if (!p) return;
        remember({ pickObj: null });
        if (p.sheet !== v.sheet.name) return;
        const objects = v.sheet.objects || [];
        const keys = p.keys || (p.key ? [p.key] : null);
        const found = keys ? keys.map((k) => objects.find((o) => keyOf(o) === k)).filter((o) => o && o.box) : [objects.find((o) => keyOf(o) && !(p.before || []).includes(keyOf(o)))].filter((o) => o && o.box);
        if (!found.length) return;
        // (The one selected last is selected again last; the selection pane's current row
        // stays.)
        const rest = found.slice(1);
        listPicking = true;
        try {
            rest.forEach((obj, i) => selectObject(obj.box, obj, i > 0));
            selectObject(found[0].box, found[0], rest.length > 0);
        } finally {
            listPicking = false;
        }
        // (Being cropped: it goes on.)
        if (p.crop && !rest.length) cropPicture(found[0]);
        // (Its points being edited: the edit goes on, the point selected still so.)
        if (p.points !== undefined && !rest.length) {
            editPoints(found[0]);
            const there = (q) => !!q && !!pointsEdit.paths[q[0]] && !!pointsEdit.paths[q[0]].segs[q[1]] && pointsEdit.paths[q[0]].segs[q[1]].op !== "Z";
            if (pointsEdit && there(p.points)) {
                pointsEdit.sel = p.points;
                pointsEdit.more = (p.more || []).filter(there);
                pointsEdit.kinds = p.kinds || {};
                unmark(found[0].box);
                mark(found[0].box, found[0]);
            }
        }
    }

    function startDrawing(kind) {
        if (!editable || busy || !view) return;
        if (entry) commit(null);
        drawingShape = { kind };
        document.body.classList.add("drawing");
        // Drawn in the colors of the shape it puts (those of the workbook's theme).
        const colors = (data && data.newShape) || {};
        for (const [name, value] of [["--new-fill", colors.fill], ["--new-line", colors.line], ["--new-conn", colors.connector]]) if (value) document.body.style.setProperty(name, value);
        loadPreviews();
        const hint = {
            curve: T("曲線: 曲線が通る点をクリックしていきます（ダブルクリックか Enter で終わり、始点をクリックすると閉じた図形。Ctrl+Z で点を 1 つ戻し、Ctrl+Y でやり直し。Esc で取り消し）", "Curve: click the points it goes through (double-click or Enter to end, click the first point to close it; Ctrl+Z takes back a point, Ctrl+Y puts it again; Esc to cancel)"),
            freeform: T("フリーフォーム: クリックで直線の角を、ドラッグでハンドルを引き出して曲線を描きます（Shift で 45° ごと。ダブルクリックか Enter で終わり、始点をクリックすると閉じた図形。Ctrl+Z で点を 1 つ戻し、Ctrl+Y でやり直し。Esc で取り消し）", "Freeform: click for the corners of straight lines, drag to pull out the handles of a curve (Shift: by 45°; double-click or Enter to end, click the first point to close it; Ctrl+Z takes back a point, Ctrl+Y puts it again; Esc to cancel)"),
            scribble: T("フリーハンド: ドラッグして描きます（始点に戻ると閉じた図形。Esc で取り消し）", "Scribble: drag to draw (back at the first point it is closed; Esc to cancel)"),
        }[kind];
        showError(hint || T(`${shapeName(kind)}: シートをドラッグして描きます（クリックすると既定の大きさ。Esc で取り消し）`, `${shapeName(kind)}: drag on the sheet to draw it (click for the default size, Esc to cancel)`));
        $("error").classList.add("hint");
    }
    function stopDrawing() {
        if (drawingShape && drawingShape.ghost) drawingShape.ghost.remove();
        drawingShape = null;
        document.body.classList.remove("drawing");
        const hint = $("error");
        if (hint && hint.classList.contains("hint")) {
            hint.hidden = true;
            hint.classList.remove("hint");
        }
    }
    function shapeName(kind) {
        if (kind.startsWith("activeX:")) return T(`${(ACTIVEX_CONTROLS.find((c) => `activeX:${c[0]}` === kind) || [, kind])[1]}（ActiveX コントロール）`, `${(ACTIVEX_CONTROLS.find((c) => `activeX:${c[0]}` === kind) || [, kind])[1]} (ActiveX control)`);
        if (isControlKind(kind)) return (FORM_CONTROLS.find((c) => `control:${c[0]}` === kind) || [, kind])[1];
        for (const [, list] of SHAPE_GROUPS) for (const [k, name] of list) if (k === kind) return name;
        return kind;
    }
    // The definitions of the preset shapes (the page's SHAPE_PREVIEWS: adjust values, guides and
    // paths, compressed), read when a shape is first drawn; null until then, and where the
    // browser cannot read them (a dashed box is drawn then).
    let previewDefs = null;
    let previewLoad = null;
    function loadPreviews() {
        if (previewLoad) return previewLoad;
        previewLoad = (async () => {
            if (!window.SHAPE_PREVIEWS || typeof DecompressionStream !== "function") return;
            const bytes = Uint8Array.from(atob(window.SHAPE_PREVIEWS), (c) => c.charCodeAt(0));
            const text = await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate"))).text();
            previewDefs = JSON.parse(text);
        })().catch(() => {});
        return previewLoad;
    }
    // The preset a kind is drawn with while it is put (the text boxes a rectangle, the
    // connectors theirs); null for what has none (a control).
    function previewOf(kind) {
        if (!previewDefs || isControlKind(kind)) return null;
        const prst =
            { textBox: "rect", verticalTextBox: "rect", arrow: "straightConnector1", doubleArrow: "straightConnector1", elbowConnector: "bentConnector3", elbowArrow: "bentConnector3", elbowDoubleArrow: "bentConnector3", curvedConnector: "curvedConnector3", curvedArrow: "curvedConnector3", curvedDoubleArrow: "curvedConnector3" }[kind] || kind;
        return previewDefs[prst] || null;
    }
    // Where the object will be: the shape itself, see-through, as Excel draws one being put (a
    // line from where the mouse went down to where it is); else a dashed box (with a line across,
    // for a line).
    function ghostAt(g, x0, y0, x1, y1, line) {
        const [x, y, w, h] = [Math.min(x0, x1), Math.min(y0, y1), Math.abs(x1 - x0), Math.abs(y1 - y0)];
        Object.assign(g.style, { left: `${x}px`, top: `${y}px`, width: `${w}px`, height: `${h}px` });
        if (g.ctl) {
            const html = controlPreview(g.ctl, w, h);
            if (g.html !== html) g.innerHTML = g.html = html;
            return;
        }
        if (g.def) {
            const def = g.def;
            const adj = adjustValues(def);
            // (A line drawn right to left, bottom to top: flipped, as it is put.)
            const [fx, fy] = line ? [x1 < x0, y1 < y0] : [false, false];
            const flip = fx || fy ? ` transform="translate(${fx ? w : 0} ${fy ? h : 0}) scale(${fx ? -1 : 1} ${fy ? -1 : 1})"` : "";
            const paths = def.path.map((p) => `<path class="${line || p.fill === "none" ? "line" : "fill"}" d="${shapeOutline({ ...def, path: [p] }, adj, w, h)}"/>`).join("");
            g.innerHTML = `<svg width="${w}" height="${h}"><g${flip}>${paths}</g></svg>`;
            return;
        }
        if (line) {
            const down = (x1 >= x0) === (y1 >= y0);
            g.innerHTML = `<svg width="${w + 2}" height="${h + 2}"><line x1="1" y1="${down ? 1 : h + 1}" x2="${w + 1}" y2="${down ? h + 1 : 1}"/></svg>`;
        }
    }
    function makeGhost(line, kind) {
        if (kind && isControlKind(kind)) {
            const g = view.layer.appendChild(el("div", "objghost ctlghost"));
            g.ctl = kind;
            return g;
        }
        const def = kind ? previewOf(kind) : null;
        const g = view.layer.appendChild(el("div", `objghost${def ? " preview" : line ? " line" : ""}${def && line ? " conn" : ""}`));
        g.def = def;
        return g;
    }
    // A control as it is drawn when it is put (`control:<kind>`, `activeX:<kind>`) at w × h (px):
    // the HTML of the sheet's controls (`controls.rs`), with the caption Excel gives it.
    function controlPreview(drawn, w, h) {
        const [how, kind] = drawn.split(":");
        const ax = how === "activeX";
        const arrow = (dir) => `<span class="btn"><svg viewBox="0 0 10 10"><path d="${{ up: "M2 7h6L5 3z", down: "M2 4h6L5 8z", left: "M7 2v6L3 5z", right: "M4 2v6l4-3z" }[dir]}"/></svg></span>`;
        const across = w > h;
        const font = ax ? "font-size:9pt;" : "";
        const label = (ja, en) => (ax ? en : T(ja, en));
        switch (kind) {
            case "button":
            case "commandButton":
                return `<div class="ctl button${ax ? "" : " form"}" style="justify-content:center;align-items:center;text-align:center;${font}"><span>${label("ボタン", ax ? "CommandButton1" : "Button")}</span></div>`;
            case "toggleButton":
                return `<div class="ctl button" style="justify-content:center;align-items:center;text-align:center;${font}"><span>ToggleButton1</span></div>`;
            case "checkBox":
            case "optionButton": {
                const round = kind === "optionButton";
                const name = round ? label("オプション", ax ? "OptionButton1" : "Option Button") : label("チェック", ax ? "CheckBox1" : "Check Box");
                return `<div class="ctl check${ax ? " flat" : " form"}" style="justify-content:flex-start;align-items:center;text-align:left;${font}"><span class="${round ? "radio" : "box"}"></span><span class="label">${name}</span></div>`;
            }
            case "label":
                return `<div class="ctl label" style="justify-content:flex-start;align-items:flex-start;text-align:left;${font}"><span>${label("ラベル", ax ? "Label1" : "Label")}</span></div>`;
            case "groupBox":
                return `<div class="ctl gbox"><i class="frame"></i><span class="label">${label("グループ", "Group Box")}</span></div>`;
            case "textBox":
                return `<div class="ctl edit" style="${font}"><span></span></div>`;
            case "comboBox":
                return `<div class="ctl drop${ax ? "" : " form"}" style="${font}"><span class="value"></span>${arrow("down")}</div>`;
            case "listBox":
                return `<div class="ctl list" style="${font}"></div>`;
            case "spinner":
            case "spinButton":
                return ax && across ? `<div class="ctl spin h">${arrow("left")}${arrow("right")}</div>` : `<div class="ctl spin v">${arrow("up")}${arrow("down")}</div>`;
            case "scrollBar":
                return across ? `<div class="ctl scroll h">${arrow("left")}<span class="track"><i class="thumb" style="--at:0"></i></span>${arrow("right")}</div>` : `<div class="ctl scroll v">${arrow("up")}<span class="track"><i class="thumb" style="--at:0"></i></span>${arrow("down")}</div>`;
        }
        return "";
    }

    // The mouse on the grid while a shape is drawn, or on a selected object's handles.
    $("grid").addEventListener(
        "mousedown",
        (e) => {
            if (!drawingShape || !view) return;
            e.preventDefault();
            e.stopPropagation();
            pressDrawing = true;
            if (e.button !== 0) {
                // (Its menu is not that of the object or the cell under it.)
                swallowClick = true;
                stopDrawing();
                return;
            }
            const [x, y] = sheetPoint(e);
            if (FREEFORMS.has(drawingShape.kind)) {
                freeformDown(drawingShape, x, y, e.detail);
                return;
            }
            drawingShape.start = [x, y];
            drawingShape.now = [x, y];
            drawingShape.ghost = makeGhost(LINES.has(drawingShape.kind), drawingShape.kind);
            ghostAt(drawingShape.ghost, x, y, x, y, LINES.has(drawingShape.kind));
        },
        true,
    );
    for (const type of ["click", "dblclick", "contextmenu"])
        $("grid").addEventListener(
            type,
            (e) => {
                if (!swallowClick && !drawingShape) return;
                e.preventDefault();
                e.stopPropagation();
            },
            true,
        );
    document.addEventListener("mousemove", (e) => {
        if (drawingShape && drawingShape.points) {
            freeformMove(drawingShape, ...sheetPoint(e), e.shiftKey);
            return;
        }
        if (drawingShape && drawingShape.start) {
            let [x, y] = sheetPoint(e);
            const [x0, y0] = drawingShape.start;
            // Shift: as wide as it is high (a line: across, down, or at 45°).
            if (e.shiftKey) {
                const [w, h] = [Math.abs(x - x0), Math.abs(y - y0)];
                if (LINES.has(drawingShape.kind) && (w < h / 2 || h < w / 2)) {
                    if (w < h) x = x0;
                    else y = y0;
                } else {
                    const d = Math.max(w, h);
                    x = x0 + Math.sign(x - x0 || 1) * d;
                    y = y0 + Math.sign(y - y0 || 1) * d;
                }
            }
            drawingShape.now = [x, y];
            ghostAt(drawingShape.ghost, x0, y0, x, y, LINES.has(drawingShape.kind));
            return;
        }
        if (objDrag) dragObject(e);
    });
    document.addEventListener("mouseup", (e) => {
        if (pressDrawing) {
            pressDrawing = false;
            swallowClick = true;
            setTimeout(() => (swallowClick = false));
        }
        if (drawingShape && drawingShape.points) {
            freeformUp(drawingShape);
            return;
        }
        if (drawingShape && drawingShape.start) {
            const d = drawingShape;
            stopDrawing();
            swallowClick = true;
            setTimeout(() => (swallowClick = false));
            let [x0, y0] = d.start;
            let [x1, y1] = d.now;
            // A click: the shape's size from there.
            if (Math.abs(x1 - x0) < 3 && Math.abs(y1 - y0) < 3) {
                // A control put with a click: the size Excel gives it.
                if (isControlKind(d.kind)) {
                    putControl(d.kind, x0, y0, null);
                    return;
                }
                [x1, y1] = [x0 + clickSize(d.kind)[0], y0 + clickSize(d.kind)[1]];
            }
            putShape(d.kind, x0, y0, x1, y1);
            return;
        }
        if (objDrag) endObjectDrag();
    });

    // ---- 曲線, フリーフォーム, フリーハンド: `d.points` (those fixed), `d.now` (where the mouse is:
    // the next point of a curve or a freeform), `d.down` (the mouse down: drawing freely, or
    // pulling out a handle). フリーフォーム is drawn as a pen draws: its points `{ p, in, out }`
    // (the point and the handles of the curves into it and out of it; none for a corner), a
    // drag pulling out both handles of the point it began at. Ctrl+Z takes the last point back
    // (`d.undone`), Ctrl+Y puts it again.
    // How near the first point a click (or the end of a scribble) closes the shape (px on the screen).
    const CLOSE_PX = 6;
    const isPen = (d) => d.kind === "freeform";
    const pointOf = (d, q) => (isPen(d) ? q.p : q);
    function nearFirst(d, x, y) {
        const [x0, y0] = pointOf(d, d.points[0]);
        return d.points.length >= 3 && Math.hypot(x - x0, y - y0) * Z() <= CLOSE_PX;
    }
    function freeGhost(d) {
        d.ghost = view.layer.appendChild(el("div", "objghost free"));
        d.ghost.innerHTML = '<svg width="1" height="1"><path/></svg><svg class="pen" width="1" height="1"><path/><g></g></svg>';
    }
    function freeformDown(d, x, y, clicks) {
        const point = (q) => (isPen(d) ? { p: q, in: null, out: null } : q);
        if (!d.points || !d.points.length) {
            d.points = [point([x, y])];
            d.now = [x, y];
            if (!d.ghost) freeGhost(d);
        } else if (clicks >= 2) {
            // A double-click: the end (the point of its first click is there already).
            finishFreeform(false);
            return;
        } else if (nearFirst(d, x, y)) {
            finishFreeform(true);
            return;
        } else {
            d.points.push(point([x, y]));
            d.now = [x, y];
        }
        d.undone = [];
        d.down = d.kind !== "curve";
        drawFreeform(d);
    }
    function freeformMove(d, x, y, shift) {
        d.now = [x, y];
        if (d.down && isPen(d)) {
            // The handles of the point: the one out of it where the mouse is, the one into it
            // opposite (Shift: at 45° steps).
            const a = d.points[d.points.length - 1];
            let [dx, dy] = [x - a.p[0], y - a.p[1]];
            if (shift) {
                const [len, t] = [Math.hypot(dx, dy), Math.round(Math.atan2(dy, dx) / (Math.PI / 4)) * (Math.PI / 4)];
                [dx, dy] = [len * Math.cos(t), len * Math.sin(t)];
            }
            if (Math.hypot(dx, dy) * Z() >= 3) {
                a.out = [a.p[0] + dx, a.p[1] + dy];
                a.in = [a.p[0] - dx, a.p[1] - dy];
            } else a.in = a.out = null;
        } else if (d.down) {
            // Drawn freely: a point every few pixels on the screen.
            const last = d.points[d.points.length - 1];
            if (Math.hypot(x - last[0], y - last[1]) * Z() >= 3) d.points.push([x, y]);
        }
        drawFreeform(d);
    }
    function freeformUp(d) {
        if (!d.down) return;
        d.down = false;
        if (d.kind === "scribble") {
            const [x, y] = d.points[d.points.length - 1];
            finishFreeform(d.points.length > 3 && nearFirst(d, x, y));
        } else drawFreeform(d);
    }
    // Ctrl+Z (`redo`: Ctrl+Y) while a curve or a freeform is drawn: its last point taken back
    // (put again).
    function freeformHistory(redo) {
        const d = drawingShape;
        if (!d || d.down || !FREEFORMS.has(d.kind) || d.kind === "scribble") return;
        if (redo) {
            if (!d.undone || !d.undone.length) return;
            if (!d.points) d.points = [];
            d.points.push(d.undone.pop());
            if (!d.ghost) freeGhost(d);
        } else {
            if (!d.points || !d.points.length) return;
            (d.undone || (d.undone = [])).push(d.points.pop());
        }
        if (d.points.length) drawFreeform(d);
        else {
            // (None left: drawn again from the next click.)
            d.points = null;
            if (d.ghost) d.ghost.remove();
            d.ghost = null;
        }
    }
    // The points of the shape so far (with where the mouse is, the next point).
    function freeformPoints(d) {
        const all = d.kind === "scribble" || d.down ? d.points.slice() : [...d.points, d.now];
        // (Not the same point twice in a row: a double-click's.)
        return all.filter((p, i) => i === 0 || p[0] !== all[i - 1][0] || p[1] !== all[i - 1][1]);
    }
    // A path through `pts`: straight, or a curve through them (as the freeform's edit draws it).
    function freeformPath(pts, smooth, closed) {
        const n = pts.length;
        const f = (v) => Math.round(v * 100) / 100;
        let d = `M${f(pts[0][0])} ${f(pts[0][1])}`;
        if (!smooth) for (const [x, y] of pts.slice(1)) d += `L${f(x)} ${f(y)}`;
        else {
            const at = (i) => pts[closed ? (i + n) % n : Math.max(0, Math.min(n - 1, i))];
            for (let i = 0; i < (closed ? n : n - 1); i++) {
                const [p0, p1, p2, p3] = [at(i - 1), at(i), at(i + 1), at(i + 2)];
                d += `C${f(p1[0] + (p2[0] - p0[0]) / 6)} ${f(p1[1] + (p2[1] - p0[1]) / 6)} ${f(p2[0] - (p3[0] - p1[0]) / 6)} ${f(p2[1] - (p3[1] - p1[1]) / 6)} ${f(p2[0])} ${f(p2[1])}`;
            }
        }
        return closed ? `${d}Z` : d;
    }
    // The segments of a pen's points (as 頂点の編集 has them: `{ op, pts }`): a curve where one
    // of its ends has a handle, else a line; closed back to the first point.
    function penSegs(list, closed) {
        const join = (a, b) => (a.out || b.in ? { op: "C", pts: [(a.out || a.p).slice(), (b.in || b.p).slice(), b.p.slice()] } : { op: "L", pts: [b.p.slice()] });
        const segs = [{ op: "M", pts: [list[0].p.slice()] }];
        for (let i = 1; i < list.length; i++) segs.push(join(list[i - 1], list[i]));
        if (closed && list.length > 2) segs.push(join(list[list.length - 1], list[0]), { op: "Z", pts: [] });
        return segs;
    }
    function drawFreeform(d) {
        const [line, pen] = d.ghost.querySelectorAll("svg");
        if (!isPen(d)) {
            line.querySelector("path").setAttribute("d", freeformPath(freeformPoints(d), d.kind === "curve", false));
            return;
        }
        // (The next one to where the mouse is, as it will go from the last point's handle.)
        const list = d.down ? d.points : [...d.points, { p: d.now, in: null, out: null }];
        line.querySelector("path").setAttribute("d", pointsPath([{ segs: penSegs(list, false) }]));
        // The handles of the last point, and its points.
        const a = d.points[d.points.length - 1];
        const f = (v) => Math.round(v * 100) / 100;
        let lines = "";
        let dots = "";
        for (const h of [a.in, a.out]) {
            if (!h) continue;
            lines += `M${f(a.p[0])} ${f(a.p[1])}L${f(h[0])} ${f(h[1])}`;
            dots += `<circle class="handle" cx="${f(h[0])}" cy="${f(h[1])}"/>`;
        }
        for (const q of d.points) dots += `<rect class="${q === a ? "last" : ""}" x="${f(q.p[0])}" y="${f(q.p[1])}"/>`;
        pen.querySelector("path").setAttribute("d", lines);
        pen.querySelector("g").innerHTML = dots;
    }
    // The freeform drawn put on the sheet: in the box of its points, `closed` (filled) or a line.
    function finishFreeform(closed) {
        const d = drawingShape;
        if (!d || !d.points) return;
        if (isPen(d)) return finishPen(d, closed);
        const pts = d.kind === "scribble" || d.down ? d.points : d.points.filter((p, i, all) => i === 0 || p[0] !== all[i - 1][0] || p[1] !== all[i - 1][1]);
        stopDrawing();
        swallowClick = true;
        setTimeout(() => (swallowClick = false));
        if (pts.length < 2) return;
        const [x0, y0] = [Math.min(...pts.map((p) => p[0])), Math.min(...pts.map((p) => p[1]))];
        const round = (v) => Math.round(v * 100) / 100;
        const points = pts.map(([x, y]) => [round(x - x0), round(y - y0)]);
        const [w, h] = [Math.max(...points.map((p) => p[0])), Math.max(...points.map((p) => p[1]))];
        if (w < 1 && h < 1) return;
        pickAfter(null);
        postEdit([{ op: "shape", sheet: view.sheet.name, shape: "freeform", ...anchorOf(x0, y0), width: Math.max(1, Math.round(w)), height: Math.max(1, Math.round(h)), points, closed, smooth: d.kind === "curve" }]);
    }
    // A pen's freeform put: straight, by its points; with curves, by its paths too (in the box
    // of its outline, as 頂点の編集 puts one).
    function finishPen(d, closed) {
        const list = d.points.filter((a, i, all) => i === 0 || a.in || a.out || a.p[0] !== all[i - 1].p[0] || a.p[1] !== all[i - 1].p[1]);
        stopDrawing();
        swallowClick = true;
        setTimeout(() => (swallowClick = false));
        if (list.length < 2) return;
        const segs = penSegs(list, closed);
        const [b0, b1] = outlineBox([{ segs }]);
        const [x0, y0] = [Math.max(0, b0[0]), Math.max(0, b0[1])];
        const [w, h] = [b1[0] - x0, b1[1] - y0];
        if (w < 1 && h < 1) return;
        const r = (v) => Math.round(v * 100) / 100;
        const at = ([x, y]) => [r(Math.max(0, x - x0)), r(Math.max(0, y - y0))];
        const op = { op: "shape", sheet: view.sheet.name, shape: "freeform", ...anchorOf(x0, y0), width: Math.max(1, Math.round(w)), height: Math.max(1, Math.round(h)), points: list.map((a) => at(a.p)), closed, smooth: false };
        if (segs.some((s) => s.op === "C")) {
            const [pw, ph] = [Math.max(1, Math.round(w)), Math.max(1, Math.round(h))];
            op.paths = [{ w: pw, h: ph, c: segs.map((s) => [s.op, ...s.pts.flatMap(([x, y]) => [r(x - x0), r(y - y0)])]) }];
        }
        pickAfter(null);
        postEdit([op]);
    }
    // The box of the outline of paths (`{ segs }`): [[left, top], [right, bottom]].
    function outlineBox(paths) {
        let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity];
        const take = ([x, y]) => {
            [x0, y0, x1, y1] = [Math.min(x0, x), Math.min(y0, y), Math.max(x1, x), Math.max(y1, y)];
        };
        for (const path of paths) {
            let from = null;
            for (const seg of path.segs) {
                if (seg.op === "C") for (let k = 1; k <= 24; k++) take(bezierAt(from, ...seg.pts, k / 24));
                else if (seg.op !== "Z") take(segEnd(seg));
                if (seg.op !== "Z") from = segEnd(seg);
            }
        }
        return [
            [x0, y0],
            [x1, y1],
        ];
    }

    // ---- 頂点の編集: the points of a freeform (`obj.freeform`: its paths, in the units of each
    // path's box) dragged, its curves' control points with them, points added and deleted (Ctrl+
    // click, or the menu), as Excel edits them. `pointsEdit`: { obj, paths: [{ fill, stroke, segs:
    // [{ op: "M" | "L" | "C" | "Z", pts: [[x, y], ...] (px of the shape's box) }] }], sel: [path,
    // seg] (the point selected, whose handles are shown), more: [[path, seg]] (the others
    // selected with Shift: moved, deleted and lined up with it), kinds: { "path:seg": kind } (the
    // kind a point was given: "anchor", "smooth", "corner") }. Each change is put at once (and
    // undone one by one, the edit going on); the edit goes on after it.
    const canEditPoints = (obj) => !!obj && !!obj.freeform && movable(obj) && !obj.rot;
    function editPoints(obj) {
        if (!canEditPoints(obj) || !obj.box || !editable || busy) return;
        if (!isSelected(obj) || others.length) selectObject(obj.box, obj);
        const [w, h] = [obj.box.offsetWidth, obj.box.offsetHeight];
        const flip = ([x, y]) => [obj.flipH ? w - x : x, obj.flipV ? h - y : y];
        const paths = obj.freeform.map((p) => {
            const [sx, sy] = [w / (p.w || w * EMU_PX), h / (p.h || h * EMU_PX)];
            const segs = p.c.map(([op, ...n]) => {
                const pts = [];
                for (let i = 0; i + 1 < n.length; i += 2) pts.push(flip([n[i] * sx, n[i + 1] * sy]));
                return { op, pts };
            });
            return { fill: p.fill, stroke: p.stroke, segs };
        });
        pointsEdit = { obj, paths, sel: null, more: [], kinds: {} };
        unmark(obj.box);
        mark(obj.box, obj);
    }
    // The points selected: the one whose handles are shown first.
    const samePoint = (a, b) => !!a && !!b && a[0] === b[0] && a[1] === b[1];
    function selectedPoints() {
        const pe = pointsEdit;
        if (!pe || !pe.sel) return [];
        return [pe.sel, ...pe.more.filter((q) => !samePoint(q, pe.sel))];
    }
    // The kind of a point: アンカーポイント (no handles: the lines and curves meet at it),
    // スムーズポイント (its handles on one line: the curve goes smoothly through it), コーナー
    // ポイント (its handles each its own way). As it was given, else as its handles are.
    function pointKind(p, i) {
        const pe = pointsEdit;
        const path = pe.paths[p];
        const at = segEnd(path.segs[i]);
        const hs = controlsOf(path, i)
            .map(([s, k]) => path.segs[s].pts[k])
            .filter((c) => Math.hypot(c[0] - at[0], c[1] - at[1]) > 0.5);
        if (!hs.length) return "anchor";
        const given = pe.kinds[`${p}:${i}`];
        if (given === "smooth" || given === "corner") return given;
        if (hs.length < 2) return "corner";
        const [a, b] = hs.map((c) => [c[0] - at[0], c[1] - at[1]]);
        const cross = (a[0] * b[1] - a[1] * b[0]) / (Math.hypot(...a) * Math.hypot(...b));
        return Math.abs(cross) < 0.02 && a[0] * b[0] + a[1] * b[1] < 0 ? "smooth" : "corner";
    }
    // The segments into and out of a point (-1: none, or a line it cannot curve: a path's close).
    function sidesOf(path, i) {
        const segs = path.segs;
        const shut = closing(path);
        const into = i === 0 ? shut : i;
        const out = segs[i + 1] && segs[i + 1].op !== "Z" ? i + 1 : -1;
        return [into, out];
    }
    // The points given a kind: アンカーポイント without handles (a curve with none left a line),
    // スムーズポイント its handles on the line across it (as long as they were, else a third of
    // the way to the points before and after), コーナーポイント handles toward the points before
    // and after (those it has kept).
    function setPointKind(list, kind) {
        const pe = pointsEdit;
        const sub = (a, b) => [a[0] - b[0], a[1] - b[1]];
        const unit = (v) => {
            const n = Math.hypot(...v);
            return n > 1e-9 ? [v[0] / n, v[1] / n] : null;
        };
        for (const [p, i] of list) {
            const path = pe.paths[p];
            const segs = path.segs;
            const at = segEnd(segs[i]).slice();
            const [into, out] = sidesOf(path, i);
            const startOf = (s) => segEnd(segs[s - 1]);
            pe.kinds[`${p}:${i}`] = kind;
            if (kind === "anchor") {
                if (into >= 0 && segs[into].op === "C") segs[into].pts[1] = at.slice();
                if (out >= 0 && segs[out].op === "C") segs[out].pts[0] = at.slice();
                // (A curve without handles at either end: a line.)
                for (const s of [into, out]) {
                    if (s < 0 || segs[s].op !== "C") continue;
                    const [c1, c2, end] = segs[s].pts;
                    const from = startOf(s);
                    if (samePoint(c1, from) && samePoint(c2, end)) segs[s] = { op: "L", pts: [end] };
                }
                continue;
            }
            const prev = into >= 0 ? startOf(into) : null;
            const next = out >= 0 ? segEnd(segs[out]) : null;
            const hIn = into >= 0 && segs[into].op === "C" ? segs[into].pts[1] : null;
            const hOut = out >= 0 && segs[out].op === "C" ? segs[out].pts[0] : null;
            const len = (h, far) => (h && Math.hypot(...sub(h, at)) > 0.5 ? Math.hypot(...sub(h, at)) : far ? Math.hypot(...sub(far, at)) / 3 : 0);
            const [lenIn, lenOut] = [len(hIn, prev), len(hOut, next)];
            let [dirIn, dirOut] = [null, null];
            if (kind === "smooth") {
                // Along the handles it has, else the line from the point before to the next.
                const across = unit(hIn && hOut && lenIn > 0.5 && lenOut > 0.5 && Math.hypot(...sub(hIn, at)) > 0.5 && Math.hypot(...sub(hOut, at)) > 0.5 ? sub(hOut, hIn) : sub(next || at, prev || at));
                if (!across) continue;
                [dirIn, dirOut] = [[-across[0], -across[1]], across];
            } else {
                const keep = (h) => (h && Math.hypot(...sub(h, at)) > 0.5 ? unit(sub(h, at)) : null);
                dirIn = keep(hIn) || (prev && unit(sub(prev, at)));
                dirOut = keep(hOut) || (next && unit(sub(next, at)));
            }
            if (into >= 0 && dirIn && lenIn > 0) {
                if (segs[into].op === "L") segs[into] = { op: "C", pts: [startOf(into).slice(), at.slice(), at.slice()] };
                segs[into].pts[1] = [at[0] + dirIn[0] * lenIn, at[1] + dirIn[1] * lenIn];
            }
            if (out >= 0 && dirOut && lenOut > 0) {
                if (segs[out].op === "L") segs[out] = { op: "C", pts: [at.slice(), next.slice(), next.slice()] };
                segs[out].pts[0] = [at[0] + dirOut[0] * lenOut, at[1] + dirOut[1] * lenOut];
            }
        }
        putPoints();
    }
    function endPoints() {
        if (!pointsEdit) return;
        const obj = pointsEdit.obj;
        pointsEdit = null;
        if (obj.box && isSelected(obj)) {
            unmark(obj.box);
            mark(obj.box, obj);
        }
    }
    // ---- トリミング: the picture selected cropped, as Excel crops it: the whole picture seen
    // faintly around what is left of it, black handles at the sides and corners of what is left
    // (dragged, they cut off more or less of the picture), and the picture itself dragged under
    // it. `cropEdit`: { obj, w, h (the picture's box when it was begun), full (the box of the whole
    // picture), win (the box of what is left) }, the boxes { x, y, w, h } in px of the picture's
    // box before it is turned, as they are seen (a flipped picture's sides are changed over).
    // Each change is put at once (and undone one by one, the edit going on).
    const canCrop = (obj) => movable(obj) && obj.el === "pic" && !!obj.box && !!obj.box.querySelector("img[data-img]");
    // What is cut off (left, top, right, bottom; of the picture as it is) as it is seen, and back.
    const cropFlipped = (obj, [l, t, r, b]) => {
        if (obj.flipH) [l, r] = [r, l];
        if (obj.flipV) [t, b] = [b, t];
        return [l, t, r, b];
    };
    function cropOf(obj) {
        const { w, h } = boxOfObject(obj.box);
        const [l, t, r, b] = cropFlipped(obj, obj.crop || [0, 0, 0, 0]);
        const [fw, fh] = [w / (1 - l - r), h / (1 - t - b)];
        return { obj, w, h, full: { x: -l * fw, y: -t * fh, w: fw, h: fh }, win: { x: 0, y: 0, w, h } };
    }
    function cropPicture(obj) {
        if (!canCrop(obj) || !editable || busy) return;
        const { w, h } = boxOfObject(obj.box);
        if (!(w > 0 && h > 0)) return;
        if (!isSelected(obj) || others.length) selectObject(obj.box, obj);
        pointsEdit = null;
        cropEdit = cropOf(obj);
        unmark(obj.box);
        mark(obj.box, obj);
        refreshShapeTools();
    }
    function endCrop() {
        if (!cropEdit) return;
        const obj = cropEdit.obj;
        cropEdit = null;
        if (obj.box && isSelected(obj)) {
            unmark(obj.box);
            mark(obj.box, obj);
        }
        refreshShapeTools();
    }
    // トリミングの解除: the whole picture again, as large as what was left of it is drawn.
    function uncropPicture(obj) {
        if (!canCrop(obj) || !obj.crop || !editable || busy) return;
        const c = cropOf(obj);
        putCrop({ ...c, win: c.full }, !!cropEdit);
    }
    // The frame of the picture being cropped (turned as the picture is).
    function drawCrop(frame) {
        const obj = cropEdit.obj;
        frame.classList.add("crop");
        frame.textContent = "";
        obj.box.classList.add("cropping");
        const img = obj.box.querySelector(".shape img[data-img]");
        const flip = obj.flipH || obj.flipV ? `scale(${obj.flipH ? -1 : 1},${obj.flipV ? -1 : 1})` : "";
        const whole = (into) => {
            const d = into.appendChild(el("div", "cropimg"));
            const copy = d.appendChild(img.cloneNode());
            copy.style.transform = flip;
            return d;
        };
        const back = whole(frame);
        back.classList.add("back");
        const shown = frame.appendChild(el("div", "cropshown"));
        const front = whole(shown);
        const win = frame.appendChild(el("div", "cropwin"));
        const place = () => {
            const at = (d, x, y, w, h) => Object.assign(d.style, { left: `${x}px`, top: `${y}px`, width: `${w}px`, height: `${h}px` });
            const { full: f, win: n } = cropEdit;
            at(back, f.x, f.y, f.w, f.h);
            at(shown, n.x, n.y, n.w, n.h);
            at(front, f.x - n.x, f.y - n.y, f.w, f.h);
            at(win, n.x, n.y, n.w, n.h);
        };
        place();
        back.title = win.title = T("画像（ドラッグで見える部分を変える。Esc か Enter でトリミングの終了）", "The picture (drag to change what shows; Esc or Enter to end cropping)");
        for (const d of [back, win]) d.addEventListener("mousedown", (e) => dragCrop(e, "pan", place));
        for (const how of HANDLES) {
            const d = win.appendChild(el("div", `objhandle crop ${how}`));
            d.title = T("トリミング ハンドル（ドラッグで範囲を変える）", "Cropping handle (drag to change the area)");
            d.addEventListener("mousedown", (e) => dragCrop(e, how, place));
        }
        // (Not a click on the object, which would select it again.)
        for (const type of ["click", "dblclick"]) frame.addEventListener(type, (e) => e.stopPropagation());
    }
    // A handle, or the picture (`pan`), dragged: put when it is let go.
    function dragCrop(e, how, place) {
        if (e.button !== 0) return;
        e.preventDefault();
        e.stopPropagation();
        if (busy) return;
        const c = cropEdit;
        const [full, win] = [{ ...c.full }, { ...c.win }];
        const turn = ((c.obj.rot || 0) * Math.PI) / 180;
        const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
        const clamp = (v, lo, hi) => Math.min(Math.max(v, lo), hi);
        let moved = false;
        const onMove = (m) => {
            if (cropEdit !== c) return;
            if (!moved && Math.abs(m.clientX - e.clientX) < 3 && Math.abs(m.clientY - e.clientY) < 3) return;
            moved = true;
            const z = Z();
            const [dx, dy] = [(m.clientX - e.clientX) / z, (m.clientY - e.clientY) / z];
            // (Along the sides of the picture, when it is turned.)
            const [x, y] = [dx * cos + dy * sin, -dx * sin + dy * cos];
            if (how === "pan") {
                // The picture stays over all of what is left (as far as it was).
                c.full = {
                    ...full,
                    x: clamp(full.x + x, Math.min(full.x, win.x + win.w - full.w), Math.max(full.x, win.x)),
                    y: clamp(full.y + y, Math.min(full.y, win.y + win.h - full.h), Math.max(full.y, win.y)),
                };
            } else {
                // Not past the picture's own sides, nor to nothing.
                let [l, t, r, b] = [win.x, win.y, win.x + win.w, win.y + win.h];
                const [minW, minH] = [Math.min(8, win.w), Math.min(8, win.h)];
                if (how.includes("w")) l = clamp(l + x, Math.min(l, full.x), r - minW);
                if (how.includes("e")) r = clamp(r + x, l + minW, Math.max(r, full.x + full.w));
                if (how.includes("n")) t = clamp(t + y, Math.min(t, full.y), b - minH);
                if (how.includes("s")) b = clamp(b + y, t + minH, Math.max(b, full.y + full.h));
                c.win = { x: l, y: t, w: r - l, h: b - t };
            }
            place();
        };
        const onUp = () => {
            document.removeEventListener("mousemove", onMove, true);
            document.removeEventListener("mouseup", onUp, true);
            swallowClick = true;
            setTimeout(() => (swallowClick = false));
            if (!moved || cropEdit !== c) return;
            const back = () => {
                [c.full, c.win] = [full, win];
                if (cropEdit === c) place();
            };
            if (putCrop(c, true)) undrag = back;
            else back();
        };
        document.addEventListener("mousemove", onMove, true);
        document.addEventListener("mouseup", onUp, true);
    }
    // The picture cropped to `win`, put in the workbook: its box made that of what is left, where
    // it is seen (turned about its new center), and how much of the picture is cut off. `on`: the
    // cropping goes on after it.
    function putCrop(c, on) {
        const { obj, full, win } = c;
        if (!view || busy || !movable(obj)) return false;
        const box = boxOfObject(obj.box);
        const turn = ((obj.rot || 0) * Math.PI) / 180;
        const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
        const [sx, sy] = [win.x + win.w / 2 - c.w / 2, win.y + win.h / 2 - c.h / 2];
        const x = box.x + c.w / 2 + sx * cos - sy * sin - win.w / 2;
        const y = box.y + c.h / 2 + sx * sin + sy * cos - win.h / 2;
        const cut = [(win.x - full.x) / full.w, (win.y - full.y) / full.h, (full.x + full.w - win.x - win.w) / full.w, (full.y + full.h - win.y - win.h) / full.h];
        const [left, top, right, bottom] = cropFlipped(obj, cut).map((v) => Math.round(v * 1e5) / 1e3 || 0);
        const px = (v) => Math.round(v * 100) / 100;
        pickAfter(keyOf(obj));
        if (on) remember({ pickObj: { ...saved.pickObj, crop: true } });
        return postEdit([{ op: "object", sheet: view.sheet.name, ...target(obj), ...anchorOf(Math.max(0, x), Math.max(0, y)), width: px(win.w), height: px(win.h), crop: left || top || right || bottom ? { left, top, right, bottom } : null }]);
    }
    // The end point of a segment (none for a close).
    const segEnd = (seg) => (seg.op === "Z" ? null : seg.pts[seg.pts.length - 1]);
    // The segment that closes a path where it began (its end on its first point): its point is
    // the first one's.
    function closing(path) {
        const segs = path.segs;
        const z = segs.length - 1;
        if (z < 2 || segs[z].op !== "Z") return -1;
        const [a, b] = [segEnd(segs[0]), segEnd(segs[z - 1])];
        return Math.abs(a[0] - b[0]) < 0.01 && Math.abs(a[1] - b[1]) < 0.01 ? z - 1 : -1;
    }
    // The points of a path that are its vertices (`[seg index]`), not the one closing it.
    function vertices(path) {
        const shut = closing(path);
        const out = [];
        path.segs.forEach((seg, i) => {
            if (seg.op !== "Z" && i !== shut) out.push(i);
        });
        return out;
    }
    // The control points of a vertex: [[seg, index in its pts]] of the curve coming in and of the
    // one going out.
    function controlsOf(path, i) {
        const segs = path.segs;
        const out = [];
        const shut = closing(path);
        const into = i === 0 && shut >= 0 ? shut : i;
        if (segs[into].op === "C") out.push([into, 1]);
        if (segs[i + 1] && segs[i + 1].op === "C") out.push([i + 1, 0]);
        return out;
    }
    // The outline of the paths (px of the shape's box).
    function pointsPath(paths) {
        const f = (v) => Math.round(v * 100) / 100;
        return paths
            .map((p) => p.segs.map((s) => (s.op === "Z" ? "Z" : s.op + s.pts.map(([x, y]) => `${f(x)} ${f(y)}`).join(" "))).join(""))
            .join("");
    }
    // The edit's handles in the frame of the shape: its outline, a square at each vertex, and the
    // control points of the vertex selected.
    function drawPoints(frame) {
        const pe = pointsEdit;
        frame.classList.add("points");
        frame.textContent = "";
        const svg = frame.appendChild(document.createElementNS("http://www.w3.org/2000/svg", "svg"));
        const d = pointsPath(pe.paths);
        let lines = "";
        if (pe.sel) {
            const path = pe.paths[pe.sel[0]];
            const at = segEnd(path.segs[pe.sel[1]]);
            for (const [s, k] of controlsOf(path, pe.sel[1])) {
                const c = path.segs[s].pts[k];
                lines += `M${at[0]} ${at[1]}L${c[0]} ${c[1]}`;
            }
        }
        svg.innerHTML = `<path class="guide" d="${pe.guides || ""}"/><path class="hit" d="${d}"/><path class="outline" d="${d}"/><path class="ctl" d="${lines}"/>`;
        svg.querySelector(".hit").addEventListener("mousedown", (e) => {
            if (e.button !== 0 || !e.ctrlKey) return;
            e.preventDefault();
            e.stopPropagation();
            addPoint(pointInFrame(e, frame));
        });
        svg.querySelector(".hit").addEventListener("contextmenu", (e) => {
            e.preventDefault();
            e.stopPropagation();
            const at = pointInFrame(e, frame);
            showMenu(e.clientX, e.clientY, [[T("頂点の追加", "Add Point"), () => addPoint(at), "Ctrl+クリック"], null, [T("頂点編集の終了", "Exit Edit Point"), endPoints, "Esc"]]);
        });
        pe.paths.forEach((path, p) => {
            for (const i of vertices(path)) {
                const [x, y] = segEnd(path.segs[i]);
                const v = frame.appendChild(el("div", "ptvertex"));
                const me = [p, i];
                if (selectedPoints().some((q) => samePoint(q, me))) v.classList.add("on");
                Object.assign(v.style, { left: `${x}px`, top: `${y}px` });
                v.title = T("頂点（ドラッグで移動、Shift+クリックで複数選択、Ctrl+クリックで削除、右クリックで頂点の種類）", "Point (drag to move it; Shift+click to select several; Ctrl+click to delete it; right-click for its kind)");
                v.addEventListener("mousedown", (e) => {
                    if (e.button !== 0) return;
                    e.preventDefault();
                    e.stopPropagation();
                    if (e.ctrlKey) {
                        deletePoints([me]);
                        return;
                    }
                    const all = selectedPoints();
                    const picked = all.some((q) => samePoint(q, me));
                    // Shift: added to the points selected, or taken out of them.
                    if (e.shiftKey) {
                        const rest = all.filter((q) => !samePoint(q, me));
                        if (picked) [pe.sel, pe.more] = [rest[0] || null, rest.slice(1)];
                        else [pe.sel, pe.more] = [me, all];
                        drawPoints(frame);
                        return;
                    }
                    // One of those selected: moved with the others.
                    [pe.sel, pe.more] = picked ? [me, all.filter((q) => !samePoint(q, me))] : [me, []];
                    const group = selectedPoints();
                    dragPoint(e, frame, () => segEnd(path.segs[i]), (dx, dy) => group.forEach(([gp, gi]) => movePoint(pe.paths[gp], gi, dx, dy)), group);
                });
                v.addEventListener("contextmenu", (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    // (One of those selected: for all of them.)
                    if (!selectedPoints().some((q) => samePoint(q, me))) [pe.sel, pe.more] = [me, []];
                    const list = selectedPoints();
                    const kind = pointKind(p, i);
                    const kindItem = (k, label) => [label, () => setPointKind(list, k), "", kind === k];
                    drawPoints(frame);
                    showMenu(e.clientX, e.clientY, [
                        [T("頂点の削除", "Delete Point"), () => deletePoints(list), "Ctrl+クリック"],
                        null,
                        kindItem("anchor", T("アンカーポイント", "Anchor Point")),
                        kindItem("smooth", T("スムーズポイント", "Smooth Point")),
                        kindItem("corner", T("コーナーポイント", "Corner Point")),
                        null,
                        [T("頂点編集の終了", "Exit Edit Point"), endPoints, "Esc"],
                    ]);
                });
            }
        });
        if (pe.sel) {
            const path = pe.paths[pe.sel[0]];
            for (const [s, k] of controlsOf(path, pe.sel[1])) {
                const [x, y] = path.segs[s].pts[k];
                const c = frame.appendChild(el("div", "ptcontrol"));
                Object.assign(c.style, { left: `${x}px`, top: `${y}px` });
                c.title = T("曲線の方向（ドラッグで変更）", "Direction of the curve (drag to change it)");
                c.addEventListener("mousedown", (e) => {
                    if (e.button !== 0) return;
                    e.preventDefault();
                    e.stopPropagation();
                    // スムーズポイント: the other handle turned with it, on the same line (as long
                    // as it was).
                    const smooth = pointKind(...pe.sel) === "smooth";
                    const other = controlsOf(path, pe.sel[1]).find(([s2, k2]) => s2 !== s || k2 !== k);
                    const at = segEnd(path.segs[pe.sel[1]]);
                    dragPoint(
                        e,
                        frame,
                        () => path.segs[s].pts[k],
                        (dx, dy) => {
                            const q = path.segs[s].pts[k];
                            const now = [q[0] + dx, q[1] + dy];
                            path.segs[s].pts[k] = now;
                            if (!smooth || !other) return;
                            const o = path.segs[other[0]].pts[other[1]];
                            const len = Math.hypot(o[0] - at[0], o[1] - at[1]);
                            const v = [at[0] - now[0], at[1] - now[1]];
                            const n = Math.hypot(...v);
                            if (n > 1e-9) path.segs[other[0]].pts[other[1]] = [at[0] + (v[0] / n) * len, at[1] + (v[1] / n) * len];
                        },
                        [],
                    );
                });
            }
        }
    }
    // Where the mouse is in the frame (px of the shape's box).
    function pointInFrame(e, frame) {
        const r = frame.getBoundingClientRect();
        const z = Z();
        return [(e.clientX - r.left) / z, (e.clientY - r.top) / z];
    }
    // A vertex moved by (dx, dy): its control points with it (and the end of a path closed on it).
    function movePoint(path, i, dx, dy) {
        const shift = (s, k) => {
            const q = path.segs[s].pts[k];
            path.segs[s].pts[k] = [q[0] + dx, q[1] + dy];
        };
        // (What goes with it found before it moves: a path closed on it is so no more after.)
        const [controls, shut] = [controlsOf(path, i), closing(path)];
        shift(i, path.segs[i].pts.length - 1);
        for (const [s, k] of controls) shift(s, k);
        if (i === 0 && shut >= 0) shift(shut, path.segs[shut].pts.length - 1);
    }
    // How near (px on the screen) a point dragged goes to the line across or down another one.
    const SNAP_PX = 6;
    // Where a point dragged to `[x, y]` (px of the shape's box) goes: across or down from another
    // vertex near it (not those dragged, `skip`: [[path, seg]]), and with 枠線に合わせる (or Alt)
    // to a border of the cells; with the lines it was put on (`guides`).
    function snapPoint(x, y, skip, grid) {
        const pe = pointsEdit;
        const b = boxOfObject(pe.obj.box);
        const near = SNAP_PX / Z();
        let best = [null, null];
        const offer = (axis, to, from) => {
            const now = axis ? y : x;
            const gap = Math.abs(to - now);
            if (gap <= (from ? near : Infinity) && (!best[axis] || gap < best[axis].gap)) best[axis] = { gap, to, from };
        };
        pe.paths.forEach((path, p) => {
            for (const i of vertices(path)) {
                if ((skip || []).some((q) => q[0] === p && q[1] === i)) continue;
                const q = segEnd(path.segs[i]);
                offer(0, q[0], q);
                offer(1, q[1], q);
            }
        });
        if (grid) {
            offer(0, nearestBorder(true, b.x + x) - b.x, null);
            offer(1, nearestBorder(false, b.y + y) - b.y, null);
        }
        const [ax, ay] = best;
        const to = [ax ? ax.to : x, ay ? ay.to : y];
        const guides = [];
        if (ax && ax.from) guides.push(`M${to[0]} ${Math.min(to[1], ax.from[1])}V${Math.max(to[1], ax.from[1])}`);
        if (ay && ay.from) guides.push(`M${Math.min(to[0], ay.from[0])} ${to[1]}H${Math.max(to[0], ay.from[0])}`);
        return [to, guides.join("")];
    }
    // A handle dragged: `at()` where its point is, `move(dx, dy)` moves it (the paths changed as
    // the mouse goes, snapped as `snapPoint` puts it); put when it is let go.
    function dragPoint(e, frame, at, move, skip) {
        const pe = pointsEdit;
        const start = at().slice();
        let moved = false;
        const shown = pe.obj.box;
        const onMove = (m) => {
            const z = Z();
            if (!moved && Math.abs(m.clientX - e.clientX) < 3 && Math.abs(m.clientY - e.clientY) < 3) return;
            moved = true;
            const [to, guides] = snapPoint(start[0] + (m.clientX - e.clientX) / z, start[1] + (m.clientY - e.clientY) / z, skip, saved.snapGrid || m.altKey);
            const now = at();
            move(to[0] - now[0], to[1] - now[1]);
            pe.guides = guides;
            shown.classList.add("pointsdrag");
            drawPoints(frame);
        };
        const onUp = () => {
            document.removeEventListener("mousemove", onMove, true);
            document.removeEventListener("mouseup", onUp, true);
            pe.guides = "";
            swallowClick = true;
            setTimeout(() => (swallowClick = false));
            if (moved) putPoints();
            else drawPoints(frame);
        };
        document.addEventListener("mousemove", onMove, true);
        document.addEventListener("mouseup", onUp, true);
        drawPoints(frame);
    }
    // The points `list` deleted (as many as the paths can lose: a line keeps two, a closed
    // shape three).
    function deletePoints(list) {
        const pe = pointsEdit;
        // (From the last of each path: the others keep where they are.)
        const order = list.slice().sort((a, b) => a[0] - b[0] || b[1] - a[1]);
        let done = false;
        for (const [p, i] of order) done = removePoint(p, i) || done;
        if (!done) return;
        pe.sel = null;
        pe.more = [];
        pe.kinds = {};
        putPoints();
    }
    function removePoint(p, i) {
        const pe = pointsEdit;
        const path = pe.paths[p];
        const closed = path.segs[path.segs.length - 1].op === "Z";
        if (vertices(path).length <= (closed ? 3 : 2)) return false;
        const segs = path.segs;
        const shut = closing(path);
        if (i === 0) {
            // The first: the next one begins the path (and a path closed on it, closed on that).
            const next = segEnd(segs[1]);
            segs.splice(0, 2, { op: "M", pts: [next] });
            if (shut >= 0) {
                const last = segs[shut - 1];
                last.pts[last.pts.length - 1] = next.slice();
            }
        } else {
            // (Between two curves: one curve, leaving as the first did and coming in as the
            // second.)
            if (segs[i].op === "C" && segs[i + 1] && segs[i + 1].op === "C") segs[i + 1].pts[0] = segs[i].pts[0];
            segs.splice(i, 1);
        }
        return true;
    }
    // A vertex added where the path was clicked (`at`): on the segment nearest it, split there.
    function addPoint(at) {
        const pe = pointsEdit;
        let best = null;
        pe.paths.forEach((path, p) => {
            let from = null;
            let start = null;
            path.segs.forEach((seg, i) => {
                if (seg.op === "M") {
                    from = start = seg.pts[0];
                    return;
                }
                const to = seg.op === "Z" ? start : segEnd(seg);
                for (let k = 0; k <= 32; k++) {
                    const t = k / 32;
                    const q = seg.op === "C" ? bezierAt(from, ...seg.pts, t) : [from[0] + (to[0] - from[0]) * t, from[1] + (to[1] - from[1]) * t];
                    const dist = Math.hypot(q[0] - at[0], q[1] - at[1]);
                    if (!best || dist < best.dist) best = { dist, p, i, t, from, q };
                }
                from = to;
            });
        });
        if (!best || best.t <= 0 || best.t >= 1) return;
        const segs = pe.paths[best.p].segs;
        const seg = segs[best.i];
        if (seg.op === "C") {
            // (de Casteljau: the curve split at t, the same curve in two.)
            const [p0, [c1, c2, p3], t] = [best.from, seg.pts, best.t];
            const lerp = (a, b) => [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t];
            const [a, b, c] = [lerp(p0, c1), lerp(c1, c2), lerp(c2, p3)];
            const [ab, bc] = [lerp(a, b), lerp(b, c)];
            const m = lerp(ab, bc);
            segs.splice(best.i, 1, { op: "C", pts: [a, ab, m] }, { op: "C", pts: [bc, c, p3] });
        } else segs.splice(best.i, 0, { op: "L", pts: [best.q] });
        pe.sel = [best.p, best.i];
        pe.more = [];
        pe.kinds = {};
        putPoints();
    }
    // 配置 while points are edited: the points selected lined up (or spread evenly between the
    // first and the last), as the objects are.
    function alignPoints(how) {
        const pe = pointsEdit;
        const list = selectedPoints().map(([p, i]) => ({ p, i, at: segEnd(pe.paths[p].segs[i]) }));
        if (list.length < (how.startsWith("spread") ? 3 : 2) || busy) return;
        const k = ["left", "center", "right", "spreadH"].includes(how) ? 0 : 1;
        const vals = list.map((q) => q.at[k]);
        const [lo, hi] = [Math.min(...vals), Math.max(...vals)];
        const to = new Map();
        if (how === "left" || how === "top") list.forEach((q) => to.set(q, lo));
        else if (how === "right" || how === "bottom") list.forEach((q) => to.set(q, hi));
        else if (how === "center" || how === "middle") list.forEach((q) => to.set(q, (lo + hi) / 2));
        else {
            const order = list.slice().sort((a, b) => a.at[k] - b.at[k]);
            order.forEach((q, n) => to.set(q, lo + ((hi - lo) * n) / (order.length - 1)));
        }
        let moved = false;
        for (const q of list) {
            const by = to.get(q) - q.at[k];
            if (Math.abs(by) < 0.01) continue;
            movePoint(pe.paths[q.p], q.i, k ? 0 : by, k ? by : 0);
            moved = true;
        }
        if (moved) putPoints();
    }
    function bezierAt(p0, c1, c2, p3, t) {
        const u = 1 - t;
        const [a, b, c, d] = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t];
        return [a * p0[0] + b * c1[0] + c * c2[0] + d * p3[0], a * p0[1] + b * c1[1] + c * c2[1] + d * p3[1]];
    }
    // The paths edited put in the workbook: the shape's box made that of its outline (as Excel
    // makes it), the points in it.
    function putPoints() {
        const pe = pointsEdit;
        const obj = pe.obj;
        if (!view || busy || !obj.box) return;
        const [[x0, y0], [x1, y1]] = outlineBox(pe.paths);
        const b = boxOfObject(obj.box);
        const [w, h] = [Math.max(1, Math.round(x1 - x0)), Math.max(1, Math.round(y1 - y0))];
        const r = (v) => Math.round(v * 100) / 100;
        // (A flipped shape keeps its flip: its points flipped back in its new box.)
        const back = ([x, y]) => [r(obj.flipH ? w - (x - x0) : x - x0), r(obj.flipV ? h - (y - y0) : y - y0)];
        const paths = pe.paths.map((path) => ({ w, h, c: path.segs.map((s) => [s.op, ...s.pts.flatMap(back)]) }));
        pickAfter(keyOf(obj));
        remember({ pickObj: { ...saved.pickObj, points: pe.sel, more: pe.more, kinds: pe.kinds } });
        if (!postEdit([{ op: "object", sheet: view.sheet.name, ...target(obj), ...anchorOf(Math.max(0, b.x + x0), Math.max(0, b.y + y0)), width: w, height: h, paths }])) endPoints();
    }

    // A shape put where it was drawn: a line keeps its direction (flipped as Excel writes it); a
    // text box asks for its text first.
    function putShape(kind, x0, y0, x1, y1) {
        if (isControlKind(kind)) {
            putControl(kind, Math.min(x0, x1), Math.min(y0, y1), { width: Math.round(Math.abs(x1 - x0)), height: Math.round(Math.abs(y1 - y0)) });
            return;
        }
        const line = LINES.has(kind);
        const op = { op: "shape", sheet: view.sheet.name, shape: kind, ...anchorOf(Math.min(x0, x1), Math.min(y0, y1)), width: Math.round(Math.abs(x1 - x0)), height: Math.round(Math.abs(y1 - y0)) };
        if (line && x1 < x0) op.flipH = true;
        if (line && y1 < y0) op.flipV = true;
        if (kind !== "textBox" && kind !== "verticalTextBox") {
            pickAfter(null);
            postEdit([op]);
            return;
        }
        askText(T("テキスト ボックス", "Text Box"), "", (text) => {
            op.text = text;
            pickAfter(null);
            postEdit([op]);
        });
    }
    // A form control (`control:<kind>`) or an ActiveX control (`activeX:<kind>`) put where it was
    // drawn (`size` null: Excel's size for it).
    function putControl(drawn, x, y, size) {
        const [how, kind] = drawn.split(":");
        const op = { op: how === "activeX" ? "activeX" : "control", sheet: view.sheet.name, control: kind, ...anchorOf(x, y), ...(size || {}) };
        // A form scroll bar drawn wider than high goes across (an ActiveX one turns by its shape).
        if (how === "control" && kind === "scrollBar" && size && size.width > size.height) op.horizontal = true;
        pickAfter(null);
        postEdit([op]);
    }
    // The text of a shape or a text box (Enter starts a new line; Ctrl+Enter enters it).
    function askText(title, now, done) {
        const form = openDialog(title, "notedlg");
        const text = form.appendChild(el("textarea"));
        text.rows = 5;
        text.value = now;
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            done(text.value);
        });
        text.addEventListener("keydown", (e) => {
            if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
                e.preventDefault();
                form.requestSubmit();
            }
        });
        text.focus();
        text.setSelectionRange(text.value.length, text.value.length);
    }
    // F2, a double click: the text in the pane of the object (a double click: all of it
    // selected).
    function editObjectText(obj, all) {
        if (!movable(obj) || obj.text === undefined || busy || !view) return;
        if (obj.textBox && obj.box) editShapeText(obj, all);
        else if (obj.kind === "control" && obj.box && controlTextSpan(obj)) editControlText(obj, all);
        else openPane("format", "text");
    }
    // The element a control shows its text in (a caption, a label, the value of a text or combo
    // box); none for a list box, whose value is not shown as a text.
    function controlTextSpan(obj) {
        const ctl = obj.box && obj.box.querySelector(".ctl");
        if (!ctl || ctl.classList.contains("list")) return null;
        return ctl.querySelector(":scope > span.label, :scope > span.value, :scope > span:not(.btn):not(.box):not(.radio)");
    }
    // Whether a control's text is a value typed on one line (a text or combo box; a form
    // control's edit box): Enter sets it.
    const oneLineText = (obj) => {
        const t = obj.form && obj.form.type;
        return ["TextBox", "ComboBox", "EditBox", "Drop"].includes(t);
    };
    // The text of a control typed on the control, as Excel's text editing of a button or a
    // label (and an ActiveX control's caption or value in design mode): where it shows its text,
    // in its font. Esc, Ctrl+Enter or a click elsewhere sets it (Enter too, for a value on one
    // line; else Enter starts a new line).
    function editControlText(obj, all) {
        if (shapeEditor) return;
        const box = obj.box;
        const span = controlTextSpan(obj);
        if (!span) return;
        const ctl = span.parentNode;
        const ta = el("textarea", "ctledit");
        ta.spellcheck = false;
        ta.rows = 1;
        ta.value = obj.text;
        if (oneLineText(obj)) ta.wrap = "off";
        const cs = getComputedStyle(span);
        Object.assign(ta.style, { fontFamily: cs.fontFamily, fontSize: cs.fontSize, fontWeight: cs.fontWeight, fontStyle: cs.fontStyle, color: cs.color, textAlign: getComputedStyle(ctl).textAlign });
        // (In the place of its text: the box of a check box stays.)
        if (span.classList.contains("label") && ctl.classList.contains("gbox")) ta.classList.add("gbox");
        span.style.display = "none";
        ctl.insertBefore(ta, span);
        box.classList.add("typing");
        const fit = () => {
            ta.style.height = "auto";
            ta.style.height = `${Math.min(ta.scrollHeight, ctl.clientHeight || ta.scrollHeight)}px`;
        };
        let done = false;
        const finish = (back) => {
            if (done) return;
            done = true;
            shapeEditor = null;
            const text = ta.value;
            ta.remove();
            span.style.display = "";
            box.classList.remove("typing");
            if (text !== obj.text) {
                // (Shown at once, as it will be drawn.)
                span.textContent = text;
                objectEdit(obj, { text });
            }
            if (back) focusGrid();
        };
        ta.addEventListener("input", fit);
        ta.addEventListener("blur", () => finish(false));
        ta.addEventListener("keydown", (e) => {
            e.stopPropagation();
            if (e.key === "Escape" || (e.key === "Enter" && (e.ctrlKey || e.metaKey || (oneLineText(obj) && !e.isComposing)))) {
                e.preventDefault();
                finish(true);
            }
        });
        for (const type of ["mousedown", "click", "dblclick", "contextmenu"]) ta.addEventListener(type, (e) => e.stopPropagation());
        shapeEditor = { obj, ta };
        fit();
        const place = () => {
            if (done) return;
            ta.focus({ preventScroll: true });
            if (all) ta.select();
            else ta.setSelectionRange(ta.value.length, ta.value.length);
        };
        place();
        requestAnimationFrame(() => document.activeElement !== ta && place());
    }
    // The text of a shape typed in the shape, as Excel's: over its text, in its font, where its
    // text box puts it. Enter starts a new line; Esc or a click elsewhere sets it. `all`: its
    // text selected (a double click), else the caret after it (shown in an empty shape too).
    let shapeEditor = null;
    // East Asian wide and full-width characters (as ras_workbook's `wide`).
    const WIDE = /[ᄀ-ᅟ⺀-〾ぁ-㏿㐀-䶿一-鿿ꀀ-꓏가-힣豈-﫿︰-﹏＀-｠￠-￦\u{20000}-\u{3FFFD}]/u;
    function editShapeText(obj, all) {
        if (shapeEditor) return;
        const box = obj.box;
        const shape = box.querySelector(":scope > .shape, :scope > .refl > .shape") || box;
        const tb = obj.textBox;
        // (A warped text is put straight while it is typed.)
        const old = shape.querySelector(".stext, .warp");
        const cover = shape.appendChild(el("div", "stedit"));
        const [l, t, r, b] = tb.inset;
        const pad = old && old.classList.contains("stext") ? old.style.padding : `${t}pt ${r}pt ${b}pt ${l}pt`;
        const just = { t: "flex-start", ctr: "center", b: "flex-end" }[tb.anchor] || "flex-start";
        Object.assign(cover.style, { padding: pad, justifyContent: just, color: tb.color });
        const ta = cover.appendChild(el("textarea"));
        ta.spellcheck = false;
        // (One line high when empty: the caret where the text box puts its text.)
        ta.rows = 1;
        ta.value = obj.text;
        if (!tb.wrap) ta.wrap = "off";
        // The font of its first run, the alignment of its first paragraph.
        const run = old && old.querySelector("span");
        const para = old && old.querySelector("p");
        if (run) {
            const cs = getComputedStyle(run);
            Object.assign(ta.style, { fontFamily: cs.fontFamily, fontSize: cs.fontSize, fontWeight: cs.fontWeight, fontStyle: cs.fontStyle });
            // (A text filled with a gradient or a picture is see-through: typed in its style's color.)
            if (!/^rgba\(.*,\s*0\)$|^transparent$/.test(cs.color)) ta.style.color = cs.color;
        }
        ta.style.textAlign = para ? para.style.textAlign || "left" : "center";
        if (old) old.style.visibility = "hidden";
        box.classList.add("typing");
        const fit = () => {
            // (Lines as tall as Excel lays them out: taller with Japanese, `textBox.lines`.)
            if (tb.lines) ta.style.lineHeight = String(tb.lines[WIDE.test(ta.value) ? 1 : 0]);
            ta.style.height = "auto";
            ta.style.height = `${ta.scrollHeight}px`;
        };
        let done = false;
        const finish = (back) => {
            if (done) return;
            done = true;
            shapeEditor = null;
            const text = ta.value;
            // Sized to its text: the box for the text typed (measured before the editor goes).
            const fitted = obj.textBox.autoFit && text !== obj.text ? fittedBox(obj, linesWidth(ta, text), (fit(), ta.scrollHeight), ta.style.textAlign) : {};
            cover.remove();
            box.classList.remove("typing");
            if (old) old.style.visibility = "";
            if (text !== obj.text) objectEdit(obj, { text, ...fitted });
            if (back) focusGrid();
        };
        ta.addEventListener("input", fit);
        ta.addEventListener("blur", () => finish(false));
        ta.addEventListener("keydown", (e) => {
            e.stopPropagation();
            if (e.key === "Escape" || (e.key === "Enter" && (e.ctrlKey || e.metaKey))) {
                e.preventDefault();
                finish(true);
            }
        });
        for (const type of ["mousedown", "click", "dblclick", "contextmenu"]) ta.addEventListener(type, (e) => e.stopPropagation());
        shapeEditor = { obj, ta };
        fit();
        const place = () => {
            if (done) return;
            ta.focus({ preventScroll: true });
            if (all) ta.select();
            else ta.setSelectionRange(ta.value.length, ta.value.length);
        };
        place();
        // (Again once the double click and what the selection redraws are over, so the focus
        // and the caret stay in the shape.)
        requestAnimationFrame(() => document.activeElement !== ta && place());
    }
    function deleteObject(obj) {
        if (!movable(obj) || busy || !view) return;
        // (One of several selected: all of them.)
        const all = isSelected(obj) ? selectedObjects().filter(movable) : [obj];
        postEdit(all.map((o) => ({ op: "object", sheet: view.sheet.name, ...target(o), delete: true })));
    }
    // The box of an object as it is placed (px at 100%; as placed, not rounded as offsetLeft is,
    // which would move it by half a pixel each time).
    const placed = (v, rounded) => (Number.isFinite(parseFloat(v)) ? parseFloat(v) : rounded);
    const boxOfObject = (box) => ({ x: placed(box.style.left, box.offsetLeft), y: placed(box.style.top, box.offsetTop), w: placed(box.style.width, box.offsetWidth), h: placed(box.style.height, box.offsetHeight) });
    // An object moved (its box) to where it now is, or sized.
    function moveObject(obj, b) {
        moveObjects([[obj, b]]);
    }
    // Objects moved (or sized) at once: [[obj, box]].
    function moveObjects(moves) {
        if (!view || !moves.length) return false;
        pickAfter(keyOf(moves[0][0]));
        return postEdit(moves.map(([obj, b]) => ({ op: "object", sheet: view.sheet.name, ...target(obj), ...anchorOf(Math.max(0, b.x), Math.max(0, b.y)), width: Math.max(0, Math.round(b.w)), height: Math.max(0, Math.round(b.h)) })));
    }
    // A line or a connector: moved by its ends (its box is where they are, its flips which way
    // it goes).
    const isLine = (obj) => !!obj && obj.el === "cxnSp";
    // Where an end of a line is in its box (w × h, px; before the box is turned): its start is at
    // the top left unless flipped.
    function lineEnd(obj, end, w, h) {
        const start = end === "start";
        return [!!obj.flipH === start ? w : 0, !!obj.flipV === start ? h : 0];
    }
    // The handles of the selected object: its sides and corners size it.
    const HANDLES = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];
    // (In a frame turned as the object is; above it, the handle that turns it.)
    function addHandles(box, obj) {
        if (!movable(obj)) return;
        box.classList.add("framed");
        const frame = box.appendChild(el("div", "objframe"));
        if (pointsEdit && pointsEdit.obj === obj) {
            drawPoints(frame);
            return;
        }
        if (obj.rot) frame.style.transform = `rotate(${obj.rot}deg)`;
        if (cropEdit && cropEdit.obj === obj) {
            drawCrop(frame);
            return;
        }
        // A line (a connector): a handle at each of its ends, as Excel has them, and no frame.
        if (isLine(obj)) {
            frame.classList.add("line");
            const [w, h] = [box.offsetWidth, box.offsetHeight];
            for (const end of ["start", "end"]) {
                const [x, y] = lineEnd(obj, end, w, h);
                const d = frame.appendChild(el("div", "objhandle end"));
                Object.assign(d.style, { left: `${x}px`, top: `${y}px` });
                d.title = T("線の端（ドラッグして動かす。Shift で水平・垂直・45°）", "End of the line (drag to move it; Shift: across, down or at 45°)");
                d.addEventListener("mousedown", (e) => {
                    if (e.button !== 0) return;
                    e.preventDefault();
                    e.stopPropagation();
                    beginObjectDrag(e, box, obj, end);
                });
            }
            return;
        }
        const handles = canTurn(obj) ? HANDLES.concat(["rot"]) : HANDLES;
        for (const h of handles) {
            const d = frame.appendChild(el("div", `objhandle ${h}`));
            if (h === "rot") d.title = T("回転（Shift で 15° ずつ）", "Rotate (by 15° with Shift)");
            d.addEventListener("mousedown", (e) => {
                if (e.button !== 0) return;
                e.preventDefault();
                e.stopPropagation();
                beginObjectDrag(e, box, obj, h);
            });
        }
        // (The presets, for the shape drawn again as it is sized.)
        if (obj.prst && editable) loadPreviews();
        // 調整ハンドル: where the shape's adjust values put them.
        const def = obj.adjust;
        if (!def) return;
        const [w, h] = [box.offsetWidth, box.offsetHeight];
        if (!(w > 0 && h > 0)) return;
        const g = shapeGuides(def, adjustValues(def), w * EMU_PX, h * EMU_PX);
        def.ah.forEach((ah, i) => {
            let [x, y] = handlePoint(g, ah);
            if (obj.flipH) x = w - x;
            if (obj.flipV) y = h - y;
            const d = frame.appendChild(el("div", "objhandle adj"));
            Object.assign(d.style, { left: `${x}px`, top: `${y}px` });
            d.title = T("調整ハンドル（図形の形を変える）", "Adjustment handle (changes the shape)");
            d.addEventListener("mousedown", (e) => {
                if (e.button !== 0) return;
                e.preventDefault();
                e.stopPropagation();
                beginObjectDrag(e, box, obj, "adj");
                if (objDrag) objDrag.handle = i;
            });
        });
    }

    // ---- 調整ハンドル: the adjust values of a preset shape (its avLst), evaluated as DrawingML
    // does (`obj.adjust`: the preset's adjust values, guides, handles and paths, from
    // ECMA-376), changed by dragging its handles

    // EMU in a pixel (at 100%: 96 a inch).
    const EMU_PX = 9525;
    // The adjust values of a shape: the preset's, with those the shape has.
    function adjustValues(def) {
        const out = {};
        for (const [name, f] of def.av) {
            const v = +String(f).replace(/^val\s+/, "");
            out[name] = Number.isFinite(v) ? v : 0;
        }
        return Object.assign(out, def.adj || {});
    }
    // The guides of a shape of w × h (EMU) for adjust values: what its handles and paths refer to.
    function shapeGuides(def, adj, w, h) {
        const v = { w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss: Math.min(w, h), ls: Math.max(w, h) };
        for (let d = 2; d <= 32; d++) [v[`wd${d}`], v[`hd${d}`], v[`ssd${d}`]] = [w / d, h / d, v.ss / d];
        Object.assign(v, { cd2: 10800000, cd4: 5400000, cd8: 2700000, "3cd4": 16200000, "3cd8": 8100000, "5cd8": 13500000, "7cd8": 18900000 });
        Object.assign(v, adj);
        for (const [name, f] of def.gd) {
            const x = guideValue(v, f);
            v[name] = Number.isFinite(x) ? x : 0;
        }
        return v;
    }
    // A guide's formula (as DrawingML's guides: angles in 60000ths of a degree).
    function guideValue(v, fmla) {
        const [op, ...args] = String(fmla).trim().split(/\s+/);
        const a = args.map((s) => guideOf(v, s));
        const x = (i) => a[i] || 0;
        const ang = (t) => ((t / 60000) * Math.PI) / 180;
        const div = (p, q) => (q === 0 ? 0 : p / q);
        switch (op) {
            case "val": return x(0);
            case "*/": return div(x(0) * x(1), x(2));
            case "+-": return x(0) + x(1) - x(2);
            case "+/": return div(x(0) + x(1), x(2));
            case "?:": return x(0) > 0 ? x(1) : x(2);
            case "abs": return Math.abs(x(0));
            case "at2": return ((Math.atan2(x(1), x(0)) * 180) / Math.PI) * 60000;
            case "cat2": return x(0) * Math.cos(Math.atan2(x(2), x(1)));
            case "sat2": return x(0) * Math.sin(Math.atan2(x(2), x(1)));
            case "cos": return x(0) * Math.cos(ang(x(1)));
            case "sin": return x(0) * Math.sin(ang(x(1)));
            case "tan": return x(0) * Math.tan(ang(x(1)));
            case "max": return Math.max(x(0), x(1));
            case "min": return Math.min(x(0), x(1));
            case "mod": return Math.sqrt(x(0) * x(0) + x(1) * x(1) + x(2) * x(2));
            case "pin": return x(1) < x(0) ? x(0) : x(1) > x(2) ? x(2) : x(1);
            case "sqrt": return Math.sqrt(Math.max(0, x(0)));
            default: return 0;
        }
    }
    const guideOf = (v, s) => {
        if (s === undefined || s === null) return 0;
        const n = Number(s);
        return Number.isFinite(n) ? n : v[s] || 0;
    };
    // Where a handle is (px from the shape's box, before it is flipped).
    const handlePoint = (g, ah) => [guideOf(g, ah.pos[0]) / EMU_PX, guideOf(g, ah.pos[1]) / EMU_PX];
    // The adjust values a handle moves ([name, least, greatest]: x and y, or radius and angle).
    function handleRefs(g, ah) {
        const out = [];
        for (const k of ["x", "y", "r", "a"]) {
            const ref = ah[k];
            if (!ref) continue;
            let [lo, hi] = [guideOf(g, ref[1]), guideOf(g, ref[2])];
            if (lo > hi) [lo, hi] = [hi, lo];
            out.push({ name: ref[0], lo, hi });
        }
        return out;
    }
    // The adjust values that bring a handle nearest a point (px from the shape's box): the
    // handle's place is any function of them, so they are looked for (a grid of values, then
    // finer ones around the best).
    function adjustTo(def, adj, ah, w, h, px, py) {
        const [we, he] = [w * EMU_PX, h * EMU_PX];
        const refs = handleRefs(shapeGuides(def, adj, we, he), ah);
        if (!refs.length) return adj;
        const [tx, ty] = [px * EMU_PX, py * EMU_PX];
        const trial = Object.assign({}, adj);
        const cost = (vals) => {
            refs.forEach((r, i) => (trial[r.name] = vals[i]));
            const g = shapeGuides(def, trial, we, he);
            const [x, y] = [guideOf(g, ah.pos[0]) - tx, guideOf(g, ah.pos[1]) - ty];
            return x * x + y * y;
        };
        // (Handles without limits, as a callout's: within ten times the shape around where the
        // value is now.)
        const span = refs.map((r) => {
            const now = adj[r.name] || 0;
            return [Math.max(r.lo, now - 1e6), Math.min(r.hi, now + 1e6)];
        });
        const n = refs.length === 1 ? 64 : 24;
        let best = refs.map((r) => adj[r.name] || 0);
        let bestCost = cost(best);
        let steps = span.map(([lo, hi]) => (hi - lo) / n);
        const scan = (ranges, count) => {
            const grid = ranges.map(([lo, hi]) => Array.from({ length: count + 1 }, (_, i) => lo + ((hi - lo) * i) / count));
            const each = (i, vals) => {
                if (i === grid.length) {
                    const c = cost(vals);
                    if (c < bestCost) [best, bestCost] = [vals.slice(), c];
                    return;
                }
                for (const x of grid[i]) {
                    vals[i] = x;
                    each(i + 1, vals);
                }
            };
            each(0, []);
        };
        scan(span, n);
        for (let round = 0; round < 8; round++) {
            const ranges = best.map((b, i) => [Math.max(span[i][0], b - steps[i]), Math.min(span[i][1], b + steps[i])]);
            scan(ranges, 8);
            steps = steps.map((s) => s / 4);
        }
        const out = Object.assign({}, adj);
        refs.forEach((r, i) => (out[r.name] = Math.round(Math.min(r.hi, Math.max(r.lo, best[i])))));
        return out;
    }
    // The outline of a shape of w × h (px) for adjust values: SVG path data in px (arcs as lines).
    function shapeOutline(def, adj, w, h) {
        const [we, he] = [w * EMU_PX, h * EMU_PX];
        const g = shapeGuides(def, adj, we, he);
        let d = "";
        for (const p of def.path) {
            const kx = (p.w ? we / p.w : 1) / EMU_PX;
            const ky = (p.h ? he / p.h : 1) / EMU_PX;
            const pt = (x, y) => `${(x * kx).toFixed(2)},${(y * ky).toFixed(2)}`;
            let cur = [0, 0];
            let start = [0, 0];
            for (const c of p.c) {
                const v = c.slice(1).map((s) => guideOf(g, s));
                if (c[0] === "M") {
                    cur = start = [v[0], v[1]];
                    d += `M${pt(...cur)} `;
                } else if (c[0] === "L") {
                    cur = [v[0], v[1]];
                    d += `L${pt(...cur)} `;
                } else if (c[0] === "Q") {
                    d += `Q${pt(v[0], v[1])} ${pt(v[2], v[3])} `;
                    cur = [v[2], v[3]];
                } else if (c[0] === "C") {
                    d += `C${pt(v[0], v[1])} ${pt(v[2], v[3])} ${pt(v[4], v[5])} `;
                    cur = [v[4], v[5]];
                } else if (c[0] === "A") {
                    // An arc of the ellipse wR × hR from the angle stAng by swAng (angles as seen).
                    const [wr, hr, st, sw] = v;
                    const rad = (t) => ((t / 60000) * Math.PI) / 180;
                    const param = (t) => Math.atan2(wr * Math.sin(t), hr * Math.cos(t));
                    const p1 = param(rad(st));
                    const center = [cur[0] - wr * Math.cos(p1), cur[1] - hr * Math.sin(p1)];
                    const turns = Math.trunc(sw / 21600000);
                    const rem = rad(sw) - turns * 2 * Math.PI;
                    let p2 = param(rad(st + sw));
                    if (rem > 0) {
                        while (p2 <= p1) p2 += 2 * Math.PI;
                        while (p2 - p1 > 2 * Math.PI) p2 -= 2 * Math.PI;
                    } else if (rem < 0) {
                        while (p2 >= p1) p2 -= 2 * Math.PI;
                        while (p1 - p2 > 2 * Math.PI) p2 += 2 * Math.PI;
                    } else p2 = p1;
                    p2 += turns * 2 * Math.PI;
                    if (!d) d += `M${pt(...cur)} `;
                    const steps = Math.min(1000, Math.max(1, Math.ceil(Math.abs(p2 - p1) / (Math.PI / 48))));
                    for (let i = 1; i <= steps; i++) {
                        const q = p1 + ((p2 - p1) * i) / steps;
                        cur = [center[0] + wr * Math.cos(q), center[1] + hr * Math.sin(q)];
                        d += `L${pt(...cur)} `;
                    }
                } else if (c[0] === "Z") {
                    d += "Z ";
                    cur = start;
                }
            }
        }
        return d.trim();
    }
    // The point of the mouse in a shape's box (px at 100%; before it is turned and flipped).
    function pointInShape(e, d) {
        const z = Z();
        const f = d.from;
        const [dx, dy] = [(e.clientX - d.center[0]) / z, (e.clientY - d.center[1]) / z];
        const turn = ((d.obj.rot || 0) * Math.PI) / 180;
        const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
        let [x, y] = [dx * cos + dy * sin + f.w / 2, -dx * sin + dy * cos + f.h / 2];
        if (d.obj.flipH) x = f.w - x;
        if (d.obj.flipV) y = f.h - y;
        return [x, y];
    }
    // The paths of a shape as drawn (`shape_html`), with the preset's paths they are drawn from
    // ([drawn path, its index in `def.path`]) and the size of its SVG (pt); null when they do
    // not match (then the outline is shown instead).
    function drawnPaths(box, def) {
        const svg = box.querySelector(":scope > .shape > svg, :scope > .refl > .shape > svg");
        const drawn = svg ? [...svg.querySelectorAll(":scope > g > path")] : [];
        const vb = svg && svg.viewBox.baseVal;
        if (!drawn.length || !vb || !(vb.width > 0 && vb.height > 0)) return null;
        // (Paths neither filled nor stroked are not drawn: with the shape's fill or line none.)
        const all = def.path.map((p, i) => i);
        const tries = [all, all.filter((i) => def.path[i].stroke !== false), all.filter((i) => def.path[i].fill !== "none"), all.filter((i) => def.path[i].stroke !== false && def.path[i].fill !== "none")];
        const which = tries.find((t) => t.length === drawn.length);
        if (!which) return null;
        return { paths: drawn.map((el, k) => [el, which[k]]), w: vb.width, h: vb.height, was: drawn.map((el) => el.getAttribute("d")) };
    }
    // A handle dragged: the shape drawn as its new adjust values make it (its handles with it).
    function dragAdjust(e, d) {
        const def = d.obj.adjust;
        const f = d.from;
        const [x, y] = pointInShape(e, d);
        if (!d.adj) d.adj = adjustValues(def);
        const adj = adjustTo(def, d.adj, def.ah[d.handle], f.w, f.h, x, y);
        d.now = { adjust: adj };
        if (d.drawn === undefined) d.drawn = drawnPaths(d.box, def);
        if (d.drawn) {
            const { paths, w, h } = d.drawn;
            for (const [el, i] of paths) el.setAttribute("d", shapeOutline({ ...def, path: [def.path[i]] }, adj, w, h));
        } else {
            if (!d.ghost) {
                d.ghost = makeGhost(false);
                d.ghost.classList.add("adj");
            }
            ghostAt(d.ghost, f.x, f.y, f.x + f.w, f.y + f.h, false);
            const flip = d.obj.flipH || d.obj.flipV ? ` transform="translate(${d.obj.flipH ? f.w : 0},${d.obj.flipV ? f.h : 0}) scale(${d.obj.flipH ? -1 : 1},${d.obj.flipV ? -1 : 1})"` : "";
            d.ghost.innerHTML = `<svg width="${f.w}" height="${f.h}" viewBox="0 0 ${f.w} ${f.h}"><path${flip} d="${shapeOutline(def, adj, f.w, f.h)}"/></svg>`;
            if (d.obj.rot) d.ghost.style.transform = `rotate(${d.obj.rot}deg)`;
        }
        // The handles where the new values put them.
        const g = shapeGuides(def, adj, f.w * EMU_PX, f.h * EMU_PX);
        d.box.querySelectorAll(".objhandle.adj").forEach((el, i) => {
            if (!def.ah[i]) return;
            let [hx, hy] = handlePoint(g, def.ah[i]);
            if (d.obj.flipH) hx = f.w - hx;
            if (d.obj.flipV) hy = f.h - hy;
            Object.assign(el.style, { left: `${hx}px`, top: `${hy}px` });
        });
    }
    // The shape as it was (a drag that changed nothing, or an edit not made).
    function undoAdjust(d) {
        if (d.drawn) d.drawn.paths.forEach(([el], k) => el.setAttribute("d", d.drawn.was[k]));
        const def = d.obj.adjust;
        const f = d.from;
        const g = shapeGuides(def, d.adj || adjustValues(def), f.w * EMU_PX, f.h * EMU_PX);
        d.box.querySelectorAll(".objhandle.adj").forEach((el, i) => {
            if (!def.ah[i]) return;
            let [hx, hy] = handlePoint(g, def.ah[i]);
            if (d.obj.flipH) hx = f.w - hx;
            if (d.obj.flipV) hy = f.h - hy;
            Object.assign(el.style, { left: `${hx}px`, top: `${hy}px` });
        });
    }
    // The adjust values a handle was dragged to (only those that changed).
    function endAdjust(d) {
        const before = d.adj || {};
        const change = {};
        for (const [k, v] of Object.entries(d.now.adjust)) if (Math.round(before[k]) !== v) change[k] = v;
        if (Object.keys(change).length && movable(d.obj) && !busy && view) objectEdit(d.obj, { adjust: change });
        else undoAdjust(d);
    }
    function beginObjectDrag(e, box, obj, how) {
        if (busy || !view) return;
        if (entry) commit(null);
        const r = box.getBoundingClientRect();
        objDrag = { obj, box, how, x: e.clientX, y: e.clientY, from: boxOfObject(box), center: [r.left + r.width / 2, r.top + r.height / 2], ghost: null, now: null, pin0: box.dataset.pin || "" };
        // Moved: the other objects selected with it too.
        if (how === "move" && isSelected(obj)) objDrag.group = selectedObjects().filter((o) => o !== obj && movable(o) && o.box).map((o) => ({ obj: o, from: boxOfObject(o.box), ghost: null }));
    }
    function dragObject(e) {
        const d = objDrag;
        if (!(e.buttons & 1)) {
            endObjectDrag();
            return;
        }
        const z = Z();
        let [dx, dy] = [(e.clientX - d.x) / z, (e.clientY - d.y) / z];
        if (!d.now && Math.abs(dx) < 3 && Math.abs(dy) < 3) return;
        if (d.how === "adj") {
            dragAdjust(e, d);
            return;
        }
        if (d.how === "start" || d.how === "end") {
            dragLineEnd(e, d, dx, dy);
            return;
        }
        const f = d.from;
        let { x, y, w, h } = f;
        const turn = ((d.obj.rot || 0) * Math.PI) / 180;
        if (d.how === "rot") {
            // The angle of the mouse around the object's center (0: above it).
            let deg = (Math.atan2(e.clientY - d.center[1], e.clientX - d.center[0]) * 180) / Math.PI + 90;
            if (e.shiftKey) deg = Math.round(deg / 15) * 15;
            deg = ((Math.round(deg) % 360) + 360) % 360;
            // The object itself turned so. (It is drawn turned as it is: turned by the rest, after
            // where frozen panes pin it.)
            if (d.pin === undefined) d.pin = d.box.style.transform;
            d.now = { rot: deg };
            d.box.style.transform = `${d.pin} rotate(${deg - (d.obj.rot || 0)}deg)`;
            return;
        }
        if (d.how === "move") {
            // Shift: across or down only.
            if (e.shiftKey) {
                if (Math.abs(dx) > Math.abs(dy)) dy = 0;
                else dx = 0;
            }
            [x, y] = intoPanes(d, f.x + dx, f.y + dy);
        } else {
            // Along the object's own sides when it is turned: the mouse's move in its frame.
            const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
            const [lx, ly] = [dx * cos + dy * sin, -dx * sin + dy * cos];
            let [x0, y0] = [0, 0];
            if (d.how.includes("w")) [x0, w] = [Math.min(lx, f.w), f.w - Math.min(lx, f.w)];
            if (d.how.includes("e")) w = Math.max(0, f.w + lx);
            if (d.how.includes("n")) [y0, h] = [Math.min(ly, f.h), f.h - Math.min(ly, f.h)];
            if (d.how.includes("s")) h = Math.max(0, f.h + ly);
            // A picture keeps its proportion by its corners (Shift: a shape too).
            if (d.how.length === 2 && (d.obj.kind === "picture" || e.shiftKey) && f.w > 0 && f.h > 0) {
                const k = Math.max(w / f.w, h / f.h);
                const [nw, nh] = [f.w * k, f.h * k];
                if (d.how.includes("w")) x0 = f.w - nw;
                if (d.how.includes("n")) y0 = f.h - nh;
                [w, h] = [nw, nh];
            }
            // The side across stays where it is: the center moves by the change turned back.
            const [sx, sy] = [x0 + w / 2 - f.w / 2, y0 + h / 2 - f.h / 2];
            const [cx, cy] = [f.x + f.w / 2 + sx * cos - sy * sin, f.y + f.h / 2 + sx * sin + sy * cos];
            [x, y] = [cx - w / 2, cy - h / 2];
        }
        // 枠線に合わせる (or Alt held, as in Excel): the sides moved go to the cells' borders.
        if ((saved.snapGrid || e.altKey) && !turn) [x, y, w, h] = snapBox(d.how, x, y, w, h);
        d.now = { x, y, w, h };
        if (d.how === "move") {
            // Moved: the object itself (and the others selected, by as much), in the pane it
            // is over.
            placeBox(d.box, x, y);
            pinTo(d.box, pinOf(view, { x, y, w, h }, true));
            for (const g of d.group || []) {
                const b = g.from;
                g.now = { x: b.x + x - f.x, y: b.y + y - f.y, w: b.w, h: b.h };
                placeBox(g.obj.box, g.now.x, g.now.y);
                pinTo(g.obj.box, pinOf(view, g.now, true));
            }
            return;
        }
        // Sized: only a see-through copy of it as it will be (the object hidden meanwhile); of
        // an object of no width or height, its outline (what it draws would be stretched without
        // end).
        // A preset shape: the copy drawn again at its new size (its outline as the preset makes
        // it, its line as wide as it is), as it is drawn when it is put; of no width or height
        // too.
        if (!d.ghost) {
            const def = presetOf(d.obj);
            // (A control is drawn by its box: its copy is as it will be, of no width or height too.)
            const sized = (f.w >= 1 && f.h >= 1) || !!d.box.querySelector(":scope > .ctl");
            if (def || sized) {
                d.ghost = copyOfObject(d.box);
                d.reshape = def ? drawnPaths(d.ghost, def) : null;
                if (d.reshape) d.reshape.def = def;
            }
            if (!d.reshape && !sized) {
                if (d.ghost) d.ghost.remove();
                d.ghost = view.layer.appendChild(el("div", "objghost"));
            }
            d.box.classList.add("sizing");
        }
        Object.assign(d.ghost.style, { left: `${x}px`, top: `${y}px`, width: `${Math.max(0, w)}px`, height: `${Math.max(0, h)}px` });
        if (d.reshape) reshapeCopy(d.ghost, d.reshape, d.obj, Math.max(0, w), Math.max(0, h));
        if (d.obj.chart && window.rasChart && !d.redraw) {
            d.redraw = requestAnimationFrame(() => {
                d.redraw = 0;
                if (!d.ghost.isConnected) return;
                try {
                    window.rasChart.draw(d.ghost.querySelector(".chartbox") || d.ghost, d.obj.chart);
                } catch (e) {
                    // (As it was drawn, stretched or not.)
                }
            });
        }
    }
    // An end of a line dragged (the other stays where it is): the line drawn where it will go,
    // as Excel draws it (no dashed outline).
    function dragLineEnd(e, d, dx, dy) {
        const f = d.from;
        // The ends on the sheet (the box turned about its center, as it is drawn).
        const turn = ((d.obj.rot || 0) * Math.PI) / 180;
        const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
        const onSheet = ([px, py]) => {
            const [lx, ly] = [px - f.w / 2, py - f.h / 2];
            return [f.x + f.w / 2 + lx * cos - ly * sin, f.y + f.h / 2 + lx * sin + ly * cos];
        };
        const other = d.how === "start" ? "end" : "start";
        const [x0, y0] = onSheet(lineEnd(d.obj, other, f.w, f.h));
        const [mx, my] = onSheet(lineEnd(d.obj, d.how, f.w, f.h));
        let [x1, y1] = [mx + dx, my + dy];
        // Shift: across, down, or at 45°.
        if (e.shiftKey) {
            const [w, h] = [Math.abs(x1 - x0), Math.abs(y1 - y0)];
            if (w < h / 2 || h < w / 2) {
                if (w < h) x1 = x0;
                else y1 = y0;
            } else {
                const k = Math.max(w, h);
                x1 = x0 + Math.sign(x1 - x0 || 1) * k;
                y1 = y0 + Math.sign(y1 - y0 || 1) * k;
            }
        }
        // 枠線に合わせる (or Alt): the end moved to the nearest corner of the cells.
        else if (saved.snapGrid || e.altKey) [x1, y1] = [nearestBorder(true, x1), nearestBorder(false, y1)];
        // (From start to end: flipped where the end is left of or above the start.)
        const [sx, sy, ex, ey] = d.how === "end" ? [x0, y0, x1, y1] : [x1, y1, x0, y0];
        d.now = { x: Math.min(sx, ex), y: Math.min(sy, ey), w: Math.abs(ex - sx), h: Math.abs(ey - sy), flipH: ex < sx, flipV: ey < sy };
        drawLineAt(d, d.now);
    }
    // The line itself drawn in a box (a copy of it: the object hidden meanwhile, not turned): its
    // straight paths from end to end, the others stretched to the box; flipped as it goes.
    function drawLineAt(d, n) {
        if (!d.ghost) {
            d.ghost = copyOfObject(d.box);
            d.ghost.classList.add("lineend");
            d.ghost.style.transform = "none";
            d.box.classList.add("sizing");
            d.paths = [...d.ghost.querySelectorAll("svg > g path")].map((p) => [p, p.getAttribute("d")]);
            // Its arrowheads its own (those of the object hidden are not seen).
            d.ghost.querySelectorAll("marker[id]").forEach((m) => {
                const id = m.id;
                m.id = `${id}-drag`;
                d.ghost.querySelectorAll(`[marker-start="url(#${id})"], [marker-end="url(#${id})"]`).forEach((p) => {
                    for (const a of ["marker-start", "marker-end"]) if (p.getAttribute(a) === `url(#${id})`) p.setAttribute(a, `url(#${m.id})`);
                });
            });
        }
        Object.assign(d.ghost.style, { left: `${n.x}px`, top: `${n.y}px`, width: `${n.w}px`, height: `${n.h}px` });
        const svg = d.ghost.querySelector("svg");
        const g = svg && svg.querySelector(":scope > g");
        if (!g) return;
        // (In points, as the page draws shapes; a line across or down is not of no size.)
        const [W, H] = [Math.max(n.w, 0.01) * 0.75, Math.max(n.h, 0.01) * 0.75];
        const [fw, fh] = [Math.max(d.from.w, 0.01) * 0.75, Math.max(d.from.h, 0.01) * 0.75];
        svg.setAttribute("viewBox", `0 0 ${W} ${H}`);
        const flip = `translate(${n.flipH ? W : 0},${n.flipV ? H : 0}) scale(${n.flipH ? -1 : 1},${n.flipV ? -1 : 1})`;
        const straight = /^\s*M\s*[-\d.e]+[ ,]+[-\d.e]+\s*L\s*[-\d.e]+[ ,]+[-\d.e]+\s*$/i;
        if (d.paths.every(([, p]) => straight.test(p || ""))) {
            g.setAttribute("transform", flip);
            for (const [p] of d.paths) p.setAttribute("d", `M0,0 L${W},${H}`);
        } else g.setAttribute("transform", `${flip} scale(${W / fw},${H / fh})`);
    }
    // A line whose end was dragged: its box and its flips (no longer turned: its ends say where
    // it goes).
    function endLineDrag(d) {
        const n = d.now;
        if (!view || busy || !movable(d.obj)) {
            unmove(d);
            return;
        }
        const op = { op: "object", sheet: view.sheet.name, ...target(d.obj), ...anchorOf(Math.max(0, n.x), Math.max(0, n.y)), width: Math.max(0, Math.round(n.w)), height: Math.max(0, Math.round(n.h)), flipH: n.flipH, flipV: n.flipV };
        pickAfter(keyOf(d.obj));
        // (Turned: first not turned, then placed, so that the box placed is not turned again.)
        // (Sent: the line stays drawn so until the sheet is drawn again.)
        if (postEdit(d.obj.rot ? [{ op: "object", sheet: view.sheet.name, ...target(d.obj), rotation: 0 }, op] : [op])) undrag = () => unmove(d);
        else unmove(d);
    }
    function dragNotMade() {
        if (undrag) undrag();
        undrag = null;
    }
    // An object moved with panes frozen: where it goes on the sheet is where it is seen — over
    // the frozen rows (columns), whose cells do not scroll, at those cells; past them, at the
    // cells scrolled there (it is seen moved, from where it was seen: in a frozen pane or not).
    function intoPanes(d, x, y) {
        const v = view;
        if (!v || !(v.fr || v.fc)) return [x, y];
        const g = $("grid");
        const z = Z();
        const [sx, sy] = [g.scrollLeft / z, g.scrollTop / z];
        const seenX = d.pin0.includes("x") ? x : x - sx;
        const seenY = d.pin0.includes("y") ? y : y - sy;
        const [fx, fy] = [v.fc ? columnLeft(v, v.fc) : -Infinity, v.fr ? rowTop(v, v.fr) : -Infinity];
        return [seenX < fx ? seenX : seenX + sx, seenY < fy ? seenY : seenY + sy];
    }
    function placeBox(box, x, y) {
        Object.assign(box.style, { left: `${x}px`, top: `${y}px` });
    }
    // The preset a shape is drawn with (with its own adjust values; null for what has none, or
    // before the presets are read).
    function presetOf(obj) {
        if (obj.adjust && obj.adjust.path) return obj.adjust;
        return obj.prst && previewDefs ? previewDefs[obj.prst] || null : null;
    }
    // The copy of a shape (`drawn`: its paths, `drawnPaths`) drawn at w × h (px): its outline
    // made again in the points of its SVG, so that its corners and its line are not stretched.
    function reshapeCopy(copy, drawn, obj, w, h) {
        const svg = copy.querySelector(":scope > .shape > svg, :scope > .refl > .shape > svg");
        if (!svg) return;
        const [W, H] = [Math.max(0.01, w * 0.75), Math.max(0.01, h * 0.75)];
        svg.setAttribute("viewBox", `0 0 ${W} ${H}`);
        const def = drawn.def;
        const adj = adjustValues(def);
        for (const [p, i] of drawn.paths) p.setAttribute("d", shapeOutline({ ...def, path: [def.path[i]] }, adj, W, H));
        const g = svg.querySelector(":scope > g");
        if (g && (obj.flipH || obj.flipV)) g.setAttribute("transform", `translate(${obj.flipH ? W : 0},${obj.flipV ? H : 0}) scale(${obj.flipH ? -1 : 1},${obj.flipV ? -1 : 1})`);
    }
    // A copy of an object's box (without its handles), half seen and not in the mouse's way.
    function copyOfObject(box) {
        const c = box.cloneNode(true);
        c.querySelectorAll(".objframe").forEach((f) => f.remove());
        c.classList.remove("on", "framed", "movable");
        c.classList.add("objcopy");
        c.removeAttribute("title");
        return view.layer.appendChild(c);
    }
    // The objects back as they were (a move or a size not made).
    function unmove(d) {
        if (d.ghost) d.ghost.remove();
        d.box.classList.remove("sizing");
        placeBox(d.box, d.from.x, d.from.y);
        if (d.how === "move") pinTo(d.box, d.pin0);
        if (d.pin !== undefined) d.box.style.transform = d.pin;
        for (const g of d.group || []) {
            placeBox(g.obj.box, g.from.x, g.from.y);
            pinTo(g.obj.box, pinOf(view, g.from, true));
        }
    }
    // The border of a column (`cols`) or a row nearest a point of the sheet.
    function nearestBorder(cols, p) {
        const v = view;
        const at = cols ? (i) => columnLeft(v, i) : (i) => rowTop(v, i);
        const i = lineAt(cols ? v.cols : v.rowNumbers(), at, p);
        const [a, b] = [at(i), at(i + 1)];
        return p - a <= b - p ? a : b;
    }
    function snapBox(how, x, y, w, h) {
        if (how === "move") {
            const [l, r] = [nearestBorder(true, x), nearestBorder(true, x + w)];
            x = Math.abs(l - x) <= Math.abs(r - x - w) ? l : r - w;
            const [t, b] = [nearestBorder(false, y), nearestBorder(false, y + h)];
            y = Math.abs(t - y) <= Math.abs(b - y - h) ? t : b - h;
            return [x, y, w, h];
        }
        if (how.includes("w")) [x, w] = [nearestBorder(true, x), x + w - nearestBorder(true, x)];
        if (how.includes("e")) w = nearestBorder(true, x + w) - x;
        if (how.includes("n")) [y, h] = [nearestBorder(false, y), y + h - nearestBorder(false, y)];
        if (how.includes("s")) h = nearestBorder(false, y + h) - y;
        return [x, y, Math.max(0, w), Math.max(0, h)];
    }
    function endObjectDrag() {
        const d = objDrag;
        objDrag = null;
        if (!d || !d.now) return;
        if (d.redraw) cancelAnimationFrame(d.redraw);
        swallowClick = true;
        setTimeout(() => (swallowClick = false));
        if (d.how === "start" || d.how === "end") {
            endLineDrag(d);
            return;
        }
        const sized = d.how !== "rot" && d.how !== "adj" && d.how !== "move";
        // (A size sent: its copy stays until the sheet is drawn again, as the object is hidden.)
        if (d.ghost && !sized) d.ghost.remove();
        if (d.how === "rot") {
            if (objectEdit(d.obj, { rotation: d.now.rot })) undrag = () => unmove(d);
            else unmove(d);
        } else if (d.how === "adj") endAdjust(d);
        else if (moveObjects([[d.obj, d.now], ...(d.group || []).filter((g) => g.now).map((g) => [g.obj, g.now])])) undrag = () => unmove(d);
        else unmove(d);
    }

    // The arrow keys move the selected objects by a pixel (Ctrl: by 10).
    function nudgeObjects(dr, dc, far) {
        if (busy) return;
        const step = far ? 10 : 1;
        moveObjects(selectedObjects().filter((o) => movable(o) && o.box).map((o) => {
            const b = boxOfObject(o.box);
            return [o, { x: b.x + dc * step, y: b.y + dr * step, w: b.w, h: b.h }];
        }));
    }

    // ---- 図形の書式: the fill, the line, the rotation, the order of the object selected

    // What can be given a fill (a shape, a picture; not a line, a group or a chart), a line, a
    // rotation (not a chart).
    const canFill = (obj) => movable(obj) && (obj.el === "sp" || obj.el === "pic");
    const canLine = (obj) => movable(obj) && (obj.el === "sp" || obj.el === "pic" || obj.el === "cxnSp");
    const canTurn = (obj) => movable(obj) && !!obj.el && obj.el !== "graphicFrame";
    // What the text box of a shape's geometry leaves out of the shape at the height `h` (pt):
    // [across, down] in pt, from `room` (`textBox.room`: [height, across, down] at heights going
    // up), between them in proportion, beyond them in proportion to the height; [0, 0] without.
    function textRoom(room, h) {
        if (!room || !room.length) return [0, 0];
        const [first, last] = [room[0], room[room.length - 1]];
        if (h <= first[0]) return [first[1], (first[2] * h) / first[0]];
        if (h >= last[0]) return [last[1], (last[2] * h) / last[0]];
        const i = room.findIndex((s) => s[0] >= h);
        const [a, z] = [room[i - 1], room[i]];
        const k = (h - a[0]) / (z[0] - a[0]);
        return [a[1] + (z[1] - a[1]) * k, a[2] + (z[2] - a[2]) * k];
    }
    // The height (pt) of a shape whose text box (`room`, as `textRoom`) is `need` pt tall.
    function heightForText(room, need) {
        if (!room || !room.length) return need;
        const inside = (s) => s[0] - s[2];
        const i = room.findIndex((s) => inside(s) >= need);
        if (i <= 0) {
            const s = i < 0 ? room[room.length - 1] : room[0];
            return (need * s[0]) / Math.max(1e-6, inside(s));
        }
        const [a, z] = [room[i - 1], room[i]];
        return a[0] + ((z[0] - a[0]) * (need - inside(a))) / Math.max(1e-6, inside(z) - inside(a));
    }
    // テキストに合わせて図形のサイズを調整する: the box of the shape for its text `w` × `h` px
    // (without its margins), as Excel sizes it: its geometry's text box (an oval's inside it, a
    // diamond's half of it) as tall as the text and its margins, as wide too when it does not
    // wrap it; the side its text is aligned to staying where it is (top, middle or bottom; left,
    // center or right: `align`, CSS's).
    function fittedBox(obj, w, h, align) {
        const tb = obj.textBox;
        const b = boxOfObject(obj.box);
        const [l, t, r, bt] = tb.inset.map((pt) => (pt * 4) / 3);
        const nh = (heightForText(tb.room, ((h + t + bt) * 3) / 4) * 4) / 3;
        const y = tb.anchor === "ctr" ? b.y + (b.h - nh) / 2 : tb.anchor === "b" ? b.y + b.h - nh : b.y;
        let [x, nw] = [b.x, b.w];
        if (!tb.wrap) {
            nw = w + l + r + (textRoom(tb.room, (nh * 3) / 4)[0] * 4) / 3;
            if (align === "center") x = b.x + (b.w - nw) / 2;
            else if (align === "right") x = b.x + b.w - nw;
        }
        return { ...anchorOf(Math.max(0, x), Math.max(0, y)), width: Math.max(0, Math.round(nw)), height: Math.max(0, Math.round(nh)) };
    }
    // The widest of the lines of `text` in the font of the element `node` (px).
    function linesWidth(node, text) {
        const cs = getComputedStyle(node);
        measurer.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
        return Math.max(0, ...String(text).split(/\r\n|\r|\n/).map((line) => measurer.measureText(line).width));
    }
    // The box of the shape for the text it has (テキストに合わせて図形のサイズを調整する turned on).
    function fittedHeight(obj) {
        const t = obj.box && obj.box.querySelector(".stext");
        if (!t || !t.offsetHeight) return {};
        const k = t.getBoundingClientRect().height / t.offsetHeight || 1;
        const range = document.createRange();
        range.selectNodeContents(t);
        const r = range.getBoundingClientRect();
        const p = t.querySelector("p");
        return fittedBox(obj, r.width / k, r.height / k, p ? p.style.textAlign : "left");
    }
    function objectEdit(obj, change) {
        if (!movable(obj) || busy || !view) return false;
        pickAfter(keyOf(obj));
        return postEdit([{ op: "object", sheet: view.sheet.name, ...target(obj), ...change }]);
    }
    // The objects selected changed at once: `changeOf(obj)` is the change of each (null: not
    // that one, as a fill is not a control's).
    function editSelected(changeOf) {
        if (busy || !view) return;
        const ops = [];
        for (const obj of selectedObjects()) {
            const change = movable(obj) && changeOf(obj);
            if (change) ops.push({ op: "object", sheet: view.sheet.name, ...target(obj), ...change });
        }
        if (!ops.length) return;
        pickAfter(keyOf(selectedObj));
        postEdit(ops);
    }
    // Turned by `by` degrees (clockwise), as 右へ 90 度回転 turns it.
    const turnChange = (obj, by) => canTurn(obj) && { rotation: ((((obj.rot || 0) + by) % 360) + 360) % 360 };
    // 上下反転 / 左右反転: flipped as it is seen, a turned object turned the other way too.
    function flipChange(obj, vertical) {
        if (!canTurn(obj)) return null;
        const change = vertical ? { flipV: !obj.flipV } : { flipH: !obj.flipH };
        if (obj.rot) change.rotation = (360 - obj.rot) % 360;
        return change;
    }

    // ---- 配置 (オブジェクトの配置): the objects selected lined up by their sides or centers, or
    // spread evenly between the first and the last (as Excel, by the boxes they are seen in,
    // turned)

    // The box an object is seen in (turned as it is): its left, top, right and bottom.
    function seenBox(obj) {
        const b = boxOfObject(obj.box);
        const t = ((obj.rot || 0) * Math.PI) / 180;
        const [c, s] = [Math.abs(Math.cos(t)), Math.abs(Math.sin(t))];
        const [hw, hh] = [(b.w * c + b.h * s) / 2, (b.w * s + b.h * c) / 2];
        const [cx, cy] = [b.x + b.w / 2, b.y + b.h / 2];
        return { box: b, l: cx - hw, t: cy - hh, r: cx + hw, b: cy + hh };
    }
    const alignable = () => selectedObjects().filter((o) => movable(o) && o.box);
    // `how`: left, center, right, top, middle, bottom; spreadH, spreadV (three or more).
    function alignObjects(how) {
        if (pointsEdit) return alignPoints(how);
        const list = alignable().map((obj) => ({ obj, ...seenBox(obj) }));
        if (list.length < (how.startsWith("spread") ? 3 : 2) || busy) return;
        const min = (k) => Math.min(...list.map((o) => o[k]));
        const max = (k) => Math.max(...list.map((o) => o[k]));
        const across = how === "left" || how === "center" || how === "right" || how === "spreadH";
        const [lo, hi] = across ? ["l", "r"] : ["t", "b"];
        const to = new Map();
        if (how === "left" || how === "top") for (const o of list) to.set(o, min(lo));
        else if (how === "right" || how === "bottom") for (const o of list) to.set(o, max(hi) - (o[hi] - o[lo]));
        else if (how === "center" || how === "middle") for (const o of list) to.set(o, (min(lo) + max(hi)) / 2 - (o[hi] - o[lo]) / 2);
        else {
            // The first and the last stay; the space between the others is the same.
            const order = list.slice().sort((a, b) => a[lo] + a[hi] - (b[lo] + b[hi]));
            const [first, last] = [order[0], order[order.length - 1]];
            const sizes = order.reduce((n, o) => n + o[hi] - o[lo], 0);
            const gap = (last[hi] - first[lo] - sizes) / (order.length - 1);
            let at = first[lo];
            for (const o of order) {
                to.set(o, at);
                at += o[hi] - o[lo] + gap;
            }
        }
        const moves = [];
        for (const o of list) {
            const by = to.get(o) - o[lo];
            if (Math.abs(by) < 0.5) continue;
            const b = o.box;
            moves.push([o.obj, across ? { ...b, x: b.x + by } : { ...b, y: b.y + by }]);
        }
        if (moves.length) moveObjects(moves);
    }
    const ORDERS = [
        ["front", T("最前面へ移動", "Bring to Front")],
        ["forward", T("前面へ移動", "Bring Forward")],
        ["backward", T("背面へ移動", "Send Backward")],
        ["back", T("最背面へ移動", "Send to Back")],
    ];
    const LINE_WIDTHS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];
    // 配置's items: [how, icon, label, title], by group.
    const ALIGNS = [
        [
            ["left", "alignLeft", T("左揃え", "Align Left"), T("選択したオブジェクトの左端を揃えます", "Aligns the left edges of the selected objects")],
            ["center", "alignCenter", T("左右中央揃え", "Align Center"), T("選択したオブジェクトを左右の中央で揃えます", "Aligns the selected objects on their horizontal centers")],
            ["right", "alignRight", T("右揃え", "Align Right"), T("選択したオブジェクトの右端を揃えます", "Aligns the right edges of the selected objects")],
        ],
        [
            ["top", "alignTop", T("上揃え", "Align Top"), T("選択したオブジェクトの上端を揃えます", "Aligns the top edges of the selected objects")],
            ["middle", "alignMiddle", T("上下中央揃え", "Align Middle"), T("選択したオブジェクトを上下の中央で揃えます", "Aligns the selected objects on their vertical centers")],
            ["bottom", "alignBottom", T("下揃え", "Align Bottom"), T("選択したオブジェクトの下端を揃えます", "Aligns the bottom edges of the selected objects")],
        ],
        [
            ["spreadH", "spreadH", T("左右に整列", "Distribute Horizontally"), T("選択したオブジェクト（3 つ以上）を左右に等間隔で並べます", "Spaces the selected objects (3 or more) evenly from left to right")],
            ["spreadV", "spreadV", T("上下に整列", "Distribute Vertically"), T("選択したオブジェクト（3 つ以上）を上下に等間隔で並べます", "Spaces the selected objects (3 or more) evenly from top to bottom")],
        ],
    ];
    // The contextual tab of the ribbon: shown while an object that can be changed is selected
    // (a shape, a picture, a chart, a control).
    function refreshShapeTools() {
        renderPane();
        placeCard();
        const ribbon = $("ribbon");
        if (!ribbon || !ribbon.showShapeTab) return;
        const obj = selected && movable(selectedObj) ? selectedObj : null;
        ribbon.showShapeTab(!!obj);
        if (!obj) return;
        // (Several selected: what any of them can be given.)
        const all = alignable();
        tools.shapeFill.disabled = tools.shapeFillMore.disabled = !all.some(canFill);
        tools.shapeLine.disabled = tools.shapeLineMore.disabled = !all.some(canLine);
        for (const key of ["forward", "forwardMore", "backward", "backwardMore"]) tools[key].disabled = all.every(isControl);
        tools.rotate.disabled = !all.some(canTurn);
        // トリミング: for one picture.
        const crops = all.length === 1 && canCrop(obj);
        tools.crop.parentNode.hidden = !crops;
        tools.crop.classList.toggle("on", !!cropEdit);
        tools.crop.setAttribute("aria-pressed", String(!!cropEdit));
        // グラフ: for one chart of a kind `chart` changes.
        tools.chartGroup.hidden = !(all.length === 1 && chartModel(obj));
        const b = boxOfObject(selected);
        tools.objHeight.setCm(cmOf(b.h));
        tools.objWidth.setCm(cmOf(b.w));
    }
    function cmOf(px) {
        return Math.round(((px * 2.54) / 96) * 100) / 100;
    }
    // A box of centimeters with its spin buttons (as Excel's サイズ): `set` takes what is typed.
    // (`unit`: another unit, its step and its limit; 線の幅 is points.)
    function sizeBox(into, label, set, unit) {
        const { name = "cm", step = 0.1, min = 0, max = 1000 } = unit || {};
        const wrap = into.appendChild(el("span", "spinbox"));
        const input = wrap.appendChild(el("input"));
        input.type = "text";
        input.title = label;
        input.setAttribute("aria-label", label);
        input.spellcheck = false;
        input.autocomplete = "off";
        let now = null;
        const show = () => (input.value = now === null ? "" : !name || name === "°" || name === "%" ? `${now}${name}` : `${now} ${name}`);
        const take = (cm) => {
            if (!isFinite(cm)) return show();
            cm = Math.round(Math.min(Math.max(cm, min), max) * 100) / 100;
            if (cm === now) return show();
            now = cm;
            show();
            set(cm);
        };
        input.addEventListener("change", () => take(parseFloat(input.value)));
        input.addEventListener("keydown", (e) => {
            if (e.key === "ArrowUp" || e.key === "ArrowDown") {
                e.preventDefault();
                take((parseFloat(input.value) || 0) + (e.key === "ArrowUp" ? step : -step));
            } else if (e.key === "Escape") {
                e.preventDefault();
                show();
                focusGrid();
            } else if (e.key === "Enter") {
                // (Not the grid's Enter too, which would move the active cell.)
                e.preventDefault();
                e.stopPropagation();
                input.blur();
                focusGrid();
            }
        });
        const spins = wrap.appendChild(el("span", "spins"));
        for (const [cls, by, label] of [["chev up", step, T("増やす", "Increase")], ["chev", -step, T("減らす", "Decrease")]]) {
            const b = spins.appendChild(el("button"));
            b.appendChild(el("span", cls));
            b.setAttribute("aria-label", label);
            b.type = "button";
            b.tabIndex = -1;
            b.addEventListener("click", () => take((parseFloat(input.value) || 0) + by));
        }
        wrap.setCm = (cm) => {
            now = cm;
            if (document.activeElement !== input) show();
        };
        wrap.input = input;
        return wrap;
    }

