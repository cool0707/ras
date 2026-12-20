    // ---- ページ レイアウト: how the sheet is printed (ページ設定: the paper, the margins, the
    // header and footer, the title rows and columns), the sheet shown as its pages (表示 >
    // ページ レイアウト, 印刷プレビュー) and printing. The pages are the ones the page break
    // preview shows (`sheet.pages`); each is drawn from the grid's own cells.

    // CSS pixels in a point (the cells are drawn at 96 to the inch).
    const PX = 96 / 72;
    const CM = 2.54;
    // The papers offered (`XlPaperSize`), by the names the edit `pageSetup` takes.
    const PAPERS = [
        [9, "a4", "A4"],
        [8, "a3", "A3"],
        [11, "a5", "A5"],
        [12, "b4", "B4 (JIS)"],
        [13, "b5", "B5 (JIS)"],
        [1, "letter", T("レター", "Letter")],
        [5, "legal", T("リーガル", "Legal")],
        [43, "hagaki", T("はがき", "Japanese Postcard")],
    ];
    // 余白: 標準, 広い, 狭い (inches: left, right, top, bottom, header, footer).
    const MARGINS = [
        ["normal", T("標準", "Normal"), [0.7, 0.7, 0.75, 0.75, 0.3, 0.3]],
        ["wide", T("広い", "Wide"), [1, 1, 1, 1, 0.5, 0.5]],
        ["narrow", T("狭い", "Narrow"), [0.25, 0.25, 0.75, 0.75, 0.3, 0.3]],
    ];
    const MARGIN_KEYS = ["left", "right", "top", "bottom", "header", "footer"];
    const pageOf = (sheet) =>
        sheet.page || { paperSize: 9, paper: [595.28, 841.89], orientation: "portrait", scale: 100, fit: false, fitWide: 1, fitTall: 1, margins: MARGINS[0][2], header: ["", "", ""], footer: ["", "", ""], titleRows: null, titleColumns: null, order: "downThenOver", firstPageNumber: null, draft: false, printComments: "none", printErrors: "displayed", differentFirst: false, differentOddEven: false, scaleWithDoc: true, alignWithMargins: true, firstHeader: ["", "", ""], firstFooter: ["", "", ""], evenHeader: ["", "", ""], evenFooter: ["", "", ""], pictures: {} };
    // The headers and footers (the edit's names, and the pages they are of) and their sections,
    // as the pictures' places name them (`LH`, `CFFIRST`).
    const HF_KINDS = [
        ["header", "H", ""],
        ["footer", "F", ""],
        ["evenHeader", "H", "EVEN"],
        ["evenFooter", "F", "EVEN"],
        ["firstHeader", "H", "FIRST"],
        ["firstFooter", "F", "FIRST"],
    ];
    const SIDES = ["left", "center", "right"];
    // The name `pictures` of the edit gives a place (`leftHeader`, `firstCenterFooter`).
    const pictureKey = (at) => {
        const side = SIDES["LCR".indexOf(at[0])];
        const part = at[1] === "H" ? "Header" : "Footer";
        const rest = at.slice(2);
        return rest === "" ? side + part : (rest === "FIRST" ? "first" : "even") + side[0].toUpperCase() + side.slice(1) + part;
    };
    const cm = (inches) => Math.round(inches * CM * 100) / 100;
    function setPage(change) {
        if (!view) return;
        postEdit([{ op: "pageSetup", sheet: view.sheet.name, ...change }]);
    }
    const rowsText = (p) => (p ? `$${p[0] + 1}:$${p[1] + 1}` : "");
    const colsText = (p) => (p ? `$${colName(p[0])}:$${colName(p[1])}` : "");

    // The pages printed: the sheet's, and after them (コメントとメモ: シートの末尾) the notes of
    // the cells printed, as many to a page as its lines hold: [{ notes: [{ r, c, text }] }].
    function printedPages(v) {
        const list = pageList(v.sheet);
        const setup = pageOf(v.sheet);
        if (setup.printComments !== "atEnd") return list;
        const inside = (n) => list.some((p) => n.r >= p.r1 && n.r <= p.r2 && n.c >= p.c1 && n.c <= p.c2);
        const notes = (v.sheet.notes || []).filter(inside).sort((a, b) => a.r - b.r || a.c - b.c);
        const H = setup.paper[1] * PX;
        const [, , mt, mb] = setup.margins.map((x) => x * 72 * PX);
        const room = Math.max(1, Math.floor((H - mt - mb) / (bookFont(v.sheet).size * PX * 1.5)));
        const out = list.slice();
        let page = null;
        let used = 0;
        for (const n of notes) {
            const lines = 3 + String(n.text || "").split("\n").length;
            if (!page || (used + lines > room && page.notes.length)) {
                page = { notes: [] };
                out.push(page);
                used = 0;
            }
            page.notes.push(n);
            used += lines;
        }
        return out;
    }

    // The pages of the sheet in the order they are printed: [{ r1, c1, r2, c2 }].
    function pageList(sheet) {
        const p = sheet.pages;
        if (!p) return [];
        const out = [];
        const spans = (starts, last) => starts.map((x, i) => [x, (i + 1 < starts.length ? starts[i + 1] : last + 1) - 1]);
        for (const a of p.areas) {
            const rows = spans([a.r1, ...a.rows], a.r2);
            const cols = spans([a.c1, ...a.cols], a.c2);
            const order = p.across ? rows.flatMap((r) => cols.map((c) => [r, c])) : cols.flatMap((c) => rows.map((r) => [r, c]));
            for (const [[r1, r2], [c1, c2]] of order) out.push({ r1, c1, r2, c2 });
        }
        return out;
    }

    // A header or footer section as it is printed: the codes Excel writes (&P the page, &N the
    // pages, &D the date, &T the time, &F the file, &A the sheet, && an ampersand; &B &I &U &E
    // &S &X &Y, &"font,style", &nn the size, &Krrggbb the color) taken out of its text.
    function headerText(node, text, ctx) {
        const st = { b: false, i: false, u: false, e: false, s: false, x: 0, size: null, font: null, color: null };
        let run = "";
        const flush = () => {
            if (!run) return;
            const span = node.appendChild(el("span", null, run));
            if (st.b) span.style.fontWeight = "bold";
            if (st.i) span.style.fontStyle = "italic";
            const lines = [st.u || st.e ? "underline" : "", st.s ? "line-through" : ""].filter(Boolean).join(" ");
            if (lines) span.style.textDecoration = lines;
            if (st.e) span.style.textDecorationStyle = "double";
            if (st.size) span.style.fontSize = `${st.size}pt`;
            if (st.font) span.style.fontFamily = fontFamily(st.font);
            if (st.color) span.style.color = st.color;
            if (st.x) {
                span.style.verticalAlign = st.x > 0 ? "super" : "sub";
                span.style.fontSize = "70%";
            }
            run = "";
        };
        const now = ctx.now || new Date();
        const chars = [...text];
        for (let i = 0; i < chars.length; i++) {
            const c = chars[i];
            if (c !== "&" || i + 1 >= chars.length) {
                run += c;
                continue;
            }
            const k = chars[++i];
            if (k === '"') {
                const end = chars.indexOf('"', i + 1);
                const [name, style = ""] = chars.slice(i + 1, end < 0 ? chars.length : end).join("").split(",");
                i = end < 0 ? chars.length : end;
                flush();
                st.font = name && name !== "-" ? name : null;
                st.b = /bold|太字/i.test(style);
                st.i = /italic|斜体/i.test(style);
            } else if (/[0-9]/.test(k)) {
                let n = k;
                while (n.length < 3 && /[0-9]/.test(chars[i + 1] || "")) n += chars[++i];
                flush();
                st.size = Number(n);
            } else {
                switch (k.toUpperCase()) {
                    case "&":
                        run += "&";
                        break;
                    case "P":
                        run += String(ctx.page);
                        break;
                    case "N":
                        run += String(ctx.pages);
                        break;
                    case "D":
                        run += `${now.getFullYear()}/${now.getMonth() + 1}/${now.getDate()}`;
                        break;
                    case "T":
                        run += `${now.getHours()}:${String(now.getMinutes()).padStart(2, "0")}`;
                        break;
                    case "F":
                        run += ctx.file;
                        break;
                    case "A":
                        run += ctx.sheet;
                        break;
                    case "K": {
                        const hex = chars.slice(i + 1, i + 7).join("");
                        i += 6;
                        flush();
                        st.color = /^[0-9a-f]{6}$/i.test(hex) ? `#${hex}` : null;
                        break;
                    }
                    case "B":
                    case "I":
                    case "U":
                    case "E":
                    case "S": {
                        flush();
                        const key = k.toLowerCase();
                        st[key] = !st[key];
                        break;
                    }
                    case "X":
                    case "Y": {
                        flush();
                        const way = k.toUpperCase() === "X" ? 1 : -1;
                        st.x = st.x === way ? 0 : way;
                        break;
                    }
                    // The section's picture (ヘッダーの画像), at its size.
                    case "G": {
                        flush();
                        const pic = ctx.picture;
                        if (pic && pic.src) {
                            const img = node.appendChild(el("img"));
                            img.src = pic.src;
                            img.alt = pic.title || "";
                            Object.assign(img.style, { width: `${pic.width * PX}px`, height: `${pic.height * PX}px`, verticalAlign: "bottom" });
                        }
                        break;
                    }
                    // (&Z the folder: not known here.)
                    default:
                        break;
                }
            }
        }
        flush();
        return node;
    }

    // The cells of the rows r1..r2 and the columns c1..c2 as the grid draws them: copies of its
    // rows, clipped to the columns, with the objects over them.
    function pagePiece(v, r1, r2, c1, c2, setup) {
        const sheet = v.sheet;
        // (The grid is drawn as far as it is seen: as far as the piece, first.)
        if (v === view && (r2 >= v.nrows || c2 >= v.ncols)) grow(r2, c2);
        const sum = (size, a, b) => {
            let s = 0;
            for (let i = a; i <= b; i++) s += Math.max(0, size(sheet, i));
            return s;
        };
        const [w, h] = [sum(width, c1, Math.min(c2, v.ncols - 1)), sum(height, r1, Math.min(r2, v.nrows - 1))];
        const box = el("div", "ppiece");
        Object.assign(box.style, { width: `${w}px`, height: `${h}px` });
        // (From the row a merged cell that reaches into them starts at.)
        let r0 = r1;
        for (const m of sheet.merges) if (m[0] < r1 && m[2] >= r1) r0 = Math.min(r0, m[0]);
        const [x, y] = [sum(width, 0, c1 - 1), sum(height, r0, r1 - 1)];
        const table = box.appendChild(v.table.cloneNode(false));
        // (簡易印刷: no gridlines, no objects.)
        table.className = setup.printGridlines && !setup.draft ? "pgrid" : "nogrid";
        // セルのエラー: as they show, or printed blank, as -- or as #N/A.
        const errorAs = { blank: "", dash: "--", NA: "#N/A" }[setup.printErrors];
        Object.assign(table.style, { width: `${v.width}px`, marginLeft: `${-x}px`, marginTop: `${-y}px` });
        const group = table.appendChild(v.table.querySelector("colgroup").cloneNode(true));
        group.firstChild.remove();
        const body = table.appendChild(el("tbody"));
        // (The rows without their cells drawn with them, to be copied.)
        if (v.wetRows) v.wetRows(r0, r2);
        for (let r = r0; r <= r2; r++) {
            const tr = v.trs.get(r);
            if (!tr) continue;
            const copy = tr.cloneNode(true);
            // (Which cell each is, for a click on it.)
            for (let i = 1; i < tr.children.length; i++) {
                const td = copy.children[i];
                td.r = tr.children[i].r;
                td.c = tr.children[i].c;
                // What the screen adds to a cell is not printed; a frozen cell is where its row is.
                if (td.classList.contains("frz")) td.style.top = td.style.left = "";
                td.classList.remove("chg", "filter", "tfilter", "filtered", "frz", "fzr", "fzc", "unlk", "haserr");
                td.removeAttribute("title");
                const cell = tr.children[i].cell;
                if (errorAs !== undefined && cell && cell.k === "error") td.textContent = errorAs;
                // The borders at the page's left and top edges (the cells before them, which
                // draw them on the screen, are not printed).
                if (td.c === c1 || td.r === r1) v.paintBorders(td, { left: td.c === c1, top: td.r === r1 });
            }
            copy.firstChild.remove();
            copy.classList.remove("gap");
            body.appendChild(copy);
        }
        for (const mark of table.querySelectorAll(".notemark, .errmark, .threadmark")) mark.remove();
        // The objects, from the corner of the piece.
        if (v.layer.children.length && !setup.draft) {
            const objs = box.appendChild(v.layer.cloneNode(true));
            objs.style.left = `${-(v.head + x)}px`;
            objs.style.top = `${-(v.table.tHead.offsetHeight + sum(height, 0, r1 - 1))}px`;
            for (const o of objs.querySelectorAll(".on")) o.classList.remove("on", "framed");
            for (const o of objs.querySelectorAll(".handle, .objframe")) o.remove();
        }
        return { box, w, h };
    }
    // The headings of the columns c1..c2 (or the rows r1..r2), printed with 見出し > 印刷.
    function pageHeads(v, a, b, columns) {
        const box = el("div", `ppheads ${columns ? "c" : "r"}`);
        for (let i = a; i <= b; i++) {
            const size = Math.max(0, (columns ? width : height)(v.sheet, i));
            if (!size) continue;
            const h = box.appendChild(el("div", null, columns ? colName(i) : String(i + 1)));
            h.style[columns ? "width" : "height"] = `${size}px`;
        }
        return box;
    }

    // A page of the sheet on its paper: the cells at the scale they are printed at inside the
    // margins (with the title rows and columns on the pages after them), the header and the
    // footer. `n`: its number among `total` pages (from 0).
    function paperOf(v, page, n, total) {
        const sheet = v.sheet;
        const setup = pageOf(sheet);
        const pages = sheet.pages || {};
        const [W, H] = setup.paper.map((x) => x * PX);
        const [ml, mr, mt, mb, mh, mf] = setup.margins.map((x) => x * 72 * PX);
        const paper = el("div", "paper");
        Object.assign(paper.style, { width: `${W}px`, height: `${H}px` });
        paper.page = n;
        const first = setup.firstPageNumber === null || setup.firstPageNumber === undefined ? 1 : setup.firstPageNumber;
        const ctx = { page: first + n, pages: total, sheet: sheet.name, file: document.title };
        // The header and footer of the page: the first page's (先頭ページのみ別指定), the even
        // pages' (奇数/偶数ページ別指定), or the others'.
        const which = setup.differentFirst && n === 0 ? "FIRST" : setup.differentOddEven && n % 2 === 1 ? "EVEN" : "";
        for (const [key, cls, at] of [["header", "pphead", mh], ["footer", "ppfoot", mf]]) {
            const [name, letter] = HF_KINDS.find((k) => k[1] === (key === "header" ? "H" : "F") && k[2] === which);
            const texts = setup[name] || ["", "", ""];
            const line = paper.appendChild(el("div", cls));
            Object.assign(line.style, { left: `${ml}px`, right: `${mr}px`, [key === "header" ? "top" : "bottom"]: `${at}px` });
            line.style.font = `${bookFont(sheet).size}pt ${bookFont(sheet).css}`;
            line.style.minHeight = `${Math.max(8, (key === "header" ? mt : mb) - at - 4)}px`;
            texts.forEach((text, i) => headerText(line.appendChild(el("div", ["l", "c", "r"][i])), text || "", { ...ctx, picture: (setup.pictures || {})["LCR"[i] + letter + which] }));
            if (!texts.some(Boolean)) line.classList.add("empty");
            line.dataset.hint = key === "header" ? T("ヘッダーの追加", "Add header") : T("フッターの追加", "Add footer");
        }
        if (!page) return paper;
        // A page of the notes (コメントとメモ: シートの末尾): each cell and its note.
        if (page.notes) {
            const list = paper.appendChild(el("div", "ppnotes"));
            Object.assign(list.style, { left: `${ml}px`, right: `${mr}px`, top: `${mt}px`, font: `${bookFont(sheet).size}pt ${bookFont(sheet).css}` });
            for (const note of page.notes) {
                const item = list.appendChild(el("div", "ppnote"));
                item.appendChild(el("div", null, T(`セル: ${address(note.r, note.c)}`, `Cell: ${address(note.r, note.c)}`)));
                item.appendChild(el("div", null, T(`コメント: ${note.text || ""}`, `Comment: ${note.text || ""}`)));
            }
            return paper;
        }
        // The pieces: the titles above and left of the page's own cells, where it starts after them.
        const tr = setup.titleRows && page.r1 > setup.titleRows[1] ? setup.titleRows : null;
        const tc = setup.titleColumns && page.c1 > setup.titleColumns[1] ? setup.titleColumns : null;
        const main = pagePiece(v, page.r1, page.r2, page.c1, page.c2, setup);
        const top = tr ? pagePiece(v, tr[0], tr[1], page.c1, page.c2, setup) : null;
        const left = tc ? pagePiece(v, page.r1, page.r2, tc[0], tc[1], setup) : null;
        const corner = tr && tc ? pagePiece(v, tr[0], tr[1], tc[0], tc[1], setup) : null;
        const heads = setup.printHeadings ? [v.head || 28, HEAD_H] : [0, 0];
        const [tw, th] = [left ? left.w : 0, top ? top.h : 0];
        const [cw, ch] = [heads[0] + tw + main.w, heads[1] + th + main.h];
        const scale = pages.scale || 1;
        const [kx, ky] = (pages.printed || [1, 1]).map((k) => k * scale);
        const [roomW, roomH] = [W - ml - mr, H - mt - mb];
        const body = paper.appendChild(el("div", "ppbody"));
        Object.assign(body.style, {
            left: `${ml + (setup.centerHorizontally ? Math.max(0, (roomW - cw * kx) / 2) : 0)}px`,
            top: `${mt + (setup.centerVertically ? Math.max(0, (roomH - ch * ky) / 2) : 0)}px`,
            width: `${cw}px`,
            height: `${ch}px`,
            transform: `scale(${kx}, ${ky})`,
        });
        const put = (piece, x, y) => {
            if (!piece) return;
            const node = piece.box || piece;
            Object.assign(node.style, { left: `${x}px`, top: `${y}px` });
            body.appendChild(node);
        };
        if (setup.printHeadings) {
            put(el("div", "ppheads corner"), 0, 0).style.cssText += `width:${heads[0]}px;height:${heads[1]}px;`;
            if (tc) put(pageHeads(v, tc[0], tc[1], true), heads[0], 0);
            put(pageHeads(v, page.c1, page.c2, true), heads[0] + tw, 0);
            if (tr) put(pageHeads(v, tr[0], tr[1], false), 0, heads[1]).style.width = `${heads[0]}px`;
            put(pageHeads(v, page.r1, page.r2, false), 0, heads[1] + th).style.width = `${heads[0]}px`;
        }
        put(corner, heads[0], heads[1]);
        put(top, heads[0] + tw, heads[1]);
        put(left, heads[0], heads[1] + th);
        put(main, heads[0] + tw, heads[1] + th);
        return paper;
    }

    // ---- 表示 > ページ レイアウト: the pages in place of the grid. A click on a cell selects it
    // (the formula bar and the ribbon work on it); it is typed into where it is on its page, as
    // in 標準 (the box typed into is put over it: `pagedBox`); a click on the header or the
    // footer opens ページ設定 there.

    let paged = null;
    const pagedScroll = {};
    function placePaged(v) {
        const was = $("paged");
        if (was) {
            if (paged && paged.sheet) pagedScroll[paged.sheet] = [was.scrollLeft, was.scrollTop];
            was.remove();
        }
        paged = null;
        if (viewMode(v.sheet) !== "pageLayout") return;
        const host = $("gridbox").appendChild(el("div"));
        host.id = "paged";
        const papers = host.appendChild(el("div", "papers"));
        const list = pageList(v.sheet);
        // (A sheet with nothing to print still has a page: its header and footer. The pages of
        // the notes are printed, not shown here; &N counts them.)
        const shown = list.length ? list.slice(0, 200) : [null];
        const total = Math.max(1, printedPages(v).length);
        shown.forEach((page, n) => papers.appendChild(paperOf(v, page, n, total)));
        if (list.length > shown.length) host.appendChild(el("div", "pagednote", T(`${list.length} ページのうち ${shown.length} ページを表示しています`, `Showing ${shown.length} of ${list.length} pages`)));
        // (The first copy of each cell, where it is typed into.)
        const cells = new Map();
        for (const td of papers.querySelectorAll(".ppiece td")) {
            const key = td.r * KEY + td.c;
            if (td.r !== undefined && !cells.has(key)) cells.set(key, td);
        }
        paged = { host, papers, sheet: v.sheet.name, cells };
        zoomPaged();
        host.addEventListener("mousedown", (e) => {
            if (e.button !== 0) return;
            const td = e.target.closest("td");
            if (td && td.r !== undefined) {
                e.preventDefault();
                // A formula being typed: the cell clicked goes into it (Shift: the range to it).
                if (entry && pointable()) {
                    const p = entry.point;
                    pointTo(e.shiftKey && p ? p.anchor : [td.r, td.c], [td.r, td.c], "cells");
                    return;
                }
                if (entry) commit(null);
                if (!entry) setSel(e.shiftKey && sel ? { kind: "cells", nr: sel.ar, nc: sel.ac, fr: td.r, fc: td.c } : { kind: "cells", nr: td.r, nc: td.c, fr: td.r, fc: td.c }, false);
                focusGrid();
            }
        });
        host.addEventListener("click", (e) => {
            const line = e.target.closest(".pphead, .ppfoot");
            if (line && editable && !runLocked()) askPageSetup("header");
        });
        host.addEventListener("dblclick", (e) => {
            const td = e.target.closest("td");
            if (!td || td.r === undefined || entry) return;
            // Run mode: `BeforeDoubleClick` first, as on the grid.
            if (runMode && view && sel) {
                postRun({ op: "doubleClick", sheet: view.sheet.name, range: address(sel.ar, sel.ac) }, (m) => {
                    if (!m.cancel && !entry) beginEntry("edit", null, "cell");
                });
                return;
            }
            beginEntry("edit", null, "cell");
        });
        const at = pagedScroll[v.sheet.name];
        if (at) host.scrollTo(at[0], at[1]);
        markPaged(false);
    }
    function zoomPaged() {
        if (paged) paged.papers.style.zoom = String(Z());
    }
    // The selection, on the pages (`scroll`: the active cell is brought into view).
    function markPaged(scroll) {
        if (!paged || !sel) return;
        for (const td of paged.papers.querySelectorAll("td.psel, td.pact")) td.classList.remove("psel", "pact");
        if (sel.kind !== "cells") return;
        let active = null;
        for (const td of paged.papers.querySelectorAll(".ppiece td")) {
            if (td.r === undefined || td.r < sel.r1 || td.r > sel.r2 || td.c < sel.c1 || td.c > sel.c2) continue;
            td.classList.add("psel");
            if (td.r === sel.ar && td.c === sel.ac && !active) active = td;
        }
        if (active) {
            active.classList.add("pact");
            if (scroll) active.scrollIntoView({ block: "nearest", inline: "nearest" });
        }
    }
    // Where the cell r, c is on the pages (its first copy): the body of its page, and its box
    // there in the body's own units (the page's scale and the zoom apply to what is put in it).
    function pagedBox(r, c) {
        const td = paged && paged.cells.get(r * KEY + c);
        if (!td) return null;
        const body = td.closest(".ppbody");
        let [x, y] = [0, 0];
        for (let n = td; n && n !== body; n = n.offsetParent) {
            x += n.offsetLeft;
            y += n.offsetTop;
        }
        return { body, x, y, w: td.offsetWidth, h: td.offsetHeight };
    }

    // ---- 印刷プレビュー and printing

    // The pages as a document to print: each paper a page of its size (`pages`: those from
    // `from` to `to`, numbered from 1; `to` null, to the end).
    function printRoot(v, pages) {
        const list = printedPages(v);
        const root = el("div");
        root.id = "printroot";
        const from = pages ? Math.max(1, pages.from || 1) : 1;
        const to = pages && pages.to ? pages.to : Infinity;
        (list.length ? list : [null]).forEach((page, n) => {
            if (n + 1 >= from && n + 1 <= to) root.appendChild(paperOf(v, page, n, Math.max(1, list.length)));
        });
        const [w, h] = pageOf(v.sheet).paper;
        const style = el("style");
        style.textContent = `@page { size: ${w}pt ${h}pt; margin: 0; }`;
        return [root, style];
    }
    // Prints the sheet: the browser's print dialog, with the pages as Excel would print them.
    // Inside VS Code (whose views cannot print) the pages are handed to the editor, which opens
    // them in the browser.
    function printPages(pages) {
        const v = view;
        if (!v) return;
        const [root, style] = printRoot(v, pages);
        if (typeof acquireVsCodeApi === "function" && vscode) {
            const css = [...document.querySelectorAll("style")].map((s) => s.textContent).join("\n");
            const html = `<!doctype html>\n<html><head><meta charset="utf-8"><title>${document.title.replace(/[<&]/g, "")}</title><style>${css}</style>${style.outerHTML}</head><body class="printing">${root.outerHTML}<scr${"ipt"}>addEventListener("load", () => setTimeout(() => print(), 200));</scr${"ipt"}></body></html>`;
            vscode.postMessage({ type: "print", html, name: document.title });
            return;
        }
        for (const old of document.querySelectorAll("#printroot, style.printpage")) old.remove();
        style.className = "printpage";
        document.head.appendChild(style);
        document.body.appendChild(root);
        const done = () => {
            root.remove();
            style.remove();
        };
        window.addEventListener("afterprint", done, { once: true });
        window.print();
    }
    // ファイル > 印刷 (Ctrl+P): the pages one at a time, as they will be printed (from the page
    // `start`, numbered from 1).
    function openPrint(start) {
        const v = view;
        if (!v) return;
        if (entry) commit(null);
        if (entry) return;
        closeMenu();
        closeDialog();
        const list = printedPages(v);
        const total = Math.max(1, list.length);
        dialog = document.body.appendChild(el("div", "dlgback printback"));
        const form = dialog.appendChild(el("form", "printview"));
        form.setAttribute("role", "dialog");
        form.tabIndex = -1;
        form.cancel = closeDialog;
        const bar = form.appendChild(el("div", "printbar"));
        const button = (label, title, act, cls) => {
            const b = bar.appendChild(el("button", cls || null, label));
            b.type = "button";
            b.title = title || label;
            b.addEventListener("click", act);
            return b;
        };
        button(T("印刷", "Print"), T("印刷: ブラウザーの印刷ダイアログを開きます", "Print: opens the browser's print dialog"), () => printPages(), "ok");
        if (editable && !runLocked()) button(T("ページ設定…", "Page Setup…"), null, () => askPageSetup("page"));
        bar.appendChild(el("span", "printgap"));
        const prev = button("◀", T("前のページ", "Previous page"), () => show(at - 1));
        const count = bar.appendChild(el("span", "printcount"));
        const next = button("▶", T("次のページ", "Next page"), () => show(at + 1));
        bar.appendChild(el("span", "printgap"));
        const setup = pageOf(v.sheet);
        const paperName = (PAPERS.find((p) => p[0] === setup.paperSize) || [0, "", T(`用紙 ${setup.paperSize}`, `Paper ${setup.paperSize}`)])[2];
        bar.appendChild(el("span", "printinfo", `${paperName} ${setup.orientation === "landscape" ? T("横", "landscape") : T("縦", "portrait")} · ${Math.round(((v.sheet.pages || {}).scale || 1) * 100)}%`));
        button(T("閉じる", "Close"), null, closeDialog);
        const stage = form.appendChild(el("div", "printstage"));
        let at = 0;
        function show(n) {
            at = Math.max(0, Math.min(total - 1, n));
            stage.textContent = "";
            const paper = stage.appendChild(paperOf(v, list[at] || null, at, total));
            // (As large as the window shows the whole of it.)
            const [w, h] = setup.paper.map((x) => x * PX);
            const k = Math.min(1.5, (stage.clientWidth - 32) / w, (stage.clientHeight - 32) / h);
            if (k > 0) paper.style.zoom = String(k);
            count.textContent = T(`${at + 1} / ${total} ページ`, `Page ${at + 1} of ${total}`);
            prev.disabled = at === 0;
            next.disabled = at === total - 1;
        }
        form.addEventListener("submit", (e) => e.preventDefault());
        form.addEventListener("keydown", (e) => {
            const step = { PageDown: 1, ArrowRight: 1, ArrowDown: 1, PageUp: -1, ArrowLeft: -1, ArrowUp: -1 }[e.key];
            if (step) {
                e.preventDefault();
                show(at + step);
            } else if (e.key === "Home" || e.key === "End") {
                e.preventDefault();
                show(e.key === "Home" ? 0 : total - 1);
            }
        });
        stage.addEventListener(
            "wheel",
            (e) => {
                if (e.ctrlKey) return;
                e.preventDefault();
                show(at + (e.deltaY > 0 ? 1 : -1));
            },
            { passive: false },
        );
        show((start || 1) - 1);
        form.focus();
    }

    // ---- ページ設定: the pane at the right (ページ, 余白, ヘッダー/フッター, シート), as the
    // formats' panes: each value is set as it is changed. Opened at the page `tabKey`.

    function askPageSetup(tabKey) {
        if (!editable || busy || runLocked() || !view) return;
        if (entry) commit(null);
        if (entry) return;
        // (From the print preview: the pane in its place.)
        closeDialog();
        openPane("page", tabKey || "page");
    }
    const PAGE_PAGES = [
        ["page", T("ページ", "Page")],
        ["margins", T("余白", "Margins")],
        ["header", T("ヘッダー/フッター", "Header/Footer")],
        ["sheet", T("シート", "Sheet")],
    ];
    // (On the 20 × 20 grid of the panes' tabs: PANE_ICONS in 06-pane.js.)
    const PAGE_ICONS = {
        page: '<path d="M4.5 3.5a1 1 0 0 1 1-1h6l4 4v10a1 1 0 0 1-1 1h-9a1 1 0 0 1-1-1z"/><path d="M11.5 2.5v3a1 1 0 0 0 1 1h3"/>',
        margins: '<rect x="4.5" y="2.5" width="11" height="15" rx="1.5"/><path d="M7.5 2.5v15M12.5 2.5v15M4.5 5.5h11M4.5 14.5h11" stroke-linecap="butt" stroke-dasharray="1 1.5"/>',
        header: '<rect x="4.5" y="2.5" width="11" height="15" rx="1.5"/><path d="M7 5h6M7 14h6" stroke-width="2" stroke-linecap="butt"/>',
        sheet: '<rect x="2.5" y="3.5" width="15" height="13" rx="1.5"/><path d="M2.5 7.5h15M2.5 12.5h15M7.5 3.5v13"/>',
    };
    // The key of what the pane shows: drawn again when the sheet's page setup changes.
    const pageSetupKey = (sheet) => `page:${sheet.name}:${JSON.stringify(pageOf(sheet))}:${sheet.printArea || ""}`;
    function pageSetupPane(body, focus) {
        const kit = paneKit(body);
        const { section, line, choices, checkRow, selectRow } = kit;
        const v = view;
        const p = pageOf(v.sheet);
        body.appendChild(el("div", "pname", v.sheet.name));
        // A change posted (the field that has the focus keeps it when the pane is drawn again).
        const posted = (ops) => {
            const at = document.activeElement && body.contains(document.activeElement) && document.activeElement.dataset.field;
            if (at) remember({ paneFocus: at });
            postEdit(ops);
        };
        const put = (c) => posted([{ op: "pageSetup", sheet: v.sheet.name, ...c }]);
        // A box of text taken when it changes (Enter: taken; Esc: what it had); `take` gives the
        // message of a wrong value, or nothing.
        const text = (into, label, field, value, take, area) => {
            const row = label === null ? into : line(into, label);
            const input = row.appendChild(el(area ? "textarea" : "input"));
            if (area) input.rows = 2;
            else input.type = "text";
            input.dataset.field = field;
            input.spellcheck = false;
            input.autocomplete = "off";
            input.value = value;
            input.addEventListener("input", () => input.setCustomValidity(""));
            input.addEventListener("change", () => {
                if (input.value === value) return;
                const wrong = take(input.value);
                if (!wrong) return;
                input.setCustomValidity(wrong);
                input.reportValidity();
            });
            input.addEventListener("keydown", (e) => {
                if (e.key === "Enter" && !(area && e.altKey)) {
                    e.preventDefault();
                    e.stopPropagation();
                    input.dispatchEvent(new Event("change"));
                } else if (e.key === "Escape") {
                    e.preventDefault();
                    e.stopPropagation();
                    input.value = value;
                    input.setCustomValidity("");
                    focusGrid();
                }
            });
            return input;
        };
        // A number with its arrows (`sizeBox`).
        const number = (into, label, field, now, unit, take) => {
            const b = sizeBox(line(into, label), label, take, unit);
            b.input.dataset.field = field;
            b.setCm(now);
            return b;
        };

        // ページ
        choices(section("page", T("印刷の向き", "Orientation")), [["portrait", T("縦", "Portrait")], ["landscape", T("横", "Landscape")]], p.orientation === "landscape" ? "landscape" : "portrait", (o) => put({ orientation: o }));
        const scaling = section("page", T("拡大縮小印刷", "Scaling"));
        choices(scaling, [["scale", T("拡大/縮小", "Adjust to")], ["fit", T("次のページ数に合わせて印刷", "Fit to")]], p.fit ? "fit" : "scale", (how) => (how === "fit" ? put({ fitToPages: { wide: p.fitWide || 1, tall: p.fitTall || 1 } }) : put({ scale: p.scale || 100 })));
        number(scaling, T("拡大/縮小", "Adjust to"), "pageScale", p.scale, { name: "%", step: 5, min: 10, max: 400 }, (n) => put({ scale: Math.round(n) }));
        const pagesIn = (t) => (t.trim() === "" ? 0 : Number(t));
        const fitBox = (label, field, now, which) =>
            text(scaling, label, field, now ? String(now) : "", (t) => {
                const n = pagesIn(t);
                if (!(Number.isInteger(n) && n >= 0 && n <= 32767)) return T("ページ数は 1 以上の整数か、空欄（自動）にしてください。", "The pages are a whole number from 1, or blank for automatic.");
                put({ fitToPages: { wide: p.fit ? p.fitWide : 1, tall: p.fit ? p.fitTall : 1, [which]: n } });
            });
        const wide = fitBox(T("横 (ページ)", "Pages wide"), "pageFitWide", p.fit ? p.fitWide : "", "wide");
        const tall = fitBox(T("縦 (ページ)", "Pages tall"), "pageFitTall", p.fit ? p.fitTall : "", "tall");
        for (const b of [wide, tall]) b.placeholder = T("自動", "Auto");
        const paperSec = section("page", T("用紙", "Paper"));
        const papers = PAPERS.map(([n, , label]) => [String(n), label]);
        if (!PAPERS.some((x) => x[0] === p.paperSize)) papers.push([String(p.paperSize), T(`用紙 ${p.paperSize}`, `Paper ${p.paperSize}`)]);
        selectRow(paperSec, T("用紙サイズ", "Paper size"), papers, String(p.paperSize), "pagePaper", (n) => {
            const paper = PAPERS.find((x) => x[0] === Number(n));
            if (paper) put({ paperSize: paper[1] });
        });
        const AUTO = T("自動", "Auto");
        const firstNow = p.firstPageNumber === null || p.firstPageNumber === undefined ? null : p.firstPageNumber;
        text(paperSec, T("先頭ページ番号", "First page number"), "pageFirst", firstNow === null ? AUTO : String(firstNow), (t) => {
            t = t.trim();
            if (t === "" || t === AUTO || /^auto$/i.test(t)) return firstNow === null ? "" : put({ firstPageNumber: "auto" });
            if (/^\d{1,5}$/.test(t) && Number(t) <= 32767) return Number(t) === firstNow ? "" : put({ firstPageNumber: Number(t) });
            return T("先頭ページ番号は 0 以上の整数か「自動」にしてください。", "The first page number is a whole number, 0 or more, or Auto.");
        });

        // 余白 (cm; as Excel lays them out: top and header, left and right, bottom and footer)
        const mg = section("margins", T("余白 (cm)", "Margins (cm)"));
        const marginLabels = [T("左", "Left"), T("右", "Right"), T("上", "Top"), T("下", "Bottom"), T("ヘッダー", "Header"), T("フッター", "Footer")];
        for (const i of [2, 4, 0, 1, 3, 5]) number(mg, marginLabels[i], `pageMargin-${MARGIN_KEYS[i]}`, cm(p.margins[i]), { name: "cm", step: 0.1, min: 0, max: 100 }, (n) => put({ margins: { [MARGIN_KEYS[i]]: n } }));
        const center = section("margins", T("ページ中央", "Center on page"));
        checkRow(center, T("水平", "Horizontally"), !!p.centerHorizontally, "pageCenterH", (on) => put({ centerHorizontally: on }));
        checkRow(center, T("垂直", "Vertically"), !!p.centerVertically, "pageCenterV", (on) => put({ centerVertically: on }));

        // ヘッダー/フッター: those of every page (of the odd pages, when the even pages have
        // their own), of the even pages and of the first page, each a section.
        const hfOpts = section("header", T("オプション", "Options"));
        for (const [label, key, now] of [
            [T("奇数/偶数ページ別指定", "Different odd and even pages"), "differentOddEven", !!p.differentOddEven],
            [T("先頭ページのみ別指定", "Different first page"), "differentFirst", !!p.differentFirst],
            [T("ドキュメントに合わせて拡大/縮小", "Scale with document"), "scaleWithDoc", p.scaleWithDoc !== false],
            [T("ページ余白に合わせて配置", "Align with page margins"), "alignWithMargins", p.alignWithMargins !== false],
        ])
            checkRow(hfOpts, label, now, `page-${key}`, (on) => put({ [key]: on }));
        const sides = [T("左側", "Left"), T("中央部", "Center"), T("右側", "Right")];
        // The box typed into last (where 挿入 puts its code).
        let lastBox = null;
        const titleOf = (letter, page) => {
            const head = letter === "H";
            if (page === "EVEN") return head ? T("偶数ページのヘッダー", "Even Page Header") : T("偶数ページのフッター", "Even Page Footer");
            if (page === "FIRST") return head ? T("先頭ページのヘッダー", "First Page Header") : T("先頭ページのフッター", "First Page Footer");
            if (p.differentOddEven) return head ? T("奇数ページのヘッダー", "Odd Page Header") : T("奇数ページのフッター", "Odd Page Footer");
            return head ? T("ヘッダー", "Header") : T("フッター", "Footer");
        };
        const boxes = [];
        for (const [key, letter, page] of HF_KINDS) {
            if ((page === "EVEN" && !p.differentOddEven) || (page === "FIRST" && !p.differentFirst)) continue;
            const sec = section("header", titleOf(letter, page));
            SIDES.forEach((side, i) => {
                const at = "LCR"[i] + letter + page;
                const input = text(sec, sides[i], `page-${key}-${side}`, (p[key] || [])[i] || "", (t) => put({ [key]: { [side]: t } }), true);
                input.classList.add("phf");
                input.addEventListener("focus", () => (lastBox = input));
                input.at = at;
                boxes.push(input);
                // The section's picture: its name and size, and a button that takes it away.
                const pic = (p.pictures || {})[at];
                if (pic) {
                    const mark = sec.appendChild(el("div", "pnote phfpic", T(`図: ${pic.title} (${Math.round(pic.width)}×${Math.round(pic.height)} pt)`, `Picture: ${pic.title} (${Math.round(pic.width)}×${Math.round(pic.height)} pt)`)));
                    const off = mark.appendChild(el("button", null, "×"));
                    off.type = "button";
                    off.title = T("図の削除", "Remove picture");
                    off.addEventListener("click", () => put({ [key]: { [side]: input.value.replace(/&G/gi, "") }, pictures: { [pictureKey(at)]: false }, pictureCodes: false }));
                }
            });
        }
        // 挿入: a code (or a picture) put where the caret is in the box typed into last.
        const insert = section("header", T("挿入", "Insert"));
        const codes = insert.appendChild(el("div", "pbtns phfcodes"));
        const target = () => (lastBox && lastBox.isConnected ? lastBox : boxes[1]);
        for (const [code, label] of [["&P", T("ページ番号", "Page Number")], ["&N", T("ページ数", "Number of Pages")], ["&D", T("日付", "Date")], ["&T", T("時刻", "Time")], ["&F", T("ファイル名", "File Name")], ["&A", T("シート名", "Sheet Name")]]) {
            const b = codes.appendChild(el("button", null, label));
            b.type = "button";
            b.title = code;
            // (The box keeps the focus and its caret.)
            b.addEventListener("mousedown", (e) => e.preventDefault());
            b.addEventListener("click", () => {
                const box = target();
                box.setRangeText(code, box.selectionStart, box.selectionEnd, "end");
                box.focus();
            });
        }
        // 図: a picture file put in the section (its &G, where it is printed, with it).
        const picButton = codes.appendChild(el("button", null, T("図…", "Picture…")));
        picButton.type = "button";
        picButton.title = "&G";
        picButton.addEventListener("mousedown", (e) => e.preventDefault());
        const picFile = codes.appendChild(el("input"));
        picFile.type = "file";
        picFile.accept = "image/png,image/jpeg,image/gif,image/bmp";
        picFile.hidden = true;
        let picBox = null;
        picButton.addEventListener("click", () => {
            picBox = target();
            picFile.click();
        });
        picFile.addEventListener("change", () => {
            const file = picFile.files && picFile.files[0];
            const box = picBox;
            if (!file || !box) return;
            const reader = new FileReader();
            reader.addEventListener("load", () => {
                const [, letter] = box.at;
                const key = HF_KINDS.find((k) => k[1] === letter && k[2] === box.at.slice(2))[0];
                const side = SIDES["LCR".indexOf(box.at[0])];
                const value = /&G/i.test(box.value) ? box.value : box.value.slice(0, box.selectionStart) + "&G" + box.value.slice(box.selectionEnd);
                put({ [key]: { [side]: value }, pictures: { [pictureKey(box.at)]: { data: String(reader.result), title: file.name.replace(/\.[^.]*$/, ""), code: false } }, pictureCodes: false });
            });
            reader.readAsDataURL(file);
            picFile.value = "";
        });
        insert.appendChild(el("div", "pnote", T("&P はページ番号、&N は総ページ数、&D は日付、&T は時刻、&F はファイル名、&A はシート名になります。& は && と入力します。", "&P is the page number, &N the number of pages, &D the date, &T the time, &F the file name and &A the sheet name. Type && for an ampersand.")));

        // シート
        const ranges = section("sheet", T("印刷範囲とタイトル", "Print area and titles"));
        const areaWas = (v.sheet.printArea || "").replace(/\$/g, "");
        text(ranges, T("印刷範囲", "Print area"), "pageArea", areaWas, (t) => {
            const now = t.trim().replace(/\$/g, "");
            if (now === areaWas) return "";
            if (now === "") return posted([{ op: "printArea", sheet: v.sheet.name, off: true }]);
            if (!now.split(/[,\s]+/).every((a) => parseRef(a, v.sheet))) return T("印刷範囲が正しくありません。", "The print area is not valid.");
            posted([{ op: "printArea", sheet: v.sheet.name, range: now.split(/[,\s]+/).join(" ") }]);
        });
        const lines = (t, columns, was) => {
            const now = t.trim().replace(/\$/g, "");
            if (now === "") return was ? false : undefined;
            if (!(columns ? /^[A-Za-z]{1,3}(:[A-Za-z]{1,3})?$/ : /^\d{1,7}(:\d{1,7})?$/).test(now)) return null;
            const whole = now.includes(":") ? now : `${now}:${now}`;
            return whole.toUpperCase() === (columns ? colsText(was) : rowsText(was)).replace(/\$/g, "") ? undefined : whole.toUpperCase();
        };
        const rowsBox = text(ranges, T("タイトル行", "Rows to repeat at top"), "pageTitleRows", rowsText(p.titleRows), (t) => {
            const rows = lines(t, false, p.titleRows);
            if (rows === null) return T("タイトル行は 1:2 のように行の範囲で指定してください。", "The rows to repeat are a range of rows, such as 1:2.");
            if (rows !== undefined) put({ titleRows: rows });
        });
        rowsBox.placeholder = "$1:$2";
        const colsBox = text(ranges, T("タイトル列", "Columns to repeat at left"), "pageTitleCols", colsText(p.titleColumns), (t) => {
            const cols = lines(t, true, p.titleColumns);
            if (cols === null) return T("タイトル列は A:B のように列の範囲で指定してください。", "The columns to repeat are a range of columns, such as A:B.");
            if (cols !== undefined) put({ titleColumns: cols });
        });
        colsBox.placeholder = "$A:$B";
        const printSec = section("sheet", T("印刷", "Print"));
        for (const [label, key, now] of [
            [T("枠線", "Gridlines"), "printGridlines", !!p.printGridlines],
            [T("白黒印刷", "Black and white"), "blackAndWhite", !!p.blackAndWhite],
            [T("簡易印刷", "Draft quality"), "draft", !!p.draft],
            [T("行列番号", "Row and column headings"), "printHeadings", !!p.printHeadings],
        ])
            checkRow(printSec, label, now, `page-${key}`, (on) => put({ [key]: on }));
        selectRow(printSec, T("コメントとメモ", "Comments and notes"), [["none", T("(なし)", "(None)")], ["atEnd", T("シートの末尾", "At end of sheet")], ["asDisplayed", T("画面表示イメージ", "As displayed on sheet")]], p.printComments || "none", "pageComments", (x) => put({ printComments: x }));
        selectRow(printSec, T("セルのエラー", "Cell errors as"), [["displayed", T("表示する", "displayed")], ["blank", T("<空白>", "<blank>")], ["dash", "--"], ["NA", "#N/A"]], p.printErrors || "displayed", "pageErrors", (x) => put({ printErrors: x }));
        choices(section("sheet", T("ページの方向", "Page order")), [["downThenOver", T("左から右", "Down, then over")], ["overThenDown", T("上から下", "Over, then down")]], p.order === "overThenDown" ? "overThenDown" : "downThenOver", (o) => put({ order: o }));

        kit.finish(PAGE_PAGES, PAGE_ICONS, "pageSetupPage", focus);
    }
    // 印刷タイトル from the selection: whole rows become the rows to repeat, whole columns the
    // columns; anything else opens the dialog at シート.
    function askPrintTitles() {
        askPageSetup("sheet");
    }
    // The controls of ページ レイアウト as the sheet is.
    function showPageTools() {
        if (!view) return;
        const p = pageOf(view.sheet);
        if (tools.fitWide) tools.fitWide.value = String(p.fit ? Math.min(p.fitWide, 9) : 0);
        if (tools.fitTall) tools.fitTall.value = String(p.fit ? Math.min(p.fitTall, 9) : 0);
        if (tools.printScale) {
            tools.printScale.value = String(p.fit ? Math.round(((view.sheet.pages || {}).scale || 1) * 100) : p.scale);
            tools.printScale.disabled = !editable || !!p.fit;
        }
        if (tools.printGrid) tools.printGrid.checked = !!p.printGridlines;
        if (tools.printHeadings) tools.printHeadings.checked = !!p.printHeadings;
        if (tools.viewGrid) tools.viewGrid.checked = view.sheet.gridLines !== false;
        if (tools.viewHeadings) tools.viewHeadings.checked = view.sheet.headings !== false;
    }
