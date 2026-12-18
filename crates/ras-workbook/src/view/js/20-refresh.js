
    // ---- drawn again in place (RAS on web): the host posts the workbook's data again
    // (`{ type: "data", data }`, as DATA has it; a sheet that did not change only as `{ name,
    // same: true }`, one that changed also as its JSON, `{ name, text }`, which is posted sooner
    // than its cells are) instead of making the page again. The sheet shown is drawn again where it
    // was scrolled to, the others when they are shown; what the page keeps (the ribbon, the
    // panes, the selections, find) stays as it is.
    function refresh(next) {
        const before = new Map(data.sheets.map((s) => [s.name, s]));
        const sheets = [];
        for (const s of next.sheets || []) {
            const old = s && s.same ? before.get(s.name) : null;
            // (A sheet said to be the same that the page does not have: the host is out of step.)
            if (s && s.same && !old) return false;
            sheets.push(old || (s && typeof s.text === "string" ? JSON.parse(s.text) : s));
        }
        for (const key of Object.keys(data)) if (!(key in next)) delete data[key];
        Object.assign(data, next, { sheets });
        // Nothing waited for is answered now: what was done changed the workbook (as when the
        // page is made again).
        runWait = null;
        setBusy(false);
        dragNotMade();
        closeMenu();
        if (entry) cancelEntry();
        makeTabs();
        const was = view && view.sheet;
        const tabbed = data.sheets.filter(hasTab);
        // (Not the sheet the program made active over one chosen here since, still to be told.)
        const focus = data.focus && !runUntold() ? tabbed.find((s) => s.name === data.active) : null;
        const target =
            focus ||
            (was && tabbed.find((s) => s.name === was.name)) ||
            tabbed.find((s) => s.name === data.active) ||
            tabbed.find((s) => s.visible === "visible") ||
            tabbed[0] ||
            data.sheets[0];
        if (!target) {
            view = null;
            $("grid").textContent = "";
            $("grid").appendChild(el("div", "empty", T("シートがありません", "No sheets")));
            return true;
        }
        if (target === was) {
            // (Unchanged: as it is, the tab marked again.)
            for (const b of $("tabs").children) b.classList.toggle("on", b.sheet === target);
            focusGrid();
            return true;
        }
        const g = $("grid");
        const at = was && was.name === target.name ? [g.scrollLeft, g.scrollTop] : null;
        draw(target);
        if (at) scrollTo(at[0], at[1]);
        afterDrawn(target);
        if (target === focus && (!was || was.name !== target.name)) runFollow();
        return true;
    }
    // The sheets read after the page was drawn (RAS on web draws the workbook with the sheet
    // shown first, the others `pending`): `{ type: "sheets", sheets, images, imagesFrom }`, in
    // place of them; the one shown drawn again. False when out of step.
    function fillSheets(m) {
        const images = data.images || (data.images = []);
        if (m.imagesFrom !== images.length) return false;
        for (const src of m.images || []) images.push(src);
        let shown = null;
        for (const s of m.sheets) {
            const i = data.sheets.findIndex((x) => x.name === s.name && x.pending);
            if (i < 0) continue;
            const was = data.sheets[i];
            if (view && view.sheet === was) shown = s;
            data.sheets[i] = s;
            // (The tabs as they are, scrolled as they are: the sheet of its tab.)
            for (const b of $("tabs").children) if (b.sheet === was) b.sheet = s;
        }
        if (shown) {
            const g = $("grid");
            const at = [g.scrollLeft, g.scrollTop];
            draw(shown);
            scrollTo(at[0], at[1]);
            afterDrawn(shown);
        } else if (view) {
            for (const b of $("tabs").children) b.classList.toggle("on", b.sheet === view.sheet);
        }
        return true;
    }
    // The pages of the sheets read so far worked out again (RAS on web, after it was told the
    // widths of the fonts' digits: `{ type: "pages", pages: { name: pages } }`): taken in place
    // of those given, the cells not drawn again. The sheet shown as its printed pages (ページ
    // レイアウト) is drawn again; the others only mark their pages again.
    function takePages(pages) {
        for (const s of data.sheets) {
            if (!s.pending && Object.prototype.hasOwnProperty.call(pages, s.name)) s.pages = pages[s.name];
        }
        if (!view || !Object.prototype.hasOwnProperty.call(pages, view.sheet.name)) return;
        if (viewMode(view.sheet) === "pageLayout") {
            const g = $("grid");
            const at = [g.scrollLeft, g.scrollTop];
            draw(view.sheet);
            scrollTo(at[0], at[1]);
            afterDrawn(view.sheet);
        } else placePages(view);
    }
    // What an edit of the cells changed (RAS on web, which then does not post the workbook
    // again): `{ type: "patch", patch: { sheets: [{ name, cells, gone, stylesFrom, styles,
    // formatsFrom, formats, icons, head }] } }`. `cells` are the cells that changed as they are
    // now, `gone` those no longer drawn (`[r, c]`); `styles` and `formats` are added to the
    // sheet's (from `stylesFrom`, `formatsFrom`: the cells refer to them); `head` is what else
    // of the sheet differs, by its key. Cells that were only given other formats come as
    // `restyled` in place of `cells`: four numbers for each (its row, its column, the numbers of
    // its style and of its format; 0: none; an array or, of many cells, a `Uint32Array` the host
    // hands over), which the cells the page has are given, the others being cells with nothing
    // else. Put into the sheets the page has. Of the one shown, only
    // the rows of those cells are drawn again when its rows and columns stay where they are,
    // else all of it, where it was scrolled to. False when out of step. `cells` may come as the
    // JSON text of the list (many cells: the host hands the text over unread), read here.
    //
    // `book` is what else of the workbook differs, by its key (`names`).
    //
    // `more`: these are the cells near the rows shown (`nearRows`, told with the edit), and the
    // host has others that changed far from them (tens of thousands, when a formula they all
    // read changed): asked for once these are on the screen (`{ type: "more" }`), they come as a
    // patch with `rest`. Such a patch is no answer to an edit: it is put into the sheets without
    // ending anything (what is typed, a menu, a drag stay), and waits while the page does
    // something else (`restHeld`).
    //
    // `shift` tells cells inserted and deleted in the sheet, in their order (`{ rows, at, count,
    // insert, band }`: the cells move down or up, else right or left, from row or column `at`,
    // by `count`; `band`, `[first, last]`, the columns or rows that move, null all): the cells
    // the page has are moved first (those deleted go), then `cells` are put where they are.
    // Rows or columns sorted are told as `{ order: [[to, from], ...], range: [first row, first
    // column, last row, last column], across }` (`from` null: the line is emptied).
    //
    // What of a sheet may differ (`head`) while its rows are drawn again in place: how far it
    // goes (with the sizes of its rows and columns, when those drawn keep theirs), what is read
    // of the sheet when it is needed, and its objects (drawn again over the cells: a chart, a
    // control linked to a cell that changed), with the pictures they add (`images` from
    // `imagesFrom`).
    const PATCH_SIZES = ["rows", "cols", "colWidths", "rowHeights", "moreWidths", "moreHeights", "maxRows", "maxCols", "customRows"];
    const PATCH_READ = ["usedRange", "spills", "lists", "invalid", "pages", "selection"];
    // (The most rows and columns of a sheet: what is pushed past them goes.)
    const SHIFT_END = [1048576, 16384];
    function shiftCells(sheet, shifts) {
        let cells = sheet.cells;
        for (const s of shifts) {
            const out = [];
            if (s.order) {
                // (Rows or columns sorted: within the range, each line taken to its place;
                // one given nothing is emptied.)
                const [r1, c1, r2, c2] = s.range;
                const to = new Map();
                const lines = new Set();
                for (const [t, f] of s.order) {
                    lines.add(t);
                    if (f !== null) to.set(f, t);
                }
                for (const c of cells) {
                    if (c.r < r1 || c.r > r2 || c.c < c1 || c.c > c2) {
                        out.push(c);
                        continue;
                    }
                    const line = s.across ? c.c : c.r;
                    const t = to.get(line);
                    if (t === undefined) {
                        if (!lines.has(line)) out.push(c);
                        continue;
                    }
                    if (s.across) c.c = t;
                    else c.r = t;
                    out.push(c);
                }
                out.sort((a, b) => a.r - b.r || a.c - b.c);
                cells = out;
                continue;
            }
            const end = SHIFT_END[s.rows ? 0 : 1];
            for (const c of cells) {
                const along = s.rows ? c.r : c.c;
                const across = s.rows ? c.c : c.r;
                if (along < s.at || (s.band && (across < s.band[0] || across > s.band[1]))) {
                    out.push(c);
                    continue;
                }
                let to;
                if (s.insert) to = along + s.count;
                else if (along < s.at + s.count) continue;
                else to = along - s.count;
                if (to >= end) continue;
                if (s.rows) c.r = to;
                else c.c = to;
                out.push(c);
            }
            // (Cells of some columns moved down or up: no longer by rows.)
            if (s.rows && s.band) out.sort((a, b) => a.r - b.r || a.c - b.c);
            cells = out;
        }
        sheet.cells = cells;
    }
    // The patches with `rest` that wait (in their order) while something is typed, a menu or a
    // dialog is open, something is dragged or an edit is waited for: put into the sheets before
    // the next patch, or once the page is at rest.
    let restHeld = [];
    let restTimer = 0;
    const atRest = () => {
        const a = document.activeElement;
        // (Typed elsewhere than into the grid: the name box, a box of the ribbon.)
        const typing = !!a && a !== document.body && a !== ed && a !== red && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName);
        return !entry && !menu && !undrag && !busy && !dialog && !typing;
    };
    function putRest() {
        clearTimeout(restTimer);
        restTimer = 0;
        if (!restHeld.length) return;
        if (!atRest()) {
            restTimer = setTimeout(putRest, 150);
            return;
        }
        const held = restHeld;
        restHeld = [];
        for (const p of held) {
            if (patchNow(p)) continue;
            vscode.postMessage({ type: "redraw" });
            return;
        }
    }
    function patchSheets(patch) {
        if (patch.rest) {
            restHeld.push(patch);
            putRest();
            return true;
        }
        // (Those that wait are of before this one.)
        const held = restHeld;
        restHeld = [];
        clearTimeout(restTimer);
        restTimer = 0;
        for (const p of held) if (!patchNow(p)) return false;
        if (!patchNow(patch)) return false;
        // (The cells far from the rows shown: once these were painted.)
        if (patch.more) requestAnimationFrame(() => setTimeout(() => vscode.postMessage({ type: "more" }), 0));
        return true;
    }
    function patchNow(patch) {
        const rest = !!patch.rest;
        if (patch.images && patch.images.length && patch.imagesFrom !== (data.images || []).length) return false;
        const list = [];
        for (const p of patch.sheets || []) {
            if (typeof p.cells === "string") p.cells = JSON.parse(p.cells);
            const sheet = data.sheets.find((s) => s.name === p.name);
            if (!sheet) return false;
            // (Not read yet: it is given whole later, as it is then.)
            if (sheet.pending) continue;
            if ((p.cells || p.restyled) && (sheet.styles.length !== p.stylesFrom || sheet.formats.length !== p.formatsFrom)) return false;
            list.push([sheet, p]);
        }
        if (patch.images && patch.images.length) {
            const images = data.images || (data.images = []);
            for (const src of patch.images) images.push(src);
        }
        // (What the page has of the workbook itself that an edit changed: its names, its
        // circular references.)
        for (const k of Object.keys(patch.book || {})) data[k] = patch.book[k];
        showCircular();
        // (As when the workbook is posted again: nothing waited for is answered now.)
        if (!rest) {
            runWait = null;
            setBusy(false);
            dragNotMade();
            closeMenu();
            if (entry) cancelEntry();
        }
        let again = false;
        let tabs = false;
        // The objects of the sheet shown were drawn again in place.
        let placed = false;
        for (const [sheet, p] of list) {
            const v = view && view.sheet === sheet ? view : null;
            const key = (c) => c.r * KEY + c.c;
            const head = Object.keys(p.head || {});
            // The sheet shown: where its rows and columns are, to tell whether they stay there.
            const sizes = () => {
                const out = [];
                for (let c = 0; c < v.ncols; c++) out.push(width(sheet, c));
                for (let r = 0; r < v.nrows; r++) out.push(height(sheet, r));
                return out;
            };
            // (Not a sheet shown in part: its note tells how far it goes.)
            // (Nor one shown as its pages, which are drawn of copies of the cells.)
            // (Cells moved: the sheet is drawn again of the cells it has, moved.)
            let inPlace = !!v && v.drawn && !p.shift && !sheet.truncated && viewMode(sheet) !== "pageLayout" && head.every((k) => PATCH_SIZES.includes(k) || PATCH_READ.includes(k) || k === "objects");
            const before = inPlace ? sizes() : null;
            if (p.shift) shiftCells(sheet, p.shift);
            const rows = new Set();
            if (p.restyled) {
                for (const s of p.styles) sheet.styles.push(s);
                for (const f of p.formats) sheet.formats.push(f);
                const gone = new Set((p.gone || []).map(([r, c]) => r * KEY + c));
                const re = p.restyled;
                const out = [];
                // (As below: a border or a fill that changes is drawn by the rows next to it.)
                const styled = (r) => {
                    if (rows.has(r)) return;
                    rows.add(r);
                    for (const step of [-1, 1]) for (let n = r + step; n >= 0 && Math.abs(n - r) < 1024; n += step) if (height(sheet, n) > 0) {
                        rows.add(n);
                        break;
                    }
                };
                const give = (cell, i) => {
                    if (re[i + 2]) cell.s = re[i + 2];
                    else delete cell.s;
                    if (re[i + 3]) cell.fm = re[i + 3];
                    else delete cell.fm;
                    styled(cell.r);
                    return cell;
                };
                const fresh = (i) => {
                    const cell = give({ r: re[i], c: re[i + 1] }, i);
                    if (v) v.cells.set(key(cell), cell);
                    return cell;
                };
                let i = 0;
                for (const old of sheet.cells) {
                    const k = key(old);
                    while (i < re.length && re[i] * KEY + re[i + 1] < k) {
                        out.push(fresh(i));
                        i += 4;
                    }
                    if (i < re.length && re[i] * KEY + re[i + 1] === k) {
                        // (The cell the view has, as it is: with its style.)
                        if ((old.s || 0) !== re[i + 2] || (old.fm || 0) !== re[i + 3]) give(old, i);
                        out.push(old);
                        i += 4;
                    } else if (gone.has(k)) {
                        styled(old.r);
                        if (v) {
                            v.cells.delete(k);
                            v.filled.delete(k);
                        }
                    } else out.push(old);
                }
                for (; i < re.length; i += 4) out.push(fresh(i));
                sheet.cells = out;
            }
            if (p.cells) {
                for (const s of p.styles) sheet.styles.push(s);
                for (const f of p.formats) sheet.formats.push(f);
                Object.assign(sheet.icons || (sheet.icons = {}), p.icons || {});
                // The cells stay in the order of their rows: those that changed in place of
                // what they were, the others as they are.
                const gone = new Set((p.gone || []).map(([r, c]) => r * KEY + c));
                const cells = p.cells;
                const out = [];
                // (A border or a fill that changes is drawn by the cells next to it too: those
                // of the rows shown before and after, past the hidden ones.)
                const shownNext = (r, step) => {
                    for (let n = r + step; n >= 0 && Math.abs(n - r) < 1024; n += step) if (height(sheet, n) > 0) return n;
                    return -1;
                };
                const styled = (r) => {
                    rows.add(r);
                    for (const n of [shownNext(r, -1), shownNext(r, 1)]) if (n >= 0) rows.add(n);
                };
                let i = 0;
                const put = (cell, old) => {
                    out.push(cell);
                    if ((old ? old.s : undefined) !== cell.s) styled(cell.r);
                    else rows.add(cell.r);
                    if (v) {
                        const k = key(cell);
                        v.cells.set(k, cell);
                        if (cell.t !== undefined && cell.t !== "") v.filled.add(k);
                        else v.filled.delete(k);
                    }
                };
                for (const old of sheet.cells) {
                    const k = key(old);
                    while (i < cells.length && key(cells[i]) < k) put(cells[i++], null);
                    if (i < cells.length && key(cells[i]) === k) put(cells[i++], old);
                    else if (gone.has(k)) {
                        if (old.s) styled(old.r);
                        else rows.add(old.r);
                        if (v) {
                            v.cells.delete(k);
                            v.filled.delete(k);
                        }
                    } else out.push(old);
                }
                while (i < cells.length) put(cells[i++], null);
                sheet.cells = out;
            }
            // (A sheet shown or hidden, the color of its tab: the tabs are made again.)
            if (head.includes("visible") || head.includes("tabColor")) tabs = true;
            // (What the file tells of the sheet that is no longer so: shown with headings, not protected.)
            for (const k of head) {
                if (p.head[k] === null && (k === "headings" || k === "protection" || k === "condRules")) delete sheet[k];
                else sheet[k] = p.head[k];
            }
            // (The heights of the rows fitted to their fonts.)
            refitRows(sheet, rows);
            if (!v) continue;
            if (inPlace) {
                const after = sizes();
                inPlace = before.length === after.length && before.every((x, n) => x === after[n]);
            }
            if (inPlace) {
                v.redraw([...rows].sort((a, b) => a - b));
                // (改ページ プレビュー: the pages drawn over the cells.)
                if (head.includes("pages")) placePages(v);
                if (head.includes("objects")) {
                    placeObjects(v);
                    // (The object an edit made or changed is selected, as when the sheet is drawn again.)
                    if (!runMode) pickObject(v);
                    placed = true;
                }
            } else again = true;
        }
        if (tabs) {
            makeTabs();
            // (The sheet shown was hidden: another one is.)
            const tabbed = data.sheets.filter(hasTab);
            if (view && !hasTab(view.sheet) && tabbed.length) {
                const next = tabbed.find((s) => s.name === data.active) || tabbed.find((s) => s.visible === "visible") || tabbed[0];
                draw(next);
                afterDrawn(next);
                return true;
            }
            if (view) for (const b of $("tabs").children) b.classList.toggle("on", b.sheet === view.sheet);
        }
        if (again) {
            const sheet = view.sheet;
            const g = $("grid");
            const at = [g.scrollLeft, g.scrollTop];
            draw(sheet);
            scrollTo(at[0], at[1]);
            afterDrawn(sheet);
        } else if (view) {
            // (The cells of the selection are others now: marked again, with what the active
            // cell holds. Not over an object drawn again that is selected: it stays so.)
            if (!(placed && selectedObj)) paint(false);
            if (!rest) focusGrid();
        }
        return true;
    }
    // A sheet the program printed (`PrintOut`, `PrintPreview`; RAS on web): shown, then its
    // print preview, or the browser's print dialog with its pages.
    function printSheet(m) {
        // (No sheet named: the one shown, as ファイル > 印刷 of RAS on web's menu.)
        const sheet = m.sheet == null && view ? view.sheet : data.sheets.find((s) => s.name === m.sheet);
        if (!sheet) return;
        if (!view || view.sheet !== sheet) {
            if (!hasTab(sheet)) return;
            draw(sheet);
        }
        const pages = m.pages && typeof m.pages === "object" ? m.pages : null;
        if (m.how === "preview") openPrint(pages ? pages.from : 1);
        else printPages(pages);
    }
    window.addEventListener("message", (e) => {
        const m = e.data;
        if (m && m.type === "print") return printSheet(m);
        if (m && m.type === "sheets" && Array.isArray(m.sheets)) {
            if (!fillSheets(m)) vscode.postMessage({ type: "redraw" });
            followError();
            return;
        }
        if (m && m.type === "pages" && m.pages && typeof m.pages === "object") return takePages(m.pages);
        if (m && m.type === "patch" && m.patch) {
            if (!patchSheets(m.patch)) vscode.postMessage({ type: "redraw" });
            followError();
            return;
        }
        if (!m || m.type !== "data" || !m.data || !Array.isArray(m.data.sheets)) return;
        // (The workbook as it is now: what waited is in it.)
        restHeld = [];
        // (Out of step: the host makes the page again.)
        if (!refresh(m.data)) vscode.postMessage({ type: "redraw" });
        followError();
    });
})();
