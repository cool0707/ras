    // ---- "条件付き書式ルールの管理": the rules of the sheet (or of the cells selected) in
    // their order of priority; new ones, edited, deleted, moved up and down, their ranges and
    // "条件を満たす場合は停止" changed. OK writes them all (`conditionalRules`).

    const COND_OPS = { equal: "=", notEqual: "<>", greaterThan: ">", lessThan: "<", greaterThanOrEqual: ">=", lessThanOrEqual: "<=" };
    const COND_TEXT_OPS = { containsText: T("を含む", "contains"), notContainsText: T("を含まない", "does not contain"), beginsWith: T("で始まる", "begins with"), endsWith: T("で終わる", "ends with") };
    // What a rule is, as the dialog lists it.
    function condText(r) {
        const v = r.values || [];
        switch (r.type) {
            case "cellIs":
                if (r.operator === "between" || r.operator === "notBetween") return T(`セルの値が ${v[0]} と ${v[1]} の間${r.operator === "notBetween" ? "以外" : ""}`, `Cell Value ${r.operator === "notBetween" ? "not between" : "between"} ${v[0]} and ${v[1]}`);
                return T(`セルの値 ${COND_OPS[r.operator] || r.operator} ${v[0]}`, `Cell Value ${COND_OPS[r.operator] || r.operator} ${v[0]}`);
            case "containsText":
            case "notContainsText":
            case "beginsWith":
            case "endsWith":
                return T(`文字列が "${r.text}" ${COND_TEXT_OPS[r.type]}`, `Text ${COND_TEXT_OPS[r.type]} "${r.text}"`);
            case "timePeriod":
                return T(`日付: ${(COND_PERIODS.find(([p]) => p === r.period) || [, r.period])[1]}`, `Dates occurring: ${(COND_PERIODS.find(([p]) => p === r.period) || [, r.period])[1]}`);
            case "containsBlanks":
                return T("空白", "Blanks");
            case "notContainsBlanks":
                return T("空白なし", "No Blanks");
            case "containsErrors":
                return T("エラー", "Errors");
            case "notContainsErrors":
                return T("エラーなし", "No Errors");
            case "duplicateValues":
                return T("重複する値", "Duplicate Values");
            case "uniqueValues":
                return T("一意の値", "Unique Values");
            case "top10":
                return `${r.bottom ? T("下位", "Bottom") : T("上位", "Top")} ${r.rank}${r.percent ? "%" : ""}`;
            case "aboveAverage":
                if (r.stdDev) return T(`平均から標準偏差 ${r.stdDev} ${r.below ? "下" : "上"}`, `${r.stdDev} std dev ${r.below ? "below" : "above"} average`);
                return T(`平均${r.below ? (r.equal ? "以下" : "より下") : r.equal ? "以上" : "より上"}`, `${r.below ? (r.equal ? "Equal to or below" : "Below") : r.equal ? "Equal to or above" : "Above"} average`);
            case "expression":
                return T(`数式: ${r.formula}`, `Formula: ${r.formula}`);
            case "dataBar":
                return T("データ バー", "Data Bar");
            case "colorScale":
                return T("グラデーション カラー スケール", "Graded Color Scale");
            case "iconSet":
                return T("アイコン セット", "Icon Sets");
            default:
                return r.type || T("（不明なルール）", "(unknown rule)");
        }
    }
    // A sample of what a rule draws.
    function condSample(r) {
        const s = el("span", "condsample");
        if (r.type === "dataBar") {
            const c = (r.colors || ["#638EC6"])[0];
            const b = s.appendChild(el("span", "bar"));
            b.style.background = r.solid ? c : `linear-gradient(to right, ${c}, #fff)`;
            if (r.barBorder) b.style.outline = `1px solid ${r.barBorder}`;
        } else if (r.type === "colorScale") s.innerHTML = `<span class="scale" style="background:linear-gradient(to right, ${(r.colors && r.colors.length > 1 ? r.colors : ["#F8696B", "#63BE7B"]).join(", ")})"></span>`;
        else if (r.type === "iconSet") {
            // (From the least, as the rule has them.)
            s.innerHTML = data.iconSets && data.iconSets[r.icons] ? iconsHtml(r.icons, !!r.reverse) : `<span class="icons">${r.icons || ""}</span>`;
        } else {
            const f = r.format || {};
            const t = s.appendChild(el("span", "fmt", T("Aaあぁアァ亜宇", "AaBbCcYyZz")));
            condStyle(t, f);
            if (!Object.keys(f).length) t.textContent = T("書式なし", "No format");
        }
        return s;
    }
    // The areas of a range of a rule (`A1:B5 D2`), or null when one cannot be read.
    function condAreas(text) {
        const out = [];
        for (const part of String(text).replace(/^=/, "").split(/[\s,]+/).filter(Boolean)) {
            const ref = parseRef(part.replace(/^=/, ""), view.sheet);
            if (!ref || ref.sheet !== view.sheet) return null;
            out.push(ref);
        }
        return out.length ? out : null;
    }
    const condRangeText = (areas) => areas.map((a) => (a.kind === "cells" ? areaText(a) : rangeText(a))).join(" ");
    // Some of `list` (areas of the sheet shown, or null) is among the cells selected.
    const touchesSelection = (list) => !!list && list.some((a) => allAreas().some((s) => a.r1 <= s.r2 && a.r2 >= s.r1 && a.c1 <= s.c2 && a.c2 >= s.c1));
    // The areas a name refers to (`Sheet1!$A$1:$B$5,Sheet1!$D$2`; on the sheet of the name, or
    // the one shown, when they name none), or null when it refers to something else (a
    // formula, a constant).
    function refAreas(n) {
        const home = (n.sheet && sheetByName(n.sheet)) || view.sheet;
        const parts = [];
        let [part, quoted, depth] = ["", false, 0];
        for (const ch of String(n.ref).replace(/^=/, "")) {
            if (ch === "'") quoted = !quoted;
            else if (!quoted && ch === "(") depth++;
            else if (!quoted && ch === ")") depth--;
            if (ch === "," && !quoted && depth === 0) {
                parts.push(part);
                part = "";
            } else part += ch;
        }
        parts.push(part);
        const out = [];
        for (const p of parts) {
            const ref = parseRef(p, home);
            if (!ref) return null;
            out.push(ref);
        }
        return out.length ? out : null;
    }
    // The areas of the sheet shown a name refers to, or null (another sheet, not a range).
    function nameAreas(n) {
        const list = refAreas(n);
        return list && list.every((a) => a.sheet === view.sheet) ? list : null;
    }
    // Selects areas of the sheet shown (the last one with the active cell).
    function selectAreas(list) {
        if (!list || !list.length) return;
        if (entry) commit(null);
        const last = list[list.length - 1];
        const rest = list.slice(0, -1).map((a) => ({ kind: a.kind, r1: a.r1, c1: a.c1, r2: a.r2, c2: a.c2 }));
        const s = last.kind === "rows" ? { kind: "rows", nr: last.r1, nc: 0, fr: last.r2, fc: 0 } : last.kind === "cols" ? { kind: "cols", nr: 0, nc: last.c1, fr: 0, fc: last.c2 } : areaSel(last.r1, last.c1, last.r2, last.c2);
        setSel(Object.assign(s, { areas: rest }), true);
    }

    // The rules of the sheet as "条件付き書式ルールの管理" has them, at first.
    function condManageState() {
        const list = (view.sheet.condRules || []).map((r) => ({ id: r.id, now: Object.assign({}, r), range: r.range, stop: !!r.stop, edited: false }));
        return { list, scope: "selection", chosen: -1, changed: false };
    }
    // `state`: the list as the dialog has it (kept while a rule is edited in its own dialog).
    function manageCond(state) {
        if (!editable || busy || !view) return;
        if (entry) commit(null);
        if (!state) state = condManageState();
        const form = openDialog(T("条件付き書式ルールの管理", "Conditional Formatting Rules Manager"), "condmgr");
        const scopeLine = form.appendChild(el("label"));
        scopeLine.appendChild(el("span", "lbl", T("書式ルールの表示:", "Show formatting rules for:")));
        const scope = scopeLine.appendChild(el("select"));
        scope.dataset.field = "scope";
        for (const [v, label] of [["selection", T("現在の選択範囲", "Current Selection")], ["sheet", T("このワークシート", "This Worksheet")]]) scope.appendChild(el("option", null, label)).value = v;
        scope.value = state.scope;
        const tools = form.appendChild(el("div", "condtools"));
        const tool = (label, key, act) => {
            const b = tools.appendChild(el("button", null, label));
            b.type = "button";
            b.dataset.act = key;
            b.addEventListener("click", act);
            return b;
        };
        const table = form.appendChild(el("div", "condlist"));
        // The rules shown: those of the sheet, or those on the cells selected.
        const shown = () =>
            state.list
                .map((r, i) => i)
                .filter((i) => {
                    if (state.scope === "sheet" || !sel) return true;
                    const areas = condAreas(state.list[i].range) || [];
                    return areas.some((a) => allAreas().some((s) => a.r1 <= s.r2 && a.r2 >= s.r1 && a.c1 <= s.c2 && a.c2 >= s.c1));
                });
        const reopen = () => manageCond(state);
        if (state.chosen === -1 && state.scope === "selection" && !shown().length) {
            state.scope = "sheet";
            scope.value = "sheet";
        }
        const add = tool(T("新規ルール…", "New Rule…"), "new", () =>
            askCond({
                back: reopen,
                done: (rule, range) => {
                    // Excel puts a new rule first.
                    state.list.unshift({ id: null, now: rule, range, stop: false, edited: true });
                    state.chosen = 0;
                    state.changed = true;
                    reopen();
                },
            }),
        );
        const edit = tool(T("ルールの編集…", "Edit Rule…"), "edit", () => {
            const r = state.list[state.chosen];
            if (!r || r.now.editable === false) return;
            askCond({
                rule: r.now,
                range: r.range,
                back: reopen,
                done: (rule, range) => {
                    r.now = rule;
                    r.range = range;
                    r.edited = true;
                    state.changed = true;
                    reopen();
                },
            });
        });
        const del = tool(T("ルールの削除", "Delete Rule"), "delete", () => {
            if (state.chosen < 0) return;
            const was = state.chosen;
            state.list.splice(was, 1);
            const left = shown();
            state.chosen = left.find((i) => i >= was) ?? (left.length ? left[left.length - 1] : -1);
            state.changed = true;
            draw();
        });
        const move = (up) => {
            const list = shown();
            const at = list.indexOf(state.chosen);
            const to = list[up ? at - 1 : at + 1];
            if (at < 0 || to === undefined) return;
            const l = state.list;
            [l[state.chosen], l[to]] = [l[to], l[state.chosen]];
            state.chosen = to;
            state.changed = true;
            draw();
        };
        const upBtn = tool("", "up", () => move(true));
        upBtn.title = T("上へ移動（優先順位を上げる）", "Move Up (raise the priority)");
        upBtn.className = "iconbtn";
        upBtn.appendChild(el("span", "chev up"));
        const downBtn = tool("", "down", () => move(false));
        downBtn.title = T("下へ移動（優先順位を下げる）", "Move Down (lower the priority)");
        downBtn.className = "iconbtn";
        downBtn.appendChild(el("span", "chev"));
        function draw() {
            table.textContent = "";
            const head = table.appendChild(el("div", "condhead"));
            for (const t of [T("ルール（表示順で適用）", "Rule (applied in order shown)"), T("書式", "Formats"), T("適用先", "Applies to"), T("条件を満たす場合は停止", "Stop If True")]) head.appendChild(el("span", null, t));
            const list = shown();
            if (!list.includes(state.chosen)) state.chosen = list.length ? list[0] : -1;
            for (const i of list) {
                const r = state.list[i];
                const row = table.appendChild(el("div", `condrule${i === state.chosen ? " on" : ""}`));
                row.dataset.id = r.id || "new";
                row.appendChild(el("span", "what", condText(r.now)));
                row.appendChild(el("span", "how")).appendChild(condSample(r.now));
                const where = row.appendChild(el("input"));
                where.type = "text";
                where.spellcheck = false;
                where.dataset.field = "range";
                where.value = condRefText(r.range);
                where.addEventListener("change", () => {
                    const areas = condAreas(where.value);
                    if (!areas) {
                        where.setCustomValidity(T("参照が正しくありません", "Invalid reference"));
                        where.reportValidity();
                        return;
                    }
                    where.setCustomValidity("");
                    r.range = condRangeText(areas);
                    state.changed = true;
                });
                const stopBox = row.appendChild(el("span", "stop")).appendChild(el("input"));
                stopBox.type = "checkbox";
                stopBox.checked = r.stop;
                stopBox.disabled = ["dataBar", "colorScale", "iconSet"].includes(r.now.type);
                stopBox.addEventListener("change", () => {
                    r.stop = stopBox.checked;
                    state.changed = true;
                });
                row.addEventListener("mousedown", () => {
                    state.chosen = i;
                    for (const x of table.querySelectorAll(".condrule.on")) x.classList.remove("on");
                    row.classList.add("on");
                    showTools();
                });
                row.addEventListener("dblclick", (e) => {
                    if (e.target.tagName !== "INPUT") edit.click();
                });
            }
            if (!list.length) table.appendChild(el("div", "condnone", state.scope === "sheet" ? T("このシートに条件付き書式はありません。", "There are no conditional formats on this sheet.") : T("選択範囲に条件付き書式はありません。", "The selection has no conditional formats.")));
            showTools();
        }
        function showTools() {
            const list = shown();
            const at = list.indexOf(state.chosen);
            const r = state.list[state.chosen];
            edit.disabled = !r || r.now.editable === false;
            edit.title = r && r.now.editable === false ? T("このルール（Excel 2010 以降の形式など）は、このダイアログでは編集できません（削除・移動・適用先の変更はできます）", "This rule (of the Excel 2010 format or later, etc.) cannot be edited in this dialog (it can be deleted, moved, and its range changed)") : "";
            del.disabled = at < 0;
            upBtn.disabled = at <= 0;
            downBtn.disabled = at < 0 || at >= list.length - 1;
            add.disabled = !sel;
        }
        scope.addEventListener("change", () => {
            state.scope = scope.value;
            draw();
        });
        draw();
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const bad = [...table.querySelectorAll("input[data-field=range]")].find((i) => !condAreas(i.value));
            if (bad) {
                bad.setCustomValidity(T("参照が正しくありません", "Invalid reference"));
                bad.reportValidity();
                return;
            }
            closeDialog();
            if (!state.changed) return;
            const before = new Map((view.sheet.condRules || []).map((r) => [r.id, r]));
            const rules = state.list.map((r) => {
                const out = r.id ? { id: r.id } : {};
                const was = r.id && before.get(r.id);
                if (r.edited) {
                    const rule = Object.assign({}, r.now);
                    delete rule.id;
                    delete rule.range;
                    delete rule.editable;
                    delete rule.stop;
                    Object.assign(out, rule);
                }
                if (!was || r.range !== was.range) out.range = r.range;
                if (!was || r.stop !== !!was.stop || r.edited) out.stop = r.stop;
                return out;
            });
            postEdit([{ op: "conditionalRules", sheet: view.sheet.name, rules }]);
        });
    }

    // A merged cell among the cells selected.
    function mergedIn(s) {
        return !!s && view.sheet.merges.some(([a, b, c, d]) => a <= s.r2 && c >= s.r1 && b <= s.c2 && d >= s.c1);
    }
    // `how`: "center" (merged and centered), "across" (each row on its own), "merge", "unmerge".
    function merge(how) {
        if (!sel || !view || sel.kind === "all" || !oneArea()) return;
        const sheet = view.sheet.name;
        const range = areaText(sel);
        if (how === "unmerge") postEdit([{ op: "unmerge", sheet, range }]);
        else if (single(sel)) return;
        else if (how === "across") postEdit([{ op: "merge", sheet, range, across: true }]);
        else if (how === "center") postEdit([{ op: "merge", sheet, range }, { op: "format", sheet, range, set: { align: "center" } }]);
        else postEdit([{ op: "merge", sheet, range }]);
    }
    // By the column of the active cell: the cells selected, or the data around the cell.
    function sortBy(desc) {
        if (sel && view && oneArea()) postEdit([{ op: "sort", sheet: view.sheet.name, range: rangeOrCell(), by: colName(sel.ac), desc }]);
    }
    // "選択したセルの色を上に表示" (and the font's color, the icon): the cells that look as the
    // active cell does go first.
    function sortByLook(kind) {
        if (!sel || !view || !oneArea()) return;
        const look = looksOf(view.sheet, sel.ar, sel.ac, view.cells.get(sel.ar * KEY + sel.ac));
        postEdit([{ op: "sort", sheet: view.sheet.name, range: rangeOrCell(), keys: [{ by: colName(sel.ac), ...lookEdit(kind, look[kind]) }] }]);
    }
    function toggleFilter() {
        if (!editable || !sel || !view || !oneArea()) return;
        const sheet = view.sheet.name;
        postEdit([view.sheet.filter ? { op: "filter", sheet, off: true } : { op: "filter", sheet, range: rangeOrCell() }]);
    }
    function hide(hidden) {
        if (!sel || !view) return;
        const sheet = view.sheet.name;
        if (sel.kind === "all") postEdit([{ op: "hide", sheet, range: `1:${MAXR}`, hidden }, { op: "hide", sheet, range: `A:${colName(MAXC - 1)}`, hidden }]);
        else if (allAreas().every((a) => a.kind === sel.kind && a.kind !== "cells")) postEdit(allAreas().map((a) => ({ op: "hide", sheet, range: rangeText(a), hidden })));
    }

    // A box under a button of the toolbar (closed as the menu is).
    function openPop(anchor, cls) {
        closeMenu();
        menu = document.body.appendChild(el("div", `menu pop ${cls || ""}`));
        menu.dataset.vscodeContext = JSON.stringify({ preventDefaultContextMenuItems: true });
        const b = anchor.getBoundingClientRect();
        const pop = menu;
        // Placed when it is filled.
        requestAnimationFrame(() => {
            if (menu !== pop) return;
            pop.style.left = `${Math.max(0, Math.min(b.left, window.innerWidth - pop.offsetWidth - 4))}px`;
            pop.style.top = `${Math.max(0, Math.min(b.bottom + 1, window.innerHeight - pop.offsetHeight - 4))}px`;
        });
        Object.assign(pop.style, { left: `${b.left}px`, top: `${b.bottom + 1}px` });
        return pop;
    }
    // An item of the menu `pop` that opens a submenu beside it (`fill(sub)` fills it): on the
    // mouse over it, a click, → or Enter (← in the submenu goes back). One open at a time.
    function subMenu(pop, label, fill) {
        const b = pop.appendChild(el("button", "hassub"));
        b.type = "button";
        b.setAttribute("aria-haspopup", "menu");
        b.appendChild(el("span", null, label));
        b.appendChild(el("i", "subarrow"));
        const open = (focus) => {
            if (pop.sub && pop.sub.owner === b) {
                if (focus) pop.sub.focusFirst();
                return;
            }
            if (pop.sub) pop.sub.close();
            const sub = pop.appendChild(el("div", "menu pop sub"));
            sub.setAttribute("role", "menu");
            fill(sub);
            b.classList.add("open");
            b.setAttribute("aria-expanded", "true");
            // Beside the item (on the left when there is no room on the right).
            const r = b.getBoundingClientRect();
            const p = pop.getBoundingClientRect();
            const left = p.right + sub.offsetWidth > window.innerWidth - 4 ? Math.max(0, p.left - sub.offsetWidth) : p.right - 1;
            sub.style.left = `${left}px`;
            sub.style.top = `${Math.max(0, Math.min(r.top - 5, window.innerHeight - sub.offsetHeight - 4))}px`;
            const close = () => {
                sub.remove();
                b.classList.remove("open");
                b.setAttribute("aria-expanded", "false");
                if (pop.sub && pop.sub.owner === b) pop.sub = null;
            };
            const focusFirst = () => {
                const first = sub.querySelector("button");
                if (first) first.focus();
            };
            pop.sub = { owner: b, close, focusFirst };
            sub.addEventListener("keydown", (e) => {
                if (e.key !== "ArrowLeft") return;
                e.preventDefault();
                e.stopPropagation();
                close();
                b.focus();
            });
            if (focus) focusFirst();
        };
        b.addEventListener("mouseenter", () => open(false));
        b.addEventListener("click", () => open(true));
        b.addEventListener("keydown", (e) => {
            if (e.key !== "ArrowRight") return;
            e.preventDefault();
            open(true);
        });
        // The mouse over another item of the menu closes the submenu.
        if (!pop.subWatch) {
            pop.subWatch = true;
            pop.addEventListener("mouseover", (e) => {
                const item = e.target.closest && e.target.closest("button");
                if (item && item.parentNode === pop && pop.sub && pop.sub.owner !== item) pop.sub.close();
            });
        }
        return b;
    }
    function popItem(pop, label, act) {
        const b = pop.appendChild(el("button"));
        b.type = "button";
        b.appendChild(el("span", null, label));
        b.addEventListener("click", () => {
            closeMenu();
            focusGrid();
            act();
        });
        return b;
    }
    const PALETTE = ["#000000", "#ffffff", "#7f7f7f", "#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050", "#00b0f0", "#0070c0", "#002060", "#7030a0", "#f2f2f2", "#d9d9d9", "#fce4d6", "#fff2cc", "#e2efda", "#ddebf7", "#d9e1f2"];
    // A color chosen: given to the cells, and kept for the button (as Excel's last color).
    function useColor(name, color) {
        lastColor[name] = color;
        const bar = tools[name] && tools[name].querySelector(".bar");
        if (bar) bar.style.background = color;
        format({ [name]: color });
    }
    // The colors to choose from; `name` is the format ("color", "fill"), `none` what no color is called.
    // `pick`: what the color chosen is for (else the cells' format).
    function openColors(anchor, name, none, pick) {
        fillColors(openPop(anchor, "colors"), name, none, pick);
    }
    function fillColors(pop, name, none, pick) {
        if (none) popItem(pop, none, () => (pick ? pick(null) : format({ [name]: null })));
        const grid = pop.appendChild(el("div", "swatches"));
        for (const color of PALETTE) {
            const b = grid.appendChild(el("button", "swatch"));
            b.type = "button";
            b.title = color;
            b.dataset.color = color;
            b.style.background = color;
            b.addEventListener("click", () => {
                closeMenu();
                focusGrid();
                if (pick) pick(color.toUpperCase());
                else useColor(name, color.toUpperCase());
            });
        }
        // Any other color: picked on its square (saturation and brightness) and hue, or typed.
        const start = (name && lastColor[name]) || "#4472C4";
        colorPicker(pop, start, (color) => {
            closeMenu();
            focusGrid();
            if (pick) pick(color);
            else useColor(name, color);
        });
    }
    // A color picker (as shadcn's): a square of saturation × brightness, a bar of hue, the color as
    // hex or RGB, OK (`done("#RRGGBB")`).
    function colorPicker(into, start, done) {
        const form = into.appendChild(el("form", "picker"));
        const area = form.appendChild(el("div", "sv"));
        const dot = area.appendChild(el("span", "knob"));
        const hueBar = form.appendChild(el("div", "hue"));
        const hueDot = hueBar.appendChild(el("span", "knob"));
        for (const [k, label] of [[dot, T("彩度と明るさ", "Saturation and brightness")], [hueDot, T("色相", "Hue")]]) {
            k.tabIndex = 0;
            k.setAttribute("role", "slider");
            k.setAttribute("aria-label", label);
        }
        const row = form.appendChild(el("div", "pickrow"));
        const mode = row.appendChild(el("select"));
        mode.setAttribute("aria-label", T("表記", "Notation"));
        for (const [v, label] of [["hex", "Hex"], ["rgb", "RGB"]]) mode.appendChild(el("option", null, label)).value = v;
        const box = row.appendChild(el("label", "pickvalue"));
        const hash = box.appendChild(el("span", "hash", "#"));
        const input = box.appendChild(el("input"));
        input.type = "text";
        input.spellcheck = false;
        input.setAttribute("aria-label", T("色", "Color"));
        const foot = form.appendChild(el("div", "pickfoot"));
        const sample = foot.appendChild(el("span", "picksample"));
        const ok = foot.appendChild(el("button", "ok", "OK"));
        ok.type = "submit";
        // The color as hue (0-360), saturation and value (0-1).
        let [h, sat, val] = hexToHsv(start);
        const hex = () => hsvToHex(h, sat, val);
        const show = (typed) => {
            area.style.background = `linear-gradient(to top, #000, transparent), linear-gradient(to right, #fff, hsl(${h}, 100%, 50%))`;
            dot.style.left = `${sat * 100}%`;
            dot.style.top = `${(1 - val) * 100}%`;
            dot.style.background = hex();
            hueDot.style.left = `${(h / 360) * 100}%`;
            hueDot.style.background = `hsl(${h}, 100%, 50%)`;
            sample.style.background = hex();
            hash.hidden = mode.value !== "hex";
            if (!typed) {
                const c = hex();
                input.value = mode.value === "hex" ? c.slice(1) : [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16)).join(", ");
            }
            input.setCustomValidity("");
        };
        // Dragged (or clicked) on the square or the bar.
        const drag = (target, at) => {
            target.addEventListener("pointerdown", (e) => {
                e.preventDefault();
                target.setPointerCapture(e.pointerId);
                const move = (ev) => {
                    const r = target.getBoundingClientRect();
                    at(Math.min(1, Math.max(0, (ev.clientX - r.left) / r.width)), Math.min(1, Math.max(0, (ev.clientY - r.top) / r.height)));
                    show();
                };
                move(e);
                (target === area ? dot : hueDot).focus();
                const up = () => {
                    target.removeEventListener("pointermove", move);
                    target.removeEventListener("pointerup", up);
                };
                target.addEventListener("pointermove", move);
                target.addEventListener("pointerup", up);
            });
        };
        drag(area, (x, y) => ([sat, val] = [x, 1 - y]));
        drag(hueBar, (x) => (h = Math.min(359.9, x * 360)));
        const keys = (k, step) =>
            k.addEventListener("keydown", (e) => {
                const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, 1], ArrowDown: [0, -1] }[e.key];
                if (!d) return;
                e.preventDefault();
                e.stopPropagation();
                step(d[0] * (e.shiftKey ? 10 : 1), d[1] * (e.shiftKey ? 10 : 1));
                show();
            });
        keys(dot, (dx, dy) => {
            sat = Math.min(1, Math.max(0, sat + dx / 100));
            val = Math.min(1, Math.max(0, val + dy / 100));
        });
        keys(hueDot, (dx) => (h = Math.min(359.9, Math.max(0, h + dx))));
        // Typed: as hex (RRGGBB, RGB) or as R, G, B.
        const typed = () => {
            const t = input.value.trim();
            let c = null;
            const m = /^#?([0-9a-f]{6}|[0-9a-f]{3})$/i.exec(t);
            if (m) c = m[1].length === 3 ? m[1].replace(/./g, "$&$&") : m[1];
            const n = t.split(/[\s,]+/).filter(Boolean).map(Number);
            if (!c && n.length === 3 && n.every((x) => Number.isInteger(x) && x >= 0 && x <= 255)) c = n.map((x) => x.toString(16).padStart(2, "0")).join("");
            return c && `#${c.toUpperCase()}`;
        };
        input.addEventListener("input", () => {
            const c = typed();
            if (!c) return;
            [h, sat, val] = hexToHsv(c);
            show(true);
        });
        mode.addEventListener("change", () => show());
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            if (document.activeElement === input && !typed()) {
                input.setCustomValidity(mode.value === "hex" ? T("RRGGBB の 16 進数で入力してください", "Enter a hexadecimal RRGGBB") : T("0 から 255 の数を 3 つ入力してください", "Enter 3 numbers from 0 to 255"));
                input.reportValidity();
                return;
            }
            done(hex());
        });
        show();
        return form;
    }
    // A box of a color in a dialog (for <input type="color">, whose picker is the system's): its
    // `value` ("#rrggbb"), `input` and `change` when another is picked in the page's picker.
    function colorInput(start) {
        const b = el("button", "colorinput");
        b.type = "button";
        const sw = b.appendChild(el("span", "sw"));
        let value = "#000000";
        Object.defineProperty(b, "value", {
            get: () => value,
            set: (v) => {
                value = String(v).toLowerCase();
                sw.style.background = value;
                b.title = value.toUpperCase();
            },
        });
        b.value = start || "#000000";
        b.appendChild(el("span", "chev"));
        b.addEventListener("click", () => {
            const pop = openPop(b, "colors pickeronly");
            colorPicker(pop, value, (color) => {
                closeMenu();
                b.value = color;
                b.dispatchEvent(new Event("input", { bubbles: true }));
                b.dispatchEvent(new Event("change", { bubbles: true }));
                b.focus();
            });
        });
        return b;
    }
    function hexToHsv(c) {
        const m = /^#?([0-9a-f]{6})$/i.exec(c || "");
        const [r, g, b] = m ? [0, 2, 4].map((i) => parseInt(m[1].slice(i, i + 2), 16) / 255) : [0, 0, 0];
        const max = Math.max(r, g, b);
        const d = max - Math.min(r, g, b);
        let h = 0;
        if (d) h = max === r ? ((g - b) / d) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
        return [(h * 60 + 360) % 360, max ? d / max : 0, max];
    }
    function hsvToHex(h, s, v) {
        const f = (n) => {
            const k = (n + h / 60) % 6;
            return Math.round((v - v * s * Math.max(0, Math.min(k, 4 - k, 1))) * 255);
        };
        return `#${[f(5), f(3), f(1)].map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase()}`;
    }
    // The borders of the ribbon's menu (as Excel's, in its groups) and the sides each draws: its
    // lines of the 線のスタイル chosen ("s"), thick ("t") or double ("d").
    const BORDERS = [
        [["bottom", T("下罫線", "Bottom border"), { b: "s" }], ["top", T("上罫線", "Top border"), { t: "s" }], ["left", T("左罫線", "Left border"), { l: "s" }], ["right", T("右罫線", "Right border"), { r: "s" }]],
        [["none", T("枠なし", "No Border"), {}], ["all", T("格子", "All Borders"), { t: "s", b: "s", l: "s", r: "s", h: "s", v: "s" }], ["outline", T("外枠", "Outline"), { t: "s", b: "s", l: "s", r: "s" }], ["thick", T("太い外枠", "Thick Outside Borders"), { t: "t", b: "t", l: "t", r: "t" }]],
        [["doubleBottom", T("下二重罫線", "Bottom Double Border"), { b: "d" }], ["thickBottom", T("下太罫線", "Thick Bottom Border"), { b: "t" }], ["topBottom", T("上罫線 + 下罫線", "Top and Bottom Border"), { t: "s", b: "s" }], ["topThickBottom", T("上罫線 + 下太罫線", "Top and Thick Bottom Border"), { t: "s", b: "t" }], ["topDoubleBottom", T("上罫線 + 下二重罫線", "Top and Double Bottom Border"), { t: "s", b: "d" }]],
        [["diagonalDown", T("斜め罫線（＼）", "Diagonal border (\\)"), { dd: "s" }], ["diagonalUp", T("斜め罫線（／）", "Diagonal border (/)"), { du: "s" }]],
    ];
    // The lines of 線のスタイル (as Excel's list, in the file's names) and how they are drawn:
    // [width, dashes (SVG), double].
    const BORDER_LINES = [
        ["thin", T("細線", "Thin"), [1, ""]],
        ["hair", T("極細線", "Hair"), [1, "1 1"]],
        ["dotted", T("点線", "Dotted"), [1, "1 2"]],
        ["dashDotDot", T("二点鎖線", "Dash Dot Dot"), [1, "6 2 1 2 1 2"]],
        ["dashDot", T("一点鎖線", "Dash Dot"), [1, "6 2 1 2"]],
        ["dashed", T("破線", "Dashed"), [1, "3 2"]],
        ["double", T("二重線", "Double"), [1, "", true]],
        ["medium", T("中線", "Medium"), [2, ""]],
        ["mediumDashed", T("中破線", "Medium Dashed"), [2, "5 2"]],
        ["mediumDashDot", T("中一点鎖線", "Medium Dash Dot"), [2, "7 2 2 2"]],
        ["mediumDashDotDot", T("中二点鎖線", "Medium Dash Dot Dot"), [2, "7 2 2 2 2 2"]],
        ["slantDashDot", T("斜め一点鎖線", "Slanted Dash Dot"), [2, "7 1 3 1"]],
        ["thick", T("太線", "Thick"), [3, ""]],
    ];
    // The icon of a border of the menu: the cell's gridlines dotted, the sides it draws on them.
    function borderIcon(sides) {
        const line = (k, x1, y1, x2, y2) => {
            const v = sides[k];
            if (!v) return "";
            if (v === "d") {
                const [dx, dy] = y1 === y2 ? [0, 1.2] : [1.2, 0];
                return `<path d="M${x1 - dx} ${y1 - dy}L${x2 - dx} ${y2 - dy}M${x1 + dx} ${y1 + dy}L${x2 + dx} ${y2 + dy}" stroke-width="1"/>`;
            }
            return `<path d="M${x1} ${y1}L${x2} ${y2}" stroke-width="${v === "t" ? 2.2 : 1.2}"/>`;
        };
        const span = el("span", "ico bico");
        span.innerHTML =
            '<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-linecap="square" aria-hidden="true">' +
            '<path d="M2.5 2.5h11v11h-11zM8 2.5v11M2.5 8h11" stroke="#9a9a9a" stroke-width="1" stroke-dasharray="1 1"/>' +
            line("t", 2.5, 2.5, 13.5, 2.5) +
            line("b", 2.5, 13.5, 13.5, 13.5) +
            line("l", 2.5, 2.5, 2.5, 13.5) +
            line("r", 13.5, 2.5, 13.5, 13.5) +
            line("h", 2.5, 8, 13.5, 8) +
            line("v", 8, 2.5, 8, 13.5) +
            line("dd", 2.5, 2.5, 13.5, 13.5) +
            line("du", 2.5, 13.5, 13.5, 2.5) +
            "</svg>";
        return span;
    }
    // A line of 線のスタイル drawn `w` wide, in `color`.
    function lineSample(name, w, color) {
        const [width, dash, double] = (BORDER_LINES.find((l) => l[0] === name) || BORDER_LINES[0])[2];
        const c = color || "currentColor";
        const path = double ? `<path d="M0 6.5h${w}M0 9.5h${w}" stroke-width="1"/>` : `<path d="M0 8h${w}" stroke-width="${width}"${dash ? ` stroke-dasharray="${dash}"` : ""}/>`;
        return `<svg viewBox="0 0 ${w} 16" width="${w}" height="16" fill="none" stroke="${c}" aria-hidden="true">${path}</svg>`;
    }
    // The formats of the ribbon's list (as Japanese Excel 2021 gives them, in the file's spelling).
    const ACCOUNTING_YEN = '_ ¥* #,##0_ ;_ ¥* -#,##0_ ;_ ¥* "-"_ ;_ @_ ';
    const NUMBER_FORMATS = [
        ["General", T("標準", "General")],
        ["0.00", T("数値", "Number")],
        ["¥#,##0;[Red]¥-#,##0", T("通貨", "Currency")],
        [ACCOUNTING_YEN, T("会計", "Accounting")],
        ["m/d/yyyy", T("短い日付形式", "Short Date")],
        ["[$-F800]dddd, mmmm dd, yyyy", T("長い日付形式", "Long Date")],
        ["[$-F400]h:mm:ss AM/PM", T("時刻", "Time")],
        ["0.00%", T("パーセンテージ", "Percentage")],
        ["# ?/?", T("分数", "Fraction")],
        ["0.00E+00", T("指数", "Scientific")],
        ["@", T("文字列", "Text")],
    ];
    const FONT_SIZES = [6, 8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
    // The fonts listed until those of the system are known.
    const FONT_NAMES = ["游ゴシック", "游ゴシック Light", "游明朝", "ＭＳ ゴシック", "ＭＳ Ｐゴシック", "ＭＳ 明朝", "ＭＳ Ｐ明朝", "メイリオ", "Meiryo UI", "BIZ UDゴシック", "BIZ UDPゴシック", "Arial", "Calibri", "Century", "Consolas", "Segoe UI", "Times New Roman", "Verdana"];
    // The fonts installed on the system: VS Code's editor lists them (the page asks it), the
    // playground asks the browser (the Local Font Access API: the browser asks the user the first
    // time the list is opened). Kept with the page's state: the page is drawn again at each edit.
    let systemFonts = Array.isArray(saved.fonts) ? saved.fonts : null;
    let fontsAsked = !!systemFonts;
    let fontsWaiting = null;
    const inVsCode = typeof acquireVsCodeApi === "function";
    function takeFonts(names) {
        const seen = new Set();
        const list = [];
        for (const n of names) {
            const name = String(n || "").trim();
            // (Windows lists the vertical writing of a font as "@" and its name.)
            if (!name || name.startsWith("@") || seen.has(name)) continue;
            seen.add(name);
            list.push(name);
        }
        if (!list.length) return;
        list.sort((a, b) => a.localeCompare(b, "ja"));
        systemFonts = list;
        remember({ fonts: list });
        if (fontsWaiting) fontsWaiting();
    }
    function askFonts() {
        if (fontsAsked) return;
        fontsAsked = true;
        if (inVsCode) vscode.postMessage({ type: "fonts" });
        else if (typeof window.queryLocalFonts === "function") {
            // (Called on the click that opens the list: the browser asks for the permission then.)
            window
                .queryLocalFonts()
                .then((fonts) => takeFonts(fonts.map((f) => f.family)))
                .catch(() => {
                    // Not allowed: the fonts of Office listed.
                });
        }
    }
    // The list of the fonts under the font box: each in its own font; `pick` takes the one chosen.
    function openFontList(anchor, pick, current) {
        askFonts();
        const fill = () => {
            const now = current !== undefined ? current : tools.fontName.value.trim();
            const names = systemFonts || FONT_NAMES;
            pop.textContent = "";
            const list = names.includes(now) || !now ? names : [now].concat(names);
            let on = null;
            for (const name of list) {
                const b = popItem(pop, name, () => pick(name));
                b.dataset.font = name;
                b.style.fontFamily = `"${name.replace(/["\\]/g, "")}", sans-serif`;
                if (name === now) {
                    b.classList.add("on");
                    on = b;
                }
            }
            if (!systemFonts && fontsAsked && !inVsCode && typeof window.queryLocalFonts !== "function") {
                pop.appendChild(el("div", "pnote", T("このブラウザーではシステムのフォントを一覧できません（名前を入力すると使えます）", "This browser cannot list the system's fonts (type a name to use it)")));
            }
            if (on) pop.scrollTop = Math.max(0, on.offsetTop - pop.clientHeight / 2);
        };
        const pop = openPop(anchor, "fonts");
        fontsWaiting = () => {
            if (menu === pop) fill();
        };
        fill();
    }

    // The number format with one decimal more (fewer): Excel's 小数点以下の表示桁数を増やす (減らす).
    function stepDecimals(code, up) {
        if (code === "@") return null;
        if (code === "General") return up ? "0.0" : "0";
        return code
            .split(";")
            .map((part) => {
                const m = /\.(0+)/.exec(part);
                if (m) {
                    const n = m[1].length + (up ? 1 : -1);
                    return part.slice(0, m.index) + (n > 0 ? `.${"0".repeat(n)}` : "") + part.slice(m.index + m[0].length);
                }
                if (!up) return part;
                const d = /[0#](?![\s\S]*[0#])/.exec(part);
                return d ? `${part.slice(0, d.index + 1)}.0${part.slice(d.index + 1)}` : part;
            })
            .join(";");
    }
    // The font size of the active cell one step up (down): Excel's フォント サイズの拡大 (縮小).
    function stepFontSize(up) {
        const now = view && charTarget() ? charFont().size || fontOfCss(view.sheet, activeCss()).pt : view ? fontOfCss(view.sheet, activeCss()).pt : 11;
        const next = up ? FONT_SIZES.find((n) => n > now) : [...FONT_SIZES].reverse().find((n) => n < now);
        if (next) format({ fontSize: next });
    }
    // The whole columns (rows) of the selection, as the ranges `size` and `hide` take.
    const wholeCols = () => (sel.kind === "all" ? `A:${colName(MAXC - 1)}` : `${colName(sel.c1)}:${colName(sel.c2)}`);
    const wholeRows = () => `${sel.r1 + 1}:${sel.r2 + 1}`;
    function hideWhole(cols, hidden) {
        if (!sel || !view || !oneArea()) return;
        postEdit([{ op: "hide", sheet: view.sheet.name, range: cols ? wholeCols() : wholeRows(), hidden }]);
    }
    // ---- ホーム > 書式: the sheets (hidden, shown again, moved or copied, protected) and the
    // cells' lock.

    // "既定の幅": the width of the columns given none, in characters (as Excel counts them).
    function askStandardWidth() {
        if (!editable || busy || !view) return;
        const sheet = view.sheet;
        const px = sheet.defaultWidth || 72;
        const now = px < 13 ? px / 13 : (px - 5) / 8;
        const form = openDialog(T("標準の幅", "Standard Width"), "stdwidth");
        const input = field(form, T("標準の列幅", "Standard column width"), "number");
        input.min = "0";
        input.max = "255";
        input.step = "0.01";
        input.value = String(Math.round(now * 100) / 100);
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const width = +input.value;
            if (!(width >= 0 && width <= 255) || input.value.trim() === "") {
                input.setCustomValidity(T("0 から 255 までの数値を入力してください。", "Enter a number from 0 to 255."));
                input.reportValidity();
                return;
            }
            closeDialog();
            postEdit([{ op: "standardWidth", sheet: sheet.name, width }]);
        });
        input.addEventListener("input", () => input.setCustomValidity(""));
        input.focus();
        input.select();
    }
    // "シートを表示しない": the next visible sheet is shown in its place.
    // ---- 校閲 > ブックの保護 (シート構成): while the structure of the workbook is protected,
    // its sheets are not added, deleted, renamed, moved, copied, hidden or shown, nor their
    // tabs colored, as in Excel.
    const bookProtection = data.protection || null;
    const BOOK_PROTECTED = T("ブックは保護されています。変更できません。", "Workbook is protected and cannot be changed.");
    const STRUCTURE_OPS = ["sheet", "moveSheet", "sheetVisible", "tabColor"];
    function structureLocked() {
        if (!bookProtection) return false;
        showError(BOOK_PROTECTED);
        return true;
    }
    // "シート構成とウィンドウの保護": a password (asked again); on a protected workbook, the
    // protection is taken off (with its password, when it has one).
    function askProtectBook() {
        if (!editable || busy || runLocked()) return;
        if (entry) commit(null);
        if (bookProtection) {
            const op = { op: "protectWorkbook", on: false, password: "" };
            if (!bookProtection.password) {
                postEdit([op]);
                return;
            }
            const form = openDialog(T("ブック保護の解除", "Unprotect Workbook"), "protectdlg");
            const input = field(form, T("パスワード", "Password"), "password");
            dialogButtons(form);
            form.addEventListener("submit", (e) => {
                e.preventDefault();
                closeDialog();
                postEdit([{ ...op, password: input.value }]);
            });
            input.focus();
            return;
        }
        const form = openDialog(T("シート構成とウィンドウの保護", "Protect Structure and Windows"), "protectdlg");
        const password = field(form, T("パスワード (省略可)", "Password (optional)"), "password");
        password.autocomplete = "new-password";
        form.appendChild(el("div", "lbl", T("保護対象", "Protect workbook for")));
        const structure = check(form, T("シート構成", "Structure"), true);
        // (Excel 2013 and later do not protect the windows.)
        check(form, T("ウィンドウ", "Windows"), false).disabled = true;
        const ok = dialogButtons(form).querySelector(".ok");
        structure.addEventListener("change", () => (ok.disabled = !structure.checked));
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const op = { op: "protectWorkbook", password: password.value };
            if (!password.value) {
                closeDialog();
                postEdit([op]);
                return;
            }
            // "パスワードの確認".
            const again = openDialog(T("パスワードの確認", "Confirm Password"), "protectdlg");
            const input = field(again, T("パスワードをもう一度入力してください。", "Reenter password to proceed."), "password");
            again.appendChild(el("div", "note", T("注意: 忘れてしまったパスワードは回復できません。パスワードとそれに対応するブック名とシート名を一覧にして、安全な場所に保管することをお勧めします (パスワードは大文字と小文字が区別されることに注意してください)。", "Caution: If you lose or forget the password, it cannot be recovered. It is advisable to keep a list of passwords and their corresponding workbook and sheet names in a safe place. (Remember that passwords are case-sensitive.)")));
            dialogButtons(again);
            again.addEventListener("submit", (e2) => {
                e2.preventDefault();
                closeDialog();
                if (input.value !== password.value) {
                    showError(T("確認のパスワードが一致しません。", "Confirmation password is not identical."));
                    return;
                }
                postEdit([op]);
            });
            input.focus();
        });
        password.focus();
    }
    function hideSheet(sheet) {
        if (structureLocked()) return;
        if (!editable || busy) return;
        const visible = data.sheets.filter((s) => s.visible === "visible");
        if (sheet.visible !== "visible") return;
        if (visible.length <= 1) {
            showError(T("ブックのすべてのシートを非表示にすることはできません。", "A workbook must contain at least one visible worksheet."));
            return;
        }
        const i = visible.indexOf(sheet);
        const next = visible[i + 1] || visible[i - 1];
        remember({ sheet: next.name });
        postEdit([{ op: "sheetVisible", sheet: sheet.name, visible: false }]);
    }
    // A sheet with a tab: all of them, except the hidden ones where the workbook is used as in
    // Excel (`data.excel`: RAS on web), whose "再表示…" shows them again but never the very hidden.
    function hasTab(sheet) {
        return !data.excel || sheet.visible === "visible";
    }
    function unhidable(sheet) {
        return data.excel ? sheet.visible === "hidden" : sheet.visible !== "visible";
    }
    // "シートの再表示": the hidden sheets, any of them shown again.
    function askUnhideSheets() {
        if (structureLocked()) return;
        if (!editable || busy) return;
        const hidden = data.sheets.filter(unhidable);
        if (!hidden.length) return;
        const form = openDialog(T("再表示", "Unhide"), "unhidedlg");
        form.appendChild(el("div", "lbl", T("表示するシートを選択してください:", "Unhide sheet:")));
        const list = form.appendChild(el("select"));
        list.multiple = true;
        list.size = Math.min(8, Math.max(4, hidden.length));
        for (const s of hidden) list.appendChild(el("option", null, s.name)).value = s.name;
        list.options[0].selected = true;
        list.addEventListener("dblclick", () => form.requestSubmit());
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const names = [...list.selectedOptions].map((o) => o.value);
            closeDialog();
            if (!names.length) return;
            remember({ sheet: names[0] });
            postEdit(names.map((name) => ({ op: "sheetVisible", sheet: name, visible: true })));
        });
        list.focus();
    }
    // ---- シートの設定: the pane at the right with what is set for the sheet shown, as the
    // formats' panes: its name, tab color and visibility, its view (表示, zoom, gridlines,
    // headings, panes frozen, standard width), and its protection. Each value is set as it is
    // changed. Opened at the page `tabKey`.

    function openSheetPane(tabKey) {
        if (!editable || busy || runLocked() || !view) return;
        if (entry) commit(null);
        if (entry) return;
        closeMenu();
        openPane("sheet", tabKey || "general");
    }
    const SHEET_PAGES = [
        ["general", T("全般", "General")],
        ["view", T("表示", "View")],
        ["protect", T("保護", "Protection")],
        ["calc", T("計算方法", "Calculation")],
    ];
    const SHEET_ICONS = {
        general: '<rect x="1.5" y="2.5" width="13" height="11"/><path d="M1.5 6h13M5.5 2.5v11"/>',
        view: '<path d="M1 8s2.5-4.5 7-4.5S15 8 15 8s-2.5 4.5-7 4.5S1 8 1 8z"/><circle cx="8" cy="8" r="2"/>',
        protect: '<rect x="3" y="7" width="10" height="7.5" rx="1"/><path d="M5 7V5a3 3 0 0 1 6 0v2"/>',
        calc: '<rect x="3" y="1.5" width="10" height="13" rx="1"/><path d="M5 4h6v2.5H5zM5.5 9h1M9.5 9h1M5.5 11.5h1M9.5 11.5h1"/>',
    };
    // 再計算実行 (F9): what waits to be calculated is (in manual calculation; automatic, it is
    // calculated already).
    function calculateNow() {
        if (!editable || busy || runLocked() || !view) return;
        if (entry) commit(null);
        if (entry) return;
        postEdit([{ op: "calculate", sheet: view.sheet.name }]);
    }
    // The key of what the pane shows: drawn again when one of the sheet's settings changes.
    const sheetSettingsKey = (sheet) =>
        `sheet:${sheet.name}:${JSON.stringify([data.sheets.length, sheet.tabColor, sheet.visible, viewMode(sheet), sheet.zoom, sheet.gridLines, sheet.headings, sheet.frozen, sheet.defaultWidth, !!sheet.protection, !!bookProtection, data.calculation])}`;
    function sheetSettingsPane(body, focus) {
        const kit = paneKit(body);
        const { section, line, choices, checkRow } = kit;
        const sheet = view.sheet;
        body.appendChild(el("div", "pname", sheet.name));
        // The field that has the focus keeps it when the pane is drawn again.
        const keepFocus = () => {
            const at = document.activeElement && body.contains(document.activeElement) && document.activeElement.dataset.field;
            if (at) remember({ paneFocus: at });
        };
        const posted = (ops) => {
            keepFocus();
            postEdit(ops);
        };
        const number = (into, label, field, now, unit, take) => {
            const b = sizeBox(line(into, label), label, take, unit);
            b.input.dataset.field = field;
            b.setCm(now);
            return b;
        };

        // 全般: the name (as the tab's: Enter takes it, Esc gives back what it had), the tab's
        // color, and whether it is shown.
        const general = section("general", T("シート", "Sheet"));
        const name = line(general, T("名前", "Name")).appendChild(el("input"));
        name.type = "text";
        name.dataset.field = "sheetName";
        name.maxLength = 31;
        name.spellcheck = false;
        name.autocomplete = "off";
        name.value = sheet.name;
        name.addEventListener("input", () => name.setCustomValidity(""));
        name.addEventListener("change", () => {
            const next = name.value.trim();
            if (next === sheet.name) return;
            const problem = sheetNameProblem(next, sheet);
            if (problem) {
                name.setCustomValidity(problem);
                name.reportValidity();
                return;
            }
            keepFocus();
            postSheet({ action: "rename", sheet: sheet.name, name: next }, next);
        });
        name.addEventListener("keydown", (e) => {
            if (e.isComposing || e.keyCode === 229) return;
            if (e.key === "Enter") {
                e.preventDefault();
                e.stopPropagation();
                name.dispatchEvent(new Event("change"));
            } else if (e.key === "Escape") {
                e.preventDefault();
                e.stopPropagation();
                name.value = sheet.name;
                name.setCustomValidity("");
                focusGrid();
            }
        });
        kit.colorRow(general, T("見出しの色", "Tab color"), sheet.tabColor || null, T("色なし", "No Color"), (color) => {
            if (!structureLocked()) posted([{ op: "tabColor", sheet: sheet.name, color }]);
        }, "sheetTabColor");
        checkRow(general, T("シートを表示する", "Show the sheet"), sheet.visible === "visible", "sheetVisible", (on) => {
            if (on) {
                if (structureLocked()) return;
                remember({ sheet: sheet.name });
                posted([{ op: "sheetVisible", sheet: sheet.name, visible: true }]);
            } else hideSheet(sheet);
            // (Not shown: the box as it is, when it was refused.)
            renderPane("sheetVisible");
        });
        if (sheet.codeName) {
            line(general, T("コード名", "Code name")).appendChild(el("span", "pvalue", sheet.codeName));
        }
        if (bookProtection) general.appendChild(el("div", "pnote", T("ブックのシート構成が保護されているため、名前・見出しの色・表示は変更できません。", "The workbook's structure is protected: the name, tab color and visibility cannot be changed.")));

        // 表示
        choices(section("view", T("ブックの表示", "Workbook view")), [["normal", T("標準", "Normal")], ["pageBreakPreview", T("改ページ プレビュー", "Page Break Preview")], ["pageLayout", T("ページ レイアウト", "Page Layout")]], viewMode(sheet), (v) => saveView({ view: v }));
        const shown = section("view", T("表示", "Show"));
        number(shown, T("倍率", "Zoom"), "sheetZoom", Math.round(Z() * 100), { name: "%", step: 10, min: 10, max: 400 }, (n) => setZoom(n));
        checkRow(shown, T("目盛線", "Gridlines"), sheet.gridLines !== false, "sheetGridlines", (on) => saveView({ gridlines: on }));
        checkRow(shown, T("見出し", "Headings"), sheet.headings !== false, "sheetHeadings", (on) => saveView({ headings: on }));
        // ウィンドウ枠の固定: the rows above and the columns at the left kept on the screen.
        const frozen = section("view", T("ウィンドウ枠の固定", "Freeze Panes"));
        const [fr, fc] = sheet.frozen || [0, 0];
        const freezeTo = (rows, cols) => {
            keepFocus();
            freeze(rows || cols ? address(rows, cols) : null);
        };
        const whole = { name: "", step: 1, min: 0, max: 1000 };
        number(frozen, T("行数 (上から)", "Rows"), "sheetFrozenRows", fr, whole, (n) => freezeTo(Math.round(n), fc));
        number(frozen, T("列数 (左から)", "Columns"), "sheetFrozenCols", fc, whole, (n) => freezeTo(fr, Math.round(n)));
        // 既定の幅 (in characters, as Excel counts them).
        const px = sheet.defaultWidth || 72;
        const chars = Math.round((px < 13 ? px / 13 : (px - 5) / 8) * 100) / 100;
        number(section("view", T("セルのサイズ", "Cell size")), T("既定の列幅", "Standard width"), "sheetStandardWidth", chars, { name: T("文字", "chars"), step: 1, min: 0, max: 255 }, (width) => posted([{ op: "standardWidth", sheet: sheet.name, width }]));

        // 保護
        const prot = section("protect", T("シートの保護", "Sheet protection"));
        prot.appendChild(el("div", "pnote", sheet.protection ? T("このシートは保護されています。", "This sheet is protected.") : T("このシートは保護されていません。", "This sheet is not protected.")));
        const pb = prot.appendChild(el("div", "pbtns")).appendChild(el("button", null, sheet.protection ? T("シート保護の解除…", "Unprotect Sheet…") : T("シートの保護…", "Protect Sheet…")));
        pb.type = "button";
        pb.dataset.field = "sheetProtect";
        pb.addEventListener("click", () => (sheet.protection ? askUnprotect(sheet) : askProtect(sheet)));

        // 計算方法 (as Excel's options of the calculation: the workbook's, for all its sheets).
        const calc = data.calculation || { mode: "auto", iterate: false, maxIterations: 100, maxChange: 0.001, calcOnSave: true };
        const setCalc = (c) => posted([{ op: "calculation", sheet: sheet.name, ...c }]);
        const how = section("calc", T("ブックの計算", "Workbook Calculation"));
        how.appendChild(el("div", "pnote", T("ブック全体の設定です（すべてのシートに共通）。", "These are the workbook's settings (for all its sheets).")));
        choices(how, [["auto", T("自動", "Automatic")], ["autoNoTable", T("データ テーブル以外自動", "Automatic except for data tables")], ["manual", T("手動", "Manual")]], calc.mode, (mode) => setCalc({ mode }));
        checkRow(how, T("ブックの保存前に再計算を行う", "Recalculate workbook before saving"), calc.calcOnSave !== false, "calcOnSave", (on) => setCalc({ calcOnSave: on })).disabled = calc.mode !== "manual";
        const now = how.appendChild(el("div", "pbtns")).appendChild(el("button", null, T("再計算実行 (F9)", "Calculate Now (F9)")));
        now.type = "button";
        now.dataset.field = "calcNow";
        now.addEventListener("click", calculateNow);
        const iter = section("calc", T("反復計算", "Iterative calculation"));
        checkRow(iter, T("反復計算を行う", "Enable iterative calculation"), !!calc.iterate, "calcIterate", (on) => setCalc({ iterate: on }));
        number(iter, T("最大反復回数", "Max iterations"), "calcMaxIterations", calc.maxIterations, { name: "", step: 1, min: 1, max: 32767 }, (n) => setCalc({ maxIterations: Math.round(n) }));
        // (A box of its own: the spin box rounds to hundredths, and Excel's is 0.001.)
        const delta = line(iter, T("変化の最大値", "Max change")).appendChild(el("input"));
        delta.type = "text";
        delta.dataset.field = "calcMaxChange";
        delta.autocomplete = "off";
        delta.value = String(calc.maxChange);
        delta.addEventListener("input", () => delta.setCustomValidity(""));
        delta.addEventListener("change", () => {
            const n = Number(delta.value.trim());
            if (delta.value.trim() === "" || !(n >= 0)) {
                delta.setCustomValidity(T("0 以上の数値を入力してください。", "Enter a number, 0 or more."));
                delta.reportValidity();
                return;
            }
            if (n !== calc.maxChange) setCalc({ maxChange: n });
        });
        delta.addEventListener("keydown", (e) => {
            if (e.key === "Enter") {
                e.preventDefault();
                e.stopPropagation();
                delta.dispatchEvent(new Event("change"));
            } else if (e.key === "Escape") {
                e.preventDefault();
                e.stopPropagation();
                delta.value = String(calc.maxChange);
                delta.setCustomValidity("");
                focusGrid();
            }
        });
        kit.finish(SHEET_PAGES, SHEET_ICONS, "sheetSettingsPage", focus);
    }
    // "シートの移動またはコピー": before which sheet (or at the end), moved or a copy.
    function askMoveOrCopy(sheet) {
        if (structureLocked()) return;
        if (!editable || busy) return;
        if (entry) commit(null);
        const form = openDialog(T("シートの移動またはコピー", "Move or Copy"), "movedlg");
        form.appendChild(el("div", "lbl", T(`選択したシート「${sheet.name}」を移動します。`, `Move the selected sheet "${sheet.name}".`)));
        form.appendChild(el("div", "lbl", T("挿入先:", "Before sheet:")));
        const list = form.appendChild(el("select"));
        list.size = Math.min(10, data.sheets.length + 1);
        for (const s of data.sheets) list.appendChild(el("option", null, s.visible === "visible" ? s.name : T(`${s.name}（非表示）`, `${s.name} (hidden)`))).value = s.name;
        const end = list.appendChild(el("option", null, T("(末尾へ移動)", "(move to end)")));
        end.value = "";
        // (As Excel: the sheet after it.)
        const at = data.sheets.indexOf(sheet);
        list.selectedIndex = Math.min(at + 1, data.sheets.length);
        const copy = check(form, T("コピーを作成する", "Create a copy"), false);
        const sync = () => (form.querySelector(".lbl").textContent = T(`選択したシート「${sheet.name}」を${copy.checked ? "コピー" : "移動"}します。`, `${copy.checked ? "Copy" : "Move"} the selected sheet "${sheet.name}".`));
        copy.addEventListener("change", sync);
        list.addEventListener("dblclick", () => form.requestSubmit());
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const before = list.value;
            closeDialog();
            if (copy.checked) {
                let n = 2;
                const base = (k) => `${sheet.name.slice(0, 31 - ` (${k})`.length)} (${k})`;
                while (takenName(base(n))) n++;
                const place = before ? { before } : { after: data.sheets[data.sheets.length - 1].name };
                postSheet({ action: "copy", sheet: sheet.name, ...place }, base(n));
            } else {
                if (before === sheet.name || (before === "" && at === data.sheets.length - 1) || (before && data.sheets[at + 1] && data.sheets[at + 1].name === before)) return;
                remember({ sheet: sheet.name });
                postEdit([{ op: "moveSheet", sheet: sheet.name, before }]);
            }
        });
        list.focus();
    }
    // What a protected sheet still allows (the check boxes of "シートの保護"), in Excel's order.
    const PROTECT_ALLOWS = [
        ["selectLockedCells", T("ロックされたセル範囲の選択", "Select locked cells"), true],
        ["selectUnlockedCells", T("ロックされていないセル範囲の選択", "Select unlocked cells"), true],
        ["formatCells", T("セルの書式設定", "Format Cells")],
        ["formatColumns", T("列の書式設定", "Format columns")],
        ["formatRows", T("行の書式設定", "Format rows")],
        ["insertColumns", T("列の挿入", "Insert columns")],
        ["insertRows", T("行の挿入", "Insert rows")],
        ["insertHyperlinks", T("ハイパーリンクの挿入", "Insert Hyperlink")],
        ["deleteColumns", T("列の削除", "Delete columns")],
        ["deleteRows", T("行の削除", "Delete rows")],
        ["sort", T("並べ替え", "Sort")],
        ["autoFilter", T("オートフィルターの使用", "Use AutoFilter")],
        ["pivotTables", T("ピボットテーブルとピボットグラフを使う", "Use PivotTable & PivotChart")],
        ["objects", T("オブジェクトの編集", "Edit objects")],
        ["scenarios", T("シナリオの編集", "Edit scenarios")],
    ];
    // "シートの保護": a password (asked again), and what the sheet still allows.
    function askProtect(sheet) {
        if (!editable || busy) return;
        if (entry) commit(null);
        const form = openDialog(T("シートの保護", "Protect Sheet"), "protectdlg");
        const on = check(form, T("シートとロックされたセルの内容を保護する", "Protect worksheet and contents of locked cells"), true);
        const password = field(form, T("シートの保護を解除するためのパスワード", "Password to unprotect sheet"), "password");
        password.autocomplete = "new-password";
        form.appendChild(el("div", "lbl", T("このシートのすべてのユーザーに以下を許可します。", "Allow all users of this worksheet to:")));
        const box = form.appendChild(el("div", "allows"));
        const boxes = PROTECT_ALLOWS.map(([key, label, checked]) => [key, check(box, label, !!checked)]);
        const ok = dialogButtons(form).querySelector(".ok");
        on.addEventListener("change", () => (ok.disabled = !on.checked));
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const allow = boxes.filter(([, b]) => b.checked).map(([key]) => key);
            const op = { op: "protect", sheet: sheet.name, on: true, password: password.value, allow };
            if (!password.value) {
                closeDialog();
                postEdit([op]);
                return;
            }
            // "パスワードの確認".
            const again = openDialog(T("パスワードの確認", "Confirm Password"), "protectdlg");
            const input = field(again, T("続行するにはもう一度パスワードを入力してください。", "Reenter password to proceed."), "password");
            again.appendChild(el("div", "note", T("注意: 忘れてしまったパスワードは回復できません。パスワードとそれに対応するブック名とシート名を一覧にして、安全な場所に保管することをお勧めします (パスワードについては大文字と小文字が区別されることに注意してください)。", "Caution: If you lose or forget the password, it cannot be recovered. It is advisable to keep a list of passwords and their corresponding workbook and sheet names in a safe place. (Remember that passwords are case-sensitive.)")));
            dialogButtons(again);
            again.addEventListener("submit", (e2) => {
                e2.preventDefault();
                closeDialog();
                if (input.value !== password.value) {
                    showError(T("確認のパスワードが一致しません。", "Confirmation password is not identical."));
                    return;
                }
                postEdit([op]);
            });
            input.focus();
        });
        password.focus();
    }
    // "シート保護の解除": with its password, when it has one.
    function askUnprotect(sheet) {
        if (!editable || busy) return;
        if (entry) commit(null);
        const op = { op: "protect", sheet: sheet.name, on: false, password: "" };
        if (!sheet.protection.password) {
            postEdit([op]);
            return;
        }
        const form = openDialog(T("シート保護の解除", "Unprotect Sheet"), "protectdlg");
        const input = field(form, T("パスワード", "Password"), "password");
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            postEdit([{ ...op, password: input.value }]);
        });
        input.focus();
    }
    // The cell at (r, c) of the sheet shown is locked (as every cell is, until セルのロック is
    // taken off it).
    const lockedAt = (r, c) => !/--unlocked:1/.test(cssOf(view.sheet, r, c, view.cells.get(r * KEY + c)));
    const cellLocked = () => !!(view && sel && lockedAt(sel.ar, sel.ac));
    // "セルのロック": the selection locked, or no longer (as the active cell is now).
    function toggleLock() {
        if (!sel || !view) return;
        if (view.sheet.protection) {
            showError(PROTECTED);
            return;
        }
        format({ locked: !cellLocked() });
    }
    // "ロックされたセルを表示": the locked cells shaded, or not (kept with the page's state).
    let showLocked = !!saved.showLocked;
    if (showLocked) $("grid").classList.add("showlocked");
    function showLockedCells(on) {
        showLocked = on;
        remember({ showLocked: on });
        $("grid").classList.toggle("showlocked", on);
    }
    // A protected sheet: what an edit would change that it does not allow (Excel's message).
    const PROTECTED = T("変更しようとしているセルやグラフは保護されているシート上にあります。変更するには、シートの保護を解除してください。パスワードの入力が必要な場合もあります。", "The cell or chart you're trying to change is on a protected sheet. To make a change, unprotect the sheet. You might be requested to enter a password.");
    // Every cell of the range `text` (as the edits write it; `size` rows by columns from its
    // start when given) is unlocked.
    function unlockedRange(text, size) {
        const sheet = view.sheet;
        const a = parseRef(text, sheet);
        if (!a) return false;
        let { r1, c1, r2, c2 } = a;
        if (size) {
            r2 = Math.max(r2, r1 + size[0] - 1);
            c2 = Math.max(c2, c1 + size[1] - 1);
        }
        // (Past the cells: their rows' and columns' formats; one beyond stands for the rest.)
        r2 = Math.min(r2, (sheet.rows || 0) + 1);
        c2 = Math.min(c2, (sheet.cols || 0) + 1);
        if ((r2 - r1 + 1) * (c2 - c1 + 1) > 500000) return false;
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (lockedAt(r, c)) return false;
        return true;
    }
    // The edits `ops` are refused on the protected sheet shown: what they change is locked, or
    // the protection does not allow it.
    function refusedByProtection(ops) {
        if (!view || !view.sheet.protection) return false;
        const sheet = view.sheet;
        const allow = sheet.protection.allow || {};
        const sizeOf = (text) => {
            const a = text && parseRef(text, sheet);
            return a ? [a.r2 - a.r1 + 1, a.c2 - a.c1 + 1] : null;
        };
        const columns = (text) => /^\$?[A-Za-z]/.test(String(text || ""));
        return ops.some((o) => {
            if (o.sheet && o.sheet !== sheet.name) return false;
            switch (o.op) {
                case "protect":
                case "protectWorkbook":
                case "sheetVisible":
                case "moveSheet":
                case "tabColor":
                case "name":
                case "view":
                case "printArea":
                case "pageSetup":
                case "pageBreak":
                    return false;
                // (Excel offers neither on a protected sheet.)
                case "group":
                case "ungroup":
                case "outline":
                    return true;
                case "showAll":
                    return !allow.autoFilter;
                case "set":
                case "clear":
                    return !unlockedRange(o.range);
                // (What it writes beside its cells is not checked: Excel does not offer it at all.)
                case "textToColumns":
                    return true;
                case "values":
                    return !unlockedRange(o.at, [o.rows.length, Math.max(1, ...o.rows.map((row) => row.length))]);
                case "copy":
                case "pasteSpecial":
                case "autofill":
                    return !unlockedRange(o.to, o.op === "autofill" ? null : sizeOf(o.from));
                case "move":
                    return !unlockedRange(o.from) || !unlockedRange(o.to, sizeOf(o.from));
                case "fill":
                    return !unlockedRange(o.range);
                case "link":
                    return !allow.insertHyperlinks || !unlockedRange(o.range);
                // (Comments are objects of the sheet, as notes are.)
                case "comment":
                    return !allow.objects;
                case "format":
                case "clearFormats":
                case "merge":
                case "unmerge":
                case "conditional":
                case "conditionalRules":
                    return !allow.formatCells;
                case "validate":
                    return false;
                case "size":
                case "hide":
                    return !(columns(o.range) ? allow.formatColumns : allow.formatRows);
                case "fit":
                    return !allow.formatRows;
                case "standardWidth":
                    return !allow.formatColumns;
                case "filterBy":
                    return !allow.autoFilter;
                case "sort":
                    return !allow.sort || !unlockedRange(o.range);
                // An object: as its ロック and テキストをロックする say, unless the sheet lets
                // objects be edited.
                case "object": {
                    if (allow.objects) return false;
                    const obj = (sheet.objects || []).find((x) => (o.name ? x.name === o.name : x.shapeId === o.shape));
                    const props = (obj && obj.props) || {};
                    if (props.locked === false) return false;
                    const keys = Object.keys(o).filter((k) => !["op", "sheet", "name", "shape"].includes(k));
                    return !(props.lockText === false && keys.length && keys.every((k) => k === "text"));
                }
                case "shape":
                case "picture":
                case "control":
                case "activeX":
                    return !allow.objects;
                default:
                    return true;
            }
        });
    }
    // The columns (rows) of the selection as wide (tall) as their contents, each on its own.
    function autofitSel(cols) {
        if (!sel || !view || !oneArea()) return;
        const v = view;
        const indexes = cols ? v.cols.filter((c) => c >= sel.c1 && c <= sel.c2) : v.rowNumbers().filter((r) => r >= sel.r1 && r <= sel.r2);
        const ops = indexes.map((i) => ({ op: "size", sheet: v.sheet.name, range: cols ? `${colName(i)}:${colName(i)}` : `${i + 1}:${i + 1}`, px: Math.round(fitPx(cols, i)) }));
        if (ops.length) postEdit(ops);
    }
    // Every column of the filter shown again (Excel's データ > クリア).
    function clearFilters() {
        if (!view) return;
        if (view.sheet.advancedFilter) {
            postEdit([{ op: "showAll", sheet: view.sheet.name }]);
            return;
        }
        if (!view.sheet.filter || !view.filter) return;
        const sheet = view.sheet;
        const c1 = view.filter[0][1];
        const ops = Object.keys(sheet.filterColumns || {}).map((k) => ({ op: "filterBy", sheet: sheet.name, column: colName(c1 + +k), clear: true }));
        if (ops.length) postEdit(ops);
    }
    // The zoom that shows the cells selected in the window (Excel's 選択範囲に合わせて拡大/縮小).
    function zoomToSelection() {
        if (!sel || !view || sel.kind !== "cells") return;
        const b = boxOf(sel.r1, sel.c1, sel.r2, sel.c2);
        if (!b || !b.w || !b.h) return;
        const g = $("grid");
        const head = rowTop(view, 0);
        const left = columnLeft(view, 0);
        setZoom(Math.min(((g.clientWidth - left * Z()) / b.w) * 100, ((g.clientHeight - head * Z()) / b.h) * 100, 400), false);
        reveal(sel.r1, sel.c1);
    }
    // "ズーム", as Excel's: the magnifications it offers, the selection's, or any from 10% to
    // 400% by 1%.
    function askZoom() {
        if (!view) return;
        const now = Math.round(Z() * 100);
        const form = openDialog(T("ズーム", "Zoom"), "zoomdlg");
        form.noValidate = true;
        form.appendChild(el("div", "sub", T("倍率", "Magnification")));
        const pick = (text, checked) => {
            const line = form.appendChild(el("label", "radio"));
            const radio = line.appendChild(el("input"));
            radio.type = "radio";
            radio.name = "zoom";
            radio.checked = checked;
            line.appendChild(document.createTextNode(text));
            return [line, radio];
        };
        const PRESETS = [200, 100, 75, 50, 25];
        const presets = PRESETS.map((pct) => [pct, pick(`${pct}%`, pct === now)[1]]);
        const [fitLine, fit] = pick(T("選択範囲をズーム", "Fit selection"), false);
        fit.disabled = !sel || sel.kind !== "cells";
        fitLine.classList.toggle("off", fit.disabled);
        const [customLine, custom] = pick(T("指定:", "Custom:"), !PRESETS.includes(now));
        customLine.classList.add("custom");
        const input = customLine.appendChild(el("input"));
        input.type = "number";
        input.min = "10";
        input.max = "400";
        input.step = "1";
        input.value = String(now);
        customLine.appendChild(document.createTextNode("%"));
        // (Typing in the box chooses it.)
        input.addEventListener("focus", () => (custom.checked = true));
        input.addEventListener("input", () => {
            custom.checked = true;
            input.setCustomValidity("");
        });
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            if (custom.checked) {
                const pct = Number(input.value);
                if (!Number.isInteger(pct) || pct < 10 || pct > 400) {
                    input.setCustomValidity(T("10 から 400 までの整数を入力してください。", "Enter a whole number from 10 to 400."));
                    input.reportValidity();
                    return;
                }
                closeDialog();
                setZoom(pct);
                return;
            }
            closeDialog();
            if (fit.checked) return zoomToSelection();
            const hit = presets.find(([, r]) => r.checked);
            if (hit) setZoom(hit[0]);
        });
        if (custom.checked) {
            input.focus();
            input.select();
        } else {
            const on = presets.find(([, r]) => r.checked);
            if (on) on[1].focus();
        }
    }

