
    // ---- the workbook's own ribbon (RAS on web): the tabs of its ribbon XML (`customUI`), after
    // Excel's, and its groups added to Excel's tabs (`idMso`). Its callbacks are the program's:
    // what a control shows (`getLabel`, `getEnabled`, `getPressed`…) is asked of the host
    // (`{ type: "ribbon", onLoad, calls }`), which answers `{ type: "ribbonState", values }` (null:
    // to be asked again, after the program's `Invalidate`); what a click does is posted
    // (`{ type: "ribbon", action, state }`, `state` what the click changed of the control, which
    // the host keeps for the page drawn again: `ribbonLocal`; null takes it back). Without the program (the macros not enabled), the controls
    // show what the XML says and a click tells that the macros are not enabled.
    if (data.excel && data.customUI && vscode && $("ribbon").api) customRibbon($("ribbon").api, data.customUI);

    function customRibbon(api, xml) {
        const doc = new DOMParser().parseFromString(xml, "application/xml");
        if (doc.querySelector("parsererror")) return;
        const kids = (node, ...names) => [...node.children].filter((c) => !names.length || names.includes(c.localName));
        const root = doc.documentElement;
        const ribbonXml = kids(root, "ribbon")[0];
        if (!ribbonXml) return;
        const tabsXml = kids(ribbonXml, "tabs")[0];
        // Excel's tabs, by the `idMso` the XML names them with.
        const MSO_TABS = { TabHome: "home", TabInsert: "insert", TabPageLayoutExcel: "layout", TabFormulas: "formulas", TabData: "data", TabReview: "review", TabView: "view" };
        const GETS = ["getLabel", "getEnabled", "getVisible", "getPressed", "getScreentip", "getSupertip", "getText", "getSelectedItemIndex", "getSelectedItemID", "getShowLabel"];
        // Each control of the XML: { node, kind, update(attr, value), state }.
        const controls = [];
        let values = null;
        // What the user changed of the controls (a toggle pressed, an item chosen, text typed), by the keys of `values`.
        let local = {};
        let asking = false;
        let live = false;
        const attr = (node, name) => node.getAttribute(name);
        const on = (node, name, dflt) => {
            const v = attr(node, name);
            return v === null ? dflt : v === "true" || v === "1";
        };
        const idOf = (node) => attr(node, "id") || attr(node, "idQ") || attr(node, "idMso") || "";
        const labelOf = (node) => attr(node, "label") || "";
        const tipOf = (node) => [attr(node, "screentip"), attr(node, "supertip")].filter(Boolean).join("\n");
        // A control whose look the program's callbacks give.
        const add = (node, kind, update, extra) => {
            const c = { node, kind, update, state: { label: labelOf(node), enabled: on(node, "enabled", true), visible: on(node, "visible", true), pressed: false, ...(extra || {}) } };
            controls.push(c);
            return c;
        };
        const notLive = () => showError(T("このブックのマクロが有効になっていないため、リボンのボタンは動きません。", "The buttons of the ribbon do not work: the macros of this workbook are not enabled."));
        const keyOf = (c, name) => `${controls.indexOf(c)}:${name}`;
        // What a control was used for: its `onAction` (`onChange` of a box) with `args`; `state`:
        // what it changed of the control (`getPressed`, `getSelectedItemID`, `getText`).
        const act = (c, args, name, state) => {
            const callback = attr(c.node, name || "onAction");
            const changed = {};
            if (state) for (const [k, v] of Object.entries(state)) changed[keyOf(c, k)] = v;
            Object.assign(local, changed);
            closeMenu();
            api.closeOpen();
            if (!callback) {
                if (live && state) vscode.postMessage({ type: "ribbon", state: changed });
                return focusGrid();
            }
            if (!live) return notLive();
            if (busy) return;
            vscode.postMessage({ type: "ribbon", action: { callback, id: idOf(c.node), tag: attr(c.node, "tag") || "", args }, state: changed });
            focusGrid();
        };
        const ICON = '<rect x="2" y="2" width="12" height="12" rx="2"/><path d="m6.5 5 4 3-4 3z"/>';
        const glyph = (large) => {
            const span = el("span", "ico");
            const s = large ? 30 : 16;
            span.innerHTML = `<svg viewBox="0 0 16 16" width="${s}" height="${s}" fill="none" stroke="currentColor" stroke-width="${large ? 1 : 1.2}" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICON}</svg>`;
            return span;
        };
        // The look common to the controls: shown or hidden, on or off, the tip.
        const common = (c, box, input) => (name, v) => {
            if (name === "getVisible") box.hidden = !(c.state.visible = !!v);
            else if (name === "getEnabled") (input || box).disabled = !(c.state.enabled = !!v);
            else if (name === "getScreentip" || name === "getSupertip") box.title = String(v ?? "");
            else return false;
            return true;
        };
        const initial = (c, box, input) => {
            box.hidden = !c.state.visible;
            if (input || box.tagName === "BUTTON") (input || box).disabled = !c.state.enabled;
            const tip = tipOf(c.node);
            if (tip) box.title = tip;
        };
        // The items of a menu (Excel's `menu`, a split button's, a gallery's), as `showMenu` takes them.
        const menuItems = (node) => {
            const items = [];
            for (const n of kids(node)) {
                const c = n.$control;
                if (n.localName === "menuSeparator") items.push(null);
                else if (n.localName === "menu" || n.localName === "splitButton") items.push(...menuItems(n));
                else if (c && c.state.visible && c.state.enabled !== false) {
                    const mark = n.localName === "toggleButton" || n.localName === "checkBox" ? (c.state.pressed ? "✓ " : "　") : "";
                    items.push([mark + (c.state.label || idOf(n)), () => c.click(), ""]);
                }
            }
            return items;
        };
        // The controls of a menu: those with no box of their own, clicked from the menu.
        const menuControls = (node) => {
            for (const n of kids(node)) {
                if (n.localName === "menu" || n.localName === "splitButton") menuControls(n);
                else if (n.localName === "button" || n.localName === "toggleButton" || n.localName === "checkBox") {
                    const c = add(n, n.localName, (name, v) => {
                        if (name === "getLabel") c.state.label = String(v ?? "");
                        else if (name === "getPressed") c.state.pressed = !!v;
                        else if (name === "getVisible") c.state.visible = !!v;
                        else if (name === "getEnabled") c.state.enabled = !!v;
                    });
                    c.click = () => {
                        if (n.localName === "button") return act(c, []);
                        c.state.pressed = !c.state.pressed;
                        act(c, [c.state.pressed], null, { getPressed: c.state.pressed });
                    };
                    n.$control = c;
                }
            }
        };
        // A group's contents: large controls on their own, the others in columns of three.
        const fill = (content, node, group) => {
            let column = null;
            const small = () => {
                if (!column || column.children.length >= 3) column = content.appendChild(el("div", "rstack"));
                return column;
            };
            for (const n of kids(node)) {
                const kind = n.localName;
                const large = attr(n, "size") === "large";
                if (kind === "separator") {
                    content.appendChild(el("div", "rsep"));
                    column = null;
                } else if (kind === "box" || kind === "buttonGroup") {
                    const row = small().appendChild(el("div", "rrow"));
                    fill(row, n, group);
                } else if (kind === "button" || kind === "toggleButton" || kind === "menu" || kind === "dynamicMenu" || kind === "splitButton" || kind === "gallery") {
                    const where = large ? content : node.localName === "box" || node.localName === "buttonGroup" ? content : small();
                    if (large) column = null;
                    const main = kind === "splitButton" ? kids(n, "button", "toggleButton")[0] : n;
                    if (!main) continue;
                    const wrap = kind === "splitButton" ? where.appendChild(el("div", `rsplit${large ? " large" : ""}`)) : where;
                    const b = wrap.appendChild(el("button", `rbtn${large ? " large" : ""}`));
                    b.type = "button";
                    b.appendChild(glyph(large));
                    const lbl = b.appendChild(el("span", "lbl", labelOf(main)));
                    if (!on(main, "showLabel", true) && !large) lbl.hidden = true;
                    const hasMenu = kind === "menu" || kind === "dynamicMenu" || kind === "gallery";
                    if (hasMenu) (large ? lbl : b).appendChild(el("span", "caret chev"));
                    const c = add(main, main.localName, (name, v) => {
                        if (common(c, wrap === where ? b : wrap, b)(name, v)) return;
                        if (name === "getLabel") lbl.textContent = c.state.label = String(v ?? "");
                        else if (name === "getShowLabel" && !large) lbl.hidden = !v;
                        else if (name === "getPressed") {
                            c.state.pressed = !!v;
                            b.classList.toggle("on", c.state.pressed);
                            b.setAttribute("aria-pressed", String(c.state.pressed));
                        }
                    });
                    initial(c, wrap === where ? b : wrap, b);
                    if (main.localName === "toggleButton") b.setAttribute("aria-pressed", "false");
                    const openMenu = (anchor) => {
                        const r = anchor.getBoundingClientRect();
                        const items = kind === "gallery" ? galleryItems(c) : menuItems(n);
                        if (kind === "dynamicMenu" || !items.length) return;
                        showMenu(r.left, r.bottom + 1, items);
                    };
                    if (kind === "gallery") {
                        n.$control = c;
                        c.items = kids(n, "item").map((item) => ({ id: idOf(item), label: labelOf(item) }));
                    }
                    if (hasMenu) {
                        if (kind !== "gallery") menuControls(n);
                        b.addEventListener("click", () => openMenu(b));
                    } else {
                        c.click = () => {
                            if (main.localName === "button") return act(c, []);
                            c.update("getPressed", !c.state.pressed);
                            act(c, [c.state.pressed], null, { getPressed: c.state.pressed });
                        };
                        b.addEventListener("click", () => c.click());
                    }
                    if (kind === "splitButton") {
                        const more = wrap.appendChild(el("button", "rbtn more"));
                        more.type = "button";
                        more.appendChild(el("span", "chev"));
                        const menu = kids(n, "menu")[0];
                        if (menu) {
                            menuControls(menu);
                            more.addEventListener("click", () => {
                                const r = wrap.getBoundingClientRect();
                                const items = menuItems(menu);
                                if (items.length) showMenu(r.left, r.bottom + 1, items);
                            });
                        } else more.disabled = true;
                    }
                } else if (kind === "checkBox") {
                    const line = small().appendChild(el("label", "rcheck"));
                    const box = line.appendChild(el("input"));
                    box.type = "checkbox";
                    const text = line.appendChild(el("span", null, labelOf(n)));
                    const c = add(n, kind, (name, v) => {
                        if (common(c, line, box)(name, v)) return;
                        if (name === "getLabel") text.textContent = c.state.label = String(v ?? "");
                        else if (name === "getPressed") box.checked = c.state.pressed = !!v;
                    });
                    initial(c, line, box);
                    box.addEventListener("change", () => {
                        c.state.pressed = box.checked;
                        act(c, [box.checked], null, { getPressed: box.checked });
                    });
                } else if (kind === "labelControl") {
                    const text = small().appendChild(el("span", "rtext", labelOf(n)));
                    const c = add(n, kind, (name, v) => {
                        if (common(c, text)(name, v)) return;
                        if (name === "getLabel") text.textContent = c.state.label = String(v ?? "");
                    });
                    initial(c, text);
                } else if (kind === "editBox" || kind === "comboBox" || kind === "dropDown") {
                    const row = small().appendChild(el("label", "rrow rfield"));
                    const text = row.appendChild(el("span", "rtext", labelOf(n)));
                    if (!labelOf(n) && !attr(n, "getLabel")) text.hidden = true;
                    const drop = kind === "dropDown";
                    const input = row.appendChild(el(drop ? "select" : "input", "rfit"));
                    if (attr(n, "sizeString")) input.style.width = `${Math.max(48, attr(n, "sizeString").length * 8 + 24)}px`;
                    const c = add(n, kind, (name, v) => {
                        if (common(c, row, input)(name, v)) return;
                        if (name === "getLabel") {
                            text.textContent = c.state.label = String(v ?? "");
                            text.hidden = !text.textContent;
                        } else if (name === "getText" && !drop) input.value = String(v ?? "");
                        else if (name === "getSelectedItemIndex" && drop) input.selectedIndex = Number(v);
                        else if (name === "getSelectedItemID" && drop) input.value = String(v ?? "");
                        else if (name === "items") listItems(v);
                    });
                    initial(c, row, input);
                    c.items = kids(n, "item").map((item) => ({ id: idOf(item), label: labelOf(item) }));
                    let list = null;
                    const listItems = (v) => {
                        if (v && typeof v === "object") c.items = Array.from({ length: v.count || 0 }, (_, i) => ({ id: (v.ids && v.ids[i]) ?? `item${i}`, label: String((v.labels && v.labels[i]) ?? "") }));
                        if (drop) {
                            const was = input.value;
                            input.textContent = "";
                            for (const item of c.items) input.appendChild(el("option", null, item.label)).value = item.id;
                            if (c.items.some((x) => x.id === was)) input.value = was;
                        } else if (kind === "comboBox") {
                            if (!list) {
                                list = row.appendChild(el("datalist"));
                                list.id = `rascombo${controls.indexOf(c)}`;
                                input.setAttribute("list", list.id);
                            }
                            list.textContent = "";
                            for (const item of c.items) list.appendChild(el("option")).value = item.label;
                        }
                    };
                    listItems(null);
                    if (drop) {
                        input.addEventListener("change", () => act(c, [input.value, input.selectedIndex], null, { getSelectedItemID: input.value }));
                    } else {
                        // (Taken when Enter is pressed or the box is left, as Excel's.)
                        let last = input.value;
                        const changed = () => {
                            if (input.value === last) return;
                            last = input.value;
                            act(c, [input.value], "onChange", { getText: input.value });
                        };
                        input.addEventListener("keydown", (e) => {
                            e.stopPropagation();
                            if (e.key === "Enter") changed();
                        });
                        input.addEventListener("change", changed);
                    }
                } else if (kind === "dialogBoxLauncher") {
                    const b = kids(n, "button")[0];
                    if (!b) continue;
                    const label = group.querySelector(".rlabel");
                    const launch = label.appendChild(el("button", "launch"));
                    launch.type = "button";
                    launch.innerHTML = '<svg viewBox="0 0 8 8" width="8" height="8" fill="none" stroke="currentColor" stroke-width="1" aria-hidden="true"><path d="M.5 3.5V.5h3M7.5 3.5v4h-4M3 3l4.2 4.2M7.5 5v2.5H5"/></svg>';
                    const c = add(b, "button", (name, v) => common(c, launch)(name, v));
                    initial(c, launch);
                    if (!launch.title) launch.title = labelOf(b);
                    launch.addEventListener("click", () => act(c, []));
                }
            }
        };
        // A gallery's items, to choose one of (its `onAction` is told the item's id and index).
        const galleryItems = (c) => c.items.map((item, i) => [item.label || item.id, () => act(c, [item.id, i]), ""]);
        const addGroup = (panel, node) => {
            const g = panel.appendChild(el("div", "rgroup"));
            const content = g.appendChild(el("div", "rcontent"));
            const label = g.appendChild(el("div", "rlabel", labelOf(node)));
            const c = add(node, "group", (name, v) => {
                if (name === "getLabel") label.textContent = String(v ?? "");
                else if (name === "getVisible") g.hidden = !v;
            });
            g.hidden = !c.state.visible;
            fill(content, node, g);
        };
        // `startFromScratch`: only the workbook's own tabs (Excel's hidden).
        if (on(ribbonXml, "startFromScratch", false)) for (const p of Object.values(api.panels)) p.tab.hidden = true;
        const tabKeys = new Map();
        for (const t of tabsXml ? kids(tabsXml, "tab") : []) {
            const mso = attr(t, "idMso");
            let key;
            let panel;
            if (mso) {
                key = MSO_TABS[mso];
                const p = key && api.panels[key];
                if (!p) continue;
                panel = p.panel;
                if (!on(t, "visible", true)) p.tab.hidden = true;
                tabKeys.set(`mso:${mso}`, key);
            } else {
                key = `custom:${idOf(t)}`;
                panel = api.tab(key, labelOf(t));
                const tabButton = api.panels[key].tab;
                const c = add(t, "tab", (name, v) => {
                    if (name === "getLabel") tabButton.textContent = String(v ?? "");
                    else if (name === "getVisible") tabButton.hidden = !v;
                });
                tabButton.hidden = !c.state.visible;
                tabKeys.set(idOf(t), key);
            }
            for (const g of kids(t, "group")) addGroup(panel, g);
        }
        // (The switch of the mode stays at the right end.)
        if (tools.modeSwitch) api.tabs.appendChild(tools.modeSwitch);
        const showTab = (id) => {
            const key = tabKeys.get(id) || (id.startsWith("mso:") ? MSO_TABS[id.slice(4)] : null);
            if (key && api.panels[key] && !api.panels[key].tab.hidden) api.show(key);
        };
        if (saved.ribbonTab && api.panels[saved.ribbonTab] && !api.panels[saved.ribbonTab].tab.hidden) api.show(saved.ribbonTab, true);
        else if (api.panels[api.shown()] && api.panels[api.shown()].tab.hidden) {
            const first = Object.keys(api.panels).find((k) => !api.panels[k].tab.hidden);
            if (first) api.show(first, true);
        }

        // The callbacks that give what the controls show, by the key of their answer.
        const calls = [];
        controls.forEach((c, i) => {
            const id = idOf(c.node);
            const tag = attr(c.node, "tag") || "";
            for (const name of GETS) {
                const callback = attr(c.node, name);
                if (callback) calls.push({ key: `${i}:${name}`, callback, id, tag });
            }
            const count = attr(c.node, "getItemCount");
            if (count) calls.push({ key: `${i}:items`, id, tag, items: { count, label: attr(c.node, "getItemLabel"), itemId: attr(c.node, "getItemID") } });
        });
        // What the callbacks gave, and over it what the user changed since.
        const apply = () => {
            const all = { ...(values || {}), ...local };
            controls.forEach((c, i) => {
                // (The items first: the item selected is one of them.)
                if (`${i}:items` in all) c.update("items", all[`${i}:items`]);
                for (const name of GETS) {
                    const key = `${i}:${name}`;
                    if (key in all && all[key] !== null) c.update(name, all[key]);
                }
            });
        };
        const ask = () => {
            if (!live || asking || values !== null) return;
            if (!calls.length && !attr(root, "onLoad")) return;
            asking = true;
            vscode.postMessage({ type: "ribbon", onLoad: attr(root, "onLoad") || null, calls });
        };
        window.addEventListener("message", (e) => {
            const m = e.data;
            if (!m) return;
            if (m.type === "events") {
                live = !!m.session;
                if (m.ribbon !== undefined) values = m.ribbon;
                if (m.ribbonLocal) local = { ...m.ribbonLocal };
                apply();
                ask();
            } else if (m.type === "ribbonState") {
                const answered = asking && m.values;
                asking = false;
                if (m.values !== undefined) values = m.values;
                // Asked again: what has a callback is what it says now, not what the user changed
                // (a toggle without `getPressed` stays as it was pressed).
                if (answered) {
                    const stale = {};
                    for (const c of calls) if (c.key in local) stale[c.key] = null;
                    for (const k of Object.keys(stale)) delete local[k];
                    if (Object.keys(stale).length) vscode.postMessage({ type: "ribbon", state: stale });
                }
                apply();
                ask();
                if (m.tab) showTab(String(m.tab));
            }
        });
    }
})();
