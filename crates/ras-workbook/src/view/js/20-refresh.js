
    // ---- drawn again in place (RAS on web): the host posts the workbook's data again
    // (`{ type: "data", data }`, as DATA has it; a sheet that did not change only as `{ name,
    // same: true }`) instead of making the page again. The sheet shown is drawn again where it
    // was scrolled to, the others when they are shown; what the page keeps (the ribbon, the
    // panes, the selections, find) stays as it is.
    function refresh(next) {
        const before = new Map(data.sheets.map((s) => [s.name, s]));
        const sheets = [];
        for (const s of next.sheets || []) {
            const old = s && s.same ? before.get(s.name) : null;
            // (A sheet said to be the same that the page does not have: the host is out of step.)
            if (s && s.same && !old) return false;
            sheets.push(old || s);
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
        const target =
            (data.focus && tabbed.find((s) => s.name === data.active)) ||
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
        return true;
    }
    // A sheet the program printed (`PrintOut`, `PrintPreview`; RAS on web): shown, then its
    // print preview, or the browser's print dialog with its pages.
    function printSheet(m) {
        const sheet = data.sheets.find((s) => s.name === m.sheet);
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
        if (!m || m.type !== "data" || !m.data || !Array.isArray(m.data.sheets)) return;
        // (Out of step: the host makes the page again.)
        if (!refresh(m.data)) vscode.postMessage({ type: "redraw" });
    });
})();
