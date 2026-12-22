    // ---- Ctrl+; and Ctrl+:: today's date and the time, as Japanese Excel types them

    function nowText(time) {
        const d = new Date();
        return time ? `${d.getHours()}:${String(d.getMinutes()).padStart(2, "0")}` : `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`;
    }
    function typeNow(time) {
        if (!editable || !sel || sel.kind !== "cells") return;
        beginEntry("enter", nowText(time), "cell");
    }

    // ---- the status bar: what is being done, and the sum, the average and the count of the
    // cells selected (those shown), as Excel's

    function showMode() {
        showCircular();
        $("mode").textContent = !entry ? T("準備完了", "Ready") : entry.point ? T("参照", "Point") : entry.mode === "edit" ? T("編集", "Edit") : T("入力", "Enter");
        // (Run mode: said before it, as a badge.)
        $("mode").classList.toggle("running", runMode);
    }
    // The circular references, as Excel's status bar tells of them: the cell of the first on the
    // sheet shown, or only that there are some (on other sheets). None with iterative calculation.
    function showCircular() {
        const list = (data && data.circular) || [];
        const name = view && view.sheet ? view.sheet.name : null;
        const here = list.find((c) => c[0] === name);
        $("circ").textContent = here ? T(`循環参照: ${here[1]}`, `Circular References: ${here[1]}`) : list.length ? T("循環参照", "Circular References") : "";
    }
    // A number as the status bar shows it: in the number format of the active cell, as Excel
    // 2021 shows it (General in at most 11 characters, without separators).
    function statText(x, code) {
        const shown = code ? formatNumber(x, code, true) : null;
        return shown !== null ? shown : generalFit(x, () => true) || String(x);
    }
    function showStats() {
        const box = $("stats");
        box.textContent = "";
        if (!view || !sel || selected || (single(sel) && !areas.length)) return;
        const s = view.sheet;
        const all = allAreas();
        let count = 0,
            nums = 0,
            sum = 0,
            errors = false;
        for (const c of s.cells) {
            if (!all.some((a) => c.r >= a.r1 && c.r <= a.r2 && c.c >= a.c1 && c.c <= a.c2)) continue;
            if (c.t === undefined || (c.t === "" && !c.f)) continue;
            // Hidden rows and columns (filtered out) are not counted.
            if (!(height(s, c.r) > 0) || !(width(s, c.c) > 0)) continue;
            count++;
            if (c.k === "error") errors = true;
            if (typeof c.x === "number" && (c.k === "number" || c.k === "date")) {
                nums++;
                sum += c.x;
            }
        }
        if (!count) return;
        const active = view.cells.get(sel.ar * KEY + sel.ac);
        const code = active && (active.sn || active.n);
        const add = (label, value) => box.appendChild(el("span", null, `${label}: ${value}`));
        // With an error value among the cells, Excel shows only how many there are.
        const stats = nums && !errors;
        if (stats) add(T("平均", "Average"), statText(sum / nums, code));
        add(T("データの個数", "Count"), String(count));
        if (stats) add(T("合計", "Sum"), statText(sum, code));
    }

    // ---- number formats (the status bar; the cells come already shown): the codes for numbers,
    // percentages, scientific notation, dates and times. null for what is not read here
    // (fractions, conditions, Japanese eras), which is then shown as General.

    const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
    // (`hours`: times without a day as hours on end, as the status bar shows a sum of them.)
    function formatNumber(x, code, hours) {
        if (/^general$/i.test(code)) return null;
        // The system's long date and time, as Japanese Windows has them.
        if (/^\[\$-F800\]/i.test(code)) code = 'yyyy"年"m"月"d"日"';
        else if (/^\[\$-F400\]/i.test(code)) code = "h:mm:ss";
        // The sections, split at `;` outside quotes, escapes and brackets.
        const secs = [];
        let part = "";
        for (let i = 0; i < code.length; i++) {
            const ch = code[i];
            if (ch === '"') {
                const j = code.indexOf('"', i + 1);
                const end = j < 0 ? code.length : j;
                part += code.slice(i, end + 1);
                i = end;
            } else if (ch === "\\" || ch === "_" || ch === "*") {
                part += code.slice(i, i + 2);
                i++;
            } else if (ch === "[") {
                const j = code.indexOf("]", i);
                const end = j < 0 ? code.length : j;
                part += code.slice(i, end + 1);
                i = end;
            } else if (ch === ";") {
                secs.push(part);
                part = "";
            } else part += ch;
        }
        secs.push(part);
        if (secs.some((s) => /\[[<>=]/.test(s))) return null;
        let s = secs[0],
            sign = x < 0 ? "-" : "";
        if (x < 0 && secs.length > 1) {
            s = secs[1];
            sign = "";
        } else if (x === 0 && secs.length > 2) return null; // (Excel shows 0, not the zero's section.)
        const fraction = /^(?:([#0?]+) +)?([#0?]+)\/([#0?]+|[1-9]\d*)$/.exec(s);
        if (fraction) return sign + formatFraction(Math.abs(x), fraction);
        const toks = tokensOf(s);
        if (!toks) return null;
        if (toks.some((t) => t.k === "date" || t.k === "ampm")) {
            // (Not dates before 1900; fractions of a second only as 0s after the seconds.)
            if (x < 0) return null;
            const after = (i) => toks.slice(0, i).reverse().find((t) => t.k !== "ph");
            const second = (i) => toks.slice(0, i).reverse().find((t) => t.k === "date");
            if (toks.some((t, i) => t.k === "ph" && (t.v !== "0" || (after(i) || {}).k !== "dot" || !/^s/.test((second(i) || {}).v || "")))) return null;
            // In the status bar, times (without a day) are shown as hours on end: 32:24:00.
            const day = toks.some((t) => t.k === "date" && (/^[ydage]/.test(t.v) || /^m{3,}$/.test(t.v)));
            const time = toks.some((t) => t.k === "ampm" || (t.k === "date" && /^[hs]/.test(t.v)));
            return formatDate(x, hours && time && !day ? tokensOf("[h]:mm:ss") : toks);
        }
        const out = formatDigits(Math.abs(x), toks);
        return out === null ? null : sign + out;
    }
    // A fraction (`# ?/?`, `# ??/16`): the nearest one with as many digits in the denominator,
    // or with the denominator given; the integer before it when the format has one.
    function formatFraction(x, [, whole, num, den]) {
        let w = whole ? Math.floor(x) : 0;
        const f = x - w;
        let n, d;
        if (/^\d+$/.test(den)) {
            d = Number(den);
            n = Math.round(f * d);
        } else {
            [n, d] = [Math.round(f), 1];
            for (let t = 2, best = Math.abs(f - n); t < 10 ** den.length; t++) {
                const e = Math.abs(f - Math.round(f * t) / t);
                if (e < best - 1e-12) [n, d, best] = [Math.round(f * t), t, e];
            }
        }
        if (whole && n === d) [w, n] = [w + 1, 0];
        const blank = " ".repeat(num.length + den.length + 1);
        if (whole && n === 0) return `${w} ${blank}`;
        return `${whole && w ? `${w} ` : ""}${String(n).padStart(num.length, " ")}/${/^\d+$/.test(den) ? den : String(d).padEnd(den.length, " ")}`;
    }
    // A section's parts: literal text, digit places (0 # ?), the point, commas, %, E+, date parts.
    function tokensOf(s) {
        const toks = [];
        const lit = (v) => toks.push({ k: "lit", v });
        for (let i = 0; i < s.length; ) {
            const ch = s[i];
            const rest = s.slice(i);
            let m;
            if (ch === '"') {
                const j = s.indexOf('"', i + 1);
                const end = j < 0 ? s.length : j;
                lit(s.slice(i + 1, end));
                i = end + 1;
            } else if (ch === "\\") {
                lit(s[i + 1] || "");
                i += 2;
            } else if (ch === "_") {
                lit(" ");
                i += 2;
            } else if (ch === "*") i += 2;
            else if (ch === "[") {
                const j = s.indexOf("]", i);
                const inner = s.slice(i + 1, j < 0 ? s.length : j);
                i = j < 0 ? s.length : j + 1;
                if ((m = /^\$([^-]*)(?:-(.*))?$/.exec(inner))) {
                    // A currency symbol, and a language (`[$-411]`); other calendars and the
                    // system's date formats (`[$-F800]`) are not read here.
                    // `[$-ja-JP-x-gannen]`: the first year of an era is 元.
                    if (m[2] !== undefined && /^ja-jp-x-gannen$/i.test(m[2])) toks.gannen = true;
                    else if (m[2] !== undefined && !/^[0-9a-f]{1,4}$/i.test(m[2])) return null;
                    if (/^f[0-9a-f]00$/i.test(m[2] || "")) return null;
                    if (m[1]) lit(m[1]);
                } else if (/^(h+|m+|s+)$/i.test(inner)) toks.push({ k: "date", v: inner.toLowerCase(), elapsed: true });
                else if (/^dbnum/i.test(inner)) return null;
                // Colors are not shown in the status bar.
            } else if ("0#?".includes(ch)) {
                toks.push({ k: "ph", v: ch });
                i++;
            } else if (ch === ".") {
                toks.push({ k: "dot" });
                i++;
            } else if (ch === ",") {
                toks.push({ k: "comma" });
                i++;
            } else if (ch === "%") {
                toks.push({ k: "pct" });
                i++;
            } else if ((ch === "E" || ch === "e") && (s[i + 1] === "+" || s[i + 1] === "-")) {
                toks.push({ k: "exp", v: ch + s[i + 1] });
                i += 2;
            } else if ((m = /^(am\/pm|a\/p)/i.exec(rest))) {
                toks.push({ k: "ampm", v: m[1] });
                i += m[1].length;
            } else if (/^(general|G\/標準)/i.test(rest)) return null;
            else if ((m = /^(y+|m+|d+|h+|s+|a{3,4}|g+|e+)/i.exec(rest))) {
                // (g: the Japanese era, e: the year in it.)
                toks.push({ k: "date", v: m[1].toLowerCase() });
                i += m[1].length;
            } else if (/[bB]/.test(ch)) return null; // Buddhist years
            else if (ch === "/" && toks.some((t) => t.k === "ph")) return null; // fractions
            else {
                lit(ch === "@" ? "" : ch);
                i++;
            }
        }
        return toks;
    }
    // x (not negative) with d decimals, rounded half up as written in decimals (16.15 → 16.2).
    function decimal(x, d) {
        const [m, e] = Number(x.toPrecision(15)).toExponential().split("e");
        return (Math.round(Number(`${m}e${Number(e) + d}`)) / 10 ** d).toFixed(d);
    }
    function formatDigits(x, toks) {
        x *= 100 ** toks.filter((t) => t.k === "pct").length;
        const expAt = toks.findIndex((t) => t.k === "exp");
        const end = expAt < 0 ? toks.length : expAt;
        const dotAt = toks.findIndex((t, i) => t.k === "dot" && i < end);
        const intEnd = dotAt < 0 ? end : dotAt;
        const ints = [],
            decs = [];
        toks.forEach((t, i) => {
            if (t.k === "ph" && i < intEnd) ints.push(i);
            else if (t.k === "ph" && i > dotAt && dotAt >= 0 && i < end) decs.push(i);
        });
        // Commas right after the last digit place divide by 1000; between digit places they group.
        let scale = 0;
        const last = Math.max(-1, ...ints, ...decs);
        if (last >= 0) for (let i = last + 1; i < end && toks[i].k === "comma"; i++) scale++;
        const group = ints.length > 1 && toks.some((t, i) => t.k === "comma" && i > ints[0] && i < ints[ints.length - 1]);
        // Text between the integer's digit places (000-0000) is not read here.
        if (ints.length && toks.some((t, i) => t.k === "lit" && t.v && i > ints[0] && i < ints[ints.length - 1])) return null;
        x /= 1000 ** scale;
        let exp = "";
        if (expAt >= 0) {
            if (ints.length > 1) return null;
            const digits = toks.slice(expAt + 1).filter((t) => t.k === "ph");
            let n = x === 0 ? 0 : Math.floor(Math.log10(Number(x.toPrecision(15))));
            if (Number(decimal(x / 10 ** n, decs.length)) >= 10) n++;
            x /= 10 ** n;
            exp = toks[expAt].v[0] + (n < 0 ? "-" : toks[expAt].v[1] === "+" ? "+" : "") + String(Math.abs(n)).padStart(digits.filter((t) => t.v === "0").length, "0");
        }
        let [ip, fp = ""] = decimal(x, decs.length).split(".");
        // Decimal places # and ? show no trailing zeros (? as spaces).
        const frac = fp.split("");
        for (let i = decs.length - 1; i >= 0 && frac[i] === "0" && toks[decs[i]].v !== "0"; i--) frac[i] = toks[decs[i]].v === "?" ? " " : "";
        if (ip === "0") ip = "";
        ip = ip.padStart(ints.filter((i) => toks[i].v === "0").length, "0");
        if (group) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
        let out = "";
        toks.forEach((t, i) => {
            if (t.k === "lit") out += t.v;
            else if (t.k === "pct") out += "%";
            // (Without integer places, the integer goes before the point: `.00`.)
            else if (t.k === "dot" && i === dotAt) out += (ints.length ? "" : ip) + ".";
            else if (t.k === "exp") out += exp;
            else if (t.k === "ph" && i === ints[0]) out += ip;
            else if (t.k === "ph" && i === decs[0]) out += frac.join("");
        });
        return out;
    }
    // The Japanese eras: the first day, the letter (g) and the name (ggg).
    const ERAS = [
        [Date.UTC(1868, 8, 8), "M", "明治"],
        [Date.UTC(1912, 6, 30), "T", "大正"],
        [Date.UTC(1926, 11, 25), "S", "昭和"],
        [Date.UTC(1989, 0, 8), "H", "平成"],
        [Date.UTC(2019, 4, 1), "R", "令和"],
    ];
    // The era of a date, and the year in it (dates before Meiji count as Meiji).
    function eraOf(d) {
        const [start, letter, name] = [...ERAS].reverse().find(([t]) => d.getTime() >= t) || ERAS[0];
        return { letter, name, year: d.getUTCFullYear() - new Date(start).getUTCFullYear() + 1 };
    }
    function formatDate(x, toks) {
        // The 0s after the seconds: their tenths, hundredths and thousandths.
        const places = Math.min(3, toks.filter((t) => t.k === "ph").length);
        let days = Math.floor(x);
        let parts = Math.round((x - days) * 86400 * 10 ** places);
        if (parts >= 86400 * 10 ** places) {
            days++;
            parts -= 86400 * 10 ** places;
        }
        const secs = Math.floor(parts / 10 ** places);
        const frac = String(parts % 10 ** places).padStart(places, "0");
        let firstPh = true;
        const d = new Date(Date.UTC(1899, 11, 30) + days * 864e5);
        const ampm = toks.some((t) => t.k === "ampm");
        const h = Math.floor(secs / 3600),
            mi = Math.floor(secs / 60) % 60,
            sec = secs % 60;
        const two = (n, w) => String(n).padStart(w, "0");
        let out = "";
        toks.forEach((t, i) => {
            if (t.k === "lit") out += t.v;
            else if (t.k === "ampm") out += t.v.toLowerCase().startsWith("am") ? (h < 12 ? "AM" : "PM") : h < 12 ? "A" : "P";
            else if (t.k === "dot") out += ".";
            else if (t.k === "ph") {
                if (firstPh) out += frac;
                firstPh = false;
            } else if (t.k === "date") {
                const v = t.v;
                // m and mm are minutes after hours or before seconds.
                const prev = toks.slice(0, i).reverse().find((x) => x.k === "date") || {};
                const next = toks.slice(i + 1).find((x) => x.k === "date") || {};
                const minutes = v[0] === "m" && v.length <= 2 && (/^h/.test(prev.v || "") || /^s/.test(next.v || ""));
                if (t.elapsed) {
                    const total = v[0] === "h" ? Math.floor(x * 24) : v[0] === "m" ? Math.floor(x * 1440) : Math.round(x * 86400);
                    out += two(total, v.length);
                } else if (v[0] === "y") out += v.length > 2 ? String(d.getUTCFullYear()) : two(d.getUTCFullYear() % 100, 2);
                else if (minutes) out += two(mi, v.length);
                else if (v[0] === "m") {
                    const m = d.getUTCMonth();
                    out += v.length === 1 ? String(m + 1) : v.length === 2 ? two(m + 1, 2) : v.length === 3 ? MONTHS[m].slice(0, 3) : v.length === 5 ? MONTHS[m][0] : MONTHS[m];
                } else if (v[0] === "d") {
                    const w = d.getUTCDay();
                    out += v.length <= 2 ? two(d.getUTCDate(), v.length) : v.length === 3 ? DAYS[w].slice(0, 3) : DAYS[w];
                } else if (v[0] === "a") out += "日月火水木金土"[d.getUTCDay()] + (v.length === 4 ? "曜日" : "");
                else if (v[0] === "g" || v[0] === "e") {
                    const era = eraOf(d);
                    if (v[0] === "g") out += v.length === 1 ? era.letter : v.length === 2 ? era.name[0] : era.name;
                    else out += toks.gannen && era.year === 1 ? "元" : two(era.year, Math.min(v.length, 2));
                }
                else if (v[0] === "h") out += two(ampm ? h % 12 || 12 : h, Math.min(v.length, 2));
                else if (v[0] === "s") out += two(sec, Math.min(v.length, 2));
            }
        });
        return out;
    }

    // ---- notes (comments): a mark at the corner of the cell, the note while the mouse is on it

    const notebox = el("div", "notebox");
    notebox.hidden = true;
    document.body.appendChild(notebox);
    // When a comment was written, in the time of the computer (the file keeps it in UTC).
    const threadDate = (text) => {
        const d = new Date(`${text}Z`);
        return Number.isNaN(d.getTime()) ? "" : `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()} ${d.getHours()}:${String(d.getMinutes()).padStart(2, "0")}`;
    };
    // A comment or a reply: who, when, what.
    function threadEntry(into, e) {
        const box = into.appendChild(el("div", "tentry"));
        const head = box.appendChild(el("div", "thead"));
        head.appendChild(el("b", null, e.author || T("(作成者なし)", "(no author)")));
        head.appendChild(el("span", "tdate", threadDate(e.date)));
        mentionText(box.appendChild(el("div", "ttext")), e.text, e.mentions);
        return box;
    }
    $("grid").addEventListener("mouseover", (e) => {
        const td = e.target.closest && e.target.closest("td");
        // (Not the thread of the card beside the active cell, nor of the pane of the comments.)
        const shown = td && td.thread && ((!commentCard.hidden && td === tdAt(sel.ar, sel.ac)) || paneMode() === "comments");
        if (!td || !(td.note || td.thread) || shown || drag || filling || resizing) {
            if (!(e.target.closest && e.target.closest(".notebox"))) notebox.hidden = true;
            return;
        }
        notebox.textContent = "";
        notebox.classList.toggle("thread", !!td.thread);
        if (td.thread) {
            // The comment of the cell with its replies (the card of the cell selected answers it).
            if (td.thread.resolved) notebox.appendChild(el("div", "tdone", T("解決済み", "Resolved")));
            threadEntry(notebox, td.thread);
            for (const r of td.thread.replies) threadEntry(notebox, r);
        } else {
            if (td.note.author) notebox.appendChild(el("b", null, `${td.note.author}:`));
            notebox.appendChild(el("div", null, td.note.text));
        }
        notebox.hidden = false;
        const b = td.getBoundingClientRect();
        const x = Math.min(b.right + 12, window.innerWidth - notebox.offsetWidth - 4);
        const y = Math.max(0, Math.min(b.top - 4, window.innerHeight - notebox.offsetHeight - 4));
        Object.assign(notebox.style, { left: `${Math.max(0, x)}px`, top: `${y}px` });
    });
    $("grid").addEventListener("mouseleave", () => (notebox.hidden = true));
    $("grid").addEventListener("scroll", () => (notebox.hidden = true), { passive: true });

    // ---- hyperlinks: a click follows the link, a click held selects the cell (as in Excel)

    // =HYPERLINK("...", ...) with its address as text.
    function formulaLink(cell) {
        const m = cell && cell.f && /^=\s*HYPERLINK\(\s*"((?:[^"]|"")*)"/i.exec(cell.f);
        if (!m) return null;
        const to = m[1].replace(/""/g, '"');
        return to.startsWith("#") ? { to: to.slice(1) } : /^[a-z][a-z0-9+.-]*:/i.test(to) ? { url: to } : { to };
    }
    function follow(link) {
        if (link.to !== undefined) {
            if (!goTo(link.to.replace(/^#/, ""))) showError(T(`参照が正しくありません（リンク先: ${link.to}）。`, `Reference isn't valid (link to: ${link.to}).`));
            return;
        }
        const url = link.url;
        // (RAS on web opens a file it was given, or asks for it.)
        if (window.RAS_FILE_MENU && vscode && (/^(file|[a-z]):/i.test(url) || !/^[a-z][a-z0-9+.-]*:/i.test(url))) {
            vscode.postMessage({ type: "link", url, sub: link.sub });
            return;
        }
        if (!/^(https?:\/\/|mailto:)/i.test(url)) {
            showError(T(`リンク先 ${url} は開けません（http・https・mailto のリンクだけを開きます）。`, `Cannot open the link ${url} (only http, https and mailto links are opened).`));
            return;
        }
        if (vscode) vscode.postMessage({ type: "link", url });
        else window.open(url, "_blank", "noopener");
    }
    // The link pressed: { td, timer } until the button is let go.
    let linkPress = null;

    // ---- lists (input rules): the button of the active cell, its list, and what may be entered

    function listAt(r, c) {
        if (!view) return null;
        for (const rule of view.sheet.lists || []) {
            if (rule.ranges.some(([r1, c1, r2, c2]) => r >= r1 && r <= r2 && c >= c1 && c <= c2)) return rule;
        }
        return null;
    }
    function placeList() {
        const v = view;
        if (!v) return;
        const rule = sel && !selected && sel.kind === "cells" ? listAt(sel.ar, sel.ac) : null;
        const o = sel ? ownerOf(sel.ar, sel.ac) || [sel.ar, sel.ac, sel.ar, sel.ac] : null;
        const b = rule && o ? boxOf(o[0], o[1], o[2], o[3]) : null;
        const button = !!b && editable && rule.type === "list" && rule.inCellDropdown && !!rule.values && !entry;
        v.dropbtn.hidden = !button;
        if (button) {
            Object.assign(v.dropbtn.style, { left: `${b.x + b.w + 1}px`, top: `${b.y + Math.max(0, b.h - 17)}px` });
            pinTo(v.dropbtn, pinOf(v, b));
        }
        const message = !!b && rule.showInput && !!(rule.promptTitle || rule.prompt);
        v.promptbox.hidden = !message;
        if (message) {
            v.promptbox.textContent = "";
            if (rule.promptTitle) v.promptbox.appendChild(el("b", null, rule.promptTitle));
            if (rule.prompt) v.promptbox.appendChild(el("div", null, rule.prompt));
            Object.assign(v.promptbox.style, { left: `${b.x + Math.min(b.w, 40)}px`, top: `${b.y + b.h + 6}px` });
            pinTo(v.promptbox, pinOf(v, b));
        }
    }
    function openList() {
        if (!editable || busy || !view || !sel) return;
        const rule = listAt(sel.ar, sel.ac);
        if (!rule || rule.type !== "list" || !rule.inCellDropdown || !rule.values) return;
        const pop = openPop(view.dropbtn, "listpop");
        const now = ((activeTd && activeTd.cell) || {}).t || "";
        const sheet = view.sheet.name;
        const at = address(sel.ar, sel.ac);
        let first = null;
        for (const value of rule.values) {
            const b = popItem(pop, value, () => postEdit([{ op: "set", sheet, range: at, text: value }]));
            if (value === now) b.classList.add("on");
            first = first || b;
        }
        if (!rule.values.length) pop.appendChild(el("div", "empty", T("（リストは空です）", "(the list is empty)")));
        const on = pop.querySelector("button.on") || first;
        if (on) requestAnimationFrame(() => on.focus());
        pop.addEventListener("keydown", (e) => {
            const items = [...pop.querySelectorAll("button")];
            const i = items.indexOf(document.activeElement);
            if (e.key === "ArrowDown" || e.key === "ArrowUp") {
                e.preventDefault();
                e.stopPropagation();
                const n = items[Math.max(0, Math.min(items.length - 1, i + (e.key === "ArrowDown" ? 1 : -1)))];
                if (n) n.focus();
            } else if (e.key === "Escape") {
                e.preventDefault();
                e.stopPropagation();
                closeMenu();
                focusGrid();
            }
        });
    }
    // What a text typed into a cell is, as far as the rules are checked here: { n } a number
    // (a date or a time typed as Excel reads them: its serial), { text }, { bool }, or null: one
    // the editor works out (a formula, a date of an era): checked there.
    function typedValue(text) {
        const t = text.trim();
        if (text.startsWith("'")) return { text: text.slice(1) };
        if (/^[=@]/.test(t) || /^[+-][^\d.]/.test(t)) return null;
        if (/^(true|false)$/i.test(t)) return { bool: /^true$/i.test(t) };
        const plain = t.replace(/[,¥$\s]/g, "");
        const num = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)(%?)$/i.exec(plain);
        if (num && plain !== "") return { n: +num[1] / (num[2] ? 100 : 1) };
        const serial = (y, m, d) => {
            const ms = Date.UTC(y, m - 1, d);
            const back = new Date(ms);
            if (back.getUTCMonth() !== m - 1 || back.getUTCDate() !== d) return null;
            return ms / 86400000 + 25569;
        };
        const time = (s) => {
            const m = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*(am|pm)?$/i.exec(s) || /^(\d{1,2})時(?:(\d{1,2})分)?(?:(\d{1,2})秒)?$/.exec(s);
            if (!m) return null;
            let h = +m[1];
            if (m[4]) h = (h % 12) + (/pm/i.test(m[4]) ? 12 : 0);
            return (h * 3600 + +(m[2] || 0) * 60 + +(m[3] || 0)) / 86400;
        };
        const tm = time(t);
        if (tm !== null) return { n: tm };
        const [datePart, timePart] = t.split(/\s+(?=\d{1,2}(?::|時))/);
        const year = new Date().getFullYear();
        const d =
            /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(datePart) ||
            /^(\d{4})年(\d{1,2})月(\d{1,2})日$/.exec(datePart) ||
            ((m) => m && [m[0], year, m[1], m[2]])(/^(\d{1,2})[/-](\d{1,2})$/.exec(datePart) || /^(\d{1,2})月(\d{1,2})日$/.exec(datePart));
        if (d) {
            const day = serial(+d[1], +d[2], +d[3]);
            const at = timePart ? time(timePart) : 0;
            if (day !== null && at !== null) return { n: day + at };
        }
        // (An era's date, a month's name, ...: the editor reads it.)
        if (/^(明治|大正|昭和|平成|令和|[MTSHRmtshr])\s*(\d+|元)/.test(t)) return null;
        return { text };
    }
    // A rule's operand worked out here: a number written in the rule (null: a formula, a
    // reference — the editor works those out).
    const ruleNumber = (f) => (/^\s*[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?\s*$/i.test(f || "") ? +f : null);
    // What the rule of the active cell says of the text typed into it: null (allowed), "editor"
    // (the editor checks it after it is entered), or "no".
    function judge(rule, text) {
        if (!rule || rule.type === "any" || text === "") return null;
        if (rule.type === "custom") return "editor";
        const v = typedValue(text);
        if (!v) return "editor";
        if (rule.type === "list") {
            const all = rule.values || [];
            const t = v.n !== undefined ? null : String(v.text !== undefined ? v.text : v.bool ? "TRUE" : "FALSE").toLowerCase();
            const hit = all.some((x) => (v.n !== undefined ? (x.trim() !== "" && +x.replace(/,/g, "") === v.n) || x === text.trim() : x.toLowerCase() === t));
            // (A list of cells shows them formatted: a number typed may be one of them as it is shown.)
            return hit ? null : rule.formula1.startsWith('"') ? "no" : "editor";
        }
        let x;
        if (rule.type === "textLength") x = (v.text !== undefined ? v.text : text.trim()).length;
        else if (v.n === undefined) return "no";
        else x = v.n;
        if (rule.type === "whole" && x !== Math.floor(x)) return "no";
        const a = ruleNumber(rule.formula1);
        const two = rule.operator === "between" || rule.operator === "notBetween";
        const b = two ? ruleNumber(rule.formula2) : 0;
        if (a === null || b === null) return "editor";
        const ok = {
            between: x >= a && x <= b,
            notBetween: x < a || x > b,
            equal: x === a,
            notEqual: x !== a,
            greaterThan: x > a,
            lessThan: x < a,
            greaterThanOrEqual: x >= a,
            lessThanOrEqual: x <= a,
        }[rule.operator];
        return ok === false ? "no" : null;
    }
    // The message of a value the rule does not allow, as Excel's: 再試行 / キャンセル (停止),
    // はい / いいえ / キャンセル (注意: "続けますか?"), OK / キャンセル (情報). `then(answer)`:
    // "enter" (the value is entered), "retry" (typed on), "cancel" (what was typed is undone).
    function askRefused(rule, then) {
        closeDialog();
        const style = rule.errorStyle || "stop";
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", `dlg alertdlg ${style}`));
        form.setAttribute("role", "alertdialog");
        form.appendChild(el("h2", null, rule.errorTitle || "Microsoft Excel"));
        const body = form.appendChild(el("div", "alertbody"));
        body.appendChild(el("span", "alerticon", style === "stop" ? "✕" : style === "warning" ? "!" : "i"));
        const text = body.appendChild(el("div", "msg", rule.error || T("この値は、このセルに定義されているデータ入力規則の制限を満たしていません。", "This value doesn't match the data validation restrictions defined for this cell.")));
        if (style === "warning") text.appendChild(el("div", "ask", T("続けますか?", "Continue?")));
        const buttons = form.appendChild(el("div", "buttons"));
        const answers = style === "stop" ? [[T("再試行", "Retry"), "retry"], [T("キャンセル", "Cancel"), "cancel"]] : style === "warning" ? [[T("はい", "Yes"), "enter"], [T("いいえ", "No"), "retry"], [T("キャンセル", "Cancel"), "cancel"]] : [["OK", "enter"], [T("キャンセル", "Cancel"), "cancel"]];
        let first = null;
        for (const [label, answer] of answers) {
            const b = buttons.appendChild(el("button", first ? null : "ok", label));
            b.type = "button";
            b.addEventListener("click", () => {
                closeDialog();
                then(answer);
            });
            first = first || b;
        }
        form.cancel = () => {
            closeDialog();
            then("cancel");
        };
        form.addEventListener("keydown", (e) => {
            if (e.key === "Escape") {
                e.preventDefault();
                e.stopPropagation();
                form.cancel();
            }
        });
        form.addEventListener("submit", (e) => e.preventDefault());
        first.focus();
    }

    // ---- データ > データの入力規則

    // The rules of the sheet on the cells selected.
    function rulesOfSelection() {
        const list = view.sheet.lists || [];
        const all = allAreas();
        return list.filter((rule) => rule.ranges.some(([r1, c1, r2, c2]) => all.some((a) => r1 <= a.r2 && r2 >= a.r1 && c1 <= a.c2 && c2 >= a.c1)));
    }
    // A rule's ranges as an edit takes them (`A1:B5 D2`).
    const ruleRange = (rule) => rule.ranges.map(([r1, c1, r2, c2]) => (r1 === r2 && c1 === c2 ? address(r1, c1) : `${address(r1, c1)}:${address(r2, c2)}`)).join(" ");
    const VALIDATION_KINDS = [
        ["any", T("すべての値", "Any value")],
        ["whole", T("整数", "Whole number")],
        ["decimal", T("小数点数", "Decimal")],
        ["list", T("リスト", "List")],
        ["date", T("日付", "Date")],
        ["time", T("時刻", "Time")],
        ["textLength", T("文字列 (長さ指定)", "Text length")],
        ["custom", T("ユーザー設定", "Custom")],
    ];
    const VALIDATION_OPERATORS = [
        ["between", T("次の値の間", "between")],
        ["notBetween", T("次の値の間以外", "not between")],
        ["equal", T("次の値に等しい", "equal to")],
        ["notEqual", T("次の値に等しくない", "not equal to")],
        ["greaterThan", T("次の値より大きい", "greater than")],
        ["lessThan", T("次の値より小さい", "less than")],
        ["greaterThanOrEqual", T("次の値以上", "greater than or equal to")],
        ["lessThanOrEqual", T("次の値以下", "less than or equal to")],
    ];
    const VALIDATION_STYLES = [
        ["stop", T("停止", "Stop")],
        ["warning", T("注意", "Warning")],
        ["information", T("情報", "Information")],
    ];
    const IME_MODES = [
        ["noControl", T("コントロールなし", "No Control")],
        ["on", T("オン", "On")],
        ["off", T("オフ (英語モード)", "Off (English Mode)")],
        ["disabled", T("無効", "Disable")],
        ["hiragana", T("ひらがな", "Hiragana")],
        ["fullKatakana", T("全角カタカナ", "Full-width Katakana")],
        ["halfKatakana", T("半角カタカナ", "Half-width Katakana")],
        ["fullAlpha", T("全角英数字", "Full-width Alphanumeric")],
        ["halfAlpha", T("半角英数字", "Half-width Alphanumeric")],
    ];
    // A serial as the dialog shows a date (2026/11/24) or a time (9:00:00).
    function serialText(n, kind) {
        if (kind === "date") {
            const d = new Date(Math.round((Math.floor(n) - 25569) * 86400000));
            const date = `${d.getUTCFullYear()}/${d.getUTCMonth() + 1}/${d.getUTCDate()}`;
            return n === Math.floor(n) ? date : `${date} ${serialText(n - Math.floor(n), "time")}`;
        }
        const secs = Math.round((n - Math.floor(n)) * 86400);
        const two = (x) => String(x).padStart(2, "0");
        return `${Math.floor(secs / 3600) + (n >= 1 ? Math.floor(n) * 24 : 0)}:${two(Math.floor(secs / 60) % 60)}:${two(secs % 60)}`;
    }
    // A formula of the file as the dialog shows it, of a rule of `kind`.
    function operandText(f, kind) {
        if (!f) return "";
        if (kind === "list" && f.startsWith('"')) return f.slice(1, f.endsWith('"') ? -1 : undefined).replace(/""/g, '"');
        const n = ruleNumber(f);
        if (n !== null && kind !== "custom" && kind !== "list") return kind === "date" || kind === "time" ? serialText(n, kind) : String(n);
        return `=${f}`;
    }
    // What is typed into the dialog as the file's formula (`ok: false`, and why, when it is not one).
    function operandOf(text, kind) {
        const t = text.trim();
        if (t === "") return { ok: false, why: kind === "list" ? T("元の値を入力してください。", "Enter the source.") : T("値を入力してください。", "Enter a value.") };
        if (t.startsWith("=")) {
            const f = t.slice(1).trim();
            return f ? { ok: true, f } : { ok: false, why: T("数式を入力してください。", "Enter a formula.") };
        }
        if (kind === "list") return { ok: true, f: `"${t.replace(/"/g, '""')}"` };
        if (kind === "custom") return { ok: true, f: t };
        const v = typedValue(t);
        if (!v || v.n === undefined) return { ok: false, why: T("入力した値は正しくありません。数値、日付、時刻、または = で始まる数式を入力してください。", "The value you entered is not valid. Enter a number, date, time or a formula starting with =.") };
        if ((kind === "whole" || kind === "textLength") && v.n !== Math.floor(v.n)) return { ok: false, why: T("入力した値は正しくありません。整数を入力してください。", "The value you entered is not valid. Enter a whole number.") };
        return { ok: true, f: String(+v.n.toPrecision(15)), n: v.n };
    }
    // "データの入力規則": 設定 (the kind of values, the comparison, its values; a list's values,
    // a formula), 入力時メッセージ, エラー メッセージ, 日本語入力 — of the rule of the cells
    // selected; すべてクリア takes the rules off them.
    function askValidation() {
        if (!editable || busy || !sel || !view) return;
        if (entry) commit(null);
        const sheet = view.sheet;
        if (sheet.protection) {
            showError(T("保護されたシートでは、データの入力規則を変更できません。シートの保護を解除してください。", "Data validation cannot be changed on a protected sheet. Unprotect the sheet."));
            return;
        }
        const found = rulesOfSelection();
        if (found.length > 1) {
            askYes(T("選択範囲には複数の種類の入力値の設定が含まれています。現在の設定を消去して続けますか?", "The selection contains more than one type of validation. Erase current settings and continue?"), () => validationDialog(null, true));
            return;
        }
        const active = listAt(sel.ar, sel.ac);
        validationDialog(found[0] || null, false, active && active === found[0]);
    }
    // A question with OK and キャンセル.
    function askYes(message, then) {
        closeDialog();
        dialog = document.body.appendChild(el("div", "dlgback"));
        const form = dialog.appendChild(el("form", "dlg"));
        form.setAttribute("role", "dialog");
        form.appendChild(el("h2", null, "Microsoft Excel"));
        form.appendChild(el("div", "msg", message));
        dialogButtons(form);
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            closeDialog();
            then();
        });
        form.querySelector("button.ok").focus();
    }
    function validationDialog(rule, cleared, sameOffered) {
        const sheet = view.sheet;
        const r = Object.assign(
            { type: "any", operator: "between", formula1: "", formula2: "", allowBlank: true, inCellDropdown: true, showInput: true, promptTitle: "", prompt: "", showError: true, errorStyle: "stop", errorTitle: "", error: "", ime: "noControl" },
            rule || {},
        );
        const form = openDialog(T("データの入力規則", "Data Validation"), "validdlg");
        const tabs = form.appendChild(el("div", "fmttabs tablist"));
        const pages = {};
        const showTab = (key) => {
            for (const t of tabs.children) t.classList.toggle("on", t.dataset.tab === key);
            for (const [k, p] of Object.entries(pages)) p.hidden = k !== key;
        };
        for (const [key, label] of [["settings", T("設定", "Settings")], ["input", T("入力時メッセージ", "Input Message")], ["error", T("エラー メッセージ", "Error Alert")], ["ime", T("日本語入力", "IME Mode")]]) {
            const t = tabs.appendChild(el("button", null, label));
            t.type = "button";
            t.dataset.tab = key;
            t.addEventListener("click", () => showTab(key));
            pages[key] = form.appendChild(el("div", "validpage"));
        }
        const selectOf = (page, label, options, value) => {
            const line = page.appendChild(el("label", "row"));
            line.appendChild(el("span", "lbl", label));
            const s = line.appendChild(el("select"));
            for (const [v, text] of options) s.appendChild(el("option", null, text)).value = v;
            s.value = value;
            return s;
        };
        // (`area`: "formula", a formula box, as the formula bar is; true, a box of lines.)
        const textOf = (page, label, value, area) => {
            const line = page.appendChild(el("label", "col"));
            line.appendChild(el("span", "lbl", label));
            const input = area === "formula" ? formulaBox(line, "") : line.appendChild(el(area ? "textarea" : "input"));
            if (!area) input.type = "text";
            input.spellcheck = false;
            input.value = value;
            input.addEventListener("input", () => input.setCustomValidity(""));
            return input;
        };

        // 設定
        const set = pages.settings;
        set.appendChild(el("div", "condprompt", T("条件の設定", "Validation criteria")));
        const kind = selectOf(set, T("入力値の種類:", "Allow:"), VALIDATION_KINDS, r.type);
        const blank = check(set, T("空白を無視する", "Ignore blank"), r.allowBlank);
        const op = selectOf(set, T("データ:", "Data:"), VALIDATION_OPERATORS, r.operator);
        const f1 = textOf(set, "", operandText(r.formula1, r.type), "formula");
        const f2 = textOf(set, "", operandText(r.formula2, r.type), "formula");
        const drop = check(set, T("ドロップダウン リストから選択する", "In-cell dropdown"), r.inCellDropdown);
        set.appendChild(el("hr"));
        const same = check(set, T("同じ入力規則が設定されたすべてのセルに変更を適用する", "Apply these changes to all other cells with the same settings"), false);
        same.disabled = !sameOffered;
        const lineOf = (x) => x.closest("label");
        const labels = {
            between: { "": [T("最小値:", "Minimum:"), T("最大値:", "Maximum:")], date: [T("次の日付から:", "Start date:"), T("次の日付まで:", "End date:")], time: [T("開始時刻:", "Start time:"), T("終了時刻:", "End time:")] },
            one: { "": [T("値:", "Value:")], date: [T("日付:", "Date:")], time: [T("時刻:", "Time:")], textLength: [T("長さ:", "Length:")] },
            min: { "": [T("最小値:", "Minimum:")], date: [T("開始日:", "Start date:")], time: [T("開始時刻:", "Start time:")] },
            max: { "": [T("最大値:", "Maximum:")], date: [T("終了日:", "End date:")], time: [T("終了時刻:", "End time:")] },
        };
        const layout = () => {
            const k = kind.value;
            const compares = ["whole", "decimal", "date", "time", "textLength"].includes(k);
            const o = op.value;
            const two = compares && (o === "between" || o === "notBetween");
            lineOf(op).hidden = !compares;
            blank.disabled = k === "any";
            lineOf(f1).hidden = k === "any";
            lineOf(f2).hidden = !two;
            lineOf(drop).hidden = k !== "list";
            const group = two ? "between" : /^greaterThan/.test(o) ? "min" : /^lessThan/.test(o) ? "max" : "one";
            const names = labels[group][k] || labels[group][""];
            lineOf(f1).querySelector(".lbl").textContent = k === "list" ? T("元の値:", "Source:") : k === "custom" ? T("数式:", "Formula:") : names[0];
            lineOf(f2).querySelector(".lbl").textContent = names[1] || "";
        };
        let lastKind = r.type;
        kind.addEventListener("change", () => {
            // (Another kind: the values typed for the other go, as Excel's.)
            if (kind.value !== lastKind) f1.value = f2.value = "";
            lastKind = kind.value;
            layout();
        });
        op.addEventListener("change", layout);
        layout();

        // 入力時メッセージ
        const inp = pages.input;
        const showInput = check(inp, T("セルを選択したときに入力時メッセージを表示する", "Show input message when cell is selected"), r.showInput);
        inp.appendChild(el("div", "condprompt", T("セルを選択したときに表示するメッセージ:", "When cell is selected, show this input message:")));
        const promptTitle = textOf(inp, T("タイトル:", "Title:"), r.promptTitle);
        promptTitle.maxLength = 32;
        const prompt = textOf(inp, T("入力時メッセージ:", "Input message:"), r.prompt, true);
        prompt.maxLength = 255;

        // エラー メッセージ
        const err = pages.error;
        const showErr = check(err, T("無効なデータが入力されたらエラー メッセージを表示する", "Show error alert after invalid data is entered"), r.showError);
        err.appendChild(el("div", "condprompt", T("無効なデータが入力されたときに表示するエラー メッセージ:", "When user enters invalid data, show this error alert:")));
        const style = selectOf(err, T("スタイル:", "Font style:"), VALIDATION_STYLES, r.errorStyle);
        const errorTitle = textOf(err, T("タイトル:", "Title:"), r.errorTitle);
        errorTitle.maxLength = 32;
        const error = textOf(err, T("エラー メッセージ:", "Error message:"), r.error, true);
        error.maxLength = 225;

        // 日本語入力
        const ime = pages.ime;
        ime.appendChild(el("div", "condprompt", "IME"));
        const imeMode = selectOf(ime, T("日本語入力:", "Mode:"), IME_MODES, r.ime);

        const buttons = dialogButtons(form);
        const clearAll = buttons.insertBefore(el("button", "clear", T("すべてクリア(C)", "Clear All")), buttons.firstChild);
        clearAll.type = "button";
        clearAll.addEventListener("click", () => {
            kind.value = lastKind = "any";
            op.value = "between";
            f1.value = f2.value = "";
            blank.checked = drop.checked = showInput.checked = showErr.checked = true;
            promptTitle.value = prompt.value = errorTitle.value = error.value = "";
            style.value = "stop";
            imeMode.value = "noControl";
            layout();
        });
        const fail = (input, why) => {
            showTab("settings");
            input.setCustomValidity(why);
            input.reportValidity();
        };
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const range = same.checked && rule ? ruleRange(rule) : condRange();
            const k = kind.value;
            const edit = { op: "validation", sheet: sheet.name, range };
            const nothing = k === "any" && !promptTitle.value && !prompt.value && !errorTitle.value && !error.value && imeMode.value === "noControl";
            if (nothing) {
                closeDialog();
                // (Nothing set: the cells have no rule — nothing to do when they had none.)
                if (rule || cleared) postEdit([Object.assign(edit, { clear: true })]);
                return;
            }
            Object.assign(edit, {
                type: k,
                allowBlank: blank.checked,
                inCellDropdown: drop.checked,
                showInput: showInput.checked,
                promptTitle: promptTitle.value,
                prompt: prompt.value,
                showError: showErr.checked,
                errorStyle: style.value,
                errorTitle: errorTitle.value,
                error: error.value,
                ime: imeMode.value,
            });
            if (k !== "any") {
                const a = operandOf(f1.value, k);
                if (!a.ok) return fail(f1, a.why);
                edit.formula1 = a.f;
                if (["whole", "decimal", "date", "time", "textLength"].includes(k)) {
                    edit.operator = op.value;
                    if (op.value === "between" || op.value === "notBetween") {
                        const b = operandOf(f2.value, k);
                        if (!b.ok) return fail(f2, b.why);
                        if (a.n !== undefined && b.n !== undefined && b.n < a.n) return fail(f2, T("最大値は最小値以上でなければなりません。", "The Maximum must be greater than or equal to the Minimum."));
                        edit.formula2 = b.f;
                    }
                }
            }
            closeDialog();
            postEdit([edit]);
        });
        showTab("settings");
        kind.focus();
    }

    // "無効データのマーク": the cells with values their rules do not allow, circled in red (as
    // Excel, up to 255), until "入力規則マークのクリア".
    function markInvalid(on) {
        remember({ invalidMarks: on });
        if (on && view && !(view.sheet.invalid || []).length && (view.sheet.lists || []).length) showError(T("無効なデータはありません。", "There is no invalid data."));
        drawBoxes();
    }
    function placeInvalid() {
        const v = view;
        if (!v) return;
        for (const m of v.wrap.querySelectorAll(".invalidmark")) m.remove();
        if (!saved.invalidMarks) return;
        const marks = homeOf(v.selbox);
        for (const [r, c] of (v.sheet.invalid || []).slice(0, 255)) {
            const o = ownerOf(r, c) || [r, c, r, c];
            const b = boxOf(o[0], o[1], o[2], o[3]);
            if (!b) continue;
            const m = marks.insertBefore(el("div", "invalidmark"), spotOf(v.selbox));
            Object.assign(m.style, { left: `${b.x - 4}px`, top: `${b.y - 3}px`, width: `${b.w + 8}px`, height: `${b.h + 6}px` });
            pinTo(m, pinOf(v, b));
        }
    }

