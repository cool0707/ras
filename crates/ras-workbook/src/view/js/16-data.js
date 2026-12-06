    // ---- データ > 区切り位置: the texts of one column taken apart at delimiters or fixed widths
    // (Excel's 区切り位置指定ウィザード, its three steps on one dialog, with the preview of the
    // fields).

    // The fields of a text, as the workbook takes it apart (`TextColumns::split` in
    // book/columns.rs).
    function splitText(text, how) {
        if (how.fixedWidth) {
            const chars = [...text];
            const out = [];
            let from = 0;
            for (const at of [...how.fixedWidth, Math.max(chars.length, 1)]) {
                if (at <= from) continue;
                if (from >= chars.length) break;
                out.push(chars.slice(from, Math.min(at, chars.length)).join(""));
                from = at;
            }
            return out.length ? out : [""];
        }
        const delimiters = (how.tab ? "\t" : "") + (how.semicolon ? ";" : "") + (how.comma ? "," : "") + (how.space ? " " : "") + (how.other || "");
        const quote = how.qualifier === "none" ? null : how.qualifier;
        const out = [];
        let field = "";
        let quoted = false;
        const chars = [...text];
        for (let i = 0; i < chars.length; i++) {
            const c = chars[i];
            if (c === quote) {
                if (quoted && chars[i + 1] === c) {
                    field += c;
                    i++;
                } else quoted = !quoted;
            } else if (!quoted && delimiters.includes(c)) {
                out.push(field);
                field = "";
                if (how.consecutive) while (i + 1 < chars.length && delimiters.includes(chars[i + 1])) i++;
            } else field += c;
        }
        out.push(field);
        return out;
    }
    function askTextToColumns() {
        if (!editable || busy || !sel || !view || !oneArea()) return;
        if (entry) commit(null);
        const v = view;
        if (sel.kind === "all" || sel.c1 !== sel.c2) {
            showError(T("一度に変換できるのは 1 列だけです。範囲には複数の行を選択できますが、列は 1 列しか選択できません。1 列だけのセル範囲を選択し、再度実行してください。", "Excel can only convert one column at a time. The range can be many rows tall but no more than one column wide. Try again by selecting cells in one column only."));
            return;
        }
        const col = sel.c1;
        const [r1, r2] = [sel.r1, Math.min(sel.r2, Math.max(0, v.sheet.rows - 1))];
        // What the cells hold as it is typed (a formula's text).
        const texts = [];
        for (let r = r1; r <= r2; r++) {
            const cell = v.cells.get(r * KEY + col);
            const text = cell ? cell.f || cell.v || cell.t || "" : "";
            if (text !== "") texts.push([r, text]);
        }
        if (!texts.length) {
            showError(T("データが選択されていません。", "No data was selected to parse."));
            return;
        }
        const form = openDialog(T("区切り位置", "Convert Text to Columns"), "ttcdlg");
        form.appendChild(el("div", "lbl", T("元のデータの形式", "Original data type")));
        const radio = (name, value, text, checked) => {
            const line = form.appendChild(el("label", "radio"));
            const input = line.appendChild(el("input"));
            input.type = "radio";
            input.name = name;
            input.value = value;
            input.checked = checked;
            line.appendChild(document.createTextNode(text));
            return input;
        };
        const delimited = radio("kind", "delimited", T("コンマやタブなどの区切り文字によってフィールドごとに区切られたデータ", "Delimited: characters such as commas or tabs separate each field"), true);
        radio("kind", "fixed", T("スペースによって右または左に揃えられた固定長フィールドのデータ", "Fixed width: fields are aligned in columns with spaces between each field"), false);
        // 区切り文字
        const marks = form.appendChild(el("fieldset", "ttcmarks"));
        marks.appendChild(el("legend", null, T("区切り文字", "Delimiters")));
        const boxes = {};
        for (const [key, text, on] of [["tab", T("タブ", "Tab"), true], ["semicolon", T("セミコロン", "Semicolon"), false], ["comma", T("コンマ", "Comma"), false], ["space", T("スペース", "Space"), false]]) boxes[key] = check(marks, text, on);
        const otherLine = marks.appendChild(el("label"));
        const other = otherLine.appendChild(el("input"));
        other.type = "checkbox";
        otherLine.appendChild(document.createTextNode(T("その他:", "Other:")));
        const otherChar = otherLine.appendChild(el("input", "ttcother"));
        otherChar.type = "text";
        otherChar.maxLength = 1;
        otherChar.spellcheck = false;
        const consecutive = check(marks, T("連続した区切り文字は 1 文字として扱う", "Treat consecutive delimiters as one"), false);
        const qualifierLine = marks.appendChild(el("label"));
        qualifierLine.appendChild(el("span", "lbl", T("文字列の引用符:", "Text qualifier:")));
        const qualifier = qualifierLine.appendChild(el("select"));
        for (const [value, text] of [['"', '"'], ["'", "'"], ["none", T("{なし}", "{none}")]]) qualifier.appendChild(el("option", null, text)).value = value;
        // 固定長: where the fields start.
        const widthsLine = form.appendChild(el("label", "ttcwidths"));
        widthsLine.appendChild(el("span", "lbl", T("区切る位置（先頭からの文字数。コンマで区切る）:", "Break at (characters from the start, separated by commas):")));
        const widths = widthsLine.appendChild(el("input"));
        widths.type = "text";
        widths.placeholder = "3, 8";
        widths.spellcheck = false;
        // 列のデータ形式, 表示先
        const formatLine = form.appendChild(el("label"));
        formatLine.appendChild(el("span", "lbl", T("列のデータ形式:", "Column data format:")));
        const format = formatLine.appendChild(el("select"));
        for (const [value, text] of [["general", T("G/標準", "General")], ["text", T("文字列", "Text")]]) format.appendChild(el("option", null, text)).value = value;
        const dest = field(form, T("表示先:", "Destination:"));
        dest.value = absText({ r1, c1: col, r2: r1, c2: col }).slice(1);
        form.appendChild(el("div", "lbl", T("データのプレビュー", "Data preview")));
        const preview = form.appendChild(el("div", "ttcpreview"));
        const how = () => {
            const h = { qualifier: qualifier.value, consecutive: consecutive.checked };
            if (!delimited.checked) {
                h.fixedWidth = [...new Set(widths.value.split(/[,\s、]+/).map((t) => Math.floor(Number(t))).filter((n) => n > 0))].sort((a, b) => a - b);
                return h;
            }
            for (const key of Object.keys(boxes)) h[key] = boxes[key].checked;
            if (other.checked && otherChar.value) h.other = otherChar.value;
            return h;
        };
        const show = () => {
            marks.hidden = !delimited.checked;
            widthsLine.hidden = delimited.checked;
            preview.textContent = "";
            const h = how();
            const table = preview.appendChild(el("table"));
            for (const [, text] of texts.slice(0, 8)) {
                const tr = table.appendChild(el("tr"));
                for (const f of splitText(text, h)) tr.appendChild(el("td", null, f));
            }
        };
        for (const input of form.querySelectorAll("input, select")) {
            input.addEventListener("change", show);
            input.addEventListener("input", show);
        }
        otherChar.addEventListener("input", () => (other.checked = otherChar.value !== ""));
        show();
        dialogButtons(form, T("完了", "Finish"));
        dest.addEventListener("input", () => dest.setCustomValidity(""));
        form.addEventListener("submit", (e) => {
            e.preventDefault();
            const to = parseRef(dest.value.trim(), v.sheet);
            if (!to || to.kind !== "cells" || to.sheet !== v.sheet) {
                dest.setCustomValidity(T("表示先が正しくありません。", "The destination reference is not valid."));
                dest.reportValidity();
                return;
            }
            const h = how();
            const op = { op: "textToColumns", sheet: v.sheet.name, range: `${address(r1, col)}:${address(r2, col)}`, ...h };
            if (to.r1 !== r1 || to.c1 !== col) op.to = address(to.r1, to.c1);
            const fields = texts.map(([r, text]) => [r, splitText(text, h)]);
            if (format.value === "text") op.formats = Array(Math.max(...fields.map(([, f]) => f.length))).fill("text");
            // The cells written over that hold something (not those taken apart): Excel asks.
            const filled = fields.some(([r, list]) =>
                list.some((_, i) => {
                    const [row, c] = [to.r1 + (r - r1), to.c1 + i];
                    return !(c === col && row >= r1 && row <= r2) && v.filled.has(row * KEY + c);
                }),
            );
            closeDialog();
            const go = () => postEdit([op]);
            if (filled) askReplace(go);
            else go();
        });
        delimited.focus();
    }
