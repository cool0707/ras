// The parts of the page the playground and RAS on web share: the dialogs a program shows
// (msgBox / inputBox), the list to pick from, downloads.

import type { Dialog } from "./runtime/run";
import { lang, t } from "./i18n";

export const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

export function el<K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string): HTMLElementTagNameMap[K] {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text !== undefined) e.textContent = text;
    return e;
}

/** Shows a dialog of the program and returns the answer (`ask` of the worker). */
export function showDialog(d: Dialog): Promise<number | string | false> {
    const dialog = $<HTMLDialogElement>("dialog");
    const input = $<HTMLInputElement>("dialog-input");
    const buttons = $("dialog-buttons");
    buttons.textContent = "";
    $("dialog-title").textContent = d.title || "Microsoft Excel";
    $("dialog-prompt").textContent = d.prompt;
    return new Promise((resolve) => {
        const done = (v: number | string | false) => {
            dialog.onclose = null;
            dialog.close();
            resolve(v);
        };
        const add = (label: string, value: () => number | string | false, focus: boolean) => {
            const b = el("button", undefined, label);
            b.type = "button";
            b.onclick = () => done(value());
            buttons.append(b);
            if (focus) setTimeout(() => b.focus(), 0);
            return b;
        };
        if (d.kind === "msgBox") {
            input.hidden = true;
            // The buttons' captions are those of the display language, as Windows shows them.
            const [cancelText, abortText, retryText, ignoreText, yesText, noText] =
                lang === "ja" ? ["キャンセル", "中止", "再試行", "無視", "はい", "いいえ"] : ["Cancel", "Abort", "Retry", "Ignore", "Yes", "No"];
            const sets: [string, number][][] = [
                [["OK", 1]],
                [["OK", 1], [cancelText, 2]],
                [[abortText, 3], [retryText, 4], [ignoreText, 5]],
                [[yesText, 6], [noText, 7], [cancelText, 2]],
                [[yesText, 6], [noText, 7]],
                [[retryText, 4], [cancelText, 2]],
            ];
            const set = sets[d.buttons & 7] || sets[0];
            const def = Math.min((d.buttons >> 8) & 3, set.length - 1);
            set.forEach(([label, v], i) => add(label, () => v, i === def));
            // Escape: the cancelling button (or OK, as Windows does).
            const cancel = set.find(([, v]) => v === 2) || (set.length === 1 ? set[0] : null);
            dialog.oncancel = (e) => {
                e.preventDefault();
                if (cancel) done(cancel[1]);
            };
        } else {
            input.hidden = false;
            input.value = d.default ?? "";
            setTimeout(() => input.select(), 0);
            const ok = add("OK", () => input.value, false);
            ok.classList.add("primary");
            add(t("キャンセル", "Cancel"), () => false, false);
            input.onkeydown = (e) => {
                if (e.key === "Enter") {
                    e.preventDefault();
                    done(input.value);
                }
            };
            dialog.oncancel = (e) => {
                e.preventDefault();
                done(false);
            };
        }
        dialog.showModal();
    });
}

export function download(name: string, data: string | Uint8Array, type: string) {
    const url = URL.createObjectURL(new Blob([data as BlobPart], { type }));
    const a = el("a");
    a.href = url;
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

/** Hands the run (waiting on `shared`) a value as JSON: [0] 1 when given, [1] its length, then its bytes. */
export function answer(shared: SharedArrayBuffer, value: unknown) {
    const bytes = new TextEncoder().encode(JSON.stringify(value));
    const state = new Int32Array(shared, 0, 2);
    new Uint8Array(shared, 8).set(bytes.subarray(0, 65536));
    state[1] = Math.min(bytes.length, 65536);
    Atomics.store(state, 0, 1);
    Atomics.notify(state, 0);
}

/** Asks for one of the items (the Designer's and the sheets' menus of events and macros). */
export function pick(title: string, items: { label: string; description?: string; detail?: string }[]): Promise<number | undefined> {
    const dialog = $<HTMLDialogElement>("picker");
    const list = $("picker-list");
    $("picker-title").textContent = title;
    list.textContent = "";
    return new Promise((resolve) => {
        let chosen: number | undefined;
        items.forEach((item, i) => {
            const b = el("button", "pick");
            b.type = "button";
            b.append(el("span", "pick-label", item.label));
            if (item.description) b.append(el("span", "pick-desc", item.description));
            if (item.detail) b.append(el("span", "pick-detail", item.detail));
            b.onclick = () => {
                chosen = i;
                dialog.close();
            };
            list.append(b);
        });
        dialog.onclose = () => {
            dialog.onclose = null;
            resolve(chosen);
        };
        dialog.showModal();
        (list.firstElementChild as HTMLElement | null)?.focus();
    });
}
