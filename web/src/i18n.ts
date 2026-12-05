// The playground's display language: Japanese when the browser's language is Japanese, English
// otherwise. `?lang=ja` / `?lang=en` in the page's URL overrides it (links from the English
// reference site add `?lang=en`). The worker is told the page's language (`setLang`).
//
// Outside a page (Node, the tests) it is Japanese, as the compiler's is until `set_language`.

import { contentLanguageOf, languageOf, setDisplayLanguage, targetCodepage } from "../../editors/vscode/src/userForm/i18n";

export type Lang = "ja" | "en";

const tagLang = (tag: string | null | undefined): Lang | null => (tag?.trim() ? languageOf(tag) : null);

function detect(): Lang {
    const g = globalThis as { RAS_LANG?: unknown; document?: unknown; location?: { search?: string }; navigator?: { languages?: readonly string[]; language?: string } };
    if (typeof g.RAS_LANG === "string" && g.RAS_LANG) return tagLang(g.RAS_LANG)!;
    if (typeof g.document === "undefined") return "ja";
    try {
        const asked = new URLSearchParams(g.location?.search ?? "").get("lang");
        if (asked && /^(ja|en)\b/i.test(asked)) return tagLang(asked)!;
    } catch {
        // no URL
    }
    return tagLang(g.navigator?.languages?.[0] ?? g.navigator?.language) ?? "en";
}

/** The display language. */
export let lang: Lang = detect();
// The modules of the VS Code extension the page uses (the form designer's engine) speak it too.
setDisplayLanguage(lang);

/** Sets the display language (the worker: the page's). */
export function setLang(l: string) {
    lang = tagLang(l) ?? "ja";
    setDisplayLanguage(lang);
}

/** The content language of a project (its ras.toml's code page: 932 Japanese, others English). */
export const contentLanguage = (rasToml: string | undefined): Lang => contentLanguageOf(targetCodepage(rasToml ?? ""));

/** Whether the display language is Japanese. */
export const isJa = () => lang === "ja";

/** The text in the display language (the one `t` of the extension, the designer and the playground). */
export { t } from "../../editors/vscode/src/userForm/i18n";

/**
 * Translates the page's static text: an element with `data-i18n` gets its English text from that
 * attribute, `data-i18n-title` / `data-i18n-aria-label` / `data-i18n-placeholder` / `data-i18n-content` its attributes'.
 * The Japanese text is the page's own. Sets `<html lang>`.
 */
export function translatePage(root: ParentNode = document) {
    document.documentElement.lang = lang;
    if (lang === "ja") return;
    for (const e of root.querySelectorAll<HTMLElement>("[data-i18n]")) {
        // An element with child elements (an icon before the text) keeps them: only its last text is replaced.
        const text = e.dataset.i18n!;
        const last = [...e.childNodes].reverse().find((n) => n.nodeType === Node.TEXT_NODE && n.textContent!.trim());
        if (e.children.length && last) last.textContent = last.textContent!.replace(/\S(?:[\s\S]*\S)?/, text);
        else e.textContent = text;
    }
    for (const attr of ["title", "aria-label", "placeholder", "content"]) {
        for (const e of root.querySelectorAll<HTMLElement>(`[data-i18n-${attr}]`)) e.setAttribute(attr, e.getAttribute(`data-i18n-${attr}`)!);
    }
}

/** `url` with `lang=<the display language>` (the frames of designer.html / runner.html). */
export const withLang = (url: string) => `${url}${url.includes("?") ? "&" : "?"}lang=${lang}`;
