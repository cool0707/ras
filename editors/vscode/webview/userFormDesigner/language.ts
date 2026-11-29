// The webview's languages. The display language starts as the page's `<html lang>` (the
// extension writes it; the playground's page sets it) and follows the host's `localization`
// message; strings made in the webview use `t(ja, en)`. The content language (the project's
// code page) comes with each document: `<html data-content-lang>` picks the font MSForms
// draws a control without one in (app.css `--ms-font`).
import { setDisplayLanguage } from "../../src/userForm/i18n";
import type { Language } from "../../src/userForm/i18n";

export { t } from "../../src/userForm/i18n";

/** Takes the display language from `<html lang>`; returns it. */
export function initialLanguage(): Language {
  const language = setDisplayLanguage(document.documentElement.lang);
  document.documentElement.lang = language;
  return language;
}

/** Sets the display language (before the strings that use it are rendered again). */
export function applyLanguage(language: string): Language {
  const result = setDisplayLanguage(language);
  document.documentElement.lang = result;
  return result;
}

/** The content language of the document shown (the project's code page). */
export function contentLanguage(): Language {
  return document.documentElement.dataset.contentLang === "en" ? "en" : "ja";
}

export function applyContentLanguage(language: Language | undefined): void {
  const value = language ?? "ja";
  if (document.documentElement.dataset.contentLang !== value)
    document.documentElement.dataset.contentLang = value;
}
