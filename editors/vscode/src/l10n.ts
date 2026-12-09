// The display language of the extension: Japanese when VS Code's display language is Japanese,
// English otherwise. The child processes (`ras`, the language server, the debuggee) get the same
// language through `RAS_LANG`.

import * as vscode from "vscode";
import { setDisplayLanguage } from "./userForm/i18n";

/**
 * Whether the UI is Japanese (VS Code's display language starts with `ja`). This also sets the
 * display language of the modules shared with the designer and the playground (`userForm/i18n.ts`).
 */
export const isJa: boolean = setDisplayLanguage(vscode.env.language) === "ja";

/** The `RAS_LANG` value for child processes. */
export const rasLang: "ja" | "en" = isJa ? "ja" : "en";

/** The Japanese or the English text, by the display language (one `t` for the extension, the designer and the playground). */
export { t } from "./userForm/i18n";

/** The widths of the widest digits of fonts (in em) the sheet panel measured: `ras` works the printed pages out with them (`RAS_FONT_DIGITS`). */
const fontDigits: Record<string, number> = {};

/** Keeps the widths of digits the sheet panel measured (`{ name: em }`): whether any is new. */
export function setFontDigits(digits: Record<string, unknown>): boolean {
	let changed = false;
	for (const [name, em] of Object.entries(digits)) {
		if (typeof em === "number" && Number.isFinite(em) && em > 0 && fontDigits[name] !== em) {
			fontDigits[name] = em;
			changed = true;
		}
	}
	return changed;
}

/** `base` (the extension host's environment by default) with `RAS_LANG` set to the display language (and the widths of the fonts' digits measured). */
export function rasEnv(base: NodeJS.ProcessEnv = process.env): NodeJS.ProcessEnv {
	const env: NodeJS.ProcessEnv = { ...base, RAS_LANG: rasLang };
	if (Object.keys(fontDigits).length > 0) {
		env.RAS_FONT_DIGITS = JSON.stringify(fontDigits);
	}
	return env;
}
