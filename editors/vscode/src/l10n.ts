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

/** `base` (the extension host's environment by default) with `RAS_LANG` set to the display language. */
export function rasEnv(base: NodeJS.ProcessEnv = process.env): NodeJS.ProcessEnv {
	return { ...base, RAS_LANG: rasLang };
}
