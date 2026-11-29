// The content language of a project on disk: its ras.toml's `[target] codepage`.

import * as fs from "node:fs/promises";
import * as path from "node:path";
import { contentLanguageOf, targetCodepage } from "./i18n";
import type { Language } from "./i18n";

/**
 * The content language of the project in `root` (the folder with ras.toml): Japanese for code
 * page 932 (the default), English otherwise. Undefined when the folder has no ras.toml.
 */
export async function projectContentLanguage(root: string): Promise<Language | undefined> {
	let text: string;
	try {
		text = await fs.readFile(path.join(root, "ras.toml"), "utf8");
	} catch {
		return undefined;
	}
	return contentLanguageOf(targetCodepage(text));
}
