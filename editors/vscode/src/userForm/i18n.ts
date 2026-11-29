// Languages of the UserForm Designer and the form runner (and the modules the playground
// shares with them). There are two:
//
// - the display language, of messages for the developer (the Designer's UI, problems, edit
//   errors): Japanese when the editor's / browser's language is Japanese, English otherwise.
//   This module does not import `vscode`: the extension calls `setDisplayLanguage(vscode.env.language)`,
//   the playground `setDisplayLanguage(navigator.language)`, and the webviews take it from the
//   host. Until it is set, it is Japanese (so the tests see Japanese).
// - the content language, of what ends up in the workbook (the default font of new controls,
//   MSForms' font for a control that has none): the project's target code page
//   (`ras.toml` `[target] codepage`, default 932): 932 is Japanese, anything else English.

export type Language = "ja" | "en";

/** The language of a BCP 47 tag (`ja`, `ja-JP`, `en-US` …); none is Japanese. */
export function languageOf(tag: string | null | undefined): Language {
	if (!tag) return "ja";
	return tag.trim().toLowerCase().startsWith("ja") ? "ja" : "en";
}

let display: Language = "ja";

/** Sets the display language from a language tag (or "ja" / "en"); returns it. */
export function setDisplayLanguage(tag: string | null | undefined): Language {
	display = languageOf(tag);
	return display;
}

export function displayLanguage(): Language {
	return display;
}

/** A message in the display language. */
export function t(ja: string, en: string): string {
	return display === "ja" ? ja : en;
}

/** The content language of a project targeting `codepage` (none: the default, 932). */
export function contentLanguageOf(codepage: number | null | undefined): Language {
	return codepage === undefined || codepage === null || codepage === 932 ? "ja" : "en";
}

/** `[target] codepage` of a ras.toml, or undefined when it is not written (or not a number). */
export function targetCodepage(rasToml: string): number | undefined {
	let section = "";
	for (const raw of rasToml.split(/\r?\n/)) {
		const line = raw.replace(/#.*$/, "").trim();
		const header = /^\[\s*([^\]]*?)\s*\]$/.exec(line);
		if (header) {
			section = header[1];
			continue;
		}
		const entry = /^codepage\s*=\s*(\d+)$/.exec(line);
		if (section === "target" && entry) return Number(entry[1]);
		const dotted = /^target\s*\.\s*codepage\s*=\s*(\d+)$/.exec(line);
		if (section === "" && dotted) return Number(dotted[1]);
	}
	return undefined;
}
