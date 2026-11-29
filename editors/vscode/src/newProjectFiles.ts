// The parts of "New RAS project" that do not need VS Code (unit-tested in test/newProjectFiles.test.ts).

/** The workbooks a project can use (an .xlsx is converted to .xlsm). */
export const WORKBOOK_EXTENSIONS = [".xlsm", ".xlsx", ".xlam", ".xlsb"];

/**
 * A folder to start a project in: empty, or holding only hidden entries (`.git`, `.vscode` …)
 * and workbooks (Excel's lock files `~$…` included).
 */
export function isNewProjectFolder(entries: readonly string[]): boolean {
	return entries.every((name) => name.startsWith(".") || name.startsWith("~$") || WORKBOOK_EXTENSIONS.includes(extension(name)));
}

/** The default name of a project's new workbook: the folder's name, as `ras init` names the project. */
export function projectBookName(folder: string): string {
	const stem = folder.replace(/[\\/:*?"<>|]/g, "").trim();
	return `${stem === "" || stem.startsWith(".") ? "Book" : stem}.xlsm`;
}

/** A file name usable for a project's new workbook (`ja`: the message in Japanese). */
export function workbookFileNameError(name: string, ja = true): string | undefined {
	if (name === "" || name.startsWith(".")) return ja ? "名前を入力してください。" : "Enter a name.";
	if (/[\\/:*?"<>|]/.test(name)) return ja ? "ファイル名に使えない文字が含まれています。" : "The name contains characters that cannot be used in a file name.";
	const ext = extension(name);
	if (ext !== ".xlsm" && ext !== ".xlam") {
		return ja ? "拡張子は .xlsm（マクロ有効ブック）か .xlam（アドイン）にしてください。" : "Use the extension .xlsm (macro-enabled workbook) or .xlam (add-in).";
	}
	return undefined;
}

/** The code page of a new project: Japanese (932) for a Japanese UI, Western European (1252) otherwise. */
export function projectCodepage(ja: boolean): number {
	return ja ? 932 : 1252;
}

/** The comments `ras init` writes into ras.toml in Japanese, and their English. */
const INIT_TOML_COMMENTS: [string, string][] = [
	["`ras pack` / 同期の対象ブック", "the workbook of `ras pack` / sync"],
	["VBA6（32bit Office 2007 以前）用の Declare も出力", "also emit the Declare statements for VBA6 (32-bit Office 2007 and earlier)"],
	["0: 展開なし / 1: ループ内自動展開 / 2: 積極的", "0: no inlining / 1: automatic inlining in loops / 2: aggressive"],
	["行番号付与（エラー位置を RAS のソース行で表示）", "line numbers (errors show the RAS source line)"],
];

/**
 * The ras.toml `ras init` wrote, for the language of the UI: for English, `codepage = 1252` and
 * the comments in English. For Japanese the text is returned as it is.
 */
export function localizeInitToml(toml: string, ja: boolean): string {
	if (ja) return toml;
	let out = toml;
	for (const [jaText, enText] of INIT_TOML_COMMENTS) out = out.split(jaText).join(enText);
	const codepage = `codepage = ${projectCodepage(false)}`;
	if (/^\s*codepage\s*=/m.test(out)) return out.replace(/^(\s*)codepage\s*=\s*\d+/m, (_, indent: string) => `${indent}${codepage}`);
	const lines = out.split("\n");
	const target = lines.findIndex((l) => l.trim() === "[target]");
	if (target >= 0) {
		lines.splice(target + 1, 0, codepage);
		return lines.join("\n");
	}
	return `${out.replace(/\n*$/, "\n")}\n[target]\n${codepage}\n`;
}

/** The sample src/main.ras that `ras init` writes in Japanese. */
export const INIT_MAIN_JA = [
	"/**",
	" * サンプルのマクロ。Excel の「マクロ」ダイアログから `hello` を実行できる。",
	" */",
	"export function hello() {",
	'    const names = ["RAS", "VBA"];',
	'    const greeting = names.map(n => `Hello, ${n}!`).join("\\n");',
	"    msgBox(greeting);",
	"}",
	"",
].join("\n");

/** The same sample with its comment in English. */
export const INIT_MAIN_EN = [
	"/**",
	" * A sample macro. Run `hello` from Excel's Macros dialog.",
	" */",
	"export function hello() {",
	'    const names = ["RAS", "VBA"];',
	'    const greeting = names.map(n => `Hello, ${n}!`).join("\\n");',
	"    msgBox(greeting);",
	"}",
	"",
].join("\n");

/** The src/main.ras `ras init` wrote, for the language of the UI (a file that is not the Japanese sample is left as it is). */
export function localizeInitMain(text: string, ja: boolean): string {
	if (ja) return text;
	return text.replace(/\r\n/g, "\n") === INIT_MAIN_JA ? INIT_MAIN_EN : text;
}

/** `ras.toml` text with `project.workbook` set to `book` (the line `ras init` writes, commented out or not). */
export function setWorkbook(toml: string, book: string): string {
	const line = `workbook = ${JSON.stringify(book)}`;
	const lines = toml.split("\n");
	const existing = lines.findIndex((l) => /^\s*#?\s*workbook\s*=/.test(l));
	if (existing >= 0) {
		lines[existing] = line;
		return lines.join("\n");
	}
	const project = lines.findIndex((l) => l.trim() === "[project]");
	if (project >= 0) {
		lines.splice(project + 1, 0, line);
		return lines.join("\n");
	}
	return `[project]\n${line}\n\n${toml}`;
}

function extension(name: string): string {
	const dot = name.lastIndexOf(".");
	return dot <= 0 ? "" : name.slice(dot).toLowerCase();
}
