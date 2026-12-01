// What `ras test --list --reporter json` and `ras test --reporter json` print (spec §14.12), read
// for the Test Explorer (`testing.ts`). Kept free of `vscode` so that it can be tested on its own.

/** A `describe` or a `test` of `ras test --list --reporter json`. */
export interface ListedNode {
	type: "describe" | "test";
	name: string;
	line: number;
	column: number;
	mode?: "skip" | "only" | "todo";
	/** `test.each` whose cases are decided at run time. */
	each?: boolean;
	children?: ListedNode[];
}

/** A test file of `ras test --list --reporter json`. */
export interface ListedFile {
	/** Relative to the project root, with `/`. */
	file: string;
	tests: ListedNode[];
}

/** Where a failure happened (`file` relative to the project root, unless it lies outside of it). */
export interface FailureLocation {
	file: string;
	line: number;
	column?: number;
}

/** The `failure` of a test result. */
export interface Failure {
	kind?: "expect" | "error" | "timeout" | "hook";
	matcher?: string;
	message?: string;
	expected?: string | null;
	actual?: string | null;
	code?: number;
	description?: string;
	hook?: string;
	location?: FailureLocation | null;
}

/** One line of `ras test --reporter json`. */
export type TestEvent =
	| { type: "file"; file: string }
	| {
			type: "test";
			file: string;
			name: string[];
			line: number;
			status: "passed" | "failed" | "skipped" | "todo";
			durationMs?: number;
			failure?: Failure;
			printed?: string[];
			warnings?: string[];
			workbook?: string | string[];
	  }
	| { type: "error"; file: string; message: string }
	/** With `--inspect-brk`: the test file's process waits for a debugger at `url`. */
	| { type: "inspector"; file: string; url: string; pid: number }
	| { type: "summary"; tests: number; passed: number; failed: number; skipped: number; todo: number; durationMs: number };

/** The files of `ras test --list --reporter json`; undefined when the text is not that. */
export function parseList(text: string): ListedFile[] | undefined {
	try {
		const value = JSON.parse(text) as { files?: unknown };
		if (typeof value !== "object" || value === null || !Array.isArray(value.files)) {
			return undefined;
		}
		return value.files.filter((f): f is ListedFile => typeof f === "object" && f !== null && typeof f.file === "string" && Array.isArray(f.tests));
	} catch {
		return undefined;
	}
}

/** One line of `ras test --reporter json`; undefined for anything else. */
export function parseEvent(line: string): TestEvent | undefined {
	const text = line.trim();
	if (!text.startsWith("{")) {
		return undefined;
	}
	try {
		const value = JSON.parse(text) as { type?: unknown };
		return typeof value === "object" && value !== null && typeof value.type === "string" ? (value as TestEvent) : undefined;
	} catch {
		return undefined;
	}
}

/** Splits a stream into lines: feed it the chunks, it calls `onLine` with each complete line. */
export class LineSplitter {
	private pending = "";

	constructor(private readonly onLine: (line: string) => void) {}

	push(chunk: string): void {
		this.pending += chunk;
		let at: number;
		while ((at = this.pending.indexOf("\n")) >= 0) {
			const line = this.pending.slice(0, at).replace(/\r$/, "");
			this.pending = this.pending.slice(at + 1);
			this.onLine(line);
		}
	}

	end(): void {
		if (this.pending !== "") {
			const line = this.pending;
			this.pending = "";
			this.onLine(line);
		}
	}
}

/**
 * The lines of a failure as `ras test` prints them, the location excepted (the Test Explorer
 * shows it as a link). `ja` picks the language of the words added here.
 */
export function failureLines(failure: Failure, ja: boolean): string[] {
	const L = (j: string, e: string) => (ja ? j : e);
	let head: string;
	switch (failure.kind) {
		case "expect":
			head = `${failure.matcher ?? "expect"}: ${failure.message ?? ""}`;
			break;
		case "timeout":
			head = failure.description ?? L("タイムアウトしました", "timed out");
			break;
		case "hook": {
			const what =
				failure.code !== undefined && failure.description !== undefined
					? L(`実行時エラー ${failure.code}: ${failure.description}`, `run-time error ${failure.code}: ${failure.description}`)
					: (failure.message ?? "");
			const hook = failure.hook ?? L("フック", "hook");
			head = L(`${hook} が失敗しました: ${what}`, `${hook} failed: ${what}`);
			break;
		}
		default:
			head =
				failure.code !== undefined && failure.code !== null
					? L(`実行時エラー ${failure.code}: ${failure.description ?? ""}`, `Run-time error ${failure.code}: ${failure.description ?? ""}`)
					: (failure.description ?? "");
	}
	return head.split(/\r?\n/);
}

/** The value `-t` takes to select the test or the `describe` of `names` (`ras test` joins them with ` > `). */
export function nameFilter(names: readonly string[]): string {
	return names.join(" > ");
}

/**
 * Whether the result of `result` belongs to what was asked for with `scope`: the test itself, or
 * a test inside the `describe` (`-t` matches substrings, so it can select more than was asked for).
 */
export function inScope(scope: readonly string[], result: readonly string[]): boolean {
	return scope.length <= result.length && scope.every((name, i) => result[i] === name);
}

/** The workbooks a test result saved (spec §14.12.8): `workbook` is one path or several. */
export function workbookFiles(workbook: string | readonly string[] | undefined): string[] {
	if (workbook === undefined) {
		return [];
	}
	return (typeof workbook === "string" ? [workbook] : [...workbook]).filter((f) => typeof f === "string" && f !== "");
}

/** The name `ras test` saves a test's workbooks under: its full name, made fit for a file name. */
export function workbookBase(names: readonly string[]): string {
	return nameFilter(names).replace(/[\\/:*?"<>|\x00-\x1f]/g, "_").slice(0, 150);
}

/** The file name of a path with `/` or `\`. */
function baseName(file: string): string {
	return file.slice(Math.max(file.lastIndexOf("/"), file.lastIndexOf("\\")) + 1);
}

/**
 * What a workbook `ras test` saved for the test `names` is: the project's workbook
 * (`<base>.xlsx`), or another workbook the test opened (`<base> - <name>.xlsx`, `name` is `<name>.xlsx`).
 */
export function workbookLabel(file: string, names: readonly string[]): { project: boolean; name: string } {
	const name = baseName(file);
	const base = workbookBase(names);
	const dot = name.lastIndexOf(".");
	if ((dot > 0 ? name.slice(0, dot) : name) === base) {
		return { project: true, name };
	}
	const prefix = `${base} - `;
	return { project: false, name: name.startsWith(prefix) ? name.slice(prefix.length) : name };
}

/**
 * The copy of a saved workbook as it was when the test started (after `beforeAll`): `ras test`
 * puts it in `.start/` next to it, under the same name. It may not be there (a workbook the test
 * opened, an older `ras`).
 */
export function startWorkbook(file: string): string {
	const name = baseName(file);
	return `${file.slice(0, file.length - name.length)}.start/${name}`;
}
