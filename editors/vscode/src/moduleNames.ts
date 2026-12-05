// Names and text of a new standard module, shared by the extension (newModule.ts) and the
// playground (web/src/main.ts). No VS Code API here.

/**
 * The VBA name of the module a source file becomes (mirrors `vba_module_name`
 * in ras-compiler: `str_util` → `StrUtil`, `1st` → `Mod1st`; reserved words
 * are not checked here).
 */
export function vbaModuleName(stem: string): string {
	let out = "";
	let upper = true;
	for (const c of stem) {
		if (c === "_" || c === "-" || c === "." || c === " ") {
			upper = true;
			continue;
		}
		out += upper ? c.toUpperCase() : c;
		upper = false;
	}
	if (out === "" || /^[0-9]/.test(out)) out = `Mod${out}`;
	return [...out].slice(0, 31).join("");
}

/** A file name usable for a module (without `.ras`); `ja`: the message in Japanese. */
export function moduleFileNameError(name: string, ja = true): string | undefined {
	if (name === "") return ja ? "名前を入力してください。" : "Enter a name.";
	if (!/^[A-Za-z0-9_-]+$/.test(name)) return ja ? "英数字と _ - だけからなる名前を入力してください。" : "Enter a name made of letters, digits, _ and - only.";
	if (vbaModuleName(name).toLowerCase() === "vba") return ja ? "この名前は使えません。" : "This name cannot be used.";
	return undefined;
}

/** The text of a new standard module; `ja`: its comments in Japanese. */
export function newModuleSource(vbaName: string, ja = true): string {
	if (!ja) {
		return [
			`// Standard module ${vbaName}. Functions marked \`export\` can be called from other modules.`,
			"// An `export`ed function without arguments or a return value can be run as an Excel macro.",
			"",
			"",
		].join("\n");
	}
	return [
		`// 標準モジュール ${vbaName}。\`export\` した関数はほかのモジュールから呼び出せます。`,
		"// 引数なし・戻り値なしで `export` した関数は、Excel のマクロとして実行できます。",
		"",
		"",
	].join("\n");
}

/**
 * The folders of `[[shared]]` in the text of a ras.toml (spec §15.2.1), as written there
 * (`../common`). Only what the extension needs: the `path` of each `[[shared]]` table.
 */
export function sharedFolders(toml: string): string[] {
	const out: string[] = [];
	let inShared = false;
	for (const raw of toml.split(/\r?\n/)) {
		const line = raw.trim();
		if (line.startsWith("[")) {
			inShared = /^\[\[\s*shared\s*\]\]\s*(#.*)?$/.test(line);
			continue;
		}
		if (!inShared) continue;
		const m = /^path\s*=\s*(?:"((?:[^"\\]|\\.)*)"|'([^']*)')/.exec(line);
		if (m) out.push(m[2] ?? m[1].replace(/\\(["\\])/g, "$1"));
	}
	return out;
}
