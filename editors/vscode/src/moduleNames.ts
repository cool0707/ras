// The text of a new standard module, shared by the extension (newModule.ts) and the
// playground (web/src/main.ts). Its name is the compiler's to check (`ras_compiler::new_module`).
// No VS Code API here.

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
