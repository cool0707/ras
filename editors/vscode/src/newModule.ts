// "New standard module": creates src/<name>.ras in a RAS project and opens it.

import * as fs from "node:fs";
import * as path from "node:path";
import * as vscode from "vscode";
import { isJa, t } from "./l10n";
import { projectRoot } from "./userForm/commands";
import { moduleFileNameError, newModuleSource, sharedFolders, vbaModuleName } from "./moduleNames";

export { moduleFileNameError, newModuleSource, vbaModuleName };

/**
 * VBA names of the modules a project already has (src/**\/*.ras, the shared folders of `[[shared]]`
 * and forms/*.ras), lower-cased.
 */
function existingModuleNames(root: string): Set<string> {
	const names = new Set<string>();
	const walk = (dir: string) => {
		let entries: fs.Dirent[];
		try {
			entries = fs.readdirSync(dir, { withFileTypes: true });
		} catch {
			return;
		}
		for (const entry of entries) {
			if (entry.isDirectory()) walk(path.join(dir, entry.name));
			else if (entry.name.endsWith(".ras") && !entry.name.endsWith(".d.ras")) names.add(vbaModuleName(entry.name.slice(0, -4)).toLowerCase());
		}
	};
	walk(path.join(root, "src"));
	try {
		for (const folder of sharedFolders(fs.readFileSync(path.join(root, "ras.toml"), "utf8"))) walk(path.resolve(root, folder));
	} catch {
		// No ras.toml.
	}
	try {
		for (const file of fs.readdirSync(path.join(root, "forms"))) {
			if (file.endsWith(".form.json")) names.add(file.slice(0, -".form.json".length).toLowerCase());
		}
	} catch {
		// No forms folder.
	}
	return names;
}

/** The folder a new module goes to: the clicked folder when it is inside src/, else src/. */
function targetFolder(root: string, resource: vscode.Uri | undefined): string {
	const src = path.join(root, "src");
	if (resource?.scheme !== "file") return src;
	let dir = resource.fsPath;
	try {
		if (!fs.statSync(dir).isDirectory()) dir = path.dirname(dir);
	} catch {
		return src;
	}
	const relative = path.relative(src, dir);
	return relative === "" || (!relative.startsWith("..") && !path.isAbsolute(relative)) ? dir : src;
}

function nextName(dir: string, taken: Set<string>): string {
	for (let i = 1; ; i++) {
		const name = `module${i}`;
		if (!fs.existsSync(path.join(dir, `${name}.ras`)) && !taken.has(vbaModuleName(name).toLowerCase())) return name;
	}
}

async function newModule(resource?: vscode.Uri): Promise<void> {
	const root = await projectRoot(resource, t("モジュールを作成するプロジェクトを選んでください", "Choose the project to create the module in"));
	if (!root) {
		void vscode.window.showErrorMessage(t("フォルダーを開いてから標準モジュールを作成してください。", "Open a folder before creating a standard module."));
		return;
	}
	const dir = targetFolder(root, resource);
	const taken = existingModuleNames(root);
	const name = await vscode.window.showInputBox({
		title: t("新しい標準モジュール", "New Standard Module"),
		prompt: t(
			`${dir} に作成する .ras ファイルの名前（VBA のモジュール名はファイル名から決まります）`,
			`The name of the .ras file to create in ${dir} (the VBA module name follows from the file name)`,
		),
		value: nextName(dir, taken),
		validateInput: (value) => {
			const stem = value.trim().replace(/\.ras$/i, "");
			const error = moduleFileNameError(stem, isJa);
			if (error) return error;
			if (fs.existsSync(path.join(dir, `${stem}.ras`))) return t("同じ名前のファイルがすでにあります。", "A file with the same name already exists.");
			const vbaName = vbaModuleName(stem);
			if (taken.has(vbaName.toLowerCase())) return t(`VBA のモジュール名 ${vbaName} は、ほかのモジュールかフォームが使っています。`, `The VBA module name ${vbaName} is used by another module or form.`);
			return { message: t(`VBA のモジュール名: ${vbaName}`, `VBA module name: ${vbaName}`), severity: vscode.InputBoxValidationSeverity.Info };
		},
	});
	if (name === undefined) return;
	const stem = name.trim().replace(/\.ras$/i, "");
	const file = vscode.Uri.file(path.join(dir, `${stem}.ras`));
	await vscode.workspace.fs.createDirectory(vscode.Uri.file(dir));
	await vscode.workspace.fs.writeFile(file, Buffer.from(newModuleSource(vbaModuleName(stem), isJa), "utf8"));
	const editor = await vscode.window.showTextDocument(file);
	const end = editor.document.lineAt(editor.document.lineCount - 1).range.end;
	editor.selection = new vscode.Selection(end, end);
}

export function registerModuleCommands(): vscode.Disposable {
	return vscode.commands.registerCommand("ras.module.new", (resource?: unknown) =>
		newModule(resource instanceof vscode.Uri ? resource : undefined).catch((error) =>
			vscode.window.showErrorMessage(
				t(
					`標準モジュールを作成できませんでした: ${error instanceof Error ? error.message : String(error)}`,
					`Could not create the standard module: ${error instanceof Error ? error.message : String(error)}`,
				),
			),
		),
	);
}
