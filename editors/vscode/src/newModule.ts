// "New standard module": creates src/<name>.ras in a RAS project and opens it.

import * as fs from "node:fs";
import * as path from "node:path";
import * as vscode from "vscode";
import { isJa, t } from "./l10n";
import { newModuleSource } from "./moduleNames";
import type { RasServer } from "./server";
import { projectRoot } from "./userForm/vscode/commands";

/** What a new standard module `<stem>.ras` would be, as the server finds it (`ras.newModuleName`). */
interface NewModuleName {
	vbaName: string;
	/** Why it cannot be made; null when it can. */
	error: string | null;
}

/** The server's answer; undefined when the server is not running or has no project (the name is not checked then). */
async function checkName(server: RasServer, stem: string): Promise<NewModuleName | undefined> {
	try {
		return ((await server.execute("ras.newModuleName", [{ stem }])) as NewModuleName | null) ?? undefined;
	} catch {
		return undefined;
	}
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

async function nextName(server: RasServer, dir: string): Promise<string> {
	for (let i = 1; ; i++) {
		const name = `module${i}`;
		if (fs.existsSync(path.join(dir, `${name}.ras`))) continue;
		if (!(await checkName(server, name))?.error) return name;
	}
}

async function newModule(server: RasServer, resource?: vscode.Uri): Promise<void> {
	const root = await projectRoot(resource, t("モジュールを作成するプロジェクトを選んでください", "Choose the project to create the module in"));
	if (!root) {
		void vscode.window.showErrorMessage(t("フォルダーを開いてから標準モジュールを作成してください。", "Open a folder before creating a standard module."));
		return;
	}
	const dir = targetFolder(root, resource);
	const name = await vscode.window.showInputBox({
		title: t("新しい標準モジュール", "New Standard Module"),
		prompt: t(
			`${dir} に作成する .ras ファイルの名前（VBA のモジュール名はファイル名から決まります）`,
			`The name of the .ras file to create in ${dir} (the VBA module name follows from the file name)`,
		),
		value: await nextName(server, dir),
		validateInput: async (value) => {
			const stem = value.trim().replace(/\.ras$/i, "");
			if (fs.existsSync(path.join(dir, `${stem}.ras`))) return t("同じ名前のファイルがすでにあります。", "A file with the same name already exists.");
			const checked = await checkName(server, stem);
			if (!checked) return stem === "" ? t("名前を入力してください。", "Enter a name.") : undefined;
			if (checked.error) return checked.error;
			return { message: t(`VBA のモジュール名: ${checked.vbaName}`, `VBA module name: ${checked.vbaName}`), severity: vscode.InputBoxValidationSeverity.Info };
		},
	});
	if (name === undefined) return;
	const stem = name.trim().replace(/\.ras$/i, "");
	const file = vscode.Uri.file(path.join(dir, `${stem}.ras`));
	await vscode.workspace.fs.createDirectory(vscode.Uri.file(dir));
	await vscode.workspace.fs.writeFile(file, Buffer.from(newModuleSource((await checkName(server, stem))?.vbaName ?? stem, isJa), "utf8"));
	const editor = await vscode.window.showTextDocument(file);
	const end = editor.document.lineAt(editor.document.lineCount - 1).range.end;
	editor.selection = new vscode.Selection(end, end);
}

export function registerModuleCommands(server: RasServer): vscode.Disposable {
	return vscode.commands.registerCommand("ras.module.new", (resource?: unknown) =>
		newModule(server, resource instanceof vscode.Uri ? resource : undefined).catch((error) =>
			vscode.window.showErrorMessage(
				t(
					`標準モジュールを作成できませんでした: ${error instanceof Error ? error.message : String(error)}`,
					`Could not create the standard module: ${error instanceof Error ? error.message : String(error)}`,
				),
			),
		),
	);
}
