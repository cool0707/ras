import * as cp from "node:child_process";
import * as fs from "node:fs";
import * as path from "node:path";
import * as vscode from "vscode";
import { isGeneratedVba } from "./generatedVba";
import { rasEnv, t } from "./l10n";
import { isRasLanguage } from "./languages";
import type { GeneratedVbaView } from "./generatedVba";
import { errorMessage, ServerNotRunningError } from "./server";
import type { RasServer } from "./server";
import { findServerExecutable } from "./serverPath";
import { projectRoot } from "./userForm/vscode/commands";

// Every command only forwards to the server through `workspace/executeCommand`
// (spec §7.4). vscode-languageclient registers the commands a server declares
// under the server's own ids, so the palette commands use distinct `ras.client.*`
// ids and call these:
const SERVER_COMMANDS = {
	showGeneratedVba: "ras.showGeneratedVba",
	syncNow: "ras.syncNow",
	openInExcel: "ras.openInExcel",
	listMacros: "ras.listMacros",
	runMacro: "ras.runMacro",
	showForm: "ras.showForm",
	generateTest: "ras.generateTest",
} as const;

export function registerCommands(server: RasServer, vbaView: GeneratedVbaView): vscode.Disposable {
	const command = (id: string, title: string, run: (...args: unknown[]) => Promise<void>) =>
		vscode.commands.registerCommand(id, async (...args: unknown[]) => {
			try {
				await run(...args);
			} catch (error) {
				await reportFailure(title, error);
			}
		});

	return vscode.Disposable.from(
		command("ras.client.showGeneratedVba", t("生成 VBA を表示", "Show Generated VBA"), (resource) => showGeneratedVba(server, vbaView, resource)),
		command("ras.client.syncNow", t("ブックと同期", "Sync with Workbook"), () => syncNow(server)),
		command("ras.client.openInExcel", t("Excel で開く", "Open in Excel"), async () => {
			const result = await withProgress(t("RAS: Excel で開いています…", "RAS: Opening in Excel…"), () => server.execute(SERVER_COMMANDS.openInExcel));
			showResult(result, t("Excel で開きました。", "Opened in Excel."), t("Excel で開けませんでした。", "Could not open in Excel."));
		}),
		// The run lens above a function passes its macro name (`Module.Proc`).
		command("ras.client.runMacro", t("マクロを実行", "Run Macro"), (name) => runMacro(server, typeof name === "string" ? name : undefined)),
		// The run lens of a form's code-behind passes the form's name; the Designer's title bar its file.
		command("ras.client.showForm", t("フォームを Excel で実行", "Run Form in Excel"), (arg) => showForm(server, arg)),
		command("ras.userForm.debug", t("フォームをデバッグ実行", "Debug Form"), (arg) => debugForm(arg)),
		// The lens above a function passes `{ uri, name }`; from the palette, the function at the cursor.
		command("ras.client.generateTest", t("テストを生成", "Generate Test"), (arg) => generateTest(server, arg)),
		command("ras.restartServer", t("言語サーバーを再起動", "Restart Language Server"), async () => {
			if (!vscode.workspace.isTrusted) {
				void vscode.window.showInformationMessage(t("RAS 言語サーバーは、ワークスペースを信頼すると起動します。", "The RAS language server starts once the workspace is trusted."));
				return;
			}
			await server.restart();
		}),
	);
}

async function showGeneratedVba(server: RasServer, vbaView: GeneratedVbaView, resource: unknown): Promise<void> {
	const editor = findRasEditor(resource);
	if (!editor) {
		void vscode.window.showInformationMessage(t("RAS ファイル（.ras）のエディターで実行してください。", "Run this in the editor of a RAS file (.ras)."));
		return;
	}
	const result = await server.execute(SERVER_COMMANDS.showGeneratedVba, [
		server.toProtocol(editor.document.uri, editor.selection.active),
	]);
	if (result === null || result === undefined) {
		void vscode.window.showInformationMessage(t("このファイルに対応する生成 VBA はありません。", "There is no generated VBA for this file."));
		return;
	}
	if (!isGeneratedVba(result)) {
		throw new Error(t("言語サーバーから想定外の応答が返されました。", "The language server returned an unexpected response."));
	}
	await vbaView.show(editor.document.uri, result);
}

/** The answer of `ras.generateTest`: the edits of the test file of the function (spec §14.12.10). */
interface GeneratedTest {
	uri: string;
	path: string;
	created: boolean;
	edits: { range: { start: { line: number; character: number }; end: { line: number; character: number } }; newText: string }[];
	line: number;
}

function isGeneratedTest(value: unknown): value is GeneratedTest {
	const v = value as Partial<GeneratedTest> | null;
	return typeof v === "object" && v !== null && typeof v.uri === "string" && Array.isArray(v.edits) && typeof v.line === "number";
}

/** Writes the skeleton of a test of a function into its test file (`test/<module>.test.ras`) and opens it there. */
async function generateTest(server: RasServer, arg: unknown): Promise<void> {
	let params: unknown = arg;
	if (typeof arg !== "object" || arg === null || typeof (arg as { name?: unknown }).name !== "string") {
		const editor = findRasEditor(arg);
		if (!editor) {
			void vscode.window.showInformationMessage(t("テストを生成する関数のある RAS ファイル（.ras）のエディターで実行してください。", "Run this in the editor of the RAS file (.ras) with the function to generate a test for."));
			return;
		}
		params = server.toProtocol(editor.document.uri, editor.selection.active);
	}
	const result = await server.execute(SERVER_COMMANDS.generateTest, [params]);
	if (result === null || result === undefined) {
		void vscode.window.showInformationMessage(
			t(
				"テストを生成できるのは、src/ のモジュールの export された関数です。カーソルを関数の中に置いてください。",
				"Tests can be generated for the exported functions of the modules in src/. Put the cursor inside a function.",
			),
		);
		return;
	}
	if (!isGeneratedTest(result)) {
		throw new Error(t("言語サーバーから想定外の応答が返されました。", "The language server returned an unexpected response."));
	}
	const uri = vscode.Uri.parse(result.uri);
	const edit = new vscode.WorkspaceEdit();
	if (result.created) {
		// `ignoreIfExists`: a file the server did not know of is added to, not replaced.
		edit.createFile(uri, { ignoreIfExists: true });
	}
	for (const e of result.edits) {
		const range = new vscode.Range(e.range.start.line, e.range.start.character, e.range.end.line, e.range.end.character);
		edit.replace(uri, range, e.newText);
	}
	if (!(await vscode.workspace.applyEdit(edit))) {
		throw new Error(t(`${result.path} を書き換えられませんでした。`, `Could not write ${result.path}.`));
	}
	const document = await vscode.workspace.openTextDocument(uri);
	if (result.created) {
		await document.save();
	}
	const position = new vscode.Position(result.line, 0);
	await vscode.window.showTextDocument(document, {
		selection: new vscode.Range(position, position),
		preview: false,
	});
}

async function syncNow(server: RasServer): Promise<void> {
	await vscode.workspace.saveAll(false);
	const result = await withProgress(t("RAS: 同期しています…", "RAS: Syncing…"), () => server.execute(SERVER_COMMANDS.syncNow));
	if (isOffline(result)) {
		// No Excel has the workbook open: write to the workbook file instead (spec §14.9, `ras pack`).
		await packOffline();
		return;
	}
	const drifted = driftedModules(result);
	if (drifted.length === 0) {
		showResult(result, t("同期しました。", "Synced."), t("同期に失敗しました。", "Sync failed."));
		return;
	}
	// Modules edited in the VBE are left alone until the user decides (spec §14.7).
	const overwrite = t("RAS で上書き", "Overwrite with RAS");
	const choice = await vscode.window.showWarningMessage(
		t(
			`RAS: 次のモジュールは Excel（VBE）側で編集されているため、上書きしていません: ${drifted.join(", ")}`,
			`RAS: These modules were edited in Excel (VBE) and were not overwritten: ${drifted.join(", ")}`,
		),
		overwrite,
	);
	if (choice !== overwrite) {
		return;
	}
	const forced = await withProgress(t("RAS: 同期しています…", "RAS: Syncing…"), () => server.execute(SERVER_COMMANDS.syncNow, [{ overwrite: true }]));
	showResult(forced, t("同期しました。", "Synced."), t("同期に失敗しました。", "Sync failed."));
}

/** The sync failed only because no Excel has the workbook open. */
function isOffline(result: unknown): boolean {
	return typeof result === "object" && result !== null && (result as { offline?: unknown }).offline === true;
}

let packOutput: vscode.OutputChannel | undefined;

/** Runs `ras pack`: writes the generated VBA and the user forms straight into the workbook file. */
async function packOffline(overwrite = false): Promise<void> {
	const root = await projectRoot(undefined, t("書き込むプロジェクトを選んでください", "Choose the project to pack"));
	if (!root) {
		void vscode.window.showErrorMessage(t("ras.toml のあるフォルダーを開いてください。", "Open a folder that has a ras.toml."));
		return;
	}
	const exe = findServerExecutable((vscode.workspace.getConfiguration("ras").get<string>("path") ?? "").trim(), root);
	if (exe === undefined) {
		throw new Error(t("ras 実行ファイルが見つかりません。設定 ras.path を確認してください。", "The ras executable was not found. Check the setting ras.path."));
	}
	const args = ["--project", root, "pack", ...(overwrite ? ["--overwrite"] : [])];
	const output = (packOutput ??= vscode.window.createOutputChannel("RAS"));
	output.appendLine(`> ras ${args.join(" ")}`);
	const run = await withProgress(t("RAS: ブックファイルへ書き込んでいます…", "RAS: Writing to the workbook file…"), () =>
		new Promise<{ ok: boolean; stdout: string; stderr: string }>((resolve) =>
			cp.execFile(exe, args, { cwd: root, windowsHide: true, env: rasEnv() }, (error, stdout, stderr) => resolve({ ok: !error, stdout, stderr })),
		),
	);
	for (const text of [run.stdout, run.stderr]) {
		if (text.trim() !== "") output.appendLine(text.trimEnd());
	}
	if (run.ok) {
		const line = run.stdout.trim().split(/\r?\n/).pop();
		void vscode.window.showInformationMessage(
			t(
				`RAS: ${line || "ブックファイルへ書き込みました。"}（Excel は未接続のため、オフラインで書き込みました）`,
				`RAS: ${line || "Wrote to the workbook file."} (Excel is not connected, so it was written offline)`,
			),
		);
		return;
	}
	// Errors are on stderr as `error: …`; build errors come with their diagnostics.
	const errorLine = run.stderr.split(/\r?\n/).find((l) => l.startsWith("error:"))?.slice("error:".length).trim();
	const message = errorLine || t("ブックファイルへの書き込みに失敗しました（ビルド エラーがあります）。", "Could not write to the workbook file (there are build errors).");
	const overwriteAction = t("RAS で上書き", "Overwrite with RAS");
	const showOutput = t("出力を表示", "Show Output");
	const actions = !overwrite && run.stderr.includes("--overwrite") ? [overwriteAction, showOutput] : [showOutput];
	const choice = await vscode.window.showErrorMessage(`RAS: ${message}`, ...actions);
	if (choice === overwriteAction) {
		await packOffline(true);
	} else if (choice === showOutput) {
		output.show(true);
	}
}

/** Names in the `drifted` list of a sync result. */
function driftedModules(result: unknown): string[] {
	const drifted = (typeof result === "object" && result !== null ? result : {}) as { drifted?: unknown };
	return Array.isArray(drifted.drifted) ? drifted.drifted.filter((name): name is string => typeof name === "string") : [];
}

async function runMacro(server: RasServer, name: string | undefined): Promise<void> {
	// The macro runs from the saved sources, which the server syncs to the workbook first.
	await vscode.workspace.saveAll(false);
	const macro = name ?? (await pickMacro(server));
	if (macro === undefined) {
		return;
	}
	const result = await withProgress(t(`RAS: ${macro} を実行しています…`, `RAS: Running ${macro}…`), () => server.execute(SERVER_COMMANDS.runMacro, [macro]));
	showResult(result, t(`${macro} を実行しました。`, `Ran ${macro}.`), t(`${macro} の実行に失敗しました。`, `${macro} failed.`));
}

async function showForm(server: RasServer, arg: unknown): Promise<void> {
	await vscode.workspace.saveAll(false);
	const name = typeof arg === "string" ? arg : (formOf(arg) ?? (await pickForm(arg)));
	if (name === undefined) {
		return;
	}
	if (process.platform !== "win32") {
		void vscode.window.showInformationMessage(
			t(
				"RAS: Excel での実行は Windows でだけ使えます。「デバッグ実行」なら VS Code の中でフォームを表示できます。",
				"RAS: Running in Excel is available on Windows only. \"Debug\" shows the form inside VS Code.",
			),
		);
		return;
	}
	// A modal form keeps this waiting until it is closed in Excel.
	const result = await withProgress(t(`RAS: ${name} を Excel で表示しています…`, `RAS: Showing ${name} in Excel…`), () => server.execute(SERVER_COMMANDS.showForm, [name]));
	showResult(result, t(`${name} を閉じました。`, `${name} was closed.`), t(`${name} を表示できませんでした。`, `Could not show ${name}.`));
}

async function debugForm(arg: unknown): Promise<void> {
	const name = formOf(arg) ?? (await pickForm(arg));
	if (name === undefined) {
		return;
	}
	const uri = arg instanceof vscode.Uri ? arg : undefined;
	await vscode.commands.executeCommand("ras.debug.start", { entry: `${name}.show`, uri });
}

/** The form a file belongs to: `forms/<Name>.form.json` or `forms/<Name>.ras`. */
function formOf(arg: unknown): string | undefined {
	const uri = arg instanceof vscode.Uri ? arg : activeTabUri();
	if (uri === undefined) {
		return undefined;
	}
	const base = path.basename(uri.path);
	const match = /^(.+)\.form\.json$/i.exec(base) ?? (path.basename(path.dirname(uri.path)) === "forms" ? /^(.+)\.ras$/i.exec(base) : null);
	return match?.[1];
}

function activeTabUri(): vscode.Uri | undefined {
	const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
	if (input instanceof vscode.TabInputCustom || input instanceof vscode.TabInputText) {
		return input.uri;
	}
	return vscode.window.activeTextEditor?.document.uri;
}

async function pickForm(arg: unknown): Promise<string | undefined> {
	const root = await projectRoot(arg instanceof vscode.Uri ? arg : undefined, t("プロジェクトを選んでください", "Choose a project"));
	const dir = root === undefined ? undefined : path.join(root, "forms");
	const forms = dir !== undefined && fs.existsSync(dir) ? fs.readdirSync(dir).filter((f) => f.endsWith(".form.json")).map((f) => f.slice(0, -".form.json".length)) : [];
	if (forms.length === 0) {
		void vscode.window.showInformationMessage(t("ユーザーフォームがありません（forms/<名前>.form.json）。", "There are no user forms (forms/<name>.form.json)."));
		return undefined;
	}
	return forms.length === 1 ? forms[0] : vscode.window.showQuickPick(forms, { title: t("RAS: ユーザーフォーム", "RAS: User Forms"), placeHolder: t("実行するフォームを選んでください", "Choose the form to run") });
}

async function pickMacro(server: RasServer): Promise<string | undefined> {
	const listed = await server.execute(SERVER_COMMANDS.listMacros);
	const macros = Array.isArray(listed) ? listed.filter((name): name is string => typeof name === "string") : [];
	if (macros.length === 0) {
		void vscode.window.showInformationMessage(t("実行できるマクロがありません。", "There are no macros to run."));
		return undefined;
	}
	return vscode.window.showQuickPick(macros, { title: t("RAS: マクロを実行", "RAS: Run Macro"), placeHolder: t("実行するマクロを選んでください", "Choose the macro to run") });
}

/** The RAS editor a command applies to: the one a menu was invoked on, else the active one. */
function findRasEditor(resource: unknown): vscode.TextEditor | undefined {
	const active = vscode.window.activeTextEditor;
	const candidates = resource instanceof vscode.Uri
		? [active, ...vscode.window.visibleTextEditors].filter((editor) => editor?.document.uri.toString() === resource.toString())
		: [active];
	return candidates.find((editor) => editor !== undefined && isRasLanguage(editor.document.languageId));
}

/** Shows the `{ ok, message }` result of a server command. */
function showResult(result: unknown, succeeded: string, failed: string): void {
	const { ok, message } = (typeof result === "object" && result !== null ? result : {}) as { ok?: unknown; message?: unknown };
	const text = typeof message === "string" && message !== "" ? message : undefined;
	if (ok === false) {
		void vscode.window.showErrorMessage(text ?? failed);
	} else {
		void vscode.window.showInformationMessage(text ?? succeeded);
	}
}

function withProgress<T>(title: string, task: () => Promise<T>): Thenable<T> {
	return vscode.window.withProgress({ location: vscode.ProgressLocation.Window, title }, task);
}

async function reportFailure(title: string, error: unknown): Promise<void> {
	if (error instanceof ServerNotRunningError) {
		const restart = t("再起動", "Restart");
		const choice = await vscode.window.showWarningMessage(error.message, restart);
		if (choice === restart) {
			await vscode.commands.executeCommand("ras.restartServer");
		}
		return;
	}
	void vscode.window.showErrorMessage(t(`RAS「${title}」に失敗しました: ${errorMessage(error)}`, `RAS: '${title}' failed: ${errorMessage(error)}`));
}
