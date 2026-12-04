import * as cp from "node:child_process";
import * as fs from "node:fs";
import * as path from "node:path";
import * as vscode from "vscode";
import { hoverExpression } from "./debugHover";
import { showRunResult } from "./sheetView";
import { FormHost } from "./formRunner/host";
import { debugExcelMode } from "./runTarget";
import { rasEnv, t } from "./l10n";
import { RAS_LANGUAGES } from "./languages";
import { findServerExecutable } from "./serverPath";

// Debugging (spec §14.10). `ras build --target js` turns the project into JavaScript with
// source maps; that JavaScript runs in a Node process and reaches Excel through the
// `ras_com` addon. Without Excel (macOS, Linux, or `excel: "standIn"`), it works on the
// project's workbook through the `ras_book` addon instead (spec §14.10.8). The debugger itself
// is VS Code's built-in JavaScript debugger: this file only builds, starts the process and
// hands its inspector port over.
//
// The process is VS Code's own runtime in Node mode (`ELECTRON_RUN_AS_NODE`), so no
// separate Node installation is needed. The built-in debugger's `launch` request cannot
// be used for that — it removes `ELECTRON_RUN_AS_NODE` from the environment — hence the
// process is started here and the debugger attaches to it.

const DEBUG_TYPE = "ras";

interface RasDebugConfiguration extends vscode.DebugConfiguration {
	/** Function to run: `Module.proc` or just `proc`. Asked for when omitted. */
	entry?: string;
	/** Project folder (the one with ras.toml). Defaults to the workspace folder. */
	project?: string;
	/** Node executable to run the program with. Defaults to VS Code's own runtime. */
	runtimeExecutable?: string;
	/** Path of the `ras_com` addon. Defaults to the one shipped with the extension. */
	comAddon?: string;
	/** Module that stands in for Excel (for tests on machines without Excel). */
	mockHost?: string;
	/**
	 * What the program works on: `auto` (Excel over COM on Windows, the stand-in elsewhere),
	 * `excel` (Excel only) or `standIn` (the project's workbook through `ras_book`, without Excel).
	 */
	excel?: "auto" | "excel" | "standIn";
	/** Path of the `ras_book` addon. Defaults to the one shipped with the extension. */
	bookAddon?: string;
	/** What to do when Excel shows a dialog while the program waits for it. */
	dialogs?: "notify" | "dismiss" | "off";
	stopOnEntry?: boolean;
}

interface DebugManifest {
	entries: string[];
	/** User forms of the project; their panels are drawn by a FormHost (spec §14.10.7). */
	forms?: string[];
}

/** Processes started for debug sessions, by the id stored in the attach configuration. */
const running = new Map<string, cp.ChildProcess>();
/** The forms of those processes. */
const formHosts = new Map<string, FormHost>();
let nextId = 1;
let output: vscode.OutputChannel | undefined;

export function channel(): vscode.OutputChannel {
	output ??= vscode.window.createOutputChannel("RAS Debug");
	return output;
}

export function registerDebugging(context: vscode.ExtensionContext): vscode.Disposable {
	return vscode.Disposable.from(
		vscode.debug.registerDebugConfigurationProvider(DEBUG_TYPE, new RasDebugConfigurationProvider(context)),
		vscode.languages.registerEvaluatableExpressionProvider([...RAS_LANGUAGES], {
			provideEvaluatableExpression(document, position) {
				const hover = hoverExpression(document.lineAt(position.line).text, position.character);
				if (hover === undefined) {
					return undefined;
				}
				const range = new vscode.Range(position.line, hover.start, position.line, hover.end);
				return new vscode.EvaluatableExpression(range, hover.expression);
			},
		}),
		vscode.debug.onDidTerminateDebugSession((session) => {
			const id = session.configuration.__rasProcess as string | undefined;
			const child = id === undefined ? undefined : running.get(id);
			if (id !== undefined && child !== undefined) {
				running.delete(id);
				child.kill();
			}
			if (id !== undefined) {
				formHosts.get(id)?.dispose();
				formHosts.delete(id);
			}
		}),
		// The debug lens above a function passes `{ entry, uri }`; the palette and the title bar pass nothing.
		// `ras.run.start` passes `{ noDebug: true }` second, to run the same way without the debugger.
		vscode.commands.registerCommand("ras.debug.start", async (arg?: unknown, options?: { noDebug?: boolean }) => {
			const { entry, uri } = startArgument(arg);
			const folder = (uri && vscode.workspace.getWorkspaceFolder(uri)) ?? projectFolder(undefined);
			const config: RasDebugConfiguration = { type: DEBUG_TYPE, request: "launch", name: entry ? `RAS: ${entry}` : t("RAS: デバッグ", "RAS: Debug") };
			if (entry) {
				config.entry = entry;
			}
			if (uri?.scheme === "file") {
				config.project = path.dirname(uri.fsPath);
			}
			await vscode.debug.startDebugging(folder, config, { noDebug: options?.noDebug === true });
		}),
		new vscode.Disposable(() => {
			for (const child of running.values()) {
				child.kill();
			}
			running.clear();
			for (const host of formHosts.values()) {
				host.dispose();
			}
			formHosts.clear();
			output?.dispose();
		}),
	);
}

function startArgument(arg: unknown): { entry?: string; uri?: vscode.Uri } {
	if (typeof arg !== "object" || arg === null) {
		return {};
	}
	const { entry, uri } = arg as { entry?: unknown; uri?: unknown };
	return {
		entry: typeof entry === "string" && entry !== "" ? entry : undefined,
		uri: uri instanceof vscode.Uri ? uri : typeof uri === "string" && uri !== "" ? vscode.Uri.parse(uri) : undefined,
	};
}

function projectFolder(folder: vscode.WorkspaceFolder | undefined): vscode.WorkspaceFolder | undefined {
	if (folder !== undefined) {
		return folder;
	}
	const active = vscode.window.activeTextEditor?.document.uri;
	return (active && vscode.workspace.getWorkspaceFolder(active)) ?? vscode.workspace.workspaceFolders?.[0];
}

/** Walks up from `start` to the directory that holds ras.toml. */
function findProjectRoot(start: string): string | undefined {
	let dir = start;
	for (;;) {
		if (fs.existsSync(path.join(dir, "ras.toml"))) {
			return dir;
		}
		const parent = path.dirname(dir);
		if (parent === dir) {
			return undefined;
		}
		dir = parent;
	}
}

class RasDebugConfigurationProvider implements vscode.DebugConfigurationProvider {
	constructor(private readonly context: vscode.ExtensionContext) {}

	provideDebugConfigurations(): vscode.DebugConfiguration[] {
		return [{ type: DEBUG_TYPE, request: "launch", name: t("RAS: デバッグ", "RAS: Debug") }];
	}

	// The configuration is replaced by one of type `node` here, in the first resolution
	// phase: only there does VS Code activate and consult the debugger of the new type.
	async resolveDebugConfiguration(folder: vscode.WorkspaceFolder | undefined, config: RasDebugConfiguration): Promise<vscode.DebugConfiguration | undefined> {
		try {
			// Variables are substituted after this phase, so the common one is handled here.
			const base = projectFolder(folder)?.uri.fsPath;
			for (const key of ["project", "runtimeExecutable", "comAddon", "mockHost", "bookAddon"] as const) {
				const value = config[key];
				if (typeof value === "string" && base !== undefined) {
					config[key] = value.replace(/\$\{workspaceFolder\}/g, base);
				}
			}
			return await this.resolve(folder, config);
		} catch (error) {
			void vscode.window.showErrorMessage(t(`RAS: デバッグを開始できません。${errorText(error)}`, `RAS: Cannot start debugging. ${errorText(error)}`));
			return undefined;
		}
	}

	private async resolve(folder: vscode.WorkspaceFolder | undefined, config: RasDebugConfiguration): Promise<vscode.DebugConfiguration | undefined> {
		if (!vscode.workspace.isTrusted) {
			throw new Error(t("ワークスペースを信頼するまで、プログラムは実行できません。", "The program cannot run until the workspace is trusted."));
		}
		// F5 without a launch.json arrives as an empty configuration.
		if (!config.type) {
			config.type = DEBUG_TYPE;
			config.request = "launch";
			config.name = t("RAS: デバッグ", "RAS: Debug");
		}
		const base = projectFolder(folder)?.uri.fsPath;
		const activeFile = vscode.window.activeTextEditor?.document.uri;
		const start = config.project ? path.resolve(base ?? process.cwd(), config.project) : activeFile?.scheme === "file" ? path.dirname(activeFile.fsPath) : base;
		const root = (start && findProjectRoot(start)) ?? (base && findProjectRoot(base));
		if (root === undefined) {
			throw new Error(t("ras.toml が見つかりません。RAS プロジェクトのフォルダーを開いてください。", "ras.toml was not found. Open the folder of a RAS project."));
		}

		await vscode.workspace.saveAll(false);
		await build(root);
		const debugDir = path.join(root, "build", "debug");
		const manifest = JSON.parse(fs.readFileSync(path.join(debugDir, "ras-debug.json"), "utf8")) as DebugManifest;
		const entry = config.entry ?? (await pickEntry(manifest.entries, manifest.forms ?? []));
		if (entry === undefined) {
			return undefined;
		}

		// launch.json, then the run target of the status bar (`ras.run.target`), then the setting.
		const mode = config.excel || debugExcelMode() || setting("debug.excel") || "auto";
		const addon = mode === "standIn" ? undefined : comAddon(this.context, config);
		const book = mode === "excel" ? undefined : bookAddon(this.context, config);
		if (process.platform === "win32" && mode !== "standIn" && addon === undefined && !config.mockHost) {
			void vscode.window.showWarningMessage(
				book === undefined
					? t(
							"RAS: Excel に接続するためのファイルが見つかりません。Excel を操作する箇所でエラーになります。設定 ras.debug.comAddon で場所を指定できます。",
							"RAS: The file that connects to Excel was not found. Code that works on Excel will fail. Its location can be set with the setting ras.debug.comAddon.",
						)
					: t(
							"RAS: Excel に接続するためのファイルが見つからないため、Excel を使わずに RAS 上で実行します。設定 ras.debug.comAddon で場所を指定できます。",
							"RAS: The file that connects to Excel was not found, so the program runs on RAS, without Excel. Its location can be set with the setting ras.debug.comAddon.",
						),
			);
		}
		if (addon === undefined && book === undefined && mode !== "excel" && !config.mockHost) {
			void vscode.window.showWarningMessage(
				t(
					"RAS: RAS 上で実行するときにブックを読み書きするためのファイルが見つかりません。Excel を操作する箇所でエラーになります。設定 ras.debug.bookAddon で場所を指定できます。",
					"RAS: The file that reads and writes workbooks when running on RAS was not found. Code that works on Excel will fail. Its location can be set with the setting ras.debug.bookAddon.",
				),
			);
		}
		// RAS_LANG: the run time reports errors in the display language.
		const env: NodeJS.ProcessEnv = { ...rasEnv(), ELECTRON_RUN_AS_NODE: "1" };
		// Left over from VS Code's own processes; they must not reach the debuggee.
		delete env.NODE_OPTIONS;
		delete env.VSCODE_INSPECTOR_OPTIONS;
		delete env.RAS_COM_ADDON;
		delete env.RAS_BOOK_ADDON;
		if (addon !== undefined) {
			env.RAS_COM_ADDON = addon;
		}
		if (book !== undefined) {
			env.RAS_BOOK_ADDON = book;
		}
		if (config.mockHost) {
			env.RAS_MOCK_HOST = path.resolve(root, config.mockHost);
		}
		// The answers of the program's own dialogs and the replacements of hand-written VBA
		// and COM objects (the same as the options of `ras run`).
		delete env.RAS_ANSWERS;
		if (config.answers && typeof config.answers === "object") {
			const a = config.answers;
			env.RAS_ANSWERS = JSON.stringify({
				msgbox: a.msgBox ?? [],
				inputbox: a.inputBox ?? [],
				openfile: a.openFile ?? [],
				savefile: a.saveFile ?? [],
				dialog: a.dialog ?? [],
				run: a.run ?? {},
				createObject: a.createObject ?? {},
			});
		}
		const dialogs = config.dialogs || setting("debug.dialogs");
		if (dialogs) {
			env.RAS_DIALOGS = dialogs;
		}
		// The forms are drawn in panels of VS Code; the program connects to them when it shows one.
		const formHost = (manifest.forms ?? []).length > 0 ? await FormHost.start(this.context, root) : undefined;
		if (formHost !== undefined) {
			env.RAS_FORM_HOST = String(formHost.port);
		}
		// On the stand-in for Excel, the workbooks the run changed are shown when it ends.
		const standIn = addon === undefined && book !== undefined && !config.mockHost;
		const started = Date.now();
		const showResult = () => {
			if (standIn) void showRunResult(root, started).catch(() => undefined);
		};
		const runtime = config.runtimeExecutable || setting("debug.runtimeExecutable") || process.execPath;
		const main = path.join(debugDir, "ras-main.js");
		const out = channel();
		out.appendLine(`> ${entry}`);

		if (config.noDebug) {
			const child = cp.spawn(runtime, ["--enable-source-maps", main, entry], { cwd: root, env });
			child.stdout.on("data", (data: Buffer) => out.append(data.toString()));
			child.stderr.on("data", (data: Buffer) => {
				const text = data.toString();
				out.append(text);
				text.split(/\r?\n/).forEach(notifyDialog);
			});
			child.on("exit", (code) => {
				out.appendLine(t(`（終了コード ${code ?? "?"}）`, `(exit code ${code ?? "?"})`));
				formHost?.dispose();
				showResult();
			});
			out.show(true);
			return undefined;
		}

		// `stopOnEntry`: the program pauses at the first statement of the entry point, in its .ras
		// (the `debugger;` the debug build puts there, spec §14.10.9).
		if (config.stopOnEntry) {
			env.RAS_BREAK_ON_ENTRY = "1";
		}
		const child = cp.spawn(runtime, ["--enable-source-maps", "--inspect-brk=127.0.0.1:0", main, entry], { cwd: root, env });
		let port: number;
		try {
			port = await inspectorPort(child, out);
		} catch (error) {
			formHost?.dispose();
			throw error;
		}
		const id = String(nextId++);
		running.set(id, child);
		if (formHost !== undefined) {
			formHosts.set(id, formHost);
		}
		child.on("exit", () => {
			running.delete(id);
			formHosts.get(id)?.dispose();
			formHosts.delete(id);
			showResult();
		});

		return {
			...attachConfiguration(config.name, root, debugDir, ["ras-main.js"]),
			address: "127.0.0.1",
			port,
			// The process waits at its first line until the breakpoints are in place.
			continueOnAttach: true,
			__rasProcess: id,
		};
	}
}

/**
 * The configuration of VS Code's JavaScript debugger attaching to a process that runs the
 * JavaScript build in `outDir` (`build/debug/`, or `build/test/` for the tests): the `.ras`
 * sources through the source maps, with the run time's own files skipped.
 */
export function attachConfiguration(name: string, root: string, outDir: string, mains: string[]): vscode.DebugConfiguration {
	const dir = outDir.replace(/\\/g, "/");
	return {
		type: "node",
		request: "attach",
		name,
		sourceMaps: true,
		outFiles: [`${dir}/**/*.js`],
		resolveSourceMapLocations: [`${root.replace(/\\/g, "/")}/**`],
		skipFiles: ["<node_internals>/**", ...["ras-runtime.js", "ras-forms.js", "ras-excel.js", ...mains].map((file) => `${dir}/${file}`)],
		smartStep: true,
		// COM objects show their properties and class instead of the addon's methods (runtime `debugProperties`).
		customPropertiesGenerator: "function () { return typeof $rasDebugProperties === 'function' ? $rasDebugProperties(this) : this; }",
		customDescriptionGenerator:
			"function (fallback) { return typeof $rasDebugDescription === 'function' ? $rasDebugDescription(this, fallback) : fallback; }",
		cwd: root,
	};
}

function errorText(error: unknown): string {
	return error instanceof Error ? error.message : String(error);
}

function setting(name: string): string {
	return (vscode.workspace.getConfiguration("ras").get<string>(name) ?? "").trim();
}

function rasExecutable(root: string): string {
	const exe = findServerExecutable(setting("path"), root);
	if (exe === undefined) {
		throw new Error(t("ras 実行ファイルが見つかりません。設定 ras.path を確認してください。", "The ras executable was not found. Check the setting ras.path."));
	}
	return exe;
}

/** Runs `ras build --target js`; rejects with the compiler's messages when it fails. */
export function build(root: string): Promise<void> {
	const exe = rasExecutable(root);
	return new Promise((resolve, reject) => {
		cp.execFile(exe, ["--project", root, "build", "--target", "js"], { cwd: root, windowsHide: true, env: rasEnv() }, (error, stdout, stderr) => {
			const out = channel();
			if (stderr.trim() !== "") {
				out.appendLine(stderr.trimEnd());
			}
			if (error) {
				out.show(true);
				reject(new Error(t("ビルドに失敗しました（「出力」パネルの RAS Debug を確認してください）。", "The build failed (see RAS Debug in the Output panel).")));
			} else {
				out.appendLine(stdout.trimEnd());
				resolve();
			}
		});
	});
}

async function pickEntry(entries: string[], forms: string[]): Promise<string | undefined> {
	if (entries.length === 0) {
		throw new Error(t("実行できる関数がありません。引数なしの関数か、トップレベルの文が必要です。", "There is no function to run. A function without arguments, or top-level statements, is needed."));
	}
	if (entries.length === 1) {
		return entries[0];
	}
	const isForm = (entry: string) => forms.some((form) => entry.toLowerCase() === `${form.toLowerCase()}.show`);
	const items = entries.map((entry) => ({ label: entry, description: isForm(entry) ? t("ユーザーフォームを表示", "Shows the user form") : undefined }));
	const picked = await vscode.window.showQuickPick(items, { title: t("RAS: デバッグする関数", "RAS: Function to Debug"), placeHolder: t("実行する関数かフォームを選んでください", "Choose the function or form to run") });
	return picked?.label;
}

/**
 * What the run mode of the sheet panel runs the program with (the stand-in for Excel, spec
 * §14.10.8): the `ras_book` addon, the runtime, and the environment of a debug run without COM.
 */
export function standInRun(context: vscode.ExtensionContext): { runtime: string; env: NodeJS.ProcessEnv; book: string | undefined } {
	const book = bookAddon(context);
	// RAS_LANG: the run time reports errors in the display language.
	const env: NodeJS.ProcessEnv = { ...rasEnv(), ELECTRON_RUN_AS_NODE: "1" };
	for (const key of ["NODE_OPTIONS", "VSCODE_INSPECTOR_OPTIONS", "RAS_COM_ADDON", "RAS_BOOK_ADDON", "RAS_ANSWERS", "RAS_RUN_REPORT", "RAS_MOCK_HOST", "RAS_ENTRY"]) {
		delete env[key];
	}
	if (book !== undefined) {
		env.RAS_BOOK_ADDON = book;
	}
	return { runtime: setting("debug.runtimeExecutable") || process.execPath, env, book };
}

/** The `ras_com` addon: explicit path, the one shipped with the extension, or one next to `ras`. */
function comAddon(context: vscode.ExtensionContext, config: RasDebugConfiguration): string | undefined {
	const explicit = config.comAddon || setting("debug.comAddon");
	if (explicit) {
		return path.resolve(explicit);
	}
	if (process.platform !== "win32") {
		return undefined;
	}
	const candidates = [path.join(context.extensionPath, "bin", `win32-${process.arch}`, "ras_com.node")];
	const ras = findServerExecutable(setting("path"), undefined);
	if (ras !== undefined) {
		candidates.push(path.join(path.dirname(ras), "ras_com.node"));
	}
	return candidates.find((file) => fs.existsSync(file));
}

/**
 * The `ras_book` addon (the stand-in for Excel, spec §14.10.8): the setting, the one shipped
 * with the extension for this platform, or the one next to `ras`.
 */
export function bookAddon(context: vscode.ExtensionContext, config: Pick<RasDebugConfiguration, "bookAddon"> = {}): string | undefined {
	const explicit = config.bookAddon || setting("debug.bookAddon");
	if (explicit) {
		return path.resolve(explicit);
	}
	const candidates = [path.join(context.extensionPath, "bin", `${process.platform}-${process.arch}`, "ras_book.node")];
	const ras = findServerExecutable(setting("path"), undefined);
	if (ras !== undefined) {
		candidates.push(path.join(path.dirname(ras), "ras_book.node"));
	}
	return candidates.find((file) => fs.existsSync(file));
}

/**
 * The run time reports a dialog of Excel that the program is waiting for (spec §14.10.6) on
 * a line of its own. Excel is behind the editor at that moment, so the line becomes a notification.
 */
function notifyDialog(line: string): void {
	const match = /^\[ras\] (Excel .*)$/.exec(line);
	if (match === null) {
		return;
	}
	const message = `RAS: ${match[1]}`;
	if (/閉じました|closed/i.test(match[1])) {
		void vscode.window.showInformationMessage(message);
	} else {
		void vscode.window.showWarningMessage(message);
	}
}

const INSPECTOR_NOISE = /^(Debugger listening on |For help, see: |Debugger attached\.|Waiting for the debugger to disconnect)/;

/** Waits for the inspector to announce its port; afterwards forwards what the process writes. */
function inspectorPort(child: cp.ChildProcess, out: vscode.OutputChannel): Promise<number> {
	return new Promise((resolve, reject) => {
		let pending = "";
		let found = false;
		const timer = setTimeout(() => fail(new Error(t("デバッグ対象のプロセスが応答しません。", "The process being debugged does not respond."))), 15000);
		const fail = (error: Error) => {
			clearTimeout(timer);
			if (!found) {
				child.kill();
				reject(error);
			}
		};
		child.on("error", (error) => fail(new Error(t(`プロセスを起動できません: ${error.message}`, `Cannot start the process: ${error.message}`))));
		child.on("exit", (code) => fail(new Error(t(`プロセスが終了しました（終了コード ${code ?? "?"}）。${pending.trim()}`, `The process exited (exit code ${code ?? "?"}). ${pending.trim()}`))));
		child.stdout?.on("data", (data: Buffer) => out.append(data.toString()));
		child.stderr?.on("data", (data: Buffer) => {
			pending += data.toString();
			const lines = pending.split(/\r?\n/);
			pending = lines.pop() ?? "";
			for (const line of lines) {
				const match = /^Debugger listening on ws:\/\/[^:]+:(\d+)\//.exec(line);
				if (match && !found) {
					found = true;
					clearTimeout(timer);
					resolve(Number(match[1]));
				} else if (!INSPECTOR_NOISE.test(line)) {
					// Uncaught errors are printed here when the program ends with one.
					out.appendLine(line);
					notifyDialog(line);
					if (found) {
						vscode.debug.activeDebugConsole.appendLine(line);
					}
				}
			}
		});
	});
}
