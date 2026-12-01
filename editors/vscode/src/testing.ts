// The tests of the project in the Test Explorer (spec §14.12). The tests are listed with
// `ras test --list --reporter json` (read from the syntax, without running anything) and run
// with `ras test --reporter json`, whose results arrive one line a test while it runs.
//
// `ras test` runs the tests on the Excel stand-in, with Node. That Node is VS Code's own runtime
// (`RAS_NODE`, run in Node mode), as for debugging, so no separate Node installation is needed;
// the stand-in's addon is the one the debugger uses (`ras.debug.bookAddon`).

import * as cp from "node:child_process";
import * as fs from "node:fs";
import * as path from "node:path";
import * as vscode from "vscode";
import { attachConfiguration, bookAddon } from "./debug";
import { isJa, rasEnv, t } from "./l10n";
import { findServerExecutable } from "./serverPath";
import { showTestWorkbook } from "./sheetView";
import { failureLines, inScope, LineSplitter, nameFilter, parseEvent, parseList, startWorkbook, workbookFiles, workbookLabel } from "./testResults";
import type { Failure, ListedFile, ListedNode, TestEvent } from "./testResults";

/** What an item of the controller stands for. */
interface ItemData {
	/** The project root (the folder with ras.toml). */
	root: string;
	/** The test file, relative to the root with `/`. */
	file: string;
	/** The names from the outermost `describe` to the item; empty for the file itself. */
	names: string[];
	/** A `test.each` whose cases are decided at run time: they become its children. */
	each?: boolean;
}

/** One `ras test` process: the files it runs, and the test or `describe` `-t` selects in them. */
interface Job {
	root: string;
	files: string[];
	/** The names of the selected test or `describe`; undefined runs the files whole. */
	scope?: string[];
	/** Only the results of the tests on this line (the cases of a `test.each`). */
	line?: number;
	/** The items the results are reported to: those asked for (files, or the one item). */
	items: vscode.TestItem[];
}

const data = new WeakMap<vscode.TestItem, ItemData>();

/** The workbooks `ras test` saved for a test at its last run (spec §14.12.8). */
interface SavedWorkbooks {
	/** The test's full name. */
	names: string[];
	/** Absolute paths: the project's workbook first. */
	files: string[];
}

/** The command that shows a test's saved workbook in the sheet preview. */
const OPEN_WORKBOOK_COMMAND = "ras.test.openWorkbook";
/** The `contextValue` of the message of a failed test that saved its workbooks. */
const WORKBOOK_MESSAGE = "ras.testWorkbook";
/** The context key with the ids of the test items that have saved workbooks (their context menu). */
const WORKBOOK_TESTS_KEY = "ras.testsWithWorkbook";

function itemId(root: string, file: string, names: readonly string[]): string {
	return JSON.stringify([root, file, ...names]);
}

function setting(name: string): string {
	return (vscode.workspace.getConfiguration("ras").get<string>(name) ?? "").trim();
}

export function registerTesting(context: vscode.ExtensionContext): { disposable: vscode.Disposable; discover: () => void } {
	const controller = vscode.tests.createTestController("ras", "RAS");
	const output = vscode.window.createOutputChannel("RAS Test");
	/** The projects whose tests have been listed, and those to list again. */
	const known = new Set<string>();
	const stale = new Set<string>();
	let timer: NodeJS.Timeout | undefined;
	let watching = false;
	const disposables: vscode.Disposable[] = [controller, output];
	/** By the id of the test item. */
	const savedWorkbooks = new Map<string, SavedWorkbooks>();

	/** Forgets the workbooks no longer there (`ras test` makes `build/test/` again) and updates the context key. */
	const updateSavedWorkbooks = () => {
		for (const [id, saved] of savedWorkbooks) {
			saved.files = saved.files.filter((f) => fs.existsSync(f));
			if (saved.files.length === 0) savedWorkbooks.delete(id);
		}
		void vscode.commands.executeCommand("setContext", WORKBOOK_TESTS_KEY, [...savedWorkbooks.keys()]);
	};

	const recordWorkbooks = (item: vscode.TestItem, root: string, names: string[], workbook: string | string[] | undefined) => {
		const files = workbookFiles(workbook)
			.map((f) => (path.isAbsolute(f) ? f : path.join(root, f)))
			// The project's workbook first.
			.sort((a, b) => Number(workbookLabel(b, names).project) - Number(workbookLabel(a, names).project));
		if (files.length > 0) {
			savedWorkbooks.set(item.id, { names: [...names], files });
		} else {
			savedWorkbooks.delete(item.id);
		}
	};

	/**
	 * Shows a test's saved workbook in the sheet preview, marked with what the test changed. From
	 * the context menu of a test item (the item), the message of a failed test (`{ test, message }`)
	 * or the command palette (nothing: the tests with saved workbooks are offered).
	 */
	const openWorkbook = async (arg: unknown) => {
		updateSavedWorkbooks();
		const item = isTestItem(arg) ? arg : isTestItem((arg as { test?: unknown } | undefined)?.test) ? (arg as { test: vscode.TestItem }).test : undefined;
		let saved = item !== undefined ? savedWorkbooks.get(item.id) : undefined;
		let file: string | undefined;
		if (saved === undefined && item !== undefined) {
			void vscode.window.showInformationMessage(
				t(
					"RAS: このテストのブックはありません（失敗したテストのブックは、次に ras test を実行するまで build/test/workbooks/ に残ります）。",
					"RAS: There is no workbook of this test (the workbooks of failed tests stay in build/test/workbooks/ until ras test runs again).",
				),
			);
			return;
		}
		const choices = saved !== undefined ? [saved] : [...savedWorkbooks.values()];
		const entries = choices.flatMap((s) => s.files.map((f) => ({ saved: s, file: f, label: workbookLabel(f, s.names) })));
		if (entries.length === 0) {
			void vscode.window.showInformationMessage(t("RAS: 保存されたテストのブックはありません。", "RAS: There are no saved workbooks of tests."));
			return;
		}
		if (entries.length === 1) {
			saved = entries[0].saved;
			file = entries[0].file;
		} else {
			const picked = await vscode.window.showQuickPick(
				entries.map((e) => ({
					label: e.label.project ? t("$(file) プロジェクトのブック", "$(file) The project's workbook") : `$(file) ${e.label.name}`,
					description: nameFilter(e.saved.names),
					detail: vscode.workspace.asRelativePath(e.file),
					entry: e,
				})),
				{ placeHolder: t("表示するテストのブックを選んでください", "Choose the test's workbook to show") },
			);
			if (picked === undefined) {
				return;
			}
			saved = picked.entry.saved;
			file = picked.entry.file;
		}
		const label = workbookLabel(file, saved.names);
		const title = nameFilter(saved.names) + (label.project ? "" : ` - ${label.name}`);
		await showTestWorkbook(file, { before: startWorkbook(file), project: label.project, title });
	};

	const discoverAll = async () => {
		if (!vscode.workspace.isTrusted) {
			return;
		}
		const found = await vscode.workspace.findFiles("**/ras.toml", "**/node_modules/**");
		const roots = new Set(found.filter((uri) => uri.scheme === "file").map((uri) => path.dirname(uri.fsPath)));
		for (const root of known) {
			if (!roots.has(root)) {
				forgetProject(root);
			}
		}
		await Promise.all([...roots].map((root) => discover(root, roots.size > 1)));
	};

	const forgetProject = (root: string) => {
		known.delete(root);
		controller.items.forEach((item) => {
			if (data.get(item)?.root === root) {
				controller.items.delete(item.id);
			}
		});
	};

	/** Lists the tests of a project again, keeping the items that are still there (and their results). */
	const discover = async (root: string, several: boolean) => {
		const exe = findServerExecutable(setting("path"), root);
		if (exe === undefined) {
			return;
		}
		known.add(root);
		const { ok, stdout, stderr } = await execRas(exe, root, ["test", "--list", "--reporter", "json"]);
		const files = ok ? parseList(stdout) : undefined;
		if (files === undefined) {
			// A compile error keeps the tests from being listed; the last list stays until it is fixed.
			if (stderr.trim() !== "") {
				output.appendLine(`[${root}] ${stderr.trimEnd()}`);
			}
			return;
		}
		const ids = new Set<string>();
		for (const file of files) {
			const item = fileItem(root, file, several);
			ids.add(item.id);
		}
		controller.items.forEach((item) => {
			if (data.get(item)?.root === root && !ids.has(item.id)) {
				controller.items.delete(item.id);
			}
		});
	};

	const fileItem = (root: string, file: ListedFile, several: boolean): vscode.TestItem => {
		const id = itemId(root, file.file, []);
		const uri = vscode.Uri.file(path.join(root, file.file));
		let item = controller.items.get(id);
		if (item === undefined) {
			item = controller.createTestItem(id, file.file, uri);
			data.set(item, { root, file: file.file, names: [] });
			controller.items.add(item);
		}
		item.description = several ? path.basename(root) : undefined;
		item.error = undefined;
		syncChildren(item, root, file.file, [], file.tests, uri);
		return item;
	};

	const syncChildren = (parent: vscode.TestItem, root: string, file: string, names: string[], nodes: ListedNode[], uri: vscode.Uri) => {
		const children: vscode.TestItem[] = [];
		for (const node of nodes) {
			const childNames = [...names, node.name];
			const id = itemId(root, file, childNames);
			const item = parent.children.get(id) ?? controller.createTestItem(id, node.name, uri);
			data.set(item, { root, file, names: childNames, each: node.each === true });
			const at = new vscode.Position(Math.max(node.line - 1, 0), Math.max(node.column - 1, 0));
			item.range = new vscode.Range(at, at);
			item.description = node.mode === "skip" ? "skip" : node.mode === "todo" ? "todo" : node.mode === "only" ? "only" : node.each ? "each" : undefined;
			item.sortText = String(node.line).padStart(8, "0");
			if (node.type === "describe") {
				syncChildren(item, root, file, childNames, node.children ?? [], uri);
			} else if (!node.each) {
				item.children.replace([]);
			}
			children.push(item);
		}
		parent.children.replace(children);
	};

	const scheduleDiscovery = (uri?: vscode.Uri) => {
		if (!watching) {
			return;
		}
		const root = uri?.scheme === "file" ? [...known].find((r) => isInside(uri.fsPath, r)) : undefined;
		if (root === undefined || uri?.fsPath.endsWith("ras.toml")) {
			stale.add("*");
		} else {
			stale.add(root);
		}
		clearTimeout(timer);
		timer = setTimeout(() => {
			const all = stale.has("*");
			const roots = [...stale];
			stale.clear();
			if (all) {
				void discoverAll();
			} else {
				for (const r of roots) void discover(r, known.size > 1);
			}
		}, 500);
	};

	/** Starts listing the tests and following the changes of the files (once). */
	const startDiscovery = () => {
		if (watching) {
			return;
		}
		watching = true;
		const watcher = vscode.workspace.createFileSystemWatcher("**/{*.ras,ras.toml}");
		disposables.push(
			watcher,
			watcher.onDidCreate(scheduleDiscovery),
			watcher.onDidChange(scheduleDiscovery),
			watcher.onDidDelete(scheduleDiscovery),
			vscode.workspace.onDidChangeWorkspaceFolders(() => scheduleDiscovery()),
		);
		void discoverAll();
	};

	controller.resolveHandler = async (item) => {
		if (item === undefined) {
			startDiscovery();
		}
	};
	controller.refreshHandler = async () => {
		startDiscovery();
		await discoverAll();
	};

	const runHandler = async (request: vscode.TestRunRequest, token: vscode.CancellationToken, debug = false) => {
		if (!vscode.workspace.isTrusted) {
			void vscode.window.showInformationMessage(t("ワークスペースを信頼するまで、テストは実行できません。", "The tests cannot run until the workspace is trusted."));
			return;
		}
		const run = controller.createTestRun(request);
		try {
			await vscode.workspace.saveAll(false);
			const excluded = new Set((request.exclude ?? []).map((item) => item.id));
			const jobs = planJobs(request.include ?? collect(controller.items), excluded);
			for (const job of jobs) {
				if (token.isCancellationRequested) {
					break;
				}
				await runJob(job, run, excluded, token, debug);
			}
		} finally {
			run.end();
			updateSavedWorkbooks();
		}
	};

	/**
	 * Runs one `ras test` process and reports its results to `run`. With `debug`, each test file
	 * waits at its first line (`--inspect-brk`) until VS Code's JavaScript debugger has attached
	 * and put the breakpoints of the `.ras` files in place.
	 */
	const runJob = async (job: Job, run: vscode.TestRun, excluded: Set<string>, token: vscode.CancellationToken, debug: boolean) => {
		const exe = findServerExecutable(setting("path"), job.root);
		const leaves = job.items.flatMap((item) => leafTests(item, excluded));
		if (exe === undefined) {
			const message = new vscode.TestMessage(t("ras 実行ファイルが見つかりません。設定 ras.path を確認してください。", "The ras executable was not found. Check the setting ras.path."));
			for (const item of leaves) run.errored(item, message);
			return;
		}
		for (const item of leaves) run.enqueued(item);

		const args = ["--project", job.root, "test", "--reporter", "json", ...job.files];
		if (job.scope !== undefined && job.scope.length > 0) {
			args.push("-t", nameFilter(job.scope));
		}
		if (debug) {
			args.push("--inspect-brk");
		}
		/** The processes of test files held by the debugger, and their debug sessions. */
		const debugged = new Set<number>();
		const sessions = new Set<vscode.DebugSession>();
		const env: NodeJS.ProcessEnv = rasEnv();
		delete env.NODE_OPTIONS;
		delete env.VSCODE_INSPECTOR_OPTIONS;
		delete env.ELECTRON_RUN_AS_NODE;
		env.RAS_NODE = setting("debug.runtimeExecutable") || process.execPath;
		const book = bookAddon(context);
		if (book !== undefined) {
			env.RAS_BOOK_ADDON = book;
		} else {
			delete env.RAS_BOOK_ADDON;
		}

		const reported = new Set<string>();
		const started = new Set<string>();
		let fatal: string | undefined;
		const stderr: string[] = [];

		const onEvent = (event: TestEvent) => {
			switch (event.type) {
				case "file":
					for (const item of leaves) {
						if (data.get(item)?.file === event.file && !started.has(item.id)) {
							started.add(item.id);
							run.started(item);
						}
					}
					break;
				case "test":
					reportTest(event);
					break;
				case "error": {
					fatal = event.message;
					const item = controller.items.get(itemId(job.root, event.file, []));
					run.appendOutput(crlf(`${event.file}: ${event.message}\n`), undefined, item);
					for (const leaf of leaves) {
						if (data.get(leaf)?.file === event.file && !reported.has(leaf.id)) {
							reported.add(leaf.id);
							run.errored(leaf, new vscode.TestMessage(event.message));
						}
					}
					break;
				}
				case "inspector":
					if (debug) {
						debugged.add(event.pid);
						void attach(event.file, event.url, event.pid);
					}
					break;
				case "summary":
					break;
			}
		};

		const attach = async (file: string, url: string, pid: number) => {
			const folder = vscode.workspace.getWorkspaceFolder(vscode.Uri.file(job.root));
			const config: vscode.DebugConfiguration = {
				...attachConfiguration(`RAS: ${file}`, job.root, path.join(job.root, "build", "test"), ["ras-test.js", "ras-test-main.js"]),
				websocketAddress: url,
				// The test file waits at its first line until the breakpoints are in place.
				continueOnAttach: true,
				__rasTestProcess: pid,
			};
			// `testRun` (VS Code 1.91+) shows the session as part of the run; older versions ignore it.
			const options = { testRun: run } as vscode.DebugSessionOptions;
			const listener = vscode.debug.onDidStartDebugSession((session) => {
				if (session.configuration.__rasTestProcess === pid) sessions.add(session);
			});
			try {
				const started = await vscode.debug.startDebugging(folder, config, options);
				if (!started) {
					// Nobody will attach: the test file would wait for ever.
					killProcess(pid);
				}
			} finally {
				listener.dispose();
			}
		};

		const reportTest = (event: Extract<TestEvent, { type: "test" }>) => {
			const names = event.name;
			const fileItem = controller.items.get(itemId(job.root, event.file, []));
			if (fileItem === undefined) {
				return;
			}
			if ((job.scope !== undefined && !inScope(job.scope, names)) || (job.line !== undefined && event.line !== job.line)) {
				// `-t` matched a test outside of the one asked for.
				return;
			}
			const item = findOrAddItem(fileItem, job.root, event.file, names, event.line);
			if (item === undefined || isExcluded(item, excluded)) {
				return;
			}
			if (item.parent !== undefined && data.get(item.parent)?.each) {
				// The template's state comes from its cases.
				reported.add(item.parent.id);
			}
			if (!started.has(item.id)) {
				started.add(item.id);
				run.started(item);
			}
			reported.add(item.id);
			const location = item.uri && item.range ? new vscode.Location(item.uri, item.range) : undefined;
			const lines: string[] = [];
			for (const line of event.printed ?? []) lines.push(line);
			for (const warning of event.warnings ?? []) lines.push(`${t("警告", "warning")}: ${warning}`);
			if (lines.length > 0) {
				run.appendOutput(crlf(`${lines.join("\n")}\n`), location, item);
			}
			const duration = event.durationMs;
			// (A failed `afterAll`, reported to its `describe`, saves nothing.)
			if (data.get(item)?.names.length === names.length) {
				recordWorkbooks(item, job.root, names, event.workbook);
			}
			switch (event.status) {
				case "passed":
					run.passed(item, duration);
					break;
				case "skipped":
				case "todo":
					run.skipped(item);
					break;
				default: {
					const message = failureMessage(job.root, event.failure, event.workbook, event.printed);
					message.location ??= location;
					// A failed `afterAll` is reported as a test named `afterAll` of its `describe`.
					if (data.get(item)?.names.length !== names.length) {
						run.failed(item, message);
					} else {
						run.failed(item, message, duration);
					}
				}
			}
		};

		const code = await new Promise<number | null>((resolve) => {
			let child: cp.ChildProcess;
			try {
				child = cp.spawn(exe, args, { cwd: job.root, env, windowsHide: true });
			} catch (error) {
				stderr.push(error instanceof Error ? error.message : String(error));
				resolve(null);
				return;
			}
			const cancel = token.onCancellationRequested(() => {
				// `ras test` waits for the test file's process, which the debugger may hold.
				for (const pid of debugged) killProcess(pid);
				for (const session of sessions) void vscode.debug.stopDebugging(session);
				child.kill();
			});
			const lines = new LineSplitter((line) => {
				const event = parseEvent(line);
				if (event !== undefined) {
					onEvent(event);
				} else if (line.trim() !== "") {
					run.appendOutput(crlf(`${line}\n`));
				}
			});
			child.stdout?.setEncoding("utf8");
			child.stderr?.setEncoding("utf8");
			child.stdout?.on("data", (chunk: string) => lines.push(chunk));
			child.stderr?.on("data", (chunk: string) => {
				stderr.push(chunk);
				run.appendOutput(crlf(chunk));
			});
			child.on("error", (error) => {
				stderr.push(error.message);
			});
			child.on("close", (exitCode) => {
				cancel.dispose();
				lines.end();
				resolve(exitCode);
			});
		});

		// The tests without a result: not run because of a compile error, a stopped run, `--bail`...
		const why =
			fatal ??
			(token.isCancellationRequested || code === 0 || code === 1
				? undefined
				: stderr.join("").trim() || t(`ras test が終了コード ${code ?? "?"} で終了しました。`, `ras test ended with exit code ${code ?? "?"}.`));
		for (const item of leaves) {
			if (reported.has(item.id)) {
				continue;
			}
			if (why !== undefined && !token.isCancellationRequested) {
				run.errored(item, new vscode.TestMessage(why));
			} else {
				run.skipped(item);
			}
		}
	};

	/** The item of a result; a case of `test.each` decided at run time gets an item of its own. */
	const findOrAddItem = (fileItem: vscode.TestItem, root: string, file: string, names: string[], line: number): vscode.TestItem | undefined => {
		let item = fileItem;
		for (let i = 0; i < names.length; i++) {
			const id = itemId(root, file, names.slice(0, i + 1));
			const child = item.children.get(id);
			if (child !== undefined) {
				item = child;
				continue;
			}
			if (i < names.length - 1) {
				return item;
			}
			// A failed hook (`afterAll`) is reported to its `describe` (or the file).
			if (line === 0) {
				return item;
			}
			// A case of `test.each`: under the template on the same line when there is one.
			let parent = item;
			item.children.forEach((c) => {
				if (c.range?.start.line === line - 1 && data.get(c)?.each) parent = c;
			});
			const existing = parent.children.get(id);
			if (existing !== undefined) {
				return existing;
			}
			const added = controller.createTestItem(itemId(root, file, names), names[i], fileItem.uri);
			data.set(added, { root, file, names: [...names] });
			const at = new vscode.Position(Math.max(line - 1, 0), 0);
			added.range = new vscode.Range(at, at);
			added.sortText = String(line).padStart(8, "0");
			parent.children.add(added);
			return added;
		}
		return item;
	};

	/** Groups the items asked for into `ras test` processes: whole files together, other items one by one. */
	const planJobs = (include: readonly vscode.TestItem[], excluded: Set<string>): Job[] => {
		const whole = new Map<string, Job>();
		const single: Job[] = [];
		for (const item of include) {
			const d = data.get(item);
			if (d === undefined || excluded.has(item.id)) {
				continue;
			}
			if (d.names.length === 0) {
				let job = whole.get(d.root);
				if (job === undefined) {
					job = { root: d.root, files: [], items: [] };
					whole.set(d.root, job);
				}
				job.files.push(d.file);
				job.items.push(item);
			}
		}
		for (const item of include) {
			const d = data.get(item);
			if (d === undefined || d.names.length === 0 || excluded.has(item.id)) {
				continue;
			}
			if (whole.get(d.root)?.files.includes(d.file)) {
				continue;
			}
			if (d.each) {
				// Its cases are named at run time: selected by the template's `describe` and its line.
				single.push({ root: d.root, files: [d.file], scope: d.names.slice(0, -1), line: (item.range?.start.line ?? -1) + 1, items: [item] });
			} else {
				single.push({ root: d.root, files: [d.file], scope: d.names, items: [item] });
			}
		}
		return [...whole.values(), ...single];
	};

	const runProfile = controller.createRunProfile(t("実行", "Run"), vscode.TestRunProfileKind.Run, (request, token) => runHandler(request, token), true);
	const debugProfile = controller.createRunProfile(t("デバッグ", "Debug"), vscode.TestRunProfileKind.Debug, (request, token) => runHandler(request, token, true), true);
	disposables.push(
		runProfile,
		debugProfile,
		vscode.commands.registerCommand(OPEN_WORKBOOK_COMMAND, (arg?: unknown) => openWorkbook(arg)),
		vscode.workspace.onDidGrantWorkspaceTrust(() => {
			if (watching) void discoverAll();
		}),
		vscode.workspace.onDidChangeConfiguration((event) => {
			if (watching && event.affectsConfiguration("ras.path")) void discoverAll();
		}),
		new vscode.Disposable(() => clearTimeout(timer)),
	);

	return {
		disposable: new vscode.Disposable(() => {
			for (const d of disposables) d.dispose();
		}),
		discover: startDiscovery,
	};
}

/** The tests (not `describe`s or files) of an item, the excluded ones left out. */
function leafTests(item: vscode.TestItem, excluded: Set<string>): vscode.TestItem[] {
	if (excluded.has(item.id)) {
		return [];
	}
	const out: vscode.TestItem[] = [];
	const visit = (i: vscode.TestItem) => {
		if (excluded.has(i.id)) return;
		if ((data.get(i)?.names.length ?? 0) > 0 && i.children.size === 0) {
			out.push(i);
		}
		i.children.forEach(visit);
	};
	visit(item);
	return out;
}

function isTestItem(value: unknown): value is vscode.TestItem {
	return typeof value === "object" && value !== null && typeof (value as { id?: unknown }).id === "string" && typeof (value as { children?: unknown }).children === "object";
}

function isExcluded(item: vscode.TestItem, excluded: Set<string>): boolean {
	for (let i: vscode.TestItem | undefined = item; i !== undefined; i = i.parent) {
		if (excluded.has(i.id)) return true;
	}
	return false;
}

function collect(items: vscode.TestItemCollection): vscode.TestItem[] {
	const out: vscode.TestItem[] = [];
	items.forEach((item) => out.push(item));
	return out;
}

/** Ends a process that may already have ended. */
function killProcess(pid: number): void {
	try {
		process.kill(pid);
	} catch {
		// It has ended.
	}
}

function isInside(file: string, root: string): boolean {
	const rel = path.relative(root, file);
	return rel === "" || (!rel.startsWith("..") && !path.isAbsolute(rel));
}

/** The Test Results panel is a terminal: it wants `\r\n`. */
function crlf(text: string): string {
	return text.replace(/\r?\n/g, "\r\n");
}

/** The message of a failed test, with the expected and the actual value for the diff when there are both. */
function failureMessage(root: string, failure: Failure | undefined, workbook: string | string[] | undefined, printed: string[] | undefined): vscode.TestMessage {
	const lines = failure !== undefined ? failureLines(failure, isJa) : [t("失敗しました", "failed")];
	if (printed !== undefined && printed.length > 0) {
		lines.push("", "debug.print:", ...printed.map((line) => `  ${line}`));
	}
	if (workbook !== undefined) {
		const books = Array.isArray(workbook) ? workbook.join(", ") : workbook;
		lines.push("", `${t("ブック", Array.isArray(workbook) ? "workbooks" : "workbook")}: ${books}`);
	}
	const text = lines.join("\n");
	const message =
		failure?.kind === "expect" && typeof failure.expected === "string" && typeof failure.actual === "string"
			? vscode.TestMessage.diff(text, failure.expected, failure.actual)
			: new vscode.TestMessage(text);
	if (workbook !== undefined) {
		// The button and the context menu of the message: "Open the test's workbook".
		message.contextValue = WORKBOOK_MESSAGE;
	}
	const at = failure?.location;
	if (at && at.file && at.line > 0) {
		const file = path.isAbsolute(at.file) ? at.file : path.join(root, at.file);
		if (fs.existsSync(file)) {
			const position = new vscode.Position(at.line - 1, Math.max((at.column ?? 1) - 1, 0));
			message.location = new vscode.Location(vscode.Uri.file(file), position);
		}
	}
	return message;
}

/** Runs `ras --project <root> <args>` to the end. */
function execRas(exe: string, root: string, args: string[]): Promise<{ ok: boolean; stdout: string; stderr: string }> {
	return new Promise((resolve) => {
		cp.execFile(exe, ["--project", root, ...args], { cwd: root, windowsHide: true, env: rasEnv(), maxBuffer: 64 * 1024 * 1024 }, (error, stdout, stderr) => {
			resolve({ ok: error === null, stdout, stderr });
		});
	});
}
