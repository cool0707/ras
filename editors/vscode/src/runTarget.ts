import * as vscode from "vscode";
import { t } from "./l10n";

// Where "Run" runs a function, switched from the status bar (setting `ras.run.target`):
// - `standIn`:  the JavaScript build on the Excel stand-in (`ras_book`), without Excel
// - `excelCom`: the JavaScript build working on the real Excel over COM (`ras_com`)
// - `excel`:    the generated VBA in the real Excel (synced to the open workbook, then run there)
// The two JavaScript targets also decide what "Debug" works on. VBA cannot be debugged from
// VS Code, so with `excel` the debugger keeps following `ras.debug.excel`.

export type RunTarget = "standIn" | "excelCom" | "excel";

const SETTING = "run.target";

/** Commands of the run lenses the server puts above functions (they run the VBA in Excel). */
const VBA_RUN_LENS_COMMANDS = new Set(["ras.client.runMacro", "ras.client.showForm"]);
const DEBUG_LENS_COMMAND = "ras.debug.start";
export const RUN_COMMAND = "ras.run.start";
const SELECT_COMMAND = "ras.run.selectTarget";

/** The target in effect: `auto` is the VBA in Excel on Windows and the Excel stand-in elsewhere. */
export function runTarget(): RunTarget {
	const value = vscode.workspace.getConfiguration("ras").get<string>(SETTING, "auto");
	if (value === "standIn" || value === "excelCom" || value === "excel") {
		return value;
	}
	return process.platform === "win32" ? "excel" : "standIn";
}

/** The `excel` value of a debug configuration for the target; undefined leaves it to `ras.debug.excel`. */
export function debugExcelMode(): "excel" | "standIn" | undefined {
	switch (runTarget()) {
		case "standIn":
			return "standIn";
		case "excelCom":
			return "excel";
		default:
			return undefined;
	}
}

function label(target: RunTarget): string {
	switch (target) {
		case "standIn":
			return t("Excel 互換レイヤー", "Excel stand-in");
		case "excelCom":
			return t("Excel (COM)", "Excel (COM)");
		case "excel":
			return t("Excel (VBA)", "Excel (VBA)");
	}
}

/**
 * Lenses of the server, for the target: with `excel` they stay as they are ("Run in Excel" runs
 * the VBA); with the JavaScript targets the VBA lenses give way to a "Run" lens next to each
 * "Debug" lens, started like the debug run but without the debugger.
 */
export function adjustRunLenses(lenses: vscode.CodeLens[]): vscode.CodeLens[] {
	const target = runTarget();
	if (target === "excel") {
		return lenses;
	}
	const result: vscode.CodeLens[] = [];
	for (const lens of lenses) {
		const command = lens.command?.command ?? "";
		if (VBA_RUN_LENS_COMMANDS.has(command)) {
			continue;
		}
		if (command === DEBUG_LENS_COMMAND && lens.command !== undefined) {
			result.push(
				new vscode.CodeLens(lens.range, {
					title: t(`$(play) 実行（${label(target)}）`, `$(play) Run (${label(target)})`),
					tooltip: t(`${label(target)} で実行します（デバッガーなし）`, `Run on ${label(target)} (without the debugger)`),
					command: RUN_COMMAND,
					arguments: lens.command.arguments,
				}),
			);
		}
		result.push(lens);
	}
	return result;
}

/** The status bar item that shows the target and switches it, and the "Run" command. */
export function registerRunTarget(refreshLenses: () => void): { disposable: vscode.Disposable; show: () => void } {
	const item = vscode.window.createStatusBarItem("ras.runTarget", vscode.StatusBarAlignment.Left, -0.002);
	item.name = t("RAS 実行先", "RAS Run Target");
	item.command = SELECT_COMMAND;
	let visible = false;
	const render = () => {
		const target = runTarget();
		item.text = `$(play) ${label(target)}`;
		const tooltip = new vscode.MarkdownString(t(`**RAS 実行先: ${label(target)}**\n\n`, `**RAS run target: ${label(target)}**\n\n`));
		tooltip.appendMarkdown(
			target === "excel"
				? t(
						"「実行」は VBA をブックへ同期して Excel で実行します。デバッグ実行は設定 `ras.debug.excel` に従います。",
						"\"Run\" syncs the VBA to the workbook and runs it in Excel. Debugging follows the setting `ras.debug.excel`.",
					)
				: target === "excelCom"
					? t("「実行」と「デバッグ実行」は、COM で Excel を操作して実行します。", "\"Run\" and \"Debug\" work on Excel over COM.")
					: t("「実行」と「デバッグ実行」は、Excel を使わずに RAS の Excel 互換レイヤーで実行します。", "\"Run\" and \"Debug\" run on the Excel stand-in of RAS, without Excel."),
		);
		tooltip.appendMarkdown(t("\n\nクリックすると切り替えます。", "\n\nClick to switch."));
		item.tooltip = tooltip;
		if (visible) {
			item.show();
		}
	};
	render();

	const select = async () => {
		const current = runTarget();
		const windowsOnly = process.platform !== "win32";
		const items: (vscode.QuickPickItem & { target: RunTarget })[] = [
			{
				target: "standIn",
				label: `$(beaker) ${label("standIn")}`,
				description: t("Excel なし", "without Excel"),
				detail: t("ras.toml の workbook のブックを読み込み、RAS 上で実行します。", "Runs on RAS, reading the workbook of `workbook` in ras.toml."),
			},
			{
				target: "excelCom",
				label: `$(plug) ${label("excelCom")}`,
				description: windowsOnly ? t("Windows のみ", "Windows only") : undefined,
				detail: t("JavaScript に変換したプログラムが、COM で実際の Excel を操作します。", "The program built to JavaScript works on the real Excel over COM."),
			},
			{
				target: "excel",
				label: `$(file-code) ${label("excel")}`,
				description: windowsOnly ? t("Windows のみ", "Windows only") : undefined,
				detail: t("生成した VBA をブックへ同期し、Excel の中で実行します。", "Syncs the generated VBA to the workbook and runs it inside Excel."),
			},
		];
		for (const entry of items) {
			if (entry.target === current) {
				entry.label += t("  （現在）", "  (current)");
			}
		}
		const picked = await vscode.window.showQuickPick(items, { title: t("RAS: 実行先", "RAS: Run Target"), placeHolder: t("関数を実行する先を選んでください", "Choose where functions run") });
		if (picked === undefined || picked.target === current) {
			return;
		}
		if (windowsOnly && picked.target !== "standIn") {
			void vscode.window.showWarningMessage(t("RAS: Excel での実行は Windows でだけ使えます。", "RAS: Running in Excel is available on Windows only."));
			return;
		}
		const scope = vscode.workspace.workspaceFolders?.length ? vscode.ConfigurationTarget.Workspace : vscode.ConfigurationTarget.Global;
		await vscode.workspace.getConfiguration("ras").update(SETTING, picked.target, scope);
	};

	const run = async (arg?: unknown) => {
		if (runTarget() === "excel") {
			// The VBA lens passes the macro name; from the palette or the title bar, it is asked for.
			const name = typeof arg === "string" ? arg : undefined;
			await vscode.commands.executeCommand("ras.client.runMacro", name);
			return;
		}
		await vscode.commands.executeCommand("ras.debug.start", arg, { noDebug: true });
	};

	return {
		disposable: vscode.Disposable.from(
			item,
			vscode.commands.registerCommand(SELECT_COMMAND, select),
			vscode.commands.registerCommand(RUN_COMMAND, run),
			vscode.workspace.onDidChangeConfiguration((event) => {
				if (event.affectsConfiguration(`ras.${SETTING}`)) {
					render();
					refreshLenses();
				}
			}),
		),
		show: () => {
			visible = true;
			item.show();
		},
	};
}
