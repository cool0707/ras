// UserForm Designer: a custom editor over forms/<Name>.form.json.
//
// Ported from xlflow's editors/vscode/src/userFormEditor/provider.ts
// (https://github.com/harumiWeb/xlflow, MIT License, Copyright (c) 2026 harumiWeb).
// Unlike xlflow, the Designer is a CustomTextEditorProvider: every Designer
// action becomes an ordinary edit of the JSON TextDocument, so VS Code's own
// undo/redo, dirty state, save and hot exit apply, and the edit logic runs in
// the extension (engine.ts) instead of a language server.

import { randomBytes, randomUUID } from "node:crypto";
import * as fs from "node:fs/promises";
import * as path from "node:path";
import * as vscode from "vscode";
import { applyToSpec, copyControls, EditError } from "./engine";
import { bodyIndent, eventsForType, eventTarget, findHandler, handlerText, rasParams } from "./events";
import type { EventDescriptor } from "./events";
import { minimalEdit } from "./jsonSource";
import { designerDocument } from "./model";
import {
	ASSET_FOLDER,
	findProjectRoot,
	pictureDataUri,
	pictureFiles,
	PICTURE_EXTENSIONS,
	ICON_EXTENSIONS,
	PictureError,
	PicturePreviews,
	picturePreviewState,
	planPictureAsset,
	previewable,
	readPictureFile,
	resolvePicturePath,
	writePictureAsset,
} from "./pictures";
import { designerStringsFor, isWebviewMessage } from "./protocol";
import { displayLanguage, setDisplayLanguage, t } from "./i18n";
import type { Language } from "./i18n";
import { projectContentLanguage } from "./projectLanguage";
import type { ClipboardSnapshot, DesignerDocument, DesignerError, HostMessage, PictureField, SemanticOperation, WebviewMessage } from "./protocol";
import { editableControlProperties } from "./contract";
import type { ParsedSpec } from "./spec";
import { flattenControls, parseSpec, previewDocument, problems, propertyGrid } from "./spec";
import { subtreeIds } from "./toolbox";
import { knownSystemUiFont, systemUiFont } from "./systemFont";
import { pasteAllocations } from "./clipboard";

export const designerViewType = "ras.userFormDesigner";
export const FORM_SUFFIX = ".form.json";

interface ClipboardContent {
	snapshot: ClipboardSnapshot;
	/** Copied controls (flat), used to allocate fresh names and IDs on paste. */
	controls: { id: string; type: string }[];
	projectKey: string;
	hasPicturePaths: boolean;
}

/** Shared by every Designer panel of the window. */
class DesignerClipboard {
	private content: ClipboardContent | undefined;
	private readonly repetitions = new Map<string, number>();
	private readonly changed = new vscode.EventEmitter<void>();
	readonly onDidChange = this.changed.event;
	get available() {
		return this.content !== undefined;
	}
	read() {
		return this.content;
	}
	write(content: ClipboardContent) {
		this.content = content;
		this.repetitions.clear();
		this.changed.fire();
	}
	nextOffset(key: string) {
		return 8 * ((this.repetitions.get(key) ?? 0) + 1);
	}
	pasted(key: string) {
		this.repetitions.set(key, (this.repetitions.get(key) ?? 0) + 1);
	}
	dispose() {
		this.changed.dispose();
	}
}

/** The name the file name gives a FormSpec: `<Name>` of `<Name>.form.json`. */
export function formNameOf(spec: vscode.Uri): string | undefined {
	const base = path.posix.basename(spec.path);
	return base.toLowerCase().endsWith(FORM_SUFFIX) && base.length > FORM_SUFFIX.length ? base.slice(0, -FORM_SUFFIX.length) : undefined;
}

/** The code-behind that belongs to a FormSpec: `forms/<Name>.ras`. */
export function codeBehindUri(spec: vscode.Uri): vscode.Uri {
	const stem = formNameOf(spec) ?? path.posix.basename(spec.path).replace(/\.json$/i, "");
	return vscode.Uri.joinPath(spec, "..", `${stem}.ras`);
}

const projectKey = (uri: vscode.Uri) => {
	const folder = vscode.workspace.getWorkspaceFolder(uri)?.uri.toString() ?? path.posix.dirname(uri.path);
	return process.platform === "win32" ? folder.toLowerCase() : folder;
};

export class UserFormDesignerProvider implements vscode.CustomTextEditorProvider, vscode.Disposable {
	private readonly clipboard = new DesignerClipboard();

	constructor(private readonly extensionUri: vscode.Uri) {}

	static register(context: vscode.ExtensionContext): vscode.Disposable {
		setDisplayLanguage(vscode.env.language);
		const provider = new UserFormDesignerProvider(context.extensionUri);
		return vscode.Disposable.from(
			provider,
			vscode.window.registerCustomEditorProvider(designerViewType, provider, {
				webviewOptions: { retainContextWhenHidden: true },
				supportsMultipleEditorsPerDocument: true,
			}),
		);
	}

	dispose() {
		this.clipboard.dispose();
	}

	resolveCustomTextEditor(document: vscode.TextDocument, panel: vscode.WebviewPanel): void {
		const resources = vscode.Uri.joinPath(this.extensionUri, "dist", "webview");
		panel.webview.options = { enableScripts: true, localResourceRoots: [resources] };
		panel.webview.html = designerHtml(panel.webview, resources);

		let ready = false;
		let disposed = false;
		let latest: { version: number; spec: ParsedSpec; document: DesignerDocument } | undefined;
		let busy = false;
		// Pictures are files next to the form, so they are only handled for forms on disk.
		const specFile = document.uri.scheme === "file" ? document.uri.fsPath : undefined;
		const previews = new PicturePreviews();
		let pictureRoot: string | undefined;
		let refreshing = false;
		let refreshAgain = false;
		/** The picture picked in the open editor dialog; it is copied and referenced on OK. */
		let staged: { token: string; controlId: string; field: PictureField; source: string; data: Uint8Array } | undefined;
		let pickGeneration = 0;
		/**
		 * The content language (the project's code page): new controls' fallback font and the
		 * font of a control without one. Until ras.toml is read, and for a form outside a
		 * project, the display language.
		 */
		let contentLanguage: Language = displayLanguage();
		/** form.name always follows the file name; it is written with every edit. */
		const formName = formNameOf(document.uri);
		let nameSynced = false;
		const send = (message: HostMessage) => {
			if (ready) void panel.webview.postMessage(message);
		};
		const sendState = () => {
			send({ type: "draftState", dirty: document.isDirty, conflicted: false, saving: false });
			send({ type: "historyState", canUndo: true, canRedo: true });
			send({ type: "clipboardState", available: this.clipboard.available });
		};
		const update = () => {
			const version = document.version;
			const parsed = parseSpec(document.getText(), contentLanguage);
			if (!parsed.ok) {
				latest = undefined;
				send({ type: "invalidDocument", version, error: { code: "invalidSpec", message: parsed.message } });
				return;
			}
			compose(version, parsed.spec);
			void refreshPictures();
			if (!nameSynced) {
				nameSynced = true;
				void syncFormName(version);
			}
		};
		/** Once, when the form is opened: writes the file name to a form.name that differs from it. */
		const syncFormName = async (version: number) => {
			const snapshot = current(version);
			if (!snapshot || formName === undefined || snapshot.spec.form.name === formName || busy) return;
			try {
				await writeText(applyToSpec(snapshot.spec, [], formName).text);
			} catch {
				// The form stays as it is; the next edit tries again.
			}
		};
		/** Builds the Designer document from the spec and the pictures loaded so far, and sends it. */
		const compose = (version: number, spec: ParsedSpec) => {
			const preview = previewDocument(spec);
			const pictures = pictureRoot === undefined ? undefined : picturePreviewState(spec, pictureRoot, previews);
			pictures?.dataUris.forEach((dataUri, index) => {
				if (dataUri) preview.controls[index].picturePreview = dataUri;
			});
			if (pictures?.form) preview.form.picturePreview = pictures.form;
			const designer = designerDocument(preview, [...problems(spec), ...problems(spec, pictures?.issues ?? [])], true, contentLanguage);
			const font = knownSystemUiFont(contentLanguage);
			if (font) designer.newControlFont = font;
			latest = { version, spec, document: designer };
			send({
				type: "document",
				version,
				document: designer,
				editable: true,
				propertyEditable: true,
				propertyEditorVersion: 1,
				structuralEditable: true,
				parentEditable: true,
				pageEditable: true,
				tabEditable: true,
				productivityEditable: true,
				propertyGrid: propertyGrid(spec, formName),
			});
		};
		/**
		 * Reads the picture files the form refers to (again when they changed on
		 * disk) and sends the document once more when a preview changed.
		 */
		const refreshPictures = async () => {
			if (!specFile || disposed) return;
			if (refreshing) {
				refreshAgain = true;
				return;
			}
			refreshing = true;
			try {
				do {
					refreshAgain = false;
					const root = await findProjectRoot(specFile);
					if (!latest) continue;
					const changed = await previews.refresh(pictureFiles(latest.spec, root), root);
					const moved = root !== pictureRoot;
					pictureRoot = root;
					if ((changed || moved) && latest && !disposed) compose(latest.version, latest.spec);
				} while (refreshAgain && !disposed);
			} catch {
				// Previews are best effort; the form stays editable without them.
			} finally {
				refreshing = false;
			}
		};
		const stale = (): DesignerError => ({ code: "staleDocument", message: t("ドキュメントが変更されました。更新後のフォームで操作し直してください。", "The document has changed. Try again on the updated form.") });
		const current = (version: number) => (latest && latest.version === version && document.version === version ? latest : undefined);

		const writeText = async (text: string): Promise<boolean> => {
			const before = document.getText();
			const change = minimalEdit(before, text);
			if (!change) return true;
			const edit = new vscode.WorkspaceEdit();
			edit.replace(document.uri, new vscode.Range(document.positionAt(change.start), document.positionAt(change.end)), change.text);
			return vscode.workspace.applyEdit(edit);
		};
		/** `beforeWrite` runs after the edit was accepted and before the document changes. */
		const run = async (
			version: number,
			operations: SemanticOperation[],
			beforeWrite?: () => Promise<void>,
		): Promise<{ error?: DesignerError; selectionIds?: string[] }> => {
			const snapshot = current(version);
			if (!snapshot) return { error: stale() };
			try {
				const cancelled = await this.confirmDeletion(snapshot.document, operations);
				if (cancelled) return { error: cancelled };
				if (document.version !== version) return { error: stale() };
				const result = applyToSpec(snapshot.spec, operations, formName);
				if (beforeWrite) {
					await beforeWrite();
					if (document.version !== version) return { error: stale() };
				}
				if (!(await writeText(result.text))) return { error: { code: "editFailed", message: t("フォームを書き換えられませんでした。", "Could not update the form.") } };
				return result.selectionIds ? { selectionIds: result.selectionIds } : {};
			} catch (error) {
				if (error instanceof EditError) return { error: error.toDesignerError() };
				return { error: { code: "editFailed", message: String(error) } };
			}
		};

		/** Whether the control (the form for "") of the current document has the picture property. */
		const takesPicture = (version: number, controlId: string, field: PictureField) => {
			const document = current(version)?.document;
			if (!document) return false;
			if (!controlId) return true;
			const control = document.controls.find((c) => c.id === controlId);
			return control !== undefined && Object.hasOwn(editableControlProperties(control.type, control.progId), field);
		};
		const pictureError = (error: unknown): DesignerError =>
			error instanceof PictureError
				? { code: "invalidPicture", message: error.message }
				: { code: "pictureUnavailable", message: error instanceof Error ? error.message : String(error) };

		/** Shows the open dialog and stages the chosen file. Nothing is written to the project yet. */
		const pickPicture = async (message: Extract<WebviewMessage, { type: "picturePick" }>): Promise<Extract<HostMessage, { type: "pictureSelection" }>> => {
			const reply = { type: "pictureSelection" as const, requestId: message.requestId };
			if (!specFile) return { ...reply, error: { code: "pictureUnavailable", message: t("画像は、ファイルとして保存されたフォームでだけ設定できます。", "Pictures can only be set on a form saved as a file.") } };
			if (!takesPicture(message.version, message.controlId, message.field)) return { ...reply, error: stale() };
			const icon = message.field === "mouseIcon";
			const generation = ++pickGeneration;
			try {
				const root = await findProjectRoot(specFile);
				const picked = await vscode.window.showOpenDialog({
					canSelectFiles: true,
					canSelectFolders: false,
					canSelectMany: false,
					defaultUri: vscode.Uri.file(root),
					title: icon ? t("マウス アイコン（アイコン / カーソル）を選択", "Choose a mouse icon (icon / cursor)") : message.controlId ? t("コントロールの画像を選択", "Choose the control's picture") : t("フォームの画像を選択", "Choose the form's picture"),
					openLabel: t("選択", "Select"),
					filters: icon ? { [t("アイコン / カーソル", "Icons / cursors")]: ICON_EXTENSIONS } : { [t("画像", "Pictures")]: PICTURE_EXTENSIONS },
				});
				const uri = picked?.[0];
				if (!uri) return reply;
				if (uri.scheme !== "file") throw new PictureError(t("このコンピューター上の画像ファイルを選んでください。", "Choose a picture file on this computer."));
				const { data, info } = await readPictureFile(uri.fsPath, icon);
				const plan = await planPictureAsset(root, uri.fsPath, data);
				// The editor was closed, or another file was picked, while this one was read.
				if (generation !== pickGeneration) return reply;
				staged = { token: randomUUID(), controlId: message.controlId, field: message.field, source: uri.fsPath, data };
				return {
					...reply,
					selection: {
						token: staged.token,
						name: plan.relativePath,
						dataURI: previewable(info.format) ? pictureDataUri(data, info.format) : "",
						...(info.width !== undefined && info.height !== undefined ? { width: info.width, height: info.height } : {}),
						converted: info.converted,
					},
				};
			} catch (error) {
				return { ...reply, error: pictureError(error) };
			}
		};

		/** Copies the staged picture into the project when needed and points the control at it. */
		const commitPicture = async (message: Extract<WebviewMessage, { type: "pictureCommit" }>): Promise<{ error?: DesignerError }> => {
			const picture = staged;
			if (!specFile || !picture || picture.token !== message.token || picture.controlId !== message.controlId || picture.field !== message.field)
				return { error: { code: "pictureUnavailable", message: t("画像の選択が無効になりました。もう一度選んでください。", "The picture selection is no longer valid. Choose it again.") } };
			if (!takesPicture(message.version, message.controlId, message.field)) return { error: stale() };
			let created: string | undefined;
			try {
				const root = await findProjectRoot(specFile);
				const plan = await planPictureAsset(root, picture.source, picture.data);
				const result = await run(
					message.version,
					[
						message.controlId
							? { type: "setControlProperty", controlId: message.controlId, field: message.field, value: { path: plan.relativePath } }
							: { type: "setFormProperty", field: message.field, value: { path: plan.relativePath } },
					],
					async () => {
						try {
							await writePictureAsset(plan, picture.data);
						} catch (error) {
							throw new EditError("pictureUnavailable", t(`画像を ${ASSET_FOLDER} にコピーできませんでした: ${error instanceof Error ? error.message : String(error)}`, `Could not copy the picture to ${ASSET_FOLDER}: ${error instanceof Error ? error.message : String(error)}`));
						}
						created = plan.copyTo;
						// Have the preview ready when the edit redraws the canvas.
						const file = resolvePicturePath(root, plan.relativePath);
						if (file) await previews.load(file, root);
						pictureRoot ??= root;
					},
				);
				// A copy made for an edit that did not happen is not left behind.
				if (result.error && created) await fs.rm(created, { force: true }).catch(() => undefined);
				if (!result.error) staged = undefined;
				return result;
			} catch (error) {
				return { error: pictureError(error) };
			}
		};

		const clipboardAction = async (message: Extract<WebviewMessage, { type: "clipboard" }>) => {
			const snapshot = current(message.version);
			if (!snapshot) return { error: stale() };
			const key = projectKey(document.uri);
			try {
				const capture = (ids: string[]): ClipboardContent => {
					const copied = copyControls(snapshot.spec.text, ids);
					const controls = flattenControls((JSON.parse(copied.snapshot.text) as { controls: [] }).controls).map(({ control }) => ({
						id: control.id,
						type: control.type,
					}));
					return { snapshot: copied.snapshot, controls, projectKey: key, hasPicturePaths: copied.hasPicturePaths };
				};
				const pasteInto = async (content: ClipboardContent, parentId: string, offset: number) => {
					if (content.hasPicturePaths && content.projectKey !== key)
						return { error: { code: "crossProjectPicture", message: t("画像のパスを持つコントロールは同じプロジェクト内にだけ貼り付けられます。", "Controls with picture paths can only be pasted within the same project.") } };
					const op: SemanticOperation = {
						type: "pasteControls",
						snapshot: content.snapshot,
						allocations: pasteAllocations(content, snapshot.document),
						parentId,
						offset: { left: offset, top: offset },
					};
					return run(message.version, [op]);
				};
				switch (message.action) {
					case "copy":
						this.clipboard.write(capture(message.controlIds));
						return {};
					case "cut": {
						const content = capture(message.controlIds);
						const result = await run(message.version, [{ type: "removeControls", controlIds: message.controlIds, cascade: true }]);
						if (!result.error) this.clipboard.write(content);
						return result;
					}
					case "paste": {
						const content = this.clipboard.read();
						if (!content) return { error: { code: "clipboardEmpty", message: t("クリップボードが空です。", "The clipboard is empty.") } };
						const pasteKey = JSON.stringify([document.uri.toString(), message.parentId]);
						const result = await pasteInto(content, message.parentId, this.clipboard.nextOffset(pasteKey));
						if (!result.error) this.clipboard.pasted(pasteKey);
						return result;
					}
					case "duplicate": {
						const parentId = snapshot.document.controls.find((c) => c.id === message.controlIds[0])?.parentId ?? "";
						return pasteInto(capture(message.controlIds), parentId, 8);
					}
				}
			} catch (error) {
				if (error instanceof EditError) return { error: error.toDesignerError() };
				return { error: { code: "copyUnavailable", message: String(error) } };
			}
		};

		const subscriptions: vscode.Disposable[] = [
			vscode.workspace.onDidChangeTextDocument((event) => {
				if (event.document === document) {
					update();
					sendState();
				}
			}),
			vscode.workspace.onDidSaveTextDocument((saved) => {
				if (saved === document) sendState();
			}),
			this.clipboard.onDidChange(() => send({ type: "clipboardState", available: this.clipboard.available })),
			vscode.window.onDidChangeActiveColorTheme(() => send({ type: "themeChanged" })),
			// A picture may have been replaced on disk while another editor was in front.
			panel.onDidChangeViewState(() => {
				if (panel.visible) void refreshPictures();
			}),
			panel.webview.onDidReceiveMessage(async (message: unknown) => {
				if (!isWebviewMessage(message)) return;
				const reply = (requestId: number, result: { error?: DesignerError; selectionIds?: string[] }) =>
					send({ type: "editResult", requestId, ...result });
				switch (message.type) {
					case "ready":
						ready = true;
						send({ type: "localization", strings: designerStringsFor(displayLanguage()), language: displayLanguage() });
						sendState();
						update();
						return;
					case "openText":
						await vscode.window.showTextDocument(document, { viewColumn: vscode.ViewColumn.Beside });
						return;
					case "save":
						await document.save();
						return;
					case "openProblem": {
						const problem = current(message.version)?.document.warnings[message.index];
						const range = problem?.range;
						const selection = range ? new vscode.Range(range.start.line, range.start.character, range.end.line, range.end.character) : undefined;
						await vscode.window.showTextDocument(document, { viewColumn: vscode.ViewColumn.Beside, selection });
						return;
					}
					case "history":
						await vscode.commands.executeCommand(message.action);
						reply(message.requestId, {});
						return;
					case "picturePick":
						send(await pickPicture(message));
						return;
					case "pictureCancel":
						pickGeneration++;
						staged = undefined;
						return;
					case "resolveConflict":
						return;
					case "openEvent":
						try {
							await this.openEvent(document, latest?.document, message.targetId, message.choose);
							send({ type: "eventResult", requestId: message.requestId });
						} catch (error) {
							send({ type: "eventResult", requestId: message.requestId, error: error instanceof Error ? error.message : String(error) });
						}
						return;
					case "pictureCommit":
					case "clipboard":
					case "edit": {
						if (busy) {
							reply(message.requestId, { error: { code: "busy", message: t("前の操作を処理しています。", "The previous operation is still being processed.") } });
							return;
						}
						busy = true;
						try {
							if (message.type === "pictureCommit") reply(message.requestId, await commitPicture(message));
							else if (message.type === "clipboard") reply(message.requestId, (await clipboardAction(message)) ?? {});
							else reply(message.requestId, await run(message.version, message.operations));
						} finally {
							busy = false;
						}
						return;
					}
				}
			}),
		];
		panel.onDidDispose(() => {
			disposed = true;
			subscriptions.forEach((s) => s.dispose());
		});
		update();
		if (specFile)
			void findProjectRoot(specFile)
				.then(projectContentLanguage)
				.then((language) => {
					if (language && language !== contentLanguage && !disposed) {
						contentLanguage = language;
						update();
					}
				})
				.catch(() => undefined);
		// The system UI font is looked up once; the document is sent again with it.
		if (!knownSystemUiFont())
			void systemUiFont().then(() => {
				if (latest && !disposed) compose(latest.version, latest.spec);
			});
	}

	/** Asks before a deletion that takes descendant controls with it. */
	private async confirmDeletion(document: DesignerDocument, operations: SemanticOperation[]): Promise<DesignerError | undefined> {
		const op = operations[0];
		let ids: string[] = [];
		if (op.type === "removeControl" || op.type === "removePage") ids = [op.controlId];
		else if (op.type === "removeControls") ids = op.controlIds;
		else return;
		const deleted = new Set<string>();
		for (const id of ids) for (const d of subtreeIds(document.controls, id)) deleted.add(d);
		const descendants = deleted.size - ids.length;
		if (!descendants) return;
		const names = ids.map((id) => document.controls.find((c) => c.id === id)?.name ?? id).join(", ");
		const action = t("削除", "Delete");
		const answer = await vscode.window.showWarningMessage(t(`「${names}」とその中の ${descendants} 個のコントロールを削除しますか？`, `Delete "${names}" and the ${descendants} control(s) in it?`), { modal: true }, action);
		return answer === action ? undefined : { code: "editCancelled", message: t("削除を取り消しました。", "The deletion was cancelled.") };
	}

	/** Opens (or appends) the handler of an event in the code-behind (forms/<Name>.ras). */
	private async openEvent(spec: vscode.TextDocument, document: DesignerDocument | undefined, targetId: string | undefined, choose: boolean) {
		if (!document) throw new Error(t("フォームを読み込めていません。", "The form has not been loaded."));
		const target = eventTarget(document.controls, targetId);
		if (!target) throw new Error(t("このコントロールのイベントは扱えません（カスタム コントロールのハンドラーは手で書いてください）。", "The events of this control are not supported (write handlers of custom controls by hand)."));
		const events = eventsForType(target.type, target.objectName);
		let event: EventDescriptor | undefined = events.find((e) => e.isDefault) ?? events[0];
		if (choose) {
			const items = [...events]
				.sort((a, b) => Number(b.isDefault) - Number(a.isDefault))
				.map((e) => ({ label: e.name, description: `(${rasParams(e.signature)})`, event: e }));
			const picked = await vscode.window.showQuickPick(items, { placeHolder: t("ハンドラーを開くイベントを選んでください", "Choose the event whose handler to open") });
			event = picked?.event;
		}
		if (!event) return;
		const uri = codeBehindUri(spec.uri);
		let code: vscode.TextDocument;
		try {
			code = await vscode.workspace.openTextDocument(uri);
		} catch {
			const create = new vscode.WorkspaceEdit();
			create.createFile(uri, { ignoreIfExists: true });
			await vscode.workspace.applyEdit(create);
			code = await vscode.workspace.openTextDocument(uri);
		}
		const find = (text: string) => findHandler(text, target.objectName, event!.name);
		let handler = find(code.getText());
		if (!handler) {
			const text = code.getText();
			const editorConfig = vscode.workspace.getConfiguration("editor", uri);
			const tabSize = editorConfig.get<number>("tabSize", 4);
			const fallback = editorConfig.get<boolean>("insertSpaces", true) ? " ".repeat(tabSize > 0 ? tabSize : 4) : "\t";
			const newline = code.eol === vscode.EndOfLine.CRLF ? "\r\n" : "\n";
			const added = handlerText(text, target.objectName, event, bodyIndent(text, fallback), newline);
			const edit = new vscode.WorkspaceEdit();
			edit.insert(uri, code.positionAt(text.length), added);
			await vscode.workspace.applyEdit(edit);
			handler = find(code.getText());
		}
		const line = handler?.bodyLine ?? 0;
		const position = new vscode.Position(line, code.lineAt(line).text.length);
		await vscode.window.showTextDocument(code, { viewColumn: vscode.ViewColumn.Beside, selection: new vscode.Range(position, position) });
	}
}

export function designerHtml(webview: vscode.Webview, resources: vscode.Uri): string {
	const nonce = randomBytes(24).toString("hex");
	const script = webview.asWebviewUri(vscode.Uri.joinPath(resources, "userFormDesigner.js"));
	const style = webview.asWebviewUri(vscode.Uri.joinPath(resources, "userFormDesigner.css"));
	return `<!DOCTYPE html><html lang="${displayLanguage()}"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'nonce-${nonce}'; style-src ${webview.cspSource}; font-src ${webview.cspSource}; img-src ${webview.cspSource} data:;">
<link rel="stylesheet" href="${style}"><title>${designerStringsFor(displayLanguage()).header}</title></head>
<body><div id="app"></div><script nonce="${nonce}" src="${script}"></script></body></html>`;
}
