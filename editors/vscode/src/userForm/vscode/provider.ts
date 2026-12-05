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
import { editableControlProperties } from "../contract";
import { DesignerClipboard } from "../designerClipboard";
import { DesignerSession } from "../designerHost";
import type { DesignerPictures } from "../designerHost";
import { EditError } from "../engine";
import { codeBehindName, designerViewType, formNameOfPath } from "../formFiles";
import { displayLanguage, setDisplayLanguage, t } from "../i18n";
import type { Language } from "../i18n";
import { minimalEdit } from "../jsonSource";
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
} from "../pictures";
import { projectContentLanguage } from "../projectLanguage";
import { designerStringsFor } from "../protocol";
import type { DesignerError, HostMessage, PictureField } from "../protocol";
import { knownSystemUiFont, systemUiFont } from "../systemFont";

export { designerViewType, FORM_SUFFIX } from "../formFiles";

/** The name the file name gives a FormSpec: `<Name>` of `<Name>.form.json`. */
export function formNameOf(spec: vscode.Uri): string | undefined {
	return formNameOfPath(spec.path);
}

/** The code-behind that belongs to a FormSpec: `forms/<Name>.ras`. */
export function codeBehindUri(spec: vscode.Uri): vscode.Uri {
	return vscode.Uri.joinPath(spec, "..", codeBehindName(spec.path));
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

		let disposed = false;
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
		const codeUri = codeBehindUri(document.uri);
		const openCode = async (): Promise<vscode.TextDocument> => {
			try {
				return await vscode.workspace.openTextDocument(codeUri);
			} catch {
				const create = new vscode.WorkspaceEdit();
				create.createFile(codeUri, { ignoreIfExists: true });
				await vscode.workspace.applyEdit(create);
				return vscode.workspace.openTextDocument(codeUri);
			}
		};

		/** Whether the control (the form for "") of the current document has the picture property. */
		const takesPicture = (version: number, controlId: string, field: PictureField) => {
			const designer = session.current(version)?.document;
			if (!designer) return false;
			if (!controlId) return true;
			const control = designer.controls.find((c) => c.id === controlId);
			return control !== undefined && Object.hasOwn(editableControlProperties(control.type, control.progId), field);
		};
		const pictureError = (error: unknown): DesignerError =>
			error instanceof PictureError
				? { code: "invalidPicture", message: error.message }
				: { code: "pictureUnavailable", message: error instanceof Error ? error.message : String(error) };

		const pictures: DesignerPictures = {
			/** Shows the open dialog and stages the chosen file. Nothing is written to the project yet. */
			async pick(message) {
				const reply = { type: "pictureSelection" as const, requestId: message.requestId };
				if (!specFile) return { ...reply, error: { code: "pictureUnavailable", message: t("画像は、ファイルとして保存されたフォームでだけ設定できます。", "Pictures can only be set on a form saved as a file.") } };
				if (!takesPicture(message.version, message.controlId, message.field)) return { ...reply, error: session.stale() };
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
			},
			/** Copies the staged picture into the project when needed and points the control at it. */
			async commit(message) {
				const picture = staged;
				if (!specFile || !picture || picture.token !== message.token || picture.controlId !== message.controlId || picture.field !== message.field)
					return { error: { code: "pictureUnavailable", message: t("画像の選択が無効になりました。もう一度選んでください。", "The picture selection is no longer valid. Choose it again.") } };
				if (!takesPicture(message.version, message.controlId, message.field)) return { error: session.stale() };
				let created: string | undefined;
				try {
					const root = await findProjectRoot(specFile);
					const plan = await planPictureAsset(root, picture.source, picture.data);
					const result = await session.run(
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
			},
			cancel() {
				pickGeneration++;
				staged = undefined;
			},
			decorate(spec, preview) {
				if (pictureRoot === undefined) return [];
				const state = picturePreviewState(spec, pictureRoot, previews);
				state.dataUris.forEach((dataUri, index) => {
					if (dataUri) preview.controls[index].picturePreview = dataUri;
				});
				if (state.form) preview.form.picturePreview = state.form;
				return state.issues;
			},
		};

		const session = new DesignerSession({
			text: () => document.getText(),
			version: () => document.version,
			write: async (text) => {
				const change = minimalEdit(document.getText(), text);
				if (!change) return true;
				const edit = new vscode.WorkspaceEdit();
				edit.replace(document.uri, new vscode.Range(document.positionAt(change.start), document.positionAt(change.end)), change.text);
				return vscode.workspace.applyEdit(edit);
			},
			dirty: () => document.isDirty,
			// VS Code's own undo stack of the document: what it holds is not known here.
			canUndo: () => true,
			canRedo: () => true,
			history: async (action) => {
				await vscode.commands.executeCommand(action);
			},
			save: async () => {
				await document.save();
			},
			post: (message) => void panel.webview.postMessage(message),
			openText: async (range) => {
				const selection = range ? new vscode.Range(range.start.line, range.start.character, range.end.line, range.end.character) : undefined;
				await vscode.window.showTextDocument(document, { viewColumn: vscode.ViewColumn.Beside, selection });
			},
			confirm: async (message, action) => (await vscode.window.showWarningMessage(message, { modal: true }, action)) === action,
			pick: async (title, items) => {
				const picked = await vscode.window.showQuickPick(
					items.map((item, index) => ({ ...item, index })),
					{ placeHolder: title },
				);
				return picked?.index;
			},
			codeText: async () => (await openCode()).getText(),
			appendCode: async (text) => {
				const code = await openCode();
				const edit = new vscode.WorkspaceEdit();
				edit.insert(codeUri, code.positionAt(code.getText().length), text);
				await vscode.workspace.applyEdit(edit);
			},
			openCode: async (line) => {
				const code = await openCode();
				const position = new vscode.Position(line, code.lineAt(Math.min(line, code.lineCount - 1)).text.length);
				await vscode.window.showTextDocument(code, { viewColumn: vscode.ViewColumn.Beside, selection: new vscode.Range(position, position) });
			},
			codeStyle: () => {
				const editorConfig = vscode.workspace.getConfiguration("editor", codeUri);
				const tabSize = editorConfig.get<number>("tabSize", 4);
				const indent = editorConfig.get<boolean>("insertSpaces", true) ? " ".repeat(tabSize > 0 ? tabSize : 4) : "\t";
				const code = vscode.workspace.textDocuments.find((d) => d.uri.toString() === codeUri.toString());
				return { indent, newline: code?.eol === vscode.EndOfLine.CRLF ? "\r\n" : "\n" };
			},
			formName: formNameOf(document.uri),
			formKey: document.uri.toString(),
			projectKey: projectKey(document.uri),
			clipboard: this.clipboard,
			contentLanguage: () => contentLanguage,
			newControlFont: () => knownSystemUiFont(contentLanguage),
			pictures,
		});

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
					const spec = session.spec;
					if (!spec) continue;
					const changed = await previews.refresh(pictureFiles(spec, root), root);
					const moved = root !== pictureRoot;
					pictureRoot = root;
					if ((changed || moved) && !disposed) session.redraw();
				} while (refreshAgain && !disposed);
			} catch {
				// Previews are best effort; the form stays editable without them.
			} finally {
				refreshing = false;
			}
		};

		const subscriptions: vscode.Disposable[] = [
			vscode.workspace.onDidChangeTextDocument((event) => {
				if (event.document === document) {
					session.changed();
					void refreshPictures();
				}
			}),
			vscode.workspace.onDidSaveTextDocument((saved) => {
				if (saved === document) session.sendState();
			}),
			vscode.window.onDidChangeActiveColorTheme(() => void panel.webview.postMessage({ type: "themeChanged" } satisfies HostMessage)),
			// A picture may have been replaced on disk while another editor was in front.
			panel.onDidChangeViewState(() => {
				if (panel.visible) void refreshPictures();
			}),
			panel.webview.onDidReceiveMessage((message: unknown) => session.receive(message)),
		];
		panel.onDidDispose(() => {
			disposed = true;
			session.dispose();
			subscriptions.forEach((s) => s.dispose());
		});
		session.update();
		void refreshPictures();
		if (specFile)
			void findProjectRoot(specFile)
				.then(projectContentLanguage)
				.then((language) => {
					if (language && language !== contentLanguage && !disposed) {
						contentLanguage = language;
						session.update();
					}
				})
				.catch(() => undefined);
		// The system UI font is looked up once; the document is sent again with it.
		if (!knownSystemUiFont())
			void systemUiFont().then(() => {
				if (!disposed) session.redraw();
			});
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
