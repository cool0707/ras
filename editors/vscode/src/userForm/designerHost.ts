// The host of the UserForm Designer, shared by the VS Code extension (vscode/provider.ts: a
// custom editor over a TextDocument) and the playground (web/src/designer.ts: a frame over a
// file of the page). One `DesignerSession` serves one Designer webview over one
// forms/<Name>.form.json: it sends the webview the form as it is, turns the webview's edits
// into new text of the file (engine.ts), and opens the handlers of events in the code-behind
// (forms/<Name>.ras). What differs between the two is the `DesignerEnvironment`.

import { pasteAllocations } from "./clipboard";
import type { DesignerClipboard, ClipboardContent } from "./designerClipboard";
import { applyToSpec, copyControls, EditError } from "./engine";
import { bodyIndent, eventsForType, eventTarget, findHandler, handlerText, rasParams } from "./events";
import type { EventDescriptor } from "./events";
import { displayLanguage, t } from "./i18n";
import type { Language } from "./i18n";
import { designerDocument } from "./model";
import { designerStringsFor, isWebviewMessage } from "./protocol";
import type { DesignerDocument, DesignerError, FontValue, HostMessage, SemanticOperation, WebviewMessage } from "./protocol";
import type { ParsedSpec, ValidationIssue } from "./spec";
import { flattenControls, parseSpec, previewDocument, problems, propertyGrid } from "./spec";
import { subtreeIds } from "./toolbox";

/** The result of an edit, as the webview's `editResult` gives it. */
export type EditOutcome = { error?: DesignerError; selectionIds?: string[] };

/** A place of the form's text (0-based lines and characters). */
export interface TextRange {
	start: { line: number; character: number };
	end: { line: number; character: number };
}

/** Pictures of controls and of the form: files of the project (the extension's alone). */
export interface DesignerPictures {
	/** Shows the open dialog for `message` and stages the chosen file. */
	pick(message: Extract<WebviewMessage, { type: "picturePick" }>, session: DesignerSession): Promise<Extract<HostMessage, { type: "pictureSelection" }>>;
	/** Points the control at the staged picture (an edit through `session.run`). */
	commit(message: Extract<WebviewMessage, { type: "pictureCommit" }>, session: DesignerSession): Promise<EditOutcome>;
	/** The dialog was closed without a picture. */
	cancel(): void;
	/** Adds the previews of the pictures loaded so far to `preview`; returns the problems of the pictures. */
	decorate(spec: ParsedSpec, preview: ReturnType<typeof previewDocument>): ValidationIssue[];
}

/** What the Designer needs from where it runs. */
export interface DesignerEnvironment {
	/** The form's text, and its version (it changes whenever the text does). */
	text(): string;
	version(): number;
	/**
	 * Replaces the form's text (one step of the undo); false when it could not. The environment
	 * calls `changed()` of the session when the text has changed.
	 */
	write(text: string): Promise<boolean>;
	/** Whether the text is not saved; whether there is something to undo, to redo. */
	dirty(): boolean;
	canUndo(): boolean;
	canRedo(): boolean;
	/** Undoes / redoes an edit of the form (the environment calls `changed()`). */
	history(action: "undo" | "redo"): Promise<void>;
	save(): Promise<void>;
	/** Sends a message to the webview. */
	post(message: HostMessage): void;
	/** Shows the form's text, `range` of it selected. */
	openText(range?: TextRange): Promise<void>;
	/** Asks whether to do `action` (a deletion); true for yes. */
	confirm(message: string, action: string): Promise<boolean>;
	/** Asks for one of the items (its index), or undefined when cancelled. */
	pick(title: string, items: { label: string; description?: string; detail?: string }[]): Promise<number | undefined>;
	/** The code-behind (forms/<Name>.ras): its text (made when there is none), text added at its end, shown at a line (the cursor at its end). */
	codeText(): Promise<string>;
	appendCode(text: string): Promise<void>;
	openCode(line: number): Promise<void>;
	/** The indent of a handler's body when the file has none, and the newline of the code-behind. */
	codeStyle(): { indent: string; newline: string };
	/** The name the file name gives the form (form.name follows it), if any. */
	readonly formName: string | undefined;
	/** The form (pastes into it move on from each other), the project (pictures are pasted within it). */
	readonly formKey: string;
	readonly projectKey: string;
	/** The clipboard of the Designers of the window (or the page). */
	readonly clipboard: DesignerClipboard;
	/** Ids of pasted controls (node:crypto's randomUUID by default). */
	uuid?(): string;
	/** The content language: the project's code page (the display language until it is known). */
	contentLanguage(): Language;
	/** The font of new controls without one (the system's UI font), when known. */
	newControlFont?(): FontValue | undefined;
	readonly pictures?: DesignerPictures;
	/** The form is only shown: nothing of it can be edited, and no handler is added (RAS on web, the sources converted from VBA). */
	readOnly?(): boolean;
}

export class DesignerSession {
	private ready = false;
	private latest: { version: number; spec: ParsedSpec; document: DesignerDocument } | undefined;
	private busy = false;
	private nameSynced = false;
	private readonly clipboardWatch: { dispose(): void };

	constructor(private readonly env: DesignerEnvironment) {
		this.clipboardWatch = env.clipboard.onDidChange(() => this.send({ type: "clipboardState", available: env.clipboard.available }));
	}

	dispose(): void {
		this.clipboardWatch.dispose();
	}

	/** Whether the webview has said it is ready (and is sent the form). */
	get connected(): boolean {
		return this.ready;
	}

	/** The document the webview shows, and the spec it shows. */
	get document(): DesignerDocument | undefined {
		return this.latest?.document;
	}
	get spec(): ParsedSpec | undefined {
		return this.latest?.spec;
	}

	/** The spec and the document of `version`, if it is the one shown and the text has not changed since. */
	current(version: number) {
		return this.latest && this.latest.version === version && this.env.version() === version ? this.latest : undefined;
	}

	stale(): DesignerError {
		return { code: "staleDocument", message: t("ドキュメントが変更されました。更新後のフォームで操作し直してください。", "The document has changed. Try again on the updated form.") };
	}

	private send(message: HostMessage): void {
		if (this.ready) this.env.post(message);
	}

	sendState(): void {
		this.send({ type: "draftState", dirty: this.env.dirty(), conflicted: false, saving: false });
		this.send({ type: "historyState", canUndo: this.env.canUndo(), canRedo: this.env.canRedo() });
		this.send({ type: "clipboardState", available: this.env.clipboard.available });
	}

	/** The form's text changed (an edit, undo, the text editor, the file on disk). */
	changed(): void {
		this.update();
		this.sendState();
	}

	/** Reads the form again and sends it. */
	update(): void {
		const version = this.env.version();
		const parsed = parseSpec(this.env.text(), this.env.contentLanguage());
		if (!parsed.ok) {
			this.latest = undefined;
			this.send({ type: "invalidDocument", version, error: { code: "invalidSpec", message: parsed.message } });
			return;
		}
		this.compose(version, parsed.spec);
		if (!this.nameSynced) {
			this.nameSynced = true;
			void this.syncFormName(version);
		}
	}

	/** Sends the form again as it was read last (its pictures, or the font of new controls, changed). */
	redraw(): void {
		if (this.latest) this.compose(this.latest.version, this.latest.spec);
	}

	/** Once, when the form is opened: writes the file name to a form.name that differs from it. */
	private async syncFormName(version: number): Promise<void> {
		const snapshot = this.current(version);
		const name = this.env.formName;
		if (!snapshot || name === undefined || snapshot.spec.form.name === name || this.busy) return;
		try {
			await this.env.write(applyToSpec(snapshot.spec, [], name).text);
		} catch {
			// The form stays as it is; the next edit tries again.
		}
	}

	/** Builds the Designer document from the spec (and the pictures loaded so far), and sends it. */
	private compose(version: number, spec: ParsedSpec): void {
		const content = this.env.contentLanguage();
		const preview = previewDocument(spec);
		const issues = this.env.pictures?.decorate(spec, preview) ?? [];
		const designer = designerDocument(preview, [...problems(spec), ...problems(spec, issues)], true, content);
		const font = this.env.newControlFont?.();
		if (font) designer.newControlFont = font;
		this.latest = { version, spec, document: designer };
		const editable = !this.env.readOnly?.();
		this.send({
			type: "document",
			version,
			document: designer,
			editable,
			propertyEditable: editable,
			propertyEditorVersion: 1,
			structuralEditable: editable,
			parentEditable: editable,
			pageEditable: editable,
			tabEditable: editable,
			productivityEditable: editable,
			propertyGrid: propertyGrid(spec, this.env.formName),
		});
	}

	/** Applies `operations` to the form of `version`. `beforeWrite` runs after the edit was accepted and before the text changes. */
	async run(version: number, operations: SemanticOperation[], beforeWrite?: () => Promise<void>): Promise<EditOutcome> {
		const snapshot = this.current(version);
		if (!snapshot) return { error: this.stale() };
		try {
			const cancelled = await this.confirmDeletion(snapshot.document, operations);
			if (cancelled) return { error: cancelled };
			if (this.env.version() !== version) return { error: this.stale() };
			const result = applyToSpec(snapshot.spec, operations, this.env.formName);
			if (beforeWrite) {
				await beforeWrite();
				if (this.env.version() !== version) return { error: this.stale() };
			}
			if (!(await this.env.write(result.text))) return { error: { code: "editFailed", message: t("フォームを書き換えられませんでした。", "Could not update the form.") } };
			return result.selectionIds ? { selectionIds: result.selectionIds } : {};
		} catch (error) {
			if (error instanceof EditError) return { error: error.toDesignerError() };
			return { error: { code: "editFailed", message: String(error) } };
		}
	}

	/** Asks before a deletion that takes descendant controls with it. */
	private async confirmDeletion(document: DesignerDocument, operations: SemanticOperation[]): Promise<DesignerError | undefined> {
		const op = operations[0];
		let ids: string[] = [];
		if (op.type === "removeControl" || op.type === "removePage") ids = [op.controlId];
		else if (op.type === "removeControls") ids = op.controlIds;
		else return undefined;
		const deleted = new Set<string>();
		for (const id of ids) for (const d of subtreeIds(document.controls, id)) deleted.add(d);
		const descendants = deleted.size - ids.length;
		if (!descendants) return undefined;
		const names = ids.map((id) => document.controls.find((c) => c.id === id)?.name ?? id).join(", ");
		const yes = await this.env.confirm(t(`「${names}」とその中の ${descendants} 個のコントロールを削除しますか？`, `Delete "${names}" and the ${descendants} control(s) in it?`), t("削除", "Delete"));
		return yes ? undefined : { code: "editCancelled", message: t("削除を取り消しました。", "The deletion was cancelled.") };
	}

	private async clipboardAction(message: Extract<WebviewMessage, { type: "clipboard" }>): Promise<EditOutcome> {
		const snapshot = this.current(message.version);
		if (!snapshot) return { error: this.stale() };
		const { clipboard, projectKey } = this.env;
		try {
			const capture = (ids: string[]): ClipboardContent => {
				const copied = copyControls(snapshot.spec.text, ids);
				const controls = flattenControls((JSON.parse(copied.snapshot.text) as { controls: [] }).controls).map(({ control }) => ({ id: control.id, type: control.type }));
				return { snapshot: copied.snapshot, controls, projectKey, hasPicturePaths: copied.hasPicturePaths };
			};
			const pasteInto = (content: ClipboardContent, parentId: string, offset: number) => {
				if (content.hasPicturePaths && content.projectKey !== projectKey)
					return Promise.resolve({ error: { code: "crossProjectPicture", message: t("画像のパスを持つコントロールは同じプロジェクト内にだけ貼り付けられます。", "Controls with picture paths can only be pasted within the same project.") } });
				const uuid = this.env.uuid?.bind(this.env);
				const op: SemanticOperation = {
					type: "pasteControls",
					snapshot: content.snapshot,
					allocations: uuid ? pasteAllocations(content, snapshot.document, uuid) : pasteAllocations(content, snapshot.document),
					parentId,
					offset: { left: offset, top: offset },
				};
				return this.run(message.version, [op]);
			};
			switch (message.action) {
				case "copy":
					clipboard.write(capture(message.controlIds));
					return {};
				case "cut": {
					const content = capture(message.controlIds);
					const result = await this.run(message.version, [{ type: "removeControls", controlIds: message.controlIds, cascade: true }]);
					if (!result.error) clipboard.write(content);
					return result;
				}
				case "paste": {
					const content = clipboard.read();
					if (!content) return { error: { code: "clipboardEmpty", message: t("クリップボードが空です。", "The clipboard is empty.") } };
					const pasteKey = JSON.stringify([this.env.formKey, message.parentId]);
					const result = await pasteInto(content, message.parentId, clipboard.nextOffset(pasteKey));
					if (!result.error) clipboard.pasted(pasteKey);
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
		return {};
	}

	/** Opens (or appends) the handler of an event in the code-behind (forms/<Name>.ras). */
	private async openEvent(targetId: string | undefined, choose: boolean): Promise<void> {
		const document = this.latest?.document;
		if (!document) throw new Error(t("フォームを読み込めていません。", "The form has not been loaded."));
		const target = eventTarget(document.controls, targetId);
		if (!target) throw new Error(t("このコントロールのイベントは扱えません（カスタム コントロールのハンドラーは手で書いてください）。", "The events of this control are not supported (write handlers of custom controls by hand)."));
		const events = eventsForType(target.type, target.objectName);
		let event: EventDescriptor | undefined = events.find((e) => e.isDefault) ?? events[0];
		if (choose) {
			const sorted = [...events].sort((a, b) => Number(b.isDefault) - Number(a.isDefault));
			const text = await this.env.codeText();
			const i = await this.env.pick(
				t(`${target.objectName} の開くイベント`, `Event of ${target.objectName} to open`),
				sorted.map((e) => ({ label: e.name, description: `(${rasParams(e.signature)})`, detail: findHandler(text, target.objectName, e.name) ? t("ハンドラーがあります", "Has a handler") : undefined })),
			);
			event = i === undefined ? undefined : sorted[i];
		}
		if (!event) return;
		const find = (text: string) => findHandler(text, target.objectName, event!.name);
		let text = await this.env.codeText();
		let handler = find(text);
		if (!handler && this.env.readOnly?.()) throw new Error(t(`${target.objectName} の ${event.name} のハンドラーはありません。`, `${target.objectName} has no handler of ${event.name}.`));
		if (!handler) {
			const style = this.env.codeStyle();
			await this.env.appendCode(handlerText(text, target.objectName, event, bodyIndent(text, style.indent), style.newline));
			text = await this.env.codeText();
			handler = find(text);
		}
		await this.env.openCode(handler?.bodyLine ?? 0);
	}

	/**
	 * A message of the webview. One this host does not know (a Designer of another build) is
	 * answered when it waits for an answer, so that the Designer does not wait for it.
	 */
	async receive(message: unknown): Promise<void> {
		if (!isWebviewMessage(message)) {
			this.unknown(message);
			return;
		}
		const reply = (requestId: number, result: EditOutcome) => this.send({ type: "editResult", requestId, ...result });
		const pictures = this.env.pictures;
		switch (message.type) {
			case "ready": {
				this.ready = true;
				const language = displayLanguage();
				this.send({ type: "localization", strings: designerStringsFor(language), language });
				this.sendState();
				this.update();
				return;
			}
			case "openText":
				await this.env.openText();
				return;
			case "save":
				await this.env.save();
				return;
			case "openProblem":
				await this.env.openText(this.current(message.version)?.document.warnings[message.index]?.range);
				return;
			case "history":
				await this.env.history(message.action);
				reply(message.requestId, {});
				return;
			case "picturePick":
				this.send(
					pictures
						? await pictures.pick(message, this)
						: { type: "pictureSelection", requestId: message.requestId, error: { code: "pictureUnavailable", message: t("ここでは画像を設定できません（VS Code の拡張機能で設定してください）。", "Pictures cannot be set here (set them with the VS Code extension).") } },
				);
				return;
			case "pictureCancel":
				pictures?.cancel();
				return;
			case "resolveConflict":
				return;
			case "openEvent":
				try {
					await this.openEvent(message.targetId, message.choose);
					this.send({ type: "eventResult", requestId: message.requestId });
				} catch (error) {
					this.send({ type: "eventResult", requestId: message.requestId, error: error instanceof Error ? error.message : String(error) });
				}
				return;
			case "pictureCommit":
			case "clipboard":
			case "edit": {
				if (this.busy) {
					reply(message.requestId, { error: { code: "busy", message: t("前の操作を処理しています。", "The previous operation is still being processed.") } });
					return;
				}
				this.busy = true;
				try {
					if (message.type === "pictureCommit")
						reply(message.requestId, pictures ? await pictures.commit(message, this) : { error: { code: "pictureUnavailable", message: t("ここでは画像を設定できません。", "Pictures cannot be set here.") } });
					else if (message.type === "clipboard") reply(message.requestId, await this.clipboardAction(message));
					else reply(message.requestId, await this.run(message.version, message.operations));
				} finally {
					this.busy = false;
				}
				return;
			}
		}
	}

	private unknown(m: unknown): void {
		const request = m as { type?: unknown; requestId?: unknown } | null;
		if (!request || typeof request !== "object" || typeof request.requestId !== "number") return;
		if (request.type !== "edit" && request.type !== "clipboard" && request.type !== "history") return;
		this.send({
			type: "editResult",
			requestId: request.requestId,
			error: { code: "editFailed", message: t("この操作を処理できませんでした。デザイナーを開き直してください。", "Could not process this operation. Open the Designer again.") },
		});
	}
}
