import assert from "node:assert/strict";
import { describe, it } from "node:test";
import { DesignerClipboard } from "../../src/userForm/designerClipboard";
import { DesignerSession } from "../../src/userForm/designerHost";
import type { DesignerEnvironment } from "../../src/userForm/designerHost";
import { formatJson } from "../../src/userForm/jsonSource";
import type { HostMessage } from "../../src/userForm/protocol";
import { newFormSpec } from "../../src/userForm/spec";

type Json = Record<string, any>;

const label = { id: "l1", name: "Label1", type: "Label", caption: "Label1", left: 8, top: 8, width: 72, height: 18 };
const frame = { id: "f1", name: "Frame1", type: "Frame", caption: "Frame1", left: 8, top: 40, width: 144, height: 108 };
const inFrame = { id: "c1", name: "Check1", type: "CheckBox", caption: "Check1", left: 4, top: 4, width: 72, height: 18, parentId: "f1" };

/** A Designer over a form held in memory, as the playground's host is. */
function host(formName = "Main", controls: Json[] = [label], options: { confirm?: boolean; code?: string; clipboard?: DesignerClipboard; projectKey?: string } = {}) {
	let text = formatJson({ ...newFormSpec("Main"), form: { name: "Main", caption: "Main", width: 240, height: 180 }, controls });
	let code = options.code ?? "";
	let version = 1;
	const sent: HostMessage[] = [];
	const asked: string[] = [];
	let opened: number | undefined;
	let ids = 0;
	const env: DesignerEnvironment = {
		text: () => text,
		version: () => version,
		write: async (t) => {
			text = t;
			version++;
			session.changed();
			return true;
		},
		dirty: () => false,
		canUndo: () => false,
		canRedo: () => false,
		history: async () => undefined,
		save: async () => undefined,
		post: (m) => sent.push(m),
		openText: async () => undefined,
		confirm: async (message) => {
			asked.push(message);
			return options.confirm ?? true;
		},
		pick: async () => 0,
		codeText: async () => code,
		appendCode: async (t) => {
			code += t;
		},
		openCode: async (line) => {
			opened = line;
		},
		codeStyle: () => ({ indent: "    ", newline: "\n" }),
		formName,
		formKey: "forms/Main.form.json",
		projectKey: options.projectKey ?? "",
		clipboard: options.clipboard ?? new DesignerClipboard(),
		uuid: () => `id${++ids}`,
		contentLanguage: () => "en",
	};
	const session = new DesignerSession(env);
	return {
		session,
		sent,
		asked,
		spec: (): Json => JSON.parse(text),
		code: () => code,
		opened: () => opened,
		version: () => version,
		last: <T extends HostMessage["type"]>(type: T) => [...sent].reverse().find((m) => m.type === type) as Extract<HostMessage, { type: T }> | undefined,
	};
}

describe("the Designer's host", () => {
	it("sends the form when the webview is ready, and writes the file name to form.name", async () => {
		const h = host("Orders");
		await h.session.receive({ type: "ready" });
		assert.ok(h.last("localization"));
		assert.equal(h.spec().form.name, "Orders");
		assert.equal(h.last("document")?.version, h.version());
	});

	it("turns an edit into new text, and refuses one of an older version", async () => {
		const h = host();
		await h.session.receive({ type: "ready" });
		const v = h.version();
		await h.session.receive({ type: "edit", requestId: 1, version: v, operations: [{ type: "moveControl", controlId: "l1", left: 16, top: 24 }] });
		assert.equal(h.last("editResult")?.error, undefined);
		assert.equal(h.spec().controls[0].left, 16);
		await h.session.receive({ type: "edit", requestId: 2, version: v, operations: [{ type: "moveControl", controlId: "l1", left: 30, top: 30 }] });
		assert.equal(h.last("editResult")?.error?.code, "staleDocument");
	});

	it("asks before deleting a control with controls in it", async () => {
		const h = host("Main", [frame, inFrame], { confirm: false });
		await h.session.receive({ type: "ready" });
		await h.session.receive({ type: "edit", requestId: 1, version: h.version(), operations: [{ type: "removeControls", controlIds: ["f1"], cascade: true }] });
		assert.equal(h.asked.length, 1);
		assert.equal(h.last("editResult")?.error?.code, "editCancelled");
		assert.equal(h.spec().controls.length, 2);
	});

	it("copies and pastes controls, each paste further on", async () => {
		const clipboard = new DesignerClipboard();
		const h = host("Main", [label], { clipboard });
		await h.session.receive({ type: "ready" });
		await h.session.receive({ type: "clipboard", requestId: 1, version: h.version(), action: "copy", controlIds: ["l1"], parentId: "" });
		assert.equal(h.last("clipboardState")?.available, true);
		await h.session.receive({ type: "clipboard", requestId: 2, version: h.version(), action: "paste", controlIds: [], parentId: "" });
		await h.session.receive({ type: "clipboard", requestId: 3, version: h.version(), action: "paste", controlIds: [], parentId: "" });
		const lefts = h.spec().controls.map((c: Json) => c.left);
		assert.deepEqual(lefts, [8, 16, 24]);
	});

	it("does not paste controls with pictures into another project", async () => {
		const clipboard = new DesignerClipboard();
		clipboard.write({ snapshot: { format: "x", text: "{}" } as any, controls: [], projectKey: "a", hasPicturePaths: true });
		const h = host("Main", [label], { clipboard, projectKey: "b" });
		await h.session.receive({ type: "ready" });
		await h.session.receive({ type: "clipboard", requestId: 1, version: h.version(), action: "paste", controlIds: [], parentId: "" });
		assert.equal(h.last("editResult")?.error?.code, "crossProjectPicture");
	});

	it("opens the handler of an event, appending it when there is none", async () => {
		const h = host();
		await h.session.receive({ type: "ready" });
		await h.session.receive({ type: "openEvent", requestId: 1, version: h.version(), targetId: "l1", choose: false });
		assert.equal(h.last("eventResult")?.error, undefined);
		assert.match(h.code(), /@on\("Label1\.Click"\)/);
		assert.equal(typeof h.opened(), "number");
		const once = h.code();
		await h.session.receive({ type: "openEvent", requestId: 2, version: h.version(), targetId: "l1", choose: false });
		assert.equal(h.code(), once);
	});

	it("answers an edit it does not know, and says pictures cannot be set without them", async () => {
		const h = host();
		await h.session.receive({ type: "ready" });
		await h.session.receive({ type: "edit", requestId: 7 });
		assert.equal(h.last("editResult")?.requestId, 7);
		assert.equal(h.last("editResult")?.error?.code, "editFailed");
		await h.session.receive({ type: "pictureCommit", requestId: 8, version: h.version(), token: "t", controlId: "l1", field: "picture" });
		assert.equal(h.last("editResult")?.error?.code, "pictureUnavailable");
	});
});
