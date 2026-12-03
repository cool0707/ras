import assert from "node:assert/strict";
import { afterEach, describe, it } from "node:test";
import { minimumEditHeight } from "../../src/userForm/editHeight";
import { applyOperations } from "../../src/userForm/engine";
import { contentLanguageOf, displayLanguage, languageOf, setDisplayLanguage, t, targetCodepage } from "../../src/userForm/i18n";
import { formatJson } from "../../src/userForm/jsonSource";
import { designerDocument } from "../../src/userForm/model";
import { designerStrings, designerStringsFor } from "../../src/userForm/protocol";
import { newFormSpec, parseSpec, previewDocument, problems } from "../../src/userForm/spec";
import { createControl, defaultControlFont, fallbackNewFont, fallbackNewFontFor } from "../../src/userForm/toolbox";

const japanese = /[぀-ヿ一-鿿]/;

// Each test file runs in a process of its own; the language is put back after each test.
afterEach(() => setDisplayLanguage("ja"));

describe("languages", () => {
	it("are Japanese only for a Japanese tag, and Japanese until set", () => {
		assert.equal(displayLanguage(), "ja");
		assert.equal(languageOf("ja-JP"), "ja");
		assert.equal(languageOf("JA"), "ja");
		assert.equal(languageOf("en-US"), "en");
		assert.equal(languageOf("de"), "en");
		assert.equal(languageOf(undefined), "ja");
		assert.equal(t("日本語", "English"), "日本語");
		setDisplayLanguage("en-GB");
		assert.equal(t("日本語", "English"), "English");
	});

	it("of the content follow ras.toml's code page", () => {
		assert.equal(targetCodepage('[package]\nname = "x"\n'), undefined);
		assert.equal(targetCodepage('[target]\nhost = "excel"\ncodepage = 1252 # Western\n[build]\ncodepage = 932\n'), 1252);
		assert.equal(targetCodepage("target.codepage = 1252\n"), 1252);
		assert.equal(contentLanguageOf(undefined), "ja");
		assert.equal(contentLanguageOf(932), "ja");
		assert.equal(contentLanguageOf(1252), "en");
	});
});

describe("English", () => {
	it("has every Designer string, with no Japanese left", () => {
		const en = designerStringsFor("en");
		assert.deepEqual(Object.keys(en).sort(), Object.keys(designerStrings).sort());
		for (const [key, value] of Object.entries(en)) assert.ok(value && !japanese.test(value), `${key}: ${value}`);
		assert.equal(designerStringsFor("ja").header, "RAS ユーザーフォーム デザイナー");
		assert.equal(en.header, "RAS user form designer");
	});

	it("is used for problems and edit errors once the display language is English", () => {
		setDisplayLanguage("en");
		const parsed = parseSpec("{");
		assert.ok(!parsed.ok);
		assert.match(parsed.message, /^JSON syntax error \(line 1, column 2\)/);
		const spec = parseSpec(formatJson({ ...newFormSpec("Main"), controls: [{ id: "a", name: "a", type: "Nothing" }] }));
		assert.ok(spec.ok);
		const messages = problems(spec.spec).map((p) => p.message ?? "");
		assert.ok(messages.length > 0);
		for (const message of messages) assert.ok(!japanese.test(message), message);
		assert.throws(() => applyOperations(formatJson(newFormSpec("Main")), [{ type: "removeControl", controlId: "x", cascade: false }]), /The control was not found/);
	});
});

describe("default fonts", () => {
	it("of new controls follow the content language", () => {
		assert.deepEqual(fallbackNewFont, { name: "Yu Gothic UI", size: 10 });
		assert.deepEqual(fallbackNewFontFor("en"), { name: "Segoe UI", size: 10 });
		const parsed = parseSpec(formatJson(newFormSpec("Main")));
		assert.ok(parsed.ok);
		const made = (language?: "ja" | "en") =>
			createControl(designerDocument(previewDocument(parsed.spec), [], false, language), "Label", 12, 12, false, () => "1")?.font;
		assert.deepEqual(made(), { name: "Yu Gothic UI", size: 10 });
		assert.deepEqual(made("en"), { name: "Segoe UI", size: 10 });
	});

	it("RAS writes for a control without one decide the height an edit field needs", () => {
		assert.deepEqual(defaultControlFont("ja"), { name: "Yu Gothic UI", size: 10, charset: 128 });
		assert.deepEqual(defaultControlFont("en"), { name: "Segoe UI", size: 10, charset: 0 });
		assert.equal(minimumEditHeight("TextBox", undefined), 18.75);
		assert.equal(minimumEditHeight("TextBox", undefined, false, "en"), 18.75);
		const box = { id: "t", name: "t", type: "TextBox", left: 0, top: 0, width: 60, height: 18 };
		const warned = (language?: "ja" | "en") => {
			const parsed = parseSpec(formatJson({ ...newFormSpec("Main"), controls: [box] }), language);
			assert.ok(parsed.ok);
			return parsed.spec.issues.some((i) => i.code === "UFV022");
		};
		assert.equal(warned(), true);
		assert.equal(warned("en"), true);
		assert.equal(minimumEditHeight("TextBox", { name: "Tahoma", size: 8 }), 15);
	});
});
