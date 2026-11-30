// FormSpec v1 (forms/<Name>.form.json): parsing, normalisation to the flat
// control list, validation (the UFVxxx rules) and Property Grid metadata.
//
// Ported from xlflow's internal/vba/userforms/spec and spec/edit
// (https://github.com/harumiWeb/xlflow, MIT License, Copyright (c) 2026 harumiWeb).

import {
	colorError,
	controlProperties,
	documentProperties,
	editableControlProperties,
	editableFormProperties,
	editableTabProperties,
	formObservedProperties,
	formProperties,
	lookupControlContract,
	lookupControlContractByProgId,
	lookupProperty,
	propertyDescriptor,
	tabProperties,
	commonControlProperties,
	controlContracts,
} from "./contract";
import type { PropertyContract, ValueType } from "./contract";
import { minimumEditHeight } from "./editHeight";
import { t } from "./i18n";
import type { Language } from "./i18n";
import { parseAnchor } from "./anchor";
import type { JsonNode, JsonValue } from "./jsonSource";
import { JsonSyntaxError, nodeAtPath, offsetToPosition, parseJson } from "./jsonSource";
import type {
	DesignerProblem,
	FontValue,
	PreviewDocument,
	PropertyGridData,
	PropertyState,
	PropertyTarget,
	SpecControl,
} from "./protocol";

export type JsonObject = { [key: string]: JsonValue };
export const FORM_KIND = "ras.userform";

export interface ValidationIssue {
	code: string;
	severity: "error" | "warning";
	message: string;
	field: string;
	suggestion?: string;
}

export const isObject = (value: unknown): value is JsonObject =>
	typeof value === "object" && value !== null && !Array.isArray(value);

/** A control of the flat model together with the JSON object it came from. */
export interface ControlRecord {
	control: SpecControl & { zIndex: number };
	raw: JsonObject;
	/** Field path of the raw object, e.g. `controls[2]` or `controls[0].controls[1]`. */
	path: string;
	/** True when the control sits in a legacy nested `controls` array. */
	nested: boolean;
}

export interface ParsedSpec {
	text: string;
	root: JsonObject;
	node: JsonNode;
	form: JsonObject;
	records: ControlRecord[];
	issues: ValidationIssue[];
	/** The content language (the project's code page): MSForms' font for a control without one. Omitted: Japanese. */
	contentLanguage?: Language;
}

export type ParseResult = { ok: true; spec: ParsedSpec } | { ok: false; message: string; offset?: number };

/**
 * Parses the source and checks just enough shape for the Designer to render it.
 * `contentLanguage` is the project's (its code page); omitted, Japanese.
 */
export function parseSpec(text: string, contentLanguage?: Language): ParseResult {
	let parsed: { value: JsonValue; node: JsonNode };
	try {
		parsed = parseJson(text);
	} catch (error) {
		if (error instanceof JsonSyntaxError) {
			const at = offsetToPosition(text, error.offset);
			return { ok: false, message: t(`JSON の構文エラー（${at.line + 1} 行 ${at.character + 1} 列）: ${error.message}`, `JSON syntax error (line ${at.line + 1}, column ${at.character + 1}): ${error.message}`), offset: error.offset };
		}
		throw error;
	}
	const root = parsed.value;
	if (!isObject(root)) return { ok: false, message: t("FormSpec のルートはオブジェクトでなければなりません。", "The root of a FormSpec must be an object") };
	if (!isObject(root.form)) return { ok: false, message: t("form オブジェクトがありません。", "There is no form object") };
	if (typeof root.form.name !== "string" || !root.form.name.trim()) return { ok: false, message: t("form.name がありません。", "There is no form.name") };
	if (!Array.isArray(root.controls)) return { ok: false, message: t("controls 配列がありません。", "There is no controls array") };
	const records = flattenControls(root.controls);
	const spec: ParsedSpec = { text, root, node: parsed.node, form: root.form, records, issues: validateSpec(root, contentLanguage) };
	if (contentLanguage) spec.contentLanguage = contentLanguage;
	return { ok: true, spec };
}

/** Flattens legacy nested `controls`, fills IDs and zIndex like NormalizeFormSpec. */
export function flattenControls(controls: JsonValue[]): ControlRecord[] {
	const used = new Set<string>();
	let next = 1;
	const uniqueId = (name: string) => {
		const base = (name.trim() || "control").replace(/ /g, "_").toLowerCase();
		if (!used.has(base)) {
			used.add(base);
			return base;
		}
		for (;;) {
			const id = `${base}_${String(next++).padStart(3, "0")}`;
			if (!used.has(id)) {
				used.add(id);
				return id;
			}
		}
	};
	const result: ControlRecord[] = [];
	const visit = (items: JsonValue[], path: string, inherited: string | undefined, nested: boolean) => {
		items.forEach((item, index) => {
			if (!isObject(item)) return;
			const name = typeof item.name === "string" ? item.name : "";
			const rawId = typeof item.id === "string" ? item.id.trim() : "";
			const id = rawId || uniqueId(name);
			if (rawId) used.add(rawId);
			const parentId = typeof item.parentId === "string" && item.parentId.trim() ? item.parentId.trim() : inherited;
			const control = { ...(item as unknown as SpecControl), id, name, type: typeof item.type === "string" ? item.type : "" } as SpecControl & {
				zIndex: number;
			};
			delete (control as { controls?: unknown }).controls;
			if (parentId) control.parentId = parentId;
			else delete control.parentId;
			control.zIndex = typeof item.zIndex === "number" ? item.zIndex : index;
			result.push({ control, raw: item, path: `${path}[${index}]`, nested });
			if (Array.isArray(item.controls)) visit(item.controls, `${path}[${index}].controls`, id, true);
		});
	};
	visit(controls, "controls", undefined, false);
	return result;
}

export function previewDocument(spec: ParsedSpec): PreviewDocument {
	const form = spec.form;
	const pick = <T>(value: unknown, guard: (v: unknown) => boolean): T | undefined => (guard(value) ? (value as T) : undefined);
	const num = (v: unknown) => typeof v === "number" && Number.isFinite(v);
	return {
		form: {
			name: String(form.name),
			caption: pick<string>(form.caption, (v) => typeof v === "string"),
			width: pick<number>(form.width, num),
			height: pick<number>(form.height, num),
			font: pick(form.font, isObject),
			foreColor: pick(form.foreColor, (v) => colorError(v) === undefined),
			backColor: pick(form.backColor, (v) => colorError(v) === undefined),
			borderStyle: pick<number>(form.borderStyle, num),
			borderColor: pick(form.borderColor, (v) => colorError(v) === undefined),
			specialEffect: pick<number>(form.specialEffect, num),
			picture: pick(form.picture, isObject),
			pictureAlignment: pick<number>(form.pictureAlignment, num),
			pictureSizeMode: pick<number>(form.pictureSizeMode, num),
			pictureTiling: pick<boolean>(form.pictureTiling, (v) => typeof v === "boolean"),
			sizeLimits: formSizeLimits(form),
		},
		controls: spec.records.map(({ control }) => {
			const copy = { ...control };
			for (const key of ["left", "top", "width", "height"] as const) if (!num(copy[key])) delete copy[key];
			for (const key of ["foreColor", "backColor"] as const) if (copy[key] !== undefined && colorError(copy[key])) delete copy[key];
			if (copy.font !== undefined && !isObject(copy.font)) delete copy.font;
			if (copy.list !== undefined && !valueMatchesType(copy.list, "listItems")) delete copy.list;
			return copy;
		}),
	};
}

/** Validation issues with their source range, for the Problems panel. */
export function problems(spec: ParsedSpec, issues: ValidationIssue[] = spec.issues): DesignerProblem[] {
	return issues.map((issue) => {
		const node = nodeAtPath(spec.node, issue.field);
		const start = node?.keyStart ?? node?.start ?? 0;
		const end = node?.end ?? start;
		return {
			code: issue.code,
			severity: issue.severity,
			message: issue.message,
			field: issue.field,
			...(issue.suggestion ? { suggestion: issue.suggestion } : {}),
			range: { start: offsetToPosition(spec.text, start), end: offsetToPosition(spec.text, end) },
		};
	});
}

// ---------------------------------------------------------------------------
// Validation (spec.go validateRawFormSpec and friends)
// ---------------------------------------------------------------------------

const issue = (code: string, severity: "error" | "warning", message: string, field: string, suggestion?: string): ValidationIssue => ({
	code,
	severity,
	message,
	field,
	...(suggestion ? { suggestion } : {}),
});

const isNumber = (v: unknown) => typeof v === "number" && Number.isFinite(v);
const isInteger = (v: unknown) => isNumber(v) && Number.isInteger(v);

function valueMatchesType(value: unknown, type: ValueType): boolean {
	if (value === null) return true;
	switch (type) {
		case "any":
			return true;
		case "string":
			return typeof value === "string";
		case "number":
			return isNumber(value);
		case "integer":
			return isInteger(value);
		case "boolean":
			return typeof value === "boolean";
		case "stringArray":
			return Array.isArray(value) && value.every((item) => typeof item === "string");
		case "listItems":
			return Array.isArray(value) && value.every((item) => typeof item === "string" || (Array.isArray(item) && item.every((column) => typeof column === "string")));
		case "object":
			return isObject(value);
		case "objectArray":
			return Array.isArray(value) && value.every(isObject);
	}
}

const typeLabels: Record<ValueType, [string, string]> = {
	string: ["文字列", "a string"],
	number: ["数値", "a number"],
	integer: ["整数", "an integer"],
	boolean: ["真偽値", "a boolean"],
	any: ["任意の値", "any value"],
	stringArray: ["文字列の配列", "an array of strings"],
	listItems: ["文字列か、文字列の配列（各列）の配列", "an array of strings or of string arrays (columns)"],
	object: ["オブジェクト", "an object"],
	objectArray: ["オブジェクトの配列", "an array of objects"],
};
const typeLabel = (type: ValueType) => t(...typeLabels[type]);

const join = (base: string, key: string) => (base ? `${base}.${key}` : key);

function lookupRaw(root: JsonObject, key: string): [JsonValue, boolean] {
	if (Object.hasOwn(root, key)) return [root[key], true];
	const found = Object.keys(root).find((k) => k.trim().toLowerCase() === key.toLowerCase());
	return found === undefined ? [null, false] : [root[found], true];
}

/**
 * UFV023: a Single border and an effect. MSForms draws one edge, and the VBA editor puts back
 * the other property when one is set; generation keeps the border.
 */
function edgeIssues(root: JsonObject, path: string): ValidationIssue[] {
	const [border] = lookupRaw(root, "borderStyle");
	const [effect] = lookupRaw(root, "specialEffect");
	if (border !== 1 || typeof effect !== "number" || effect === 0) return [];
	return [
		issue(
			"UFV023",
			"warning",
			t(`${path}.specialEffect（${effect}）は borderStyle 1（Single）と同時には使えません。MSForms は縁を 1 つしか描かず、Excel では一方を設定するともう一方が戻ります。`, `${path}.specialEffect (${effect}) cannot be used together with borderStyle 1 (Single). MSForms draws only one edge, and Excel puts one back when the other is set.`),
			`${path}.specialEffect`,
			t("borderStyle を優先し、平面として書き込みます。立体にするなら borderStyle を 0 にしてください。", "borderStyle wins and the form is written flat. For a 3D effect, set borderStyle to 0."),
		),
	];
}

function supportMessage(field: string, level: string): string {
	switch (level) {
		case "best-effort":
			return t(`${field} は Excel で同じにならないことがあります。生成したフォームを Excel で確かめてください。`, `${field} may not look the same in Excel. Check the generated form in Excel.`);
		case "observed-only":
			return t(`${field} はブックから読み取った値の記録で、フォームの生成では再現されないことがあります。`, `${field} records a value read from the workbook and may not be reproduced when the form is generated.`);
	}
	return t(`${field} の内容は検査されません。`, `The contents of ${field} are not checked.`);
}

function validateObject(root: JsonObject, properties: Record<string, PropertyContract>, path: string): ValidationIssue[] {
	const issues: ValidationIssue[] = [];
	for (const key of Object.keys(root).sort()) {
		const value = root[key];
		const field = join(path, key);
		const contract = lookupProperty(properties, key);
		if (!contract) {
			if (path === "form" && key.toLowerCase() === "build") {
				issues.push(issue("UFV001", "error", t("form.build はスキーマから削除されました。", "form.build has been removed from the schema"), field, t("form.build.caption は form.caption に、clientWidth/clientHeight は form.width/form.height に移してください。", "Move form.build.caption to form.caption, and clientWidth/clientHeight to form.width/form.height.")));
				continue;
			}
			issues.push(issue("UFV001", "error", t(`${field} は FormSpec で定義されていない項目です。`, `${field} is not defined by FormSpec`), field, t("項目を削除するか、カスタムの値は properties の下に移してください。", "Remove the item, or move custom values under properties.")));
			continue;
		}
		if (!valueMatchesType(value, contract.valueType)) {
			issues.push(issue("UFV002", "error", t(`${field} は${typeLabel(contract.valueType)}でなければなりません。`, `${field} must be ${typeLabel(contract.valueType)}`), field));
			continue;
		}
		if (value !== null && contract.allowedValues?.length && !contract.allowedValues.includes(String(value)))
			issues.push(issue("UFV003", "error", t(`${field} は次のいずれかでなければなりません: ${contract.allowedValues.join(", ")}`, `${field} must be one of: ${contract.allowedValues.join(", ")}`), field));
		if (typeof value === "number" && ((contract.minimum !== undefined && value < contract.minimum) || (contract.maximum !== undefined && value > contract.maximum)))
			issues.push(issue("UFV021", "error", t(`${field} は ${contract.minimum}〜${contract.maximum} でなければなりません。`, `${field} must be between ${contract.minimum} and ${contract.maximum}`), field));
		if (value !== null && contract.children && isObject(value)) issues.push(...validateObject(value, contract.children, field));
		if (contract.support !== "supported" && contract.support !== "snapshot-only")
			issues.push(issue("UFV013", "warning", supportMessage(field, contract.support), field));
	}
	for (const key of Object.keys(properties).sort()) {
		if (properties[key].required && !lookupRaw(root, key)[1]) issues.push(issue("UFV004", "error", t(`${join(path, key)} は必須です。`, `${join(path, key)} is required`), join(path, key)));
	}
	return issues;
}

/**
 * UFV027: the least size of the form is above the greatest, or the form's size is outside them
 * (crates/ras-form/src/validate.rs, spec §14.11.17).
 */
function validateSizeLimits(form: JsonObject): ValidationIssue[] {
	const issues: ValidationIssue[] = [];
	const limits = formSizeLimits(form);
	for (const [axis, size, min, max] of [
		["Width", form.width, limits.minWidth, limits.maxWidth],
		["Height", form.height, limits.minHeight, limits.maxHeight],
	] as const) {
		if (min > 0 && max > 0 && min > max) {
			issues.push(issue("UFV027", "error", t(`form.minimum${axis} は form.maximum${axis} 以下にしてください。`, `form.minimum${axis} must not be greater than form.maximum${axis}`), `form.minimum${axis}`));
			continue;
		}
		const field = axis.toLowerCase();
		const value = typeof size === "number" ? size : axis === "Width" ? 240 : 180;
		if (min > 0 && value < min) issues.push(issue("UFV027", "error", t(`form.${field} ${value} が form.minimum${axis} ${min} より小さくなっています。`, `form.${field} ${value} is less than form.minimum${axis} ${min}`), `form.${field}`));
		else if (max > 0 && value > max) issues.push(issue("UFV027", "error", t(`form.${field} ${value} が form.maximum${axis} ${max} より大きくなっています。`, `form.${field} ${value} is greater than form.maximum${axis} ${max}`), `form.${field}`));
	}
	return issues;
}

/** The least and greatest inside size of a form in points (spec §14.11.17); 0 is no limit. */
export function formSizeLimits(form: Record<string, unknown>): { minWidth: number; minHeight: number; maxWidth: number; maxHeight: number } {
	const limit = (key: string) => {
		const [value] = lookupRaw(form as JsonObject, key);
		return typeof value === "number" && Number.isFinite(value) && value > 0 ? value : 0;
	};
	return { minWidth: limit("minimumWidth"), minHeight: limit("minimumHeight"), maxWidth: limit("maximumWidth"), maxHeight: limit("maximumHeight") };
}

function validFormDimension(value: number): boolean {
	return Number.isFinite(value) && value >= 0 && Math.round((value * 2540) / 72) <= 2 ** 31 - 1;
}

function validateFormDimensions(form: JsonObject): ValidationIssue[] {
	const issues: ValidationIssue[] = [];
	const check = (object: JsonObject, key: string, path: string) => {
		const [value, present] = lookupRaw(object, key);
		if (present && isNumber(value) && !validFormDimension(value as number))
			issues.push(issue("UFV016", "error", t(`${path} は 0 以上の有限の値で、HIMETRIC に変換できる範囲でなければなりません。`, `${path} must be a finite value of 0 or more, within the range that converts to HIMETRIC`), path));
	};
	for (const key of ["width", "height", "minimumWidth", "minimumHeight", "maximumWidth", "maximumHeight"]) check(form, key, `form.${key}`);
	const [observed] = lookupRaw(form, "observed");
	if (isObject(observed))
		for (const key of ["width", "height", "insideWidth", "insideHeight", "clientWidth", "clientHeight"]) check(observed, key, `form.observed.${key}`);
	return issues;
}

function validateFont(font: unknown, path: string): ValidationIssue[] {
	if (!isObject(font)) return [];
	const issues: ValidationIssue[] = [];
	const size = font.size;
	if (typeof size === "number" && !(size > 0 && size <= 3276.75))
		issues.push(issue("UFV021", "error", t("フォント サイズは 0 より大きく 3276.75 ポイント以下でなければなりません。", "The font size must be greater than 0 and at most 3276.75 points"), `${path}.size`));
	const charset = font.charset;
	if (typeof charset === "number" && !(charset >= 0 && charset <= 255))
		issues.push(issue("UFV021", "error", t("フォントの charset は 0〜255 の整数でなければなりません。", "The font charset must be an integer from 0 to 255"), `${path}.charset`));
	const name = font.name;
	if (typeof name === "string" && (new TextEncoder().encode(name).length > 255 || name.includes("\0")))
		issues.push(issue("UFV021", "error", t("フォント名は 255 バイト以下で、NUL を含めることはできません。", "The font name must be at most 255 bytes and cannot contain NUL"), `${path}.name`));
	return issues;
}

function validateTyped(object: JsonObject, path: string, properties: Record<string, PropertyContract>, type?: string): ValidationIssue[] {
	const issues = validateFont(object.font, `${path}.font`);
	for (const name of ["foreColor", "backColor"]) {
		if (object[name] === undefined || object[name] === null) continue;
		if (!properties[name]) continue;
		const error = colorError(object[name]);
		if (error) issues.push(issue("UFV021", "error", error, `${path}.${name}`));
	}
	if (type && isObject(object.properties)) {
		for (const name of ["font", "foreColor", "backColor", "borderColor", "textAlign", "borderStyle", "pictureAlignment", "pictureSizeMode"]) {
			if (object[name] === undefined || object[name] === null) continue;
			const [legacy, present] = lookupRaw(object.properties, name);
			if (present && !legacyEqual(name, object[name], legacy))
				issues.push(issue("UFV021", "error", t("型付きのプロパティと properties の値が矛盾しています。", "The typed property and the value in properties disagree"), `${path}.${name}`));
		}
	}
	return issues;
}

function legacyEqual(name: string, typed: JsonValue, legacy: JsonValue): boolean {
	if ((name === "foreColor" || name === "backColor" || name === "borderColor") && isObject(typed) && typeof legacy === "number") {
		const ole = colorToOle(typed);
		if (ole === undefined) return false;
		return legacy === ole || legacy === (ole > 0x7fffffff ? ole - 2 ** 32 : ole);
	}
	return JSON.stringify(typed) === JSON.stringify(legacy);
}

export function colorToOle(color: JsonObject): number | undefined {
	if (colorError(color)) return undefined;
	const value = String(color.value);
	if (color.kind === "rgb") {
		const n = parseInt(value.slice(1), 16);
		return ((n & 255) << 16) | (n & 0xff00) | (n >> 16);
	}
	if (color.kind === "system") return 0x80000000 + (systemColorIndex(value) ?? 0);
	return parseInt(value.slice(2), 16);
}
function systemColorIndex(name: string): number | undefined {
	const table = ["scrollBar", "desktop", "activeCaption", "inactiveCaption", "menu", "window", "windowFrame", "menuText", "windowText", "captionText", "activeBorder", "inactiveBorder", "appWorkspace", "highlight", "highlightText", "buttonFace", "buttonShadow", "grayText", "buttonText", "inactiveCaptionText", "buttonHighlight", "buttonDarkShadow", "buttonLight", "infoText", "infoBackground", "", "hotLight", "gradientActiveCaption", "gradientInactiveCaption", "menuHighlight", "menuBar"];
	const index = table.indexOf(name);
	return index < 0 ? undefined : index;
}

interface RawRef {
	path: string;
	id: string;
	parentId: string;
	name: string;
	type: string;
	progId: string;
	selectedIndex?: number;
	/** A TextBox's placeholder that is not empty (written as a label `<name>_Placeholder`). */
	placeholder?: boolean;
	childrenKnown: boolean;
}

function validateControls(items: JsonValue, path: string, inherited: string): [RawRef[], ValidationIssue[]] {
	if (!Array.isArray(items)) return [[], []];
	const refs: RawRef[] = [];
	const issues: ValidationIssue[] = [];
	items.forEach((item, index) => {
		const itemPath = `${path}[${index}]`;
		if (!isObject(item)) {
			issues.push(issue("UFV002", "error", t(`${itemPath} はオブジェクトでなければなりません。`, `${itemPath} must be an object`), itemPath));
			return;
		}
		const [r, i] = validateControl(item, itemPath, inherited);
		refs.push(...r);
		issues.push(...i);
	});
	return [refs, issues];
}

const str = (value: unknown) => (typeof value === "string" ? value.trim() : "");

function validateControl(control: JsonObject, path: string, inherited: string): [RawRef[], ValidationIssue[]] {
	const type = str(control.type);
	const progId = str(control.progId);
	const issues = validateControlProperties(control, type, progId, path);
	const ref: RawRef = {
		path,
		id: str(control.id),
		parentId: str(control.parentId) || inherited,
		name: str(control.name),
		type,
		progId,
		childrenKnown: false,
	};
	const [selected, hasSelected] = lookupRaw(control, "selectedIndex");
	if (hasSelected && isInteger(selected)) ref.selectedIndex = selected as number;
	const [placeholder] = lookupRaw(control, "placeholder");
	if (type.toLowerCase() === "textbox" && typeof placeholder === "string" && placeholder !== "") ref.placeholder = true;
	const refs = [ref];
	if (isObject(control.observed)) issues.push(...validateObservedControl(control.observed, type, progId, `${path}.observed`));
	if (control.controls !== undefined) {
		ref.childrenKnown = true;
		issues.push(issue("UFV013", "warning", t(`${path}.controls は旧形式の入れ子のコントロール構造です。`, `${path}.controls is the old nested control structure`), `${path}.controls`, t("parentId を使ったフラットな controls 配列を使ってください。", "Use a flat controls array with parentId.")));
		const [childRefs, childIssues] = validateControls(control.controls, `${path}.controls`, ref.id);
		refs.push(...childRefs);
		issues.push(...childIssues);
	}
	return [refs, issues];
}

function genericCustom(properties: Record<string, PropertyContract>) {
	const make = (valueType: ValueType, description: string): PropertyContract => ({ valueType, required: false, support: "custom/unchecked", description, authoring: false });
	properties.caption = make("string", "Generic custom control caption.");
	properties.text = make("string", "Generic custom control text.");
	properties.value = make("any", "Generic custom control value.");
}

function knownControlPropertyName(name: string): boolean {
	return (
		lookupProperty(commonControlProperties, name) !== undefined ||
		Object.values(controlContracts).some((c) => lookupProperty(c.properties, name) !== undefined)
	);
}

function markUnsupported(issues: ValidationIssue[], type: string) {
	for (const item of issues) {
		if (item.code !== "UFV001") continue;
		const name = item.field.slice(item.field.lastIndexOf(".") + 1);
		if (!knownControlPropertyName(name)) continue;
		item.code = "UFV005";
		item.message = t(`${item.field} はコントロールの種類 ${type} では使えません。`, `${item.field} cannot be used with the control type ${type}`);
		item.suggestion = t("プロパティを削除するか、それを持つ種類のコントロールを使ってください。", "Remove the property, or use a control type that has it.");
	}
}

function validateControlProperties(control: JsonObject, type: string, progId: string, path: string): ValidationIssue[] {
	const builtIn = lookupControlContract(type);
	let allowed: Record<string, PropertyContract> = { ...commonControlProperties };
	if (builtIn) allowed = controlProperties(type);
	else if (progId && !lookupControlContractByProgId(progId)) genericCustom(allowed);
	const issues = validateObject(control, allowed, path);
	for (const field of ["picture", "mouseIcon"]) {
		const [picture, hasPicture] = lookupRaw(control, field);
		if (hasPicture) issues.push(...validatePicture(picture, type, `${path}.${field}`, Object.hasOwn(controlProperties(type), field)));
	}
	const [tabs, hasTabs] = lookupRaw(control, "tabs");
	if (hasTabs) issues.push(...validateTabs(tabs, `${path}.tabs`));
	issues.push(...validateSelectedIndex(control, type, path));
	if (builtIn) {
		markUnsupported(issues, type);
		issues.push(...validateTyped(control, path, allowed, type));
		for (const name of ["textAlign", "borderStyle", "pictureAlignment", "pictureSizeMode"]) {
			const contract = allowed[name];
			const value = control[name];
			if (contract && value !== undefined && value !== null && contract.allowedValues && !contract.allowedValues.includes(String(value)))
				issues.push(issue("UFV021", "error", t("値がプロパティの列挙範囲の外にあります。", "The value is outside the property's enumeration"), `${path}.${name}`));
		}
		if (typeof control.passwordChar === "string" && control.passwordChar.length > 1)
			issues.push(issue("UFV021", "error", t("passwordChar は 1 文字にしてください。", "passwordChar must be a single character"), `${path}.passwordChar`));
		// AddItem and List(row, column) fill at most 10 columns of a list not bound to cells.
		if (Array.isArray(control.list))
			control.list.forEach((item, index) => {
				if (Array.isArray(item) && (item.length < 1 || item.length > 10))
					issues.push(issue("UFV021", "error", t("list の項目の列は 1〜10 個にしてください。", "A list item must have 1 to 10 columns"), `${path}.list[${index}]`));
			});
		if (typeof control.columnWidths === "string" && control.columnWidths.trim() && !/^\s*(-1|[\d.]+\s*(pt|in|cm)?)?\s*(;\s*(-1|[\d.]+\s*(pt|in|cm)?)?\s*)*$/i.test(control.columnWidths))
			issues.push(issue("UFV021", "error", t("columnWidths は ; で区切った幅（pt、in、cm の単位を付けられます）にしてください。", "columnWidths must be widths separated by ; (units pt, in and cm are allowed)"), `${path}.columnWidths`));
		// MSForms refuses AddItem on a list that comes from cells.
		if (typeof control.rowSource === "string" && control.rowSource && Array.isArray(control.list) && control.list.length > 0)
			issues.push(issue("UFV021", "error", t("rowSource を指定したコントロールには list を書けません（項目はセル範囲から読み込まれます）。", "A control with rowSource cannot have list (its items are read from the cell range)"), `${path}.list`));
		if ((type === "SpinButton" || type === "ScrollBar") && typeof control.value === "number") {
			const min = typeof control.min === "number" ? control.min : 0;
			const max = typeof control.max === "number" ? control.max : type === "SpinButton" ? 100 : 32767;
			const [lo, hi] = [Math.min(min, max), Math.max(min, max)];
			if (control.value < lo || control.value > hi)
				issues.push(issue("UFV021", "error", t(`value は min と max の間（${lo}〜${hi}）にしてください。`, `value must be between min and max (${lo} to ${hi})`), `${path}.value`));
		}
		if (type === "ProgressBar") issues.push(...progressIssues(control, path));
		if (type === "FilePicker") issues.push(...pickerIssues(control, path));
		issues.push(...edgeIssues(control, path));
		const [anchor, hasAnchor] = lookupRaw(control, "anchor");
		if (hasAnchor && typeof anchor === "string" && Object.hasOwn(allowed, "anchor") && !parseAnchor(anchor))
			issues.push(
				issue(
					"UFV026",
					"error",
					t(`${path}.anchor "${anchor}" はアンカーの指定ではありません。`, `${path}.anchor "${anchor}" is not an anchor`),
					`${path}.anchor`,
					t("top・bottom・left・right をカンマで区切って並べるか、none を書いてください（例: \"top,left,right\"）。", "List top, bottom, left and right separated by commas, or write none (for example \"top,left,right\")."),
				),
			);
		const font = control.font ?? (isObject(control.properties) ? control.properties.font : undefined);
		const multiLine = control.multiLine === true || (isObject(control.properties) && control.properties.multiLine === true);
		const minimum = minimumEditHeight(type, font, multiLine, validationLanguage);
		if (minimum !== undefined && typeof control.height === "number" && control.height < minimum)
			issues.push(
				issue(
					"UFV022",
					"warning",
					t(`${path}.height（${control.height} pt）はフォントに対して低すぎます。Excel では文字が欠け、端に線が残ります。`, `${path}.height (${control.height} pt) is too low for the font. In Excel the text is clipped and stray lines are left along the edge.`),
					`${path}.height`,
					t(`${minimum} pt 以上にしてください（デザイナーでフォントやサイズを変えると自動で調整されます）。`, `Make it ${minimum} pt or more (the designer adjusts it when you change the font or size there).`),
				),
			);
	}
	if (type && progId) {
		const byProgId = lookupControlContractByProgId(progId);
		if (byProgId && byProgId.type.toLowerCase() !== type.toLowerCase())
			issues.push(issue("UFV012", "error", t(`${path}.progId "${progId}" は ${byProgId.type} 用で、${type} 用ではありません。`, `${path}.progId "${progId}" is for ${byProgId.type}, not for ${type}`), `${path}.progId`, t("type に合う ProgID を使うか、type を ProgID に合わせてください。", "Use a ProgID that matches type, or change type to match the ProgID.")));
	}
	if (type && !builtIn) {
		const unsupported = control.unsupported;
		if (type.toLowerCase() === "control" && !progId && Array.isArray(unsupported) && unsupported.includes("controlType"))
			issues.push(issue("UFV015", "warning", t(`${path} は種類を復元できなかったコントロールのスナップショット用の代替です。`, `${path} is a snapshot stand-in for a control whose type could not be restored`), `${path}.type`));
		else if (!progId)
			issues.push(issue("UFV006", "error", t(`${path}.type "${type}" は対応する組み込みコントロールの種類ではありません。`, `${path}.type "${type}" is not a supported built-in control type`), `${path}.type`, t("組み込みの種類を使うか、カスタムの progId を指定してください。", "Use a built-in type, or give a custom progId.")));
		else if (!lookupControlContractByProgId(progId))
			issues.push(issue("UFV014", "warning", t(`${path} はカスタム コントロール "${type}"（ProgID "${progId}"）で、内容を検証できません。`, `${path} is the custom control "${type}" (ProgID "${progId}"); its contents cannot be validated`), `${path}.progId`));
	}
	return issues;
}

/** A picture action (`picture`, `mouseIcon`) of a control that `takes` it, or of the form. */
function validatePicture(value: JsonValue, type: string, path: string, takes: boolean): ValidationIssue[] {
	if (!takes) return [issue("UFV005", "error", t(`${path} はコントロールの種類 ${type} では使えません。`, `${path} cannot be used with the control type ${type}`), path)];
	if (!isObject(value)) return [issue("UFV005", "error", t(`${path} はオブジェクトでなければなりません。`, `${path} must be an object`), path, t("{ \"path\": ... } または { \"remove\": true } を使ってください。", "Use { \"path\": ... } or { \"remove\": true }."))];
	const issues: ValidationIssue[] = [];
	const keys = Object.keys(value).map((k) => k.trim().toLowerCase());
	for (const key of Object.keys(value))
		if (!["path", "remove"].includes(key.trim().toLowerCase())) issues.push(issue("UFV001", "error", t(`${path}.${key} は画像の指定では定義されていない項目です。`, `${path}.${key} is not defined for a picture`), `${path}.${key}`));
	const hasPath = keys.includes("path");
	const hasRemove = keys.includes("remove");
	if (hasPath && hasRemove) issues.push(issue("UFV005", "error", t(`${path} には path と remove のどちらか一方だけを指定します。`, `${path} takes either path or remove, not both`), path));
	else if (hasPath) {
		if (typeof value.path !== "string" || !value.path.trim()) issues.push(issue("UFV005", "error", t(`${path}.path は空でない文字列でなければなりません。`, `${path}.path must be a non-empty string`), `${path}.path`));
	} else if (hasRemove) {
		if (value.remove !== true) issues.push(issue("UFV005", "error", t(`${path}.remove は true でなければなりません。`, `${path}.remove must be true`), `${path}.remove`));
	} else issues.push(issue("UFV005", "error", t(`${path} には path または remove: true が必要です。`, `${path} needs path or remove: true`), path));
	return issues;
}

function validateTabs(value: JsonValue, path: string): ValidationIssue[] {
	if (!Array.isArray(value)) return [];
	const issues: ValidationIssue[] = [];
	const seen: string[] = [];
	value.forEach((item, index) => {
		if (!isObject(item)) return;
		const itemPath = `${path}[${index}]`;
		issues.push(...validateObject(item, tabProperties, itemPath));
		const name = str(item.name);
		if (!name) return;
		const first = seen.find((s) => s.toLowerCase() === name.toLowerCase());
		if (first) {
			issues.push(issue("UFV019", "error", t(`${itemPath}.name はこの TabStrip の前のタブ名 "${first}" と重複しています。`, `${itemPath}.name duplicates the earlier tab name "${first}" of this TabStrip`), `${itemPath}.name`, t("TabStrip 内で大文字小文字を区別せず一意な名前を使ってください。", "Use names that are unique in the TabStrip, ignoring case.")));
			return;
		}
		seen.push(name);
	});
	return issues;
}

function validateSelectedIndex(values: JsonObject, type: string, path: string): ValidationIssue[] {
	const t = type.toLowerCase();
	if (!["multipage", "tabstrip", "combobox", "listbox"].includes(t)) return [];
	const [value, present] = lookupRaw(values, "selectedIndex");
	if (!present || !isInteger(value)) return [];
	const index = value as number;
	let invalid = index < -1;
	if (t === "tabstrip") {
		const [tabs] = lookupRaw(values, "tabs");
		if (Array.isArray(tabs)) invalid = (tabs.length === 0 && index !== -1) || (tabs.length > 0 && (index < 0 || index >= tabs.length));
	}
	if (t === "combobox" || t === "listbox") {
		// A missing list counts as empty: the generated code could not select an item that is not there.
		const [list] = lookupRaw(values, "list");
		invalid = index < -1 || index >= (Array.isArray(list) ? list.length : 0);
	}
	return invalid ? [selectedIndexIssue(`${path}.selectedIndex`)] : [];
}

const selectedIndexIssue = (field: string) =>
	issue("UFV020", "error", t(`${field} は -1 か、有効な 0 から始まるインデックスでなければなりません。`, `${field} must be -1 or a valid zero-based index`), field, t("選択なしは -1、それ以外はコレクションの範囲内のインデックスを使ってください。", "Use -1 for no selection, otherwise an index within the collection."));

function validateObservedControl(observed: JsonObject, type: string, progId: string, path: string): ValidationIssue[] {
	const allowed: Record<string, PropertyContract> = {};
	for (const key of ["left", "top", "width", "height", "tabIndex", "enabled", "visible", "unsupported", "properties"])
		allowed[key] = commonControlProperties[key];
	const builtIn = lookupControlContract(type);
	if (builtIn) Object.assign(allowed, builtIn.properties);
	else if (progId && !lookupControlContractByProgId(progId)) genericCustom(allowed);
	const issues = validateObject(observed, allowed, path);
	if (builtIn) markUnsupported(issues, type);
	return issues;
}

function parentAllowsChild(parent: RawRef, child: RawRef): boolean | undefined {
	const contractOf = (ref: RawRef) => (ref.progId && lookupControlContractByProgId(ref.progId)) || lookupControlContract(ref.type);
	const parentContract = contractOf(parent);
	const childContract = contractOf(child);
	if (!parentContract) return childContract?.allowedParentTypes ? false : undefined;
	if (!parentContract.canContainChildren) return false;
	if (parentContract.allowedChildTypes && (!childContract || !parentContract.allowedChildTypes.includes(childContract.type))) return false;
	if (childContract?.allowedParentTypes && !childContract.allowedParentTypes.includes(parentContract.type)) return false;
	return true;
}

/** The labels a progress bar is written as, by the suffix of their names (ras-form progress.rs). */
export const PROGRESS_PARTS = ["_Track", "_Bar", "_Caption", "_Value"];

/** A progress bar's range, value and bar height (ras-form validate.rs `progress_issues`). */
function progressIssues(control: JsonObject, path: string): ValidationIssue[] {
	const num = (v: unknown, d: number) => (typeof v === "number" && Number.isFinite(v) ? v : d);
	const min = num(control.min, 0);
	const max = num(control.max, 100);
	const value = num(control.value, 0);
	if (max <= min) return [issue("UFV024", "error", t(`${path}.max は min より大きくしてください。`, `${path}.max must be greater than min`), `${path}.max`)];
	const issues: ValidationIssue[] = [];
	if (value < min || value > max) issues.push(issue("UFV024", "error", t(`${path}.value は min と max の間（${min}〜${max}）にしてください。`, `${path}.value must be between min and max (${min} to ${max})`), `${path}.value`));
	for (const name of ["barColor", "trackColor", "valueColor"]) {
		const error = control[name] === undefined || control[name] === null ? undefined : colorError(control[name]);
		if (error) issues.push(issue("UFV024", "error", error, `${path}.${name}`));
	}
	if (typeof control.barHeight === "number" && control.barHeight <= 0) issues.push(issue("UFV024", "error", t(`${path}.barHeight は 0 より大きくしてください。`, `${path}.barHeight must be greater than 0`), `${path}.barHeight`));
	return issues;
}

/** The controls a file picker is written as, by the suffix of their names (ras-form picker.rs). */
export const PICKER_PARTS = ["_Text", "_Button"];
/** The suffix of the label a TextBox's placeholder is written as. */
export const PLACEHOLDER_SUFFIX = "_Placeholder";

/** A file picker's dialog settings (ras-form validate.rs `picker_issues`). */
function pickerIssues(control: JsonObject, path: string): ValidationIssue[] {
	const issues: ValidationIssue[] = [];
	const type = typeof control.dialogType === "number" ? control.dialogType : 3;
	const opens = type === 1 || type === 3;
	const filters = control.filters;
	let count = 0;
	if (filters !== undefined && filters !== null) {
		const ok = Array.isArray(filters) && filters.every((f) => isObject(f) && typeof f.description === "string" && typeof f.extensions === "string");
		if (!ok) issues.push(issue("UFV025", "error", t(`${path}.filters は { "description": 説明, "extensions": "*.xlsx; *.xlsm" } の配列にしてください。`, `${path}.filters must be an array of { "description": description, "extensions": "*.xlsx; *.xlsm" }`), `${path}.filters`));
		else {
			count = (filters as JsonValue[]).length;
			if (count > 0 && !opens) issues.push(issue("UFV025", "error", t(`${path}.filters は dialogType 1（Open）と 3（FilePicker）でだけ使えます。`, `${path}.filters can only be used with dialogType 1 (Open) and 3 (FilePicker)`), `${path}.filters`));
		}
	}
	if (typeof control.filterIndex === "number" && (control.filterIndex < 1 || control.filterIndex > Math.max(count, 1)))
		issues.push(issue("UFV025", "error", t(`${path}.filterIndex は 1 から filters の数（${Math.max(count, 1)}）までにしてください。`, `${path}.filterIndex must be from 1 to the number of filters (${Math.max(count, 1)})`), `${path}.filterIndex`));
	if (control.allowMultiSelect === true && !opens)
		issues.push(issue("UFV025", "error", t(`${path}.allowMultiSelect は dialogType 1（Open）と 3（FilePicker）でだけ使えます。`, `${path}.allowMultiSelect can only be used with dialogType 1 (Open) and 3 (FilePicker)`), `${path}.allowMultiSelect`));
	if (typeof control.buttonWidth === "number" && control.buttonWidth <= 0)
		issues.push(issue("UFV025", "error", t(`${path}.buttonWidth は 0 より大きくしてください。`, `${path}.buttonWidth must be greater than 0`), `${path}.buttonWidth`));
	return issues;
}

function validateStructure(controls: RawRef[]): ValidationIssue[] {
	const issues: ValidationIssue[] = [];
	for (const picker of controls.filter((c) => c.type.trim().toLowerCase() === "filepicker" && c.name))
		for (const suffix of PICKER_PARTS) {
			const part = `${picker.name}${suffix}`.toLowerCase();
			for (const other of controls.filter((c) => c.name.toLowerCase() === part))
				issues.push(issue("UFV025", "error", t(`${other.path}.name "${other.name}" は、ファイルの選択欄 ${picker.name} を書き込むコントロールの名前と同じです。別の名前にしてください。`, `${other.path}.name "${other.name}" is the name of a control the file picker ${picker.name} is written as. Use another name.`), `${other.path}.name`));
		}
	// The label of a TextBox's placeholder (crates/ras-form/src/placeholder.rs).
	for (const box of controls.filter((c) => c.placeholder && c.name)) {
		const label = `${box.name}${PLACEHOLDER_SUFFIX}`.toLowerCase();
		for (const other of controls.filter((c) => c.name.toLowerCase() === label))
			issues.push(issue("UFV028", "error", t(`${other.path}.name "${other.name}" は、${box.name} のプレースホルダーを表示するラベルの名前と同じです。別の名前にしてください。`, `${other.path}.name "${other.name}" is the name of the label that shows the placeholder of ${box.name}. Use another name.`), `${other.path}.name`));
	}
	// The names of the labels of a progress bar belong to it.
	for (const bar of controls.filter((c) => c.type.trim().toLowerCase() === "progressbar" && c.name))
		for (const suffix of PROGRESS_PARTS) {
			const part = `${bar.name}${suffix}`.toLowerCase();
			for (const other of controls.filter((c) => c.name.toLowerCase() === part))
				issues.push(issue("UFV024", "error", t(`${other.path}.name "${other.name}" は、プログレスバー ${bar.name} を書き込むラベルの名前と同じです。別の名前にしてください。`, `${other.path}.name "${other.name}" is the name of a label the progress bar ${bar.name} is written as. Use another name.`), `${other.path}.name`));
		}
	const ids = new Map<string, RawRef>();
	for (const control of controls) {
		if (!control.id) continue;
		const existing = ids.get(control.id);
		if (existing) {
			issues.push(issue("UFV007", "error", t(`${control.path}.id "${control.id}" が重複しています（最初は ${existing.path}.id）。`, `${control.path}.id "${control.id}" is a duplicate (first at ${existing.path}.id)`), `${control.path}.id`, t("コントロールごとに一意の id を使ってください。", "Use a unique id for each control.")));
			continue;
		}
		ids.set(control.id, control);
	}
	const parentById = new Map<string, string>();
	const fieldById = new Map<string, string>();
	for (const control of controls) {
		const field = `${control.path}.parentId`;
		if (!control.parentId) {
			if (control.type.toLowerCase() === "page")
				issues.push(issue("UFV011", "error", t(`${field} は Page に必須です。Page は MultiPage に属さなければなりません。`, `${field} is required for a Page. A Page must belong to a MultiPage.`), field, t("parentId に親の MultiPage を指定してください。", "Set parentId to the parent MultiPage.")));
			continue;
		}
		if (control.id && control.parentId === control.id) {
			issues.push(issue("UFV009", "error", t(`${field} が自分自身を参照しています。`, `${field} refers to itself`), field));
			continue;
		}
		const parent = ids.get(control.parentId);
		if (!parent) {
			issues.push(issue("UFV008", "error", t(`${field} "${control.parentId}" が見つかりません。`, `${field} "${control.parentId}" was not found`), field, t("既存のコンテナー コントロールの id を指定してください。", "Give the id of an existing container control.")));
			continue;
		}
		if (parentAllowsChild(parent, control) === false) {
			const contract = (parent.progId && lookupControlContractByProgId(parent.progId)) || lookupControlContract(parent.type);
			issues.push(
				contract && !contract.canContainChildren
					? issue("UFV011", "error", t(`${field} "${parent.id}" はコンテナーではないコントロール "${parent.name}" を参照しています。`, `${field} "${parent.id}" refers to "${parent.name}", which is not a container`), field)
					: issue("UFV011", "error", t(`${field} の親 "${parent.name}" は ${control.type} を含められません。`, `The parent "${parent.name}" of ${field} cannot contain a ${control.type}`), field, t("MultiPage には Page だけを、Page は MultiPage の下にだけ置けます。", "A MultiPage holds only Pages, and a Page goes only under a MultiPage.")),
			);
		}
		if (control.id) {
			parentById.set(control.id, control.parentId);
			fieldById.set(control.id, field);
		}
	}
	const pageCount = new Map<string, number>();
	const known = new Set<string>();
	for (const control of controls) {
		if (control.type.toLowerCase() === "multipage" && control.childrenKnown) known.add(control.id);
		if (control.type.toLowerCase() === "page" && control.parentId) {
			pageCount.set(control.parentId, (pageCount.get(control.parentId) ?? 0) + 1);
			known.add(control.parentId);
		}
	}
	for (const control of controls) {
		if (control.type.toLowerCase() !== "multipage" || !known.has(control.id) || control.selectedIndex === undefined) continue;
		const count = pageCount.get(control.id) ?? 0;
		const index = control.selectedIndex;
		if ((count === 0 && index !== -1) || (count > 0 && (index < 0 || index >= count))) issues.push(selectedIndexIssue(`${control.path}.selectedIndex`));
	}
	const reported = new Set<string>();
	for (const id of [...parentById.keys()].sort()) {
		if (reported.has(id)) continue;
		const path: string[] = [];
		const seen = new Map<string, number>();
		for (let current: string | undefined = id; current; current = parentById.get(current)) {
			const start = seen.get(current);
			if (start !== undefined) {
				const cycle = path.slice(start);
				cycle.forEach((c) => reported.add(c));
				issues.push(issue("UFV010", "error", t(`"${cycle[0]}" の parentId の連鎖が循環しています。`, `The parentId chain of "${cycle[0]}" is circular`), fieldById.get(cycle[0]) ?? "controls"));
				break;
			}
			if (reported.has(current)) break;
			seen.set(current, path.length);
			path.push(current);
		}
	}
	return issues;
}

function validateCapturedWarnings(value: JsonValue | undefined): ValidationIssue[] {
	if (!Array.isArray(value)) return [];
	const issues: ValidationIssue[] = [];
	value.forEach((entry, index) => {
		if (!isObject(entry)) return;
		const path = `warnings[${index}]`;
		const props: Record<string, PropertyContract> = {
			code: { valueType: "string", required: false, support: "supported", description: "", authoring: false },
			message: { valueType: "string", required: false, support: "supported", description: "", authoring: false },
			control: { valueType: "string", required: false, support: "supported", description: "", authoring: false },
		};
		const entryIssues = validateObject(entry, props, path);
		issues.push(...entryIssues);
		if (entryIssues.some((i) => i.severity === "error")) return;
		const message = typeof entry.message === "string" ? entry.message : "";
		if (message.trim()) issues.push(issue(typeof entry.code === "string" ? entry.code : "", "warning", message, `${path}.message`));
	});
	return issues;
}

/** The content language of the spec being validated (set by validateSpec). */
let validationLanguage: Language = "ja";

export function validateSpec(root: JsonObject, contentLanguage: Language = "ja"): ValidationIssue[] {
	const outer = validationLanguage;
	validationLanguage = contentLanguage;
	try {
		return validateSpecIn(root);
	} finally {
		validationLanguage = outer;
	}
}

function validateSpecIn(root: JsonObject): ValidationIssue[] {
	const issues = validateObject(root, documentProperties, "");
	const form = root.form;
	if (isObject(form)) {
		issues.push(...validateObject(form, formProperties, "form"));
		if (isObject(form.observed)) issues.push(...validateObject(form.observed, formObservedProperties, "form.observed"));
		issues.push(...validateFormDimensions(form));
		issues.push(...validateSizeLimits(form));
		issues.push(...validateTyped(form, "form", formProperties));
		issues.push(...edgeIssues(form, "form"));
		for (const field of ["picture", "mouseIcon"]) {
			const [picture, hasPicture] = lookupRaw(form, field);
			if (hasPicture) issues.push(...validatePicture(picture, "UserForm", `form.${field}`, true));
		}
		// The Tag of the designer block: [MS-OVBA] allows 130 characters in quotes, on one line.
		if (typeof form.tag === "string" && (/[\u0000-\u001f\u007f]/.test(form.tag) || [...form.tag].length > 130))
			issues.push(issue("UFV021", "error", t("tag は制御文字を含まない 130 文字以内の文字列にしてください。", "tag must be a string of at most 130 characters without control characters"), "form.tag"));
	}
	if (root.controls !== undefined) {
		const [refs, controlIssues] = validateControls(root.controls, "controls", "");
		issues.push(...controlIssues, ...validateStructure(refs));
	}
	issues.push(...validateCapturedWarnings(root.warnings));
	// Remove exact duplicates (the same rule can fire through two paths).
	const seen = new Set<string>();
	return issues.filter((i) => {
		const key = `${i.code}\0${i.field}\0${i.message}`;
		if (seen.has(key)) return false;
		seen.add(key);
		return true;
	});
}

export const errorKeys = (issues: ValidationIssue[]) => new Set(issues.filter((i) => i.severity === "error").map((i) => `${i.code}\0${i.field}`));

// ---------------------------------------------------------------------------
// Property Grid metadata (spec/edit/properties.go PropertyGrid)
// ---------------------------------------------------------------------------

function propertyTarget(properties: Record<string, PropertyContract>, object: JsonObject): PropertyTarget {
	const target: PropertyTarget = { descriptors: [], values: {} };
	for (const name of Object.keys(properties).sort()) {
		const contract = properties[name];
		let state: PropertyState = { present: Object.hasOwn(object, name), value: (object[name] ?? null) as PropertyState["value"] };
		if (!state.present && isObject(object.properties)) {
			const [legacy, present] = lookupRaw(object.properties, name);
			if (present && (name === "textAlign" || name === "borderStyle" || name === "pictureAlignment" || name === "pictureSizeMode"))
				state = { present: true, legacy: true, value: legacy as PropertyState["value"] };
		}
		target.descriptors.push(propertyDescriptor(name, contract));
		target.values[name] = state;
	}
	return target;
}

/**
 * `formName` is the name the file name gives the form (`<Name>.form.json`): the Name of the
 * form is shown as that and cannot be edited, since it always follows the file name.
 */
export function propertyGrid(spec: ParsedSpec, formName?: string): PropertyGridData {
	const result: PropertyGridData = { form: propertyTarget(editableFormProperties(), spec.form), controls: {} };
	const name = result.form.descriptors.find((d) => d.field === "name");
	if (name) {
		name.readOnly = true;
		if (formName !== undefined) result.form.values.name = { present: true, value: formName };
	}
	for (const record of spec.records) {
		if (typeof record.raw.id !== "string") continue; // Inferred IDs are not editable targets.
		const { control } = record;
		result.controls[control.id] = propertyTarget(editableControlProperties(control.type, control.progId), record.raw);
		if (control.type.toLowerCase() === "tabstrip") {
			const tabs = Array.isArray(record.raw.tabs) ? record.raw.tabs : [];
			result.tabs ??= {};
			result.tabs[control.id] = tabs.filter(isObject).map((tab) => propertyTarget(editableTabProperties(), tab));
		}
	}
	return result;
}

/** A new, empty form in the minimal authoring shape. */
export function newFormSpec(name: string, font?: FontValue): JsonObject {
	return {
		schemaVersion: 1,
		kind: FORM_KIND,
		basis: "designer",
		form: { name, caption: name, width: 240, height: 180, ...(font ? { font: { ...font } } : {}) },
		controls: [],
	};
}
