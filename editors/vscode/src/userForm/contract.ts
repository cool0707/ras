// The UserForm FormSpec v1 property contract. Its data is crates/ras-form/src/contract.rs,
// written to contract.json by the test `the_designer_has_the_contract` of ras-form
// (`RAS_UPDATE_CONTRACT=1 cargo test -p ras-form the_designer_has_the_contract`); this is
// what the Designer does with it.
//
// Ported from xlflow (https://github.com/harumiWeb/xlflow),
// MIT License, Copyright (c) 2026 harumiWeb.

import data from "./contract.json";
import { t } from "./i18n";
import type { PropertyDescriptor } from "./protocol";

export type ValueType = "string" | "number" | "integer" | "boolean" | "any" | "stringArray" | "listItems" | "object" | "objectArray";
export type SupportLevel = "supported" | "best-effort" | "observed-only" | "snapshot-only" | "custom/unchecked";

export interface PropertyContract {
	valueType: ValueType;
	required: boolean;
	support: SupportLevel;
	/** What it is, in Japanese and English. */
	description?: { ja: string; en: string };
	authoring: boolean;
	allowedValues?: string[];
	editor?: "font" | "color" | "enum" | "picture" | "list" | "toggle" | "anchor";
	children?: Record<string, PropertyContract>;
	minimum?: number;
	maximum?: number;
	exclusiveMinimum?: boolean;
	/** Names of allowedValues, in order (the VBA constants without their prefix). */
	valueLabels?: string[];
}

export interface ControlContract {
	type: string;
	progId: string;
	canContainChildren: boolean;
	allowedChildTypes?: string[];
	allowedParentTypes?: string[];
	excludedCommon?: string[];
	properties: Record<string, PropertyContract>;
}

type Properties = Record<string, PropertyContract>;
export const documentProperties = data.document as Properties;
export const formProperties = data.form as Properties;
export const formObservedProperties = data.formObserved as Properties;
export const commonControlProperties = data.common as Properties;
export const tabProperties = data.tab as Properties;
/** The built-in control types by their lower-case name. */
export const controlContracts = data.controls as Record<string, ControlContract>;
/** The system colors by name: their index (`0x800000xx`). */
export const systemColors: Record<string, number> = data.systemColors;
const charsets: { value: number; label: string }[] = data.charsets;

export function lookupControlContract(type: unknown): ControlContract | undefined {
	return typeof type === "string" ? controlContracts[type.trim().toLowerCase()] : undefined;
}

export function lookupControlContractByProgId(progId: unknown): ControlContract | undefined {
	if (typeof progId !== "string" || !progId.trim()) return undefined;
	const wanted = progId.trim().toLowerCase();
	return Object.values(controlContracts).find((c) => c.progId.toLowerCase() === wanted);
}

/** Common and type-specific properties of a control type, with exclusions applied. */
export function controlProperties(type: unknown): Record<string, PropertyContract> {
	const result: Record<string, PropertyContract> = { ...commonControlProperties };
	const contract = lookupControlContract(type);
	if (!contract) return result;
	for (const name of contract.excludedCommon ?? []) delete result[name];
	return { ...result, ...contract.properties };
}

export function lookupProperty(properties: Record<string, PropertyContract>, name: string): PropertyContract | undefined {
	if (Object.hasOwn(properties, name)) return properties[name];
	const key = name.trim().toLowerCase();
	const found = Object.keys(properties).find((candidate) => candidate.toLowerCase() === key);
	return found ? properties[found] : undefined;
}

const editorPropertyNames = ["font", "foreColor", "backColor", "borderColor", "picture", "mouseIcon", "textAlign", "borderStyle", "pictureAlignment", "pictureSizeMode", "barColor", "trackColor", "valueColor"];
const scalarTypes: ValueType[] = ["string", "number", "integer", "boolean", "any"];
export const isEditorProperty = (name: string) => editorPropertyNames.includes(name);
const isScalar = (contract: PropertyContract) => scalarTypes.includes(contract.valueType);

/** Fields the Property Grid offers for the form (scalar fields plus typed editors). */
export function editableFormProperties(): Record<string, PropertyContract> {
	return Object.fromEntries(
		Object.entries(formProperties).filter(([name, c]) => c.authoring && (isScalar(c) || isEditorProperty(name))),
	);
}

/** Fields the Property Grid offers for a control (scalar fields plus typed editors). */
export function editableControlProperties(type: string, progId?: string): Record<string, PropertyContract> {
	const typedEditors = !progId || lookupControlContractByProgId(progId)?.type.toLowerCase() === type.toLowerCase();
	return Object.fromEntries(
		Object.entries(controlProperties(type)).filter(
			([name, c]) =>
				!["id", "type", "parentId", "zIndex"].includes(name) &&
				c.authoring &&
				(isEditorProperty(name) || c.editor === "list" ? typedEditors : isScalar(c)),
		),
	);
}

export function editableTabProperties(): Record<string, PropertyContract> {
	return { ...tabProperties };
}

/** Validates a `{ kind, value }` color; returns an error message or undefined. */
export function colorError(value: unknown): string | undefined {
	if (typeof value !== "object" || value === null || Array.isArray(value)) return t("色は { kind, value } のオブジェクトで指定します。", "A color is an object { kind, value }");
	const { kind, value: text } = value as { kind?: unknown; value?: unknown };
	if (kind === "rgb" && typeof text === "string" && /^#[0-9A-Fa-f]{6}$/.test(text)) return;
	if (kind === "system" && typeof text === "string" && Object.hasOwn(systemColors, text)) return;
	if (kind === "ole" && typeof text === "string" && /^0x[0-9A-Fa-f]{8}$/.test(text)) return;
	return `invalid ${String(kind)} color ${JSON.stringify(text)}`;
}

export function propertyDescriptor(field: string, contract: PropertyContract): PropertyDescriptor {
	const descriptor: PropertyDescriptor = {
		field,
		valueType: contract.valueType as PropertyDescriptor["valueType"],
		required: contract.required,
		nullable: contract.editor === "picture" ? false : !contract.required,
	};
	if (contract.allowedValues?.length) descriptor.allowedValues = [...contract.allowedValues];
	if (contract.editor) descriptor.editor = contract.editor;
	else if (contract.valueType === "boolean") descriptor.editor = "boolean";
	else if (contract.allowedValues?.length) descriptor.editor = "enum";
	if (contract.minimum !== undefined) descriptor.minimum = contract.minimum;
	if (contract.maximum !== undefined) descriptor.maximum = contract.maximum;
	if (contract.exclusiveMinimum) descriptor.exclusiveMinimum = true;
	const names = contract.valueLabels;
	if (names && names.length === descriptor.allowedValues?.length)
		descriptor.suggestions = descriptor.allowedValues.map((value, index) => ({ value, label: names[index] }));
	if (contract.children) {
		descriptor.children = Object.keys(contract.children)
			.filter((name) => contract.children![name].authoring)
			.sort()
			.map((name) => {
				const child = propertyDescriptor(name, contract.children![name]);
				if (contract.editor === "font" && name === "charset") {
					delete child.allowedValues;
					if (child.editor === "enum") delete child.editor;
					child.suggestions = charsets.map(({ value, label }) => ({ value, label }));
				}
				if (contract.editor === "color" && name === "value")
					child.suggestions = Object.keys(systemColors).map((value) => ({ value, label: value }));
				return child;
			});
	}
	return descriptor;
}
