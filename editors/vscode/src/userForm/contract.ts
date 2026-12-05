// The UserForm FormSpec v1 property contract, as served by xlflow's language
// server (internal/vba/userforms/spec/contract.go, appearance.go and
// spec/edit/property_editors.go), turned into static tables.
//
// Ported from xlflow (https://github.com/harumiWeb/xlflow),
// MIT License, Copyright (c) 2026 harumiWeb.

import { t } from "./i18n";
import type { PropertyDescriptor } from "./protocol";

export type ValueType = "string" | "number" | "integer" | "boolean" | "any" | "stringArray" | "listItems" | "object" | "objectArray";
export type SupportLevel = "supported" | "best-effort" | "observed-only" | "snapshot-only" | "custom/unchecked";

export interface PropertyContract {
	valueType: ValueType;
	required: boolean;
	support: SupportLevel;
	description: string;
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

const p = (
	valueType: ValueType,
	required: boolean,
	support: SupportLevel,
	description: string,
	authoring: boolean,
	allowedValues?: string[],
): PropertyContract => ({ valueType, required, support, description, authoring, ...(allowedValues ? { allowedValues } : {}) });

export const documentProperties: Record<string, PropertyContract> = {
	schemaVersion: p("integer", true, "supported", "UserForm spec schema version.", false, ["1"]),
	kind: p("string", true, "supported", "Document kind discriminator.", false, ["ras.userform"]),
	basis: p("string", true, "supported", "Inspection/build basis for the spec.", false, ["designer"]),
	coordinateSystem: p("string", false, "supported", "Coordinate basis used by geometry fields.", false, ["points", "parent-relative"]),
	form: p("object", true, "supported", "Top-level UserForm authoring and observed metadata.", false),
	controls: p("objectArray", true, "supported", "Flat control list.", false),
	warnings: p("objectArray", false, "snapshot-only", "Snapshot-oriented warnings persisted with the spec.", false),
};

const font: PropertyContract = {
	...p("object", false, "supported", "Partial MSForms font; size is in points and charset is numeric.", true),
	editor: "font",
	children: {
		bold: p("boolean", false, "supported", "Font style.", true),
		italic: p("boolean", false, "supported", "Font style.", true),
		underline: p("boolean", false, "supported", "Font style.", true),
		strikeThrough: p("boolean", false, "supported", "Font style.", true),
		name: p("string", false, "supported", "Font family name.", true),
		size: { ...p("number", false, "supported", "Font size in points, greater than zero.", true), minimum: 0, maximum: 3276.75, exclusiveMinimum: true },
		charset: { ...p("integer", false, "supported", "Windows charset number; unlisted values remain valid.", true, []), minimum: 0, maximum: 255 },
		// Kept as pulled (the VBA editor stores 2, variable pitch); not offered by the font editor.
		pitchAndFamily: { ...p("integer", false, "supported", "lfPitchAndFamily of the font, as the VBA editor stored it.", false), minimum: 0, maximum: 255 },
	},
};
const color: PropertyContract = {
	...p("object", false, "supported", "RGB, system or raw OLE color.", true),
	editor: "color",
	children: {
		kind: p("string", true, "supported", "Color representation.", true, ["rgb", "system", "ole"]),
		value: p("string", true, "supported", "#RRGGBB, system color name, or 0xXXXXXXXX.", true),
	},
};
const borderStyle: PropertyContract = { ...p("integer", false, "supported", "MSForms border style.", true, ["0", "1"]), editor: "enum" };
const textAlign: PropertyContract = { ...p("integer", false, "supported", "Text alignment: 1 Left, 2 Center, 3 Right.", true, ["1", "2", "3"]), editor: "enum" };

export const formProperties: Record<string, PropertyContract> = {
	name: p("string", true, "supported", "VBA UserForm component name.", true),
	caption: p("string", false, "supported", "UserForm caption.", true),
	width: p("number", false, "supported", "Persisted UserForm client content width in points.", true),
	height: p("number", false, "supported", "Persisted UserForm client content height in points.", true),
	observed: p("object", false, "snapshot-only", "Observed form state captured from Excel.", false),
	font,
	foreColor: color,
	backColor: color,
	borderStyle,
	// RAS: the size of the form at run time (crates/ras-form/src/sizing.rs, spec §14.11.17).
	resizable: p("boolean", false, "supported", "The user can resize the form by its border (omitted: False).", true),
	minimumWidth: p("number", false, "supported", "Least inside width in points the form can be resized to; 0 for no limit.", true),
	minimumHeight: p("number", false, "supported", "Least inside height in points the form can be resized to; 0 for no limit.", true),
	maximumWidth: p("number", false, "supported", "Greatest inside width in points the form can be resized to; 0 for no limit.", true),
	maximumHeight: p("number", false, "supported", "Greatest inside height in points the form can be resized to; 0 for no limit.", true),
};

export const formObservedProperties: Record<string, PropertyContract> = Object.fromEntries(
	["caption", "width", "height", "insideWidth", "insideHeight", "clientWidth", "clientHeight"].map((name) => [
		name,
		p(name === "caption" ? "string" : "number", false, "snapshot-only", `Observed ${name}.`, false),
	]),
);

export const commonControlProperties: Record<string, PropertyContract> = {
	id: p("string", true, "supported", "Stable control identifier used by parentId references.", true),
	name: p("string", true, "supported", "VBA control name.", true),
	type: p("string", true, "supported", "Canonical control type.", true),
	progId: p("string", false, "supported", "COM ProgID used when creating the control.", false),
	parentId: p("string", false, "supported", "ID of the containing control.", true),
	zIndex: p("integer", false, "supported", "Sibling ordering hint for Designer rebuild.", true),
	left: p("number", false, "supported", "Left coordinate relative to the parent container.", true),
	top: p("number", false, "supported", "Top coordinate relative to the parent container.", true),
	width: p("number", false, "supported", "Control width in Designer points.", true),
	height: p("number", false, "supported", "Control height in Designer points.", true),
	tabIndex: p("integer", false, "supported", "Control tab order index.", true),
	enabled: p("boolean", false, "supported", "Whether the control is enabled.", true),
	visible: p("boolean", false, "supported", "Whether the control is visible.", true),
	tag: p("string", false, "supported", "Opaque metadata associated with the control.", true),
	controlTipText: p("string", false, "supported", "Tooltip shown for the control.", true),
	anchor: {
		...p("string", false, "supported", "Edges of the container the control keeps its distance to when the container is resized: top, bottom, left, right separated by commas, or none (omitted: top,left).", true),
		editor: "anchor",
	},
	observed: p("object", false, "snapshot-only", "Snapshot state captured from Excel for review.", false),
	controls: p("objectArray", false, "snapshot-only", "Legacy nested input accepted and normalized to flat controls.", false),
	properties: p("object", false, "custom/unchecked", "Unchecked custom property bag.", false),
	unsupported: p("stringArray", false, "snapshot-only", "Properties observed during inspection that were not modeled.", false),
};

export const tabProperties: Record<string, PropertyContract> = {
	name: p("string", true, "supported", "TabStrip tab name; unique within the TabStrip, ignoring case.", true),
	caption: p("string", false, "supported", "Text displayed on the tab.", true),
	controlTipText: p("string", false, "supported", "Tooltip shown for the tab.", true),
	tag: p("string", false, "supported", "Opaque metadata associated with the tab.", true),
	accelerator: p("string", false, "supported", "Keyboard accelerator for the tab.", true),
	enabled: p("boolean", false, "supported", "Whether the tab is enabled.", true),
	visible: p("boolean", false, "supported", "Whether the tab is visible.", true),
};

/** Control types with a `picture`: the Image, a Label, the buttons and toggles, and (as the background) a Frame or Page. */
export const PICTURE_TYPES = ["Image", "Label", "CommandButton", "CheckBox", "OptionButton", "ToggleButton", "Frame", "Page"];

export const pictureActionProperties: Record<string, PropertyContract> = {
	path: p("string", false, "supported", "Project-root-relative BMP or JPEG asset path, with / separators.", true),
	remove: p("boolean", false, "supported", "No picture; the same as omitting the field.", true, ["true"]),
};

const typed = (...entries: string[]) => {
	const result: Record<string, PropertyContract> = {};
	for (let i = 0; i + 1 < entries.length; i += 2)
		result[entries[i]] = p(entries[i] === "value" ? "any" : "string", false, "supported", entries[i + 1], true);
	return result;
};
const listControl = (): Record<string, PropertyContract> => ({
	...typed("text", "Displayed text.", "value", "Current control value."),
	list: { ...p("listItems", false, "supported", "List items (a string, or an array of the strings of its columns); generated code in UserForm_Initialize fills the list.", true), editor: "list" },
	selectedIndex: p("integer", false, "supported", "Zero-based selected item of list, or -1 for none; set by generated code in UserForm_Initialize.", true),
});

/** Caption and Value of a CheckBox, OptionButton or ToggleButton; Value is edited as True, False or Null. */
const toggleControl = (caption: string, value: string): Record<string, PropertyContract> => {
	const properties = typed("caption", caption, "value", value);
	properties.value = { ...properties.value, editor: "toggle" };
	return properties;
};

// The plain properties of the controls (crates/ras-form/src/scalars.rs has the same
// table): the VBA property of the same name, and its values. Omitted, each is what
// Excel gives a new control.
type Scalar = [name: string, types: string[], contract: PropertyContract, labels?: string[]];
const EDITS = ["TextBox", "ComboBox"];
const FOCUSABLE = ["TextBox", "ComboBox", "ListBox", "CommandButton", "CheckBox", "OptionButton", "ToggleButton", "SpinButton", "ScrollBar", "MultiPage", "TabStrip"];
/** The form itself: the plain properties of `form`. */
const FORM = ["UserForm"];
const BOUND = ["TextBox", "ComboBox", "ListBox", "CheckBox", "OptionButton", "ToggleButton", "SpinButton", "ScrollBar"];
const flag = (description: string) => p("boolean", false, "supported", description, true);
const choice = (description: string, values: number[]) =>
	p("integer", false, "supported", description, true, values.map(String));
const integer = (description: string, minimum: number, maximum: number): PropertyContract => ({
	...p("integer", false, "supported", description, true),
	minimum,
	maximum,
});
const pointsUpTo = (description: string, maximum: number): PropertyContract => ({
	...p("number", false, "supported", description, true),
	minimum: 0,
	maximum,
});
const effects = [0, 1, 2, 3, 6];
const effectLabels = ["Flat", "Raised", "Sunken", "Etched", "Bump"];
// fmMousePointer: 4 and 5 are not values of it.
const pointers = [0, 1, 2, 3, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 99];
const pointerLabels = ["Default", "Arrow", "Cross", "IBeam", "SizeNESW", "SizeNS", "SizeNWSE", "SizeWE", "UpArrow", "HourGlass", "NoDrop", "AppStarting", "Help", "SizeAll", "Custom"];
const picturePositionLabels = ["LeftTop", "LeftCenter", "LeftBottom", "RightTop", "RightCenter", "RightBottom", "AboveLeft", "AboveCenter", "AboveRight", "BelowLeft", "BelowCenter", "BelowRight", "Center"];
const scrollBarLabels = ["None", "Horizontal", "Vertical", "Both"];
const int32 = [-2147483648, 2147483647] as const;
export const scalarProperties: Scalar[] = [
	["locked", ["TextBox", "ComboBox", "ListBox", "CheckBox", "OptionButton", "ToggleButton", "CommandButton"], flag("The value cannot be changed by the user.")],
	["backStyle", ["TextBox", "ComboBox", "CheckBox", "OptionButton", "ToggleButton", "CommandButton", "Label"], choice("Background: Transparent or Opaque.", [0, 1]), ["Transparent", "Opaque"]],
	["integralHeight", ["TextBox", "ListBox"], flag("Shows only complete lines.")],
	["matchRequired", ["ComboBox"], flag("The text has to match an item.")],
	["alignment", ["CheckBox", "OptionButton"], choice("Caption at the Left or the Right of the box.", [0, 1]), ["Left", "Right"]],
	["imeMode", ["TextBox", "ComboBox", "ListBox"], choice("IME mode.", [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10]), ["NoControl", "On", "Off", "Disable", "Hiragana", "Katakana", "KatakanaHalf", "AlphaFull", "Alpha", "HangulFull", "Hangul"]],
	["dragBehavior", EDITS, choice("Drag and drop of text.", [0, 1]), ["Disabled", "Enabled"]],
	["enterKeyBehavior", ["TextBox"], flag("Enter adds a new line.")],
	["enterFieldBehavior", EDITS, choice("On entering: select all, or keep the last selection.", [0, 1]), ["SelectAll", "RecallSelection"]],
	["tabKeyBehavior", ["TextBox"], flag("Tab inserts a tab character.")],
	["wordWrap", ["TextBox", "CheckBox", "OptionButton", "ToggleButton", "CommandButton", "Label"], flag("Long lines wrap.")],
	["selectionMargin", EDITS, flag("A margin to select whole lines.")],
	["autoWordSelect", EDITS, flag("Selection extends by whole words.")],
	["autoSize", ["TextBox", "ComboBox", "CheckBox", "OptionButton", "ToggleButton", "CommandButton", "Label"], flag("The size follows the contents.")],
	["hideSelection", EDITS, flag("The selection is hidden without the focus.")],
	["autoTab", EDITS, flag("The focus moves on at MaxLength characters.")],
	["multiLine", ["TextBox"], flag("Several lines of text.")],
	["maxLength", EDITS, integer("Most characters; 0 for no limit.", 0, 2147483647)],
	["scrollBars", ["TextBox"], choice("Scroll bars.", [0, 1, 2, 3]), ["None", "Horizontal", "Vertical", "Both"]],
	["passwordChar", ["TextBox"], p("string", false, "supported", "Character shown for each character typed; empty for the text.", true)],
	["style", ["ComboBox"], choice("DropDownCombo (text can be typed) or DropDownList (an item has to be chosen).", [0, 2]), ["DropDownCombo", "DropDownList"]],
	["listStyle", ["ComboBox", "ListBox"], choice("List style: Plain, Option (a box beside each item).", [0, 1]), ["Plain", "Option"]],
	["matchEntry", ["ComboBox", "ListBox"], choice("Typing selects an item: FirstLetter, Complete, None.", [0, 1, 2]), ["FirstLetter", "Complete", "None"]],
	["showDropButtonWhen", ["ComboBox"], choice("When the drop button shows.", [0, 1, 2]), ["Never", "Focus", "Always"]],
	["dropButtonStyle", ["ComboBox"], choice("Symbol on the drop button.", [0, 1, 2, 3]), ["Plain", "Arrow", "Ellipsis", "Reduce"]],
	["listRows", ["ComboBox"], integer("Rows shown in the drop-down list.", 0, 32767)],
	["listWidth", ["ComboBox"], pointsUpTo("Width of the drop-down list in points; 0 for the control's width.", 72000)],
	["multiSelect", ["ListBox"], choice("Selection: Single, Multi, Extended.", [0, 1, 2]), ["Single", "Multi", "Extended"]],
	["columnCount", ["ComboBox", "ListBox"], integer("Columns shown; -1 for all the columns of the items.", -1, 32767)],
	["columnWidths", ["ComboBox", "ListBox"], p("string", false, "supported", "Width of each column, separated by ; (\"72 pt;;1 in\"); an empty entry is worked out.", true)],
	["boundColumn", ["ComboBox", "ListBox"], integer("Column that gives Value (1 for the first); 0 for the row number.", 0, 32767)],
	["textColumn", ["ComboBox", "ListBox"], integer("Column that gives Text (1 for the first); -1 for the first that is wider than 0, 0 for the row number.", -1, 32767)],
	["columnHeads", ["ComboBox", "ListBox"], flag("A row of column headings above the items.")],
	["tripleState", ["CheckBox", "OptionButton", "ToggleButton"], flag("A click also gives Null (not for an OptionButton).")],
	["groupName", ["OptionButton"], p("string", false, "supported", "Option buttons of the same group exclude each other.", true)],
	["specialEffect", ["TextBox", "ComboBox", "ListBox", "Label", "Image", "Frame"], choice("3D look of the edge.", effects), effectLabels],
	["specialEffect", ["CheckBox", "OptionButton"], choice("3D look of the box.", [0, 2]), ["Flat", "Sunken"]],
	["borderColor", ["TextBox", "ComboBox", "ListBox", "Label", "Image", "Frame"], { ...color, description: "Color of a Single border." }],
	["cycle", ["Frame"], choice("Tab from the last control: to the next form's controls, or back to this frame's first.", [0, 2]), ["AllForms", "CurrentForm"]],
	["mousePointer", ["Label", "TextBox", "ComboBox", "ListBox", "CommandButton", "CheckBox", "OptionButton", "ToggleButton", "SpinButton", "ScrollBar", "Image", "Frame", "TabStrip"], choice("Mouse pointer over the control.", pointers), pointerLabels],
	["default", ["CommandButton"], flag("Enter clicks this button.")],
	["cancel", ["CommandButton"], flag("Esc clicks this button.")],
	["takeFocusOnClick", ["CommandButton"], flag("Clicking moves the focus to the button.")],
	["tabStop", FOCUSABLE, flag("Tab moves the focus to the control.")],
	["picturePosition", ["Label", "CommandButton", "CheckBox", "OptionButton", "ToggleButton"], choice("Where the picture is beside the caption (omitted: AboveCenter).", [...picturePositionLabels.keys()]), picturePositionLabels],
	["pictureTiling", ["Frame", "Page"], flag("The background picture is repeated over the whole area.")],
	["controlSource", BOUND, p("string", false, "supported", "Cell the value is read from when the form loads and written to when it changes (\"Sheet1!B2\").", true)],
	["rowSource", ["ComboBox", "ListBox"], p("string", false, "supported", "Cells the items come from (\"Sheet1!A2:B10\"); list cannot be written as well.", true)],
	["min", ["SpinButton", "ScrollBar"], integer("Least value.", ...int32)],
	["max", ["SpinButton", "ScrollBar"], integer("Greatest value (100 for a SpinButton, 32767 for a ScrollBar when omitted).", ...int32)],
	["smallChange", ["SpinButton", "ScrollBar"], integer("Change of a click on an arrow.", ...int32)],
	["largeChange", ["ScrollBar"], integer("Change of a click on the track.", ...int32)],
	["orientation", ["SpinButton", "ScrollBar"], choice("Auto (by the shape), Vertical or Horizontal.", [-1, 0, 1]), ["Auto", "Vertical", "Horizontal"]],
	["proportionalThumb", ["ScrollBar"], flag("The thumb's size shows the visible part.")],
	["delay", ["SpinButton", "ScrollBar"], integer("Milliseconds between repeated changes while held.", 0, 2147483647)],
	["style", ["TabStrip", "MultiPage"], choice("Tabs, Buttons or None.", [0, 1, 2]), ["Tabs", "Buttons", "None"]],
	["tabOrientation", ["TabStrip", "MultiPage"], choice("Side of the tabs.", [0, 1, 2, 3]), ["Top", "Bottom", "Left", "Right"]],
	["multiRow", ["TabStrip", "MultiPage"], flag("Tabs in several rows.")],
	["tabFixedWidth", ["TabStrip", "MultiPage"], pointsUpTo("Width of every tab in points; 0 for each tab's own.", 7200)],
	["tabFixedHeight", ["TabStrip", "MultiPage"], pointsUpTo("Height of the tabs in points; 0 for the font's.", 7200)],
	// The form itself: its designer block (VBFrame) and its own record.
	["startUpPosition", FORM, choice("Where the form first shows: Manual, CenterOwner, CenterScreen, WindowsDefault.", [0, 1, 2, 3]), ["Manual", "CenterOwner", "CenterScreen", "WindowsDefault"]],
	["showModal", FORM, flag("Show waits until the form is closed (omitted: True).")],
	["tag", FORM, p("string", false, "supported", "Opaque metadata associated with the form (130 characters at most).", true)],
	["helpContextId", FORM, integer("Help topic of the form.", ...int32)],
	["rightToLeft", FORM, flag("Right-to-left reading order.")],
	["whatsThisButton", FORM, flag("A What's This button in the title bar.")],
	["whatsThisHelp", FORM, flag("Help through What's This.")],
	["enabled", FORM, flag("The form responds to the user.")],
	["borderColor", FORM, { ...color, description: "Color of a Single border." }],
	["cycle", FORM, choice("Tab from the last control of a Frame or Page: to the next, or back to its first.", [0, 2]), ["AllForms", "CurrentForm"]],
	["mousePointer", FORM, choice("Mouse pointer over the form.", pointers), pointerLabels],
	["specialEffect", FORM, choice("3D look of the edge.", effects), effectLabels],
	["zoom", FORM, integer("Percentage the controls are shown at.", 10, 400)],
	["drawBuffer", FORM, integer("Pixels of the off-screen buffer (32000 for a new form).", 16000, 1048576)],
	["scrollBars", FORM, choice("Scroll bars of the form.", [0, 1, 2, 3]), scrollBarLabels],
	["keepScrollBarsVisible", FORM, choice("Scroll bars shown even when there is nothing to scroll (omitted: Both).", [0, 1, 2, 3]), scrollBarLabels],
	["scrollWidth", FORM, pointsUpTo("Width of the scroll area in points; 0 for the form's.", 1000000)],
	["scrollHeight", FORM, pointsUpTo("Height of the scroll area in points; 0 for the form's.", 1000000)],
	["scrollLeft", FORM, pointsUpTo("How far the form is scrolled to the right, in points.", 1000000)],
	["scrollTop", FORM, pointsUpTo("How far the form is scrolled down, in points.", 1000000)],
	["pictureAlignment", FORM, choice("Where the background picture is: TopLeft, TopRight, Center, BottomLeft, BottomRight.", [0, 1, 2, 3, 4]), ["TopLeft", "TopRight", "Center", "BottomLeft", "BottomRight"]],
	["pictureSizeMode", FORM, choice("How the background picture fits: Clip, Stretch, Zoom.", [0, 1, 3]), ["Clip", "Stretch", "Zoom"]],
	["pictureTiling", FORM, flag("The background picture is repeated over the whole form.")],
];
const control = (type: string, canContainChildren: boolean, properties: Record<string, PropertyContract>): ControlContract => ({
	type,
	progId: `Forms.${type}.1`,
	canContainChildren,
	properties,
});

function buildControls(): Record<string, ControlContract> {
	const controls: Record<string, ControlContract> = {
		label: control("Label", false, typed("caption", "Text displayed by the label.")),
		textbox: control("TextBox", false, {
			...typed("text", "TextBox text.", "value", "TextBox value."),
			// RAS: written as a label over the box (crates/ras-form/src/placeholder.rs, spec §14.11.18).
			placeholder: p("string", false, "supported", "Gray hint shown while the box is empty and has no focus; releasing a mouse button over it gives the box the focus.", true),
		}),
		combobox: control("ComboBox", false, listControl()),
		listbox: control("ListBox", false, listControl()),
		commandbutton: control("CommandButton", false, typed("caption", "Button caption.")),
		checkbox: control("CheckBox", false, toggleControl("CheckBox caption.", "CheckBox checked state: true, false or \"Null\".")),
		optionbutton: control("OptionButton", false, toggleControl("OptionButton caption.", "OptionButton selected state: true, false or \"Null\".")),
		togglebutton: control("ToggleButton", false, toggleControl("ToggleButton caption.", "ToggleButton pressed state: true, false or \"Null\".")),
		spinbutton: control("SpinButton", false, { value: p("integer", false, "supported", "SpinButton value.", true) }),
		scrollbar: control("ScrollBar", false, { value: p("integer", false, "supported", "ScrollBar value.", true) }),
		image: control("Image", false, {}),
		frame: control("Frame", true, typed("caption", "Frame caption.")),
		multipage: {
			...control("MultiPage", true, {
				selectedIndex: p("integer", false, "supported", "Zero-based selected Page index, or -1 when no Page is selected.", true),
			}),
			allowedChildTypes: ["Page"],
		},
		page: {
			...control(
				"Page",
				true,
				typed(
					"caption",
					"Text displayed on the page tab.",
					"controlTipText",
					"Tooltip shown for the page.",
					"tag",
					"Opaque metadata associated with the page.",
					"accelerator",
					"Keyboard accelerator for the page.",
				),
			),
			allowedParentTypes: ["MultiPage"],
			excludedCommon: ["left", "top", "width", "height", "anchor"],
		},
		tabstrip: control("TabStrip", false, {
			selectedIndex: p("integer", false, "supported", "Zero-based selected Tab index, or -1 when no Tab is selected.", true),
			tabs: p("objectArray", false, "supported", "Standalone TabStrip tabs. An explicit empty array removes all tabs.", true),
		}),
	};
	for (const contract of Object.values(controls)) {
		const t = contract.type;
		if (PICTURE_TYPES.includes(t)) contract.properties.picture = pictureAction(t === "Image" ? "Picture embedded into the Image control." : t === "Frame" || t === "Page" ? "Background picture." : "Picture shown beside the caption.");
		if (["Image", "Frame", "Page"].includes(t)) {
			contract.properties.pictureAlignment = pictureAlignment;
			contract.properties.pictureSizeMode = pictureSizeMode;
		}
		if (!["Page", "Image", "SpinButton", "ScrollBar"].includes(t)) contract.properties.font = font;
		if (t !== "Page") contract.properties.backColor = color;
		if (t !== "Image" && t !== "Page") contract.properties.foreColor = color;
		if (["Label", "TextBox", "ComboBox", "ListBox", "CheckBox", "OptionButton", "ToggleButton"].includes(t)) contract.properties.textAlign = textAlign;
		if (["Frame", "TextBox", "ComboBox", "ListBox", "Label", "Image"].includes(t)) contract.properties.borderStyle = borderStyle;
		for (const [name, types, scalar, valueLabels] of scalarProperties)
			if (types.includes(t)) contract.properties[name] = valueLabels ? { ...scalar, valueLabels } : scalar;
		// The icon or cursor of MousePointer Custom (99), where there is a MousePointer.
		if (contract.properties.mousePointer) contract.properties.mouseIcon = mouseIcon;
	}
	// RAS's progress bar: written as four labels (ras-form progress.rs), operated through the
	// bundled class `ProgressBar`. Its properties are its own; it takes no focus.
	controls.progressbar = {
		type: "ProgressBar",
		progId: "RAS.ProgressBar",
		canContainChildren: false,
		excludedCommon: ["tabIndex", "anchor"],
		properties: {
			caption: p("string", false, "supported", "Text at the top left.", true),
			value: p("number", false, "supported", "Current value, between min and max.", true),
			min: p("number", false, "supported", "Least value (omitted: 0).", true),
			max: p("number", false, "supported", "Greatest value (omitted: 100).", true),
			showValue: flag("The percentage shows at the top right (omitted: true)."),
			barHeight: { ...p("number", false, "supported", "Height of the bar in points (omitted: 4.5).", true), minimum: 0.75, maximum: 1000 },
			barColor: { ...color, description: "Color of the bar (omitted: the system color highlight)." },
			trackColor: { ...color, description: "Color under the bar (omitted: #D7D7D7)." },
			valueColor: { ...color, description: "Color of the percentage (omitted: grayText)." },
			foreColor: { ...color, description: "Color of the caption." },
			font,
		},
	};
	// RAS's file / folder picker: written as a text box and a button (ras-form picker.rs), operated
	// through the bundled class `FilePicker`. The dialog's properties are those of Application.FileDialog.
	controls.filepicker = {
		type: "FilePicker",
		progId: "RAS.FilePicker",
		canContainChildren: false,
		properties: {
			text: p("string", false, "supported", "Path in the box (several are separated with ;).", true),
			value: p("string", false, "supported", "Path in the box, when text is not given.", true),
			dialogType: { ...choice("FileDialog type (omitted: FilePicker).", [1, 2, 3, 4]), valueLabels: ["Open", "SaveAs", "FilePicker", "FolderPicker"] },
			title: p("string", false, "supported", "Title of the dialog.", true),
			buttonName: p("string", false, "supported", "Text of the dialog's OK button.", true),
			allowMultiSelect: flag("Several files can be chosen (Open and FilePicker)."),
			initialFileName: p("string", false, "supported", "Where the dialog opens when the box is empty.", true),
			initialView: integer("InitialView of the dialog (msoFileDialogView; 0: the dialog's own).", 0, 9),
			filters: p("objectArray", false, "supported", "File types: [{ description, extensions }] (Open and FilePicker).", true),
			filterIndex: integer("File type chosen first (1 is the first of filters).", 1, 1000),
			buttonCaption: p("string", false, "supported", "Caption of the button (omitted: ...).", true),
			buttonWidth: { ...p("number", false, "supported", "Width of the button in points (omitted: 24).", true), minimum: 0.75, maximum: 1000 },
			locked: flag("The box cannot be edited (the button still chooses)."),
			foreColor: color,
			backColor: color,
			font,
		},
	};
	return controls;
}

const pictureAction = (description: string): PropertyContract => ({ ...p("object", false, "supported", description, true), editor: "picture", children: pictureActionProperties });
const mouseIcon = pictureAction("Icon or cursor (.ico / .cur) shown with MousePointer Custom (99).");
const pictureAlignment: PropertyContract = { ...p("integer", false, "supported", "Picture alignment: TopLeft, TopRight, Center, BottomLeft, BottomRight.", true, ["0", "1", "2", "3", "4"]), editor: "enum" };
const pictureSizeMode: PropertyContract = { ...p("integer", false, "supported", "Picture size mode: Clip, Stretch, Zoom.", true, ["0", "1", "3"]), editor: "enum" };

export const controlContracts = buildControls();
formProperties.picture = pictureAction("Background picture of the form.");
formProperties.mouseIcon = mouseIcon;
for (const [name, types, scalar, valueLabels] of scalarProperties)
	if (types.includes("UserForm")) formProperties[name] = valueLabels ? { ...scalar, valueLabels } : scalar;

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

export const systemColors: Record<string, number> = {
	scrollBar: 0,
	desktop: 1,
	activeCaption: 2,
	inactiveCaption: 3,
	menu: 4,
	window: 5,
	windowFrame: 6,
	menuText: 7,
	windowText: 8,
	captionText: 9,
	activeBorder: 10,
	inactiveBorder: 11,
	appWorkspace: 12,
	highlight: 13,
	highlightText: 14,
	buttonFace: 15,
	buttonShadow: 16,
	grayText: 17,
	buttonText: 18,
	inactiveCaptionText: 19,
	buttonHighlight: 20,
	buttonDarkShadow: 21,
	buttonLight: 22,
	infoText: 23,
	infoBackground: 24,
	hotLight: 26,
	gradientActiveCaption: 27,
	gradientInactiveCaption: 28,
	menuHighlight: 29,
	menuBar: 30,
};

/** Validates a `{ kind, value }` color; returns an error message or undefined. */
export function colorError(value: unknown): string | undefined {
	if (typeof value !== "object" || value === null || Array.isArray(value)) return t("色は { kind, value } のオブジェクトで指定します。", "A color is an object { kind, value }");
	const { kind, value: text } = value as { kind?: unknown; value?: unknown };
	if (kind === "rgb" && typeof text === "string" && /^#[0-9A-Fa-f]{6}$/.test(text)) return;
	if (kind === "system" && typeof text === "string" && Object.hasOwn(systemColors, text)) return;
	if (kind === "ole" && typeof text === "string" && /^0x[0-9A-Fa-f]{8}$/.test(text)) return;
	return `invalid ${String(kind)} color ${JSON.stringify(text)}`;
}

const labels: Record<string, string[]> = {
	textAlign: ["Left", "Center", "Right"],
	borderStyle: ["None", "Single"],
	pictureAlignment: ["TopLeft", "TopRight", "Center", "BottomLeft", "BottomRight"],
	pictureSizeMode: ["Clip", "Stretch", "Zoom"],
};
const charsets: [number, string][] = [
	[0, "ANSI"],
	[1, "Default"],
	[2, "Symbol"],
	[128, "Shift JIS"],
	[129, "Hangul"],
	[134, "GB2312"],
	[136, "Big5"],
	[161, "Greek"],
	[162, "Turkish"],
	[177, "Hebrew"],
	[178, "Arabic"],
	[186, "Baltic"],
	[204, "Cyrillic"],
	[222, "Thai"],
	[238, "East Europe"],
	[255, "OEM"],
];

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
	const names = contract.valueLabels ?? labels[field];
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
					child.suggestions = charsets.map(([value, label]) => ({ value, label }));
				}
				if (contract.editor === "color" && name === "value")
					child.suggestions = Object.keys(systemColors).map((value) => ({ value, label: value }));
				return child;
			});
	}
	return descriptor;
}
