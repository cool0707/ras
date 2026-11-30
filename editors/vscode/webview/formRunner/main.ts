// The panel of a user form shown by a debug run (spec §14.10.7). It draws the state the debug
// process reports (through the extension) and reports what the user does; the form's code
// decides everything else (values, focus, closing), so the panel keeps no state of its own.
import "./formRunner.css";
import { contentInsets, cursorOf, oleToCss, px } from "../../src/formRunner/protocol";
import { columnLayout, textColumnIndex } from "../../src/userForm/listItems";
import { backgroundPicture, picturePositionLayout } from "../../src/userForm/pictureLayout";
import { setDisplayLanguage, t } from "../../src/userForm/i18n";
import type { Language } from "../../src/userForm/i18n";
import { msFormsDefaultFont } from "../../src/userForm/toolbox";
import type { ControlSnapshot, ControlState, FontState, FormState, PanelMessage, UserAction } from "../../src/formRunner/protocol";

declare function acquireVsCodeApi(): { postMessage(message: unknown): void };
const vscode = acquireVsCodeApi();

function send(action: UserAction): void {
	vscode.postMessage({ type: "action", action });
}

function el<K extends keyof HTMLElementTagNameMap>(tag: K, className?: string, parent?: HTMLElement): HTMLElementTagNameMap[K] {
	const node = document.createElement(tag);
	if (className) node.className = className;
	parent?.appendChild(node);
	return node;
}

// ------------------------------------------------------------------ languages

// The display language (the panel's own text) and the content language (the project's code
// page: the font of a control without one) start as the page's `<html lang>`; the host's
// `language` message sets them.
let contentLanguage: Language = setDisplayLanguage(document.documentElement.lang);

function applyLanguages(display: string, content: Language): void {
	document.documentElement.lang = setDisplayLanguage(display);
	contentLanguage = content;
	document.documentElement.dataset.contentLang = content;
	closeButton.title = t("閉じる", "Close");
	note.textContent = t("デバッグ実行中のフォームです（RAS）。操作はフォームのコードで処理されます。", "A form of a debug run (RAS). What you do is handled by the form's code.");
}

// ------------------------------------------------------------------ the window

const app = document.getElementById("app") as HTMLElement;
const frame = el("div", "form-window", app);
const titleBar = el("div", "form-title", frame);
const titleText = el("span", "form-caption", titleBar);
const closeButton = el("button", "form-close", titleBar);
closeButton.type = "button";
closeButton.textContent = "✕";
closeButton.addEventListener("click", () => send({ t: "close" }));
const client = el("div", "form-client", frame);
// The controls, at the form's Zoom, over its scroll area (ScrollWidth / ScrollHeight).
const surface = el("div", "form-surface", client);
const onForm = (target: EventTarget | null) => target === client || target === surface;
client.addEventListener("click", (e) => {
	if (onForm(e.target)) send({ t: "click" });
});
client.addEventListener("dblclick", (e) => {
	if (onForm(e.target)) send({ t: "dblclick" });
});
// The sizing border of a form the user can resize (form.resizable, spec §14.11.17): the panel
// shows the size being dragged and the form's code decides the size it gets (its limits,
// UserForm_Resize), which the next state brings.
let dragSize: { width: number; height: number } | undefined;
let resizeSent = 0;
for (const edge of ["e", "s", "se"] as const) {
	const grip = el("div", `form-sizer form-sizer-${edge}`, frame);
	grip.addEventListener("pointerdown", (down) => {
		if (!state || down.button !== 0) return;
		down.preventDefault();
		grip.setPointerCapture(down.pointerId);
		const form = state.form;
		const start = { width: num(form.Width), height: num(form.Height) };
		const limit = (size: number, min: unknown, max: unknown) => {
			if (num(max) > 0) size = Math.min(size, num(max));
			return Math.max(size, num(min), 0);
		};
		const move = (e: PointerEvent) => {
			const dx = edge === "s" ? 0 : ((e.clientX - down.clientX) * 72) / 96;
			const dy = edge === "e" ? 0 : ((e.clientY - down.clientY) * 72) / 96;
			// Whole pixels, as a window is sized.
			const round = (points: number) => (Math.round((points * 96) / 72) * 72) / 96;
			dragSize = {
				width: round(limit(start.width + dx, form.MinimumWidth, form.MaximumWidth)),
				height: round(limit(start.height + dy, form.MinimumHeight, form.MaximumHeight)),
			};
			client.style.width = px(dragSize.width);
			client.style.height = px(dragSize.height);
			if (!resizeSent)
				resizeSent = requestAnimationFrame(() => {
					resizeSent = 0;
					if (dragSize) send({ t: "resize", ...dragSize });
				});
		};
		const end = () => {
			grip.removeEventListener("pointermove", move);
			grip.removeEventListener("pointerup", end);
			grip.removeEventListener("pointercancel", end);
			if (resizeSent) cancelAnimationFrame(resizeSent);
			resizeSent = 0;
			if (dragSize) send({ t: "resize", ...dragSize });
			dragSize = undefined;
		};
		grip.addEventListener("pointermove", move);
		grip.addEventListener("pointerup", end);
		grip.addEventListener("pointercancel", end);
	});
}
const banners = el("div", "banners", app);
const note = el("div", "note", app);
applyLanguages(document.documentElement.lang, contentLanguage);

function showBanner(text: string, kind: "error" | "info"): void {
	const banner = el("div", `banner ${kind}`, banners);
	el("span", "banner-text", banner).textContent = text;
	const dismiss = el("button", "banner-close", banner);
	dismiss.type = "button";
	dismiss.textContent = "✕";
	dismiss.title = t("閉じる", "Close");
	dismiss.addEventListener("click", () => banner.remove());
	while (banners.children.length > 3) banners.firstElementChild?.remove();
	if (kind === "info") setTimeout(() => banner.remove(), 2500);
}

// ------------------------------------------------------------------ controls

interface View {
	type: string;
	root: HTMLElement;
	/** Where the children of a container go. */
	content?: HTMLElement;
	/** The element that takes the focus. */
	focus?: HTMLElement;
	update(c: ControlSnapshot, enabled: boolean): void;
}

let state: FormState | undefined;
/** The scroll position last taken from the state (the user scrolls freely in between). */
let scrolled = "";
const views = new Map<string, View>();
/**
 * Inputs sent per control. While the form's code has not seen the last one, the text the
 * panel shows is newer than the state's (typing goes on during a slow `Change` handler).
 */
let inputSeq = 0;
const sentInput = new Map<string, number>();

function sendInput(control: string, text: string, selStart?: number): void {
	inputSeq++;
	sentInput.set(control.toLowerCase(), inputSeq);
	send({ t: "input", control, text, seq: inputSeq, selStart });
}

/** The state's text of a control is not behind what the user typed. */
function textIsCurrent(c: ControlSnapshot): boolean {
	return (c.inputSeq ?? 0) >= (sentInput.get(c.name.toLowerCase()) ?? 0);
}
/** Set while the panel moves the focus itself, so that the move is not reported back. */
let applyingFocus = false;

const str = (v: unknown) => (v === null || v === undefined ? "" : String(v));
const bool = (v: unknown) => v === true;
const num = (v: unknown, fallback = 0) => (typeof v === "number" && Number.isFinite(v) ? v : fallback);

function fontCss(node: HTMLElement, font: FontState | undefined): void {
	if (!font) return;
	const fallback = msFormsDefaultFont(contentLanguage);
	const stack = contentLanguage === "ja" ? `"Yu Gothic UI", "Meiryo UI", "Segoe UI", sans-serif` : `"Segoe UI", "Yu Gothic UI", "Meiryo UI", sans-serif`;
	node.style.fontFamily = `${JSON.stringify(font.Name ?? fallback.name)}, ${stack}`;
	node.style.fontSize = `${num(font.Size, fallback.size)}pt`;
	node.style.fontWeight = font.Bold ? "bold" : "normal";
	node.style.fontStyle = font.Italic ? "italic" : "normal";
	node.style.textDecoration = [font.Underline ? "underline" : "", font.Strikethrough ? "line-through" : ""].filter(Boolean).join(" ") || "none";
}

function colors(node: HTMLElement, s: ControlState, transparent = false): void {
	node.style.color = oleToCss(s.ForeColor) ?? "";
	node.style.backgroundColor = transparent ? "transparent" : (oleToCss(s.BackColor) ?? "");
}

const ALIGN = ["left", "left", "center", "right"];

/** Fills `node` with the caption and, when the control has one, its picture as PicturePosition places it. */
function captionWithPicture(node: HTMLElement, caption: string, picture: string | null | undefined, position: unknown): void {
	const key = JSON.stringify([caption, picture ?? "", position]);
	if (node.dataset.drawn === key) return;
	node.dataset.drawn = key;
	while (node.firstChild) node.firstChild.remove();
	if (!picture) {
		node.textContent = caption;
		return;
	}
	const layout = picturePositionLayout(position);
	const box = el("span", `picture-caption ${layout.direction}`, node);
	if (layout.direction !== "stack") {
		box.style.flexDirection = layout.direction;
		box.style.alignItems = layout.align;
	}
	const img = el("img", "caption-picture", box);
	img.src = picture;
	img.alt = "";
	img.draggable = false;
	if (caption) el("span", "caption-text", box).textContent = caption;
}

/** The background picture of a form, Frame or Page. */
function background(node: HTMLElement, picture: string | null | undefined, s: ControlState): void {
	const css = backgroundPicture(picture ?? undefined, s.PictureAlignment, s.PictureSizeMode, s.PictureTiling);
	node.style.backgroundImage = css.backgroundImage ?? "";
	node.style.backgroundPosition = css.backgroundPosition ?? "";
	node.style.backgroundSize = css.backgroundSize ?? "";
	node.style.backgroundRepeat = css.backgroundRepeat ?? "";
}

/**
 * Puts the state's text in a field. After a keystroke the form's code cancelled (KeyCode /
 * KeyAscii = 0: the text as it was) the caret stays where it was, and after one whose KeyAscii
 * it changed it goes to the state's SelStart, as in Excel; setting the value alone would put it
 * at the end. Call with the state that has seen the panel's last input (`textIsCurrent`).
 */
function textSetter(field: HTMLInputElement | HTMLTextAreaElement): (text: string, selStart: unknown) => void {
	// The text and the selection when a key went down, until the state that came of it arrives.
	let keyed: { value: string; start: number; end: number; typed: boolean } | undefined;
	field.addEventListener("keydown", () => {
		const end = field.value.length;
		keyed = { value: field.value, start: field.selectionStart ?? end, end: field.selectionEnd ?? end, typed: false };
	});
	field.addEventListener("input", () => {
		if (keyed) keyed.typed = true;
	});
	// A key that typed nothing (Home, an arrow) sends no input, so no state comes of it.
	field.addEventListener("keyup", () => {
		if (keyed && !keyed.typed) keyed = undefined;
	});
	return (text, selStart) => {
		const before = keyed?.typed ? keyed : undefined;
		if (before) keyed = undefined;
		if (field.value === text) return;
		field.value = text;
		if (!before || document.activeElement !== field) return;
		if (text === before.value) field.setSelectionRange(before.start, before.end);
		else if (typeof selStart === "number") field.setSelectionRange(Math.min(selStart, text.length), Math.min(selStart, text.length));
	};
}

function focusable(view: View, node: HTMLElement, name: string): void {
	view.focus = node;
	node.addEventListener("focus", () => {
		if (!applyingFocus) send({ t: "focus", control: name });
	});
}

function create(c: ControlSnapshot): View {
	const name = c.name;
	const root = el("div", `ctl ctl-${c.type.toLowerCase()}`);
	root.dataset.name = name;
	root.addEventListener("dblclick", (e) => {
		if ((e.target as HTMLElement).closest(".ctl") === root) send({ t: "dblclick", control: name });
	});
	const view: View = { type: c.type, root, update: () => undefined };
	switch (c.type) {
		case "Label": {
			const text = el("span", "label-text", root);
			root.addEventListener("click", () => send({ t: "click", control: name }));
			view.update = (s) => {
				captionWithPicture(text, str(s.state.Caption), s.picture, s.state.PicturePosition);
				root.style.whiteSpace = s.state.WordWrap === false ? "pre" : "pre-wrap";
				root.style.textAlign = ALIGN[num(s.state.TextAlign, 1)] ?? "left";
				colors(root, s.state, num(s.state.BackStyle, 1) === 0);
				root.classList.toggle("bordered", num(s.state.BorderStyle) === 1);
			};
			break;
		}
		case "TextBox": {
			let input: HTMLInputElement | HTMLTextAreaElement | undefined;
			let setText: ReturnType<typeof textSetter> | undefined;
			let multi: boolean | undefined;
			// The placeholder (spec §14.11.18): a label over the box while it is empty and has no
			// focus, as the label RAS writes into the workbook. Releasing a mouse button over it
			// gives the box the focus.
			const hint = el("span", "placeholder-label", root);
			hint.addEventListener("mousedown", (e) => e.preventDefault());
			hint.addEventListener("mouseup", () => {
				if (!input || input.disabled) return;
				hint.hidden = true;
				input.focus();
			});
			const showHint = () => {
				const field = input;
				hint.hidden = !hint.textContent || !field || field.value !== "" || document.activeElement === field;
			};
			view.update = (s, enabled) => {
				const isMulti = bool(s.state.MultiLine);
				if (input === undefined || multi !== isMulti) {
					input?.remove();
					multi = isMulti;
					input = el(isMulti ? "textarea" : "input", "field", root);
					root.insertBefore(input, hint);
					const field = input;
					focusable(view, field, name);
					setText = textSetter(field);
					field.addEventListener("input", () => {
						sendInput(name, field.value, field.selectionStart ?? undefined);
						showHint();
					});
					field.addEventListener("focus", showHint);
					field.addEventListener("blur", showHint);
				}
				if (input instanceof HTMLInputElement) input.type = str(s.state.PasswordChar) ? "password" : "text";
				if (textIsCurrent(s)) setText?.(str(s.state.Text), s.state.SelStart);
				input.readOnly = bool(s.state.Locked);
				input.disabled = !enabled;
				const max = num(s.state.MaxLength);
				if (max > 0) input.maxLength = max;
				else input.removeAttribute("maxlength");
				input.style.textAlign = ALIGN[num(s.state.TextAlign, 1)] ?? "left";
				colors(input, s.state, num(s.state.BackStyle, 1) === 0);
				hint.textContent = s.placeholder ?? "";
				hint.classList.toggle("multi", isMulti);
				hint.style.justifyContent = ["flex-start", "flex-start", "center", "flex-end"][num(s.state.TextAlign, 1)] ?? "flex-start";
				hint.style.textAlign = ALIGN[num(s.state.TextAlign, 1)] ?? "left";
				showHint();
			};
			break;
		}
		case "ComboBox": {
			let select: HTMLSelectElement | undefined;
			let input: HTMLInputElement | undefined;
			let setText: ReturnType<typeof textSetter> | undefined;
			const listId = `list-${Math.random().toString(36).slice(2)}`;
			const datalist = el("datalist", "", root);
			datalist.id = listId;
			// The drop button of MSForms, drawn over the field (clicks go through to it).
			const symbol = el("span", "combo-chevron", el("span", "combo-arrow", root));
			let shownList: string[] = [];
			view.update = (s, enabled) => {
				// The drop-down shows the columns of ColumnCount; the field holds the TextColumn.
				const rows = s.list ?? [];
				const widths = columnLayout(s.state.ColumnCount, s.state.ColumnWidths, num(s.state.Width), Math.max(1, ...rows.map((r) => r.length)));
				const shown = textColumnIndex(s.state.TextColumn, widths);
				// Columns 0 wide are hidden, in the drop-down as in the field.
				const list = rows.map((row, i) =>
					widths.length > 1 ? row.slice(0, widths.length).filter((_, n) => widths[n] > 0).join("  ") : shown < 0 ? String(i) : (row[shown] ?? ""),
				);
				shownList = list;
				const dropDownList = num(s.state.Style) === 2;
				const button = num(s.state.ShowDropButtonWhen, 2);
				root.classList.toggle("drop-never", button === 0);
				root.classList.toggle("drop-focus", button === 1);
				// DropButtonStyle: Plain, Arrow, Ellipsis, Reduce.
				const style = num(s.state.DropButtonStyle, 1);
				symbol.className = ["", "combo-chevron", "combo-ellipsis", "combo-reduce"][style] ?? "combo-chevron";
				symbol.textContent = style === 2 ? "…" : "";
				if (dropDownList) {
					input?.remove();
					input = undefined;
					if (select === undefined) {
						const field = el("select", "field", root);
						select = field;
						focusable(view, field, name);
						field.addEventListener("change", () => send({ t: "select", control: name, index: field.selectedIndex }));
					}
					fillOptions(select, list);
					select.selectedIndex = s.listIndex ?? -1;
					select.disabled = !enabled || bool(s.state.Locked);
					colors(select, s.state);
				} else {
					select?.remove();
					select = undefined;
					if (input === undefined) {
						const field = el("input", "field", root);
						input = field;
						field.setAttribute("list", listId);
						focusable(view, field, name);
						field.addEventListener("input", (e) => {
							// Picking from the list replaces the whole text.
							const picked = (e as InputEvent).inputType === "insertReplacementText" || (e as InputEvent).inputType === undefined;
							const index = picked ? shownList.indexOf(field.value) : -1;
							if (index >= 0) send({ t: "select", control: name, index });
							else sendInput(name, field.value, field.selectionStart ?? undefined);
						});
						setText = textSetter(field);
					}
					while (datalist.firstChild) datalist.firstChild.remove();
					for (const item of list) el("option", "", datalist).value = item;
					if (textIsCurrent(s)) setText?.(str(s.state.Text), s.state.SelStart);
					input.readOnly = bool(s.state.Locked);
					input.disabled = !enabled;
					colors(input, s.state);
				}
			};
			break;
		}
		case "ListBox": {
			// Drawn here rather than by a <select>, which has no columns: the rows of the items
			// in the columns of ColumnCount / ColumnWidths, under a row of headings (ColumnHeads).
			const box = el("div", "field listbox", root);
			box.tabIndex = 0;
			box.setAttribute("role", "listbox");
			focusable(view, box, name);
			let current: ControlSnapshot = c;
			let enabled = true;
			let anchor = -1;
			const choose = (index: number, e?: MouseEvent | KeyboardEvent) => {
				if (!enabled || index < 0 || index >= (current.list ?? []).length) return;
				const mode = num(current.state.MultiSelect);
				if (mode === 0) return send({ t: "select", control: name, index });
				const selected = (current.list ?? []).map((_, i) => !!current.selected?.[i]);
				if (mode === 1 || e?.ctrlKey || e?.metaKey) {
					// Multi: a click turns an item on or off; Extended with Ctrl the same.
					selected[index] = !selected[index];
					anchor = index;
				} else if (e?.shiftKey && anchor >= 0) {
					selected.forEach((_, i) => (selected[i] = i >= Math.min(anchor, index) && i <= Math.max(anchor, index)));
				} else {
					selected.forEach((_, i) => (selected[i] = i === index));
					anchor = index;
				}
				send({ t: "select", control: name, index, selected });
			};
			box.addEventListener("click", (e) => {
				const row = (e.target as HTMLElement).closest<HTMLElement>(".lb-row");
				if (row) choose(Number(row.dataset.index), e);
			});
			box.addEventListener("keydown", (e) => {
				const count = (current.list ?? []).length;
				const at = current.listIndex ?? -1;
				const next = e.key === "ArrowDown" ? Math.min(count - 1, at + 1) : e.key === "ArrowUp" ? Math.max(0, at - 1) : e.key === "Home" ? 0 : e.key === "End" ? count - 1 : undefined;
				if (next !== undefined) {
					e.preventDefault();
					if (num(current.state.MultiSelect) === 0) choose(next, e);
					else send({ t: "select", control: name, index: next, selected: (current.list ?? []).map((_, i) => !!current.selected?.[i]) });
				} else if (e.key === " " && num(current.state.MultiSelect) !== 0) {
					e.preventDefault();
					choose(at, e);
				}
			});
			let drawn = "";
			view.update = (s, on) => {
				current = s;
				enabled = on && !bool(s.state.Locked);
				const rows = s.list ?? [];
				const optionBox = num(s.state.ListStyle) === 1 ? (num(s.state.MultiSelect) !== 0 ? "check" : "option") : "";
				const widths = columnLayout(s.state.ColumnCount, s.state.ColumnWidths, Math.max(0, num(s.state.Width) - 4), Math.max(1, ...rows.map((r) => r.length)));
				const cells = widths.length > 1 || bool(s.state.ColumnHeads);
				const key = JSON.stringify([rows, widths, cells, optionBox, bool(s.state.ColumnHeads)]);
				if (key !== drawn) {
					drawn = key;
					while (box.firstChild) box.firstChild.remove();
					const line = (row: string[], node: HTMLElement) => {
						if (!cells) return void (el("span", "lb-text", node).textContent = row[0] ?? "");
						widths.forEach((w, i) => {
							const cell = el("span", "lb-cell", node);
							cell.style.width = px(w);
							cell.textContent = row[i] ?? "";
						});
					};
					if (bool(s.state.ColumnHeads)) line([], el("div", "lb-heads", box));
					rows.forEach((row, index) => {
						const node = el("div", "lb-row", box);
						node.dataset.index = String(index);
						node.setAttribute("role", "option");
						if (optionBox) el("span", `lb-box ${optionBox}`, node);
						line(row, node);
					});
				}
				[...box.querySelectorAll<HTMLElement>(".lb-row")].forEach((node, index) => {
					node.classList.toggle("selected", !!s.selected?.[index]);
					node.classList.toggle("current", index === s.listIndex);
					node.setAttribute("aria-selected", String(!!s.selected?.[index]));
				});
				box.classList.toggle("disabled", !on);
				colors(box, s.state);
			};
			break;
		}
		case "CommandButton":
		case "ToggleButton": {
			const button = el("button", "button", root);
			button.type = "button";
			focusable(view, button, name);
			button.addEventListener("click", () => send({ t: "click", control: name }));
			view.update = (s, enabled) => {
				captionWithPicture(button, str(s.state.Caption), s.picture, s.state.PicturePosition);
				button.disabled = !enabled;
				button.classList.toggle("default", bool(s.state.Default));
				if (c.type === "ToggleButton") {
					button.classList.toggle("pressed", s.state.Value === true);
					button.classList.toggle("mixed", s.state.Value === null);
				}
				colors(button, s.state, num(s.state.BackStyle, 1) === 0);
			};
			break;
		}
		case "CheckBox":
		case "OptionButton": {
			const label = el("label", "toggle", root);
			const box = el("input", "", label);
			box.type = c.type === "CheckBox" ? "checkbox" : "radio";
			const caption = el("span", "", label);
			focusable(view, box, name);
			// The form's code sets the value; the box shows it when the state comes back.
			box.addEventListener("click", (e) => {
				e.preventDefault();
				send({ t: "click", control: name });
			});
			view.update = (s, enabled) => {
				captionWithPicture(caption, str(s.state.Caption), s.picture, s.state.PicturePosition);
				box.checked = s.state.Value === true;
				label.classList.toggle("null", s.state.Value === null);
				box.disabled = !enabled;
				label.classList.toggle("disabled", !enabled);
				colors(root, s.state, true);
			};
			break;
		}
		case "SpinButton": {
			const up = el("button", "spin up", root);
			const down = el("button", "spin down", root);
			up.type = down.type = "button";
			focusable(view, up, name);
			down.addEventListener("focus", () => {
				if (!applyingFocus) send({ t: "focus", control: name });
			});
			up.addEventListener("click", () => send({ t: "spin", control: name, delta: 1 }));
			down.addEventListener("click", () => send({ t: "spin", control: name, delta: -1 }));
			view.update = (s, enabled) => {
				const horizontal = num(s.state.Orientation, -1) === 1 || (num(s.state.Orientation, -1) === -1 && num(s.state.Width) > num(s.state.Height));
				root.classList.toggle("horizontal", horizontal);
				up.textContent = horizontal ? "▶" : "▲";
				down.textContent = horizontal ? "◀" : "▼";
				up.disabled = down.disabled = !enabled;
				colors(root, s.state);
			};
			break;
		}
		case "ScrollBar": {
			const range = el("input", "range", root);
			range.type = "range";
			focusable(view, range, name);
			range.addEventListener("input", () => send({ t: "scroll", control: name, value: Number(range.value) }));
			view.update = (s, enabled) => {
				const lo = Math.min(num(s.state.Min), num(s.state.Max));
				const hi = Math.max(num(s.state.Min), num(s.state.Max));
				range.min = String(lo);
				range.max = String(hi);
				range.step = String(Math.max(1, num(s.state.SmallChange, 1)));
				range.value = String(num(s.state.Value));
				range.disabled = !enabled;
				const vertical = num(s.state.Orientation, -1) === 0 || (num(s.state.Orientation, -1) === -1 && num(s.state.Height) > num(s.state.Width));
				root.classList.toggle("vertical", vertical);
				range.style.width = vertical ? px(s.state.Height) : "100%";
			};
			break;
		}
		case "Image": {
			const img = el("img", "picture", root);
			img.alt = "";
			img.draggable = false;
			root.addEventListener("click", () => send({ t: "click", control: name }));
			view.update = (s) => {
				if (s.picture) img.src = s.picture;
				else img.removeAttribute("src");
				img.style.display = s.picture ? "" : "none";
				const mode = num(s.state.PictureSizeMode);
				img.style.objectFit = mode === 1 ? "fill" : mode === 3 ? "contain" : "none";
				img.style.objectPosition = ["left top", "right top", "center", "left bottom", "right bottom"][num(s.state.PictureAlignment, 2)] ?? "center";
				colors(root, s.state);
				root.classList.toggle("bordered", num(s.state.BorderStyle, 1) === 1);
			};
			break;
		}
		case "Frame": {
			const caption = el("span", "frame-caption", root);
			const content = el("div", "content", root);
			view.content = content;
			root.addEventListener("click", (e) => {
				if (e.target === root || e.target === content) send({ t: "click", control: name });
			});
			view.update = (s) => {
				caption.textContent = str(s.state.Caption);
				caption.style.display = str(s.state.Caption) ? "" : "none";
				root.classList.toggle("has-caption", str(s.state.Caption) !== "");
				colors(root, s.state);
				caption.style.backgroundColor = root.style.backgroundColor;
				background(content, s.picture, s.state);
				const inset = contentInsets("Frame");
				content.style.left = px(inset.left);
				content.style.top = px(inset.top);
			};
			break;
		}
		case "MultiPage":
		case "TabStrip": {
			const tabs = el("div", "tabs", root);
			const content = el("div", "content", root);
			if (c.type === "MultiPage") view.content = content;
			view.update = (s, enabled) => {
				const pages = c.type === "MultiPage" ? (state?.controls ?? []).filter((x) => x.parent === name && x.type === "Page").map((p) => p.state) : (s.tabs ?? []);
				const current = num(s.state.Value);
				while (tabs.firstChild) tabs.firstChild.remove();
				pages.forEach((page, index) => {
					if (page.Visible === false) return;
					const tab = el("button", index === current ? "tab active" : "tab", tabs);
					tab.type = "button";
					el("span", "tab-text", tab).textContent = str(page.Caption) || str(page.Name);
					tab.disabled = !enabled || page.Enabled === false;
					tab.tabIndex = index === current ? 0 : -1;
					tab.addEventListener("focus", () => {
						if (!applyingFocus) send({ t: "focus", control: name });
					});
					tab.addEventListener("click", () => send({ t: "page", control: name, index }));
					if (index === current) view.focus = tab;
				});
				colors(root, s.state);
				const inset = contentInsets(c.type, s.state.TabOrientation);
				content.style.left = px(inset.left);
				content.style.top = px(inset.top);
				content.style.right = px(inset.right);
				content.style.bottom = px(inset.bottom);
			};
			break;
		}
		case "Page": {
			const content = el("div", "content", root);
			view.content = content;
			view.update = (s) => {
				colors(root, s.state);
				background(root, s.picture, s.state);
			};
			break;
		}
		default:
			root.textContent = `${c.type}: ${name}`;
			root.classList.add("unknown");
	}
	return view;
}

/** The plain properties that change how any control looks (formRunner.css draws them). */
function look(root: HTMLElement, s: ControlState, type: string, mouseIcon?: string | null): void {
	const effect = s.SpecialEffect;
	if (typeof effect === "number") root.dataset.effect = String(effect);
	else delete root.dataset.effect;
	root.classList.toggle("caption-left", s.Alignment === 0);
	root.classList.toggle("wrap", s.WordWrap === true);
	root.classList.toggle("no-wrap", s.WordWrap === false);
	const border = oleToCss(s.BorderColor);
	if (border) root.style.setProperty("--border-color", border);
	else root.style.removeProperty("--border-color");
	root.style.cursor = cursorOf(s.MousePointer, mouseIcon);
	if (type === "MultiPage" || type === "TabStrip") {
		for (const n of [0, 1, 2]) root.classList.toggle(`tab-style-${n}`, num(s.Style) === n);
		for (const n of [1, 2, 3]) root.classList.toggle(`tab-orient-${n}`, num(s.TabOrientation) === n);
	}
}

function fillOptions(select: HTMLSelectElement, items: string[]): void {
	const current = [...select.options].map((o) => o.text);
	if (current.length === items.length && current.every((t, i) => t === items[i])) return;
	while (select.firstChild) select.firstChild.remove();
	for (const item of items) el("option", "", select).text = item;
}

// ------------------------------------------------------------------ drawing a state

function render(next: FormState, focus: string | undefined): void {
	state = next;
	const form = next.form;
	titleText.textContent = str(form.Caption);
	client.style.width = px(dragSize?.width ?? form.Width);
	client.style.height = px(dragSize?.height ?? form.Height);
	frame.classList.toggle("resizable", form.Resizable === true);
	colors(client, form);
	fontCss(client, form.Font as FontState | undefined);
	frame.classList.toggle("disabled", form.Enabled === false);
	// BorderStyle / BorderColor and SpecialEffect draw the edge of the client area.
	client.classList.toggle("bordered", num(form.BorderStyle) === 1);
	client.style.setProperty("--border-color", oleToCss(form.BorderColor) ?? "");
	client.dataset.effect = String(num(form.SpecialEffect));
	client.style.cursor = cursorOf(form.MousePointer, form.MouseIconData as string | undefined);
	background(surface, form.PictureData as string | undefined, form);
	// Zoom scales the controls; the scroll bars (ScrollBars, KeepScrollBarsVisible) scroll
	// the area of ScrollWidth × ScrollHeight (0: the form's size).
	const zoom = Math.min(400, Math.max(10, num(form.Zoom, 100))) / 100;
	surface.style.zoom = String(zoom);
	surface.style.width = px(Math.max(num(form.ScrollWidth), num(form.Width) / zoom));
	surface.style.height = px(Math.max(num(form.ScrollHeight), num(form.Height) / zoom));
	const bars = num(form.ScrollBars);
	const keep = num(form.KeepScrollBarsVisible, 3);
	client.style.overflowX = bars & 1 ? (keep & 1 ? "scroll" : "auto") : "hidden";
	client.style.overflowY = bars & 2 ? (keep & 2 ? "scroll" : "auto") : "hidden";
	const scrollTo = { left: (num(form.ScrollLeft) * 96 * zoom) / 72, top: (num(form.ScrollTop) * 96 * zoom) / 72 };
	if (scrolled !== `${scrollTo.left},${scrollTo.top}`) {
		scrolled = `${scrollTo.left},${scrollTo.top}`;
		client.scrollTo(scrollTo);
	}

	const byName = new Map(next.controls.map((c) => [c.name.toLowerCase(), c]));
	for (const [key, view] of views) {
		const c = byName.get(key);
		if (!c || c.type !== view.type) {
			view.root.remove();
			views.delete(key);
		}
	}
	const enabledOf = (c: ControlSnapshot): boolean => {
		for (let x: ControlSnapshot | undefined = c, guard = 0; x && guard < 64; x = x.parent ? byName.get(x.parent.toLowerCase()) : undefined, guard++) {
			if (x.state.Enabled === false) return false;
		}
		return form.Enabled !== false;
	};
	// Containers first, so that their children have a place to go.
	for (const c of next.controls) {
		const key = c.name.toLowerCase();
		let view = views.get(key);
		if (!view) {
			view = create(c);
			views.set(key, view);
		}
	}
	for (const c of next.controls) {
		const view = views.get(c.name.toLowerCase()) as View;
		const parent = c.parent ? views.get(c.parent.toLowerCase()) : undefined;
		const home = parent?.content ?? surface;
		if (view.root.parentElement !== home) home.appendChild(view.root);
		const s = c.state;
		if (c.type === "Page") {
			const owner = parent ? byName.get(c.parent.toLowerCase()) : undefined;
			const pages = next.controls.filter((x) => x.parent === c.parent && x.type === "Page");
			view.root.style.display = owner && num(owner.state.Value) === pages.indexOf(c) && s.Visible !== false ? "" : "none";
		} else {
			view.root.style.left = px(s.Left);
			view.root.style.top = px(s.Top);
			view.root.style.width = px(s.Width);
			view.root.style.height = px(s.Height);
			view.root.style.display = s.Visible === false ? "none" : "";
		}
		view.root.title = str(s.ControlTipText);
		fontCss(view.root, s.Font);
		view.update(c, enabledOf(c));
		look(view.root, s, c.type, c.mouseIcon);
		if (view.focus) view.focus.tabIndex = s.TabStop === false ? -1 : num(s.TabIndex) + 1;
	}
	if (focus) {
		const target = views.get(focus.toLowerCase())?.focus;
		if (target && document.activeElement !== target) {
			applyingFocus = true;
			try {
				target.focus();
			} finally {
				applyingFocus = false;
			}
		}
	}
}

// ------------------------------------------------------------------ keys and the mouse

/** The control an event happened in (the innermost), or undefined for the form itself. */
function controlOf(target: EventTarget | null): HTMLElement | undefined {
	return (target instanceof Element ? target.closest<HTMLElement>(".ctl") : null) ?? undefined;
}

/** The Shift argument of the key and mouse events: 1 Shift, 2 Ctrl, 4 Alt. */
function shiftOf(e: KeyboardEvent | MouseEvent): number {
	return (e.shiftKey ? 1 : 0) | (e.ctrlKey ? 2 : 0) | (e.altKey ? 4 : 0);
}

/** The KeyAscii a key types (KeyPress), or undefined for a key that types nothing. */
function keyAsciiOf(e: KeyboardEvent): number | undefined {
	if (e.altKey || e.metaKey) return undefined;
	if (e.key === "Enter") return 13;
	if (e.key === "Backspace") return 8;
	if (e.key === "Escape") return 27;
	if (e.ctrlKey) return /^[a-z]$/i.test(e.key) ? e.key.toUpperCase().charCodeAt(0) - 64 : undefined;
	return [...e.key].length === 1 ? e.key.charCodeAt(0) : undefined;
}

// KeyDown, KeyPress and KeyUp (spec §14.10.7) go to the form's code with the control that has
// the focus; what the key does in the panel goes on as well, and the form's code undoes the
// text of a keystroke it cancels (KeyCode / KeyAscii = 0). Keys of the IME's conversion are
// not reported.
function keyEvent(e: KeyboardEvent, event: "KeyDown" | "KeyUp"): void {
	if (!state || e.isComposing || e.keyCode === 229) return;
	if (e.target !== document.body && !client.contains(e.target as Node)) return;
	const control = controlOf(e.target)?.dataset.name;
	send({ t: "key", control, event, keyCode: e.keyCode, shift: shiftOf(e) });
	if (event === "KeyDown") {
		const keyAscii = keyAsciiOf(e);
		if (keyAscii !== undefined) send({ t: "keypress", control, keyAscii });
	}
}
document.addEventListener("keydown", (e) => keyEvent(e, "KeyDown"), true);
document.addEventListener("keyup", (e) => keyEvent(e, "KeyUp"), true);

// MouseDown / MouseUp, at the position in the control (or the form's client area) in points.
function mouseEvent(e: PointerEvent, event: "MouseDown" | "MouseUp"): void {
	if (!state || !client.contains(e.target as Node)) return;
	const node = controlOf(e.target);
	const box = (node ?? surface).getBoundingClientRect();
	// (The form's Zoom scales what is drawn; the position is in the control's own points.)
	const width = (node ?? surface).offsetWidth;
	const scale = box.width > 0 && width > 0 ? width / box.width : 1;
	const points = (n: number) => Math.round(n * scale * 0.75 * 100) / 100;
	send({
		t: "mouse",
		control: node?.dataset.name,
		event,
		button: e.button === 2 ? 2 : e.button === 1 ? 4 : 1,
		shift: shiftOf(e),
		x: points(e.clientX - box.left),
		y: points(e.clientY - box.top),
	});
}
document.addEventListener("pointerdown", (e) => mouseEvent(e, "MouseDown"), true);
document.addEventListener("pointerup", (e) => mouseEvent(e, "MouseUp"), true);

// Enter presses the default button and Esc the cancel button, as in a dialog box of Windows.
document.addEventListener("keydown", (e) => {
	if (!state || (e.key !== "Enter" && e.key !== "Escape")) return;
	const target = e.target as HTMLElement;
	if (e.key === "Enter" && (target instanceof HTMLTextAreaElement || target instanceof HTMLButtonElement)) return;
	const property = e.key === "Enter" ? "Default" : "Cancel";
	const button = state.controls.find((c) => c.type === "CommandButton" && c.state[property] === true && c.state.Visible !== false && c.state.Enabled !== false);
	if (!button) return;
	e.preventDefault();
	send({ t: "click", control: button.name, key: true });
});

window.addEventListener("message", (event: MessageEvent<PanelMessage>) => {
	const message = event.data;
	switch (message.type) {
		case "language":
			applyLanguages(message.language, message.contentLanguage);
			if (state) render(state, undefined);
			break;
		case "state":
			render(message.state, message.focus);
			break;
		case "error":
			showBanner(message.message, "error");
			break;
		case "blocked":
			showBanner(t("モーダル フォームが表示されている間は、ほかのフォームは操作できません。", "Other forms cannot be used while a modal form is shown."), "info");
			break;
		case "ended":
			showBanner(t("プログラムは終了しました。", "The program has ended."), "info");
			break;
	}
});

vscode.postMessage({ type: "ready" });
