/* Ported from xlflow (https://github.com/harumiWeb/xlflow), MIT License,
   Copyright (c) 2026 harumiWeb. See THIRD_PARTY_NOTICES.md. */
import type { EditorDescriptor } from "./types";
import { fontStyle } from "./appearance";
import { useEffect, useId, useRef, useState } from "preact/hooks";
import { validNumericInput } from "./numeric";
import { Icon } from "../Icon";
import { contentLanguage, t } from "../language";
import type { Language } from "../../../src/userForm/i18n";

// Suggestions only: any name may be typed. Each is drawn in itself, so a font
// the machine lacks shows in the fallback face. The fonts of the content language
// (the project's code page) come first.
const japaneseFamilies = [
  "MS UI Gothic",
  "MS Gothic",
  "MS PGothic",
  "MS Mincho",
  "MS PMincho",
  "Meiryo",
  "Meiryo UI",
  "Yu Gothic",
  "Yu Gothic UI",
  "Yu Mincho",
  "BIZ UDGothic",
  "BIZ UDPGothic",
];
const latinFamilies = [
  "Segoe UI",
  "Tahoma",
  "Arial",
  "Calibri",
  "Verdana",
  "Times New Roman",
  "Georgia",
  "Consolas",
  "Courier New",
];
function fontFamilies(language: Language): { group: string; names: string[] }[] {
  const japanese = { group: t("日本語", "Japanese"), names: japaneseFamilies };
  // English Office's MSForms default (Tahoma) first.
  const latin = {
    group: t("欧文", "Latin"),
    names: language === "ja" ? latinFamilies : ["Tahoma", ...latinFamilies.filter((name) => name !== "Tahoma")],
  };
  return language === "ja" ? [japanese, latin] : [latin, japanese];
}
const sizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
// Windows character sets (LOGFONT lfCharSet), the "文字セット" (Script) of the font dialog.
const charsetLabels: [number, string, string][] = [
  [0, "欧文 (ANSI)", "Western (ANSI)"],
  [1, "既定 (DEFAULT)", "Default (DEFAULT)"],
  [2, "記号 (SYMBOL)", "Symbol (SYMBOL)"],
  [128, "日本語 (SHIFTJIS)", "Japanese (SHIFTJIS)"],
  [129, "韓国語 (HANGUL)", "Korean (HANGUL)"],
  [134, "簡体中国語 (GB2312)", "Simplified Chinese (GB2312)"],
  [136, "繁体中国語 (BIG5)", "Traditional Chinese (BIG5)"],
  [161, "ギリシャ語", "Greek"],
  [162, "トルコ語", "Turkish"],
  [163, "ベトナム語", "Vietnamese"],
  [177, "ヘブライ語", "Hebrew"],
  [178, "アラビア語", "Arabic"],
  [186, "バルト言語", "Baltic"],
  [204, "キリル (RUSSIAN)", "Cyrillic (RUSSIAN)"],
  [222, "タイ語", "Thai"],
  [238, "中央ヨーロッパ", "Central European"],
  [255, "OEM", "OEM"],
];
const charsetList = (): [number, string][] => charsetLabels.map(([n, ja, en]) => [n, t(ja, en)]);
const styleToggleLabels: { field: string; label: [string, string]; glyph: string; css: string }[] = [
  { field: "bold", label: ["太字", "Bold"], glyph: "B", css: "font-weight:700" },
  { field: "italic", label: ["斜体", "Italic"], glyph: "I", css: "font-style:italic" },
  { field: "underline", label: ["下線", "Underline"], glyph: "U", css: "text-decoration:underline" },
  { field: "strikeThrough", label: ["取り消し線", "Strikethrough"], glyph: "S", css: "text-decoration:line-through" },
];
const styleToggleList = () => styleToggleLabels.map((toggle) => ({ ...toggle, label: t(...toggle.label) }));
const known = new Set([
  "name",
  "size",
  "charset",
  "pitchAndFamily",
  ...styleToggleLabels.map((toggle) => toggle.field),
]);

interface Props {
  descriptor: EditorDescriptor;
  value: Record<string, unknown>;
  disabled: boolean;
  unset: string;
  sample: string;
  onChange: (field: string, value: unknown, valid?: boolean) => void;
}
export function FontEditor({ descriptor, value, disabled, unset, sample, onChange }: Props) {
  const id = useId();
  const families = fontFamilies(contentLanguage());
  const charsets = charsetList();
  const styleToggles = styleToggleList();
  const children = descriptor.children ?? [];
  const child = (field: string) => children.find((item) => item.field === field);
  const name = typeof value.name === "string" ? value.name : "";
  const [filter, setFilter] = useState("");
  const [sizeText, setSizeText] = useState(() =>
    typeof value.size === "number" || typeof value.size === "string" ? String(value.size) : "",
  );
  const list = useRef<HTMLDivElement>(null);
  useEffect(() => {
    list.current
      ?.querySelector<HTMLElement>('[aria-selected="true"]')
      ?.scrollIntoView({ block: "center" });
  }, []);
  const needle = filter.trim().toLowerCase();
  const listed = families.flatMap((family) => family.names);
  const groups = [
    ...(name && !listed.includes(name) ? [{ group: t("現在", "Current"), names: [name] }] : []),
    ...families,
  ]
    .map((family) => ({
      ...family,
      names: family.names.filter((item) => !needle || item.toLowerCase().includes(needle)),
    }))
    .filter((family) => family.names.length > 0);
  const numeric = (field: string, text: string) => {
    const descriptor = child(field);
    if (!descriptor) return;
    const valid = validNumericInput(text, descriptor);
    onChange(field, valid ? Number(text) : text, valid);
  };
  const sizeDescriptor = child("size");
  const charsetDescriptor = child("charset");
  const pitchDescriptor = child("pitchAndFamily");
  const extra = children.filter((item) => !known.has(item.field));
  const charset = typeof value.charset === "number" ? value.charset : undefined;
  return (
    <div class="font-editor">
      <div class="font-editor-main">
        {child("name") && (
          <div class="font-family">
            <input
              id={`${id}-name`}
              class="font-family-input"
              type="text"
              aria-label={t("フォント名", "Font name")}
              placeholder={value.name === null ? "null" : unset}
              disabled={disabled}
              spellcheck={false}
              value={name}
              onInput={(event) => {
                onChange("name", event.currentTarget.value);
                setFilter(event.currentTarget.value);
              }}
              onFocus={(event) => event.currentTarget.select()}
            />
            <div ref={list} class="font-family-list" role="listbox" aria-label={t("フォント名", "Font name")}>
              {groups.map((family) => (
                <div role="group" aria-label={family.group}>
                  <div class="font-family-group">{family.group}</div>
                  {family.names.map((item) => (
                    <button
                      type="button"
                      role="option"
                      class="font-family-option"
                      aria-selected={item === name}
                      disabled={disabled}
                      style={{ fontFamily: `${JSON.stringify(item)}, sans-serif` }}
                      onClick={() => {
                        onChange("name", item);
                        setFilter("");
                      }}
                    >
                      {item}
                    </button>
                  ))}
                </div>
              ))}
              {groups.length === 0 && (
                <p class="notice font-family-empty">
                  {t("一覧にないフォント名をそのまま使います。", "A font name not in the list is used as it is.")}
                </p>
              )}
            </div>
          </div>
        )}
        <div class="font-side">
          {sizeDescriptor && (
            <div class="font-section">
              <label class="font-section-title" for={`${id}-size`}>
                {t("サイズ", "Size")}
              </label>
              <SizeCombo
                id={`${id}-size`}
                text={sizeText}
                current={typeof value.size === "number" ? value.size : undefined}
                disabled={disabled}
                placeholder={value.size === null ? "null" : unset}
                onText={(text) => {
                  setSizeText(text);
                  numeric("size", text);
                }}
              />
            </div>
          )}
          {styleToggles.some((toggle) => child(toggle.field)) && (
            <div class="font-section">
              <span class="font-section-title">{t("スタイル", "Style")}</span>
              <div class="font-style-toggles" role="group" aria-label={t("スタイル", "Style")}>
                {styleToggles
                  .filter((toggle) => child(toggle.field))
                  .map((toggle) => (
                    <button
                      type="button"
                      class="font-style-toggle"
                      aria-pressed={value[toggle.field] === true}
                      aria-label={toggle.label}
                      title={toggle.label}
                      disabled={disabled}
                      onClick={() => onChange(toggle.field, value[toggle.field] !== true)}
                    >
                      <span style={toggle.css}>{toggle.glyph}</span>
                    </button>
                  ))}
              </div>
            </div>
          )}
        </div>
      </div>
      <div class="font-editor-sample">
        <div
          class="font-editor-sample-text"
          style={fontStyle(value)}
          contentEditable={!disabled}
          spellcheck={false}
          data-handles-enter
          aria-label={t("サンプル（編集できます）", "Sample (editable)")}
        >
          {sample}
        </div>
        <span class="font-editor-sample-meta">
          {[name || unset, typeof value.size === "number" ? `${value.size} pt` : undefined]
            .filter(Boolean)
            .join(" · ")}
        </span>
      </div>
      {(charsetDescriptor || pitchDescriptor || extra.length > 0) && (
        <details class="font-advanced">
          <summary>{t("詳細設定", "Advanced")}</summary>
          <div class="property-editor-fields">
            {charsetDescriptor && (
              <label class="property-editor-field" for={`${id}-charset`}>
                <span>{t("文字セット", "Script")}</span>
                <select
                  id={`${id}-charset`}
                  disabled={disabled}
                  value={charset === undefined ? "__unset__" : String(charset)}
                  onChange={(event) => onChange("charset", Number(event.currentTarget.value))}
                >
                  {charset === undefined && (
                    <option value="__unset__" disabled>
                      {value.charset === null ? "null" : unset}
                    </option>
                  )}
                  {charset !== undefined && !charsets.some(([n]) => n === charset) && (
                    <option value={String(charset)}>{charset}</option>
                  )}
                  {charsets.map(([n, label]) => (
                    <option value={String(n)}>
                      {label} — {n}
                    </option>
                  ))}
                </select>
              </label>
            )}
            {pitchDescriptor && (
              <label class="property-editor-field" for={`${id}-pitch`}>
                <span>{t("ピッチとファミリ", "Pitch and family")}</span>
                <input
                  id={`${id}-pitch`}
                  type="text"
                  inputMode="numeric"
                  disabled={disabled}
                  placeholder={value.pitchAndFamily === null ? "null" : unset}
                  defaultValue={
                    typeof value.pitchAndFamily === "number" ? String(value.pitchAndFamily) : ""
                  }
                  onInput={(event) => numeric("pitchAndFamily", event.currentTarget.value)}
                />
              </label>
            )}
            {extra.map((item) => (
              <label class="property-editor-field" for={`${id}-${item.field}`}>
                <span>{item.field}</span>
                <input
                  id={`${id}-${item.field}`}
                  type="text"
                  disabled={disabled}
                  defaultValue={
                    typeof value[item.field] === "string" || typeof value[item.field] === "number"
                      ? String(value[item.field])
                      : ""
                  }
                  placeholder={unset}
                  onInput={(event) =>
                    item.valueType === "number" || item.valueType === "integer"
                      ? numeric(item.field, event.currentTarget.value)
                      : onChange(item.field, event.currentTarget.value)
                  }
                />
              </label>
            ))}
          </div>
          <p class="notice font-advanced-note">
            {t(
              "文字セットは VBE のフォント ダイアログの「文字セット」と同じ Font.Charset です。通常はフォントに合わせて自動で決まるため、変更する必要はありません。",
              "Script is Font.Charset, the same as Script in the VBE's font dialog. It normally follows the font, so there is no need to change it.",
            )}
          </p>
        </details>
      )}
    </div>
  );
}

/**
 * The size combo box of the Windows font dialog: type any size, or open the
 * list of the usual ones (Alt+Down, Down or the arrow button).
 */
function SizeCombo(props: {
  id: string;
  text: string;
  current: number | undefined;
  disabled: boolean;
  placeholder: string;
  onText: (text: string) => void;
}) {
  const [open, setOpen] = useState(false);
  const [active, setActive] = useState(-1);
  const input = useRef<HTMLInputElement>(null);
  const list = useRef<HTMLUListElement>(null);
  const listId = `${props.id}-list`;
  const show = () => {
    setActive(Math.max(0, props.current === undefined ? -1 : sizes.indexOf(props.current)));
    setOpen(true);
  };
  const choose = (size: number) => {
    props.onText(String(size));
    setOpen(false);
    input.current?.focus();
  };
  useEffect(() => {
    if (open) list.current?.children[active]?.scrollIntoView({ block: "nearest" });
  }, [open, active]);
  return (
    <div
      class="font-size-combo"
      onFocusOut={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setOpen(false);
      }}
    >
      <div class="font-size-field">
        <input
          ref={input}
          id={props.id}
          type="text"
          role="combobox"
          inputMode="decimal"
          autoComplete="off"
          aria-expanded={open}
          aria-controls={listId}
          aria-autocomplete="none"
          aria-activedescendant={open && active >= 0 ? `${listId}-${active}` : undefined}
          data-handles-enter={open ? "" : undefined}
          disabled={props.disabled}
          placeholder={props.placeholder}
          value={props.text}
          onInput={(event) => props.onText(event.currentTarget.value)}
          onKeyDown={(event) => {
            if (event.isComposing) return;
            if (event.key === "ArrowDown" || event.key === "ArrowUp") {
              event.preventDefault();
              event.stopPropagation();
              if (!open) return show();
              if (event.altKey) return setOpen(false);
              setActive((index) =>
                Math.max(
                  0,
                  Math.min(sizes.length - 1, index + (event.key === "ArrowDown" ? 1 : -1)),
                ),
              );
            } else if (open && (event.key === "Enter" || event.key === "Escape")) {
              event.preventDefault();
              event.stopPropagation();
              if (event.key === "Enter" && active >= 0) choose(sizes[active]);
              else setOpen(false);
            }
          }}
        />
        <span class="font-size-unit">pt</span>
        <button
          type="button"
          class="font-size-toggle"
          tabIndex={-1}
          aria-label={t("サイズの一覧", "Sizes")}
          aria-expanded={open}
          aria-controls={listId}
          disabled={props.disabled}
          onMouseDown={(event) => event.preventDefault()}
          onClick={() => {
            if (open) setOpen(false);
            else show();
            input.current?.focus();
          }}
        >
          <Icon name="chevron-down" />
        </button>
      </div>
      {open && (
        <ul
          ref={list}
          id={listId}
          class="font-size-list"
          role="listbox"
          aria-label={t("サイズ", "Size")}
          onMouseDown={(event) => event.preventDefault()}
        >
          {sizes.map((size, index) => (
            <li
              id={`${listId}-${index}`}
              role="option"
              class={index === active ? "active" : undefined}
              aria-selected={props.current === size}
              onMouseEnter={() => setActive(index)}
              onClick={() => choose(size)}
            >
              {size}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
