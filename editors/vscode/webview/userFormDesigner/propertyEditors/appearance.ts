/* Ported from xlflow (https://github.com/harumiWeb/xlflow), MIT License,
   Copyright (c) 2026 harumiWeb. See THIRD_PARTY_NOTICES.md. */
import type { JSX } from "preact";
import type {
  DesignerDocument,
  PropertyGridData,
  PropertyTarget,
} from "../../../src/userForm/protocol";
import type { EditorPreview } from "./types";
import { objectValue } from "./types";
import { t } from "../language";

// Display approximations only: neither CSS resolution nor fallback fonts are
// ever written back to an authored color/font. System colors are drawn in the
// Windows 10/11 defaults (what Excel shows at run time with the default
// theme), not CSS system colors, which follow the editor's dark/light scheme.
export const systemColorTable: Record<string, { hex: string; label: string }> = {
  scrollBar: { hex: "#C8C8C8", get label() { return t("スクロール バー", "Scroll bar"); } },
  desktop: { hex: "#000000", get label() { return t("デスクトップ", "Desktop"); } },
  activeCaption: { hex: "#99B4D1", get label() { return t("アクティブ タイトル バー", "Active title bar"); } },
  inactiveCaption: { hex: "#BFCDDB", get label() { return t("非アクティブ タイトル バー", "Inactive title bar"); } },
  menu: { hex: "#F0F0F0", get label() { return t("メニュー バー", "Menu bar"); } },
  window: { hex: "#FFFFFF", get label() { return t("ウィンドウの背景", "Window background"); } },
  windowFrame: { hex: "#646464", get label() { return t("ウィンドウの枠", "Window frame"); } },
  menuText: { hex: "#000000", get label() { return t("メニューのテキスト", "Menu text"); } },
  windowText: { hex: "#000000", get label() { return t("ウィンドウのテキスト", "Window text"); } },
  captionText: { hex: "#000000", get label() { return t("アクティブ タイトル バーの文字", "Active title bar text"); } },
  activeBorder: { hex: "#B4B4B4", get label() { return t("アクティブ境界", "Active border"); } },
  inactiveBorder: { hex: "#F4F7FC", get label() { return t("非アクティブ境界", "Inactive border"); } },
  appWorkspace: { hex: "#ABABAB", get label() { return t("アプリケーション作業領域", "Application workspace"); } },
  highlight: { hex: "#0078D7", get label() { return t("強調表示", "Highlight"); } },
  highlightText: { hex: "#FFFFFF", get label() { return t("強調表示されたテキスト", "Highlighted text"); } },
  buttonFace: { hex: "#F0F0F0", get label() { return t("ボタンの表面", "Button face"); } },
  buttonShadow: { hex: "#A0A0A0", get label() { return t("ボタンの影", "Button shadow"); } },
  grayText: { hex: "#6D6D6D", get label() { return t("淡色表示のテキスト", "Grayed text"); } },
  buttonText: { hex: "#000000", get label() { return t("ボタンのテキスト", "Button text"); } },
  inactiveCaptionText: { hex: "#000000", get label() { return t("非アクティブ タイトル バーの文字", "Inactive title bar text"); } },
  buttonHighlight: { hex: "#FFFFFF", get label() { return t("ボタンの強調表示", "Button highlight"); } },
  buttonDarkShadow: { hex: "#696969", get label() { return t("ボタンの濃い影", "Button dark shadow"); } },
  buttonLight: { hex: "#E3E3E3", get label() { return t("ボタンの明るい部分", "Button light"); } },
  infoText: { hex: "#000000", get label() { return t("ヒントのテキスト", "Tooltip text"); } },
  infoBackground: { hex: "#FFFFE1", get label() { return t("ヒントの背景", "Tooltip background"); } },
  hotLight: { hex: "#0066CC", get label() { return t("ホット トラック", "Hot-track"); } },
  gradientActiveCaption: { hex: "#B9D1EA", get label() { return t("アクティブ タイトル バーのグラデーション", "Active title bar gradient"); } },
  gradientInactiveCaption: { hex: "#D7E4F2", get label() { return t("非アクティブ タイトル バーのグラデーション", "Inactive title bar gradient"); } },
  menuHighlight: { hex: "#3399FF", get label() { return t("メニューの強調表示", "Menu highlight"); } },
  menuBar: { hex: "#F0F0F0", get label() { return t("メニュー バーの背景", "Menu bar background"); } },
};
export function colorStyle(value: unknown): string | undefined {
  const color = objectValue(value);
  if (color.kind === "rgb" && typeof color.value === "string" && /^#[\da-f]{6}$/i.test(color.value))
    return color.value;
  if (color.kind === "system" && typeof color.value === "string")
    return Object.hasOwn(systemColorTable, color.value)
      ? systemColorTable[color.value].hex
      : undefined;
  if (
    color.kind === "ole" &&
    typeof color.value === "string" &&
    /^0x[\da-f]{8}$/i.test(color.value)
  ) {
    const raw = Number.parseInt(color.value.slice(2), 16);
    if (raw <= 0xffffff)
      return `#${[raw & 255, (raw >>> 8) & 255, (raw >>> 16) & 255].map((n) => n.toString(16).padStart(2, "0")).join("")}`;
    // Unknown OLE values retain their representation; there is no RGB guess.
  }
  return undefined;
}
export function fontStyle(value: unknown): JSX.CSSProperties {
  const font = objectValue(value);
  const decoration = [
    font.underline === true ? "underline" : "",
    font.strikeThrough === true ? "line-through" : "",
  ]
    .filter(Boolean)
    .join(" ");
  return {
    fontFamily:
      typeof font.name === "string" ? `${JSON.stringify(font.name)}, sans-serif` : undefined,
    fontSize:
      typeof font.size === "number" && Number.isFinite(font.size) ? `${font.size}pt` : undefined,
    fontWeight: typeof font.bold === "boolean" ? (font.bold ? "bold" : "normal") : undefined,
    fontStyle: typeof font.italic === "boolean" ? (font.italic ? "italic" : "normal") : undefined,
    textDecoration:
      decoration || (font.underline === false && font.strikeThrough === false ? "none" : undefined),
  };
}
export function appearanceStyle(value: unknown): JSX.CSSProperties {
  const appearance = objectValue(value);
  const borderColor = colorStyle(appearance.borderColor);
  return {
    ...fontStyle(appearance.font),
    // BorderColor is the color of a Single border (app.css .border-single).
    ...(borderColor ? ({ "--border-color": borderColor } as JSX.CSSProperties) : {}),
    color: colorStyle(appearance.foreColor),
    backgroundColor: colorStyle(appearance.backColor),
    textAlign:
      appearance.textAlign === 1
        ? "left"
        : appearance.textAlign === 2
          ? "center"
          : appearance.textAlign === 3
            ? "right"
            : undefined,
  };
}
/**
 * The class that draws BorderStyle. MSForms draws `fmBorderStyleSingle` as a
 * 1px line in place of the SpecialEffect edge; `fmBorderStyleNone` leaves the
 * control's own edge (a TextBox stays sunken) and only removes the line of
 * controls whose edge is that line (an Image).
 */
export function borderClass(value: unknown): string {
  const style = objectValue(value).borderStyle;
  return style === 1 ? "border-single" : style === 0 ? "border-none" : "";
}
export function previewDocument(
  document: DesignerDocument,
  preview?: EditorPreview,
): DesignerDocument {
  if (!preview) return document;
  if (preview.controlId === undefined) return { ...document, ...preview.values };
  return {
    ...document,
    controls: document.controls.map((control) =>
      control.id === preview.controlId ? { ...control, ...preview.values } : control,
    ),
  };
}

export function metadataAppearanceDocument(
  document: DesignerDocument,
  grid?: PropertyGridData,
): DesignerDocument {
  if (!grid) return document;
  const appearance = (target?: PropertyTarget) =>
    Object.fromEntries(
      (target?.descriptors ?? [])
        .filter(
          (descriptor) =>
            [
              "font",
              "foreColor",
              "backColor",
              "textAlign",
              "borderStyle",
              "pictureAlignment",
              "pictureSizeMode",
            ].includes(descriptor.field) && target?.values[descriptor.field]?.present,
        )
        .map((descriptor) => [descriptor.field, target!.values[descriptor.field].value]),
    );
  // The server supplies canonical values for legacy properties. Reuse those
  // values for display instead of decoding a second legacy schema in the UI.
  return {
    ...document,
    ...appearance(grid.form),
    controls: document.controls.map((control) => ({
      ...control,
      ...appearance(grid.controls[control.id]),
    })),
  };
}
