/* Ported from xlflow (https://github.com/harumiWeb/xlflow), MIT License,
   Copyright (c) 2026 harumiWeb. See THIRD_PARTY_NOTICES.md. */
import type { Language } from "./i18n";

/** The strings of the property editors: [Japanese, English]. */
export const propertyEditorStringPairs = {
  editorCancel: ["キャンセル", "Cancel"],
  editorOK: ["OK", "OK"],
  editorStale: [
    "ソースが変更されました。キャンセルしてエディターを開き直してください。",
    "The source has changed. Cancel and open the editor again.",
  ],
  editorApproximate: [
    "フォントの代替やシステム カラーは近似のプレビューです。",
    "Substituted fonts and system colors are an approximate preview.",
  ],
  editorFontSample: [
    "あいうえお 漢字 アイウエオ AaBbYyZz 0123456789",
    "The quick brown fox AaBbYyZz 0123456789",
  ],
  editorChoosePicture: ["画像を選択…", "Choose picture…"],
  editorRemovePicture: ["画像を削除", "Remove picture"],
  editorPicturePending: ["画像を選択しています…", "Choosing a picture…"],
  editorPictureHelp: [
    "BMP・JPEG・PNG・GIF・WebP・TIFF・ICO のファイルを選びます。24 / 32 ビットの無圧縮 BMP と JPEG はそのまま埋め込み、それ以外はフォームをブックへ書き込むときに 24 ビットの BMP に変換します。プロジェクトの外にあるファイルは forms/assets にコピーします。",
    "Choose a BMP, JPEG, PNG, GIF, WebP, TIFF or ICO file. Uncompressed 24/32-bit BMPs and JPEGs are embedded as they are; other formats are converted to a 24-bit BMP when the form is written to the workbook. Files outside the project are copied to forms/assets.",
  ],
  editorPictureConverted: [
    "この画像は、フォームをブックへ書き込むときに 24 ビットの BMP に変換します。",
    "This picture is converted to a 24-bit BMP when the form is written to the workbook.",
  ],
  editorPictureNoPreview: [
    "この形式の画像はデザイナーに表示できません。",
    "The designer cannot show pictures in this format.",
  ],
  editorPosition: ["位置とサイズ", "Position and size"],
  editorInvalid: ["プロパティに合う値を入力してください。", "Enter a value that fits the property."],
  editorUnavailable: ["このエディターは使用できません。", "This editor is not available."],
  editorPalette: ["パレット", "Palette"],
  editorSystemColors: ["システム", "System"],
} satisfies Record<string, [string, string]>;

/** One language of a table of [Japanese, English] pairs. */
export function pickStrings<K extends string>(
  pairs: Record<K, readonly [string, string]>,
  language: Language,
): Record<K, string> {
  const index = language === "ja" ? 0 : 1;
  return Object.fromEntries(
    Object.entries<readonly [string, string]>(pairs).map(([key, pair]) => [key, pair[index]]),
  ) as Record<K, string>;
}

/** The Japanese strings (the webview's until the host sends its own). */
export const propertyEditorStrings = pickStrings(propertyEditorStringPairs, "ja");
