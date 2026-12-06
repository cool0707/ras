//! What each plain property (`scalars.rs`) is: its description and the names of its values,
//! for the Designer's Property Grid and the JSON schema of `.form.json`.

use super::Text;

/// The text of a plain property.
pub(super) struct ScalarText {
    pub name: &'static str,
    /// The control types it is for; empty for every type that has the property.
    pub types: &'static [&'static str],
    pub description: Text,
    /// Names of its values, in the order of `Kind::Enum` (the VBA constants without their prefix).
    pub labels: &'static [&'static str],
}

const fn t(
    name: &'static str,
    types: &'static [&'static str],
    ja: &'static str,
    en: &'static str,
    labels: &'static [&'static str],
) -> ScalarText {
    ScalarText {
        name,
        types,
        description: (ja, en),
        labels,
    }
}

const FORM: &[&str] = &["UserForm"];
const SCROLL_BARS: &[&str] = &["None", "Horizontal", "Vertical", "Both"];
const EFFECTS: &[&str] = &["Flat", "Raised", "Sunken", "Etched", "Bump"];
const CYCLES: &[&str] = &["AllForms", "CurrentForm"];
const POINTERS: &[&str] = &[
    "Default",
    "Arrow",
    "Cross",
    "IBeam",
    "SizeNESW",
    "SizeNS",
    "SizeNWSE",
    "SizeWE",
    "UpArrow",
    "HourGlass",
    "NoDrop",
    "AppStarting",
    "Help",
    "SizeAll",
    "Custom",
];

/// The first entry of a name whose types take in the control type is its text.
static SCALAR_TEXTS: &[ScalarText] = &[
    t("locked", &[], "ユーザーが値を変えられない", "The value cannot be changed by the user.", &[]),
    t("backStyle", &[], "背景。0: Transparent、1: Opaque", "Background: Transparent or Opaque.", &["Transparent", "Opaque"]),
    t("integralHeight", &[], "行の途中で切れないように高さを合わせる", "Shows only complete lines.", &[]),
    t("matchRequired", &[], "文字列が一覧の項目と一致しなければならない", "The text has to match an item.", &[]),
    t("alignment", &[], "キャプションの位置。0: Left、1: Right", "Caption at the Left or the Right of the box.", &["Left", "Right"]),
    t(
        "imeMode",
        &[],
        "IME モード。0: NoControl、1: On、2: Off、3: Disable、4: Hiragana、5: Katakana、6: KatakanaHalf、7: AlphaFull、8: Alpha、9: HangulFull、10: Hangul",
        "IME mode.",
        &["NoControl", "On", "Off", "Disable", "Hiragana", "Katakana", "KatakanaHalf", "AlphaFull", "Alpha", "HangulFull", "Hangul"],
    ),
    t("dragBehavior", &[], "文字列のドラッグ アンド ドロップ。0: Disabled、1: Enabled", "Drag and drop of text.", &["Disabled", "Enabled"]),
    t("enterKeyBehavior", &[], "Enter キーが改行になる", "Enter adds a new line.", &[]),
    t(
        "enterFieldBehavior",
        &[],
        "入ったときの選択。0: SelectAll（すべて選ぶ）、1: RecallSelection（前の選択を保つ）",
        "On entering: select all, or keep the last selection.",
        &["SelectAll", "RecallSelection"],
    ),
    t("tabKeyBehavior", &[], "Tab キーがタブ文字になる", "Tab inserts a tab character.", &[]),
    t("wordWrap", &[], "長い行を折り返す", "Long lines wrap.", &[]),
    t("selectionMargin", &[], "行を選ぶための余白", "A margin to select whole lines.", &[]),
    t("autoWordSelect", &[], "単語単位で選択を広げる", "Selection extends by whole words.", &[]),
    t("autoSize", &[], "内容に合わせて大きさを変える", "The size follows the contents.", &[]),
    t("hideSelection", &[], "フォーカスが無いとき選択を隠す", "The selection is hidden without the focus.", &[]),
    t("autoTab", &[], "MaxLength 文字で次のコントロールへ移る", "The focus moves on at MaxLength characters.", &[]),
    t("multiLine", &[], "複数行にする", "Several lines of text.", &[]),
    t("maxLength", &[], "最大文字数（0 は制限なし）", "Most characters; 0 for no limit.", &[]),
    t("scrollBars", FORM, "フォームのスクロール バー。0: None、1: Horizontal、2: Vertical、3: Both", "Scroll bars of the form.", SCROLL_BARS),
    t("scrollBars", &[], "スクロール バー。0: None、1: Horizontal、2: Vertical、3: Both", "Scroll bars.", SCROLL_BARS),
    t("passwordChar", &[], "入力した文字の代わりに表示する 1 文字（空なら文字をそのまま表示）", "Character shown for each character typed; empty for the text.", &[]),
    t(
        "style",
        &["ComboBox"],
        "0: DropDownCombo（文字を入力できる）、2: DropDownList（項目から選ぶ）",
        "DropDownCombo (text can be typed) or DropDownList (an item has to be chosen).",
        &["DropDownCombo", "DropDownList"],
    ),
    t("style", &[], "タブの見た目。0: Tabs、1: Buttons、2: None", "Tabs, Buttons or None.", &["Tabs", "Buttons", "None"]),
    t("listStyle", &[], "一覧の見た目。0: Plain、1: Option（項目の前に選択の枠）", "List style: Plain, Option (a box beside each item).", &["Plain", "Option"]),
    t("matchEntry", &[], "入力で項目を選ぶ方法。0: FirstLetter、1: Complete、2: None", "Typing selects an item: FirstLetter, Complete, None.", &["FirstLetter", "Complete", "None"]),
    t("showDropButtonWhen", &[], "ドロップ ボタンを出すとき。0: Never、1: Focus、2: Always", "When the drop button shows.", &["Never", "Focus", "Always"]),
    t("dropButtonStyle", &[], "ドロップ ボタンの記号。0: Plain、1: Arrow、2: Ellipsis、3: Reduce", "Symbol on the drop button.", &["Plain", "Arrow", "Ellipsis", "Reduce"]),
    t("listRows", &[], "ドロップダウンに表示する行数", "Rows shown in the drop-down list.", &[]),
    t("listWidth", &[], "ドロップダウンの幅（ポイント。0 はコントロールの幅）", "Width of the drop-down list in points; 0 for the control's width.", &[]),
    t("multiSelect", &[], "選択方法。0: Single、1: Multi、2: Extended", "Selection: Single, Multi, Extended.", &["Single", "Multi", "Extended"]),
    t("columnCount", &[], "表示する列の数（-1 は項目のすべての列）", "Columns shown; -1 for all the columns of the items.", &[]),
    t(
        "columnWidths",
        &[],
        "各列の幅を ; で区切ったもの（\"72 pt;;1 in\"）。空の欄は自動",
        "Width of each column, separated by ; (\"72 pt;;1 in\"); an empty entry is worked out.",
        &[],
    ),
    t("boundColumn", &[], "Value にする列（1 から数える）。0 は行の番号", "Column that gives Value (1 for the first); 0 for the row number.", &[]),
    t(
        "textColumn",
        &[],
        "Text にする列（1 から数える）。-1 は幅が 0 でない最初の列、0 は行の番号",
        "Column that gives Text (1 for the first); -1 for the first that is wider than 0, 0 for the row number.",
        &[],
    ),
    t("columnHeads", &[], "項目の上に列見出しの行を表示する", "A row of column headings above the items.", &[]),
    t("tripleState", &[], "クリックで Null（どちらでもない状態）にもなる（OptionButton では効かない）", "A click also gives Null (not for an OptionButton).", &[]),
    t("groupName", &[], "同じグループの OptionButton は一つだけ選べる", "Option buttons of the same group exclude each other.", &[]),
    t("specialEffect", &["CheckBox", "OptionButton"], "枠の立体感。0: Flat、2: Sunken", "3D look of the box.", &["Flat", "Sunken"]),
    t("specialEffect", &[], "縁の立体感。0: Flat、1: Raised、2: Sunken、3: Etched、6: Bump", "3D look of the edge.", EFFECTS),
    t("borderColor", &[], "BorderStyle が 1（Single）のときの枠の色", "Color of a Single border.", &[]),
    t(
        "cycle",
        FORM,
        "Frame / Page の最後のコントロールからの Tab の移り先。0: AllForms（次へ）、2: CurrentForm（最初に戻る）",
        "Tab from the last control of a Frame or Page: to the next, or back to its first.",
        CYCLES,
    ),
    t(
        "cycle",
        &[],
        "最後のコントロールからの Tab の移り先。0: AllForms（フォームの次のコントロールへ）、2: CurrentForm（このフレームの最初に戻る）",
        "Tab from the last control: to the next form's controls, or back to this frame's first.",
        CYCLES,
    ),
    t("mousePointer", FORM, "フォームの上のマウス ポインター", "Mouse pointer over the form.", POINTERS),
    t("mousePointer", &[], "コントロールの上のマウス ポインター", "Mouse pointer over the control.", POINTERS),
    t("default", &[], "Enter キーでこのボタンを押す", "Enter clicks this button.", &[]),
    t("cancel", &[], "Esc キーでこのボタンを押す", "Esc clicks this button.", &[]),
    t("takeFocusOnClick", &[], "クリックでフォーカスをボタンに移す", "Clicking moves the focus to the button.", &[]),
    t("tabStop", &[], "Tab キーでフォーカスを移せる", "Tab moves the focus to the control.", &[]),
    t(
        "picturePosition",
        &[],
        "キャプションに対する画像の位置（省略時 7: AboveCenter）",
        "Where the picture is beside the caption (omitted: AboveCenter).",
        &[
            "LeftTop",
            "LeftCenter",
            "LeftBottom",
            "RightTop",
            "RightCenter",
            "RightBottom",
            "AboveLeft",
            "AboveCenter",
            "AboveRight",
            "BelowLeft",
            "BelowCenter",
            "BelowRight",
            "Center",
        ],
    ),
    t("pictureTiling", FORM, "背景の画像をフォーム全体に並べて敷き詰める", "The background picture is repeated over the whole form.", &[]),
    t("pictureTiling", &[], "背景の画像を全体に並べて敷き詰める", "The background picture is repeated over the whole area.", &[]),
    t(
        "controlSource",
        &[],
        "値を連動させるセル（\"Sheet1!B2\"）。フォームの読み込み時にセルの値を表示し、変更をセルに書き込む",
        "Cell the value is read from when the form loads and written to when it changes (\"Sheet1!B2\").",
        &[],
    ),
    t(
        "rowSource",
        &[],
        "項目を読み込むセル範囲（\"Sheet1!A2:B10\"）。list と同時には書けない",
        "Cells the items come from (\"Sheet1!A2:B10\"); list cannot be written as well.",
        &[],
    ),
    t("min", &[], "最小値", "Least value.", &[]),
    t(
        "max",
        &[],
        "最大値（省略時は SpinButton 100、ScrollBar 32767）",
        "Greatest value (100 for a SpinButton, 32767 for a ScrollBar when omitted).",
        &[],
    ),
    t("smallChange", &[], "矢印をクリックしたときの変化量", "Change of a click on an arrow.", &[]),
    t("largeChange", &[], "つまみの外をクリックしたときの変化量", "Change of a click on the track.", &[]),
    t("orientation", &[], "向き。-1: Auto（形に合わせる）、0: Vertical、1: Horizontal", "Auto (by the shape), Vertical or Horizontal.", &["Auto", "Vertical", "Horizontal"]),
    t("proportionalThumb", &[], "つまみの大きさを表示範囲に合わせる", "The thumb's size shows the visible part.", &[]),
    t("delay", &[], "押し続けたときの変化の間隔（ミリ秒）", "Milliseconds between repeated changes while held.", &[]),
    t("tabOrientation", &[], "タブの位置。0: Top、1: Bottom、2: Left、3: Right", "Side of the tabs.", &["Top", "Bottom", "Left", "Right"]),
    t("multiRow", &[], "タブを複数行にする", "Tabs in several rows.", &[]),
    t("tabFixedWidth", &[], "タブの幅（ポイント。0 は各タブに合わせる）", "Width of every tab in points; 0 for each tab's own.", &[]),
    t("tabFixedHeight", &[], "タブの高さ（ポイント。0 はフォントに合わせる）", "Height of the tabs in points; 0 for the font's.", &[]),
    t(
        "startUpPosition",
        &[],
        "フォームを最初に表示する位置。0: Manual、1: CenterOwner、2: CenterScreen、3: WindowsDefault",
        "Where the form first shows: Manual, CenterOwner, CenterScreen, WindowsDefault.",
        &["Manual", "CenterOwner", "CenterScreen", "WindowsDefault"],
    ),
    t("showModal", &[], "Show がフォームを閉じるまで戻らない（省略時 true）", "Show waits until the form is closed (omitted: True).", &[]),
    t("tag", &[], "フォームに付ける任意の文字列（130 文字まで）", "Opaque metadata associated with the form (130 characters at most).", &[]),
    t("helpContextId", &[], "フォームのヘルプのトピック", "Help topic of the form.", &[]),
    t("rightToLeft", &[], "右から左に読む", "Right-to-left reading order.", &[]),
    t("whatsThisButton", &[], "タイトル バーに［?］ボタンを表示する", "A What's This button in the title bar.", &[]),
    t("whatsThisHelp", &[], "［?］によるヘルプを使う", "Help through What's This.", &[]),
    t("enabled", &[], "フォームを操作できる", "The form responds to the user.", &[]),
    t("zoom", &[], "コントロールを表示する倍率（%）", "Percentage the controls are shown at.", &[]),
    t("drawBuffer", &[], "描画用のバッファーの大きさ（ピクセル。新しいフォームは 32000）", "Pixels of the off-screen buffer (32000 for a new form).", &[]),
    t(
        "keepScrollBarsVisible",
        &[],
        "スクロールが要らなくても表示するスクロール バー（省略時 3: Both）",
        "Scroll bars shown even when there is nothing to scroll (omitted: Both).",
        SCROLL_BARS,
    ),
    t("scrollWidth", &[], "スクロール領域の幅（ポイント。0 はフォームの幅）", "Width of the scroll area in points; 0 for the form's.", &[]),
    t("scrollHeight", &[], "スクロール領域の高さ（ポイント。0 はフォームの高さ）", "Height of the scroll area in points; 0 for the form's.", &[]),
    t("scrollLeft", &[], "横方向のスクロール位置（ポイント）", "How far the form is scrolled to the right, in points.", &[]),
    t("scrollTop", &[], "縦方向のスクロール位置（ポイント）", "How far the form is scrolled down, in points.", &[]),
    t(
        "pictureAlignment",
        &[],
        "背景の画像の位置。0: TopLeft、1: TopRight、2: Center、3: BottomLeft、4: BottomRight",
        "Where the background picture is: TopLeft, TopRight, Center, BottomLeft, BottomRight.",
        &["TopLeft", "TopRight", "Center", "BottomLeft", "BottomRight"],
    ),
    t(
        "pictureSizeMode",
        &[],
        "背景の画像の大きさ。0: Clip、1: Stretch、3: Zoom",
        "How the background picture fits: Clip, Stretch, Zoom.",
        &["Clip", "Stretch", "Zoom"],
    ),
];

/// The text of the plain property `name` of `type_name` (`UserForm` for the form).
pub(super) fn scalar_text(type_name: &str, name: &str) -> Option<&'static ScalarText> {
    SCALAR_TEXTS
        .iter()
        .find(|s| s.name == name && (s.types.is_empty() || s.types.contains(&type_name)))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::scalars::{Kind, Scalar, FORM_SCALARS, SCALARS};

    fn all() -> impl Iterator<Item = &'static Scalar> {
        SCALARS.iter().chain(FORM_SCALARS)
    }

    #[test]
    fn every_plain_property_is_described_with_a_name_for_each_value() {
        for scalar in all() {
            for type_name in scalar.types {
                let text = scalar_text(type_name, scalar.name)
                    .unwrap_or_else(|| panic!("{type_name}.{} has no text", scalar.name));
                let values = match scalar.kind {
                    Kind::Enum(values) => values.len(),
                    _ => 0,
                };
                assert_eq!(
                    text.labels.len(),
                    values,
                    "the names of the values of {type_name}.{}",
                    scalar.name
                );
            }
        }
        for text in SCALAR_TEXTS {
            assert!(
                all().any(|s| s.name == text.name
                    && (text.types.is_empty() || text.types.iter().all(|t| s.types.contains(t)))),
                "{} is not a plain property",
                text.name
            );
        }
    }
}
