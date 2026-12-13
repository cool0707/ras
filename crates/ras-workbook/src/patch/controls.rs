//! Form controls (開発 > 挿入 > フォーム コントロール) and ActiveX controls (開発 > 挿入 > ActiveX
//! コントロール): their kinds as an edit names them, what a message calls them, and the cell a
//! control is linked to. The workbook's model puts, changes and deletes them.

/// The kinds of form control, by their key in the edit.
pub(super) const KINDS: [&str; 9] = [
    "button",
    "checkBox",
    "optionButton",
    "label",
    "groupBox",
    "listBox",
    "comboBox",
    "spinner",
    "scrollBar",
];

// ---------------------------------------------------------------------------- moved, deleted

/// What a kind of form control is called in a message.
pub(crate) fn kind_name(object: &str) -> &'static str {
    match object {
        "Button" => ras_i18n::tr!("ボタン", "The button"),
        "Checkbox" | "CheckBox" => ras_i18n::tr!("チェック ボックス", "The check box"),
        "Radio" => ras_i18n::tr!("オプション ボタン", "The option button"),
        "Label" => ras_i18n::tr!("ラベル", "The label"),
        "GBox" => ras_i18n::tr!("グループ ボックス", "The group box"),
        "List" => ras_i18n::tr!("リスト ボックス", "The list box"),
        "Drop" => ras_i18n::tr!("コンボ ボックス", "The combo box"),
        "Spin" => ras_i18n::tr!("スピン ボタン", "The spin button"),
        "Scroll" => ras_i18n::tr!("スクロール バー", "The scroll bar"),
        _ => ras_i18n::tr!("このコントロール", "This control"),
    }
}

/// A linked cell (`$B$2`, `Sheet2!$B$2`, `'売上 4月'!$B$2`): its sheet (`sheet` when it names
/// none) and the cell.
pub(crate) fn linked(sheet: &str, link: &str) -> Option<(String, gridcraft_core::RangeRef)> {
    let (name, cell) = match link.rsplit_once('!') {
        Some((n, c)) => {
            let n = n.trim();
            let n = n
                .strip_prefix('\'')
                .and_then(|n| n.strip_suffix('\''))
                .map_or_else(|| n.to_string(), |n| n.replace("''", "'"));
            (n, c)
        }
        None => (sheet.to_string(), link),
    };
    let range = gridcraft_core::RangeRef::parse(&cell.replace('$', ""))?;
    Some((name, gridcraft_core::RangeRef::cell(range.start)))
}

// ---------------------------------------------------------------------------- ActiveX controls

/// A kind of ActiveX control (開発 > 挿入 > ActiveX コントロール, of Microsoft Forms 2.0): its
/// key in the edit, its Microsoft Forms type (the name Excel gives a new one, followed by its
/// number), its size when it is put with a click (px), and whether it shows a caption (else
/// the text of an edit is its value).
pub(crate) struct ActiveXKind {
    pub key: &'static str,
    pub(crate) forms: &'static str,
    pub(crate) size: (f64, f64),
    pub(crate) caption: bool,
}

pub(crate) const ACTIVEX_KINDS: [ActiveXKind; 10] = [
    ActiveXKind {
        key: "commandButton",
        forms: "CommandButton",
        size: (96.0, 32.0),
        caption: true,
    },
    ActiveXKind {
        key: "comboBox",
        forms: "ComboBox",
        size: (96.0, 24.0),
        caption: false,
    },
    ActiveXKind {
        key: "checkBox",
        forms: "CheckBox",
        size: (96.0, 24.0),
        caption: true,
    },
    ActiveXKind {
        key: "listBox",
        forms: "ListBox",
        size: (96.0, 72.0),
        caption: false,
    },
    ActiveXKind {
        key: "textBox",
        forms: "TextBox",
        size: (96.0, 24.0),
        caption: false,
    },
    ActiveXKind {
        key: "scrollBar",
        forms: "ScrollBar",
        size: (17.0, 96.0),
        caption: false,
    },
    ActiveXKind {
        key: "spinButton",
        forms: "SpinButton",
        size: (17.0, 32.0),
        caption: false,
    },
    ActiveXKind {
        key: "optionButton",
        forms: "OptionButton",
        size: (96.0, 24.0),
        caption: true,
    },
    ActiveXKind {
        key: "label",
        forms: "Label",
        size: (96.0, 24.0),
        caption: true,
    },
    ActiveXKind {
        key: "toggleButton",
        forms: "ToggleButton",
        size: (96.0, 32.0),
        caption: true,
    },
];

/// Whether an ActiveX control's kind has a text an edit can give it: its caption, or the value
/// of a text box or a combo box.
pub(super) fn activex_text(key: &str) -> bool {
    ACTIVEX_KINDS
        .iter()
        .any(|k| k.key == key && (k.caption || matches!(k.forms, "TextBox" | "ComboBox")))
}

// ---------------------------------------------------------------------------- shown, macros, order
