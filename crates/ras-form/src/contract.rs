//! The FormSpec property contract: which fields exist where, their value
//! types and support levels, and what the Designer and the JSON schema say of
//! them (descriptions, editors, the names of values, ranges). [`contract_json`]
//! gives it to the Designer (`editors/vscode/src/userForm/contract.json`).
//!
//! Port of xlflow's `internal/vba/userforms/spec/contract.go` and the editor
//! additions of `appearance.go` (Copyright (c) 2026 harumiWeb, MIT License;
//! see `NOTICE.md`).

/// JSON value type of a property.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[allow(missing_docs)]
pub enum ValueType {
    String,
    Number,
    Integer,
    Boolean,
    Any,
    StringArray,
    /// List items: strings, or arrays of strings (the columns of an item).
    ListItems,
    Object,
    ObjectArray,
}

impl ValueType {
    /// The name in `contract.json`.
    pub fn name(self) -> &'static str {
        match self {
            ValueType::String => "string",
            ValueType::Number => "number",
            ValueType::Integer => "integer",
            ValueType::Boolean => "boolean",
            ValueType::Any => "any",
            ValueType::StringArray => "stringArray",
            ValueType::ListItems => "listItems",
            ValueType::Object => "object",
            ValueType::ObjectArray => "objectArray",
        }
    }

    /// Name used in messages.
    pub fn label(self) -> &'static str {
        match self {
            ValueType::String => ras_i18n::tr!("文字列", "a string"),
            ValueType::Number => ras_i18n::tr!("数値", "a number"),
            ValueType::Integer => ras_i18n::tr!("整数", "an integer"),
            ValueType::Boolean => ras_i18n::tr!("真偽値", "a boolean"),
            ValueType::Any => ras_i18n::tr!("任意の値", "any value"),
            ValueType::StringArray => ras_i18n::tr!("文字列の配列", "an array of strings"),
            ValueType::ListItems => ras_i18n::tr!(
                "文字列か、文字列の配列（各列）の配列",
                "a string, or an array of arrays of strings (one per column)"
            ),
            ValueType::Object => ras_i18n::tr!("オブジェクト", "an object"),
            ValueType::ObjectArray => ras_i18n::tr!("オブジェクトの配列", "an array of objects"),
        }
    }
}

/// How well a property is supported by generation.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[allow(missing_docs)]
pub enum Support {
    Supported,
    BestEffort,
    ObservedOnly,
    SnapshotOnly,
    CustomUnchecked,
}

impl Support {
    /// The xlflow spelling (`observed-only`, ...).
    pub fn label(self) -> &'static str {
        match self {
            Support::Supported => "supported",
            Support::BestEffort => "best-effort",
            Support::ObservedOnly => "observed-only",
            Support::SnapshotOnly => "snapshot-only",
            Support::CustomUnchecked => "custom/unchecked",
        }
    }
}

/// A text in Japanese and in English.
pub type Text = (&'static str, &'static str);

/// The editor the Designer's Property Grid gives a property (a plain field when none).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[allow(missing_docs)]
pub enum Editor {
    Font,
    Color,
    Enum,
    Picture,
    List,
    Toggle,
    Anchor,
}

impl Editor {
    /// The name the Designer knows it by.
    pub fn label(self) -> &'static str {
        match self {
            Editor::Font => "font",
            Editor::Color => "color",
            Editor::Enum => "enum",
            Editor::Picture => "picture",
            Editor::List => "list",
            Editor::Toggle => "toggle",
            Editor::Anchor => "anchor",
        }
    }
}

/// The numbers a property takes.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Range {
    /// The least.
    pub minimum: f64,
    /// The greatest.
    pub maximum: f64,
    /// `minimum` itself is not taken.
    pub exclusive_minimum: bool,
}

impl Range {
    /// Whether `value` is in the range.
    pub fn contains(&self, value: f64) -> bool {
        (if self.exclusive_minimum {
            value > self.minimum
        } else {
            value >= self.minimum
        }) && value <= self.maximum
    }
}

/// Contract of one property.
#[derive(Clone, Debug)]
pub struct Prop {
    /// Expected JSON type.
    pub value_type: ValueType,
    /// Must be present.
    pub required: bool,
    /// Support level.
    pub support: Support,
    /// Allowed values (compared with the JSON text of the value); empty = any.
    pub allowed: &'static [&'static str],
    /// Nested properties of an object value (font, color, picture).
    pub children: Option<Vec<(&'static str, Prop)>>,
    /// What it is.
    pub description: Text,
    /// Written by hand; false for what a pull records and the file's own bookkeeping.
    pub authoring: bool,
    /// The editor of the Property Grid.
    pub editor: Option<Editor>,
    /// Names of the values (of `allowed`, or else of `choices`), in order: the VBA
    /// constants without their prefix.
    pub labels: &'static [&'static str],
    /// The integers a plain property takes (`scalars.rs` checks them).
    pub choices: &'static [i64],
    /// The numbers it takes.
    pub range: Option<Range>,
    /// The value generation writes when the property is left out (a new control's).
    pub default: Option<serde_json::Value>,
}

const fn p(value_type: ValueType, required: bool, support: Support) -> Prop {
    Prop {
        value_type,
        required,
        support,
        allowed: &[],
        children: None,
        description: ("", ""),
        authoring: true,
        editor: None,
        labels: &[],
        choices: &[],
        range: None,
        default: None,
    }
}

impl Prop {
    /// A field of the file's own bookkeeping (a warning's), checked for its type only.
    pub(crate) fn field(value_type: ValueType) -> Prop {
        p(value_type, false, Supported).internal()
    }

    /// A property of a custom control, not checked.
    pub(crate) fn unchecked(value_type: ValueType) -> Prop {
        p(value_type, false, CustomUnchecked).internal()
    }

    fn says(mut self, ja: &'static str, en: &'static str) -> Prop {
        self.description = (ja, en);
        self
    }

    fn internal(mut self) -> Prop {
        self.authoring = false;
        self
    }

    fn only(mut self, values: &'static [&'static str]) -> Prop {
        self.allowed = values;
        self
    }

    fn edited(mut self, editor: Editor) -> Prop {
        self.editor = Some(editor);
        self
    }

    fn named(mut self, labels: &'static [&'static str]) -> Prop {
        self.labels = labels;
        self
    }

    fn range(mut self, minimum: f64, maximum: f64) -> Prop {
        self.range = Some(Range {
            minimum,
            maximum,
            exclusive_minimum: false,
        });
        self
    }

    fn above(mut self, minimum: f64, maximum: f64) -> Prop {
        self.range = Some(Range {
            minimum,
            maximum,
            exclusive_minimum: true,
        });
        self
    }
}

use Support::{CustomUnchecked, SnapshotOnly, Supported};
use ValueType as T;

mod json;
mod schema;
mod text;

pub use json::contract_json;
pub use schema::form_schema;

/// A property list keyed by name.
pub type Props = Vec<(&'static str, Prop)>;

/// Looks a property up, ignoring case.
pub fn lookup<'a>(props: &'a Props, name: &str) -> Option<&'a Prop> {
    props
        .iter()
        .find(|(k, _)| *k == name)
        .or_else(|| {
            props
                .iter()
                .find(|(k, _)| k.eq_ignore_ascii_case(name.trim()))
        })
        .map(|(_, v)| v)
}

/// A property written by hand.
fn a(value_type: ValueType, ja: &'static str, en: &'static str) -> Prop {
    p(value_type, false, Supported).says(ja, en)
}

fn font() -> Prop {
    let style = |ja| a(T::Boolean, ja, "Font style.");
    a(
        T::Object,
        "フォント（指定しない項目は既存の値を保持）",
        "Partial MSForms font; size is in points and charset is numeric.",
    )
    .edited(Editor::Font)
    .with_children(vec![
        ("name", a(T::String, "フォント名", "Font family name.")),
        (
            "size",
            a(
                T::Number,
                "フォントの大きさ（ポイント。0 より大きい）",
                "Font size in points, greater than zero.",
            )
            .above(0.0, 3276.75),
        ),
        ("bold", style("太字")),
        ("italic", style("斜体")),
        ("underline", style("下線")),
        ("strikeThrough", style("取り消し線")),
        (
            "charset",
            a(
                T::Integer,
                "Windows の文字セットの番号（一覧にない値も使える）",
                "Windows charset number; unlisted values remain valid.",
            )
            .range(0.0, 255.0),
        ),
        // Kept as pulled (the VBA editor stores 2, variable pitch); not offered by the font editor.
        (
            "pitchAndFamily",
            a(
                T::Integer,
                "フォントの lfPitchAndFamily（VBE が作ったコントロールでは 2）。取り込んだ値を保つためのもので、省略時は書き込まない",
                "lfPitchAndFamily of the font, as the VBA editor stored it.",
            )
            .range(0.0, 255.0)
            .internal(),
        ),
    ])
}

impl Prop {
    fn with_children(mut self, children: Props) -> Prop {
        self.children = Some(children);
        self
    }
}

/// A color, `ja` / `en` saying what it is the color of (the plain description when empty).
fn color_of(ja: &'static str, en: &'static str) -> Prop {
    let (ja, en) = if en.is_empty() {
        (
            "色（RGB、システム カラー、OLE の値）",
            "RGB, system or raw OLE color.",
        )
    } else {
        (ja, en)
    };
    a(T::Object, ja, en)
        .edited(Editor::Color)
        .with_children(vec![
            (
                "kind",
                p(T::String, true, Supported)
                    .says("色の表し方", "Color representation.")
                    .only(&["rgb", "system", "ole"]),
            ),
            (
                "value",
                p(T::String, true, Supported).says(
                    "#RRGGBB、システム カラー名（buttonFace など）、または 0xXXXXXXXX",
                    "#RRGGBB, system color name, or 0xXXXXXXXX.",
                ),
            ),
        ])
}

fn color() -> Prop {
    color_of("", "")
}

fn border_style() -> Prop {
    a(
        T::Integer,
        "枠線。0: None、1: Single",
        "MSForms border style.",
    )
    .only(&["0", "1"])
    .edited(Editor::Enum)
    .named(&["None", "Single"])
}

fn text_align() -> Prop {
    a(
        T::Integer,
        "文字の配置。1: Left、2: Center、3: Right",
        "Text alignment: 1 Left, 2 Center, 3 Right.",
    )
    .only(&["1", "2", "3"])
    .edited(Editor::Enum)
    .named(&["Left", "Center", "Right"])
}

/// Fields of the document root.
pub fn document_properties() -> Props {
    let root =
        |value_type, required, ja, en| p(value_type, required, Supported).says(ja, en).internal();
    vec![
        (
            "schemaVersion",
            root(
                T::Integer,
                true,
                "FormSpec のスキーマのバージョン",
                "UserForm spec schema version.",
            )
            .only(&["1"]),
        ),
        (
            "kind",
            root(
                T::String,
                true,
                "文書の種類",
                "Document kind discriminator.",
            )
            .only(&["ras.userform"]),
        ),
        (
            "basis",
            root(
                T::String,
                true,
                "仕様の基準",
                "Inspection/build basis for the spec.",
            )
            .only(&["designer"]),
        ),
        (
            "coordinateSystem",
            root(
                T::String,
                false,
                "位置と大きさの座標の基準",
                "Coordinate basis used by geometry fields.",
            )
            .only(&["points", "parent-relative"]),
        ),
        (
            "form",
            root(
                T::Object,
                true,
                "フォーム自体の設定",
                "Top-level UserForm authoring and observed metadata.",
            ),
        ),
        (
            "controls",
            root(
                T::ObjectArray,
                true,
                "フラットなコントロールの一覧（入れ子は parentId で表す）",
                "Flat control list.",
            ),
        ),
        (
            "warnings",
            p(T::ObjectArray, false, SnapshotOnly)
                .says(
                    "スナップショットとともに保存された警告",
                    "Snapshot-oriented warnings persisted with the spec.",
                )
                .internal(),
        ),
    ]
}

/// A field of what a pull recorded.
fn observed(value_type: ValueType, ja: &'static str, en: &'static str) -> Prop {
    p(value_type, false, SnapshotOnly).says(ja, en).internal()
}

/// A size limit of the form (`sizing.rs`).
fn size_limit(ja: &'static str, en: &'static str) -> Prop {
    a(T::Number, ja, en)
}

/// Fields of `form`.
pub fn form_properties() -> Props {
    let mut props = vec![
        (
            "name",
            p(T::String, true, Supported).says(
                "VBA の UserForm コンポーネント名",
                "VBA UserForm component name.",
            ),
        ),
        (
            "caption",
            a(
                T::String,
                "フォームのタイトル バーの文字",
                "UserForm caption.",
            ),
        ),
        (
            "width",
            a(
                T::Number,
                "クライアント領域の幅（ポイント）",
                "Persisted UserForm client content width in points.",
            ),
        ),
        (
            "height",
            a(
                T::Number,
                "クライアント領域の高さ（ポイント）",
                "Persisted UserForm client content height in points.",
            ),
        ),
        (
            "observed",
            observed(
                T::Object,
                "Excel から取り込んだ観測値（スナップショット専用）",
                "Observed form state captured from Excel.",
            ),
        ),
        ("font", font()),
        ("foreColor", color()),
        ("backColor", color()),
        ("borderStyle", border_style()),
        // RAS: the size of the form at run time (`sizing.rs`).
        (
            "resizable",
            a(
                T::Boolean,
                "RAS 独自。ユーザーがフォームの枠をドラッグしてサイズを変えられる（省略時 false）",
                "The user can resize the form by its border (omitted: False).",
            ),
        ),
        (
            "minimumWidth",
            size_limit(
                "RAS 独自。サイズを変えられる内側の幅の最小値（ポイント）。0 は制限なし",
                "Least inside width in points the form can be resized to; 0 for no limit.",
            ),
        ),
        (
            "minimumHeight",
            size_limit(
                "RAS 独自。サイズを変えられる内側の高さの最小値（ポイント）。0 は制限なし",
                "Least inside height in points the form can be resized to; 0 for no limit.",
            ),
        ),
        (
            "maximumWidth",
            size_limit(
                "RAS 独自。サイズを変えられる内側の幅の最大値（ポイント）。0 は制限なし",
                "Greatest inside width in points the form can be resized to; 0 for no limit.",
            ),
        ),
        (
            "maximumHeight",
            size_limit(
                "RAS 独自。サイズを変えられる内側の高さの最大値（ポイント）。0 は制限なし",
                "Greatest inside height in points the form can be resized to; 0 for no limit.",
            ),
        ),
    ];
    props.push((
        "picture",
        picture_action("フォームの背景の画像", "Background picture of the form."),
    ));
    props.push(("mouseIcon", mouse_icon()));
    // The plain properties of the form (scalars.rs checks their values).
    for scalar in crate::scalars::FORM_SCALARS {
        props.retain(|(k, _)| *k != scalar.name);
        props.push((scalar.name, scalar_prop(scalar, "UserForm")));
    }
    props
}

/// The contract of a plain property of `type_name` (scalars.rs checks its value).
fn scalar_prop(scalar: &crate::scalars::Scalar, type_name: &str) -> Prop {
    use crate::scalars::Kind;
    let text = text::scalar_text(type_name, scalar.name);
    let (ja, en) = text.map_or(("", ""), |t| t.description);
    let prop = match scalar.kind {
        Kind::Bool => a(T::Boolean, ja, en),
        Kind::Enum(values) => {
            let mut prop = a(T::Integer, ja, en);
            prop.choices = values;
            prop
        }
        Kind::Int(lo, hi) => a(T::Integer, ja, en).range(lo as f64, hi as f64),
        Kind::Points(max) => a(T::Number, ja, en).range(0.0, max),
        Kind::Char | Kind::Text | Kind::Widths => a(T::String, ja, en),
        Kind::Color => color_of(ja, en),
    };
    let mut prop = prop.named(text.map_or(&[], |t| t.labels));
    prop.default = crate::scalars::fresh_value(scalar, type_name);
    prop
}

/// Fields of `form.observed`.
pub fn form_observed_properties() -> Props {
    vec![
        (
            "caption",
            observed(T::String, "取り込んだキャプション", "Observed caption."),
        ),
        (
            "width",
            observed(T::Number, "取り込んだ幅", "Observed width."),
        ),
        (
            "height",
            observed(T::Number, "取り込んだ高さ", "Observed height."),
        ),
        (
            "insideWidth",
            observed(T::Number, "取り込んだ内側の幅", "Observed insideWidth."),
        ),
        (
            "insideHeight",
            observed(T::Number, "取り込んだ内側の高さ", "Observed insideHeight."),
        ),
        (
            "clientWidth",
            observed(
                T::Number,
                "取り込んだクライアント領域の幅",
                "Observed clientWidth.",
            ),
        ),
        (
            "clientHeight",
            observed(
                T::Number,
                "取り込んだクライアント領域の高さ",
                "Observed clientHeight.",
            ),
        ),
    ]
}

/// Fields of a TabStrip tab.
pub fn tab_properties() -> Props {
    vec![
        (
            "name",
            p(T::String, true, Supported).says(
                "タブの名前（TabStrip の中で大文字小文字を区別せずに一意）",
                "TabStrip tab name; unique within the TabStrip, ignoring case.",
            ),
        ),
        (
            "caption",
            a(
                T::String,
                "タブに表示する文字",
                "Text displayed on the tab.",
            ),
        ),
        (
            "controlTipText",
            a(
                T::String,
                "タブのツールチップ",
                "Tooltip shown for the tab.",
            ),
        ),
        (
            "tag",
            a(
                T::String,
                "タブに付ける任意の文字列",
                "Opaque metadata associated with the tab.",
            ),
        ),
        (
            "accelerator",
            a(
                T::String,
                "タブのアクセス キー",
                "Keyboard accelerator for the tab.",
            ),
        ),
        (
            "enabled",
            a(T::Boolean, "タブを選べる", "Whether the tab is enabled."),
        ),
        (
            "visible",
            a(T::Boolean, "タブを表示する", "Whether the tab is visible."),
        ),
    ]
}

/// Fields of a picture action.
pub fn picture_properties() -> Props {
    vec![
        (
            "path",
            a(
                T::String,
                "画像ファイル（BMP / JPEG / PNG / GIF / WebP / TIFF / ICO、マウス アイコンは .ico / .cur）。プロジェクト ルート（ras.toml のあるフォルダー）からの相対パスを / 区切りで指定する",
                "Picture file (BMP / JPEG / PNG / GIF / WebP / TIFF / ICO; .ico / .cur for a mouse icon), relative to the project root (the folder of ras.toml), with / separators.",
            ),
        ),
        (
            "remove",
            a(T::Boolean, "画像なし（省略したときと同じ）", "No picture; the same as omitting the field.").only(&["true"]),
        ),
    ]
}

/// Fields every control has.
pub fn common_control_properties() -> Props {
    let required = |ja, en| p(T::String, true, Supported).says(ja, en);
    vec![
        ("id", required("parentId から参照される安定した ID", "Stable control identifier used by parentId references.")),
        ("name", required("VBA のコントロール名", "VBA control name.")),
        ("type", required("コントロールの種類", "Canonical control type.")),
        (
            "progId",
            a(T::String, "コントロールを作るときの COM の ProgID", "COM ProgID used when creating the control.").internal(),
        ),
        ("parentId", a(T::String, "親のコントロールの ID", "ID of the containing control.")),
        ("zIndex", a(T::Integer, "兄弟の中での重なり順", "Sibling ordering hint for Designer rebuild.")),
        ("left", a(T::Number, "親の中での左端の位置（ポイント）", "Left coordinate relative to the parent container.")),
        ("top", a(T::Number, "親の中での上端の位置（ポイント）", "Top coordinate relative to the parent container.")),
        ("width", a(T::Number, "幅（ポイント）", "Control width in Designer points.")),
        ("height", a(T::Number, "高さ（ポイント）", "Control height in Designer points.")),
        ("tabIndex", a(T::Integer, "Tab キーで移る順番", "Control tab order index.")),
        ("enabled", a(T::Boolean, "操作できる", "Whether the control is enabled.")),
        ("visible", a(T::Boolean, "表示する", "Whether the control is visible.")),
        ("tag", a(T::String, "コントロールに付ける任意の文字列", "Opaque metadata associated with the control.")),
        ("controlTipText", a(T::String, "ツールチップの文字列", "Tooltip shown for the control.")),
        // RAS: the edges the control follows when its container is resized (`anchor.rs`).
        (
            "anchor",
            a(
                T::String,
                "親の大きさが変わったときにコントロールが距離を保つ辺。top・bottom・left・right をカンマで区切って並べるか none（省略時 top,left）",
                "Edges of the container the control keeps its distance to when the container is resized: top, bottom, left, right separated by commas, or none (omitted: top,left).",
            )
            .edited(Editor::Anchor),
        ),
        (
            "observed",
            observed(T::Object, "Excel から取り込んだ観測値（スナップショット専用）", "Snapshot state captured from Excel for review."),
        ),
        (
            "controls",
            observed(
                T::ObjectArray,
                "旧形式の入れ子（parentId を使ったフラットな形式に直される）",
                "Legacy nested input accepted and normalized to flat controls.",
            ),
        ),
        (
            "properties",
            p(T::Object, false, CustomUnchecked)
                .says("検査しない任意のプロパティ", "Unchecked custom property bag.")
                .internal(),
        ),
        (
            "unsupported",
            observed(
                T::StringArray,
                "取り込みで扱えなかったプロパティ",
                "Properties observed during inspection that were not modeled.",
            ),
        ),
    ]
}

/// A built-in control type.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct ControlType {
    /// Canonical type name.
    pub name: &'static str,
    /// Default ProgID.
    pub prog_id: &'static str,
    /// Can be the parent of other controls.
    pub container: bool,
}

/// All built-in control types, in Toolbox order.
pub const CONTROL_TYPES: &[ControlType] = &[
    ControlType {
        name: "Label",
        prog_id: "Forms.Label.1",
        container: false,
    },
    ControlType {
        name: "TextBox",
        prog_id: "Forms.TextBox.1",
        container: false,
    },
    ControlType {
        name: "ComboBox",
        prog_id: "Forms.ComboBox.1",
        container: false,
    },
    ControlType {
        name: "ListBox",
        prog_id: "Forms.ListBox.1",
        container: false,
    },
    ControlType {
        name: "CommandButton",
        prog_id: "Forms.CommandButton.1",
        container: false,
    },
    ControlType {
        name: "CheckBox",
        prog_id: "Forms.CheckBox.1",
        container: false,
    },
    ControlType {
        name: "OptionButton",
        prog_id: "Forms.OptionButton.1",
        container: false,
    },
    ControlType {
        name: "ToggleButton",
        prog_id: "Forms.ToggleButton.1",
        container: false,
    },
    ControlType {
        name: "SpinButton",
        prog_id: "Forms.SpinButton.1",
        container: false,
    },
    ControlType {
        name: "ScrollBar",
        prog_id: "Forms.ScrollBar.1",
        container: false,
    },
    ControlType {
        name: "Image",
        prog_id: "Forms.Image.1",
        container: false,
    },
    ControlType {
        name: "Frame",
        prog_id: "Forms.Frame.1",
        container: true,
    },
    ControlType {
        name: "MultiPage",
        prog_id: "Forms.MultiPage.1",
        container: true,
    },
    ControlType {
        name: "Page",
        prog_id: "Forms.Page.1",
        container: true,
    },
    ControlType {
        name: "TabStrip",
        prog_id: "Forms.TabStrip.1",
        container: false,
    },
    // Composed of labels when written (`progress.rs`); not a control of MSForms.
    ControlType {
        name: "ProgressBar",
        prog_id: "RAS.ProgressBar",
        container: false,
    },
    // A text box and a button when written (`picker.rs`).
    ControlType {
        name: "FilePicker",
        prog_id: "RAS.FilePicker",
        container: false,
    },
];

/// The built-in type `name` (ignoring case and surrounding blanks).
pub fn control_type(name: &str) -> Option<&'static ControlType> {
    let name = name.trim();
    CONTROL_TYPES
        .iter()
        .find(|t| t.name.eq_ignore_ascii_case(name))
}

/// The built-in type whose ProgID is `prog_id`.
pub fn control_type_by_prog_id(prog_id: &str) -> Option<&'static ControlType> {
    let prog_id = prog_id.trim();
    if prog_id.is_empty() {
        return None;
    }
    CONTROL_TYPES
        .iter()
        .find(|t| t.prog_id.eq_ignore_ascii_case(prog_id))
}

/// Type-specific properties of a built-in control (without the common ones).
pub fn type_properties(name: &str) -> Option<Props> {
    let t = control_type(name)?;
    let s = |ja, en| a(T::String, ja, en);
    let any = |ja, en| a(T::Any, ja, en);
    let toggle = |ja, en| any(ja, en).edited(Editor::Toggle);
    let list = || {
        vec![
            ("text", s("表示する文字列", "Displayed text.")),
            ("value", any("現在の値", "Current control value.")),
            // Not part of the designer storage: filled by generated code
            // when the form loads.
            (
                "list",
                a(
                    T::ListItems,
                    "項目（文字列か、列ごとの文字列の配列）。UserForm_Initialize で生成コードが設定する",
                    "List items (a string, or an array of the strings of its columns); generated code in UserForm_Initialize fills the list.",
                )
                .edited(Editor::List),
            ),
            (
                "selectedIndex",
                a(
                    T::Integer,
                    "選択する list の項目の 0 から始まる番号（選択なしは -1）。UserForm_Initialize で生成コードが設定する",
                    "Zero-based selected item of list, or -1 for none; set by generated code in UserForm_Initialize.",
                ),
            ),
        ]
    };
    let mut props: Props = match t.name {
        "Label" => vec![("caption", s("ラベルの文字", "Text displayed by the label."))],
        "CommandButton" => vec![("caption", s("ボタンの文字", "Button caption."))],
        "Frame" => vec![("caption", s("フレームの見出し", "Frame caption."))],
        // RAS: `placeholder` is written as a label over the box (`placeholder.rs`).
        "TextBox" => vec![
            ("text", s("文字列", "TextBox text.")),
            ("value", any("値", "TextBox value.")),
            (
                "placeholder",
                s(
                    "RAS 独自。空でフォーカスが無いあいだ、ボックスの上に灰色で表示するヒント。マウスのボタンを離すとボックスにフォーカスが移る",
                    "Gray hint shown while the box is empty and has no focus; releasing a mouse button over it gives the box the focus.",
                ),
            ),
        ],
        "ComboBox" | "ListBox" => list(),
        "CheckBox" => vec![
            ("caption", s("キャプション", "CheckBox caption.")),
            ("value", toggle("チェックの状態（true、false、\"Null\"）", "CheckBox checked state: true, false or \"Null\".")),
        ],
        "OptionButton" => vec![
            ("caption", s("キャプション", "OptionButton caption.")),
            ("value", toggle("選択の状態（true、false、\"Null\"）", "OptionButton selected state: true, false or \"Null\".")),
        ],
        "ToggleButton" => vec![
            ("caption", s("キャプション", "ToggleButton caption.")),
            ("value", toggle("押された状態（true、false、\"Null\"）", "ToggleButton pressed state: true, false or \"Null\".")),
        ],
        "SpinButton" => vec![("value", a(T::Integer, "値", "SpinButton value."))],
        "ScrollBar" => vec![("value", a(T::Integer, "値", "ScrollBar value."))],
        "MultiPage" => vec![(
            "selectedIndex",
            a(
                T::Integer,
                "選択するページの 0 から始まる番号（選択なしは -1）",
                "Zero-based selected Page index, or -1 when no Page is selected.",
            ),
        )],
        "Page" => vec![
            ("caption", s("ページのタブの文字", "Text displayed on the page tab.")),
            ("controlTipText", s("ページのツールチップ", "Tooltip shown for the page.")),
            ("tag", s("ページに付ける任意の文字列", "Opaque metadata associated with the page.")),
            ("accelerator", s("ページのアクセス キー", "Keyboard accelerator for the page.")),
        ],
        "TabStrip" => vec![
            (
                "selectedIndex",
                a(
                    T::Integer,
                    "選択するタブの 0 から始まる番号（選択なしは -1）",
                    "Zero-based selected Tab index, or -1 when no Tab is selected.",
                ),
            ),
            (
                "tabs",
                a(
                    T::ObjectArray,
                    "TabStrip のタブ。空の配列はタブをすべて消す",
                    "Standalone TabStrip tabs. An explicit empty array removes all tabs.",
                ),
            ),
        ],
        // Composed of labels (`progress.rs`): its own properties only.
        "ProgressBar" => {
            return Some(vec![
                ("caption", s("左上に表示する文字", "Text at the top left.")),
                ("value", a(T::Number, "現在の値（min と max の間）", "Current value, between min and max.")),
                ("min", a(T::Number, "最小値（省略時 0）", "Least value (omitted: 0).")),
                ("max", a(T::Number, "最大値（省略時 100）", "Greatest value (omitted: 100).")),
                (
                    "showValue",
                    a(
                        T::Boolean,
                        "割合（56%）を右上に表示する（省略時 true）",
                        "The percentage shows at the top right (omitted: true).",
                    ),
                ),
                (
                    "barHeight",
                    a(T::Number, "バーの太さ（ポイント。省略時 4.5）", "Height of the bar in points (omitted: 4.5).")
                        .range(0.75, 1000.0),
                ),
                (
                    "barColor",
                    color_of(
                        "バーの色（省略時はシステム カラー highlight）",
                        "Color of the bar (omitted: the system color highlight).",
                    ),
                ),
                ("trackColor", color_of("バーの下地の色（省略時 #D7D7D7）", "Color under the bar (omitted: #D7D7D7).")),
                ("valueColor", color_of("割合の文字色（省略時 grayText）", "Color of the percentage (omitted: grayText).")),
                ("foreColor", color_of("キャプションの文字色", "Color of the caption.")),
                ("font", font()),
            ])
        }
        // Composed of a text box and a button (`picker.rs`): its own properties only.
        "FilePicker" => {
            return Some(vec![
                ("text", s("欄のパス（複数は ; で区切る）", "Path in the box (several are separated with ;).")),
                ("value", s("text が無いときの欄のパス", "Path in the box, when text is not given.")),
                (
                    "dialogType",
                    a(
                        T::Integer,
                        "ダイアログの種類（msoFileDialogType。省略時 3: FilePicker）",
                        "FileDialog type (omitted: FilePicker).",
                    )
                    .only(&["1", "2", "3", "4"])
                    .named(&["Open", "SaveAs", "FilePicker", "FolderPicker"]),
                ),
                ("title", s("ダイアログのタイトル", "Title of the dialog.")),
                ("buttonName", s("ダイアログの決定ボタンの文字", "Text of the dialog's OK button.")),
                (
                    "allowMultiSelect",
                    a(
                        T::Boolean,
                        "複数のファイルを選べる（dialogType 1・3）",
                        "Several files can be chosen (Open and FilePicker).",
                    ),
                ),
                ("initialFileName", s("欄が空のときにダイアログが開く場所", "Where the dialog opens when the box is empty.")),
                (
                    "initialView",
                    a(
                        T::Integer,
                        "ダイアログの表示形式（msoFileDialogView。0 はダイアログの既定）",
                        "InitialView of the dialog (msoFileDialogView; 0: the dialog's own).",
                    )
                    .range(0.0, 9.0),
                ),
                (
                    "filters",
                    a(
                        T::ObjectArray,
                        "ファイルの種類: [{ description, extensions }]（dialogType 1・3）",
                        "File types: [{ description, extensions }] (Open and FilePicker).",
                    ),
                ),
                (
                    "filterIndex",
                    a(
                        T::Integer,
                        "最初に選ばれているファイルの種類（filters の 1 番目が 1）",
                        "File type chosen first (1 is the first of filters).",
                    )
                    .range(1.0, 1000.0),
                ),
                ("buttonCaption", s("ボタンの文字（省略時 ...）", "Caption of the button (omitted: ...).")),
                (
                    "buttonWidth",
                    a(T::Number, "ボタンの幅（ポイント。省略時 24）", "Width of the button in points (omitted: 24).")
                        .range(0.75, 1000.0),
                ),
                (
                    "locked",
                    a(
                        T::Boolean,
                        "欄を編集できない（ボタンでは選べる）",
                        "The box cannot be edited (the button still chooses).",
                    ),
                ),
                ("foreColor", color()),
                ("backColor", color()),
                ("font", font()),
            ])
        }
        _ => vec![],
    };
    let n = t.name;
    if takes_picture(n) {
        let (ja, en) = match n {
            "Image" => (
                "Image に埋め込む画像",
                "Picture embedded into the Image control.",
            ),
            "Frame" | "Page" => ("背景の画像", "Background picture."),
            _ => (
                "キャプションの横に表示する画像",
                "Picture shown beside the caption.",
            ),
        };
        props.push(("picture", picture_action(ja, en)));
    }
    // The picture of an Image, and the background of a Frame or Page.
    if matches!(n, "Image" | "Frame" | "Page") {
        props.push((
            "pictureAlignment",
            a(
                T::Integer,
                "画像の位置。0: TopLeft、1: TopRight、2: Center、3: BottomLeft、4: BottomRight",
                "Picture alignment: TopLeft, TopRight, Center, BottomLeft, BottomRight.",
            )
            .only(&["0", "1", "2", "3", "4"])
            .edited(Editor::Enum)
            .named(&["TopLeft", "TopRight", "Center", "BottomLeft", "BottomRight"]),
        ));
        props.push((
            "pictureSizeMode",
            a(
                T::Integer,
                "画像の大きさ。0: Clip、1: Stretch、3: Zoom",
                "Picture size mode: Clip, Stretch, Zoom.",
            )
            .only(&["0", "1", "3"])
            .edited(Editor::Enum)
            .named(&["Clip", "Stretch", "Zoom"]),
        ));
    }
    if takes_mouse_icon(n) {
        props.push(("mouseIcon", mouse_icon()));
    }
    if !matches!(n, "Page" | "Image" | "SpinButton" | "ScrollBar") {
        props.push(("font", font()));
    }
    if n != "Page" {
        props.push(("backColor", color()));
    }
    if !matches!(n, "Image" | "Page") {
        props.push(("foreColor", color()));
    }
    if matches!(
        n,
        "Label" | "TextBox" | "ComboBox" | "ListBox" | "CheckBox" | "OptionButton" | "ToggleButton"
    ) {
        props.push(("textAlign", text_align()));
    }
    if matches!(
        n,
        "Frame" | "TextBox" | "ComboBox" | "ListBox" | "Label" | "Image"
    ) {
        props.push(("borderStyle", border_style()));
    }
    // The plain properties (scalars.rs check their values).
    for scalar in crate::scalars::of_type(n) {
        if props.iter().any(|(k, _)| *k == scalar.name) {
            continue;
        }
        props.push((scalar.name, scalar_prop(scalar, n)));
    }
    Some(props)
}

/// A picture action: `{ path }` or `{ remove: true }`.
fn picture_action(ja: &'static str, en: &'static str) -> Prop {
    a(T::Object, ja, en)
        .edited(Editor::Picture)
        .with_children(picture_properties())
}

/// The icon of `mousePointer` Custom.
fn mouse_icon() -> Prop {
    picture_action(
        "MousePointer が 99（Custom）のときのマウス ポインター。アイコン（.ico）かカーソル（.cur）",
        "Icon or cursor (.ico / .cur) shown with MousePointer Custom (99).",
    )
}

/// Whether a control of the type has a `picture`: an Image, a Label, the buttons and
/// toggles, and (as its background) a Frame or Page.
pub fn takes_picture(type_name: &str) -> bool {
    control_type(type_name).is_some_and(|t| {
        matches!(
            t.name,
            "Image"
                | "Label"
                | "CommandButton"
                | "CheckBox"
                | "OptionButton"
                | "ToggleButton"
                | "Frame"
                | "Page"
        )
    })
}

/// Whether a control of the type has a `mouseIcon`: those with a `mousePointer`.
pub fn takes_mouse_icon(type_name: &str) -> bool {
    control_type(type_name).is_some_and(|t| crate::scalars::find(t.name, "mousePointer").is_some())
}

/// The common properties a control type does not have.
pub fn excluded_common(name: &str) -> &'static [&'static str] {
    match control_type(name).map(|t| t.name) {
        Some("Page") => &["left", "top", "width", "height", "anchor"],
        // Labels take no focus, and lay themselves out.
        Some("ProgressBar") => &["tabIndex", "anchor"],
        _ => &[],
    }
}

/// All properties of a control type: the common ones (minus exclusions)
/// plus the type-specific ones.
pub fn control_properties(name: &str) -> Props {
    let mut props = common_control_properties();
    let Some(specific) = type_properties(name) else {
        return props;
    };
    let excluded = excluded_common(name);
    props.retain(|(k, _)| !excluded.contains(k));
    for (k, v) in specific {
        props.retain(|(existing, _)| *existing != k);
        props.push((k, v));
    }
    props
}

/// Whether `name` is a property of `type_name` (common or specific).
pub fn has_control_property(type_name: &str, name: &str) -> bool {
    lookup(&control_properties(type_name), name).is_some()
}

/// Whether a known parent type accepts a known child type. `None` when
/// neither is a built-in type.
pub fn parent_allows_child(
    parent: Option<&ControlType>,
    child: Option<&ControlType>,
) -> Option<bool> {
    let Some(parent) = parent else {
        // A Page can only be parented by a MultiPage.
        return child.filter(|c| c.name == "Page").map(|_| false);
    };
    if !parent.container {
        return Some(false);
    }
    if parent.name == "MultiPage" && child.map(|c| c.name) != Some("Page") {
        return Some(false);
    }
    if child.map(|c| c.name) == Some("Page") && parent.name != "MultiPage" {
        return Some(false);
    }
    Some(true)
}
