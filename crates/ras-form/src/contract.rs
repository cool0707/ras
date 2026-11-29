//! The FormSpec property contract: which fields exist where, their value
//! types and support levels.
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
}

const fn p(value_type: ValueType, required: bool, support: Support) -> Prop {
    Prop {
        value_type,
        required,
        support,
        allowed: &[],
        children: None,
    }
}

fn allowed(mut prop: Prop, values: &'static [&'static str]) -> Prop {
    prop.allowed = values;
    prop
}

use Support::{CustomUnchecked, SnapshotOnly, Supported};
use ValueType as T;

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

fn font() -> Prop {
    let mut font = p(T::Object, false, Supported);
    font.children = Some(vec![
        ("name", p(T::String, false, Supported)),
        ("size", p(T::Number, false, Supported)),
        ("bold", p(T::Boolean, false, Supported)),
        ("italic", p(T::Boolean, false, Supported)),
        ("underline", p(T::Boolean, false, Supported)),
        ("strikeThrough", p(T::Boolean, false, Supported)),
        ("charset", p(T::Integer, false, Supported)),
        ("pitchAndFamily", p(T::Integer, false, Supported)),
    ]);
    font
}

fn color() -> Prop {
    let mut color = p(T::Object, false, Supported);
    color.children = Some(vec![
        (
            "kind",
            allowed(p(T::String, true, Supported), &["rgb", "system", "ole"]),
        ),
        ("value", p(T::String, true, Supported)),
    ]);
    color
}

fn border_style() -> Prop {
    allowed(p(T::Integer, false, Supported), &["0", "1"])
}

/// Fields of the document root.
pub fn document_properties() -> Props {
    vec![
        (
            "schemaVersion",
            allowed(p(T::Integer, true, Supported), &["1"]),
        ),
        (
            "kind",
            allowed(p(T::String, true, Supported), &["ras.userform"]),
        ),
        (
            "basis",
            allowed(p(T::String, true, Supported), &["designer"]),
        ),
        (
            "coordinateSystem",
            allowed(
                p(T::String, false, Supported),
                &["points", "parent-relative"],
            ),
        ),
        ("form", p(T::Object, true, Supported)),
        ("controls", p(T::ObjectArray, true, Supported)),
        ("warnings", p(T::ObjectArray, false, SnapshotOnly)),
    ]
}

/// Fields of `form`.
pub fn form_properties() -> Props {
    let mut props = vec![
        ("name", p(T::String, true, Supported)),
        ("caption", p(T::String, false, Supported)),
        ("width", p(T::Number, false, Supported)),
        ("height", p(T::Number, false, Supported)),
        ("observed", p(T::Object, false, SnapshotOnly)),
        ("font", font()),
        ("foreColor", color()),
        ("backColor", color()),
        ("borderStyle", border_style()),
        // RAS: the size of the form at run time (`sizing.rs`).
        ("resizable", p(T::Boolean, false, Supported)),
        ("minimumWidth", p(T::Number, false, Supported)),
        ("minimumHeight", p(T::Number, false, Supported)),
        ("maximumWidth", p(T::Number, false, Supported)),
        ("maximumHeight", p(T::Number, false, Supported)),
    ];
    props.push(("picture", picture_action()));
    props.push(("mouseIcon", picture_action()));
    // The plain properties of the form (scalars.rs checks their values).
    for scalar in crate::scalars::FORM_SCALARS {
        props.push((scalar.name, scalar_prop(scalar)));
    }
    props
}

/// The contract of a plain property (scalars.rs checks its value).
fn scalar_prop(scalar: &crate::scalars::Scalar) -> Prop {
    use crate::scalars::Kind;
    match scalar.kind {
        Kind::Bool => p(T::Boolean, false, Supported),
        Kind::Enum(_) | Kind::Int(..) => p(T::Integer, false, Supported),
        Kind::Points(_) => p(T::Number, false, Supported),
        Kind::Char | Kind::Text | Kind::Widths => p(T::String, false, Supported),
        Kind::Color => color(),
    }
}

/// Fields of `form.observed`.
pub fn form_observed_properties() -> Props {
    [
        "caption",
        "width",
        "height",
        "insideWidth",
        "insideHeight",
        "clientWidth",
        "clientHeight",
    ]
    .into_iter()
    .map(|name| {
        (
            name,
            p(
                if name == "caption" {
                    T::String
                } else {
                    T::Number
                },
                false,
                SnapshotOnly,
            ),
        )
    })
    .collect()
}

/// Fields of a TabStrip tab.
pub fn tab_properties() -> Props {
    vec![
        ("name", p(T::String, true, Supported)),
        ("caption", p(T::String, false, Supported)),
        ("controlTipText", p(T::String, false, Supported)),
        ("tag", p(T::String, false, Supported)),
        ("accelerator", p(T::String, false, Supported)),
        ("enabled", p(T::Boolean, false, Supported)),
        ("visible", p(T::Boolean, false, Supported)),
    ]
}

/// Fields of a picture action.
pub fn picture_properties() -> Props {
    vec![
        ("path", p(T::String, false, Supported)),
        (
            "remove",
            allowed(p(T::Boolean, false, Supported), &["true"]),
        ),
    ]
}

/// Fields every control has.
pub fn common_control_properties() -> Props {
    vec![
        ("id", p(T::String, true, Supported)),
        ("name", p(T::String, true, Supported)),
        ("type", p(T::String, true, Supported)),
        ("progId", p(T::String, false, Supported)),
        ("parentId", p(T::String, false, Supported)),
        ("zIndex", p(T::Integer, false, Supported)),
        ("left", p(T::Number, false, Supported)),
        ("top", p(T::Number, false, Supported)),
        ("width", p(T::Number, false, Supported)),
        ("height", p(T::Number, false, Supported)),
        ("tabIndex", p(T::Integer, false, Supported)),
        ("enabled", p(T::Boolean, false, Supported)),
        ("visible", p(T::Boolean, false, Supported)),
        ("tag", p(T::String, false, Supported)),
        ("controlTipText", p(T::String, false, Supported)),
        // RAS: the edges the control follows when its container is resized (`anchor.rs`).
        ("anchor", p(T::String, false, Supported)),
        ("observed", p(T::Object, false, SnapshotOnly)),
        ("controls", p(T::ObjectArray, false, SnapshotOnly)),
        ("properties", p(T::Object, false, CustomUnchecked)),
        ("unsupported", p(T::StringArray, false, SnapshotOnly)),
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
    let s = || p(T::String, false, Supported);
    let any = || p(T::Any, false, Supported);
    let mut props: Props = match t.name {
        "Label" | "CommandButton" | "Frame" => vec![("caption", s())],
        // RAS: `placeholder` is written as a label over the box (`placeholder.rs`).
        "TextBox" => vec![("text", s()), ("value", any()), ("placeholder", s())],
        "ComboBox" | "ListBox" => vec![
            ("text", s()),
            ("value", any()),
            // Not part of the designer storage: filled by generated code
            // when the form loads.
            ("list", p(T::ListItems, false, Supported)),
            ("selectedIndex", p(T::Integer, false, Supported)),
        ],
        "CheckBox" | "OptionButton" | "ToggleButton" => vec![("caption", s()), ("value", any())],
        "SpinButton" | "ScrollBar" => vec![("value", p(T::Integer, false, Supported))],
        "Image" => vec![("picture", picture_action())],
        "MultiPage" => vec![("selectedIndex", p(T::Integer, false, Supported))],
        "Page" => vec![
            ("caption", s()),
            ("controlTipText", s()),
            ("tag", s()),
            ("accelerator", s()),
        ],
        "TabStrip" => vec![
            ("selectedIndex", p(T::Integer, false, Supported)),
            ("tabs", p(T::ObjectArray, false, Supported)),
        ],
        // Composed of labels (`progress.rs`): its own properties only.
        "ProgressBar" => {
            return Some(vec![
                ("caption", s()),
                ("value", p(T::Number, false, Supported)),
                ("min", p(T::Number, false, Supported)),
                ("max", p(T::Number, false, Supported)),
                ("showValue", p(T::Boolean, false, Supported)),
                ("barHeight", p(T::Number, false, Supported)),
                ("barColor", color()),
                ("trackColor", color()),
                ("valueColor", color()),
                ("foreColor", color()),
                ("font", font()),
            ])
        }
        // Composed of a text box and a button (`picker.rs`): its own properties only.
        "FilePicker" => {
            return Some(vec![
                ("text", s()),
                ("value", s()),
                (
                    "dialogType",
                    allowed(p(T::Integer, false, Supported), &["1", "2", "3", "4"]),
                ),
                ("title", s()),
                ("buttonName", s()),
                ("allowMultiSelect", p(T::Boolean, false, Supported)),
                ("initialFileName", s()),
                ("initialView", p(T::Integer, false, Supported)),
                ("filters", p(T::ObjectArray, false, Supported)),
                ("filterIndex", p(T::Integer, false, Supported)),
                ("buttonCaption", s()),
                ("buttonWidth", p(T::Number, false, Supported)),
                ("locked", p(T::Boolean, false, Supported)),
                ("foreColor", color()),
                ("backColor", color()),
                ("font", font()),
            ])
        }
        _ => vec![],
    };
    let n = t.name;
    if takes_picture(n) {
        props.push(("picture", picture_action()));
    }
    // The picture of an Image, and the background of a Frame or Page.
    if matches!(n, "Image" | "Frame" | "Page") {
        props.push((
            "pictureAlignment",
            allowed(p(T::Integer, false, Supported), &["0", "1", "2", "3", "4"]),
        ));
        props.push((
            "pictureSizeMode",
            allowed(p(T::Integer, false, Supported), &["0", "1", "3"]),
        ));
    }
    if takes_mouse_icon(n) {
        props.push(("mouseIcon", picture_action()));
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
        props.push((
            "textAlign",
            allowed(p(T::Integer, false, Supported), &["1", "2", "3"]),
        ));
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
        props.push((scalar.name, scalar_prop(scalar)));
    }
    Some(props)
}

/// A picture action: `{ path }` or `{ remove: true }`.
fn picture_action() -> Prop {
    let mut picture = p(T::Object, false, Supported);
    picture.children = Some(picture_properties());
    picture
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

/// All properties of a control type: the common ones (minus exclusions)
/// plus the type-specific ones.
pub fn control_properties(name: &str) -> Props {
    let mut props = common_control_properties();
    let Some(specific) = type_properties(name) else {
        return props;
    };
    if control_type(name).map(|t| t.name) == Some("Page") {
        props.retain(|(k, _)| !matches!(*k, "left" | "top" | "width" | "height" | "anchor"));
    }
    // Labels take no focus, and lay themselves out.
    if control_type(name).map(|t| t.name) == Some("ProgressBar") {
        props.retain(|(k, _)| *k != "tabIndex" && *k != "anchor");
    }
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
