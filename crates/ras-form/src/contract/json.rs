//! The contract as JSON, for the Designer: `editors/vscode/src/userForm/contract.json` is this,
//! written by the test `the_designer_has_the_contract` (`RAS_UPDATE_CONTRACT=1` rewrites it).

use serde_json::{json, Map, Value};

use super::{
    common_control_properties, document_properties, excluded_common, form_observed_properties,
    form_properties, picture_properties, tab_properties, type_properties, Prop, Props,
    CONTROL_TYPES,
};

/// Windows charsets the font editor names (others can still be written).
const CHARSETS: &[(u8, &str)] = &[
    (0, "ANSI"),
    (1, "Default"),
    (2, "Symbol"),
    (128, "Shift JIS"),
    (129, "Hangul"),
    (134, "GB2312"),
    (136, "Big5"),
    (161, "Greek"),
    (162, "Turkish"),
    (177, "Hebrew"),
    (178, "Arabic"),
    (186, "Baltic"),
    (204, "Cyrillic"),
    (222, "Thai"),
    (238, "East Europe"),
    (255, "OEM"),
];

/// The whole contract.
pub fn contract_json() -> Value {
    let controls: Map<String, Value> = CONTROL_TYPES
        .iter()
        .map(|t| {
            let mut control = json!({
                "type": t.name,
                "progId": t.prog_id,
                "canContainChildren": t.container,
                "properties": props_json(&type_properties(t.name).unwrap_or_default()),
            });
            let excluded = excluded_common(t.name);
            if !excluded.is_empty() {
                control["excludedCommon"] = json!(excluded);
            }
            match t.name {
                "MultiPage" => control["allowedChildTypes"] = json!(["Page"]),
                "Page" => control["allowedParentTypes"] = json!(["MultiPage"]),
                _ => {}
            }
            (t.name.to_ascii_lowercase(), control)
        })
        .collect();
    let system_colors: Map<String, Value> = crate::spec::SYSTEM_COLORS
        .iter()
        .map(|(name, index)| (name.to_string(), json!(index)))
        .collect();
    json!({
        "document": props_json(&document_properties()),
        "form": props_json(&form_properties()),
        "formObserved": props_json(&form_observed_properties()),
        "common": props_json(&common_control_properties()),
        "tab": props_json(&tab_properties()),
        "pictureAction": props_json(&picture_properties()),
        "controls": controls,
        "systemColors": system_colors,
        "charsets": CHARSETS.iter().map(|(value, label)| json!({ "value": value, "label": label })).collect::<Vec<_>>(),
    })
}

fn props_json(props: &Props) -> Value {
    Value::Object(
        props
            .iter()
            .map(|(name, prop)| (name.to_string(), prop_json(prop)))
            .collect(),
    )
}

/// A number, without a fraction when it has none.
pub(super) fn number(value: f64) -> Value {
    if value.fract() == 0.0 && value.abs() < 9e15 {
        json!(value as i64)
    } else {
        json!(value)
    }
}

fn prop_json(prop: &Prop) -> Value {
    let mut out = json!({
        "valueType": prop.value_type.name(),
        "required": prop.required,
        "support": prop.support.label(),
        "description": { "ja": prop.description.0, "en": prop.description.1 },
        "authoring": prop.authoring,
    });
    let allowed: Vec<String> = if prop.allowed.is_empty() {
        prop.choices.iter().map(i64::to_string).collect()
    } else {
        prop.allowed.iter().map(|v| v.to_string()).collect()
    };
    if !allowed.is_empty() {
        out["allowedValues"] = json!(allowed);
    }
    if !prop.labels.is_empty() {
        out["valueLabels"] = json!(prop.labels);
    }
    if let Some(editor) = prop.editor {
        out["editor"] = json!(editor.label());
    }
    if let Some(range) = prop.range {
        out["minimum"] = number(range.minimum);
        out["maximum"] = number(range.maximum);
        if range.exclusive_minimum {
            out["exclusiveMinimum"] = json!(true);
        }
    }
    if let Some(default) = &prop.default {
        out["default"] = default.clone();
    }
    if let Some(children) = &prop.children {
        out["children"] = props_json(children);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The Designer reads the contract from `contract.json`; it has to be this one.
    #[test]
    fn the_designer_has_the_contract() {
        let path = concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../editors/vscode/src/userForm/contract.json"
        );
        let text = serde_json::to_string_pretty(&contract_json()).unwrap() + "\n";
        if std::env::var_os("RAS_UPDATE_CONTRACT").is_some() {
            std::fs::write(path, &text).unwrap();
            return;
        }
        let written = std::fs::read_to_string(path).unwrap_or_default();
        assert!(
            written.replace("\r\n", "\n") == text,
            "{path} is not the contract of ras-form: run `RAS_UPDATE_CONTRACT=1 cargo test -p ras-form the_designer_has_the_contract`"
        );
    }

    #[test]
    fn every_property_is_described() {
        fn check(props: &Props, path: &str) {
            for (name, prop) in props {
                assert!(
                    !prop.description.0.is_empty() && !prop.description.1.is_empty(),
                    "{path}.{name} has no description"
                );
                if let Some(children) = &prop.children {
                    check(children, &format!("{path}.{name}"));
                }
            }
        }
        check(&document_properties(), "");
        check(&form_properties(), "form");
        check(&form_observed_properties(), "form.observed");
        check(&common_control_properties(), "controls");
        check(&tab_properties(), "tabs");
        for t in CONTROL_TYPES {
            check(&type_properties(t.name).unwrap(), t.name);
        }
    }
}
