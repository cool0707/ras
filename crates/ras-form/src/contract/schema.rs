//! The JSON schema of `forms/<Name>.form.json`, made from the contract: the VS Code
//! extension gives it to the JSON editor (`editors/vscode/schemas/userform.schema.json`, and
//! `userform.schema.ja.json` with the Japanese descriptions). The test
//! `the_extension_has_the_schemas` checks them (`RAS_UPDATE_CONTRACT=1` rewrites them).
//!
//! The schema helps while writing; `ras check` is what decides (it also checks what a schema
//! cannot say, such as the parents of controls and how the values fit together).

use serde_json::{json, Map, Value};

use super::{
    common_control_properties, control_properties, document_properties, form_properties,
    picture_properties, tab_properties, Prop, Props, ValueType as T, CONTROL_TYPES,
};

/// Fields of `form` that are sizes (`validate::valid_dimension`): 0 or more.
const FORM_SIZES: &[&str] = &[
    "width",
    "height",
    "minimumWidth",
    "minimumHeight",
    "maximumWidth",
    "maximumHeight",
];

/// The schema, its descriptions in Japanese (`ja`) or English.
pub fn form_schema(ja: bool) -> Value {
    let w = Writer { ja };
    let mut properties = Map::new();
    for (name, prop) in document_properties() {
        let schema = match name {
            "form" => w.object(&form_properties(), Some(FORM_SIZES)),
            "controls" => json!({ "type": "array", "items": w.control() }),
            "warnings" => json!({
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "code": { "type": "string" },
                        "message": { "type": "string" },
                        "control": { "type": "string" },
                    },
                },
            }),
            _ => w.prop(name, &prop),
        };
        properties.insert(name.into(), w.described(schema, &prop));
    }
    json!({
        "$schema": "http://json-schema.org/draft-07/schema#",
        "title": "RAS UserForm FormSpec v1",
        "description": w.text((
            "forms/<Name>.form.json — ユーザーフォームのデザイン（FormSpec v1）",
            "forms/<Name>.form.json — the design of a user form (FormSpec v1)",
        )),
        "type": "object",
        "required": required(&document_properties()),
        "additionalProperties": false,
        "properties": properties,
        "definitions": {
            "color": w.color(),
            "font": w.font(),
            "picture": w.picture(),
        },
    })
}

struct Writer {
    ja: bool,
}

fn required(props: &Props) -> Vec<&'static str> {
    props
        .iter()
        .filter(|(_, p)| p.required)
        .map(|(k, _)| *k)
        .collect()
}

/// `{ "$ref": … }`, inside `allOf` so that the description beside it is read too.
fn reference(name: &str) -> Value {
    json!({ "allOf": [{ "$ref": format!("#/definitions/{name}") }] })
}

impl Writer {
    fn text(&self, text: super::Text) -> &'static str {
        if self.ja {
            text.0
        } else {
            text.1
        }
    }

    /// `schema` with the description, the default and the names of the values of `prop`.
    fn described(&self, mut schema: Value, prop: &Prop) -> Value {
        let text = self.text(prop.description);
        if !text.is_empty() {
            schema["description"] = json!(text);
        }
        if let Some(default) = &prop.default {
            schema["default"] = default.clone();
        }
        if !prop.labels.is_empty() && schema.get("enum").is_some() {
            schema["enumDescriptions"] = json!(prop.labels);
        }
        schema
    }

    /// An object of `props`, nothing else in it; `sizes` are 0 or more.
    fn object(&self, props: &Props, sizes: Option<&[&str]>) -> Value {
        let mut properties = Map::new();
        for (name, prop) in props {
            let mut schema = self.prop(name, prop);
            if sizes.is_some_and(|s| s.contains(name)) {
                schema["minimum"] = json!(0);
            }
            properties.insert(name.to_string(), self.described(schema, prop));
        }
        let mut out = json!({
            "type": "object",
            "additionalProperties": false,
            "properties": properties,
        });
        let required = required(props);
        if !required.is_empty() {
            out["required"] = json!(required);
        }
        out
    }

    /// The schema of a property, without its description.
    fn prop(&self, name: &str, prop: &Prop) -> Value {
        use super::Editor;
        match prop.editor {
            Some(Editor::Color) => return reference("color"),
            Some(Editor::Font) => return reference("font"),
            Some(Editor::Picture) => return reference("picture"),
            _ => {}
        }
        let mut out = match prop.value_type {
            T::String => json!({ "type": "string" }),
            T::Number => json!({ "type": "number" }),
            T::Integer => json!({ "type": "integer" }),
            T::Boolean => json!({ "type": "boolean" }),
            T::Any => json!({}),
            T::StringArray => json!({ "type": "array", "items": { "type": "string" } }),
            T::ListItems => json!({
                "type": "array",
                "items": {
                    "anyOf": [
                        { "type": "string" },
                        { "type": "array", "items": { "type": "string" }, "minItems": 1 },
                    ],
                },
            }),
            T::Object => json!({ "type": "object" }),
            T::ObjectArray => match name {
                "tabs" => json!({ "type": "array", "items": self.object(&tab_properties(), None) }),
                "filters" => json!({
                    "type": "array",
                    "items": {
                        "type": "object",
                        "required": ["description", "extensions"],
                        "additionalProperties": false,
                        "properties": {
                            "description": {
                                "type": "string",
                                "description": self.text(("種類の名前（\"Excel ブック\"）", "Name of the type (\"Excel workbook\")")),
                            },
                            "extensions": {
                                "type": "string",
                                "description": self.text(("\"*.xlsx; *.xlsm\" のように ; で区切る", "Separated by ;, as in \"*.xlsx; *.xlsm\"")),
                            },
                        },
                    },
                }),
                _ => json!({ "type": "array", "items": { "type": "object" } }),
            },
        };
        let values: Vec<Value> = if !prop.allowed.is_empty() {
            prop.allowed
                .iter()
                .map(|v| match prop.value_type {
                    T::Integer => json!(v.parse::<i64>().expect("an integer")),
                    T::Boolean => json!(*v == "true"),
                    _ => json!(v),
                })
                .collect()
        } else {
            prop.choices.iter().map(|v| json!(v)).collect()
        };
        match values.len() {
            0 => {}
            1 => out = json!({ "const": values[0] }),
            _ => out = json!({ "enum": values }),
        }
        if let Some(range) = prop.range {
            if range.exclusive_minimum {
                out["exclusiveMinimum"] = super::json::number(range.minimum);
            } else {
                out["minimum"] = super::json::number(range.minimum);
            }
            out["maximum"] = super::json::number(range.maximum);
        }
        if prop.editor == Some(Editor::Anchor) {
            out["examples"] = json!([
                "top,left,right",
                "bottom,right",
                "top,bottom,left,right",
                "none"
            ]);
        }
        out
    }

    /// A control: the common fields for any type, and for a built-in type its own fields and
    /// nothing else.
    fn control(&self) -> Value {
        let mut base = self.object(&common_control_properties(), None);
        base.as_object_mut()
            .expect("an object")
            .remove("additionalProperties");
        base["properties"]["type"] = json!({
            "anyOf": [
                { "enum": CONTROL_TYPES.iter().map(|t| t.name).collect::<Vec<_>>() },
                { "type": "string" },
            ],
            "description": self.text(("コントロールの種類", "Canonical control type.")),
        });
        let cases: Vec<Value> = CONTROL_TYPES
            .iter()
            .map(|t| {
                let mut then = self.object(&control_properties(t.name), None);
                then.as_object_mut().expect("an object").remove("required");
                then["properties"]["type"] = json!({});
                json!({
                    "if": { "properties": { "type": { "const": t.name } }, "required": ["type"] },
                    "then": then,
                })
            })
            .collect();
        base["allOf"] = json!(cases);
        base
    }

    fn color(&self) -> Value {
        let system: Vec<&str> = crate::spec::SYSTEM_COLORS.iter().map(|(n, _)| *n).collect();
        let case = |kind: &str, value: Value| {
            json!({
                "if": { "properties": { "kind": { "const": kind } }, "required": ["kind"] },
                "then": { "properties": { "value": value } },
            })
        };
        let mut schema = self.object(
            super::color().children.as_ref().expect("kind and value"),
            None,
        );
        schema["allOf"] = json!([
            case("rgb", json!({ "pattern": "^#[0-9A-Fa-f]{6}$" })),
            case("system", json!({ "enum": system })),
            case("ole", json!({ "pattern": "^0x[0-9A-Fa-f]{8}$" })),
        ]);
        schema
    }

    fn font(&self) -> Value {
        self.object(super::font().children.as_ref().expect("its fields"), None)
    }

    /// `{ path }` or `{ remove: true }`.
    fn picture(&self) -> Value {
        let props = picture_properties();
        let one = |name: &str| {
            let (key, prop) = props.iter().find(|(k, _)| *k == name).expect("a field");
            let mut schema = self.prop(key, prop);
            if name == "path" {
                schema["minLength"] = json!(1);
            }
            let mut properties = Map::new();
            properties.insert(key.to_string(), self.described(schema, prop));
            json!({
                "type": "object",
                "required": [name],
                "additionalProperties": false,
                "properties": properties,
            })
        };
        json!({ "oneOf": [one("path"), one("remove")] })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The extension gives the JSON editor these schemas; they have to be the contract's.
    #[test]
    fn the_extension_has_the_schemas() {
        for (ja, file) in [
            (false, "userform.schema.json"),
            (true, "userform.schema.ja.json"),
        ] {
            let path = format!(
                "{}/../../editors/vscode/schemas/{file}",
                env!("CARGO_MANIFEST_DIR")
            );
            let text = serde_json::to_string_pretty(&form_schema(ja)).unwrap() + "\n";
            if std::env::var_os("RAS_UPDATE_CONTRACT").is_some() {
                std::fs::write(&path, &text).unwrap();
                continue;
            }
            let written = std::fs::read_to_string(&path).unwrap_or_default();
            assert!(
                written.replace("\r\n", "\n") == text,
                "{path} is not the schema of the contract: run `RAS_UPDATE_CONTRACT=1 cargo test -p ras-form contract`"
            );
        }
    }
}
