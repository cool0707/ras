//! The drawing objects and the controls of the file changed by umya-spreadsheet's edits
//! (`WorksheetDrawing::edit_object`, `Worksheet::edit_control`), as Excel changes them: what the
//! program changed of the objects and the controls the file has (`object` edits of
//! `set_saved_op` that find one by its id or by the number of its shape) is made on the model
//! when the workbook is written. The others (the objects and controls the program added, the
//! charts it changed, the order of the objects, what only `patch` writes) are made on the bytes
//! written (`patch`), and so are the cells the controls changed are linked to.

use std::collections::{HashMap, HashSet};

use umya_spreadsheet::structs::drawing::spreadsheet::{
    EditAsValues, Effect as DrawnEffect, ObjectEdit, ObjectPlace, Order as DrawnOrder, Which,
    WorksheetDrawing,
};
use umya_spreadsheet::structs::vml::KeptVmlShape;
use umya_spreadsheet::structs::{ControlEdit, SheetControls};

use super::{Book, Result};
use crate::patch::{self, Effect, ObjectChange, Op, Order, Place};

/// The edits of `set_saved_op`, in the order they are made, and those of them the model's
/// edits of the drawing can make: the sheet (index) of each.
pub(super) struct SavedEdits {
    ops: Vec<(Op, Option<usize>)>,
}

/// The drawings and the controls of the sheets as they were before the edits of the model were
/// made on them (`drawings_back`).
pub(super) type KeptDrawings = Vec<(usize, WorksheetDrawing, SheetControls, Vec<KeptVmlShape>)>;

impl Book {
    /// The edits of `set_saved_op`, those of sheets that are no longer there left out: those of
    /// the charts first (they find a chart of the file by the name it had), those of the order
    /// of the objects last.
    pub(super) fn saved_edits(&self) -> Result<SavedEdits> {
        // (The objects a chart edit is given for: changed by it, by the name they had.)
        let charts: HashSet<(u64, &str)> = self
            .saved_ops
            .iter()
            .filter_map(|(uid, key, _)| Some((*uid, key.strip_prefix("chart:")?)))
            .collect();
        let mut first = Vec::new();
        let mut list = Vec::new();
        let mut last = Vec::new();
        for (uid, key, edit) in &self.saved_ops {
            let Some(si) = self.model.sheets.iter().position(|s| s.uid.get() == *uid) else {
                continue;
            };
            let name = self.model.sheets[si].name.clone();
            let to = if key.starts_with("chart") {
                &mut first
            } else if key.starts_with("order") {
                &mut last
            } else {
                &mut list
            };
            let edits = match edit {
                serde_json::Value::Array(a) => a.clone(),
                e => vec![e.clone()],
            };
            let edits: Vec<_> = edits
                .into_iter()
                .map(|mut e| {
                    e["sheet"] = serde_json::Value::String(name.clone());
                    e
                })
                .collect();
            // An object or a control of the file the program changed (one it added is made by
            // the edits before: the model does not have it).
            let drawn = key
                .strip_prefix("object:d")
                .is_some_and(|id| !charts.contains(&(*uid, id)))
                || key.starts_with("object:c");
            for op in patch::parse_ops(&serde_json::Value::Array(edits), None)? {
                to.push((op, drawn.then_some(si)));
            }
        }
        first.extend(list);
        first.extend(last.into_iter().map(|(op, _)| (op, None)));
        Ok(SavedEdits { ops: first })
    }

    /// Makes on the model the edits of `edits` its edits of the drawing can make, and returns
    /// the drawings as they were (`drawings_back`) and the edits left for the bytes written.
    pub(super) fn drawings_for_file(&mut self, edits: SavedEdits) -> (KeptDrawings, Vec<Op>) {
        let mut kept: KeptDrawings = Vec::new();
        let mut sizes = HashMap::new();
        let mut rest = Vec::new();
        for (op, si) in edits.ops {
            let made = si.and_then(|si| {
                let edit = match drawn_edit(&op) {
                    Some(e) => Model::Object(Box::new(e)),
                    None => Model::Control(Box::new(control_edit(&op)?)),
                };
                let s = sizes
                    .entry(si)
                    .or_insert_with(|| self.sizes(si).map(|s| s.to_drawing()))
                    .as_ref()?;
                let ws = self.file.sheet_mut(si).ok()?;
                if !kept.iter().any(|k| k.0 == si) {
                    kept.push((
                        si,
                        ws.worksheet_drawing().clone(),
                        ws.sheet_controls().clone(),
                        ws.vml_controls().to_vec(),
                    ));
                }
                // (One the model cannot change, as Excel would, is left to `patch`: the edits are
                // made on it whole or not at all.)
                match edit {
                    Model::Object(e) => ws
                        .worksheet_drawing_mut()
                        .edit_object(s, Which::Id(e.0), &e.1)
                        .ok()
                        .map(|()| None),
                    Model::Control(e) => {
                        let cell = ws.edit_control(s, e.0, &e.1).ok()?;
                        // The cell it is linked to gets its state or value, as when the
                        // control is used (written on the bytes, as `patch` writes it).
                        let sheet = ws.name().to_string();
                        Some(cell.and_then(|(link, text)| {
                            let (sheet, range) = patch::controls::linked(&sheet, &link)?;
                            Some(Op::Set { sheet, range, text })
                        }))
                    }
                }
            });
            match made {
                Some(cell) => rest.extend(cell),
                None => rest.push(op),
            }
        }
        (kept, rest)
    }

    /// Puts back the drawings `drawings_for_file` changed.
    pub(super) fn drawings_back(&mut self, kept: KeptDrawings) {
        for (si, drawing, controls, vml) in kept {
            if let Ok(ws) = self.file.sheet_mut(si) {
                ws.set_worksheet_drawing(drawing);
                *ws.sheet_controls_mut() = controls;
                *ws.vml_controls_mut() = vml;
            }
        }
    }
}

/// What the model's edits make of an edit.
enum Model {
    Object(Box<(u32, ObjectEdit)>),
    Control(Box<(u32, ControlEdit)>),
}

/// The place of an edit as the model's edits take it.
fn place_of(p: &Place) -> ObjectPlace {
    match *p {
        Place::Cells(r) => ObjectPlace::Cells {
            from_col: r.start.col,
            from_row: r.start.row,
            to_col: r.end.col,
            to_row: r.end.row,
        },
        Place::At {
            at,
            dx,
            dy,
            width,
            height,
        } => ObjectPlace::At {
            col: at.col,
            row: at.row,
            dx,
            dy,
            width,
            height,
        },
    }
}

/// オブジェクトの位置関係 as the model's edits take it (None: not one of them).
fn placement_of(p: Option<&str>) -> Option<Option<EditAsValues>> {
    Some(match p {
        None => None,
        Some("twoCell") => Some(EditAsValues::TwoCell),
        Some("oneCell") => Some(EditAsValues::OneCell),
        Some("absolute") => Some(EditAsValues::Absolute),
        Some(_) => return None,
    })
}

fn order_of(o: Order) -> DrawnOrder {
    match o {
        Order::Front => DrawnOrder::Front,
        Order::Forward => DrawnOrder::Forward,
        Order::Backward => DrawnOrder::Backward,
        Order::Back => DrawnOrder::Back,
    }
}

/// The control (by the number of its shape) and what an `object` edit changes of it, as the
/// model's edits of the controls take them; None for an edit they do not make (one that finds
/// it by its name, or that changes what only `patch` writes: a form button's font, alignment
/// and margins, an ActiveX control's format).
fn control_edit(op: &Op) -> Option<(u32, ControlEdit)> {
    let Op::Object {
        name, find, change, ..
    } = op
    else {
        return None;
    };
    let ObjectChange {
        shape: Some(shape),
        id: None,
        place,
        text,
        fill: None,
        line: None,
        line_width: None,
        rotation: None,
        flip_h: None,
        flip_v: None,
        adjust: None,
        order,
        delete,
        link,
        items,
        checked,
        selected,
        value,
        min,
        max,
        step,
        page,
        text_anchor: None,
        text_wrap: None,
        inset: None,
        horz_overflow: None,
        vert_overflow: None,
        text_auto_fit: None,
        text_align: None,
        text_valign: None,
        inset_auto: None,
        shadow: None,
        glow: None,
        reflection: None,
        placement,
        print,
        locked,
        lock_text,
        alt_text,
        rename,
        hidden,
        macro_name,
        control_format: None,
    } = change.as_ref()
    else {
        return None;
    };
    if !name.is_empty() || find.is_some() {
        return None;
    }
    let edit = ControlEdit {
        place: place.as_ref().map(place_of),
        delete: *delete,
        text: text.clone(),
        link: link.clone(),
        items: items.clone(),
        checked: *checked,
        selected: *selected,
        value: *value,
        min: *min,
        max: *max,
        step: *step,
        page: *page,
        placement: placement_of(placement.as_deref())?,
        print: *print,
        locked: *locked,
        lock_text: *lock_text,
        alt_text: alt_text.clone(),
        rename: rename.clone(),
        hidden: *hidden,
        macro_name: macro_name.clone(),
        order: order.map(order_of),
    };
    Some((*shape, edit))
}

/// The object (by its id) and what an `object` edit changes of it, as the model's edits of the
/// drawing take them; None for an edit they do not make (one that finds the object by its name
/// or by what it shows, or that changes what only a control has).
fn drawn_edit(op: &Op) -> Option<(u32, ObjectEdit)> {
    let Op::Object {
        name, find, change, ..
    } = op
    else {
        return None;
    };
    let ObjectChange {
        shape: None,
        id: Some(id),
        place,
        text,
        fill,
        line,
        line_width,
        rotation,
        flip_h,
        flip_v,
        adjust,
        order,
        delete,
        link: None,
        items: None,
        checked: None,
        selected: None,
        value: None,
        min: None,
        max: None,
        step: None,
        page: None,
        text_anchor,
        text_wrap,
        inset,
        horz_overflow,
        vert_overflow,
        text_auto_fit,
        text_align: None,
        text_valign: None,
        inset_auto: None,
        shadow,
        glow,
        reflection,
        placement,
        print,
        locked,
        lock_text,
        alt_text: None,
        rename,
        hidden,
        macro_name,
        control_format: None,
    } = change.as_ref()
    else {
        return None;
    };
    if !name.is_empty() || find.is_some() {
        return None;
    }
    let placement = placement_of(placement.as_deref())?;
    let effect = |e: &Option<Option<Effect>>| {
        e.as_ref().map(|e| {
            e.as_ref().map(|e| DrawnEffect {
                color: e.color.clone(),
                transparency: e.transparency,
                size: e.size,
                blur: e.blur,
                angle: e.angle,
                distance: e.distance,
            })
        })
    };
    let edit = ObjectEdit {
        place: place.as_ref().map(place_of),
        text: text.clone(),
        fill: fill.clone(),
        line: line.clone(),
        line_width: *line_width,
        rotation: *rotation,
        flip_h: *flip_h,
        flip_v: *flip_v,
        adjust: adjust.clone(),
        order: order.map(order_of),
        delete: *delete,
        text_anchor: text_anchor.clone(),
        text_wrap: *text_wrap,
        inset: *inset,
        horz_overflow: horz_overflow.clone(),
        vert_overflow: vert_overflow.clone(),
        text_auto_fit: *text_auto_fit,
        shadow: effect(shadow),
        glow: effect(glow),
        reflection: effect(reflection),
        placement,
        print: *print,
        locked: *locked,
        lock_text: *lock_text,
        rename: rename.clone(),
        hidden: *hidden,
        macro_name: macro_name.clone(),
    };
    Some((*id, edit))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The drawing of the first sheet of `bytes`.
    fn drawing(bytes: &[u8]) -> String {
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/drawings/drawing1.xml").unwrap(),
            &mut xml,
        )
        .unwrap();
        xml
    }

    #[test]
    fn the_objects_of_the_file_are_changed_on_the_model() {
        let mut b = Book::new_book();
        let made = b.to_bytes().unwrap();
        let ops = patch::parse_ops(
            &serde_json::json!([
                { "op": "shape", "sheet": "Sheet1", "shape": "rect", "name": "元", "id": 2, "at": "B2", "width": 100, "height": 40 },
            ]),
            None,
        )
        .unwrap();
        let mut b = Book::open_bytes(&patch::apply(&made, &ops).unwrap()).unwrap();
        // The rectangle of the file moved, turned, given a text and renamed; one the program
        // added (not in the model) and what only `patch` makes (a form control's alignment)
        // left to the bytes.
        let edits = serde_json::json!([
            { "op": "object", "id": 2, "at": "A1", "dx": 128, "dy": 40, "width": 100, "height": 40, "rotation": 30, "text": "動いた", "rename": "動かした" },
        ]);
        b.set_saved_op(0, "object:d2", Some(edits)).unwrap();
        let added = serde_json::json!([
            { "op": "shape", "shape": "ellipse", "name": "足した円", "id": 3, "at": "A1", "dx": 0, "dy": 0, "width": 50, "height": 50 },
            { "op": "object", "id": 3, "rotation": 45 },
        ]);
        b.set_saved_op(0, "object:d3", Some(added)).unwrap();
        // (Those of the circle are left to `patch`: the model does not have it.)
        let (kept, rest) = b.drawings_for_file(b.saved_edits().unwrap());
        b.drawings_back(kept);
        assert_eq!(rest.len(), 2, "{rest:?}");
        assert!(matches!(rest[0], Op::Shape { .. }), "{rest:?}");
        let bytes = b.to_bytes().unwrap();
        let xml = drawing(&bytes);
        assert!(xml.contains(r#"name="動かした""#), "{xml}");
        assert!(xml.contains("<a:t>動いた</a:t>"), "{xml}");
        assert!(xml.contains(r#"rot="1800000""#), "{xml}");
        assert!(
            xml.contains(r#"name="足した円""#) && xml.contains(r#"rot="2700000""#),
            "{xml}"
        );
        // The model is as it was: saved again, the same.
        let twice = b.to_bytes().unwrap();
        assert_eq!(drawing(&twice), xml);
        let names: Vec<String> = b
            .file
            .sheet(0)
            .unwrap()
            .worksheet_drawing()
            .shape_collection()
            .iter()
            .map(|s| {
                s.non_visual_shape_properties()
                    .non_visual_drawing_properties()
                    .name()
                    .to_string()
            })
            .collect();
        assert_eq!(names, ["元"]);
    }

    /// The controls of the first sheet as a reader sees them (their kinds, names, anchors,
    /// properties, VML settings, texts, ActiveX data and visibility), and the value of `cell`.
    fn controls_of(bytes: &[u8], cell: &str) -> (Vec<String>, String) {
        let parts = crate::view::drawing::Parts::read(bytes);
        let mut list =
            umya_spreadsheet::drawingml::controls::controls(&parts, "xl/worksheets/sheet1.xml");
        list.sort_by_key(|c| c.shape_id);
        let sorted = |m: &std::collections::HashMap<String, String>| {
            let mut v: Vec<_> = m.iter().collect();
            v.sort();
            format!("{v:?}")
        };
        let out = list
            .iter()
            .map(|c| {
                format!(
                    "{} {} {} {:?} {} {} {:?} {:?} {}",
                    c.shape_id,
                    c.name,
                    c.kind,
                    c.anchor,
                    sorted(&c.props),
                    sorted(&c.client),
                    c.text,
                    c.activex,
                    c.hidden
                )
            })
            .collect();
        let book =
            umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(bytes), true).unwrap();
        let value = book.sheet(0).unwrap().value(cell);
        (out, value)
    }

    #[test]
    fn the_controls_of_the_file_are_changed_as_patch_changes_them() {
        let sample = crate::view::tests::sample();
        for (edit, cell) in [
            (
                serde_json::json!({ "shape": 1027, "checked": true, "text": "済み" }),
                "K17",
            ),
            (
                serde_json::json!({ "shape": 1027, "at": "B3", "dx": 4, "dy": 2, "width": 120, "height": 30 }),
                "A1",
            ),
            (
                serde_json::json!({ "shape": 1028, "selected": 3, "link": "$L$1" }),
                "L1",
            ),
            (
                serde_json::json!({ "shape": 1025, "hidden": true, "macro": "Module1.run", "placement": "absolute", "print": false, "locked": false }),
                "A1",
            ),
            (
                serde_json::json!({ "shape": 1025, "rename": "実行", "order": "back" }),
                "A1",
            ),
            (
                serde_json::json!({ "shape": 1026, "text": "OK", "at": "A1", "width": 96, "height": 30, "placement": "oneCell", "altText": "押す" }),
                "A1",
            ),
            (serde_json::json!({ "shape": 1028, "delete": true }), "A1"),
        ] {
            let mut op = edit.clone();
            op["op"] = serde_json::json!("object");
            let id = edit["shape"].as_u64().unwrap();
            let mut by_patch_op = op.clone();
            by_patch_op["sheet"] = serde_json::json!("Sheet1");
            let by_patch = patch::apply(
                &sample,
                &patch::parse_ops(&serde_json::json!([by_patch_op]), None).unwrap(),
            )
            .unwrap();
            let mut b = Book::open_bytes(&sample).unwrap();
            b.set_saved_op(0, &format!("object:c{id}"), Some(serde_json::json!([op])))
                .unwrap();
            let (kept, rest) = b.drawings_for_file(b.saved_edits().unwrap());
            b.drawings_back(kept);
            assert!(
                rest.iter().all(|op| matches!(op, Op::Set { .. })),
                "{edit}: {rest:?}"
            );
            let by_model = b.to_bytes().unwrap();
            let made = controls_of(&by_model, cell);
            assert_eq!(made, controls_of(&by_patch, cell), "{edit}");
            assert!(!made.0.is_empty());
            assert_ne!(made.0, controls_of(&sample, cell).0, "{edit}");
            if edit.get("checked").is_some() {
                assert_eq!(made.1.to_uppercase(), "TRUE");
            }
            if edit.get("selected").is_some() {
                assert_eq!(made.1, "3");
            }
        }
    }
}
