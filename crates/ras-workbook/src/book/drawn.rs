//! The drawing objects of the file changed by umya-spreadsheet's edits of the drawing
//! (`WorksheetDrawing::edit_object`), as Excel changes them: what the program changed of the
//! objects the file has (`object` edits of `set_saved_op` that find one by its id) is made on
//! the model when the workbook is written. The others (the objects the program added, the
//! charts it changed, the controls, the order of the objects) are made on the bytes written
//! (`patch`).

use std::collections::{HashMap, HashSet};

use umya_spreadsheet::structs::drawing::spreadsheet::{
    EditAsValues, Effect as DrawnEffect, ObjectEdit, ObjectPlace, Order as DrawnOrder, Which,
    WorksheetDrawing,
};

use super::{Book, Result};
use crate::patch::{self, Effect, ObjectChange, Op, Order, Place};

/// The edits of `set_saved_op`, in the order they are made, and those of them the model's
/// edits of the drawing can make: the sheet (index) of each.
pub(super) struct SavedEdits {
    ops: Vec<(Op, Option<usize>)>,
}

/// The drawings of the sheets as they were before the edits of the model were made on them
/// (`drawings_back`).
pub(super) type KeptDrawings = Vec<(usize, WorksheetDrawing)>;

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
            // An object of the file the program changed (one it added is made by the edits
            // before: the model does not have it).
            let drawn = key
                .strip_prefix("object:d")
                .is_some_and(|id| !charts.contains(&(*uid, id)));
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
            let made = si.is_some_and(|si| {
                let Some((id, edit)) = drawn_edit(&op) else {
                    return false;
                };
                let Some(s) = sizes
                    .entry(si)
                    .or_insert_with(|| self.sizes(si).map(|s| s.to_drawing()))
                    .as_ref()
                else {
                    return false;
                };
                let Ok(ws) = self.file.sheet_mut(si) else {
                    return false;
                };
                if !kept.iter().any(|(i, _)| *i == si) {
                    kept.push((si, ws.worksheet_drawing().clone()));
                }
                // (One the model cannot change, as Excel would, is left to `patch`: the edits are
                // made on it whole or not at all.)
                ws.worksheet_drawing_mut()
                    .edit_object(s, Which::Id(id), &edit)
                    .is_ok()
            });
            if !made {
                rest.push(op);
            }
        }
        (kept, rest)
    }

    /// Puts back the drawings `drawings_for_file` changed.
    pub(super) fn drawings_back(&mut self, kept: KeptDrawings) {
        for (si, drawing) in kept {
            if let Ok(ws) = self.file.sheet_mut(si) {
                ws.set_worksheet_drawing(drawing);
            }
        }
    }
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
    let placement = match placement.as_deref() {
        None => None,
        Some("twoCell") => Some(EditAsValues::TwoCell),
        Some("oneCell") => Some(EditAsValues::OneCell),
        Some("absolute") => Some(EditAsValues::Absolute),
        Some(_) => return None,
    };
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
        place: place.as_ref().map(|p| match *p {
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
        }),
        text: text.clone(),
        fill: fill.clone(),
        line: line.clone(),
        line_width: *line_width,
        rotation: *rotation,
        flip_h: *flip_h,
        flip_v: *flip_v,
        adjust: adjust.clone(),
        order: order.map(|o| match o {
            Order::Front => DrawnOrder::Front,
            Order::Forward => DrawnOrder::Forward,
            Order::Backward => DrawnOrder::Backward,
            Order::Back => DrawnOrder::Back,
        }),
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
}
