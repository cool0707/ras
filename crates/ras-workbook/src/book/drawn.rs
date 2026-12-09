//! The drawing objects and the controls of the file changed by umya-spreadsheet's edits
//! (`WorksheetDrawing::edit_object`, `add_object`, `duplicate_object`, `set_chart_xml`,
//! `Worksheet::edit_control`), as Excel changes them: the edits of `set_saved_op` (the objects
//! and controls the program added, changed, duplicated and deleted, the charts it put and
//! changed, the order of the objects) are made on the model when the workbook is written. What
//! the model cannot make as Excel does (a control added, what only `patch` writes) is made on the
//! bytes written (`patch`), and so is every edit of that sheet after it (they are made in their
//! order), and so are the cells the controls changed are linked to.

use std::collections::{HashMap, HashSet};

use umya_spreadsheet::drawingml::sizes::Sizes;
use umya_spreadsheet::structs::drawing::spreadsheet::{
    AddObject, EditAsValues, Effect as DrawnEffect, NewObject, ObjectEdit, ObjectName, ObjectPlace,
    Order as DrawnOrder, Which, WorksheetDrawing, picture_info,
};
use umya_spreadsheet::structs::vml::KeptVmlShape;
use umya_spreadsheet::structs::{ControlEdit, SheetControls};

use super::{Book, Result};
use crate::patch::{self, ChartEdit, Effect, ObjectChange, Op, Order, Place};

/// The edits of `set_saved_op`, in the order they are made: in groups made whole or not at all
/// (the order of the objects of a sheet is one), with the sheet (index) of each group whose
/// edits the model's may make.
pub(super) struct SavedEdits {
    groups: Vec<(Vec<Op>, Option<usize>)>,
}

/// The drawings and the controls of the sheets as they were before the edits of the model were
/// made on them (`drawings_back`).
pub(super) type KeptDrawings = Vec<(usize, WorksheetDrawing, SheetControls, Vec<KeptVmlShape>)>;

impl Book {
    /// The edits of `set_saved_op`, those of sheets that are no longer there left out: those of
    /// the charts first, those of the order of the objects last.
    pub(super) fn saved_edits(&self) -> Result<SavedEdits> {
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
            // (Those of the objects, the charts and their order: the page's setup is `patch`'s.)
            let drawn = ["object:", "chart", "order"]
                .iter()
                .any(|k| key.starts_with(k))
                .then_some(si);
            let ops = patch::parse_ops(&serde_json::Value::Array(edits), None)?;
            if key.starts_with("order") {
                to.push((ops, drawn));
            } else {
                to.extend(ops.into_iter().map(|op| (vec![op], drawn)));
            }
        }
        first.extend(list);
        first.extend(last);
        Ok(SavedEdits { groups: first })
    }

    /// Makes on the model the edits of `edits` its edits of the drawing can make, and returns
    /// the drawings as they were (`drawings_back`) and the edits left for the bytes written:
    /// those it cannot make, every edit of the same sheet after one of them, and the values of
    /// the cells the controls changed are linked to.
    pub(super) fn drawings_for_file(&mut self, edits: SavedEdits) -> (KeptDrawings, Vec<Op>) {
        let mut kept: KeptDrawings = Vec::new();
        let mut sizes = HashMap::new();
        let mut rest = Vec::new();
        // The sheets an edit was left to `patch` of.
        let mut fallen = HashSet::new();
        let japanese = self
            .file
            .default_font()
            .is_some_and(|(name, _)| patch::japanese_font_name(&name));
        for (ops, si) in edits.groups {
            let Some(si) = si.filter(|si| !fallen.contains(si)) else {
                rest.extend(ops);
                continue;
            };
            let s = sizes
                .entry(si)
                .or_insert_with(|| self.sizes(si).map(|s| s.to_drawing()))
                .clone();
            let (Some(s), Ok(ws)) = (s, self.file.sheet_mut(si)) else {
                fallen.insert(si);
                rest.extend(ops);
                continue;
            };
            let now = (
                ws.worksheet_drawing().clone(),
                ws.sheet_controls().clone(),
                ws.vml_controls().to_vec(),
            );
            if !kept.iter().any(|k| k.0 == si) {
                kept.push((si, now.0.clone(), now.1.clone(), now.2.clone()));
            }
            // (One the model cannot make, as Excel would, is left to `patch`, with the rest of
            // its group: a group is made whole or not at all.)
            let mut cells = Vec::new();
            let made = ops
                .iter()
                .all(|op| match self.model_edit(si, &s, op, japanese) {
                    Some(c) => {
                        cells.extend(c);
                        true
                    }
                    None => false,
                });
            if made {
                rest.extend(cells);
            } else {
                if let Ok(ws) = self.file.sheet_mut(si) {
                    ws.set_worksheet_drawing(now.0);
                    *ws.sheet_controls_mut() = now.1;
                    *ws.vml_controls_mut() = now.2;
                }
                fallen.insert(si);
                rest.extend(ops);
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

    /// An edit made on the model of the sheet `si` (sized `s`), as `patch` makes it on the file;
    /// the edits of the cells that go with it (the cell a control is linked to). None when the
    /// model's edits cannot make it (nothing is changed then).
    fn model_edit(&mut self, si: usize, s: &Sizes, op: &Op, japanese: bool) -> Option<Vec<Op>> {
        match op {
            Op::Object {
                name, find, change, ..
            } => {
                // Found by what it shows on the workbook as the edits before left it.
                let (name, id, shape) = match find {
                    Some(f) => {
                        let found = self.found(si, f)?;
                        (found.name, found.id, found.shape.or(change.shape))
                    }
                    None => (name.clone(), change.id, change.shape),
                };
                let ws = self.file.sheet_mut(si).ok()?;
                // A control (by its number, else by its name) first, as `patch` finds it.
                let shape = shape.or_else(|| {
                    (!name.is_empty())
                        .then(|| ws.control_named(&name))
                        .flatten()
                });
                if let Some(shape) = shape {
                    let edit = control_edit(change)?;
                    let cell = ws.edit_control(s, shape, &edit).ok()?;
                    // The cell it is linked to gets its state or value, as when the control is
                    // used (written on the bytes, as `patch` writes it).
                    let sheet = ws.name().to_string();
                    return Some(
                        cell.and_then(|(link, text)| {
                            let (sheet, range) = patch::controls::linked(&sheet, &link)?;
                            Some(Op::Set { sheet, range, text })
                        })
                        .into_iter()
                        .collect(),
                    );
                }
                let edit = drawn_edit(change)?;
                let which = match id {
                    Some(id) => Which::Id(id),
                    None => Which::Name(&name),
                };
                ws.worksheet_drawing_mut()
                    .edit_object(s, which, &edit)
                    .ok()?;
                Some(Vec::new())
            }
            Op::Shape {
                kind,
                place,
                text,
                flip,
                name,
                id,
                ..
            } => {
                let base = patch::shape_base(kind)?;
                let add = AddObject {
                    object: NewObject::Shape {
                        kind: kind.clone(),
                        text: text.clone(),
                        flip: *flip,
                    },
                    place: Some(place_of(place)),
                    name: name
                        .clone()
                        .map_or_else(|| ObjectName::Numbered(base.to_string()), ObjectName::Given),
                    id: *id,
                };
                let ws = self.file.sheet_mut(si).ok()?;
                ws.worksheet_drawing_mut().add_object(s, &add).ok()?;
                Some(Vec::new())
            }
            Op::Picture {
                place,
                data,
                name,
                id,
                ..
            } => {
                let (ext, ..) = picture_info(data)?;
                let media = self.file.free_media_name(ext);
                let add = AddObject {
                    object: NewObject::Picture {
                        data: data.clone(),
                        media,
                    },
                    place: Some(place_of(place)),
                    name: name
                        .clone()
                        .map_or_else(|| ObjectName::Numbered("図".into()), ObjectName::Given),
                    id: *id,
                };
                let ws = self.file.sheet_mut(si).ok()?;
                ws.worksheet_drawing_mut().add_object(s, &add).ok()?;
                Some(Vec::new())
            }
            Op::Chart { edit, .. } => {
                self.chart_on_model(si, s, edit, japanese)?;
                Some(Vec::new())
            }
            Op::Duplicate {
                name,
                find,
                place,
                rename,
                ..
            } => {
                let (name, id) = match find {
                    Some(f) => {
                        let found = self.found(si, f)?;
                        if found.shape.is_some() {
                            return None;
                        }
                        (found.name, found.id)
                    }
                    None => (name.clone(), None),
                };
                let which = match id {
                    Some(id) => Which::Id(id),
                    None => Which::Name(&name),
                };
                let base = |c: &umya_spreadsheet::structs::drawing::spreadsheet::CopyOf<'_>| {
                    crate::view::default_names::default_base(
                        c.element, c.preset, c.text_box, c.id, c.name,
                    )
                    .map(str::to_string)
                };
                let place = place.as_ref().map(place_of);
                let ws = self.file.sheet_mut(si).ok()?;
                ws.worksheet_drawing_mut()
                    .duplicate_object(s, which, place.as_ref(), rename.as_deref(), &base)
                    .ok()?;
                Some(Vec::new())
            }
            _ => None,
        }
    }

    /// The object of the sheet `si` that `find` says, on the workbook as the edits made on the
    /// model so far left it (as `patch` finds it on the file).
    fn found(&self, si: usize, find: &patch::Find) -> Option<patch::FoundObject> {
        let sheet = self.file.sheet(si).ok()?.name().to_string();
        let mut bytes = Vec::new();
        umya_spreadsheet::writer::xlsx::write_writer(&self.file, &mut bytes).ok()?;
        patch::find_object(&bytes, &sheet, find).ok()
    }

    /// A chart put on the sheet `si`, or one of its charts changed, on the model as `patch`
    /// makes it on the file: its part written from what the edit says and what the chart has,
    /// with the values of its cells as they are now.
    fn chart_on_model(
        &mut self,
        si: usize,
        s: &Sizes,
        edit: &ChartEdit,
        japanese: bool,
    ) -> Option<()> {
        let existing = match &edit.chart {
            None => None,
            Some(name) => {
                let d = self.file.sheet(si).ok()?.worksheet_drawing();
                let frames = d.chart_frames();
                // (By its name, else by the name VBA has for it, `Chart 1`.)
                let (id, _) = frames
                    .iter()
                    .find(|c| c.1 == *name)
                    .or_else(|| {
                        frames.iter().find(|(id, n)| {
                            crate::view::default_names::vba_name("graphicFrame", "", false, *id, n)
                                .eq_ignore_ascii_case(name)
                        })
                    })?
                    .clone();
                let model = patch::read_chart(&d.chart_xml(id)?)?;
                Some((id, model))
            }
        };
        let doc =
            patch::chart_doc(self, si, existing.as_ref().map(|e| &e.1), edit, japanese).ok()?;
        let d = self.file.sheet_mut(si).ok()?.worksheet_drawing_mut();
        match existing {
            Some((id, _)) => {
                let before = d.clone();
                d.set_chart_xml(id, doc.into_bytes()).ok()?;
                if let Some(place) = &edit.place {
                    let e = ObjectEdit {
                        place: Some(place_of(place)),
                        ..ObjectEdit::default()
                    };
                    if d.edit_object(s, Which::Id(id), &e).is_err() {
                        *d = before;
                        return None;
                    }
                }
            }
            None => {
                let add = AddObject {
                    object: NewObject::Chart {
                        xml: doc.into_bytes(),
                    },
                    place: edit.place.as_ref().map(place_of),
                    // (As Excel names it in the language it is shown in.)
                    name: edit.name.clone().map_or_else(
                        || ObjectName::Numbered(ras_i18n::tr!("グラフ", "Chart").to_string()),
                        ObjectName::Given,
                    ),
                    id: edit.id,
                };
                d.add_object(s, &add).ok()?;
            }
        }
        Some(())
    }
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

/// What an `object` edit changes of a control, as the model's edits of the controls take it;
/// None for an edit they do not make (one that changes what only `patch` writes: a form
/// button's font, alignment and margins, an ActiveX control's format).
fn control_edit(change: &ObjectChange) -> Option<ControlEdit> {
    let ObjectChange {
        shape: _,
        id: _,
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
    } = change
    else {
        return None;
    };
    Some(ControlEdit {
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
    })
}

/// What an `object` edit changes of an object of the drawing, as the model's edits of the
/// drawing take it; None for an edit they do not make (one that changes what only a control
/// has).
fn drawn_edit(change: &ObjectChange) -> Option<ObjectEdit> {
    let ObjectChange {
        shape: None,
        id: _,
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
    } = change
    else {
        return None;
    };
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
    Some(ObjectEdit {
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
    })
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
        let first = patch::apply(&made, &ops).unwrap();
        let mut b = Book::open_bytes(&first).unwrap();
        // The rectangle of the file moved, turned, given a text and renamed, and a circle added
        // and turned, on the model; a button added (which only `patch` adds) on the bytes, and
        // every edit of the sheet after it.
        let edits = serde_json::json!([
            { "op": "object", "id": 2, "at": "A1", "dx": 128, "dy": 40, "width": 100, "height": 40, "rotation": 30, "text": "動いた", "rename": "動かした" },
        ]);
        b.set_saved_op(0, "object:d2", Some(edits)).unwrap();
        let added = serde_json::json!([
            { "op": "shape", "shape": "ellipse", "name": "足した円", "id": 3, "at": "A1", "dx": 0, "dy": 0, "width": 50, "height": 50 },
            { "op": "object", "id": 3, "rotation": 45 },
        ]);
        b.set_saved_op(0, "object:d3", Some(added.clone())).unwrap();
        let (kept, rest) = b.drawings_for_file(b.saved_edits().unwrap());
        b.drawings_back(kept);
        assert!(rest.is_empty(), "{rest:?}");
        let mut later = Book::open_bytes(&first).unwrap();
        later
            .set_saved_op(
                0,
                "object:d2",
                Some(serde_json::json!([{ "op": "object", "id": 2, "rename": "動かした" }])),
            )
            .unwrap();
        let button = serde_json::json!([
            { "op": "control", "control": "button", "name": "ボタン 9", "shape": 1025, "at": "D2", "dx": 0, "dy": 0, "width": 72, "height": 24 },
        ]);
        later
            .set_saved_op(0, "object:nボタン 9", Some(button))
            .unwrap();
        later.set_saved_op(0, "object:d3", Some(added)).unwrap();
        let (kept, rest) = later.drawings_for_file(later.saved_edits().unwrap());
        later.drawings_back(kept);
        assert_eq!(rest.len(), 3, "{rest:?}");
        assert!(matches!(rest[0], Op::Control { .. }), "{rest:?}");
        assert!(matches!(rest[1], Op::Shape { .. }), "{rest:?}");
        let both = drawing(&later.to_bytes().unwrap());
        assert!(both.contains(r#"name="動かした""#), "{both}");
        assert!(both.contains(r#"name="足した円""#), "{both}");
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

    /// A PNG of `w` × `h` pixels (its header and end), as base64.
    fn png(w: u32, h: u32) -> String {
        let mut data = b"\x89PNG\r\n\x1a\n".to_vec();
        data.extend(13u32.to_be_bytes());
        data.extend(b"IHDR");
        data.extend(w.to_be_bytes());
        data.extend(h.to_be_bytes());
        data.extend([8, 6, 0, 0, 0, 0, 0, 0, 0]);
        data.extend(0u32.to_be_bytes());
        data.extend(b"IEND");
        data.extend([0; 4]);
        base64::Engine::encode(&base64::engine::general_purpose::STANDARD, data)
    }

    #[test]
    fn the_objects_are_put_and_changed_as_patch_makes_them() {
        // A workbook with controls, a shape and a chart.
        let base = patch::apply(
            &crate::view::tests::sample(),
            &patch::parse_ops(
                &serde_json::json!([
                    { "op": "values", "sheet": "Sheet1", "at": "A1", "rows": [["", "売上"], ["春", 1], ["夏", 2]] },
                    { "op": "shape", "sheet": "Sheet1", "shape": "roundRect", "name": "四角", "at": "C3", "width": 80, "height": 40, "text": "あい" },
                    { "op": "chart", "sheet": "Sheet1", "type": "column", "source": "A1:B3", "name": "売上グラフ", "at": "F2" },
                ]),
                None,
            )
            .unwrap(),
        )
        .unwrap();
        let shapes = |bytes: &[u8]| crate::view::shapes_state(bytes, &["Sheet1".to_string()]);
        // The sample holds a diagram and a note umya does not keep: both sides start from and
        // end as what umya writes.
        let base = Book::open_bytes(&base).unwrap().to_bytes().unwrap();
        let round = |bytes: &[u8]| shapes(&Book::open_bytes(bytes).unwrap().to_bytes().unwrap());
        for (key, edits) in [
            (
                "object:d50",
                serde_json::json!([
                    { "op": "shape", "shape": "ellipse", "name": "円", "id": 50, "at": "B6", "width": 60, "height": 30, "text": "う\nえ" },
                    { "op": "object", "id": 50, "fill": "FF0000", "rotation": 90 },
                ]),
            ),
            (
                "object:d51",
                serde_json::json!([{ "op": "shape", "shape": "textBox", "at": "B2", "text": "x" }]),
            ),
            (
                "object:d52",
                serde_json::json!([{ "op": "shape", "shape": "arrow", "at": "B2", "width": 100, "height": 30, "flipH": true }]),
            ),
            (
                "object:d53",
                serde_json::json!([{ "op": "picture", "data": png(96, 48), "at": "D4", "name": "写真" }]),
            ),
            (
                "chart:60",
                serde_json::json!({ "op": "chart", "type": "line", "source": "A1:B3", "name": "線", "id": 60, "at": "H12" }),
            ),
            (
                "chart:3",
                serde_json::json!({ "op": "chart", "chart": "売上グラフ", "type": "bar", "title": "売上", "legend": false, "at": "A20" }),
            ),
            (
                "object:dup",
                serde_json::json!([{ "op": "duplicate", "name": "四角" }]),
            ),
            (
                "object:name",
                serde_json::json!([{ "op": "object", "name": "四角", "rotation": 10, "line": "0000FF" }]),
            ),
            (
                "object:find",
                serde_json::json!([{ "op": "object", "find": { "text": "あい" }, "rename": "見つけた" }]),
            ),
            (
                "order",
                serde_json::json!([
                    { "op": "object", "name": "売上グラフ", "order": "front" },
                    { "op": "object", "shape": 1026, "order": "front" },
                    { "op": "object", "name": "四角", "order": "front" },
                ]),
            ),
        ] {
            let mut with_sheet = match edits.clone() {
                serde_json::Value::Array(a) => a,
                e => vec![e],
            };
            for e in &mut with_sheet {
                e["sheet"] = serde_json::json!("Sheet1");
            }
            let by_patch = patch::apply(
                &base,
                &patch::parse_ops(&serde_json::Value::Array(with_sheet), None).unwrap(),
            )
            .unwrap();
            let mut b = Book::open_bytes(&base).unwrap();
            b.set_saved_op(0, key, Some(edits.clone())).unwrap();
            let (kept, rest) = b.drawings_for_file(b.saved_edits().unwrap());
            b.drawings_back(kept);
            assert!(rest.is_empty(), "{edits}: {rest:?}");
            let by_model = b.to_bytes().unwrap();
            let made = shapes(&by_model);
            let want = round(&by_patch);
            let differ = |a: &serde_json::Value, b: &serde_json::Value| -> Vec<String> {
                let (a, b) = (
                    a["Sheet1"].as_array().unwrap(),
                    b["Sheet1"].as_array().unwrap(),
                );
                a.iter()
                    .filter(|o| !b.contains(o))
                    .map(ToString::to_string)
                    .collect()
            };
            assert_eq!(
                made,
                want,
                "{edits}\nmodel: {:?}\npatch: {:?}",
                differ(&made, &want),
                differ(&want, &made)
            );
            assert_ne!(made, round(&base), "{edits}");
        }
    }
}
