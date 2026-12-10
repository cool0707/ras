//! The drawing objects and the controls of the workbook edited on umya-spreadsheet's model
//! (`WorksheetDrawing::edit_object`, `add_object`, `duplicate_object`, `set_chart_xml`,
//! `Worksheet::edit_control`), as Excel changes them, when they are made: the model is what the
//! stand-in for Excel reads them from ([`Book::shapes_state`]) and what is written. What the
//! model's edits cannot make as Excel does (a control added, what only `patch` writes) is made
//! by `patch` on the workbook written, and the model takes the drawings of that sheet from it.

use umya_spreadsheet::drawingml::sizes::Sizes;
use umya_spreadsheet::structs::ControlEdit;
use umya_spreadsheet::structs::drawing::spreadsheet::{
    AddObject, EditAsValues, Effect as DrawnEffect, NewObject, ObjectEdit, ObjectName, ObjectPlace,
    Order as DrawnOrder, Which, picture_info,
};

use super::{Book, Result};
use crate::patch::{self, ChartEdit, Effect, ObjectChange, Op, Order, Place};

impl Book {
    /// The parts the drawings of the sheets `sheets` (indexes) are read from, as the model has
    /// them now: a workbook file of them without cells (`write_drawing_parts`), read.
    pub fn drawing_parts(&self, sheets: &[usize]) -> crate::view::Parts {
        umya_spreadsheet::writer::xlsx::write_drawing_parts(&self.file, sheets)
            .map(|bytes| crate::view::Parts::read(&bytes))
            .unwrap_or_default()
    }

    /// The parts the drawings of all the sheets are read from, as the model has them now, as
    /// a workbook file ([`Book::drawing_parts`]): what the page draws the objects with.
    pub fn drawing_bytes(&self) -> Result<Vec<u8>> {
        let all: Vec<usize> = (0..self.file.sheet_count()).collect();
        umya_spreadsheet::writer::xlsx::write_drawing_parts(&self.file, &all)
            .map_err(|e| ras_i18n::trf!("保存できません（{e}）", "Cannot save ({e})"))
    }

    /// The drawing objects of the sheet `si` as the model has them now, as
    /// [`crate::view::shapes_state`] gives those of a sheet of a file.
    pub fn shapes_state(&self, si: usize) -> serde_json::Value {
        let Ok(ws) = self.file.sheet(si) else {
            return serde_json::Value::Array(Vec::new());
        };
        let parts = self.drawing_parts(&[si]);
        serde_json::Value::Array(crate::view::drawing::sheet_shapes(&parts, ws.name()))
    }

    /// The controls of the sheet `si` as the model has them now, as
    /// [`crate::view::controls_state`] gives those of a sheet of a file.
    pub fn controls_state(&self, si: usize) -> serde_json::Value {
        let Ok(ws) = self.file.sheet(si) else {
            return serde_json::Value::Array(Vec::new());
        };
        let parts = self.drawing_parts(&[si]);
        serde_json::Value::Array(crate::view::sheet_controls(&parts, ws.name()))
    }

    /// The drawing objects, the controls and the notes of the sheets taken from the workbook
    /// file `bytes` (by the names of the sheets), in place of those of the model: a page edited
    /// them on its file while the program runs.
    pub fn read_drawings(&mut self, bytes: &[u8]) -> Result<()> {
        let all: Vec<usize> = (0..self.file.sheet_count()).collect();
        self.drawings_from(bytes, &all)?;
        self.drawn_rev += 1;
        Ok(())
    }

    /// The drawings, the controls and the notes of the sheets `sheets` taken from the workbook
    /// file `bytes` (the sheets of the same names).
    fn drawings_from(&mut self, bytes: &[u8], sheets: &[usize]) -> Result<()> {
        let other = umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(bytes), true)
            .map_err(|e| {
                ras_i18n::trf!(
                    "ブックを読めません（{e}）",
                    "Cannot read the workbook ({e})"
                )
            })?;
        for &si in sheets {
            let Ok(ws) = self.file.sheet_mut(si) else {
                continue;
            };
            let Ok(from) = other.sheet_by_name(ws.name()) else {
                continue;
            };
            ws.set_worksheet_drawing(from.worksheet_drawing().clone());
            *ws.sheet_controls_mut() = from.sheet_controls().clone();
            *ws.vml_controls_mut() = from.vml_controls().to_vec();
            ws.set_ole_objects(from.ole_objects().clone());
            ws.set_comments(from.comments().to_vec());
        }
        Ok(())
    }

    /// How many edits of the drawing objects and the controls were made ([`Book::edit_objects`]):
    /// what is drawn of them is what the file has while it is 0.
    pub fn drawn_rev(&self) -> u64 {
        self.drawn_rev
    }

    /// Makes the edits `edits` (`ras book edit`'s, without their sheet: one or a list) of the
    /// drawing objects and the controls of the sheet `si`: `object`, `shape`, `picture`,
    /// `duplicate`, `chart`, `control`, `activeX`, in their order. Each is made on the model by
    /// its edits, as Excel makes it; one they cannot make (a control added, what only `patch`
    /// writes) is made on the workbook written (`patch`), whose drawings of the sheet the model
    /// then takes. The model has them all once this returns. The cells the controls are linked
    /// to get their values when the workbook is saved. Returns the ids of the objects the edits
    /// added (`cNvPr/@id`; null for those found otherwise), and whether one was made by `patch`.
    pub fn edit_objects(
        &mut self,
        si: usize,
        edits: &serde_json::Value,
    ) -> Result<serde_json::Value> {
        self.check_sheet(si)?;
        let uid = self.model.sheet(si).expect("checked").uid.get();
        let name = self
            .file
            .sheet(si)
            .map(|ws| ws.name().to_string())
            .unwrap_or_default();
        let list = match edits {
            serde_json::Value::Array(a) => a.clone(),
            e => vec![e.clone()],
        };
        // (Read whole first: none is made when one cannot be read.)
        let mut ops = Vec::new();
        for e in &list {
            let mut with = e.clone();
            with["sheet"] = serde_json::Value::String(name.clone());
            ops.push(patch::parse_ops(&serde_json::Value::Array(vec![with]), None)?.remove(0));
        }
        let japanese = self
            .file
            .default_font()
            .is_some_and(|(name, _)| patch::japanese_font_name(&name));
        let mut ids = Vec::new();
        let mut patched = false;
        for (edit, op) in list.into_iter().zip(ops) {
            self.drawn_rev += 1;
            let s = self.sizes(si).map(|s| s.to_drawing());
            let before = self.file.sheet(si).ok().map(|ws| {
                (
                    ws.worksheet_drawing().clone(),
                    ws.sheet_controls().clone(),
                    ws.vml_controls().to_vec(),
                )
            });
            let made = s.and_then(|s| self.model_edit(si, &s, &op, japanese));
            match made {
                Some((cells, id)) => {
                    // The cells the controls are linked to: written on the file.
                    for op in cells {
                        if let Op::Set { range, text, .. } = op {
                            let cell = serde_json::json!({ "op": "set", "range": range.to_string(), "text": text });
                            self.deferred.push((uid, cell));
                        }
                    }
                    if is_added(&edit) {
                        ids.push(id.map_or(serde_json::Value::Null, |id| serde_json::json!(id)));
                    }
                }
                None => {
                    if let (Some((d, c, v)), Ok(ws)) = (before, self.file.sheet_mut(si)) {
                        // (What it changed before it failed.)
                        ws.set_worksheet_drawing(d);
                        *ws.sheet_controls_mut() = c;
                        *ws.vml_controls_mut() = v;
                    }
                    // Made by `patch` on the workbook written, and taken from it.
                    let bytes = self.to_bytes()?;
                    let with = patch::apply(&bytes, std::slice::from_ref(&op))?;
                    self.drawings_from(&with, &[si])?;
                    patched = true;
                    if is_added(&edit) {
                        ids.push(serde_json::Value::Null);
                    }
                }
            }
        }
        Ok(serde_json::json!({ "ids": ids, "patched": patched }))
    }

    /// The edits made on the bytes written: those [`Book::edit_objects`] left to the file, then
    /// those of `set_saved_op` (by their keys: those of keys starting with `chart` first, those
    /// starting with `order` last), those of sheets that are no longer there left out.
    pub(super) fn ops_for_file(&self) -> Result<Vec<Op>> {
        let name_of = |uid: u64| {
            self.model
                .sheets
                .iter()
                .find(|s| s.uid.get() == uid)
                .map(|s| s.name.clone())
        };
        let with_sheet = |edit: &serde_json::Value, name: &str| -> Vec<serde_json::Value> {
            let list = match edit {
                serde_json::Value::Array(a) => a.clone(),
                e => vec![e.clone()],
            };
            list.into_iter()
                .map(|mut e| {
                    e["sheet"] = serde_json::Value::String(name.to_string());
                    e
                })
                .collect()
        };
        let mut all = Vec::new();
        for (uid, edit) in &self.deferred {
            if let Some(name) = name_of(*uid) {
                all.extend(with_sheet(edit, &name));
            }
        }
        let mut first = Vec::new();
        let mut rest = Vec::new();
        let mut last = Vec::new();
        for (uid, key, edit) in &self.saved_ops {
            let Some(name) = name_of(*uid) else {
                continue;
            };
            let to = if key.starts_with("chart") {
                &mut first
            } else if key.starts_with("order") {
                &mut last
            } else {
                &mut rest
            };
            to.extend(with_sheet(edit, &name));
        }
        all.extend(first);
        all.extend(rest);
        all.extend(last);
        if all.is_empty() {
            return Ok(Vec::new());
        }
        patch::parse_ops(&serde_json::Value::Array(all), None)
    }

    /// An edit made on the model of the sheet `si` (sized `s`), as `patch` makes it on the file;
    /// the edits of the cells that go with it (the cell a control is linked to), and the id of
    /// the object it added. None when the model's edits cannot make it (what it changed is then
    /// put back by the caller).
    pub(super) fn model_edit(
        &mut self,
        si: usize,
        s: &Sizes,
        op: &Op,
        japanese: bool,
    ) -> Option<(Vec<Op>, Option<u32>)> {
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
                    return Some((
                        cell.and_then(|(link, text)| {
                            let (sheet, range) = patch::controls::linked(&sheet, &link)?;
                            Some(Op::Set { sheet, range, text })
                        })
                        .into_iter()
                        .collect(),
                        None,
                    ));
                }
                let edit = drawn_edit(change)?;
                let which = match id {
                    Some(id) => Which::Id(id),
                    None => Which::Name(&name),
                };
                ws.worksheet_drawing_mut()
                    .edit_object(s, which, &edit)
                    .ok()?;
                Some((Vec::new(), None))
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
                let id = ws.worksheet_drawing_mut().add_object(s, &add).ok()?;
                Some((Vec::new(), Some(id)))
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
                let id = ws.worksheet_drawing_mut().add_object(s, &add).ok()?;
                Some((Vec::new(), Some(id)))
            }
            Op::Chart { edit, .. } => {
                let id = self.chart_on_model(si, s, edit, japanese)?;
                Some((Vec::new(), Some(id)))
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
                let id = ws
                    .worksheet_drawing_mut()
                    .duplicate_object(s, which, place.as_ref(), rename.as_deref(), &base)
                    .ok()?;
                Some((Vec::new(), Some(id)))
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
    /// with the values of its cells as they are now. Its id.
    fn chart_on_model(
        &mut self,
        si: usize,
        s: &Sizes,
        edit: &ChartEdit,
        japanese: bool,
    ) -> Option<u32> {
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
                Some(id)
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
                d.add_object(s, &add).ok()
            }
        }
    }
}

/// Whether an edit (as JSON) adds an object.
fn is_added(edit: &serde_json::Value) -> bool {
    match edit.get("op").and_then(serde_json::Value::as_str) {
        Some("shape" | "picture" | "duplicate" | "control" | "activeX") => true,
        Some("chart") => edit.get("chart").is_none(),
        _ => false,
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
        assert_eq!(b.drawn_rev(), 0);
        // The rectangle of the file moved, turned, given a text and renamed, and a circle added
        // and turned, on the model when they are made: what the model gives of them then.
        let done = b
            .edit_objects(
                0,
                &serde_json::json!([
                    { "op": "object", "id": 2, "at": "A1", "dx": 128, "dy": 40, "width": 100, "height": 40, "rotation": 30, "text": "動いた", "rename": "動かした" },
                ]),
            )
            .unwrap();
        assert_eq!(done, serde_json::json!({ "ids": [], "patched": false }));
        let done = b
            .edit_objects(
                0,
                &serde_json::json!([
                    { "op": "shape", "shape": "ellipse", "name": "足した円", "at": "A1", "dx": 0, "dy": 0, "width": 50, "height": 50 },
                ]),
            )
            .unwrap();
        assert_eq!(done, serde_json::json!({ "ids": [3], "patched": false }));
        b.edit_objects(
            0,
            &serde_json::json!({ "op": "object", "id": 3, "rotation": 45 }),
        )
        .unwrap();
        assert_eq!(b.drawn_rev(), 3);
        let state = b.shapes_state(0);
        let named = |n: &str| {
            state
                .as_array()
                .unwrap()
                .iter()
                .find(|o| o["name"] == n)
                .cloned()
                .unwrap_or_else(|| panic!("{n}: {state}"))
        };
        assert_eq!(named("動かした")["text"], "動いた");
        assert_eq!(named("動かした")["rot"], 30.0);
        assert_eq!(named("足した円")["rot"], 45.0);
        let xml = drawing(&b.to_bytes().unwrap());
        assert!(xml.contains(r#"name="動かした""#), "{xml}");
        assert!(xml.contains("<a:t>動いた</a:t>"), "{xml}");
        assert!(xml.contains(r#"rot="1800000""#), "{xml}");
        assert!(
            xml.contains(r#"name="足した円""#) && xml.contains(r#"rot="2700000""#),
            "{xml}"
        );
        // Saved again, the same.
        assert_eq!(drawing(&b.to_bytes().unwrap()), xml);

        // A button added (which only `patch` adds) is added by `patch` on the workbook written,
        // and the model takes the drawings of the sheet from it: the edits after it, of it and
        // of the other objects, are made on the model.
        let mut later = Book::open_bytes(&first).unwrap();
        let done = later
            .edit_objects(
                0,
                &serde_json::json!([
                    { "op": "control", "control": "button", "name": "ボタン 9", "shape": 1025, "at": "D2", "dx": 0, "dy": 0, "width": 72, "height": 24 },
                ]),
            )
            .unwrap();
        assert_eq!(done, serde_json::json!({ "ids": [null], "patched": true }));
        assert_eq!(later.controls_state(0)[0]["name"], "ボタン 9");
        let done = later
            .edit_objects(
                0,
                &serde_json::json!([
                    { "op": "object", "name": "ボタン 9", "macro": "Module1.run" },
                    { "op": "object", "id": 2, "rename": "動かした" },
                ]),
            )
            .unwrap();
        assert_eq!(done["patched"], false, "{done}");
        assert!(later.ops_for_file().unwrap().is_empty());
        assert_eq!(later.controls_state(0)[0]["macro"], "Module1.run");
        let names: Vec<String> = later
            .shapes_state(0)
            .as_array()
            .unwrap()
            .iter()
            .map(|o| o["name"].as_str().unwrap_or("").to_string())
            .collect();
        assert!(names.contains(&"動かした".to_string()), "{names:?}");
        let bytes = later.to_bytes().unwrap();
        let both = drawing(&bytes);
        assert!(both.contains(r#"name="動かした""#), "{both}");
        let state = crate::view::controls_state(&bytes, &["Sheet1".to_string()]);
        assert_eq!(state["Sheet1"][0]["macro"], "Module1.run", "{state}");
        // An edit that cannot be read makes none of them.
        assert!(
            later
                .edit_objects(0, &serde_json::json!([{ "op": "object", "id": 2, "rename": "x" }, { "op": "nothing" }]))
                .is_err()
        );
        assert!(later.shapes_state(0).to_string().contains("動かした"));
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
            let mut by_patch_op = op.clone();
            by_patch_op["sheet"] = serde_json::json!("Sheet1");
            let by_patch = patch::apply(
                &sample,
                &patch::parse_ops(&serde_json::json!([by_patch_op]), None).unwrap(),
            )
            .unwrap();
            let mut b = Book::open_bytes(&sample).unwrap();
            let done = b.edit_objects(0, &serde_json::json!([op])).unwrap();
            assert_eq!(done["patched"], false, "{edit}");
            let rest = b.ops_for_file().unwrap();
            assert!(
                rest.iter().all(|op| matches!(op, Op::Set { .. })),
                "{edit}: {rest:?}"
            );
            // (The state the model gives of them is what is read from the file it writes.)
            let state = b.controls_state(0);
            let by_model = b.to_bytes().unwrap();
            assert_eq!(
                state,
                crate::view::controls_state(&by_model, &["Sheet1".to_string()])["Sheet1"],
                "{edit}"
            );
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

    #[test]
    fn the_state_of_the_objects_is_read_from_the_model() {
        // The sample (controls, a diagram, a note, pictures) with a shape and a chart, as umya
        // writes it; the state the model gives is the one read from the file it writes.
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
        let base = Book::open_bytes(&base).unwrap().to_bytes().unwrap();
        let b = Book::open_bytes(&base).unwrap();
        let sheet = ["Sheet1".to_string()];
        let shapes = b.shapes_state(0);
        assert_eq!(shapes, crate::view::shapes_state(&base, &sheet)["Sheet1"]);
        assert!(shapes.as_array().unwrap().len() > 5, "{shapes}");
        assert!(
            shapes
                .as_array()
                .unwrap()
                .iter()
                .any(|s| s.get("chart").is_some())
        );
        let controls = b.controls_state(0);
        assert_eq!(
            controls,
            crate::view::controls_state(&base, &sheet)["Sheet1"]
        );
        assert!(!controls.as_array().unwrap().is_empty());
        // A sheet that is not there has none.
        assert_eq!(b.shapes_state(9), serde_json::json!([]));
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
            let done = b.edit_objects(0, &edits).unwrap();
            assert_eq!(done["patched"], false, "{key}: {done}");
            assert!(b.ops_for_file().unwrap().is_empty(), "{edits}");
            let by_model = b.to_bytes().unwrap();
            let made = shapes(&by_model);
            // (What the model gives of them is what is read from the file it writes.)
            assert_eq!(b.shapes_state(0), made["Sheet1"], "{key}");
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
