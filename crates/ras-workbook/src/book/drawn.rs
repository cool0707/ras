//! The drawing objects and the controls of the workbook edited on umya-spreadsheet's model
//! (`WorksheetDrawing::edit_object`, `add_object`, `duplicate_object`, `set_chart_xml`,
//! `Worksheet::edit_control`), as Excel changes them, when they are made: the model is what the
//! stand-in for Excel reads them from ([`Book::shapes_state`]) and what is written. Each edit
//! is made on the model alone (nothing is written and read back); one the model's edits refuse
//! is refused, with why, as `patch` refuses it on a file.

use umya_spreadsheet::drawingml::sizes::Sizes;
use umya_spreadsheet::structs::drawing::SourceRectangle;
use umya_spreadsheet::structs::drawing::spreadsheet::{
    AddError, AddObject, DrawingAnchor, DrawingItem, EditAsValues, EditError,
    Effect as DrawnEffect, GroupItem, GroupShape, NewObject, ObjectEdit, ObjectName, ObjectPlace,
    Order as DrawnOrder, Picture, TextFont, Which, WorksheetDrawing, picture_info,
};
use umya_spreadsheet::structs::{
    ControlDefaults, ControlEdit, ControlError, ControlFormat, NewActiveX, NewFormControl,
    ObjectId, ShapeId,
};

use super::{Book, Result};
use crate::patch::{self, ChartEdit, Effect, ObjectChange, Op, Order, Place};

impl Book {
    /// The drawing objects of the sheet `si` as the model has them now, as
    /// [`crate::view::shapes_state`] gives those of a sheet of a file: read from the model
    /// itself (`view::drawing::model_shapes`), with no part written.
    pub fn shapes_state(&self, si: usize) -> serde_json::Value {
        let Ok(ws) = self.file.sheet(si) else {
            return serde_json::Value::Array(Vec::new());
        };
        let theme = self.file.theme_colors();
        serde_json::Value::Array(crate::view::drawing::model_shapes(ws, &theme))
    }

    /// The controls of the sheet `si` as the model has them now, as
    /// [`crate::view::controls_state`] gives those of a sheet of a file: read from the model
    /// itself (`view::controls::model_state`), with no part written.
    pub fn controls_state(&self, si: usize) -> serde_json::Value {
        let Ok(ws) = self.file.sheet(si) else {
            return serde_json::Value::Array(Vec::new());
        };
        serde_json::Value::Array(crate::view::model_controls(ws))
    }

    /// How many edits of the drawing objects and the controls were made ([`Book::edit_objects`]):
    /// what is drawn of them is what the file has while it is 0.
    pub fn drawn_rev(&self) -> u64 {
        self.drawn_rev
    }

    /// How many times the program changed the drawing objects and the controls of the sheet
    /// `si` since the workbook was read ([`Book::edit_objects`] of more than the values of its
    /// controls, cells inserted and deleted under its objects, the sheet copied or renamed): 0
    /// while they are what its file has. A page draws the objects of the other sheets from the
    /// model (`Book::drawn`), and draws them again when the count is another.
    pub fn objects_rev(&self, si: usize) -> u64 {
        self.sheets
            .get(si)
            .and_then(|s| self.objects_revs.get(&s.uid))
            .copied()
            .unwrap_or(0)
    }

    /// The sheets whose objects the program changed, by name, with how many times
    /// ([`Book::objects_rev`], not 0).
    pub fn objects_edited(&self) -> Vec<(String, u64)> {
        (0..self.sheet_count())
            .filter_map(|si| {
                let rev = self.objects_rev(si);
                (rev > 0).then(|| (self.sheet_name(si).unwrap_or_default().to_string(), rev))
            })
            .collect()
    }

    /// The objects of the sheet `si` are no longer what a file has ([`Book::objects_rev`]).
    pub fn objects_changed(&mut self, si: usize) {
        if let Some(uid) = Some(self.uid(si)).filter(|u| *u != 0) {
            *self.objects_revs.entry(uid).or_insert(0) += 1;
        }
    }

    /// [`Book::objects_changed`] of the sheets named `names`: for a workbook read from what
    /// another one wrote, of the sheets that one had changed the objects of.
    pub fn mark_objects(&mut self, names: &[String]) {
        for si in 0..self.sheet_count() {
            if self
                .sheet_name(si)
                .is_some_and(|n| names.iter().any(|x| x == n))
            {
                self.objects_changed(si);
            }
        }
    }

    /// [`Book::objects_changed`] when the sheet `si` has objects (a drawing, controls): its
    /// cells moved, or it is another sheet than the file has.
    pub(super) fn objects_moved(&mut self, si: usize) {
        let has = self.file.sheet(si).is_ok_and(|ws| {
            ws.has_drawing_object()
                || !ws.sheet_controls().is_empty()
                || !ws.vml_controls().is_empty()
        });
        if has {
            self.objects_changed(si);
        }
    }

    /// Makes the edits `edits` (`ras book edit`'s, without their sheet: one or a list) of the
    /// drawing objects and the controls of the sheet `si`: `object`, `shape`, `picture`,
    /// `duplicate`, `chart`, `control`, `activeX`, in their order. Each is made on the model by
    /// its edits, as Excel makes it (and as `patch` makes it on a file); none is made when one
    /// is refused (with why, as `patch` refuses it). The cells the controls are linked to get their
    /// states and values at once, as the controls write them. Returns the ids of the objects the edits added
    /// (`cNvPr/@id`; a control's, its shape's number).
    pub fn edit_objects(
        &mut self,
        si: usize,
        edits: &serde_json::Value,
    ) -> Result<serde_json::Value> {
        self.check_sheet(si)?;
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
            let op = patch::parse_ops(&serde_json::Value::Array(vec![with]), None)?.remove(0);
            ops.push((op, is_added(e), values_only(e)));
        }
        let ids = self.edit_parsed(si, ops)?;
        Ok(serde_json::json!({ "ids": ids }))
    }

    /// [`Book::edit_objects`] of edits already read (`patch::apply` makes them so): the
    /// objects of the sheet `si` they name.
    pub fn edit_object_ops(&mut self, si: usize, ops: &[Op]) -> Result<()> {
        self.check_sheet(si)?;
        let list = ops.iter().map(|op| (op.clone(), false, false)).collect();
        self.edit_parsed(si, list).map(|_| ())
    }

    /// The edits `ops` of the objects of the sheet `si`, each with whether it adds an object
    /// (its id is told) and whether it changes nothing but a control's value: the ids of the
    /// objects added. Refused, the objects are as they were.
    fn edit_parsed(
        &mut self,
        si: usize,
        ops: Vec<(Op, bool, bool)>,
    ) -> Result<Vec<serde_json::Value>> {
        let japanese = self
            .file
            .default_font()
            .is_some_and(|(name, _)| patch::japanese_font_name(&name));
        let mut ids = Vec::new();
        let before = self.file.sheet(si).ok().map(|ws| {
            (
                ws.worksheet_drawing().clone(),
                ws.sheet_controls().clone(),
                ws.vml_controls().to_vec(),
            )
        });
        let mut linked = Vec::new();
        let mut values = true;
        for (op, added, only_values) in ops {
            self.drawn_rev += 1;
            let made = match self.sizes(si).map(|s| s.to_drawing()) {
                Some(s) => self.model_edit(si, &s, &op, japanese),
                None => Err(no_sheet()),
            };
            let (cells, id) = match made {
                Ok(made) => made,
                Err(e) => {
                    // (What the edits changed before it was refused.)
                    if let (Some((d, c, v)), Ok(ws)) = (before, self.file.sheet_mut(si)) {
                        ws.set_worksheet_drawing(d);
                        *ws.sheet_controls_mut() = c;
                        *ws.vml_controls_mut() = v;
                    }
                    return Err(e);
                }
            };
            linked.extend(cells);
            if added {
                ids.push(id.map_or(serde_json::Value::Null, |a| serde_json::json!(a.number())));
            }
            // (The values of the controls alone: a page draws them from the state the
            // program gives of its controls, on the objects of the file.)
            values &= only_values;
        }
        // The cells the controls are linked to get their states and values, as when the controls
        // are used (once every edit is made).
        for op in linked {
            if let Op::Set { sheet, range, text } = op {
                self.set_linked(&sheet, range, &text)?;
            }
        }
        if !values {
            self.objects_changed(si);
        }
        Ok(ids)
    }

    /// The cell `range` of the sheet `sheet` linked to a control gets `text`, as a control
    /// writes it (typed in, as plain text; nothing when the sheet is not there).
    fn set_linked(
        &mut self,
        sheet: &str,
        range: gridcraft_core::RangeRef,
        text: &str,
    ) -> Result<()> {
        let Some(si) = self.sheet_index(sheet) else {
            return Ok(());
        };
        // (As it was, for who keeps the cells written: [`Book::keep_cells`].)
        if self.cells_kept.is_some() {
            let saved = self.save_cells(si, range);
            if let Some(kept) = &mut self.cells_kept {
                kept.push(saved);
            }
        }
        if text.is_empty() {
            self.clear(si, range, false)?;
        } else {
            self.set_formulas(si, range, &[vec![super::Val::Text(text.to_string())]], true)?;
        }
        self.clear_rich(si, range);
        Ok(())
    }

    /// An edit of the objects made on the model of the sheet `si` (sized `s`);
    /// the edits of the cells that go with it (the cell a control is linked to), and what it
    /// added. None when the model's edits cannot make it (what it changed is then put back by the
    /// caller).
    pub(super) fn model_edit(
        &mut self,
        si: usize,
        s: &Sizes,
        op: &Op,
        japanese: bool,
    ) -> Result<(Vec<Op>, Option<Added>)> {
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
                let ws = self.file.sheet_mut(si).map_err(|_| no_sheet())?;
                // A control (by its number, else by its name) first, as `patch` finds it.
                let shape = shape.or_else(|| {
                    (!name.is_empty())
                        .then(|| ws.control_named(&name))
                        .flatten()
                });
                if let Some(shape) = shape {
                    let sheet = ws.name().to_string();
                    let kind = control_kind(ws, shape);
                    let who = if name.is_empty() {
                        format!("_x0000_s{shape}")
                    } else {
                        name.clone()
                    };
                    let why = |e| control_failed(e, &sheet, &kind, &who, change);
                    let edit = control_edit(change, japanese, &name, shape)?;
                    // (The sheet's controls kept in VML alone written as Excel 2010 saves them
                    // first, as Excel does when it saves the sheet.)
                    if ws.has_controls_in_vml_alone() {
                        ws.complete_controls(s, &ui_font(japanese));
                    }
                    let cell = ws.edit_control(s, shape, &edit).map_err(why)?;
                    // The cell it is linked to gets its state or value, as when the control is
                    // used (written on the bytes, as `patch` writes it).
                    return Ok((
                        cell.and_then(|(link, text)| {
                            let (sheet, range) = patch::controls::linked(&sheet, &link)?;
                            Some(Op::Set { sheet, range, text })
                        })
                        .into_iter()
                        .collect(),
                        None,
                    ));
                }
                let edit = drawn_edit(change, &name)?;
                let which = match id {
                    Some(id) => Which::Id(id),
                    None => Which::Name(&name),
                };
                let sheet = ws.name().to_string();
                if let Some(crop) = change.crop.filter(|_| !change.delete) {
                    crop_picture(ws.worksheet_drawing_mut(), id, &name, crop)?;
                }
                ws.worksheet_drawing_mut()
                    .edit_object(s, which, &edit)
                    .map_err(|e| edit_failed(&e, &sheet, &name, change))?;
                Ok((Vec::new(), None))
            }
            Op::Shape {
                kind,
                place,
                text,
                flip,
                path,
                curves,
                name,
                id,
                ..
            } => {
                let base = patch::shape_base(kind).ok_or_else(|| {
                    ras_i18n::trf!(
                        "図形の種類 `{kind}` はありません",
                        "There is no shape `{kind}`"
                    )
                })?;
                let object = match path {
                    Some(p) => NewObject::Freeform {
                        points: p.points.clone(),
                        closed: p.closed,
                        smooth: p.smooth,
                    },
                    None => NewObject::Shape {
                        kind: kind.clone(),
                        text: text.clone(),
                        flip: *flip,
                    },
                };
                let add = AddObject {
                    object,
                    place: Some(place_of(place)),
                    name: name
                        .clone()
                        .map_or_else(|| ObjectName::Numbered(base.to_string()), ObjectName::Given),
                    id: *id,
                };
                let ws = self.file.sheet_mut(si).map_err(|_| no_sheet())?;
                let sheet = ws.name().to_string();
                let id = ws
                    .worksheet_drawing_mut()
                    .add_object(s, &add)
                    .map_err(|e| add_failed(&e, &sheet, name.as_deref().unwrap_or_default()))?;
                // Drawn with Bézier curves: its paths those given (in its box as put).
                if let Some(curves) = curves {
                    let edit = ObjectEdit {
                        path: Some(curves.clone()),
                        ..ObjectEdit::default()
                    };
                    ws.worksheet_drawing_mut()
                        .edit_object(s, Which::Id(id), &edit)
                        .map_err(|e| {
                            edit_failed(
                                &e,
                                &sheet,
                                name.as_deref().unwrap_or_default(),
                                &ObjectChange::default(),
                            )
                        })?;
                }
                Ok((Vec::new(), Some(Added::Object(id))))
            }
            Op::Picture {
                place,
                data,
                name,
                id,
                ..
            } => {
                let (ext, ..) = picture_info(data)
                    .ok_or_else(|| add_failed(&AddError::PictureFormat, "", ""))?;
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
                let ws = self.file.sheet_mut(si).map_err(|_| no_sheet())?;
                let sheet = ws.name().to_string();
                let id = ws
                    .worksheet_drawing_mut()
                    .add_object(s, &add)
                    .map_err(|e| add_failed(&e, &sheet, name.as_deref().unwrap_or_default()))?;
                Ok((Vec::new(), Some(Added::Object(id))))
            }
            Op::Chart { edit, .. } => {
                let id = self.chart_on_model(si, s, edit, japanese)?;
                Ok((Vec::new(), Some(Added::Object(id))))
            }
            Op::Control { sheet, control: c } => {
                let ui = ui_font(japanese);
                let new = NewFormControl {
                    kind: c.kind.clone(),
                    place: Some(place_of(&c.place)),
                    text: c.text.clone(),
                    macro_name: c.macro_name.clone(),
                    link: c.link.clone(),
                    range: c.range.clone(),
                    checked: c.checked,
                    value: c.value,
                    min: c.min,
                    max: c.max,
                    step: c.step,
                    page: c.page,
                    horizontal: c.horizontal,
                    font: c
                        .font
                        .as_ref()
                        .map_or_else(|| ui.clone(), |f| (f.name.clone(), f.size)),
                    name: c.name.clone(),
                    shape: c.shape,
                };
                let named = c.name.as_deref().unwrap_or_default();
                let (id, _) = self.file.add_form_control(si, s, &new, &ui).map_err(|e| {
                    control_failed(e, sheet, &Kind::New, named, &ObjectChange::default())
                })?;
                // The linked cell gets the state or the value given: what the control shows is
                // the cell's value (Excel writes it when the control is set so).
                let text = match c.kind.as_str() {
                    "checkBox" if c.checked => Some("TRUE".to_string()),
                    "spinner" | "scrollBar" => c.value.map(|v| v.to_string()),
                    _ => None,
                };
                let cell = text.zip(
                    c.link
                        .as_deref()
                        .and_then(|l| patch::controls::linked(sheet, l)),
                );
                Ok((
                    cell.map(|(text, (sheet, range))| Op::Set { sheet, range, text })
                        .into_iter()
                        .collect(),
                    Some(Added::Control(id)),
                ))
            }
            Op::ActiveX {
                sheet,
                control,
                place,
                name,
                text,
                font,
                ..
            } => {
                let k = patch::controls::ACTIVEX_KINDS
                    .iter()
                    .find(|k| k.key == control)
                    .ok_or_else(|| {
                        ras_i18n::trf!(
                            "ActiveX コントロール `{control}` はありません",
                            "There is no ActiveX control `{control}`"
                        )
                    })?;
                let new = NewActiveX {
                    forms: k.forms.to_string(),
                    class_id: crate::activex::clsid_of(k.forms)
                        .ok_or_else(|| failed(k.forms))?
                        .to_string(),
                    size: k.size,
                    place: Some(place_of(place)),
                    name: name.clone(),
                };
                // Its data: a new control of its kind, of its size; its caption the text or its
                // name (a text box's or a combo box's value the text).
                let data = |name: &str, size: (i32, i32)| {
                    let (caption, value) = match (k.caption, k.forms) {
                        (true, "CheckBox" | "OptionButton" | "ToggleButton") => {
                            (Some(text.as_deref().unwrap_or(name)), Some("0"))
                        }
                        (true, _) => (Some(text.as_deref().unwrap_or(name)), None),
                        (false, _) => (None, text.as_deref()),
                    };
                    patch::as_japanese(japanese, || {
                        crate::activex::fresh(k.forms, caption, value, size, font.as_ref())
                    })
                };
                let named = name.as_deref().unwrap_or_default();
                let (id, _) = self
                    .file
                    .add_activex_control(si, s, &new, &data, &ui_font(japanese))
                    .map_err(|e| {
                        control_failed(e, sheet, &Kind::New, named, &ObjectChange::default())
                    })?;
                Ok((Vec::new(), Some(Added::Control(id))))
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
                            return Err(control_not_copied(&found.name));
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
                        c.element, c.preset, c.text_box, c.id.0, c.name,
                    )
                    .map(str::to_string)
                };
                let place = place.as_ref().map(place_of);
                let ws = self.file.sheet_mut(si).map_err(|_| no_sheet())?;
                let sheet = ws.name().to_string();
                // (A control by its name: Excel copies it with its settings, not here.)
                if id.is_none() && ws.control_named(&name).is_some() {
                    return Err(control_not_copied(&name));
                }
                let id = ws
                    .worksheet_drawing_mut()
                    .duplicate_object(s, which, place.as_ref(), rename.as_deref(), &base)
                    .map_err(|e| match e {
                        // (The new name another object's.)
                        AddError::NameTaken => {
                            add_failed(&e, &sheet, rename.as_deref().unwrap_or_default())
                        }
                        e => add_failed(&e, &sheet, &name),
                    })?;
                Ok((Vec::new(), Some(Added::Object(id))))
            }
            _ => Err(failed("not a drawing edit")),
        }
    }

    /// The object of the sheet `si` that `find` says, on the workbook as the edits made on the
    /// model so far left it.
    fn found(&self, si: usize, find: &patch::Find) -> Result<patch::FoundObject> {
        let ws = self.file.sheet(si).map_err(|_| no_sheet())?;
        let all: Vec<patch::Candidate> = ws
            .listed_objects()
            .into_iter()
            .map(|o| patch::Candidate {
                text: match o.control {
                    Some(shape) => ws.control_text(shape).unwrap_or_default(),
                    None => o.text,
                },
                at: o.from.map(|(col, row)| crate::CellRef::new(row, col)),
                name: o.name,
                id: o.id,
                control: o.control,
            })
            .collect();
        patch::find_object_in(&all, ws.name(), find)
    }

    /// A chart put on the sheet `si`, or one of its charts changed, on the model: its part
    /// written from what the edit says and what the chart has,
    /// with the values of its cells as they are now. Its id.
    fn chart_on_model(
        &mut self,
        si: usize,
        s: &Sizes,
        edit: &ChartEdit,
        japanese: bool,
    ) -> Result<ObjectId> {
        let existing = match &edit.chart {
            None => None,
            Some(name) => {
                let ws = self.file.sheet(si).map_err(|_| no_sheet())?;
                let d = ws.worksheet_drawing();
                let frames = d.chart_frames();
                // (By its name, else by the name VBA has for it, `Chart 1`.)
                let (id, _) = frames
                    .iter()
                    .find(|c| c.1 == *name)
                    .or_else(|| {
                        frames.iter().find(|(id, n)| {
                            crate::view::default_names::vba_name("graphicFrame", "", false, id.0, n)
                                .eq_ignore_ascii_case(name)
                        })
                    })
                    .ok_or_else(|| {
                        let sheet = ws.name();
                        ras_i18n::trf!(
                            "シート `{sheet}` にグラフ `{name}` はありません",
                            "The sheet `{sheet}` has no chart `{name}`"
                        )
                    })?
                    .clone();
                let model = d
                    .chart_xml(id)
                    .and_then(|xml| patch::Chart::read(&xml))
                    .ok_or_else(|| {
                        ras_i18n::trf!(
                            "グラフ `{name}` は、ここでは変更できない種類です（複合グラフ・株価・等高線など。Excel で変更してください）",
                            "The chart `{name}` is of a kind that cannot be changed here (combined, stock, surface charts and so on; change it in Excel)"
                        )
                    })?;
                Some((id, model))
            }
        };
        let doc = patch::chart_doc(self, si, existing.as_ref().map(|e| &e.1), edit, japanese)?;
        let d = self
            .file
            .sheet_mut(si)
            .map_err(|_| no_sheet())?
            .worksheet_drawing_mut();
        match existing {
            Some((id, _)) => {
                let before = d.clone();
                d.set_chart_xml(id, doc.into_bytes()).map_err(failed)?;
                if let Some(place) = &edit.place {
                    let e = ObjectEdit {
                        place: Some(place_of(place)),
                        ..ObjectEdit::default()
                    };
                    if let Err(e) = d.edit_object(s, Which::Id(id), &e) {
                        *d = before;
                        return Err(failed(e));
                    }
                }
                Ok(id)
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
                d.add_object(s, &add).map_err(failed)
            }
        }
    }
}

/// What an edit put on a sheet: an object of its drawing (its id), or a control (the number of
/// its shape).
#[derive(Clone, Copy, Debug)]
pub(super) enum Added {
    Object(ObjectId),
    Control(ShapeId),
}

impl Added {
    /// Its number, as the edits tell it (`ids` of [`Book::edit_objects`]).
    fn number(self) -> u32 {
        match self {
            Self::Object(id) => id.0,
            Self::Control(id) => id.0,
        }
    }
}

/// The message of an edit the model's edits refused (as `patch` refuses it).
fn failed(e: impl std::fmt::Display) -> String {
    ras_i18n::trf!("この編集はできません（{e}）", "Cannot make this edit ({e})")
}

/// What a control is, for the messages of its edits refused.
enum Kind {
    /// A form control of the object type (`Button`, `CheckBox`...).
    Form(String),
    /// An `ActiveX` control of the Microsoft Forms type (`CommandButton`...; empty: another).
    ActiveX(&'static str),
    /// One being put on the sheet.
    New,
}

/// What the control whose shape is `shape` is.
fn control_kind(ws: &umya_spreadsheet::Worksheet, shape: ShapeId) -> Kind {
    umya_spreadsheet::drawingml::controls::controls_of(ws)
        .into_iter()
        .find(|c| c.shape_id == shape)
        .map_or(Kind::New, |c| match &c.activex {
            Some(a) => Kind::ActiveX(a.msforms_type()),
            None => Kind::Form(c.kind),
        })
}

/// The message of an edit of the control `name` (`kind`, of the sheet `sheet`) the model's
/// edits refused, as `patch` refuses it (`change`: the edit).
fn control_failed(
    e: ControlError,
    sheet: &str,
    kind: &Kind,
    name: &str,
    change: &ObjectChange,
) -> String {
    let activex = matches!(kind, Kind::ActiveX(_));
    let label = |what: &str| -> Option<&'static str> {
        Some(match (what, activex) {
            ("text", _) => ras_i18n::tr!("文字", "text"),
            ("link", false) => ras_i18n::tr!("リンクするセル", "linked cell"),
            ("link", true) => {
                ras_i18n::tr!("リンクするセル（LinkedCell）", "linked cell (LinkedCell)")
            }
            ("items", false) => ras_i18n::tr!("入力範囲（items）", "input range (items)"),
            ("items", true) => {
                ras_i18n::tr!("入力範囲（ListFillRange）", "input range (ListFillRange)")
            }
            ("checked", false) => ras_i18n::tr!("チェックの状態", "checked state"),
            ("checked", true) => ras_i18n::tr!("オン／オフ", "on/off"),
            ("selected", _) => ras_i18n::tr!("選択している項目", "selected item"),
            ("value", _) => ras_i18n::tr!(
                "値・最小値・最大値・変化の増分",
                "value, minimum, maximum and step"
            ),
            ("page", false) => ras_i18n::tr!("ページ単位の変化", "page change"),
            ("page", true) => ras_i18n::tr!(
                "ページ単位の変化（LargeChange）",
                "page change (LargeChange)"
            ),
            ("font", false) => ras_i18n::tr!("フォント", "font"),
            ("font", true) => ras_i18n::tr!("フォント（Font）", "font (Font)"),
            ("text alignment", _) => ras_i18n::tr!("文字の配置", "text alignment"),
            ("margins", _) => ras_i18n::tr!("余白", "margins"),
            ("text locking", _) => ras_i18n::tr!("文字列のロック", "text locking"),
            ("properties of ActiveX controls", _) => ras_i18n::tr!(
                "背景の色・BackStyle・Enabled・WordWrap・AutoSize（ActiveX コントロールのプロパティ）",
                "background color, BackStyle, Enabled, WordWrap, AutoSize (properties of ActiveX controls)"
            ),
            ("BackStyle", _) => ras_i18n::tr!(
                "背景のスタイル（BackStyle）",
                "background style (BackStyle)"
            ),
            ("WordWrap", _) => ras_i18n::tr!("折り返し（WordWrap）", "word wrap (WordWrap)"),
            ("AutoSize", _) => ras_i18n::tr!("自動サイズ（AutoSize）", "auto size (AutoSize)"),
            _ => return None,
        })
    };
    match (e, kind) {
        (ControlError::Lacks("selected"), Kind::ActiveX(forms)) => ras_i18n::trf!(
            "ActiveX の {forms} では、選択する項目を `text`（値）で指定してください",
            "For an ActiveX {forms}, give the item to select as `text` (its value)"
        ),
        (ControlError::Lacks("text locking, alignment and margins"), Kind::ActiveX(forms)) => {
            ras_i18n::trf!(
                "ActiveX の {forms} の文字列のロック・文字の配置・余白は、ここでは変えられません（フォーム コントロールのボタンにあります）",
                "The text locking, text alignment and margins of an ActiveX {forms} cannot be changed here (form control buttons have them)"
            )
        }
        (ControlError::Lacks(what), Kind::ActiveX(forms)) if label(what).is_some() => {
            let label = label(what).unwrap_or_default();
            ras_i18n::trf!("{forms} には{label}がありません", "{forms} has no {label}")
        }
        (ControlError::Lacks(what), Kind::Form(object)) if label(what).is_some() => {
            let kind = patch::controls::kind_name(object);
            let label = label(what).unwrap_or_default();
            ras_i18n::trf!("{kind}には{label}がありません", "{kind} has no {label}")
        }
        (ControlError::OutOfRange("a number"), _) => {
            let key = [
                ("selected", change.selected),
                ("value", change.value),
                ("min", change.min),
                ("max", change.max),
                ("step", change.step),
                ("page", change.page),
            ]
            .into_iter()
            .find(|(_, n)| n.is_some_and(|n| !(0..=30000).contains(&n)))
            .map_or("value", |(k, _)| k);
            ras_i18n::trf!(
                "`{key}` は 0〜30000 の整数で指定してください",
                "`{key}` must be an integer from 0 to 30000"
            )
        }
        (ControlError::OutOfRange("the step"), _) if change.step.is_none_or(|n| n >= 1) => {
            ras_i18n::tr!(
                "ページ単位の変化は 1 以上にしてください",
                "The page change must be 1 or more"
            )
            .to_string()
        }
        (ControlError::OutOfRange("the step"), _) => {
            ras_i18n::tr!("変化の増分は 1 以上にしてください", "The step must be 1 or more")
                .to_string()
        }
        (ControlError::OutOfRange("the page"), _) => ras_i18n::tr!(
            "ページ単位の変化は 1 以上にしてください",
            "The page change must be 1 or more"
        )
        .to_string(),
        (ControlError::MinAboveMax(min, max), _) => ras_i18n::trf!(
            "最小値（{min}）は最大値（{max}）以下にしてください",
            "The minimum ({min}) must not be greater than the maximum ({max})"
        ),
        (ControlError::ValueOutside(value, min, max), _) => ras_i18n::trf!(
            "現在値（{value}）は最小値（{min}）から最大値（{max}）の間にしてください",
            "The current value ({value}) must be between the minimum ({min}) and the maximum ({max})"
        ),
        (ControlError::ItemOutOfRange(0), kind) => {
            let kind = match kind {
                Kind::Form(object) => patch::controls::kind_name(object),
                _ => patch::controls::kind_name(""),
            };
            ras_i18n::trf!(
                "{kind}に入力範囲が無いため、項目を選べません",
                "{kind} has no input range, so no item can be selected"
            )
        }
        (ControlError::ItemOutOfRange(count), _) => ras_i18n::trf!(
            "選択する項目は 0（なし）から {count} までにしてください",
            "The selected item must be from 0 (none) to {count}"
        ),
        (ControlError::NotFound, _) => ras_i18n::trf!(
            "シート `{sheet}` にコントロール `{name}` がありません",
            "The sheet `{sheet}` has no control `{name}`"
        ),
        (ControlError::NotControl, _) => ras_i18n::trf!(
            "`{name}` はフォーム コントロールではありません",
            "`{name}` is not a form control"
        ),
        (ControlError::NotForms, _) => ras_i18n::tr!(
            "この ActiveX コントロールは、ここでは変更できません（Microsoft Forms 2.0 のコントロールではありません。Excel で行ってください）",
            "This ActiveX control cannot be changed here (it is not a Microsoft Forms 2.0 control; do it in Excel)"
        )
        .to_string(),
        (ControlError::NoPosition, _) => ras_i18n::trf!(
            "`{name}` の位置を読み取れません",
            "Cannot read the position of `{name}`"
        ),
        (ControlError::NoSettings, _) => ras_i18n::tr!(
            "このコントロールの設定（controlPr）がありません（Excel で行ってください）",
            "This control has no settings (controlPr) (do it in Excel)"
        )
        .to_string(),
        (ControlError::BadName, _) => {
            let new = change.rename.as_deref().unwrap_or(name);
            ras_i18n::trf!(
                "ActiveX コントロールの名前 `{new}` は指定できません（VBA の名前になるので、文字で始まる英数字と `_` で指定してください）",
                "The ActiveX control name `{new}` is not allowed (it becomes a VBA name: letters, digits and `_`, starting with a letter)"
            )
        }
        (ControlError::NoName, _) => ras_i18n::trf!(
            "コントロール `{name}` は名前がファイルに保存されていないため、名前を変えられません（Excel で行ってください）",
            "The control `{name}` has no name saved in the file, so it cannot be renamed (do it in Excel)"
        ),
        (ControlError::NameTaken, _) => {
            let name = change.rename.as_deref().unwrap_or(name);
            name_taken(sheet, name)
        }
        (e, _) => failed(e),
    }
}

/// The message of an edit of the object `name` of the sheet `sheet` the model's edits refused,
/// as `patch` refuses it (`change`: the edit).
fn edit_failed(e: &EditError, sheet: &str, name: &str, change: &ObjectChange) -> String {
    match e {
        EditError::NotFound => ras_i18n::trf!(
            "シート `{sheet}` に図形・画像 `{name}` がありません",
            "The sheet `{sheet}` has no shape or picture `{name}`"
        ),
        EditError::InGroup => ras_i18n::trf!(
            "`{name}` はグループの中の図形のため、オブジェクトの位置関係・印刷・ロック・重なり順・代替テキストは変えられません（グループに対して行ってください）",
            "`{name}` is a shape in a group, so its placement, printing, locking, order and alternative text cannot be changed (change them on the group)"
        ),
        EditError::NoPosition | EditError::NoTransform => ras_i18n::trf!(
            "`{name}` の位置を読み取れません",
            "Cannot read the position of `{name}`"
        ),
        EditError::NoText => ras_i18n::trf!(
            "`{name}` には文字を入れられません（図形・テキスト ボックスに入れられます）",
            "`{name}` cannot hold text (shapes and text boxes can)"
        ),
        EditError::NoTextBox
            if change.lock_text.is_some()
                && change.text_anchor.is_none()
                && change.text_wrap.is_none()
                && change.inset.is_none()
                && change.horz_overflow.is_none()
                && change.vert_overflow.is_none()
                && change.text_auto_fit.is_none() =>
        {
            ras_i18n::trf!(
                "`{name}` には文字がないため、テキストのロックはありません（図形・テキスト ボックスにあります）",
                "`{name}` has no text, so it has no text locking (shapes and text boxes have it)"
            )
        }
        EditError::NoTextBox => ras_i18n::trf!(
            "`{name}` には文字がないため、テキスト ボックスの設定はありません（図形・テキスト ボックスにあります）",
            "`{name}` has no text, so it has no text box settings (shapes and text boxes have them)"
        ),
        EditError::NoMacro => ras_i18n::trf!(
            "`{name}` にはマクロを登録できません",
            "A macro cannot be assigned to `{name}`"
        ),
        EditError::NotShape if change.adjust.is_none() => ras_i18n::trf!(
            "`{name}` は図形ではないため、頂点（`paths`）はありません",
            "`{name}` is not a shape, so it has no points (`paths`)"
        ),
        EditError::NotFreeform => ras_i18n::trf!(
            "`{name}` はフリーフォーム（custGeom）ではないため、頂点（`paths`）を編集できません",
            "`{name}` is not a freeform (custGeom), so its points (`paths`) cannot be edited"
        ),
        EditError::PathCount => ras_i18n::trf!(
            "`{name}` の `paths` は図形のパスと同じ数だけ、それぞれ \"M\" から始めて指定してください",
            "Give as many `paths` as `{name}` has, each beginning with \"M\""
        ),
        EditError::NotShape => ras_i18n::trf!(
            "`{name}` は図形ではないため、調整ハンドル（`adjust`）はありません",
            "`{name}` is not a shape, so it has no adjustment handles (`adjust`)"
        ),
        EditError::NotPreset => ras_i18n::trf!(
            "`{name}` は既定の図形（prstGeom）ではないため、調整ハンドルはありません",
            "`{name}` is not a preset shape (prstGeom), so it has no adjustment handles"
        ),
        EditError::Chart => ras_i18n::trf!(
            "`{name}` はグラフのため、ここでは書式・回転を変えられません（Excel で行ってください）",
            "`{name}` is a chart, so its format and rotation cannot be changed here (do it in Excel)"
        ),
        EditError::Group if change.fill.is_none() && change.line.is_none() => ras_i18n::trf!(
            "`{name}` はグループのため、効果を変えられません（グループの中の図形ごとに Excel で行ってください）",
            "`{name}` is a group, so its effects cannot be changed (do it for each shape of the group in Excel)"
        ),
        EditError::Group => ras_i18n::trf!(
            "`{name}` はグループのため、塗りつぶし・線を変えられません（グループの中の図形ごとに Excel で行ってください）",
            "`{name}` is a group, so its fill and line cannot be changed (do it for each shape of the group in Excel)"
        ),
        EditError::Line => ras_i18n::trf!(
            "`{name}` は線のため、塗りつぶしはありません",
            "`{name}` is a line, so it has no fill"
        ),
        EditError::NoFormat => ras_i18n::trf!(
            "`{name}` の書式を読み取れません",
            "Cannot read the format of `{name}`"
        ),
        EditError::EffectDag => ras_i18n::trf!(
            "`{name}` の効果は組み合わせ（effectDag）で書かれているため、ここでは変えられません（Excel で行ってください）",
            "The effects of `{name}` are written as a combination (effectDag), so they cannot be changed here (do it in Excel)"
        ),
        EditError::NameTaken => name_taken(sheet, change.rename.as_deref().unwrap_or(name)),
        e => failed(e),
    }
}

/// The message of an object put on the sheet `sheet`, or of the object `name` duplicated, the
/// model's edits refused, as `patch` refuses it.
fn add_failed(e: &AddError, sheet: &str, name: &str) -> String {
    match e {
        AddError::PictureFormat => ras_i18n::tr!(
            "画像の形式が読み取れません（PNG・JPEG・GIF・BMP の画像を指定してください）",
            "Cannot read the format of the picture (give a PNG, JPEG, GIF or BMP picture)"
        )
        .to_string(),
        AddError::NameTaken => name_taken(sheet, name),
        AddError::NotFound => ras_i18n::trf!(
            "シート `{sheet}` に図形・画像 `{name}` がありません",
            "The sheet `{sheet}` has no shape or picture `{name}`"
        ),
        AddError::NotCopied => ras_i18n::trf!(
            "`{name}` はグラフ・SmartArt などのため、ここでは複製できません（Excel で行ってください）",
            "`{name}` is a chart, SmartArt or the like, so it cannot be duplicated here (do it in Excel)"
        ),
        AddError::Place(e) => edit_failed(e, sheet, name, &ObjectChange::default()),
        e => failed(e),
    }
}

/// The message of the control `name` not duplicated.
fn control_not_copied(name: &str) -> String {
    ras_i18n::trf!(
        "`{name}` はコントロールのため、ここでは複製できません（Excel で行ってください）",
        "`{name}` is a control, so it cannot be duplicated here (do it in Excel)"
    )
}

/// The message of the name `name` another object of the sheet `sheet` has.
fn name_taken(sheet: &str, name: &str) -> String {
    ras_i18n::trf!(
        "シート `{sheet}` には、もう `{name}` という名前のオブジェクトがあります",
        "The sheet `{sheet}` already has an object named `{name}`"
    )
}

fn no_sheet() -> String {
    ras_i18n::tr!("シートがありません", "No such sheet").to_string()
}

/// The font of the text of a new control (and of the mirrors of those written in full) when the
/// edit gives none: the system UI font at 10pt, as the sheet preview puts controls (Yu Gothic UI;
/// Segoe UI in a workbook that is not Japanese).
fn ui_font(japanese: bool) -> (String, f64) {
    let face = if japanese { "Yu Gothic UI" } else { "Segoe UI" };
    (face.to_string(), 10.0)
}

/// Whether an edit (as JSON) adds an object.
fn is_added(edit: &serde_json::Value) -> bool {
    match edit.get("op").and_then(serde_json::Value::as_str) {
        Some("shape" | "picture" | "duplicate" | "control" | "activeX") => true,
        Some("chart") => edit.get("chart").is_none(),
        _ => false,
    }
}

/// Whether an edit (as JSON) changes nothing but the value of a control (its state, the item
/// chosen in it, its number): what a program does of it while it runs.
fn values_only(edit: &serde_json::Value) -> bool {
    const VALUES: [&str; 7] = [
        "op", "sheet", "shape", "name", "checked", "selected", "value",
    ];
    edit.get("op").and_then(serde_json::Value::as_str) == Some("object")
        && edit
            .as_object()
            .is_some_and(|o| o.keys().all(|k| VALUES.contains(&k.as_str())))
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

/// オブジェクトの位置関係 as the model's edits take it.
fn placement_of(p: Option<&str>) -> Result<Option<EditAsValues>> {
    Ok(match p {
        None => None,
        Some("twoCell") => Some(EditAsValues::TwoCell),
        Some("oneCell") => Some(EditAsValues::OneCell),
        Some("absolute") => Some(EditAsValues::Absolute),
        Some(p) => return Err(failed(p)),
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

/// トリミング: the picture of the drawing (by its id, else by its name) cropped by `crop` (left,
/// top, right, bottom; percent of the picture, None: what it has stays), in its `srcRect`.
fn crop_picture(
    d: &mut WorksheetDrawing,
    id: Option<ObjectId>,
    name: &str,
    crop: [Option<f64>; 4],
) -> Result<()> {
    let is_it = |p: &Picture| {
        let pr = p
            .non_visual_picture_properties()
            .non_visual_drawing_properties();
        id.map_or_else(|| pr.name() == name, |id| pr.id() == id.0)
    };
    let mut cropped = false;
    for item in d.items_mut() {
        let anchors: Vec<&mut DrawingAnchor> = match item {
            DrawingItem::Anchor(a) => vec![a],
            DrawingItem::Alternate(a) => a.anchors_mut().collect(),
        };
        for a in anchors {
            if let Some(p) = a.picture_mut().filter(|p| is_it(p)) {
                set_crop(p, name, crop)?;
                cropped = true;
            } else if id.is_some()
                && let Some(g) = a.group_shape_mut()
                && let Some(p) = picture_in(g, &is_it)
            {
                // (One of a group: found by its id alone, as the other edits find it.)
                set_crop(p, name, crop)?;
                cropped = true;
            }
        }
        if cropped {
            return Ok(());
        }
    }
    Err(ras_i18n::trf!(
        "`{name}` は画像ではないため、トリミングできません",
        "`{name}` is not a picture, so it cannot be cropped"
    ))
}

/// The picture of a group (or of a group in it) that `is_it`.
fn picture_in<'a>(
    g: &'a mut GroupShape,
    is_it: &dyn Fn(&Picture) -> bool,
) -> Option<&'a mut Picture> {
    g.items_mut().iter_mut().find_map(|item| match item {
        GroupItem::Picture(p) => is_it(p).then_some(&mut **p),
        GroupItem::Group(g) => picture_in(g, is_it),
        _ => None,
    })
}

fn set_crop(p: &mut Picture, name: &str, crop: [Option<f64>; 4]) -> Result<()> {
    let fill = p.blip_fill_mut();
    let mut rect = fill.source_rectangle().cloned().unwrap_or_default();
    let now = [rect.l(), rect.t(), rect.r(), rect.b()]
        .map(|v| v.map_or(0.0, crate::view::drawing::fraction_of) * 100.0);
    let new: [f64; 4] = std::array::from_fn(|i| crop[i].unwrap_or(now[i]));
    if new[0] + new[2] >= 100.0 || new[1] + new[3] >= 100.0 {
        return Err(ras_i18n::trf!(
            "`{name}` のトリミングは、左と右、上と下の合計をそれぞれ 100% 未満にしてください",
            "Cropping `{name}`: the left and the right, and the top and the bottom, must add up to less than 100%"
        ));
    }
    // (In 1/1000 percent; 0 as the attribute left out would mean, which Excel writes too.)
    let of = |i: usize| ((new[i] * 1000.0).round() as i64).to_string();
    rect.set_l(of(0));
    rect.set_t(of(1));
    rect.set_r(of(2));
    rect.set_b(of(3));
    fill.set_source_rectangle(if new == [0.0; 4] {
        SourceRectangle::default()
    } else {
        rect
    });
    Ok(())
}

/// What an `object` edit changes of the control `name` (number `shape`), as the model's edits
/// of the controls take it; refused, as `patch` refuses it, when it changes what a control does
/// not have (a fill, a line, a rotation...).
fn control_edit(
    change: &ObjectChange,
    japanese: bool,
    name: &str,
    shape: ShapeId,
) -> Result<ControlEdit> {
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
        crop: None,
        adjust: None,
        freeform: None,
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
        inset,
        horz_overflow: None,
        vert_overflow: None,
        text_auto_fit: None,
        text_align,
        text_valign,
        inset_auto,
        shadow: None,
        glow: None,
        reflection: None,
        gradient: None,
        line_dash: None,
        soft_edge: None,
        bevel: None,
        placement,
        print,
        locked,
        lock_text,
        alt_text,
        rename,
        hidden,
        macro_name,
        control_format,
    } = change
    else {
        return Err(ras_i18n::trf!(
            "`{}` はコントロールのため、塗りつぶし・線・回転などは変えられません",
            "`{}` is a control, so its fill, line, rotation and the like cannot be changed",
            if name.is_empty() {
                format!("_x0000_s{shape}")
            } else {
                name.to_string()
            }
        ));
    };
    Ok(ControlEdit {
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
        text_align: text_align.clone(),
        text_valign: text_valign.clone(),
        inset: *inset,
        inset_auto: *inset_auto,
        format: control_format.as_ref().map(|f| ControlFormat {
            font_name: f.font_name.clone(),
            font_size: f.font_size,
            bold: f.bold,
            italic: f.italic,
            underline: f.underline,
            strike: f.strike,
            fore_color: f.fore_color.clone(),
            back_color: f.back_color.clone(),
            opaque: f.opaque,
            enabled: f.enabled,
            word_wrap: f.word_wrap,
            auto_size: f.auto_size,
        }),
        defaults: ControlDefaults {
            // (Excel's: ＭＳ Ｐゴシック, Calibri; the VBA editor's: MS UI Gothic 9pt, Tahoma 8pt.)
            text_face: if japanese {
                "ＭＳ Ｐゴシック"
            } else {
                "Calibri"
            }
            .to_string(),
            ui_font: ui_font(japanese),
            stored_font: if japanese {
                ("MS UI Gothic".to_string(), 180, 128, 2)
            } else {
                ("Tahoma".to_string(), 160, 0, 2)
            },
        },
    })
}

/// What an `object` edit changes of the object `name` of the drawing, as the model's edits of
/// the drawing take it; refused, as `patch` refuses it, when it changes what only a control has.
fn drawn_edit(change: &ObjectChange, name: &str) -> Result<ObjectEdit> {
    if change.link.is_some()
        || change.items.is_some()
        || change.checked.is_some()
        || change.selected.is_some()
        || change.value.is_some()
        || change.min.is_some()
        || change.max.is_some()
        || change.step.is_some()
        || change.page.is_some()
    {
        return Err(ras_i18n::trf!(
            "`{name}` はフォーム コントロールではないため、リンクするセル・値などはありません",
            "`{name}` is not a form control, so it has no linked cell, value, etc."
        ));
    }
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
        // (Made by `crop_picture`.)
        crop: _,
        adjust,
        freeform,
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
        gradient,
        line_dash,
        soft_edge,
        bevel,
        placement,
        print,
        locked,
        lock_text,
        alt_text: None,
        rename,
        hidden,
        macro_name,
        control_format,
    } = change
    else {
        return Err(ras_i18n::trf!(
            "`{name}` はコントロールではないため、ここではフォント・文字の色・背景の色・配置・代替テキストなどは変えられません",
            "`{name}` is not a control, so its font, text color, background color, alignment, alternative text, etc. cannot be changed here"
        ));
    };
    // The font of a shape's text (as an ActiveX control's is given; its color the text's).
    let font = match control_format {
        None => None,
        Some(f)
            if f.strike.is_none()
                && f.back_color.is_none()
                && f.opaque.is_none()
                && f.enabled.is_none()
                && f.word_wrap.is_none()
                && f.auto_size.is_none()
                && !matches!(f.fore_color, Some(None)) =>
        {
            Some(TextFont {
                name: f.font_name.clone(),
                size: f.font_size,
                bold: f.bold,
                italic: f.italic,
                underline: f.underline,
                color: f.fore_color.clone().flatten(),
            })
        }
        Some(_) => {
            return Err(ras_i18n::trf!(
                "`{name}` はコントロールではないため、ここではフォント（名前・サイズ・太字・斜体・下線・色）のほかは変えられません",
                "`{name}` is not a control, so only its font (name, size, bold, italic, underline, color) can be changed here"
            ));
        }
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
    Ok(ObjectEdit {
        place: place.as_ref().map(place_of),
        text: text.clone(),
        fill: fill.clone(),
        gradient: gradient.clone(),
        line: line.clone(),
        line_dash: line_dash.clone(),
        line_width: *line_width,
        rotation: *rotation,
        flip_h: *flip_h,
        flip_v: *flip_v,
        adjust: adjust.clone(),
        path: freeform.clone(),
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
        soft_edge: *soft_edge,
        bevel: bevel.clone(),
        font,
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

    /// A picture of one pixel.
    const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYGD4DwABBAEAX+XDSwAAAABJRU5ErkJggg==";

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

    /// A picture cropped (トリミング): its `srcRect`, which the page draws it by; the sides not
    /// given stay, `null` takes it away; what is not a picture is refused.
    #[test]
    fn a_picture_is_cropped() {
        let mut b = Book::new_book();
        let edit = |b: &mut Book, e: serde_json::Value| b.edit_objects(0, &e);
        edit(&mut b, serde_json::json!([
            { "op": "picture", "data": PNG, "at": "B2", "name": "写真", "width": 100, "height": 50 },
            { "op": "shape", "shape": "rect", "name": "四角", "at": "B8", "width": 40, "height": 40 },
        ])).unwrap();
        edit(&mut b, serde_json::json!({ "op": "object", "name": "写真", "at": "C2", "width": 50, "height": 50, "crop": { "left": 12.5, "right": 37.5 } })).unwrap();
        let xml = drawing(&b.to_bytes().unwrap());
        assert!(
            xml.contains(r#"<a:srcRect t="0" l="12500" r="37500" b="0"/>"#),
            "{xml}"
        );
        // (Read again from the file.)
        let mut b = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        edit(
            &mut b,
            serde_json::json!({ "op": "object", "name": "写真", "crop": { "top": 20 } }),
        )
        .unwrap();
        let xml = drawing(&b.to_bytes().unwrap());
        assert!(
            xml.contains(r#"<a:srcRect t="20000" l="12500" r="37500" b="0"/>"#),
            "{xml}"
        );
        for (e, why) in [
            (
                serde_json::json!({ "op": "object", "name": "写真", "crop": { "left": 70 } }),
                "100%",
            ),
            (
                serde_json::json!({ "op": "object", "name": "写真", "crop": { "left": 100 } }),
                "100",
            ),
            (
                serde_json::json!({ "op": "object", "name": "写真", "crop": { "middle": 1 } }),
                "middle",
            ),
            (
                serde_json::json!({ "op": "object", "name": "四角", "crop": { "left": 10 } }),
                "画像ではない",
            ),
        ] {
            let err = edit(&mut b, e).unwrap_err().to_string();
            assert!(err.contains(why), "{err}");
        }
        edit(
            &mut b,
            serde_json::json!({ "op": "object", "name": "写真", "crop": null }),
        )
        .unwrap();
        assert!(drawing(&b.to_bytes().unwrap()).contains("<a:srcRect/>"));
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
        assert_eq!(done, serde_json::json!({ "ids": [] }));
        let done = b
            .edit_objects(
                0,
                &serde_json::json!([
                    { "op": "shape", "shape": "ellipse", "name": "足した円", "at": "A1", "dx": 0, "dy": 0, "width": 50, "height": 50 },
                ]),
            )
            .unwrap();
        assert_eq!(done, serde_json::json!({ "ids": [3] }));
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

        // A button added is added on the model, as the edits after it, of it and of the other
        // objects.
        let mut later = Book::open_bytes(&first).unwrap();
        let done = later
            .edit_objects(
                0,
                &serde_json::json!([
                    { "op": "control", "control": "button", "name": "ボタン 9", "shape": 1025, "at": "D2", "dx": 0, "dy": 0, "width": 72, "height": 24 },
                ]),
            )
            .unwrap();
        assert_eq!(done, serde_json::json!({ "ids": [1025] }));
        assert_eq!(later.controls_state(0)[0]["name"], "ボタン 9");
        later
            .edit_objects(
                0,
                &serde_json::json!([
                    { "op": "object", "name": "ボタン 9", "macro": "Module1.run" },
                    { "op": "object", "id": 2, "rename": "動かした" },
                ]),
            )
            .unwrap();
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
        // One refused (a control has no fill) makes none of them, and says why.
        let refused = later
            .edit_objects(
                0,
                &serde_json::json!([
                    { "op": "object", "id": 2, "rename": "また" },
                    { "op": "object", "name": "ボタン 9", "fill": "FF0000" },
                ]),
            )
            .unwrap_err();
        assert!(refused.contains("ボタン 9"), "{refused}");
        assert!(later.shapes_state(0).to_string().contains("動かした"));
        assert!(!later.shapes_state(0).to_string().contains("また"));
    }

    /// The controls of the first sheet as a reader sees them (their kinds, names, anchors,
    /// properties, VML settings, texts, ActiveX data and visibility), and the value of `cell`.
    fn controls_of(bytes: &[u8], cell: &str) -> (Vec<String>, String) {
        let read = umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(bytes))
            .expect("the workbook is read");
        let mut list =
            umya_spreadsheet::drawingml::controls::controls_of(read.sheet(0).expect("a sheet"));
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
            umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(bytes)).unwrap();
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
            b.edit_objects(0, &serde_json::json!([op])).unwrap();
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
            b.edit_objects(0, &edits).unwrap();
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

    /// The mirrors of the controls in the drawings of `bytes`: the numbers of their shapes and
    /// their names, sorted.
    fn mirrors(bytes: &[u8]) -> Vec<String> {
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let names: Vec<String> = zip
            .file_names()
            .filter(|n| n.starts_with("xl/drawings/drawing"))
            .map(str::to_string)
            .collect();
        let mut out = Vec::new();
        for n in names {
            let mut xml = String::new();
            std::io::Read::read_to_string(&mut zip.by_name(&n).unwrap(), &mut xml).unwrap();
            for part in xml.split("<xdr:cNvPr ").skip(1) {
                let head = &part[..part.find('>').unwrap_or(0)];
                if let Some(i) = part.find("compatExt spid=\"") {
                    let spid = &part[i + 16..];
                    out.push(format!("{} {head}", &spid[..spid.find('"').unwrap_or(0)]));
                }
            }
        }
        out.sort();
        out
    }

    #[test]
    fn the_controls_are_put_on_the_model_as_patch_puts_them() {
        let blank = Book::new_book().to_bytes().unwrap();
        let sample = crate::view::tests::sample();
        // (XlsxWriter's button, in VML alone: written in full first.)
        let vml_alone = include_bytes!("../../tests/data/edit.xlsm").to_vec();
        for base in [blank, sample, vml_alone] {
            let base = Book::open_bytes(&base).unwrap().to_bytes().unwrap();
            for (edit, cell) in [
                (
                    serde_json::json!({ "op": "control", "control": "button", "at": "B2", "text": "実行", "macro": "Module1.run" }),
                    "A1",
                ),
                (
                    serde_json::json!({ "op": "control", "control": "checkBox", "at": "H18", "width": 100, "height": 22, "link": "$I$18", "checked": true, "text": "済み" }),
                    "I18",
                ),
                (
                    serde_json::json!({ "op": "control", "control": "optionButton", "range": "C3:D4" }),
                    "A1",
                ),
                (
                    serde_json::json!({ "op": "control", "control": "label", "at": "E2", "name": "見出し" }),
                    "A1",
                ),
                (
                    serde_json::json!({ "op": "control", "control": "groupBox", "at": "E5", "font": { "name": "Meiryo UI", "size": 9 } }),
                    "A1",
                ),
                (
                    serde_json::json!({ "op": "control", "control": "listBox", "at": "F2", "items": "$A$1:$A$5", "link": "$G$1" }),
                    "G1",
                ),
                (
                    serde_json::json!({ "op": "control", "control": "comboBox", "at": "F8", "items": "$A$1:$A$5" }),
                    "A1",
                ),
                (
                    serde_json::json!({ "op": "control", "control": "spinner", "at": "J2", "link": "$K$2", "value": 5, "min": 1, "max": 10 }),
                    "K2",
                ),
                (
                    serde_json::json!({ "op": "control", "control": "scrollBar", "at": "J8", "horizontal": true, "width": 150, "height": 18 }),
                    "A1",
                ),
                (
                    serde_json::json!({ "op": "activeX", "control": "commandButton", "at": "B10", "text": "押す" }),
                    "A1",
                ),
                (
                    serde_json::json!({ "op": "activeX", "control": "textBox", "at": "B14", "name": "Entry", "text": "abc" }),
                    "A1",
                ),
                (
                    serde_json::json!({ "op": "activeX", "control": "checkBox", "at": "B16" }),
                    "A1",
                ),
            ] {
                let mut by_patch_op = edit.clone();
                by_patch_op["sheet"] = serde_json::json!(
                    Book::open_bytes(&base)
                        .unwrap()
                        .file
                        .sheet(0)
                        .unwrap()
                        .name()
                );
                let by_patch = patch::apply(
                    &base,
                    &patch::parse_ops(&serde_json::json!([by_patch_op]), None).unwrap(),
                )
                .unwrap();
                let mut b = Book::open_bytes(&base).unwrap();
                let done = b.edit_objects(0, &serde_json::json!([edit])).unwrap();
                assert!(done["ids"][0].is_u64(), "{edit}: {done}");
                let state = b.controls_state(0);
                let by_model = b.to_bytes().unwrap();
                let name = b.file.sheet(0).unwrap().name().to_string();
                assert_eq!(
                    state,
                    crate::view::controls_state(&by_model, std::slice::from_ref(&name))[&name],
                    "{edit}"
                );
                let made = controls_of(&by_model, cell);
                assert_eq!(made, controls_of(&by_patch, cell), "{edit}");
                assert_eq!(made.0.len(), controls_of(&base, cell).0.len() + 1, "{edit}");
                assert_eq!(mirrors(&by_model), mirrors(&by_patch), "{edit}");
                // (Read again, the control is as it was put.)
                let again = Book::open_bytes(&by_model).unwrap().to_bytes().unwrap();
                assert_eq!(controls_of(&again, cell), made, "{edit}");
            }
        }
    }

    /// The XML of the VML shape and of the mirror of the control `id` in `bytes` (each as the
    /// tree of spreadsheet-core writes it, whitespace between elements left out).
    fn control_xml(bytes: &[u8], id: u32) -> (String, String) {
        use umya_spreadsheet::tree::Tree;
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let names: Vec<String> = zip.file_names().map(str::to_string).collect();
        let spid = format!("_x0000_s{id}");
        let (mut vml, mut mirror) = (String::new(), String::new());
        for n in names {
            let (is_vml, is_drawing) = (n.ends_with(".vml"), n.starts_with("xl/drawings/drawing"));
            if !is_vml && !is_drawing {
                continue;
            }
            let mut xml = Vec::new();
            std::io::Read::read_to_end(&mut zip.by_name(&n).unwrap(), &mut xml).unwrap();
            let Ok(tree) = Tree::parse(&xml) else {
                continue;
            };
            for node in tree.descendants(tree.root()) {
                let local = tree.local_name(node);
                if is_vml
                    && local == Some("shape")
                    && (tree.attribute(node, "id") == Some(&spid)
                        || tree.attribute(node, "o:spid") == Some(&spid))
                {
                    vml = canonical(&tree, node);
                }
                if is_drawing
                    && local == Some("sp")
                    && tree
                        .descendants(node)
                        .any(|c| tree.attribute(c, "spid") == Some(&spid))
                {
                    mirror = canonical(&tree, node);
                }
            }
        }
        (vml, mirror)
    }

    /// An element as XML in one form: its attributes sorted, whitespace between elements left
    /// out.
    fn canonical(
        tree: &umya_spreadsheet::tree::Tree,
        node: umya_spreadsheet::tree::Node,
    ) -> String {
        use umya_spreadsheet::tree::Kind;
        match tree.kind(node) {
            Some(Kind::Element) => {
                let mut attrs: Vec<String> = tree
                    .attributes(node)
                    .map(|(n, v)| format!(" {}={v:?}", tree.qname(n)))
                    .collect();
                attrs.sort();
                let inner: String = tree.children(node).map(|c| canonical(tree, c)).collect();
                let name = tree.node_qname(node).unwrap_or_default();
                format!("<{name}{}>{inner}</{name}>", attrs.concat())
            }
            Some(Kind::Text | Kind::CData) => {
                let t = tree.content(node).unwrap_or_default();
                if t.trim().is_empty() {
                    String::new()
                } else {
                    t.to_string()
                }
            }
            _ => String::new(),
        }
    }

    #[test]
    fn the_controls_are_formatted_on_the_model_as_patch_formats_them() {
        // The sample's controls, and ActiveX controls (one whose properties are kept in its
        // part) put on it.
        let sample = crate::view::tests::sample();
        let base = patch::apply(
            &sample,
            &patch::parse_ops(
                &serde_json::json!([
                    { "op": "activeX", "sheet": "Sheet1", "control": "commandButton", "at": "B20", "text": "押す" },
                    { "op": "activeX", "sheet": "Sheet1", "control": "textBox", "at": "B22", "name": "Entry" },
                    { "op": "control", "sheet": "Sheet1", "control": "listBox", "at": "F20" },
                ]),
                None,
            )
            .unwrap(),
        )
        .unwrap();
        let base = Book::open_bytes(&base).unwrap().to_bytes().unwrap();
        let first = controls_of(&base, "A1").0;
        let id_of = |name: &str| -> u32 {
            first
                .iter()
                .find(|c| c.split(' ').nth(1) == Some(name))
                .and_then(|c| c.split(' ').next()?.parse().ok())
                .unwrap_or_else(|| panic!("{name}: {first:?}"))
        };
        let button = 1025;
        for (edit, id) in [
            (
                serde_json::json!({ "shape": button, "textAlign": "right", "textVAlign": "top" }),
                button,
            ),
            (
                serde_json::json!({ "shape": button, "inset": { "left": 2, "top": 1.5 } }),
                button,
            ),
            (
                serde_json::json!({ "shape": button, "insetAuto": false }),
                button,
            ),
            (
                serde_json::json!({ "shape": button, "font": { "name": "Meiryo", "size": 12, "bold": true, "underline": true }, "foreColor": "FF0000", "text": "実行する" }),
                button,
            ),
            (
                serde_json::json!({ "name": "CommandButton1", "font": { "name": "Arial", "size": 14, "italic": true }, "foreColor": "0000FF", "backColor": "FFFF00", "enabled": false }),
                id_of("CommandButton1"),
            ),
            (
                serde_json::json!({ "name": "Entry", "wordWrap": true, "backStyle": "transparent", "text": "abc" }),
                id_of("Entry"),
            ),
        ] {
            let mut op = edit.clone();
            op["op"] = serde_json::json!("object");
            let mut by_patch_op = op.clone();
            by_patch_op["sheet"] = serde_json::json!("Sheet1");
            let by_patch = patch::apply(
                &base,
                &patch::parse_ops(&serde_json::json!([by_patch_op]), None).unwrap(),
            )
            .unwrap();
            let mut b = Book::open_bytes(&base).unwrap();
            b.edit_objects(0, &serde_json::json!([op])).unwrap();
            let by_model = b.to_bytes().unwrap();
            let made = controls_of(&by_model, "A1");
            assert_eq!(made, controls_of(&by_patch, "A1"), "{edit}");
            let xml = control_xml(&by_model, id);
            assert_eq!(xml, control_xml(&by_patch, id), "{edit}");
            assert!(made.0 != first || xml != control_xml(&base, id), "{edit}");
        }
    }

    #[test]
    fn the_properties_kept_in_an_activex_part_are_changed_on_the_model() {
        // The sample's CommandButton1 with its properties kept in its part (persistPropertyBag).
        let sample = crate::view::tests::sample();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&sample[..])).unwrap();
        let mut out = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for i in 0..zip.len() {
            let mut f = zip.by_index(i).unwrap();
            let name = f.name().to_string();
            let mut data = Vec::new();
            std::io::Read::read_to_end(&mut f, &mut data).unwrap();
            if name == "xl/activeX/activeX1.xml" {
                data = String::from_utf8(data)
                    .unwrap()
                    .replace(
                        "persistStream\" r:id=\"rId1\"/>",
                        "persistPropertyBag\"><ax:ocxPr ax:name=\"Caption\" ax:value=\"前\"/></ax:ocx>",
                    )
                    .into_bytes();
            }
            out.start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            std::io::Write::write_all(&mut out, &data).unwrap();
        }
        let bag = out.finish().unwrap().into_inner();
        let mut b = Book::open_bytes(&bag).unwrap();
        b.edit_objects(
            0,
            &serde_json::json!([{ "op": "object", "name": "CommandButton1", "text": "後" }]),
        )
        .unwrap();
        let made = b.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&made[..])).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/activeX/activeX1.xml").unwrap(),
            &mut xml,
        )
        .unwrap();
        assert!(xml.contains("persistPropertyBag"), "{xml}");
        assert!(xml.contains(r#"ax:name="Caption" ax:value="後""#), "{xml}");
        assert!(!xml.contains("前"), "{xml}");
        assert_eq!(xml.matches("<?xml").count(), 1, "{xml}");
    }
}
