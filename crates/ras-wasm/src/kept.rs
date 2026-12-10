//! The workbook a page edits in place (RAS on web), the same whether a program has it open (the
//! macros running: the program's [`crate::Book`]) or not (the page's own workbook kept open,
//! [`Live`]): the edits made on it and undone ([`edit`], [`undo`]), and what the page drew of
//! it, which is given again only in part when it can be ([`Drawn`]).

use ras_workbook::book;
use ras_workbook::book::live::Changes;
use ras_workbook::patch::Op;
use ras_workbook::patch::live::{Editing, Live, Undo};
use ras_workbook::view;
use serde_json::Value as Json;
use wasm_bindgen::JsError;

use crate::{UNDOS, controls_changed, err, keep_undo};

/// A workbook edited in place: its edits ([`Editing`]) made on it as it is.
pub(crate) trait InPlace {
    fn takes(&mut self, ops: &[Op]) -> bool;
    fn edit(&mut self, ops: &[Op]) -> Result<(Undo, Changes), String>;
    fn undo(&mut self, undo: Undo) -> (Undo, Changes);
}

impl InPlace for Live {
    fn takes(&mut self, ops: &[Op]) -> bool {
        self.takes_now(ops)
    }
    fn edit(&mut self, ops: &[Op]) -> Result<(Undo, Changes), String> {
        Live::edit(self, ops)
    }
    fn undo(&mut self, undo: Undo) -> (Undo, Changes) {
        Live::undo(self, undo)
    }
}

/// The workbook a program has open, with the file its input rules are read from (that of its
/// drawings, [`Drawn::bytes`]).
pub(crate) struct Programs<'a> {
    pub book: &'a mut book::Book,
    pub editing: &'a mut Editing,
    pub base: &'a [u8],
}

impl InPlace for Programs<'_> {
    fn takes(&mut self, ops: &[Op]) -> bool {
        self.editing.takes(self.book, ops)
    }
    fn edit(&mut self, ops: &[Op]) -> Result<(Undo, Changes), String> {
        self.editing.edit(self.book, self.base, ops)
    }
    fn undo(&mut self, undo: Undo) -> (Undo, Changes) {
        self.editing.undo(self.book, undo)
    }
}

/// Makes the page's edits `ops` (JSON, as `editBook` takes them; `first`: the first sheet, for
/// those that name none) on `on` when they are made in place (cells typed into, pasted, filled,
/// merged, moved, given formats; rows and columns sized or hidden): the number to undo them
/// with ([`undo`]) and what they changed. None when they are other edits, made on the file
/// (which tells what cannot be read). An edit refused (an input rule) is an error, having
/// changed nothing.
pub(crate) fn edit(
    on: &mut impl InPlace,
    ops: &str,
    first: Option<&str>,
) -> Result<Option<(u32, Changes)>, JsError> {
    let Some(ops) = serde_json::from_str::<Json>(ops)
        .ok()
        .and_then(|json| ras_workbook::patch::parse_ops(&json, first).ok())
    else {
        return Ok(None);
    };
    if !on.takes(&ops) {
        return Ok(None);
    }
    let (undo, changes) = on.edit(&ops).map_err(err)?;
    Ok(Some((keep_undo(undo), changes)))
}

/// Undoes the edits [`edit`] gave the number `id` for (or makes again those this gave it
/// for): the number to make them again with (to undo them again with), and what changed.
pub(crate) fn undo(on: &mut impl InPlace, id: u32) -> Result<(u32, Changes), JsError> {
    let Some(step) = UNDOS.with(|u| u.borrow_mut().1.remove(&id)) else {
        return Err(err(ras_i18n::trf!(
            "この操作はもう元に戻せません。",
            "This step can no longer be undone."
        )));
    };
    let (again, changes) = on.undo(step);
    Ok((keep_undo(again), changes))
}

/// `more`, what changed after `held`, added to it.
pub(crate) fn merge(held: &mut Changes, more: Changes) {
    // (Only how cells look when it is all that changed, before and now.)
    let empty =
        |c: &Changes| c.cells.is_empty() && c.sized.is_empty() && c.styled.is_empty() && !c.all;
    held.looks = if empty(held) {
        more.looks
    } else if empty(&more) {
        held.looks
    } else {
        held.looks && more.looks
    };
    held.all |= more.all;
    held.cells.extend(more.cells);
    held.written.extend(more.written);
    held.sized.extend(more.sized);
    held.sized.sort_unstable();
    held.sized.dedup();
    for si in more.styled {
        if !held.styled.contains(&si) {
            held.styled.push(si);
        }
    }
}

/// The sheets a page drew of a workbook, and what they were drawn with: the file their
/// drawings (and the workbook's input rules) are read from, the rows and columns, the state of
/// the controls (a program's); and what changed that was not given in part ([`Drawn::patch`]),
/// to give when the workbook is given whole again ([`Drawn::data`]).
pub(crate) struct Drawn {
    pub bytes: Vec<u8>,
    pub key: String,
    /// The rows and columns drawn at most.
    pub limits: (u32, u32),
    pub cache: view::SheetCache,
    pub controls: Option<Json>,
    pub left: Option<Changes>,
    /// The program's workbook written, the objects are drawn from when it edited some (`[edits]`
    /// of the state of the controls: [`view::edited_drawings`]), and those `[edits]`.
    pub edited: Option<(Json, Vec<u8>)>,
}

impl Drawn {
    pub fn new(bytes: &[u8], limits: (u32, u32), controls: Option<&Json>) -> Drawn {
        Drawn {
            bytes: bytes.to_vec(),
            key: drawn_key(limits, controls),
            limits,
            cache: Default::default(),
            controls: None,
            left: None,
            edited: None,
        }
    }

    /// Makes `edited` the file the objects are drawn from with the controls in the state
    /// `controls`: the program's workbook `b` written, when it edited its objects (None: the
    /// file itself).
    fn edit_source(&mut self, b: &mut book::Book, controls: Option<&Json>) {
        let edits = controls
            .and_then(|c| c.get(view::EDITS_KEY))
            .filter(|e| e.as_array().is_some_and(|a| !a.is_empty()));
        let Some(edits) = edits else {
            if self.edited.take().is_some() {
                self.cache.file_changed();
            }
            return;
        };
        if self.edited.as_ref().is_some_and(|(was, _)| was == edits) {
            return;
        }
        let bytes = view::edited_drawings(b, controls).unwrap_or_else(|| self.bytes.clone());
        self.cache.file_changed();
        self.edited = Some((edits.clone(), bytes));
    }

    /// What `changes` changed of the sheets drawn of `b` (to be drawn with `limits`), with the objects of those whose
    /// controls are in another state (`controls`) and of the sheets `objects` drawn again: `{ "sheets": [...] }`, which the
    /// page draws again in part ([`view::patch`]). None when it is to be given the workbook
    /// whole again ([`Drawn::data`]), which then draws what changed.
    pub fn patch(
        &mut self,
        b: &mut book::Book,
        limits: (u32, u32),
        changes: Changes,
        controls: Option<Json>,
        objects: &[String],
    ) -> Result<Option<Json>, JsError> {
        let mut redraw = controls_changed(self.controls.as_ref(), controls.as_ref());
        // (The sheets whose objects are others in the file.)
        redraw.extend(objects.iter().cloned());
        self.edit_source(b, controls.as_ref());
        let source = self.edited.as_ref().map_or(&self.bytes, |(_, b)| b);
        let patch = if self.key == drawn_key(limits, None) {
            view::patch(
                b,
                Some(source),
                Some(self.limits),
                &mut self.cache,
                &changes,
                controls.as_ref(),
                &redraw,
            )
        } else {
            Ok(None)
        };
        // (Drawing calculates: nothing of it is a change to draw.)
        b.take_changes();
        match patch {
            Ok(Some(patch)) => {
                self.controls = controls;
                Ok(Some(patch))
            }
            Ok(None) => {
                self.keep(changes);
                Ok(None)
            }
            Err(e) => {
                self.keep(Changes {
                    all: true,
                    ..Default::default()
                });
                Err(err(e))
            }
        }
    }

    /// The workbook `b` (named `name`) whole, as the page draws it ([`view::live_data`]): the
    /// sheets drawn before that did not change since taken again (`more`: what changed besides
    /// what was not given in part).
    pub fn data(
        &mut self,
        b: &mut book::Book,
        name: &str,
        controls: Option<Json>,
        more: Changes,
    ) -> Result<Json, JsError> {
        self.keep(more);
        let changes = self.left.take().unwrap_or_default();
        self.edit_source(b, controls.as_ref());
        let source = self.edited.as_ref().map_or(&self.bytes, |(_, b)| b);
        let data = view::live_data(
            b,
            name,
            Some(source),
            Some(self.limits),
            controls.as_ref(),
            &mut self.cache,
            &changes,
        );
        // (Drawing calculates: nothing of it is a change to draw.)
        b.take_changes();
        match data {
            Ok(data) => {
                self.controls = controls;
                Ok(data)
            }
            Err(e) => {
                self.left = Some(Changes {
                    all: true,
                    ..Default::default()
                });
                Err(err(e))
            }
        }
    }

    /// The file the sheets are drawn with is `bytes` from now on: `was` with the objects of the
    /// sheets `sheets` edited ([`ras_workbook::patch::live::Live::edit_parts`]).
    pub fn file_edited(&mut self, bytes: &[u8], sheets: &[String]) {
        self.bytes = bytes.to_vec();
        self.edited = None;
        self.cache.file_changed();
        // (With objects now, maybe: not taken again as drawn.)
        for name in sheets {
            self.cache.sheets.remove(name);
        }
    }

    fn keep(&mut self, more: Changes) {
        match &mut self.left {
            Some(left) => merge(left, more),
            None => self.left = Some(more),
        }
    }
}

/// What the sheets kept were drawn with: the rows and columns, the controls, the widths of the
/// fonts' digits the page told.
pub(crate) fn drawn_key(limits: (u32, u32), controls: Option<&Json>) -> String {
    format!(
        "{limits:?}\n{}\n{}",
        controls.map(Json::to_string).unwrap_or_default(),
        FONTS_TOLD.load(std::sync::atomic::Ordering::Relaxed)
    )
}

/// How many times the page told the widths of the fonts' digits ([`crate::set_font_digits`]):
/// a sheet drawn before is not taken again (its pages were worked out without them).
pub(crate) static FONTS_TOLD: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);
