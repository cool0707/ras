//! The workbook a page edits in place (RAS on web), the same whether a program has it open (the
//! macros running: the program's [`crate::Book`]) or not (the page's own workbook kept open,
//! [`Live`]): the edits made on it and undone ([`edit`], [`undo`]), and what the page drew of
//! it, which is given again only in part when it can be ([`Drawn`]).

use ras_workbook::book;
use ras_workbook::book::live::Changes;
use ras_workbook::patch::Op;
use ras_workbook::patch::live::{Editing, Live, Undo};
use ras_workbook::view;
use ras_workbook::{CellRef, RangeRef};
use serde_json::Value as Json;
use wasm_bindgen::JsError;

use crate::{UNDOS, controls_changed, err, keep_undo};

/// A workbook edited in place: its edits ([`Editing`]) made on it as it is.
pub(crate) trait InPlace {
    fn edit(&mut self, ops: &[Op]) -> Result<(Undo, Changes), String>;
    fn undo(&mut self, undo: Undo) -> Result<(Undo, Changes), String>;
}

impl InPlace for Live {
    fn edit(&mut self, ops: &[Op]) -> Result<(Undo, Changes), String> {
        Live::edit(self, ops)
    }
    fn undo(&mut self, undo: Undo) -> Result<(Undo, Changes), String> {
        Live::undo(self, undo)
    }
}

/// The workbook a program has open.
pub(crate) struct Programs<'a> {
    pub book: &'a mut book::Book,
    pub editing: &'a mut Editing,
}

impl InPlace for Programs<'_> {
    fn edit(&mut self, ops: &[Op]) -> Result<(Undo, Changes), String> {
        self.editing.edit(self.book, ops)
    }
    fn undo(&mut self, undo: Undo) -> Result<(Undo, Changes), String> {
        self.editing.undo(self.book, undo)
    }
}

/// The page's edits `ops` (JSON, as `editBook` takes them; `first`: the first sheet, for those
/// that name none). Edits that cannot be read are an error.
pub(crate) fn parse(ops: &str, first: Option<&str>) -> Result<Vec<Op>, JsError> {
    let json: Json = serde_json::from_str(ops).map_err(|e| {
        err(ras_i18n::trf!(
            "編集の JSON を読み取れません: {e}",
            "Cannot read the JSON of the edits: {e}"
        ))
    })?;
    ras_workbook::patch::parse_ops(&json, first).map_err(err)
}

/// Makes the page's edits `ops` ([`parse`]) on `on`: the number to undo them with ([`undo`])
/// and what they changed. An edit refused (an input rule, one that cannot be made) is an
/// error, having changed nothing.
pub(crate) fn edit(on: &mut impl InPlace, ops: &[Op]) -> Result<(u32, Changes), JsError> {
    let (undo, changes) = on.edit(ops).map_err(err)?;
    Ok((keep_undo(undo), changes))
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
    let (again, changes) = on.undo(step).map_err(err)?;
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
    held.names |= more.names;
    held.book |= more.book;
    for (list, more) in [
        (&mut held.objects, more.objects),
        (&mut held.heads, more.heads),
        (&mut held.cond, more.cond),
    ] {
        for si in more {
            if !list.contains(&si) {
                list.push(si);
            }
        }
    }
    // (What changed before cells moved, where they went; then how they moved.)
    held.moved_by(&more.moves);
    held.moves.extend(more.moves);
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

/// The rows of a sheet the page shows with their cells (the others it draws when they are
/// scrolled to): what an edit changed there is given first ([`Drawn::patch_near`]).
pub(crate) struct Near {
    pub sheet: String,
    /// First and last rows (from 0), in their order, apart from one another.
    pub rows: Vec<(u32, u32)>,
}

impl Near {
    /// `{ "sheet": "Sheet1", "rows": [[0, 127], [14976, 15103]] }`, as the page tells it. None
    /// when it is not that.
    pub fn parse(json: &str) -> Option<Near> {
        let v: Json = serde_json::from_str(json).ok()?;
        let mut rows: Vec<(u32, u32)> = Vec::new();
        for r in v.get("rows")?.as_array()? {
            let from = u32::try_from(r.get(0)?.as_u64()?).ok()?;
            let to = u32::try_from(r.get(1)?.as_u64()?).ok()?;
            // (In their order and apart: what is not is left out.)
            if from <= to && rows.last().is_none_or(|(_, end)| *end < from) {
                rows.push((from, to));
            }
        }
        Some(Near {
            sheet: v.get("sheet")?.as_str()?.to_string(),
            rows,
        })
    }
}

/// The cells an edit changed are given in two parts ([`Drawn::patch_near`]) when those far from
/// the rows the page shows are at least as many: fewer are given at once.
const DEFER_FROM: u64 = 4096;

/// Takes out of `changes` the cells that changed far from the rows the page shows (`near`; the
/// cells of the other sheets too), when they are many: those cells, to be given after the ones
/// left in `changes` were drawn. None taken when the cells are not all that changed, or when
/// they are too many to be given in part at all ([`view::PATCH_MOST`]).
fn take_far(b: &book::Book, changes: &mut Changes, near: &Near) -> Vec<(usize, RangeRef)> {
    if changes.all || changes.looks || !changes.moves.is_empty() {
        return Vec::new();
    }
    let count: u64 = changes.cells.iter().map(|(_, r)| r.count()).sum();
    if count < DEFER_FROM || count > view::PATCH_MOST as u64 {
        return Vec::new();
    }
    let shown = (0..b.sheet_count()).find(|si| b.sheet_name(*si) == Some(near.sheet.as_str()));
    let rows = |r: &RangeRef, from: u32, to: u32| {
        RangeRef::new(CellRef::new(from, r.start.col), CellRef::new(to, r.end.col))
    };
    let (mut kept, mut far) = (Vec::new(), Vec::new());
    for (si, r) in &changes.cells {
        if Some(*si) != shown {
            far.push((*si, *r));
            continue;
        }
        // (The rows of the range from `next` on are still to be put on one side.)
        let mut next = Some(r.start.row);
        for &(from, to) in &near.rows {
            let Some(row) = next else {
                break;
            };
            if to < row {
                continue;
            }
            if from > r.end.row {
                break;
            }
            let (from, to) = (from.max(row), to.min(r.end.row));
            if from > row {
                far.push((*si, rows(r, row, from - 1)));
            }
            kept.push((*si, rows(r, from, to)));
            next = (to < r.end.row).then(|| to + 1);
        }
        if let Some(row) = next {
            far.push((*si, rows(r, row, r.end.row)));
        }
    }
    if far.iter().map(|(_, r)| r.count()).sum::<u64>() < DEFER_FROM {
        return Vec::new();
    }
    changes.cells = kept;
    far
}

/// Takes out of `owed` its first ranges, at most `most` cells of them (at least a row), the
/// rows of a range cut where they reach it.
fn owed_part(owed: &mut Vec<(usize, RangeRef)>, most: u64) -> Vec<(usize, RangeRef)> {
    let mut out = Vec::new();
    let mut left = most.max(1);
    while left > 0 && !owed.is_empty() {
        let (si, r) = owed[0];
        if r.count() <= left {
            left -= r.count();
            out.push(owed.remove(0));
            continue;
        }
        let width = u64::from(r.end.col - r.start.col) + 1;
        let rows = u32::try_from((left / width).max(1)).unwrap_or(u32::MAX);
        let to = r.start.row.saturating_add(rows - 1).min(r.end.row);
        out.push((si, RangeRef::new(r.start, CellRef::new(to, r.end.col))));
        if to < r.end.row {
            owed[0].1 = RangeRef::new(CellRef::new(to + 1, r.start.col), r.end);
        } else {
            owed.remove(0);
        }
        break;
    }
    out
}

/// The sheets a page drew of a workbook, and what they were drawn with: the file of the
/// workbook drawn, the rows and columns, the state of the controls (a program's); and what
/// changed that was not given in part ([`Drawn::patch`]), to give when the workbook is given
/// whole again ([`Drawn::data`]).
pub(crate) struct Drawn {
    pub bytes: Vec<u8>,
    pub key: String,
    /// The rows and columns drawn at most.
    pub limits: (u32, u32),
    pub cache: view::SheetCache,
    pub controls: Option<Json>,
    pub left: Option<Changes>,
    /// The cells that changed far from the rows the page shows, which it was not given yet
    /// ([`Drawn::patch_near`]): given when it asks for them, or with what changes next.
    pub owed: Vec<(usize, RangeRef)>,
}

impl Drawn {
    pub fn new(bytes: &[u8], limits: (u32, u32), controls: Option<&Json>) -> Drawn {
        Drawn {
            bytes: bytes.to_vec(),
            key: drawn_key(limits, controls),
            limits,
            // (The cells written as text as they are drawn: the data is written with `text`.)
            cache: view::SheetCache::written(),
            controls: None,
            left: None,
            owed: Vec::new(),
        }
    }

    /// [`Drawn::patch`] of a workbook kept open, the cells that changed far from the rows the
    /// page shows (`near`) left for later when they are many ([`Drawn::owed`]; the patch then
    /// has `"more": true`, and the page asks for them once it has drawn these): what is seen
    /// of an edit that changes tens of thousands of cells is drawn as soon as it is calculated,
    /// as a spreadsheet draws its window. The cells left before are given with these.
    pub fn patch_near(
        &mut self,
        b: &mut book::Book,
        limits: (u32, u32),
        mut changes: Changes,
        near: Option<&Near>,
    ) -> Result<Option<Json>, JsError> {
        match near {
            // (The cells owed stay so, where the edit moved them: the page asks for them once it
            // has drawn these. Those of a large sheet drawn in part, given with the edit, would
            // have it drawn again whole.)
            Some(near) => {
                let mut held = Changes {
                    cells: std::mem::take(&mut self.owed),
                    ..Default::default()
                };
                held.moved_by(&changes.moves);
                self.owed = held.cells;
                self.owed.extend(take_far(b, &mut changes, near));
            }
            None => self.owe(&mut changes),
        }
        match self.patch(b, limits, changes, None, &[]) {
            Ok(Some(mut patch)) => {
                if !self.owed.is_empty() {
                    patch["more"] = true.into();
                }
                Ok(Some(patch))
            }
            // (Given whole: with the cells left.)
            Ok(None) => Ok(None),
            Err(e) => {
                self.owed.clear();
                Err(e)
            }
        }
    }

    /// Of the cells the page was not given yet ([`Drawn::owed`]), at most `most` (rows of them,
    /// in their order), as a patch with `"more": true` when some are left
    /// ([`Drawn::patch`]: None when the page is to be given the workbook whole again).
    pub fn patch_owed(
        &mut self,
        b: &mut book::Book,
        limits: (u32, u32),
        most: u64,
    ) -> Result<Option<Json>, JsError> {
        let cells = owed_part(&mut self.owed, most);
        let changes = Changes {
            cells,
            ..Default::default()
        };
        let controls = self.controls.clone();
        match self.patch(b, limits, changes, controls, &[]) {
            Ok(Some(mut patch)) => {
                if !self.owed.is_empty() {
                    patch["more"] = true.into();
                }
                Ok(Some(patch))
            }
            Ok(None) => Ok(None),
            Err(e) => {
                self.owed.clear();
                Err(e)
            }
        }
    }

    /// Puts the cells the page was not given yet ([`Drawn::owed`]) before `changes`, which
    /// changed after them.
    fn owe(&mut self, changes: &mut Changes) {
        if self.owed.is_empty() {
            return;
        }
        let mut held = Changes {
            cells: std::mem::take(&mut self.owed),
            ..Default::default()
        };
        merge(&mut held, std::mem::take(changes));
        *changes = held;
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
        // (The sheets whose objects are others.)
        redraw.extend(objects.iter().cloned());
        let patch = if self.key == drawn_key(limits, None) {
            view::patch(
                b,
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
        mut more: Changes,
    ) -> Result<Json, JsError> {
        self.owe(&mut more);
        self.keep(more);
        let changes = self.left.take().unwrap_or_default();
        let data = view::live_data(
            b,
            name,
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
