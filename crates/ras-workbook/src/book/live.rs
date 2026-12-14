//! What a page that keeps a workbook open and edits it in place needs of it (RAS on web):
//! which cells an edit changed ([`Book::take_changes`]), and the cells of a range as they were
//! before one, to put them back ([`Book::save_cells`], [`Book::restore_cells`]).

use super::grid::Held;
use super::*;
use umya_spreadsheet::Style;
use umya_spreadsheet::command::{BookPart, Command, SheetPart};

/// What changed in the workbook since it was last asked ([`Book::take_changes`]).
#[derive(Debug, Default)]
pub struct Changes {
    /// The cells written to, and those whose values the calculation changed.
    pub cells: Vec<(usize, RangeRef)>,
    /// Every formula was calculated again (a sheet, a name changed), or something else than
    /// cells changed ([`Book::mark_all`]): any cell may differ.
    pub all: bool,
    /// Of `cells`, those written to (not those the calculation changed), and the ranges noted
    /// ([`Book::mark_changed`]).
    pub written: Vec<(usize, RangeRef)>,
    /// The sheets whose rows or columns were given other sizes (the workbook does not note
    /// them: who gives the sizes tells).
    pub sized: Vec<usize>,
    /// The sheets whose rows or columns were given other formats ([`Book::mark_styled`]).
    pub styled: Vec<usize>,
    /// The cells of `cells` were given other formats and nothing else changed: they hold and
    /// show what they did (no number format is another), and only how they look is drawn again
    /// ([`Book::mark_looks`]).
    pub looks: bool,
    /// The sheets whose objects (shapes, pictures, charts, controls, notes) are others (who
    /// edits them tells).
    pub objects: Vec<usize>,
    /// The sheets whose settings are others (panes, how they are shown, the color of the tab,
    /// the protection, the page setup, the input rules, the conditional formats): what a page
    /// has of them besides their cells (who edits them tells).
    pub heads: Vec<usize>,
    /// Of `heads`, those whose conditional formats are others.
    pub cond: Vec<usize>,
    /// The names of the workbook are others.
    pub names: bool,
    /// The protection of the workbook is another.
    pub book: bool,
    /// Cells inserted and deleted, rows (columns) sorted, in the order they were: the cells
    /// moved as they tell, and `cells` are where the cells are after all of them
    /// ([`Book::take_changes`]).
    pub moves: Vec<Moved>,
}

/// Cells that moved in a sheet: a page that has them moves them as they moved
/// ([`Changes::moves`]), instead of taking the sheet again.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Moved {
    Shift(Shift),
    Order(Order),
}

/// Rows (or columns) of a range given the cells of others ([`Book::sort`]).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Order {
    pub sheet: usize,
    pub range: RangeRef,
    /// Columns, not rows.
    pub across: bool,
    /// Each line (of the sheet) of the range given the cells of another, `(to, from)`: None,
    /// emptied. The others keep theirs.
    pub lines: Vec<(u32, Option<u32>)>,
}

impl Order {
    /// The order that puts the lines back (None: some were emptied).
    pub fn back(&self) -> Option<Order> {
        let lines = self
            .lines
            .iter()
            .map(|(to, from)| from.map(|f| (f, Some(*to))))
            .collect::<Option<Vec<_>>>()?;
        Some(Order {
            lines,
            ..self.clone()
        })
    }
}

impl Changes {
    /// The cells told moved as `moves` moved them (in their order; [`Changes::moves`]), before
    /// what changes after them is added.
    pub fn moved_by(&mut self, moves: &[Moved]) {
        for m in moves {
            let si = m.sheet();
            for list in [&mut self.cells, &mut self.written] {
                list.retain_mut(|(s, r)| {
                    if *s != si {
                        return true;
                    }
                    match m.cover(*r) {
                        Some(to) => {
                            *r = to;
                            true
                        }
                        None => false,
                    }
                });
            }
        }
    }
}

impl Moved {
    pub fn sheet(&self) -> usize {
        match self {
            Moved::Shift(s) => s.sheet,
            Moved::Order(o) => o.sheet,
        }
    }

    /// Where it moves each cell of the sheet (None: it goes).
    pub fn mover(&self) -> Box<dyn Fn(CellRef) -> Option<CellRef> + '_> {
        match self {
            Moved::Shift(s) => Box::new(|c| s.moved(c)),
            Moved::Order(o) => {
                let from: HashMap<u32, u32> = o
                    .lines
                    .iter()
                    .filter_map(|(to, from)| Some(((*from)?, *to)))
                    .collect();
                let lines: HashSet<u32> = o.lines.iter().map(|(to, _)| *to).collect();
                Box::new(move |c: CellRef| {
                    if !o.range.contains(c) {
                        return Some(c);
                    }
                    let line = if o.across { c.col } else { c.row };
                    match from.get(&line) {
                        Some(to) if o.across => Some(CellRef::new(c.row, *to)),
                        Some(to) => Some(CellRef::new(*to, c.col)),
                        None if lines.contains(&line) => None,
                        None => Some(c),
                    }
                })
            }
        }
    }

    /// A range that holds where the cells of `r` (of its sheet) are after it: None when they
    /// are all gone.
    pub fn cover(&self, r: RangeRef) -> Option<RangeRef> {
        match self {
            Moved::Shift(s) => {
                let (lo, hi, a, b, end) = if s.rows {
                    (
                        r.start.row,
                        r.end.row,
                        r.start.col,
                        r.end.col,
                        super::MAX_ROWS,
                    )
                } else {
                    (
                        r.start.col,
                        r.end.col,
                        r.start.row,
                        r.end.row,
                        super::MAX_COLS,
                    )
                };
                if hi < s.at {
                    return Some(r);
                }
                // (Of the band only: the others stay where they are.)
                let (whole, none) = match s.band {
                    None => (true, false),
                    Some((x, y)) => (x <= a && b <= y, b < x || a > y),
                };
                if none {
                    return Some(r);
                }
                let moved = if s.insert {
                    let lo = if lo >= s.at { lo + s.count } else { lo };
                    Some((lo.min(end - 1), (hi + s.count).min(end - 1)))
                } else {
                    let gone = s.at + s.count;
                    let lo = if lo < s.at {
                        lo
                    } else {
                        lo.max(gone) - s.count
                    };
                    let hi = if hi >= gone {
                        Some(hi - s.count)
                    } else {
                        s.at.checked_sub(1)
                    };
                    hi.filter(|hi| *hi >= lo).map(|hi| (lo, hi))
                };
                let (lo, hi) = match (moved, whole) {
                    (moved, true) => moved?,
                    (Some((x, y)), false) => (x.min(lo), y.max(hi)),
                    (None, false) => (lo, hi),
                };
                Some(if s.rows {
                    RangeRef::new(CellRef::new(lo, a), CellRef::new(hi, b))
                } else {
                    RangeRef::new(CellRef::new(a, lo), CellRef::new(b, hi))
                })
            }
            Moved::Order(o) => Some(if r.intersects(&o.range) {
                RangeRef::new(
                    CellRef::new(
                        r.start.row.min(o.range.start.row),
                        r.start.col.min(o.range.start.col),
                    ),
                    CellRef::new(
                        r.end.row.max(o.range.end.row),
                        r.end.col.max(o.range.end.col),
                    ),
                )
            } else {
                r
            }),
        }
    }

    /// Whether the cells it moves may no longer be in the order of their rows.
    pub fn reorders(&self) -> bool {
        match self {
            Moved::Shift(s) => s.rows && s.band.is_some(),
            Moved::Order(_) => true,
        }
    }

    /// As a page takes it: a [`Shift`] as `{ rows, at, count, insert, band }` (`band`:
    /// `[first, last]` or null), an [`Order`] as `{ order: [[to, from], ...], range: [first row,
    /// first column, last row, last column], across }` (`from` null: emptied).
    pub fn json(&self) -> serde_json::Value {
        match self {
            Moved::Shift(s) => serde_json::json!({
                "rows": s.rows,
                "at": s.at,
                "count": s.count,
                "insert": s.insert,
                "band": s.band.map(|(a, b)| vec![a, b]),
            }),
            Moved::Order(o) => serde_json::json!({
                "order": o.lines,
                "range": [o.range.start.row, o.range.start.col, o.range.end.row, o.range.end.col],
                "across": o.across,
            }),
        }
    }

    /// What [`Moved::json`] gives, read back (of no sheet: 0).
    pub fn of_json(j: &serde_json::Value) -> Option<Moved> {
        let n = |v: &serde_json::Value| v.as_u64().map(|n| n as u32);
        if let Some(lines) = j.get("order").and_then(|l| l.as_array()) {
            let r = j["range"].as_array()?;
            return Some(Moved::Order(Order {
                sheet: 0,
                range: RangeRef::new(
                    CellRef::new(n(&r[0])?, n(&r[1])?),
                    CellRef::new(n(&r[2])?, n(&r[3])?),
                ),
                across: j["across"].as_bool()?,
                lines: lines
                    .iter()
                    .map(|l| Some((n(&l[0])?, n(&l[1]))))
                    .collect::<Option<Vec<_>>>()?,
            }));
        }
        Some(Moved::Shift(Shift {
            sheet: 0,
            rows: j["rows"].as_bool()?,
            at: n(&j["at"])?,
            count: n(&j["count"])?,
            insert: j["insert"].as_bool()?,
            band: j["band"]
                .as_array()
                .and_then(|b| Some((n(&b[0])?, n(&b[1])?))),
        }))
    }
}

/// Cells inserted or deleted in a sheet (rows, columns, or the cells of some of its columns or
/// rows), told while the cells that change are listed: a page that has the cells moves them as
/// they moved ([`Changes::shifts`]), instead of taking the sheet again.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Shift {
    pub sheet: usize,
    /// The cells move down or up (else right or left).
    pub rows: bool,
    /// The first row (column) inserted or deleted, and how many.
    pub at: u32,
    pub count: u32,
    pub insert: bool,
    /// The columns (of the cells that move down or up; else the rows) that move: None, all.
    pub band: Option<(u32, u32)>,
}

impl Shift {
    /// Where the cell at `c` of the sheet is after it (None: deleted, or pushed off the sheet).
    pub fn moved(&self, c: CellRef) -> Option<CellRef> {
        let (along, across, end) = if self.rows {
            (c.row, c.col, super::MAX_ROWS)
        } else {
            (c.col, c.row, super::MAX_COLS)
        };
        if along < self.at || self.band.is_some_and(|(a, b)| across < a || across > b) {
            return Some(c);
        }
        let to = if self.insert {
            Some(along + self.count).filter(|to| *to < end)?
        } else if along < self.at + self.count {
            return None;
        } else {
            along - self.count
        };
        Some(if self.rows {
            CellRef::new(to, c.col)
        } else {
            CellRef::new(c.row, to)
        })
    }
}

/// The sizes of the columns of a sheet, or of some of its rows, as they were
/// ([`Book::save_lines`]).
pub struct SavedLines {
    si: usize,
    /// Every column the sheet gives a size (None: rows).
    columns: Option<Vec<umya_spreadsheet::Column>>,
    /// The rows (1-based), with what the sheet has of each (None: nothing).
    rows: Vec<(u32, Option<Box<umya_spreadsheet::Row>>)>,
}

impl SavedLines {
    pub fn sheet(&self) -> usize {
        self.si
    }
}

/// The formulas whose references an edit changed (cells moved), and the names, as they were
/// ([`Book::keep_refs`]).
#[derive(Default)]
pub struct SavedFormulas {
    pub(crate) cells: Vec<(usize, CellRef, Option<Arc<gm::Formula>>)>,
    /// The names, when they changed.
    pub(crate) names: Option<Vec<gm::DefinedName>>,
}

/// Every row and column of a sheet as it was ([`Book::save_sheet_lines`]): their sizes, those
/// hidden, their groups, and the sizes the sheet gives the others.
pub struct SavedSheetLines {
    si: usize,
    file_rows: Vec<(u32, Box<umya_spreadsheet::Row>)>,
    file_cols: Vec<umya_spreadsheet::Column>,
    format: umya_spreadsheet::SheetFormatProperties,
}

impl SavedSheetLines {
    pub fn sheet(&self) -> usize {
        self.si
    }
}

/// The filter of a sheet as it was ([`Book::save_filter`]): its range and what its columns
/// filter by (the rows it hides are among the sizes of the rows, [`Book::save_lines`]).
pub struct SavedFilter {
    si: usize,
    filter: Option<gm::AutoFilter>,
}

/// The merged cells of a sheet as they were ([`Book::save_merges`]).
pub struct SavedMerges {
    si: usize,
    file: Vec<umya_spreadsheet::Range>,
}

/// The formats of the cells of a range as they were ([`Book::save_styles`]).
pub struct SavedStyles {
    si: usize,
    range: RangeRef,
    /// The formats, each once.
    styles: Vec<Style>,
    /// The cells the sheet had there (in the order of their rows), with the number of their
    /// format in `styles`.
    cells: Vec<(CellRef, u32)>,
}

impl SavedStyles {
    /// The sheet and the range.
    pub fn at(&self) -> (usize, RangeRef) {
        (self.si, self.range)
    }
}

/// The cells of a range as they were ([`Book::save_cells`]): their contents and their formats.
pub struct Saved {
    si: usize,
    range: RangeRef,
    model: Vec<(CellRef, Held)>,
    file: Vec<(CellRef, Cell)>,
}

/// `r` and the cells around it: those drawn again when the formats of the cells of `r` change
/// (the cells next to them draw the borders between them).
pub fn around(r: RangeRef) -> RangeRef {
    RangeRef::new(
        CellRef::new(r.start.row.saturating_sub(1), r.start.col.saturating_sub(1)),
        CellRef::new(
            r.end.row.saturating_add(1).min(super::MAX_ROWS - 1),
            r.end.col.saturating_add(1).min(super::MAX_COLS - 1),
        ),
    )
}

impl Saved {
    /// The sheet and the range.
    pub fn at(&self) -> (usize, RangeRef) {
        (self.si, self.range)
    }
}

impl Book {
    /// From now on the cells that change are listed for [`Book::take_changes`].
    pub fn track_changes(&mut self) {
        if self.touched.is_none() {
            self.touched = Some(Vec::new());
            self.all_changed = false;
        }
        if self.calc.changes.is_none() {
            self.calc.changes = Some(Vec::new());
        }
    }

    /// The cells listed as changed so far (of the sheet of `m`) moved as `m` moves them: those
    /// it deletes are no longer listed. (A range partly in the lines an order moves is listed
    /// with all of them.)
    pub(super) fn move_noted(&mut self, m: &Moved) {
        let si = m.sheet();
        let mover = m.mover();
        if let Some(t) = &mut self.touched {
            t.retain_mut(|(s, at)| {
                if *s != si {
                    return true;
                }
                match mover(*at) {
                    Some(to) => {
                        *at = to;
                        true
                    }
                    None => false,
                }
            });
        }
        let range = |r: &mut RangeRef| -> bool {
            match m.cover(*r) {
                Some(to) => {
                    *r = to;
                    true
                }
                None => false,
            }
        };
        self.marked.retain_mut(|(s, r)| *s != si || range(r));
        if let Some(log) = &mut self.calc.changes {
            log.retain_mut(|(s, r)| *s != si || range(r));
        }
    }

    /// Whether the cells that change are listed ([`Book::track_changes`]).
    pub fn tracks_changes(&self) -> bool {
        self.touched.is_some()
    }

    /// The cells that change are no longer listed.
    pub fn untrack_changes(&mut self) {
        self.touched = None;
        self.marked.clear();
        self.marked_looks = 0;
        self.marked_styled.clear();
        self.shifted.clear();
        self.calc.changes = None;
    }

    /// Notes that the cells of `r` changed otherwise than by what they hold (their formats),
    /// for [`Book::take_changes`] to list them: what the workbook does not note itself.
    pub fn mark_changed(&mut self, si: usize, r: RangeRef) {
        if self.touched.is_some() {
            self.marked.push((si, r));
        }
    }

    /// [`Book::mark_changed`] of cells given formats that leave what they hold and show as it
    /// is: when nothing else changed, [`Book::take_changes`] tells so ([`Changes::looks`]).
    pub fn mark_looks(&mut self, si: usize, r: RangeRef) {
        if self.touched.is_some() {
            self.marked.push((si, r));
            self.marked_looks += 1;
        }
    }

    /// Notes that rows or columns of the sheet were given other formats ([`Changes::styled`]).
    pub fn mark_styled(&mut self, si: usize) {
        if self.touched.is_some() && !self.marked_styled.contains(&si) {
            self.marked_styled.push(si);
        }
    }

    /// Notes that something else than cells changed (a sheet, the sizes of rows, a table…):
    /// [`Book::take_changes`] tells that any cell may differ.
    pub fn mark_all(&mut self) {
        if self.touched.is_some() {
            self.all_changed = true;
        }
    }

    /// The cells that changed since this was last asked (since [`Book::track_changes`]): those
    /// written to and those the calculation gave other values. What else an edit changes
    /// (formats, sizes, sheets) is not told.
    pub fn take_changes(&mut self) -> Changes {
        self.flush();
        let mut cells: Vec<(usize, RangeRef)> = self
            .touched
            .as_mut()
            .map(std::mem::take)
            .unwrap_or_default()
            .into_iter()
            .map(|(si, at)| (si, RangeRef::cell(at)))
            .collect();
        cells.append(&mut self.marked);
        let written = cells.clone();
        if let Some(log) = &mut self.calc.changes {
            cells.append(log);
        }
        // (Only how cells look: every range listed is one noted so.)
        let looks = std::mem::take(&mut self.marked_looks);
        Changes {
            looks: looks > 0 && looks == cells.len(),
            cells,
            all: std::mem::take(&mut self.all_changed),
            written,
            sized: Vec::new(),
            styled: std::mem::take(&mut self.marked_styled),
            moves: std::mem::take(&mut self.shifted),
            ..Default::default()
        }
    }

    /// Whether one of the rows `lo..=hi` (`columns`: of the columns) of the sheet is hidden.
    pub fn lines_hidden(&self, si: usize, columns: bool, lo: u32, hi: u32) -> bool {
        !self.hidden_lines(si, columns, lo, hi).is_empty()
    }

    /// The sizes of the columns of the sheet (`columns`), or of its rows `rows` (0-based), as
    /// they are now, for [`Book::restore_lines`] to put them back after they were given others.
    pub fn save_lines(&self, si: usize, columns: bool, rows: &[u32]) -> SavedLines {
        let ws = self.file.sheet(si).ok();
        SavedLines {
            si,
            columns: columns.then(|| {
                ws.map(|ws| ws.column_dimensions().into_iter().cloned().collect())
                    .unwrap_or_default()
            }),
            rows: if columns {
                Vec::new()
            } else {
                let map = ws.map(|ws| ws.row_dimensions_to_hashmap());
                rows.iter()
                    .map(|r| (r + 1, map.and_then(|m| m.get(&(r + 1)).cloned())))
                    .collect()
            },
        }
    }

    /// Puts the sizes back as [`Book::save_lines`] took them: what puts them back again as they
    /// were just before.
    pub fn restore_lines(&mut self, saved: SavedLines) -> SavedLines {
        let rows: Vec<u32> = saved.rows.iter().map(|(r, _)| r - 1).collect();
        let now = self.save_lines(saved.si, saved.columns.is_some(), &rows);
        // The lines hidden now, to tell whether others are once they are put back.
        let (si, columns) = (saved.si, saved.columns.is_some());
        let hidden = |b: &Book| -> Vec<u32> {
            if columns {
                b.hidden_lines(si, true, 0, u32::MAX)
            } else {
                rows.iter()
                    .copied()
                    .filter(|r| b.about().row_hidden(si, *r))
                    .collect()
            }
        };
        let was = hidden(self);
        if let Ok(ws) = self.file.sheet_mut(saved.si) {
            if let Some(columns) = saved.columns {
                ws.set_column_dimensions(columns);
            }
            let map = ws.row_dimensions_to_hashmap_mut();
            for (r, row) in saved.rows {
                match row {
                    Some(row) => {
                        map.insert(r, row);
                    }
                    None => {
                        map.remove(&r);
                    }
                }
            }
        }
        if hidden(self) != was {
            // (What SUBTOTAL leaves out is calculated again.)
            self.rebuild_values();
        }
        now
    }

    /// Every row and column of the sheet as it is now (sizes, hidden, groups), for
    /// [`Book::restore_sheet_lines`] to put them back after an edit that may change any of
    /// them (a group made, folded or unfolded, the standard width, rows or columns fitted).
    pub fn save_sheet_lines(&self, si: usize) -> SavedSheetLines {
        let ws = self.file.sheet(si).ok();
        SavedSheetLines {
            si,
            file_rows: ws
                .map(|ws| {
                    ws.row_dimensions_to_hashmap()
                        .iter()
                        .map(|(r, row)| (*r, row.clone()))
                        .collect()
                })
                .unwrap_or_default(),
            file_cols: ws
                .map(|ws| ws.column_dimensions().into_iter().cloned().collect())
                .unwrap_or_default(),
            format: ws
                .map(|ws| ws.sheet_format_properties().clone())
                .unwrap_or_default(),
        }
    }

    /// Puts every row and column back as [`Book::save_sheet_lines`] took them: what puts them
    /// back again as they were just before.
    pub fn restore_sheet_lines(&mut self, saved: SavedSheetLines) -> SavedSheetLines {
        let now = self.save_sheet_lines(saved.si);
        let SavedSheetLines {
            si,
            file_rows,
            file_cols,
            format,
        } = saved;
        let hidden = |b: &Book| {
            (
                b.hidden_lines(si, false, 0, u32::MAX),
                b.hidden_lines(si, true, 0, u32::MAX),
            )
        };
        let was = hidden(self);
        if let Ok(ws) = self.file.sheet_mut(si) {
            ws.set_column_dimensions(file_cols);
            let map = ws.row_dimensions_to_hashmap_mut();
            map.clear();
            map.extend(file_rows);
            *ws.sheet_format_properties_mut() = format;
        }
        if hidden(self) != was {
            // (What SUBTOTAL leaves out is calculated again.)
            self.rebuild_values();
        }
        now
    }

    /// The filter of the sheet as it is now, for [`Book::restore_filter`] to put it back.
    pub fn save_filter(&self, si: usize) -> SavedFilter {
        SavedFilter {
            si,
            filter: self.filter(si),
        }
    }

    /// Puts the filter back as [`Book::save_filter`] took it (the rows it hid are put back
    /// with their sizes, [`Book::restore_lines`]): what puts it back again as it was just
    /// before.
    pub fn restore_filter(&mut self, saved: SavedFilter) -> SavedFilter {
        let now = self.save_filter(saved.si);
        self.put_filter(saved.si, saved.filter);
        now
    }

    /// The rows the filter of the sheet may hide: those of its range under its headings, as
    /// far as the sheet is used.
    pub fn filter_rows(&mut self, si: usize) -> Vec<u32> {
        let Some((range, _)) = self.auto_filter(si) else {
            return Vec::new();
        };
        let last = self
            .used_range(si)
            .map_or(range.start.row, |u| u.end.row)
            .max(
                // (And the rows hidden below what is used, which it shows again.)
                self.hidden_lines(si, false, 0, range.end.row)
                    .last()
                    .copied()
                    .unwrap_or(0),
            )
            .min(range.end.row);
        (range.start.row + 1..=last).collect()
    }

    /// From now on the formulas whose references an edit changes are kept as they were, until
    /// [`Book::take_refs`] gives them.
    pub fn keep_refs(&mut self) {
        self.refs_kept = Some(SavedFormulas::default());
    }

    /// The formulas whose references were changed since [`Book::keep_refs`], as they were: no
    /// longer kept from then on.
    pub fn take_refs(&mut self) -> SavedFormulas {
        self.refs_kept.take().unwrap_or_default()
    }

    /// Puts the formulas back as [`Book::take_refs`] gave them (those of cells there are, the
    /// names): what puts them back again as they were just before.
    pub fn restore_refs(&mut self, saved: SavedFormulas) -> SavedFormulas {
        let mut before = SavedFormulas::default();
        for (si, at, f) in saved.cells.into_iter().rev() {
            let Some(now) = self.replace_formula(si, at, f) else {
                continue;
            };
            before.cells.push((si, at, now));
            self.pending.push((si, at));
            if let Some(t) = &mut self.touched {
                t.push((si, at));
            }
        }
        before.cells.reverse();
        if let Some(names) = saved.names {
            before.names = Some(self.defined());
            self.set_defined(names);
            self.names = Names::default();
            // (While the cells that change are listed: those whose values change.)
            match self.touched.is_some() {
                true => self.rebuild_values(),
                false => self.rebuild_all(),
            }
        }
        before
    }

    /// The cells of the file in `r` (those it has).
    pub(super) fn file_cells_in(&self, si: usize, r: RangeRef) -> Vec<CellRef> {
        let Ok(ws) = self.file.sheet(si) else {
            return Vec::new();
        };
        if r.count() <= 4096 {
            r.iter()
                .filter(|at| ws.cell(coord(*at)).is_some())
                .collect()
        } else {
            ws.cells()
                .map(|(col, row, _)| at_of(col, row))
                .filter(|at| r.contains(*at))
                .collect()
        }
    }

    /// How many cells an edit of the formats of `r` writes to: every cell of a range, and of
    /// whole rows or columns those within the cells used (the others have the format of their
    /// row or column).
    pub fn styled_cells(&mut self, si: usize, r: RangeRef) -> u64 {
        if r.is_full_cols() || r.is_full_rows() {
            self.used_range(si)
                .and_then(|u| u.intersection(&r))
                .map_or(0, |x| x.count())
        } else {
            r.count()
        }
    }

    /// The formats of the cells of `r` as they are now (of the cells the sheet has there), for
    /// [`Book::restore_styles`] to put them back after they were given others: what an edit of
    /// the formats changes of the cells, which keep what they hold.
    pub fn save_styles(&self, si: usize, r: RangeRef) -> SavedStyles {
        let mut out = SavedStyles {
            si,
            range: r,
            styles: Vec::new(),
            cells: Vec::new(),
        };
        let Ok(ws) = self.file.sheet(si) else {
            return out;
        };
        let mut at: Vec<CellRef> = self.file_cells_in(si, r);
        at.sort_by_key(|at| (at.row, at.col));
        out.cells.reserve(at.len());
        // (Most cells share a few formats: the one of the cell before, or one of the first.)
        let mut last: Option<u32> = None;
        for at in at {
            let Some(cell) = ws.cell(coord(at)) else {
                continue;
            };
            let style = cell.style();
            let i = match last.filter(|i| out.styles[*i as usize] == *style) {
                Some(i) => i,
                None => match out.styles.iter().take(64).position(|s| s == style) {
                    Some(i) => i as u32,
                    None => {
                        out.styles.push(style.clone());
                        out.styles.len() as u32 - 1
                    }
                },
            };
            last = Some(i);
            out.cells.push((at, i));
        }
        out
    }

    /// Puts the formats of the cells of a range back as [`Book::save_styles`] took them: a
    /// cell the sheet did not have then, and that holds nothing, is no longer one of its cells
    /// (it was made to keep a format). Gives the formats as they were just before, to put
    /// those back in turn (redo). The rows and columns are given their formats back first
    /// ([`Book::restore_lines`]).
    pub fn restore_styles(&mut self, saved: SavedStyles) -> SavedStyles {
        let before = self.save_styles(saved.si, saved.range);
        let SavedStyles {
            si,
            range: _,
            styles,
            cells,
        } = saved;
        let Ok(ws) = self.file.sheet_mut(si) else {
            return before;
        };
        let plain = Style::default();
        let was: HashMap<CellRef, u32> = cells.iter().copied().collect();
        for (at, _) in &before.cells {
            if was.contains_key(at) {
                continue;
            }
            let holds = ws.cell(coord(*at)).is_some_and(|c| {
                !matches!(c.raw_value(), CellRawValue::Empty) || c.formula_obj().is_some()
            });
            if !holds {
                ws.remove_cell(coord(*at));
                continue;
            }
            // (A cell written since: the format of its row or column, as a cell typed into
            // has.)
            let line = ws
                .row_dimension(at.row + 1)
                .map(|r| r.style())
                .filter(|s| **s != plain)
                .or_else(|| ws.column_dimension_by_number(at.col + 1).map(|c| c.style()))
                .cloned()
                .unwrap_or_default();
            ws.cell_mut(coord(*at)).set_style(line);
        }
        for (at, i) in cells {
            let style = &styles[i as usize];
            let cell = ws.cell_mut(coord(at));
            if cell.style() != style {
                cell.set_style(style.clone());
            }
        }
        before
    }

    /// The cells of `r` as they are now, for [`Book::restore_cells`] to put them back after
    /// they were written to (values, formulas, texts with formats of their own, and the formats
    /// of the cells: what typing into a cell or clearing it changes).
    pub fn save_cells(&self, si: usize, r: RangeRef) -> Saved {
        let model = self.stored_in(si, r);
        let file = match self.file.sheet(si) {
            Ok(ws) => self
                .file_cells_in(si, r)
                .into_iter()
                .filter_map(|at| ws.cell(coord(at)).map(|c| (at, c.clone())))
                .collect(),
            Err(_) => Vec::new(),
        };
        Saved {
            si,
            range: r,
            model,
            file,
        }
    }

    /// The merged cells of a sheet as they are now, to put them back ([`Book::restore_merges`])
    /// after an edit that may merge cells or take merged cells apart (cells pasted, formats
    /// cleared).
    pub fn save_merges(&self, si: usize) -> SavedMerges {
        SavedMerges {
            si,
            file: self
                .file
                .sheet(si)
                .map(|ws| ws.merge_cells().to_vec())
                .unwrap_or_default(),
        }
    }

    /// Puts the merged cells of a sheet back as [`Book::save_merges`] took them. Gives them as
    /// they were just before, to put those back in turn (redo).
    pub fn restore_merges(&mut self, saved: SavedMerges) -> SavedMerges {
        let before = self.save_merges(saved.si);
        let SavedMerges { si, file } = saved;
        if let Ok(ws) = self.file.sheet_mut(si) {
            *ws.merge_cells_mut() = file;
        }
        before
    }

    /// Puts the cells of a range back as [`Book::save_cells`] took them (the formulas are
    /// calculated again, as after any change of the cells). Gives the cells as they were just
    /// before, to put those back in turn (redo).
    pub fn restore_cells(&mut self, saved: Saved) -> Saved {
        let before = self.save_cells(saved.si, saved.range);
        let Saved {
            si,
            range,
            model,
            file,
        } = saved;
        let mut written: Vec<CellRef> = Vec::new();
        let mut drawn: Vec<CellRef> = self.file_cells_in(si, range);
        for at in self.stored_at(si, range) {
            written.push(at);
        }
        // (The cells of the file hold what was stored: values, and formulas as parsed.)
        if let Ok(ws) = self.file.sheet_mut(si) {
            for at in &drawn {
                ws.remove_cell(coord(*at));
            }
            for (at, c) in file {
                drawn.push(at);
                ws.set_cell(coord(at), c);
            }
        }
        for (at, _) in model {
            written.push(at);
        }
        written.sort_by_key(|at| (at.row, at.col));
        written.dedup();
        for at in &written {
            self.pending.push((si, *at));
        }
        // (The cells whose formats only differ are drawn again too.)
        if let Some(t) = &mut self.touched {
            t.extend(written.into_iter().chain(drawn).map(|at| (si, at)));
        }
        before
    }
}

impl Book {
    /// From now on the cells the edits of objects write (those linked to controls) are kept as
    /// they were, until [`Book::take_kept_cells`] gives them.
    pub fn keep_cells(&mut self) {
        self.cells_kept = Some(Vec::new());
    }

    /// The cells written since [`Book::keep_cells`], as they were: no longer kept from then on.
    pub fn take_kept_cells(&mut self) -> Vec<Saved> {
        self.cells_kept.take().unwrap_or_default()
    }

    /// The command (spreadsheet-core's, [`umya_spreadsheet::command`]) that puts the sheet `si`
    /// back once it is removed, with what referred to it ([`Book::delete_sheet`] removes it):
    /// taken with the formulas as they are now.
    pub fn sheet_removal_undo(&mut self, si: usize) -> Result<Command> {
        self.check_sheet(si)?;
        self.flush();
        self.store();
        self.file.sheet_removal_undo(si).map_err(|e| e.to_string())
    }

    /// Runs the command `cmd` (spreadsheet-core's: parts of sheets and of the workbook, cells,
    /// sheets put back as they were) on the workbook: the command that puts back what it
    /// replaced. What the workbook keeps beside its file follows it (the ids of the sheets put
    /// in and taken out, the formulas and the names read again when it puts them, the links to
    /// other workbooks), and what it changed is noted ([`Book::take_changes`]).
    pub fn run_command(&mut self, cmd: Command) -> Result<Command> {
        // (The sheets put in and taken out, in the order the command does it.)
        fn moves(c: &Command, out: &mut Vec<(bool, usize)>) {
            match c {
                Command::InsertSheet { at, .. } => out.push((true, *at)),
                Command::TakeSheet { at, .. } => out.push((false, *at)),
                Command::Group(list) => list.iter().for_each(|c| moves(c, out)),
                _ => {}
            }
        }
        let mut moved = Vec::new();
        moves(&cmd, &mut moved);
        let cells = cmd.sheets_with_cells();
        let names = cmd.puts_book(BookPart::Names);
        let links = cmd.puts_book(BookPart::Kept);
        let tables = cmd.sheets_with(SheetPart::Tables);
        let drawn = cmd.sheets_with(SheetPart::Drawing);
        let mut styled = cmd.sheets_with(SheetPart::Conditional);
        styled.extend(cmd.sheets_with(SheetPart::Merges));
        styled.extend(tables.iter().copied());
        let filtered = cmd.sheets_with(SheetPart::Filter);
        // (The tables as they were: their cells are drawn again, where they were and are.)
        let tables_were: Vec<(usize, RangeRef)> = tables
            .iter()
            .flat_map(|si| self.table_ranges(*si).map(move |t| (*si, t)))
            .collect();
        let back = self.file.run(cmd).map_err(|e| e.to_string())?;
        for (insert, at) in &moved {
            if *insert {
                self.sheets.insert(*at, beside::Beside::new());
            } else if *at < self.sheets.len() {
                self.sheets.remove(*at);
            }
        }
        if links {
            self.links_read_again();
        }
        let read_again = names || !tables.is_empty();
        if !moved.is_empty() || !cells.is_empty() || links || (read_again && self.touched.is_none())
        {
            // (What the formulas read is read again: every cell may show something else.)
            self.formulas_rewritten();
            self.pending.clear();
            self.mark_all();
        } else if read_again {
            // Only the names and the tables (put back with cells inserted or deleted taken
            // back): what the formulas read is read again, and the cells whose values change
            // are listed, with those of the tables (their styles), where they were and are.
            self.share_again();
            self.names = Names::default();
            self.pending.clear();
            self.rebuild_values();
            let now: Vec<(usize, RangeRef)> = tables
                .iter()
                .flat_map(|si| self.table_ranges(*si).map(move |t| (*si, t)))
                .collect();
            for (si, t) in tables_were.into_iter().chain(now) {
                self.mark_changed(si, t);
            }
        } else if !filtered.is_empty() {
            self.rebuild_values();
        }
        for si in drawn {
            self.objects_changed(si);
        }
        styled.sort_unstable();
        styled.dedup();
        for si in styled {
            self.mark_styled(si);
        }
        Ok(back)
    }
}
