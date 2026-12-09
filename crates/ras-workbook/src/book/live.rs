//! What a page that keeps a workbook open and edits it in place needs of it (RAS on web):
//! which cells an edit changed ([`Book::take_changes`]), and the cells of a range as they were
//! before one, to put them back ([`Book::save_cells`], [`Book::restore_cells`]).

use super::*;
use umya_spreadsheet::Style;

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
}

/// The sizes of the columns of a sheet, or of some of its rows, as they were
/// ([`Book::save_lines`]).
pub struct SavedLines {
    si: usize,
    /// Every column the sheet gives a size (None: rows).
    columns: Option<Vec<umya_spreadsheet::Column>>,
    /// The rows (1-based), with what the sheet has of each (None: nothing).
    rows: Vec<(u32, Option<Box<umya_spreadsheet::Row>>)>,
    /// What the workbook calculated has of them (hidden or not): every column, or the rows
    /// (0-based).
    lines: Vec<(u32, Option<gm::LineInfo>)>,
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
    rows: std::collections::BTreeMap<u32, gm::LineInfo>,
    cols: std::collections::BTreeMap<u32, gm::LineInfo>,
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
    model: Vec<RangeRef>,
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
    model: Vec<(CellRef, gm::Cell)>,
    file: Vec<Cell>,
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

    /// The cells that change are no longer listed.
    pub fn untrack_changes(&mut self) {
        self.touched = None;
        self.marked.clear();
        self.marked_looks = 0;
        self.marked_styled.clear();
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
        }
    }

    /// Whether one of the rows `lo..=hi` (`columns`: of the columns) of the sheet is hidden.
    pub fn lines_hidden(&self, si: usize, columns: bool, lo: u32, hi: u32) -> bool {
        self.model.sheet(si).is_some_and(|sh| {
            let lines = if columns { &sh.cols } else { &sh.rows };
            lines.range(lo..=hi).any(|(_, l)| l.hidden)
        })
    }

    /// The sizes of the columns of the sheet (`columns`), or of its rows `rows` (0-based), as
    /// they are now, for [`Book::restore_lines`] to put them back after they were given others.
    pub fn save_lines(&self, si: usize, columns: bool, rows: &[u32]) -> SavedLines {
        let ws = self.file.sheet(si).ok();
        let lines = match self.model.sheet(si) {
            Some(sh) if columns => sh.cols.iter().map(|(i, l)| (*i, Some(*l))).collect(),
            Some(sh) => rows.iter().map(|r| (*r, sh.rows.get(r).copied())).collect(),
            None => Vec::new(),
        };
        SavedLines {
            lines,
            si,
            columns: columns.then(|| {
                ws.map(|ws| ws.column_dimensions().to_vec())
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
        // The lines hidden as they were (what SUBTOTAL leaves out is calculated again).
        if let Some(sh) = self.model.sheet_mut(saved.si) {
            let hidden = |l: Option<&gm::LineInfo>| l.is_some_and(|l| l.hidden);
            let mut changed = false;
            if saved.columns.is_some() {
                let was: std::collections::BTreeMap<u32, gm::LineInfo> = saved
                    .lines
                    .iter()
                    .filter_map(|(i, l)| l.map(|l| (*i, l)))
                    .collect();
                changed = sh
                    .cols
                    .keys()
                    .chain(was.keys())
                    .any(|i| hidden(sh.cols.get(i)) != hidden(was.get(i)));
                sh.cols = was;
            } else {
                for (r, l) in &saved.lines {
                    changed |= hidden(sh.rows.get(r)) != hidden(l.as_ref());
                    match l {
                        Some(l) => {
                            sh.rows.insert(*r, *l);
                        }
                        None => {
                            sh.rows.remove(r);
                        }
                    }
                }
            }
            if changed {
                self.rebuild_values();
            }
        }
        if let Ok(ws) = self.file.sheet_mut(saved.si) {
            if let Some(columns) = saved.columns {
                *ws.column_dimensions_mut() = columns;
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
        now
    }

    /// Every row and column of the sheet as it is now (sizes, hidden, groups), for
    /// [`Book::restore_sheet_lines`] to put them back after an edit that may change any of
    /// them (a group made, folded or unfolded, the standard width, rows or columns fitted).
    pub fn save_sheet_lines(&self, si: usize) -> SavedSheetLines {
        let (rows, cols) = match self.model.sheet(si) {
            Some(sh) => (sh.rows.clone(), sh.cols.clone()),
            None => Default::default(),
        };
        let ws = self.file.sheet(si).ok();
        SavedSheetLines {
            si,
            rows,
            cols,
            file_rows: ws
                .map(|ws| {
                    ws.row_dimensions_to_hashmap()
                        .iter()
                        .map(|(r, row)| (*r, row.clone()))
                        .collect()
                })
                .unwrap_or_default(),
            file_cols: ws
                .map(|ws| ws.column_dimensions().to_vec())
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
            rows,
            cols,
            file_rows,
            file_cols,
            format,
        } = saved;
        let hidden = |lines: &std::collections::BTreeMap<u32, gm::LineInfo>| -> Vec<u32> {
            lines
                .iter()
                .filter(|(_, l)| l.hidden)
                .map(|(i, _)| *i)
                .collect()
        };
        let mut changed = false;
        if let Some(sh) = self.model.sheet_mut(si) {
            changed = hidden(&sh.rows) != hidden(&rows) || hidden(&sh.cols) != hidden(&cols);
            sh.rows = rows;
            sh.cols = cols;
        }
        if let Ok(ws) = self.file.sheet_mut(si) {
            *ws.column_dimensions_mut() = file_cols;
            let map = ws.row_dimensions_to_hashmap_mut();
            map.clear();
            map.extend(file_rows);
            *ws.sheet_format_properties_mut() = format;
        }
        if changed {
            // (What SUBTOTAL leaves out is calculated again.)
            self.rebuild_values();
        }
        now
    }

    /// The filter of the sheet as it is now, for [`Book::restore_filter`] to put it back.
    pub fn save_filter(&self, si: usize) -> SavedFilter {
        SavedFilter {
            si,
            filter: self.model.sheet(si).and_then(|sh| sh.autofilter.clone()),
        }
    }

    /// Puts the filter back as [`Book::save_filter`] took it (the rows it hid are put back
    /// with their sizes, [`Book::restore_lines`]): what puts it back again as it was just
    /// before.
    pub fn restore_filter(&mut self, saved: SavedFilter) -> SavedFilter {
        let now = self.save_filter(saved.si);
        if let Some(sh) = self.model.sheet_mut(saved.si) {
            sh.autofilter = saved.filter;
        }
        self.store_filter(saved.si);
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
                self.model
                    .sheet(si)
                    .and_then(|sh| sh.rows.range(..=range.end.row).next_back().map(|(r, _)| *r))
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
            let Some(c) = self.model.sheet_mut(si).and_then(|sh| sh.cells.get_mut(at)) else {
                continue;
            };
            let now = std::mem::replace(&mut c.formula, f);
            before.cells.push((si, at, now));
            self.pending.push((si, at));
            if let Some(t) = &mut self.touched {
                t.push((si, at));
            }
        }
        before.cells.reverse();
        if let Some(names) = saved.names {
            before.names = Some(std::mem::replace(&mut self.model.names, names));
            self.names = Names::default();
            self.rebuild_all();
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
                .into_iter()
                .map(at_of)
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
        let model = self
            .model
            .sheet(si)
            .map(|s| {
                s.cells
                    .iter_range(r)
                    .map(|(at, c)| (at, c.clone()))
                    .collect()
            })
            .unwrap_or_default();
        let file = match self.file.sheet(si) {
            Ok(ws) => self
                .file_cells_in(si, r)
                .into_iter()
                .filter_map(|at| ws.cell(coord(at)).cloned())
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
            model: self
                .model
                .sheet(si)
                .map(|s| s.merges.clone())
                .unwrap_or_default(),
        }
    }

    /// Puts the merged cells of a sheet back as [`Book::save_merges`] took them. Gives them as
    /// they were just before, to put those back in turn (redo).
    pub fn restore_merges(&mut self, saved: SavedMerges) -> SavedMerges {
        let before = self.save_merges(saved.si);
        let SavedMerges { si, file, model } = saved;
        if let Ok(ws) = self.file.sheet_mut(si) {
            *ws.merge_cells_mut() = file;
        }
        if let Some(sh) = self.model.sheet_mut(si) {
            sh.merges = model;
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
        if let Some(sh) = self.model.sheet_mut(si) {
            let now: Vec<CellRef> = sh.cells.iter_range(range).map(|(at, _)| at).collect();
            for at in now {
                sh.remove_cell(at);
                written.push(at);
            }
            for (at, cell) in model {
                sh.set_cell(at, cell);
                written.push(at);
            }
        }
        if let Ok(ws) = self.file.sheet_mut(si) {
            for at in &drawn {
                ws.remove_cell(coord(*at));
            }
            for c in file {
                drawn.push(at_of(&c));
                ws.set_cell(c);
            }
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
