//! What a page that keeps a workbook open and edits it in place needs of it (RAS on web):
//! which cells an edit changed ([`Book::take_changes`]), and the cells of a range as they were
//! before one, to put them back ([`Book::save_cells`], [`Book::restore_cells`]).

use super::*;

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
        self.calc.changes = None;
    }

    /// Notes that the cells of `r` changed otherwise than by what they hold (their formats),
    /// for [`Book::take_changes`] to list them: what the workbook does not note itself.
    pub fn mark_changed(&mut self, si: usize, r: RangeRef) {
        if self.touched.is_some() {
            self.marked.push((si, r));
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
        Changes {
            cells,
            all: std::mem::take(&mut self.all_changed),
            written,
        }
    }

    /// The cells of the file in `r` (those it has).
    fn file_cells_in(&self, si: usize, r: RangeRef) -> Vec<CellRef> {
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
