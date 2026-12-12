//! The cells of the workbook for the formula engine, and how the stand-in stores them.
//!
//! The file (`umya_spreadsheet::Workbook`) holds the cells, and the engine reads and writes them
//! there through `spreadsheet_calc` (spreadsheet-core's adapter, which xljs shares): what a
//! stored cell is, how values and errors go into the cells and come back, the parsed formula
//! kept with each formula the engine calculates, and what is asked of the workbook besides its
//! cells are that crate's. What is here is the stand-in's own: which fields of [`Book`] the
//! engine is handed, and the reads and writes of cells the stand-in does itself.
//!
//! * The cells an array spills into hold nothing in the file while the workbook is open: their
//!   values are kept beside the file (`Beside::spills`), and are written into the file when it
//!   is saved (`Book::store`) and taken out again after.
//! * The text of a parsed formula in the file is the one read or entered; it is written again
//!   from the parsed formula when the file is saved, since how it is saved (as a dynamic array
//!   or not) depends on what it spills. `Workbook::edit_lines` leaves such formulas alone.
//! * The errors a file cannot hold (`#SPILL!`, `#CALC!`, a circular reference) are kept beside
//!   the cells (`Book::extra`): the file has what they are saved as.

use std::sync::{Arc, LazyLock};

use gridcraft_calc::{BookRead, BookWrite, Calc};
use gridcraft_core::{CellError, CellRef, RangeRef, Value};
use gridcraft_model as gm;
use umya_spreadsheet::Cell;

use super::beside::Beside;
use super::{Book, at_of, coord};

pub(super) use spreadsheet_calc::{
    WHOLE, file_formula, kept, parsed, parsed_arc, set_raw, share, value_of,
};

/// The cells of the workbook for the engine, to read only.
pub(super) type GridRef<'a> = spreadsheet_calc::GridRef<'a, Beside>;

/// A stored cell, taken out of the file: what `gm::Sheet::cell` gave.
#[inline]
fn taken(c: &Cell, special: Option<CellError>) -> Option<gm::Cell> {
    let formula = parsed_arc(c);
    let value = value_of(c, special);
    if formula.is_none() && value.is_empty() {
        return None;
    }
    Some(gm::Cell {
        value,
        formula,
        ..Default::default()
    })
}

/// The cells of the workbook for the engine, beside the fields of `$book` it does not borrow
/// (the calculation, the names of saved formulas...).
macro_rules! grid {
    ($book:expr) => {
        spreadsheet_calc::Grid {
            book: &mut $book.file,
            sheets: &mut $book.sheets[..],
            errors: &mut $book.extra,
        }
    };
}
pub(super) use grid;

/// The same to read only.
macro_rules! view {
    ($book:expr) => {
        spreadsheet_calc::GridRef {
            book: &$book.file,
            sheets: &$book.sheets[..],
            errors: &$book.extra,
        }
    };
}
pub(super) use view;

/// What the formulas worked out on the side are evaluated with: the byte functions as Japanese
/// Excel has them, and none of the program's functions (a call of one is `#NAME?` there; only a
/// calculation asks the program for them, `udf.rs`).
static SIDE: LazyLock<Calc> = LazyLock::new(|| {
    let mut calc = Calc::new();
    calc.dbcs = true;
    calc
});

impl Book {
    /// The cells of the workbook to read.
    #[inline]
    pub(super) fn cells_ref(&self) -> GridRef<'_> {
        view!(self)
    }

    /// The value of a formula as if it were in the cell `at`, from the cells as they are: nothing
    /// is calculated on the way, and nothing is stored.
    pub(super) fn evaluate_expr(
        &self,
        si: usize,
        at: CellRef,
        e: &gridcraft_formula::Expr,
    ) -> Value {
        SIDE.evaluate_expr(&self.cells_ref(), si, at, e)
    }

    /// The stored cell at `at` (its value, and the formula the engine calculates).
    #[inline]
    pub(super) fn stored(&self, si: usize, at: CellRef) -> Option<gm::Cell> {
        let c = self.file.sheet_collection().get(si)?.cell(coord(at))?;
        taken(c, self.extra.get(si, at))
    }

    /// The formula the engine calculates at `at`.
    pub(super) fn formula_at(&self, si: usize, at: CellRef) -> Option<Arc<gm::Formula>> {
        parsed_arc(self.file.sheet(si).ok()?.cell(coord(at))?)
    }

    /// Whether the engine calculates a formula at `at`.
    pub(super) fn has_formula(&self, si: usize, at: CellRef) -> bool {
        self.file
            .sheet(si)
            .ok()
            .and_then(|ws| ws.cell(coord(at)))
            .is_some_and(|c| parsed(c).is_some())
    }

    /// What the cell shows (its own value, or what a formula spilled into it), as it is now:
    /// nothing is calculated first.
    #[inline]
    pub(super) fn shown_value(&self, si: usize, at: CellRef) -> Value {
        self.cells_ref().value(si, at)
    }

    /// Calls `f` with each stored cell of `r` (its value, its formula), row by row.
    pub(super) fn each_stored(
        &self,
        si: usize,
        r: RangeRef,
        mut f: impl FnMut(CellRef, &Value, Option<&gm::Formula>),
    ) {
        let Some(ws) = self.file.sheet_collection().get(si) else {
            return;
        };
        ws.cell_collection().visit_block(
            r.start.row + 1,
            r.end.row.saturating_add(1),
            r.start.col + 1,
            r.end.col.saturating_add(1),
            |col, row, cell| {
                let at = CellRef::new(row - 1, col - 1);
                let formula = parsed(cell);
                let value = value_of(cell, self.extra.get(si, at));
                if formula.is_some() || !value.is_empty() {
                    f(at, &value, formula);
                }
                true
            },
        );
    }

    /// The stored cells of `r`, row by row.
    pub(super) fn stored_in(&self, si: usize, r: RangeRef) -> Vec<(CellRef, gm::Cell)> {
        let mut out = Vec::new();
        let Some(ws) = self.file.sheet_collection().get(si) else {
            return out;
        };
        ws.cell_collection().visit_block(
            r.start.row + 1,
            r.end.row.saturating_add(1),
            r.start.col + 1,
            r.end.col.saturating_add(1),
            |col, row, cell| {
                let at = CellRef::new(row - 1, col - 1);
                if let Some(c) = taken(cell, self.extra.get(si, at)) {
                    out.push((at, c));
                }
                true
            },
        );
        out
    }

    /// The stored cells of the sheet, row by row.
    pub(super) fn stored_all(&self, si: usize) -> Vec<(CellRef, gm::Cell)> {
        self.stored_in(si, WHOLE)
    }

    /// The places of the stored cells of `r`, row by row.
    pub(super) fn stored_at(&self, si: usize, r: RangeRef) -> Vec<CellRef> {
        let mut out = Vec::new();
        self.each_stored(si, r, |at, _, _| out.push(at));
        out
    }

    /// The cells of the sheet with a formula the engine calculates.
    pub(super) fn formulas(&self, si: usize) -> Vec<(CellRef, Arc<gm::Formula>)> {
        let Ok(ws) = self.file.sheet(si) else {
            return Vec::new();
        };
        ws.cell_collection()
            .iter_collection()
            .filter_map(|c| Some((at_of(c), parsed_arc(c)?)))
            .collect()
    }

    /// Whether the engine calculates a formula on the sheet.
    pub(super) fn any_formula(&self, si: usize) -> bool {
        self.file.sheet(si).is_ok_and(|ws| {
            ws.cell_collection()
                .iter_collection()
                .any(|c| parsed(c).is_some())
        })
    }

    /// The smallest range that holds the stored cells of the sheet.
    pub(super) fn stored_bounds(&self, si: usize) -> Option<RangeRef> {
        spreadsheet_calc::stored_bounds(self.file.sheet(si).ok()?.cell_collection())
    }

    /// Stores a cell: its value, and its formula (none: a constant, and a formula the file had
    /// there is gone). A cell the file does not have yet gets the format of its row or column.
    pub(super) fn store_cell(&mut self, si: usize, at: CellRef, cell: gm::Cell) {
        self.inherit_style(si, at);
        self.extra.note(si, at, &cell.value);
        let Ok(ws) = self.file.sheet_mut(si) else {
            return;
        };
        let c = ws.cell_mut(coord(at));
        match cell.formula {
            Some(mut f) => {
                share(&mut self.shapes, &mut f, at);
                c.cell_value_mut().set_formula_obj(file_formula(&f));
            }
            None => {
                c.cell_value_mut().remove_formula();
            }
        }
        set_raw(c, &cell.value);
    }

    /// Stores a constant ([`Book::store_cell`]).
    pub(super) fn store_value(&mut self, si: usize, at: CellRef, v: Value) {
        self.store_cell(si, at, gm::Cell::value(v));
    }

    /// Gives the stored cell at `at` another value and leaves its formula, the one of the file
    /// that the engine does not calculate too. False: no cell is stored there.
    pub(super) fn set_result(&mut self, si: usize, at: CellRef, v: Value) -> bool {
        grid!(self).set_value(si, at, v).is_some()
    }

    /// Writes what the cell at `at` holds and leaves its formula, the one of the file that the
    /// engine does not calculate too; the cell is made when the file has none.
    pub(super) fn put_raw(&mut self, si: usize, at: CellRef, v: Value) {
        self.inherit_style(si, at);
        self.extra.note(si, at, &v);
        if let Ok(ws) = self.file.sheet_mut(si) {
            set_raw(ws.cell_mut(coord(at)), &v);
        }
    }

    /// Gives the formula the engine calculates at `at` (there is one) another parsed formula.
    pub(super) fn set_parsed(&mut self, si: usize, at: CellRef, mut f: Arc<gm::Formula>) {
        share(&mut self.shapes, &mut f, at);
        if let Some(c) = self
            .file
            .sheet_mut(si)
            .ok()
            .and_then(|ws| ws.existing_cell_mut(coord(at)))
        {
            c.cell_value_mut().set_formula_obj(file_formula(&f));
        }
    }

    /// The formulas the file rewrote (each has a tree of its own then) share the trees of their
    /// shapes again.
    pub(super) fn share_again(&mut self) {
        for ws in self.file.sheet_collection_mut() {
            for c in ws.cells_mut() {
                let Some(mut f) = parsed_arc(c).filter(|f| f.shift.is_none() && f.expr.is_some())
                else {
                    continue;
                };
                share(&mut self.shapes, &mut f, at_of(c));
                if !f.shift.is_none()
                    && let Some(formula) = c.cell_value_mut().formula_obj_mut()
                {
                    formula.set_parsed(Some(kept(f)));
                }
            }
        }
    }

    /// Gives the stored cell at `at` another formula for the engine to calculate, or none (it
    /// is a constant then: its value), and returns the one it had. None: no cell is stored
    /// there.
    pub(super) fn replace_formula(
        &mut self,
        si: usize,
        at: CellRef,
        f: Option<Arc<gm::Formula>>,
    ) -> Option<Option<Arc<gm::Formula>>> {
        let c = self.file.sheet_mut(si).ok()?.existing_cell_mut(coord(at))?;
        let old = parsed_arc(c);
        if old.is_none() && c.raw_value().is_empty() {
            return None;
        }
        match f {
            Some(f) => {
                c.cell_value_mut().set_formula_obj(file_formula(&f));
            }
            None if old.is_some() => {
                c.cell_value_mut().remove_formula();
            }
            None => {}
        }
        Some(old)
    }

    /// Empties the cell at `at` (its format stays) and returns what was stored there.
    pub(super) fn unstore(&mut self, si: usize, at: CellRef) -> Option<gm::Cell> {
        let special = self.extra.remove(si, at);
        let ws = self.file.sheet_mut(si).ok()?;
        let c = ws.existing_cell_mut(coord(at))?;
        let old = taken(c, special);
        c.cell_value_mut().set_blank();
        // A cell that has nothing left, no format either, is no longer one of the sheet's (as
        // a cell the file never had: it does not count for the used range).
        if *c.style() == umya_spreadsheet::Style::default() && c.hyperlink().is_none() {
            ws.remove_cell(coord(at));
        }
        old
    }

    /// Empties the cells of `r` and returns what was stored there, row by row.
    pub(super) fn unstore_range(&mut self, si: usize, r: RangeRef) -> Vec<(CellRef, gm::Cell)> {
        let cells = self.stored_in(si, r);
        for (at, _) in &cells {
            self.unstore(si, *at);
        }
        cells
    }
}
