//! The cells of the workbook as the stand-in reads and writes them.
//!
//! The file (`umya_spreadsheet::Workbook`) holds the workbook, and what the formula engine
//! keeps of it too: the results in the cells (an error a file cannot hold as the error it is),
//! the parsed formula with each formula the engine calculates, what the arrays spill with each
//! sheet. The engine reads and writes it through `spreadsheet_calc` (spreadsheet-core's adapter,
//! which xljs shares). What is here is the stand-in's own: the reads and writes of cells its
//! methods make (a cell entered, emptied, moved), which share the trees of the formulas of one
//! shape (`Book::shapes`) and give a new cell the format of its row or column.

use std::sync::Arc;

use gridcraft_calc::BookRead;
use gridcraft_core::{CellRef, RangeRef, Value};
use gridcraft_model as gm;

use super::{Book, at_of, coord};

pub(super) use spreadsheet_calc::{
    GridRef, WHOLE, file_formula, kept, parsed, parsed_arc, set_raw, share, value_of,
};

/// What a cell holds, out of the workbook: its value, and the formula the engine calculates
/// there. What the stand-in moves when it moves cells (a sort, a cut, an undo), and gives when
/// it enters one.
#[derive(Clone, Default, PartialEq)]
pub(super) struct Held {
    pub value: Value,
    pub formula: Option<Arc<gm::Formula>>,
    /// The furigana of its text, which go with it when it is moved or copied (a value written
    /// has none: Excel drops them, `set_raw`).
    pub furigana: Option<umya_spreadsheet::Furigana>,
}

impl Held {
    /// A constant.
    pub fn value(value: Value) -> Held {
        Held {
            value,
            formula: None,
            furigana: None,
        }
    }

    /// What a cell of the file holds. None: it is not a stored cell (it has only a format).
    #[inline]
    fn of(c: &umya_spreadsheet::Cell) -> Option<Held> {
        let (value, formula) = (value_of(c), parsed_arc(c));
        let furigana = c.cell_value().furigana();
        (formula.is_some() || !value.is_empty()).then_some(Held {
            value,
            formula,
            furigana,
        })
    }
}

/// The cells of the workbook for the engine to calculate, beside the fields of `$book` it does
/// not borrow (the calculation, the names of saved formulas...).
macro_rules! grid {
    ($book:expr) => {
        spreadsheet_calc::Grid(&mut $book.file)
    };
}
pub(super) use grid;

/// The same to read only.
macro_rules! view {
    ($book:expr) => {
        spreadsheet_calc::GridRef(&$book.file)
    };
}
pub(super) use view;

impl Book {
    /// The cells of the workbook to read.
    #[inline]
    pub(super) fn cells_ref(&self) -> GridRef<'_> {
        view!(self)
    }

    /// The value of a formula as if it were in the cell `at`, from the cells as they are: nothing
    /// is calculated on the way, and nothing is stored. A call of one of the program's functions
    /// has the value kept of it, or is `#BUSY!` and asked for (`udf.rs`, which tells who sees to
    /// working the formula out again).
    pub(super) fn evaluate_expr(
        &mut self,
        si: usize,
        at: CellRef,
        e: &gridcraft_formula::Expr,
    ) -> Value {
        let Some(u) = self.udfs.clone() else {
            return self.calc.evaluate_expr(&view!(self), si, at, e);
        };
        let by = if self.in_method {
            super::udf::Side::Method
        } else {
            super::udf::Side::Drawing
        };
        // (The time a method called again works its formulas out at, `Book::method_begins`;
        // the time the rules drawn were settled at.)
        let now = self.calc.fixed_now;
        let at_time = if self.in_method {
            self.side_now
        } else {
            self.drawn_now
        };
        self.calc.fixed_now = at_time.or(now);
        let was = u.set_side(Some(by));
        let v = self.calc.evaluate_expr(&view!(self), si, at, e);
        u.set_side(was);
        self.calc.fixed_now = now;
        v
    }

    /// The stored cell at `at` (its value, and the formula the engine calculates).
    #[inline]
    pub(super) fn stored(&self, si: usize, at: CellRef) -> Option<Held> {
        Held::of(self.file.sheet_collection().get(si)?.cell(coord(at))?)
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
                let value = value_of(cell);
                if formula.is_some() || !value.is_empty() {
                    f(at, &value, formula);
                }
                true
            },
        );
    }

    /// The stored cells of `r`, row by row.
    pub(super) fn stored_in(&self, si: usize, r: RangeRef) -> Vec<(CellRef, Held)> {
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
                if let Some(c) = Held::of(cell) {
                    out.push((CellRef::new(row - 1, col - 1), c));
                }
                true
            },
        );
        out
    }

    /// The stored cells of the sheet, row by row.
    pub(super) fn stored_all(&self, si: usize) -> Vec<(CellRef, Held)> {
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
        ws.cells()
            .filter_map(|(col, row, c)| Some((at_of(col, row), parsed_arc(c)?)))
            .collect()
    }

    /// Whether the engine calculates a formula on the sheet.
    pub(super) fn any_formula(&self, si: usize) -> bool {
        self.file
            .sheet(si)
            .is_ok_and(|ws| ws.cells().any(|(_, _, c)| parsed(c).is_some()))
    }

    /// The smallest range that holds the stored cells of the sheet.
    pub(super) fn stored_bounds(&self, si: usize) -> Option<RangeRef> {
        spreadsheet_calc::stored_bounds(self.file.sheet(si).ok()?.cell_collection())
    }

    /// Stores a cell: its value, and its formula (none: a constant, and a formula the file had
    /// there is gone). A cell the file does not have yet gets the format of its row or column.
    pub(super) fn store_cell(&mut self, si: usize, at: CellRef, cell: Held) {
        self.inherit_style(si, at);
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
        if cell.furigana.is_some() {
            c.cell_value_mut().set_furigana(cell.furigana.as_ref());
        }
    }

    /// Gives the cell at `at` these furigana (None: none, nor a kind of its own).
    pub(super) fn set_furigana(
        &mut self,
        si: usize,
        at: CellRef,
        furigana: Option<&umya_spreadsheet::Furigana>,
    ) {
        if let Ok(ws) = self.file.sheet_mut(si)
            && let Some(c) = ws.existing_cell_mut(coord(at))
        {
            c.cell_value_mut().set_furigana(furigana);
        }
    }

    /// Stores a constant ([`Book::store_cell`]).
    pub(super) fn store_value(&mut self, si: usize, at: CellRef, v: Value) {
        self.store_cell(si, at, Held::value(v));
    }

    /// Writes what the cell at `at` holds and leaves its formula, the one of the file that the
    /// engine does not calculate too; the cell is made when the file has none.
    pub(super) fn put_raw(&mut self, si: usize, at: CellRef, v: Value) {
        self.inherit_style(si, at);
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
            for (col, row, c) in ws.cells_mut() {
                let Some(mut f) = parsed_arc(c).filter(|f| f.shift.is_none() && f.expr.is_some())
                else {
                    continue;
                };
                share(&mut self.shapes, &mut f, at_of(col, row));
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

    /// Empties the cell at `at` (its format stays) and returns what was stored there. A cell
    /// that has nothing left, no format either, is no longer one of the sheet's.
    pub(super) fn unstore(&mut self, si: usize, at: CellRef) -> Option<Held> {
        let ws = self.file.sheet_mut(si).ok()?;
        let furigana = ws.cell(coord(at)).and_then(|c| c.cell_value().furigana());
        spreadsheet_calc::take(ws, at).map(|(value, formula)| Held {
            value,
            formula,
            furigana,
        })
    }

    /// Empties the cells of `r` and returns what was stored there, row by row.
    pub(super) fn unstore_range(&mut self, si: usize, r: RangeRef) -> Vec<(CellRef, Held)> {
        let cells = self.stored_in(si, r);
        for (at, _) in &cells {
            self.unstore(si, *at);
        }
        cells
    }
}
