//! The cells of the workbook as the formula engine reads and writes them.
//!
//! The file (`umya_spreadsheet::Workbook`) holds the cells: what they hold (a constant, or the
//! last result of a formula), their formats and, with each formula the engine calculates, that
//! formula as the engine parsed it (`CellFormula::parsed`, a `gm::Formula`). What is not a cell
//! (the sheets, the names, the tables, the merged cells, the hidden rows, the filters) the
//! engine asks too, and is answered from the file (`beside`): there is no model of the
//! workbook but the file. What dynamic arrays spill is kept beside the file.
//!
//! * A *stored* cell is one with a value or a formula the engine calculates. A cell of the file
//!   that has only a format is not one, as it never was to the engine.
//! * A formula of the file without a parsed formula is one the engine does not calculate (it
//!   uses another workbook, a function the engine has not...): the cell is a constant to the
//!   engine, its saved value, and the file keeps its formula.
//! * The cells an array spills into hold nothing in the file while the workbook is open: their
//!   values are kept beside the file (`Beside::spill`), and are written into the file when it is saved
//!   (`Book::store`) and taken out again after.
//! * The text of a parsed formula in the file is the one read or entered; it is written again
//!   from the parsed formula when the file is saved, since how it is saved (as a dynamic array
//!   or not) depends on what it spills. `Workbook::edit_lines` leaves such formulas alone.
//! * The errors a file cannot hold (`#SPILL!`, `#CALC!`, a circular reference) are kept beside
//!   the cells ([`Extra`]): the file has what they are saved as.

use std::borrow::Cow;
use std::collections::HashMap;
use std::sync::{Arc, LazyLock, OnceLock};

use gridcraft_calc::{BookInfo, BookRead, BookWrite, Calc, CellView, FormulaData};
use gridcraft_core::{Array, CellError, CellRef, DateSystem, RangeRef, Value};
use gridcraft_model as gm;
use umya_spreadsheet::{Cell, CellFormula, CellFormulaValues, CellRawValue, Workbook};

use super::beside::{About, Beside};
use super::{Book, at_of, coord, error_of, error_to, fmla};

/// Every cell of a sheet.
pub(super) const WHOLE: RangeRef = RangeRef {
    start: CellRef { row: 0, col: 0 },
    end: CellRef {
        row: gridcraft_core::MAX_ROWS - 1,
        col: gridcraft_core::MAX_COLS - 1,
    },
};

/// What the cells hold that the file cannot.
#[derive(Default)]
pub(super) struct Extra {
    /// The results that are errors the file has no value for, by sheet and cell.
    errors: HashMap<(usize, CellRef), CellError>,
}

impl Extra {
    /// The sheets are others, or their cells moved: the errors are forgotten (the cells show
    /// what the file has for them until they are calculated again).
    pub(super) fn clear(&mut self) {
        self.errors.clear();
    }

    /// Notes what the cell at `at` holds from now on: an error the file has no value for is
    /// kept here.
    pub(super) fn note(&mut self, si: usize, at: CellRef, value: &Value) {
        match value {
            Value::Error(e) if !kept_by_file(*e) => {
                self.errors.insert((si, at), *e);
            }
            _ if !self.errors.is_empty() => {
                self.errors.remove(&(si, at));
            }
            _ => {}
        }
    }

    #[inline]
    fn error(&self, si: usize, at: CellRef) -> Option<CellError> {
        if self.errors.is_empty() {
            None
        } else {
            self.errors.get(&(si, at)).copied()
        }
    }
}

/// Whether the file can hold the error as it is.
fn kept_by_file(e: CellError) -> bool {
    matches!(
        e,
        CellError::Null
            | CellError::Div0
            | CellError::Value
            | CellError::Ref
            | CellError::Name
            | CellError::Num
            | CellError::NA
    )
}

/// The formula the engine calculates, as the file keeps it with the formula of a cell. What
/// rewrites the formulas of the file (rows and columns inserted and removed, a sheet renamed or
/// deleted) rewrites it with the text.
pub(super) struct Parsed(pub Arc<gm::Formula>);

impl umya_spreadsheet::helper::formula::ParsedFormula for Parsed {
    fn expr(&self) -> Option<Arc<gridcraft_formula::Expr>> {
        self.0.expr_arc()
    }

    fn rewritten(
        &self,
        expr: Arc<gridcraft_formula::Expr>,
    ) -> Arc<dyn umya_spreadsheet::helper::formula::ParsedFormula> {
        // (An array formula's area moves with its cells: `Book::restructure`.)
        Arc::new(Parsed(Arc::new(gm::Formula {
            text: gridcraft_formula::print(&expr),
            expr: Some(expr),
            shift: gridcraft_formula::Shift::NONE,
            array: self.0.array,
            dynamic: self.0.dynamic,
        })))
    }
}

/// What the file keeps for the formula `f`.
pub(super) fn kept(f: Arc<gm::Formula>) -> Arc<dyn umya_spreadsheet::helper::formula::ParsedFormula> {
    Arc::new(Parsed(f))
}

/// The formula the engine calculates in a cell of the file.
#[inline]
pub(super) fn parsed(c: &Cell) -> Option<&gm::Formula> {
    c.formula_obj()?.parsed::<Parsed>().map(|p| &*p.0)
}

/// The same, to keep.
pub(super) fn parsed_arc(c: &Cell) -> Option<Arc<gm::Formula>> {
    c.formula_obj()?.parsed::<Parsed>().map(|p| p.0.clone())
}

/// What a cell of the file holds, for the engine. `special`: the error kept beside it.
#[inline]
pub(super) fn value_of(c: &Cell, special: Option<CellError>) -> Value {
    if let Some(e) = special {
        return Value::Error(e);
    }
    match c.raw_value() {
        CellRawValue::Empty => Value::Empty,
        CellRawValue::Numeric(n) => Value::number(*n),
        CellRawValue::Bool(v) => Value::Bool(*v),
        CellRawValue::Error(e) => Value::Error(error_of(e)),
        // (A formula's empty text is a result, "", and not a blank cell.)
        CellRawValue::String(s) if s.is_empty() && !c.is_formula() => Value::Empty,
        CellRawValue::String(s) => Value::Text(s.clone()),
        other => {
            let s = other.to_string();
            if s.is_empty() && !c.is_formula() {
                Value::Empty
            } else {
                Value::text(s)
            }
        }
    }
}

/// Calls `f` with a cell of the file as the engine sees it, when it is a stored cell.
#[inline]
fn seen<R>(c: &Cell, special: Option<CellError>, f: impl FnOnce(CellView<'_>) -> R) -> Option<R> {
    let formula = parsed(c);
    let value = value_of(c, special);
    if formula.is_none() && value.is_empty() {
        return None;
    }
    Some(f(CellView {
        value: &value,
        formula: formula.map(|f| f as &dyn FormulaData),
    }))
}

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

/// Writes what a cell holds (a constant, or the result of its formula, which stays).
pub(super) fn set_raw(c: &mut Cell, v: &Value) {
    let raw = match v {
        Value::Empty => CellRawValue::Empty,
        Value::Number(n) => CellRawValue::Numeric(*n),
        Value::Bool(x) => CellRawValue::Bool(*x),
        // (Excel shows a circular reference as 0, and saves that.)
        Value::Error(CellError::Circ) => CellRawValue::Numeric(0.0),
        Value::Error(e) => CellRawValue::Error(error_to(*e)),
        Value::Text(s) => {
            // Rich text of the same text is kept (its characters' formats are the cell's).
            if matches!(c.raw_value(), CellRawValue::RichText(rt) if rt.text() == s.as_ref()) {
                return;
            }
            CellRawValue::String(s.clone())
        }
        Value::Array(_) => return set_raw(c, &v.scalar()),
    };
    c.cell_value_mut().set_raw_value(raw);
}

/// Makes the formula of the cell `at` share the tree of the formulas of its shape (a column
/// filled down holds one tree, not one for each row). What the formula reads and how it is
/// written do not change: the engine reads the shared tree with the formula's shift.
pub(super) fn share(shapes: &mut gm::Shapes, f: &mut Arc<gm::Formula>, at: CellRef) {
    if f.shift.is_none() && f.expr.is_some() {
        shapes.share(Arc::make_mut(f), at);
    }
}

/// The formula of the file for a parsed one: its text as the file writes it, and the parsed
/// formula kept with it. (How it is saved, as a dynamic array or not, is settled when the file
/// is written: `Book::store`.)
pub(super) fn file_formula(f: &Arc<gm::Formula>) -> CellFormula {
    let mut out = CellFormula::default();
    out.set_text(fmla::to_file(f));
    if let Some(area) = f.array {
        out.set_formula_type(CellFormulaValues::Array);
        out.set_reference(area.a1());
    }
    out.set_parsed(Some(kept(f.clone())));
    out
}

/// The cells of the workbook for the engine: those of the file, with the model for the rest.
pub(super) struct Grid<'a> {
    pub file: &'a mut Workbook,
    pub sheets: &'a mut Vec<Beside>,
    pub names: &'a OnceLock<Vec<gm::DefinedName>>,
    pub extra: &'a mut Extra,
    pub date_system: DateSystem,
}

/// [`Grid`] to read only.
#[derive(Clone, Copy)]
pub(super) struct GridRef<'a> {
    pub file: &'a Workbook,
    pub sheets: &'a [Beside],
    pub names: &'a OnceLock<Vec<gm::DefinedName>>,
    pub extra: &'a Extra,
    pub date_system: DateSystem,
}

impl<'a> GridRef<'a> {
    #[inline]
    fn cells(&self, si: usize) -> Option<&'a umya_spreadsheet::structs::Cells> {
        Some(
            self.file
                .sheet_collection()
                .get(si)?
                .cell_collection(),
        )
    }

    #[inline]
    fn cell(&self, si: usize, c: CellRef, f: &mut dyn FnMut(CellView<'_>)) {
        if let Some(cell) = self.cells(si).and_then(|cells| cells.get(coord(c))) {
            seen(cell, self.extra.error(si, c), f);
        }
    }

    #[inline]
    fn walk(&self, si: usize, range: RangeRef, f: &mut dyn FnMut(CellRef, CellView<'_>) -> bool) {
        let Some(cells) = self.cells(si) else { return };
        let plain = self.extra.errors.is_empty();
        cells.visit_block(
            range.start.row + 1,
            range.end.row.saturating_add(1),
            range.start.col + 1,
            range.end.col.saturating_add(1),
            |col, row, cell| {
                let at = CellRef::new(row - 1, col - 1);
                let special = if plain {
                    None
                } else {
                    self.extra.error(si, at)
                };
                seen(cell, special, |v| f(at, v)).unwrap_or(true)
            },
        );
    }

    pub(super) fn used_range(&self, si: usize) -> Option<RangeRef> {
        let cells = self.cells(si)?;
        let mut r = cells
            .bounds_where(|c| !c.raw_value().is_empty() || parsed(c).is_some())
            .map(|(c0, r0, c1, r1)| {
                RangeRef::new(CellRef::new(r0 - 1, c0 - 1), CellRef::new(r1 - 1, c1 - 1))
            });
        for area in self.sheets.get(si)?.spill_ranges.values() {
            r = Some(r.map_or(*area, |x| x.union(area)));
        }
        r
    }

    /// The stored cell at `at`, as the model's sheet gave it.
    pub(super) fn stored(&self, si: usize, at: CellRef) -> Option<gm::Cell> {
        taken(self.cells(si)?.get(coord(at))?, self.extra.error(si, at))
    }

    /// What the cell shows: its own value, or what a formula spilled into it.
    pub(super) fn shown(&self, si: usize, at: CellRef) -> Value {
        if let Some(c) = self.cells(si).and_then(|cells| cells.get(coord(at))) {
            let v = value_of(c, self.extra.error(si, at));
            if !v.is_empty() || parsed(c).is_some() {
                return v;
            }
        }
        self.sheets
            .get(si)
            .and_then(|s| s.spill.get(&at).cloned())
            .unwrap_or_default()
    }

    /// What the workbook has besides its cells.
    #[inline]
    pub(super) fn about(&self) -> About<'a> {
        About {
            file: self.file,
            sheets: self.sheets,
            names: self.names,
        }
    }

    fn spilled(&self, si: usize, c: CellRef) -> Option<Value> {
        self.sheets.get(si)?.spill.get(&c).cloned()
    }

    /// Values outside the range are not walked: with fewer rows in the range than spilled
    /// values, each row is looked up on its own.
    fn walk_spilled(&self, si: usize, range: RangeRef, f: &mut dyn FnMut(CellRef, &Value) -> bool) {
        let Some(sh) = self.sheets.get(si) else {
            return;
        };
        if sh.spill.is_empty() {
            return;
        }
        if (range.height() as usize) < sh.spill.len() {
            if range.height() == 1 || sh.spill.range(range.start..=range.end).next().is_some() {
                'rows: for row in range.start.row..=range.end.row {
                    let cols =
                        CellRef::new(row, range.start.col)..=CellRef::new(row, range.end.col);
                    for (c, v) in sh.spill.range(cols) {
                        if !f(*c, v) {
                            break 'rows;
                        }
                    }
                }
            }
        } else {
            for (c, v) in sh.spill.range(range.start..=range.end) {
                if range.contains(*c) && !f(*c, v) {
                    break;
                }
            }
        }
    }

    fn spill_area(&self, si: usize, anchor: CellRef) -> Option<RangeRef> {
        self.sheets.get(si)?.spill_ranges.get(&anchor).copied()
    }

    fn walk_spill_areas(&self, si: usize, f: &mut dyn FnMut(CellRef, RangeRef) -> bool) {
        let Some(sh) = self.sheets.get(si) else {
            return;
        };
        for (anchor, area) in &sh.spill_ranges {
            if !f(*anchor, *area) {
                break;
            }
        }
    }
}

impl<'a> GridRef<'a> {
    /// The format of a cell: its own, else its row's, else its column's.
    fn style(&self, si: usize, c: CellRef) -> Option<&'a umya_spreadsheet::Style> {
        let ws = self.file.sheet_collection().get(si)?;
        if let Some(cell) = ws.cell_collection().get(coord(c)) {
            return Some(cell.style());
        }
        if let Some(row) = ws.row_dimension(c.row + 1) {
            return Some(row.style());
        }
        ws.column_dimension_by_number(c.col + 1)
            .map(|col| col.style())
    }
}

/// What the engine asks of the workbook besides its cells, answered from the file.
macro_rules! info {
    () => {
        #[inline]
        fn sheet_count(&self) -> usize {
            self.sheets.len()
        }
        fn sheet_index(&self, name: &str) -> Option<usize> {
            self.view().about().sheet_index(name)
        }
        fn sheet_name(&self, sheet: usize) -> Option<Cow<'_, str>> {
            let ws = self.view().file.sheet_collection().get(sheet)?;
            Some(Cow::Borrowed(ws.name()))
        }
        #[inline]
        fn date_system(&self) -> DateSystem {
            self.date_system
        }
        fn calc_settings(&self) -> gm::CalcSettings {
            // (Whether formulas are calculated when cells change is the workbook's own:
            // `Book::manual`.)
            let options = self.view().file.calculation_properties();
            let mut calc = gm::CalcSettings {
                iterative: options.iterate(),
                ..Default::default()
            };
            calc.set_max_iterations(options.iterate_count());
            calc.set_max_change(options.iterate_delta());
            calc
        }
        fn name(&self, name: &str, sheet: usize) -> Option<Cow<'_, gm::DefinedName>> {
            self.view().about().name(name, sheet).map(Cow::Borrowed)
        }
        fn table(&self, name: &str) -> Option<(usize, Cow<'_, gm::Table>)> {
            let (si, t) = self.view().about().table(name)?;
            Some((si, Cow::Borrowed(t)))
        }
        fn table_at(&self, sheet: usize, c: CellRef) -> Option<Cow<'_, gm::Table>> {
            let shape = self.view().about().shape(sheet)?;
            shape
                .tables
                .iter()
                .find(|t| t.range.contains(c))
                .map(Cow::Borrowed)
        }
        fn in_table(&self, sheet: usize, c: CellRef) -> bool {
            self.view()
                .about()
                .shape(sheet)
                .is_some_and(|s| s.tables.iter().any(|t| t.range.contains(c)))
        }
        fn merged_in(&self, sheet: usize, range: RangeRef) -> bool {
            self.view()
                .about()
                .shape(sheet)
                .is_some_and(|s| s.merges.iter().any(|m| m.intersects(&range)))
        }
        #[inline]
        fn row_hidden(&self, sheet: usize, row: u32) -> bool {
            self.view().about().row_hidden(sheet, row)
        }
        #[inline]
        fn row_filtered(&self, sheet: usize, row: u32) -> bool {
            self.view().about().row_filtered(sheet, row)
        }
        fn column_width(&self, sheet: usize, col: u32) -> f64 {
            let Some(ws) = self.view().file.sheet_collection().get(sheet) else {
                return 8.43;
            };
            let standard = || {
                let w = ws.sheet_format_properties().default_column_width();
                if w > 0.0 { w } else { 8.43 }
            };
            match ws.column_dimension_by_number(col + 1) {
                Some(c) if c.hidden() => 0.0,
                Some(c) if c.width() > 0.0 => c.width(),
                _ => standard(),
            }
        }
        fn sheet_protected(&self, sheet: usize) -> bool {
            self.view()
                .file
                .sheet_collection()
                .get(sheet)
                .is_some_and(|ws| ws.sheet_protection().is_some_and(|p| p.sheet()))
        }
        fn number_format(&self, sheet: usize, c: CellRef) -> Cow<'_, str> {
            if sheet >= self.sheets.len() {
                return Cow::Borrowed("");
            }
            let code = self
                .view()
                .style(sheet, c)
                .and_then(|s| s.numbering_format())
                .map_or("General", |f| f.format_code());
            Cow::Borrowed(code)
        }
        fn cell_locked(&self, sheet: usize, c: CellRef) -> bool {
            sheet < self.sheets.len()
                && self
                    .view()
                    .style(sheet, c)
                    .and_then(|s| s.protection())
                    .is_none_or(super::format::locked)
        }
        fn formula_hidden(&self, sheet: usize, c: CellRef) -> bool {
            self.view()
                .style(sheet, c)
                .and_then(|s| s.protection())
                .cloned()
                .is_some_and(|mut p| p.hidden())
        }
    };
}

impl BookInfo for GridRef<'_> {
    info!();
}

impl BookInfo for Grid<'_> {
    info!();
}

macro_rules! reads {
    () => {
        #[inline]
        fn cell(&self, sheet: usize, c: CellRef, f: &mut dyn FnMut(CellView<'_>)) {
            self.view().cell(sheet, c, f);
        }
        #[inline]
        fn walk(
            &self,
            sheet: usize,
            range: RangeRef,
            f: &mut dyn FnMut(CellRef, CellView<'_>) -> bool,
        ) {
            self.view().walk(sheet, range, f);
        }
        fn used_range(&self, sheet: usize) -> Option<RangeRef> {
            self.view().used_range(sheet)
        }
        #[inline]
        fn spilled(&self, sheet: usize, c: CellRef) -> Option<Value> {
            self.view().spilled(sheet, c)
        }
        #[inline]
        fn walk_spilled(
            &self,
            sheet: usize,
            range: RangeRef,
            f: &mut dyn FnMut(CellRef, &Value) -> bool,
        ) {
            self.view().walk_spilled(sheet, range, f);
        }
        #[inline]
        fn spill_area(&self, sheet: usize, anchor: CellRef) -> Option<RangeRef> {
            self.view().spill_area(sheet, anchor)
        }
        #[inline]
        fn walk_spill_areas(&self, sheet: usize, f: &mut dyn FnMut(CellRef, RangeRef) -> bool) {
            self.view().walk_spill_areas(sheet, f);
        }
        #[inline]
        fn value(&self, sheet: usize, c: CellRef) -> Value {
            self.view().shown(sheet, c)
        }
    };
}

impl<'a> GridRef<'a> {
    #[inline]
    fn view(&self) -> GridRef<'a> {
        *self
    }
}

impl Grid<'_> {
    #[inline]
    fn view(&self) -> GridRef<'_> {
        GridRef {
            file: self.file,
            sheets: self.sheets,
            names: self.names,
            extra: self.extra,
            date_system: self.date_system,
        }
    }
}

/// (The engine reads through it and writes nothing: a formula evaluated on its own.)
impl BookRead for GridRef<'_> {
    reads!();
}

impl BookRead for Grid<'_> {
    reads!();
}

impl BookWrite for Grid<'_> {
    fn set_value(&mut self, sheet: usize, c: CellRef, value: Value) -> Option<bool> {
        let special = self.extra.error(sheet, c);
        let cell = self
            .file
            .sheet_mut(sheet)
            .ok()?
            .existing_cell_mut(coord(c))?;
        let value = match value {
            Value::Array(_) => value.scalar(),
            v => v,
        };
        let changed = seen(cell, special, |v| *v.value != value)?;
        if changed {
            set_raw(cell, &value);
            self.extra.note(sheet, c, &value);
        }
        Some(changed)
    }

    fn set_formula(&mut self, sheet: usize, c: CellRef, formula: gm::Formula) -> bool {
        let Some(cell) = self
            .file
            .sheet_mut(sheet)
            .ok()
            .and_then(|ws| ws.existing_cell_mut(coord(c)))
        else {
            return false;
        };
        if parsed(cell).is_none() && cell.raw_value().is_empty() {
            return false;
        }
        cell.cell_value_mut()
            .set_formula_obj(file_formula(&Arc::new(formula)));
        true
    }

    fn set_spill(&mut self, sheet: usize, anchor: CellRef, area: RangeRef, values: &Array) {
        let Some(sh) = self.sheets.get_mut(sheet) else {
            return;
        };
        for (index, cell) in area.iter().enumerate() {
            if cell != anchor {
                sh.spill
                    .insert(cell, values.data.get(index).cloned().unwrap_or_default());
            }
        }
        sh.spill_ranges.insert(anchor, area);
    }

    fn remove_spill(&mut self, sheet: usize, anchor: CellRef) -> Option<RangeRef> {
        let sh = self.sheets.get_mut(sheet)?;
        let area = sh.spill_ranges.remove(&anchor)?;
        sh.clear_spill(area);
        Some(area)
    }

    fn clear_spills(&mut self, sheet: usize) {
        if let Some(sh) = self.sheets.get_mut(sheet) {
            sh.spill.clear();
            sh.spill_ranges.clear();
        }
    }
}

/// The cells of the workbook for the engine, beside the fields of `$book` it does not borrow
/// (the calculation, the names...).
macro_rules! grid {
    ($book:expr) => {
        $crate::book::grid::Grid {
            file: &mut $book.file,
            sheets: &mut $book.sheets,
            names: &$book.names_read,
            extra: &mut $book.extra,
            date_system: $book.date_system,
        }
    };
}
pub(super) use grid;

/// The same to read only.
macro_rules! view {
    ($book:expr) => {
        $crate::book::grid::GridRef {
            file: &$book.file,
            sheets: &$book.sheets,
            names: &$book.names_read,
            extra: &$book.extra,
            date_system: $book.date_system,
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
        self.cells_ref().stored(si, at)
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
        self.cells_ref().shown(si, at)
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
                let value = value_of(cell, self.extra.error(si, at));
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
                if let Some(c) = taken(cell, self.extra.error(si, at)) {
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
        self.file
            .sheet(si)
            .ok()?
            .cell_collection()
            .bounds_where(|c| !c.raw_value().is_empty() || parsed(c).is_some())
            .map(|(c0, r0, c1, r1)| {
                RangeRef::new(CellRef::new(r0 - 1, c0 - 1), CellRef::new(r1 - 1, c1 - 1))
            })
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
        let special = self.extra.error(si, at);
        if special.is_some() {
            self.extra.errors.remove(&(si, at));
        }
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
