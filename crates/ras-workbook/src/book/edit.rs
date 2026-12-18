//! Cells inserted and deleted (`Range.Insert`, `Range.Delete`), as Excel does: the cells below
//! or to the right move, and so does every reference to them.
//!
//! The cells are moved, and every formula of the file rewritten (those the engine calculates as
//! it parsed them, with their text), with everything else of the file (formats, sizes, merged
//! cells, the ranges of validations and conditional formats, the names...), by umya-spreadsheet's
//! `Workbook::edit_lines`. The filter of the sheet is put again where its cells moved to.

use std::sync::Arc;

use gridcraft_core::{CellRef, RangeRef};
use gridcraft_formula::Expr;
use gridcraft_formula::adjust::{Axis, Edit, adjust, adjust_if_changed};
use gridcraft_model as gm;
use gridcraft_xlsx_formulas::Names;
use umya_spreadsheet::helper::rewrite::LineEdit;

use super::{Book, MAX_COLS, MAX_ROWS, Result, coord};

/// The name columns inserted into a table get (with a number), as Japanese Excel names them.
const TABLE_COLUMN: &str = "列";

/// Where an edit of a sheet moves a range of it (None: all of it is deleted).
pub(crate) fn moved(r: RangeRef, edit: &Edit) -> Option<RangeRef> {
    let e = gridcraft_formula::parse(&r.a1()).ok()?;
    match adjust(e, "s", "s", edit) {
        Expr::Ref(x) => Some(x.range()),
        _ => None,
    }
}

/// Whether cells inserted or deleted at `r` along `axis` are whole rows (columns), and
/// everything the edit moves or removes.
fn reach_of(r: RangeRef, axis: Axis) -> (bool, RangeRef) {
    match axis {
        Axis::Rows => (
            r.is_full_rows(),
            RangeRef::new(r.start, CellRef::new(MAX_ROWS - 1, r.end.col)),
        ),
        Axis::Cols => (
            r.is_full_cols(),
            RangeRef::new(r.start, CellRef::new(r.end.row, MAX_COLS - 1)),
        ),
    }
}

impl Book {
    /// `Range.Insert`: cells inserted at `r`, the cells there and below moving down (`right`: the
    /// cells there and to their right moving right). Whole rows (columns) when `r` spans the
    /// sheet. The new cells get the format of the cells above or to the left (`from_after`:
    /// below or to the right), as Excel gives them.
    pub fn insert_cells(
        &mut self,
        si: usize,
        r: RangeRef,
        right: bool,
        from_after: bool,
    ) -> Result<()> {
        self.restructure(
            si,
            r,
            if right { Axis::Cols } else { Axis::Rows },
            true,
            from_after,
        )
    }

    /// `Range.Delete`: the cells of `r` go, the cells below moving up (`left`: those to the right
    /// moving left).
    pub fn delete_cells(&mut self, si: usize, r: RangeRef, left: bool) -> Result<()> {
        self.restructure(
            si,
            r,
            if left { Axis::Cols } else { Axis::Rows },
            false,
            false,
        )
    }

    /// What [`Book::insert_cells`] (`insert`) or [`Book::delete_cells`] of `r` refuses before
    /// it changes anything (`across`: the cells move right or left): the cells are then as
    /// they were.
    pub fn check_cells_moved(
        &self,
        si: usize,
        r: RangeRef,
        across: bool,
        insert: bool,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let axis = if across { Axis::Cols } else { Axis::Rows };
        let (whole, reach) = reach_of(r, axis);
        self.check_edit(si, r, reach, axis, insert, whole)
    }

    fn restructure(
        &mut self,
        si: usize,
        r: RangeRef,
        axis: Axis,
        insert: bool,
        from_after: bool,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let (whole, reach) = reach_of(r, axis);
        let (at, count) = match axis {
            Axis::Rows => (r.start.row, r.height()),
            Axis::Cols => (r.start.col, r.width()),
        };
        // The other axis: the columns of rows inserted, the rows of columns inserted.
        let band = match axis {
            Axis::Rows => (r.start.col, r.end.col),
            Axis::Cols => (r.start.row, r.end.row),
        };
        self.check_edit(si, r, reach, axis, insert, whole)?;

        let name = self.sheet_name(si).unwrap_or_default().to_string();
        let edit = match (whole, insert) {
            (true, true) => Edit::Insert { axis, at, count },
            (true, false) => Edit::Delete { axis, at, count },
            (false, true) => Edit::InsertCells { axis, range: r },
            (false, false) => Edit::DeleteCells { axis, range: r },
        };
        // While the cells that change are listed: those listed so far move with the cells (a
        // page moves the cells it has, [`Shift`]).
        let tracking = self.touched.is_some();
        if tracking {
            self.shift_noted(si, &edit);
        }
        // The formulas and the names are rewritten by the file, with its cells (`edit_lines`):
        // noted here are those it will change.
        self.note_refs(si, &name, &edit);
        // Array formulas move with their cells.
        for (at, f) in self.formulas(si) {
            if let Some(area) = f.array
                && let Some(new) = moved(area, &edit).filter(|x| *x != area)
            {
                let mut f = (*f).clone();
                f.array = Some(new);
                self.set_parsed(si, at, Arc::new(f));
            }
        }
        // What formulas spilled is laid out again when they are calculated (where the page has
        // it, moved with the cells, is listed).
        if tracking && let Some(ws) = self.file.sheet_collection().get(si) {
            let areas: Vec<RangeRef> = ws.spills().areas().values().copied().collect();
            for area in areas {
                self.marked.push((si, area));
                if let Some(to) = moved(area, &edit) {
                    self.marked.push((si, to));
                }
            }
        }
        self.clear_spills(si);
        // The filter, with the columns it filters by.
        let filter = self.filter(si).map(|f| {
            let first = |range: RangeRef| CellRef::new(range.start.row, range.start.col);
            moved(f.range, &edit).map(|range| gm::AutoFilter {
                range,
                criteria: f
                    .criteria
                    .into_iter()
                    .filter_map(|(off, c)| {
                        let old = CellRef::new(f.range.start.row, f.range.start.col + off);
                        let new = moved(RangeRef::cell(old), &edit)?;
                        Some((new.start.col.checked_sub(first(range).col)?, c))
                    })
                    .collect(),
            })
        });
        let names_before = self.refs_kept.is_some().then(|| self.defined());

        let line = match (axis, insert) {
            (Axis::Rows, true) => LineEdit::insert_rows(at + 1, count),
            (Axis::Rows, false) => LineEdit::remove_rows(at + 1, count),
            (Axis::Cols, true) => LineEdit::insert_columns(at + 1, count),
            (Axis::Cols, false) => LineEdit::remove_columns(at + 1, count),
        };
        let line = if whole {
            line
        } else {
            line.within(band.0 + 1, band.1 + 1)
        };
        let line = line.with_table_column(TABLE_COLUMN);
        self.file.edit_lines(&name, &line).map_err(|e| {
            ras_i18n::trf!("セルを移動できません（{e}）", "Cannot move the cells ({e})")
        })?;
        self.share_again();
        if let Some(before) = names_before
            && before != self.defined()
            && let Some(kept) = &mut self.refs_kept
            && kept.names.is_none()
        {
            kept.names = Some(before);
        }
        if insert {
            self.format_inserted(
                si,
                axis,
                at,
                count,
                if whole { None } else { Some(band) },
                from_after,
            );
        }
        if let Some(filter) = filter {
            self.put_filter(si, filter);
        }
        self.names = Names::default();
        self.pending.clear();
        if tracking {
            // The cells inserted (with the formats they were given, and those next to them,
            // which draw the borders between them), and the tables of the sheet (their styles
            // band their rows); what the formulas give is listed where it changes, as the cells
            // stored their values with them.
            if insert {
                let (lo, hi) = match axis {
                    Axis::Rows => (r.start.row, r.end.row),
                    Axis::Cols => (r.start.col, r.end.col),
                };
                let (a, b) = if whole {
                    (
                        0,
                        match axis {
                            Axis::Rows => MAX_COLS - 1,
                            Axis::Cols => MAX_ROWS - 1,
                        },
                    )
                } else {
                    band
                };
                let made = match axis {
                    Axis::Rows => RangeRef::new(CellRef::new(lo, a), CellRef::new(hi, b)),
                    Axis::Cols => RangeRef::new(CellRef::new(a, lo), CellRef::new(b, hi)),
                };
                self.marked.push((si, super::live::around(made)));
            }
            let tables: Vec<RangeRef> = self.table_ranges(si).collect();
            for t in tables {
                self.marked.push((si, t));
            }
            self.marked_looks = 0;
            self.shifted
                .push(super::live::Moved::Shift(super::live::Shift {
                    sheet: si,
                    rows: matches!(axis, Axis::Rows),
                    at,
                    count,
                    insert,
                    band: (!whole).then_some(band),
                }));
            self.rebuild_values();
        } else {
            self.rebuild_all();
        }
        // (Its objects moved with the cells.)
        self.objects_moved(si);
        Ok(())
    }

    /// The cells of sheet `si` listed as changed so far, moved as `edit` moves them (those it
    /// deletes are no longer listed).
    fn shift_noted(&mut self, si: usize, edit: &Edit) {
        let shift = |list: &mut Vec<(usize, RangeRef)>| {
            list.retain_mut(|(s, r)| {
                if *s != si {
                    return true;
                }
                match moved(*r, edit) {
                    Some(to) => {
                        *r = to;
                        true
                    }
                    None => false,
                }
            });
        };
        if let Some(t) = &mut self.touched {
            t.retain_mut(|(s, at)| {
                if *s != si {
                    return true;
                }
                match moved(RangeRef::cell(*at), edit) {
                    Some(to) => {
                        *at = to.start;
                        true
                    }
                    None => false,
                }
            });
        }
        shift(&mut self.marked);
        if let Some(log) = &mut self.calc.changes {
            shift(log);
        }
    }

    /// What Excel refuses: cells with content pushed off the sheet, and array formulas, merged
    /// cells and tables cut apart.
    fn check_edit(
        &self,
        si: usize,
        r: RangeRef,
        reach: RangeRef,
        axis: Axis,
        insert: bool,
        whole: bool,
    ) -> Result<()> {
        if si >= self.sheets.len() {
            return Ok(());
        }
        if insert {
            let tail = match axis {
                Axis::Rows => RangeRef::new(
                    CellRef::new(MAX_ROWS - r.height().min(MAX_ROWS), reach.start.col),
                    reach.end,
                ),
                Axis::Cols => RangeRef::new(
                    CellRef::new(reach.start.row, MAX_COLS - r.width().min(MAX_COLS)),
                    reach.end,
                ),
            };
            if !self.stored_at(si, tail).is_empty() {
                return Err(ras_i18n::tr!(
                    "空でないセルをワークシートの外に押し出すことはできません。",
                    "Cannot shift nonblank cells off the worksheet."
                )
                .into());
            }
        }
        let (at, end) = match axis {
            Axis::Rows => (r.start.row, r.end.row),
            Axis::Cols => (r.start.col, r.end.col),
        };
        // An area the edit takes apart: some of it moves (or goes) and some of it stays.
        let apart = |area: &RangeRef| -> bool {
            if whole {
                let (lo, hi) = match axis {
                    Axis::Rows => (area.start.row, area.end.row),
                    Axis::Cols => (area.start.col, area.end.col),
                };
                if insert {
                    at > lo && at <= hi
                } else {
                    at <= hi && end >= lo && !(at <= lo && end >= hi)
                }
            } else {
                area.intersects(&reach)
                    && (!reach.contains_range(area)
                        || (!insert && area.intersects(&r) && !r.contains_range(area)))
            }
        };
        for (at, f) in self.formulas(si) {
            let Some(area) = f.array.filter(|a| !a.is_single() && a.start == at) else {
                continue;
            };
            if apart(&area) {
                return Err(ras_i18n::tr!(
                    "配列の一部を変更することはできません。",
                    "You cannot change part of an array."
                )
                .into());
            }
        }
        // A pivot table (its filters with it) taken apart, or deleted with the cells: Excel
        // refuses both (a pivot table is deleted by itself, `pivotDelete`).
        let names: Vec<String> = self
            .file
            .sheet(si)
            .map(|ws| {
                ws.pivot_tables()
                    .iter()
                    .map(|t| t.name().to_string())
                    .collect()
            })
            .unwrap_or_default();
        for name in names {
            let Some(area) = self.pivot_area(si, &name) else {
                continue;
            };
            let gone = !insert
                && if whole {
                    match axis {
                        Axis::Rows => at <= area.start.row && end >= area.end.row,
                        Axis::Cols => at <= area.start.col && end >= area.end.col,
                    }
                } else {
                    r.contains_range(&area)
                };
            if apart(&area) || gone {
                return Err(ras_i18n::tr!(
                    "選択したセルはピボットテーブルに影響するため、この変更を加えることはできません。ピボットテーブルを動かすか削除してから行ってください。",
                    "This change cannot be made to the selected cells because it would affect a PivotTable. Move or delete the PivotTable first."
                )
                .into());
            }
        }
        if !whole {
            if self
                .merges(si)
                .any(|m| m.intersects(&reach) && !reach.contains_range(&m))
            {
                return Err(ras_i18n::tr!(
                    "この操作は結合したセルには行えません。",
                    "This operation cannot be done on merged cells."
                )
                .into());
            }
            if self
                .table_ranges(si)
                .any(|t| t.intersects(&reach) && !reach.contains_range(&t))
            {
                return Err(
                    ras_i18n::tr!("テーブル内のセルを移動しようとしているため、この操作は実行できません。", "This operation is not allowed. The operation is attempting to shift cells in a table on your worksheet.").into(),
                );
            }
        }
        if whole && !insert && matches!(axis, Axis::Rows) {
            // The row of a table's headings, deleted with only some of its rows: the names of
            // its columns would not be the cells above them any more.
            let headed = self
                .file
                .sheet_collection()
                .get(si)
                .into_iter()
                .flat_map(|ws| {
                    spreadsheet_calc::tables(ws)
                        .filter(|(_, t)| t.header_row_count() > 0)
                        .map(|(_, t)| spreadsheet_calc::table_range(t))
                });
            for t in headed {
                let head = t.start.row;
                if at <= head && head <= end && !(at <= head && end >= t.end.row) {
                    return Err(ras_i18n::tr!(
                        "テーブルの見出しの行は削除できません。テーブルの行をすべて削除するか、テーブルの見出しの行をオフにしてください。",
                        "The header row of a table cannot be deleted. Delete all the rows of the table, or turn its header row off."
                    )
                    .into());
                }
            }
        }
        Ok(())
    }

    /// Notes the formulas whose references to the cells of sheet `target` `edit` moves, as
    /// they are now, for who keeps them ([`Book::keep_refs`]) or draws them again: the file
    /// rewrites them itself.
    fn note_refs(&mut self, target_si: usize, target: &str, edit: &Edit) {
        if self.refs_kept.is_none() && self.touched.is_none() {
            return;
        }
        for si in 0..self.sheets.len() {
            let host = self.sheet_name(si).unwrap_or_default().to_string();
            for (at, old) in self.formulas(si) {
                let changes = old
                    .with_expr(|e| adjust_if_changed(e, &host, target, edit).is_some())
                    .unwrap_or(false);
                if !changes {
                    continue;
                }
                if let Some(kept) = &mut self.refs_kept {
                    kept.cells.push((si, at, Some(old)));
                }
                // (Listed where the cell is after the edit.)
                if let Some(t) = &mut self.touched {
                    let to = match si == target_si {
                        true => moved(RangeRef::cell(at), edit).map(|r| r.start),
                        false => Some(at),
                    };
                    if let Some(to) = to {
                        t.push((si, to));
                    }
                }
            }
        }
    }

    /// Rewrites the references of every formula and name to the cells of sheet `target` that
    /// `edit` moves (cells moved to another place: the file is not edited).
    pub(super) fn adjust_refs(&mut self, target: &str, edit: &Edit) {
        let names: Vec<String> = self
            .file
            .sheet_collection()
            .iter()
            .map(|ws| ws.name().to_string())
            .collect();
        for (si, host) in names.iter().enumerate() {
            let Ok(ws) = self.file.sheet_mut(si) else {
                continue;
            };
            let mut written = Vec::new();
            for (col, row, c) in ws.cells_mut() {
                let Some(old) = super::grid::parsed_arc(c) else {
                    continue;
                };
                let Some(e) = old
                    .with_expr(|e| adjust_if_changed(e, host, target, edit))
                    .flatten()
                else {
                    continue;
                };
                let mut new = gm::Formula::from_expr(e);
                new.array = old.array;
                new.dynamic = old.dynamic;
                // (The text the file has of it is written when the file is saved.)
                // (Where the cell is now, though it may be about to move: the cells that move
                // together still read as one shape.)
                let at = super::at_of(col, row);
                self.shapes.share(&mut new, at);
                if let Some(f) = c.cell_value_mut().formula_obj_mut() {
                    f.set_parsed(Some(super::grid::kept(Arc::new(new))));
                }
                if let Some(kept) = &mut self.refs_kept {
                    kept.cells.push((si, at, Some(old)));
                }
                written.push(at);
            }
            // (Their formulas are written otherwise: drawn again.)
            if let Some(t) = &mut self.touched {
                t.extend(written.into_iter().map(|at| (si, at)));
            }
        }
        let names_before = self.defined();
        let mut defined = names_before.clone();
        for n in &mut defined {
            let host = n
                .scope
                .and_then(|s| names.get(s))
                .map(String::as_str)
                .unwrap_or("\u{0}");
            if let Ok(e) = gridcraft_formula::parse(&n.formula)
                && let Some(new) = adjust_if_changed(&e, host, target, edit)
            {
                n.formula = gridcraft_formula::print(&new);
            }
        }
        self.names = Names::default();
        if defined == names_before {
            self.rebuild_values();
        } else {
            self.set_defined(defined);
            // (The names the page lists are others.)
            if let Some(kept) = &mut self.refs_kept
                && kept.names.is_none()
            {
                kept.names = Some(names_before);
            }
            self.rebuild_all();
        }
    }

    /// Gives the cells inserted the format of the line before them (above, or to the left), or
    /// of the line after them (`from_after`, and when they are first), as Excel does.
    fn format_inserted(
        &mut self,
        si: usize,
        axis: Axis,
        at: u32,
        count: u32,
        band: Option<(u32, u32)>,
        from_after: bool,
    ) {
        let max = if axis == Axis::Rows {
            MAX_ROWS
        } else {
            MAX_COLS
        };
        let from = if from_after || at == 0 {
            at + count
        } else {
            at - 1
        };
        if from >= max {
            return;
        }
        let Ok(ws) = self.file.sheet_mut(si) else {
            return;
        };
        let inside = |other: u32| band.is_none_or(|(lo, hi)| lo <= other && other <= hi);
        // (row, column) of a line and its place along it.
        let cell = |line: u32, other: u32| {
            if axis == Axis::Rows {
                CellRef::new(line, other)
            } else {
                CellRef::new(other, line)
            }
        };
        let styles: Vec<(u32, umya_spreadsheet::Style)> = ws
            .cells()
            .filter_map(|(col, row, c)| {
                let (row, col) = (row - 1, col - 1);
                let (line, other) = if axis == Axis::Rows {
                    (row, col)
                } else {
                    (col, row)
                };
                (line == from && inside(other) && *c.style() != umya_spreadsheet::Style::default())
                    .then(|| (other, c.style().clone()))
            })
            .collect();
        for n in at..at + count {
            for (other, style) in &styles {
                ws.cell_mut(coord(cell(n, *other))).set_style(style.clone());
            }
        }
        if band.is_some() {
            return;
        }
        if axis == Axis::Cols {
            if let Some(src) = ws.column_dimension_by_number(from + 1).cloned() {
                for n in at..at + count {
                    let mut c = src.clone();
                    c.set_col_num(n + 1);
                    c.set_hidden(false);
                    *ws.column_dimension_by_number_mut(n + 1) = c;
                }
            }
        } else if let Some(src) = ws.row_dimension(from + 1) {
            let (height, custom, style) = (src.height(), src.custom_height(), src.style().clone());
            for n in at..at + count {
                let row = ws.row_dimension_mut(n + 1);
                if custom {
                    row.set_height(height);
                    row.set_custom_height(true);
                }
                if style != umya_spreadsheet::Style::default() {
                    row.set_style(style.clone());
                }
            }
        }
    }
}
