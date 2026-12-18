//! A workbook kept open by the page that edits it (RAS on web), and the edits a page or a
//! program makes on a workbook it has open: every edit is made on the workbook read (its model,
//! [`model::edit_book`]), never on its file, which is written once it is needed (to save it).
//!
//! What undoes an edit is what it changed, as it was before, taken before it is made (RAS
//! ROADMAP #77): the cells of a range, the sizes of rows and columns, the formulas whose
//! references moved, and the parts of the sheets and of the workbook as spreadsheet-core's
//! commands put them back ([`umya_spreadsheet::command`]); or the edit that undoes it (the rows
//! inserted are deleted, a sheet renamed is renamed again). Putting each back gives what puts
//! it back again (redo). The workbook is neither copied, nor written and read again.

use super::*;
use crate::book::live::{
    Changes, Saved, SavedFilter, SavedFormulas, SavedLines, SavedMerges, SavedSheetLines,
    SavedStyles, around,
};
use umya_spreadsheet::command::{BookPart, Command, SheetPart};

/// A workbook read from a file, and what was edited of it since.
pub struct Live {
    /// The file the workbook was read from, or written last ([`Live::write`]).
    base: Vec<u8>,
    kept: Kept,
    editing: Editing,
    /// The workbook is no longer what the file has.
    dirty: bool,
}

/// The edits made on a workbook, the same whether a program has it open (RAS on web's macros)
/// or not ([`Live`]).
#[derive(Default)]
pub struct Editing {
    /// The sheets whose formulas the edits had calculated, not told yet
    /// ([`Editing::take_calculated`]): noted for a program's workbook only
    /// ([`Editing::for_program`]).
    calculated: Option<Vec<usize>>,
}

impl Editing {
    pub fn new() -> Editing {
        Editing::default()
    }

    /// For the workbook a program has open (RAS on web's macros): the sheets its edits
    /// calculate are noted for its `Calculate` events.
    pub fn for_program() -> Editing {
        Editing {
            calculated: Some(Vec::new()),
        }
    }

    /// The sheets whose formulas the edits made since this was last asked had calculated (as
    /// [`Book::calculated_sheets`] tells of the cells written otherwise): for the `Calculate`
    /// events of a program that has the workbook open.
    pub fn take_calculated(&mut self) -> Vec<usize> {
        self.calculated
            .as_mut()
            .map(std::mem::take)
            .unwrap_or_default()
    }

    /// Makes the edits `ops` on `book`: what to undo them with, and what changed. An edit
    /// refused (an input rule, a formula that cannot be read) leaves the workbook as it was.
    pub fn edit(&mut self, book: &mut Book, ops: &[Op]) -> Result<(Undo, Changes)> {
        let tell = self.calculated.is_some();
        let (undo, changes, calculated) = edit_on(book, ops, tell)?;
        if let Some(list) = &mut self.calculated {
            for si in calculated {
                if !list.contains(&si) {
                    list.push(si);
                }
            }
        }
        Ok((undo, changes))
    }

    /// Puts back what the edits `undo` is of changed: what to make the edits again with (as it
    /// undoes them: given to this again), and what changed. The edits are undone from the last
    /// one, and made again in their order. Refused (what it puts back is no longer there), the
    /// workbook is as it was.
    pub fn undo(&mut self, book: &mut Book, undo: Undo) -> Result<(Undo, Changes)> {
        let japanese = japanese(book);
        let again = as_japanese(japanese, || undo.restore(book));
        let again = match again {
            Ok(again) => again,
            Err(e) => {
                book.take_changes();
                return Err(e);
            }
        };
        let mut changes = book.take_changes();
        again.tell(&mut changes);
        Ok((again, changes))
    }
}

/// What a group of edits changed, as it was before, to undo it ([`Editing::undo`]): in the
/// order it was kept, which is the order the edits were made in.
pub struct Undo {
    steps: Vec<Step>,
    /// The formats of the cells were changed: the cells around them are drawn again as well
    /// (they draw the borders between them).
    formats: bool,
    /// The sheets whose rows or columns it gives their sizes back.
    sized: Vec<usize>,
    /// The sheets whose rows or columns it gives their formats back.
    styled: Vec<usize>,
    /// It only gives cells their formats back, and they hold and show what they do
    /// ([`looks`]).
    looks: bool,
    /// What else the edits change that a page draws: the same for them undone.
    redraw: Redraw,
}

/// What an edit changes that a page draws, besides the cells the workbook notes
/// ([`Book::take_changes`]).
#[derive(Clone, Default)]
struct Redraw {
    /// The sheets whose objects (shapes, pictures, charts, controls, notes) are others.
    objects: Vec<usize>,
    /// The sheets whose settings are others (panes, how they are shown, the color of the tab,
    /// the protection, the page setup, the input rules, the conditional formats): what the
    /// page has of them besides their cells.
    heads: Vec<usize>,
    /// Of `heads`, the sheets whose conditional formats are others.
    cond: Vec<usize>,
    /// The names of the workbook are others (the page lists them).
    names: bool,
    /// The protection of the workbook is another.
    book: bool,
    /// The sheets are others (added, removed, moved, renamed; cells inserted, deleted): the
    /// workbook is drawn again whole.
    whole: bool,
}

impl Redraw {
    fn sheet(list: &mut Vec<usize>, si: usize) {
        if !list.contains(&si) {
            list.push(si);
        }
    }
}

/// One thing an edit changed, as it was before.
enum Step {
    /// The cells written to.
    Cells(Saved),
    /// The sizes of rows and columns (and their formats).
    Lines(SavedLines),
    /// The merged cells of a sheet.
    Merges(SavedMerges),
    /// The formats of cells (of edits that change formats only).
    Styles(SavedStyles),
    /// The formulas whose references cells moved changed, and the names.
    Refs(SavedFormulas),
    /// The filter of a sheet.
    Filter(SavedFilter),
    /// Every row and column of a sheet (sizes, hidden, groups).
    SheetLines(SavedSheetLines),
    /// Parts of sheets and of the workbook, cells, sheets, as spreadsheet-core puts them back
    /// ([`Book::run_command`]).
    Command(Command),
    /// Rows (columns) sorted: the order that puts them back ([`Book::sort_back`]).
    Order(crate::book::live::Order),
    /// The edit that undoes it (rows deleted of those inserted, a sheet renamed again).
    Op(Box<Op>),
    /// Steps put back from the last (what an edit made again took).
    Group(Vec<Step>),
    /// The settings of the calculation (`calcPr`), as the file had them.
    Calc(Box<umya_spreadsheet::CalculationProperties>),
}

impl Step {
    /// Puts it back: what puts it back again as it was just before. `looks`: the formats put
    /// back leave what the cells hold and show as it is.
    fn restore(self, book: &mut Book, formats: bool, looks: bool) -> Result<Step> {
        Ok(match self {
            Step::Cells(s) => {
                if formats {
                    let (si, range) = s.at();
                    book.mark_changed(si, around(range));
                }
                Step::Cells(book.restore_cells(s))
            }
            Step::Lines(l) => Step::Lines(book.restore_lines(l)),
            Step::Refs(r) => Step::Refs(book.restore_refs(r)),
            Step::Filter(f) => Step::Filter(book.restore_filter(f)),
            Step::SheetLines(l) => Step::SheetLines(book.restore_sheet_lines(l)),
            Step::Merges(m) => Step::Merges(book.restore_merges(m)),
            Step::Styles(s) => {
                let (si, range) = s.at();
                if looks {
                    book.mark_looks(si, drawn_again(range));
                } else {
                    book.mark_changed(si, drawn_again(range));
                }
                Step::Styles(book.restore_styles(s))
            }
            Step::Command(c) => Step::Command(book.run_command(c)?),
            Step::Order(o) => Step::Order(book.sort_back(&o)?),
            Step::Calc(p) => Step::Calc(Box::new(book.put_calculation(*p))),
            Step::Op(op) => {
                let mut steps = Vec::new();
                on_model(book, &op, &mut steps, &mut Redraw::default())?;
                Step::Group(steps)
            }
            Step::Group(steps) => Step::Group(restore_all(book, steps, formats, looks)?),
        })
    }
}

/// Puts back the steps `steps` (taken in the order of the edits), from the last: what puts
/// them back again, in the order they were put back. One that cannot be put back (what it puts
/// back is no longer there) leaves the workbook as it was, those put back before it made again.
fn restore_all(book: &mut Book, steps: Vec<Step>, formats: bool, looks: bool) -> Result<Vec<Step>> {
    let mut again = Vec::with_capacity(steps.len());
    for step in steps.into_iter().rev() {
        match step.restore(book, formats, looks) {
            Ok(back) => again.push(back),
            Err(e) => {
                // (Made again: the workbook is as the edits left it.)
                for back in again.into_iter().rev() {
                    drop(back.restore(book, formats, looks));
                }
                return Err(e);
            }
        }
    }
    Ok(again)
}

impl Undo {
    fn of(ops: &[Op]) -> Undo {
        Undo {
            steps: Vec::new(),
            formats: ops
                .iter()
                .any(|op| pastes(op) || moves(op) || matches!(op, Op::Sort { .. })),
            sized: Vec::new(),
            styled: Vec::new(),
            // (With the rows fitted to the fonts, which are no cells.)
            looks: ops
                .iter()
                .all(|op| looks(op) || matches!(op, Op::Fit { .. })),
            redraw: Redraw::default(),
        }
    }

    /// Puts back in `book` what the edits changed, from what they changed last: what to put it
    /// back again with as it was just before (redo). Refused, the workbook is as it was.
    fn restore(self, book: &mut Book) -> Result<Undo> {
        let (formats, looks) = (self.formats, self.looks);
        for si in &self.styled {
            book.mark_styled(*si);
        }
        let steps = restore_all(book, self.steps, formats, looks)?;
        Ok(Undo {
            steps,
            formats,
            sized: self.sized,
            styled: self.styled,
            looks,
            redraw: self.redraw,
        })
    }

    /// The sheets whose rows or columns it gives their sizes back.
    pub fn sized(&self) -> Vec<usize> {
        self.sized.clone()
    }

    /// What else than the cells the edits (or putting them back) changed, told in `changes`.
    fn tell(&self, changes: &mut Changes) {
        changes.sized.extend(self.sized.iter().copied());
        changes.sized.sort_unstable();
        changes.sized.dedup();
        let r = &self.redraw;
        changes.all |= r.whole;
        changes.names |= r.names;
        changes.book |= r.book;
        for si in &r.objects {
            Redraw::sheet(&mut changes.objects, *si);
        }
        for si in &r.heads {
            Redraw::sheet(&mut changes.heads, *si);
            // (The sheet is drawn again: what it has besides its cells with it.)
            Redraw::sheet(&mut changes.styled, *si);
        }
        for si in &r.cond {
            Redraw::sheet(&mut changes.cond, *si);
        }
    }
}

/// The sheet of an edit that may change any row or column of it and nothing else: rows or
/// columns grouped or ungrouped, a group folded or unfolded, the levels shown, the outline
/// cleared, the standard width, rows or columns fitted to what they hold.
fn outlines(op: &Op) -> Option<&String> {
    match op {
        Op::Group { sheet, .. } | Op::StandardWidth { sheet, .. } | Op::AutoFit { sheet, .. } => {
            Some(sheet)
        }
        Op::Outline { sheet, change } if !matches!(change, OutlineChange::Summary { .. }) => {
            Some(sheet)
        }
        _ => None,
    }
}

/// Whether `op` sorts rows, or puts the filter of a sheet, takes it away or gives it what a
/// column filters by (not a table's filter: [`on_model`]).
fn filters(op: &Op) -> bool {
    matches!(
        op,
        Op::Sort { .. } | Op::Filter { .. } | Op::FilterBy { table: None, .. }
    )
}

/// Whether `op` gives rows or columns a size (0 hides them), hides them or shows them again,
/// or fits rows to their fonts, and nothing else.
fn sizes(op: &Op) -> bool {
    matches!(op, Op::Size { .. } | Op::Hide { .. } | Op::Fit { .. })
}

/// Whether `op` moves cells (切り取り and 貼り付け) of a range only (not whole rows or
/// columns), within the sheets: the cells it moves from and to, and the formulas and names
/// whose references it changes.
fn moves(op: &Op) -> bool {
    match op {
        Op::Move { from, to, .. } => {
            !from.is_full_rows()
                && !from.is_full_cols()
                && sized(*to, from.height(), from.width()).is_ok()
        }
        _ => false,
    }
}

/// The range whose formats `op` changes, when it changes nothing else: formats given to cells,
/// to whole rows or columns (which keep them as theirs), and the formats of whole rows or
/// columns cleared. Undone by putting the formats back ([`Book::save_styles`]), which reads
/// only the cells there are. Not a cell style (made on the model: it may add one to the
/// workbook's).
fn styles(op: &Op) -> Option<RangeRef> {
    match op {
        Op::Format { range, set, .. } if !set.iter().any(|(k, _)| k == "style") => Some(*range),
        Op::ClearFormats { range, .. } if range.is_full_rows() || range.is_full_cols() => {
            Some(*range)
        }
        _ => None,
    }
}

/// Whether `op` gives cells formats that leave what they hold and show as it is: how they
/// look only (not a number format, nor a cell style, which may bring one).
fn looks(op: &Op) -> bool {
    const KEYS: [&str; 21] = [
        "bold",
        "italic",
        "underline",
        "strike",
        "superscript",
        "subscript",
        "fontName",
        "fontSize",
        "color",
        "fill",
        "pattern",
        "align",
        "valign",
        "wrap",
        "shrink",
        "indent",
        "orientation",
        "readingOrder",
        "border",
        "borders",
        "locked",
    ];
    matches!(op, Op::Format { set, .. } if set.iter().all(|(key, _)| KEYS.contains(&key.as_str())))
}

/// The cells drawn again when the formats of `range` change: with those around it (they draw
/// the borders between them), which the page draws again itself where the cells are many (it
/// draws the rows before and after those of the cells whose formats changed).
fn drawn_again(range: RangeRef) -> RangeRef {
    if range.is_full_rows() || range.is_full_cols() || range.count() > 4096 {
        range
    } else {
        around(range)
    }
}

/// Whether `op` pastes cells, fills them, clears their formats or merges them, and writes so to
/// the cells of a range only (not to whole rows or columns, whose formats are their own; not
/// the widths of columns nor input rules): the cells [`pasted`] tells, and the merged cells of
/// their sheet.
fn pastes(op: &Op) -> bool {
    let fine = |r: &RangeRef| !r.is_full_rows() && !r.is_full_cols();
    match op {
        Op::Fill { range, .. } | Op::ClearFormats { range, .. } | Op::Merge { range, .. } => {
            fine(range)
        }
        Op::Autofill { from, to, .. } => fine(from) && fine(to),
        Op::Copy { from, .. } => fine(from) && pasted(op).is_some_and(|r| fine(&r)),
        Op::PasteSpecial { from, paste, .. } => {
            !matches!(paste.what, PasteWhat::ColumnWidths | PasteWhat::Validation)
                && fine(from)
                && pasted(op).is_some_and(|r| fine(&r))
        }
        _ => false,
    }
}

/// The cells an edit [`pastes`] tells of writes to (on the sheet it names).
fn pasted(op: &Op) -> Option<RangeRef> {
    match op {
        Op::Fill { range, .. } | Op::ClearFormats { range, .. } | Op::Merge { range, .. } => {
            Some(*range)
        }
        Op::Autofill { to, .. } => Some(*to),
        Op::Copy { from, to, .. } => paste_target(*from, *to, &Paste::all())
            .ok()
            .map(|t| t.cells),
        Op::PasteSpecial {
            from, to, paste, ..
        } => paste_target(*from, *to, paste).ok().map(|t| t.cells),
        _ => None,
    }
}

/// Whether `op` is made in place on `book` as it is ([`run_ops`]): what is typed into cells
/// (and cells cleared), the formats given to cells, to rows and to columns ([`styles`]), cells
/// pasted, filled or merged ([`pastes`]), or moved ([`moves`]), which change nothing but those
/// cells and what is calculated from them; the sizes given to rows and columns, those hidden
/// and shown again ([`sizes`]); rows sorted, filtered, grouped. The others are made on the
/// model as `patch::apply` makes them, what they change taken before ([`on_model`]).
fn in_place(book: &mut Book, op: &Op) -> bool {
    let cells = matches!(
        op,
        Op::Set { .. }
            | Op::Values { .. }
            | Op::Clear { .. }
            | Op::Rich { .. }
            | Op::RemoveDuplicates { .. }
            | Op::TextToColumns { .. }
            | Op::Validate { .. }
    ) || styles(op).is_some()
        || pastes(op)
        || moves(op)
        || sizes(op)
        || filters(op)
        || outlines(op).is_some();
    cells
        && !match op {
            // (Rows another filter hides, a table's or an advanced one, are shown again by the
            // sheet's: made on the model, the filters taken with them.)
            Op::Filter { sheet, .. } | Op::FilterBy { sheet, .. } => {
                sheet_index(book, sheet).is_ok_and(|si| book.filtered_otherwise(si))
            }
            _ => false,
        }
}

/// The cells the edit `op` writes to.
fn target(book: &Book, op: &Op) -> Result<Option<(usize, RangeRef)>> {
    Ok(match op {
        Op::Set { sheet, range, .. }
        | Op::Clear { sheet, range }
        | Op::Rich { sheet, range, .. }
        | Op::Format { sheet, range, .. } => Some((sheet_index(book, sheet)?, *range)),
        Op::Fill { sheet, .. }
        | Op::ClearFormats { sheet, .. }
        | Op::Merge { sheet, .. }
        | Op::Autofill { sheet, .. }
        | Op::Copy { sheet, .. }
        | Op::PasteSpecial { sheet, .. } => match pasted(op) {
            Some(range) => Some((sheet_index(book, sheet)?, range)),
            None => None,
        },
        Op::Values { sheet, at, rows } => {
            let width = rows.iter().map(Vec::len).max().unwrap_or(0);
            if width == 0 {
                None
            } else {
                let range = sized(*at, rows.len() as u32, width as u32)?;
                Some((sheet_index(book, sheet)?, range))
            }
        }
        _ => None,
    })
}

/// Makes `op`, which changes formats only ([`styles`]), on `book`: what puts the formats back
/// is added to `undo`, and what is to be drawn again is noted ([`Book::take_changes`]).
fn restyle(
    book: &mut Book,
    op: &Op,
    undo: &mut Undo,
    written: &mut Vec<(usize, RangeRef)>,
) -> Result<()> {
    let (Some(range), Op::Format { sheet, .. } | Op::ClearFormats { sheet, .. }) = (styles(op), op)
    else {
        return Ok(());
    };
    let si = sheet_index(book, sheet)?;
    undo.steps.push(Step::Styles(book.save_styles(si, range)));
    // The formats of whole rows and columns are the rows' and the columns' own.
    if range.is_full_cols() {
        undo.steps.push(Step::Lines(book.save_lines(si, true, &[])));
    } else if range.is_full_rows() {
        let rows: Vec<u32> = (range.start.row..=range.end.row).collect();
        undo.steps
            .push(Step::Lines(book.save_lines(si, false, &rows)));
    }
    if range.is_full_cols() || range.is_full_rows() {
        if !undo.styled.contains(&si) {
            undo.styled.push(si);
        }
        book.mark_styled(si);
        // (Clearing the formats takes merged cells apart.)
        if matches!(op, Op::ClearFormats { .. }) {
            undo.steps.push(Step::Merges(book.save_merges(si)));
        }
    }
    run(book, op, written, &mut None)?;
    if looks(op) {
        book.mark_looks(si, drawn_again(range));
    } else {
        book.mark_changed(si, drawn_again(range));
    }
    Ok(())
}

/// Makes the edits `ops` on `book`: what to undo them with, the cells that changed, and the
/// sheets whose formulas they calculated (when `tell`). An edit refused (an input rule, a
/// formula that cannot be read) leaves the workbook as it was.
fn edit_on(book: &mut Book, ops: &[Op], tell: bool) -> Result<(Undo, Changes, Vec<usize>)> {
    let mut undo = Undo::of(ops);
    let japanese = japanese(book);
    // (The pivot caches refreshed when their sources change, 自動更新: what their sources hold
    // before the edits. Those the edits changed are refreshed with them, undone with them.)
    let watched = book.auto_sources();
    let out = as_japanese(japanese, || {
        run_ops(book, ops, &mut undo)?;
        if let Some(back) = book.refresh_changed(watched) {
            undo.steps.push(Step::Command(back));
            undo.redraw.whole = true;
        }
        Ok(())
    });
    match out {
        Ok(()) => {
            // (What it calculates, before it is calculated.)
            let calculated = if tell {
                book.calculated_sheets()
            } else {
                Vec::new()
            };
            let mut changes = book.take_changes();
            undo.tell(&mut changes);
            Ok((undo, changes, calculated))
        }
        Err(e) => {
            // (As it was: what was changed so far put back.)
            drop(as_japanese(japanese, || undo.restore(book)));
            book.take_changes();
            Err(e)
        }
    }
}

/// Makes the edits `ops` on `book`, what undoes them added to `undo` as they are made.
fn run_ops(book: &mut Book, ops: &[Op], undo: &mut Undo) -> Result<()> {
    let (mut written, mut moved) = (Vec::new(), None);
    let written = &mut written;
    for op in ops {
        if !in_place(book, op) {
            on_model(book, op, &mut undo.steps, &mut undo.redraw)?;
            continue;
        }
        // (The objects placed by the sizes of the rows and columns of their sheets: where
        // they are, taken to be put back, and placed again once the sizes changed.)
        let placed = match sizes(op) || outlines(op).is_some() || filters(op) {
            true => model::placed_by_sizes(book),
            false => Vec::new(),
        };
        for (si, _) in &placed {
            undo.steps
                .push(parts_now(book, *si, &[SheetPart::Drawing])?);
        }
        let out = in_place_one(book, op, undo, written, &mut moved);
        for si in model::place_again(book, placed) {
            Redraw::sheet(&mut undo.redraw.objects, si);
        }
        out?;
    }
    Ok(())
}

/// Makes the edit `op`, made in place ([`in_place`]), on `book`.
fn in_place_one(
    book: &mut Book,
    op: &Op,
    undo: &mut Undo,
    written: &mut Vec<(usize, RangeRef)>,
    moved: &mut Option<(usize, gridcraft_formula::adjust::Edit)>,
) -> Result<()> {
    {
        // (The sizes of the rows and columns as they are, to give them back.)
        match op {
            Op::Size {
                sheet,
                range,
                columns,
                ..
            }
            | Op::Hide {
                sheet,
                range,
                columns,
                ..
            } => {
                let rows: Vec<u32> = if *columns {
                    Vec::new()
                } else {
                    (range.start.row..=range.end.row).collect()
                };
                let si = sheet_index(book, sheet)?;
                let lines = book.save_lines(si, *columns, &rows);
                undo.steps.push(Step::Lines(lines));
                undo.sized.push(si);
            }
            Op::Fit { sheet, rows } => {
                let rows: Vec<u32> = rows.iter().map(|(r, _)| *r).collect();
                let si = sheet_index(book, sheet)?;
                let lines = book.save_lines(si, false, &rows);
                undo.steps.push(Step::Lines(lines));
                undo.sized.push(si);
            }
            _ => {}
        }
        // The groups of rows or columns, the standard width, rows or columns fitted, and rows
        // or columns hidden or shown where they are grouped (which folds and unfolds the
        // groups): any row or column may change.
        let grouped = match op {
            Op::Size { sheet, columns, .. } | Op::Hide { sheet, columns, .. } => {
                Some((sheet, *columns))
            }
            _ => None,
        };
        let sheet = match (outlines(op), grouped) {
            (Some(sheet), _) => Some(sheet),
            (None, Some((sheet, columns)))
                if book.lines_grouped(sheet_index(book, sheet)?, columns) =>
            {
                Some(sheet)
            }
            _ => None,
        };
        if let Some(sheet) = sheet {
            let si = sheet_index(book, sheet)?;
            undo.steps.push(Step::SheetLines(book.save_sheet_lines(si)));
            if !undo.sized.contains(&si) {
                undo.sized.push(si);
            }
            if outlines(op).is_some() {
                run(book, op, written, moved)?;
                return Ok(());
            }
        }
        // Duplicates taken out of rows: the cells of the rows, which move up.
        if let Op::RemoveDuplicates {
            sheet,
            range,
            columns,
            header,
        } = op
        {
            let si = sheet_index(book, sheet)?;
            let rows = deduped_rows(book, si, *range, columns.as_deref(), *header)?;
            if let Some((rows, _)) = rows {
                undo.steps.push(Step::Cells(book.save_cells(si, rows)));
            }
            run(book, op, written, moved)?;
            if let Some((rows, _)) = rows {
                book.mark_changed(si, around(rows));
            }
            return Ok(());
        }
        // Texts taken apart into columns: the cells of their rows from where they are entered.
        if let Op::TextToColumns {
            sheet, range, to, ..
        } = op
        {
            let si = sheet_index(book, sheet)?;
            let first = to.map_or(range.start.col, |to| to.col);
            let top = to.map_or(range.start.row, |to| to.row);
            let reach = RangeRef::new(
                CellRef::new(top, first),
                CellRef::new((top + range.height() - 1).min(MAX_ROWS - 1), MAX_COLS - 1),
            );
            undo.steps.push(Step::Cells(book.save_cells(si, reach)));
            run(book, op, written, moved)?;
            return Ok(());
        }
        if let Op::Validate { sheet, range } = op {
            let si = sheet_index(book, sheet)?;
            let rules = book.validation_rules(si);
            if let Some(message) = book.refused(si, &rules, *range) {
                return Err(message);
            }
            return Ok(());
        }
        // Formats only: the formats of the cells there are, and those of the rows or the
        // columns when they are given to them (whole rows, whole columns).
        if styles(op).is_some() {
            restyle(book, op, undo, written)?;
            return Ok(());
        }
        // Cells moved: those they leave and those they go to, and the formulas and names
        // whose references follow them.
        if let Op::Move {
            sheet,
            from_sheet,
            from,
            to,
        } = op
        {
            let (fi, ti) = (sheet_index(book, from_sheet)?, sheet_index(book, sheet)?);
            let target = sized(*to, from.height(), from.width())?;
            undo.steps.push(Step::Cells(book.save_cells(fi, *from)));
            undo.steps.push(Step::Cells(book.save_cells(ti, target)));
            undo.steps.push(Step::Merges(book.save_merges(fi)));
            if ti != fi {
                undo.steps.push(Step::Merges(book.save_merges(ti)));
            }
            book.keep_refs();
            let out = run(book, op, written, moved);
            // (Put back first: the cells moved are put back after them.)
            undo.steps.push(Step::Refs(book.take_refs()));
            out?;
            book.mark_changed(fi, around(*from));
            book.mark_changed(ti, around(target));
            return Ok(());
        }
        // Rows sorted: their cells, which go to other rows with their formats.
        if let Op::Sort {
            sheet,
            range,
            keys,
            header,
        } = op
        {
            let si = sheet_index(book, sheet)?;
            let rows = sorted_rows(book, si, *range, keys, *header)?;
            // While the cells that change are listed, the rows are told as moved (the page
            // moves those it has) and put back in their places by the order they took; else
            // their cells are saved and drawn again.
            if book.tracks_changes() {
                // (Not one a macro sorted before.)
                book.take_order();
                run(book, op, written, moved)?;
                if let Some(order) = book.take_order() {
                    undo.steps.push(Step::Order(order));
                }
                return Ok(());
            }
            if let Some(rows) = rows {
                undo.steps.push(Step::Cells(book.save_cells(si, rows)));
            }
            run(book, op, written, moved)?;
            if let Some(rows) = rows {
                book.mark_changed(si, around(rows));
            }
            return Ok(());
        }
        // The filter put, taken away or given what a column filters by: the filter, and the
        // rows it hides and shows (those of the range it was on, and of the one it is on).
        if let Op::Filter { sheet, .. } | Op::FilterBy { sheet, .. } = op {
            let si = sheet_index(book, sheet)?;
            let was = book.filter_rows(si);
            let filter = book.save_filter(si);
            let lines = book.save_lines(si, false, &was);
            let out = run(book, op, written, moved);
            let mut now = book.filter_rows(si);
            now.retain(|r| was.binary_search(r).is_err());
            // (Put back first: the rows of the range it is on now, which it left shown.)
            if !now.is_empty() {
                undo.steps
                    .push(Step::Lines(book.save_lines(si, false, &now)));
            }
            undo.steps.push(Step::Lines(lines));
            undo.steps.push(Step::Filter(filter));
            undo.sized.push(si);
            out?;
            return Ok(());
        }
        if let Some((si, range)) = target(book, op)? {
            // (A clearing saves only the cells there are; what is typed, every cell of its
            // range, which is checked before.)
            if !matches!(op, Op::Clear { .. }) {
                limit(range.count())?;
            }
            undo.steps.push(Step::Cells(book.save_cells(si, range)));
            // (Cells pasted bring their merged cells, and take apart those they are
            // pasted on.)
            if pastes(op) {
                undo.steps.push(Step::Merges(book.save_merges(si)));
            }
        }
        run(book, op, written, moved)?;
        // (The runs are the file's cells' only: their cells drawn again, the text the same.)
        if let Op::Rich { sheet, range, .. } = op {
            book.mark_changed(sheet_index(book, sheet)?, *range);
        }
        // (The cells are not noted as written to where their formats only differ.)
        if pastes(op)
            && let Some((si, range)) = target(book, op)?
        {
            book.mark_changed(si, around(range));
        }
    }
    Ok(())
}

/// The command that puts the parts `parts` of the sheet `si` back as they are now.
fn parts_now(book: &Book, si: usize, parts: &[SheetPart]) -> Result<Step> {
    book.workbook()
        .sheet_parts_now(si, parts)
        .map(Step::Command)
        .map_err(|e| e.to_string())
}

/// The command that puts the parts `parts` of the workbook back as they are now.
fn book_now(book: &Book, parts: &[BookPart]) -> Step {
    Step::Command(book.workbook().book_parts_now(parts))
}

/// The name of the sheet `si` now.
fn name_of(book: &Book, si: usize) -> String {
    book.sheet_name(si).unwrap_or_default().to_string()
}

/// The sheet an edit of the sheets names (by its code name, else by its tab's name, as
/// [`ras_ovba::SheetEdit`] names them).
fn sheet_named(book: &Book, name: &str) -> Result<usize> {
    let same = |a: &str, b: &str| a.to_lowercase() == b.to_lowercase();
    (0..book.sheet_count())
        .find(|&si| book.code_name(si).is_some_and(|c| same(&c, name)))
        .or_else(|| book.find_sheet(name))
        .ok_or_else(|| ras_i18n::trf!("シート `{name}` がありません", "No sheet `{name}`"))
}

/// The range of the table `name` of the sheet `si`.
fn table_area(book: &Book, si: usize, name: &str) -> Option<RangeRef> {
    let ws = book.workbook().sheet(si).ok()?;
    let t = ws.tables().iter().find(|t| {
        t.name().eq_ignore_ascii_case(name) || t.display_name().eq_ignore_ascii_case(name)
    })?;
    let (start, end) = t.area();
    Some(RangeRef::new(
        CellRef::new(start.row_num() - 1, start.col_num() - 1),
        CellRef::new(end.row_num() - 1, end.col_num() - 1),
    ))
}

/// Makes `op` (not made in place: [`in_place`]) on the model, as `patch::apply` makes it
/// ([`model::edit_book`]): what puts back what it changes is added to `steps` (taken before it
/// is made; the edit that undoes it, after), what a page draws again of it to `redraw`. Refused,
/// what it changed is put back.
fn on_model(book: &mut Book, op: &Op, steps: &mut Vec<Step>, redraw: &mut Redraw) -> Result<()> {
    let from = steps.len();
    let out = taken_and_made(book, op, steps, redraw);
    if out.is_err() {
        // (What was taken put back, the last first, in case the edit changed some of it.)
        let taken: Vec<Step> = steps.drain(from..).collect();
        drop(restore_all(book, taken, false, false));
    }
    out
}

/// The cells, the sizes of the rows and columns, the parts of the sheets and the names an edit
/// of the cells of whole rows or columns may change (`targets`: the sheets and the ranges it
/// writes to), taken before it.
fn take_ranges(book: &Book, targets: &[(usize, RangeRef)], steps: &mut Vec<Step>) -> Result<()> {
    let mut sheets: Vec<usize> = Vec::new();
    for (si, range) in targets {
        steps.push(Step::Cells(book.save_cells(*si, *range)));
        if range.is_full_cols() {
            steps.push(Step::Lines(book.save_lines(*si, true, &[])));
        } else if range.is_full_rows() {
            let rows: Vec<u32> = (range.start.row..=range.end.row).collect();
            steps.push(Step::Lines(book.save_lines(*si, false, &rows)));
        }
        Redraw::sheet(&mut sheets, *si);
    }
    for si in sheets {
        steps.push(parts_now(book, si, &SheetPart::ALL)?);
    }
    Ok(())
}

/// What cells inserted or deleted in sheet `si` change besides the cells (which the workbook
/// tells as moved, [`crate::book::live::Shift`]): what the sheet has besides its cells (its
/// merged cells, input rules and conditional formats moved with them), and the names.
fn moved_cells(redraw: &mut Redraw, si: usize) {
    Redraw::sheet(&mut redraw.heads, si);
    Redraw::sheet(&mut redraw.cond, si);
    redraw.names = true;
}

fn taken_and_made(
    book: &mut Book,
    op: &Op,
    steps: &mut Vec<Step>,
    redraw: &mut Redraw,
) -> Result<()> {
    let made = |book: &mut Book| model::edit_book(book, std::slice::from_ref(op));
    // (The formulas whose references the edit changes, as they were.)
    let refs = |book: &mut Book, steps: &mut Vec<Step>| -> Result<()> {
        book.keep_refs();
        let out = made(book);
        steps.push(Step::Refs(book.take_refs()));
        out
    };
    match op {
        // Cells inserted: deleted again, with what the sheet had besides its cells, the names
        // and the formulas as they were.
        Op::Insert {
            sheet,
            range,
            right,
        } => {
            let si = sheet_index(book, sheet)?;
            steps.push(Step::Command(Command::Group(vec![
                book.workbook()
                    .sheet_parts_now(si, &SheetPart::ALL)
                    .map_err(|e| e.to_string())?,
                book.workbook().book_parts_now(&[BookPart::Names]),
            ])));
            refs(book, steps)?;
            steps.push(Step::Op(Box::new(Op::Delete {
                sheet: name_of(book, si),
                range: *range,
                left: *right,
            })));
            moved_cells(redraw, si);
        }
        // Cells deleted: inserted again, with what they held, the sizes of their rows or
        // columns, what the sheets had besides their cells (what refers to them on the
        // others), the names and the formulas as they were.
        Op::Delete { sheet, range, left } => {
            let si = sheet_index(book, sheet)?;
            take_ranges(book, &[(si, *range)], steps)?;
            let mut others = vec![book.workbook().book_parts_now(&[BookPart::Names])];
            for other in (0..book.sheet_count()).filter(|o| *o != si) {
                others.push(
                    book.workbook()
                        .sheet_parts_now(other, &SheetPart::REFERRING)
                        .map_err(|e| e.to_string())?,
                );
            }
            steps.push(Step::Command(Command::Group(others)));
            refs(book, steps)?;
            steps.push(Step::Op(Box::new(Op::Insert {
                sheet: name_of(book, si),
                range: *range,
                right: *left,
            })));
            moved_cells(redraw, si);
        }
        Op::Sheet { edit } => {
            use ras_ovba::SheetEdit;
            redraw.whole = true;
            redraw.names = true;
            match edit {
                // Added, copied: taken out again, with the names, the window of the workbook
                // and its VBA project as they were.
                SheetEdit::Add { .. } | SheetEdit::Copy { .. } => {
                    let before: Vec<String> = (0..book.sheet_count())
                        .map(|si| name_of(book, si))
                        .collect();
                    let back = book.workbook().book_parts_now(&[
                        BookPart::Names,
                        BookPart::Views,
                        BookPart::Macros,
                    ]);
                    made(book)?;
                    let at = (0..book.sheet_count())
                        .find(|si| !before.contains(&name_of(book, *si)))
                        .unwrap_or(book.sheet_count() - 1);
                    steps.push(Step::Command(Command::Group(vec![
                        Command::TakeSheet { at, names: None },
                        back,
                    ])));
                }
                // Removed: put back as it was, with what referred to it.
                SheetEdit::Remove { sheet } => {
                    let si = sheet_named(book, sheet)?;
                    let back = book.sheet_removal_undo(si)?;
                    let project = book.workbook().book_parts_now(&[BookPart::Macros]);
                    made(book)?;
                    steps.push(Step::Command(Command::Group(vec![back, project])));
                }
                // Renamed: renamed again (the formulas and the modules follow).
                SheetEdit::Rename { sheet, .. } => {
                    let si = sheet_named(book, sheet)?;
                    let (name, code) = (name_of(book, si), book.code_name(si));
                    made(book)?;
                    steps.push(Step::Op(Box::new(Op::Sheet {
                        edit: SheetEdit::Rename {
                            sheet: name_of(book, si),
                            name: Some(name),
                            code_name: code,
                        },
                    })));
                }
            }
        }
        // Moved: moved back before the sheet it was before.
        Op::MoveSheet { sheet, .. } => {
            let si = sheet_index(book, sheet)?;
            let name = name_of(book, si);
            let next = (si + 1 < book.sheet_count()).then(|| name_of(book, si + 1));
            made(book)?;
            steps.push(Step::Op(Box::new(Op::MoveSheet {
                sheet: name,
                before: next,
            })));
            redraw.whole = true;
        }
        // The objects drawn over a sheet: its drawing and controls, and the cells the
        // controls are linked to, as they were.
        Op::Shape { sheet, .. }
        | Op::Picture { sheet, .. }
        | Op::Object { sheet, .. }
        | Op::Duplicate { sheet, .. }
        | Op::Control { sheet, .. }
        | Op::ActiveX { sheet, .. }
        | Op::Chart { sheet, .. }
        | Op::Macro { sheet, .. } => {
            let si = sheet_index(book, sheet)?;
            steps.push(parts_now(book, si, &[SheetPart::Drawing])?);
            book.keep_cells();
            let out = made(book);
            steps.extend(book.take_kept_cells().into_iter().map(Step::Cells));
            out?;
            Redraw::sheet(&mut redraw.objects, si);
        }
        Op::Note { sheet, at, .. } | Op::Comment { sheet, at, .. } => {
            let si = sheet_index(book, sheet)?;
            steps.push(parts_now(book, si, &[SheetPart::Comments])?);
            if matches!(op, Op::Comment { .. }) {
                steps.push(book_now(book, &[BookPart::Persons]));
            }
            made(book)?;
            book.mark_changed(si, RangeRef::new(*at, *at));
            Redraw::sheet(&mut redraw.objects, si);
        }
        // Furigana: the cells, which hold them and whether they are shown.
        Op::Phonetic { sheet, range, .. } => {
            let si = sheet_index(book, sheet)?;
            steps.push(Step::Cells(book.save_cells(si, *range)));
            made(book)?;
            book.mark_changed(si, *range);
        }
        Op::Link { sheet, range, .. } => {
            let si = sheet_index(book, sheet)?;
            steps.push(Step::Cells(book.save_cells(si, *range)));
            steps.push(parts_now(book, si, &[SheetPart::Hyperlinks])?);
            made(book)?;
            book.mark_changed(si, *range);
        }
        // What a sheet has besides its cells.
        Op::Freeze { sheet, .. }
        | Op::Split { sheet, .. }
        | Op::View { sheet, .. }
        | Op::TabColor { sheet, .. }
        | Op::SheetVisible { sheet, .. }
        | Op::Protect { sheet, .. }
        | Op::Validation { sheet, .. }
        | Op::Conditional { sheet, .. }
        | Op::ConditionalRules { sheet, .. }
        | Op::PageBreak { sheet, .. }
        | Op::PrintArea { sheet, .. }
        | Op::PageSetup { sheet, .. }
        | Op::Outline { sheet, .. } => {
            let si = sheet_index(book, sheet)?;
            let part = match op {
                Op::Freeze { .. } | Op::Split { .. } | Op::View { .. } => Some(SheetPart::Views),
                Op::TabColor { .. } | Op::SheetVisible { .. } | Op::Outline { .. } => {
                    Some(SheetPart::Look)
                }
                Op::Protect { .. } => Some(SheetPart::Protection),
                Op::Validation { .. } => Some(SheetPart::Validations),
                Op::Conditional { .. } | Op::ConditionalRules { .. } => {
                    Some(SheetPart::Conditional)
                }
                Op::PageBreak { .. } | Op::PageSetup { .. } => Some(SheetPart::Page),
                _ => None,
            };
            if let Some(part) = part {
                steps.push(parts_now(book, si, &[part])?);
            }
            // (The rows and columns printed on every page, the print area: names; the active
            // sheet when it is hidden.)
            match op {
                Op::PrintArea { .. } | Op::PageSetup { .. } => {
                    steps.push(book_now(book, &[BookPart::Names]));
                    redraw.names = true;
                }
                Op::SheetVisible { .. } => {
                    steps.push(book_now(book, &[BookPart::Views]));
                    redraw.whole = true;
                }
                Op::Conditional { .. } | Op::ConditionalRules { .. } => {
                    Redraw::sheet(&mut redraw.cond, si);
                }
                _ => {}
            }
            made(book)?;
            Redraw::sheet(&mut redraw.heads, si);
        }
        Op::ProtectWorkbook { .. } => {
            steps.push(book_now(book, &[BookPart::Protection]));
            made(book)?;
            redraw.book = true;
        }
        // The settings of the calculation: put back as they were.
        Op::Calculation { .. } => {
            steps.push(Step::Calc(Box::new(book.calculation())));
            made(book)?;
            redraw.book = true;
        }
        Op::Calculate => made(book)?,
        // A name: the names, and the formulas that follow one renamed.
        Op::Name { .. } => {
            steps.push(book_now(book, &[BookPart::Names]));
            refs(book, steps)?;
            redraw.names = true;
        }
        // A link to another workbook broken, changed or updated: the links, and the formulas
        // that read them (which a link broken makes values).
        Op::ExternalLink { .. } => {
            book.put_links();
            let mut back = vec![
                book.workbook()
                    .book_parts_now(&[BookPart::Names, BookPart::Kept]),
            ];
            for si in 0..book.sheet_count() {
                let Ok(ws) = book.workbook().sheet(si) else {
                    continue;
                };
                let places: Vec<(u32, u32)> = ws
                    .cells()
                    .filter(|(_, _, c)| c.is_formula() && c.formula().contains('['))
                    .map(|(col, row, _)| (col, row))
                    .collect();
                if !places.is_empty() {
                    back.push(
                        book.workbook()
                            .cells_now(si, &places)
                            .map_err(|e| e.to_string())?,
                    );
                }
            }
            steps.push(Step::Command(Command::Group(back)));
            made(book)?;
            redraw.whole = true;
            redraw.names = true;
        }
        // A table made: the cells it writes first (the headings, a row of them inserted), each
        // as those edits are undone, then the tables of the sheet as they were.
        Op::Table {
            sheet,
            range,
            header,
            name,
        } => {
            let (cells, range) = insert::table_cells_on(book, sheet, *range, *header)?;
            for cell in &cells {
                run_ops_into(book, cell, steps, redraw)?;
            }
            let si = sheet_index(book, sheet)?;
            steps.push(parts_now(
                book,
                si,
                &[SheetPart::Tables, SheetPart::Filter, SheetPart::Look],
            )?);
            insert::table_on_model(book, sheet, range, name.as_deref())?;
            redraw.whole = true;
        }
        // Pivot tables: spreadsheet-core gives the command that puts back their caches, the
        // tables and their cells.
        Op::Pivot {
            sheet,
            at,
            source,
            name,
            change,
        } => {
            let si = sheet_index(book, sheet)?;
            let (_, back) = book.add_pivot(si, *at, source, name.as_deref(), change)?;
            steps.push(Step::Command(back));
            redraw.whole = true;
        }
        Op::PivotEdit {
            sheet,
            table,
            change,
        } => {
            let si = sheet_index(book, sheet)?;
            steps.push(Step::Command(book.edit_pivot(si, table, change)?));
            redraw.whole = true;
        }
        Op::PivotRefresh { sheet, table } => {
            let si = sheet_index(book, sheet)?;
            steps.push(Step::Command(book.refresh_pivot(si, table.as_deref())?));
            redraw.whole = true;
        }
        Op::PivotDelete { sheet, table } => {
            let si = sheet_index(book, sheet)?;
            steps.push(Step::Command(book.delete_pivot(si, table)?));
            redraw.whole = true;
        }
        // A table given another range: the cells of both ranges (the headings and the
        // formulas it continues), and the tables of the sheet as they were.
        Op::TableResize {
            sheet,
            table,
            range,
        } => {
            let si = sheet_index(book, sheet)?;
            let reach = match table_area(book, si, table) {
                Some(old) => RangeRef::new(
                    CellRef::new(
                        old.start.row.min(range.start.row),
                        old.start.col.min(range.start.col),
                    ),
                    CellRef::new(
                        old.end.row.max(range.end.row),
                        old.end.col.max(range.end.col),
                    ),
                ),
                None => *range,
            };
            steps.push(Step::Cells(book.save_cells(si, reach)));
            steps.push(parts_now(
                book,
                si,
                &[
                    SheetPart::Tables,
                    SheetPart::Filter,
                    SheetPart::Conditional,
                    SheetPart::Validations,
                ],
            )?);
            made(book)?;
            redraw.whole = true;
        }
        // Rows filtered by another filter than the sheet's own, or all shown: the rows of the
        // sheet, its filters, and the names of an advanced filter (with the cells it copied
        // the rows to).
        Op::AdvancedFilter { sheet, .. }
        | Op::ShowAll { sheet }
        | Op::Filter { sheet, .. }
        | Op::FilterBy { sheet, .. } => {
            let si = sheet_index(book, sheet)?;
            steps.push(Step::SheetLines(book.save_sheet_lines(si)));
            steps.push(parts_now(
                book,
                si,
                &[SheetPart::Filter, SheetPart::Tables, SheetPart::Look],
            )?);
            if let Op::AdvancedFilter { list, copy_to, .. } = op {
                steps.push(book_now(book, &[BookPart::Names]));
                redraw.names = true;
                if let Some((on, to)) = copy_to {
                    let ti = sheet_index(book, on)?;
                    let end = CellRef::new(
                        (to.start.row + list.height())
                            .max(to.end.row)
                            .min(MAX_ROWS - 1),
                        (to.start.col + list.width())
                            .max(to.end.col)
                            .min(MAX_COLS - 1),
                    );
                    steps.push(Step::Cells(
                        book.save_cells(ti, RangeRef::new(to.start, end)),
                    ));
                }
            }
            made(book)?;
            redraw.whole = true;
        }
        // Anything else (cells of whole rows or columns pasted, moved, given a cell style):
        // the cells it writes to, the rows and columns, what their sheets have besides their
        // cells, the names and the formulas whose references follow cells moved.
        _ => {
            let mut targets = Vec::new();
            if let Some(t) = target(book, op)? {
                targets.push(t);
            }
            if let Op::Move {
                sheet,
                from_sheet,
                from,
                to,
            } = op
            {
                let (fi, ti) = (sheet_index(book, from_sheet)?, sheet_index(book, sheet)?);
                targets.push((fi, *from));
                targets.push((ti, sized(*to, from.height(), from.width())?));
            }
            take_ranges(book, &targets, steps)?;
            steps.push(book_now(book, &[BookPart::Names]));
            refs(book, steps)?;
            redraw.whole = true;
        }
    }
    Ok(())
}

/// [`run_ops`] of one edit, what undoes it added to `steps` (the edits a table is made with).
fn run_ops_into(
    book: &mut Book,
    op: &Op,
    steps: &mut Vec<Step>,
    redraw: &mut Redraw,
) -> Result<()> {
    let mut undo = Undo::of(std::slice::from_ref(op));
    let out = run_ops(book, std::slice::from_ref(op), &mut undo);
    steps.push(Step::Group(undo.steps));
    let r = undo.redraw;
    redraw.whole |= r.whole;
    for si in r.objects {
        Redraw::sheet(&mut redraw.objects, si);
    }
    out
}

impl Live {
    /// `kept`: the workbook of the file `base`, as [`Book::open_bytes_as`] read it (with the
    /// values the file has).
    pub fn new(base: Vec<u8>, mut kept: Kept) -> Live {
        kept.book.track_changes();
        kept.book.take_changes();
        Live {
            base,
            kept,
            editing: Editing::new(),
            dirty: false,
        }
    }

    /// The file the workbook was read from (or written last).
    pub fn base(&self) -> &[u8] {
        &self.base
    }

    pub fn book(&mut self) -> &mut Book {
        &mut self.kept.book
    }

    /// Whether the workbook was edited since the file was read (or written).
    pub fn dirty(&self) -> bool {
        self.dirty
    }

    /// Makes the edits `ops` on the workbook: what to undo them with, and what changed. An
    /// edit refused (an input rule, a formula that cannot be read) leaves the workbook as it
    /// was.
    pub fn edit(&mut self, ops: &[Op]) -> Result<(Undo, Changes)> {
        let out = self.editing.edit(&mut self.kept.book, ops)?;
        self.dirty = true;
        Ok(out)
    }

    /// Puts back what the edits `undo` is of changed ([`Editing::undo`]).
    pub fn undo(&mut self, undo: Undo) -> Result<(Undo, Changes)> {
        let out = self.editing.undo(&mut self.kept.book, undo)?;
        self.dirty = true;
        Ok(out)
    }

    /// The file of the workbook as it is, written by its model: the workbook's file from then
    /// on.
    pub fn write(&mut self) -> Result<Vec<u8>> {
        if !self.dirty {
            return Ok(self.base.clone());
        }
        let book = &mut self.kept.book;
        let out = book.to_bytes()?;
        // (Writing calculates and stores: nothing of it is a change to draw.)
        book.take_changes();
        self.base = out.clone();
        self.dirty = false;
        Ok(out)
    }

    /// The file and its workbook, once written ([`Live::write`]) or not edited.
    pub fn close(mut self) -> (Vec<u8>, Kept) {
        self.kept.book.untrack_changes();
        (self.base, self.kept)
    }
}
