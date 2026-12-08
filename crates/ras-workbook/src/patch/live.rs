//! A workbook kept open by the page that edits it (RAS on web): what is typed into the cells and
//! the formats given to them are written into the workbook read, not into its file, which is
//! written once it is needed (to save it, for an edit of something else). Typing into a cell of
//! a large workbook, or making it bold, does not then read and write all of it.

use super::*;
use crate::book::live::{Changes, Saved, SavedLines, SavedMerges, around};

/// A workbook read from a file, and what was typed into its cells since.
pub struct Live {
    /// The file the workbook was read from, or written last ([`Live::write`]).
    base: Vec<u8>,
    kept: Kept,
    /// The cells written to since the workbook was read.
    written: Vec<(usize, RangeRef)>,
    /// The sizes of the rows and columns as the file has them.
    sizes: Vec<Option<crate::book::view::Sizes>>,
    /// The input rules of the file, once they were read.
    rules: Option<HashMap<String, Vec<Validation>>>,
    japanese: bool,
    /// The workbook is no longer what the file has.
    dirty: bool,
}

/// The cells a group of edits wrote to as they were before it, to undo it ([`Live::undo`]).
pub struct Undo {
    saved: Vec<Saved>,
    /// The formats of the cells were changed: the cells around them are drawn again as well
    /// (they draw the borders between them).
    formats: bool,
    /// The sizes of rows and columns as they were before it.
    lines: Vec<SavedLines>,
    /// The merged cells of sheets as they were before it.
    merges: Vec<SavedMerges>,
}

/// The most rows or columns given a size on the workbook kept open (more: on the file).
const LINES_MOST: u32 = 4096;

/// Whether `op` gives rows or columns a size and nothing else (it hides none: 0 does; nor all
/// of them, whose size is the sheet's own).
fn sizes(op: &Op) -> bool {
    match op {
        Op::Size {
            range, columns, px, ..
        } => {
            let lines = if *columns {
                range.width()
            } else {
                range.height()
            };
            *px > 0.0 && lines <= LINES_MOST
        }
        Op::Fit { rows, .. } => rows.len() as u32 <= LINES_MOST,
        _ => false,
    }
}

/// The most cells whose formats are changed on the workbook kept open (more: on the file).
const FORMATS_MOST: u64 = 20_000;

/// Whether `op` gives formats to cells and to nothing else (no whole row or column, whose format
/// is the row's or the column's own).
fn formats(op: &Op) -> bool {
    matches!(op, Op::Format { range, .. }
        if !range.is_full_rows() && !range.is_full_cols() && range.count() <= FORMATS_MOST)
}

/// Whether `op` pastes cells, fills them, clears their formats or merges them, and writes so to
/// the cells of a range only (not to whole rows or columns, whose formats are their own; not
/// the widths of columns nor input rules): the cells [`pasted`] tells, and the merged cells of
/// their sheet.
fn pastes(op: &Op) -> bool {
    let fine = |r: &RangeRef| !r.is_full_rows() && !r.is_full_cols() && r.count() <= FORMATS_MOST;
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

/// Whether the edits `ops` only give formats to cells ([`format_cells`] makes them).
pub fn formats_only(ops: &[Op]) -> bool {
    !ops.is_empty() && ops.iter().all(formats)
}

/// The cells the edits `ops` (those [`formats_only`] tells of) give formats to.
pub fn format_ranges(book: &Book, ops: &[Op]) -> Result<Vec<(usize, RangeRef)>> {
    ops.iter()
        .filter_map(|op| match op {
            Op::Format { sheet, range, .. } => Some((sheet, *range)),
            _ => None,
        })
        .map(|(sheet, range)| Ok((sheet_index(book, sheet)?, range)))
        .collect()
}

/// Makes the edits `ops` (those [`formats_only`] tells of) on `book`, a workbook a program has
/// open: the cells are noted as changed ([`Book::take_changes`]). [`Undo::of`] of
/// [`format_ranges`], taken before, puts the formats back.
pub fn format_cells(book: &mut Book, ops: &[Op]) -> Result<()> {
    let (mut written, mut moved) = (Vec::new(), None);
    for op in ops {
        if let Op::Format { sheet, range, .. } = op {
            let si = sheet_index(book, sheet)?;
            run(book, op, &mut written, &mut moved)?;
            book.mark_changed(si, around(*range));
        }
    }
    Ok(())
}

impl Undo {
    /// The cells of `ranges` of `book` as they are now, to put them back after they were
    /// written to otherwise than by [`Live::edit`] (a program that has the workbook open).
    pub fn of(book: &Book, ranges: &[(usize, RangeRef)]) -> Undo {
        Undo {
            saved: ranges
                .iter()
                .map(|(si, r)| book.save_cells(*si, *r))
                .collect(),
            formats: false,
            lines: Vec::new(),
            merges: Vec::new(),
        }
    }

    /// [`Undo::of`], of cells whose formats are changed.
    pub fn of_formats(book: &Book, ranges: &[(usize, RangeRef)]) -> Undo {
        Undo {
            formats: true,
            ..Undo::of(book, ranges)
        }
    }

    /// Puts the cells back in `book`: what to put them back again with as they were just before
    /// (redo).
    pub fn restore(self, book: &mut Book) -> Undo {
        let formats = self.formats;
        Undo {
            saved: self
                .saved
                .into_iter()
                .rev()
                .map(|s| {
                    if formats {
                        let (si, range) = s.at();
                        book.mark_changed(si, around(range));
                    }
                    book.restore_cells(s)
                })
                .collect(),
            formats,
            lines: self
                .lines
                .into_iter()
                .rev()
                .map(|l| book.restore_lines(l))
                .collect(),
            merges: self
                .merges
                .into_iter()
                .rev()
                .map(|m| book.restore_merges(m))
                .collect(),
        }
    }

    /// The sheets whose rows or columns it gives their sizes back.
    pub fn sized(&self) -> Vec<usize> {
        self.lines.iter().map(SavedLines::sheet).collect()
    }

    /// The ranges it puts back.
    pub fn ranges(&self) -> Vec<(usize, RangeRef)> {
        self.saved.iter().map(Saved::at).collect()
    }
}

impl Live {
    /// `kept`: the workbook of the file `base`, as [`Book::open_bytes_as`] read it (with the
    /// values the file has).
    pub fn new(base: Vec<u8>, mut kept: Kept) -> Live {
        kept.book.track_changes();
        kept.book.take_changes();
        let sizes = (0..kept.book.sheet_count())
            .map(|si| kept.book.sizes(si))
            .collect();
        let japanese = japanese_book(&base);
        Live {
            base,
            kept,
            written: Vec::new(),
            sizes,
            rules: None,
            japanese,
            dirty: false,
        }
    }

    /// Whether the edits `ops` are made on the workbook kept open: what is typed into cells
    /// (and cells cleared), the formats given to cells, cells pasted, filled or merged
    /// ([`pastes`]), which change nothing but those cells and what is calculated from them;
    /// and the sizes given to rows and columns ([`sizes`]), also with them (the rows fitted
    /// to what was typed).
    pub fn takes(ops: &[Op]) -> bool {
        let cells = |op: &Op| {
            matches!(op, Op::Set { .. } | Op::Values { .. } | Op::Clear { .. })
                || formats(op)
                || pastes(op)
                || sizes(op)
        };
        ops.iter().any(cells)
            && ops
                .iter()
                .all(|op| cells(op) || matches!(op, Op::Validate { .. }))
    }

    /// [`Live::takes`] of the workbook as it is now: a size given to hidden rows or columns
    /// shows them again, which is made on the file (what is calculated leaves hidden rows out).
    pub fn takes_now(&mut self, ops: &[Op]) -> bool {
        let book = &self.kept.book;
        Live::takes(ops)
            && !ops.iter().any(|op| match op {
                Op::Size {
                    sheet,
                    range,
                    columns,
                    ..
                } => sheet_index(book, sheet).is_ok_and(|si| {
                    let (lo, hi) = if *columns {
                        (range.start.col, range.end.col)
                    } else {
                        (range.start.row, range.end.row)
                    };
                    book.lines_hidden(si, *columns, lo, hi)
                }),
                _ => false,
            })
    }

    /// The file the workbook was read from (or written last).
    pub fn base(&self) -> &[u8] {
        &self.base
    }

    pub fn book(&mut self) -> &mut Book {
        &mut self.kept.book
    }

    /// Whether cells were written to since the file was read (or written).
    pub fn dirty(&self) -> bool {
        self.dirty
    }

    /// The cells the edit `op` writes to.
    fn target(book: &Book, op: &Op) -> Result<Option<(usize, RangeRef)>> {
        Ok(match op {
            Op::Set { sheet, range, .. }
            | Op::Clear { sheet, range }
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

    /// Makes the edits `ops` (those [`Live::takes`]) on the workbook: what to undo them with,
    /// and the cells that changed. An edit refused (an input rule, a formula that cannot be
    /// read) leaves the workbook as it was.
    pub fn edit(&mut self, ops: &[Op]) -> Result<(Undo, Changes)> {
        let before = JAPANESE_BOOK.with(|j| j.replace(self.japanese));
        let mut saved: Vec<Saved> = Vec::new();
        let mut lines: Vec<SavedLines> = Vec::new();
        let mut merges: Vec<SavedMerges> = Vec::new();
        let out = self.run(ops, &mut saved, &mut lines, &mut merges);
        JAPANESE_BOOK.with(|j| j.set(before));
        let formats = ops.iter().any(|op| formats(op) || pastes(op));
        match out {
            Ok(()) => {
                self.dirty = true;
                let mut changes = self.kept.book.take_changes();
                changes.sized = lines.iter().map(SavedLines::sheet).collect();
                Ok((
                    Undo {
                        saved,
                        formats,
                        lines,
                        merges,
                    },
                    changes,
                ))
            }
            Err(e) => {
                // (As it was: the cells written so far put back, the sizes, the merged cells.)
                for s in saved.into_iter().rev() {
                    self.kept.book.restore_cells(s);
                }
                for l in lines.into_iter().rev() {
                    self.kept.book.restore_lines(l);
                }
                for m in merges.into_iter().rev() {
                    self.kept.book.restore_merges(m);
                }
                self.kept.book.take_changes();
                Err(e)
            }
        }
    }

    fn run(
        &mut self,
        ops: &[Op],
        saved: &mut Vec<Saved>,
        lines: &mut Vec<SavedLines>,
        merges: &mut Vec<SavedMerges>,
    ) -> Result<()> {
        let mut moved = None;
        for op in ops {
            let book = &mut self.kept.book;
            // (The sizes of the rows and columns as they are, to give them back.)
            match op {
                Op::Size {
                    sheet,
                    range,
                    columns,
                    ..
                } => {
                    let rows: Vec<u32> = (range.start.row..=range.end.row).collect();
                    let rows = if *columns { &[][..] } else { &rows[..] };
                    lines.push(book.save_lines(sheet_index(book, sheet)?, *columns, rows));
                }
                Op::Fit { sheet, rows } => {
                    let rows: Vec<u32> = rows.iter().map(|(r, _)| *r).collect();
                    lines.push(book.save_lines(sheet_index(book, sheet)?, false, &rows));
                }
                _ => {}
            }
            if let Op::Validate { sheet, range } = op {
                let rules = match &mut self.rules {
                    Some(r) => r,
                    None => self.rules.insert(validation::rules_of(&self.base)?),
                };
                let si = sheet_index(book, sheet)?;
                let name = book.sheet_name(si).unwrap_or_default().to_string();
                if let Some(list) = rules.get(&name)
                    && let Some(message) = book.refused(si, list, *range)
                {
                    return Err(message);
                }
                continue;
            }
            if let Some((si, range)) = Live::target(book, op)? {
                // (A clearing saves only the cells there are; what is typed, every cell of its
                // range, which is checked before.)
                if !matches!(op, Op::Clear { .. }) {
                    limit(range.count())?;
                }
                saved.push(book.save_cells(si, range));
                // (Cells pasted bring their merged cells, and take apart those they are
                // pasted on.)
                if pastes(op) {
                    merges.push(book.save_merges(si));
                }
            }
            run(book, op, &mut self.written, &mut moved)?;
            // (The cells are not noted as written to where their formats only differ.)
            if (matches!(op, Op::Format { .. }) || pastes(op))
                && let Some((si, range)) = Live::target(book, op)?
            {
                book.mark_changed(si, around(range));
            }
        }
        Ok(())
    }

    /// Puts the cells back as they were before the edits `undo` is of: the cells that changed,
    /// and what to make the edits again with (as it undoes them: given to this again).
    pub fn undo(&mut self, undo: Undo) -> (Undo, Changes) {
        for s in &undo.saved {
            self.written.push(s.at());
        }
        // (Taken in the order they were put back: undone in turn from the last, they are put
        // back in the order the edits were made.)
        let sized = undo.sized();
        let again = undo.restore(&mut self.kept.book);
        self.dirty = true;
        let mut changes = self.kept.book.take_changes();
        changes.sized = sized;
        (again, changes)
    }

    /// The file with what was typed since it was read: written as [`apply`] writes an edit (only
    /// what differs is written again, and the file is read back to check its cells). It is the
    /// workbook's file from then on.
    pub fn write(&mut self) -> Result<Vec<u8>> {
        if !self.dirty {
            return Ok(self.base.clone());
        }
        let (before, mut styles) = match self.kept.snapshot.take() {
            Some(s) => s,
            // (Not taken before the first edit: the file's, read again.)
            None => {
                let mut styles = Styles::default();
                let before = Book::open_bytes_as(&self.base, false)?.snapshot(&mut styles, &[]);
                (before, styles)
            }
        };
        let book = &mut self.kept.book;
        let after = book.snapshot(&mut styles, &self.written);
        // (The snapshot calculates and stores: nothing of it is a change to draw.)
        book.take_changes();
        let resized = (0..book.sheet_count()).any(|si| self.sizes.get(si) != Some(&book.sizes(si)));
        let plain = styles.plain();
        let was = JAPANESE_BOOK.with(|j| j.replace(self.japanese));
        let out = write(&self.base, &before, &after, &styles, plain, None)
            .and_then(|out| verify(&out, &after).map(|()| out))
            .and_then(|out| {
                if resized {
                    drawing::keep_placed(&self.base, out)
                } else {
                    Ok(out)
                }
            });
        JAPANESE_BOOK.with(|j| j.set(was));
        let out = match out {
            Ok(out) => out,
            Err(e) => {
                self.kept.snapshot = Some((before, styles));
                return Err(e);
            }
        };
        self.kept.snapshot = Some((after, styles));
        self.kept.unchanged = None;
        self.base = out.clone();
        self.sizes = (0..self.kept.book.sheet_count())
            .map(|si| self.kept.book.sizes(si))
            .collect();
        self.rules = None;
        self.dirty = false;
        Ok(out)
    }

    /// The file and its workbook, once written ([`Live::write`]) or not edited: for
    /// [`apply_reading`] to edit.
    pub fn close(mut self) -> (Vec<u8>, Kept) {
        self.kept.book.untrack_changes();
        (self.base, self.kept)
    }
}
