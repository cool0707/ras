//! A workbook kept open by the page that edits it (RAS on web): what is typed into the cells is
//! written into the workbook read, not into its file, which is written once it is needed (to
//! save it, for an edit of something else than cells). Typing into a cell of a large workbook
//! does not then read and write all of it.

use super::*;
use crate::book::live::{Changes, Saved};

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
    /// (and cells cleared), which changes nothing but those cells and what is calculated from
    /// them.
    pub fn takes(ops: &[Op]) -> bool {
        ops.iter()
            .any(|op| matches!(op, Op::Set { .. } | Op::Values { .. } | Op::Clear { .. }))
            && ops.iter().all(|op| {
                matches!(
                    op,
                    Op::Set { .. } | Op::Values { .. } | Op::Clear { .. } | Op::Validate { .. }
                )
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
            Op::Set { sheet, range, .. } | Op::Clear { sheet, range } => {
                Some((sheet_index(book, sheet)?, *range))
            }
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
        let out = self.run(ops, &mut saved);
        JAPANESE_BOOK.with(|j| j.set(before));
        match out {
            Ok(()) => {
                self.dirty = true;
                Ok((Undo { saved }, self.kept.book.take_changes()))
            }
            Err(e) => {
                // (As it was: the cells written so far put back.)
                for s in saved.into_iter().rev() {
                    self.kept.book.restore_cells(s);
                }
                self.kept.book.take_changes();
                Err(e)
            }
        }
    }

    fn run(&mut self, ops: &[Op], saved: &mut Vec<Saved>) -> Result<()> {
        let mut moved = None;
        for op in ops {
            let book = &mut self.kept.book;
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
            }
            run(book, op, &mut self.written, &mut moved)?;
        }
        Ok(())
    }

    /// Puts the cells back as they were before the edits `undo` is of: the cells that changed,
    /// and what to make the edits again with (as it undoes them: given to this again).
    pub fn undo(&mut self, undo: Undo) -> (Undo, Changes) {
        let mut again: Vec<Saved> = Vec::new();
        for s in undo.saved.into_iter().rev() {
            self.written.push(s.at());
            again.push(self.kept.book.restore_cells(s));
        }
        // (Taken in the order they were put back: undone in turn from the last, they are put
        // back in the order the edits were made.)
        self.dirty = true;
        (Undo { saved: again }, self.kept.book.take_changes())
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
