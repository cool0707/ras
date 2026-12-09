//! A workbook kept open by the page that edits it (RAS on web): what is typed into the cells and
//! the formats given to them are written into the workbook read, not into its file, which is
//! written once it is needed (to save it, for an edit of something else). Typing into a cell of
//! a large workbook, or making it bold, does not then read and write all of it.

use super::*;
use crate::book::live::{
    Changes, Saved, SavedFilter, SavedFormulas, SavedLines, SavedMerges, SavedStyles, around,
};

/// A workbook read from a file, and what was typed into its cells since.
pub struct Live {
    /// The file the workbook was read from, or written last ([`Live::write`]).
    base: Vec<u8>,
    kept: Kept,
    editing: Editing,
    /// The sizes of the rows and columns as the file has them.
    sizes: Vec<Option<crate::book::view::Sizes>>,
    /// The workbook is no longer what the file has.
    dirty: bool,
    /// The file was written without being read back to check its cells
    /// ([`Live::write_unchecked`], [`Live::edit_moving`]): checked when it is next asked for
    /// ([`Live::write`]).
    unchecked: bool,
    /// An edit failed after it had changed the workbook ([`Live::edit_moving`]): it is no
    /// longer the file's, which is to be read again.
    broken: bool,
}

/// What an insertion or a deletion of cells made on the workbook kept open left
/// ([`Live::edit_moving`]).
pub struct Moved {
    /// The file before it: what undoes it (read again).
    pub was: Vec<u8>,
    /// The sheet whose cells moved.
    pub sheet: String,
    /// The sheets it left as they were (their cells, formats, sizes and merged cells), which
    /// are drawn the same; the others are drawn again whole (what the file says of the cells
    /// moved with them: the rules of the conditional formats, the input rules, the objects).
    /// None when the names changed.
    pub unchanged: Option<Vec<String>>,
}

/// The edits made in place on a workbook, the same whether a program has it open (RAS on
/// web's macros) or not ([`Live`]): the input rules of the file it was read from (`base`, given
/// to each edit), once they are read, whether it is a Japanese workbook, and the cells written
/// to since it was read.
pub struct Editing {
    rules: Option<HashMap<String, Vec<Validation>>>,
    japanese: bool,
    written: Vec<(usize, RangeRef)>,
    /// The sheets whose formulas the edits had calculated, not told yet
    /// ([`Editing::take_calculated`]): noted for a program's workbook only
    /// ([`Editing::for_program`]).
    calculated: Option<Vec<usize>>,
}

impl Editing {
    /// For a workbook read from the file `base`.
    pub fn new(base: &[u8]) -> Editing {
        Editing {
            rules: None,
            japanese: japanese_book(base),
            written: Vec::new(),
            calculated: None,
        }
    }

    /// For the workbook a program has open (RAS on web's macros), read from the file `base`:
    /// the sheets its edits calculate are noted for its `Calculate` events.
    pub fn for_program(base: &[u8]) -> Editing {
        Editing {
            calculated: Some(Vec::new()),
            ..Editing::new(base)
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

    /// Whether the edits `ops` are made in place on `book` as it is now ([`takes_on`]).
    pub fn takes(&self, book: &mut Book, ops: &[Op]) -> bool {
        takes_on(book, ops)
    }

    /// Makes the edits `ops` (those [`Editing::takes`]) on `book`, read from the file `base`:
    /// what to undo them with, and the cells that changed. An edit refused (an input rule, a
    /// formula that cannot be read) leaves the workbook as it was.
    pub fn edit(&mut self, book: &mut Book, base: &[u8], ops: &[Op]) -> Result<(Undo, Changes)> {
        let rules = Rules {
            base,
            japanese: self.japanese,
            list: &mut self.rules,
        };
        let tell = self.calculated.is_some();
        let (undo, changes, calculated) = edit_on(book, ops, rules, &mut self.written, tell)?;
        if let Some(list) = &mut self.calculated {
            for si in calculated {
                if !list.contains(&si) {
                    list.push(si);
                }
            }
        }
        Ok((undo, changes))
    }

    /// Puts the cells back as they were before the edits `undo` is of: what to make the edits
    /// again with (as it undoes them: given to this again), and the cells that changed. The
    /// edits are undone from the last one, and made again in their order.
    pub fn undo(&mut self, book: &mut Book, undo: Undo) -> (Undo, Changes) {
        self.written.extend(undo.ranges());
        // (Taken in the order they were put back: undone in turn from the last, they are put
        // back in the order the edits were made.)
        let sized = undo.sized();
        let again = undo.restore(book);
        let mut changes = book.take_changes();
        changes.sized = sized;
        (again, changes)
    }
}

/// What a group of edits changed, as it was before it, to undo it ([`Live::undo`]): in the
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
}

impl Step {
    /// Puts it back: what puts it back again as it was just before. `looks`: the formats put
    /// back leave what the cells hold and show as it is.
    fn restore(self, book: &mut Book, formats: bool, looks: bool) -> Step {
        match self {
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
        }
    }
}

/// The most rows or columns given a size on the workbook kept open (more: on the file).
const LINES_MOST: u32 = 4096;
/// The most rows fitted to their fonts on it (those of the cells given another font, which
/// may be those of the whole sheet).
const FITTED_MOST: usize = 200_000;

/// Whether `op` sorts rows, or puts the filter of a sheet, takes it away or gives it what a
/// column filters by (not a table's filter, which is kept in the table's part of the file).
fn filters(op: &Op) -> bool {
    matches!(
        op,
        Op::Sort { .. } | Op::Filter { .. } | Op::FilterBy { table: None, .. }
    )
}

/// Whether `op` gives rows or columns a size (0 hides them), hides them or shows them again,
/// and nothing else (not all of them, whose size is the sheet's own).
fn sizes(op: &Op) -> bool {
    match op {
        Op::Size { range, columns, .. } | Op::Hide { range, columns, .. } => {
            let lines = if *columns {
                range.width()
            } else {
                range.height()
            };
            lines <= LINES_MOST
        }
        Op::Fit { rows, .. } => rows.len() <= FITTED_MOST,
        _ => false,
    }
}

/// Whether `op` moves cells (切り取り and 貼り付け) of a range only (not whole rows or
/// columns), within the sheets: the cells it moves from and to, and the formulas and names
/// whose references it changes.
fn moves(op: &Op) -> bool {
    match op {
        Op::Move { from, to, .. } => {
            !from.is_full_rows()
                && !from.is_full_cols()
                && from.count() <= FORMATS_MOST
                && sized(*to, from.height(), from.width()).is_ok()
        }
        _ => false,
    }
}

/// The most cells pasted, filled or merged on the workbook kept open (more: on the file).
const FORMATS_MOST: u64 = 20_000;

/// The most cells whose formats are changed on the workbook kept open (more: on the file):
/// every cell of a range, and of whole rows or columns those within the cells used
/// ([`Book::styled_cells`]).
const STYLED_MOST: u64 = 2_000_000;
/// (Of a range that is not whole rows or columns, whose cells each keep a format of their own.)
const STYLED_CELLS_MOST: u64 = 500_000;
/// The most whole rows given a format on the workbook kept open (each keeps it).
const STYLED_ROWS_MOST: u32 = 200_000;

/// The range whose formats `op` changes, when it changes nothing else: formats given to cells,
/// to whole rows or columns (which keep them as theirs), and the formats of whole rows or
/// columns cleared. Undone by putting the formats back ([`Book::save_styles`]), which reads
/// only the cells there are.
fn styles(op: &Op) -> Option<RangeRef> {
    match op {
        Op::Format { range, .. } => Some(*range),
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

/// Whether the formats of `range` are changed on the workbook kept open: not those of more
/// cells than it is to keep ([`STYLED_MOST`]).
fn styled_now(book: &mut Book, si: usize, range: RangeRef) -> bool {
    let whole = range.is_full_rows() || range.is_full_cols();
    if !whole && range.count() > STYLED_CELLS_MOST {
        return false;
    }
    if !range.is_full_cols() && range.is_full_rows() && range.height() > STYLED_ROWS_MOST {
        return false;
    }
    book.styled_cells(si, range) <= STYLED_MOST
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

/// [`Live::takes`] of `book` as it is now (a workbook kept open, or one a program has open): see
/// [`Live::takes_now`].
fn takes_on(book: &mut Book, ops: &[Op]) -> bool {
    Live::takes(ops)
        && !ops.iter().any(|op| match op {
            Op::Size {
                sheet,
                range,
                columns,
                px,
            } => sheet_index(book, sheet).is_ok_and(|si| {
                let (lo, hi) = if *columns {
                    (range.start.col, range.end.col)
                } else {
                    (range.start.row, range.end.row)
                };
                book.lines_grouped(si, *columns)
                    && (*px <= 0.0 || book.lines_hidden(si, *columns, lo, hi))
            }),
            Op::Hide { sheet, columns, .. } => {
                sheet_index(book, sheet).is_ok_and(|si| book.lines_grouped(si, *columns))
            }
            // (Rows another filter hides, a table's or an advanced one, are shown again by the
            // sheet's: theirs are of the file.)
            Op::Filter { sheet, .. } | Op::FilterBy { sheet, .. } => {
                sheet_index(book, sheet).is_ok_and(|si| book.filtered_otherwise(si))
            }
            Op::Format { sheet, range, .. } | Op::ClearFormats { sheet, range }
                if styles(op).is_some() =>
            {
                sheet_index(book, sheet).is_ok_and(|si| !styled_now(book, si, *range))
            }
            _ => false,
        })
}

impl Undo {
    /// Puts back in `book` what the edits changed, from what they changed last: what to put it
    /// back again with as it was just before (redo).
    pub fn restore(self, book: &mut Book) -> Undo {
        let (formats, looks) = (self.formats, self.looks);
        for si in &self.styled {
            book.mark_styled(*si);
        }
        Undo {
            steps: self
                .steps
                .into_iter()
                .rev()
                .map(|s| s.restore(book, formats, looks))
                .collect(),
            formats,
            sized: self.sized,
            styled: self.styled,
            looks: self.looks,
        }
    }

    /// The sheets whose rows or columns it gives their sizes back.
    pub fn sized(&self) -> Vec<usize> {
        self.sized.clone()
    }

    /// The ranges of the cells it puts back.
    pub fn ranges(&self) -> Vec<(usize, RangeRef)> {
        self.steps
            .iter()
            .filter_map(|s| match s {
                Step::Cells(s) => Some(s.at()),
                _ => None,
            })
            .collect()
    }
}

/// What an edit of what the sheets have besides their cells ([`edit_meta`]) is read back of:
/// the sheets it is of, the cells whose hyperlinks it changes, those drawn otherwise (with a
/// link, a note), and whether it changes the names.
#[derive(Clone, Default)]
struct Meta {
    sheets: Vec<String>,
    links: Vec<(String, RangeRef)>,
    cells: Vec<(String, RangeRef)>,
    names: bool,
}

impl Meta {
    fn of(ops: &[Op], book: &Book) -> Meta {
        let mut meta = Meta::default();
        // (By the names the workbook has them under.)
        let named = |sheet: &str| match book.find_sheet(sheet) {
            Some(si) => book.sheet_name(si).unwrap_or(sheet).to_string(),
            None => sheet.to_string(),
        };
        for op in ops {
            let sheet = match op {
                Op::Freeze { sheet, .. }
                | Op::View { sheet, .. }
                | Op::TabColor { sheet, .. }
                | Op::Protect { sheet, .. }
                | Op::Validation { sheet, .. }
                | Op::PageBreak { sheet, .. } => sheet,
                // (The rows and columns printed on every page are names.)
                Op::PrintArea { sheet, .. } | Op::PageSetup { sheet, .. } => {
                    meta.names = true;
                    sheet
                }
                Op::Link { sheet, range, .. } => {
                    meta.links.push((named(sheet), *range));
                    meta.cells.push((named(sheet), *range));
                    sheet
                }
                Op::Note { sheet, at, .. } | Op::Comment { sheet, at, .. } => {
                    meta.cells.push((named(sheet), RangeRef::new(*at, *at)));
                    sheet
                }
                Op::Name { .. } => {
                    meta.names = true;
                    continue;
                }
                _ => continue,
            };
            let sheet = named(sheet);
            if !meta.sheets.contains(&sheet) {
                meta.sheets.push(sheet);
            }
        }
        meta
    }
}

/// The children of the root of a worksheet's part `doc`: the root's start tag, and where the
/// children of each name are (those of one name follow one another). None when it is not a
/// worksheet's, or not read so.
struct Top<'a> {
    doc: &'a str,
    open: std::ops::Range<usize>,
    groups: Vec<(&'a str, std::ops::Range<usize>)>,
}

impl<'a> Top<'a> {
    fn of(doc: &'a str) -> Option<Top<'a>> {
        let root = scan::tree(doc, &["sheetData"])?;
        if root.local() != "worksheet" {
            return None;
        }
        let mut groups: Vec<(&'a str, std::ops::Range<usize>)> = Vec::new();
        for c in &root.children {
            let name = scan::local(c.name);
            if let Some((_, span)) = groups.last_mut().filter(|(n, _)| *n == name) {
                span.end = c.end;
            } else if groups.iter().any(|(n, _)| *n == name) {
                return None;
            } else {
                groups.push((name, c.open.start..c.end));
            }
        }
        Some(Top {
            doc,
            open: root.open,
            groups,
        })
    }

    fn span(&self, name: &str) -> Option<std::ops::Range<usize>> {
        self.groups
            .iter()
            .find(|(n, _)| *n == name)
            .map(|(_, s)| s.clone())
    }

    fn text(&self, name: &str) -> Option<&'a str> {
        self.span(name).map(|s| &self.doc[s])
    }
}

/// Where a child of a worksheet's root goes among the others (`CT_Worksheet`; what the schema
/// does not name, `extLst`, last).
fn order(name: &str) -> usize {
    insert::ORDER
        .iter()
        .position(|n| *n == name)
        .unwrap_or(insert::ORDER.len())
}

/// What an edit changed of a sheet's part besides its cells: the children of its root that
/// are others (by name: as they were, as they are; None: not there), and its start tag when
/// it is another. Undone on the part as it is then, whatever its cells are by then.
struct Els {
    part: String,
    root: Option<(String, String)>,
    list: Vec<(String, Option<String>, Option<String>)>,
}

impl Els {
    /// None when the parts `before` and `after` are not sheets with the same cells.
    fn between(part: &str, before: &str, after: &str) -> Option<Els> {
        let (a, b) = (Top::of(before)?, Top::of(after)?);
        if a.text("sheetData") != b.text("sheetData") {
            return None;
        }
        let mut names: Vec<&str> = a.groups.iter().map(|(n, _)| *n).collect();
        for (n, _) in &b.groups {
            if !names.contains(n) {
                names.push(n);
            }
        }
        names.sort_by_key(|n| order(n));
        let list = names
            .into_iter()
            .filter(|n| a.text(n) != b.text(n))
            .map(|n| {
                (
                    n.to_string(),
                    a.text(n).map(str::to_string),
                    b.text(n).map(str::to_string),
                )
            })
            .collect();
        let (was, now) = (&before[a.open.clone()], &after[b.open.clone()]);
        Some(Els {
            part: part.to_string(),
            root: (was != now).then(|| (was.to_string(), now.to_string())),
            list,
        })
    }

    /// The part `now` with what the edit changed as it was before. None when one of those is
    /// no longer what the edit left.
    fn put_back(&self, now: &str) -> Option<String> {
        let top = Top::of(now)?;
        let mut edits = scan::Edits::default();
        if let Some((before, after)) = &self.root {
            if &now[top.open.clone()] != after {
                return None;
            }
            edits.replace(top.open.clone(), before.clone());
        }
        for (name, before, after) in &self.list {
            if top.text(name) != after.as_deref() {
                return None;
            }
            match (top.span(name), before) {
                (Some(span), before) => edits.replace(span, before.clone().unwrap_or_default()),
                (None, Some(before)) => {
                    // After what the schema has before it.
                    let at = top
                        .groups
                        .iter()
                        .filter(|(n, _)| order(n) < order(name))
                        .map(|(_, s)| s.end)
                        .max()
                        .unwrap_or(top.open.end);
                    edits.insert(at, before.clone());
                }
                (None, None) => {}
            }
        }
        Some(edits.apply(now))
    }
}

/// Whether `part` is the part of a sheet.
fn sheet_part(part: &str) -> bool {
    let p = part.to_lowercase();
    p.starts_with("xl/worksheets/") && p.ends_with(".xml") && !p.contains("/_rels/")
}

/// What an edit made on the parts of the file ([`Live::edit_parts`], [`Live::edit_meta`])
/// changed of it, to undo it ([`Live::undo_parts`]): the parts it wrote again or took out as
/// they were (a package of them, as they were stored), those it added, and what tells the
/// parts it left from others (their CRC-32 and size); of a sheet whose cells it left, what it
/// changed besides them ([`Els`]). It is undone on the file as the edit left it only: once one
/// of those parts is another, it no longer is; the cells of a sheet may be others (written
/// since, as when the workbook is saved).
pub struct PartsUndo {
    /// The parts as they were before, of those written again or taken out.
    old: Vec<u8>,
    /// The parts written again, and those added: what they are after the edit.
    after: Vec<(String, u32, u64)>,
    /// The parts taken out.
    removed: Vec<String>,
    /// The sheets' parts changed besides their cells.
    els: Vec<Els>,
    /// The sheets whose objects it changed.
    sheets: Vec<String>,
    /// What is read back of the file into the workbook kept open ([`PartsUndo::refresh`]).
    meta: Option<Meta>,
}

fn gone() -> String {
    ras_i18n::tr!(
        "この操作はもう元に戻せません。",
        "This step can no longer be undone."
    )
    .into()
}

impl PartsUndo {
    /// What differs between the files `before` and `after`, to make `before` of `after` again.
    /// With `meta` (an edit that leaves the cells as they are): None when cells, formats or
    /// texts of the cells differ.
    fn of(
        before: &[u8],
        after: &[u8],
        sheets: Vec<String>,
        meta: Option<Meta>,
    ) -> Result<Option<PartsUndo>> {
        let read = |e: ras_ovba::OvbaError| {
            ras_i18n::trf!(
                "ブックを開けません（{e}）",
                "Cannot open the workbook ({e})"
            )
        };
        let mut was = Pack::open(before)?;
        let old: HashMap<String, (u32, u64)> = was
            .0
            .stamps()
            .map_err(read)?
            .into_iter()
            .map(|(name, crc, size)| (name, (crc, size)))
            .collect();
        let mut made = Pack::open(after)?;
        let now = made.0.stamps().map_err(read)?;
        let mut changed: Vec<(String, u32, u64)> = now
            .iter()
            .filter(|(name, crc, size)| old.get(name) != Some(&(*crc, *size)))
            .cloned()
            .collect();
        // The sheets whose cells stay: what else of them differs.
        let mut els = Vec::new();
        for (name, _, _) in &changed {
            let lower = name.to_lowercase();
            if meta.is_some() && matches!(lower.as_str(), "xl/styles.xml" | "xl/sharedstrings.xml")
            {
                return Ok(None);
            }
            if !sheet_part(name) || !old.contains_key(name) {
                continue;
            }
            let (Some(a), Some(b)) = (was.text(name)?, made.text(name)?) else {
                continue;
            };
            match Els::between(name, &a, &b) {
                Some(e) => els.push(e),
                None if meta.is_some() => return Ok(None),
                None => {}
            }
        }
        changed.retain(|(name, _, _)| !els.iter().any(|e| e.part == *name));
        let removed: Vec<String> = old
            .keys()
            .filter(|name| !now.iter().any(|(n, _, _)| n == *name))
            .cloned()
            .collect();
        let kept: Vec<String> = changed
            .iter()
            .map(|(name, _, _)| name)
            .filter(|name| old.contains_key(*name))
            .chain(&removed)
            .cloned()
            .collect();
        Ok(Some(PartsUndo {
            old: was.0.extract(&kept).map_err(read)?,
            after: changed,
            removed,
            els,
            sheets,
            meta,
        }))
    }

    /// The sheets whose objects it changes.
    pub fn sheets(&self) -> &[String] {
        &self.sheets
    }

    /// Undoes the edit on the file `bytes` (as the edit left it): the file as it was before, and
    /// what to make the edit again with (to undo it again with). An error, with nothing done,
    /// when a part the edit wrote is no longer what it wrote.
    pub fn undo(&self, bytes: &[u8]) -> Result<(Vec<u8>, PartsUndo)> {
        let out = self.restore(bytes)?;
        let again =
            PartsUndo::of(bytes, &out, self.sheets.clone(), self.meta.clone())?.ok_or_else(gone)?;
        Ok((out, again))
    }

    fn restore(&self, bytes: &[u8]) -> Result<Vec<u8>> {
        let mut pack = Pack::open(bytes)?;
        let now = pack.0.stamps().map_err(|_| gone())?;
        let same = self.after.iter().all(|part| now.iter().any(|n| n == part))
            && !self
                .removed
                .iter()
                .any(|name| now.iter().any(|(n, _, _)| n == name));
        if !same {
            return Err(gone());
        }
        let mut old = Pack::open(&self.old).map_err(|_| gone())?;
        let mut replace = BTreeMap::new();
        for name in old.names().to_vec() {
            let data = old.bytes(&name)?.ok_or_else(gone)?;
            replace.insert(name, data);
        }
        // (The parts the edit added are taken out.)
        let remove: HashSet<String> = self
            .after
            .iter()
            .map(|(name, _, _)| name)
            .filter(|name| !replace.contains_key(*name))
            .cloned()
            .collect();
        for e in &self.els {
            let doc = pack.text(&e.part)?.ok_or_else(gone)?;
            let back = e.put_back(&doc).ok_or_else(gone)?;
            replace.insert(e.part.clone(), back.into_bytes());
        }
        pack.rewrite(&replace, &remove)
    }

    /// Reads back into `book`, the workbook kept open of the file before, what the edit (or
    /// undoing it) changed of the file `bytes` it made besides the cells: what is drawn again
    /// of it. Nothing for an edit of the objects (they are drawn from the file).
    pub fn refresh(&self, bytes: &[u8], book: &mut Book) -> Result<ReadBack> {
        let Some(meta) = &self.meta else {
            return Ok(ReadBack::default());
        };
        let light = without_cells(bytes)?;
        let fresh = Book::open_bytes_as(&light, false)?;
        let at = |name: &String| book.find_sheet(name);
        let sheets: Vec<usize> = meta.sheets.iter().filter_map(at).collect();
        let on = |list: &[(String, RangeRef)]| -> Vec<(usize, RangeRef)> {
            list.iter()
                .filter_map(|(name, r)| Some((book.find_sheet(name)?, *r)))
                .collect()
        };
        let (links, cells) = (on(&meta.links), on(&meta.cells));
        let (mut cells, mut all) = (cells, false);
        if book.take_meta(&fresh, &sheets, &links, meta.names) {
            // The names the formulas use are others: the cells that show something else.
            let more = book.take_changes();
            cells.extend(more.cells);
            all = more.all;
        }
        // What a page has of the sheets from the file itself.
        let hidden = hidden_headings(&light).unwrap_or_default();
        let protected = protections(&light).unwrap_or_default();
        let heads = meta
            .sheets
            .iter()
            .map(|name| {
                let mut head = serde_json::Map::new();
                let headings = if hidden.contains(name) {
                    Json::Bool(false)
                } else {
                    Json::Null
                };
                head.insert("headings".into(), headings);
                let protection = protected.get(name).cloned().unwrap_or(Json::Null);
                head.insert("protection".into(), protection);
                (name.clone(), head)
            })
            .collect();
        Ok(ReadBack {
            changes: Changes {
                cells,
                all,
                styled: sheets,
                ..Default::default()
            },
            heads,
            rules: validation_rules(&light).ok(),
        })
    }

    /// Whether it changes the names of the workbook (the page lists them).
    pub fn names(&self) -> bool {
        self.meta.as_ref().is_some_and(|m| m.names)
    }
}

/// What an edit made on the parts of the file changed of what a page draws
/// ([`PartsUndo::refresh`]).
#[derive(Default)]
pub struct ReadBack {
    /// What is drawn again of the workbook kept open ([`crate::view::patch`]).
    pub changes: Changes,
    /// What the page has of the sheets from the file itself, of those the edit is of
    /// ([`crate::view::put_heads`]): `headings` (false, or null: shown) and `protection`
    /// (null: none).
    pub(crate) heads: Vec<(String, serde_json::Map<String, Json>)>,
    /// The input rules of the file ([`crate::view::SheetCache::read_back`]).
    pub(crate) rules: Option<HashMap<String, Vec<Validation>>>,
}

/// The file `bytes` without the cells of its sheets, nor their texts: read for what the
/// sheets have besides them ([`PartsUndo::refresh`]).
fn without_cells(bytes: &[u8]) -> Result<Vec<u8>> {
    let mut pack = Pack::open(bytes)?;
    let mut replace = BTreeMap::new();
    for name in pack.names().to_vec() {
        if name.eq_ignore_ascii_case("xl/sharedStrings.xml") {
            let empty = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"0\" uniqueCount=\"0\"/>";
            replace.insert(name, empty.as_bytes().to_vec());
            continue;
        }
        if !sheet_part(&name) {
            continue;
        }
        let Some(doc) = pack.text(&name)? else {
            continue;
        };
        let Some(span) = Top::of(&doc).and_then(|t| t.span("sheetData")) else {
            continue;
        };
        // (The element under the name it has, with its prefix.)
        let tag = doc[span.start + 1..]
            .split(|c: char| c.is_whitespace() || c == '>' || c == '/')
            .next()
            .unwrap_or("sheetData");
        let mut edits = scan::Edits::default();
        edits.replace(span.clone(), format!("<{tag}/>"));
        replace.insert(name, edits.apply(&doc).into_bytes());
    }
    pack.rewrite(&replace, &HashSet::new())
}

/// Makes the edits `ops` of the objects drawn over the sheets (those [`Live::takes_parts`]) on
/// the parts of the file `base`, with `book` the workbook of the file kept open (a page's, or a
/// program's: where its rows and columns are is where the objects are placed): the file made,
/// which `book` is the workbook of as well, and what to undo them with ([`PartsUndo::undo`]).
pub fn edit_parts(base: &[u8], ops: &[Op], book: &Book) -> Result<(Vec<u8>, PartsUndo)> {
    let out = apply_parts(base, ops, book)?;
    let mut sheets: Vec<String> = Vec::new();
    for name in ops.iter().filter_map(Op::parts_sheet) {
        let name = match book.find_sheet(name) {
            Some(si) => book.sheet_name(si).unwrap_or(name),
            None => name,
        };
        if !sheets.iter().any(|s| s == name) {
            sheets.push(name.to_string());
        }
    }
    let undo = PartsUndo::of(base, &out, sheets, None)?.ok_or_else(gone)?;
    Ok((out, undo))
}

/// Whether the edits `ops` all change what the sheets have besides their cells
/// ([`Op::meta_only`]): made on the parts of the file, and read back into the workbook kept
/// open without its cells ([`edit_meta`]).
pub fn takes_meta(ops: &[Op]) -> bool {
    !ops.is_empty() && ops.iter().all(Op::meta_only)
}

/// Makes the edits `ops` (those [`takes_meta`]) on the parts of the file `base`, and reads
/// what they changed back into `book`, the workbook of the file kept open (a page's, or a
/// program's), whose cells are neither written nor read: the file made, which `book` is the
/// workbook of as well, what to undo them with ([`PartsUndo::undo`], then
/// [`PartsUndo::refresh`]), and what is drawn again. None, with nothing done, when they turn
/// out to change cells (they are made on the file as other edits are).
pub fn edit_meta(
    base: &[u8],
    ops: &[Op],
    book: &mut Book,
) -> Result<Option<(Vec<u8>, PartsUndo, ReadBack)>> {
    let meta = Meta::of(ops, book);
    // (Where the rows and columns are, for the box of a note: as the workbook has them.)
    let sheets: Vec<&str> = meta.sheets.iter().map(String::as_str).collect();
    let out = drawing::with_sizes(book, &sheets, || apply(base, ops))?;
    let Some(undo) = PartsUndo::of(base, &out, Vec::new(), Some(meta))? else {
        return Ok(None);
    };
    let back = undo.refresh(&out, book)?;
    Ok(Some((out, undo, back)))
}

impl Live {
    /// Whether the edits `ops` are all of the objects drawn over the sheets
    /// ([`Op::parts_only`]): made on the parts of the file with the workbook kept open as it is
    /// ([`Live::edit_parts`]).
    pub fn takes_parts(ops: &[Op]) -> bool {
        !ops.is_empty() && ops.iter().all(Op::parts_only)
    }

    /// The rows or columns of a sheet are not where the file has them (sized, hidden or shown
    /// since it was read or written).
    fn resized(&self) -> bool {
        let book = &self.kept.book;
        (0..book.sheet_count()).any(|si| self.sizes.get(si) != Some(&book.sizes(si)))
    }

    /// Makes the edits `ops` (those [`Live::takes_parts`]) on the parts of the file, which is
    /// another one from then on ([`Live::base`]): the workbook read is not read again, nor is
    /// what was typed since written (it stays to be, [`Live::dirty`]). What to undo them with.
    /// None, with nothing done, while rows or columns given other sizes are not written: the
    /// objects of the file are placed by the sizes it has.
    pub fn edit_parts(&mut self, ops: &[Op]) -> Result<Option<PartsUndo>> {
        if self.dirty && self.resized() {
            return Ok(None);
        }
        let (out, undo) = edit_parts(&self.base, ops, &self.kept.book)?;
        self.base = out;
        Ok(Some(undo))
    }

    /// Undoes the edits `undo` is of ([`Live::edit_parts`]; or makes again those this gave it
    /// for): what to make them again with (to undo them again with).
    pub fn undo_parts(&mut self, undo: &PartsUndo) -> Result<(PartsUndo, ReadBack)> {
        let (out, again) = undo.undo(&self.base)?;
        let back = again.refresh(&out, &mut self.kept.book)?;
        self.based(out, &again);
        Ok((again, back))
    }

    /// Makes the edits `ops` (those [`takes_meta`]) on the parts of the file, which is another
    /// one from then on ([`Live::base`]), and reads what they changed back into the workbook,
    /// with what was typed into it since (still to be written, [`Live::dirty`]): what to undo
    /// them with ([`Live::undo_parts`]) and what is drawn again. None when they are made as
    /// other edits are ([`edit_meta`]).
    pub fn edit_meta(&mut self, ops: &[Op]) -> Result<Option<(PartsUndo, ReadBack)>> {
        // (A note's box is placed by where the rows and columns of the file are.)
        let placed = |op: &Op| matches!(op, Op::Note { .. } | Op::Comment { .. });
        if self.dirty && ops.iter().any(placed) && self.resized() {
            return Ok(None);
        }
        let Some((out, undo, back)) = edit_meta(&self.base, ops, &mut self.kept.book)? else {
            return Ok(None);
        };
        self.based(out, &undo);
        Ok(Some((undo, back)))
    }

    /// The file is `out` from now on, as the edit `made` is of left it.
    fn based(&mut self, out: Vec<u8>, made: &PartsUndo) {
        self.base = out;
        if made.meta.is_none() {
            return;
        }
        // (The input rules are those of the file.)
        self.editing.rules = None;
        // (The names are the file's: not to be written again with the cells.)
        if made.names()
            && let Some((before, _)) = &mut self.kept.snapshot
        {
            before.names = self.kept.book.names_for_file();
        }
    }

    /// `kept`: the workbook of the file `base`, as [`Book::open_bytes_as`] read it (with the
    /// values the file has).
    pub fn new(base: Vec<u8>, mut kept: Kept) -> Live {
        kept.book.track_changes();
        kept.book.take_changes();
        let sizes = (0..kept.book.sheet_count())
            .map(|si| kept.book.sizes(si))
            .collect();
        let editing = Editing::new(&base);
        Live {
            base,
            kept,
            editing,
            sizes,
            dirty: false,
            unchecked: false,
            broken: false,
        }
    }

    /// Whether the edits `ops` are made on the workbook kept open: what is typed into cells
    /// (and cells cleared), the formats given to cells, to rows and to columns ([`styles`]),
    /// cells pasted, filled or merged ([`pastes`]), or moved ([`moves`]), which change nothing
    /// but those cells and what is calculated from them; and the sizes given to rows and
    /// columns, those hidden and shown again ([`sizes`]), also with them (the rows fitted to
    /// what was typed).
    pub fn takes(ops: &[Op]) -> bool {
        let cells = |op: &Op| {
            matches!(op, Op::Set { .. } | Op::Values { .. } | Op::Clear { .. })
                // (The characters' formats of the text typed: `set` with `runs`.)
                || matches!(op, Op::Rich { range, .. } if range.count() <= FORMATS_MOST)
                || styles(op).is_some()
                || pastes(op)
                || moves(op)
                || sizes(op)
                || filters(op)
        };
        ops.iter().any(cells)
            && ops
                .iter()
                .all(|op| cells(op) || matches!(op, Op::Validate { .. }))
    }

    /// [`Live::takes`] of the workbook as it is now: rows or columns hidden or shown again
    /// where they are grouped (which folds or unfolds the groups) are made on the file, as are
    /// formats given to more cells than are kept to undo it ([`styled_now`]).
    pub fn takes_now(&mut self, ops: &[Op]) -> bool {
        self.editing.takes(&mut self.kept.book, ops)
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
            | Op::Rich { sheet, range, .. } => Some((sheet_index(book, sheet)?, *range)),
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
        let out = self.editing.edit(&mut self.kept.book, &self.base, ops)?;
        self.dirty = true;
        Ok(out)
    }

    /// Puts the cells back as they were before the edits `undo` is of ([`Editing::undo`]).
    pub fn undo(&mut self, undo: Undo) -> (Undo, Changes) {
        let out = self.editing.undo(&mut self.kept.book, undo);
        self.dirty = true;
        out
    }

    /// The file with what was typed since it was read: written as [`apply`] writes an edit (only
    /// what differs is written again, and the file is read back to check its cells). It is the
    /// workbook's file from then on.
    pub fn write(&mut self) -> Result<Vec<u8>> {
        self.written(true)
    }

    /// [`Live::write`] without the file being read back, which takes most of the time of
    /// writing a large workbook: before an edit that is made at once on what was typed (an
    /// insertion, [`Live::edit_moving`]). It is read back when the file is next asked for.
    pub fn write_unchecked(&mut self) -> Result<Vec<u8>> {
        self.written(false)
    }

    fn written(&mut self, check: bool) -> Result<Vec<u8>> {
        if !self.dirty {
            if !check || !self.unchecked {
                return Ok(self.base.clone());
            }
            // The file written without being read back is read back now.
            let fine = match &self.kept.snapshot {
                Some((cells, _)) => verify(&self.base, cells).is_ok(),
                None => false,
            };
            if fine {
                self.unchecked = false;
                return Ok(self.base.clone());
            }
            // (Not what the workbook holds: written again of what the file has.)
            self.kept.snapshot = None;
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
        let after = book.snapshot(&mut styles, &self.editing.written);
        // (The snapshot calculates and stores: nothing of it is a change to draw.)
        book.take_changes();
        let resized = (0..book.sheet_count()).any(|si| self.sizes.get(si) != Some(&book.sizes(si)));
        let plain = styles.plain();
        let was = JAPANESE_BOOK.with(|j| j.replace(self.editing.japanese));
        let out = write(&self.base, &before, &after, &styles, plain, None)
            .and_then(|out| {
                if check {
                    verify(&out, &after)?;
                }
                Ok(out)
            })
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
        self.editing.rules = None;
        self.dirty = false;
        self.unchecked = !check;
        Ok(out)
    }

    /// [`Kept::snapshot_now`], while nothing was typed since the file was read: what is typed
    /// is then written without the file being read again for what it had.
    pub fn snapshot_now(&mut self) {
        if !self.dirty && !self.broken && self.kept.snapshot.is_none() {
            self.kept.snapshot_now();
            // (The snapshot calculates and stores: nothing of it is a change to draw.)
            self.kept.book.take_changes();
        }
    }

    /// Whether `ops` is one insertion or one deletion of cells (of rows, of columns), which
    /// [`Live::edit_moving`] makes.
    pub fn takes_moving(ops: &[Op]) -> bool {
        matches!(ops, [Op::Insert { .. } | Op::Delete { .. }])
    }

    /// The file was written without being read back to check its cells: [`Live::write`] reads
    /// it back.
    pub fn unchecked(&self) -> bool {
        self.unchecked
    }

    /// An edit failed after it had changed the workbook: it is to be read again of its file
    /// ([`Live::base`]), which is as it was.
    pub fn broken(&self) -> bool {
        self.broken
    }

    /// Makes the insertion or the deletion of cells `ops` ([`Live::takes_moving`]) on the
    /// workbook kept open, and writes it into the file as [`apply`] does (the cells of the
    /// file go where the edit moves them, with what the parts of the file say of them), which
    /// is another one from then on ([`Live::base`]). The workbook is not read again, and the
    /// file is not read back to check it until it is asked for ([`Live::write`]): what takes
    /// most of the time of an edit of a large workbook. None, with nothing done, while what
    /// was typed is not written ([`Live::write_unchecked`] first). An edit refused leaves the
    /// workbook and the file as they were, unless it is [`Live::broken`] then.
    pub fn edit_moving(&mut self, ops: &[Op]) -> Result<Option<Moved>> {
        if self.dirty || self.broken {
            return Ok(None);
        }
        let book = &mut self.kept.book;
        let (sheet, range, across, insert) = match ops {
            [
                Op::Insert {
                    sheet,
                    range,
                    right,
                },
            ] => (sheet, *range, *right, true),
            [Op::Delete { sheet, range, left }] => (sheet, *range, *left, false),
            _ => return Ok(None),
        };
        // (Refused before anything is changed.)
        let si = sheet_index(book, sheet)?;
        book.check_cells_moved(si, range, across, insert)?;
        let (before, mut styles) = match self.kept.snapshot.take() {
            Some(s) => s,
            // (Nothing was typed since the file was read: the workbook is the file's.)
            None => {
                let mut styles = Styles::default();
                let before = book.snapshot(&mut styles, &[]);
                (before, styles)
            }
        };
        book.take_changes();
        let was = JAPANESE_BOOK.with(|j| j.replace(self.editing.japanese));
        let edit = edit_of(range, across, insert);
        let mut made = || -> Result<(Vec<u8>, Snapshot)> {
            let (mut written, mut moved) = (Vec::new(), None);
            run(book, &ops[0], &mut written, &mut moved)?;
            // (The cells written to since the file was read are where the edit moved them.)
            self.editing.written = std::mem::take(&mut self.editing.written)
                .into_iter()
                .filter_map(|(s, r)| {
                    if s == si {
                        crate::book::moved(r, &edit).map(|r| (s, r))
                    } else {
                        Some((s, r))
                    }
                })
                .collect();
            let after = book.snapshot(&mut styles, &self.editing.written);
            // (The snapshot calculates and stores: nothing of it is a change to draw.)
            book.take_changes();
            let resized =
                (0..book.sheet_count()).any(|si| self.sizes.get(si) != Some(&book.sizes(si)));
            let plain = styles.plain();
            let out = write(
                &self.base,
                &before,
                &after,
                &styles,
                plain,
                moved.as_ref().map(|(si, e)| (*si, e)),
            )?;
            // (The objects that do not move with the cells stay where they were.)
            let out = if resized {
                drawing::keep_placed(&self.base, out)?
            } else {
                out
            };
            Ok((out, after))
        };
        let made = made();
        JAPANESE_BOOK.with(|j| j.set(was));
        let (out, after) = match made {
            Ok(made) => made,
            Err(e) => {
                self.broken = true;
                return Err(e);
            }
        };
        let same = before.names == after.names && before.sheets.len() == after.sheets.len();
        let sheet = after.sheets[si].name.clone();
        // (Not the sheet whose cells moved, even where it has none there: what the file says
        // of them moved.)
        let unchanged = same.then(|| {
            before
                .sheets
                .iter()
                .zip(&after.sheets)
                .filter(|(a, b)| a == b && a.name != sheet)
                .map(|(a, _)| a.name.clone())
                .collect()
        });
        self.kept.snapshot = Some((after, styles));
        self.kept.unchanged = None;
        self.sizes = (0..self.kept.book.sheet_count())
            .map(|si| self.kept.book.sizes(si))
            .collect();
        self.editing.rules = None;
        self.unchecked = true;
        Ok(Some(Moved {
            was: std::mem::replace(&mut self.base, out),
            sheet,
            unchanged,
        }))
    }

    /// The file and its workbook, once written ([`Live::write`]) or not edited: for
    /// [`apply_reading`] to edit.
    pub fn close(mut self) -> (Vec<u8>, Kept) {
        self.kept.book.untrack_changes();
        (self.base, self.kept)
    }
}

/// What the edits of a workbook read of the file it was read from: its input rules (once they
/// are read), and whether it is a Japanese workbook.
struct Rules<'a> {
    base: &'a [u8],
    japanese: bool,
    list: &'a mut Option<HashMap<String, Vec<Validation>>>,
}

/// Makes the edits `ops` (those [`Live::takes`]) on `book`: what to undo them with, and the
/// cells that changed, and the sheets whose formulas they calculated (when `tell`). The cells
/// written to are added to `written`. An edit refused (an input rule, a formula that cannot
/// be read) leaves the workbook as it was.
fn edit_on(
    book: &mut Book,
    ops: &[Op],
    rules: Rules,
    written: &mut Vec<(usize, RangeRef)>,
    tell: bool,
) -> Result<(Undo, Changes, Vec<usize>)> {
    let before = JAPANESE_BOOK.with(|j| j.replace(rules.japanese));
    let mut undo = Undo {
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
    };
    let out = run_ops(book, ops, &mut undo, rules, written);
    JAPANESE_BOOK.with(|j| j.set(before));
    match out {
        Ok(()) => {
            // (What it calculates, before it is calculated.)
            let calculated = if tell {
                book.calculated_sheets()
            } else {
                Vec::new()
            };
            let mut changes = book.take_changes();
            changes.sized = undo.sized();
            Ok((undo, changes, calculated))
        }
        Err(e) => {
            // (As it was: what was changed so far put back.)
            undo.restore(book);
            book.take_changes();
            Err(e)
        }
    }
}

fn run_ops(
    book: &mut Book,
    ops: &[Op],
    undo: &mut Undo,
    rules: Rules,
    written: &mut Vec<(usize, RangeRef)>,
) -> Result<()> {
    let mut moved = None;
    for op in ops {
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
        if let Op::Validate { sheet, range } = op {
            let list = match rules.list {
                Some(r) => r,
                None => rules.list.insert(validation::rules_of(rules.base)?),
            };
            let si = sheet_index(book, sheet)?;
            let name = book.sheet_name(si).unwrap_or_default().to_string();
            if let Some(list) = list.get(&name)
                && let Some(message) = book.refused(si, list, *range)
            {
                return Err(message);
            }
            continue;
        }
        // Formats only: the formats of the cells there are, and those of the rows or the
        // columns when they are given to them (whole rows, whole columns).
        if styles(op).is_some() {
            restyle(book, op, undo, written)?;
            continue;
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
            let out = run(book, op, written, &mut moved);
            // (Put back first: the cells moved are put back after them.)
            undo.steps.push(Step::Refs(book.take_refs()));
            out?;
            book.mark_changed(fi, around(*from));
            book.mark_changed(ti, around(target));
            continue;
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
            if let Some(rows) = rows {
                undo.steps.push(Step::Cells(book.save_cells(si, rows)));
            }
            run(book, op, written, &mut moved)?;
            if let Some(rows) = rows {
                book.mark_changed(si, around(rows));
            }
            continue;
        }
        // The filter put, taken away or given what a column filters by: the filter, and the
        // rows it hides and shows (those of the range it was on, and of the one it is on).
        if let Op::Filter { sheet, .. } | Op::FilterBy { sheet, .. } = op {
            let si = sheet_index(book, sheet)?;
            let was = book.filter_rows(si);
            let filter = book.save_filter(si);
            let lines = book.save_lines(si, false, &was);
            let out = run(book, op, written, &mut moved);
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
            continue;
        }
        if let Some((si, range)) = Live::target(book, op)? {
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
        run(book, op, written, &mut moved)?;
        // (The runs are the file's cells' only: their cells drawn again, the text the same.)
        if let Op::Rich { sheet, range, .. } = op {
            book.mark_changed(sheet_index(book, sheet)?, *range);
        }
        // (The cells are not noted as written to where their formats only differ.)
        if pastes(op)
            && let Some((si, range)) = Live::target(book, op)?
        {
            book.mark_changed(si, around(range));
        }
    }
    Ok(())
}
