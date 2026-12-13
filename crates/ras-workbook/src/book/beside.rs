//! What the workbook keeps beside its file, and what the stand-in reads of the file besides its
//! cells.
//!
//! The file (`umya_spreadsheet::Workbook`) holds the workbook: its sheets and their order and
//! names, the defined names, the tables, the merged cells, the filters, the hidden rows and
//! columns, and what the formula engine keeps (`grid`). Nothing of that is kept twice: the
//! engine is answered from the file (`spreadsheet_calc::Info`), and what the stand-in reads of
//! it in its own forms (the filter with what it filters by, as VBA tells it; the names as a
//! list it edits) is made from the file when asked. What is kept here, for each sheet in the
//! order of the file's, is the one thing the file has no place for: an id of the sheet that
//! stays its own while the workbook is open (the sheets are renamed, moved and deleted), by
//! which the stand-in keys what it keeps of a sheet outside the file.

use std::collections::HashSet;
use std::sync::atomic::{AtomicU64, Ordering};

use gridcraft_core::RangeRef;
use gridcraft_model as gm;
use spreadsheet_calc::Info;
use umya_spreadsheet::{Spills, Workbook};

use super::{Book, file_criterion, fmla};

pub(super) use spreadsheet_calc::builtin_name;

/// The next id of a sheet; 0 is never given.
static NEXT_ID: AtomicU64 = AtomicU64::new(1);

/// What is kept of a sheet beside the file.
pub(super) struct Beside {
    /// The sheet's own id while the workbook is open.
    pub uid: u64,
}

impl Beside {
    pub fn new() -> Beside {
        Beside {
            uid: NEXT_ID.fetch_add(1, Ordering::Relaxed),
        }
    }
}

/// A column that filters by what the reader does not tell.
fn unknown() -> Vec<(u32, gm::FilterCriterion)> {
    vec![(
        0u32,
        gm::FilterCriterion::Values {
            values: Vec::new(),
            blanks: false,
        },
    )]
}

/// The filter of the sheet `si` of the file, with what it filters by. A column that filters by
/// something the file's reader does not tell (dates grouped, a dynamic filter) stands as one
/// that shows no value: the rows it hides are filtered rows all the same.
fn filter_of(file: &Workbook, si: usize) -> Option<gm::AutoFilter> {
    let f = file.sheet(si).ok()?.auto_filter()?;
    let range = spreadsheet_calc::range_of(f.range())?;
    let mut criteria: Vec<(u32, gm::FilterCriterion)> = f
        .filter_columns()
        .iter()
        .filter_map(|c| Some((c.column_id(), file_criterion(file, c.criteria()?)?)))
        .collect();
    if criteria.is_empty() && spreadsheet_calc::filters(f) {
        criteria = unknown();
    }
    Some(gm::AutoFilter { range, criteria })
}

/// The names of the file as a list the stand-in reads and edits (Excel's own are not in it; of
/// two names of one sheet that are the same, the first).
fn names_of(file: &Workbook) -> Vec<gm::DefinedName> {
    let mut seen: HashSet<(String, Option<usize>)> = HashSet::new();
    let mut names = Vec::new();
    for (scope, d) in spreadsheet_calc::names(file) {
        let name = d.name();
        if !seen.insert((name.to_lowercase(), scope)) {
            continue;
        }
        names.push(gm::DefinedName {
            name: name.to_string(),
            scope,
            formula: spreadsheet_calc::name_formula(d),
            comment: String::new(),
            hidden: d.hidden(),
        });
    }
    names
}

/// Makes `names` the names of the file (Excel's own stay as they are).
pub(super) fn set_names(file: &mut Workbook, names: Vec<gm::DefinedName>) {
    let sheets = file.sheet_count();
    // (Excel's own stay where they are.)
    let mut list: Vec<umya_spreadsheet::DefinedName> = file
        .defined_names()
        .iter()
        .filter(|d| builtin_name(d.name()))
        .cloned()
        .collect();
    // (A name the file has keeps what it has besides: its comment, that it is a function, ...)
    let mut had: Vec<umya_spreadsheet::DefinedName> = file
        .defined_names()
        .iter()
        .filter(|d| !builtin_name(d.name()))
        .cloned()
        .collect();
    let scope_of = |d: &umya_spreadsheet::DefinedName| {
        d.has_local_sheet_id()
            .then(|| d.local_sheet_id() as usize)
            .filter(|s| *s < sheets)
    };
    for n in names {
        let mut d = match had
            .iter()
            .position(|d| scope_of(d) == n.scope && d.name().eq_ignore_ascii_case(&n.name))
        {
            Some(i) => had.remove(i),
            None => umya_spreadsheet::DefinedName::default(),
        };
        d.remove_local_sheet_id();
        d.set_name(n.name);
        d.set_text(fmla::text_to_file(&n.formula));
        // (`hidden` only where it changes: Excel writes no `hidden="0"`.)
        if d.hidden() != n.hidden {
            d.set_hidden(n.hidden);
        }
        if let Some(s) = n.scope.filter(|s| *s < sheets) {
            d.set_local_sheet_id(s as u32);
        }
        list.push(d);
    }
    file.set_defined_names(list);
}

/// The names of the file put into the workbook's list, each with its sheet: they keep their
/// sheets when the sheets are put in another order.
pub(super) fn settle_names(file: &mut Workbook) {
    let names = names_of(file);
    set_names(file, names);
}

impl Book {
    /// What the arrays of a sheet spill.
    pub(super) fn spills(&self, si: usize) -> Option<&Spills> {
        Some(self.file.sheet_collection().get(si)?.spills())
    }

    /// Forgets what the arrays of a sheet spill: it is laid out again when they are calculated.
    pub(super) fn clear_spills(&mut self, si: usize) {
        if let Some(ws) = self.file.sheet_collection_mut().get_mut(si) {
            ws.spills_mut().clear();
        }
    }

    /// What the file has besides its cells, as the engine is answered: the sheets, the names,
    /// the tables, the hidden rows and columns.
    pub(super) fn about(&self) -> Info<'_> {
        Info(&self.file)
    }

    /// The merged cells of a sheet.
    pub(super) fn merges(&self, si: usize) -> impl Iterator<Item = RangeRef> + '_ {
        self.file
            .sheet_collection()
            .get(si)
            .into_iter()
            .flat_map(spreadsheet_calc::merges)
    }

    /// The ranges of the tables of a sheet.
    pub(super) fn table_ranges(&self, si: usize) -> impl Iterator<Item = RangeRef> + '_ {
        self.file
            .sheet_collection()
            .get(si)
            .into_iter()
            .flat_map(spreadsheet_calc::tables)
            .map(|(_, t)| spreadsheet_calc::table_range(t))
    }

    /// The filter of a sheet, with what it filters by.
    pub(super) fn filter(&self, si: usize) -> Option<gm::AutoFilter> {
        filter_of(&self.file, si)
    }

    /// The names of the workbook (without Excel's own), as the file has them now.
    pub(super) fn defined(&self) -> Vec<gm::DefinedName> {
        names_of(&self.file)
    }

    /// Makes `names` the names of the workbook (Excel's own stay as they are).
    pub(super) fn set_defined(&mut self, names: Vec<gm::DefinedName>) {
        set_names(&mut self.file, names);
    }

    /// Checks that there is a [`Beside`] for each sheet of the file.
    #[cfg(debug_assertions)]
    pub(super) fn check_beside(&self) {
        assert_eq!(
            self.sheets.len(),
            self.file.sheet_count(),
            "sheets beside the file"
        );
    }

    /// The id of a sheet that stays its own; 0 for no sheet.
    pub(super) fn uid(&self, si: usize) -> u64 {
        self.sheets.get(si).map_or(0, |b| b.uid)
    }

    /// The hidden rows (`columns`: columns) among `lo..=hi`, in order.
    pub(super) fn hidden_lines(&self, si: usize, columns: bool, lo: u32, hi: u32) -> Vec<u32> {
        let Ok(ws) = self.file.sheet(si) else {
            return Vec::new();
        };
        let mut out: Vec<u32> = if columns {
            ws.column_dimensions()
                .iter()
                .filter(|c| c.hidden() && c.col_num() >= 1)
                .map(|c| c.col_num() - 1)
                .filter(|c| (lo..=hi).contains(c))
                .collect()
        } else {
            ws.row_dimensions_to_hashmap()
                .iter()
                .filter(|(n, r)| r.hidden() && **n >= 1)
                .map(|(n, _)| *n - 1)
                .filter(|r| (lo..=hi).contains(r))
                .collect()
        };
        out.sort_unstable();
        out.dedup();
        out
    }
}
