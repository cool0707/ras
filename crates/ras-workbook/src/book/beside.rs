//! What the workbook keeps beside its file, and what the stand-in reads of the file besides its
//! cells.
//!
//! The file (`umya_spreadsheet::Workbook`) holds the workbook: its sheets and their order and
//! names, the defined names, the tables, the merged cells, the filters, the hidden rows and
//! columns. Nothing of that is kept twice: the formula engine is answered from the file
//! (`spreadsheet_calc::Info`), and what the stand-in reads of it (the merged cells, the filter
//! with what it filters by, the names as a list) is made from the file when asked. What is kept
//! here, for each sheet in the order of the file's, is what the file has no place for:
//!
//! * an id of the sheet that stays its own while the workbook is open (the sheets are
//!   renamed, moved and deleted);
//! * what dynamic arrays spill (the engine's, written into the cells when the file is saved:
//!   `grid`).

use std::borrow::{Borrow, BorrowMut};
use std::collections::HashSet;
use std::sync::atomic::{AtomicU64, Ordering};

use gridcraft_core::RangeRef;
use gridcraft_model as gm;
use spreadsheet_calc::{Info, Spills};
use umya_spreadsheet::Workbook;

use super::{Book, file_criterion, fmla};

pub(super) use spreadsheet_calc::builtin_name;

/// The next id of a sheet; 0 is never given.
static NEXT_ID: AtomicU64 = AtomicU64::new(1);

/// What is kept of a sheet beside the file.
pub(super) struct Beside {
    /// The sheet's own id while the workbook is open.
    pub uid: u64,
    /// What dynamic arrays spill on the sheet.
    pub spills: Spills,
}

impl Beside {
    pub fn new() -> Beside {
        Beside {
            uid: NEXT_ID.fetch_add(1, Ordering::Relaxed),
            spills: Spills::default(),
        }
    }

    /// For a copy of the sheet: another sheet, with what this one spills.
    pub fn copy(&self) -> Beside {
        Beside {
            uid: NEXT_ID.fetch_add(1, Ordering::Relaxed),
            spills: self.spills.clone(),
        }
    }
}

/// (The engine's adapter reads and writes the spills of each sheet: `spreadsheet_calc::Grid`.)
impl Borrow<Spills> for Beside {
    fn borrow(&self) -> &Spills {
        &self.spills
    }
}

impl BorrowMut<Spills> for Beside {
    fn borrow_mut(&mut self) -> &mut Spills {
        &mut self.spills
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

impl Book {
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
        let sheets = self.file.sheet_count();
        // (Excel's own stay where they are.)
        let mut list: Vec<umya_spreadsheet::DefinedName> = self
            .file
            .defined_names()
            .iter()
            .filter(|d| builtin_name(d.name()))
            .cloned()
            .collect();
        for n in names {
            let mut d = umya_spreadsheet::DefinedName::default();
            d.set_name(n.name);
            d.set_text(fmla::text_to_file(&n.formula));
            d.set_hidden(n.hidden);
            if let Some(s) = n.scope.filter(|s| *s < sheets) {
                d.set_local_sheet_id(s as u32);
            }
            list.push(d);
        }
        self.file.set_defined_names(list);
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
