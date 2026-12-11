//! What the workbook keeps beside its file, and what it reads of the file for the formula
//! engine.
//!
//! The file (`umya_spreadsheet::Workbook`) holds the workbook: its sheets and their order and
//! names, the defined names, the tables, the merged cells, the filters, the hidden rows and
//! columns. Nothing of that is kept twice. What is kept here, for each sheet in the order of
//! the file's, is what the file has no place for:
//!
//! * an id of the sheet that stays its own while the workbook is open (the sheets are
//!   renamed, moved and deleted);
//! * what dynamic arrays spill (the engine's, written into the cells when the file is saved:
//!   `grid`);
//! * the merged cells, the filter and the tables as the engine and the stand-in read them
//!   ([`Shape`]): made from the file when asked and thrown away when the file's change
//!   ([`Book::reshaped`]). The names likewise ([`Book::names`], [`Book::renamed`]).

use std::collections::{BTreeMap, HashSet};
use std::sync::OnceLock;
use std::sync::atomic::{AtomicU64, Ordering};

use gridcraft_core::{CellRef, RangeRef, Value};
use gridcraft_model as gm;
use umya_spreadsheet::Workbook;

use super::{Book, file_criterion, fmla};

/// The next id of a sheet; 0 is never given.
static NEXT_ID: AtomicU64 = AtomicU64::new(1);

/// What is kept of a sheet beside the file.
pub(super) struct Beside {
    /// The sheet's own id while the workbook is open.
    pub uid: u64,
    /// The values dynamic arrays spilled, by cell (their first cells have their own).
    pub spill: BTreeMap<CellRef, Value>,
    /// The range each array spills into, by its first cell.
    pub spill_ranges: BTreeMap<CellRef, RangeRef>,
    shape: OnceLock<Shape>,
}

impl Beside {
    pub fn new() -> Beside {
        Beside {
            uid: NEXT_ID.fetch_add(1, Ordering::Relaxed),
            spill: BTreeMap::new(),
            spill_ranges: BTreeMap::new(),
            shape: OnceLock::new(),
        }
    }

    /// For a copy of the sheet: another sheet, with what this one spills.
    pub fn copy(&self) -> Beside {
        Beside {
            uid: NEXT_ID.fetch_add(1, Ordering::Relaxed),
            spill: self.spill.clone(),
            spill_ranges: self.spill_ranges.clone(),
            shape: OnceLock::new(),
        }
    }

    /// The first cell of the array that spills into `c`.
    pub fn spill_anchor(&self, c: CellRef) -> Option<CellRef> {
        self.spill_ranges
            .iter()
            .find(|(anchor, range)| **anchor != c && range.contains(c))
            .map(|(anchor, _)| *anchor)
    }

    /// Takes away what `area` spilled.
    pub fn clear_spill(&mut self, area: RangeRef) {
        if area.count() <= self.spill.len() as u64 {
            for at in area.iter() {
                self.spill.remove(&at);
            }
        } else {
            self.spill.retain(|at, _| !area.contains(*at));
        }
    }
}

/// What a sheet of the file has besides its cells that formulas and the stand-in read often,
/// in the engine's terms.
#[derive(Default)]
pub(super) struct Shape {
    pub merges: Vec<RangeRef>,
    /// The sheet's filter, with what it filters by. A column that filters by something the
    /// file's reader does not tell (dates grouped, a dynamic filter) stands as one that shows
    /// no value: the rows it hides are filtered rows all the same.
    pub filter: Option<gm::AutoFilter>,
    pub tables: Vec<gm::Table>,
}

impl Shape {
    /// Whether a hidden row is one a filter hides: below the headings of the sheet's filter
    /// while it filters, or a row of a table that does. Other rows were hidden by hand.
    pub fn filters_row(&self, row: u32) -> bool {
        self.filter.as_ref().is_some_and(|f| {
            !f.criteria.is_empty() && row > f.range.start.row && row <= f.range.end.row
        }) || self.tables.iter().any(|t| {
            !t.filter.is_empty()
                && t.data_range()
                    .is_some_and(|r| row >= r.start.row && row <= r.end.row)
        })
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

/// The shape of the sheet `si` of the file.
fn shape_of(file: &Workbook, si: usize) -> Shape {
    let Ok(ws) = file.sheet(si) else {
        return Shape::default();
    };
    let range = |s: &str| RangeRef::parse(&s.replace('$', ""));
    let merges = ws
        .merge_cells()
        .iter()
        .filter_map(|m| range(&m.range()))
        .collect();
    let filter = ws
        .auto_filter()
        .and_then(|f| Some((f, range(&f.range().range())?)))
        .map(|(f, r)| {
            let mut criteria: Vec<(u32, gm::FilterCriterion)> = f
                .filter_columns()
                .iter()
                .filter_map(|c| Some((c.column_id(), file_criterion(file, c.criteria()?)?)))
                .collect();
            if criteria.is_empty() && f.filter_columns().iter().any(|c| c.is_filtered()) {
                criteria = unknown();
            }
            gm::AutoFilter { range: r, criteria }
        });
    // The tables are numbered through the workbook.
    let before: usize = file
        .sheet_collection()
        .iter()
        .take(si)
        .map(|ws| ws.tables().iter().filter(|t| t.is_ok()).count())
        .sum();
    let tables = ws
        .tables()
        .iter()
        .filter(|t| t.is_ok())
        .enumerate()
        .map(|(i, t)| {
            let (a, z) = t.area();
            let r = RangeRef::new(
                CellRef::new(a.row_num() - 1, a.col_num() - 1),
                CellRef::new(z.row_num() - 1, z.col_num() - 1),
            );
            gm::Table {
                id: (before + i + 1) as u32,
                name: (if t.display_name().is_empty() {
                    t.name()
                } else {
                    t.display_name()
                })
                .to_string(),
                range: r,
                header_row: true,
                totals_row: t.totals_row_shown() || t.totals_row_count() > 0,
                columns: t
                    .columns()
                    .iter()
                    .map(|c| gm::TableColumn {
                        name: c.name().to_string(),
                        totals: Default::default(),
                        totals_label: None,
                        formula: None,
                        unique_name: None,
                        xml: None,
                    })
                    .collect(),
                style: String::new(),
                banded_rows: false,
                banded_cols: false,
                first_col: false,
                last_col: false,
                filter_button: true,
                filter: if t
                    .auto_filter()
                    .filter_columns()
                    .iter()
                    .any(|c| c.is_filtered())
                {
                    unknown()
                } else {
                    Vec::new()
                },
                table_type: None,
                connection_id: None,
            }
        })
        .collect();
    Shape {
        merges,
        filter,
        tables,
    }
}

/// Whether a name of the file is one of Excel's own (the print area, the print titles, ...).
pub(super) fn builtin_name(name: &str) -> bool {
    name.to_ascii_lowercase().starts_with("_xlnm.")
}

/// The names of the file as the engine reads them (Excel's own are not names to it).
fn names_of(file: &Workbook) -> Vec<gm::DefinedName> {
    let sheets = file.sheet_collection();
    let mut seen: HashSet<(String, Option<usize>)> = HashSet::new();
    let global = file.defined_names().iter().map(|d| {
        let scope = d
            .has_local_sheet_id()
            .then(|| d.local_sheet_id() as usize)
            .filter(|s| *s < sheets.len());
        (scope, d)
    });
    let local = sheets.iter().enumerate().flat_map(|(i, ws)| {
        ws.defined_names()
            .iter()
            .map(move |d| (d.has_local_sheet_id().then_some(i), d))
    });
    let mut names = Vec::new();
    for (scope, d) in global.chain(local) {
        let name = d.name();
        if name.is_empty() || builtin_name(name) || !seen.insert((name.to_lowercase(), scope)) {
            continue;
        }
        names.push(gm::DefinedName {
            name: name.to_string(),
            scope,
            formula: fmla::from_file(&d.address()),
            comment: String::new(),
            hidden: d.hidden(),
        });
    }
    names
}

/// The sheets and the names of a workbook for who reads them while its cells are borrowed
/// (`grid`): what [`Book`] answers itself otherwise.
#[derive(Clone, Copy)]
pub(super) struct About<'a> {
    pub file: &'a Workbook,
    pub sheets: &'a [Beside],
    pub names: &'a OnceLock<Vec<gm::DefinedName>>,
}

impl<'a> About<'a> {
    pub fn shape(&self, si: usize) -> Option<&'a Shape> {
        let b = self.sheets.get(si)?;
        Some(b.shape.get_or_init(|| shape_of(self.file, si)))
    }

    pub fn names(&self) -> &'a [gm::DefinedName] {
        self.names.get_or_init(|| names_of(self.file))
    }

    /// The name `name` as a formula of the sheet `si` reads it: the sheet's own, or the
    /// workbook's.
    pub fn name(&self, name: &str, si: usize) -> Option<&'a gm::DefinedName> {
        let names = self.names();
        names
            .iter()
            .find(|n| n.scope == Some(si) && n.name.eq_ignore_ascii_case(name))
            .or_else(|| {
                names
                    .iter()
                    .find(|n| n.scope.is_none() && n.name.eq_ignore_ascii_case(name))
            })
    }

    pub fn sheet_index(&self, name: &str) -> Option<usize> {
        self.file
            .sheet_collection()
            .iter()
            .position(|ws| ws.name().eq_ignore_ascii_case(name))
    }

    /// The table `name`: its sheet and itself.
    pub fn table(&self, name: &str) -> Option<(usize, &'a gm::Table)> {
        (0..self.sheets.len()).find_map(|si| {
            self.shape(si)?
                .tables
                .iter()
                .find(|t| t.name.eq_ignore_ascii_case(name))
                .map(|t| (si, t))
        })
    }

    pub fn row_hidden(&self, si: usize, row: u32) -> bool {
        self.file.sheet(si).is_ok_and(|ws| {
            ws.row_dimension(row + 1)
                .is_some_and(umya_spreadsheet::Row::hidden)
        })
    }

    pub fn col_hidden(&self, si: usize, col: u32) -> bool {
        self.file.sheet(si).is_ok_and(|ws| {
            ws.column_dimension_by_number(col + 1)
                .is_some_and(|c| c.hidden())
        })
    }

    /// Whether the row is hidden by a filter.
    pub fn row_filtered(&self, si: usize, row: u32) -> bool {
        self.row_hidden(si, row) && self.shape(si).is_some_and(|s| s.filters_row(row))
    }
}

impl Book {
    pub(super) fn about(&self) -> About<'_> {
        About {
            file: &self.file,
            sheets: &self.sheets,
            names: &self.names_read,
        }
    }

    /// The merged cells, the filter and the tables of a sheet.
    pub(super) fn shape(&self, si: usize) -> Option<&Shape> {
        self.about().shape(si)
    }

    /// The merged cells of a sheet.
    pub(super) fn merges(&self, si: usize) -> &[RangeRef] {
        self.shape(si).map_or(&[], |s| &s.merges)
    }

    /// The filter of a sheet.
    pub(super) fn filter(&self, si: usize) -> Option<&gm::AutoFilter> {
        self.shape(si)?.filter.as_ref()
    }

    /// The merged cells, the filter or the tables of the sheet changed in the file.
    pub(super) fn reshaped(&mut self, si: usize) {
        if let Some(b) = self.sheets.get_mut(si) {
            b.shape = OnceLock::new();
        }
    }

    /// Those of every sheet may have.
    pub(super) fn reshaped_all(&mut self) {
        for b in &mut self.sheets {
            b.shape = OnceLock::new();
        }
    }

    /// The names of the workbook (without Excel's own), as the engine reads them.
    pub(super) fn defined(&self) -> &[gm::DefinedName] {
        self.about().names()
    }

    /// The names changed in the file.
    pub(super) fn renamed(&mut self) {
        self.names_read = OnceLock::new();
    }

    /// Makes `names` the names of the workbook (Excel's own stay as they are).
    pub(super) fn set_defined(&mut self, names: Vec<gm::DefinedName>) {
        let sheets = self.file.sheet_count();
        // umya keeps the names of the file in two places; they all go into the workbook's
        // list, but Excel's own, which stay where they are.
        for ws in self.file.sheet_collection_mut() {
            ws.defined_names_mut().retain(|d| builtin_name(d.name()));
        }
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
            d.set_address(fmla::text_to_file(&n.formula));
            d.set_hidden(n.hidden);
            if let Some(s) = n.scope.filter(|s| *s < sheets) {
                d.set_local_sheet_id(s as u32);
            }
            list.push(d);
        }
        self.file.set_defined_names(list);
        self.renamed();
    }

    /// Checks that what was read of the file is what the file has now: that nothing changed
    /// the merged cells, the filters, the tables or the names without saying so.
    #[cfg(debug_assertions)]
    pub(super) fn check_read(&self) {
        assert_eq!(
            self.sheets.len(),
            self.file.sheet_count(),
            "sheets beside the file"
        );
        for (si, b) in self.sheets.iter().enumerate() {
            if let Some(read) = b.shape.get() {
                let now = shape_of(&self.file, si);
                assert_eq!(
                    format!("{:?}", (&read.merges, &read.filter, &read.tables)),
                    format!("{:?}", (&now.merges, &now.filter, &now.tables)),
                    "the shape read of sheet {si} is not the file's"
                );
            }
        }
        if let Some(read) = self.names_read.get() {
            assert_eq!(
                read,
                &names_of(&self.file),
                "the names read are not the file's"
            );
        }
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
