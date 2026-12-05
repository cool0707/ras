//! What the input rules (データの入力規則) and the conditional formats (条件付き書式) of a
//! sheet are made of, shared by the stand-in for Excel (`book`, through umya-spreadsheet) and
//! the edits of the file (`patch`): the cells a rule is on, and the values its attributes take.

use gridcraft_core::{CellRef, RangeRef};

/// The ranges of a `sqref` (`A1:B2 D5`).
pub(crate) fn ranges(sqref: &str) -> Vec<RangeRef> {
    sqref
        .split_whitespace()
        .filter_map(|r| RangeRef::parse(&r.replace('$', "")))
        .collect()
}

/// The `sqref` of ranges.
pub(crate) fn sqref(list: &[RangeRef]) -> String {
    list.iter().map(RangeRef::a1).collect::<Vec<_>>().join(" ")
}

/// `a` without the cells of `b`: up to four ranges (above, below, left and right of `b`).
pub(crate) fn subtract(a: RangeRef, b: &RangeRef) -> Vec<RangeRef> {
    let Some(x) = a.intersection(b) else {
        return vec![a];
    };
    let r = |r0: u32, c0: u32, r1: u32, c1: u32| {
        RangeRef::new(CellRef { row: r0, col: c0 }, CellRef { row: r1, col: c1 })
    };
    let mut out = Vec::new();
    if x.start.row > a.start.row {
        out.push(r(a.start.row, a.start.col, x.start.row - 1, a.end.col));
    }
    if x.end.row < a.end.row {
        out.push(r(x.end.row + 1, a.start.col, a.end.row, a.end.col));
    }
    if x.start.col > a.start.col {
        out.push(r(x.start.row, a.start.col, x.end.row, x.start.col - 1));
    }
    if x.end.col < a.end.col {
        out.push(r(x.start.row, x.end.col + 1, x.end.row, a.end.col));
    }
    out
}

/// The ranges of `sqref` without the cells of `clear`; None when they keep all their cells.
pub(crate) fn cleared(sqref: &str, clear: &[RangeRef]) -> Option<Vec<RangeRef>> {
    let list = ranges(sqref);
    if !list.iter().any(|a| clear.iter().any(|b| a.intersects(b))) {
        return None;
    }
    let mut left = list;
    for b in clear {
        left = left.into_iter().flat_map(|a| subtract(a, b)).collect();
    }
    Some(left)
}

/// How the rules of a sheet's conditional formats join their halves of Excel 2010 (a data
/// bar's look, in the sheet's `extLst`): by the id of each (the rule's `<x14:id>`, the half's
/// `id`), the first half with it not taken. `main`, `ext`: the ids of the rules of the sheet, of
/// those of the `extLst`. For each rule of the sheet, the index of its half in `ext`; those of
/// `ext` none takes are rules of their own.
pub(crate) fn join_halves(main: &[Option<&str>], ext: &[Option<&str>]) -> Vec<Option<usize>> {
    let mut taken = vec![false; ext.len()];
    main.iter()
        .map(|id| {
            let id = id.filter(|id| !id.is_empty())?;
            let i = (0..ext.len()).find(|&i| !taken[i] && ext[i] == Some(id))?;
            taken[i] = true;
            Some(i)
        })
        .collect()
}

/// The kinds of an input rule; empty: "すべての値" (a rule of messages alone).
pub(crate) const VALIDATION_KINDS: &[&str] = &[
    "",
    "whole",
    "decimal",
    "list",
    "date",
    "time",
    "textLength",
    "custom",
];

/// The comparisons of an input rule and of a conditional format of cell values.
pub(crate) const OPERATORS: &[&str] = &[
    "between",
    "notBetween",
    "equal",
    "notEqual",
    "greaterThan",
    "lessThan",
    "greaterThanOrEqual",
    "lessThanOrEqual",
];

/// The styles of the message of an input rule.
pub(crate) const ERROR_STYLES: &[&str] = &["stop", "warning", "information"];

/// The modes of the IME an input rule sets.
pub(crate) const IME_MODES: &[&str] = &[
    "noControl",
    "on",
    "off",
    "disabled",
    "hiragana",
    "fullKatakana",
    "halfKatakana",
    "fullAlpha",
    "halfAlpha",
];

/// The kinds of a conditional format.
pub(crate) const COND_KINDS: &[&str] = &[
    "cellIs",
    "expression",
    "containsText",
    "notContainsText",
    "beginsWith",
    "endsWith",
    "containsBlanks",
    "notContainsBlanks",
    "containsErrors",
    "notContainsErrors",
    "duplicateValues",
    "uniqueValues",
    "top10",
    "aboveAverage",
    "timePeriod",
    "dataBar",
    "colorScale",
    "iconSet",
];

/// The periods of a conditional format of dates.
pub(crate) const PERIODS: &[&str] = &[
    "today",
    "yesterday",
    "tomorrow",
    "last7Days",
    "thisWeek",
    "lastWeek",
    "nextWeek",
    "thisMonth",
    "lastMonth",
    "nextMonth",
];

/// The icon sets and how many icons each has: those of Excel 2007, then those of Excel 2010
/// ([`X14_ICONS`]).
pub const ICON_SETS: &[(&str, usize)] = &[
    ("3Arrows", 3),
    ("3ArrowsGray", 3),
    ("3Flags", 3),
    ("3TrafficLights1", 3),
    ("3TrafficLights2", 3),
    ("3Signs", 3),
    ("3Symbols", 3),
    ("3Symbols2", 3),
    ("4Arrows", 4),
    ("4ArrowsGray", 4),
    ("4RedToBlack", 4),
    ("4Rating", 4),
    ("4TrafficLights", 4),
    ("5Arrows", 5),
    ("5ArrowsGray", 5),
    ("5Rating", 5),
    ("5Quarters", 5),
    ("3Stars", 3),
    ("3Triangles", 3),
    ("5Boxes", 5),
];

/// The icon sets of Excel 2010, which the file has in the sheet's `extLst` alone.
pub(crate) const X14_ICONS: &[&str] = &["3Stars", "3Triangles", "5Boxes"];
