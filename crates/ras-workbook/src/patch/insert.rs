//! What Excel's 挿入 tab puts on a sheet that `ras book edit` makes of its cells: tables (their
//! names and headings, a table given another range). Hyperlinks and notes are the model's
//! (`Book`).

use std::collections::HashSet;

use gridcraft_core::{CellRef, RangeRef};

use super::{Op, Result, around, sheet_index};
use crate::book::Book;

// ---------------------------------------------------------------------------- the parts

// ---------------------------------------------------------------------------- hyperlinks

// ---------------------------------------------------------------------------- notes

// ---------------------------------------------------------------------------- tables

/// The headings of a table: what its first row shows, each a text of its own, as Excel names
/// the columns. An empty one is 列<n> and one shown before gets <n> after it, from one number
/// for both (from 1; 2 at least after a heading), the next after each name made, passing over
/// names the row has (later ones too) or has been given: `[q, , q, ]` is `[q, 列1, q2, 列3]`.
fn headings(shown: &[String]) -> Vec<String> {
    let given: Vec<String> = shown
        .iter()
        .map(|t| t.replace(['\r', '\n'], " ").chars().take(255).collect())
        .collect();
    let same = |a: &str, b: &str| a.to_lowercase() == b.to_lowercase();
    let mut out: Vec<String> = Vec::new();
    let mut next = 1;
    for text in &given {
        let empty = text.trim().is_empty();
        if !empty && !out.iter().any(|o| same(o, text)) {
            out.push(text.clone());
            continue;
        }
        let base = if empty { "列" } else { text.as_str() };
        let mut n = if empty { next } else { next.max(2) };
        let taken = |name: &str, out: &[String]| given.iter().chain(out).any(|o| same(o, name));
        while taken(&format!("{base}{n}"), &out) {
            n += 1;
        }
        out.push(format!("{base}{n}"));
        next = n + 1;
    }
    out
}

/// [`table_cells`], with `book` the workbook of the file.
pub(super) fn table_cells_on(
    book: &mut Book,
    sheet: &str,
    range: RangeRef,
    header: bool,
) -> Result<(Vec<Op>, RangeRef)> {
    let si = sheet_index(book, sheet)?;
    let info = book.sheet_summary(si)?;
    let mut range = around(book, si, range);
    if range.is_full_rows() || range.is_full_cols() {
        // Whole rows or columns: as much of them as is used.
        range = info
            .used_range
            .and_then(|u| u.intersection(&range))
            .ok_or(ras_i18n::tr!(
                "テーブルにするデータがありません",
                "There is no data to make a table of"
            ))?;
    }
    if range.width() > 16_384 || range.count() > 10_000_000 {
        return Err(ras_i18n::tr!(
            "テーブルにする範囲が大きすぎます",
            "The range to make a table of is too large"
        )
        .into());
    }
    for t in &info.tables {
        if RangeRef::parse(&t.range).is_some_and(|r| r.intersects(&range)) {
            return Err(ras_i18n::trf!(
                "テーブルは重ねられません（{} の範囲 {} と重なります）",
                "Tables cannot overlap (it overlaps the range {1} of {0})",
                t.name,
                t.range
            ));
        }
    }
    for m in &info.merged {
        if RangeRef::parse(&m.replace('$', "")).is_some_and(|r| r.intersects(&range)) {
            return Err(ras_i18n::trf!(
                "結合したセル（{m}）を含む範囲はテーブルにできません。結合を解除してください",
                "A range with merged cells ({m}) cannot be made a table. Unmerge them"
            ));
        }
    }
    let name = book.sheet_name(si).unwrap_or(sheet).to_string();
    let mut ops = Vec::new();
    if info
        .filter
        .as_deref()
        .and_then(|f| RangeRef::parse(&f.replace('$', "")))
        .is_some_and(|f| f.intersects(&range))
    {
        // The table's own filter takes the place of the sheet's.
        ops.push(Op::Filter {
            sheet: name.clone(),
            range: None,
        });
    }
    let (c1, c2) = (range.start.col, range.end.col);
    let row = |r: u32| RangeRef::new(CellRef::new(r, c1), CellRef::new(r, c2));
    let shown: Vec<(CellRef, String, bool)> = if header {
        // Every column has a heading, empty cells (which `cells` leaves out) too.
        let mut cells = book.cells(si, row(range.start.row))?.into_iter().peekable();
        row(range.start.row)
            .iter()
            .map(|at| match cells.next_if(|c| c.at == at) {
                Some(c) => {
                    let plain = c.formula.is_none() && matches!(c.value, crate::book::Val::Text(_));
                    (c.at, c.text, plain)
                }
                None => (at, String::new(), false),
            })
            .collect()
    } else {
        if range.end.row + 1 >= super::MAX_ROWS {
            return Err(ras_i18n::tr!(
                "見出しの行を挿入できません（シートの最後の行にデータがあります）",
                "Cannot insert the header row (the last row of the sheet has data)"
            )
            .into());
        }
        ops.push(Op::Insert {
            sheet: name.clone(),
            range: row(range.start.row),
            right: false,
        });
        range = RangeRef::new(range.start, CellRef::new(range.end.row + 1, range.end.col));
        row(range.start.row)
            .iter()
            .map(|at| (at, String::new(), false))
            .collect()
    };
    let names = headings(&shown.iter().map(|s| s.1.clone()).collect::<Vec<_>>());
    for ((at, text, plain), heading) in shown.iter().zip(&names) {
        if !(*plain && text == heading) {
            ops.push(Op::Set {
                sheet: name.clone(),
                range: RangeRef::cell(*at),
                text: format!("'{heading}"),
            });
        }
    }
    if range.height() == 1 {
        // Only headings: a row for the data under them.
        if range.end.row + 1 >= super::MAX_ROWS {
            return Err(ras_i18n::tr!(
                "テーブルにはデータの行が必要です",
                "A table needs a data row"
            )
            .into());
        }
        range = RangeRef::new(range.start, CellRef::new(range.end.row + 1, range.end.col));
    }
    Ok((ops, range))
}

/// Whether `name` can name a table: a letter, `_` or `\` first, then letters, digits, `_` and
/// `.`; not a cell's address (A1, R1C1) nor R or C.
pub(super) fn table_name_ok(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return false;
    }
    if !name
        .chars()
        .all(|c| c.is_alphanumeric() || c == '_' || c == '.' || c == '\\')
    {
        return false;
    }
    if name.chars().count() > 255 || matches!(name.to_ascii_uppercase().as_str(), "R" | "C") {
        return false;
    }
    let upper = name.to_ascii_uppercase();
    let r1c1 = upper
        .strip_prefix('R')
        .map(|rest| {
            let digits = rest.trim_start_matches(|c: char| c.is_ascii_digit());
            digits
                .strip_prefix('C')
                .is_some_and(|d| d.chars().all(|c| c.is_ascii_digit()))
        })
        .unwrap_or(false);
    !(r1c1 || CellRef::parse(name).is_some())
}

/// [`table`] made on the workbook's model: the same name (given, or テーブル<n>), columns
/// (named by the headings) and style.
pub(super) fn table_on_model(
    book: &mut Book,
    sheet: &str,
    range: RangeRef,
    name: Option<&str>,
) -> Result<()> {
    use umya_spreadsheet::{ShowColumn, ShowStripes, Table, TableColumn, TableStyleInfo};
    let si = sheet_index(book, sheet)?;
    let head = RangeRef::new(range.start, CellRef::new(range.start.row, range.end.col));
    let shown: Vec<String> = book.cells(si, head)?.into_iter().map(|c| c.text).collect();
    let columns = headings(&shown);
    let mut taken = book.all_table_names();
    taken.extend(book.all_defined_names());
    let name = table_name(name, &taken)?;
    let at = |c: CellRef| (c.col + 1, c.row + 1);
    let mut table = Table::new(&name, (at(range.start), at(range.end)));
    for c in &columns {
        table.add_column(TableColumn::new(c));
    }
    table.set_totals_row_shown(false);
    table.set_style_info(Some(TableStyleInfo::new(
        "TableStyleMedium2",
        ShowColumn::Hide,
        ShowColumn::Hide,
        ShowStripes::Show,
        ShowStripes::Hide,
    )));
    book.add_table(si, table)
}

/// The name of a new table: `name` as given (a name Excel takes, not one of `taken`, the names
/// of the workbook lowercase), or the first テーブル<n> free.
fn table_name(name: Option<&str>, taken: &HashSet<String>) -> Result<String> {
    Ok(match name {
        Some(n) => {
            let n = n.trim();
            if !table_name_ok(n) {
                return Err(ras_i18n::trf!(
                    "テーブル名 `{n}` は使えません（先頭は文字か _、ほかは文字・数字・_・. で、セルの番地と同じものは使えません）",
                    "The table name `{n}` cannot be used (it starts with a letter or _, the rest are letters, digits, _ and ., and it cannot be a cell address)"
                ));
            }
            if taken.contains(&n.to_lowercase()) {
                return Err(ras_i18n::trf!(
                    "名前 `{n}` は既に使われています",
                    "The name `{n}` is already used"
                ));
            }
            n.to_string()
        }
        None => (1..)
            .map(|n| format!("テーブル{n}"))
            .find(|n| !taken.contains(&n.to_lowercase()))
            .unwrap_or_default(),
    })
}

/// [`table_resize`] on the workbook `book`.
pub(super) fn table_resize_on_model(
    book: &mut Book,
    sheet: &str,
    name: &str,
    range: RangeRef,
) -> Result<()> {
    let si = sheet_index(book, sheet)?;
    let missing = || ras_i18n::trf!("テーブル `{name}` がありません", "No table `{name}`");
    let had = book
        .edit_table(si, name, |t| {
            let (a, b) = t.area();
            let at =
                |c: &umya_spreadsheet::Coordinate| CellRef::new(c.row_num() - 1, c.col_num() - 1);
            Had {
                old: RangeRef::new(at(a), at(b)),
                header: t.header_row_count() != 0,
                totals: t.totals_row_count(),
                names: t.columns().iter().map(|c| c.name().to_string()).collect(),
            }
        })?
        .ok_or_else(missing)?;
    let totals = had.totals;
    let Some((ops, names)) = resize_cells(book, sheet, &had, range)? else {
        return Ok(());
    };
    super::model::edit_book(book, &ops)?;
    book.edit_table(si, name, |t| {
        let at = |c: CellRef| (c.col + 1, c.row + 1);
        t.set_area((at(range.start), at(range.end)));
        if !t.auto_filter().range().range().is_empty() {
            let filter = RangeRef::new(
                range.start,
                CellRef::new(range.end.row - totals, range.end.col),
            );
            t.auto_filter_mut().set_range(filter.a1());
        }
        let keep = t.columns().len().min(names.len());
        t.truncate_columns(keep);
        for n in &names[keep..] {
            t.add_column(umya_spreadsheet::TableColumn::new(n));
        }
    })?
    .ok_or_else(missing)?;
    Ok(())
}

/// What a table had before it is given another range.
struct Had {
    old: RangeRef,
    header: bool,
    totals: u32,
    names: Vec<String>,
}

/// The edits of the cells giving the table that `had` the range `range` makes (the headings of
/// the columns added, the formulas of its calculated columns continued), and the names of its
/// columns then. None when the table has that range already.
fn resize_cells(
    book: &mut Book,
    sheet: &str,
    had: &Had,
    range: RangeRef,
) -> Result<Option<(Vec<Op>, Vec<String>)>> {
    let Had {
        old,
        header,
        totals,
        names: names_now,
    } = had;
    let (old, header, totals) = (*old, *header, *totals);
    if range.start != old.start {
        return Err(ras_i18n::tr!(
            "テーブルの見出しは同じ行のままで、範囲は元のテーブルと同じセルから始めてください",
            "The headings of a table stay in their row, and the range starts at the same cell as the table"
        )
        .into());
    }
    if range.height() < 1 + u32::from(header) + totals {
        return Err(ras_i18n::tr!(
            "テーブルには 1 行以上のデータの行が必要です",
            "A table needs one row of data or more"
        )
        .into());
    }
    if range == old {
        return Ok(None);
    }
    // The headings of the columns added, and the formulas to continue.
    let si = sheet_index(book, sheet)?;
    let mut ops: Vec<Op> = Vec::new();
    let keep = names_now.len().min(range.width() as usize);
    let mut names: Vec<String> = names_now[..keep].to_vec();
    if header && range.width() as usize > keep {
        let head = RangeRef::new(
            CellRef::new(range.start.row, range.start.col + keep as u32),
            CellRef::new(range.start.row, range.end.col),
        );
        // (Each column's heading as it shows, empty ones too.)
        let mut shown: Vec<String> = book
            .get(si, head, crate::book::Read::Text)?
            .into_iter()
            .next()
            .unwrap_or_default()
            .into_iter()
            .map(|v| match v {
                crate::book::Val::Text(t) => t,
                _ => String::new(),
            })
            .collect();
        shown.resize(head.width() as usize, String::new());
        let all: Vec<String> = names.iter().cloned().chain(shown.iter().cloned()).collect();
        let made = headings(&all);
        for (i, text) in shown.iter().enumerate() {
            let name = made[keep + i].clone();
            if text.trim().is_empty() || *text != name {
                ops.push(Op::Set {
                    sheet: sheet.to_string(),
                    range: RangeRef::cell(CellRef::new(range.start.row, head.start.col + i as u32)),
                    text: name.clone(),
                });
            }
            names.push(name);
        }
    }
    while names.len() < range.width() as usize {
        names.push(format!("列{}", names.len() + 1));
    }
    // (Calculated columns: every row of data of the column has the same formula.)
    let first = old.start.row + u32::from(header);
    let last_old = old.end.row - totals;
    let last_new = range.end.row - totals;
    if last_new > last_old && last_old >= first {
        for c in old.start.col..=old.end.col.min(range.end.col) {
            let mut r1c1: Vec<String> = Vec::new();
            let column = RangeRef::new(CellRef::new(first, c), CellRef::new(last_old, c));
            for row in book.get(si, column, crate::book::Read::FormulaR1C1)? {
                r1c1.push(match row.into_iter().next() {
                    Some(crate::book::Val::Text(s)) => s,
                    _ => String::new(),
                });
            }
            if r1c1.first().is_some_and(|f| f.starts_with('='))
                && r1c1.iter().all(|f| *f == r1c1[0])
            {
                ops.push(Op::Autofill {
                    sheet: sheet.to_string(),
                    from: RangeRef::cell(CellRef::new(last_old, c)),
                    to: RangeRef::new(CellRef::new(last_old, c), CellRef::new(last_new, c)),
                });
            }
        }
    }
    Ok(Some((ops, names)))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn names_and_headings() {
        assert!(table_name_ok("売上表") && table_name_ok("_t.1") && table_name_ok("Table1"));
        for bad in ["", "1a", "A1", "R1C1", "r2c", "C", "a b", "x-y"] {
            assert!(!table_name_ok(bad), "{bad}");
        }
        let h = |v: &[&str]| headings(&v.iter().map(|s| s.to_string()).collect::<Vec<_>>());
        // As Excel 2021 names them.
        for (row, names) in [
            (&["", "a", ""][..], &["列1", "a", "列2"][..]),
            (&["a", "a", "", "a"], &["a", "a2", "列3", "a4"]),
            (&["x", "x", "x"], &["x", "x2", "x3"]),
            (&["", "", "b", ""], &["列1", "列2", "b", "列3"]),
            (&["列1", "", ""], &["列1", "列2", "列3"]),
            (&["a", "A", "a2", "a"], &["a", "A3", "a2", "a4"]),
            (&["", "列1", ""], &["列2", "列1", "列3"]),
            (&["q", "", "q", ""], &["q", "列1", "q2", "列3"]),
            (&["1", "1", ""], &["1", "12", "列3"]),
            (
                &["Name", "Qty", "qty", "2026", ""],
                &["Name", "Qty", "qty2", "2026", "列3"],
            ),
        ] {
            assert_eq!(h(row), names, "{row:?}");
        }
    }
}
