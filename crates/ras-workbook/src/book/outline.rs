//! The outline of a sheet (データ > アウトライン): rows and columns grouped in up to 7 levels
//! (`Range.Group` / `Ungroup` / `OutlineLevel`), their details hidden and shown from the row or
//! column that sums them up (`Range.ShowDetail`), by level (`Outline.ShowLevels`), and the
//! outline cleared (`Range.ClearOutline`). As Excel 2021 does them:
//!
//! - A line (a row or a column) has a level (0 to 7; `OutlineLevel` is one more), may be
//!   hidden, and may be marked collapsed. The lines of a group are the lines next to its summary
//!   that are deeper than it: before it, or (the summaries above or to the left) after it.
//! - Hiding the details of a line that sums nothing up but is in a group hides the details of
//!   that group's summary. Shown again, the lines of the groups inside that were collapsed
//!   themselves stay hidden.
//! - `ShowLevels(n)` hides the lines deeper than `n` and shows the others that are in a group;
//!   the lines that are in none are left as they are. The summaries of the level shown last are
//!   marked collapsed, those above them are not any more, and the deeper ones keep their marks.
//! - Where the summaries are cannot be changed on a sheet with a table (error 1004).

use std::collections::BTreeMap;

use gridcraft_core::RangeRef;
use serde_json::{Value as Json, json};

use super::{Book, MAX_COLS, MAX_ROWS, Result};

/// The deepest level of the file (`outlineLevel`): `OutlineLevel` 8.
const DEEPEST: u8 = 7;

/// The most lines grouped at once (whole rows of the sheet are a million).
const MOST: u32 = 200_000;

/// What the outline keeps of a line.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
struct Line {
    level: u8,
    hidden: bool,
    collapsed: bool,
}

/// The lines of one direction that the outline says something of, by their number (from 0).
#[derive(Clone, Default)]
struct Lines {
    of: BTreeMap<u32, Line>,
    /// The summary of a group is after its lines (below, to the right), not before.
    after: bool,
    /// One more than the last line of the sheet.
    end: u32,
}

impl Lines {
    fn at(&self, i: u32) -> Line {
        self.of.get(&i).copied().unwrap_or_default()
    }

    fn level(&self, i: u32) -> u8 {
        self.at(i).level
    }

    /// The lines the line `at` sums up: those next to it that are deeper.
    fn details(&self, at: u32) -> Option<(u32, u32)> {
        let l = self.level(at);
        if self.after {
            if at == 0 || self.level(at - 1) <= l {
                return None;
            }
            let mut lo = at - 1;
            while lo > 0 && self.level(lo - 1) > l {
                lo -= 1;
            }
            Some((lo, at - 1))
        } else {
            if at + 1 >= self.end || self.level(at + 1) <= l {
                return None;
            }
            let mut hi = at + 1;
            while hi + 1 < self.end && self.level(hi + 1) > l {
                hi += 1;
            }
            Some((at + 1, hi))
        }
    }

    /// The summary line `ShowDetail` of the line `at` is about, and its details: `at` itself
    /// when it sums lines up, else the summary of the group it is in.
    fn group(&self, at: u32) -> Option<(u32, u32, u32)> {
        if let Some((lo, hi)) = self.details(at) {
            return Some((at, lo, hi));
        }
        let l = self.level(at);
        if l == 0 {
            return None;
        }
        let summary = if self.after {
            let mut hi = at;
            while hi + 1 < self.end && self.level(hi + 1) >= l {
                hi += 1;
            }
            (hi + 1 < self.end).then_some(hi + 1)?
        } else {
            let mut lo = at;
            while lo > 0 && self.level(lo - 1) >= l {
                lo -= 1;
            }
            lo.checked_sub(1)?
        };
        self.details(summary).map(|(lo, hi)| (summary, lo, hi))
    }

    /// The lines of `lo..=hi` (all deeper than `depth - 1`) shown when their group is: those of
    /// the level `depth`, and of the groups inside whose own summary is not collapsed.
    fn opened(&self, lo: u32, hi: u32, depth: u8, out: &mut Vec<u32>) {
        let mut i = lo;
        while i <= hi {
            if self.level(i) <= depth {
                out.push(i);
                i += 1;
                continue;
            }
            let mut end = i;
            while end < hi && self.level(end + 1) > depth {
                end += 1;
            }
            // (Summed up by a line outside: by the summary of the group being opened.)
            let summary = if self.after {
                (end < hi).then_some(end + 1)
            } else {
                (i > lo).then(|| i - 1)
            };
            if !summary.is_some_and(|s| self.at(s).collapsed) {
                self.opened(i, end, depth + 1, out);
            }
            i = end + 1;
        }
    }

    /// Whether every line of `lo..=hi` is hidden.
    fn all_hidden(&self, lo: u32, hi: u32) -> bool {
        self.of.range(lo..=hi).filter(|(_, l)| l.hidden).count() as u64 == (hi - lo) as u64 + 1
    }

    fn deepest(&self) -> u8 {
        self.of.values().map(|l| l.level).max().unwrap_or(0)
    }
}

impl Book {
    /// Where the summaries of the groups of sheet `si` are: (below the rows, right of the
    /// columns). Excel's default is both.
    pub fn outline_summary(&self, si: usize) -> (bool, bool) {
        self.model
            .sheet(si)
            .and_then(|s| self.summaries.get(&s.uid.get()))
            .map_or((true, true), |s| (s.0, s.1))
    }

    /// `Outline.SummaryRow` / `SummaryColumn` (None: as it is). Excel refuses them on a sheet
    /// with a table.
    pub fn set_outline_summary(
        &mut self,
        si: usize,
        below: Option<bool>,
        right: Option<bool>,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let now = self.outline_summary(si);
        let next = (below.unwrap_or(now.0), right.unwrap_or(now.1));
        if self.file.sheet(si).is_ok_and(|ws| !ws.tables().is_empty()) {
            return Err(crate::patch::summary_with_table().to_string());
        }
        if next != now {
            let uid = self.model.sheet(si).expect("checked").uid.get();
            self.summaries.insert(uid, (next.0, next.1, true));
        }
        Ok(())
    }

    /// The summaries as the file has them (`patch::sheet_extras`), when the workbook is opened.
    pub(super) fn read_summaries(&mut self, data: &[u8]) {
        self.read_color_filters(data);
        self.read_page_extras(data);
        let Ok(extras) = crate::patch::sheet_extras(data) else {
            return;
        };
        for (name, x) in extras {
            if x.summary == (true, true) {
                continue;
            }
            if let Some(uid) = self
                .find_sheet(&name)
                .and_then(|si| self.model.sheet(si))
                .map(|s| s.uid.get())
            {
                self.summaries
                    .insert(uid, (x.summary.0, x.summary.1, false));
            }
        }
    }

    /// The bytes of the saved file with the summaries changed since it was read written into
    /// its sheets (umya-spreadsheet keeps `outlinePr` as it read it).
    pub(super) fn write_summaries(&self, mut bytes: Vec<u8>) -> Result<Vec<u8>> {
        for sh in &self.model.sheets {
            if let Some((below, right, true)) = self.summaries.get(&sh.uid.get()) {
                bytes =
                    crate::patch::outline_summary(&bytes, &sh.name, Some(*below), Some(*right))?;
            }
        }
        Ok(bytes)
    }

    fn lines(&self, si: usize, columns: bool) -> Lines {
        let mut of = BTreeMap::new();
        let (below, right) = self.outline_summary(si);
        if let Ok(ws) = self.file.sheet(si) {
            if columns {
                for c in ws.column_dimensions() {
                    let line = Line {
                        level: c.outline_level(),
                        hidden: c.hidden(),
                        collapsed: c.collapsed(),
                    };
                    if c.col_num() > 0 && line != Line::default() {
                        of.insert(c.col_num() - 1, line);
                    }
                }
            } else {
                for r in ws.row_dimensions() {
                    let line = Line {
                        level: r.outline_level(),
                        hidden: r.hidden(),
                        collapsed: r.collapsed(),
                    };
                    if r.row_num() > 0 && line != Line::default() {
                        of.insert(r.row_num() - 1, line);
                    }
                }
            }
        }
        Lines {
            of,
            after: if columns { right } else { below },
            end: if columns { MAX_COLS } else { MAX_ROWS },
        }
    }

    /// Writes the levels and the marks of `lines` that changed, and hides and shows its lines.
    fn store_lines(&mut self, si: usize, columns: bool, was: &Lines, now: &Lines) {
        let mut hidden_changed = false;
        let keys: Vec<u32> = was.of.keys().chain(now.of.keys()).copied().collect();
        for i in keys {
            let (a, b) = (was.at(i), now.at(i));
            if a == b {
                continue;
            }
            if a.hidden != b.hidden {
                hidden_changed |= self.hide(si, columns, i, b.hidden);
            }
            if (a.level, a.collapsed) != (b.level, b.collapsed)
                && let Ok(ws) = self.file.sheet_mut(si)
            {
                if columns {
                    ws.column_dimension_by_number_mut(i + 1)
                        .set_outline_level(b.level)
                        .set_collapsed(b.collapsed);
                } else {
                    ws.row_dimension_mut(i + 1)
                        .set_outline_level(b.level)
                        .set_collapsed(b.collapsed);
                }
            }
        }
        if let Ok(ws) = self.file.sheet_mut(si) {
            let deepest = now.deepest();
            let format = ws.sheet_format_properties_mut();
            if columns {
                if format.outline_level_column() != deepest {
                    format.set_outline_level_column(deepest);
                }
            } else if format.outline_level_row() != deepest {
                format.set_outline_level_row(deepest);
            }
        }
        if hidden_changed {
            // SUBTOTAL and AGGREGATE leave hidden rows out.
            self.rebuild = true;
        }
    }

    fn checked_lines(&self, si: usize, columns: bool, lo: u32, hi: u32) -> Result<()> {
        self.check_sheet(si)?;
        let end = if columns { MAX_COLS } else { MAX_ROWS };
        if lo > hi || hi >= end {
            return Err(
                ras_i18n::tr!("範囲がシートの外です", "The range is outside the sheet").into(),
            );
        }
        Ok(())
    }

    /// `Range.OutlineLevel` of the lines `lo..=hi` (rows; `columns`: columns), 1 for those in no
    /// group; None when they differ.
    pub fn outline_level(&self, si: usize, columns: bool, lo: u32, hi: u32) -> Result<Option<u8>> {
        self.checked_lines(si, columns, lo, hi)?;
        let lines = self.lines(si, columns);
        let first = lines.level(lo);
        let grouped = lines.of.range(lo..=hi).filter(|(_, l)| l.level > 0);
        let same = if first == 0 {
            grouped.count() == 0
        } else {
            let mut n = 0u64;
            let all = grouped.inspect(|_| n += 1).all(|(_, l)| l.level == first);
            all && n == (hi - lo) as u64 + 1
        };
        Ok(same.then_some(first + 1))
    }

    /// The marks of the summary lines of `lo..=hi` as Excel leaves them after their levels
    /// change: collapsed when all the lines they sum up are hidden.
    fn remark(lines: &mut Lines, lo: u32, hi: u32) {
        let last = hi.min(lines.end - 1);
        // (Only the lines the outline knows, and those next to them, can sum lines up.)
        let mut near: Vec<u32> = lines
            .of
            .range(lo.saturating_sub(1)..=last.saturating_add(1).min(lines.end - 1))
            .flat_map(|(i, _)| [i.saturating_sub(1), *i, (*i + 1).min(lines.end - 1)])
            .filter(|i| (lo..=last).contains(i))
            .collect();
        near.sort_unstable();
        near.dedup();
        for i in near {
            let collapsed = lines
                .details(i)
                .is_some_and(|(a, b)| lines.all_hidden(a, b));
            if lines.at(i).collapsed != collapsed {
                lines.of.entry(i).or_default().collapsed = collapsed;
            }
        }
    }

    /// `Range.Group` (`on`) / `Ungroup` of the lines `lo..=hi`: one level deeper, or one less.
    /// An error when none of them can go deeper (they are at the 8th level), or none is in a
    /// group.
    pub fn group_lines(
        &mut self,
        si: usize,
        columns: bool,
        lo: u32,
        hi: u32,
        on: bool,
    ) -> Result<()> {
        self.checked_lines(si, columns, lo, hi)?;
        let was = self.lines(si, columns);
        let mut now = was.clone();
        let mut changed = false;
        if on {
            if hi - lo >= MOST {
                return Err(ras_i18n::trf!(
                    "一度にグループ化できるのは {MOST} 行までです",
                    "At most {MOST} rows can be grouped at once"
                ));
            }
            for i in lo..=hi {
                let line = now.of.entry(i).or_default();
                if line.level < DEEPEST {
                    line.level += 1;
                    changed = true;
                }
            }
            if !changed {
                return Err(ras_i18n::tr!(
                    "これ以上グループ化できません（アウトラインは 8 レベルまでです）",
                    "Cannot group any deeper (an outline has 8 levels at most)"
                )
                .into());
            }
        } else {
            for (_, line) in now.of.range_mut(lo..=hi) {
                if line.level > 0 {
                    line.level -= 1;
                    changed = true;
                }
            }
            if !changed {
                return Err(ras_i18n::tr!(
                    "グループ化されていないため、グループを解除できません",
                    "Cannot ungroup: the rows or columns are not grouped"
                )
                .into());
            }
        }
        Self::remark(&mut now, lo, hi);
        self.store_lines(si, columns, &was, &now);
        Ok(())
    }

    /// `Range.OutlineLevel = level` (1 to 8) for the lines `lo..=hi`.
    pub fn set_outline_level(
        &mut self,
        si: usize,
        columns: bool,
        lo: u32,
        hi: u32,
        level: u8,
    ) -> Result<()> {
        self.checked_lines(si, columns, lo, hi)?;
        if !(1..=DEEPEST + 1).contains(&level) {
            return Err(ras_i18n::tr!(
                "アウトラインのレベルは 1 から 8 です",
                "An outline level is 1 to 8"
            )
            .into());
        }
        if level > 1 && hi - lo >= MOST {
            return Err(ras_i18n::trf!(
                "一度にグループ化できるのは {MOST} 行までです",
                "At most {MOST} rows can be grouped at once"
            ));
        }
        let was = self.lines(si, columns);
        let mut now = was.clone();
        if level == 1 {
            for (_, line) in now.of.range_mut(lo..=hi) {
                line.level = 0;
            }
        } else {
            for i in lo..=hi {
                now.of.entry(i).or_default().level = level - 1;
            }
        }
        Self::remark(&mut now, lo, hi);
        self.store_lines(si, columns, &was, &now);
        Ok(())
    }

    /// `Range.ShowDetail` of the line `at`: false when the lines it sums up are collapsed.
    pub fn show_detail(&self, si: usize, columns: bool, at: u32) -> Result<bool> {
        self.checked_lines(si, columns, at, at)?;
        Ok(!self.lines(si, columns).at(at).collapsed)
    }

    /// `Range.ShowDetail = show` for the line `at`: the lines its group sums up hidden, or shown
    /// again. An error when the line is in no group and sums none up, and when the details are
    /// already so.
    pub fn set_show_detail(&mut self, si: usize, columns: bool, at: u32, show: bool) -> Result<()> {
        self.checked_lines(si, columns, at, at)?;
        let was = self.lines(si, columns);
        let Some((summary, lo, hi)) = was.group(at) else {
            return Err(ras_i18n::tr!(
                "グループの集計行（集計列）か、グループの中の行（列）を指定してください",
                "Give the summary row (column) of a group, or a row (column) inside one"
            )
            .into());
        };
        if was.at(summary).collapsed != show {
            return Err(if show {
                ras_i18n::tr!(
                    "詳細はすでに表示されています",
                    "The detail is already shown"
                )
            } else {
                ras_i18n::tr!("詳細はすでに非表示です", "The detail is already hidden")
            }
            .into());
        }
        let mut now = was.clone();
        if show {
            let mut shown = Vec::new();
            was.opened(lo, hi, was.level(summary) + 1, &mut shown);
            for i in shown {
                if let Some(line) = now.of.get_mut(&i) {
                    line.hidden = false;
                }
            }
        } else {
            for i in lo..=hi {
                now.of.entry(i).or_default().hidden = true;
            }
        }
        now.of.entry(summary).or_default().collapsed = !show;
        self.store_lines(si, columns, &was, &now);
        Ok(())
    }

    /// `Outline.ShowLevels(rows, columns)`: the lines down to a level (1 to 8) shown, the deeper
    /// ones hidden; 0 leaves a direction as it is.
    pub fn show_levels(&mut self, si: usize, rows: u8, cols: u8) -> Result<()> {
        self.check_sheet(si)?;
        if rows > DEEPEST + 1 || cols > DEEPEST + 1 {
            return Err(ras_i18n::tr!(
                "アウトラインのレベルは 1 から 8 です",
                "An outline level is 1 to 8"
            )
            .into());
        }
        for (columns, n) in [(false, rows), (true, cols)] {
            if n == 0 {
                continue;
            }
            let was = self.lines(si, columns);
            let mut now = was.clone();
            for line in now.of.values_mut() {
                if line.level > 0 {
                    line.hidden = line.level >= n;
                }
                // (The summaries hidden with their groups keep their marks.)
                if line.level + 1 < n {
                    line.collapsed = false;
                }
            }
            // The summaries of the level shown last are the ones collapsed.
            let grouped: Vec<u32> = was
                .of
                .iter()
                .filter(|(_, l)| l.level >= n)
                .map(|(i, _)| *i)
                .collect();
            for i in grouped {
                let summary = if was.after {
                    (i + 1 < was.end).then_some(i + 1)
                } else {
                    i.checked_sub(1)
                };
                if let Some(s) = summary.filter(|s| was.level(*s) + 1 == n) {
                    now.of.entry(s).or_default().collapsed = true;
                }
            }
            self.store_lines(si, columns, &was, &now);
        }
        Ok(())
    }

    /// `Range.ClearOutline`: the rows and the columns of `range` (None, or a single cell: of
    /// the sheet) in no group any more; those that were are shown.
    pub fn clear_outline(&mut self, si: usize, range: Option<RangeRef>) -> Result<()> {
        self.check_sheet(si)?;
        let range = range.filter(|r| !r.is_single());
        for columns in [false, true] {
            let (lo, hi) = match range {
                Some(r) if columns => (r.start.col, r.end.col),
                Some(r) => (r.start.row, r.end.row),
                None => (0, if columns { MAX_COLS - 1 } else { MAX_ROWS - 1 }),
            };
            let was = self.lines(si, columns);
            let mut now = was.clone();
            for (_, line) in now.of.range_mut(lo..=hi) {
                if line.level > 0 {
                    line.level = 0;
                    line.hidden = false;
                }
                line.collapsed = false;
            }
            self.store_lines(si, columns, &was, &now);
        }
        Ok(())
    }

    /// After `Rows.Hidden` / `Columns.Hidden` of the lines `lo..=hi`: the summaries of the
    /// groups there are marked collapsed when all their lines are hidden, as Excel shows them.
    pub(super) fn outline_hidden(&mut self, si: usize, columns: bool, lo: u32, hi: u32) {
        let was = self.lines(si, columns);
        if !was.of.values().any(|l| l.level > 0 || l.collapsed) {
            return;
        }
        // The lines grouped around those hidden: their summaries are among them, or next to them.
        let mut from = lo;
        while from > 0 && was.level(from - 1) > 0 {
            from -= 1;
        }
        let mut to = hi.min(was.end - 1);
        while to + 1 < was.end && was.level(to + 1) > 0 {
            to += 1;
        }
        let mut now = was.clone();
        for s in from.saturating_sub(1)..=(to + 1).min(was.end - 1) {
            let Some((a, b)) = now.details(s) else {
                continue;
            };
            if b < lo || a > hi {
                continue;
            }
            let collapsed = now.all_hidden(a, b);
            if now.at(s).collapsed != collapsed {
                now.of.entry(s).or_default().collapsed = collapsed;
            }
        }
        self.store_lines(si, columns, &was, &now);
    }

    /// The outline of the sheet for the grid: `{ rows: [[row, level, collapsed (0 / 1)]],
    /// cols: [...], below, right }` (the lines in a group, and the summaries collapsed); None
    /// for a sheet without groups.
    pub(crate) fn outline_view(&self, si: usize) -> Option<Json> {
        let list = |columns: bool| -> Vec<Json> {
            self.lines(si, columns)
                .of
                .iter()
                .filter(|(_, l)| l.level > 0 || l.collapsed)
                .take(MOST as usize)
                .map(|(i, l)| json!([i, l.level, u8::from(l.collapsed)]))
                .collect()
        };
        let (rows, cols) = (list(false), list(true));
        if rows.is_empty() && cols.is_empty() {
            return None;
        }
        let (below, right) = self.outline_summary(si);
        Some(json!({ "rows": rows, "cols": cols, "below": below, "right": right }))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Rows 2:4 and 6:8 in groups under rows 5 and 9, all of them in a group under row 10
    /// (numbered as Excel numbers them), as Excel 2021 lays out subtotals.
    fn subtotals() -> Book {
        let mut b = Book::new_book();
        b.group_lines(0, false, 1, 8, true).unwrap();
        b.group_lines(0, false, 1, 3, true).unwrap();
        b.group_lines(0, false, 5, 7, true).unwrap();
        b
    }

    /// `2:3h 5:2+`: the rows 1 to 11 as the probe of Excel printed them (level, hidden, the
    /// details hidden).
    fn rows(b: &Book) -> String {
        (0..11)
            .map(|i| {
                format!(
                    "{}:{}{}{}",
                    i + 1,
                    b.outline_level(0, false, i, i).unwrap().unwrap(),
                    if b.hidden(0, false, i, i) == Some(true) {
                        "h"
                    } else {
                        ""
                    },
                    if b.show_detail(0, false, i).unwrap() {
                        ""
                    } else {
                        "+"
                    }
                )
            })
            .collect::<Vec<_>>()
            .join(" ")
    }

    const OPEN: &str = "1:1 2:3 3:3 4:3 5:2 6:3 7:3 8:3 9:2 10:1 11:1";

    #[test]
    fn details_hide_and_show_as_in_excel() {
        // (What Excel 2021 gave for the same steps.)
        for at in [1, 2, 3, 4] {
            let mut b = subtotals();
            b.set_show_detail(0, false, at, false).unwrap();
            assert_eq!(
                rows(&b),
                "1:1 2:3h 3:3h 4:3h 5:2+ 6:3 7:3 8:3 9:2 10:1 11:1"
            );
            b.set_show_detail(0, false, at, true).unwrap();
            assert_eq!(rows(&b), OPEN);
        }
        let mut b = subtotals();
        b.set_show_detail(0, false, 9, false).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2h 6:3h 7:3h 8:3h 9:2h 10:1+ 11:1"
        );
        // Already hidden, and a row in no group.
        assert!(b.set_show_detail(0, false, 9, false).is_err());
        assert!(b.set_show_detail(0, false, 10, false).is_err());
        assert!(b.set_show_detail(0, false, 10, true).is_err());
        b.set_show_detail(0, false, 9, true).unwrap();
        assert_eq!(rows(&b), OPEN);
        // A group collapsed inside one collapsed stays so when the outer one is shown again.
        b.set_show_detail(0, false, 4, false).unwrap();
        b.set_show_detail(0, false, 9, false).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2h+ 6:3h 7:3h 8:3h 9:2h 10:1+ 11:1"
        );
        b.set_show_detail(0, false, 9, true).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2+ 6:3 7:3 8:3 9:2 10:1 11:1"
        );
    }

    #[test]
    fn levels_show_and_hide_as_in_excel() {
        let mut b = subtotals();
        b.show_levels(0, 1, 0).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2h 6:3h 7:3h 8:3h 9:2h 10:1+ 11:1"
        );
        b.set_show_detail(0, false, 9, true).unwrap();
        assert_eq!(rows(&b), OPEN);
        b.show_levels(0, 2, 0).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2+ 6:3h 7:3h 8:3h 9:2+ 10:1 11:1"
        );
        b.set_show_detail(0, false, 4, true).unwrap();
        b.set_show_detail(0, false, 9, false).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2h 6:3h 7:3h 8:3h 9:2h+ 10:1+ 11:1"
        );
        b.set_show_detail(0, false, 9, true).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3 3:3 4:3 5:2 6:3h 7:3h 8:3h 9:2+ 10:1 11:1"
        );
        // The summaries hidden with their groups keep their marks; those shown lose them.
        b.show_levels(0, 1, 0).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2h 6:3h 7:3h 8:3h 9:2h+ 10:1+ 11:1"
        );
        b.show_levels(0, 2, 0).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2+ 6:3h 7:3h 8:3h 9:2+ 10:1 11:1"
        );
        b.show_levels(0, 3, 0).unwrap();
        assert_eq!(rows(&b), OPEN);
        b.show_levels(0, 2, 0).unwrap();
        b.set_show_detail(0, false, 4, true).unwrap();
        // A row in no group hidden by hand stays hidden; one in a group is shown.
        b.set_hidden(0, false, 10, 10, true).unwrap();
        b.set_hidden(0, false, 2, 2, true).unwrap();
        b.show_levels(0, 8, 0).unwrap();
        assert_eq!(rows(&b), "1:1 2:3 3:3 4:3 5:2 6:3 7:3 8:3 9:2 10:1 11:1h");
        assert!(b.show_levels(0, 9, 0).is_err());
    }

    #[test]
    fn rows_hidden_by_hand_collapse_their_group() {
        let mut b = subtotals();
        b.set_hidden(0, false, 1, 3, true).unwrap();
        assert_eq!(
            rows(&b),
            "1:1 2:3h 3:3h 4:3h 5:2+ 6:3 7:3 8:3 9:2 10:1 11:1"
        );
        b.set_show_detail(0, false, 4, true).unwrap();
        assert_eq!(rows(&b), OPEN);
    }

    #[test]
    fn groups_go_no_deeper_than_eight_levels() {
        let mut b = Book::new_book();
        b.set_outline_level(0, false, 11, 11, 8).unwrap();
        b.group_lines(0, false, 10, 11, true).unwrap();
        assert_eq!(b.outline_level(0, false, 10, 10).unwrap(), Some(2));
        assert_eq!(b.outline_level(0, false, 11, 11).unwrap(), Some(8));
        assert_eq!(b.outline_level(0, false, 10, 11).unwrap(), None);
        assert!(b.group_lines(0, false, 11, 11, true).is_err());
        assert!(b.group_lines(0, false, 20, 20, false).is_err());
        assert!(b.set_outline_level(0, false, 0, 0, 9).is_err());
        assert!(b.set_outline_level(0, false, 0, 0, 0).is_err());
    }

    #[test]
    fn summaries_above_and_cleared() {
        // 1 the total, 2 and 6 the subtotals above their rows.
        let mut b = Book::new_book();
        b.set_outline_summary(0, Some(false), None).unwrap();
        b.group_lines(0, false, 1, 8, true).unwrap();
        b.group_lines(0, false, 2, 4, true).unwrap();
        b.group_lines(0, false, 6, 8, true).unwrap();
        for at in [1, 2, 4] {
            b.set_show_detail(0, false, at, false).unwrap();
            assert_eq!(
                rows(&b),
                "1:1 2:2+ 3:3h 4:3h 5:3h 6:2 7:3 8:3 9:3 10:1 11:1"
            );
            b.set_show_detail(0, false, at, true).unwrap();
        }
        b.set_show_detail(0, false, 0, false).unwrap();
        assert_eq!(
            rows(&b),
            "1:1+ 2:2h 3:3h 4:3h 5:3h 6:2h 7:3h 8:3h 9:3h 10:1 11:1"
        );
        assert!(b.set_show_detail(0, false, 9, false).is_err());
        // Cleared: the rows of the groups are shown, the columns of the range cleared too.
        b.group_lines(0, true, 1, 2, true).unwrap();
        b.clear_outline(0, RangeRef::parse("A3:A6")).unwrap();
        assert_eq!(
            rows(&b),
            "1:1+ 2:2h 3:1 4:1 5:1 6:1 7:3h 8:3h 9:3h 10:1 11:1"
        );
        assert_eq!(b.outline_level(0, true, 1, 2).unwrap(), Some(2));
        b.clear_outline(0, RangeRef::parse("A1")).unwrap();
        assert_eq!(rows(&b), "1:1 2:1 3:1 4:1 5:1 6:1 7:1 8:1 9:1 10:1 11:1");
        assert_eq!(b.outline_level(0, true, 1, 2).unwrap(), Some(1));
    }

    #[test]
    fn the_outline_is_saved_with_the_workbook() {
        let mut b = subtotals();
        b.group_lines(0, true, 1, 2, true).unwrap();
        b.set_show_detail(0, false, 4, false).unwrap();
        b.set_outline_summary(0, None, Some(false)).unwrap();
        let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        assert_eq!(
            rows(&again),
            "1:1 2:3h 3:3h 4:3h 5:2+ 6:3 7:3 8:3 9:2 10:1 11:1"
        );
        assert_eq!(again.outline_level(0, true, 1, 2).unwrap(), Some(2));
        assert_eq!(again.outline_summary(0), (true, false));
        // (Left of the columns now: column A sums B:C up.)
        again.set_show_detail(0, true, 0, false).unwrap();
        assert_eq!(again.hidden(0, true, 1, 2), Some(true));
        let v = again.outline_view(0).unwrap();
        assert_eq!(v["cols"], json!([[0, 0, 1], [1, 1, 0], [2, 1, 0]]));
        assert_eq!(v["rows"][3], json!([4, 1, 1]));
        assert_eq!(
            (v["below"].clone(), v["right"].clone()),
            (json!(true), json!(false))
        );
    }
}
