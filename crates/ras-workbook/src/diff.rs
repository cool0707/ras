//! `ras book diff`: what differs between two workbooks, cell by cell (value, formula, number
//! format, and with [`Options::styles`] font, fill and borders) and in structure (sheets added, removed and renamed; rows and columns inserted and
//! deleted, as far as they can be told from the cells). `ras run` shows what a run changed in
//! the same form.

use std::collections::{BTreeMap, HashMap};

use serde_json::{Value as Json, json};

use crate::book::{Book, CellInfo, StyleProps};
use crate::dump::{literal, style_json, type_name};
use crate::extras::{self, Item, Kind};
use crate::{CellRef, RangeRef};

/// One side of a changed cell.
#[derive(Clone, Debug, PartialEq)]
pub struct Side {
    /// The value as `ras book dump` writes it.
    pub value: String,
    pub kind: &'static str,
    pub formula: Option<String>,
    pub number_format: String,
    /// What the cell's format (font, fill, borders) has that the default does not; empty
    /// unless the formats were compared ([`Options::styles`]).
    pub style: StyleProps,
    r1c1: Option<String>,
}

impl Side {
    /// The cell as text: its value, with its formula before it.
    pub fn shown(&self) -> String {
        match &self.formula {
            Some(f) => ras_i18n::trf!("{f}（{}）", "{f} ({})", self.value),
            None => self.value.clone(),
        }
    }

    fn json(&self) -> Json {
        let mut o =
            json!({ "value": self.value, "type": self.kind, "numberFormat": self.number_format });
        if let Some(f) = &self.formula {
            o["formula"] = json!(f);
        }
        if !self.style.is_empty() {
            o["style"] = style_json(&self.style);
        }
        o
    }
}

/// What is compared besides values, formulas and number formats.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Options {
    /// The formats of the cells (font, fill, borders). Cells with a format and no value are
    /// compared too.
    pub styles: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub struct CellChange {
    pub sheet: String,
    /// The cell in the second workbook.
    pub at: CellRef,
    pub before: Option<Side>,
    pub after: Option<Side>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Structure {
    SheetAdded(String),
    SheetRemoved(String),
    SheetRenamed {
        from: String,
        to: String,
    },
    /// Rows or columns inserted (`count` of them before the 0-based `at`) or deleted.
    Lines {
        sheet: String,
        columns: bool,
        inserted: bool,
        at: u32,
        count: u32,
    },
}

#[derive(Clone, Debug, PartialEq)]
pub struct NameChange {
    pub name: String,
    pub before: Option<String>,
    pub after: Option<String>,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Diff {
    pub structure: Vec<Structure>,
    pub cells: Vec<CellChange>,
    pub names: Vec<NameChange>,
    /// Hyperlinks, objects, windows, protection and external links added, removed or changed
    /// (only when the files were compared: [`diff_files`]).
    pub others: Vec<OtherChange>,
}

/// An [`extras::Item`] added (`before` None), removed (`after` None) or changed.
#[derive(Clone, Debug, PartialEq)]
pub struct OtherChange {
    /// The sheet (in the second workbook); None for the workbook's (external links).
    pub sheet: Option<String>,
    pub kind: Kind,
    pub key: String,
    pub before: Option<String>,
    pub after: Option<String>,
}

impl Diff {
    pub fn is_empty(&self) -> bool {
        self.structure.is_empty()
            && self.cells.is_empty()
            && self.names.is_empty()
            && self.others.is_empty()
    }

    pub fn total(&self) -> usize {
        self.structure.len() + self.cells.len() + self.names.len() + self.others.len()
    }
}

type Cells = BTreeMap<(u32, u32), Side>;

fn read_sheet(book: &mut Book, si: usize, opts: &Options) -> Result<Cells, String> {
    let all = RangeRef::new(
        CellRef::new(0, 0),
        CellRef::new(crate::book::MAX_ROWS - 1, crate::book::MAX_COLS - 1),
    );
    let cells: Vec<CellInfo> = book.cells(si, all)?;
    let mut out = Cells::new();
    for c in cells {
        let value = literal(book, &c);
        out.insert(
            (c.at.row, c.at.col),
            Side {
                value,
                kind: type_name(&c.value),
                formula: c.formula,
                number_format: c.number_format,
                style: StyleProps::new(),
                r1c1: c.r1c1,
            },
        );
    }
    if opts.styles {
        for (at, style) in book.cell_styles(si, all)? {
            match out.get_mut(&(at.row, at.col)) {
                Some(side) => side.style = style,
                None => {
                    let number_format = book.number_format_code(si, at);
                    out.insert(
                        (at.row, at.col),
                        Side {
                            value: String::new(),
                            kind: "empty",
                            formula: None,
                            number_format,
                            style,
                            r1c1: None,
                        },
                    );
                }
            }
        }
    }
    Ok(out)
}

/// Whether two cells are the same. `moved`: the cells were shifted by inserted or deleted
/// lines, where a formula is the same when its R1C1 form is (its A1 text follows the shift).
fn same(a: &Side, b: &Side, moved: bool) -> bool {
    if a.number_format != b.number_format
        || a.formula.is_some() != b.formula.is_some()
        || a.style != b.style
    {
        return false;
    }
    match (&a.formula, moved) {
        (Some(_), true) => a.r1c1 == b.r1c1 || a.formula == b.formula,
        (Some(_), false) => a.formula == b.formula && a.value == b.value,
        (None, _) => a.value == b.value && a.kind == b.kind,
    }
}

/// What a line (row or column) holds, formulas left out: they change when lines move.
fn signatures(cells: &Cells, columns: bool) -> Vec<u64> {
    use std::hash::{Hash, Hasher};
    let mut lines: BTreeMap<u32, std::collections::hash_map::DefaultHasher> = BTreeMap::new();
    let mut last = 0;
    for ((row, col), c) in cells {
        let (line, pos) = if columns { (*col, *row) } else { (*row, *col) };
        let h = lines.entry(line).or_default();
        pos.hash(h);
        match &c.formula {
            Some(_) => "=".hash(h),
            None => c.value.hash(h),
        }
        last = last.max(line);
    }
    if cells.is_empty() {
        return Vec::new();
    }
    (0..=last)
        .map(|i| lines.get(&i).map(|h| h.finish()).unwrap_or(0))
        .collect()
}

/// The blocks of lines inserted and deleted between `a` and `b`, in the order Excel would make
/// them from the top (`at` in the lines as they are after the blocks above it), and where each
/// line of `a` goes in `b` (`None`: deleted). Lines that differ in place are changed, not moved.
/// `None` when there is no block, or the sheets are too big to align.
#[allow(clippy::type_complexity)]
fn blocks(a: &[u64], b: &[u64]) -> Option<(Vec<(bool, u32, u32)>, Vec<Option<u32>>)> {
    let prefix = a.iter().zip(b).take_while(|(x, y)| x == y).count();
    let suffix = a[prefix..]
        .iter()
        .rev()
        .zip(b[prefix..].iter().rev())
        .take_while(|(x, y)| x == y)
        .count();
    let (ma, mb) = (&a[prefix..a.len() - suffix], &b[prefix..b.len() - suffix]);
    if ma.len() * mb.len() > 4_000_000 {
        return None;
    }
    // The longest common subsequence of the lines between, as matched pairs.
    let (n, m) = (ma.len(), mb.len());
    let mut t = vec![0u32; (n + 1) * (m + 1)];
    for i in (0..n).rev() {
        for j in (0..m).rev() {
            t[i * (m + 1) + j] = if ma[i] == mb[j] && ma[i] != 0 {
                t[(i + 1) * (m + 1) + j + 1] + 1
            } else {
                t[(i + 1) * (m + 1) + j].max(t[i * (m + 1) + j + 1])
            };
        }
    }
    let mut pairs = Vec::new();
    let (mut i, mut j) = (0, 0);
    while i < n && j < m {
        if ma[i] == mb[j] && ma[i] != 0 && t[i * (m + 1) + j] == t[(i + 1) * (m + 1) + j + 1] + 1 {
            pairs.push((i, j));
            i += 1;
            j += 1;
        } else if t[(i + 1) * (m + 1) + j] >= t[i * (m + 1) + j + 1] {
            i += 1;
        } else {
            j += 1;
        }
    }
    pairs.push((n, m));
    let mut map: Vec<Option<u32>> = (0..a.len()).map(|_| None).collect();
    for (k, slot) in map.iter_mut().enumerate().take(prefix) {
        *slot = Some(k as u32);
    }
    let mut out = Vec::new();
    let (mut pi, mut pj) = (0usize, 0usize);
    for (qi, qj) in pairs {
        // The hunk between the matches: lines changed in place, then the rest inserted or deleted.
        let (dels, ins) = (qi - pi, qj - pj);
        let same = dels.min(ins);
        for k in 0..same {
            map[prefix + pi + k] = Some((prefix + pj + k) as u32);
        }
        // Lines added or removed after the last line that holds anything are new or cleared
        // cells, not lines inserted or deleted: something has to follow the block.
        let follows = qi < n || suffix > 0;
        if ins > dels && follows {
            out.push((true, (prefix + pj + same) as u32, (ins - dels) as u32));
        } else if dels > ins && follows {
            out.push((false, (prefix + pj + same) as u32, (dels - ins) as u32));
        } else if dels > ins {
            // Cleared cells at the end: they stay where they were.
            for k in same..dels {
                map[prefix + pi + k] = Some((prefix + pj + k) as u32);
            }
        }
        if qi < n {
            map[prefix + qi] = Some((prefix + qj) as u32);
        }
        pi = qi + 1;
        pj = qj + 1;
    }
    for k in 0..suffix {
        map[a.len() - suffix + k] = Some((b.len() - suffix + k) as u32);
    }
    if out.is_empty() {
        return None;
    }
    // The lines that hold the same on both sides have to be most of the shorter side.
    let kept = map.iter().filter(|x| x.is_some()).count();
    if kept * 2 < a.len().min(b.len()) {
        return None;
    }
    Some((out, map))
}

/// `cells` with their lines moved as `map` says (a line it maps to `None` is dropped).
fn remap(cells: &Cells, columns: bool, map: &[Option<u32>]) -> Cells {
    let mut out = Cells::new();
    for ((row, col), c) in cells {
        let line = if columns { *col } else { *row };
        let Some(Some(to)) = map.get(line as usize) else {
            continue;
        };
        out.insert(if columns { (*row, *to) } else { (*to, *col) }, c.clone());
    }
    out
}

fn count_changes(a: &Cells, b: &Cells, moved: bool) -> usize {
    let mut n = 0;
    for (k, x) in a {
        match b.get(k) {
            Some(y) if same(x, y, moved) => {}
            _ => n += 1,
        }
    }
    n + b.keys().filter(|k| !a.contains_key(k)).count()
}

fn sheet_diff(name: &str, a: &Cells, b: &Cells, out: &mut Diff) {
    let (mut a, mut moved) = (a.clone(), false);
    for columns in [false, true] {
        let direct = count_changes(&a, b, moved);
        if direct == 0 {
            break;
        }
        let Some((found, map)) = blocks(&signatures(&a, columns), &signatures(b, columns)) else {
            continue;
        };
        // The cells of the first workbook, moved to where they are in the second one.
        let candidate = remap(&a, columns, &map);
        let removed = a.len() - candidate.len();
        let added_in_blocks = b
            .keys()
            .filter(|(r, c)| {
                let line = if columns { *c } else { *r };
                found
                    .iter()
                    .any(|(ins, at, count)| *ins && (*at..at + count).contains(&line))
            })
            .count();
        let aligned = count_changes(&candidate, b, true).saturating_sub(added_in_blocks);
        if aligned * 2 < direct.saturating_sub(removed).max(1) {
            for (inserted, at, count) in found {
                out.structure.push(Structure::Lines {
                    sheet: name.to_string(),
                    columns,
                    inserted,
                    at,
                    count,
                });
            }
            // The cells of inserted lines are told as new cells.
            a = candidate;
            moved = true;
        }
    }
    let mut keys: Vec<(u32, u32)> = a.keys().chain(b.keys()).copied().collect();
    keys.sort();
    keys.dedup();
    for k in keys {
        let (x, y) = (a.get(&k), b.get(&k));
        if let (Some(x), Some(y)) = (x, y) {
            if same(x, y, moved) {
                continue;
            }
        }
        out.cells.push(CellChange {
            sheet: name.to_string(),
            at: CellRef::new(k.0, k.1),
            before: x.cloned(),
            after: y.cloned(),
        });
    }
}

/// Compares two workbooks: their values, formulas and number formats.
pub fn diff(a: &mut Book, b: &mut Book) -> Result<Diff, String> {
    diff_with(a, b, &Options::default())
}

/// Compares two workbooks, with what `opts` adds.
pub fn diff_with(a: &mut Book, b: &mut Book, opts: &Options) -> Result<Diff, String> {
    let mut out = Diff::default();
    let names = |book: &Book| {
        (0..book.sheet_count())
            .map(|i| book.sheet_name(i).unwrap_or_default().to_string())
            .collect::<Vec<_>>()
    };
    let (an, bn) = (names(a), names(b));
    let mut cells_a: HashMap<String, Cells> = HashMap::new();
    for (i, n) in an.iter().enumerate() {
        cells_a.insert(n.clone(), read_sheet(a, i, opts)?);
    }
    let mut cells_b: HashMap<String, Cells> = HashMap::new();
    for (i, n) in bn.iter().enumerate() {
        cells_b.insert(n.clone(), read_sheet(b, i, opts)?);
    }
    let mut removed: Vec<&String> = an.iter().filter(|n| !bn.contains(n)).collect();
    let mut added: Vec<&String> = bn.iter().filter(|n| !an.contains(n)).collect();
    // A sheet that is gone and a new one with the same cells (or, when there is one of each,
    // at the same place) are one sheet with a new name.
    let mut pairs: Vec<(String, String)> = an
        .iter()
        .filter(|n| bn.contains(n))
        .map(|n| (n.clone(), n.clone()))
        .collect();
    let mut renamed = Vec::new();
    for r in removed.clone() {
        let hit = added
            .iter()
            .position(|x| count_changes(&cells_a[r], &cells_b[*x], false) == 0)
            .or_else(|| {
                (removed.len() == 1
                    && added.len() == 1
                    && an.iter().position(|n| n == r) == bn.iter().position(|n| n == added[0]))
                .then_some(0)
            });
        if let Some(i) = hit {
            let to = added.remove(i);
            removed.retain(|x| *x != r);
            renamed.push((r.clone(), to.clone()));
        }
    }
    for n in &removed {
        out.structure.push(Structure::SheetRemoved((*n).clone()));
    }
    for n in &added {
        out.structure.push(Structure::SheetAdded((*n).clone()));
    }
    for (from, to) in &renamed {
        out.structure.push(Structure::SheetRenamed {
            from: from.clone(),
            to: to.clone(),
        });
        pairs.push((from.clone(), to.clone()));
    }
    // In the order of the sheets of the second workbook.
    pairs.sort_by_key(|(_, to)| bn.iter().position(|n| n == to));
    for (from, to) in &pairs {
        sheet_diff(to, &cells_a[from], &cells_b[to], &mut out);
    }
    for n in &added {
        sheet_diff(n, &Cells::new(), &cells_b[*n], &mut out);
    }
    let scoped = |book: &Book| {
        book.names()
            .into_iter()
            .map(|(name, scope, f)| {
                (
                    scope
                        .and_then(|i| book.sheet_name(i))
                        .map(|s| format!("{s}!{name}"))
                        .unwrap_or(name),
                    format!("={f}"),
                )
            })
            .collect::<BTreeMap<String, String>>()
    };
    let (na, nb) = (scoped(a), scoped(b));
    let mut keys: Vec<&String> = na.keys().chain(nb.keys()).collect();
    keys.sort();
    keys.dedup();
    for k in keys {
        if na.get(k) != nb.get(k) {
            out.names.push(NameChange {
                name: k.clone(),
                before: na.get(k).cloned(),
                after: nb.get(k).cloned(),
            });
        }
    }
    Ok(out)
}

/// A workbook and its file (its bytes and its folder), for [`diff_files`].
pub struct Opened<'a> {
    pub book: &'a mut Book,
    pub bytes: &'a [u8],
    pub dir: &'a str,
}

/// [`diff_with`], and the hyperlinks, objects, windows, protection and external links of the
/// files compared ([`Diff::others`]).
pub fn diff_files(a: Opened, b: Opened, opts: &Options) -> Result<Diff, String> {
    let mut out = diff_with(a.book, b.book, opts)?;
    let index = |book: &Book, name: &str| {
        (0..book.sheet_count()).find(|i| book.sheet_name(*i) == Some(name))
    };
    // The sheets of the second workbook and what they were in the first (none for a new one).
    let mut pairs: Vec<(Option<usize>, usize)> = Vec::new();
    for j in 0..b.book.sheet_count() {
        let name = b.book.sheet_name(j).unwrap_or_default().to_string();
        let from = out
            .structure
            .iter()
            .find_map(|s| match s {
                Structure::SheetRenamed { from, to } if *to == name => Some(from.clone()),
                _ => None,
            })
            .unwrap_or(name);
        pairs.push((index(a.book, &from), j));
    }
    for (i, j) in pairs {
        let before = i
            .map(|i| extras::sheet_items(a.book, a.bytes, i))
            .unwrap_or_default();
        let after = extras::sheet_items(b.book, b.bytes, j);
        let sheet = b.book.sheet_name(j).map(str::to_string);
        others(sheet, &before, &after, &mut out.others);
    }
    others(
        None,
        &extras::book_items(a.book, a.bytes, a.dir),
        &extras::book_items(b.book, b.bytes, b.dir),
        &mut out.others,
    );
    Ok(out)
}

/// The items of `after` that are not in `before`, those gone, and those whose text changed.
fn others(sheet: Option<String>, before: &[Item], after: &[Item], out: &mut Vec<OtherChange>) {
    let find = |list: &[Item], i: &Item| {
        list.iter()
            .find(|x| x.kind == i.kind && x.key == i.key)
            .map(|x| x.text.clone())
    };
    for i in before {
        if find(after, i).is_none() {
            out.push(OtherChange {
                sheet: sheet.clone(),
                kind: i.kind,
                key: i.key.clone(),
                before: Some(i.text.clone()),
                after: None,
            });
        }
    }
    for i in after {
        let was = find(before, i);
        if was.as_deref() != Some(i.text.as_str()) {
            out.push(OtherChange {
                sheet: sheet.clone(),
                kind: i.kind,
                key: i.key.clone(),
                before: was,
                after: Some(i.text.clone()),
            });
        }
    }
}

fn col_name(col: u32) -> String {
    CellRef::new(0, col).a1().trim_end_matches('1').to_string()
}

fn lines_text(columns: bool, inserted: bool, at: u32, count: u32) -> String {
    let span = match (columns, count) {
        (false, 1) => ras_i18n::trf!("行 {}", "Row {}", at + 1),
        (false, _) => ras_i18n::trf!("行 {}〜{}", "Rows {}–{}", at + 1, at + count),
        (true, 1) => ras_i18n::trf!("列 {}", "Column {}", col_name(at)),
        (true, _) => ras_i18n::trf!(
            "列 {}〜{}",
            "Columns {}–{}",
            col_name(at),
            col_name(at + count - 1)
        ),
    };
    ras_i18n::trf!(
        "{span} を{}（推定）",
        "{span} {} (inferred)",
        if inserted {
            ras_i18n::tr!("挿入", "inserted")
        } else {
            ras_i18n::tr!("削除", "deleted")
        }
    )
}

/// The changes of structure, a line each.
pub fn structure_lines(d: &Diff) -> Vec<String> {
    d.structure
        .iter()
        .map(|s| match s {
            Structure::SheetAdded(n) => {
                ras_i18n::trf!("+ シート「{n}」を追加", "+ Sheet \"{n}\" added")
            }
            Structure::SheetRemoved(n) => {
                ras_i18n::trf!("- シート「{n}」を削除", "- Sheet \"{n}\" deleted")
            }
            Structure::SheetRenamed { from, to } => {
                ras_i18n::trf!(
                    "~ シート「{from}」の名前を「{to}」に変更",
                    "~ Sheet \"{from}\" renamed to \"{to}\""
                )
            }
            Structure::Lines {
                sheet,
                columns,
                inserted,
                at,
                count,
            } => format!(
                "~ {sheet}: {}",
                lines_text(*columns, *inserted, *at, *count)
            ),
        })
        .collect()
}

/// How the format (font, fill, borders) of a cell changed: `bold なし → あり, fill #FFFF00 →
/// #FF0000`; of a new cell, its format (`bold, fill #FFFF00`). None when it is the same.
fn style_change(before: Option<&Side>, after: Option<&Side>) -> Option<String> {
    let empty = StyleProps::new();
    let (x, y) = (
        before.map_or(&empty, |s| &s.style),
        after.map_or(&empty, |s| &s.style),
    );
    if x == y {
        return None;
    }
    if before.is_none() {
        return Some(crate::dump::style_text(y));
    }
    let get = |p: &StyleProps, k: &str| p.iter().find(|(q, _)| *q == k).map(|(_, v)| v.clone());
    let shown = |v: Option<String>| match v.as_deref() {
        None => ras_i18n::tr!("なし", "none").to_string(),
        Some("true") => ras_i18n::tr!("あり", "yes").to_string(),
        Some(v) => v.to_string(),
    };
    let parts: Vec<String> = crate::book::STYLE_PROPS
        .iter()
        .filter_map(|k| {
            let (a, b) = (get(x, k), get(y, k));
            (a != b).then(|| format!("{k} {} → {}", shown(a), shown(b)))
        })
        .collect();
    Some(parts.join(", "))
}

/// The changes as text; `max_cells`: the changed cells written at most.
pub fn text(d: &Diff, max_cells: usize) -> String {
    if d.is_empty() {
        return ras_i18n::tr!("差分はありません\n", "No differences\n").into();
    }
    let mut out: String = structure_lines(d).into_iter().map(|l| l + "\n").collect();
    let mut sheet = "";
    for c in d.cells.iter().take(max_cells) {
        if c.sheet != sheet {
            sheet = &c.sheet;
            out.push_str(&format!("{sheet}:\n"));
        }
        let side = |s: &Option<Side>| {
            s.as_ref()
                .filter(|s| s.formula.is_some() || !s.value.is_empty())
                .map(Side::shown)
                .unwrap_or_else(|| ras_i18n::tr!("（空）", "(empty)").into())
        };
        let (before, after) = (side(&c.before), side(&c.after));
        // Only the format changed: the value once.
        let style = style_change(c.before.as_ref(), c.after.as_ref());
        let number_format_changed = matches!((&c.before, &c.after), (Some(x), Some(y)) if x.number_format != y.number_format);
        let only_style = style.is_some() && !number_format_changed && before == after;
        let mut line = if only_style {
            format!("  {}\t{before}", c.at.a1())
        } else {
            format!("  {}\t{before} → {after}", c.at.a1())
        };
        if let (Some(x), Some(y)) = (&c.before, &c.after) {
            if x.number_format != y.number_format {
                line.push_str(&ras_i18n::trf!(
                    "\t表示形式 {} → {}",
                    "\tnumber format {} → {}",
                    x.number_format,
                    y.number_format
                ));
            }
        } else if let Some(y) = c.after.as_ref().filter(|y| y.number_format != "General") {
            line.push_str(&ras_i18n::trf!(
                "\t表示形式 {}",
                "\tnumber format {}",
                y.number_format
            ));
        }
        if let Some(s) = style {
            line.push_str(&ras_i18n::trf!("\t書式 {s}", "\tformat {s}"));
        }
        out.push_str(&line);
        out.push('\n');
    }
    if d.cells.len() > max_cells {
        out.push_str(&ras_i18n::trf!(
            "  …ほか {} 個のセル\n",
            "  … {} more cells\n",
            d.cells.len() - max_cells
        ));
    }
    for n in &d.names {
        out.push_str(&match (&n.before, &n.after) {
            (None, Some(a)) => ras_i18n::trf!("+ 名前 {} {a}\n", "+ Name {} {a}\n", n.name),
            (Some(b), None) => ras_i18n::trf!("- 名前 {} {b}\n", "- Name {} {b}\n", n.name),
            (b, a) => ras_i18n::trf!(
                "~ 名前 {} {} → {}\n",
                "~ Name {} {} → {}\n",
                n.name,
                b.clone().unwrap_or_default(),
                a.clone().unwrap_or_default()
            ),
        });
    }
    for o in &d.others {
        let at = o
            .sheet
            .as_ref()
            .map(|s| format!("{s}: "))
            .unwrap_or_default();
        let label = o.kind.label();
        out.push_str(&match (&o.before, &o.after) {
            (None, Some(a)) => format!("+ {at}{label} {a}\n"),
            (Some(b), None) => format!("- {at}{label} {b}\n"),
            (b, a) => format!(
                "~ {at}{label} {} → {}\n",
                b.clone().unwrap_or_default(),
                a.clone().unwrap_or_default()
            ),
        });
    }
    if d.others.is_empty() {
        out.push_str(&ras_i18n::trf!(
            "差分 {} 件（構造 {}、セル {}、名前 {}）\n",
            "{} differences (structure {}, cells {}, names {})\n",
            d.total(),
            d.structure.len(),
            d.cells.len(),
            d.names.len()
        ));
    } else {
        out.push_str(&ras_i18n::trf!(
            "差分 {} 件（構造 {}、セル {}、名前 {}、リンク・オブジェクトなど {}）\n",
            "{} differences (structure {}, cells {}, names {}, links, objects and others {})\n",
            d.total(),
            d.structure.len(),
            d.cells.len(),
            d.names.len(),
            d.others.len()
        ));
    }
    out
}

pub fn to_json(d: &Diff) -> Json {
    let structure: Vec<Json> = d
        .structure
        .iter()
        .map(|s| match s {
            Structure::SheetAdded(n) => json!({ "kind": "sheetAdded", "sheet": n }),
            Structure::SheetRemoved(n) => json!({ "kind": "sheetRemoved", "sheet": n }),
            Structure::SheetRenamed { from, to } => json!({ "kind": "sheetRenamed", "from": from, "sheet": to }),
            Structure::Lines { sheet, columns, inserted, at, count } => json!({
                "kind": match (columns, inserted) { (false, true) => "rowsInserted", (false, false) => "rowsDeleted", (true, true) => "columnsInserted", (true, false) => "columnsDeleted" },
                "sheet": sheet, "at": at + 1, "count": count, "estimated": true,
            }),
        })
        .collect();
    let cells: Vec<Json> =
        d.cells.iter().map(|c| json!({ "sheet": c.sheet, "address": c.at.a1(), "before": c.before.as_ref().map(Side::json), "after": c.after.as_ref().map(Side::json) })).collect();
    let names: Vec<Json> = d
        .names
        .iter()
        .map(|n| json!({ "name": n.name, "before": n.before, "after": n.after }))
        .collect();
    let others: Vec<Json> = d
        .others
        .iter()
        .map(|o| json!({ "kind": o.kind.key(), "sheet": o.sheet, "key": o.key, "before": o.before, "after": o.after }))
        .collect();
    json!({
        "summary": { "structure": d.structure.len(), "cells": d.cells.len(), "names": d.names.len(), "others": d.others.len(), "total": d.total() },
        "structure": structure,
        "cells": cells,
        "names": names,
        "others": others,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::book::Val;
    use crate::{CellRef, RangeRef};

    fn book(lines: &[&str]) -> Book {
        let mut b = Book::new_book();
        let rows: Vec<Vec<Val>> = lines
            .iter()
            .map(|l| vec![Val::Text(l.to_string()), Val::Num(l.len() as f64)])
            .collect();
        b.set_values(
            0,
            RangeRef::new(CellRef::new(0, 0), CellRef::new(rows.len() as u32 - 1, 1)),
            &rows,
        )
        .unwrap();
        b
    }

    #[test]
    fn several_blocks_of_rows_inserted_and_deleted() {
        let mut a = book(&["a", "b", "c", "d", "e", "f", "g", "h", "i", "j"]);
        let mut b = book(&["a", "b", "x1", "x2", "c", "d", "e", "f", "y", "g", "i", "j"]);
        let d = diff(&mut a, &mut b).unwrap();
        let lines = structure_lines(&d);
        assert_eq!(lines.len(), 3, "{lines:?}");
        // Only the cells of the inserted rows are new; nothing else changed.
        assert_eq!(
            d.cells.len(),
            6,
            "{:?}",
            d.cells.iter().map(|c| c.at).collect::<Vec<_>>()
        );
        assert!(d.cells.iter().all(|c| c.before.is_none()));
        // Rows 3:4 inserted, row 9 inserted, then row 11 (h) deleted.
        let s = lines.join("\n");
        if ras_i18n::is_ja() {
            assert!(
                s.contains("行 3〜4 を挿入")
                    && s.contains("行 9 を挿入")
                    && s.contains("行 11 を削除"),
                "{s}"
            );
        }
    }

    #[test]
    fn rows_added_at_the_end_are_new_cells() {
        let mut a = book(&["a", "b", "c"]);
        let mut b = book(&["a", "b", "c", "d"]);
        let d = diff(&mut a, &mut b).unwrap();
        assert!(d.structure.is_empty());
        assert_eq!(d.cells.len(), 2);
    }
}
