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
    /// Where the cell is in its workbook (row, column).
    origin: (u32, u32),
}

impl Side {
    /// The cell as text: its value, with its formula before it.
    pub fn shown(&self) -> String {
        match &self.formula {
            Some(f) => ras_i18n::trf!("{f}（{}）", "{f} ({})", self.value),
            None => self.value.clone(),
        }
    }

    /// The value as it is shown, a string without its quotes (`ras book dump` quotes them).
    pub fn plain(&self) -> String {
        if self.kind == "string" {
            serde_json::from_str::<String>(&self.value).unwrap_or_else(|_| self.value.clone())
        } else {
            self.value.clone()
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
    /// The cell in the first workbook, when it is not `at` (rows or columns were inserted or
    /// deleted before it).
    pub from: Option<CellRef>,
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
        /// Where the lines are in the first workbook (deleted), or the line they were inserted
        /// before (inserted): 0-based.
        from: u32,
        /// The cells of the lines deleted, where they were in the first workbook.
        removed: Vec<(CellRef, Side)>,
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
                origin: (c.at.row, c.at.col),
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
                            origin: (at.row, at.col),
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

/// How two lines (rows or columns) are told to be the same line.
#[derive(Clone, Copy, PartialEq, Eq)]
struct Match {
    /// The cells are compared at their places on the line (else wherever they are on it: the
    /// lines still match when lines across them were inserted or deleted too).
    placed: bool,
    /// Most of the cells are the same (else all of them).
    loose: bool,
}

/// Every cell the same at its place, formulas left out (they change when lines move).
const EXACT: Match = Match {
    placed: true,
    loose: false,
};

/// What each line holds: the hashes of its cells, sorted (with their place on the line when
/// `how.placed`). Empty for a line without cells.
fn line_cells(cells: &Cells, columns: bool, how: Match) -> Vec<Vec<u64>> {
    use std::hash::{Hash, Hasher};
    let mut lines: BTreeMap<u32, Vec<u64>> = BTreeMap::new();
    for ((row, col), c) in cells {
        let (line, pos) = if columns { (*col, *row) } else { (*row, *col) };
        let mut h = std::collections::hash_map::DefaultHasher::new();
        if how.placed {
            pos.hash(&mut h);
        }
        match &c.formula {
            Some(_) if how == EXACT => "=".hash(&mut h),
            // (Its R1C1 form: the same where the cells it refers to moved with it.)
            Some(f) => {
                "=".hash(&mut h);
                c.r1c1.as_ref().unwrap_or(f).hash(&mut h);
            }
            None => c.value.hash(&mut h),
        }
        lines.entry(line).or_default().push(h.finish());
    }
    let Some(last) = lines.keys().next_back().copied() else {
        return Vec::new();
    };
    (0..=last)
        .map(|i| {
            let mut v = lines.remove(&i).unwrap_or_default();
            v.sort_unstable();
            v
        })
        .collect()
}

/// Whether two lines that hold something are the same line.
fn alike(x: &[u64], y: &[u64], how: Match) -> bool {
    if x.is_empty() || y.is_empty() {
        return false;
    }
    if !how.loose {
        return x == y;
    }
    // At least half of the cells of the longer line are on the other one too.
    let (mut i, mut j, mut common) = (0, 0, 0);
    while i < x.len() && j < y.len() {
        match x[i].cmp(&y[j]) {
            std::cmp::Ordering::Less => i += 1,
            std::cmp::Ordering::Greater => j += 1,
            std::cmp::Ordering::Equal => {
                common += 1;
                i += 1;
                j += 1;
            }
        }
    }
    common * 2 >= x.len().max(y.len())
}

/// A block of lines inserted or deleted.
#[derive(Clone, Copy, Debug)]
struct Block {
    inserted: bool,
    /// Where it is in the lines of the second workbook (as they are after the blocks above it).
    at: u32,
    count: u32,
    /// The first of the lines deleted, in the first workbook.
    from: u32,
}

/// The lines inserted and deleted on one axis, and where each line of the first workbook goes
/// in the second one (`None`: deleted).
#[derive(Clone)]
struct Pass {
    columns: bool,
    blocks: Vec<Block>,
    map: Vec<Option<u32>>,
}

/// The blocks of lines inserted and deleted between `a` and `b`, in the order Excel would make
/// them from the top, and where each line of `a` goes in `b` (`None`: deleted). Lines that
/// differ in place are changed, not moved. `None` when there is no block, or the sheets are too
/// big to align.
fn blocks(a: &[Vec<u64>], b: &[Vec<u64>], how: Match) -> Option<(Vec<Block>, Vec<Option<u32>>)> {
    let same_line = |x: &Vec<u64>, y: &Vec<u64>| (x.is_empty() && y.is_empty()) || alike(x, y, how);
    let prefix = a.iter().zip(b).take_while(|(x, y)| same_line(x, y)).count();
    let suffix = a[prefix..]
        .iter()
        .rev()
        .zip(b[prefix..].iter().rev())
        .take_while(|(x, y)| same_line(x, y))
        .count();
    let (ma, mb) = (&a[prefix..a.len() - suffix], &b[prefix..b.len() - suffix]);
    // (Comparing loosely costs more for each pair.)
    let most = if how.loose { 1_000_000 } else { 4_000_000 };
    if ma.len() * mb.len() > most {
        return None;
    }
    // The longest common subsequence of the lines between, as matched pairs.
    let (n, m) = (ma.len(), mb.len());
    let mut t = vec![0u32; (n + 1) * (m + 1)];
    for i in (0..n).rev() {
        for j in (0..m).rev() {
            t[i * (m + 1) + j] = if alike(&ma[i], &mb[j], how) {
                t[(i + 1) * (m + 1) + j + 1] + 1
            } else {
                t[(i + 1) * (m + 1) + j].max(t[i * (m + 1) + j + 1])
            };
        }
    }
    let mut pairs = Vec::new();
    let (mut i, mut j) = (0, 0);
    while i < n && j < m {
        if t[i * (m + 1) + j] == t[(i + 1) * (m + 1) + j + 1] + 1 && alike(&ma[i], &mb[j], how) {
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
        let at = (prefix + pj + same) as u32;
        let from = (prefix + pi + same) as u32;
        if ins > dels && follows {
            out.push(Block {
                inserted: true,
                at,
                count: (ins - dels) as u32,
                from,
            });
        } else if dels > ins && follows {
            out.push(Block {
                inserted: false,
                at,
                count: (dels - ins) as u32,
                from,
            });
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

fn pass(a: &Cells, b: &Cells, columns: bool, how: Match) -> Option<Pass> {
    let (blocks, map) = blocks(
        &line_cells(a, columns, how),
        &line_cells(b, columns, how),
        how,
    )?;
    Some(Pass {
        columns,
        blocks,
        map,
    })
}

/// `cells` with their lines moved as `p` says, and the cells of the lines it deletes (with the
/// index of their block).
fn apply(cells: &Cells, p: &Pass) -> (Cells, Vec<(usize, Side)>) {
    let mut out = Cells::new();
    let mut removed = Vec::new();
    for ((row, col), c) in cells {
        let line = if p.columns { *col } else { *row };
        let to = match p.map.get(line as usize) {
            Some(Some(to)) => *to,
            Some(None) => {
                let block = p
                    .blocks
                    .iter()
                    .position(|b| !b.inserted && (b.from..b.from + b.count).contains(&line));
                if let Some(block) = block {
                    removed.push((block, c.clone()));
                    continue;
                }
                line
            }
            None => line,
        };
        out.insert(if p.columns { (*row, to) } else { (to, *col) }, c.clone());
    }
    (out, removed)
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

/// The cells of the first workbook moved by some passes: what they are, and what is left
/// different from the second one.
struct Plan {
    passes: Vec<(Pass, Vec<(usize, Side)>)>,
    cells: Cells,
    /// The cells that differ, those of inserted lines left out (they are new, as expected).
    score: usize,
}

impl Plan {
    fn new(a: &Cells) -> Plan {
        Plan {
            passes: Vec::new(),
            cells: a.clone(),
            score: 0,
        }
    }

    fn then(&self, p: Pass, b: &Cells) -> Plan {
        let (cells, removed) = apply(&self.cells, &p);
        let mut passes = self.passes.clone();
        passes.push((p, removed));
        let inserted = b
            .keys()
            .filter(|(r, c)| {
                passes.iter().any(|(p, _)| {
                    let line = if p.columns { *c } else { *r };
                    p.blocks
                        .iter()
                        .any(|x| x.inserted && (x.at..x.at + x.count).contains(&line))
                })
            })
            .count();
        let score = count_changes(&cells, b, true).saturating_sub(inserted);
        Plan {
            passes,
            cells,
            score,
        }
    }

    fn removed(&self) -> usize {
        self.passes.iter().map(|(_, r)| r.len()).sum()
    }
}

/// How the cells of `a` are best moved to compare them with `b`: rows and columns inserted and
/// deleted, as far as they can be told from the cells. None when no line moved, or moving them
/// does not leave much fewer cells different.
fn align(a: &Cells, b: &Cells) -> Option<Plan> {
    let direct = count_changes(a, b, false);
    if direct == 0 {
        return None;
    }
    let mut plans: Vec<Plan> = Vec::new();
    // The rows, then the columns, each the same cell for cell: each kept when it leaves much
    // fewer cells different.
    let mut seq = Plan::new(a);
    let mut left = direct;
    for columns in [false, true] {
        if left == 0 {
            break;
        }
        let Some(p) = pass(&seq.cells, b, columns, EXACT) else {
            continue;
        };
        let before = seq.removed();
        let next = seq.then(p, b);
        if next.score * 2 < left.saturating_sub(next.removed() - before).max(1) {
            left = next.score;
            seq = next;
        }
    }
    if !seq.passes.is_empty() {
        plans.push(seq);
    }
    // Rows and columns both inserted or deleted: the lines of one axis matched by most of their
    // cells wherever they are on the line, then those of the other axis, now at their places.
    for first in [false, true] {
        let loose = Match {
            placed: false,
            loose: true,
        };
        let Some(p) = pass(a, b, first, loose) else {
            continue;
        };
        let one = Plan::new(a).then(p, b);
        let placed = Match {
            placed: true,
            loose: true,
        };
        if let Some(q) = pass(&one.cells, b, !first, placed) {
            plans.push(one.then(q, b));
        }
        plans.push(one);
    }
    // The fewest cells left different (the first of those: the simplest).
    let mut best: Option<Plan> = None;
    for p in plans {
        if best.as_ref().is_none_or(|b| p.score < b.score) {
            best = Some(p);
        }
    }
    let best = best?;
    (best.score * 2 < direct.saturating_sub(best.removed()).max(1)).then_some(best)
}

fn sheet_diff(name: &str, a: &Cells, b: &Cells, out: &mut Diff) {
    let (a, moved) = match align(a, b) {
        Some(plan) => {
            for (p, removed) in &plan.passes {
                for (i, block) in p.blocks.iter().enumerate() {
                    out.structure.push(Structure::Lines {
                        sheet: name.to_string(),
                        columns: p.columns,
                        inserted: block.inserted,
                        at: block.at,
                        count: block.count,
                        from: block.from,
                        removed: removed
                            .iter()
                            .filter(|(b, _)| *b == i)
                            .map(|(_, c)| (CellRef::new(c.origin.0, c.origin.1), c.clone()))
                            .collect(),
                    });
                }
            }
            // The cells of the first workbook, moved to where they are in the second one (the
            // cells of inserted lines are told as new cells).
            (plan.cells, true)
        }
        None => (a.clone(), false),
    };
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
        let from = x
            .map(|x| x.origin)
            .filter(|o| *o != k)
            .map(|(r, c)| CellRef::new(r, c));
        out.cells.push(CellChange {
            sheet: name.to_string(),
            at: CellRef::new(k.0, k.1),
            from,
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

/// Rows `at + 1`..: `5:6`; columns: `C:D`.
fn lines_range(columns: bool, at: u32, count: u32) -> String {
    let last = at + count.max(1) - 1;
    if columns {
        format!("{}:{}", col_name(at), col_name(last))
    } else {
        format!("{}:{}", at + 1, last + 1)
    }
}

fn lines_span(columns: bool, at: u32, count: u32) -> String {
    match (columns, count) {
        (false, 1) => ras_i18n::trf!("行 {}", "Row {}", at + 1),
        (false, _) => ras_i18n::trf!("行 {}〜{}", "Rows {}–{}", at + 1, at + count),
        (true, 1) => ras_i18n::trf!("列 {}", "Column {}", col_name(at)),
        (true, _) => ras_i18n::trf!(
            "列 {}〜{}",
            "Columns {}–{}",
            col_name(at),
            col_name(at + count - 1)
        ),
    }
}

fn lines_text(columns: bool, inserted: bool, at: u32, count: u32, from: u32) -> String {
    let span = lines_span(columns, at, count);
    if inserted {
        ras_i18n::trf!("{span} を挿入（推定）", "{span} inserted (inferred)")
    } else if from == at {
        ras_i18n::trf!("{span} を削除（推定）", "{span} deleted (inferred)")
    } else {
        // (Lines inserted above: where they were in the first workbook too.)
        let was = lines_span(columns, from, count);
        ras_i18n::trf!(
            "{span} を削除（推定。比較元の{was}）",
            "{span} deleted (inferred; {was} of the first workbook)"
        )
    }
}

fn lines_kind(columns: bool, inserted: bool) -> &'static str {
    match (columns, inserted) {
        (false, true) => "rowsInserted",
        (false, false) => "rowsDeleted",
        (true, true) => "columnsInserted",
        (true, false) => "columnsDeleted",
    }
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
                from,
                ..
            } => format!(
                "~ {sheet}: {}",
                lines_text(*columns, *inserted, *at, *count, *from)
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

/// A side of a change as text: its value, with its formula before it (`（空）` for none).
fn side_text(s: Option<&Side>) -> String {
    s.filter(|s| s.formula.is_some() || !s.value.is_empty())
        .map(Side::shown)
        .unwrap_or_else(|| ras_i18n::tr!("（空）", "(empty)").into())
}

/// The address of a changed cell, with where it was when it moved: `C5（← C3）`.
pub fn address_text(c: &CellChange) -> String {
    match c.from {
        Some(f) => ras_i18n::trf!("{}（← {}）", "{} (← {})", c.at.a1(), f.a1()),
        None => c.at.a1(),
    }
}

/// The changes as text; `max_cells`: the changed cells written at most.
pub fn text(d: &Diff, max_cells: usize) -> String {
    if d.is_empty() {
        return ras_i18n::tr!("差分はありません\n", "No differences\n").into();
    }
    let mut out = String::new();
    // (The cells of deleted lines count with the changed cells against `max_cells`.)
    let mut budget = max_cells;
    for (line, s) in structure_lines(d).into_iter().zip(&d.structure) {
        out.push_str(&line);
        out.push('\n');
        let Structure::Lines { removed, .. } = s else {
            continue;
        };
        for (at, side) in removed.iter().take(budget) {
            out.push_str(&format!("    {}\t{}\n", at.a1(), side_text(Some(side))));
        }
        if removed.len() > budget {
            out.push_str(&ras_i18n::trf!(
                "    …ほか {} 個のセル\n",
                "    … {} more cells\n",
                removed.len() - budget
            ));
        }
        budget = budget.saturating_sub(removed.len());
    }
    let mut sheet = "";
    for c in d.cells.iter().take(max_cells) {
        if c.sheet != sheet {
            sheet = &c.sheet;
            out.push_str(&format!("{sheet}:\n"));
        }
        let (before, after) = (side_text(c.before.as_ref()), side_text(c.after.as_ref()));
        // Only the format changed: the value once.
        let style = style_change(c.before.as_ref(), c.after.as_ref());
        let number_format_changed = matches!((&c.before, &c.after), (Some(x), Some(y)) if x.number_format != y.number_format);
        let only_style = style.is_some() && !number_format_changed && before == after;
        let at = address_text(c);
        let mut line = if only_style {
            format!("  {at}\t{before}")
        } else {
            format!("  {at}\t{before} → {after}")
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
            Structure::Lines { sheet, columns, inserted, at, count, from, removed } => {
                let mut o = json!({
                    "kind": lines_kind(*columns, *inserted),
                    "sheet": sheet, "at": at + 1, "count": count, "from": from + 1, "estimated": true,
                });
                if !*inserted {
                    o["cells"] = removed.iter().map(|(a, s)| json!({ "address": a.a1(), "before": s.json() })).collect();
                }
                o
            }
        })
        .collect();
    let cells: Vec<Json> =
        d.cells.iter().map(|c| {
            let mut o = json!({ "sheet": c.sheet, "address": c.at.a1(), "before": c.before.as_ref().map(Side::json), "after": c.after.as_ref().map(Side::json) });
            if let Some(f) = c.from {
                o["from"] = json!(f.a1());
            }
            o
        }).collect();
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

/// A side of a change in the columns of [`csv`]: its value, and its formula.
fn csv_side(s: Option<&Side>) -> (String, String) {
    match s {
        // (A string as it is, not quoted as `ras book dump` writes it.)
        Some(s) => (s.plain(), s.formula.clone().unwrap_or_default()),
        None => (String::new(), String::new()),
    }
}

/// What else changed in a cell (number format, format) as text, for [`csv`] and [`markdown`].
fn cell_detail(c: &CellChange) -> String {
    let mut parts = Vec::new();
    match (&c.before, &c.after) {
        (Some(x), Some(y)) if x.number_format != y.number_format => parts.push(ras_i18n::trf!(
            "表示形式 {} → {}",
            "number format {} → {}",
            x.number_format,
            y.number_format
        )),
        (None, Some(y)) if y.number_format != "General" => parts.push(ras_i18n::trf!(
            "表示形式 {}",
            "number format {}",
            y.number_format
        )),
        _ => {}
    }
    if let Some(s) = style_change(c.before.as_ref(), c.after.as_ref()) {
        parts.push(ras_i18n::trf!("書式 {s}", "format {s}"));
    }
    parts.join("; ")
}

/// The changes as CSV, a change on each line (`kind,sheet,address,from,before,beforeFormula,after,
/// afterFormula,detail`): the changes of structure, the cells (with the cells of deleted rows and
/// columns as `cellDeleted`, at their addresses in the first workbook), the names and the others.
pub fn csv(d: &Diff) -> String {
    use crate::dump::csv_field;
    let mut out =
        String::from("kind,sheet,address,from,before,beforeFormula,after,afterFormula,detail\n");
    let mut row = |fields: [&str; 9]| {
        let line: Vec<String> = fields.iter().map(|f| csv_field(f)).collect();
        out.push_str(&line.join(","));
        out.push('\n');
    };
    for s in &d.structure {
        match s {
            Structure::SheetAdded(n) => row(["sheetAdded", n, "", "", "", "", "", "", ""]),
            Structure::SheetRemoved(n) => row(["sheetRemoved", n, "", "", "", "", "", "", ""]),
            Structure::SheetRenamed { from, to } => {
                row(["sheetRenamed", to, "", "", from, "", to, "", ""])
            }
            Structure::Lines {
                sheet,
                columns,
                inserted,
                at,
                count,
                from,
                removed,
            } => {
                row([
                    lines_kind(*columns, *inserted),
                    sheet,
                    &lines_range(*columns, *at, *count),
                    &if *inserted {
                        String::new()
                    } else {
                        lines_range(*columns, *from, *count)
                    },
                    "",
                    "",
                    "",
                    "",
                    "",
                ]);
                for (a, side) in removed {
                    let (v, f) = csv_side(Some(side));
                    row(["cellDeleted", sheet, "", &a.a1(), &v, &f, "", "", ""]);
                }
            }
        }
    }
    for c in &d.cells {
        let kind = match (&c.before, &c.after) {
            (None, _) => "cellAdded",
            (_, None) => "cellRemoved",
            _ => "cellChanged",
        };
        let (bv, bf) = csv_side(c.before.as_ref());
        let (av, af) = csv_side(c.after.as_ref());
        let from = c.from.map(|f| f.a1()).unwrap_or_default();
        row([
            kind,
            &c.sheet,
            &c.at.a1(),
            &from,
            &bv,
            &bf,
            &av,
            &af,
            &cell_detail(c),
        ]);
    }
    for n in &d.names {
        let kind = match (&n.before, &n.after) {
            (None, _) => "nameAdded",
            (_, None) => "nameRemoved",
            _ => "nameChanged",
        };
        row([
            kind,
            "",
            &n.name,
            "",
            "",
            n.before.as_deref().unwrap_or_default(),
            "",
            n.after.as_deref().unwrap_or_default(),
            "",
        ]);
    }
    for o in &d.others {
        row([
            o.kind.key(),
            o.sheet.as_deref().unwrap_or_default(),
            &o.key,
            "",
            o.before.as_deref().unwrap_or_default(),
            "",
            o.after.as_deref().unwrap_or_default(),
            "",
            "",
        ]);
    }
    out
}

/// Text in a cell of a Markdown table.
fn md_cell(s: &str) -> String {
    s.replace('\\', "\\\\")
        .replace('|', "\\|")
        .replace("\r\n", "<br>")
        .replace(['\n', '\r'], "<br>")
}

/// The changes as Markdown (`title`: the heading, such as the names of the workbooks compared):
/// the changes of structure as a list, the cells of each sheet as a table; `max_cells`: the
/// cells written at most.
pub fn markdown(d: &Diff, title: &str, max_cells: usize) -> String {
    let mut out = format!("# {}\n\n", md_cell(title));
    if d.is_empty() {
        out.push_str(ras_i18n::tr!("差分はありません。\n", "No differences.\n"));
        return out;
    }
    out.push_str(&ras_i18n::trf!(
        "差分 {} 件（構造 {}、セル {}、名前 {}、リンク・オブジェクトなど {}）\n",
        "{} differences (structure {}, cells {}, names {}, links, objects and others {})\n",
        d.total(),
        d.structure.len(),
        d.cells.len(),
        d.names.len(),
        d.others.len()
    ));
    let mut budget = max_cells;
    if !d.structure.is_empty() {
        out.push_str(&format!("\n## {}\n\n", ras_i18n::tr!("構造", "Structure")));
        for (line, s) in structure_lines(d).into_iter().zip(&d.structure) {
            let line = line.strip_prefix("~ ").unwrap_or(&line);
            out.push_str(&format!("- {}\n", md_cell(line)));
            if let Structure::Lines { removed, .. } = s {
                for (at, side) in removed.iter().take(budget) {
                    out.push_str(&format!(
                        "  - {} `{}`\n",
                        at.a1(),
                        side_text(Some(side)).replace('`', "'")
                    ));
                }
                budget = budget.saturating_sub(removed.len());
            }
        }
    }
    let mut sheet: Option<&str> = None;
    let detail = d.cells.iter().any(|c| !cell_detail(c).is_empty());
    for c in d.cells.iter().take(budget) {
        if sheet != Some(c.sheet.as_str()) {
            sheet = Some(&c.sheet);
            out.push_str(&format!("\n## {}\n\n", md_cell(&c.sheet)));
            let (cell, before, after) = (
                ras_i18n::tr!("セル", "Cell"),
                ras_i18n::tr!("変更前", "Before"),
                ras_i18n::tr!("変更後", "After"),
            );
            if detail {
                let more = ras_i18n::tr!("書式など", "Formats");
                out.push_str(&format!(
                    "| {cell} | {before} | {after} | {more} |\n|---|---|---|---|\n"
                ));
            } else {
                out.push_str(&format!("| {cell} | {before} | {after} |\n|---|---|---|\n"));
            }
        }
        let mut line = format!(
            "| {} | {} | {} |",
            md_cell(&address_text(c)),
            md_cell(&side_text(c.before.as_ref())),
            md_cell(&side_text(c.after.as_ref()))
        );
        if detail {
            line.push_str(&format!(" {} |", md_cell(&cell_detail(c))));
        }
        out.push_str(&line);
        out.push('\n');
    }
    if d.cells.len() > budget {
        out.push_str(&ras_i18n::trf!(
            "\n…ほか {} 個のセル\n",
            "\n… {} more cells\n",
            d.cells.len() - budget
        ));
    }
    if !d.names.is_empty() {
        out.push_str(&format!("\n## {}\n\n", ras_i18n::tr!("名前", "Names")));
        for n in &d.names {
            out.push_str(&format!(
                "- {}: {} → {}\n",
                md_cell(&n.name),
                md_cell(n.before.as_deref().unwrap_or("-")),
                md_cell(n.after.as_deref().unwrap_or("-"))
            ));
        }
    }
    if !d.others.is_empty() {
        out.push_str(&format!(
            "\n## {}\n\n",
            ras_i18n::tr!("リンク・オブジェクトなど", "Links, objects and others")
        ));
        for o in &d.others {
            let at = o
                .sheet
                .as_ref()
                .map(|s| format!("{s}: "))
                .unwrap_or_default();
            out.push_str(&format!(
                "- {}{} {}: {} → {}\n",
                md_cell(&at),
                o.kind.label(),
                md_cell(&o.key),
                md_cell(o.before.as_deref().unwrap_or("-")),
                md_cell(o.after.as_deref().unwrap_or("-"))
            ));
        }
    }
    out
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

    /// A workbook whose first sheet holds `rows` (text, or a number when it reads as one).
    fn grid(rows: &[&[&str]]) -> Book {
        let mut b = Book::new_book();
        for (r, line) in rows.iter().enumerate() {
            for (c, v) in line.iter().enumerate() {
                if v.is_empty() {
                    continue;
                }
                let val = v
                    .parse::<f64>()
                    .map(Val::Num)
                    .unwrap_or_else(|_| Val::Text(v.to_string()));
                b.set_values(
                    0,
                    RangeRef::new(
                        CellRef::new(r as u32, c as u32),
                        CellRef::new(r as u32, c as u32),
                    ),
                    &[vec![val]],
                )
                .unwrap();
            }
        }
        b
    }

    fn kinds(d: &Diff) -> Vec<(bool, bool, u32, u32)> {
        d.structure
            .iter()
            .filter_map(|s| match s {
                Structure::Lines {
                    columns,
                    inserted,
                    at,
                    count,
                    ..
                } => Some((*columns, *inserted, *at, *count)),
                _ => None,
            })
            .collect()
    }

    const TABLE: &[&[&str]] = &[
        &["id", "name", "price", "qty"],
        &["1", "apple", "100", "3"],
        &["2", "banana", "80", "5"],
        &["3", "cherry", "300", "1"],
        &["4", "durian", "900", "2"],
        &["5", "elder", "120", "7"],
        &["6", "fig", "150", "4"],
        &["7", "grape", "400", "6"],
    ];

    #[test]
    fn a_row_and_a_column_inserted_together() {
        let mut a = grid(TABLE);
        // A row after "banana" and a column after "name".
        let mut b = grid(&[
            &["id", "name", "kind", "price", "qty"],
            &["1", "apple", "fruit", "100", "3"],
            &["2", "banana", "fruit", "80", "5"],
            &["new", "kiwi", "fruit", "200", "9"],
            &["3", "cherry", "fruit", "300", "1"],
            &["4", "durian", "fruit", "900", "2"],
            &["5", "elder", "fruit", "120", "7"],
            &["6", "fig", "fruit", "150", "4"],
            &["7", "grape", "fruit", "400", "6"],
        ]);
        let d = diff(&mut a, &mut b).unwrap();
        let k = kinds(&d);
        assert!(k.contains(&(false, true, 3, 1)), "{k:?}");
        assert!(k.contains(&(true, true, 2, 1)), "{k:?}");
        // Only the new cells: the inserted row and column.
        assert!(d.cells.iter().all(|c| c.before.is_none()), "{:?}", d.cells);
        assert_eq!(d.cells.len(), 5 + 8);
    }

    #[test]
    fn a_row_and_a_column_deleted_with_a_cell_changed() {
        let mut a = grid(TABLE);
        // "durian" and "name" gone; fig's qty changed.
        let mut b = grid(&[
            &["id", "price", "qty"],
            &["1", "100", "3"],
            &["2", "80", "5"],
            &["3", "300", "1"],
            &["5", "120", "7"],
            &["6", "150", "40"],
            &["7", "400", "6"],
        ]);
        let d = diff(&mut a, &mut b).unwrap();
        let k = kinds(&d);
        assert!(k.contains(&(false, false, 4, 1)), "{k:?}");
        assert!(k.contains(&(true, false, 1, 1)), "{k:?}");
        assert_eq!(d.cells.len(), 1, "{:?}", d.cells);
        let c = &d.cells[0];
        assert_eq!(c.at.a1(), "C6");
        // fig was on row 7, its qty in column D.
        assert_eq!(c.from.map(|f| f.a1()), Some("D7".to_string()));
        // The cells deleted are kept with their addresses in the first workbook.
        let removed: Vec<String> = d
            .structure
            .iter()
            .flat_map(|s| match s {
                Structure::Lines { removed, .. } => removed
                    .iter()
                    .map(|(a, s)| format!("{}={}", a.a1(), s.value))
                    .collect(),
                _ => Vec::new(),
            })
            .collect();
        assert!(removed.iter().any(|r| r.starts_with("B5=")), "{removed:?}");
        assert!(removed.iter().any(|r| r.starts_with("A5=")), "{removed:?}");
        let csv = csv(&d);
        assert!(csv.contains("rowsDeleted,Sheet1,5:5,5:5"), "{csv}");
        assert!(csv.contains("cellChanged,Sheet1,C6,D7,4,,40,,"), "{csv}");
        assert!(csv.contains("cellDeleted,Sheet1,,A5,4"), "{csv}");
        assert!(csv.contains("cellDeleted,Sheet1,,B5,durian,"), "{csv}");
        let md = markdown(&d, "a → b", 100);
        assert!(md.contains("| C6"), "{md}");
    }

    #[test]
    fn rows_moved_keep_their_first_address() {
        let mut a = book(&["a", "b", "c", "d", "e", "f"]);
        let mut b = book(&["a", "x", "b", "c", "d", "ee", "f"]);
        let d = diff(&mut a, &mut b).unwrap();
        let changed: Vec<_> = d.cells.iter().filter(|c| c.before.is_some()).collect();
        // "e" → "ee" on row 6, which was row 5.
        assert_eq!(changed.len(), 2, "{changed:?}");
        assert!(
            changed
                .iter()
                .all(|c| c.at.row == 5 && c.from.map(|f| f.row) == Some(4))
        );
    }
}
