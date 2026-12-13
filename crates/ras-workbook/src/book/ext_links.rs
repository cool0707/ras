//! The links of a workbook to other workbooks (spec §14.10.8): `Workbook.LinkSources`,
//! `BreakLink`, `ChangeLink`, `UpdateLink` and `LinkInfo` of the stand-in for Excel, and the
//! `links` edit of `ras book edit`, as Excel 2021 does them (measured):
//!
//! * A formula that uses a link (`[1]Sheet1!A1` in the file) keeps the value it was saved with:
//!   the engine does not work it out ([`super::unsupported`]). Its formula stays in the file's
//!   cell (umya-spreadsheet's), and is saved again with the value the cell has.
//! * `BreakLink`: every formula that uses the link, directly or through a name, becomes its
//!   value (the whole formula, an array formula in each of its cells). The names that refer to
//!   the link refer to `#REF!` (but keep the link after a `ChangeLink` to it); the link goes
//!   from the file when nothing uses it any more, and the links after it are numbered again.
//! * `ChangeLink`: the formulas use the other workbook, and their values are read from it
//!   (`#REF!` when it is not there). A workbook the workbook links to already is one link with
//!   it; else the link is the last one.
//! * `UpdateLink`: the values are read again from the workbook it links to.
//!
//! The values of the cells of the other workbook the file keeps (`sheetDataSet` of the link's
//! part) are what the formulas of the other links read; they are written again for a link read
//! again.

use std::collections::{HashMap, HashSet};
use std::ops::Range;
use std::sync::Arc;

use gridcraft_formula::{Expr, SheetSel};

use super::*;
use crate::external::LinkPart;

/// A link of the workbook.
#[derive(Clone, Debug, Default)]
pub(crate) struct ExtLink {
    pub(crate) part: LinkPart,
    /// The link as the model has it (None for a link made since: `fresh`).
    model: Option<umya_spreadsheet::ExternalLink>,
    /// A link made since the file was read (a sheet copied or moved to another workbook): its
    /// part is made when the workbook is written.
    fresh: Option<LinkTo>,
    /// The workbook it links to now (an absolute path), when it was changed.
    to: Option<String>,
    /// Its values were read again (or its workbook was not found): its part is written again.
    refreshed: bool,
    /// Its workbook was not found when it was read again.
    missing: bool,
    /// It was brought up to date (`LinkInfo`'s status `xlLinkStatusOK`).
    updated: bool,
    /// Its formulas were changed to it (`ChangeLink`): the names that refer to it keep it when
    /// it is broken (as Excel 2021 did after a change; else they are `#REF!`).
    changed_to: bool,
}

/// The workbook a link made for a sheet copied or moved is to (`Worksheet.Copy` / `Move` to
/// another workbook, as Excel 2021 does it): the workbook the sheet came from, which its formulas
/// refer to, or the one it went to, which the formulas left behind refer to.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct LinkTo {
    /// Its full path; the name of a workbook that has never been saved (`Book2`).
    pub target: String,
    /// It has a file (`target` is its path).
    pub saved: bool,
}

/// What a new link keeps of its workbook: its sheets, and the values of the cells the formulas
/// read (by the sheet's place among `sheets`).
#[derive(Clone, Debug, Default)]
pub(crate) struct LinkData {
    pub(crate) sheets: Vec<String>,
    pub(crate) values: Vec<(usize, CellRef, Value)>,
}

/// The links of a workbook, and the folder of its file (where the links relative to it are).
#[derive(Clone, Debug, Default)]
pub(crate) struct Links {
    list: Vec<ExtLink>,
    folder: Option<String>,
    /// The other workbooks open (their paths; the names of those never saved): a link to one
    /// is shown by its file name (`[a.xlsx]Sheet1!A1`), as Excel shows it.
    open: Vec<String>,
    /// A link was taken away, changed, moved or read again: the file's links are written again.
    changed: bool,
    /// The links read again whose formulas wait for functions of the program
    /// ([`Book::links_settle`]).
    unsettled: Vec<usize>,
}

impl Links {
    /// The folder of the workbook's file (`Book::set_folder`).
    pub(crate) fn folder(&self) -> Option<&str> {
        self.folder.as_deref()
    }

    /// The links of the workbook `wb` (`Workbook::external_links`).
    pub(crate) fn of(wb: &umya_spreadsheet::Workbook) -> Links {
        Links {
            list: wb
                .external_links()
                .into_iter()
                .map(|l| ExtLink {
                    part: crate::external::link_part(&l),
                    model: Some(l),
                    ..ExtLink::default()
                })
                .collect(),
            folder: None,
            open: Vec::new(),
            changed: false,
            unsettled: Vec::new(),
        }
    }
}

/// The `[n]` of the references of a formula (as the file writes it) to the links of the
/// workbook: `[1]Sheet1!A1`, `'[2]My sheet'!A1`, `[1]!Name`; with where they are in the text.
/// The `[...]` of a structured reference (`Table1[Col]`) and of texts are not among them.
pub(crate) fn link_refs(text: &str) -> Vec<(Range<usize>, usize)> {
    let b = text.as_bytes();
    let mut out = Vec::new();
    let mut quoted = false;
    let mut i = 0;
    while i < b.len() {
        let c = b[i];
        if c == b'"' {
            quoted = !quoted;
        } else if !quoted && c == b'[' {
            let after_word = i > 0
                && (b[i - 1].is_ascii_alphanumeric()
                    || matches!(b[i - 1], b'_' | b'.' | b'[' | b']' | b'\\')
                    || b[i - 1] >= 0x80);
            let mut j = i + 1;
            while j < b.len() && b[j].is_ascii_digit() {
                j += 1;
            }
            if !after_word && j > i + 1 && b.get(j) == Some(&b']') {
                if let Ok(n) = text[i + 1..j].parse::<usize>()
                    && n > 0
                {
                    out.push((i..j + 1, n));
                }
                i = j + 1;
                continue;
            }
        }
        i += 1;
    }
    out
}

/// Parses a formula with references to links: the engine's parser reads `[1]Sheet1!A1` with
/// the sheet in quotes (`'[1]Sheet1'!A1`).
fn parse_linked(text: &str) -> std::result::Result<Expr, gridcraft_formula::ParseError> {
    let mut out = String::with_capacity(text.len() + 8);
    let mut last = 0;
    for (span, _) in link_refs(text) {
        let quoted = span.start > 0 && text.as_bytes()[span.start - 1] == b'\'';
        let rest = &text[span.end..];
        if quoted || rest.starts_with('!') {
            continue;
        }
        let Some(bang) = rest.find('!') else { continue };
        let sheet = &text[span.start..span.end + bang];
        out.push_str(&text[last..span.start]);
        out.push_str(&format!("'{}'", sheet.replace('\'', "''")));
        last = span.end + bang;
    }
    out.push_str(&text[last..]);
    gridcraft_formula::parse(&out)
}

/// `text` with its links numbered again (`f` of each number; links from 1).
fn renumber(text: &str, f: &dyn Fn(usize) -> usize) -> String {
    let mut out = String::with_capacity(text.len());
    let mut last = 0;
    for (span, n) in link_refs(text) {
        out.push_str(&text[last..span.start]);
        out.push_str(&format!("[{}]", f(n)));
        last = span.end;
    }
    out.push_str(&text[last..]);
    out
}

/// The parent folder and the file name of a path.
fn split_path(p: &str) -> (Option<&str>, &str) {
    match p.rfind(['\\', '/']) {
        Some(i) => (Some(&p[..i]), &p[i + 1..]),
        None => (None, p),
    }
}

/// A literal of a value read from another workbook (an empty cell reads as 0).
fn literal(v: &Value) -> Expr {
    match v {
        Value::Empty => Expr::Number(0.0),
        Value::Number(n) => Expr::Number(*n),
        Value::Bool(b) => Expr::Bool(*b),
        Value::Error(e) => Expr::Error(*e),
        Value::Text(s) => Expr::Text(Arc::from(s.to_string().as_str())),
        Value::Array(_) => literal(&v.scalar()),
    }
}

/// The workbooks the formulas read from, by link (None: not found).
type Sources = HashMap<usize, Option<Book>>;

/// The largest range of another workbook read (its cells one by one).
const MAX_READ: u64 = 1 << 20;

impl Book {
    /// Tells the workbook the folder of its file: the links relative to it are there.
    pub fn set_folder(&mut self, dir: &str) {
        self.links.folder = (!dir.is_empty()).then(|| dir.to_string());
    }

    /// The number (from 1) of the link to the workbook `to` in the file as it is written now:
    /// the link the workbook has to it, else a new one after the others (true).
    pub(crate) fn link_number(&self, to: &LinkTo) -> (usize, bool) {
        let found = (0..self.links.list.len()).find(|&i| {
            self.link_path(i)
                .is_some_and(|p| p.eq_ignore_ascii_case(&to.target))
        });
        match found {
            Some(i) => (i + 1, false),
            None => (self.links.list.len() + 1, true),
        }
    }

    /// The link to the workbook `to` with what `data` has of it (`link_number`): the cells it
    /// did not keep yet added to the link the workbook has to it, else a new link after the
    /// others. Returns its number (from 1).
    pub(crate) fn add_link(&mut self, to: &LinkTo, data: LinkData) -> usize {
        self.links.changed = true;
        let (n, new) = self.link_number(to);
        if !new {
            let l = &mut self.links.list[n - 1];
            for s in &data.sheets {
                if !l.part.sheets.iter().any(|x| x.eq_ignore_ascii_case(s)) {
                    l.part.sheets.push(s.clone());
                }
            }
            for (si, at, v) in data.values {
                let Some(name) = data.sheets.get(si) else {
                    continue;
                };
                let Some(k) = l
                    .part
                    .sheets
                    .iter()
                    .position(|x| x.eq_ignore_ascii_case(name))
                else {
                    continue;
                };
                l.part.values.retain(|(s, a, _)| !(*s == k && *a == at));
                l.part.values.push((k, at, v));
            }
            l.refreshed = true;
            return n;
        }
        self.links.list.push(ExtLink {
            part: LinkPart {
                target: Some(to.target.clone()),
                absolute: to.saved.then(|| format!("file:///{}", to.target)),
                unsaved: !to.saved,
                sheets: data.sheets,
                values: data.values,
                ..LinkPart::default()
            },
            fresh: Some(to.clone()),
            ..ExtLink::default()
        });
        n
    }

    /// `Workbook.SaveAs` of the workbook `old` (its name, or its path when it had one) as
    /// `path`: the links to it are to its file now, as Excel changes them (the values stay).
    pub fn relink_book(&mut self, old: &str, path: &str) {
        for i in self.links_named(old) {
            let l = &mut self.links.list[i];
            match &mut l.fresh {
                Some(to) => {
                    *to = LinkTo {
                        target: path.to_string(),
                        saved: true,
                    };
                    l.part.target = Some(path.to_string());
                    l.part.absolute = Some(format!("file:///{path}"));
                    l.part.unsaved = false;
                }
                None => l.to = Some(path.to_string()),
            }
            self.links.changed = true;
        }
    }

    /// Tells the workbook which other workbooks are open (`Links::open`).
    pub fn set_open_books(&mut self, open: Vec<String>) {
        self.links.open = open;
    }

    /// The path of the workbook link `i` is to, as Excel shows it.
    fn link_path(&self, i: usize) -> Option<String> {
        let l = self.links.list.get(i)?;
        l.part.target.as_ref()?;
        // A link made since: the path it was made with (as this system writes paths).
        if let Some(to) = &l.fresh {
            return Some(to.target.clone());
        }
        match &l.to {
            Some(to) => Some(to.clone()),
            None => l.part.path(self.links.folder.as_deref()),
        }
    }

    /// `Workbook.LinkSources(xlExcelLinks)`: the workbooks the workbook links to, in the order
    /// of its links, each once.
    pub fn link_sources(&self) -> Vec<String> {
        let mut out: Vec<String> = Vec::new();
        for i in 0..self.links.list.len() {
            if let Some(p) = self.link_path(i)
                && !out.iter().any(|o| o.eq_ignore_ascii_case(&p))
            {
                out.push(p);
            }
        }
        out
    }

    /// The links (from 0) to the workbook `name`: its path as `LinkSources` lists it, or its
    /// file name.
    fn links_named(&self, name: &str) -> Vec<usize> {
        let name = name.trim();
        let full: Vec<usize> = (0..self.links.list.len())
            .filter(|&i| {
                self.link_path(i)
                    .is_some_and(|p| p.eq_ignore_ascii_case(name))
            })
            .collect();
        if !full.is_empty() || name.contains(['\\', '/']) {
            return full;
        }
        (0..self.links.list.len())
            .filter(|&i| {
                self.link_path(i)
                    .is_some_and(|p| split_path(&p).1.eq_ignore_ascii_case(name))
            })
            .collect()
    }

    fn unknown_link(name: &str) -> String {
        ras_i18n::trf!("リンク `{name}` はありません", "There is no link `{name}`")
    }

    /// The formulas of the file the engine keeps by their values (the cells of the file with a
    /// formula the engine's cell has not): (sheet, cell, formula as the file writes it, the
    /// cells of an array formula).
    pub(crate) fn kept_formulas(&self) -> Vec<(usize, CellRef, String, Option<RangeRef>)> {
        let mut out = Vec::new();
        for (si, ws) in self.file.sheet_collection().iter().enumerate() {
            for c in ws.cell_collection().iter_collection() {
                let Some(f) = c.formula_obj() else { continue };
                let at = at_of(c);
                // (The formulas the engine calculates are kept as parsed.)
                if f.has_parsed() {
                    continue;
                }
                let area = (*f.formula_type() == CellFormulaValues::Array)
                    .then(|| RangeRef::parse(&f.reference().replace('$', "")))
                    .flatten();
                let text = f.text().trim();
                out.push((
                    si,
                    at,
                    text.strip_prefix('=').unwrap_or(text).to_string(),
                    area,
                ));
            }
        }
        out
    }

    /// The formula a cell of the file keeps while the engine keeps its value (one that uses
    /// another workbook...), as Excel shows it (`='C:\dir\[a.xlsx]Sheet1'!A1`).
    pub(crate) fn kept_formula(&self, si: usize, at: CellRef) -> Option<String> {
        if self.has_formula(si, at) {
            return None;
        }
        let ws = self.file.sheet(si).ok()?;
        let f = ws.cell(coord(at))?.formula_obj()?;
        let text = f.text().trim();
        let text = fmla::from_file(text.strip_prefix('=').unwrap_or(text));
        Some(format!("={}", self.shown_links(&text)))
    }

    /// A formula with its links as Excel shows them: `[1]Sheet1!A1` is `'C:\dir\[a.xlsx]Sheet1'!A1`,
    /// `[1]!Name` is `'C:\dir\a.xlsx'!Name`; while the workbook is open, `[a.xlsx]Sheet1!A1`.
    pub(crate) fn shown_links(&self, text: &str) -> String {
        let refs = link_refs(text);
        if refs.is_empty() {
            return text.to_string();
        }
        let mut out = String::with_capacity(text.len() + 64);
        let mut last = 0;
        for (span, n) in refs {
            let Some(p) = self.link_path(n - 1) else {
                continue;
            };
            let open = self.links.open.iter().any(|o| o.eq_ignore_ascii_case(&p));
            let (dir, file) = split_path(&p);
            let dir = if open { None } else { dir };
            // The separator of the path (`\` on Windows, `/` elsewhere).
            let sep = dir.map_or("\\", |d| &p[d.len()..d.len() + 1]);
            let quoted = span.start > 0 && text.as_bytes()[span.start - 1] == b'\'';
            let rest = &text[span.end..];
            let q = |s: &str| s.replace('\'', "''");
            if quoted {
                out.push_str(&text[last..span.start]);
                match dir {
                    Some(d) => out.push_str(&format!("{}{sep}[{}]", q(d), q(file))),
                    None => out.push_str(&format!("[{}]", q(file))),
                }
                last = span.end;
            } else if rest.starts_with('!') {
                out.push_str(&text[last..span.start]);
                out.push_str(&format!("'{}'", q(&p)));
                last = span.end;
            } else {
                let end = span.end + rest.find('!').unwrap_or(rest.len());
                let sheet = &text[span.end..end];
                out.push_str(&text[last..span.start]);
                match dir {
                    Some(d) => out.push_str(&format!("'{}{sep}[{}]{}'", q(d), q(file), q(sheet))),
                    None => out.push_str(&format!("[{file}]{sheet}")),
                }
                last = end;
            }
        }
        out.push_str(&text[last..]);
        out
    }

    /// The links (from 0) a formula (as the file writes it) of sheet `si` uses: its own
    /// references, and those of the names it uses.
    fn formula_links(&self, si: usize, text: &str) -> HashSet<usize> {
        let mut out: HashSet<usize> = link_refs(text).into_iter().map(|(_, n)| n - 1).collect();
        if let Ok(e) = parse_linked(&fmla::from_file(text)) {
            e.walk(&mut |x| {
                if let Expr::Name(n) = x
                    && let Some(d) = self.about().name(n, si)
                {
                    out.extend(link_refs(&d.formula).into_iter().map(|(_, n)| n - 1));
                }
            });
        }
        out
    }

    /// Whether a formula or a name still uses link `i` (from 0).
    fn link_used(&self, i: usize) -> bool {
        self.kept_formulas()
            .iter()
            .any(|(_, _, t, _)| link_refs(t).iter().any(|(_, n)| *n == i + 1))
            || self
                .defined()
                .iter()
                .any(|d| link_refs(&d.formula).iter().any(|(_, n)| *n == i + 1))
    }

    /// The links of the formulas of the file and of the names numbered again.
    fn renumber_links(&mut self, f: &dyn Fn(usize) -> usize) {
        for ws in self.file.sheet_collection_mut() {
            let cells: Vec<(u32, u32)> = ws
                .cells()
                .iter()
                .filter(|c| {
                    c.formula_obj()
                        .is_some_and(|f| !link_refs(f.text()).is_empty())
                })
                .map(|c| (c.coordinate().col_num(), c.coordinate().row_num()))
                .collect();
            for at in cells {
                let c = ws.cell_mut(at);
                if let Some(mut formula) = c.formula_obj().cloned() {
                    let text = renumber(formula.text(), f);
                    formula.set_text(text);
                    c.cell_value_mut().set_formula_obj(formula);
                }
            }
        }
        let mut changed = false;
        let mut defined = self.defined();
        for d in &mut defined {
            if !link_refs(&d.formula).is_empty() {
                d.formula = renumber(&d.formula, f);
                changed = true;
            }
        }
        if changed {
            self.set_defined(defined);
            self.rebuild_all();
        }
    }

    /// Takes link `i` (from 0) away from the workbook: the links after it come one up.
    fn drop_link(&mut self, i: usize) {
        self.links.list.remove(i);
        self.links.changed = true;
        // (The links are numbered again: they are read again when asked.)
        self.links.unsettled.clear();
        self.renumber_links(&|n| if n > i + 1 { n - 1 } else { n });
    }

    /// `Workbook.BreakLink(name, xlExcelLinks)`: the formulas that use the workbook `name`
    /// become their values. The link goes when no name uses it either.
    pub fn break_link(&mut self, name: &str) -> Result<()> {
        let ids = self.links_named(name);
        if ids.is_empty() {
            return Err(Self::unknown_link(name));
        }
        self.flush();
        for (si, at, text, _) in self.kept_formulas() {
            if self
                .formula_links(si, &text)
                .iter()
                .any(|l| ids.contains(l))
                && let Ok(ws) = self.file.sheet_mut(si)
            {
                ws.cell_mut(coord(at)).cell_value_mut().remove_formula();
            }
        }
        // The names that refer to it refer to #REF!.
        let gone: Vec<usize> = ids
            .iter()
            .copied()
            .filter(|&i| !self.links.list[i].changed_to)
            .collect();
        let mut changed = false;
        let mut defined = self.defined();
        for d in &mut defined {
            if !link_refs(&d.formula)
                .iter()
                .any(|(_, n)| gone.contains(&(n - 1)))
            {
                continue;
            }
            let Ok(e) = parse_linked(&d.formula) else {
                d.formula = "#REF!".into();
                changed = true;
                continue;
            };
            let e = e.map(&mut |x| match x {
                Expr::Ref(r) => match &r.sheet {
                    SheetSel::Named(s)
                        if link_refs(s)
                            .first()
                            .is_some_and(|(sp, n)| sp.start == 0 && gone.contains(&(n - 1))) =>
                    {
                        Expr::Error(CellError::Ref)
                    }
                    _ => Expr::Ref(r),
                },
                other => other,
            });
            d.formula = gridcraft_formula::print(&e);
            changed = true;
        }
        if changed {
            self.set_defined(defined);
            self.rebuild_all();
        }
        for &i in ids.iter().rev() {
            if !self.link_used(i) {
                self.drop_link(i);
            }
        }
        Ok(())
    }

    /// `Workbook.ChangeLink(name, newName, xlExcelLinks)`: the formulas that use the workbook
    /// `name` use the workbook `to` (a path, from the folder of the workbook), and their values
    /// are read from it.
    pub fn change_link(&mut self, name: &str, to: &str) -> Result<()> {
        let ids = self.links_named(name);
        if ids.is_empty() {
            return Err(Self::unknown_link(name));
        }
        let to = match &self.links.folder {
            Some(dir) => crate::external::link_path(to.trim(), dir),
            None => to.trim().to_string(),
        };
        self.flush();
        // A workbook linked to already: one link with it.
        let into = (0..self.links.list.len()).find(|i| {
            !ids.contains(i)
                && self
                    .link_path(*i)
                    .is_some_and(|p| p.eq_ignore_ascii_case(&to))
        });
        let at = match into {
            Some(j) => {
                self.renumber_links(&|n| if ids.contains(&(n - 1)) { j + 1 } else { n });
                for &i in ids.iter().rev() {
                    self.drop_link(i);
                }
                let j = j - ids.iter().filter(|&&i| i < j).count();
                self.links.list[j].changed_to = true;
                j
            }
            None => {
                // The changed link is the last one (as Excel lists it after the change).
                let first = ids[0];
                let others: Vec<usize> = ids[1..].to_vec();
                self.renumber_links(&|n| {
                    if others.contains(&(n - 1)) {
                        first + 1
                    } else {
                        n
                    }
                });
                for &i in others.iter().rev() {
                    self.drop_link(i);
                }
                let last = self.links.list.len() - 1;
                if first != last {
                    let moved = |n: usize| {
                        if n == first + 1 {
                            last + 1
                        } else if n > first + 1 {
                            n - 1
                        } else {
                            n
                        }
                    };
                    self.renumber_links(&moved);
                    let l = self.links.list.remove(first);
                    self.links.list.push(l);
                    self.links.unsettled.clear();
                }
                let l = &mut self.links.list[last];
                l.to = Some(to.clone());
                l.changed_to = true;
                l.part.values.clear();
                self.links.changed = true;
                last
            }
        };
        self.refresh_links(&[at]);
        Ok(())
    }

    /// `Workbook.UpdateLink(name, xlExcelLinks)`: the values of the formulas that use the
    /// workbook `name` (every workbook: None) read again from it.
    pub fn update_link(&mut self, name: Option<&str>) -> Result<()> {
        let ids = match name {
            Some(n) => self.links_named(n),
            None => (0..self.links.list.len())
                .filter(|&i| self.link_path(i).is_some())
                .collect(),
        };
        if ids.is_empty() {
            return Err(Self::unknown_link(name.unwrap_or_default()));
        }
        self.flush();
        self.refresh_links(&ids);
        Ok(())
    }

    /// `Workbook.LinkInfo(name, xlLinkInfoStatus)`: 0 brought up to date, 1 its file is not
    /// there, 3 not brought up to date since the workbook was opened; None for no such link.
    pub fn link_status(&self, name: &str) -> Option<i32> {
        let i = *self.links_named(name).first()?;
        let path = self.link_path(i)?;
        if !Path::new(&path).is_file() {
            return Some(1);
        }
        Some(if self.links.list[i].updated { 0 } else { 3 })
    }

    /// The formulas of the links that waited for functions of the program are worked out
    /// again, now that the functions have run (their workbooks are read again for it).
    pub(super) fn links_settle(&mut self) {
        let ids: Vec<usize> = std::mem::take(&mut self.links.unsettled)
            .into_iter()
            .filter(|i| *i < self.links.list.len())
            .collect();
        if !ids.is_empty() {
            self.refresh_links(&ids);
            self.mark_all();
        }
    }

    /// Reads the workbooks of the links `ids` again: the values of their cells the formulas use,
    /// and the formulas that use them worked out with those. A formula that calls a function of
    /// the program without a value yet is `#BUSY!` until the function has run
    /// ([`Book::links_settle`]).
    fn refresh_links(&mut self, ids: &[usize]) {
        let asked = self.side_asked();
        let mut sources: Sources = HashMap::new();
        for &i in ids {
            let book = self
                .link_path(i)
                .filter(|p| Path::new(p).is_file())
                .and_then(|p| Book::open(Path::new(&p)).ok());
            let l = &mut self.links.list[i];
            l.missing = book.is_none();
            l.updated = book.is_some();
            l.refreshed = true;
            self.links.changed = true;
            if let Some(b) = &book {
                l.part.sheets = (0..b.sheet_count())
                    .filter_map(|s| b.sheet_name(s).map(str::to_string))
                    .collect();
            }
            l.part.values.clear();
            sources.insert(i, book);
        }
        let mut wanted: Vec<(usize, usize, RangeRef)> = Vec::new();
        let formulas: Vec<(usize, CellRef, Expr, Option<RangeRef>)> = self
            .kept_formulas()
            .into_iter()
            .filter(|(si, _, text, _)| {
                self.formula_links(*si, text)
                    .iter()
                    .any(|l| ids.contains(l))
            })
            .filter_map(|(si, at, text, area)| {
                parse_linked(&fmla::from_file(&text))
                    .ok()
                    .map(|e| (si, at, e, area))
            })
            .collect();
        let formulas: Vec<(usize, CellRef, Expr, Option<RangeRef>)> = formulas
            .into_iter()
            .map(|(si, at, e, area)| {
                (
                    si,
                    at,
                    self.substitute(&mut sources, &mut wanted, si, e, 0),
                    area,
                )
            })
            .collect();
        // Worked out again until nothing changes: a formula may read another one (`=A2+[1]…`).
        for _ in 0..8 {
            let mut changed = false;
            for (si, at, e, area) in &formulas {
                let v = self.evaluate_expr(*si, *at, e);
                let cells: Vec<(CellRef, Value)> = match area {
                    Some(r) if !r.is_single() => r
                        .iter()
                        .map(|p| {
                            let x = match &v {
                                Value::Array(a) => a.get_broadcast(
                                    (p.row - r.start.row) as usize,
                                    (p.col - r.start.col) as usize,
                                ),
                                other => other.clone(),
                            };
                            (p, x)
                        })
                        .collect(),
                    _ => vec![(*at, v.scalar())],
                };
                for (p, x) in cells {
                    let now = self.shown_value(*si, p);
                    if now != x {
                        self.set_kept_value(*si, p, x);
                        changed = true;
                    }
                }
            }
            if !changed {
                break;
            }
            self.recalculate();
        }
        self.links.unsettled.retain(|i| !ids.contains(i));
        if self.side_asked() != asked {
            self.links.unsettled.extend_from_slice(ids);
        }
        // What the links' parts keep: the cells the formulas read.
        for (i, s, r) in wanted {
            let Some(Some(book)) = sources.get_mut(&i) else {
                continue;
            };
            let name = self.links.list[i]
                .part
                .sheets
                .get(s)
                .cloned()
                .unwrap_or_default();
            let Some(bs) = book.find_sheet(&name) else {
                continue;
            };
            let mut vals = Vec::new();
            for p in r.iter() {
                let v = book.value(bs, p);
                if !v.is_empty() {
                    vals.push((s, p, v));
                }
            }
            let l = &mut self.links.list[i];
            for (s, p, v) in vals {
                if !l.part.values.iter().any(|(a, b, _)| *a == s && *b == p) {
                    l.part.values.push((s, p, v));
                }
            }
        }
    }

    /// Puts a value read again into a cell whose formula the engine keeps by its value.
    fn set_kept_value(&mut self, si: usize, at: CellRef, v: Value) {
        self.put_raw(si, at, v);
        self.pending.push((si, at));
    }

    /// The values of a reference to link `i` (from 0): from its workbook when it is read
    /// again, else those its part keeps. Notes the cells read (`wanted`).
    fn link_values(
        &self,
        sources: &mut Sources,
        wanted: &mut Vec<(usize, usize, RangeRef)>,
        i: usize,
        sheet: &str,
        r: RangeRef,
    ) -> Expr {
        let refused = Expr::Error(CellError::Ref);
        let Some(l) = self.links.list.get(i) else {
            return refused;
        };
        if r.count() > MAX_READ {
            return refused;
        }
        let read: Vec<Value> = match sources.get_mut(&i) {
            Some(None) => return refused,
            Some(Some(book)) => {
                let Some(bs) = book.find_sheet(sheet) else {
                    return refused;
                };
                if let Some(s) = l
                    .part
                    .sheets
                    .iter()
                    .position(|n| n.eq_ignore_ascii_case(sheet))
                {
                    wanted.push((i, s, r));
                }
                r.iter().map(|p| book.value(bs, p)).collect()
            }
            None => {
                let Some(s) = l
                    .part
                    .sheets
                    .iter()
                    .position(|n| n.eq_ignore_ascii_case(sheet))
                else {
                    return refused;
                };
                r.iter()
                    .map(|p| {
                        l.part
                            .values
                            .iter()
                            .find(|(a, b, _)| *a == s && *b == p)
                            .map(|(_, _, v)| v.clone())
                            .unwrap_or_default()
                    })
                    .collect()
            }
        };
        if r.is_single() {
            return literal(&read[0]);
        }
        let w = r.width() as usize;
        Expr::Array(
            read.chunks(w)
                .map(|row| row.iter().map(literal).collect())
                .collect(),
        )
    }

    /// A formula with its references to links (`ids`' and the others') made the values they
    /// read, and the names that refer to links made their values.
    fn substitute(
        &self,
        sources: &mut Sources,
        wanted: &mut Vec<(usize, usize, RangeRef)>,
        si: usize,
        e: Expr,
        depth: usize,
    ) -> Expr {
        e.map(&mut |x| match x {
            Expr::Ref(r) => {
                let sheet = match &r.sheet {
                    SheetSel::Named(s) => s.clone(),
                    _ => return Expr::Ref(r),
                };
                let refs = link_refs(&sheet);
                match refs.first() {
                    Some((span, n)) if span.start == 0 => {
                        let name = &sheet[span.end..];
                        self.link_values(sources, wanted, n - 1, name, r.range())
                    }
                    _ => Expr::Ref(r),
                }
            }
            Expr::Name(n) => match self.about().name(&n, si) {
                Some(d) if depth < 8 && !link_refs(&d.formula).is_empty() => {
                    match parse_linked(&d.formula) {
                        Ok(inner) => Expr::Paren(Box::new(self.substitute(
                            sources,
                            wanted,
                            si,
                            inner,
                            depth + 1,
                        ))),
                        Err(_) => Expr::Error(CellError::Ref),
                    }
                }
                _ => Expr::Name(n),
            },
            other => other,
        })
    }

    /// The links as the file is to have them: those taken away gone, the others in their
    /// order, the workbooks they are to and what they keep of them as the workbook has them now,
    /// those made since added (`Workbook::set_external_links`).
    fn links_for_file(&self) -> Vec<umya_spreadsheet::ExternalLink> {
        let folder = self.links.folder.as_deref();
        self.links
            .list
            .iter()
            .map(|l| {
                let mut m = match (&l.model, &l.fresh) {
                    (Some(m), _) => m.clone(),
                    (None, Some(to)) if to.saved => umya_spreadsheet::ExternalLink::new(
                        &relative_to(folder, &to.target),
                        Some(&format!("file:///{}", to.target)),
                        false,
                    ),
                    (None, Some(to)) => umya_spreadsheet::ExternalLink::new(&to.target, None, true),
                    (None, None) => umya_spreadsheet::ExternalLink::default(),
                };
                if let Some(to) = &l.to {
                    // Relative to the workbook's folder when it is in it, with the absolute path
                    // beside it; a workbook that had never been saved has a file now.
                    m.target = Some(relative_to(folder, to));
                    if m.absolute.is_some() {
                        m.absolute = Some(format!("file:///{to}"));
                    }
                    m.unsaved = false;
                }
                if l.refreshed || l.model.is_none() {
                    m.sheets = l.part.sheets.clone();
                    m.values = crate::external::model_values(&l.part.values);
                    m.refresh_error = l.missing;
                }
                m
            })
            .collect()
    }

    /// Puts the links into the model before the workbook is written (`links_for_file`).
    pub(crate) fn put_links(&mut self) {
        if !self.links.changed {
            return;
        }
        let links = self.links_for_file();
        self.file.set_external_links(&links);
        for (l, m) in self.links.list.iter_mut().zip(self.file.external_links()) {
            l.model = Some(m);
        }
    }

    /// The file `bytes` (the file the workbook was read from, edited) with the links as the
    /// workbook has them.
    pub(crate) fn write_links(&self, bytes: &[u8]) -> Result<Vec<u8>> {
        if !self.links.changed {
            return Ok(bytes.to_vec());
        }
        let mut wb = umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(bytes))
            .map_err(|e| e.to_string())?;
        wb.set_external_links(&self.links_for_file());
        let mut out = Vec::new();
        umya_spreadsheet::writer::xlsx::write_writer(&wb, &mut out).map_err(|e| e.to_string())?;
        Ok(out)
    }
}

/// The target of a link to the workbook at `to`: its file name when it is in `folder` (the
/// workbook's), else its `file:///` URL.
fn relative_to(folder: Option<&str>, to: &str) -> String {
    let (dir, file) = split_path(to);
    match (folder, dir) {
        (Some(f), Some(d)) if f.trim_end_matches(['\\', '/']).eq_ignore_ascii_case(d) => {
            file.to_string()
        }
        _ => format!("file:///{to}"),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::external::link_parts;
    use ras_ovba::package::Package;
    use std::collections::BTreeMap;

    /// A folder of its own with the workbooks of `tests/data/links`.
    fn fixture(name: &str) -> std::path::PathBuf {
        let from = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data/links");
        let dir = std::env::temp_dir().join(format!("ras-links-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir).unwrap();
        for f in ["links.xlsx", "src.xlsx", "src2.xlsx"] {
            std::fs::copy(from.join(f), dir.join(f)).unwrap();
        }
        dir
    }

    fn cell(b: &mut Book, a1: &str, what: Read) -> Val {
        let r = RangeRef::parse(a1).unwrap();
        b.get(0, r, what).unwrap()[0][0].clone()
    }

    fn num(b: &mut Book, a1: &str) -> f64 {
        match cell(b, a1, Read::Value2) {
            Val::Num(n) => n,
            v => panic!("{a1}: {v:?}"),
        }
    }

    fn formula(b: &mut Book, a1: &str) -> String {
        match cell(b, a1, Read::Formula) {
            Val::Text(t) => t,
            v => panic!("{a1}: {v:?}"),
        }
    }

    #[test]
    fn references_to_links_are_found_and_numbered_again() {
        let text = r#"[1]Sheet1!A1+'[2]My sheet'!B2+[3]!Name+Table1[Col]+"[4]x""#;
        let found: Vec<usize> = link_refs(text).into_iter().map(|(_, n)| n).collect();
        assert_eq!(found, [1, 2, 3]);
        assert_eq!(
            renumber(text, &|n| n + 1),
            r#"[2]Sheet1!A1+'[3]My sheet'!B2+[4]!Name+Table1[Col]+"[4]x""#
        );
        assert!(parse_linked("SUM([1]Sheet1!A1:A2)*2").is_ok());
    }

    #[test]
    fn formulas_that_use_other_workbooks_are_kept_and_shown_with_their_paths() {
        let dir = fixture("keep");
        let mut b = Book::open(&dir.join("links.xlsx")).unwrap();
        let d = dir.to_string_lossy().to_string();
        assert_eq!(
            b.link_sources(),
            [
                format!("{d}{}src.xlsx", std::path::MAIN_SEPARATOR),
                format!("{d}{}src2.xlsx", std::path::MAIN_SEPARATOR)
            ]
        );
        let sep = std::path::MAIN_SEPARATOR;
        assert_eq!(
            formula(&mut b, "A2"),
            format!("='{d}{sep}[src.xlsx]Sheet1'!A1*2+1")
        );
        assert_eq!(formula(&mut b, "A5"), "=Ext");
        assert_eq!((num(&mut b, "A2"), num(&mut b, "A5")), (21.0, 10.0));
        // Saved again, the formulas and the links stay.
        b.save(&dir.join("again.xlsx")).unwrap();
        let mut again = Book::open(&dir.join("again.xlsx")).unwrap();
        assert_eq!(
            formula(&mut again, "A3"),
            format!("=SUM('{d}{sep}[src.xlsx]Sheet1'!A1:A2)")
        );
        assert_eq!(again.link_sources().len(), 2);
        // A value written over a formula takes it away.
        again
            .set_values(0, RangeRef::parse("A1").unwrap(), &[vec![Val::Num(10.0)]])
            .unwrap();
        assert_eq!(formula(&mut again, "A1"), "10");
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn a_link_is_broken_as_excel_breaks_it() {
        let dir = fixture("break");
        let mut b = Book::open(&dir.join("links.xlsx")).unwrap();
        assert!(b.break_link("nope.xlsx").is_err());
        b.break_link("src.xlsx").unwrap();
        // Every formula that uses it is its value: through a name, an array formula, a formula
        // that uses another link too.
        for (a1, v) in [
            ("A1", "10"),
            ("A2", "21"),
            ("A5", "10"),
            ("A7", "41"),
            ("B2", "110"),
            ("C1", "10"),
            ("C2", "20"),
        ] {
            assert_eq!(formula(&mut b, a1), v, "{a1}");
        }
        assert_eq!(formula(&mut b, "A4"), "=A1+5");
        // The name that referred to it refers to #REF!, and the link goes; the other one is
        // the first now.
        assert_eq!(b.names()[0].2, "#REF!");
        assert_eq!(b.link_sources().len(), 1);
        let bytes = b.to_bytes().unwrap();
        let parts = link_parts(&bytes);
        assert_eq!(parts.len(), 1);
        assert_eq!(parts[0].target.as_deref(), Some("src2.xlsx"));
        let mut again = Book::open_bytes(&bytes).unwrap();
        assert_eq!(formula(&mut again, "B1"), "=[src2.xlsx]Sheet1!A1");
        // Changed to the other one and broken: the name keeps it (as Excel 2021 did).
        let mut b = Book::open(&dir.join("links.xlsx")).unwrap();
        b.change_link("src.xlsx", "src2.xlsx").unwrap();
        b.break_link("src2.xlsx").unwrap();
        assert_eq!(b.names()[0].2, "[1]Sheet1!$A$1");
        assert_eq!(b.link_sources().len(), 1);
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn a_link_is_changed_and_brought_up_to_date() {
        let dir = fixture("change");
        let d = dir.to_string_lossy().to_string();
        let sep = std::path::MAIN_SEPARATOR;
        // To a workbook it links to already: one link.
        let mut b = Book::open(&dir.join("links.xlsx")).unwrap();
        b.change_link("src.xlsx", "src2.xlsx").unwrap();
        assert_eq!(b.link_sources(), [format!("{d}{sep}src2.xlsx")]);
        for (a1, v) in [
            ("A1", 100.0),
            ("A2", 201.0),
            ("A3", 300.0),
            ("A4", 105.0),
            ("A5", 100.0),
            ("A6", 0.0),
            ("A7", 401.0),
            ("C2", 200.0),
        ] {
            assert_eq!(num(&mut b, a1), v, "{a1}");
        }
        // To a workbook that is not there: #REF!, and the link is the last one.
        let mut b = Book::open(&dir.join("links.xlsx")).unwrap();
        b.change_link("src.xlsx", "missing.xlsx").unwrap();
        assert_eq!(
            b.link_sources(),
            [
                format!("{d}{sep}src2.xlsx"),
                format!("{d}{sep}missing.xlsx")
            ]
        );
        assert_eq!(cell(&mut b, "A4", Read::Value2), Val::Err(2023));
        assert_eq!(num(&mut b, "B1"), 100.0);
        assert_eq!(
            formula(&mut b, "A1"),
            format!("='{d}{sep}[missing.xlsx]Sheet1'!A1")
        );
        assert_eq!(b.link_status("missing.xlsx"), Some(1));
        let bytes = b.to_bytes().unwrap();
        let parts = link_parts(&bytes);
        assert_eq!(parts[1].target.as_deref(), Some("missing.xlsx"));
        // Brought up to date from the workbook as it is now.
        let mut src = Book::open(&dir.join("src.xlsx")).unwrap();
        src.set_values(0, RangeRef::parse("A1").unwrap(), &[vec![Val::Num(11.0)]])
            .unwrap();
        src.save(&dir.join("src.xlsx")).unwrap();
        let mut b = Book::open(&dir.join("links.xlsx")).unwrap();
        assert_eq!(b.link_status("src.xlsx"), Some(3));
        b.update_link(Some("src.xlsx")).unwrap();
        for (a1, v) in [
            ("A1", 11.0),
            ("A2", 23.0),
            ("A4", 16.0),
            ("A5", 11.0),
            ("B2", 111.0),
            ("C1", 11.0),
        ] {
            assert_eq!(num(&mut b, a1), v, "{a1}");
        }
        assert_eq!(b.link_status("src.xlsx"), Some(0));
        // What the link's part keeps is what was read.
        let parts = link_parts(&b.to_bytes().unwrap());
        assert!(
            parts[0]
                .values
                .iter()
                .any(|(s, at, v)| *s == 0 && at.a1() == "A1" && *v == Value::Number(11.0))
        );
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// A formula that reads another workbook and calls a function of the program: `#BUSY!`
    /// when the link is read again, and worked out again when the function has run.
    #[test]
    fn formulas_of_links_call_the_programs_functions() {
        use serde_json::json;
        // (The functions of the tests of `js.rs`: one list for the process.)
        Book::set_user_functions(&["RasTestTwice".to_string(), "RasTestTick".to_string()]);
        let dir = fixture("udf");
        // A2 of the workbook calls the function with the cell of the other workbook.
        let file = dir.join("links.xlsx");
        let mut package = Package::open(std::fs::read(&file).unwrap()).unwrap();
        let part = "xl/worksheets/sheet1.xml";
        let (sheet, _) = package.read_text(part).unwrap().unwrap();
        let edited = sheet.replace(
            "<f>[1]Sheet1!A1*2+1</f>",
            "<f>RasTestTwice([1]Sheet1!A1)+2</f>",
        );
        assert_ne!(edited, sheet);
        let replace = BTreeMap::from([(part.to_string(), edited.into_bytes())]);
        std::fs::write(
            &file,
            package.rewrite(&replace, &HashSet::new(), &[]).unwrap(),
        )
        .unwrap();
        let mut b = Book::open(&file).unwrap();
        // (As it was saved, until the link is read again.)
        assert_eq!(num(&mut b, "A2"), 21.0);
        // The run time's part: twice the argument.
        let run = |b: &mut Book, method: &str, args: &[serde_json::Value]| {
            let mut asked = 0;
            let mut out = crate::js::call(b, method, args).unwrap();
            while let Some(calls) = out.get("$udf").and_then(|c| c.as_array()) {
                asked += calls.len();
                let results: Vec<serde_json::Value> = calls
                    .iter()
                    .map(|c| json!([c["id"], c["args"][0]["value"].as_f64().unwrap() * 2.0]))
                    .collect();
                out = crate::js::call(b, "udfResults", &[json!(results)]).unwrap();
            }
            asked
        };
        assert_eq!(run(&mut b, "updateLink", &[json!("src.xlsx")]), 1);
        assert_eq!(num(&mut b, "A2"), 22.0);
        // The other workbook has another value: the function is called with it.
        assert_eq!(
            run(
                &mut b,
                "changeLink",
                &[json!("src.xlsx"), json!("src2.xlsx")]
            ),
            1
        );
        assert_eq!(num(&mut b, "A2"), 202.0);
        // The same value again: the value kept.
        assert_eq!(run(&mut b, "updateLink", &[json!("src2.xlsx")]), 0);
        assert_eq!(num(&mut b, "A2"), 202.0);
        let _ = std::fs::remove_dir_all(&dir);
    }
}
