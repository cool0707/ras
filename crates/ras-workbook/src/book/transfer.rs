//! Sheets copied or moved to another workbook (`Worksheet.Copy` / `Move` with a sheet of
//! another workbook, or with none: into a new workbook; `Sheets(Array(...)).Copy` / `Move` for
//! several at once), and several sheets copied within the workbook, as Excel 2021 does it
//! (measured):
//!
//! - a copy keeps its name, or gets the next free `Name (2)`, `Name (3)`…; its references to
//!   itself, and to the sheets copied with it, refer to the copies;
//! - several sheets go in the order of the workbook (not of the array), one after the other;
//! - the names of the sheets come with them, and so do the names of the workbook that refer to
//!   them or that a formula of the workbook uses: one the other workbook has already as it is
//!   is left; one it has otherwise becomes the copy's own (local to it);
//! - a table whose name the other workbook has gets a name of its own, and the copies' formulas
//!   use it;
//! - input rules and conditional formats that refer to the other sheets are not copied.
//!
//! What refers back to the first workbook (a formula of the sheets, or a name they use, that
//! refers to its other sheets) is an external reference (`[src.xlsx]Sheet2!A1`): the formula
//! keeps its value, and the link (`[1]Sheet2!A1` in the file) keeps the values of the cells it
//! reads ([`LinkTo`]). For a move, the formulas and names left that refer to the sheets moved
//! refer to the workbook they went to in the same way. The values are those of when the sheets
//! were copied (Excel follows the other workbook while both are open). What refers to a table
//! of the other sheets or through sheets (`Sheet1:Sheet3!A1`), an array formula left that refers
//! to the sheets moved, and formulas that use links already need Excel
//! ([`Book::export_problem`]). A name of the workbook that would come with the sheets but refers
//! to other sheets, and that the sheets do not use, is left behind.

use std::collections::{HashMap, HashSet};
use std::io::Cursor;

use gridcraft_core::{CellRef, RangeRef, Value};
use gridcraft_formula::{Expr, SheetSel, same_name};
use gridcraft_xlsx_formulas::fmla;

use super::ext_links::{LinkData, LinkTo, link_refs};
use super::{Book, Result, coord, gm, set_result};

/// A name that comes with sheets copied: its name, the sheet it is local to (its place among
/// the sheets copied), its formula (as the engine writes it) and whether it is hidden.
struct NameOut {
    name: String,
    local: Option<usize>,
    formula: String,
    hidden: bool,
}

/// What a formula refers to.
#[derive(Default)]
struct Uses {
    /// Sheets other than the formula's own, by name.
    sheets: Vec<String>,
    /// References through sheets (`Sheet1:Sheet3!A1`): their first and last sheets.
    spans: Vec<(String, String)>,
    /// Names (lower case).
    names: HashSet<String>,
    /// Tables named (lower case).
    tables: HashSet<String>,
}

impl Uses {
    /// What `e` (a formula on, or a name of, the sheet `own`) refers to.
    fn add(&mut self, e: &Expr, own: &str) {
        e.walk(&mut |x| match x {
            Expr::Ref(r) => match &r.sheet {
                SheetSel::Named(n) if !same_name(n, own) => self.sheets.push(n.clone()),
                SheetSel::Span(a, b) => self.spans.push((a.clone(), b.clone())),
                _ => {}
            },
            Expr::Name(n) => {
                self.names.insert(n.to_lowercase());
            }
            Expr::Struct(s) if !s.table.is_empty() => {
                self.tables.insert(s.table.to_lowercase());
            }
            _ => {}
        });
    }

    fn of(text: &str, own: &str) -> Uses {
        let mut u = Uses::default();
        if let Ok(e) = gridcraft_formula::parse(text) {
            u.add(&e, own);
        }
        u
    }

    /// Whether `e` refers to one of the sheets `sheets` (lower-case names) or of `tables`
    /// (lower case).
    fn refers_to(e: &Expr, sheets: &HashSet<String>, tables: &HashSet<String>) -> bool {
        let mut hit = false;
        let named = |n: &str| sheets.contains(&n.to_lowercase());
        e.walk(&mut |x| match x {
            Expr::Ref(r) => match &r.sheet {
                SheetSel::Named(n) if named(n) => hit = true,
                SheetSel::Span(a, b) if named(a) || named(b) => hit = true,
                _ => {}
            },
            Expr::Struct(s) if tables.contains(&s.table.to_lowercase()) => hit = true,
            _ => {}
        });
        hit
    }

    /// The ranges `e` reads on the sheets `on` tells.
    fn reads(e: &Expr, on: &dyn Fn(&str) -> bool, out: &mut Vec<(String, RangeRef)>) {
        e.walk(&mut |x| {
            if let Expr::Ref(r) = x
                && let SheetSel::Named(n) = &r.sheet
                && on(n)
            {
                out.push((n.clone(), r.range()));
            }
        });
    }
}

/// Ranges of sheets read, by the sheets' names.
type Reads = Vec<(String, RangeRef)>;

/// A defined name Excel keeps for itself (`_xlnm.Print_Area`…).
fn builtin(name: &str) -> bool {
    name.to_ascii_lowercase().starts_with("_xlnm.")
}

/// Whether a formula as the file holds it refers to a sheet not among `members` (lower case).
fn file_formula_elsewhere(text: &str, members: &HashSet<String>) -> bool {
    let text = text.trim().trim_start_matches('=');
    if text.is_empty() {
        return false;
    }
    let u = Uses::of(&fmla::from_file(text), "");
    let out = |n: &String| !members.contains(&n.to_lowercase());
    u.sheets.iter().any(out) || u.spans.iter().any(|(a, b)| out(a) || out(b))
}

/// `e` with the tables renamed by `renamed` (lower-case old name → new name).
fn rename_tables(e: &mut Expr, renamed: &[(String, String)]) {
    match e {
        Expr::Struct(s) => {
            if let Some((_, new)) = renamed
                .iter()
                .find(|(old, _)| s.table.eq_ignore_ascii_case(old))
            {
                s.table = new.clone();
            }
        }
        Expr::Array(rows) => rows
            .iter_mut()
            .flatten()
            .for_each(|x| rename_tables(x, renamed)),
        Expr::Unary(_, x) | Expr::Paren(x) => rename_tables(x, renamed),
        Expr::Binary(_, a, b) => {
            rename_tables(a, renamed);
            rename_tables(b, renamed);
        }
        Expr::Call(_, args) => args.iter_mut().for_each(|x| rename_tables(x, renamed)),
        Expr::Invoke(f, args) => {
            rename_tables(f, renamed);
            args.iter_mut().for_each(|x| rename_tables(x, renamed));
        }
        _ => {}
    }
}

/// `e` with the sheets it refers to (also through sheets, and naming a sheet's own name:
/// `Sheet1!Rate`) called what `to` gives for their names (the others left).
fn resheet(e: Expr, to: &dyn Fn(&str) -> Option<String>) -> Expr {
    e.map(&mut |x| match x {
        Expr::Ref(mut r) => {
            match &mut r.sheet {
                SheetSel::Named(n) => {
                    if let Some(new) = to(n) {
                        *n = new;
                    }
                }
                SheetSel::Span(a, b) => {
                    if let Some(new) = to(a) {
                        *a = new;
                    }
                    if let Some(new) = to(b) {
                        *b = new;
                    }
                }
                SheetSel::Current => {}
            }
            Expr::Ref(r)
        }
        Expr::Name(n) => match n.rsplit_once('!') {
            Some((sheet, name)) => match to(sheet) {
                Some(new) => Expr::Name(format!("{new}!{name}")),
                None => Expr::Name(n),
            },
            None => Expr::Name(n),
        },
        other => other,
    })
}

/// A formula with its references to links written as Excel writes them: `'[1]Sheet2'!A1` is
/// `[1]Sheet2!A1` when the sheet's name needs no quotes.
fn unquote_links(text: &str) -> String {
    let b = text.as_bytes();
    let mut out = String::with_capacity(text.len());
    let mut last = 0;
    for (span, _) in link_refs(text) {
        if span.start == 0 || b[span.start - 1] != b'\'' {
            continue;
        }
        // The quote that ends the sheet ('' is a quote of the name).
        let mut i = span.end;
        let close = loop {
            match b.get(i) {
                Some(b'\'') if b.get(i + 1) == Some(&b'\'') => i += 2,
                Some(b'\'') => break Some(i),
                Some(_) => i += 1,
                None => break None,
            }
        };
        let Some(close) = close else { continue };
        let sheet = text[span.end..close].replace("''", "'");
        if b.get(close + 1) != Some(&b'!') || link_sheet_needs_quotes(&sheet) {
            continue;
        }
        out.push_str(&text[last..span.start - 1]);
        out.push_str(&text[span.start..span.end]);
        out.push_str(&sheet);
        last = close + 1;
    }
    out.push_str(&text[last..]);
    out
}

/// Whether a sheet of a link needs quotes (`'[1]My sheet'!A1`): after the `[n]`, a name like a
/// reference (`C`, `R1C1`, `A1`) does not.
fn link_sheet_needs_quotes(sheet: &str) -> bool {
    sheet.is_empty()
        || sheet.starts_with(|c: char| c.is_ascii_digit())
        || sheet
            .chars()
            .any(|c| !(c.is_alphanumeric() || c == '_' || c == '.'))
}

/// A formula as the file holds it with the sheets it refers to called what `to` gives (None
/// when it does not change).
fn file_resheet(text: &str, to: &dyn Fn(&str) -> Option<String>) -> Option<String> {
    let e = gridcraft_formula::parse(&fmla::from_file(text)).ok()?;
    let before = e.clone();
    let e = resheet(e, to);
    (e != before).then(|| unquote_links(&fmla::text_to_file(&gridcraft_formula::print(&e))))
}

/// The two sides of a formula compared: the same once written by the engine.
fn same_formula(a: &str, b: &str) -> bool {
    let norm = |t: &str| {
        gridcraft_formula::parse(t)
            .map(|e| gridcraft_formula::print(&e))
            .unwrap_or_else(|_| t.to_string())
    };
    norm(a).eq_ignore_ascii_case(&norm(b))
}

/// The sheets `sis` (places in a workbook) in the order of the workbook, each once.
fn in_order(sis: &[usize]) -> Vec<usize> {
    let mut v = sis.to_vec();
    v.sort_unstable();
    v.dedup();
    v
}

impl Book {
    /// The name a copy of the sheet `old` gets in this workbook, as Excel names it: `old`
    /// itself when it is free (`keep`), else `old (2)`, `old (3)`…
    pub(super) fn copy_name(&self, old: &str, keep: bool) -> String {
        self.copy_name_among(old, keep, &[])
    }

    /// `copy_name`, the names `taken` being taken too.
    fn copy_name_among(&self, old: &str, keep: bool, taken: &[String]) -> String {
        let free =
            |n: &str| self.model.sheet_index(n).is_none() && !taken.iter().any(|t| same_name(t, n));
        if keep && free(old) {
            return old.to_string();
        }
        (2..)
            .map(|i| {
                let suffix = format!(" ({i})");
                let base: String = old.chars().take(31 - suffix.chars().count()).collect();
                format!("{base}{suffix}")
            })
            .find(|n| free(n))
            .unwrap_or_default()
    }

    /// The tables of sheet `si` (their names, lower case).
    fn table_names(&self, si: usize) -> HashSet<String> {
        self.file
            .sheet(si)
            .map(|ws| {
                ws.tables()
                    .iter()
                    .flat_map(|t| [t.name().to_lowercase(), t.display_name().to_lowercase()])
                    .filter(|n| !n.is_empty())
                    .collect()
            })
            .unwrap_or_default()
    }

    /// The formulas of the cells of sheet `si`.
    fn formulas_of(&self, si: usize) -> Vec<Expr> {
        self.model
            .sheet(si)
            .map(|sh| {
                sh.cells
                    .iter()
                    .filter_map(|(_, c)| c.formula.as_ref()?.expr())
                    .collect()
            })
            .unwrap_or_default()
    }

    /// The name `name` as a formula on sheet `si` sees it: the sheet's own, else the workbook's.
    fn name_seen(&self, name: &str, si: usize) -> Option<&gridcraft_model::DefinedName> {
        let names = &self.model.names;
        names
            .iter()
            .find(|n| n.scope == Some(si) && same_name(&n.name, name))
            .or_else(|| {
                names
                    .iter()
                    .find(|n| n.scope.is_none() && same_name(&n.name, name))
            })
    }

    /// Whether a formula of sheet `si` uses a link to another workbook.
    fn uses_links(&self, si: usize) -> bool {
        self.kept_formulas()
            .iter()
            .any(|(s, _, t, _)| *s == si && !link_refs(t).is_empty())
    }

    /// The names that come with the sheets `sis` (in the order of the workbook) copied to
    /// another workbook as `news`, and the ranges of the other sheets they and the sheets' formulas
    /// read (by the sheets' names); or why it needs Excel. `link`: the number the link back to
    /// this workbook has there (None: an external reference needs Excel).
    fn export_names(
        &self,
        sis: &[usize],
        news: &[String],
        link: Option<usize>,
    ) -> std::result::Result<(Vec<NameOut>, Reads), String> {
        let olds: Vec<String> = sis
            .iter()
            .map(|&si| self.sheet_name(si).unwrap_or_default().to_string())
            .collect();
        let members: HashSet<String> = olds.iter().map(|n| n.to_lowercase()).collect();
        let shown = olds.join("`, `");
        let tables: HashSet<String> = sis.iter().flat_map(|&si| self.table_names(si)).collect();
        // (Said as what needs Excel: "… には Excel が必要です".)
        let external = |what: String| {
            ras_i18n::trf!(
                "{what}シート `{shown}` の、別のブックへのコピー・移動（Excel では元のブックへの外部参照になる）",
                "Copying or moving to another workbook the sheet `{shown}`, {what} (an external reference to the first workbook in Excel)"
            )
        };
        let outside =
            |n: &str| !members.contains(&n.to_lowercase()) && self.model.sheet_index(n).is_some();
        // What the uses of a formula or a name need.
        let check = |u: &Uses, by: Option<&str>| -> std::result::Result<(), String> {
            if let Some((a, b)) = u.spans.iter().find(|(a, b)| {
                !members.contains(&a.to_lowercase()) || !members.contains(&b.to_lowercase())
            }) {
                let s = format!("{a}:{b}");
                return Err(external(match by {
                    None => ras_i18n::trf!(
                        "ほかのシートをまたぐ参照（`{s}`）の数式のある",
                        "whose formulas refer through other sheets (`{s}`)"
                    ),
                    Some(d) => ras_i18n::trf!(
                        "ほかのシートをまたぐ参照（`{s}`）の名前 `{d}` を使う",
                        "which uses the name `{d}` that refers through other sheets (`{s}`)"
                    ),
                }));
            }
            if let Some(t) = u.tables.iter().find(|t| !tables.contains(*t)) {
                return Err(external(match by {
                    None => ras_i18n::trf!(
                        "ほかのシートのテーブル（`{t}`）を参照する数式のある",
                        "whose formulas refer to a table of another sheet (`{t}`)"
                    ),
                    Some(d) => ras_i18n::trf!(
                        "ほかのシートのテーブル（`{t}`）を参照する名前 `{d}` を使う",
                        "which uses the name `{d}` that refers to a table of another sheet (`{t}`)"
                    ),
                }));
            }
            if link.is_none()
                && let Some(s) = u.sheets.iter().find(|s| outside(s))
            {
                return Err(external(match by {
                    None => ras_i18n::trf!(
                        "ほかのシート（`{s}`）を参照する数式のある",
                        "whose formulas refer to another sheet (`{s}`)"
                    ),
                    Some(d) => ras_i18n::trf!(
                        "ほかのシート（`{s}`）を参照する名前 `{d}` を使う",
                        "which uses the name `{d}` that refers to another sheet (`{s}`)"
                    ),
                }));
            }
            Ok(())
        };
        let mut reads: Vec<(String, RangeRef)> = Vec::new();
        let mut used: HashSet<String> = HashSet::new();
        for (&si, own) in sis.iter().zip(&olds) {
            if self.uses_links(si) {
                return Err(external(
                    ras_i18n::tr!(
                        "ほかのブックを参照する数式のある",
                        "whose formulas refer to other workbooks"
                    )
                    .to_string(),
                ));
            }
            // The formulas of the sheet.
            let mut uses = Uses::default();
            for e in self.formulas_of(si) {
                uses.add(&e, own);
                Uses::reads(&e, &outside, &mut reads);
            }
            check(&uses, None)?;
            // The names it uses, and those they use.
            let mut seen: HashSet<String> = HashSet::new();
            let mut queue: Vec<String> = uses.names.into_iter().collect();
            while let Some(n) = queue.pop() {
                if !seen.insert(n.clone()) {
                    continue;
                }
                let Some(d) = self.name_seen(&n, si) else {
                    continue;
                };
                let u = Uses::of(&d.formula, "");
                check(&u, Some(&d.name))?;
                queue.extend(u.names);
            }
            used.extend(seen);
        }
        // The names some formula of the workbook uses.
        let mut anywhere: HashSet<String> = HashSet::new();
        for s in 0..self.sheet_count() {
            for e in self.formulas_of(s) {
                let mut u = Uses::default();
                u.add(&e, "");
                anywhere.extend(u.names);
            }
        }
        for d in &self.model.names {
            anywhere.extend(Uses::of(&d.formula, "").names);
        }
        let renamed: HashMap<String, String> = olds
            .iter()
            .zip(news)
            .map(|(o, n)| (o.to_lowercase(), n.clone()))
            .collect();
        let to = |n: &str| match renamed.get(&n.to_lowercase()) {
            Some(new) => Some(new.clone()),
            None => match link {
                Some(k) if outside(n) => Some(format!("[{k}]{n}")),
                _ => None,
            },
        };
        let mut out = Vec::new();
        for d in &self.model.names {
            let local = match d.scope {
                Some(s) => match sis.iter().position(|&x| x == s) {
                    Some(k) => Some(k),
                    None => continue,
                },
                None => None,
            };
            let e = gridcraft_formula::parse(&d.formula).ok();
            let lower = d.name.to_lowercase();
            if local.is_none()
                && !anywhere.contains(&lower)
                && !e
                    .as_ref()
                    .is_some_and(|e| Uses::refers_to(e, &members, &tables))
            {
                continue;
            }
            // One that refers to other sheets comes as an external reference when the sheets
            // use it; else it stays behind.
            let u = Uses::of(&d.formula, "");
            let elsewhere = u.sheets.iter().any(|s| outside(s))
                || u.spans.iter().any(|(a, b)| outside(a) || outside(b));
            if elsewhere && (link.is_none() || !used.contains(&lower)) {
                continue;
            }
            let formula = match e {
                Some(e) => {
                    if elsewhere {
                        Uses::reads(&e, &outside, &mut reads);
                    }
                    gridcraft_formula::print(&resheet(e, &to))
                }
                None => d.formula.clone(),
            };
            out.push(NameOut {
                name: d.name.clone(),
                local,
                formula,
                hidden: d.hidden,
            });
        }
        Ok((out, reads))
    }

    /// What a link to this workbook keeps of it for the ranges `reads` (by the sheets' names):
    /// its sheets, and the values of the cells of those ranges that are not empty.
    fn link_data(&self, reads: &[(String, RangeRef)], names: &[String]) -> LinkData {
        let mut seen: HashSet<(usize, CellRef)> = HashSet::new();
        let mut values = Vec::new();
        for (sheet, r) in reads {
            let Some(si) = self.model.sheet_index(sheet) else {
                continue;
            };
            let Some(k) = names.iter().position(|n| same_name(n, sheet)) else {
                continue;
            };
            let Some(sh) = self.model.sheet(si) else {
                continue;
            };
            for (at, c) in sh.cells.iter() {
                if r.contains(at) && c.value != Value::Empty && seen.insert((k, at)) {
                    values.push((k, at, c.value.clone()));
                }
            }
        }
        LinkData {
            sheets: names.to_vec(),
            values,
        }
    }

    /// Why sheet `si` cannot be copied (moved, `moving`) to another workbook without Excel and
    /// without external references (see the module), or None when it can.
    pub fn export_problem(&mut self, si: usize, moving: bool) -> Result<Option<String>> {
        self.export_problems(&[si], moving, false)
    }

    /// Why the sheets `sis` cannot be copied (moved, `moving`) to another workbook without
    /// Excel (see the module), or None when they can; `linked`: what refers to other sheets
    /// becomes an external reference (else it needs Excel).
    pub fn export_problems(
        &mut self,
        sis: &[usize],
        moving: bool,
        linked: bool,
    ) -> Result<Option<String>> {
        let sis = in_order(sis);
        for &si in &sis {
            self.check_sheet(si)?;
        }
        let olds: Vec<String> = sis
            .iter()
            .map(|&si| self.sheet_name(si).unwrap_or_default().to_string())
            .collect();
        if let Err(why) = self.export_names(&sis, &olds, linked.then_some(1)) {
            return Ok(Some(why));
        }
        if !moving {
            return Ok(None);
        }
        // What stays refers to the sheets moved: an external reference then.
        let members: HashSet<String> = olds.iter().map(|n| n.to_lowercase()).collect();
        let tables: HashSet<String> = sis.iter().flat_map(|&si| self.table_names(si)).collect();
        let shown = olds.join("`, `");
        let left = ras_i18n::trf!(
            "ほかのシートの数式や名前が参照しているシート `{shown}` の、別のブックへの移動（Excel では移動先への外部参照になる）",
            "Moving to another workbook the sheet `{shown}`, which formulas of other sheets or names refer to (external references to where it goes in Excel)"
        );
        // Without links, any reference; with them, those to its tables, through sheets, and of
        // array formulas.
        let hard = |e: &Expr, array: bool| {
            if !linked || array {
                return Uses::refers_to(e, &members, &tables);
            }
            let mut u = Uses::default();
            u.add(e, "");
            let named = |n: &String| members.contains(&n.to_lowercase());
            Uses::refers_to(e, &HashSet::new(), &tables)
                || u.spans.iter().any(|(a, b)| named(a) || named(b))
        };
        for s in (0..self.sheet_count()).filter(|s| !sis.contains(s)) {
            let Some(sh) = self.model.sheet(s) else {
                continue;
            };
            for (_, c) in sh.cells.iter() {
                let Some(f) = c.formula.as_ref() else {
                    continue;
                };
                if f.expr().is_some_and(|e| hard(&e, f.array.is_some())) {
                    return Ok(Some(left));
                }
            }
        }
        let named = self.model.names.iter().any(|d| {
            !d.scope.is_some_and(|s| sis.contains(&s))
                && gridcraft_formula::parse(&d.formula).is_ok_and(|e| hard(&e, false))
        });
        Ok(named.then_some(left))
    }

    /// Sheet `si` of the workbook whose file is `data` copied into this one before position
    /// `at` (see the module); `alone`: in place of all the sheets this workbook has (a new
    /// workbook made of the copy, with the theme of the first). Returns where it is.
    pub fn import_sheet(
        &mut self,
        data: &[u8],
        si: usize,
        at: usize,
        alone: bool,
    ) -> Result<usize> {
        self.import_sheets(data, &[si], at, alone, None)
    }

    /// The sheets `sis` of the workbook whose file is `data` copied into this one before position
    /// `at`, in the order of their workbook (see the module); `alone`: in place of all the
    /// sheets this workbook has (a new workbook made of the copies, with the theme of the
    /// first). `link`: that workbook, which what the sheets refer to outside them is an
    /// external reference to (None: those need Excel). Returns where the first is.
    pub fn import_sheets(
        &mut self,
        data: &[u8],
        sis: &[usize],
        at: usize,
        alone: bool,
        link: Option<&LinkTo>,
    ) -> Result<usize> {
        let open_err = |e: umya_spreadsheet::XlsxError| {
            ras_i18n::trf!(
                "ブックを開けません（{e}）",
                "Cannot open the workbook ({e})"
            )
        };
        let from = Book::open_bytes_as(data, false)?;
        let sis = in_order(sis);
        for &si in &sis {
            from.check_sheet(si)?;
        }
        let olds: Vec<String> = sis
            .iter()
            .map(|&si| from.sheet_name(si).unwrap_or_default().to_string())
            .collect();
        let mut news: Vec<String> = Vec::new();
        for old in &olds {
            let new = if alone {
                old.clone()
            } else {
                self.copy_name_among(old, true, &news)
            };
            news.push(new);
        }
        let number = link.map(|l| self.link_number(l).0);
        let (names, reads) = from.export_names(&sis, &news, number)?;
        let all: Vec<String> = (0..from.sheet_count())
            .map(|i| from.sheet_name(i).unwrap_or_default().to_string())
            .collect();
        let linked = (!reads.is_empty()).then(|| from.link_data(&reads, &all));
        let members: HashSet<String> = olds.iter().map(|n| n.to_lowercase()).collect();
        let renamed: HashMap<String, String> = olds
            .iter()
            .zip(&news)
            .map(|(o, n)| (o.to_lowercase(), n.clone()))
            .collect();
        let to = |n: &str| match renamed.get(&n.to_lowercase()) {
            Some(new) if new != n => Some(new.clone()),
            Some(_) => None,
            None => match number {
                Some(k) if from.model.sheet_index(n).is_some() => Some(format!("[{k}]{n}")),
                _ => None,
            },
        };

        // The sheets as the file has them, their references to themselves and to each other
        // made the copies', those to the other sheets the link's.
        let mut src = umya_spreadsheet::reader::xlsx::read_reader(Cursor::new(data), true)
            .map_err(open_err)?;
        src.read_sheet_collection();
        let mut sheets = Vec::new();
        for (j, &si) in sis.iter().enumerate() {
            let mut ws = src
                .sheet_collection()
                .get(si)
                .cloned()
                .ok_or_else(|| "sheet".to_string())?;
            let kept: Vec<umya_spreadsheet::DefinedName> = src
                .defined_names()
                .iter()
                .filter(|d| {
                    builtin(d.name()) && d.has_local_sheet_id() && d.local_sheet_id() as usize == si
                })
                .cloned()
                .collect();
            ws.defined_names_mut()
                .retain(|d| builtin(d.name()) && d.has_local_sheet_id());
            for d in kept {
                if !ws
                    .defined_names()
                    .iter()
                    .any(|x| x.name().eq_ignore_ascii_case(d.name()))
                {
                    ws.defined_names_mut().push(d);
                }
            }
            // Input rules and conditional formats that refer to the other sheets are left behind.
            if let Some(v) = ws.data_validations_mut() {
                v.data_validation_list_mut().retain(|d| {
                    !file_formula_elsewhere(d.formula1(), &members)
                        && !file_formula_elsewhere(d.formula2(), &members)
                });
                if v.data_validation_list().is_empty() {
                    ws.remove_data_validations();
                }
            }
            if let Some(v) = ws.data_validations_2010_mut() {
                v.data_validation_list_mut().retain(|d| {
                    let f1 = d
                        .formula1()
                        .map(|f| f.value().formula())
                        .unwrap_or_default();
                    let f2 = d
                        .formula2()
                        .map(|f| f.value().formula())
                        .unwrap_or_default();
                    !file_formula_elsewhere(&f1, &members) && !file_formula_elsewhere(&f2, &members)
                });
                if v.data_validation_list().is_empty() {
                    ws.remove_data_validations_2010();
                }
            }
            let keep_rules = |list: &[umya_spreadsheet::ConditionalFormatting]| {
                list.iter()
                    .cloned()
                    .filter_map(|mut cf| {
                        cf.conditional_collection_mut().retain(|r| {
                            !r.formula_collection()
                                .iter()
                                .any(|f| file_formula_elsewhere(&f.address_str(), &members))
                        });
                        (!cf.conditional_collection().is_empty()).then_some(cf)
                    })
                    .collect::<Vec<_>>()
            };
            let cf = keep_rules(ws.conditional_formatting_collection());
            ws.set_conditional_formatting_collection(cf);
            let cf = keep_rules(ws.conditional_formatting_2010_collection());
            ws.set_conditional_formatting_2010_collection(cf);
            ws.rewrite_formulas(&mut |_, text| file_resheet(text, &to));
            if news[j] != olds[j] {
                let mut tmp = umya_spreadsheet::new_file_empty_worksheet();
                tmp.add_sheet(ws).map_err(|e| e.to_string())?;
                tmp.set_sheet_name(0, news[j].clone())
                    .map_err(|e| e.to_string())?;
                ws = tmp.sheet_collection()[0].clone();
            }
            for v in ws.sheet_views_mut().sheet_view_list_mut() {
                v.set_tab_selected(false);
            }
            sheets.push(ws);
        }

        // This workbook, as its file has it.
        let manual = self.manual;
        let folder = self.links.folder().map(str::to_string);
        let bytes = self.to_bytes()?;
        let mut dst = umya_spreadsheet::reader::xlsx::read_reader(Cursor::new(&bytes[..]), true)
            .map_err(open_err)?;
        dst.read_sheet_collection();
        if alone {
            dst.set_theme(src.theme().clone());
            // The sheet the new workbook was made with goes (after the copies are in).
            dst.sheet_collection_mut()[0].set_name("\u{1}");
        }
        let at = if alone {
            0
        } else {
            at.min(dst.sheet_collection().len())
        };
        // Tables have names of their own in a workbook.
        let mut taken: HashSet<String> = if alone {
            HashSet::new()
        } else {
            dst.sheet_collection()
                .iter()
                .flat_map(|s| {
                    s.tables()
                        .iter()
                        .flat_map(|t| [t.name().to_lowercase(), t.display_name().to_lowercase()])
                })
                .collect()
        };
        let mut renamed_tables: Vec<(String, String)> = Vec::new();
        for ws in &mut sheets {
            for table in ws.tables_mut() {
                let base = if table.display_name().is_empty() {
                    table.name().to_string()
                } else {
                    table.display_name().to_string()
                };
                if !taken.contains(&base.to_lowercase()) {
                    taken.insert(base.to_lowercase());
                    continue;
                }
                let new = (2..)
                    .map(|n| format!("{base}_{n}"))
                    .find(|n| !taken.contains(&n.to_lowercase()))
                    .unwrap_or_default();
                taken.insert(new.to_lowercase());
                table.set_name(&new);
                table.set_display_name(&new);
                renamed_tables.push((base, new));
            }
        }
        for (j, mut ws) in sheets.into_iter().enumerate() {
            if !renamed_tables.is_empty() {
                ws.rewrite_formulas(&mut |_, text| {
                    let mut e = gridcraft_formula::parse(&fmla::from_file(text)).ok()?;
                    let before = e.clone();
                    rename_tables(&mut e, &renamed_tables);
                    (e != before)
                        .then(|| unquote_links(&fmla::text_to_file(&gridcraft_formula::print(&e))))
                });
            }
            let code = {
                let used: HashSet<String> = dst
                    .sheet_collection()
                    .iter()
                    .filter(|s| !(alone && s.name() == "\u{1}"))
                    .filter_map(|s| s.code_name().map(str::to_lowercase))
                    .collect();
                (1..)
                    .map(|i| format!("Sheet{i}"))
                    .find(|n| !used.contains(&n.to_lowercase()))
                    .unwrap_or_default()
            };
            ws.set_code_name(code);
            let place = at + j;
            for d in ws.defined_names_mut() {
                d.set_local_sheet_id(place as u32);
            }
            // In its place; the names local to the sheets after it follow them.
            let shift = |d: &mut umya_spreadsheet::DefinedName| {
                if d.has_local_sheet_id() && d.local_sheet_id() as usize >= place {
                    d.set_local_sheet_id(d.local_sheet_id() + 1);
                }
            };
            dst.defined_names_mut().iter_mut().for_each(shift);
            for s in dst.sheet_collection_mut() {
                s.defined_names_mut().iter_mut().for_each(shift);
            }
            dst.add_sheet(ws).map_err(|e| e.to_string())?;
            let last = dst.sheet_collection().len() - 1;
            dst.sheet_collection_mut()[place..=last].rotate_right(1);
        }
        if alone {
            dst.remove_sheet(news.len()).map_err(|e| e.to_string())?;
        }
        // The names.
        for n in names {
            let text = unquote_links(&fmla::text_to_file(&n.formula));
            let scope = match n.local {
                Some(k) => Some(news[k].as_str()),
                None => match dst.defined_name(&n.name, None) {
                    // It has it as it is.
                    Some(d) if same_formula(&fmla::from_file(&d.address()), &n.formula) => continue,
                    // It has another: the copies' own (the first one's).
                    Some(_) => Some(news[0].as_str()),
                    None => None,
                },
            };
            if dst.defined_name(&n.name, scope).is_some() {
                continue;
            }
            if let Ok(d) = dst.add_defined_name(&n.name, &text, scope) {
                d.set_hidden(n.hidden);
            }
        }

        let mut out = Vec::new();
        umya_spreadsheet::writer::xlsx::write_writer(&dst, &mut out).map_err(|e| {
            ras_i18n::trf!(
                "シートをコピーできません（{e}）",
                "Cannot copy the sheet ({e})"
            )
        })?;
        let mut book = Book::open_bytes_as(&out, false)?;
        book.manual = manual;
        book.rebuild = true;
        if let Some(f) = folder {
            book.set_folder(&f);
        }
        *self = book;
        if let (Some(l), Some(d)) = (link, linked) {
            self.add_link(l, d);
        }
        if !manual {
            self.recalculate();
        }
        Ok(at)
    }

    /// Sheet `si` taken out of the workbook after it was moved to another (`Worksheet.Move`):
    /// its own names go with it.
    pub fn remove_moved_sheet(&mut self, si: usize) -> Result<()> {
        self.remove_moved_sheets(&[si], None, &[], &[])
    }

    /// The sheets `sis` taken out of the workbook after they were moved to another
    /// (`Worksheet.Move`, `Sheets(Array(...)).Move`): their own names go with them. `to`: the
    /// workbook they went to, with its sheets (`sheets`) and their names there (`news`, in the
    /// order of `sis` in this workbook): the formulas and names left that refer to them refer to
    /// it (else they are `#REF!`).
    pub fn remove_moved_sheets(
        &mut self,
        sis: &[usize],
        to: Option<&LinkTo>,
        sheets: &[String],
        news: &[String],
    ) -> Result<()> {
        let sis = in_order(sis);
        for &si in &sis {
            self.check_sheet(si)?;
        }
        if let Some(to) = to {
            self.link_left(&sis, to, sheets, news);
        }
        for &si in sis.iter().rev() {
            self.model.names.retain(|n| n.scope != Some(si));
            self.delete_sheet(si)?;
        }
        Ok(())
    }

    /// The formulas and names left that refer to the sheets `sis` (in order) made external
    /// references to the workbook `to` they went to (see `remove_moved_sheets`): a formula
    /// keeps its value (the engine keeps it by that), the file the formula.
    fn link_left(&mut self, sis: &[usize], to: &LinkTo, sheets: &[String], news: &[String]) {
        self.flush();
        self.store();
        let (m, _) = self.link_number(to);
        let moved: HashMap<String, String> = sis
            .iter()
            .zip(news)
            .map(|(&si, n)| {
                (
                    self.sheet_name(si).unwrap_or_default().to_lowercase(),
                    n.clone(),
                )
            })
            .collect();
        let to_link = |n: &str| {
            moved
                .get(&n.to_lowercase())
                .map(|new| format!("[{m}]{new}"))
        };
        let is_moved = |n: &str| moved.contains_key(&n.to_lowercase());
        let mut reads: Vec<(String, RangeRef)> = Vec::new();
        let mut cells: Vec<(usize, CellRef, String, Value)> = Vec::new();
        for s in (0..self.sheet_count()).filter(|s| !sis.contains(s)) {
            let Some(sh) = self.model.sheet(s) else {
                continue;
            };
            for (at, c) in sh.cells.iter() {
                let Some(f) = c.formula.as_ref() else {
                    continue;
                };
                if f.array.is_some() {
                    continue;
                }
                let Some(e) = f.expr() else { continue };
                let before = e.clone();
                let e = resheet(e, &to_link);
                if e == before {
                    continue;
                }
                Uses::reads(&before, &is_moved, &mut reads);
                let text = unquote_links(&fmla::to_file(&gm::Formula::from_expr(e)));
                cells.push((s, at, text, c.value.clone()));
            }
        }
        let mut names_changed = false;
        for i in 0..self.model.names.len() {
            let d = &self.model.names[i];
            if d.scope.is_some_and(|s| sis.contains(&s)) {
                continue;
            }
            let Ok(e) = gridcraft_formula::parse(&d.formula) else {
                continue;
            };
            let before = e.clone();
            let e = resheet(e, &to_link);
            if e == before {
                continue;
            }
            Uses::reads(&before, &is_moved, &mut reads);
            self.model.names[i].formula = gridcraft_formula::print(&e);
            names_changed = true;
        }
        if cells.is_empty() && !names_changed {
            return;
        }
        // The values the link keeps: those of the cells of the sheets moved, by their names there.
        let mut data = LinkData {
            sheets: sheets.to_vec(),
            values: Vec::new(),
        };
        let renamed: Vec<(String, RangeRef)> = reads
            .into_iter()
            .filter_map(|(n, r)| Some((moved.get(&n.to_lowercase())?.clone(), r)))
            .collect();
        let mut seen: HashSet<(usize, CellRef)> = HashSet::new();
        for (&si, new) in sis.iter().zip(news) {
            let Some(k) = sheets.iter().position(|n| same_name(n, new)) else {
                continue;
            };
            let Some(sh) = self.model.sheet(si) else {
                continue;
            };
            for (at, c) in sh.cells.iter() {
                if c.value != Value::Empty
                    && renamed
                        .iter()
                        .any(|(n, r)| same_name(n, new) && r.contains(at))
                    && seen.insert((k, at))
                {
                    data.values.push((k, at, c.value.clone()));
                }
            }
        }
        self.add_link(to, data);
        for (s, at, text, value) in cells {
            if let Some(sh) = self.model.sheet_mut(s) {
                let style = sh.style_id(at);
                sh.set_cell(
                    at,
                    gm::Cell {
                        value: value.clone(),
                        formula: None,
                        style,
                        py: None,
                    },
                );
            }
            if let Ok(ws) = self.file.sheet_mut(s) {
                let c = ws.cell_mut(coord(at));
                c.set_formula(text);
                set_result(c, &value);
            }
        }
        self.names = super::Names::default();
        self.rebuild = true;
    }

    /// Several sheets `sis` copied within the workbook before position `at`, in the order of
    /// the workbook (`Sheets(Array(...)).Copy`): their references to each other refer to the
    /// copies. Returns where the copies are.
    pub fn copy_sheets(&mut self, sis: &[usize], at: usize) -> Result<Vec<usize>> {
        let sis = in_order(sis);
        for &si in &sis {
            self.check_sheet(si)?;
        }
        let at = at.min(self.sheet_count());
        let olds: Vec<String> = sis
            .iter()
            .map(|&si| self.sheet_name(si).unwrap_or_default().to_string())
            .collect();
        let mut placed = Vec::new();
        for (j, &si) in sis.iter().enumerate() {
            // (The copies before it moved it on.)
            let now = if si >= at { si + j } else { si };
            placed.push(self.copy_sheet(now, at + j)?);
        }
        let renamed: HashMap<String, String> = olds
            .iter()
            .zip(&placed)
            .map(|(o, &i)| {
                (
                    o.to_lowercase(),
                    self.sheet_name(i).unwrap_or_default().to_string(),
                )
            })
            .collect();
        let to = |n: &str| renamed.get(&n.to_lowercase()).cloned();
        let copies = placed.clone();
        self.rewrite_formulas_in(|scope, e| match scope {
            Some(s) if copies.contains(&s) => resheet(e, &to),
            _ => e,
        });
        Ok(placed)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn links_are_written_as_excel_writes_them() {
        assert_eq!(unquote_links("'[1]C'!A1*2"), "[1]C!A1*2");
        assert_eq!(unquote_links("SUM('[1]C'!A1:A2)"), "SUM([1]C!A1:A2)");
        assert_eq!(unquote_links("'[2]My sheet'!A1"), "'[2]My sheet'!A1");
        assert_eq!(unquote_links("'[1]It''s'!A1"), "'[1]It''s'!A1");
        assert_eq!(unquote_links("'[1]2024'!A1"), "'[1]2024'!A1");
        assert_eq!(unquote_links("\"'[1]C'!A1\"&B1"), "\"'[1]C'!A1\"&B1");
    }
}
