//! A sheet copied or moved to another workbook (`Worksheet.Copy` / `Move` with a sheet of
//! another workbook, or with none: into a new workbook), as Excel 2021 does it (measured):
//!
//! - the copy keeps its name, or gets the next free `Name (2)`, `Name (3)`…; its references to
//!   itself refer to the copy;
//! - the names of the sheet come with it, and so do the names of the workbook that refer to the
//!   sheet or that a formula of the workbook uses: one the other workbook has already as it is
//!   is left; one it has otherwise becomes the copy's own (local to it);
//! - a table whose name the other workbook has gets a name of its own, and the copy's formulas
//!   use it;
//! - input rules and conditional formats that refer to other sheets are not copied.
//!
//! What would refer back to the first workbook (a formula of the sheet, or a name it uses, that
//! refers to its other sheets or their tables; for a move, what refers to the sheet moved) is an
//! external reference in Excel (`[Book1]Sheet2!A1`), which the stand-in does not make: those
//! need Excel ([`Book::export_problem`]). A name of the workbook that would come with the sheet
//! but refers to other sheets, and that the sheet does not use, is left behind.

use std::collections::HashSet;
use std::io::Cursor;

use gridcraft_formula::{Expr, SheetSel, same_name};
use gridcraft_xlsx_formulas::fmla;

use super::{Book, Result};

/// A name that comes with a sheet copied: its name, whether it is the sheet's own (local),
/// its formula (as the engine writes it) and whether it is hidden.
struct NameOut {
    name: String,
    local: bool,
    formula: String,
    hidden: bool,
}

/// What a formula refers to.
#[derive(Default)]
struct Uses {
    /// Sheets other than the formula's own, by name.
    sheets: Vec<String>,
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
                SheetSel::Span(a, b) => {
                    self.sheets.push(a.clone());
                    self.sheets.push(b.clone());
                }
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

    /// Whether `e` refers to the sheet `sheet` (by name) or to one of `tables` (lower case).
    fn refers_to(e: &Expr, sheet: &str, tables: &HashSet<String>) -> bool {
        let mut hit = false;
        e.walk(&mut |x| match x {
            Expr::Ref(r) => match &r.sheet {
                SheetSel::Named(n) if same_name(n, sheet) => hit = true,
                SheetSel::Span(a, b) if same_name(a, sheet) || same_name(b, sheet) => hit = true,
                _ => {}
            },
            Expr::Struct(s) if tables.contains(&s.table.to_lowercase()) => hit = true,
            _ => {}
        });
        hit
    }
}

/// A defined name Excel keeps for itself (`_xlnm.Print_Area`…).
fn builtin(name: &str) -> bool {
    name.to_ascii_lowercase().starts_with("_xlnm.")
}

/// Whether a formula as the file holds it refers to a sheet other than `own`.
fn file_formula_elsewhere(text: &str, own: &str) -> bool {
    let text = text.trim().trim_start_matches('=');
    !text.is_empty() && !Uses::of(&fmla::from_file(text), own).sheets.is_empty()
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

/// The two sides of a formula compared: the same once written by the engine.
fn same_formula(a: &str, b: &str) -> bool {
    let norm = |t: &str| {
        gridcraft_formula::parse(t)
            .map(|e| gridcraft_formula::print(&e))
            .unwrap_or_else(|_| t.to_string())
    };
    norm(a).eq_ignore_ascii_case(&norm(b))
}

impl Book {
    /// The name a copy of the sheet `old` gets in this workbook, as Excel names it: `old`
    /// itself when it is free (`keep`), else `old (2)`, `old (3)`…
    pub(super) fn copy_name(&self, old: &str, keep: bool) -> String {
        if keep && self.model.sheet_index(old).is_none() {
            return old.to_string();
        }
        (2..)
            .map(|i| {
                let suffix = format!(" ({i})");
                let base: String = old.chars().take(31 - suffix.chars().count()).collect();
                format!("{base}{suffix}")
            })
            .find(|n| self.model.sheet_index(n).is_none())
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

    /// The names that come with sheet `si` copied to another workbook as `new` (see the
    /// module), or why it needs Excel.
    fn export_names(&self, si: usize, new: &str) -> std::result::Result<Vec<NameOut>, String> {
        let own = self.sheet_name(si).unwrap_or_default().to_string();
        let tables = self.table_names(si);
        // (Said as what needs Excel: "… には Excel が必要です".)
        let external = |what: String| {
            ras_i18n::trf!(
                "{what}シート `{own}` の、別のブックへのコピー・移動（Excel では元のブックへの外部参照になる）",
                "Copying or moving to another workbook the sheet `{own}`, {what} (an external reference to the first workbook in Excel)"
            )
        };
        // The formulas of the sheet.
        let mut uses = Uses::default();
        for e in self.formulas_of(si) {
            uses.add(&e, &own);
        }
        if let Some(s) = uses.sheets.first() {
            return Err(external(ras_i18n::trf!(
                "ほかのシート（`{s}`）を参照する数式のある",
                "whose formulas refer to another sheet (`{s}`)"
            )));
        }
        if let Some(t) = uses.tables.iter().find(|t| !tables.contains(*t)) {
            return Err(external(ras_i18n::trf!(
                "ほかのシートのテーブル（`{t}`）を参照する数式のある",
                "whose formulas refer to a table of another sheet (`{t}`)"
            )));
        }
        // The names it uses, and those they use.
        let mut used: HashSet<String> = HashSet::new();
        let mut queue: Vec<String> = uses.names.into_iter().collect();
        while let Some(n) = queue.pop() {
            if !used.insert(n.clone()) {
                continue;
            }
            let Some(d) = self.name_seen(&n, si) else {
                continue;
            };
            let u = Uses::of(&d.formula, &own);
            if let Some(s) = u.sheets.first() {
                return Err(external(ras_i18n::trf!(
                    "ほかのシート（`{s}`）を参照する名前 `{}` を使う",
                    "which uses the name `{}` that refers to another sheet (`{s}`)",
                    d.name
                )));
            }
            if let Some(t) = u.tables.iter().find(|t| !tables.contains(*t)) {
                return Err(external(ras_i18n::trf!(
                    "ほかのシートのテーブル（`{t}`）を参照する名前 `{}` を使う",
                    "which uses the name `{}` that refers to a table of another sheet (`{t}`)",
                    d.name
                )));
            }
            queue.extend(u.names);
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
        let mut out = Vec::new();
        for d in &self.model.names {
            let local = match d.scope {
                Some(s) if s == si => true,
                None => false,
                _ => continue,
            };
            let e = gridcraft_formula::parse(&d.formula).ok();
            let lower = d.name.to_lowercase();
            if !local
                && !anywhere.contains(&lower)
                && !e
                    .as_ref()
                    .is_some_and(|e| Uses::refers_to(e, &own, &tables))
            {
                continue;
            }
            // One that refers to other sheets stays behind (the sheet does not use it).
            if !Uses::of(&d.formula, &own).sheets.is_empty() {
                continue;
            }
            let formula = match e {
                Some(e) if !same_name(&own, new) => {
                    gridcraft_formula::print(&gridcraft_formula::adjust::rename_sheet(e, &own, new))
                }
                _ => d.formula.clone(),
            };
            out.push(NameOut {
                name: d.name.clone(),
                local,
                formula,
                hidden: d.hidden,
            });
        }
        Ok(out)
    }

    /// Why sheet `si` cannot be copied (moved, `moving`) to another workbook without Excel (see
    /// the module), or None when it can.
    pub fn export_problem(&mut self, si: usize, moving: bool) -> Result<Option<String>> {
        self.check_sheet(si)?;
        let own = self.sheet_name(si).unwrap_or_default().to_string();
        if let Err(why) = self.export_names(si, &own) {
            return Ok(Some(why));
        }
        if !moving {
            return Ok(None);
        }
        // What stays refers to the sheet moved: an external reference then.
        let tables = self.table_names(si);
        let left = ras_i18n::trf!(
            "ほかのシートの数式や名前が参照しているシート `{own}` の、別のブックへの移動（Excel では移動先への外部参照になる）",
            "Moving to another workbook the sheet `{own}`, which formulas of other sheets or names refer to (external references to where it goes in Excel)"
        );
        for s in (0..self.sheet_count()).filter(|&s| s != si) {
            if self
                .formulas_of(s)
                .iter()
                .any(|e| Uses::refers_to(e, &own, &tables))
            {
                return Ok(Some(left));
            }
        }
        let named = self.model.names.iter().any(|d| {
            d.scope != Some(si)
                && gridcraft_formula::parse(&d.formula)
                    .is_ok_and(|e| Uses::refers_to(&e, &own, &tables))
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
        let open_err = |e: umya_spreadsheet::XlsxError| {
            ras_i18n::trf!(
                "ブックを開けません（{e}）",
                "Cannot open the workbook ({e})"
            )
        };
        let from = Book::open_bytes_as(data, false)?;
        from.check_sheet(si)?;
        let old = from.sheet_name(si).unwrap_or_default().to_string();
        let name = if alone {
            old.clone()
        } else {
            self.copy_name(&old, true)
        };
        let names = from.export_names(si, &name)?;

        // The sheet as the file has it, its references to itself made the copy's.
        let mut src = umya_spreadsheet::reader::xlsx::read_reader(Cursor::new(data), true)
            .map_err(open_err)?;
        src.read_sheet_collection();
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
        if name != old {
            let mut tmp = umya_spreadsheet::new_file_empty_worksheet();
            tmp.add_sheet(ws).map_err(|e| e.to_string())?;
            tmp.set_sheet_name(0, name.clone())
                .map_err(|e| e.to_string())?;
            ws = tmp.sheet_collection()[0].clone();
        }
        // Input rules and conditional formats that refer to other sheets are left behind.
        if let Some(v) = ws.data_validations_mut() {
            v.data_validation_list_mut().retain(|d| {
                !file_formula_elsewhere(d.formula1(), &name)
                    && !file_formula_elsewhere(d.formula2(), &name)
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
                !file_formula_elsewhere(&f1, &name) && !file_formula_elsewhere(&f2, &name)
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
                            .any(|f| file_formula_elsewhere(&f.address_str(), &name))
                    });
                    (!cf.conditional_collection().is_empty()).then_some(cf)
                })
                .collect::<Vec<_>>()
        };
        let cf = keep_rules(ws.conditional_formatting_collection());
        ws.set_conditional_formatting_collection(cf);
        let cf = keep_rules(ws.conditional_formatting_2010_collection());
        ws.set_conditional_formatting_2010_collection(cf);
        for v in ws.sheet_views_mut().sheet_view_list_mut() {
            v.set_tab_selected(false);
        }

        // This workbook, as its file has it.
        let manual = self.manual;
        let bytes = self.to_bytes()?;
        let mut dst = umya_spreadsheet::reader::xlsx::read_reader(Cursor::new(&bytes[..]), true)
            .map_err(open_err)?;
        dst.read_sheet_collection();
        if alone {
            dst.set_theme(src.theme().clone());
            // The sheet the new workbook was made with goes (after the copy is in).
            dst.sheet_collection_mut()[0].set_name("\u{1}");
        }
        let at = if alone {
            0
        } else {
            at.min(dst.sheet_collection().len())
        };
        let code = {
            let used: HashSet<String> = dst
                .sheet_collection()
                .iter()
                .skip(usize::from(alone))
                .filter_map(|s| s.code_name().map(str::to_lowercase))
                .collect();
            (1..)
                .map(|i| format!("Sheet{i}"))
                .find(|n| !used.contains(&n.to_lowercase()))
                .unwrap_or_default()
        };
        ws.set_code_name(code);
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
        let mut renamed: Vec<(String, String)> = Vec::new();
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
            renamed.push((base, new));
        }
        if !renamed.is_empty() {
            ws.rewrite_formulas(&mut |_, text| {
                let mut e = gridcraft_formula::parse(&fmla::from_file(text)).ok()?;
                let before = e.clone();
                rename_tables(&mut e, &renamed);
                (e != before).then(|| fmla::text_to_file(&gridcraft_formula::print(&e)))
            });
        }
        for d in ws.defined_names_mut() {
            d.set_local_sheet_id(at as u32);
        }
        // In its place; the names local to the sheets after it follow them.
        let shift = |d: &mut umya_spreadsheet::DefinedName| {
            if d.has_local_sheet_id() && d.local_sheet_id() as usize >= at {
                d.set_local_sheet_id(d.local_sheet_id() + 1);
            }
        };
        dst.defined_names_mut().iter_mut().for_each(shift);
        for s in dst.sheet_collection_mut() {
            s.defined_names_mut().iter_mut().for_each(shift);
        }
        dst.add_sheet(ws).map_err(|e| e.to_string())?;
        let last = dst.sheet_collection().len() - 1;
        dst.sheet_collection_mut()[at..=last].rotate_right(1);
        if alone {
            dst.remove_sheet(1).map_err(|e| e.to_string())?;
        }
        // The names.
        for n in names {
            let text = fmla::text_to_file(&n.formula);
            let scope = if n.local {
                Some(name.as_str())
            } else {
                match dst.defined_name(&n.name, None) {
                    // It has it as it is.
                    Some(d) if same_formula(&fmla::from_file(&d.address()), &n.formula) => continue,
                    // It has another: the copy's own.
                    Some(_) => Some(name.as_str()),
                    None => None,
                }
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
        *self = book;
        if !manual {
            self.recalculate();
        }
        Ok(at)
    }

    /// Sheet `si` taken out of the workbook after it was moved to another (`Worksheet.Move`):
    /// its own names go with it.
    pub fn remove_moved_sheet(&mut self, si: usize) -> Result<()> {
        self.check_sheet(si)?;
        self.model.names.retain(|n| n.scope != Some(si));
        self.delete_sheet(si)
    }
}
