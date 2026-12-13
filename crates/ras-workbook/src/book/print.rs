//! ページ設定 (`PageSetup`): how a sheet of the workbook is printed — the paper, its orientation,
//! the scale or the pages it is fitted to, the margins, the header and footer, the title rows
//! and columns, and what is printed with the cells. Kept as the file keeps them; the rules for
//! what a setting takes are Excel 2021's (see `patch::setup`, which writes the same into a file).

use serde_json::{Value as Json, json};
use umya_spreadsheet::structs::OrientationValues;

use super::{Book, Result};
use crate::patch::{
    MARGINS_NORMAL, PageExtra, SetupChange, TitleLines, changed_header, join_parts, paper_known,
    split_header, titles_of, titles_text,
};

/// The name Excel keeps the title rows and columns of a sheet in.
const PRINT_TITLES: &str = "_xlnm.Print_Titles";

impl Book {
    /// How sheet `si` is printed: `{ paperSize, paper: [width, height] (points, as it is turned),
    /// orientation, scale, fit, fitWide, fitTall (0: automatic), margins: [left, right, top,
    /// bottom, header, footer] (inches), centerHorizontally, centerVertically, printGridlines,
    /// printHeadings, order, blackAndWhite, firstPageNumber (null: automatic), header: [left,
    /// center, right], footer, titleRows: [first, last] | null, titleColumns, draft,
    /// printComments, printErrors, differentFirst, differentOddEven, scaleWithDoc,
    /// alignWithMargins, firstHeader, firstFooter, evenHeader, evenFooter, pictures: { LH |
    /// CFFIRST | …: { title, width, height } } }`.
    pub fn page_setup(&self, si: usize) -> Result<Json> {
        self.check_sheet(si)?;
        let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
        let setup = ws.page_setup();
        let m = ws.page_margins();
        let options = ws.print_options();
        let landscape = matches!(setup.orientation(), OrientationValues::Landscape);
        // (A sheet that names no paper is printed on the printer's: A4 here.)
        let paper_size = match setup.paper_size() {
            0 => 9,
            n => n,
        };
        let (mut w, mut h) = super::pages::paper(paper_size);
        if landscape {
            std::mem::swap(&mut w, &mut h);
        }
        let d = MARGINS_NORMAL;
        let pick = |has: bool, v: f64, default: f64| if has { v } else { default };
        let (rows, cols) = self.print_titles(si);
        let pair = |p: Option<(u32, u32)>| p.map_or(Json::Null, |(a, b)| json!([a, b]));
        Ok(json!({
            "paperSize": paper_size,
            "paper": [w, h],
            "orientation": if landscape { "landscape" } else { "portrait" },
            "scale": match setup.scale() {
                s @ 10..=400 => s,
                _ => 100,
            },
            "fit": setup.fit_to_page(),
            "fitWide": if setup.has_fit_to_width() { setup.fit_to_width() } else { 1 },
            "fitTall": if setup.has_fit_to_height() { setup.fit_to_height() } else { 1 },
            "margins": [
                pick(m.has_left(), m.left(), d[0]),
                pick(m.has_right(), m.right(), d[1]),
                pick(m.has_top(), m.top(), d[2]),
                pick(m.has_bottom(), m.bottom(), d[3]),
                pick(m.has_header(), m.header(), d[4]),
                pick(m.has_footer(), m.footer(), d[5]),
            ],
            "centerHorizontally": options.horizontal_centered(),
            "centerVertically": options.vertical_centered(),
            "printGridlines": options.grid_lines(),
            "printHeadings": options.headings(),
            "order": setup.page_order(),
            "blackAndWhite": setup.black_and_white(),
            "firstPageNumber": setup.first_page_number(),
            "header": split_header(ws.header_footer().odd_header().value()),
            "footer": split_header(ws.header_footer().odd_footer().value()),
            "titleRows": pair(rows),
            "titleColumns": pair(cols),
        }))
        .map(|mut out| {
            let x = self.page_extra(si);
            out["draft"] = json!(x.draft);
            out["printComments"] = json!(x.comments);
            out["printErrors"] = json!(x.errors);
            out["differentFirst"] = json!(x.different_first);
            out["differentOddEven"] = json!(x.different_odd_even);
            out["scaleWithDoc"] = json!(x.scale_with_doc);
            out["alignWithMargins"] = json!(x.align_with_margins);
            out["firstHeader"] = json!(x.first_header);
            out["firstFooter"] = json!(x.first_footer);
            out["evenHeader"] = json!(x.even_header);
            out["evenFooter"] = json!(x.even_footer);
            let mut pictures = serde_json::Map::new();
            for p in &x.pictures {
                pictures.insert(
                    p.at.clone(),
                    json!({ "title": p.title, "width": p.width, "height": p.height }),
                );
            }
            out["pictures"] = Json::Object(pictures);
            out
        })
    }

    /// What sheet `si` prints besides the paper and the scale: draft, comments, errors, the
    /// headers and footers of the first and even pages and their pictures.
    pub fn page_extra(&self, si: usize) -> PageExtra {
        let mut x = PageExtra::default();
        if let Ok(ws) = self.file.sheet(si) {
            let setup = ws.page_setup();
            let hf = ws.header_footer();
            x.draft = setup.draft();
            x.comments = setup.cell_comments().to_string();
            x.errors = setup.errors().to_string();
            x.different_first = hf.different_first();
            x.different_odd_even = hf.different_odd_even();
            x.scale_with_doc = hf.scale_with_doc();
            x.align_with_margins = hf.align_with_margins();
            x.first_header = split_header(hf.first_header());
            x.first_footer = split_header(hf.first_footer());
            x.even_header = split_header(hf.even_header());
            x.even_footer = split_header(hf.even_footer());
            x.pictures = ws.header_footer_pictures();
        }
        x
    }

    /// The pictures of the headers and footers of sheet `si` as data URLs, by section (`LH`).
    pub fn header_pictures(&self, si: usize) -> Vec<(String, String)> {
        use base64::Engine;
        self.page_extra(si)
            .pictures
            .iter()
            .map(|p| {
                let kind = crate::patch::picture_mime(&p.data);
                let data = base64::engine::general_purpose::STANDARD.encode(&p.data);
                (p.at.clone(), format!("data:{kind};base64,{data}"))
            })
            .collect()
    }

    /// Changes how sheet `si` is printed.
    pub fn set_page_setup(&mut self, si: usize, change: &SetupChange) -> Result<()> {
        self.check_sheet(si)?;
        if let Some(n) = change.scale.filter(|n| !(10..=400).contains(n)) {
            return Err(ras_i18n::trf!(
                "拡大/縮小 {n} は指定できません（10 から 400）",
                "The scale {n} is not allowed (10 to 400)"
            ));
        }
        if let Some(n) = change.paper.filter(|n| !paper_known(*n)) {
            return Err(ras_i18n::trf!(
                "用紙サイズ {n} は指定できません",
                "The paper size {n} is not allowed"
            ));
        }
        // (Checked before anything is changed.)
        let extra = self.page_extra(si);
        let (odd_header, odd_footer) = {
            let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
            let hf = ws.header_footer();
            (
                hf.odd_header().value().to_string(),
                hf.odd_footer().value().to_string(),
            )
        };
        let now = [
            odd_header.clone(),
            odd_footer.clone(),
            join_parts(&extra.even_header),
            join_parts(&extra.even_footer),
            join_parts(&extra.first_header),
            join_parts(&extra.first_footer),
        ];
        let sections = change.section_changes(&now);
        let header = changed_header(&odd_header, &sections[0])?;
        let footer = changed_header(&odd_footer, &sections[1])?;
        let extra_change = SetupChange {
            even_header: sections[2].clone(),
            even_footer: sections[3].clone(),
            first_header: sections[4].clone(),
            first_footer: sections[5].clone(),
            ..change.clone()
        };
        let new_extra = extra.changed(&extra_change)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        {
            let setup = ws.page_setup_mut();
            if let Some(landscape) = change.landscape {
                setup.set_orientation(if landscape {
                    OrientationValues::Landscape
                } else {
                    OrientationValues::Portrait
                });
            }
            if let Some(n) = change.paper {
                setup.set_paper_size(n);
            }
            // (Excel's defaults, 100% and 1 page, are not written.)
            match change.scale {
                Some(100) => {
                    setup.remove_scale();
                }
                Some(n) => {
                    setup.set_scale(n);
                }
                None => {}
            }
            if let Some(fit) = change.fit {
                setup.set_fit_to_page(fit);
            }
            match change.fit_wide {
                Some(1) => {
                    setup.remove_fit_to_width();
                }
                Some(n) => {
                    setup.set_fit_to_width(n);
                }
                None => {}
            }
            match change.fit_tall {
                Some(1) => {
                    setup.remove_fit_to_height();
                }
                Some(n) => {
                    setup.set_fit_to_height(n);
                }
                None => {}
            }
            if let Some(across) = change.across {
                setup.set_page_order(if across {
                    "overThenDown"
                } else {
                    "downThenOver"
                });
            }
            if let Some(b) = change.black_and_white {
                setup.set_black_and_white(b);
            }
            if let Some(first) = change.first_page {
                setup.set_first_page_number(first);
            }
            // (Excel reads a `pageSetup` that names no paper as Letter; a sheet without one is
            // printed on the printer's paper, taken as A4 here: what is written says so.)
            let written = change.landscape.is_some()
                || change.scale.is_some()
                || change.fit_wide.is_some()
                || change.fit_tall.is_some()
                || change.across == Some(true)
                || change.black_and_white == Some(true)
                || matches!(change.first_page, Some(Some(_)));
            if written && setup.paper_size() == 0 {
                setup.set_paper_size(9);
            }
        }
        if change.margins.iter().any(Option::is_some) {
            // (All six are written: those the sheet did not say get Excel's.)
            let m = ws.page_margins_mut();
            let d = MARGINS_NORMAL;
            let now = [
                if m.has_left() { m.left() } else { d[0] },
                if m.has_right() { m.right() } else { d[1] },
                if m.has_top() { m.top() } else { d[2] },
                if m.has_bottom() { m.bottom() } else { d[3] },
                if m.has_header() { m.header() } else { d[4] },
                if m.has_footer() { m.footer() } else { d[5] },
            ];
            let v = |i: usize| change.margins[i].unwrap_or(now[i]);
            m.set_left(v(0));
            m.set_right(v(1));
            m.set_top(v(2));
            m.set_bottom(v(3));
            m.set_header(v(4));
            m.set_footer(v(5));
        }
        {
            let options = ws.print_options_mut();
            if let Some(b) = change.center_h {
                options.set_horizontal_centered(b);
            }
            if let Some(b) = change.center_v {
                options.set_vertical_centered(b);
            }
            if let Some(b) = change.gridlines {
                options.set_grid_lines(b);
            }
            if let Some(b) = change.headings {
                options.set_headings(b);
            }
        }
        if sections[0].iter().any(Option::is_some) {
            ws.header_footer_mut().odd_header_mut().set_value(header);
        }
        if sections[1].iter().any(Option::is_some) {
            ws.header_footer_mut().odd_footer_mut().set_value(footer);
        }
        if new_extra.different_first != extra.different_first {
            ws.header_footer_mut()
                .set_different_first(new_extra.different_first);
        }
        if new_extra.different_odd_even != extra.different_odd_even {
            ws.header_footer_mut()
                .set_different_odd_even(new_extra.different_odd_even);
        }
        if new_extra.scale_with_doc != extra.scale_with_doc {
            ws.header_footer_mut()
                .set_scale_with_doc(new_extra.scale_with_doc);
        }
        if new_extra.align_with_margins != extra.align_with_margins {
            ws.header_footer_mut()
                .set_align_with_margins(new_extra.align_with_margins);
        }
        {
            let hf = ws.header_footer_mut();
            if new_extra.first_header != extra.first_header {
                hf.set_first_header(join_parts(&new_extra.first_header));
            }
            if new_extra.first_footer != extra.first_footer {
                hf.set_first_footer(join_parts(&new_extra.first_footer));
            }
            if new_extra.even_header != extra.even_header {
                hf.set_even_header(join_parts(&new_extra.even_header));
            }
            if new_extra.even_footer != extra.even_footer {
                hf.set_even_footer(join_parts(&new_extra.even_footer));
            }
        }
        if new_extra.draft != extra.draft {
            ws.page_setup_mut().set_draft(new_extra.draft);
        }
        if new_extra.comments != extra.comments {
            ws.page_setup_mut().set_cell_comments(&new_extra.comments);
        }
        if new_extra.errors != extra.errors {
            ws.page_setup_mut().set_errors(&new_extra.errors);
        }
        if new_extra.pictures != extra.pictures {
            ws.set_header_footer_pictures(&new_extra.pictures);
        }
        if change.title_rows.is_some() || change.title_cols.is_some() {
            let (rows, cols) = self.print_titles(si);
            self.set_print_titles(
                si,
                change.title_rows.unwrap_or(rows),
                change.title_cols.unwrap_or(cols),
            );
        }
        Ok(())
    }

    /// `Workbook.ProtectStructure`, and whether the protection has a password.
    pub fn book_protection(&self) -> (bool, bool) {
        match self.file.workbook_protection() {
            Some(p) if p.lock_structure() => (
                true,
                !p.workbook_hash_value().is_empty() || !p.workbook_password_raw().is_empty(),
            ),
            _ => (false, false),
        }
    }

    /// The structure of the workbook protected, with a password (empty: none), as Excel 2021
    /// writes it.
    pub fn protect_book(&mut self, password: &str) {
        let p = self.file.workbook_protection_mut();
        p.set_lock_structure(true);
        p.remove_workbook_password_raw();
        if password.is_empty() {
            p.set_workbook_algorithm_name("");
            p.set_workbook_hash_value("");
            p.set_workbook_salt_value("");
            p.set_workbook_spin_count(0);
        } else {
            let (hash, salt) = crate::patch::hashed(password);
            p.set_workbook_algorithm_name("SHA-512");
            p.set_workbook_hash_value(hash);
            p.set_workbook_salt_value(salt);
            p.set_workbook_spin_count(100_000);
        }
    }

    /// The protection of the structure taken off: an error when it has a password and
    /// `password` is not it. A workbook that is not protected stays as it is.
    pub fn unprotect_book(&mut self, password: &str) -> Result<()> {
        let Some(p) = self.file.workbook_protection() else {
            return Ok(());
        };
        if !p.lock_structure() {
            return Ok(());
        }
        let some = |s: &str| (!s.is_empty()).then(|| s.to_string());
        let spin = p.workbook_spin_count();
        if !crate::patch::hash_fits(
            password,
            some(p.workbook_algorithm_name()).as_deref(),
            some(p.workbook_hash_value()).as_deref(),
            some(p.workbook_salt_value()).as_deref(),
            Some(spin),
            some(p.workbook_password_raw()).as_deref(),
        ) {
            return Err(crate::patch::wrong_book_password().into());
        }
        let keeps_revisions = p.lock_revision();
        if keeps_revisions {
            let p = self.file.workbook_protection_mut();
            p.set_lock_structure(false);
            p.remove_workbook_password_raw();
            p.set_workbook_algorithm_name("");
            p.set_workbook_hash_value("");
            p.set_workbook_salt_value("");
            p.set_workbook_spin_count(0);
        } else {
            self.file.remove_workbook_protection();
        }
        Ok(())
    }

    /// Sheet `si` protected (ホーム > 書式 > シートの保護), with a password (empty: none) and the
    /// edits it allows (the attributes of `sheetProtection`: `formatCells`, `sort`, ...), as
    /// Excel writes it: the password's SHA-512 hash, salted, 100000 times.
    pub fn protect_sheet(&mut self, si: usize, password: &str, allow: &[String]) -> Result<()> {
        if let Some(bad) = allow
            .iter()
            .find(|a| !crate::patch::ALLOWS.contains(&a.as_str()))
        {
            return Err(ras_i18n::trf!(
                "シートの保護で許可する操作 `{bad}` はありません",
                "There is no sheet protection permission `{bad}`"
            ));
        }
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let mut p = umya_spreadsheet::SheetProtection::default();
        if !password.is_empty() {
            let (hash, salt) = crate::patch::hashed(password);
            p.set_algorithm_name("SHA-512");
            p.set_hash_value(hash);
            p.set_salt_value(salt);
            p.set_spin_count(100_000);
        }
        p.set_sheet(true);
        // (Each attribute says what is protected, and has its default: only those that are not
        // it are written.)
        for key in crate::patch::ALLOWS {
            let protected = !allow.iter().any(|a| a == key);
            let default = !matches!(
                *key,
                "selectLockedCells" | "selectUnlockedCells" | "objects" | "scenarios"
            );
            if protected == default {
                continue;
            }
            match *key {
                "selectLockedCells" => p.set_select_locked_cells(protected),
                "selectUnlockedCells" => p.set_select_unlocked_cells(protected),
                "formatCells" => p.set_format_cells(protected),
                "formatColumns" => p.set_format_columns(protected),
                "formatRows" => p.set_format_rows(protected),
                "insertColumns" => p.set_insert_columns(protected),
                "insertRows" => p.set_insert_rows(protected),
                "insertHyperlinks" => p.set_insert_hyperlinks(protected),
                "deleteColumns" => p.set_delete_columns(protected),
                "deleteRows" => p.set_delete_rows(protected),
                "sort" => p.set_sort(protected),
                "autoFilter" => p.set_auto_filter(protected),
                "pivotTables" => p.set_pivot_tables(protected),
                "objects" => p.set_objects(protected),
                _ => p.set_scenarios(protected),
            };
        }
        ws.set_sheet_protection(p);
        Ok(())
    }

    /// The protection of sheet `si` taken off: an error when it has a password and `password`
    /// is not it. A sheet that is not protected stays as it is.
    pub fn unprotect_sheet(&mut self, si: usize, password: &str) -> Result<()> {
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let Some(p) = ws.sheet_protection() else {
            return Ok(());
        };
        let some = |s: &str| (!s.is_empty()).then(|| s.to_string());
        if !crate::patch::hash_fits(
            password,
            some(p.algorithm_name()).as_deref(),
            some(p.hash_value()).as_deref(),
            some(p.salt_value()).as_deref(),
            Some(p.spin_count()),
            some(p.password_raw()).as_deref(),
        ) {
            return Err(crate::patch::wrong_sheet_password().into());
        }
        ws.remove_sheet_protection();
        Ok(())
    }

    /// `PageSetup.PrintTitleRows` / `PrintTitleColumns` of sheet `si`: the first and last of the
    /// rows, and of the columns, repeated on every page (from 0).
    pub fn print_titles(&self, si: usize) -> (TitleLines, TitleLines) {
        let is_titles = |d: &umya_spreadsheet::DefinedName| {
            d.name().eq_ignore_ascii_case(PRINT_TITLES)
                && d.has_local_sheet_id()
                && d.local_sheet_id() as usize == si
        };
        let found = self.file.defined_names().iter().find(|d| is_titles(d));
        found.map(|d| titles_of(d.text())).unwrap_or_default()
    }

    pub(super) fn set_print_titles(
        &mut self,
        si: usize,
        rows: Option<(u32, u32)>,
        cols: Option<(u32, u32)>,
    ) {
        let local = |d: &umya_spreadsheet::DefinedName| {
            d.name().eq_ignore_ascii_case(PRINT_TITLES)
                && d.has_local_sheet_id()
                && d.local_sheet_id() as usize == si
        };
        self.file.defined_names_mut().retain(|d| !local(d));
        let sheet = self.sheet_name(si).unwrap_or_default().to_string();
        if let Some(text) = titles_text(&sheet, rows, cols) {
            let mut d = umya_spreadsheet::DefinedName::default();
            d.set_name(PRINT_TITLES);
            d.set_text(text);
            d.set_local_sheet_id(si as u32);
            self.file.defined_names_mut().push(d);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_copy_of_a_sheet_is_printed_as_the_sheet_is() {
        let mut b = Book::new_book();
        b.add_sheet(1, Some("Second")).unwrap();
        b.set_print_area(1, "$A$1:$C$9").unwrap();
        let titles =
            SetupChange::of_json(&json!({ "titleRows": "1:2", "orientation": "landscape" }))
                .unwrap();
        b.set_page_setup(1, &titles).unwrap();
        // A copy of the first sheet before the second: the second keeps what it has.
        let at = b.copy_sheet(0, 1).unwrap();
        assert_eq!(at, 1);
        assert_eq!(b.print_area(1), "");
        assert_eq!(b.print_area(2), "$A$1:$C$9");
        assert_eq!(b.print_titles(2), (Some((0, 1)), None));
        // A copy of the second: its print area, its titles and its paper too.
        let at = b.copy_sheet(2, 3).unwrap();
        assert_eq!(b.print_area(at), "$A$1:$C$9");
        assert_eq!(b.print_titles(at), (Some((0, 1)), None));
        assert_eq!(b.page_setup(at).unwrap()["orientation"], json!("landscape"));
        let again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        assert_eq!(again.print_titles(2), (Some((0, 1)), None));
        assert_eq!(again.print_titles(3), (Some((0, 1)), None));
        assert_eq!(again.print_area(3), "$A$1:$C$9");
        assert_eq!(again.print_area(1), "");
    }

    #[test]
    fn the_print_area_and_the_names_of_a_sheet_follow_it() {
        let mut b = Book::new_book();
        b.set_print_area(0, "$A$1:$C$9").unwrap();
        let titles = SetupChange::of_json(&json!({ "titleRows": "1:2" })).unwrap();
        b.set_page_setup(0, &titles).unwrap();
        b.add_name("mine", Some(0), "=$A$1").unwrap();
        let scope = |b: &Book| b.defined().iter().find(|n| n.name == "mine").unwrap().scope;
        // A sheet added before it, and after it.
        b.add_sheet(0, Some("First")).unwrap();
        b.add_sheet(2, Some("Last")).unwrap();
        assert_eq!(b.print_area(0), "");
        assert_eq!(b.print_area(1), "$A$1:$C$9");
        assert_eq!(b.print_titles(1), (Some((0, 1)), None));
        assert_eq!(scope(&b), Some(1));
        // Moved to the end, and back to the front.
        b.move_sheet(1, 2).unwrap();
        assert_eq!(b.print_area(2), "$A$1:$C$9");
        assert_eq!(b.print_titles(2), (Some((0, 1)), None));
        assert_eq!(b.print_area(1), "");
        assert_eq!(scope(&b), Some(2));
        b.move_sheet(2, 0).unwrap();
        assert_eq!(b.print_area(0), "$A$1:$C$9");
        assert_eq!(scope(&b), Some(0));
        // Another sheet deleted before it.
        b.move_sheet(0, 1).unwrap();
        b.delete_sheet(0).unwrap();
        assert_eq!(b.print_area(0), "$A$1:$C$9");
        assert_eq!(b.print_titles(0), (Some((0, 1)), None));
        assert_eq!(scope(&b), Some(0));
        let again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        assert_eq!(again.print_area(0), "$A$1:$C$9");
        assert_eq!(again.print_titles(0), (Some((0, 1)), None));
        assert_eq!(again.print_area(1), "");
    }

    #[test]
    fn the_protection_of_the_workbook_is_kept_in_the_saved_workbook() {
        let mut b = Book::new_book();
        assert_eq!(b.book_protection(), (false, false));
        b.unprotect_book("any").unwrap();
        b.protect_book("pw");
        let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        assert_eq!(again.book_protection(), (true, true));
        assert!(again.unprotect_book("wrong").is_err());
        assert!(again.unprotect_book("").is_err());
        again.unprotect_book("pw").unwrap();
        assert_eq!(again.book_protection(), (false, false));
        // Without a password: any password takes it off.
        again.protect_book("");
        let mut third = Book::open_bytes(&again.to_bytes().unwrap()).unwrap();
        assert_eq!(third.book_protection(), (true, false));
        third.unprotect_book("anything").unwrap();
        assert_eq!(third.book_protection(), (false, false));
        let bytes = third.to_bytes().unwrap();
        assert_eq!(
            crate::patch::book_protection(Book::open_bytes(&bytes).unwrap().workbook()),
            None
        );
    }

    #[test]
    fn the_page_setup_is_kept_in_the_saved_workbook() {
        let mut b = Book::new_book();
        let p = b.page_setup(0).unwrap();
        assert_eq!(p["paperSize"], json!(9));
        assert_eq!(p["orientation"], json!("portrait"));
        assert_eq!(p["scale"], json!(100));
        assert_eq!(p["fit"], json!(false));
        assert_eq!(p["margins"], json!([0.7, 0.7, 0.75, 0.75, 0.3, 0.3]));
        assert_eq!(p["firstPageNumber"], Json::Null);
        assert_eq!(p["titleRows"], Json::Null);
        let change = SetupChange::of_json(&json!({
            "orientation": "landscape",
            "paperSize": "a3",
            "fitToPages": { "wide": 1, "tall": 0 },
            "margins": { "left": 36, "unit": "pt" },
            "centerHorizontally": true,
            "printGridlines": true,
            "order": "overThenDown",
            "blackAndWhite": true,
            "firstPageNumber": 3,
            "header": { "center": "&A", "right": "&P / &N" },
            "footer": "&L&D",
            "titleRows": "1:2",
            "titleColumns": "B:B",
        }))
        .unwrap();
        b.set_page_setup(0, &change).unwrap();
        let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        let p = again.page_setup(0).unwrap();
        assert_eq!(p["paperSize"], json!(8));
        assert_eq!(p["orientation"], json!("landscape"));
        assert_eq!(p["paper"][0].as_f64().unwrap().round(), 1191.0);
        assert_eq!(
            (p["fit"].clone(), p["fitWide"].clone(), p["fitTall"].clone()),
            (json!(true), json!(1), json!(0))
        );
        assert_eq!(p["margins"], json!([0.5, 0.7, 0.75, 0.75, 0.3, 0.3]));
        assert_eq!(p["centerHorizontally"], json!(true));
        assert_eq!(p["printGridlines"], json!(true));
        assert_eq!(p["order"], json!("overThenDown"));
        assert_eq!(p["blackAndWhite"], json!(true));
        assert_eq!(p["firstPageNumber"], json!(3));
        assert_eq!(p["header"], json!(["", "&A", "&P / &N"]));
        assert_eq!(p["footer"], json!(["&D", "", ""]));
        assert_eq!(p["titleRows"], json!([0, 1]));
        assert_eq!(p["titleColumns"], json!([1, 1]));
        // One of the titles taken away, a scale (which ends the fitting).
        let change = SetupChange::of_json(&json!({ "titleRows": false, "scale": 80 })).unwrap();
        again.set_page_setup(0, &change).unwrap();
        let p = again.page_setup(0).unwrap();
        assert_eq!(p["titleRows"], Json::Null);
        assert_eq!(p["titleColumns"], json!([1, 1]));
        assert_eq!(
            (p["fit"].clone(), p["scale"].clone()),
            (json!(false), json!(80))
        );
        assert!(
            again
                .set_page_setup(
                    0,
                    &SetupChange {
                        scale: Some(5),
                        ..Default::default()
                    }
                )
                .is_err()
        );
    }
}
