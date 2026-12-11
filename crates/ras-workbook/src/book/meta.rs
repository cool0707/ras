//! What a sheet has besides its cells, taken from another reading of the workbook's file: an
//! edit of the file that leaves the cells as they are (panes frozen, a tab's color, the page
//! setup, an input rule, a note...) is read back without the cells being read again
//! (`patch::live::edit_meta`).

use super::{Book, Names, at_of};
use crate::RangeRef;

impl Book {
    /// Gives the sheet `si` the tables `fresh` has of it: `fresh` is the workbook of the same
    /// file after a table was made or given another range (its cells as they are here), read
    /// without the cells. The formulas are calculated again (they may name a table):
    /// [`Book::take_changes`] lists the cells that show something else.
    pub(crate) fn take_tables(&mut self, fresh: &Book, si: usize) {
        let (Ok(new), Ok(ws)) = (fresh.file.sheet(si), self.file.sheet_mut(si)) else {
            return;
        };
        *ws.tables_mut() = new.tables().to_vec();
        self.relayout(si);
        self.names = Names::default();
        self.rebuild_values();
    }

    /// Gives the sheets `sheets` what `fresh` has of them besides their cells, rows, columns and
    /// merged cells: `fresh` is the workbook of the same file after an edit that left those as
    /// they were, read without them. The cells of `links` are given the hyperlinks `fresh`
    /// has of them; with `names`, the workbook is given the names of `fresh`. Whether the
    /// names the formulas use are others: the formulas are to be calculated again
    /// ([`Book::take_changes`] lists the cells that show something else).
    pub(crate) fn take_meta(
        &mut self,
        fresh: &Book,
        sheets: &[usize],
        links: &[(usize, RangeRef)],
        names: bool,
    ) -> bool {
        for &si in sheets {
            let (Ok(new), Ok(ws)) = (fresh.file.sheet(si), self.file.sheet_mut(si)) else {
                continue;
            };
            ws.set_sheets_views(new.sheets_views().clone());
            match new.tab_color() {
                Some(c) => {
                    ws.set_tab_color(c.clone());
                }
                None => {
                    ws.remove_tab_color();
                }
            }
            ws.set_conditional_formatting_collection(
                new.conditional_formatting_collection().to_vec(),
            );
            ws.set_conditional_formatting_2010_collection(
                new.conditional_formatting_2010_collection().to_vec(),
            );
            ws.set_outline_properties(new.outline_properties().cloned());
            ws.set_state(new.state().clone());
            ws.set_sheet_state(new.sheet_state().to_string());
            ws.set_page_setup(new.page_setup().clone());
            ws.set_page_margins(new.page_margins().clone());
            ws.set_header_footer(new.header_footer().clone());
            ws.set_print_options(new.print_options().clone());
            ws.set_row_breaks(new.row_breaks().clone());
            ws.set_column_breaks(new.column_breaks().clone());
            match new.sheet_protection() {
                Some(p) => {
                    ws.set_sheet_protection(p.clone());
                }
                None => {
                    ws.remove_sheet_protection();
                }
            }
            match new.data_validations() {
                Some(v) => {
                    ws.set_data_validations(v.clone());
                }
                None => {
                    ws.remove_data_validations();
                }
            }
            match new.data_validations_2010() {
                Some(v) => {
                    ws.set_data_validations_2010(v.clone());
                }
                None => {
                    ws.remove_data_validations_2010();
                }
            }
            ws.set_comments(new.comments().to_vec());
            ws.set_threaded_comments(new.threaded_comments().to_vec());
            // (The pictures of its headers and footers, which the file tells.)
            let uid = |b: &Book| Some(b.uid(si)).filter(|u| *u != 0);
            if let Some(id) = uid(self) {
                self.header_pictures.remove(&id);
                if let Some(list) = uid(fresh).and_then(|f| fresh.header_pictures.get(&f)) {
                    self.header_pictures.insert(id, list.clone());
                }
            }
        }
        // (Those who wrote the comments are the workbook's.)
        if !sheets.is_empty() {
            *self.file.persons_mut() = fresh.file.persons().to_vec();
        }
        for (si, range) in links {
            let (Ok(new), Ok(ws)) = (fresh.file.sheet(*si), self.file.sheet_mut(*si)) else {
                continue;
            };
            let linked: Vec<_> = ws
                .cells()
                .into_iter()
                .filter(|c| c.hyperlink().is_some() && range.contains(at_of(c)))
                .map(at_of)
                .collect();
            for at in linked {
                ws.cell_mut((at.col + 1, at.row + 1)).remove_hyperlink();
            }
            for c in new.cells() {
                let at = at_of(c);
                if let Some(h) = c.hyperlink().filter(|_| range.contains(at)) {
                    ws.cell_mut((at.col + 1, at.row + 1))
                        .set_hyperlink(h.clone());
                }
            }
        }
        match fresh.file.workbook_protection() {
            Some(p) => {
                self.file.set_workbook_protection(p.clone());
            }
            None => {
                self.file.remove_workbook_protection();
            }
        }
        if !names {
            return false;
        }
        let before = self.defined().to_vec();
        self.file
            .set_defined_names(fresh.file.defined_names().to_vec());
        for si in 0..self.sheet_count() {
            if let (Ok(new), Ok(ws)) = (fresh.file.sheet(si), self.file.sheet_mut(si)) {
                ws.set_defined_names(new.defined_names().to_vec());
            }
        }
        let same = before.len() == fresh.defined().len()
            && before
                .iter()
                .zip(fresh.defined())
                .all(|(a, b)| a.name == b.name && a.scope == b.scope && a.formula == b.formula);
        self.renamed();
        // (They all go into the workbook's list, each with its sheet.)
        let names = self.defined().to_vec();
        self.set_defined(names);
        self.names = Names::default();
        // (Every formula is calculated again; the cells whose values change are listed.)
        if !same {
            self.rebuild_values();
        }
        !same
    }
}
