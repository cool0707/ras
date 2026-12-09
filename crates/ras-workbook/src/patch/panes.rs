//! The panes of a sheet frozen ("ウィンドウ枠の固定"), or no longer: the `pane` of the sheet's
//! first `sheetView`, and its selections, written as Excel writes them.

use std::collections::{BTreeMap, HashSet};

use gridcraft_core::CellRef;

use super::scan::{self, Edits, El};
use super::{Pack, Result, WORKBOOK, sheet_parts};
use crate::book::Book;

/// The file with the rows above `at` and the columns to its left frozen on the sheet `sheet`
/// (None, or A1: none). The sheet is shown from A1.
pub(super) fn freeze(bytes: &[u8], sheet: &str, at: Option<CellRef>) -> Result<Vec<u8>> {
    let at = at.filter(|a| a.row > 0 || a.col > 0);
    let pane = |p: &str| at.map(|a| pane_xml(p, a)).unwrap_or_default();
    set_pane(bytes, sheet, &pane, at.is_some(), true)
}

/// The file with the window of sheet `sheet` split (not frozen) above and to the left of `at`,
/// counted from the top left cell shown (None, or that cell: not split), as Excel writes it:
/// where the lines are in twips from the top left of the window, with its headings, at the
/// sheet's zoom (`Book::split_pane`).
pub(super) fn split(bytes: &[u8], sheet: &str, at: Option<CellRef>) -> Result<Vec<u8>> {
    let mut book = Book::open_bytes(bytes)?;
    split_on(bytes, sheet, at, &mut book)
}

/// [`split`], with `book` the workbook of the file `bytes`.
pub(super) fn split_on(
    bytes: &[u8],
    sheet: &str,
    at: Option<CellRef>,
    book: &mut Book,
) -> Result<Vec<u8>> {
    let si = book
        .find_sheet(sheet)
        .ok_or_else(|| ras_i18n::trf!("シート `{sheet}` がありません", "No sheet `{sheet}`"))?;
    let w = book.window_of(si)?;
    let n = |k: &str| w[k].as_u64().unwrap_or(1).max(1) as u32 - 1;
    // Frozen panes go: the window is shown from where it was scrolled to above them.
    let (top_row, top_col) = if w["frozen"] == true {
        (
            n("scrollRow").saturating_sub(w["splitRow"].as_u64().unwrap_or(0) as u32),
            n("scrollColumn").saturating_sub(w["splitColumn"].as_u64().unwrap_or(0) as u32),
        )
    } else {
        (n("scrollRow"), n("scrollColumn"))
    };
    let (rows, cols) = match at {
        Some(a) => (a.row.saturating_sub(top_row), a.col.saturating_sub(top_col)),
        None => (0, 0),
    };
    let found = if rows > 0 || cols > 0 {
        book.split_pane(si, f64::from(rows), f64::from(cols))?
    } else {
        None
    };
    let active = w["activeCell"]
        .as_array()
        .map(|a| {
            CellRef::new(
                a.first().and_then(|v| v.as_u64()).unwrap_or(1).max(1) as u32 - 1,
                a.get(1).and_then(|v| v.as_u64()).unwrap_or(1).max(1) as u32 - 1,
            )
        })
        .unwrap_or(CellRef::new(0, 0));
    let pane = |p: &str| match found {
        Some((x, y, top)) => {
            let mut s = format!("<{p}pane");
            if x > 0.0 {
                s.push_str(&format!(" xSplit=\"{x}\""));
            }
            if y > 0.0 {
                s.push_str(&format!(" ySplit=\"{y}\""));
            }
            let a = active.a1();
            s.push_str(&format!(
                " topLeftCell=\"{}\"/><{p}selection activeCell=\"{a}\" sqref=\"{a}\"/>",
                top.a1()
            ));
            s
        }
        None => String::new(),
    };
    set_pane(bytes, sheet, &pane, found.is_some(), false)
}

/// The file with the pane and the selections of the first view of sheet `sheet` made `pane`
/// (of the prefix of the part's elements; `any`: there is one). `from_a1`: the sheet is shown
/// from A1 (panes frozen are counted from there).
fn set_pane(
    bytes: &[u8],
    sheet: &str,
    pane: &dyn Fn(&str) -> String,
    any: bool,
    from_a1: bool,
) -> Result<Vec<u8>> {
    let mut pack = Pack::open(bytes)?;
    let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let parts = sheet_parts(&mut pack, &workbook)?;
    let part = parts
        .get(sheet)
        .or_else(|| {
            parts
                .iter()
                .find(|(n, _)| n.to_lowercase() == sheet.to_lowercase())
                .map(|(_, p)| p)
        })
        .and_then(|p| pack.find(p))
        .ok_or_else(|| ras_i18n::trf!("シート `{sheet}` がありません", "No sheet `{sheet}`"))?;
    let doc = pack
        .text(&part)?
        .ok_or_else(|| ras_i18n::trf!("{part} を読めません", "Cannot read {part}"))?;
    let root = scan::tree(&doc, &["sheetData", "extLst"])
        .ok_or_else(|| ras_i18n::trf!("{part} を読み取れません", "Cannot read {part}"))?;
    let p = scan::prefix(root.name);
    let pane = pane(p);
    let mut edits = Edits::default();
    match root.child("sheetViews").and_then(|v| v.child("sheetView")) {
        Some(view) => rewrite(&doc, view, &pane, any, from_a1, &mut edits),
        None if !any => return Ok(bytes.to_vec()),
        None => {
            // Before everything but sheetPr and dimension, as the schema orders them.
            let after = root
                .children
                .iter()
                .take_while(|c| matches!(c.local(), "sheetPr" | "dimension"))
                .last()
                .map_or(root.open.end, |c| c.end);
            edits.insert(
                after,
                format!("<{p}sheetViews><{p}sheetView workbookViewId=\"0\">{pane}</{p}sheetView></{p}sheetViews>"),
            );
        }
    }
    if edits.is_empty() {
        return Ok(bytes.to_vec());
    }
    let mut replace = BTreeMap::new();
    replace.insert(part, edits.apply(&doc).into_bytes());
    pack.rewrite(&replace, &HashSet::new())
}

/// The pane and the selections of a sheet frozen at `at`, as Excel writes them.
fn pane_xml(p: &str, at: CellRef) -> String {
    let a = at.a1();
    let (x, y) = (at.col, at.row);
    let active = match (x > 0, y > 0) {
        (true, true) => "bottomRight",
        (false, true) => "bottomLeft",
        _ => "topRight",
    };
    let mut s = format!("<{p}pane");
    if x > 0 {
        s.push_str(&format!(" xSplit=\"{x}\""));
    }
    if y > 0 {
        s.push_str(&format!(" ySplit=\"{y}\""));
    }
    s.push_str(&format!(
        " topLeftCell=\"{a}\" activePane=\"{active}\" state=\"frozen\"/>"
    ));
    if x > 0 && y > 0 {
        s.push_str(&format!(
            "<{p}selection pane=\"topRight\"/><{p}selection pane=\"bottomLeft\"/>"
        ));
    }
    s.push_str(&format!(
        "<{p}selection pane=\"{active}\" activeCell=\"{a}\" sqref=\"{a}\"/>"
    ));
    s
}

/// The sheet's view with `pane` in place of its pane and selections (the other children stay).
fn rewrite(doc: &str, view: &El, pane: &str, any: bool, from_a1: bool, edits: &mut Edits) {
    // Shown from A1: the rows frozen are those from the top.
    if from_a1 && scan::attr(doc, view.open.clone(), "topLeftCell").is_some() {
        scan::set_attr(doc, view.open.clone(), "topLeftCell", "A1", edits);
    }
    if view.open.end == view.end {
        // `<sheetView .../>`: made a start tag with the pane in it.
        if any {
            // (The tag on its own, as a document: its topLeftCell made A1.)
            let tag = &doc[view.open.clone()];
            let mut inner = Edits::default();
            if from_a1 && scan::attr(tag, 0..tag.len(), "topLeftCell").is_some() {
                scan::set_attr(tag, 0..tag.len(), "topLeftCell", "A1", &mut inner);
            }
            let tag = inner.apply(tag);
            let head = tag.trim_end_matches('>').trim_end_matches('/').trim_end();
            edits.replace(view.open.clone(), format!("{head}>{pane}</{}>", view.name));
        }
        return;
    }
    let mut first = true;
    for child in &view.children {
        if matches!(child.local(), "pane" | "selection") {
            edits.replace(child.span(), if first { pane } else { "" });
            first = false;
        }
    }
    if first {
        edits.insert(view.inner.start, pane);
    }
}
