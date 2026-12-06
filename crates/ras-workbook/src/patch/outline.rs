//! Where the summaries of a sheet's groups are (データ > アウトライン > 設定: 詳細データの下,
//! 詳細データの右), kept in the sheet's `sheetPr` as Excel writes it. The groups themselves (the
//! levels of the rows and columns) are written with the cells.

use std::collections::HashMap;

use gridcraft_core::RangeRef;

use super::insert::Sheet;
use super::page::{read_sheet, retag};
use super::scan::{self, Edits};
use super::{Pack, Result, WORKBOOK};

/// `outline`: what is done to the outline of a sheet.
#[derive(Clone, Debug, PartialEq)]
pub enum OutlineChange {
    /// The details of the summary row (`columns`: column) `at` hidden or shown again
    /// (`Range.ShowDetail`; a line inside a group stands for the group's summary).
    Detail { at: u32, columns: bool, show: bool },
    /// The rows and the columns shown down to a level (1 to 8), the deeper ones hidden: the
    /// buttons 1 2 3 of the outline (`Outline.ShowLevels`). None leaves a direction as it is.
    Levels { rows: Option<u8>, cols: Option<u8> },
    /// The level (1 to 8; 1: in no group) of whole rows or columns (`Range.OutlineLevel`).
    Level {
        range: RangeRef,
        columns: bool,
        level: u8,
    },
    /// アウトラインのクリア: the rows and columns of the range (None: of the sheet) in no group.
    Clear { range: Option<RangeRef> },
    /// Where the summaries are: below the rows, right of the columns (None: as it is).
    Summary {
        below: Option<bool>,
        right: Option<bool>,
    },
}

/// What a sheet's file says that the stand-in's workbook does not read.
#[derive(Clone, Debug, PartialEq)]
pub struct SheetExtra {
    /// The summaries of the groups are below their rows, and right of their columns.
    pub summary: (bool, bool),
    /// The columns of the sheet's filter (counted from its first) that show a color or an
    /// icon (`colorFilter`, `iconFilter`).
    pub filters: Vec<(u32, crate::book::FilterCriterion)>,
}

impl Default for SheetExtra {
    fn default() -> SheetExtra {
        SheetExtra {
            summary: (true, true),
            filters: Vec::new(),
        }
    }
}

/// The color a filter shows, from the format of the styles' `dxfs` it names: a fill's
/// (`font`: read as the font's), None for one that is not a plain color (a theme's).
fn filter_color(styles: &str, dxf: usize, font: bool) -> Option<gridcraft_model::Color> {
    let root = scan::tree(styles, &[])?;
    let d = root
        .child("dxfs")?
        .children
        .iter()
        .filter(|c| c.local() == "dxf")
        .nth(dxf)?;
    let fill = d.child("fill")?.child("patternFill")?;
    let fg = fill.child("fgColor");
    if fill.attr(styles, "patternType").as_deref() == Some("none")
        || (font && fg.is_some_and(|c| c.attr(styles, "auto").is_some()))
    {
        return Some(gridcraft_model::Color::Auto);
    }
    let rgb = fg
        .and_then(|c| c.attr(styles, "rgb"))
        .or_else(|| fill.child("bgColor").and_then(|c| c.attr(styles, "rgb")))?;
    gridcraft_model::Color::from_hex(&rgb)
}

/// What Excel does not do (error 1004 in VBA; its dialog does nothing).
pub(crate) fn summary_with_table() -> &'static str {
    ras_i18n::tr!(
        "テーブルのあるシートでは、集計行・集計列の位置を変更できません（Excel でもエラーになります）",
        "Where the summary rows and columns are cannot be changed on a sheet with a table (Excel raises an error too)"
    )
}

fn off(value: Option<String>) -> bool {
    value.is_some_and(|v| v == "0" || v == "false")
}

/// [`SheetExtra`] of the sheets of the file that have something to say (by name).
pub(crate) fn sheet_extras(bytes: &[u8]) -> Result<HashMap<String, SheetExtra>> {
    let mut pack = Pack::open(bytes)?;
    let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let mut out = HashMap::new();
    for (name, part) in super::sheet_parts(&mut pack, &workbook)? {
        let Some(doc) = pack.find(&part).and_then(|p| pack.text(&p).ok().flatten()) else {
            continue;
        };
        // (`sheetPr` is the first element of a sheet.)
        let head = &doc[..doc.find("sheetData").unwrap_or(doc.len())];
        let filtered = doc.contains("colorFilter") || doc.contains("iconFilter");
        if !head.contains("outlinePr") && !filtered {
            continue;
        }
        let Some(root) = scan::tree(&doc, &["sheetData", "extLst"]) else {
            continue;
        };
        let mut extra = SheetExtra::default();
        if let Some(pr) = root.child("sheetPr").and_then(|p| p.child("outlinePr")) {
            extra.summary = (
                !off(pr.attr(&doc, "summaryBelow")),
                !off(pr.attr(&doc, "summaryRight")),
            );
        }
        if let Some(filter) = root.child("autoFilter").filter(|_| filtered) {
            let styles = pack
                .text("xl/styles.xml")
                .ok()
                .flatten()
                .unwrap_or_default();
            for column in filter
                .children
                .iter()
                .filter(|c| c.local() == "filterColumn")
            {
                let Some(offset) = column.attr(&doc, "colId").and_then(|i| i.parse().ok()) else {
                    continue;
                };
                let criterion = if let Some(c) = column.child("colorFilter") {
                    let font = off(c.attr(&doc, "cellColor"));
                    let dxf = c.attr(&doc, "dxfId").and_then(|i| i.parse().ok());
                    dxf.and_then(|d| filter_color(&styles, d, font))
                        .map(|color| {
                            if font {
                                crate::book::FilterCriterion::FontColor(color)
                            } else {
                                crate::book::FilterCriterion::FillColor(color)
                            }
                        })
                } else {
                    column
                        .child("iconFilter")
                        .map(|c| crate::book::FilterCriterion::Icon {
                            set: c.attr(&doc, "iconSet").unwrap_or_else(|| "3Arrows".into()),
                            id: c.attr(&doc, "iconId").and_then(|i| i.parse().ok()),
                        })
                };
                if let Some(criterion) = criterion {
                    extra.filters.push((offset, criterion));
                }
            }
        }
        if extra != SheetExtra::default() {
            out.insert(name, extra);
        }
    }
    Ok(out)
}

/// The file with the summaries of the sheet's groups below their rows (`below`) and right of
/// their columns (`right`), or above and left of them; None leaves one as it is.
pub(crate) fn summary(
    bytes: &[u8],
    sheet: &str,
    below: Option<bool>,
    right: Option<bool>,
) -> Result<Vec<u8>> {
    let s = Sheet::open(bytes, sheet)?;
    let root = read_sheet(&s)?;
    let p = scan::prefix(root.name);
    let doc = &s.doc;
    if root
        .child("tableParts")
        .is_some_and(|t| t.children.iter().any(|c| c.local() == "tablePart"))
    {
        return Err(summary_with_table().to_string());
    }
    // (Below and to the right is what a sheet without the attributes has.)
    let mut changes: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(on) = below {
        changes.push(("summaryBelow", (!on).then(|| "0".to_string())));
    }
    if let Some(on) = right {
        changes.push(("summaryRight", (!on).then(|| "0".to_string())));
    }
    let added = || {
        let mut tag = format!("<{p}outlinePr");
        for (k, v) in &changes {
            if let Some(v) = v {
                tag.push_str(&format!(" {k}=\"{v}\""));
            }
        }
        tag + "/>"
    };
    let adds = changes.iter().any(|(_, v)| v.is_some());
    let mut edits = Edits::default();
    match root.child("sheetPr") {
        Some(pr) => match pr.child("outlinePr") {
            Some(el) => {
                let tag = retag(doc, el, &changes);
                if tag != doc[el.open.clone()] {
                    edits.replace(el.open.clone(), tag);
                }
            }
            None if !adds => {}
            // (After the color of the tab, before `pageSetUpPr`.)
            None if doc[pr.open.clone()].ends_with("/>") => {
                let open = &doc[pr.open.clone()];
                edits.replace(
                    pr.span(),
                    format!("{}>{}</{}>", &open[..open.len() - 2], added(), pr.name),
                );
            }
            None => {
                let at = pr.child("tabColor").map_or(pr.inner.start, |c| c.end);
                edits.insert(at, added());
            }
        },
        None if adds => edits.insert(
            root.inner.start,
            format!("<{p}sheetPr>{}</{p}sheetPr>", added()),
        ),
        None => {}
    }
    if edits.is_empty() {
        return Ok(bytes.to_vec());
    }
    let doc = edits.apply(doc);
    s.finish(Some(doc))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::book::Book;

    #[test]
    fn summaries_are_written_as_excel_writes_them() {
        let bytes = Book::new_book().to_bytes().unwrap();
        assert!(sheet_extras(&bytes).unwrap().is_empty());
        let above = summary(&bytes, "Sheet1", Some(false), None).unwrap();
        let doc = |b: &[u8]| {
            let mut pack = Pack::open(b).unwrap();
            pack.text("xl/worksheets/sheet1.xml").unwrap().unwrap()
        };
        assert!(
            doc(&above).contains("<outlinePr summaryBelow=\"0\"/></sheetPr>"),
            "{}",
            doc(&above)
        );
        assert_eq!(
            sheet_extras(&above).unwrap()["Sheet1"].summary,
            (false, true)
        );
        let both = summary(&above, "Sheet1", None, Some(false)).unwrap();
        assert!(doc(&both).contains("<outlinePr summaryBelow=\"0\" summaryRight=\"0\"/>"));
        assert_eq!(
            sheet_extras(&both).unwrap()["Sheet1"].summary,
            (false, false)
        );
        let back = summary(&both, "Sheet1", Some(true), Some(true)).unwrap();
        assert!(sheet_extras(&back).unwrap().is_empty());
        // Nothing to change: the file as it is.
        assert_eq!(summary(&bytes, "Sheet1", Some(true), None).unwrap(), bytes);
    }
}
