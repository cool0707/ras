//! What a sheet keeps of how it is shown and printed, written as Excel writes it: its view
//! (表示 > ブックの表示・表示・ズーム: the page break preview, the gridlines, the headings, the
//! zoom), its print area and page breaks (ページ レイアウト > ページ設定), and what an advanced
//! filter (データ > 詳細設定) leaves on it (its names, the sheet in filter mode).

use gridcraft_core::{CellRef, RangeRef};

use super::insert::{Sheet, place};
use super::scan::{self, Edits, El};
use super::{Pack, Result, WORKBOOK};

/// How a sheet is shown (`sheetView`): None leaves a setting as it is.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ViewChange {
    /// The zoom (10 to 400) of the view it is shown in (after `mode`).
    pub zoom: Option<u32>,
    pub mode: Option<ViewMode>,
    pub gridlines: Option<bool>,
    pub headings: Option<bool>,
}

/// 表示 > ブックの表示: 標準, 改ページ プレビュー, ページ レイアウト.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum ViewMode {
    Normal,
    PageBreakPreview,
    PageLayout,
}

impl ViewMode {
    pub fn parse(text: &str) -> Option<ViewMode> {
        match text {
            "normal" => Some(ViewMode::Normal),
            "pageBreakPreview" => Some(ViewMode::PageBreakPreview),
            "pageLayout" => Some(ViewMode::PageLayout),
            _ => None,
        }
    }

    fn attr(self) -> Option<&'static str> {
        match self {
            ViewMode::Normal => None,
            ViewMode::PageBreakPreview => Some("pageBreakPreview"),
            ViewMode::PageLayout => Some("pageLayout"),
        }
    }

    /// The attribute of the zoom each view keeps for itself.
    fn zoom_attr(self) -> &'static str {
        match self {
            ViewMode::Normal => "zoomScaleNormal",
            ViewMode::PageBreakPreview => "zoomScaleSheetLayoutView",
            ViewMode::PageLayout => "zoomScalePageLayoutView",
        }
    }

    /// The zoom Excel shows a view at the first time: 60% for the page break preview.
    fn first_zoom(self) -> u32 {
        match self {
            ViewMode::PageBreakPreview => 60,
            _ => 100,
        }
    }
}

/// ページ レイアウト > 改ページ: a break put above and left of a cell, taken away there, or all
/// of them taken away.
#[derive(Clone, Debug, PartialEq)]
pub enum BreakChange {
    Insert(CellRef),
    Remove(CellRef),
    Reset,
    /// The break that starts a page at the row `from` (`columns`: at the column) dragged to
    /// `to`, or off the area printed (None), as the page break preview does it
    /// (`Book::plan_break_move`).
    Move {
        columns: bool,
        from: u32,
        to: Option<u32>,
    },
    /// The breaks of the rows (`columns`: of the columns) set by hand at `remove` taken away,
    /// one put at `add`.
    Edit {
        columns: bool,
        remove: Vec<u32>,
        add: Vec<u32>,
    },
}

/// The attributes of a start tag (as written, values escaped), each set (Some) or taken away.
pub(super) fn retag(doc: &str, el: &El, changes: &[(&str, Option<String>)]) -> String {
    let mut attrs: Vec<(String, String)> = scan::attrs(doc, el.open.clone())
        .into_iter()
        .map(|(k, v)| (k.to_string(), doc[v].to_string()))
        .collect();
    for (key, value) in changes {
        match value {
            Some(v) => match attrs.iter_mut().find(|(k, _)| k == key) {
                Some(a) => a.1 = scan::escape(v),
                None => attrs.push((key.to_string(), scan::escape(v))),
            },
            None => attrs.retain(|(k, _)| k != key),
        }
    }
    let mut tag = format!("<{}", el.name);
    for (k, v) in attrs {
        tag.push_str(&format!(" {k}=\"{v}\""));
    }
    tag.push_str(if doc[el.open.clone()].ends_with("/>") {
        "/>"
    } else {
        ">"
    });
    tag
}

pub(super) fn read_sheet<'a>(sheet: &'a Sheet) -> Result<El<'a>> {
    scan::tree(&sheet.doc, &["sheetData", "extLst"])
        .ok_or_else(|| ras_i18n::trf!("{} を読み取れません", "Cannot read {}", sheet.part))
}

/// The file with the view of the sheet changed as `change` says (its first `sheetView`).
pub(super) fn view(bytes: &[u8], sheet: &str, change: &ViewChange) -> Result<Vec<u8>> {
    if let Some(z) = change.zoom.filter(|z| !(10..=400).contains(z)) {
        return Err(ras_i18n::trf!(
            "表示倍率 {z} は指定できません（10 から 400）",
            "The zoom {z} is not allowed (10 to 400)"
        ));
    }
    let s = Sheet::open(bytes, sheet)?;
    let root = read_sheet(&s)?;
    let p = scan::prefix(root.name);
    let doc = &s.doc;
    let mut edits = Edits::default();
    let found = root.child("sheetViews").and_then(|v| v.child("sheetView"));
    let attr = |k: &str| found.and_then(|v| v.attr(doc, k));
    let zoom_of = |k: &str| {
        attr(k)
            .and_then(|z| z.parse::<u32>().ok())
            .filter(|z| (10..=400).contains(z))
    };
    let now = match attr("view").as_deref() {
        Some("pageBreakPreview") => ViewMode::PageBreakPreview,
        Some("pageLayout") => ViewMode::PageLayout,
        _ => ViewMode::Normal,
    };
    let mut changes: Vec<(&str, Option<String>)> = Vec::new();
    let mut mode = now;
    let mut zoom = zoom_of("zoomScale").unwrap_or(100);
    if let Some(next) = change.mode.filter(|m| *m != now) {
        // Each view keeps its own zoom: the one left keeps what it had.
        changes.push((now.zoom_attr(), Some(zoom.to_string())));
        zoom = zoom_of(next.zoom_attr()).unwrap_or(next.first_zoom());
        mode = next;
        changes.push(("view", next.attr().map(str::to_string)));
    }
    if let Some(z) = change.zoom {
        zoom = z;
    }
    if change.mode.is_some_and(|m| m != now) || change.zoom.is_some() {
        // (100% in the normal view: nothing written, as Excel writes it.)
        let plain = mode == ViewMode::Normal && zoom == 100;
        changes.push(("zoomScale", (zoom != 100).then(|| zoom.to_string())));
        changes.push((mode.zoom_attr(), (!plain).then(|| zoom.to_string())));
    }
    if let Some(on) = change.gridlines {
        changes.push(("showGridLines", (!on).then(|| "0".to_string())));
    }
    if let Some(on) = change.headings {
        changes.push(("showRowColHeaders", (!on).then(|| "0".to_string())));
    }
    match found {
        Some(v) => edits.replace(v.open.clone(), retag(doc, v, &changes)),
        None => {
            let mut tag = format!("<{p}sheetView");
            for (k, v) in &changes {
                if let Some(v) = v {
                    tag.push_str(&format!(" {k}=\"{}\"", scan::escape(v)));
                }
            }
            tag.push_str(" workbookViewId=\"0\"/>");
            let xml = match root.child("sheetViews") {
                Some(views) => {
                    edits.replace(
                        views.span(),
                        format!("<{p}sheetViews>{tag}</{p}sheetViews>"),
                    );
                    None
                }
                None => Some(format!("<{p}sheetViews>{tag}</{p}sheetViews>")),
            };
            if let Some(xml) = xml {
                edits.insert(place(&root, "sheetViews"), xml);
            }
        }
    }
    if edits.is_empty() {
        return Ok(bytes.to_vec());
    }
    let doc = edits.apply(doc);
    s.finish(Some(doc))
}

/// The file with the page breaks of the sheet changed (Excel's 改ページの挿入 above and left of
/// the active cell, 改ページの解除 of the ones there, すべての改ページを解除).
pub(super) fn breaks(bytes: &[u8], sheet: &str, change: &BreakChange) -> Result<Vec<u8>> {
    let s = Sheet::open(bytes, sheet)?;
    let root = read_sheet(&s)?;
    let p = scan::prefix(root.name);
    let doc = &s.doc;
    // The breaks there are: the row (column) each starts a page at, and whether set by hand.
    let read = |name: &str| -> Vec<(u32, bool)> {
        root.child(name)
            .map(|b| {
                b.children
                    .iter()
                    .filter(|c| c.local() == "brk")
                    .filter_map(|c| {
                        let id = c.attr(doc, "id")?.parse().ok()?;
                        let man = c.attr(doc, "man").is_some_and(|m| m == "1" || m == "true");
                        Some((id, man))
                    })
                    .collect()
            })
            .unwrap_or_default()
    };
    let (mut rows, mut cols) = (read("rowBreaks"), read("colBreaks"));
    match change {
        BreakChange::Insert(at) => {
            if at.row > 0 && !rows.iter().any(|(id, _)| *id == at.row) {
                rows.push((at.row, true));
            }
            if at.col > 0 && !cols.iter().any(|(id, _)| *id == at.col) {
                cols.push((at.col, true));
            }
        }
        BreakChange::Remove(at) => {
            rows.retain(|(id, _)| *id != at.row);
            cols.retain(|(id, _)| *id != at.col);
        }
        BreakChange::Reset => {
            rows.clear();
            cols.clear();
        }
        BreakChange::Edit {
            columns,
            remove,
            add,
        } => {
            let list = if *columns { &mut cols } else { &mut rows };
            list.retain(|(id, man)| !(*man && remove.contains(id)));
            for at in add.iter().filter(|at| **at > 0) {
                list.retain(|(id, _)| id != at);
                list.push((*at, true));
            }
        }
        // (Worked out on the workbook: `apply` makes it an `Edit`.)
        BreakChange::Move { .. } => {}
    }
    rows.sort();
    cols.sort();
    let xml = |name: &str, list: &[(u32, bool)], max: u32| {
        if list.is_empty() {
            return String::new();
        }
        let manual = list.iter().filter(|(_, m)| *m).count();
        let mut out = format!(
            "<{p}{name} count=\"{}\" manualBreakCount=\"{manual}\">",
            list.len()
        );
        for (id, man) in list {
            out.push_str(&format!("<{p}brk id=\"{id}\" max=\"{max}\""));
            if *man {
                out.push_str(" man=\"1\"");
            }
            out.push_str("/>");
        }
        out + &format!("</{p}{name}>")
    };
    let mut edits = Edits::default();
    let row_xml = xml("rowBreaks", &rows, super::MAX_COLS - 1);
    let col_xml = xml("colBreaks", &cols, super::MAX_ROWS - 1);
    match (root.child("rowBreaks"), root.child("colBreaks")) {
        (Some(r), Some(c)) => {
            edits.replace(r.span(), row_xml);
            edits.replace(c.span(), col_xml);
        }
        (Some(r), None) => edits.replace(r.span(), row_xml + &col_xml),
        (None, Some(c)) => edits.replace(c.span(), row_xml + &col_xml),
        (None, None) => {
            let both = row_xml + &col_xml;
            if !both.is_empty() {
                edits.insert(place(&root, "rowBreaks"), both);
            }
        }
    }
    if edits.is_empty() {
        return Ok(bytes.to_vec());
    }
    let doc = edits.apply(doc);
    s.finish(Some(doc))
}

/// The file with what the column `column` of the sheet's filter shows written into the filter,
/// and nothing else: the rows stay shown or hidden as the file has them (a filter is not
/// applied again when it is saved, as in Excel). For the filters the workbook held cannot
/// write itself (by a color, an icon); a sheet without a filter over the column stays as it is.
pub(crate) fn filter_criterion(
    bytes: &[u8],
    sheet: &str,
    column: u32,
    criterion: &crate::book::FilterCriterion,
) -> Result<Vec<u8>> {
    let Some(inner) = crate::book::snapshot::criterion_xml(criterion) else {
        return Ok(bytes.to_vec());
    };
    let s = Sheet::open(bytes, sheet)?;
    let root = read_sheet(&s)?;
    let p = scan::prefix(root.name);
    let doc = &s.doc;
    let Some(filter) = root.child("autoFilter") else {
        return Ok(bytes.to_vec());
    };
    let range = filter
        .attr(doc, "ref")
        .and_then(|r| RangeRef::parse(&r.replace('$', "")))
        .filter(|r| r.start.col <= column && column <= r.end.col);
    let Some(range) = range else {
        return Ok(bytes.to_vec());
    };
    let offset = column - range.start.col;
    let xml = format!("<{p}filterColumn colId=\"{offset}\">{inner}</{p}filterColumn>");
    let columns: Vec<&El> = filter
        .children
        .iter()
        .filter(|c| c.local() == "filterColumn")
        .collect();
    let id = |c: &El| c.attr(doc, "colId").and_then(|i| i.parse::<u32>().ok());
    let mut edits = Edits::default();
    if let Some(old) = columns.iter().find(|c| id(c) == Some(offset)) {
        edits.replace(old.span(), xml);
    } else if filter.open.end == filter.end {
        let open = doc[filter.open.clone()].trim_end_matches("/>").trim_end();
        edits.replace(filter.span(), format!("{open}>{xml}</{}>", filter.name));
    } else {
        // (The columns in their order, before what else the filter holds.)
        let at = match columns.iter().find(|c| id(c).is_some_and(|i| i > offset)) {
            Some(next) => next.open.start,
            None => columns.last().map_or(filter.inner.start, |c| c.end),
        };
        edits.insert(at, xml);
    }
    let doc = edits.apply(doc);
    let out = s.finish(Some(doc))?;
    super::conditional::filter_formats(&out)
}

/// The file with the sheet in filter mode or no longer (`sheetPr filterMode`): Excel's
/// "クリア" (`ShowAllData`) is offered while it is.
pub(super) fn filter_mode(bytes: &[u8], sheet: &str, on: bool) -> Result<Vec<u8>> {
    let s = Sheet::open(bytes, sheet)?;
    let root = read_sheet(&s)?;
    let p = scan::prefix(root.name);
    let doc = &s.doc;
    let mut edits = Edits::default();
    match root.child("sheetPr") {
        Some(pr) => {
            let was = pr
                .attr(doc, "filterMode")
                .is_some_and(|m| m == "1" || m == "true");
            if was == on {
                return Ok(bytes.to_vec());
            }
            edits.replace(
                pr.open.clone(),
                retag(doc, pr, &[("filterMode", on.then(|| "1".to_string()))]),
            );
        }
        None if !on => return Ok(bytes.to_vec()),
        None => edits.insert(root.inner.start, format!("<{p}sheetPr filterMode=\"1\"/>")),
    }
    let doc = edits.apply(doc);
    s.finish(Some(doc))
}

/// The list an advanced filter filters in place on the sheet (the sheet in filter mode, its
/// `_FilterDatabase` without an AutoFilter), for "クリア".
pub(super) fn advanced_list(bytes: &[u8], sheet: &str) -> Result<Option<RangeRef>> {
    let s = Sheet::open(bytes, sheet)?;
    let root = read_sheet(&s)?;
    let doc = &s.doc;
    let filtered = root
        .child("sheetPr")
        .and_then(|pr| pr.attr(doc, "filterMode"))
        .is_some_and(|m| m == "1" || m == "true");
    if !filtered || root.child("autoFilter").is_some() {
        return Ok(None);
    }
    let Some(text) = own_name(bytes, sheet, "_xlnm._FilterDatabase")? else {
        return Ok(None);
    };
    let area = text.rsplit_once('!').map_or(text.as_str(), |(_, r)| r);
    Ok(RangeRef::parse(&area.replace('$', "")))
}

/// What the sheet's own name `name` (`_xlnm._FilterDatabase`...) refers to, as the file writes
/// it.
pub(super) fn own_name(bytes: &[u8], sheet: &str, name: &str) -> Result<Option<String>> {
    let mut pack = Pack::open(bytes)?;
    let doc = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let root = scan::tree(&doc, &[]).ok_or(ras_i18n::tr!(
        "xl/workbook.xml を読み取れません",
        "Cannot read xl/workbook.xml"
    ))?;
    let index = sheet_index(&doc, &root, sheet)?;
    Ok(root.child("definedNames").and_then(|names| {
        names
            .children
            .iter()
            .find(|n| {
                n.attr(&doc, "name")
                    .is_some_and(|x| x.eq_ignore_ascii_case(name))
                    && n.attr(&doc, "localSheetId").and_then(|i| i.parse().ok()) == Some(index)
            })
            .map(|n| scan::unescape(&doc[n.inner.clone()]))
    }))
}

fn sheet_index(doc: &str, root: &El, sheet: &str) -> Result<usize> {
    root.child("sheets")
        .and_then(|s| {
            s.children
                .iter()
                .filter(|c| c.local() == "sheet")
                .position(|c| {
                    c.attr(doc, "name")
                        .is_some_and(|n| n.to_lowercase() == sheet.to_lowercase())
                })
        })
        .ok_or_else(|| ras_i18n::trf!("シート `{sheet}` がありません", "No sheet `{sheet}`"))
}

/// The areas as a defined name refers to them: `Sheet1!$A$1:$D$20,Sheet1!$F$1:$F$5`.
fn refers(sheet: &str, areas: &[RangeRef]) -> String {
    let quoted = gridcraft_core::addr::quote_sheet(sheet);
    areas
        .iter()
        .map(|r| {
            let a = |c: CellRef| {
                format!(
                    "${}${}",
                    gridcraft_core::addr::col_to_letters(c.col),
                    c.row + 1
                )
            };
            if r.is_single() {
                format!("{quoted}!{}", a(r.start))
            } else {
                format!("{quoted}!{}:{}", a(r.start), a(r.end))
            }
        })
        .collect::<Vec<_>>()
        .join(",")
}

/// The file with the sheet's own name `name` (`_xlnm.Print_Area`, `_xlnm._FilterDatabase`,
/// `_xlnm.Criteria`, `_xlnm.Extract`) referring to areas of a sheet, or taken away (None).
/// `hidden`: as Excel hides `_FilterDatabase`.
pub(super) fn set_own_name(
    bytes: &[u8],
    sheet: &str,
    name: &str,
    areas: Option<(&str, &[RangeRef])>,
    hidden: bool,
) -> Result<Vec<u8>> {
    set_own_with(bytes, sheet, name, hidden, &|exact| match areas {
        Some((on, areas)) => Ok(Some(refers(&exact(on)?, areas))),
        None => Ok(None),
    })
}

/// The same for a name that refers to what `text` gives for the sheet's name as the workbook
/// writes it (`_xlnm.Print_Titles`: whole rows and columns), or taken away (None).
pub(super) fn set_own_text(
    bytes: &[u8],
    sheet: &str,
    name: &str,
    hidden: bool,
    text: &dyn Fn(&str) -> Option<String>,
) -> Result<Vec<u8>> {
    set_own_with(bytes, sheet, name, hidden, &|exact| {
        Ok(text(&exact(sheet)?))
    })
}

/// `text_of`: what the name refers to, given the names of the sheets as the workbook writes
/// them.
#[allow(clippy::type_complexity)]
fn set_own_with(
    bytes: &[u8],
    sheet: &str,
    name: &str,
    hidden: bool,
    text_of: &dyn Fn(&dyn Fn(&str) -> Result<String>) -> Result<Option<String>>,
) -> Result<Vec<u8>> {
    let mut pack = Pack::open(bytes)?;
    let doc = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let root = scan::tree(&doc, &[]).ok_or(ras_i18n::tr!(
        "xl/workbook.xml を読み取れません",
        "Cannot read xl/workbook.xml"
    ))?;
    let p = scan::prefix(root.name);
    let index = sheet_index(&doc, &root, sheet)?;
    let exact = |on: &str| -> Result<String> {
        let at = sheet_index(&doc, &root, on)?;
        Ok(root
            .child("sheets")
            .and_then(|s| {
                s.children
                    .iter()
                    .filter(|c| c.local() == "sheet")
                    .nth(at)
                    .and_then(|c| c.attr(&doc, "name"))
            })
            .unwrap_or_else(|| on.to_string()))
    };
    let text = text_of(&exact)?;
    let text = text.as_deref();
    let names = root.child("definedNames");
    let list: Vec<&El> = names
        .map(|n| {
            n.children
                .iter()
                .filter(|c| c.local() == "definedName")
                .collect()
        })
        .unwrap_or_default();
    let existing = list.iter().copied().find(|n| {
        n.attr(&doc, "name")
            .is_some_and(|x| x.eq_ignore_ascii_case(name))
            && n.attr(&doc, "localSheetId").and_then(|i| i.parse().ok()) == Some(index)
    });
    let mut edits = Edits::default();
    match (existing, text) {
        (None, None) => return Ok(bytes.to_vec()),
        (Some(el), None) => match names {
            Some(all) if list.len() == 1 => edits.replace(all.span(), ""),
            _ => edits.replace(el.span(), ""),
        },
        (Some(el), Some(text)) => edits.replace(
            el.span(),
            format!(
                "{}{}</{}>",
                {
                    let tag = &doc[el.open.clone()];
                    tag.strip_suffix("/>")
                        .map_or(tag.to_string(), |t| format!("{t}>"))
                },
                scan::escape(text),
                el.name
            ),
        ),
        (None, Some(text)) => {
            let added = format!(
                "<{p}definedName name=\"{name}\" localSheetId=\"{index}\"{}>{}</{p}definedName>",
                if hidden { " hidden=\"1\"" } else { "" },
                scan::escape(text)
            );
            match names {
                Some(all) if all.end != all.open.end => edits.insert(all.inner.end, added),
                Some(all) => edits.replace(
                    all.span(),
                    format!("<{p}definedNames>{added}</{p}definedNames>"),
                ),
                None => {
                    const BEFORE: &[&str] = &["sheets", "functionGroups", "externalReferences"];
                    let Some(last) = root
                        .children
                        .iter()
                        .rev()
                        .find(|c| BEFORE.contains(&c.local()))
                    else {
                        return Err(ras_i18n::tr!(
                            "xl/workbook.xml にシートがありません",
                            "xl/workbook.xml has no sheets"
                        )
                        .into());
                    };
                    edits.insert(
                        last.end,
                        format!("<{p}definedNames>{added}</{p}definedNames>"),
                    );
                }
            }
        }
    }
    let mut replace = std::collections::BTreeMap::new();
    replace.insert(WORKBOOK.to_string(), edits.apply(&doc).into_bytes());
    pack.rewrite(&replace, &std::collections::HashSet::new())
}

/// The sheets of the file filtered in place by an advanced filter (in filter mode, without an
/// AutoFilter): "クリア" shows their rows again.
pub(crate) fn advanced_sheets(bytes: &[u8]) -> Result<std::collections::HashSet<String>> {
    let mut pack = Pack::open(bytes)?;
    let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let parts = super::sheet_parts(&mut pack, &workbook)?;
    let mut out = std::collections::HashSet::new();
    for (name, part) in parts {
        let Some(doc) = pack.find(&part).and_then(|p| pack.text(&p).ok().flatten()) else {
            continue;
        };
        let Some(root) = scan::tree(&doc, &["sheetData", "extLst"]) else {
            continue;
        };
        let filtered = root
            .child("sheetPr")
            .and_then(|pr| pr.attr(&doc, "filterMode"))
            .is_some_and(|m| m == "1" || m == "true");
        if filtered && root.child("autoFilter").is_none() {
            out.insert(name);
        }
    }
    Ok(out)
}
