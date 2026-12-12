//! Charts put on a sheet (挿入 > グラフ) and changed (グラフの種類の変更, データの選択, the title,
//! the legend): the chart's part written as Excel 2021 writes the charts its ribbon inserts
//! (`Shapes.AddChart2`), with the values of its series' cells as they are now.
//!
//! A chart is kept here as what `ras book edit`, the grid and the stand-in say of one
//! (spreadsheet-core's `ChartSpec`, which writes and reads the part): its kind (no stock,
//! surface or combined charts), its series (the cells of their names, categories and values)
//! and whether it has a title and a legend. A chart that is changed is written again from that: what else Excel was told about it (colors,
//! fonts, axis options) goes back to what a new chart has.

use std::collections::HashSet;

use serde_json::{Value as Json, json};

use super::drawing;
use super::insert::{Sheet, relative};
use super::scan::{self, El};
use super::{Place, Result};
use crate::book::Book;

const CHART_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const C_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const R_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// The size of a new chart (px): 12.7 cm × 7.62 cm, as Excel makes one.
pub(crate) const CHART_SIZE: (f64, f64) = (480.0, 288.0);

pub use umya_spreadsheet::drawingml::chart_spec::{
    Categories, ChartKind, ChartSeries, ChartSpec as Chart, ChartTitle, SeriesName,
};

/// `chart`: a chart put on a sheet, or (`chart`: its name) one of the sheet changed. What is
/// None stays as the chart has it (a new chart: a clustered column chart with Excel's title
/// and legend).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ChartEdit {
    /// The chart changed, by its name.
    pub chart: Option<String>,
    /// The name of a new chart (None: as Excel names it, `グラフ 1`).
    pub name: Option<String>,
    /// The number of a new chart in the drawing (its `cNvPr`'s id), when no object has it yet:
    /// the stand-in's, whose names of the charts go by it.
    pub id: Option<u32>,
    pub kind: Option<ChartKind>,
    /// The cells of its data (on a sheet; None: the sheet of the chart), read as Excel reads the
    /// source of a chart: their first row and column as names and categories.
    pub source: Option<(Option<String>, gridcraft_core::RangeRef)>,
    /// The series are the rows of the data (None: as Excel chooses, the fewer of rows and
    /// columns).
    pub by_rows: Option<bool>,
    /// The series themselves, instead of `source`.
    pub series: Option<Vec<ChartSeries>>,
    pub title: Option<ChartTitle>,
    /// The legend's place (`bottom`, `top`, `left`, `right`, `topRight`); `Some(None)`: none.
    pub legend: Option<Option<String>>,
    pub place: Option<Place>,
}

fn legend_code(place: &str) -> Option<&'static str> {
    Some(match place {
        "bottom" | "b" => "b",
        "top" | "t" => "t",
        "left" | "l" => "l",
        "right" | "r" => "r",
        "topRight" | "tr" => "tr",
        _ => return None,
    })
}

fn legend_name(code: &str) -> &'static str {
    match code {
        "b" => "bottom",
        "t" => "top",
        "l" => "left",
        "tr" => "topRight",
        _ => "right",
    }
}

impl ChartEdit {
    /// The edit as `ras book edit` writes it: `{ "type": "line", "source": "A1:D5", "plotBy":
    /// "rows" | "columns", "series": [{ "name", "categories", "values" }], "title": text | true
    /// (Excel's own) | false, "legend": "bottom" | ... | false, "chart": the chart changed,
    /// "name": a new chart's }`.
    pub(super) fn of_json(o: &Json, place: Option<Place>) -> Result<ChartEdit> {
        let text = |key: &str| o.get(key).and_then(Json::as_str).map(str::to_string);
        let kind = match text("type") {
            None => None,
            Some(t) => Some(ChartKind::parse(&t).ok_or_else(|| {
                ras_i18n::trf!(
                    "グラフの種類 `{t}` はありません（{}）",
                    "There is no chart type `{t}` ({})",
                    ChartKind::names().join(" / ")
                )
            })?),
        };
        let source = match text("source") {
            None => None,
            Some(t) => {
                let (sheet, body) = gridcraft_core::split_sheet(t.trim().trim_start_matches('='));
                let range = gridcraft_core::RangeRef::parse(&body.replace('$', "")).ok_or_else(|| {
                    ras_i18n::trf!(
                        "`source` の範囲 `{t}` を読み取れません（A1:D5、Sheet2!A1:D5 のように指定してください）",
                        "Cannot read the range `{t}` of `source` (write it like A1:D5 or Sheet2!A1:D5)"
                    )
                })?;
                Some((sheet, range))
            }
        };
        let by_rows = match text("plotBy").as_deref() {
            None => None,
            Some("rows") => Some(true),
            Some("columns") => Some(false),
            Some(other) => {
                return Err(ras_i18n::trf!(
                    "`plotBy` の `{other}` は指定できません（rows か columns）",
                    "`plotBy` `{other}` is not allowed (rows or columns)"
                ));
            }
        };
        let series = match o.get("series") {
            None | Some(Json::Null) => None,
            Some(Json::Array(list)) => Some(
                list.iter()
                    .map(|s| {
                        let part = |key: &str| {
                            s.get(key)
                                .and_then(Json::as_str)
                                .map(|t| t.trim().trim_start_matches('=').to_string())
                                .filter(|t| !t.is_empty())
                        };
                        Ok(ChartSeries {
                            name: part("name").map(SeriesName::Cells),
                            cats: part("categories").map(Categories::Cells),
                            vals: part("values").ok_or(ras_i18n::tr!(
                                "`series` の各系列に `values`（値のセル範囲）がありません",
                                "A series of `series` has no `values` (the cells of its values)"
                            ))?,
                            sizes: part("sizes"),
                        })
                    })
                    .collect::<Result<Vec<_>>>()?,
            ),
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`series` は { \"name\", \"categories\", \"values\" } の配列です",
                    "`series` is an array of { \"name\", \"categories\", \"values\" }"
                )
                .into());
            }
        };
        let title = match o.get("title") {
            None | Some(Json::Null) => None,
            Some(Json::Bool(true)) => Some(ChartTitle::Auto),
            Some(Json::Bool(false)) => Some(ChartTitle::None),
            Some(Json::String(t)) => Some(ChartTitle::Text(t.clone())),
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`title` は文字列か true / false です",
                    "`title` is a text, true or false"
                )
                .into());
            }
        };
        let legend = match o.get("legend") {
            None | Some(Json::Null) => None,
            Some(Json::Bool(false)) => Some(None),
            Some(Json::Bool(true)) => Some(Some(String::new())),
            Some(Json::String(p)) => Some(Some(
                legend_code(p)
                    .ok_or_else(|| {
                        ras_i18n::trf!(
                            "`legend` の `{p}` は指定できません（bottom・top・left・right・topRight か false）",
                            "`legend` `{p}` is not allowed (bottom, top, left, right, topRight or false)"
                        )
                    })?
                    .to_string(),
            )),
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`legend` は位置（bottom など）か false です",
                    "`legend` is a place (bottom, ...) or false"
                )
                .into());
            }
        };
        Ok(ChartEdit {
            chart: text("chart"),
            name: text("name"),
            id: o
                .get("id")
                .and_then(Json::as_u64)
                .map(|i| i as u32)
                .filter(|i| *i >= 2),
            kind,
            source,
            by_rows,
            series,
            title,
            legend,
            place,
        })
    }
}

/// What the grid, `ras book dump` and the stand-in are told of a chart: `{ type, xlType, label,
/// series: [{ name, categories, values, sizes }], title: text | true | false, legend,
/// categoryTitle, valueTitle }`. A name that is a text (not cells) is `nameText`, categories
/// that are texts `categoryTexts`.
pub(crate) fn chart_json(chart: &Chart) -> Json {
    let series: Vec<Json> = chart
        .series
        .iter()
        .map(|s| {
            let mut o = json!({ "name": Json::Null, "categories": Json::Null, "values": s.vals });
            match &s.name {
                Some(SeriesName::Cells(r)) => o["name"] = json!(r),
                Some(SeriesName::Text(t)) => o["nameText"] = json!(t),
                None => {}
            }
            match &s.cats {
                Some(Categories::Cells(r)) => o["categories"] = json!(r),
                Some(Categories::Texts(t)) => o["categoryTexts"] = json!(t),
                None => {}
            }
            if let Some(sizes) = &s.sizes {
                o["sizes"] = json!(sizes);
            }
            o
        })
        .collect();
    let mut out = json!({
        "type": chart.kind.name(),
        "xlType": chart.kind.xl(),
        "label": chart.kind.label(ras_i18n::is_ja()),
        "series": series,
        "title": match &chart.title {
            ChartTitle::None => json!(false),
            ChartTitle::Auto => json!(true),
            ChartTitle::Text(t) => json!(t),
        },
        "legend": chart.legend.as_deref().map(legend_name),
    });
    if let Some(t) = &chart.category_title {
        out["categoryTitle"] = json!(t);
    }
    if let Some(t) = &chart.value_title {
        out["valueTitle"] = json!(t);
    }
    out
}

/// The language of the texts of a chart written (its title's and axes').
pub(crate) fn chart_lang(japanese: bool) -> &'static str {
    if japanese { "ja-JP" } else { "en-US" }
}

fn find<'a, 'd>(el: &'a El<'d>, name: &str) -> Option<&'a El<'d>> {
    el.children.iter().find_map(|c| {
        if c.local() == name {
            Some(c)
        } else {
            find(c, name)
        }
    })
}

// ---------------------------------------------------------------------------- the file

/// The charts of the sheet's drawing: (the name of the chart's frame, the name VBA has for
/// it, its chart part).
fn charts_of(s: &mut Sheet, d: &drawing::Drawing) -> Result<Vec<(String, String, String)>> {
    let rels = s.rels_of(&d.part)?;
    let Some(root) = scan::tree(&d.doc, &[]) else {
        return Ok(Vec::new());
    };
    let mut out = Vec::new();
    for anchor in drawing::units(&root).into_iter().flat_map(|u| u.anchors) {
        let Some(frame) = drawing::object_of(anchor).filter(|o| o.local() == "graphicFrame") else {
            continue;
        };
        let Some(rid) =
            find(frame, "chart").and_then(|c| super::insert::prefixed_attr(&d.doc, c, "id"))
        else {
            continue;
        };
        if let (Some(name), Some(rel)) = (
            drawing::name_of(&d.doc, anchor),
            rels.iter().find(|r| r.0 == rid),
        ) {
            let id = drawing::id_of(&d.doc, anchor).unwrap_or(0);
            let vba = crate::view::default_names::vba_name("graphicFrame", "", false, id, &name);
            out.push((name, vba, rel.2.clone()));
        }
    }
    Ok(out)
}

/// The file with a chart put on the sheet `sheet`, or one of its charts changed, as `edit`
/// says.
pub(super) fn chart(bytes: &[u8], sheet: &str, edit: &ChartEdit) -> Result<Vec<u8>> {
    let mut book = Book::open_bytes(bytes)?;
    chart_on(bytes, sheet, edit, &mut book)
}

/// [`chart`], with `book` the workbook of the file `bytes` (kept open: the cells of the
/// chart's data are read of it, with what was typed into them since).
pub(super) fn chart_on(
    bytes: &[u8],
    sheet: &str,
    edit: &ChartEdit,
    book: &mut Book,
) -> Result<Vec<u8>> {
    let japanese = super::editing_japanese_book();
    let si = book
        .find_sheet(sheet)
        .ok_or_else(|| ras_i18n::trf!("シート `{sheet}` がありません", "No sheet `{sheet}`"))?;
    let mut s = Sheet::open(bytes, sheet)?;
    // The chart as it is (one changed), with what the edit says.
    let existing = match &edit.chart {
        None => None,
        Some(name) => {
            let d = drawing::drawing_of(&mut s, false)?;
            // (By its name, else by the name VBA has for it, `Chart 1`.)
            let found = match &d {
                Some(d) => {
                    let all = charts_of(&mut s, d)?;
                    all.iter()
                        .find(|c| c.0 == *name)
                        .or_else(|| all.iter().find(|c| c.1.eq_ignore_ascii_case(name)))
                        .cloned()
                }
                None => None,
            };
            let (found_name, _, part) = found.ok_or_else(|| {
                ras_i18n::trf!(
                    "シート `{sheet}` にグラフ `{name}` はありません",
                    "The sheet `{sheet}` has no chart `{name}`"
                )
            })?;
            let doc = s
                .text(&part)?
                .ok_or_else(|| ras_i18n::trf!("{part} がありません", "{part} is missing"))?;
            let model = Chart::read(&doc).ok_or_else(|| {
                ras_i18n::trf!(
                    "グラフ `{name}` は、ここでは変更できない種類です（複合グラフ・株価・等高線など。Excel で変更してください）",
                    "The chart `{name}` is of a kind that cannot be changed here (combined, stock, surface charts and so on; change it in Excel)"
                )
            })?;
            Some((part, model, found_name))
        }
    };
    let doc = chart_doc(
        book,
        si,
        existing.as_ref().map(|(_, m, _)| m),
        edit,
        japanese,
    )?;
    if let Some((part, _, name)) = existing {
        s.put(&part, doc);
        let bytes = s.finish(None)?;
        return match &edit.place {
            Some(place) => {
                let change = super::ObjectChange {
                    place: Some(place.clone()),
                    ..Default::default()
                };
                drawing::object(&bytes, sheet, &name, &change)
            }
            None => Ok(bytes),
        };
    }
    // A new chart: its part, and its frame in the sheet's drawing.
    let sizes = drawing::sizes_of(bytes, sheet)?;
    let place = edit.place.clone().unwrap_or(Place::At {
        at: gridcraft_core::CellRef::new(0, 0),
        dx: 0.0,
        dy: 0.0,
        width: None,
        height: None,
    });
    let (x0, y0, x1, y1) = drawing::box_of(&sizes, &place, CHART_SIZE);
    let d = drawing::drawing_of(&mut s, true)?.ok_or(ras_i18n::tr!(
        "描画のパートを作れません",
        "Cannot create the drawing part"
    ))?;
    if let Some(name) = &edit.name {
        let taken: HashSet<String> = scan::tree(&d.doc, &[])
            .map(|root| {
                drawing::units(&root)
                    .into_iter()
                    .flat_map(|u| u.anchors)
                    .filter_map(|a| drawing::name_of(&d.doc, a))
                    .collect()
            })
            .unwrap_or_default();
        if name.trim().is_empty() || taken.contains(name) {
            return Err(ras_i18n::trf!(
                "名前 `{name}` は、シートのほかのオブジェクトが使っています",
                "The name `{name}` is used by another object of the sheet"
            ));
        }
    }
    let part = s.free("xl/charts/chart", ".xml");
    s.put(&part, doc);
    s.content_type(Some(&part), None, CHART_TYPE)?;
    let rid = s.add_rel_of(&d.part, "chart", &relative(&d.part, &part), false)?;
    let own_id = edit.id.filter(|i| !drawing::has_id(&d.doc, *i));
    let drawing_doc = drawing::append(&d.doc, |x, a_decl, id| {
        let id = own_id.unwrap_or(id);
        let name = match &edit.name {
            Some(name) => name.clone(),
            // (As Excel names it in the language it is shown in.)
            None => format!("{} {}", ras_i18n::tr!("グラフ", "Chart"), id - 1),
        };
        format!(
            "<{x}twoCellAnchor{a_decl}>{}{}<{x}graphicFrame macro=\"\"><{x}nvGraphicFramePr><{x}cNvPr id=\"{id}\" name=\"{}\"/><{x}cNvGraphicFramePr/></{x}nvGraphicFramePr><{x}xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></{x}xfrm><a:graphic><a:graphicData uri=\"{C_NS}\"><c:chart xmlns:c=\"{C_NS}\" xmlns:r=\"{R_NS}\" r:id=\"{rid}\"/></a:graphicData></a:graphic></{x}graphicFrame><{x}clientData/></{x}twoCellAnchor>",
            drawing::marker_xml(x, "from", &sizes, x0, y0),
            drawing::marker_xml(x, "to", &sizes, x1, y1),
            scan::escape(&name)
        )
    })?;
    s.put(&d.part, drawing_doc);
    s.finish(d.sheet_doc)
}

/// The part of a chart (its XML) as `edit` makes it: of the chart `existing` changed, or a new
/// one, on the sheet `si` of `book` (the cells of its data are read of it).
pub(crate) fn chart_doc(
    book: &mut Book,
    si: usize,
    existing: Option<&Chart>,
    edit: &ChartEdit,
    japanese: bool,
) -> Result<String> {
    let kind = edit
        .kind
        .or(existing.map(|m| m.kind))
        .unwrap_or(ChartKind::Column);
    let series = match (&edit.series, &edit.source) {
        (Some(list), _) => list.clone(),
        (None, Some((on, range))) => {
            let at = match on {
                Some(name) => book.find_sheet(name).ok_or_else(|| {
                    ras_i18n::trf!("シート `{name}` がありません", "No sheet `{name}`")
                })?,
                None => si,
            };
            book.chart_series(at, *range, edit.by_rows, kind).0
        }
        (None, None) => match existing {
            Some(m) => m.series.clone(),
            None => {
                return Err(ras_i18n::tr!(
                    "グラフのデータ（`source` のセル範囲か `series`）がありません",
                    "The chart has no data (`source`, a range of cells, or `series`)"
                )
                .into());
            }
        },
    };
    if series.len() > 255 {
        return Err(ras_i18n::tr!(
            "グラフの系列は 255 個までです",
            "A chart has 255 series at most"
        )
        .into());
    }
    let model = Chart {
        kind,
        series,
        category_title: existing.and_then(|m| m.category_title.clone()),
        value_title: existing.and_then(|m| m.value_title.clone()),
        title: edit
            .title
            .clone()
            .or(existing.map(|m| m.title.clone()))
            .unwrap_or(ChartTitle::Auto),
        legend: match (&edit.legend, existing) {
            (Some(l), _) => l.clone(),
            (None, Some(m)) => m.legend.clone(),
            (None, None) => Some(String::new()),
        },
    };
    let mut points = |r: &str| book.chart_points(si, r);
    Ok(model.xml(&mut points, chart_lang(japanese)))
}
