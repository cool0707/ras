//! Charts put on a sheet (挿入 > グラフ) and changed (グラフの種類の変更, データの選択, the title,
//! the legend): the chart's part written as Excel 2021 writes the charts its ribbon inserts
//! (`Shapes.AddChart2`), with the values of its series' cells as they are now.
//!
//! A chart is kept here as what `ras book edit`, the grid and the stand-in say of one: its kind
//! (the ones the grid draws; no 3-D, stock, surface or combined charts), its series (the cells
//! of their names, categories and values) and whether it has a title and a legend. A chart
//! that is changed is written again from that: what else Excel was told about it (colors,
//! fonts, axis options) goes back to what a new chart has.

use std::collections::HashSet;

use serde_json::{Value as Json, json};

use super::drawing::{self, A_NS};
use super::insert::{Sheet, relative};
use super::scan::{self, El};
use super::{Place, Result};
use crate::book::Book;
use crate::view::chart::Point;

const CHART_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const C_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const R_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// The size of a new chart (px): 12.7 cm × 7.62 cm, as Excel makes one.
pub(crate) const CHART_SIZE: (f64, f64) = (480.0, 288.0);

/// The kinds of charts made here, by their names in `ras book edit` and by `XlChartType`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ChartKind {
    Column,
    ColumnStacked,
    ColumnStacked100,
    Bar,
    BarStacked,
    BarStacked100,
    Line,
    LineStacked,
    LineStacked100,
    LineMarkers,
    LineMarkersStacked,
    LineMarkersStacked100,
    Pie,
    Doughnut,
    Area,
    AreaStacked,
    AreaStacked100,
    Scatter,
    ScatterLines,
    ScatterLinesNoMarkers,
    ScatterSmooth,
    ScatterSmoothNoMarkers,
    Radar,
    RadarMarkers,
    RadarFilled,
}

/// (kind, name in an edit, `XlChartType`, Excel's name of it in Japanese and in English).
const KINDS: &[(ChartKind, &str, i32, &str, &str)] = &[
    (
        ChartKind::Column,
        "column",
        51,
        "集合縦棒",
        "Clustered Column",
    ),
    (
        ChartKind::ColumnStacked,
        "columnStacked",
        52,
        "積み上げ縦棒",
        "Stacked Column",
    ),
    (
        ChartKind::ColumnStacked100,
        "columnStacked100",
        53,
        "100% 積み上げ縦棒",
        "100% Stacked Column",
    ),
    (ChartKind::Bar, "bar", 57, "集合横棒", "Clustered Bar"),
    (
        ChartKind::BarStacked,
        "barStacked",
        58,
        "積み上げ横棒",
        "Stacked Bar",
    ),
    (
        ChartKind::BarStacked100,
        "barStacked100",
        59,
        "100% 積み上げ横棒",
        "100% Stacked Bar",
    ),
    (ChartKind::Line, "line", 4, "折れ線", "Line"),
    (
        ChartKind::LineStacked,
        "lineStacked",
        63,
        "積み上げ折れ線",
        "Stacked Line",
    ),
    (
        ChartKind::LineStacked100,
        "lineStacked100",
        64,
        "100% 積み上げ折れ線",
        "100% Stacked Line",
    ),
    (
        ChartKind::LineMarkers,
        "lineMarkers",
        65,
        "マーカー付き折れ線",
        "Line with Markers",
    ),
    (
        ChartKind::LineMarkersStacked,
        "lineMarkersStacked",
        66,
        "マーカー付き積み上げ折れ線",
        "Stacked Line with Markers",
    ),
    (
        ChartKind::LineMarkersStacked100,
        "lineMarkersStacked100",
        67,
        "マーカー付き 100% 積み上げ折れ線",
        "100% Stacked Line with Markers",
    ),
    (ChartKind::Pie, "pie", 5, "円", "Pie"),
    (
        ChartKind::Doughnut,
        "doughnut",
        -4120,
        "ドーナツ",
        "Doughnut",
    ),
    (ChartKind::Area, "area", 1, "面", "Area"),
    (
        ChartKind::AreaStacked,
        "areaStacked",
        76,
        "積み上げ面",
        "Stacked Area",
    ),
    (
        ChartKind::AreaStacked100,
        "areaStacked100",
        77,
        "100% 積み上げ面",
        "100% Stacked Area",
    ),
    (ChartKind::Scatter, "scatter", -4169, "散布図", "Scatter"),
    (
        ChartKind::ScatterLines,
        "scatterLines",
        74,
        "散布図 (直線とマーカー)",
        "Scatter with Straight Lines and Markers",
    ),
    (
        ChartKind::ScatterLinesNoMarkers,
        "scatterLinesNoMarkers",
        75,
        "散布図 (直線)",
        "Scatter with Straight Lines",
    ),
    (
        ChartKind::ScatterSmooth,
        "scatterSmooth",
        72,
        "散布図 (平滑線とマーカー)",
        "Scatter with Smooth Lines and Markers",
    ),
    (
        ChartKind::ScatterSmoothNoMarkers,
        "scatterSmoothNoMarkers",
        73,
        "散布図 (平滑線)",
        "Scatter with Smooth Lines",
    ),
    (ChartKind::Radar, "radar", -4151, "レーダー", "Radar"),
    (
        ChartKind::RadarMarkers,
        "radarMarkers",
        81,
        "マーカー付きレーダー",
        "Radar with Markers",
    ),
    (
        ChartKind::RadarFilled,
        "radarFilled",
        82,
        "塗りつぶしレーダー",
        "Filled Radar",
    ),
];

impl ChartKind {
    pub fn parse(name: &str) -> Option<ChartKind> {
        KINDS.iter().find(|k| k.1 == name).map(|k| k.0)
    }

    /// The kind of an `XlChartType`.
    pub fn of_xl(n: i32) -> Option<ChartKind> {
        KINDS.iter().find(|k| k.2 == n).map(|k| k.0)
    }

    fn row(self) -> &'static (ChartKind, &'static str, i32, &'static str, &'static str) {
        KINDS
            .iter()
            .find(|k| k.0 == self)
            .expect("every kind is listed")
    }

    /// Its name in an edit (`columnStacked`).
    pub fn name(self) -> &'static str {
        self.row().1
    }

    /// Its `XlChartType`.
    pub fn xl(self) -> i32 {
        self.row().2
    }

    /// What Excel calls it.
    pub fn label(self) -> &'static str {
        let row = self.row();
        if ras_i18n::is_ja() { row.3 } else { row.4 }
    }

    /// The names an edit can give (for its messages).
    pub fn names() -> Vec<&'static str> {
        KINDS.iter().map(|k| k.1).collect()
    }

    /// A scatter chart: its series have x values where the others have categories.
    pub fn xy(self) -> bool {
        matches!(
            self,
            ChartKind::Scatter
                | ChartKind::ScatterLines
                | ChartKind::ScatterLinesNoMarkers
                | ChartKind::ScatterSmooth
                | ChartKind::ScatterSmoothNoMarkers
        )
    }

    /// Where Excel puts the legend of a new chart of the kind.
    fn legend(self) -> &'static str {
        match self {
            ChartKind::Radar | ChartKind::RadarMarkers | ChartKind::RadarFilled => "t",
            _ => "b",
        }
    }
}

/// A series: the cells of its name, of its categories (the x values of a scatter chart) and of
/// its values, as a formula refers to them (`Sheet1!$B$2:$B$5`).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ChartSeries {
    pub name: Option<String>,
    pub cats: Option<String>,
    pub vals: String,
}

/// The title of a chart.
#[derive(Clone, Debug, PartialEq)]
pub enum ChartTitle {
    None,
    /// Excel's own: the name of the only series, else "グラフ タイトル".
    Auto,
    Text(String),
}

/// A chart, as far as it is made and changed here.
#[derive(Clone, Debug, PartialEq)]
pub struct Chart {
    pub kind: ChartKind,
    pub series: Vec<ChartSeries>,
    pub title: ChartTitle,
    /// Where the legend is (`b`, `t`, `l`, `r`, `tr`); None: no legend.
    pub legend: Option<String>,
}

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
                            name: part("name"),
                            cats: part("categories"),
                            vals: part("values").ok_or(ras_i18n::tr!(
                                "`series` の各系列に `values`（値のセル範囲）がありません",
                                "A series of `series` has no `values` (the cells of its values)"
                            ))?,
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

impl Chart {
    /// What the grid, `ras book dump` and the stand-in are told of a chart: `{ type, xlType,
    /// label, series: [{ name, categories, values }], title: text | true | false, legend }`.
    pub(crate) fn json(&self) -> Json {
        json!({
            "type": self.kind.name(),
            "xlType": self.kind.xl(),
            "label": self.kind.label(),
            "series": self.series.iter().map(|s| json!({ "name": s.name, "categories": s.cats, "values": s.vals })).collect::<Vec<_>>(),
            "title": match &self.title {
                ChartTitle::None => json!(false),
                ChartTitle::Auto => json!(true),
                ChartTitle::Text(t) => json!(t),
            },
            "legend": self.legend.as_deref().map(legend_name),
        })
    }
}

// ---------------------------------------------------------------------------- reading

fn find<'a, 'd>(el: &'a El<'d>, name: &str) -> Option<&'a El<'d>> {
    el.children.iter().find_map(|c| {
        if c.local() == name {
            Some(c)
        } else {
            find(c, name)
        }
    })
}

/// The chart of a chart part's XML; None for the charts that are not made here (several kinds
/// in one, 3-D, stock, bubble, surface charts, series of values written in the chart).
pub(crate) fn read(doc: &str) -> Option<Chart> {
    let root = scan::tree(doc, &[])?;
    let chart = root.child("chart")?;
    let plot = chart.child("plotArea")?;
    let groups: Vec<&El> = plot
        .children
        .iter()
        .filter(|c| c.local().ends_with("Chart"))
        .collect();
    let [g] = groups.as_slice() else {
        return None;
    };
    let val = |el: &El, name: &str| el.child(name).and_then(|c| c.attr(doc, "val"));
    let on = |v: Option<String>| v.is_none_or(|v| v == "1" || v == "true");
    let sers: Vec<&El> = g.children.iter().filter(|c| c.local() == "ser").collect();
    let grouping = val(g, "grouping").unwrap_or_default();
    let stacked = |plain, stacked, percent| match grouping.as_str() {
        "stacked" => stacked,
        "percentStacked" => percent,
        _ => plain,
    };
    // (Lines without markers: the first series says none.)
    let markers = match sers.first() {
        Some(s) => s
            .child("marker")
            .is_none_or(|m| val(m, "symbol").as_deref() != Some("none")),
        None => g.child("marker").is_some_and(|m| on(m.attr(doc, "val"))),
    };
    let kind = match g.local() {
        "barChart" if val(g, "barDir").as_deref() == Some("bar") => stacked(
            ChartKind::Bar,
            ChartKind::BarStacked,
            ChartKind::BarStacked100,
        ),
        "barChart" => stacked(
            ChartKind::Column,
            ChartKind::ColumnStacked,
            ChartKind::ColumnStacked100,
        ),
        "lineChart" if markers => stacked(
            ChartKind::LineMarkers,
            ChartKind::LineMarkersStacked,
            ChartKind::LineMarkersStacked100,
        ),
        "lineChart" => stacked(
            ChartKind::Line,
            ChartKind::LineStacked,
            ChartKind::LineStacked100,
        ),
        "pieChart" => ChartKind::Pie,
        "doughnutChart" => ChartKind::Doughnut,
        "areaChart" => stacked(
            ChartKind::Area,
            ChartKind::AreaStacked,
            ChartKind::AreaStacked100,
        ),
        "scatterChart" => {
            let smooth = val(g, "scatterStyle").is_some_and(|s| s.starts_with("smooth"));
            // (Markers alone: the line of the first series has no fill.)
            let no_line = sers.first().is_some_and(|s| {
                s.child("spPr")
                    .and_then(|p| p.child("ln"))
                    .is_some_and(|l| l.child("noFill").is_some())
            });
            match (smooth, markers, no_line) {
                // (A chart without series has none of them: what Excel adds as a scatter chart.)
                _ if sers.is_empty() && !smooth => ChartKind::Scatter,
                (_, true, true) => ChartKind::Scatter,
                (true, true, _) => ChartKind::ScatterSmooth,
                (true, false, _) => ChartKind::ScatterSmoothNoMarkers,
                (false, true, _) => ChartKind::ScatterLines,
                (false, false, _) => ChartKind::ScatterLinesNoMarkers,
            }
        }
        "radarChart" => match val(g, "radarStyle").as_deref() {
            Some("filled") => ChartKind::RadarFilled,
            _ if markers => ChartKind::RadarMarkers,
            _ => ChartKind::Radar,
        },
        _ => return None,
    };
    let formula = |el: Option<&El>| -> Option<String> {
        find(el?, "f")
            .map(|f| scan::unescape(&doc[f.inner.clone()]))
            .filter(|f| !f.trim().is_empty())
    };
    let mut series = Vec::new();
    for s in &sers {
        let values = s.child("val").or_else(|| s.child("yVal"));
        series.push(ChartSeries {
            name: formula(s.child("tx")),
            cats: formula(s.child("cat").or_else(|| s.child("xVal"))),
            // (Values written in the chart itself cannot be kept.)
            vals: formula(values)?,
        });
    }
    let title = match chart.child("title") {
        None => ChartTitle::None,
        Some(t) => match t.child("tx").and_then(|tx| tx.child("rich")) {
            Some(rich) => {
                let mut text = String::new();
                let mut runs = Vec::new();
                collect(rich, "t", &mut runs);
                for r in runs {
                    text.push_str(&scan::unescape(&doc[r.inner.clone()]));
                }
                ChartTitle::Text(text)
            }
            None => ChartTitle::Auto,
        },
    };
    let legend = chart
        .child("legend")
        .map(|l| val(l, "legendPos").unwrap_or_else(|| "r".to_string()));
    Some(Chart {
        kind,
        series,
        title,
        legend,
    })
}

fn collect<'a, 'd>(el: &'a El<'d>, name: &str, out: &mut Vec<&'a El<'d>>) {
    for c in &el.children {
        if c.local() == name {
            out.push(c);
        } else {
            collect(c, name, out);
        }
    }
}

// ---------------------------------------------------------------------------- writing

const NONE: &str = "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>";
const GRAY: &str = "<a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"15000\"/><a:lumOff val=\"85000\"/></a:schemeClr></a:solidFill>";
const GRAY25: &str = "<a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"25000\"/><a:lumOff val=\"75000\"/></a:schemeClr></a:solidFill>";
const NO_LABELS: &str = "<c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/>";

/// The properties of a text of the chart: its size (1/100 pt), turned or not.
fn def_rpr(size: u32) -> String {
    format!(
        "<a:defRPr sz=\"{size}\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" kern=\"1200\"{} baseline=\"0\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"65000\"/><a:lumOff val=\"35000\"/></a:schemeClr></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr>",
        if size == 1400 { " spc=\"0\"" } else { "" }
    )
}

fn body_pr(rot: &str) -> String {
    format!(
        "<a:bodyPr rot=\"{rot}\" spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" anchor=\"ctr\" anchorCtr=\"1\"/>"
    )
}

fn tx_pr(size: u32, rot: &str, lang: &str) -> String {
    format!(
        "<c:txPr>{}<a:lstStyle/><a:p><a:pPr>{}</a:pPr><a:endParaRPr lang=\"{lang}\"/></a:p></c:txPr>",
        body_pr(rot),
        def_rpr(size)
    )
}

/// The color of the `n`th series or point (from 0): the theme's six accents, then darker and
/// lighter ones, as Excel goes on.
fn accent(n: usize) -> String {
    let base = n % 6 + 1;
    let tone = match (n / 6) % 4 {
        0 => "",
        1 => "<a:lumMod val=\"60000\"/>",
        2 => "<a:lumMod val=\"80000\"/><a:lumOff val=\"20000\"/>",
        _ => "<a:lumMod val=\"80000\"/>",
    };
    if tone.is_empty() {
        format!("<a:schemeClr val=\"accent{base}\"/>")
    } else {
        format!("<a:schemeClr val=\"accent{base}\">{tone}</a:schemeClr>")
    }
}

/// A reference with the values of its cells: as texts (`strRef`), or (`numbers`, or every cell
/// with something a number) as numbers (`numRef`).
fn reference(formula: &str, points: Option<&[Point]>, numbers: bool) -> String {
    let f = scan::escape(formula);
    let Some(points) = points else {
        return if numbers {
            format!("<c:numRef><c:f>{f}</c:f></c:numRef>")
        } else {
            format!("<c:strRef><c:f>{f}</c:f></c:strRef>")
        };
    };
    let filled: Vec<&Point> = points.iter().filter(|p| !p.text.is_empty()).collect();
    let numeric = numbers || (!filled.is_empty() && filled.iter().all(|p| p.number.is_some()));
    if numeric {
        let format = points
            .iter()
            .map(|p| p.format.as_str())
            .find(|f| !f.is_empty())
            .unwrap_or("General");
        let mut out = format!(
            "<c:numRef><c:f>{f}</c:f><c:numCache><c:formatCode>{}</c:formatCode><c:ptCount val=\"{}\"/>",
            scan::escape(format),
            points.len()
        );
        for (i, p) in points.iter().enumerate() {
            if let Some(n) = p.number {
                out.push_str(&format!(
                    "<c:pt idx=\"{i}\"><c:v>{}</c:v></c:pt>",
                    super::number(n)
                ));
            }
        }
        out + "</c:numCache></c:numRef>"
    } else {
        let mut out = format!(
            "<c:strRef><c:f>{f}</c:f><c:strCache><c:ptCount val=\"{}\"/>",
            points.len()
        );
        for (i, p) in points.iter().enumerate() {
            if !p.text.is_empty() {
                out.push_str(&format!(
                    "<c:pt idx=\"{i}\"><c:v>{}</c:v></c:pt>",
                    scan::escape(&p.text)
                ));
            }
        }
        out + "</c:strCache></c:strRef>"
    }
}

/// The XML of a chart part. `points`: the cells of a reference, as they are now.
pub(crate) fn xml(
    chart: &Chart,
    points: &mut dyn FnMut(&str) -> Option<Vec<Point>>,
    japanese: bool,
) -> String {
    use ChartKind as K;
    let lang = if japanese { "ja-JP" } else { "en-US" };
    let kind = chart.kind;
    let line_like = matches!(
        kind,
        K::Line
            | K::LineStacked
            | K::LineStacked100
            | K::LineMarkers
            | K::LineMarkersStacked
            | K::LineMarkersStacked100
            | K::Radar
            | K::RadarMarkers
    );
    let markers = matches!(
        kind,
        K::LineMarkers
            | K::LineMarkersStacked
            | K::LineMarkersStacked100
            | K::RadarMarkers
            | K::Scatter
            | K::ScatterLines
            | K::ScatterSmooth
    );
    let pie = matches!(kind, K::Pie | K::Doughnut);
    let marker = |n: usize| {
        if markers {
            format!(
                "<c:marker><c:symbol val=\"circle\"/><c:size val=\"5\"/><c:spPr><a:solidFill>{0}</a:solidFill><a:ln w=\"9525\"><a:solidFill>{0}</a:solidFill></a:ln><a:effectLst/></c:spPr></c:marker>",
                accent(n)
            )
        } else {
            "<c:marker><c:symbol val=\"none\"/></c:marker>".to_string()
        }
    };
    let mut series = String::new();
    for (n, s) in chart.series.iter().enumerate() {
        let values = points(&s.vals);
        series.push_str(&format!(
            "<c:ser><c:idx val=\"{n}\"/><c:order val=\"{n}\"/>"
        ));
        if let Some(name) = &s.name {
            series.push_str(&format!(
                "<c:tx>{}</c:tx>",
                reference(name, points(name).as_deref(), false)
            ));
        }
        let fill = format!(
            "<c:spPr><a:solidFill>{}</a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>",
            accent(n)
        );
        let stroke = |width: u32, shown: bool| {
            format!(
                "<c:spPr><a:ln w=\"{width}\" cap=\"rnd\">{}<a:round/></a:ln><a:effectLst/></c:spPr>",
                if shown {
                    format!("<a:solidFill>{}</a:solidFill>", accent(n))
                } else {
                    "<a:noFill/>".to_string()
                }
            )
        };
        if pie {
            let count = values.as_ref().map_or(0, Vec::len);
            for i in 0..count {
                series.push_str(&format!(
                    "<c:dPt><c:idx val=\"{i}\"/><c:bubble3D val=\"0\"/><c:spPr><a:solidFill>{}</a:solidFill><a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill></a:ln><a:effectLst/></c:spPr></c:dPt>",
                    accent(i)
                ));
            }
        } else if kind.xy() {
            series.push_str(&stroke(19050, kind != K::Scatter));
            series.push_str(&marker(n));
        } else if line_like {
            series.push_str(&stroke(28575, true));
            series.push_str(&marker(n));
        } else {
            series.push_str(&fill);
            if matches!(
                kind,
                K::Column
                    | K::ColumnStacked
                    | K::ColumnStacked100
                    | K::Bar
                    | K::BarStacked
                    | K::BarStacked100
            ) {
                series.push_str("<c:invertIfNegative val=\"0\"/>");
            }
        }
        let (cat, val) = if kind.xy() {
            ("xVal", "yVal")
        } else {
            ("cat", "val")
        };
        if let Some(cats) = &s.cats {
            series.push_str(&format!(
                "<c:{cat}>{}</c:{cat}>",
                reference(cats, points(cats).as_deref(), false)
            ));
        }
        series.push_str(&format!(
            "<c:{val}>{}</c:{val}>",
            reference(&s.vals, values.as_deref(), true)
        ));
        if kind.xy() {
            let smooth = matches!(kind, K::ScatterSmooth | K::ScatterSmoothNoMarkers);
            series.push_str(&format!("<c:smooth val=\"{}\"/>", u8::from(smooth)));
        } else if matches!(
            kind,
            K::Line
                | K::LineStacked
                | K::LineStacked100
                | K::LineMarkers
                | K::LineMarkersStacked
                | K::LineMarkersStacked100
        ) {
            series.push_str("<c:smooth val=\"0\"/>");
        }
        series.push_str("</c:ser>");
    }
    let labels = format!("<c:dLbls>{NO_LABELS}</c:dLbls>");
    let (ax1, ax2) = ("111111111", "222222222");
    let axes = format!("<c:axId val=\"{ax1}\"/><c:axId val=\"{ax2}\"/>");
    let grouping = |plain: &str| match kind {
        K::ColumnStacked
        | K::BarStacked
        | K::LineStacked
        | K::LineMarkersStacked
        | K::AreaStacked => "stacked".to_string(),
        K::ColumnStacked100
        | K::BarStacked100
        | K::LineStacked100
        | K::LineMarkersStacked100
        | K::AreaStacked100 => "percentStacked".to_string(),
        _ => plain.to_string(),
    };
    let percent = grouping("") == "percentStacked";
    let group = match kind {
        K::Column
        | K::ColumnStacked
        | K::ColumnStacked100
        | K::Bar
        | K::BarStacked
        | K::BarStacked100 => {
            let across = matches!(kind, K::Bar | K::BarStacked | K::BarStacked100);
            let gaps = match (grouping("clustered").as_str(), across) {
                ("clustered", false) => "<c:gapWidth val=\"219\"/><c:overlap val=\"-27\"/>",
                ("clustered", true) => "<c:gapWidth val=\"182\"/>",
                _ => "<c:gapWidth val=\"150\"/><c:overlap val=\"100\"/>",
            };
            format!(
                "<c:barChart><c:barDir val=\"{}\"/><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{series}{labels}{gaps}{axes}</c:barChart>",
                if across { "bar" } else { "col" },
                grouping("clustered")
            )
        }
        K::Line
        | K::LineStacked
        | K::LineStacked100
        | K::LineMarkers
        | K::LineMarkersStacked
        | K::LineMarkersStacked100 => format!(
            "<c:lineChart><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{series}{labels}{}<c:smooth val=\"0\"/>{axes}</c:lineChart>",
            grouping("standard"),
            if markers { "<c:marker val=\"1\"/>" } else { "" }
        ),
        K::Pie => format!(
            "<c:pieChart><c:varyColors val=\"1\"/>{series}<c:dLbls>{NO_LABELS}<c:showLeaderLines val=\"1\"/></c:dLbls><c:firstSliceAng val=\"0\"/></c:pieChart>"
        ),
        K::Doughnut => format!(
            "<c:doughnutChart><c:varyColors val=\"1\"/>{series}<c:dLbls>{NO_LABELS}<c:showLeaderLines val=\"1\"/></c:dLbls><c:firstSliceAng val=\"0\"/><c:holeSize val=\"75\"/></c:doughnutChart>"
        ),
        K::Area | K::AreaStacked | K::AreaStacked100 => format!(
            "<c:areaChart><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{series}{labels}{axes}</c:areaChart>",
            grouping("standard")
        ),
        K::Scatter
        | K::ScatterLines
        | K::ScatterLinesNoMarkers
        | K::ScatterSmooth
        | K::ScatterSmoothNoMarkers => format!(
            "<c:scatterChart><c:scatterStyle val=\"{}\"/><c:varyColors val=\"0\"/>{series}{labels}{axes}</c:scatterChart>",
            if matches!(kind, K::ScatterSmooth | K::ScatterSmoothNoMarkers) {
                "smoothMarker"
            } else {
                "lineMarker"
            }
        ),
        K::Radar | K::RadarMarkers | K::RadarFilled => format!(
            "<c:radarChart><c:radarStyle val=\"{}\"/><c:varyColors val=\"0\"/>{series}{labels}{axes}</c:radarChart>",
            if kind == K::RadarFilled {
                "filled"
            } else {
                "marker"
            }
        ),
    };
    let line = |color: &str| {
        format!("<a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{color}<a:round/></a:ln>")
    };
    let scaling = "<c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/>";
    let ticks = "<c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/>";
    let grid = format!(
        "<c:majorGridlines><c:spPr>{}<a:effectLst/></c:spPr></c:majorGridlines>",
        line(GRAY)
    );
    let text = tx_pr(900, "-60000000", lang);
    let across = matches!(kind, K::Bar | K::BarStacked | K::BarStacked100);
    let area = matches!(kind, K::Area | K::AreaStacked | K::AreaStacked100);
    let axes_xml = if pie {
        String::new()
    } else if kind.xy() {
        let own = format!("<c:spPr><a:noFill/>{}<a:effectLst/></c:spPr>", line(GRAY25));
        format!(
            "<c:valAx><c:axId val=\"{ax1}\"/>{scaling}<c:axPos val=\"b\"/>{grid}{ticks}{own}{text}<c:crossAx val=\"{ax2}\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"midCat\"/></c:valAx>\
             <c:valAx><c:axId val=\"{ax2}\"/>{scaling}<c:axPos val=\"l\"/>{grid}<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/>{ticks}{own}{text}<c:crossAx val=\"{ax1}\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"midCat\"/></c:valAx>"
        )
    } else {
        let cat_ticks = if area {
            "<c:majorTickMark val=\"out\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/>"
        } else {
            ticks
        };
        format!(
            "<c:catAx><c:axId val=\"{ax1}\"/>{scaling}<c:axPos val=\"{}\"/><c:numFmt formatCode=\"General\" sourceLinked=\"1\"/>{cat_ticks}<c:spPr><a:noFill/>{}<a:effectLst/></c:spPr>{text}<c:crossAx val=\"{ax2}\"/><c:crosses val=\"autoZero\"/><c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/></c:catAx>\
             <c:valAx><c:axId val=\"{ax2}\"/>{scaling}<c:axPos val=\"{}\"/>{grid}<c:numFmt formatCode=\"{}\" sourceLinked=\"1\"/>{ticks}{NONE}{text}<c:crossAx val=\"{ax1}\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"{}\"/></c:valAx>",
            if across { "l" } else { "b" },
            line(GRAY),
            if across { "b" } else { "l" },
            if percent { "0%" } else { "General" },
            if area { "midCat" } else { "between" }
        )
    };
    let title = match &chart.title {
        ChartTitle::None => "<c:autoTitleDeleted val=\"1\"/>".to_string(),
        ChartTitle::Auto => format!(
            "<c:title><c:overlay val=\"0\"/>{NONE}{}</c:title><c:autoTitleDeleted val=\"0\"/>",
            tx_pr(1400, "0", lang)
        ),
        ChartTitle::Text(t) => {
            let paragraphs: String = t
                .replace("\r\n", "\n")
                .split('\n')
                .map(|l| {
                    format!(
                        "<a:p><a:pPr>{}</a:pPr><a:r><a:rPr lang=\"{lang}\" altLang=\"en-US\"/><a:t>{}</a:t></a:r></a:p>",
                        def_rpr(1400),
                        scan::escape(l)
                    )
                })
                .collect();
            format!(
                "<c:title><c:tx><c:rich>{}<a:lstStyle/>{paragraphs}</c:rich></c:tx><c:overlay val=\"0\"/>{NONE}{}</c:title><c:autoTitleDeleted val=\"0\"/>",
                body_pr("0"),
                tx_pr(1400, "0", lang)
            )
        }
    };
    let legend = match &chart.legend {
        None => String::new(),
        Some(pos) => format!(
            "<c:legend><c:legendPos val=\"{}\"/><c:overlay val=\"0\"/>{NONE}{}</c:legend>",
            if pos.is_empty() {
                kind.legend()
            } else {
                pos.as_str()
            },
            tx_pr(900, "0", lang)
        ),
    };
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<c:chartSpace xmlns:c=\"{C_NS}\" xmlns:a=\"{A_NS}\" xmlns:r=\"{R_NS}\"><c:date1904 val=\"0\"/><c:lang val=\"{lang}\"/><c:roundedCorners val=\"0\"/><c:chart>{title}<c:plotArea><c:layout/>{group}{axes_xml}{NONE}</c:plotArea>{legend}<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart><c:spPr><a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill>{}<a:effectLst/></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang=\"{lang}\"/></a:p></c:txPr><c:printSettings><c:headerFooter/><c:pageMargins b=\"0.75\" l=\"0.7\" r=\"0.7\" t=\"0.75\" header=\"0.3\" footer=\"0.3\"/><c:pageSetup/></c:printSettings></c:chartSpace>",
        line(GRAY)
    )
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
            let model = read(&doc).ok_or_else(|| {
                ras_i18n::trf!(
                    "グラフ `{name}` は、ここでは変更できない種類です（複合グラフ・3-D・株価・バブルなど。Excel で変更してください）",
                    "The chart `{name}` is of a kind that cannot be changed here (combined, 3-D, stock, bubble charts and so on; change it in Excel)"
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
            book.chart_series(at, *range, edit.by_rows, kind.xy()).0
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
    Ok(xml(&model, &mut points, japanese))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn points(_: &str) -> Option<Vec<Point>> {
        let n = |x: f64| Point {
            number: Some(x),
            text: x.to_string(),
            format: "General".into(),
        };
        Some(vec![n(1.0), n(2.0)])
    }

    #[test]
    fn a_chart_written_is_read_back_the_same() {
        for (kind, name, xl, ..) in KINDS {
            assert_eq!(ChartKind::parse(name), Some(*kind));
            assert_eq!(ChartKind::of_xl(*xl), Some(*kind));
            let chart = Chart {
                kind: *kind,
                series: vec![
                    ChartSeries {
                        name: Some("Sheet1!$B$1".into()),
                        cats: Some("Sheet1!$A$2:$A$3".into()),
                        vals: "Sheet1!$B$2:$B$3".into(),
                    },
                    ChartSeries {
                        name: None,
                        cats: None,
                        vals: "'My Sheet'!$C$2:$C$3".into(),
                    },
                ],
                title: ChartTitle::Text("売上 <2026>".into()),
                legend: Some("r".into()),
            };
            let doc = xml(&chart, &mut points, true);
            assert_eq!(read(&doc).as_ref(), Some(&chart), "{name}: {doc}");
            let plain = Chart {
                title: ChartTitle::None,
                legend: None,
                ..chart.clone()
            };
            assert_eq!(
                read(&xml(&plain, &mut points, false)),
                Some(plain),
                "{name}"
            );
        }
    }
}
