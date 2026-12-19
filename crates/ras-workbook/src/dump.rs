//! `ras book dump`: a workbook as text, for people and AI agents working without Excel.
//!
//! Without a sheet it is an outline (the sheets, what is on them, the formulas with those
//! filled down written once, the names); with a sheet it is the cells of a range. The ways
//! large sheets are kept short (a limit on rows and columns with the range that was written,
//! formulas of the same shape as one region) follow what xlflow does for AI agents.

use serde_json::{Value as Json, json};

use crate::book::{Book, CellInfo, RuleInfo, SheetInfo, StyleProps, Val};
use crate::extras::{self, Kind};
use crate::{CellRef, RangeRef};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Format {
    Text,
    Json,
    Csv,
    Markdown,
}

#[derive(Clone, Debug)]
pub struct Options {
    pub format: Format,
    /// Number formats and what the cells show, besides values and formulas.
    pub formats: bool,
    /// The formats of the cells (font, fill, borders) that differ from the workbook's default,
    /// cells of the same format together (not in CSV).
    pub styles: bool,
    /// The rows and columns written at most (None: all).
    pub max_rows: Option<u32>,
    pub max_cols: Option<u32>,
    /// The workbook's file and its folder: its hyperlinks, objects, windows, protection and
    /// external links are read from it (`crate::extras`).
    pub file: Option<std::sync::Arc<(Vec<u8>, String)>>,
}

impl Default for Options {
    fn default() -> Self {
        Options {
            format: Format::Text,
            formats: false,
            styles: false,
            max_rows: Some(200),
            max_cols: Some(50),
            file: None,
        }
    }
}

/// The formula regions of a sheet the outline lists at most.
const MAX_REGIONS: usize = 40;

pub fn type_name(v: &Val) -> &'static str {
    match v {
        Val::Empty => "empty",
        Val::Num(_) => "number",
        Val::Text(_) => "string",
        Val::Bool(_) => "boolean",
        Val::Date(_) => "date",
        Val::Err(_) => "error",
    }
}

fn number(n: f64) -> String {
    if n.fract() == 0.0 && n.abs() < 1e15 {
        format!("{}", n as i64)
    } else {
        format!("{n}")
    }
}

/// A value as it is written in the text form: `"text"`, `12.5`, `TRUE`, `2026-04-01`, `#N/A`.
pub fn literal(book: &mut Book, c: &CellInfo) -> String {
    match &c.value {
        Val::Empty => String::new(),
        Val::Num(n) => number(*n),
        Val::Text(s) => serde_json::to_string(s).unwrap_or_default(),
        Val::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        Val::Date(d) => book.date_text(*d),
        Val::Err(_) => c.text.clone(),
    }
}

fn json_value(book: &mut Book, c: &CellInfo) -> Json {
    match &c.value {
        Val::Empty => Json::Null,
        Val::Num(n) => json!(n),
        Val::Text(s) => json!(s),
        Val::Bool(b) => json!(b),
        Val::Date(d) => json!(book.date_text(*d)),
        Val::Err(_) => json!(c.text),
    }
}

pub fn visible_name(v: i32) -> &'static str {
    match v {
        0 => "hidden",
        2 => "veryHidden",
        _ => "visible",
    }
}

/// `kinds`: (the kind, in Japanese, in English).
fn rule_text(r: &RuleInfo, kinds: &[(&str, &str, &str)]) -> String {
    let kind = kinds
        .iter()
        .find(|(k, _, _)| *k == r.kind)
        .map(|(_, ja, en)| if ras_i18n::is_ja() { *ja } else { *en })
        .unwrap_or(r.kind.as_str());
    let mut s = format!("{} {kind}", r.ranges);
    if !r.operator.is_empty() {
        s.push_str(&format!(" {}", r.operator));
    }
    if !r.formulas.is_empty() {
        s.push_str(&format!(" {}", r.formulas.join(" / ")));
    }
    s
}

const VALIDATION_KINDS: &[(&str, &str, &str)] = &[
    ("list", "リスト", "list"),
    ("whole", "整数", "whole number"),
    ("decimal", "小数点数", "decimal"),
    ("date", "日付", "date"),
    ("time", "時刻", "time"),
    ("textLength", "文字列の長さ", "text length"),
    ("custom", "数式", "formula"),
];
const CONDITIONAL_KINDS: &[(&str, &str, &str)] = &[
    ("cellIs", "セルの値", "cell value"),
    ("expression", "数式", "formula"),
    ("colorScale", "カラー スケール", "color scale"),
    ("dataBar", "データ バー", "data bar"),
    ("iconSet", "アイコン セット", "icon set"),
    ("top10", "上位/下位", "top/bottom"),
    ("duplicateValues", "重複する値", "duplicate values"),
    ("uniqueValues", "一意の値", "unique values"),
];

fn rule_json(r: &RuleInfo) -> Json {
    let mut o = json!({ "ranges": r.ranges, "type": r.kind });
    if !r.operator.is_empty() {
        o["operator"] = json!(r.operator);
    }
    if !r.formulas.is_empty() {
        o["formulas"] = json!(r.formulas);
    }
    o
}

fn sheet_json(s: &SheetInfo) -> Json {
    json!({
        "index": s.index + 1,
        "name": s.name,
        "codeName": s.code_name,
        "visible": visible_name(s.visible),
        "usedRange": s.used_range.map(|r| r.a1()),
        "cellCount": s.cell_count,
        "formulaCount": s.formula_count,
        "mergedCells": s.merged,
        "autoFilter": s.filter,
        "tables": s.tables.iter().map(|t| json!({ "name": t.name, "range": t.range, "columns": t.columns, "totalsRow": t.totals_row })).collect::<Vec<_>>(),
        "pivotTables": s.pivots.iter().map(pivot_json).collect::<Vec<_>>(),
        "validations": s.validations.iter().map(rule_json).collect::<Vec<_>>(),
        "conditionalFormats": s.conditional.iter().map(rule_json).collect::<Vec<_>>(),
        "notes": s.notes.iter().map(|n| json!({ "cell": n.at.a1(), "text": n.text, "author": n.author })).collect::<Vec<_>>(),
        "hyperlinks": of_kind(s, Kind::Link),
        "objects": of_kind(s, Kind::Object),
        "window": of_kind(s, Kind::Window).pop(),
        "outline": of_kind(s, Kind::Outline).pop(),
        "pageSetup": of_kind(s, Kind::PageSetup).pop(),
        "comments": of_kind(s, Kind::Comment),
        "protection": of_kind(s, Kind::Protection).pop(),
    })
}

fn of_kind(s: &SheetInfo, kind: Kind) -> Vec<Json> {
    s.extras
        .iter()
        .filter(|i| i.kind == kind)
        .map(|i| i.json.clone())
        .collect()
}

/// `Book::sheet_summary`, with what `opts.file` has of the sheet (`crate::extras`).
fn summary(book: &mut Book, si: usize, opts: &Options) -> Result<SheetInfo, String> {
    let mut info = book.sheet_summary(si)?;
    if let Some(f) = &opts.file {
        info.extras = extras::sheet_items(book, &f.0, si);
    }
    Ok(info)
}

/// A pivot table as `dump --format json` gives it: where it is, its source and its fields.
fn pivot_json(p: &Json) -> Json {
    json!({
        "name": p["name"],
        "range": p["range"],
        "source": p["source"],
        "rows": p["rows"],
        "columns": p["columns"],
        "filters": p["filters"],
        "values": p["values"].as_array().map(|v| v.iter().map(|d| json!({
            "name": d["name"], "field": d["field"], "function": d["function"],
        })).collect::<Vec<_>>()),
        "layout": p["layout"],
        "style": p["style"],
    })
}

/// The line of a pivot table: `ピボットテーブル: 担当別 A3:E9（ソース: 売上、行: 担当、列: 商品、値: 合計 / 金額）`.
fn pivot_line(p: &Json, indent: &str) -> String {
    let list = |key: &str| -> String {
        p[key]
            .as_array()
            .map(|a| {
                a.iter()
                    .filter_map(Json::as_str)
                    .collect::<Vec<_>>()
                    .join(", ")
            })
            .unwrap_or_default()
    };
    let mut parts = vec![ras_i18n::trf!(
        "ソース: {}",
        "source: {}",
        p["source"].as_str().unwrap_or_default()
    )];
    for (key, ja, en) in [("rows", "行", "rows"), ("columns", "列", "columns")] {
        let l = list(key);
        if !l.is_empty() {
            parts.push(format!("{}: {l}", if ras_i18n::is_ja() { ja } else { en }));
        }
    }
    let filters: Vec<String> = p["filters"]
        .as_array()
        .into_iter()
        .flatten()
        .map(|f| match f["item"].as_str() {
            Some(i) => format!("{}={i}", f["field"].as_str().unwrap_or_default()),
            None => f["field"].as_str().unwrap_or_default().to_string(),
        })
        .collect();
    if !filters.is_empty() {
        parts.push(ras_i18n::trf!(
            "フィルター: {}",
            "filters: {}",
            filters.join(", ")
        ));
    }
    let values: Vec<&str> = p["values"]
        .as_array()
        .into_iter()
        .flatten()
        .filter_map(|v| v["name"].as_str())
        .collect();
    if !values.is_empty() {
        parts.push(ras_i18n::trf!("値: {}", "values: {}", values.join(", ")));
    }
    ras_i18n::trf!(
        "{indent}ピボットテーブル: {} {}（{}）\n",
        "{indent}Pivot table: {} {} ({})\n",
        p["name"].as_str().unwrap_or_default(),
        p["range"].as_str().unwrap_or_default(),
        parts.join(if ras_i18n::is_ja() { "、" } else { ", " })
    )
}

/// The lines about what is on a sheet besides its cells.
fn sheet_extras(s: &SheetInfo, indent: &str, out: &mut String) {
    if !s.merged.is_empty() {
        out.push_str(&ras_i18n::trf!(
            "{indent}結合セル: {}\n",
            "{indent}Merged cells: {}\n",
            s.merged.join(", ")
        ));
    }
    if let Some(f) = &s.filter {
        out.push_str(&ras_i18n::trf!(
            "{indent}フィルター: {f}\n",
            "{indent}Filter: {f}\n"
        ));
    }
    for t in &s.tables {
        out.push_str(&ras_i18n::trf!(
            "{indent}テーブル: {} {}（列: {}{}）\n",
            "{indent}Table: {} {} (columns: {}{})\n",
            t.name,
            t.range,
            t.columns.join(", "),
            if t.totals_row {
                ras_i18n::tr!("、集計行あり", ", with a totals row")
            } else {
                ""
            }
        ));
    }
    for p in &s.pivots {
        out.push_str(&pivot_line(p, indent));
    }
    for v in &s.validations {
        out.push_str(&ras_i18n::trf!(
            "{indent}入力規則: {}\n",
            "{indent}Data validation: {}\n",
            rule_text(v, VALIDATION_KINDS)
        ));
    }
    for c in &s.conditional {
        out.push_str(&ras_i18n::trf!(
            "{indent}条件付き書式: {}\n",
            "{indent}Conditional format: {}\n",
            rule_text(c, CONDITIONAL_KINDS)
        ));
    }
    for n in &s.notes {
        let text = serde_json::to_string(&n.text).unwrap_or_default();
        out.push_str(&ras_i18n::trf!(
            "{indent}メモ: {} {text}\n",
            "{indent}Note: {} {text}\n",
            n.at.a1()
        ));
    }
    for i in &s.extras {
        out.push_str(&format!("{indent}{}: {}\n", i.kind.label(), i.text));
    }
}

fn sheet_title(s: &SheetInfo) -> String {
    let mut t = s.name.clone();
    let mut notes = Vec::new();
    if let Some(c) = &s.code_name {
        notes.push(ras_i18n::trf!("コード名 {c}", "code name {c}"));
    }
    match s.visible {
        0 => notes.push(ras_i18n::tr!("非表示", "hidden").into()),
        2 => notes.push(ras_i18n::tr!("非表示（VeryHidden）", "hidden (VeryHidden)").into()),
        _ => {}
    }
    if !notes.is_empty() {
        t.push_str(&ras_i18n::trf!(
            "（{}）",
            " ({})",
            notes.join(ras_i18n::tr!("、", ", "))
        ));
    }
    t
}

/// The outline of a workbook: its sheets and names.
pub fn outline(book: &mut Book, file: &str, opts: &Options) -> Result<String, String> {
    let n = book.sheet_count();
    let mut sheets = Vec::new();
    for si in 0..n {
        let info = summary(book, si, opts)?;
        let regions = book.formula_regions(si)?;
        sheets.push((info, regions));
    }
    let names = book.names();
    let (links, protection): (Vec<extras::Item>, Vec<extras::Item>) = opts
        .file
        .as_ref()
        .map(|f| extras::book_items(book, &f.0, &f.1))
        .unwrap_or_default()
        .into_iter()
        .partition(|i| i.kind == Kind::ExternalLink);
    let scope =
        |book: &Book, s: Option<usize>| s.and_then(|i| book.sheet_name(i).map(str::to_string));
    if opts.format == Format::Json {
        let sheets: Vec<Json> = sheets
            .iter()
            .map(|(s, regions)| {
                let mut o = sheet_json(s);
                o["formulas"] = regions.iter().map(|r| json!({ "range": r.range.a1(), "formula": r.formula, "r1c1": r.r1c1, "count": r.count })).collect();
                o
            })
            .collect();
        let names: Vec<Json> = names.iter().map(|(name, s, f)| json!({ "name": name, "scope": scope(book, *s), "refersTo": format!("={f}") })).collect();
        return Ok(format!(
            "{}\n",
            serde_json::to_string_pretty(
                &json!({ "file": file, "sheets": sheets, "names": names, "externalLinks": links.iter().map(|l| l.json.clone()).collect::<Vec<_>>(), "protection": protection.first().map(|p| p.json.clone()) })
            )
            .unwrap_or_default()
        ));
    }
    let mut out = String::new();
    let md = opts.format == Format::Markdown;
    out.push_str(&if md {
        format!("# {file}\n\n")
    } else {
        format!("{file}\n")
    });
    out.push_str(if md {
        ras_i18n::tr!("## シート\n\n", "## Sheets\n\n")
    } else {
        ras_i18n::tr!("シート:\n", "Sheets:\n")
    });
    for (s, regions) in &sheets {
        let used = match s.used_range {
            Some(r) => ras_i18n::trf!(
                "使用範囲 {}、値のあるセル {} 個（うち数式 {} 個）",
                "used range {}, {} cells with values ({} formulas)",
                r.a1(),
                s.cell_count,
                s.formula_count
            ),
            None => ras_i18n::tr!("空", "empty").to_string(),
        };
        let (head, indent) = if md {
            (format!("- **{}** {used}\n", sheet_title(s)), "  - ")
        } else {
            (
                format!("  {}. {}  {used}\n", s.index + 1, sheet_title(s)),
                "     ",
            )
        };
        out.push_str(&head);
        sheet_extras(s, indent, &mut out);
        for r in regions.iter().take(MAX_REGIONS) {
            let same = if r.count > 1 {
                ras_i18n::trf!(
                    "（同じ形の数式 {} 個）",
                    " ({} formulas of the same shape)",
                    r.count
                )
            } else {
                String::new()
            };
            let f = if md {
                format!("`{}`", r.formula)
            } else {
                r.formula.clone()
            };
            out.push_str(&ras_i18n::trf!(
                "{indent}数式: {} {f}{same}\n",
                "{indent}Formula: {} {f}{same}\n",
                r.range.a1()
            ));
        }
        if regions.len() > MAX_REGIONS {
            out.push_str(&ras_i18n::trf!(
                "{indent}数式: ほか {} 個のまとまり（--sheet で範囲を指定すると見られます）\n",
                "{indent}Formulas: {} more groups (give a range with --sheet to see them)\n",
                regions.len() - MAX_REGIONS
            ));
        }
    }
    if !names.is_empty() {
        out.push_str(if md {
            ras_i18n::tr!("\n## 名前\n\n", "\n## Names\n\n")
        } else {
            ras_i18n::tr!("名前:\n", "Names:\n")
        });
        for (name, s, f) in &names {
            let full = match scope(book, *s) {
                Some(sheet) => format!("{sheet}!{name}"),
                None => name.clone(),
            };
            out.push_str(&if md {
                format!("- `{full}` = `{f}`\n")
            } else {
                format!("  {full} = {f}\n")
            });
        }
    }
    if !links.is_empty() {
        out.push_str(if md {
            ras_i18n::tr!("\n## 外部リンク\n\n", "\n## External links\n\n")
        } else {
            ras_i18n::tr!("外部リンク:\n", "External links:\n")
        });
        for l in &links {
            out.push_str(&if md {
                format!("- `{}`\n", l.text)
            } else {
                format!("  {}\n", l.text)
            });
        }
    }
    // ブックの保護 (シート構成).
    if let Some(p) = protection.first() {
        out.push_str(&if md {
            format!("\n## {}\n\n- {}\n", p.kind.label(), p.text)
        } else {
            format!("{}: {}\n", p.kind.label(), p.text)
        });
    }
    Ok(out)
}

fn col_name(col: u32) -> String {
    CellRef::new(0, col).a1().trim_end_matches('1').to_string()
}

/// The part of `r` that is written, and whether something was left out.
fn clip(r: RangeRef, opts: &Options) -> (RangeRef, bool) {
    let mut end = r.end;
    if let Some(m) = opts.max_rows {
        end.row = end.row.min(r.start.row.saturating_add(m.saturating_sub(1)));
    }
    if let Some(m) = opts.max_cols {
        end.col = end.col.min(r.start.col.saturating_add(m.saturating_sub(1)));
    }
    (RangeRef::new(r.start, end), end != r.end)
}

/// Cells as A1 ranges, comma-separated: the cells next to each other in a row are one range,
/// joined with those of the rows below when they span the same columns.
pub fn ranges_text(cells: &[CellRef]) -> String {
    let mut cells = cells.to_vec();
    cells.sort_by_key(|c| (c.row, c.col));
    cells.dedup();
    // (first row, last row, first column, last column)
    let mut rects: Vec<(u32, u32, u32, u32)> = Vec::new();
    let mut open: std::collections::HashMap<(u32, u32), usize> = std::collections::HashMap::new();
    let mut i = 0;
    while i < cells.len() {
        let (row, c0) = (cells[i].row, cells[i].col);
        let mut c1 = c0;
        while i + 1 < cells.len() && cells[i + 1].row == row && cells[i + 1].col == c1 + 1 {
            i += 1;
            c1 += 1;
        }
        i += 1;
        match open.get(&(c0, c1)) {
            Some(&k) if rects[k].1 + 1 == row => rects[k].1 = row,
            _ => {
                open.insert((c0, c1), rects.len());
                rects.push((row, row, c0, c1));
            }
        }
    }
    rects
        .iter()
        .map(|&(r0, r1, c0, c1)| RangeRef::new(CellRef::new(r0, c0), CellRef::new(r1, c1)).a1())
        .collect::<Vec<_>>()
        .join(",")
}

/// A format as text: `bold, color #FF0000, fill #FFFF00, border thin` (the four sides of a
/// border written once when they are the same).
pub fn style_text(props: &StyleProps) -> String {
    let get = |k: &str| props.iter().find(|(p, _)| *p == k).map(|(_, v)| v);
    let sides = ["border-left", "border-right", "border-top", "border-bottom"];
    let box_line = get(sides[0]).filter(|l| sides.iter().all(|s| get(s) == Some(*l)));
    let mut parts: Vec<String> = Vec::new();
    for (k, v) in props {
        if box_line.is_some() && sides.contains(k) {
            if *k == sides[0] {
                parts.push(format!("border {v}"));
            }
            continue;
        }
        parts.push(match *k {
            "bold" | "italic" | "strike" => k.to_string(),
            "font" => format!("font {}", serde_json::to_string(v).unwrap_or_default()),
            _ => format!("{k} {v}"),
        });
    }
    parts.join(", ")
}

/// A format as JSON: `{ "bold": true, "size": 14, "fill": "#FFFF00", "border": { "top": "thin" } }`.
pub fn style_json(props: &StyleProps) -> Json {
    let mut o = serde_json::Map::new();
    let mut border = serde_json::Map::new();
    for (k, v) in props {
        if let Some(side) = k.strip_prefix("border-") {
            border.insert(side.to_string(), json!(v));
            continue;
        }
        let value = match *k {
            "bold" | "italic" | "strike" => json!(true),
            "size" => v.parse::<f64>().map(|n| json!(n)).unwrap_or(json!(v)),
            _ => json!(v),
        };
        o.insert(k.to_string(), value);
    }
    if !border.is_empty() {
        o.insert("border".into(), Json::Object(border));
    }
    Json::Object(o)
}

/// The cells of `r` with formats other than the default, those of the same format together
/// (in the order of their first cells): (the cells as ranges, the format).
fn style_groups(
    book: &mut Book,
    si: usize,
    r: RangeRef,
) -> Result<Vec<(String, StyleProps)>, String> {
    let mut groups: Vec<(StyleProps, Vec<CellRef>)> = Vec::new();
    let mut index: std::collections::HashMap<StyleProps, usize> = std::collections::HashMap::new();
    for (at, props) in book.cell_styles(si, r)? {
        match index.get(&props) {
            Some(&i) => groups[i].1.push(at),
            None => {
                index.insert(props.clone(), groups.len());
                groups.push((props, vec![at]));
            }
        }
    }
    Ok(groups
        .into_iter()
        .map(|(props, cells)| (ranges_text(&cells), props))
        .collect())
}

fn default_font_text(book: &Book) -> String {
    let (name, size) = book.default_font();
    format!("{name} {}", number(size))
}

pub(crate) fn csv_field(s: &str) -> String {
    if s.contains([',', '"', '\n', '\r']) {
        format!("\"{}\"", s.replace('"', "\"\""))
    } else {
        s.to_string()
    }
}

/// The cells of a sheet: of `range`, or of what the sheet uses.
pub fn sheet(
    book: &mut Book,
    file: &str,
    si: usize,
    range: Option<RangeRef>,
    opts: &Options,
) -> Result<String, String> {
    let info = summary(book, si, opts)?;
    let whole = range.or(info.used_range);
    let Some(whole) = whole else {
        return Ok(match opts.format {
            Format::Json => {
                let mut o = sheet_json(&info);
                o["file"] = json!(file);
                o["cells"] = json!([]);
                format!("{}\n", serde_json::to_string_pretty(&o).unwrap_or_default())
            }
            Format::Csv => String::new(),
            _ => ras_i18n::trf!(
                "{}: 空のシートです\n",
                "{}: the sheet is empty\n",
                sheet_title(&info)
            ),
        });
    };
    let (r, truncated) = clip(whole, opts);
    let cells = book.cells(si, r)?;
    let styles = if opts.styles && opts.format != Format::Csv {
        Some(style_groups(book, si, r)?)
    } else {
        None
    };
    let notice = ras_i18n::trf!(
        "{} 行 × {} 列のうち {} を出力しました。--range で範囲を指定するか、--all を付けると続きを見られます",
        "Wrote {2} of {0} rows × {1} columns. Give a range with --range, or add --all, to see the rest",
        whole.height(),
        whole.width(),
        r.a1()
    );
    match opts.format {
        Format::Json => {
            let mut o = sheet_json(&info);
            o["file"] = json!(file);
            o["range"] = json!(whole.a1());
            o["returnedRange"] = json!(r.a1());
            o["truncated"] = json!(truncated);
            let mut list = Vec::with_capacity(cells.len());
            for c in &cells {
                let mut e = json!({ "address": c.at.a1(), "row": c.at.row + 1, "column": c.at.col + 1, "type": type_name(&c.value), "value": json_value(book, c) });
                if let Some(f) = &c.formula {
                    e["formula"] = json!(f);
                }
                if opts.formats {
                    e["numberFormat"] = json!(c.number_format);
                    e["text"] = json!(c.text);
                }
                list.push(e);
            }
            o["cells"] = Json::Array(list);
            if let Some(styles) = &styles {
                let (name, size) = book.default_font();
                o["defaultFont"] = json!({ "name": name, "size": size });
                o["styles"] = styles
                    .iter()
                    .map(|(range, p)| json!({ "range": range, "style": style_json(p) }))
                    .collect();
            }
            Ok(format!(
                "{}\n",
                serde_json::to_string_pretty(&o).unwrap_or_default()
            ))
        }
        Format::Text => {
            let mut out = format!("{}  {}\n", sheet_title(&info), r.a1());
            sheet_extras(&info, "", &mut out);
            if truncated {
                out.push_str(&ras_i18n::trf!("（{notice}）\n", "({notice})\n"));
            }
            for c in &cells {
                let v = literal(book, c);
                let mut line = match &c.formula {
                    Some(f) => format!("{}\t{f}\t→ {v}", c.at.a1()),
                    None => format!("{}\t{v}", c.at.a1()),
                };
                if opts.formats && c.number_format != "General" {
                    line.push_str(&ras_i18n::trf!(
                        "\t[{}] 表示 {}",
                        "\t[{}] shown {}",
                        c.number_format,
                        serde_json::to_string(&c.text).unwrap_or_default()
                    ));
                }
                out.push_str(&line);
                out.push('\n');
            }
            if cells.is_empty() {
                out.push_str(ras_i18n::tr!(
                    "（値のあるセルはありません）\n",
                    "(no cells with values)\n"
                ));
            }
            if let Some(styles) = &styles {
                let font = default_font_text(book);
                if styles.is_empty() {
                    out.push_str(&ras_i18n::trf!(
                        "書式: 既定（フォント {font}、塗りつぶしなし、罫線なし）と違うセルはありません\n",
                        "Formats: no cells differ from the default (font {font}, no fill, no borders)\n"
                    ));
                } else {
                    out.push_str(&ras_i18n::trf!(
                        "書式（既定のフォント {font} と違うもの）:\n",
                        "Formats (what differs from the default font {font}):\n"
                    ));
                    for (range, p) in styles {
                        out.push_str(&format!("  {range}\t{}\n", style_text(p)));
                    }
                }
            }
            Ok(out)
        }
        Format::Csv | Format::Markdown => {
            // A grid of what the cells show (with `formats`, the formulas before it).
            let (h, w) = (r.height() as usize, r.width() as usize);
            let mut grid = vec![vec![String::new(); w]; h];
            for c in &cells {
                grid[(c.at.row - r.start.row) as usize][(c.at.col - r.start.col) as usize] =
                    match (&c.formula, opts.formats) {
                        (Some(f), true) => format!("{f} → {}", c.text),
                        _ => c.text.clone(),
                    };
            }
            let mut out = String::new();
            if opts.format == Format::Csv {
                for row in &grid {
                    out.push_str(
                        &row.iter()
                            .map(|s| csv_field(s))
                            .collect::<Vec<_>>()
                            .join(","),
                    );
                    out.push('\n');
                }
                return Ok(out);
            }
            out.push_str(&format!("## {}  {}\n\n", sheet_title(&info), r.a1()));
            let mut extras = String::new();
            sheet_extras(&info, "- ", &mut extras);
            if truncated {
                extras.push_str(&format!("- {notice}\n"));
            }
            if !extras.is_empty() {
                out.push_str(&extras);
                out.push('\n');
            }
            out.push_str("| |");
            for col in r.start.col..=r.end.col {
                out.push_str(&format!(" {} |", col_name(col)));
            }
            out.push_str("\n|---|");
            out.push_str(&"---|".repeat(w));
            out.push('\n');
            for (i, row) in grid.iter().enumerate() {
                out.push_str(&format!("| {} |", r.start.row as usize + i + 1));
                for s in row {
                    out.push_str(&format!(
                        " {} |",
                        s.replace('|', "\\|").replace('\n', "<br>")
                    ));
                }
                out.push('\n');
            }
            if let Some(styles) = &styles {
                let font = default_font_text(book);
                out.push_str(&ras_i18n::trf!(
                    "\n### 書式（既定のフォント {font} と違うもの）\n\n",
                    "\n### Formats (what differs from the default font {font})\n\n"
                ));
                if styles.is_empty() {
                    out.push_str(ras_i18n::tr!(
                        "既定と違うセルはありません\n",
                        "No cells differ from the default\n"
                    ));
                }
                for (range, p) in styles {
                    out.push_str(&format!("- `{range}` {}\n", style_text(p)));
                }
            }
            Ok(out)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rng(a1: &str) -> RangeRef {
        RangeRef::parse(a1).unwrap()
    }

    fn cell(a1: &str) -> CellRef {
        CellRef::parse(a1).unwrap()
    }

    /// A workbook with formats, saved and read again.
    fn styled() -> Book {
        let mut b = Book::new_book();
        b.set_values(
            0,
            rng("A1:B2"),
            &[
                vec![Val::Text("a".into()), Val::Text("b".into())],
                vec![Val::Num(1.0), Val::Num(2.0)],
            ],
        )
        .unwrap();
        b.set_format(0, rng("A1:B1"), "font.bold", &Val::Bool(true))
            .unwrap();
        // Yellow (BGR).
        b.set_format(0, rng("A1:B1"), "interior.color", &Val::Num(65535.0))
            .unwrap();
        b.set_format(0, rng("B2"), "font.color", &Val::Num(255.0))
            .unwrap();
        b.set_format(0, rng("B2"), "font.size", &Val::Num(14.0))
            .unwrap();
        // A border around an empty cell.
        b.set_format(0, rng("D4"), "borders.all.linestyle", &Val::Num(1.0))
            .unwrap();
        Book::open_bytes(&b.to_bytes().unwrap()).unwrap()
    }

    #[test]
    fn cells_become_ranges() {
        let cells: Vec<CellRef> = ["A1", "B1", "C1", "A2", "B2", "C2", "E2", "A4"]
            .iter()
            .map(|a| cell(a))
            .collect();
        assert_eq!(ranges_text(&cells), "A1:C2,E2,A4");
        assert_eq!(ranges_text(&[cell("B3")]), "B3");
    }

    #[test]
    fn styles_are_dumped_by_format() {
        let mut b = styled();
        let props = b.cell_styles(0, rng("A1:Z99")).unwrap();
        let a1 = &props.iter().find(|(at, _)| *at == cell("A1")).unwrap().1;
        assert_eq!(
            a1,
            &vec![
                ("bold", "true".to_string()),
                ("fill", "#FFFF00".to_string())
            ]
        );
        // Cells without a format of their own are not listed.
        assert!(props.iter().all(|(at, _)| *at != cell("A2")));

        let opts = Options {
            styles: true,
            ..Options::default()
        };
        let out = sheet(&mut b, "x.xlsx", 0, None, &opts).unwrap();
        assert!(out.contains("  A1:B1\tbold, fill #FFFF00\n"), "{out}");
        assert!(out.contains("  B2\tsize 14, color #FF0000\n"), "{out}");
        assert!(out.contains("  D4\tborder thin\n"), "{out}");
        // The default output has no formats.
        let plain = sheet(&mut b, "x.xlsx", 0, None, &Options::default()).unwrap();
        assert!(!plain.contains("bold"), "{plain}");

        let json = sheet(
            &mut b,
            "x.xlsx",
            0,
            None,
            &Options {
                format: Format::Json,
                styles: true,
                ..Options::default()
            },
        )
        .unwrap();
        let v: Json = serde_json::from_str(&json).unwrap();
        assert_eq!(
            v["styles"][0],
            json!({ "range": "A1:B1", "style": { "bold": true, "fill": "#FFFF00" } })
        );
        assert_eq!(
            v["styles"][2]["style"]["border"],
            json!({ "left": "thin", "right": "thin", "top": "thin", "bottom": "thin" })
        );
        assert!(v["defaultFont"]["name"].is_string());

        let md = sheet(
            &mut b,
            "x.xlsx",
            0,
            None,
            &Options {
                format: Format::Markdown,
                styles: true,
                ..Options::default()
            },
        )
        .unwrap();
        assert!(md.contains("- `A1:B1` bold, fill #FFFF00\n"), "{md}");
    }

    #[test]
    fn style_changes_are_compared_when_asked() {
        let mut a = styled();
        let mut b = styled();
        b.set_format(0, rng("A1"), "font.bold", &Val::Bool(false))
            .unwrap();
        b.set_format(0, rng("A1"), "font.italic", &Val::Bool(true))
            .unwrap();
        b.set_format(0, rng("C3"), "interior.color", &Val::Num(255.0))
            .unwrap();
        let mut b = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();

        // Without the option, formats are not compared.
        assert!(crate::diff::diff(&mut a, &mut b).unwrap().is_empty());

        let opts = crate::diff::Options { styles: true };
        let d = crate::diff::diff_with(&mut a, &mut b, &opts).unwrap();
        let at: Vec<String> = d.cells.iter().map(|c| c.at.a1()).collect();
        assert_eq!(at, ["A1", "C3"]);
        let text = crate::diff::text(&d, 100);
        let (none, yes) = if ras_i18n::is_ja() {
            ("なし", "あり")
        } else {
            ("none", "yes")
        };
        assert!(
            text.contains(&format!(
                "  A1\t\"a\"\t{} bold {yes} → {none}, italic {none} → {yes}\n",
                ras_i18n::tr!("書式", "format")
            )),
            "{text}"
        );
        assert!(text.contains("fill #FF0000"), "{text}");
        let j = crate::diff::to_json(&d);
        assert_eq!(j["cells"][0]["before"]["style"]["bold"], json!(true));
        assert_eq!(j["cells"][0]["after"]["style"]["italic"], json!(true));
        assert_eq!(j["cells"][1]["before"], Json::Null);
        assert_eq!(j["cells"][1]["after"]["style"]["fill"], json!("#FF0000"));

        // The same workbook has no differences.
        let mut c = styled();
        assert!(
            crate::diff::diff_with(&mut a, &mut c, &opts)
                .unwrap()
                .is_empty()
        );
    }
}
