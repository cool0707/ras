//! The boundary between the workbook and the JavaScript run time (`ras-excel.js`): how values,
//! cells and ranges cross it, and the methods of the `Book` the run time calls.
//!
//! Two bindings give the run time its `Book`: the Node addon (`crates/ras-book`) and the
//! browser's (`crates/ras-wasm`). Both pass every method of [`METHODS`] to [`call`], so that the
//! run time sees the same `Book` in either; the run time (`runtime.js`, `bookClass`) gives them
//! as methods of their own.
//!
//! Rows and columns are 1-based here, as in Excel. Values cross the boundary as the COM addon
//! passes them (`ras-com/src/com.rs`), so that the run time converts both the same way:
//!
//! | JavaScript               | cell                       |
//! |--------------------------|----------------------------|
//! | `null`                   | empty                      |
//! | number / string / boolean| number / text / boolean    |
//! | `{ $t: "date", v }`      | a number shown as a date   |
//! | `{ $t: "error", v }`     | an error (`CVErr` number)  |
//!
//! Errors are the message as the user should read it; the run time raises them as run-time
//! error 1004.
//!
//! The program's `@udf` functions, which the formulas call, are the run time's to call (see
//! `book/udf.rs`): when calls of them wait, [`call`] answers `{ "$udf": [calls] }` without running
//! the method (the run time calls the functions, gives what they returned with `udfResults`, and
//! calls the method again), or `{ "$udf": [calls], "$then": result }` when the method itself
//! calculated formulas that call them (the run time gives the results, then takes `result`).
//! A method that only reads and works formulas out on the side (`evaluate`, `displayFormat`,
//! [`AGAIN`]) answers `{ "$udf": [calls] }` too when those formulas asked for functions, so that
//! it is called again and answers with their values: the program never sees `#BUSY!` from it.

use serde_json::{Value as Json, json};

use crate::book::{
    self, Book, Dir, FilterCriterion, MAX_COLS, MAX_ROWS, Paste, PasteOp, PasteWhat, Read, Result,
    SortKey, SortOn, Special, Val,
};
use crate::{CellRef, RangeRef, Value};

pub fn sheet(b: &Book, i: u32) -> Result<usize> {
    let i = i as usize;
    if i < b.sheet_count() {
        Ok(i)
    } else {
        Err(ras_i18n::tr!(
            "インデックスが有効範囲にありません",
            "Subscript out of range"
        )
        .into())
    }
}

pub fn cell(row: f64, col: f64) -> Result<CellRef> {
    if !(1.0..=MAX_ROWS as f64).contains(&row)
        || !(1.0..=MAX_COLS as f64).contains(&col)
        || row.fract() != 0.0
        || col.fract() != 0.0
    {
        return Err(ras_i18n::trf!(
            "セル ({row}, {col}) はシートの外です",
            "The cell ({row}, {col}) is outside the sheet"
        ));
    }
    Ok(CellRef::new(row as u32 - 1, col as u32 - 1))
}

pub fn range(r1: f64, c1: f64, r2: f64, c2: f64) -> Result<RangeRef> {
    Ok(RangeRef::new(cell(r1, c1)?, cell(r2, c2)?))
}

pub fn bounds(r: RangeRef) -> Json {
    json!([
        r.start.row + 1,
        r.start.col + 1,
        r.end.row + 1,
        r.end.col + 1
    ])
}

pub fn to_json(v: &Val) -> Json {
    match v {
        Val::Empty => Json::Null,
        Val::Num(n) => json!(n),
        Val::Text(s) => json!(s),
        Val::Bool(b) => json!(b),
        Val::Date(n) => json!({ "$t": "date", "v": n }),
        Val::Err(n) => json!({ "$t": "error", "v": n }),
    }
}

pub fn from_json(v: &Json) -> Result<Val> {
    Ok(match v {
        Json::Null => Val::Empty,
        Json::Bool(b) => Val::Bool(*b),
        Json::Number(n) => Val::Num(n.as_f64().unwrap_or(0.0)),
        Json::String(s) => Val::Text(s.clone()),
        Json::Object(o) => {
            let n = o.get("v").and_then(Json::as_f64).unwrap_or(0.0);
            match o.get("$t").and_then(Json::as_str) {
                Some("date") => Val::Date(n),
                Some("error") => Val::Err(n as i32),
                // `Null` in a cell is an empty cell, as in Excel.
                Some("nothing" | "null") | None => Val::Empty,
                Some(_) => {
                    return Err(ras_i18n::tr!(
                        "セルに入れられない値です",
                        "A value that cannot be put in a cell"
                    )
                    .into());
                }
            }
        }
        Json::Array(_) => {
            return Err(ras_i18n::tr!(
                "セルに配列は入れられません",
                "An array cannot be put in a cell"
            )
            .into());
        }
    })
}

pub fn rows_from_json(rows: &Json) -> Result<Vec<Vec<Val>>> {
    match rows {
        Json::Array(rs) if rs.iter().all(Json::is_array) && !rs.is_empty() => rs
            .iter()
            .map(|r| {
                r.as_array()
                    .map(|r| r.iter().map(from_json).collect::<Result<Vec<_>>>())
                    .unwrap_or_else(|| Ok(Vec::new()))
            })
            .collect(),
        // A one-dimensional array is a row, as in VBA.
        Json::Array(r) if !r.is_empty() => {
            Ok(vec![r.iter().map(from_json).collect::<Result<Vec<_>>>()?])
        }
        Json::Array(_) => Err(ras_i18n::tr!(
            "空の配列はセルに入れられません",
            "An empty array cannot be put in a cell"
        )
        .into()),
        v => Ok(vec![vec![from_json(v)?]]),
    }
}

pub fn rows_json(rows: &[Vec<Val>]) -> Json {
    Json::Array(
        rows.iter()
            .map(|r| Json::Array(r.iter().map(to_json).collect()))
            .collect(),
    )
}

pub fn value_json(v: &Value) -> Json {
    match v {
        Value::Array(a) => Json::Array(
            (0..a.rows)
                .map(|r| {
                    Json::Array(
                        (0..a.cols)
                            .map(|c| {
                                to_json(&book::val_of(a.get(r, c).unwrap_or(&Value::Empty), false))
                            })
                            .collect(),
                    )
                })
                .collect(),
        ),
        _ => to_json(&book::val_of(v, false)),
    }
}

pub fn areas(list: &[RangeRef]) -> Json {
    Json::Array(list.iter().map(|r| bounds(*r)).collect())
}

/// `[top, left, bottom, right]` (and a sheet before them, with `sheet`), or null.
pub fn range_json(v: &Json, sheet: bool) -> Result<Option<(usize, RangeRef)>> {
    let Json::Array(a) = v else { return Ok(None) };
    let n: Vec<f64> = a.iter().map(|x| x.as_f64().unwrap_or(0.0)).collect();
    let (si, n) = if sheet {
        (
            n.first().copied().unwrap_or(0.0) as usize,
            &n[1.min(n.len())..],
        )
    } else {
        (0, &n[..])
    };
    if n.len() != 4 {
        return Err(ras_i18n::tr!("範囲の指定が正しくありません", "Invalid range").into());
    }
    Ok(Some((si, range(n[0], n[1], n[2], n[3])?)))
}

/// What a column of a filter shows: `{ kind: "values", values, blanks }`,
/// `{ kind: "custom", a: [op, value], b: [op, value] | null, and }`,
/// `{ kind: "top", bottom, percent, count }`.
pub fn criterion(v: &Json) -> Result<Option<FilterCriterion>> {
    if v.is_null() {
        return Ok(None);
    }
    let text = |x: &Json| x.as_str().map(str::to_string).unwrap_or_default();
    let flag = |k: &str| v.get(k).and_then(Json::as_bool).unwrap_or(false);
    let test = |x: &Json| -> Option<(String, String)> {
        x.as_array()
            .filter(|a| a.len() == 2)
            .map(|a| (text(&a[0]), text(&a[1])))
    };
    let wrong = || {
        ras_i18n::tr!(
            "フィルターの条件が正しくありません",
            "Invalid filter criteria"
        )
        .to_string()
    };
    Ok(Some(match v.get("kind").and_then(Json::as_str) {
        Some("values") => FilterCriterion::Values {
            values: v
                .get("values")
                .and_then(Json::as_array)
                .map(|a| a.iter().map(text).collect())
                .unwrap_or_default(),
            blanks: flag("blanks"),
        },
        Some("custom") => FilterCriterion::Custom {
            a: v.get("a").and_then(test).ok_or_else(wrong)?,
            b: v.get("b").and_then(test),
            and: flag("and"),
        },
        Some("top") => FilterCriterion::Top10 {
            bottom: flag("bottom"),
            percent: flag("percent"),
            count: v.get("count").and_then(Json::as_u64).unwrap_or(10) as u32,
        },
        // By what the cells show: `color` is the color as VBA has it (blue first), null for no
        // fill / the automatic font color; an icon is its set (`XlIconSet`) and its number
        // from 1, without them the cells with no icon.
        Some(kind @ ("fill" | "font")) => {
            let color = match v.get("color").and_then(Json::as_f64) {
                Some(n) => {
                    // (VBA's color has blue first.)
                    let c = n as u32;
                    gridcraft_model::Color::Rgb(
                        ((c & 0xFF) << 16) | (c & 0xFF00) | ((c >> 16) & 0xFF),
                    )
                }
                None => gridcraft_model::Color::Auto,
            };
            if kind == "fill" {
                FilterCriterion::FillColor(color)
            } else {
                FilterCriterion::FontColor(color)
            }
        }
        Some("icon") => match (
            v.get("set").and_then(Json::as_u64),
            v.get("index").and_then(Json::as_u64),
        ) {
            (Some(set), Some(index)) => {
                let name = crate::patch::ICON_SETS
                    .get((set as usize).wrapping_sub(1))
                    .ok_or_else(wrong)?;
                FilterCriterion::Icon {
                    set: name.to_string(),
                    id: Some((index as u32).saturating_sub(1)),
                }
            }
            _ => FilterCriterion::Icon {
                set: "3Arrows".to_string(),
                id: None,
            },
        },
        _ => return Err(wrong()),
    }))
}

pub fn what(s: &str) -> Result<Read> {
    Ok(match s {
        "Value" => Read::Value,
        "Value2" => Read::Value2,
        "Formula" => Read::Formula,
        "Formula2" => Read::Formula2,
        "FormulaR1C1" => Read::FormulaR1C1,
        "Text" => Read::Text,
        "NumberFormat" => Read::NumberFormat,
        _ => return Err(ras_i18n::trf!("{s} は読めません", "Cannot read {s}")),
    })
}

/// `Range.Sort` keys: `[[column, descending, on?], ...]`, columns from 1; `on` is what a key
/// sorts by when not values, as `criterion` takes a filter by a color or an icon
/// (`{ kind: "fill", color }`, ...).
pub fn sort_keys(keys: &Json) -> Vec<SortKey> {
    let on = |o: Option<&Json>| -> SortOn {
        match o.map(criterion) {
            Some(Ok(Some(c))) => SortOn::of_criterion(c),
            _ => SortOn::Values,
        }
    };
    keys.as_array()
        .map(|a| {
            a.iter()
                .filter_map(|k| {
                    Some(SortKey {
                        index: (k.get(0)?.as_f64()? as u32).checked_sub(1)?,
                        descending: k.get(1)?.as_bool()?,
                        on: on(k.get(2)),
                    })
                })
                .collect()
        })
        .unwrap_or_default()
}

pub fn paste_of(what_: i32, op: i32, skip_blanks: bool, transpose: bool) -> Result<Paste> {
    let what = PasteWhat::of(what_).ok_or(ras_i18n::tr!(
        "この形式の貼り付け（コメント・入力規則など）には対応していません",
        "This kind of paste (comments, validation, etc.) is not supported"
    ))?;
    Ok(Paste {
        what,
        op: PasteOp::of(op),
        skip_blanks,
        transpose,
    })
}

/// `Range.SpecialCells(type, value)`.
pub fn special(type_: i32, value: i32) -> Result<Special> {
    let mask = if value <= 0 { 23 } else { value as u32 };
    Ok(match type_ {
        2 => Special::Constants(mask),
        -4123 => Special::Formulas(mask),
        4 => Special::Blanks,
        11 => Special::LastCell,
        12 => Special::Visible,
        _ => {
            return Err(ras_i18n::tr!(
                "この種類の SpecialCells には対応していません",
                "This kind of SpecialCells is not supported"
            )
            .into());
        }
    })
}

/// `XlDirection`.
pub fn direction(direction: i32) -> Result<Dir> {
    Ok(match direction {
        -4162 => Dir::Up,
        -4121 => Dir::Down,
        -4159 => Dir::Left,
        -4161 => Dir::Right,
        _ => {
            return Err(
                ras_i18n::tr!("End の方向が正しくありません", "Invalid End direction").into(),
            );
        }
    })
}

pub fn resolved(found: Option<(usize, RangeRef)>) -> Json {
    match found {
        Some((s, r)) => json!([
            s,
            r.start.row + 1,
            r.start.col + 1,
            r.end.row + 1,
            r.end.col + 1
        ]),
        None => Json::Null,
    }
}

pub fn auto_filter_json(found: Option<(RangeRef, Vec<u32>)>) -> Json {
    match found {
        Some((r, fields)) => {
            json!({ "range": bounds(r), "fields": fields.iter().map(|f| f + 1).collect::<Vec<_>>() })
        }
        None => Json::Null,
    }
}

pub fn hyperlinks_json(list: Vec<book::LinkInfo>) -> Json {
    Json::Array(
        list.into_iter()
            .map(|l| json!({ "row": l.at.row + 1, "col": l.at.col + 1, "lastRow": l.range.end.row + 1, "lastCol": l.range.end.col + 1, "address": l.address, "subAddress": l.sub_address, "tip": l.tip }))
            .collect(),
    )
}

pub fn notes_json(list: Vec<book::NoteInfo>) -> Json {
    Json::Array(
        list.into_iter()
            .map(|n| json!({ "row": n.at.row + 1, "col": n.at.col + 1, "text": n.text, "author": n.author, "visible": n.visible }))
            .collect(),
    )
}

/// The anchor of a drawing object as `Book.shapes` gives it (`{ from, to, ext, pos }`: the
/// markers `[col, colOff, row, rowOff]` and the pairs in EMU).
pub fn anchor_from_json(v: &Json) -> umya_spreadsheet::drawingml::anchor::Anchor {
    let num = |x: &Json, i: usize| x.get(i).and_then(Json::as_f64).unwrap_or(0.0) as i64;
    let marker = |k: &str| {
        let m = v.get(k).filter(|m| m.is_array())?;
        Some((
            num(m, 0).max(0) as u32,
            num(m, 1),
            num(m, 2).max(0) as u32,
            num(m, 3),
        ))
    };
    let pair = |k: &str| {
        let p = v.get(k).filter(|p| p.is_array())?;
        Some((num(p, 0), num(p, 1)))
    };
    umya_spreadsheet::drawingml::anchor::Anchor {
        from: marker("from"),
        to: marker("to"),
        ext: pair("ext"),
        pos: pair("pos"),
    }
}

/// A box of points (`[left, top, width, height]`) as it crosses the boundary.
pub fn box_json(b: Option<[f64; 4]>) -> Json {
    b.map_or(Json::Null, |b| json!(b))
}

pub fn names_json(b: &Book) -> Json {
    Json::Array(
        b.names()
            .into_iter()
            .map(|(name, scope, formula)| json!({ "name": name, "sheet": scope.map(|s| s as i64).unwrap_or(-1), "refersTo": format!("={formula}") }))
            .collect(),
    )
}

/// The methods of `Book` that [`call`] takes (all but `toBytes` and `save`, whose bytes and
/// files each binding handles itself).
pub const METHODS: &[&str] = &[
    "sheetCount",
    "sheetInfo",
    "sheetIndex",
    "setVisible",
    "renameSheet",
    "addSheet",
    "deleteSheet",
    "moveSheet",
    "get",
    "setValues",
    "setFormulas",
    "setFormulasR1C1",
    "copy",
    "paste",
    "moveCells",
    "insertCells",
    "deleteCells",
    "sort",
    "guessHeader",
    "removeDuplicates",
    "autoFilter",
    "setAutoFilter",
    "setFilter",
    "filterMode",
    "showAll",
    "advancedFilter",
    "setHidden",
    "autoFit",
    "hidden",
    "textToColumns",
    "chartSeries",
    "chartValues",
    "editObjects",
    "shapesState",
    "controlsState",
    "drawnRev",
    "objectsEdited",
    "markObjects",
    "groupLines",
    "outlineLevel",
    "setOutlineLevel",
    "showDetail",
    "setShowDetail",
    "showLevels",
    "clearOutline",
    "outlineSummary",
    "setOutlineSummary",
    "visibleAreas",
    "specialCells",
    "format",
    "displayFormat",
    "setFormat",
    "clearFormats",
    "merge",
    "mergeArea",
    "tabColor",
    "setTabColor",
    "copySheet",
    "copySheets",
    "exportProblem",
    "exportProblems",
    "importSheet",
    "importSheets",
    "removeMovedSheet",
    "removeMovedSheets",
    "setManual",
    "savedManual",
    "setIteration",
    "savedIteration",
    "recalculate",
    "calculatedSheets",
    "circularReference",
    "udfResults",
    "settleRules",
    "entryRefused",
    "touchVolatile",
    "clear",
    "setNumberFormat",
    "usedRange",
    "end",
    "currentRegion",
    "evaluate",
    "resolve",
    "hyperlinks",
    "setHyperlink",
    "removeHyperlinks",
    "notes",
    "autoFill",
    "runs",
    "phonetics",
    "setPhonetics",
    "setPhoneticShown",
    "setPhoneticVisible",
    "setRich",
    "pageBreaks",
    "setPageBreak",
    "resetPageBreaks",
    "tables",
    "pivots",
    "addPivot",
    "editPivot",
    "refreshPivot",
    "deletePivot",
    "validations",
    "addValidation",
    "deleteValidation",
    "conditions",
    "addCondition",
    "setConditionFormat",
    "deleteCondition",
    "deleteConditions",
    "activeTab",
    "setActiveTab",
    "window",
    "setWindow",
    "setNote",
    "showNote",
    "rangeBox",
    "anchorBox",
    "cellAt",
    "markerAt",
    "names",
    "printArea",
    "setPrintArea",
    "threads",
    "changeThread",
    "bookProtection",
    "protectBook",
    "unprotectBook",
    "movePageBreak",
    "pageSetup",
    "setPageSetup",
    "headerPicture",
    "addName",
    "deleteName",
    "calculate",
    "setFolder",
    "linkSources",
    "breakLink",
    "changeLink",
    "relinkBook",
    "setOpenBooks",
    "updateLink",
    "linkStatus",
];

/// The arguments of a call (a missing one, or one of another type, as 0, false or "").
struct Args<'a>(&'a [Json]);

impl Args<'_> {
    fn at(&self, i: usize) -> &Json {
        self.0.get(i).unwrap_or(&Json::Null)
    }
    fn f(&self, i: usize) -> f64 {
        self.at(i).as_f64().unwrap_or(0.0)
    }
    fn u(&self, i: usize) -> u32 {
        self.f(i).max(0.0) as u32
    }
    fn i(&self, i: usize) -> i32 {
        self.f(i) as i32
    }
    fn b(&self, i: usize) -> bool {
        self.at(i).as_bool().unwrap_or(false)
    }
    fn s(&self, i: usize) -> String {
        match self.at(i) {
            Json::String(s) => s.clone(),
            Json::Null => String::new(),
            v => v.to_string(),
        }
    }
    /// The array at `i` (empty for anything else).
    fn list(&self, i: usize) -> Vec<Json> {
        self.at(i).as_array().cloned().unwrap_or_default()
    }
    /// The sheets (places from 0) of the array at `i`.
    fn sheets(&self, b: &Book, i: usize) -> Result<Vec<usize>> {
        self.list(i)
            .iter()
            .map(|v| sheet(b, v.as_u64().unwrap_or(u64::MAX) as u32))
            .collect()
    }
    /// The workbook a link is to (`{ target, saved }`) at `i`, or None.
    fn link(&self, i: usize) -> Option<crate::book::LinkTo> {
        let o = self.at(i).as_object()?;
        Some(crate::book::LinkTo {
            target: o.get("target")?.as_str()?.to_string(),
            saved: o.get("saved").and_then(Json::as_bool).unwrap_or(false),
        })
    }
    /// The sheet at `i` and the range of the four numbers after it.
    fn sheet_range(&self, b: &Book, i: usize) -> Result<(usize, RangeRef)> {
        Ok((
            sheet(b, self.u(i))?,
            range(self.f(i + 1), self.f(i + 2), self.f(i + 3), self.f(i + 4))?,
        ))
    }
    fn sheet_cell(&self, b: &Book, i: usize) -> Result<(usize, CellRef)> {
        Ok((sheet(b, self.u(i))?, cell(self.f(i + 1), self.f(i + 2))?))
    }
}

/// `xlFillCopy` (1), `xlFillSeries` (2), else the fill handle's way (`xlFillDefault`).
pub fn fill_mode(t: u32) -> crate::patch::Fill {
    match t {
        1 => crate::patch::Fill::Copy,
        2 => crate::patch::Fill::Series,
        _ => crate::patch::Fill::Default,
    }
}

/// The methods that work formulas out on the side and change nothing: one whose formulas asked
/// for functions of the program is called again by the run time once they have run.
const AGAIN: &[&str] = &["evaluate", "displayFormat", "settleRules", "entryRefused"];

/// The methods that read what the conditional formats give the cells of a sheet (their first
/// argument) and change the workbook by it (a sort, a filter by color or icon): the formats
/// that call functions of the program are worked out before, and the method is called once
/// the functions have run.
const BY_FORMATS: &[&str] = &["sort", "setFilter"];

/// Calls the method `method` of a `Book` with the arguments `args` (as JSON): the methods of
/// both bindings' `Book`. When calls of the program's `@udf` functions wait, see the module's
/// documentation.
pub fn call(b: &mut Book, method: &str, args: &[Json]) -> Result<Json> {
    // What the run time reads of a workbook it opens (`Workbook`, before the functions can be
    // run on it) is no value of a cell: it waits for no function.
    if matches!(
        method,
        "sheetCount"
            | "sheetInfo"
            | "activeTab"
            | "setFolder"
            | "setManual"
            | "savedManual"
            | "savedIteration"
    ) {
        return method_call(b, method, args);
    }
    // `calculatedSheets` tells what the changes since it was last asked calculate: they are not
    // calculated before it.
    if !matches!(method, "udfResults" | "calculatedSheets") {
        let calls = b.udf_calls();
        if calls.as_array().is_some_and(|c| !c.is_empty()) {
            return Ok(json!({ "$udf": calls }));
        }
    }
    if !b.has_udfs() {
        return method_call(b, method, args);
    }
    if BY_FORMATS.contains(&method)
        && let Some(si) = args.first().and_then(Json::as_u64)
    {
        b.method_begins("");
        b.settle_formats(si as usize);
        b.method_ends("", false);
        let calls = b.udf_waiting();
        if calls.as_array().is_some_and(|c| !c.is_empty()) {
            return Ok(json!({ "$udf": calls }));
        }
    }
    let again = AGAIN.contains(&method);
    let key = if again {
        format!("{method}{}", Json::Array(args.to_vec()))
    } else {
        String::new()
    };
    let asked = b.side_asked();
    b.method_begins(&key);
    let out = method_call(b, method, args);
    let calls = b.udf_waiting();
    let waits = calls.as_array().is_some_and(|c| !c.is_empty());
    let again = again && waits && out.is_ok() && b.side_asked() != asked;
    b.method_ends(&key, again);
    let out = out?;
    if again {
        return Ok(json!({ "$udf": calls }));
    }
    if waits {
        return Ok(json!({ "$udf": calls, "$then": out }));
    }
    Ok(out)
}

/// What a call of a method may change of what is drawn of the workbook ([`effect`]).
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Effect {
    /// Nothing: it reads the workbook, or changes what is not drawn of it.
    None,
    /// What cells hold: the workbook lists them itself ([`Book::take_changes`]).
    Cells,
    /// The formats of the cells of a range (and of those next to it, which draw its borders).
    Range(usize, RangeRef),
    /// Anything else: all of it is drawn again.
    All,
}

/// What a call of `method` with `args` may change of what is drawn of the workbook, for a page
/// that draws again only what changed ([`Book::mark_changed`], [`Book::mark_all`]). A method
/// not known here changes anything.
pub fn effect(b: &Book, method: &str, args: &[Json]) -> Effect {
    let a = Args(args);
    match method {
        "sheetCount" | "sheetInfo" | "sheetIndex" | "get" | "guessHeader" | "autoFilter"
        | "filterMode" | "hidden" | "chartSeries" | "chartValues" | "outlineLevel"
        | "showDetail" | "outlineSummary" | "visibleAreas" | "specialCells" | "format"
        | "displayFormat" | "mergeArea" | "tabColor" | "exportProblem" | "exportProblems"
        | "savedManual" | "savedIteration" | "circularReference" | "usedRange" | "end"
        | "currentRegion" | "evaluate" | "resolve" | "hyperlinks" | "notes" | "runs"
        | "pageBreaks" | "tables" | "pivots" | "validations" | "conditions" | "activeTab"
        | "window" | "rangeBox" | "anchorBox" | "cellAt" | "markerAt" | "names" | "printArea"
        | "threads" | "bookProtection" | "pageSetup" | "headerPicture" | "linkSources"
        | "linkStatus" | "settleRules" | "entryRefused" | "phonetics" => Effect::None,
        // (The sheet the workbook opens at and its selection: the page has its own.)
        "setActiveTab" => Effect::None,
        // (Edits of the file made when it is saved.)
        // (Made on the model's drawings: the page draws the objects of a sheet again when the
        // workbook's count of its edits is another, `Book::objects_rev`.)
        "editObjects" | "shapesState" | "controlsState" | "drawnRev" | "objectsEdited"
        | "markObjects" => Effect::None,
        "setWindow" if a.s(1) == "select" => Effect::None,
        // (Where the workbook is, for its links to other files: nothing is read by it here.)
        "setFolder" => Effect::None,
        // (The mode it has already, as a program sets it at its start.)
        "setManual" if a.b(0) == b.manual() => Effect::None,
        "setValues" | "setFormulas" | "setFormulasR1C1" | "recalculate" | "calculate"
        | "setIteration" | "calculatedSheets" | "udfResults" | "touchVolatile" | "setPhonetics"
        | "setPhoneticShown" | "setPhoneticVisible" => Effect::Cells,
        "setFormat" | "setNumberFormat" | "clearFormats" | "clear" | "setRich" => {
            match a.sheet_range(b, 0) {
                Ok((si, r)) => Effect::Range(si, crate::book::live::around(r)),
                // (The call fails as well.)
                Err(_) => Effect::None,
            }
        }
        _ => Effect::All,
    }
}

/// [`call`], noting in the workbook what the call changed that it does not list itself
/// ([`effect`]): for a workbook whose changes are drawn ([`Book::track_changes`]).
pub fn call_noting(b: &mut Book, method: &str, args: &[Json]) -> Result<Json> {
    let effect = effect(b, method, args);
    let out = call(b, method, args);
    match effect {
        Effect::None | Effect::Cells => {}
        Effect::Range(si, r) => b.mark_changed(si, r),
        Effect::All => b.mark_all(),
    }
    out
}

fn method_call(b: &mut Book, method: &str, args: &[Json]) -> Result<Json> {
    let a = Args(args);
    let none = Ok(Json::Null);
    match method {
        "sheetCount" => Ok(json!(b.sheet_count())),
        "sheetInfo" => {
            let i = sheet(b, a.u(0))?;
            Ok(
                json!({ "name": b.sheet_name(i), "codeName": b.code_name(i), "visible": b.visible(i) }),
            )
        }
        "sheetIndex" => Ok(json!(b.sheet_index(&a.s(0)))),
        "setVisible" => {
            let i = sheet(b, a.u(0))?;
            b.set_visible(i, a.i(1)).map(|()| Json::Null)
        }
        "renameSheet" => {
            let i = sheet(b, a.u(0))?;
            b.rename_sheet(i, &a.s(1)).map(|()| Json::Null)
        }
        "addSheet" => {
            let name = a.at(1).as_str().map(str::to_string);
            b.add_sheet(a.u(0) as usize, name.as_deref())
                .map(|i| json!(i))
        }
        "deleteSheet" => {
            let i = sheet(b, a.u(0))?;
            b.delete_sheet(i).map(|()| Json::Null)
        }
        "moveSheet" => {
            let i = sheet(b, a.u(0))?;
            b.move_sheet(i, a.u(1) as usize).map(|()| Json::Null)
        }
        "get" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let what = what(&a.s(5))?;
            let mut rows = b.get(i, r, what)?;
            // `Range.Value` of a time alone is a number, as in Excel.
            if what == Read::Value {
                for (dr, row) in rows.iter_mut().enumerate() {
                    for (dc, v) in row.iter_mut().enumerate() {
                        if let Val::Date(n) = *v {
                            let at = CellRef::new(r.start.row + dr as u32, r.start.col + dc as u32);
                            if !b.is_date_value(i, at) {
                                *v = Val::Num(n);
                            }
                        }
                    }
                }
            }
            // `Range.Formula` of a date typed into a cell is its number, as in Excel.
            if matches!(what, Read::Formula | Read::Formula2 | Read::FormulaR1C1) {
                for (at, text) in b.date_constants(i, r) {
                    rows[(at.row - r.start.row) as usize][(at.col - r.start.col) as usize] =
                        Val::Text(text);
                }
            }
            Ok(rows_json(&rows))
        }
        "setValues" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.set_values(i, r, &rows_from_json(a.at(5))?)
                .map(|()| Json::Null)
        }
        "setFormulas" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.set_formulas(i, r, &rows_from_json(a.at(5))?, a.b(6))
                .map(|()| Json::Null)
        }
        "setFormulasR1C1" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.set_formulas_r1c1(i, r, &rows_from_json(a.at(5))?)
                .map(|()| Json::Null)
        }
        "copy" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let (to, at) = a.sheet_cell(b, 5)?;
            b.copy(i, r, to, at).map(|()| Json::Null)
        }
        "paste" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let (to, at) = a.sheet_cell(b, 5)?;
            let p = paste_of(a.i(8), a.i(9), a.b(10), a.b(11))?;
            b.paste(i, r, to, at, &p).map(|()| Json::Null)
        }
        "moveCells" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let (to, at) = a.sheet_cell(b, 5)?;
            b.move_cells(i, r, to, at).map(|()| Json::Null)
        }
        "insertCells" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.insert_cells(i, r, a.b(5), a.b(6)).map(|()| Json::Null)
        }
        "deleteCells" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.delete_cells(i, r, a.b(5)).map(|()| Json::Null)
        }
        "sort" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.sort(i, r, &sort_keys(a.at(5)), a.b(6), a.b(7))
                .map(|()| Json::Null)
        }
        "guessHeader" => {
            let (i, r) = a.sheet_range(b, 0)?;
            Ok(json!(b.guess_header(i, r)))
        }
        "removeDuplicates" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let columns: Vec<u32> = a
                .at(5)
                .as_array()
                .map(|c| {
                    c.iter()
                        .filter_map(|x| (x.as_f64()? as u32).checked_sub(1))
                        .collect()
                })
                .unwrap_or_default();
            b.remove_duplicates(i, r, &columns).map(|n| json!(n))
        }
        "autoFilter" => {
            let i = sheet(b, a.u(0))?;
            Ok(auto_filter_json(b.auto_filter(i)))
        }
        "setAutoFilter" => {
            let i = sheet(b, a.u(0))?;
            let r = range_json(a.at(1), false)?.map(|(_, r)| r);
            b.set_auto_filter(i, r).map(|()| Json::Null)
        }
        "setFilter" => {
            let i = sheet(b, a.u(0))?;
            let field = a.u(1).checked_sub(1).ok_or(ras_i18n::tr!(
                "AutoFilter の Field が正しくありません。",
                "Invalid AutoFilter Field."
            ))?;
            b.set_filter(i, field, criterion(a.at(2))?)
                .map(|()| Json::Null)
        }
        "filterMode" => {
            let i = sheet(b, a.u(0))?;
            Ok(json!(b.filter_mode(i)))
        }
        "showAll" => {
            let i = sheet(b, a.u(0))?;
            b.show_all(i).map(|()| Json::Null)
        }
        "advancedFilter" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.advanced_filter(
                i,
                r,
                range_json(a.at(5), true)?,
                range_json(a.at(6), true)?,
                a.b(7),
            )
            .map(|()| Json::Null)
        }
        "setHidden" => {
            let i = sheet(b, a.u(0))?;
            b.set_hidden(
                i,
                a.b(1),
                a.u(2).saturating_sub(1),
                a.u(3).saturating_sub(1),
                a.b(4),
            )
            .map(|()| Json::Null)
        }
        "autoFit" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.auto_fit(i, r, a.b(5)).map(|()| Json::Null)
        }
        "hidden" => {
            let i = sheet(b, a.u(0))?;
            Ok(json!(b.hidden(
                i,
                a.b(1),
                a.u(2).saturating_sub(1),
                a.u(3).saturating_sub(1)
            )))
        }
        // `Range.TextToColumns`: the source, the cell written from (null: the source's first)
        // and how the texts are taken apart (`TextColumns::of_json`); the cells written.
        "textToColumns" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let to = match a.at(5) {
                Json::Array(at) if at.len() == 2 => Some(cell(
                    at[0].as_f64().unwrap_or(0.0),
                    at[1].as_f64().unwrap_or(0.0),
                )?),
                _ => None,
            };
            let how = book::TextColumns::of_json(a.at(6))?;
            b.text_to_columns(i, r, to, &how)
                .map(|w| w.map_or(Json::Null, bounds))
        }
        // Charts: the series of a range of data (`byRows` null: as Excel chooses), the values of
        // the cells a series refers to, and the edits that save the stand-in's charts.
        "chartSeries" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let kind = if a.b(6) {
                crate::patch::ChartKind::Scatter
            } else {
                crate::patch::ChartKind::Column
            };
            let (series, rows) = b.chart_series(i, r, a.at(5).as_bool(), kind);
            let cells = |name: &Option<crate::patch::SeriesName>| match name {
                Some(crate::patch::SeriesName::Cells(r)) => Some(r.clone()),
                _ => None,
            };
            let list: Vec<Json> = series
                .iter()
                .map(|s| {
                    let cats = match &s.cats {
                        Some(crate::patch::Categories::Cells(r)) => Some(r.clone()),
                        _ => None,
                    };
                    json!({ "name": cells(&s.name), "categories": cats, "values": s.vals })
                })
                .collect();
            Ok(json!({ "series": list, "byRows": rows }))
        }
        "chartValues" => {
            let i = sheet(b, a.u(0))?;
            Ok(match b.chart_points(i, &a.s(1)) {
                Some(points) => Json::Array(
                    points
                        .into_iter()
                        .map(|p| match p.number {
                            Some(n) => json!(n),
                            None if p.text.is_empty() => Json::Null,
                            None => json!(p.text),
                        })
                        .collect(),
                ),
                None => Json::Null,
            })
        }
        "editObjects" => {
            let i = sheet(b, a.u(0))?;
            b.edit_objects(i, a.at(1))
        }
        "shapesState" => {
            let i = sheet(b, a.u(0))?;
            Ok(b.shapes_state(i))
        }
        "controlsState" => {
            let i = sheet(b, a.u(0))?;
            Ok(b.controls_state(i))
        }
        "drawnRev" => Ok(json!(b.drawn_rev())),
        "objectsEdited" => Ok(Json::Array(
            b.objects_edited()
                .into_iter()
                .map(|(sheet, edits)| json!({ "sheet": sheet, "edits": edits }))
                .collect(),
        )),
        "markObjects" => {
            let names: Vec<String> = a
                .at(0)
                .as_array()
                .map(|l| {
                    l.iter()
                        .filter_map(|v| v.as_str().map(str::to_string))
                        .collect()
                })
                .unwrap_or_default();
            b.mark_objects(&names);
            Ok(Json::Null)
        }
        // The outline: lines (rows, or columns with `columns`) numbered from 1.
        "groupLines" => {
            let i = sheet(b, a.u(0))?;
            b.group_lines(
                i,
                a.b(1),
                a.u(2).saturating_sub(1),
                a.u(3).saturating_sub(1),
                a.b(4),
            )
            .map(|()| Json::Null)
        }
        "outlineLevel" => {
            let i = sheet(b, a.u(0))?;
            b.outline_level(
                i,
                a.b(1),
                a.u(2).saturating_sub(1),
                a.u(3).saturating_sub(1),
            )
            .map(|l| json!(l))
        }
        "setOutlineLevel" => {
            let i = sheet(b, a.u(0))?;
            let level = a.f(4);
            if !(1.0..=8.0).contains(&level) || level.fract() != 0.0 {
                return Err(ras_i18n::tr!(
                    "アウトラインのレベルは 1 から 8 です",
                    "An outline level is 1 to 8"
                )
                .into());
            }
            b.set_outline_level(
                i,
                a.b(1),
                a.u(2).saturating_sub(1),
                a.u(3).saturating_sub(1),
                level as u8,
            )
            .map(|()| Json::Null)
        }
        "showDetail" => {
            let i = sheet(b, a.u(0))?;
            b.show_detail(i, a.b(1), a.u(2).saturating_sub(1))
                .map(|d| json!(d))
        }
        "setShowDetail" => {
            let i = sheet(b, a.u(0))?;
            b.set_show_detail(i, a.b(1), a.u(2).saturating_sub(1), a.b(3))
                .map(|()| Json::Null)
        }
        "showLevels" => {
            let i = sheet(b, a.u(0))?;
            let level = |n: f64| -> Result<u8> {
                if (0.0..=8.0).contains(&n) && n.fract() == 0.0 {
                    Ok(n as u8)
                } else {
                    Err(ras_i18n::tr!(
                        "アウトラインのレベルは 1 から 8 です",
                        "An outline level is 1 to 8"
                    )
                    .into())
                }
            };
            b.show_levels(i, level(a.f(1))?, level(a.f(2))?)
                .map(|()| Json::Null)
        }
        "clearOutline" => {
            let i = sheet(b, a.u(0))?;
            let r = range_json(a.at(1), false)?.map(|(_, r)| r);
            b.clear_outline(i, r).map(|()| Json::Null)
        }
        "outlineSummary" => {
            let i = sheet(b, a.u(0))?;
            let (below, right) = b.outline_summary(i);
            Ok(json!([below, right]))
        }
        "setOutlineSummary" => {
            let i = sheet(b, a.u(0))?;
            b.set_outline_summary(i, a.at(1).as_bool(), a.at(2).as_bool())
                .map(|()| Json::Null)
        }
        "visibleAreas" => {
            let (i, r) = a.sheet_range(b, 0)?;
            Ok(areas(&b.visible_areas(i, r)))
        }
        "specialCells" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let what = special(a.i(5), a.i(6))?;
            b.special_cells(i, r, what).map(|l| areas(&l))
        }
        "format" => {
            let (i, r) = a.sheet_range(b, 0)?;
            Ok(b.format_of(i, r, &a.s(5))?
                .as_ref()
                .map(to_json)
                .unwrap_or(Json::Null))
        }
        "displayFormat" => {
            let (i, r) = a.sheet_range(b, 0)?;
            Ok(b.display_format_of(i, r, &a.s(5))?
                .as_ref()
                .map(to_json)
                .unwrap_or(Json::Null))
        }
        "setFormat" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.set_format(i, r, &a.s(5), &from_json(a.at(6))?)
                .map(|()| Json::Null)
        }
        "clearFormats" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.clear_formats(i, r).map(|()| Json::Null)
        }
        "merge" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.merge_cells(i, r, a.b(5)).map(|()| Json::Null)
        }
        "mergeArea" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            Ok(bounds(b.merge_area(i, at)))
        }
        "tabColor" => {
            let i = sheet(b, a.u(0))?;
            Ok(json!(b.tab_color(i)))
        }
        "setTabColor" => {
            let i = sheet(b, a.u(0))?;
            b.set_tab_color(i, a.at(1).as_f64());
            none
        }
        "copySheet" => {
            let i = sheet(b, a.u(0))?;
            b.copy_sheet(i, a.u(1) as usize).map(|n| json!(n))
        }
        "exportProblem" => {
            let i = sheet(b, a.u(0))?;
            b.export_problem(i, a.b(1)).map(|w| json!(w))
        }
        "importSheet" => {
            use base64::Engine;
            let data = base64::engine::general_purpose::STANDARD
                .decode(a.s(0))
                .map_err(|e| e.to_string())?;
            b.import_sheet(&data, a.u(1) as usize, a.u(2) as usize, a.b(3))
                .map(|n| json!(n))
        }
        "removeMovedSheet" => {
            let i = sheet(b, a.u(0))?;
            b.remove_moved_sheet(i).map(|()| Json::Null)
        }
        "copySheets" => {
            let sis = a.sheets(b, 0)?;
            b.copy_sheets(&sis, a.u(1) as usize).map(|v| json!(v))
        }
        "exportProblems" => {
            let sis = a.sheets(b, 0)?;
            b.export_problems(&sis, a.b(1), true).map(|w| json!(w))
        }
        "importSheets" => {
            use base64::Engine;
            let data = base64::engine::general_purpose::STANDARD
                .decode(a.s(0))
                .map_err(|e| e.to_string())?;
            let sis = a
                .list(1)
                .iter()
                .map(|v| v.as_u64().unwrap_or(0) as usize)
                .collect::<Vec<_>>();
            b.import_sheets(&data, &sis, a.u(2) as usize, a.b(3), a.link(4).as_ref())
                .map(|n| json!(n))
        }
        "removeMovedSheets" => {
            let sis = a.sheets(b, 0)?;
            let texts = |i: usize| -> Vec<String> {
                a.list(i)
                    .iter()
                    .map(|v| v.as_str().unwrap_or_default().to_string())
                    .collect()
            };
            b.remove_moved_sheets(&sis, a.link(1).as_ref(), &texts(2), &texts(3))
                .map(|()| Json::Null)
        }
        "setManual" => {
            b.set_manual(a.b(0));
            none
        }
        "savedManual" => Ok(json!(b.manual())),
        // `Application.Iteration`, `MaxIterations`, `MaxChange`: `[on, count, delta]`.
        "setIteration" => {
            let count = a.f(1).clamp(1.0, 32767.0) as u32;
            b.set_iteration(a.b(0), count, a.f(2).max(0.0));
            none
        }
        "savedIteration" => {
            let (on, count, delta) = b.iteration();
            Ok(json!([on, count, delta]))
        }
        "recalculate" => {
            b.recalculate();
            none
        }
        "calculatedSheets" => Ok(json!(b.calculated_sheets())),
        // `Worksheet.CircularReference`: `[row, col]` of the sheet's first circular reference.
        "circularReference" => {
            let i = sheet(b, a.u(0))?;
            Ok(b.circular_reference(i)?
                .map_or(Json::Null, |at| json!([at.row + 1, at.col + 1])))
        }
        "udfResults" => b.udf_results(a.at(0)).map(|()| Json::Null),
        // The conditional formats and input rules that call the program's functions are worked
        // out (before the workbook is drawn): `call` hands what they ask for.
        "settleRules" => {
            b.settle_rules();
            Ok(Json::Null)
        }
        // What was typed into cells whose input rules waited for the program's functions: the
        // message that refuses it, or null.
        "entryRefused" => Ok(b.entry_refused().map_or(Json::Null, Json::String)),
        // `Calculate`: the cells with volatile `@udf` calls are calculated too.
        "touchVolatile" => {
            b.touch_volatile();
            none
        }
        "clear" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.clear(i, r, a.b(5)).map(|()| Json::Null)
        }
        "setNumberFormat" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.set_number_format(i, r, &a.s(5)).map(|()| Json::Null)
        }
        "usedRange" => {
            let i = sheet(b, a.u(0))?;
            Ok(b.used_range(i).map(bounds).unwrap_or(Json::Null))
        }
        "end" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            let at = b.end(i, at, direction(a.i(3))?);
            Ok(json!([at.row + 1, at.col + 1]))
        }
        "currentRegion" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            Ok(bounds(b.current_region(i, at)))
        }
        "evaluate" => {
            let i = sheet(b, a.u(0))?;
            Ok(value_json(&b.evaluate(i, &a.s(1))))
        }
        "resolve" => {
            let i = sheet(b, a.u(0))?;
            Ok(resolved(b.resolve(i, &a.s(1))))
        }
        "hyperlinks" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.hyperlinks(i, r).map(hyperlinks_json)
        }
        "setHyperlink" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.set_hyperlink(i, r, &a.s(5), &a.s(6), &a.s(7))
                .map(|()| Json::Null)
        }
        "removeHyperlinks" => {
            let (i, r) = a.sheet_range(b, 0)?;
            // (`exact`: only the link of exactly the range.)
            if a.b(5) {
                b.link_range(i, r, None, true).map(|()| Json::Null)
            } else {
                b.remove_hyperlinks(i, r).map(|n| json!(n))
            }
        }
        "tables" => b.tables_of(sheet(b, a.u(0))?),
        // (The pivot tables: what `Book::pivots` tells of them; edited with the keys of the
        // `pivot` and `pivotEdit` edits, `crate::book::pivots::change_of`.)
        "pivots" => Ok(Json::Array(b.pivots(sheet(b, a.u(0))?))),
        "addPivot" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            let change = crate::book::pivots::change_of(a.at(5))?;
            let name = a.s(4);
            b.add_pivot(i, at, &a.s(3), Some(name.as_str()), &change)
                .map(|(name, _)| json!(name))
        }
        "editPivot" => {
            let i = sheet(b, a.u(0))?;
            let change = crate::book::pivots::change_of(a.at(2))?;
            b.edit_pivot(i, &a.s(1), &change).map(|_| Json::Null)
        }
        "refreshPivot" => {
            let i = sheet(b, a.u(0))?;
            let name = a.s(1);
            b.refresh_pivot(i, (!name.is_empty()).then_some(name.as_str()))
                .map(|_| Json::Null)
        }
        "deletePivot" => {
            let i = sheet(b, a.u(0))?;
            b.delete_pivot(i, &a.s(1)).map(|_| Json::Null)
        }
        "validations" => b.validations_of(sheet(b, a.u(0))?),
        "addValidation" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.add_validation(i, r, a.at(5)).map(|()| Json::Null)
        }
        "deleteValidation" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.delete_validation(i, r).map(|()| Json::Null)
        }
        "conditions" => b.conditions_of(sheet(b, a.u(0))?),
        "addCondition" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.add_condition(i, r, a.at(5)).map(|p| json!(p))
        }
        "setConditionFormat" => {
            let i = sheet(b, a.u(0))?;
            b.set_condition_format(i, a.i(1), a.at(2))
                .map(|()| Json::Null)
        }
        "deleteCondition" => {
            let i = sheet(b, a.u(0))?;
            b.delete_condition(i, a.i(1)).map(|()| Json::Null)
        }
        "deleteConditions" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.delete_conditions(i, r).map(|()| Json::Null)
        }
        "autoFill" => {
            let (i, from) = a.sheet_range(b, 0)?;
            let to = range(a.f(5), a.f(6), a.f(7), a.f(8))?;
            b.auto_fill(i, from, to, fill_mode(a.u(9)))
                .map(|()| Json::Null)
        }
        "runs" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            b.runs_at(i, at)
        }
        // `Range.Phonetic` / `Phonetics` of a cell (`Book::phonetics_at`).
        "phonetics" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            b.phonetics_at(i, at)
        }
        // The readings of a cell replaced: `[[start (from 1), length, reading]]`.
        "setPhonetics" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            let runs: Vec<(u32, u32, String)> = a
                .at(3)
                .as_array()
                .map(|rs| {
                    rs.iter()
                        .filter_map(|r| {
                            let start = r.get(0)?.as_u64()?.max(1) as u32 - 1;
                            let len = r.get(1)?.as_u64()? as u32;
                            Some((start, start + len, r.get(2)?.as_str()?.to_string()))
                        })
                        .collect()
                })
                .unwrap_or_default();
            b.set_phonetics(i, at, &runs).map(|()| Json::Null)
        }
        // `Phonetic.CharacterType` / `Alignment` of a cell (null: as it is), and `Phonetic.Font`
        // (`{ name, size, bold, italic, underline, color }`, what is changed; null: as it is).
        "setPhoneticShown" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            let n = |k: usize| a.at(k).as_u64().map(|v| v as u8);
            let font = match a.at(5) {
                Json::Null => None,
                f => {
                    // `ColorIndex`: the colour of the palette (else 自動).
                    let mut f = f.clone();
                    if let Some(o) = f.as_object_mut()
                        && let Some(i) = o.remove("colorIndex")
                    {
                        let c = i.as_f64().and_then(book::palette_colour);
                        o.insert(
                            "color".into(),
                            c.map_or(Json::Null, |c| format!("#{c:06X}").into()),
                        );
                    }
                    Some(crate::patch::phonetic_font_of(&f)?)
                }
            };
            b.set_phonetic_shown(i, at, n(3), n(4), font.as_ref())
                .map(|()| Json::Null)
        }
        // `Phonetic.Visible` / `Phonetics.Visible` of a range (ふりがなの表示).
        "setPhoneticVisible" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.set_phonetic_visible(i, r, a.at(5).as_bool().unwrap_or(false))
                .map(|()| Json::Null)
        }
        "setRich" => {
            let (i, r) = a.sheet_range(b, 0)?;
            let runs = book::rich::runs_from_json(a.at(5))?;
            b.set_rich(i, r, &runs).map(|()| Json::Null)
        }
        "notes" => {
            let i = sheet(b, a.u(0))?;
            b.notes_of(i).map(notes_json)
        }
        "pageBreaks" => {
            let i = sheet(b, a.u(0))?;
            b.page_breaks(i)
        }
        "setPageBreak" => {
            let i = sheet(b, a.u(0))?;
            b.set_page_break(i, a.b(1), a.u(2), a.b(3))
                .map(|()| Json::Null)
        }
        // スレッド形式のコメント: the threads of a sheet (`Threads::json`), and the thread of a
        // cell changed (`Change::of_json`: `{ text } | { reply } | { resolved } | { off }`, with
        // `add: true` for a comment a cell that has one refuses), by an author at a time.
        "threads" => b.threads(sheet(b, a.u(0))?),
        "changeThread" => {
            let i = sheet(b, a.u(0))?;
            let at = cell(a.f(1), a.f(2))?;
            let o = a.at(3);
            let change = match (
                o.get("add").and_then(Json::as_bool),
                o.get("text").and_then(Json::as_str),
            ) {
                (Some(true), Some(text)) => crate::threads::Change::Add(crate::threads::Said {
                    text: text.to_string(),
                    mentions: crate::threads::Said::names_of(o)?,
                }),
                _ => crate::threads::Change::of_json(o)?,
            };
            let text = |i: usize| match a.at(i) {
                Json::String(s) if !s.is_empty() => Some(s.clone()),
                _ => None,
            };
            b.change_thread(i, at, &change, text(4).as_deref(), text(5).as_deref())
                .map(|()| Json::Null)
        }
        // `Workbook.ProtectStructure` (and whether the protection has a password), `Protect` and
        // `Unprotect` (an error when the password is not the one it was protected with).
        "bookProtection" => {
            let (structure, password) = b.book_protection();
            Ok(json!({ "structure": structure, "password": password }))
        }
        "protectBook" => {
            b.protect_book(&a.s(0));
            Ok(Json::Null)
        }
        "unprotectBook" => b.unprotect_book(&a.s(0)).map(|()| Json::Null),
        // `HPageBreak.Location` set / `DragOff`: the break of the rows (columns) that starts a
        // page at `from` moved to `to` (null: dragged off the area).
        "movePageBreak" => {
            let i = sheet(b, a.u(0))?;
            let to = match a.at(3) {
                Json::Null => None,
                v => Some(v.as_f64().unwrap_or(0.0).max(0.0) as u32),
            };
            b.move_page_break(i, a.b(1), a.u(2), to)
                .map(|()| Json::Null)
        }
        "resetPageBreaks" => {
            let i = sheet(b, a.u(0))?;
            b.reset_page_breaks(i).map(|()| Json::Null)
        }
        "activeTab" => Ok(json!(b.active_tab())),
        "setActiveTab" => {
            let i = sheet(b, a.u(0))?;
            b.set_active_tab(i).map(|()| Json::Null)
        }
        "window" => {
            let i = sheet(b, a.u(0))?;
            b.window_of(i)
        }
        "setWindow" => {
            let i = sheet(b, a.u(0))?;
            let values = match a.at(2) {
                Json::Array(list) => list.iter().map(from_json).collect::<Result<Vec<_>>>()?,
                v => vec![from_json(v)?],
            };
            b.set_window(i, &a.s(1), &values).map(|()| Json::Null)
        }
        "setNote" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            let text = a.at(3).as_str().map(str::to_string);
            b.set_note(i, at, text.as_deref(), &a.s(4))
                .map(|had| json!(had))
        }
        "showNote" => {
            let (i, at) = a.sheet_cell(b, 0)?;
            b.show_note(i, at, a.b(3)).map(|had| json!(had))
        }
        "rangeBox" => {
            let (i, r) = a.sheet_range(b, 0)?;
            b.range_box(i, r).map(|x| box_json(Some(x)))
        }
        "anchorBox" => {
            let i = sheet(b, a.u(0))?;
            b.anchor_box(i, &anchor_from_json(a.at(1))).map(box_json)
        }
        "cellAt" => {
            let i = sheet(b, a.u(0))?;
            let at = b.cell_at_point(i, a.f(1), a.f(2))?;
            Ok(json!([at.row + 1, at.col + 1]))
        }
        "markerAt" => {
            let i = sheet(b, a.u(0))?;
            let (c, dx, r, dy) = b.marker_at(i, a.f(1), a.f(2))?;
            Ok(json!([c, dx, r, dy]))
        }
        "names" => Ok(names_json(b)),
        "setFolder" => {
            b.set_folder(&a.s(0));
            Ok(Json::Null)
        }
        "linkSources" => Ok(json!(b.link_sources())),
        "breakLink" => b.break_link(&a.s(0)).map(|()| Json::Null),
        "changeLink" => b.change_link(&a.s(0), &a.s(1)).map(|()| Json::Null),
        "setOpenBooks" => {
            b.set_open_books(
                a.list(0)
                    .iter()
                    .filter_map(|v| v.as_str().map(str::to_string))
                    .collect(),
            );
            none
        }
        "relinkBook" => {
            b.relink_book(&a.s(0), &a.s(1));
            none
        }
        "updateLink" => {
            let name = a.at(0).as_str().map(str::to_string);
            b.update_link(name.as_deref()).map(|()| Json::Null)
        }
        "linkStatus" => Ok(b.link_status(&a.s(0)).map_or(Json::Null, |s| json!(s))),
        // `PageSetup`: how the sheet is printed (`Book::page_setup`), and a change to it as the
        // edit `pageSetup` writes it (`SetupChange::of_json`).
        "pageSetup" => b.page_setup(sheet(b, a.u(0))?),
        "setPageSetup" => {
            let i = sheet(b, a.u(0))?;
            let change = crate::patch::SetupChange::of_json(a.at(1))?;
            b.set_page_setup(i, &change).map(|_| Json::Null)
        }
        // The picture of a section of a header or a footer (`LH`): its bytes in base64.
        "headerPicture" => {
            use base64::Engine;
            let i = sheet(b, a.u(0))?;
            let at = a.at(1).as_str().unwrap_or_default();
            Ok(b.page_extra(i)
                .pictures
                .iter()
                .find(|p| p.at == at)
                .map_or(Json::Null, |p| {
                    json!(base64::engine::general_purpose::STANDARD.encode(&p.data))
                }))
        }
        "printArea" => {
            let i = sheet(b, a.u(0))?;
            Ok(json!(b.print_area(i)))
        }
        "setPrintArea" => {
            let i = sheet(b, a.u(0))?;
            b.set_print_area(i, &a.s(1)).map(|()| Json::Null)
        }
        "addName" => {
            let scope = a.i(1);
            let scope = if scope < 0 {
                None
            } else {
                Some(sheet(b, scope as u32)?)
            };
            b.add_name(&a.s(0), scope, &a.s(2)).map(|()| Json::Null)
        }
        "deleteName" => {
            let scope = a.i(1);
            b.delete_name(&a.s(0), (scope >= 0).then_some(scope as usize));
            none
        }
        "calculate" => {
            b.calculate();
            none
        }
        _ => Err(ras_i18n::trf!(
            "Book に {method} はありません",
            "Book has no {method}"
        )),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// What a program does to its workbook when it starts changes nothing of what is drawn of
    /// it: the page that shows it already stays as it is (RAS on web).
    #[test]
    fn the_start_of_a_program_draws_nothing_again() {
        let b = Book::new_book();
        assert_eq!(effect(&b, "setFolder", &[json!("/project")]), Effect::None);
        assert_eq!(effect(&b, "setManual", &[json!(false)]), Effect::None);
        // (Another mode: the formulas may be calculated, and what says the mode drawn again.)
        assert_eq!(effect(&b, "setManual", &[json!(true)]), Effect::All);
    }

    /// Every method of the Node addon (`crates/ras-book/src/node.rs`) is one [`call`] takes, so
    /// that the run time finds the same `Book` in the browser.
    #[test]
    fn call_takes_every_method_it_lists() {
        let mut b = Book::new_book();
        for m in METHODS {
            assert_ne!(
                call(&mut b, m, &[]).err().as_deref(),
                Some(format!("Book に {m} はありません").as_str()),
                "{m} is in METHODS but not in call"
            );
        }
    }

    /// The functions of the tests (one list for the process: the tests run at once).
    fn udf_names() {
        Book::set_user_functions(&["RasTestTwice".to_string(), "RasTestTick".to_string()]);
    }

    /// The program's `@udf` functions: the calls that wait are handed to the run time before the
    /// next method, and what they returned is kept for the same arguments.
    #[test]
    fn formulas_call_the_programs_functions() {
        udf_names();
        // The run time's part (`bookClass`): calls the function (twice the value) for the calls
        // handed to it, and the method again.
        let mut asked: Vec<Json> = Vec::new();
        let mut run = |b: &mut Book, method: &str, args: Vec<Json>| -> Json {
            loop {
                let out = call(b, method, &args).unwrap();
                let Some(calls) = out.get("$udf").and_then(Json::as_array) else {
                    return out;
                };
                asked.extend(calls.iter().cloned());
                let results: Vec<Json> = calls
                    .iter()
                    .map(|c| json!([c["id"], c["args"][0]["value"].as_f64().unwrap() * 2.0]))
                    .collect();
                call(b, "udfResults", &[json!(results)]).unwrap();
                if let Some(then) = out.get("$then") {
                    return then.clone();
                }
            }
        };
        let at = |c: u32| vec![json!(0), json!(1), json!(c), json!(1), json!(c)];
        let with = |mut v: Vec<Json>, more: &[Json]| {
            v.extend(more.iter().cloned());
            v
        };
        let mut b = Book::new_book();
        run(&mut b, "setValues", with(at(1), &[json!([[3]])]));
        run(
            &mut b,
            "setFormulas",
            with(at(2), &[json!([["=RasTestTwice(A1)+1"]]), json!(false)]),
        );
        let value = |run: &mut dyn FnMut(&mut Book, &str, Vec<Json>) -> Json, b: &mut Book| {
            run(b, "get", with(at(2), &[json!("Value")]))
        };
        assert_eq!(value(&mut run, &mut b), json!([[7.0]]));
        // Other arguments: the function is called again; the same ones: not.
        run(&mut b, "setValues", with(at(1), &[json!([[5]])]));
        assert_eq!(value(&mut run, &mut b), json!([[11.0]]));
        run(&mut b, "setValues", with(at(1), &[json!([[3]])]));
        assert_eq!(value(&mut run, &mut b), json!([[7.0]]));
        // A formula of a saved workbook that calls it keeps its value until its arguments change,
        // and is calculated then (not kept as it was saved).
        let bytes = b.to_bytes().unwrap();
        let mut b = Book::open_bytes(&bytes).unwrap();
        run(&mut b, "setValues", with(at(1), &[json!([[4]])]));
        assert_eq!(value(&mut run, &mut b), json!([[9.0]]));
        assert_eq!(asked.len(), 3, "{asked:?}");
        assert_eq!(asked[0]["name"], "RASTESTTWICE");
        assert_eq!(asked[0]["sheet"], 0);
        assert_eq!(asked[0]["cell"], json!([1, 2]));
        assert_eq!(
            asked[0]["args"],
            json!([{ "ref": [[0, 1, 1, 1, 1]], "value": 3.0 }])
        );
    }

    /// A function that called `Application.Volatile` is called again whenever the workbook
    /// calculates (`Calculate` too); `CalculateFull` calls every function again.
    #[test]
    fn volatile_functions_are_called_whenever_the_workbook_calculates() {
        udf_names();
        let mut calls = 0;
        let mut run = |b: &mut Book, method: &str, args: Vec<Json>| -> Json {
            loop {
                let out = call(b, method, &args).unwrap();
                let Some(asked) = out.get("$udf").and_then(Json::as_array) else {
                    return out;
                };
                calls += asked.len();
                let results: Vec<Json> = asked
                    .iter()
                    .map(|c| json!([c["id"], calls, c["args"][0]["value"] == 1.0]))
                    .collect();
                call(b, "udfResults", &[json!(results)]).unwrap();
                if let Some(then) = out.get("$then") {
                    return then.clone();
                }
            }
        };
        let at = |c: u32| vec![json!(0), json!(1), json!(c), json!(1), json!(c)];
        let with = |mut v: Vec<Json>, more: &[Json]| {
            v.extend(more.iter().cloned());
            v
        };
        let mut b = Book::new_book();
        // B1 is volatile (its argument is 1), C1 is not.
        run(
            &mut b,
            "setFormulas",
            with(at(2), &[json!([["=RasTestTick(1)"]]), json!(false)]),
        );
        run(
            &mut b,
            "setFormulas",
            with(at(3), &[json!([["=RasTestTick(2)"]]), json!(false)]),
        );
        let value =
            |run: &mut dyn FnMut(&mut Book, &str, Vec<Json>) -> Json, b: &mut Book, c: u32| {
                run(b, "get", with(at(c), &[json!("Value")]))[0][0].clone()
            };
        let b1 = value(&mut run, &mut b, 2);
        let c1 = value(&mut run, &mut b, 3);
        // A cell neither refers to: B1 is calculated again, C1 not.
        run(&mut b, "setValues", with(at(5), &[json!([[1]])]));
        assert_ne!(value(&mut run, &mut b, 2), b1);
        assert_eq!(value(&mut run, &mut b, 3), c1);
        // Nothing written: nothing calculated, until `Calculate`.
        let b1 = value(&mut run, &mut b, 2);
        assert_eq!(value(&mut run, &mut b, 2), b1);
        run(&mut b, "touchVolatile", vec![]);
        run(&mut b, "recalculate", vec![]);
        assert_ne!(value(&mut run, &mut b, 2), b1);
        assert_eq!(value(&mut run, &mut b, 3), c1);
        // `CalculateFull`: both.
        run(&mut b, "calculate", vec![]);
        assert_ne!(value(&mut run, &mut b, 3), c1);
    }

    #[test]
    fn values_cross_as_the_addon_passes_them() {
        let mut b = Book::new_book();
        call(
            &mut b,
            "setValues",
            &[
                json!(0),
                json!(1),
                json!(1),
                json!(1),
                json!(2),
                json!([[1, "a"]]),
            ],
        )
        .unwrap();
        let got = call(
            &mut b,
            "get",
            &[
                json!(0),
                json!(1),
                json!(1),
                json!(1),
                json!(2),
                json!("Value"),
            ],
        )
        .unwrap();
        assert_eq!(got, json!([[1.0, "a"]]));
        assert_eq!(
            call(&mut b, "usedRange", &[json!(0)]).unwrap(),
            json!([1, 1, 1, 2])
        );
    }

    /// The run time's part for the tests of the formulas worked out on the side: runs the
    /// functions (`answer` gives `[value]` or `[value, volatile]` for a call) for the calls
    /// handed, notes them in `asked`, and calls the method again or takes its result.
    fn settle(
        b: &mut Book,
        asked: &std::cell::RefCell<Vec<Json>>,
        answer: &dyn Fn(&Json) -> Vec<Json>,
        method: &str,
        args: Vec<Json>,
    ) -> Json {
        for _ in 0..50 {
            let out = call(b, method, &args).unwrap();
            let mut next = out.clone();
            while let Some(calls) = next.get("$udf").and_then(Json::as_array) {
                asked.borrow_mut().extend(calls.iter().cloned());
                let results: Vec<Json> = calls
                    .iter()
                    .map(|c| {
                        let mut r = vec![c["id"].clone()];
                        r.extend(answer(c));
                        Json::Array(r)
                    })
                    .collect();
                next = call(b, "udfResults", &[json!(results)]).unwrap();
            }
            if out.get("$udf").is_none() {
                return out;
            }
            if let Some(then) = out.get("$then") {
                return then.clone();
            }
        }
        panic!("{method} does not settle");
    }

    /// `RasTestTwice`: twice its argument; `#VALUE!` for a text.
    fn twice(c: &Json) -> Vec<Json> {
        match c["args"][0]["value"].as_f64() {
            Some(n) => vec![json!(n * 2.0)],
            None => vec![json!({ "$t": "error", "v": 2015 })],
        }
    }

    fn range_args(a1: &str, more: &[Json]) -> Vec<Json> {
        let r = RangeRef::parse(a1).unwrap();
        let mut v = vec![
            json!(0),
            json!(r.start.row + 1),
            json!(r.start.col + 1),
            json!(r.end.row + 1),
            json!(r.end.col + 1),
        ];
        v.extend(more.iter().cloned());
        v
    }

    /// `Evaluate` with a function of the program: the method is answered once the function has
    /// run, with its value; the same call is not made again, in a cell either.
    #[test]
    fn evaluate_calls_the_programs_functions() {
        udf_names();
        let asked = std::cell::RefCell::new(Vec::new());
        let mut b = Book::new_book();
        let go = |b: &mut Book, m: &str, a: Vec<Json>| settle(b, &asked, &twice, m, a);
        go(&mut b, "setValues", range_args("A1", &[json!([[3]])]));
        let first = call(
            &mut b,
            "evaluate",
            &[json!(0), json!("=RasTestTwice(A1)+1")],
        )
        .unwrap();
        // (Not `#BUSY!` with the calls: the calls alone, for the method to be called again.)
        assert!(
            first.get("$udf").is_some() && first.get("$then").is_none(),
            "{first}"
        );
        // Asked again while the function runs (the function evaluates what calls it): no call
        // is handed twice, and the formula waits.
        let busy = call(
            &mut b,
            "evaluate",
            &[json!(0), json!("=RasTestTwice(A1)+1")],
        )
        .unwrap();
        assert_eq!(busy["$t"], "error", "{busy}");
        let id = first["$udf"][0]["id"].clone();
        call(&mut b, "udfResults", &[json!([[id, 6]])]).unwrap();
        let eval = |go: &dyn Fn(&mut Book, &str, Vec<Json>) -> Json, b: &mut Book, f: &str| {
            go(b, "evaluate", vec![json!(0), json!(f)])
        };
        assert_eq!(eval(&go, &mut b, "=RasTestTwice(A1)+1"), json!(7.0));
        assert_eq!(eval(&go, &mut b, "RasTestTwice(A1)*10"), json!(60.0));
        // The same call in the formula of the cell: the value is the one kept.
        go(
            &mut b,
            "setFormulas",
            range_args("A1", &[json!([["=1+2"]]), json!(false)]),
        );
        assert_eq!(eval(&go, &mut b, "=RasTestTwice(A1)"), json!(6.0));
        // Other arguments: called again. A function of a function, an array, a name.
        assert_eq!(
            eval(&go, &mut b, "=RasTestTwice(RasTestTwice(5))"),
            json!(20.0)
        );
        assert_eq!(
            eval(&go, &mut b, "=SUM(RasTestTwice(A1),RasTestTwice(4))"),
            json!(14.0)
        );
        go(
            &mut b,
            "addName",
            vec![
                json!("Doubled"),
                json!(-1),
                json!("=RasTestTwice(Sheet1!$A$1)+100"),
            ],
        );
        assert_eq!(eval(&go, &mut b, "=Doubled"), json!(106.0));
        // A function that fails (`#VALUE!`, as the run time answers for an error raised).
        assert_eq!(
            eval(&go, &mut b, "=RasTestTwice(\"x\")"),
            json!({ "$t": "error", "v": 2015 })
        );
        assert_eq!(
            eval(&go, &mut b, "=IFERROR(RasTestTwice(\"x\"),-1)"),
            json!(-1.0)
        );
        // An argument that is another one each time it is worked out: the method called again
        // works its formula out at the time it was first, and ends.
        let before = asked.borrow().len();
        assert!(eval(&go, &mut b, "=RasTestTwice(NOW())").as_f64().is_some());
        assert_eq!(asked.borrow().len(), before + 1);
        // (5, 10, 4, "x" and the time: the function of a function was not called with a
        // value that waited.)
        assert_eq!(asked.borrow().len(), 5, "{asked:?}");
    }

    /// A conditional format whose formula calls a function of the program gives its format
    /// once the function has run, another when a cell the function is given changes, and the
    /// sheet drawn before the function ran is drawn again.
    #[test]
    fn conditional_formats_call_the_programs_functions() {
        udf_names();
        let asked = std::cell::RefCell::new(Vec::new());
        let mut b = Book::new_book();
        let go = |b: &mut Book, m: &str, a: Vec<Json>| settle(b, &asked, &twice, m, a);
        go(
            &mut b,
            "setValues",
            range_args("A1:A3", &[json!([[3], [1], [4]])]),
        );
        let p = go(
            &mut b,
            "addCondition",
            range_args(
                "A1:A3",
                &[json!({ "type": "expression", "formula1": "RasTestTwice(A1)>5" })],
            ),
        );
        go(
            &mut b,
            "setConditionFormat",
            vec![json!(0), p, json!({ "bold": true })],
        );
        let bold = |go: &dyn Fn(&mut Book, &str, Vec<Json>) -> Json, b: &mut Book, a1: &str| {
            go(b, "displayFormat", range_args(a1, &[json!("font.bold")]))
        };
        assert_eq!(bold(&go, &mut b, "A1"), json!(true));
        assert_eq!(bold(&go, &mut b, "A2"), json!(false));
        assert_eq!(bold(&go, &mut b, "A3"), json!(true));
        let n = asked.borrow().len();
        assert_eq!(n, 3);
        // Asked again: the values are kept.
        assert_eq!(bold(&go, &mut b, "A1"), json!(true));
        // A cell the function is given changes: the format follows.
        go(
            &mut b,
            "setValues",
            range_args("A1:A2", &[json!([[2], [9]])]),
        );
        assert_eq!(bold(&go, &mut b, "A1"), json!(false));
        assert_eq!(bold(&go, &mut b, "A2"), json!(true));
        assert_eq!(asked.borrow().len(), n + 2);
        // The workbook drawn: with the values once the run time settled the rules.
        let whole = RangeRef::parse("A1:C5").unwrap();
        let drawn = |b: &mut Book| -> Vec<bool> {
            let fx = b.cond_shown(0, whole);
            (0..3)
                .map(|r| fx.get(&(r, 0)).is_some_and(|f| f.bold == Some(true)))
                .collect()
        };
        assert_eq!(drawn(&mut b), [false, true, true]);
        b.track_changes();
        go(&mut b, "setValues", range_args("A3", &[json!([[0.5]])]));
        go(&mut b, "settleRules", vec![]);
        assert_eq!(asked.borrow().len(), n + 3);
        assert_eq!(drawn(&mut b), [false, true, false]);
        assert!(!b.take_changes().all);
        // Drawn before the function ran (the page draws on its own): no format yet, and all
        // is drawn again when the value came, before the next method.
        call(&mut b, "setValues", &range_args("A3", &[json!([[50]])])).unwrap();
        assert_eq!(drawn(&mut b), [false, true, false]);
        assert!(!b.take_changes().all);
        go(&mut b, "sheetIndex", vec![json!("Sheet1")]);
        assert_eq!(asked.borrow().len(), n + 4);
        assert!(b.take_changes().all);
        assert_eq!(drawn(&mut b), [false, true, true]);
        // A name that calls the function, and a threshold of a color scale that does.
        go(
            &mut b,
            "addName",
            vec![
                json!("Big"),
                json!(-1),
                json!("=RasTestTwice(Sheet1!$A$1)>100"),
            ],
        );
        let p = go(
            &mut b,
            "addCondition",
            range_args("B1", &[json!({ "type": "expression", "formula1": "Big" })]),
        );
        go(
            &mut b,
            "setConditionFormat",
            vec![json!(0), p, json!({ "bold": true })],
        );
        go(&mut b, "setValues", range_args("B1", &[json!([["x"]])]));
        assert_eq!(bold(&go, &mut b, "B1"), json!(false));
        go(&mut b, "setValues", range_args("A1", &[json!([[70]])]));
        go(&mut b, "settleRules", vec![]);
        assert!(
            b.cond_shown(0, whole)
                .get(&(0, 1))
                .is_some_and(|f| f.bold == Some(true))
        );
        // A function that fails gives no format, as an error value gives none.
        go(&mut b, "setValues", range_args("A1", &[json!([["text"]])]));
        assert_eq!(bold(&go, &mut b, "A1"), json!(false));
        assert_eq!(bold(&go, &mut b, "B1"), json!(false));
        // While calculation is manual the formats are worked out all the same, as in Excel.
        go(&mut b, "setManual", vec![json!(true)]);
        go(&mut b, "setValues", range_args("A1", &[json!([[40]])]));
        assert_eq!(bold(&go, &mut b, "A1"), json!(true));
        // A formula that is another one each time it is worked out (the time): drawn with the
        // value the function gave when the rules were settled.
        let p = go(
            &mut b,
            "addCondition",
            range_args(
                "C1",
                &[json!({ "type": "expression", "formula1": "RasTestTwice(NOW())>5" })],
            ),
        );
        go(
            &mut b,
            "setConditionFormat",
            vec![json!(0), p, json!({ "bold": true })],
        );
        go(&mut b, "setValues", range_args("C1", &[json!([["x"]])]));
        go(&mut b, "settleRules", vec![]);
        std::thread::sleep(std::time::Duration::from_millis(5));
        let n = asked.borrow().len();
        assert!(
            b.cond_shown(0, whole)
                .get(&(0, 2))
                .is_some_and(|f| f.bold == Some(true))
        );
        go(&mut b, "sheetIndex", vec![json!("Sheet1")]);
        assert_eq!(asked.borrow().len(), n);
    }

    /// A volatile function called by a conditional format is called again when the workbook
    /// calculates, and every function after `CalculateFull`.
    #[test]
    fn volatile_functions_of_conditional_formats_are_called_again() {
        udf_names();
        let asked = std::cell::RefCell::new(Vec::new());
        let volatile = |c: &Json| vec![json!(10), json!(c["args"][0]["value"] == 1.0)];
        let mut b = Book::new_book();
        let go = |b: &mut Book, m: &str, a: Vec<Json>| settle(b, &asked, &volatile, m, a);
        for (a1, arg) in [("A1", 1), ("B1", 2)] {
            go(&mut b, "setValues", range_args(a1, &[json!([[1]])]));
            let f = format!("RasTestTick({arg})>5");
            let p = go(
                &mut b,
                "addCondition",
                range_args(a1, &[json!({ "type": "expression", "formula1": f })]),
            );
            go(
                &mut b,
                "setConditionFormat",
                vec![json!(0), p, json!({ "bold": true })],
            );
        }
        let count = |b: &mut Book| {
            assert_eq!(
                go(
                    b,
                    "displayFormat",
                    range_args("A1:B1", &[json!("font.bold")])
                ),
                json!(true)
            );
            go(b, "settleRules", vec![]);
            asked.borrow().len()
        };
        assert_eq!(count(&mut b), 2);
        assert_eq!(count(&mut b), 2);
        // The workbook calculates (a cell written): the volatile one again.
        call(&mut b, "setValues", &range_args("D1", &[json!([[1]])])).unwrap();
        assert_eq!(count(&mut b), 3);
        call(&mut b, "touchVolatile", &[]).unwrap();
        call(&mut b, "recalculate", &[]).unwrap();
        assert_eq!(count(&mut b), 4);
        call(&mut b, "calculate", &[]).unwrap();
        assert_eq!(count(&mut b), 6);
    }

    /// An input rule whose formula calls a function of the program: what is typed stays until
    /// the function has run and is refused then; the cells the rule does not allow are marked.
    #[test]
    fn input_rules_call_the_programs_functions() {
        udf_names();
        let asked = std::cell::RefCell::new(Vec::new());
        let mut b = Book::new_book();
        let go = |b: &mut Book, m: &str, a: Vec<Json>| settle(b, &asked, &twice, m, a);
        go(
            &mut b,
            "addValidation",
            range_args(
                "A1:A5",
                &[json!({ "type": "custom", "formula1": "RasTestTwice(A1)>5", "error": "small" })],
            ),
        );
        go(
            &mut b,
            "addValidation",
            range_args(
                "B1",
                &[
                    json!({ "type": "whole", "operator": "lessThan", "formula1": "RasTestTwice($A$1)" }),
                ],
            ),
        );
        let rules = b.validation_rules(0);
        let typed = |b: &mut Book, a1: &str, v: Json| -> Json {
            let r = RangeRef::parse(a1).unwrap();
            call(b, "setValues", &range_args(a1, &[json!([[v]])])).unwrap();
            match b.refused(0, &rules, r) {
                // (Known already: decided at once.)
                Some(m) => json!(m),
                None => {
                    let out = settle(b, &asked, &twice, "entryRefused", vec![]);
                    // (Asked once more: nothing waits.)
                    assert_eq!(call(b, "entryRefused", &[]).unwrap(), Json::Null);
                    out
                }
            }
        };
        assert_eq!(typed(&mut b, "A1", json!(1)), json!("small"));
        assert_eq!(typed(&mut b, "A1", json!(3)), Json::Null);
        assert_eq!(typed(&mut b, "A2", json!(2)), json!("small"));
        // (The same call as before: refused without waiting.)
        assert_eq!(typed(&mut b, "A3", json!(2)), json!("small"));
        // A bound that is a function: 6 here.
        assert_eq!(typed(&mut b, "B1", json!(5)), Json::Null);
        assert!(typed(&mut b, "B1", json!(6)).is_string());
        // A function that fails allows nothing.
        assert_eq!(typed(&mut b, "A4", json!("text")), json!("small"));
        // The cells marked ("無効データのマーク") once the rules are settled: A2, A3, A4, B1.
        call(&mut b, "setValues", &range_args("A5", &[json!([[0]])])).unwrap();
        go(&mut b, "settleRules", vec![]);
        let n = asked.borrow().len();
        let invalid = b.invalid_cells(0, &rules);
        assert_eq!(
            invalid,
            [
                json!([0, 1]),
                json!([1, 0]),
                json!([2, 0]),
                json!([3, 0]),
                json!([4, 0])
            ]
        );
        assert_eq!(asked.borrow().len(), n);
        assert_eq!(
            call(&mut b, "sheetIndex", &[json!("Sheet1")]).unwrap(),
            json!(0)
        );
    }
}
