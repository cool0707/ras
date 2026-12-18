//! A workbook as the debug run time's stand-in for Excel sees it (spec §14.10.8).
//!
//! The cells are held once, in the file as umya-spreadsheet read it: values (constants and the
//! last results of formulas), formats, and with each formula the engine calculates that formula
//! as the engine parsed it. The formula engine reads and writes them there (through
//! `spreadsheet_calc`, spreadsheet-core's adapter between the two, which xljs shares), so
//! what moves cells (cells inserted and deleted in `book/edit.rs`, cut, copied and pasted in
//! `book/paste.rs`, sorted and filtered in `book/sort.rs`) moves them once. Every write is
//! noted and what depends on it is calculated again before the next read, as Excel does in
//! automatic calculation.
//!
//! There is no model of the workbook but the file. What the engine reads that is not a cell
//! (sheets, names, tables, merged cells, hidden rows, filters) it asks, and is answered from
//! the file each time (`spreadsheet_calc::Info`); what changes those changes the file, and
//! tells nobody. Kept beside the file is only what it has no place for: an id of each sheet,
//! and what dynamic arrays spill, which saving writes into the file with the text of the
//! formulas (`Book::store`).
//!
//! How the file is read into the engine follows xljs (`src/api/xlsx_calc.rs`), which uses the
//! same engine (spreadsheet-core's `gridcraft/`): shared, array and dynamic-array formulas, implicit
//! intersection of formulas saved without dynamic-array metadata, and formulas the engine would
//! not work out as Excel does (unknown functions, external references, data tables) keep the
//! value they were saved with.
//!
//! Positions are 0-based here (`CellRef`, `RangeRef`); the addon converts.

use std::collections::{HashMap, HashSet};
use std::io::Cursor;
use std::path::Path;
use std::sync::Arc;

use gridcraft_calc::{BookRead, Calc};
use gridcraft_core::{Array, CellError, CellRef, DateSystem, RangeRef, Value};
use gridcraft_formula::{Expr, SheetSel};
use gridcraft_model as gm;
use gridcraft_numfmt::NumberFormat;
use gridcraft_xlsx_formulas::{FunctionInfo, Names, SaveAs, apply_legacy, fmla, save_as};
use umya_spreadsheet::{Cell, CellFormulaValues, CellRawValue};

pub type Result<T> = std::result::Result<T, String>;

/// What the engine asks about worksheet functions when it reads formulas saved without
/// dynamic-array metadata.
const FUNCTIONS: FunctionInfo = FunctionInfo {
    is_builtin: |name| gridcraft_functions::lookup(name).is_some(),
    is_scalar_arg: |name, i| gridcraft_functions::lookup(name).is_none_or(|s| s.is_scalar_arg(i)),
};

/// Functions the engine has only a stand-in for.
const STAND_INS: &[&str] = &[
    "CUBEKPIMEMBER",
    "CUBEMEMBER",
    "CUBEMEMBERPROPERTY",
    "CUBERANKEDMEMBER",
    "CUBESET",
    "CUBESETCOUNT",
    "CUBEVALUE",
    "FILTERXML",
    "WEBSERVICE",
];

pub const MAX_ROWS: u32 = gridcraft_core::addr::MAX_ROWS;
pub const MAX_COLS: u32 = gridcraft_core::addr::MAX_COLS;

/// The number format Excel gives a cell when a date is written into it: the short date of the
/// system (the built-in formats 14 and 22), which `NumberFormat` spells as the United States
/// do. What the cell shows, and `NumberFormatLocal`, are the system's: Japanese here, as
/// everywhere in the stand-in (`local_format`).
const DATE_FORMAT: &str = "m/d/yyyy";
const DATE_TIME_FORMAT: &str = "m/d/yyyy h:mm";
const TIME_FORMAT: &str = "h:mm:ss";

/// The number format a Japanese Excel shows a cell by, and says its `NumberFormatLocal` is.
pub fn local_format(code: &str) -> &str {
    // The system's long date and time (`[$-F800]`, `[$-F400]`), as Japanese Windows has them.
    let system = code.get(..8).unwrap_or_default();
    if system.eq_ignore_ascii_case("[$-F800]") {
        return "yyyy\"年\"m\"月\"d\"日\"";
    }
    if system.eq_ignore_ascii_case("[$-F400]") {
        return "h:mm:ss";
    }
    match code {
        DATE_FORMAT => "yyyy/m/d",
        DATE_TIME_FORMAT => "yyyy/m/d h:mm",
        "General" => "G/標準",
        other => other,
    }
}

/// The number format of a style, as the file has it ("General" without one).
fn style_format_code(style: &umya_spreadsheet::Style) -> String {
    format_code(style).to_string()
}

/// [`style_format_code`], as the style has it.
fn format_code(style: &umya_spreadsheet::Style) -> &str {
    style
        .number_format()
        .map(|f| f.format_code())
        .filter(|s| !s.is_empty())
        .unwrap_or("General")
}

/// The style of the cell stored at `at` (`None`: no cell is, the row's or the column's is the
/// cell's: [`Book::style_at`]).
fn stored_style(
    file: &umya_spreadsheet::Workbook,
    si: usize,
    at: CellRef,
) -> Option<&umya_spreadsheet::Style> {
    file.sheet(si).ok()?.cell(coord(at)).map(|c| c.style())
}

/// The number format of a style as a Japanese Excel shows it: a built-in format as Japanese
/// Excel has it (`local_builtin`), the others as `local_format` spells them.
/// A format the file defines in its `<numFmts>`, even under a built-in id, Excel shows as the
/// file has it (`"$"#,##0.00_);[Red]\("$"#,##0.00\)` for id 8 of a workbook made in the United
/// States): `NumberingFormat::is_built_in`.
fn style_shown_code(style: &umya_spreadsheet::Style) -> String {
    shown_code(style).to_string()
}

/// [`style_shown_code`], as the style has it (a cell's is worked out for each cell drawn).
fn shown_code(style: &umya_spreadsheet::Style) -> &str {
    if let Some(code) = style
        .number_format()
        .filter(|f| f.is_built_in())
        .map(|f| f.number_format_id())
        .and_then(local_builtin)
    {
        return code;
    }
    match style.number_format().map(|f| f.format_code()) {
        Some(code) if !code.is_empty() && code != "General" => local_format(code),
        _ => "General",
    }
}

/// The number formats parsed, by their codes. (Looked up for each cell drawn: a few codes, short,
/// hashed as FNV-1a does.)
type Formats = HashMap<String, NumberFormat, std::hash::BuildHasherDefault<CodeHasher>>;

#[derive(Default)]
struct CodeHasher(u64);

impl std::hash::Hasher for CodeHasher {
    fn write(&mut self, bytes: &[u8]) {
        let mut h = if self.0 == 0 {
            0xcbf2_9ce4_8422_2325
        } else {
            self.0
        };
        for b in bytes {
            h = (h ^ u64::from(*b)).wrapping_mul(0x0100_0000_01b3);
        }
        self.0 = h;
    }

    fn finish(&self) -> u64 {
        self.0
    }
}

/// The number format of `code`, parsed once.
fn format_in<'a>(formats: &'a mut Formats, code: &str) -> &'a NumberFormat {
    if !formats.contains_key(code) {
        formats.insert(code.to_string(), NumberFormat::parse(code));
    }
    &formats[code]
}

/// The built-in number formats (a `numFmtId` without a `numFmt` of the file) whose code a
/// Japanese Excel 2021 shows differently from the United States' (read from Excel itself).
/// Those with Japanese eras (27-29, 36, 50, 51, 54, 57, 58) are as Japanese Excel has them.
fn local_builtin(id: u32) -> Option<&'static str> {
    Some(match id {
        5 | 63 => "¥#,##0;¥-#,##0",
        6 | 64 => "¥#,##0;[Red]¥-#,##0",
        7 | 65 => "¥#,##0.00;¥-#,##0.00",
        8 | 66 => "¥#,##0.00;[Red]¥-#,##0.00",
        14 | 71 | 72 => "yyyy/m/d",
        22 | 78 => "yyyy/m/d h:mm",
        23 => "$#,##0_);($#,##0)",
        27 | 36 | 50 | 57 => era::ERA_SHORT,
        28 | 29 | 51 | 54 | 58 => era::ERA_LONG,
        24 => "$#,##0_);[Red]($#,##0)",
        25 => "$#,##0.00_);($#,##0.00)",
        26 => "$#,##0.00_);[Red]($#,##0.00)",
        30 => "m/d/yy",
        31 => "yyyy\"年\"m\"月\"d\"日\"",
        32 => "h\"時\"mm\"分\"",
        33 => "h\"時\"mm\"分\"ss\"秒\"",
        34 | 52 | 55 => "yyyy\"年\"m\"月\"",
        35 | 53 | 56 => "m\"月\"d\"日\"",
        37 => "#,##0;-#,##0",
        38 => "#,##0;[Red]-#,##0",
        39 => "#,##0.00;-#,##0.00",
        40 => "#,##0.00;[Red]-#,##0.00",
        41 => "_ * #,##0_ ;_ * -#,##0_ ;_ * \"-\"_ ;_ @_ ",
        42 => "_ ¥* #,##0_ ;_ ¥* -#,##0_ ;_ ¥* \"-\"_ ;_ @_ ",
        43 => "_ * #,##0.00_ ;_ * -#,##0.00_ ;_ * \"-\"??_ ;_ @_ ",
        44 => "_ ¥* #,##0.00_ ;_ ¥* -#,##0.00_ ;_ ¥* \"-\"??_ ;_ @_ ",
        59 => "0",
        60 => "0.00",
        61 => "#,##0",
        62 => "#,##0.00",
        67 => "0%",
        68 => "0.00%",
        69 => "# ?/?",
        70 => "# ??/??",
        73 => "d-mmm-yy",
        74 => "d-mmm",
        75 => "mmm-yy",
        76 => "h:mm",
        77 => "h:mm:ss",
        79 => "mm:ss",
        80 => "[h]:mm:ss",
        81 => "mm:ss.0",
        _ => return None,
    })
}

/// A number under 1E-4 in the General format, as Excel shows it when all its digits fit in 11
/// characters in fixed notation (0.000012345, not 1.2345E-05); None for the others.
fn general_small(n: f64) -> Option<String> {
    if n == 0.0 || !n.is_finite() || n.abs() >= 1e-4 {
        return None;
    }
    // The 15 significant digits Excel keeps.
    let sci = format!("{:.14e}", n.abs());
    let (mantissa, exp) = sci.split_once('e')?;
    let exp: i32 = exp.parse().ok()?;
    let digits = mantissa.replace('.', "");
    let digits = digits.trim_end_matches('0');
    let zeros = usize::try_from(-exp - 1).ok()?;
    // (Excel's 11 characters do not count the minus sign: -0.000012345.)
    let s = format!("0.{}{digits}", "0".repeat(zeros));
    let sign = if n < 0.0 { "-" } else { "" };
    (s.len() <= 11).then(|| format!("{sign}{s}"))
}

// ---------------------------------------------------------------------------- values

/// A value as the program sees it (VBA's `Variant` of a cell).
#[derive(Clone, Debug, PartialEq)]
pub enum Val {
    Empty,
    Num(f64),
    Text(String),
    Bool(bool),
    /// A serial date (the cell's number format is a date format).
    Date(f64),
    /// VBA's `CVErr` number (`xlErrNA` = 2042).
    Err(i32),
}

/// VBA's error number of a cell error (`XlCVError`).
pub fn error_number(e: CellError) -> i32 {
    match e {
        CellError::Null => 2000,
        CellError::Div0 => 2007,
        CellError::Value => 2015,
        CellError::Ref => 2023,
        CellError::Name => 2029,
        CellError::Num => 2036,
        CellError::NA => 2042,
        CellError::GettingData => 2043,
        CellError::Spill => 2045,
        CellError::Blocked => 2047,
        CellError::Calc => 2050,
        _ => 2015,
    }
}

fn error_of_number(n: i32) -> CellError {
    match n {
        2000 => CellError::Null,
        2007 => CellError::Div0,
        2023 => CellError::Ref,
        2029 => CellError::Name,
        2036 => CellError::Num,
        2042 => CellError::NA,
        2043 => CellError::GettingData,
        2045 => CellError::Spill,
        2047 => CellError::Blocked,
        2050 => CellError::Calc,
        _ => CellError::Value,
    }
}

/// The value of an engine value for the program. `date`: the cell shows a date.
pub fn val_of(v: &Value, date: bool) -> Val {
    match v {
        Value::Empty => Val::Empty,
        Value::Number(n) if date => Val::Date(*n),
        Value::Number(n) => Val::Num(*n),
        Value::Text(s) => Val::Text(s.to_string()),
        Value::Bool(b) => Val::Bool(*b),
        // Excel shows 0 for a circular reference (and warns).
        Value::Error(CellError::Circ) => Val::Num(0.0),
        Value::Error(e) => Val::Err(error_number(*e)),
        Value::Array(a) => val_of(a.data.first().unwrap_or(&Value::Empty), date),
    }
}

pub fn value_of_val(v: &Val) -> Value {
    match v {
        Val::Empty => Value::Empty,
        Val::Num(n) | Val::Date(n) => Value::number(*n),
        Val::Text(s) => Value::text(s.as_str()),
        Val::Bool(b) => Value::Bool(*b),
        Val::Err(n) => Value::Error(error_of_number(*n)),
    }
}

use spreadsheet_calc::{at_of, coord};

// ---------------------------------------------------------------------------- reading the file

/// The color a filter by a color shows: the fill of the differential format `dxf` (`font`: as
/// the text's color); None for one that is not a plain color (a theme's).
fn filter_color(file: &umya_spreadsheet::Workbook, dxf: u32, font: bool) -> Option<gm::Color> {
    let style = file.differential_format(dxf)?;
    let fill = style.fill()?.pattern_fill()?;
    let fg = fill.foreground_color();
    if *fill.pattern_type() == umya_spreadsheet::PatternValues::None
        || (font && fg.is_some_and(umya_spreadsheet::Color::automatic))
    {
        return Some(gm::Color::Auto);
    }
    let rgb = |c: &umya_spreadsheet::Color| {
        let argb = c.argb_str();
        (argb.len() >= 6).then(|| argb[argb.len() - 6..].to_string())
    };
    let hex = fg
        .and_then(rgb)
        .or_else(|| fill.background_color().and_then(rgb))?;
    gm::Color::from_hex(&hex)
}

/// The differential format a filter by the color `color` filters by, as Excel writes it: a
/// solid fill of the color on white; no fill for a cell without one, the automatic color for
/// text of it.
fn filter_format(color: &gm::Color, font: bool) -> umya_spreadsheet::Style {
    let mut style = umya_spreadsheet::Style::default();
    let fill = style.fill_mut().pattern_fill_mut();
    match color {
        gm::Color::Rgb(rgb) => {
            fill.set_pattern_type(umya_spreadsheet::PatternValues::Solid);
            fill.foreground_color_mut()
                .set_argb_str(format!("FF{rgb:06X}"));
            fill.background_color_mut().set_argb_str("FFFFFFFF");
        }
        gm::Color::Auto if font => {
            fill.set_pattern_type(umya_spreadsheet::PatternValues::Solid);
            fill.foreground_color_mut().set_automatic(true);
            fill.background_color_mut().set_indexed(65);
        }
        _ => {
            fill.set_pattern_type(umya_spreadsheet::PatternValues::None);
            fill.foreground_color_mut().set_indexed(64);
            fill.background_color_mut().set_indexed(65);
        }
    }
    style
}

/// What a column of a filter of the file shows, for the engine.
fn file_criterion(
    file: &umya_spreadsheet::Workbook,
    c: &umya_spreadsheet::FilterCriteria,
) -> Option<gm::FilterCriterion> {
    use umya_spreadsheet::FilterCriteria as F;
    Some(match c {
        F::Values { values, blank } => gm::FilterCriterion::Values {
            values: values.clone(),
            blanks: *blank,
        },
        F::Custom { tests, and } => gm::FilterCriterion::Custom {
            a: tests.first()?.clone(),
            b: tests.get(1).cloned(),
            and: *and,
        },
        F::Top10 { top, percent, val } => gm::FilterCriterion::Top10 {
            bottom: !*top,
            percent: *percent,
            count: *val as u32,
        },
        F::Color { dxf_id, cell_color } => {
            let color = filter_color(file, (*dxf_id)?, !*cell_color)?;
            if *cell_color {
                gm::FilterCriterion::FillColor(color)
            } else {
                gm::FilterCriterion::FontColor(color)
            }
        }
        F::Icon { icon_set, icon_id } => gm::FilterCriterion::Icon {
            set: icon_set.clone(),
            id: *icon_id,
        },
    })
}

/// The most references between formulas looked at for the loops of a workbook read
/// ([`Book::circular_references`]): past them, its loops are told once it is calculated.
const LOOP_REFERENCES: usize = 4_000_000;

/// What the engine is given of the formulas of a file (`spreadsheet_calc::unsupported`): not
/// the functions it has only a stand-in for, the program's own functions too, and no name that
/// refers to another workbook.
const SUPPORTS: spreadsheet_calc::Supports<'static> = spreadsheet_calc::Supports {
    function: &|name| {
        (gridcraft_calc::is_known_function(name)
            && !STAND_INS.contains(&name.to_ascii_uppercase().as_str()))
            || udf::is_name(name)
    },
    name_outside: &|formula| !ext_links::link_refs(formula).is_empty(),
};

fn seed() -> u64 {
    // GridCraft's clock, which is the browser's on wasm32 (where `SystemTime::now` panics).
    gridcraft_core::date::unix_now_ms()
        .map(|ms| (ms * 1_000_000.0) as u64)
        .unwrap_or(1)
}

// ---------------------------------------------------------------------------- the workbook

/// What `get` reads of the cells of a range.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Read {
    /// `Range.Value`: dates as dates.
    Value,
    /// `Range.Value2`: dates as numbers.
    Value2,
    /// `Range.Formula`: formulas as formulas saved without dynamic-array metadata are written.
    Formula,
    /// `Range.Formula2`: formulas as dynamic-array Excel shows them.
    Formula2,
    /// `Range.FormulaR1C1`.
    FormulaR1C1,
    /// `Range.Text`: the values as the cells show them.
    Text,
    /// `Range.NumberFormat`.
    NumberFormat,
}

/// The direction of `Range.End`.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Dir {
    Up,
    Down,
    Left,
    Right,
}

pub struct Book {
    /// The file: it holds the cells, and what the engine keeps of the workbook (`grid`): the
    /// results, the parsed formulas, what arrays spill, how it is calculated.
    file: umya_spreadsheet::Workbook,
    /// What is kept of each sheet of the file beside it (`beside`): its id.
    sheets: Vec<beside::Beside>,
    /// The date system of the file.
    date_system: DateSystem,
    calc: Calc,
    /// The trees the formulas of one shape share ([`Book::share`]).
    shapes: gm::Shapes,
    /// Cells written since the engine last calculated.
    pending: Vec<gridcraft_calc::Key>,
    /// Something other than cells changed (sheets, names): the graph is built again.
    rebuild: bool,
    /// Of `rebuild`: only what the cells give changed (rows hidden, cells moved), which the
    /// calculation lists ([`Book::take_changes`] then tells the cells, not everything).
    rebuild_quiet: bool,
    /// The formulas the references of an edit changed, as they were before, while they are
    /// kept ([`Book::keep_refs`]).
    refs_kept: Option<live::SavedFormulas>,
    /// The cells the edits of objects wrote (those linked to controls), as they were before,
    /// while they are kept ([`Book::keep_cells`]).
    cells_kept: Option<Vec<live::Saved>>,
    /// The cells written to since [`Book::take_changes`] was last asked, when they are listed
    /// ([`Book::track_changes`]).
    touched: Option<Vec<(usize, CellRef)>>,
    /// The ranges noted as changed otherwise than by what their cells hold (their formats),
    /// while the cells that change are listed ([`Book::mark_changed`]).
    marked: Vec<(usize, RangeRef)>,
    /// How many of `marked` are cells that only look otherwise ([`Book::mark_looks`]).
    marked_looks: usize,
    /// The sheets whose rows or columns were given other formats, noted likewise
    /// ([`Book::mark_styled`]).
    marked_styled: Vec<usize>,
    /// Every formula was calculated again since [`Book::take_changes`] was last asked.
    all_changed: bool,
    /// The cells inserted and deleted since then, while the cells that change are listed.
    shifted: Vec<live::Moved>,
    /// The last rows (columns) sorted, while the cells that change are listed: what puts them
    /// back ([`Book::take_order`]).
    last_order: Option<live::Order>,
    names: Names,
    /// Number formats parsed so far.
    formats: Formats,
    /// While `rebuild`: the graph was built again already, for a formula entered in manual
    /// calculation (the formulas still wait to be calculated).
    graph_built: bool,
    /// The loops of the formulas read from the file were looked for ([`Book::circular_references`]):
    /// the file holds them as values, so that the engine, which did not calculate them, does not
    /// know of them.
    loops_found: bool,
    /// The sheets (by their id in the model) whose rows `Range.AdvancedFilter` hid in place,
    /// with the rows of the list.
    advanced: HashMap<u64, RangeRef>,
    /// The links to other workbooks (`ext_links`).
    links: ext_links::Links,
    /// Counts the edits made of the drawing objects and the controls (what is drawn of them
    /// changed when it did).
    drawn_rev: u64,
    /// How many times the program changed the drawing objects and the controls of a sheet (by
    /// its id in the model) other than the values of its controls: the sheets a page draws
    /// the objects of from the model ([`Book::objects_rev`]), the others from their file.
    objects_revs: HashMap<u64, u64>,
    /// The program's `@udf` functions, which the formulas call (`udf`).
    udfs: Option<std::sync::Arc<udf::Udfs>>,
    /// A method of the program is being called ([`Book::method_begins`]): the formulas worked
    /// out on the side are worked out for it.
    in_method: bool,
    /// The time the formulas worked out on the side are worked out at, for a method called
    /// again after the functions it waited for have run (so that `NOW()` among the arguments of
    /// one gives the call it has the value of).
    side_now: Option<f64>,
    /// The time the rules were last settled at ([`Book::settle_rules`]): what is drawn after
    /// works its formulas out at that time, and so with the values the functions gave then.
    drawn_now: Option<f64>,
    /// The methods the run time is to call again (their names and arguments), with the time
    /// their formulas were worked out at.
    retried: HashMap<String, f64>,
    /// What was typed into cells whose input rules wait for the program's functions (the
    /// sheet, the cells, their rules): [`Book::entry_refused`].
    entries: Vec<(usize, RangeRef, Vec<crate::patch::Validation>)>,
}

impl Book {
    /// A new workbook with one sheet, as `Workbooks.Add` makes.
    pub fn new_book() -> Book {
        let mut file = umya_spreadsheet::new_file();
        // The Normal font of Excel in Japanese, what the sizes of the cells come from: written
        // and read again, it is the first font of the workbook (that of the cells without a
        // font of their own).
        file.set_default_font("游ゴシック", 11.0);
        let mut bytes = Vec::new();
        if umya_spreadsheet::writer::xlsx::write_writer(&file, &mut bytes).is_ok()
            && let Ok(read) =
                umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(&bytes))
        {
            file = read;
        }
        if let Ok(ws) = file.sheet_mut(0) {
            ws.set_code_name("Sheet1");
        }
        Book::from_file(file, true)
    }

    /// The workbook as Excel opens it: the formulas that change on their own (RAND, NOW, ...)
    /// calculated again.
    pub fn open(path: &Path) -> Result<Book> {
        let file = umya_spreadsheet::reader::xlsx::read(path).map_err(|e| {
            ras_i18n::trf!(
                "{} を開けません（{e}）",
                "Cannot open {} ({e})",
                path.display()
            )
        })?;
        let mut book = Book::from_file(file, true);
        if let Some(dir) = std::path::absolute(path)
            .ok()
            .and_then(|p| p.parent().map(|d| d.to_string_lossy().into_owned()))
        {
            book.set_folder(&dir);
        }
        Ok(book)
    }

    pub fn open_bytes(data: &[u8]) -> Result<Book> {
        Book::open_bytes_as(data, true)
    }

    /// The workbook with the values its file has: the formulas that change on their own
    /// (RAND, NOW, ...) not calculated again (those without a value are). For a workbook shown
    /// again after an edit of it: Excel calculates them when cells are entered (the edit wrote
    /// them so), not when a shape or its text is changed.
    pub fn open_saved(path: &Path) -> Result<Book> {
        let file = umya_spreadsheet::reader::xlsx::read(path).map_err(|e| {
            ras_i18n::trf!(
                "{} を開けません（{e}）",
                "Cannot open {} ({e})",
                path.display()
            )
        })?;
        let mut book = Book::from_file(file, false);
        if let Some(dir) = std::path::absolute(path)
            .ok()
            .and_then(|p| p.parent().map(|d| d.to_string_lossy().into_owned()))
        {
            book.set_folder(&dir);
        }
        Ok(book)
    }

    /// `open_bytes`, or (`volatile` false) `open_saved`.
    pub fn open_bytes_as(data: &[u8], volatile: bool) -> Result<Book> {
        let file = umya_spreadsheet::reader::xlsx::read_reader(Cursor::new(data)).map_err(|e| {
            ras_i18n::trf!(
                "ブックを開けません（{e}）",
                "Cannot open the workbook ({e})"
            )
        })?;
        Ok(Book::from_file(file, volatile))
    }

    fn from_file(mut file: umya_spreadsheet::Workbook, volatile: bool) -> Book {
        let date1904 = file.date1904();
        // A workbook without a VBA project has no code names in its file (umya-spreadsheet writes
        // them with macros only): they are what Excel gives the sheets, Sheet1, Sheet2, ...
        if file
            .sheet_collection()
            .iter()
            .all(|ws| ws.code_name().is_none_or(str::is_empty))
        {
            for (i, ws) in file.sheet_collection_mut().iter_mut().enumerate() {
                ws.set_code_name(format!("Sheet{}", i + 1));
            }
        }
        let date_system = if date1904 {
            DateSystem::D1904
        } else {
            DateSystem::D1900
        };
        let sheets = (0..file.sheet_count())
            .map(|_| beside::Beside::new())
            .collect();
        let mut calc = Calc::new();
        calc.seed(seed());
        // LENB and the like count a full-width character as two bytes, as Japanese Excel does.
        calc.dbcs = true;
        // Text read as dates (2032年9月28日, R14/9/28) and the total lines of GROUPBY and PIVOTBY
        // (合計, 総計) are Japanese Excel's too.
        gridcraft_core::locale::set_japanese(true);
        let udfs = udf::of_program();
        if let Some(u) = &udfs {
            calc.user_functions = gridcraft_calc::UserFunctionsSlot(Some(u.clone()));
        }
        // The names all go into the workbook's list, each with its sheet: they keep their
        // sheets when the sheets are put in another order.
        beside::settle_names(&mut file);
        // The formulas the engine reads are parsed and kept with their cells in the file, and
        // what the arrays filled is taken out of the cells (`spreadsheet_calc::load`).
        let mut shapes = gm::Shapes::default();
        let fresh = spreadsheet_calc::load(&mut file, &mut shapes, &SUPPORTS, FUNCTIONS);
        let links = ext_links::Links::of(&file);
        let mut book = Book {
            file,
            shapes,
            sheets,
            date_system,
            calc,
            pending: Vec::new(),
            rebuild: false,
            rebuild_quiet: false,
            refs_kept: None,
            cells_kept: None,
            touched: None,
            marked: Vec::new(),
            marked_looks: 0,
            marked_styled: Vec::new(),
            all_changed: false,
            shifted: Vec::new(),
            last_order: None,
            names: Names::default(),
            formats: Formats::default(),
            graph_built: false,
            loops_found: false,
            advanced: HashMap::new(),
            links,
            drawn_rev: 0,
            objects_revs: HashMap::new(),
            udfs,
            in_method: false,
            side_now: None,
            drawn_now: None,
            retried: HashMap::new(),
            entries: Vec::new(),
        };
        book.calc.rebuild(&grid::grid!(book));
        book.udf_scan();
        // The formulas without a saved value, and those that change on their own (NOW, RAND;
        // with their saved values when `volatile` is false and every formula has one).
        // (Whatever the mode the file was saved with.)
        if volatile || !fresh.is_empty() {
            book.calc.calculate_changed(&mut grid::grid!(book), &fresh);
        }
        book
    }

    /// Brings the values of the formulas up to date with what was written, unless calculation
    /// is manual.
    fn flush(&mut self) {
        #[cfg(debug_assertions)]
        self.check_beside();
        if !self.manual() {
            self.recalculate();
        }
    }

    /// `Application.Calculation`: manual stops formulas from being calculated as cells change
    /// (a formula is still worked out when it is written into a cell), until `calculate`.
    /// The mode is the workbook's (`calcPr` of its file, which the engine reads): it is saved
    /// with the workbook, as Excel saves the mode of the application.
    pub fn set_manual(&mut self, manual: bool) {
        if manual == self.manual() {
            return;
        }
        if manual {
            // What was written while calculation was automatic is calculated.
            self.recalculate();
        }
        self.file
            .calculation_properties_mut()
            .set_calc_mode(if manual {
                umya_spreadsheet::CalculateModeValues::Manual
            } else {
                umya_spreadsheet::CalculateModeValues::Auto
            });
    }

    /// 数式 > 計算方法の設定: "auto", "autoNoTable" (データ テーブル以外自動) or "manual", as
    /// the workbook's file keeps it. The engine calculates the data tables as any formula:
    /// "autoNoTable" is automatic calculation, kept as the file has it.
    pub fn calc_mode(&self) -> &'static str {
        match self.file.calculation_properties().calc_mode() {
            umya_spreadsheet::CalculateModeValues::Manual => "manual",
            umya_spreadsheet::CalculateModeValues::AutoNoTable => "autoNoTable",
            umya_spreadsheet::CalculateModeValues::Auto => "auto",
        }
    }

    /// Sets [`Book::calc_mode`] (an error for another name).
    pub fn set_calc_mode(&mut self, mode: &str) -> Result<()> {
        let manual = match mode {
            "auto" | "autoNoTable" => false,
            "manual" => true,
            _ => {
                return Err(ras_i18n::trf!(
                    "計算方法 `{mode}` は指定できません（auto・autoNoTable・manual）",
                    "The calculation mode `{mode}` is not allowed (auto, autoNoTable, manual)"
                ));
            }
        };
        self.set_manual(manual);
        if mode == "autoNoTable" {
            self.file
                .calculation_properties_mut()
                .set_calc_mode(umya_spreadsheet::CalculateModeValues::AutoNoTable);
        } else if !manual {
            self.file
                .calculation_properties_mut()
                .set_calc_mode(umya_spreadsheet::CalculateModeValues::Auto);
        }
        Ok(())
    }

    /// The settings of the calculation as the file has them (`calcPr`), to put back with
    /// [`Book::put_calculation`].
    pub fn calculation(&self) -> umya_spreadsheet::CalculationProperties {
        self.file.calculation_properties().clone()
    }

    /// Puts back the settings of the calculation ([`Book::calculation`]), as
    /// [`Book::set_manual`] and [`Book::set_iteration`] change them: every formula calculated
    /// again when the iteration is another. The settings they replace.
    pub fn put_calculation(
        &mut self,
        p: umya_spreadsheet::CalculationProperties,
    ) -> umya_spreadsheet::CalculationProperties {
        let was = self.calculation();
        let iteration = self.iteration();
        // (What was written while calculation was automatic is calculated.)
        if !self.manual() {
            self.recalculate();
        }
        self.file.set_calculation_properties(p);
        if self.iteration() != iteration {
            self.rebuild_all();
        }
        was
    }

    /// ブックの保存前に再計算を行う (`calcOnSave`; Excel asks it of manual calculation).
    pub fn calc_on_save(&self) -> bool {
        self.file.calculation_properties().calc_on_save()
    }

    pub fn set_calc_on_save(&mut self, on: bool) {
        if on != self.calc_on_save() {
            self.file.calculation_properties_mut().set_calc_on_save(on);
        }
    }

    /// Whether the workbook is calculated when asked only: what its file says (as it was saved,
    /// until [`Book::set_manual`]).
    pub fn manual(&self) -> bool {
        *self.file.calculation_properties().calc_mode()
            == umya_spreadsheet::CalculateModeValues::Manual
    }

    /// `Application.Iteration`, `MaxIterations` and `MaxChange`: whether circular references
    /// are calculated over and over (at most `count` times, until no value changes by more
    /// than `delta`) instead of being reported ([`Book::circular_references`]). Like the
    /// calculation mode, the settings are the workbook's (`calcPr`), saved with it. Changing
    /// them calculates every formula again (when calculation is automatic, as the next value is
    /// read or [`Book::calculated_sheets`] asks).
    pub fn set_iteration(&mut self, on: bool, count: u32, delta: f64) {
        let was = self.iteration();
        if (on, count, delta) == was {
            return;
        }
        // (Only what changed is written into the file's `calcPr`.)
        let p = self.file.calculation_properties_mut();
        if on != was.0 {
            p.set_iterate(on);
        }
        if count != was.1 {
            p.set_iterate_count(count);
        }
        if delta != was.2 {
            p.set_iterate_delta(delta);
        }
        self.rebuild_all();
    }

    /// The iterative calculation of the workbook ([`Book::set_iteration`]): whether it is on,
    /// the most times and the most change, as its file says (until it is set).
    pub fn iteration(&self) -> (bool, u32, f64) {
        let p = self.file.calculation_properties();
        (p.iterate(), p.iterate_count(), p.iterate_delta())
    }

    /// The formulas that wait to be calculated again (`Application.Calculate`, and every read
    /// while calculation is automatic).
    pub fn recalculate(&mut self) {
        self.udf_volatile(false);
        if self.rebuild {
            self.rebuild = false;
            self.graph_built = false;
            self.pending.clear();
            let quiet = std::mem::take(&mut self.rebuild_quiet) && self.calc.changes.is_some();
            if quiet {
                // (What spills is laid out again: where it was is listed, as where it is.)
                for si in 0..self.sheets.len() {
                    self.log_spills(si);
                }
            } else {
                self.all_changed = true;
            }
            self.calc.recalc_all(&mut grid::grid!(self));
        } else if !self.pending.is_empty() {
            // (Whatever the mode: in manual calculation this is what was asked for.)
            let keys = std::mem::take(&mut self.pending);
            self.calc.calculate_changed(&mut grid::grid!(self), &keys);
        }
    }

    /// Calculates what waits to be calculated, and tells which sheets had formulas calculated
    /// (for the `Calculate` events): those with a formula that was written, or that depends on
    /// a cell that was.
    pub fn calculated_sheets(&mut self) -> Vec<usize> {
        if self.manual() {
            return Vec::new();
        }
        self.udf_volatile(false);
        let mut sheets: HashSet<usize> = HashSet::new();
        if self.rebuild {
            for i in 0..self.sheets.len() {
                if self.any_formula(i) {
                    sheets.insert(i);
                }
            }
        } else if !self.pending.is_empty() {
            let mut seen: HashSet<gridcraft_calc::Key> = HashSet::new();
            let mut queue: Vec<gridcraft_calc::Key> = self.pending.clone();
            for k in &self.pending {
                if self.has_formula(k.0, k.1) {
                    sheets.insert(k.0);
                }
            }
            let mut out = Vec::new();
            while let Some(k) = queue.pop() {
                out.clear();
                self.calc.graph.dependents(k.0, k.1, &mut out);
                for d in out.drain(..) {
                    if seen.insert(d) {
                        sheets.insert(d.0);
                        queue.push(d);
                    }
                }
            }
        }
        self.recalculate();
        let mut sheets: Vec<usize> = sheets.into_iter().collect();
        sheets.sort_unstable();
        sheets
    }

    /// `Application.CalculateFull`: every formula again.
    pub fn calculate(&mut self) {
        self.udf_forget();
        self.pending.clear();
        self.rebuild = false;
        self.graph_built = false;
        self.rebuild_quiet = false;
        self.all_changed = true;
        self.calc.recalc_all(&mut grid::grid!(self));
    }

    /// The formulas whose references are worked out as they are calculated (INDIRECT, OFFSET)
    /// and not known yet, those of a workbook read with the values its file has
    /// ([`Book::open_saved`]): at most `most` of them evaluated to learn what they read, their
    /// values left as the file has them; the number still to learn. Until they are learnt, every
    /// calculation evaluates them all (the first edit of a large workbook took that long):
    /// RAS on web learns them while the page is idle after it opens a workbook. None while
    /// something waits to be calculated (the calculation learns them).
    pub fn learn_pending(&mut self, most: usize) -> usize {
        if self.rebuild || !self.pending.is_empty() {
            return 0;
        }
        self.calc.learn_pending(&grid::view!(self), most)
    }

    /// The circular references of the workbook, as Excel tells of them (the status bar,
    /// `Worksheet.CircularReference`): a cell on each loop of formulas that read one another,
    /// in the order of the sheets and then of the cells (by rows). What the last calculation
    /// found: while calculation is automatic, what waits is calculated first; while it is
    /// manual, a formula written since is not looked at until `calculate`. None with iterative
    /// calculation on (the loops are then calculated, not reported).
    pub fn circular_references(&mut self) -> Vec<(usize, CellRef)> {
        self.flush();
        // Those of the file, as Excel tells of them when it opens it: from the formulas' graph,
        // once (then the calculations keep the list). (While a structure change waits in manual
        // calculation, the graph is not the workbook's yet.)
        if !self.loops_found && !self.rebuild {
            self.loops_found = true;
            self.calc.find_loops(&grid::view!(self), LOOP_REFERENCES);
        }
        let mut out: Vec<(usize, CellRef)> = self
            .calc
            .circular
            .iter()
            .copied()
            .filter(|(si, _)| *si < self.sheets.len())
            .collect();
        out.sort_by_key(|(si, c)| (*si, c.row, c.col));
        out.dedup();
        out
    }

    /// `Worksheet.CircularReference`: the first circular reference of sheet `si`
    /// ([`Book::circular_references`]), or None.
    pub fn circular_reference(&mut self, si: usize) -> Result<Option<CellRef>> {
        self.check_sheet(si)?;
        Ok(self
            .circular_references()
            .into_iter()
            .find(|(s, _)| *s == si)
            .map(|(_, c)| c))
    }

    /// Something other than cells changed: the graph is built again, and every cell may
    /// differ.
    pub(crate) fn rebuild_all(&mut self) {
        self.graph_built = false;
        self.rebuild = true;
        self.rebuild_quiet = false;
    }

    /// The graph is built again, and every formula calculated again, but only what the cells
    /// give changed (rows hidden, cells moved): the cells whose values change are listed, as
    /// after cells are written to (unless something else wants it built again too).
    pub(crate) fn rebuild_values(&mut self) {
        if !self.rebuild {
            self.rebuild_quiet = true;
        }
        self.graph_built = false;
        self.rebuild = true;
    }

    /// Lists the cells the sheet spills over as changed (their spills are laid out again).
    pub(crate) fn log_spills(&mut self, si: usize) {
        if let (Some(log), Some(ws)) =
            (&mut self.calc.changes, self.file.sheet_collection().get(si))
        {
            log.extend(ws.spills().areas().values().map(|r| (si, *r)));
        }
    }

    pub fn date_system(&self) -> DateSystem {
        self.date_system
    }

    // ---- sheets

    pub fn sheet_count(&self) -> usize {
        self.sheets.len()
    }

    fn check_sheet(&self, si: usize) -> Result<()> {
        if si < self.sheets.len() {
            Ok(())
        } else {
            Err(ras_i18n::tr!(
                "インデックスが有効範囲にありません",
                "Subscript out of range"
            )
            .into())
        }
    }

    pub fn sheet_name(&self, si: usize) -> Option<&str> {
        self.file.sheet(si).ok().map(|ws| ws.name())
    }

    /// The workbook as the model has it.
    pub(crate) fn workbook(&self) -> &umya_spreadsheet::Workbook {
        &self.file
    }

    /// The drawing of sheet `si` (what the formulas do not read).
    pub(crate) fn drawing_mut(
        &mut self,
        si: usize,
    ) -> Option<&mut umya_spreadsheet::structs::drawing::spreadsheet::WorksheetDrawing> {
        self.file
            .sheet_mut(si)
            .ok()
            .map(umya_spreadsheet::Worksheet::worksheet_drawing_mut)
    }

    pub fn sheet_index(&self, name: &str) -> Option<usize> {
        self.about().sheet_index(name)
    }

    /// Sets the code name of sheet `si` (the name of its module in VBA), as the VBE's `(Name)` does.
    pub fn set_code_name(&mut self, si: usize, name: &str) -> Result<()> {
        self.check_sheet(si)?;
        let taken = (0..self.sheet_count())
            .filter(|&i| i != si)
            .filter_map(|i| self.code_name(i))
            .any(|c| c.eq_ignore_ascii_case(name));
        if taken {
            return Err(ras_i18n::trf!(
                "コード名 {name} は既にほかのシートにあります",
                "Another sheet already has the code name {name}"
            ));
        }
        if let Ok(ws) = self.file.sheet_mut(si) {
            ws.set_code_name(name);
        }
        Ok(())
    }

    pub fn code_name(&self, si: usize) -> Option<String> {
        self.file
            .sheet(si)
            .ok()
            .and_then(|ws| ws.code_name().map(str::to_string))
            .filter(|s| !s.is_empty())
    }

    /// `Worksheet.Visible`: -1 visible, 0 hidden, 2 very hidden.
    pub fn visible(&self, si: usize) -> i32 {
        use umya_spreadsheet::SheetStateValues as S;
        let state = self
            .file
            .sheet(si)
            .map(|ws| ws.state().clone())
            .unwrap_or_default();
        match state {
            S::Hidden => 0,
            S::VeryHidden => 2,
            S::Visible => -1,
        }
    }

    pub fn set_visible(&mut self, si: usize, v: i32) -> Result<()> {
        self.check_sheet(si)?;
        use umya_spreadsheet::SheetStateValues as S;
        let state = match v {
            0 => S::Hidden,
            2 => S::VeryHidden,
            _ => S::Visible,
        };
        if !matches!(state, S::Visible)
            && (0..self.sheet_count())
                .filter(|i| *i != si && self.visible(*i) == -1)
                .count()
                == 0
        {
            return Err(ras_i18n::tr!(
                "ブックのすべてのシートを非表示にすることはできません",
                "A workbook must contain at least one visible worksheet"
            )
            .into());
        }
        let hidden = !matches!(state, S::Visible);
        if let Ok(ws) = self.file.sheet_mut(si) {
            ws.set_state(state);
        }
        if hidden {
            // The active sheet (and the first tab shown) when it was this one: the next visible
            // sheet, else the last before it.
            let others: Vec<usize> = (0..self.sheet_count())
                .filter(|i| *i != si && self.visible(*i) == -1)
                .collect();
            let next = others
                .iter()
                .copied()
                .find(|i| *i > si)
                .unwrap_or(others[others.len() - 1]) as u32;
            let view = self.file.workbook_view_mut();
            if view.active_tab() as usize == si {
                view.set_active_tab(next);
            }
            if view.first_sheet() as usize == si && si > 0 {
                view.set_first_sheet(next);
            }
        }
        Ok(())
    }

    pub fn rename_sheet(&mut self, si: usize, name: &str) -> Result<()> {
        self.check_sheet(si)?;
        let old = self.sheet_name(si).unwrap_or_default().to_string();
        if old == name {
            return Ok(());
        }
        self.check_sheet_name(name, Some(si)).map_err(|e| {
            ras_i18n::trf!(
                "シート名 \"{name}\" は使えません（{e}）",
                "The sheet name \"{name}\" cannot be used ({e})"
            )
        })?;
        self.file.set_sheet_name(si, name).map_err(|e| {
            ras_i18n::trf!(
                "シート名 \"{name}\" は使えません（{e}）",
                "The sheet name \"{name}\" cannot be used ({e})"
            )
        })?;
        // (The file rewrote its formulas and its names.)
        self.formulas_rewritten();
        // (Its file has its objects under its old name.)
        self.objects_moved(si);
        Ok(())
    }

    /// Adds a sheet before position `at` (`sheet_count()` to add it last). Returns its index.
    pub fn add_sheet(&mut self, at: usize, name: Option<&str>) -> Result<usize> {
        let at = at.min(self.sheet_count());
        let name = match name {
            Some(n) => {
                self.check_sheet_name(n, None).map_err(|e| {
                    ras_i18n::trf!(
                        "シート名 \"{n}\" は使えません（{e}）",
                        "The sheet name \"{n}\" cannot be used ({e})"
                    )
                })?;
                n.to_string()
            }
            None => {
                // The first name that is free, as Excel names a sheet added to a workbook it opened.
                let mut i = 1;
                loop {
                    let n = format!("Sheet{i}");
                    if self.sheet_index(&n).is_none() {
                        break n;
                    }
                    i += 1;
                }
            }
        };
        let code = {
            let used: HashSet<String> = (0..self.sheet_count())
                .filter_map(|i| self.code_name(i))
                .map(|s| s.to_lowercase())
                .collect();
            let mut i = 1;
            loop {
                let n = format!("Sheet{i}");
                if !used.contains(&n.to_lowercase()) {
                    break n;
                }
                i += 1;
            }
        };
        // Its rows are as high as those of the workbook's other sheets (the Normal style's font),
        // as Excel makes a new sheet (umya-spreadsheet's has 13.5).
        let row_height = self
            .file
            .sheet_collection()
            .iter()
            .map(|ws| ws.sheet_format_properties().default_row_height())
            .find(|h| *h > 0.0)
            .unwrap_or(self.metrics().row_height);
        let ws = self.file.new_sheet(name.clone()).map_err(|e| {
            ras_i18n::trf!(
                "シートを追加できません（{e}）",
                "Cannot add the sheet ({e})"
            )
        })?;
        ws.set_code_name(code);
        ws.sheet_format_properties_mut()
            .set_default_row_height(row_height);
        let last = self.file.sheet_collection().len() - 1;
        self.file.sheet_collection_mut()[at..=last].rotate_right(1);
        self.sheets.insert(at, beside::Beside::new());
        // The names of the sheets after it stay those sheets'.
        self.renumber_sheet_names(|i| if i >= at && i < last { i + 1 } else { i });
        self.names = Names::default();
        self.rebuild_all();
        Ok(at)
    }

    /// The names that belong to a sheet (those of the model, and Excel's own in the file:
    /// `_xlnm.Print_Area`, `_xlnm.Print_Titles`…) follow their sheets when the sheets are put
    /// in another order: `to` gives the place of the sheet that was at a place.
    fn renumber_sheet_names(&mut self, to: impl Fn(usize) -> usize) {
        let mut names = self.defined();
        for n in &mut names {
            if let Some(s) = n.scope.as_mut() {
                *s = to(*s);
            }
        }
        let builtin = |d: &umya_spreadsheet::DefinedName| {
            d.has_local_sheet_id() && d.name().to_ascii_lowercase().starts_with("_xlnm.")
        };
        for d in self.file.defined_names_mut().iter_mut() {
            if builtin(d) {
                d.set_local_sheet_id(to(d.local_sheet_id() as usize) as u32);
            }
        }
        self.set_defined(names);
    }

    /// Whether a sheet can be given the name, as Excel checks it: 1 to 31 characters, none of
    /// `: \ / ? * [ ]`, no apostrophe first or last, and no other sheet's (`except`: the sheet
    /// that is named).
    fn check_sheet_name(
        &self,
        name: &str,
        except: Option<usize>,
    ) -> std::result::Result<(), String> {
        let n = name.chars().count();
        if n == 0 {
            return Err("A sheet name can't be blank.".into());
        }
        if n > 31 {
            return Err("A sheet name can't be longer than 31 characters.".into());
        }
        if name
            .chars()
            .any(|c| matches!(c, ':' | '\\' | '/' | '?' | '*' | '[' | ']'))
        {
            return Err(
                "A sheet name can't contain any of these characters: : \\ / ? * [ ]".into(),
            );
        }
        if name.starts_with('\'') || name.ends_with('\'') {
            return Err("A sheet name can't begin or end with an apostrophe.".into());
        }
        if name.eq_ignore_ascii_case("History") {
            return Err("\"History\" is a reserved name.".into());
        }
        if let Some(i) = self.sheet_index(name)
            && Some(i) != except
        {
            return Err("That name is already taken. Try a different one.".into());
        }
        Ok(())
    }

    pub fn delete_sheet(&mut self, si: usize) -> Result<()> {
        self.check_sheet(si)?;
        if self.sheet_count() == 1 {
            return Err(ras_i18n::tr!(
                "ブックには少なくとも 1 枚のシートが必要です",
                "A workbook must contain at least one sheet"
            )
            .into());
        }
        // (The file rewrites its formulas and its names: what referred to the sheet is `#REF!`,
        // and the names of the sheet go with it.)
        self.file.remove_sheet(si).map_err(|e| {
            ras_i18n::trf!(
                "シートを削除できません（{e}）",
                "Cannot delete the sheet ({e})"
            )
        })?;
        self.sheets.remove(si);
        self.formulas_rewritten();
        Ok(())
    }

    /// `Worksheet.Copy`: a copy of sheet `si` before position `at`, named as Excel names it
    /// (`Sheet1 (2)`). Returns its index.
    pub fn copy_sheet(&mut self, si: usize, at: usize) -> Result<usize> {
        self.check_sheet(si)?;
        let at = at.min(self.sheet_count());
        let old = self.sheet_name(si).unwrap_or_default().to_string();
        let name = self.copy_name(&old, false);
        self.flush();
        self.store();
        let code = {
            let used: HashSet<String> = (0..self.sheet_count())
                .filter_map(|i| self.code_name(i))
                .map(|s| s.to_lowercase())
                .collect();
            (1..)
                .map(|i| format!("Sheet{i}"))
                .find(|n| !used.contains(&n.to_lowercase()))
                .unwrap_or_default()
        };
        let mut names = self.defined();
        let ws = self.file.copy_sheet(si, &name, at).map_err(|e| {
            ras_i18n::trf!(
                "シートをコピーできません（{e}）",
                "Cannot copy the sheet ({e})"
            )
        })?;
        ws.set_code_name(code);
        self.sheets.insert(at, beside::Beside::new());
        // The names of the sheet copied belong to the copy too; the others keep their sheets.
        let source = if at <= si { si + 1 } else { si };
        let mut added = Vec::new();
        for n in &mut names {
            if let Some(s) = n.scope.as_mut()
                && *s >= at
            {
                *s += 1;
            }
            if n.scope == Some(source) {
                added.push(gm::DefinedName {
                    scope: Some(at),
                    ..n.clone()
                });
            }
        }
        names.extend(added);
        self.set_defined(names);
        // Its print area and its title rows and columns too (Excel's own names of the sheet).
        let area = self.print_area(source);
        if !area.is_empty() {
            self.set_print_area(at, &area)?;
        }
        let (rows, cols) = self.print_titles(source);
        if rows.is_some() || cols.is_some() {
            self.set_print_titles(at, rows, cols);
        }
        self.names = Names::default();
        self.rebuild_all();
        // (No file has the objects of the copy.)
        self.objects_moved(at);
        Ok(at)
    }

    /// Moves a sheet so that it ends up at position `to`.
    pub fn move_sheet(&mut self, from: usize, to: usize) -> Result<()> {
        self.check_sheet(from)?;
        let to = to.min(self.sheet_count() - 1);
        if from == to {
            return Ok(());
        }
        let sheets = self.file.sheet_collection_mut();
        if from < to {
            sheets[from..=to].rotate_left(1);
            self.sheets[from..=to].rotate_left(1);
        } else {
            sheets[to..=from].rotate_right(1);
            self.sheets[to..=from].rotate_right(1);
        }
        let new_of = |i: usize| {
            if i == from {
                to
            } else if from < to && i > from && i <= to {
                i - 1
            } else if to < from && i >= to && i < from {
                i + 1
            } else {
                i
            }
        };
        self.renumber_sheet_names(new_of);
        // The active sheet and the first tab shown move with their sheets.
        let view = self.file.workbook_view_mut();
        let (active, first) = (view.active_tab() as usize, view.first_sheet() as usize);
        view.set_active_tab(new_of(active) as u32);
        view.set_first_sheet(new_of(first) as u32);
        self.names = Names::default();
        self.rebuild_all();
        Ok(())
    }

    /// The file rewrote its formulas and its names (a sheet was renamed or deleted, rows or
    /// columns were inserted or removed): what is read from them is read again.
    pub(super) fn formulas_rewritten(&mut self) {
        self.share_again();
        self.names = Names::default();
        self.rebuild_all();
    }

    /// Rewrites every formula and name, `f` given the sheet the formula is on (a name: the
    /// sheet it belongs to).
    fn rewrite_formulas_in(&mut self, f: impl Fn(Option<usize>, Expr) -> Expr) {
        for si in 0..self.sheets.len() {
            let changes: Vec<(CellRef, gm::Formula)> = self
                .formulas(si)
                .into_iter()
                .filter_map(|(at, old)| {
                    let e = old.expr()?;
                    let mut new = gm::Formula::from_expr(f(Some(si), e));
                    new.array = old.array;
                    new.dynamic = old.dynamic;
                    (new.text != old.text).then_some((at, new))
                })
                .collect();
            for (at, formula) in changes {
                // (As it was, for who keeps them: [`Book::keep_refs`].)
                if self.refs_kept.is_some()
                    && let Some(old) = self.formula_at(si, at)
                    && let Some(kept) = &mut self.refs_kept
                {
                    kept.cells.push((si, at, Some(old)));
                }
                self.set_parsed(si, at, Arc::new(formula));
            }
        }
        let mut names = self.defined();
        for n in &mut names {
            if let Ok(e) = gridcraft_formula::parse(&n.formula) {
                n.formula = gridcraft_formula::print(&f(n.scope, e));
            }
        }
        if names != self.defined() {
            self.set_defined(names);
        }
        self.names = Names::default();
        self.rebuild_all();
    }

    // ---- names

    /// The formulas (and names) that use the name `old` of the sheet `scope` (None: of the
    /// workbook) made to use `new`, as Excel does when a name is renamed: `old` where it means
    /// that name (on a sheet without a name of its own of that name, or on the sheet `scope`)
    /// and `Sheet!old` naming the sheet of the name.
    pub fn rename_name_uses(&mut self, old: &str, new: &str, scope: Option<usize>) {
        let same = |a: &str, b: &str| gridcraft_formula::same_name(a, b);
        let own: HashSet<usize> = self
            .defined()
            .iter()
            .filter(|n| n.scope.is_some() && same(&n.name, old))
            .filter_map(|n| n.scope)
            .collect();
        let host = scope.and_then(|s| self.sheet_name(s)).map(str::to_string);
        // (Renamed where it is: it keeps its comment and the rest.)
        let sheets = self.file.sheet_count();
        for d in self.file.defined_names_mut() {
            let at = d
                .has_local_sheet_id()
                .then(|| d.local_sheet_id() as usize)
                .filter(|s| *s < sheets);
            if at == scope && same(d.name(), old) {
                d.set_name(new);
            }
        }
        self.rewrite_formulas_in(|at, e| {
            let bare = match scope {
                Some(s) => at == Some(s),
                None => at.is_none_or(|a| !own.contains(&a)),
            };
            e.map(&mut |x| match x {
                Expr::Name(n) if bare && same(&n, old) => Expr::Name(new.to_string()),
                Expr::Name(n) => match (n.rsplit_once('!'), &host) {
                    (Some((sheet, name)), Some(h))
                        if sheet.trim_matches('\'').eq_ignore_ascii_case(h) && same(name, old) =>
                    {
                        Expr::Name(format!("{sheet}!{new}"))
                    }
                    _ => Expr::Name(n),
                },
                other => other,
            })
        });
    }

    /// The workbook's names: (name, sheet of a sheet's own name, formula without `=`).
    pub fn names(&self) -> Vec<(String, Option<usize>, String)> {
        self.defined()
            .iter()
            .map(|n| (n.name.clone(), n.scope, n.formula.clone()))
            .collect()
    }

    /// The names as the grid lists them ("名前の管理", the name box; Excel's own, `_xlnm.` and
    /// the like, and the hidden ones left out): `{ name, sheet (of a sheet's own), ref (without
    /// `=`), comment }`, in the workbook's order.
    pub fn names_listed(&self) -> Vec<serde_json::Value> {
        let sheets = self.file.sheet_count();
        self.file
            .defined_names()
            .iter()
            .filter(|d| {
                let n = d.name();
                !n.starts_with("_xlnm.") && !n.starts_with("_Filter") && !d.hidden()
            })
            .map(|d| {
                let refers = gridcraft_xlsx_formulas::fmla::from_file(d.text());
                let mut j =
                    serde_json::json!({ "name": d.name(), "ref": refers.trim_start_matches('=') });
                if d.has_local_sheet_id()
                    && (d.local_sheet_id() as usize) < sheets
                    && let Some(s) = self.sheet_name(d.local_sheet_id() as usize)
                {
                    j["sheet"] = serde_json::json!(s);
                }
                if let Some(c) = d.comment().filter(|c| !c.is_empty()) {
                    j["comment"] = serde_json::json!(ras_ovba::xml::decode_xstring(c));
                }
                j
            })
            .collect()
    }

    /// `PageSetup.PrintArea` of sheet `si`: the absolute addresses of the print area without the
    /// sheet (`$A$1:$F$20`, areas joined by `,`), "" when none is set.
    pub fn print_area(&self, si: usize) -> String {
        let is_area = |d: &umya_spreadsheet::DefinedName| {
            d.name().eq_ignore_ascii_case(PRINT_AREA)
                && d.has_local_sheet_id()
                && d.local_sheet_id() as usize == si
        };
        let found = self.file.defined_names().iter().find(|d| is_area(d));
        let Some(d) = found else {
            return String::new();
        };
        d.text()
            .split(',')
            .filter_map(|a| {
                let a = a.trim();
                let a = a.rsplit_once('!').map_or(a, |(_, r)| r);
                RangeRef::parse(&a.replace('$', "")).map(|r| absolute_a1(&r))
            })
            .collect::<Vec<_>>()
            .join(",")
    }

    /// Sets `PageSetup.PrintArea` of sheet `si` (`""` takes it away). Addresses are made absolute.
    pub fn set_print_area(&mut self, si: usize, address: &str) -> Result<()> {
        self.check_sheet(si)?;
        let mut areas = Vec::new();
        for a in address.split(',').map(str::trim).filter(|a| !a.is_empty()) {
            let a = a.rsplit_once('!').map_or(a, |(_, r)| r);
            let Some(r) = RangeRef::parse(&a.replace('$', "")) else {
                return Err(ras_i18n::trf!(
                    "印刷範囲 \"{address}\" は正しいアドレスではありません",
                    "The print area \"{address}\" is not a valid address"
                ));
            };
            areas.push(r);
        }
        // (Quoted only when it has to be, as Excel writes it.)
        let sheet = gridcraft_core::quote_sheet(self.sheet_name(si).unwrap_or_default());
        let local = |d: &umya_spreadsheet::DefinedName| {
            d.name().eq_ignore_ascii_case(PRINT_AREA)
                && d.has_local_sheet_id()
                && d.local_sheet_id() as usize == si
        };
        self.file.defined_names_mut().retain(|d| !local(d));
        if areas.is_empty() {
            return Ok(());
        }
        let mut d = umya_spreadsheet::DefinedName::default();
        d.set_name(PRINT_AREA);
        d.set_text(
            areas
                .iter()
                .map(|r| format!("{sheet}!{}", absolute_a1(r)))
                .collect::<Vec<_>>()
                .join(","),
        );
        d.set_local_sheet_id(si as u32);
        self.file.defined_names_mut().push(d);
        Ok(())
    }

    pub fn add_name(&mut self, name: &str, scope: Option<usize>, formula: &str) -> Result<()> {
        let body = formula.trim();
        let body = body.strip_prefix('=').unwrap_or(body).to_string();
        if name.is_empty() || name.contains([' ', '!', '"']) || CellRef::parse(name).is_some() {
            return Err(ras_i18n::trf!(
                "名前 \"{name}\" は使えません",
                "The name \"{name}\" cannot be used"
            ));
        }
        let mut names = self.defined();
        names.retain(|n| !(n.scope == scope && gridcraft_formula::same_name(&n.name, name)));
        names.push(gm::DefinedName {
            name: name.to_string(),
            scope,
            formula: body,
            comment: String::new(),
            hidden: false,
        });
        self.set_defined(names);
        self.names = Names::default();
        self.rebuild_all();
        Ok(())
    }

    pub fn delete_name(&mut self, name: &str, scope: Option<usize>) {
        let mut names = self.defined();
        names.retain(|n| !(n.scope == scope && gridcraft_formula::same_name(&n.name, name)));
        self.set_defined(names);
        self.names = Names::default();
        self.rebuild_all();
    }

    /// Where the name `name` of the sheet `scope` (None: of the workbook) is among the names of
    /// the file, Excel's own included (case ignored).
    pub(crate) fn name_index(&self, name: &str, scope: Option<usize>) -> Option<usize> {
        let name = name.to_lowercase();
        self.file.defined_names().iter().position(|d| {
            d.has_local_sheet_id().then(|| d.local_sheet_id() as usize) == scope
                && d.name().to_lowercase() == name
        })
    }

    /// The sheet of the `i`-th name of the file (None: of the workbook).
    pub(crate) fn name_scope(&self, i: usize) -> Option<usize> {
        let d = self.file.defined_names().get(i)?;
        d.has_local_sheet_id().then(|| d.local_sheet_id() as usize)
    }

    /// The `i`-th name of the file (`at`; None: a new one, of the sheet `scope`) made `name`,
    /// referring to `text` (as the file writes it, without `=`), with the comment `comment`
    /// ("" for none): what it has besides (hidden, a function...) stays.
    pub(crate) fn put_name(
        &mut self,
        at: Option<usize>,
        name: &str,
        scope: Option<usize>,
        text: &str,
        comment: &str,
    ) {
        let names = self.file.defined_names_mut();
        let d = match at.filter(|i| *i < names.len()) {
            Some(i) => &mut names[i],
            None => {
                let mut d = umya_spreadsheet::DefinedName::default();
                if let Some(s) = scope {
                    d.set_local_sheet_id(s as u32);
                }
                names.push(d);
                names.last_mut().expect("pushed")
            }
        };
        d.set_name(name);
        d.set_text(text);
        d.set_comment((!comment.is_empty()).then_some(comment));
        self.names = Names::default();
        // (Every formula is calculated again; the cells whose values change are listed.)
        self.rebuild_values();
    }

    /// The `i`-th name of the file taken out.
    pub(crate) fn remove_name_at(&mut self, i: usize) {
        let names = self.file.defined_names_mut();
        if i < names.len() {
            names.remove(i);
        }
        self.names = Names::default();
        self.rebuild_values();
    }

    /// The names of the file (Excel's own too), lowercase.
    pub(crate) fn all_defined_names(&self) -> HashSet<String> {
        self.file
            .defined_names()
            .iter()
            .map(|d| d.name().to_lowercase())
            .collect()
    }

    /// Makes the sheet's own name `name` (`_xlnm._FilterDatabase`, `_xlnm.Criteria`,
    /// `_xlnm.Extract`) refer to the areas `to` of a sheet, or takes it away (None). `hidden`: a
    /// new one is hidden (as Excel hides `_FilterDatabase`).
    pub(crate) fn put_own_name(
        &mut self,
        si: usize,
        name: &str,
        to: Option<(usize, Vec<RangeRef>)>,
        hidden: bool,
    ) {
        let text = to.map(|(on, areas)| {
            let sheet = gridcraft_core::quote_sheet(self.sheet_name(on).unwrap_or_default());
            areas
                .iter()
                .map(|r| {
                    let a = |c: CellRef| {
                        format!("${}${}", gridcraft_core::col_to_letters(c.col), c.row + 1)
                    };
                    if r.is_single() {
                        format!("{sheet}!{}", a(r.start))
                    } else {
                        format!("{sheet}!{}:{}", a(r.start), a(r.end))
                    }
                })
                .collect::<Vec<_>>()
                .join(",")
        });
        let at = self.name_index(name, Some(si));
        let names = self.file.defined_names_mut();
        match (at, text) {
            (None, None) => return,
            (Some(i), None) => {
                names.remove(i);
            }
            (Some(i), Some(text)) => {
                if names[i].text() == text {
                    return;
                }
                names[i].set_text(text);
            }
            (None, Some(text)) => {
                let mut d = umya_spreadsheet::DefinedName::default();
                d.set_name(name);
                d.set_local_sheet_id(si as u32);
                if hidden {
                    d.set_hidden(true);
                }
                d.set_text(text);
                names.push(d);
            }
        }
        self.names = Names::default();
        self.rebuild_values();
    }

    /// The cell style ハイパーリンク, added to the workbook's styles when it has none: its
    /// number among the styles' formats.
    pub(crate) fn hyperlink_style(&mut self) -> u32 {
        self.file.hyperlink_style()
    }

    /// What the sheet's own name `name` refers to, as the file writes it.
    pub(crate) fn own_name(&self, si: usize, name: &str) -> Option<&str> {
        self.name_index(name, Some(si))
            .map(|i| self.file.defined_names()[i].text())
    }

    /// The list an advanced filter filters in place on sheet `si` (the sheet in filter mode,
    /// its `_FilterDatabase` without an AutoFilter), for "クリア".
    pub(crate) fn advanced_list(&self, si: usize) -> Option<RangeRef> {
        let ws = self.file.sheet(si).ok()?;
        if !ws.filter_mode() || ws.auto_filter().is_some() {
            return None;
        }
        let text = self.own_name(si, FILTER_DATABASE)?;
        let area = text.rsplit_once('!').map_or(text, |(_, r)| r);
        RangeRef::parse(&area.replace('$', ""))
    }

    /// Puts sheet `si` in filter mode (`sheetPr filterMode`) or takes it out.
    pub(crate) fn set_filter_mode(&mut self, si: usize, on: bool) {
        if let Ok(ws) = self.file.sheet_mut(si) {
            ws.set_filter_mode(on);
        }
    }

    /// The table of sheet `si` named `name` (case ignored) changed by `edit`; the formulas are
    /// worked out again (they may use its range). None when there is no such table.
    pub(crate) fn edit_table<T>(
        &mut self,
        si: usize,
        name: &str,
        edit: impl FnOnce(&mut umya_spreadsheet::Table) -> T,
    ) -> Result<Option<T>> {
        self.check_sheet(si)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let Some(t) = ws.tables_mut().iter_mut().find(|t| {
            let shown = if t.display_name().is_empty() {
                t.name()
            } else {
                t.display_name()
            };
            shown.eq_ignore_ascii_case(name)
        }) else {
            return Ok(None);
        };
        let out = edit(t);
        self.names = Names::default();
        self.rebuild_values();
        Ok(Some(out))
    }

    /// Puts the table `table` on sheet `si` (its cells as they are): the formulas are worked out
    /// again (they may name it).
    pub(crate) fn add_table(&mut self, si: usize, table: umya_spreadsheet::Table) -> Result<()> {
        self.check_sheet(si)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        ws.add_table(table);
        self.names = Names::default();
        self.rebuild_values();
        Ok(())
    }

    /// The names of the tables of the workbook (`name` and `displayName`, lowercase).
    pub(crate) fn all_table_names(&self) -> HashSet<String> {
        self.file
            .sheet_collection()
            .iter()
            .flat_map(|ws| ws.tables())
            .flat_map(|t| [t.name().to_lowercase(), t.display_name().to_lowercase()])
            .filter(|n| !n.is_empty())
            .collect()
    }

    /// The range a reference or a name refers to, as `Range("...")` reads it on sheet `si`:
    /// `A1`, `$A$1:B2`, `A:A`, `1:3`, `Sheet2!A1`, `'Sheet 2'!A1`, a defined name.
    pub fn resolve(&mut self, si: usize, text: &str) -> Option<(usize, RangeRef)> {
        let text = text.trim();
        let e = gridcraft_formula::parse(text.strip_prefix('=').unwrap_or(text)).ok()?;
        self.resolve_expr(si, &e, 0)
    }

    fn resolve_expr(&mut self, si: usize, e: &Expr, depth: usize) -> Option<(usize, RangeRef)> {
        if depth > 8 {
            return None;
        }
        match e {
            Expr::Ref(r) => {
                let sheet = match &r.sheet {
                    SheetSel::Current => si,
                    SheetSel::Named(n) => self.sheet_index(n)?,
                    SheetSel::Span(..) => return None,
                };
                Some((sheet, r.range()))
            }
            Expr::Paren(inner) => self.resolve_expr(si, inner, depth + 1),
            Expr::Name(n) => {
                let (scope, bare) = match n.rsplit_once('!') {
                    Some((s, bare)) => (self.sheet_index(&gridcraft_core::unquote_sheet(s))?, bare),
                    None => (si, n.as_str()),
                };
                let formula = self.about().name(bare, scope)?.formula.clone();
                let inner = gridcraft_formula::parse(&formula).ok()?;
                self.resolve_expr(scope, &inner, depth + 1)
            }
            _ => None,
        }
    }

    // ---- cells

    /// The number format of a cell (`General`, `0.00`, ...).
    pub fn number_format_code(&self, si: usize, at: CellRef) -> String {
        let Ok(ws) = self.file.sheet(si) else {
            return "General".into();
        };
        match ws.cell(coord(at)) {
            Some(c) => style_format_code(c.style()),
            None => style_format_code(&self.style_at(si, at)),
        }
    }

    /// The number format a Japanese Excel shows the cell by: a built-in format as Japanese Excel
    /// has it (`local_builtin`), the others as `local_format` spells them.
    fn shown_format_code(&self, si: usize, at: CellRef) -> std::borrow::Cow<'_, str> {
        match stored_style(&self.file, si, at) {
            Some(st) => shown_code(st).into(),
            None => style_shown_code(&self.style_at(si, at)).into(),
        }
    }

    fn format(&mut self, code: &str) -> &NumberFormat {
        format_in(&mut self.formats, code)
    }

    fn is_date_format(&mut self, si: usize, at: CellRef) -> bool {
        // (`number_format_code`, borrowed of the cell beside the formats worked out: asked of
        // each number read.)
        let owned;
        let code = match stored_style(&self.file, si, at) {
            Some(st) => format_code(st),
            None => {
                owned = style_format_code(&self.style_at(si, at));
                &owned
            }
        };
        code != "General" && format_in(&mut self.formats, code).is_date()
    }

    /// Whether `Range.Value` of a number in the cell is a `Date`: its format shows a year, a
    /// month, a day or an era. A time alone (`h:mm`, `[h]:mm`, `mm:ss`) and a weekday alone
    /// (`aaa`) leave it a `Double`, as Excel 2021 gives them. ([`Read::Value`] has a
    /// [`Val::Date`] for every number shown as a date or a time: what the grid and the edits
    /// go by.)
    pub(crate) fn is_date_value(&mut self, si: usize, at: CellRef) -> bool {
        let code = self.number_format_code(si, at);
        code != "General" && self.format(&code).is_date() && has_date_part(&code)
    }

    /// The numbers typed into cells of `r` that are shown as dates or times, as `Range.Formula`
    /// gives them in Excel: the number itself (`46024`, `0.4375`), where [`Read::Formula`] has
    /// what the formula bar shows (`2026/1/2`).
    pub(crate) fn date_constants(&mut self, si: usize, r: RangeRef) -> Vec<(CellRef, String)> {
        let mut found: Vec<(CellRef, f64)> = Vec::new();
        self.each_stored(si, r, |at, value, formula| {
            if let (Value::Number(n), None) = (value, formula) {
                found.push((at, *n));
            }
        });
        found
            .retain(|(at, _)| self.is_date_format(si, *at) && self.kept_formula(si, *at).is_none());
        found
            .into_iter()
            .map(|(at, n)| (at, Value::Number(n).display()))
            .collect()
    }

    /// The value of a cell (what it shows: its own value, or what a formula spilled into it).
    pub fn value(&mut self, si: usize, at: CellRef) -> Value {
        self.flush();
        self.shown_value(si, at)
    }

    /// Reads the cells of `r` (row by row).
    pub fn get(&mut self, si: usize, r: RangeRef, what: Read) -> Result<Vec<Vec<Val>>> {
        self.check_sheet(si)?;
        if r.count() > 50_000_000 {
            return Err(ras_i18n::tr!("範囲が大きすぎます", "The range is too large").into());
        }
        self.flush();
        let mut out = Vec::with_capacity(r.height() as usize);
        for row in r.start.row..=r.end.row {
            let mut line = Vec::with_capacity(r.width() as usize);
            for col in r.start.col..=r.end.col {
                line.push(self.read(si, CellRef::new(row, col), what));
            }
            out.push(line);
        }
        Ok(out)
    }

    fn read(&mut self, si: usize, at: CellRef, what: Read) -> Val {
        let value = self.shown_value(si, at);
        match what {
            Read::Value2 => val_of(&value, false),
            Read::Value => {
                let date = matches!(value, Value::Number(_)) && self.is_date_format(si, at);
                val_of(&value, date)
            }
            Read::Formula | Read::Formula2 => {
                Val::Text(self.formula_text(si, at, what == Read::Formula, &value))
            }
            Read::FormulaR1C1 => {
                let text = self.formula_text(si, at, true, &value);
                match text.strip_prefix('=').map(gridcraft_formula::parse) {
                    Some(Ok(e)) => Val::Text(format!("={}", gridcraft_formula::print_r1c1(&e, at))),
                    _ => Val::Text(text),
                }
            }
            Read::Text => Val::Text(self.text(si, at, &value)),
            Read::NumberFormat => Val::Text(self.number_format_code(si, at)),
        }
    }

    fn formula_text(&mut self, si: usize, at: CellRef, legacy: bool, value: &Value) -> String {
        let Some(f) = self.formula_at(si, at) else {
            // A formula of the file the engine keeps by its value (one that uses another
            // workbook...).
            if let Some(kept) = self.kept_formula(si, at) {
                return kept;
            }
            // A cell without a formula: its value as it would be typed.
            let own = self.stored(si, at).map(|c| c.value).unwrap_or_default();
            return match own {
                Value::Number(n) if self.is_date_format(si, at) => self.display(
                    &Value::Number(n),
                    if n.fract() == 0.0 {
                        DATE_FORMAT
                    } else {
                        DATE_TIME_FORMAT
                    },
                ),
                Value::Empty => String::new(),
                _ => {
                    let _ = value;
                    own.display()
                }
            };
        };
        if legacy && f.array.is_none() {
            let shown = match save_as(&grid::view!(self), si, at, &f, FUNCTIONS, &mut self.names) {
                SaveAs::Legacy(e) => gridcraft_formula::print(&e),
                _ => f.text.clone(),
            };
            return format!("={shown}");
        }
        format!("={}", f.text)
    }

    fn display(&mut self, v: &Value, code: &str) -> String {
        let sys = self.date_system;
        let code = if code == "General" {
            code
        } else {
            local_format(code)
        };
        gridcraft_numfmt::format_value(v, self.format(code), sys).text
    }

    fn text(&mut self, si: usize, at: CellRef, value: &Value) -> String {
        self.formatted(si, at, value).text
    }

    /// What the cell shows and the color its number format gives it (`[Red]`).
    fn formatted(&mut self, si: usize, at: CellRef, value: &Value) -> gridcraft_numfmt::Formatted {
        // (`shown_format_code`, borrowed of the cell beside the formats worked out.)
        let owned;
        let code = match stored_style(&self.file, si, at) {
            Some(st) => shown_code(st),
            None => {
                owned = style_shown_code(&self.style_at(si, at));
                &owned
            }
        };
        match value {
            Value::Empty => gridcraft_numfmt::Formatted::default(),
            Value::Error(CellError::Circ) => gridcraft_numfmt::Formatted {
                text: "0".into(),
                ..Default::default()
            },
            Value::Number(n) if code == "General" && general_small(*n).is_some() => {
                gridcraft_numfmt::Formatted {
                    text: general_small(*n).unwrap_or_default(),
                    numeric: true,
                    ..Default::default()
                }
            }
            _ => gridcraft_numfmt::format_value(
                value,
                format_in(&mut self.formats, code),
                self.date_system,
            ),
        }
    }

    /// The color the number format of a cell gives what it shows (`[Red]`), as RRGGBB.
    pub fn format_color(&mut self, si: usize, at: CellRef) -> Option<String> {
        // (A color is a section in brackets, `[Red]`: most formats have none, and what the cell
        // shows is not worked out again to tell so.)
        if !self.shown_format_code(si, at).contains('[') {
            return None;
        }
        let value = self.value(si, at);
        let [r, g, b] = self.formatted(si, at, &value).color?.rgb()?;
        Some(format!("{r:02X}{g:02X}{b:02X}"))
    }

    /// Notes that a cell changed.
    fn touch(&mut self, si: usize, at: CellRef) {
        self.pending.push((si, at));
        if let Some(t) = &mut self.touched {
            t.push((si, at));
        }
        // A formula of the file the engine kept by its value is gone with what was written.
        if let Some(c) = self
            .file
            .sheet_mut(si)
            .ok()
            .and_then(|ws| ws.existing_cell_mut(coord(at)))
            && c.is_formula()
            && grid::parsed(c).is_none()
        {
            c.cell_value_mut().remove_formula();
        }
    }

    /// Writes values into the cells of `r`, as `Range.Value = ...` does: `rows` is laid over the
    /// range as Excel lays an array over it (a single value fills every cell, a single row every
    /// row; cells beyond the array get `#N/A`). Text is read as Excel reads what is typed into a
    /// cell (`"123"` is a number, `"=A1*2"` a formula) unless the cell is formatted as text.
    pub fn set_values(&mut self, si: usize, r: RangeRef, rows: &[Vec<Val>]) -> Result<()> {
        self.check_sheet(si)?;
        let array = to_array(rows);
        for row in r.start.row..=r.end.row {
            for col in r.start.col..=r.end.col {
                let v =
                    array.get_broadcast((row - r.start.row) as usize, (col - r.start.col) as usize);
                let at = CellRef::new(row, col);
                match v {
                    Value::Text(s) => self.enter(si, at, &s, false)?,
                    _ => {
                        let date = rows_val(
                            rows,
                            (row - r.start.row) as usize,
                            (col - r.start.col) as usize,
                        )
                        .is_some_and(|v| matches!(v, Val::Date(_)));
                        self.put_value(si, at, v, date);
                    }
                }
            }
        }
        Ok(())
    }

    /// Writes formulas (or values typed as text) into the cells of `r`, as `Range.Formula = ...`
    /// (`dynamic`: `Range.Formula2`) does. A formula written into a range of several cells is
    /// written into each, with its relative references moved as Excel moves them.
    pub fn set_formulas(
        &mut self,
        si: usize,
        r: RangeRef,
        rows: &[Vec<Val>],
        dynamic: bool,
    ) -> Result<()> {
        self.set_formulas_as(si, r, rows, dynamic, false)
    }

    /// `Range.FormulaR1C1 = rows`: the references are relative to each cell.
    pub fn set_formulas_r1c1(&mut self, si: usize, r: RangeRef, rows: &[Vec<Val>]) -> Result<()> {
        self.set_formulas_as(si, r, rows, false, true)
    }

    fn set_formulas_as(
        &mut self,
        si: usize,
        r: RangeRef,
        rows: &[Vec<Val>],
        dynamic: bool,
        r1c1: bool,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let single = !r1c1 && rows.len() == 1 && rows[0].len() == 1;
        let array = to_array(rows);
        for row in r.start.row..=r.end.row {
            for col in r.start.col..=r.end.col {
                let (dr, dc) = (row - r.start.row, col - r.start.col);
                let v = array.get_broadcast(dr as usize, dc as usize);
                let at = CellRef::new(row, col);
                match v {
                    Value::Text(s) if single && s.starts_with('=') && (dr, dc) != (0, 0) => {
                        let moved = match gridcraft_formula::parse(&s[1..]) {
                            Ok(e) => format!(
                                "={}",
                                gridcraft_formula::print(
                                    &gridcraft_formula::adjust::shift_relative(
                                        e, dr as i64, dc as i64
                                    )
                                )
                            ),
                            Err(_) => s.to_string(),
                        };
                        self.enter(si, at, &moved, dynamic)?
                    }
                    Value::Text(s) if r1c1 && s.starts_with('=') => {
                        self.enter(si, at, &r1c1_to_a1(&s, at)?, dynamic)?
                    }
                    Value::Text(s) => self.enter(si, at, &s, dynamic)?,
                    other => {
                        let date = rows_val(rows, dr as usize, dc as usize)
                            .is_some_and(|v| matches!(v, Val::Date(_)));
                        self.put_value(si, at, other, date)
                    }
                }
            }
        }
        Ok(())
    }

    /// The names of the program's `@udf` functions, which the formulas of the workbooks it opens
    /// after this call (see `udf`).
    pub fn set_user_functions(names: &[String]) {
        udf::set_names(names);
    }

    /// Whether the engine has a worksheet function (`WorksheetFunction.Name`).
    pub fn is_function(name: &str) -> bool {
        gridcraft_calc::is_known_function(&name.to_ascii_uppercase())
            && !STAND_INS.contains(&name.to_ascii_uppercase().as_str())
    }

    /// Writes a value (not text to be read) into a cell.
    fn put_value(&mut self, si: usize, at: CellRef, v: Value, date: bool) {
        if date && let Value::Number(n) = v {
            let code = self.number_format_code(si, at);
            if code == "General" {
                let f = if n.fract() == 0.0 {
                    DATE_FORMAT
                } else if n < 1.0 {
                    TIME_FORMAT
                } else {
                    DATE_TIME_FORMAT
                };
                self.set_number_format_at(si, at, f);
            }
        }
        if si >= self.sheets.len() {
            return;
        }
        if v.is_empty() {
            self.unstore(si, at);
        } else {
            self.store_value(si, at, v);
        }
        self.touch(si, at);
    }

    /// Writes text into a cell as Excel reads what is typed into it.
    fn enter(&mut self, si: usize, at: CellRef, text: &str, dynamic: bool) -> Result<()> {
        let code = self.number_format_code(si, at);
        let as_text = code == "@";
        if !as_text && let Some(body) = text.strip_prefix('=').filter(|b| !b.trim().is_empty()) {
            return self.put_formula(si, at, body, dynamic);
        }
        if as_text {
            self.put_value(
                si,
                at,
                if text.is_empty() {
                    Value::Empty
                } else {
                    Value::text(text)
                },
                false,
            );
            return Ok(());
        }
        // A date with a Japanese era (`R1/5/1`, `令和元年5月1日`) as Japanese Excel reads it.
        let era = era::gregorian(text)
            .map(|(t, f)| (gridcraft_core::parse::parse_input(&t, self.date_system), f))
            .filter(|(p, _)| matches!(p.value, Value::Number(_)));
        if let Some((parsed, f)) = era {
            if code == "General" {
                self.set_number_format_at(si, at, f.unwrap_or(DATE_TIME_FORMAT));
            }
            self.put_value(si, at, parsed.value, false);
            return Ok(());
        }
        let parsed = gridcraft_core::parse::parse_input(text, self.date_system);
        if let Some(f) = parsed.format
            && code == "General"
        {
            let f = match f {
                "yyyy-mm-dd" | "m/d/yyyy" => DATE_FORMAT,
                "m/d/yyyy h:mm" => DATE_TIME_FORMAT,
                // A month and a day without a year, as a Japanese Excel formats it.
                "d-mmm" => "m\"月\"d\"日\"",
                other => other,
            };
            self.set_number_format_at(si, at, f);
        }
        self.put_value(si, at, parsed.value, false);
        Ok(())
    }

    fn put_formula(&mut self, si: usize, at: CellRef, body: &str, dynamic: bool) -> Result<()> {
        let body = fmla::from_file(body.trim());
        if let Err(e) = gridcraft_formula::parse(&body) {
            return Err(ras_i18n::trf!(
                "数式 \"={body}\" を読めません（{}）",
                "Cannot read the formula \"={body}\" ({})",
                e.msg
            ));
        }
        let mut formula = gm::Formula::new(&body);
        formula.dynamic = dynamic;
        if self.number_format_code(si, at) == "General"
            && let Some(code) = formula
                .expr
                .as_deref()
                .and_then(|e| self.implied_format(si, e))
        {
            self.set_number_format_at(si, at, &code);
        }
        if si >= self.sheets.len() {
            return Ok(());
        }
        self.store_cell(
            si,
            at,
            grid::Held {
                value: Value::Empty,
                formula: Some(Arc::new(formula)),
                furigana: None,
            },
        );
        if !dynamic {
            // `Range.Formula`: the formula as Excel without dynamic arrays reads it.
            apply_legacy(&mut grid::grid!(self), vec![(si, vec![at])], FUNCTIONS);
        }
        if self.manual() {
            // Excel works a formula out when it is entered, also in manual calculation; what
            // depends on it waits (the engine's manual calculation: only the formula of the
            // cell told is evaluated).
            if self.rebuild && !self.graph_built {
                self.calc.rebuild(&grid::view!(self));
                self.graph_built = true;
            }
            self.calc.cells_changed(&mut grid::grid!(self), &[(si, at)]);
        }
        self.touch(si, at);
        Ok(())
    }

    /// The number format Excel gives a formula typed into a cell formatted as General: a date
    /// format for `TODAY()`, `DATE(...)` and the like, and the format of the first cell the formula
    /// reads when that one shows a date (`=A1+1`).
    fn implied_format(&mut self, si: usize, e: &Expr) -> Option<String> {
        let mut found: Option<String> = None;
        let mut first_ref: Option<(usize, CellRef)> = None;
        e.walk(&mut |x| {
            if found.is_some() {
                return;
            }
            match x {
                Expr::Call(name, _) => match name.as_str() {
                    "TODAY" | "DATE" | "DATEVALUE" | "EDATE" | "EOMONTH" | "WORKDAY"
                    | "WORKDAY.INTL" => found = Some(DATE_FORMAT.into()),
                    "NOW" => found = Some(DATE_TIME_FORMAT.into()),
                    "TIME" | "TIMEVALUE" => found = Some(TIME_FORMAT.into()),
                    _ => {}
                },
                Expr::Ref(r) if first_ref.is_none() => {
                    let sheet = match &r.sheet {
                        SheetSel::Current => Some(si),
                        SheetSel::Named(n) => self.sheet_index(n),
                        SheetSel::Span(..) => None,
                    };
                    if let Some(sheet) = sheet {
                        first_ref = Some((sheet, r.range().start));
                    }
                }
                _ => {}
            }
        });
        if found.is_some() {
            return found;
        }
        if let Some((sheet, at)) = first_ref
            && self.is_date_format(sheet, at)
        {
            return Some(self.number_format_code(sheet, at));
        }
        self.inherited_format(si, e)
    }

    /// The number format a formula takes from the cells it adds up: the format of the first of
    /// them that has one. As Excel 2021 does (tools/standin-check): `=SUM(C2:C4)`, `=C2+1` and
    /// `=D2+C2` take the `#,##0.00` of column C; `=C2*D2` and `=ROUND(C3*D3,0)` stay General.
    fn inherited_format(&mut self, si: usize, e: &Expr) -> Option<String> {
        use gridcraft_formula::ast::{BinOp, UnOp};
        match e {
            Expr::Paren(x) | Expr::Unary(UnOp::Neg | UnOp::Plus, x) => self.inherited_format(si, x),
            Expr::Binary(BinOp::Add | BinOp::Sub, a, b) => self
                .inherited_format(si, a)
                .or_else(|| self.inherited_format(si, b)),
            Expr::Call(name, args)
                if matches!(name.as_str(), "SUM" | "AVERAGE" | "MIN" | "MAX" | "MEDIAN") =>
            {
                args.iter().find_map(|a| self.inherited_format(si, a))
            }
            Expr::Ref(r) => {
                let sheet = match &r.sheet {
                    SheetSel::Current => si,
                    SheetSel::Named(n) => self.sheet_index(n)?,
                    SheetSel::Span(..) => return None,
                };
                let code = self.number_format_code(sheet, r.range().start);
                (code != "General" && code != "@").then_some(code)
            }
            _ => None,
        }
    }

    /// `Range.ClearContents` (`formats`: `Range.Clear`, which also clears the number formats).
    pub fn clear(&mut self, si: usize, r: RangeRef, formats: bool) -> Result<()> {
        self.check_sheet(si)?;
        let cells: Vec<CellRef> = self.stored_at(si, r);
        for at in &cells {
            self.unstore(si, *at);
        }
        for at in cells {
            self.touch(si, at);
        }
        if formats {
            self.clear_formats(si, r)?;
            // `Range.Clear` takes the input rules away too (not `ClearContents` / `ClearFormats`).
            self.remove_validations(si, r);
        }
        Ok(())
    }

    /// The range from the first to the last cell with content (`UsedRange`), None when empty.
    pub fn used_range(&mut self, si: usize) -> Option<RangeRef> {
        self.flush();
        let sh = self.spills(si)?;
        let mut r = self.cells_ref().used_range(si);
        for at in sh.values().keys() {
            r = Some(r.map_or(RangeRef::cell(*at), |x| x.union(&RangeRef::cell(*at))));
        }
        // Formatted cells count too, as in Excel.
        // (Their bounds: the first and the last of each row.)
        if let Some((c0, r0, c1, r1)) = self
            .file
            .sheet(si)
            .ok()
            .and_then(|ws| ws.cell_collection().bounds_where(|_| true))
        {
            let all = RangeRef::new(at_of(c0, r0), at_of(c1, r1));
            r = Some(r.map_or(all, |x| x.union(&all)));
        }
        r
    }

    /// Whether a cell is stored at `at` (a value, or a formula the engine calculates).
    fn filled_own(&self, si: usize, at: CellRef) -> bool {
        self.file
            .sheet_collection()
            .get(si)
            .and_then(|ws| ws.cell(coord(at)))
            .is_some_and(|c| !c.raw_value().is_empty() || grid::parsed(c).is_some())
    }

    fn filled(&self, si: usize, at: CellRef) -> bool {
        self.filled_own(si, at)
            || self
                .spills(si)
                .is_some_and(|s| s.value(at).is_some_and(|v| !v.is_empty()))
    }

    /// The bounds of the cells with content, for `End` (None when the sheet is empty).
    fn content_bounds(&self, si: usize) -> Option<RangeRef> {
        let sh = self.spills(si)?;
        let mut r: Option<RangeRef> = self.stored_bounds(si);
        for at in sh.values().keys() {
            r = Some(r.map_or(RangeRef::cell(*at), |x| x.union(&RangeRef::cell(*at))));
        }
        r
    }

    /// `Range.End`: where Ctrl+arrow goes from `at`.
    pub fn end(&mut self, si: usize, at: CellRef, dir: Dir) -> CellRef {
        self.flush();
        let (dr, dc): (i64, i64) = match dir {
            Dir::Up => (-1, 0),
            Dir::Down => (1, 0),
            Dir::Left => (0, -1),
            Dir::Right => (0, 1),
        };
        let edge = match dir {
            Dir::Up => CellRef::new(0, at.col),
            Dir::Down => CellRef::new(MAX_ROWS - 1, at.col),
            Dir::Left => CellRef::new(at.row, 0),
            Dir::Right => CellRef::new(at.row, MAX_COLS - 1),
        };
        let Some(next) = at.offset(dr, dc) else {
            return at;
        };
        let Some(bounds) = self.content_bounds(si) else {
            return edge;
        };
        if self.filled(si, at) && self.filled(si, next) {
            let mut cur = next;
            while let Some(n) = cur.offset(dr, dc) {
                if !self.filled(si, n) {
                    break;
                }
                cur = n;
            }
            return cur;
        }
        // The next cell with content: none beyond the bounds.
        let mut cur = next;
        loop {
            // Jump over the empty part outside the bounds.
            match dir {
                Dir::Up if cur.row > bounds.end.row => cur.row = bounds.end.row,
                Dir::Left if cur.col > bounds.end.col => cur.col = bounds.end.col,
                Dir::Down if cur.row < bounds.start.row => cur.row = bounds.start.row,
                Dir::Right if cur.col < bounds.start.col => cur.col = bounds.start.col,
                _ => {}
            }
            let past = match dir {
                Dir::Up => cur.row < bounds.start.row,
                Dir::Down => cur.row > bounds.end.row,
                Dir::Left => cur.col < bounds.start.col,
                Dir::Right => cur.col > bounds.end.col,
            };
            if past {
                return edge;
            }
            if self.filled(si, cur) {
                return cur;
            }
            match cur.offset(dr, dc) {
                Some(n) => cur = n,
                None => return cur,
            }
        }
    }

    /// `Range.CurrentRegion`: the block of cells with content around `at`, bounded by empty rows
    /// and columns.
    pub fn current_region(&mut self, si: usize, at: CellRef) -> RangeRef {
        self.flush();
        // Grown by the cells used next to it (its corners too), one side at a time and as far
        // as that side goes: only the cells along the side are looked at, not the region
        // again (a list of many rows is found in the time its cells take, not their square).
        let mut r = RangeRef::cell(at);
        let (max_row, max_col) = (MAX_ROWS - 1, MAX_COLS - 1);
        loop {
            let mut any = false;
            // (The row below, above; the column to the right, to the left: each with the
            // cells past its ends.)
            for side in 0..4 {
                loop {
                    let rows = r.start.row.saturating_sub(1)..=(r.end.row + 1).min(max_row);
                    let cols = r.start.col.saturating_sub(1)..=(r.end.col + 1).min(max_col);
                    let line: Vec<CellRef> = match side {
                        0 if r.end.row < max_row => {
                            cols.map(|c| CellRef::new(r.end.row + 1, c)).collect()
                        }
                        1 if r.start.row > 0 => {
                            cols.map(|c| CellRef::new(r.start.row - 1, c)).collect()
                        }
                        2 if r.end.col < max_col => {
                            rows.map(|w| CellRef::new(w, r.end.col + 1)).collect()
                        }
                        3 if r.start.col > 0 => {
                            rows.map(|w| CellRef::new(w, r.start.col - 1)).collect()
                        }
                        _ => Vec::new(),
                    };
                    let mut next = r;
                    for p in line {
                        if self.filled(si, p) {
                            next = next.union(&RangeRef::cell(p));
                        }
                    }
                    if next == r {
                        break;
                    }
                    r = next;
                    any = true;
                }
            }
            // A single empty cell is its own region.
            if !any {
                return r;
            }
        }
    }

    // ---- number formats

    fn set_number_format_at(&mut self, si: usize, at: CellRef, code: &str) {
        self.inherit_style(si, at);
        if let Ok(ws) = self.file.sheet_mut(si) {
            ws.style_mut(coord(at))
                .number_format_mut()
                .set_format_code(code);
        }
    }

    /// `Range.NumberFormat = code`. Whole rows and columns are formatted where cells are used.
    pub fn set_number_format(&mut self, si: usize, r: RangeRef, code: &str) -> Result<()> {
        self.check_sheet(si)?;
        let r = if r.count() > 1_000_000 {
            match self.used_range(si).and_then(|u| u.intersection(&r)) {
                Some(x) => x,
                None => return Ok(()),
            }
        } else {
            r
        };
        for at in r.iter() {
            self.set_number_format_at(si, at, code);
        }
        Ok(())
    }

    // ---- formulas worked out on the side

    /// A method of the program that works formulas out on the side begins (`key`: its name and
    /// arguments): [`Book::method_ends`] follows. The formulas are worked out at the time they
    /// were when the method was last called and is called again for.
    pub(crate) fn method_begins(&mut self, key: &str) {
        self.in_method = true;
        self.side_now = self.udfs.is_some().then(|| {
            self.retried
                .get(key)
                .copied()
                .unwrap_or_else(gridcraft_calc::now_serial)
        });
    }

    /// The method ended; `again`: it is called again once the functions its formulas asked for
    /// have run.
    pub(crate) fn method_ends(&mut self, key: &str, again: bool) {
        self.in_method = false;
        match self.side_now.take() {
            Some(now) if again => {
                if self.retried.len() >= 64 {
                    self.retried.clear();
                }
                self.retried.insert(key.to_string(), now);
            }
            _ => {
                self.retried.remove(key);
            }
        }
    }

    /// `Application.Evaluate` / `Worksheet.Evaluate`: a formula worked out on sheet `si` (a call
    /// of a function of the program that has not run yet is `#BUSY!`: [`Book::evaluate_expr`]).
    pub fn evaluate(&mut self, si: usize, formula: &str) -> Value {
        self.flush();
        let body = formula.trim();
        let body = fmla::from_file(body.strip_prefix('=').unwrap_or(body));
        match gridcraft_formula::parse(&body) {
            Ok(e) => self.evaluate_expr(si, CellRef::new(0, 0), &e),
            Err(_) => Value::Error(CellError::Name),
        }
    }

    /// A formula worked out as if it were in the cell `at` of sheet `si` (the formula bar's
    /// debugging: the arguments of a formula's calls, the calls, the formula), nothing stored.
    pub fn evaluate_at(&mut self, si: usize, at: CellRef, formula: &str) -> Value {
        self.flush();
        let body = formula.trim();
        let body = fmla::from_file(body.strip_prefix('=').unwrap_or(body));
        match gridcraft_formula::parse(&body) {
            Ok(e) => self.evaluate_expr(si, at, &e),
            Err(_) => Value::Error(CellError::Name),
        }
    }

    // ---- saving

    /// `Range.AutoFill`: the cells of `from` continued over `to` (`from` made longer one way),
    /// as `mode` says.
    pub fn auto_fill(
        &mut self,
        si: usize,
        from: RangeRef,
        to: RangeRef,
        mode: crate::patch::Fill,
    ) -> Result<()> {
        self.check_sheet(si)?;
        crate::patch::autofill(self, si, from, to, mode).map_err(|e| e.to_string())
    }

    /// Copies the cells into the file and writes it to `path` (`.xlsx` / `.xlsm`). A workbook
    /// without macros is written as `.xlsx` (umya-spreadsheet marks the file by its macros, and
    /// Excel refuses an `.xlsm` file marked as an `.xlsx` one). Returns the path written.
    pub fn save(&mut self, path: &Path) -> Result<std::path::PathBuf> {
        let (path, bytes) = self.save_bytes(path)?;
        // Through a temporary file, as umya-spreadsheet writes: a failed write leaves the file as it was.
        let ext = path.extension().and_then(|e| e.to_str()).unwrap_or("xlsx");
        let tmp = path.with_extension(format!("{ext}tmp"));
        std::fs::write(&tmp, bytes)
            .and_then(|()| std::fs::rename(&tmp, &path))
            .map_err(|e| {
                let _ = std::fs::remove_file(&tmp);
                ras_i18n::trf!(
                    "{} に保存できません（{e}）",
                    "Cannot save to {} ({e})",
                    path.display()
                )
            })?;
        Ok(path)
    }

    /// What `save` writes: the path it writes to (`.xlsx` for a workbook without macros saved
    /// as `.xlsm`) and the bytes of the file. Without a file system (the browser), the caller
    /// keeps them.
    pub fn save_bytes(&mut self, path: &Path) -> Result<(std::path::PathBuf, Vec<u8>)> {
        self.flush();
        self.store();
        // Excel calculates everything when it opens the file, unless the program left the
        // calculation manual: the values are then the ones it left.
        let manual = self.manual();
        self.file
            .calculation_properties_mut()
            .set_full_calc_on_load(!manual);
        // (データ テーブル以外自動 kept: it is automatic calculation.)
        let mode = if manual {
            umya_spreadsheet::CalculateModeValues::Manual
        } else if self.calc_mode() == "autoNoTable" {
            umya_spreadsheet::CalculateModeValues::AutoNoTable
        } else {
            umya_spreadsheet::CalculateModeValues::Auto
        };
        self.file.calculation_properties_mut().set_calc_mode(mode);
        let macro_ext = path
            .extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("xlsm"));
        let path = if macro_ext && !self.file.has_macros() {
            path.with_extension("xlsx")
        } else {
            path.to_path_buf()
        };
        self.put_links();
        let mut buf = Vec::new();
        umya_spreadsheet::writer::xlsx::write_writer(&self.file, &mut buf).map_err(|e| {
            ras_i18n::trf!(
                "{} に保存できません（{e}）",
                "Cannot save to {} ({e})",
                path.display()
            )
        })?;
        Ok((path, buf))
    }

    /// The bytes of the file as `save` would write them.
    pub fn to_bytes(&mut self) -> Result<Vec<u8>> {
        self.flush();
        self.store();
        self.put_links();
        let mut buf = Vec::new();
        umya_spreadsheet::writer::xlsx::write_writer(&self.file, &mut buf)
            .map_err(|e| ras_i18n::trf!("保存できません（{e}）", "Cannot save ({e})"))?;
        Ok(buf)
    }

    /// Makes the formulas of the file what is saved (`spreadsheet_calc::save_formulas`): their
    /// texts as a file has them, and which are dynamic array formulas, from what they give
    /// now. (What they spill the file writes itself: `Worksheet::spills`.)
    fn store(&mut self) {
        spreadsheet_calc::save_formulas(&mut self.file, FUNCTIONS, &mut self.names);
    }
}

impl Book {
    /// Makes `filter` the filter of a sheet (its range and what it filters by).
    pub(crate) fn put_filter(&mut self, si: usize, filter: Option<gm::AutoFilter>) {
        let columns: Vec<umya_spreadsheet::FilterColumn> = filter
            .iter()
            .flat_map(|f| &f.criteria)
            .filter_map(|(offset, c)| file_filter_column(&mut self.file, *offset, c))
            .collect();
        let Ok(ws) = self.file.sheet_mut(si) else {
            return;
        };
        let Some(f) = filter else {
            ws.remove_auto_filter();
            return;
        };
        ws.set_auto_filter(f.range.a1());
        if let Some(out) = ws.auto_filter_mut() {
            for column in columns {
                out.add_filter_column(column);
            }
        }
    }
}

/// The column `offset` of a filter of the file filtering by `c` (the differential format of a
/// filter by a color added to the workbook's); None for what the file keeps as it was read.
pub(super) fn file_filter_column(
    file: &mut umya_spreadsheet::Workbook,
    offset: u32,
    c: &gm::FilterCriterion,
) -> Option<umya_spreadsheet::FilterColumn> {
    let mut column = umya_spreadsheet::FilterColumn::default();
    column.set_column_id(offset);
    match c {
        gm::FilterCriterion::Values { values, blanks } => {
            column.set_values(values.clone(), *blanks);
        }
        gm::FilterCriterion::Custom { a, b, and } => {
            let mut tests = vec![(a.0.clone(), a.1.clone())];
            tests.extend(b.iter().cloned());
            column.set_custom(tests, *and);
        }
        gm::FilterCriterion::Top10 {
            bottom,
            percent,
            count,
        } => {
            column.set_top10(!*bottom, *percent, f64::from(*count));
        }
        gm::FilterCriterion::FillColor(color) => {
            let dxf = file.add_differential_format(&filter_format(color, false));
            column.set_color(Some(dxf), true);
        }
        gm::FilterCriterion::FontColor(color) => {
            let dxf = file.add_differential_format(&filter_format(color, true));
            column.set_color(Some(dxf), false);
        }
        gm::FilterCriterion::Icon { set, id } => {
            column.set_icon(set.clone(), *id);
        }
        _ => return None,
    }
    Some(column)
}

/// Rewrites the R1C1 references of a formula as A1 references for the cell `at`
/// (`=R[-1]C*2` in B3 is `=B2*2`). Text in quotes stays as it is.
fn r1c1_to_a1(formula: &str, at: CellRef) -> Result<String> {
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::with_capacity(formula.len());
    let mut i = 0;
    let word = |c: char| c.is_alphanumeric() || c == '_' || c == '.' || c == '\\';
    // One part of a reference: `R`, `R2`, `R[-1]` (or the same with `C`). Returns its end.
    let part = |i: usize, letter: char| -> Option<usize> {
        if chars.get(i).map(|c| c.to_ascii_uppercase()) != Some(letter) {
            return None;
        }
        let mut j = i + 1;
        if chars.get(j) == Some(&'[') {
            j += 1;
            if chars.get(j) == Some(&'-') || chars.get(j) == Some(&'+') {
                j += 1;
            }
            let start = j;
            while chars.get(j).is_some_and(char::is_ascii_digit) {
                j += 1;
            }
            if j == start || chars.get(j) != Some(&']') {
                return None;
            }
            j += 1;
        } else {
            while chars.get(j).is_some_and(char::is_ascii_digit) {
                j += 1;
            }
        }
        Some(j)
    };
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            let start = i;
            i += 1;
            while i < chars.len() {
                if chars[i] == '"' {
                    if chars.get(i + 1) == Some(&'"') {
                        i += 2;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            i = (i + 1).min(chars.len());
            out.extend(&chars[start..i]);
            continue;
        }
        let boundary = i == 0 || !word(chars[i - 1]);
        if boundary && let Some(r_end) = part(i, 'R') {
            let c_end = part(r_end, 'C');
            let end = c_end.unwrap_or(r_end);
            let next = chars.get(end).copied();
            if !next.is_some_and(|n| word(n) || n == '(' || n == '!') {
                let text: String = chars[i..end].iter().collect();
                // A whole row (`R2`) or column (`C3`) needs both halves for the conversion.
                let full = if c_end.is_some() {
                    text.clone()
                } else {
                    format!("{text}C1")
                };
                if let Ok(Some(a1)) = gridcraft_calc::eval::r1c1_to_a1(&full, at) {
                    let a1 = if c_end.is_some() {
                        a1
                    } else {
                        a1.trim_start_matches(|ch: char| ch.is_ascii_alphabetic() || ch == '$')
                            .to_string()
                    };
                    out.push_str(&a1);
                    i = end;
                    continue;
                }
            }
        }
        if boundary && let Some(end) = part(i, 'C') {
            let next = chars.get(end).copied();
            if !next.is_some_and(|n| word(n) || n == '(' || n == '!') {
                let text: String = chars[i..end].iter().collect();
                if let Ok(Some(a1)) = gridcraft_calc::eval::r1c1_to_a1(&format!("R1{text}"), at) {
                    out.push_str(
                        a1.trim_end_matches(|ch: char| ch.is_ascii_digit())
                            .trim_end_matches('$'),
                    );
                    i = end;
                    continue;
                }
            }
        }
        out.push(c);
        i += 1;
    }
    Ok(out)
}

fn rows_val(rows: &[Vec<Val>], r: usize, c: usize) -> Option<&Val> {
    let r = if rows.len() == 1 { 0 } else { r };
    let row = rows.get(r)?;
    row.get(if row.len() == 1 { 0 } else { c })
}

fn to_array(rows: &[Vec<Val>]) -> Array {
    let height = rows.len().max(1);
    let width = rows.iter().map(Vec::len).max().unwrap_or(1).max(1);
    let mut data = Vec::with_capacity(height * width);
    for r in 0..height {
        for c in 0..width {
            data.push(
                rows.get(r)
                    .and_then(|row| row.get(c))
                    .map(value_of_val)
                    .unwrap_or(Value::Error(CellError::NA)),
            );
        }
    }
    Array::new(height, width, data).unwrap_or_else(|| Array::scalar(Value::Empty))
}

mod beside;
mod charts;
mod columns;
pub(crate) mod cond;
mod drawn;
mod edit;
mod era;
mod ext_links;
mod fit;
mod grid;
pub use fit::text_box_size;
pub(crate) use fit::wide;
pub use phonetic::{ImeWord, PhoneticFont, readings_of};
mod format;
pub(crate) use format::palette_colour;
mod inspect;
mod links;
pub mod live;
mod notes;
mod outline;
mod pages;
mod phonetic;
pub mod pivots;
pub use pages::{BreakMove, font_digit, set_font_digits};
mod paste;
mod print;
mod project;
pub mod rich;
pub(crate) mod rules;
pub mod search;
mod sheet_view;
pub mod snapshot;
mod sort;
pub(crate) mod tables;
mod threads;
mod transfer;
mod udf;
mod valid;
pub mod view;
mod window;

pub use columns::{FieldFormat, TextColumns};
pub use ext_links::LinkTo;
pub use gridcraft_model::FilterCriterion;
pub use inspect::{
    CellInfo, FormulaRegion, RuleInfo, STYLE_PROPS, SheetInfo, StyleProps, TableInfo,
};
pub use links::LinkInfo;
pub use notes::NoteInfo;
pub use paste::{Paste, PasteOp, PasteWhat};
pub use sort::{SortKey, SortOn, Special, split_criterion};
pub use valid::REFUSED;
pub use view::{VIEW_COLS, VIEW_ROWS, WEB_COLS, WEB_ROWS};

#[cfg(test)]
mod tests;

/// Whether a number format that shows dates or times (`NumberFormat::is_date`) shows a part of
/// the date: a year (`y`), a day (`d`), an era (`g`, `e`) or a month (`m` that is not minutes:
/// not after hours, not before seconds).
fn has_date_part(code: &str) -> bool {
    // The letters outside quotes, brackets and escapes.
    let mut letters = String::new();
    let mut chars = code.chars();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                }
            }
            '[' => {
                // (`[h]`, `[mm]`, `[s]`: the time elapsed; colors and conditions are left out.)
                let inside: String = chars.by_ref().take_while(|q| *q != ']').collect();
                let inside = inside.to_ascii_lowercase();
                if !inside.is_empty() && inside.chars().all(|q| matches!(q, 'h' | 'm' | 's')) {
                    letters.push_str(&inside);
                }
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            ';' => break,
            c if c.is_ascii_alphabetic() => letters.push(c.to_ascii_lowercase()),
            _ => {}
        }
    }
    // (AM/PM and A/P are of the time.)
    let letters = letters.replace("ampm", "").replace("ap", "");
    if letters.contains(['y', 'd', 'g', 'e']) {
        return true;
    }
    // Runs of the same letter, in order: `h`, `m`, `s`.
    let mut runs: Vec<char> = Vec::new();
    for c in letters.chars() {
        if runs.last() != Some(&c) {
            runs.push(c);
        }
    }
    runs.iter()
        .enumerate()
        .any(|(i, c)| *c == 'm' && !(i > 0 && runs[i - 1] == 'h') && runs.get(i + 1) != Some(&'s'))
}

/// The name Excel keeps the print area of a sheet in.
const PRINT_AREA: &str = "_xlnm.Print_Area";

/// The name Excel keeps the list of a sheet's filter in (its AutoFilter's, or the list an
/// advanced filter filters in place).
pub(crate) const FILTER_DATABASE: &str = "_xlnm._FilterDatabase";

/// `$A$1:$B$2`, `$A$1`, `$1:$3`, `$A:$C`.
fn absolute_a1(r: &RangeRef) -> String {
    let cell = |c: CellRef| format!("${}${}", gridcraft_core::col_to_letters(c.col), c.row + 1);
    if r.is_full_rows() && !r.is_full_cols() {
        return format!("${}:${}", r.start.row + 1, r.end.row + 1);
    }
    if r.is_full_cols() && !r.is_full_rows() {
        return format!(
            "${}:${}",
            gridcraft_core::col_to_letters(r.start.col),
            gridcraft_core::col_to_letters(r.end.col)
        );
    }
    if r.is_single() {
        cell(r.start)
    } else {
        format!("{}:{}", cell(r.start), cell(r.end))
    }
}
