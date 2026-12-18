//! What a workbook holds, read for `ras book dump` / `ras book diff`: the sheets, their cells
//! (value, formula, number format, what the cell shows) and what else is on them (merged cells,
//! the filter, tables, input rules, conditional formats), and the workbook's names. And the
//! formats of the cells (font, fill, borders) that differ from the workbook's default, for
//! `--styles`.

use std::collections::BTreeMap;

use umya_spreadsheet::EnumTrait;

use super::*;

/// A cell with content.
#[derive(Clone, Debug, PartialEq)]
pub struct CellInfo {
    pub at: CellRef,
    pub value: Val,
    /// The formula as dynamic-array Excel shows it (`=A1*2`).
    pub formula: Option<String>,
    /// The formula in R1C1 form: the same for formulas filled down or across.
    pub r1c1: Option<String>,
    pub number_format: String,
    /// What the cell shows.
    pub text: String,
}

/// Cells in a row or a column that hold the same formula (the same in R1C1 form).
#[derive(Clone, Debug, PartialEq)]
pub struct FormulaRegion {
    pub range: RangeRef,
    /// The formula of the first cell.
    pub formula: String,
    pub r1c1: String,
    pub count: usize,
}

#[derive(Clone, Debug, PartialEq)]
pub struct TableInfo {
    pub name: String,
    pub range: String,
    pub columns: Vec<String>,
    pub totals_row: bool,
}

/// An input rule (data validation) or a conditional format.
#[derive(Clone, Debug, PartialEq)]
pub struct RuleInfo {
    pub ranges: String,
    /// `list`, `whole`, ... / `cellIs`, `expression`, `colorScale`, ...
    pub kind: String,
    pub operator: String,
    pub formulas: Vec<String>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct SheetInfo {
    pub index: usize,
    pub name: String,
    pub code_name: Option<String>,
    /// -1 visible, 0 hidden, 2 very hidden.
    pub visible: i32,
    pub used_range: Option<RangeRef>,
    pub cell_count: usize,
    pub formula_count: usize,
    pub merged: Vec<String>,
    pub filter: Option<String>,
    pub tables: Vec<TableInfo>,
    /// Its pivot tables, as `Book::pivots` tells them.
    pub pivots: Vec<serde_json::Value>,
    pub validations: Vec<RuleInfo>,
    pub conditional: Vec<RuleInfo>,
    /// The notes of the cells (メモ), by rows.
    pub notes: Vec<super::NoteInfo>,
    /// Its hyperlinks, objects, window and protection (`crate::extras`), when they were read
    /// from the file (`ras book dump`).
    pub extras: Vec<crate::extras::Item>,
}

fn sqref(s: &umya_spreadsheet::SequenceOfReferences) -> String {
    s.range_collection()
        .iter()
        .map(|r| r.range())
        .collect::<Vec<_>>()
        .join(",")
}

impl Book {
    /// The cells of `r` with content, row by row.
    pub fn cells(&mut self, si: usize, r: RangeRef) -> Result<Vec<CellInfo>> {
        self.check_sheet(si)?;
        self.flush();
        let mut at: Vec<CellRef> = self.stored_at(si, r);
        if let Some(sh) = self.spills(si) {
            for (c, v) in sh.values().iter() {
                if r.contains(*c) && !v.is_empty() {
                    at.push(*c);
                }
            }
        }
        self.cell_infos(si, at, true)
    }

    /// [`Book::cells`] without the formulas in R1C1 (`r1c1` is None): for drawing the cells,
    /// which shows them in A1 only.
    pub(crate) fn cells_drawn(&mut self, si: usize, r: RangeRef) -> Result<Vec<CellInfo>> {
        self.check_sheet(si)?;
        self.flush();
        let mut at: Vec<CellRef> = self.stored_at(si, r);
        if let Some(sh) = self.spills(si) {
            for (c, v) in sh.values().iter() {
                if r.contains(*c) && !v.is_empty() {
                    at.push(*c);
                }
            }
        }
        self.cell_infos(si, at, false)
    }

    /// [`Book::cells_drawn`] of the cells `list` only (those of them with content), row by row.
    pub(crate) fn cells_at(&mut self, si: usize, list: &[CellRef]) -> Result<Vec<CellInfo>> {
        self.check_sheet(si)?;
        self.flush();
        let mut at: Vec<CellRef> = Vec::new();
        if let Some(sh) = self.spills(si) {
            for c in list {
                let filled = self.filled_own(si, *c) || sh.value(*c).is_some_and(|v| !v.is_empty());
                if filled {
                    at.push(*c);
                }
            }
        }
        self.cell_infos(si, at, false)
    }

    /// [`Book::cells_at`] with the values of the cells only (what they are: numbers, texts,
    /// dates...), not what they show nor their formulas: for drawing how they look.
    pub(crate) fn cells_held_at(&mut self, si: usize, list: &[CellRef]) -> Result<Vec<CellInfo>> {
        self.check_sheet(si)?;
        self.flush();
        let mut at: Vec<CellRef> = Vec::new();
        if let Some(sh) = self.spills(si) {
            for c in list {
                let filled = self.filled_own(si, *c) || sh.value(*c).is_some_and(|v| !v.is_empty());
                if filled {
                    at.push(*c);
                }
            }
        }
        at.sort_by_key(|c| (c.row, c.col));
        at.dedup();
        Ok(at
            .into_iter()
            .map(|c| CellInfo {
                at: c,
                value: self.read(si, c, Read::Value),
                formula: None,
                r1c1: None,
                number_format: String::new(),
                text: String::new(),
            })
            .collect())
    }

    /// What the cells `at` (those with content) hold, row by row; their formulas in R1C1 too
    /// when `r1c1`.
    fn cell_infos(&mut self, si: usize, mut at: Vec<CellRef>, r1c1: bool) -> Result<Vec<CellInfo>> {
        at.sort_by_key(|c| (c.row, c.col));
        at.dedup();
        let mut out = Vec::with_capacity(at.len());
        for c in at {
            // (Or one of the file the engine keeps by its value: one that uses another workbook...)
            let has_formula = self.has_formula(si, c) || self.kept_formula(si, c).is_some();
            let text_of = |v: Val| match v {
                Val::Text(s) => s,
                _ => String::new(),
            };
            let value = self.read(si, c, Read::Value);
            let (formula, r1c1) = if has_formula {
                (
                    Some(text_of(self.read(si, c, Read::Formula2))),
                    r1c1.then(|| text_of(self.read(si, c, Read::FormulaR1C1))),
                )
            } else {
                (None, None)
            };
            let number_format = self.number_format_code(si, c);
            let text = text_of(self.read(si, c, Read::Text));
            out.push(CellInfo {
                at: c,
                value,
                formula,
                r1c1,
                number_format,
                text,
            });
        }
        Ok(out)
    }

    /// A serial date as text: `2026-04-01`, with the time when it has one.
    pub fn date_text(&mut self, serial: f64) -> String {
        let code = if serial.fract() == 0.0 {
            "yyyy-mm-dd"
        } else if serial < 1.0 {
            "hh:mm:ss"
        } else {
            "yyyy-mm-dd hh:mm:ss"
        };
        self.display(&Value::Number(serial), code)
    }

    /// A serial date as Japanese Excel shows it in the formula bar: `2026/4/1`, with the time
    /// (`2026/4/1 13:05:00`) when it has one.
    /// `era`: the cell shows a Japanese era, and the formula bar does too (`R1/5/1`).
    pub fn date_input_text(&mut self, serial: f64, era: bool) -> String {
        let code = if era && serial >= 1.0 {
            if serial.fract() == 0.0 {
                super::era::ERA_INPUT.to_string()
            } else {
                format!("{} h:mm:ss", super::era::ERA_INPUT)
            }
        } else if serial.fract() == 0.0 {
            "yyyy/m/d".into()
        } else if serial < 1.0 {
            "h:mm:ss".into()
        } else {
            "yyyy/m/d h:mm:ss".into()
        };
        self.display(&Value::Number(serial), &code)
    }

    /// The formulas of a sheet, those filled down or across written once.
    pub fn formula_regions(&mut self, si: usize) -> Result<Vec<FormulaRegion>> {
        let all = RangeRef::new(CellRef::new(0, 0), CellRef::new(MAX_ROWS - 1, MAX_COLS - 1));
        let cells: Vec<CellInfo> = self
            .cells(si, all)?
            .into_iter()
            .filter(|c| c.formula.is_some())
            .collect();
        let by_at: BTreeMap<(u32, u32), &CellInfo> =
            cells.iter().map(|c| ((c.at.row, c.at.col), c)).collect();
        let mut taken: std::collections::HashSet<(u32, u32)> = std::collections::HashSet::new();
        let mut out = Vec::new();
        for c in &cells {
            if taken.contains(&(c.at.row, c.at.col)) {
                continue;
            }
            let same = |row: u32, col: u32, taken: &std::collections::HashSet<(u32, u32)>| {
                !taken.contains(&(row, col))
                    && by_at.get(&(row, col)).is_some_and(|o| o.r1c1 == c.r1c1)
            };
            let mut down = c.at.row;
            while same(down + 1, c.at.col, &taken) {
                down += 1;
            }
            let mut right = c.at.col;
            while same(c.at.row, right + 1, &taken) {
                right += 1;
            }
            // The longer run; a block filled both ways comes out as its columns.
            let end = if down - c.at.row >= right - c.at.col {
                CellRef::new(down, c.at.col)
            } else {
                CellRef::new(c.at.row, right)
            };
            for row in c.at.row..=end.row {
                for col in c.at.col..=end.col {
                    taken.insert((row, col));
                }
            }
            let range = RangeRef::new(c.at, end);
            out.push(FormulaRegion {
                range,
                formula: c.formula.clone().unwrap_or_default(),
                r1c1: c.r1c1.clone().unwrap_or_default(),
                count: range.count() as usize,
            });
        }
        Ok(out)
    }

    /// The sheet and what is on it besides the cells.
    pub fn sheet_summary(&mut self, si: usize) -> Result<SheetInfo> {
        self.summary(si, true)
    }

    /// [`Book::sheet_summary`] without the numbers of its cells and formulas (0), which take
    /// every cell to be looked at: what the drawing of a sheet needs of it.
    pub(crate) fn sheet_head(&mut self, si: usize) -> Result<SheetInfo> {
        self.summary(si, false)
    }

    fn summary(&mut self, si: usize, counted: bool) -> Result<SheetInfo> {
        self.check_sheet(si)?;
        self.flush();
        let used_range = self.used_range(si);
        let (mut cell_count, mut formula_count) = (0, 0);
        if counted {
            for (at, cell) in self.stored_all(si) {
                if cell.formula.is_some() || self.kept_formula(si, at).is_some() {
                    formula_count += 1;
                    cell_count += 1;
                } else if !cell.value.is_empty() {
                    cell_count += 1;
                }
            }
        }
        let mut info = SheetInfo {
            index: si,
            name: self.sheet_name(si).unwrap_or_default().to_string(),
            code_name: self.code_name(si),
            visible: self.visible(si),
            used_range,
            cell_count,
            formula_count,
            merged: Vec::new(),
            filter: None,
            tables: Vec::new(),
            pivots: self.pivots(si),
            validations: Vec::new(),
            conditional: Vec::new(),
            notes: self.notes_of(si)?,
            extras: Vec::new(),
        };
        let Ok(ws) = self.file.sheet(si) else {
            return Ok(info);
        };
        info.merged = ws.merge_cells().iter().map(|r| r.range()).collect();
        info.filter = ws.auto_filter().map(|f| f.range().range());
        for t in ws.tables() {
            let (a, b) = t.area();
            let name = if t.display_name().is_empty() {
                t.name()
            } else {
                t.display_name()
            };
            info.tables.push(TableInfo {
                name: name.to_string(),
                range: format!(
                    "{}:{}",
                    a.to_string().replace('$', ""),
                    b.to_string().replace('$', "")
                ),
                columns: t.columns().iter().map(|c| c.name().to_string()).collect(),
                totals_row: t.totals_row_shown(),
            });
        }
        if let Some(dv) = ws.data_validations() {
            for v in dv.data_validation_list() {
                let kind = match v.get_type().value_string() {
                    "iso_8859_8_i" => "none",
                    k => k,
                };
                let mut formulas = Vec::new();
                for f in [v.formula1(), v.formula2()] {
                    if !f.is_empty() {
                        formulas.push(f.to_string());
                    }
                }
                // `between` is what the file leaves out; it means nothing for a list.
                let operator = if matches!(kind, "list" | "custom" | "none") {
                    String::new()
                } else {
                    v.operator().value_string().to_string()
                };
                info.validations.push(RuleInfo {
                    ranges: sqref(v.sequence_of_references()),
                    kind: kind.to_string(),
                    operator,
                    formulas,
                });
            }
        }
        for cf in ws.conditional_formatting_collection() {
            let ranges = sqref(cf.sequence_of_references());
            for rule in cf.conditional_collection() {
                let kind = rule.get_type().value_string().to_string();
                let mut formulas: Vec<String> = rule
                    .formula_collection()
                    .iter()
                    .map(|f| f.text().to_string())
                    .filter(|s| !s.is_empty())
                    .collect();
                if formulas.is_empty() {
                    if let Some(f) = rule.formula() {
                        let s = f.text();
                        if !s.is_empty() {
                            formulas.push(s.to_string());
                        }
                    }
                }
                if !rule.text().is_empty() {
                    formulas.push(format!("\"{}\"", rule.text()));
                }
                let operator = if kind == "cellIs" {
                    rule.operator().value_string().to_string()
                } else {
                    String::new()
                };
                info.conditional.push(RuleInfo {
                    ranges: ranges.clone(),
                    kind,
                    operator,
                    formulas,
                });
            }
        }
        Ok(info)
    }

    /// The sheet a name, a code name or a 1-based number means.
    pub fn find_sheet(&self, key: &str) -> Option<usize> {
        if let Some(i) = self.sheet_index(key) {
            return Some(i);
        }
        let n = self.sheet_count();
        if let Some(i) = (0..n).find(|&i| {
            self.code_name(i)
                .is_some_and(|c| c.eq_ignore_ascii_case(key))
        }) {
            return Some(i);
        }
        key.parse::<usize>()
            .ok()
            .filter(|i| (1..=n).contains(i))
            .map(|i| i - 1)
    }
}

/// What the format of a cell (font, fill, borders) has that the workbook's default does not:
/// (property, value) pairs, in the order of [`STYLE_PROPS`]. Colors are `#RRGGBB`; the flags
/// (`bold`, `italic`, `strike`) are `true`; a border is its line style with its color when it
/// has one other than black (`thin`, `medium #FF0000`).
pub type StyleProps = Vec<(&'static str, String)>;

/// The properties of [`StyleProps`], in their order.
pub const STYLE_PROPS: &[&str] = &[
    "font",
    "size",
    "bold",
    "italic",
    "underline",
    "strike",
    "color",
    "fill",
    "border-left",
    "border-right",
    "border-top",
    "border-bottom",
    "border-diagonal-down",
    "border-diagonal-up",
];

/// A color as `#RRGGBB`: None when it is automatic or not given.
fn hex_color(
    c: &umya_spreadsheet::Color,
    theme: &umya_spreadsheet::drawing::Theme,
) -> Option<String> {
    if c.automatic() || !c.has_value() {
        return None;
    }
    let s = c.argb_with_theme(theme);
    let s = s.trim_start_matches('#');
    if s.len() < 6 || !s.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    Some(format!("#{}", s[s.len() - 6..].to_ascii_uppercase()))
}

fn size_text(n: f64) -> String {
    if n.fract() == 0.0 {
        format!("{}", n as i64)
    } else {
        format!("{n}")
    }
}

/// The properties of `style` that differ from the default font (`font`, `size`), with no fill
/// and no borders.
pub(crate) fn style_props(
    style: &umya_spreadsheet::Style,
    theme: &umya_spreadsheet::drawing::Theme,
    font: &str,
    size: f64,
) -> StyleProps {
    let mut out: StyleProps = Vec::new();
    if let Some(f) = style.font() {
        if !f.name().is_empty() && f.name() != font {
            out.push(("font", f.name().to_string()));
        }
        if f.size() > 0.0 && f.size() != size {
            out.push(("size", size_text(f.size())));
        }
        if f.bold() {
            out.push(("bold", "true".into()));
        }
        if f.italic() {
            out.push(("italic", "true".into()));
        }
        let u = f.underline_value().unwrap_or("none");
        if !u.is_empty() && u != "none" {
            out.push(("underline", u.to_string()));
        }
        if f.strikethrough() {
            out.push(("strike", "true".into()));
        }
        if let Some(c) = hex_color(f.color(), theme).filter(|c| c != "#000000") {
            out.push(("color", c));
        }
    }
    if let Some(fill) = style.fill() {
        if let Some(p) = fill.pattern_fill() {
            let t = p.pattern_type().value_string();
            if !(t.is_empty() || t == "none") {
                let fg = p.foreground_color().and_then(|c| hex_color(c, theme));
                out.push((
                    "fill",
                    match (t, fg) {
                        ("solid", Some(c)) => c,
                        (t, Some(c)) => format!("{t} {c}"),
                        (t, None) => t.to_string(),
                    },
                ));
            }
        } else if fill.gradient_fill().is_some() {
            out.push(("fill", "gradient".into()));
        }
    }
    if let Some(b) = style.borders() {
        let line = |bd: &umya_spreadsheet::Border| {
            let s = bd.border_style();
            (!s.is_empty() && s != "none").then(|| {
                match bd
                    .color()
                    .and_then(|c| hex_color(&c, theme))
                    .filter(|c| c != "#000000")
                {
                    Some(c) => format!("{s} {c}"),
                    None => s.to_string(),
                }
            })
        };
        for (k, bd) in [
            ("border-left", b.left()),
            ("border-right", b.right()),
            ("border-top", b.top()),
            ("border-bottom", b.bottom()),
        ] {
            if let Some(l) = line(bd) {
                out.push((k, l));
            }
        }
        if let Some(l) = line(b.diagonal()) {
            if b.diagonal_down() {
                out.push(("border-diagonal-down", l.clone()));
            }
            if b.diagonal_up() {
                out.push(("border-diagonal-up", l));
            }
        }
    }
    out
}

impl Book {
    /// The cells of `r` the file stores whose format (font, fill, borders) differs from the
    /// workbook's default ([`Book::default_font`], no fill, no borders), row by row. Cells
    /// without values are among them. (The formats of whole rows and columns are not.)
    pub fn cell_styles(&mut self, si: usize, r: RangeRef) -> Result<Vec<(CellRef, StyleProps)>> {
        self.check_sheet(si)?;
        let (font, size) = self.default_font();
        let theme = self.file.theme();
        let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
        let mut out: Vec<(CellRef, StyleProps)> = ws
            .cells()
            .map(|(col, row, c)| (at_of(col, row), c))
            .filter(|(at, _)| r.contains(*at))
            .map(|(at, c)| (at, style_props(c.style(), theme, &font, size)))
            .filter(|(_, p)| !p.is_empty())
            .collect();
        out.sort_by_key(|(at, _)| (at.row, at.col));
        Ok(out)
    }
}
