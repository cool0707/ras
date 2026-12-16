//! The conditional formats of a sheet worked out for the grid, as xljs works them out for
//! printing (`src/api/xlsx_cond.rs` there): the rules that give a format (cell values, formulas,
//! top / bottom, above / below average, duplicates, text, blanks, errors, dates), color scales,
//! data bars and icon sets. The rules are those umya-spreadsheet reads, the Excel 2010 ones
//! (x14) too, in priority order; a rule with "stop if true" stops the later ones of its cells.
//! A formula that calls a function of the program has its value once the function has run
//! (`udf.rs`): `#BUSY!` until then, which gives no format.

use std::collections::HashMap;

use serde_json::{Value as Json, json};

use umya_spreadsheet::{
    Color, ConditionalFormatValueObject, ConditionalFormattingRule, EnumTrait, Style, Worksheet,
};

use super::*;
use crate::patch::{CondFormat, CondRule, Threshold};
pub use crate::rules::ICON_SETS;
use crate::rules::{join_halves, ranges};

/// A data bar of a cell, in fractions of the cell's width.
#[derive(Debug, Clone, PartialEq)]
pub struct Bar {
    pub start: f64,
    pub len: f64,
    /// #RRGGBB.
    pub fill: String,
    pub border: Option<String>,
    pub gradient: bool,
    /// The bar grows to the left (a negative value, or right to left).
    pub leftward: bool,
    /// The axis between negative and positive values, in fractions of the cell's width, and its
    /// color (#RRGGBB; None: black).
    pub axis: Option<f64>,
    pub axis_color: Option<String>,
}

/// A border line a format gives: its style (`thin`, `double`, ...) and #RRGGBB (None: black).
#[derive(Debug, Clone, PartialEq)]
pub struct Line {
    pub style: String,
    pub color: Option<String>,
}

/// What the conditional formats give a cell.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CondFx {
    /// A fill (a color scale's or a format's), #RRGGBB.
    pub fill: Option<String>,
    /// A format's pattern fill: its pattern (`darkGray`, ...), and the pattern's color and the
    /// color under it (None: black, white).
    pub pattern: Option<(String, Option<String>, Option<String>)>,
    pub color: Option<String>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub strike: Option<bool>,
    pub underline: Option<bool>,
    pub num_fmt: Option<String>,
    /// left, right, top, bottom.
    pub sides: [Option<Line>; 4],
    pub bar: Option<Bar>,
    /// An icon: its set and its index in the set, from the lowest values.
    pub icon: Option<(String, usize)>,
    /// The value is not shown (a data bar or an icon set that shows only the bar / the icon).
    pub hide_value: bool,
    stopped: bool,
}

/// A rule of the sheet as the grid draws it: the rule as the edits of the file have it, its
/// cells, and its priority (Excel numbers its rules from 1; none comes last).
struct Placed {
    rule: CondRule,
    ranges: Vec<RangeRef>,
    priority: i32,
}

/// A color that is given (not automatic, not the system foreground).
pub(crate) fn given(c: &Color) -> Option<Color> {
    (c.has_value() && !c.automatic() && c.indexed() != 64).then(|| c.clone())
}

/// What turns a color into #RRGGBB (with the workbook's theme).
type Css<'a> = &'a dyn Fn(&Color) -> Option<String>;

/// A color of a rule (`RRGGBB`, as [`CondRule`] has them), when given.
fn hex(c: Option<&Color>, css: Css) -> Option<String> {
    let s = css(&given(c?)?)?;
    Some(s.trim_start_matches('#').to_string())
}

/// A value a bar, a scale or an icon set goes by, as the edits give it ([`Threshold`]).
fn threshold_of(v: &ConditionalFormatValueObject) -> Threshold {
    let kind = match v.get_type().value_string() {
        "autoMin" | "autoMax" => "auto".to_string(),
        k => k.to_string(),
    };
    let val = v.val().to_string();
    let value = match kind.as_str() {
        "min" | "max" | "auto" => String::new(),
        "formula" => format!("={val}"),
        _ if !val.is_empty() && val.trim().parse::<f64>().is_err() => format!("={val}"),
        _ => val,
    };
    Threshold {
        kind,
        value,
        gte: v.gte(),
    }
}

/// The format a rule gives (a differential format).
fn format_of(st: &Style, css: Css) -> CondFormat {
    let mut d = CondFormat::default();
    if let Some(f) = st.font() {
        // (Each as given: turned off on purpose too, as `<b val="0"/>` takes it off the cell.)
        d.bold = (*f.font_bold() != umya_spreadsheet::Bold::default()).then(|| f.bold());
        d.italic = (*f.font_italic() != umya_spreadsheet::Italic::default()).then(|| f.italic());
        d.strike =
            (*f.font_strike() != umya_spreadsheet::Strike::default()).then(|| f.strikethrough());
        d.underline = (*f.font_underline() != umya_spreadsheet::Underline::default())
            .then(|| f.font_underline().val().value_string().to_string());
        d.color = hex(Some(f.color()), css);
    }
    d.number_format = st.numbering_format().map(|n| n.format_code().to_string());
    // A dxf's solid fill is its background color (and its pattern type is not given).
    if let Some(p) = st.fill().and_then(|f| f.pattern_fill()) {
        let t = p.pattern_type().value_string();
        if !matches!(t, "" | "none" | "solid") {
            d.pattern = Some(t.to_string());
            d.pattern_color = hex(p.foreground_color(), css);
            d.fill = hex(p.background_color(), css);
        } else {
            d.fill = hex(p.background_color(), css).or_else(|| hex(p.foreground_color(), css));
        }
    }
    if let Some(b) = st.borders() {
        for (i, s) in [b.left(), b.right(), b.top(), b.bottom()]
            .into_iter()
            .enumerate()
        {
            let style = s.border_style();
            if !style.is_empty() && style != "none" {
                d.sides[i] = Some((style.to_string(), hex(s.color().as_ref(), css)));
            }
        }
    }
    d
}

/// A formula of a rule as the edits give a value (a number as it is, else with `=`).
fn value_of(f: &str) -> String {
    let f = f.trim();
    if f.parse::<f64>().is_ok() {
        f.to_string()
    } else {
        format!("={f}")
    }
}

/// A rule as umya-spreadsheet reads it, `x14` of Excel 2010 (in the sheet's `extLst`).
fn read_rule(r: &ConditionalFormattingRule, x14: bool, css: Css) -> CondRule {
    let kind = r.get_type().value_string().to_string();
    let mut values: Vec<String> = r
        .formula_collection()
        .iter()
        .map(|f| f.text().trim().to_string())
        .collect();
    if values.is_empty()
        && let Some(f) = r.formula()
    {
        let s = f.text();
        if !s.trim().is_empty() {
            values.push(s.trim().to_string());
        }
    }
    let mut rule = CondRule {
        operator: if kind == "cellIs" {
            r.operator().value_string().to_string()
        } else {
            String::new()
        },
        period: if kind == "timePeriod" {
            r.time_period().value_string().to_string()
        } else {
            String::new()
        },
        kind,
        values: values.iter().map(|f| value_of(f)).collect(),
        stop: r.stop_if_true(),
        text: r.text().to_string(),
        rank: match r.rank() {
            0 => 10,
            n => n,
        },
        percent: r.percent(),
        bottom: r.bottom(),
        below: !r.above_average(),
        equal: r.equal_average(),
        std_dev: r.std_dev().max(0) as u32,
        format: r.style().map(|st| Box::new(format_of(st, css))),
        ..CondRule::default()
    };
    if let Some(cs) = r.color_scale() {
        rule.thresholds = cs.cfvo_collection().iter().map(threshold_of).collect();
        rule.colors = cs
            .color_collection()
            .iter()
            .filter_map(|c| hex(Some(c), css))
            .collect();
    }
    if let Some(db) = r.data_bar() {
        rule.thresholds = db.cfvo_collection().iter().map(threshold_of).collect();
        rule.bar_only = !db.show_value();
        rule.colors = hex(db.color_collection().first(), css)
            .or_else(|| hex(db.fill_color(), css))
            .into_iter()
            .collect();
        rule.bar_lengths = (db.min_length(), db.max_length());
        rule.solid = !db.gradient();
        rule.bar_border = if x14 && db.border() {
            hex(db.border_color(), css)
        } else {
            None
        };
        rule.negative_fill = hex(db.negative_fill_color(), css).unwrap_or_default();
        rule.negative_border = hex(db.negative_border_color(), css).unwrap_or_default();
        rule.negative_fill_same = db.negative_bar_color_same_as_positive();
        rule.negative_border_same = db.negative_bar_border_color_same_as_positive();
        rule.axis = db.axis_position().to_string();
        rule.axis_color = hex(db.axis_color(), css).unwrap_or_default();
        rule.direction = db.direction().to_string();
        rule.bar_2010 = x14;
    }
    if let Some(is) = r.icon_set() {
        rule.thresholds = is.cfvo_collection().iter().map(threshold_of).collect();
        rule.icon_only = !is.show_value();
        rule.icons = is.icon_set().to_string();
        rule.reverse = is.reverse();
        if is.custom() {
            rule.custom_icons = is
                .cf_icon_collection()
                .iter()
                .map(|i| (i.icon_set().to_string(), i.icon_id() as usize))
                .collect();
        }
    }
    rule
}

/// A rule of the sheet with its half of Excel 2010: a data bar's look and values from there
/// (its color too, if the half has one).
fn with_half(mut rule: CondRule, half: &ConditionalFormattingRule, css: Css) -> CondRule {
    if half.data_bar().is_none() {
        return rule;
    }
    let more = read_rule(half, true, css);
    if !more.colors.is_empty() {
        rule.colors = more.colors;
    }
    rule.thresholds = more.thresholds;
    rule.bar_lengths = more.bar_lengths;
    rule.solid = more.solid;
    rule.bar_border = more.bar_border;
    rule.negative_fill = more.negative_fill;
    rule.negative_border = more.negative_border;
    rule.negative_fill_same = more.negative_fill_same;
    rule.negative_border_same = more.negative_border_same;
    rule.axis = more.axis;
    rule.axis_color = more.axis_color;
    rule.direction = more.direction;
    rule.bar_2010 = true;
    rule
}

/// The rules of a sheet (the Excel 2010 ones too), in priority order.
fn sheet_rules(ws: &Worksheet, css: Css) -> Vec<Placed> {
    fn list(
        cfs: &[umya_spreadsheet::ConditionalFormatting],
    ) -> Vec<(&ConditionalFormattingRule, Vec<RangeRef>)> {
        let mut out = Vec::new();
        for cf in cfs {
            let rs = ranges(&cf.sequence_of_references().sqref());
            for r in cf.conditional_collection() {
                out.push((r, rs.clone()));
            }
        }
        out
    }
    let main = list(ws.conditional_formatting_collection());
    let ext = list(ws.conditional_formatting_2010_collection());
    let halves = join_halves(
        &main
            .iter()
            .map(|(r, _)| Some(r.ext_id()))
            .collect::<Vec<_>>(),
        &ext.iter().map(|(x, _)| Some(x.id())).collect::<Vec<_>>(),
    );
    let place = |r: &ConditionalFormattingRule, rule: CondRule, ranges: Vec<RangeRef>| Placed {
        rule,
        ranges,
        priority: match r.priority() {
            0 => i32::MAX,
            p => p,
        },
    };
    let mut rules = Vec::new();
    for ((r, rs), half) in main.iter().zip(&halves) {
        let mut rule = read_rule(r, false, css);
        if let Some(i) = half {
            rule = with_half(rule, ext[*i].0, css);
        }
        rules.push(place(r, rule, rs.clone()));
    }
    let taken: std::collections::HashSet<usize> = halves.iter().flatten().copied().collect();
    for (i, (x, rs)) in ext.iter().enumerate() {
        if !taken.contains(&i) {
            rules.push(place(x, read_rule(x, true, css), rs.clone()));
        }
    }
    rules.retain(|r| !r.ranges.is_empty());
    rules.sort_by_key(|r| r.priority);
    rules
}

fn num(v: &Value) -> Option<f64> {
    match v {
        Value::Number(n) => Some(*n),
        _ => None,
    }
}

fn truthy(v: &Value) -> bool {
    match v {
        Value::Bool(b) => *b,
        Value::Number(n) => *n != 0.0,
        Value::Text(s) => s.eq_ignore_ascii_case("true"),
        _ => false,
    }
}

/// Excel's comparison of a cell's value with an operand: numbers below text below booleans,
/// text without case; an empty cell is 0 or "".
fn cmp(a: &Value, b: &Value) -> Option<std::cmp::Ordering> {
    use Value::*;
    let rank = |v: &Value| match v {
        Number(_) => 0,
        Text(_) => 1,
        Bool(_) => 2,
        _ => 3,
    };
    match (a, b) {
        (Error(_), _) | (_, Error(_)) | (Array(_), _) | (_, Array(_)) => None,
        (Empty, Empty) => Some(std::cmp::Ordering::Equal),
        (Empty, Number(_)) => cmp(&Number(0.0), b),
        (Empty, Text(_)) => cmp(&Value::Text("".into()), b),
        (Empty, Bool(_)) => cmp(&Bool(false), b),
        (_, Empty) => cmp(b, a).map(|o| o.reverse()),
        (Number(x), Number(y)) => x.partial_cmp(y),
        (Text(x), Text(y)) => Some(x.to_lowercase().cmp(&y.to_lowercase())),
        (Bool(x), Bool(y)) => Some(x.cmp(y)),
        _ => Some(rank(a).cmp(&rank(b))),
    }
}

/// PERCENTILE.INC of sorted values.
fn percentile(sorted: &[f64], p: f64) -> f64 {
    if sorted.is_empty() {
        return 0.0;
    }
    let k = p.clamp(0.0, 1.0) * (sorted.len() - 1) as f64;
    let i = k.floor() as usize;
    let f = k - i as f64;
    if i + 1 < sorted.len() {
        sorted[i] + f * (sorted[i + 1] - sorted[i])
    } else {
        sorted[i]
    }
}

fn rgb(css: &str) -> Option<(f64, f64, f64)> {
    let h = css.trim_start_matches('#');
    if h.len() != 6 {
        return None;
    }
    let p = |i: usize| u8::from_str_radix(&h[i..i + 2], 16).ok().map(f64::from);
    Some((p(0)?, p(2)?, p(4)?))
}

/// a and b mixed: t = 0 is a, 1 is b.
pub fn mix(a: &str, b: &str, t: f64) -> String {
    match (rgb(a), rgb(b)) {
        (Some(x), Some(y)) => {
            let c = |p: f64, q: f64| (p + (q - p) * t).round().clamp(0.0, 255.0) as u8;
            format!("#{:02X}{:02X}{:02X}", c(x.0, y.0), c(x.1, y.1), c(x.2, y.2))
        }
        _ => a.to_string(),
    }
}

/// Whether the date `d` (days since 1970-01-01) is in the period `period` of today's `t`.
fn in_period(d: i64, t: i64, period: &str) -> bool {
    use gridcraft_core::date::civil_from_days;
    // Weeks start on Sunday (1970-01-01 was a Thursday).
    let week = |x: i64| x - (x + 4).rem_euclid(7);
    let month = |x: i64, add: i32| {
        let (y, m, _) = civil_from_days(x);
        let n = y * 12 + m as i32 - 1 + add;
        (n.div_euclid(12), n.rem_euclid(12) as u32 + 1)
    };
    let (dy, dm, _) = civil_from_days(d);
    match period {
        "today" => d == t,
        "yesterday" => d == t - 1,
        "tomorrow" => d == t + 1,
        "last7Days" => (t - 6..=t).contains(&d),
        "thisWeek" => week(d) == week(t),
        "lastWeek" => week(d) == week(t) - 7,
        "nextWeek" => week(d) == week(t) + 7,
        "thisMonth" => (dy, dm) == month(t, 0),
        "lastMonth" => (dy, dm) == month(t, -1),
        "nextMonth" => (dy, dm) == month(t, 1),
        _ => false,
    }
}

enum Eff {
    Dxf,
    Fill(String),
    Bar(Bar),
    Icon(Option<(String, usize)>),
}

impl Book {
    /// What the conditional formats of sheet `si` give its cells within `shown`. `css` turns a
    /// color into #RRGGBB.
    /// Whether the sheet `si` has conditional formats.
    pub fn has_conditional_formats(&self, si: usize) -> bool {
        self.file
            .sheet(si)
            .is_ok_and(|ws| !sheet_rules(ws, &|_| None).is_empty())
    }

    /// The formulas of the conditional formats of sheet `si` (their values, their thresholds),
    /// as the file has them.
    pub(super) fn cond_formulas(&self, si: usize) -> Vec<String> {
        let Ok(ws) = self.file.sheet(si) else {
            return Vec::new();
        };
        sheet_rules(ws, &|_| None)
            .into_iter()
            .flat_map(|p| {
                let thresholds = p.rule.thresholds.into_iter().map(|t| t.value);
                p.rule.values.into_iter().chain(thresholds)
            })
            .filter(|f| !f.trim().is_empty())
            .collect()
    }

    pub(super) fn cond_effects(
        &mut self,
        si: usize,
        shown: RangeRef,
        css: &dyn Fn(&Color) -> Option<String>,
    ) -> HashMap<(u32, u32), CondFx> {
        let mut out: HashMap<(u32, u32), CondFx> = HashMap::new();
        let rules = match self.file.sheet(si) {
            Ok(ws) => sheet_rules(ws, css),
            Err(_) => return out,
        };
        if rules.is_empty() {
            return out;
        }
        let used = self
            .used_range(si)
            .unwrap_or(RangeRef::cell(CellRef::new(0, 0)));
        let mut values: HashMap<CellRef, Value> = HashMap::new();
        for placed in &rules {
            let rule = &placed.rule;
            // The cells of the rule, clipped to the used part of the sheet (and to 200,000).
            let mut cells: Vec<CellRef> = Vec::new();
            let mut seen = std::collections::HashSet::new();
            for range in &placed.ranges {
                let Some(clip) = range.intersection(&used) else {
                    continue;
                };
                for at in clip.iter() {
                    if cells.len() >= 200_000 {
                        break;
                    }
                    if seen.insert(at) {
                        cells.push(at);
                    }
                }
            }
            if cells.is_empty() {
                continue;
            }
            let vals: Vec<Value> = cells
                .iter()
                .map(|at| {
                    values
                        .entry(*at)
                        .or_insert_with(|| self.value(si, *at).scalar())
                        .clone()
                })
                .collect();
            let mut nums: Vec<f64> = vals.iter().filter_map(num).collect();
            nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal));
            let base = placed.ranges[0].start;
            for (at, eff) in self.hits(si, rule, &cells, &vals, &nums, base) {
                let fx = out.entry((at.row, at.col)).or_default();
                if fx.stopped {
                    continue;
                }
                match eff {
                    Eff::Dxf => {
                        if let Some(d) = &rule.format {
                            add_dxf(fx, d);
                        }
                    }
                    Eff::Fill(c) => {
                        if fx.fill.is_none() && fx.pattern.is_none() {
                            fx.fill = Some(c);
                        }
                    }
                    // (A bar and an icon together, as Excel draws them: the icon over the bar,
                    // both over a color scale's fill; of each, the first rule's.)
                    Eff::Bar(bar) => {
                        if fx.bar.is_none() {
                            fx.bar = Some(bar);
                            fx.hide_value |= rule.bar_only;
                        }
                    }
                    Eff::Icon(i) => {
                        if fx.icon.is_none() {
                            fx.icon = i;
                            fx.hide_value |= rule.icon_only;
                        }
                    }
                }
                if rule.stop {
                    fx.stopped = true;
                }
            }
        }
        out.retain(|(r, c), f| {
            shown.contains(CellRef::new(*r, *c))
                && *f
                    != CondFx {
                        stopped: f.stopped,
                        ..Default::default()
                    }
        });
        out
    }

    /// A format of the cells of `r` as they are shown (`Range.DisplayFormat`): what the
    /// conditional formats give them, over their own formats (`format_of`). None when the cells
    /// differ. The conditional formats give the font's color, bold, italic, strikethrough and
    /// underline, the fill and the number format; the other properties are the cells' own.
    /// `numberformat` is only the conditional formats' (None where a cell has none).
    pub fn display_format_of(&mut self, si: usize, r: RangeRef, prop: &str) -> Result<Option<Val>> {
        self.check_sheet(si)?;
        let theme = self.file.theme().clone();
        let fx = self.cond_effects(si, r, &|c| super::view::css_color(c, &theme));
        if prop == "numberformat" {
            // Only where every cell has one (the cells' own number formats are read elsewhere).
            let mut codes = r
                .iter()
                .take(100_000)
                .map(|at| fx.get(&(at.row, at.col)).and_then(|f| f.num_fmt.clone()));
            let first = codes.next().flatten();
            return Ok(first
                .filter(|c| codes.all(|x| x.as_ref() == Some(c)))
                .map(Val::Text));
        }
        if fx.is_empty() {
            return self.format_of(si, r, prop);
        }
        let mut first: Option<Val> = None;
        for at in r.iter().take(100_000) {
            let v = match fx.get(&(at.row, at.col)).and_then(|f| shown_prop(f, prop)) {
                Some(v) => v,
                None => match self.format_of(si, RangeRef::cell(at), prop)? {
                    Some(v) => v,
                    None => return Ok(None),
                },
            };
            match &first {
                None => first = Some(v),
                Some(f) if *f != v => return Ok(None),
                _ => {}
            }
        }
        Ok(first)
    }

    /// A threshold's value among the numbers of a rule (sorted); `least`: the first of a bar's
    /// (its "自動": the least or 0, else the greatest or 0).
    fn threshold(&mut self, si: usize, v: &Threshold, least: bool, nums: &[f64]) -> Option<f64> {
        let (min, max) = (*nums.first()?, *nums.last()?);
        let mut given = || -> Option<f64> {
            let f = v.value.trim();
            let f = f.strip_prefix('=').unwrap_or(f);
            f.parse::<f64>()
                .ok()
                .or_else(|| num(&self.evaluate(si, f).scalar()))
        };
        Some(match v.kind.as_str() {
            "min" => min,
            "max" => max,
            "auto" if least => min.min(0.0),
            "auto" => max.max(0.0),
            "percent" => min + given()? / 100.0 * (max - min),
            "percentile" => percentile(nums, given()? / 100.0),
            _ => given()?,
        })
    }

    #[allow(clippy::too_many_arguments)]
    fn hits(
        &mut self,
        si: usize,
        rule: &CondRule,
        cells: &[CellRef],
        vals: &[Value],
        nums: &[f64],
        base: CellRef,
    ) -> Vec<(CellRef, Eff)> {
        let mut out = Vec::new();
        match rule.kind.as_str() {
            "colorScale" => {
                let th: Option<Vec<f64>> = rule
                    .thresholds
                    .iter()
                    .map(|v| self.threshold(si, v, false, nums))
                    .collect();
                let colors: Vec<String> = rule.colors.iter().map(|c| format!("#{c}")).collect();
                let Some(th) = th else { return out };
                if th.len() < 2 || colors.len() != th.len() {
                    return out;
                }
                let k = th.len() - 1;
                for (at, v) in cells.iter().zip(vals) {
                    let Some(x) = num(v) else { continue };
                    let c = if x <= th[0] {
                        colors[0].clone()
                    } else if x >= th[k] {
                        colors[k].clone()
                    } else {
                        let i = (0..k).find(|&i| x <= th[i + 1]).unwrap_or(k - 1);
                        let span = th[i + 1] - th[i];
                        let t = if span > 0.0 { (x - th[i]) / span } else { 0.0 };
                        mix(&colors[i], &colors[i + 1], t)
                    };
                    out.push((*at, Eff::Fill(c)));
                }
            }
            "dataBar" => {
                let lo = rule
                    .thresholds
                    .first()
                    .and_then(|v| self.threshold(si, v, true, nums));
                let hi = rule
                    .thresholds
                    .get(1)
                    .and_then(|v| self.threshold(si, v, false, nums));
                let (Some(lo), Some(hi)) = (lo, hi) else {
                    return out;
                };
                let css = |c: &str| (!c.is_empty()).then(|| format!("#{c}"));
                let fill = rule
                    .colors
                    .first()
                    .and_then(|c| css(c))
                    .unwrap_or_else(|| "#638EC6".into());
                let neg_fill = if rule.negative_fill_same {
                    fill.clone()
                } else {
                    css(&rule.negative_fill).unwrap_or_else(|| "#FF0000".into())
                };
                let border = rule.bar_border.as_deref().and_then(css);
                let neg_border = if rule.negative_border_same {
                    border.clone()
                } else {
                    css(&rule.negative_border).or(border.clone())
                };
                let (min_l, max_l) = (
                    f64::from(rule.bar_lengths.0.unwrap_or(10)) / 100.0,
                    f64::from(rule.bar_lengths.1.unwrap_or(90)) / 100.0,
                );
                let axis_color = css(&rule.axis_color);
                let axis = match rule.axis.as_str() {
                    "" => "automatic",
                    a => a,
                };
                let gradient = !rule.solid;
                for (at, v) in cells.iter().zip(vals) {
                    let Some(x) = num(v) else { continue };
                    let mut bar =
                        if rule.bar_2010 && axis != "none" && (lo < 0.0 || axis == "middle") {
                            // Bars grow both ways from the axis.
                            let (a, neg, pos) = if axis == "middle" {
                                let m = lo.abs().max(hi.abs());
                                (0.5, m, m)
                            } else {
                                let (n, p) = (-lo.min(0.0), hi.max(0.0));
                                (if n + p > 0.0 { n / (n + p) } else { 0.5 }, n, p)
                            };
                            let x = x.clamp(lo.min(0.0), hi.max(0.0));
                            if x >= 0.0 {
                                let len = if pos > 0.0 {
                                    (1.0 - a) * (x / pos)
                                } else {
                                    0.0
                                };
                                Bar {
                                    start: a,
                                    len,
                                    fill: fill.clone(),
                                    border: border.clone(),
                                    gradient,
                                    leftward: false,
                                    axis: Some(a),
                                    axis_color: axis_color.clone(),
                                }
                            } else {
                                let len = if neg > 0.0 { a * (-x / neg) } else { 0.0 };
                                Bar {
                                    start: a - len,
                                    len,
                                    fill: neg_fill.clone(),
                                    border: neg_border.clone(),
                                    gradient,
                                    leftward: true,
                                    axis: Some(a),
                                    axis_color: axis_color.clone(),
                                }
                            }
                        } else {
                            let t = if hi > lo {
                                ((x - lo) / (hi - lo)).clamp(0.0, 1.0)
                            } else {
                                0.0
                            };
                            // (Without an axis, a negative value's bar the same way, in its colors.)
                            let negative = rule.bar_2010 && x < 0.0;
                            Bar {
                                start: 0.0,
                                len: min_l + t * (max_l - min_l),
                                fill: if negative { &neg_fill } else { &fill }.clone(),
                                border: if negative { &neg_border } else { &border }.clone(),
                                gradient,
                                leftward: false,
                                axis: None,
                                axis_color: None,
                            }
                        };
                    if rule.direction == "rightToLeft" {
                        bar.start = 1.0 - bar.start - bar.len;
                        bar.leftward = !bar.leftward;
                        bar.axis = bar.axis.map(|a| 1.0 - a);
                    }
                    out.push((*at, Eff::Bar(bar)));
                }
            }
            "iconSet" => {
                let th: Vec<Option<f64>> = rule
                    .thresholds
                    .iter()
                    .map(|v| self.threshold(si, v, false, nums))
                    .collect();
                let n = th.len();
                if n == 0 {
                    return out;
                }
                for (at, v) in cells.iter().zip(vals) {
                    let Some(x) = num(v) else { continue };
                    let mut idx = 0;
                    for i in (1..n).rev() {
                        if let Some(t) = th[i]
                            && (if rule.thresholds[i].gte {
                                x >= t
                            } else {
                                x > t
                            })
                        {
                            idx = i;
                            break;
                        }
                    }
                    if rule.reverse {
                        idx = n - 1 - idx;
                    }
                    let icon = match rule.custom_icons.get(idx) {
                        Some((set, _)) if set == "NoIcons" => None,
                        Some((set, i)) => Some((set.clone(), *i)),
                        None if rule.icons == "NoIcons" => None,
                        None => Some((rule.icons.clone(), idx)),
                    };
                    out.push((*at, Eff::Icon(icon)));
                }
            }
            _ => {
                // The rules that give the format of the rule.
                let formulas: Vec<Option<Expr>> = rule
                    .values
                    .iter()
                    .map(|f| {
                        gridcraft_formula::parse(&fmla::from_file(f.trim_start_matches('='))).ok()
                    })
                    .collect();
                let avg = if nums.is_empty() {
                    0.0
                } else {
                    nums.iter().sum::<f64>() / nums.len() as f64
                };
                let sd = if nums.len() > 1 {
                    (nums.iter().map(|x| (x - avg).powi(2)).sum::<f64>() / (nums.len() - 1) as f64)
                        .sqrt()
                } else {
                    0.0
                };
                let cut = (rule.kind == "top10" && !nums.is_empty()).then(|| {
                    let k = if rule.percent {
                        ((nums.len() as f64 * rule.rank as f64 / 100.0).floor() as usize).max(1)
                    } else {
                        rule.rank.max(1) as usize
                    };
                    let k = k.min(nums.len());
                    if rule.bottom {
                        nums[k - 1]
                    } else {
                        nums[nums.len() - k]
                    }
                });
                let key = |v: &Value| match v {
                    Value::Number(n) => Some(format!("n{n}")),
                    Value::Text(s) if !s.is_empty() => Some(format!("s{}", s.to_lowercase())),
                    Value::Bool(b) => Some(format!("b{b}")),
                    _ => None,
                };
                let mut counts: HashMap<String, usize> = HashMap::new();
                if matches!(rule.kind.as_str(), "duplicateValues" | "uniqueValues") {
                    for v in vals {
                        if let Some(k) = key(v) {
                            *counts.entry(k).or_default() += 1;
                        }
                    }
                }
                let needle = rule.text.to_lowercase();
                let today = (gridcraft_calc::now_serial().floor() as i64) - 25569;
                let date1904 = self.date_system == DateSystem::D1904;
                for (at, v) in cells.iter().zip(vals) {
                    let mut operand = |i: usize| -> Value {
                        match formulas.get(i) {
                            Some(Some(e)) => {
                                let dr = at.row as i64 - base.row as i64;
                                let dc = at.col as i64 - base.col as i64;
                                let e = gridcraft_formula::adjust::shift_relative_wrapping(
                                    e.clone(),
                                    dr,
                                    dc,
                                );
                                self.flush();
                                self.evaluate_expr(si, *at, &e).scalar()
                            }
                            _ => Value::Error(CellError::Value),
                        }
                    };
                    let text = || match v {
                        Value::Empty | Value::Error(_) => String::new(),
                        other => other.display().to_lowercase(),
                    };
                    let blank = matches!(v, Value::Empty)
                        || matches!(v, Value::Text(s) if s.trim().is_empty());
                    let hit = match rule.kind.as_str() {
                        "cellIs" => {
                            use std::cmp::Ordering::*;
                            let a = operand(0);
                            let o = cmp(v, &a);
                            match rule.operator.as_str() {
                                "lessThan" => o == Some(Less),
                                "lessThanOrEqual" => matches!(o, Some(Less | Equal)),
                                "equal" => o == Some(Equal),
                                "notEqual" => o.is_some_and(|o| o != Equal),
                                "greaterThanOrEqual" => matches!(o, Some(Greater | Equal)),
                                "greaterThan" => o == Some(Greater),
                                "between" | "notBetween" => {
                                    let z = operand(1);
                                    // The two bounds in either order.
                                    let (lo, hi) = if cmp(&a, &z) == Some(Greater) {
                                        (z, a)
                                    } else {
                                        (a, z)
                                    };
                                    let inside = matches!(cmp(v, &lo), Some(Greater | Equal))
                                        && matches!(cmp(v, &hi), Some(Less | Equal));
                                    if rule.operator == "between" {
                                        inside
                                    } else {
                                        cmp(v, &lo).is_some() && !inside
                                    }
                                }
                                _ => false,
                            }
                        }
                        "expression" => truthy(&operand(0)),
                        "containsText" => text().contains(&needle),
                        "notContainsText" => !text().contains(&needle),
                        "beginsWith" => text().starts_with(&needle),
                        "endsWith" => text().ends_with(&needle),
                        "containsBlanks" => blank,
                        "notContainsBlanks" => !blank,
                        "containsErrors" => matches!(v, Value::Error(_)),
                        "notContainsErrors" => !matches!(v, Value::Error(_)),
                        "top10" => match (num(v), cut) {
                            (Some(x), Some(k)) => {
                                if rule.bottom {
                                    x <= k
                                } else {
                                    x >= k
                                }
                            }
                            _ => false,
                        },
                        "aboveAverage" => match num(v) {
                            Some(x) if !nums.is_empty() => {
                                let d = rule.std_dev as f64 * sd;
                                match (!rule.below, rule.equal) {
                                    (true, false) => x > avg + d,
                                    (true, true) => x >= avg + d,
                                    (false, false) => x < avg - d,
                                    (false, true) => x <= avg - d,
                                }
                            }
                            _ => false,
                        },
                        "duplicateValues" => {
                            key(v).is_some_and(|k| counts.get(&k).copied().unwrap_or(0) > 1)
                        }
                        "uniqueValues" => {
                            key(v).is_some_and(|k| counts.get(&k).copied().unwrap_or(0) == 1)
                        }
                        "timePeriod" => num(v).is_some_and(|x| {
                            // Days since 1970-01-01 (serial 25569 in the 1900 system).
                            let d = x.floor() as i64 + if date1904 { 1462 } else { 0 } - 25569;
                            in_period(d, today, &rule.period)
                        }),
                        _ => false,
                    };
                    if hit {
                        out.push((*at, Eff::Dxf));
                    }
                }
            }
        }
        out
    }
}

fn add_dxf(fx: &mut CondFx, d: &CondFormat) {
    let css = |c: &String| format!("#{c}");
    if fx.fill.is_none() && fx.pattern.is_none() {
        match &d.pattern {
            Some(t) => {
                fx.pattern = Some((
                    t.clone(),
                    d.pattern_color.as_ref().map(css),
                    d.fill.as_ref().map(css),
                ))
            }
            None => fx.fill = d.fill.as_ref().map(css),
        }
    }
    if fx.color.is_none() {
        fx.color = d.color.as_ref().map(css);
    }
    fx.bold = fx.bold.or(d.bold);
    fx.italic = fx.italic.or(d.italic);
    fx.strike = fx.strike.or(d.strike);
    fx.underline = fx.underline.or(d.underline.as_ref().map(|u| u != "none"));
    if fx.num_fmt.is_none() {
        fx.num_fmt = d.number_format.clone();
    }
    for i in 0..4 {
        if fx.sides[i].is_none() {
            fx.sides[i] = d.sides[i].as_ref().map(|(style, c)| Line {
                style: style.clone(),
                color: c.as_ref().map(css),
            });
        }
    }
}

// ---- icons (as Excel 2021 / 365 draws them, 16 x 16 px)

/// The colors of Excel's icons: (fill, edge).
type Paint = (&'static str, &'static str);
const RED: Paint = ("#D65532", "#9E381C");
const YELLOW: Paint = ("#EAC282", "#A4802B");
const GREEN: Paint = ("#68A490", "#326F5B");
const GRAY: Paint = ("#808080", "#646262");
const DARK: Paint = ("#505050", "#343434");
/// Of "赤から黒".
const LIGHT: Paint = ("#B1B1B1", "#787878");
const PINK: Paint = ("#EDB2A3", "#C98E80");
const RED_2: Paint = ("#D86344", "#B14629");
/// The parts of the ratings and boxes, on and off.
const BLUE: Paint = ("#4A7DB1", "#335F8C");
const OFF: Paint = ("#B3B3B3", "#727272");

/// A shape (`d`) filled, with its edge.
fn shape(d: &str, (fill, edge): Paint) -> String {
    format!(
        "<path d=\"{d}\" fill=\"{fill}\" stroke=\"{edge}\" stroke-width=\"1\" stroke-linejoin=\"round\"/>"
    )
}

/// An arrow pointing `deg` from up, 13 x 16 px (a slanted one larger, with a shorter shaft: it
/// fills the corners of the box).
fn arrow(deg: i32, paint: Paint) -> String {
    let (fill, edge) = paint;
    let (scale, tail) = if deg % 90 == 0 {
        ("", "15.5")
    } else {
        (" translate(8 8) scale(1.1) translate(-8 -8)", "14")
    };
    format!(
        "<path transform=\"rotate({deg} 8 8){scale}\" d=\"M8 .5L14.5 7.5H11V{tail}H5V7.5H1.5Z\" fill=\"{fill}\" stroke=\"{edge}\" stroke-width=\"1\" stroke-linejoin=\"miter\"/>"
    )
}

fn circle((fill, edge): Paint) -> String {
    format!(
        "<circle cx=\"8\" cy=\"8\" r=\"7\" fill=\"{fill}\" stroke=\"{edge}\" stroke-width=\".8\"/>"
    )
}

/// A flag on its pole.
fn flag(paint: Paint) -> String {
    format!(
        "<path d=\"M3.5 1V15.5\" stroke=\"#727272\" stroke-width=\"1.6\"/>{}",
        shape("M4.5 1.5L14 5.75L4.5 10Z", paint)
    )
}

/// A traffic light in its black box.
fn lamp((fill, edge): Paint) -> String {
    format!(
        "<rect x=\".5\" y=\".5\" width=\"15\" height=\"15\" rx=\"3\" fill=\"#505050\" stroke=\"#303030\" stroke-width=\"1\"/><circle cx=\"8\" cy=\"8\" r=\"5\" fill=\"{fill}\" stroke=\"{edge}\" stroke-width=\".6\"/>"
    )
}

/// ✖, !, ✔ (`kind` 'x', '!', 'v'): in white on a circle, or of the color with its edge.
fn mark(kind: char, paint: Paint, circled: bool) -> String {
    let (fill, edge) = paint;
    if circled {
        let body = match kind {
            'v' => "<path d=\"M4.6 8.4L7 10.7L11.4 5.6\" fill=\"none\" stroke=\"#fff\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/>".to_string(),
            '!' => "<path d=\"M8 3.6V8.8\" stroke=\"#fff\" stroke-width=\"2\" stroke-linecap=\"round\"/><circle cx=\"8\" cy=\"11.9\" r=\"1.2\" fill=\"#fff\"/>".to_string(),
            _ => "<path d=\"M5.3 5.3L10.7 10.7M10.7 5.3L5.3 10.7\" stroke=\"#fff\" stroke-width=\"2\" stroke-linecap=\"round\"/>".to_string(),
        };
        return format!("{}{body}", circle(paint));
    }
    // A thick line with its edge: the edge drawn under, wider.
    let line = |d: &str, cap: &str| {
        format!(
            "<path d=\"{d}\" fill=\"none\" stroke=\"{edge}\" stroke-width=\"4.4\" stroke-linecap=\"{cap}\" stroke-linejoin=\"miter\"/><path d=\"{d}\" fill=\"none\" stroke=\"{fill}\" stroke-width=\"2.6\" stroke-linecap=\"{cap}\" stroke-linejoin=\"miter\"/>"
        )
    };
    match kind {
        'v' => line("M2.4 8.6L6.2 12.4L13.8 3.8", "butt"),
        '!' => format!(
            "{}{}",
            line("M8 1.2V10.2", "butt"),
            shape("M6.3 11.8H9.7V15.2H6.3Z", paint)
        ),
        _ => line("M2.6 2.6L13.4 13.4M13.4 2.6L2.6 13.4", "butt"),
    }
}

fn bars(on: usize) -> String {
    (0..4)
        .map(|i| {
            let h = 6.0 + i as f64 * 3.0;
            let (fill, edge) = if i < on { BLUE } else { OFF };
            format!(
                "<rect x=\"{}\" y=\"{}\" width=\"3\" height=\"{h}\" fill=\"{fill}\" stroke=\"{edge}\" stroke-width=\".8\"/>",
                1.0 + i as f64 * 3.6,
                15.4 - h
            )
        })
        .collect()
}

fn quarters(q: usize) -> String {
    let c = "#505050";
    let ring =
        "<circle cx=\"8\" cy=\"8\" r=\"7\" fill=\"#fff\" stroke=\"#545454\" stroke-width=\"1\"/>";
    let fill = match q {
        0 => String::new(),
        4 => format!(
            "<circle cx=\"8\" cy=\"8\" r=\"7\" fill=\"{c}\" stroke=\"#343434\" stroke-width=\"1\"/>"
        ),
        _ => {
            let a = q as f64 * std::f64::consts::FRAC_PI_2;
            let (x, y) = (8.0 + 7.0 * a.sin(), 8.0 - 7.0 * a.cos());
            format!(
                "<path d=\"M8 8V1A7 7 0 {} 1 {x:.2} {y:.2}Z\" fill=\"{c}\"/>",
                if q > 2 { 1 } else { 0 }
            )
        }
    };
    ring.to_string() + &fill
}

/// An empty star, half filled (the left half), full.
fn star(fill: f64) -> String {
    let d = "M8 1.2L10 5.8L15 6.2L11.2 9.4L12.4 14.4L8 11.7L3.6 14.4L4.8 9.4L1 6.2L6 5.8Z";
    let empty = ("#fff", "#727272");
    match fill {
        f if f >= 1.0 => shape(d, YELLOW),
        f if f > 0.0 => {
            // (Each half with its own edge: no line down the middle.)
            let half = |fill: &str, outline: &str, (f, e): Paint| {
                format!(
                    "<path d=\"{fill}\" fill=\"{f}\"/><path d=\"{outline}\" fill=\"none\" stroke=\"{e}\" stroke-width=\"1\" stroke-linejoin=\"round\"/>"
                )
            };
            half(
                "M8 1.2L10 5.8L15 6.2L11.2 9.4L12.4 14.4L8 11.7Z",
                "M8 1.2L10 5.8L15 6.2L11.2 9.4L12.4 14.4L8 11.7",
                empty,
            ) + &half(
                "M8 1.2L8 11.7L3.6 14.4L4.8 9.4L1 6.2L6 5.8Z",
                "M8 1.2L6 5.8L1 6.2L4.8 9.4L3.6 14.4L8 11.7",
                YELLOW,
            )
        }
        _ => shape(d, empty),
    }
}

/// Four boxes, `on` of them blue: those of the bottom row first.
fn boxes(on: usize) -> String {
    [(1.0, 8.5), (8.5, 8.5), (1.0, 1.0), (8.5, 1.0)]
        .iter()
        .enumerate()
        .map(|(i, (x, y))| {
            let (fill, edge) = if i < on { BLUE } else { OFF };
            format!(
                "<rect x=\"{x}\" y=\"{y}\" width=\"6.5\" height=\"6.5\" rx=\"1\" fill=\"{fill}\" stroke=\"{edge}\" stroke-width=\".8\"/>"
            )
        })
        .collect()
}

/// The icon of a set (its index from the lowest values) as SVG; None for an unknown set.
pub fn icon_svg(set: &str, i: usize) -> Option<String> {
    let pick = |v: &[String]| v.get(i).cloned();
    let body = match set {
        "3Arrows" => pick(&[arrow(180, RED), arrow(90, YELLOW), arrow(0, GREEN)]),
        "3ArrowsGray" => pick(&[arrow(180, GRAY), arrow(90, GRAY), arrow(0, GRAY)]),
        "4Arrows" => pick(&[
            arrow(180, RED),
            arrow(135, YELLOW),
            arrow(45, YELLOW),
            arrow(0, GREEN),
        ]),
        "4ArrowsGray" => pick(&[
            arrow(180, GRAY),
            arrow(135, GRAY),
            arrow(45, GRAY),
            arrow(0, GRAY),
        ]),
        "5Arrows" => pick(&[
            arrow(180, RED),
            arrow(135, YELLOW),
            arrow(90, YELLOW),
            arrow(45, YELLOW),
            arrow(0, GREEN),
        ]),
        "5ArrowsGray" => pick(&[
            arrow(180, GRAY),
            arrow(135, GRAY),
            arrow(90, GRAY),
            arrow(45, GRAY),
            arrow(0, GRAY),
        ]),
        "3Flags" => pick(&[flag(RED), flag(YELLOW), flag(GREEN)]),
        "3TrafficLights1" => pick(&[circle(RED), circle(YELLOW), circle(GREEN)]),
        "3TrafficLights2" => pick(&[lamp(RED), lamp(YELLOW), lamp(GREEN)]),
        "4TrafficLights" => pick(&[circle(DARK), circle(RED), circle(YELLOW), circle(GREEN)]),
        "4RedToBlack" => pick(&[circle(DARK), circle(LIGHT), circle(PINK), circle(RED_2)]),
        "3Signs" => pick(&[
            shape("M8 .9L15.1 8L8 15.1L.9 8Z", RED),
            shape("M8 1.4L15 14.6H1Z", YELLOW),
            circle(GREEN),
        ]),
        "3Symbols" => pick(&[
            mark('x', RED, true),
            mark('!', YELLOW, true),
            mark('v', GREEN, true),
        ]),
        "3Symbols2" => pick(&[
            mark('x', RED_2, false),
            mark('!', YELLOW, false),
            mark('v', GREEN, false),
        ]),
        "4Rating" => pick(&[bars(1), bars(2), bars(3), bars(4)]),
        "5Rating" => pick(&[bars(0), bars(1), bars(2), bars(3), bars(4)]),
        "5Quarters" => pick(&[
            quarters(0),
            quarters(1),
            quarters(2),
            quarters(3),
            quarters(4),
        ]),
        "3Stars" => pick(&[star(0.0), star(0.5), star(1.0)]),
        "3Triangles" => pick(&[
            shape("M.6 4H15.4L8 12.4Z", RED),
            shape("M.6 5.6H15.4V10.4H.6Z", YELLOW),
            shape("M.6 12H15.4L8 3.6Z", GREEN),
        ]),
        "5Boxes" => pick(&[boxes(0), boxes(1), boxes(2), boxes(3), boxes(4)]),
        _ => None,
    }?;
    Some(format!(
        "<svg viewBox=\"0 0 16 16\" width=\"100%\" height=\"100%\">{body}</svg>"
    ))
}

/// A format property (`font.color`, `interior.pattern`, ...) as the conditional formats give it
/// to a cell (None: they do not give it), in the values `format_of` reads.
fn shown_prop(f: &CondFx, prop: &str) -> Option<Val> {
    let colour = |s: &str| {
        u32::from_str_radix(s.trim_start_matches('#'), 16)
            .ok()
            .map(|rgb| Val::Num(super::format::bgr(rgb)))
    };
    match prop {
        "font.color" => f.color.as_deref().and_then(colour),
        "font.bold" => f.bold.map(Val::Bool),
        "font.italic" => f.italic.map(Val::Bool),
        "font.strikethrough" => f.strike.map(Val::Bool),
        // xlUnderlineStyleSingle / xlUnderlineStyleNone.
        "font.underline" => f.underline.map(|u| Val::Num(if u { 2.0 } else { -4142.0 })),
        "interior.color" => f
            .fill
            .as_deref()
            .or_else(|| {
                f.pattern
                    .as_ref()
                    .map(|p| p.2.as_deref().unwrap_or("#FFFFFF"))
            })
            .and_then(colour),
        // xlSolid, or the pattern's xlPattern.
        "interior.pattern" => {
            if f.fill.is_some() {
                Some(Val::Num(1.0))
            } else {
                None
            }
        }
        "numberformat" => f.num_fmt.clone().map(Val::Text),
        _ => None,
    }
}

impl Book {
    /// The conditional formats of sheet `si` in priority order, for `FormatConditions` of the
    /// stand-in: `[{ ranges: [[r1, c1, r2, c2]], type, operator, formulas, text, priority,
    /// stopIfTrue, rank, percent, bottom, aboveAverage, timePeriod, format: { fill, color, bold,
    /// italic, numberFormat } }]` (rows and columns from 1, colors #RRGGBB).
    pub fn conditions_of(&self, si: usize) -> Result<Json> {
        self.check_sheet(si)?;
        let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
        let theme = self.file.theme().clone();
        let css = |c: &Color| super::view::css_color(c, &theme);
        let list = sheet_rules(ws, &css)
            .into_iter()
            .map(|Placed { rule: r, ranges, priority }| {
                let mut format = serde_json::Map::new();
                if let Some(d) = &r.format {
                    if d.pattern.is_none()
                        && let Some(c) = &d.fill
                    {
                        format.insert("fill".into(), json!(format!("#{c}")));
                    }
                    if let Some(c) = &d.color {
                        format.insert("color".into(), json!(format!("#{c}")));
                    }
                    let underline = d.underline.as_ref().map(|u| u != "none");
                    for (k, v) in [("bold", d.bold), ("italic", d.italic), ("strike", d.strike), ("underline", underline)] {
                        if let Some(v) = v {
                            format.insert(k.into(), json!(v));
                        }
                    }
                    if let Some(n) = &d.number_format {
                        format.insert("numberFormat".into(), json!(n));
                    }
                }
                let formulas: Vec<&str> = r
                    .values
                    .iter()
                    .map(|v| v.strip_prefix('=').unwrap_or(v))
                    .collect();
                json!({
                    "ranges": ranges.iter().map(|x| [x.start.row + 1, x.start.col + 1, x.end.row + 1, x.end.col + 1]).collect::<Vec<_>>(),
                    "type": r.kind,
                    "operator": r.operator,
                    "formulas": formulas,
                    "text": r.text,
                    "priority": if priority == i32::MAX { 0 } else { priority },
                    "stopIfTrue": r.stop,
                    "rank": r.rank,
                    "percent": r.percent,
                    "bottom": r.bottom,
                    "aboveAverage": !r.below,
                    "timePeriod": r.period,
                    "format": format,
                })
            })
            .collect();
        Ok(Json::Array(list))
    }
}

/// `#RRGGBB` of a color of a rule, as the grid draws it; None for "自動" and the system's.
fn rgb_hash(c: Option<&Color>, css: Css) -> Option<String> {
    hex(c, css).map(|h| format!("#{}", h.to_ascii_uppercase()))
}

/// The values (`cfvo`) of a bar, a scale or an icon set as the edits give them: `{ type,
/// value, gte }`.
fn thresholds_json(list: &[ConditionalFormatValueObject]) -> Json {
    Json::Array(
        list.iter()
            .map(|v| {
                let t = threshold_of(v);
                json!({ "type": t.kind, "value": t.value, "gte": t.gte })
            })
            .collect(),
    )
}

/// A rule's format as the edits give it (`color`, `fill`, `bold`, ...).
fn format_json(d: &CondFormat) -> Json {
    let mut f = serde_json::Map::new();
    let hash = |c: &String| json!(format!("#{}", c.to_ascii_uppercase()));
    for (k, v) in [("bold", d.bold), ("italic", d.italic), ("strike", d.strike)] {
        if let Some(v) = v {
            f.insert(k.into(), json!(v));
        }
    }
    if let Some(u) = &d.underline {
        f.insert("underline".into(), json!(u));
    }
    if let Some(c) = &d.color {
        f.insert("color".into(), hash(c));
    }
    if let Some(n) = &d.number_format {
        f.insert("numberFormat".into(), json!(n));
    }
    if let Some(p) = &d.pattern {
        f.insert("pattern".into(), json!(p));
        if let Some(c) = &d.pattern_color {
            f.insert("patternColor".into(), hash(c));
        }
    }
    if let Some(c) = &d.fill {
        f.insert("fill".into(), hash(c));
    }
    let mut sides = serde_json::Map::new();
    for (name, side) in crate::patch::COND_SIDES.iter().zip(&d.sides) {
        if let Some((style, color)) = side {
            let mut line = json!({ "style": style });
            if let Some(c) = color {
                line["color"] = hash(c);
            }
            sides.insert((*name).into(), line);
        }
    }
    if !sides.is_empty() {
        f.insert("borders".into(), Json::Object(sides));
    }
    Json::Object(f)
}

/// A rule as the grid's dialog lists and edits it (`id`: `m<n>` the n-th rule of the sheet,
/// `x<n>` the n-th of Excel 2010's): its settings as a `conditional` edit gives them, `range`,
/// `format`, `stop`, and whether the dialog can edit it (`editable`). `half`: its half of Excel
/// 2010 (a data bar's look).
fn describe(
    id: &str,
    range: &str,
    r: &ConditionalFormattingRule,
    half: Option<&ConditionalFormattingRule>,
    css: Css,
) -> Json {
    use crate::rules::{COND_KINDS, X14_ICONS};
    let kind = r.get_type().value_string().to_string();
    let ext = id.starts_with('x');
    let mut j = json!({ "id": id, "type": kind, "range": range, "stop": r.stop_if_true() });
    let mut formulas: Vec<String> = r
        .formula_collection()
        .iter()
        .map(|f| f.text().trim().to_string())
        .collect();
    if formulas.is_empty()
        && let Some(f) = r.formula()
        && !f.text().trim().is_empty()
    {
        formulas.push(f.text().trim().to_string());
    }
    match kind.as_str() {
        "cellIs" => {
            j["operator"] = json!(r.operator().value_string());
            j["values"] = json!(formulas.iter().map(|f| value_of(f)).collect::<Vec<_>>());
        }
        "expression" => {
            j["formula"] = json!(
                formulas
                    .first()
                    .map(|f| format!("={f}"))
                    .unwrap_or_default()
            )
        }
        "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
            j["text"] = json!(r.text())
        }
        "top10" => {
            j["rank"] = json!(match r.rank() {
                0 => 10,
                n => n,
            });
            j["bottom"] = json!(r.bottom());
            j["percent"] = json!(r.percent());
        }
        "aboveAverage" => {
            j["below"] = json!(!r.above_average());
            j["equal"] = json!(r.equal_average());
            j["stdDev"] = json!(r.std_dev().max(0));
        }
        "timePeriod" => j["period"] = json!(r.time_period().value_string()),
        "dataBar" => {
            let bar = r.data_bar();
            let color = bar.and_then(|b| {
                rgb_hash(b.color_collection().first(), css)
                    .or_else(|| rgb_hash(b.fill_color(), css))
            });
            j["colors"] = json!(color.iter().collect::<Vec<_>>());
            if let Some(b) = bar {
                j["thresholds"] = thresholds_json(b.cfvo_collection());
                j["barOnly"] = json!(!b.show_value());
            }
            // Its look, as its half has it (Excel 2007's: a gradient without a border, the
            // defaults of the rest); the values too (自動 there).
            j["solid"] = json!(false);
            j["barBorder"] = json!(false);
            j["direction"] = json!("context");
            j["negativeFill"] = json!("#FF0000");
            j["negativeFillSame"] = json!(false);
            j["negativeBorder"] = json!("#FF0000");
            j["negativeBorderSame"] = json!(false);
            j["axis"] = json!("automatic");
            j["axisColor"] = json!("#000000");
            if let Some(b) = half.and_then(|h| h.data_bar()) {
                j["solid"] = json!(!b.gradient());
                if b.border() {
                    j["barBorder"] = json!(rgb_hash(b.border_color(), css).or(color.clone()));
                }
                if !b.direction().is_empty() {
                    j["direction"] = json!(b.direction());
                }
                j["negativeFillSame"] = json!(b.negative_bar_color_same_as_positive());
                j["negativeBorderSame"] = json!(b.negative_bar_border_color_same_as_positive());
                for (key, c) in [
                    ("negativeFill", b.negative_fill_color()),
                    ("negativeBorder", b.negative_border_color()),
                    ("axisColor", b.axis_color()),
                ] {
                    if let Some(c) = rgb_hash(c, css) {
                        j[key] = json!(c);
                    }
                }
                if !b.axis_position().is_empty() {
                    j["axis"] = json!(b.axis_position());
                }
                if b.cfvo_collection().len() == 2 {
                    j["thresholds"] = thresholds_json(b.cfvo_collection());
                }
            }
        }
        "colorScale" => {
            if let Some(cs) = r.color_scale() {
                j["thresholds"] = thresholds_json(cs.cfvo_collection());
                j["colors"] = json!(
                    cs.color_collection()
                        .iter()
                        .map(|c| rgb_hash(Some(c), css).unwrap_or_else(|| "#FFFFFF".into()))
                        .collect::<Vec<_>>()
                );
            }
        }
        "iconSet" => {
            if let Some(is) = r.icon_set() {
                let set = is.icon_set();
                j["icons"] = json!(if set.is_empty() {
                    "3TrafficLights1"
                } else {
                    set
                });
                j["reverse"] = json!(is.reverse());
                j["iconOnly"] = json!(!is.show_value());
                j["thresholds"] = thresholds_json(is.cfvo_collection());
                if is.custom() && !is.cf_icon_collection().is_empty() {
                    j["customIcons"] = json!(
                        is.cf_icon_collection()
                            .iter()
                            .map(|i| json!([i.icon_set(), i.icon_id()]))
                            .collect::<Vec<_>>()
                    );
                }
            }
        }
        _ => {}
    }
    // (A format of the styles' `dxfs`: Excel 2010's own, in the rule, is not listed.)
    if !ext && let Some(st) = r.style() {
        j["format"] = format_json(&format_of(st, css));
    }
    let known = COND_KINDS.contains(&kind.as_str())
        && (kind != "iconSet"
            || ICON_SETS
                .iter()
                .any(|(s, _)| j["icons"].as_str() == Some(s)));
    // Of Excel 2010's alone: an icon set of Excel 2010, or of icons chosen one by one.
    let x14_icons = kind == "iconSet"
        && r.icon_set().is_some_and(|is| {
            (is.custom() && !is.cf_icon_collection().is_empty())
                || (j["icons"].as_str().is_some_and(|s| X14_ICONS.contains(&s))
                    && is.cf_icon_collection().is_empty())
        });
    j["editable"] = json!(known && (!ext || x14_icons));
    j
}

impl Book {
    /// The conditional formats of sheet `si` as the grid's "ルールの管理" lists them, in
    /// priority order ([`describe`]).
    pub fn cond_rules(&self, si: usize) -> Vec<Json> {
        let Ok(ws) = self.file.sheet(si) else {
            return Vec::new();
        };
        let theme = self.file.theme().clone();
        let css = |c: &Color| super::view::css_color(c, &theme);
        fn list(
            cfs: &[umya_spreadsheet::ConditionalFormatting],
        ) -> Vec<(&ConditionalFormattingRule, String)> {
            cfs.iter()
                .flat_map(|cf| {
                    let sqref = cf.sequence_of_references().sqref();
                    cf.conditional_collection()
                        .iter()
                        .map(move |r| (r, sqref.clone()))
                })
                .collect()
        }
        let main = list(ws.conditional_formatting_collection());
        let ext = list(ws.conditional_formatting_2010_collection());
        let halves = join_halves(
            &main
                .iter()
                .map(|(r, _)| Some(r.ext_id()))
                .collect::<Vec<_>>(),
            &ext.iter().map(|(x, _)| Some(x.id())).collect::<Vec<_>>(),
        );
        let priority = |r: &ConditionalFormattingRule| match r.priority() {
            0 => i64::MAX,
            p => p as i64,
        };
        let mut out: Vec<(i64, Json)> = Vec::new();
        for (i, ((r, range), half)) in main.iter().zip(&halves).enumerate() {
            let half = half.map(|h| ext[h].0);
            out.push((
                priority(r),
                describe(&format!("m{i}"), range, r, half, &css),
            ));
        }
        let taken: std::collections::HashSet<usize> = halves.iter().flatten().copied().collect();
        for (i, (x, range)) in ext.iter().enumerate() {
            if !taken.contains(&i) {
                out.push((
                    priority(x),
                    describe(&format!("x{i}"), range, x, None, &css),
                ));
            }
        }
        out.sort_by_key(|(p, _)| *p);
        out.into_iter().map(|(_, j)| j).collect()
    }
}
