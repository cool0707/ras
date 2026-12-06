//! Conditional formats put on cells (ホーム > 条件付き書式), or cleared from them, written as
//! Excel writes them: a `<conditionalFormatting>` of the sheet with its rule (first in
//! priority: the rules there move down one), the format it gives in the styles' `<dxfs>`.
//! Clearing takes the cells out of the rules' ranges (those of Excel 2010 in the sheet's
//! `extLst` too); a rule left with no cells goes.
//!
//! "条件付き書式ルールの管理": the rules of a sheet listed for the grid ([`rules_of`]), and
//! written again as the dialog leaves them ([`manage`]): in its order of priority, without those
//! deleted, with their ranges and "停止" changed, edited, new.
//!
//! As Excel 2010 and later write them, a data bar has a half in the sheet's `extLst` (its look:
//! solid or gradient, the border, 自動 for the least and the greatest), joined to it by an id;
//! an icon set of Excel 2010 (三角形・星・ボックス) is in the `extLst` alone.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;

use gridcraft_core::{CellRef, RangeRef};
use serde_json::{Value as Json, json};
use umya_spreadsheet::drawing::Theme;

use super::insert::{Sheet, place, tree};
use super::scan::{self, Edits, El};
use super::{Pack, Result, WORKBOOK, sheet_parts};
pub(super) use crate::rules::ICON_SETS;
use crate::rules::{
    COND_KINDS, OPERATORS, PERIODS, X14_ICONS, cleared, join_halves, ranges, sqref,
};

/// A rule put on cells.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct CondRule {
    /// The `type` of the rule: `cellIs`, `expression`, `containsText`, `notContainsText`,
    /// `beginsWith`, `endsWith`, `containsBlanks`, `notContainsBlanks`, `containsErrors`,
    /// `notContainsErrors`, `duplicateValues`, `uniqueValues`, `top10`, `aboveAverage`,
    /// `timePeriod`, `dataBar`, `colorScale`, `iconSet`.
    pub kind: String,
    /// `cellIs`: `between`, `notBetween`, `equal`, `notEqual`, `greaterThan`, `lessThan`,
    /// `greaterThanOrEqual`, `lessThanOrEqual`.
    pub operator: String,
    /// `cellIs`: one value (two for `between`, `notBetween`) as typed in Excel's dialog: a
    /// number, a text, or a formula (`=$B$1`); `expression`: the formula.
    pub values: Vec<String>,
    /// The text of `containsText`, `notContainsText`, `beginsWith`, `endsWith`.
    pub text: String,
    /// `top10`: how many (or what percent), and whether the smallest.
    pub rank: u32,
    pub bottom: bool,
    pub percent: bool,
    /// `aboveAverage`: below it, or equal to it too; how many standard deviations above (below)
    /// it (1〜3; 0: the average itself).
    pub below: bool,
    pub equal: bool,
    pub std_dev: u32,
    /// `timePeriod`: `today`, `yesterday`, `tomorrow`, `last7Days`, `thisWeek`, `lastWeek`,
    /// `nextWeek`, `thisMonth`, `lastMonth`, `nextMonth`.
    pub period: String,
    /// `dataBar`: its color; `colorScale`: those of the least, (the middle,) the greatest
    /// (`RRGGBB`).
    pub colors: Vec<String>,
    /// `iconSet`: the set (`3TrafficLights1`, ...), its order reversed, the icons alone.
    pub icons: String,
    pub reverse: bool,
    pub icon_only: bool,
    /// `dataBar`: the bar alone ("棒のみ表示"); of one color ("塗りつぶし (単色)", else a
    /// gradient); its border ("枠線 (実線)", `RRGGBB`; None: "枠線なし").
    pub bar_only: bool,
    pub solid: bool,
    pub bar_border: Option<String>,
    /// `dataBar`: "棒の方向" (`context`, `leftToRight`, `rightToLeft`; empty: `context`); "負の
    /// 値と軸": the negative values' fill and border (`RRGGBB`; empty: red), or (`*_same`) the
    /// positive's, the axis (`automatic`, `middle`, `none`; empty: `automatic`) and its color
    /// (empty: black).
    pub direction: String,
    pub negative_fill: String,
    pub negative_fill_same: bool,
    pub negative_border: String,
    pub negative_border_same: bool,
    pub axis: String,
    pub axis_color: String,
    /// The values the bar, the scale or the icons go by (`cfvo`): a bar's least and greatest,
    /// a scale's one for each color, an icon set's one for each icon from the least (the first
    /// is where the least icon starts). Empty: as Excel puts them (the least and the greatest,
    /// the 50th percentile, percents in equal steps).
    pub thresholds: Vec<Threshold>,
    /// What the rule gives the cells (not for bars, scales and icons).
    pub format: Option<Box<CondFormat>>,
    /// Read from the file, for the grid to draw the rule (the edits write their own): a bar's
    /// least and greatest lengths in percent of the cell (None: Excel 2007's, 10 and 90);
    /// whether it is Excel 2010's (with its half: its negative values grow from an axis); the
    /// icons chosen one by one ("アイコンを個別に指定": their set and index, from the least).
    pub bar_lengths: (Option<u32>, Option<u32>),
    pub bar_2010: bool,
    pub custom_icons: Vec<(String, usize)>,
    /// "条件を満たす場合は停止".
    pub stop: bool,
}

/// A value a bar, a scale or an icon set goes by: `min` / `max` (the least, the greatest of
/// the cells), `auto` (a bar's "自動": the least or 0, the greatest or 0), `num`, `percent`,
/// `percentile` (`value` a number, or a formula with `=`), or `formula` (`value` the formula).
/// `gte`: an icon's from the value on (else: above it).
#[derive(Clone, Debug, PartialEq)]
pub struct Threshold {
    pub kind: String,
    pub value: String,
    pub gte: bool,
}

impl Threshold {
    fn new(kind: &str, value: &str) -> Threshold {
        Threshold {
            kind: kind.into(),
            value: value.into(),
            gte: true,
        }
    }

    /// What is wrong with the value, among those `kinds` allows.
    fn check(&self, kinds: &[&str], what: &str) -> Result<()> {
        if !kinds.contains(&self.kind.as_str()) {
            return Err(ras_i18n::trf!(
                "{what}の種類 `{}` は指定できません（{}）",
                "{what}: the type `{}` is not allowed ({})",
                self.kind,
                kinds.join(" / ")
            ));
        }
        let v = self.value.trim();
        match self.kind.as_str() {
            "min" | "max" | "auto" => Ok(()),
            "formula" if v.trim_start_matches('=').trim().is_empty() => Err(ras_i18n::trf!(
                "{what}の数式がありません",
                "{what}: the formula is missing"
            )),
            "formula" => Ok(()),
            _ if v.starts_with('=') && v.len() > 1 => Ok(()),
            kind => match v.parse::<f64>() {
                Ok(x) if x.is_finite() && (kind == "num" || (0.0..=100.0).contains(&x)) => Ok(()),
                Ok(_) => Err(ras_i18n::trf!(
                    "{what}の値は 0〜100 で指定してください",
                    "{what}: the value must be 0 to 100"
                )),
                Err(_) => Err(ras_i18n::trf!(
                    "{what}の値 `{v}` は数値か、= で始まる数式で指定してください",
                    "{what}: the value `{v}` must be a number or a formula starting with ="
                )),
            },
        }
    }

    /// The kind as the sheet's half of a rule writes it: a bar's `auto` as `min` / `max`
    /// (`least`).
    fn main_kind(&self, least: bool) -> &str {
        match self.kind.as_str() {
            "auto" if least => "min",
            "auto" => "max",
            k => k,
        }
    }

    /// The kind as Excel 2010's half writes it: `auto` as `autoMin` / `autoMax`.
    fn x14_kind(&self, least: bool) -> &str {
        match self.kind.as_str() {
            "auto" if least => "autoMin",
            "auto" => "autoMax",
            k => k,
        }
    }

    /// As a `cfvo` of the sheet (prefix `p`): its value in `val`.
    fn xml(&self, p: &str, icon: bool) -> String {
        self.xml_as(p, &self.kind, icon)
    }

    fn xml_as(&self, p: &str, kind: &str, icon: bool) -> String {
        let mut out = format!("<{p}cfvo type=\"{kind}\"");
        if !matches!(kind, "min" | "max") {
            let v = self.value.trim();
            let v = v.strip_prefix('=').unwrap_or(v).trim();
            out.push_str(&format!(" val=\"{}\"", scan::escape(v)));
        }
        if icon && !self.gte {
            out.push_str(" gte=\"0\"");
        }
        out.push_str("/>");
        out
    }

    /// As a `x14:cfvo` of Excel 2010: its value in `<xm:f>`.
    fn x14_xml(&self, kind: &str, icon: bool) -> String {
        let gte = if icon && !self.gte { " gte=\"0\"" } else { "" };
        if matches!(kind, "min" | "max" | "autoMin" | "autoMax") {
            return format!("<x14:cfvo type=\"{kind}\"{gte}/>");
        }
        let v = self.value.trim();
        let v = v.strip_prefix('=').unwrap_or(v).trim();
        format!(
            "<x14:cfvo type=\"{kind}\"{gte}><xm:f>{}</xm:f></x14:cfvo>",
            scan::escape(v)
        )
    }
}

/// The kinds of the values of bars and scales: the least's, one between, the greatest's (a
/// bar's also `auto`).
const LEAST: &[&str] = &["min", "num", "percent", "percentile", "formula"];
const BETWEEN: &[&str] = &["num", "percent", "percentile", "formula"];
const GREATEST: &[&str] = &["max", "num", "percent", "percentile", "formula"];
const BAR_LEAST: &[&str] = &["auto", "min", "num", "percent", "percentile", "formula"];
const BAR_GREATEST: &[&str] = &["auto", "max", "num", "percent", "percentile", "formula"];

/// The namespaces of Excel 2010's half of the rules, and the `uri`s of the `ext` of a rule that
/// has its half there, and of the sheet's `ext` of those halves.
const X14_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM_NS: &str = "http://schemas.microsoft.com/office/excel/2006/main";
const EXT_RULE: &str = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
const EXT_CFS: &str = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

/// The format a rule gives, as Excel's "セルの書式設定" of a rule: each None where the rule
/// leaves the cell's own (`false` / `"none"`: taken off it). Colors `RRGGBB`.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct CondFormat {
    /// The number format's code (as in the file).
    pub number_format: Option<String>,
    pub color: Option<String>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    /// `single`, `double`, `singleAccounting`, `doubleAccounting`, or `none`.
    pub underline: Option<String>,
    pub strike: Option<bool>,
    /// The background color (with no pattern, the cell's color).
    pub fill: Option<String>,
    /// A pattern (`darkGray`, ... as Excel names them) and its color.
    pub pattern: Option<String>,
    pub pattern_color: Option<String>,
    /// The lines of the left, right, top and bottom sides: style (`thin`, ...) and color (None:
    /// automatic).
    pub sides: [Option<(String, Option<String>)>; 4],
}

/// The styles of the lines a rule's border can have (as Excel's dialog of a rule lists them).
pub const COND_LINES: &[&str] = &["thin", "hair", "dotted", "dashDotDot", "dashDot", "dashed"];
/// The patterns of a rule's fill.
pub const COND_PATTERNS: &[&str] = &[
    "darkGray",
    "mediumGray",
    "lightGray",
    "gray125",
    "gray0625",
    "darkHorizontal",
    "darkVertical",
    "darkDown",
    "darkUp",
    "darkGrid",
    "darkTrellis",
    "lightHorizontal",
    "lightVertical",
    "lightDown",
    "lightUp",
    "lightGrid",
    "lightTrellis",
];
pub const COND_UNDERLINES: &[&str] = &[
    "none",
    "single",
    "double",
    "singleAccounting",
    "doubleAccounting",
];
/// The sides of a rule's border, in the order of `CondFormat::sides`.
pub const COND_SIDES: [&str; 4] = ["left", "right", "top", "bottom"];

impl CondRule {
    /// Whether the rule gives a format (a `dxf`) rather than drawing bars, colors or icons.
    fn formats(&self) -> bool {
        !matches!(self.kind.as_str(), "dataBar" | "colorScale" | "iconSet")
    }

    /// Whether it is written in the sheet's `extLst` alone (an icon set of Excel 2010).
    fn x14_only(&self) -> bool {
        self.kind == "iconSet" && X14_ICONS.contains(&self.icons.as_str())
    }

    /// Whether it has its half in the sheet's `extLst` (a data bar, as Excel 2010 writes it).
    fn x14_half(&self) -> bool {
        self.kind == "dataBar"
    }

    /// A bar's values: those given, or "自動" for both.
    fn bar_points(&self) -> Vec<Threshold> {
        match self.thresholds.as_slice() {
            [] => vec![Threshold::new("auto", ""), Threshold::new("auto", "")],
            t => t.to_vec(),
        }
    }

    /// What is wrong with the rule, as the edit says it.
    pub(crate) fn check(&self) -> Result<()> {
        if !COND_KINDS.contains(&self.kind.as_str()) {
            return Err(ras_i18n::trf!(
                "条件付き書式の `type` `{}` は指定できません（{}）",
                "The conditional format `type` `{}` is not allowed ({})",
                self.kind,
                COND_KINDS.join(" / ")
            ));
        }
        match self.kind.as_str() {
            "cellIs" => {
                if !OPERATORS.contains(&self.operator.as_str()) {
                    return Err(ras_i18n::trf!(
                        "`operator` `{}` は指定できません（{}）",
                        "`operator` `{}` is not allowed ({})",
                        self.operator,
                        OPERATORS.join(" / ")
                    ));
                }
                let two = matches!(self.operator.as_str(), "between" | "notBetween");
                let n = if two { 2 } else { 1 };
                if self.values.len() != n || self.values.iter().any(|v| v.trim().is_empty()) {
                    return Err(ras_i18n::trf!(
                        "`values` には値を {n} つ指定してください",
                        "`values` needs {n} values"
                    ));
                }
            }
            "expression" => {
                if self.values.len() != 1
                    || self.values[0].trim().trim_start_matches('=').is_empty()
                {
                    return Err(
                        ras_i18n::tr!("`formula` がありません", "`formula` is missing").into(),
                    );
                }
            }
            "containsText" | "notContainsText" | "beginsWith" | "endsWith"
                if self.text.is_empty() =>
            {
                return Err(ras_i18n::tr!("`text` がありません", "`text` is missing").into());
            }
            "top10" => {
                let max = if self.percent { 100 } else { 1000 };
                if !(1..=max).contains(&self.rank) {
                    return Err(ras_i18n::trf!(
                        "`rank` は 1〜{max} で指定してください",
                        "`rank` must be 1 to {max}"
                    ));
                }
            }
            "aboveAverage" if self.std_dev > 3 => {
                return Err(ras_i18n::tr!(
                    "`stdDev`（標準偏差）は 1〜3 で指定してください",
                    "`stdDev` (standard deviations) must be 1 to 3"
                )
                .into());
            }
            "timePeriod" if !PERIODS.contains(&self.period.as_str()) => {
                return Err(ras_i18n::trf!(
                    "`period` `{}` は指定できません（{}）",
                    "`period` `{}` is not allowed ({})",
                    self.period,
                    PERIODS.join(" / ")
                ));
            }
            "dataBar" if self.colors.len() != 1 => {
                return Err(ras_i18n::tr!(
                    "データ バーの `colors` は 1 色です",
                    "`colors` of a data bar is 1 color"
                )
                .into());
            }
            "dataBar"
                if !["", "context", "leftToRight", "rightToLeft"]
                    .contains(&self.direction.as_str()) =>
            {
                return Err(ras_i18n::trf!(
                    "`direction` `{}` は指定できません（context / leftToRight / rightToLeft）",
                    "`direction` `{}` is not allowed (context / leftToRight / rightToLeft)",
                    self.direction
                ));
            }
            "dataBar" if !["", "automatic", "middle", "none"].contains(&self.axis.as_str()) => {
                return Err(ras_i18n::trf!(
                    "`axis` `{}` は指定できません（automatic / middle / none）",
                    "`axis` `{}` is not allowed (automatic / middle / none)",
                    self.axis
                ));
            }
            "colorScale" if !(2..=3).contains(&self.colors.len()) => {
                return Err(ras_i18n::tr!(
                    "カラー スケールの `colors` は 2 色か 3 色です",
                    "`colors` of a color scale is 2 or 3 colors"
                )
                .into());
            }
            "iconSet" if !ICON_SETS.iter().any(|(s, _)| *s == self.icons) => {
                let all: Vec<&str> = ICON_SETS.iter().map(|(s, _)| *s).collect();
                return Err(ras_i18n::trf!(
                    "アイコン セット `{}` は指定できません（{}）",
                    "The icon set `{}` is not allowed ({})",
                    self.icons,
                    all.join(" / ")
                ));
            }
            _ => {}
        }
        if !self.thresholds.is_empty() {
            let t = &self.thresholds;
            match self.kind.as_str() {
                "dataBar" => {
                    if t.len() != 2 {
                        return Err(ras_i18n::tr!("データ バーの `thresholds` は最小値と最大値の 2 つです", "`thresholds` of a data bar are 2: the minimum and the maximum").into());
                    }
                    t[0].check(BAR_LEAST, ras_i18n::tr!("最小値", "Minimum"))?;
                    t[1].check(BAR_GREATEST, ras_i18n::tr!("最大値", "Maximum"))?;
                }
                "colorScale" => {
                    if t.len() != self.colors.len() {
                        return Err(ras_i18n::tr!("カラー スケールの `thresholds` は色と同じ数です", "`thresholds` of a color scale are as many as the colors").into());
                    }
                    t[0].check(LEAST, ras_i18n::tr!("最小値", "Minimum"))?;
                    if t.len() == 3 {
                        t[1].check(BETWEEN, ras_i18n::tr!("中間点", "Midpoint"))?;
                    }
                    t[t.len() - 1].check(GREATEST, ras_i18n::tr!("最大値", "Maximum"))?;
                }
                "iconSet" => {
                    let n = ICON_SETS.iter().find(|(s, _)| *s == self.icons).map_or(3, |(_, n)| *n);
                    if t.len() != n {
                        return Err(ras_i18n::trf!("アイコン セット `{}` の `thresholds` は {n} つです", "`thresholds` of the icon set `{}` are {n}", self.icons));
                    }
                    for x in t {
                        x.check(BETWEEN, ras_i18n::tr!("アイコンの値", "Icon value"))?;
                    }
                }
                _ => return Err(ras_i18n::tr!("`thresholds` はデータ バー・カラー スケール・アイコン セットだけに指定できます", "`thresholds` can be given only for data bars, color scales and icon sets").into()),
            }
        }
        if self.formats() && self.format.is_none() {
            return Err(ras_i18n::tr!(
                "`format`（ルールが付ける書式）がありません",
                "`format` (the format the rule applies) is missing"
            )
            .into());
        }
        Ok(())
    }
}

/// A value typed into Excel's dialog as a formula of the file: `=B1` → `B1`, a number as it
/// is, a text in quotes.
fn operand(value: &str) -> String {
    let v = value.trim();
    if let Some(f) = v.strip_prefix('=') {
        return f.trim().to_string();
    }
    if v.parse::<f64>().is_ok_and(f64::is_finite) {
        return v.to_string();
    }
    format!("\"{}\"", value.replace('"', "\"\""))
}

/// The formula Excel writes for a rule of text, blanks, errors or dates, of the first cell `a`.
fn formula_of(rule: &CondRule, a: &str) -> Option<String> {
    let t = format!("\"{}\"", rule.text.replace('"', "\"\""));
    Some(match rule.kind.as_str() {
        "containsText" => format!("NOT(ISERROR(SEARCH({t},{a})))"),
        "notContainsText" => format!("ISERROR(SEARCH({t},{a}))"),
        "beginsWith" => format!("LEFT({a},LEN({t}))={t}"),
        "endsWith" => format!("RIGHT({a},LEN({t}))={t}"),
        "containsBlanks" => format!("LEN(TRIM({a}))=0"),
        "notContainsBlanks" => format!("LEN(TRIM({a}))>0"),
        "containsErrors" => format!("ISERROR({a})"),
        "notContainsErrors" => format!("NOT(ISERROR({a}))"),
        "timePeriod" => match rule.period.as_str() {
            "today" => format!("FLOOR({a},1)=TODAY()"),
            "yesterday" => format!("FLOOR({a},1)=TODAY()-1"),
            "tomorrow" => format!("FLOOR({a},1)=TODAY()+1"),
            "last7Days" => format!("AND(TODAY()-FLOOR({a},1)<=6,FLOOR({a},1)<=TODAY())"),
            "thisWeek" => format!(
                "AND(TODAY()-ROUNDDOWN({a},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({a},0)-TODAY()<=7-WEEKDAY(TODAY()))"
            ),
            "lastWeek" => format!(
                "AND(TODAY()-ROUNDDOWN({a},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({a},0)<(WEEKDAY(TODAY())+7))"
            ),
            "nextWeek" => format!(
                "AND(ROUNDDOWN({a},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({a},0)-TODAY()<(15-WEEKDAY(TODAY())))"
            ),
            "thisMonth" => format!("AND(MONTH({a})=MONTH(TODAY()),YEAR({a})=YEAR(TODAY()))"),
            "lastMonth" => format!(
                "AND(MONTH({a})=MONTH(EDATE(TODAY(),0-1)),YEAR({a})=YEAR(EDATE(TODAY(),0-1)))"
            ),
            "nextMonth" => format!(
                "AND(MONTH({a})=MONTH(EDATE(TODAY(),0+1)),YEAR({a})=YEAR(EDATE(TODAY(),0+1)))"
            ),
            _ => return None,
        },
        _ => return None,
    })
}

/// The rule as a `cfRule` of the sheet (prefix `p`), on cells whose first is `first`; `x14`: the
/// id of its half in the sheet's `extLst` ([`x14_xml`]).
fn rule_xml(
    p: &str,
    rule: &CondRule,
    dxf: Option<u32>,
    first: CellRef,
    priority: usize,
    x14: Option<&str>,
) -> String {
    let a = first.a1();
    let mut attrs = format!(" type=\"{}\"", rule.kind);
    if let Some(id) = dxf {
        attrs.push_str(&format!(" dxfId=\"{id}\""));
    }
    attrs.push_str(&format!(" priority=\"{priority}\""));
    if rule.stop {
        attrs.push_str(" stopIfTrue=\"1\"");
    }
    let mut formulas: Vec<String> = Vec::new();
    let mut inner = String::new();
    match rule.kind.as_str() {
        "cellIs" => {
            attrs.push_str(&format!(" operator=\"{}\"", rule.operator));
            formulas = rule.values.iter().map(|v| operand(v)).collect();
        }
        "expression" => {
            formulas.push(
                rule.values[0]
                    .trim()
                    .trim_start_matches('=')
                    .trim()
                    .to_string(),
            );
        }
        "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
            let op = match rule.kind.as_str() {
                "notContainsText" => "notContains",
                other => other,
            };
            attrs.push_str(&format!(
                " operator=\"{op}\" text=\"{}\"",
                scan::escape(&rule.text)
            ));
        }
        "top10" => {
            if rule.percent {
                attrs.push_str(" percent=\"1\"");
            }
            if rule.bottom {
                attrs.push_str(" bottom=\"1\"");
            }
            attrs.push_str(&format!(" rank=\"{}\"", rule.rank));
        }
        "aboveAverage" => {
            if rule.below {
                attrs.push_str(" aboveAverage=\"0\"");
            }
            if rule.equal {
                attrs.push_str(" equalAverage=\"1\"");
            }
            if rule.std_dev > 0 {
                attrs.push_str(&format!(" stdDev=\"{}\"", rule.std_dev));
            }
        }
        "timePeriod" => attrs.push_str(&format!(" timePeriod=\"{}\"", rule.period)),
        "dataBar" => {
            // (自動 as the least and the greatest: Excel 2010's half says it.)
            let cfvos: String = rule
                .bar_points()
                .iter()
                .enumerate()
                .map(|(i, x)| x.xml_as(p, x.main_kind(i == 0), false))
                .collect();
            let only = if rule.bar_only {
                " showValue=\"0\""
            } else {
                ""
            };
            inner = format!(
                "<{p}dataBar{only}>{cfvos}<{p}color rgb=\"FF{}\"/></{p}dataBar>",
                rule.colors[0]
            );
        }
        "colorScale" => {
            let t = match rule.thresholds.as_slice() {
                [] if rule.colors.len() == 3 => vec![
                    Threshold::new("min", ""),
                    Threshold::new("percentile", "50"),
                    Threshold::new("max", ""),
                ],
                [] => vec![Threshold::new("min", ""), Threshold::new("max", "")],
                t => t.to_vec(),
            };
            let cfvos: String = t.iter().map(|x| x.xml(p, false)).collect();
            let colors: String = rule
                .colors
                .iter()
                .map(|c| format!("<{p}color rgb=\"FF{c}\"/>"))
                .collect();
            inner = format!("<{p}colorScale>{cfvos}{colors}</{p}colorScale>");
        }
        "iconSet" => {
            let n = ICON_SETS
                .iter()
                .find(|(s, _)| *s == rule.icons)
                .map_or(3, |(_, n)| *n);
            let mut head = format!("<{p}iconSet iconSet=\"{}\"", rule.icons);
            if rule.icon_only {
                head.push_str(" showValue=\"0\"");
            }
            if rule.reverse {
                head.push_str(" reverse=\"1\"");
            }
            let cfvos: String = if rule.thresholds.is_empty() {
                (0..n)
                    .map(|i| {
                        Threshold::new("percent", &((i * 100 + n / 2) / n).to_string()).xml(p, true)
                    })
                    .collect()
            } else {
                rule.thresholds.iter().map(|x| x.xml(p, true)).collect()
            };
            inner = format!("{head}>{cfvos}</{p}iconSet>");
        }
        _ => {}
    }
    if let Some(f) = formula_of(rule, &a) {
        formulas.push(f);
    }
    for f in &formulas {
        inner.push_str(&format!("<{p}formula>{}</{p}formula>", scan::escape(f)));
    }
    if let Some(id) = x14 {
        inner.push_str(&format!(
            "<{p}extLst><{p}ext uri=\"{EXT_RULE}\" xmlns:x14=\"{X14_NS}\"><x14:id>{id}</x14:id></{p}ext></{p}extLst>"
        ));
    }
    if inner.is_empty() {
        format!("<{p}cfRule{attrs}/>")
    } else {
        format!("<{p}cfRule{attrs}>{inner}</{p}cfRule>")
    }
}

/// Excel 2010's half of a rule (a data bar's look), or a rule of Excel 2010 alone (an icon set
/// of its own, with its `priority`), as a `x14:conditionalFormatting` of the sheet's `extLst` on
/// the cells `refs`, as Excel writes them.
fn x14_xml(rule: &CondRule, id: &str, priority: Option<usize>, refs: &str) -> String {
    let mut attrs = format!(" type=\"{}\"", rule.kind);
    if let Some(n) = priority {
        attrs.push_str(&format!(" priority=\"{n}\""));
    }
    attrs.push_str(&format!(" id=\"{id}\""));
    let body = if rule.kind == "dataBar" {
        let cfvos: String = rule
            .bar_points()
            .iter()
            .enumerate()
            .map(|(i, x)| x.x14_xml(x.x14_kind(i == 0), false))
            .collect();
        let or = |c: &str, default: &str| {
            if c.is_empty() {
                default.to_string()
            } else {
                c.to_string()
            }
        };
        let mut head = String::from("<x14:dataBar minLength=\"0\" maxLength=\"100\"");
        let mut colors = String::new();
        if let Some(c) = &rule.bar_border {
            head.push_str(" border=\"1\"");
            colors.push_str(&format!("<x14:borderColor rgb=\"FF{c}\"/>"));
        }
        if rule.solid {
            head.push_str(" gradient=\"0\"");
        }
        if !matches!(rule.direction.as_str(), "" | "context") {
            head.push_str(&format!(" direction=\"{}\"", rule.direction));
        }
        if rule.negative_fill_same {
            head.push_str(" negativeBarColorSameAsPositive=\"1\"");
        }
        colors.push_str(&format!(
            "<x14:negativeFillColor rgb=\"FF{}\"/>",
            or(&rule.negative_fill, "FF0000")
        ));
        // (The schema has a border of the positive's color: said when not.)
        if rule.bar_border.is_some() && !rule.negative_border_same {
            head.push_str(" negativeBarBorderColorSameAsPositive=\"0\"");
            colors.push_str(&format!(
                "<x14:negativeBorderColor rgb=\"FF{}\"/>",
                or(&rule.negative_border, "FF0000")
            ));
        }
        if !matches!(rule.axis.as_str(), "" | "automatic") {
            head.push_str(&format!(" axisPosition=\"{}\"", rule.axis));
        }
        colors.push_str(&format!(
            "<x14:axisColor rgb=\"FF{}\"/>",
            or(&rule.axis_color, "000000")
        ));
        format!("{head}>{cfvos}{colors}</x14:dataBar>")
    } else {
        let n = ICON_SETS
            .iter()
            .find(|(s, _)| *s == rule.icons)
            .map_or(3, |(_, n)| *n);
        let mut head = format!("<x14:iconSet iconSet=\"{}\"", rule.icons);
        if rule.icon_only {
            head.push_str(" showValue=\"0\"");
        }
        if rule.reverse {
            head.push_str(" reverse=\"1\"");
        }
        let cfvos: String = if rule.thresholds.is_empty() {
            (0..n)
                .map(|i| {
                    Threshold::new("percent", &((i * 100 + n / 2) / n).to_string())
                        .x14_xml("percent", true)
                })
                .collect()
        } else {
            rule.thresholds
                .iter()
                .map(|x| x.x14_xml(&x.kind, true))
                .collect()
        };
        format!("{head}>{cfvos}</x14:iconSet>")
    };
    format!(
        "<x14:conditionalFormatting xmlns:x14=\"{X14_NS}\" xmlns:xm=\"{XM_NS}\"><x14:cfRule{attrs}>{body}</x14:cfRule><xm:sqref>{}</xm:sqref></x14:conditionalFormatting>",
        scan::escape(refs)
    )
}

/// New ids of rules of Excel 2010 (GUIDs, `{…}`), not in the sheet's file.
struct Ids<'a> {
    doc: &'a str,
    n: u64,
}

impl Ids<'_> {
    fn new(doc: &str) -> Ids<'_> {
        Ids { doc, n: 0 }
    }

    fn next(&mut self) -> String {
        loop {
            self.n += 1;
            let id = format!("{{6F1C3A2E-8B4D-4C7A-9E5F-{:012X}}}", self.n);
            if !self.doc.contains(&id) {
                return id;
            }
        }
    }
}

/// The edit that adds `els` (`x14:conditionalFormatting`s) to the sheet's `extLst`: into its
/// `ext` of conditional formats, else into a new one (the first of the list), else into a new
/// `extLst`.
fn put_x14(doc: &str, root: &El, p: &str, els: &str, edits: &mut Edits) -> Result<()> {
    let new_ext = format!(
        "<{p}ext uri=\"{EXT_CFS}\" xmlns:x14=\"{X14_NS}\"><x14:conditionalFormattings>{els}</x14:conditionalFormattings></{p}ext>"
    );
    let Some(list) = root.child("extLst") else {
        edits.insert(
            place(root, "extLst"),
            format!("<{p}extLst>{new_ext}</{p}extLst>"),
        );
        return Ok(());
    };
    let text = &doc[list.span()];
    let base = list.open.start;
    let tree = scan::tree(text, &[]).ok_or(ras_i18n::tr!(
        "シートの extLst を読み取れません",
        "Cannot read the extLst of the sheet"
    ))?;
    match tree
        .children
        .iter()
        .filter(|c| c.local() == "ext")
        .find_map(|e| e.child("conditionalFormattings"))
    {
        Some(cfs) if cfs.open.end != cfs.end => edits.insert(base + cfs.inner.end, els.to_string()),
        _ => edits.insert(base + tree.inner.start, new_ext),
    }
    Ok(())
}

/// The format of a rule as a `dxf` of the styles `styles` (a number format of its own: with an
/// id not taken there).
fn dxf_xml(f: &CondFormat, styles: &str) -> String {
    let mut font = String::new();
    for (on, tag) in [(f.bold, "b"), (f.italic, "i"), (f.strike, "strike")] {
        match on {
            Some(true) => font.push_str(&format!("<{tag}/>")),
            Some(false) => font.push_str(&format!("<{tag} val=\"0\"/>")),
            None => {}
        }
    }
    match f.underline.as_deref() {
        None => {}
        Some("single") => font.push_str("<u/>"),
        Some(u) => font.push_str(&format!("<u val=\"{u}\"/>")),
    }
    if let Some(c) = &f.color {
        font.push_str(&format!("<color rgb=\"FF{c}\"/>"));
    }
    let mut out = String::from("<dxf>");
    if !font.is_empty() {
        out.push_str(&format!("<font>{font}</font>"));
    }
    if let Some(code) = &f.number_format {
        out.push_str(&format!(
            "<numFmt numFmtId=\"{}\" formatCode=\"{}\"/>",
            dxf_format_id(styles, code),
            scan::escape(code)
        ));
    }
    match &f.pattern {
        Some(p) => {
            let fg = f
                .pattern_color
                .as_ref()
                .map(|c| format!("<fgColor rgb=\"FF{c}\"/>"))
                .unwrap_or_default();
            let bg = f
                .fill
                .as_ref()
                .map(|c| format!("<bgColor rgb=\"FF{c}\"/>"))
                .unwrap_or_default();
            out.push_str(&format!(
                "<fill><patternFill patternType=\"{p}\">{fg}{bg}</patternFill></fill>"
            ));
        }
        None => {
            if let Some(c) = &f.fill {
                out.push_str(&format!(
                    "<fill><patternFill><bgColor rgb=\"FF{c}\"/></patternFill></fill>"
                ));
            }
        }
    }
    if f.sides.iter().any(Option::is_some) {
        out.push_str("<border>");
        for (name, side) in COND_SIDES.iter().zip(&f.sides) {
            match side {
                Some((style, Some(c))) => out.push_str(&format!(
                    "<{name} style=\"{style}\"><color rgb=\"FF{c}\"/></{name}>"
                )),
                Some((style, None)) => out.push_str(&format!("<{name} style=\"{style}\"/>")),
                None => {}
            }
        }
        out.push_str("</border>");
    }
    out.push_str("</dxf>");
    out
}

/// The id of a rule's number format `code`: a built-in one's, else one after those the styles
/// have (theirs and their formats of rules').
fn dxf_format_id(styles: &str, code: &str) -> u32 {
    if let Some(id) = super::styles::built_in_id(code) {
        return id;
    }
    let mut most = 163;
    for t in scan::tags(styles, 0).filter(|t| !t.is_close() && t.local() == "numFmt") {
        if let Some(id) =
            scan::attr(styles, t.start..t.end, "numFmtId").and_then(|v| v.parse::<u32>().ok())
        {
            if scan::attr(styles, t.start..t.end, "formatCode").as_deref() == Some(code) {
                return id;
            }
            most = most.max(id);
        }
    }
    most + 1
}

/// The children of a style sheet, in the order the schema has them.
const STYLE_ORDER: [&str; 11] = [
    "numFmts",
    "fonts",
    "fills",
    "borders",
    "cellStyleXfs",
    "cellXfs",
    "cellStyles",
    "dxfs",
    "tableStyles",
    "colors",
    "extLst",
];

/// The file with the formats of its filters by color written: a criterion the workbook wrote
/// as `<colorFilter dxfId="@RRGGBB"/>` (`@none`: no fill, `@auto`: the automatic font color)
/// gets the number of a format added to the styles' `dxfs`, as Excel 2021 writes those formats
/// (a fill for the font's color too).
pub(super) fn filter_formats(bytes: &[u8]) -> Result<Vec<u8>> {
    const MARK: &str = "dxfId=\"@";
    const STYLES: &str = "xl/styles.xml";
    let mut pack = Pack::open(bytes)?;
    let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let mut styles: Option<String> = None;
    let mut out = BTreeMap::new();
    for (_, part) in super::sheet_parts(&mut pack, &workbook)? {
        let Some(name) = pack.find(&part) else {
            continue;
        };
        let Some(mut doc) = pack.text(&name)? else {
            continue;
        };
        if !doc.contains(MARK) {
            continue;
        }
        while let Some(at) = doc.find(MARK) {
            let start = at + MARK.len();
            let end = start + doc[start..].find('"').unwrap_or(0);
            let key = doc[start..end].to_string();
            let fill = match key.as_str() {
                "none" => "<patternFill patternType=\"none\"><fgColor indexed=\"64\"/><bgColor indexed=\"65\"/></patternFill>".to_string(),
                "auto" => "<patternFill patternType=\"solid\"><fgColor auto=\"1\"/><bgColor indexed=\"65\"/></patternFill>".to_string(),
                rgb => format!("<patternFill patternType=\"solid\"><fgColor rgb=\"FF{rgb}\"/><bgColor rgb=\"FFFFFFFF\"/></patternFill>"),
            };
            let now = match styles.take() {
                Some(s) => s,
                None => pack.text(STYLES)?.ok_or(ras_i18n::tr!(
                    "xl/styles.xml がありません",
                    "xl/styles.xml is missing"
                ))?,
            };
            // (The format the styles have for it already, else a new one.)
            let dxf = format!("<dxf><fill>{fill}</fill></dxf>");
            let had = scan::tree(&now, &[]).and_then(|root| {
                root.child("dxfs")?
                    .children
                    .iter()
                    .filter(|c| c.local() == "dxf")
                    .position(|c| now[c.span()] == dxf)
            });
            let (next, id) = match had {
                Some(i) => (now, i as u32),
                None => with_dxf(&now, &dxf)?,
            };
            styles = Some(next);
            doc.replace_range(at..end, &format!("dxfId=\"{id}"));
        }
        out.insert(name, doc.into_bytes());
    }
    let Some(styles) = styles else {
        return Ok(bytes.to_vec());
    };
    out.insert(
        pack.find(STYLES).unwrap_or_else(|| STYLES.to_string()),
        styles.into_bytes(),
    );
    pack.rewrite(&out, &HashSet::new())
}

/// The styles with the format `dxf` added to their `dxfs`, and its number.
fn with_dxf(doc: &str, dxf: &str) -> Result<(String, u32)> {
    let root = scan::tree(doc, &[]).ok_or(ras_i18n::tr!(
        "xl/styles.xml を読み取れません",
        "Cannot read xl/styles.xml"
    ))?;
    let p = scan::prefix(root.name);
    let dxf = if p.is_empty() {
        dxf.to_string()
    } else {
        // (Every tag of the format with the prefix of the styles.)
        dxf.replace("</", "\u{0}")
            .replace('<', &format!("<{p}"))
            .replace('\u{0}', &format!("</{p}"))
    };
    let mut edits = Edits::default();
    let id = match root.child("dxfs") {
        Some(list) => {
            let n = list.children.iter().filter(|c| c.local() == "dxf").count();
            if list.open.end == list.end {
                let head = doc[list.open.clone()].trim_end_matches("/>").trim_end();
                edits.replace(list.open.clone(), format!("{head}>{dxf}</{}>", list.name));
            } else {
                edits.insert(list.inner.end, dxf);
            }
            if list.attr(doc, "count").is_some() {
                scan::set_attr(
                    doc,
                    list.open.clone(),
                    "count",
                    &(n + 1).to_string(),
                    &mut edits,
                );
            }
            n
        }
        None => {
            let rank = |n: &str| {
                STYLE_ORDER
                    .iter()
                    .position(|o| *o == n)
                    .unwrap_or(STYLE_ORDER.len())
            };
            let mine = rank("dxfs");
            let at = root
                .children
                .iter()
                .take_while(|c| rank(c.local()) < mine)
                .last()
                .map_or(root.inner.start, |c| c.end);
            edits.insert(at, format!("<{p}dxfs count=\"1\">{dxf}</{p}dxfs>"));
            0
        }
    };
    let out = edits.apply(doc);
    scan::tree(&out, &[]).ok_or(ras_i18n::tr!(
        "xl/styles.xml を書き換えられませんでした",
        "Could not rewrite xl/styles.xml"
    ))?;
    Ok((out, id as u32))
}

/// The file with `rule` put on the cells `on` of the sheet `sheet` (first in priority), or,
/// `rule` None, without the rules of those cells.
pub(super) fn conditional(
    bytes: &[u8],
    sheet: &str,
    on: &[RangeRef],
    rule: Option<&CondRule>,
) -> Result<Vec<u8>> {
    let mut s = Sheet::open(bytes, sheet)?;
    let sdoc = s.doc.clone();
    let root = tree(&sdoc, &s.part)?;
    let p = scan::prefix(root.name).to_string();
    let mut edits = Edits::default();
    let Some(rule) = rule else {
        clear(&sdoc, &root, on, &mut edits)?;
        if edits.is_empty() {
            return Ok(bytes.to_vec());
        }
        let doc = edits.apply(&sdoc);
        return s.finish(Some(doc));
    };
    rule.check()?;
    let first = on.first().ok_or(ras_i18n::tr!(
        "条件付き書式を付ける範囲がありません",
        "There is no range to put the conditional format on"
    ))?;
    let dxf = match &rule.format {
        Some(f) if rule.formats() => {
            let styles = s.text("xl/styles.xml")?.ok_or(ras_i18n::tr!(
                "ブックに xl/styles.xml がありません",
                "The workbook has no xl/styles.xml"
            ))?;
            let (styles, id) = with_dxf(&styles, &dxf_xml(f, &styles))?;
            s.put("xl/styles.xml", styles);
            Some(id)
        }
        _ => None,
    };
    // The rules there come after the new one.
    for tag in scan::tags(&sdoc, 0).filter(|t| !t.is_close() && t.local() == "cfRule") {
        let span = tag.start..tag.end;
        if let Some(n) =
            scan::attr(&sdoc, span.clone(), "priority").and_then(|v| v.parse::<i64>().ok())
        {
            scan::set_attr(&sdoc, span, "priority", &(n + 1).to_string(), &mut edits);
        }
    }
    let refs = sqref(on);
    // (A data bar's half, an icon set of Excel 2010: in the extLst.)
    let x14 = (rule.x14_only() || rule.x14_half()).then(|| Ids::new(&sdoc).next());
    if !rule.x14_only() {
        let el = format!(
            "<{p}conditionalFormatting sqref=\"{refs}\">{}</{p}conditionalFormatting>",
            rule_xml(&p, rule, dxf, first.start, 1, x14.as_deref())
        );
        // After the sheet's other conditional formats.
        let at = root
            .children
            .iter()
            .rfind(|c| c.local() == "conditionalFormatting")
            .map_or_else(|| place(&root, "conditionalFormatting"), |c| c.end);
        edits.insert(at, el);
    }
    if let Some(id) = &x14 {
        let el = x14_xml(rule, id, rule.x14_only().then_some(1), &refs);
        put_x14(&sdoc, &root, &p, &el, &mut edits)?;
    }
    let doc = edits.apply(&sdoc);
    tree(&doc, &s.part)?;
    s.finish(Some(doc))
}

/// The edits that take the cells `on` out of the conditional formats of the sheet: those of
/// its children, and those of Excel 2010 in its `extLst`.
fn clear(doc: &str, root: &El, on: &[RangeRef], edits: &mut Edits) -> Result<()> {
    for cf in root
        .children
        .iter()
        .filter(|c| c.local() == "conditionalFormatting")
    {
        let Some(refs) = cf.attr(doc, "sqref") else {
            continue;
        };
        match cleared(&refs, on) {
            None => {}
            Some(left) if left.is_empty() => edits.replace(cf.span(), ""),
            Some(left) => scan::set_attr(doc, cf.open.clone(), "sqref", &sqref(&left), edits),
        }
    }
    clear_ext(
        doc,
        root,
        on,
        ("conditionalFormattings", "conditionalFormatting"),
        edits,
    )
}

/// The edits that take the cells `on` out of the rules of Excel 2010 in the sheet's `extLst`:
/// the `item`s of its `group`s (`x14:conditionalFormattings` / `x14:dataValidations`). A rule
/// left with no cells goes, and so do a group and an `ext` left empty; a group that counts its
/// rules (`count`) is given their number.
pub(super) fn clear_ext(
    doc: &str,
    root: &El,
    on: &[RangeRef],
    (group, item): (&str, &str),
    edits: &mut Edits,
) -> Result<()> {
    let Some(ext_list) = root.child("extLst") else {
        return Ok(());
    };
    let text = &doc[ext_list.span()];
    let base = ext_list.open.start;
    let list = scan::tree(text, &[]).ok_or(ras_i18n::tr!(
        "シートの extLst を読み取れません",
        "Cannot read the extLst of the sheet"
    ))?;
    let shift = |r: std::ops::Range<usize>| r.start + base..r.end + base;
    let mut exts_left = 0;
    for ext in list.children.iter().filter(|c| c.local() == "ext") {
        let Some(rules) = ext.child(group) else {
            exts_left += 1;
            continue;
        };
        let mut left = 0;
        for rule in rules.children.iter().filter(|c| c.local() == item) {
            let Some(refs) = rule.child("sqref") else {
                left += 1;
                continue;
            };
            match cleared(&refs.text(text), on) {
                None => left += 1,
                Some(rest) if rest.is_empty() => edits.replace(shift(rule.span()), ""),
                Some(rest) => {
                    left += 1;
                    edits.replace(shift(refs.inner.clone()), sqref(&rest));
                }
            }
        }
        if left == 0 {
            edits.replace(shift(ext.span()), "");
        } else {
            exts_left += 1;
            if let Some(span) = scan::attr_span(text, rules.open.clone(), "count") {
                edits.replace(shift(span), left.to_string());
            }
        }
    }
    if exts_left == 0 {
        edits.replace(ext_list.span(), "");
    }
    Ok(())
}

// ---------------------------------------------------------------------------- ルールの管理

/// A rule of a sheet as the file has it.
struct Found {
    /// `m<n>`: the n-th `cfRule` of the sheet's `<conditionalFormatting>`s; `x<n>`: the n-th of
    /// those of Excel 2010 in its `extLst`.
    id: String,
    priority: i64,
    sqref: String,
    /// The rule (`cfRule`), and the start tag and name of its `conditionalFormatting`.
    rule: Range<usize>,
    cf_open: Range<usize>,
    cf_name: String,
    /// A rule of the sheet: the id of its half in the `extLst` (`x14:id`); one of the
    /// `extLst`: its id.
    x14: Option<String>,
    /// (Of the `extLst`.) The name of the element of its ranges (`xm:sqref`).
    sqref_tag: String,
}

/// The rules of a sheet, and where they are.
struct Rules {
    main: Vec<Found>,
    ext: Vec<Found>,
    /// The sheet's `<conditionalFormatting>`s.
    cfs: Vec<Range<usize>>,
    /// The `extLst`, how many `ext` it has, and those with conditional formats: (the `ext`,
    /// between the tags of its `x14:conditionalFormattings`).
    ext_list: Option<Range<usize>>,
    ext_count: usize,
    ext_cfs: Vec<(Range<usize>, Range<usize>)>,
    /// For each rule of the sheet, its half in `ext` ([`join_halves`]).
    halves: Vec<Option<usize>>,
}

impl Rules {
    /// The rules as Excel's dialog lists them: in priority order, those of the `extLst` that
    /// are halves of the sheet's rules not on their own.
    fn listed(&self) -> Vec<&Found> {
        let halves: HashSet<usize> = self.halves.iter().flatten().copied().collect();
        let mut out: Vec<&Found> = self
            .main
            .iter()
            .chain(
                self.ext
                    .iter()
                    .enumerate()
                    .filter(|(i, _)| !halves.contains(i))
                    .map(|(_, f)| f),
            )
            .collect();
        out.sort_by_key(|f| f.priority);
        out
    }

    /// The half in the `extLst` of a rule of the sheet.
    fn half(&self, f: &Found) -> Option<&Found> {
        let n: usize = f.id.strip_prefix('m')?.parse().ok()?;
        self.ext.get(self.halves.get(n).copied().flatten()?)
    }
}

fn priority_of(doc: &str, el: &El) -> i64 {
    el.attr(doc, "priority")
        .and_then(|p| p.trim().parse().ok())
        .unwrap_or(i64::MAX)
}

/// The rules of the sheet `doc` (its tree `root`).
fn find(doc: &str, root: &El) -> Result<Rules> {
    let mut rules = Rules {
        main: Vec::new(),
        ext: Vec::new(),
        cfs: Vec::new(),
        ext_list: None,
        ext_count: 0,
        ext_cfs: Vec::new(),
        halves: Vec::new(),
    };
    for cf in root
        .children
        .iter()
        .filter(|c| c.local() == "conditionalFormatting")
    {
        rules.cfs.push(cf.span());
        let sqref = cf.attr(doc, "sqref").unwrap_or_default();
        for r in cf.children.iter().filter(|c| c.local() == "cfRule") {
            // The id of its half (`<x14:id>` in its `extLst`).
            let x14 = scan::tags(doc, r.open.start)
                .take_while(|t| t.start < r.end)
                .find(|t| t.is_open() && t.local() == "id")
                .and_then(|t| doc[t.end..].split('<').next().map(|v| v.trim().to_string()));
            rules.main.push(Found {
                id: format!("m{}", rules.main.len()),
                priority: priority_of(doc, r),
                sqref: sqref.clone(),
                rule: r.span(),
                cf_open: cf.open.clone(),
                cf_name: cf.name.to_string(),
                x14,
                sqref_tag: String::new(),
            });
        }
    }
    let Some(list) = root.child("extLst") else {
        return Ok(rules);
    };
    let text = &doc[list.span()];
    let base = list.open.start;
    let shift = |r: Range<usize>| r.start + base..r.end + base;
    let tree = scan::tree(text, &[]).ok_or(ras_i18n::tr!(
        "シートの extLst を読み取れません",
        "Cannot read the extLst of the sheet"
    ))?;
    rules.ext_list = Some(list.span());
    for ext in tree.children.iter().filter(|c| c.local() == "ext") {
        rules.ext_count += 1;
        let Some(cfs) = ext.child("conditionalFormattings") else {
            continue;
        };
        rules
            .ext_cfs
            .push((shift(ext.span()), shift(cfs.inner.clone())));
        for cf in cfs
            .children
            .iter()
            .filter(|c| c.local() == "conditionalFormatting")
        {
            let refs = cf.child("sqref");
            for r in cf.children.iter().filter(|c| c.local() == "cfRule") {
                rules.ext.push(Found {
                    id: format!("x{}", rules.ext.len()),
                    priority: priority_of(text, r),
                    sqref: refs.map(|s| s.text(text)).unwrap_or_default(),
                    rule: shift(r.span()),
                    cf_open: shift(cf.open.clone()),
                    cf_name: cf.name.to_string(),
                    x14: r.attr(text, "id"),
                    sqref_tag: refs.map_or("xm:sqref".to_string(), |s| s.name.to_string()),
                });
            }
        }
    }
    let main: Vec<Option<&str>> = rules.main.iter().map(|f| f.x14.as_deref()).collect();
    let ext: Vec<Option<&str>> = rules.ext.iter().map(|f| f.x14.as_deref()).collect();
    rules.halves = join_halves(&main, &ext);
    Ok(rules)
}

/// `#RRGGBB` of a color of the file: its `rgb`, its `indexed`, or its `theme` (and `tint`), as
/// the grid draws it; None for "自動" and the system's.
fn rgb_of(doc: &str, el: Option<&El>, theme: &Theme) -> Option<String> {
    let el = el?;
    let num = |n: &str| el.attr(doc, n).and_then(|v| v.trim().parse::<f64>().ok());
    let mut c = umya_spreadsheet::Color::default();
    if matches!(el.attr(doc, "auto").as_deref(), Some("1" | "true")) {
        return None;
    } else if let Some(rgb) = el.attr(doc, "rgb") {
        c.set_argb(umya_spreadsheet::Color::hex_to_argb8(rgb.trim())?);
    } else if let Some(i) = num("indexed") {
        c.set_indexed(i as u32);
    } else {
        c.set_theme_index(num("theme")? as u32);
        if let Some(tint) = num("tint") {
            c.set_tint(tint);
        }
    }
    crate::book::cond::given(&c)
        .and_then(|c| crate::book::view::css_color(&c, theme))
        .map(|s| s.to_ascii_uppercase())
}

/// The formats of the styles' `dxfs`, as the edits give them (`color`, `fill`, `bold`, ...).
fn dxfs_of(styles: &str, theme: &Theme) -> Vec<Json> {
    let Some(root) = scan::tree(styles, &[]) else {
        return Vec::new();
    };
    let Some(list) = root.child("dxfs") else {
        return Vec::new();
    };
    list.children
        .iter()
        .filter(|c| c.local() == "dxf")
        .map(|d| {
            let mut f = serde_json::Map::new();
            if let Some(font) = d.child("font") {
                for (tag, key) in [("b", "bold"), ("i", "italic"), ("strike", "strike")] {
                    if let Some(t) = font.child(tag) {
                        let off = matches!(t.attr(styles, "val").as_deref(), Some("0" | "false"));
                        f.insert(key.into(), json!(!off));
                    }
                }
                if let Some(u) = font.child("u") {
                    let u = u.attr(styles, "val").unwrap_or_else(|| "single".into());
                    f.insert("underline".into(), json!(u));
                }
                if let Some(c) = rgb_of(styles, font.child("color"), theme) {
                    f.insert("color".into(), json!(c));
                }
            }
            if let Some(code) = d.child("numFmt").and_then(|n| n.attr(styles, "formatCode")) {
                f.insert("numberFormat".into(), json!(code));
            }
            if let Some(p) = d.child("fill").and_then(|x| x.child("patternFill")) {
                let kind = p.attr(styles, "patternType").unwrap_or_default();
                if COND_PATTERNS.contains(&kind.as_str()) {
                    f.insert("pattern".into(), json!(kind));
                    if let Some(c) = rgb_of(styles, p.child("fgColor"), theme) {
                        f.insert("patternColor".into(), json!(c));
                    }
                    if let Some(c) = rgb_of(styles, p.child("bgColor"), theme) {
                        f.insert("fill".into(), json!(c));
                    }
                } else if let Some(c) = rgb_of(styles, p.child("bgColor"), theme)
                    .or_else(|| rgb_of(styles, p.child("fgColor"), theme))
                {
                    f.insert("fill".into(), json!(c));
                }
            }
            if let Some(b) = d.child("border") {
                let mut sides = serde_json::Map::new();
                for name in COND_SIDES {
                    if let Some(side) = b.child(name)
                        && let Some(style) = side.attr(styles, "style")
                        && style != "none"
                    {
                        let mut line = json!({ "style": style });
                        if let Some(c) = rgb_of(styles, side.child("color"), theme) {
                            line["color"] = json!(c);
                        }
                        sides.insert(name.into(), line);
                    }
                }
                if !sides.is_empty() {
                    f.insert("borders".into(), Json::Object(sides));
                }
            }
            Json::Object(f)
        })
        .collect()
}

/// The values (`cfvo`) of a bar, a scale or an icon set, as the edits give them: `{ type,
/// value, gte }` (a formula with `=`; Excel 2010's `autoMin` / `autoMax` as `auto`).
fn thresholds_of(text: &str, el: &El) -> Json {
    Json::Array(
        el.children
            .iter()
            .filter(|c| c.local() == "cfvo")
            .map(|c| {
                let kind = match c.attr(text, "type").unwrap_or_default().as_str() {
                    "autoMin" | "autoMax" => "auto".to_string(),
                    k => k.to_string(),
                };
                // (Excel 2010's in `<xm:f>`.)
                let val = c
                    .attr(text, "val")
                    .or_else(|| c.child("f").map(|f| f.text(text)))
                    .unwrap_or_default();
                let value = match kind.as_str() {
                    "min" | "max" | "auto" => String::new(),
                    "formula" => format!("={val}"),
                    _ if val.trim().parse::<f64>().is_err() && !val.is_empty() => format!("={val}"),
                    _ => val,
                };
                let gte = !matches!(c.attr(text, "gte").as_deref(), Some("0" | "false"));
                json!({ "type": kind, "value": value, "gte": gte })
            })
            .collect(),
    )
}

/// A rule as the grid's dialog lists and edits it: its settings as a `conditional` edit gives
/// them, `range`, `format`, `stop`, and whether the dialog can edit it (`editable`). `half`: its
/// half in the sheet's `extLst` (a data bar's look).
fn describe(doc: &str, f: &Found, half: Option<&Found>, dxfs: &[Json], theme: &Theme) -> Json {
    let text = &doc[f.rule.clone()];
    let Some(r) = scan::tree(text, &[]) else {
        return json!({ "id": f.id, "type": "", "range": f.sqref, "editable": false });
    };
    let attr = |n: &str| r.attr(text, n);
    let on = |n: &str| matches!(attr(n).as_deref(), Some("1" | "true"));
    let kind = attr("type").unwrap_or_default();
    let ext = f.id.starts_with('x');
    let mut j = json!({ "id": f.id, "type": kind, "range": f.sqref, "stop": on("stopIfTrue") });
    let formulas: Vec<String> = r
        .children
        .iter()
        .filter(|c| matches!(c.local(), "formula" | "f"))
        .map(|c| c.text(text).trim().to_string())
        .collect();
    match kind.as_str() {
        "cellIs" => {
            j["operator"] = json!(attr("operator").unwrap_or_else(|| "between".into()));
            j["values"] = json!(
                formulas
                    .iter()
                    .map(|f| if f.parse::<f64>().is_ok() {
                        f.clone()
                    } else {
                        format!("={f}")
                    })
                    .collect::<Vec<_>>()
            );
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
            j["text"] = json!(attr("text").unwrap_or_default())
        }
        "top10" => {
            j["rank"] = json!(
                attr("rank")
                    .and_then(|n| n.parse::<u32>().ok())
                    .unwrap_or(10)
            );
            j["bottom"] = json!(on("bottom"));
            j["percent"] = json!(on("percent"));
        }
        "aboveAverage" => {
            j["below"] = json!(matches!(
                attr("aboveAverage").as_deref(),
                Some("0" | "false")
            ));
            j["equal"] = json!(on("equalAverage"));
            j["stdDev"] = json!(
                attr("stdDev")
                    .and_then(|n| n.parse::<u32>().ok())
                    .unwrap_or(0)
            );
        }
        "timePeriod" => j["period"] = json!(attr("timePeriod").unwrap_or_default()),
        "dataBar" => {
            let bar = r.child("dataBar");
            let color = bar.and_then(|b| {
                rgb_of(text, b.child("color"), theme)
                    .or_else(|| rgb_of(text, b.child("fillColor"), theme))
            });
            j["colors"] = json!(color.iter().collect::<Vec<_>>());
            if let Some(b) = bar {
                j["thresholds"] = thresholds_of(text, b);
                j["barOnly"] = json!(matches!(
                    b.attr(text, "showValue").as_deref(),
                    Some("0" | "false")
                ));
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
            let half = half.map(|h| &doc[h.rule.clone()]);
            if let Some(t) = half
                && let Some(b) = scan::tree(t, &[]).as_ref().and_then(|h| h.child("dataBar"))
            {
                let on = |n: &str| b.attr(t, n);
                j["solid"] = json!(matches!(on("gradient").as_deref(), Some("0" | "false")));
                if matches!(on("border").as_deref(), Some("1" | "true")) {
                    j["barBorder"] =
                        json!(rgb_of(t, b.child("borderColor"), theme).or(color.clone()));
                }
                if let Some(d) = on("direction") {
                    j["direction"] = json!(d);
                }
                j["negativeFillSame"] = json!(matches!(
                    on("negativeBarColorSameAsPositive").as_deref(),
                    Some("1" | "true")
                ));
                // (The schema's: the positive's border.)
                j["negativeBorderSame"] = json!(!matches!(
                    on("negativeBarBorderColorSameAsPositive").as_deref(),
                    Some("0" | "false")
                ));
                for (key, tag) in [
                    ("negativeFill", "negativeFillColor"),
                    ("negativeBorder", "negativeBorderColor"),
                    ("axisColor", "axisColor"),
                ] {
                    if let Some(c) = rgb_of(t, b.child(tag), theme) {
                        j[key] = json!(c);
                    }
                }
                if let Some(a) = on("axisPosition") {
                    j["axis"] = json!(a);
                }
                if b.children.iter().filter(|c| c.local() == "cfvo").count() == 2 {
                    j["thresholds"] = thresholds_of(t, b);
                }
            }
        }
        "colorScale" => {
            if let Some(cs) = r.child("colorScale") {
                j["thresholds"] = thresholds_of(text, cs);
                j["colors"] = json!(
                    cs.children
                        .iter()
                        .filter(|c| c.local() == "color")
                        .map(|c| rgb_of(text, Some(c), theme).unwrap_or_else(|| "#FFFFFF".into()))
                        .collect::<Vec<_>>()
                );
            }
        }
        "iconSet" => {
            if let Some(is) = r.child("iconSet") {
                let at = |n: &str| is.attr(text, n);
                j["icons"] = json!(at("iconSet").unwrap_or_else(|| "3TrafficLights1".into()));
                j["reverse"] = json!(matches!(at("reverse").as_deref(), Some("1" | "true")));
                j["iconOnly"] = json!(matches!(at("showValue").as_deref(), Some("0" | "false")));
                j["thresholds"] = thresholds_of(text, is);
            }
        }
        _ => {}
    }
    if let Some(d) = attr("dxfId")
        .and_then(|d| d.parse::<usize>().ok())
        .and_then(|d| dxfs.get(d))
    {
        j["format"] = d.clone();
    }
    let known = COND_KINDS.contains(&kind.as_str())
        && (kind != "iconSet"
            || ICON_SETS
                .iter()
                .any(|(s, _)| j["icons"].as_str() == Some(s)));
    // Of the extLst alone: an icon set of Excel 2010 (not one of icons chosen one by one).
    let x14_icons = kind == "iconSet"
        && j["icons"].as_str().is_some_and(|s| X14_ICONS.contains(&s))
        && r.child("iconSet").is_some_and(|is| {
            !matches!(is.attr(text, "custom").as_deref(), Some("1" | "true"))
                && !is.children.iter().any(|c| c.local() == "cfIcon")
        });
    j["editable"] = json!(known && (!ext || x14_icons));
    j
}

/// The conditional formats of the sheets of the workbook file, by the names of the sheets, as
/// the grid's "ルールの管理" lists them (in priority order).
pub(crate) fn rules_of(bytes: &[u8], theme: &Theme) -> Result<HashMap<String, Vec<Json>>> {
    let mut pack = Pack::open(bytes)?;
    let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let parts = sheet_parts(&mut pack, &workbook)?;
    let dxfs = pack
        .text("xl/styles.xml")?
        .map(|s| dxfs_of(&s, theme))
        .unwrap_or_default();
    let mut out = HashMap::new();
    for (name, part) in parts {
        let Some(doc) = pack.find(&part).and_then(|p| pack.text(&p).ok().flatten()) else {
            continue;
        };
        if !doc.contains("conditionalFormatting") {
            continue;
        }
        let Ok(root) = tree(&doc, &part) else {
            continue;
        };
        let Ok(rules) = find(&doc, &root) else {
            continue;
        };
        let list: Vec<Json> = rules
            .listed()
            .into_iter()
            .map(|f| describe(&doc, f, rules.half(f), &dxfs, theme))
            .collect();
        if !list.is_empty() {
            out.insert(name, list);
        }
    }
    Ok(out)
}

/// The priorities of the rules of cell values (`cellIs`) that do not say their `operator`, by
/// the names of the sheets: `between`, as the dialog reads them (umya-spreadsheet reads them
/// as `lessThan`).
pub(crate) fn unsaid_operators(bytes: &[u8]) -> Result<HashMap<String, Vec<i64>>> {
    let mut pack = Pack::open(bytes)?;
    let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let mut out = HashMap::new();
    for (name, part) in sheet_parts(&mut pack, &workbook)? {
        let Some(doc) = pack.find(&part).and_then(|p| pack.text(&p).ok().flatten()) else {
            continue;
        };
        if !doc.contains("cellIs") {
            continue;
        }
        let Ok(root) = tree(&doc, &part) else {
            continue;
        };
        let Ok(rules) = find(&doc, &root) else {
            continue;
        };
        let list: Vec<i64> = rules
            .main
            .iter()
            .filter(|f| {
                let open = scan::tags(&doc, f.rule.start).next();
                open.is_some_and(|t| {
                    let at = t.start..t.end;
                    scan::attr(&doc, at.clone(), "type").as_deref() == Some("cellIs")
                        && scan::attr(&doc, at, "operator").is_none()
                })
            })
            .map(|f| f.priority)
            .collect();
        if !list.is_empty() {
            out.insert(name, list);
        }
    }
    Ok(out)
}

/// A rule as the dialog leaves it: one of the sheet's (`id`, as [`rules_of`] lists it) or a new
/// one; its ranges and "停止" changed, or (`rule`) edited.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Managed {
    pub id: Option<String>,
    pub ranges: Option<Vec<RangeRef>>,
    pub stop: Option<bool>,
    pub rule: Option<CondRule>,
}

/// A start tag (or a whole element's text) with an attribute set.
fn with_attr(tag: &str, name: &str, value: &str) -> String {
    let end = tag.find('>').map_or(tag.len(), |i| i + 1);
    let mut edits = Edits::default();
    scan::set_attr(tag, 0..end, name, value, &mut edits);
    edits.apply(tag)
}

/// The file with the conditional formats of the sheet `sheet` as `rules` lists them, the first
/// first in priority: those of the sheet it does not list are deleted.
pub(super) fn manage(bytes: &[u8], sheet: &str, rules: &[Managed]) -> Result<Vec<u8>> {
    let mut s = Sheet::open(bytes, sheet)?;
    let sdoc = s.doc.clone();
    let root = tree(&sdoc, &s.part)?;
    let p = scan::prefix(root.name).to_string();
    let found = find(&sdoc, &root)?;
    let listed = found.listed();
    let mut seen = HashSet::new();
    for m in rules {
        match &m.id {
            Some(id) => {
                if !listed.iter().any(|f| &f.id == id) {
                    return Err(ras_i18n::trf!(
                        "条件付き書式のルール `{id}` はありません",
                        "There is no conditional format rule `{id}`"
                    ));
                }
                if !seen.insert(id.clone()) {
                    return Err(ras_i18n::trf!(
                        "条件付き書式のルール `{id}` が 2 回あります",
                        "The conditional format rule `{id}` appears twice"
                    ));
                }
            }
            None if m.rule.is_none() => {
                return Err(ras_i18n::tr!(
                    "新しいルール（`id` の無いもの）には `type` がありません",
                    "A new rule (one without `id`) has no `type`"
                )
                .into());
            }
            None if m.ranges.is_none() => {
                return Err(ras_i18n::tr!(
                    "新しいルールの `range` がありません",
                    "A new rule has no `range`"
                )
                .into());
            }
            None => {}
        }
        if let Some(r) = &m.rule {
            r.check()?;
        }
        if m.ranges.as_ref().is_some_and(Vec::is_empty) {
            return Err(ras_i18n::tr!(
                "ルールの適用先がありません",
                "The rule applies to no range"
            )
            .into());
        }
    }
    let mut styles: Option<String> = None;
    let mut main = String::new();
    // The halves in the extLst kept: (the rule, its priority or None, its ranges); those of the
    // rules written (a data bar's half, an icon set of Excel 2010).
    let mut ext_kept: Vec<(&Found, Option<usize>, String)> = Vec::new();
    let mut ext_new: Vec<String> = Vec::new();
    let mut ids = Ids::new(&sdoc);
    for (i, m) in rules.iter().enumerate() {
        let priority = i + 1;
        let f =
            m.id.as_ref()
                .and_then(|id| listed.iter().find(|f| &f.id == id).copied());
        let sqref_now = match (&m.ranges, f) {
            (Some(r), _) => sqref(r),
            (None, Some(f)) => f.sqref.clone(),
            (None, None) => unreachable!(),
        };
        let main_cf = f.filter(|f| f.id.starts_with('m'));
        let open = |f: Option<&Found>| match f {
            Some(f) => (
                with_attr(&sdoc[f.cf_open.clone()], "sqref", &sqref_now),
                f.cf_name.clone(),
            ),
            None => (
                format!(
                    "<{p}conditionalFormatting sqref=\"{}\">",
                    scan::escape(&sqref_now)
                ),
                format!("{p}conditionalFormatting"),
            ),
        };
        if let Some(rule) = &m.rule {
            let mut rule = rule.clone();
            if let Some(stop) = m.stop {
                rule.stop = stop;
            }
            let dxf = match &rule.format {
                Some(fmt) if rule.formats() => {
                    let doc = match styles.take() {
                        Some(d) => d,
                        None => s.text("xl/styles.xml")?.ok_or(ras_i18n::tr!(
                            "ブックに xl/styles.xml がありません",
                            "The workbook has no xl/styles.xml"
                        ))?,
                    };
                    let (doc, id) = with_dxf(&doc, &dxf_xml(fmt, &doc))?;
                    styles = Some(doc);
                    Some(id)
                }
                _ => None,
            };
            let first = ranges(&sqref_now)
                .first()
                .map_or(CellRef { row: 0, col: 0 }, |r| r.start);
            let x14 = (rule.x14_only() || rule.x14_half()).then(|| ids.next());
            if let Some(id) = &x14 {
                ext_new.push(x14_xml(
                    &rule,
                    id,
                    rule.x14_only().then_some(priority),
                    &sqref_now,
                ));
            }
            if rule.x14_only() {
                continue;
            }
            let (head, name) = open(main_cf);
            main.push_str(&format!(
                "{head}{}</{name}>",
                rule_xml(&p, &rule, dxf, first, priority, x14.as_deref())
            ));
            continue;
        }
        let f = f.expect("checked");
        if f.id.starts_with('x') {
            ext_kept.push((f, Some(priority), sqref_now));
            continue;
        }
        let mut text = with_attr(&sdoc[f.rule.clone()], "priority", &priority.to_string());
        if let Some(stop) = m.stop {
            text = with_attr(&text, "stopIfTrue", if stop { "1" } else { "0" });
        }
        let (head, name) = open(Some(f));
        main.push_str(&format!("{head}{text}</{name}>"));
        if let Some(half) = found.half(f) {
            ext_kept.push((half, None, sqref_now));
        }
    }
    if let Some(doc) = styles {
        s.put("xl/styles.xml", doc);
    }
    let mut edits = Edits::default();
    match found.cfs.split_first() {
        Some((first, rest)) => {
            edits.replace(first.clone(), main);
            for cf in rest {
                edits.replace(cf.clone(), "");
            }
        }
        None if !main.is_empty() => edits.insert(place(&root, "conditionalFormatting"), main),
        None => {}
    }
    // The extLst's: those kept, then those written.
    let mut x14 = String::new();
    for (f, priority, refs) in &ext_kept {
        let mut text = sdoc[f.rule.clone()].to_string();
        if let Some(n) = priority {
            text = with_attr(&text, "priority", &n.to_string());
        }
        x14.push_str(&format!(
            "{}{text}<{tag}>{}</{tag}></{}>",
            &sdoc[f.cf_open.clone()],
            scan::escape(refs),
            f.cf_name,
            tag = f.sqref_tag
        ));
    }
    for el in &ext_new {
        x14.push_str(el);
    }
    match (&found.ext_list, found.ext_cfs.split_first()) {
        (Some(list), Some(((_, first), rest))) => {
            if !x14.is_empty() {
                edits.replace(first.clone(), x14);
                for (ext, _) in rest {
                    edits.replace(ext.clone(), "");
                }
            } else if found.ext_cfs.len() == found.ext_count {
                edits.replace(list.clone(), "");
            } else {
                for (ext, _) in &found.ext_cfs {
                    edits.replace(ext.clone(), "");
                }
            }
        }
        _ if !x14.is_empty() => put_x14(&sdoc, &root, &p, &x14, &mut edits)?,
        _ => {}
    }
    if edits.is_empty() {
        return Ok(bytes.to_vec());
    }
    let doc = edits.apply(&sdoc);
    tree(&doc, &s.part)?;
    s.finish(Some(doc))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_dialog_reads_colors_as_the_grid_draws_them() {
        let book = umya_spreadsheet::new_file();
        let theme = book.theme();
        let styles = r#"<styleSheet><dxfs count="1"><dxf><font><color theme="4" tint="-0.25"/></font><fill><patternFill><bgColor indexed="10"/></patternFill></fill><border><left style="thin"><color auto="1"/></left></border></dxf></dxfs></styleSheet>"#;
        let f = &dxfs_of(styles, theme)[0];
        let mut accent = umya_spreadsheet::Color::default();
        accent.set_theme_index(4).set_tint(-0.25);
        let grid = crate::book::view::css_color(&accent, theme).unwrap();
        assert_eq!(f["color"], json!(grid.to_ascii_uppercase()));
        assert_eq!(f["fill"], json!("#FF0000"));
        assert_eq!(f["borders"], json!({ "left": { "style": "thin" } }));
    }
}
