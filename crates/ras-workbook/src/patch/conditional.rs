//! Conditional formats put on cells (ホーム > 条件付き書式) or cleared from them, and the rules of
//! a sheet as "条件付き書式ルールの管理" leaves them ([`Managed`]): what an edit says of them, and
//! what is wrong with it. The workbook's model makes them (`Book::put_conditional`).

use std::collections::HashSet;

use super::Result;
pub(super) use crate::rules::ICON_SETS;
use crate::rules::{COND_KINDS, OPERATORS, PERIODS, X14_ICONS};
use gridcraft_core::RangeRef;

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
    pub(crate) fn new(kind: &str, value: &str) -> Threshold {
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
    pub(crate) fn main_kind(&self, least: bool) -> &str {
        match self.kind.as_str() {
            "auto" if least => "min",
            "auto" => "max",
            k => k,
        }
    }

    /// The kind as Excel 2010's half writes it: `auto` as `autoMin` / `autoMax`.
    pub(crate) fn x14_kind(&self, least: bool) -> &str {
        match self.kind.as_str() {
            "auto" if least => "autoMin",
            "auto" => "autoMax",
            k => k,
        }
    }
}

/// The kinds of the values of bars and scales: the least's, one between, the greatest's (a
/// bar's also `auto`).
const LEAST: &[&str] = &["min", "num", "percent", "percentile", "formula"];
const BETWEEN: &[&str] = &["num", "percent", "percentile", "formula"];
const GREATEST: &[&str] = &["max", "num", "percent", "percentile", "formula"];
const BAR_LEAST: &[&str] = &["auto", "min", "num", "percent", "percentile", "formula"];
const BAR_GREATEST: &[&str] = &["auto", "max", "num", "percent", "percentile", "formula"];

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
    pub(crate) fn formats(&self) -> bool {
        !matches!(self.kind.as_str(), "dataBar" | "colorScale" | "iconSet")
    }

    /// Whether it is written in the sheet's `extLst` alone (an icon set of Excel 2010, or of
    /// icons chosen one by one).
    pub(crate) fn x14_only(&self) -> bool {
        self.kind == "iconSet"
            && (X14_ICONS.contains(&self.icons.as_str()) || !self.custom_icons.is_empty())
    }

    /// Whether it has its half in the sheet's `extLst` (a data bar, as Excel 2010 writes it).
    pub(crate) fn x14_half(&self) -> bool {
        self.kind == "dataBar"
    }

    /// A bar's values: those given, or "自動" for both.
    pub(crate) fn bar_points(&self) -> Vec<Threshold> {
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
        if !self.custom_icons.is_empty() {
            let n = ICON_SETS
                .iter()
                .find(|(s, _)| *s == self.icons)
                .map_or(3, |(_, n)| *n);
            if self.kind != "iconSet" {
                return Err(ras_i18n::tr!(
                    "`customIcons` はアイコン セットだけに指定できます",
                    "`customIcons` can be given only for icon sets"
                )
                .into());
            }
            if self.custom_icons.len() != n {
                return Err(ras_i18n::trf!(
                    "アイコン セット `{}` の `customIcons` は {n} つです",
                    "`customIcons` of the icon set `{}` are {n}",
                    self.icons
                ));
            }
            for (set, id) in &self.custom_icons {
                let of = ICON_SETS.iter().find(|(s, _)| s == set).map(|(_, n)| *n);
                if set != "NoIcons" && of.is_none_or(|count| *id >= count) {
                    return Err(ras_i18n::trf!(
                        "`customIcons` の [\"{set}\", {id}] はアイコンではありません",
                        "[\"{set}\", {id}] of `customIcons` is not an icon"
                    ));
                }
            }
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
pub(crate) fn operand(value: &str) -> String {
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
pub(crate) fn formula_of(rule: &CondRule, a: &str) -> Option<String> {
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

// ---------------------------------------------------------------------------- ルールの管理

/// A rule as the dialog leaves it: one of the sheet's (`id`, as [`rules_of`] lists it) or a new
/// one; its ranges and "停止" changed, or (`rule`) edited.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Managed {
    pub id: Option<String>,
    pub ranges: Option<Vec<RangeRef>>,
    pub stop: Option<bool>,
    pub rule: Option<CondRule>,
}

/// What is wrong with the rules as the dialog leaves them (`listed`: the ids of the sheet's
/// rules, as [`rules_of`] lists them).
pub(crate) fn check_managed(listed: &[String], rules: &[Managed]) -> Result<()> {
    let mut seen = HashSet::new();
    for m in rules {
        match &m.id {
            Some(id) => {
                if !listed.iter().any(|f| f == id) {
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
    Ok(())
}
