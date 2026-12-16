//! Conditional formats put on cells (ホーム > 条件付き書式), cleared from them, and the rules of a
//! sheet as "条件付き書式ルールの管理" leaves them, made on the model as the edits of the file
//! (`patch::conditional`) write them: a new rule first in priority, in a
//! `conditionalFormatting` of its own after the others; a data bar with its half of Excel 2010,
//! an icon set of Excel 2010 in that list alone.

use std::collections::HashSet;
use std::str::FromStr;

use umya_spreadsheet::{
    ColorScale, ConditionalFormatValueObject, ConditionalFormatValueObjectValues,
    ConditionalFormatValues, ConditionalFormatting, ConditionalFormattingRule, DataBar, Formula,
    IconSet, TimePeriodValues,
};

use super::*;
use crate::patch::{Managed, Threshold, check_managed, formula_of, operand};
use crate::rules::{ICON_SETS, cleared, join_halves};

/// The value `t` goes by as a `cfvo` of the kind `kind` (an icon's: with whether from it on).
fn cfvo(t: &Threshold, kind: &str, icon: bool) -> ConditionalFormatValueObject {
    let mut v = ConditionalFormatValueObject::default();
    if let Ok(k) = ConditionalFormatValueObjectValues::from_str(kind) {
        v.set_type(k);
    }
    if !matches!(kind, "min" | "max" | "autoMin" | "autoMax") {
        let x = t.value.trim();
        v.set_val(x.strip_prefix('=').unwrap_or(x).trim());
    }
    if icon && !t.gte {
        v.set_gte(false);
    }
    v
}

/// The number of icons of the set `set`.
fn icon_count(set: &str) -> usize {
    ICON_SETS
        .iter()
        .find(|(s, _)| *s == set)
        .map_or(3, |(_, n)| *n)
}

/// An icon set's values as Excel puts them: percents in equal steps.
fn icon_steps(n: usize) -> Vec<Threshold> {
    (0..n)
        .map(|i| Threshold::new("percent", &((i * 100 + n / 2) / n).to_string()))
        .collect()
}

fn kind_of(rule: &CondRule) -> Result<ConditionalFormatValues> {
    ConditionalFormatValues::from_str(&rule.kind).map_err(|_| rule.kind.clone())
}

/// The rule as one of the sheet, on cells whose first is `first`; `x14`: the id of its half of
/// Excel 2010.
fn main_rule(
    rule: &CondRule,
    first: CellRef,
    priority: i32,
    x14: Option<&str>,
) -> Result<ConditionalFormattingRule> {
    let mut x = ConditionalFormattingRule::default();
    x.set_type(kind_of(rule)?);
    if let Some(f) = rule.format.as_deref().filter(|_| rule.formats()) {
        let mut st = umya_spreadsheet::Style::default();
        put_format(&mut st, f);
        x.set_style(st);
    }
    x.set_priority(priority);
    if rule.stop {
        x.set_stop_if_true(true);
    }
    let op = |name: &str| {
        ConditionalFormattingOperatorValues::from_str(name).map_err(|_| name.to_string())
    };
    let mut formulas: Vec<String> = Vec::new();
    match rule.kind.as_str() {
        "cellIs" => {
            x.set_operator(op(&rule.operator)?);
            formulas = rule.values.iter().map(|v| operand(v)).collect();
        }
        "expression" => formulas.push(
            rule.values[0]
                .trim()
                .trim_start_matches('=')
                .trim()
                .to_string(),
        ),
        "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
            x.set_operator(op(match rule.kind.as_str() {
                "notContainsText" => "notContains",
                other => other,
            })?);
            x.set_text(rule.text.clone());
        }
        "top10" => {
            if rule.percent {
                x.set_percent(true);
            }
            if rule.bottom {
                x.set_bottom(true);
            }
            x.set_rank(rule.rank);
        }
        "aboveAverage" => {
            if rule.below {
                x.set_above_average(false);
            }
            if rule.equal {
                x.set_equal_average(true);
            }
            if rule.std_dev > 0 {
                x.set_std_dev(rule.std_dev as i32);
            }
        }
        "timePeriod" => {
            x.set_time_period(
                TimePeriodValues::from_str(&rule.period).map_err(|_| rule.period.clone())?,
            );
        }
        "dataBar" => {
            // (自動 as the least and the greatest: Excel 2010's half says it.)
            let mut bar = DataBar::default();
            for (i, t) in rule.bar_points().iter().enumerate() {
                bar.add_cfvo_collection(cfvo(t, t.main_kind(i == 0), false));
            }
            if rule.bar_only {
                bar.set_show_value(false);
            }
            bar.add_color_collection(color(&rule.colors[0]));
            x.set_data_bar(bar);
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
            let mut scale = ColorScale::default();
            for v in &t {
                scale.add_cfvo_collection(cfvo(v, &v.kind, false));
            }
            for c in &rule.colors {
                scale.add_color_collection(color(c));
            }
            x.set_color_scale(scale);
        }
        "iconSet" => {
            let mut set = IconSet::default();
            set.set_icon_set(rule.icons.clone());
            if rule.icon_only {
                set.set_show_value(false);
            }
            if rule.reverse {
                set.set_reverse(true);
            }
            let t = match rule.thresholds.as_slice() {
                [] => icon_steps(icon_count(&rule.icons)),
                t => t.to_vec(),
            };
            for v in &t {
                set.add_cfvo_collection(cfvo(v, &v.kind, true));
            }
            x.set_icon_set(set);
        }
        _ => {}
    }
    if let Some(f) = formula_of(rule, &first.a1()) {
        formulas.push(f);
    }
    for f in formulas {
        let mut formula = Formula::default();
        formula.set_text(f);
        x.add_formula_collection(formula);
    }
    if let Some(id) = x14 {
        x.set_ext_id(id);
    }
    Ok(x)
}

/// Excel 2010's half of a rule (a data bar's look), or a rule of Excel 2010 alone (an icon set
/// of its own, with its `priority`), as Excel writes them.
fn x14_rule(rule: &CondRule, id: &str, priority: Option<i32>) -> Result<ConditionalFormattingRule> {
    let mut x = ConditionalFormattingRule::default();
    x.set_type(kind_of(rule)?);
    if let Some(n) = priority {
        x.set_priority(n);
    }
    x.set_id(id);
    let or = |c: &str, default: &str| color(if c.is_empty() { default } else { c });
    if rule.kind == "dataBar" {
        let mut bar = DataBar::default();
        bar.set_min_length(0);
        bar.set_max_length(100);
        for (i, t) in rule.bar_points().iter().enumerate() {
            bar.add_cfvo_collection(cfvo(t, t.x14_kind(i == 0), false));
        }
        if let Some(c) = &rule.bar_border {
            bar.set_border(true);
            bar.set_border_color(Some(color(c)));
        }
        if rule.solid {
            bar.set_gradient(false);
        }
        if !matches!(rule.direction.as_str(), "" | "context") {
            bar.set_direction(rule.direction.clone());
        }
        if rule.negative_fill_same {
            bar.set_negative_bar_color_same_as_positive(true);
        }
        bar.set_negative_fill_color(Some(or(&rule.negative_fill, "FF0000")));
        // (The schema has a border of the positive's color: said when not.)
        if rule.bar_border.is_some() && !rule.negative_border_same {
            bar.set_negative_bar_border_color_same_as_positive(false);
            bar.set_negative_border_color(Some(or(&rule.negative_border, "FF0000")));
        }
        if !matches!(rule.axis.as_str(), "" | "automatic") {
            bar.set_axis_position(rule.axis.clone());
        }
        bar.set_axis_color(Some(or(&rule.axis_color, "000000")));
        x.set_data_bar(bar);
    } else {
        let mut set = IconSet::default();
        set.set_icon_set(rule.icons.clone());
        if rule.icon_only {
            set.set_show_value(false);
        }
        if rule.reverse {
            set.set_reverse(true);
        }
        // "アイコンを個別に指定": the icon of each step, from the least.
        if !rule.custom_icons.is_empty() {
            set.set_custom(true);
        }
        let t = match rule.thresholds.as_slice() {
            [] => icon_steps(icon_count(&rule.icons)),
            t => t.to_vec(),
        };
        for v in &t {
            set.add_cfvo_collection(cfvo(v, &v.kind, true));
        }
        for (of, id) in &rule.custom_icons {
            let mut icon = umya_spreadsheet::structs::CfIcon::default();
            icon.set_icon_set(of.clone());
            icon.set_icon_id(*id as u32);
            set.add_cf_icon_collection(icon);
        }
        x.set_icon_set(set);
    }
    Ok(x)
}

/// A conditional format of the rule `x` alone, on the cells `sqref` (`like`: one whose other
/// attributes it keeps).
fn alone(
    like: Option<&ConditionalFormatting>,
    sqref: &str,
    x: ConditionalFormattingRule,
) -> ConditionalFormatting {
    let mut cf = like.cloned().unwrap_or_default();
    let mut refs = umya_spreadsheet::SequenceOfReferences::default();
    refs.set_sqref(sqref);
    cf.set_sequence_of_references(refs);
    cf.set_conditional_collection(vec![x]);
    cf
}

/// New ids of rules of Excel 2010, not those of the sheet.
struct Ids {
    taken: HashSet<String>,
    n: u64,
}

impl Ids {
    fn of(lists: [&[ConditionalFormatting]; 2]) -> Ids {
        let taken = lists
            .into_iter()
            .flatten()
            .flat_map(|cf| cf.conditional_collection())
            .flat_map(|x| [x.id().to_string(), x.ext_id().to_string()])
            .filter(|id| !id.is_empty())
            .collect();
        Ids { taken, n: 0 }
    }

    fn next(&mut self) -> String {
        loop {
            self.n += 1;
            let id = format!("{{6F1C3A2E-8B4D-4C7A-9E5F-{:012X}}}", self.n);
            if !self.taken.contains(&id) {
                return id;
            }
        }
    }
}

/// The rule written: the sheet's half (unless it is of Excel 2010 alone), and that of Excel 2010
/// (a data bar's, an icon set of Excel 2010), on the cells `sqref`.
fn written(
    rule: &CondRule,
    sqref: &str,
    priority: i32,
    like: Option<&ConditionalFormatting>,
    ids: &mut Ids,
) -> Result<(Option<ConditionalFormatting>, Option<ConditionalFormatting>)> {
    let first = crate::rules::ranges(sqref)
        .first()
        .map_or(CellRef { row: 0, col: 0 }, |r| r.start);
    let x14 = (rule.x14_only() || rule.x14_half()).then(|| ids.next());
    let half = match &x14 {
        Some(id) => Some(alone(
            None,
            sqref,
            x14_rule(rule, id, rule.x14_only().then_some(priority))?,
        )),
        None => None,
    };
    if rule.x14_only() {
        return Ok((None, half));
    }
    let main = alone(
        like,
        sqref,
        main_rule(rule, first, priority, x14.as_deref())?,
    );
    Ok((Some(main), half))
}

impl Book {
    /// The conditional format `rule` put on the cells `on` of sheet `si`, first in priority
    /// (the rules there move down one), or, `rule` None, the rules taken off those cells (a rule
    /// left with no cells goes).
    pub(crate) fn put_conditional(
        &mut self,
        si: usize,
        on: &[RangeRef],
        rule: Option<&CondRule>,
    ) -> Result<()> {
        let Some(rule) = rule else {
            return self.change_conditions(si, |main, ext, _| {
                for cf in main.iter_mut().chain(ext.iter_mut()) {
                    if let Some(left) = cleared(&cf.sequence_of_references().sqref(), on) {
                        cf.set_sequence_of_references(refs(&left));
                    }
                }
                Ok(())
            });
        };
        rule.check()?;
        if on.is_empty() {
            return Err(ras_i18n::tr!(
                "条件付き書式を付ける範囲がありません",
                "There is no range to put the conditional format on"
            )
            .into());
        }
        self.change_conditions(si, |main, ext, _| {
            let mut ids = Ids::of([main, ext]);
            for x in main
                .iter_mut()
                .chain(ext.iter_mut())
                .flat_map(|cf| cf.conditional_collection_mut().iter_mut())
            {
                x.set_priority(x.priority() + 1);
            }
            let (sheet, half) = written(rule, &sqref(on), 1, None, &mut ids)?;
            main.extend(sheet);
            ext.extend(half);
            Ok(())
        })
    }

    /// The conditional formats of sheet `si` as "条件付き書式ルールの管理" leaves them (`rules`,
    /// the first first in priority; ids as the file's edit lists them: `m<n>` the n-th rule of
    /// the sheet, `x<n>` the n-th of Excel 2010): each in a `conditionalFormatting` of its own,
    /// those not listed deleted.
    pub(crate) fn manage_conditions(&mut self, si: usize, rules: &[Managed]) -> Result<()> {
        self.check_sheet(si)?;
        let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
        let main_cfs = ws.conditional_formatting_collection().to_vec();
        let ext_cfs = ws.conditional_formatting_2010_collection().to_vec();
        let flat = |list: &'_ [ConditionalFormatting]| -> Vec<(usize, usize)> {
            list.iter()
                .enumerate()
                .flat_map(|(c, cf)| (0..cf.conditional_collection().len()).map(move |r| (c, r)))
                .collect()
        };
        let (m, x) = (flat(&main_cfs), flat(&ext_cfs));
        let rule_at = |list: &[ConditionalFormatting], (c, r): (usize, usize)| {
            (list[c].clone(), list[c].conditional_collection()[r].clone())
        };
        let halves = join_halves(
            &m.iter()
                .map(|&(c, r)| Some(main_cfs[c].conditional_collection()[r].ext_id()))
                .collect::<Vec<_>>(),
            &x.iter()
                .map(|&(c, r)| Some(ext_cfs[c].conditional_collection()[r].id()))
                .collect::<Vec<_>>(),
        );
        let joined: HashSet<usize> = halves.iter().flatten().copied().collect();
        let mut listed: Vec<(String, i32)> = m
            .iter()
            .enumerate()
            .map(|(i, &(c, r))| {
                (
                    format!("m{i}"),
                    main_cfs[c].conditional_collection()[r].priority(),
                )
            })
            .chain(
                x.iter()
                    .enumerate()
                    .filter(|(i, _)| !joined.contains(i))
                    .map(|(i, &(c, r))| {
                        (
                            format!("x{i}"),
                            ext_cfs[c].conditional_collection()[r].priority(),
                        )
                    }),
            )
            .collect();
        listed.sort_by_key(|(_, p)| *p);
        check_managed(
            &listed.into_iter().map(|(id, _)| id).collect::<Vec<_>>(),
            rules,
        )?;

        let mut ids = Ids::of([&main_cfs, &ext_cfs]);
        let mut main = Vec::new();
        let (mut ext_kept, mut ext_new) = (Vec::new(), Vec::new());
        for (i, rule) in rules.iter().enumerate() {
            let priority = i as i32 + 1;
            // (The rule of the sheet, or of Excel 2010, it is.)
            let found = rule.id.as_deref().and_then(|id| {
                let n: usize = id.get(1..)?.parse().ok()?;
                Some((id.starts_with('m'), n))
            });
            let at = |(sheet, n): (bool, usize)| {
                if sheet {
                    rule_at(&main_cfs, m[n])
                } else {
                    rule_at(&ext_cfs, x[n])
                }
            };
            let sqref_now = match (&rule.ranges, found) {
                (Some(r), _) => sqref(r),
                (None, Some(f)) => at(f).0.sequence_of_references().sqref(),
                (None, None) => unreachable!("checked"),
            };
            if let Some(edited) = &rule.rule {
                let mut edited = edited.clone();
                if let Some(stop) = rule.stop {
                    edited.stop = stop;
                }
                let like = found.filter(|f| f.0).map(|f| at(f).0);
                let (sheet, half) =
                    written(&edited, &sqref_now, priority, like.as_ref(), &mut ids)?;
                main.extend(sheet);
                ext_new.extend(half);
                continue;
            }
            let f = found.expect("checked");
            let (cf, mut r) = at(f);
            if !f.0 {
                r.set_priority(priority);
                ext_kept.push(alone(Some(&cf), &sqref_now, r));
                continue;
            }
            r.set_priority(priority);
            if let Some(stop) = rule.stop {
                r.set_stop_if_true(stop);
            }
            main.push(alone(Some(&cf), &sqref_now, r));
            if let Some(h) = halves[f.1] {
                let (hcf, hr) = rule_at(&ext_cfs, x[h]);
                ext_kept.push(alone(Some(&hcf), &sqref_now, hr));
            }
        }
        ext_kept.extend(ext_new);
        self.change_conditions(si, |m, x, _| {
            *m = main;
            *x = ext_kept;
            Ok(())
        })
    }
}
