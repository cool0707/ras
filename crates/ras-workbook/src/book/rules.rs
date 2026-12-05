//! The tables (`ListObjects`) and the input rules (`Range.Validation`) of a sheet, read for the
//! stand-in for Excel from the file as the program has changed it (umya-spreadsheet's
//! worksheet), and the input rules added and deleted (`Validation.Add` / `Delete`).

use std::collections::HashSet;

use serde_json::{Value as Json, json};
use umya_spreadsheet::structs::office2010::excel::DataValidation as DataValidation2010;
use umya_spreadsheet::{
    ConditionalFormatting, ConditionalFormattingOperatorValues, DataValidation,
    DataValidationErrorStyleValues, DataValidationImeModeValues, DataValidationOperatorValues,
    DataValidationValues, DataValidations, EnumTrait,
};

use crate::patch::{CondFormat, CondRule, Validation};

use super::*;
use crate::rules::{ranges, sqref, subtract};

fn bounds(r: RangeRef) -> [u32; 4] {
    [
        r.start.row + 1,
        r.start.col + 1,
        r.end.row + 1,
        r.end.col + 1,
    ]
}

/// The cells of `list` as the file keeps them (umya-spreadsheet's `set_sqref` adds to what
/// there is).
fn refs(list: &[RangeRef]) -> umya_spreadsheet::SequenceOfReferences {
    let mut out = umya_spreadsheet::SequenceOfReferences::default();
    if !list.is_empty() {
        out.set_sqref(sqref(list));
    }
    out
}

/// An input rule of umya-spreadsheet as the file side has it.
fn rule_of(v: &DataValidation) -> Validation {
    let kind = match v.get_type().value_string() {
        // (umya-spreadsheet's spelling of `none`.)
        "iso_8859_8_i" | "none" => "",
        k => k,
    };
    let mut rule = Validation {
        kind: kind.to_string(),
        operator: v.operator().value_string().to_string(),
        formula1: v.formula1().to_string(),
        formula2: v.formula2().to_string(),
        allow_blank: v.allow_blank(),
        no_drop_down: v.show_drop_down(),
        show_input: v.show_input_message(),
        prompt_title: v.prompt_title().to_string(),
        prompt: v.prompt().to_string(),
        show_error: v.show_error_message(),
        error_style: v.error_style().value_string().to_string(),
        error_title: v.error_title().to_string(),
        error: v.error_message().to_string(),
        ime: v.ime_mode().value_string().to_string(),
        ranges: ranges(&v.sequence_of_references().get_sqref()),
    };
    if !rule.compares() {
        rule.operator.clear();
    }
    rule
}

/// An input rule of Excel 2010 (`x14:dataValidation`: a list on another sheet, ...) as the
/// file side has it.
fn rule_of_2010(v: &DataValidation2010) -> Validation {
    let kind = match v.get_type().value_string() {
        "iso_8859_8_i" | "none" => "",
        k => k,
    };
    let mut rule = Validation {
        kind: kind.to_string(),
        operator: v.operator().value_string().to_string(),
        formula1: v
            .formula1()
            .map(|f| f.value().formula())
            .unwrap_or_default(),
        formula2: v
            .formula2()
            .map(|f| f.value().formula())
            .unwrap_or_default(),
        allow_blank: v.allow_blank(),
        show_input: v.show_input_message(),
        prompt_title: v.prompt_title().to_string(),
        prompt: v.prompt().to_string(),
        show_error: v.show_error_message(),
        ranges: ranges(&v.reference_sequence().sqref()),
        ..Validation::default()
    };
    if !rule.compares() {
        rule.operator.clear();
    }
    rule
}

/// A rule of the file side as umya-spreadsheet keeps it, on the cells `on`.
fn umya_rule(rule: &Validation, on: &[RangeRef]) -> DataValidation {
    use std::str::FromStr;
    let mut v = DataValidation::default();
    // "すべての値" has no `type` (umya-spreadsheet would write `none` as `iso_8859_8_i`).
    if let Ok(k) = DataValidationValues::from_str(&rule.kind) {
        if !rule.kind.is_empty() {
            v.set_type(k);
        }
    }
    // Always given where it applies: umya-spreadsheet reads a missing one as `lessThan`.
    if rule.compares() {
        v.set_operator(
            DataValidationOperatorValues::from_str(rule.op())
                .unwrap_or(DataValidationOperatorValues::Between),
        );
    }
    if let Ok(s) = DataValidationErrorStyleValues::from_str(&rule.error_style) {
        v.set_error_style(s);
    }
    if !rule.ime.is_empty() && rule.ime != "noControl" {
        if let Ok(m) = DataValidationImeModeValues::from_str(&rule.ime) {
            v.set_ime_mode(m);
        }
    }
    if !rule.kind.is_empty() {
        v.set_formula1(rule.formula1.clone());
        if rule.two() {
            v.set_formula2(rule.formula2.clone());
        }
    }
    v.set_allow_blank(rule.allow_blank);
    if rule.kind == "list" && rule.no_drop_down {
        v.set_show_drop_down(true);
    }
    v.set_show_input_message(rule.show_input);
    v.set_show_error_message(rule.show_error);
    v.set_prompt_title(rule.prompt_title.clone());
    v.set_prompt(rule.prompt.clone());
    v.set_error_title(rule.error_title.clone());
    v.set_error_message(rule.error.clone());
    v.set_sequence_of_references(refs(on));
    v
}

impl Book {
    /// The tables of sheet `si`: `[{ name, range: [r1, c1, r2, c2], headerRow, totalsRow,
    /// columns, style, showAutoFilter }]` (rows and columns from 1).
    pub fn tables_of(&self, si: usize) -> Result<Json> {
        self.check_sheet(si)?;
        let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
        let list = ws
            .tables()
            .iter()
            .map(|t| {
                let (a, b) = t.area();
                let name = if t.display_name().is_empty() {
                    t.name()
                } else {
                    t.display_name()
                };
                json!({
                    "name": name,
                    "range": [a.row_num(), a.col_num(), b.row_num(), b.col_num()],
                    "headerRow": t.header_row_count() != 0,
                    "totalsRow": t.totals_row_shown() || t.totals_row_count() > 0,
                    "columns": t.columns().iter().map(|c| c.name()).collect::<Vec<_>>(),
                    "style": t.style_info().map(|s| s.name()).unwrap_or(""),
                    "showAutoFilter": t.header_row_count() != 0,
                })
            })
            .collect();
        Ok(Json::Array(list))
    }

    /// The input rules of sheet `si`, those of Excel 2010 too, as the file side gives them
    /// ([`Validation::to_json`]) but for their `ranges` (`[r1, c1, r2, c2]`, rows and columns
    /// from 1, as the stand-in gives every range).
    pub fn validations_of(&self, si: usize) -> Result<Json> {
        self.check_sheet(si)?;
        let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
        let main = ws
            .data_validations()
            .into_iter()
            .flat_map(|d| d.data_validation_list().iter().map(rule_of));
        let x14 = ws
            .data_validations_2010()
            .into_iter()
            .flat_map(|d| d.data_validation_list().iter().map(rule_of_2010));
        let list = main
            .chain(x14)
            .filter(|v| !v.ranges.is_empty())
            .map(|v| {
                let mut j = v.to_json();
                j["ranges"] = json!(v.ranges.iter().copied().map(bounds).collect::<Vec<_>>());
                j
            })
            .collect();
        Ok(Json::Array(list))
    }

    /// Gives the input rules of the file that do not say their operator `between` (what Excel
    /// leaves out, and umya-spreadsheet reads as `lessThan`), from `data`, the file.
    /// The conditional formats too ([`Book::fix_cond_operators`]).
    pub(super) fn fix_operators(&mut self, data: &[u8]) {
        self.fix_cond_operators(data);
        let Ok(rules) = crate::patch::validation_rules(data) else {
            return;
        };
        for (name, list) in rules {
            let Some(si) = self.find_sheet(&name) else {
                continue;
            };
            let Ok(ws) = self.file.sheet_mut(si) else {
                continue;
            };
            let Some(d) = ws.data_validations_mut() else {
                continue;
            };
            for v in d.data_validation_list_mut() {
                let at = ranges(&v.sequence_of_references().get_sqref());
                if list
                    .iter()
                    .any(|r| r.ranges == at && matches!(r.operator.as_str(), "" | "between"))
                {
                    v.set_operator(DataValidationOperatorValues::Between);
                }
            }
        }
    }

    /// Takes the input rules off the cells of `r` (`Validation.Delete`), those of Excel 2010
    /// too: the rules on other cells keep those.
    pub fn delete_validation(&mut self, si: usize, r: RangeRef) -> Result<()> {
        self.check_sheet(si)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let left_of = |sqref: &str| -> Vec<RangeRef> {
            ranges(sqref)
                .into_iter()
                .flat_map(|x| subtract(x, &r))
                .collect()
        };
        if let Some(d) = ws.data_validations_mut() {
            let list = d.data_validation_list_mut();
            for v in list.iter_mut() {
                let left = left_of(&v.sequence_of_references().get_sqref());
                v.set_sequence_of_references(refs(&left));
            }
            list.retain(|v| !v.sequence_of_references().get_sqref().trim().is_empty());
            if list.is_empty() {
                ws.remove_data_validations();
            }
        }
        if let Some(d) = ws.data_validations_2010_mut() {
            let list = d.data_validation_list_mut();
            for v in list.iter_mut() {
                let left = left_of(&v.reference_sequence().sqref());
                let mut seq =
                    umya_spreadsheet::structs::office::excel::ReferenceSequence::default();
                if !left.is_empty() {
                    seq.set_sqref(sqref(&left));
                }
                v.set_reference_sequence(seq);
            }
            list.retain(|v| !v.reference_sequence().sqref().trim().is_empty());
            if list.is_empty() {
                ws.remove_data_validations_2010();
            }
        }
        Ok(())
    }

    /// Gives the cells of `r` the rule `rule` (`Validation.Add`), in place of the rules they
    /// had: the JSON of an edit of the file ([`Validation::of_json`]), checked as it is.
    pub fn add_validation(&mut self, si: usize, r: RangeRef, rule: &Json) -> Result<()> {
        let rule = Validation::of_json(rule)?;
        self.delete_validation(si, r)?;
        let v = umya_rule(&rule, &[r]);
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        match ws.data_validations_mut() {
            Some(d) => {
                d.add_data_validation_list(v);
            }
            None => {
                let mut d = DataValidations::default();
                d.add_data_validation_list(v);
                ws.set_data_validations(d);
            }
        }
        Ok(())
    }
}

/// `RRGGBB` (or `#RRGGBB`) as umya-spreadsheet takes it (`FFRRGGBB`).
fn argb(rgb: &str) -> String {
    format!("FF{}", rgb.trim_start_matches('#').to_ascii_uppercase())
}

fn color(rgb: &str) -> umya_spreadsheet::Color {
    let mut c = umya_spreadsheet::Color::default();
    c.set_argb_str(argb(rgb));
    c
}

/// `st` with the format `f` (a rule's, as the edits of the file give it): what `f` leaves None
/// stays as it was. As Excel writes a format of a rule (and the edits): a fill without a pattern
/// is its `bgColor` alone, and the font has only what the rule changes (umya-spreadsheet's
/// `font_mut` and `set_background_color` would add a font, a size and a color of their own,
/// and a solid fill of `fgColor` that Excel shows black).
fn put_format(st: &mut umya_spreadsheet::Style, f: &CondFormat) {
    use std::str::FromStr;
    if st.font().is_none() {
        st.set_font(umya_spreadsheet::Font::default());
    }
    let font = st.font_mut();
    if let Some(b) = f.bold {
        font.set_bold(b);
    }
    if let Some(b) = f.italic {
        font.set_italic(b);
    }
    if let Some(b) = f.strike {
        font.set_strikethrough(b);
    }
    if let Some(u) = &f.underline {
        font.set_underline(u.clone());
    }
    if let Some(c) = &f.color {
        font.set_color(color(c));
    }
    if let Some(n) = &f.number_format {
        st.numbering_format_mut().set_format_code(n);
    }
    if f.fill.is_some() || f.pattern.is_some() {
        let mut p = umya_spreadsheet::PatternFill::default();
        if let Some(t) = &f.pattern {
            if let Ok(t) = umya_spreadsheet::PatternValues::from_str(t) {
                p.set_pattern_type(t);
            }
            if let Some(c) = &f.pattern_color {
                p.set_foreground_color(color(c));
            }
        }
        if let Some(c) = &f.fill {
            p.set_background_color(color(c));
        }
        let mut fill = umya_spreadsheet::Fill::default();
        fill.set_pattern_fill(p);
        st.set_fill(fill);
    }
    for (i, side) in f.sides.iter().enumerate() {
        let Some((style, c)) = side else {
            continue;
        };
        let borders = st.borders_mut();
        let b = match i {
            0 => borders.left_mut(),
            1 => borders.right_mut(),
            2 => borders.top_mut(),
            _ => borders.bottom_mut(),
        };
        b.set_border_style(style.clone());
        if let Some(c) = c {
            b.set_color(color(c));
        }
    }
}

/// The ids that join the rules of a sheet to their halves of Excel 2010 (a data bar's).
fn halves(list: &[ConditionalFormatting]) -> HashSet<String> {
    list.iter()
        .flat_map(|cf| cf.conditional_collection())
        .map(|x| x.ext_id().to_string())
        .filter(|id| !id.is_empty())
        .collect()
}

impl Book {
    /// Gives the rules of the file that do not say the operator of their comparison `between`
    /// (as Excel's dialog and the edits of the file read them; umya-spreadsheet reads
    /// `lessThan`), from `data`, the file.
    fn fix_cond_operators(&mut self, data: &[u8]) {
        let Ok(rules) = crate::patch::unsaid_operators(data) else {
            return;
        };
        for (name, list) in rules {
            let Some(si) = self.find_sheet(&name) else {
                continue;
            };
            let Ok(ws) = self.file.sheet_mut(si) else {
                continue;
            };
            let mut all = ws.conditional_formatting_collection().to_vec();
            for x in all
                .iter_mut()
                .flat_map(|cf| cf.conditional_collection_mut())
            {
                if list.contains(&i64::from(x.priority())) {
                    x.set_operator(ConditionalFormattingOperatorValues::Between);
                }
            }
            ws.set_conditional_formatting_collection(all);
        }
    }

    /// The conditional formats of sheet `si` changed by `f`: those of the sheet, and those of
    /// Excel 2010. A rule left without cells goes, and with it its half of Excel 2010.
    fn change_conditions(
        &mut self,
        si: usize,
        f: impl FnOnce(
            &mut Vec<ConditionalFormatting>,
            &mut Vec<ConditionalFormatting>,
            &HashSet<String>,
        ) -> Result<()>,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let mut main = ws.conditional_formatting_collection().to_vec();
        let mut ext = ws.conditional_formatting_2010_collection().to_vec();
        let before = halves(&main);
        f(&mut main, &mut ext, &before)?;
        let keep = |list: &mut Vec<ConditionalFormatting>| {
            list.retain(|cf| {
                !cf.conditional_collection().is_empty()
                    && !cf.sequence_of_references().get_sqref().trim().is_empty()
            })
        };
        keep(&mut main);
        let after = halves(&main);
        for cf in ext.iter_mut() {
            cf.conditional_collection_mut()
                .retain(|x| !before.contains(x.id()) || after.contains(x.id()));
        }
        keep(&mut ext);
        ws.set_conditional_formatting_collection(main);
        ws.set_conditional_formatting_2010_collection(ext);
        Ok(())
    }

    /// Adds a rule on the cells of `r` (`FormatConditions.Add`): `{ type: "cellIs" |
    /// "expression", operator, formula1, formula2 }` (formulas without `=`), checked as the
    /// edits of the file check a rule ([`CondRule`]); after the others (the lowest priority).
    /// Returns its priority.
    pub fn add_condition(&mut self, si: usize, r: RangeRef, rule: &Json) -> Result<i32> {
        use std::str::FromStr;
        use umya_spreadsheet::{ConditionalFormatValues, ConditionalFormattingRule, Formula};
        self.check_sheet(si)?;
        let text = |k: &str| rule[k].as_str().unwrap_or_default().trim().to_string();
        let kind = text("type");
        if !matches!(kind.as_str(), "cellIs" | "expression") {
            return Err(ras_i18n::trf!(
                "条件付き書式の種類 {kind} は作れません",
                "Cannot make a conditional format of the kind {kind}"
            ));
        }
        let mut cond = CondRule {
            kind,
            format: Some(Box::default()),
            ..CondRule::default()
        };
        let mut formulas = vec![text("formula1"), text("formula2")];
        if cond.kind == "cellIs" {
            cond.operator = text("operator");
            if cond.operator.is_empty() {
                cond.operator = "between".into();
            }
            // (A formula2 of a comparison of one value is not the rule's.)
            formulas.truncate(
                if matches!(cond.operator.as_str(), "between" | "notBetween") {
                    2
                } else {
                    1
                },
            );
        } else {
            formulas.truncate(1);
        }
        formulas.retain(|f| !f.is_empty());
        cond.values = formulas.iter().map(|f| format!("={f}")).collect();
        cond.check()?;

        let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
        let last = ws
            .conditional_formatting_collection()
            .iter()
            .chain(ws.conditional_formatting_2010_collection())
            .flat_map(|cf| cf.conditional_collection())
            .map(|x| x.priority())
            .max()
            .unwrap_or(0);
        let priority = last + 1;
        let mut x = ConditionalFormattingRule::default();
        x.set_type(ConditionalFormatValues::from_str(&cond.kind).map_err(|_| cond.kind.clone())?);
        if cond.kind == "cellIs" {
            x.set_operator(
                ConditionalFormattingOperatorValues::from_str(&cond.operator)
                    .map_err(|_| cond.operator.clone())?,
            );
        }
        for f in formulas {
            let mut formula = Formula::default();
            formula.set_string_value(f);
            x.add_formula_collection(formula);
        }
        x.set_priority(priority);
        x.set_style(umya_spreadsheet::Style::default());
        self.change_conditions(si, |main, _, _| {
            let mut cf = ConditionalFormatting::default();
            cf.set_sequence_of_references(refs(&[r]));
            cf.add_conditional_collection(x);
            main.push(cf);
            Ok(())
        })?;
        Ok(priority)
    }

    /// Changes the format of the rule of priority `priority`: the `format` of a rule of the edits
    /// of the file ([`CondFormat::of_json`]: `fill`, `color`, `bold`, `italic`, `numberFormat`,
    /// ...; colors #RRGGBB); `fill: null` takes the fill away.
    pub fn set_condition_format(&mut self, si: usize, priority: i32, format: &Json) -> Result<()> {
        let change = CondFormat::of_json(format)?;
        let no_fill = format.get("fill").is_some_and(Json::is_null);
        self.change_conditions(si, |main, ext, joined| {
            let rule = main
                .iter_mut()
                .flat_map(|cf| cf.conditional_collection_mut().iter_mut())
                .chain(
                    ext.iter_mut()
                        .flat_map(|cf| cf.conditional_collection_mut().iter_mut())
                        .filter(|x| !joined.contains(x.id())),
                )
                .find(|x| x.priority() == priority)
                .ok_or_else(|| {
                    ras_i18n::tr!("条件付き書式がありません", "No such conditional format")
                        .to_string()
                })?;
            let mut st = rule.style().cloned().unwrap_or_default();
            if no_fill {
                st.set_fill(umya_spreadsheet::Fill::default());
            }
            put_format(&mut st, &change);
            rule.set_style(st);
            Ok(())
        })
    }

    /// Deletes the rule of priority `priority` (`FormatCondition.Delete`), with its half of
    /// Excel 2010.
    pub fn delete_condition(&mut self, si: usize, priority: i32) -> Result<()> {
        self.change_conditions(si, |main, ext, joined| {
            for cf in main.iter_mut() {
                cf.conditional_collection_mut()
                    .retain(|x| x.priority() != priority);
            }
            for cf in ext.iter_mut() {
                cf.conditional_collection_mut()
                    .retain(|x| joined.contains(x.id()) || x.priority() != priority);
            }
            Ok(())
        })
    }

    /// Takes the conditional formats off the cells of `r` (`FormatConditions.Delete`), those of
    /// Excel 2010 too: the rules keep their other cells.
    pub fn delete_conditions(&mut self, si: usize, r: RangeRef) -> Result<()> {
        self.change_conditions(si, |main, ext, _| {
            for cf in main.iter_mut().chain(ext.iter_mut()) {
                let left: Vec<RangeRef> = ranges(&cf.sequence_of_references().get_sqref())
                    .into_iter()
                    .flat_map(|x| subtract(x, &r))
                    .collect();
                cf.set_sequence_of_references(refs(&left));
            }
            Ok(())
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn cell(a1: &str) -> RangeRef {
        RangeRef::parse(a1).unwrap()
    }

    #[test]
    fn input_rules_are_read_added_and_taken_off_cells() {
        // (XlsxWriter writes `between` as Excel does: without the attribute.)
        let mut b = Book::open_bytes(include_bytes!("../../tests/data/edit.xlsm")).unwrap();
        let rules = b.validations_of(0).unwrap();
        assert_eq!(rules[0]["type"], "whole");
        assert_eq!(rules[0]["ranges"], json!([[2, 3, 5, 3]]));
        assert_eq!(rules[0]["operator"], "between");

        b.add_validation(
            0,
            cell("F2:F5"),
            &json!({ "type": "list", "formula1": "\"a,b\"", "prompt": "選ぶ", "ime": "hiragana" }),
        )
        .unwrap();
        b.delete_validation(0, cell("F3")).unwrap();
        let rules = b.validations_of(0).unwrap();
        let list = rules
            .as_array()
            .unwrap()
            .iter()
            .find(|r| r["type"] == "list")
            .unwrap();
        assert_eq!(list["ranges"], json!([[2, 6, 2, 6], [4, 6, 5, 6]]));
        assert_eq!(list["prompt"], "選ぶ");
        assert_eq!(list["ime"], "hiragana");
        assert_eq!(list["inCellDropdown"], true);
        // A rule again on cells that have one replaces it there.
        b.add_validation(
            0,
            cell("F2:F4"),
            &json!({ "type": "whole", "operator": "greaterThan", "formula1": "1" }),
        )
        .unwrap();
        let rules = b.validations_of(0).unwrap();
        let kinds: Vec<(&str, &Json)> = rules
            .as_array()
            .unwrap()
            .iter()
            .filter(|r| r["ranges"][0][1] == 6)
            .map(|r| (r["type"].as_str().unwrap(), &r["ranges"]))
            .collect();
        assert_eq!(
            kinds,
            [
                ("list", &json!([[5, 6, 5, 6]])),
                ("whole", &json!([[2, 6, 4, 6]]))
            ]
        );
        // A rule is checked as an edit of the file is.
        assert!(
            b.add_validation(0, cell("G1"), &json!({ "type": "whole" }))
                .is_err()
        );
        // "すべての値" (a rule of messages alone) is saved without a `type`.
        b.add_validation(0, cell("G1"), &json!({ "type": "any", "prompt": "x" }))
            .unwrap();
        let rules = b.validations_of(0).unwrap();
        assert!(rules.as_array().unwrap().iter().any(|r| r["type"] == "any"));
        let bytes = b.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let mut sheet = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/worksheets/sheet1.xml").unwrap(),
            &mut sheet,
        )
        .unwrap();
        assert!(!sheet.contains("iso_8859_8_i"), "{sheet}");
    }

    #[test]
    fn conditional_formats_are_added_formatted_and_deleted() {
        let mut b = Book::new_book();
        let p = b
            .add_condition(
                0,
                cell("A1:A10"),
                &json!({ "type": "cellIs", "operator": "greaterThan", "formula1": "5" }),
            )
            .unwrap();
        b.set_condition_format(0, p, &json!({ "fill": "#FF0000", "bold": true }))
            .unwrap();
        let q = b
            .add_condition(
                0,
                cell("B1:B10"),
                &json!({ "type": "expression", "formula1": "$B1>A1" }),
            )
            .unwrap();
        assert_eq!((p, q), (1, 2));
        let all = b.conditions_of(0).unwrap();
        assert_eq!(all[0]["operator"], "greaterThan");
        assert_eq!(all[0]["formulas"], json!(["5"]));
        assert_eq!(all[0]["format"], json!({ "fill": "#FF0000", "bold": true }));
        assert_eq!(all[1]["type"], "expression");
        // The format as Excel writes it: the fill in `bgColor`, the font with what changes.
        let bytes = b.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let mut styles = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("xl/styles.xml").unwrap(), &mut styles)
            .unwrap();
        assert!(
            styles.contains(r#"<dxf><font><b/></font><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>"#),
            "{styles}"
        );

        b.delete_conditions(0, cell("A1:A4")).unwrap();
        b.delete_condition(0, q).unwrap();
        let all = b.conditions_of(0).unwrap();
        assert_eq!(all.as_array().unwrap().len(), 1);
        assert_eq!(all[0]["ranges"], json!([[5, 1, 10, 1]]));
    }

    /// The sheet `Data` of `bytes` (a book of the edits' tests) changed by `f`.
    fn with_sheet(bytes: &[u8], f: impl Fn(&str) -> String) -> Vec<u8> {
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for i in 0..zip.len() {
            let mut file = zip.by_index(i).unwrap();
            let name = file.name().to_string();
            let mut data = Vec::new();
            std::io::Read::read_to_end(&mut file, &mut data).unwrap();
            if name.starts_with("xl/worksheets/sheet") {
                data = f(&String::from_utf8(data).unwrap()).into_bytes();
            }
            out.start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            std::io::Write::write_all(&mut out, &data).unwrap();
        }
        out.finish().unwrap().into_inner()
    }

    fn sheet_xml(b: &mut Book, si: usize) -> String {
        let bytes = b.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let mut sheet = String::new();
        std::io::Read::read_to_string(
            &mut zip
                .by_name(&format!("xl/worksheets/sheet{}.xml", si + 1))
                .unwrap(),
            &mut sheet,
        )
        .unwrap();
        sheet
    }

    #[test]
    fn conditional_formats_are_checked_as_the_edits_check_them() {
        let mut b = Book::new_book();
        let add = |b: &mut Book, rule: Json| b.add_condition(0, cell("A1:A10"), &rule);
        // Two values for `between`, a formula for `expression`, only these two kinds.
        assert!(
            add(
                &mut b,
                json!({ "type": "cellIs", "operator": "between", "formula1": "1" })
            )
            .is_err()
        );
        assert!(
            add(
                &mut b,
                json!({ "type": "cellIs", "operator": "bigger", "formula1": "1" })
            )
            .is_err()
        );
        assert!(add(&mut b, json!({ "type": "expression" })).is_err());
        assert!(add(&mut b, json!({ "type": "top10" })).is_err());
        // A formula2 of a comparison of one value is not kept.
        let p = add(
            &mut b,
            json!({ "type": "cellIs", "operator": "equal", "formula1": "1", "formula2": "2" }),
        )
        .unwrap();
        assert_eq!(b.conditions_of(0).unwrap()[0]["formulas"], json!(["1"]));
        // The format of the edits: an underline, a line struck through, a pattern, a border.
        b.set_condition_format(
            0,
            p,
            &json!({ "underline": "double", "strike": true, "borders": { "bottom": "thin" } }),
        )
        .unwrap();
        assert!(
            b.set_condition_format(0, p, &json!({ "fill": "red" }))
                .is_err()
        );
        let all = b.conditions_of(0).unwrap();
        assert_eq!(all[0]["format"]["strike"], true);
        assert_eq!(all[0]["format"]["underline"], true);
    }

    #[test]
    fn conditional_formats_of_excel_2010_are_deleted_and_the_operator_is_between() {
        let edits = r##"[
            {"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"]},
            {"op":"conditional","range":"C2:C5","type":"iconSet","icons":"3Stars"},
            {"op":"conditional","range":"D2:D5","type":"cellIs","operator":"between","values":["1","5"],"format":{"bold":true}}
        ]"##;
        let bytes = crate::patch::apply(
            include_bytes!("../../tests/data/edit.xlsm"),
            &crate::patch::parse_ops(&serde_json::from_str(edits).unwrap(), Some("Data")).unwrap(),
        )
        .unwrap();
        // (As Excel writes a comparison of `between`: without its operator.)
        let bytes = with_sheet(&bytes, |s| s.replace(r#" operator="between""#, ""));
        let mut b = Book::open_bytes(&bytes).unwrap();
        let si = b.find_sheet("Data").unwrap();
        let all = b.conditions_of(si).unwrap();
        let of = |kind: &str| {
            all.as_array()
                .unwrap()
                .iter()
                .find(|c| c["type"] == kind)
                .unwrap()
                .clone()
        };
        assert_eq!(of("cellIs")["operator"], "between");
        let stars = of("iconSet")["priority"].as_i64().unwrap() as i32;
        b.delete_conditions(si, cell("B1:B10")).unwrap();
        b.delete_condition(si, stars).unwrap();
        let sheet = sheet_xml(&mut b, si);
        assert!(!sheet.contains("dataBar"), "{sheet}");
        assert!(!sheet.contains("3Stars"), "{sheet}");
        assert!(sheet.contains("cellIs"), "{sheet}");
    }

    #[test]
    fn tables_are_read() {
        let bytes = crate::patch::apply(
            include_bytes!("../../tests/data/edit.xlsm"),
            &crate::patch::parse_ops(
                &json!({ "op": "table", "range": "A1:D5", "name": "売上" }),
                Some("Data"),
            )
            .unwrap(),
        )
        .unwrap();
        let b = Book::open_bytes(&bytes).unwrap();
        let t = b.tables_of(0).unwrap();
        assert_eq!(t[0]["name"], "売上");
        assert_eq!(t[0]["range"], json!([1, 1, 5, 4]));
        assert_eq!(t[0]["headerRow"], true);
        assert_eq!(t[0]["columns"].as_array().unwrap().len(), 4);
    }
}
