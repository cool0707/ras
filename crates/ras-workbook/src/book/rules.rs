//! The tables (`ListObjects`) and the input rules (`Range.Validation`) of a sheet, read for the
//! stand-in for Excel from the file as the program has changed it (umya-spreadsheet's
//! worksheet), and the input rules added and deleted (`Validation.Add` / `Delete`).

use serde_json::{Value as Json, json};
use umya_spreadsheet::structs::office2010::excel::DataValidation as DataValidation2010;
use umya_spreadsheet::{
    DataValidation, DataValidationErrorStyleValues, DataValidationImeModeValues,
    DataValidationOperatorValues, DataValidationValues, DataValidations, EnumTrait,
};

use crate::patch::Validation;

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
    pub(super) fn fix_operators(&mut self, data: &[u8]) {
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

/// `#RRGGBB` as umya-spreadsheet takes it (`FFRRGGBB`).
fn argb(css: &str) -> String {
    format!("FF{}", css.trim_start_matches('#').to_ascii_uppercase())
}

impl Book {
    /// The conditional formats of sheet `si` (not the Excel 2010 ones), changed by `f`.
    fn change_conditions(
        &mut self,
        si: usize,
        f: impl FnOnce(&mut Vec<umya_spreadsheet::ConditionalFormatting>) -> Result<()>,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let mut list = ws.conditional_formatting_collection().to_vec();
        f(&mut list)?;
        list.retain(|cf| {
            !cf.conditional_collection().is_empty()
                && !cf.sequence_of_references().get_sqref().trim().is_empty()
        });
        ws.set_conditional_formatting_collection(list);
        Ok(())
    }

    /// Adds a rule on the cells of `r` (`FormatConditions.Add`): `{ type: "cellIs" |
    /// "expression", operator, formula1, formula2 }`, after the others (the lowest priority).
    /// Returns its priority.
    pub fn add_condition(&mut self, si: usize, r: RangeRef, rule: &Json) -> Result<i32> {
        use std::str::FromStr;
        use umya_spreadsheet::{
            ConditionalFormatValues, ConditionalFormatting, ConditionalFormattingOperatorValues,
            ConditionalFormattingRule, Formula,
        };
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
        let text = |k: &str| rule[k].as_str().unwrap_or_default().to_string();
        let mut x = ConditionalFormattingRule::default();
        let kind = text("type");
        x.set_type(ConditionalFormatValues::from_str(&kind).map_err(|_| {
            ras_i18n::trf!(
                "条件付き書式の種類 {kind} は作れません",
                "Cannot make a conditional format of the kind {kind}"
            )
        })?);
        if kind == "cellIs" {
            let op = text("operator");
            x.set_operator(
                ConditionalFormattingOperatorValues::from_str(&op)
                    .unwrap_or(ConditionalFormattingOperatorValues::Between),
            );
        }
        for k in ["formula1", "formula2"] {
            let f = text(k);
            if !f.is_empty() {
                let mut formula = Formula::default();
                formula.set_string_value(f);
                x.add_formula_collection(formula);
            }
        }
        x.set_priority(priority);
        x.set_style(umya_spreadsheet::Style::default());
        self.change_conditions(si, |list| {
            let mut cf = ConditionalFormatting::default();
            cf.set_sequence_of_references(refs(&[r]));
            cf.add_conditional_collection(x);
            list.push(cf);
            Ok(())
        })?;
        Ok(priority)
    }

    /// Changes the format of the rule of priority `priority`: `{ fill, color, bold, italic,
    /// numberFormat }` (colors #RRGGBB; null takes the fill or the color away).
    pub fn set_condition_format(&mut self, si: usize, priority: i32, format: &Json) -> Result<()> {
        self.change_conditions(si, |list| {
            let rule = list
                .iter_mut()
                .flat_map(|cf| cf.conditional_collection_mut().iter_mut())
                .find(|x| x.priority() == priority)
                .ok_or_else(|| {
                    ras_i18n::tr!("条件付き書式がありません", "No such conditional format")
                        .to_string()
                })?;
            let mut st = rule.style().cloned().unwrap_or_default();
            // As Excel writes a format of a rule: a solid fill is its `bgColor` alone, and the
            // font has only what the rule changes (umya-spreadsheet's `font_mut` and
            // `set_background_color` would add a font, a size and a color of their own, and a
            // solid fill of `fgColor` that Excel shows black).
            if st.font().is_none() {
                st.set_font(umya_spreadsheet::Font::default());
            }
            if let Some(v) = format.get("fill") {
                let mut fill = umya_spreadsheet::Fill::default();
                if let Some(c) = v.as_str() {
                    let mut p = umya_spreadsheet::PatternFill::default();
                    p.background_color_mut().set_argb_str(argb(c));
                    fill.set_pattern_fill(p);
                }
                st.set_fill(fill);
            }
            if let Some(c) = format.get("color").and_then(Json::as_str) {
                st.font_mut().color_mut().set_argb_str(argb(c));
            }
            if let Some(b) = format.get("bold").and_then(Json::as_bool) {
                st.font_mut().set_bold(b);
            }
            if let Some(b) = format.get("italic").and_then(Json::as_bool) {
                st.font_mut().set_italic(b);
            }
            if let Some(n) = format.get("numberFormat").and_then(Json::as_str) {
                st.numbering_format_mut().set_format_code(n);
            }
            rule.set_style(st);
            Ok(())
        })
    }

    /// Deletes the rule of priority `priority` (`FormatCondition.Delete`).
    pub fn delete_condition(&mut self, si: usize, priority: i32) -> Result<()> {
        self.change_conditions(si, |list| {
            for cf in list.iter_mut() {
                cf.conditional_collection_mut()
                    .retain(|x| x.priority() != priority);
            }
            Ok(())
        })
    }

    /// Takes the conditional formats off the cells of `r` (`FormatConditions.Delete`): the
    /// rules keep their other cells.
    pub fn delete_conditions(&mut self, si: usize, r: RangeRef) -> Result<()> {
        self.change_conditions(si, |list| {
            for cf in list.iter_mut() {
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
