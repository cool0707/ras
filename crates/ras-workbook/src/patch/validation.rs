//! Input rules (データ > データの入力規則) put on cells, or cleared from them, as an edit says
//! them ([`Validation`]). The workbook's model puts them (`Book::set_validation`).

use gridcraft_core::RangeRef;
use serde_json::Value as Json;

use super::Result;
use crate::rules::{ERROR_STYLES, IME_MODES, OPERATORS, VALIDATION_KINDS};

/// An input rule.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Validation {
    /// `whole`, `decimal`, `list`, `date`, `time`, `textLength`, `custom`; empty: "すべての値"
    /// (a rule of messages alone).
    pub kind: String,
    /// `between` (the default), `notBetween`, `equal`, `notEqual`, `greaterThan`, `lessThan`,
    /// `greaterThanOrEqual`, `lessThanOrEqual`.
    pub operator: String,
    /// As the file has them: without `=` (`10`, `$B$1`, `"a,b,c"`, `46023`).
    pub formula1: String,
    pub formula2: String,
    /// "空白を無視する".
    pub allow_blank: bool,
    /// (A list) "ドロップダウン リストから選択する" off (the file's `showDropDown`).
    pub no_drop_down: bool,
    /// "セルを選択したときに入力時メッセージを表示する", its title and message.
    pub show_input: bool,
    pub prompt_title: String,
    pub prompt: String,
    /// "無効なデータが入力されたらエラー メッセージを表示する", its style (`stop`, `warning`,
    /// `information`), title and message.
    pub show_error: bool,
    pub error_style: String,
    pub error_title: String,
    pub error: String,
    /// 日本語入力 (`noControl`, `on`, `off`, `disabled`, `hiragana`, `fullKatakana`,
    /// `halfKatakana`, `fullAlpha`, `halfAlpha`; empty: `noControl`).
    pub ime: String,
    /// The cells it is on (read from the file; not written from here).
    pub ranges: Vec<RangeRef>,
}

impl Validation {
    /// The rule of an edit's JSON (`{ type, operator, formula1, formula2, allowBlank,
    /// inCellDropdown, showInput, promptTitle, prompt, showError, errorStyle, errorTitle,
    /// error, ime }`; the formulas as the file has them, or with `=`).
    pub fn of_json(o: &Json) -> Result<Validation> {
        let text = |k: &str| {
            o.get(k)
                .and_then(Json::as_str)
                .unwrap_or_default()
                .to_string()
        };
        let flag = |k: &str, default: bool| o.get(k).and_then(Json::as_bool).unwrap_or(default);
        let formula = |k: &str| text(k).trim().trim_start_matches('=').trim().to_string();
        let mut kind = text("type");
        if kind == "any" || kind == "none" {
            kind.clear();
        }
        let v = Validation {
            kind,
            operator: text("operator"),
            formula1: formula("formula1"),
            formula2: formula("formula2"),
            allow_blank: flag("allowBlank", true),
            no_drop_down: !flag("inCellDropdown", true),
            show_input: flag("showInput", true),
            prompt_title: text("promptTitle"),
            prompt: text("prompt"),
            show_error: flag("showError", true),
            error_style: text("errorStyle"),
            error_title: text("errorTitle"),
            error: text("error"),
            ime: text("ime"),
            ranges: Vec::new(),
        };
        v.check()?;
        Ok(v)
    }

    /// What is wrong with the rule.
    pub(crate) fn check(&self) -> Result<()> {
        let one_of = |what: &str, v: &str, list: &[&str]| {
            if v.is_empty() || list.contains(&v) {
                Ok(())
            } else {
                Err(ras_i18n::trf!(
                    "{what} `{v}` は指定できません（{}）",
                    "{what} `{v}` is not allowed ({})",
                    list.iter()
                        .filter(|x| !x.is_empty())
                        .copied()
                        .collect::<Vec<_>>()
                        .join(" / ")
                ))
            }
        };
        one_of(
            ras_i18n::tr!("入力規則の種類", "The validation type"),
            &self.kind,
            VALIDATION_KINDS,
        )?;
        one_of(
            ras_i18n::tr!("入力規則の `operator`", "The validation `operator`"),
            &self.operator,
            OPERATORS,
        )?;
        one_of(
            ras_i18n::tr!("エラー メッセージのスタイル", "The error message style"),
            &self.error_style,
            ERROR_STYLES,
        )?;
        one_of(
            ras_i18n::tr!("日本語入力", "The IME mode"),
            &self.ime,
            IME_MODES,
        )?;
        if !self.kind.is_empty() && self.formula1.is_empty() {
            return Err(match self.kind.as_str() {
                "list" => ras_i18n::tr!(
                    "リストの元の値を入力してください（`formula1`）",
                    "Enter the source of the list (`formula1`)"
                )
                .into(),
                "custom" => ras_i18n::tr!(
                    "数式を入力してください（`formula1`）",
                    "Enter a formula (`formula1`)"
                )
                .into(),
                _ => ras_i18n::tr!(
                    "値を入力してください（`formula1`）",
                    "Enter a value (`formula1`)"
                )
                .into(),
            });
        }
        if self.two() && self.formula2.is_empty() {
            return Err(ras_i18n::tr!(
                "最大値を入力してください（`formula2`）",
                "Enter the maximum (`formula2`)"
            )
            .into());
        }
        // (Excel's dialog takes 255 characters of a list's values.)
        if self.kind == "list"
            && self.formula1.starts_with('"')
            && self.formula1.chars().count() > 257
        {
            return Err(ras_i18n::tr!(
                "リストの元の値は 255 文字までです",
                "The source of a list is at most 255 characters"
            )
            .into());
        }
        for (what, v, max) in [
            (
                ras_i18n::tr!("入力時メッセージのタイトル", "The input message title"),
                &self.prompt_title,
                32,
            ),
            (
                ras_i18n::tr!("入力時メッセージ", "The input message"),
                &self.prompt,
                255,
            ),
            (
                ras_i18n::tr!("エラー メッセージのタイトル", "The error message title"),
                &self.error_title,
                32,
            ),
            (
                ras_i18n::tr!("エラー メッセージ", "The error message"),
                &self.error,
                225,
            ),
        ] {
            if v.chars().count() > max {
                return Err(ras_i18n::trf!(
                    "{what}は {max} 文字までです",
                    "{what} is at most {max} characters"
                ));
            }
        }
        Ok(())
    }

    /// The rule compares with two values (between, not between).
    pub(crate) fn two(&self) -> bool {
        matches!(
            self.kind.as_str(),
            "whole" | "decimal" | "date" | "time" | "textLength"
        ) && matches!(self.operator.as_str(), "" | "between" | "notBetween")
    }

    /// The rule compares the cell's value with values (an operator applies).
    pub(crate) fn compares(&self) -> bool {
        matches!(
            self.kind.as_str(),
            "whole" | "decimal" | "date" | "time" | "textLength"
        )
    }

    /// The operator as the rule means it (`between` when the file has none).
    pub fn op(&self) -> &str {
        if self.operator.is_empty() {
            "between"
        } else {
            &self.operator
        }
    }

    /// The rule for the grid: `{ ranges, type, operator, formula1, formula2, allowBlank,
    /// inCellDropdown, showInput, promptTitle, prompt, showError, errorStyle, errorTitle,
    /// error, ime }` (the formulas as the file has them).
    pub fn to_json(&self) -> Json {
        serde_json::json!({
            "ranges": self.ranges.iter().map(|r| serde_json::json!([r.start.row, r.start.col, r.end.row, r.end.col])).collect::<Vec<_>>(),
            "type": if self.kind.is_empty() { "any" } else { self.kind.as_str() },
            "operator": self.op(),
            "formula1": self.formula1,
            "formula2": self.formula2,
            "allowBlank": self.allow_blank,
            "inCellDropdown": !self.no_drop_down,
            "showInput": self.show_input,
            "promptTitle": self.prompt_title,
            "prompt": self.prompt,
            "showError": self.show_error,
            "errorStyle": if self.error_style.is_empty() { "stop" } else { self.error_style.as_str() },
            "errorTitle": self.error_title,
            "error": self.error,
            "ime": if self.ime.is_empty() { "noControl" } else { self.ime.as_str() },
        })
    }
}
