//! データ > 区切り位置 (`Range.TextToColumns`): the texts of one column taken apart at delimiters
//! (or at fixed widths) and entered into the cells beside them. As Excel 2021 does it:
//!
//! - What is taken apart is what the cell holds as it is typed (a formula's text, not its
//!   value); an empty cell is skipped.
//! - A piece is entered as if typed (numbers, dates, percentages, formulas are read), and gives
//!   the cell the format what is typed implies; a cell formatted as text otherwise keeps that
//!   format (with the number in it). An empty piece clears its cell. A field of the format
//!   "text" is entered as text into a cell formatted so; a field skipped is left out.
//! - The cells written over lose what they held; the formats of the source stay.

use gridcraft_core::{CellRef, RangeRef};
use serde_json::Value as Json;

use super::{Book, MAX_COLS, Read, Result, Val};

/// How a field is entered (列のデータ形式).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum FieldFormat {
    /// G/標準: as typed.
    General,
    /// 文字列.
    Text,
    /// 削除する.
    Skip,
    /// 日付: the order of the year, month and day in the text (`ymd`, `mdy`, `dmy`, `myd`,
    /// `dym`, `ydm`).
    Date([u8; 3]),
}

impl FieldFormat {
    pub fn parse(name: &str) -> Option<FieldFormat> {
        Some(match name {
            "general" => FieldFormat::General,
            "text" => FieldFormat::Text,
            "skip" => FieldFormat::Skip,
            d if d.len() == 3 && ["ymd", "mdy", "dmy", "myd", "dym", "ydm"].contains(&d) => {
                let b = d.as_bytes();
                FieldFormat::Date([b[0], b[1], b[2]])
            }
            _ => return None,
        })
    }

    /// `XlColumnDataType`: xlGeneralFormat 1, xlTextFormat 2, xlMDYFormat 3 to xlYDMFormat 8,
    /// xlSkipColumn 9.
    pub fn of_xl(n: i64) -> Option<FieldFormat> {
        Some(match n {
            1 => FieldFormat::General,
            2 => FieldFormat::Text,
            3 => FieldFormat::Date(*b"mdy"),
            4 => FieldFormat::Date(*b"dmy"),
            5 => FieldFormat::Date(*b"ymd"),
            6 => FieldFormat::Date(*b"myd"),
            7 => FieldFormat::Date(*b"dym"),
            8 => FieldFormat::Date(*b"ydm"),
            9 => FieldFormat::Skip,
            _ => return None,
        })
    }
}

/// How the texts are taken apart.
#[derive(Clone, Debug, PartialEq)]
pub struct TextColumns {
    /// Fields of fixed widths: where each field after the first starts (characters from 0).
    /// None: at the delimiters.
    pub fixed: Option<Vec<usize>>,
    pub delimiters: Vec<char>,
    /// 連続した区切り文字は 1 文字として扱う.
    pub consecutive: bool,
    /// 文字列の引用符: between two of them the delimiters are text.
    pub qualifier: Option<char>,
    /// The formats of the fields, from the first (General for those not given).
    pub formats: Vec<FieldFormat>,
}

impl Default for TextColumns {
    fn default() -> TextColumns {
        TextColumns {
            fixed: None,
            delimiters: Vec::new(),
            consecutive: false,
            qualifier: Some('"'),
            formats: Vec::new(),
        }
    }
}

impl TextColumns {
    /// As an edit and the run time write it: `{ fixedWidth: [3, 8], tab, semicolon, comma,
    /// space, other: "|", consecutive, qualifier: "\"" | "'" | "none", formats: ["general",
    /// "text", "skip", "ymd", ...] }`.
    pub fn of_json(o: &Json) -> Result<TextColumns> {
        let flag = |key: &str| o.get(key).and_then(Json::as_bool).unwrap_or(false);
        let mut delimiters = Vec::new();
        for (key, c) in [
            ("tab", '\t'),
            ("semicolon", ';'),
            ("comma", ','),
            ("space", ' '),
        ] {
            if flag(key) {
                delimiters.push(c);
            }
        }
        match o.get("other") {
            None | Some(Json::Null) | Some(Json::Bool(false)) => {}
            Some(Json::String(s)) if s.chars().count() == 1 => {
                delimiters.extend(s.chars());
            }
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`other`（その他の区切り文字）は 1 文字で指定してください",
                    "`other` (another delimiter) must be one character"
                )
                .into());
            }
        }
        let fixed = match o.get("fixedWidth") {
            None | Some(Json::Null) => None,
            Some(Json::Array(list)) => {
                let mut at: Vec<usize> = list
                    .iter()
                    .map(|v| {
                        v.as_u64().map(|n| n as usize).filter(|n| *n > 0).ok_or(ras_i18n::tr!(
                            "`fixedWidth` は区切る位置（先頭からの文字数。1 以上）の配列です",
                            "`fixedWidth` is an array of the places to break at (characters from the start, 1 or more)"
                        ))
                    })
                    .collect::<std::result::Result<_, _>>()?;
                at.sort_unstable();
                at.dedup();
                Some(at)
            }
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`fixedWidth` は区切る位置（先頭からの文字数。1 以上）の配列です",
                    "`fixedWidth` is an array of the places to break at (characters from the start, 1 or more)"
                )
                .into());
            }
        };
        let qualifier = match o.get("qualifier") {
            None | Some(Json::Null) => Some('"'),
            Some(Json::String(q)) if q == "none" || q.is_empty() => None,
            Some(Json::String(q)) if q == "\"" || q == "'" => q.chars().next(),
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`qualifier`（文字列の引用符）は \"\\\"\"・\"'\"・\"none\" のどれかです",
                    "`qualifier` (the text qualifier) is one of \"\\\"\", \"'\" and \"none\""
                )
                .into());
            }
        };
        let formats = match o.get("formats") {
            None | Some(Json::Null) => Vec::new(),
            Some(Json::Array(list)) => list
                .iter()
                .map(|v| {
                    v.as_str().and_then(FieldFormat::parse).ok_or(ras_i18n::tr!(
                        "`formats` は general・text・skip・ymd・mdy・dmy・myd・dym・ydm の配列です",
                        "`formats` is an array of general, text, skip, ymd, mdy, dmy, myd, dym and ydm"
                    ))
                })
                .collect::<std::result::Result<_, _>>()?,
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`formats` は general・text・skip・ymd・mdy・dmy・myd・dym・ydm の配列です",
                    "`formats` is an array of general, text, skip, ymd, mdy, dmy, myd, dym and ydm"
                )
                .into());
            }
        };
        Ok(TextColumns {
            fixed,
            delimiters,
            consecutive: flag("consecutive"),
            qualifier,
            formats,
        })
    }

    /// The fields of a text.
    pub fn split(&self, text: &str) -> Vec<String> {
        if let Some(breaks) = &self.fixed {
            let chars: Vec<char> = text.chars().collect();
            let mut out = Vec::new();
            let mut from = 0;
            for at in breaks.iter().copied().chain([chars.len().max(1)]) {
                if at <= from {
                    continue;
                }
                if from >= chars.len() {
                    break;
                }
                out.push(chars[from..at.min(chars.len())].iter().collect());
                from = at;
            }
            if out.is_empty() {
                out.push(String::new());
            }
            return out;
        }
        let mut out = Vec::new();
        let mut field = String::new();
        let mut quoted = false;
        let mut chars = text.chars().peekable();
        while let Some(c) = chars.next() {
            if Some(c) == self.qualifier {
                // (Two of them inside a quoted text: one of them.)
                if quoted && chars.peek() == Some(&c) {
                    field.push(c);
                    chars.next();
                } else {
                    quoted = !quoted;
                }
            } else if !quoted && self.delimiters.contains(&c) {
                out.push(std::mem::take(&mut field));
                if self.consecutive {
                    while chars.peek().is_some_and(|n| self.delimiters.contains(n)) {
                        chars.next();
                    }
                }
            } else {
                field.push(c);
            }
        }
        out.push(field);
        out
    }
}

/// A date written in the order `order` (`2026/1/2`, `1-2-26`, `20260102`) as `y/m/d`; None for
/// what is not one.
fn date_text(text: &str, order: [u8; 3]) -> Option<String> {
    let t = text.trim();
    let parts: Vec<&str> = t
        .split(['/', '-', '.', ' '])
        .filter(|p| !p.is_empty())
        .collect();
    let digits = |p: &str| {
        p.chars()
            .all(|c| c.is_ascii_digit())
            .then(|| p.parse::<u32>().ok())
            .flatten()
    };
    let nums: Vec<u32> = match parts.as_slice() {
        [a, b, c] => vec![digits(a)?, digits(b)?, digits(c)?],
        // (Without separators: two digits each, four for the year when there are eight.)
        [one] if one.len() == 6 || one.len() == 8 => {
            digits(one)?;
            let mut at = 0;
            let mut out = Vec::new();
            for part in order {
                let n = if part == b'y' && one.len() == 8 { 4 } else { 2 };
                out.push(one[at..at + n].parse().ok()?);
                at += n;
            }
            out
        }
        _ => return None,
    };
    let part = |which: u8| order.iter().position(|o| *o == which).map(|i| nums[i]);
    let (mut y, m, d) = (part(b'y')?, part(b'm')?, part(b'd')?);
    if y < 100 {
        y += if y < 30 { 2000 } else { 1900 };
    }
    ((1..=12).contains(&m) && (1..=31).contains(&d)).then(|| format!("{y}/{m}/{d}"))
}

impl Book {
    /// `Range.TextToColumns`: the texts of the cells of `source` (one column) taken apart as
    /// `how` says and entered from the cell `to` on (None: over the source). Returns the cells
    /// written (None when the texts held no cell to write).
    pub fn text_to_columns(
        &mut self,
        si: usize,
        source: RangeRef,
        to: Option<CellRef>,
        how: &TextColumns,
    ) -> Result<Option<RangeRef>> {
        self.check_sheet(si)?;
        if source.width() != 1 {
            return Err(ras_i18n::tr!(
                "一度に変換できるのは 1 列だけです。範囲には複数の行を選択できますが、列は 1 列しか選択できません。1 列だけのセル範囲を選択し、再度実行してください。",
                "Excel can only convert one column at a time. The range can be many rows tall but no more than one column wide. Try again by selecting cells in one column only."
            )
            .into());
        }
        // (No further than the cells used: a whole column is its cells with something.)
        let last = self
            .used_range(si)
            .map_or(source.start.row, |u| u.end.row)
            .min(source.end.row);
        let source = RangeRef::new(
            source.start,
            CellRef::new(last.max(source.start.row), source.start.col),
        );
        let texts: Vec<Option<String>> = self
            .get(si, source, Read::Formula)?
            .into_iter()
            .map(|row| match row.into_iter().next() {
                Some(Val::Text(t)) if !t.is_empty() => Some(t),
                Some(Val::Num(n)) | Some(Val::Date(n)) => Some(crate::patch::number(n)),
                Some(Val::Bool(b)) => Some(if b { "TRUE" } else { "FALSE" }.to_string()),
                _ => None,
            })
            .collect();
        if texts.iter().all(Option::is_none) {
            return Err(ras_i18n::tr!(
                "データが選択されていません。",
                "No data was selected to parse."
            )
            .into());
        }
        let to = to.unwrap_or(source.start);
        let mut written: Option<RangeRef> = None;
        for (i, text) in texts.iter().enumerate() {
            let Some(text) = text else { continue };
            let row = to.row + i as u32;
            let fields: Vec<(String, FieldFormat)> = how
                .split(text)
                .into_iter()
                .enumerate()
                .map(|(n, f)| {
                    (
                        f,
                        how.formats.get(n).copied().unwrap_or(FieldFormat::General),
                    )
                })
                .filter(|(_, format)| *format != FieldFormat::Skip)
                .collect();
            for (n, (field, format)) in fields.iter().enumerate() {
                let col = to.col + n as u32;
                if row >= super::MAX_ROWS || col >= MAX_COLS {
                    return Err(ras_i18n::tr!(
                        "区切った結果がシートに収まりません",
                        "The fields do not fit on the sheet"
                    )
                    .into());
                }
                let at = CellRef::new(row, col);
                let cell = RangeRef::cell(at);
                written = Some(written.map_or(cell, |w| w.union(&cell)));
                if field.is_empty() {
                    self.clear(si, cell, false)?;
                    continue;
                }
                let was_text = self.number_format_code(si, at) == "@";
                // (An apostrophe first is of the text here, not the mark of a text typed.)
                if field.starts_with('\'') && *format != FieldFormat::Text {
                    self.put_value(si, at, gridcraft_core::Value::text(field.as_str()), false);
                    continue;
                }
                match format {
                    FieldFormat::Text => {
                        if !was_text {
                            self.set_number_format_at(si, at, "@");
                        }
                        self.enter(si, at, field, false)?;
                    }
                    _ => {
                        let typed = match format {
                            FieldFormat::Date(order) => date_text(field, *order),
                            _ => None,
                        };
                        // (Read as typed even in a cell formatted as text, which keeps that
                        // format unless what is typed implies one.)
                        if was_text {
                            self.set_number_format_at(si, at, "General");
                        }
                        self.enter(si, at, typed.as_deref().unwrap_or(field), false)?;
                        if was_text && self.number_format_code(si, at) == "General" {
                            self.set_number_format_at(si, at, "@");
                        }
                    }
                }
            }
        }
        Ok(written)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn how(json: serde_json::Value) -> TextColumns {
        TextColumns::of_json(&json).unwrap()
    }

    #[test]
    fn texts_are_split_as_excel_splits_them() {
        let comma = how(serde_json::json!({ "comma": true }));
        assert_eq!(comma.split("a,,b,"), ["a", "", "b", ""]);
        assert_eq!(comma.split("\"q,1\",'s,2',z"), ["q,1", "'s", "2'", "z"]);
        assert_eq!(comma.split(" lead, trail ,x"), [" lead", " trail ", "x"]);
        let single = how(serde_json::json!({ "comma": true, "qualifier": "'" }));
        assert_eq!(single.split("\"q,1\",'s,2',z"), ["\"q", "1\"", "s,2", "z"]);
        let none = how(serde_json::json!({ "comma": true, "qualifier": "none" }));
        assert_eq!(none.split("\"q,1\",z"), ["\"q", "1\"", "z"]);
        let both = how(serde_json::json!({ "space": true, "other": "|", "consecutive": true }));
        assert_eq!(both.split("a  b||c d"), ["a", "b", "c", "d"]);
        let each = how(serde_json::json!({ "space": true, "other": "|" }));
        assert_eq!(each.split("a  b||c d"), ["a", "", "b", "", "c", "d"]);
        let fixed = how(serde_json::json!({ "fixedWidth": [3, 8] }));
        assert_eq!(fixed.split("abc12345xyz"), ["abc", "12345", "xyz"]);
        assert_eq!(fixed.split("ab"), ["ab"]);
        assert_eq!(date_text("1/2/26", *b"mdy").as_deref(), Some("2026/1/2"));
        assert_eq!(date_text("20260102", *b"ymd").as_deref(), Some("2026/1/2"));
        assert_eq!(date_text("x", *b"ymd"), None);
    }

    #[test]
    fn fields_are_entered_as_typed() {
        // (What Excel 2021 left in the cells for the same texts.)
        let mut b = Book::new_book();
        let texts = [
            "a,b,c",
            "1,2.5,x y",
            "2026/1/2,10:30,-5",
            "a,,b,",
            "001,1e3,=1+2",
            "TRUE,50%,z",
        ];
        let source = RangeRef::parse("A1:A6").unwrap();
        b.set_number_format(0, source, "@").unwrap();
        for (i, t) in texts.iter().enumerate() {
            let at = RangeRef::cell(CellRef::new(i as u32, 0));
            b.set_values(0, at, &[vec![Val::Text(t.to_string())]])
                .unwrap();
        }
        b.set_values(
            0,
            RangeRef::parse("D4").unwrap(),
            &[vec![Val::Text("old".into())]],
        )
        .unwrap();
        let written = b
            .text_to_columns(0, source, None, &how(serde_json::json!({ "comma": true })))
            .unwrap();
        assert_eq!(written.map(|r| r.a1()).as_deref(), Some("A1:D6"));
        let all = RangeRef::parse("A1:D6").unwrap();
        let t = |s: &str| Val::Text(s.into());
        // (Dates and times as their numbers.)
        let values: Vec<Vec<Val>> = b
            .get(0, all, Read::Value)
            .unwrap()
            .into_iter()
            .map(|row| {
                row.into_iter()
                    .map(|v| match v {
                        Val::Date(n) => Val::Num(n),
                        v => v,
                    })
                    .collect()
            })
            .collect();
        let n = Val::Num;
        assert_eq!(
            values,
            [
                vec![t("a"), t("b"), t("c"), Val::Empty],
                vec![n(1.0), n(2.5), t("x y"), Val::Empty],
                vec![n(46024.0), n(0.4375), n(-5.0), Val::Empty],
                vec![t("a"), Val::Empty, t("b"), Val::Empty],
                vec![n(1.0), n(1000.0), n(3.0), Val::Empty],
                vec![Val::Bool(true), n(0.5), t("z"), Val::Empty],
            ]
        );
        assert_eq!(
            b.get(0, RangeRef::parse("C5").unwrap(), Read::Formula)
                .unwrap(),
            [[t("=1+2")]]
        );
        let formats = b.get(0, all, Read::NumberFormat).unwrap();
        assert_eq!(formats[1][0], t("@"));
        // (`m/d/yyyy` is what Japanese Excel shows as `yyyy/m/d`.)
        assert_eq!(formats[2][0], t("m/d/yyyy"));
        assert_eq!(formats[2][1], t("h:mm"));
        assert_eq!(formats[5][1], t("0%"));
        // To another place, with formats of the fields; the source stays.
        b.set_values(
            0,
            RangeRef::parse("F1").unwrap(),
            &[vec![t("001,002,003,1/2/26")]],
        )
        .unwrap();
        b.text_to_columns(
            0,
            RangeRef::parse("F1").unwrap(),
            Some(CellRef::new(0, 7)),
            &how(
                serde_json::json!({ "comma": true, "formats": ["text", "skip", "general", "mdy"] }),
            ),
        )
        .unwrap();
        assert_eq!(
            b.get(0, RangeRef::parse("F1:K1").unwrap(), Read::Value)
                .unwrap(),
            [[
                t("001,002,003,1/2/26"),
                Val::Empty,
                t("001"),
                n(3.0),
                Val::Date(46024.0),
                Val::Empty
            ]]
        );
        assert_eq!(
            b.get(0, RangeRef::parse("H1").unwrap(), Read::NumberFormat)
                .unwrap(),
            [[t("@")]]
        );
        // Several columns, and nothing to take apart.
        assert!(
            b.text_to_columns(
                0,
                RangeRef::parse("A1:B2").unwrap(),
                None,
                &TextColumns::default()
            )
            .is_err()
        );
        assert!(
            b.text_to_columns(
                0,
                RangeRef::parse("M1:M3").unwrap(),
                None,
                &TextColumns::default()
            )
            .is_err()
        );
    }
}
