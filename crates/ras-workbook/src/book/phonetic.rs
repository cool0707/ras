//! Furigana of the cells as the stand-in's `Range.Phonetic`, `Phonetics`, `SetPhonetic` and
//! `Characters.PhoneticCharacters` read and give them (ROADMAP 81), as Excel 2021 does: the
//! readings are kept in the characters the cell shows them in (its `CharacterType`), and the
//! formulas that read the cell (`PHONETIC`) are calculated again.

use gridcraft_core::{CellRef, RangeRef};
use serde_json::{Value as Json, json};
use umya_spreadsheet::{PhoneticAlignment, PhoneticProperties, PhoneticType};

use super::{Book, Result, coord};

/// `XlPhoneticCharacterType` of a kind: xlKatakanaHalf 0, xlKatakana 1, xlHiragana 2,
/// xlNoConversion 3.
pub(super) fn type_number(t: PhoneticType) -> u8 {
    match t {
        PhoneticType::HalfwidthKatakana => 0,
        PhoneticType::FullwidthKatakana => 1,
        PhoneticType::Hiragana => 2,
        PhoneticType::NoConversion => 3,
    }
}

fn type_of(n: u8) -> Option<PhoneticType> {
    Some(match n {
        0 => PhoneticType::HalfwidthKatakana,
        1 => PhoneticType::FullwidthKatakana,
        2 => PhoneticType::Hiragana,
        3 => PhoneticType::NoConversion,
        _ => return None,
    })
}

/// `XlPhoneticAlignment`: xlPhoneticAlignNoControl 0, Left 1, Center 2, Distributed 3.
pub(super) fn alignment_number(a: PhoneticAlignment) -> u8 {
    match a {
        PhoneticAlignment::NoControl => 0,
        PhoneticAlignment::Left => 1,
        PhoneticAlignment::Center => 2,
        PhoneticAlignment::Distributed => 3,
    }
}

fn alignment_of(n: u8) -> Option<PhoneticAlignment> {
    Some(match n {
        0 => PhoneticAlignment::NoControl,
        1 => PhoneticAlignment::Left,
        2 => PhoneticAlignment::Center,
        3 => PhoneticAlignment::Distributed,
        _ => return None,
    })
}

/// A reading in the characters of `kind`, as Excel keeps it (`PHONETIC`'s conversion).
fn in_kind(reading: &str, kind: PhoneticType) -> String {
    gridcraft_functions::phonetic_form(reading, Some(kind.as_str()))
}

/// The font of furigana as ふりがなの設定 changes it (its フォント): None in a field keeps what
/// it is. `size` in points, `underline` Excel's kind (`none`, `single`, `double`,
/// `singleAccounting`, `doubleAccounting`), `color` `#RRGGBB` (None in it: 自動).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct PhoneticFont {
    pub name: Option<String>,
    pub size: Option<f64>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<String>,
    pub color: Option<Option<String>>,
}

impl PhoneticFont {
    /// Changes nothing.
    pub fn is_empty(&self) -> bool {
        *self == PhoneticFont::default()
    }
}

impl Book {
    /// The font of furigana by `fontId` `id`: the stylesheet's, when it is smaller than the
    /// Normal style's font, as the furigana font of a workbook Excel made is (游ゴシック 6 to the
    /// 11 of the text); else (a workbook made by another program, whose second font is another)
    /// the Normal style's font at 6/11 of its size.
    fn phonetic_font(&self, id: u32) -> Option<umya_spreadsheet::Font> {
        let normal = self.file.font_by_id(0)?;
        let size = |f: &umya_spreadsheet::Font| if f.size() > 0.0 { f.size() } else { 11.0 };
        if let Some(f) = self.file.font_by_id(id)
            && (id == 0 || size(&f) < size(&normal))
        {
            return Some(f);
        }
        let mut f = umya_spreadsheet::Font::default();
        f.set_name_with_scheme(normal.name(), normal.scheme())
            .set_size((size(&normal) * 6.0 / 11.0 * 2.0).round() / 2.0);
        f.set_font_char_set(normal.font_char_set().clone())
            .set_font_family_numbering(normal.font_family_numbering().clone());
        Some(f)
    }

    /// The font furigana are drawn in by `fontId` `id` ([`Book::phonetic_font`]):
    /// `{ name, size, b, i, u, color }` as the page draws a font.
    pub(super) fn phonetic_font_json(
        &self,
        id: u32,
        theme: &umya_spreadsheet::drawing::Theme,
    ) -> Option<Json> {
        let f = self.phonetic_font(id)?;
        let mut out =
            json!({ "name": f.name(), "size": if f.size() > 0.0 { f.size() } else { 11.0 } });
        if f.bold() {
            out["b"] = json!(true);
        }
        if f.italic() {
            out["i"] = json!(true);
        }
        let u = umya_spreadsheet::EnumTrait::value_string(f.font_underline().val());
        if u != "none" {
            out["u"] = json!(u);
        }
        if let Some(c) = super::view::css_color(f.color(), theme) {
            out["color"] = json!(c);
        }
        Some(out)
    }

    /// The font of the furigana as `Phonetic.Font` reads it: `phonetic_font_json`, with its
    /// `colorIndex` (xlColorIndexAutomatic -4105 for 自動 or a colour not of the palette).
    fn phonetic_font_info(&self, id: u32) -> Option<Json> {
        let theme = self.file.theme().clone();
        let mut out = self.phonetic_font_json(id, &theme)?;
        let f = self.phonetic_font(id)?;
        out["colorIndex"] = json!(self.colour_index(Some(f.color()), -4105.0));
        Some(out)
    }

    /// The number of the font (`fontId`) that is the font `id` changed as `change` says: one of
    /// the stylesheet like it, or a new one.
    fn phonetic_font_id(&mut self, id: u32, change: &PhoneticFont) -> u32 {
        if change.is_empty() {
            return id;
        }
        let Some(mut f) = self.phonetic_font(id) else {
            return id;
        };
        // The second font is the one the texts' furigana are in when they name none of their own
        // (`fontId="1"`, as every workbook Excel writes has): a stylesheet without it gets it
        // first, so that a new font is not taken for it.
        if self.file.font_by_id(1).is_none()
            && let Some(d) = self.phonetic_font(1)
        {
            self.file.font_id_of(&d);
        }
        if let Some(n) = &change.name {
            // (Not the theme's font any more.)
            f.set_name_with_scheme(n.as_str(), "none");
        }
        if let Some(s) = change.size {
            f.set_size(s);
        }
        if let Some(b) = change.bold {
            f.set_bold(b);
        }
        if let Some(i) = change.italic {
            f.set_italic(i);
        }
        match change.underline.as_deref() {
            None => {}
            Some("none") => {
                f.set_font_underline(umya_spreadsheet::Underline::default());
            }
            Some(u) => {
                f.set_underline(u);
            }
        }
        if let Some(c) = &change.color {
            let mut color = umya_spreadsheet::Color::default();
            if let Some(c) = c {
                color.set_argb_str(format!("FF{}", c.trim_start_matches('#').to_uppercase()));
            }
            f.set_color(color);
        }
        self.file.font_id_of(&f)
    }

    /// The text of the cell `at` (a constant text; None for a number, a formula or nothing) and
    /// how its furigana are shown.
    fn phonetic_cell(&self, si: usize, at: CellRef) -> Option<(String, PhoneticProperties)> {
        let ws = self.file.sheet(si).ok()?;
        let c = ws.cell(coord(at))?;
        let v = c.cell_value();
        if v.is_formula() {
            return None;
        }
        let text = match c.raw_value() {
            umya_spreadsheet::CellRawValue::String(s) => s.to_string(),
            umya_spreadsheet::CellRawValue::RichText(r) => r.text().to_string(),
            _ => return None,
        };
        Some((text, v.phonetic_shown(ws.phonetic_properties())))
    }

    /// The furigana of the cell `at`, as `Range.Phonetic` and `Phonetics` read them:
    /// `{ text, runs: [[start (from 1), length, reading]], visible, kind, alignment }` (in UTF-16
    /// code units; `kind` and `alignment` Excel's numbers; `visible` whether they are shown). `text` false: the cell holds no text (a
    /// number, a formula, nothing), whose kind is the sheet's.
    pub fn phonetics_at(&self, si: usize, at: CellRef) -> Result<Json> {
        self.check_sheet(si)?;
        let Some((_, shown)) = self.phonetic_cell(si, at) else {
            let sheet = self
                .file
                .sheet(si)
                .ok()
                .and_then(|ws| ws.phonetic_properties().copied())
                .unwrap_or_default();
            return Ok(json!({
                "text": false,
                "runs": [],
                "visible": self.phonetic_visible(si, at),
                "kind": type_number(sheet.phonetic_type()),
                "alignment": alignment_number(sheet.alignment()),
                "font": self.phonetic_font_info(sheet.font_id()),
            }));
        };
        let runs: Vec<Json> = self
            .file
            .sheet(si)
            .ok()
            .and_then(|ws| ws.cell(coord(at)))
            .map(|c| c.cell_value().phonetic_runs())
            .unwrap_or_default()
            .into_iter()
            .map(|(start, end, reading)| json!([start + 1, end - start, reading]))
            .collect();
        Ok(json!({
            "text": true,
            "runs": runs,
            "visible": self.phonetic_visible(si, at),
            "kind": type_number(shown.phonetic_type()),
            "alignment": alignment_number(shown.alignment()),
            "font": self.phonetic_font_info(shown.font_id()),
        }))
    }

    /// Gives the text of the cell `at` these readings (`runs` of start from 0, end, reading, in
    /// UTF-16 code units; none: no furigana), kept in the characters the cell shows them in, with
    /// the cell's settings written as its own (as Excel writes them). The formulas that read the
    /// cell are calculated again. A cell without text takes none.
    pub fn set_phonetics(
        &mut self,
        si: usize,
        at: CellRef,
        runs: &[(u32, u32, String)],
    ) -> Result<()> {
        self.check_sheet(si)?;
        self.flush();
        let Some((_, shown)) = self.phonetic_cell(si, at) else {
            return Ok(());
        };
        let runs: Vec<(u32, u32, String)> = runs
            .iter()
            .map(|(s, e, r)| (*s, *e, in_kind(r, shown.phonetic_type())))
            .collect();
        if let Ok(ws) = self.file.sheet_mut(si)
            && let Some(c) = ws.existing_cell_mut(coord(at))
        {
            let v = c.cell_value_mut();
            v.set_phonetic_runs(&runs, Some(shown.phonetic_type().as_str()));
            v.set_phonetic_properties(Some(&shown));
        }
        self.touch(si, at);
        Ok(())
    }

    /// `Range.Phonetic.CharacterType` and `Alignment` given to the cell `at` (Excel's numbers;
    /// None: as it is), and the font of its furigana changed (ふりがなの設定's フォント, a font of
    /// the stylesheet): its readings are kept in the new characters. A cell without text keeps
    /// nothing.
    pub fn set_phonetic_shown(
        &mut self,
        si: usize,
        at: CellRef,
        kind: Option<u8>,
        alignment: Option<u8>,
        font: Option<&PhoneticFont>,
    ) -> Result<()> {
        self.check_sheet(si)?;
        self.flush();
        let Some((_, mut shown)) = self.phonetic_cell(si, at) else {
            return Ok(());
        };
        if let Some(font) = font {
            let id = self.phonetic_font_id(shown.font_id(), font);
            shown.set_font_id(id);
        }
        let kind = kind.and_then(type_of);
        if let Some(k) = kind {
            shown.set_phonetic_type(k);
        }
        if let Some(a) = alignment.and_then(alignment_of) {
            shown.set_alignment(a);
        }
        if let Ok(ws) = self.file.sheet_mut(si)
            && let Some(c) = ws.existing_cell_mut(coord(at))
        {
            let v = c.cell_value_mut();
            if let Some(k) = kind {
                let runs: Vec<(u32, u32, String)> = v
                    .phonetic_runs()
                    .into_iter()
                    .map(|(s, e, r)| (s, e, in_kind(&r, k)))
                    .collect();
                if !runs.is_empty() {
                    v.set_phonetic_runs(&runs, Some(k.as_str()));
                }
            }
            v.set_phonetic_properties(Some(&shown));
        }
        self.touch(si, at);
        Ok(())
    }
}

impl Book {
    /// The cells of `r` an edit of how furigana are shown writes to: every cell of a range, and
    /// of whole rows or columns those within the cells used.
    fn phonetic_cells(&mut self, si: usize, r: RangeRef) -> Vec<CellRef> {
        let r = if r.is_full_cols() || r.is_full_rows() {
            match self.used_range(si).and_then(|u| u.intersection(&r)) {
                Some(u) => u,
                None => return Vec::new(),
            }
        } else {
            r
        };
        r.iter().collect()
    }

    /// Excel's "ふりがなの表示" (`Range.Phonetic.Visible`): whether the furigana of the cells
    /// of `r` are shown (the cell's `ph`). Shown: every cell of the range takes it (of whole rows
    /// or columns, those within the cells used), so that text typed into it later shows its
    /// furigana; not shown: the cells that are.
    pub fn set_phonetic_visible(&mut self, si: usize, r: RangeRef, on: bool) -> Result<()> {
        self.check_sheet(si)?;
        self.flush();
        let cells = if on {
            if r.count() > 1_000_000 && !(r.is_full_cols() || r.is_full_rows()) {
                return Err(ras_i18n::tr!(
                    "ふりがなを表示する範囲が大きすぎます",
                    "The range to show the furigana of is too large"
                )
                .into());
            }
            self.phonetic_cells(si, r)
        } else {
            self.file_cells_in(si, r)
        };
        if let Ok(ws) = self.file.sheet_mut(si) {
            for at in cells {
                if on {
                    if !ws.cell(coord(at)).is_some_and(|c| c.show_phonetic()) {
                        ws.cell_mut(coord(at)).set_show_phonetic(true);
                    }
                } else if let Some(c) = ws.existing_cell_mut(coord(at)) {
                    c.set_show_phonetic(false);
                }
            }
        }
        Ok(())
    }

    /// Excel's "ふりがなの編集" of the cell `at`: its text given these readings (`(start, end,
    /// reading)` in UTF-16 code units from 0, an end of `u32::MAX` the end of the text; none: no
    /// furigana). A cell without text (a number, a formula, nothing) is refused, as Excel has
    /// none to edit.
    pub fn edit_readings(
        &mut self,
        si: usize,
        at: CellRef,
        readings: &[(u32, u32, String)],
    ) -> Result<()> {
        self.check_sheet(si)?;
        self.flush();
        let Some((text, _)) = self.phonetic_cell(si, at) else {
            return Err(ras_i18n::tr!(
                "ふりがなを付けられるのは文字列の定数のセルだけです",
                "Only a cell holding a text constant takes furigana"
            )
            .into());
        };
        let len = text.encode_utf16().count() as u32;
        let mut runs = Vec::with_capacity(readings.len());
        for (s, e, r) in readings {
            let e = if *e == u32::MAX { len } else { *e };
            if *s >= e || e > len {
                return Err(ras_i18n::trf!(
                    "ふりがなの位置がセルの文字列（{len} 文字）の外です",
                    "The furigana are placed outside the text of the cell ({len} characters)"
                ));
            }
            runs.push((*s, e, r.clone()));
        }
        self.set_phonetics(si, at, &runs)
    }

    /// Whether the furigana of the cell `at` are shown (its `ph`).
    pub fn phonetic_visible(&self, si: usize, at: CellRef) -> bool {
        self.file
            .sheet(si)
            .ok()
            .and_then(|ws| ws.cell(coord(at)))
            .is_some_and(|c| c.show_phonetic())
    }

    /// Excel's "ふりがなの設定" of the cells of `r`: the characters of their furigana, how they
    /// are aligned (Excel's numbers; None: as they are) and their font, for each cell with text.
    pub fn set_phonetic_shown_in(
        &mut self,
        si: usize,
        r: RangeRef,
        kind: Option<u8>,
        alignment: Option<u8>,
        font: Option<&PhoneticFont>,
    ) -> Result<()> {
        self.check_sheet(si)?;
        self.flush();
        for at in self.file_cells_in(si, r) {
            self.set_phonetic_shown(si, at, kind, alignment, font)?;
        }
        Ok(())
    }
}

/// A word of a text as an IME takes it apart (MS-IME's reverse conversion, `GetJMorphResult`):
/// where it is in the text (`start`, `len` in UTF-16 code units), its reading in hiragana, and
/// whether a phrase begins with it (a suffix such as 市, 区 does not).
pub struct ImeWord {
    pub start: u32,
    pub len: u32,
    pub reading: String,
    pub phrase: bool,
}

/// Whether a character is one a reading is given to (kanji, 々, 〆, ヶ).
fn kanji(c: char) -> bool {
    matches!(c as u32, 0x3400..=0x4DBF | 0x4E00..=0x9FFF | 0xF900..=0xFAFF | 0x20000..=0x3FFFD)
        || matches!(c, '々' | '〆' | 'ヶ' | 'ヵ')
}

/// A kana as hiragana (katakana and hiragana compared alike).
fn hira(c: char) -> char {
    match c as u32 {
        0x30A1..=0x30F6 => char::from_u32(c as u32 - 0x60).unwrap_or(c),
        _ => c,
    }
}

/// The readings `Range.SetPhonetic` gives `text` from the words an IME took it apart into, as
/// Excel 2021 gives them: one for each word with kanji, a word that does not begin a phrase
/// (市 of 大阪市, 区 of 新宿区) joined to the word with kanji just before it, without the kana
/// at its ends that its reading has too (晴れ: 晴 は). `(start, end, reading)` in UTF-16 code
/// units, the reading in hiragana.
pub fn readings_of(text: &str, words: &[ImeWord]) -> Vec<(u32, u32, String)> {
    let units: Vec<u16> = text.encode_utf16().collect();
    let part = |s: u32, e: u32| {
        String::from_utf16_lossy(
            &units[(s as usize).min(units.len())..(e as usize).min(units.len())],
        )
    };
    // (start, end, reading) of the words with kanji, joined.
    let mut runs: Vec<(u32, u32, String)> = Vec::new();
    let mut last_kanji = false;
    for w in words {
        let (s, e) = (w.start, w.start + w.len);
        let has = part(s, e).chars().any(kanji);
        match runs.last_mut() {
            Some(r) if has && !w.phrase && last_kanji && r.1 == s => {
                r.1 = e;
                r.2.push_str(&w.reading);
            }
            _ if has => runs.push((s, e, w.reading.clone())),
            _ => {}
        }
        last_kanji = has;
    }
    runs.into_iter()
        .filter_map(|(mut s, mut e, reading)| {
            let mut r: Vec<char> = reading.chars().collect();
            let t: Vec<char> = part(s, e).chars().collect();
            let (mut i, mut j) = (0, t.len());
            // The kana at the ends that the reading has too (送りがな).
            while j > i && !kanji(t[j - 1]) && r.last().is_some_and(|c| *c == hira(t[j - 1])) {
                r.pop();
                j -= 1;
                e -= t[j].len_utf16() as u32;
            }
            while i < j && !kanji(t[i]) && r.first().is_some_and(|c| *c == hira(t[i])) {
                r.remove(0);
                s += t[i].len_utf16() as u32;
                i += 1;
            }
            (i < j && !r.is_empty()).then(|| (s, e, r.into_iter().collect()))
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn w(start: u32, len: u32, reading: &str, phrase: bool) -> ImeWord {
        ImeWord {
            start,
            len,
            reading: reading.into(),
            phrase,
        }
    }

    /// MS-IME's words for texts and the readings Excel 2021's `SetPhonetic` gave them.
    #[test]
    fn readings_are_those_excel_gives() {
        let r = |text: &str, words: &[ImeWord]| readings_of(text, words);
        assert_eq!(
            r(
                "東京都に行く",
                &[
                    w(0, 3, "とうきょうと", true),
                    w(3, 1, "に", false),
                    w(4, 1, "い", true),
                    w(5, 1, "く", false)
                ]
            ),
            vec![(0, 3, "とうきょうと".into()), (4, 5, "い".into())]
        );
        assert_eq!(
            r(
                "大阪府大阪市",
                &[
                    w(0, 3, "おおさかふ", true),
                    w(3, 2, "おおさか", true),
                    w(5, 1, "し", false)
                ]
            ),
            vec![(0, 3, "おおさかふ".into()), (3, 6, "おおさかし".into())]
        );
        assert_eq!(
            r(
                "今日は晴れ",
                &[
                    w(0, 2, "きょう", true),
                    w(2, 1, "は", false),
                    w(3, 2, "はれ", true)
                ]
            ),
            vec![(0, 2, "きょう".into()), (3, 4, "は".into())]
        );
        assert_eq!(
            r(
                "新宿区西新宿２丁目",
                &[
                    w(0, 2, "しんじゅく", true),
                    w(2, 1, "く", false),
                    w(3, 3, "にししんじゅく", true),
                    w(6, 1, "２", true),
                    w(7, 2, "ちょうめ", false)
                ]
            ),
            vec![
                (0, 3, "しんじゅくく".into()),
                (3, 6, "にししんじゅく".into()),
                (7, 9, "ちょうめ".into())
            ]
        );
        assert_eq!(
            r(
                "東京タワー",
                &[w(0, 2, "とうきょう", true), w(2, 3, "たわー", true)]
            ),
            vec![(0, 2, "とうきょう".into())]
        );
        assert_eq!(
            r("のマクロ", &[w(0, 1, "の", true), w(1, 3, "まくろ", true)]),
            vec![]
        );
    }
}
