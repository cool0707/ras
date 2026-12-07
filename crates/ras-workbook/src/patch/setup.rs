//! ページ レイアウト > ページ設定: how a sheet is printed — the paper and its orientation, the
//! scale (or the pages it is fitted to), the margins, the header and the footer, the rows and
//! columns repeated on every page (印刷タイトル), and what is printed with the cells (the
//! gridlines, the headings, the notes, how errors show), the headers and footers of the first
//! page and of even pages, and their pictures. Written as Excel 2021 writes them: `printOptions`,
//! `pageMargins`, `pageSetup`, `headerFooter` and `sheetPr/pageSetUpPr` of the sheet, its name
//! `_xlnm.Print_Titles` in the workbook, and the pictures in a VML drawing of the sheet's
//! (`legacyDrawingHF`, see `headers`).

use serde_json::Value as Json;

use super::insert::{Sheet, place};
use super::page::{own_name, read_sheet, retag, set_own_text};
use super::scan::{self, Edits};
use super::{MAX_COLS, MAX_ROWS, Result};

/// The margins of a new sheet (標準): left, right, top, bottom, header, footer, in inches.
pub const MARGINS_NORMAL: [f64; 6] = [0.7, 0.7, 0.75, 0.75, 0.3, 0.3];
/// 広い.
pub const MARGINS_WIDE: [f64; 6] = [1.0, 1.0, 1.0, 1.0, 0.5, 0.5];
/// 狭い.
pub const MARGINS_NARROW: [f64; 6] = [0.25, 0.25, 0.75, 0.75, 0.3, 0.3];
/// The names of the margins, in the order of the arrays.
pub const MARGIN_NAMES: [&str; 6] = ["left", "right", "top", "bottom", "header", "footer"];

/// The papers an edit names (`XlPaperSize`; any other by its number).
pub const PAPERS: &[(&str, u32)] = &[
    ("letter", 1),
    ("tabloid", 3),
    ("ledger", 4),
    ("legal", 5),
    ("statement", 6),
    ("executive", 7),
    ("a3", 8),
    ("a4", 9),
    ("a5", 11),
    ("b4", 12),
    ("b5", 13),
    ("hagaki", 43),
    ("a6", 70),
];

/// The first and the last of the rows (or columns) repeated on every page (from 0), if any.
pub type TitleLines = Option<(u32, u32)>;

/// コメントとメモ (`cellComments`): none, at the end of the sheet, as they are shown.
pub const COMMENTS: [&str; 3] = ["none", "atEnd", "asDisplayed"];
/// セルのエラー (`errors`): as they are shown, blank, `--`, `#N/A`.
pub const ERRORS: [&str; 4] = ["displayed", "blank", "dash", "NA"];
/// The headers and footers of a sheet as the file names them, and as an edit does: the ones of
/// odd pages (all pages), of the first page, and of even pages.
pub const HEADER_KINDS: [(&str, &str); 6] = [
    ("oddHeader", "header"),
    ("oddFooter", "footer"),
    ("evenHeader", "evenHeader"),
    ("evenFooter", "evenFooter"),
    ("firstHeader", "firstHeader"),
    ("firstFooter", "firstFooter"),
];

/// A picture of a header or a footer (`&G` in a section's text shows it).
#[derive(Clone, Debug, PartialEq)]
pub struct HeaderPicture {
    /// The section, as the VML drawing names its shape: L, C or R, H or F, and FIRST or EVEN
    /// for the first and the even pages (`LH`, `CFFIRST`).
    pub at: String,
    /// What Excel shows as its file's name (`Graphic.Filename` of a workbook read: the name
    /// without the folder and the extension).
    pub title: String,
    /// Points.
    pub width: f64,
    pub height: f64,
    pub data: Vec<u8>,
}

/// The settings of a sheet's printing that the workbook model does not hold: read from the
/// file (`headers::page_extras`), and written into it.
#[derive(Clone, Debug, PartialEq)]
pub struct PageExtra {
    /// 簡易印刷.
    pub draft: bool,
    /// One of [`COMMENTS`].
    pub comments: String,
    /// One of [`ERRORS`].
    pub errors: String,
    /// 先頭ページのみ別指定, 奇数/偶数ページ別指定.
    pub different_first: bool,
    pub different_odd_even: bool,
    /// ドキュメントに合わせて拡大/縮小, ページ余白に合わせて配置.
    pub scale_with_doc: bool,
    pub align_with_margins: bool,
    /// The left, center and right sections of the first page's header and footer, and of the
    /// even pages'.
    pub first_header: [String; 3],
    pub first_footer: [String; 3],
    pub even_header: [String; 3],
    pub even_footer: [String; 3],
    pub pictures: Vec<HeaderPicture>,
}

impl Default for PageExtra {
    fn default() -> Self {
        PageExtra {
            draft: false,
            comments: "none".into(),
            errors: "displayed".into(),
            different_first: false,
            different_odd_even: false,
            scale_with_doc: true,
            align_with_margins: true,
            first_header: Default::default(),
            first_footer: Default::default(),
            even_header: Default::default(),
            even_footer: Default::default(),
            pictures: Vec::new(),
        }
    }
}

impl PageExtra {
    /// The extra with `change` made (the pictures' codes left to the caller).
    pub fn changed(&self, change: &SetupChange) -> Result<PageExtra> {
        let mut x = self.clone();
        if let Some(b) = change.draft {
            x.draft = b;
        }
        if let Some(c) = &change.comments {
            x.comments = c.clone();
        }
        if let Some(c) = &change.errors {
            x.errors = c.clone();
        }
        if let Some(b) = change.different_first {
            x.different_first = b;
        }
        if let Some(b) = change.different_odd_even {
            x.different_odd_even = b;
        }
        if let Some(b) = change.scale_with_doc {
            x.scale_with_doc = b;
        }
        if let Some(b) = change.align_with_margins {
            x.align_with_margins = b;
        }
        for (now, ch) in [
            (&mut x.first_header, &change.first_header),
            (&mut x.first_footer, &change.first_footer),
            (&mut x.even_header, &change.even_header),
            (&mut x.even_footer, &change.even_footer),
        ] {
            if ch.iter().any(Option::is_some) {
                *now = split_header(&changed_header(&join_parts(now), ch)?);
            }
        }
        for (at, picture) in &change.pictures {
            x.pictures.retain(|p| p.at != *at);
            if let Some(p) = picture {
                x.pictures.push(HeaderPicture {
                    at: at.clone(),
                    ..p.picture.clone()
                });
            }
        }
        Ok(x)
    }

    /// As a `pageSetup` edit writes it, the whole of it (the pictures' data in base64; the
    /// sections' texts left as they are).
    pub fn to_json(&self) -> Json {
        let parts =
            |p: &[String; 3]| serde_json::json!({ "left": p[0], "center": p[1], "right": p[2] });
        let mut pictures = serde_json::Map::new();
        for at in PICTURE_PLACES {
            let key = picture_key(at);
            pictures.insert(
                key,
                match self.pictures.iter().find(|p| p.at == *at) {
                    Some(p) => serde_json::json!({
                        "data": base64_of(&p.data),
                        "title": p.title,
                        "width": p.width,
                        "height": p.height,
                        "code": false,
                    }),
                    None => Json::Bool(false),
                },
            );
        }
        serde_json::json!({
            "draft": self.draft,
            "printComments": self.comments,
            "printErrors": self.errors,
            "differentFirst": self.different_first,
            "differentOddEven": self.different_odd_even,
            "scaleWithDoc": self.scale_with_doc,
            "alignWithMargins": self.align_with_margins,
            "firstHeader": parts(&self.first_header),
            "firstFooter": parts(&self.first_footer),
            "evenHeader": parts(&self.even_header),
            "evenFooter": parts(&self.even_footer),
            "pictures": pictures,
            "pictureCodes": false,
        })
    }
}

fn base64_of(data: &[u8]) -> String {
    use base64::Engine;
    base64::engine::general_purpose::STANDARD.encode(data)
}

/// The sections a picture can be in, as the VML drawing names them.
pub const PICTURE_PLACES: [&str; 18] = [
    "LH", "CH", "RH", "LF", "CF", "RF", "LHFIRST", "CHFIRST", "RHFIRST", "LFFIRST", "CFFIRST",
    "RFFIRST", "LHEVEN", "CHEVEN", "RHEVEN", "LFEVEN", "CFEVEN", "RFEVEN",
];

/// The name an edit gives the section of a picture (`leftHeader`, `firstCenterFooter`).
pub fn picture_key(at: &str) -> String {
    let b = at.as_bytes();
    let side = match b[0] {
        b'L' => "left",
        b'C' => "center",
        _ => "right",
    };
    let part = if b[1] == b'H' { "Header" } else { "Footer" };
    match &at[2..] {
        "FIRST" => format!("first{}{part}", capital(side)),
        "EVEN" => format!("even{}{part}", capital(side)),
        _ => format!("{side}{part}"),
    }
}

fn capital(s: &str) -> String {
    let mut c = s.chars();
    c.next()
        .map(|f| f.to_uppercase().collect::<String>() + c.as_str())
        .unwrap_or_default()
}

/// The sections as one text (`&L…&C…&R…`).
pub fn join_parts(parts: &[String; 3]) -> String {
    let list: Vec<(usize, String)> = parts.iter().cloned().enumerate().collect();
    join_sections(&list)
}

impl SetupChange {
    /// The changes of the sections of the six headers and footers ([`HEADER_KINDS`]), with
    /// `&G` put in (taken out of) the sections whose picture changes when `picture_codes`;
    /// `now`: their texts as they are.
    pub fn section_changes(&self, now: &[String; 6]) -> [[Option<String>; 3]; 6] {
        let mut out = [
            self.header.clone(),
            self.footer.clone(),
            self.even_header.clone(),
            self.even_footer.clone(),
            self.first_header.clone(),
            self.first_footer.clone(),
        ];
        for (at, picture) in &self.pictures {
            let code = match picture {
                Some(p) => p.code,
                None => self.picture_codes,
            };
            if !code || !self.picture_codes {
                continue;
            }
            let b = at.as_bytes();
            let kind = usize::from(b[1] == b'F')
                + match &at[2..] {
                    "EVEN" => 2,
                    "FIRST" => 4,
                    _ => 0,
                };
            let section = match b[0] {
                b'L' => 0,
                b'C' => 1,
                _ => 2,
            };
            let text = out[kind][section]
                .clone()
                .unwrap_or_else(|| split_header(&now[kind])[section].clone());
            let has = text.contains("&G") || text.contains("&g");
            out[kind][section] = match picture {
                Some(_) if !has => Some(text + "&G"),
                None if has => Some(text.replace("&G", "").replace("&g", "")),
                _ => continue,
            };
        }
        out
    }
}

/// A picture to put in a section: `code` puts `&G` in the section's text (and taking the
/// picture away takes it out), as the header's dialog does (`Graphic.Filename` does not).
#[derive(Clone, Debug, PartialEq)]
pub struct PictureChange {
    pub picture: HeaderPicture,
    pub code: bool,
}

/// Changes to how a sheet is printed: None leaves a setting as it is.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct SetupChange {
    /// 印刷の向き: 横 (true) or 縦.
    pub landscape: Option<bool>,
    /// サイズ (`XlPaperSize`: 9 is A4).
    pub paper: Option<u32>,
    /// 拡大/縮小 (10 to 400).
    pub scale: Option<u32>,
    /// 次のページ数に合わせて印刷 (true), or printed at the scale.
    pub fit: Option<bool>,
    /// The pages across and down the sheet is fitted to (0: as many as it takes).
    pub fit_wide: Option<u32>,
    pub fit_tall: Option<u32>,
    /// In inches: left, right, top, bottom, header, footer.
    pub margins: [Option<f64>; 6],
    /// ページ中央: 水平, 垂直.
    pub center_h: Option<bool>,
    pub center_v: Option<bool>,
    /// 枠線 / 見出し > 印刷.
    pub gridlines: Option<bool>,
    pub headings: Option<bool>,
    /// ページの方向: over, then down (上から下: true), or down, then over (左から右, as Excel's
    /// dialog calls them).
    pub across: Option<bool>,
    pub black_and_white: Option<bool>,
    /// 先頭ページ番号 (None: 自動).
    pub first_page: Option<Option<u32>>,
    /// The left, center and right sections of the header and of the footer.
    pub header: [Option<String>; 3],
    pub footer: [Option<String>; 3],
    /// タイトル行 / タイトル列: the first and the last of them (from 0), or none.
    pub title_rows: Option<Option<(u32, u32)>>,
    pub title_cols: Option<Option<(u32, u32)>>,
    /// 簡易印刷.
    pub draft: Option<bool>,
    /// コメントとメモ, one of [`COMMENTS`]; セルのエラー, one of [`ERRORS`].
    pub comments: Option<String>,
    pub errors: Option<String>,
    /// 先頭ページのみ別指定, 奇数/偶数ページ別指定, ドキュメントに合わせて拡大/縮小, ページ余白に
    /// 合わせて配置.
    pub different_first: Option<bool>,
    pub different_odd_even: Option<bool>,
    pub scale_with_doc: Option<bool>,
    pub align_with_margins: Option<bool>,
    /// The sections of the first page's header and footer, and of the even pages'.
    pub first_header: [Option<String>; 3],
    pub first_footer: [Option<String>; 3],
    pub even_header: [Option<String>; 3],
    pub even_footer: [Option<String>; 3],
    /// The pictures of sections (by [`PICTURE_PLACES`]): put, or taken away (None). `remove`:
    /// with `code`, whether `&G` is taken out of the section's text.
    pub pictures: Vec<(String, Option<PictureChange>)>,
    /// Whether `&G` is put in (taken out of) the sections whose picture changes.
    pub picture_codes: bool,
}

/// The sections of a header or a footer as the file writes it (`&Lleft&Ccenter&Rright`), in the
/// order it has them: 0 for the left, 1 for the center, 2 for the right, each once (what is
/// said of a section again is added to it). What comes before a section code is of the center.
fn sections(text: &str) -> Vec<(usize, String)> {
    let mut out: Vec<(usize, String)> = Vec::new();
    let mut at = usize::MAX;
    let turn = |out: &mut Vec<(usize, String)>, to: usize| match out.iter().position(|s| s.0 == to)
    {
        Some(i) => i,
        None => {
            out.push((to, String::new()));
            out.len() - 1
        }
    };
    let mut chars = text.chars().peekable();
    while let Some(c) = chars.next() {
        let code = if c == '&' {
            chars.peek().copied()
        } else {
            None
        };
        match code {
            Some('L' | 'l') => {
                chars.next();
                at = turn(&mut out, 0);
                continue;
            }
            Some('C' | 'c') => {
                chars.next();
                at = turn(&mut out, 1);
                continue;
            }
            Some('R' | 'r') => {
                chars.next();
                at = turn(&mut out, 2);
                continue;
            }
            _ => {}
        }
        if at == usize::MAX {
            at = turn(&mut out, 1);
        }
        let part = &mut out[at].1;
        part.push(c);
        match code {
            // (`&&` is an ampersand; a font's name is in quotes: `&"Arial,Bold"`.)
            Some('&') => {
                chars.next();
                part.push('&');
            }
            Some('"') => {
                chars.next();
                part.push('"');
                for q in chars.by_ref() {
                    part.push(q);
                    if q == '"' {
                        break;
                    }
                }
            }
            _ => {}
        }
    }
    out.retain(|s| !s.1.is_empty());
    out
}

fn join_sections(list: &[(usize, String)]) -> String {
    let mut out = String::new();
    for (section, text) in list {
        out.push_str(["&L", "&C", "&R"][*section]);
        out.push_str(text);
    }
    out
}

/// The left, center and right sections of a header or a footer as the file writes it.
pub fn split_header(text: &str) -> [String; 3] {
    let mut out = [String::new(), String::new(), String::new()];
    for (section, text) in sections(text) {
        out[section] = text;
    }
    out
}

/// The sections as the file writes them.
#[cfg(test)]
fn join_header(parts: &[String; 3]) -> String {
    let list: Vec<(usize, String)> = parts.iter().cloned().enumerate().collect();
    join_sections(&sections(&join_sections(&list)))
}

/// A header or a footer with the sections given changed; an error when it is longer than Excel
/// takes (255 characters with the section codes). As Excel 2021 keeps it: a section set comes
/// after the others, and one whose text has the code of another section adds to that section.
pub fn changed_header(now: &str, change: &[Option<String>; 3]) -> Result<String> {
    let mut list = sections(now);
    for (section, new) in change.iter().enumerate() {
        if let Some(new) = new {
            list.retain(|s| s.0 != section);
            if !new.is_empty() {
                list.push((section, new.clone()));
            }
        }
    }
    let text = join_sections(&sections(&join_sections(&list)));
    if text.chars().count() > 255 {
        return Err(ras_i18n::tr!(
            "ヘッダー・フッターは、左・中央・右を合わせて 255 文字までです",
            "A header or footer takes up to 255 characters in its left, center and right sections together"
        )
        .into());
    }
    Ok(text)
}

/// The rows (or `columns`) of a reference written for 印刷タイトル, from 0: `1:2` / `$1:$2`, or
/// the rows of a range of cells (`A1:B2`); `A:B` / `$A:$B`, or the columns of a range of cells
/// (`B2`). None: no reference of that kind (rows for columns, another sheet, several areas).
pub fn title_lines(text: &str, columns: bool) -> Option<(u32, u32)> {
    let t = text.trim().replace('$', "");
    if t.contains(['!', ',', ' ']) {
        return None;
    }
    let (a, b) = t.split_once(':').unwrap_or((&t, &t));
    let row = |s: &str| {
        s.parse::<u32>()
            .ok()
            .filter(|n| (1..=MAX_ROWS).contains(n) && s.bytes().all(|b| b.is_ascii_digit()))
            .map(|n| n - 1)
    };
    let col = |s: &str| {
        (!s.is_empty() && s.bytes().all(|b| b.is_ascii_alphabetic()))
            .then(|| gridcraft_core::addr::letters_to_col(&s.to_ascii_uppercase()))
            .flatten()
            .filter(|c| *c < MAX_COLS)
    };
    let ordered = |x: u32, y: u32| (x.min(y), x.max(y));
    // Whole rows or whole columns: both ends are written (`3` alone is not a reference).
    if t.contains(':') {
        if let (Some(x), Some(y)) = (row(a), row(b)) {
            return (!columns).then(|| ordered(x, y));
        }
        if let (Some(x), Some(y)) = (col(a), col(b)) {
            return columns.then(|| ordered(x, y));
        }
    }
    let r = gridcraft_core::RangeRef::parse(&t)?;
    Some(if columns {
        (r.start.col, r.end.col)
    } else {
        (r.start.row, r.end.row)
    })
}

/// What `_xlnm.Print_Titles` refers to, read: the rows and the columns (from 0).
pub fn titles_of(refers: &str) -> (TitleLines, TitleLines) {
    let (mut rows, mut cols) = (None, None);
    for part in split_areas(refers) {
        let a = part.rsplit_once('!').map_or(part.as_str(), |(_, r)| r);
        let a = a.replace('$', "");
        let digits = a.bytes().all(|b| b.is_ascii_digit() || b == b':');
        if let Some(r) = title_lines(&a, !digits) {
            if digits {
                rows = Some(r);
            } else {
                cols = Some(r);
            }
        }
    }
    (rows, cols)
}

/// The areas of a reference (`'a,b'!$A:$B,'a,b'!$1:$2`): at the commas outside quotes.
fn split_areas(refers: &str) -> Vec<String> {
    let mut out = vec![String::new()];
    let mut quoted = false;
    for c in refers.chars() {
        match c {
            '\'' => {
                quoted = !quoted;
                out.last_mut().unwrap().push(c);
            }
            ',' if !quoted => out.push(String::new()),
            _ => out.last_mut().unwrap().push(c),
        }
    }
    out.retain(|a| !a.trim().is_empty());
    out
}

/// The rows and columns as `_xlnm.Print_Titles` refers to them: the columns, then the rows
/// (`Sheet1!$A:$B,Sheet1!$1:$2`). None: neither.
pub fn titles_text(
    sheet: &str,
    rows: Option<(u32, u32)>,
    cols: Option<(u32, u32)>,
) -> Option<String> {
    let quoted = gridcraft_core::addr::quote_sheet(sheet);
    let mut parts = Vec::new();
    if let Some((a, b)) = cols {
        let l = gridcraft_core::addr::col_to_letters;
        parts.push(format!("{quoted}!${}:${}", l(a), l(b)));
    }
    if let Some((a, b)) = rows {
        parts.push(format!("{quoted}!${}:${}", a + 1, b + 1));
    }
    (!parts.is_empty()).then(|| parts.join(","))
}

impl SetupChange {
    pub fn is_empty(&self) -> bool {
        *self == SetupChange::default()
    }

    /// As an edit writes it: `{ orientation: "portrait" | "landscape", paperSize: "a4" | 9,
    /// scale: 80, fitToPages: { wide: 1, tall: 0 } | true | false, margins: "normal" | "wide" |
    /// "narrow" | { left, right, top, bottom, header, footer, unit: "cm" | "in" | "pt" },
    /// centerHorizontally, centerVertically, printGridlines, printHeadings, blackAndWhite,
    /// order: "downThenOver" | "overThenDown", firstPageNumber: 3 | "auto", header: "&C&A" |
    /// { left, center, right }, footer, titleRows: "1:2" | false, titleColumns: "A:B" | false,
    /// draft, printComments: "none" | "atEnd" | "asDisplayed", printErrors: "displayed" | "blank"
    /// | "dash" | "NA", differentFirst, differentOddEven, scaleWithDoc, alignWithMargins,
    /// firstHeader, firstFooter, evenHeader, evenFooter (as header), pictures: { leftHeader |
    /// firstCenterFooter | …: { file | data, width, height, title, code } | false } }`.
    pub fn of_json(o: &Json) -> Result<SetupChange> {
        let mut c = SetupChange::default();
        let flag = |key: &str| -> Result<Option<bool>> {
            match o.get(key) {
                None | Some(Json::Null) => Ok(None),
                Some(Json::Bool(b)) => Ok(Some(*b)),
                Some(_) => Err(ras_i18n::trf!(
                    "`{key}` は true か false で指定してください",
                    "`{key}` must be true or false"
                )),
            }
        };
        match o.get("orientation") {
            None | Some(Json::Null) => {}
            Some(Json::String(s)) if s == "portrait" => c.landscape = Some(false),
            Some(Json::String(s)) if s == "landscape" => c.landscape = Some(true),
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`orientation` は portrait か landscape です",
                    "`orientation` is portrait or landscape"
                )
                .into());
            }
        }
        match o.get("paperSize") {
            None | Some(Json::Null) => {}
            Some(v) => {
                let n = match v {
                    Json::String(s) => PAPERS
                        .iter()
                        .find(|(name, _)| name.eq_ignore_ascii_case(s))
                        .map(|(_, n)| *n),
                    other => other.as_u64().map(|n| n as u32).filter(|n| paper_known(*n)),
                };
                c.paper = Some(n.ok_or_else(|| {
                    ras_i18n::trf!(
                        "`paperSize` は用紙の名前（{}）か XlPaperSize の番号です",
                        "`paperSize` is the name of a paper ({}) or a number of XlPaperSize",
                        PAPERS
                            .iter()
                            .map(|(n, _)| *n)
                            .collect::<Vec<_>>()
                            .join(ras_i18n::tr!("・", ", "))
                    )
                })?);
            }
        }
        match o.get("scale") {
            None | Some(Json::Null) => {}
            Some(v) => {
                let n = v
                    .as_f64()
                    .map(|n| n.floor())
                    .filter(|n| (10.0..=400.0).contains(n));
                c.scale = Some(n.ok_or(ras_i18n::tr!(
                    "`scale`（拡大/縮小）は 10 から 400 です",
                    "`scale` is 10 to 400"
                ))? as u32);
                c.fit = Some(false);
            }
        }
        // The pages of one direction: a number from 1, or 0 / false / "auto" for as many as it
        // takes.
        let pages = |v: &Json, key: &str| -> Result<u32> {
            match v {
                Json::Bool(false) => Ok(0),
                Json::String(s) if s == "auto" => Ok(0),
                other => other
                    .as_f64()
                    .map(|n| n.floor())
                    .filter(|n| (0.0..=32767.0).contains(n))
                    .map(|n| n as u32)
                    .ok_or_else(|| {
                        ras_i18n::trf!(
                            "`fitToPages` の `{key}` は 1 以上のページ数か、自動の 0 です",
                            "`{key}` of `fitToPages` is a number of pages from 1, or 0 for automatic"
                        )
                    }),
            }
        };
        match o.get("fitToPages") {
            None | Some(Json::Null) => {}
            Some(Json::Bool(on)) => c.fit = Some(*on),
            Some(Json::Object(f)) => {
                c.fit = Some(true);
                if let Some(v) = f.get("wide") {
                    c.fit_wide = Some(pages(v, "wide")?);
                }
                if let Some(v) = f.get("tall") {
                    c.fit_tall = Some(pages(v, "tall")?);
                }
            }
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`fitToPages` は { \"wide\": 横のページ数, \"tall\": 縦のページ数 } か true / false です",
                    "`fitToPages` is { \"wide\": pages across, \"tall\": pages down } or true / false"
                )
                .into());
            }
        }
        // (The run time sets the pages of one direction as `PageSetup.FitToPagesWide` does:
        // whether the sheet is fitted stays as it is.)
        if let Some(v) = o.get("fitWide") {
            c.fit_wide = Some(pages(v, "fitWide")?);
        }
        if let Some(v) = o.get("fitTall") {
            c.fit_tall = Some(pages(v, "fitTall")?);
        }
        if c.scale.is_some() && c.fit == Some(true) {
            return Err(ras_i18n::tr!(
                "`scale` と `fitToPages` は同時に指定できません",
                "`scale` and `fitToPages` cannot be given together"
            )
            .into());
        }
        match o.get("margins") {
            None | Some(Json::Null) => {}
            Some(Json::String(s)) => {
                let all = match s.as_str() {
                    "normal" => MARGINS_NORMAL,
                    "wide" => MARGINS_WIDE,
                    "narrow" => MARGINS_NARROW,
                    _ => {
                        return Err(ras_i18n::tr!(
                            "`margins` は normal・wide・narrow か、{ \"left\": …, \"top\": … } です",
                            "`margins` is normal, wide, narrow or { \"left\": …, \"top\": … }"
                        )
                        .into());
                    }
                };
                c.margins = all.map(Some);
            }
            Some(Json::Object(m)) => {
                let per_inch = match m.get("unit").and_then(Json::as_str) {
                    None | Some("cm") => 2.54,
                    Some("mm") => 25.4,
                    Some("in") => 1.0,
                    Some("pt") => 72.0,
                    Some(_) => {
                        return Err(ras_i18n::tr!(
                            "`margins` の `unit` は cm・mm・in・pt です",
                            "`unit` of `margins` is cm, mm, in or pt"
                        )
                        .into());
                    }
                };
                for (i, name) in MARGIN_NAMES.iter().enumerate() {
                    if let Some(v) = m.get(*name) {
                        let n = v.as_f64().filter(|n| *n >= 0.0).ok_or_else(|| {
                            ras_i18n::trf!(
                                "`margins` の `{name}` は 0 以上の数です",
                                "`{name}` of `margins` is a number, 0 or more"
                            )
                        })?;
                        c.margins[i] = Some(n / per_inch);
                    }
                }
                if let Some(other) = m
                    .keys()
                    .find(|k| *k != "unit" && !MARGIN_NAMES.contains(&k.as_str()))
                {
                    return Err(ras_i18n::trf!(
                        "`margins` に `{other}` はありません（left・right・top・bottom・header・footer・unit）",
                        "`margins` has no `{other}` (left, right, top, bottom, header, footer, unit)"
                    ));
                }
            }
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`margins` は normal・wide・narrow か、{ \"left\": …, \"top\": … } です",
                    "`margins` is normal, wide, narrow or { \"left\": …, \"top\": … }"
                )
                .into());
            }
        }
        c.center_h = flag("centerHorizontally")?;
        c.center_v = flag("centerVertically")?;
        c.gridlines = flag("printGridlines")?;
        c.headings = flag("printHeadings")?;
        c.black_and_white = flag("blackAndWhite")?;
        match o.get("order") {
            None | Some(Json::Null) => {}
            Some(Json::String(s)) if s == "downThenOver" => c.across = Some(false),
            Some(Json::String(s)) if s == "overThenDown" => c.across = Some(true),
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`order` は downThenOver か overThenDown です",
                    "`order` is downThenOver or overThenDown"
                )
                .into());
            }
        }
        match o.get("firstPageNumber") {
            None => {}
            Some(Json::Null) => c.first_page = Some(None),
            Some(Json::String(s)) if s == "auto" => c.first_page = Some(None),
            Some(v) => {
                let n = v
                    .as_f64()
                    .filter(|n| n.fract() == 0.0 && (0.0..=32767.0).contains(n));
                c.first_page = Some(Some(n.ok_or(ras_i18n::tr!(
                    "`firstPageNumber` は 0 以上の整数か \"auto\" です",
                    "`firstPageNumber` is a whole number, 0 or more, or \"auto\""
                ))? as u32));
            }
        }
        for (key, into) in [
            ("header", &mut c.header),
            ("footer", &mut c.footer),
            ("firstHeader", &mut c.first_header),
            ("firstFooter", &mut c.first_footer),
            ("evenHeader", &mut c.even_header),
            ("evenFooter", &mut c.even_footer),
        ] {
            match o.get(key) {
                None | Some(Json::Null) => {}
                // (The whole of it, as the file writes it: the sections it does not name are
                // emptied.)
                Some(Json::String(s)) => *into = split_header(s).map(Some),
                Some(Json::Bool(false)) => *into = [(); 3].map(|_| Some(String::new())),
                Some(Json::Object(h)) => {
                    for (i, name) in ["left", "center", "right"].iter().enumerate() {
                        match h.get(*name) {
                            None | Some(Json::Null) => {}
                            Some(Json::String(s)) => into[i] = Some(s.clone()),
                            Some(_) => {
                                return Err(ras_i18n::trf!(
                                    "`{key}` の `{name}` は文字列です",
                                    "`{name}` of `{key}` is a string"
                                ));
                            }
                        }
                    }
                    if let Some(other) = h
                        .keys()
                        .find(|k| !["left", "center", "right"].contains(&k.as_str()))
                    {
                        return Err(ras_i18n::trf!(
                            "`{key}` に `{other}` はありません（left・center・right）",
                            "`{key}` has no `{other}` (left, center, right)"
                        ));
                    }
                }
                Some(_) => {
                    return Err(ras_i18n::trf!(
                        "`{key}` は文字列か {{ \"left\": …, \"center\": …, \"right\": … }} です",
                        "`{key}` is a string or {{ \"left\": …, \"center\": …, \"right\": … }}"
                    ));
                }
            }
        }
        for (key, columns) in [("titleRows", false), ("titleColumns", true)] {
            let lines = match o.get(key) {
                None | Some(Json::Null) => continue,
                Some(Json::Bool(false)) => None,
                Some(Json::String(s)) if s.is_empty() => None,
                Some(Json::String(s)) => Some(title_lines(s, columns).ok_or_else(|| {
                    if columns {
                        ras_i18n::trf!(
                            "`titleColumns` の `{s}` は列の範囲（A:B）ではありません",
                            "`{s}` of `titleColumns` is not a range of columns (A:B)"
                        )
                    } else {
                        ras_i18n::trf!(
                            "`titleRows` の `{s}` は行の範囲（1:2）ではありません",
                            "`{s}` of `titleRows` is not a range of rows (1:2)"
                        )
                    }
                })?),
                Some(_) => {
                    return Err(ras_i18n::trf!(
                        "`{key}` は範囲の文字列か、解除する false です",
                        "`{key}` is a range as a string, or false to take it away"
                    ));
                }
            };
            if columns {
                c.title_cols = Some(lines);
            } else {
                c.title_rows = Some(lines);
            }
        }
        c.draft = flag("draft")?;
        c.different_first = flag("differentFirst")?;
        c.different_odd_even = flag("differentOddEven")?;
        c.scale_with_doc = flag("scaleWithDoc")?;
        c.align_with_margins = flag("alignWithMargins")?;
        for (key, list, into) in [
            ("printComments", &COMMENTS[..], &mut c.comments),
            ("printErrors", &ERRORS[..], &mut c.errors),
        ] {
            match o.get(key) {
                None | Some(Json::Null) => {}
                Some(Json::String(s)) if list.contains(&s.as_str()) => *into = Some(s.clone()),
                Some(_) => {
                    return Err(ras_i18n::trf!(
                        "`{key}` は {} のどれかです",
                        "`{key}` is one of {}",
                        list.join(ras_i18n::tr!("・", ", "))
                    ));
                }
            }
        }
        match o.get("pictures") {
            None | Some(Json::Null) => {}
            Some(Json::Object(m)) => {
                // (`pictureCodes`: false leaves the sections' texts as they are.)
                c.picture_codes = o
                    .get("pictureCodes")
                    .and_then(Json::as_bool)
                    .unwrap_or(true);
                for (key, v) in m {
                    let Some(at) = PICTURE_PLACES.iter().find(|at| picture_key(at) == *key) else {
                        return Err(ras_i18n::trf!(
                            "`pictures` に `{key}` はありません（leftHeader・centerFooter・firstRightHeader・evenLeftFooter など）",
                            "`pictures` has no `{key}` (leftHeader, centerFooter, firstRightHeader, evenLeftFooter, ...)"
                        ));
                    };
                    let change = match v {
                        Json::Bool(false) | Json::Null => None,
                        Json::Object(p) => Some(picture_of(key, p)?),
                        _ => {
                            return Err(ras_i18n::trf!(
                                "`pictures` の `{key}` は {{ \"file\": … }} か {{ \"data\": … }}、外すときは false です",
                                "`{key}` of `pictures` is {{ \"file\": … }} or {{ \"data\": … }}, or false to take it away"
                            ));
                        }
                    };
                    c.pictures.push((at.to_string(), change));
                }
            }
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`pictures` は { \"leftHeader\": { \"file\": \"logo.png\" }, … } です",
                    "`pictures` is { \"leftHeader\": { \"file\": \"logo.png\" }, … }"
                )
                .into());
            }
        }
        Ok(c)
    }
}

/// A picture of `pictures`: `file` (a path) or `data` (base64, or a data URL), `width` and
/// `height` in points (one given: the other keeps the picture's proportions; none: its size at
/// 96 dpi), `title` (else the file's name), `code` (`&G` put in the section; true unless said).
fn picture_of(key: &str, p: &serde_json::Map<String, Json>) -> Result<PictureChange> {
    let text = |k: &str| p.get(k).and_then(Json::as_str).map(str::to_string);
    let (data, name) = match (text("data"), text("file")) {
        (Some(data), None) => (super::drawing::base64_decode(&data)?, None),
        (None, Some(file)) => (
            std::fs::read(&file).map_err(|e| format!("{file}: {e}"))?,
            Some(file),
        ),
        _ => {
            return Err(ras_i18n::trf!(
                "`pictures` の `{key}` は、画像を `data`（base64）か `file`（ファイルのパス）のどちらか一方で指定してください",
                "Give the picture of `{key}` of `pictures` either as `data` (base64) or as `file` (a file path)"
            ));
        }
    };
    let (w, h) = super::drawing::picture_info(&data)
        .map(|i| i.2)
        .ok_or_else(|| {
            ras_i18n::trf!(
                "`pictures` の `{key}` の画像を読み取れません（PNG・JPEG・GIF・BMP）",
                "Cannot read the picture of `{key}` of `pictures` (PNG, JPEG, GIF, BMP)"
            )
        })?;
    // (Pixels of 96 dpi as points.)
    let (w, h) = (w * 0.75, h * 0.75);
    let size = |k: &str| -> Result<Option<f64>> {
        match p.get(k) {
            None | Some(Json::Null) => Ok(None),
            Some(v) => v.as_f64().filter(|n| *n > 0.0).map(Some).ok_or_else(|| {
                ras_i18n::trf!(
                    "`pictures` の `{key}` の `{k}` は正の数（ポイント）です",
                    "`{k}` of `{key}` of `pictures` is a positive number (points)"
                )
            }),
        }
    };
    let (width, height) = match (size("width")?, size("height")?) {
        (Some(a), Some(b)) => (a, b),
        (Some(a), None) => (a, h * a / w.max(f64::EPSILON)),
        (None, Some(b)) => (w * b / h.max(f64::EPSILON), b),
        (None, None) => (w, h),
    };
    let title = text("title").unwrap_or_else(|| {
        name.as_deref()
            .map(|f| {
                let base = f.rsplit(['/', '\\']).next().unwrap_or(f);
                base.rsplit_once('.').map_or(base, |(b, _)| b).to_string()
            })
            .unwrap_or_else(|| "image".to_string())
    });
    Ok(PictureChange {
        picture: HeaderPicture {
            at: String::new(),
            title,
            width,
            height,
            data,
        },
        code: p.get("code").and_then(Json::as_bool).unwrap_or(true),
    })
}

/// Whether Excel knows the paper (`XlPaperSize`: 1 to 41 on every printer's list, the others
/// by the printer; 256 is the user's).
pub fn paper_known(n: u32) -> bool {
    (1..=118).contains(&n) || n == 256
}

/// A margin as the file writes it (the shortest text that reads back the same).
fn inches(v: f64) -> String {
    format!("{v}")
}

/// The file with how the sheet is printed changed as `change` says.
pub(super) fn setup(bytes: &[u8], sheet: &str, change: &SetupChange) -> Result<Vec<u8>> {
    if let Some(n) = change.scale.filter(|n| !(10..=400).contains(n)) {
        return Err(ras_i18n::trf!(
            "拡大/縮小 {n} は指定できません（10 から 400）",
            "The scale {n} is not allowed (10 to 400)"
        ));
    }
    if let Some(n) = change.paper.filter(|n| !paper_known(*n)) {
        return Err(ras_i18n::trf!(
            "用紙サイズ {n} は指定できません",
            "The paper size {n} is not allowed"
        ));
    }
    let s = Sheet::open(bytes, sheet)?;
    let root = read_sheet(&s)?;
    let p = scan::prefix(root.name);
    let doc = &s.doc;
    let mut edits = Edits::default();
    let on = |b: bool| b.then(|| "1".to_string());
    // An element of the sheet with its attributes changed: made when it is not there and
    // something is set, taken away (`drop_empty`) when nothing is left on it.
    let element =
        |edits: &mut Edits, name: &str, changes: &[(&str, Option<String>)], drop_empty: bool| {
            if changes.is_empty() {
                return;
            }
            match root.child(name) {
                Some(el) => {
                    let tag = retag(doc, el, changes);
                    if tag == doc[el.open.clone()] {
                        return;
                    }
                    if drop_empty && tag == format!("<{}/>", el.name) {
                        edits.replace(el.span(), "");
                    } else {
                        edits.replace(el.open.clone(), tag);
                    }
                }
                None if changes.iter().any(|(_, v)| v.is_some()) => {
                    let mut tag = format!("<{p}{name}");
                    for (k, v) in changes {
                        if let Some(v) = v {
                            tag.push_str(&format!(" {k}=\"{}\"", scan::escape(v)));
                        }
                    }
                    edits.insert(place(&root, name), tag + "/>");
                }
                None => {}
            }
        };

    // printOptions
    let mut options: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(b) = change.center_h {
        options.push(("horizontalCentered", on(b)));
    }
    if let Some(b) = change.center_v {
        options.push(("verticalCentered", on(b)));
    }
    if let Some(b) = change.headings {
        options.push(("headings", on(b)));
    }
    if let Some(b) = change.gridlines {
        options.push(("gridLines", on(b)));
    }
    element(&mut edits, "printOptions", &options, true);

    // pageMargins (all six, as the schema asks)
    let margins: Vec<(&str, Option<String>)> = MARGIN_NAMES
        .iter()
        .zip(&change.margins)
        .filter_map(|(name, v)| v.map(|v| (*name, Some(inches(v)))))
        .collect();
    let defaults: Vec<(&str, String)> = MARGIN_NAMES
        .iter()
        .zip(MARGINS_NORMAL)
        .map(|(name, v)| (*name, inches(v)))
        .collect();
    if !margins.is_empty() {
        match root.child("pageMargins") {
            Some(_) => element(&mut edits, "pageMargins", &margins, false),
            None => {
                // (In the order Excel writes them.)
                let all: Vec<(&str, Option<String>)> = defaults
                    .iter()
                    .map(|(name, v)| {
                        let given = margins.iter().find(|(k, _)| k == name);
                        (*name, given.map_or(Some(v.clone()), |(_, v)| v.clone()))
                    })
                    .collect();
                element(&mut edits, "pageMargins", &all, false);
            }
        }
    }

    // pageSetup
    let mut page: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(n) = change.paper {
        page.push(("paperSize", Some(n.to_string())));
    }
    if let Some(n) = change.scale {
        page.push(("scale", (n != 100).then(|| n.to_string())));
    }
    if let Some(first) = change.first_page {
        page.push(("firstPageNumber", first.map(|n| n.to_string())));
        page.push(("useFirstPageNumber", first.map(|_| "1".to_string())));
    }
    if let Some(n) = change.fit_wide {
        page.push(("fitToWidth", (n != 1).then(|| n.to_string())));
    }
    if let Some(n) = change.fit_tall {
        page.push(("fitToHeight", (n != 1).then(|| n.to_string())));
    }
    if let Some(across) = change.across {
        page.push(("pageOrder", across.then(|| "overThenDown".to_string())));
    }
    if let Some(landscape) = change.landscape {
        let text = if landscape { "landscape" } else { "portrait" };
        page.push(("orientation", Some(text.to_string())));
    }
    if let Some(b) = change.black_and_white {
        page.push(("blackAndWhite", on(b)));
    }
    if let Some(b) = change.draft {
        page.push(("draft", on(b)));
    }
    if let Some(c) = &change.comments {
        page.push(("cellComments", (c != "none").then(|| c.clone())));
    }
    if let Some(c) = &change.errors {
        page.push(("errors", (c != "displayed").then(|| c.clone())));
    }
    // (Excel reads a `pageSetup` that names no paper as Letter; a sheet without one is printed
    // on the printer's paper, taken as A4 here: the new element says so.)
    if root.child("pageSetup").is_none()
        && change.paper.is_none()
        && page.iter().any(|(_, v)| v.is_some())
    {
        page.insert(0, ("paperSize", Some("9".to_string())));
    }
    element(&mut edits, "pageSetup", &page, false);

    // sheetPr/pageSetUpPr fitToPage
    if let Some(fit) = change.fit {
        let set = [("fitToPage", on(fit))];
        match root.child("sheetPr") {
            Some(pr) => match pr.child("pageSetUpPr") {
                Some(el) => {
                    let tag = retag(doc, el, &set);
                    if tag == format!("<{}/>", el.name) {
                        // (Nothing else on the sheet's properties: they go too.)
                        if pr.children.len() == 1
                            && doc[pr.open.clone()] == format!("<{}>", pr.name)
                        {
                            edits.replace(pr.span(), "");
                        } else {
                            edits.replace(el.span(), "");
                        }
                    } else if tag != doc[el.open.clone()] {
                        edits.replace(el.open.clone(), tag);
                    }
                }
                None if !fit => {}
                None if doc[pr.open.clone()].ends_with("/>") => {
                    let open = &doc[pr.open.clone()];
                    edits.replace(
                        pr.span(),
                        format!(
                            "{}><{p}pageSetUpPr fitToPage=\"1\"/></{}>",
                            &open[..open.len() - 2],
                            pr.name
                        ),
                    );
                }
                // (The last of the sheet's properties.)
                None => edits.insert(pr.inner.end, format!("<{p}pageSetUpPr fitToPage=\"1\"/>")),
            },
            None if fit => edits.insert(
                root.inner.start,
                format!("<{p}sheetPr><{p}pageSetUpPr fitToPage=\"1\"/></{p}sheetPr>"),
            ),
            None => {}
        }
    }

    // headerFooter: its six headers and footers (in the schema's order) and its options
    let found = root.child("headerFooter");
    let now: [String; 6] = HEADER_KINDS.map(|(name, _)| {
        found
            .and_then(|h| h.child(name))
            .map(|e| scan::unescape(&doc[e.inner.clone()]))
            .unwrap_or_default()
    });
    let sections = change.section_changes(&now);
    let options = [
        ("differentOddEven", change.different_odd_even, false),
        ("differentFirst", change.different_first, false),
        ("scaleWithDoc", change.scale_with_doc, true),
        ("alignWithMargins", change.align_with_margins, true),
    ];
    if sections.iter().flatten().any(Option::is_some) || options.iter().any(|o| o.1.is_some()) {
        let mut texts = now.clone();
        for (i, s) in sections.iter().enumerate() {
            if s.iter().any(Option::is_some) {
                texts[i] = changed_header(&now[i], s)?;
            }
        }
        let inner: String = HEADER_KINDS
            .iter()
            .zip(&texts)
            .filter(|(_, t)| !t.is_empty())
            .map(|((name, _), t)| format!("<{p}{name}>{}</{p}{name}>", scan::escape(t)))
            .collect();
        // (The options as they are, those changed written as Excel writes them: only when
        // they are not the default.)
        let attrs: Vec<(&str, Option<String>)> = options
            .iter()
            .filter_map(|(name, set, default)| {
                set.map(|b| {
                    (
                        *name,
                        (b != *default).then(|| if b { "1" } else { "0" }.to_string()),
                    )
                })
            })
            .collect();
        let open = match found {
            Some(h) => retag(doc, h, &attrs),
            None => {
                let mut tag = format!("<{p}headerFooter");
                for (k, v) in &attrs {
                    if let Some(v) = v {
                        tag.push_str(&format!(" {k}=\"{v}\""));
                    }
                }
                tag + ">"
            }
        };
        let start = open
            .strip_suffix("/>")
            .map_or(open.clone(), |t| format!("{t}>"));
        let bare = start == format!("<{p}headerFooter>");
        let new = if inner.is_empty() && bare {
            String::new()
        } else {
            format!("{start}{inner}</{p}headerFooter>")
        };
        match found {
            Some(h) => edits.replace(h.span(), new),
            None if new.is_empty() => {}
            None => edits.insert(place(&root, "headerFooter"), new),
        }
    }

    let mut out = if edits.is_empty() {
        bytes.to_vec()
    } else {
        let doc = edits.apply(doc);
        s.finish(Some(doc))?
    };
    if !change.pictures.is_empty() {
        out = super::headers::set_pictures(&out, sheet, &change.pictures)?;
    }

    // 印刷タイトル: the sheet's name `_xlnm.Print_Titles`.
    if change.title_rows.is_some() || change.title_cols.is_some() {
        const NAME: &str = "_xlnm.Print_Titles";
        let (rows, cols) = own_name(&out, sheet, NAME)?
            .map(|t| titles_of(&t))
            .unwrap_or_default();
        let rows = change.title_rows.unwrap_or(rows);
        let cols = change.title_cols.unwrap_or(cols);
        out = set_own_text(&out, sheet, NAME, false, &|exact| {
            titles_text(exact, rows, cols)
        })?;
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn headers_are_taken_apart_and_put_together() {
        assert_eq!(
            split_header("&Lleft &D x&R&P / &N&C&A"),
            [
                "left &D x".to_string(),
                "&A".to_string(),
                "&P / &N".to_string()
            ]
        );
        assert_eq!(
            split_header("&L&\"Arial,Bold\"&14Big&Ca && b &Z&F&R12&T"),
            [
                "&\"Arial,Bold\"&14Big".to_string(),
                "a && b &Z&F".to_string(),
                "12&T".to_string()
            ]
        );
        // (No section code: the center. A font named with an L is not a section.)
        assert_eq!(split_header("title")[1], "title");
        assert_eq!(
            split_header("&C&\"Lucida,Regular\"x")[1],
            "&\"Lucida,Regular\"x"
        );
        assert_eq!(
            join_header(&["a".into(), String::new(), "&P".into()]),
            "&La&R&P"
        );
        // A section that names another adds to it, and the section set comes last, as in Excel.
        assert_eq!(
            changed_header("", &[Some("big&R tail".into()), None, None]).unwrap(),
            "&Lbig&R tail"
        );
        let moved = changed_header(
            "&Lleft &D x&C&A&R&P / &N",
            &[None, Some("top&Rright now".into()), None],
        )
        .unwrap();
        assert_eq!(moved, "&Lleft &D x&R&P / &Nright now&Ctop");
        assert_eq!(
            split_header(&moved),
            [
                "left &D x".to_string(),
                "top".to_string(),
                "&P / &Nright now".to_string()
            ]
        );
        assert!(changed_header("", &[None, Some("x".repeat(254)), None]).is_err());
        assert!(changed_header("", &[None, Some("x".repeat(253)), None]).is_ok());
    }

    #[test]
    fn title_rows_and_columns_are_read_as_excel_reads_them() {
        assert_eq!(title_lines("$1:$2", false), Some((0, 1)));
        assert_eq!(title_lines("3:3", false), Some((2, 2)));
        assert_eq!(title_lines("A1:B2", false), Some((0, 1)));
        assert_eq!(title_lines("3", false), None);
        assert_eq!(title_lines("A:B", false), None);
        assert_eq!(title_lines("xyz", false), None);
        assert_eq!(title_lines("Sheet2!1:1", false), None);
        assert_eq!(title_lines("1:2,5:6", false), None);
        assert_eq!(title_lines("A:B", true), Some((0, 1)));
        assert_eq!(title_lines("$C:$C", true), Some((2, 2)));
        assert_eq!(title_lines("B2", true), Some((1, 1)));
        assert_eq!(title_lines("1:2", true), None);
        assert_eq!(
            titles_of("Sheet1!$B:$B,Sheet1!$1:$2"),
            (Some((0, 1)), Some((1, 1)))
        );
        assert_eq!(titles_of("'a,b'!$3:$4"), (Some((2, 3)), None));
        assert_eq!(
            titles_text("a b", Some((0, 1)), Some((0, 0))).unwrap(),
            "'a b'!$A:$A,'a b'!$1:$2"
        );
        assert_eq!(titles_text("S", None, None), None);
    }
}
