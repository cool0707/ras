//! Creation of a minimal, empty workbook package.

use std::io::{Cursor, Write};

use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

use crate::opc::{CT_XLAM_MAIN, CT_XLSM_MAIN, CT_XLSX_MAIN};
use crate::xml::escape_attr;

/// The flavour of workbook [`create_workbook`] produces.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum BookKind {
    /// Macro-enabled workbook (`.xlsm`).
    Xlsm,
    /// Add-in (`.xlam`).
    Xlam,
    /// Plain workbook (`.xlsx`), cannot hold a VBA project.
    Xlsx,
}

const XML_DECL: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
const NS_MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

/// Makes sheet names acceptable to Excel: 1 to 31 characters, none of
/// `: \ / ? * [ ]`, no leading or trailing apostrophe, unique ignoring case.
fn sanitize_sheet_names(names: &[&str]) -> Vec<String> {
    let mut result: Vec<String> = Vec::new();
    for (index, raw) in names.iter().enumerate() {
        let mut name: String = raw
            .chars()
            .map(|c| {
                if matches!(c, ':' | '\\' | '/' | '?' | '*' | '[' | ']') || c.is_control() {
                    '_'
                } else {
                    c
                }
            })
            .collect();
        name = name.trim_matches('\'').to_string();
        if name.encode_utf16().count() > 31 {
            let mut units = 0usize;
            name = name
                .chars()
                .take_while(|c| {
                    units += c.len_utf16();
                    units <= 31
                })
                .collect();
        }
        if name.trim().is_empty() {
            name = format!("Sheet{}", index + 1);
        }
        let base = name.clone();
        let mut n = 2usize;
        while result
            .iter()
            .any(|existing| existing.to_lowercase() == name.to_lowercase())
        {
            let suffix = format!(" ({n})");
            let keep: String = base
                .chars()
                .take(31usize.saturating_sub(suffix.chars().count()))
                .collect();
            name = format!("{keep}{suffix}");
            n += 1;
        }
        result.push(name);
    }
    if result.is_empty() {
        result.push("Sheet1".to_string());
    }
    result
}

/// The font of the style 標準 (Normal) of a new workbook, as Excel 2016 and later sets it for
/// the language of Office: the font the cells are written in and the column widths are
/// measured with.
#[derive(Debug, Clone, PartialEq)]
pub struct DefaultFont {
    pub name: &'static str,
    pub size: f64,
    /// `family` of the font (2: swiss, 1: roman, 3: modern).
    pub family: u8,
    /// `charset` of the font (128: Shift_JIS, ...), when not Western.
    pub charset: Option<u8>,
    /// The name of the style Normal in that language.
    pub style: &'static str,
}

impl DefaultFont {
    /// Excel's for a language (`ja`, `ja-JP`, `zh-CN`, `zh-TW`, `ko-KR`, ...): Calibri for those
    /// without one of their own.
    pub fn for_language(lang: &str) -> DefaultFont {
        let lang = lang.to_ascii_lowercase().replace('_', "-");
        let primary = lang.split('-').next().unwrap_or("");
        match primary {
            "ja" => DefaultFont {
                name: "游ゴシック",
                size: 11.0,
                family: 2,
                charset: Some(128),
                style: "標準",
            },
            "ko" => DefaultFont {
                name: "맑은 고딕",
                size: 11.0,
                family: 2,
                charset: Some(129),
                style: "표준",
            },
            "zh" if ["tw", "hk", "mo", "hant"]
                .iter()
                .any(|r| lang.split('-').skip(1).any(|p| p == *r)) =>
            {
                DefaultFont {
                    name: "新細明體",
                    size: 12.0,
                    family: 1,
                    charset: Some(136),
                    style: "一般",
                }
            }
            "zh" => DefaultFont {
                name: "等线",
                size: 11.0,
                family: 2,
                charset: Some(134),
                style: "常规",
            },
            _ => DefaultFont {
                name: "Calibri",
                size: 11.0,
                family: 2,
                charset: None,
                style: "Normal",
            },
        }
    }
}

/// Builds a minimal valid, empty workbook (the bytes of the OPC package)
/// with the given sheet names.
///
/// Sheets get the code names `Sheet1`, `Sheet2`, ... in order, the workbook
/// the code name `ThisWorkbook`. The package has no VBA project; use
/// [`crate::pack`] to add one. Invalid sheet names are sanitised and an
/// empty list yields a single sheet `Sheet1`.
pub fn create_workbook(kind: BookKind, sheet_names: &[&str]) -> Vec<u8> {
    create_workbook_with_font(kind, sheet_names, &DefaultFont::for_language("en"))
}

/// [`create_workbook`] with the style Normal in `font` (a new workbook as Excel makes it for
/// the language of Office: [`DefaultFont::for_language`]).
pub fn create_workbook_with_font(
    kind: BookKind,
    sheet_names: &[&str],
    font: &DefaultFont,
) -> Vec<u8> {
    let names = sanitize_sheet_names(sheet_names);
    let main_type = match kind {
        BookKind::Xlsm => CT_XLSM_MAIN,
        BookKind::Xlam => CT_XLAM_MAIN,
        BookKind::Xlsx => CT_XLSX_MAIN,
    };

    let mut content_types = format!(
        "{XML_DECL}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"{main_type}\"/>"
    );
    let mut workbook = format!(
        "{XML_DECL}<workbook xmlns=\"{NS_MAIN}\" xmlns:r=\"{NS_REL}\"><workbookPr codeName=\"ThisWorkbook\"/><bookViews><workbookView/></bookViews><sheets>"
    );
    let mut workbook_rels = format!("{XML_DECL}<Relationships xmlns=\"{NS_PKG_REL}\">");
    let mut parts: Vec<(String, String)> = Vec::new();
    for (index, name) in names.iter().enumerate() {
        let n = index + 1;
        content_types.push_str(&format!(
            "<Override PartName=\"/xl/worksheets/sheet{n}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
        ));
        workbook.push_str(&format!(
            "<sheet name=\"{}\" sheetId=\"{n}\" r:id=\"rId{n}\"/>",
            escape_attr(name)
        ));
        workbook_rels.push_str(&format!(
            "<Relationship Id=\"rId{n}\" Type=\"{NS_REL}/worksheet\" Target=\"worksheets/sheet{n}.xml\"/>"
        ));
        parts.push((
            format!("xl/worksheets/sheet{n}.xml"),
            format!(
                "{XML_DECL}<worksheet xmlns=\"{NS_MAIN}\"><sheetPr codeName=\"Sheet{n}\"/><sheetData/></worksheet>"
            ),
        ));
    }
    let styles_id = names.len() + 1;
    content_types.push_str("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>");
    workbook.push_str("</sheets></workbook>");
    workbook_rels.push_str(&format!(
        "<Relationship Id=\"rId{styles_id}\" Type=\"{NS_REL}/styles\" Target=\"styles.xml\"/></Relationships>"
    ));
    let root_rels = format!(
        "{XML_DECL}<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_REL}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"
    );
    let charset = font
        .charset
        .map(|c| format!("<charset val=\"{c}\"/>"))
        .unwrap_or_default();
    let styles = format!(
        "{XML_DECL}<styleSheet xmlns=\"{NS_MAIN}\"><fonts count=\"1\"><font><sz val=\"{}\"/><name val=\"{}\"/><family val=\"{}\"/>{charset}</font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"{}\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>",
        font.size,
        escape_attr(font.name),
        font.family,
        escape_attr(font.style),
    );

    let mut entries: Vec<(String, String)> = vec![
        ("[Content_Types].xml".to_string(), content_types),
        ("_rels/.rels".to_string(), root_rels),
        ("xl/workbook.xml".to_string(), workbook),
        ("xl/_rels/workbook.xml.rels".to_string(), workbook_rels),
    ];
    entries.extend(parts);
    entries.push(("xl/styles.xml".to_string(), styles));

    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for (name, text) in &entries {
        // Writing into memory cannot fail; should it ever, an empty result
        // is returned instead of panicking.
        if writer.start_file(name.as_str(), options).is_err()
            || writer.write_all(text.as_bytes()).is_err()
        {
            return Vec::new();
        }
    }
    match writer.finish() {
        Ok(cursor) => cursor.into_inner(),
        Err(_) => Vec::new(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_normal_font_follows_the_language() {
        assert_eq!(DefaultFont::for_language("ja-JP").name, "游ゴシック");
        assert_eq!(DefaultFont::for_language("ja").charset, Some(128));
        assert_eq!(DefaultFont::for_language("ko_KR").name, "맑은 고딕");
        assert_eq!(DefaultFont::for_language("zh-CN").name, "等线");
        assert_eq!(DefaultFont::for_language("zh-TW").size, 12.0);
        assert_eq!(DefaultFont::for_language("en-US").name, "Calibri");
        assert_eq!(DefaultFont::for_language("").name, "Calibri");
        let book = create_workbook_with_font(
            BookKind::Xlsx,
            &["Sheet1"],
            &DefaultFont::for_language("ja"),
        );
        let mut zip = zip::ZipArchive::new(Cursor::new(book)).unwrap();
        let mut styles = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("xl/styles.xml").unwrap(), &mut styles)
            .unwrap();
        assert!(
            styles.contains("<name val=\"游ゴシック\"/><family val=\"2\"/><charset val=\"128\"/>"),
            "{styles}"
        );
        assert!(styles.contains("<cellStyle name=\"標準\""), "{styles}");
    }

    #[test]
    fn sheet_names_are_sanitised() {
        assert_eq!(sanitize_sheet_names(&[]), vec!["Sheet1"]);
        assert_eq!(
            sanitize_sheet_names(&["a/b", "A_B", "", "'q'", &"x".repeat(40)]),
            vec![
                "a_b".to_string(),
                "A_B (2)".to_string(),
                "Sheet3".to_string(),
                "q".to_string(),
                "x".repeat(31)
            ]
        );
    }
}
