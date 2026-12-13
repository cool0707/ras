//! The other workbooks a workbook file links to (`Workbook.LinkSources(xlExcelLinks)` of the
//! stand-in for Excel, spec §14.10.8): the external links of the file (`xl/externalLinks/`), as
//! Excel lists them (measured with Excel 2021).

use std::io::{Cursor, Read};

use crate::view::xml::{Node, parse};
use ras_ovba::package;

/// The largest part read.
const MAX_PART: u64 = 16 << 20;

fn part(zr: &mut zip::ZipArchive<Cursor<&[u8]>>, name: &str) -> Option<Node> {
    let f = zr.by_name(name).ok()?;
    let mut out = Vec::new();
    f.take(MAX_PART).read_to_end(&mut out).ok()?;
    parse(&out)
}

/// The relationships of a part (`xl/_rels/workbook.xml.rels`...): id → target.
fn relationships(zr: &mut zip::ZipArchive<Cursor<&[u8]>>, name: &str) -> Vec<(String, String)> {
    typed_relationships(zr, name)
        .into_iter()
        .map(|(id, target, _)| (id, target))
        .collect()
}

/// The relationships of a part: id, target and type.
fn typed_relationships(
    zr: &mut zip::ZipArchive<Cursor<&[u8]>>,
    name: &str,
) -> Vec<(String, String, String)> {
    part(zr, name)
        .map(|rels| {
            rels.children("Relationship")
                .filter_map(|r| {
                    Some((
                        r.attr("Id")?.to_string(),
                        r.attr("Target")?.to_string(),
                        r.attr("Type").unwrap_or_default().to_string(),
                    ))
                })
                .collect()
        })
        .unwrap_or_default()
}

/// The type of the relationship of a link to a workbook that had never been saved when the link
/// was made (its target is the workbook's name, `Book2`).
pub const PATH_MISSING: &str =
    "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing";

/// `%20` and the like of a URI.
fn unescape(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%'
            && i + 2 < bytes.len()
            && let Some(hex) = s.get(i + 1..i + 3)
            && let Ok(b) = u8::from_str_radix(hex, 16)
        {
            out.push(b);
            i += 3;
            continue;
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8(out).unwrap_or_else(|_| s.to_string())
}

/// The path Excel shows for the target of an external link, read in the workbook in the folder
/// `dir`: `file:///\\server\share\…` is the UNC path; a path from the root (`/folder/…`) is on
/// the drive of `dir`; any other is from `dir`. With the separator of `dir` (`\` on Windows).
pub fn link_path(target: &str, dir: &str) -> String {
    let windows = dir.contains('\\') || dir.as_bytes().get(1) == Some(&b':');
    let sep = if windows { '\\' } else { '/' };
    let mut t = unescape(target.strip_prefix("file:///").unwrap_or(target));
    if windows {
        t = t.replace('/', "\\");
    }
    let unc = t.starts_with("\\\\");
    let drive = t.as_bytes().get(1) == Some(&b':');
    if unc || drive || (!windows && t.starts_with('/')) {
        return t;
    }
    if t.starts_with(sep) {
        // From the root of the drive of the workbook.
        let root = if dir.as_bytes().get(1) == Some(&b':') {
            &dir[..2]
        } else {
            ""
        };
        return format!("{root}{t}");
    }
    let mut parts: Vec<&str> = dir.split(sep).filter(|p| !p.is_empty()).collect();
    let lead = if dir.starts_with("\\\\") {
        "\\\\"
    } else if dir.starts_with(sep) {
        if windows { "\\" } else { "/" }
    } else {
        ""
    };
    // Not above the share (`\\server\share`) or the drive (`C:`).
    let floor = if lead == "\\\\" {
        2
    } else {
        usize::from(parts.first().is_some_and(|p| p.ends_with(':')))
    };
    for seg in t.split(sep) {
        match seg {
            ".." => {
                if parts.len() > floor {
                    parts.pop();
                }
            }
            "." | "" => {}
            s => parts.push(s),
        }
    }
    format!("{lead}{}", parts.join(&sep.to_string()))
}

/// An external link of a workbook file (`xl/externalLinks/externalLinkN.xml`). The formulas
/// name the links by their place among the workbook's `externalReferences`: `[1]Sheet1!A1`.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct LinkPart {
    /// The relationship of the workbook to the part.
    pub rel_id: String,
    /// The part (`xl/externalLinks/externalLink1.xml`).
    pub part: String,
    /// Of a link to a workbook (`externalBook`): the target it names, as written (relative to
    /// the workbook's folder, or a `file:///` URL). None for a link to another program (DDE, OLE).
    pub target: Option<String>,
    /// The absolute path Excel 2021 writes beside it (`xxl21:alternateUrls`).
    pub absolute: Option<String>,
    /// The workbook it links to had never been saved (`xlPathMissing`): `target` is its name.
    pub unsaved: bool,
    /// The sheets of the workbook it links to, as the part keeps them (`sheetNames`).
    pub sheets: Vec<String>,
    /// The values of its cells the part keeps (`sheetDataSet`): (sheet, cell) → value.
    pub values: Vec<(usize, gridcraft_core::CellRef, gridcraft_core::Value)>,
}

impl LinkPart {
    /// The path Excel shows for the workbook it links to (`dir`: the folder of the workbook
    /// with the link; without one, a relative target is shown as it is written).
    pub fn path(&self, dir: Option<&str>) -> Option<String> {
        let to = self.absolute.as_deref().or(self.target.as_deref())?;
        if self.unsaved {
            return Some(unescape(to));
        }
        Some(match dir {
            Some(dir) => link_path(to, dir),
            None => {
                let rooted = to.starts_with("file:///")
                    || to.starts_with("\\\\")
                    || to.as_bytes().get(1) == Some(&b':');
                if rooted {
                    link_path(to, "C:\\")
                } else {
                    unescape(to)
                }
            }
        })
    }
}

/// The value of a cell the part of a link keeps.
fn cached_value(cell: &Node) -> gridcraft_core::Value {
    use gridcraft_core::{CellError, Value};
    let Some(v) = cell.child("v").map(|v| v.text.clone()) else {
        return Value::Empty;
    };
    match cell.attr("t") {
        Some("str" | "s" | "inlineStr") => Value::text(v),
        Some("b") => Value::Bool(v == "1" || v.eq_ignore_ascii_case("true")),
        Some("e") => Value::Error(CellError::parse(&v).unwrap_or(CellError::Ref)),
        _ => v
            .trim()
            .parse::<f64>()
            .map(Value::number)
            .unwrap_or(Value::text(v)),
    }
}

/// A link as the model has it (`Workbook::external_links`), with the values it keeps as values
/// of the engine.
pub fn link_part(l: &umya_spreadsheet::ExternalLink) -> LinkPart {
    use gridcraft_core::{CellError, Value};
    use umya_spreadsheet::ExternalValue as V;
    LinkPart {
        target: l.target.clone(),
        absolute: l.absolute.clone(),
        unsaved: l.unsaved,
        sheets: l.sheets.clone(),
        values: l
            .values
            .iter()
            .map(|c| {
                let v = match &c.value {
                    V::Number(n) => Value::number(*n),
                    V::Text(t) => Value::text(t.clone()),
                    V::Bool(b) => Value::Bool(*b),
                    V::Error(e) => Value::Error(CellError::parse(e).unwrap_or(CellError::Ref)),
                };
                (
                    c.sheet,
                    gridcraft_core::CellRef::new(c.row - 1, c.col - 1),
                    v,
                )
            })
            .collect(),
        ..LinkPart::default()
    }
}

/// The values a link keeps (`LinkPart::values`) as the model has them.
pub fn model_values(
    values: &[(usize, gridcraft_core::CellRef, gridcraft_core::Value)],
) -> Vec<umya_spreadsheet::ExternalCell> {
    use gridcraft_core::Value;
    use umya_spreadsheet::ExternalValue as V;
    values
        .iter()
        .filter_map(|(sheet, at, v)| {
            let value = match v {
                Value::Number(n) => V::Number(*n),
                Value::Bool(b) => V::Bool(*b),
                Value::Error(e) => V::Error(e.to_string()),
                Value::Text(s) => V::Text(s.to_string()),
                _ => return None,
            };
            Some(umya_spreadsheet::ExternalCell {
                sheet: *sheet,
                col: at.col + 1,
                row: at.row + 1,
                value,
            })
        })
        .collect()
}

/// The external links of the workbook file `data`, in the order of its `externalReferences`
/// (`[1]` is the first). A link whose part cannot be read is there without a target.
pub fn link_parts(data: &[u8]) -> Vec<LinkPart> {
    let Ok(mut zr) = zip::ZipArchive::new(Cursor::new(data)) else {
        return Vec::new();
    };
    let Some(book) = part(&mut zr, "xl/workbook.xml") else {
        return Vec::new();
    };
    let rels = relationships(&mut zr, "xl/_rels/workbook.xml.rels");
    let ids: Vec<String> = book
        .child("externalReferences")
        .map(|x| {
            x.children("externalReference")
                .filter_map(|r| r.attr("id").map(str::to_string))
                .collect()
        })
        .unwrap_or_default();
    let mut out = Vec::new();
    for id in ids {
        let mut link = LinkPart {
            rel_id: id.clone(),
            ..LinkPart::default()
        };
        if let Some((_, target)) = rels.iter().find(|(i, _)| *i == id) {
            link.part = package::resolve_target("xl/workbook.xml", target);
        }
        let node = part(&mut zr, &link.part);
        if let Some(book) = node.as_ref().and_then(|n| n.child("externalBook")) {
            let link_rels = typed_relationships(&mut zr, &package::rels_part_for(&link.part));
            let target_of = |rid: Option<&str>| {
                rid.and_then(|rid| link_rels.iter().find(|(i, _, _)| i == rid))
                    .map(|(_, t, _)| t.clone())
            };
            link.target = target_of(book.attr("id"));
            link.unsaved = book.attr("id").is_some_and(|rid| {
                link_rels
                    .iter()
                    .any(|(i, _, ty)| i == rid && ty.eq_ignore_ascii_case(PATH_MISSING))
            });
            // The absolute path Excel 2021 writes beside the link is what it shows: a link
            // saved as `/folder/…` is on that path's drive (`Z:`), not the workbook's.
            link.absolute = target_of(
                book.child("alternateUrls")
                    .and_then(|a| a.child("absoluteUrl"))
                    .and_then(|u| u.attr("id")),
            );
            link.sheets = book
                .child("sheetNames")
                .map(|s| {
                    s.children("sheetName")
                        .filter_map(|n| n.attr("val").map(str::to_string))
                        .collect()
                })
                .unwrap_or_default();
            if let Some(set) = book.child("sheetDataSet") {
                for data in set.children("sheetData") {
                    let Some(si) = data.attr("sheetId").and_then(|s| s.parse::<usize>().ok())
                    else {
                        continue;
                    };
                    for row in data.children("row") {
                        for cell in row.children("cell") {
                            if let Some(at) =
                                cell.attr("r").and_then(gridcraft_core::CellRef::parse)
                            {
                                link.values.push((si, at, cached_value(cell)));
                            }
                        }
                    }
                }
            }
        }
        out.push(link);
    }
    out
}

/// The workbooks the workbook file `data` links to, in the order of its external links, as
/// `Workbook.LinkSources(xlExcelLinks)` lists them; `dir` is the folder of the workbook (for
/// the links relative to it). The links to other programs (DDE, OLE) are not among them.
pub fn workbook_links(data: &[u8], dir: &str) -> Vec<String> {
    let mut out: Vec<String> = Vec::new();
    for link in link_parts(data) {
        if link.target.is_none() {
            continue;
        }
        if let Some(p) = link.path(Some(dir))
            && !out.contains(&p)
        {
            out.push(p);
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::{link_path, workbook_links};
    use std::io::Write;

    #[test]
    fn the_links_of_a_file_in_their_order() {
        let mut data = Vec::new();
        {
            let mut z = zip::ZipWriter::new(std::io::Cursor::new(&mut data));
            let opts = zip::write::SimpleFileOptions::default();
            let rel =
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";
            let ext = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
            let parts: Vec<(String, String)> = vec![
                (
                    "xl/workbook.xml".into(),
                    r#"<workbook xmlns:r="r"><sheets/><externalReferences><externalReference r:id="rId9"/><externalReference r:id="rId8"/></externalReferences></workbook>"#.into(),
                ),
                (
                    "xl/_rels/workbook.xml.rels".into(),
                    format!(r#"<Relationships><Relationship Id="rId8" Type="{rel}" Target="externalLinks/externalLink2.xml"/><Relationship Id="rId9" Type="{rel}" Target="externalLinks/externalLink1.xml"/></Relationships>"#),
                ),
                (
                    "xl/externalLinks/externalLink1.xml".into(),
                    r#"<externalLink xmlns:r="r"><externalBook r:id="rId2"/></externalLink>"#.into(),
                ),
                (
                    "xl/externalLinks/_rels/externalLink1.xml.rels".into(),
                    format!(r#"<Relationships><Relationship Id="rId1" Type="{ext}" Target="../../a.xlsx" TargetMode="External"/><Relationship Id="rId2" Type="{ext}" Target="/data/a.xlsx" TargetMode="External"/></Relationships>"#),
                ),
                (
                    "xl/externalLinks/externalLink2.xml".into(),
                    r#"<externalLink xmlns:r="r" xmlns:xxl21="x"><externalBook r:id="rId2"><xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId1"/></xxl21:alternateUrls></externalBook></externalLink>"#.into(),
                ),
                (
                    "xl/externalLinks/_rels/externalLink2.xml.rels".into(),
                    format!(r#"<Relationships><Relationship Id="rId1" Type="{ext}" Target="file:///\\server\share\b%20c.xls" TargetMode="External"/><Relationship Id="rId2" Type="{ext}" Target="/share/b%20c.xls" TargetMode="External"/></Relationships>"#),
                ),
            ];
            for (name, text) in parts {
                z.start_file(name, opts).unwrap();
                z.write_all(text.as_bytes()).unwrap();
            }
            z.finish().unwrap();
        }
        // In the order of `externalReferences`; the target `externalBook` names, or its absolute
        // path beside it.
        assert_eq!(
            workbook_links(&data, r"C:\books"),
            [r"C:\data\a.xlsx", r"\\server\share\b c.xls"]
        );
        assert!(workbook_links(b"not a zip", r"C:\books").is_empty());
    }

    #[test]
    fn paths_as_excel_shows_them() {
        let dir = r"C:\Users\me\works\checker\test\fixtures";
        // A share, with %20 for the spaces.
        assert_eq!(
            link_path(r"file:///\\Soumuka-lan\share\◆%20%20調査\意見.xls", dir),
            r"\\Soumuka-lan\share\◆  調査\意見.xls"
        );
        // Beside the workbook, and up from it.
        assert_eq!(
            link_path("2_報告書.xlsx", dir),
            r"C:\Users\me\works\checker\test\fixtures\2_報告書.xlsx"
        );
        assert_eq!(
            link_path(
                "../../../../../９）保全公社/2026年度/報告書.xlsx",
                r"C:\a\b\c\d\e"
            ),
            r"C:\９）保全公社\2026年度\報告書.xlsx"
        );
        // From the root of the drive.
        assert_eq!(
            link_path("/９）保全公社/報告書.xlsx", dir),
            r"C:\９）保全公社\報告書.xlsx"
        );
        assert_eq!(link_path(r"file:///D:\data\a.xlsx", dir), r"D:\data\a.xlsx");
        // Elsewhere than on Windows.
        assert_eq!(link_path("../a.xlsx", "/home/me/books"), "/home/me/a.xlsx");
    }
}
