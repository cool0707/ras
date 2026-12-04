//! The other workbooks a workbook file links to (`Workbook.LinkSources(xlExcelLinks)` of the
//! stand-in for Excel, spec §14.10.8): the external links of the file (`xl/externalLinks/`), as
//! Excel lists them (measured with Excel 2021).

use std::io::{Cursor, Read};

use crate::view::xml::{Node, parse};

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
    part(zr, name)
        .map(|rels| {
            rels.children("Relationship")
                .filter_map(|r| Some((r.attr("Id")?.to_string(), r.attr("Target")?.to_string())))
                .collect()
        })
        .unwrap_or_default()
}

/// The part a relationship of `from` (a part's name) points at.
fn resolve_part(from: &str, target: &str) -> String {
    if let Some(abs) = target.strip_prefix('/') {
        return abs.to_string();
    }
    let mut parts: Vec<&str> = from.split('/').collect();
    parts.pop();
    for seg in target.split('/') {
        match seg {
            ".." => {
                parts.pop();
            }
            "." | "" => {}
            s => parts.push(s),
        }
    }
    parts.join("/")
}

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

/// The workbooks the workbook file `data` links to, in the order of its external links, as
/// `Workbook.LinkSources(xlExcelLinks)` lists them; `dir` is the folder of the workbook (for
/// the links relative to it). The links to other programs (DDE, OLE) are not among them.
pub fn workbook_links(data: &[u8], dir: &str) -> Vec<String> {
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
    let mut out: Vec<String> = Vec::new();
    for id in ids {
        let Some((_, target)) = rels.iter().find(|(i, _)| *i == id) else {
            continue;
        };
        let name = resolve_part("xl/workbook.xml", target);
        let Some(link) = part(&mut zr, &name) else {
            continue;
        };
        let Some(book) = link.child("externalBook") else {
            continue;
        };
        // The absolute path Excel 2021 writes beside the link (`xxl21:alternateUrls`) is what it
        // shows: a link saved as `/folder/…` is on that path's drive (`Z:`), not the workbook's.
        let Some(book_id) = book
            .child("alternateUrls")
            .and_then(|a| a.child("absoluteUrl"))
            .and_then(|u| u.attr("id"))
            .or_else(|| book.attr("id"))
        else {
            continue;
        };
        let (folder, file) = name.rsplit_once('/').unwrap_or(("", name.as_str()));
        let link_rels = relationships(&mut zr, &format!("{folder}/_rels/{file}.rels"));
        if let Some((_, to)) = link_rels.iter().find(|(i, _)| i == book_id) {
            let p = link_path(to, dir);
            if !out.contains(&p) {
                out.push(p);
            }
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
