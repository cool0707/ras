//! The OPC (zip) package of a workbook as a container: its parts by name, the relationships
//! between them, and writing it again with some parts changed while every other entry is copied
//! as it is stored.
//!
//! `ras-ovba` itself (the VBA project and the sheets) and `ras-workbook` (the edits of
//! `ras book edit` and the sheet preview) read and write packages through this.

use std::collections::{BTreeMap, HashSet};
use std::io::{Cursor, Read, Write};

use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::error::OvbaError;
use crate::xml::{self, TagKind};

/// A relationship of a relationship part.
#[derive(Clone, Debug)]
pub struct Relationship {
    pub id: String,
    pub rel_type: String,
    /// The target as it is written: resolve it with [`resolve_target`].
    pub target: String,
    /// The target is outside the package (`TargetMode="External"`).
    pub external: bool,
}

/// An opened package. It reads from bytes it owns (`Vec<u8>`) or borrows (`&[u8]`).
pub struct Package<B = Vec<u8>> {
    archive: ZipArchive<Cursor<B>>,
    names: Vec<String>,
}

impl<B: AsRef<[u8]>> Package<B> {
    pub fn open(bytes: B) -> Result<Package<B>, OvbaError> {
        if bytes
            .as_ref()
            .starts_with(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1])
        {
            return Err(OvbaError::UnsupportedFormat(
                "the file is a compound file (a legacy .xls workbook or a password-encrypted workbook), not an Open XML package".into(),
            ));
        }
        let archive = ZipArchive::new(Cursor::new(bytes))?;
        let names = (0..archive.len())
            .map(|i| archive.name_for_index(i).unwrap_or("").to_string())
            .collect();
        Ok(Package { archive, names })
    }

    /// The names of the zip entries, in the order of the file.
    pub fn names(&self) -> &[String] {
        &self.names
    }

    /// Finds the zip entry for a part name (part names are case-insensitive).
    pub fn find(&self, part: &str) -> Option<&str> {
        let part = part.trim_start_matches('/');
        self.names
            .iter()
            .find(|n| n.as_str() == part)
            .or_else(|| self.names.iter().find(|n| n.eq_ignore_ascii_case(part)))
            .map(|s| s.as_str())
    }

    pub fn read(&mut self, part: &str) -> Result<Option<Vec<u8>>, OvbaError> {
        let Some(name) = self.find(part).map(|s| s.to_string()) else {
            return Ok(None);
        };
        let mut file = self.archive.by_name(&name)?;
        let mut data = Vec::with_capacity(file.size().min(1 << 26) as usize);
        file.read_to_end(&mut data)?;
        Ok(Some(data))
    }

    /// A part as text, and whether it is UTF-8 (only UTF-8 parts are ever edited).
    pub fn read_text(&mut self, part: &str) -> Result<Option<(String, bool)>, OvbaError> {
        match self.read(part)? {
            Some(bytes) => Ok(Some(xml::decode_part(&bytes, part)?)),
            None => Ok(None),
        }
    }

    /// Reads the beginning of a part (enough for the first elements of a
    /// sheet) as text.
    pub(crate) fn read_head(
        &mut self,
        part: &str,
        limit: usize,
    ) -> Result<Option<String>, OvbaError> {
        let Some(name) = self.find(part).map(|s| s.to_string()) else {
            return Ok(None);
        };
        let file = self.archive.by_name(&name)?;
        let mut data = Vec::with_capacity(limit.min(1 << 16));
        file.take(limit as u64).read_to_end(&mut data)?;
        if data.starts_with(&[0xFF, 0xFE]) || data.starts_with(&[0xFE, 0xFF]) {
            let len = data.len() & !1;
            return Ok(Some(xml::decode_part(&data[..len], part)?.0));
        }
        Ok(Some(String::from_utf8_lossy(&data).into_owned()))
    }

    /// What tells the contents of each entry from others without reading them: its name, its
    /// CRC-32 and its size.
    pub fn stamps(&mut self) -> Result<Vec<(String, u32, u64)>, OvbaError> {
        (0..self.archive.len())
            .map(|index| {
                let file = self.archive.by_index_raw(index)?;
                Ok((self.names[index].clone(), file.crc32(), file.size()))
            })
            .collect()
    }

    /// A package of the entries `names` only, copied as they are stored (not compressed
    /// again): what a rewrite replaces or removes, kept to put it back.
    pub fn extract(&mut self, names: &[String]) -> Result<Vec<u8>, OvbaError> {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for index in 0..self.archive.len() {
            if names.contains(&self.names[index]) {
                let file = self.archive.by_index_raw(index)?;
                writer.raw_copy_file(file)?;
            }
        }
        Ok(writer.finish()?.into_inner())
    }

    /// Writes a new package: entries listed in `replace` get new contents
    /// (in place, same position), entries in `remove` are dropped, every
    /// other entry is copied raw (no recompression) and `add` is appended.
    pub fn rewrite(
        &mut self,
        replace: &BTreeMap<String, Vec<u8>>,
        remove: &HashSet<String>,
        add: &[(String, Vec<u8>)],
    ) -> Result<Vec<u8>, OvbaError> {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        writer.set_raw_comment(self.archive.comment().to_vec().into_boxed_slice());
        for index in 0..self.archive.len() {
            let name = self.names[index].clone();
            if remove.contains(&name) {
                continue;
            }
            if let Some(data) = replace.get(&name) {
                let options = {
                    let original = self.archive.by_index_raw(index)?;
                    let mut options = SimpleFileOptions::default().compression_method(
                        match original.compression() {
                            CompressionMethod::Stored => CompressionMethod::Stored,
                            _ => CompressionMethod::Deflated,
                        },
                    );
                    if let Some(time) = original.last_modified() {
                        options = options.last_modified_time(time);
                    }
                    options
                };
                writer.start_file(name.as_str(), options)?;
                writer.write_all(data)?;
            } else {
                let file = self.archive.by_index_raw(index)?;
                writer.raw_copy_file(file)?;
            }
        }
        for (name, data) in add {
            let options =
                SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
            writer.start_file(name.as_str(), options)?;
            writer.write_all(data)?;
        }
        Ok(writer.finish()?.into_inner())
    }
}

/// Directory of a part (`xl/workbook.xml` -> `xl`).
pub fn part_dir(part: &str) -> &str {
    match part.rfind('/') {
        Some(i) => &part[..i],
        None => "",
    }
}

/// File name of a part (`xl/workbook.xml` -> `workbook.xml`).
pub fn part_file(part: &str) -> &str {
    match part.rfind('/') {
        Some(i) => &part[i + 1..],
        None => part,
    }
}

/// Name of the relationship part that belongs to `part`.
pub fn rels_part_for(part: &str) -> String {
    let dir = part_dir(part);
    if dir.is_empty() {
        format!("_rels/{}.rels", part_file(part))
    } else {
        format!("{dir}/_rels/{}.rels", part_file(part))
    }
}

/// Resolves a relationship target against the part that owns the
/// relationship part. Returns a zip entry name (no leading slash).
pub fn resolve_target(source_part: &str, target: &str) -> String {
    let target = target.replace('\\', "/");
    let mut segments: Vec<&str> = if target.starts_with('/') {
        Vec::new()
    } else {
        part_dir(source_part)
            .split('/')
            .filter(|s| !s.is_empty())
            .collect()
    };
    for segment in target.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }
    segments.join("/")
}

/// The relationships of a relationship part.
pub fn relationships(doc: &str) -> Vec<Relationship> {
    xml::tags(doc, 0)
        .filter(|t| t.kind != TagKind::Close && t.local() == "Relationship")
        .map(|t| relationship(&t))
        .collect()
}

fn relationship(tag: &xml::Tag) -> Relationship {
    Relationship {
        id: tag.attr("Id").unwrap_or_default(),
        rel_type: tag.attr("Type").unwrap_or_default(),
        target: tag.attr("Target").unwrap_or_default(),
        external: tag
            .attr("TargetMode")
            .is_some_and(|m| m.eq_ignore_ascii_case("External")),
    }
}

/// Edits of a relationship part (`_rels/….rels`), spliced into the document as it is.
pub mod rels {
    use crate::xml::{self, Edits};

    /// A relationship part without relationships.
    pub const EMPTY: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";

    /// An id no relationship of `doc` has: the first of `rId1`, `rId2`…
    pub fn unused_id(doc: &str) -> String {
        let used: Vec<String> = super::relationships(doc)
            .into_iter()
            .map(|r| r.id)
            .collect();
        (1..)
            .map(|n| format!("rId{n}"))
            .find(|id| !used.contains(id))
            .unwrap_or_default()
    }

    /// Adds a relationship after the others. `target` is written as it is given (relative to
    /// the part the relationships belong to, or what is outside the package when `external`).
    /// `None` when the document cannot be read.
    pub fn add(
        doc: &str,
        id: &str,
        rel_type: &str,
        target: &str,
        external: bool,
        edits: &mut Edits,
    ) -> Option<()> {
        let root = xml::tree(doc, &[])?;
        let mode = if external {
            " TargetMode=\"External\""
        } else {
            ""
        };
        let rel = format!(
            "<{}Relationship Id=\"{}\" Type=\"{}\" Target=\"{}\"{mode}/>",
            xml::prefix(root.name),
            xml::escape_attr(id),
            xml::escape_attr(rel_type),
            xml::escape_attr(target)
        );
        if root.open.end == root.end {
            // `<Relationships/>`: it is opened.
            let head = doc[root.open.clone()].trim_end_matches("/>");
            edits.replace(root.open.clone(), format!("{head}>{rel}</{}>", root.name));
        } else {
            edits.insert(root.inner.end, rel);
        }
        Some(())
    }

    /// Takes away the relationships `gone` tells.
    pub fn remove(doc: &str, edits: &mut Edits, gone: impl Fn(&super::Relationship) -> bool) {
        for tag in xml::tags(doc, 0).filter(|t| !t.is_close() && t.local() == "Relationship") {
            if !gone(&super::relationship(&tag)) {
                continue;
            }
            let end = if tag.is_empty() {
                tag.end
            } else {
                let close = format!("</{}>", tag.name);
                doc[tag.end..]
                    .find(&close)
                    .map_or(tag.end, |i| tag.end + i + close.len())
            };
            edits.replace(tag.start..end, "");
        }
    }

    #[cfg(test)]
    mod tests {
        use super::*;

        #[test]
        fn relationships_are_added_and_removed() {
            let doc = "<Relationships xmlns=\"u\"><Relationship Id=\"rId1\" Type=\"t/a\" Target=\"a.xml\"/><Relationship Id=\"rId3\" Type=\"t/b\" Target=\"b.xml\"></Relationship></Relationships>";
            assert_eq!(unused_id(doc), "rId2");
            let mut edits = Edits::default();
            add(doc, "rId2", "t/c", "c&d.xml", false, &mut edits).unwrap();
            remove(doc, &mut edits, |r| r.id == "rId3");
            assert_eq!(
                edits.apply(doc),
                "<Relationships xmlns=\"u\"><Relationship Id=\"rId1\" Type=\"t/a\" Target=\"a.xml\"/><Relationship Id=\"rId2\" Type=\"t/c\" Target=\"c&amp;d.xml\"/></Relationships>"
            );
            // A part without relationships, written as an empty element.
            let empty = "<Relationships xmlns=\"u\"/>";
            let mut edits = Edits::default();
            add(empty, "rId1", "t", "https://example.com/", true, &mut edits).unwrap();
            assert_eq!(
                edits.apply(empty),
                "<Relationships xmlns=\"u\"><Relationship Id=\"rId1\" Type=\"t\" Target=\"https://example.com/\" TargetMode=\"External\"/></Relationships>"
            );
            assert_eq!(unused_id(EMPTY), "rId1");
        }
    }
}

/// `[Content_Types].xml`: the content type of each part, by its extension (`Default`) or its
/// name (`Override`). The edits are spliced into the document as it is.
pub mod content_types {
    use crate::xml::{self, Edits};

    /// The name of the part.
    pub const PART: &str = "[Content_Types].xml";

    fn same_part(name: &str, part: &str) -> bool {
        name.trim_start_matches('/')
            .eq_ignore_ascii_case(part.trim_start_matches('/'))
    }

    /// The content type of the parts with the extension `ext` (`Default`).
    pub fn default_of(doc: &str, ext: &str) -> Option<String> {
        xml::tags(doc, 0)
            .filter(|t| !t.is_close() && t.local() == "Default")
            .find(|t| {
                t.attr("Extension")
                    .is_some_and(|e| e.eq_ignore_ascii_case(ext))
            })
            .map(|t| t.attr("ContentType").unwrap_or_default())
    }

    /// The parts with a content type of their own (`Override`): (part, without the `/` in front
    /// of it; content type).
    pub fn overrides(doc: &str) -> Vec<(String, String)> {
        xml::tags(doc, 0)
            .filter(|t| !t.is_close() && t.local() == "Override")
            .map(|t| {
                (
                    t.attr("PartName")
                        .unwrap_or_default()
                        .trim_start_matches('/')
                        .to_string(),
                    t.attr("ContentType").unwrap_or_default(),
                )
            })
            .collect()
    }

    /// Gives `part` a content type of its own, after the others. False when it has one already
    /// (which stays); `None` when the document cannot be read.
    pub fn add_override(
        doc: &str,
        part: &str,
        content_type: &str,
        edits: &mut Edits,
    ) -> Option<bool> {
        let root = xml::tree(doc, &[])?;
        if overrides(doc).iter().any(|(name, _)| same_part(name, part)) {
            return Some(false);
        }
        edits.insert(
            root.inner.end,
            format!(
                "<{}Override PartName=\"/{}\" ContentType=\"{}\"/>",
                xml::prefix(root.name),
                xml::escape_attr(part.trim_start_matches('/')),
                xml::escape_attr(content_type)
            ),
        );
        Some(true)
    }

    /// Gives the parts with the extension `ext` a content type, after the other extensions (they
    /// come before the parts). False when the extension has one already (which stays); `None`
    /// when the document cannot be read.
    pub fn add_default(
        doc: &str,
        ext: &str,
        content_type: &str,
        edits: &mut Edits,
    ) -> Option<bool> {
        let root = xml::tree(doc, &[])?;
        if default_of(doc, ext).is_some() {
            return Some(false);
        }
        let at = root
            .children
            .iter()
            .rfind(|c| c.local() == "Default")
            .map_or(root.inner.start, |c| c.end);
        edits.insert(
            at,
            format!(
                "<{}Default Extension=\"{}\" ContentType=\"{}\"/>",
                xml::prefix(root.name),
                xml::escape_attr(ext),
                xml::escape_attr(content_type)
            ),
        );
        Some(true)
    }

    /// Takes away the content types of the parts `gone` tells (by their names, without the `/`
    /// in front).
    pub fn remove_overrides(doc: &str, edits: &mut Edits, gone: impl Fn(&str) -> bool) {
        for tag in xml::tags(doc, 0).filter(|t| !t.is_close() && t.local() == "Override") {
            let name = tag.attr("PartName").unwrap_or_default();
            if gone(name.trim_start_matches('/')) {
                edits.replace(tag.span(), "");
            }
        }
    }

    /// Takes away the content type of `part`.
    pub fn remove_override(doc: &str, part: &str, edits: &mut Edits) {
        remove_overrides(doc, edits, |name| same_part(name, part));
    }

    #[cfg(test)]
    mod tests {
        use super::*;

        const DOC: &str = "<Types xmlns=\"u\"><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"main\"/></Types>";

        #[test]
        fn content_types_are_read_added_and_removed() {
            assert_eq!(default_of(DOC, "XML").as_deref(), Some("application/xml"));
            assert_eq!(default_of(DOC, "bin"), None);
            assert_eq!(
                overrides(DOC),
                [("xl/workbook.xml".to_string(), "main".to_string())]
            );
            let mut edits = Edits::default();
            assert_eq!(
                add_override(DOC, "xl/Workbook.xml", "x", &mut edits),
                Some(false)
            );
            assert_eq!(add_default(DOC, "xml", "x", &mut edits), Some(false));
            assert_eq!(
                add_override(DOC, "/xl/a&b.xml", "t", &mut edits),
                Some(true)
            );
            assert_eq!(add_default(DOC, "bin", "b", &mut edits), Some(true));
            remove_override(DOC, "XL/workbook.xml", &mut edits);
            assert_eq!(
                edits.apply(DOC),
                "<Types xmlns=\"u\"><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"bin\" ContentType=\"b\"/><Override PartName=\"/xl/a&amp;b.xml\" ContentType=\"t\"/></Types>"
            );
            assert_eq!(
                add_override("<Types>", "a", "t", &mut Edits::default()),
                None
            );
        }
    }
}
