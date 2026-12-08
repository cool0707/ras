//! The RAS sources embedded in a workbook for RAS on web (`ras pack --web`): a zip of the
//! project's files (without its tests), base64 in a custom XML part (`customXml/item<N>.xml`)
//! whose root element is in the namespace [`WEB_NAMESPACE`]. Excel keeps custom XML parts when
//! it saves the workbook and shows them nowhere; the VBA project is not touched.
//!
//! ```xml
//! <ras:web xmlns:ras="urn:ras:web" format="1" ras="0.3.0" sha256="…"><ras:data>UEsDB…</ras:data></ras:web>
//! ```
//!
//! The part is found by the namespace of its root, not by its name (Excel numbers the items
//! again when it saves).

use std::io::{Cursor, Read, Write};

use base64::Engine;
use sha2::{Digest, Sha256};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, DateTime, ZipArchive, ZipWriter};

use crate::error::OvbaError;
use crate::opc::{self, BookLayout, PackageEdits};
use crate::package::{content_types, rels, Package};
use crate::xml::{self, Edits};

/// The namespace of the root element of the part.
pub const WEB_NAMESPACE: &str = "urn:ras:web";
/// The version of the form of the embedding (the XML and the archive's `manifest.json`).
pub const WEB_FORMAT: u32 = 1;

const REL_CUSTOM_XML: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";
const REL_CUSTOM_XML_PROPS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps";
const CT_CUSTOM_XML_PROPS: &str =
    "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";
const NS_DATASTORE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";

/// The sources embedded in a workbook.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct WebEmbed {
    /// `format` of the part ([`WEB_FORMAT`] when RAS wrote it).
    pub format: u32,
    /// The version of `ras` that wrote it.
    pub ras: String,
    /// The zip of the files ([`read_web_archive`]).
    pub archive: Vec<u8>,
    /// The archive has the hash the part records (false: it was damaged, and is not used).
    pub intact: bool,
}

/// What a pack does to the embedded sources.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub enum WebChange {
    /// Leaves them as they are.
    #[default]
    Keep,
    /// Takes them away (a pack without `--web`: no sources older than the VBA stay behind).
    Remove,
    /// Makes `archive` the embedded sources, written by `ras` version `ras`.
    Set { archive: Vec<u8>, ras: String },
}

/// What [`plan_web`] did.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum WebOutcome {
    #[default]
    Unchanged,
    Written,
    Removed,
}

/// The hash of the archive as the part records it (lowercase hexadecimal SHA-256).
pub fn web_hash(archive: &[u8]) -> String {
    Sha256::digest(archive)
        .iter()
        .map(|b| format!("{b:02x}"))
        .collect()
}

/// A zip of `files` (path, bytes) as the embedding holds them: in the order given, deflated,
/// with a fixed time, so that the same files make the same bytes (and a pack of unchanged
/// sources leaves the workbook as it is).
pub fn web_archive(files: &[(String, Vec<u8>)]) -> Result<Vec<u8>, OvbaError> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let time = DateTime::from_date_and_time(2000, 1, 1, 0, 0, 0)
        .map_err(|_| OvbaError::Format("zip time".into()))?;
    let options = SimpleFileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .last_modified_time(time);
    for (name, data) in files {
        writer.start_file(name.as_str(), options)?;
        writer.write_all(data)?;
    }
    Ok(writer.finish()?.into_inner())
}

/// The files of an archive of [`web_archive`]: (path, bytes), in its order. Paths that leave
/// the project (absolute, `..`) are refused.
pub fn read_web_archive(archive: &[u8]) -> Result<Vec<(String, Vec<u8>)>, OvbaError> {
    let mut zip = ZipArchive::new(Cursor::new(archive))?;
    let mut files = Vec::with_capacity(zip.len());
    for i in 0..zip.len() {
        let mut file = zip.by_index(i)?;
        if file.is_dir() {
            continue;
        }
        let name = file.name().replace('\\', "/");
        let bad = name.starts_with('/')
            || name.contains(':')
            || name.split('/').any(|s| s == ".." || s.is_empty());
        if bad {
            return Err(OvbaError::Format(format!(
                "the embedded sources have a file outside the project: `{name}`"
            )));
        }
        let mut data = Vec::with_capacity(file.size().min(1 << 24) as usize);
        file.read_to_end(&mut data)?;
        files.push((name, data));
    }
    Ok(files)
}

/// The text of the part for `archive` (what Excel's `CustomXMLParts.Add` takes, too).
pub fn web_part_xml(archive: &[u8], ras: &str) -> String {
    part_text(archive, ras)
}

/// The embedding the text of a custom XML part holds, when it is one.
pub fn parse_web_xml(text: &str) -> Option<WebEmbed> {
    parse_part(text)
}

fn part_text(archive: &[u8], ras: &str) -> String {
    let data = base64::engine::general_purpose::STANDARD.encode(archive);
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<ras:web xmlns:ras=\"{WEB_NAMESPACE}\" format=\"{WEB_FORMAT}\" ras=\"{}\" sha256=\"{}\"><ras:data>{data}</ras:data></ras:web>",
        xml::escape_attr(ras),
        web_hash(archive)
    )
}

/// The embedding a part's text holds, when its root is in [`WEB_NAMESPACE`].
fn parse_part(text: &str) -> Option<WebEmbed> {
    let root = xml::tree(text, &[])?;
    let prefix = xml::prefix(root.name).trim_end_matches(':');
    let ns_attr = if prefix.is_empty() {
        "xmlns".to_string()
    } else {
        format!("xmlns:{prefix}")
    };
    if root.local() != "web" || root.attr(text, &ns_attr).as_deref() != Some(WEB_NAMESPACE) {
        return None;
    }
    let format = root
        .attr(text, "format")
        .and_then(|f| f.trim().parse().ok())
        .unwrap_or(0);
    let ras = root.attr(text, "ras").unwrap_or_default();
    let hash = root.attr(text, "sha256").unwrap_or_default();
    let data: String = root
        .child("data")
        .map(|d| d.text(text))
        .unwrap_or_default()
        .chars()
        .filter(|c| !c.is_whitespace())
        .collect();
    let archive = base64::engine::general_purpose::STANDARD
        .decode(data.as_bytes())
        .unwrap_or_default();
    let intact = !archive.is_empty() && web_hash(&archive).eq_ignore_ascii_case(hash.trim());
    Some(WebEmbed {
        format,
        ras,
        archive,
        intact,
    })
}

/// A custom XML part of the workbook that holds an embedding.
struct Found {
    /// The zip entry of the item.
    item: String,
    /// The text of the workbook's relationship part, and the id of the relationship.
    rel_id: String,
    embed: WebEmbed,
}

/// The parts of the workbook that hold an embedding (normally one).
fn find(
    package: &mut Package,
    layout: &BookLayout,
    workbook_rels: &str,
) -> Result<Vec<Found>, OvbaError> {
    let mut found = Vec::new();
    for r in opc::parse_relationships(workbook_rels) {
        if r.external || r.rel_type != REL_CUSTOM_XML {
            continue;
        }
        let target = opc::resolve_target(&layout.workbook_part, &r.target);
        let Some(name) = package.find(&target).map(str::to_string) else {
            continue;
        };
        let Some((text, _)) = package.read_text(&name)? else {
            continue;
        };
        if let Some(embed) = parse_part(&text) {
            found.push(Found {
                item: name,
                rel_id: r.id,
                embed,
            });
        }
    }
    Ok(found)
}

/// The text of a part as `edits` leave it.
fn current_text(
    package: &mut Package,
    edits: &PackageEdits,
    part: &str,
) -> Result<Option<String>, OvbaError> {
    if let Some(bytes) = edits.replace.get(part) {
        return Ok(Some(String::from_utf8_lossy(bytes).into_owned()));
    }
    if let Some((_, bytes)) = edits.add.iter().find(|(n, _)| n.eq_ignore_ascii_case(part)) {
        return Ok(Some(String::from_utf8_lossy(bytes).into_owned()));
    }
    Ok(package.read_text(part)?.map(|(t, _)| t))
}

/// Puts the text of a part into `edits` (replacing it, or adding it when the package lacks it).
fn put(package: &Package, edits: &mut PackageEdits, part: &str, text: String) {
    if let Some((_, bytes)) = edits
        .add
        .iter_mut()
        .find(|(n, _)| n.eq_ignore_ascii_case(part))
    {
        *bytes = text.into_bytes();
    } else if let Some(name) = package.find(part) {
        edits.replace.insert(name.to_string(), text.into_bytes());
    } else {
        edits.add.push((part.to_string(), text.into_bytes()));
    }
}

/// A GUID made from the hash (the item's id: the same sources give the same id).
fn guid(hash: &str) -> String {
    let h = format!("{hash:0<32}").to_ascii_uppercase();
    format!(
        "{{{}-{}-{}-{}-{}}}",
        &h[0..8],
        &h[8..12],
        &h[12..16],
        &h[16..20],
        &h[20..32]
    )
}

/// Adds to `edits` what `change` does to the embedded sources of the package.
pub(crate) fn plan_web(
    package: &mut Package,
    layout: &BookLayout,
    change: &WebChange,
    edits: &mut PackageEdits,
) -> Result<WebOutcome, OvbaError> {
    if *change == WebChange::Keep {
        return Ok(WebOutcome::Unchanged);
    }
    let rels_part = layout.workbook_rels_part.clone();
    let rels_text =
        current_text(package, edits, &rels_part)?.unwrap_or_else(|| rels::EMPTY.to_string());
    let found = find(package, layout, &rels_text)?;
    let types_part = package
        .find(content_types::PART)
        .map(str::to_string)
        .ok_or_else(|| OvbaError::Format("the package has no [Content_Types].xml".into()))?;
    let types_text = current_text(package, edits, &types_part)?.unwrap_or_default();

    // What stays: the first part, when the sources are set; nothing, when they are removed.
    let (keep, text) = match change {
        WebChange::Set { archive, ras } => {
            let text = part_text(archive, ras);
            let keep = found.first().map(|f| f.item.clone());
            if let Some(first) = found.first() {
                let same = first.embed.intact
                    && first.embed.archive == *archive
                    && first.embed.ras == *ras
                    && first.embed.format == WEB_FORMAT
                    && found.len() == 1;
                if same {
                    return Ok(WebOutcome::Unchanged);
                }
            }
            (keep, Some(text))
        }
        _ => {
            if found.is_empty() {
                return Ok(WebOutcome::Unchanged);
            }
            (None, None)
        }
    };

    let mut rel_edits = Edits::default();
    let mut type_edits = Edits::default();
    // The parts that go: the items other than the one kept, with their properties and relationships.
    for f in &found {
        if keep.as_deref() == Some(f.item.as_str()) {
            continue;
        }
        let item_rels = opc::rels_part_for(&f.item);
        if let Some(item_rels_name) = package.find(&item_rels).map(str::to_string) {
            if let Some((t, _)) = package.read_text(&item_rels_name)? {
                for r in opc::parse_relationships(&t) {
                    let target = opc::resolve_target(&f.item, &r.target);
                    if let Some(name) = package.find(&target) {
                        edits.remove.insert(name.to_string());
                        content_types::remove_override(&types_text, &target, &mut type_edits);
                    }
                }
            }
            edits.remove.insert(item_rels_name);
        }
        edits.remove.insert(f.item.clone());
        content_types::remove_override(&types_text, &f.item, &mut type_edits);
        let id = f.rel_id.clone();
        rels::remove(&rels_text, &mut rel_edits, |r| r.id == id);
    }

    let outcome = match (keep, text) {
        (Some(item), Some(text)) => {
            put(package, edits, &item, text);
            WebOutcome::Written
        }
        (None, Some(text)) => {
            // A new item: the first number no part of customXml/ has.
            let n = (1..)
                .find(|n| {
                    package.find(&format!("customXml/item{n}.xml")).is_none()
                        && package
                            .find(&format!("customXml/itemProps{n}.xml"))
                            .is_none()
                })
                .unwrap_or(1);
            let item = format!("customXml/item{n}.xml");
            let props = format!("customXml/itemProps{n}.xml");
            let hash = match change {
                WebChange::Set { archive, .. } => web_hash(archive),
                _ => String::new(),
            };
            put(package, edits, &item, text);
            put(
                package,
                edits,
                &props,
                format!(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"no\"?>\r\n<ds:datastoreItem ds:itemID=\"{}\" xmlns:ds=\"{NS_DATASTORE}\"><ds:schemaRefs><ds:schemaRef ds:uri=\"{WEB_NAMESPACE}\"/></ds:schemaRefs></ds:datastoreItem>",
                    guid(&hash)
                ),
            );
            put(
                package,
                edits,
                &format!("customXml/_rels/item{n}.xml.rels"),
                format!(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{REL_CUSTOM_XML_PROPS}\" Target=\"itemProps{n}.xml\"/></Relationships>"
                ),
            );
            // From the workbook part: `../customXml/item1.xml` (it is in `xl/`).
            let depth = opc::part_dir(&layout.workbook_part)
                .split('/')
                .filter(|s| !s.is_empty())
                .count();
            let target = format!("{}{item}", "../".repeat(depth));
            let id = rels::unused_id(&rels_text);
            rels::add(
                &rels_text,
                &id,
                REL_CUSTOM_XML,
                &target,
                false,
                &mut rel_edits,
            )
            .ok_or_else(|| {
                OvbaError::Format("the workbook's relationships cannot be read".into())
            })?;
            content_types::add_override(&types_text, &props, CT_CUSTOM_XML_PROPS, &mut type_edits)
                .ok_or_else(|| OvbaError::Format("[Content_Types].xml cannot be read".into()))?;
            if content_types::default_of(&types_text, "xml").is_none() {
                content_types::add_override(&types_text, &item, "application/xml", &mut type_edits);
            }
            WebOutcome::Written
        }
        _ => WebOutcome::Removed,
    };
    if !rel_edits.is_empty() {
        let text = rel_edits.apply(&rels_text);
        put(package, edits, &rels_part, text);
    }
    if !type_edits.is_empty() {
        let text = type_edits.apply(&types_text);
        put(package, edits, &types_part, text);
    }
    Ok(outcome)
}

/// The sources embedded in the workbook `bytes`: `None` when it has none. When it has more
/// than one (written by hand), the first.
pub fn read_web(bytes: &[u8]) -> Result<Option<WebEmbed>, OvbaError> {
    let mut package = Package::open(bytes.to_vec())?;
    let layout = opc::analyze(&mut package)?;
    let rels_text = package
        .read_text(&layout.workbook_rels_part)?
        .map(|(t, _)| t)
        .unwrap_or_default();
    Ok(find(&mut package, &layout, &rels_text)?
        .into_iter()
        .next()
        .map(|f| f.embed))
}

/// The workbook `bytes` with `change` made to its embedded sources, and what was done. The
/// other parts are copied as they are.
pub fn edit_web_bytes(
    bytes: &[u8],
    change: &WebChange,
) -> Result<(Vec<u8>, WebOutcome), OvbaError> {
    let mut package = Package::open(bytes.to_vec())?;
    let layout = opc::analyze(&mut package)?;
    let mut edits = PackageEdits {
        replace: Default::default(),
        remove: Default::default(),
        add: Vec::new(),
        vba_part: String::new(),
    };
    let outcome = plan_web(&mut package, &layout, change, &mut edits)?;
    if outcome == WebOutcome::Unchanged {
        return Ok((bytes.to_vec(), outcome));
    }
    Ok((
        package.rewrite(&edits.replace, &edits.remove, &edits.add)?,
        outcome,
    ))
}

/// `saved` (the workbook `original` written again by another writer: RAS on web saves the
/// workbook of the Excel stand-in) with what it must keep of `original`: the embedded sources
/// and the ribbon are put back when they were lost or changed, and so is the VBA project (the
/// stand-in writes a workbook without it), and the drawings of the sheets (their shapes,
/// buttons and controls) the writer did not write.
pub fn carry_parts(original: &[u8], saved: &[u8]) -> Result<Vec<u8>, OvbaError> {
    let mut out = saved.to_vec();
    if let Some(embed) = read_web(original)? {
        let kept = read_web(&out)?;
        if kept.as_ref() != Some(&embed) {
            let change = WebChange::Set {
                archive: embed.archive,
                ras: embed.ras,
            };
            out = edit_web_bytes(&out, &change)?.0;
        }
    }
    let mut before = Package::open(original.to_vec())?;
    let ribbon = opc::read_custom_ui(&mut before)?;
    let vba = match opc::analyze(&mut before)?.vba_part {
        Some(part) => before.read(&part)?,
        None => None,
    };
    let mut after = Package::open(out.clone())?;
    let layout = opc::analyze(&mut after)?;
    if let (Some(vba), None) = (vba, &layout.vba_part) {
        // The writer did not keep the VBA project (the stand-in writes a `.xlsx`): it is put
        // back as `ras pack` writes one, with the workbook's content type of the original. (Its
        // signature is not: the file is not the one that was signed.)
        if layout.binary {
            return Err(OvbaError::Verify(
                "the saved workbook lost its VBA project".into(),
            ));
        }
        let plan = opc::PackagePlan {
            main_content_type: Some(main_content_type(&mut before)?),
            remove_signatures: false,
            write_code_names: true,
        };
        let mut edits = opc::plan_package_edits(&mut after, &layout, &plan)?;
        edits.add.push((edits.vba_part.clone(), vba));
        out = after.rewrite(&edits.replace, &edits.remove, &edits.add)?;
        after = Package::open(out.clone())?;
        if opc::analyze(&mut after)?.vba_part.is_none() {
            return Err(OvbaError::Verify(
                "the saved workbook lost its VBA project".into(),
            ));
        }
    }
    if let Some(ribbon) = ribbon {
        if opc::read_custom_ui(&mut after)?.as_deref() != Some(ribbon.as_str()) {
            let mut edits = PackageEdits {
                replace: Default::default(),
                remove: Default::default(),
                add: Vec::new(),
                vba_part: String::new(),
            };
            if opc::plan_custom_ui(&mut after, &ribbon, &mut edits)? {
                out = after.rewrite(&edits.replace, &edits.remove, &edits.add)?;
            }
        }
    }
    crate::carry::carry_drawings(original, out)
}

/// The content type of the workbook part of a macro-enabled package (`.xlsm` unless it says
/// `.xltm` or `.xlam`).
fn main_content_type(package: &mut Package) -> Result<&'static str, OvbaError> {
    let types = package
        .read("[Content_Types].xml")?
        .map(|b| String::from_utf8_lossy(&b).into_owned())
        .unwrap_or_default();
    Ok(if types.contains(opc::CT_XLTM_MAIN) {
        opc::CT_XLTM_MAIN
    } else if types.contains(opc::CT_XLAM_MAIN) {
        opc::CT_XLAM_MAIN
    } else {
        opc::CT_XLSM_MAIN
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn book() -> Vec<u8> {
        crate::create_workbook(crate::BookKind::Xlsm, &["Sheet1"])
    }

    fn names(bytes: &[u8]) -> Vec<String> {
        Package::open(bytes.to_vec()).unwrap().names().to_vec()
    }

    #[test]
    fn the_sources_are_written_read_replaced_and_removed() {
        let files = vec![
            (
                "ras.toml".to_string(),
                b"[project]\nname = \"P\"\n".to_vec(),
            ),
            (
                "src/main.ras".to_string(),
                "// 日本語\n".as_bytes().to_vec(),
            ),
        ];
        let archive = web_archive(&files).unwrap();
        // The same files make the same bytes.
        assert_eq!(archive, web_archive(&files).unwrap());
        assert_eq!(read_web_archive(&archive).unwrap(), files);

        let plain = book();
        assert_eq!(read_web(&plain).unwrap(), None);
        let set = WebChange::Set {
            archive: archive.clone(),
            ras: "0.3.0".into(),
        };
        let (bytes, outcome) = edit_web_bytes(&plain, &set).unwrap();
        assert_eq!(outcome, WebOutcome::Written);
        let parts = names(&bytes);
        assert!(
            parts.contains(&"customXml/item1.xml".to_string()),
            "{parts:?}"
        );
        assert!(parts.contains(&"customXml/itemProps1.xml".to_string()));
        assert!(parts.contains(&"customXml/_rels/item1.xml.rels".to_string()));
        let embed = read_web(&bytes).unwrap().unwrap();
        assert!(embed.intact);
        assert_eq!(embed.ras, "0.3.0");
        assert_eq!(embed.format, WEB_FORMAT);
        assert_eq!(embed.archive, archive);
        let mut p = Package::open(bytes.clone()).unwrap();
        let rels = p
            .read_text("xl/_rels/workbook.xml.rels")
            .unwrap()
            .unwrap()
            .0;
        assert!(rels.contains("Target=\"../customXml/item1.xml\""), "{rels}");
        let types = p.read_text("[Content_Types].xml").unwrap().unwrap().0;
        assert!(types.contains("/customXml/itemProps1.xml"), "{types}");
        // The VBA project still reads.
        crate::unpack_bytes(bytes.clone()).unwrap();

        // The same sources again: nothing changes.
        let (same, outcome) = edit_web_bytes(&bytes, &set).unwrap();
        assert_eq!(outcome, WebOutcome::Unchanged);
        assert_eq!(same, bytes);

        // Other sources: the same part, new contents.
        let other = web_archive(&files[..1]).unwrap();
        let (changed, outcome) = edit_web_bytes(
            &bytes,
            &WebChange::Set {
                archive: other.clone(),
                ras: "0.4.0".into(),
            },
        )
        .unwrap();
        assert_eq!(outcome, WebOutcome::Written);
        assert_eq!(names(&changed), parts);
        assert_eq!(read_web(&changed).unwrap().unwrap().archive, other);

        // Removed: the parts, the relationship and the content type go.
        let (removed, outcome) = edit_web_bytes(&changed, &WebChange::Remove).unwrap();
        assert_eq!(outcome, WebOutcome::Removed);
        assert_eq!(read_web(&removed).unwrap(), None);
        assert!(!names(&removed).iter().any(|n| n.starts_with("customXml/")));
        let mut p = Package::open(removed.clone()).unwrap();
        let rels = p
            .read_text("xl/_rels/workbook.xml.rels")
            .unwrap()
            .unwrap()
            .0;
        assert!(!rels.contains("customXml"), "{rels}");
        let types = p.read_text("[Content_Types].xml").unwrap().unwrap().0;
        assert!(!types.contains("customXml"), "{types}");
        assert_eq!(
            edit_web_bytes(&removed, &WebChange::Remove).unwrap().1,
            WebOutcome::Unchanged
        );
    }

    #[test]
    fn a_damaged_embedding_is_not_intact() {
        let archive = web_archive(&[("a.ras".into(), b"x".to_vec())]).unwrap();
        let text = part_text(&archive, "0.3.0").replace("sha256=\"", "sha256=\"0");
        let embed = parse_part(&text).unwrap();
        assert!(!embed.intact);
        // Line breaks in the data (an editor's) are ignored.
        let wrapped = part_text(&archive, "0.3.0").replacen("<ras:data>", "<ras:data>\r\n ", 1);
        assert!(parse_part(&wrapped).unwrap().intact);
        // Another prefix for the same namespace.
        let other = part_text(&archive, "0.3.0")
            .replace("<ras:", "<r:")
            .replace("</ras:", "</r:")
            .replace("xmlns:ras", "xmlns:r");
        assert!(parse_part(&other).unwrap().intact);
        assert!(parse_part("<root xmlns=\"urn:other\"/>").is_none());
    }

    #[test]
    fn paths_outside_the_project_are_refused() {
        let archive = web_archive(&[("../evil.ras".into(), b"x".to_vec())]).unwrap();
        assert!(read_web_archive(&archive).is_err());
    }
}
