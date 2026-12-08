//! The drawings of the sheets carried from a workbook into the same workbook written again by
//! another writer ([`crate::carry_parts`]): the Excel stand-in writes the cells, the formats and
//! the charts it made, but not the shapes, the buttons and the controls of the file. What a
//! sheet of the written workbook lacks of them (its `<drawing>`, its `<legacyDrawing>`, its
//! `<controls>`) is copied from the sheet of the same code name (else name) of the original,
//! with the parts they refer to (the drawing, its VML, the properties of the controls, their
//! pictures…), named again where the written workbook has a part of that name.

use std::collections::{BTreeMap, HashMap, HashSet};

use crate::error::OvbaError;
use crate::opc::{self, SheetInfo, SheetKind};
use crate::package::{content_types, relationships, rels, rels_part_for, resolve_target, Package};
use crate::xml::{self, Edits};

/// The elements of a worksheet carried, and the ones that come after each (the order of
/// `CT_Worksheet`): it is put in before the first of them the sheet has.
const CARRIED: &[(&str, &[&str])] = &[
    (
        "drawing",
        &[
            "legacyDrawing",
            "legacyDrawingHF",
            "drawingHF",
            "picture",
            "oleObjects",
            "controls",
            "AlternateContent",
            "webPublishItems",
            "tableParts",
            "extLst",
        ],
    ),
    (
        "legacyDrawing",
        &[
            "legacyDrawingHF",
            "drawingHF",
            "picture",
            "oleObjects",
            "controls",
            "AlternateContent",
            "webPublishItems",
            "tableParts",
            "extLst",
        ],
    ),
    ("controls", &["webPublishItems", "tableParts", "extLst"]),
];

/// What an element of the worksheet is of [`CARRIED`]: `<controls>` also inside the
/// `<mc:AlternateContent>` Excel writes around it.
fn kind_of(doc: &str, el: &xml::El) -> Option<&'static str> {
    let local = el.local();
    if let Some((k, _)) = CARRIED.iter().find(|(k, _)| *k == local) {
        return Some(k);
    }
    let holds_controls = || {
        el.children
            .iter()
            .any(|choice| choice.children.iter().any(|c| c.local() == "controls"))
    };
    (local == "AlternateContent" && holds_controls() && !doc[el.span()].contains("oleObjects"))
        .then_some("controls")
}

/// The parts copied, by their names in the original: their names in the written workbook.
struct Copier<'a> {
    before: &'a mut Package,
    types_before: String,
    types_after: String,
    types: Edits,
    defaults: HashSet<String>,
    taken: HashSet<String>,
    copied: HashMap<String, String>,
    add: Vec<(String, Vec<u8>)>,
}

impl Copier<'_> {
    /// A name of the written workbook for `part`: its own, else its number made larger.
    fn fresh(&self, part: &str) -> String {
        if !self.taken.contains(&part.to_ascii_lowercase()) {
            return part.to_string();
        }
        let (stem, ext) = match part.rfind('.') {
            Some(i) if i > part.rfind('/').map_or(0, |s| s + 1) => (&part[..i], &part[i..]),
            _ => (part, ""),
        };
        let stem = stem.trim_end_matches(|c: char| c.is_ascii_digit());
        (1..)
            .map(|n| format!("{stem}{n}{ext}"))
            .find(|p| !self.taken.contains(&p.to_ascii_lowercase()))
            .unwrap_or_default()
    }

    /// Copies `part` (with the parts it refers to); its name in the written workbook.
    fn copy(&mut self, part: &str) -> Result<Option<String>, OvbaError> {
        if let Some(name) = self.copied.get(part) {
            return Ok(Some(name.clone()));
        }
        let Some(found) = self.before.find(part).map(str::to_string) else {
            return Ok(None);
        };
        let Some(data) = self.before.read(&found)? else {
            return Ok(None);
        };
        let name = self.fresh(&found);
        self.taken.insert(name.to_ascii_lowercase());
        self.copied.insert(part.to_string(), name.clone());
        // Its content type, as the original gives it.
        let own = content_types::overrides(&self.types_before)
            .into_iter()
            .find(|(p, _)| p.eq_ignore_ascii_case(&found));
        if let Some((_, ct)) = own {
            content_types::add_override(&self.types_after, &name, &ct, &mut self.types);
        } else if let Some(ext) = found.rsplit_once('.').map(|(_, e)| e.to_ascii_lowercase()) {
            if content_types::default_of(&self.types_after, &ext).is_none()
                && self.defaults.insert(ext.clone())
            {
                if let Some(ct) = content_types::default_of(&self.types_before, &ext) {
                    content_types::add_default(&self.types_after, &ext, &ct, &mut self.types);
                }
            }
        }
        // Its relationships, to the parts copied with it.
        let rels_name = rels_part_for(&found);
        if let Some(doc) = self.before.read(&rels_name)? {
            let doc = String::from_utf8_lossy(&doc).into_owned();
            let mut edits = Edits::default();
            for tag in xml::tags(&doc, 0).filter(|t| !t.is_close() && t.local() == "Relationship") {
                let rel = tag
                    .attr("TargetMode")
                    .is_some_and(|m| m.eq_ignore_ascii_case("External"));
                let Some(target) = tag.attr("Target").filter(|_| !rel) else {
                    continue;
                };
                let Some(to) = self.copy(&resolve_target(&found, &target))? else {
                    continue;
                };
                xml::set_attr(&doc, tag.span(), "Target", &format!("/{to}"), &mut edits);
            }
            self.taken.insert(rels_part_for(&name).to_ascii_lowercase());
            self.add
                .push((rels_part_for(&name), edits.apply(&doc).into_bytes()));
        }
        self.add.push((name.clone(), data));
        Ok(Some(name))
    }
}

/// The namespace declarations of the start tag of an element (`prefix` → URI).
fn declarations(doc: &str, open: std::ops::Range<usize>) -> HashMap<String, String> {
    xml::attrs(doc, open)
        .into_iter()
        .filter_map(|(name, span)| {
            name.strip_prefix("xmlns:")
                .map(|p| (p.to_string(), xml::unescape(&doc[span])))
        })
        .collect()
}

/// The sheet of `layout` that is `sheet` of the original: the same code name, else name.
fn same_sheet<'a>(layout: &'a [SheetInfo], sheet: &SheetInfo) -> Option<&'a SheetInfo> {
    let worksheets = || {
        layout
            .iter()
            .filter(|s| s.kind == SheetKind::Worksheet && !s.part.is_empty())
    };
    sheet
        .explicit_code_name
        .as_ref()
        .and_then(|c| {
            worksheets().find(|s| {
                s.explicit_code_name
                    .as_ref()
                    .is_some_and(|o| o.eq_ignore_ascii_case(c))
            })
        })
        .or_else(|| worksheets().find(|s| s.name.eq_ignore_ascii_case(&sheet.name)))
}

/// `saved` with the drawings of the sheets of `original` it lost (see the module).
pub(crate) fn carry_drawings(original: &[u8], saved: Vec<u8>) -> Result<Vec<u8>, OvbaError> {
    let mut before = Package::open(original.to_vec())?;
    let lb = opc::analyze(&mut before)?;
    let mut after = Package::open(saved.clone())?;
    let la = opc::analyze(&mut after)?;
    if lb.binary || la.binary {
        return Ok(saved);
    }
    let read_text = |p: &mut Package, part: &str| -> Result<Option<String>, OvbaError> {
        Ok(p.read(part)?
            .map(|b| String::from_utf8_lossy(&b).into_owned()))
    };
    let types_before = read_text(&mut before, content_types::PART)?.unwrap_or_default();
    let types_after = read_text(&mut after, content_types::PART)?.unwrap_or_default();
    // The parts of the sheets: what is replaced, by their names in the written workbook.
    let mut replace: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut new_rels: Vec<(String, Vec<u8>)> = Vec::new();
    let taken = after
        .names()
        .iter()
        .map(|n| n.to_ascii_lowercase())
        .collect();
    let mut copier = Copier {
        before: &mut before,
        types_before,
        types_after,
        types: Edits::default(),
        defaults: HashSet::new(),
        taken,
        copied: HashMap::new(),
        add: Vec::new(),
    };
    for sb in lb
        .sheets
        .iter()
        .filter(|s| s.kind == SheetKind::Worksheet && !s.part.is_empty())
    {
        let Some(sa) = same_sheet(&la.sheets, sb) else {
            continue;
        };
        let Some(doc_b) = read_text(copier.before, &sb.part)? else {
            continue;
        };
        let Some(doc_a) = read_text(&mut after, &sa.part)? else {
            continue;
        };
        let (Some(root_b), Some(root_a)) = (
            xml::tree(&doc_b, &["sheetData"]),
            xml::tree(&doc_a, &["sheetData"]),
        ) else {
            continue;
        };
        let has: HashSet<&str> = root_a
            .children
            .iter()
            .filter_map(|c| kind_of(&doc_a, c))
            .collect();
        let carried: Vec<(&str, &xml::El)> = root_b
            .children
            .iter()
            .filter_map(|c| kind_of(&doc_b, c).map(|k| (k, c)))
            .filter(|(k, _)| !has.contains(k))
            .collect();
        if carried.is_empty() {
            continue;
        }
        let rels_b_doc = read_text(copier.before, &rels_part_for(&sb.part))?.unwrap_or_default();
        let rels_b = relationships(&rels_b_doc);
        let rels_a_name = rels_part_for(&sa.part);
        let rels_a_had = after.find(&rels_a_name).map(str::to_string);
        let mut rels_a_doc = match &rels_a_had {
            Some(n) => read_text(&mut after, n)?.unwrap_or_else(|| rels::EMPTY.to_string()),
            None => rels::EMPTY.to_string(),
        };
        let decl_b = declarations(&doc_b, root_b.open.clone());
        let decl_a = declarations(&doc_a, root_a.open.clone());
        let mut needed: BTreeMap<String, String> = BTreeMap::new();
        let mut sheet_edits = Edits::default();
        for (kind, el) in carried {
            let text = &doc_b[el.span()];
            let mut edits = Edits::default();
            for tag in xml::tags(text, 0).filter(|t| !t.is_close()) {
                let p = tag.prefix().trim_end_matches(':');
                if !p.is_empty() && !decl_a.contains_key(p) {
                    if let Some(uri) = decl_b.get(p) {
                        needed.insert(p.to_string(), uri.clone());
                    }
                }
                for a in tag.attributes() {
                    let ap = xml::prefix(a.name).trim_end_matches(':');
                    if !ap.is_empty() && ap != "xmlns" && !decl_a.contains_key(ap) {
                        if let Some(uri) = decl_b.get(ap) {
                            needed.insert(ap.to_string(), uri.clone());
                        }
                    }
                    // A relationship of the sheet: to the copied part, under an id of the written sheet.
                    if a.local() != "id"
                        || ap.is_empty()
                        || decl_b.get(ap).map(String::as_str) != Some(RELS_NS)
                    {
                        continue;
                    }
                    let Some(rel) = rels_b.iter().find(|r| r.id == a.value()) else {
                        continue;
                    };
                    let target = if rel.external {
                        rel.target.clone()
                    } else {
                        match copier.copy(&resolve_target(&sb.part, &rel.target))? {
                            Some(to) => format!("/{to}"),
                            None => continue,
                        }
                    };
                    let id = rels::unused_id(&rels_a_doc);
                    let mut re = Edits::default();
                    if rels::add(
                        &rels_a_doc,
                        &id,
                        &rel.rel_type,
                        &target,
                        rel.external,
                        &mut re,
                    )
                    .is_none()
                    {
                        continue;
                    }
                    rels_a_doc = re.apply(&rels_a_doc);
                    edits.replace(a.value_start..a.value_end, xml::escape_attr(&id));
                }
            }
            let text = edits.apply(text);
            let after_kinds = CARRIED
                .iter()
                .find(|(k, _)| *k == kind)
                .map(|(_, a)| *a)
                .unwrap_or(&[]);
            let at = root_a
                .children
                .iter()
                .find(|c| after_kinds.contains(&c.local()))
                .map_or(root_a.inner.end, |c| c.span().start);
            sheet_edits.insert(at, text);
        }
        for (p, uri) in &needed {
            let open = &doc_a[root_a.open.clone()];
            let end = root_a.open.start + open.len() - if open.ends_with("/>") { 2 } else { 1 };
            sheet_edits.insert(end, format!(" xmlns:{p}=\"{}\"", xml::escape_attr(uri)));
        }
        replace.insert(sa.part.clone(), sheet_edits.apply(&doc_a).into_bytes());
        match rels_a_had {
            Some(n) => {
                replace.insert(n, rels_a_doc.into_bytes());
            }
            None => new_rels.push((rels_a_name, rels_a_doc.into_bytes())),
        }
    }
    if replace.is_empty() {
        return Ok(saved);
    }
    let types = std::mem::take(&mut copier.types).apply(&copier.types_after);
    let mut add = std::mem::take(&mut copier.add);
    add.extend(new_rels);
    if let Some(name) = after.find(content_types::PART).map(str::to_string) {
        replace.insert(name, types.into_bytes());
    }
    after.rewrite(&replace, &HashSet::new(), &add)
}

/// The namespace of the relationships of a part (`r:id`).
const RELS_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

#[cfg(test)]
mod tests {
    use super::*;

    const DRAWING_CT: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
    const VML_CT: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";

    /// A workbook whose first sheet has a drawing and a VML drawing (a form button).
    fn with_drawings() -> Vec<u8> {
        let plain = crate::create_workbook(crate::BookKind::Xlsm, &["Sheet1", "Sheet2"]);
        let mut p = Package::open(plain).unwrap();
        let sheet = p.read_text("xl/worksheets/sheet1.xml").unwrap().unwrap().0;
        let sheet = sheet
            .replace("<worksheet ", &format!("<worksheet xmlns:r=\"{RELS_NS}\" "))
            .replace(
                "</worksheet>",
                "<drawing r:id=\"rId7\"/><legacyDrawing r:id=\"rId8\"/></worksheet>",
            );
        let types = p.read_text("[Content_Types].xml").unwrap().unwrap().0;
        let types = types.replace(
            "</Types>",
            &format!("<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"{DRAWING_CT}\"/><Default Extension=\"vml\" ContentType=\"{VML_CT}\"/></Types>"),
        );
        let rels = format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId7\" Type=\"{RELS_NS}/drawing\" Target=\"../drawings/drawing1.xml\"/><Relationship Id=\"rId8\" Type=\"{RELS_NS}/vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\"/></Relationships>"
        );
        let mut replace = BTreeMap::new();
        replace.insert("xl/worksheets/sheet1.xml".to_string(), sheet.into_bytes());
        replace.insert("[Content_Types].xml".to_string(), types.into_bytes());
        p.rewrite(
            &replace,
            &HashSet::new(),
            &[
                (
                    "xl/worksheets/_rels/sheet1.xml.rels".into(),
                    rels.into_bytes(),
                ),
                (
                    "xl/drawings/drawing1.xml".into(),
                    b"<xdr:wsDr xmlns:xdr=\"x\"/>".to_vec(),
                ),
                ("xl/drawings/vmlDrawing1.vml".into(), b"<xml/>".to_vec()),
            ],
        )
        .unwrap()
    }

    #[test]
    fn the_drawings_a_writer_lost_are_carried() {
        let original = with_drawings();
        let saved = crate::create_workbook(crate::BookKind::Xlsm, &["Sheet1", "Sheet2"]);
        let out = carry_drawings(&original, saved).unwrap();
        let mut p = Package::open(out.clone()).unwrap();
        let sheet = p.read_text("xl/worksheets/sheet1.xml").unwrap().unwrap().0;
        assert!(
            sheet.contains("<drawing r:id=\"rId1\"/><legacyDrawing r:id=\"rId2\"/>"),
            "{sheet}"
        );
        // (The prefix the elements use is declared.)
        assert!(sheet.contains(&format!("xmlns:r=\"{RELS_NS}\"")), "{sheet}");
        let rels = p
            .read_text("xl/worksheets/_rels/sheet1.xml.rels")
            .unwrap()
            .unwrap()
            .0;
        assert!(
            rels.contains("Target=\"/xl/drawings/drawing1.xml\""),
            "{rels}"
        );
        assert!(
            rels.contains("Target=\"/xl/drawings/vmlDrawing1.vml\""),
            "{rels}"
        );
        assert!(p.read("xl/drawings/drawing1.xml").unwrap().is_some());
        assert!(p.read("xl/drawings/vmlDrawing1.vml").unwrap().is_some());
        let types = p.read_text("[Content_Types].xml").unwrap().unwrap().0;
        assert!(types.contains("/xl/drawings/drawing1.xml"), "{types}");
        assert!(types.contains("Extension=\"vml\""), "{types}");
        // The other sheet has none; a workbook that has them already is left as it is.
        let other = p.read_text("xl/worksheets/sheet2.xml").unwrap().unwrap().0;
        assert!(!other.contains("drawing"), "{other}");
        assert_eq!(carry_drawings(&original, out.clone()).unwrap(), out);
        // (And the VBA project still reads.)
        crate::unpack_bytes(out).unwrap();
    }

    #[test]
    fn a_part_of_the_same_name_is_not_overwritten() {
        let original = with_drawings();
        // The written workbook has a drawing of that name on its second sheet.
        let mut saved = Package::open(crate::create_workbook(
            crate::BookKind::Xlsm,
            &["Sheet1", "Sheet2"],
        ))
        .unwrap();
        let saved = saved
            .rewrite(
                &BTreeMap::new(),
                &HashSet::new(),
                &[("xl/drawings/drawing1.xml".into(), b"<other/>".to_vec())],
            )
            .unwrap();
        let out = carry_drawings(&original, saved).unwrap();
        let mut p = Package::open(out).unwrap();
        assert_eq!(
            p.read("xl/drawings/drawing1.xml").unwrap().unwrap(),
            b"<other/>"
        );
        assert!(p.read("xl/drawings/drawing2.xml").unwrap().is_some());
        let rels = p
            .read_text("xl/worksheets/_rels/sheet1.xml.rels")
            .unwrap()
            .unwrap()
            .0;
        assert!(
            rels.contains("Target=\"/xl/drawings/drawing2.xml\""),
            "{rels}"
        );
    }
}
