//! What Excel's 挿入 tab puts on a sheet, written where Excel keeps it: hyperlinks
//! (`<hyperlinks>` of the sheet, an external one with its relationship), notes (the sheet's
//! comments part and the boxes of its VML drawing) and tables (a table part, `<tableParts>`).
//! New parts get their relationships and content types; nothing else of the file changes.

use std::collections::{BTreeMap, HashSet};

use gridcraft_core::{CellRef, RangeRef};

use super::scan::{self, Edits, El};
use super::{Link, Op, Pack, Result, WORKBOOK, around, sheet_index, sheet_parts};
use crate::book::Book;
use crate::book::view::Sizes;
use ras_ovba::package::{self, content_types};

const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
pub(super) const CONTENT_TYPES: &str = content_types::PART;

/// The children of a worksheet, in the order the schema has them (`CT_Worksheet`).
pub(super) const ORDER: [&str; 38] = [
    "sheetPr",
    "dimension",
    "sheetViews",
    "sheetFormatPr",
    "cols",
    "sheetData",
    "sheetCalcPr",
    "sheetProtection",
    "protectedRanges",
    "scenarios",
    "autoFilter",
    "sortState",
    "dataConsolidate",
    "customSheetViews",
    "mergeCells",
    "phoneticPr",
    "conditionalFormatting",
    "dataValidations",
    "hyperlinks",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "cellWatches",
    "ignoredErrors",
    "smartTags",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "drawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
];

// ---------------------------------------------------------------------------- the parts

/// A workbook file opened to put something on one of its sheets.
pub(super) struct Sheet<'a> {
    pub(super) pack: Pack<'a>,
    /// The sheet's part, and its XML.
    pub(super) part: String,
    pub(super) doc: String,
    /// The parts written: new contents, and the new parts.
    out: BTreeMap<String, Vec<u8>>,
    /// The parts taken out of the file.
    removed: HashSet<String>,
}

impl<'a> Sheet<'a> {
    pub(super) fn open(bytes: &'a [u8], sheet: &str) -> Result<Sheet<'a>> {
        let mut pack = Pack::open(bytes)?;
        let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
            "xl/workbook.xml がありません",
            "xl/workbook.xml is missing"
        ))?;
        let parts = sheet_parts(&mut pack, &workbook)?;
        let part = parts
            .get(sheet)
            .or_else(|| {
                parts
                    .iter()
                    .find(|(n, _)| n.to_lowercase() == sheet.to_lowercase())
                    .map(|(_, p)| p)
            })
            .and_then(|p| pack.find(p))
            .ok_or_else(|| ras_i18n::trf!("シート `{sheet}` がありません", "No sheet `{sheet}`"))?;
        let doc = pack
            .text(&part)?
            .ok_or_else(|| ras_i18n::trf!("{part} を読めません", "Cannot read {part}"))?;
        Ok(Sheet {
            pack,
            part,
            doc,
            out: BTreeMap::new(),
            removed: HashSet::new(),
        })
    }

    /// A part as it is now: as written, else as the file has it.
    pub(super) fn text(&mut self, part: &str) -> Result<Option<String>> {
        if self.removed.iter().any(|r| r.eq_ignore_ascii_case(part)) {
            return Ok(None);
        }
        if let Some(data) = self.out.get(part) {
            return Ok(Some(String::from_utf8_lossy(data).into_owned()));
        }
        match self.pack.find(part) {
            Some(name) => self.pack.text(&name),
            None => Ok(None),
        }
    }

    /// A part's bytes as they are now.
    pub(super) fn bytes(&mut self, part: &str) -> Result<Option<Vec<u8>>> {
        if self.removed.iter().any(|r| r.eq_ignore_ascii_case(part)) {
            return Ok(None);
        }
        if let Some(data) = self.out.get(part) {
            return Ok(Some(data.clone()));
        }
        match self.pack.find(part) {
            Some(name) => self.pack.bytes(&name),
            None => Ok(None),
        }
    }

    pub(super) fn put(&mut self, part: &str, text: String) {
        self.put_bytes(part, text.into_bytes());
    }

    pub(super) fn put_bytes(&mut self, part: &str, data: Vec<u8>) {
        let name = self.pack.find(part).unwrap_or_else(|| part.to_string());
        self.out.insert(name, data);
    }

    /// A part taken out of the file.
    pub(super) fn remove(&mut self, part: &str) {
        if let Some(name) = self.pack.find(part) {
            self.removed.insert(name);
        }
        self.out.retain(|k, _| !k.eq_ignore_ascii_case(part));
    }

    /// Whether the file (or what is written) has a part.
    pub(super) fn has(&self, part: &str) -> bool {
        let removed = self.removed.iter().any(|r| r.eq_ignore_ascii_case(part));
        (self.pack.find(part).is_some() && !removed)
            || self.out.keys().any(|k| k.eq_ignore_ascii_case(part))
    }

    /// The first free name `<head><n><tail>` (n from 1).
    pub(super) fn free(&self, head: &str, tail: &str) -> String {
        (1..)
            .map(|n| format!("{head}{n}{tail}"))
            .find(|name| !self.has(name))
            .unwrap_or_default()
    }

    /// A relationship of the sheet added: its id.
    pub(super) fn add_rel(&mut self, kind: &str, target: &str, external: bool) -> Result<String> {
        let owner = self.part.clone();
        self.add_rel_of(&owner, kind, target, external)
    }

    /// A relationship of the part `owner` added: its id.
    pub(super) fn add_rel_of(
        &mut self,
        owner: &str,
        kind: &str,
        target: &str,
        external: bool,
    ) -> Result<String> {
        self.add_rel_typed_of(owner, &format!("{REL}{kind}"), target, external)
    }

    /// A relationship of a type outside the standard's (Microsoft's own) added to `owner`.
    pub(super) fn add_rel_typed(
        &mut self,
        owner: &str,
        kind: &str,
        target: &str,
    ) -> Result<String> {
        self.add_rel_typed_of(owner, kind, target, false)
    }

    fn add_rel_typed_of(
        &mut self,
        owner: &str,
        kind: &str,
        target: &str,
        external: bool,
    ) -> Result<String> {
        let part = package::rels_part_for(owner);
        let doc = self
            .text(&part)?
            .unwrap_or_else(|| package::rels::EMPTY.to_string());
        let id = package::rels::unused_id(&doc);
        let mut edits = Edits::default();
        package::rels::add(&doc, &id, kind, target, external, &mut edits)
            .ok_or_else(|| ras_i18n::trf!("{part} を読み取れません", "Cannot read {part}"))?;
        let text = edits.apply(&doc);
        self.put(&part, text);
        Ok(id)
    }

    /// The relationships of the sheet with these ids taken away.
    fn remove_rels(&mut self, ids: &HashSet<String>) -> Result<()> {
        let owner = self.part.clone();
        self.remove_rels_of(&owner, ids)
    }

    /// The relationships of the part `owner` with these ids taken away.
    pub(super) fn remove_rels_of(&mut self, owner: &str, ids: &HashSet<String>) -> Result<()> {
        if ids.is_empty() {
            return Ok(());
        }
        let part = package::rels_part_for(owner);
        let Some(doc) = self.text(&part)? else {
            return Ok(());
        };
        let mut edits = Edits::default();
        package::rels::remove(&doc, &mut edits, |r| ids.contains(&r.id));
        if !edits.is_empty() {
            let text = edits.apply(&doc);
            self.put(&part, text);
        }
        Ok(())
    }

    /// The relationships of the sheet: (id, type, target, external).
    pub(super) fn rels(&mut self) -> Result<Vec<(String, String, String, bool)>> {
        let owner = self.part.clone();
        self.rels_of(&owner)
    }

    /// The relationships of the part `owner`: (id, type, target, external).
    pub(super) fn rels_of(&mut self, owner: &str) -> Result<Vec<(String, String, String, bool)>> {
        let part = package::rels_part_for(owner);
        let Some(doc) = self.text(&part)? else {
            return Ok(Vec::new());
        };
        Ok(package::relationships(&doc)
            .into_iter()
            .filter(|r| !r.id.is_empty())
            .map(|r| {
                let target = if r.external {
                    r.target
                } else {
                    package::resolve_target(owner, &r.target)
                };
                (r.id, r.rel_type, target, r.external)
            })
            .collect())
    }

    /// The content type of a new part (`Override`), or of an extension (`Default`).
    pub(super) fn content_type(
        &mut self,
        part: Option<&str>,
        ext: Option<&str>,
        kind: &str,
    ) -> Result<()> {
        let doc = self.text(CONTENT_TYPES)?.ok_or(ras_i18n::tr!(
            "[Content_Types].xml がありません",
            "[Content_Types].xml is missing"
        ))?;
        let mut edits = Edits::default();
        let added = match (part, ext) {
            (Some(part), _) => content_types::add_override(&doc, part, kind, &mut edits),
            (None, Some(ext)) => content_types::add_default(&doc, ext, kind, &mut edits),
            (None, None) => Some(false),
        }
        .ok_or(ras_i18n::tr!(
            "[Content_Types].xml を読み取れません",
            "Cannot read [Content_Types].xml"
        ))?;
        if added {
            let text = edits.apply(&doc);
            self.put(CONTENT_TYPES, text);
        }
        Ok(())
    }

    /// The file with the sheet's new XML and the parts written.
    pub(super) fn finish(mut self, sheet_doc: Option<String>) -> Result<Vec<u8>> {
        if let Some(doc) = sheet_doc {
            let part = self.part.clone();
            self.out.insert(part, doc.into_bytes());
        }
        let out = std::mem::take(&mut self.out);
        let removed = std::mem::take(&mut self.removed);
        self.pack.rewrite(&out, &removed)
    }
}

/// A part's target from a sheet in `xl/worksheets/` (`../comments1.xml`).
pub(super) fn relative(from_part: &str, to: &str) -> String {
    let from: Vec<&str> = from_part.split('/').collect();
    let from = &from[..from.len() - 1];
    let to: Vec<&str> = to.split('/').collect();
    let common = from
        .iter()
        .zip(&to)
        .take_while(|(a, b)| a.eq_ignore_ascii_case(b))
        .count();
    let mut out: Vec<&str> = vec![".."; from.len() - common];
    out.extend(&to[common..]);
    out.join("/")
}

/// The sheet's tree (its cells not read).
pub(super) fn tree<'d>(doc: &'d str, part: &str) -> Result<El<'d>> {
    scan::tree(doc, &["sheetData", "extLst"])
        .ok_or_else(|| ras_i18n::trf!("{part} を読み取れません", "Cannot read {part}"))
}

/// `r:id="rId1"` for an element of the sheet `doc` (declaring the relationships' namespace
/// when its root does not).
pub(super) fn rid_attr(doc: &str, root: &El, id: &str) -> String {
    let prefix = scan::attrs(doc, root.open.clone())
        .into_iter()
        .find(|(name, span)| {
            name.starts_with("xmlns:") && scan::unescape(&doc[span.clone()]) == REL_NS
        })
        .map(|(name, _)| name["xmlns:".len()..].to_string());
    match prefix {
        Some(r) => format!("{r}:id=\"{id}\""),
        None => format!("xmlns:r=\"{REL_NS}\" r:id=\"{id}\""),
    }
}

/// Where a new child `name` of the worksheet goes: after the children the schema puts before
/// it.
pub(super) fn place(root: &El, name: &str) -> usize {
    let rank = |n: &str| ORDER.iter().position(|o| *o == n).unwrap_or(ORDER.len());
    // (What newer Excel wraps in `mc:AlternateContent`, `<controls>` and `<oleObjects>`: by
    // the child of its choice.)
    let rank_of = |c: &El| match c.local() {
        "AlternateContent" => c
            .children
            .iter()
            .find(|x| x.local() == "Choice")
            .and_then(|x| x.children.first())
            .map_or(ORDER.len(), |x| rank(x.local())),
        other => rank(other),
    };
    let mine = rank(name);
    root.children
        .iter()
        .take_while(|c| rank_of(c) < mine)
        .last()
        .map_or(root.inner.start, |c| c.end)
}

/// The value of an attribute named `local` with a namespace prefix (`r:id`).
pub(super) fn prefixed_attr(doc: &str, el: &El, local: &str) -> Option<String> {
    scan::attrs(doc, el.open.clone())
        .into_iter()
        .find(|(name, _)| {
            name.contains(':') && scan::local(name) == local && !name.starts_with("xmlns")
        })
        .map(|(_, span)| scan::unescape(&doc[span]))
}

// ---------------------------------------------------------------------------- hyperlinks

/// The file with the cells of `range` of the sheet `sheet` linked to `link` (their hyperlinks
/// replaced), or, `link` None, without hyperlinks.
pub(super) fn link(
    bytes: &[u8],
    sheet: &str,
    range: RangeRef,
    link: Option<&Link>,
) -> Result<Vec<u8>> {
    if range.count() > 1_000_000 {
        return Err(ras_i18n::tr!(
            "リンクを付ける範囲が大きすぎます",
            "The range to link is too large"
        )
        .into());
    }
    let mut s = Sheet::open(bytes, sheet)?;
    let sdoc = s.doc.clone();
    let root = tree(&sdoc, &s.part)?;
    let p = scan::prefix(root.name).to_string();
    let mut edits = Edits::default();
    // The hyperlinks there go (those of other cells stay, and their relationships with them).
    let (mut gone, mut kept) = (HashSet::new(), HashSet::new());
    let list = root.child("hyperlinks");
    let mut left = 0;
    for h in list
        .iter()
        .flat_map(|l| &l.children)
        .filter(|c| c.local() == "hyperlink")
    {
        let rid = prefixed_attr(&sdoc, h, "id");
        let here = h
            .attr(&s.doc, "ref")
            .and_then(|r| RangeRef::parse(&r.replace('$', "")))
            .is_some_and(|r| r.intersects(&range));
        if here {
            edits.replace(h.span(), "");
            gone.extend(rid);
        } else {
            left += 1;
            kept.extend(rid);
        }
    }
    let unused: HashSet<String> = gone.difference(&kept).cloned().collect();
    if link.is_none() && gone.is_empty() {
        return Ok(bytes.to_vec());
    }
    let new = match link {
        None => String::new(),
        Some(l) => {
            let mut el = format!("<{p}hyperlink ref=\"{}\"", range.a1());
            if l.location {
                el.push_str(&format!(" location=\"{}\"", scan::escape(&l.target)));
            }
            if !l.display.is_empty() {
                el.push_str(&format!(" display=\"{}\"", scan::escape(&l.display)));
            }
            if !l.tip.is_empty() {
                el.push_str(&format!(
                    " tooltip=\"{}\"",
                    scan::escape(&ras_ovba::xml::encode_xstring(&l.tip))
                ));
            }
            if !l.location {
                let id = s.add_rel("hyperlink", &l.target, true)?;
                el.push(' ');
                el.push_str(&rid_attr(&sdoc, &root, &id));
            }
            el.push_str("/>");
            el
        }
    };
    match list {
        Some(list) if new.is_empty() && left == 0 => edits.replace(list.span(), ""),
        Some(list) if list.open.end == list.end => {
            edits.replace(list.span(), format!("<{p}hyperlinks>{new}</{p}hyperlinks>"))
        }
        Some(list) => edits.insert(list.inner.end, new),
        None => edits.insert(
            place(&root, "hyperlinks"),
            format!("<{p}hyperlinks>{new}</{p}hyperlinks>"),
        ),
    }
    let doc = edits.apply(&sdoc);
    s.remove_rels(&unused)?;
    s.finish(Some(doc))
}

// ---------------------------------------------------------------------------- notes

/// The file with the note of the cell `at` of the sheet `sheet` saying `text` (in place of the
/// one it has; by `author` when it is new), or, `text` None, without a note.
pub(super) fn note(
    bytes: &[u8],
    sheet: &str,
    at: CellRef,
    text: Option<&str>,
    author: &str,
) -> Result<Vec<u8>> {
    note_of(bytes, sheet, at, text, author, false)
}

/// `threaded`: the note is the one kept beside a threaded comment of the cell (written by
/// `comments::comment`, with the author `tc={id}`); a note of its own is refused on such a cell.
pub(super) fn note_of(
    bytes: &[u8],
    sheet: &str,
    at: CellRef,
    text: Option<&str>,
    author: &str,
    threaded: bool,
) -> Result<Vec<u8>> {
    let mut s = Sheet::open(bytes, sheet)?;
    let rels = s.rels()?;
    let a1 = at.a1();
    // The note of a comment of the threads ("コメント") is a copy of the comment.
    if !threaded {
        for (_, _, part, _) in rels.iter().filter(|r| r.1.ends_with("/threadedComment")) {
            if let Some(doc) = s.text(part)? {
                if doc.contains(&format!("ref=\"{a1}\"")) {
                    return Err(ras_i18n::trf!(
                        "{a1} にはスレッド形式のコメントがあります（comment で編集します。メモは付けられません）",
                        "{a1} has a threaded comment (edited with comment; it cannot take a note)"
                    ));
                }
            }
        }
    }
    let sizes = super::drawing::sizes_of(bytes, sheet)?;
    let sdoc = s.doc.clone();
    let root = tree(&sdoc, &s.part)?;
    let p = scan::prefix(root.name).to_string();
    let mut sheet_edits = Edits::default();

    // The comments part: the text of the note.
    let comments = rels
        .iter()
        .find(|r| r.1 == format!("{REL}comments"))
        .map(|r| r.2.clone());
    let had = match &comments {
        Some(part) => {
            let doc = s
                .text(part)?
                .ok_or_else(|| ras_i18n::trf!("{part} がありません", "{part} is missing"))?;
            let (doc, had) = comment_edit(&doc, &a1, text, author)
                .ok_or_else(|| ras_i18n::trf!("{part} を読み取れません", "Cannot read {part}"))?;
            s.put(part, doc);
            had
        }
        None => {
            let Some(text) = text else {
                return Ok(bytes.to_vec());
            };
            let part = s.free("xl/comments", ".xml");
            let doc = format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors><author>{}</author></authors><commentList>{}</commentList></comments>",
                scan::escape(author),
                comment_xml("", &a1, 0, text)
            );
            s.put(&part, doc);
            s.add_rel("comments", &relative(&s.part.clone(), &part), false)?;
            s.content_type(
                Some(&part),
                None,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
            )?;
            false
        }
    };
    if text.is_none() && !had {
        return Ok(bytes.to_vec());
    }

    // The VML drawing: the note's box (hidden until the cell is pointed at).
    let legacy = root.child("legacyDrawing");
    let vml = legacy
        .and_then(|l| prefixed_attr(&sdoc, l, "id"))
        .and_then(|id| rels.iter().find(|r| r.0 == id))
        .map(|r| r.2.clone());
    match vml {
        Some(part) => {
            let doc = s
                .text(&part)?
                .ok_or_else(|| ras_i18n::trf!("{part} がありません", "{part} is missing"))?;
            if let Some(doc) = vml_edit(&doc, &part, at, text.is_some(), &sizes)? {
                s.put(&part, doc);
            }
        }
        None if text.is_some() => {
            // A drawing of its own, its shapes numbered in a block of 1024 no other has.
            let vmls: Vec<String> = s
                .pack
                .names()
                .iter()
                .filter(|n| n.to_ascii_lowercase().ends_with(".vml"))
                .cloned()
                .collect();
            let mut block = 0;
            for n in vmls {
                if let Some(doc) = s.pack.text(&n)? {
                    block = idmap(&doc).into_iter().fold(block, u32::max);
                }
            }
            let block = block + 1;
            let part = s.free("xl/drawings/vmlDrawing", ".vml");
            let doc = format!(
                "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"\n xmlns:o=\"urn:schemas-microsoft-com:office:office\"\n xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n <o:shapelayout v:ext=\"edit\">\n  <o:idmap v:ext=\"edit\" data=\"{block}\"/>\n </o:shapelayout>{}{}</xml>",
                NOTE_SHAPETYPE,
                note_shape(block * 1024 + 1, at, &sizes)
            );
            s.put(&part, doc);
            let id = s.add_rel("vmlDrawing", &relative(&s.part.clone(), &part), false)?;
            s.content_type(
                None,
                Some("vml"),
                "application/vnd.openxmlformats-officedocument.vmlDrawing",
            )?;
            sheet_edits.insert(
                place(&root, "legacyDrawing"),
                format!("<{p}legacyDrawing {}/>", rid_attr(&sdoc, &root, &id)),
            );
        }
        None => {}
    }
    let doc = if sheet_edits.is_empty() {
        None
    } else {
        Some(sheet_edits.apply(&sdoc))
    };
    s.finish(doc)
}

/// A note, as Excel writes it.
fn comment_xml(p: &str, a1: &str, author: usize, text: &str) -> String {
    format!(
        "<{p}comment ref=\"{a1}\" authorId=\"{author}\">{}</{p}comment>",
        comment_text(p, text)
    )
}

fn comment_text(p: &str, text: &str) -> String {
    format!(
        "<{p}text><{p}r><{p}rPr><{p}sz val=\"9\"/><{p}color indexed=\"81\"/>{font}</{p}rPr><{p}t xml:space=\"preserve\">{}</{p}t></{p}r></{p}text>",
        scan::escape(&text.replace("\r\n", "\n")),
        // The note font of Japanese Excel (MS P ゴシック 9pt), else of English Excel (Tahoma 9pt).
        font = if crate::patch::editing_japanese_book() {
            format!(
                "<{p}rFont val=\"MS P ゴシック\"/><{p}family val=\"3\"/><{p}charset val=\"128\"/>"
            )
        } else {
            format!("<{p}rFont val=\"Tahoma\"/><{p}family val=\"2\"/>")
        }
    )
}

/// The comments part with the note of `a1` written (or taken away): the part, and whether the
/// cell had a note. None when the part cannot be read.
fn comment_edit(doc: &str, a1: &str, text: Option<&str>, author: &str) -> Option<(String, bool)> {
    let root = scan::tree(doc, &["text"])?;
    let p = scan::prefix(root.name);
    let mut edits = Edits::default();
    let list = root.child("commentList");
    let found = list.and_then(|l| {
        l.children.iter().find(|c| {
            c.local() == "comment"
                && c.attr(doc, "ref")
                    .is_some_and(|r| r.replace('$', "").eq_ignore_ascii_case(a1))
        })
    });
    match (found, text) {
        (Some(c), None) => edits.replace(c.span(), ""),
        (Some(c), Some(text)) => match c.child("text") {
            Some(t) => edits.replace(t.span(), comment_text(p, text)),
            None => edits.insert(c.inner.end, comment_text(p, text)),
        },
        (None, None) => return Some((doc.to_string(), false)),
        (None, Some(text)) => {
            // The author's number (added to the authors when new).
            let authors = root.child("authors");
            let names: Vec<String> = authors
                .iter()
                .flat_map(|a| &a.children)
                .filter(|a| a.local() == "author")
                .map(|a| a.text(doc))
                .collect();
            let index = match names.iter().position(|n| n == author) {
                Some(i) => i,
                None => {
                    let el = format!("<{p}author>{}</{p}author>", scan::escape(author));
                    match authors {
                        Some(a) if a.open.end == a.end => {
                            edits.replace(a.span(), format!("<{p}authors>{el}</{p}authors>"))
                        }
                        Some(a) => edits.insert(a.inner.end, el),
                        None => {
                            edits.insert(root.inner.start, format!("<{p}authors>{el}</{p}authors>"))
                        }
                    }
                    names.len()
                }
            };
            let el = comment_xml(p, a1, index, text);
            match list {
                Some(l) if l.open.end == l.end => {
                    edits.replace(l.span(), format!("<{p}commentList>{el}</{p}commentList>"))
                }
                Some(l) => edits.insert(l.inner.end, el),
                None => {
                    let at = authors.map_or(root.inner.start, |a| a.end);
                    edits.insert(at, format!("<{p}commentList>{el}</{p}commentList>"));
                }
            }
        }
    }
    Some((edits.apply(doc), found.is_some()))
}

/// The blocks of shape ids a VML drawing has (`<o:idmap data="1,2">`).
pub(super) fn idmap(doc: &str) -> Vec<u32> {
    scan::tags(doc, 0)
        .filter(|t| !t.is_close() && t.local() == "idmap")
        .filter_map(|t| scan::attr(doc, t.start..t.end, "data"))
        .flat_map(|d| {
            d.split(|c: char| c == ',' || c.is_whitespace())
                .filter_map(|n| n.trim().parse().ok())
                .collect::<Vec<u32>>()
        })
        .collect()
}

const NOTE_SHAPETYPE: &str = "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\"\n  path=\"m,l,21600r21600,l21600,xe\">\n  <v:stroke joinstyle=\"miter\"/>\n  <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>\n </v:shapetype>";

/// The box of a note, as Excel's 新しいメモ draws one: 128 × 79 pixels, hidden, 15 pixels into
/// the next column and into the row above (2 into the first row), its anchor the cells under
/// it as the sheet's widths and heights have them.
fn note_shape(id: u32, at: CellRef, sizes: &Sizes) -> String {
    let (r, c) = (at.row, at.col);
    let left = sizes.x(c + 1) + 15.0;
    let top = if r == 0 { 2.0 } else { sizes.y(r - 1) + 15.0 };
    let (c1, dx1, r1, dy1) = sizes.marker(left, top);
    let (c2, dx2, r2, dy2) = sizes.marker(left + 128.0, top + 79.0);
    let (dx1, dy1, dx2, dy2) = (dx1.round(), dy1.round(), dx2.round(), dy2.round());
    format!(
        "<v:shape id=\"_x0000_s{id}\" type=\"#_x0000_t202\" style='position:absolute;\n  margin-left:{left}pt;margin-top:{mtop}pt;width:96pt;height:59.25pt;z-index:1;\n  visibility:hidden' fillcolor=\"infoBackground [80]\" strokecolor=\"none [81]\" o:insetmode=\"auto\">\n  <v:fill color2=\"infoBackground [80]\"/>\n  <v:shadow color=\"none [81]\" obscured=\"t\"/>\n  <v:path o:connecttype=\"none\"/>\n  <v:textbox style='mso-direction-alt:auto'>\n   <div style='text-align:left'></div>\n  </v:textbox>\n  <x:ClientData ObjectType=\"Note\">\n   <x:MoveWithCells/>\n   <x:SizeWithCells/>\n   <x:Anchor>\n    {c1}, {dx1}, {r1}, {dy1}, {c2}, {dx2}, {r2}, {dy2}</x:Anchor>\n   <x:AutoFill>False</x:AutoFill>\n   <x:Row>{r}</x:Row>\n   <x:Column>{c}</x:Column>\n  </x:ClientData>\n </v:shape>",
        left = left * 0.75,
        mtop = top * 0.75,
    )
}

/// The VML drawing `part` with a box for the note of `at` (`on`), or without the box it has.
/// None: nothing to change. An error when it cannot be read (the note would be left without a
/// box, and Excel does not open such a workbook).
fn vml_edit(doc: &str, part: &str, at: CellRef, on: bool, sizes: &Sizes) -> Result<Option<String>> {
    let root = scan::tree(doc, &[]).ok_or_else(|| {
        ras_i18n::trf!(
            "{part} を XML として読めません",
            "{part} cannot be read as XML"
        )
    })?;
    let is_note = |el: &El| {
        el.local() == "shape"
            && el.children.iter().any(|d| {
                d.local() == "ClientData"
                    && d.attr(doc, "ObjectType").as_deref() == Some("Note")
                    && d.child("Row").map(|r| r.text(doc).trim().to_string())
                        == Some(at.row.to_string())
                    && d.child("Column").map(|r| r.text(doc).trim().to_string())
                        == Some(at.col.to_string())
            })
    };
    let found = root.children.iter().find(|c| is_note(c));
    let mut edits = Edits::default();
    match (found, on) {
        (Some(_), true) | (None, false) => return Ok(None),
        (Some(shape), false) => edits.replace(shape.span(), ""),
        (None, true) => {
            let blocks = idmap(doc);
            let used: Vec<u32> = scan::tags(doc, 0)
                .filter(|t| !t.is_close() && t.local() == "shape")
                .filter_map(|t| scan::attr(doc, t.start..t.end, "id"))
                .filter_map(|id| id.strip_prefix("_x0000_s")?.parse().ok())
                .collect();
            let base = blocks.first().copied().unwrap_or(1) * 1024;
            let id = used
                .iter()
                .copied()
                .max()
                .map_or(base + 1, |m| m.max(base) + 1);
            let mut add = String::new();
            let typed = root.children.iter().any(|c| {
                c.local() == "shapetype" && c.attr(doc, "id").as_deref() == Some("_x0000_t202")
            });
            if !typed {
                add.push_str(NOTE_SHAPETYPE);
            }
            add.push_str(&note_shape(id, at, sizes));
            edits.insert(root.inner.end, add);
        }
    }
    Ok(Some(edits.apply(doc)))
}

// ---------------------------------------------------------------------------- tables

/// The headings of a table: what its first row shows, each a text of its own, as Excel names
/// the columns. An empty one is 列<n> and one shown before gets <n> after it, from one number
/// for both (from 1; 2 at least after a heading), the next after each name made, passing over
/// names the row has (later ones too) or has been given: `[q, , q, ]` is `[q, 列1, q2, 列3]`.
fn headings(shown: &[String]) -> Vec<String> {
    let given: Vec<String> = shown
        .iter()
        .map(|t| t.replace(['\r', '\n'], " ").chars().take(255).collect())
        .collect();
    let same = |a: &str, b: &str| a.to_lowercase() == b.to_lowercase();
    let mut out: Vec<String> = Vec::new();
    let mut next = 1;
    for text in &given {
        let empty = text.trim().is_empty();
        if !empty && !out.iter().any(|o| same(o, text)) {
            out.push(text.clone());
            continue;
        }
        let base = if empty { "列" } else { text.as_str() };
        let mut n = if empty { next } else { next.max(2) };
        let taken = |name: &str, out: &[String]| given.iter().chain(out).any(|o| same(o, name));
        while taken(&format!("{base}{n}"), &out) {
            n += 1;
        }
        out.push(format!("{base}{n}"));
        next = n + 1;
    }
    out
}

/// The edits of the cells a table made of `range` needs first — the sheet's filter taken
/// away where it is in the way, a row of headings inserted (`header` false), the headings made
/// texts of their own — and the table's range after them.
pub(super) fn table_cells(
    bytes: &[u8],
    sheet: &str,
    range: RangeRef,
    header: bool,
) -> Result<(Vec<Op>, RangeRef)> {
    let mut book = Book::open_bytes(bytes)?;
    table_cells_on(&mut book, sheet, range, header)
}

/// [`table_cells`], with `book` the workbook of the file.
pub(super) fn table_cells_on(
    book: &mut Book,
    sheet: &str,
    range: RangeRef,
    header: bool,
) -> Result<(Vec<Op>, RangeRef)> {
    let si = sheet_index(book, sheet)?;
    let info = book.sheet_summary(si)?;
    let mut range = around(book, si, range);
    if range.is_full_rows() || range.is_full_cols() {
        // Whole rows or columns: as much of them as is used.
        range = info
            .used_range
            .and_then(|u| u.intersection(&range))
            .ok_or(ras_i18n::tr!(
                "テーブルにするデータがありません",
                "There is no data to make a table of"
            ))?;
    }
    if range.width() > 16_384 || range.count() > 10_000_000 {
        return Err(ras_i18n::tr!(
            "テーブルにする範囲が大きすぎます",
            "The range to make a table of is too large"
        )
        .into());
    }
    for t in &info.tables {
        if RangeRef::parse(&t.range).is_some_and(|r| r.intersects(&range)) {
            return Err(ras_i18n::trf!(
                "テーブルは重ねられません（{} の範囲 {} と重なります）",
                "Tables cannot overlap (it overlaps the range {1} of {0})",
                t.name,
                t.range
            ));
        }
    }
    for m in &info.merged {
        if RangeRef::parse(&m.replace('$', "")).is_some_and(|r| r.intersects(&range)) {
            return Err(ras_i18n::trf!(
                "結合したセル（{m}）を含む範囲はテーブルにできません。結合を解除してください",
                "A range with merged cells ({m}) cannot be made a table. Unmerge them"
            ));
        }
    }
    let name = book.sheet_name(si).unwrap_or(sheet).to_string();
    let mut ops = Vec::new();
    if info
        .filter
        .as_deref()
        .and_then(|f| RangeRef::parse(&f.replace('$', "")))
        .is_some_and(|f| f.intersects(&range))
    {
        // The table's own filter takes the place of the sheet's.
        ops.push(Op::Filter {
            sheet: name.clone(),
            range: None,
        });
    }
    let (c1, c2) = (range.start.col, range.end.col);
    let row = |r: u32| RangeRef::new(CellRef::new(r, c1), CellRef::new(r, c2));
    let shown: Vec<(CellRef, String, bool)> = if header {
        // Every column has a heading, empty cells (which `cells` leaves out) too.
        let mut cells = book.cells(si, row(range.start.row))?.into_iter().peekable();
        row(range.start.row)
            .iter()
            .map(|at| match cells.next_if(|c| c.at == at) {
                Some(c) => {
                    let plain = c.formula.is_none() && matches!(c.value, crate::book::Val::Text(_));
                    (c.at, c.text, plain)
                }
                None => (at, String::new(), false),
            })
            .collect()
    } else {
        if range.end.row + 1 >= super::MAX_ROWS {
            return Err(ras_i18n::tr!(
                "見出しの行を挿入できません（シートの最後の行にデータがあります）",
                "Cannot insert the header row (the last row of the sheet has data)"
            )
            .into());
        }
        ops.push(Op::Insert {
            sheet: name.clone(),
            range: row(range.start.row),
            right: false,
        });
        range = RangeRef::new(range.start, CellRef::new(range.end.row + 1, range.end.col));
        row(range.start.row)
            .iter()
            .map(|at| (at, String::new(), false))
            .collect()
    };
    let names = headings(&shown.iter().map(|s| s.1.clone()).collect::<Vec<_>>());
    for ((at, text, plain), heading) in shown.iter().zip(&names) {
        if !(*plain && text == heading) {
            ops.push(Op::Set {
                sheet: name.clone(),
                range: RangeRef::cell(*at),
                text: format!("'{heading}"),
            });
        }
    }
    if range.height() == 1 {
        // Only headings: a row for the data under them.
        if range.end.row + 1 >= super::MAX_ROWS {
            return Err(ras_i18n::tr!(
                "テーブルにはデータの行が必要です",
                "A table needs a data row"
            )
            .into());
        }
        range = RangeRef::new(range.start, CellRef::new(range.end.row + 1, range.end.col));
    }
    Ok((ops, range))
}

/// Whether `name` can name a table: a letter, `_` or `\` first, then letters, digits, `_` and
/// `.`; not a cell's address (A1, R1C1) nor R or C.
pub(super) fn table_name_ok(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return false;
    }
    if !name
        .chars()
        .all(|c| c.is_alphanumeric() || c == '_' || c == '.' || c == '\\')
    {
        return false;
    }
    if name.chars().count() > 255 || matches!(name.to_ascii_uppercase().as_str(), "R" | "C") {
        return false;
    }
    let upper = name.to_ascii_uppercase();
    let r1c1 = upper
        .strip_prefix('R')
        .map(|rest| {
            let digits = rest.trim_start_matches(|c: char| c.is_ascii_digit());
            digits
                .strip_prefix('C')
                .is_some_and(|d| d.chars().all(|c| c.is_ascii_digit()))
        })
        .unwrap_or(false);
    !(r1c1 || CellRef::parse(name).is_some())
}

/// The file with a table made of `range` of the sheet `sheet`, its headings the texts of its
/// first row (`table_cells` made them so), named `name` (or テーブル1, ...).
pub(super) fn table(
    bytes: &[u8],
    sheet: &str,
    range: RangeRef,
    name: Option<&str>,
) -> Result<Vec<u8>> {
    let mut book = Book::open_bytes(bytes)?;
    table_on(bytes, sheet, range, name, &mut book)
}

/// [`table`], with `book` the workbook of the file `bytes`.
pub(super) fn table_on(
    bytes: &[u8],
    sheet: &str,
    range: RangeRef,
    name: Option<&str>,
    book: &mut Book,
) -> Result<Vec<u8>> {
    let si = sheet_index(book, sheet)?;
    let head = RangeRef::new(range.start, CellRef::new(range.start.row, range.end.col));
    let shown: Vec<String> = book.cells(si, head)?.into_iter().map(|c| c.text).collect();
    let columns = headings(&shown);

    let mut s = Sheet::open(bytes, sheet)?;
    // The tables of the workbook (ids and names are the workbook's), and its names.
    let mut taken: HashSet<String> = HashSet::new();
    let mut top = 0u32;
    let table_parts: Vec<String> = s
        .pack
        .names()
        .iter()
        .filter(|n| {
            n.to_ascii_lowercase().starts_with("xl/tables/")
                && n.to_ascii_lowercase().ends_with(".xml")
        })
        .cloned()
        .collect();
    for part in table_parts {
        let Some(doc) = s.pack.text(&part)? else {
            continue;
        };
        if let Some(t) = scan::tags(&doc, 0).find(|t| !t.is_close() && t.local() == "table") {
            let span = t.start..t.end;
            if let Some(id) =
                scan::attr(&doc, span.clone(), "id").and_then(|i| i.parse::<u32>().ok())
            {
                top = top.max(id);
            }
            for key in ["name", "displayName"] {
                if let Some(n) = scan::attr(&doc, span.clone(), key) {
                    taken.insert(n.to_lowercase());
                }
            }
        }
    }
    let workbook = s.pack.text(WORKBOOK)?.unwrap_or_default();
    for t in scan::tags(&workbook, 0).filter(|t| !t.is_close() && t.local() == "definedName") {
        if let Some(n) = scan::attr(&workbook, t.start..t.end, "name") {
            taken.insert(n.to_lowercase());
        }
    }
    let name = table_name(name, &taken)?;
    let id = top + 1;
    let a1 = range.a1();
    let cols: String = columns
        .iter()
        .enumerate()
        .map(|(i, c)| {
            format!(
                "<tableColumn id=\"{}\" name=\"{}\"/>",
                i + 1,
                scan::escape(c)
            )
        })
        .collect();
    let part = s.free("xl/tables/table", ".xml");
    let n = scan::escape(&name);
    s.put(
        &part,
        format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"{id}\" name=\"{n}\" displayName=\"{n}\" ref=\"{a1}\" totalsRowShown=\"0\"><autoFilter ref=\"{a1}\"/><tableColumns count=\"{}\">{cols}</tableColumns><tableStyleInfo name=\"TableStyleMedium2\" showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"1\" showColumnStripes=\"0\"/></table>",
            columns.len()
        ),
    );
    let rid = s.add_rel("table", &relative(&s.part.clone(), &part), false)?;
    s.content_type(
        Some(&part),
        None,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
    )?;
    let sdoc = s.doc.clone();
    let root = tree(&sdoc, &s.part)?;
    let p = scan::prefix(root.name).to_string();
    let el = format!("<{p}tablePart {}/>", rid_attr(&sdoc, &root, &rid));
    let mut edits = Edits::default();
    match root.child("tableParts") {
        Some(list) => {
            let count = list
                .children
                .iter()
                .filter(|c| c.local() == "tablePart")
                .count()
                + 1;
            if list.open.end == list.end {
                edits.replace(
                    list.span(),
                    format!("<{p}tableParts count=\"{count}\">{el}</{p}tableParts>"),
                );
            } else {
                scan::set_attr(
                    &sdoc,
                    list.open.clone(),
                    "count",
                    &count.to_string(),
                    &mut edits,
                );
                edits.insert(list.inner.end, el);
            }
        }
        None => edits.insert(
            place(&root, "tableParts"),
            format!("<{p}tableParts count=\"1\">{el}</{p}tableParts>"),
        ),
    }
    let doc = edits.apply(&sdoc);
    s.finish(Some(doc))
}

/// [`table`] made on the workbook's model: the same name (given, or テーブル<n>), columns
/// (named by the headings) and style.
pub(super) fn table_on_model(
    book: &mut Book,
    sheet: &str,
    range: RangeRef,
    name: Option<&str>,
) -> Result<()> {
    use umya_spreadsheet::{ShowColumn, ShowStripes, Table, TableColumn, TableStyleInfo};
    let si = sheet_index(book, sheet)?;
    let head = RangeRef::new(range.start, CellRef::new(range.start.row, range.end.col));
    let shown: Vec<String> = book.cells(si, head)?.into_iter().map(|c| c.text).collect();
    let columns = headings(&shown);
    let mut taken = book.all_table_names();
    taken.extend(book.all_defined_names());
    let name = table_name(name, &taken)?;
    let at = |c: CellRef| (c.col + 1, c.row + 1);
    let mut table = Table::new(&name, (at(range.start), at(range.end)));
    for c in &columns {
        table.add_column(TableColumn::new(c));
    }
    table.set_totals_row_shown(false);
    table.set_style_info(Some(TableStyleInfo::new(
        "TableStyleMedium2",
        ShowColumn::Hide,
        ShowColumn::Hide,
        ShowStripes::Show,
        ShowStripes::Hide,
    )));
    book.add_table(si, table)
}

/// The name of a new table: `name` as given (a name Excel takes, not one of `taken`, the names
/// of the workbook lowercase), or the first テーブル<n> free.
fn table_name(name: Option<&str>, taken: &HashSet<String>) -> Result<String> {
    Ok(match name {
        Some(n) => {
            let n = n.trim();
            if !table_name_ok(n) {
                return Err(ras_i18n::trf!(
                    "テーブル名 `{n}` は使えません（先頭は文字か _、ほかは文字・数字・_・. で、セルの番地と同じものは使えません）",
                    "The table name `{n}` cannot be used (it starts with a letter or _, the rest are letters, digits, _ and ., and it cannot be a cell address)"
                ));
            }
            if taken.contains(&n.to_lowercase()) {
                return Err(ras_i18n::trf!(
                    "名前 `{n}` は既に使われています",
                    "The name `{n}` is already used"
                ));
            }
            n.to_string()
        }
        None => (1..)
            .map(|n| format!("テーブル{n}"))
            .find(|n| !taken.contains(&n.to_lowercase()))
            .unwrap_or_default(),
    })
}

/// The table `name` of sheet `sheet` made to cover `range` (テーブルのサイズ変更,
/// `ListObject.Resize`): its headings stay in their row and it starts where it did; the
/// columns added are named by their headings (`列1`… for the empty ones, written into them),
/// those taken away go. The columns whose rows all have the same formula (calculated columns)
/// continue it into the rows added, as Excel does.
pub(super) fn table_resize(
    bytes: &[u8],
    sheet: &str,
    name: &str,
    range: RangeRef,
) -> Result<Vec<u8>> {
    let mut book = Book::open_bytes(bytes)?;
    let Some(plan) = table_resize_plan(bytes, sheet, name, range, &mut book)? else {
        return Ok(bytes.to_vec());
    };
    let bytes = if plan.ops.is_empty() {
        bytes.to_vec()
    } else {
        super::apply_file(bytes, &plan.ops)?
    };
    plan.finish(&bytes, sheet, range)
}

/// What giving a table another range is made of: the edits of the cells first (the headings
/// of the columns added, the formulas of its calculated columns continued), then its part
/// ([`Resize::finish`]).
pub(super) struct Resize {
    pub(super) ops: Vec<Op>,
    /// The range the table had.
    pub(super) old: RangeRef,
    part: String,
    names: Vec<String>,
    totals: u32,
}

/// [`table_resize`] as [`Resize`], with `book` the workbook of the file `bytes`. None when the
/// table has that range already.
pub(super) fn table_resize_plan(
    bytes: &[u8],
    sheet: &str,
    name: &str,
    range: RangeRef,
    book: &mut Book,
) -> Result<Option<Resize>> {
    let mut s = Sheet::open(bytes, sheet)?;
    let mut found = None;
    for (_, kind, part, _) in s.rels()? {
        if !kind.ends_with("/table") {
            continue;
        }
        let Some(doc) = s.text(&part)? else {
            continue;
        };
        let Some(t) = scan::tags(&doc, 0).find(|t| !t.is_close() && t.local() == "table") else {
            continue;
        };
        if scan::attr(&doc, t.start..t.end, "displayName")
            .is_some_and(|n| n.eq_ignore_ascii_case(name))
        {
            found = Some((part, doc));
            break;
        }
    }
    let Some((part, doc)) = found else {
        return Err(ras_i18n::trf!(
            "テーブル `{name}` がありません",
            "No table `{name}`"
        ));
    };
    let root = tree(&doc, &part)?;
    let old = root
        .attr(&doc, "ref")
        .and_then(|r| RangeRef::parse(&r.replace('$', "")))
        .ok_or_else(|| ras_i18n::trf!("{part} を読み取れません", "Cannot read {part}"))?;
    let header = root.attr(&doc, "headerRowCount").is_none_or(|n| n != "0");
    let totals: u32 = root
        .attr(&doc, "totalsRowCount")
        .and_then(|n| n.parse().ok())
        .unwrap_or(0);
    let names_now: Vec<String> = root
        .child("tableColumns")
        .map(|c| {
            c.children
                .iter()
                .filter(|c| c.local() == "tableColumn")
                .filter_map(|c| c.attr(&doc, "name"))
                .collect()
        })
        .unwrap_or_default();
    let had = Had {
        old,
        header,
        totals,
        names: names_now,
    };
    let Some((ops, names)) = resize_cells(book, sheet, &had, range)? else {
        return Ok(None);
    };
    Ok(Some(Resize {
        ops,
        old,
        part,
        names,
        totals,
    }))
}

/// [`table_resize`] on the workbook `book`.
pub(super) fn table_resize_on_model(
    book: &mut Book,
    sheet: &str,
    name: &str,
    range: RangeRef,
) -> Result<()> {
    let si = sheet_index(book, sheet)?;
    let missing = || ras_i18n::trf!("テーブル `{name}` がありません", "No table `{name}`");
    let had = book
        .edit_table(si, name, |t| {
            let (a, b) = t.area();
            let at =
                |c: &umya_spreadsheet::Coordinate| CellRef::new(c.row_num() - 1, c.col_num() - 1);
            Had {
                old: RangeRef::new(at(a), at(b)),
                header: t.header_row_count() != 0,
                totals: t.totals_row_count(),
                names: t.columns().iter().map(|c| c.name().to_string()).collect(),
            }
        })?
        .ok_or_else(missing)?;
    let totals = had.totals;
    let Some((ops, names)) = resize_cells(book, sheet, &had, range)? else {
        return Ok(());
    };
    super::model::edit_book(book, &ops)?;
    book.edit_table(si, name, |t| {
        let at = |c: CellRef| (c.col + 1, c.row + 1);
        t.set_area((at(range.start), at(range.end)));
        if !t.auto_filter().range().range().is_empty() {
            let filter = RangeRef::new(
                range.start,
                CellRef::new(range.end.row - totals, range.end.col),
            );
            t.auto_filter_mut().set_range(filter.a1());
        }
        let keep = t.columns().len().min(names.len());
        t.truncate_columns(keep);
        for n in &names[keep..] {
            t.add_column(umya_spreadsheet::TableColumn::new(n));
        }
    })?
    .ok_or_else(missing)?;
    Ok(())
}

/// What a table had before it is given another range.
struct Had {
    old: RangeRef,
    header: bool,
    totals: u32,
    names: Vec<String>,
}

/// The edits of the cells giving the table that `had` the range `range` makes (the headings of
/// the columns added, the formulas of its calculated columns continued), and the names of its
/// columns then. None when the table has that range already.
fn resize_cells(
    book: &mut Book,
    sheet: &str,
    had: &Had,
    range: RangeRef,
) -> Result<Option<(Vec<Op>, Vec<String>)>> {
    let Had {
        old,
        header,
        totals,
        names: names_now,
    } = had;
    let (old, header, totals) = (*old, *header, *totals);
    if range.start != old.start {
        return Err(ras_i18n::tr!(
            "テーブルの見出しは同じ行のままで、範囲は元のテーブルと同じセルから始めてください",
            "The headings of a table stay in their row, and the range starts at the same cell as the table"
        )
        .into());
    }
    if range.height() < 1 + u32::from(header) + totals {
        return Err(ras_i18n::tr!(
            "テーブルには 1 行以上のデータの行が必要です",
            "A table needs one row of data or more"
        )
        .into());
    }
    if range == old {
        return Ok(None);
    }
    // The headings of the columns added, and the formulas to continue.
    let si = sheet_index(book, sheet)?;
    let mut ops: Vec<Op> = Vec::new();
    let keep = names_now.len().min(range.width() as usize);
    let mut names: Vec<String> = names_now[..keep].to_vec();
    if header && range.width() as usize > keep {
        let head = RangeRef::new(
            CellRef::new(range.start.row, range.start.col + keep as u32),
            CellRef::new(range.start.row, range.end.col),
        );
        // (Each column's heading as it shows, empty ones too.)
        let mut shown: Vec<String> = book
            .get(si, head, crate::book::Read::Text)?
            .into_iter()
            .next()
            .unwrap_or_default()
            .into_iter()
            .map(|v| match v {
                crate::book::Val::Text(t) => t,
                _ => String::new(),
            })
            .collect();
        shown.resize(head.width() as usize, String::new());
        let all: Vec<String> = names.iter().cloned().chain(shown.iter().cloned()).collect();
        let made = headings(&all);
        for (i, text) in shown.iter().enumerate() {
            let name = made[keep + i].clone();
            if text.trim().is_empty() || *text != name {
                ops.push(Op::Set {
                    sheet: sheet.to_string(),
                    range: RangeRef::cell(CellRef::new(range.start.row, head.start.col + i as u32)),
                    text: name.clone(),
                });
            }
            names.push(name);
        }
    }
    while names.len() < range.width() as usize {
        names.push(format!("列{}", names.len() + 1));
    }
    // (Calculated columns: every row of data of the column has the same formula.)
    let first = old.start.row + u32::from(header);
    let last_old = old.end.row - totals;
    let last_new = range.end.row - totals;
    if last_new > last_old && last_old >= first {
        for c in old.start.col..=old.end.col.min(range.end.col) {
            let mut r1c1: Vec<String> = Vec::new();
            let column = RangeRef::new(CellRef::new(first, c), CellRef::new(last_old, c));
            for row in book.get(si, column, crate::book::Read::FormulaR1C1)? {
                r1c1.push(match row.into_iter().next() {
                    Some(crate::book::Val::Text(s)) => s,
                    _ => String::new(),
                });
            }
            if r1c1.first().is_some_and(|f| f.starts_with('='))
                && r1c1.iter().all(|f| *f == r1c1[0])
            {
                ops.push(Op::Autofill {
                    sheet: sheet.to_string(),
                    from: RangeRef::cell(CellRef::new(last_old, c)),
                    to: RangeRef::new(CellRef::new(last_old, c), CellRef::new(last_new, c)),
                });
            }
        }
    }
    Ok(Some((ops, names)))
}

impl Resize {
    /// The table's part of the file `bytes` (its cells edited): its range, its filter's, its
    /// columns.
    pub(super) fn finish(self, bytes: &[u8], sheet: &str, range: RangeRef) -> Result<Vec<u8>> {
        let Resize {
            part,
            names,
            totals,
            ..
        } = self;
        resized(bytes, sheet, range, &part, &names, totals)
    }
}

fn resized(
    bytes: &[u8],
    sheet: &str,
    range: RangeRef,
    part: &str,
    names: &[String],
    totals: u32,
) -> Result<Vec<u8>> {
    let mut s = Sheet::open(bytes, sheet)?;
    let doc = s.text(part)?.unwrap_or_default();
    let root = tree(&doc, part)?;
    let a1 = range.a1();
    let mut edits = Edits::default();
    let open = root.open.clone();
    scan::set_attr(&doc, open, "ref", &a1, &mut edits);
    if let Some(f) = root.child("autoFilter") {
        let filter = RangeRef::new(
            range.start,
            CellRef::new(range.end.row - totals, range.end.col),
        );
        scan::set_attr(&doc, f.open.clone(), "ref", &filter.a1(), &mut edits);
    }
    if let Some(list) = root.child("tableColumns") {
        let p = scan::prefix(root.name);
        let have: Vec<_> = list
            .children
            .iter()
            .filter(|c| c.local() == "tableColumn")
            .collect();
        let mut top: u32 = have
            .iter()
            .filter_map(|c| c.attr(&doc, "id").and_then(|i| i.parse().ok()))
            .max()
            .unwrap_or(0);
        let mut inner = String::new();
        for (i, name) in names.iter().enumerate() {
            match have.get(i) {
                Some(c) => inner.push_str(&doc[c.span()]),
                None => {
                    top += 1;
                    inner.push_str(&format!(
                        "<{p}tableColumn id=\"{top}\" name=\"{}\"/>",
                        scan::escape(name)
                    ));
                }
            }
        }
        edits.replace(
            list.span(),
            format!(
                "<{p}tableColumns count=\"{}\">{inner}</{p}tableColumns>",
                names.len()
            ),
        );
    }
    let text = edits.apply(&doc);
    s.put(part, text);
    s.finish(None)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn targets_names_and_headings() {
        assert_eq!(
            relative("xl/worksheets/sheet1.xml", "xl/comments2.xml"),
            "../comments2.xml"
        );
        assert_eq!(
            relative("xl/worksheets/sheet1.xml", "xl/tables/table3.xml"),
            "../tables/table3.xml"
        );
        assert_eq!(
            relative("xl/worksheets/sheet1.xml", "xl/worksheets/x.xml"),
            "x.xml"
        );
        assert!(table_name_ok("売上表") && table_name_ok("_t.1") && table_name_ok("Table1"));
        for bad in ["", "1a", "A1", "R1C1", "r2c", "C", "a b", "x-y"] {
            assert!(!table_name_ok(bad), "{bad}");
        }
        let h = |v: &[&str]| headings(&v.iter().map(|s| s.to_string()).collect::<Vec<_>>());
        // As Excel 2021 names them.
        for (row, names) in [
            (&["", "a", ""][..], &["列1", "a", "列2"][..]),
            (&["a", "a", "", "a"], &["a", "a2", "列3", "a4"]),
            (&["x", "x", "x"], &["x", "x2", "x3"]),
            (&["", "", "b", ""], &["列1", "列2", "b", "列3"]),
            (&["列1", "", ""], &["列1", "列2", "列3"]),
            (&["a", "A", "a2", "a"], &["a", "A3", "a2", "a4"]),
            (&["", "列1", ""], &["列2", "列1", "列3"]),
            (&["q", "", "q", ""], &["q", "列1", "q2", "列3"]),
            (&["1", "1", ""], &["1", "12", "列3"]),
            (
                &["Name", "Qty", "qty", "2026", ""],
                &["Name", "Qty", "qty2", "2026", "列3"],
            ),
        ] {
            assert_eq!(h(row), names, "{row:?}");
        }
    }
}
