//! XML read as text with positions.
//!
//! The parts of a workbook that are changed (`[Content_Types].xml`, relationship parts,
//! `workbook.xml`, the sheets and what belongs to them) are inspected for a few elements and
//! attributes and edited by splicing text at known places, so that everything an edit does not
//! concern stays byte for byte what it was. A full XML model is not needed for that.
//!
//! One scanner for the whole workspace: `ras-ovba` itself (the VBA project and the sheets of a
//! package) and `ras-workbook` (the edits of `ras book edit` and the sheet preview) use it.

use std::ops::Range;

use crate::error::OvbaError;

/// What a tag is.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TagKind {
    /// `<name ...>`
    Open,
    /// `</name>`
    Close,
    /// `<name .../>`
    Empty,
}

/// A start, end or empty-element tag and where it is in the document.
#[derive(Clone, Debug)]
pub struct Tag<'a> {
    pub kind: TagKind,
    /// Qualified name (with its prefix, if any).
    pub name: &'a str,
    /// The offset of `<`.
    pub start: usize,
    /// Just after `>`.
    pub end: usize,
    /// Just after the name (where an attribute can be put in).
    pub name_end: usize,
    doc: &'a str,
}

impl<'a> Tag<'a> {
    pub fn is_open(&self) -> bool {
        self.kind == TagKind::Open
    }
    pub fn is_close(&self) -> bool {
        self.kind == TagKind::Close
    }
    pub fn is_empty(&self) -> bool {
        self.kind == TagKind::Empty
    }
    pub fn local(&self) -> &'a str {
        local(self.name)
    }
    /// The namespace prefix with its colon (`x:`), or nothing.
    pub fn prefix(&self) -> &'a str {
        prefix(self.name)
    }
    pub fn span(&self) -> Range<usize> {
        self.start..self.end
    }

    /// The attributes of a start or empty-element tag.
    pub fn attributes(&self) -> Vec<Attribute<'a>> {
        if self.is_close() {
            return Vec::new();
        }
        attrs(self.doc, self.span())
            .into_iter()
            .map(|(name, value)| Attribute {
                name,
                value_start: value.start,
                value_end: value.end,
                doc: self.doc,
            })
            .collect()
    }

    /// The attribute `name` (see [`attr_span`]).
    pub fn attribute(&self, name: &str) -> Option<Attribute<'a>> {
        let attributes = self.attributes();
        let at = find_attr(attributes.iter().map(|a| a.name), name)?;
        attributes.into_iter().nth(at)
    }

    /// The unescaped value of the attribute `name` (see [`attr_span`]).
    pub fn attr(&self, name: &str) -> Option<String> {
        self.attribute(name).map(|a| a.value())
    }
}

/// An attribute of a tag.
#[derive(Clone, Debug)]
pub struct Attribute<'a> {
    /// Qualified name.
    pub name: &'a str,
    /// Where the value is in the document (between the quotes).
    pub value_start: usize,
    pub value_end: usize,
    doc: &'a str,
}

impl<'a> Attribute<'a> {
    /// The unescaped value.
    pub fn value(&self) -> String {
        unescape(&self.doc[self.value_start..self.value_end])
    }
    pub fn local(&self) -> &'a str {
        local(self.name)
    }
    pub fn span(&self) -> Range<usize> {
        self.value_start..self.value_end
    }
}

/// The local part of a qualified name.
pub fn local(name: &str) -> &str {
    name.rsplit(':').next().unwrap_or(name)
}

/// The namespace prefix of a qualified name with its colon (`x:`), or nothing.
pub fn prefix(name: &str) -> &str {
    match name.rfind(':') {
        Some(i) => &name[..=i],
        None => "",
    }
}

/// The tags of `doc` from `from` on, in order (comments, processing instructions and CDATA
/// sections are passed over).
pub struct Tags<'a> {
    doc: &'a str,
    at: usize,
}

pub fn tags(doc: &str, from: usize) -> Tags<'_> {
    Tags { doc, at: from }
}

impl<'a> Iterator for Tags<'a> {
    type Item = Tag<'a>;

    fn next(&mut self) -> Option<Tag<'a>> {
        let bytes = self.doc.as_bytes();
        loop {
            let start = self.at + self.doc.get(self.at..)?.find('<')?;
            let rest = &self.doc[start..];
            let skip = |close: &str| rest.find(close).map(|i| start + i + close.len());
            if rest.starts_with("<!--") {
                self.at = skip("-->")?;
                continue;
            }
            if rest.starts_with("<![CDATA[") {
                self.at = skip("]]>")?;
                continue;
            }
            if rest.starts_with("<?") {
                self.at = skip("?>")?;
                continue;
            }
            if rest.starts_with("<!") {
                self.at = skip(">")?;
                continue;
            }
            let close = rest.starts_with("</");
            let name_start = start + if close { 2 } else { 1 };
            let mut i = name_start;
            while i < bytes.len() && !matches!(bytes[i], b' ' | b'\t' | b'\r' | b'\n' | b'/' | b'>')
            {
                i += 1;
            }
            let name = &self.doc[name_start..i];
            // To the `>` outside quotes.
            let mut quote = 0u8;
            while i < bytes.len() {
                match bytes[i] {
                    b'"' | b'\'' if quote == 0 => quote = bytes[i],
                    q if q == quote => quote = 0,
                    b'>' if quote == 0 => break,
                    _ => {}
                }
                i += 1;
            }
            if i >= bytes.len() {
                return None;
            }
            let end = i + 1;
            self.at = end;
            let kind = if close {
                TagKind::Close
            } else if bytes[i - 1] == b'/' {
                TagKind::Empty
            } else {
                TagKind::Open
            };
            if name.is_empty() {
                continue;
            }
            return Some(Tag {
                kind,
                name,
                start,
                end,
                name_end: name_start + name.len(),
                doc: self.doc,
            });
        }
    }
}

/// The attributes of the start tag at `tag` (its span in `doc`): name and the span of the value.
pub fn attrs(doc: &str, tag: Range<usize>) -> Vec<(&str, Range<usize>)> {
    let bytes = doc.as_bytes();
    let limit = tag.end.saturating_sub(1);
    let mut out = Vec::new();
    let mut i = tag.start + 1;
    while i < limit && !bytes[i].is_ascii_whitespace() && bytes[i] != b'/' {
        i += 1;
    }
    loop {
        while i < limit && (bytes[i].is_ascii_whitespace() || bytes[i] == b'/') {
            i += 1;
        }
        let name_start = i;
        while i < limit && bytes[i] != b'=' && !bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        let name = &doc[name_start..i];
        while i < limit && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= limit || bytes[i] != b'=' {
            break;
        }
        i += 1;
        while i < limit && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= limit || (bytes[i] != b'"' && bytes[i] != b'\'') {
            break;
        }
        let quote = bytes[i];
        let value_start = i + 1;
        let mut j = value_start;
        while j < limit && bytes[j] != quote {
            j += 1;
        }
        if j > limit || bytes.get(j) != Some(&quote) {
            break;
        }
        out.push((name, value_start..j));
        i = j + 1;
    }
    out
}

/// The unescaped value of the attribute `name` of the start tag at `tag` (see [`attr_span`]).
pub fn attr(doc: &str, tag: Range<usize>, name: &str) -> Option<String> {
    attr_span(doc, tag, name).map(|r| unescape(&doc[r]))
}

/// Where the value of the attribute `name` of the start tag at `tag` is. `name` is the
/// qualified name of the attribute, or its local name (`id` finds `r:id`; a namespace
/// declaration is found by its whole name only).
pub fn attr_span(doc: &str, tag: Range<usize>, name: &str) -> Option<Range<usize>> {
    let attributes = attrs(doc, tag);
    let at = find_attr(attributes.iter().map(|(n, _)| *n), name)?;
    attributes.into_iter().nth(at).map(|(_, r)| r)
}

/// Which of `names` the attribute `name` is: the one of that name, else the first whose local
/// name it is.
fn find_attr<'a>(names: impl Iterator<Item = &'a str> + Clone, name: &str) -> Option<usize> {
    names.clone().position(|n| n == name).or_else(|| {
        names
            .into_iter()
            .position(|n| local(n) == name && !n.starts_with("xmlns"))
    })
}

pub fn unescape(text: &str) -> String {
    if !text.contains('&') {
        return text.to_string();
    }
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(i) = rest.find('&') {
        out.push_str(&rest[..i]);
        rest = &rest[i..];
        let Some(j) = rest.find(';').filter(|j| *j <= 10) else {
            out.push('&');
            rest = &rest[1..];
            continue;
        };
        let entity = &rest[1..j];
        let ch = match entity {
            "amp" => Some('&'),
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            _ => entity
                .strip_prefix("#x")
                .or_else(|| entity.strip_prefix("#X"))
                .map(|h| u32::from_str_radix(h, 16))
                .or_else(|| entity.strip_prefix('#').map(str::parse::<u32>))
                .and_then(|n| n.ok())
                .and_then(char::from_u32),
        };
        match ch {
            Some(c) => {
                out.push(c);
                rest = &rest[j + 1..];
            }
            None => {
                out.push('&');
                rest = &rest[1..];
            }
        }
    }
    out.push_str(rest);
    out
}

/// What both escapes do: characters XML cannot hold are left out, and a carriage return is
/// written as a reference (a parser reads it as a line feed otherwise).
fn escape(text: &str, quotes: bool) -> String {
    let mut out = String::with_capacity(text.len() + 8);
    for c in text.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' if quotes => out.push_str("&quot;"),
            // In an attribute, a parser reads a tab or a line feed as a blank.
            '\t' if quotes => out.push_str("&#9;"),
            '\n' if quotes => out.push_str("&#10;"),
            '\t' | '\n' => out.push(c),
            '\r' => out.push_str("&#13;"),
            c if (c as u32) < 0x20 || c == '\u{FFFE}' || c == '\u{FFFF}' => {}
            c => out.push(c),
        }
    }
    out
}

/// `text` as the content of an element.
pub fn escape_text(text: &str) -> String {
    escape(text, false)
}

/// `text` as the value of an attribute in double quotes, tabs and line feeds as character
/// references. (It is right as the content of an element too.)
pub fn escape_attr(text: &str) -> String {
    escape(text, true)
}

/// A string as Excel writes it in its parts (`ST_Xstring`): `_xHHHH_` is the character HHHH
/// (`_x000a_` a line feed, `_x005F_` an underscore that would start such an escape).
pub fn decode_xstring(text: &str) -> String {
    if !text.contains("_x") {
        return text.to_string();
    }
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(at) = rest.find("_x") {
        out.push_str(&rest[..at]);
        let tail = &rest[at..];
        match xstring_escape(tail) {
            Some(c) => {
                out.push(c);
                rest = &tail[7..];
            }
            None => {
                out.push_str("_x");
                rest = &tail[2..];
            }
        }
    }
    out.push_str(rest);
    out
}

/// The character of the `_xHHHH_` that `text` starts with.
fn xstring_escape(text: &str) -> Option<char> {
    let b = text.as_bytes();
    if b.len() < 7 || !text.starts_with("_x") || b[6] != b'_' {
        return None;
    }
    let hex = &text[2..6];
    if !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    char::from_u32(u32::from_str_radix(hex, 16).ok()?)
}

/// `text` with Excel's escapes ([`decode_xstring`]), for a writer that leaves control characters
/// as they are (an attribute's line feed would be read as a blank): control characters as
/// `_xHHHH_`, and a `_` that would start such an escape as `_x005F_`.
pub fn encode_xstring(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for (i, c) in text.char_indices() {
        if (c == '_' && xstring_escape(&text[i..]).is_some()) || (c as u32) < 0x20 {
            out.push_str(&format!("_x{:04X}_", c as u32));
        } else {
            out.push(c);
        }
    }
    out
}

/// An element and where it is.
#[derive(Debug)]
pub struct El<'a> {
    pub name: &'a str,
    /// Its start (or empty-element) tag.
    pub open: Range<usize>,
    /// Just after its end tag (after the start tag when it is empty).
    pub end: usize,
    /// What is between its tags.
    pub inner: Range<usize>,
    pub children: Vec<El<'a>>,
}

impl El<'_> {
    pub fn local(&self) -> &str {
        local(self.name)
    }
    pub fn span(&self) -> Range<usize> {
        self.open.start..self.end
    }
    pub fn attr(&self, doc: &str, name: &str) -> Option<String> {
        attr(doc, self.open.clone(), name)
    }
    pub fn child(&self, name: &str) -> Option<&Self> {
        self.children.iter().find(|c| c.local() == name)
    }
    /// The text between the tags, unescaped (of an element without child elements).
    pub fn text(&self, doc: &str) -> String {
        unescape(&doc[self.inner.clone()])
    }
}

/// The element tree of `doc`. The children of the elements named in `flat` (local names) are
/// not read (the cells of a sheet are read on their own). None when the tags do not nest, but
/// for HTML's line break without an end (`<br>` in VML's text boxes, as Excel 2007 and others
/// write them), read as an empty element.
pub fn tree<'a>(doc: &'a str, flat: &[&str]) -> Option<El<'a>> {
    let mut stack: Vec<El<'a>> = Vec::new();
    // Inside an element of `flat`: its name and how deep elements of that name nest.
    let mut skipping: Option<(&str, usize)> = None;
    for tag in tags(doc, 0) {
        if let Some((name, depth)) = skipping {
            if tag.name == name {
                if tag.is_open() {
                    skipping = Some((name, depth + 1));
                } else if tag.is_close() {
                    if depth > 0 {
                        skipping = Some((name, depth - 1));
                        continue;
                    }
                    skipping = None;
                } else {
                    continue;
                }
            } else {
                continue;
            }
            if skipping.is_some() {
                continue;
            }
        }
        if tag.is_close() {
            while stack
                .last()
                .is_some_and(|el| el.name != tag.name && el.local().eq_ignore_ascii_case("br"))
            {
                // What was read after it comes after it.
                let mut br = stack.pop()?;
                let after = std::mem::take(&mut br.children);
                let parent = stack.last_mut()?;
                parent.children.push(br);
                parent.children.extend(after);
            }
            let mut el = stack.pop()?;
            if el.name != tag.name {
                return None;
            }
            el.inner = el.open.end..tag.start;
            el.end = tag.end;
            match stack.last_mut() {
                Some(parent) => parent.children.push(el),
                None => return Some(el),
            }
            continue;
        }
        let el = El {
            name: tag.name,
            open: tag.start..tag.end,
            end: tag.end,
            inner: tag.end..tag.end,
            children: Vec::new(),
        };
        if tag.is_empty() {
            match stack.last_mut() {
                Some(parent) => parent.children.push(el),
                None => return Some(el),
            }
        } else {
            if flat.contains(&tag.local()) {
                skipping = Some((tag.name, 0));
            }
            stack.push(el);
        }
    }
    None
}

/// Replacements of spans of a document. One inside another that is replaced is dropped.
#[derive(Default)]
pub struct Edits {
    list: Vec<(usize, usize, String)>,
}

impl Edits {
    pub fn replace(&mut self, span: Range<usize>, text: impl Into<String>) {
        self.list.push((span.start, span.end, text.into()));
    }
    pub fn insert(&mut self, at: usize, text: impl Into<String>) {
        self.list.push((at, at, text.into()));
    }
    pub fn is_empty(&self) -> bool {
        self.list.is_empty()
    }
    pub fn apply(mut self, doc: &str) -> String {
        // Among those that start together: what is put in before the place first (in the order
        // it was asked for), then the wider spans.
        self.list.sort_by(|a, b| {
            a.0.cmp(&b.0)
                .then((a.1 != a.0).cmp(&(b.1 != b.0)))
                .then(b.1.cmp(&a.1))
        });
        let mut out = String::with_capacity(doc.len() + 256);
        let mut at = 0;
        for (start, end, text) in self.list {
            if start < at
                || end > doc.len()
                || !doc.is_char_boundary(start)
                || !doc.is_char_boundary(end)
            {
                continue;
            }
            out.push_str(&doc[at..start]);
            out.push_str(&text);
            at = end;
        }
        out.push_str(&doc[at..]);
        out
    }
}

/// Sets (or adds) an attribute of the start tag at `tag`.
pub fn set_attr(doc: &str, tag: Range<usize>, name: &str, value: &str, edits: &mut Edits) {
    match attr_span(doc, tag.clone(), name) {
        Some(span) => edits.replace(span, escape_attr(value)),
        None => {
            let end = if doc[tag.clone()].ends_with("/>") {
                tag.end - 2
            } else {
                tag.end - 1
            };
            edits.insert(end, format!(" {name}=\"{}\"", escape_attr(value)));
        }
    }
}

/// Decodes the bytes of an XML part: UTF-8 (with or without BOM) or
/// UTF-16 with BOM. Returns the text and whether it was UTF-8 (only UTF-8
/// parts are ever edited).
pub fn decode_part(bytes: &[u8], part: &str) -> Result<(String, bool), OvbaError> {
    if bytes.starts_with(&[0xFF, 0xFE]) || bytes.starts_with(&[0xFE, 0xFF]) {
        let big_endian = bytes[0] == 0xFE;
        let units: Vec<u16> = bytes[2..]
            .chunks_exact(2)
            .map(|c| {
                if big_endian {
                    u16::from_be_bytes([c[0], c[1]])
                } else {
                    u16::from_le_bytes([c[0], c[1]])
                }
            })
            .collect();
        return Ok((String::from_utf16_lossy(&units), false));
    }
    match std::str::from_utf8(bytes) {
        Ok(text) => Ok((text.to_string(), true)),
        Err(_) => Err(OvbaError::Format(format!(
            "package part `{part}` is not valid UTF-8 XML"
        ))),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn scans_tags_and_attributes() {
        let doc = "<?xml version=\"1.0\"?>\n<!-- c <x> -->\n<a:root xmlns:a=\"u\" v='1 > 0'><b k=\"&lt;&amp;&#x41;&#66;\" /><![CDATA[<no>]]><c>t</c></a:root>";
        let all: Vec<Tag> = tags(doc, 0).collect();
        let names: Vec<(&str, TagKind)> = all.iter().map(|t| (t.name, t.kind)).collect();
        assert_eq!(
            names,
            vec![
                ("a:root", TagKind::Open),
                ("b", TagKind::Empty),
                ("c", TagKind::Open),
                ("c", TagKind::Close),
                ("a:root", TagKind::Close),
            ]
        );
        assert_eq!(all[0].local(), "root");
        assert_eq!(all[0].prefix(), "a:");
        assert_eq!(&doc[all[0].start..all[0].name_end], "<a:root");
        assert_eq!(all[0].attr("v").as_deref(), Some("1 > 0"));
        assert_eq!(all[0].attr("xmlns:a").as_deref(), Some("u"));
        // A namespace declaration is not found by its local name.
        assert_eq!(all[0].attr("a"), None);
        assert_eq!(all[1].attr("k").as_deref(), Some("<&AB"));
        assert_eq!(all[1].attr("missing"), None);
        assert_eq!(
            &doc[all[1].start..all[1].end],
            "<b k=\"&lt;&amp;&#x41;&#66;\" />"
        );
    }

    #[test]
    fn an_attribute_is_found_by_its_name_or_its_local_name() {
        let doc = "<sheet name=\"S\" sheetId=\"1\" r:id=\"rId1\" x:name=\"other\"/>";
        let tag = tags(doc, 0).next().unwrap();
        assert_eq!(tag.attr("r:id").as_deref(), Some("rId1"));
        assert_eq!(tag.attr("id").as_deref(), Some("rId1"));
        assert_eq!(attr(doc, tag.span(), "id").as_deref(), Some("rId1"));
        // The attribute of that very name comes before one of that local name.
        let doc = "<a x:name=\"other\" name=\"S\"/>";
        let tag = tags(doc, 0).next().unwrap();
        assert_eq!(tag.attr("name").as_deref(), Some("S"));
        assert_eq!(tag.attr("x:name").as_deref(), Some("other"));
    }

    #[test]
    fn a_line_break_without_an_end_is_an_empty_element() {
        let doc =
            "<v:textbox><div><font>a<br>b<BR><span>c</span>d</font></div><div>e</div></v:textbox>";
        let root = tree(doc, &[]).unwrap();
        let font = root.child("div").and_then(|d| d.child("font")).unwrap();
        let names: Vec<&str> = font.children.iter().map(|c| c.name).collect();
        assert_eq!(names, ["br", "BR", "span"]);
        assert!(font.children[0].children.is_empty());
        assert_eq!(&doc[font.children[0].open.clone()], "<br>");
        assert_eq!(root.children.len(), 2);
        // Other elements still have to nest.
        assert!(tree("<a><b></a>", &[]).is_none());
    }

    #[test]
    fn broken_documents_do_not_panic() {
        for doc in [
            "<",
            "<a",
            "<a b=\"",
            "<!-- x",
            "<a b=c>",
            "</>",
            "<a 日本=\"x\"/>",
            "&#xZZ;",
        ] {
            let _: usize = tags(doc, 0).map(|t| t.attributes().len()).sum();
            let _ = unescape(doc);
            let _ = tree(doc, &[]);
        }
    }

    #[test]
    fn edits_apply_in_order() {
        let doc = "0123456789";
        let mut e = Edits::default();
        e.insert(10, "!");
        e.replace(2..4, "ab");
        e.insert(0, "<");
        e.insert(10, "?");
        // Outside the document, or inside a character: left out.
        e.insert(11, "x");
        assert_eq!(e.apply(doc), "<01ab456789!?");
    }

    #[test]
    fn text_and_attribute_values_are_escaped() {
        assert_eq!(escape_attr("a\"<&>"), "a&quot;&lt;&amp;&gt;");
        assert_eq!(escape_text("a\"<&>"), "a\"&lt;&amp;&gt;");
        assert_eq!(escape_text("a\r\n\u{1}b"), "a&#13;\nb");
        assert_eq!(escape_attr("a\nb\tc"), "a&#10;b&#9;c");
        assert_eq!(
            decode_xstring("x1_x000a_x2_x0009_t _x005F_x000a_ _xZZ_"),
            "x1\nx2\tt _x000a_ _xZZ_"
        );
        assert_eq!(
            encode_xstring("a\nb_x000a_c_d"),
            "a_x000A_b_x005F_x000a_c_d"
        );
        assert_eq!(
            decode_xstring(&encode_xstring("a\nb_x000a_c_d")),
            "a\nb_x000a_c_d"
        );
        assert_eq!(
            unescape("&lt;&amp;&#x41;&#66; & b; &nosuch;"),
            "<&AB & b; &nosuch;"
        );
    }

    #[test]
    fn tags_attributes_and_trees() {
        let doc = "<?xml version=\"1.0\"?><a x=\"1 > 2\" y='&amp;b'><!-- <no> --><b:c r=\"A1\"/><d>t&lt;</d><e><f/><e>x</e></e></a>";
        let root = tree(doc, &["e"]).unwrap();
        assert_eq!(root.name, "a");
        assert_eq!(root.attr(doc, "x").as_deref(), Some("1 > 2"));
        assert_eq!(root.attr(doc, "y").as_deref(), Some("&b"));
        let names: Vec<&str> = root.children.iter().map(|c| c.local()).collect();
        assert_eq!(names, ["c", "d", "e"]);
        assert_eq!(root.children[1].text(doc), "t<");
        // The children of a flat element are not read; its span is whole.
        let e = &root.children[2];
        assert!(e.children.is_empty());
        assert_eq!(&doc[e.span()], "<e><f/><e>x</e></e>");
        assert!(tree("<a><b></a>", &[]).is_none());
    }

    #[test]
    fn edits_are_spliced() {
        let doc = "<a x=\"1\"><b/><c/></a>";
        let root = tree(doc, &[]).unwrap();
        let mut edits = Edits::default();
        set_attr(doc, root.open.clone(), "x", "2&", &mut edits);
        set_attr(doc, root.children[0].open.clone(), "y", "z", &mut edits);
        edits.replace(root.children[1].span(), "");
        assert_eq!(edits.apply(doc), "<a x=\"2&amp;\"><b y=\"z\"/></a>");
        // An edit inside a replaced span is dropped.
        let mut edits = Edits::default();
        edits.replace(root.children[0].span(), "<n/>");
        edits.insert(root.children[0].open.start + 2, " q=\"1\"");
        assert_eq!(edits.apply(doc), "<a x=\"1\"><n/><c/></a>");
    }
}
