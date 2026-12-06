//! スレッド形式のコメント (校閲 > 新しいコメント) written into a file as Microsoft 365 writes
//! them: the comments of a sheet in `xl/threadedComments/threadedComment<n>.xml`, their authors
//! in `xl/persons/person.xml`, and beside each thread the note (`xl/comments<n>.xml`, with its
//! box) that the versions of Excel without threads show in its place. The changes themselves
//! are `crate::threads`'.

use gridcraft_core::CellRef;

use super::insert::{Sheet, relative};
use super::scan::{self, Edits};
use super::{Result, WORKBOOK};
use crate::threads::{Change, Entry, Person, Threads, default_author, now};

const NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const COMMENT_REL: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const PERSON_REL: &str = "http://schemas.microsoft.com/office/2017/10/relationships/person";
const COMMENT_TYPE: &str = "application/vnd.ms-excel.threadedcomments+xml";
const PERSON_TYPE: &str = "application/vnd.ms-excel.person+xml";
const PERSONS: &str = "xl/persons/person.xml";

/// The comments of a threaded comments part.
fn parse_comments(doc: &str) -> Option<Vec<Entry>> {
    let root = scan::tree(doc, &["text"])?;
    Some(
        root.children
            .iter()
            .filter(|c| c.local() == "threadedComment")
            .filter_map(|c| {
                let attr = |k: &str| c.attr(doc, k).unwrap_or_default();
                let at = CellRef::parse(&attr("ref").replace('$', ""))?;
                let text = c
                    .child("text")
                    .map(|t| scan::unescape(&doc[t.inner.clone()]))
                    .unwrap_or_default();
                let rest: String = c
                    .children
                    .iter()
                    .filter(|x| x.local() != "text")
                    .map(|x| &doc[x.span()])
                    .collect();
                Some(Entry {
                    at,
                    id: attr("id"),
                    parent: attr("parentId"),
                    person: attr("personId"),
                    date: attr("dT"),
                    text,
                    done: matches!(attr("done").as_str(), "1" | "true"),
                    rest,
                })
            })
            .collect(),
    )
}

fn comments_xml(entries: &[Entry]) -> String {
    let mut out = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<ThreadedComments xmlns=\"{NS}\" xmlns:x=\"{MAIN_NS}\">"
    );
    for e in entries {
        out.push_str(&format!(
            "<threadedComment ref=\"{}\" dT=\"{}\" personId=\"{}\" id=\"{}\"",
            e.at.a1(),
            scan::escape(&e.date),
            scan::escape(&e.person),
            scan::escape(&e.id)
        ));
        if !e.parent.is_empty() {
            out.push_str(&format!(" parentId=\"{}\"", scan::escape(&e.parent)));
        }
        if e.done {
            out.push_str(" done=\"1\"");
        }
        out.push_str(&format!(
            "><text>{}</text>{}</threadedComment>",
            scan::escape(&e.text),
            e.rest
        ));
    }
    out + "</ThreadedComments>"
}

fn parse_persons(doc: &str) -> Vec<Person> {
    scan::tags(doc, 0)
        .filter(|t| !t.is_close() && t.local() == "person")
        .map(|t| {
            let attr = |k: &str| scan::attr(doc, t.start..t.end, k).unwrap_or_default();
            Person {
                name: attr("displayName"),
                id: attr("id"),
                user_id: attr("userId"),
                provider: attr("providerId"),
            }
        })
        .collect()
}

fn persons_xml(persons: &[Person]) -> String {
    let mut out = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<personList xmlns=\"{NS}\" xmlns:x=\"{MAIN_NS}\">"
    );
    for p in persons {
        out.push_str(&format!(
            "<person displayName=\"{}\" id=\"{}\" userId=\"{}\" providerId=\"{}\"/>",
            scan::escape(&p.name),
            scan::escape(&p.id),
            scan::escape(&p.user_id),
            scan::escape(&p.provider)
        ));
    }
    out + "</personList>"
}

/// The threads of the sheet `sheet` of the file (with the workbook's authors).
#[cfg(test)]
pub(crate) fn threads_of(bytes: &[u8], sheet: &str) -> Result<Threads> {
    let mut s = Sheet::open(bytes, sheet)?;
    read(&mut s).map(|(t, _, _)| t)
}

/// The threads, the part of the sheet's comments and the part of the workbook's authors.
fn read(s: &mut Sheet) -> Result<(Threads, Option<String>, Option<String>)> {
    let part = s
        .rels()?
        .into_iter()
        .find(|r| r.1 == COMMENT_REL && !r.3)
        .map(|r| r.2);
    let mut threads = Threads::default();
    if let Some(part) = &part {
        let doc = s
            .text(part)?
            .ok_or_else(|| ras_i18n::trf!("{part} がありません", "{part} is missing"))?;
        threads.entries = parse_comments(&doc)
            .ok_or_else(|| ras_i18n::trf!("{part} を読み取れません", "Cannot read {part}"))?;
    }
    let persons = s
        .rels_of(WORKBOOK)?
        .into_iter()
        .find(|r| r.1 == PERSON_REL && !r.3)
        .map(|r| r.2);
    if let Some(part) = &persons {
        if let Some(doc) = s.text(part)? {
            threads.persons = parse_persons(&doc);
        }
    }
    Ok((threads, part, persons))
}

/// The file with the thread of the cell `at` of the sheet `sheet` changed; what is written is
/// by `author` (the user of the computer when None) at `date` (now when None).
pub(super) fn comment(
    bytes: &[u8],
    sheet: &str,
    at: CellRef,
    change: &Change,
    author: Option<&str>,
    date: Option<&str>,
) -> Result<Vec<u8>> {
    let mut s = Sheet::open(bytes, sheet)?;
    let (mut threads, part, persons) = read(&mut s)?;
    let had_persons = threads.persons.len();
    // A comment is not put on a cell that has a note (メモ).
    if change.adds() && threads.top(at).is_none() {
        let notes = s
            .rels()?
            .into_iter()
            .find(|r| r.1.ends_with("/comments") && !r.3)
            .map(|r| r.2);
        if let Some(doc) = notes.and_then(|p| s.text(&p).ok().flatten()) {
            if doc.contains(&format!("ref=\"{}\"", at.a1())) {
                return Err(ras_i18n::trf!(
                    "{} にはメモがあります。スレッド形式のコメントは付けられません（メモを削除するには note の off）",
                    "{} has a note: it cannot take a threaded comment (`off` of note deletes the note)",
                    at.a1()
                ));
            }
        }
    }
    let author = author
        .filter(|a| !a.is_empty())
        .map_or_else(default_author, str::to_string);
    let date = date
        .filter(|d| !d.is_empty())
        .map_or_else(now, str::to_string);
    threads.apply(at, change, &author, &date)?;

    // The comments of the sheet.
    match (&part, threads.entries.is_empty()) {
        (Some(part), false) => s.put(part, comments_xml(&threads.entries)),
        (Some(part), true) => {
            // (None left: the part goes, with what refers to it.)
            let ids = s
                .rels()?
                .into_iter()
                .filter(|r| r.1 == COMMENT_REL)
                .map(|r| r.0)
                .collect();
            let owner = s.part.clone();
            s.remove_rels_of(&owner, &ids)?;
            s.remove(part);
            if let Some(doc) = s.text(super::insert::CONTENT_TYPES)? {
                let mut edits = Edits::default();
                ras_ovba::package::content_types::remove_override(&doc, part, &mut edits);
                if !edits.is_empty() {
                    let text = edits.apply(&doc);
                    s.put(super::insert::CONTENT_TYPES, text);
                }
            }
        }
        (None, false) => {
            let part = s.free("xl/threadedComments/threadedComment", ".xml");
            s.put(&part, comments_xml(&threads.entries));
            let owner = s.part.clone();
            s.add_rel_typed(&owner, COMMENT_REL, &relative(&owner, &part))?;
            s.content_type(Some(&part), None, COMMENT_TYPE)?;
        }
        (None, true) => {}
    }
    // The authors of the workbook.
    if threads.persons.len() != had_persons {
        match &persons {
            Some(part) => s.put(part, persons_xml(&threads.persons)),
            None => {
                s.put(PERSONS, persons_xml(&threads.persons));
                s.add_rel_typed(WORKBOOK, PERSON_REL, "persons/person.xml")?;
                s.content_type(Some(PERSONS), None, PERSON_TYPE)?;
            }
        }
    }
    let out = s.finish(None)?;
    // The note beside the thread, for the versions of Excel without threads.
    match threads.placeholder(at) {
        Some((author, text)) => super::insert::note_of(&out, sheet, at, Some(&text), &author, true),
        None => super::insert::note_of(&out, sheet, at, None, "", true),
    }
}
