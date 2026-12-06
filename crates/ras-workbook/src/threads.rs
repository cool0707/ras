//! スレッド形式のコメント (校閲 > 新しいコメント; `Range.AddCommentThreaded`): a comment of a
//! cell with the replies to it, each by an author at a time, and whether the thread is
//! resolved. The model here is what the file keeps (`xl/threadedComments/threadedComment1.xml`,
//! the authors in `xl/persons/person.xml`), with the changes Microsoft 365 makes to it: the
//! workbook held (`book::threads`) and the edit of a file (`patch::comments`) both apply them.
//!
//! Beside each thread Excel keeps a note (メモ) for the versions that do not know threads; its
//! author is `tc={id of the thread}` and its text tells the comment and the replies
//! (`Threads::placeholder`).

use gridcraft_core::CellRef;
use serde_json::{Value as Json, json};

/// A comment or a reply.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Entry {
    pub at: CellRef,
    /// `{GUID}`.
    pub id: String,
    /// The comment it replies to (the first of the thread); empty for the first.
    pub parent: String,
    /// The author (`Person::id`).
    pub person: String,
    /// `2026-12-06T01:23:45.67` (UTC).
    pub date: String,
    pub text: String,
    /// The thread is resolved (on its first comment).
    pub done: bool,
    /// What the file has in it besides its text (mentions), as written.
    pub rest: String,
}

/// An author of comments.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Person {
    pub name: String,
    pub id: String,
    pub user_id: String,
    /// "AD", "Windows Live", "PeoplePicker" or "None" (a user of the computer).
    pub provider: String,
}

/// The comments of a sheet, with the authors of the workbook.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Threads {
    pub entries: Vec<Entry>,
    pub persons: Vec<Person>,
}

/// A change to the thread of a cell.
#[derive(Clone, Debug, PartialEq)]
pub enum Change {
    /// A new comment on a cell that has none.
    Add(String),
    /// The comment of the cell says this: a new one, or the text of the one it has.
    Write(String),
    /// A reply to the comment of the cell.
    Reply(String),
    /// The text of the comment, or of its `reply` (from 1), written again.
    Edit { reply: Option<usize>, text: String },
    /// The thread resolved (解決), or opened again.
    Resolve(bool),
    /// The thread taken away with its replies, or one `reply` (from 1).
    Delete { reply: Option<usize> },
}

/// A new id, as Excel writes them: `{8-4-4-4-12}` in capitals.
pub fn guid() -> String {
    use std::hash::{BuildHasher, Hasher};
    let time = gridcraft_core::date::unix_now_ms().unwrap_or(0.0).to_bits();
    let mut bytes = Vec::with_capacity(16);
    for i in 0..2u8 {
        let mut h = std::collections::hash_map::RandomState::new().build_hasher();
        h.write_u64(time);
        h.write_u8(i);
        bytes.extend(h.finish().to_le_bytes());
    }
    let hex: String = bytes.iter().map(|b| format!("{b:02X}")).collect();
    format!(
        "{{{}-{}-{}-{}-{}}}",
        &hex[0..8],
        &hex[8..12],
        &hex[12..16],
        &hex[16..20],
        &hex[20..32]
    )
}

/// The time now as a comment keeps it: `2026-12-06T01:23:45.67` (UTC).
pub fn now() -> String {
    let ms = gridcraft_core::date::unix_now_ms().unwrap_or(0.0);
    let secs = (ms / 1000.0).floor() as i64;
    let (days, rest) = (secs.div_euclid(86_400), secs.rem_euclid(86_400));
    let (y, m, d) = gridcraft_core::date::civil_from_days(days);
    let hundredths = ((ms.rem_euclid(1000.0)) / 10.0).floor() as i64;
    format!(
        "{y:04}-{m:02}-{d:02}T{:02}:{:02}:{:02}.{hundredths:02}",
        rest / 3600,
        rest % 3600 / 60,
        rest % 60
    )
}

/// Who writes a comment when the edit does not say: the user of the computer.
pub fn default_author() -> String {
    ["RAS_USER", "USERNAME", "USER"]
        .iter()
        .filter_map(|k| std::env::var(k).ok())
        .find(|v| !v.trim().is_empty())
        .unwrap_or_else(|| "RAS".to_string())
}

impl Threads {
    /// The first comment of the thread of the cell `at`.
    pub fn top(&self, at: CellRef) -> Option<&Entry> {
        self.entries
            .iter()
            .find(|e| e.at == at && e.parent.is_empty())
    }

    /// The replies to the comment `id`, in the order they were written.
    pub fn replies(&self, id: &str) -> Vec<&Entry> {
        self.entries.iter().filter(|e| e.parent == id).collect()
    }

    pub fn author(&self, person: &str) -> &str {
        self.persons
            .iter()
            .find(|p| p.id == person)
            .map_or("", |p| p.name.as_str())
    }

    /// The id of the author named `name` (added to the authors when new).
    fn person(&mut self, name: &str) -> String {
        if let Some(p) = self.persons.iter().find(|p| p.name == name) {
            return p.id.clone();
        }
        let id = guid();
        self.persons.push(Person {
            name: name.to_string(),
            id: id.clone(),
            user_id: name.to_string(),
            provider: "None".to_string(),
        });
        id
    }

    /// Changes the thread of the cell `at`; what is written is by `author` at `date`.
    pub fn apply(
        &mut self,
        at: CellRef,
        change: &Change,
        author: &str,
        date: &str,
    ) -> Result<(), String> {
        let a1 = at.a1();
        let top = self.top(at).map(|e| e.id.clone());
        let none = || {
            ras_i18n::trf!(
                "{a1} にスレッド形式のコメントはありません",
                "{a1} has no threaded comment"
            )
        };
        let reply_id = |t: &Threads, top: &str, n: usize| -> Result<String, String> {
            t.replies(top)
                .get(n.wrapping_sub(1))
                .map(|e| e.id.clone())
                .ok_or_else(|| {
                    ras_i18n::trf!(
                        "{a1} のコメントに {n} 番目の返信はありません",
                        "The comment of {a1} has no reply {n}"
                    )
                })
        };
        // (Written on a cell that has a comment: its text.)
        let edit;
        let change = match (change, &top) {
            (Change::Write(text), Some(_)) => {
                edit = Change::Edit {
                    reply: None,
                    text: text.clone(),
                };
                &edit
            }
            _ => change,
        };
        match change {
            Change::Add(text) | Change::Write(text) => {
                if top.is_some() {
                    return Err(ras_i18n::trf!(
                        "{a1} には既にスレッド形式のコメントがあります（返信は `reply`）",
                        "{a1} already has a threaded comment (reply with `reply`)"
                    ));
                }
                let person = self.person(author);
                self.entries.push(Entry {
                    at,
                    id: guid(),
                    person,
                    date: date.to_string(),
                    text: text.clone(),
                    ..Default::default()
                });
            }
            Change::Reply(text) => {
                let parent = top.ok_or_else(none)?;
                let person = self.person(author);
                self.entries.push(Entry {
                    at,
                    id: guid(),
                    parent,
                    person,
                    date: date.to_string(),
                    text: text.clone(),
                    ..Default::default()
                });
            }
            Change::Edit { reply, text } => {
                let top = top.ok_or_else(none)?;
                let id = match reply {
                    Some(n) => reply_id(self, &top, *n)?,
                    None => top,
                };
                if let Some(e) = self.entries.iter_mut().find(|e| e.id == id) {
                    if e.text != *text {
                        e.text = text.clone();
                        // (The mentions were of the text it had.)
                        e.rest.clear();
                    }
                }
            }
            Change::Resolve(done) => {
                let top = top.ok_or_else(none)?;
                if let Some(e) = self.entries.iter_mut().find(|e| e.id == top) {
                    e.done = *done;
                }
            }
            Change::Delete { reply: None } => {
                let top = top.ok_or_else(none)?;
                self.entries.retain(|e| e.id != top && e.parent != top);
            }
            Change::Delete { reply: Some(n) } => {
                let top = top.ok_or_else(none)?;
                let id = reply_id(self, &top, *n)?;
                self.entries.retain(|e| e.id != id);
            }
        }
        Ok(())
    }

    /// The note kept beside the thread of the cell `at` for the versions of Excel without
    /// threads: its author (`tc={id}`) and its text, as Excel writes them.
    pub fn placeholder(&self, at: CellRef) -> Option<(String, String)> {
        let top = self.top(at)?;
        let mut text = String::from(ras_i18n::tr!(
            "[スレッド化されたコメント]\n\nご利用の Excel のバージョンでは、このスレッド化されたコメントを読むことができますが、新しいバージョンの Excel でファイルを開いた場合、このコメントに対する編集はすべて削除されます。詳細: https://go.microsoft.com/fwlink/?linkid=870924\n\nコメント:\n    ",
            "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    "
        ));
        text.push_str(&top.text);
        for r in self.replies(&top.id) {
            text.push_str(ras_i18n::tr!("\n返信:\n    ", "\nReply:\n    "));
            text.push_str(&r.text);
        }
        Some((format!("tc={}", top.id), text))
    }

    /// The threads, by rows: `[{ cell, r, c, id, author, date, text, resolved, replies: [{ id,
    /// author, date, text }] }]`.
    pub fn json(&self) -> Json {
        let mut tops: Vec<&Entry> = self
            .entries
            .iter()
            .filter(|e| e.parent.is_empty())
            .collect();
        tops.sort_by_key(|e| (e.at.row, e.at.col));
        tops.iter()
            .map(|t| {
                json!({
                    "cell": t.at.a1(),
                    "r": t.at.row,
                    "c": t.at.col,
                    "id": t.id,
                    "author": self.author(&t.person),
                    "date": t.date,
                    "text": t.text,
                    "resolved": t.done,
                    "replies": self.replies(&t.id).iter().map(|r| json!({
                        "id": r.id,
                        "author": self.author(&r.person),
                        "date": r.date,
                        "text": r.text,
                    })).collect::<Vec<_>>(),
                })
            })
            .collect()
    }
}

impl Change {
    /// Whether it puts a comment on a cell that has none.
    pub fn adds(&self) -> bool {
        matches!(self, Change::Add(_) | Change::Write(_))
    }

    /// As an edit writes it: `{ text }` (a new comment, or the text of the one the cell has;
    /// with `replyIndex`, of that reply), `{ reply }` (a reply added), `{ resolved }`, `{ off:
    /// true }` (the thread taken away; with `replyIndex`, that reply).
    pub fn of_json(o: &Json) -> Result<Change, String> {
        let text = |k: &str| o.get(k).and_then(Json::as_str).map(str::to_string);
        let index = match o.get("replyIndex") {
            None | Some(Json::Null) => None,
            Some(v) => Some(v.as_u64().filter(|n| *n >= 1).ok_or(ras_i18n::tr!(
                "`replyIndex` は 1 から始まる返信の番号です",
                "`replyIndex` is the number of a reply, from 1"
            ))? as usize),
        };
        if o.get("off").and_then(Json::as_bool).unwrap_or(false) {
            return Ok(Change::Delete { reply: index });
        }
        if let Some(t) = text("reply") {
            return Ok(Change::Reply(t));
        }
        if let Some(t) = text("text") {
            return Ok(match index {
                Some(_) => Change::Edit {
                    reply: index,
                    text: t,
                },
                None => Change::Write(t),
            });
        }
        if let Some(done) = o.get("resolved").and_then(Json::as_bool) {
            return Ok(Change::Resolve(done));
        }
        Err(ras_i18n::tr!(
            "`text`（コメント）・`reply`（返信）・`resolved`（解決）・`off`（削除）のどれかを指定してください",
            "Give one of `text` (the comment), `reply` (a reply), `resolved` and `off` (delete)"
        )
        .into())
    }
}

/// Whether a note is the one Excel keeps beside a thread (its author is `tc={id}`).
pub fn is_placeholder(author: &str) -> bool {
    author.starts_with("tc={")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_thread_is_written_replied_to_resolved_and_taken_away() {
        let mut t = Threads::default();
        let b2 = CellRef::new(1, 1);
        t.apply(
            b2,
            &Change::Add("first".into()),
            "田中",
            "2026-12-06T01:00:00.00",
        )
        .unwrap();
        assert!(
            t.apply(b2, &Change::Add("again".into()), "田中", "")
                .is_err()
        );
        t.apply(
            b2,
            &Change::Reply("a reply".into()),
            "Sato",
            "2026-12-06T02:00:00.00",
        )
        .unwrap();
        t.apply(
            b2,
            &Change::Reply("another".into()),
            "田中",
            "2026-12-06T03:00:00.00",
        )
        .unwrap();
        // (One person for each name.)
        assert_eq!(t.persons.len(), 2);
        let j = t.json();
        assert_eq!(j[0]["cell"], "B2");
        assert_eq!(j[0]["author"], "田中");
        assert_eq!(j[0]["replies"][0]["author"], "Sato");
        assert_eq!(j[0]["replies"][1]["text"], "another");
        let (author, text) = t.placeholder(b2).unwrap();
        assert_eq!(author, format!("tc={}", t.top(b2).unwrap().id));
        assert!(
            text.ends_with("コメント:\n    first\n返信:\n    a reply\n返信:\n    another"),
            "{text}"
        );
        t.apply(
            b2,
            &Change::Edit {
                reply: None,
                text: "edited".into(),
            },
            "x",
            "",
        )
        .unwrap();
        t.apply(
            b2,
            &Change::Edit {
                reply: Some(2),
                text: "changed".into(),
            },
            "x",
            "",
        )
        .unwrap();
        t.apply(b2, &Change::Resolve(true), "x", "").unwrap();
        let j = t.json();
        assert_eq!(
            (j[0]["text"].clone(), j[0]["resolved"].clone()),
            (json!("edited"), json!(true))
        );
        assert_eq!(j[0]["replies"][1]["text"], "changed");
        assert!(
            t.apply(
                b2,
                &Change::Edit {
                    reply: Some(3),
                    text: "x".into()
                },
                "x",
                ""
            )
            .is_err()
        );
        t.apply(b2, &Change::Delete { reply: Some(1) }, "x", "")
            .unwrap();
        assert_eq!(t.json()[0]["replies"].as_array().unwrap().len(), 1);
        t.apply(b2, &Change::Delete { reply: None }, "x", "")
            .unwrap();
        assert!(t.entries.is_empty());
        assert!(t.placeholder(b2).is_none());
        assert!(t.apply(b2, &Change::Reply("x".into()), "x", "").is_err());
        // An id and a time as Excel writes them.
        let id = guid();
        assert_eq!(id.len(), 38);
        assert!(id.starts_with('{') && id.ends_with('}') && id != guid());
        let n = now();
        assert_eq!(n.len(), 22, "{n}");
        assert_eq!(&n[10..11], "T");
    }
}
