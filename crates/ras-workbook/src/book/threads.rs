//! スレッド形式のコメント of the workbook held (`Range.AddCommentThreaded`, `CommentThreaded`,
//! `Worksheet.CommentsThreaded` of the stand-in): kept where the file keeps them
//! (umya-spreadsheet's threaded comments of the sheet and persons of the workbook), with the
//! note Excel writes beside each thread for the versions that do not know threads. The changes
//! are those of `crate::threads`.

use serde_json::Value as Json;
use umya_spreadsheet::structs::office2019::person::Person as FilePerson;
use umya_spreadsheet::structs::office2019::threaded_comment::ThreadedComment;

use super::*;
use crate::threads::{
    Change, Entry, Mention, Person, Threads, default_author, is_placeholder, now,
};
use umya_spreadsheet::structs::office2019::threaded_comment::Mention as FileMention;

fn at_of(c: &ThreadedComment) -> CellRef {
    CellRef::new(
        c.coordinate().row_num().saturating_sub(1),
        c.coordinate().col_num().saturating_sub(1),
    )
}

impl Book {
    /// The comments of sheet `si` and the authors of the workbook.
    pub(crate) fn threads_of(&self, si: usize) -> Threads {
        let entries = self
            .file
            .sheet(si)
            .map(|ws| {
                ws.threaded_comments()
                    .iter()
                    .map(|c| Entry {
                        at: at_of(c),
                        id: c.id().to_string(),
                        parent: c.parent_id().to_string(),
                        person: c.person_id().to_string(),
                        date: c.d_t().to_string(),
                        text: c.text().to_string(),
                        done: c.done(),
                        mentions: c
                            .mentions()
                            .iter()
                            .map(|m| Mention {
                                person: m.person_id.clone(),
                                id: m.id.clone(),
                                start: m.start_index,
                                length: m.length,
                            })
                            .collect(),
                    })
                    .collect()
            })
            .unwrap_or_default();
        let persons = self
            .file
            .persons()
            .iter()
            .map(|p| Person {
                name: p.display_name.clone(),
                id: p.id.clone(),
                user_id: p.user_id.clone(),
                provider: p.provider_id.clone(),
            })
            .collect();
        Threads { entries, persons }
    }

    /// The people a comment can mention (@): those of the workbook (its persons), and the user of
    /// the computer who writes (`me`): `{ "people": [...], "me": "..." }`.
    pub fn people(&self) -> Json {
        let mut people: Vec<String> = self
            .file
            .persons()
            .iter()
            .map(|p| p.display_name.clone())
            .collect();
        people.sort_unstable();
        people.dedup();
        let me = crate::threads::default_author();
        if !people.contains(&me) {
            people.push(me.clone());
        }
        serde_json::json!({ "people": people, "me": me })
    }

    /// The threads of sheet `si` (`Threads::json`).
    pub fn threads(&self, si: usize) -> Result<Json> {
        self.check_sheet(si)?;
        Ok(self.threads_of(si).json())
    }

    /// Changes the thread of the cell `at` of sheet `si`; what is written is by `author` (the
    /// user of the computer when None) at `date` (now when None). A new comment is refused on
    /// a cell that has a note.
    pub fn change_thread(
        &mut self,
        si: usize,
        at: CellRef,
        change: &Change,
        author: Option<&str>,
        date: Option<&str>,
    ) -> Result<()> {
        self.thread_change(si, at, change, author, date, false)
    }

    /// [`Book::change_thread`] as an edit of the file (`ras book edit`'s `comment`) makes it: the
    /// note beside the thread as [`Book::edit_note`] writes one.
    pub(crate) fn edit_thread(
        &mut self,
        si: usize,
        at: CellRef,
        change: &Change,
        author: Option<&str>,
        date: Option<&str>,
    ) -> Result<()> {
        self.thread_change(si, at, change, author, date, true)
    }

    fn thread_change(
        &mut self,
        si: usize,
        at: CellRef,
        change: &Change,
        author: Option<&str>,
        date: Option<&str>,
        edit: bool,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let mut t = self.threads_of(si);
        if change.adds() && t.top(at).is_none() {
            let noted = self
                .file
                .sheet(si)
                .is_ok_and(|ws| ws.comments().iter().any(|c| note_cell(c) == at));
            if noted && edit {
                return Err(ras_i18n::trf!(
                    "{} にはメモがあります。スレッド形式のコメントは付けられません（メモを削除するには note の off）",
                    "{} has a note: it cannot take a threaded comment (`off` of note deletes the note)",
                    at.a1()
                ));
            }
            if noted {
                return Err(ras_i18n::trf!(
                    "{} にはメモがあります。スレッド形式のコメントは付けられません",
                    "{} has a note: it cannot take a threaded comment",
                    at.a1()
                ));
            }
        }
        let author = author
            .filter(|a| !a.is_empty())
            .map_or_else(default_author, str::to_string);
        let date = date
            .filter(|d| !d.is_empty())
            .map_or_else(now, str::to_string);
        t.apply(at, change, &author, &date)?;
        // The authors: those added.
        for p in &t.persons {
            if !self.file.persons().iter().any(|x| x.id == p.id) {
                self.file.persons_mut().push(FilePerson {
                    display_name: p.name.clone(),
                    id: p.id.clone(),
                    user_id: p.user_id.clone(),
                    provider_id: p.provider.clone(),
                });
            }
        }
        // The comments: those gone taken away, those changed written again with their
        // mentions, the new ones added.
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let list = ws.threaded_comments_mut();
        list.retain(|c| t.entries.iter().any(|e| e.id == c.id()));
        for e in &t.entries {
            match list.iter_mut().find(|c| c.id() == e.id) {
                Some(c) => {
                    if c.text() != e.text || c.mentions() != file_mentions(e) {
                        // (Its mentions were of the text it had.)
                        c.set_text(e.text.clone());
                        *c.mentions_mut() = file_mentions(e);
                    }
                    if c.done() != e.done {
                        c.set_done(e.done);
                    }
                }
                None => {
                    let mut c = ThreadedComment::default();
                    c.coordinate_mut().set_col_num(e.at.col + 1);
                    c.coordinate_mut().set_row_num(e.at.row + 1);
                    c.set_d_t(e.date.clone());
                    c.set_id(e.id.clone());
                    c.set_person_id(e.person.clone());
                    c.set_parent_id(e.parent.clone());
                    c.set_text(e.text.clone());
                    *c.mentions_mut() = file_mentions(e);
                    c.set_done(e.done);
                    list.push(c);
                }
            }
        }
        // The note beside the thread, for the versions of Excel without threads.
        match t.placeholder(at) {
            Some((author, text)) if edit => self.put_note(si, at, Some(&text), &author, true)?,
            None if edit => self.put_note(si, at, None, "", true)?,
            Some((author, text)) => {
                self.set_note(si, at, Some(&text), &author)?;
            }
            None => {
                let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
                ws.comments_mut()
                    .retain(|c| !(note_cell(c) == at && is_placeholder(c.author())));
            }
        }
        Ok(())
    }
}

fn file_mentions(e: &Entry) -> Vec<FileMention> {
    e.mentions
        .iter()
        .map(|m| FileMention {
            person_id: m.person.clone(),
            id: m.id.clone(),
            start_index: m.start,
            length: m.length,
        })
        .collect()
}

fn note_cell(c: &umya_spreadsheet::Comment) -> CellRef {
    CellRef::new(
        c.coordinate().row_num().saturating_sub(1),
        c.coordinate().col_num().saturating_sub(1),
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn threads_are_kept_in_the_saved_workbook() {
        let mut b = Book::new_book();
        let b2 = CellRef::new(1, 1);
        b.change_thread(
            0,
            b2,
            &Change::Add("first".into()),
            Some("田中"),
            Some("2026-12-06T01:00:00.00"),
        )
        .unwrap();
        b.change_thread(
            0,
            b2,
            &Change::Reply("a reply".into()),
            Some("Sato"),
            Some("2026-12-06T02:00:00.00"),
        )
        .unwrap();
        b.change_thread(0, b2, &Change::Resolve(true), None, None)
            .unwrap();
        // The note beside it is not one of the sheet's notes.
        assert!(b.notes_of(0).unwrap().is_empty());
        let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        let t = again.threads(0).unwrap();
        assert_eq!(t[0]["cell"], "B2");
        assert_eq!(t[0]["text"], "first");
        assert_eq!(t[0]["author"], "田中");
        assert_eq!(t[0]["date"], "2026-12-06T01:00:00.00");
        assert_eq!(t[0]["resolved"], json!(true));
        assert_eq!(t[0]["replies"][0]["text"], "a reply");
        assert_eq!(t[0]["replies"][0]["author"], "Sato");
        assert!(again.notes_of(0).unwrap().is_empty());
        // A note on a cell keeps a comment off it; a thread taken away takes its note with it.
        again
            .set_note(0, CellRef::new(3, 3), Some("a note"), "me")
            .unwrap();
        assert!(
            again
                .change_thread(0, CellRef::new(3, 3), &Change::Add("x".into()), None, None)
                .is_err()
        );
        again
            .change_thread(0, b2, &Change::Delete { reply: None }, None, None)
            .unwrap();
        let third = Book::open_bytes(&again.to_bytes().unwrap()).unwrap();
        assert_eq!(third.threads(0).unwrap(), json!([]));
        assert_eq!(third.notes_of(0).unwrap().len(), 1);
    }

    #[test]
    fn mentions_are_kept_in_the_saved_workbook() {
        let mut b = Book::new_book();
        let c3 = CellRef::new(2, 2);
        let said = crate::threads::Said {
            text: "@佐藤 花子 確認お願いします".into(),
            mentions: vec!["佐藤 花子".into()],
        };
        b.change_thread(0, c3, &Change::Add(said), Some("田中"), None)
            .unwrap();
        let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        let t = again.threads(0).unwrap();
        assert_eq!(
            t[0]["mentions"],
            json!([{ "name": "佐藤 花子", "start": 0, "length": 6 }])
        );
        // A reply leaves the comment's mentions as they are.
        again
            .change_thread(
                0,
                c3,
                &Change::Reply("了解".into()),
                Some("佐藤 花子"),
                None,
            )
            .unwrap();
        let third = Book::open_bytes(&again.to_bytes().unwrap()).unwrap();
        let t = third.threads(0).unwrap();
        assert_eq!(t[0]["mentions"][0]["name"], "佐藤 花子");
        assert_eq!(t[0]["replies"][0]["mentions"], json!([]));
        // (The person mentioned is one of the authors, as the one who replied.)
        assert_eq!(third.threads_of(0).persons.len(), 2);
    }
}
