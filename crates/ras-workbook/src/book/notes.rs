//! The notes of the cells (Excel's "メモ", the comments of VBA): `Range.AddComment`,
//! `Range.Comment`, `Comment` and `Worksheet.Comments` of the stand-in. They are kept where the
//! file keeps them (umya-spreadsheet's comments of the sheet, written as `comments1.xml` with
//! the boxes of a VML drawing), so they are saved with the workbook and `ras book view` /
//! `ras book dump` show them.

use umya_spreadsheet::{Comment, Worksheet};

use super::*;

/// A note of a cell, as `Comment` shows it.
#[derive(Clone, Debug, PartialEq)]
pub struct NoteInfo {
    pub at: CellRef,
    pub text: String,
    pub author: String,
    /// Always shown (`Comment.Visible`), not only while the mouse is on the cell.
    pub visible: bool,
}

fn note_text(c: &Comment) -> String {
    let t = c.text();
    t.text()
        .map(|t| t.value().to_string())
        .or_else(|| t.rich_text().map(|r| r.text().into_owned()))
        .unwrap_or_default()
}

fn note_at(c: &Comment) -> CellRef {
    CellRef::new(
        c.coordinate().row_num().saturating_sub(1),
        c.coordinate().col_num().saturating_sub(1),
    )
}

/// Whether the box of a note is shown (its VML style has `visibility:visible`).
fn shown(c: &Comment) -> bool {
    c.shape()
        .style()
        .split(';')
        .any(|p| p.trim().eq_ignore_ascii_case("visibility:visible"))
}

fn sheet_mut(book: &mut Book, si: usize) -> Result<&mut Worksheet> {
    book.check_sheet(si)?;
    book.file
        .sheet_mut(si)
        .map_err(|_| ras_i18n::tr!("シートがありません", "No such sheet").into())
}

impl Book {
    /// The notes of the cells of sheet `si`, by rows (as `Worksheet.Comments` lists them).
    pub fn notes_of(&self, si: usize) -> Result<Vec<NoteInfo>> {
        self.check_sheet(si)?;
        let Ok(ws) = self.file.sheet(si) else {
            return Ok(Vec::new());
        };
        // (The note Excel keeps beside a threaded comment is the comment's, not a note.)
        let mut out: Vec<NoteInfo> = ws
            .comments()
            .iter()
            .filter(|c| !crate::threads::is_placeholder(c.author()))
            .map(|c| NoteInfo {
                at: note_at(c),
                text: note_text(c),
                author: c.author().to_string(),
                visible: shown(c),
            })
            .collect();
        out.sort_by_key(|n| (n.at.row, n.at.col));
        Ok(out)
    }

    /// Gives the cell `at` of sheet `si` the note `text` by `author` (in place of the text of the
    /// one it has: its author and box stay); None takes its note away. Returns whether the cell
    /// had a note.
    pub fn set_note(
        &mut self,
        si: usize,
        at: CellRef,
        text: Option<&str>,
        author: &str,
    ) -> Result<bool> {
        let (font, japanese) = (self.metrics(), self.japanese_notes());
        let block = self.file.new_vml_block();
        let ws = sheet_mut(self, si)?;
        Ok(ws.put_note(
            (at.col + 1, at.row + 1),
            text,
            author,
            font,
            japanese,
            block,
        ))
    }

    /// Whether the notes are in the note font of Japanese Excel (ＭＳ Ｐゴシック 9pt; else Tahoma
    /// 9pt): the default font is not of ASCII.
    fn japanese_notes(&self) -> bool {
        !self.default_font().0.is_ascii()
    }

    /// The note of the cell `at` of sheet `si` as an edit of the file (`ras book edit`'s
    /// `note`) leaves it: the text `text` in place of the one it has (in the note font of the
    /// workbook's Excel: MS P ゴシック 9pt for a Japanese one, else Tahoma), or a new note by
    /// `author` in a box as Excel's 新しいメモ draws one; None takes it away. Refused on a cell
    /// with a threaded comment.
    pub(crate) fn edit_note(
        &mut self,
        si: usize,
        at: CellRef,
        text: Option<&str>,
        author: &str,
    ) -> Result<()> {
        self.put_note(si, at, text, author, false)
    }

    /// [`Book::edit_note`]; `threaded`: the note kept beside the threaded comment of the cell.
    pub(crate) fn put_note(
        &mut self,
        si: usize,
        at: CellRef,
        text: Option<&str>,
        author: &str,
        threaded: bool,
    ) -> Result<()> {
        let (font, japanese) = (self.metrics(), self.japanese_notes());
        let block = self.file.new_vml_block();
        let ws = sheet_mut(self, si)?;
        let a1 = at.a1();
        if !threaded
            && ws.threaded_comments().iter().any(|t| {
                t.coordinate().col_num() == at.col + 1 && t.coordinate().row_num() == at.row + 1
            })
        {
            return Err(ras_i18n::trf!(
                "{a1} にはスレッド形式のコメントがあります（comment で編集します。メモは付けられません）",
                "{a1} has a threaded comment (edited with comment; it cannot take a note)"
            ));
        }
        ws.put_note(
            (at.col + 1, at.row + 1),
            text,
            author,
            font,
            japanese,
            block,
        );
        Ok(())
    }

    /// Shows the note of the cell `at` always, or only while the mouse is on the cell
    /// (`Comment.Visible`). False when the cell has no note.
    pub fn show_note(&mut self, si: usize, at: CellRef, visible: bool) -> Result<bool> {
        let ws = sheet_mut(self, si)?;
        let Some(c) = ws.comments_mut().iter_mut().find(|c| note_at(c) == at) else {
            return Ok(false);
        };
        let style: Vec<String> = c
            .shape()
            .style()
            .split(';')
            .filter(|p| {
                !p.trim().is_empty() && !p.trim().to_ascii_lowercase().starts_with("visibility:")
            })
            .map(str::to_string)
            .chain(std::iter::once(format!(
                "visibility:{}",
                if visible { "visible" } else { "hidden" }
            )))
            .collect();
        c.shape_mut().set_style(style.join(";"));
        Ok(true)
    }
}
