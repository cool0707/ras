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

/// The text of a note as Excel writes a new one: one run in the note font (MS P ゴシック 9pt
/// in a Japanese workbook, Tahoma 9pt in another), of the note's color. (Its name without a
/// scheme: `Font::set_name` would give it `scheme="none"`.)
fn note_rich_text(text: &str, japanese: bool) -> umya_spreadsheet::RichText {
    let mut font = umya_spreadsheet::Font::default();
    font.set_size(9.0);
    let mut color = umya_spreadsheet::Color::default();
    color.set_indexed(81);
    font.set_color(color);
    if japanese {
        font.font_name_mut().set_val("MS P ゴシック");
        font.set_family(3);
        font.set_charset(128);
    } else {
        font.font_name_mut().set_val("Tahoma");
        font.set_family(2);
    }
    let mut run = umya_spreadsheet::TextElement::default();
    run.set_text(text);
    run.set_run_properties(font);
    let mut rich = umya_spreadsheet::RichText::default();
    rich.add_rich_text_elements(run);
    rich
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
        let ws = sheet_mut(self, si)?;
        let list = ws.comments_mut();
        let found = list.iter().position(|c| note_at(c) == at);
        match (text, found) {
            (None, None) => Ok(false),
            (None, Some(i)) => {
                list.remove(i);
                Ok(true)
            }
            (Some(t), Some(i)) => {
                let c = &mut list[i];
                c.text_mut().remove_rich_text();
                c.set_text_string(t);
                Ok(true)
            }
            (Some(t), None) => {
                let mut c = Comment::default();
                c.new_comment((at.col + 1, at.row + 1));
                c.set_author(author);
                c.set_text_string(t);
                list.push(c);
                Ok(false)
            }
        }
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
        let font = self.metrics();
        let japanese = !self.default_font().0.is_ascii();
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
        let found = ws.comments().iter().position(|c| note_at(c) == at);
        let Some(text) = text else {
            if let Some(i) = found {
                ws.comments_mut().remove(i);
            }
            return Ok(());
        };
        let rich = note_rich_text(&text.replace("\r\n", "\n"), japanese);
        if let Some(i) = found {
            ws.comments_mut()[i].text_mut().set_rich_text(rich);
            return Ok(());
        }
        let sizes = umya_spreadsheet::drawingml::sizes::Sizes::of(ws, font);
        let mut c = Comment::default();
        c.new_comment((at.col + 1, at.row + 1));
        c.set_author(author);
        c.text_mut().set_rich_text(rich);
        // 128 × 79 pixels, 15 pixels into the next column and into the row above (2 into the
        // first row), anchored to the cells under it.
        let left = sizes.x(at.col + 1) + 15.0;
        let top = if at.row == 0 {
            2.0
        } else {
            sizes.y(at.row - 1) + 15.0
        };
        let (c1, dx1, r1, dy1) = sizes.marker(left, top);
        let (c2, dx2, r2, dy2) = sizes.marker(left + 128.0, top + 79.0);
        let shape = c.shape_mut();
        shape.set_style(format!(
            "position:absolute;margin-left:{}pt;margin-top:{}pt;width:96pt;height:59.25pt;z-index:1;visibility:hidden",
            left * 0.75,
            top * 0.75
        ));
        shape.set_stroke_color("none [81]");
        let anchor = shape.client_data_mut().anchor_mut();
        anchor.set_left_column(c1);
        anchor.set_left_offset(dx1.round() as u32);
        anchor.set_top_row(r1);
        anchor.set_top_offset(dy1.round() as u32);
        anchor.set_right_column(c2);
        anchor.set_right_offset(dx2.round() as u32);
        anchor.set_bottom_row(r2);
        anchor.set_bottom_offset(dy2.round() as u32);
        ws.comments_mut().push(c);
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
