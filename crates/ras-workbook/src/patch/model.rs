//! Edits of a workbook made on umya-spreadsheet's model ([`Book`]) and written by it, instead of
//! on the bytes of the file: the edits of the cells, of the rows and the columns, that the
//! stand-in makes itself (`run`), as `ras book edit` makes them. What the stand-in does not
//! make itself is still made on the file (`apply`).

use super::{Op, OutlineChange, Result, colour, run, sheet_index};
use crate::book::Book;

/// Whether the edit `op` is made on the model ([`edit_book`]).
pub fn on_model(op: &Op) -> bool {
    match op {
        Op::Outline { change, .. } => !matches!(change, OutlineChange::Summary { .. }),
        // (A cell style is added to the styles of the file.)
        Op::Format { set, .. } => !set.iter().any(|(k, _)| k == "style"),
        // (Not a table's filter, nor one by a color: the file is given a format for it.)
        Op::FilterBy { table, show, .. } => {
            use crate::book::FilterCriterion as F;
            table.is_none()
                && !matches!(
                    show,
                    Some(F::FillColor(_) | F::FontColor(_) | F::Icon { .. })
                )
        }
        Op::Filter { .. } => true,
        op => {
            op.cells_only()
                || matches!(
                    op,
                    Op::Insert { .. }
                        | Op::Delete { .. }
                        | Op::Sort { .. }
                        | Op::RemoveDuplicates { .. }
                        | Op::TextToColumns { .. }
                        | Op::StandardWidth { .. }
                        | Op::Group { .. }
                        | Op::TabColor { .. }
                        | Op::SheetVisible { .. }
                        | Op::MoveSheet { .. }
                        | Op::PrintArea { .. }
                )
        }
    }
}

/// Makes the edits `ops` (each [`on_model`]) on `book`, in order: none is made on the file. An
/// input rule (`validate`) is checked against the rules the workbook has.
pub fn edit_book(book: &mut Book, ops: &[Op]) -> Result<()> {
    let (mut written, mut moved) = (Vec::new(), None);
    for op in ops {
        if !on_model(op) {
            return Err(ras_i18n::tr!(
                "この編集はブックのモデルでは行えません",
                "This edit cannot be made on the workbook's model"
            )
            .to_string());
        }
        if let Op::Validate { sheet, range } = op {
            let si = sheet_index(book, sheet)?;
            let rules = book.validation_rules(si);
            if let Some(message) = book.refused(si, &rules, *range) {
                return Err(message);
            }
            continue;
        }
        match op {
            Op::TabColor { sheet, color } => {
                let si = sheet_index(book, sheet)?;
                let color = color.as_deref().map(colour).transpose()?;
                book.set_tab_color(si, color);
            }
            Op::SheetVisible { sheet, visible } => {
                let si = sheet_index(book, sheet)?;
                book.set_visible(si, if *visible { -1 } else { 0 })?;
            }
            Op::MoveSheet { sheet, before } => {
                let from = sheet_index(book, sheet)?;
                // (Before the sheet `before`: where it is once this one is taken out.)
                let to = match before {
                    Some(b) => {
                        let b = sheet_index(book, b)?;
                        if from < b { b - 1 } else { b }
                    }
                    None => book.sheet_count() - 1,
                };
                book.move_sheet(from, to)?;
            }
            Op::PrintArea { sheet, areas } => {
                let si = sheet_index(book, sheet)?;
                let address: Vec<String> = areas.iter().map(|r| r.to_string()).collect();
                book.set_print_area(si, &address.join(","))?;
            }
            op => run(book, op, &mut written, &mut moved)?,
        }
    }
    Ok(())
}

/// The workbook file `bytes` with the edits `ops` (each [`on_model`]) made on its model, and
/// written by it (with the values the file has: what the edits do not change is not
/// calculated again).
pub fn apply_on_model(bytes: &[u8], ops: &[Op]) -> Result<Vec<u8>> {
    let mut book = Book::open_bytes_as(bytes, false)?;
    edit_book(&mut book, ops)?;
    book.to_bytes()
}
