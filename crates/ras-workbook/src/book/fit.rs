//! `Range.AutoFit` without a browser: rows as tall as their text, columns as wide. The fonts are
//! not at hand, so their sizes are estimated from their names (the grid measures them in the
//! browser and gives the rows it fits to the `fit` edit).

use std::collections::BTreeSet;

use gridcraft_core::{CellRef, RangeRef, Value};
use umya_spreadsheet::Style;

use super::format::{width_of_px, width_px};
use super::{Book, Result};

/// The tallest row Excel fits (409.5 pt), in pixels.
const MAX_ROW_PX: f64 = 546.0;
/// The padding of a cell and its gridline, as the grid adds it to a column it fits.
const FIT_PADDING: f64 = 8.0;
/// The margin wrapped text leaves in a cell.
const WRAP_PADDING: f64 = 3.0;

/// The sizes of a font, for its size (em) and by its name: the height of a line (its ascent
/// and descent), the width of a half-width character (an average of letters and digits) and of
/// a full-width one. Taken from what Japanese Excel 2021 fits (2026-12-06): 游ゴシック 11 fits a
/// row of 25 px, Calibri 20 of 35, Meiryo UI 20 of 38; fonts without Japanese characters draw
/// them in 游ゴシック.
fn metrics(name: &str) -> (f64, f64, f64) {
    let n = name.to_lowercase();
    let ms = n.starts_with("ms ") || n.starts_with("ｍｓ");
    if n.contains("meiryo ui") || n.contains("メイリオ ui") {
        (1.33, 0.5, 1.0)
    } else if n.contains("meiryo") || n.contains("メイリオ") {
        (1.53, 0.6, 1.0)
    } else if n.contains('游') || n.starts_with("yu ") {
        (1.53, 0.6, 1.1)
    } else if ms && (n.contains('p') || n.contains('ｐ')) {
        (1.07, 0.565, 0.96)
    } else if ms {
        (1.07, 0.59, 0.96)
    } else if n.starts_with("calibri") {
        (1.22, 0.52, 1.15)
    } else if n.starts_with("arial") {
        (1.16, 0.57, 1.1)
    } else if n.starts_with("times") {
        (1.2, 0.535, 1.1)
    } else {
        (1.2, 0.57, 1.1)
    }
}

/// Whether a character takes the width of the font's size (East Asian wide and full-width).
fn wide(c: char) -> bool {
    matches!(c as u32,
        0x1100..=0x115F
        | 0x2E80..=0x303E
        | 0x3041..=0x33FF
        | 0x3400..=0x4DBF
        | 0x4E00..=0x9FFF
        | 0xA000..=0xA4CF
        | 0xAC00..=0xD7A3
        | 0xF900..=0xFAFF
        | 0xFE30..=0xFE4F
        | 0xFF00..=0xFF60
        | 0xFFE0..=0xFFE6
        | 0x20000..=0x3FFFD)
}

/// The font of a cell: its name, size in points and boldness (the workbook's font when the cell
/// has none of its own).
struct Font {
    name: String,
    pt: f64,
    bold: bool,
}

impl Font {
    /// The height a row is fit to for a line of this font (px): its ascent and descent at its
    /// size in whole pixels, and 2 px.
    fn line_px(&self) -> f64 {
        ((self.pt * 96.0 / 72.0).round() * metrics(&self.name).0).round() + 2.0
    }

    /// The width of `text` in this font (px).
    fn text_px(&self, text: &str) -> f64 {
        let em = self.pt * 96.0 / 72.0;
        let (_, half, full) = metrics(&self.name);
        let w: f64 = text
            .chars()
            .map(|c| em * if wide(c) { full } else { half })
            .sum();
        if self.bold { w * 1.05 } else { w }
    }
}

/// The size of the text of a shape in points, as Excel sizes the shape to it
/// (テキストに合わせて図形のサイズを調整する; `TextFrame2.AutoSize`), estimated from its fonts
/// (`font` for the letters, 游ゴシック for Japanese) and size: as wide as its widest line, unless
/// wrapped in `wrap` points (then lines broken where they reach it), and as tall as its lines:
/// at 11 points, 13.56 points a line of letters, 18.61 one with Japanese (as Excel 2021 sizes a
/// shape to its text, in Calibri and 游ゴシック).
pub fn text_box_size(text: &str, font: &str, size: f64, wrap: Option<f64>) -> (f64, f64) {
    let size = if size > 0.0 { size } else { 11.0 };
    let (_, half, full) = metrics(font);
    let width = |line: &str| -> f64 {
        line.chars()
            .map(|c| size * if wide(c) { full } else { half })
            .sum()
    };
    let paragraphs: Vec<&str> = text.split(['\n', '\r']).collect();
    let widest = paragraphs.iter().map(|p| width(p)).fold(0.0, f64::max);
    let lines: f64 = match wrap {
        Some(room) if room > 0.0 => paragraphs
            .iter()
            .map(|p| (width(p) / room).ceil().max(1.0))
            .sum(),
        _ => paragraphs.len() as f64,
    };
    (widest, lines * size * 13.56 / 11.0)
}

impl Book {
    /// The rows (`columns`: the columns) of `r` fit to what the cells of `r` show, as
    /// `Range.AutoFit` does: a row as tall as its tallest font (times the lines of wrapped text),
    /// a column as wide as its widest text. Merged cells are left out and hidden lines left as
    /// they are; a column without text keeps its width. A row is no lower than the font of its
    /// other cells (the row's, or the workbook's), and loses the height it was given
    /// (customHeight), as in Excel 2021.
    pub fn auto_fit(&mut self, si: usize, r: RangeRef, columns: bool) -> Result<()> {
        self.check_sheet(si)?;
        self.flush();
        let default = self.default_font();
        let default_px = {
            let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
            let h = ws.sheet_format_properties().default_row_height();
            if h > 0.0 {
                (h * 96.0 / 72.0).round()
            } else {
                25.0
            }
        };
        let font_of = |style: &Style| -> Font {
            let f = style.font();
            Font {
                name: f
                    .map(|f| f.name().to_string())
                    .filter(|n| !n.is_empty())
                    .unwrap_or_else(|| default.0.clone()),
                pt: f
                    .map(|f| f.size())
                    .filter(|s| *s > 0.0)
                    .unwrap_or(default.1),
                bold: f.is_some_and(|f| f.bold()),
            }
        };
        let line_px = |f: &Font| {
            if f.name == default.0 && f.pt == default.1 {
                default_px
            } else {
                f.line_px()
            }
        };
        // The cells of `r`: those stored in the file (formatted ones too) and those with values.
        let mut cells: BTreeSet<(u32, u32)> = BTreeSet::new();
        if let Ok(ws) = self.file.sheet(si) {
            for c in ws.cells() {
                let at = super::at_of(c);
                if r.contains(at) {
                    cells.insert((at.row, at.col));
                }
            }
        }
        let merges: Vec<RangeRef> = match self.model.sheet(si) {
            Some(sh) => {
                for (at, _) in sh.cells.iter() {
                    if r.contains(at) {
                        cells.insert((at.row, at.col));
                    }
                }
                sh.merges.clone()
            }
            None => Vec::new(),
        };
        let lo = if columns { r.start.col } else { r.start.row };
        let hi = if columns { r.end.col } else { r.end.row };
        let hidden: BTreeSet<u32> = {
            let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
            if columns {
                ws.column_dimensions()
                    .iter()
                    .filter(|c| c.hidden())
                    .map(|c| c.col_num() - 1)
                    .collect()
            } else {
                ws.row_dimensions()
                    .iter()
                    .filter(|x| x.hidden())
                    .map(|x| x.row_num() - 1)
                    .collect()
            }
        };
        // The size each line gets (px).
        let mut fits: std::collections::BTreeMap<u32, f64> = std::collections::BTreeMap::new();
        for (row, col) in cells {
            let at = CellRef::new(row, col);
            let line = if columns { col } else { row };
            if hidden.contains(&line) || merges.iter().any(|m| m.contains(at)) {
                continue;
            }
            let style = self.style_at(si, at);
            let font = font_of(&style);
            let value = self.value(si, at);
            let text = if matches!(value, Value::Empty) {
                String::new()
            } else {
                self.text(si, at, &value)
            };
            let wrap = style.alignment().is_some_and(|a| a.wrap_text());
            let px = if columns {
                if text.is_empty() {
                    continue;
                }
                let widest = text
                    .split('\n')
                    .map(|l| font.text_px(l))
                    .fold(0.0, f64::max);
                widest.ceil() + FIT_PADDING
            } else {
                let lines = if wrap && !text.is_empty() {
                    let room = (self.column_px(si, col) - WRAP_PADDING).max(1.0);
                    text.split('\n')
                        .map(|l| (font.text_px(l) / room).ceil().max(1.0))
                        .sum::<f64>()
                } else {
                    1.0
                };
                lines * line_px(&font)
            };
            let best = fits.entry(line).or_insert(0.0);
            *best = best.max(px);
        }
        if columns {
            for (col, px) in fits {
                let chars = width_of_px(px).min(255.0);
                self.set_format(
                    si,
                    RangeRef::new(CellRef::new(0, col), CellRef::new(0, col)),
                    "columnwidth",
                    &super::Val::Num(chars),
                )?;
            }
        } else {
            // The rows of `r` the file stores (of whole columns, those with no cells too).
            let stored: Vec<u32> = self
                .file
                .sheet(si)
                .map_err(|e| e.to_string())?
                .row_dimensions()
                .iter()
                .map(|x| x.row_num() - 1)
                .filter(|row| (lo..=hi).contains(row) && !hidden.contains(row))
                .collect();
            for row in stored {
                fits.entry(row).or_insert(0.0);
            }
            let plain = Style::default();
            for (row, px) in fits {
                // The other cells of the row count with their font (the row's, or the
                // workbook's), as in Excel: a small font alone does not make a row lower.
                let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
                let base = match ws.row_dimension(row + 1).map(|d| d.style()) {
                    Some(style) if *style != plain => line_px(&font_of(style)),
                    _ => default_px,
                };
                ws.row_dimension_mut(row + 1)
                    .set_height(px.max(base).min(MAX_ROW_PX) * 0.75)
                    .set_custom_height(false);
            }
        }
        Ok(())
    }

    /// The width of a column in pixels at 100%.
    fn column_px(&self, si: usize, col: u32) -> f64 {
        let Ok(ws) = self.file.sheet(si) else {
            return 72.0;
        };
        let chars = ws
            .column_dimension_by_number(col + 1)
            .map(|c| c.width())
            .filter(|w| *w > 0.0)
            .or(Some(ws.sheet_format_properties().default_column_width()).filter(|w| *w > 0.0));
        chars.map_or(72.0, width_px)
    }
}
