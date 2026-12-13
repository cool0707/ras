//! The pages a sheet is printed on, as the page break preview (表示 > 改ページ プレビュー)
//! shows them: the areas printed (the print area, else from A1 to the last cell used), and in
//! each the rows and columns a new page starts at — after the page breaks set by hand, where
//! the paper (its size, orientation and margins, at the scale or fitted to the pages asked) is
//! full.
//!
//! Excel lays the pages out with the printer's measure of the workbook's Normal font: a column
//! prints wider or narrower than the screen shows it by as much as the font's digits are wider
//! on paper than in the screen's pixels, a row by as much as its lines are taller (`RATIOS`:
//! measured on Excel 2021 with `VPageBreaks` / `HPageBreaks`, the margin moved until a column or
//! row no longer fits, against widths of 0.5 to 40 characters and heights of 6 to 75 points:
//! ＭＳ Ｐゴシック 11 prints a column 0.922 times as wide, a row 0.908 times as tall; 游ゴシック
//! 11, 1.022 and 0.986). Each column takes a whole number of the printer's dots (600 to the
//! inch), and so does a row but in ＭＳ fonts: with that, the pages and the scales Excel chooses when
//! a break is moved come out the same at 100% and at smaller scales. The breaks worked out here
//! use those measures: near the edge of a page they can be a row or column off (Excel's rows
//! print a little taller or shorter by the scale, and with another printer its breaks move too).

use gridcraft_core::{CellRef, RangeRef};
use serde_json::{Value as Json, json};
use umya_spreadsheet::structs::OrientationValues;

use super::Book;
use super::view::Sizes;

/// The width × height of a paper (`paperSize`) in points; A4 for the others (and none).
pub(crate) fn paper(size: u32) -> (f64, f64) {
    let mm = |w: f64, h: f64| (w * 72.0 / 25.4, h * 72.0 / 25.4);
    match size {
        1 => (612.0, 792.0),
        3 => (792.0, 1224.0),
        4 => (1224.0, 792.0),
        5 => (612.0, 1008.0),
        6 => (396.0, 612.0),
        7 => (522.0, 756.0),
        8 => mm(297.0, 420.0),
        11 => mm(148.0, 210.0),
        12 => mm(257.0, 364.0),
        13 => mm(182.0, 257.0),
        43 => mm(100.0, 148.0),
        70 => mm(105.0, 148.0),
        _ => mm(210.0, 297.0),
    }
}

/// How much wider a column prints, and a row taller, than the screen shows them, by the
/// workbook's Normal font (the start of its name): (columns, rows). Others: [`drawn_as_ms`].
const RATIOS: [(&str, f64, f64); 11] = [
    ("ＭＳ", 0.922, 0.908),
    ("MS ", 0.922, 0.908),
    ("游ゴシック", 1.022, 0.986),
    ("Yu Gothic", 1.022, 0.986),
    ("游明朝", 1.002, 1.033),
    ("Yu Mincho", 1.002, 1.033),
    // (Of a grid of 8 pixels to a digit: Excel's digits of メイリオ are 9, of Calibri 7, and these
    // are 1.0145 and 1.076 of Excel's widths. `print_ratios` scales them to the font's digits.)
    ("Meiryo UI", 1.141, 0.995),
    ("メイリオ", 1.141, 0.969),
    ("Meiryo", 1.141, 0.969),
    ("Calibri", 0.945, 0.968),
    ("Arial", 1.022, 0.96),
];

/// Whether a workbook in `font` prints as one in ＭＳ ゴシック: an ＭＳ font, or one of another
/// Japanese name that is not in `RATIOS` (a font the computer does not have: Excel draws it in
/// ＭＳ ゴシック, as with ＪＳゴシック; the others as 游ゴシック).
fn drawn_as_ms(font: &str) -> bool {
    let known = |starts: &[&str]| starts.iter().any(|start| font.starts_with(start));
    known(&["ＭＳ", "MS "])
        || (!font.is_ascii() && !RATIOS.iter().any(|(start, _, _)| font.starts_with(start)))
}

/// Whether the rows of a workbook in `font` are laid out in whole dots, as the columns are:
/// those of ＭＳ fonts (and those drawn in them) print as tall as they measure, as Excel 2021
/// lays them out; the others (游ゴシック) in whole dots.
fn rows_in_dots(font: &str) -> bool {
    !drawn_as_ms(font)
}

/// `RATIOS` of a font of `size` points whose digits are `digit` pixels wide on the screen (the
/// table's are of a grid of 8 pixels to a digit); the columns' worked out of the width of its
/// digits when it is known ([`font_digit`]).
fn print_ratios(font: &str, size: f64, digit: f64) -> (f64, f64) {
    let (c, r) = RATIOS
        .iter()
        .find(|(start, _, _)| font.starts_with(start))
        .map(|(_, c, r)| (*c, *r))
        .unwrap_or(if drawn_as_ms(font) {
            (0.922, 0.908)
        } else {
            (1.022, 0.986)
        });
    (
        font_digit(font).map_or(c * 8.0 / digit, |em| column_ratio(em, size, digit)),
        r,
    )
}

/// How much wider a column prints than the screen shows it, for a font whose widest digit is
/// `em` wide, at `size` points: the digit in whole dots of the printer over the `digit` pixels it
/// takes on the screen (the default font's: `FontMetrics`), and Excel's padding with it (0.25%:
/// with it, ＭＳ Ｐゴシック gives 0.922, 游ゴシック 1.022, 游明朝 1.002, メイリオ 1.015, Arial
/// 1.022, as Excel 2021 prints them).
fn column_ratio(em: f64, size: f64, digit: f64) -> f64 {
    (em * size * DOTS).ceil() / DOTS / (digit * 0.75) * 1.0025
}

/// The widths of the widest digit of fonts (in em), as the page measures them in the browser
/// that draws them (a font the computer does not have: of the font drawn in its place, as Excel
/// does), given by the host ([`set_font_digits`], or `RAS_FONT_DIGITS`: `{"name": em}`).
static FONT_DIGITS: std::sync::Mutex<Option<std::collections::HashMap<String, f64>>> =
    std::sync::Mutex::new(None);

/// Keeps the widths of the digits of fonts the page measured (`{name: em}`), for the pages
/// worked out from then on: the columns print as wide as they take.
pub fn set_font_digits(digits: &std::collections::HashMap<String, f64>) {
    let mut kept = FONT_DIGITS.lock().unwrap_or_else(|e| e.into_inner());
    let map = kept.get_or_insert_with(Default::default);
    for (name, em) in digits {
        if em.is_finite() && *em > 0.0 {
            map.insert(name.clone(), *em);
        }
    }
}

/// The width of the widest digit of `font` (em), when the page measured it.
pub fn font_digit(font: &str) -> Option<f64> {
    if let Some(em) = FONT_DIGITS
        .lock()
        .ok()
        .and_then(|k| k.as_ref().and_then(|m| m.get(font).copied()))
    {
        return Some(em);
    }
    let env = std::env::var("RAS_FONT_DIGITS").ok()?;
    let map: std::collections::HashMap<String, f64> = serde_json::from_str(&env).ok()?;
    map.get(font)
        .copied()
        .filter(|em| em.is_finite() && *em > 0.0)
}

/// The dots of the printer in a point: Excel lays the columns out in whole dots (at 600 to the
/// inch this gives the pages and the scales Excel 2021 chooses, at 100% and smaller).
const DOTS: f64 = 600.0 / 72.0;

/// The starts of the pages after the first along `lines` (from `first` to `last`), each
/// `size` long at 100% and printed at `scale`, on pages `room` long; `manual`: where a page
/// starts by hand; `titles`: the lines repeated (印刷タイトル) on the pages that start after
/// them, which take their room; `whole`: each line in whole dots (the columns).
#[allow(clippy::too_many_arguments)]
fn starts(
    first: u32,
    last: u32,
    size: impl Fn(u32) -> f64,
    room: f64,
    scale: f64,
    manual: &[u32],
    titles: Option<(u32, u32)>,
    whole: bool,
) -> Vec<u32> {
    let dots = |i: u32| {
        let d = size(i) * scale * DOTS;
        if whole { d.round() } else { d }
    };
    let room = room * DOTS;
    let repeated: f64 = titles.map_or(0.0, |(a, b)| (a..=b).map(dots).sum());
    let room_from = |start: u32| match titles {
        // (At least a line fits under the titles.)
        Some((_, end)) if start > end => (room - repeated).max(0.0),
        _ => room,
    };
    let mut out = Vec::new();
    let mut used = 0.0;
    let mut room_now = room_from(first);
    for i in first..=last {
        let s = dots(i);
        if i > first && (manual.contains(&i) || (used > 0.0 && used + s > room_now + 0.01)) {
            out.push(i);
            used = 0.0;
            room_now = room_from(i);
        }
        used += s;
    }
    out
}

/// How a sheet is laid out on its pages: what the breaks are worked out from.
struct Layout {
    /// The areas printed (the print area, else from A1 to the last cell used).
    areas: Vec<RangeRef>,
    /// The points of the paper inside its margins: across and down.
    room: (f64, f64),
    /// What the cells are printed at (1 for 100%), by the scale or the pages fitted to.
    scale: f64,
    /// The pages across and down the sheet is fitted to (0: as many as it takes), when it is.
    fit: Option<(u32, u32)>,
    /// Where a page starts by hand, of those the layout keeps: fitted to a number of pages
    /// down (across), Excel leaves out the breaks of the rows (columns) set by hand.
    manual_rows: Vec<u32>,
    manual_cols: Vec<u32>,
    title_rows: Option<(u32, u32)>,
    title_cols: Option<(u32, u32)>,
    across: bool,
    /// How much wider (taller) the columns (rows) print than the screen shows them.
    ratio: (f64, f64),
    /// Whether the rows take whole dots ([`rows_in_dots`]).
    whole_rows: bool,
}

/// What moving a page break does (`Book::plan_break_move`): the breaks set by hand taken away,
/// the one put in, and the scale (percent) the sheet is printed at from then on.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct BreakMove {
    pub columns: bool,
    pub remove: Vec<u32>,
    pub add: Vec<u32>,
    pub scale: Option<u32>,
}

/// The printed width of column `c` (height of row `r`) in points at 100% (`ratio`:
/// `print_ratios`).
fn printed(sizes: &Sizes, ratio: (f64, f64), columns: bool, i: u32) -> f64 {
    if columns {
        sizes.w(i) * 0.75 * ratio.0
    } else {
        sizes.h(i) * 0.75 * ratio.1
    }
}

/// The largest scale (percent, 10 to 400) at which lines of the `sizes` (points at 100%) fit a
/// page `room` long, each a whole number of the printer's dots (80% for 49 rows of 18.75pt on
/// A4, 32% for 120, as Excel 2021 chooses).
fn fitting_scale(sizes: &[f64], room: f64) -> u32 {
    let total: f64 = sizes.iter().sum();
    if total <= 0.0 {
        return 100;
    }
    let mut p = ((room / total) * 100.0).floor().clamp(10.0, 400.0) as u32;
    while p > 10 {
        let k = f64::from(p) / 100.0;
        let dots: f64 = sizes.iter().map(|s| (s * k * DOTS).round()).sum();
        if dots <= room * DOTS {
            break;
        }
        p -= 1;
    }
    p
}

impl Book {
    fn layout(&self, si: usize, used: Option<RangeRef>, sizes: &Sizes) -> Option<Layout> {
        let ws = self.file.sheet(si).ok()?;
        let (font, size) = self.default_font();
        let ratio = print_ratios(&font, size, self.metrics().digit_width);
        let areas: Vec<RangeRef> = {
            let given: Vec<RangeRef> = self
                .print_area(si)
                .split(',')
                .filter_map(|a| RangeRef::parse(&a.replace('$', "")))
                .collect();
            if given.is_empty() {
                vec![RangeRef::new(CellRef::new(0, 0), used?.end)]
            } else {
                given
            }
        };
        let setup = ws.page_setup();
        let margins = ws.page_margins();
        let inch = |has: bool, v: f64, default: f64| if has { v * 72.0 } else { default * 72.0 };
        let (mut pw, mut ph) = paper(setup.paper_size());
        if matches!(setup.orientation(), OrientationValues::Landscape) {
            std::mem::swap(&mut pw, &mut ph);
        }
        let room_w = (pw
            - inch(margins.has_left(), margins.left(), 0.7)
            - inch(margins.has_right(), margins.right(), 0.7))
        .max(72.0);
        let room_h = (ph
            - inch(margins.has_top(), margins.top(), 0.75)
            - inch(margins.has_bottom(), margins.bottom(), 0.75))
        .max(72.0);
        let manual = |list: &[umya_spreadsheet::structs::Break]| -> Vec<u32> {
            let mut v: Vec<u32> = list
                .iter()
                .filter(|b| b.manual_page_break())
                .map(|b| b.id())
                .collect();
            v.sort();
            v
        };
        let fit = setup.fit_to_page().then(|| {
            let pages = |has: bool, n: u32| if has { n } else { 1 };
            (
                pages(setup.has_fit_to_width(), setup.fit_to_width()),
                pages(setup.has_fit_to_height(), setup.fit_to_height()),
            )
        });
        let kept = |pages: u32, list: Vec<u32>| if pages > 0 { Vec::new() } else { list };
        let (wide, tall) = fit.unwrap_or((0, 0));
        let manual_rows = kept(tall, manual(ws.row_breaks().break_list()));
        let manual_cols = kept(wide, manual(ws.column_breaks().break_list()));
        let (title_rows, title_cols) = self.print_titles(si);
        // Fitted to pages one way, as many as it takes the other: the breaks set by hand that
        // way stay, and what comes before each of them (with the titles repeated on it) is made
        // to fit on a page, as Excel does it (no break of its own before one set by hand).
        let pieces = |first: u32,
                      last: u32,
                      manual: &[u32],
                      titles: Option<(u32, u32)>,
                      columns: bool|
         -> Vec<f64> {
            let size = |i: u32| printed(sizes, ratio, columns, i);
            let mut starts: Vec<u32> = vec![first];
            starts.extend(manual.iter().copied().filter(|m| *m > first && *m <= last));
            starts
                .iter()
                .enumerate()
                .filter(|(i, _)| i + 1 < starts.len())
                .map(|(i, &from)| {
                    let to = starts[i + 1] - 1;
                    let repeated: f64 = titles
                        .filter(|(_, end)| from > *end)
                        .map_or(0.0, |(a, b)| (a..=b).map(size).sum());
                    (from..=to).map(size).sum::<f64>() + repeated
                })
                .collect()
        };
        let scale = if fit.is_some() {
            let mut s: f64 = 1.0;
            for a in &areas {
                if wide == 0 {
                    for w in pieces(a.start.col, a.end.col, &manual_cols, title_cols, true) {
                        if w > 0.0 {
                            s = s.min(room_w / w);
                        }
                    }
                }
                if tall == 0 {
                    for h in pieces(a.start.row, a.end.row, &manual_rows, title_rows, false) {
                        if h > 0.0 {
                            s = s.min(room_h / h);
                        }
                    }
                }
                let w: f64 = (a.start.col..=a.end.col)
                    .map(|c| printed(sizes, ratio, true, c))
                    .sum();
                let h: f64 = (a.start.row..=a.end.row)
                    .map(|r| printed(sizes, ratio, false, r))
                    .sum();
                if wide > 0 && w > 0.0 {
                    s = s.min(room_w * f64::from(wide) / w);
                }
                if tall > 0 && h > 0.0 {
                    s = s.min(room_h * f64::from(tall) / h);
                }
            }
            ((s * 100.0).floor() / 100.0).clamp(0.1, 1.0)
        } else {
            match setup.scale() {
                s @ 10..=400 => f64::from(s) / 100.0,
                _ => 1.0,
            }
        };
        Some(Layout {
            areas,
            room: (room_w, room_h),
            scale,
            fit,
            manual_rows,
            manual_cols,
            title_rows,
            title_cols,
            across: setup.page_order() == "overThenDown",
            ratio,
            whole_rows: rows_in_dots(&font),
        })
    }

    /// The pages of the sheet `si` (`used`: the cells and objects it has), for the page break
    /// preview: `{ areas: [{ r1, c1, r2, c2, rows: [...], cols: [...] }], manualRows,
    /// manualCols, across, scale, printed: [columns, rows], room: [width, height], fit: [wide,
    /// tall] | null }` (rows and columns from 0; `rows` / `cols` where a page starts after the
    /// first; `across`: the pages are numbered across, then down; `scale`: what the cells are
    /// printed at, 1 for 100%; `printed`: how much wider and taller than on the screen they
    /// print; `room`: the points of the paper inside its margins; `fit`: the pages the sheet is
    /// fitted to, 0 for as many as it takes). None: nothing to print.
    pub(crate) fn pages(&self, si: usize, used: Option<RangeRef>, sizes: &Sizes) -> Option<Json> {
        let l = self.layout(si, used, sizes)?;
        let width = |c: u32| printed(sizes, l.ratio, true, c);
        let height = |r: u32| printed(sizes, l.ratio, false, r);
        let list: Vec<Json> = l
            .areas
            .iter()
            .map(|a| {
                json!({
                    "r1": a.start.row,
                    "c1": a.start.col,
                    "r2": a.end.row,
                    "c2": a.end.col,
                    "rows": starts(a.start.row, a.end.row, height, l.room.1, l.scale, &l.manual_rows, l.title_rows, l.whole_rows),
                    "cols": starts(a.start.col, a.end.col, width, l.room.0, l.scale, &l.manual_cols, l.title_cols, true),
                })
            })
            .collect();
        Some(json!({
            "areas": list,
            "manualRows": l.manual_rows,
            "manualCols": l.manual_cols,
            "across": l.across,
            "scale": l.scale,
            "printed": [l.ratio.0, l.ratio.1],
            // The width of the Normal font's digits the columns were worked out with (null: by
            // the table): the page measures it and gives it when it is another.
            "digit": font_digit(&self.default_font().0),
            "room": [l.room.0, l.room.1],
            "fit": l.fit.map(|(w, t)| json!([w, t])),
        }))
    }

    /// What moving the page break that starts a page at the row `from` (`columns`: at the
    /// column) to `to` does, as Excel 2021 does it when the break is dragged in the page break
    /// preview (`HPageBreak.Location`): the breaks set by hand from the one place to the other
    /// go, a break set by hand comes at `to` (none when that is where the area starts), and
    /// when the page before it then holds more than fits, the sheet is printed smaller (the
    /// title rows counted with it). `to` None: the break is dragged off the area
    /// (`DragOff`) — one set by hand goes; with one Excel worked out, everything from the page
    /// before it to the end of the area is scaled onto one page. Where the scale changes, the
    /// pages before stay as they are: their breaks become breaks set by hand.
    pub fn plan_break_move(
        &mut self,
        si: usize,
        columns: bool,
        from: u32,
        to: Option<u32>,
    ) -> super::Result<BreakMove> {
        self.check_sheet(si)?;
        let used = self.used_range(si);
        let sizes = self
            .sizes(si)
            .ok_or(ras_i18n::tr!("シートがありません", "No such sheet"))?;
        let none = || -> String {
            if columns {
                ras_i18n::trf!(
                    "列 {} から始まるページはありません（改ページがありません）",
                    "No page starts at column {} (there is no page break)",
                    gridcraft_core::addr::col_to_letters(from)
                )
            } else {
                ras_i18n::trf!(
                    "行 {} から始まるページはありません（改ページがありません）",
                    "No page starts at row {} (there is no page break)",
                    from + 1
                )
            }
        };
        let l = self.layout(si, used, &sizes).ok_or_else(none)?;
        if l.fit
            .is_some_and(|(w, t)| if columns { w > 0 } else { t > 0 })
        {
            return Err(ras_i18n::tr!(
                "ページ数に合わせて印刷するシートの改ページは動かせません（拡大/縮小を指定してください）",
                "The page breaks of a sheet fitted to a number of pages cannot be moved (give it a scale)"
            )
            .into());
        }
        let size = |i: u32| printed(&sizes, l.ratio, columns, i);
        let (room, manual, titles) = if columns {
            (l.room.0, &l.manual_cols, l.title_cols)
        } else {
            (l.room.1, &l.manual_rows, l.title_rows)
        };
        // The area the break is in, and the pages of it.
        let found = l.areas.iter().find_map(|a| {
            let (first, last) = if columns {
                (a.start.col, a.end.col)
            } else {
                (a.start.row, a.end.row)
            };
            let at = starts(
                first,
                last,
                size,
                room,
                l.scale,
                manual,
                titles,
                columns || l.whole_rows,
            );
            at.contains(&from).then_some((first, last, at))
        });
        let (first, last, at) = found.ok_or_else(none)?;
        let by_hand = manual.contains(&from);
        // The lines of a page from `start` to `end`, with the titles repeated on it.
        let lines = |start: u32, end: u32| -> Vec<f64> {
            titles
                .map(|(a, b)| a..=b)
                .into_iter()
                .flatten()
                .chain(start..=end)
                .map(size)
                .collect()
        };
        let mut plan = BreakMove {
            columns,
            ..Default::default()
        };
        let before = |x: u32| at.iter().copied().filter(|s| *s < x).max().unwrap_or(first);
        // The breaks Excel worked out before `x`, kept where they are once the scale changes.
        let pinned = |x: u32| -> Vec<u32> {
            at.iter()
                .copied()
                .filter(|s| *s < x && !manual.contains(s))
                .collect()
        };
        match to {
            None if by_hand => plan.remove = vec![from],
            None => {
                plan.remove = manual.iter().copied().filter(|m| *m >= from).collect();
                if l.fit.is_none() {
                    plan.scale = Some(fitting_scale(&lines(before(from), last), room));
                    plan.add = pinned(from);
                }
            }
            Some(to) => {
                if to < first || to > last {
                    return Err(ras_i18n::tr!(
                        "改ページは、印刷する範囲の外へは動かせません",
                        "A page break cannot be moved out of the area printed"
                    )
                    .into());
                }
                let (lo, hi) = (from.min(to), from.max(to));
                plan.remove = manual
                    .iter()
                    .copied()
                    .filter(|m| (lo..=hi).contains(m))
                    .collect();
                plan.add = (to > first).then_some(to).into_iter().collect();
                if l.fit.is_none() && to > from {
                    let page = lines(before(lo), to - 1);
                    let needed: f64 = page.iter().map(|s| (s * l.scale * DOTS).round()).sum();
                    if needed > room * DOTS + 0.01 {
                        plan.scale = Some(fitting_scale(&page, room));
                        plan.add.extend(pinned(lo));
                    }
                }
            }
        }
        Ok(plan)
    }

    /// Moves a page break (`plan_break_move`).
    pub fn move_page_break(
        &mut self,
        si: usize,
        columns: bool,
        from: u32,
        to: Option<u32>,
    ) -> super::Result<()> {
        let plan = self.plan_break_move(si, columns, from, to)?;
        for at in &plan.remove {
            self.set_page_break(si, columns, *at, false)?;
        }
        for at in &plan.add {
            self.set_page_break(si, columns, *at, true)?;
        }
        if let Some(scale) = plan.scale {
            let change = crate::patch::SetupChange {
                scale: Some(scale),
                fit: Some(false),
                ..Default::default()
            };
            self.set_page_setup(si, &change)?;
        }
        Ok(())
    }
}

impl Book {
    /// The page breaks of the sheet `si` as `HPageBreaks` / `VPageBreaks` have them: `{ rows:
    /// [[row, manual]], cols: [[col, manual]], at: [row, col], manualRows, manualCols }`, where
    /// each page after the first starts (of the first area printed; from 0), whether the break
    /// was set by hand, the top left cell of that area, and every break set by hand (those
    /// outside the area too, as `Range.PageBreak` reads them).
    pub fn page_breaks(&mut self, si: usize) -> super::Result<Json> {
        self.check_sheet(si)?;
        let used = self.used_range(si);
        let (manual_rows, manual_cols) = {
            let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
            let ids = |list: &[umya_spreadsheet::structs::Break]| -> Vec<u32> {
                list.iter()
                    .filter(|b| b.manual_page_break())
                    .map(|b| b.id())
                    .collect()
            };
            (
                ids(ws.row_breaks().break_list()),
                ids(ws.column_breaks().break_list()),
            )
        };
        let sizes = self
            .sizes(si)
            .ok_or(ras_i18n::tr!("シートがありません", "No such sheet"))?;
        let Some(p) = self.pages(si, used, &sizes) else {
            return Ok(json!({
                "rows": [],
                "cols": [],
                "at": [0, 0],
                "manualRows": manual_rows,
                "manualCols": manual_cols,
            }));
        };
        // (Those set by hand outside the area too: all of them on a sheet with a print area,
        // else those up to the line after the last one used, as Excel lists them.)
        let print_area = !self.print_area(si).is_empty();
        let list = |key: &str, all: &[u32], end: &str| -> Vec<Json> {
            let end = p["areas"][0][end].as_u64().unwrap_or(0) + 1;
            let mut at: Vec<u64> = p["areas"][0][key]
                .as_array()
                .map(|a| a.iter().filter_map(Json::as_u64).collect())
                .unwrap_or_default();
            at.extend(
                all.iter()
                    .map(|m| u64::from(*m))
                    .filter(|m| print_area || *m <= end),
            );
            at.sort();
            at.dedup();
            at.into_iter()
                .map(|x| json!([x, all.iter().any(|m| u64::from(*m) == x)]))
                .collect()
        };
        let area = &p["areas"][0];
        Ok(json!({
            "rows": list("rows", &manual_rows, "r2"),
            "cols": list("cols", &manual_cols, "c2"),
            "at": [area["r1"], area["c1"]],
            "manualRows": manual_rows,
            "manualCols": manual_cols,
        }))
    }

    /// A page break set by hand above the row `at` (`columns`: left of the column), or taken
    /// away (`on` false).
    pub fn set_page_break(
        &mut self,
        si: usize,
        columns: bool,
        at: u32,
        on: bool,
    ) -> super::Result<()> {
        self.check_sheet(si)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let list = if columns {
            ws.column_breaks_mut().break_list_mut()
        } else {
            ws.row_breaks_mut().break_list_mut()
        };
        list.retain(|b| b.id() != at);
        if on && at > 0 {
            let mut b = umya_spreadsheet::structs::Break::default();
            b.set_id(at);
            b.set_max(if columns {
                super::MAX_ROWS - 1
            } else {
                super::MAX_COLS - 1
            });
            b.set_manual_page_break(true);
            list.push(b);
            list.sort_by_key(|b| b.id());
        }
        Ok(())
    }

    /// `ResetAllPageBreaks`: the breaks set by hand taken away.
    pub fn reset_page_breaks(&mut self, si: usize) -> super::Result<()> {
        self.check_sheet(si)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        ws.row_breaks_mut().break_list_mut().clear();
        ws.column_breaks_mut().break_list_mut().clear();
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn columns_print_as_wide_as_the_fonts_digits() {
        // The widths of the digits (em, as the fonts have them) give what Excel 2021 printed.
        let near =
            |em: f64, digit: f64, excel: f64| (column_ratio(em, 11.0, digit) - excel).abs() < 0.002;
        assert!(near(0.5, 8.0, 0.922), "ＭＳ Ｐゴシック");
        assert!(near(0.5562, 8.0, 1.022), "游ゴシック");
        assert!(near(0.542, 8.0, 1.002), "游明朝");
        // (Excel's digits of メイリオ 11 are 9 pixels wide.)
        assert!(near(0.6211, 9.0, 1.0145), "メイリオ");
        // A font the computer does not have, of a Japanese name, prints as ＭＳ ゴシック.
        assert_eq!(
            print_ratios("ＪＳゴシック", 11.0, 8.0),
            print_ratios("ＭＳ ゴシック", 11.0, 8.0)
        );
        assert!(!rows_in_dots("ＪＳゴシック") && rows_in_dots("游ゴシック"));
        assert_eq!(print_ratios("Unknown Sans", 11.0, 8.0), (1.022, 0.986));
    }

    #[test]
    fn pages_break_where_excel_breaks_them() {
        // A4 and the default margins: 39 rows of 18.75pt and 8 columns of 8.38 characters a
        // page, as Excel 2021 lays them out.
        let mut b = Book::new_book();
        // (A workbook of 游ゴシック, as Excel makes it: what the breaks below were measured on.)
        b.file.set_default_font("游ゴシック", 11.0);
        let fmt = b.file.sheet_mut(0).unwrap().sheet_format_properties_mut();
        fmt.set_default_row_height(18.75);
        fmt.set_default_column_width(9.0);
        let y = vec![super::super::Val::Text("y".into())];
        b.set_values(0, RangeRef::cell(CellRef::new(79, 12)), &[y])
            .unwrap();
        let sizes = b.sizes(0).unwrap();
        let used = b.used_range(0);
        let p = b.pages(0, used, &sizes).unwrap();
        let a = &p["areas"][0];
        assert_eq!((a["r1"].clone(), a["r2"].clone()), (json!(0), json!(79)));
        assert_eq!(a["rows"], json!([39, 78]));
        assert_eq!(a["cols"], json!([8]));
        // The print area, and a break set by hand.
        b.set_print_area(0, "$B$2:$E$50").unwrap();
        let p = b.pages(0, used, &sizes).unwrap();
        let a = &p["areas"][0];
        assert_eq!((a["r1"].clone(), a["c1"].clone()), (json!(1), json!(1)));
        assert_eq!(a["rows"], json!([40]));
        assert_eq!(a["cols"], json!([]));
        // A break set by hand (as `HPageBreaks.Add` sets it), kept in the saved workbook.
        b.set_page_break(0, false, 19, true).unwrap();
        assert_eq!(b.page_breaks(0).unwrap()["rows"], json!([[19, true]]));
        let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        assert_eq!(again.page_breaks(0).unwrap()["rows"][0], json!([19, true]));
        again.reset_page_breaks(0).unwrap();
        assert_eq!(again.page_breaks(0).unwrap()["rows"], json!([[40, false]]));
    }

    /// 120 rows of 18.75pt and 20 columns of 8.38 characters on A4: the pages start at the rows
    /// 40, 79, 118 and the columns I, Q (Excel 2021).
    fn long_sheet() -> Book {
        let mut b = Book::new_book();
        // (A workbook of 游ゴシック, as Excel makes it: what the breaks below were measured on.)
        b.file.set_default_font("游ゴシック", 11.0);
        let fmt = b.file.sheet_mut(0).unwrap().sheet_format_properties_mut();
        fmt.set_default_row_height(18.75);
        fmt.set_default_column_width(9.0);
        let y = vec![super::super::Val::Text("y".into())];
        b.set_values(0, RangeRef::cell(CellRef::new(119, 19)), &[y])
            .unwrap();
        b
    }
    fn breaks(b: &mut Book) -> (Json, Json, Json) {
        let p = b.page_breaks(0).unwrap();
        let scale = b.page_setup(0).unwrap()["scale"].clone();
        (p["rows"].clone(), p["cols"].clone(), scale)
    }

    #[test]
    fn a_page_break_is_moved_as_excel_moves_it() {
        // Each step is what Excel 2021 gave for `HPageBreaks(1).Location = ...` and `DragOff`.
        let mut b = long_sheet();
        assert_eq!(
            breaks(&mut b),
            (
                json!([[39, false], [78, false], [117, false]]),
                json!([[8, false], [16, false]]),
                json!(100)
            )
        );
        // Up: a break set by hand there, the pages after it from there.
        b.move_page_break(0, false, 39, Some(29)).unwrap();
        assert_eq!(
            breaks(&mut b).0,
            json!([[29, true], [68, false], [107, false]])
        );
        b.move_page_break(0, false, 29, Some(34)).unwrap();
        assert_eq!(
            breaks(&mut b).0,
            json!([[34, true], [73, false], [112, false]])
        );
        // Down past what a page holds: the sheet is printed smaller (80%).
        b.move_page_break(0, false, 34, Some(49)).unwrap();
        assert_eq!(
            breaks(&mut b),
            (
                json!([[49, true], [98, false]]),
                json!([[11, false]]),
                json!(80)
            )
        );
        // Back up: the scale stays.
        b.move_page_break(0, false, 49, Some(44)).unwrap();
        assert_eq!(
            breaks(&mut b),
            (
                json!([[44, true], [93, false]]),
                json!([[11, false]]),
                json!(80)
            )
        );
        // To the first row: the break goes.
        b.move_page_break(0, false, 44, Some(0)).unwrap();
        assert_eq!(breaks(&mut b).0, json!([[49, false], [98, false]]));
        // The columns the same way.
        b.move_page_break(0, true, 11, Some(4)).unwrap();
        assert_eq!(breaks(&mut b).1, json!([[4, true], [15, false]]));
        // Past another break set by hand: that one goes.
        let mut b = long_sheet();
        b.set_page_break(0, false, 19, true).unwrap();
        b.set_page_break(0, false, 29, true).unwrap();
        b.move_page_break(0, false, 19, Some(32)).unwrap();
        assert_eq!(
            breaks(&mut b).0,
            json!([[32, true], [71, false], [110, false]])
        );
        b.move_page_break(0, false, 71, Some(29)).unwrap();
        assert_eq!(
            breaks(&mut b).0,
            json!([[29, true], [68, false], [107, false]])
        );
        // Dragged off: one set by hand goes; with one Excel worked out, the rest on one page.
        b.move_page_break(0, false, 29, None).unwrap();
        assert_eq!(
            breaks(&mut b).0,
            json!([[39, false], [78, false], [117, false]])
        );
        b.move_page_break(0, false, 39, None).unwrap();
        assert_eq!(breaks(&mut b), (json!([]), json!([]), json!(32)));
        let mut b = long_sheet();
        b.move_page_break(0, true, 8, None).unwrap();
        assert_eq!(breaks(&mut b), (json!([[89, false]]), json!([]), json!(44)));
        // Where there is no break, and out of the area.
        assert!(b.move_page_break(0, false, 5, Some(9)).is_err());
        assert!(b.move_page_break(0, false, 89, Some(120)).is_err());
        // A later break moved down: the pages before it stay (their breaks are set by hand).
        let mut b = long_sheet();
        b.move_page_break(0, false, 78, Some(119)).unwrap();
        assert_eq!(
            breaks(&mut b),
            (
                json!([[39, true], [119, true]]),
                json!([[18, false]]),
                json!(49)
            )
        );
        let mut b = long_sheet();
        b.move_page_break(0, false, 78, Some(99)).unwrap();
        assert_eq!(
            breaks(&mut b),
            (
                json!([[39, true], [99, true]]),
                json!([[13, false]]),
                json!(65)
            )
        );
        // Without a change of the scale they stay Excel's.
        let mut b = long_sheet();
        b.move_page_break(0, false, 78, Some(59)).unwrap();
        assert_eq!(
            breaks(&mut b).0,
            json!([[39, false], [59, true], [98, false]])
        );
    }

    #[test]
    fn a_break_moved_counts_the_title_rows_and_stays_in_the_print_area() {
        // Rows 1:3 on every page: 39 rows on the first page, 36 on the others (Excel 2021).
        let mut b = long_sheet();
        let titles = crate::patch::SetupChange::of_json(&json!({ "titleRows": "1:3" })).unwrap();
        b.set_page_setup(0, &titles).unwrap();
        assert_eq!(
            breaks(&mut b).0,
            json!([[39, false], [75, false], [111, false]])
        );
        b.move_page_break(0, false, 39, Some(44)).unwrap();
        assert_eq!(
            breaks(&mut b),
            (
                json!([[44, true], [88, false]]),
                json!([[10, false]]),
                json!(84)
            )
        );
        b.move_page_break(0, false, 88, Some(94)).unwrap();
        assert_eq!(breaks(&mut b).0, json!([[44, true], [94, true]]));
        assert_eq!(breaks(&mut b).2, json!(74));
        // The print area B5:H100: 39 rows a page from row 5.
        let mut b = long_sheet();
        b.set_print_area(0, "$B$5:$H$100").unwrap();
        assert_eq!(breaks(&mut b).0, json!([[43, false], [82, false]]));
        b.move_page_break(0, false, 43, Some(19)).unwrap();
        assert_eq!(
            breaks(&mut b).0,
            json!([[19, true], [58, false], [97, false]])
        );
        b.move_page_break(0, false, 19, Some(59)).unwrap();
        assert_eq!(breaks(&mut b), (json!([[59, true]]), json!([]), json!(72)));
        assert!(b.move_page_break(0, false, 59, Some(2)).is_err());
        assert!(b.move_page_break(0, false, 59, Some(100)).is_err());
        b.move_page_break(0, false, 59, Some(4)).unwrap();
        assert_eq!(breaks(&mut b).0, json!([[59, false]]));
        // Fitted to one page across, as many down as it takes: the breaks of the rows set by hand
        // stay, and moving one leaves the sheet fitted.
        let mut b = long_sheet();
        let fit =
            crate::patch::SetupChange::of_json(&json!({ "fitToPages": { "wide": 1, "tall": 0 } }))
                .unwrap();
        b.set_page_setup(0, &fit).unwrap();
        let first = breaks(&mut b).0[0][0].as_u64().unwrap() as u32;
        b.move_page_break(0, false, first, Some(19)).unwrap();
        let (rows, cols, _) = breaks(&mut b);
        assert_eq!(rows[0], json!([19, true]));
        assert_eq!(cols, json!([]));
        assert_eq!(b.page_setup(0).unwrap()["fit"], json!(true));
        assert!(b.move_page_break(0, true, 8, Some(4)).is_err());
    }

    #[test]
    fn title_rows_take_their_room_on_the_pages_after_them() {
        // A4 across with a row of titles and 120 rows of 18.75pt: Excel 2021 starts the pages at
        // the rows 27, 52, 77 and 102 (25 rows under the title repeated, 26 on the first page).
        let mut b = Book::new_book();
        // (A workbook of 游ゴシック, as Excel makes it: what the breaks below were measured on.)
        b.file.set_default_font("游ゴシック", 11.0);
        let fmt = b.file.sheet_mut(0).unwrap().sheet_format_properties_mut();
        fmt.set_default_row_height(18.75);
        fmt.set_default_column_width(9.0);
        let y = vec![super::super::Val::Text("y".into())];
        b.set_values(0, RangeRef::cell(CellRef::new(119, 11)), &[y])
            .unwrap();
        let change = crate::patch::SetupChange::of_json(&json!({
            "orientation": "landscape",
            "fitToPages": { "wide": 1, "tall": 0 },
            "titleRows": "1:1",
        }))
        .unwrap();
        b.set_page_setup(0, &change).unwrap();
        let sizes = b.sizes(0).unwrap();
        let used = b.used_range(0);
        let p = b.pages(0, used, &sizes).unwrap();
        assert_eq!(p["areas"][0]["rows"], json!([26, 51, 76, 101]));
        assert_eq!(p["areas"][0]["cols"], json!([]));
        assert_eq!(p["scale"], json!(1.0));
    }
}
