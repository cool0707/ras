//! The pages a sheet is printed on, as the page break preview (表示 > 改ページ プレビュー)
//! shows them: the areas printed (the print area, else from A1 to the last cell used), and in
//! each the rows and columns a new page starts at — after the page breaks set by hand, where
//! the paper (its size, orientation and margins, at the scale or fitted to the pages asked) is
//! full.
//!
//! Excel lays the pages out with the printer's measure of the fonts; on Excel 2021 with A4 and
//! the default margins, a column prints about 2.5% wider than the screen shows it, a row about
//! 1.3% narrower (measured with `VPageBreaks` / `HPageBreaks` against widths of 1 to 30
//! characters and heights of 5 to 100 points). The breaks worked out here use those measures:
//! near the edge of a page they can be a row or column off.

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

/// How much wider a column prints, and a row narrower, than the screen shows them.
const COLUMN_PRINTED: f64 = 1.025;
const ROW_PRINTED: f64 = 0.987;

/// The starts of the pages after the first along `lines` (from `first` to `last`), each
/// `size` long, on pages `room` long; `manual`: where a page starts by hand; `titles`: the
/// lines repeated (印刷タイトル) on the pages that start after them, which take their room.
fn starts(
    first: u32,
    last: u32,
    size: impl Fn(u32) -> f64,
    room: f64,
    manual: &[u32],
    titles: Option<(u32, u32)>,
) -> Vec<u32> {
    let repeated: f64 = titles.map_or(0.0, |(a, b)| (a..=b).map(&size).sum());
    let room_from = |start: u32| match titles {
        // (At least a line fits under the titles.)
        Some((_, end)) if start > end => (room - repeated).max(0.0),
        _ => room,
    };
    let mut out = Vec::new();
    let mut used = 0.0;
    let mut room_now = room_from(first);
    for i in first..=last {
        let s = size(i);
        if i > first && (manual.contains(&i) || (used > 0.0 && used + s > room_now + 0.01)) {
            out.push(i);
            used = 0.0;
            room_now = room_from(i);
        }
        used += s;
    }
    out
}

impl Book {
    /// The pages of the sheet `si` (`used`: the cells and objects it has), for the page break
    /// preview: `{ areas: [{ r1, c1, r2, c2, rows: [...], cols: [...] }], manualRows,
    /// manualCols, across, scale, printed: [columns, rows], room: [width, height] }` (rows and
    /// columns from 0; `rows` / `cols` where a page starts after the first; `across`: the pages
    /// are numbered across, then down; `scale`: what the cells are printed at, 1 for 100%;
    /// `printed`: how much wider and taller than on the screen they print; `room`: the points
    /// of the paper inside its margins). None: nothing to print.
    pub(crate) fn pages(&self, si: usize, used: Option<RangeRef>, sizes: &Sizes) -> Option<Json> {
        let ws = self.file.sheet(si).ok()?;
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
        let width = |c: u32| sizes.w(c) * 0.75 * COLUMN_PRINTED;
        let height = |r: u32| sizes.h(r) * 0.75 * ROW_PRINTED;
        let manual = |list: &[umya_spreadsheet::structs::Break]| -> Vec<u32> {
            let mut v: Vec<u32> = list
                .iter()
                .filter(|b| b.manual_page_break())
                .map(|b| b.id())
                .collect();
            v.sort();
            v
        };
        let fit = setup.fit_to_page();
        // (Fitted to pages, Excel leaves out the breaks set by hand.)
        let (manual_rows, manual_cols) = if fit {
            (Vec::new(), Vec::new())
        } else {
            (
                manual(ws.row_breaks().break_list()),
                manual(ws.column_breaks().break_list()),
            )
        };
        let scale = if fit {
            let wide = if setup.has_fit_to_width() {
                setup.fit_to_width()
            } else {
                1
            };
            let tall = if setup.has_fit_to_height() {
                setup.fit_to_height()
            } else {
                1
            };
            let mut s: f64 = 1.0;
            for a in &areas {
                let w: f64 = (a.start.col..=a.end.col).map(width).sum();
                let h: f64 = (a.start.row..=a.end.row).map(height).sum();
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
        let (title_rows, title_cols) = self.print_titles(si);
        let list: Vec<Json> = areas
            .iter()
            .map(|a| {
                json!({
                    "r1": a.start.row,
                    "c1": a.start.col,
                    "r2": a.end.row,
                    "c2": a.end.col,
                    "rows": starts(a.start.row, a.end.row, height, room_h / scale, &manual_rows, title_rows),
                    "cols": starts(a.start.col, a.end.col, width, room_w / scale, &manual_cols, title_cols),
                })
            })
            .collect();
        Some(json!({
            "areas": list,
            "manualRows": manual_rows,
            "manualCols": manual_cols,
            "across": setup.page_order() == "overThenDown",
            "scale": scale,
            "printed": [COLUMN_PRINTED, ROW_PRINTED],
            "room": [room_w, room_h],
        }))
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
        let list = |key: &str, manual: &str| -> Vec<Json> {
            let by_hand: Vec<u64> = p[manual]
                .as_array()
                .map(|a| a.iter().filter_map(Json::as_u64).collect())
                .unwrap_or_default();
            p["areas"][0][key]
                .as_array()
                .map(|a| {
                    a.iter()
                        .filter_map(Json::as_u64)
                        .map(|x| json!([x, by_hand.contains(&x)]))
                        .collect()
                })
                .unwrap_or_default()
        };
        let area = &p["areas"][0];
        Ok(json!({
            "rows": list("rows", "manualRows"),
            "cols": list("cols", "manualCols"),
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
    fn pages_break_where_excel_breaks_them() {
        // A4 and the default margins: 39 rows of 18.75pt and 8 columns of 8.38 characters a
        // page, as Excel 2021 lays them out.
        let mut b = Book::new_book();
        let fmt = b.file.sheet_mut(0).unwrap().sheet_format_properties_mut();
        fmt.set_default_row_height(18.75);
        fmt.set_default_column_width(8.38);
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

    #[test]
    fn title_rows_take_their_room_on_the_pages_after_them() {
        // A4 across with a row of titles and 120 rows of 18.75pt: Excel 2021 starts the pages at
        // the rows 27, 52, 77 and 102 (25 rows under the title repeated, 26 on the first page).
        let mut b = Book::new_book();
        let fmt = b.file.sheet_mut(0).unwrap().sheet_format_properties_mut();
        fmt.set_default_row_height(18.75);
        fmt.set_default_column_width(8.38);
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
