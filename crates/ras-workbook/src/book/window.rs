//! The window of a workbook as the stand-in for Excel has it (`Window`, spec §14.10.8): what the
//! workbook keeps of how its sheets are shown (the first `sheetView` of each sheet: the zoom and
//! the view, the gridlines and headings, the panes frozen, where it is scrolled to, the cells
//! selected) and which sheet it opens at (`activeTab`). Read and changed here, they are saved
//! with the workbook as Excel saves them.

use gridcraft_core::{CellRef, RangeRef};
use serde_json::{Value as Json, json};
use umya_spreadsheet::structs::{
    Coordinate, Pane, PaneStateValues, PaneValues, Range, Selection, SheetView, SheetViewValues,
};
use umya_spreadsheet::{EnumTrait, Worksheet};

use super::{Book, Result, Val};

/// The zoom (%) Excel gives a view that has none of its own: 100, but 60 for the page break
/// preview.
fn default_zoom(view: &SheetViewValues) -> u32 {
    match view {
        SheetViewValues::PageBreakPreview => 60,
        _ => 100,
    }
}

/// `XlWindowView`: xlNormalView 1, xlPageBreakPreview 2, xlPageLayoutView 3.
fn view_number(view: &SheetViewValues) -> u32 {
    match view {
        SheetViewValues::Normal => 1,
        SheetViewValues::PageBreakPreview => 2,
        SheetViewValues::PageLayout => 3,
    }
}

fn cell_of(text: &str) -> Option<CellRef> {
    CellRef::parse(&text.replace('$', ""))
}

fn first(ws: &Worksheet) -> Option<&SheetView> {
    ws.sheets_views().sheet_view_list().first()
}

/// The first `sheetView` of a sheet, made when it has none.
fn first_mut(ws: &mut Worksheet) -> &mut SheetView {
    let views = ws.sheet_views_mut();
    if views.sheet_view_list().is_empty() {
        views.add_sheet_view_list_mut(SheetView::default());
    }
    &mut views.sheet_view_list_mut()[0]
}

/// The zoom a view keeps for itself (`zoomScaleNormal`...), 0 when none.
fn view_zoom(v: &SheetView, view: &SheetViewValues) -> u32 {
    match view {
        SheetViewValues::Normal => v.zoom_scale_normal(),
        SheetViewValues::PageBreakPreview => v.zoom_scale_sheet_layout_view(),
        SheetViewValues::PageLayout => v.zoom_scale_page_layout_view(),
    }
}

/// The zoom of the view shown: `zoomScale` and the view's own, as Excel writes them (100% in
/// the normal view: neither).
fn write_zoom(v: &mut SheetView, view: &SheetViewValues, z: u32) {
    if z == 100 {
        v.remove_zoom_scale();
    } else {
        v.set_zoom_scale(z);
    }
    if matches!(view, SheetViewValues::Normal) && z == 100 {
        v.remove_zoom_scale_normal();
    } else {
        set_view_zoom(v, view, z);
    }
}

fn set_view_zoom(v: &mut SheetView, view: &SheetViewValues, z: u32) {
    match view {
        SheetViewValues::Normal => v.set_zoom_scale_normal(z),
        SheetViewValues::PageBreakPreview => v.set_zoom_scale_sheet_layout_view(z),
        SheetViewValues::PageLayout => v.set_zoom_scale_page_layout_view(z),
    };
}

/// The panes of a view: the rows and columns frozen or split off (counted from the top left
/// cell of the view), whether they are frozen, and the top left cell of the pane that scrolls.
fn panes(v: &SheetView) -> (u32, u32, bool, Option<CellRef>) {
    let Some(pane) = v.pane() else {
        return (0, 0, false, None);
    };
    let frozen = matches!(
        pane.state(),
        PaneStateValues::Frozen | PaneStateValues::FrozenSplit
    );
    let count = |x: f64| if x > 0.0 { x.round() as u32 } else { 0 };
    // A split that is not frozen is measured in twips: its rows are not known here.
    let (rows, cols) = if frozen {
        (count(pane.vertical_split()), count(pane.horizontal_split()))
    } else {
        (0, 0)
    };
    (
        rows,
        cols,
        frozen,
        cell_of(&pane.top_left_cell().to_string()),
    )
}

/// The headings of a window as Excel 2021 draws them with the default font (游ゴシック 11, rows
/// of 25 pixels), measured at some zooms: (zoom, the height of the column headings, the width of
/// the row headings for numbers of up to three digits), in pixels.
const HEADINGS: [(f64, f64, f64); 6] = [
    (50.0, 12.0, 15.0),
    (75.0, 17.0, 23.0),
    (85.0, 21.0, 26.0),
    (100.0, 25.0, 29.0),
    (150.0, 36.0, 43.0),
    (200.0, 47.0, 57.0),
];

/// The height of the column headings and the width of the row headings (pixels) at zoom `z`,
/// for a sheet whose rows are `default_h` pixels high at 100%, shown from row `top` (from 0):
/// the row headings are as wide as the numbers of the rows shown (three digits at least). Between
/// the zooms measured, in proportion.
fn headings(z: u32, default_h: f64, top: u32) -> (f64, f64) {
    let z = f64::from(z);
    let i = HEADINGS
        .iter()
        .position(|h| h.0 >= z)
        .unwrap_or(HEADINGS.len() - 1)
        .max(1);
    let (a, b) = (HEADINGS[i - 1], HEADINGS[i]);
    let t = (z - a.0) / (b.0 - a.0);
    let at = |x: f64, y: f64| (x + (y - x) * t).round().max(1.0);
    let digits = (top + 1).to_string().len().max(3) as f64;
    (
        (at(a.1, b.1) * default_h / 25.0).round(),
        at(a.2, b.2) + (digits - 3.0) * (8.0 * z / 100.0).round(),
    )
}

/// A size in pixels at 100% at zoom `z`, as Excel draws it (whole pixels).
fn zoomed(px: f64, z: u32) -> f64 {
    (px * f64::from(z) / 100.0 + 0.5).floor()
}

/// The pixels of `n` rows (or columns, `size` of each) from `from` on at zoom `z`; a part of a
/// row is that part of its height.
fn extent(size: &dyn Fn(u32) -> f64, z: u32, from: u32, n: f64) -> f64 {
    let whole = n.floor().min(1_048_576.0) as u32;
    let mut px = 0.0;
    for i in from..from.saturating_add(whole) {
        px += zoomed(size(i), z);
    }
    px += (n - f64::from(whole)) * zoomed(size(from.saturating_add(whole)), z);
    (px + 0.5).floor()
}

/// How many rows (or columns) from `from` on `px` pixels are at zoom `z` (with the part of the
/// last one).
fn count(size: &dyn Fn(u32) -> f64, z: u32, from: u32, px: f64) -> f64 {
    let mut left = px.max(0.0);
    let mut n = 0u32;
    while n < 1_048_576 {
        let h = zoomed(size(from + n), z);
        if h > 0.0 && left < h {
            return f64::from(n) + left / h;
        }
        left -= h;
        n += 1;
    }
    f64::from(n)
}

/// A count of rows as JSON: whole numbers as integers.
fn json_count(x: f64) -> Json {
    if x.fract() == 0.0 && x >= 0.0 {
        json!(x as u64)
    } else {
        json!((x * 1e9).round() / 1e9)
    }
}

/// The zoom a view shows at.
fn shown_zoom(v: &SheetView) -> u32 {
    let view = v.view();
    match v.zoom_scale() {
        z @ 10..=400 => z,
        _ => match view_zoom(v, view) {
            z @ 10..=400 => z,
            _ => default_zoom(view),
        },
    }
}

/// The selection of the active pane of a view (or its only one).
fn active_selection(v: &SheetView) -> Option<&Selection> {
    let pane = v.pane().map(|p| p.active_pane().value_string().to_string());
    v.selection().iter().find(|s| match &pane {
        Some(p) => s.pane().value_string() == p,
        None => true,
    })
}

impl Book {
    /// The sheet the workbook opens at (`activeTab`), from 0.
    pub fn active_tab(&self) -> usize {
        self.file.workbook_view().active_tab() as usize
    }

    /// Makes sheet `si` the one the workbook opens at (and the only sheet selected).
    pub fn set_active_tab(&mut self, si: usize) -> Result<()> {
        self.check_sheet(si)?;
        self.file.workbook_view_mut().set_active_tab(si as u32);
        for i in 0..self.sheet_count() {
            if let Ok(ws) = self.file.sheet_mut(i) {
                let selected = i == si;
                if first(ws).is_some_and(|v| v.tab_selected() != selected) || selected {
                    first_mut(ws).set_tab_selected(selected);
                }
            }
        }
        Ok(())
    }

    /// How sheet `si` is shown: `{ zoom, view, gridlines, headings, zeros, frozen, splitRow,
    /// splitColumn, scrollRow, scrollColumn, activeCell: [row, col], selection: [r1, c1, r2, c2] }`
    /// (rows and columns from 1; `view` is `XlWindowView`).
    pub fn window_of(&self, si: usize) -> Result<Json> {
        self.check_sheet(si)?;
        let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
        let default = SheetView::default();
        let v = first(ws).unwrap_or(&default);
        let view = v.view();
        let zoom = shown_zoom(v);
        let top = cell_of(v.top_left_cell()).unwrap_or(CellRef::new(0, 0));
        let (rows, cols, frozen, pane_top) = panes(v);
        // A split that is not frozen is where its lines are (twips from the top left of the
        // window, the headings with them): the rows and columns above it and to its left.
        // (Only for a split: the sizes of all the rows, a while for a large sheet.)
        let sizes = v.pane().and_then(|_| self.sizes(si));
        let (split_rows, split_cols, split_v, split_h) = match (&sizes, v.pane()) {
            (Some(s), Some(p)) => {
                let (head_h, head_w) = headings(zoom, s.default_h(), top.row);
                let h = |r: u32| s.h(r);
                let w = |c: u32| s.w(c);
                let (r, c) = if frozen {
                    (f64::from(rows), f64::from(cols))
                } else {
                    let y = p.vertical_split();
                    let x = p.horizontal_split();
                    (
                        if y > 0.0 {
                            count(&h, zoom, top.row, y / 15.0 - head_h)
                        } else {
                            0.0
                        },
                        if x > 0.0 {
                            count(&w, zoom, top.col, x / 15.0 - head_w)
                        } else {
                            0.0
                        },
                    )
                };
                (
                    r,
                    c,
                    extent(&h, zoom, top.row, r) * 0.75,
                    extent(&w, zoom, top.col, c) * 0.75,
                )
            }
            _ => (f64::from(rows), f64::from(cols), 0.0, 0.0),
        };
        // With frozen panes, the window scrolls the pane below and to the right of them.
        let scroll = if frozen {
            pane_top.unwrap_or(CellRef::new(top.row + rows, top.col + cols))
        } else {
            top
        };
        let (active, range) = active_selection(v)
            .and_then(|s| {
                let ranges: Vec<RangeRef> = s
                    .sequence_of_references()
                    .range_collection()
                    .iter()
                    .filter_map(|r| RangeRef::parse(&r.range().replace('$', "")))
                    .collect();
                // Without an active cell, the first cell of the selection (as Excel reads it).
                let active = s
                    .active_cell()
                    .and_then(|c| cell_of(&c.to_string()))
                    .or_else(|| ranges.first().map(|r| r.start))?;
                let range = ranges
                    .into_iter()
                    .find(|r| r.contains(active))
                    .unwrap_or(RangeRef::cell(active));
                Some((active, range))
            })
            .unwrap_or((CellRef::new(0, 0), RangeRef::cell(CellRef::new(0, 0))));
        Ok(json!({
            "zoom": zoom,
            "view": view_number(view),
            "gridlines": v.show_grid_lines(),
            "headings": v.show_row_col_headers(),
            "zeros": v.show_zeros(),
            "frozen": frozen,
            "split": v.pane().is_some(),
            "frozenSplit": v.pane().is_some_and(|p| matches!(p.state(), PaneStateValues::FrozenSplit)),
            "splitRow": json_count(split_rows),
            "splitColumn": json_count(split_cols),
            "splitVertical": split_v,
            "splitHorizontal": split_h,
            "scrollRow": scroll.row + 1,
            "scrollColumn": scroll.col + 1,
            "activeCell": [active.row + 1, active.col + 1],
            "selection": [range.start.row + 1, range.start.col + 1, range.end.row + 1, range.end.col + 1],
        }))
    }

    /// Changes how sheet `si` is shown. `prop`: `zoom` (10 to 400), `view` (`XlWindowView`),
    /// `gridlines`, `headings`, `zeros`, `scroll` ([row, col]), `freeze` ([rows, cols]; 0, 0
    /// takes the panes away), `select` ([r1, c1, r2, c2, row, col]: the range and the active
    /// cell). Rows and columns from 1.
    pub fn set_window(&mut self, si: usize, prop: &str, value: &[Val]) -> Result<()> {
        self.check_sheet(si)?;
        let num = |i: usize| -> Result<f64> {
            match value.get(i) {
                Some(Val::Num(n)) => Ok(*n),
                Some(Val::Bool(b)) => Ok(if *b { -1.0 } else { 0.0 }),
                _ => Err(ras_i18n::tr!("値が正しくありません", "Invalid value").into()),
            }
        };
        let flag = |i: usize| -> Result<bool> { Ok(num(i)? != 0.0) };
        let cell = |r: f64, c: f64| -> Result<CellRef> {
            if r >= 1.0 && c >= 1.0 && r <= super::MAX_ROWS as f64 && c <= super::MAX_COLS as f64 {
                Ok(CellRef::new(r as u32 - 1, c as u32 - 1))
            } else {
                Err(ras_i18n::tr!("セルの位置が正しくありません", "Invalid cell position").into())
            }
        };
        if prop == "split" || prop == "splitPoints" {
            return self.set_split(
                si,
                num(0)?.max(0.0),
                num(1)?.max(0.0),
                prop == "splitPoints",
            );
        }
        // Panes frozen at a split go back to the split when they are no longer frozen.
        if prop == "freeze" && num(0)? <= 0.0 && num(1)? <= 0.0 {
            let ws = self.file.sheet(si).map_err(|e| e.to_string())?;
            if let Some(p) = first(ws).and_then(|v| v.pane())
                && matches!(p.state(), PaneStateValues::FrozenSplit)
            {
                let (r, c) = (p.vertical_split().max(0.0), p.horizontal_split().max(0.0));
                return self.set_split(si, r, c, false);
            }
        }
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        match prop {
            "zoom" => {
                let z = num(0)?.round();
                if !(10.0..=400.0).contains(&z) {
                    return Err(ras_i18n::tr!(
                        "表示倍率は 10 から 400 にしてください",
                        "The zoom must be from 10 to 400"
                    )
                    .into());
                }
                let v = first_mut(ws);
                let view = v.view().clone();
                write_zoom(v, &view, z as u32);
            }
            "view" => {
                let next = match num(0)? as i64 {
                    1 => SheetViewValues::Normal,
                    2 => SheetViewValues::PageBreakPreview,
                    3 => SheetViewValues::PageLayout,
                    _ => return Err(ras_i18n::tr!("表示が正しくありません", "Invalid view").into()),
                };
                let v = first_mut(ws);
                let old = v.view().clone();
                if old.value_string() != next.value_string() {
                    // Each view keeps its own zoom: the one left keeps what it had.
                    let z = match v.zoom_scale() {
                        z @ 10..=400 => z,
                        _ => 100,
                    };
                    set_view_zoom(v, &old, z);
                    let z = match view_zoom(v, &next) {
                        z @ 10..=400 => z,
                        _ => default_zoom(&next),
                    };
                    v.set_view(next.clone());
                    write_zoom(v, &next, z);
                }
            }
            "gridlines" => {
                first_mut(ws).set_show_grid_lines(flag(0)?);
            }
            "headings" => {
                first_mut(ws).set_show_row_col_headers(flag(0)?);
            }
            "zeros" => {
                first_mut(ws).set_show_zeros(flag(0)?);
            }
            "scroll" => {
                let at = cell(num(0)?, num(1)?)?;
                let v = first_mut(ws);
                let (rows, cols, frozen, _) = panes(v);
                if frozen {
                    let top = cell_of(v.top_left_cell()).unwrap_or(CellRef::new(0, 0));
                    let at = CellRef::new(at.row.max(top.row + rows), at.col.max(top.col + cols));
                    if let Some(p) = v.pane_mut() {
                        p.top_left_cell_mut().set_coordinate(at.a1());
                    }
                } else if at == CellRef::new(0, 0) {
                    // (From A1: Excel writes no top left cell.)
                    v.remove_top_left_cell();
                } else {
                    v.set_top_left_cell(at.a1());
                }
            }
            "freeze" => {
                let (rows, cols) = (num(0)?.max(0.0) as u32, num(1)?.max(0.0) as u32);
                let v = first_mut(ws);
                let keep = active_selection(v).cloned();
                if rows == 0 && cols == 0 {
                    v.remove_pane();
                    v.selection_mut().clear();
                    if let Some(mut s) = keep {
                        s.set_pane(PaneValues::TopLeft);
                        v.set_selection(s);
                    }
                    return Ok(());
                }
                let top = cell_of(v.top_left_cell()).unwrap_or(CellRef::new(0, 0));
                let active_pane = match (rows > 0, cols > 0) {
                    (true, true) => PaneValues::BottomRight,
                    (true, false) => PaneValues::BottomLeft,
                    _ => PaneValues::TopRight,
                };
                // Frozen where the window was split: unfrozen, it is split there again.
                let from_split = v
                    .pane()
                    .is_some_and(|p| !matches!(p.state(), PaneStateValues::Frozen));
                let mut pane = Pane::default();
                if rows > 0 {
                    pane.set_vertical_split(rows as f64);
                }
                if cols > 0 {
                    pane.set_horizontal_split(cols as f64);
                }
                let mut at = Coordinate::default();
                at.set_coordinate(CellRef::new(top.row + rows, top.col + cols).a1());
                pane.set_top_left_cell(at);
                pane.set_active_pane(active_pane.clone());
                pane.set_state(if from_split {
                    PaneStateValues::FrozenSplit
                } else {
                    PaneStateValues::Frozen
                });
                v.set_pane(pane);
                v.selection_mut().clear();
                // (Frozen both ways, Excel writes a selection of each pane: empty ones of the
                // panes at the top right and the bottom left.)
                if rows > 0 && cols > 0 {
                    for p in [PaneValues::TopRight, PaneValues::BottomLeft] {
                        let mut s = Selection::default();
                        s.set_pane(p);
                        v.selection_mut().push(s);
                    }
                }
                if let Some(mut s) = keep {
                    s.set_pane(active_pane);
                    v.selection_mut().push(s);
                }
            }
            "select" => {
                let start = cell(num(0)?, num(1)?)?;
                let end = cell(num(2)?, num(3)?)?;
                let active = cell(num(4)?, num(5)?)?;
                let v = first_mut(ws);
                let pane = v
                    .pane()
                    .map(|p| p.active_pane().clone())
                    .unwrap_or(PaneValues::TopLeft);
                let mut s = Selection::default();
                s.set_pane(pane.clone());
                let mut c = Coordinate::default();
                c.set_coordinate(active.a1());
                s.set_active_cell(c);
                let mut r = Range::default();
                let range = RangeRef::new(start, end);
                r.set_range(range.a1());
                s.sequence_of_references_mut().add_range_collection(r);
                let list = v.selection_mut();
                list.retain(|x| x.pane().value_string() != pane.value_string());
                list.push(s);
            }
            _ => {
                return Err(ras_i18n::trf!(
                    "ウィンドウに {prop} はありません",
                    "The window has no {prop}"
                ));
            }
        }
        Ok(())
    }
}

impl Book {
    /// Splits the window of sheet `si` (not frozen): `rows` and `cols` above and to the left of
    /// the split, counted from the top left cell shown (a part of a row splits it); `points`: they
    /// are the heights and widths in points (`SplitVertical` / `SplitHorizontal`). 0 and 0 take
    /// the split away. Written as Excel writes it: where the lines are, in twips from the top left
    /// of the window with its headings, at the zoom of the sheet.
    pub fn set_split(&mut self, si: usize, rows: f64, cols: f64, points: bool) -> Result<()> {
        self.check_sheet(si)?;
        let sizes = self
            .sizes(si)
            .ok_or_else(|| ras_i18n::tr!("シートがありません", "No such sheet").to_string())?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let v = first_mut(ws);
        let zoom = shown_zoom(v);
        let top = cell_of(v.top_left_cell()).unwrap_or(CellRef::new(0, 0));
        let h = |r: u32| sizes.h(r);
        let w = |c: u32| sizes.w(c);
        // The pixels of the panes above and to the left (points: in whole pixels, as Excel has them).
        let (py, px) = if points {
            ((rows / 0.75 + 1e-9).floor(), (cols / 0.75 + 1e-9).floor())
        } else {
            (
                extent(&h, zoom, top.row, rows),
                extent(&w, zoom, top.col, cols),
            )
        };
        let keep = active_selection(v).cloned();
        v.selection_mut().clear();
        if py <= 0.0 && px <= 0.0 {
            v.remove_pane();
            if let Some(mut s) = keep {
                s.set_pane(PaneValues::TopLeft);
                v.set_selection(s);
            }
            return Ok(());
        }
        let (head_h, head_w) = headings(zoom, sizes.default_h(), top.row);
        let mut pane = Pane::default();
        if py > 0.0 {
            pane.set_vertical_split(((py + head_h) * 15.0).round());
        }
        if px > 0.0 {
            pane.set_horizontal_split(((px + head_w) * 15.0).round());
        }
        let down = count(&h, zoom, top.row, py).floor() as u32;
        let right = count(&w, zoom, top.col, px).floor() as u32;
        let mut at = Coordinate::default();
        at.set_coordinate(CellRef::new(top.row + down, top.col + right).a1());
        pane.set_top_left_cell(at);
        pane.set_active_pane(PaneValues::TopLeft);
        pane.set_state(PaneStateValues::Split);
        v.set_pane(pane);
        if let Some(mut s) = keep {
            s.set_pane(PaneValues::TopLeft);
            v.set_selection(s);
        }
        Ok(())
    }

    /// The pane of an unfrozen split of sheet `si` at `rows` and `cols` from the top left cell
    /// shown, as Excel writes it: (xSplit, ySplit, topLeftCell); None for no split.
    pub fn split_pane(
        &mut self,
        si: usize,
        rows: f64,
        cols: f64,
    ) -> Result<Option<(f64, f64, CellRef)>> {
        let saved = self
            .file
            .sheet(si)
            .map_err(|e| e.to_string())?
            .sheets_views()
            .clone();
        self.set_split(si, rows, cols, false)?;
        let ws = self.file.sheet_mut(si).map_err(|e| e.to_string())?;
        let out = first(ws).and_then(|v| v.pane()).map(|p| {
            (
                p.horizontal_split(),
                p.vertical_split(),
                cell_of(&p.top_left_cell().to_string()).unwrap_or(CellRef::new(0, 0)),
            )
        });
        *ws.sheet_views_mut() = saved;
        Ok(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn n(v: f64) -> Val {
        Val::Num(v)
    }

    #[test]
    fn the_window_is_kept_and_saved_with_the_workbook() {
        let mut b = Book::new_book();
        b.add_sheet(1, Some("Two")).unwrap();
        let w = b.window_of(0).unwrap();
        assert_eq!(w["zoom"], 100);
        assert_eq!(w["view"], 1);
        assert_eq!(w["frozen"], false);
        assert_eq!(w["activeCell"], json!([1, 1]));
        b.set_window(0, "zoom", &[n(85.0)]).unwrap();
        b.set_window(0, "freeze", &[n(2.0), n(1.0)]).unwrap();
        b.set_window(
            0,
            "select",
            &[n(5.0), n(2.0), n(6.0), n(3.0), n(6.0), n(3.0)],
        )
        .unwrap();
        // The page break preview keeps its own zoom (60 at first), the normal view its own.
        b.set_window(1, "view", &[n(2.0)]).unwrap();
        assert_eq!(b.window_of(1).unwrap()["zoom"], 60);
        b.set_window(1, "zoom", &[n(70.0)]).unwrap();
        b.set_window(1, "view", &[n(1.0)]).unwrap();
        assert_eq!(b.window_of(1).unwrap()["zoom"], 100);
        b.set_window(1, "view", &[n(2.0)]).unwrap();
        b.set_window(1, "gridlines", &[Val::Bool(false)]).unwrap();
        b.set_window(1, "scroll", &[n(10.0), n(1.0)]).unwrap();
        assert!(b.set_window(1, "zoom", &[n(500.0)]).is_err());
        b.set_active_tab(1).unwrap();
        let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        assert_eq!(again.active_tab(), 1);
        let w = again.window_of(0).unwrap();
        assert_eq!(w["zoom"], 85);
        assert_eq!(w["frozen"], true);
        assert_eq!(
            (w["splitRow"].clone(), w["splitColumn"].clone()),
            (json!(2), json!(1))
        );
        assert_eq!(
            (w["scrollRow"].clone(), w["scrollColumn"].clone()),
            (json!(3), json!(2))
        );
        assert_eq!(w["activeCell"], json!([6, 3]));
        assert_eq!(w["selection"], json!([5, 2, 6, 3]));
        let w = again.window_of(1).unwrap();
        assert_eq!(
            (w["view"].clone(), w["zoom"].clone()),
            (json!(2), json!(70))
        );
        assert_eq!(w["gridlines"], false);
        assert_eq!(w["scrollRow"], 10);
        // Unfrozen, the panes go and the selection stays.
        again.set_window(0, "freeze", &[n(0.0), n(0.0)]).unwrap();
        let w = again.window_of(0).unwrap();
        assert_eq!(w["frozen"], false);
        assert_eq!(w["activeCell"], json!([6, 3]));
    }

    #[test]
    fn a_filtered_table_puts_the_sheet_in_filter_mode() {
        let mut b = Book::new_book();
        let mut t = umya_spreadsheet::structs::Table::new("T1", ("A1", "B6"));
        t.auto_filter_mut().range_mut().set_range("A1:B6");
        let mut c = umya_spreadsheet::structs::FilterColumn::default();
        c.set_column_id(0);
        c.set_values(vec!["x0".into()], false);
        t.auto_filter_mut().add_filter_column(c);
        b.file.sheet_mut(0).unwrap().add_table(t);
        b.set_hidden(0, false, 2, 2, true).unwrap();
        assert!(b.filter_mode(0));
        b.show_all(0).unwrap();
        assert!(!b.filter_mode(0));
        assert_eq!(b.hidden(0, false, 2, 2), Some(false));
    }

    /// The pane of a split as Excel 2021 writes it (measured with rows of 18.75 pt and columns
    /// of 8.38 characters, 游ゴシック 11).
    fn split_of(b: &Book) -> (f64, f64, String) {
        let ws = b.file.sheet(0).unwrap();
        let p = first(ws).unwrap().pane().unwrap();
        (
            p.horizontal_split(),
            p.vertical_split(),
            p.top_left_cell().to_string(),
        )
    }

    #[test]
    fn a_split_is_saved_where_excel_puts_its_lines() {
        let mut b = Book::new_book();
        b.file
            .sheet_mut(0)
            .unwrap()
            .sheet_format_properties_mut()
            .set_default_row_height(18.75);
        b.set_window(0, "split", &[n(3.0), n(2.0)]).unwrap();
        assert_eq!(split_of(&b), (2595.0, 1500.0, "C4".into()));
        let w = b.window_of(0).unwrap();
        assert_eq!(
            (w["split"].clone(), w["frozen"].clone()),
            (json!(true), json!(false))
        );
        assert_eq!(
            (w["splitRow"].clone(), w["splitColumn"].clone()),
            (json!(3), json!(2))
        );
        assert_eq!(
            (w["splitVertical"].clone(), w["splitHorizontal"].clone()),
            (json!(56.25), json!(108.0))
        );
        // At 85%, and scrolled to row 1000 (the row headings are wider).
        b.set_window(0, "zoom", &[n(85.0)]).unwrap();
        b.set_window(0, "scroll", &[n(1000.0), n(1.0)]).unwrap();
        b.set_window(0, "split", &[n(3.0), n(2.0)]).unwrap();
        assert_eq!(split_of(&b), (2325.0, 1260.0, "C1003".into()));
        b.set_window(0, "zoom", &[n(100.0)]).unwrap();
        b.set_window(0, "scroll", &[n(1.0), n(1.0)]).unwrap();
        // Within a row: a part of it, in whole pixels (2.5 rows of 25 px: 63 px).
        b.set_window(0, "split", &[n(2.5), n(0.0)]).unwrap();
        assert_eq!(b.window_of(0).unwrap()["splitRow"], json!(2.52));
        // In points (SplitVertical / SplitHorizontal): whole pixels below them.
        b.set_window(0, "splitPoints", &[n(100.0), n(50.0)])
            .unwrap();
        assert_eq!(split_of(&b), (1425.0, 2370.0, "A6".into()));
        // Frozen at the split, and split there again when no longer frozen.
        b.set_window(0, "split", &[n(3.0), n(2.0)]).unwrap();
        b.set_window(0, "freeze", &[n(3.0), n(2.0)]).unwrap();
        let ws = b.file.sheet(0).unwrap();
        assert!(matches!(
            first(ws).unwrap().pane().unwrap().state(),
            PaneStateValues::FrozenSplit
        ));
        b.set_window(0, "freeze", &[n(0.0), n(0.0)]).unwrap();
        assert_eq!(split_of(&b), (2595.0, 1500.0, "C4".into()));
        // Saved and read again.
        let again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        assert_eq!(again.window_of(0).unwrap()["splitRow"], json!(3));
        b.set_window(0, "split", &[n(0.0), n(0.0)]).unwrap();
        assert_eq!(b.window_of(0).unwrap()["split"], json!(false));
    }
}
