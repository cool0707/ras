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
        let zoom = match v.zoom_scale() {
            z @ 10..=400 => z,
            _ => match view_zoom(v, view) {
                z @ 10..=400 => z,
                _ => default_zoom(view),
            },
        };
        let top = cell_of(v.top_left_cell()).unwrap_or(CellRef::new(0, 0));
        let (rows, cols, frozen, pane_top) = panes(v);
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
            "splitRow": rows,
            "splitColumn": cols,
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
                v.set_zoom_scale(z as u32);
                set_view_zoom(v, &view, z as u32);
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
                    // Each view keeps its own zoom.
                    let z = v.zoom_scale();
                    if (10..=400).contains(&z) {
                        set_view_zoom(v, &old, z);
                    }
                    let z = match view_zoom(v, &next) {
                        z @ 10..=400 => z,
                        _ => default_zoom(&next),
                    };
                    v.set_view(next);
                    v.set_zoom_scale(z);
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
                let mut pane = Pane::default();
                pane.set_vertical_split(rows as f64);
                pane.set_horizontal_split(cols as f64);
                let mut at = Coordinate::default();
                at.set_coordinate(CellRef::new(top.row + rows, top.col + cols).a1());
                pane.set_top_left_cell(at);
                pane.set_active_pane(active_pane.clone());
                pane.set_state(PaneStateValues::Frozen);
                v.set_pane(pane);
                v.selection_mut().clear();
                if let Some(mut s) = keep {
                    s.set_pane(active_pane);
                    v.set_selection(s);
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
}
