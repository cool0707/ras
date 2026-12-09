//! What a chart takes from the cells: the series of a range of data as Excel's `SetSourceData`
//! (and 挿入 > グラフ) makes them, and the values of the cells a series refers to (the cache a
//! chart keeps of them).

use std::collections::HashMap;

use gridcraft_core::{CellRef, RangeRef};

use super::{Book, Result, Val};
use crate::patch::ChartSeries;
use crate::view::chart::Point;

/// What a cell is to a chart's data.
#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Empty,
    Number,
    Date,
    Text,
}

/// `Sheet1!$B$2:$B$5` (`$B$2` for one cell), the sheet quoted as formulas quote it.
fn reference(sheet: &str, r: RangeRef) -> String {
    let cell = |c: CellRef| format!("${}${}", gridcraft_core::col_to_letters(c.col), c.row + 1);
    let area = if r.is_single() {
        cell(r.start)
    } else {
        format!("{}:{}", cell(r.start), cell(r.end))
    };
    format!("{}!{area}", gridcraft_core::addr::quote_sheet(sheet))
}

impl Book {
    /// The series of a chart of the cells `range` of sheet `si`, and whether they are its rows.
    ///
    /// As Excel 2021 takes them: a first row with a text right of its first cell holds the
    /// names (of series in columns) and a first column with a text or a date below it the
    /// categories; an empty top left cell makes both headings. The series are the columns of
    /// the data unless it is wider than tall (`by_rows` None), or as `by_rows` says. `xy` (a
    /// scatter chart): without a column of categories, the first column of the data is the x
    /// values of the others.
    pub(crate) fn chart_series(
        &mut self,
        si: usize,
        range: RangeRef,
        by_rows: Option<bool>,
        xy: bool,
    ) -> (Vec<ChartSeries>, bool) {
        let sheet = self.sheet_name(si).unwrap_or_default().to_string();
        let kinds: HashMap<(u32, u32), Kind> = self
            .cells(si, range)
            .unwrap_or_default()
            .into_iter()
            .map(|c| {
                let kind = match c.value {
                    Val::Empty => Kind::Empty,
                    Val::Num(_) => Kind::Number,
                    Val::Date(_) => Kind::Date,
                    _ => Kind::Text,
                };
                ((c.at.row, c.at.col), kind)
            })
            .collect();
        let kind = |r: u32, c: u32| kinds.get(&(r, c)).copied().unwrap_or(Kind::Empty);
        let (r0, c0, r1, c1) = (
            range.start.row,
            range.start.col,
            range.end.row,
            range.end.col,
        );
        let (h, w) = (range.height(), range.width());
        let corner = h > 1 && w > 1 && kind(r0, c0) == Kind::Empty;
        let from = if w > 1 { c0 + 1 } else { c0 };
        let mut head_row = h > 1 && (corner || (from..=c1).any(|c| kind(r0, c) == Kind::Text));
        let top = r0 + u32::from(head_row);
        let mut head_col =
            w > 1 && (corner || (top..=r1).any(|r| matches!(kind(r, c0), Kind::Text | Kind::Date)));
        // (Headings alone are data.)
        if head_row && top > r1 {
            head_row = false;
        }
        if head_col && c0 + 1 > c1 {
            head_col = false;
        }
        let (top, left) = (r0 + u32::from(head_row), c0 + u32::from(head_col));
        let rows = by_rows.unwrap_or((r1 - top + 1) < (c1 - left + 1));
        let at = |r: u32, c: u32| RangeRef::cell(CellRef::new(r, c));
        let span = |a: (u32, u32), b: (u32, u32)| {
            reference(
                &sheet,
                RangeRef::new(CellRef::new(a.0, a.1), CellRef::new(b.0, b.1)),
            )
        };
        let mut out = Vec::new();
        if rows {
            // (The x values of a scatter chart: the first row of the data.)
            let x_row = (xy && !head_row && r1 > top).then_some(top);
            for r in top..=r1 {
                if x_row == Some(r) {
                    continue;
                }
                out.push(ChartSeries {
                    name: head_col.then(|| reference(&sheet, at(r, c0))),
                    cats: match x_row {
                        Some(x) => Some(span((x, left), (x, c1))),
                        None => head_row.then(|| span((r0, left), (r0, c1))),
                    },
                    vals: span((r, left), (r, c1)),
                });
            }
        } else {
            let x_col = (xy && !head_col && c1 > left).then_some(left);
            for c in left..=c1 {
                if x_col == Some(c) {
                    continue;
                }
                out.push(ChartSeries {
                    name: head_row.then(|| reference(&sheet, at(r0, c))),
                    cats: match x_col {
                        Some(x) => Some(span((top, x), (r1, x))),
                        None => head_col.then(|| span((top, c0), (r1, c0))),
                    },
                    vals: span((top, c), (r1, c)),
                });
            }
        }
        (out, rows)
    }

    /// The cells a series of a chart refers to (`Sheet1!$B$2:$B$5`; several areas in
    /// parentheses), as the chart reads them: down a column or along a row (of an area more than
    /// one cell wide and tall, its last column or row). None when they cannot be read (another
    /// workbook, a sheet that is not there, a name).
    pub(crate) fn chart_points(&mut self, si: usize, reference: &str) -> Option<Vec<Point>> {
        let text = reference.trim().trim_start_matches('=');
        let text = text
            .strip_prefix('(')
            .and_then(|t| t.strip_suffix(')'))
            .unwrap_or(text);
        let mut out = Vec::new();
        for area in text.split(',') {
            let (sheet, body) = gridcraft_core::split_sheet(area.trim());
            let at = match sheet {
                Some(s) => self.sheet_index(&s)?,
                None => si,
            };
            let range = RangeRef::parse(&body.replace('$', "")).filter(|r| r.count() <= 100_000)?;
            let cells = self.cells(at, range).ok()?;
            let by: HashMap<(u32, u32), Point> = cells
                .into_iter()
                .map(|c| {
                    let point = Point {
                        number: match c.value {
                            Val::Num(x) | Val::Date(x) => Some(x),
                            _ => None,
                        },
                        text: c.text,
                        format: c.number_format,
                    };
                    ((c.at.row, c.at.col), point)
                })
                .collect();
            let get = |r: u32, c: u32| by.get(&(r, c)).cloned().unwrap_or_default();
            if range.width() == 1 || range.height() >= range.width() {
                out.extend((range.start.row..=range.end.row).map(|r| get(r, range.end.col)));
            } else {
                out.extend((range.start.col..=range.end.col).map(|c| get(range.end.row, c)));
            }
        }
        Some(out)
    }
}

impl Book {
    /// An edit of the file made when the workbook is saved (`edit`: one of `ras book edit`,
    /// without its sheet, or a list of them), for sheet `si` under the key `key`; None takes the
    /// one of that key away. The stand-in's charts, shapes and controls are saved so: the
    /// workbook itself holds no drawings. The edits are made in the order they were first given,
    /// those of keys starting with `chart` first, those starting with `order` (the order of the
    /// objects drawn over one another) last.
    pub fn set_saved_op(
        &mut self,
        si: usize,
        key: &str,
        edit: Option<serde_json::Value>,
    ) -> Result<()> {
        self.check_sheet(si)?;
        let uid = self.model.sheet(si).expect("checked").uid.get();
        let at = self
            .saved_ops
            .iter()
            .position(|(s, k, _)| *s == uid && k == key);
        match (at, edit) {
            (Some(i), Some(edit)) => self.saved_ops[i].2 = edit,
            (Some(i), None) => {
                self.saved_ops.remove(i);
            }
            (None, Some(edit)) => self.saved_ops.push((uid, key.to_string(), edit)),
            (None, None) => {}
        }
        Ok(())
    }

    /// Keeps the VML drawings of the sheets of the file `data` that hold controls (put back
    /// into the saved file: [`crate::patch::controls::restore_vml`]).
    pub(super) fn read_kept_vml(&mut self, data: &[u8]) {
        self.kept_vml = crate::patch::controls::vml_with_controls(data)
            .into_iter()
            .filter_map(|(name, vml)| {
                let sheet = self.model.sheets.iter().find(|s| s.name == name)?;
                Some((sheet.uid.get(), vml))
            })
            .collect();
    }

    /// The bytes of the saved file with the controls of its VML drawings put back and the
    /// edits of `set_saved_op` made (those of sheets that are no longer there left out).
    pub(super) fn write_saved_ops(&self, bytes: Vec<u8>) -> Result<Vec<u8>> {
        let name_of = |uid: u64| {
            self.model
                .sheets
                .iter()
                .find(|s| s.uid.get() == uid)
                .map(|s| s.name.clone())
        };
        let mut bytes = bytes;
        for (uid, vml) in &self.kept_vml {
            if let Some(name) = name_of(*uid) {
                bytes = crate::patch::controls::restore_vml(&bytes, &name, vml)?;
            }
        }
        // (Those of the charts first: they find a chart of the file by the name it had.)
        let mut first = Vec::new();
        let mut list = Vec::new();
        let mut last = Vec::new();
        for (uid, key, edit) in &self.saved_ops {
            let Some(name) = name_of(*uid) else {
                continue;
            };
            let to = if key.starts_with("chart") {
                &mut first
            } else if key.starts_with("order") {
                &mut last
            } else {
                &mut list
            };
            let edits = match edit {
                serde_json::Value::Array(a) => a.clone(),
                e => vec![e.clone()],
            };
            for mut edit in edits {
                edit["sheet"] = serde_json::Value::String(name.clone());
                to.push(edit);
            }
        }
        first.extend(list);
        first.extend(last);
        let list = first;
        if list.is_empty() {
            return Ok(bytes);
        }
        let ops = crate::patch::parse_ops(&serde_json::Value::Array(list), None)?;
        crate::patch::apply(&bytes, &ops)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn charts_given_to_the_workbook_are_saved_with_it() {
        let mut b = book();
        let edit = serde_json::json!({ "op": "chart", "type": "line", "source": "A1:D5", "name": "売上", "at": "F2" });
        b.set_saved_op(0, "chart:2", Some(edit.clone())).unwrap();
        b.set_saved_op(0, "chart:3", Some(edit)).unwrap();
        b.set_saved_op(0, "chart:3", None).unwrap();
        b.rename_sheet(0, "データ").unwrap();
        let bytes = b.to_bytes().unwrap();
        let shapes = crate::view::shapes_state(&bytes, &["データ".to_string()]);
        let all = shapes["データ"].as_array().unwrap();
        let list: Vec<_> = all.iter().filter(|o| o["kind"] == "chart").collect();
        assert_eq!(list.len(), 1, "{shapes}");
        assert_eq!(list[0]["name"], "売上");
        assert_eq!(list[0]["chart"]["type"], "line");
        assert_eq!(list[0]["chart"]["series"][0]["values"], "データ!$B$2:$B$5");
    }

    #[test]
    fn the_controls_of_the_file_are_saved_with_it() {
        // XlsxWriter's button, kept in VML alone with a note's box (umya-spreadsheet writes the
        // VML of the notes alone, numbered from 1025: the button's number).
        let data = include_bytes!("../../tests/data/edit.xlsm");
        let mut b = Book::open_bytes(data).unwrap();
        let bytes = b.to_bytes().unwrap();
        let state = crate::view::controls_state(&bytes, &["Data".to_string()]);
        let list = state["Data"].as_array().unwrap();
        assert_eq!(list.len(), 1, "{state}");
        assert_eq!(list[0]["macro"], "say_hello", "{state}");
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
        let mut vml = String::new();
        std::io::Read::read_to_string(
            &mut zip.by_name("xl/drawings/vmlDrawing1.vml").unwrap(),
            &mut vml,
        )
        .unwrap();
        assert_eq!(vml.matches("id=\"_x0000_s1025\"").count(), 1, "{vml}");
        assert!(vml.contains("ObjectType=\"Note\"") && vml.contains("ObjectType=\"Button\""));
        // (Saved again, as it is.)
        let mut again = Book::open_bytes(&bytes).unwrap();
        let twice = again.to_bytes().unwrap();
        let state = crate::view::controls_state(&twice, &["Data".to_string()]);
        assert_eq!(state["Data"].as_array().unwrap().len(), 1, "{state}");
    }

    #[test]
    fn the_page_draws_the_objects_as_the_program_left_them() {
        // The edits the stand-in gives with the state of the controls (`[edits]`).
        let data = include_bytes!("../../tests/data/edit.xlsm");
        let mut b = Book::open_bytes(data).unwrap();
        let controls = serde_json::json!({ "[edits]": [
            { "op": "shape", "sheet": "Data", "shape": "ellipse", "name": "足した円", "id": 9, "at": "A1", "dx": 10, "dy": 10, "width": 50, "height": 50 },
            { "op": "object", "sheet": "Data", "id": 9, "rotation": 45 },
            { "op": "object", "sheet": "Data", "shape": 1025, "hidden": true },
        ] });
        let page =
            crate::view::data_with(&mut b, "edit.xlsm", Some(data), None, None, Some(&controls))
                .unwrap();
        let objects = page["sheets"][0]["objects"].as_array().unwrap();
        let circle = objects
            .iter()
            .find(|o| o["name"] == "足した円")
            .unwrap_or_else(|| panic!("{objects:?}"));
        assert_eq!(circle["rot"], 45.0, "{circle}");
        // (The button hidden: not drawn.)
        assert!(!objects.iter().any(|o| o["shapeId"] == 1025), "{objects:?}");
        // Without edits: as the file has them.
        let page =
            crate::view::data_with(&mut b, "edit.xlsm", Some(data), None, None, None).unwrap();
        let objects = page["sheets"][0]["objects"].as_array().unwrap();
        assert!(!objects.iter().any(|o| o["name"] == "足した円"));
        assert!(objects.iter().any(|o| o["shapeId"] == 1025), "{objects:?}");
    }

    fn book() -> Book {
        let mut b = Book::new_book();
        let t = |s: &str| Val::Text(s.into());
        let rows = vec![
            vec![t("月"), t("東京"), t("大阪"), t("福岡")],
            vec![t("1月"), Val::Num(11.0), Val::Num(22.0), Val::Num(33.0)],
            vec![t("2月"), Val::Num(21.0), Val::Num(42.0), Val::Num(63.0)],
            vec![t("3月"), Val::Num(31.0), Val::Num(62.0), Val::Num(93.0)],
            vec![t("4月"), Val::Num(41.0), Val::Num(82.0), Val::Num(123.0)],
        ];
        b.set_values(0, RangeRef::parse("A1:D5").unwrap(), &rows)
            .unwrap();
        b
    }

    /// The series as `=SERIES(name,categories,values,n)` writes them.
    fn series(b: &mut Book, range: &str, by_rows: Option<bool>, xy: bool) -> (Vec<String>, bool) {
        let (list, rows) = b.chart_series(0, RangeRef::parse(range).unwrap(), by_rows, xy);
        let text = |s: &ChartSeries| {
            format!(
                "{},{},{}",
                s.name.clone().unwrap_or_default(),
                s.cats.clone().unwrap_or_default(),
                s.vals
            )
            .replace("Sheet1!", "")
        };
        (list.iter().map(text).collect(), rows)
    }

    #[test]
    fn the_series_of_a_range_are_excels() {
        let mut b = book();
        // (What `Chart.SetSourceData` of Excel 2021 gave for the same cells.)
        assert_eq!(
            series(&mut b, "A1:D5", None, false),
            (
                vec![
                    "$B$1,$A$2:$A$5,$B$2:$B$5".to_string(),
                    "$C$1,$A$2:$A$5,$C$2:$C$5".to_string(),
                    "$D$1,$A$2:$A$5,$D$2:$D$5".to_string(),
                ],
                false
            )
        );
        assert_eq!(
            series(&mut b, "A1:D5", Some(true), false).0[0],
            "$A$2,$B$1:$D$1,$B$2:$D$2"
        );
        // Numbers alone: no names, no categories; wider than tall, the rows.
        assert_eq!(
            series(&mut b, "B2:D5", Some(true), false).0[3],
            ",,$B$5:$D$5"
        );
        assert_eq!(
            series(&mut b, "B2:D3", None, false),
            (
                vec![",,$B$2:$D$2".to_string(), ",,$B$3:$D$3".to_string()],
                true
            )
        );
        assert_eq!(
            series(&mut b, "A2:D5", Some(true), false).0[0],
            "$A$2,,$B$2:$D$2"
        );
        assert_eq!(
            series(&mut b, "B1:D5", Some(true), false).0[0],
            ",$B$1:$D$1,$B$2:$D$2"
        );
        assert_eq!(
            series(&mut b, "A1:B5", Some(true), false).0[0],
            "$A$2,$B$1,$B$2"
        );
        assert_eq!(
            series(&mut b, "B2:B5", None, false),
            (vec![",,$B$2:$B$5".to_string()], false)
        );
        assert_eq!(
            series(&mut b, "A1:D2", Some(false), false).0[2],
            "$D$1,$A$2,$D$2"
        );
        // A scatter chart of numbers: the first column is x.
        assert_eq!(
            series(&mut b, "B2:D5", Some(false), true).0,
            [",$B$2:$B$5,$C$2:$C$5", ",$B$2:$B$5,$D$2:$D$5"]
        );
        let points = b.chart_points(0, "Sheet1!$B$2:$B$5").unwrap();
        assert_eq!(
            points.iter().map(|p| p.number).collect::<Vec<_>>(),
            [Some(11.0), Some(21.0), Some(31.0), Some(41.0)]
        );
        assert_eq!(
            b.chart_points(0, "Sheet1!$A$2:$A$3").unwrap()[1].text,
            "2月"
        );
        assert!(b.chart_points(0, "Nope!$A$1").is_none());
    }
}
