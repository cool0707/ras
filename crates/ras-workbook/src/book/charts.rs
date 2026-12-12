//! What a chart takes from the cells: the series of a range of data as Excel's `SetSourceData`
//! (and 挿入 > グラフ) makes them, and the values of the cells a series refers to (the cache a
//! chart keeps of them).

use std::collections::HashMap;

use gridcraft_core::RangeRef;
use umya_spreadsheet::drawingml::chart_spec::{SourceCell, series_of_source};

use super::{Book, Result, Val};
use crate::patch::{ChartKind, ChartSeries};
use crate::view::chart::Point;

impl Book {
    /// The series of a chart of the kind `kind` of the cells `range` of sheet `si`, and whether
    /// they are its rows: as Excel 2021 takes them
    /// (`umya_spreadsheet::drawingml::chart_spec::series_of_source`), of the cells as they are
    /// now.
    pub(crate) fn chart_series(
        &mut self,
        si: usize,
        range: RangeRef,
        by_rows: Option<bool>,
        kind: ChartKind,
    ) -> (Vec<ChartSeries>, bool) {
        let sheet = self.sheet_name(si).unwrap_or_default().to_string();
        let kinds: HashMap<(u32, u32), SourceCell> = self
            .cells(si, range)
            .unwrap_or_default()
            .into_iter()
            .map(|c| {
                let kind = match c.value {
                    Val::Empty => SourceCell::Empty,
                    Val::Num(_) => SourceCell::Number,
                    Val::Date(_) => SourceCell::Date,
                    _ => SourceCell::Text,
                };
                ((c.at.row, c.at.col), kind)
            })
            .collect();
        series_of_source(&sheet, range, by_rows, kind, &|r, c| {
            kinds.get(&(r, c)).copied().unwrap_or(SourceCell::Empty)
        })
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
        let uid = self.uid(si);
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

    /// The bytes of the saved file with the edits made on it when it is saved (`ops_for_file`:
    /// those of `set_saved_op`, and the cells the controls edited are linked to) made.
    pub(super) fn write_saved_ops(bytes: Vec<u8>, ops: &[crate::patch::Op]) -> Result<Vec<u8>> {
        if ops.is_empty() {
            return Ok(bytes);
        }
        crate::patch::apply(&bytes, ops)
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
        // The objects edited on the program's workbook: the workbook counts the edits of each
        // sheet (`objects_rev`), and the page draws the objects of those sheets from its model.
        let data = include_bytes!("../../tests/data/edit.xlsm");
        let mut b = Book::open_bytes(data).unwrap();
        // Without edits: as the file the page was given has them.
        assert_eq!(b.objects_rev(0), 0);
        let page =
            crate::view::data_with(&mut b, "edit.xlsm", Some(data), None, None, None).unwrap();
        let objects = page["sheets"][0]["objects"].as_array().unwrap();
        assert!(!objects.iter().any(|o| o["name"] == "足した円"));
        assert!(objects.iter().any(|o| o["shapeId"] == 1025), "{objects:?}");
        b.edit_objects(
            0,
            &serde_json::json!([
                { "op": "shape", "shape": "ellipse", "name": "足した円", "id": 9, "at": "A1", "dx": 10, "dy": 10, "width": 50, "height": 50 },
                { "op": "object", "id": 9, "rotation": 45 },
                { "op": "object", "shape": 1025, "hidden": true },
            ]),
        )
        .unwrap();
        assert_eq!(b.objects_rev(0), 1);
        assert_eq!(b.objects_edited(), [("Data".to_string(), 1)]);
        let page =
            crate::view::data_with(&mut b, "edit.xlsm", Some(data), None, None, None).unwrap();
        let objects = page["sheets"][0]["objects"].as_array().unwrap();
        let circle = objects
            .iter()
            .find(|o| o["name"] == "足した円")
            .unwrap_or_else(|| panic!("{objects:?}"));
        assert_eq!(circle["rot"], 45.0, "{circle}");
        // (The button hidden: not drawn.)
        assert!(!objects.iter().any(|o| o["shapeId"] == 1025), "{objects:?}");
        // The value of a control alone: counted as no change of the objects (the page draws it
        // from the state the program gives of its controls).
        let done = b
            .edit_objects(
                0,
                &serde_json::json!({ "op": "control", "control": "checkBox", "at": "F4" }),
            )
            .unwrap();
        assert_eq!(b.objects_rev(0), 2);
        b.edit_objects(
            0,
            &serde_json::json!({ "op": "object", "shape": done["ids"][0], "checked": true }),
        )
        .unwrap();
        assert_eq!(b.objects_rev(0), 2);
        // Rows inserted above the objects move them in the model: drawn from it again.
        let before = b.objects_rev(0);
        b.insert_cells(
            0,
            gridcraft_core::RangeRef::parse("1:2").unwrap(),
            false,
            false,
        )
        .unwrap();
        assert_eq!(b.objects_rev(0), before + 1);
        // A workbook read of what this one wrote is told the sheets changed.
        let mut read = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
        assert!(read.objects_edited().is_empty());
        let controls = serde_json::json!({ "[edits]": [{ "sheet": "Data", "edits": 3 }] });
        crate::view::mark_edited(&mut read, Some(&controls));
        crate::view::mark_edited(&mut read, Some(&controls));
        assert_eq!(read.objects_edited(), [("Data".to_string(), 1)]);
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
        let kind = if xy {
            ChartKind::Scatter
        } else {
            ChartKind::Column
        };
        let (list, rows) = b.chart_series(0, RangeRef::parse(range).unwrap(), by_rows, kind);
        let text = |s: &ChartSeries| {
            let name = match &s.name {
                Some(crate::patch::SeriesName::Cells(r)) => r.clone(),
                _ => String::new(),
            };
            let cats = match &s.cats {
                Some(crate::patch::Categories::Cells(r)) => r.clone(),
                _ => String::new(),
            };
            format!("{name},{cats},{}", s.vals).replace("Sheet1!", "")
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
