//! The edits made on the model (`apply_on_model`) give the workbook the edits made on the file
//! (`apply`) give: the same cells, values, formulas and formats, merged cells, rows, columns and
//! filter.

use super::*;
use crate::book::snapshot::Styles;

/// The edits of each case, made both ways on the workbook of the tests.
const CASES: &[&str] = &[
    r##"{"op":"set","range":"C2","text":"7"}"##,
    r##"{"op":"set","range":"A12","text":" a\r\nb\n c "}"##,
    r##"[{ "op": "set", "range": "H2", "text": "=SEQUENCE(3)" }]"##,
    r##"[{ "op": "set", "range": "H2", "text": "=1+1" }]"##,
    r##"{"op":"clear","range":"E2:E3"}"##,
    r##"{"op":"values","at":"G10","rows":[["a","1"],["=G10&\"x\"",""]]}"##,
    r##"{"op":"insert","range":"2:2"}"##,
    r##"{"op":"insert","range":"3:4"}"##,
    r##"[{"op":"delete","range":"10:10"},{"op":"delete","range":"3:3"}]"##,
    r##"{"op":"insert","range":"B:B"}"##,
    r##"{"op":"delete","range":"C:C"}"##,
    r##"{"op":"delete","range":"A2:A3","shift":"left"}"##,
    r##"{"op":"insert","range":"E2:E3","shift":"down"}"##,
    r##"{"op":"copy","from":"C2:C3","to":"G2:H5"}"##,
    r##"{"op":"move","from":"A6:D6","to":"A20"}"##,
    r##"{"op":"copy","sheet":"Summary","fromSheet":"Data","from":"A2:B3","to":"D1"}"##,
    r##"{"op":"fill","range":"D5:D7"}"##,
    r##"{"op":"format","range":"A2:B3","set":{"bold":true,"fill":"#FFFF00","color":"#FF0000","border":"all","align":"center","fontSize":14}}"##,
    r##"{"op":"format","range":"C2","set":{"numberFormat":"0.00"}}"##,
    r##"{"op":"format","range":"E:E","set":{"italic":true}}"##,
    r##"{"op":"format","range":"A2:B3","set":{"border":{"preset":"topDoubleBottom","line":"dashed","color":"#FF0000"}}}"##,
    r##"{"op":"clearFormats","range":"A2:B2"}"##,
    r##"[{"op":"hide","range":"5:5","hidden":true},{"op":"size","range":"B:B","px":0}]"##,
    r##"{"op":"size","range":"4:6","px":30}"##,
    r##"{"op":"size","range":"B:C","px":120}"##,
    r##"[{"op":"format","range":"C2","set":{"wrap":true}},{"op":"fit","range":"2:2"}]"##,
    r##"{"op":"fit","range":"G1:G5","columns":true}"##,
    r##"{"op":"merge","range":"A2:B3"}"##,
    r##"{"op":"sort","range":"B3","by":"B","desc":true}"##,
    r##"[{"op":"values","at":"G1","rows":[["1","第1回","2026/4/1","a","=C1*2","No.008"],["3","第2回","2026/4/3","b","","No.009"]]},{"op":"autofill","from":"G1:L2","to":"G1:L6"}]"##,
    r##"{"op":"pasteSpecial","from":"B2:C3","to":"F10","paste":"values","transpose":true}"##,
    r##"{"op":"pasteSpecial","from":"C2:C3","to":"B2:B3","paste":"values","operation":"multiply"}"##,
    r##"{"op":"removeDuplicates","range":"A1:C5","columns":["C"],"header":true}"##,
    r##"{"op":"standardWidth","width":12}"##,
    r##"[{"op":"hide","range":"5:5","hidden":true},{"op":"hide","range":"A:A","hidden":true},{"op":"merge","range":"A2:B3"},{"op":"unmerge","range":"A8"}]"##,
    r##"[{"op":"group","range":"2:5"},{"op":"group","range":"3:4"},{"op":"group","range":"B:C"}]"##,
    r##"[{"op":"group","range":"2:5"},{"op":"outline","range":"6:6","show":false}]"##,
    r##"[{"op":"group","range":"2:5"},{"op":"group","range":"B:C"},{"op":"outline","rowLevels":1,"columnLevels":1}]"##,
    r##"[{"op":"group","range":"2:5"},{"op":"outline","clear":true}]"##,
    r##"[{"op":"values","at":"G1","rows":[["a,1"],["b,2"],["c,3"]]},{"op":"textToColumns","range":"G1:G3","comma":true}]"##,
    r##"[{"op":"values","at":"G2","rows":[["ab12"]]},{"op":"textToColumns","range":"G2","to":"K5","fixedWidth":[2],"formats":["text","skip"]}]"##,
    r##"{"op":"validate","range":"A2"}"##,
    r##"{"op":"filter","off":true}"##,
    r##"[{"op":"filter","off":true},{"op":"filter","range":"A1:D5"}]"##,
    r##"{"op":"filterBy","column":"A","values":["りんご","もも"]}"##,
    r##"[{"op":"filterBy","column":"A","values":["りんご"]},{"op":"filterBy","column":"A","clear":true}]"##,
    r##"{"op":"filterBy","column":"B","criteria":[[">=","100"],["<","400"]]}"##,
    r##"{"op":"filterBy","column":"D","top":1}"##,
];

/// The edits of the sheets of each case, made both ways.
const SHEET_CASES: &[&str] = &[
    r##"{"op":"tabColor","color":"#FF0000"}"##,
    r##"[{"op":"tabColor","color":"#00FF00"},{"op":"tabColor"}]"##,
    r##"{"op":"sheetVisible","visible":false}"##,
    r##"{"op":"moveSheet","before":null}"##,
    r##"{"op":"moveSheet","sheet":"Summary","before":"Data"}"##,
    r##"{"op":"printArea","range":"A1:C5,E1:F2"}"##,
    r##"[{"op":"printArea","range":"A1:C5"},{"op":"printArea","off":true}]"##,
    r##"{"op":"pageSetup","orientation":"landscape","paperSize":9,"margins":{"left":1,"top":2},"header":{"center":"&P / &N"},"titleRows":"1:2","printGridlines":true}"##,
    r##"{"op":"pageSetup","fitToPages":{"wide":1,"tall":0},"centerHorizontally":true}"##,
    r##"[{"op":"pageBreak","at":"C10"},{"op":"pageBreak","at":"A20"}]"##,
    r##"[{"op":"pageBreak","at":"C10"},{"op":"pageBreak","at":"C10","off":true}]"##,
    r##"[{"op":"pageBreak","at":"C10"},{"op":"pageBreak","reset":true}]"##,
    r##"[{"op":"pageBreak","at":"A10"},{"op":"pageBreak","move":"row","from":"A10","to":"A5"}]"##,
    r##"{"op":"protect","password":"abc","allow":["formatCells","sort","selectUnlockedCells"]}"##,
    r##"[{"op":"protect"},{"op":"protect","on":false}]"##,
    r##"{"op":"protect","allow":[]}"##,
    r##"{"op":"protectWorkbook","password":"x"}"##,
    r##"[{"op":"protectWorkbook"},{"op":"protectWorkbook","on":false}]"##,
    r##"{"op":"freeze","at":"B3"}"##,
    r##"{"op":"freeze","at":"A2"}"##,
    r##"[{"op":"freeze","at":"C2"},{"op":"freeze","off":true}]"##,
    r##"{"op":"split","at":"C4"}"##,
    r##"[{"op":"freeze","at":"B3"},{"op":"split","at":"D5"}]"##,
    r##"[{"op":"split","at":"C4"},{"op":"split","off":true}]"##,
    r##"{"op":"view","view":"pageBreakPreview","gridlines":false,"headings":false}"##,
    r##"[{"op":"view","zoom":150},{"op":"view","view":"pageLayout"},{"op":"view","view":"normal"}]"##,
];

#[test]
fn the_edits_of_the_sheets_made_on_the_model_are_those_made_on_the_file() {
    for case in SHEET_CASES {
        let ops = ops(case);
        assert!(ops.iter().all(on_model), "{case}");
        let mut by_file = Book::open_bytes(&apply(BOOK, &ops).unwrap()).unwrap();
        let mut by_model = Book::open_bytes(&apply_on_model(BOOK, &ops).unwrap()).unwrap();
        let state = |b: &mut Book| -> Vec<_> {
            (0..b.sheet_count())
                .map(|si| {
                    let breaks = b.page_breaks(si).unwrap();
                    (
                        b.sheet_name(si).map(str::to_string),
                        b.visible(si),
                        b.tab_color(si),
                        {
                            // (Unfrozen, the window keeps its active cell, as Excel keeps it; the
                            // file's way goes back to A1.)
                            let mut w = b.window_of(si).unwrap();
                            if case.contains(r#""off":true"#) && case.contains("freeze") {
                                w["activeCell"] = Json::Null;
                                w["selection"] = Json::Null;
                            }
                            w
                        },
                        b.page_setup(si).unwrap(),
                        (breaks["manualRows"].clone(), breaks["manualCols"].clone()),
                    )
                })
                .collect()
        };
        assert_eq!(state(&mut by_file), state(&mut by_model), "{case}");
        assert_eq!(
            super::super::protections(by_file.workbook()),
            super::super::protections(by_model.workbook()),
            "{case}"
        );
        assert_eq!(
            by_file.book_protection(),
            by_model.book_protection(),
            "{case}"
        );
        let names = |b: &Book| {
            let mut n: Vec<String> = b
                .workbook()
                .defined_names()
                .iter()
                .map(|d| {
                    format!(
                        "{} {:?} {}",
                        d.name(),
                        d.has_local_sheet_id().then(|| d.local_sheet_id()),
                        d.text()
                    )
                })
                .collect();
            n.sort();
            n
        };
        assert_eq!(names(&by_file), names(&by_model), "{case}");
    }
}

/// What the workbook file `bytes` holds, read back, and its default format.
fn read(
    bytes: &[u8],
    styles: &mut Styles,
) -> (crate::book::snapshot::Snapshot, umya_spreadsheet::Style) {
    let mut book = Book::open_bytes_as(bytes, false).unwrap();
    let normal = book.workbook().normal_style();
    (book.snapshot(styles, &[]), normal)
}

/// A format as it shows: the default format for none, the code of its number format (not its
/// number: a built-in one may be in the file as one of its own).
fn shown(styles: &Styles, id: usize, normal: &umya_spreadsheet::Style) -> String {
    let Some(style) = styles.get(id) else {
        return String::new();
    };
    let mut style = if *style == umya_spreadsheet::Style::default() {
        normal.clone()
    } else {
        style.clone()
    };
    let code = style
        .numbering_format()
        .map(|n| n.format_code().to_string())
        .unwrap_or_else(|| "General".into());
    style.remove_number_format();
    format!("{style:?} {code}")
}

#[test]
fn the_edits_made_on_the_model_are_those_made_on_the_file() {
    let mut wrong = Vec::new();
    for case in CASES {
        let ops = ops(case);
        assert!(ops.iter().all(on_model), "{case}");
        let by_file = apply(BOOK, &ops).unwrap();
        let by_model = apply_on_model(BOOK, &ops).unwrap();
        let mut styles = Styles::default();
        let ((a, na), (b, nb)) = (read(&by_file, &mut styles), read(&by_model, &mut styles));
        let same_cell =
            |p: Option<&crate::book::snapshot::CellState>,
             q: Option<&crate::book::snapshot::CellState>| match (p, q) {
                (Some(p), Some(q)) => {
                    p.formula == q.formula
                        && p.value == q.value
                        && shown(&styles, p.style, &na) == shown(&styles, q.style, &nb)
                }
                (p, q) => p == q,
            };
        if a.names != b.names {
            wrong.push(format!("{case}: names {:?} / {:?}", a.names, b.names));
        }
        for (x, y) in a.sheets.iter().zip(&b.sheets) {
            let mut cells: Vec<_> = x
                .cells
                .keys()
                .chain(y.cells.keys())
                .filter(|at| !same_cell(x.cells.get(at), y.cells.get(at)))
                .map(|at| {
                    let (p, q) = (x.cells.get(at), y.cells.get(at));
                    let style = |c: Option<&crate::book::snapshot::CellState>| {
                        c.and_then(|c| styles.get(c.style))
                            .map(|s| format!("{s:?}"))
                    };
                    let (sp, sq) = (style(p), style(q));
                    let detail = match (&sp, &sq) {
                        (Some(a), Some(b)) if a != b => {
                            let at = a.bytes().zip(b.bytes()).take_while(|(x, y)| x == y).count();
                            let from = a.floor_char_boundary(at.saturating_sub(80));
                            let to = |s: &str| s.floor_char_boundary((at + 160).min(s.len()));
                            format!("\n  {}\n  {}", &a[from..to(a)], &b[from..to(b)])
                        }
                        _ => String::new(),
                    };
                    format!("{}: {p:?} / {q:?}{detail}", at.a1())
                })
                .collect();
            cells.sort();
            cells.dedup();
            cells.truncate(3);
            for c in cells {
                wrong.push(format!("{case}: {}!{c}", x.name));
            }
            let sorted = |m: &[RangeRef]| {
                let mut m = m.to_vec();
                m.sort_by_key(|r| (r.start.row, r.start.col));
                m
            };
            if sorted(&x.merges) != sorted(&y.merges) {
                wrong.push(format!(
                    "{case}: {} merges {:?} / {:?}",
                    x.name, x.merges, y.merges
                ));
            }
            // (A column given no width has the default width of RAS's default font on the model,
            // 游ゴシック 11pt, and that of Calibri 11pt on the file.)
            let col = |c: &crate::book::snapshot::ColState, n: &umya_spreadsheet::Style| {
                (c.hidden, shown(&styles, c.style, n), c.level, c.collapsed)
            };
            let same_cols = x.cols.len() == y.cols.len()
                && x.cols.iter().all(|(k, c)| {
                    y.cols.get(k).is_some_and(|d| {
                        col(c, &na) == col(d, &nb) && (!(c.sized && d.sized) || c.width == d.width)
                    })
                });
            if !same_cols || x.default_width != y.default_width {
                wrong.push(format!(
                    "{case}: {} columns {:?} / {:?}",
                    x.name, x.cols, y.cols
                ));
            }
            if x.rows != y.rows || x.default_height != y.default_height {
                wrong.push(format!(
                    "{case}: {} rows {:?} / {:?}",
                    x.name, x.rows, y.rows
                ));
            }
            if x.filter != y.filter {
                wrong.push(format!("{case}: {} filter", x.name));
            }
        }
    }
    assert!(wrong.is_empty(), "{}", wrong.join("\n"));
}
