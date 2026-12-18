//! The edits made on the model (`apply`) are written as the model holds them: the file read back
//! and written again gives the same cells, values, formulas and formats, merged cells, rows,
//! columns, filter and what the sheets have besides their cells.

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
    r##"[{"op":"set","sheet":"Summary","range":"B1","text":"=Total*10"},{"op":"set","range":"F1","text":"=SUM(Items)"},{"op":"name","name":"Sum","ref":"=Data!$D$6","old":{"name":"Total"}},{"op":"name","name":"Fruits","ref":"=Data!$A$2:$A$5","old":{"name":"items"}}]"##,
    r##"[{"op":"name","name":"Rate","scope":"Summary","ref":"=0.1"},{"op":"set","sheet":"Summary","range":"B1","text":"=Rate*10"},{"op":"set","range":"F1","text":"=Summary!Rate*2"},{"op":"name","name":"Tax","ref":"=0.2","old":{"name":"Rate","scope":"Summary"}}]"##,
    r##"{"op":"filter","off":true}"##,
    r##"{"op":"filter","range":"B2:C4"}"##,
    r##"{"op":"filter","sheet":"Summary","range":"A1:B3"}"##,
    r##"{"op":"table","range":"A1:D5"}"##,
    r##"{"op":"table","sheet":"Summary","range":"A1:B3","name":"集計"}"##,
    r##"{"op":"table","range":"F2:G4","header":false}"##,
    r##"[{"op":"values","at":"F1","rows":[["a","","a",""],["1","2","3","4"]]},{"op":"table","range":"F1:I2"}]"##,
    r##"[{"op":"table","range":"A1:D5"},{"op":"tableResize","table":"テーブル1","range":"A1:F8"}]"##,
    r##"[{"op":"table","range":"A1:D5"},{"op":"tableResize","table":"テーブル1","range":"A1:B3"}]"##,
    r##"[{"op":"table","range":"A1:D4","name":"T"},{"op":"tableResize","table":"t","range":"A1:D5"}]"##,
    r##"[{"op":"table","range":"F2:G4","header":false},{"op":"tableResize","table":"テーブル1","range":"F2:H6"}]"##,
    r##"{"op":"pivot","sheet":"Summary","source":"Data!A1:D5","range":"D3","rows":["品名"],"values":["金額",{"field":"数量","function":"average","format":"0.0"}]}"##,
    r##"[{"op":"pivot","sheet":"Summary","source":"Data!A1:D5","range":"D3","name":"P","columns":["品名"],"values":["金額"]},{"op":"pivotEdit","sheet":"Summary","table":"P","layout":"tabular","grandTotals":false}]"##,
    r##"[{"op":"values","at":"G1","rows":[["単価"],[">100"]]},{"op":"advancedFilter","range":"A1:D5","criteria":"G1:G2"}]"##,
    r##"[{"op":"values","at":"G1","rows":[["単価"],[">100"]]},{"op":"advancedFilter","range":"A1","criteria":"G1:G2","copyTo":"Summary!D1"}]"##,
    r##"[{"op":"filter","off":true},{"op":"values","sheet":"Summary","at":"D1","rows":[["数量"],["<5"]]},{"op":"advancedFilter","range":"A1:D5","criteria":"Summary!D1:D2","unique":true}]"##,
    r##"[{"op":"filter","off":true},{"op":"values","at":"G1","rows":[["単価"],[">100"]]},{"op":"advancedFilter","range":"A1:D5","criteria":"G1:G2"},{"op":"showAll"}]"##,
    r##"[{"op":"filterBy","column":"A","values":["みかん"]},{"op":"showAll"}]"##,
    r##"{"op":"outline","summaryBelow":false}"##,
    r##"[{"op":"outline","summaryBelow":false,"summaryRight":false},{"op":"outline","summaryRight":true}]"##,
    r##"{"op":"filterBy","sheet":"Tbl","table":"Table1","column":"B","values":["1","7"]}"##,
    r##"[{"op":"filterBy","sheet":"Tbl","table":"table1","column":"C","values":["5"]},{"op":"filterBy","sheet":"Tbl","table":"Table1","column":"C","clear":true}]"##,
    r##"[{"op":"format","sheet":"Tbl","range":"B4","set":{"fill":"#FFFF00"}},{"op":"filterBy","sheet":"Tbl","table":"Table1","column":"B","fillColor":"#FFFF00"}]"##,
    r##"[{"op":"format","range":"A3","set":{"fill":"#FF0000"}},{"op":"filterBy","column":"A","fillColor":"#FF0000"}]"##,
    r##"[{"op":"format","range":"B2:B3","set":{"color":"#0000FF"}},{"op":"filterBy","column":"B","fontColor":"#0000FF"}]"##,
    r##"{"op":"filterBy","column":"A","fillColor":"none"}"##,
    r##"{"op":"format","range":"A2:B3","set":{"style":"Hyperlink"}}"##,
    r##"[{"op":"format","range":"A2","set":{"style":"Hyperlink","bold":true}},{"op":"format","range":"B2","set":{"style":"Hyperlink"}},{"op":"format","range":"A2","set":{"style":"Normal"}}]"##,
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
    r##"{"op":"name","name":"Rate","scope":"Summary","ref":"=0.1","comment":"税率 <%>"}"##,
    r##"[{"op":"name","name":"Rate","scope":"Summary","ref":"=0.1","comment":"x"},{"op":"name","name":"Tax","ref":"=Data!$D$5","comment":"","old":{"name":"rate","scope":"Summary"}}]"##,
    r##"[{"op":"name","name":"Rate","ref":"=0.1","comment":"x"},{"op":"name","name":"Rate","ref":"=0.2","comment":"x","old":{"name":"Rate"}}]"##,
    r##"{"op":"name","delete":true,"name":"Total"}"##,
    r##"[{"op":"name","delete":true,"name":"Total"},{"op":"name","delete":true,"name":"items"}]"##,
    r##"{"op":"name","name":"Items","scope":"Data","ref":"=Data!$B$2"}"##,
    r##"{"op":"name","name":"Sum","ref":"=Data!$D$5","old":{"name":"Total"}}"##,
    r##"{"op":"name","name":"Print_Area","scope":"Data","ref":"=Data!$A$1:$B$3"}"##,
    r##"{"op":"validation","range":"E2:E5","type":"whole","operator":"between","formula1":"1","formula2":"10","errorTitle":"数量","error":"1〜10 を入力してください","promptTitle":"数量","prompt":"1〜10"}"##,
    r##"{"op":"validation","range":"C4:E4","type":"list","formula1":"=$A$2:$A$5","errorStyle":"warning","ime":"hiragana","inCellDropdown":false}"##,
    r##"[{"op":"validation","range":"G1","type":"any","prompt":"メモ"},{"op":"validation","range":"G2","type":"decimal","operator":"greaterThan","formula1":"0.5"}]"##,
    r##"{"op":"validation","range":"C1:E9","clear":true}"##,
    r##"{"op":"validation","range":"A1:Z99","clear":true}"##,
    r##"{"op":"validation","range":"E2:E5","type":"custom","formula1":"=E2<=D2","errorTitle":"確認","error":"金額以下にしてください"}"##,
    r##"{"op":"validation","sheet":"Summary","range":"A1","type":"list","formula1":"=Data!$A$2:$A$5"}"##,
    r##"{"op":"note","at":"C2","text":"新しい\nメモ & <注>","author":"ras"}"##,
    r##"{"op":"note","at":"B3","text":"書き換えた"}"##,
    r##"{"op":"note","at":"B3","off":true}"##,
    r##"{"op":"note","at":"D4","off":true}"##,
    r##"{"op":"note","sheet":"Summary","at":"A1","text":"合計の2倍"}"##,
    r##"[{"op":"size","range":"B:B","px":200},{"op":"note","at":"A1","text":"a\r\nb"},{"op":"note","at":"K9","text":"c"}]"##,
    r##"{"op":"link","range":"C2","url":"https://example.org/a?b=1&c=2","tip":"説明"}"##,
    r##"{"op":"link","range":"C2:D4","to":"Summary!A1","display":"集計へ"}"##,
    r##"[{"op":"link","range":"C2:D4","url":"https://a.example/"},{"op":"link","range":"D4:E5","url":"https://b.example/"}]"##,
    r##"[{"op":"link","range":"C2","to":"Summary!A1"},{"op":"link","range":"A1:C10","off":true}]"##,
    r##"{"op":"link","sheet":"Summary","range":"B2","url":"mailto:a@example.com"}"##,
    r##"{"op":"link","range":"B2","off":true}"##,
    r##"{"op":"table","range":"A1:D5"}"##,
    r##"{"op":"table","sheet":"Summary","range":"A1:B3","name":"集計"}"##,
    r##"{"op":"table","range":"F2:G4","header":false}"##,
    r##"[{"op":"values","at":"F1","rows":[["a","","a",""],["1","2","3","4"]]},{"op":"table","range":"F1:I2"}]"##,
    r##"[{"op":"table","range":"A1:D5"},{"op":"tableResize","table":"テーブル1","range":"A1:F8"}]"##,
    r##"[{"op":"table","range":"A1:D5"},{"op":"tableResize","table":"テーブル1","range":"A1:B3"}]"##,
    r##"[{"op":"table","range":"A1:D4","name":"T"},{"op":"tableResize","table":"t","range":"A1:D5"}]"##,
    r##"[{"op":"table","range":"F2:G4","header":false},{"op":"tableResize","table":"テーブル1","range":"F2:H6"}]"##,
    r##"[{"op":"values","at":"G1","rows":[["単価"],[">100"]]},{"op":"advancedFilter","range":"A1:D5","criteria":"G1:G2"}]"##,
    r##"[{"op":"values","at":"G1","rows":[["単価"],[">100"]]},{"op":"advancedFilter","range":"A1","criteria":"G1:G2","copyTo":"Summary!D1"}]"##,
    r##"[{"op":"filter","off":true},{"op":"values","sheet":"Summary","at":"D1","rows":[["数量"],["<5"]]},{"op":"advancedFilter","range":"A1:D5","criteria":"Summary!D1:D2","unique":true}]"##,
    r##"[{"op":"filter","off":true},{"op":"values","at":"G1","rows":[["単価"],[">100"]]},{"op":"advancedFilter","range":"A1:D5","criteria":"G1:G2"},{"op":"showAll"}]"##,
    r##"[{"op":"filterBy","column":"A","values":["みかん"]},{"op":"showAll"}]"##,
    r##"{"op":"outline","summaryBelow":false}"##,
    r##"[{"op":"outline","summaryBelow":false,"summaryRight":false},{"op":"outline","summaryRight":true}]"##,
    r##"{"op":"filterBy","sheet":"Tbl","table":"Table1","column":"B","values":["1","7"]}"##,
    r##"[{"op":"filterBy","sheet":"Tbl","table":"table1","column":"C","values":["5"]},{"op":"filterBy","sheet":"Tbl","table":"Table1","column":"C","clear":true}]"##,
    r##"[{"op":"format","sheet":"Tbl","range":"B4","set":{"fill":"#FFFF00"}},{"op":"filterBy","sheet":"Tbl","table":"Table1","column":"B","fillColor":"#FFFF00"}]"##,
    r##"[{"op":"format","range":"A3","set":{"fill":"#FF0000"}},{"op":"filterBy","column":"A","fillColor":"#FF0000"}]"##,
    r##"[{"op":"format","range":"B2:B3","set":{"color":"#0000FF"}},{"op":"filterBy","column":"B","fontColor":"#0000FF"}]"##,
    r##"{"op":"filterBy","column":"A","fillColor":"none"}"##,
];

#[test]
fn the_edits_of_the_sheets_are_read_back_as_written() {
    for case in SHEET_CASES {
        let ops = ops(case);
        let mut by_file = Book::open_bytes(&again(&apply(BOOK, &ops).unwrap())).unwrap();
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
                        b.validation_rules(si),
                        notes(b, si),
                        links(b, si),
                        b.tables_of(si).unwrap(),
                        (
                            b.workbook().sheet(si).unwrap().filter_mode(),
                            b.outline_summary(si),
                            format!("{:?}", b.auto_filter(si)),
                            format!("{:?}", b.table_filters(si)),
                        ),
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
                        "{} {:?} {} {:?}",
                        d.name(),
                        d.has_local_sheet_id().then(|| d.local_sheet_id()),
                        d.text(),
                        d.comment()
                    )
                })
                .collect();
            n.sort();
            n
        };
        assert_eq!(names(&by_file), names(&by_model), "{case}");
    }
}

/// The file `bytes` read by the model and written again.
fn again(bytes: &[u8]) -> Vec<u8> {
    Book::open_bytes_as(bytes, false)
        .unwrap()
        .to_bytes()
        .unwrap()
}

/// The hyperlinks of sheet `si`, with their ranges.
fn links(b: &Book, si: usize) -> Vec<String> {
    b.workbook()
        .sheet(si)
        .unwrap()
        .hyperlinks()
        .iter()
        .map(|h| format!("{h:?}"))
        .collect()
}

/// The notes of sheet `si`: where, by whom, their text and its runs, their boxes.
fn notes(b: &Book, si: usize) -> Vec<String> {
    let ws = b.workbook().sheet(si).unwrap();
    let mut out: Vec<String> = ws
        .comments()
        .iter()
        .map(|c| {
            let a = c.shape().client_data().anchor();
            format!(
                "{:?} {} {:?} {:?} {} [{} {} {} {} {} {} {} {}]",
                (c.coordinate().col_num(), c.coordinate().row_num()),
                c.author(),
                c.text().text().map(|t| t.value().to_string()),
                c.text().rich_text(),
                c.shape().style().split_whitespace().collect::<String>(),
                a.left_column(),
                a.left_offset(),
                a.top_row(),
                a.top_offset(),
                a.right_column(),
                a.right_offset(),
                a.bottom_row(),
                a.bottom_offset()
            )
        })
        .collect();
    out.sort();
    out
}

/// What the workbook file `bytes` holds, read back, and its default format.
///
/// `calculate`: with the values worked out again. A name changed on the file leaves the
/// values of the cells that use it to Excel, which works them out when it opens the file.
fn read(
    bytes: &[u8],
    styles: &mut Styles,
    calculate: bool,
) -> (crate::book::snapshot::Snapshot, umya_spreadsheet::Style) {
    let mut book = Book::open_bytes_as(bytes, false).unwrap();
    if calculate {
        book.calculate();
    }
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
fn the_edits_are_read_back_as_written() {
    let mut wrong = Vec::new();
    for case in CASES {
        let ops = ops(case);
        let by_file = again(&apply(BOOK, &ops).unwrap());
        let by_model = apply_on_model(BOOK, &ops).unwrap();
        let mut styles = Styles::default();
        let calculate = case.contains(r#""op":"name""#);
        let ((a, na), (b, nb)) = (
            read(&by_file, &mut styles, calculate),
            read(&by_model, &mut styles, calculate),
        );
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
            let col = |c: &crate::book::snapshot::ColState, n: &umya_spreadsheet::Style| {
                (c.hidden, shown(&styles, c.style, n), c.level, c.collapsed)
            };
            let same_cols = x.cols.len() == y.cols.len()
                && x.cols.iter().all(|(k, c)| {
                    y.cols
                        .get(k)
                        .is_some_and(|d| col(c, &na) == col(d, &nb) && c.width == d.width)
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

#[test]
fn the_names_refused() {
    for case in [
        r#"{"op":"name","name":"items","ref":"=Data!$A$1"}"#,
        r#"{"op":"name","name":"A1","ref":"=Data!$A$1"}"#,
        r#"{"op":"name","name":"Ok","ref":"=SUM("}"#,
        r#"{"op":"name","name":"Ok","scope":"Nope","ref":"=1"}"#,
        r#"{"op":"name","delete":true,"name":"Nope"}"#,
        r#"{"op":"name","name":"Total","ref":"=1","old":{"name":"Items"}}"#,
        r#"{"op":"name","name":"Ok","ref":"=1","old":{"name":"Nope"}}"#,
    ] {
        let ops = ops(case);
        assert_eq!(
            apply(BOOK, &ops).unwrap_err(),
            apply_on_model(BOOK, &ops).unwrap_err(),
            "{case}"
        );
    }
}

#[test]
fn a_name_deleted_on_the_model_leaves_its_uses_without_it() {
    // (On the file the values are left to Excel; the model works them out: #NAME?, as Excel.)
    let ops = ops(
        r#"[{"op":"set","range":"F1","text":"=Total+1"},{"op":"name","delete":true,"name":"Total"}]"#,
    );
    let mut book = Book::open_bytes_as(&apply_on_model(BOOK, &ops).unwrap(), false).unwrap();
    let mut styles = Styles::default();
    let shot = book.snapshot(&mut styles, &[]);
    let f1 = &shot.sheets[0].cells[&CellRef::parse("F1").unwrap()];
    assert_eq!(f1.value, crate::book::snapshot::Raw::Err("#NAME?".into()));
}

#[test]
fn the_notes_of_a_japanese_workbook_and_of_threaded_comments() {
    let ja = japanese_book_bytes();
    let ops = ops(r#"{"op":"note","at":"A1","text":"x"}"#);
    let by_file = Book::open_bytes(&again(&apply(&ja, &ops).unwrap())).unwrap();
    let by_model = Book::open_bytes(&apply_on_model(&ja, &ops).unwrap()).unwrap();
    assert_eq!(notes(&by_file, 0), notes(&by_model, 0));
    assert!(notes(&by_model, 0)[0].contains("MS P ゴシック"));
    // A cell with a threaded comment takes no note.
    let threaded = apply(
        BOOK,
        &self::ops(r#"{"op":"comment","range":"H2","text":"first","author":"田中","date":"2026-12-06T01:02:03.00"}"#),
    )
    .unwrap();
    let note = self::ops(r#"{"op":"note","at":"H2","text":"x"}"#);
    assert_eq!(
        apply(&threaded, &note).unwrap_err(),
        apply_on_model(&threaded, &note).unwrap_err()
    );
}

#[test]
fn the_hyperlink_style_the_model_adds() {
    // (A workbook Excel made without the style, and one with it.)
    const EXCEL: &[u8] = include_bytes!("../../../tests/data/excel-smartart-object.xlsx");
    for book in [EXCEL, BOOK] {
        hyperlink_style_of(book);
    }
}

fn hyperlink_style_of(book: &[u8]) {
    let first = Book::open_bytes(book)
        .unwrap()
        .sheet_name(0)
        .unwrap()
        .to_string();
    let ops = ops(&format!(
        r##"[{{"op":"format","sheet":"{first}","range":"A2:B3","set":{{"style":"Hyperlink"}}}},{{"op":"format","sheet":"{first}","range":"C2","set":{{"style":"Hyperlink"}}}}]"##
    ));
    let by_file = again(&apply(book, &ops).unwrap());
    let by_model = apply_on_model(book, &ops).unwrap();
    // The named style (its format and its font), and the cells made of it.
    let named = |bytes: &[u8]| {
        let doc = super::part(bytes, "xl/styles.xml");
        let between = |from: &str, to: &str| {
            let a = doc.find(from).unwrap();
            doc[a..a + doc[a..].find(to).unwrap()].to_string()
        };
        let styles = between("<cellStyles", "</cellStyles>");
        let link = styles
            .split("<cellStyle ")
            .find(|s| s.contains("builtinId=\"8\""))
            .unwrap()
            .to_string();
        let id: usize = link
            .split("xfId=\"")
            .nth(1)
            .and_then(|r| r.split('"').next())
            .unwrap()
            .parse()
            .unwrap();
        let xfs = between("<cellStyleXfs", "</cellStyleXfs>");
        let xf = xfs.split("<xf ").nth(id + 1).unwrap().to_string();
        let font: usize = xf
            .split("fontId=\"")
            .nth(1)
            .and_then(|r| r.split('"').next())
            .unwrap()
            .parse()
            .unwrap();
        let fonts = between("<fonts", "</fonts>");
        let font = fonts.split("<font>").nth(font + 1).unwrap().to_string();
        let mut font: Vec<String> = font
            .split('<')
            .filter(|t| !t.is_empty() && !t.starts_with('/'))
            .map(|t| t.trim_end_matches(['/', '>']).trim().to_string())
            .collect();
        font.sort();
        let mut attrs: Vec<&str> = xf
            .split(['>', '/'])
            .next()
            .unwrap()
            .split_whitespace()
            .collect();
        attrs.sort();
        (link.contains("ハイパーリンク"), attrs.join(" "), font)
    };
    assert_eq!(named(&by_file), named(&by_model));
    let style = |bytes: &[u8], at: &str| {
        let b = Book::open_bytes(bytes).unwrap();
        let (c, r, _, _) = umya_spreadsheet::helper::coordinate::index_from_coordinate(at);
        b.workbook()
            .sheet(0)
            .unwrap()
            .style((c.unwrap(), r.unwrap()))
            .format_id()
    };
    for at in ["A2", "B3", "C2", "D2"] {
        assert_eq!(style(&by_file, at), style(&by_model, at), "{at}");
    }
    assert_ne!(style(&by_model, "A2"), 0);
}

#[test]
fn threaded_comments_are_read_back_as_written() {
    const AT: &str = r#""author":"田中","date":"2026-12-06T01:02:03.00""#;
    let cases = [
        format!(r#"{{"op":"comment","range":"H2","text":"first",{AT}}}"#),
        format!(
            r#"[{{"op":"comment","range":"H2","text":"first",{AT}}},{{"op":"comment","range":"H2","reply":"二つ目","author":"鈴木","date":"2026-12-07T00:00:00.00"}},{{"op":"comment","range":"H2","reply":"三つ目",{AT}}}]"#
        ),
        format!(
            r#"[{{"op":"comment","range":"H2","text":"first",{AT}}},{{"op":"comment","range":"H2","reply":"r",{AT}}},{{"op":"comment","range":"H2","replyIndex":1,"text":"r2"}},{{"op":"comment","range":"H2","text":"changed"}},{{"op":"comment","range":"H2","resolved":true}}]"#
        ),
        format!(
            r#"[{{"op":"comment","range":"H2","text":"first",{AT}}},{{"op":"comment","range":"H2","reply":"r",{AT}}},{{"op":"comment","range":"H2","off":true,"replyIndex":1}}]"#
        ),
        format!(
            r#"[{{"op":"comment","range":"H2","text":"first",{AT}}},{{"op":"comment","sheet":"Summary","range":"C3","text":"other",{AT}}},{{"op":"comment","range":"H2","off":true}}]"#
        ),
    ];
    // (The ids are new each time: what refers to them is left out.)
    fn without_ids(v: &mut Json) {
        match v {
            Json::Object(o) => {
                o.remove("id");
                o.values_mut().for_each(without_ids);
            }
            Json::Array(a) => a.iter_mut().for_each(without_ids),
            _ => {}
        }
    }
    let state = |b: &Book| -> Vec<(Json, Vec<String>)> {
        (0..b.sheet_count())
            .map(|si| {
                let mut t = b.threads(si).unwrap();
                without_ids(&mut t);
                let n = notes(b, si)
                    .into_iter()
                    .map(|n| {
                        n.split_whitespace()
                            .map(|w| if w.starts_with("tc=") { "tc" } else { w })
                            .collect::<Vec<_>>()
                            .join(" ")
                    })
                    .collect();
                (t, n)
            })
            .collect()
    };
    for case in &cases {
        let ops = ops(case);
        let by_file = Book::open_bytes(&again(&apply(BOOK, &ops).unwrap())).unwrap();
        let by_model = Book::open_bytes(&apply_on_model(BOOK, &ops).unwrap()).unwrap();
        assert_eq!(state(&by_file), state(&by_model), "{case}");
        let persons = |b: &Book| -> Vec<(String, String, String)> {
            b.workbook()
                .persons()
                .iter()
                .map(|p| {
                    (
                        p.display_name.clone(),
                        p.user_id.clone(),
                        p.provider_id.clone(),
                    )
                })
                .collect()
        };
        assert_eq!(persons(&by_file), persons(&by_model), "{case}");
    }
    // Refused alike: a comment where there is a note, a reply where there is no comment.
    for case in [
        r#"[{"op":"note","at":"H2","text":"x"},{"op":"comment","range":"H2","text":"a"}]"#,
        r#"{"op":"comment","range":"H3","reply":"a"}"#,
    ] {
        let ops = ops(case);
        assert_eq!(
            apply(BOOK, &ops).unwrap_err(),
            apply_on_model(BOOK, &ops).unwrap_err(),
            "{case}"
        );
    }
}

#[test]
fn external_links_are_read_back_as_written() {
    let (dir, bytes) = super::links_book("model");
    for case in [
        r#"{"op":"externalLink","action":"break","link":"src.xlsx"}"#,
        r#"[{"op":"externalLink","action":"break","link":"src.xlsx"},{"op":"externalLink","action":"break","link":"src2.xlsx"}]"#,
        r#"{"op":"externalLink","action":"change","link":"src.xlsx","to":"src2.xlsx"}"#,
        r#"{"op":"externalLink","action":"update","link":"src.xlsx"}"#,
    ] {
        let ops = super::link_ops(case, &dir);
        let by_file = again(&apply(&bytes, &ops).unwrap());
        let by_model = apply_on_model(&bytes, &ops).unwrap();
        let state = |out: &[u8]| {
            let b = Book::open_bytes(out).unwrap();
            let names: Vec<String> = b
                .workbook()
                .defined_names()
                .iter()
                .map(|d| format!("{} {}", d.name(), d.text()))
                .collect();
            (
                super::cells(out, "Sheet1", "A1:A6", Read::Formula),
                super::cells(out, "Sheet1", "A1:A6", Read::Value2),
                names,
                crate::external::link_parts(out).len(),
                b.link_sources(),
                format!("{:?}", b.workbook().external_links()),
            )
        };
        assert_eq!(state(&by_file), state(&by_model), "{case}");
    }
    let err = super::link_ops(
        r#"{"op":"externalLink","action":"update","link":"nope.xlsx"}"#,
        &dir,
    );
    assert_eq!(
        apply(&bytes, &err).unwrap_err(),
        apply_on_model(&bytes, &err).unwrap_err()
    );
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn macros_assigned_are_read_back_as_written() {
    let ops = ops(
        r#"[{"op":"macro","shape":1025,"macro":"Sheet1.runIt"},{"op":"macro","object":"Chart 1","macro":"Sheet1.chartClick"}]"#,
    );
    let by_file = again(&apply(BOOK, &ops).unwrap());
    let by_model = apply_on_model(BOOK, &ops).unwrap();
    let vml = super::part(&by_model, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("<x:FmlaMacro>[0]!Sheet1.runIt</x:FmlaMacro>"),
        "{vml}"
    );
    assert!(!vml.contains("say_hello"));
    let drawing = super::part(&by_model, "xl/drawings/drawing1.xml");
    assert!(
        drawing.contains("macro=\"[0]!Sheet1.chartClick\""),
        "{drawing}"
    );
    // The controls and objects as the workbook reads them. (The model writes the button, which
    // has only its VML shape, in full: with the name Excel gives it, "Button 1".)
    let state = |bytes: &[u8]| {
        let b = Book::open_bytes(bytes).unwrap();
        let mut list = b.controls_state(0);
        for c in list.as_array_mut().into_iter().flatten() {
            c.as_object_mut().unwrap().remove("name");
        }
        (list, b.controls_state(1))
    };
    assert_eq!(state(&by_file), state(&by_model));
    // Refused alike.
    let none = self::ops(r#"{"op":"macro","object":"なし","macro":"Sheet1.a"}"#);
    assert_eq!(
        apply(BOOK, &none).unwrap_err(),
        apply_on_model(BOOK, &none).unwrap_err()
    );
}

#[test]
fn conditional_formats_are_read_back_as_written() {
    let cases: &[&str] = &[
        r##"{"op":"conditional","range":"D2:D5","type":"cellIs","operator":"lessThan","values":["1000"],"format":{"numberFormat":"#,##0.0","bold":false,"underline":"double","strike":true,"fill":"#FFFF00","pattern":"lightGrid","patternColor":"#FF0000","borders":{"left":{"style":"dashed","color":"#0000FF"},"bottom":"thin"}}}"##,
        r##"{"op":"conditional","range":"D2:D5","type":"cellIs","operator":"lessThan","values":["1000"],"format":{"color":"#9C0006","fill":"#FFC7CE"}}"##,
        r##"{"op":"conditional","range":"A2:A7 C2","type":"containsText","text":"a\"b","format":{"bold":true,"border":"FF0000"}}"##,
        r##"{"op":"conditional","range":"B2:B7","type":"top10","rank":3,"bottom":true,"format":{"fill":"#C6EFCE"}}"##,
        r##"{"op":"conditional","range":"B2:B7","type":"aboveAverage","below":true,"stdDev":1,"format":{"fill":"#C6EFCE"}}"##,
        r##"{"op":"conditional","range":"B2","type":"timePeriod","period":"today","format":{"fill":"#C6EFCE"}}"##,
        r##"{"op":"conditional","range":"A2:A7","type":"cellIs","operator":"between","values":["a","=$B$1"],"format":{"italic":true}}"##,
        r##"{"op":"conditional","range":"A1","type":"duplicateValues","format":{"fill":"#FFC7CE"}}"##,
        r##"{"op":"conditional","range":"A1","type":"expression","values":["=$A1>0"],"format":{"bold":true}}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"]}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"colorScale","colors":["F8696B","FFEB84","63BE7B"]}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"4Rating"}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3Stars"}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"],"barOnly":true,"thresholds":[{"type":"num","value":0},{"type":"percentile","value":"90"}]}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"colorScale","colors":["F8696B","FFEB84","63BE7B"],"thresholds":[{"type":"formula","value":"=$B$1*2"},{"type":"num","value":"=$C$1"},{"type":"max"}]}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3Arrows","thresholds":[{"type":"percent","value":0},{"type":"num","value":100},{"type":"num","value":300,"gte":false}]}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"],"barBorder":"#000000"}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"],"direction":"rightToLeft","negativeFillSame":true,"negativeBorder":"#0000FF","axis":"middle","axisColor":"#808080"}"##,
        r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"5Boxes","reverse":true,"iconOnly":true}"##,
        r##"[{"op":"conditional","range":"B2:B5","type":"colorScale","colors":["#F8696B","#63BE7B"]},{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#D6007B"],"solid":true},{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3TrafficLights2"}]"##,
        r#"{"op":"conditional","range":"D3","clear":true}"#,
        r#"{"op":"conditional","range":"C1:E9","clear":true}"#,
        r#"{"op":"conditional","clear":true}"#,
        r#"{"op":"conditionalRules","rules":[{"id":"m0","range":"D2:D9","stop":true}]}"#,
        r##"{"op":"conditionalRules","rules":[{"id":"m0"},{"type":"dataBar","colors":["#638EC6"],"range":"B2:B5"},{"type":"iconSet","icons":"3Stars","range":"C2:C5"}]}"##,
        r#"{"op":"conditionalRules","rules":[]}"#,
    ];
    let x14_cases: &[&str] = &[
        r##"{"op":"conditional","range":"D2:D5","type":"dataBar","colors":["#63C384"],"solid":true}"##,
        r##"{"op":"conditional","range":"B3:C3","clear":true}"##,
        r##"{"op":"conditional","range":"B2:B5","clear":true}"##,
        r#"{"op":"conditionalRules","rules":[{"id":"m0"},{"id":"m1"},{"id":"x1","type":"iconSet","icons":"5Boxes","reverse":true}]}"#,
        r#"{"op":"conditionalRules","rules":[{"id":"x1"},{"id":"m1","range":"B2:B9"}]}"#,
        r#"{"op":"conditionalRules","rules":[{"id":"x1","stop":true},{"id":"m1","stop":true},{"id":"m0","type":"cellIs","operator":"equal","values":["=$B$1"],"format":{"bold":true}}]}"#,
        r#"{"op":"conditionalRules","rules":[{"id":"m0"}]}"#,
        r##"{"op":"conditionalRules","rules":[{"type":"iconSet","icons":"3Stars","range":"C2:C5"},{"id":"m0"},{"type":"dataBar","colors":["#FF555A"],"solid":true,"range":"B2:B5"}]}"##,
    ];
    let state = |out: &[u8]| {
        let b = Book::open_bytes(out).unwrap();
        (0..b.sheet_count())
            .map(|si| (b.sheet_name(si).map(str::to_string), b.cond_rules(si)))
            .collect::<Vec<_>>()
    };
    let x14 = super::x14_rules_book();
    for (book, case) in cases
        .iter()
        .map(|c| (BOOK, *c))
        .chain(x14_cases.iter().map(|c| (x14.as_slice(), *c)))
    {
        // (After the rules the case makes, one more on them: the priorities, the ids.)
        let inner = case
            .strip_prefix('[')
            .and_then(|c| c.strip_suffix(']'))
            .unwrap_or(case);
        for case in [
            case.to_string(),
            format!(
                r#"[{inner},{{"op":"conditional","range":"E2","type":"cellIs","operator":"equal","values":["1"],"format":{{"bold":true}}}}]"#
            ),
        ] {
            let ops = self::ops(&case);
            let by_file = again(&apply(book, &ops).unwrap());
            let by_model = apply_on_model(book, &ops).unwrap();
            assert_eq!(state(&by_file), state(&by_model), "{case}");
        }
    }
    for wrong in [
        r#"{"op":"conditionalRules","rules":[{"id":"m7"}]}"#,
        r#"{"op":"conditionalRules","rules":[{"id":"m0"},{"id":"m0"}]}"#,
        r##"{"op":"conditionalRules","rules":[{"type":"dataBar","colors":["#638EC6"]}]}"##,
    ] {
        let ops = self::ops(wrong);
        assert_eq!(
            apply(BOOK, &ops).unwrap_err(),
            apply_on_model(BOOK, &ops).unwrap_err(),
            "{wrong}"
        );
    }
}
