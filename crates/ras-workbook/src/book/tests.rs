use super::*;

fn at(a1: &str) -> CellRef {
    CellRef::parse(a1).unwrap()
}

fn rng(a1: &str) -> RangeRef {
    RangeRef::parse(a1).unwrap()
}

fn num(n: f64) -> Val {
    Val::Num(n)
}

fn text(s: &str) -> Val {
    Val::Text(s.into())
}

fn put(b: &mut Book, a1: &str, v: Val) {
    b.set_values(0, rng(a1), &[vec![v]]).unwrap();
}

fn read(b: &mut Book, a1: &str, what: Read) -> Val {
    b.get(0, rng(a1), what).unwrap().remove(0).remove(0)
}

#[test]
fn formulas_follow_what_is_written() {
    let mut b = Book::new_book();
    put(&mut b, "A1", num(2.0));
    put(&mut b, "A2", num(3.0));
    b.set_formulas(0, rng("A3"), &[vec![text("=SUM(A1:A2)*10")]], false)
        .unwrap();
    assert_eq!(read(&mut b, "A3", Read::Value), num(50.0));
    put(&mut b, "A1", num(7.0));
    assert_eq!(read(&mut b, "A3", Read::Value), num(100.0));
    assert_eq!(read(&mut b, "A3", Read::Formula), text("=SUM(A1:A2)*10"));
    // A constant's formula is its value.
    assert_eq!(read(&mut b, "A1", Read::Formula), text("7"));
    assert_eq!(read(&mut b, "B1", Read::Formula), text(""));
}

#[test]
fn text_is_read_as_typed_text() {
    let mut b = Book::new_book();
    put(&mut b, "A1", text("123"));
    assert_eq!(read(&mut b, "A1", Read::Value), num(123.0));
    put(&mut b, "A2", text("=A1+1"));
    assert_eq!(read(&mut b, "A2", Read::Value), num(124.0));
    put(&mut b, "A3", text("'123"));
    assert_eq!(read(&mut b, "A3", Read::Value), text("123"));
    put(&mut b, "A4", text("2026/3/4"));
    assert_eq!(read(&mut b, "A4", Read::NumberFormat), text(DATE_FORMAT));
    let Val::Date(d) = read(&mut b, "A4", Read::Value) else {
        panic!("not a date")
    };
    assert_eq!(read(&mut b, "A4", Read::Value2), num(d));
    assert_eq!(read(&mut b, "A4", Read::Text), text("2026/3/4"));
    put(&mut b, "A5", text("abc"));
    assert_eq!(read(&mut b, "A5", Read::Value), text("abc"));
    // A cell formatted as text keeps what is written.
    b.set_number_format(0, rng("A6"), "@").unwrap();
    put(&mut b, "A6", text("007"));
    assert_eq!(read(&mut b, "A6", Read::Value), text("007"));
}

#[test]
fn dates_get_a_date_format() {
    let mut b = Book::new_book();
    put(&mut b, "A1", Val::Date(46085.0));
    assert_eq!(read(&mut b, "A1", Read::Value), Val::Date(46085.0));
    assert_eq!(read(&mut b, "A1", Read::Value2), num(46085.0));
    assert_eq!(read(&mut b, "A1", Read::Text), text("2026/3/4"));
}

#[test]
fn arrays_are_laid_over_ranges() {
    let mut b = Book::new_book();
    b.set_values(
        0,
        rng("A1:B2"),
        &[vec![num(1.0), num(2.0)], vec![num(3.0), num(4.0)]],
    )
    .unwrap();
    assert_eq!(
        b.get(0, rng("A1:B2"), Read::Value).unwrap(),
        vec![vec![num(1.0), num(2.0)], vec![num(3.0), num(4.0)]]
    );
    // One value fills every cell; one row every row; beyond the array #N/A.
    b.set_values(0, rng("D1:E2"), &[vec![num(9.0)]]).unwrap();
    assert_eq!(
        b.get(0, rng("D1:E2"), Read::Value).unwrap(),
        vec![vec![num(9.0), num(9.0)], vec![num(9.0), num(9.0)]]
    );
    b.set_values(0, rng("G1:I2"), &[vec![num(1.0), num(2.0)]])
        .unwrap();
    assert_eq!(
        b.get(0, rng("G1:I1"), Read::Value).unwrap(),
        vec![vec![num(1.0), num(2.0), Val::Err(2042)]]
    );
    assert_eq!(
        b.get(0, rng("G2:H2"), Read::Value).unwrap(),
        vec![vec![num(1.0), num(2.0)]]
    );
}

#[test]
fn one_formula_over_a_range_moves_its_references() {
    let mut b = Book::new_book();
    b.set_values(
        0,
        rng("A1:A3"),
        &[vec![num(1.0)], vec![num(2.0)], vec![num(3.0)]],
    )
    .unwrap();
    b.set_formulas(0, rng("B1:B3"), &[vec![text("=A1*2")]], false)
        .unwrap();
    assert_eq!(
        b.get(0, rng("B1:B3"), Read::Value).unwrap(),
        vec![vec![num(2.0)], vec![num(4.0)], vec![num(6.0)]]
    );
    assert_eq!(read(&mut b, "B3", Read::Formula), text("=A3*2"));
}

#[test]
fn formula2_spills_and_formula_intersects() {
    let mut b = Book::new_book();
    b.set_values(
        0,
        rng("A1:A3"),
        &[vec![num(1.0)], vec![num(2.0)], vec![num(3.0)]],
    )
    .unwrap();
    b.set_formulas(0, rng("C1"), &[vec![text("=A1:A3*10")]], true)
        .unwrap();
    assert_eq!(
        b.get(0, rng("C1:C3"), Read::Value).unwrap(),
        vec![vec![num(10.0)], vec![num(20.0)], vec![num(30.0)]]
    );
    assert_eq!(read(&mut b, "C1", Read::Formula2), text("=A1:A3*10"));
    // Range.Formula: implicit intersection, so the formula in row 2 takes A2.
    b.set_formulas(0, rng("D2"), &[vec![text("=A1:A3*10")]], false)
        .unwrap();
    assert_eq!(read(&mut b, "D2", Read::Value), num(20.0));
    assert_eq!(read(&mut b, "D3", Read::Value), Val::Empty);
    assert_eq!(read(&mut b, "D2", Read::Formula), text("=A1:A3*10"));
    assert_eq!(read(&mut b, "D2", Read::Formula2), text("=@A1:A3*10"));
}

#[test]
fn errors_are_cverr_numbers() {
    let mut b = Book::new_book();
    b.set_formulas(0, rng("A1"), &[vec![text("=1/0")]], false)
        .unwrap();
    b.set_formulas(0, rng("A2"), &[vec![text("=NA()")]], false)
        .unwrap();
    assert_eq!(read(&mut b, "A1", Read::Value), Val::Err(2007));
    assert_eq!(read(&mut b, "A2", Read::Value), Val::Err(2042));
    assert_eq!(read(&mut b, "A1", Read::Text), text("#DIV/0!"));
}

#[test]
fn end_goes_where_ctrl_arrow_goes() {
    let mut b = Book::new_book();
    b.set_values(
        0,
        rng("A1:A5"),
        &[
            vec![num(1.0)],
            vec![num(2.0)],
            vec![num(3.0)],
            vec![Val::Empty],
            vec![num(5.0)],
        ],
    )
    .unwrap();
    assert_eq!(b.end(0, CellRef::new(MAX_ROWS - 1, 0), Dir::Up), at("A5"));
    assert_eq!(b.end(0, at("A1"), Dir::Down), at("A3"));
    assert_eq!(b.end(0, at("A3"), Dir::Down), at("A5"));
    assert_eq!(b.end(0, at("A5"), Dir::Down), CellRef::new(MAX_ROWS - 1, 0));
    assert_eq!(b.end(0, at("A5"), Dir::Up), at("A3"));
    assert_eq!(b.end(0, at("B1"), Dir::Down), CellRef::new(MAX_ROWS - 1, 1));
    assert_eq!(b.end(0, CellRef::new(MAX_ROWS - 1, 1), Dir::Up), at("B1"));
    assert_eq!(
        b.end(0, at("A1"), Dir::Right),
        CellRef::new(0, MAX_COLS - 1)
    );
    assert_eq!(b.end(0, at("E1"), Dir::Left), at("A1"));
}

#[test]
fn regions_and_used_range() {
    let mut b = Book::new_book();
    assert_eq!(b.used_range(0), None);
    b.set_values(
        0,
        rng("B2:C3"),
        &[vec![num(1.0), num(2.0)], vec![num(3.0), num(4.0)]],
    )
    .unwrap();
    put(&mut b, "D4", num(5.0));
    put(&mut b, "F9", num(6.0));
    assert_eq!(b.current_region(0, at("B2")), rng("B2:D4"));
    assert_eq!(b.used_range(0), Some(rng("B2:F9")));
    b.clear(0, rng("F9"), false).unwrap();
    assert_eq!(b.used_range(0), Some(rng("B2:D4")));
}

#[test]
fn sheets_and_names() {
    let mut b = Book::new_book();
    assert_eq!(b.sheet_name(0), Some("Sheet1"));
    assert_eq!(b.code_name(0).as_deref(), Some("Sheet1"));
    let i = b.add_sheet(1, Some("Data")).unwrap();
    assert_eq!(i, 1);
    assert_eq!(b.code_name(1).as_deref(), Some("Sheet2"));
    b.set_values(1, rng("A1"), &[vec![num(4.0)]]).unwrap();
    b.set_formulas(0, rng("A1"), &[vec![text("=Data!A1*2")]], false)
        .unwrap();
    assert_eq!(read(&mut b, "A1", Read::Value), num(8.0));
    b.rename_sheet(1, "売上").unwrap();
    assert_eq!(read(&mut b, "A1", Read::Formula), text("=売上!A1*2"));
    b.set_values(1, rng("A1"), &[vec![num(5.0)]]).unwrap();
    assert_eq!(read(&mut b, "A1", Read::Value), num(10.0));

    b.add_name("Rate", None, "=売上!$A$1").unwrap();
    b.set_formulas(0, rng("A2"), &[vec![text("=Rate+1")]], false)
        .unwrap();
    assert_eq!(read(&mut b, "A2", Read::Value), num(6.0));
    assert_eq!(b.resolve(0, "Rate"), Some((1, rng("A1"))));
    assert_eq!(b.resolve(0, "B2:C5"), Some((0, rng("B2:C5"))));
    assert_eq!(b.resolve(0, "'売上'!$C$3"), Some((1, rng("C3"))));
    assert_eq!(b.resolve(1, "A:A"), Some((1, RangeRef::cols(0, 0))));
    assert_eq!(b.resolve(0, "Nothing"), None);

    b.delete_sheet(1).unwrap();
    assert_eq!(read(&mut b, "A1", Read::Value), Val::Err(2023));
    assert!(b.delete_sheet(0).is_err());
}

#[test]
fn evaluate_works_out_formulas() {
    let mut b = Book::new_book();
    b.set_values(
        0,
        rng("A1:A3"),
        &[vec![num(1.0)], vec![num(2.0)], vec![num(3.0)]],
    )
    .unwrap();
    assert_eq!(b.evaluate(0, "SUM(A1:A3)"), Value::Number(6.0));
    assert_eq!(b.evaluate(0, "=MATCH(2,A1:A3,0)"), Value::Number(2.0));
    assert_eq!(b.evaluate(0, "LENB(\"あいう\")"), Value::Number(6.0));
    assert!(matches!(b.evaluate(0, "A1:A3*2"), Value::Array(_)));
}

/// A file whose cells have furigana, as Excel writes them (`rPh` and `phoneticPr` of the
/// strings).
fn with_furigana() -> Vec<u8> {
    let mut file = umya_spreadsheet::new_file();
    let ws = file.sheet_mut(0).unwrap();
    // The address, the text, the readings (start, end, reading) and the kind.
    type Cell<'a> = (&'a str, &'a str, &'a [(u32, u32, &'a str)], Option<&'a str>);
    let cells: [Cell; 4] = [
        ("A1", "東京", &[(0, 2, "トウキョウ")], None),
        ("A2", "東京", &[(0, 2, "ヒガシキョウ")], Some("Hiragana")),
        (
            "A3",
            "東京都に行く",
            &[(0, 3, "トウキョウト"), (4, 5, "イ")],
            None,
        ),
        ("A4", "ひらがな", &[], None),
    ];
    for (cell, value, runs, kind) in cells {
        let runs: Vec<(u32, u32, String)> = runs
            .iter()
            .map(|(start, end, reading)| (*start, *end, reading.to_string()))
            .collect();
        let value_of_cell = ws.cell_mut(cell).cell_value_mut();
        value_of_cell.set_value_string(value);
        value_of_cell.set_phonetic_runs(&runs, kind);
    }
    let mut bytes = Vec::new();
    umya_spreadsheet::writer::xlsx::write_writer(&file, &mut bytes).unwrap();
    bytes
}

#[test]
fn phonetic_gives_the_furigana_of_the_cells_of_a_file() {
    let mut b = Book::open_bytes(&with_furigana()).unwrap();
    let formulas = [
        "=PHONETIC(A1)",
        "=PHONETIC(A2)",
        "=PHONETIC(A3)",
        "=PHONETIC(A4)",
        "=PHONETIC(A1:A4)",
    ];
    for (row, f) in formulas.iter().enumerate() {
        let at = RangeRef::cell(CellRef::new(row as u32, 2));
        b.set_formulas(0, at, &[vec![text(f)]], false).unwrap();
    }
    let shown = |b: &mut Book| ["C1", "C2", "C3", "C4", "C5"].map(|c| read(b, c, Read::Value));
    let excel = [
        text("トウキョウ"),
        // The same text as A1, with its own reading, shown in hiragana.
        text("ひがしきょう"),
        text("トウキョウトニイク"),
        // No furigana: the text, its kana as katakana.
        text("ヒラガナ"),
        text("トウキョウひがしきょうトウキョウトニイクヒラガナ"),
    ];
    assert_eq!(shown(&mut b), excel);
    assert_eq!(
        b.evaluate(0, "PHONETIC(A2)"),
        Value::text("ひがしきょう"),
        "Evaluate reads the same"
    );

    // Saved and opened again, the cells still have their furigana.
    let bytes = b.to_bytes().unwrap();
    let mut again = Book::open_bytes(&bytes).unwrap();
    again.recalculate();
    assert_eq!(shown(&mut again), excel);

    // A value written over a cell is another text: the furigana were of the one before, and
    // the formulas that read the cell follow.
    put(&mut b, "A1", text("京都"));
    assert_eq!(read(&mut b, "C1", Read::Value), text("京都"));
    assert_eq!(read(&mut b, "C2", Read::Value), text("ひがしきょう"));
}

/// Furigana as Excel 2021 keeps them: a value written over a cell drops its readings (the same
/// text too); a copy, a paste of all or of values, a sort and an autofill carry them with the
/// text; a paste of formulas or of values and number formats does not.
#[test]
fn furigana_go_with_the_text_as_in_excel() {
    use super::paste::{Paste, PasteWhat};
    let mut b = Book::open_bytes(&with_furigana()).unwrap();
    let ph = |b: &mut Book, cell: &str| b.evaluate(0, &format!("PHONETIC({cell})"));
    // Written again, the same text: the readings go.
    put(&mut b, "A2", text("東京"));
    assert_eq!(ph(&mut b, "A2"), Value::text("東京"));
    // A1 (トウキョウ) copied and pasted.
    b.copy(0, rng("A1"), 0, CellRef::new(0, 4)).unwrap();
    assert_eq!(ph(&mut b, "E1"), Value::text("トウキョウ"), "copied");
    for (what, cell, shown) in [
        (PasteWhat::Values, "F1", "トウキョウ"),
        (PasteWhat::Formulas, "G1", "東京"),
        (PasteWhat::ValuesAndNumberFormats, "H1", "東京"),
    ] {
        let at = CellRef::new(0, cell.as_bytes()[0] as u32 - b'A' as u32);
        let p = Paste {
            what,
            ..Paste::all()
        };
        b.paste(0, rng("A1"), 0, at, &p).unwrap();
        assert_eq!(ph(&mut b, cell), Value::text(shown), "{cell}");
    }
    // Sorted: the readings go with their cell (A3 東京都に行く before A4 ひらがな after sorting
    // down by text).
    b.sort(
        0,
        rng("A3:A4"),
        &[SortKey {
            index: 0,
            descending: false,
            on: SortOn::Values,
        }],
        false,
        false,
    )
    .unwrap();
    assert_eq!(read(&mut b, "A4", Read::Value), text("東京都に行く"));
    assert_eq!(ph(&mut b, "A4"), Value::text("トウキョウトニイク"));
    // Filled down.
    b.auto_fill(0, rng("E1"), rng("E1:E2"), crate::patch::Fill::Copy)
        .unwrap();
    assert_eq!(ph(&mut b, "E2"), Value::text("トウキョウ"), "filled");
}

/// Furigana given to a cell as `Phonetics.Add`, `Phonetic.CharacterType` and `Alignment` give
/// them: kept in the characters the cell shows them in, and the formulas that read the cell
/// calculated again, though its value is the same.
#[test]
fn phonetic_follows_furigana_given() {
    let mut b = Book::open_bytes(&with_furigana()).unwrap();
    formula(&mut b, "C1", "=PHONETIC(A4)");
    formula(&mut b, "C2", "=PHONETIC(A1)");
    assert_eq!(read(&mut b, "C1", Read::Value), text("ヒラガナ"));
    let a4 = CellRef::new(3, 0);
    b.set_phonetics(0, a4, &[(0, 4, "かな".into())]).unwrap();
    assert_eq!(
        read(&mut b, "C1", Read::Value),
        text("カナ"),
        "kept as katakana"
    );
    assert_eq!(
        b.phonetics_at(0, a4).unwrap(),
        serde_json::json!({ "text": true, "runs": [[1, 4, "カナ"]], "visible": false, "kind": 1, "alignment": 1, "font": { "name": "Calibri", "size": 6.0, "colorIndex": -4105.0 } })
    );
    b.set_phonetic_shown(0, a4, Some(2), Some(2), None).unwrap();
    assert_eq!(
        read(&mut b, "C1", Read::Value),
        text("かな"),
        "the readings in hiragana"
    );
    assert_eq!(
        b.phonetics_at(0, a4).unwrap(),
        serde_json::json!({ "text": true, "runs": [[1, 4, "かな"]], "visible": false, "kind": 2, "alignment": 2, "font": { "name": "Calibri", "size": 6.0, "colorIndex": -4105.0 } })
    );
    b.set_phonetics(0, CellRef::new(0, 0), &[]).unwrap();
    assert_eq!(read(&mut b, "C2", Read::Value), text("東京"), "taken away");
    // A number takes none.
    put(&mut b, "B1", num(5.0));
    b.set_phonetics(0, CellRef::new(0, 1), &[(0, 1, "ご".into())])
        .unwrap();
    assert_eq!(
        b.phonetics_at(0, CellRef::new(0, 1)).unwrap()["text"],
        false
    );
}

#[test]
fn saved_workbooks_read_back() {
    let mut b = Book::new_book();
    b.set_values(0, rng("A1:A2"), &[vec![num(2.0)], vec![text("x")]])
        .unwrap();
    b.set_formulas(0, rng("B1"), &[vec![text("=A1*3")]], false)
        .unwrap();
    b.set_formulas(0, rng("C1"), &[vec![text("=SEQUENCE(3)")]], true)
        .unwrap();
    put(&mut b, "D1", Val::Date(46085.0));
    b.add_name("Two", None, "Sheet1!$A$1").unwrap();
    let bytes = b.to_bytes().unwrap();

    let mut b = Book::open_bytes(&bytes).unwrap();
    assert_eq!(read(&mut b, "A1", Read::Value), num(2.0));
    assert_eq!(read(&mut b, "A2", Read::Value), text("x"));
    assert_eq!(read(&mut b, "B1", Read::Value), num(6.0));
    assert_eq!(read(&mut b, "B1", Read::Formula), text("=A1*3"));
    assert_eq!(
        b.get(0, rng("C1:C3"), Read::Value).unwrap(),
        vec![vec![num(1.0)], vec![num(2.0)], vec![num(3.0)]]
    );
    assert_eq!(read(&mut b, "C1", Read::Formula2), text("=SEQUENCE(3)"));
    assert_eq!(read(&mut b, "D1", Read::Value), Val::Date(46085.0));
    assert_eq!(b.resolve(0, "Two"), Some((0, rng("A1"))));
    // Still calculated after reading.
    put(&mut b, "A1", num(5.0));
    assert_eq!(read(&mut b, "B1", Read::Value), num(15.0));

    // What was emptied is empty in the file.
    b.clear(0, rng("A2"), false).unwrap();
    let bytes = b.to_bytes().unwrap();
    let mut b = Book::open_bytes(&bytes).unwrap();
    assert_eq!(read(&mut b, "A2", Read::Value), Val::Empty);
}

/// A formula the file marks a dynamic-array formula (`cm`) is written as one, even when it gives
/// one value either way (`=Sheet1!A1:A1`): Excel keeps it so, and its calculation chain (kept as
/// read) marks it an array formula, which a plain formula would contradict (Excel does not open
/// the workbook then).
#[test]
fn dynamic_array_formulas_of_the_file_stay_so() {
    let mut file = umya_spreadsheet::new_file();
    let ws = file.sheet_mut(0).unwrap();
    ws.cell_mut((1, 1)).set_value_number(7);
    let mut f = umya_spreadsheet::structs::CellFormula::default();
    f.set_text("Sheet1!A1:A1");
    f.set_formula_type(umya_spreadsheet::structs::CellFormulaValues::Array);
    f.set_reference("B2");
    f.set_dynamic_array(true);
    ws.cell_mut((2, 2)).cell_value_mut().set_formula_obj(f);
    ws.cell_mut((2, 2)).set_formula_result_number(7.0);
    let mut bytes = Vec::new();
    umya_spreadsheet::writer::xlsx::write_writer(&file, Cursor::new(&mut bytes)).unwrap();

    let mut b = Book::open_bytes(&bytes).unwrap();
    put(&mut b, "C3", num(1.0));
    let bytes = b.to_bytes().unwrap();
    let file = umya_spreadsheet::reader::xlsx::read_reader(Cursor::new(bytes)).unwrap();
    let f = file
        .sheet(0)
        .unwrap()
        .cell((2, 2))
        .unwrap()
        .formula_obj()
        .unwrap();
    assert_eq!(
        *f.formula_type(),
        umya_spreadsheet::structs::CellFormulaValues::Array
    );
    assert!(f.dynamic_array());
}

/// RAND and NOW are calculated again when a workbook is opened (as Excel opens it), not when it
/// is opened with its saved values (the page that edits it, drawn again after a shape changed).
#[test]
fn volatile_formulas_keep_their_saved_values_when_asked() {
    let mut file = umya_spreadsheet::new_file();
    let ws = file.sheet_mut(0).unwrap();
    ws.cell_mut((1, 1)).set_formula("RAND()+5");
    ws.cell_mut((1, 1)).set_formula_result_number(42.0);
    ws.cell_mut((2, 1)).set_formula("A1*2");
    ws.cell_mut((2, 1)).set_formula_result_number(84.0);
    let mut bytes = Vec::new();
    umya_spreadsheet::writer::xlsx::write_writer(&file, Cursor::new(&mut bytes)).unwrap();

    let mut saved = Book::open_bytes_as(&bytes, false).unwrap();
    assert_eq!(read(&mut saved, "A1", Read::Value), num(42.0));
    assert_eq!(read(&mut saved, "B1", Read::Value), num(84.0));
    let mut opened = Book::open_bytes(&bytes).unwrap();
    let Val::Num(a) = read(&mut opened, "A1", Read::Value) else {
        panic!("not a number")
    };
    assert!((5.0..6.0).contains(&a));
    assert_eq!(read(&mut opened, "B1", Read::Value), num(a * 2.0));
}

/// What the formulas with INDIRECT of a workbook opened with its saved values read is learnt
/// before an edit (`learn_pending`, which RAS on web calls while idle): an edit of a cell they
/// do not read leaves them as they were saved (it calculated them all before).
#[test]
fn formulas_with_indirect_learn_what_they_read_before_an_edit() {
    let mut file = umya_spreadsheet::new_file();
    let ws = file.sheet_mut(0).unwrap();
    ws.cell_mut((1, 1)).set_value_number(1.0);
    for row in 1..=3 {
        ws.cell_mut((2, row)).set_formula("INDIRECT(\"A1\")*2");
        // (Not what the formula gives: whether it is calculated again shows.)
        ws.cell_mut((2, row)).set_formula_result_number(99.0);
    }
    let mut bytes = Vec::new();
    umya_spreadsheet::writer::xlsx::write_writer(&file, Cursor::new(&mut bytes)).unwrap();

    let mut before = Book::open_bytes_as(&bytes, false).unwrap();
    put(&mut before, "C5", Val::Num(1.0));
    assert_eq!(read(&mut before, "B1", Read::Value), num(2.0));

    let mut b = Book::open_bytes_as(&bytes, false).unwrap();
    assert_eq!(b.learn_pending(2), 1);
    assert_eq!(b.learn_pending(2), 0);
    assert_eq!(read(&mut b, "B1", Read::Value), num(99.0));
    put(&mut b, "C5", Val::Num(1.0));
    assert_eq!(read(&mut b, "B3", Read::Value), num(99.0));
    put(&mut b, "A1", Val::Num(4.0));
    assert_eq!(read(&mut b, "B3", Read::Value), num(8.0));
}

#[test]
fn formulas_the_engine_does_not_know_keep_their_values() {
    // A workbook saved with a formula calling a VBA function: its saved value stays.
    let mut file = umya_spreadsheet::new_file();
    let ws = file.sheet_mut(0).unwrap();
    ws.cell_mut((1, 1)).set_formula("MyVbaFunction(2)");
    ws.cell_mut((1, 1)).set_formula_result_number(42.0);
    ws.cell_mut((2, 1)).set_formula("A1+1");
    ws.cell_mut((2, 1)).set_formula_result_number(43.0);
    let mut buf = Vec::new();
    umya_spreadsheet::writer::xlsx::write_writer(&file, &mut buf).unwrap();
    let mut b = Book::open_bytes(&buf).unwrap();
    assert_eq!(read(&mut b, "A1", Read::Value), num(42.0));
    assert_eq!(read(&mut b, "B1", Read::Value), num(43.0));
    b.calculate();
    assert_eq!(read(&mut b, "B1", Read::Value), num(43.0));
}

#[test]
fn r1c1_formulas() {
    let mut b = Book::new_book();
    b.set_values(
        0,
        rng("A1:A3"),
        &[vec![num(1.0)], vec![num(2.0)], vec![num(3.0)]],
    )
    .unwrap();
    b.set_formulas_r1c1(0, rng("B1:B3"), &[vec![text("=RC[-1]*2")]])
        .unwrap();
    assert_eq!(
        b.get(0, rng("B1:B3"), Read::Value).unwrap(),
        vec![vec![num(2.0)], vec![num(4.0)], vec![num(6.0)]]
    );
    assert_eq!(read(&mut b, "B2", Read::Formula), text("=A2*2"));
    assert_eq!(read(&mut b, "B2", Read::FormulaR1C1), text("=RC[-1]*2"));
    b.set_formulas_r1c1(0, rng("C1"), &[vec![text("=SUM(R1C1:R3C1)&\"RC\"")]])
        .unwrap();
    assert_eq!(
        read(&mut b, "C1", Read::Formula),
        text("=SUM($A$1:$A$3)&\"RC\"")
    );
    assert_eq!(read(&mut b, "C1", Read::Value), text("6RC"));
}

#[test]
fn copies_move_relative_references() {
    let mut b = Book::new_book();
    b.set_values(0, rng("A1:A2"), &[vec![num(1.0)], vec![num(2.0)]])
        .unwrap();
    b.set_formulas(0, rng("B1"), &[vec![text("=A1*10")]], false)
        .unwrap();
    put(&mut b, "C1", Val::Date(46085.0));
    b.copy(0, rng("B1:C1"), 0, at("B2")).unwrap();
    assert_eq!(read(&mut b, "B2", Read::Formula), text("=A2*10"));
    assert_eq!(read(&mut b, "B2", Read::Value), num(20.0));
    assert_eq!(read(&mut b, "C2", Read::Value), Val::Date(46085.0));
}

// ---------------------------------------------------------------------------- cells inserted and deleted

fn formula(b: &mut Book, a1: &str, f: &str) {
    b.set_formulas(0, rng(a1), &[vec![text(f)]], false).unwrap();
}

/// A1:C4 of numbers (row * 10 + column), and formulas that read them.
fn grid() -> Book {
    let mut b = Book::new_book();
    for row in 1..=4u32 {
        for col in 1..=3u32 {
            let a1 = CellRef::new(row - 1, col - 1).a1();
            put(&mut b, &a1, num(f64::from(row * 10 + col)));
        }
    }
    formula(&mut b, "E1", "=SUM(A1:A4)");
    formula(&mut b, "E2", "=B3*2");
    formula(&mut b, "E3", "=$C$4");
    b
}

#[test]
fn rows_inserted_and_deleted_move_cells_and_references() {
    let mut b = grid();
    b.set_format(0, rng("A2:C2"), "font.bold", &Val::Bool(true))
        .unwrap();
    b.insert_cells(0, RangeRef::rows(2, 3), false, false)
        .unwrap();
    assert_eq!(read(&mut b, "A3", Read::Value), Val::Empty);
    assert_eq!(read(&mut b, "A5", Read::Value), num(31.0));
    assert_eq!(read(&mut b, "E1", Read::Formula), text("=SUM(A1:A6)"));
    assert_eq!(
        read(&mut b, "E1", Read::Value),
        num(11.0 + 21.0 + 31.0 + 41.0)
    );
    // The formulas of the rows that moved moved too.
    assert_eq!(read(&mut b, "E2", Read::Formula), text("=B5*2"));
    assert_eq!(read(&mut b, "E5", Read::Formula), text("=$C$6"));
    // The new rows take the format of the row above.
    assert_eq!(
        b.format_of(0, rng("A3:C4"), "font.bold").unwrap(),
        Some(Val::Bool(true))
    );
    assert_eq!(
        b.format_of(0, rng("A5"), "font.bold").unwrap(),
        Some(Val::Bool(false))
    );

    b.delete_cells(0, RangeRef::rows(0, 1), false).unwrap();
    assert_eq!(read(&mut b, "A3", Read::Value), num(31.0));
    assert_eq!(read(&mut b, "E3", Read::Formula), text("=$C$4"));
    // The cells a formula read are gone.
    b.delete_cells(0, RangeRef::rows(3, 3), false).unwrap();
    assert_eq!(read(&mut b, "E3", Read::Formula), text("=#REF!"));
    assert_eq!(read(&mut b, "E3", Read::Value), Val::Err(2023));
}

#[test]
fn cells_shift_within_their_columns_or_rows() {
    let mut b = grid();
    // B2 inserted, column B moving down from there.
    b.insert_cells(0, rng("B2"), false, false).unwrap();
    assert_eq!(
        b.get(0, rng("A2:C3"), Read::Value).unwrap(),
        vec![
            vec![num(21.0), Val::Empty, num(23.0)],
            vec![num(31.0), num(22.0), num(33.0)]
        ]
    );
    assert_eq!(read(&mut b, "B5", Read::Value), num(42.0));
    assert_eq!(read(&mut b, "E2", Read::Formula), text("=B4*2"));
    assert_eq!(read(&mut b, "E1", Read::Formula), text("=SUM(A1:A4)"));
    // A1 deleted, row 1 moving left: the formula in E1 comes to D1.
    b.delete_cells(0, rng("A1"), true).unwrap();
    assert_eq!(
        b.get(0, rng("A1:C1"), Read::Value).unwrap(),
        vec![vec![num(12.0), num(13.0), Val::Empty]]
    );
    assert_eq!(read(&mut b, "D1", Read::Formula), text("=SUM(A1:A4)"));
    assert_eq!(read(&mut b, "A2", Read::Value), num(21.0));
    // Columns.
    b.insert_cells(0, RangeRef::cols(0, 0), true, false)
        .unwrap();
    assert_eq!(read(&mut b, "B2", Read::Value), num(21.0));
    assert_eq!(read(&mut b, "F2", Read::Formula), text("=C4*2"));
}

#[test]
fn what_excel_refuses_to_move() {
    let mut b = grid();
    put(&mut b, &CellRef::new(MAX_ROWS - 1, 0).a1(), num(1.0));
    assert!(
        b.insert_cells(0, RangeRef::rows(0, 0), false, false)
            .unwrap_err()
            .contains("押し出す")
    );
    assert!(b.insert_cells(0, rng("B1"), false, false).is_ok());
    b.merge_cells(0, rng("B3:C3"), false).unwrap();
    assert!(
        b.insert_cells(0, rng("B1"), false, false)
            .unwrap_err()
            .contains("結合")
    );
    // Whole rows take merged cells along.
    b.delete_cells(0, RangeRef::rows(0, 0), false).unwrap();
    assert_eq!(b.merge_area(0, at("C2")), rng("B2:C2"));
}

// ---------------------------------------------------------------------------- copying and moving

#[test]
fn formulas_pasted_transposed_and_with_operations() {
    // What Excel 2021 writes (checked with Range.PasteSpecial).
    let mut b = Book::new_book();
    b.add_sheet(1, Some("Other")).unwrap();
    for (a1, f) in [
        ("C2", "=B2"),
        ("D2", "=$B2"),
        ("B3", "=B$2"),
        ("C3", "=$B$2+A1"),
        ("D3", "=SUM(B2:C2)+Z9"),
        ("B4", "=$Z$9+Z$9+$Z9+SUM(2:2)"),
        ("C4", "=Other!B2+Other!$B$2+SUM(B:B)+SUM($A:$C)"),
    ] {
        formula(&mut b, a1, f);
    }
    put(&mut b, "B2", num(1.0));
    let transposed = Paste {
        transpose: true,
        ..Paste::all()
    };
    b.paste(0, rng("B2:D4"), 0, at("G10"), &transposed).unwrap();
    for (a1, f) in [
        ("G11", "=G10"),
        ("G12", "=G$10"),
        ("H10", "=$G10"),
        ("H11", "=$G$10+F9"),
        ("H12", "=SUM(G10:G11)+N34"),
        ("I10", "=$Z$9+Z$9+$Z9+SUM(G$9:G$1048576)"),
        ("I11", "=Other!G10+Other!$B$2+SUM($F10:$XFD10)+SUM($A:$C)"),
    ] {
        assert_eq!(read(&mut b, a1, Read::Formula), text(f), "{a1}");
    }

    // Formulas pasted with an operation are joined to what the cells have.
    formula(&mut b, "B20", "=A20*2");
    put(&mut b, "B21", num(7.0));
    formula(&mut b, "B22", "=A22+1");
    formula(&mut b, "B23", "=A23");
    put(&mut b, "E20", num(100.0));
    formula(&mut b, "E21", "=C21*3");
    formula(&mut b, "E22", "=C22*3");
    put(&mut b, "E24", text("abc"));
    let add = Paste {
        op: PasteOp::Add,
        ..Paste::all()
    };
    b.paste(0, rng("B20:B24"), 0, at("E20"), &add).unwrap();
    for (a1, f) in [
        ("E20", "=100+(D20*2)"),
        ("E21", "=(C21*3)+7"),
        ("E22", "=(C22*3)+(D22+1)"),
        ("E23", "=0+(D23)"),
    ] {
        assert_eq!(read(&mut b, a1, Read::Formula), text(f), "{a1}");
    }
    assert_eq!(read(&mut b, "E24", Read::Value), text("abc"));
    // Values pasted with an operation are worked out, formulas or not.
    let values = Paste {
        what: PasteWhat::Values,
        op: PasteOp::Multiply,
        ..Paste::all()
    };
    put(&mut b, "A20", num(5.0));
    put(&mut b, "H20", num(3.0));
    b.paste(0, rng("B20"), 0, at("H20"), &values).unwrap();
    assert_eq!(read(&mut b, "H20", Read::Formula), text("30"));
}

#[test]
fn pasting_values_formats_and_operations() {
    let mut b = grid();
    b.set_number_format(0, rng("E1"), "#,##0").unwrap();
    b.set_format(0, rng("E1"), "interior.color", &num(255.0))
        .unwrap();
    let values = Paste {
        what: PasteWhat::Values,
        ..Paste::all()
    };
    b.paste(0, rng("E1:E2"), 0, at("G1"), &values).unwrap();
    assert_eq!(read(&mut b, "G1", Read::Formula), text("104"));
    assert_eq!(read(&mut b, "G1", Read::NumberFormat), text("General"));
    b.paste(
        0,
        rng("E1"),
        0,
        at("G1"),
        &Paste {
            what: PasteWhat::Formats,
            ..Paste::all()
        },
    )
    .unwrap();
    assert_eq!(read(&mut b, "G1", Read::Text), text("104"));
    assert_eq!(read(&mut b, "G1", Read::NumberFormat), text("#,##0"));
    assert_eq!(
        b.format_of(0, rng("G1"), "interior.color").unwrap(),
        Some(num(255.0))
    );
    // All: the formula with its references moved, and the format.
    b.copy(0, rng("E1"), 0, at("F2")).unwrap();
    assert_eq!(read(&mut b, "F2", Read::Formula), text("=SUM(B2:B5)"));
    assert_eq!(
        b.format_of(0, rng("F2"), "interior.color").unwrap(),
        Some(num(255.0))
    );
    // Operations and transposing.
    b.paste(
        0,
        rng("A1:A2"),
        0,
        at("B1"),
        &Paste {
            what: PasteWhat::Values,
            op: PasteOp::Add,
            ..Paste::all()
        },
    )
    .unwrap();
    assert_eq!(
        b.get(0, rng("B1:B2"), Read::Value).unwrap(),
        vec![vec![num(23.0)], vec![num(43.0)]]
    );
    b.paste(
        0,
        rng("A1:A3"),
        0,
        at("A7"),
        &Paste {
            what: PasteWhat::Values,
            transpose: true,
            ..Paste::all()
        },
    )
    .unwrap();
    assert_eq!(
        b.get(0, rng("A7:C7"), Read::Value).unwrap(),
        vec![vec![num(11.0), num(21.0), num(31.0)]]
    );
    // Empty cells are skipped when asked.
    put(&mut b, "H1", num(1.0));
    put(&mut b, "H2", num(2.0));
    b.paste(
        0,
        rng("I1:I2"),
        0,
        at("H1"),
        &Paste {
            skip_blanks: true,
            ..Paste::all()
        },
    )
    .unwrap();
    assert_eq!(read(&mut b, "H2", Read::Value), num(2.0));
    b.copy(0, rng("I1:I2"), 0, at("H1")).unwrap();
    assert_eq!(read(&mut b, "H2", Read::Value), Val::Empty);
}

#[test]
fn cut_cells_take_their_references_along() {
    let mut b = grid();
    formula(&mut b, "A5", "=A4+B1");
    b.move_cells(0, rng("A4:A5"), 0, at("G1")).unwrap();
    assert_eq!(read(&mut b, "A4", Read::Value), Val::Empty);
    assert_eq!(read(&mut b, "G1", Read::Value), num(41.0));
    // The formula that moved keeps what it read; the reference to the cell that moved follows.
    assert_eq!(read(&mut b, "G2", Read::Formula), text("=G1+B1"));
    assert_eq!(read(&mut b, "E1", Read::Formula), text("=SUM(A1:A4)"));
    // To another sheet.
    b.add_sheet(1, Some("別")).unwrap();
    b.move_cells(0, rng("G1:G2"), 1, at("A1")).unwrap();
    assert_eq!(
        b.get(1, rng("A2"), Read::Formula).unwrap(),
        vec![vec![text("=A1+Sheet1!B1")]]
    );
    assert_eq!(
        b.get(1, rng("A2"), Read::Value).unwrap(),
        vec![vec![num(53.0)]]
    );
    formula(&mut b, "F1", "=C1");
    b.move_cells(0, rng("C1"), 1, at("C3")).unwrap();
    assert_eq!(read(&mut b, "F1", Read::Formula), text("=別!C3"));
}

// ---------------------------------------------------------------------------- sorting and filtering

fn people() -> Book {
    let mut b = Book::new_book();
    let rows = [
        ("名前", "部署", "年齢"),
        ("佐藤", "営業", "41"),
        ("鈴木", "開発", "29"),
        ("高橋", "営業", "35"),
        ("田中", "総務", ""),
        ("伊藤", "開発", "52"),
    ];
    for (i, (a, c, d)) in rows.iter().enumerate() {
        b.set_values(
            0,
            RangeRef::new(CellRef::new(i as u32, 0), CellRef::new(i as u32, 2)),
            &[vec![text(a), text(c), text(d)]],
        )
        .unwrap();
    }
    b
}

fn column(b: &mut Book, a1: &str) -> Vec<Val> {
    b.get(0, rng(a1), Read::Value)
        .unwrap()
        .into_iter()
        .map(|mut r| r.remove(0))
        .collect()
}

#[test]
fn sorting_orders_rows_as_excel_does() {
    let mut b = people();
    formula(&mut b, "D2", "=C2+1");
    b.set_format(0, rng("A3"), "font.italic", &Val::Bool(true))
        .unwrap();
    assert!(b.guess_header(0, rng("A1:C6")));
    b.sort(
        0,
        rng("A2:D6"),
        &[SortKey {
            index: 2,
            descending: true,
            on: SortOn::Values,
        }],
        false,
        false,
    )
    .unwrap();
    // Empty cells last, also when descending.
    assert_eq!(
        column(&mut b, "C2:C6"),
        vec![num(52.0), num(41.0), num(35.0), num(29.0), Val::Empty]
    );
    assert_eq!(
        column(&mut b, "A2:A6"),
        vec![
            text("伊藤"),
            text("佐藤"),
            text("高橋"),
            text("鈴木"),
            text("田中")
        ]
    );
    // The formula and the format came along.
    assert_eq!(read(&mut b, "D3", Read::Formula), text("=C3+1"));
    assert_eq!(read(&mut b, "D3", Read::Value), num(42.0));
    assert_eq!(
        b.format_of(0, rng("A5"), "font.italic").unwrap(),
        Some(Val::Bool(true))
    );
    assert_eq!(
        b.format_of(0, rng("A3"), "font.italic").unwrap(),
        Some(Val::Bool(false))
    );
    // Two keys.
    b.sort(
        0,
        rng("A2:D6"),
        &[
            SortKey {
                index: 1,
                descending: false,
                on: SortOn::Values,
            },
            SortKey {
                index: 2,
                descending: false,
                on: SortOn::Values,
            },
        ],
        false,
        false,
    )
    .unwrap();
    assert_eq!(
        column(&mut b, "A2:A6"),
        vec![
            text("高橋"),
            text("佐藤"),
            text("田中"),
            text("鈴木"),
            text("伊藤")
        ]
    );
}

#[test]
fn filters_hide_the_rows_that_do_not_pass() {
    let mut b = people();
    formula(&mut b, "E1", "=SUBTOTAL(109,C2:C6)");
    b.set_auto_filter(0, Some(rng("A1:C6"))).unwrap();
    b.set_filter(
        0,
        1,
        Some(FilterCriterion::Values {
            values: vec!["営業".into(), "開発".into()],
            blanks: false,
        }),
    )
    .unwrap();
    assert!(b.filter_mode(0));
    assert_eq!(b.hidden(0, false, 4, 4), Some(true));
    assert_eq!(
        b.visible_areas(0, rng("A1:C6")),
        vec![rng("A1:C4"), rng("A6:C6")]
    );
    assert_eq!(
        read(&mut b, "E1", Read::Value),
        num(41.0 + 29.0 + 35.0 + 52.0)
    );
    b.set_filter(
        0,
        2,
        Some(FilterCriterion::Custom {
            a: (">=".into(), "35".into()),
            b: Some(("<".into(), "50".into())),
            and: true,
        }),
    )
    .unwrap();
    assert_eq!(b.visible_areas(0, rng("A2:A6")), vec![rng("A2"), rng("A4")]);
    assert_eq!(read(&mut b, "E1", Read::Value), num(76.0));
    // Saved with the filter, and read back with it.
    let bytes = b.to_bytes().unwrap();
    let mut saved = Book::open_bytes(&bytes).unwrap();
    assert_eq!(saved.auto_filter(0), Some((rng("A1:C6"), vec![1, 2])));
    assert_eq!(saved.hidden(0, false, 2, 2), Some(true));
    saved.show_all(0).unwrap();
    assert_eq!(saved.hidden(0, false, 0, 5), Some(false));
    // One field cleared, then the filter removed.
    b.set_filter(0, 1, None).unwrap();
    assert_eq!(b.visible_areas(0, rng("A2:A6")), vec![rng("A2"), rng("A4")]);
    b.set_filter(
        0,
        2,
        Some(FilterCriterion::Custom {
            a: ("=".into(), "*藤".into()),
            b: None,
            and: true,
        }),
    )
    .unwrap();
    assert_eq!(b.hidden(0, false, 1, 5), Some(true));
    b.set_filter(0, 2, None).unwrap();
    b.set_filter(
        0,
        0,
        Some(FilterCriterion::Custom {
            a: ("=".into(), "*藤".into()),
            b: None,
            and: true,
        }),
    )
    .unwrap();
    assert_eq!(b.visible_areas(0, rng("A2:A6")), vec![rng("A2"), rng("A6")]);
    b.set_auto_filter(0, None).unwrap();
    assert_eq!(b.hidden(0, false, 0, 5), Some(false));
    assert!(!b.filter_mode(0));
}

#[test]
fn special_cells_duplicates_and_advanced_filters() {
    let mut b = people();
    formula(&mut b, "D2", "=C2*2");
    assert_eq!(
        b.special_cells(0, rng("A1:D6"), Special::Formulas(23))
            .unwrap(),
        vec![rng("D2")]
    );
    assert_eq!(
        b.special_cells(0, rng("A1:D6"), Special::Constants(1))
            .unwrap(),
        vec![rng("C2:C4"), rng("C6")]
    );
    assert_eq!(
        b.special_cells(0, rng("A1:D6"), Special::Blanks).unwrap(),
        vec![rng("D1"), rng("D3:D4"), rng("C5:D5"), rng("D6")]
    );
    assert_eq!(
        b.special_cells(0, rng("A1"), Special::LastCell).unwrap(),
        vec![rng("D6")]
    );

    // The list filtered by a range of criteria, copied elsewhere.
    b.set_values(
        0,
        rng("G1:H2"),
        &[
            vec![text("部署"), text("年齢")],
            vec![text("営業"), text(">40")],
        ],
    )
    .unwrap();
    put(&mut b, "G3", text("開"));
    b.advanced_filter(
        0,
        rng("A1:C6"),
        Some((0, rng("G1:H3"))),
        Some((0, rng("J1"))),
        false,
    )
    .unwrap();
    assert_eq!(
        b.get(0, rng("J1:L4"), Read::Value).unwrap(),
        vec![
            vec![text("名前"), text("部署"), text("年齢")],
            vec![text("佐藤"), text("営業"), num(41.0)],
            vec![text("鈴木"), text("開発"), num(29.0)],
            vec![text("伊藤"), text("開発"), num(52.0)],
        ]
    );
    // In place, and unique values of one column.
    b.advanced_filter(0, rng("B1:B6"), None, None, true)
        .unwrap();
    assert!(b.filter_mode(0));
    assert_eq!(
        b.visible_areas(0, rng("B1:B6")),
        vec![rng("B1:B3"), rng("B5")]
    );
    b.show_all(0).unwrap();
    assert!(!b.filter_mode(0));
    assert_eq!(b.hidden(0, false, 0, 5), Some(false));

    assert_eq!(b.remove_duplicates(0, rng("A2:C6"), &[1]).unwrap(), 2);
    assert_eq!(
        column(&mut b, "A2:A6"),
        vec![
            text("佐藤"),
            text("鈴木"),
            text("田中"),
            Val::Empty,
            Val::Empty
        ]
    );
}

// ---------------------------------------------------------------------------- formats, manual calculation

#[test]
fn formats_are_kept_and_saved() {
    let mut b = grid();
    b.set_format(0, rng("A1:B2"), "font.bold", &Val::Bool(true))
        .unwrap();
    b.set_format(0, rng("A1"), "font.color", &num(255.0))
        .unwrap();
    b.set_format(0, rng("A1"), "font.name", &text("メイリオ"))
        .unwrap();
    b.set_format(0, rng("A1"), "interior.colorindex", &num(6.0))
        .unwrap();
    b.set_format(0, rng("A1:B2"), "borders.9.linestyle", &num(1.0))
        .unwrap();
    b.set_format(0, rng("A1:B2"), "borders.9.weight", &num(-4138.0))
        .unwrap();
    b.set_format(0, rng("C1"), "horizontalalignment", &num(-4108.0))
        .unwrap();
    b.set_format(0, RangeRef::cols(2, 2), "columnwidth", &num(20.0))
        .unwrap();
    b.set_format(0, RangeRef::rows(1, 1), "rowheight", &num(30.0))
        .unwrap();
    b.set_format(0, RangeRef::cols(5, 5), "font.italic", &Val::Bool(true))
        .unwrap();
    put(&mut b, "F3", num(1.0));
    b.merge_cells(0, rng("A6:C6"), false).unwrap();
    let bytes = b.to_bytes().unwrap();
    let mut b = Book::open_bytes(&bytes).unwrap();
    assert_eq!(
        b.format_of(0, rng("A1:B2"), "font.bold").unwrap(),
        Some(Val::Bool(true))
    );
    assert_eq!(b.format_of(0, rng("A1:C3"), "font.bold").unwrap(), None);
    assert_eq!(
        b.format_of(0, rng("A1"), "font.color").unwrap(),
        Some(num(255.0))
    );
    assert_eq!(
        b.format_of(0, rng("A1"), "font.name").unwrap(),
        Some(text("メイリオ"))
    );
    assert_eq!(
        b.format_of(0, rng("A1"), "interior.color").unwrap(),
        Some(num(65535.0))
    );
    assert_eq!(
        b.format_of(0, rng("A1"), "interior.colorindex").unwrap(),
        Some(num(6.0))
    );
    assert_eq!(
        b.format_of(0, rng("A2:B2"), "borders.9.weight").unwrap(),
        Some(num(-4138.0))
    );
    assert_eq!(
        b.format_of(0, rng("A1:B1"), "borders.-4107.linestyle")
            .unwrap(),
        Some(num(-4142.0))
    );
    assert_eq!(
        b.format_of(0, rng("C1"), "horizontalalignment").unwrap(),
        Some(num(-4108.0))
    );
    assert_eq!(
        b.format_of(0, rng("C1"), "columnwidth").unwrap(),
        Some(num(20.0))
    );
    assert_eq!(
        b.format_of(0, rng("A2"), "rowheight").unwrap(),
        Some(num(30.0))
    );
    // A cell written into a formatted column has the column's format.
    assert_eq!(
        b.format_of(0, rng("F3"), "font.italic").unwrap(),
        Some(Val::Bool(true))
    );
    assert_eq!(
        b.format_of(0, rng("F9"), "font.italic").unwrap(),
        Some(Val::Bool(true))
    );
    assert_eq!(
        b.format_of(0, rng("A6:C6"), "mergecells").unwrap(),
        Some(Val::Bool(true))
    );
    b.clear_formats(0, rng("A1:C6")).unwrap();
    assert_eq!(
        b.format_of(0, rng("A1:C6"), "font.bold").unwrap(),
        Some(Val::Bool(false))
    );
    assert_eq!(
        b.format_of(0, rng("A6:C6"), "mergecells").unwrap(),
        Some(Val::Bool(false))
    );
}

#[test]
fn manual_calculation_is_the_workbooks_and_an_array_entered_spills() {
    let mut b = grid();
    b.set_manual(true);
    b.set_formulas(0, rng("H1"), &[vec![text("=SEQUENCE(2)*B3")]], true)
        .unwrap();
    // The formula entered is worked out, and spills; what reads a cell written since waits.
    assert_eq!(read(&mut b, "H2", Read::Value), num(64.0));
    put(&mut b, "B3", num(1.0));
    assert_eq!(read(&mut b, "H2", Read::Value), num(64.0));
    b.recalculate();
    assert_eq!(read(&mut b, "H2", Read::Value), num(2.0));
    // The mode is saved with the workbook, and what was spilled as cells.
    let bytes = b.to_bytes().unwrap();
    assert_eq!(read(&mut b, "H2", Read::Value), num(2.0));
    let mut again = Book::open_bytes(&bytes).unwrap();
    assert!(again.manual());
    assert_eq!(read(&mut again, "H2", Read::Value), num(2.0));
    put(&mut again, "B3", num(5.0));
    assert_eq!(read(&mut again, "H2", Read::Value), num(2.0));
    again.set_manual(false);
    assert_eq!(read(&mut again, "H2", Read::Value), num(10.0));
}

#[test]
fn manual_calculation_waits_for_calculate() {
    let mut b = grid();
    assert_eq!(read(&mut b, "E2", Read::Value), num(64.0));
    b.set_manual(true);
    put(&mut b, "B3", num(1.0));
    assert_eq!(read(&mut b, "E2", Read::Value), num(64.0));
    // A formula is worked out when it is entered; what reads it waits.
    formula(&mut b, "F1", "=E2+B3");
    formula(&mut b, "F2", "=F1*10");
    assert_eq!(read(&mut b, "F1", Read::Value), num(65.0));
    b.recalculate();
    assert_eq!(read(&mut b, "E2", Read::Value), num(2.0));
    assert_eq!(read(&mut b, "F2", Read::Value), num(30.0));
    b.set_manual(false);
    put(&mut b, "B3", num(5.0));
    assert_eq!(b.calculated_sheets(), vec![0]);
    assert_eq!(read(&mut b, "F2", Read::Value), num(150.0));
    put(&mut b, "H9", num(5.0));
    assert_eq!(b.calculated_sheets(), Vec::<usize>::new());
}

#[test]
fn sheets_are_copied() {
    let mut b = grid();
    b.set_format(0, rng("A1"), "font.bold", &Val::Bool(true))
        .unwrap();
    let i = b.copy_sheet(0, 1).unwrap();
    assert_eq!((i, b.sheet_name(1)), (1, Some("Sheet1 (2)")));
    assert_eq!(
        b.get(1, rng("E1"), Read::Formula).unwrap(),
        vec![vec![text("=SUM(A1:A4)")]]
    );
    b.set_values(1, rng("A1"), &[vec![num(0.0)]]).unwrap();
    assert_eq!(
        b.get(1, rng("E1"), Read::Value).unwrap(),
        vec![vec![num(93.0)]]
    );
    assert_eq!(read(&mut b, "E1", Read::Value), num(104.0));
    assert_eq!(
        b.format_of(1, rng("A1"), "font.bold").unwrap(),
        Some(Val::Bool(true))
    );
    assert_ne!(b.code_name(0), b.code_name(1));
}

#[test]
fn hyperlinks_are_kept_with_their_cells() {
    let mut b = Book::new_book();
    b.set_values(
        0,
        rng("A1:A3"),
        &[vec![text("a")], vec![text("b")], vec![Val::Num(3.0)]],
    )
    .unwrap();
    b.set_hyperlink(0, rng("A1"), "https://example.com/x", "top", "tip")
        .unwrap();
    b.set_hyperlink(0, rng("A2"), "", "Sheet1!C3", "").unwrap();
    assert!(b.set_hyperlink(0, rng("A3"), "", "", "").is_err());
    let all = b.hyperlinks(0, rng("A1:Z9")).unwrap();
    assert_eq!(
        all.iter()
            .map(|l| (
                l.at.a1(),
                l.address.clone(),
                l.sub_address.clone(),
                l.tip.clone()
            ))
            .collect::<Vec<_>>(),
        vec![
            (
                "A1".into(),
                "https://example.com/x".into(),
                "top".into(),
                "tip".into()
            ),
            (
                "A2".into(),
                String::new(),
                "Sheet1!C3".into(),
                String::new()
            ),
        ]
    );
    // Saved with the workbook, read back.
    let bytes = b.to_bytes().unwrap();
    let mut b = Book::open_bytes(&bytes).unwrap();
    assert_eq!(b.hyperlinks(0, rng("A1:Z9")).unwrap(), all);
    // Taken away: the cell keeps its value and format.
    b.set_format(0, rng("A2"), "font.bold", &Val::Bool(true))
        .unwrap();
    assert_eq!(b.remove_hyperlinks(0, rng("A2:A3")).unwrap(), 1);
    assert_eq!(b.hyperlinks(0, rng("A1:Z9")).unwrap().len(), 1);
    let bytes = b.to_bytes().unwrap();
    let mut b = Book::open_bytes(&bytes).unwrap();
    assert_eq!(b.hyperlinks(0, rng("A1:Z9")).unwrap().len(), 1);
    assert_eq!(
        b.get(0, rng("A2"), Read::Value).unwrap(),
        vec![vec![text("b")]]
    );
    assert_eq!(
        b.format_of(0, rng("A2"), "font.bold").unwrap(),
        Some(Val::Bool(true))
    );
}

#[test]
fn japanese_eras() {
    let mut b = Book::new_book();
    // Typed with an era, as Japanese Excel reads it.
    put(&mut b, "A1", text("R1/5/1"));
    assert_eq!(read(&mut b, "A1", Read::Value2), num(43586.0));
    assert_eq!(read(&mut b, "A1", Read::Text), text("R1.5.1"));
    put(&mut b, "A2", text("令和元年5月2日"));
    assert_eq!(read(&mut b, "A2", Read::Text), text("令和1年5月2日"));
    put(&mut b, "A3", text("H31/4/30"));
    assert_eq!(read(&mut b, "A3", Read::Text), text("H31.4.30"));
    // Formats with eras, and the system's long date.
    for (code, shown) in [
        (
            "[$-ja-JP-x-gannen]ggge\"年\"m\"月\"d\"日\"",
            "令和元年5月1日",
        ),
        ("[$-411]ggge\"年\"m\"月\"d\"日\"(aaa)", "令和1年5月1日(水)"),
        ("gge", "令1"),
        ("[$-F800]dddd, mmmm dd, yyyy", "2019年5月1日"),
    ] {
        b.set_number_format(0, rng("B1"), code).unwrap();
        put(&mut b, "B1", Val::Date(43586.0));
        assert_eq!(read(&mut b, "B1", Read::Text), text(shown), "{code}");
    }
}

#[test]
fn validations_pasted_with_xl_paste_validation() {
    // `Range("B2").Copy` + `Range("D3:D4").PasteSpecial xlPasteValidation`: the rule of B2 goes
    // to D3, and the cells pasted on lose the rule they had.
    let mut b = Book::new_book();
    let rule = |sqref: &str, list: &str| {
        let mut v = umya_spreadsheet::DataValidation::default();
        v.set_type(umya_spreadsheet::DataValidationValues::List);
        v.set_formula1(list);
        v.sequence_of_references_mut().set_sqref(sqref);
        v
    };
    let mut dv = umya_spreadsheet::DataValidations::default();
    dv.add_data_validation_list(rule("B2", "\"a,b\""));
    dv.add_data_validation_list(rule("D2:D5", "\"x,y\""));
    b.file.sheet_mut(0).unwrap().set_data_validations(dv);
    let validation = Paste {
        what: PasteWhat::Validation,
        ..Paste::all()
    };
    b.paste(0, rng("B2"), 0, at("D3"), &validation).unwrap();
    let rules: Vec<(String, Vec<String>)> = b
        .sheet_summary(0)
        .unwrap()
        .validations
        .into_iter()
        .map(|r| (r.ranges, r.formulas))
        .collect();
    assert_eq!(
        rules,
        vec![
            ("B2".to_string(), vec!["\"a,b\"".to_string()]),
            ("D2,D4:D5".to_string(), vec!["\"x,y\"".to_string()]),
            ("D3".to_string(), vec!["\"a,b\"".to_string()]),
        ]
    );
    assert_eq!(PasteWhat::of(6), Some(PasteWhat::Validation));
    // `Range.Clear` takes the rules away; `ClearContents` does not.
    b.clear(0, rng("D2:D4"), false).unwrap();
    assert_eq!(b.sheet_summary(0).unwrap().validations.len(), 3);
    b.clear(0, rng("D2:D4"), true).unwrap();
    let left: Vec<String> = b
        .sheet_summary(0)
        .unwrap()
        .validations
        .into_iter()
        .map(|r| r.ranges)
        .collect();
    assert_eq!(left, vec!["B2".to_string(), "D5".to_string()]);
}

#[test]
fn ranges_and_anchors_are_placed_in_points() {
    use umya_spreadsheet::drawingml::anchor::Anchor;
    let mut b = Book::new_book();
    // Columns 72 px (54 pt) wide, rows 25 px (18.75 pt) high, as the new workbook has them.
    assert_eq!(
        b.range_box(0, rng("B3")).unwrap(),
        [54.0, 37.5, 54.0, 18.75]
    );
    assert_eq!(
        b.range_box(0, rng("A1:C2")).unwrap(),
        [0.0, 0.0, 162.0, 37.5]
    );
    b.set_format(0, rng("A1"), "rowheight", &num(30.0)).unwrap();
    assert_eq!(
        b.range_box(0, rng("B3")).unwrap(),
        [54.0, 48.75, 54.0, 18.75]
    );
    // Two cells and the offsets in them (EMU: 12700 to the point).
    let two = Anchor {
        from: Some((1, 12700, 1, 0)),
        to: Some((2, 0, 3, 6350)),
        ext: None,
        pos: None,
    };
    assert_eq!(
        b.anchor_box(0, &two).unwrap(),
        Some([55.0, 30.0, 53.0, 38.0])
    );
    // One cell and a size; a place on the sheet and a size.
    let one = Anchor {
        from: Some((0, 0, 1, 0)),
        to: None,
        ext: Some((127000, 254000)),
        pos: None,
    };
    assert_eq!(
        b.anchor_box(0, &one).unwrap(),
        Some([0.0, 30.0, 10.0, 20.0])
    );
    let abs = Anchor {
        from: None,
        to: None,
        ext: Some((127000, 127000)),
        pos: Some((254000, 0)),
    };
    assert_eq!(
        b.anchor_box(0, &abs).unwrap(),
        Some([20.0, 0.0, 10.0, 10.0])
    );
    assert_eq!(b.anchor_box(0, &Anchor::default()).unwrap(), None);
    // The cell at a point: on a line, the later cell.
    assert_eq!(b.cell_at_point(0, 54.0, 30.0).unwrap(), at("B2"));
    assert_eq!(b.cell_at_point(0, 53.9, 29.9).unwrap(), at("A1"));
}

#[test]
fn notes_are_written_changed_and_taken_away() {
    let mut b = Book::new_book();
    assert!(!b.set_note(0, at("C2"), Some("二つ目"), "RAS").unwrap());
    assert!(!b.set_note(0, at("B1"), Some("一つ目"), "RAS").unwrap());
    assert!(b.set_note(0, at("C2"), Some("変えた"), "other").unwrap());
    assert!(b.show_note(0, at("B1"), true).unwrap());
    assert!(!b.show_note(0, at("A1"), true).unwrap());
    let notes = b.notes_of(0).unwrap();
    let list: Vec<(CellRef, &str, &str, bool)> = notes
        .iter()
        .map(|n| (n.at, n.text.as_str(), n.author.as_str(), n.visible))
        .collect();
    assert_eq!(
        list,
        [
            (at("B1"), "一つ目", "RAS", true),
            (at("C2"), "変えた", "RAS", false)
        ]
    );
    // Saved and read again.
    let mut b = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
    assert_eq!(b.notes_of(0).unwrap(), notes);
    assert!(b.set_note(0, at("B1"), None, "").unwrap());
    assert!(!b.set_note(0, at("B1"), None, "").unwrap());
    assert_eq!(b.notes_of(0).unwrap().len(), 1);
    assert_eq!(b.sheet_summary(0).unwrap().notes.len(), 1);
    // Rows inserted above: the note moves with its cell.
    b.insert_cells(0, rng("1:2"), false, false).unwrap();
    assert_eq!(b.notes_of(0).unwrap()[0].at, at("C4"));
}

/// The workbook of the sheets copied to another (measured with Excel 2021): `Data` with
/// formulas on itself and names, `Sheet2` that a name refers to, `Tbl` without either.
fn source_book() -> Book {
    let mut b = Book::new_book();
    b.rename_sheet(0, "Data").unwrap();
    b.add_sheet(1, Some("Sheet2")).unwrap();
    b.add_sheet(2, Some("Tbl")).unwrap();
    b.set_values(0, rng("A1:A2"), &[vec![num(1.0)], vec![num(7.0)]])
        .unwrap();
    b.set_values(1, rng("A1"), &[vec![num(5.0)]]).unwrap();
    b.add_name("Rate", None, "=Data!$A$1").unwrap();
    b.add_name("Other", None, "=Sheet2!$A$1").unwrap();
    b.add_name("Unused", None, "=Data!$A$2").unwrap();
    b.add_name("Konst", None, "=10").unwrap();
    b.add_name("Loc", Some(0), "=Data!$A$2").unwrap();
    for (a1, f) in [
        ("B1", "=A1*2"),
        ("D1", "=Rate*2"),
        ("F1", "=Loc"),
        ("G1", "=Konst"),
        ("H1", "=Data!A2"),
    ] {
        formula(&mut b, a1, f);
    }
    b.set_formulas(1, rng("B1"), &[vec![text("=Other")]], false)
        .unwrap();
    b
}

fn names_of(b: &Book) -> Vec<String> {
    let mut v: Vec<String> = b
        .names()
        .into_iter()
        .map(|(n, scope, f)| match scope {
            Some(s) => format!("{}!{n}={f}", b.sheet_name(s).unwrap()),
            None => format!("{n}={f}"),
        })
        .collect();
    v.sort();
    v
}

#[test]
fn sheets_are_copied_to_other_workbooks_as_excel_copies_them() {
    let mut s = source_book();
    let data = s.to_bytes().unwrap();
    assert_eq!(s.export_problem(0, false).unwrap(), None);

    // Into a new workbook: the copy alone, with its name, the names that refer to it and those
    // a formula uses (`Other` refers to another sheet: left behind).
    let mut n = Book::new_book();
    assert_eq!(n.import_sheet(&data, 0, 0, true).unwrap(), 0);
    assert_eq!((n.sheet_count(), n.sheet_name(0)), (1, Some("Data")));
    assert_eq!(
        names_of(&n),
        [
            "Data!Loc=Data!$A$2",
            "Konst=10",
            "Rate=Data!$A$1",
            "Unused=Data!$A$2"
        ]
    );
    let row = n.get(0, rng("B1:H1"), Read::Value).unwrap().remove(0);
    assert_eq!(
        row,
        [
            num(2.0),
            Val::Empty,
            num(2.0),
            Val::Empty,
            num(7.0),
            num(10.0),
            num(7.0)
        ]
    );

    // Into a workbook with a sheet of the name and another `Rate`: `Data (2)`, whose names refer
    // to it; the other `Rate` makes the copy's its own.
    let mut t = Book::new_book();
    t.rename_sheet(0, "Data").unwrap();
    t.set_values(0, rng("B5"), &[vec![num(100.0)]]).unwrap();
    t.add_name("Rate", None, "=Data!$B$5").unwrap();
    assert_eq!(t.import_sheet(&data, 0, 1, false).unwrap(), 1);
    assert_eq!(t.sheet_name(1), Some("Data (2)"));
    assert_eq!(
        names_of(&t),
        [
            "Data (2)!Loc='Data (2)'!$A$2",
            "Data (2)!Rate='Data (2)'!$A$1",
            "Konst=10",
            "Rate=Data!$B$5",
            "Unused='Data (2)'!$A$2"
        ]
    );
    assert_eq!(
        t.get(1, rng("H1"), Read::Formula).unwrap(),
        vec![vec![text("='Data (2)'!A2")]]
    );
    assert_eq!(
        t.get(1, rng("D1"), Read::Value).unwrap(),
        vec![vec![num(2.0)]]
    );
    // Again, first: `Data (3)`; `Unused` is there otherwise now.
    assert_eq!(t.import_sheet(&data, 0, 0, false).unwrap(), 0);
    assert_eq!(t.sheet_name(0), Some("Data (3)"));
    assert!(names_of(&t).contains(&"Data (3)!Unused='Data (3)'!$A$2".to_string()));
    assert!(names_of(&t).contains(&"Data (2)!Loc='Data (2)'!$A$2".to_string()));
    let codes: HashSet<String> = (0..3).filter_map(|i| t.code_name(i)).collect();
    assert_eq!(codes.len(), 3);

    // What refers to other sheets would be an external reference: Excel's.
    s.set_formulas(0, rng("C1"), &[vec![text("=Sheet2!A1")]], false)
        .unwrap();
    assert!(s.export_problem(0, false).unwrap().is_some());
    // A move leaves what refers to the sheet: `Other` refers to `Sheet2`.
    assert!(s.export_problem(1, true).unwrap().is_some());
    assert_eq!(s.export_problem(2, true).unwrap(), None);
    s.remove_moved_sheet(0).unwrap();
    assert!(!names_of(&s).iter().any(|n| n.contains("Loc")));
}

/// A workbook of three sheets A, B and C that refer to each other (as the measurements with
/// Excel 2021 had them).
fn linked_book() -> Book {
    let mut b = Book::new_book();
    b.rename_sheet(0, "A").unwrap();
    b.add_sheet(1, Some("B")).unwrap();
    b.add_sheet(2, Some("C")).unwrap();
    let set = |b: &mut Book, si: usize, a1: &str, f: &str| {
        b.set_formulas(si, rng(a1), &[vec![text(f)]], false)
            .unwrap();
    };
    set(&mut b, 0, "A1", "1");
    set(&mut b, 0, "A2", "=B!A1+1");
    set(&mut b, 0, "A3", "=C!A1*2");
    set(&mut b, 0, "A4", "=SUM(C!A1:A2)");
    set(&mut b, 0, "A5", "=nm+1");
    set(&mut b, 1, "A1", "10");
    set(&mut b, 1, "A2", "=A!A1");
    set(&mut b, 2, "A1", "5");
    set(&mut b, 2, "A2", "7");
    set(&mut b, 2, "B1", "txt");
    set(&mut b, 2, "A3", "=A!A1+B!A1");
    b.add_name("nm", None, "=C!$A$1").unwrap();
    b
}

fn formula_at(b: &mut Book, si: usize, a1: &str) -> Val {
    b.get(si, rng(a1), Read::Formula)
        .unwrap()
        .remove(0)
        .remove(0)
}

#[test]
fn sheets_copied_to_other_workbooks_refer_back_by_links() {
    let mut s = linked_book();
    let data = s.to_bytes().unwrap();
    // Without links, what refers to other sheets needs Excel; with them, not.
    assert!(s.export_problems(&[0, 1], false, false).unwrap().is_some());
    assert_eq!(s.export_problems(&[1, 0], false, true).unwrap(), None);

    // A and B (named in another order) into a new workbook: they refer to each other there,
    // to C by the link.
    let from = LinkTo {
        target: "C:\\dir\\src.xlsx".into(),
        saved: true,
    };
    let mut n = Book::new_book();
    assert_eq!(
        n.import_sheets(&data, &[1, 0], 0, true, Some(&from))
            .unwrap(),
        0
    );
    assert_eq!((n.sheet_name(0), n.sheet_name(1)), (Some("A"), Some("B")));
    assert_eq!(formula_at(&mut n, 0, "A2"), text("=B!A1+1"));
    assert_eq!(
        formula_at(&mut n, 0, "A3"),
        text("='C:\\dir\\[src.xlsx]C'!A1*2")
    );
    assert_eq!(formula_at(&mut n, 1, "A2"), text("=A!A1"));
    let values = n.get(0, rng("A2:A5"), Read::Value).unwrap();
    assert_eq!(
        values,
        vec![
            vec![num(11.0)],
            vec![num(10.0)],
            vec![num(12.0)],
            vec![num(6.0)]
        ]
    );
    assert_eq!(n.link_sources(), ["C:\\dir\\src.xlsx"]);
    assert_eq!(names_of(&n), ["nm=[1]C!$A$1"]);
    // While it is open, by its file name.
    n.set_open_books(vec!["C:\\dir\\src.xlsx".into()]);
    assert_eq!(formula_at(&mut n, 0, "A4"), text("=SUM([src.xlsx]C!A1:A2)"));
    // The file: the formulas and the link as Excel writes them.
    let bytes = n.to_bytes().unwrap();
    let parts = crate::external::link_parts(&bytes);
    assert_eq!(parts.len(), 1);
    assert_eq!(parts[0].sheets, ["A", "B", "C"]);
    assert_eq!(parts[0].values.len(), 2);
    let m = Book::open_bytes(&bytes).unwrap();
    let ws = m.file.sheet(0).unwrap();
    let f = |a1: &str| ws.cell(a1).unwrap().formula().to_string();
    assert_eq!(
        (f("A3"), f("A4")),
        ("[1]C!A1*2".to_string(), "SUM([1]C!A1:A2)".to_string())
    );

    // One sheet into a workbook never saved: the link is to its name.
    let book2 = LinkTo {
        target: "Book2".into(),
        saved: false,
    };
    let mut t = Book::new_book();
    t.import_sheets(&data, &[0], 0, false, Some(&book2))
        .unwrap();
    assert_eq!(formula_at(&mut t, 0, "A2"), text("=[Book2]B!A1+1"));
    assert_eq!(t.link_sources(), ["Book2"]);
    // Saved as a file, the link follows it.
    t.relink_book("Book2", "C:\\dir\\b2.xlsx");
    assert_eq!(t.link_sources(), ["C:\\dir\\b2.xlsx"]);
    let parts = crate::external::link_parts(&t.to_bytes().unwrap());
    assert!(!parts[0].unsaved);
}

#[test]
fn what_is_left_refers_to_the_sheets_moved_by_a_link() {
    let mut s = linked_book();
    assert!(s.export_problems(&[0, 1], true, false).unwrap().is_some());
    assert_eq!(s.export_problems(&[0, 1], true, true).unwrap(), None);
    let to = LinkTo {
        target: "Book3".into(),
        saved: false,
    };
    let sheets = ["A".to_string(), "B".to_string()];
    s.remove_moved_sheets(&[0, 1], Some(&to), &sheets, &sheets)
        .unwrap();
    assert_eq!(s.sheet_count(), 1);
    assert_eq!(
        formula_at(&mut s, 0, "A3"),
        text("=[Book3]A!A1+[Book3]B!A1")
    );
    assert_eq!(
        s.get(0, rng("A3"), Read::Value).unwrap(),
        vec![vec![num(11.0)]]
    );
    assert_eq!(names_of(&s), ["nm='C'!$A$1"]);
    let parts = crate::external::link_parts(&s.to_bytes().unwrap());
    assert_eq!(parts[0].sheets, sheets);
    assert!(parts[0].unsaved);
}

#[test]
fn several_sheets_copied_within_the_workbook_refer_to_each_other() {
    let mut s = linked_book();
    // C and A after B: in the order of the workbook, A (2) then C (2).
    assert_eq!(s.copy_sheets(&[2, 0], 2).unwrap(), [2, 3]);
    let order: Vec<&str> = (0..5).map(|i| s.sheet_name(i).unwrap()).collect();
    assert_eq!(order, ["A", "B", "A (2)", "C (2)", "C"]);
    assert_eq!(formula_at(&mut s, 2, "A3"), text("='C (2)'!A1*2"));
    assert_eq!(formula_at(&mut s, 2, "A2"), text("=B!A1+1"));
    assert_eq!(formula_at(&mut s, 3, "A3"), text("='A (2)'!A1+B!A1"));
}

/// The bytes of a workbook with the `sheetFormatPr` of its sheets taken out (as files that
/// other programs write may have them: `ras init --workbook`).
fn without_sheet_format(bytes: &[u8]) -> Vec<u8> {
    use std::io::{Read as _, Write as _};
    let mut z = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut out = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for i in 0..z.len() {
        let mut f = z.by_index(i).unwrap();
        let name = f.name().to_string();
        let mut data = Vec::new();
        f.read_to_end(&mut data).unwrap();
        if name.starts_with("xl/worksheets/sheet") {
            let text = String::from_utf8(data).unwrap();
            let start = text.find("<sheetFormatPr").unwrap();
            let end = start + text[start..].find("/>").unwrap() + 2;
            data = format!("{}{}", &text[..start], &text[end..]).into_bytes();
        }
        out.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        out.write_all(&data).unwrap();
    }
    out.finish().unwrap().into_inner()
}

/// A sheet without a default row height of its own is saved with the Normal font's (18.75):
/// umya-spreadsheet would write 14.25, and the sheet read again would be drawn with rows of
/// 19 pixels (Excel ignores that and shows 18.75).
#[test]
fn a_sheet_without_a_default_row_height_keeps_its_rows_when_saved() {
    let bytes = without_sheet_format(&Book::new_book().to_bytes().unwrap());
    let mut b = Book::open_bytes(&bytes).unwrap();
    let before = b.sizes(0).unwrap();
    put(&mut b, "A1", num(1.0));
    let bytes = b.to_bytes().unwrap();
    let text = {
        use std::io::Read as _;
        let mut z = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
        let mut s = String::new();
        z.by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_string(&mut s)
            .unwrap();
        s
    };
    assert!(text.contains(r#"defaultRowHeight="18.75""#), "{text}");
    let b = Book::open_bytes(&bytes).unwrap();
    assert!(b.sizes(0).unwrap() == before);
}

/// A new workbook (`Workbooks.Add`) has Excel's rows: 18.75 points.
#[test]
fn a_new_workbook_has_excels_rows() {
    let mut b = Book::new_book();
    assert_eq!(
        b.format_of(0, rng("A1"), "rowheight").unwrap(),
        Some(num(18.75))
    );
}

#[test]
fn a_time_alone_is_not_a_date_value() {
    // (As Excel 2021 gives `Range.Value` of a number in these formats.)
    for (code, date) in [
        ("h:mm", false),
        ("yyyy/m/d h:mm", true),
        ("h:mm:ss", false),
        ("[h]:mm", false),
        ("m/d", true),
        ("h:mm AM/PM", false),
        ("mm:ss", false),
        ("ggge\"年\"m\"月\"d\"日\"", true),
        ("aaa", false),
        ("h\"時\"mm\"分\"", false),
        ("d", true),
        ("s", false),
        ("mm:ss.0", false),
        ("mmm", true),
        ("[$-411]ge.m.d", true),
    ] {
        assert_eq!(super::has_date_part(code), date, "{code}");
    }
}

#[test]
fn a_filter_by_color_is_not_applied_again_when_saved() {
    let mut b = Book::new_book();
    let text = |t: &str| Val::Text(t.into());
    let rows: Vec<Vec<Val>> = ["k", "a", "b", "c", "d"]
        .iter()
        .map(|t| vec![text(t)])
        .collect();
    b.set_values(0, RangeRef::parse("A1:A5").unwrap(), &rows)
        .unwrap();
    let yellow = Val::Num(65535.0);
    for cell in ["A2", "A4"] {
        b.set_format(0, RangeRef::parse(cell).unwrap(), "interior.color", &yellow)
            .unwrap();
    }
    b.set_auto_filter(0, Some(RangeRef::parse("A1:A5").unwrap()))
        .unwrap();
    b.set_filter(
        0,
        0,
        Some(FilterCriterion::FillColor(gm::Color::Rgb(0xFFFF00))),
    )
    .unwrap();
    let hidden = |b: &Book| -> Vec<u32> {
        (1..5)
            .filter(|r| b.hidden(0, false, *r, *r) == Some(true))
            .collect()
    };
    assert_eq!(hidden(&b), [2, 4]);
    // A cell colored and one cleared after the filter: the rows stay, as in Excel.
    b.set_format(0, RangeRef::parse("A3").unwrap(), "interior.color", &yellow)
        .unwrap();
    b.set_format(
        0,
        RangeRef::parse("A2").unwrap(),
        "interior.pattern",
        &Val::Num(-4142.0),
    )
    .unwrap();
    assert_eq!(hidden(&b), [2, 4]);
    // Saved so: the filter says the color, the rows are those the workbook had.
    let bytes = b.to_bytes().unwrap();
    let mut again = Book::open_bytes(&bytes).unwrap();
    assert_eq!(hidden(&again), [2, 4]);
    assert!(again.filter_mode(0));
    let view = again.sheet_view(0, 20, 5, None).unwrap();
    assert_eq!(
        view["filterColumns"]["0"]["fill"], "#FFFF00",
        "{}",
        view["filterColumns"]
    );
    // Saved again without a change, the same; applied again (a filter set), it follows the cells.
    let mut third = Book::open_bytes(&again.to_bytes().unwrap()).unwrap();
    assert_eq!(hidden(&third), [2, 4]);
    third
        .set_filter(
            0,
            0,
            Some(FilterCriterion::FillColor(gm::Color::Rgb(0xFFFF00))),
        )
        .unwrap();
    assert_eq!(hidden(&third), [1, 4]);
}

/// The stand-in's workbook saved keeps the controls of the file: their VML (umya-spreadsheet
/// wrote the frames of the notes alone), with the notes numbered apart from them.
#[test]
fn saving_keeps_the_controls_of_the_file() {
    let data = include_bytes!("../../tests/data/edit.xlsm");
    let mut b = Book::open_bytes(data).unwrap();
    let bytes = b.to_bytes().unwrap();
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
    let mut vml = String::new();
    std::io::Read::read_to_string(
        &mut zip.by_name("xl/drawings/vmlDrawing1.vml").unwrap(),
        &mut vml,
    )
    .unwrap();
    assert!(vml.contains(r#"ObjectType="Button""#), "{vml}");
    assert!(vml.contains(r#"ObjectType="Note""#), "{vml}");
    let ids: Vec<&str> = vml
        .match_indices("_x0000_s")
        .map(|(i, _)| &vml[i..i + 12])
        .collect();
    let mut once = ids.clone();
    once.sort_unstable();
    once.dedup();
    assert!(ids.len() >= 2, "{vml}");
    // (An id and an o:spid of one shape say the same.)
    assert_eq!(vml.matches("<v:shape ").count(), once.len(), "{vml}");
}

#[test]
fn what_spills_is_saved_and_stays_spilled_while_the_workbook_is_open() {
    let mut b = Book::new_book();
    b.set_formulas(0, rng("F1"), &[vec![text("=SEQUENCE(3)")]], true)
        .unwrap();
    assert_eq!(read(&mut b, "F3", Read::Value2), num(3.0));
    let bytes = b.to_bytes().unwrap();
    assert_eq!(read(&mut b, "F3", Read::Value2), num(3.0));
    let bytes2 = b.to_bytes().unwrap();
    assert_eq!(bytes.len(), bytes2.len());
    for volatile in [true, false] {
        let mut c = Book::open_bytes_as(&bytes, volatile).unwrap();
        assert_eq!(
            read(&mut c, "F3", Read::Value2),
            num(3.0),
            "open {volatile}"
        );
        c.insert_cells(0, rng("5:5"), false, false).unwrap();
        assert_eq!(
            read(&mut c, "F3", Read::Value2),
            num(3.0),
            "insert below {volatile}"
        );
        c.insert_cells(0, rng("1:1"), false, false).unwrap();
        assert_eq!(
            read(&mut c, "F4", Read::Value2),
            num(3.0),
            "insert above {volatile}"
        );
        let again = c.to_bytes().unwrap();
        let mut d = Book::open_bytes_as(&again, false).unwrap();
        assert_eq!(
            read(&mut d, "F4", Read::Value2),
            num(3.0),
            "saved {volatile}"
        );
        assert_eq!(read(&mut d, "F2", Read::Formula2), text("=SEQUENCE(3)"));
    }
}

/// A table of 60,000 records in A2:H60001 (a key, a category, a region, two numbers and three
/// formulas on the row), for the measurements of item 79 of the roadmap.
fn records_60k(row_formulas: bool) -> Book {
    const ROWS: u32 = 60_000;
    let mut b = Book::new_book();
    let column =
        |f: &dyn Fn(u32) -> Val| -> Vec<Vec<Val>> { (1..=ROWS).map(|r| vec![f(r)]).collect() };
    let last = ROWS + 1;
    b.set_values(
        0,
        rng(&format!("A2:A{last}")),
        &column(&|r| text(&format!("'K{r:06}"))),
    )
    .unwrap();
    b.set_values(
        0,
        rng(&format!("B2:B{last}")),
        &column(&|r| text(&format!("Cat{:02}", r % 20))),
    )
    .unwrap();
    b.set_values(
        0,
        rng(&format!("C2:C{last}")),
        &column(&|r| text(&format!("Region{}", r % 5))),
    )
    .unwrap();
    b.set_values(
        0,
        rng(&format!("D2:D{last}")),
        &column(&|r| num(f64::from(r % 997) * 1.5)),
    )
    .unwrap();
    b.set_values(
        0,
        rng(&format!("E2:E{last}")),
        &column(&|r| num(f64::from(r % 13))),
    )
    .unwrap();
    if row_formulas {
        let f = |make: &dyn Fn(u32) -> String| -> Vec<Vec<Val>> {
            (2..=last).map(|r| vec![text(&make(r))]).collect()
        };
        b.set_formulas(
            0,
            rng(&format!("F2:F{last}")),
            &f(&|r| format!("=D{r}*E{r}")),
            false,
        )
        .unwrap();
        b.set_formulas(
            0,
            rng(&format!("G2:G{last}")),
            &f(&|r| format!("=IF(E{r}>6,F{r}+1,F{r}-1)")),
            false,
        )
        .unwrap();
        b.set_formulas(
            0,
            rng(&format!("H2:H{last}")),
            &f(&|r| format!("=B{r}&\"-\"&C{r}")),
            false,
        )
        .unwrap();
    }
    b
}

/// The formulas of the first sheet, the trees they hold between them, and the nodes of those
/// trees.
fn trees(b: &Book) -> (usize, usize, usize) {
    let formulas = b.formulas(0);
    let mut held: HashMap<*const gridcraft_formula::Expr, usize> = HashMap::new();
    for (_, f) in &formulas {
        if let Some(e) = &f.expr {
            held.entry(Arc::as_ptr(e)).or_insert_with(|| {
                let mut nodes = 0;
                e.walk(&mut |_| nodes += 1);
                nodes
            });
        }
    }
    (formulas.len(), held.len(), held.values().sum())
}

/// Prints the trees the formulas hold, and what a tree for each formula would take.
fn report_trees(b: &Book) {
    let (formulas, held, nodes) = trees(b);
    let mut own = 0usize;
    for (_, f) in b.formulas(0) {
        if let Some(e) = &f.expr {
            e.walk(&mut |_| own += 1);
        }
    }
    let mb = |n: usize| (n * size_of::<gridcraft_formula::Expr>()) as f64 / 1e6;
    println!(
        "{formulas} formulas hold {held} trees of {nodes} nodes ({:.2} MB); a tree each: {own} nodes ({:.1} MB)",
        mb(nodes),
        mb(own)
    );
}

#[test]
fn a_filled_column_holds_one_tree() {
    let mut b = Book::new_book();
    let rows = 200u32;
    let last = rows + 1;
    let column = |make: &dyn Fn(u32) -> Val| -> Vec<Vec<Val>> {
        (2..=last).map(|r| vec![make(r)]).collect()
    };
    put(&mut b, "A1", num(10.0));
    b.set_values(
        0,
        rng(&format!("A2:A{last}")),
        &column(&|r| num(f64::from(r))),
    )
    .unwrap();
    for (col, make) in [
        ("B", &(|r| format!("=A{r}*2")) as &dyn Fn(u32) -> String),
        ("C", &|r| format!("=B{r}+$A$1+SUM(A$2:A{r})")),
        ("D", &|r| format!("=IF(A{r}>100,C{r},-C{r})")),
    ] {
        b.set_formulas(
            0,
            rng(&format!("{col}2:{col}{last}")),
            &column(&|r| text(&make(r))),
            false,
        )
        .unwrap();
    }
    b.recalculate();
    let sum = |r: u32| f64::from((2..=r).sum::<u32>());
    let c = |r: u32, top: f64| f64::from(r) * 2.0 + top + sum(r);
    assert_eq!(trees(&b).0, 3 * rows as usize);
    assert_eq!(trees(&b).1, 3, "a tree for each column");
    assert_eq!(read(&mut b, "C50", Read::Value2), num(c(50, 10.0)));
    assert_eq!(read(&mut b, "D150", Read::Value2), num(c(150, 10.0)));
    assert_eq!(read(&mut b, "D50", Read::Value2), num(-c(50, 10.0)));
    assert_eq!(
        read(&mut b, "C50", Read::Formula),
        text("=B50+$A$1+SUM(A$2:A50)")
    );
    assert_eq!(
        read(&mut b, "C50", Read::FormulaR1C1),
        text("=RC[-1]+R1C1+SUM(R2C[-2]:RC[-2])")
    );
    // A formula of another shape in the column is its own tree; the same shape again is not.
    put(&mut b, "B7", text("=A7*3"));
    assert_eq!(trees(&b).1, 4);
    assert_eq!(
        read(&mut b, "D7", Read::Value2),
        num(-(21.0 + 10.0 + sum(7)))
    );
    put(&mut b, "B7", text("=A7*2"));
    assert_eq!(trees(&b).1, 3);
    // One cell written: what reads it follows.
    put(&mut b, "A1", num(1.0));
    put(&mut b, "A120", num(0.0));
    let c = |r: u32| f64::from(r) * 2.0 + 1.0 + sum(r) - if r >= 120 { 120.0 } else { 0.0 };
    assert_eq!(read(&mut b, "C50", Read::Value2), num(c(50)));
    assert_eq!(read(&mut b, "D150", Read::Value2), num(c(150)));
    assert_eq!(
        read(&mut b, "D120", Read::Value2),
        num(-(1.0 + sum(120) - 120.0))
    );
    // Rows inserted above and in the middle: the formulas are rewritten, and share again.
    b.insert_cells(0, rng("1:1"), false, false).unwrap();
    b.insert_cells(0, rng("60:61"), false, false).unwrap();
    b.recalculate();
    assert_eq!(
        read(&mut b, "C51", Read::Formula),
        text("=B51+$A$2+SUM(A$3:A51)")
    );
    assert_eq!(
        read(&mut b, "C100", Read::Formula),
        text("=B100+$A$2+SUM(A$3:A100)")
    );
    assert_eq!(read(&mut b, "C51", Read::Value2), num(c(50)));
    assert_eq!(read(&mut b, "D153", Read::Value2), num(c(150)));
    let (formulas, held, _) = trees(&b);
    assert_eq!(formulas, 3 * rows as usize);
    assert!(held <= 6, "{held} trees");
    b.delete_cells(0, rng("10:12"), false).unwrap();
    b.recalculate();
    assert_eq!(
        read(&mut b, "C97", Read::Formula),
        text("=B97+$A$2+SUM(A$3:A97)")
    );
    let gone: f64 = 9.0 + 10.0 + 11.0;
    assert_eq!(read(&mut b, "D150", Read::Value2), num(c(150) - gone));
    // The file has each formula as its cell writes it, and the trees are shared when it is
    // opened.
    let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
    again.recalculate();
    let (formulas, held, _) = trees(&again);
    assert_eq!((formulas, held), (3 * (rows as usize - 3), 3));
    for a1 in ["B3", "C51", "C97", "D150", "D198"] {
        assert_eq!(
            read(&mut again, a1, Read::Formula),
            read(&mut b, a1, Read::Formula)
        );
        assert_eq!(
            read(&mut again, a1, Read::Value2),
            read(&mut b, a1, Read::Value2)
        );
    }
}

/// `cargo test -p ras-workbook --release lookup_timings -- --ignored --nocapture`
#[test]
#[ignore = "a measurement"]
fn lookup_timings() {
    const ROWS: u32 = 60_000;
    let last = ROWS + 1;
    let key = |i: u32| format!("K{:06}", 1 + (i * 199) % ROWS);
    let timed = |name: &str, row_formulas: bool, n: u32, make: &dyn Fn(u32) -> String| {
        let mut b = records_60k(row_formulas);
        if n > 0 {
            let rows: Vec<Vec<Val>> = (0..n).map(|i| vec![text(&make(i))]).collect();
            b.set_formulas(0, rng(&format!("J2:J{}", n + 1)), &rows, false)
                .unwrap();
        }
        b.recalculate();
        let t = std::time::Instant::now();
        b.calculate();
        println!("{name}: {:.0} ms", t.elapsed().as_secs_f64() * 1000.0);
        b
    };
    let mut b = timed("VLOOKUP x300", false, 300, &|i| {
        format!("=VLOOKUP(\"{}\",$A$2:$E${last},4,FALSE)", key(i))
    });
    assert_eq!(read(&mut b, "J2", Read::Value2), num(1.5));
    timed("INDEX/MATCH x300", false, 300, &|i| {
        format!(
            "=INDEX($D$2:$D${last},MATCH(\"{}\",$A$2:$A${last},0))",
            key(i)
        )
    });
    timed("SUMIFS x100", false, 100, &|i| {
        format!(
            "=SUMIFS($D$2:$D${last},$B$2:$B${last},\"Cat{:02}\",$C$2:$C${last},\"Region{}\")",
            i % 20,
            i % 5
        )
    });
    timed("row formulas x180000", true, 0, &|_| String::new());
    timed(
        "row formulas + VLOOKUP x300 of a formula column",
        true,
        300,
        &|i| format!("=VLOOKUP(\"{}\",$A$2:$H${last},7,FALSE)", key(i)),
    );
    // Everything together.
    let mut b = records_60k(true);
    let lookups: Vec<Vec<Val>> = (0..300)
        .map(|i| {
            vec![
                text(&format!("=VLOOKUP(\"{}\",$A$2:$E${last},4,FALSE)", key(i))),
                text(&format!(
                    "=INDEX($D$2:$D${last},MATCH(\"{}\",$A$2:$A${last},0))",
                    key(i)
                )),
                text(&format!("=VLOOKUP(\"{}\",$A$2:$H${last},7,FALSE)", key(i))),
            ]
        })
        .collect();
    b.set_formulas(0, rng("J2:L301"), &lookups, false).unwrap();
    let sums: Vec<Vec<Val>> = (0..100)
        .map(|i| {
            vec![text(&format!(
                "=SUMIFS($D$2:$D${last},$B$2:$B${last},\"Cat{:02}\",$C$2:$C${last},\"Region{}\")",
                i % 20,
                i % 5
            ))]
        })
        .collect();
    b.set_formulas(0, rng("M2:M101"), &sums, false).unwrap();
    b.recalculate();
    let t = std::time::Instant::now();
    b.calculate();
    println!("all of them: {:.0} ms", t.elapsed().as_secs_f64() * 1000.0);
    report_trees(&b);
    let t = std::time::Instant::now();
    b.insert_cells(0, rng("1:1"), false, false).unwrap();
    b.recalculate();
    println!(
        "a row inserted at the top, and what follows calculated: {:.0} ms",
        t.elapsed().as_secs_f64() * 1000.0
    );
    report_trees(&b);
    let t = std::time::Instant::now();
    let bytes = b.to_bytes().unwrap();
    println!("saved: {:.0} ms", t.elapsed().as_secs_f64() * 1000.0);
    let t = std::time::Instant::now();
    let b = Book::open_bytes(&bytes).unwrap();
    println!("opened: {:.0} ms", t.elapsed().as_secs_f64() * 1000.0);
    report_trees(&b);
}

/// `cargo test -p ras-workbook --release moving_range_timings -- --ignored --nocapture`
#[test]
#[ignore = "a measurement"]
fn moving_range_timings() {
    const ROWS: u32 = 60_000;
    let last = ROWS + 1;
    let key = |i: u32| format!("K{:06}", 1 + (i * 199) % ROWS);
    let timed_in = |row_formulas: bool, name: &str, n: u32, make: &dyn Fn(u32) -> String| {
        let mut b = records_60k(row_formulas);
        let rows: Vec<Vec<Val>> = (0..n).map(|i| vec![text(&make(i))]).collect();
        b.set_formulas(0, rng(&format!("J2:J{}", n + 1)), &rows, false)
            .unwrap();
        b.recalculate();
        let t = std::time::Instant::now();
        b.calculate();
        println!("{name}: {:.0} ms", t.elapsed().as_secs_f64() * 1000.0);
    };
    let timed = |name: &str, n: u32, make: &dyn Fn(u32) -> String| timed_in(false, name, n, make);
    timed("VLOOKUP x2000, one table", 2000, &|i| {
        format!("=VLOOKUP(\"{}\",$A$2:$E${last},4,FALSE)", key(i))
    });
    timed("VLOOKUP x1, one table", 1, &|i| {
        format!("=VLOOKUP(\"{}\",$A$2:$E${last},4,FALSE)", key(i))
    });
    timed("VLOOKUP x2000, whole columns", 2000, &|i| {
        format!("=VLOOKUP(\"{}\",$A:$E,4,FALSE)", key(i))
    });
    timed(
        "VLOOKUP x2000, range without $ (moves by row)",
        2000,
        &|i| {
            format!(
                "=VLOOKUP(\"{}\",A{}:E{},4,FALSE)",
                key(i % 20),
                2 + i,
                50_000 + i
            )
        },
    );
    timed("COUNTIF growing x10000", 10_000, &|i| {
        format!("=COUNTIF($B$2:B{},B{})", i + 2, i + 2)
    });
    timed("COUNTIF growing x60000", 60_000, &|i| {
        format!("=COUNTIF($B$2:B{},B{})", i + 2, i + 2)
    });
    timed("SUMIF growing x10000", 10_000, &|i| {
        format!("=SUMIF($B$2:B{},B{},$D$2:D{})", i + 2, i + 2, i + 2)
    });
    // Functions that read ranges as windows, over constants.
    timed("XLOOKUP x2000, moves by row", 2000, &|i| {
        format!(
            "=XLOOKUP(\"{}\",A{}:A{},D{}:D{})",
            key(i % 20),
            2 + i,
            50_000 + i,
            2 + i,
            50_000 + i
        )
    });
    timed("LOOKUP x2000, moves by row", 2000, &|i| {
        format!(
            "=LOOKUP({},D{}:D{},E{}:E{})",
            i % 900,
            2 + i,
            900 + i,
            2 + i,
            900 + i
        )
    });
    timed("SUMPRODUCT growing x10000", 10_000, &|i| {
        format!("=SUMPRODUCT($D$2:D{},$E$2:E{})", i + 2, i + 2)
    });
    // Ranges over the columns of row formulas (F:H, 180,000 formulas, counted in each).
    let timed = |name: &str, n: u32, make: &dyn Fn(u32) -> String| timed_in(true, name, n, make);
    timed("row formulas alone", 1, &|_| "=1".to_string());
    timed(
        "VLOOKUP x2000 of formula columns, moves by row",
        2000,
        &|i| {
            format!(
                "=VLOOKUP(\"{}\",A{}:H{},8,FALSE)",
                key(i % 20),
                2 + i,
                50_000 + i
            )
        },
    );
    timed(
        "MATCH x2000 in a formula column, moves by row",
        2000,
        &|i| {
            format!(
                "=MATCH(\"Cat{:02}-Region{}\",H{}:H{},0)",
                i % 20,
                i % 5,
                2 + i,
                50_000 + i
            )
        },
    );
    timed(
        "COUNTIF growing over a formula column x10000",
        10_000,
        &|i| format!("=COUNTIF($H$2:H{},H{})", i + 2, i + 2),
    );
    timed(
        "SUMPRODUCT growing over formula columns x10000",
        10_000,
        &|i| format!("=SUMPRODUCT($F$2:F{},$G$2:G{})", i + 2, i + 2),
    );
}

#[test]
fn a_hyperlink_replaces_only_a_link_of_the_same_range() {
    // (As Excel's Hyperlinks.Add: the links that only meet the range stay.)
    let mut b = Book::new_book();
    b.set_hyperlink(0, rng("A1:C3"), "https://example.com/a", "", "")
        .unwrap();
    b.set_hyperlink(0, rng("B2"), "https://example.com/b", "", "")
        .unwrap();
    assert_eq!(b.hyperlinks(0, rng("B2")).unwrap().len(), 2);
    assert_eq!(b.hyperlinks(0, rng("A1")).unwrap().len(), 1);
    b.set_hyperlink(0, rng("B2:D4"), "https://example.com/c", "", "")
        .unwrap();
    assert_eq!(b.hyperlinks(0, rng("A1:Z9")).unwrap().len(), 3);
    // The same range: in place of it.
    b.set_hyperlink(0, rng("A1:C3"), "https://example.com/d", "", "")
        .unwrap();
    let all = b.hyperlinks(0, rng("A1:Z9")).unwrap();
    assert_eq!(all.len(), 3);
    assert!(
        all.iter()
            .any(|l| l.range == rng("A1:C3") && l.address == "https://example.com/d")
    );
    // The links of a range: those that hold it or lie in it, not those that only overlap it
    // (as Excel's Range.Hyperlinks and ハイパーリンクの削除).
    assert_eq!(b.hyperlinks(0, rng("C3:E5")).unwrap().len(), 0);
    assert_eq!(b.remove_hyperlinks(0, rng("C3:E5")).unwrap(), 0);
    assert_eq!(b.hyperlinks(0, rng("A1:C3")).unwrap().len(), 2);
    assert_eq!(b.hyperlinks(0, rng("A1:B1")).unwrap().len(), 1);
    // Taken away from a cell: every link that holds it, whole.
    assert_eq!(b.remove_hyperlinks(0, rng("B2")).unwrap(), 3);
    // `ras book edit`'s link: as ハイパーリンクの挿入 (Ctrl+K) and ハイパーリンクの削除.
    b.link_range(
        0,
        rng("A1:B2"),
        Some(umya_spreadsheet::Hyperlink::default()),
        false,
    )
    .unwrap();
    b.link_range(
        0,
        rng("B2:C3"),
        Some(umya_spreadsheet::Hyperlink::default()),
        false,
    )
    .unwrap();
    assert_eq!(b.hyperlinks(0, rng("A1:Z9")).unwrap().len(), 2);
    b.link_range(0, rng("B2:C3"), None, false).unwrap();
    assert_eq!(
        b.hyperlinks(0, rng("A1:Z9")).unwrap()[0].range,
        rng("A1:B2")
    );
    // Exactly the range: not the links in it or around it.
    b.link_range(
        0,
        rng("A1"),
        Some(umya_spreadsheet::Hyperlink::default()),
        false,
    )
    .unwrap();
    b.link_range(
        0,
        rng("A1:C3"),
        Some(umya_spreadsheet::Hyperlink::default()),
        false,
    )
    .unwrap();
    b.link_range(0, rng("A1:B2"), None, true).unwrap();
    let left: Vec<RangeRef> = b
        .hyperlinks(0, rng("A1:Z9"))
        .unwrap()
        .iter()
        .map(|l| l.range)
        .collect();
    assert_eq!(left, [rng("A1"), rng("A1:C3")]);
}

#[test]
fn a_hyperlink_of_a_range_is_one_link() {
    let mut b = Book::new_book();
    b.set_values(
        0,
        rng("A1:B2"),
        &[vec![text("a"), text("b")], vec![text("c"), text("d")]],
    )
    .unwrap();
    b.set_hyperlink(0, rng("A1:B2"), "https://example.com/", "", "")
        .unwrap();
    // Any of its cells has it, and it is one link.
    let of_b2 = b.hyperlinks(0, rng("B2")).unwrap();
    assert_eq!(of_b2.len(), 1);
    assert_eq!(
        (of_b2[0].at, of_b2[0].range),
        (CellRef::new(0, 0), rng("A1:B2"))
    );
    // Saved and read back with its range; it moves with the rows inserted above it.
    let mut b = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
    assert_eq!(b.hyperlinks(0, rng("A1:Z9")).unwrap(), of_b2);
    b.insert_cells(0, RangeRef::rows(0, 0), false, false)
        .unwrap();
    assert_eq!(
        b.hyperlinks(0, rng("A1:Z9")).unwrap()[0].range,
        rng("A2:B3")
    );
    // The grid has it on each of its cells.
    let view = b.sheet_view(0, 20, 5, None).unwrap();
    let cells: Vec<(u64, u64)> = view["links"]
        .as_array()
        .unwrap()
        .iter()
        .map(|l| (l["r"].as_u64().unwrap(), l["c"].as_u64().unwrap()))
        .collect();
    assert_eq!(cells, [(1, 0), (1, 1), (2, 0), (2, 1)]);
    // A link to a place in a file: with the place.
    b.set_hyperlink(0, rng("D1"), "a.xlsx", "Sheet1!B2", "")
        .unwrap();
    let view = b.sheet_view(0, 20, 5, None).unwrap();
    assert_eq!(view["links"][0]["url"], "a.xlsx");
    assert_eq!(view["links"][0]["sub"], "Sheet1!B2");
    assert_eq!(b.remove_hyperlinks(0, rng("D1")).unwrap(), 1);
    // Taken away from one of its cells: all of it goes, as Excel keeps a link whole.
    assert_eq!(b.remove_hyperlinks(0, rng("B3")).unwrap(), 1);
    assert!(b.hyperlinks(0, rng("A1:Z9")).unwrap().is_empty());
}

#[test]
fn circular_references_are_listed_until_the_loop_is_broken() {
    let mut b = Book::new_book();
    assert_eq!(b.circular_references(), vec![]);
    formula(&mut b, "C3", "=D3+1");
    formula(&mut b, "D3", "=C3+1");
    formula(&mut b, "A5", "=A5*2");
    // A cell on each loop, by rows; Excel shows 0 for them.
    assert_eq!(b.circular_references(), vec![(0, at("C3")), (0, at("A5"))]);
    assert_eq!(b.circular_reference(0).unwrap(), Some(at("C3")));
    assert_eq!(read(&mut b, "A5", Read::Value), num(0.0));
    let other = b.add_sheet(1, None).unwrap();
    assert_eq!(b.circular_reference(other).unwrap(), None);
    assert!(b.circular_reference(9).is_err());
    // A loop broken is no longer listed.
    put(&mut b, "D3", num(4.0));
    assert_eq!(b.circular_references(), vec![(0, at("A5"))]);
    assert_eq!(read(&mut b, "C3", Read::Value), num(5.0));
    put(&mut b, "A5", num(1.0));
    assert_eq!(b.circular_references(), vec![]);
}

#[test]
fn iterative_calculation_calculates_loops_instead_of_listing_them() {
    let mut b = Book::new_book();
    assert_eq!(b.iteration(), (false, 100, 0.001));
    put(&mut b, "A1", num(10.0));
    // B1 is half of A1 plus half of itself: 10 when the loop settles.
    formula(&mut b, "B1", "=A1/2+B1/2");
    assert_eq!(b.circular_references(), vec![(0, at("B1"))]);
    // At most once, from the 0 the loop showed: half of 10.
    b.set_iteration(true, 1, 0.001);
    assert_eq!(b.iteration(), (true, 1, 0.001));
    assert_eq!(b.circular_references(), vec![]);
    assert_eq!(read(&mut b, "B1", Read::Value), num(5.0));
    b.set_iteration(true, 100, 0.001);
    let Val::Num(n) = read(&mut b, "B1", Read::Value) else {
        panic!("a number")
    };
    assert!((n - 10.0).abs() < 0.01, "{n}");
    // Saved with the workbook, as Excel saves them.
    let again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
    assert_eq!(again.iteration(), (true, 100, 0.001));
    b.set_iteration(false, 100, 0.001);
    assert_eq!(b.circular_references(), vec![(0, at("B1"))]);
}

#[test]
fn circular_references_wait_for_calculate_when_calculation_is_manual() {
    let mut b = Book::new_book();
    put(&mut b, "A1", num(1.0));
    formula(&mut b, "B1", "=A1+1");
    b.set_manual(true);
    formula(&mut b, "A1", "=B1+1");
    // (The formula entered is worked out: B1 still reads the old A1.)
    b.recalculate();
    assert_eq!(b.circular_references(), vec![(0, at("A1"))]);
}

#[test]
fn circular_references_of_a_workbook_read_are_told_without_calculating() {
    let mut b = Book::new_book();
    put(&mut b, "A1", num(1.0));
    formula(&mut b, "B2", "=C2+A1");
    formula(&mut b, "C2", "=B2");
    formula(&mut b, "D2", "=B2*2");
    // The file holds the loop as values (0), not as a circular reference.
    let mut again = Book::open_bytes(&b.to_bytes().unwrap()).unwrap();
    assert_eq!(again.circular_references(), vec![(0, at("B2"))]);
    assert_eq!(again.circular_reference(0).unwrap(), Some(at("B2")));
    put(&mut again, "C2", num(3.0));
    assert_eq!(again.circular_references(), vec![]);
    assert_eq!(read(&mut again, "D2", Read::Value), num(8.0));
}
