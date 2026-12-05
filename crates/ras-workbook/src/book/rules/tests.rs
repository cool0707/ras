use super::*;

fn cell(a1: &str) -> RangeRef {
    RangeRef::parse(a1).unwrap()
}

#[test]
fn input_rules_are_read_added_and_taken_off_cells() {
    // (XlsxWriter writes `between` as Excel does: without the attribute.)
    let mut b = Book::open_bytes(include_bytes!("../../../tests/data/edit.xlsm")).unwrap();
    let rules = b.validations_of(0).unwrap();
    assert_eq!(rules[0]["type"], "whole");
    assert_eq!(rules[0]["ranges"], json!([[2, 3, 5, 3]]));
    assert_eq!(rules[0]["operator"], "between");

    b.add_validation(
        0,
        cell("F2:F5"),
        &json!({ "type": "list", "formula1": "\"a,b\"", "prompt": "選ぶ", "ime": "hiragana" }),
    )
    .unwrap();
    b.delete_validation(0, cell("F3")).unwrap();
    let rules = b.validations_of(0).unwrap();
    let list = rules
        .as_array()
        .unwrap()
        .iter()
        .find(|r| r["type"] == "list")
        .unwrap();
    assert_eq!(list["ranges"], json!([[2, 6, 2, 6], [4, 6, 5, 6]]));
    assert_eq!(list["prompt"], "選ぶ");
    assert_eq!(list["ime"], "hiragana");
    assert_eq!(list["inCellDropdown"], true);
    // A rule again on cells that have one replaces it there.
    b.add_validation(
        0,
        cell("F2:F4"),
        &json!({ "type": "whole", "operator": "greaterThan", "formula1": "1" }),
    )
    .unwrap();
    let rules = b.validations_of(0).unwrap();
    let kinds: Vec<(&str, &Json)> = rules
        .as_array()
        .unwrap()
        .iter()
        .filter(|r| r["ranges"][0][1] == 6)
        .map(|r| (r["type"].as_str().unwrap(), &r["ranges"]))
        .collect();
    assert_eq!(
        kinds,
        [
            ("list", &json!([[5, 6, 5, 6]])),
            ("whole", &json!([[2, 6, 4, 6]]))
        ]
    );
    // A rule is checked as an edit of the file is.
    assert!(
        b.add_validation(0, cell("G1"), &json!({ "type": "whole" }))
            .is_err()
    );
    // "すべての値" (a rule of messages alone) is saved without a `type`.
    b.add_validation(0, cell("G1"), &json!({ "type": "any", "prompt": "x" }))
        .unwrap();
    let rules = b.validations_of(0).unwrap();
    assert!(rules.as_array().unwrap().iter().any(|r| r["type"] == "any"));
    let bytes = b.to_bytes().unwrap();
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
    let mut sheet = String::new();
    std::io::Read::read_to_string(
        &mut zip.by_name("xl/worksheets/sheet1.xml").unwrap(),
        &mut sheet,
    )
    .unwrap();
    assert!(!sheet.contains("iso_8859_8_i"), "{sheet}");
}

#[test]
fn conditional_formats_are_added_formatted_and_deleted() {
    let mut b = Book::new_book();
    let p = b
        .add_condition(
            0,
            cell("A1:A10"),
            &json!({ "type": "cellIs", "operator": "greaterThan", "formula1": "5" }),
        )
        .unwrap();
    b.set_condition_format(0, p, &json!({ "fill": "#FF0000", "bold": true }))
        .unwrap();
    let q = b
        .add_condition(
            0,
            cell("B1:B10"),
            &json!({ "type": "expression", "formula1": "$B1>A1" }),
        )
        .unwrap();
    assert_eq!((p, q), (1, 2));
    let all = b.conditions_of(0).unwrap();
    assert_eq!(all[0]["operator"], "greaterThan");
    assert_eq!(all[0]["formulas"], json!(["5"]));
    assert_eq!(all[0]["format"], json!({ "fill": "#FF0000", "bold": true }));
    assert_eq!(all[1]["type"], "expression");
    // The format as Excel writes it: the fill in `bgColor`, the font with what changes.
    let bytes = b.to_bytes().unwrap();
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
    let mut styles = String::new();
    std::io::Read::read_to_string(&mut zip.by_name("xl/styles.xml").unwrap(), &mut styles).unwrap();
    assert!(
            styles.contains(r#"<dxf><font><b/></font><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>"#),
            "{styles}"
        );

    b.delete_conditions(0, cell("A1:A4")).unwrap();
    b.delete_condition(0, q).unwrap();
    let all = b.conditions_of(0).unwrap();
    assert_eq!(all.as_array().unwrap().len(), 1);
    assert_eq!(all[0]["ranges"], json!([[5, 1, 10, 1]]));
}

/// The sheet `Data` of `bytes` (a book of the edits' tests) changed by `f`.
fn with_sheet(bytes: &[u8], f: impl Fn(&str) -> String) -> Vec<u8> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..zip.len() {
        let mut file = zip.by_index(i).unwrap();
        let name = file.name().to_string();
        let mut data = Vec::new();
        std::io::Read::read_to_end(&mut file, &mut data).unwrap();
        if name.starts_with("xl/worksheets/sheet") {
            data = f(&String::from_utf8(data).unwrap()).into_bytes();
        }
        out.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut out, &data).unwrap();
    }
    out.finish().unwrap().into_inner()
}

fn sheet_xml(b: &mut Book, si: usize) -> String {
    let bytes = b.to_bytes().unwrap();
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
    let mut sheet = String::new();
    std::io::Read::read_to_string(
        &mut zip
            .by_name(&format!("xl/worksheets/sheet{}.xml", si + 1))
            .unwrap(),
        &mut sheet,
    )
    .unwrap();
    sheet
}

#[test]
fn conditional_formats_are_checked_as_the_edits_check_them() {
    let mut b = Book::new_book();
    let add = |b: &mut Book, rule: Json| b.add_condition(0, cell("A1:A10"), &rule);
    // Two values for `between`, a formula for `expression`, only these two kinds.
    assert!(
        add(
            &mut b,
            json!({ "type": "cellIs", "operator": "between", "formula1": "1" })
        )
        .is_err()
    );
    assert!(
        add(
            &mut b,
            json!({ "type": "cellIs", "operator": "bigger", "formula1": "1" })
        )
        .is_err()
    );
    assert!(add(&mut b, json!({ "type": "expression" })).is_err());
    assert!(add(&mut b, json!({ "type": "top10" })).is_err());
    // A formula2 of a comparison of one value is not kept.
    let p = add(
        &mut b,
        json!({ "type": "cellIs", "operator": "equal", "formula1": "1", "formula2": "2" }),
    )
    .unwrap();
    assert_eq!(b.conditions_of(0).unwrap()[0]["formulas"], json!(["1"]));
    // The format of the edits: an underline, a line struck through, a pattern, a border.
    b.set_condition_format(
        0,
        p,
        &json!({ "underline": "double", "strike": true, "borders": { "bottom": "thin" } }),
    )
    .unwrap();
    assert!(
        b.set_condition_format(0, p, &json!({ "fill": "red" }))
            .is_err()
    );
    let all = b.conditions_of(0).unwrap();
    assert_eq!(all[0]["format"]["strike"], true);
    assert_eq!(all[0]["format"]["underline"], true);
}

#[test]
fn conditional_formats_of_excel_2010_are_deleted_and_the_operator_is_between() {
    let edits = r##"[
            {"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"]},
            {"op":"conditional","range":"C2:C5","type":"iconSet","icons":"3Stars"},
            {"op":"conditional","range":"D2:D5","type":"cellIs","operator":"between","values":["1","5"],"format":{"bold":true}}
        ]"##;
    let bytes = crate::patch::apply(
        include_bytes!("../../../tests/data/edit.xlsm"),
        &crate::patch::parse_ops(&serde_json::from_str(edits).unwrap(), Some("Data")).unwrap(),
    )
    .unwrap();
    // (As Excel writes a comparison of `between`: without its operator.)
    let bytes = with_sheet(&bytes, |s| s.replace(r#" operator="between""#, ""));
    let mut b = Book::open_bytes(&bytes).unwrap();
    let si = b.find_sheet("Data").unwrap();
    let all = b.conditions_of(si).unwrap();
    let of = |kind: &str| {
        all.as_array()
            .unwrap()
            .iter()
            .find(|c| c["type"] == kind)
            .unwrap()
            .clone()
    };
    assert_eq!(of("cellIs")["operator"], "between");
    let stars = of("iconSet")["priority"].as_i64().unwrap() as i32;
    b.delete_conditions(si, cell("B1:B10")).unwrap();
    b.delete_condition(si, stars).unwrap();
    let sheet = sheet_xml(&mut b, si);
    assert!(!sheet.contains("dataBar"), "{sheet}");
    assert!(!sheet.contains("3Stars"), "{sheet}");
    assert!(sheet.contains("cellIs"), "{sheet}");
}

#[test]
fn tables_are_read() {
    let bytes = crate::patch::apply(
        include_bytes!("../../../tests/data/edit.xlsm"),
        &crate::patch::parse_ops(
            &json!({ "op": "table", "range": "A1:D5", "name": "売上" }),
            Some("Data"),
        )
        .unwrap(),
    )
    .unwrap();
    let b = Book::open_bytes(&bytes).unwrap();
    let t = b.tables_of(0).unwrap();
    assert_eq!(t[0]["name"], "売上");
    assert_eq!(t[0]["range"], json!([1, 1, 5, 4]));
    assert_eq!(t[0]["headerRow"], true);
    assert_eq!(t[0]["columns"].as_array().unwrap().len(), 4);
}
