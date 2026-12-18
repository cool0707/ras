use std::collections::{BTreeMap, HashSet};
use std::io::{Cursor, Read as _, Write as _};

use serde_json::json;

use super::*;
use crate::book::Read;

/// A workbook made by XlsxWriter (`tests/data/edit.py`).
const BOOK: &[u8] = include_bytes!("../../tests/data/edit.xlsm");

/// The workbook file `bytes` read into the model without its cells.
fn light(bytes: &[u8]) -> umya_spreadsheet::Workbook {
    umya_spreadsheet::reader::xlsx::read_reader_without_cells(Cursor::new(bytes)).unwrap()
}

fn ops(json: &str) -> Vec<Op> {
    parse_ops(&serde_json::from_str(json).unwrap(), Some("Data")).unwrap()
}

fn edit(json: &str) -> Vec<u8> {
    apply(BOOK, &ops(json)).unwrap()
}

fn refused(json: &str) -> String {
    apply(BOOK, &ops(json)).unwrap_err()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = BTreeMap::new();
    for i in 0..zip.len() {
        let mut file = zip.by_index(i).unwrap();
        let mut data = Vec::new();
        file.read_to_end(&mut data).unwrap();
        out.insert(file.name().to_string(), data);
    }
    out
}

/// A part of the file as it is (to make another file of).
fn raw_part(bytes: &[u8], name: &str) -> String {
    String::from_utf8(
        parts(bytes)
            .remove(name)
            .unwrap_or_else(|| panic!("no {name}")),
    )
    .unwrap()
}

/// XML with the attributes of each start tag in the order of their names: what [`Xml::contains`]
/// compares (a fragment that starts inside a tag is left as it is).
fn sorted_attrs(xml: &str) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(lt) = rest.find('<') {
        out.push_str(&rest[..lt]);
        rest = &rest[lt..];
        let Some(gt) = rest.find('>') else { break };
        let tag = &rest[..=gt];
        rest = &rest[gt + 1..];
        if tag.starts_with("</") || tag.starts_with("<?") || tag.starts_with("<!") {
            out.push_str(tag);
            continue;
        }
        let close = if tag.ends_with("/>") { "/>" } else { ">" };
        let body = &tag[1..tag.len() - close.len()];
        let name_end = body.find(char::is_whitespace).unwrap_or(body.len());
        let (name, mut attrs) = (&body[..name_end], &body[name_end..]);
        let mut list: Vec<&str> = Vec::new();
        loop {
            attrs = attrs.trim_start();
            let Some(eq) = attrs.find("=\"") else { break };
            let Some(end) = attrs[eq + 2..].find('"') else {
                break;
            };
            list.push(&attrs[..eq + 2 + end + 1]);
            attrs = &attrs[eq + 2 + end + 1..];
        }
        if !attrs.trim().is_empty() {
            out.push_str(tag);
            continue;
        }
        list.sort();
        out.push('<');
        out.push_str(name);
        for a in list {
            out.push(' ');
            out.push_str(a);
        }
        // (An element without content as the empty-element tag.)
        let end = format!("</{name}>");
        if close == ">" && rest.starts_with(&end) {
            rest = &rest[end.len()..];
            out.push_str("/>");
        } else {
            out.push_str(close);
        }
    }
    out.push_str(rest);
    out
}

/// The attributes `name="value"` of a text.
fn attrs_of(text: &str) -> Vec<&str> {
    let mut list = Vec::new();
    let mut rest = text;
    while let Some(eq) = rest.find("=\"") {
        let Some(end) = rest[eq + 2..].find('"') else {
            break;
        };
        let start = rest[..eq].rfind(char::is_whitespace).map_or(0, |i| i + 1);
        list.push(&rest[start..eq + 2 + end + 1]);
        rest = &rest[eq + 2 + end + 1..];
    }
    list
}

/// A part of a file as text ([`part`]).
#[derive(PartialEq, Default)]
struct Xml(String);

impl Xml {
    /// Whether the part has `text`, also when the attributes of its tags are in another order.
    /// A text of attributes alone is in the part when a tag has them all.
    fn contains(&self, text: &str) -> bool {
        if self.0.contains(text) || Xml::canonical(&self.0).contains(&Xml::canonical(text)) {
            return true;
        }
        let wanted = attrs_of(text);
        !text.contains('<')
            && !wanted.is_empty()
            && self.0.split('<').any(|tag| {
                let tag = tag.split('>').next().unwrap_or("");
                let have = attrs_of(tag);
                wanted.iter().all(|a| have.contains(a))
            })
    }
}

impl std::ops::Deref for Xml {
    type Target = String;
    fn deref(&self) -> &String {
        &self.0
    }
}

impl std::fmt::Display for Xml {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(&self.0)
    }
}

impl std::fmt::Debug for Xml {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        std::fmt::Debug::fmt(&self.0, f)
    }
}

impl Xml {
    /// The text as [`PartialEq`] compares it: line ends as `\n`, attributes in order.
    fn canonical(text: &str) -> String {
        sorted_attrs(&text.replace("\r\n", "\n"))
    }
}

impl PartialEq<String> for Xml {
    fn eq(&self, other: &String) -> bool {
        &self.0 == other || Xml::canonical(&self.0) == Xml::canonical(other)
    }
}

impl PartialEq<&str> for Xml {
    fn eq(&self, other: &&str) -> bool {
        self.0 == *other || Xml::canonical(&self.0) == Xml::canonical(other)
    }
}

/// A part of the file as the model writes it ([`normalized`]), without the `spans` of its rows
/// (which cells each has, as the cells say).
fn part(bytes: &[u8], name: &str) -> Xml {
    Xml(part_text(bytes, name))
}

/// The XML of a sheet without the formats of its cells (`s="..."`).
fn without_formats(sheet: &str) -> String {
    let mut out = String::with_capacity(sheet.len());
    let mut rest = sheet;
    while let Some(at) = rest.find(" s=\"") {
        out.push_str(&rest[..at]);
        let after = &rest[at + 4..];
        rest = &after[after.find('"').map_or(0, |i| i + 1)..];
    }
    out.push_str(rest);
    out
}

/// The format (`s`) of the cell `a1` in the XML of a sheet ("0" without one).
fn format_of_cell<'a>(sheet: &'a str, a1: &str) -> &'a str {
    let at = sheet.find(&format!("<c r=\"{a1}\"")).expect(a1);
    let tag = &sheet[at..at + sheet[at..].find('>').unwrap()];
    tag.find(" s=\"").map_or("0", |i| {
        let v = &tag[i + 4..];
        &v[..v.find('"').unwrap()]
    })
}

/// [`part`], empty where the file has no such part.
fn part_if(bytes: &[u8], name: &str) -> Xml {
    if parts(&normalized(bytes)).contains_key(name) {
        part(bytes, name)
    } else {
        Xml::default()
    }
}

fn part_text(bytes: &[u8], name: &str) -> String {
    let text = String::from_utf8(
        parts(&normalized(bytes))
            .remove(name)
            .unwrap_or_else(|| panic!("no {name}")),
    )
    .unwrap();
    let mut out = String::with_capacity(text.len());
    let mut rest = text.as_str();
    while let Some(at) = rest.find(" spans=\"") {
        out.push_str(&rest[..at]);
        let after = &rest[at + 8..];
        rest = &after[after.find('"').map_or(0, |i| i + 1)..];
    }
    out.push_str(rest);
    out
}

/// The file as the model reads and writes it: what the edits are compared by (the parts an
/// edit changes are those the model writes otherwise).
fn normalized(bytes: &[u8]) -> Vec<u8> {
    Book::open_bytes_as(bytes, false)
        .unwrap()
        .to_bytes()
        .unwrap()
}

/// The content type of the part `name` of the file (its `Override`, else the `Default` of its
/// extension), as the model writes them.
fn content_type(bytes: &[u8], name: &str) -> Option<String> {
    let types = part(bytes, "[Content_Types].xml");
    let attr = |tag: &str, key: &str| {
        let at = tag.find(&format!("{key}=\""))? + key.len() + 2;
        Some(tag[at..at + tag[at..].find('"')?].to_string())
    };
    let tags: Vec<&str> = types.split('<').collect();
    let over = tags.iter().find(|t| {
        t.starts_with("Override ") && attr(t, "PartName").as_deref() == Some(&format!("/{name}"))
    });
    if let Some(t) = over {
        return attr(t, "ContentType");
    }
    let ext = name.rsplit('.').next()?;
    tags.iter()
        .find(|t| t.starts_with("Default ") && attr(t, "Extension").as_deref() == Some(ext))
        .and_then(|t| attr(t, "ContentType"))
}

/// The text of the cell `at` of the first sheet as the file writes it: the inside of its `<is>`,
/// or of its shared string's `<si>` (without its `phoneticPr`), as the model writes them.
fn text_xml(bytes: &[u8], at: &str) -> String {
    let sheet = part(bytes, SHEET1);
    let start = sheet
        .find(&format!("<c r=\"{at}\""))
        .unwrap_or_else(|| panic!("no {at}"));
    let cell = &sheet[start..];
    let cell = &cell[..cell.find("</c>").unwrap_or(cell.len())];
    let inner = |text: &str, open: &str, close: &str| -> String {
        let a = text.find(open).map_or(0, |i| i + open.len());
        text[a..a + text[a..].find(close).unwrap_or(text.len() - a)].to_string()
    };
    if cell.contains("t=\"inlineStr\"") {
        return inner(cell, "<is>", "</is>");
    }
    let n: usize = inner(cell, "<v>", "</v>")
        .parse()
        .unwrap_or_else(|_| panic!("{cell}"));
    let strings = part(bytes, "xl/sharedStrings.xml");
    let si = strings.split("<si>").nth(n + 1).unwrap();
    let si = &si[..si.find("</si>").unwrap()];
    match si.find("<phoneticPr") {
        Some(i) => si[..i].to_string() + &si[i + si[i..].find("/>").unwrap() + 2..],
        None => si.to_string(),
    }
}

/// The parts that differ between two files, as the model writes them ([`normalized`]).
fn changed(a: &[u8], b: &[u8]) -> Vec<String> {
    let (a, b) = (parts(&normalized(a)), parts(&normalized(b)));
    let names: HashSet<&String> = a.keys().chain(b.keys()).collect();
    let mut out: Vec<String> = names
        .into_iter()
        .filter(|n| a.get(*n) != b.get(*n))
        .cloned()
        .collect();
    out.sort();
    out
}

/// The cells of a range as text: formulas as they are typed, values as `Val`s print.
fn cells(bytes: &[u8], sheet: &str, range: &str, what: Read) -> Vec<Vec<String>> {
    let mut book = Book::open_bytes(bytes).unwrap();
    let si = book.find_sheet(sheet).unwrap();
    book.get(si, RangeRef::parse(range).unwrap(), what)
        .unwrap()
        .into_iter()
        .map(|row| {
            row.into_iter()
                .map(|v| match v {
                    Val::Empty => String::new(),
                    Val::Num(n) | Val::Date(n) => format!("{n}"),
                    Val::Text(s) => s,
                    Val::Bool(b) => b.to_string(),
                    Val::Err(e) => format!("#{e}"),
                })
                .collect()
        })
        .collect()
}

fn cell(bytes: &[u8], sheet: &str, at: &str, what: Read) -> String {
    cells(bytes, sheet, at, what).remove(0).remove(0)
}

const SHEET1: &str = "xl/worksheets/sheet1.xml";
const SHEET2: &str = "xl/worksheets/sheet2.xml";

#[test]
fn edits_are_read_from_json() {
    assert_eq!(
        ops(
            r#"[{"op":"set","range":"B2:B3","text":"=A1"},{"op":"clear","sheet":"S","range":"$A$1"}]"#
        ),
        [
            Op::Set {
                sheet: "Data".into(),
                range: RangeRef::parse("B2:B3").unwrap(),
                text: "=A1".into()
            },
            Op::Clear {
                sheet: "S".into(),
                range: RangeRef::parse("A1").unwrap()
            },
        ]
    );
    // Whole rows move down and whole columns right, whatever is asked; cells as asked.
    let shifts = ops(
        r#"[{"op":"insert","range":"3:4","shift":"right"},{"op":"delete","range":"B:C"},{"op":"insert","range":"B2:C3","shift":"right"},{"op":"delete","range":"B2"}]"#,
    );
    assert!(matches!(shifts[0], Op::Insert { right: false, .. }));
    assert!(matches!(shifts[1], Op::Delete { left: true, .. }));
    assert!(matches!(shifts[2], Op::Insert { right: true, .. }));
    assert!(matches!(shifts[3], Op::Delete { left: false, .. }));
    let bad = |json: &str| parse_ops(&serde_json::from_str(json).unwrap(), None).unwrap_err();
    assert!(bad(r#"{"op":"set","range":"A1","text":"x"}"#).contains("シート"));
    assert!(bad(r#"{"op":"nope","sheet":"S"}"#).contains("nope"));
    assert!(bad(r#"{"op":"clear","sheet":"S","range":"A0"}"#).contains("A0"));
}

#[test]
fn a_value_typed_in_changes_its_cell_and_the_formulas_that_read_it() {
    let out = edit(r#"{"op":"set","range":"C2","text":"7"}"#);
    assert_eq!(cell(&out, "Data", "C2", Read::Value), "7");
    assert_eq!(cell(&out, "Data", "D2", Read::Value), "840");
    assert_eq!(cell(&out, "Data", "D6", Read::Value), "3840");
    // On the other sheet too, through a reference and through a name.
    assert_eq!(cell(&out, "Summary", "A1", Read::Value), "7680");
    assert_eq!(cell(&out, "Summary", "A3", Read::Value), "3841");
    // Nothing else of the file is written again: the VBA project, the drawings, the styles,
    // the shared strings, the sheet nothing changed on.
    assert_eq!(changed(BOOK, &out), [SHEET1, SHEET2]);
    let sheet = part(&out, SHEET1);
    // The cells that did not change are as they were written (their shared strings, formats).
    assert!(sheet.contains(r#"<c r="A2" t="s"><v>4</v></c><c r="B2" s="1"><v>120</v></c><c r="C2"><v>7</v></c><c r="D2" s="1"><f>B2*C2</f><v>840</v></c>"#), "{sheet}");
    // What is outside the cells is byte for byte the same.
    let before = part(BOOK, SHEET1);
    assert_eq!(
        sheet.split("</sheetData>").nth(1),
        before.split("</sheetData>").nth(1)
    );
    // The same value again: the file is not written.
    assert_eq!(edit(r#"{"op":"set","range":"C2","text":"3"}"#), BOOK);
}

#[test]
fn a_formula_the_stand_in_does_not_work_out_is_kept() {
    // E2 is `=MyUdf(D2)`, a function of the VBA project, saved with the value 42.
    let out = edit(r#"{"op":"set","range":"C2","text":"7"}"#);
    assert!(part(&out, SHEET1).contains(r#"<c r="E2"><f>MyUdf(D2)</f><v>42</v></c>"#));
    // It moves with its cell, and so do its references.
    let out = edit(r#"{"op":"insert","range":"2:2"}"#);
    let sheet = part(&out, SHEET1);
    assert!(
        sheet.contains(r#"<c r="E3"><f>MYUDF(D3)</f><v>42</v></c>"#),
        "{sheet}"
    );
    // Typed over and cleared, it is gone.
    let out = edit(r#"{"op":"set","range":"E2","text":"42"}"#);
    assert!(part(&out, SHEET1).contains(r#"<c r="E2"><v>42</v></c>"#));
    let out = edit(r#"{"op":"clear","range":"E2:E3"}"#);
    assert!(!part(&out, SHEET1).contains("MyUdf"));
}

#[test]
fn text_dates_and_formulas_are_read_as_excel_reads_them() {
    let out = edit(
        r#"[{"op":"set","range":"A12","text":"a<b & \"c\""},{"op":"set","range":"B12","text":"2026/4/1"},{"op":"set","range":"C12:C13","text":"=B2*2"},{"op":"set","range":"D12","text":"50%"},{"op":"set","range":"E12","text":"TRUE"}]"#,
    );
    let sheet = part(&out, SHEET1);
    assert_eq!(
        text_xml(&out, "A12"),
        "<t>a&lt;b &amp; &quot;c&quot;</t>",
        "{sheet}"
    );
    assert_eq!(cell(&out, "Data", "A12", Read::Value), "a<b & \"c\"");
    // Line breaks, and a carriage return, are the cell's as they were typed.
    let lines = edit(r#"{"op":"set","range":"A12","text":" a\r\nb\n c "}"#);
    assert_eq!(cell(&lines, "Data", "A12", Read::Value), " a\r\nb\n c ");
    // A date gets the date format: a format added to the styles, made from the cell's.
    assert_eq!(cell(&out, "Data", "B12", Read::NumberFormat), "m/d/yyyy");
    assert_eq!(cell(&out, "Data", "B12", Read::Value2), "46113");
    let styles = part(&out, "xl/styles.xml");
    assert!(styles.contains(r#"<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#), "{styles}");
    // The same entry in every cell of the range, its relative references moved.
    assert_eq!(
        cells(&out, "Data", "C12:C13", Read::Formula),
        [["=B2*2"], ["=B3*2"]]
    );
    assert_eq!(
        cells(&out, "Data", "C12:C13", Read::Value),
        [["240"], ["160"]]
    );
    assert_eq!(cell(&out, "Data", "D12", Read::Value), "0.5");
    assert!(
        sheet.contains(r#"<c r="E12" t="b"><v>1</v></c>"#),
        "{sheet}"
    );
    assert!(changed(BOOK, &out).contains(&"xl/styles.xml".to_string()));
}

#[test]
fn rows_inserted_move_everything_below_them() {
    let out = edit(r#"{"op":"insert","range":"3:4"}"#);
    assert_eq!(
        cells(&out, "Data", "A2:D7", Read::Formula),
        [
            ["りんご", "120", "3", "=B2*C2"],
            ["", "", "", ""],
            ["", "", "", ""],
            ["みかん", "80", "10", "=B5*C5"],
            ["ぶどう", "500", "2", "=B6*C6"],
            ["もも", "300", "4", "=B7*C7"],
        ]
    );
    assert_eq!(cell(&out, "Data", "D8", Read::Formula), "=SUM(D2:D7)");
    assert_eq!(cell(&out, "Summary", "A1", Read::Formula), "=Data!D8*2");
    assert_eq!(
        cell(&out, "Summary", "A2", Read::Formula),
        "=SUM(Data!D2:D7)"
    );
    let sheet = part(&out, SHEET1);
    for expected in [
        r#"<dimension ref="A1:E12"/>"#,
        // The rows inserted are formatted as the row above them.
        r#"<row r="3"><c r="B3" s="1"/><c r="D3" s="1"/></row>"#,
        // A row keeps its height where it goes.
        r#"<row r="9" ht="30" customHeight="1"/>"#,
        r#"<autoFilter ref="A1:D7"/>"#,
        r#"<mergeCell ref="A10:C10"/>"#,
        r#"<conditionalFormatting sqref="D2:D7">"#,
        r#"sqref="C2:C7""#,
        r#"<hyperlink ref="A12" r:id="rId1"/>"#,
    ] {
        assert!(sheet.contains(expected), "{expected}: {sheet}");
    }
    let workbook = part(&out, "xl/workbook.xml");
    assert!(
        workbook.contains(">Data!$A$2:$A$7</definedName>"),
        "{workbook}"
    );
    assert!(workbook.contains(">Data!$D$8</definedName>"), "{workbook}");
    // The filter's own name too.
    assert!(
        workbook.contains(">Data!$A$1:$D$7</definedName>"),
        "{workbook}"
    );
    // The note goes with its cell; the chart's bottom edge and its references follow.
    assert!(part(&out, "xl/comments1.xml").contains(r#"<comment ref="B5""#));
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(vml.contains("<x:Row>4</x:Row>"), "{vml}");
    let chart = part(&out, "xl/charts/chart1.xml");
    assert!(chart.contains("<c:f>Data!$D$2:$D$7</c:f>"), "{chart}");
    assert!(part(&out, "xl/drawings/drawing1.xml").contains("<xdr:row>16</xdr:row>"));
    // The VBA project and the other sheet's table are not touched.
    let touched = changed(BOOK, &out);
    assert!(
        !touched
            .iter()
            .any(|p| p.contains("vbaProject") || p.contains("tables/")),
        "{touched:?}"
    );
}

#[test]
fn rows_deleted_take_what_belongs_to_them() {
    // Row 3 has the note; row 10 the hyperlink.
    let out = edit(r#"[{"op":"delete","range":"10:10"},{"op":"delete","range":"3:3"}]"#);
    assert_eq!(
        cells(&out, "Data", "A2:D5", Read::Formula),
        [
            ["りんご", "120", "3", "=B2*C2"],
            ["ぶどう", "500", "2", "=B3*C3"],
            ["もも", "300", "4", "=B4*C4"],
            ["合計", "", "", "=SUM(D2:D4)"],
        ]
    );
    assert_eq!(cell(&out, "Data", "D5", Read::Value), "2560");
    assert_eq!(cell(&out, "Summary", "A3", Read::Value), "2561");
    let sheet = part(&out, SHEET1);
    assert!(!sheet.contains("<hyperlink"), "{sheet}");
    assert!(sheet.contains(r#"<mergeCell ref="A7:C7"/>"#), "{sheet}");
    assert!(!part_if(&out, "xl/comments1.xml").contains("<comment "));
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(!vml.contains("ObjectType=\"Note\""), "{vml}");
    // The button stays.
    assert!(vml.contains("ObjectType=\"Button\""), "{vml}");
}

#[test]
fn columns_inserted_and_deleted() {
    let out = edit(r#"{"op":"insert","range":"B:B"}"#);
    assert_eq!(
        cells(&out, "Data", "A2:E2", Read::Formula),
        [["りんご", "", "120", "3", "=C2*D2"]]
    );
    let sheet = part(&out, SHEET1);
    // The column inserted is as wide as the one before it; the others keep their widths.
    assert!(sheet.contains(r#"<cols><col min="1" max="2" width="14.7109375" customWidth="1"/><col min="5" max="5" width="12.7109375" style="1" customWidth="1"/></cols>"#), "{sheet}");
    assert!(sheet.contains(r#"<autoFilter ref="A1:E5"/>"#), "{sheet}");
    assert!(sheet.contains(r#"<mergeCell ref="A8:D8"/>"#), "{sheet}");
    assert!(part(&out, "xl/workbook.xml").contains(">Data!$E$6</definedName>"));

    let out = edit(r#"{"op":"delete","range":"C:C"}"#);
    assert_eq!(cell(&out, "Data", "C2", Read::Formula), "=B2*#REF!");
    let sheet = part(&out, SHEET1);
    // The validation was of the column deleted.
    assert!(!sheet.contains("<dataValidation"), "{sheet}");
    assert!(
        sheet.contains(r#"<conditionalFormatting sqref="C2:C5">"#),
        "{sheet}"
    );
    assert!(
        sheet.contains(r#"<col min="3" max="3" width="12.7109375" style="1" customWidth="1"/>"#),
        "{sheet}"
    );
}

#[test]
fn rows_and_columns_inserted_and_deleted_one_after_the_other() {
    // (Made on the workbook the one before left, its file read back after the last one: the
    // file is the one they give made one at a time.)
    for list in [
        vec![
            r#"{"op":"delete","range":"D:D"}"#,
            r#"{"op":"delete","range":"B:B"}"#,
        ],
        vec![
            r#"{"op":"delete","range":"4:4"}"#,
            r#"{"op":"delete","range":"2:2"}"#,
            r#"{"op":"insert","range":"B:B"}"#,
        ],
        vec![
            r#"{"op":"insert","range":"5:6"}"#,
            r#"{"op":"insert","range":"2:2"}"#,
            r#"{"op":"set","range":"A2","text":"x"}"#,
            r#"{"op":"delete","range":"C:C"}"#,
        ],
        vec![
            r#"{"op":"insert","range":"E2:E3","shift":"down"}"#,
            r#"{"op":"delete","range":"A:A"}"#,
            r#"{"op":"delete","range":"3:3"}"#,
        ],
    ] {
        let together = edit(&format!("[{}]", list.join(",")));
        let mut one_by_one = BOOK.to_vec();
        for op in &list {
            one_by_one = apply(&one_by_one, &ops(op)).unwrap();
        }
        assert_eq!(
            changed(&together, &one_by_one),
            Vec::<String>::new(),
            "{list:?}"
        );
    }
    // One that is refused leaves nothing kept of those before it.
    let message = refused(
        r#"[{"op":"delete","range":"E:E"},{"op":"insert","range":"B2:B3","shift":"down"}]"#,
    );
    assert!(!message.is_empty());
    let out = edit(r#"{"op":"delete","range":"B:B"}"#);
    assert_eq!(cell(&out, "Data", "B2", Read::Formula), "3");
}

#[test]
fn cells_inserted_and_deleted_move_their_row_or_column_only() {
    let out = edit(r#"{"op":"delete","range":"A2:A3","shift":"left"}"#);
    assert_eq!(
        cells(&out, "Data", "A2:D4", Read::Formula),
        [
            // (The formula the stand-in keeps by its value, as Excel shows it.)
            ["120", "3", "=A2*B2", "=MYUDF(C2)"],
            ["80", "10", "=A3*B3", ""],
            ["ぶどう", "500", "2", "=B4*C4"],
        ]
    );
    assert!(part(&out, SHEET1).contains(r#"<c r="D2"><f>MYUDF(C2)</f><v>42</v></c>"#));
    let out = edit(r#"{"op":"insert","range":"E2:E3","shift":"down"}"#);
    assert_eq!(cell(&out, "Data", "D2", Read::Formula), "=B2*C2");
    assert!(part(&out, SHEET1).contains(r#"<c r="E4"><f>MyUdf(D2)</f><v>42</v></c>"#));
    // What Excel refuses is refused, and says why.
    assert!(refused(r#"{"op":"insert","range":"B2:C3","shift":"down"}"#).contains("結合"));
}

#[test]
fn cells_copied_moved_and_filled() {
    let out = edit(
        r#"[{"op":"copy","from":"A1:D2","to":"A12"},{"op":"fill","range":"D5:D7"},{"op":"values","at":"G10","rows":[["a","1"],["=G10&\"x\"",""]]},{"op":"clear","range":"A10"}]"#,
    );
    assert_eq!(
        cells(&out, "Data", "A12:D13", Read::Formula),
        [
            ["品名", "単価", "数量", "金額"],
            ["りんご", "120", "3", "=B13*C13"]
        ]
    );
    // The formats are pasted with the cells: those of the cells copied.
    let sheet = part(&out, SHEET1);
    assert!(sheet.contains(r#"<c r="A12" t="s" s="2">"#), "{sheet}");
    assert!(
        sheet.contains(r#"<c r="D13" s="1"><f>B13*C13</f><v>360</v></c>"#),
        "{sheet}"
    );
    assert_eq!(
        cells(&out, "Data", "D6:D7", Read::Formula),
        [["=B6*C6"], ["=B7*C7"]]
    );
    assert_eq!(
        cells(&out, "Data", "G10:H11", Read::Value),
        [["a", "1"], ["ax", ""]]
    );
    assert_eq!(cell(&out, "Data", "A10", Read::Value), "");

    // A range pasted over a multiple of itself is repeated.
    let out = edit(r#"{"op":"copy","from":"C2:C3","to":"G2:H5"}"#);
    assert_eq!(
        cells(&out, "Data", "G2:H5", Read::Value),
        [["3", "3"], ["10", "10"], ["3", "3"], ["10", "10"]]
    );

    // Cut and paste: the references to the cells moved follow them, and so do the names.
    let out = edit(r#"{"op":"move","from":"A6:D6","to":"A20"}"#);
    assert_eq!(cell(&out, "Data", "D20", Read::Formula), "=SUM(D2:D5)");
    assert_eq!(cell(&out, "Data", "D6", Read::Formula), "");
    assert_eq!(cell(&out, "Summary", "A1", Read::Formula), "=Data!D20*2");
    assert!(part(&out, "xl/workbook.xml").contains(">Data!$D$20</definedName>"));
    assert_eq!(cell(&out, "Summary", "A3", Read::Value), "3361");

    // Pasted on another sheet.
    let out =
        edit(r#"{"op":"copy","sheet":"Summary","fromSheet":"Data","from":"A2:B3","to":"D1"}"#);
    assert_eq!(
        cells(&out, "Summary", "D1:E2", Read::Value),
        [["りんご", "120"], ["みかん", "80"]]
    );
}

#[test]
fn what_the_file_cannot_follow_is_refused() {
    // A table's columns are listed in its part: rows may come and go, columns not.
    let table = |json: &str| {
        apply(
            BOOK,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Tbl")).unwrap(),
        )
    };
    let out = table(r#"{"op":"insert","range":"4:4"}"#).unwrap();
    assert!(part(&out, "xl/tables/table1.xml").contains(r#"ref="B2:D6""#));
    let out = table(r#"{"op":"insert","range":"A:A"}"#).unwrap();
    assert!(part(&out, "xl/tables/table1.xml").contains(r#"ref="C2:E5""#));
    // A column inserted in a table: a column of the table, named as Excel names it.
    let out = table(r#"{"op":"insert","range":"C:C"}"#).unwrap();
    let doc = part(&out, "xl/tables/table1.xml");
    assert!(doc.contains(r#"ref="B2:E5""#), "{doc}");
    assert!(doc.contains(r#"<tableColumn id="2" name="列1"/>"#), "{doc}");
    assert_eq!(
        cells(&out, "Tbl", "B2:E2", Read::Value),
        [["a", "列1", "b", "c"]]
    );
    // The row of its headings deleted alone: the names of the columns would not be there.
    assert!(
        table(r#"{"op":"delete","range":"2:2"}"#)
            .unwrap_err()
            .contains("テーブル")
    );
    assert!(refused(r#"{"op":"set","sheet":"Nope","range":"A1","text":"x"}"#).contains("Nope"));
    assert!(refused(r#"{"op":"set","range":"A:C","text":"x"}"#).contains("大きすぎ"));
}

#[test]
fn shared_formulas_are_written_out_when_their_sheet_is() {
    // The second sheet with a formula shared by three cells, as Excel writes filled formulas.
    let sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B3"/><sheetData><row r="1" spans="1:2"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row><row r="2" spans="1:2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row><row r="3" spans="1:2"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c></row></sheetData></worksheet>"#;
    let book = with_parts(BOOK, &[(SHEET2, Some(sheet.as_bytes().to_vec()))]);
    let edit = |json: &str| {
        apply(
            &book,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Summary")).unwrap(),
        )
        .unwrap()
    };
    let out = edit(r#"{"op":"set","range":"A2","text":"5"}"#);
    let new = part(&out, SHEET2);
    assert!(!new.contains("shared"), "{new}");
    assert!(
        new.contains(r#"<c r="B1"><f>A1*2</f><v>2</v></c>"#),
        "{new}"
    );
    assert!(
        new.contains(r#"<c r="A2"><v>5</v></c><c r="B2"><f>A2*2</f><v>10</v></c>"#),
        "{new}"
    );
    let out = edit(r#"{"op":"insert","range":"2:2"}"#);
    assert_eq!(
        cells(&out, "Summary", "B1:B4", Read::Formula),
        [["=A1*2"], [""], ["=A3*2"], ["=A4*2"]]
    );
}

#[test]
fn formats_are_added_to_the_styles_and_cells_keep_what_they_hold() {
    let out = edit(
        r##"[{"op":"format","range":"A2:B3","set":{"bold":true,"fill":"#FFFF00","color":"#FF0000","border":"all","align":"center","fontSize":14}},{"op":"format","range":"C2","set":{"numberFormat":"0.00"}},{"op":"format","range":"E:E","set":{"italic":true}}]"##,
    );
    assert_eq!(changed(BOOK, &out), ["xl/styles.xml", SHEET1]);
    let sheet = part(&out, SHEET1);
    // Only the format of the cells changes: their shared strings and formulas are as written
    // (the formats added are numbered as the model numbers them).
    let plain = without_formats(&sheet);
    assert!(
        plain.contains(
            r#"<c r="A2" t="s"><v>4</v></c><c r="B2"><v>120</v></c><c r="C2"><v>3</v></c>"#
        ),
        "{sheet}"
    );
    assert!(
        plain.contains(r#"<c r="E2"><f>MyUdf(D2)</f><v>42</v></c>"#),
        "{sheet}"
    );
    let column = format_of_cell(&sheet, "E2");
    assert!(
        ![
            format_of_cell(&sheet, "A2"),
            format_of_cell(&sheet, "B2"),
            format_of_cell(&sheet, "C2"),
            "0"
        ]
        .contains(&column),
        "{sheet}"
    );
    // A whole column: its format in `<cols>`, without a width of its own.
    assert!(
        sheet.contains(&format!(
            r#"<col min="5" max="5" width="9" style="{column}"/>"#
        )),
        "{sheet}"
    );
    let styles = part(&out, "xl/styles.xml");
    for expected in [
        r#"<font><b/><sz val="14"/><color rgb="FFFF0000"/>"#,
        r#"<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>"#,
        r#"<border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border>"#,
        r#"<cellXfs count="8">"#,
        // The number format alone: made from the format the cell had.
        r#"<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#,
        r#"applyAlignment="1"><alignment horizontal="center"/></xf>"#,
    ] {
        assert!(styles.contains(expected), "{expected}: {styles}");
    }
    // What the workbook reads back.
    let mut book = Book::open_bytes(&out).unwrap();
    let a2 = RangeRef::parse("A2:B3").unwrap();
    assert_eq!(
        book.format_of(0, a2, "font.bold").unwrap(),
        Some(Val::Bool(true))
    );
    assert_eq!(
        book.format_of(0, a2, "font.size").unwrap(),
        Some(Val::Num(14.0))
    );
    assert_eq!(
        book.format_of(0, a2, "interior.color").unwrap(),
        Some(Val::Num(f64::from(0x00FFFFu32)))
    );
    assert_eq!(cell(&out, "Data", "C2", Read::NumberFormat), "0.00");
    // The same formats again use the formats added; cleared, the cells have the first one.
    let again = apply(
        &out,
        &ops(r#"[{"op":"format","range":"A4","set":{"italic":true}},{"op":"clearFormats","range":"A2:B2"}]"#),
    )
    .unwrap();
    let sheet = part(&again, SHEET1);
    assert!(
        sheet.contains(r#"<c r="A2" t="s"><v>4</v></c><c r="B2"><v>120</v></c>"#),
        "{sheet}"
    );
    // (A4 italic: the format of column E.)
    assert!(
        sheet.contains(&format!(r#"<c r="A4" t="s" s="{column}"><v>6</v></c>"#)),
        "{sheet}"
    );
    assert!(part(&again, "xl/styles.xml").contains(r#"<cellXfs count="8">"#));
}

#[test]
fn the_formats_of_the_cells_pane_are_set_and_shown() {
    // セルの書式設定: the alignment, the font, the pattern, each side of the borders, the
    // protection.
    let out = edit(
        r##"[{"op":"format","range":"A2:B3","set":{"align":"distributed","indent":2,"valign":"justify","shrink":true,"orientation":-45,"readingOrder":"rtl","underline":"double","superscript":true,"hidden":true,"locked":false,"pattern":{"pattern":"lightDown","color":"#FF0000","background":"#FFFF00"},"borders":{"left":{"line":"dashed","color":"#0000FF"},"insideH":{"line":"double"},"diagDown":{"line":"thin"}}}},{"op":"format","range":"C2","set":{"orientation":"vertical","pattern":{"pattern":"solid","color":"#00FF00"}}},{"op":"format","range":"C3","set":{"pattern":{"pattern":"solid","color":"#00FF00"}}},{"op":"format","range":"C3","set":{"pattern":{"pattern":"none"}}}]"##,
    );
    let mut book = Book::open_bytes(&out).unwrap();
    let r = |a: &str| RangeRef::parse(a).unwrap();
    let mut is = |a: &str, prop: &str, v: Val| {
        assert_eq!(
            book.format_of(0, r(a), prop).unwrap(),
            Some(v),
            "{a} {prop}"
        )
    };
    is("A2:B3", "horizontalalignment", Val::Num(-4117.0));
    is("A2:B3", "indentlevel", Val::Num(2.0));
    is("A2:B3", "verticalalignment", Val::Num(-4130.0));
    is("A2:B3", "shrinktofit", Val::Bool(true));
    is("A2:B3", "orientation", Val::Num(-45.0));
    is("A2:B3", "readingorder", Val::Num(-5004.0));
    is("A2:B3", "font.underline", Val::Num(-4119.0));
    is("A2:B3", "font.superscript", Val::Bool(true));
    is("A2:B3", "formulahidden", Val::Bool(true));
    is("A2:B3", "locked", Val::Bool(false));
    is("A2:B3", "interior.pattern", Val::Num(13.0));
    is("C2", "orientation", Val::Num(-4166.0));
    is("C2", "interior.pattern", Val::Num(1.0));
    is("C3", "interior.pattern", Val::Num(-4142.0));
    // The sides of the range: the left of its first column only, the lines between its rows.
    is("A2:A3", "borders.7.linestyle", Val::Num(-4115.0));
    is("B2:B3", "borders.7.linestyle", Val::Num(-4142.0));
    is("A2:B2", "borders.9.linestyle", Val::Num(-4119.0));
    is("A3:B3", "borders.9.linestyle", Val::Num(-4142.0));
    // A side taken away (null) and the others as they were.
    let out = apply(
        &out,
        &ops(r#"[{"op":"format","range":"A2:B3","set":{"borders":{"left":null}}}]"#),
    )
    .unwrap();
    let mut book = Book::open_bytes(&out).unwrap();
    assert_eq!(
        book.format_of(0, r("A2:A3"), "borders.7.linestyle")
            .unwrap(),
        Some(Val::Num(-4142.0))
    );
    assert_eq!(
        book.format_of(0, r("A2:B2"), "borders.9.linestyle")
            .unwrap(),
        Some(Val::Num(-4119.0))
    );

    // What the pane is told of them (the sheet's `formats`, by the cells' `fm`).
    let view = book.sheet_view(0, 50, 20, None).unwrap();
    let format = |a: &str| {
        let (row, col) = (r(a).start.row, r(a).start.col);
        let c = view["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|c| c["r"] == row && c["c"] == col)
            .unwrap();
        view["formats"][c["fm"].as_u64().unwrap_or(0) as usize].clone()
    };
    let a2 = format("A2");
    assert_eq!(a2["h"], "distributed");
    assert_eq!(a2["v"], "justify");
    assert_eq!(a2["indent"], 2);
    assert_eq!(a2["rot"], 135);
    assert_eq!(a2["ro"], 2);
    assert_eq!(a2["u"], "double");
    assert_eq!(a2["va"], "superscript");
    assert_eq!(a2["unlocked"], true);
    assert_eq!(a2["hidden"], true);
    assert_eq!(
        a2["fill"],
        json!({ "pattern": "lightDown", "fg": "#FF0000", "bg": "#FFFF00" })
    );
    assert_eq!(a2["borders"]["bottom"], json!({ "s": "double", "c": null }));
    assert_eq!(a2["borders"]["diagDown"], json!({ "s": "thin", "c": null }));
    assert!(a2["borders"].get("left").is_none(), "{a2}");
    assert_eq!(format("C2")["rot"], 255);
    assert_eq!(format("C2")["fill"]["fg"], "#00FF00");
    assert!(format("C3").get("fill").is_none());
    // Values the pane does not offer are refused.
    assert!(
        refused(r#"[{"op":"format","range":"A1","set":{"orientation":91}}]"#)
            .contains("orientation")
    );
    assert!(
        refused(r#"[{"op":"format","range":"A1","set":{"borders":{"middle":null}}}]"#)
            .contains("borders")
    );
}

#[test]
fn a_size_shows_hidden_lines_and_zero_hides_them() {
    let out =
        edit(r#"[{"op":"hide","range":"5:5","hidden":true},{"op":"size","range":"B:B","px":0}]"#);
    let sheet = part(&out, SHEET1);
    assert!(sheet.contains(r#"<row r="5" hidden="1">"#), "{sheet}");
    assert!(
        sheet.contains(r#"hidden="1""#) && sheet.contains(r#"<col min="2" max="2""#),
        "{sheet}"
    );
    // As Excel: sizing hidden lines shows them again.
    let back = apply(
        &out,
        &ops(r#"[{"op":"size","range":"4:6","px":30},{"op":"size","range":"B:B","px":80}]"#),
    )
    .unwrap();
    let sheet = part(&back, SHEET1);
    assert!(
        sheet.contains(r#"<row r="5" ht="22.5" customHeight="1">"#),
        "{sheet}"
    );
    assert!(!sheet.contains(r#"hidden="1""#), "{sheet}");
}

#[test]
fn rows_fit_to_their_fonts() {
    // Row 3 is given a height first: a fit leaves it as it is.
    let out = edit(
        r#"[{"op":"size","range":"3:3","px":40},{"op":"format","range":"B4","set":{"fontSize":20}},{"op":"fit","rows":[[2,35],[3,35]]}]"#,
    );
    let sheet = part(&out, SHEET1);
    assert!(
        sheet.contains(r#"<row r="3" ht="30" customHeight="1">"#),
        "{sheet}"
    );
    // As Excel keeps a row it fits: its height without customHeight.
    assert!(sheet.contains(r#"<row r="4" ht="26.25">"#), "{sheet}");
    // A smaller font again: back to its height.
    let back = apply(&out, &ops(r#"[{"op":"fit","rows":[[3,20]]}]"#)).unwrap();
    assert!(part(&back, SHEET1).contains(r#"<row r="4" ht="15">"#));
    let bad = serde_json::from_str(r#"[{"op":"fit","rows":[[3]]}]"#).unwrap();
    assert!(parse_ops(&bad, Some("Data")).is_err());
}

#[test]
fn lines_fit_without_the_grid() {
    // Rows: a larger font makes its row taller; a row given a height loses it, as in Excel.
    let out = edit(
        r#"[{"op":"size","range":"3:3","px":40},{"op":"format","range":"B4","set":{"fontSize":20}},{"op":"set","range":"B4","text":"x"},{"op":"format","range":"B5","set":{"fontSize":8}},{"op":"fit","range":"3:5"}]"#,
    );
    let sheet = part(&out, SHEET1);
    assert!(
        !sheet.contains(r#"<row r="3" ht="30" customHeight"#),
        "{sheet}"
    );
    let height = |row: u32| -> f64 {
        let tag = format!(r#"<row r="{row}" ht=""#);
        let at = sheet.find(&tag).unwrap_or_else(|| panic!("{sheet}")) + tag.len();
        sheet[at..sheet[at..].find('"').unwrap() + at]
            .parse()
            .unwrap()
    };
    assert!(height(4) > height(3), "{sheet}");
    // A small font alone: the other cells of the row keep it at the workbook's height.
    assert_eq!(height(5), height(3), "{sheet}");
    // Wrapped text: as many lines as it takes.
    let wrapped = edit(
        r#"[{"op":"set","range":"C2","text":"one two three four five six seven eight nine ten"},{"op":"format","range":"C2","set":{"wrap":true}},{"op":"fit","range":"2:2"}]"#,
    );
    let sheet = part(&wrapped, SHEET1);
    assert!(
        !sheet.contains(r#"<row r="2" ht="18.75""#) && sheet.contains(r#"<row r="2" ht=""#),
        "{sheet}"
    );
    // Columns: as wide as the widest text (full-width characters twice a digit), a column
    // without text as it is.
    let out = edit(
        r#"[{"op":"set","range":"F2","text":"abcdefghijabcdefghijabcde"},{"op":"set","range":"E2","text":"あいうえおかきくけこさしすせそ"},{"op":"fit","range":"E:G"}]"#,
    );
    let sheet = part(&out, SHEET1);
    let width = |col: u32| -> Option<f64> {
        let tag = format!(r#"<col min="{col}" max="{col}" width=""#);
        let at = sheet.find(&tag)? + tag.len();
        Some(
            sheet[at..sheet[at..].find('"').unwrap() + at]
                .parse()
                .unwrap(),
        )
    };
    let (f, e) = (width(6).expect(&sheet), width(5).expect(&sheet));
    // (In digits of ＭＳ Ｐゴシック 11, 8 px wide: Japanese Excel shows the book's Calibri of
    // the theme of Office 2007 in it. Excel 2021 fits F to 22.5 and E to 27.)
    assert!((23.0..32.0).contains(&f), "{f}");
    assert!((24.0..33.0).contains(&e), "{e}");
    assert_eq!(width(7), None, "{sheet}");
    // A range of cells: `columns` says which lines.
    assert!(
        parse_ops(
            &serde_json::from_str(r#"[{"op":"fit","range":"A1:B2"}]"#).unwrap(),
            Some("Data")
        )
        .is_err()
    );
    let out = edit(
        r#"[{"op":"set","range":"G9","text":"1234567890123456789012345"},{"op":"fit","range":"G1:G5","columns":true}]"#,
    );
    assert!(!part(&out, SHEET1).contains(r#"<col min="7" max="7""#));
}

#[test]
fn sizes_hidden_lines_and_merged_cells() {
    let out = edit(
        r#"[{"op":"size","range":"B:C","px":120},{"op":"size","range":"3:3","px":40},{"op":"hide","range":"5:5","hidden":true},{"op":"hide","range":"A:A","hidden":true},{"op":"merge","range":"A2:B3"},{"op":"unmerge","range":"A8"}]"#,
    );
    // (The text of A3 merged away goes from the shared strings: the indexes of those after it
    // move, in Sheet3 too.)
    assert_eq!(
        changed(BOOK, &out),
        [
            "xl/sharedStrings.xml",
            SHEET1,
            SHEET2,
            "xl/worksheets/sheet3.xml"
        ]
    );
    let sheet = part(&out, SHEET1);
    assert!(sheet.contains(r#"<cols><col min="1" max="1" width="14.7109375" hidden="1" customWidth="1"/><col min="2" max="3" width="15" customWidth="1"/><col min="4" max="4" width="12.7109375" customWidth="1" style="1"/></cols>"#), "{sheet}");
    assert!(
        sheet.contains(r#"<row r="3" ht="30" customHeight="1">"#),
        "{sheet}"
    );
    assert!(sheet.contains(r#"<row r="5" hidden="1">"#), "{sheet}");
    assert!(
        sheet.contains(r#"<mergeCells count="1"><mergeCell ref="A2:B3"/></mergeCells>"#),
        "{sheet}"
    );
    // A merged cell keeps what its first cell holds.
    assert_eq!(
        cells(&out, "Data", "A2:B3", Read::Value),
        [["りんご", ""], ["", ""]]
    );
    assert_eq!(cell(&out, "Data", "D2", Read::Value), "0");
    // Shown again, as high as the others again.
    let back = apply(
        &out,
        &ops(r#"[{"op":"hide","range":"1:1048576","hidden":false},{"op":"hide","range":"A:XFD","hidden":false}]"#),
    )
    .unwrap();
    let sheet = part(&back, SHEET1);
    assert!(!sheet.contains("hidden"), "{sheet}");
    let bad = serde_json::from_str(r#"{"op":"size","range":"B2:C3","px":10}"#).unwrap();
    assert!(
        parse_ops(&bad, Some("Data"))
            .unwrap_err()
            .contains("行（3:5）か列（B:D）")
    );
}

#[test]
fn rows_sorted_and_filtered() {
    let out = edit(r#"{"op":"sort","range":"B3","by":"B","desc":true}"#);
    // The data around the cell (the filter's range), under its headings.
    assert_eq!(
        cells(&out, "Data", "A1:D5", Read::Formula),
        [
            ["品名", "単価", "数量", "金額"],
            ["ぶどう", "500", "2", "=B2*C2"],
            ["もも", "300", "4", "=B3*C3"],
            ["りんご", "120", "3", "=B4*C4"],
            ["みかん", "80", "10", "=B5*C5"],
        ]
    );
    // A formula beside the rows sorted stays where it is.
    assert!(part(&out, SHEET1).contains(r#"<c r="E2"><f>MyUdf(D2)</f><v>42</v></c>"#));

    let out = edit(r#"{"op":"filterBy","column":"A","values":["りんご","もも"]}"#);
    let sheet = part(&out, SHEET1);
    assert!(sheet.contains(r#"<autoFilter ref="A1:D5"><filterColumn colId="0"><filters><filter val="りんご"/><filter val="もも"/></filters></filterColumn></autoFilter>"#), "{sheet}");
    assert!(
        sheet.contains(r#"<row r="3" hidden="1">"#) && sheet.contains(r#"<row r="4" hidden="1">"#),
        "{sheet}"
    );
    assert!(!sheet.contains(r#"<row r="2" hidden"#), "{sheet}");
    // No longer filtered by the column: the rows show; without the filter, its name goes too.
    let shown = apply(&out, &ops(r#"{"op":"filterBy","column":"A","clear":true}"#)).unwrap();
    let sheet = part(&shown, SHEET1);
    assert!(
        sheet.contains(r#"<autoFilter ref="A1:D5"/>"#) && !sheet.contains("hidden"),
        "{sheet}"
    );
    let off = apply(&out, &ops(r#"{"op":"filter","off":true}"#)).unwrap();
    assert!(!part(&off, SHEET1).contains("autoFilter"));
    assert!(!part(&off, "xl/workbook.xml").contains("_FilterDatabase"));
    // Put on the data around a cell of another sheet: the element in its place, and the name.
    let on = apply(
        BOOK,
        &parse_ops(
            &serde_json::from_str(r#"[{"op":"set","range":"D1:E1","text":"h"},{"op":"set","range":"D2:E4","text":"1"},{"op":"filter","range":"D2"}]"#).unwrap(),
            Some("Summary"),
        )
        .unwrap(),
    )
    .unwrap();
    let doc = part(&on, SHEET2);
    assert!(
        doc.contains(r#"</sheetData><autoFilter ref="D1:E4"/><phoneticPr"#),
        "{doc}"
    );
    assert!(part(&on, "xl/workbook.xml").contains(r#"<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">Summary!$D$1:$E$4</definedName>"#));
    assert!(refused(r#"{"op":"filterBy","column":"H","values":[]}"#).contains("範囲の外"));
}

#[test]
fn the_fill_handle_continues_what_it_is_dragged_from() {
    let out = edit(
        r#"[{"op":"values","at":"G1","rows":[["1","第1回","2026/4/1","a","=C1*2","No.008"],["3","第2回","2026/4/3","b","","No.009"]]},{"op":"autofill","from":"G1:L2","to":"G1:L6"}]"#,
    );
    assert_eq!(
        cells(&out, "Data", "G3:I6", Read::Value2),
        [
            ["5", "第3回", "46117"],
            ["7", "第4回", "46119"],
            ["9", "第5回", "46121"],
            ["11", "第6回", "46123"],
        ]
    );
    // Anything else is repeated; formulas with their references moved.
    assert_eq!(
        cells(&out, "Data", "J3:L6", Read::Formula),
        [
            ["a", "=C3*2", "No.010"],
            ["b", "", "No.011"],
            ["a", "=C5*2", "No.012"],
            ["b", "", "No.013"],
        ]
    );
    assert_eq!(cell(&out, "Data", "I6", Read::NumberFormat), "m/d/yyyy");
    // One number is repeated, one date goes on by days; to the right and upwards too.
    let out = edit(
        r#"[{"op":"values","at":"G5","rows":[["7","2026/4/1"]]},{"op":"autofill","from":"G5:H5","to":"G3:H5"},{"op":"autofill","from":"G5","to":"G5:G6"},{"op":"autofill","from":"C2:C3","to":"C2:E3"}]"#,
    );
    assert_eq!(
        cells(&out, "Data", "G3:H6", Read::Value2),
        [["7", "46111"], ["7", "46112"], ["7", "46113"], ["7", ""]]
    );
    assert_eq!(
        cells(&out, "Data", "C2:E3", Read::Value),
        [["3", "3", "3"], ["10", "10", "10"]]
    );
    assert!(refused(r#"{"op":"autofill","from":"A1:B2","to":"A1:C3"}"#).contains("どちらかにだけ"));
}

#[test]
fn a_macro_is_assigned_to_a_button_and_a_chart() {
    let out = edit(
        r#"[{"op":"macro","shape":1025,"macro":"Sheet1.runIt"},{"op":"macro","object":"Chart 1","macro":"Sheet1.chartClick"}]"#,
    );
    // (The button, which the file had in the drawing of its notes alone, is written as Excel
    // 2010 writes it: in the sheet's controls too, with the part of its properties.)
    assert_eq!(
        changed(BOOK, &out),
        [
            "[Content_Types].xml",
            "xl/ctrlProps/ctrlProp1.xml",
            "xl/drawings/drawing1.xml",
            "xl/drawings/vmlDrawing1.vml",
            "xl/worksheets/_rels/sheet1.xml.rels",
            "xl/worksheets/sheet1.xml"
        ]
    );
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(vml.contains("<x:FmlaMacro>[0]!Sheet1.runIt</x:FmlaMacro>"));
    assert!(
        part(&out, "xl/worksheets/sheet1.xml")
            .contains(r#"<control shapeId="1025" r:id="rId1" name="Button 1"><controlPr defaultSize="0" print="0" autoFill="0" autoPict="0" macro="[0]!Sheet1.runIt">"#)
    );
    assert!(!vml.contains("say_hello"));
    assert!(
        part(&out, "xl/drawings/drawing1.xml")
            .contains("<xdr:graphicFrame macro=\"[0]!Sheet1.chartClick\">")
    );
    // The cells are those they were.
    assert_eq!(
        cell(&out, "Data", "A1", Read::Formula),
        cell(BOOK, "Data", "A1", Read::Formula)
    );
    assert!(refused(r#"{"op":"macro","object":"なし","macro":"Sheet1.a"}"#).contains("なし"));
    assert!(
        parse_ops(
            &serde_json::json!({"op":"macro","object":"Chart 1","macro":"a b"}),
            Some("Data")
        )
        .is_err()
    );
}

/// What the grid draws of a workbook file (`ras book view`).
fn view(bytes: &[u8]) -> Json {
    let mut book = Book::open_bytes(bytes).unwrap();
    crate::view::data(&mut book, "edit.xlsm", None, None).unwrap()
}

#[test]
fn panes_frozen_and_no_longer() {
    // `<sheetView .../>` gets the pane and its selections, as Excel writes them.
    let out = edit(r#"{"op":"freeze","at":"B2"}"#);
    assert_eq!(changed(BOOK, &out), ["xl/worksheets/sheet1.xml"]);
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert!(doc.contains(
        "<sheetView tabSelected=\"1\" workbookViewId=\"0\"><pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"topRight\"/><selection pane=\"bottomLeft\"/><selection pane=\"bottomRight\" activeCell=\"B2\" sqref=\"B2\"/></sheetView>"
    ));
    assert_eq!(view(&out)["sheets"][0]["frozen"], json!([1, 1]));
    // Frozen again elsewhere: one pane, in place of the other.
    let rows = apply(&out, &ops(r#"{"op":"freeze","at":"A4"}"#)).unwrap();
    let doc = part(&rows, "xl/worksheets/sheet1.xml");
    assert_eq!(doc.matches("<pane ").count(), 1);
    assert!(doc.contains("<pane ySplit=\"3\" topLeftCell=\"A4\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A4\" sqref=\"A4\"/></sheetView>"));
    assert_eq!(view(&rows)["sheets"][0]["frozen"], json!([3, 0]));
    // No longer frozen: the pane and the selections of the other panes go; the active cell
    // stays, as Excel keeps it.
    let off = apply(&rows, &ops(r#"{"op":"freeze","off":true}"#)).unwrap();
    let doc = part(&off, "xl/worksheets/sheet1.xml");
    assert!(
        doc.contains(r#"<sheetView tabSelected="1" workbookViewId="0"><selection activeCell="A4" sqref="A4"/></sheetView>"#),
        "{doc}"
    );
    assert_eq!(view(&off)["sheets"][0]["frozen"], Json::Null);
    // The cells are those they were; A1 is no pane; a range is refused.
    assert_eq!(cell(&out, "Data", "D6", Read::Formula), "=SUM(D2:D5)");
    assert_eq!(
        apply(BOOK, &ops(r#"{"op":"freeze","at":"A1"}"#)).unwrap(),
        BOOK
    );
    assert!(
        parse_ops(
            &serde_json::json!({"op":"freeze","at":"A1:B2"}),
            Some("Data")
        )
        .is_err()
    );
}

#[test]
fn notes_lists_and_names_for_the_grid() {
    // The input rule of C2:C5 made a list of its own, and B2:B5 one of the name `Items`.
    let sheet = raw_part(BOOK, "xl/worksheets/sheet1.xml").replace(
        "<dataValidations count=\"1\"><dataValidation type=\"whole\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"C2:C5\"><formula1>1</formula1><formula2>100</formula2></dataValidation></dataValidations>",
        "<dataValidations count=\"2\"><dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" promptTitle=\"数量\" prompt=\"選んでください\" sqref=\"C2:C5\"><formula1>\"1,2, 3\"</formula1></dataValidation><dataValidation type=\"list\" errorStyle=\"warning\" showErrorMessage=\"1\" sqref=\"B2:B5 E7\"><formula1>Items</formula1></dataValidation></dataValidations>",
    );
    let mut all = parts(BOOK);
    all.insert("xl/worksheets/sheet1.xml".into(), sheet.into_bytes());
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in all {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(&data).unwrap();
    }
    let bytes = zip.finish().unwrap().into_inner();
    let data = view(&bytes);
    let sheet = &data["sheets"][0];
    assert_eq!(
        sheet["notes"],
        json!([{ "r": 2, "c": 1, "text": "メモです", "author": "" }])
    );
    let lists = &sheet["lists"];
    assert_eq!(
        lists[0],
        json!({
            "ranges": [[1, 2, 4, 2]], "type": "list", "operator": "between", "formula1": "\"1,2, 3\"", "formula2": "",
            "allowBlank": true, "inCellDropdown": true, "showInput": true, "promptTitle": "数量", "prompt": "選んでください",
            "showError": true, "errorStyle": "stop", "errorTitle": "", "error": "", "ime": "noControl", "values": ["1", "2", "3"],
        })
    );
    assert_eq!(
        (
            &lists[1]["ranges"],
            &lists[1]["errorStyle"],
            &lists[1]["values"]
        ),
        (
            &json!([[1, 1, 4, 1], [6, 4, 6, 4]]),
            &json!("warning"),
            &json!(["りんご", "みかん", "ぶどう", "もも"])
        )
    );
    // The quantities not in the list (and the prices, not fruits) are marked as invalid.
    assert_eq!(
        sheet["invalid"],
        json!([[1, 1], [2, 1], [2, 2], [3, 1], [4, 1], [4, 2]])
    );
    assert_eq!(
        data["names"],
        json!([{ "name": "Items", "ref": "Data!$A$2:$A$5" }, { "name": "Total", "ref": "Data!$D$6" }])
    );
    // Numbers keep their value, formatted or not (the status bar sums them).
    let b2 = sheet["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["r"] == json!(1) && c["c"] == json!(1))
        .unwrap();
    assert_eq!(
        (b2["x"].clone(), b2["n"].clone()),
        (json!(120.0), json!("#,##0"))
    );
}

#[test]
fn input_rules_put_cleared_and_checked() {
    const SHEET1: &str = "xl/worksheets/sheet1.xml";
    // A whole number of 1 to 10 on E2:E5 (with the rule of C2:C5 as it was).
    let out = edit(
        r#"{"op":"validation","range":"E2:E5","type":"whole","operator":"between","formula1":"1","formula2":"10","errorTitle":"数量","error":"1〜10 を入力してください","promptTitle":"数量","prompt":"1〜10"}"#,
    );
    assert_eq!(changed(BOOK, &out), [SHEET1]);
    let doc = part(&out, SHEET1);
    assert!(
        doc.contains(r#"<dataValidations count="2"><dataValidation type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C2:C5"><formula1>1</formula1><formula2>100</formula2></dataValidation><dataValidation type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="数量" error="1〜10 を入力してください" promptTitle="数量" prompt="1〜10" sqref="E2:E5"><formula1>1</formula1><formula2>10</formula2></dataValidation></dataValidations>"#),
        "{doc}"
    );
    // Put on C4:E4: the cells taken out of the rules they had; a list with a range.
    let out = apply(
        &out,
        &ops(r#"{"op":"validation","range":"C4:E4","type":"list","formula1":"=$A$2:$A$5","errorStyle":"warning","ime":"hiragana","inCellDropdown":false}"#),
    )
    .unwrap();
    let doc = part(&out, SHEET1);
    assert!(
        doc.contains(r#"sqref="C2:C3 C5""#) && doc.contains(r#"sqref="E2:E3 E5""#),
        "{doc}"
    );
    assert!(
        doc.contains(r#"<dataValidation type="list" errorStyle="warning" imeMode="hiragana" allowBlank="1" showDropDown="1" showInputMessage="1" showErrorMessage="1" sqref="C4:E4"><formula1>$A$2:$A$5</formula1></dataValidation></dataValidations>"#),
        "{doc}"
    );
    assert!(doc.contains(r#"<dataValidations count="3">"#));
    // A rule without a type: "すべての値" with its message; an operator of one value.
    let out2 = apply(
        &out,
        &ops(r#"[{"op":"validation","range":"G1","type":"any","prompt":"メモ"},{"op":"validation","range":"G2","type":"decimal","operator":"greaterThan","formula1":"0.5"}]"#),
    )
    .unwrap();
    let doc = part(&out2, SHEET1);
    assert!(doc.contains(r#"<dataValidation allowBlank="1" showInputMessage="1" showErrorMessage="1" prompt="メモ" sqref="G1"/>"#), "{doc}");
    assert!(doc.contains(r#"<dataValidation type="decimal" operator="greaterThan" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="G2"><formula1>0.5</formula1></dataValidation>"#), "{doc}");
    // The rules as the grid reads them: the file's own (no operator: between).
    let data = view(&out);
    let lists = data["sheets"][0]["lists"].as_array().unwrap().clone();
    assert_eq!(lists.len(), 3);
    assert_eq!(
        (&lists[0]["type"], &lists[0]["operator"]),
        (&json!("whole"), &json!("between"))
    );
    assert_eq!(
        lists[2]["values"],
        json!(["りんご", "みかん", "ぶどう", "もも"])
    );
    assert_eq!(lists[2]["inCellDropdown"], json!(false));
    // Cleared: the cells out of every rule; a rule left with none goes, and so does the list.
    let cleared = apply(
        &out,
        &ops(r#"{"op":"validation","range":"C1:E9","clear":true}"#),
    )
    .unwrap();
    let doc = part(&cleared, SHEET1);
    assert!(!doc.contains("dataValidation"), "{doc}");
    // Entries checked against the rules (of the style "停止" alone): 1〜100 in C2:C5.
    let typed = |text: &str, at: &str| {
        apply(
            BOOK,
            &ops(&format!(
                r#"[{{"op":"set","range":"{at}","text":"{text}"}},{{"op":"validate","range":"{at}"}}]"#
            )),
        )
    };
    assert!(typed("50", "C2").is_ok());
    assert!(typed("=10*5", "C2").is_ok());
    assert_eq!(typed("101", "C2").unwrap_err(), crate::book::REFUSED);
    assert_eq!(typed("1.5", "C2").unwrap_err(), crate::book::REFUSED);
    assert_eq!(typed("abc", "C3").unwrap_err(), crate::book::REFUSED);
    assert!(typed("", "C3").is_ok());
    assert!(typed("abc", "F3").is_ok());
    // A rule of a formula, its references relative to its first cell; its own message.
    let custom = apply(
        BOOK,
        &ops(r#"{"op":"validation","range":"E2:E5","type":"custom","formula1":"=E2<=D2","errorTitle":"確認","error":"金額以下にしてください"}"#),
    )
    .unwrap();
    let typed = |text: &str, at: &str| {
        apply(
            &custom,
            &ops(&format!(
                r#"[{{"op":"set","range":"{at}","text":"{text}"}},{{"op":"validate","range":"{at}"}}]"#
            )),
        )
    };
    let d3: f64 = cell(BOOK, "Data", "D3", Read::Value).parse().unwrap();
    assert!(typed(&d3.to_string(), "E3").is_ok());
    assert_eq!(
        typed(&(d3 + 1.0).to_string(), "E3").unwrap_err(),
        "確認: 金額以下にしてください"
    );
    // What is wrong with a rule is refused.
    let wrong =
        |json: &str| parse_ops(&serde_json::from_str(json).unwrap(), Some("Data")).unwrap_err();
    assert!(
        wrong(r#"{"op":"validation","range":"A1","type":"whole","formula1":"1"}"#)
            .contains("最大値")
    );
    assert!(wrong(r#"{"op":"validation","range":"A1","type":"list"}"#).contains("リスト"));
    assert!(
        wrong(r#"{"op":"validation","range":"A1","type":"number","formula1":"1"}"#)
            .contains("number")
    );
}

#[test]
fn pasted_special_transposed_and_multiplied() {
    // B2:C3 (120 3 / 80 10) as values, rows made columns.
    let out = edit(
        r#"{"op":"pasteSpecial","from":"B2:C3","to":"F10","paste":"values","transpose":true}"#,
    );
    assert_eq!(
        cells(&out, "Data", "F10:G11", Read::Value),
        [["120", "80"], ["3", "10"]]
    );
    // The quantities multiplied into the prices; the formulas of D follow them.
    let out = edit(
        r#"{"op":"pasteSpecial","from":"C2:C3","to":"B2:B3","paste":"values","operation":"multiply"}"#,
    );
    assert_eq!(
        cells(&out, "Data", "B2:B3", Read::Value),
        [["360"], ["800"]]
    );
    assert_eq!(cell(&out, "Data", "D2", Read::Value), "1080");
    let wrong =
        |json: &str| parse_ops(&serde_json::from_str(json).unwrap(), Some("Data")).unwrap_err();
    assert!(
        wrong(r#"{"op":"pasteSpecial","from":"A1","to":"B1","paste":"notes"}"#).contains("notes")
    );
}

#[test]
fn sorted_by_several_keys_and_filtered_by_comparisons() {
    let out = edit(
        r#"{"op":"sort","range":"A1:D5","keys":[{"by":"C","desc":true},{"by":"A"}],"header":true}"#,
    );
    assert_eq!(
        cells(&out, "Data", "A2:A5", Read::Value),
        [["みかん"], ["もも"], ["りんご"], ["ぶどう"]]
    );
    let wrong =
        |json: &str| parse_ops(&serde_json::from_str(json).unwrap(), Some("Data")).unwrap_err();
    assert!(wrong(r#"{"op":"sort","range":"A1:D5","keys":[]}"#).contains("keys"));
    // Prices from 100 up to 400: the rows of 80 and 500 are hidden.
    let out = edit(r#"{"op":"filterBy","column":"B","criteria":[[">=","100"],["<","400"]]}"#);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="100"/><customFilter operator="lessThan" val="400"/></customFilters></filterColumn>"#), "{sheet}");
    let hidden = |doc: &str, r: u32| {
        doc.split("<row ").any(|row| {
            row.starts_with(&format!("r=\"{r}\""))
                && row
                    .split('>')
                    .next()
                    .is_some_and(|t| t.contains("hidden=\"1\""))
        })
    };
    assert!(hidden(&sheet, 3) && hidden(&sheet, 4) && !hidden(&sheet, 2) && !hidden(&sheet, 5));
    // The largest amount only.
    let out = edit(r#"{"op":"filterBy","column":"D","top":1}"#);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<top10 val="1"/>"#));
    assert!(hidden(&sheet, 2) && hidden(&sheet, 3) && hidden(&sheet, 4) && !hidden(&sheet, 5));
    assert!(wrong(r#"{"op":"filterBy","column":"B","criteria":[["~","1"]]}"#).contains("~"));
}

#[test]
fn links_conditional_formats_tables_and_functions_for_the_grid() {
    let data = view(BOOK);
    let sheet = &data["sheets"][0];
    assert_eq!(
        sheet["links"],
        json!([{ "r": 9, "c": 0, "range": [9, 0, 9, 0], "url": "https://example.com" }])
    );
    // D2:D5 over 500 (800, 1000, 1200) in the rule's format: bold, filled, with borders.
    let css = |sheet: &Json, r: u64, c: u64| -> String {
        let cell = sheet["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["r"] == json!(r) && x["c"] == json!(c))
            .unwrap();
        sheet["styles"][cell["s"].as_u64().unwrap_or(0) as usize]
            .as_str()
            .unwrap()
            .to_string()
    };
    assert!(!css(sheet, 1, 3).contains("font-weight:bold"));
    for r in 2..=4 {
        let s = css(sheet, r, 3);
        assert!(
            s.contains("font-weight:bold") && s.contains("background:#DDEEFF"),
            "{s}"
        );
    }
    // The table of Tbl (XlsxWriter's Table Style Medium 9): its heading filled, its rows in
    // stripes of two tints of the accent.
    let tbl = &data["sheets"][2];
    let (head, first, second) = (css(tbl, 1, 1), css(tbl, 2, 1), css(tbl, 3, 1));
    assert!(
        head.contains("background:#4F81BD") && head.contains("font-weight:bold"),
        "{head}"
    );
    assert!(
        first.contains("background:#B8CCE4") && second.contains("background:#DCE6F1"),
        "{first} / {second}"
    );
    // The functions to complete formulas with: the evaluator's own too.
    let functions = crate::view::functions();
    let find = |n: &str| {
        functions
            .as_array()
            .unwrap()
            .iter()
            .find(|f| f[0] == json!(n))
            .cloned()
    };
    assert_eq!(
        find("VLOOKUP").unwrap()[1],
        json!("VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])")
    );
    assert_eq!(
        find("SUBTOTAL").unwrap()[1],
        json!("SUBTOTAL(function_num, ref1, [ref2], ...)")
    );
}

/// The functions the editor completes in `` fx`…` `` formulas (spec §2.7) are these: the
/// compiler has them as `stdlib/formula_functions.json`.
#[test]
fn formula_functions_of_the_compiler_are_up_to_date() {
    let list = crate::view::functions();
    let mut listed = String::from("[\n");
    let rows = list.as_array().unwrap();
    for (i, f) in rows.iter().enumerate() {
        listed.push_str(&serde_json::to_string(f).unwrap());
        listed.push_str(if i + 1 < rows.len() { ",\n" } else { "\n" });
    }
    listed.push_str("]\n");
    let file = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../ras-compiler/stdlib/formula_functions.json");
    if std::env::var_os("RAS_UPDATE_FUNCTIONS").is_some() {
        std::fs::write(&file, &listed).unwrap();
    }
    let committed = std::fs::read_to_string(&file)
        .unwrap_or_default()
        .replace("\r\n", "\n");
    assert!(
        committed == listed,
        "crates/ras-compiler/stdlib/formula_functions.json is out of date: run this test with RAS_UPDATE_FUNCTIONS=1"
    );
}

#[test]
fn hyperlinks_inserted_and_taken_away() {
    // A web page: the sheet's hyperlinks get one, its relationships the page.
    let out =
        edit(r#"{"op":"link","range":"C2","url":"https://example.org/a?b=1&c=2","tip":"説明"}"#);
    assert_eq!(
        changed(BOOK, &out),
        [
            "xl/worksheets/_rels/sheet1.xml.rels",
            "xl/worksheets/sheet1.xml"
        ]
    );
    let doc = part(&out, SHEET1);
    assert!(doc.contains(r#"<hyperlinks><hyperlink ref="A10" r:id="rId1"/><hyperlink ref="C2" tooltip="説明" r:id="rId2"/></hyperlinks>"#), "{doc}");
    assert!(part(&out, "xl/worksheets/_rels/sheet1.xml.rels").contains(r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/a?b=1&amp;c=2" TargetMode="External"/>"#));
    assert_eq!(
        view(&out)["sheets"][0]["links"],
        json!([
            { "r": 1, "c": 2, "range": [1, 2, 1, 2], "url": "https://example.org/a?b=1&c=2", "tip": "説明" },
            { "r": 9, "c": 0, "range": [9, 0, 9, 0], "url": "https://example.com" }
        ])
    );
    // A place in the workbook, in place of the cell's link: the page's relationship goes.
    let to = apply(
        &out,
        &ops(r#"{"op":"link","range":"C2","to":"Summary!A1","display":"集計へ"}"#),
    )
    .unwrap();
    let doc = part(&to, SHEET1);
    assert!(doc.contains(r#"<hyperlink ref="A10" r:id="rId1"/><hyperlink ref="C2" location="Summary!A1" display="集計へ"/></hyperlinks>"#), "{doc}");
    assert!(!part(&to, "xl/worksheets/_rels/sheet1.xml.rels").contains("example.org"));
    assert_eq!(
        view(&to)["sheets"][0]["links"][0],
        json!({ "r": 1, "c": 2, "range": [1, 2, 1, 2], "to": "Summary!A1" })
    );
    // Taken away: the last one takes `<hyperlinks>` with it.
    let off = apply(&to, &ops(r#"[{"op":"link","range":"A1:C10","off":true}]"#)).unwrap();
    let doc = part(&off, SHEET1);
    assert!(!doc.contains("hyperlink"), "{doc}");
    assert!(!part(&off, "xl/worksheets/_rels/sheet1.xml.rels").contains("/hyperlink\""));
    assert_eq!(view(&off)["sheets"][0]["links"], json!([]));
    // A sheet without relationships gets them; nothing to take away changes nothing.
    let other =
        edit(r#"{"op":"link","sheet":"Summary","range":"B2","url":"mailto:a@example.com"}"#);
    let doc = part(&other, SHEET2);
    assert!(
        doc.contains(r#"<hyperlinks><hyperlink ref="B2" r:id="rId1"/></hyperlinks><pageMargins"#),
        "{doc}"
    );
    assert!(
        part(&other, "xl/worksheets/_rels/sheet2.xml.rels")
            .contains(r#"Target="mailto:a@example.com" TargetMode="External""#)
    );
    assert_eq!(
        view(&other)["sheets"][1]["links"],
        json!([{ "r": 1, "c": 1, "range": [1, 1, 1, 1], "url": "mailto:a@example.com" }])
    );
    assert_eq!(edit(r#"{"op":"link","range":"B2","off":true}"#), BOOK);
    assert!(parse_ops(&json!({"op":"link","range":"A1"}), Some("Data")).is_err());
    assert!(
        parse_ops(
            &json!({"op":"link","range":"A1","url":"x","to":"y"}),
            Some("Data")
        )
        .is_err()
    );
}

#[test]
fn notes_written_edited_and_deleted() {
    // A new note: the comments part and the VML drawing the sheet has get it.
    let out = edit(r#"{"op":"note","at":"C2","text":"新しい\nメモ & <注>","author":"ras"}"#);
    assert_eq!(
        changed(BOOK, &out),
        ["xl/comments1.xml", "xl/drawings/vmlDrawing1.vml"]
    );
    let comments = part(&out, "xl/comments1.xml");
    assert!(
        comments.contains("<authors><author></author><author>ras</author></authors>"),
        "{comments}"
    );
    assert!(comments.contains(r#"<comment ref="C2" authorId="1"><text><r>"#));
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains(r##"<v:shape id="_x0000_s1027" type="#_x0000_t202""##),
        "{vml}"
    );
    assert!(vml.contains("<x:Row>1</x:Row><x:Column>2</x:Column>"));
    let notes = |b: &[u8], i: usize| view(b)["sheets"][i]["notes"].clone();
    assert_eq!(
        notes(&out, 0),
        json!([
            { "r": 2, "c": 1, "text": "メモです", "author": "" },
            { "r": 1, "c": 2, "text": "新しい\nメモ & <注>", "author": "ras" }
        ])
    );
    // Edited: its text only.
    let edited = apply(&out, &ops(r#"{"op":"note","at":"B3","text":"書き換えた"}"#)).unwrap();
    assert_eq!(changed(&out, &edited), ["xl/comments1.xml"]);
    assert_eq!(notes(&edited, 0)[0]["text"], json!("書き換えた"));
    // Deleted: the note and its box.
    let gone = apply(&edited, &ops(r#"{"op":"note","at":"B3","off":true}"#)).unwrap();
    assert!(!part(&gone, "xl/comments1.xml").contains("ref=\"B3\""));
    let vml = part(&gone, "xl/drawings/vmlDrawing1.vml");
    assert!(
        !vml.contains("<x:Row>2</x:Row>") && vml.contains("_x0000_s1025"),
        "{vml}"
    );
    assert_eq!(notes(&gone, 0).as_array().unwrap().len(), 1);
    assert_eq!(edit(r#"{"op":"note","at":"D4","off":true}"#), BOOK);
    // A sheet without notes: a comments part and a VML drawing of its own.
    let other = edit(r#"{"op":"note","sheet":"Summary","at":"A1","text":"合計の2倍"}"#);
    assert_eq!(
        changed(BOOK, &other),
        [
            "[Content_Types].xml",
            "xl/comments2.xml",
            "xl/drawings/vmlDrawing2.vml",
            "xl/worksheets/_rels/sheet2.xml.rels",
            "xl/worksheets/sheet2.xml"
        ]
    );
    let doc = part(&other, SHEET2);
    assert!(doc.contains(r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><legacyDrawing r:id="rId1"/></worksheet>"#), "{doc}");
    assert!(part(&other, "[Content_Types].xml").contains(r#"<Override PartName="/xl/comments2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>"#));
    let vml = part(&other, "xl/drawings/vmlDrawing2.vml");
    assert!(
        vml.contains(r#"<o:idmap v:ext="edit" data="2"/>"#) && vml.contains("_x0000_s2049"),
        "{vml}"
    );
    assert_eq!(
        notes(&other, 1),
        json!([{ "r": 0, "c": 0, "text": "合計の2倍", "author": "" }])
    );
    // The cells are as they were; a row inserted moves the new note too.
    assert_eq!(cell(&other, "Summary", "A1", Read::Formula), "=Data!D6*2");
    let moved = apply(
        &other,
        &ops(r#"{"op":"insert","sheet":"Summary","range":"1:1"}"#),
    )
    .unwrap();
    assert_eq!(notes(&moved, 1)[0]["r"], json!(1));
}

#[test]
fn tables_made_of_the_data() {
    // A cell of the filter's range: the table is the filter's range, and takes its place.
    let out = edit(r#"{"op":"table","range":"B3"}"#);
    let doc = part(&out, SHEET1);
    assert!(!doc.contains("<autoFilter"), "{doc}");
    assert!(doc.contains(r#"<legacyDrawing r:id="rId3"/><tableParts count="1"><tablePart r:id="rId4"/></tableParts></worksheet>"#), "{doc}");
    let table = new_table(&out);
    assert!(table.contains(r#"name="テーブル1" displayName="テーブル1" ref="A1:D5" totalsRowShown="0"><autoFilter ref="A1:D5"/><tableColumns count="4"><tableColumn id="1" name="品名"/><tableColumn id="2" name="単価"/><tableColumn id="3" name="数量"/><tableColumn id="4" name="金額"/></tableColumns><tableStyleInfo name="TableStyleMedium2""#), "{table}");
    assert!(
        part(&out, "[Content_Types].xml").contains(r#"<Override PartName="/xl/tables/table1.xml""#)
    );
    assert!(
        part(&out, "xl/worksheets/_rels/sheet1.xml.rels")
            .contains(r#"Target="../tables/table1.xml""#)
    );
    assert_eq!(cell(&out, "Data", "D6", Read::Formula), "=SUM(D2:D5)");
    let mut book = Book::open_bytes(&out).unwrap();
    let info = book.sheet_summary(0).unwrap();
    assert_eq!(
        (info.tables[0].name.as_str(), info.tables[0].range.as_str()),
        ("テーブル1", "A1:D5")
    );
    assert_eq!(info.filter, None);
    // A row inserted in it makes it longer.
    let longer = apply(&out, &ops(r#"{"op":"insert","range":"3:3"}"#)).unwrap();
    assert!(new_table(&longer).contains(r#"ref="A1:D6""#));

    // Headings that are not texts of their own are made so: a formula, a number, one again.
    let sum = edit(
        r#"[{"op":"set","sheet":"Summary","range":"B1","text":"6720"},{"op":"set","sheet":"Summary","range":"B2","text":"x"}]"#,
    );
    let out = apply(
        &sum,
        &ops(r#"{"op":"table","sheet":"Summary","range":"A1:B3","name":"集計"}"#),
    )
    .unwrap();
    assert_eq!(
        cells(&out, "Summary", "A1:B1", Read::Formula),
        [["6720", "67202"]]
    );
    assert!(new_table(&out).contains(r#"name="集計" displayName="集計" ref="A1:B3""#));
    assert!(
        new_table(&out)
            .contains(r#"<tableColumn id="1" name="6720"/><tableColumn id="2" name="67202"/>"#)
    );
    // Empty headings, in the middle and last, are 列1, 列2, ... as Excel names them.
    let gaps = edit(
        r#"[{"op":"clear","sheet":"Summary","range":"A1:D3"},{"op":"set","sheet":"Summary","range":"A1","text":"a"},{"op":"set","sheet":"Summary","range":"C1","text":"c"},{"op":"set","sheet":"Summary","range":"A2:D2","text":"1"}]"#,
    );
    let out = apply(
        &gaps,
        &ops(r#"{"op":"table","sheet":"Summary","range":"A1:D2"}"#),
    )
    .unwrap();
    assert_eq!(
        cells(&out, "Summary", "A1:D1", Read::Formula),
        [["a", "列1", "c", "列2"]]
    );
    assert!(
        new_table(&out).contains(r#"<tableColumns count="4"><tableColumn id="1" name="a"/><tableColumn id="2" name="列1"/><tableColumn id="3" name="c"/><tableColumn id="4" name="列2"/></tableColumns>"#),
        "{}",
        new_table(&out)
    );
    // No headings: a row of them is inserted above the data.
    let out = edit(r#"{"op":"table","sheet":"Summary","range":"A1:A3","header":false}"#);
    assert_eq!(
        cells(&out, "Summary", "A1:A4", Read::Formula),
        [["列1"], ["=Data!D6*2"], ["=SUM(Data!D2:D5)"], ["=Total+1"]]
    );
    // (Only the cells of the table move down.)
    assert_eq!(
        cell(&out, "Summary", "B1", Read::Formula),
        cell(BOOK, "Summary", "B1", Read::Formula)
    );
    assert!(new_table(&out).contains(r#"ref="A1:A4""#));

    // Refused: over a table, over merged cells, a name taken.
    assert!(refused(r#"{"op":"table","sheet":"Tbl","range":"A1:C3"}"#).contains("重ね"));
    assert!(refused(r#"{"op":"table","range":"A8:C9"}"#).contains("結合"));
    assert!(refused(r#"{"op":"table","range":"A1:D5","name":"Items"}"#).contains("既に"));
    assert!(refused(r#"{"op":"table","range":"A1:D5","name":"A1"}"#).contains("使えません"));
}

/// The table of the file that [`BOOK`] does not have (`Table1` of Tbl): the parts of tables
/// are numbered as the model writes them.
fn new_table(bytes: &[u8]) -> Xml {
    let all = parts(&normalized(bytes));
    let mut new = all
        .keys()
        .filter(|k| k.starts_with("xl/tables/"))
        .map(|k| part(bytes, k))
        .filter(|t| !t.contains(r#"name="Table1""#));
    let table = new.next().expect("a new table");
    assert!(new.next().is_none());
    table
}

/// A PNG of 3 × 2 pixels.
const PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x03, 0x00, 0x00, 0x00, 0x02, 0x08, 0x02, 0x00, 0x00, 0x00, 0x12, 0x16, 0xF1,
    0x4D, 0x00, 0x00, 0x00, 0x12, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0xF8, 0xCF, 0xC0, 0xF0,
    0x1F, 0x08, 0x19, 0x18, 0xFE, 0x03, 0x00, 0x2F, 0xF6, 0x05, 0xFB, 0x66, 0x29, 0xC3, 0x1E, 0x00,
    0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
];

/// The objects the grid draws on a sheet: (kind, name, from, to).
fn objects(bytes: &[u8], sheet: usize) -> Vec<(String, String, Json, Json)> {
    view(bytes)["sheets"][sheet]["objects"]
        .as_array()
        .cloned()
        .unwrap_or_default()
        .into_iter()
        .map(|o| {
            (
                o["kind"].as_str().unwrap_or("").to_string(),
                o["name"].as_str().unwrap_or("").to_string(),
                o["from"].clone(),
                o["to"].clone(),
            )
        })
        .collect()
}

#[test]
fn shapes_and_pictures_put_on_a_sheet() {
    // A sheet without a drawing gets one: its part, relationship, content type, `<drawing>`.
    let out = edit(
        r#"{"op":"shape","sheet":"Summary","shape":"ellipse","at":"B2","dx":10,"dy":5,"width":100,"height":50,"text":"こんにちは\n2 行目"}"#,
    );
    assert_eq!(
        changed(BOOK, &out),
        [
            "[Content_Types].xml",
            "xl/drawings/drawing2.xml",
            "xl/worksheets/_rels/sheet2.xml.rels",
            "xl/worksheets/sheet2.xml"
        ]
    );
    assert!(part(&out, SHEET2).ends_with(r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><drawing r:id="rId1"/></worksheet>"#));
    assert!(part(&out, "xl/worksheets/_rels/sheet2.xml.rels").contains(r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing2.xml""#));
    assert!(part(&out, "[Content_Types].xml").contains(r#"<Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>"#));
    let drawing = part(&out, "xl/drawings/drawing2.xml");
    // (Columns 72 px wide, rows 18 px high, as Japanese Excel shows the book's Calibri of the
    // theme of Office 2007: in ＭＳ Ｐゴシック 11. B2 is at 72, 18.)
    assert!(drawing.contains(r#"<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>47625</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>361950</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="楕円 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="781050" y="219075"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="ellipse">"#), "{drawing}");
    assert!(drawing.contains(r#"<a:p><a:pPr algn="ctr"/><a:r><a:rPr kumimoji="1" lang="ja-JP" altLang="en-US" sz="1100"/><a:t>こんにちは</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr kumimoji="1" lang="ja-JP" altLang="en-US" sz="1100"/><a:t>2 行目</a:t></a:r></a:p>"#), "{drawing}");
    let shapes = objects(&out, 1);
    assert_eq!(
        shapes,
        [(
            "shape".to_string(),
            "楕円 1".to_string(),
            json!([1, 10.0, 1, 5.0]),
            json!([2, 38.0, 4, 1.0])
        )]
    );
    assert!(
        view(&out)["sheets"][1]["objects"][0]["html"]
            .as_str()
            .unwrap()
            .contains("こんにちは")
    );
    // The cells are as they were.
    assert_eq!(cell(&out, "Summary", "A1", Read::Formula), "=Data!D6*2");

    // Over a range; a text box, a line drawn up to the right, an arrow: on the sheet's drawing,
    // after its chart.
    let out = edit(
        r#"[{"op":"shape","shape":"textBox","range":"A12:B13","text":"メモ"},{"op":"shape","shape":"line","at":"D12","width":64,"height":40,"flipV":true},{"op":"shape","shape":"arrow","at":"F12","width":30}]"#,
    );
    assert_eq!(changed(BOOK, &out), ["xl/drawings/drawing1.xml"]);
    let drawing = part(&out, "xl/drawings/drawing1.xml");
    assert!(
        drawing
            .contains(r#"<xdr:cNvPr id="3" name="テキスト ボックス 2"/><xdr:cNvSpPr txBox="1"/>"#),
        "{drawing}"
    );
    assert!(drawing.contains(r#"<xdr:cNvPr id="4" name="直線コネクタ 3"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm flipV="1">"#), "{drawing}");
    assert!(
        drawing.contains(r#"name="直線矢印コネクタ 4"/>"#),
        "{drawing}"
    );
    assert!(drawing.contains(r#"<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln><a:tailEnd type="triangle"/></a:ln>"#), "{drawing}");
    let names: Vec<(String, String)> = objects(&out, 0).into_iter().map(|o| (o.0, o.1)).collect();
    assert_eq!(
        names,
        [
            ("chart", "Chart 1"),
            ("shape", "テキスト ボックス 2"),
            ("shape", "直線コネクタ 3"),
            ("shape", "直線矢印コネクタ 4"),
            ("control", "")
        ]
        .map(|(a, b)| (a.to_string(), b.to_string()))
    );
    // The text box covers its range.
    assert_eq!(objects(&out, 0)[1].2, json!([0, 0.0, 11, 0.0]));
    assert_eq!(objects(&out, 0)[1].3, json!([2, 0.0, 13, 0.0]));

    // A picture: its bytes in xl/media, the relationship of the drawing, the content type of
    // its extension; its own size.
    let out = edit(&format!(
        r#"{{"op":"picture","at":"A12","data":"data:image/png;base64,{}"}}"#,
        crate::view::drawing::base64(PNG)
    ));
    assert_eq!(
        changed(BOOK, &out),
        [
            "[Content_Types].xml",
            "xl/drawings/_rels/drawing1.xml.rels",
            "xl/drawings/drawing1.xml",
            "xl/media/image1.png"
        ]
    );
    assert_eq!(parts(&out)["xl/media/image1.png"], PNG);
    assert!(
        part(&out, "[Content_Types].xml")
            .contains(r#"<Default Extension="png" ContentType="image/png"/>"#)
    );
    assert!(part(&out, "xl/drawings/_rels/drawing1.xml.rels").contains(r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>"#));
    let drawing = part(&out, "xl/drawings/drawing1.xml");
    assert!(drawing.contains(r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>0</xdr:col><xdr:colOff>28575</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="図 2"/>"#), "{drawing}");
    assert!(drawing.contains(r#"<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId2"/>"#));
    let pic = &view(&out)["sheets"][0]["objects"][1];
    assert_eq!(pic["kind"], json!("picture"));
    assert!(pic["html"].as_str().unwrap().contains("data-img"));
    // Sized by its width only: its proportion kept.
    let out2 = edit(&format!(
        r#"{{"op":"picture","sheet":"Summary","at":"B2","width":30,"data":"{}"}}"#,
        crate::view::drawing::base64(PNG)
    ));
    assert_eq!(objects(&out2, 1)[0].3, json!([1, 30.0, 2, 2.0]));

    // Refused: a shape there is not, a picture that is not one.
    assert!(
        parse_ops(
            &json!({"op":"shape","shape":"blob","at":"A1"}),
            Some("Data")
        )
        .unwrap_err()
        .contains("blob")
    );
    assert!(refused(r#"{"op":"picture","at":"A1","data":"aGVsbG8="}"#).contains("形式"));
    assert!(
        parse_ops(&json!({"op":"shape","at":"A1:B2"}), Some("Data"))
            .unwrap_err()
            .contains("range")
    );
}

#[test]
fn objects_moved_sized_given_a_text_and_deleted() {
    let png = crate::view::drawing::base64(PNG);
    let out = edit(&format!(
        r#"[{{"op":"shape","at":"A12","width":50,"height":30,"text":"前"}},{{"op":"picture","at":"D12","data":"{png}"}}]"#
    ));
    // Moved (its size kept), sized, both.
    let moved = apply(
        &out,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","at":"B15","dx":4}"#),
    )
    .unwrap();
    assert_eq!(changed(&out, &moved), ["xl/drawings/drawing1.xml"]);
    let o = &objects(&moved, 0)[1];
    assert_eq!(
        (o.2.clone(), o.3.clone()),
        (json!([1, 4.0, 14, 0.0]), json!([1, 54.0, 15, 12.0]))
    );
    let drawing = part(&moved, "xl/drawings/drawing1.xml");
    // (A is 118 px wide and B15 276 px down, as Japanese Excel 2021 shows the book: in
    // ＭＳ Ｐゴシック, the font of the theme of Office 2007 it has; row 7 is 40 px high.)
    assert!(
        drawing.contains(r#"<a:off x="1162050" y="2628900"/><a:ext cx="476250" cy="285750"/>"#),
        "{drawing}"
    );
    let sized = apply(
        &moved,
        &ops(r#"{"op":"object","name":"図 3","range":"D12:E13"}"#),
    )
    .unwrap();
    let o = &objects(&sized, 0)[2];
    assert_eq!(
        (o.2.clone(), o.3.clone()),
        (json!([3, 0.0, 11, 0.0]), json!([5, 0.0, 13, 0.0]))
    );

    // A text: the first paragraph's properties kept.
    let texted = apply(
        &sized,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","text":"後\n2"}"#),
    )
    .unwrap();
    let drawing = part(&texted, "xl/drawings/drawing1.xml");
    assert!(drawing.contains(r#"<a:p><a:pPr algn="ctr"/><a:r><a:rPr kumimoji="1" lang="ja-JP" altLang="en-US" sz="1100"/><a:t>後</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr kumimoji="1" lang="ja-JP" altLang="en-US" sz="1100"/><a:t>2</a:t></a:r></a:p></xdr:txBody>"#), "{drawing}");
    assert!(!drawing.contains("前"));
    assert!(
        apply(&texted, &ops(r#"{"op":"object","name":"図 3","text":"x"}"#))
            .unwrap_err()
            .contains("文字")
    );

    // Deleted: a picture takes its bytes, its relationship and the content type of the last png
    // with it.
    let gone = apply(
        &texted,
        &ops(r#"{"op":"object","name":"図 3","delete":true}"#),
    )
    .unwrap();
    assert_eq!(
        changed(&texted, &gone),
        [
            "[Content_Types].xml",
            "xl/drawings/_rels/drawing1.xml.rels",
            "xl/drawings/drawing1.xml",
            "xl/media/image1.png"
        ]
    );
    assert!(!parts(&gone).contains_key("xl/media/image1.png"));
    assert!(!part(&gone, "xl/drawings/_rels/drawing1.xml.rels").contains("image"));
    // A chart: its part and content type.
    let gone = apply(
        &gone,
        &ops(r#"{"op":"object","name":"Chart 1","delete":true}"#),
    )
    .unwrap();
    assert!(!parts(&gone).contains_key("xl/charts/chart1.xml"));
    assert!(!part(&gone, "[Content_Types].xml").contains("chart1"));
    // (The drawing's relationships go with the last of them.)
    assert!(
        parts(&normalized(&gone))
            .get("xl/drawings/_rels/drawing1.xml.rels")
            .is_none_or(|rels| !String::from_utf8_lossy(rels).contains("chart"))
    );
    let names: Vec<String> = objects(&gone, 0).into_iter().map(|o| o.1).collect();
    assert_eq!(names, ["正方形/長方形 2", ""]);
    assert_eq!(cell(&gone, "Data", "D6", Read::Formula), "=SUM(D2:D5)");

    assert!(
        apply(
            &gone,
            &ops(r#"{"op":"object","name":"なし","delete":true}"#)
        )
        .unwrap_err()
        .contains("なし")
    );
    assert!(
        parse_ops(&json!({"op":"object","name":"x"}), Some("Data"))
            .unwrap_err()
            .contains("delete")
    );
}

#[test]
fn objects_filled_lined_turned_and_reordered() {
    let png = crate::view::drawing::base64(PNG);
    let out = edit(&format!(
        r#"[{{"op":"shape","at":"A12","width":50,"height":30}},{{"op":"shape","shape":"line","at":"D12","width":40}},{{"op":"picture","at":"F12","data":"{png}"}}]"#
    ));
    let shape = |bytes: &[u8], name: &str| -> Xml {
        let doc = part(bytes, "xl/drawings/drawing1.xml");
        let at = doc.find(&format!("name=\"{name}\"")).unwrap();
        let start = doc[..at].rfind("<xdr:twoCellAnchor").unwrap();
        let end = at + doc[at..].find("</xdr:twoCellAnchor>").unwrap();
        Xml(doc[start..end].to_string())
    };
    // Fill and line: in the shape's properties, in the schema's order (after the geometry; the
    // line after the fill), over what the shape's style gives.
    let styled = apply(
        &out,
        &ops(r##"{"op":"object","name":"正方形/長方形 2","fill":"#ff0000","line":"#00ff00","lineWidth":2.25}"##),
    )
    .unwrap();
    assert_eq!(changed(&out, &styled), ["xl/drawings/drawing1.xml"]);
    assert!(shape(&styled, "正方形/長方形 2").contains(r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln w="28575"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln></xdr:spPr>"#), "{}", shape(&styled, "正方形/長方形 2"));
    // Again: replaced, not added; no fill, no line.
    let none = apply(
        &styled,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","fill":null,"line":null}"#),
    )
    .unwrap();
    assert!(
        shape(&none, "正方形/長方形 2")
            .contains(r#"</a:prstGeom><a:noFill/><a:ln w="28575"><a:noFill/></a:ln></xdr:spPr>"#),
        "{}",
        shape(&none, "正方形/長方形 2")
    );
    // The text box: the vertical alignment, the wrapping, the margins (a shape without text
    // gets an empty text body), then its text keeps them.
    let boxed = apply(
        &out,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","textAnchor":"b","textWrap":false,"inset":{"left":0,"bottom":9}}"#),
    )
    .unwrap();
    let sp = shape(&boxed, "正方形/長方形 2");
    let pr = &sp[sp.find("<a:bodyPr").unwrap()..];
    let pr = &pr[..pr.find("/>").unwrap()];
    for want in [
        r#"anchor="b""#,
        r#"wrap="none""#,
        r#"lIns="0""#,
        r#"bIns="114300""#,
    ] {
        assert!(pr.contains(want), "{want}: {sp}");
    }
    let texted = apply(
        &boxed,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","text":"文字","textAnchor":"ctr"}"#),
    )
    .unwrap();
    let sp = shape(&texted, "正方形/長方形 2");
    assert!(
        sp.contains("文字") && sp.contains(r#"anchor="ctr""#) && sp.contains(r#"wrap="none""#),
        "{sp}"
    );
    let shown = view(&texted);
    let tb = &shown["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["name"] == "正方形/長方形 2")
        .unwrap()["textBox"];
    assert_eq!(
        (
            tb["anchor"].as_str(),
            tb["wrap"].as_bool(),
            tb["inset"][0].as_f64(),
            tb["inset"][3].as_f64()
        ),
        (Some("ctr"), Some(false), Some(0.0), Some(9.0))
    );
    // テキストを図形からはみ出して表示する and テキストに合わせて図形のサイズを調整する, as Excel
    // writes them; the view and the stand-in read them back.
    let drawn = |bytes: &[u8]| view(bytes)["sheets"][0]["objects"].clone();
    let of = |list: &Json| {
        list.as_array()
            .unwrap()
            .iter()
            .find(|o| o["name"] == "正方形/長方形 2")
            .unwrap()
            .clone()
    };
    assert_eq!(of(&drawn(&texted))["textBox"]["overflow"], json!(false));
    let out_fit = apply(
        &texted,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","textOverflow":true,"textAutoFit":true}"#),
    )
    .unwrap();
    let sp = shape(&out_fit, "正方形/長方形 2");
    assert!(
        sp.contains(r#"vertOverflow="overflow""#)
            && sp.contains(r#"horzOverflow="overflow""#)
            && sp.contains("<a:spAutoFit/></a:bodyPr>"),
        "{sp}"
    );
    let tb = of(&drawn(&out_fit))["textBox"].clone();
    assert_eq!(
        (tb["overflow"].clone(), tb["autoFit"].clone()),
        (json!(true), json!(true))
    );
    let clipped = apply(
        &out_fit,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","vertOverflow":"ellipsis","horzOverflow":"clip","textAutoFit":false}"#),
    )
    .unwrap();
    let sp = shape(&clipped, "正方形/長方形 2");
    assert!(
        sp.contains(r#"vertOverflow="ellipsis""#)
            && sp.contains(r#"horzOverflow="clip""#)
            && !sp.contains("AutoFit")
            && !sp.contains("autoFit"),
        "{sp}"
    );
    let wide: Json =
        serde_json::from_str(r#"{"op":"object","name":"正方形/長方形 2","vertOverflow":"wide"}"#)
            .unwrap();
    assert!(
        parse_ops(&wide, Some("Data"))
            .unwrap_err()
            .contains("vertOverflow")
    );
    assert!(
        apply(
            &out,
            &ops(r#"{"op":"object","name":"直線コネクタ 3","textAnchor":"t"}"#)
        )
        .unwrap_err()
        .contains("テキスト ボックス")
    );
    // 効果: 影, 光彩, 反射 in an effect list after the fill and the line, in the schema's order;
    // the values not given as Excel's first preset; the view gives them back.
    let fx = apply(
        &out,
        &ops(r##"{"op":"object","name":"正方形/長方形 2","reflection":{"size":55},"shadow":{"angle":225,"distance":0,"transparency":80,"blur":6},"glow":{"color":"#FF0000","size":8}}"##),
    )
    .unwrap();
    let sp = shape(&fx, "正方形/長方形 2");
    let lst = &sp[sp.find("<a:effectLst>").expect(&sp)..];
    let lst = &lst[..lst.find("</a:effectLst>").unwrap()];
    assert!(sp.find("<a:effectLst>") > sp.find("</a:prstGeom>"), "{sp}");
    assert!(
        lst.contains(r#"<a:glow rad="101600"><a:srgbClr val="FF0000"><a:alpha val="40000"/></a:srgbClr></a:glow><a:outerShdw blurRad="76200" dist="0" dir="13500000" algn="tl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="20000"/></a:prstClr></a:outerShdw><a:reflection "#),
        "{lst}"
    );
    assert!(lst.contains(r#"endPos="55000""#), "{lst}");
    let shown = view(&fx);
    let paint = &shown["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["name"] == "正方形/長方形 2")
        .unwrap()["paint"];
    assert_eq!(
        (
            paint["shadow"]["angle"].as_f64(),
            paint["shadow"]["transparency"].as_f64(),
            paint["shadow"]["blur"].as_f64(),
            paint["glow"]["color"].as_str(),
            paint["glow"]["size"].as_f64(),
            paint["reflection"]["size"].as_f64(),
            paint["reflection"]["transparency"].as_f64(),
        ),
        (
            Some(225.0),
            Some(80.0),
            Some(6.0),
            Some("#FF0000"),
            Some(8.0),
            Some(55.0),
            Some(48.0)
        )
    );
    // A value changed keeps the others (the color, its alpha by the transparency); null takes
    // an effect away, the list kept (as none, over the style's).
    let less = apply(
        &fx,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","glow":{"transparency":0},"shadow":null,"reflection":null}"#),
    )
    .unwrap();
    let sp = shape(&less, "正方形/長方形 2");
    assert!(
        sp.contains(r#"<a:effectLst><a:glow rad="101600"><a:srgbClr val="FF0000"></a:srgbClr></a:glow></a:effectLst>"#),
        "{sp}"
    );
    let none = apply(
        &less,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","glow":null}"#),
    )
    .unwrap();
    assert!(shape(&none, "正方形/長方形 2").contains("<a:effectLst></a:effectLst>"));
    assert!(
        view(&none)["sheets"][0]["objects"]
            .as_array()
            .unwrap()
            .iter()
            .all(|o| o["paint"]["glow"].is_null())
    );
    for bad in [
        r#"{"op":"object","name":"正方形/長方形 2","glow":{"angle":3}}"#,
        r#"{"op":"object","name":"正方形/長方形 2","shadow":{"transparency":120}}"#,
        r##"{"op":"object","name":"正方形/長方形 2","reflection":{"color":"#000000"}}"##,
    ] {
        assert!(
            parse_ops(&serde_json::from_str(bad).unwrap(), None).is_err(),
            "{bad}"
        );
    }

    // 塗りつぶし (グラデーション), 実線/点線, ぼかし, 3-D 書式 (面取り) and the font of its text;
    // the view gives them back and draws them (an SVG gradient, a filter).
    let styled = apply(
        &out,
        &ops(r##"{"op":"object","name":"正方形/長方形 2","gradient":{"stops":[[0,"#FFFFFF"],[100,"#4472C4"]],"angle":90},"lineDash":"sysDash","softEdge":5,"bevel":{"type":"angle","width":4,"height":3},"font":{"name":"Meiryo","size":14,"bold":true,"underline":true,"color":"#C00000"}}"##),
    )
    .unwrap();
    let sp = shape(&styled, "正方形/長方形 2");
    for want in [
        r#"<a:gs pos="100000"><a:srgbClr val="4472C4"></a:srgbClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"></a:lin>"#,
        r#"<a:prstDash val="sysDash"></a:prstDash>"#,
        r#"<a:softEdge rad="63500"></a:softEdge>"#,
        r#"<a:bevelT w="50800" h="38100" prst="angle"></a:bevelT>"#,
        r#"<a:solidFill><a:srgbClr val="C00000"></a:srgbClr></a:solidFill><a:latin typeface="Meiryo"></a:latin>"#,
    ] {
        assert!(sp.contains(want), "{want}: {sp}");
    }
    let shown = view(&styled);
    let obj = shown["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["name"] == "正方形/長方形 2")
        .unwrap();
    let paint = &obj["paint"];
    assert_eq!(
        paint["gradient"]["stops"],
        json!([[0.0, "#FFFFFF"], [100.0, "#4472C4"]])
    );
    assert_eq!(paint["gradient"]["angle"], json!(90.0));
    assert_eq!(paint["dash"], "sysDash");
    assert_eq!(paint["softEdge"], json!(5.0));
    assert_eq!(
        paint["bevel"],
        json!({"type": "angle", "width": 4.0, "height": 3.0})
    );
    assert_eq!(
        paint["font"],
        json!({"name": "Meiryo", "size": 14.0, "bold": true, "italic": false, "underline": true, "color": "#C00000"})
    );
    let html = obj["html"].as_str().unwrap_or_default();
    assert!(
        html.contains("<linearGradient")
            && html.contains("<feDiffuseLighting")
            && html.contains("<feMorphology"),
        "{html}"
    );
    // Taken away: none of the soft edge, the bevel and its scene.
    let plain = apply(
        &styled,
        &ops(r##"{"op":"object","name":"正方形/長方形 2","softEdge":null,"bevel":null,"gradient":{"stops":[[0,"#FFFFFF"],[100,"#000000"]],"path":"circle"}}"##),
    )
    .unwrap();
    let sp = shape(&plain, "正方形/長方形 2");
    assert!(
        !sp.contains("softEdge") && !sp.contains("bevelT") && !sp.contains("scene3d"),
        "{sp}"
    );
    assert!(sp.contains(r#"<a:path path="circle">"#), "{sp}");
    for bad in [
        r##"{"op":"object","name":"正方形/長方形 2","gradient":{"stops":[[0,"#FFFFFF"]]}}"##,
        r##"{"op":"object","name":"正方形/長方形 2","gradient":{"stops":[[0,"#FFFFFF"],[120,"#000000"]]}}"##,
        r#"{"op":"object","name":"正方形/長方形 2","lineDash":"wavy"}"#,
        r#"{"op":"object","name":"正方形/長方形 2","softEdge":-1}"#,
        r#"{"op":"object","name":"正方形/長方形 2","bevel":{"type":"round"}}"#,
        r#"{"op":"object","name":"正方形/長方形 2","font":{"color":"red"}}"#,
    ] {
        assert!(
            parse_ops(&serde_json::from_str(bad).unwrap(), None).is_err(),
            "{bad}"
        );
    }
    assert!(
        apply(
            &out,
            &ops(r#"{"op":"object","name":"正方形/長方形 2","font":{"strike":true}}"#)
        )
        .unwrap_err()
        .contains("コントロールではない")
    );

    // プロパティ: オブジェクトの位置関係 (the anchor's editAs), オブジェクトを印刷する and
    // ロック (its client data), テキストをロックする (the shape); back to the defaults, the
    // attributes go.
    let set = apply(
        &out,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","placement":"absolute","print":false,"locked":false,"lockText":false}"#),
    )
    .unwrap();
    let sp = shape(&set, "正方形/長方形 2");
    for want in [
        r#"<xdr:twoCellAnchor editAs="absolute">"#,
        r#"fLocksText="0""#,
        r#"fPrintsWithSheet="0""#,
        r#"fLocksWithSheet="0""#,
    ] {
        assert!(sp.contains(want), "{want}: {sp}");
    }
    let props = |bytes: &[u8]| {
        view(bytes)["sheets"][0]["objects"]
            .as_array()
            .unwrap()
            .iter()
            .find(|o| o["name"] == "正方形/長方形 2")
            .unwrap()["props"]
            .clone()
    };
    assert_eq!(
        props(&set),
        json!({"placement": "absolute", "print": false, "locked": false, "lockText": false})
    );
    let back = apply(
        &set,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","placement":"twoCell","print":true,"locked":true,"lockText":true}"#),
    )
    .unwrap();
    let sp = shape(&back, "正方形/長方形 2");
    assert!(
        sp.starts_with("<xdr:twoCellAnchor>")
            && !sp.contains("fLocksText")
            && !sp.contains("fPrintsWithSheet")
            && !sp.contains("fLocksWithSheet"),
        "{sp}"
    );
    assert!(
        apply(
            &out,
            &ops(r#"{"op":"object","name":"直線コネクタ 3","lockText":false}"#)
        )
        .unwrap_err()
        .contains("テキストのロック")
    );
    // Rows and columns sized: an object that does not move with the cells stays where it was
    // (its from goes up as row 1 grows); one that moves but does not size keeps its size (its
    // to goes on into column B as column A narrows); one that does both stretches.
    let marker = |bytes: &[u8], tag: &str, what: &str| -> u32 {
        let sp = shape(bytes, "正方形/長方形 2");
        let m = &sp[sp.find(&format!("<xdr:{tag}>")).unwrap()..];
        let v = &m[m.find(&format!("<xdr:{what}>")).unwrap() + what.len() + 6..];
        v[..v.find('<').unwrap()].parse().unwrap()
    };
    assert_eq!(marker(&set, "from", "row"), 11);
    let taller = apply(&set, &ops(r#"{"op":"size","range":"1:1","px":120}"#)).unwrap();
    assert!(
        marker(&taller, "from", "row") < 11,
        "{}",
        shape(&taller, "正方形/長方形 2")
    );
    let one = apply(
        &out,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","placement":"oneCell"}"#),
    )
    .unwrap();
    assert_eq!(marker(&one, "to", "col"), 0);
    let narrow = apply(&one, &ops(r#"{"op":"size","range":"A:A","px":20}"#)).unwrap();
    assert_eq!(marker(&narrow, "from", "row"), 11);
    assert!(
        marker(&narrow, "to", "col") >= 1,
        "{}",
        shape(&narrow, "正方形/長方形 2")
    );
    let stretched = apply(&out, &ops(r#"{"op":"size","range":"A:A","px":20}"#)).unwrap();
    assert_eq!(marker(&stretched, "to", "col"), 0);
    // Rows and columns inserted before it: an object that moves but does not size moves on by
    // as many, its size as it was. (Its box was read from the markers the insertion had already
    // moved, with the sizes from before it: over rows of other heights it came out taller.)
    let tall = apply(&one, &ops(r#"{"op":"size","range":"12:13","px":10}"#)).unwrap();
    assert!(marker(&tall, "to", "row") > marker(&tall, "from", "row") + 1);
    let at = |bytes: &[u8]| {
        ["row", "rowOff", "col", "colOff"]
            .map(|w| (marker(bytes, "from", w), marker(bytes, "to", w)))
    };
    let [row, row_off, col, col_off] = at(&tall);
    let below = apply(&tall, &ops(r#"{"op":"insert","range":"1:2"}"#)).unwrap();
    assert_eq!(
        at(&below),
        [(row.0 + 2, row.1 + 2), row_off, col, col_off],
        "{}",
        shape(&below, "正方形/長方形 2")
    );
    let right = apply(&tall, &ops(r#"{"op":"insert","range":"A:A"}"#)).unwrap();
    assert_eq!(
        at(&right),
        [row, row_off, (col.0 + 1, col.1 + 1), col_off],
        "{}",
        shape(&right, "正方形/長方形 2")
    );

    // The shapes of Excel's gallery past those of `Shapes.AddShape`, and its connectors.
    let more = edit(
        r#"[{"op":"shape","shape":"snip1Rect","at":"A20"},{"op":"shape","shape":"elbowDoubleArrow","at":"C20","width":40,"height":30}]"#,
    );
    assert!(
        shape(&more, "四角形: 1 つの角を切り取る 2").contains(r#"<a:prstGeom prst="snip1Rect">"#)
    );
    let elbow = shape(&more, "コネクタ: カギ線 3");
    assert!(
        elbow.contains("<xdr:cxnSp") && elbow.contains(r#"<a:prstGeom prst="bentConnector3">"#),
        "{elbow}"
    );
    assert!(
        elbow.contains(r#"<a:headEnd type="triangle"/><a:tailEnd type="triangle"/>"#),
        "{elbow}"
    );

    // 曲線・フリーフォーム・フリーハンド (a path through the points drawn) and 縦書きテキスト ボックス.
    let free = edit(
        r#"[{"op":"shape","shape":"freeform","at":"A20","points":[[0,30],[20,0],[40,30]],"closed":true},{"op":"shape","shape":"freeform","at":"C20","points":[[0,0],[10,20],[30,5]],"smooth":true},{"op":"shape","shape":"verticalTextBox","at":"E20","text":"縦"}]"#,
    );
    let closed = shape(&free, "フリーフォーム: 図形 2");
    assert!(
        closed.contains("<a:custGeom>") && closed.contains("<a:close/>"),
        "{closed}"
    );
    let curve = shape(&free, "フリーフォーム: 図形 3");
    assert!(
        curve.contains("<a:cubicBezTo>") && curve.contains("<a:noFill/>"),
        "{curve}"
    );
    assert!(shape(&free, "テキスト ボックス 4").contains(r#"vert="eaVert""#));
    // 頂点の編集: the page gets the paths of a freeform (none for the text box); its points
    // moved, the box with them.
    let listed = view(&free)["sheets"][0]["objects"].clone();
    let of = |name: &str| {
        listed
            .as_array()
            .unwrap()
            .iter()
            .find(|o| o["name"] == json!(name))
            .unwrap()
            .clone()
    };
    let path = &of("フリーフォーム: 図形 3")["freeform"][0];
    assert_eq!(path["c"][0], json!(["M", 0.0, 0.0]), "{path}");
    assert_eq!(path["c"][1][0], json!("C"), "{path}");
    assert_eq!(path["stroke"], json!(true), "{path}");
    assert!(of("テキスト ボックス 4").get("freeform").is_none());
    let moved = apply(
        &free,
        &ops(r#"{"op":"object","name":"フリーフォーム: 図形 2","at":"A20","width":50,"height":40,"paths":[{"w":50,"h":40,"c":[["M",0,40],["L",25,0],["C",30,10,40,20,50,40],["Z"]]}]}"#),
    )
    .unwrap();
    let edited = shape(&moved, "フリーフォーム: 図形 2");
    assert!(
        edited.contains(r#"<a:path w="476250" h="381000"><a:moveTo><a:pt x="0" y="381000"/></a:moveTo><a:lnTo><a:pt x="238125" y="0"/></a:lnTo><a:cubicBezTo><a:pt x="285750" y="95250"/><a:pt x="381000" y="190500"/><a:pt x="476250" y="381000"/></a:cubicBezTo><a:close/></a:path>"#),
        "{edited}"
    );
    // Not a freeform, too many paths, not one beginning with a move: refused.
    let refused = |name: &str, paths: &str| {
        apply(
            &free,
            &ops(&format!(
                r#"{{"op":"object","name":"{name}","paths":{paths}}}"#
            )),
        )
        .unwrap_err()
    };
    let one = r#"[{"w":10,"h":10,"c":[["M",0,0],["L",10,10]]}]"#;
    assert!(refused("テキスト ボックス 4", one).contains("フリーフォーム"));
    let two = r#"[{"w":10,"h":10,"c":[["M",0,0]]},{"w":10,"h":10,"c":[["M",0,0]]}]"#;
    assert!(refused("フリーフォーム: 図形 2", two).contains("paths"));
    for wrong in [
        r#"[{"w":10,"h":10,"c":[["L",0,0]]}]"#,
        r#"[{"w":10,"h":10,"c":[["C",0,0]]}]"#,
        "[]",
        r#"{"w":1}"#,
    ] {
        assert!(parse_ops(&json!({"op":"object","name":"x","paths":serde_json::from_str::<serde_json::Value>(wrong).unwrap()}), Some("Data")).is_err(), "{wrong}");
    }
    assert!(
        parse_ops(
            &json!({"op":"shape","shape":"freeform","at":"A1","points":[[0,0]]}),
            Some("Data")
        )
        .unwrap_err()
        .contains("points")
    );
    // A pen drawing (ドラッグでハンドルを出した曲線): its paths come with the points, and are kept.
    let pen = edit(
        r#"{"op":"shape","shape":"freeform","at":"A20","points":[[0,0],[40,0]],"paths":[{"w":40,"h":30,"c":[["M",0,0],["C",10,30,30,30,40,0]]}]}"#,
    );
    let drawn = shape(&pen, "フリーフォーム: 図形 2");
    assert!(
        drawn.contains(r#"<a:path w="381000" h="285750"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:cubicBezTo><a:pt x="95250" y="285750"/><a:pt x="285750" y="285750"/><a:pt x="381000" y="0"/></a:cubicBezTo></a:path>"#),
        "{drawn}"
    );
    assert!(drawn.contains("<a:noFill/>"), "{drawn}");
    assert!(
        parse_ops(
            &json!({"op":"shape","shape":"freeform","at":"A1","points":[[0,0],[1,1]],"paths":[{"w":1,"h":1,"c":[["L",0,0]]}]}),
            Some("Data")
        )
        .is_err()
    );

    // The width alone keeps the line's color; the arrow's head stays.
    let arrow = edit(r#"{"op":"shape","shape":"arrow","at":"A20","width":40}"#);
    let wide = apply(
        &arrow,
        &ops(r#"{"op":"object","name":"直線矢印コネクタ 2","lineWidth":3}"#),
    )
    .unwrap();
    assert!(
        shape(&wide, "直線矢印コネクタ 2")
            .contains(r#"<a:ln w="38100"><a:tailEnd type="triangle"/></a:ln>"#)
    );
    let red = apply(
        &wide,
        &ops(r##"{"op":"object","name":"直線矢印コネクタ 2","line":"#C00000"}"##),
    )
    .unwrap();
    assert!(shape(&red, "直線矢印コネクタ 2").contains(r#"<a:ln w="38100"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>"#));
    // A picture gets a frame.
    let framed = apply(
        &out,
        &ops(r##"{"op":"object","name":"図 4","line":"#000000"}"##),
    )
    .unwrap();
    assert!(shape(&framed, "図 4").contains(r#"</a:prstGeom><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr>"#));

    // Rotation and flips: the transform's attributes; 0 and false take them away.
    let turned = apply(
        &styled,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","rotation":-30,"flipH":true}"#),
    )
    .unwrap();
    assert!(
        shape(&turned, "正方形/長方形 2").contains(r#"<a:xfrm rot="19800000" flipH="1">"#),
        "{}",
        shape(&turned, "正方形/長方形 2")
    );
    let shown = &view(&turned)["sheets"][0]["objects"][1];
    assert_eq!(
        (
            shown["rot"].clone(),
            shown["flipH"].clone(),
            shown["el"].clone()
        ),
        (json!(330.0), json!(true), json!("sp"))
    );
    assert!(shown["html"].as_str().unwrap().contains("rotate(330deg)"));
    let back = apply(
        &turned,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","rotation":360,"flipH":false}"#),
    )
    .unwrap();
    assert!(shape(&back, "正方形/長方形 2").contains("<a:xfrm><a:off"));
    // Turned sideways, its anchor is its box turned a quarter around its center (Excel's); its
    // transform keeps the box. Moved so, the anchor stays turned; turned back, it is the box.
    let side = apply(
        &out,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","rotation":90}"#),
    )
    .unwrap();
    let doc = shape(&side, "正方形/長方形 2");
    // (The box 50 × 30 at 0, 222: the anchor 30 × 50 at 10, 212. The rows as Japanese Excel 2021
    // shows them, in ＭＳ Ｐゴシック: row 11 at 204, row 14 at 258.)
    assert!(doc.contains(r#"<xdr:from><xdr:col>0</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>76200</xdr:rowOff></xdr:from><xdr:to><xdr:col>0</xdr:col><xdr:colOff>381000</xdr:colOff><xdr:row>13</xdr:row><xdr:rowOff>38100</xdr:rowOff></xdr:to>"#), "{doc}");
    assert!(
        doc.contains(
            r#"<a:xfrm rot="5400000"><a:off x="0" y="2114550"/><a:ext cx="476250" cy="285750"/>"#
        ),
        "{doc}"
    );
    let moved = apply(
        &side,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","at":"B15"}"#),
    )
    .unwrap();
    let doc = shape(&moved, "正方形/長方形 2");
    assert!(doc.contains(r#"<a:ext cx="476250" cy="285750"/>"#), "{doc}");
    let o = objects(&moved, 0)
        .into_iter()
        .find(|o| o.1 == "正方形/長方形 2")
        .unwrap();
    // (B15 is at 118, 276: the anchor from 128, 266 to 158, 316.)
    assert_eq!(
        (o.2, o.3),
        (json!([1, 10.0, 13, 8.0]), json!([1, 40.0, 16, 4.0]))
    );
    let back = apply(
        &side,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","rotation":180}"#),
    )
    .unwrap();
    assert_eq!(
        shape(&back, "正方形/長方形 2").split("<xdr:sp ").next(),
        shape(&out, "正方形/長方形 2").split("<xdr:sp ").next()
    );

    // Moved and turned in one edit.
    let both = apply(
        &out,
        &ops(r#"{"op":"object","name":"正方形/長方形 2","at":"B15","rotation":90}"#),
    )
    .unwrap();
    let doc = shape(&both, "正方形/長方形 2");
    assert!(
        doc.contains(r#"<xdr:from><xdr:col>1</xdr:col>"#)
            && doc.contains(r#"<a:xfrm rot="5400000">"#),
        "{doc}"
    );

    // The order: the drawing's order is the order they lie over one another.
    let names = |bytes: &[u8]| -> Vec<String> {
        objects(bytes, 0)
            .into_iter()
            .map(|o| o.1)
            .filter(|n| !n.is_empty())
            .collect()
    };
    assert_eq!(
        names(&out),
        ["Chart 1", "正方形/長方形 2", "直線コネクタ 3", "図 4"]
    );
    let order = |name: &str, how: &str| {
        names(
            &apply(
                &out,
                &ops(&format!(
                    r#"{{"op":"object","name":"{name}","order":"{how}"}}"#
                )),
            )
            .unwrap(),
        )
    };
    assert_eq!(
        order("正方形/長方形 2", "front"),
        ["Chart 1", "直線コネクタ 3", "図 4", "正方形/長方形 2"]
    );
    assert_eq!(
        order("正方形/長方形 2", "forward"),
        ["Chart 1", "直線コネクタ 3", "正方形/長方形 2", "図 4"]
    );
    assert_eq!(
        order("正方形/長方形 2", "backward"),
        ["正方形/長方形 2", "Chart 1", "直線コネクタ 3", "図 4"]
    );
    assert_eq!(
        order("図 4", "back"),
        ["図 4", "Chart 1", "正方形/長方形 2", "直線コネクタ 3"]
    );
    // Already in front: nothing to write.
    assert_eq!(
        apply(
            &out,
            &ops(r#"{"op":"object","name":"図 4","order":"front"}"#)
        )
        .unwrap(),
        out
    );
    // Styled and put in front at once.
    let front = apply(
        &out,
        &ops(r##"{"op":"object","name":"正方形/長方形 2","fill":"#123456","order":"front"}"##),
    )
    .unwrap();
    assert_eq!(names(&front).last().unwrap(), "正方形/長方形 2");
    assert!(shape(&front, "正方形/長方形 2").contains("123456"));

    // Refused: a fill of a line, the format of a chart; colors and orders not so written.
    let no = |json: &str| apply(&out, &ops(json)).unwrap_err();
    assert!(no(r##"{"op":"object","name":"直線コネクタ 3","fill":"#FF0000"}"##).contains("線"));
    assert!(no(r#"{"op":"object","name":"Chart 1","rotation":10}"#).contains("グラフ"));
    // (A chart is moved and put elsewhere in the order.)
    assert_eq!(order("Chart 1", "front").last().unwrap(), "Chart 1");
    for bad in [
        json!({"op":"object","name":"x","fill":"red"}),
        json!({"op":"object","name":"x","order":"top"}),
        json!({"op":"object","name":"x","lineWidth":-1}),
        json!({"op":"object","name":"x","textAnchor":"middle"}),
        json!({"op":"object","name":"x","inset":{"center":1}}),
    ] {
        assert!(parse_ops(&bad, Some("Data")).is_err(), "{bad}");
    }
    // The file reads back.
    let mut book = Book::open_bytes(&front).unwrap();
    assert!(book.sheet_summary(0).is_ok());
}

/// The controls the grid draws on a sheet: (name, shape number, from, to).
fn controls_of(bytes: &[u8], sheet: usize) -> Vec<(String, u64, Json, Json)> {
    view(bytes)["sheets"][sheet]["objects"]
        .as_array()
        .cloned()
        .unwrap_or_default()
        .into_iter()
        .filter(|o| o["kind"] == json!("control"))
        .map(|o| {
            (
                o["name"].as_str().unwrap_or("").to_string(),
                o["shapeId"].as_u64().unwrap_or(0),
                o["from"].clone(),
                o["to"].clone(),
            )
        })
        .collect()
}

/// A part with the ids of its relationships left out (`r:id="rId"`): the writer numbers them.
fn rids(xml: &str) -> String {
    let mut out = String::new();
    let mut rest = xml;
    while let Some(at) = rest.find(r#"r:id="rId"#) {
        let (head, tail) = rest.split_at(at + r#"r:id="rId"#.len());
        out.push_str(head);
        rest = tail.trim_start_matches(|c: char| c.is_ascii_digit());
    }
    out.push_str(rest);
    out
}

#[test]
fn form_controls_in_vml_put_moved_and_deleted() {
    // A sheet whose controls are in VML alone (XlsxWriter's button, as Excel 2007 writes them):
    // its controls are written as Excel 2010 and later save them, as Excel 2021 does whenever it
    // saves the sheet, and so is the new one, after its shapes.
    let out = edit(
        r#"{"op":"control","control":"checkBox","at":"H18","width":100,"height":22,"link":"$I$18","checked":true,"text":"済み"}"#,
    );
    // (The linked cell gets the state, as Excel writes it.)
    assert_eq!(
        changed(BOOK, &out),
        [
            "[Content_Types].xml",
            "xl/ctrlProps/ctrlProp1.xml",
            "xl/ctrlProps/ctrlProp2.xml",
            "xl/drawings/drawing1.xml",
            "xl/drawings/vmlDrawing1.vml",
            "xl/worksheets/_rels/sheet1.xml.rels",
            "xl/worksheets/sheet1.xml"
        ]
    );
    assert_eq!(cell(&out, "Data", "I18", Read::Value), "true");
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(vml.ends_with(r#"<x:ClientData ObjectType="Checkbox"><x:Anchor>7, 0, 17, 0, 8, 28, 18, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine><x:TextVAlign>Center</x:TextVAlign><x:FmlaLink>$I$18</x:FmlaLink><x:Checked>1</x:Checked><x:NoThreeD/></x:ClientData></v:shape></xml>"#), "{vml}");
    assert!(vml.contains(r##"<v:shape id="_x0000_s1027" type="#_x0000_t201" style="position:absolute;z-index:3;mso-wrap-style:tight;margin-left:435pt;margin-top:247.5pt;width:75pt;height:16.5pt""##), "{vml}");
    assert!(vml.contains(">済み</font>"));
    assert_eq!(vml.matches("id=\"_x0000_t201\"").count(), 1);
    // XlsxWriter's button: named as Excel names it then, its macro and settings kept.
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"name="Button 1"><controlPr defaultSize="0" print="0" autoFill="0" autoPict="0" macro="[0]!say_hello"><anchor moveWithCells="1" sizeWithCells="1""#), "{sheet}");
    assert!(
        rids(&sheet).contains(r#"<control shapeId="1027" r:id="rId" name="チェック 3">"#),
        "{sheet}"
    );
    let props = part(&out, "xl/ctrlProps/ctrlProp1.xml");
    assert!(
        props.contains(
            r#"objectType="Button" lockText="1" textHAlign="center" textVAlign="center"/>"#
        ),
        "{props}"
    );
    let drawing = part(&out, "xl/drawings/drawing1.xml");
    assert!(
        drawing.contains(r#"name="Button 1" hidden="1">"#)
            && drawing.contains(r#"<a14:compatExt spid="_x0000_s1025"/>"#),
        "{drawing}"
    );
    let drawn = controls_of(&out, 0);
    assert_eq!(
        drawn
            .iter()
            .map(|c| (c.0.as_str(), c.1))
            .collect::<Vec<_>>(),
        [("Button 1", 1025), ("チェック 3", 1027)]
    );
    assert_eq!(
        (drawn[1].2.clone(), drawn[1].3.clone()),
        (json!([7, 0.0, 17, 0.0]), json!([8, 28.0, 18, 4.0]))
    );

    // A sheet without VML gets a drawing of its own, numbered in a block no other has; without
    // controls in VML alone, the control is written as Excel 2010 and later save it (named).
    let out = edit(
        r#"{"op":"control","sheet":"Summary","control":"button","at":"C2","macro":"Module1.run"}"#,
    );
    assert_eq!(
        changed(BOOK, &out),
        [
            "[Content_Types].xml",
            "xl/ctrlProps/ctrlProp1.xml",
            "xl/drawings/drawing2.xml",
            "xl/drawings/vmlDrawing2.vml",
            "xl/worksheets/_rels/sheet2.xml.rels",
            "xl/worksheets/sheet2.xml"
        ]
    );
    let vml = part(&out, "xl/drawings/vmlDrawing2.vml");
    assert!(
        vml.contains(r#"<o:idmap v:ext="edit" data="2"/>"#) && vml.contains(r#"id="_x0000_s2049""#),
        "{vml}"
    );
    assert!(
        vml.contains("<x:FmlaMacro>[0]!Module1.run</x:FmlaMacro>")
            && vml.contains(">ボタン 1</font>")
    );
    let sheet2 = part(&out, SHEET2);
    assert!(
        rids(&sheet2).contains(r#"<legacyDrawing r:id="rId"/><controls>"#),
        "{sheet2}"
    );
    assert!(
        rids(&sheet2).contains(r#"<control shapeId="2049" r:id="rId" name="ボタン 1">"#),
        "{sheet2}"
    );
    assert_eq!(
        (
            controls_of(&out, 1)[0].0.as_str(),
            controls_of(&out, 1)[0].1
        ),
        ("ボタン 1", 2049)
    );

    // Moved: its VML anchor and style, and its places as Excel 2010 saves it; deleted: its
    // shape (the note's box stays).
    let moved = edit(r#"{"op":"object","shape":1025,"at":"B12","dx":4}"#);
    assert!(
        part(&moved, "xl/worksheets/sheet1.xml").contains(
            "<from><xdr:col>1</xdr:col><xdr:colOff>38100</xdr:colOff><xdr:row>11</xdr:row>"
        )
    );
    let vml = part(&moved, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("<x:Anchor>1, 4, 11, 0, 2, 20, 12, 10</x:Anchor>"),
        "{vml}"
    );
    assert!(
        vml.contains("margin-left:91.5pt;margin-top:166.5pt;width:66pt;height:21pt"),
        "{vml}"
    );
    let gone = edit(r#"{"op":"object","shape":1025,"delete":true}"#);
    let vml = part(&gone, "xl/drawings/vmlDrawing1.vml");
    assert!(!vml.contains("_x0000_s1025") && vml.contains("ObjectType=\"Note\""));
    assert!(controls_of(&gone, 0).is_empty());
    assert_eq!(cell(&gone, "Data", "D6", Read::Formula), "=SUM(D2:D5)");

    // Refused: a note's box, what a control does not have, kinds there are not.
    assert!(
        refused(r#"{"op":"object","shape":1026,"delete":true}"#)
            .contains("コントロール `_x0000_s1026` がありません")
    );
    assert!(
        refused(r##"{"op":"object","shape":1025,"fill":"#FF0000"}"##)
            .contains("塗りつぶし・線・回転などは変えられません")
    );
    assert!(refused(r#"{"op":"object","shape":1099,"delete":true}"#).contains("1099"));
    for bad in [
        json!({"op":"control","control":"slider","at":"A1"}),
        json!({"op":"control","control":"checkBox","at":"A1","link":"どこか"}),
        json!({"op":"control","control":"spinner","at":"A1","min":10,"max":5}),
        json!({"op":"control","control":"button","at":"A1","macro":"a b"}),
    ] {
        assert!(parse_ops(&bad, Some("Data")).is_err(), "{bad}");
    }
}

#[test]
fn form_controls_as_excel_2010_keeps_them() {
    // A sheet saved by Excel 2010 or later: `<controls>`, the properties, the mirrors.
    let sample = crate::view::tests::sample();
    let sheet1 = "xl/worksheets/sheet1.xml";
    let ed = |bytes: &[u8], json: &str| {
        apply(
            bytes,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap(),
        )
    };
    let out = ed(&sample, r#"{"op":"control","control":"listBox","at":"B2","width":80,"height":60,"items":"$K$18:$K$20","link":"$L$1"}"#).unwrap();
    assert_eq!(
        changed(&sample, &out),
        [
            "[Content_Types].xml",
            "xl/ctrlProps/ctrlProp4.xml",
            "xl/drawings/drawing1.xml",
            "xl/drawings/vmlDrawing1.vml",
            "xl/worksheets/_rels/sheet1.xml.rels",
            sheet1
        ]
    );
    assert_eq!(
        part(&out, "xl/ctrlProps/ctrlProp4.xml"),
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<formControlPr xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" objectType=\"List\" dx=\"16\" fmlaRange=\"$K$18:$K$20\" fmlaLink=\"$L$1\" noThreeD=\"1\" sel=\"0\"/>"
    );
    assert!(part(&out, "[Content_Types].xml").contains(r#"<Override PartName="/xl/ctrlProps/ctrlProp4.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/>"#));
    let doc = part(&out, sheet1);
    assert!(rids(&doc).contains(r#"<control shapeId="1029" r:id="rId" name="リスト 5"><controlPr defaultSize="0" autoFill="0" autoLine="0" autoPict="0"><anchor moveWithCells="1"><from><xdr:col>1</xdr:col>"#), "{doc}");
    assert!(rids(&doc).contains(r#"<mc:Fallback><control shapeId="1029" r:id="rId" name="リスト 5"/></mc:Fallback></mc:AlternateContent></controls>"#));
    assert!(part(&out, "xl/drawings/drawing1.xml").contains(r#"<xdr:cNvPr id="1029" name="リスト 5" hidden="1"><a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s1029"/>"#));
    assert!(
        part(&out, "xl/drawings/vmlDrawing1.vml").contains(r#"<x:ClientData ObjectType="List">"#)
    );
    let drawn = controls_of(&out, 0);
    let list = drawn.iter().find(|c| c.0 == "リスト 5").unwrap();
    assert_eq!((list.1, list.2.clone()), (1029, json!([1, 0.0, 1, 0.0])));

    // Moved by its name: its entry, its VML shape and its mirror.
    let moved = ed(&sample, r#"{"op":"object","name":"Button 1","at":"B3"}"#).unwrap();
    assert_eq!(
        changed(&sample, &moved),
        [
            "xl/drawings/drawing1.xml",
            "xl/drawings/vmlDrawing1.vml",
            sheet1
        ]
    );
    let doc = part(&moved, sheet1);
    assert!(doc.contains(r#"name="Button 1"><controlPr defaultSize="0" autoLine="0"><anchor moveWithCells="1"><from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>3</xdr:col>"#), "{doc}");
    assert!(
        part(&moved, "xl/drawings/vmlDrawing1.vml")
            .contains("<x:Anchor>1, 0, 2, 0, 3, 0, 4, 0</x:Anchor>")
    );
    let button = controls_of(&moved, 0)
        .into_iter()
        .find(|c| c.0 == "Button 1")
        .unwrap();
    assert_eq!(
        (button.2, button.3),
        (json!([1, 0.0, 2, 0.0]), json!([3, 0.0, 4, 0.0]))
    );

    // Deleted: its entry, its properties (the part, its relationship, its content type), its
    // VML shape; the others stay.
    let gone = ed(
        &sample,
        r#"{"op":"object","name":"Check Box 3","delete":true}"#,
    )
    .unwrap();
    assert!(!parts(&gone).contains_key("xl/ctrlProps/ctrlProp2.xml"));
    assert!(!part(&gone, "[Content_Types].xml").contains("ctrlProp2"));
    assert!(!part(&gone, "xl/worksheets/_rels/sheet1.xml.rels").contains("ctrlProp2"));
    assert!(!part(&gone, sheet1).contains("Check Box 3"));
    assert!(!part(&gone, "xl/drawings/vmlDrawing1.vml").contains("_x0000_s1027"));
    let names: Vec<String> = controls_of(&gone, 0).into_iter().map(|c| c.0).collect();
    assert!(
        !names.contains(&"Check Box 3".to_string()) && names.contains(&"List Box 4".to_string()),
        "{names:?}"
    );
    // With its mirror.
    let gone = ed(
        &sample,
        r#"{"op":"object","name":"Button 1","delete":true}"#,
    )
    .unwrap();
    assert!(!part(&gone, "xl/drawings/drawing1.xml").contains("_x0000_s1025"));
}

#[test]
fn form_controls_given_texts_links_and_values() {
    // XlsxWriter's button (in VML alone, written as Excel 2010 saves it first): its text, its
    // font kept.
    let out = edit(r#"{"op":"object","shape":1025,"text":"集計\n実行"}"#);
    assert_eq!(
        changed(BOOK, &out),
        [
            "[Content_Types].xml",
            "xl/ctrlProps/ctrlProp1.xml",
            "xl/drawings/drawing1.xml",
            "xl/drawings/vmlDrawing1.vml",
            "xl/worksheets/_rels/sheet1.xml.rels",
            "xl/worksheets/sheet1.xml"
        ]
    );
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(vml.contains(r##"<div style="text-align:center"><font face="Calibri" size="220" color="#000000">集計</font></div><div style="text-align:center"><font face="Calibri" size="220" color="#000000">実行</font></div></v:textbox>"##), "{vml}");
    let drawn = &view(&out)["sheets"][0]["objects"];
    let button = drawn
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["shapeId"] == json!(1025))
        .unwrap();
    assert_eq!(button["text"], json!("集計\n実行"));
    assert_eq!(button["form"]["type"], json!("Button"));

    // A check box linked and checked: its VML, and the cell it is linked to.
    let added = edit(r#"{"op":"control","control":"checkBox","at":"H18"}"#);
    let checked = apply(
        &added,
        &ops(r#"{"op":"object","shape":1027,"link":"$I$18","checked":true}"#),
    )
    .unwrap();
    let vml = part(&checked, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("<x:FmlaLink>$I$18</x:FmlaLink><x:Checked>1</x:Checked>"),
        "{vml}"
    );
    assert_eq!(cell(&checked, "Data", "I18", Read::Value), "true");
    let form = &view(&checked)["sheets"][0]["objects"][2]["form"];
    assert_eq!(
        (form["link"].clone(), form["checked"].clone()),
        (json!("$I$18"), json!(true))
    );
    // Unchecked and no longer linked.
    let off = apply(
        &checked,
        &ops(r#"{"op":"object","shape":1027,"checked":false,"link":null}"#),
    )
    .unwrap();
    let vml = part(&off, "xl/drawings/vmlDrawing1.vml");
    assert!(
        !vml.contains("<x:Checked>") && !vml.contains("$I$18"),
        "{vml}"
    );

    // A spin button: its range and value, the value in the cell.
    let spin = edit(r#"{"op":"control","control":"spinner","at":"F15","link":"Data!$G$15"}"#);
    let set = apply(
        &spin,
        &ops(r#"{"op":"object","shape":1027,"min":5,"max":50,"step":5,"value":20}"#),
    )
    .unwrap();
    let vml = part(&set, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("<x:Val>20</x:Val><x:Min>5</x:Min><x:Max>50</x:Max><x:Inc>5</x:Inc>"),
        "{vml}"
    );
    assert_eq!(cell(&set, "Data", "G15", Read::Value), "20");
    // A range that leaves the value out: the value comes into it.
    let narrowed = apply(&set, &ops(r#"{"op":"object","shape":1027,"max":10}"#)).unwrap();
    assert!(part(&narrowed, "xl/drawings/vmlDrawing1.vml").contains("<x:Val>10</x:Val>"));
    assert_eq!(cell(&narrowed, "Data", "G15", Read::Value), "10");

    // Refused: what a kind does not have, values out of their range, settings of a shape.
    let no = |bytes: &[u8], json: &str| apply(bytes, &ops(json)).unwrap_err();
    assert!(
        no(BOOK, r#"{"op":"object","shape":1025,"link":"$A$1"}"#)
            .contains("ボタンにはリンクするセルがありません")
    );
    assert!(no(&spin, r#"{"op":"object","shape":1027,"page":3}"#).contains("ページ"));
    assert!(
        no(
            &spin,
            r#"{"op":"object","shape":1027,"value":200,"max":100}"#
        )
        .contains("最大値")
    );
    assert!(no(&spin, r#"{"op":"object","shape":1027,"min":60,"max":50}"#).contains("最小値"));
    assert!(no(&spin, r#"{"op":"object","shape":1027,"text":"x"}"#).contains("文字"));
    assert!(
        no(BOOK, r#"{"op":"object","name":"Chart 1","link":"$A$1"}"#)
            .contains("フォーム コントロールではない")
    );
    assert!(
        parse_ops(
            &json!({"op":"object","shape":1025,"link":"どこ"}),
            Some("Data")
        )
        .is_err()
    );

    // As Excel 2010 keeps them: the properties too, and the text of the mirror.
    let sample = crate::view::tests::sample();
    let ed = |bytes: &[u8], json: &str| {
        apply(
            bytes,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap(),
        )
    };
    let out = ed(&sample, r#"[{"op":"object","name":"Check Box 3","checked":true},{"op":"object","name":"List Box 4","items":"$K$18:$K$19","link":"$L$1"},{"op":"object","name":"Button 1","text":"実行する"}]"#).unwrap();
    assert_eq!(
        part(&out, "xl/ctrlProps/ctrlProp2.xml"),
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<formControlPr xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" objectType=\"CheckBox\" fmlaLink=\"$K$17\" lockText=\"1\" noThreeD=\"1\" checked=\"Checked\"/>"
    );
    assert!(
        part(&out, "xl/ctrlProps/ctrlProp3.xml")
            .contains(r#"fmlaRange="$K$18:$K$19" noThreeD="1" sel="2" fmlaLink="$L$1""#)
    );
    assert_eq!(cell(&out, "Sheet1", "K17", Read::Value), "true");
    assert!(part(&out, "xl/drawings/drawing1.xml").contains("<a:t>実行する</a:t>"));
    assert!(part(&out, "xl/drawings/vmlDrawing1.vml").contains(">実行する</font>"));
    let drawn = view(&out)["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .clone();
    let list = drawn
        .iter()
        .find(|o| o["name"] == json!("List Box 4"))
        .unwrap();
    assert_eq!(
        (list["form"]["items"].clone(), list["form"]["link"].clone()),
        (json!("$K$18:$K$19"), json!("$L$1"))
    );
}

#[test]
fn a_note_goes_in_a_vml_drawing_with_line_breaks_without_ends() {
    // Excel 2007 and others write the line breaks of the controls' text without an end
    // (`<br>`). The note's box is added all the same (without it, Excel 2021 does not open
    // the workbook), and the rest is left as it is.
    let vml = raw_part(BOOK, "xl/drawings/vmlDrawing1.vml").replace(">実行<", ">実<br>行<");
    let book = with_parts(
        BOOK,
        &[("xl/drawings/vmlDrawing1.vml", Some(vml.into_bytes()))],
    );
    let out = apply(&book, &ops(r#"{"op":"note","at":"C2","text":"メモ"}"#)).unwrap();
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(vml.contains(">実<br/>行<"), "{vml}");
    let shape = vml
        .split("<v:shape ")
        .find(|s| s.contains("<x:Row>1</x:Row>"))
        .unwrap_or_default();
    assert!(
        shape.contains(r#"ObjectType="Note""#) && shape.contains("<x:Column>2</x:Column>"),
        "{vml}"
    );
}

/// The threads of comments of sheet `sheet` of the file (with the workbook's authors).
fn threads_of(bytes: &[u8], sheet: &str) -> crate::threads::Threads {
    let book = Book::open_bytes(bytes).unwrap();
    book.threads_of(book.find_sheet(sheet).unwrap())
}

/// A workbook file with some of its parts replaced (None: taken away).
fn with_parts(bytes: &[u8], change: &[(&str, Option<Vec<u8>>)]) -> Vec<u8> {
    let mut all = parts(bytes);
    for (name, data) in change {
        match data {
            Some(d) => {
                all.insert(name.to_string(), d.clone());
            }
            None => {
                all.remove(*name);
            }
        }
    }
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in all {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut zip, &data).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn list_items_selected() {
    let sample = crate::view::tests::sample();
    let ed = |bytes: &[u8], json: &str| {
        apply(
            bytes,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap(),
        )
    };
    let out = ed(
        &sample,
        r#"{"op":"object","name":"List Box 4","selected":3,"link":"$L$2"}"#,
    )
    .unwrap();
    assert!(part(&out, "xl/ctrlProps/ctrlProp3.xml").contains(r#"sel="3""#));
    assert!(part(&out, "xl/drawings/vmlDrawing1.vml").contains("<x:Sel>3</x:Sel>"));
    assert_eq!(cell(&out, "Sheet1", "L2", Read::Value), "3");
    let list = view(&out)["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["name"] == json!("List Box 4"))
        .unwrap()
        .clone();
    assert_eq!(list["form"]["sel"], json!(3));
    // Three items: no fourth; a check box has none.
    assert!(
        ed(
            &sample,
            r#"{"op":"object","name":"List Box 4","selected":4}"#
        )
        .unwrap_err()
        .contains("3 まで")
    );
    assert!(
        ed(
            &sample,
            r#"{"op":"object","name":"Check Box 3","selected":1}"#
        )
        .unwrap_err()
        .contains("選択している項目")
    );
}

#[test]
fn activex_controls_changed_moved_and_deleted() {
    let sample = crate::view::tests::sample();
    let ed = |bytes: &[u8], json: &str| {
        apply(
            bytes,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap(),
        )
    };
    let html = |bytes: &[u8], name: &str| -> Json {
        view(bytes)["sheets"][0]["objects"]
            .as_array()
            .unwrap()
            .iter()
            .find(|o| o["name"] == json!(name))
            .cloned()
            .unwrap_or(Json::Null)
    };
    // A command button's caption: in its data (its font and the rest kept).
    let out = ed(
        &sample,
        r#"{"op":"object","name":"CommandButton1","text":"OK"}"#,
    )
    .unwrap();
    assert_eq!(changed(&sample, &out), ["xl/activeX/activeX1.bin"]);
    let button = html(&out, "CommandButton1");
    assert!(
        button["html"].as_str().unwrap().contains(">OK<"),
        "{button}"
    );
    assert_eq!(
        (button["text"].clone(), button["form"]["type"].clone()),
        (json!("OK"), json!("CommandButton"))
    );
    let before =
        crate::activex::Stream::read("CommandButton", &parts(&sample)["xl/activeX/activeX1.bin"])
            .unwrap();
    let after =
        crate::activex::Stream::read("CommandButton", &parts(&out)["xl/activeX/activeX1.bin"])
            .unwrap();
    assert_eq!(after.number("ForeColor"), before.number("ForeColor"));
    assert!(
        parts(&out)["xl/activeX/activeX1.bin"]
            .starts_with(&parts(&sample)["xl/activeX/activeX1.bin"][..16])
    );

    // Moved and sized: its entry, its VML shape, its mirror, its own size.
    let moved = ed(
        &sample,
        r#"{"op":"object","name":"CommandButton1","at":"B2","width":96,"height":48}"#,
    )
    .unwrap();
    assert_eq!(
        changed(&sample, &moved),
        [
            "xl/activeX/activeX1.bin",
            "xl/drawings/drawing1.xml",
            "xl/drawings/vmlDrawing1.vml",
            "xl/worksheets/sheet1.xml"
        ]
    );
    let b = html(&moved, "CommandButton1");
    assert_eq!(b["from"], json!([1, 0.0, 1, 0.0]));
    let st =
        crate::activex::Stream::read("CommandButton", &parts(&moved)["xl/activeX/activeX1.bin"])
            .unwrap();
    assert_eq!(
        st.write().len(),
        parts(&moved)["xl/activeX/activeX1.bin"].len()
    );
    let vml = part(&moved, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("<x:Anchor>1, 0, 1, 0, 2, 24, 2, 23</x:Anchor>"),
        "{vml}"
    );

    // Deleted: its part, its data, its VML shape, its mirror.
    let gone = ed(
        &sample,
        r#"{"op":"object","name":"CommandButton1","delete":true}"#,
    )
    .unwrap();
    let names = parts(&gone);
    assert!(
        !names.contains_key("xl/activeX/activeX1.xml")
            && !names.contains_key("xl/activeX/activeX1.bin")
    );
    assert!(!names.contains_key("xl/activeX/_rels/activeX1.xml.rels"));
    assert!(!part(&gone, "[Content_Types].xml").contains("activeX1.xml"));
    assert!(!part(&gone, "xl/worksheets/sheet1.xml").contains("CommandButton1"));
    assert!(!part(&gone, "xl/drawings/vmlDrawing1.vml").contains("CommandButton1"));
    assert!(!part(&gone, "xl/drawings/drawing1.xml").contains("_x0000_s1026"));
    assert_eq!(html(&gone, "CommandButton1"), Json::Null);

    // What a command button does not have.
    assert!(
        ed(
            &sample,
            r#"{"op":"object","name":"CommandButton1","link":"$A$1"}"#
        )
        .unwrap_err()
        .contains("リンクするセル")
    );

    // A check box: its caption and state in its data, its linked cell in the sheet, the cell.
    let check = with_parts(
        &sample,
        &[
            (
                "xl/activeX/activeX1.xml",
                Some(
                    part(&sample, "xl/activeX/activeX1.xml")
                        .replace(
                            "D7053240-CE69-11CD-A777-00DD01143C57",
                            "8BD21D40-EC42-11CE-9E0D-00AA006002F3",
                        )
                        .into_bytes(),
                ),
            ),
            (
                "xl/activeX/activeX1.bin",
                Some(
                    [
                        &parts(&sample)["xl/activeX/activeX1.bin"][..16],
                        &crate::activex::tests::check_box("確認", "0")[..],
                    ]
                    .concat(),
                ),
            ),
        ],
    );
    let on = ed(
        &check,
        r#"{"op":"object","name":"CommandButton1","text":"同意する","checked":true,"link":"$M$1"}"#,
    )
    .unwrap();
    let st =
        crate::activex::Stream::read("MorphData", &parts(&on)["xl/activeX/activeX1.bin"]).unwrap();
    assert_eq!(
        (
            st.string("Caption").as_deref(),
            st.string("Value").as_deref()
        ),
        (Some("同意する"), Some("1"))
    );
    assert!(
        part(&on, "xl/worksheets/sheet1.xml")
            .contains(r#"<controlPr defaultSize="0" autoLine="0" linkedCell="$M$1">"#)
    );
    assert_eq!(cell(&on, "Sheet1", "M1", Read::Value), "true");
    let shown = html(&on, "CommandButton1");
    assert_eq!(
        (
            shown["form"]["type"].clone(),
            shown["form"]["link"].clone(),
            shown["form"]["checked"].clone()
        ),
        (json!("CheckBox"), json!("$M$1"), json!(true))
    );
    let off = ed(
        &on,
        r#"{"op":"object","name":"CommandButton1","link":null}"#,
    )
    .unwrap();
    assert!(!part(&off, "xl/worksheets/sheet1.xml").contains("linkedCell"));

    // Properties kept in the part (persistPropertyBag).
    let bag = with_parts(
        &sample,
        &[("xl/activeX/activeX1.xml", Some(raw_part(&sample, "xl/activeX/activeX1.xml").replace("persistStream\" r:id=\"rId1\"/>", "persistPropertyBag\"><ax:ocxPr ax:name=\"Caption\" ax:value=\"前\"/></ax:ocx>").into_bytes()))],
    );
    let out = ed(
        &bag,
        r#"{"op":"object","name":"CommandButton1","text":"後"}"#,
    )
    .unwrap();
    assert!(
        part(&out, "xl/activeX/activeX1.xml")
            .contains(r#"<ax:ocxPr ax:name="Caption" ax:value="後"/>"#)
    );
}

#[test]
fn activex_controls_formatted() {
    use crate::activex::{AUTO_SIZE, BACK_STYLE, ENABLED, Stream, WORD_WRAP};
    let sample = crate::view::tests::sample();
    let ed = |bytes: &[u8], json: &str| {
        apply(
            bytes,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap(),
        )
    };
    let shown = |bytes: &[u8]| -> Json {
        view(bytes)["sheets"][0]["objects"]
            .as_array()
            .unwrap()
            .iter()
            .find(|o| o["name"] == json!("CommandButton1"))
            .cloned()
            .unwrap()
    };
    let bin = |bytes: &[u8]| {
        Stream::read("CommandButton", &parts(bytes)["xl/activeX/activeX1.bin"]).unwrap()
    };
    // What it has at first.
    let first = shown(&sample);
    assert_eq!(first["form"]["enabled"], json!(true), "{first}");
    assert!(first["props"]["placement"].as_str().is_some());

    // Its font, colors and properties: in its data.
    let out = ed(
        &sample,
        r##"{"op":"object","name":"CommandButton1","font":{"name":"Arial","size":12,"bold":true,"italic":true,"strike":true},"foreColor":"#FF0000","backColor":"#00FF00","backStyle":"transparent","enabled":false,"wordWrap":true,"autoSize":true}"##,
    )
    .unwrap();
    assert_eq!(changed(&sample, &out), ["xl/activeX/activeX1.bin"]);
    let st = bin(&out);
    assert_eq!(st.string("Caption"), bin(&sample).string("Caption"));
    assert_eq!(
        (st.number("ForeColor"), st.number("BackColor")),
        (Some(0x0000_00FF), Some(0x0000_FF00))
    );
    let bits = st.bits();
    assert_eq!(
        (
            bits & BACK_STYLE,
            bits & ENABLED,
            bits & WORD_WRAP != 0,
            bits & AUTO_SIZE != 0
        ),
        (0, 0, true, true)
    );
    let font = st.font().unwrap();
    assert_eq!(font.string("FontName").as_deref(), Some("Arial"));
    assert_eq!(font.number("FontHeight"), Some(240));
    assert_eq!(font.number("FontEffects").unwrap() & 0b1011, 0b1011);
    // Excel reads bold from the weight.
    assert_eq!(font.number("FontWeight"), Some(700));
    let b = shown(&out);
    let f = &b["form"];
    assert_eq!(
        (
            f["font"]["name"].clone(),
            f["font"]["size"].clone(),
            f["font"]["bold"].clone(),
            f["font"]["strike"].clone()
        ),
        (json!("Arial"), json!(12.0), json!(true), json!(true)),
        "{f}"
    );
    assert_eq!(
        (
            f["enabled"].clone(),
            f["wordWrap"].clone(),
            f["autoSize"].clone(),
            f["opaque"].clone()
        ),
        (json!(false), json!(true), json!(true), json!(false))
    );
    assert_eq!(
        f["backColor"].as_str().map(str::to_ascii_uppercase),
        Some("#00FF00".to_string())
    );
    let html = b["html"].as_str().unwrap();
    assert!(
        html.contains("line-through")
            && html.contains("color:#a0a0a0")
            && html.contains("background:transparent"),
        "{html}"
    );

    // The colors of its type again; its font kept.
    let back = ed(
        &out,
        r#"{"op":"object","name":"CommandButton1","foreColor":null,"backColor":null,"backStyle":"opaque","font":{"bold":false}}"#,
    )
    .unwrap();
    let st = bin(&back);
    assert_eq!(
        (st.number("ForeColor"), st.number("BackColor")),
        (
            Some(0x8000_0012u32 as i32 as i64),
            Some(0x8000_000Fu32 as i32 as i64)
        )
    );
    assert_eq!(
        st.font().unwrap().string("FontName").as_deref(),
        Some("Arial")
    );
    assert_eq!(st.font().unwrap().number("FontEffects").unwrap() & 1, 0);
    assert!(st.bits() & BACK_STYLE != 0);

    // Its settings in the sheet: placement, print, lock, alt text (the sheet, its VML, its
    // mirror).
    let placed = ed(
        &sample,
        r#"{"op":"object","name":"CommandButton1","placement":"absolute","print":false,"locked":false,"altText":"送信ボタン"}"#,
    )
    .unwrap();
    let doc = part(&placed, "xl/worksheets/sheet1.xml");
    assert!(
        doc.contains(r#"print="0""#)
            && doc.contains(r#"locked="0""#)
            && doc.contains(r#"altText="送信ボタン""#),
        "{doc}"
    );
    let vml = part(&placed, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("<x:MoveWithCells/><x:SizeWithCells/>")
            && vml.contains("<x:PrintObject>False</x:PrintObject>")
            && vml.contains("<x:Locked>False</x:Locked>"),
        "{vml}"
    );
    let p = shown(&placed);
    assert_eq!(
        (
            p["props"]["placement"].clone(),
            p["props"]["print"].clone(),
            p["props"]["locked"].clone(),
            p["form"]["altText"].clone()
        ),
        (
            json!("absolute"),
            json!(false),
            json!(false),
            json!("送信ボタン")
        )
    );
    let again = ed(
        &placed,
        r#"{"op":"object","name":"CommandButton1","placement":"twoCell","print":true,"locked":true,"altText":""}"#,
    )
    .unwrap();
    let doc = part(&again, "xl/worksheets/sheet1.xml");
    assert!(
        !doc.contains(r#"print="0""#) && !doc.contains(r#"locked="0""#) && !doc.contains("altText"),
        "{doc}"
    );
    let vml = part(&again, "xl/drawings/vmlDrawing1.vml");
    let at = vml.find("id=\"CommandButton1\"").unwrap();
    let vml = &vml[at..at + vml[at..].find("</v:shape>").unwrap()];
    assert!(
        !vml.contains("MoveWithCells")
            && !vml.contains("SizeWithCells")
            && !vml.contains("PrintObject"),
        "{vml}"
    );
    assert_eq!(shown(&again)["props"]["placement"], json!("twoCell"));

    // What it is not given.
    let err = |json: &str| {
        parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1"))
            .and_then(|ops| apply(&sample, &ops))
            .unwrap_err()
    };
    assert!(
        err(r#"{"op":"object","name":"CommandButton1","backStyle":"clear"}"#).contains("backStyle")
    );
    assert!(err(r#"{"op":"object","name":"CommandButton1","font":{"size":0}}"#).contains("size"));
    assert!(
        err(r##"{"op":"object","name":"Check Box 3","foreColor":"#FF0000"}"##).contains("フォント")
    );
}

#[test]
fn form_controls_formatted() {
    let sample = crate::view::tests::sample();
    let ed = |bytes: &[u8], json: &str| {
        parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1"))
            .and_then(|ops| apply(bytes, &ops))
    };
    let shown = |bytes: &[u8], name: &str| -> Json {
        view(bytes)["sheets"][0]["objects"]
            .as_array()
            .unwrap()
            .iter()
            .find(|o| o["name"] == json!(name))
            .cloned()
            .unwrap()
    };
    let first = shown(&sample, "Button 1");
    assert_eq!(
        (
            first["form"]["textAlign"].clone(),
            first["form"]["textVAlign"].clone(),
            first["props"]["lockText"].clone()
        ),
        (json!("center"), json!("center"), json!(true)),
        "{first}"
    );

    // A button's font, 配置 and 余白: its VML text box and client data, its properties, its
    // mirror.
    let out = ed(
        &sample,
        r##"{"op":"object","name":"Button 1","font":{"name":"Arial","size":14,"bold":true,"strike":true},"foreColor":"#C00000","textAlign":"right","textVAlign":"bottom","inset":{"left":2,"top":1,"right":3,"bottom":4}}"##,
    )
    .unwrap();
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains(r##"<div style="text-align:right"><font face="Arial" size="280" color="#C00000"><b><s>ボタン 1</s></b></font></div>"##)
            && vml.contains("<x:TextHAlign>Right</x:TextHAlign>")
            && vml.contains("<x:TextVAlign>Bottom</x:TextVAlign>")
            && vml.contains(r#"o:insetmode="custom""#)
            && vml.contains(r#"inset="2pt,1pt,3pt,4pt""#),
        "{vml}"
    );
    let props = part(&out, "xl/ctrlProps/ctrlProp1.xml");
    assert!(
        props.contains(r#"textHAlign="right""#) && props.contains(r#"textVAlign="bottom""#),
        "{props}"
    );
    let drawing = part(&out, "xl/drawings/drawing1.xml");
    assert!(
        drawing.contains(r#"<a:pPr algn="r" rtl="0">"#)
            && drawing.contains(r#"sz="1400" b="1" i="0" u="none" strike="sngStrike""#)
            && drawing.contains(r#"<a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:latin typeface="Arial"/><a:ea typeface="Arial"/></a:rPr>"#)
            && drawing.contains(r#"lIns="25400" tIns="12700" rIns="38100" bIns="50800" anchor="b""#),
        "{drawing}"
    );
    let b = shown(&out, "Button 1");
    let f = &b["form"];
    assert_eq!(
        (
            f["font"]["name"].clone(),
            f["font"]["size"].clone(),
            f["font"]["bold"].clone(),
            f["font"]["strike"].clone(),
            f["textAlign"].clone(),
            f["textVAlign"].clone(),
            f["insetAuto"].clone(),
            f["inset"].clone()
        ),
        (
            json!("Arial"),
            json!(14.0),
            json!(true),
            json!(true),
            json!("right"),
            json!("bottom"),
            json!(false),
            json!([2.0, 1.0, 3.0, 4.0])
        ),
        "{f}"
    );
    assert!(b["html"].as_str().unwrap().contains("line-through"));
    // 余白 自動 again.
    let auto = ed(
        &out,
        r#"{"op":"object","name":"Button 1","insetAuto":true}"#,
    )
    .unwrap();
    let vml = part(&auto, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains(r#"o:insetmode="auto""#) && !vml.contains("inset=\"2pt"),
        "{vml}"
    );
    assert_eq!(shown(&auto, "Button 1")["form"]["insetAuto"], json!(true));

    // 保護, プロパティ, 代替テキスト: the sheet, VML, the properties, the mirror.
    let out = ed(
        &sample,
        r#"{"op":"object","name":"Check Box 3","placement":"absolute","print":false,"locked":false,"lockText":false,"altText":"確認"}"#,
    )
    .unwrap();
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert!(
        doc.contains(r#"<control shapeId="1027" r:id="rId6" name="Check Box 3"><controlPr defaultSize="0" autoLine="0" print="0" locked="0" altText="確認"><anchor>"#),
        "{doc}"
    );
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("<x:ClientData ObjectType=\"Checkbox\"><x:MoveWithCells/><x:SizeWithCells/><x:Locked>False</x:Locked><x:PrintObject>False</x:PrintObject><x:LockText>False</x:LockText>"),
        "{vml}"
    );
    assert!(!part(&out, "xl/ctrlProps/ctrlProp2.xml").contains("lockText"));
    let c = shown(&out, "Check Box 3");
    assert_eq!(
        (c["props"].clone(), c["form"]["altText"].clone()),
        (
            json!({"placement": "absolute", "print": false, "locked": false, "lockText": false}),
            json!("確認")
        )
    );

    // What a kind does not have.
    assert!(
        ed(
            &sample,
            r#"{"op":"object","name":"Check Box 3","font":{"bold":true}}"#
        )
        .unwrap_err()
        .contains("フォント")
    );
    assert!(
        ed(
            &sample,
            r#"{"op":"object","name":"List Box 4","lockText":false}"#
        )
        .unwrap_err()
        .contains("文字列のロック")
    );
    assert!(
        ed(
            &sample,
            r##"{"op":"object","name":"Button 1","backColor":"#FF0000"}"##
        )
        .unwrap_err()
        .contains("背景")
    );
    assert!(
        ed(
            &sample,
            r#"{"op":"object","name":"CommandButton1","textAlign":"left"}"#
        )
        .unwrap_err()
        .contains("配置")
    );
}

/// The ActiveX controls the grid draws on a sheet: (name, Microsoft Forms type).
fn activex_of(bytes: &[u8], sheet: usize) -> Vec<(String, String)> {
    view(bytes)["sheets"][sheet]["objects"]
        .as_array()
        .cloned()
        .unwrap_or_default()
        .into_iter()
        .filter(|o| o["kind"] == json!("control") && o.get("activex").is_some())
        .map(|o| {
            (
                o["name"].as_str().unwrap_or("").to_string(),
                o["activex"].as_str().unwrap_or("").to_string(),
            )
        })
        .collect()
}

#[test]
fn activex_controls_put_on_a_sheet() {
    // Each kind, on a sheet with VML (a button, a note) and no `<controls>`.
    let kinds = [
        (
            "commandButton",
            "CommandButton",
            "CommandButton",
            Some("CommandButton1"),
        ),
        ("textBox", "TextBox", "MorphData", None),
        ("checkBox", "CheckBox", "MorphData", Some("CheckBox1")),
        (
            "optionButton",
            "OptionButton",
            "MorphData",
            Some("OptionButton1"),
        ),
        (
            "toggleButton",
            "ToggleButton",
            "MorphData",
            Some("ToggleButton1"),
        ),
        ("comboBox", "ComboBox", "MorphData", None),
        ("listBox", "ListBox", "MorphData", None),
        ("label", "Label", "Label", Some("Label1")),
        ("spinButton", "SpinButton", "SpinButton", None),
        ("scrollBar", "ScrollBar", "ScrollBar", None),
    ];
    for (key, forms, class, caption) in kinds {
        let out = edit(&format!(
            r#"{{"op":"activeX","control":"{key}","at":"H18","width":96,"height":32}}"#
        ));
        let name = format!("{forms}1");
        assert_eq!(
            changed(BOOK, &out),
            [
                "[Content_Types].xml",
                "xl/activeX/_rels/activeX1.xml.rels",
                "xl/activeX/activeX1.bin",
                "xl/activeX/activeX1.xml",
                // (XlsxWriter's button written as Excel 2010 saves it.)
                "xl/ctrlProps/ctrlProp1.xml",
                "xl/drawings/drawing1.xml",
                "xl/drawings/vmlDrawing1.vml",
                "xl/worksheets/_rels/sheet1.xml.rels",
                "xl/worksheets/sheet1.xml"
            ],
            "{key}"
        );
        // Its part, its data's relationship, their content types (the file's `bin` is its VBA
        // project's: the data's own).
        let clsid = crate::activex::clsid_of(forms).unwrap();
        assert_eq!(
            part(&out, "xl/activeX/activeX1.xml"),
            format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"no\"?>\n<ax:ocx ax:classid=\"{{{clsid}}}\" ax:persistence=\"persistStreamInit\" r:id=\"rId1\" xmlns:ax=\"http://schemas.microsoft.com/office/2006/activeX\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/>"
            )
        );
        assert!(part(&out, "xl/activeX/_rels/activeX1.xml.rels").contains(r#"<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary" Target="activeX1.bin"/>"#));
        let ty = |name: &str| content_type(&out, name);
        assert_eq!(
            ty("xl/activeX/activeX1.xml").as_deref(),
            Some("application/vnd.ms-office.activeX+xml")
        );
        assert_eq!(
            ty("xl/activeX/activeX1.bin").as_deref(),
            Some("application/vnd.ms-office.activeX")
        );
        assert_eq!(
            ty("xl/vbaProject.bin").as_deref(),
            Some("application/vnd.ms-office.vbaProject")
        );
        // The sheet: its relationship, `<controls>` after `<legacyDrawing>`.
        assert!(part(&out, "xl/worksheets/_rels/sheet1.xml.rels").contains(r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/control" Target="/xl/activeX/activeX1.xml""#));
        let doc = part(&out, SHEET1);
        // (After XlsxWriter's button, written as Excel 2010 saves it.)
        assert!(
            rids(&doc).contains(r#"<legacyDrawing r:id="rId"/><controls>"#),
            "{doc}"
        );
        assert!(rids(&doc).contains(&format!(r#"<mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="1027" r:id="rId" name="{name}"><controlPr defaultSize="0" autoLine="0" autoPict="0"><anchor moveWithCells="1"><from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>17</xdr:row><xdr:rowOff>0</xdr:rowOff></from>"#)), "{doc}");
        assert!(rids(&doc).ends_with(&format!(r#"</controlPr></control></mc:Choice><mc:Fallback><control shapeId="1027" r:id="rId" name="{name}"/></mc:Fallback></mc:AlternateContent></controls></worksheet>"#)), "{doc}");
        // Its VML shape, named after it.
        let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
        assert!(vml.contains(&format!(r##"<v:shape id="{name}" o:spid="_x0000_s1027" type="#_x0000_t201" style="position:absolute;z-index:3;margin-left:435pt;margin-top:247.5pt;width:72pt;height:24pt""##)), "{vml}");
        assert!(vml.ends_with(r#"<x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>7, 0, 17, 0, 8, 24, 18, 14</x:Anchor><x:CF>Pict</x:CF><x:AutoPict/></x:ClientData></v:shape></xml>"#), "{vml}");

        // Its data: its CLSID and a record read back whole, its caption, its size.
        let bin = &parts(&out)["xl/activeX/activeX1.bin"];
        let st = crate::activex::Stream::read(class, bin).unwrap_or_else(|| panic!("{key}"));
        assert_eq!(st.write(), *bin, "{key}");
        assert_eq!(st.string("Caption").as_deref(), caption, "{key}");
        assert_eq!(st.size(), Some((2540, 847)), "{key}");
        // Its colors as Excel puts it on a sheet (a check box, an option button and a label
        // in the window's, not a user form's button face), stored or the record's defaults.
        let record = if class == "MorphData" {
            (0x8000_0008u32, 0x8000_0005u32)
        } else {
            (0x8000_0012, 0x8000_000F)
        };
        let color = |name: &str, default: u32| st.number(name).map_or(default, |v| v as u32);
        assert_eq!(
            (color("ForeColor", record.0), color("BackColor", record.1)),
            crate::activex::default_colors(forms),
            "{key}"
        );
        let mut ax = umya_spreadsheet::drawingml::controls::ActiveX {
            class,
            ..Default::default()
        };
        umya_spreadsheet::drawingml::controls::read_activex_stream(&mut ax, &bin[16..]);
        assert_eq!(ax.caption.as_deref(), caption, "{key}");
        if matches!(class, "CommandButton" | "Label" | "MorphData") {
            // (The test workbook's default font is Calibri: the English system UI font.)
            assert_eq!(
                (ax.font.as_deref(), ax.size),
                (Some("Segoe UI"), Some(10.0)),
                "{key}"
            );
        }
        // The grid draws it as an ActiveX control of its type.
        assert!(
            activex_of(&out, 0).contains(&(name.clone(), forms.to_string())),
            "{key}: {:?}",
            activex_of(&out, 0)
        );
    }

    // Names as Excel gives them; a text; a name given.
    let two = edit(
        r#"[{"op":"activeX","at":"B12"},{"op":"activeX","control":"commandButton","at":"B15","text":"実行"},{"op":"activeX","control":"textBox","at":"D15","name":"txtName","text":"既定"}]"#,
    );
    let names: Vec<String> = activex_of(&two, 0).into_iter().map(|c| c.0).collect();
    assert_eq!(names, ["CommandButton1", "CommandButton2", "txtName"]);
    assert!(parts(&two).contains_key("xl/activeX/activeX3.bin"));
    let st = crate::activex::Stream::read("CommandButton", &parts(&two)["xl/activeX/activeX2.bin"])
        .unwrap();
    assert_eq!(st.string("Caption").as_deref(), Some("実行"));
    let st =
        crate::activex::Stream::read("MorphData", &parts(&two)["xl/activeX/activeX3.bin"]).unwrap();
    assert_eq!(st.string("Value").as_deref(), Some("既定"));
    let doc = part(&two, SHEET1);
    assert_eq!(doc.matches("<controls>").count(), 1);
    assert!(
        rids(&doc).contains(r#"<control shapeId="1028" r:id="rId" name="CommandButton2">"#),
        "{doc}"
    );
    // Refused: a name the sheet has, names VBA does not take, kinds there are not, a text a
    // kind does not show.
    assert!(
        apply(
            &two,
            &ops(r#"{"op":"activeX","at":"A1","name":"commandbutton1"}"#)
        )
        .unwrap_err()
        .contains("commandbutton1")
    );
    for bad in [
        json!({"op":"activeX","control":"slider","at":"A1"}),
        json!({"op":"activeX","at":"A1","name":"1st"}),
        json!({"op":"activeX","at":"A1","name":"a b"}),
        json!({"op":"activeX","control":"spinButton","at":"A1","text":"x"}),
        json!({"op":"activeX","control":"commandButton"}),
    ] {
        assert!(parse_ops(&bad, Some("Data")).is_err(), "{bad}");
    }

    // A sheet without VML: its drawing made, numbered in a block no other has; `<controls>`
    // in the schema's place.
    let out = edit(r#"{"op":"activeX","sheet":"Summary","control":"checkBox","at":"C2"}"#);
    let vml = part(&out, "xl/drawings/vmlDrawing2.vml");
    assert!(
        vml.contains(r#"<o:idmap v:ext="edit" data="2"/>"#)
            && vml.contains(r#"<v:shape id="CheckBox1" o:spid="_x0000_s2049""#),
        "{vml}"
    );
    let doc = part(&out, SHEET2);
    assert!(
        rids(&doc).contains(r#"<legacyDrawing r:id="rId"/><controls><mc:AlternateContent"#),
        "{doc}"
    );
    assert_eq!(
        activex_of(&out, 1),
        [("CheckBox1".to_string(), "CheckBox".to_string())]
    );
    // Its caption, moved, deleted.
    let named = apply(
        &out,
        &ops(
            r#"{"op":"object","sheet":"Summary","name":"CheckBox1","text":"確認","checked":true}"#,
        ),
    )
    .unwrap();
    let st = crate::activex::Stream::read("MorphData", &parts(&named)["xl/activeX/activeX1.bin"])
        .unwrap();
    assert_eq!(
        (
            st.string("Caption").as_deref(),
            st.string("Value").as_deref()
        ),
        (Some("確認"), Some("1"))
    );
    let moved = apply(
        &out,
        &ops(r#"{"op":"object","sheet":"Summary","name":"CheckBox1","at":"E4","width":120,"height":40}"#),
    )
    .unwrap();
    assert!(
        part(&moved, "xl/drawings/vmlDrawing2.vml")
            .contains("<x:Anchor>4, 0, 3, 0, 5, 48, 5, 4</x:Anchor>"),
        "{}",
        part(&moved, "xl/drawings/vmlDrawing2.vml")
    );
    assert!(part(&moved, SHEET2).contains("<from><xdr:col>4</xdr:col>"));
    let st = crate::activex::Stream::read("MorphData", &parts(&moved)["xl/activeX/activeX1.bin"])
        .unwrap();
    assert_eq!(st.size(), Some((3175, 1058)));
    let gone = apply(
        &out,
        &ops(r#"{"op":"object","sheet":"Summary","name":"CheckBox1","delete":true}"#),
    )
    .unwrap();
    let names = parts(&gone);
    assert!(
        !names.contains_key("xl/activeX/activeX1.xml")
            && !names.contains_key("xl/activeX/activeX1.bin")
    );
    assert!(!part(&gone, "[Content_Types].xml").contains("activeX1"));
    assert!(!part(&gone, SHEET2).contains("<controls>"));
    assert!(activex_of(&gone, 1).is_empty());

    // What the compiler reads of the sheet's controls (ras-ovba): their names and types.
    let file = std::env::temp_dir().join(format!("ras-activex-{}.xlsm", std::process::id()));
    std::fs::write(&file, &two).unwrap();
    let listed = ras_ovba::workbook_sheet_controls(&file).unwrap().unwrap();
    std::fs::remove_file(&file).ok();
    let data = listed.iter().find(|s| s.code_name == "Sheet1").unwrap();
    let got: Vec<(&str, &str)> = data
        .controls
        .iter()
        .map(|c| (c.name.as_str(), c.class.as_str()))
        .collect();
    assert_eq!(
        got,
        [
            ("CommandButton1", "CommandButton"),
            ("CommandButton2", "CommandButton"),
            ("txtName", "TextBox")
        ]
    );
}

#[test]
fn activex_controls_put_where_excel_2010_keeps_controls() {
    // A sheet with `<controls>` (form and ActiveX controls): the next name, the entry with the
    // others.
    let sample = crate::view::tests::sample();
    let ed = |bytes: &[u8], json: &str| {
        apply(
            bytes,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap(),
        )
    };
    let out = ed(&sample, r#"{"op":"activeX","at":"B20"}"#).unwrap();
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert_eq!(doc.matches("<controls>").count(), 1);
    assert!(doc.contains(r#"name="CommandButton2"><controlPr"#), "{doc}");
    assert!(parts(&out).contains_key("xl/activeX/activeX2.bin"));
    assert_eq!(
        content_type(&out, "xl/activeX/activeX2.bin").as_deref(),
        Some("application/vnd.ms-office.activeX")
    );
    let names: Vec<(String, String)> = activex_of(&out, 0);
    assert!(
        names.contains(&("CommandButton1".into(), "CommandButton".into()))
            && names.contains(&("CommandButton2".into(), "CommandButton".into())),
        "{names:?}"
    );

    // `<controls>` in an `mc:AlternateContent` with a fallback: both get it.
    let sheet = raw_part(&sample, "xl/worksheets/sheet1.xml");
    let (head, rest) = sheet.split_once("<controls>").unwrap();
    let (inner, tail) = rest.split_once("</controls>").unwrap();
    let wrapped = format!(
        "{head}<mc:AlternateContent><mc:Choice Requires=\"x14\"><controls>{inner}</controls></mc:Choice><mc:Fallback><controls><control shapeId=\"1026\" r:id=\"rId4\" name=\"CommandButton1\"/></controls></mc:Fallback></mc:AlternateContent>{tail}"
    );
    let book = with_parts(
        &sample,
        &[("xl/worksheets/sheet1.xml", Some(wrapped.into_bytes()))],
    );
    let out = ed(&book, r#"{"op":"activeX","control":"label","at":"B20"}"#).unwrap();
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    // (Read of its `mc:Choice`: all the controls, each written as Excel writes them.)
    for name in ["Button 1", "CommandButton1", "Check Box 3"] {
        assert!(
            doc.contains(&format!(r#"name="{name}"><controlPr"#)),
            "{name}: {doc}"
        );
    }
    assert!(doc.contains(r#"name="Label1"><controlPr"#), "{doc}");
    assert!(doc.contains(r#"name="Label1"/></mc:Fallback>"#), "{doc}");
}

/// The `xf` (in `cellXfs`) of the cell `at` of the first sheet.
fn xf_of(bytes: &[u8], at: &str) -> String {
    let sheet = part(bytes, SHEET1);
    let tag = &sheet[sheet.find(&format!("<c r=\"{at}\"")).unwrap()..];
    let tag = &tag[..tag.find('>').unwrap()];
    let s: usize = tag
        .split(" s=\"")
        .nth(1)
        .map_or(0, |s| s[..s.find('"').unwrap()].parse().unwrap());
    let styles = part(bytes, "xl/styles.xml");
    let xfs = &styles[styles.find("<cellXfs").unwrap()..styles.find("</cellXfs>").unwrap()];
    xfs.split("<xf ").nth(s + 1).unwrap().to_string()
}

#[test]
fn links_get_the_cell_style_hyperlink() {
    // As the grid gives a new link: Excel's cell style ハイパーリンク (built-in 8).
    let link = r#"[{"op":"format","range":"C2","set":{"style":"Hyperlink"}},{"op":"link","range":"C2","url":"https://example.org/"}]"#;
    let out = edit(link);
    let styles = part(&out, "xl/styles.xml");
    let named = &styles[styles.find("<cellStyles").unwrap()..];
    let id = named
        .split("<cellStyle ")
        .find(|s| s.contains("builtinId=\"8\""))
        .and_then(|s| s.split("xfId=\"").nth(1))
        .map(|s| s[..s.find('"').unwrap()].to_string())
        .expect("ハイパーリンク");
    // (The workbook has it already, as English Excel names it: it is taken, not added.)
    assert_eq!(styles.matches("builtinId=\"8\"").count(), 1);
    assert!(named.contains("name=\"Hyperlink\""), "{named}");
    let xf = xf_of(&out, "C2");
    assert!(xf.contains(&format!("xfId=\"{id}\"")), "{xf}");
    // Its font: the standard one underlined, in the theme's colour of links.
    let font_id: usize = xf
        .split("fontId=\"")
        .nth(1)
        .unwrap()
        .split('"')
        .next()
        .unwrap()
        .parse()
        .unwrap();
    let fonts = &styles[styles.find("<fonts").unwrap()..styles.find("</fonts>").unwrap()];
    let font = fonts.split("<font>").nth(font_id + 1).unwrap();
    assert!(
        font.starts_with("<u/>") && font.contains("<color theme=\"10\"/>"),
        "{font}"
    );
    // Another link takes the style there.
    let again = apply(
        &out,
        &ops(r#"[{"op":"format","range":"D2","set":{"style":"Hyperlink"}},{"op":"link","range":"D2","url":"https://example.org/"}]"#),
    )
    .unwrap();
    assert_eq!(
        part(&again, "xl/styles.xml")
            .matches("builtinId=\"8\"")
            .count(),
        1
    );
    assert!(xf_of(&again, "D2").contains(&format!("xfId=\"{id}\"")));
    // Taken away: the standard style again.
    let off = apply(
        &again,
        &ops(r#"[{"op":"link","range":"C2","off":true},{"op":"format","range":"C2","set":{"style":"Normal"}}]"#),
    )
    .unwrap();
    let xf = xf_of(&off, "C2");
    assert!(xf.contains("xfId=\"0\""), "{xf}");
    assert!(
        apply(
            &out,
            &ops(r#"{"op":"format","range":"C2","set":{"style":"Good"}}"#)
        )
        .unwrap_err()
        .contains("Hyperlink")
    );
}

#[test]
fn the_color_of_a_tab() {
    // `<sheetPr codeName="Sheet1"/>` gets a tabColor, as Excel writes it.
    let out = edit(r##"{"op":"tabColor","color":"#ff0000"}"##);
    assert_eq!(changed(BOOK, &out), ["xl/worksheets/sheet1.xml"]);
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert!(doc.contains("<sheetPr codeName=\"Sheet1\"><tabColor rgb=\"FFFF0000\"/></sheetPr>"));
    assert_eq!(view(&out)["sheets"][0]["tabColor"], json!("#ff0000"));
    // Another color takes its place; none takes it away.
    let blue = apply(&out, &ops(r##"{"op":"tabColor","color":"0070C0"}"##)).unwrap();
    let doc = part(&blue, "xl/worksheets/sheet1.xml");
    assert_eq!(doc.matches("<tabColor").count(), 1);
    assert!(doc.contains("<tabColor rgb=\"FF0070C0\"/>"));
    let none = apply(&blue, &ops(r#"{"op":"tabColor","color":null}"#)).unwrap();
    assert!(!part(&none, "xl/worksheets/sheet1.xml").contains("<tabColor"));
    assert_eq!(view(&none)["sheets"][0]["tabColor"], Json::Null);
    assert!(parse_ops(&json!({"op":"tabColor","color":"red"}), Some("Data")).is_err());
}

#[test]
fn sheets_hidden_shown_and_moved() {
    let names = |bytes: &[u8]| -> Vec<String> {
        view(bytes)["sheets"]
            .as_array()
            .unwrap()
            .iter()
            .map(|s| s["name"].as_str().unwrap().to_string())
            .collect()
    };
    // シートを表示しない: the active sheet gives its place to the next visible one.
    let hidden = edit(r#"{"op":"sheetVisible","visible":false}"#);
    assert_eq!(changed(BOOK, &hidden), ["xl/workbook.xml"]);
    assert_eq!(view(&hidden)["sheets"][0]["visible"], json!("hidden"));
    assert!(part(&hidden, "xl/workbook.xml").contains("activeTab=\"1\""));
    // シートの再表示.
    let shown = apply(&hidden, &ops(r#"{"op":"sheetVisible","visible":true}"#)).unwrap();
    assert_eq!(view(&shown)["sheets"][0]["visible"], json!("visible"));
    assert!(!part(&shown, "xl/workbook.xml").contains("state="));
    // Not every sheet.
    let all = r#"[{"op":"sheetVisible","sheet":"Data","visible":false},{"op":"sheetVisible","sheet":"Summary","visible":false},{"op":"sheetVisible","sheet":"Tbl","visible":false}]"#;
    assert!(
        apply(BOOK, &ops(all))
            .unwrap_err()
            .contains("すべてのシート")
    );
    // Moved to the end, and before another; the names of a sheet follow it.
    let end = edit(r#"{"op":"moveSheet"}"#);
    assert_eq!(names(&end), ["Summary", "Tbl", "Data"]);
    // The active sheet (the first: the file has no `activeTab`) stays active where it goes;
    // else Excel opened the sheet saved as selected and the first one grouped.
    assert!(part(&end, "xl/workbook.xml").contains("activeTab=\"2\""));
    let back = apply(&end, &ops(r#"{"op":"moveSheet","before":"Summary"}"#)).unwrap();
    assert_eq!(names(&back), ["Data", "Summary", "Tbl"]);
    assert_eq!(
        part(&back, "xl/workbook.xml"),
        part(BOOK, "xl/workbook.xml")
    );
    // Copied before a sheet.
    let copied = edit(r#"{"op":"sheet","sheet":"Summary","action":"copy","before":"Data"}"#);
    assert_eq!(names(&copied), ["Summary (2)", "Data", "Summary", "Tbl"]);
    assert!(part(&copied, "xl/workbook.xml").contains("activeTab=\"1\""));
    let last = edit(r#"{"op":"sheet","sheet":"Summary","action":"copy","after":"Tbl"}"#);
    assert_eq!(names(&last), ["Data", "Summary", "Tbl", "Summary (2)"]);
}

#[test]
fn sheets_protected_and_cells_unlocked() {
    const SHEET1: &str = "xl/worksheets/sheet1.xml";
    assert!(view(BOOK)["sheets"][0]["protection"].is_null());
    // Without a password: what it allows besides selecting is written.
    let on = edit(
        r#"{"op":"protect","allow":["selectLockedCells","selectUnlockedCells","formatCells"]}"#,
    );
    assert_eq!(changed(BOOK, &on), [SHEET1]);
    assert!(part(&on, SHEET1).contains("</sheetData><sheetProtection sheet=\"1\" formatCells=\"0\" objects=\"1\" scenarios=\"1\"/><autoFilter"));
    let p = &view(&on)["sheets"][0]["protection"];
    assert_eq!(p["password"], json!(false));
    assert_eq!(p["allow"]["formatCells"], json!(true));
    assert_eq!(p["allow"]["formatColumns"], json!(false));
    assert_eq!(p["allow"]["selectLockedCells"], json!(true));
    let off = apply(&on, &ops(r#"{"op":"protect","on":false}"#)).unwrap();
    assert_eq!(part(&off, SHEET1), part(BOOK, SHEET1));
    // With one: hashed as Excel hashes it, and asked for again.
    let locked = edit(r#"{"op":"protect","password":"秘密"}"#);
    let doc = part(&locked, SHEET1);
    assert!(
        doc.contains("algorithmName=\"SHA-512\"")
            && doc.contains("spinCount=\"100000\"")
            && !doc.contains("秘密")
    );
    assert_eq!(
        view(&locked)["sheets"][0]["protection"]["password"],
        json!(true)
    );
    let wrong = apply(
        &locked,
        &ops(r#"{"op":"protect","on":false,"password":"himitsu"}"#),
    )
    .unwrap_err();
    assert!(wrong.contains("パスワードが間違っています"));
    let open = apply(
        &locked,
        &ops(r#"{"op":"protect","on":false,"password":"秘密"}"#),
    )
    .unwrap();
    assert!(!part(&open, SHEET1).contains("sheetProtection"));
    // セルのロック off: the cell's format says so (and the page sees it).
    let unlocked = edit(r#"{"op":"format","range":"B2","set":{"locked":false}}"#);
    let mut book = Book::open_bytes(&unlocked).unwrap();
    assert_eq!(
        book.format_of(0, RangeRef::parse("B2").unwrap(), "locked")
            .unwrap(),
        Some(Val::Bool(false))
    );
    let v = view(&unlocked);
    let cell = v["sheets"][0]["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["r"] == json!(1) && c["c"] == json!(1))
        .unwrap();
    let css = v["sheets"][0]["styles"][cell["s"].as_u64().unwrap() as usize]
        .as_str()
        .unwrap();
    assert!(css.contains("--unlocked:1"));
}

#[test]
fn the_standard_width_of_a_sheet() {
    let out = edit(r#"{"op":"standardWidth","width":12}"#);
    // (In digits of ＭＳ Ｐゴシック, which Japanese Excel shows the book in: as Excel 2021
    // gives it, 101 px.)
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains("defaultColWidth=\"12.625\""));
    assert_eq!(view(&out)["sheets"][0]["defaultWidth"], json!(101.0));
}

#[test]
fn sheets_added_copied_renamed_and_removed_from_their_tabs() {
    let names = |bytes: &[u8]| -> Vec<String> {
        view(bytes)["sheets"]
            .as_array()
            .unwrap()
            .iter()
            .map(|s| s["name"].as_str().unwrap().to_string())
            .collect()
    };
    // Added after the sheet, named and colored in one edit.
    let out = edit(
        r##"[{"op":"sheet","action":"add","name":"売上","codeName":"Sales"},{"op":"tabColor","sheet":"売上","color":"#00B050"}]"##,
    );
    assert_eq!(names(&out), ["Data", "売上", "Summary", "Tbl"]);
    assert_eq!(view(&out)["sheets"][1]["tabColor"], json!("#00b050"));
    assert_eq!(view(&out)["sheets"][1]["codeName"], json!("Sales"));
    // Renamed: the formulas that refer to it follow.
    let renamed = apply(
        &out,
        &ops(r#"{"op":"sheet","action":"rename","name":"Input"}"#),
    )
    .unwrap();
    assert_eq!(names(&renamed), ["Input", "売上", "Summary", "Tbl"]);
    assert!(part(&renamed, "xl/workbook.xml").contains("Input!$A$2:$A$5"));
    // Copied, as Excel names a copy.
    let copied = apply(
        &out,
        &ops(r#"{"op":"sheet","sheet":"売上","action":"copy"}"#),
    )
    .unwrap();
    assert_eq!(
        names(&copied),
        ["Data", "売上", "売上 (2)", "Summary", "Tbl"]
    );
    // Removed.
    let removed = apply(
        &out,
        &ops(r#"{"op":"sheet","sheet":"売上","action":"remove"}"#),
    )
    .unwrap();
    assert_eq!(names(&removed), ["Data", "Summary", "Tbl"]);
    // What cannot be done is said in Japanese.
    assert!(refused(r#"{"op":"sheet","action":"add","name":"Summary"}"#).contains("既にあります"));
    assert!(
        refused(r#"{"op":"sheet","action":"rename","name":"a/b"}"#).contains("名前にできません")
    );
}

#[test]
fn conditional_formats_give_each_item_of_the_cells_format() {
    // セルの書式設定 of a rule: 表示形式, a style taken off, a double underline, a pattern and its
    // color, a line of each side of its own (the number format by an id the styles have not
    // taken: 164 is the book's); and back as the dialog reads it.
    let out = edit(
        r##"{"op":"conditional","range":"D2:D5","type":"cellIs","operator":"lessThan","values":["1000"],"format":{"numberFormat":"#,##0.0","bold":false,"underline":"double","strike":true,"fill":"#FFFF00","pattern":"lightGrid","patternColor":"#FF0000","borders":{"left":{"style":"dashed","color":"#0000FF"},"bottom":"thin"}}}"##,
    );
    let styles = part(&out, "xl/styles.xml");
    assert!(
        styles.contains(r##"<dxf><font><b val="0"/><u val="double"/><strike/></font><numFmt numFmtId="165" formatCode="#,##0.0"/><fill><patternFill patternType="lightGrid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFF00"/></patternFill></fill><border><left style="dashed"><color rgb="FF0000FF"/></left><right/><top/><bottom style="thin"/><diagonal/></border></dxf></dxfs>"##),
        "{styles}"
    );
    let data = view(&out);
    let sheet = &data["sheets"][0];
    let rule = sheet["condRules"]
        .as_array()
        .unwrap()
        .iter()
        .find(|r| r["operator"] == json!("lessThan"))
        .unwrap();
    assert_eq!(
        rule["format"],
        json!({ "numberFormat": "#,##0.0", "bold": false, "underline": "double", "strike": true, "fill": "#FFFF00", "pattern": "lightGrid", "patternColor": "#FF0000", "borders": { "left": { "style": "dashed", "color": "#0000FF" }, "bottom": { "style": "thin" } } })
    );
    let cell = sheet["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|x| x["r"] == json!(2) && x["c"] == json!(3))
        .unwrap();
    let css = sheet["styles"][cell["s"].as_u64().unwrap_or(0) as usize]
        .as_str()
        .unwrap();
    assert!(
        css.contains("font-weight:normal;")
            && css.contains("text-decoration:underline line-through;")
            && css.contains("repeat #FFFF00;")
            && css.contains("border-left:1px dashed #0000FF;"),
        "{css}"
    );

    // Each item is checked.
    let wrong = |op: &str| parse_ops(&serde_json::from_str(op).unwrap(), Some("Data")).unwrap_err();
    assert!(wrong(r#"{"op":"conditional","range":"A1","type":"cellIs","operator":"equal","values":["1"],"format":{"pattern":"stripes"}}"#).contains("pattern"));
    assert!(wrong(r#"{"op":"conditional","range":"A1","type":"cellIs","operator":"equal","values":["1"],"format":{"borders":{"top":"thick"}}}"#).contains("線のスタイル"));
    assert!(wrong(r#"{"op":"conditional","range":"A1","type":"cellIs","operator":"equal","values":["1"],"format":{"bold":"yes"}}"#).contains("bold"));
}

#[test]
fn conditional_formats_put_on_cells_and_cleared() {
    const SHEET1: &str = "xl/worksheets/sheet1.xml";
    // 指定の値より小さい: the format in the styles' dxfs, the rule first in priority.
    let out = edit(
        r##"{"op":"conditional","range":"D2:D5","type":"cellIs","operator":"lessThan","values":["1000"],"format":{"color":"#9C0006","fill":"#FFC7CE"}}"##,
    );
    assert_eq!(changed(BOOK, &out), ["xl/styles.xml", SHEET1]);
    let styles = part(&out, "xl/styles.xml");
    assert!(
        styles.contains(r#"<dxfs count="2">"#)
            && styles.contains(r#"<dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>"#),
        "{styles}"
    );
    let doc = part(&out, SHEET1);
    assert!(
        doc.contains(r#"<conditionalFormatting sqref="D2:D5"><cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>500</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="D2:D5"><cfRule type="cellIs" dxfId="1" priority="1" operator="lessThan"><formula>1000</formula></cfRule></conditionalFormatting>"#),
        "{doc}"
    );
    let data = view(&out);
    let sheet = &data["sheets"][0];
    let css = |r: u64, c: u64| -> String {
        let cell = sheet["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["r"] == json!(r) && x["c"] == json!(c))
            .unwrap();
        sheet["styles"][cell["s"].as_u64().unwrap_or(0) as usize]
            .as_str()
            .unwrap()
            .to_string()
    };
    // 800 is under 1000 (and over 500); 1200 is not.
    let s = css(2, 3);
    assert!(
        s.contains("background:#FFC7CE") && s.contains("font-weight:bold"),
        "{s}"
    );
    assert!(!css(4, 3).contains("#FFC7CE"));

    // Texts, top and bottom, dates: the formulas Excel writes, of the first cell.
    let text = edit(
        r##"{"op":"conditional","range":"A2:A7 C2","type":"containsText","text":"a\"b","format":{"bold":true,"border":"FF0000"}}"##,
    );
    let doc = part(&text, SHEET1);
    assert!(
        doc.contains(r#"<conditionalFormatting sqref="A2:A7 C2"><cfRule type="containsText" dxfId="1" priority="1" operator="containsText" text="a&quot;b"><formula>NOT(ISERROR(SEARCH(&quot;a&quot;&quot;b&quot;,A2)))</formula></cfRule></conditionalFormatting>"#),
        "{doc}"
    );
    let top = edit(
        r##"{"op":"conditional","range":"B2:B7","type":"top10","rank":3,"bottom":true,"format":{"fill":"#C6EFCE"}}"##,
    );
    assert!(
        part(&top, SHEET1)
            .contains(r#"<cfRule type="top10" dxfId="1" priority="1" bottom="1" rank="3"/>"#)
    );
    // 標準偏差 1 下: below the average by a standard deviation, as Excel writes it.
    let sd = edit(
        r##"{"op":"conditional","range":"B2:B7","type":"aboveAverage","below":true,"stdDev":1,"format":{"fill":"#C6EFCE"}}"##,
    );
    assert!(part(&sd, SHEET1).contains(
        r#"<cfRule type="aboveAverage" dxfId="1" priority="1" aboveAverage="0" stdDev="1"/>"#
    ));
    let rule = &view(&sd)["sheets"][0]["condRules"][0];
    assert_eq!(
        (&rule["below"], &rule["stdDev"], &rule["equal"]),
        (&json!(true), &json!(1), &json!(false))
    );
    let week = edit(
        r##"{"op":"conditional","range":"B2","type":"timePeriod","period":"today","format":{"fill":"#C6EFCE"}}"##,
    );
    assert!(
        part(&week, SHEET1)
            .contains(r#"timePeriod="today"><formula>FLOOR(B2,1)=TODAY()</formula>"#)
    );
    // A text value in quotes, a formula as it is.
    let between = edit(
        r##"{"op":"conditional","range":"A2:A7","type":"cellIs","operator":"between","values":["a","=$B$1"],"format":{"italic":true}}"##,
    );
    assert!(part(&between, SHEET1).contains(
        r#"<cfRule type="cellIs" operator="between" dxfId="1" priority="1"><formula>&quot;a&quot;</formula><formula>$B$1</formula></cfRule>"#
    ));

    // Data bars, color scales and icon sets: no format of the styles.
    let bars =
        edit(r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"]}"##);
    assert_eq!(changed(BOOK, &bars), [SHEET1]);
    // (As Excel 2010 writes it: its look in the extLst, joined by its id; 自動 for the least and
    // the greatest, a border of its color.)
    let doc = part(&bars, SHEET1);
    assert!(doc.contains(r#"<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{6F1C3A2E-8B4D-4C7A-9E5F-000000000001}</x14:id></ext></extLst></cfRule>"#), "{doc}");
    assert!(doc.ends_with(r#"<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{6F1C3A2E-8B4D-4C7A-9E5F-000000000001}"><x14:dataBar minLength="0" maxLength="100" border="1" negativeBarBorderColorSameAsPositive="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>B2:B5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>"#), "{doc}");
    let data = view(&bars);
    assert!(
        data["sheets"][0]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .any(|x| x["r"] == json!(1) && x["c"] == json!(1) && x.get("bar").is_some())
    );
    let scale = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"colorScale","colors":["F8696B","FFEB84","63BE7B"]}"##,
    );
    assert!(part(&scale, SHEET1).contains(r#"<colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale>"#));
    let icons =
        edit(r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"4Rating"}"##);
    assert!(part(&icons, SHEET1).contains(r#"<iconSet iconSet="4Rating"><cfvo type="percent" val="0"/><cfvo type="percent" val="25"/><cfvo type="percent" val="50"/><cfvo type="percent" val="75"/></iconSet>"#));

    // Cleared from some cells: the rules keep the others; from all of theirs: they go.
    let some = apply(
        &out,
        &ops(r#"{"op":"conditional","range":"D3","clear":true}"#),
    )
    .unwrap();
    let doc = part(&some, SHEET1);
    assert_eq!(
        doc.matches(r#"<conditionalFormatting sqref="D2 D4:D5">"#)
            .count(),
        2,
        "{doc}"
    );
    let gone = apply(
        &out,
        &ops(r#"{"op":"conditional","range":"C1:E9","clear":true}"#),
    )
    .unwrap();
    assert!(!part(&gone, SHEET1).contains("conditionalFormatting"));
    let sheet = apply(&out, &ops(r#"{"op":"conditional","clear":true}"#)).unwrap();
    assert!(!part(&sheet, SHEET1).contains("conditionalFormatting"));
    let none = apply(
        BOOK,
        &ops(r#"{"op":"conditional","range":"A1","clear":true}"#),
    )
    .unwrap();
    assert!(changed(BOOK, &none).is_empty());

    let wrong =
        |json: &str| parse_ops(&serde_json::from_str(json).unwrap(), Some("Data")).unwrap_err();
    assert!(
        wrong(r#"{"op":"conditional","range":"A1","type":"nope","format":{"bold":true}}"#)
            .contains("nope")
    );
    assert!(wrong(r#"{"op":"conditional","range":"A1","type":"cellIs","operator":"between","values":["1"],"format":{"bold":true}}"#).contains("2"));
    assert!(
        wrong(
            r#"{"op":"conditional","range":"A1","type":"cellIs","operator":"equal","values":["1"]}"#
        )
        .contains("format")
    );
    assert!(
        wrong(r#"{"op":"conditional","range":"A1","type":"colorScale","colors":["red","blue"]}"#)
            .contains("RRGGBB")
    );
    assert!(
        wrong(r#"{"op":"conditional","range":"A1","type":"aboveAverage","stdDev":4,"format":{"bold":true}}"#)
            .contains("stdDev")
    );
}

#[test]
fn conditional_formats_of_excel_2010_cleared() {
    // A data bar written in both places, joined by its id: the cells cleared from both.
    let x14 = r#"<conditionalFormatting sqref="B2:B5"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{00000000-0000-0000-0000-000000000001}</x14:id></ext></extLst></cfRule></conditionalFormatting>"#;
    let ext = r#"<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>B2:B5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#;
    let mut parts = parts(BOOK);
    let doc = String::from_utf8(parts["xl/worksheets/sheet1.xml"].clone()).unwrap();
    let doc = doc
        .replace(
            "</conditionalFormatting>",
            &format!("</conditionalFormatting>{x14}"),
        )
        .replace("</worksheet>", &format!("{ext}</worksheet>"));
    parts.insert("xl/worksheets/sheet1.xml".into(), doc.into_bytes());
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in &parts {
        zip.start_file(name.as_str(), zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(data).unwrap();
    }
    let book = zip.finish().unwrap().into_inner();
    let some = apply(
        &book,
        &ops(r#"{"op":"conditional","range":"B2","clear":true}"#),
    )
    .unwrap();
    let doc = part(&some, "xl/worksheets/sheet1.xml");
    assert!(
        doc.contains(r#"<conditionalFormatting sqref="B3:B5"><cfRule type="dataBar""#),
        "{doc}"
    );
    assert!(doc.contains("<xm:sqref>B3:B5</xm:sqref>"), "{doc}");
    // A new rule comes first: the others, the Excel 2010 one too, after it.
    let first = apply(&book, &ops(r##"{"op":"conditional","range":"A1","type":"duplicateValues","format":{"fill":"#FFC7CE"}}"##)).unwrap();
    let doc = part(&first, "xl/worksheets/sheet1.xml");
    assert!(
        doc.contains(r#"<cfRule type="duplicateValues" dxfId="1" priority="1"/>"#)
            && doc.contains(r#"<cfRule type="dataBar" priority="2">"#),
        "{doc}"
    );
    let all = apply(
        &book,
        &ops(r#"{"op":"conditional","range":"A:E","clear":true}"#),
    )
    .unwrap();
    let doc = part(&all, "xl/worksheets/sheet1.xml");
    assert!(
        !doc.contains("conditionalFormatting") && !doc.contains("<extLst>"),
        "{doc}"
    );
}

#[test]
fn conditional_rules_listed_and_managed() {
    const SHEET1: &str = "xl/worksheets/sheet1.xml";
    let out = edit(
        r##"{"op":"conditional","range":"D2:D5","type":"cellIs","operator":"lessThan","values":["1000"],"format":{"color":"#9C0006","fill":"#FFC7CE"}}"##,
    );
    // Listed in priority order, with what the dialog edits them with.
    let data = view(&out);
    let rules = &data["sheets"][0]["condRules"];
    assert_eq!(rules[0]["id"], json!("m1"));
    assert_eq!(rules[0]["values"], json!(["1000"]));
    assert_eq!(
        rules[0]["format"],
        json!({ "color": "#9C0006", "fill": "#FFC7CE" })
    );
    assert_eq!(rules[0]["editable"], json!(true));
    assert_eq!(rules[1]["id"], json!("m0"));
    assert_eq!(rules[1]["operator"], json!("greaterThan"));
    assert_eq!(rules[1]["format"]["bold"], json!(true));
    assert_eq!(rules[1]["range"], json!("D2:D5"));
    assert!(data["sheets"][1].get("condRules").is_none());

    // One deleted, the other first, its range and 停止 changed.
    let one = apply(
        &out,
        &ops(r#"{"op":"conditionalRules","rules":[{"id":"m0","range":"D2:D9","stop":true}]}"#),
    )
    .unwrap();
    let doc = part(&one, SHEET1);
    assert_eq!(doc.matches("<conditionalFormatting").count(), 1, "{doc}");
    assert!(
        doc.contains(r#"<conditionalFormatting sqref="D2:D9"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan" stopIfTrue="1"><formula>500</formula></cfRule></conditionalFormatting>"#),
        "{doc}"
    );
    // Edited, kept, new: in that order of priority.
    let edited = apply(
        &out,
        &ops(r##"{"op":"conditionalRules","rules":[{"id":"m1","type":"cellIs","operator":"equal","values":["=$B$1"],"format":{"bold":true}},{"id":"m0"},{"type":"dataBar","colors":["#638EC6"],"range":"B2:B5"}]}"##),
    )
    .unwrap();
    let doc = part(&edited, SHEET1);
    assert!(
        doc.contains(r#"<conditionalFormatting sqref="D2:D5"><cfRule type="cellIs" dxfId="2" priority="1" operator="equal"><formula>$B$1</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="D2:D5"><cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>500</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="B2:B5"><cfRule type="dataBar" priority="3">"#),
        "{doc}"
    );
    let rules = &view(&edited)["sheets"][0]["condRules"];
    assert_eq!(rules[0]["values"], json!(["=$B$1"]));
    assert_eq!(rules[2]["colors"], json!(["#638EC6"]));
    // All deleted.
    let none = apply(&out, &ops(r#"{"op":"conditionalRules","rules":[]}"#)).unwrap();
    assert!(!part(&none, SHEET1).contains("conditionalFormatting"));

    let wrong = |json: &str| apply(&out, &ops(json)).unwrap_err();
    assert!(wrong(r#"{"op":"conditionalRules","rules":[{"id":"m7"}]}"#).contains("m7"));
    assert!(
        wrong(r#"{"op":"conditionalRules","rules":[{"id":"m0"},{"id":"m0"}]}"#).contains("2 回")
    );
    assert!(
        wrong(r##"{"op":"conditionalRules","rules":[{"type":"dataBar","colors":["#638EC6"]}]}"##)
            .contains("range")
    );
}

/// The workbook of the tests with rules of Excel 2010: a data bar of the sheet with its half in
/// the extLst, and an icon set of the extLst alone.
pub(super) fn x14_rules_book() -> Vec<u8> {
    // A data bar of the sheet with its half in the extLst, and an icon set of the extLst alone.
    let x14 = r#"<conditionalFormatting sqref="B2:B5"><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{00000000-0000-0000-0000-000000000001}</x14:id></ext></extLst></cfRule></conditionalFormatting>"#;
    let ext = r#"<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>B2:B5</xm:sqref></x14:conditionalFormatting><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="iconSet" priority="3" id="{00000000-0000-0000-0000-000000000002}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>C2:C5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#;
    let mut parts = parts(BOOK);
    let doc = String::from_utf8(parts["xl/worksheets/sheet1.xml"].clone()).unwrap();
    let doc = doc
        .replace(
            "</conditionalFormatting>",
            &format!("</conditionalFormatting>{x14}"),
        )
        .replace("</worksheet>", &format!("{ext}</worksheet>"));
    parts.insert("xl/worksheets/sheet1.xml".into(), doc.into_bytes());
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in &parts {
        zip.start_file(name.as_str(), zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(data).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn conditional_rules_of_excel_2010_managed() {
    let book = x14_rules_book();
    let rules = &view(&book)["sheets"][0]["condRules"];
    let ids: Vec<&str> = rules
        .as_array()
        .unwrap()
        .iter()
        .map(|r| r["id"].as_str().unwrap())
        .collect();
    assert_eq!(ids, ["m0", "m1", "x1"]);
    // (The data bar's look and 自動 from its half; the stars editable.)
    assert_eq!(
        (
            &rules[1]["solid"],
            &rules[1]["barBorder"],
            &rules[1]["thresholds"][0]["type"]
        ),
        (&json!(false), &json!(false), &json!("auto"))
    );
    assert_eq!(rules[2]["editable"], json!(true));
    assert_eq!(rules[2]["icons"], json!("3Stars"));
    // A new one of Excel 2010: with the others of the extLst.
    let more = apply(
        &book,
        &ops(r##"{"op":"conditional","range":"D2:D5","type":"dataBar","colors":["#63C384"],"solid":true}"##),
    )
    .unwrap();
    let doc = part(&more, "xl/worksheets/sheet1.xml");
    assert_eq!(
        doc.matches("<x14:conditionalFormattings>").count(),
        1,
        "{doc}"
    );
    assert_eq!(
        doc.matches("<x14:conditionalFormatting ").count(),
        3,
        "{doc}"
    );
    // The stars edited: boxes, of the extLst still.
    let boxes = apply(
        &book,
        &ops(r#"{"op":"conditionalRules","rules":[{"id":"m0"},{"id":"m1"},{"id":"x1","type":"iconSet","icons":"5Boxes","reverse":true}]}"#),
    )
    .unwrap();
    let doc = part(&boxes, "xl/worksheets/sheet1.xml");
    assert!(
        doc.contains(r#"<x14:cfRule type="iconSet" priority="3" id="{6F1C3A2E-8B4D-4C7A-9E5F-000000000001}"><x14:iconSet iconSet="5Boxes" reverse="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>"#)
            && !doc.contains("3Stars")
            && doc.contains(r#"<x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-000000000001}">"#),
        "{doc}"
    );
    // The icon set first, the data bar's range changed (its half's too), the cell rule deleted.
    let out = apply(
        &book,
        &ops(r#"{"op":"conditionalRules","rules":[{"id":"x1"},{"id":"m1","range":"B2:B9"}]}"#),
    )
    .unwrap();
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert!(!doc.contains(r#"type="cellIs""#), "{doc}");
    assert!(
        doc.contains(
            r#"<conditionalFormatting sqref="B2:B9"><cfRule type="dataBar" priority="2">"#
        ),
        "{doc}"
    );
    assert!(
        doc.contains(r#"<x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-000000000001}">"#)
            && doc.contains("<xm:sqref>B2:B9</xm:sqref>"),
        "{doc}"
    );
    assert!(
        doc.contains(r#"<x14:cfRule type="iconSet" priority="1""#)
            && doc.contains("<xm:sqref>C2:C5</xm:sqref>"),
        "{doc}"
    );
    // The data bar deleted: its half goes with it; then nothing of the extLst is left.
    let out = apply(
        &book,
        &ops(r#"{"op":"conditionalRules","rules":[{"id":"m0"}]}"#),
    )
    .unwrap();
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert!(
        !doc.contains("<extLst>") && !doc.contains("dataBar"),
        "{doc}"
    );
}

#[test]
fn conditional_thresholds_of_bars_scales_and_icons() {
    const SHEET1: &str = "xl/worksheets/sheet1.xml";
    // A bar from 0 to the 90th percentile, the bar alone.
    let bar = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"],"barOnly":true,"thresholds":[{"type":"num","value":0},{"type":"percentile","value":"90"}]}"##,
    );
    let doc = part(&bar, SHEET1);
    assert!(
        doc.contains(r#"<dataBar showValue="0"><cfvo type="num" val="0"/><cfvo type="percentile" val="90"/><color rgb="FF638EC6"/></dataBar>"#),
        "{doc}"
    );
    let rule = &view(&bar)["sheets"][0]["condRules"][0];
    assert_eq!(
        rule["thresholds"],
        json!([{ "type": "num", "value": "0", "gte": true }, { "type": "percentile", "value": "90", "gte": true }])
    );
    assert_eq!(rule["barOnly"], json!(true));
    // A scale from a cell's value (a formula) through a number to the greatest.
    let scale = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"colorScale","colors":["F8696B","FFEB84","63BE7B"],"thresholds":[{"type":"formula","value":"=$B$1*2"},{"type":"num","value":"=$C$1"},{"type":"max"}]}"##,
    );
    let doc = part(&scale, SHEET1);
    assert!(doc.contains(r#"<colorScale><cfvo type="formula" val="$B$1*2"/><cfvo type="num" val="$C$1"/><cfvo type="max"/>"#), "{doc}");
    let rule = &view(&scale)["sheets"][0]["condRules"][0];
    assert_eq!(
        rule["thresholds"][0],
        json!({ "type": "formula", "value": "=$B$1*2", "gte": true })
    );
    assert_eq!(rule["thresholds"][1]["value"], json!("=$C$1"));
    // Icons by numbers, the greatest above 300 (not from it).
    let icons = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3Arrows","thresholds":[{"type":"percent","value":0},{"type":"num","value":100},{"type":"num","value":300,"gte":false}]}"##,
    );
    let doc = part(&icons, SHEET1);
    assert!(doc.contains(r#"<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="num" val="100"/><cfvo type="num" val="300" gte="0"/></iconSet>"#), "{doc}");
    assert_eq!(
        view(&icons)["sheets"][0]["condRules"][0]["thresholds"][2]["gte"],
        json!(false)
    );
    // Kept as they are when the rule is moved; written again when it is edited.
    let moved = apply(
        &icons,
        &ops(r#"{"op":"conditionalRules","rules":[{"id":"m0"},{"id":"m1","range":"B2:B9"}]}"#),
    )
    .unwrap();
    assert!(part(&moved, SHEET1).contains(r#"<cfvo type="num" val="300" gte="0"/>"#));

    let wrong =
        |json: &str| parse_ops(&serde_json::from_str(json).unwrap(), Some("Data")).unwrap_err();
    assert!(wrong(r##"{"op":"conditional","range":"A1","type":"dataBar","colors":["#638EC6"],"thresholds":[{"type":"max"},{"type":"max"}]}"##).contains("max"));
    assert!(wrong(r##"{"op":"conditional","range":"A1","type":"dataBar","colors":["#638EC6"],"thresholds":[{"type":"percent","value":"150"},{"type":"max"}]}"##).contains("0〜100"));
    assert!(wrong(r##"{"op":"conditional","range":"A1","type":"dataBar","colors":["#638EC6"],"thresholds":[{"type":"num","value":"abc"},{"type":"max"}]}"##).contains("abc"));
    assert!(wrong(r#"{"op":"conditional","range":"A1","type":"iconSet","icons":"4Rating","thresholds":[{"type":"num","value":1}]}"#).contains("4 つ"));
    assert!(wrong(r#"{"op":"conditional","range":"A1","type":"colorScale","colors":["000000","FFFFFF"],"thresholds":[{"type":"min"},{"type":"formula","value":"="}]}"#).contains("数式"));
}

#[test]
fn icon_sets_drawn_for_the_dialogs() {
    // Every icon set a rule can be written with has its icons, as many as the set has.
    let sets = crate::view::icon_sets();
    for (set, n) in conditional::ICON_SETS {
        let icons = sets[*set].as_array().unwrap_or_else(|| panic!("{set}"));
        assert_eq!(icons.len(), *n, "{set}");
        assert!(
            icons
                .iter()
                .all(|s| s.as_str().unwrap().starts_with("<svg")),
            "{set}"
        );
    }
}

#[test]
fn conditional_formats_of_excel_2010_written() {
    const SHEET1: &str = "xl/worksheets/sheet1.xml";
    let rules = |out: &[u8]| view(out)["sheets"][0]["condRules"].clone();
    let bar_of = |out: &[u8]| {
        view(out)["sheets"][0]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["r"] == json!(4) && x["c"] == json!(1))
            .map(|x| x["bar"].clone())
            .unwrap()
    };
    // 塗りつぶし (単色): of one color, without a border.
    let solid = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#63C384"],"solid":true}"##,
    );
    let doc = part(&solid, SHEET1);
    assert!(
        doc.contains(r#"<x14:dataBar minLength="0" maxLength="100" gradient="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar>"#),
        "{doc}"
    );
    let bar = bar_of(&solid);
    assert!(
        !bar["bg"].as_str().unwrap().contains("gradient") && bar.get("bd").is_none(),
        "{bar}"
    );
    let r = &rules(&solid)[0];
    assert_eq!(
        (&r["solid"], &r["barBorder"], &r["thresholds"]),
        (
            &json!(true),
            &json!(false),
            &json!([{ "type": "auto", "value": "", "gte": true }, { "type": "auto", "value": "", "gte": true }])
        )
    );
    // A gradient with a border of another color; none.
    let border = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"],"barBorder":"#000000"}"##,
    );
    assert!(part(&border, SHEET1).contains(r#"<x14:borderColor rgb="FF000000"/>"#));
    let bar = bar_of(&border);
    assert!(
        bar["bg"].as_str().unwrap().contains("gradient") && bar.get("bd").is_some(),
        "{bar}"
    );
    assert_eq!(rules(&border)[0]["barBorder"], json!("#000000"));
    let plain = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"],"barBorder":false}"##,
    );
    assert!(!part(&plain, SHEET1).contains("border="));

    // 3 つの星: in the extLst alone, first in priority (the rule there moves down).
    let stars = edit(r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3Stars"}"##);
    let doc = part(&stars, SHEET1);
    assert!(
        doc.contains(r#"<cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan">"#)
            && doc.contains(r#"<x14:cfRule type="iconSet" priority="1" id="{6F1C3A2E-8B4D-4C7A-9E5F-000000000001}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>B2:B5</xm:sqref>"#),
        "{doc}"
    );
    let listed = rules(&stars);
    assert_eq!(
        (
            &listed[0]["icons"],
            &listed[0]["editable"],
            &listed[0]["id"]
        ),
        (&json!("3Stars"), &json!(true), &json!("x0"))
    );
    let data = view(&stars);
    assert!(
        data["sheets"][0]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .any(|x| x["ic"].as_str().is_some_and(|k| k.starts_with("3Stars:"))),
        "{data}"
    );
    // アイコンを個別に指定: in the extLst alone, each icon of its set, listed and drawn as such.
    let custom = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3Arrows","customIcons":[["3TrafficLights1",0],["NoIcons",0],["3Stars",2]]}"##,
    );
    let doc = part(&custom, SHEET1);
    assert!(
        doc.contains(r#"<x14:iconSet iconSet="3Arrows" custom="1">"#)
            && doc.contains(r#"<x14:cfIcon iconSet="3TrafficLights1" iconId="0"/><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Stars" iconId="2"/></x14:iconSet>"#)
            && !doc.contains(r#"<cfRule type="iconSet""#),
        "{doc}"
    );
    let listed = rules(&custom);
    assert_eq!(
        (&listed[0]["customIcons"], &listed[0]["editable"]),
        (
            &json!([["3TrafficLights1", 0], ["NoIcons", 0], ["3Stars", 2]]),
            &json!(true)
        )
    );
    let data = view(&custom);
    assert!(
        data["sheets"][0]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .any(|x| x["ic"].as_str().is_some_and(|k| k.starts_with("3Stars:2"))),
        "{data}"
    );
    for wrong in [
        r#"[["3Stars",0]]"#,
        r#"[["3Stars",0],["3Stars",1],["3Stars",3]]"#,
    ] {
        let o = format!(
            r#"{{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3Arrows","customIcons":{wrong}}}"#
        );
        assert!(
            parse_ops(&serde_json::from_str(&o).unwrap(), Some("Data"))
                .map_err(|e| e.to_string())
                .and_then(|ops| apply(BOOK, &ops).map(|_| ()))
                .is_err(),
            "{wrong}"
        );
    }
    // Triangles and boxes too; an icon set of Excel 2007 stays in the sheet's rules.
    for set in ["3Triangles", "5Boxes"] {
        let out = edit(&format!(
            r#"{{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"{set}","reverse":true,"iconOnly":true}}"#
        ));
        assert!(
            part(&out, SHEET1).contains(&format!(
                r#"<x14:iconSet iconSet="{set}" showValue="0" reverse="1">"#
            )),
            "{set}"
        );
    }
    let arrows =
        edit(r##"{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3Arrows"}"##);
    assert!(!part(&arrows, SHEET1).contains("extLst"));

    // ルールの管理: a new solid bar and stars, the rule there kept; then all deleted.
    let managed = apply(
        BOOK,
        &ops(r##"{"op":"conditionalRules","rules":[{"type":"iconSet","icons":"3Stars","range":"C2:C5"},{"id":"m0"},{"type":"dataBar","colors":["#FF555A"],"solid":true,"range":"B2:B5"}]}"##),
    )
    .unwrap();
    let doc = part(&managed, SHEET1);
    assert!(
        doc.contains(r#"<x14:cfRule type="iconSet" priority="1" id="{6F1C3A2E-8B4D-4C7A-9E5F-000000000001}">"#)
            && doc.contains(r#"<cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan">"#)
            && doc.contains(r#"<cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF555A"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{6F1C3A2E-8B4D-4C7A-9E5F-000000000002}</x14:id>"#)
            && doc.contains(r#"<x14:cfRule type="dataBar" id="{6F1C3A2E-8B4D-4C7A-9E5F-000000000002}"><x14:dataBar minLength="0" maxLength="100" gradient="0">"#),
        "{doc}"
    );
    let ids: Vec<serde_json::Value> = rules(&managed)
        .as_array()
        .unwrap()
        .iter()
        .map(|r| r["id"].clone())
        .collect();
    assert_eq!(ids, [json!("x0"), json!("m0"), json!("m1")]);
    let none = apply(&managed, &ops(r#"{"op":"conditionalRules","rules":[]}"#)).unwrap();
    let doc = part(&none, SHEET1);
    assert!(
        !doc.contains("extLst") && !doc.contains("conditionalFormatting"),
        "{doc}"
    );

    let wrong =
        |json: &str| parse_ops(&serde_json::from_str(json).unwrap(), Some("Data")).unwrap_err();
    assert!(
        wrong(r##"{"op":"conditional","range":"A1","type":"dataBar","colors":["#638EC6"],"barBorder":"blue"}"##)
            .contains("barBorder")
    );
    assert!(
        wrong(r##"{"op":"conditional","range":"A1","type":"colorScale","colors":["#638EC6","#FFFFFF"],"thresholds":[{"type":"auto"},{"type":"max"}]}"##)
            .contains("auto")
    );
}

#[test]
fn conditional_bars_negative_values_axis_and_direction() {
    const SHEET1: &str = "xl/worksheets/sheet1.xml";
    let cell = |out: &[u8], r: u64| {
        view(out)["sheets"][0]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["r"] == json!(r) && x["c"] == json!(1))
            .cloned()
            .unwrap()
    };
    // 右から左, the axis in the middle in gray, negative values in the positive's fill and in a
    // blue border.
    let out = edit(
        r##"{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"],"direction":"rightToLeft","negativeFillSame":true,"negativeBorder":"#0000FF","axis":"middle","axisColor":"#808080"}"##,
    );
    let doc = part(&out, SHEET1);
    assert!(
        doc.contains(r#"<x14:dataBar minLength="0" maxLength="100" border="1" direction="rightToLeft" negativeBarColorSameAsPositive="1" negativeBarBorderColorSameAsPositive="0" axisPosition="middle"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FF0000FF"/><x14:axisColor rgb="FF808080"/></x14:dataBar>"#),
        "{doc}"
    );
    let r = &view(&out)["sheets"][0]["condRules"][0];
    for (key, want) in [
        ("direction", json!("rightToLeft")),
        ("negativeFillSame", json!(true)),
        ("negativeFill", json!("#FF0000")),
        ("negativeBorderSame", json!(false)),
        ("negativeBorder", json!("#0000FF")),
        ("axis", json!("middle")),
        ("axisColor", json!("#808080")),
    ] {
        assert_eq!(r[key], want, "{key}");
    }
    // 300 of 0〜500 from the middle, to the left: 0.2〜0.5 of the cell, the axis at 0.5.
    let bar = &cell(&out, 4)["bar"];
    let near = |v: &serde_json::Value, x: f64| (v.as_f64().unwrap() - x).abs() < 1e-9;
    assert!(
        near(&bar["x"], 0.2) && near(&bar["w"], 0.3) && near(&bar["axis"], 0.5),
        "{bar}"
    );
    assert_eq!(bar["ac"], json!("#808080"));

    // A negative value: its own color from the axis (automatic: where 0 is); without an axis,
    // the same way as the others, in its color.
    let neg = |extra: &str| {
        let json = format!(
            r##"[{{"op":"set","range":"B3","text":"-100"}},{{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#638EC6"],"solid":true,"negativeFill":"#00FF00"{extra}}}]"##
        );
        apply(BOOK, &ops(&json)).unwrap()
    };
    let auto = neg("");
    let bar = &cell(&auto, 2)["bar"];
    assert_eq!(bar["bg"], json!("#00FF00"));
    assert!(near(&bar["axis"], 100.0 / 600.0), "{bar}");
    let none = neg(r#","axis":"none""#);
    assert!(part(&none, SHEET1).contains(r#"axisPosition="none""#));
    let bar = &cell(&none, 2)["bar"];
    assert!(
        bar["bg"] == json!("#00FF00") && bar["axis"].is_null() && near(&bar["x"], 0.0),
        "{bar}"
    );

    let wrong =
        |json: &str| parse_ops(&serde_json::from_str(json).unwrap(), Some("Data")).unwrap_err();
    assert!(
        wrong(r##"{"op":"conditional","range":"A1","type":"dataBar","colors":["#638EC6"],"direction":"up"}"##)
            .contains("direction")
    );
    assert!(
        wrong(r##"{"op":"conditional","range":"A1","type":"dataBar","colors":["#638EC6"],"axis":"left"}"##)
            .contains("axis")
    );
}

#[test]
fn conditional_scales_bars_and_icons_together() {
    // As Excel draws them on the same cells: the scale's fill, the bar, the icon.
    let out = apply(
        BOOK,
        &ops(
            r##"[{"op":"conditional","range":"B2:B5","type":"colorScale","colors":["#F8696B","#63BE7B"]},{"op":"conditional","range":"B2:B5","type":"dataBar","colors":["#D6007B"],"solid":true},{"op":"conditional","range":"B2:B5","type":"iconSet","icons":"3TrafficLights2"}]"##,
        ),
    )
    .unwrap();
    let data = view(&out);
    let sheet = &data["sheets"][0];
    for r in 1..=4u64 {
        let cell = sheet["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["r"] == json!(r) && x["c"] == json!(1))
            .unwrap();
        let css = sheet["styles"][cell["s"].as_u64().unwrap_or(0) as usize]
            .as_str()
            .unwrap();
        assert!(
            css.contains("background:#") && cell.get("bar").is_some() && cell.get("ic").is_some(),
            "{r}: {cell} {css}"
        );
    }
}

#[test]
fn borders_take_the_line_and_the_color_of_the_ribbon() {
    let out = edit(
        r##"[{"op":"format","range":"A2:B3","set":{"border":{"preset":"topDoubleBottom","line":"dashed","color":"#FF0000"}}},{"op":"format","range":"C2","set":{"border":"thickBottom"}}]"##,
    );
    let styles = part(&out, "xl/styles.xml");
    for expected in [
        // The top of the range (the 線のスタイル), its bottom (double), in the 線の色.
        r#"<left/><right/><top style="dashed"><color rgb="FFFF0000"/></top><bottom/>"#,
        r#"<left/><right/><top/><bottom style="double"><color rgb="FFFF0000"/></bottom>"#,
        r#"<left/><right/><top/><bottom style="thick"/>"#,
    ] {
        assert!(styles.contains(expected), "{expected}: {styles}");
    }
    // Automatic again: the line without its color.
    let again = apply(
        &out,
        &ops(r#"[{"op":"format","range":"A2:B2","set":{"border":"top"}}]"#),
    )
    .unwrap();
    let styles = part(&again, "xl/styles.xml");
    assert!(
        styles.contains(r#"<left/><right/><top style="thin"/><bottom/>"#),
        "{styles}"
    );
}

#[test]
fn adjust_values_of_a_shape() {
    // A shape put on a sheet: the page gets its adjust handles, with no values of its own.
    let out = edit(r#"{"op":"shape","shape":"roundRect","at":"A20","width":100,"height":50}"#);
    let objects = view(&out)["sheets"][0]["objects"].clone();
    let shown = objects
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["adjust"]["prst"] == json!("roundRect"))
        .unwrap()
        .clone();
    assert_eq!(shown["adjust"]["adj"], json!({}));
    assert_eq!(shown["adjust"]["ah"][0]["x"], json!(["adj", "0", "50000"]));
    let name = shown["name"].as_str().unwrap().to_string();
    // Its handle dragged: the value in the avLst, as Excel writes it; the others stay.
    let op = |adjust: &str| format!(r#"{{"op":"object","name":"{name}","adjust":{adjust}}}"#);
    let set = apply(&out, &ops(&op(r#"{"adj":30000}"#))).unwrap();
    let doc = part(&set, "xl/drawings/drawing1.xml");
    assert!(
        doc.contains(r#"<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 30000"/></a:avLst></a:prstGeom>"#),
        "{doc}"
    );
    let shown = view(&set)["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["name"] == json!(name))
        .unwrap()["adjust"]["adj"]
        .clone();
    assert_eq!(shown, json!({ "adj": 30000.0 }));
    let again = apply(&set, &ops(&op(r#"{"adj":5000,"adj2":1}"#))).unwrap();
    let doc = part(&again, "xl/drawings/drawing1.xml");
    assert!(doc.contains(r#"<a:avLst><a:gd name="adj" fmla="val 5000"/><a:gd name="adj2" fmla="val 1"/></a:avLst>"#), "{doc}");
    // Not a name of an adjust value, not a number, a picture: refused.
    assert!(
        parse_ops(
            &json!({"op":"object","name":"x","adjust":{"a b":1}}),
            Some("Data")
        )
        .is_err()
    );
    assert!(
        parse_ops(
            &json!({"op":"object","name":"x","adjust":{"adj":"1"}}),
            Some("Data")
        )
        .is_err()
    );
    assert!(
        parse_ops(
            &json!({"op":"object","name":"x","adjust":[1]}),
            Some("Data")
        )
        .is_err()
    );
}

#[test]
fn diagonal_borders_are_added_and_none_clears_them() {
    let out = edit(
        r##"[{"op":"format","range":"A2","set":{"border":"diagonalDown"}},{"op":"format","range":"A2","set":{"border":"diagonalUp"}},{"op":"format","range":"B2","set":{"border":"diagonalUp"}}]"##,
    );
    let styles = part(&out, "xl/styles.xml");
    for expected in [
        r#"<border diagonalUp="1" diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="thin"/></border>"#,
        r#"<border diagonalUp="1"><left/><right/><top/><bottom/><diagonal style="thin"/></border>"#,
    ] {
        assert!(styles.contains(expected), "{expected}: {styles}");
    }
    let mut book = Book::open_bytes(&out).unwrap();
    let a2 = RangeRef::parse("A2").unwrap();
    assert_eq!(
        book.format_of(0, a2, "borders.5.linestyle").unwrap(),
        Some(Val::Num(1.0))
    );
    // 枠なし: the diagonals go too.
    let none = apply(
        &out,
        &ops(r#"[{"op":"format","range":"A2:B2","set":{"border":"none"}}]"#),
    )
    .unwrap();
    let mut book = Book::open_bytes(&none).unwrap();
    for index in ["5", "6"] {
        assert_eq!(
            book.format_of(
                0,
                RangeRef::parse("A2:B2").unwrap(),
                &format!("borders.{index}.linestyle")
            )
            .unwrap(),
            Some(Val::Num(-4142.0))
        );
    }
}

#[test]
fn names_defined_changed_and_deleted() {
    // A new name of a sheet, with a comment: the cells that use it work it out.
    let out =
        edit(r#"{"op":"name","name":"Rate","scope":"Summary","ref":"=0.1","comment":"税率 <%>"}"#);
    assert_eq!(changed(BOOK, &out), ["xl/workbook.xml"]);
    assert!(part(&out, "xl/workbook.xml").contains(
        r#"<definedName name="Total">Data!$D$6</definedName><definedName name="Rate" comment="税率 &lt;%&gt;" localSheetId="1">0.1</definedName></definedNames>"#
    ));
    let used = apply(
        &out,
        &ops(r#"{"op":"set","sheet":"Summary","range":"B1","text":"=Rate*10"}"#),
    )
    .unwrap();
    assert_eq!(cell(&used, "Summary", "B1", Read::Value), "1");
    assert_eq!(
        view(&out)["names"],
        json!([
            { "name": "Items", "ref": "Data!$A$2:$A$5" },
            { "name": "Total", "ref": "Data!$D$6" },
            { "name": "Rate", "ref": "0.1", "sheet": "Summary", "comment": "税率 <%>" },
        ])
    );
    // Renamed and made to refer elsewhere, its comment taken off; then deleted.
    let renamed = apply(&out, &ops(r#"{"op":"name","name":"Tax","ref":"=Data!$D$5","comment":"","old":{"name":"rate","scope":"Summary"}}"#)).unwrap();
    assert!(
        part(&renamed, "xl/workbook.xml")
            .contains(r#"<definedName name="Tax" localSheetId="1">Data!$D$5</definedName>"#)
    );
    // The formulas that use it follow (Summary's own name: there, and as Summary!Rate).
    let uses = apply(&out, &ops(r#"[{"op":"set","sheet":"Summary","range":"B1","text":"=Rate*10"},{"op":"set","sheet":"Data","range":"F1","text":"=Summary!Rate*2"}]"#)).unwrap();
    let both = apply(
        &uses,
        &ops(r#"{"op":"name","name":"Tax","ref":"=0.2","old":{"name":"Rate","scope":"Summary"}}"#),
    )
    .unwrap();
    assert_eq!(cell(&both, "Summary", "B1", Read::Formula), "=Tax*10");
    assert_eq!(cell(&both, "Summary", "B1", Read::Value), "2");
    assert_eq!(cell(&both, "Data", "F1", Read::Formula), "=Summary!Tax*2");
    assert_eq!(cell(&both, "Data", "F1", Read::Value), "0.4");
    let gone = apply(
        &renamed,
        &ops(r#"{"op":"name","delete":true,"name":"Tax","scope":"Summary"}"#),
    )
    .unwrap();
    assert_eq!(
        part(&gone, "xl/workbook.xml"),
        part(BOOK, "xl/workbook.xml")
    );
    // What Excel refuses.
    assert!(
        refused(r#"{"op":"name","name":"items","ref":"=Data!$A$1"}"#).contains("既に存在します")
    );
    assert!(refused(r#"{"op":"name","name":"A1","ref":"=Data!$A$1"}"#).contains("使えません"));
    assert!(refused(r#"{"op":"name","name":"Ok","ref":"=SUM("}"#).contains("参照範囲"));
    assert!(refused(r#"{"op":"name","name":"Ok","scope":"Nope","ref":"=1"}"#).contains("Nope"));
    assert!(refused(r#"{"op":"name","delete":true,"name":"Nope"}"#).contains("Nope"));
    // The same name in a sheet of its own is another name.
    let own = edit(r#"{"op":"name","name":"Items","scope":"Data","ref":"=Data!$B$2"}"#);
    assert!(
        part(&own, "xl/workbook.xml")
            .contains(r#"<definedName name="Items" localSheetId="0">Data!$B$2</definedName>"#)
    );
}

#[test]
fn a_dynamic_array_formula_typed_is_marked_as_one() {
    // (The workbook has no metadata: it is added, as Excel writes it.)
    assert!(parts(BOOK).keys().all(|n| !n.contains("metadata")));
    let out = edit(r#"[{ "op": "set", "range": "H2", "text": "=SEQUENCE(3)" }]"#);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(
        sheet.contains(r#"<c r="H2" cm="1"><f t="array" ref="H2:H4">"#),
        "{sheet}"
    );
    assert!(part(&out, "xl/metadata.xml").contains(r#"fDynamic="1""#));
    assert!(
        part(&out, "xl/_rels/workbook.xml.rels")
            .contains(r#"/sheetMetadata" Target="metadata.xml""#)
    );
    assert!(part(&out, "[Content_Types].xml").contains(r#"<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>"#));
    // Read back, it spills (not a legacy array, `{=...}`).
    assert_eq!(cell(&out, "Data", "H2", Read::Formula2), "=SEQUENCE(3)");
    let mut book = Book::open_bytes(&out).unwrap();
    let data = crate::view::data(&mut book, "x.xlsm", None, None).unwrap();
    assert!(
        data["sheets"][0]["spills"]
            .as_array()
            .unwrap()
            .contains(&json!([1, 7, 3, 7]))
    );
    // A second one uses the metadata added.
    let again = apply(
        &out,
        &ops(r#"[{ "op": "set", "range": "J2", "text": "=SEQUENCE(2)" }]"#),
    )
    .unwrap();
    assert!(part(&again, "xl/worksheets/sheet1.xml").contains(r#"<c r="J2" cm="1">"#));
    assert_eq!(
        part(&again, "xl/_rels/workbook.xml.rels")
            .matches("sheetMetadata")
            .count(),
        1
    );
    // A formula of one value is not an array.
    let one = edit(r#"[{ "op": "set", "range": "H2", "text": "=1+1" }]"#);
    assert!(parts(&one).keys().all(|n| !n.contains("metadata")));
}

#[test]
fn new_controls_get_the_font_given() {
    use crate::activex::Stream;
    // A form control: its VML text and its mirror in the drawing in the font (1/20 pt, 1/100 pt).
    let sample = crate::view::tests::sample();
    let ed = |json: &str| {
        apply(
            &sample,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap(),
        )
        .unwrap()
    };
    let out = ed(
        r#"{"op":"control","control":"button","at":"B20","font":{"name":"Yu Gothic UI","size":10}}"#,
    );
    let all = parts(&out);
    let vml = all
        .iter()
        .filter(|(n, _)| n.ends_with(".vml"))
        .map(|(_, d)| String::from_utf8_lossy(d).into_owned())
        .find(|d| d.contains(">ボタン "))
        .unwrap();
    assert!(
        vml.contains(r##"<font face="Yu Gothic UI" size="200" color="#000000">ボタン "##),
        "{vml}"
    );
    let drawing = all
        .iter()
        .filter(|(n, _)| n.starts_with("xl/drawings/drawing"))
        .map(|(_, d)| String::from_utf8_lossy(d).into_owned())
        .find(|d| d.contains("ボタン "))
        .unwrap();
    assert!(
        drawing.contains(r#"sz="1000" b="0""#)
            && drawing
                .contains(r#"<a:latin typeface="Yu Gothic UI"/><a:ea typeface="Yu Gothic UI"/>"#),
        "{drawing}"
    );
    // (The grid draws it so.)
    let objects = view(&out)["sheets"][0]["objects"].clone();
    let button = objects
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["form"]["font"]["name"] == json!("Yu Gothic UI"))
        .unwrap_or_else(|| panic!("{objects}"));
    assert_eq!(button["form"]["font"]["size"], json!(10.0));
    // Without one: ＭＳ Ｐゴシック 11pt, as before.
    let plain = ed(r#"{"op":"control","control":"checkBox","at":"B20"}"#);
    assert!(parts(&plain).values().any(|d| {
        String::from_utf8_lossy(d)
            .contains("<font face=\"ＭＳ Ｐゴシック\" size=\"220\" color=\"#000000\">チェック ")
    }));

    // An ActiveX control: its `TextProps` (twips, the character set given or Shift_JIS).
    let out = edit(
        r#"{"op":"activeX","control":"label","at":"H18","font":{"name":"Segoe UI","size":10,"charset":1}}"#,
    );
    let st = Stream::read("Label", &parts(&out)["xl/activeX/activeX1.bin"]).unwrap();
    let font = st.font().unwrap();
    assert_eq!(font.string("FontName").as_deref(), Some("Segoe UI"));
    assert_eq!(
        (font.number("FontHeight"), font.number("FontCharSet")),
        (Some(200), Some(1))
    );
    let out = edit(r#"{"op":"activeX","at":"H18","font":{"name":"Yu Gothic UI","size":10}}"#);
    let st = Stream::read("CommandButton", &parts(&out)["xl/activeX/activeX1.bin"]).unwrap();
    let font = st.font().unwrap();
    assert_eq!(font.string("FontName").as_deref(), Some("Yu Gothic UI"));
    // (The character set not given: the workbook's language's, ANSI in this Calibri workbook.)
    assert_eq!(
        (font.number("FontHeight"), font.number("FontCharSet")),
        (Some(200), Some(0))
    );
    // (A spin button has no font: it is made as before.)
    edit(
        r#"{"op":"activeX","control":"spinButton","at":"H18","font":{"name":"Yu Gothic UI","size":10}}"#,
    );

    for bad in [
        json!({"op":"control","at":"A1","font":"Arial"}),
        json!({"op":"control","at":"A1","font":{"name":"Arial"}}),
        json!({"op":"activeX","at":"A1","font":{"name":"Arial","size":10,"bold":true}}),
        json!({"op":"activeX","at":"A1","font":{"name":"Arial","size":10,"charset":300}}),
    ] {
        assert!(parse_ops(&bad, Some("Data")).is_err(), "{bad}");
    }
}

#[test]
fn characters_of_a_cell_get_formats_of_their_own() {
    let runs = r##"[{"t":"赤い"},{"t":"文字","f":{"name":"游ゴシック","size":14,"b":true,"s":true,"color":"#FF0000","u":"single"}},{"t":"²","f":{"va":"superscript"}}]"##;
    let out = edit(&format!(
        r#"{{"op":"set","range":"A12","text":"赤い文字²","runs":{runs}}}"#
    ));
    let sheet = part(&out, SHEET1);
    assert_eq!(
        text_xml(&out, "A12"),
        r#"<r><t>赤い</t></r><r><rPr><b/><u/><strike/><sz val="14"/><color rgb="FFFF0000"/><rFont val="游ゴシック"/><charset val="128"/></rPr><t>文字</t></r><r><rPr><vertAlign val="superscript"/></rPr><t>²</t></r>"#,
        "{sheet}"
    );
    assert_eq!(cell(&out, "Data", "A12", Read::Value), "赤い文字²");
    // The grid is told the runs.
    let mut book = Book::open_bytes(&out).unwrap();
    let view = book.sheet_view(0, 50, 20, None).unwrap();
    let a12 = view["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["r"] == 11 && c["c"] == 0)
        .unwrap()
        .clone();
    assert_eq!(
        a12["rt"],
        json!([
            { "t": "赤い" },
            { "t": "文字", "f": { "name": "游ゴシック", "size": 14.0, "b": true, "s": true, "color": "#FF0000", "u": "single" } },
            { "t": "²", "f": { "va": "superscript" } }
        ])
    );
    // Another cell edited: the cell stays as it is.
    let again = apply(&out, &ops(r#"{"op":"set","range":"B12","text":"x"}"#)).unwrap();
    assert!(text_xml(&again, "A12").contains("<rFont val=\"游ゴシック\"/>"));
    // Copied, moved, rows inserted above it: the runs go with the text.
    let copied = apply(&out, &ops(r#"{"op":"copy","from":"A12","to":"C20"}"#)).unwrap();
    assert!(text_xml(&copied, "C20").starts_with(r#"<r><t>赤い</t></r><r><rPr>"#));
    let moved = apply(&out, &ops(r#"{"op":"move","from":"A12","to":"D21"}"#)).unwrap();
    let m = part(&moved, SHEET1);
    assert!(m.contains(r#"<c r="D21" t="s" s="1">"#), "{m}");
    assert!(text_xml(&moved, "D21").starts_with("<r>"), "{m}");
    let below = apply(&out, &ops(r#"{"op":"insert","range":"1:2"}"#)).unwrap();
    let sheet = part(&below, SHEET1);
    assert!(text_xml(&below, "A14").starts_with("<r>"), "{sheet}");
    // Typed over (without runs), it is plain text; runs of the cell's font alone are too.
    let plain = apply(
        &out,
        &ops(r#"{"op":"set","range":"A12","text":"赤い文字²"}"#),
    )
    .unwrap();
    assert_eq!(text_xml(&plain, "A12"), "<t>赤い文字²</t>");
    let one = apply(
        &out,
        &ops(r#"{"op":"set","range":"A12","text":"ab","runs":[{"t":"a"},{"t":"b"}]}"#),
    )
    .unwrap();
    assert_eq!(text_xml(&one, "A12"), "<t>ab</t>");
    // Only the formats changed: the cell is written again. A formula or a number has none.
    let bold = apply(&out, &ops(r#"{"op":"set","range":"A12","text":"赤い文字²","runs":[{"t":"赤い文字²","f":{"b":true}}]}"#)).unwrap();
    assert_eq!(
        text_xml(&bold, "A12"),
        "<r><rPr><b/></rPr><t>赤い文字²</t></r>"
    );
    let number = edit(
        r#"{"op":"set","range":"A12","text":"12","runs":[{"t":"1","f":{"b":true}},{"t":"2"}]}"#,
    );
    assert!(part(&number, SHEET1).contains(r#"<c r="A12"><v>12</v></c>"#));
    // `'` before the text is not of it.
    let quoted = edit(
        r#"{"op":"set","range":"A12","text":"'12","runs":[{"t":"'1","f":{"b":true}},{"t":"2"}]}"#,
    );
    assert_eq!(
        text_xml(&quoted, "A12"),
        "<r><rPr><b/></rPr><t>1</t></r><r><t>2</t></r>"
    );
    assert!(parse_ops(&json!({ "op": "set", "sheet": "Data", "range": "A1", "text": "a", "runs": [{ "t": "a", "f": { "color": "red" } }] }), None).unwrap_err().contains("color"));
}

/// `BOOK` as Japanese Excel makes it: its default font 游ゴシック (Shift_JIS).
fn japanese_book_bytes() -> Vec<u8> {
    use std::io::Write as _;
    let styles = raw_part(BOOK, "xl/styles.xml").replacen(
        "<name val=\"Calibri\"/><family val=\"2\"/>",
        "<name val=\"游ゴシック\"/><family val=\"2\"/><charset val=\"128\"/>",
        1,
    );
    let mut all = parts(BOOK);
    all.insert("xl/styles.xml".into(), styles.into_bytes());
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in all {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(&data).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn the_language_of_a_workbook_is_its_default_font() {
    assert!(!japanese(&Book::open_bytes(BOOK).unwrap()));
    assert!(japanese(&Book::open_bytes(&japanese_book_bytes()).unwrap()));
    for (font, ja) in [
        ("游ゴシック", true),
        ("ＭＳ Ｐゴシック", true),
        ("Yu Gothic", true),
        ("Meiryo UI", true),
        ("Aptos Narrow", false),
        ("Calibri", false),
        ("맑은 고딕", false),
        ("等线", false),
    ] {
        assert_eq!(japanese_font_name(font), ja, "{font}");
    }
}

#[test]
fn new_controls_and_notes_get_the_fonts_of_the_workbooks_language() {
    use crate::activex::Stream;
    let ja = japanese_book_bytes();
    let on = |bytes: &[u8], json: &str| apply(bytes, &ops(json)).unwrap();
    let font_of = |out: &[u8]| {
        let st = Stream::read("CommandButton", &parts(out)["xl/activeX/activeX1.bin"]).unwrap();
        let f = st.font().unwrap();
        (
            f.string("FontName"),
            f.number("FontHeight"),
            f.number("FontCharSet"),
        )
    };
    let button = r#"{"op":"activeX","at":"H18"}"#;
    assert_eq!(
        font_of(&on(&ja, button)),
        (Some("Yu Gothic UI".into()), Some(200), Some(128))
    );
    assert_eq!(
        font_of(&on(BOOK, button)),
        (Some("Segoe UI".into()), Some(200), Some(0))
    );
    // A form control's text.
    let vml = |out: &[u8]| {
        parts(out)
            .iter()
            .filter(|(n, _)| n.ends_with(".vml"))
            .map(|(_, d)| String::from_utf8_lossy(d).into_owned())
            .collect::<String>()
    };
    let check = r#"{"op":"control","control":"checkBox","at":"B20"}"#;
    assert!(vml(&on(&ja, check)).contains("<font face=\"Yu Gothic UI\" size=\"200\""));
    assert!(vml(&on(BOOK, check)).contains("<font face=\"Segoe UI\" size=\"200\""));
    // A note.
    let note = r#"{"op":"note","at":"A1","text":"x"}"#;
    let comments = |out: &[u8]| {
        parts(out)
            .iter()
            .filter(|(n, _)| n.contains("comments"))
            .map(|(_, d)| String::from_utf8_lossy(d).into_owned())
            .collect::<String>()
    };
    assert!(comments(&on(&ja, note)).contains("<rFont val=\"MS P ゴシック\"/>"));
    let en = comments(&on(BOOK, note));
    assert!(
        en.contains("<rFont val=\"Tahoma\"/>") && !en.contains("ゴシック"),
        "{en}"
    );
}

#[test]
fn line_end_dragged_places_and_flips_it() {
    // An end of a line dragged in the grid: its box and its flips in one edit (and, turned, not
    // turned first).
    let line = |bytes: &[u8]| -> Json {
        let v = view(bytes);
        let objects = v["sheets"][0]["objects"].as_array().unwrap().clone();
        objects
            .into_iter()
            .find(|o| o["name"] == "直線矢印コネクタ 2")
            .unwrap()
    };
    let out = edit(r#"{"op":"shape","shape":"arrow","at":"D12","width":40,"height":20}"#);
    let moved = apply(
        &out,
        &ops(r#"{"op":"object","name":"直線矢印コネクタ 2","at":"B3","width":60,"height":30,"flipH":true,"flipV":false}"#),
    )
    .unwrap();
    let doc = part(&moved, "xl/drawings/drawing1.xml");
    assert!(doc.contains(r#"<a:xfrm flipH="1">"#), "{doc}");
    assert!(doc.contains("<xdr:col>1</xdr:col>"), "{doc}");
    let shown = line(&moved);
    assert_eq!(
        (shown["flipH"].clone(), shown["el"].clone()),
        (json!(true), json!("cxnSp"))
    );
    let turned = apply(
        &out,
        &ops(r#"{"op":"object","name":"直線矢印コネクタ 2","rotation":90}"#),
    )
    .unwrap();
    let back = apply(
        &turned,
        &ops(r#"[{"op":"object","name":"直線矢印コネクタ 2","rotation":0},{"op":"object","name":"直線矢印コネクタ 2","at":"B3","width":60,"height":30,"flipV":true}]"#),
    )
    .unwrap();
    let doc = part(&back, "xl/drawings/drawing1.xml");
    assert!(doc.contains(r#"<a:xfrm flipV="1">"#), "{doc}");
    let shown = line(&back);
    // (60 × 30 px: 45 × 22.5 pt.)
    assert!(
        shown["html"]
            .as_str()
            .unwrap()
            .contains(r#"viewBox="0 0 45 22.5""#),
        "{shown}"
    );
}

#[test]
fn objects_renamed() {
    // A shape of the drawing: its `cNvPr`, with what else the edit changes.
    let added = edit(r#"{"op":"shape","shape":"rect","at":"H18","text":"a"}"#);
    let old = objects(&added, 0)
        .into_iter()
        .map(|o| o.1)
        .rfind(|n| !n.is_empty())
        .unwrap();
    let json = |v: Json| ops(&v.to_string());
    let out = apply(
        &added,
        &json(json!({"op":"object","name":old,"rename":"見出しの枠","at":"B20"})),
    )
    .unwrap();
    let names: Vec<String> = objects(&out, 0).into_iter().map(|o| o.1).collect();
    assert!(
        names.contains(&"見出しの枠".to_string()) && !names.contains(&old),
        "{names:?}"
    );
    // Found by its new name; the name it has: nothing to write.
    let again = apply(
        &out,
        &json(json!({"op":"object","name":"見出しの枠","rename":"見出しの枠"})),
    )
    .unwrap();
    assert_eq!(again, out);
    // Refused: the name of another object (whatever its case), names not so written.
    let other = edit(r#"{"op":"shape","shape":"ellipse","at":"H18"}"#);
    let other = apply(&other, &ops(r#"{"op":"shape","shape":"rect","at":"K18"}"#)).unwrap();
    let two: Vec<String> = objects(&other, 0)
        .into_iter()
        .map(|o| o.1)
        .filter(|n| !n.is_empty())
        .collect();
    let (a, b) = (&two[two.len() - 2], &two[two.len() - 1]);
    let err = apply(
        &other,
        &json(json!({"op":"object","name":a,"rename":b.to_uppercase()})),
    )
    .unwrap_err();
    assert!(err.contains("もう"), "{err}");
    for bad in [
        json!({"op":"object","name":"x","rename":""}),
        json!({"op":"object","name":"x","rename":" x "}),
        json!({"op":"object","name":"x","rename":7}),
    ] {
        assert!(parse_ops(&bad, Some("Data")).is_err(), "{bad}");
    }
    let mut book = Book::open_bytes(&out).unwrap();
    assert!(book.sheet_summary(0).is_ok());
}

#[test]
fn controls_renamed() {
    // An ActiveX control: the sheet's entry and its VML shape, named after it.
    let added = edit(r#"{"op":"activeX","control":"commandButton","at":"H18"}"#);
    let out = apply(
        &added,
        &ops(r#"{"op":"object","name":"CommandButton1","rename":"btnRun"}"#),
    )
    .unwrap();
    assert_eq!(
        changed(&added, &out),
        ["xl/drawings/vmlDrawing1.vml", "xl/worksheets/sheet1.xml"]
    );
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"name="btnRun""#));
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains(r#"id="btnRun""#) && !vml.contains("CommandButton1"),
        "{vml}"
    );
    assert_eq!(
        activex_of(&out, 0),
        [("btnRun".to_string(), "CommandButton".to_string())]
    );
    // Its data is as it was, and it is changed by its new name.
    assert_eq!(
        parts(&out)["xl/activeX/activeX1.bin"],
        parts(&added)["xl/activeX/activeX1.bin"]
    );
    assert!(
        apply(
            &out,
            &ops(r#"{"op":"object","name":"btnRun","text":"実行"}"#)
        )
        .is_ok()
    );
    // VBA knows it by its name: an identifier, one no other object has.
    let no = |json: &str| apply(&added, &ops(json)).unwrap_err();
    assert!(
        no(r#"{"op":"object","name":"CommandButton1","rename":"実行 ボタン"}"#).contains("VBA")
    );
    assert!(no(r#"{"op":"object","name":"CommandButton1","rename":"1st"}"#).contains("VBA"));
    let two = apply(
        &added,
        &ops(r#"{"op":"activeX","control":"checkBox","at":"H22"}"#),
    )
    .unwrap();
    let err = apply(
        &two,
        &ops(r#"{"op":"object","name":"CommandButton1","rename":"checkbox1"}"#),
    )
    .unwrap_err();
    assert!(err.contains("もう"), "{err}");

    // Where Excel 2010 keeps controls: the entry, and the mirror in the drawing where it has
    // one; with the other changes of the edit.
    let sample = crate::view::tests::sample();
    let ed = |bytes: &[u8], json: &str| {
        apply(
            bytes,
            &parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap(),
        )
    };
    let out = ed(
        &sample,
        r#"{"op":"object","name":"CommandButton1","rename":"cmdSend","at":"B20"}"#,
    )
    .unwrap();
    let names: Vec<String> = activex_of(&out, 0).into_iter().map(|n| n.0).collect();
    assert_eq!(names, ["cmdSend"]);
    assert!(!part(&out, "xl/worksheets/sheet1.xml").contains(r#"name="CommandButton1""#));
    // A form control named in the sheet.
    let form = controls_of(&sample, 0)
        .into_iter()
        .map(|c| c.0)
        .find(|n| !n.is_empty() && n != "CommandButton1");
    if let Some(form) = form {
        let out = apply(
            &sample,
            &parse_ops(
                &json!({"op":"object","name":form,"rename":"実行 ボタン"}),
                Some("Sheet1"),
            )
            .unwrap(),
        )
        .unwrap();
        let names: Vec<String> = controls_of(&out, 0).into_iter().map(|c| c.0).collect();
        assert!(
            names.contains(&"実行 ボタン".to_string()) && !names.contains(&form),
            "{names:?}"
        );
    }
    // In VML alone (XlsxWriter's button): written as Excel 2010 saves it, which keeps its name.
    let out = apply(
        BOOK,
        &ops(r#"{"op":"object","shape":1025,"rename":"実行"}"#),
    )
    .unwrap();
    assert_eq!(controls_of(&out, 0)[0].0, "実行");
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"name="実行">"#));
}

/// Objects found by their text, the cell they start in, a range and their order (names can be
/// the same: copies keep theirs), and duplicated as Excel's 複製 makes them.
#[test]
fn objects_found_by_what_they_show_and_duplicated() {
    let made = edit(
        r#"[{"op":"shape","sheet":"Summary","shape":"rect","at":"B2","width":96,"height":40,"text":"No.1"},
            {"op":"shape","sheet":"Summary","shape":"ellipse","at":"B6","text":"No.2"},
            {"op":"object","sheet":"Summary","name":"楕円 2","rename":"印"},
            {"op":"duplicate","sheet":"Summary","name":"印","at":"E6"},
            {"op":"duplicate","sheet":"Summary","name":"正方形/長方形 1"}]"#,
    );
    // A copy of an object with Excel's name gets Excel's name with its number (the smallest free
    // id), one with a name of its own keeps it; the copy goes 16 pixels right and down.
    let shapes = objects(&made, 1);
    let names: Vec<&str> = shapes.iter().map(|s| s.1.as_str()).collect();
    assert_eq!(names, ["正方形/長方形 1", "印", "印", "正方形/長方形 4"]);
    assert_eq!(shapes[2].2, json!([4, 0.0, 5, 0.0]));
    assert_eq!(shapes[3].2, json!([1, 16.0, 1, 16.0]));
    let drawing = part(&made, "xl/drawings/drawing2.xml");
    assert!(
        drawing.contains(r#"<xdr:cNvPr id="5" name="正方形/長方形 4"/>"#),
        "{drawing}"
    );
    assert!(drawing.matches("<a:t>No.2</a:t>").count() == 2, "{drawing}");

    // By text; by the cell it starts in; by order.
    let by_text = apply(&made, &ops(r##"{"op":"object","sheet":"Summary","find":{"text":"No.1","nth":2},"fill":"#FF0000"}"##)).unwrap();
    let d = part(&by_text, "xl/drawings/drawing2.xml");
    assert_eq!(d.matches("FF0000").count(), 1, "{d}");
    assert!(
        d.rfind("FF0000").unwrap() > d.find("正方形/長方形 4").unwrap(),
        "{d}"
    );
    let by_cell = apply(
        &made,
        &ops(r#"{"op":"object","sheet":"Summary","find":{"name":"印","at":"E6"},"delete":true}"#),
    )
    .unwrap();
    assert_eq!(objects(&by_cell, 1)[1].2, json!([1, 0.0, 5, 0.0]));
    assert_eq!(objects(&by_cell, 1).len(), 3);
    let renamed = apply(&made, &ops(r#"{"op":"object","sheet":"Summary","find":{"name":"印","in":"D1:F9"},"rename":"写し"}"#)).unwrap();
    let names: Vec<String> = objects(&renamed, 1).into_iter().map(|s| s.1).collect();
    assert_eq!(names, ["正方形/長方形 1", "印", "写し", "正方形/長方形 4"]);

    // Several match: they are listed; none: said so.
    let many = apply(
        &made,
        &ops(r#"{"op":"object","sheet":"Summary","find":{"name":"印"},"delete":true}"#),
    )
    .unwrap_err();
    assert!(
        many.contains("2 個") && many.contains("左上 B6") && many.contains("左上 E6"),
        "{many}"
    );
    let none = apply(
        &made,
        &ops(r#"{"op":"object","sheet":"Summary","find":{"text":"No.9"},"delete":true}"#),
    )
    .unwrap_err();
    assert!(none.contains("ありません"), "{none}");
    assert!(
        apply(
            &made,
            &ops(r#"{"op":"object","sheet":"Summary","find":{"name":"印","nth":3},"delete":true}"#)
        )
        .unwrap_err()
        .contains("2 個")
    );
    // A control is not duplicated here.
    let control = apply(BOOK, &ops(r#"{"op":"duplicate","name":"Button 1"}"#)).unwrap_err();
    assert!(
        control.contains("コントロール") || control.contains("ありません"),
        "{control}"
    );
}

#[test]
fn duplicates_removed_and_rows_filtered_by_criteria() {
    // The rows of the same 数量 (C) go after the first; the rows under the range stay.
    let out = edit(
        r#"[{"op":"set","range":"C3","text":"3"},{"op":"removeDuplicates","range":"A1:C5","columns":["C"],"header":true}]"#,
    );
    assert_eq!(
        cells(&out, "Data", "A2:A5", Read::Value),
        [["りんご"], ["ぶどう"], ["もも"], [""]]
    );
    assert_eq!(cell(&out, "Data", "A6", Read::Value), "合計");
    // In place: the rows that do not pass are hidden, the sheet is in filter mode, and Excel's
    // names say where the list and the criteria are.
    let out = edit(
        r#"[{"op":"filter","off":true},{"op":"values","sheet":"Summary","at":"D1","rows":[["単価"],[">=300"]]},{"op":"advancedFilter","range":"A1:D5","criteria":"Summary!D1:D2"}]"#,
    );
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(
        sheet.contains("<sheetPr codeName=\"Sheet1\" filterMode=\"1\"/>"),
        "{sheet}"
    );
    let hidden = |doc: &str, r: u32| {
        doc.split("<row ").any(|row| {
            row.starts_with(&format!("r=\"{r}\""))
                && row
                    .split('>')
                    .next()
                    .is_some_and(|t| t.contains("hidden=\"1\""))
        })
    };
    assert!(hidden(&sheet, 2) && hidden(&sheet, 3) && !hidden(&sheet, 4) && !hidden(&sheet, 5));
    let workbook = part(&out, "xl/workbook.xml");
    assert!(workbook.contains(r#"<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$D$5</definedName>"#), "{workbook}");
    assert!(workbook.contains(
        r#"<definedName name="_xlnm.Criteria" localSheetId="0">Summary!$D$1:$D$2</definedName>"#
    ));
    assert_eq!(view(&out)["sheets"][0]["advancedFilter"], json!(true));
    // クリア: the rows show again, the sheet is no longer in filter mode.
    let all = apply(&out, &ops(r#"{"op":"showAll"}"#)).unwrap();
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    assert!(!hidden(&sheet, 2) && !hidden(&sheet, 3) && !sheet.contains("filterMode"));
    assert_eq!(view(&all)["sheets"][0]["advancedFilter"], Json::Null);
    // Copied elsewhere, the same rows once.
    let out = edit(
        r#"[{"op":"set","range":"A3","text":"りんご"},{"op":"advancedFilter","range":"A1:A5","copyTo":"H12","unique":true}]"#,
    );
    assert_eq!(
        cells(&out, "Data", "H12:H16", Read::Value),
        [["品名"], ["りんご"], ["ぶどう"], ["もも"], [""]]
    );
    assert!(part(&out, "xl/workbook.xml").contains(
        r#"<definedName name="_xlnm.Extract" localSheetId="0">Data!$H$12</definedName>"#
    ));
}

#[test]
fn the_view_the_print_area_and_the_page_breaks_of_a_sheet() {
    // The page break preview at 60% (the normal view keeps its 100%), without gridlines and
    // headings.
    let out = edit(r#"{"op":"view","view":"pageBreakPreview","gridlines":false,"headings":false}"#);
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert!(doc.contains(r#"<sheetView tabSelected="1" workbookViewId="0" zoomScaleNormal="100" view="pageBreakPreview" zoomScale="60" zoomScaleSheetLayoutView="60" showGridLines="0" showRowColHeaders="0"/>"#), "{doc}");
    let sheet = &view(&out)["sheets"][0];
    assert_eq!(sheet["view"], json!("pageBreakPreview"));
    assert_eq!(sheet["zoom"], json!(60));
    assert_eq!(sheet["gridLines"], json!(false));
    assert_eq!(sheet["headings"], json!(false));
    // Zoomed to 80, back to the normal view: 100% again, and 80% kept for the preview.
    let back = apply(
        &out,
        &ops(r#"[{"op":"view","zoom":80},{"op":"view","view":"normal","gridlines":true}]"#),
    )
    .unwrap();
    let doc = part(&back, "xl/worksheets/sheet1.xml");
    assert!(doc.contains(r#"<sheetView tabSelected="1" workbookViewId="0" zoomScaleSheetLayoutView="80" showRowColHeaders="0"/>"#), "{doc}");
    assert!(parse_ops(&json!({"op":"view","zoom":500}), Some("Data")).is_err());
    // The print area: Excel's name of the sheet; cleared, it goes.
    let out = edit(r#"{"op":"printArea","range":"A1:D6 F1:F3"}"#);
    let workbook = part(&out, "xl/workbook.xml");
    assert!(workbook.contains(r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$D$6,Data!$F$1:$F$3</definedName>"#), "{workbook}");
    let areas = &view(&out)["sheets"][0]["pages"]["areas"];
    assert_eq!(
        (areas[0]["r2"].clone(), areas[1]["c1"].clone()),
        (json!(5), json!(5))
    );
    let off = apply(&out, &ops(r#"{"op":"printArea","off":true}"#)).unwrap();
    assert!(!part(&off, "xl/workbook.xml").contains("Print_Area"));
    // A page break above and left of B4, then the one above it taken away.
    let out = edit(r#"{"op":"pageBreak","at":"B4"}"#);
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert!(doc.contains(r#"<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks><colBreaks count="1" manualBreakCount="1"><brk id="1" max="1048575" man="1"/></colBreaks>"#), "{doc}");
    let pages = &view(&out)["sheets"][0]["pages"];
    assert_eq!(pages["areas"][0]["rows"], json!([3]));
    assert_eq!(pages["manualCols"], json!([1]));
    let less = apply(&out, &ops(r#"{"op":"pageBreak","at":"A4","off":true}"#)).unwrap();
    let doc = part(&less, "xl/worksheets/sheet1.xml");
    assert!(!doc.contains("rowBreaks") && doc.contains("<colBreaks"));
    let none = apply(&out, &ops(r#"{"op":"pageBreak","reset":true}"#)).unwrap();
    assert!(!part(&none, "xl/worksheets/sheet1.xml").contains("Breaks"));
}

/// The workbook with links to other workbooks (`tests/data/links`), in a folder of its own.
fn links_book(name: &str) -> (std::path::PathBuf, Vec<u8>) {
    let from = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data/links");
    let dir = std::env::temp_dir().join(format!("ras-patch-links-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    for f in ["links.xlsx", "src.xlsx", "src2.xlsx"] {
        std::fs::copy(from.join(f), dir.join(f)).unwrap();
    }
    let bytes = std::fs::read(dir.join("links.xlsx")).unwrap();
    (dir, bytes)
}

fn link_ops(json: &str, dir: &std::path::Path) -> Vec<Op> {
    let mut ops = parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap();
    in_folder(&mut ops, dir);
    ops
}

#[test]
fn external_links_broken_and_changed_as_excel_does() {
    let (dir, bytes) = links_book("edit");
    // Broken: the formulas that use the link are their values, the name that refers to it
    // refers to #REF!, and it goes; the formulas of the other one name it [1] now.
    let out = apply(
        &bytes,
        &link_ops(
            r#"{"op":"externalLink","action":"break","link":"src.xlsx"}"#,
            &dir,
        ),
    )
    .unwrap();
    assert_eq!(
        cells(&out, "Sheet1", "A1:A2", Read::Formula),
        [["10"], ["21"]]
    );
    assert_eq!(cell(&out, "Sheet1", "A4", Read::Formula), "=A1+5");
    assert_eq!(crate::external::link_parts(&out).len(), 1);
    assert!(part(&out, "xl/workbook.xml").contains(">#REF!</definedName>"));
    assert!(part(&out, SHEET1).contains("<f>[1]Sheet1!A1</f>"));
    assert!(!parts(&out).keys().any(|k| k.contains("externalLink1.xml")));
    assert!(!part(&out, "[Content_Types].xml").contains("externalLink1.xml"));
    // The other one: no link is left.
    let out = apply(
        &out,
        &link_ops(
            r#"{"op":"externalLink","action":"break","link":"src2.xlsx"}"#,
            &dir,
        ),
    )
    .unwrap();
    assert!(crate::external::link_parts(&out).is_empty());
    assert!(!part(&out, "xl/workbook.xml").contains("externalReferences"));
    // Changed to the other workbook: one link, the values read from it.
    let out = apply(
        &bytes,
        &link_ops(
            r#"{"op":"externalLink","action":"change","link":"src.xlsx","to":"src2.xlsx"}"#,
            &dir,
        ),
    )
    .unwrap();
    assert_eq!(crate::external::link_parts(&out).len(), 1);
    assert_eq!(
        cells(&out, "Sheet1", "A1:A4", Read::Value2),
        [["100"], ["201"], ["300"], ["105"]]
    );
    assert!(part(&out, SHEET1).contains("<f>[1]Sheet1!A1*2+1</f>"));
    // A link it does not have.
    let err = apply(
        &bytes,
        &link_ops(
            r#"{"op":"externalLink","action":"update","link":"nope.xlsx"}"#,
            &dir,
        ),
    )
    .unwrap_err();
    assert!(err.contains("nope.xlsx"), "{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn the_window_split_as_excel_splits_it() {
    let out = edit(r#"{"op":"split","at":"C4"}"#);
    let sheet = part(&out, SHEET1);
    assert!(sheet.contains("<pane xSplit="), "{sheet}");
    assert!(!sheet.contains("state="), "{sheet}");
    let w = Book::open_bytes(&out).unwrap().window_of(0).unwrap();
    assert_eq!(
        (w["split"].clone(), w["frozen"].clone()),
        (json!(true), json!(false))
    );
    assert_eq!(
        (w["splitRow"].clone(), w["splitColumn"].clone()),
        (json!(3), json!(2))
    );
    let out = apply(&out, &ops(r#"{"op":"split","off":true}"#)).unwrap();
    assert!(!part(&out, SHEET1).contains("<pane"));
}

/// Whether the tag that starts with `start` has the attributes `attrs` (in any order).
fn tag_has(doc: &str, start: &str, attrs: &[&str]) -> bool {
    doc.find(start).is_some_and(|at| {
        let tag = &doc[at..at + doc[at..].find('>').unwrap_or(0)];
        attrs.iter().all(|a| tag.contains(a))
    })
}

#[test]
fn rows_and_columns_grouped_and_their_details_hidden() {
    // Rows 2:5 under the total of row 6, and columns B:C; written as Excel writes them.
    let out = edit(
        r#"[{"op":"group","range":"2:5"},{"op":"group","range":"3:4"},{"op":"group","range":"B:C"}]"#,
    );
    let doc = part(&out, "xl/worksheets/sheet1.xml");
    assert!(
        doc.contains(
            r#"<sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.45" outlineLevelCol="1" outlineLevelRow="2"/>"#
        ),
        "{doc}"
    );
    assert!(doc.contains(r#"<row r="2" outlineLevel="1">"#), "{doc}");
    assert!(doc.contains(r#"<row r="3" outlineLevel="2">"#), "{doc}");
    assert!(
        doc.contains(r#"<col min="2" max="3" width="9" outlineLevel="1"/>"#),
        "{doc}"
    );
    let sheet = &view(&out)["sheets"][0];
    assert_eq!(
        sheet["outline"]["rows"],
        json!([[1, 1, 0], [2, 2, 0], [3, 2, 0], [4, 1, 0]])
    );
    assert_eq!(sheet["outline"]["cols"], json!([[1, 1, 0], [2, 1, 0]]));
    // The details of row 6 hidden, and those of row 5 from a row of its group; shown again.
    let shut = apply(&out, &ops(r#"{"op":"outline","range":"6:6","show":false}"#)).unwrap();
    let doc = part(&shut, "xl/worksheets/sheet1.xml");
    assert!(
        tag_has(
            &doc,
            r#"<row r="2""#,
            &[r#"hidden="1""#, r#"outlineLevel="1""#]
        ),
        "{doc}"
    );
    assert!(
        tag_has(
            &doc,
            r#"<row r="5""#,
            &[r#"hidden="1""#, r#"outlineLevel="1""#]
        ),
        "{doc}"
    );
    assert!(doc.contains(r#"<row r="6" collapsed="1">"#), "{doc}");
    assert_eq!(view(&shut)["sheets"][0]["rowHeights"][2], json!(0.0));
    let open = apply(&shut, &ops(r#"{"op":"outline","range":"6:6","show":true}"#)).unwrap();
    assert_eq!(
        view(&open)["sheets"][0]["outline"],
        view(&out)["sheets"][0]["outline"]
    );
    assert!(!part(&open, "xl/worksheets/sheet1.xml").contains("hidden"));
    let inner = apply(&out, &ops(r#"{"op":"outline","range":"3:3","show":false}"#)).unwrap();
    let doc = part(&inner, "xl/worksheets/sheet1.xml");
    assert!(doc.contains(r#"<row r="2" outlineLevel="1">"#), "{doc}");
    assert!(
        tag_has(
            &doc,
            r#"<row r="4""#,
            &[r#"hidden="1""#, r#"outlineLevel="2""#]
        ),
        "{doc}"
    );
    assert!(
        tag_has(
            &doc,
            r#"<row r="5""#,
            &[r#"outlineLevel="1""#, r#"collapsed="1""#]
        ),
        "{doc}"
    );
    let levels = apply(
        &out,
        &ops(r#"{"op":"outline","rowLevels":2,"columnLevels":1}"#),
    )
    .unwrap();
    let doc = part(&levels, "xl/worksheets/sheet1.xml");
    assert!(doc.contains(r#"<row r="2" outlineLevel="1">"#), "{doc}");
    assert!(
        tag_has(
            &doc,
            r#"<row r="3""#,
            &[r#"hidden="1""#, r#"outlineLevel="2""#]
        ),
        "{doc}"
    );
    assert!(
        tag_has(
            &doc,
            r#"<row r="5""#,
            &[r#"outlineLevel="1""#, r#"collapsed="1""#]
        ),
        "{doc}"
    );
    assert!(
        tag_has(
            &doc,
            r#"<col min="2" max="3""#,
            &[r#"hidden="1""#, r#"outlineLevel="1""#]
        ),
        "{doc}"
    );
    assert!(
        tag_has(
            &doc,
            r#"<col min="4" max="4""#,
            &[r#"style="1""#, r#"collapsed="1""#]
        ),
        "{doc}"
    );
    // The summaries above and to the left; a level given; the outline cleared.
    let above = apply(&out, &ops(r#"[{"op":"outline","summaryBelow":false,"summaryRight":false},{"op":"outline","range":"8:9","level":3}]"#)).unwrap();
    let doc = part(&above, "xl/worksheets/sheet1.xml");
    assert!(
        doc.contains(
            r#"<sheetPr codeName="Sheet1"><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr>"#
        ),
        "{doc}"
    );
    assert!(
        doc.contains(r#"<row r="8" outlineLevel="2">"#)
            && doc.contains(r#"<row r="9" outlineLevel="2"/>"#),
        "{doc}"
    );
    let sheet = &view(&above)["sheets"][0];
    assert_eq!(
        (
            sheet["outline"]["below"].clone(),
            sheet["outline"]["right"].clone()
        ),
        (json!(false), json!(false))
    );
    let shut = apply(
        &above,
        &ops(r#"{"op":"outline","range":"A:A","show":false}"#),
    )
    .unwrap();
    assert_eq!(
        view(&shut)["sheets"][0]["outline"]["cols"][0],
        json!([0, 0, 1])
    );
    let clear = apply(&above, &ops(r#"{"op":"outline","clear":true}"#)).unwrap();
    let doc = part(&clear, "xl/worksheets/sheet1.xml");
    assert!(!doc.contains("outlineLevel"), "{doc}");
    assert_eq!(view(&clear)["sheets"][0]["outline"], json!(null));
    // What cannot be done says why.
    assert!(refused(r#"{"op":"ungroup","range":"2:5"}"#).contains("グループ化されていない"));
    assert!(refused(r#"{"op":"outline","range":"9:9","show":false}"#).contains("集計行"));
    assert!(parse_ops(&json!({"op":"group","range":"A1:B2"}), Some("Data")).is_err());
    assert!(parse_ops(&json!({"op":"outline","rowLevels":9}), Some("Data")).is_err());
    assert!(parse_ops(&json!({"op":"outline"}), Some("Data")).is_err());
}

#[test]
fn charts_put_on_a_sheet_and_changed() {
    // A clustered column chart of the data, as Excel's ribbon makes it: the first row the names
    // of its series, the first column its categories; where it is asked, 480 × 288 pixels.
    let out = edit(r#"{"op":"chart","source":"A1:C5","at":"G2"}"#);
    assert_eq!(
        changed(BOOK, &out),
        [
            "[Content_Types].xml",
            "xl/charts/chart2.xml",
            "xl/drawings/_rels/drawing1.xml.rels",
            "xl/drawings/drawing1.xml",
        ]
    );
    let doc = part(&out, "xl/charts/chart2.xml");
    assert!(
        doc.contains(r#"<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>"#),
        "{doc}"
    );
    assert!(doc.contains(r#"<c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>単価</c:v></c:pt></c:strCache></c:strRef></c:tx>"#), "{doc}");
    assert!(
        doc.contains(r#"<c:cat><c:strRef><c:f>Data!$A$2:$A$5</c:f>"#),
        "{doc}"
    );
    assert!(doc.contains(r#"<c:val><c:numRef><c:f>Data!$C$2:$C$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/><c:pt idx="0"><c:v>3</c:v></c:pt>"#), "{doc}");
    assert!(part(&out, "[Content_Types].xml").contains(r#"<Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#));
    let sheet = &view(&out)["sheets"][0];
    let chart = sheet["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["name"] == "グラフ 2")
        .expect("the chart");
    assert_eq!(chart["chart"]["model"]["type"], json!("column"));
    assert_eq!(
        chart["chart"]["model"]["series"][1]["values"],
        json!("Data!$C$2:$C$5")
    );
    assert_eq!(chart["chart"]["model"]["title"], json!(true));
    assert_eq!(chart["chart"]["model"]["legend"], json!("bottom"));
    assert_eq!(
        (chart["from"][0].clone(), chart["from"][2].clone()),
        (json!(6), json!(1))
    );
    assert_eq!(
        chart["chart"]["groups"][0]["series"][0]["val"],
        json!([120.0, 80.0, 500.0, 300.0])
    );
    // Changed: a line chart of the rows, with a title and without a legend; by the name VBA
    // has for it too.
    let line = apply(&out, &ops(r#"[{"op":"chart","chart":"グラフ 2","type":"lineMarkers","plotBy":"rows","source":"A1:C3","title":"売上 & 数量"},{"op":"chart","chart":"Chart 2","legend":false}]"#)).unwrap();
    assert_eq!(changed(&out, &line), ["xl/charts/chart2.xml"]);
    let shown = view(&line);
    let model = &shown["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["name"] == "グラフ 2")
        .unwrap()["chart"]["model"];
    assert_eq!(model["type"], json!("lineMarkers"));
    assert_eq!(
        model["series"],
        json!([
            { "name": "Data!$A$2", "categories": "Data!$B$1:$C$1", "values": "Data!$B$2:$C$2" },
            { "name": "Data!$A$3", "categories": "Data!$B$1:$C$1", "values": "Data!$B$3:$C$3" },
        ])
    );
    assert_eq!(model["title"], json!("売上 & 数量"));
    assert_eq!(model["legend"], json!(null));
    // Moved and deleted as the other objects are: its part goes with it.
    let moved = apply(
        &line,
        &ops(r#"{"op":"object","name":"グラフ 2","at":"A12"}"#),
    )
    .unwrap();
    assert_eq!(changed(&line, &moved), ["xl/drawings/drawing1.xml"]);
    let gone = apply(
        &line,
        &ops(r#"{"op":"object","name":"グラフ 2","delete":true}"#),
    )
    .unwrap();
    assert!(!parts(&gone).contains_key("xl/charts/chart2.xml"));
    // What cannot be made says why.
    assert!(refused(r#"{"op":"chart","at":"G2"}"#).contains("source"));
    assert!(
        refused(r#"{"op":"chart","chart":"なし","type":"line"}"#)
            .contains("グラフ `なし` はありません")
    );
    assert!(
        parse_ops(
            &json!({"op":"chart","type":"cone","source":"A1:B2"}),
            Some("Data")
        )
        .is_err()
    );
    assert!(
        parse_ops(
            &json!({"op":"chart","source":"A1:B2","legend":"middle"}),
            Some("Data")
        )
        .is_err()
    );
}

#[test]
fn texts_taken_apart_into_columns() {
    // The texts of a column at their commas: numbers and dates are read as typed, an empty
    // field clears its cell.
    let typed = r#"[{"op":"values","at":"G1","rows":[["a,b"],["1,2026/1/2,x"],["p,,q"]]},{"op":"set","range":"H3","text":"old"}]"#;
    let with = apply(BOOK, &ops(typed)).unwrap();
    let out = apply(
        &with,
        &ops(r#"{"op":"textToColumns","range":"G1:G3","comma":true}"#),
    )
    .unwrap();
    assert_eq!(
        cells(&out, "Data", "G1:I3", Read::Text),
        [["a", "b", ""], ["1", "2026/1/2", "x"], ["p", "", "q"]]
    );
    assert_eq!(
        cells(&out, "Data", "H2:H2", Read::NumberFormat),
        [["m/d/yyyy"]]
    );
    // To another place, as texts, at fixed widths.
    let fixed = apply(&with, &ops(r#"{"op":"textToColumns","range":"G2","to":"K5","fixedWidth":[2],"formats":["text","skip"]}"#)).unwrap();
    assert_eq!(cells(&fixed, "Data", "K5:L5", Read::Value), [["1,", ""]]);
    assert_eq!(
        cells(&fixed, "Data", "G2:G2", Read::Value),
        [["1,2026/1/2,x"]]
    );
    assert_eq!(cells(&fixed, "Data", "K5:K5", Read::NumberFormat), [["@"]]);
    // One column at a time; something to take apart; a way to do it.
    assert!(refused(r#"{"op":"textToColumns","range":"A1:B5","comma":true}"#).contains("1 列だけ"));
    assert!(
        refused(r#"{"op":"textToColumns","range":"T1:T5","comma":true}"#)
            .contains("データが選択されていません")
    );
    assert!(parse_ops(&json!({"op":"textToColumns","range":"A1:A5"}), Some("Data")).is_err());
    assert!(
        parse_ops(
            &json!({"op":"textToColumns","range":"A1:A5","other":"ab"}),
            Some("Data")
        )
        .is_err()
    );
}

#[test]
fn the_page_setup_is_written_as_excel_writes_it() {
    let sheet = |bytes: &[u8]| part(bytes, "xl/worksheets/sheet1.xml");
    let names = |bytes: &[u8]| {
        let wb = part(bytes, "xl/workbook.xml");
        match (wb.find("<definedNames>"), wb.find("</definedNames>")) {
            (Some(a), Some(b)) => wb[a..b].to_string(),
            _ => String::new(),
        }
    };
    let out = apply(
        BOOK,
        &ops(r#"{"op":"pageSetup","orientation":"landscape","paperSize":"a3","fitToPages":{"wide":1,"tall":0},"margins":{"left":2.54,"right":1,"unit":"cm"},"centerHorizontally":true,"printGridlines":true,"order":"overThenDown","blackAndWhite":true,"firstPageNumber":3,"header":{"center":"&A","right":"&P / &N"},"footer":"&L&D&R&F","titleRows":"1:2","titleColumns":"A:A"}"#),
    )
    .unwrap();
    let xml = sheet(&out);
    assert!(xml.contains(r#"<pageSetUpPr fitToPage="1"/>"#), "{xml}");
    assert!(
        xml.contains(r#"<printOptions horizontalCentered="1" gridLines="1"/>"#),
        "{xml}"
    );
    assert!(
        tag_has(
            &xml,
            "<pageMargins",
            &[
                r#"left="1""#,
                r#"right="0.39370078740157477""#,
                r#"top="0.75""#,
                r#"footer="0.3""#
            ]
        ),
        "{xml}"
    );
    assert!(
        tag_has(
            &xml,
            "<pageSetup ",
            &[
                r#"paperSize="8""#,
                r#"orientation="landscape""#,
                r#"fitToHeight="0""#,
                r#"pageOrder="overThenDown""#,
                r#"blackAndWhite="1""#,
                r#"firstPageNumber="3""#,
                r#"useFirstPageNumber="1""#
            ]
        ),
        "{xml}"
    );
    assert!(!xml.contains("fitToWidth"), "{xml}");
    assert!(xml.contains("<headerFooter><oddHeader>&amp;C&amp;A&amp;R&amp;P / &amp;N</oddHeader><oddFooter>&amp;L&amp;D&amp;R&amp;F</oddFooter></headerFooter>"), "{xml}");
    assert!(
        names(&out).contains(r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$A:$A,Data!$1:$2</definedName>"#),
        "{}",
        names(&out)
    );
    // In the order of a sheet's elements: after the cells.
    let at = |name: &str| xml.find(&format!("<{name}")).unwrap_or(usize::MAX);
    assert!(
        at("sheetData") < at("printOptions")
            && at("printOptions") < at("pageMargins")
            && at("pageMargins") < at("pageSetup ")
            && at("pageSetup ") < at("headerFooter"),
        "{xml}"
    );
    // Read back.
    let book = Book::open_bytes(&out).unwrap();
    let p = book.page_setup(0).unwrap();
    assert_eq!(p["orientation"], "landscape");
    assert_eq!(
        (p["fit"].clone(), p["fitWide"].clone(), p["fitTall"].clone()),
        (json!(true), json!(1), json!(0))
    );
    assert_eq!(p["header"], json!(["", "&A", "&P / &N"]));
    assert_eq!(p["titleRows"], json!([0, 1]));
    assert_eq!(p["titleColumns"], json!([0, 0]));
    // Each setting taken back: what is as a new sheet has it is not written.
    let back = apply(
        &out,
        &ops(r#"{"op":"pageSetup","scale":100,"margins":"normal","centerHorizontally":false,"printGridlines":false,"order":"downThenOver","blackAndWhite":false,"firstPageNumber":"auto","header":false,"footer":{"left":"","right":""},"titleRows":false,"titleColumns":false}"#),
    )
    .unwrap();
    let xml = sheet(&back);
    assert!(
        !xml.contains("pageSetUpPr")
            && !xml.contains("printOptions")
            && !xml.contains("headerFooter"),
        "{xml}"
    );
    assert!(
        tag_has(&xml, "<pageMargins", &[r#"left="0.7""#, r#"right="0.7""#]),
        "{xml}"
    );
    assert!(
        !xml.contains("blackAndWhite")
            && !xml.contains("pageOrder")
            && !xml.contains("firstPageNumber")
            && !xml.contains("scale="),
        "{xml}"
    );
    assert!(!names(&back).contains("Print_Titles"), "{}", names(&back));
    // A scale on a sheet that says nothing of its paper names A4 (Excel would read Letter).
    let scaled = apply(BOOK, &ops(r#"{"op":"pageSetup","scale":65}"#)).unwrap();
    assert!(
        tag_has(
            &sheet(&scaled),
            "<pageSetup ",
            &[r#"paperSize="9""#, r#"scale="65""#]
        ),
        "{}",
        sheet(&scaled)
    );
    // One section of a header set again comes after the others, as Excel keeps it.
    let twice = apply(
        &out,
        &ops(r#"{"op":"pageSetup","header":{"center":"top&Rright now"}}"#),
    )
    .unwrap();
    assert!(
        sheet(&twice).contains("<oddHeader>&amp;R&amp;P / &amp;Nright now&amp;Ctop</oddHeader>"),
        "{}",
        sheet(&twice)
    );
    // What it does not take.
    for bad in [
        r#"{"op":"pageSetup"}"#,
        r#"{"op":"pageSetup","scale":5}"#,
        r#"{"op":"pageSetup","scale":80,"fitToPages":{"wide":1}}"#,
        r#"{"op":"pageSetup","paperSize":"a9"}"#,
        r#"{"op":"pageSetup","orientation":"sideways"}"#,
        r#"{"op":"pageSetup","margins":{"inner":1}}"#,
        r#"{"op":"pageSetup","titleRows":"A:B"}"#,
        r#"{"op":"pageSetup","titleColumns":"1:2"}"#,
        r#"{"op":"pageSetup","firstPageNumber":-1}"#,
    ] {
        let o: Json = serde_json::from_str(bad).unwrap();
        assert!(parse_ops(&o, Some("Data")).is_err(), "{bad}");
    }
    let long = format!(
        r#"{{"op":"pageSetup","header":{{"center":"{}"}}}}"#,
        "x".repeat(260)
    );
    assert!(refused(&long).contains("255"));
}

#[test]
fn a_page_break_dragged_to_another_row() {
    // A sheet of 120 rows of 18.75pt: where its pages start, as the workbook works them out
    // (with 游ゴシック, as Excel makes a workbook: what the breaks were measured on).
    let styles = raw_part(BOOK, "xl/styles.xml").replacen("Calibri", "游ゴシック", 1);
    let yu = with_parts(BOOK, &[("xl/styles.xml", Some(styles.into_bytes()))]);
    let long = apply(
        &yu,
        &ops(r#"[{"op":"size","range":"1:120","px":25},{"op":"set","range":"C120","text":"x"}]"#),
    )
    .unwrap();
    let rows = |bytes: &[u8]| {
        let mut book = Book::open_bytes(bytes).unwrap();
        book.page_breaks(0).unwrap()["rows"].clone()
    };
    let scale =
        |bytes: &[u8]| Book::open_bytes(bytes).unwrap().page_setup(0).unwrap()["scale"].clone();
    assert_eq!(rows(&long), json!([[39, false], [78, false], [117, false]]));
    // Up: a break set by hand there, written as Excel writes it.
    let up = apply(
        &long,
        &ops(r#"{"op":"pageBreak","move":"row","from":"A40","to":"B30"}"#),
    )
    .unwrap();
    assert_eq!(rows(&up), json!([[29, true], [68, false], [107, false]]));
    let xml = part(&up, "xl/worksheets/sheet1.xml");
    assert!(xml.contains(r#"<rowBreaks count="1" manualBreakCount="1"><brk id="29" max="16383" man="1"/></rowBreaks>"#), "{xml}");
    // Down past what the page holds: the sheet is printed smaller, as Excel 2021 does it.
    let down = apply(
        &up,
        &ops(r#"{"op":"pageBreak","move":"row","from":"A30","to":"A50"}"#),
    )
    .unwrap();
    assert_eq!(rows(&down), json!([[49, true], [98, false]]));
    assert_eq!(scale(&down), json!(80));
    assert!(tag_has(
        &part(&down, "xl/worksheets/sheet1.xml"),
        "<pageSetup ",
        &[r#"scale="80""#]
    ));
    // Off the area: the break set by hand goes; the one Excel worked out takes the rest with it.
    let off = apply(
        &down,
        &ops(r#"{"op":"pageBreak","move":"row","from":"A50","off":true}"#),
    )
    .unwrap();
    assert_eq!(rows(&off), json!([[49, false], [98, false]]));
    assert!(!part(&off, "xl/worksheets/sheet1.xml").contains("rowBreaks"));
    let all = apply(
        &long,
        &ops(r#"{"op":"pageBreak","move":"row","from":"A40","off":true}"#),
    )
    .unwrap();
    assert_eq!((rows(&all), scale(&all)), (json!([]), json!(32)));
    // To the first row: gone. Where no page starts, and out of the area: refused.
    let gone = apply(
        &up,
        &ops(r#"{"op":"pageBreak","move":"row","from":"A30","to":"A1"}"#),
    )
    .unwrap();
    assert_eq!(rows(&gone), json!([[39, false], [78, false], [117, false]]));
    let refused_in = |json: &str| apply(&long, &ops(json)).unwrap_err();
    assert!(
        refused_in(r#"{"op":"pageBreak","move":"row","from":"A12","to":"A20"}"#)
            .contains("行 12 から始まるページはありません")
    );
    assert!(
        refused_in(r#"{"op":"pageBreak","move":"row","from":"A40","to":"A200"}"#)
            .contains("印刷する範囲の外")
    );
    for bad in [
        r#"{"op":"pageBreak","move":"row","from":"A40"}"#,
        r#"{"op":"pageBreak","move":"across","from":"A40","to":"A30"}"#,
        r#"{"op":"pageBreak","move":"row","from":"A40","to":"A30","off":true}"#,
    ] {
        let o: Json = serde_json::from_str(bad).unwrap();
        assert!(parse_ops(&o, Some("Data")).is_err(), "{bad}");
    }
}

#[test]
fn the_structure_of_the_workbook_protected() {
    let workbook = |bytes: &[u8]| part(bytes, "xl/workbook.xml");
    // With a password: its hash as Excel writes it, before the views of the workbook.
    let on = apply(BOOK, &ops(r#"{"op":"protectWorkbook","password":"pw"}"#)).unwrap();
    let xml = workbook(&on);
    assert!(
        tag_has(
            &xml,
            "<workbookProtection ",
            &[
                r#"workbookAlgorithmName="SHA-512""#,
                r#"workbookSpinCount="100000""#,
                "workbookHashValue=\"",
                "workbookSaltValue=\"",
                r#"lockStructure="1""#
            ]
        ),
        "{xml}"
    );
    let at = |name: &str| xml.find(&format!("<{name}")).unwrap_or(usize::MAX);
    assert!(
        at("workbookPr") < at("workbookProtection") && at("workbookProtection") < at("bookViews"),
        "{xml}"
    );
    assert_eq!(
        book_protection(&light(&on)),
        Some(json!({ "structure": true, "password": true }))
    );
    assert_eq!(
        Book::open_bytes(&on).unwrap().book_protection(),
        (true, true)
    );
    // Taken off with its password only (Excel's message for another).
    let wrong = apply(
        &on,
        &ops(r#"{"op":"protectWorkbook","on":false,"password":"PW"}"#),
    )
    .unwrap_err();
    assert!(
        wrong.contains("入力したパスワードが間違っています"),
        "{wrong}"
    );
    assert!(apply(&on, &ops(r#"{"op":"protectWorkbook","on":false}"#)).is_err());
    let off = apply(
        &on,
        &ops(r#"{"op":"protectWorkbook","on":false,"password":"pw"}"#),
    )
    .unwrap();
    assert!(!workbook(&off).contains("workbookProtection"));
    assert_eq!(book_protection(&light(&off)), None);
    // Without a password: any takes it off. A workbook not protected stays as it is.
    let plain = apply(BOOK, &ops(r#"{"op":"protectWorkbook"}"#)).unwrap();
    assert!(
        workbook(&plain).contains(r#"<workbookProtection lockStructure="1"/>"#),
        "{}",
        workbook(&plain)
    );
    assert_eq!(
        book_protection(&light(&plain)),
        Some(json!({ "structure": true, "password": false }))
    );
    let off = apply(
        &plain,
        &ops(r#"{"op":"protectWorkbook","on":false,"password":"any"}"#),
    )
    .unwrap();
    assert!(!workbook(&off).contains("workbookProtection"));
    let same = apply(BOOK, &ops(r#"{"op":"protectWorkbook","on":false}"#)).unwrap();
    assert_eq!(workbook(&same), workbook(BOOK));
    // Protected again with another password: the new one is the password from then on.
    let again = apply(&on, &ops(r#"{"op":"protectWorkbook","password":"other"}"#)).unwrap();
    assert_eq!(workbook(&again).matches("workbookProtection").count(), 1);
    assert!(
        apply(
            &again,
            &ops(r#"{"op":"protectWorkbook","on":false,"password":"pw"}"#)
        )
        .is_err()
    );
    assert!(
        apply(
            &again,
            &ops(r#"{"op":"protectWorkbook","on":false,"password":"other"}"#)
        )
        .is_ok()
    );
}

#[test]
fn threaded_comments_written_as_microsoft_365_writes_them() {
    let wrote = apply(
        BOOK,
        &ops(r#"[{"op":"comment","range":"H2","text":"first <1>","author":"田中","date":"2026-12-06T01:02:03.00"},{"op":"comment","range":"H2","reply":"a reply","author":"Sato","date":"2026-12-06T02:00:00.00"},{"op":"comment","range":"J4","text":"another","author":"田中","date":"2026-12-06T03:00:00.00"}]"#),
    )
    .unwrap();
    let files = parts(&wrote);
    let name = files
        .keys()
        .find(|k| k.starts_with("xl/threadedComments/"))
        .expect("a part of threaded comments")
        .clone();
    let xml = part(&wrote, &name);
    assert!(xml.contains(r#"<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments""#), "{xml}");
    assert!(
        xml.contains(r#"<threadedComment ref="H2" dT="2026-12-06T01:02:03.00" personId="{"#),
        "{xml}"
    );
    assert!(xml.contains("<text>first &lt;1&gt;</text>"), "{xml}");
    assert!(
        xml.contains("parentId=\"{") && xml.contains("<text>a reply</text>"),
        "{xml}"
    );
    // The authors, the relationships and the content types.
    let persons = part(&wrote, "xl/persons/person.xml");
    assert_eq!(persons.matches("<person ").count(), 2, "{persons}");
    assert!(
        persons.contains(r#"displayName="田中""#) && persons.contains(r#"providerId="None""#),
        "{persons}"
    );
    assert!(part(&wrote, "xl/_rels/workbook.xml.rels").contains(r#"Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml""#));
    assert!(
        part(&wrote, "xl/worksheets/_rels/sheet1.xml.rels")
            .contains("relationships/threadedComment")
    );
    let types = part(&wrote, "[Content_Types].xml");
    assert!(
        types.contains("application/vnd.ms-excel.threadedcomments+xml")
            && types.contains("application/vnd.ms-excel.person+xml"),
        "{types}"
    );
    // Beside each thread, the note Excel versions without threads show: its author is the thread.
    let t = threads_of(&wrote, "Data");
    let top = t.top(CellRef::new(1, 7)).unwrap().clone();
    assert_eq!(t.replies(&top.id).len(), 1);
    let notes = files
        .keys()
        .find(|k| k.starts_with("xl/comments"))
        .map(|k| part(&wrote, k))
        .unwrap();
    assert!(
        notes.contains(&format!("<author>tc={}</author>", top.id)),
        "{notes}"
    );
    assert!(
        notes.contains("[スレッド化されたコメント]")
            && notes.contains("コメント:\n    first &lt;1&gt;\n返信:\n    a reply"),
        "{notes}"
    );
    // The workbook reads them; the notes beside them are not its notes.
    let book = Book::open_bytes(&wrote).unwrap();
    let j = book.threads(0).unwrap();
    assert_eq!(j[0]["cell"], "H2");
    assert_eq!(
        (j[0]["author"].clone(), j[0]["replies"][0]["author"].clone()),
        (json!("田中"), json!("Sato"))
    );
    assert_eq!(j[1]["cell"], "J4");
    assert!(
        book.notes_of(0)
            .unwrap()
            .iter()
            .all(|n| n.at != CellRef::new(1, 7))
    );
    // Edited, resolved, a reply taken away: the note follows.
    let edited = apply(
        &wrote,
        &ops(r#"[{"op":"comment","range":"H2","text":"changed"},{"op":"comment","range":"H2","resolved":true},{"op":"comment","range":"H2","replyIndex":1,"off":true}]"#),
    )
    .unwrap();
    let t = threads_of(&edited, "Data");
    let top = t.top(CellRef::new(1, 7)).unwrap();
    assert_eq!(
        (top.text.as_str(), top.done, t.replies(&top.id).len()),
        ("changed", true, 0)
    );
    assert_eq!(top.date, "2026-12-06T01:02:03.00");
    let notes = parts(&edited)
        .keys()
        .find(|k| k.starts_with("xl/comments"))
        .map(|k| part(&edited, k))
        .unwrap();
    let h2 = notes
        .split("<comment ")
        .find(|c| c.starts_with(r#"ref="H2""#))
        .unwrap_or_default();
    assert!(
        h2.contains("コメント:\n    changed</t>") && !h2.contains("a reply"),
        "{notes}"
    );
    // A cell takes a note or a comment, not both.
    assert!(
        apply(&wrote, &ops(r#"{"op":"note","at":"H2","text":"a note"}"#))
            .unwrap_err()
            .contains("スレッド形式のコメント")
    );
    let noted = apply(BOOK, &ops(r#"{"op":"note","at":"K9","text":"a note"}"#)).unwrap();
    assert!(
        apply(&noted, &ops(r#"{"op":"comment","range":"K9","text":"x"}"#))
            .unwrap_err()
            .contains("メモがあります")
    );
    // What there is not.
    assert!(
        apply(BOOK, &ops(r#"{"op":"comment","range":"H2","reply":"x"}"#))
            .unwrap_err()
            .contains("コメントはありません")
    );
    assert!(
        apply(
            &wrote,
            &ops(r#"{"op":"comment","range":"H2","replyIndex":4,"off":true}"#)
        )
        .unwrap_err()
        .contains("4 番目の返信")
    );
    for bad in [
        r#"{"op":"comment","range":"H2"}"#,
        r#"{"op":"comment","range":"H2:H3","text":"x"}"#,
        r#"{"op":"comment","range":"H2","text":"x","replyIndex":0}"#,
    ] {
        let o: Json = serde_json::from_str(bad).unwrap();
        assert!(parse_ops(&o, Some("Data")).is_err(), "{bad}");
    }
    // The last thread taken away: its part goes, with what refers to it and its note.
    let none = apply(
        &wrote,
        &ops(r#"[{"op":"comment","range":"H2","off":true},{"op":"comment","range":"J4","off":true}]"#),
    )
    .unwrap();
    let files = parts(&none);
    assert!(!files.keys().any(|k| k.starts_with("xl/threadedComments/")));
    assert!(!part(&none, "xl/worksheets/_rels/sheet1.xml.rels").contains("threadedComment"));
    assert!(!part(&none, "[Content_Types].xml").contains("threadedcomments"));
    let notes = files
        .keys()
        .find(|k| k.starts_with("xl/comments"))
        .map(|k| part(&none, k))
        .unwrap_or_default();
    assert!(
        !notes.contains("<comment ref=\"H2\"") && !notes.contains("<comment ref=\"J4\""),
        "{notes}"
    );
}

#[test]
fn a_filter_by_color_or_icon() {
    // Ten rows as in the check with Excel 2021: fills and font colors in M, a conditional
    // format's fill in N, traffic lights in O.
    let mut rows = String::from(r#"[["name","n","icon"]"#);
    for r in 2..=11 {
        rows.push_str(&format!(r#",["r{r}",{r},{r}]"#));
    }
    rows.push(']');
    let made = apply(
        BOOK,
        &ops(&format!(
            r##"[{{"op":"values","at":"M1","rows":{rows}}},
            {{"op":"format","range":"M2","set":{{"fill":"#FFFF00"}}}},{{"op":"format","range":"M5","set":{{"fill":"#FFFF00","color":"#FF0000"}}}},
            {{"op":"format","range":"M3","set":{{"fill":"#FF0000"}}}},{{"op":"format","range":"M4","set":{{"color":"#FF0000"}}}},{{"op":"format","range":"M6","set":{{"color":"#0000FF"}}}},
            {{"op":"conditional","range":"N2:N11","type":"cellIs","operator":"greaterThan","values":["8"],"format":{{"fill":"#92D050"}}}},{{"op":"format","range":"N2","set":{{"fill":"#92D050"}}}},
            {{"op":"conditional","range":"O2:O11","type":"iconSet","icons":"3TrafficLights1"}},
            {{"op":"filter","range":"M1:O11"}}]"##
        )),
    )
    .unwrap();
    // The rows of M2:M11 left shown (as Excel 2021 leaves them for the same filters).
    let shown = |bytes: &[u8]| -> Vec<u32> {
        let book = Book::open_bytes(bytes).unwrap();
        (2..=11)
            .filter(|r| book.hidden(0, false, r - 1, r - 1) != Some(true))
            .collect()
    };
    let by = |from: &[u8], column: &str, what: &str| {
        apply(
            from,
            &ops(&format!(
                r##"{{"op":"filterBy","column":"{column}",{what}}}"##
            )),
        )
        .unwrap()
    };
    let yellow = by(&made, "M", r##""fillColor":"#FFFF00""##);
    assert_eq!(shown(&yellow), [2, 5]);
    // Written as Excel writes it: the criterion names a format of the styles.
    let xml = part(&yellow, "xl/worksheets/sheet1.xml");
    let dxf = xml
        .split(r#"<filterColumn colId="0"><colorFilter dxfId=""#)
        .nth(1)
        .and_then(|rest| rest.split('"').next())
        .and_then(|n| n.parse::<usize>().ok())
        .unwrap_or_else(|| panic!("{xml}"));
    let styles = part(&yellow, "xl/styles.xml");
    let formats: Vec<&str> = styles.split("<dxf>").skip(1).collect();
    assert!(
        formats[dxf].starts_with(r#"<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFFFF"/></patternFill></fill></dxf>"#),
        "{styles}"
    );
    assert_eq!(shown(&by(&made, "M", r##""fillColor":"#FF0000""##)), [3]);
    assert_eq!(
        shown(&by(&made, "M", r##""fillColor":"#123456""##)),
        [] as [u32; 0]
    );
    assert_eq!(
        shown(&by(&made, "M", r#""fillColor":"none""#)),
        [4, 6, 7, 8, 9, 10, 11]
    );
    let red = by(&made, "M", r##""fontColor":"#FF0000""##);
    assert_eq!(shown(&red), [4, 5]);
    assert!(part(&red, "xl/worksheets/sheet1.xml").contains(r#"" cellColor="0"/>"#));
    assert_eq!(
        shown(&by(&made, "M", r#""fontColor":"auto""#)),
        [2, 3, 7, 8, 9, 10, 11]
    );
    // What a conditional format shows counts.
    assert_eq!(
        shown(&by(&made, "N", r##""fillColor":"#92D050""##)),
        [2, 9, 10, 11]
    );
    assert_eq!(
        shown(&by(&made, "N", r#""fillColor":"none""#)),
        [3, 4, 5, 6, 7, 8]
    );
    // The icons, from the one of the lowest values.
    let low = by(&made, "O", r#""icon":{"set":"3TrafficLights1","index":1}"#);
    assert_eq!(shown(&low), [2, 3, 4]);
    assert!(part(&low, "xl/worksheets/sheet1.xml").contains(r#"<filterColumn colId="2"><iconFilter iconSet="3TrafficLights1" iconId="0"/></filterColumn>"#));
    assert_eq!(
        shown(&by(
            &made,
            "O",
            r#""icon":{"set":"3TrafficLights1","index":3}"#
        )),
        [9, 10, 11]
    );
    assert_eq!(
        shown(&by(&made, "O", r#""icon":{"set":"3Arrows","index":1}"#)),
        [] as [u32; 0]
    );
    assert_eq!(shown(&by(&made, "O", r#""icon":"none""#)), [] as [u32; 0]);
    // Read back from the file, the filters go on from each other: another column, and cleared.
    let both = by(&yellow, "N", r#""criteria":[[">=","5"]]"#);
    assert_eq!(shown(&both), [5]);
    let xml = part(&both, "xl/worksheets/sheet1.xml");
    assert!(
        xml.contains("<colorFilter dxfId=") && xml.contains("<customFilters"),
        "{xml}"
    );
    let book = Book::open_bytes(&both).unwrap();
    assert!(book.filter_mode(0));
    let cleared = apply(
        &both,
        &ops(r#"{"op":"filterBy","column":"N","clear":true}"#),
    )
    .unwrap();
    assert_eq!(shown(&cleared), [2, 5]);
    let none = apply(
        &cleared,
        &ops(r#"{"op":"filterBy","column":"M","clear":true}"#),
    )
    .unwrap();
    assert_eq!(shown(&none), [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
    assert!(!part(&none, "xl/worksheets/sheet1.xml").contains("colorFilter"));
    // What it does not take.
    for bad in [
        r#"{"op":"filterBy","column":"M","fillColor":"yellow"}"#,
        r#"{"op":"filterBy","column":"M","fontColor":"none"}"#,
        r#"{"op":"filterBy","column":"M","icon":{"set":"3Lights","index":1}}"#,
        r#"{"op":"filterBy","column":"M","icon":{"set":"3Arrows","index":4}}"#,
    ] {
        let o: Json = serde_json::from_str(bad).unwrap();
        assert!(parse_ops(&o, Some("Data")).is_err(), "{bad}");
    }
}

#[test]
fn a_sort_by_color_or_icon() {
    // The data of the check with Excel 2021: fills (3, 8 yellow; 5, 10 red) and font colors
    // (4, 9 red; 6 blue) in M, a conditional format's fill in N (> 8), 3 arrows in O.
    let icons = ["9", "2", "11", "\"x\"", "5", "3", "10", "6", "7", "4"];
    let mut rows = String::from(r#"[["name","n","icon"]"#);
    for r in 2..=11 {
        rows.push_str(&format!(r#",["r{r}",{r},{}]"#, icons[r - 2]));
    }
    rows.push(']');
    let made = apply(
        BOOK,
        &ops(&format!(
            r##"[{{"op":"values","at":"M1","rows":{rows}}},
            {{"op":"format","range":"M3","set":{{"fill":"#FFFF00"}}}},{{"op":"format","range":"M8","set":{{"fill":"#FFFF00"}}}},
            {{"op":"format","range":"M5","set":{{"fill":"#FF0000"}}}},{{"op":"format","range":"M10","set":{{"fill":"#FF0000"}}}},
            {{"op":"format","range":"M4","set":{{"color":"#FF0000"}}}},{{"op":"format","range":"M9","set":{{"color":"#FF0000"}}}},{{"op":"format","range":"M6","set":{{"color":"#0000FF"}}}},
            {{"op":"conditional","range":"N2:N11","type":"cellIs","operator":"greaterThan","values":["8"],"format":{{"fill":"#92D050"}}}},
            {{"op":"conditional","range":"O2:O11","type":"iconSet","icons":"3Arrows"}}]"##
        )),
    )
    .unwrap();
    let by = |keys: &str| {
        let out = apply(
            &made,
            &ops(&format!(
                r#"{{"op":"sort","range":"M1:O11","header":true,"keys":[{keys}]}}"#
            )),
        )
        .unwrap();
        cells(&out, "Data", "M2:M11", Read::Value)
            .into_iter()
            .map(|r| r[0].clone())
            .collect::<Vec<_>>()
            .join(",")
    };
    // The orders Excel 2021 gives.
    assert_eq!(
        by(r##"{"by":"M","fillColor":"#FFFF00"}"##),
        "r3,r8,r2,r4,r5,r6,r7,r9,r10,r11"
    );
    assert_eq!(
        by(r##"{"by":"M","fillColor":"#FFFF00","desc":true}"##),
        "r2,r4,r5,r6,r7,r9,r10,r11,r3,r8"
    );
    assert_eq!(
        by(r##"{"by":"M","fontColor":"#FF0000"}"##),
        "r4,r9,r2,r3,r5,r6,r7,r8,r10,r11"
    );
    assert_eq!(
        by(r#"{"by":"M","fillColor":"none"}"#),
        "r2,r4,r6,r7,r9,r11,r3,r5,r8,r10"
    );
    assert_eq!(
        by(r#"{"by":"M","fontColor":"auto"}"#),
        "r2,r3,r5,r7,r8,r10,r11,r4,r6,r9"
    );
    assert_eq!(
        by(r##"{"by":"M","fillColor":"#FFFFFF"}"##),
        "r2,r3,r4,r5,r6,r7,r8,r9,r10,r11"
    );
    assert_eq!(
        by(r##"{"by":"M","fillColor":"#FF0000"},{"by":"M","fillColor":"#FFFF00"}"##),
        "r5,r10,r3,r8,r2,r4,r6,r7,r9,r11"
    );
    assert_eq!(
        by(r##"{"by":"M","fillColor":"#FF0000"},{"by":"N","desc":true}"##),
        "r10,r5,r11,r9,r8,r7,r6,r4,r3,r2"
    );
    // What a conditional format shows counts.
    assert_eq!(
        by(r##"{"by":"N","fillColor":"#92D050"}"##),
        "r9,r10,r11,r2,r3,r4,r5,r6,r7,r8"
    );
    // The icons, from the one of the lowest values; text has none.
    assert_eq!(
        by(r#"{"by":"O","icon":{"set":"3Arrows","index":1}}"#),
        "r3,r7,r11,r2,r4,r5,r6,r8,r9,r10"
    );
    assert_eq!(
        by(r#"{"by":"O","icon":{"set":"3Arrows","index":3}}"#),
        "r2,r4,r8,r3,r5,r6,r7,r9,r10,r11"
    );
    assert_eq!(
        by(r#"{"by":"O","icon":{"set":"3Arrows","index":2},"desc":true}"#),
        "r2,r3,r4,r5,r7,r8,r11,r6,r9,r10"
    );
    assert_eq!(
        by(r#"{"by":"O","icon":"none"}"#),
        "r5,r2,r3,r4,r6,r7,r8,r9,r10,r11"
    );
    assert_eq!(
        by(r#"{"by":"O","icon":{"set":"3TrafficLights1","index":1}}"#),
        "r2,r3,r4,r5,r6,r7,r8,r9,r10,r11"
    );
    for bad in [
        r#"{"op":"sort","range":"M1:O11","by":"M","fillColor":"red"}"#,
        r#"{"op":"sort","range":"M1:O11","by":"M","icon":{"set":"3Arrows","index":0}}"#,
    ] {
        let o: Json = serde_json::from_str(bad).unwrap();
        assert!(parse_ops(&o, Some("Data")).is_err(), "{bad}");
    }
}

#[test]
fn the_rest_of_the_page_setup_is_written_as_excel_writes_it() {
    let sheet = |bytes: &[u8]| part(bytes, "xl/worksheets/sheet1.xml");
    let hf = |bytes: &[u8]| {
        let xml = sheet(bytes);
        let a = xml.find("<headerFooter").unwrap_or_else(|| panic!("{xml}"));
        let b = xml.find("</headerFooter>").unwrap() + "</headerFooter>".len();
        xml[a..b].to_string()
    };
    // As Excel 2021 writes the same settings (p7/ps/probe1: ps1, ps2, ps3).
    let one = apply(
        BOOK,
        &ops(r#"{"op":"pageSetup","draft":true,"printComments":"atEnd","printErrors":"dash","differentFirst":true,"differentOddEven":true,"header":{"center":"Odd &P"},"evenHeader":{"right":"Even &P"},"evenFooter":{"center":"EF"},"firstHeader":{"center":"First &P"},"firstFooter":"&LFL"}"#),
    )
    .unwrap();
    assert!(
        tag_has(
            &sheet(&one),
            "<pageSetup",
            &[
                r#"draft="1""#,
                r#"cellComments="atEnd""#,
                r#"errors="dash""#
            ]
        ),
        "{}",
        sheet(&one)
    );
    assert_eq!(
        hf(&one),
        "<headerFooter differentOddEven=\"1\" differentFirst=\"1\"><oddHeader>&amp;COdd &amp;P</oddHeader><evenHeader>&amp;REven &amp;P</evenHeader><evenFooter>&amp;CEF</evenFooter><firstHeader>&amp;CFirst &amp;P</firstHeader><firstFooter>&amp;LFL</firstFooter></headerFooter>"
    );
    let two = apply(
        &one,
        &ops(r#"{"op":"pageSetup","printComments":"asDisplayed","printErrors":"NA","scaleWithDoc":false,"alignWithMargins":false}"#),
    )
    .unwrap();
    assert!(tag_has(
        &sheet(&two),
        "<pageSetup",
        &[r#"cellComments="asDisplayed""#, r#"errors="NA""#]
    ));
    assert!(hf(&two).starts_with("<headerFooter differentOddEven=\"1\" differentFirst=\"1\" scaleWithDoc=\"0\" alignWithMargins=\"0\">"), "{}", hf(&two));
    // Turned off, the first and even pages' texts stay (as Excel keeps them).
    let three = apply(
        &two,
        &ops(r#"{"op":"pageSetup","draft":false,"printErrors":"blank","differentFirst":false,"differentOddEven":false}"#),
    )
    .unwrap();
    assert!(!sheet(&three).contains("draft="));
    assert!(tag_has(
        &sheet(&three),
        "<pageSetup",
        &[r#"cellComments="asDisplayed""#, r#"errors="blank""#]
    ));
    assert_eq!(
        hf(&three),
        "<headerFooter scaleWithDoc=\"0\" alignWithMargins=\"0\"><oddHeader>&amp;COdd &amp;P</oddHeader><evenHeader>&amp;REven &amp;P</evenHeader><evenFooter>&amp;CEF</evenFooter><firstHeader>&amp;CFirst &amp;P</firstHeader><firstFooter>&amp;LFL</firstFooter></headerFooter>"
    );
    // Read back.
    let book = Book::open_bytes(&two).unwrap();
    let p = book.page_setup(0).unwrap();
    for (key, want) in [
        ("draft", json!(true)),
        ("printComments", json!("asDisplayed")),
        ("printErrors", json!("NA")),
        ("differentFirst", json!(true)),
        ("differentOddEven", json!(true)),
        ("scaleWithDoc", json!(false)),
        ("alignWithMargins", json!(false)),
        ("evenHeader", json!(["", "", "Even &P"])),
        ("firstFooter", json!(["FL", "", ""])),
    ] {
        assert_eq!(p[key], want, "{key}");
    }

    // A picture: a VML drawing of the sheet's (legacyDrawingHF), its image, `&G` in the section.
    let png = crate::view::drawing::base64(PNG);
    let pic = apply(
        &one,
        &ops(&format!(
            r#"{{"op":"pageSetup","pictures":{{"leftHeader":{{"data":"{png}","height":30}},"firstCenterHeader":{{"data":"{png}","title":"logo"}}}}}}"#
        )),
    )
    .unwrap();
    let xml = sheet(&pic);
    assert!(xml.contains("<legacyDrawingHF r:id="), "{xml}");
    assert!(
        hf(&pic).contains("<oddHeader>&amp;L&amp;G&amp;COdd &amp;P</oddHeader>")
            || hf(&pic).contains("<oddHeader>&amp;COdd &amp;P&amp;L&amp;G</oddHeader>"),
        "{}",
        hf(&pic)
    );
    assert!(
        hf(&pic).contains("<firstHeader>&amp;CFirst &amp;P&amp;G</firstHeader>"),
        "{}",
        hf(&pic)
    );
    // (A drawing of its own, besides the one of the notes and the buttons.)
    let vml = parts(&pic)
        .into_iter()
        .filter(|(k, _)| k.ends_with(".vml"))
        .map(|(_, v)| String::from_utf8(v).unwrap())
        .find(|v| v.contains("id=\"LH\""))
        .expect("the drawing of the pictures");
    assert!(
        vml.contains("<o:idmap v:ext=\"edit\" data=\"2\"/>"),
        "{vml}"
    );
    // (3 × 2 pixels: 2.25 × 1.5 points; 30 high keeps the proportions.)
    assert!(
        vml.contains("<v:shape id=\"LH\"") && vml.contains("width:45pt;height:30pt;"),
        "{vml}"
    );
    assert!(
        vml.contains("<v:shape id=\"CHFIRST\"")
            && vml.contains("width:2.25pt;height:1.5pt;")
            && vml.contains("o:title=\"logo\""),
        "{vml}"
    );
    assert!(part(&pic, "[Content_Types].xml").contains("Extension=\"vml\""));
    // (The picture a part of its own, which the drawing of the pictures names.)
    let rels = part_text(&pic, "xl/drawings/_rels/vmlDrawing2.vml.rels");
    assert!(
        parts(&normalized(&pic))
            .keys()
            .filter_map(|k| k.strip_prefix("xl/media/"))
            .any(|k| rels.contains(&format!("media/{k}\""))),
        "{rels}"
    );
    // Read back, kept when the workbook is saved, and changed there.
    let mut book = Book::open_bytes(&pic).unwrap();
    let p = book.page_setup(0).unwrap();
    assert_eq!(p["pictures"]["LH"]["height"], json!(30.0));
    assert_eq!(p["pictures"]["CHFIRST"]["title"], json!("logo"));
    assert_eq!(book.header_pictures(0).len(), 2);
    let change = SetupChange {
        draft: Some(false),
        ..SetupChange::default()
    };
    book.set_page_setup(0, &change).unwrap();
    let saved = book.to_bytes().unwrap();
    let again = Book::open_bytes(&saved).unwrap();
    let p = again.page_setup(0).unwrap();
    assert_eq!(p["draft"], json!(false));
    assert_eq!(p["pictures"]["LH"]["width"], json!(45.0));
    assert_eq!(p["printComments"], json!("atEnd"));
    // Taken away: the drawing goes when no picture is left, and `&G` with it.
    let none = apply(
        &pic,
        &ops(r#"{"op":"pageSetup","pictures":{"leftHeader":false,"firstCenterHeader":false}}"#),
    )
    .unwrap();
    assert!(
        !sheet(&none).contains("legacyDrawingHF"),
        "{}",
        sheet(&none)
    );
    assert!(!hf(&none).contains("&amp;G"), "{}", hf(&none));
    assert_eq!(
        parts(&none).keys().collect::<Vec<_>>(),
        parts(&one).keys().collect::<Vec<_>>()
    );
    // What it does not take.
    for bad in [
        r#"{"op":"pageSetup","printComments":"end"}"#,
        r#"{"op":"pageSetup","printErrors":"zero"}"#,
        r#"{"op":"pageSetup","draft":1}"#,
        r#"{"op":"pageSetup","pictures":{"topHeader":false}}"#,
        r#"{"op":"pageSetup","pictures":{"leftHeader":{"data":"AAAA"}}}"#,
    ] {
        let o: Json = serde_json::from_str(bad).unwrap();
        assert!(parse_ops(&o, Some("Data")).is_err(), "{bad}");
    }
}

#[test]
fn a_table_is_filtered_by_its_headings_buttons() {
    let made = apply(
        BOOK,
        &ops(r#"[{"op":"values","at":"M1","rows":[["name","n"],["a",1],["b",2],["c",3],["d",4]]},{"op":"table","range":"M1:N5","name":"T"}]"#),
    )
    .unwrap();
    let shown = |bytes: &[u8]| -> Vec<u32> {
        let book = Book::open_bytes(bytes).unwrap();
        (2..=5)
            .filter(|r| book.hidden(0, false, r - 1, r - 1) != Some(true))
            .collect()
    };
    let big = apply(
        &made,
        &ops(r#"{"op":"filterBy","table":"T","column":"N","criteria":[[">=","3"]]}"#),
    )
    .unwrap();
    assert_eq!(shown(&big), [4, 5]);
    // Kept in the table's filter, and read back: another column filters with it.
    let table = parts(&big)
        .into_iter()
        .filter(|(k, _)| k.starts_with("xl/tables/"))
        .map(|(_, v)| String::from_utf8(v).unwrap())
        .find(|t| t.contains("displayName=\"T\""))
        .unwrap();
    assert!(
        table.contains("<filterColumn colId=\"1\"><customFilters")
            && table.contains("<customFilter operator=\"greaterThanOrEqual\" val=\"3\"/>"),
        "{table}"
    );
    let book = Book::open_bytes(&big).unwrap();
    assert!(book.filter_mode(0));
    let mine = |b: &Book| b.table_filters(0).into_iter().find(|t| t.0 == "T").unwrap();
    assert_eq!(mine(&book).2.len(), 1);
    let both = apply(
        &big,
        &ops(r#"{"op":"filterBy","table":"T","column":"M","values":["c","a"]}"#),
    )
    .unwrap();
    assert_eq!(shown(&both), [4]);
    let cleared = apply(
        &both,
        &ops(r#"[{"op":"filterBy","table":"T","column":"N","clear":true},{"op":"filterBy","table":"T","column":"M","clear":true}]"#),
    )
    .unwrap();
    assert_eq!(shown(&cleared), [2, 3, 4, 5]);
    assert!(!Book::open_bytes(&cleared).unwrap().filter_mode(0));
    // The page: the table, its range and what its columns filter by.
    let v = view(&big);
    let t = v["sheets"][0]["tables"]
        .as_array()
        .unwrap()
        .iter()
        .find(|t| t["name"] == json!("T"))
        .unwrap()
        .clone();
    assert_eq!(t["range"], json!([0, 12, 4, 13]));
    assert!(t["columns"]["1"]["custom"].is_object(), "{t}");
    // What it does not do.
    for bad in [
        r#"{"op":"filterBy","table":"X","column":"M","values":["a"]}"#,
        r#"{"op":"filterBy","table":"T","column":"A","values":["a"]}"#,
    ] {
        assert!(apply(&made, &ops(bad)).is_err(), "{bad}");
    }
    // By a color too: the table's filter keeps it, with the format Excel writes for it.
    let colored = apply(
        &made,
        &ops(r##"{"op":"filterBy","table":"T","column":"M","fillColor":"#FFFF00"}"##),
    )
    .unwrap();
    let book = Book::open_bytes(&colored).unwrap();
    assert_eq!(
        book.table_filters(0)
            .into_iter()
            .find(|(n, _, _)| n == "T")
            .unwrap()
            .2,
        [(
            0,
            gridcraft_model::FilterCriterion::FillColor(gridcraft_model::Color::Rgb(0xFFFF00))
        )]
    );
}

#[test]
fn a_table_grows_and_its_calculated_columns_go_on() {
    let made = apply(
        BOOK,
        &ops(r#"[{"op":"values","at":"M1","rows":[["name","n","x"],["a",1,null],["b",2,null]]},{"op":"table","range":"M1:O3","name":"T"},{"op":"set","range":"O2:O3","text":"=[@n]*10"},{"op":"set","range":"S1","text":"=SUM(T[n])"}]"#),
    )
    .unwrap();
    // A row typed below, then the table grown over it (as the sheet's page sends them).
    let out = apply(
        &made,
        &ops(r#"[{"op":"tableResize","table":"T","range":"M1:O4"},{"op":"set","range":"M4","text":"c"},{"op":"set","range":"N4","text":"3"},{"op":"set","range":"P1","text":"合計"},{"op":"tableResize","table":"T","range":"M1:P4"}]"#),
    )
    .unwrap();
    assert_eq!(cell(&out, "Data", "O4", Read::Formula), "=[@n]*10");
    assert_eq!(cell(&out, "Data", "O4", Read::Value), "30");
    assert_eq!(cell(&out, "Data", "S1", Read::Value), "6");
    let table = parts(&out)
        .into_values()
        .map(|v| String::from_utf8_lossy(&v).into_owned())
        .find(|t| t.contains("displayName=\"T\""))
        .unwrap();
    assert!(
        table.contains("ref=\"M1:P4\"") && table.contains("<autoFilter ref=\"M1:P4\""),
        "{table}"
    );
    assert!(
        table.contains("<tableColumns count=\"4\">") && table.contains("name=\"合計\""),
        "{table}"
    );
    // A column added without a heading gets one, written into its cell.
    let wider = apply(
        &out,
        &ops(r#"{"op":"tableResize","table":"T","range":"M1:Q4"}"#),
    )
    .unwrap();
    assert_eq!(cell(&wider, "Data", "Q1", Read::Value), "列1");
    // What it does not take.
    for bad in [
        r#"{"op":"tableResize","table":"X","range":"M1:O4"}"#,
        r#"{"op":"tableResize","table":"T","range":"M2:O4"}"#,
        r#"{"op":"tableResize","table":"T","range":"M1:O1"}"#,
    ] {
        assert!(apply(&made, &ops(bad)).is_err(), "{bad}");
    }
}
mod live;
mod model;

/// A drawing of a group of two rectangles (`A` 5, `B` 6, 50 px each) 100 px square at the top
/// left of the sheet.
fn grouped() -> Vec<u8> {
    let out = edit(r#"{"op":"shape","at":"A12","width":50,"height":30}"#);
    let sp = |id: u32, name: &str, x: u32| {
        format!(
            r#"<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{id}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="{x}" y="{x}"/><a:ext cx="476250" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ja-JP"/></a:p></xdr:txBody></xdr:sp>"#
        )
    };
    let doc = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="952500" cy="952500"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/><a:chOff x="0" y="0"/><a:chExt cx="952500" cy="952500"/></a:xfrm></xdr:grpSpPr>{}{}</xdr:grpSp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#,
        sp(5, "A", 0),
        sp(6, "B", 476250)
    );
    with_parts(
        &out,
        &[("xl/drawings/drawing1.xml", Some(doc.into_bytes()))],
    )
}

#[test]
fn the_objects_of_a_group_are_changed_in_it() {
    let book = grouped();
    let drawing = |b: &[u8]| part(b, "xl/drawings/drawing1.xml");
    // Moved in the group: its size kept, the group as it was.
    let moved = apply(
        &book,
        &ops(r#"{"op":"object","name":"A","id":5,"at":"A1","dx":10,"dy":10}"#),
    )
    .unwrap();
    let d = drawing(&moved);
    assert!(
        d.contains(r#"<a:off x="95250" y="95250"/><a:ext cx="476250" cy="476250"/>"#),
        "{d}"
    );
    assert!(d.contains(r#"<xdr:ext cx="952500" cy="952500"/>"#), "{d}");
    // Out of the group: the group made larger (its objects', its own and its anchor's sizes).
    let out = apply(
        &book,
        &ops(r#"{"op":"object","name":"B","id":6,"at":"A1","dx":100,"dy":100}"#),
    )
    .unwrap();
    let d = drawing(&out);
    assert!(
        d.contains(r#"<a:off x="952500" y="952500"/><a:ext cx="476250" cy="476250"/>"#),
        "{d}"
    );
    assert!(d.contains(r#"<a:off x="0" y="0"/><a:ext cx="1428750" cy="1428750"/><a:chOff x="0" y="0"/><a:chExt cx="1428750" cy="1428750"/>"#), "{d}");
    assert!(d.contains(r#"<xdr:ext cx="1428750" cy="1428750"/>"#), "{d}");
    // Its text, name, visibility.
    let named = apply(
        &book,
        &ops(r#"{"op":"object","name":"A","id":5,"text":"文字","rename":"C","hidden":true}"#),
    )
    .unwrap();
    let d = drawing(&named);
    assert!(
        d.contains(r#"<xdr:cNvPr id="5" name="C" hidden="1"/>"#),
        "{d}"
    );
    assert!(d.contains("<a:t>文字</a:t>"), "{d}");
    assert!(
        apply(
            &book,
            &ops(r#"{"op":"object","name":"A","id":5,"placement":"absolute"}"#)
        )
        .unwrap_err()
        .contains("グループ")
    );
    // Deleted: out of the group; the group with its last one.
    let one = apply(
        &book,
        &ops(r#"{"op":"object","name":"A","id":5,"delete":true}"#),
    )
    .unwrap();
    let d = drawing(&one);
    assert!(
        !d.contains(r#"name="A""#) && d.contains(r#"name="B""#),
        "{d}"
    );
    let none = apply(
        &one,
        &ops(r#"{"op":"object","name":"B","id":6,"delete":true}"#),
    )
    .unwrap();
    // (The drawing goes with its last object.)
    assert!(!part_if(&none, "xl/drawings/drawing1.xml").contains("absoluteAnchor"));
}

#[test]
fn the_modules_of_a_macro_workbook_follow_its_sheets() {
    use umya_spreadsheet::vba::{
        DocumentKind, DocumentSpec, ModuleKind, ProjectEdit, VbaModule, VbaProject,
        write_project_bin,
    };
    // A macro workbook whose project has its document modules and a standard one.
    let file = ras_ovba::create_workbook(ras_ovba::BookKind::Xlsm, &["Data"]);
    let mut wb = umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(file)).unwrap();
    let documents = [
        DocumentSpec {
            code_name: "ThisWorkbook".into(),
            kind: DocumentKind::Workbook,
        },
        DocumentSpec {
            code_name: "Sheet1".into(),
            kind: DocumentKind::Worksheet,
        },
    ];
    let edit = ProjectEdit {
        upsert: vec![VbaModule {
            name: "Sheet2".into(),
            kind: ModuleKind::Standard,
            source: "Sub Hello()\r\nEnd Sub\r\n".into(),
        }],
        ..ProjectEdit::default()
    };
    wb.set_macros_code(write_project_bin(None, &documents, &edit).unwrap());
    wb.sheet_mut(0).unwrap().set_code_name("Sheet1");
    let mut bytes = Vec::new();
    umya_spreadsheet::writer::xlsx::write_writer(&wb, std::io::Cursor::new(&mut bytes)).unwrap();
    let modules = |bytes: &[u8]| -> Vec<String> {
        let wb = umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(bytes)).unwrap();
        let mut names: Vec<String> = VbaProject::read(wb.macros_code().unwrap())
            .unwrap()
            .modules()
            .iter()
            .map(|m| m.name().to_string())
            .collect();
        names.sort();
        names
    };
    let codes = |bytes: &[u8]| -> Vec<String> {
        let wb = umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(bytes)).unwrap();
        wb.sheet_collection()
            .iter()
            .map(|ws| ws.code_name().unwrap_or_default().to_string())
            .collect()
    };
    // Added: its code name the first that neither a sheet nor a module has, and its module.
    let added = apply(
        &bytes,
        &parse_ops(
            &json!({"op":"sheet","action":"add","name":"New"}),
            Some("Data"),
        )
        .unwrap(),
    )
    .unwrap();
    assert_eq!(codes(&added), ["Sheet1", "Sheet3"]);
    assert_eq!(
        modules(&added),
        ["Sheet1", "Sheet2", "Sheet3", "ThisWorkbook"]
    );
    // A code name a module has is refused.
    let taken = apply(
        &bytes,
        &parse_ops(
            &json!({"op":"sheet","action":"add","name":"New","codeName":"sheet2"}),
            Some("Data"),
        )
        .unwrap(),
    )
    .unwrap_err();
    assert!(taken.contains("sheet2"), "{taken}");
    // Given another code name: its module is renamed (found by the code name too).
    let renamed = apply(
        &added,
        &parse_ops(
            &json!({"op":"sheet","sheet":"Sheet3","action":"rename","codeName":"Input"}),
            None,
        )
        .unwrap(),
    )
    .unwrap();
    assert_eq!(codes(&renamed), ["Sheet1", "Input"]);
    assert_eq!(
        modules(&renamed),
        ["Input", "Sheet1", "Sheet2", "ThisWorkbook"]
    );
    // Copied: the copy gets a module of its own; removed: its module goes.
    let copied = apply(
        &renamed,
        &parse_ops(&json!({"op":"sheet","sheet":"New","action":"copy"}), None).unwrap(),
    )
    .unwrap();
    assert_eq!(codes(&copied), ["Sheet1", "Input", "Sheet3"]);
    assert_eq!(
        modules(&copied),
        ["Input", "Sheet1", "Sheet2", "Sheet3", "ThisWorkbook"]
    );
    let removed = apply(
        &copied,
        &parse_ops(&json!({"op":"sheet","sheet":"New","action":"remove"}), None).unwrap(),
    )
    .unwrap();
    assert_eq!(codes(&removed), ["Sheet1", "Sheet3"]);
    assert_eq!(
        modules(&removed),
        ["Sheet1", "Sheet2", "Sheet3", "ThisWorkbook"]
    );
}

/// The cell `at` of the first sheet as the page draws it.
fn view_cell(bytes: &[u8], r: u32, c: u32) -> Json {
    view(bytes)["sheets"][0]["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|x| x["r"] == r && x["c"] == c)
        .cloned()
        .unwrap_or(Json::Null)
}

#[test]
fn furigana_shown_edited_and_set() {
    // ふりがなの編集: readings of parts of the text, kept in the characters the cell shows them
    // in (full-width katakana unless set), and the cell's settings written as its own.
    let typed = edit(r#"{"op":"set","range":"F20","text":"東京都に行く"}"#);
    let out = apply(
        &typed,
        &ops(r#"{"op":"phonetic","range":"F20","readings":[{"start":1,"length":3,"text":"とうきょうと"},{"start":5,"length":1,"text":"い"}]}"#),
    )
    .unwrap();
    let strings = part_text(&out, "xl/sharedStrings.xml");
    assert!(
        strings.contains(
            "<rPh sb=\"0\" eb=\"3\"><t>トウキョウト</t></rPh><rPh sb=\"4\" eb=\"5\"><t>イ</t></rPh>"
        ),
        "{strings}"
    );
    assert!(!part_text(&out, SHEET1).contains("ph=\"1\""));
    // Not shown: the page has the readings, to edit them, and their font (the workbook's second
    // font is bold Calibri 11, not one of furigana: Calibri at 6/11 of the Normal style's 11).
    assert_eq!(
        view_cell(&out, 19, 5)["ph"],
        json!({ "on": false, "r": [[0, 3, "トウキョウト"], [4, 5, "イ"]], "k": 1, "al": 1, "f": { "name": "Calibri", "size": 6.0 } })
    );
    // ふりがなの表示: the cells of the range take `ph` (the empty ones too, within the cells
    // used), and the page shows the furigana.
    let shown = apply(
        &out,
        &ops(r#"{"op":"phonetic","range":"F20:G20","visible":true}"#),
    )
    .unwrap();
    let doc = part_text(&shown, SHEET1);
    assert!(
        doc.contains("r=\"F20\"") && doc.contains("ph=\"1\""),
        "{doc}"
    );
    assert_eq!(view_cell(&shown, 19, 5)["ph"]["on"], json!(true));
    // ふりがなの設定: hiragana, centred.
    let set = apply(
        &shown,
        &ops(r#"{"op":"phonetic","range":"F20","kind":"hiragana","alignment":"center"}"#),
    )
    .unwrap();
    assert_eq!(
        view_cell(&set, 19, 5)["ph"],
        json!({ "on": true, "r": [[0, 3, "とうきょうと"], [4, 5, "い"]], "k": 2, "al": 2, "f": { "name": "Calibri", "size": 6.0 } })
    );
    // One reading for the whole text; none (an empty one) takes them away.
    let whole = apply(
        &set,
        &ops(r#"{"op":"phonetic","range":"F20","reading":"とうきょうとにいく"}"#),
    )
    .unwrap();
    assert_eq!(
        view_cell(&whole, 19, 5)["ph"]["r"],
        json!([[0, 6, "とうきょうとにいく"]])
    );
    let none = apply(
        &whole,
        &ops(r#"{"op":"phonetic","range":"F20","reading":""}"#),
    )
    .unwrap();
    assert_eq!(view_cell(&none, 19, 5)["ph"]["r"], json!([]));
    // Hidden again: no `ph`, and without readings the page has nothing of them.
    let hidden = apply(
        &none,
        &ops(r#"{"op":"phonetic","range":"F:F","visible":false}"#),
    )
    .unwrap();
    assert!(!part_text(&hidden, SHEET1).contains("ph=\"1\""));
    assert_eq!(view_cell(&hidden, 19, 5)["ph"], Json::Null);
}

#[test]
fn furigana_edits_refused() {
    let typed = edit(r#"{"op":"set","range":"F20","text":"東京"}"#);
    let refuse = |json: &str| apply(&typed, &ops(json)).unwrap_err();
    // Of one cell only, within its text, of a cell with text.
    assert!(
        parse_ops(
            &serde_json::from_str(r#"{"op":"phonetic","range":"F20:F21","reading":"a"}"#).unwrap(),
            Some("Data")
        )
        .is_err()
    );
    assert!(
        parse_ops(
            &serde_json::from_str(r#"{"op":"phonetic","range":"F20"}"#).unwrap(),
            Some("Data")
        )
        .is_err()
    );
    assert!(
        parse_ops(
            &serde_json::from_str(r#"{"op":"phonetic","range":"F20","kind":"romaji"}"#).unwrap(),
            Some("Data")
        )
        .is_err()
    );
    assert!(
        refuse(
            r#"{"op":"phonetic","range":"F20","readings":[{"start":2,"length":2,"text":"きょう"}]}"#
        )
        .contains("2")
    );
    assert!(!refuse(r#"{"op":"phonetic","range":"F21","reading":"とうきょう"}"#).is_empty());
}

#[test]
fn the_font_of_furigana_is_set() {
    // ふりがなの設定's font: a font of the stylesheet, which the text's `phoneticPr` names, and
    // the page draws them in.
    let typed = edit(
        r#"[{"op":"set","range":"F20","text":"東京"},{"op":"phonetic","range":"F20","reading":"とうきょう","visible":true}]"#,
    );
    let before = view_cell(&typed, 19, 5)["ph"]["f"].clone();
    assert!(
        before["name"].is_string() && before["size"].is_number(),
        "{before}"
    );
    let out = apply(
        &typed,
        &ops(r##"{"op":"phonetic","range":"F20","font":{"name":"ＭＳ 明朝","size":8,"bold":true,"underline":true,"color":"#ff0000"}}"##),
    )
    .unwrap();
    assert_eq!(
        view_cell(&out, 19, 5)["ph"]["f"],
        json!({ "name": "ＭＳ 明朝", "size": 8.0, "b": true, "u": "single", "color": "#FF0000" })
    );
    let styles = part_text(&out, "xl/styles.xml");
    assert!(styles.contains("ＭＳ 明朝"), "{styles}");
    // Only what is given changes; the same font again is the same font of the stylesheet.
    let again = apply(
        &out,
        &ops(r#"{"op":"phonetic","range":"F20","font":{"size":9}}"#),
    )
    .unwrap();
    assert_eq!(
        view_cell(&again, 19, 5)["ph"]["f"],
        json!({ "name": "ＭＳ 明朝", "size": 9.0, "b": true, "u": "single", "color": "#FF0000" })
    );
    let back = apply(
        &again,
        &ops(r#"{"op":"phonetic","range":"F20","font":{"size":8}}"#),
    )
    .unwrap();
    assert_eq!(
        part_text(&back, "xl/styles.xml")
            .matches("ＭＳ 明朝")
            .count(),
        part_text(&again, "xl/styles.xml")
            .matches("ＭＳ 明朝")
            .count()
    );
    // 自動 again.
    let auto = apply(
        &back,
        &ops(r#"{"op":"phonetic","range":"F20","font":{"color":null}}"#),
    )
    .unwrap();
    assert!(view_cell(&auto, 19, 5)["ph"]["f"].get("color").is_none());
    // The kinds of underline: double, then none.
    let double = apply(
        &auto,
        &ops(r#"{"op":"phonetic","range":"F20","font":{"underline":"double"}}"#),
    )
    .unwrap();
    assert_eq!(view_cell(&double, 19, 5)["ph"]["f"]["u"], "double");
    let none = apply(
        &double,
        &ops(r#"{"op":"phonetic","range":"F20","font":{"underline":"none"}}"#),
    )
    .unwrap();
    assert!(view_cell(&none, 19, 5)["ph"]["f"].get("u").is_none());
    assert!(
        parse_ops(
            &serde_json::from_str(r#"{"op":"phonetic","range":"F20","font":{"underline":"wavy"}}"#)
                .unwrap(),
            Some("Data")
        )
        .is_err()
    );
    // A workbook with one font: the font of the other texts' furigana (the second, which
    // `fontId="1"` names) is not the one set.
    let one = Book::new_book().to_bytes().unwrap();
    let out = apply(
        &one,
        &parse_ops(
            &serde_json::from_str(r#"[{"op":"values","at":"A1","rows":[["東京"],["大阪"]]},{"op":"phonetic","range":"A1:A2","visible":true},{"op":"phonetic","range":"A2","font":{"bold":true}}]"#).unwrap(),
            Some("Sheet1"),
        )
        .unwrap(),
    )
    .unwrap();
    let f = |r: u32| {
        view(&out)["sheets"][0]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["r"] == r && x["c"] == 0)
            .unwrap()["ph"]["f"]
            .clone()
    };
    assert_eq!(f(0), json!({ "name": "游ゴシック", "size": 6.0 }));
    assert_eq!(
        f(1),
        json!({ "name": "游ゴシック", "size": 6.0, "b": true })
    );
    // Refused: nothing to change, a size out of range, a color that is not one.
    for bad in [
        r#"{"op":"phonetic","range":"F20","font":{}}"#,
        r#"{"op":"phonetic","range":"F20","font":{"size":0}}"#,
        r#"{"op":"phonetic","range":"F20","font":{"color":"red"}}"#,
    ] {
        assert!(
            parse_ops(&serde_json::from_str(bad).unwrap(), Some("Data")).is_err(),
            "{bad}"
        );
    }
}

/// Every function the page completes has a Japanese description, every name of an argument a
/// Japanese name, and every choice of an argument a function and an argument that it is of.
#[test]
fn the_functions_in_japanese_and_the_choices_of_their_arguments() {
    let list = crate::view::functions();
    let rows = list.as_array().unwrap();
    let names: std::collections::HashSet<&str> =
        rows.iter().map(|f| f[0].as_str().unwrap()).collect();
    let table = |text: &'static str| -> Vec<Vec<&'static str>> {
        text.lines()
            .filter(|l| !l.is_empty() && !l.starts_with('#'))
            .map(|l| l.split('\t').collect())
            .collect()
    };
    let desc = table(include_str!("../view/functions/descriptions_ja.tsv"));
    let described: std::collections::HashSet<&str> = desc.iter().map(|r| r[0]).collect();
    let missing: Vec<&&str> = names.iter().filter(|n| !described.contains(**n)).collect();
    assert!(missing.is_empty(), "no Japanese description of {missing:?}");
    let args = table(include_str!("../view/functions/args_ja.tsv"));
    let named: std::collections::HashSet<&str> = args.iter().map(|r| r[0]).collect();
    for f in rows {
        let sig = f[1].as_str().unwrap();
        let inner = &sig[sig.find('(').unwrap() + 1..sig.rfind(')').unwrap()];
        for a in inner.split(',') {
            let a = a.trim().trim_start_matches('[').trim_end_matches(']');
            let base = a.trim_end_matches(|c: char| c.is_ascii_digit());
            assert!(
                base.is_empty() || base == "..." || named.contains(base),
                "no Japanese name of {base} ({sig})"
            );
        }
    }
    for r in table(include_str!("../view/functions/choices.tsv")) {
        assert_eq!(r.len(), 4, "{r:?}");
        if let Some((f, _)) = r[0].split_once(':') {
            assert!(names.contains(f), "{r:?}");
        }
    }
    let mut data = json!({});
    crate::view::put_functions(&mut data);
    assert!(data["fnChoices"]["YEARFRAC:2"].is_array());
    assert!(data["fnChoices"]["MATCH:2"].is_array());
    assert!(data["fnChoices"].get("@basis").is_none());
}
