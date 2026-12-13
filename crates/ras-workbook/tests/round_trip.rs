//! A workbook opened as a `Book` (its cells in GridCraft's model, put back into umya-spreadsheet's
//! when it is written) and written again drops nothing that umya-spreadsheet alone, reading and
//! writing it, keeps: for each part, the elements (by their path of local names) and attributes
//! the workbook written has fewer of than the file are those umya-spreadsheet's own round trip
//! has fewer of (what it still drops is listed and tested in spreadsheet-core, `round_trip_drops`).
//!
//! The workbooks `ras book edit` and the sheet preview change are to be written so (the ROADMAP's
//! 75) once nothing that matters is dropped.

use std::collections::BTreeMap;
use std::io::{Cursor, Read};

use ras_workbook::book::Book;
use umya_spreadsheet::tree::{ReadOptions, Tree};

/// How many of each element path and attribute the parts of `file` have (as spreadsheet-core's test
/// counts them: the relationships, the content types, the calculation chain, the shared strings
/// and the application's properties are left out).
fn counts(file: &[u8]) -> BTreeMap<String, usize> {
    let mut archive = zip::ZipArchive::new(Cursor::new(file)).unwrap();
    let mut out = BTreeMap::new();
    for i in 0..archive.len() {
        let mut f = archive.by_index(i).unwrap();
        let name = f.name().replace('\\', "/").to_lowercase();
        if f.is_dir()
            || name.ends_with(".rels")
            || name == "[content_types].xml"
            || name.ends_with("calcchain.xml")
            || name.ends_with("sharedstrings.xml")
            || name == "docprops/app.xml"
        {
            continue;
        }
        let part: String = name
            .chars()
            .map(|c| if c.is_ascii_digit() { 'N' } else { c })
            .collect();
        *out.entry(format!("part {part}")).or_insert(0) += 1;
        if !(name.ends_with(".xml") || name.ends_with(".vml")) {
            continue;
        }
        let mut data = Vec::new();
        f.read_to_end(&mut data).unwrap();
        let options = ReadOptions {
            lenient_br: name.ends_with(".vml"),
            ..Default::default()
        };
        let Ok(tree) = Tree::parse_with(&data, options) else {
            continue;
        };
        let Some(root) = tree.document_element() else {
            continue;
        };
        let mut stack = vec![(root, part.clone())];
        while let Some((node, above)) = stack.pop() {
            let local = tree.local_name(node).unwrap_or_default();
            let path = if matches!(local, "AlternateContent" | "Choice") {
                above
            } else {
                let path = format!("{above}/{local}");
                *out.entry(path.clone()).or_insert(0) += 1;
                for (attr, _) in tree.attributes(node) {
                    *out.entry(format!("{path}@{}", tree.local(attr)))
                        .or_insert(0) += 1;
                }
                path
            };
            for child in tree.child_elements(node) {
                stack.push((child, path.clone()));
            }
        }
    }
    out
}

/// What the workbook `written` has fewer of than `file`.
fn dropped(file: &[u8], written: &[u8]) -> BTreeMap<String, usize> {
    let after = counts(written);
    counts(file)
        .into_iter()
        .filter_map(|(key, n)| {
            let left = after.get(&key).copied().unwrap_or(0);
            (left < n).then(|| (key, n - left))
        })
        .collect()
}

#[test]
fn a_book_written_again_drops_no_more_than_umya_spreadsheet_does() {
    let data = concat!(env!("CARGO_MANIFEST_DIR"), "/tests/data");
    for name in [
        "edit.xlsm",
        "excel-smartart-object.xlsx",
        "links/links.xlsx",
        "links/src.xlsx",
        "links/src2.xlsx",
    ] {
        let file = std::fs::read(format!("{data}/{name}")).unwrap();
        let umya = umya_spreadsheet::reader::xlsx::read_reader(Cursor::new(&file)).unwrap();
        let mut by_umya = Vec::new();
        umya_spreadsheet::writer::xlsx::write_writer(&umya, Cursor::new(&mut by_umya)).unwrap();
        let by_book = Book::open_bytes(&file).unwrap().to_bytes().unwrap();
        let umya_drops = dropped(&file, &by_umya);
        let more: Vec<String> = dropped(&file, &by_book)
            .into_iter()
            .filter(|(key, n)| umya_drops.get(key).is_none_or(|m| n > m))
            .map(|(key, n)| format!("{key} -{n}"))
            .collect();
        assert!(more.is_empty(), "{name}:\n{}", more.join("\n"));
    }
}
