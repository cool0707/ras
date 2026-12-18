//! Edits made on the workbook kept open ([`Live`]), and what the page is given of them
//! ([`crate::view::patch`]): the same as reading the edited file again gives.

use serde_json::Value as Json;

use super::*;
use crate::patch::live::{Live, Undo};
use crate::view::{SheetCache, data_cached, live_data};

/// A workbook with nothing drawn from other cells: values, formulas (one that spills), formats
/// and an input rule.
fn plain() -> Vec<u8> {
    let bytes = Book::new_book().to_bytes().unwrap();
    apply(
        &bytes,
        &parse_ops(
            &serde_json::from_str(
                r##"[{"op":"values","at":"A1","rows":[["品名","単価","数量","金額"],["りんご","120","3","=B2*C2"],["みかん","80","10","=B3*C3"],["","","","=SUM(D2:D3)"]]},
                {"op":"set","range":"F1","text":"=SEQUENCE(3)"},
                {"op":"format","range":"A1:D1","set":{"bold":true,"fill":"#FFFF00"}},
                {"op":"format","range":"B2:B3","set":{"numberFormat":"#,##0"}},
                {"op":"format","range":"H:H","set":{"italic":true}},
                {"op":"validation","range":"C2:C3","type":"whole","operator":"between","formula1":"1","formula2":"100"},
                {"op":"sheet","action":"add","name":"Other"},
                {"op":"set","sheet":"Other","range":"A1","text":"=Sheet1!D4*2"}]"##,
            )
            .unwrap(),
            Some("Sheet1"),
        )
        .unwrap(),
    )
    .unwrap()
}

/// What a page has of a workbook it keeps open.
struct Page {
    live: Live,
    cache: SheetCache,
    data: Json,
    /// The patch drawn last told only how cells look (`restyled`).
    restyled: bool,
    /// The patch drawn last.
    last: Json,
}

impl Page {
    fn open(bytes: &[u8]) -> Page {
        let book = Book::open_bytes_as(bytes, false).unwrap();
        let mut live = Live::new(bytes.to_vec(), Kept::of(book));
        let mut cache = SheetCache::default();
        let data =
            data_cached(live.book(), "book.xlsx", None, None, None, Some(&mut cache)).unwrap();
        Page {
            live,
            cache,
            data,
            restyled: false,
            last: Json::Null,
        }
    }

    fn ops(json: &str) -> Vec<Op> {
        parse_ops(&serde_json::from_str(json).unwrap(), Some("Sheet1")).unwrap()
    }

    /// Makes the edits and draws what they changed: whether in part.
    fn edit(&mut self, json: &str) -> (Undo, bool) {
        let ops = Page::ops(json);
        let (undo, changes) = self.live.edit(&ops).unwrap();
        (undo, self.draw(&changes))
    }

    fn undo(&mut self, undo: Undo) -> (Undo, bool) {
        let (again, changes) = self.live.undo(undo).unwrap();
        (again, self.draw(&changes))
    }

    fn draw(&mut self, changes: &crate::book::live::Changes) -> bool {
        let patch = crate::view::patch(self.live.book(), None, &mut self.cache, changes, None, &[])
            .unwrap();
        self.restyled = false;
        match patch {
            Some(patch) => {
                let sheets = patch["sheets"].as_array().unwrap();
                self.restyled = sheets.iter().any(|s| s.get("restyled").is_some());
                assert!(!self.restyled || sheets.iter().all(|s| s.get("cells").is_none()));
                put(&mut self.data, &patch);
                self.last = patch;
                true
            }
            None => {
                self.last = Json::Null;
                self.data = live_data(
                    self.live.book(),
                    "book.xlsx",
                    None,
                    None,
                    &mut self.cache,
                    changes,
                )
                .unwrap();
                false
            }
        }
    }

    /// What the page shows is what drawing the workbook again gives, and what reading its file
    /// gives.
    #[track_caller]
    fn check(&mut self) -> Vec<u8> {
        let again = crate::view::data(self.live.book(), "book.xlsx", None, None).unwrap();
        same(&normal(&self.data), &normal(&again));
        let bytes = self.live.write().unwrap();
        let mut book = Book::open_bytes(&bytes).unwrap();
        let fresh = crate::view::data(&mut book, "book.xlsx", None, None).unwrap();
        same(&contents(&self.data), &contents(&fresh));
        bytes
    }

    fn shown(&self, sheet: &str, at: &str) -> String {
        let at = CellRef::parse(at).unwrap();
        self.data["sheets"]
            .as_array()
            .unwrap()
            .iter()
            .find(|s| s["name"] == sheet)
            .and_then(|s| {
                s["cells"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .find(|c| c["r"] == at.row && c["c"] == at.col)
            })
            .map(|c| c["t"].as_str().unwrap_or_default().to_string())
            .unwrap_or_default()
    }
}

/// Puts what [`crate::view::patch`] gives into the data of the page, as the page does.
fn put(data: &mut Json, patch: &Json) {
    // (What the workbook has besides its sheets, as the page takes it.)
    for (k, v) in patch["book"].as_object().into_iter().flatten() {
        data[k] = v.clone();
    }
    if let Some(images) = patch["images"].as_array() {
        let list = data["images"].as_array_mut().unwrap();
        assert_eq!(list.len() as u64, patch["imagesFrom"].as_u64().unwrap());
        list.extend(images.iter().cloned());
    }
    for p in patch["sheets"].as_array().unwrap() {
        let sheet = data["sheets"]
            .as_array_mut()
            .unwrap()
            .iter_mut()
            .find(|s| s["name"] == p["name"])
            .unwrap();
        let at = |c: &Json| (c["r"].as_u64().unwrap(), c["c"].as_u64().unwrap());
        // Cells inserted and deleted: those the page has moved first.
        for m in p["shift"].as_array().into_iter().flatten() {
            let m = crate::book::live::Moved::of_json(m).unwrap();
            crate::view::shift_cells(sheet["cells"].as_array_mut().unwrap(), &m);
        }
        // (Cells that only look otherwise: their styles and formats, by their numbers.)
        let restyled: Option<Vec<Json>> = p["restyled"].as_array().map(|flat| {
            flat.chunks_exact(4)
                .map(|c| serde_json::json!({ "r": c[0], "c": c[1], "s": c[2], "fm": c[3] }))
                .collect()
        });
        if let Some(cells) = p["cells"].as_array().or(restyled.as_ref()) {
            let all = sheet["cells"].as_array_mut().unwrap();
            for gone in p["gone"].as_array().unwrap() {
                let gone = (gone[0].as_u64().unwrap(), gone[1].as_u64().unwrap());
                all.retain(|c| at(c) != gone);
            }
            for cell in cells {
                let found = all.binary_search_by_key(&at(cell), at);
                if restyled.is_some() {
                    let i = found.unwrap_or_else(|i| {
                        all.insert(i, serde_json::json!({ "r": cell["r"], "c": cell["c"] }));
                        i
                    });
                    let old = all[i].as_object_mut().unwrap();
                    for key in ["s", "fm"] {
                        if cell[key] == 0 {
                            old.remove(key);
                        } else {
                            old.insert(key.into(), cell[key].clone());
                        }
                    }
                    continue;
                }
                match found {
                    Ok(i) => all[i] = cell.clone(),
                    Err(i) => all.insert(i, cell.clone()),
                }
            }
            for (key, from) in [("styles", "stylesFrom"), ("formats", "formatsFrom")] {
                let list = sheet[key].as_array_mut().unwrap();
                assert_eq!(list.len() as u64, p[from].as_u64().unwrap());
                list.extend(p[key].as_array().unwrap().iter().cloned());
            }
            for (key, value) in p["icons"].as_object().unwrap() {
                sheet["icons"][key] = value.clone();
            }
        }
        for (key, value) in p["head"].as_object().unwrap() {
            // (Told as no longer there.)
            if value.is_null() && matches!(key.as_str(), "headings" | "protection" | "condRules") {
                sheet.as_object_mut().unwrap().remove(key);
            } else {
                sheet[key] = value.clone();
            }
        }
    }
}

/// Two lists of sheets are the same (telling the first thing that differs).
#[track_caller]
fn same(a: &[Json], b: &[Json]) {
    assert_eq!(a.len(), b.len());
    for (a, b) in a.iter().zip(b) {
        let (a, b) = (a.as_object().unwrap(), b.as_object().unwrap());
        let name = &b["name"];
        for (key, value) in b {
            if key == "cells" {
                let (x, y) = (a[key].as_array().unwrap(), value.as_array().unwrap());
                for (x, y) in x.iter().zip(y) {
                    assert_eq!(x, y, "a cell of {name}");
                }
                assert_eq!(x.len(), y.len(), "the cells of {name}");
            } else {
                assert_eq!(a.get(key), Some(value), "{key} of {name}");
            }
        }
        assert_eq!(a.len(), b.len(), "{name}");
    }
}

/// The parts of two files that differ, but for how the formats of the cells are numbered: a
/// workbook edited where it is kept writes the formats its cells use, one read again from the
/// file of each edit also those the file listed. The formats of the cells are compared as the
/// page draws them.
#[track_caller]
fn changed_but_formats(a: &[u8], b: &[u8]) -> Vec<String> {
    same(&normal(&view(a)), &normal(&view(b)));
    let texts = |bytes: &[u8]| -> std::collections::BTreeMap<String, String> {
        super::parts(&normalized(bytes))
            .into_iter()
            .filter(|(n, _)| n != "xl/styles.xml")
            .map(|(n, d)| {
                let text = String::from_utf8_lossy(&d).into_owned();
                let text = match n.starts_with("xl/worksheets/") {
                    // (The formats of the columns too.)
                    true => without_formats(&text).replace(" style=\"", " s=\""),
                    false => text,
                };
                let text = match n.starts_with("xl/worksheets/") {
                    true => without_formats(&text),
                    false => text,
                };
                (n, text)
            })
            .collect()
    };
    let (a, b) = (texts(a), texts(b));
    let mut out: Vec<String> = a
        .keys()
        .chain(b.keys())
        .filter(|n| a.get(*n) != b.get(*n))
        .cloned()
        .collect();
    out.sort();
    out.dedup();
    out
}

/// What the cells of the sheets hold and show, without their formats: a format made in the
/// workbook says only what was set, the same read from a file all of it (the font of the
/// workbook, which shows the same).
fn contents(data: &Json) -> Vec<Json> {
    let mut out = Vec::new();
    for sheet in data["sheets"].as_array().unwrap() {
        let cells: Vec<Json> = sheet["cells"]
            .as_array()
            .unwrap()
            .iter()
            .map(|c| {
                let mut o = serde_json::Map::new();
                for key in ["r", "c", "t", "f", "k", "x", "v", "n", "sn", "rt"] {
                    if let Some(v) = c.get(key) {
                        o.insert(key.into(), v.clone());
                    }
                }
                // (A file holds `#VALUE!` for what could not spill.)
                if o.get("t") == Some(&Json::from("#SPILL!")) {
                    o.insert("t".into(), Json::from("#VALUE!"));
                }
                Json::Object(o)
            })
            .collect();
        let mut o = serde_json::Map::new();
        o.insert("cells".into(), Json::Array(cells));
        // (Not how far the sheet goes: a cell emptied is still one of the workbook's, not of the
        // file's.)
        for key in ["name", "merges", "spills", "lists", "invalid"] {
            o.insert(key.into(), sheet[key].clone());
        }
        // (The merged cells in the order of their cells: a file lists them so, the workbook in
        // the order they were merged.)
        if let Some(list) = o["merges"].as_array_mut() {
            list.sort_by_key(|m| (m[0].as_u64(), m[1].as_u64()));
        }
        out.push(Json::Object(o));
    }
    out
}

/// The sheets of the data with the formats of their cells in place of their numbers (which
/// depend on the order the cells were drawn in).
fn normal(data: &Json) -> Vec<Json> {
    let mut out = Vec::new();
    for sheet in data["sheets"].as_array().unwrap() {
        let mut sheet = sheet.clone();
        let styles = sheet["styles"].take();
        let formats = sheet["formats"].take();
        let o = sheet.as_object_mut().unwrap();
        o.remove("styles");
        o.remove("formats");
        o.remove("icons");
        let style = |i: &Json| styles[i.as_u64().unwrap() as usize].clone();
        let format = |i: &Json| formats[i.as_u64().unwrap() as usize].clone();
        for cell in o["cells"].as_array_mut().unwrap() {
            if cell.get("s").is_some() {
                cell["s"] = style(&cell["s"]);
            }
            if cell.get("fm").is_some() {
                cell["fm"] = format(&cell["fm"]);
            }
        }
        for (key, of) in [("rowStyles", true), ("rowFormats", false)] {
            for (_, v) in o[key].as_object_mut().unwrap() {
                *v = if of { style(v) } else { format(v) };
            }
        }
        for (key, of) in [("colStyles", true), ("colFormats", false)] {
            for run in o[key].as_array_mut().unwrap() {
                run[2] = if of { style(&run[2]) } else { format(&run[2]) };
            }
        }
        if !o["baseStyle"].is_null() {
            o["baseStyle"] = style(&o["baseStyle"]);
        }
        out.push(sheet);
    }
    out
}

#[test]
fn typing_into_cells_draws_only_what_changed() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    page.check();
    // A value: its cell, the formulas that read it (on the other sheet too).
    let (_, part) = page.edit(r#"{"op":"set","range":"C2","text":"5"}"#);
    assert!(part);
    assert_eq!(page.shown("Sheet1", "D2"), "600");
    assert_eq!(page.shown("Sheet1", "D4"), "1400");
    assert_eq!(page.shown("Other", "A1"), "2800");
    page.check();
    // Text, a date (which gives its cell a number format), a percentage, a formula; into a
    // column with a format; past the cells drawn.
    for edit in [
        r#"{"op":"set","range":"A4","text":"合計"}"#,
        r#"{"op":"set","range":"E2:E3","text":"2026/4/1"}"#,
        r#"{"op":"set","range":"B4","text":"50%"}"#,
        r#"{"op":"set","range":"H2","text":"=D4/2"}"#,
        r#"{"op":"set","range":"K30","text":"far"}"#,
        r#"{"op":"values","at":"A6","rows":[["a","1"],["=A6&\"x\"",""]]}"#,
        r#"{"op":"clear","range":"A2:B2"}"#,
        r#"{"op":"clear","range":"K30"}"#,
        r#"{"op":"set","sheet":"Other","range":"B2","text":"=A1+1"}"#,
    ] {
        let (_, part) = page.edit(edit);
        assert!(part, "{edit}");
        page.check();
    }
    assert_eq!(page.shown("Sheet1", "E3"), "2026/4/1");
    assert_eq!(page.shown("Sheet1", "D2"), "0");
}

#[test]
fn what_spills_is_drawn_and_taken_back() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    assert_eq!(page.shown("Sheet1", "F3"), "3");
    // A value in the way of what spills, and taken away again.
    let (undo, _) = page.edit(r#"{"op":"set","range":"F2","text":"x"}"#);
    assert_eq!(page.shown("Sheet1", "F1"), "#SPILL!");
    assert_eq!(page.shown("Sheet1", "F3"), "");
    page.check();
    let (redo, _) = page.undo(undo);
    assert_eq!(page.shown("Sheet1", "F3"), "3");
    page.check();
    page.undo(redo);
    assert_eq!(page.shown("Sheet1", "F1"), "#SPILL!");
    page.check();
    // A formula that spills typed in, longer, shorter, and cleared.
    for (edit, last) in [
        (r#"{"op":"clear","range":"F2"}"#, "3"),
        (r#"{"op":"set","range":"F1","text":"=SEQUENCE(5)"}"#, "3"),
        (r#"{"op":"set","range":"F1","text":"=SEQUENCE(2)"}"#, ""),
        (r#"{"op":"clear","range":"F1"}"#, ""),
    ] {
        page.edit(edit);
        assert_eq!(page.shown("Sheet1", "F3"), last, "{edit}");
        page.check();
    }
}

#[test]
fn edits_are_undone_and_made_again() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    let (a, _) = page.edit(r#"{"op":"set","range":"C2","text":"5"}"#);
    let (b, _) = page.edit(r#"{"op":"set","range":"E2:E3","text":"2026/4/1"}"#);
    let (c, _) = page.edit(
        r#"[{"op":"clear","range":"A1:D4"},{"op":"values","at":"B2","rows":[["1","=B2+1"]]}]"#,
    );
    let edited = normal(&page.data);
    page.check();
    let (c, _) = page.undo(c);
    assert_eq!(page.shown("Sheet1", "D4"), "1400");
    page.check();
    let (b, _) = page.undo(b);
    // (The date's number format went with it.)
    page.check();
    let (a, _) = page.undo(a);
    assert_eq!(normal(&page.data), first);
    // The file is the one read at first again, cell for cell.
    let out = page.check();
    assert_eq!(view(&out)["sheets"], view(&bytes)["sheets"]);
    let (_, _) = page.undo(a);
    let (_, _) = page.undo(b);
    let (c, _) = page.undo(c);
    assert_eq!(normal(&page.data), edited);
    page.check();
    page.undo(c);
    assert_eq!(page.shown("Sheet1", "D4"), "1400");
    page.check();
}

/// The runs of the text of a cell as the page shows them (`rt`), or null.
fn runs_shown(data: &Json, sheet: &str, at: &str) -> Json {
    let at = CellRef::parse(at).unwrap();
    data["sheets"]
        .as_array()
        .unwrap()
        .iter()
        .find(|s| s["name"] == sheet)
        .and_then(|s| {
            s["cells"]
                .as_array()
                .unwrap()
                .iter()
                .find(|c| c["r"] == at.row && c["c"] == at.col)
        })
        .and_then(|c| c.get("rt").cloned())
        .unwrap_or(Json::Null)
}

#[test]
fn characters_given_formats_are_made_in_place_and_undone() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    // Part of the text made bold (`set` with `runs`), in a large workbook not written again.
    let edit = r#"{"op":"set","range":"A2","text":"りんご","runs":[{"t":"り"},{"t":"んご","f":{"b":true}}]}"#;
    let (undo, part) = page.edit(edit);
    assert!(part);
    assert_eq!(page.shown("Sheet1", "A2"), "りんご");
    assert!(runs_shown(&page.data, "Sheet1", "A2").is_array());
    let out = page.check();
    // The file is the one the edit of the file gives.
    let file = apply(&bytes, &Page::ops(edit)).unwrap();
    assert_eq!(changed(&file, &out), Vec::<String>::new());
    // Undone: plain text again; made again.
    let (redo, _) = page.undo(undo);
    assert!(runs_shown(&page.data, "Sheet1", "A2").is_null());
    assert_eq!(normal(&page.data), first);
    page.check();
    page.undo(redo);
    assert!(runs_shown(&page.data, "Sheet1", "A2").is_array());
    page.check();
    // Typed again without runs: plain.
    page.edit(r#"{"op":"set","range":"A2","text":"りんご"}"#);
    assert!(runs_shown(&page.data, "Sheet1", "A2").is_null());
    page.check();
}

/// The furigana of a cell as the page has them (`ph`), or null.
fn furigana_shown(data: &Json, at: &str) -> Json {
    let at = CellRef::parse(at).unwrap();
    data["sheets"][0]["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["r"] == at.row && c["c"] == at.col)
        .and_then(|c| c.get("ph").cloned())
        .unwrap_or(Json::Null)
}

#[test]
fn furigana_are_edited_shown_in_part_and_undone() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    // ふりがなの編集 and ふりがなの表示, as the page makes them.
    let edit = r#"[{"op":"phonetic","range":"A2","reading":"りんご"},{"op":"phonetic","range":"A2:A3","visible":true}]"#;
    let (undo, part) = page.edit(edit);
    assert!(part);
    assert_eq!(
        furigana_shown(&page.data, "A2"),
        json!({ "on": true, "r": [[0, 3, "リンゴ"]], "k": 1, "al": 1, "f": { "name": "游ゴシック", "size": 6.0 } })
    );
    assert_eq!(furigana_shown(&page.data, "A3")["on"], json!(true));
    let out = page.check();
    // The file is the one the edit of the file gives.
    let file = apply(&bytes, &Page::ops(edit)).unwrap();
    assert_eq!(changed(&file, &out), Vec::<String>::new());
    // Undone: none; made again.
    let (redo, _) = page.undo(undo);
    assert!(furigana_shown(&page.data, "A2").is_null());
    assert_eq!(normal(&page.data), first);
    page.check();
    page.undo(redo);
    assert_eq!(
        furigana_shown(&page.data, "A2")["r"],
        json!([[0, 3, "リンゴ"]])
    );
    page.check();
}

#[test]
fn an_edit_refused_leaves_the_workbook_as_it_was() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    // The input rule of C2:C3 (1 to 100): checked after the value is in, which is taken back.
    let ops = Page::ops(
        r#"[{"op":"set","range":"A9","text":"kept?"},{"op":"set","range":"C2","text":"500"},{"op":"validate","range":"C2"}]"#,
    );
    let message = page.live.edit(&ops).map(|_| ()).unwrap_err();
    assert!(!message.is_empty());
    assert!(!page.live.dirty());
    let none = crate::book::live::Changes::default();
    assert!(page.draw(&none));
    assert_eq!(normal(&page.data), first);
    assert_eq!(page.live.write().unwrap(), bytes);
    // A formula that cannot be read.
    let ops = Page::ops(r#"{"op":"set","range":"A9","text":"=SUM("}"#);
    assert!(page.live.edit(&ops).is_err());
    assert_eq!(page.live.write().unwrap(), bytes);
    // A value the rule allows: the cells it no longer refuses are told.
    let (_, part) =
        page.edit(r#"[{"op":"set","range":"C2","text":"50"},{"op":"validate","range":"C2"}]"#);
    assert!(part);
    page.check();
}

#[test]
fn the_file_written_is_the_one_an_edit_of_the_file_gives() {
    // (A workbook with a chart, buttons, conditional formats: its sheets are drawn whole.)
    let edits = [
        r#"{"op":"set","range":"C2","text":"7"}"#,
        r#"[{"op":"set","range":"A3","text":"x"},{"op":"set","range":"G4","text":"=C2*2"}]"#,
        r#"{"op":"clear","range":"B4:C4"}"#,
    ];
    let book = Book::open_bytes_as(BOOK, false).unwrap();
    let mut live = Live::new(BOOK.to_vec(), Kept::of(book));
    let mut file = BOOK.to_vec();
    for edit in edits {
        live.edit(&ops(edit)).unwrap();
        file = apply(&file, &ops(edit)).unwrap();
    }
    let out = live.write().unwrap();
    assert_eq!(changed(&file, &out), Vec::<String>::new());
    // Written once more with nothing typed since: the same file.
    assert_eq!(live.write().unwrap(), out);
    // And edited further from there.
    live.edit(&ops(r#"{"op":"set","range":"C2","text":"3"}"#))
        .unwrap();
    let out = live.write().unwrap();
    let file = apply(&file, &ops(r#"{"op":"set","range":"C2","text":"3"}"#)).unwrap();
    assert_eq!(changed(&file, &out), Vec::<String>::new());
    assert_eq!(cell(&out, "Data", "D2", Read::Value), "360");
}

#[test]
fn sheets_drawn_from_other_cells_are_drawn_whole() {
    let mut page = Page::open(BOOK);
    let ops = ops(r#"{"op":"set","range":"C2","text":"7"}"#);
    let (_, changes) = page.live.edit(&ops).unwrap();
    let part = page.draw(&changes);
    let bytes = page.live.write().unwrap();
    let mut book = Book::open_bytes(&bytes).unwrap();
    let fresh = crate::view::data(&mut book, "book.xlsx", None, None).unwrap();
    if !part {
        // (The pictures and the markers of the drawings are numbered alike.)
        assert_eq!(page.data["sheets"], fresh["sheets"]);
    } else {
        assert_eq!(normal(&page.data), normal(&fresh));
    }
}

#[test]
fn formats_given_to_cells_are_drawn_in_part_and_undone() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    // (Cells with values, empty cells, a cell next to formats of its own.)
    let edits = [
        r##"{"op":"format","range":"B2:C3","set":{"bold":true,"fill":"#DDEEFF"}}"##,
        r##"{"op":"format","range":"A2:E5","set":{"border":"all"}}"##,
        r##"[{"op":"set","range":"G2","text":"0.5"},{"op":"format","range":"G2","set":{"numberFormat":"0%"}}]"##,
        r##"{"op":"format","range":"A1:B1","set":{"bold":false,"fontSize":14}}"##,
    ];
    let mut undos = Vec::new();
    let mut file = bytes.clone();
    for edit in edits {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        undos.push(undo);
        file = apply(&file, &Page::ops(edit)).unwrap();
        // The file written is the one the edit of the file gives.
        let out = page.check();
        assert_eq!(
            changed_but_formats(&file, &out),
            Vec::<String>::new(),
            "{edit}"
        );
    }
    assert_eq!(page.shown("Sheet1", "G2"), "50%");
    let edited = normal(&page.data);
    // Undone from the last, the page shows the workbook as it was read.
    let mut again = Vec::new();
    while let Some(undo) = undos.pop() {
        let (redo, part) = page.undo(undo);
        assert!(part);
        again.push(redo);
        page.check();
    }
    assert_eq!(normal(&page.data), first);
    // The file has the cells as it had them (a cell that had a format for a while has the
    // workbook's own written out, which shows the same).
    let out = page.check();
    let written = view(&out);
    same(&contents(&written), &contents(&view(&bytes)));
    let sheet = &written["sheets"][0];
    for cell in sheet["cells"].as_array().unwrap() {
        if cell["r"] == 0 {
            continue;
        }
        let css = cell["s"]
            .as_u64()
            .and_then(|s| sheet["styles"][s as usize].as_str())
            .unwrap_or_default();
        assert!(
            !css.contains("bold") && !css.contains("border"),
            "{cell}: {css}"
        );
    }
    // And made again.
    while let Some(redo) = again.pop() {
        page.undo(redo);
    }
    assert_eq!(normal(&page.data), edited);
    page.check();
}

#[test]
fn formats_of_whole_rows_columns_and_sheets_are_drawn_in_part_and_undone() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    // (Columns and rows with cells and without, the whole sheet, a column that has a format,
    // with what is typed; the lines of borders, which are those of every cell of a whole row
    // or column.)
    let edits = [
        r##"{"op":"format","range":"B:B","set":{"bold":true}}"##,
        r##"{"op":"format","range":"2:3","set":{"fill":"#DDEEFF"}}"##,
        r##"{"op":"format","range":"A:XFD","set":{"fontSize":12}}"##,
        r##"{"op":"format","range":"C:D","set":{"border":"all"}}"##,
        r##"{"op":"format","range":"6:7","set":{"border":"all"}}"##,
        r##"{"op":"format","range":"J:K","set":{"border":"outline"}}"##,
        r##"{"op":"format","range":"9:9","set":{"border":"thick"}}"##,
        r##"[{"op":"set","range":"A6","text":"x"},{"op":"format","range":"A:A","set":{"italic":true}},{"op":"set","range":"A7","text":"y"}]"##,
        r##"{"op":"format","range":"H:H","set":{"italic":false,"color":"#FF0000"}}"##,
        r##"{"op":"format","range":"A:B","set":{"numberFormat":"0.00"}}"##,
        r##"{"op":"clearFormats","range":"B:B"}"##,
        r##"{"op":"clearFormats","range":"2:2"}"##,
        r##"{"op":"format","range":"A:XFD","set":{"border":"all"}}"##,
        r##"{"op":"format","range":"A1:D4","set":{"border":"none"}}"##,
    ];
    let widthless = |bytes: &[u8]| {
        let mut sheets = normal(&view(bytes));
        for sheet in &mut sheets {
            sheet.as_object_mut().unwrap().remove("colWidths");
        }
        sheets
    };
    let mut undos = Vec::new();
    let mut file = bytes.clone();
    for edit in edits {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        // Formats that only change how the cells look are told as numbers, those that change
        // what they show (a number format, with something typed) as the cells.
        let looks = !["numberFormat", "clearFormats", r#""op":"set""#]
            .iter()
            .any(|k| edit.contains(k));
        assert_eq!(page.restyled, looks, "{edit}");
        undos.push(undo);
        file = apply(&file, &Page::ops(edit)).unwrap();
        // The file written is the one the edit of the file gives.
        let out = page.check();
        if edit.contains("clearFormats") {
            // (A column that lost its format is no longer one the file tells of; the file
            // edited still tells its width, the one every column has.)
            same(&widthless(&file), &widthless(&out));
            file = out;
        } else {
            assert_eq!(
                changed_but_formats(&file, &out),
                Vec::<String>::new(),
                "{edit}"
            );
        }
        // No cell is made down to the end of the sheet to keep a line.
        let used = page.live.book().used_range(0).unwrap();
        assert!(used.end.row < 20 && used.end.col < 20, "{edit}: {used:?}");
    }
    let edited = normal(&page.data);
    // Undone from the last, the page shows the workbook as it was read, and the file has what
    // it had.
    let mut again = Vec::new();
    while let Some(undo) = undos.pop() {
        let (redo, part) = page.undo(undo);
        assert!(part);
        again.push(redo);
        page.check();
    }
    assert_eq!(normal(&page.data), first);
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&bytes)));
    // And made again.
    while let Some(redo) = again.pop() {
        let (_, part) = page.undo(redo);
        assert!(part);
    }
    assert_eq!(normal(&page.data), edited);
    let out = page.check();
    same(&widthless(&file), &widthless(&out));
}

/// [`plain`] with conditional formats (rules of their own cells, of the whole range, of other
/// cells and of another sheet) and a chart of A1:B3.
fn ruled() -> Vec<u8> {
    apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"J1","rows":[["5"],["8"],["3"],["9"],["1"],["7"]]},
            {"op":"conditional","range":"J1:J6","type":"colorScale","colors":["F8696B","FFEB84","63BE7B"]},
            {"op":"conditional","range":"J1:J6","type":"iconSet","icons":"3Arrows"},
            {"op":"conditional","range":"K1:K6","type":"dataBar","colors":["#638EC6"]},
            {"op":"conditional","range":"J1:J6","type":"top10","rank":2,"format":{"bold":true}},
            {"op":"conditional","range":"C2:C3","type":"cellIs","operator":"greaterThan","values":["5"],"format":{"fill":"#FFC7CE","numberFormat":"0.0"}},
            {"op":"conditional","range":"E2:E4","type":"expression","formula":"$C$2>4","format":{"fill":"#C6EFCE","border":"FF0000"}},
            {"op":"conditional","sheet":"Other","range":"B1:B2","type":"expression","formula":"Sheet1!$C$3>10","format":{"italic":true}},
            {"op":"values","sheet":"Other","at":"B1","rows":[["x"]]},
            {"op":"chart","source":"A1:B3","at":"N2"}]"##,
        ),
    )
    .unwrap()
}

/// The cells of a page's sheets written as JSON text as they are drawn (RAS on web) are those
/// drawn as JSON values: as they were drawn, as they are taken again of the cache, and once an
/// edit drew some of them again in part.
#[test]
fn cells_written_as_they_are_drawn_are_the_cells_drawn() {
    use crate::view::{is_written, json_text};
    let dated = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"A6","rows":[["2024/5/1","3.5","12:30","1e21"]]},
            {"op":"format","range":"B6","set":{"numberFormat":"0.0%"}},
            {"op":"values","at":"A7","rows":[["\"quoted\" \\ back\nline","<b>x</b>","-0.1","TRUE"]]}]"##,
        ),
    )
    .unwrap();
    let read = |data: &Json| -> Json { serde_json::from_str(&json_text(data)).unwrap() };
    let mut taken = 0;
    for bytes in [plain(), ruled(), dated] {
        let draw = |cache: &mut SheetCache| {
            let mut b = Book::open_bytes_as(&bytes, false).unwrap();
            data_cached(&mut b, "book.xlsx", None, None, None, Some(cache)).unwrap()
        };
        let values = draw(&mut SheetCache::default());
        let mut cache = SheetCache::written();
        let written = draw(&mut cache);
        assert!(written["sheets"].as_array().unwrap().iter().any(is_written));
        assert_eq!(read(&written), values);
        // Taken again from the cache.
        cache.reuse = cache.sheets.keys().cloned().collect();
        taken += cache.reuse.len();
        assert_eq!(read(&draw(&mut cache)), values);
    }
    assert!(taken > 0);
    // An edit drawn in part: the page has what a page whose cells were values has.
    let bytes = plain();
    let edit = Page::ops(r#"[{"op":"set","range":"C2","text":"7"}]"#);
    let mut pages = [SheetCache::default(), SheetCache::written()].map(|mut cache| {
        let book = Book::open_bytes_as(&bytes, false).unwrap();
        let mut live = Live::new(bytes.to_vec(), Kept::of(book));
        let data =
            data_cached(live.book(), "book.xlsx", None, None, None, Some(&mut cache)).unwrap();
        let (_, changes) = live.edit(&edit).unwrap();
        let patch = crate::view::patch(live.book(), None, &mut cache, &changes, None, &[])
            .unwrap()
            .unwrap();
        // Then the workbook whole again (its sheets taken again where they can be).
        cache.reuse = cache.sheets.keys().cloned().collect();
        let again = live_data(live.book(), "book.xlsx", None, None, &mut cache, &changes).unwrap();
        // (The cells that changed are written as text too.)
        let texts = patch["sheets"].as_array().unwrap();
        assert_eq!(texts.iter().all(is_written), cache.written);
        (read(&data), read(&patch), read(&again))
    });
    let [(d1, p1, a1), (d2, p2, a2)] = &mut pages;
    assert_eq!(d1, d2);
    assert_eq!(p1, p2);
    assert_eq!(a1, a2);
}

#[test]
fn conditional_formats_and_charts_are_drawn_in_part() {
    let bytes = ruled();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    let css = |page: &Page, sheet: usize, r: u32, c: u32| {
        let sheet = &page.data["sheets"][sheet];
        sheet["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["r"] == r && x["c"] == c)
            .and_then(|x| x["s"].as_u64())
            .and_then(|s| sheet["styles"][s as usize].as_str())
            .unwrap_or_default()
            .to_string()
    };
    // (Empty cells within the cells used: drawn once the rule gives them a fill.)
    assert!(!css(&page, 0, 1, 4).contains("#C6EFCE"));
    // A value of the scale: the colors, icons and ranks of the other cells of the range follow;
    // a cell another rule reads: the cells of that rule, an empty one too; a rule of another
    // sheet; a cell that gets a bar; a rule whose number format shows the cell otherwise.
    let edits = [
        r#"{"op":"set","range":"J3","text":"100"}"#,
        r#"{"op":"set","range":"C2","text":"6"}"#,
        r#"{"op":"set","range":"C3","text":"50"}"#,
        r#"{"op":"values","at":"K1","rows":[["1"],["2"],["4"]]}"#,
        r#"{"op":"clear","range":"J1:J2"}"#,
        r##"{"op":"format","range":"J4:K5","set":{"fill":"#EEEEEE"}}"##,
    ];
    let mut undos = Vec::new();
    let mut file = bytes.clone();
    for edit in edits {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        undos.push(undo);
        file = apply(&file, &Page::ops(edit)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{edit}");
    }
    assert!(css(&page, 0, 1, 4).contains("#C6EFCE"));
    assert!(css(&page, 0, 3, 4).contains("#C6EFCE"));
    assert!(css(&page, 1, 0, 1).contains("italic"));
    assert_eq!(page.shown("Sheet1", "C2"), "6.0");
    // Undone: as it was.
    while let Some(undo) = undos.pop() {
        let (_, part) = page.undo(undo);
        assert!(part);
        page.check();
    }
    assert_eq!(normal(&page.data), first);
    // A cell the chart is drawn from: the cells in part, and the chart drawn again.
    let chart = |page: &Page| page.data["sheets"][0]["objects"].clone();
    let before = chart(&page);
    let (_, part) = page.edit(r#"{"op":"set","range":"B2","text":"999"}"#);
    assert!(part);
    assert_ne!(chart(&page), before);
    page.check();
    // (And in part again from there.)
    let (_, part) = page.edit(r#"{"op":"set","range":"J6","text":"0"}"#);
    assert!(part);
    page.check();
    // How the cells the chart is drawn from look is not what it is drawn from: in part. What
    // they show (a number format) is.
    let (_, part) = page.edit(r##"{"op":"format","range":"A:B","set":{"bold":true}}"##);
    assert!(part && page.restyled);
    page.check();
    let before = chart(&page);
    let (_, part) = page.edit(r##"{"op":"format","range":"B2","set":{"numberFormat":"0.0"}}"##);
    assert!(part && !page.restyled);
    assert_ne!(chart(&page), before);
    page.check();
}

#[test]
fn sizes_of_rows_and_columns_are_given_in_part_and_undone() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    let edits = [
        r#"{"op":"size","range":"B:C","px":160}"#,
        r#"{"op":"size","range":"3:4","px":40}"#,
        r#"{"op":"fit","rows":[[1,30]]}"#,
        // (With what is typed: the row fitted to it.)
        r#"[{"op":"set","range":"A7","text":"tall"},{"op":"format","range":"A7","set":{"fontSize":20}},{"op":"fit","rows":[[6,34]]}]"#,
        r#"[{"op":"size","range":"B:B","px":50},{"op":"size","range":"6:6","px":12}]"#,
    ];
    let mut undos = Vec::new();
    let mut file = bytes.clone();
    for edit in edits {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        undos.push(undo);
        file = apply(&file, &Page::ops(edit)).unwrap();
        // The file written is the one the edit of the file gives.
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{edit}");
    }
    let sheet = &page.data["sheets"][0];
    assert_eq!(sheet["colWidths"][1], 50.0, "{}", sheet["colWidths"]);
    assert_eq!(sheet["colWidths"][2], 160.0, "{}", sheet["colWidths"]);
    assert_eq!(sheet["rowHeights"][2], 40.0, "{}", sheet["rowHeights"]);
    let edited = normal(&page.data);
    assert_ne!(edited, first);
    // Undone from the last, the page shows the workbook as it was read, and its file has the
    // sizes it had.
    let mut again = Vec::new();
    while let Some(undo) = undos.pop() {
        let (redo, part) = page.undo(undo);
        assert!(part);
        again.push(redo);
        page.check();
    }
    assert_eq!(normal(&page.data), first);
    let out = page.check();
    let (was, now) = (view(&bytes), view(&out));
    for key in ["colWidths", "rowHeights", "customRows"] {
        assert_eq!(was["sheets"][0][key], now["sheets"][0][key], "{key}");
    }
    // And made again.
    while let Some(redo) = again.pop() {
        let (_, part) = page.undo(redo);
        assert!(part);
    }
    assert_eq!(normal(&page.data), edited);
    page.check();
    // The size of every row or column, the sheet's own: on the workbook as the others are.
    let (undo, _) = page.edit(r#"{"op":"size","range":"A:XFD","px":90}"#);
    let out = page.check();
    assert_eq!(view(&out)["sheets"][0]["colWidths"][5], 90.0);
    page.undo(undo);
    page.check();
    // Rows hidden or shown again where they are grouped (the groups fold or unfold) are made
    // on the workbook as the others are.
    let grouped = apply(
        &bytes,
        &Page::ops(
            r#"[{"op":"outline","range":"2:3","level":2},{"op":"size","range":"4:4","px":0}]"#,
        ),
    )
    .unwrap();
    let mut page = Page::open(&grouped);
    let mut file = grouped.clone();
    let mut undos = Vec::new();
    for edit in [
        r#"{"op":"hide","range":"2:3","hidden":true}"#,
        r#"{"op":"size","range":"2:3","px":20}"#,
        r#"{"op":"size","range":"4:5","px":30}"#,
        r#"{"op":"size","range":"2:3","px":0}"#,
    ] {
        undos.push(page.edit(edit).0);
        file = apply(&file, &Page::ops(edit)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{edit}");
    }
    while let Some(undo) = undos.pop() {
        page.undo(undo);
        page.check();
    }
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&grouped)));
    assert_eq!(
        view(&out)["sheets"][0]["outline"],
        view(&grouped)["sheets"][0]["outline"]
    );
}

#[test]
fn cells_pasted_filled_and_merged_are_drawn_in_part_and_undone() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"A6","rows":[["a","1"],["b","2"],["a","3"]]},
            {"op":"merge","range":"A9:B9"},
            {"op":"format","range":"A6:B6","set":{"borders":{"bottom":"thin"},"fill":"#DDEBF7"}}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    let edits = [
        // Copied with their formats and their merged cells, onto cells of another size too.
        r#"{"op":"copy","from":"A6:B9","to":"J1"}"#,
        r#"{"op":"copy","from":"A2:D2","to":"A12:D15"}"#,
        r#"{"op":"copy","sheet":"Other","fromSheet":"Sheet1","from":"A1:D4","to":"B2"}"#,
        r#"{"op":"pasteSpecial","from":"D2:D4","to":"L1","paste":"values"}"#,
        r#"{"op":"pasteSpecial","from":"A1:D1","to":"L6","paste":"formats"}"#,
        r#"{"op":"pasteSpecial","from":"B2:B3","to":"C2","paste":"values","operation":"add"}"#,
        // Filled down, and continued as a series.
        r#"{"op":"fill","range":"D3:D5"}"#,
        r#"{"op":"autofill","from":"B6:B8","to":"B6:B11"}"#,
        // Merged, taken apart, their formats cleared (the merged cells with them).
        r#"{"op":"merge","range":"F6:G7"}"#,
        r#"{"op":"unmerge","range":"A9:B9"}"#,
        r#"{"op":"clearFormats","range":"A1:K8"}"#,
    ];
    let mut undos = Vec::new();
    let mut file = bytes.clone();
    for edit in edits {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        undos.push(undo);
        file = apply(&file, &Page::ops(edit)).unwrap();
        // The file written is the one the edit of the file gives.
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{edit}");
    }
    let edited = normal(&page.data);
    assert_ne!(edited, first);
    // Undone from the last, the page shows the workbook as it was read.
    let mut again = Vec::new();
    while let Some(undo) = undos.pop() {
        let (redo, part) = page.undo(undo);
        assert!(part);
        again.push(redo);
        page.check();
    }
    assert_eq!(normal(&page.data), first);
    // (So does its file.)
    let out = page.check();
    same(&normal(&view(&out)), &normal(&view(&bytes)));
    // And made again.
    while let Some(redo) = again.pop() {
        let (_, part) = page.undo(redo);
        assert!(part);
    }
    assert_eq!(normal(&page.data), edited);
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&file)));
    // Whole rows and columns, the widths of columns: made on the workbook as the others are.
    for edit in [
        r#"{"op":"copy","from":"A:A","to":"N1"}"#,
        r#"{"op":"fill","range":"2:4"}"#,
        r#"{"op":"pasteSpecial","from":"A1:B2","to":"N1","paste":"columnWidths"}"#,
        r#"{"op":"move","from":"A:B","to":"N1"}"#,
    ] {
        let (undo, _) = page.edit(edit);
        let was = file.clone();
        file = apply(&file, &Page::ops(edit)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{edit}");
        page.undo(undo);
        let out = page.check();
        same(&contents(&view(&out)), &contents(&view(&was)));
        file = was;
    }
    // An edit refused leaves the workbook as it was: its cells and its merged cells.
    let before = normal(&page.data);
    let refused = page.live.edit(&Page::ops(
        r#"[{"op":"copy","from":"A6:B9","to":"J20"},{"op":"set","range":"A1","text":"=SUM("}]"#,
    ));
    assert!(refused.is_err());
    let nothing = crate::book::live::Changes::default();
    assert!(page.draw(&nothing));
    assert_eq!(normal(&page.data), before);
    page.check();
}

impl Page {
    /// The workbook drawn again whole, with the sheets kept of it that are taken again as they
    /// are: what drawing it from nothing shows, and what its file read again shows.
    #[track_caller]
    fn whole(&mut self) {
        self.cache.reuse = self.cache.sheets.keys().cloned().collect();
        self.data = data_cached(
            self.live.book(),
            "book.xlsx",
            None,
            None,
            None,
            Some(&mut self.cache),
        )
        .unwrap();
        self.cache.reuse.clear();
        let again = crate::view::data(self.live.book(), "book.xlsx", None, None).unwrap();
        same(&normal(&self.data), &normal(&again));
        self.check();
    }
}

#[test]
fn edits_of_whole_ranges_are_drawn_in_part() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"A6","rows":[["a","1"],["b","2"],["a","3"],["c","4"],["b","5"]]},
            {"op":"set","range":"D10","text":"=SUBTOTAL(109,B6:B10)"},
            {"op":"conditional","range":"B6:B10","type":"cellIs","operator":"greaterThan","values":["3"],"format":{"fill":"#FFC7CE"}}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let sheet = |page: &Page, key: &str| page.data["sheets"][0][key].clone();
    let mut undos = Vec::new();
    for edit in [
        // Rows hidden and shown again (what is calculated leaves them out).
        r#"{"op":"hide","range":"7:8","hidden":true}"#,
        r#"{"op":"hide","range":"7:8","hidden":false}"#,
        r#"{"op":"hide","range":"G:H","columns":true,"hidden":true}"#,
        // Cells filled, copied, moved, merged.
        r#"{"op":"fill","range":"B6:C10","dir":"right"}"#,
        r#"{"op":"copy","from":"A6:B7","to":"J1"}"#,
        r#"{"op":"move","from":"J1:K2","to":"J4"}"#,
        r#"{"op":"autofill","from":"B6:B10","to":"B6:B14"}"#,
        r#"{"op":"merge","range":"J8:K9"}"#,
        r#"{"op":"unmerge","range":"J8:K9"}"#,
        r#"{"op":"clearFormats","range":"A1:B1"}"#,
        // The sheet's filter put on, given the rows to show, taken away.
        r#"{"op":"filter","range":"A5:B10"}"#,
        r#"{"op":"filterBy","column":"A","values":["a"]}"#,
        r#"{"op":"filterBy","column":"A","clear":true}"#,
        r#"{"op":"filter","off":true}"#,
    ] {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        undos.push(undo);
        page.check();
    }
    assert_eq!(sheet(&page, "filter"), Json::Null);
    page.whole();
    // The cells of another sheet: that sheet only, and the sheets kept are still what the
    // file shows.
    let (undo, part) = page.edit(r#"{"op":"fill","sheet":"Other","range":"A1:A3"}"#);
    assert!(part);
    undos.push(undo);
    page.whole();
    // Rows inserted move the cells: the page moves those it has.
    let (undo, part) = page.edit(r#"{"op":"insert","range":"3:3","shift":"down"}"#);
    assert!(part);
    undos.push(undo);
    page.check();
    let (undo, part) = page.edit(r#"{"op":"hide","range":"2:2","hidden":true}"#);
    assert!(part);
    undos.push(undo);
    page.whole();
    // Undone from the last: the file as it was.
    while let Some(undo) = undos.pop() {
        page.undo(undo);
        page.check();
    }
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&bytes)));
}

#[test]
fn a_filter_put_on_rows_hidden_by_hand_filters_by_no_column() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"A6","rows":[["k","n"],["a","1"],["b","2"],["a","3"],["c","4"],["b","5"]]},
            {"op":"hide","range":"8:9","hidden":true},
            {"op":"filter","range":"A6:B11"}]"##,
        ),
    )
    .unwrap();
    // The rows stay hidden, and no heading's button tells of a filter.
    let sheet = |b: &[u8]| view(b)["sheets"][0].clone();
    let hidden = |s: &Json| -> Vec<usize> {
        let heights = s["rowHeights"].as_array().unwrap();
        (0..heights.len()).filter(|r| heights[*r] == 0.0).collect()
    };
    let s = sheet(&bytes);
    assert_eq!(s["filter"], "A6:B11");
    assert_eq!(s["filterColumns"], serde_json::json!({}));
    assert_eq!(hidden(&s), [7, 8]);
    // Filtered by a column and no longer: every row of the filter shows again.
    let by = apply(
        &bytes,
        &Page::ops(r#"{"op":"filterBy","column":"B","criteria":[[">","3"]]}"#),
    )
    .unwrap();
    let s = sheet(&by);
    assert_eq!(hidden(&s), [6, 7, 8]);
    assert_eq!(s["filterColumns"].as_object().unwrap().len(), 1);
    let clear = apply(
        &by,
        &Page::ops(r#"{"op":"filterBy","column":"B","clear":true}"#),
    )
    .unwrap();
    let s = sheet(&clear);
    assert_eq!(hidden(&s), Vec::<usize>::new());
    assert_eq!(s["filterColumns"], serde_json::json!({}));
}

/// The sheets a patch tells of, with what else it tells of them (`head`).
fn told(patch: &Json) -> Vec<(String, Vec<String>)> {
    patch["sheets"]
        .as_array()
        .unwrap()
        .iter()
        .map(|s| {
            let mut keys: Vec<String> = s["head"].as_object().unwrap().keys().cloned().collect();
            keys.sort();
            (s["name"].as_str().unwrap().to_string(), keys)
        })
        .collect()
}

#[test]
fn controls_linked_to_cells_are_drawn_again_with_the_cells_in_part() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"set","range":"G2","text":"TRUE"},
            {"op":"control","control":"checkBox","at":"H2","width":100,"height":22,"link":"$G$2","text":"済み"},
            {"op":"control","control":"listBox","at":"H5","width":100,"height":60,"items":"$A$2:$A$3","link":"$G$3"},
            {"op":"set","sheet":"Other","range":"C1","text":"x"},
            {"op":"conditional","sheet":"Other","range":"D1","type":"expression","formula":"TRUE","format":{"bold":true}}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let objects = |page: &Page| page.data["sheets"][0]["objects"].clone();
    assert_eq!(objects(&page).as_array().unwrap().len(), 2);
    // The cell a check box is linked to, the items of a list: the cells and the controls of
    // that sheet only (not the other sheet, which has a conditional format).
    for edit in [
        r#"{"op":"set","range":"G2","text":"FALSE"}"#,
        r#"{"op":"set","range":"A2","text":"ぶどう"}"#,
        r#"{"op":"set","range":"G3","text":"2"}"#,
    ] {
        let before = objects(&page);
        let (_, part) = page.edit(edit);
        assert!(part, "{edit}");
        let told = told(&page.last);
        assert_eq!(told.len(), 1, "{edit}: {told:?}");
        assert_eq!(told[0].0, "Sheet1");
        assert!(
            told[0].1.contains(&"objects".to_string()),
            "{edit}: {told:?}"
        );
        assert_ne!(objects(&page), before, "{edit}");
        page.check();
    }
    // A cell no control reads: its objects are not drawn again.
    let (_, part) = page.edit(r#"{"op":"set","range":"C3","text":"4"}"#);
    assert!(part);
    assert!(
        told(&page.last)
            .iter()
            .all(|(_, keys)| !keys.contains(&"objects".to_string()))
    );
    page.check();
    // Rows given another size, above the controls: the sheet in part, its objects drawn again
    // (given when they differ: the page places them where the rows are now).
    let (undo, part) = page.edit(r#"{"op":"size","range":"1:1","px":60}"#);
    assert!(part);
    assert!(told(&page.last)[0].1.contains(&"rowHeights".to_string()));
    page.check();
    let (_, part) = page.undo(undo);
    assert!(part);
    page.check();
}

#[test]
fn cells_moved_and_rows_hidden_are_drawn_in_part_and_undone() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"A6","rows":[["a","1"],["b","2"],["a","3"],["c","4"],["b","5"]]},
            {"op":"set","range":"D10","text":"=SUBTOTAL(109,B6:B10)"},
            {"op":"set","sheet":"Other","range":"A2","text":"=SUM(Sheet1!C2:C3)"},
            {"op":"name","name":"Prices","ref":"=Sheet1!$B$2:$B$3"},
            {"op":"set","range":"E6","text":"=SUM(Prices)"}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    // (After the file was written, the cells a spill left keep the format it gave them: the
    // sheet goes as far, so what the cells hold is compared.)
    let first = contents(&page.data);
    let formula = |page: &Page, sheet: usize, r: u32, c: u32| {
        page.data["sheets"][sheet]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|x| x["r"] == r && x["c"] == c)
            .map(|x| x["f"].as_str().unwrap_or_default().to_string())
            .unwrap_or_default()
    };
    // Rows hidden (SUBTOTAL leaves them out), shown again by a size, hidden by a size of 0;
    // cells moved (the formulas that read them follow, on the other sheet too), a spill moved
    // (laid out again where it goes), cells moved onto others.
    let edits = [
        r#"{"op":"hide","range":"7:8","hidden":true}"#,
        r#"{"op":"size","range":"7:7","px":30}"#,
        r#"{"op":"size","range":"9:9","px":0}"#,
        r#"{"op":"hide","range":"9:9","hidden":false}"#,
        r#"{"op":"move","from":"C2:C3","to":"K2"}"#,
        r#"{"op":"move","from":"F1","to":"M5"}"#,
        r#"{"op":"move","from":"A6:A7","to":"A2"}"#,
    ];
    let mut undos = Vec::new();
    let mut file = bytes.clone();
    for edit in edits {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        undos.push(undo);
        file = apply(&file, &Page::ops(edit)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{edit}");
        if edit.contains("7:8") {
            assert_eq!(page.shown("Sheet1", "D10"), "10");
        }
    }
    assert_eq!(formula(&page, 0, 1, 3), "=B2*K2");
    assert_eq!(formula(&page, 1, 1, 0), "=SUM(Sheet1!K2:K3)");
    assert_eq!(page.shown("Sheet1", "M7"), "3");
    // Cells a name refers to: the name follows (the names the page lists change: drawn whole).
    let (undo, _) = page.edit(r#"{"op":"move","from":"B2:B3","to":"H2"}"#);
    undos.push(undo);
    file = apply(
        &file,
        &Page::ops(r#"{"op":"move","from":"B2:B3","to":"H2"}"#),
    )
    .unwrap();
    let out = page.check();
    assert_eq!(changed(&file, &out), Vec::<String>::new());
    assert_eq!(page.shown("Sheet1", "E6"), "200");
    let edited = contents(&page.data);
    // Undone from the last: as it was, and so is its file.
    let mut again = Vec::new();
    while let Some(undo) = undos.pop() {
        let (redo, _) = page.undo(undo);
        again.push(redo);
        page.check();
    }
    same(&contents(&page.data), &first);
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&bytes)));
    // And made again.
    while let Some(redo) = again.pop() {
        page.undo(redo);
        page.check();
    }
    same(&contents(&page.data), &edited);
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&file)));
}

#[test]
fn rows_sorted_and_filtered_are_drawn_in_part_and_undone() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"A6","rows":[["k","v"],["a","1"],["b","2"],["a","3"],["c","4"],["b","5"]]},
            {"op":"format","range":"A8","set":{"fill":"#FF0000"}},
            {"op":"set","range":"C8","text":"=B8*2"},
            {"op":"set","range":"D12","text":"=SUBTOTAL(109,B7:B11)"},
            {"op":"set","sheet":"Other","range":"A2","text":"=Sheet1!B7"}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let first = contents(&page.data);
    // Rows sorted (their formats and their formulas go with them; with the headings guessed,
    // from a cell of the data), the filter put (from a cell of the data too), given what
    // columns filter by (SUBTOTAL leaves the rows out), rows sorted among those shown, the
    // filter taken away.
    let edits = [
        r#"{"op":"sort","range":"A7:C11","by":"B","desc":true,"header":false}"#,
        r#"{"op":"sort","range":"A1:D3","by":"B","header":true}"#,
        r#"{"op":"sort","range":"A8","by":"A"}"#,
        r#"{"op":"filter","range":"A6:C11"}"#,
        r#"{"op":"filterBy","column":"A","values":["a","b"]}"#,
        r#"{"op":"filterBy","column":"B","values":["1","5"]}"#,
        r#"{"op":"sort","range":"A7:C11","by":"B","desc":true,"header":false}"#,
        r#"{"op":"filterBy","column":"A","clear":true}"#,
        r#"{"op":"filter","off":true}"#,
        r#"{"op":"filter","range":"B8"}"#,
        r#"{"op":"filterBy","column":"B","values":["2"]}"#,
        r#"{"op":"filter","range":"A1:D3"}"#,
    ];
    let mut undos = Vec::new();
    let mut file = bytes.clone();
    for edit in edits {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        undos.push(undo);
        file = apply(&file, &Page::ops(edit)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{edit}");
        if edit.contains(r#"["1","5"]"#) {
            assert_eq!(page.shown("Sheet1", "D12"), "6");
        }
    }
    let edited = contents(&page.data);
    // Undone from the last: as it was, and so is its file.
    let mut again = Vec::new();
    while let Some(undo) = undos.pop() {
        let (redo, _) = page.undo(undo);
        again.push(redo);
        page.check();
    }
    same(&contents(&page.data), &first);
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&bytes)));
    // And made again.
    while let Some(redo) = again.pop() {
        page.undo(redo);
        page.check();
    }
    same(&contents(&page.data), &edited);
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&file)));
}

#[test]
fn groups_widths_and_columns_of_texts_are_made_in_place_and_undone() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"A6","rows":[["k","v"],["a","1"],["b","2"],["a","1"],["c","4"],["b","2"]]},
            {"op":"set","range":"D12","text":"=SUBTOTAL(109,B7:B11)"},
            {"op":"values","at":"A14","rows":[["x,y,z"],["p,q"]]},
            {"op":"set","range":"K1","text":"a rather long text in a narrow column"}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let first = contents(&page.data);
    // Rows and columns grouped, a group folded (SUBTOTAL leaves its rows out) and unfolded,
    // rows hidden and shown where they are grouped, the levels shown, a level given, the
    // outline cleared; the standard width; columns and rows fitted; duplicates taken out;
    // texts taken apart.
    let edits = [
        r#"{"op":"group","range":"7:9"}"#,
        r#"{"op":"group","range":"8:9"}"#,
        r#"{"op":"group","range":"B:C"}"#,
        r#"{"op":"outline","range":"10:10","show":false}"#,
        r#"{"op":"outline","range":"10:10","show":true}"#,
        r#"{"op":"hide","range":"8:9","hidden":true}"#,
        r#"{"op":"size","range":"8:8","px":30}"#,
        r#"{"op":"outline","rowLevels":1}"#,
        r#"{"op":"outline","range":"11:11","level":2}"#,
        r#"{"op":"ungroup","range":"8:9"}"#,
        r#"{"op":"outline","clear":true}"#,
        r#"{"op":"standardWidth","width":12}"#,
        r#"{"op":"fit","range":"K:K"}"#,
        r#"{"op":"fit","range":"1:3"}"#,
        r#"{"op":"removeDuplicates","range":"A6:B11","header":true}"#,
        r#"{"op":"textToColumns","range":"A14:A15","comma":true}"#,
        r#"{"op":"textToColumns","range":"A14:A15","to":"H14","comma":true}"#,
    ];
    let mut undos = Vec::new();
    let mut file = bytes.clone();
    for edit in edits {
        let (undo, part) = page.edit(edit);
        assert!(part, "{edit}");
        undos.push(undo);
        file = apply(&file, &Page::ops(edit)).unwrap();
        let out = page.check();
        if edit.contains("clear") {
            // The file path leaves `<col>` elements saying nothing where the groups were:
            // the same workbook, and the edits after it start from the same file.
            same(&contents(&view(&out)), &contents(&view(&file)));
            file = out;
            continue;
        }
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{edit}");
    }
    assert_eq!(page.shown("Sheet1", "B9"), "4");
    assert_eq!(page.shown("Sheet1", "B10"), "");
    assert_eq!(page.shown("Sheet1", "B15"), "q");
    assert_eq!(page.shown("Sheet1", "H15"), "p");
    let edited = contents(&page.data);
    // Undone from the last: as it was, and so is its file.
    let mut again = Vec::new();
    while let Some(undo) = undos.pop() {
        let (redo, _) = page.undo(undo);
        again.push(redo);
        page.check();
    }
    same(&contents(&page.data), &first);
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&bytes)));
    // And made again.
    while let Some(redo) = again.pop() {
        page.undo(redo);
        page.check();
    }
    same(&contents(&page.data), &edited);
    let out = page.check();
    same(&contents(&view(&out)), &contents(&view(&file)));
}

#[test]
fn tables_are_made_and_resized_on_the_workbook_kept_open() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","at":"A8","rows":[["a","1","=B8*2"],["b","2","=B9*2"],["c","3",""]]},
            {"op":"set","sheet":"Other","range":"C1","text":"=SUM(Sheet1!B8:B9)"}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let mut file = bytes.clone();
    let mut steps = Vec::new();
    for json in [
        // Over cells with headings; over cells whose headings are made (a number, an empty
        // cell, a formula); given other ranges (a column added, its calculated column
        // continued; rows taken away).
        r#"[{"op":"table","range":"A1:D3","name":"売上"}]"#,
        r#"[{"op":"table","range":"A8:C9","header":true}]"#,
        r#"[{"op":"tableResize","table":"売上","range":"A1:E4"}]"#,
        r#"[{"op":"tableResize","table":"売上","range":"A1:E3"}]"#,
    ] {
        let (undo, _) = page.edit(json);
        steps.push((file.clone(), undo));
        file = apply(&file, &Page::ops(json)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{json}");
    }
    // A formula that names the table is calculated, typed after it was made.
    let (typed, _) = page.edit(r#"{"op":"set","range":"G1","text":"=SUM(売上[単価])"}"#);
    assert_eq!(page.shown("Sheet1", "G1"), "200");
    page.check();
    page.undo(typed);
    // A table whose row of headings is inserted (the cells below it move down).
    let (inserted, part) = page.edit(r#"[{"op":"table","range":"F1:F3","header":false}]"#);
    assert!(!part);
    let out = page.check();
    let headed = apply(
        &file,
        &Page::ops(r#"[{"op":"table","range":"F1:F3","header":false}]"#),
    )
    .unwrap();
    assert_eq!(changed(&headed, &out), Vec::<String>::new());
    page.undo(inserted);
    // One refused (over another) leaves the workbook as it was.
    let ops = Page::ops(r#"[{"op":"table","range":"A2:B5"}]"#);
    assert!(page.live.edit(&ops).is_err());
    let out = page.check();
    assert_eq!(changed(&file, &out), Vec::<String>::new());
    // Undone from the last: the file before each.
    while let Some((was, undo)) = steps.pop() {
        page.undo(undo);
        let out = page.check();
        assert_eq!(changed(&was, &out), Vec::<String>::new());
    }
}

#[test]
fn a_pivot_table_set_to_refresh_itself_follows_its_source() {
    // (西 is listed first. 自動更新: a cell of the source changed refreshes the table, on the workbook kept open
    // and on its file, undone with the edit; one set not to stays as it was.)
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","sheet":"Other","at":"A3","rows":[["地域","金額"],["東","100"],["西","50"]]},
            {"op":"pivot","sheet":"Other","source":"A3:B5","range":"E3","rows":["地域"],"values":["金額"]},
            {"op":"pivotEdit","sheet":"Other","table":"ピボットテーブル1","autoRefresh":true,"refreshOnLoad":true}]"##,
        ),
    )
    .unwrap();
    let book = Book::open_bytes(&bytes).unwrap();
    let p = &book.pivots(book.find_sheet("Other").unwrap())[0];
    assert_eq!(p["autoRefresh"], true);
    assert_eq!(p["refreshOnLoad"], true);
    let mut page = Page::open(&bytes);
    assert_eq!(page.shown("Other", "F4"), "50");
    let json = r#"[{"op":"set","sheet":"Other","range":"B5","text":"70"}]"#;
    let (undo, _) = page.edit(json);
    assert_eq!(page.shown("Other", "F4"), "70");
    assert_eq!(page.shown("Other", "F6"), "170");
    let file = apply(&bytes, &Page::ops(json)).unwrap();
    assert_eq!(changed(&file, &page.check()), Vec::<String>::new());
    page.undo(undo);
    assert_eq!(page.shown("Other", "F4"), "50");
    assert_eq!(
        changed_but_formats(&bytes, &page.check()),
        Vec::<String>::new()
    );
    // Turned off: the source changed, the table stays.
    let off = apply(
        &bytes,
        &Page::ops(r#"[{"op":"pivotEdit","sheet":"Other","table":"ピボットテーブル1","autoRefresh":false}]"#),
    )
    .unwrap();
    let file = apply(&off, &Page::ops(json)).unwrap();
    let mut book = Book::open_bytes_as(&file, false).unwrap();
    let si = book.find_sheet("Other").unwrap();
    assert_eq!(
        book.value(si, CellRef::new(3, 5)),
        gridcraft_core::Value::Number(50.0)
    );
    // ファイルを開くときにデータを更新する: refreshed when it is opened.
    assert!(book.refresh_on_load());
    assert_eq!(
        book.value(si, CellRef::new(3, 5)),
        gridcraft_core::Value::Number(70.0)
    );
}

#[test]
fn a_pivot_table_is_made_on_a_new_sheet_put_before_the_one_shown() {
    // (挿入 > ピボットテーブル, 新しいワークシート: the sheet added, moved before the one shown,
    // and the table made at A3 of it, one edit undone at once.)
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","sheet":"Other","at":"A3","rows":[["地域","金額"],["東","100"],["西","50"]]}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let json = r#"[{"op":"sheet","action":"add","sheet":"Other","name":"Sheet9"},
        {"op":"moveSheet","sheet":"Sheet9","before":"Other"},
        {"op":"pivot","sheet":"Sheet9","range":"A3","source":"'Other'!$A$3:$B$5","rows":["地域"],"values":["金額"]}]"#;
    let (undo, _) = page.edit(json);
    let file = apply(&bytes, &Page::ops(json)).unwrap();
    let out = page.check();
    assert_eq!(changed(&file, &out), Vec::<String>::new());
    let names = |b: &[u8]| {
        let book = Book::open_bytes(b).unwrap();
        (0..book.sheet_count())
            .map(|si| book.sheet_name(si).unwrap().to_string())
            .collect::<Vec<_>>()
    };
    let (was, now) = (names(&bytes), names(&out));
    let at = was.iter().position(|n| n == "Other").unwrap();
    assert_eq!(now[at], "Sheet9");
    assert_eq!(now[at + 1], "Other");
    assert_eq!(page.shown("Sheet9", "B4"), "50");
    page.undo(undo);
    let out = page.check();
    assert_eq!(names(&out), was);
    assert_eq!(changed_but_formats(&bytes, &out), Vec::<String>::new());
}

#[test]
fn pivot_tables_are_made_changed_and_deleted_on_the_workbook_kept_open() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r##"[{"op":"values","sheet":"Other","at":"A3","rows":[["地域","品名","金額"],["東","りんご","100"],["西","みかん","50"],["東","みかん","30"],["西","りんご","70"]]},
            {"op":"set","sheet":"Other","range":"F1","text":"=J5*2"}]"##,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let mut file = bytes.clone();
    let mut steps = Vec::new();
    for json in [
        r#"[{"op":"pivot","sheet":"Other","source":"A3:C7","range":"H3","rows":["地域"],"values":["金額"]}]"#,
        r#"[{"op":"pivotEdit","sheet":"Other","table":"ピボットテーブル1","columns":["品名"],"show":{"地域":["西"]}}]"#,
        r#"[{"op":"set","sheet":"Other","range":"C5","text":"500"},{"op":"pivotRefresh","sheet":"Other"}]"#,
        r#"[{"op":"pivotDelete","sheet":"Other","table":"ピボットテーブル1"}]"#,
    ] {
        let (undo, _) = page.edit(json);
        steps.push((file.clone(), undo));
        file = apply(&file, &Page::ops(json)).unwrap();
        let out = page.check();
        // (The file read again keeps the formats of the cells of a table deleted, which no
        // cell has then.)
        let differ = if json.contains("pivotDelete") {
            changed_but_formats(&file, &out)
        } else {
            changed(&file, &out)
        };
        assert_eq!(differ, Vec::<String>::new(), "{json}");
        if json.contains("pivotEdit") {
            // A formula that reads a cell of the table is calculated again.
            // (西: みかん 50, りんご 70.)
            assert_eq!(page.shown("Other", "J5"), "70");
            assert_eq!(page.shown("Other", "F1"), "140");
        }
    }
    // One refused (over the table of another) leaves the workbook as it was.
    let (made, _) = page
        .edit(r#"[{"op":"pivot","sheet":"Other","source":"A3:C7","range":"H3","rows":["地域"]}]"#);
    let ops = Page::ops(r#"[{"op":"pivot","sheet":"Other","source":"A3:C7","range":"H5"}]"#);
    assert!(page.live.edit(&ops).is_err());
    // Rows inserted through it, cells inserted in it, its columns deleted: refused, as Excel
    // refuses them, on the workbook kept open and on its file.
    let with = apply(
        &file,
        &Page::ops(
            r#"[{"op":"pivot","sheet":"Other","source":"A3:C7","range":"H3","rows":["地域"]}]"#,
        ),
    )
    .unwrap();
    for json in [
        r#"[{"op":"insert","sheet":"Other","range":"5:5"}]"#,
        r#"[{"op":"insert","sheet":"Other","range":"H5"}]"#,
        r#"[{"op":"delete","sheet":"Other","range":"H:Z"}]"#,
    ] {
        assert!(page.live.edit(&Page::ops(json)).is_err(), "{json}");
        assert!(apply(&with, &Page::ops(json)).is_err(), "{json}");
    }
    page.undo(made);
    let out = page.check();
    assert_eq!(changed_but_formats(&file, &out), Vec::<String>::new());
    // Undone from the last: the file before each (but the formats no cell has).
    while let Some((was, undo)) = steps.pop() {
        page.undo(undo);
        let out = page.check();
        assert_eq!(changed_but_formats(&was, &out), Vec::<String>::new());
    }
}

#[test]
fn controls_write_their_linked_cells_on_the_workbook_kept_open() {
    let bytes = apply(
        &plain(),
        &Page::ops(r#"[{"op":"set","range":"G10","text":"=IF(F10,\"済\",\"未\")"},{"op":"set","sheet":"Other","range":"C1","text":"=Sheet1!F12+1"}]"#),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    let mut file = bytes.clone();
    // A check box put checked, a spin button with its value: their linked cells are written.
    for json in [
        r#"[{"op":"control","control":"checkBox","at":"C10","link":"$F$10","checked":true,"text":"済み"}]"#,
        r#"[{"op":"control","control":"spinner","at":"C12","link":"$F$12","min":0,"max":50,"value":7}]"#,
    ] {
        let (_, part) = page.edit(json);
        assert!(part, "{json}");
        file = apply(&file, &Page::ops(json)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{json}");
    }
    assert_eq!(page.shown("Sheet1", "F10"), "TRUE");
    assert_eq!(page.shown("Sheet1", "G10"), "済");
    assert_eq!(page.shown("Other", "C1"), "8");
    // Their state and value changed, by the numbers of their shapes.
    let shape = |file: &[u8], kind: &str| {
        let objects = view(file)["sheets"][0]["objects"].clone();
        objects
            .as_array()
            .unwrap()
            .iter()
            .find(|o| o["form"]["type"] == kind)
            .and_then(|o| o["shapeId"].as_u64())
            .unwrap_or_else(|| panic!("{kind}: {objects}"))
    };
    let (check, spin) = (shape(&file, "CheckBox"), shape(&file, "Spin"));
    let mut undos = Vec::new();
    let mut before = file.clone();
    for json in [
        format!(r#"[{{"op":"object","shape":{check},"checked":false}}]"#),
        format!(r#"[{{"op":"object","shape":{spin},"value":20}}]"#),
    ] {
        let (undo, part) = page.edit(&json);
        assert!(part, "{json}");
        undos.push(undo);
        before = file.clone();
        file = apply(&file, &Page::ops(&json)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{json}");
    }
    assert_eq!(page.shown("Sheet1", "G10"), "未");
    assert_eq!(page.shown("Other", "C1"), "21");
    // Undone: the value the spin button had, in its cell and its shape.
    page.undo(undos.pop().unwrap());
    assert_eq!(page.shown("Other", "C1"), "8");
    let out = page.check();
    assert_eq!(
        view(&out)["sheets"][0]["objects"],
        view(&before)["sheets"][0]["objects"]
    );
}

#[test]
fn cells_inserted_and_deleted_are_made_on_the_workbook_kept_open() {
    for (which, bytes) in [
        ("plain", plain()),
        ("ruled", ruled()),
        ("shapes", with_shapes()),
    ] {
        let bytes = apply(
            &bytes,
            &Page::ops(
                r##"[{"op":"merge","range":"A8:B9"},{"op":"set","range":"A8","text":"merged"},
                {"op":"size","range":"6:6","px":40},{"op":"size","range":"C:C","px":120},
                {"op":"link","range":"A12","url":"https://example.org/"},
                {"op":"note","at":"B12","text":"memo","author":"ras"},
                {"op":"name","name":"Prices","ref":"=Sheet1!$B$2:$B$3"},
                {"op":"set","range":"E6","text":"=SUM(Prices)"},
                {"op":"filter","range":"A1:D3"},
                {"op":"freeze","at":"B2"}]"##,
            ),
        )
        .unwrap();
        let mut page = Page::open(&bytes);
        // Rows, columns and cells inserted and deleted: the formulas that read the cells
        // follow them (on the other sheet too), and so do the input rule, the merged cells, the
        // sizes, the filter, the name, the hyperlink, the note and the objects.
        let edits = [
            r#"{"op":"insert","range":"3:3"}"#,
            r#"{"op":"insert","range":"B:C"}"#,
            r#"{"op":"delete","range":"7:7"}"#,
            r#"{"op":"delete","range":"G:G"}"#,
            r#"{"op":"insert","range":"J5:K6","shift":"down"}"#,
            r#"{"op":"insert","range":"A14:A15","shift":"right"}"#,
            r#"{"op":"delete","range":"J5:K5","shift":"up"}"#,
            r#"{"op":"delete","range":"A14","shift":"left"}"#,
            r#"{"op":"delete","range":"2:2"}"#,
            r#"{"op":"delete","range":"A:A"}"#,
        ];
        let mut file = bytes.clone();
        let mut files = Vec::new();
        for (i, edit) in edits.iter().enumerate() {
            // (Now and then on what was typed, which is written with it.)
            if i % 3 == 1 {
                let typed = format!(r#"{{"op":"set","range":"L{}","text":"=ROW()*2"}}"#, i + 2);
                let (undo, _) = page.edit(&typed);
                files.push((file.clone(), undo));
                file = apply(&file, &Page::ops(&typed)).unwrap();
            }
            let (undo, part) = page.edit(edit);
            assert!(part, "{which} {edit}");
            files.push((file.clone(), undo));
            file = apply(&file, &Page::ops(edit)).unwrap();
            // The file is the one an edit of the file gives.
            let out = page.check();
            assert_eq!(changed(&file, &out), Vec::<String>::new(), "{which} {edit}");
        }
        // Typed into after, undone and written: as the file edited the same way.
        let (undo, _) = page.edit(r#"{"op":"set","range":"A1","text":"after"}"#);
        file = apply(
            &file,
            &Page::ops(r#"{"op":"set","range":"A1","text":"after"}"#),
        )
        .unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{which}");
        page.undo(undo);
        page.check();
        // Undone from the last: the file before each (drawn in part too).
        while let Some((was, undo)) = files.pop() {
            let (_, part) = page.undo(undo);
            assert!(part, "{which}: undone");
            let out = page.check();
            same(&normal(&view(&out)), &normal(&view(&was)));
        }
        let _ = &bytes;
    }
}

#[test]
fn cells_that_cannot_be_inserted_leave_the_workbook_kept_open_as_it_was() {
    let bytes = apply(
        &plain(),
        &Page::ops(r#"[{"op":"merge","range":"A8:B9"},{"op":"set","range":"A8","text":"merged"}]"#),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    // Merged cells taken apart: refused, nothing changed.
    let ops = Page::ops(r#"{"op":"insert","range":"A9","shift":"right"}"#);
    assert!(page.live.edit(&ops).is_err());
    let out = page.check();
    assert_eq!(changed(&bytes, &out), Vec::<String>::new());
    // On what was typed: undone, what was typed stays.
    page.edit(r#"{"op":"set","range":"A1","text":"typed"}"#);
    let typed = page.check();
    let (undo, _) = page.edit(r#"{"op":"insert","range":"3:3"}"#);
    assert_eq!(page.shown("Sheet1", "A4"), "みかん");
    page.check();
    page.undo(undo);
    let out = page.check();
    assert_eq!(changed(&typed, &out), Vec::<String>::new());
    assert_eq!(cells(&out, "Sheet1", "A1:A3", Read::Value)[0][0], "typed");
    // Two in one edit, the second refused: the first is taken back.
    let ops = Page::ops(
        r#"[{"op":"insert","range":"3:3"},{"op":"insert","range":"A10","shift":"right"}]"#,
    );
    assert!(page.live.edit(&ops).is_err());
    let out = page.check();
    assert_eq!(changed(&typed, &out), Vec::<String>::new());
}

/// [`plain`] with two shapes on its first sheet.
fn with_shapes() -> Vec<u8> {
    apply(
        &plain(),
        &Page::ops(
            r#"[{"op":"shape","shape":"rect","at":"B6","width":100,"height":50},
            {"op":"shape","shape":"ellipse","at":"D8","width":80,"height":40}]"#,
        ),
    )
    .unwrap()
}

fn shapes(bytes: &[u8]) -> Json {
    let book = Book::open_bytes_as(bytes, false).unwrap();
    serde_json::json!({ "Sheet1": book.shapes_state(0), "Other": book.shapes_state(1) })
}

#[test]
fn objects_are_edited_on_a_workbook_typed_into() {
    let bytes = with_shapes();
    let name = shapes(&bytes)["Sheet1"][0]["name"]
        .as_str()
        .unwrap()
        .to_string();
    let mut page = Page::open(&bytes);
    // Typed, then the shape moved: the file has both.
    page.edit(r#"[{"op":"set","range":"A2","text":"なし"}]"#);
    let typed = page.check();
    let json =
        format!(r#"[{{"op":"object","name":"{name}","at":"C3","dx":5,"width":64,"height":32}}]"#);
    let (undo, part) = page.edit(&json);
    assert!(part);
    assert!(told(&page.last)[0].1.contains(&"objects".to_string()));
    let wanted = apply(&typed, &Page::ops(&json)).unwrap();
    let written = page.check();
    assert_eq!(shapes(&written), shapes(&wanted));
    assert_eq!(cell(&written, "Sheet1", "A2", Read::Value), "なし");
    // Undone and made again.
    let (again, _) = page.undo(undo);
    let out = page.check();
    assert_eq!(shapes(&out), shapes(&bytes));
    assert_eq!(cell(&out, "Sheet1", "A2", Read::Value), "なし");
    page.undo(again);
    assert_eq!(shapes(&page.check()), shapes(&wanted));
    // A shape put on a sheet that has none (its drawing is made), undone: the sheet as it was.
    let before = page.check();
    let (put, _) = page.edit(
        r#"[{"op":"shape","sheet":"Other","shape":"rect","at":"B2","width":50,"height":50}]"#,
    );
    let put_on = |bytes: &[u8]| -> usize {
        shapes(bytes)["Other"]
            .as_array()
            .map_or(0, |l| l.iter().filter(|o| o["kind"] == "shape").count())
    };
    assert_eq!(put_on(&page.check()), 1);
    page.undo(put);
    let out = page.check();
    assert_eq!(shapes(&out), shapes(&before));
    assert_eq!(changed(&before, &out), Vec::<String>::new());
}

#[test]
fn charts_and_controls_are_put_on_the_workbook_kept_open() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let mut file = bytes.clone();
    let mut undos = Vec::new();
    for json in [
        r#"[{"op":"chart","source":"A1:C5","at":"G2"}]"#,
        r#"[{"op":"control","control":"button","at":"C8","macro":"Module1.run"}]"#,
        r#"[{"op":"control","control":"checkBox","at":"C10","link":"$F$10","text":"済み"}]"#,
        r#"[{"op":"activeX","control":"commandButton","at":"B15","text":"実行"}]"#,
        r#"[{"op":"chart","chart":"グラフ 1","type":"line","title":"売上"}]"#,
        r#"[{"op":"control","control":"checkBox","at":"C12","link":"$F$12","checked":true}]"#,
    ] {
        let (undo, _) = page.edit(json);
        undos.push((file.clone(), undo));
        file = apply(&file, &Page::ops(json)).unwrap();
        let out = page.check();
        assert_eq!(changed(&file, &out), Vec::<String>::new(), "{json}");
    }
    assert_eq!(page.shown("Sheet1", "F12"), "TRUE");
    // A chart of cells typed into: drawn of what they hold now.
    page.edit(r#"[{"op":"set","range":"B2","text":"987"}]"#);
    let (typed, _) = page.edit(r#"[{"op":"chart","source":"A1:C5","at":"G20","name":"typed"}]"#);
    let chart = |bytes: &[u8]| {
        parts(bytes)
            .into_iter()
            .filter(|(n, _)| n.starts_with("xl/charts/chart"))
            .map(|(_, d)| String::from_utf8(d).unwrap())
            .collect::<Vec<_>>()
            .join("")
    };
    let written = page.check();
    assert!(chart(&written).contains("<c:v>987</c:v>"));
    page.undo(typed);
    assert!(!chart(&page.check()).contains("<c:v>987</c:v>"));
    page.edit(r#"[{"op":"set","range":"B2","text":"120"}]"#);
    // Undone from the last: the file as it was before each.
    while let Some((was, undo)) = undos.pop() {
        page.undo(undo);
        let out = page.check();
        assert_eq!(changed(&was, &out), Vec::<String>::new());
    }
}

#[test]
fn objects_follow_the_rows_sized_before() {
    let bytes = with_shapes();
    let name = shapes(&bytes)["Sheet1"][0]["name"]
        .as_str()
        .unwrap()
        .to_string();
    let mut page = Page::open(&bytes);
    let json = format!(r#"[{{"op":"object","name":"{name}","at":"C3","width":64,"height":32}}]"#);
    // A column given another width, then the object placed: where the column is now.
    let size = r#"[{"op":"size","range":"A:A","columns":true,"px":200}]"#;
    let (sized, _) = page.edit(size);
    let (placed, _) = page.edit(&json);
    let sized_file = apply(&bytes, &Page::ops(size)).unwrap();
    let out = page.check();
    assert_eq!(
        shapes(&out),
        shapes(&apply(&sized_file, &Page::ops(&json)).unwrap())
    );
    page.undo(placed);
    assert_eq!(shapes(&page.check()), shapes(&sized_file));
    page.undo(sized);
    let out = page.check();
    assert_eq!(shapes(&out), shapes(&bytes));
}

impl Page {
    /// Makes edits of what the sheets have besides their cells, and draws what they changed.
    #[track_caller]
    fn meta(&mut self, json: &str) -> Undo {
        self.edit(json).0
    }

    #[track_caller]
    fn meta_undone(&mut self, undo: Undo) -> Undo {
        self.undo(undo).0
    }

    /// What the page shows is what drawing the workbook kept open again gives, and that is
    /// what reading its file gives: the file written.
    #[track_caller]
    fn reads_the_same(&mut self, what: &str) -> Vec<u8> {
        let kept = crate::view::data(self.live.book(), "book.xlsx", None, None).unwrap();
        same(&normal(&self.data), &normal(&kept));
        let base = self.live.write().unwrap();
        let mut book = Book::open_bytes_as(&base, false).unwrap();
        let read = crate::view::data(&mut book, "book.xlsx", None, None).unwrap();
        same(&normal(&kept), &normal(&read));
        assert_eq!(kept["names"], read["names"], "{what}");
        base
    }
}

/// The parts of a file, as texts.
fn parts(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
    use std::io::Read as _;
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut out: Vec<(String, Vec<u8>)> = (0..zip.len())
        .map(|i| {
            let mut file = zip.by_index(i).unwrap();
            let mut data = Vec::new();
            file.read_to_end(&mut data).unwrap();
            (file.name().to_string(), data)
        })
        .collect();
    out.sort();
    out
}

const META: [&str; 19] = [
    r#"[{"op":"split","at":"C4"}]"#,
    r#"[{"op":"sheetVisible","sheet":"Other","visible":false}]"#,
    r#"[{"op":"protectWorkbook"}]"#,
    r#"[{"op":"outline","summaryBelow":false,"summaryRight":false}]"#,
    r#"[{"op":"pageBreak","move":"row","from":"A4","to":"A3"}]"#,
    r#"[{"op":"freeze","at":"B2"}]"#,
    r#"[{"op":"view","gridlines":false,"headings":false}]"#,
    r#"[{"op":"view","view":"pageBreakPreview"}]"#,
    r##"[{"op":"tabColor","color":"#ff0000"}]"##,
    r#"[{"op":"protect","allow":["selectLockedCells","selectUnlockedCells","formatCells"]}]"#,
    r#"[{"op":"validation","range":"E2:E5","type":"list","formula1":"a,b,c"}]"#,
    r#"[{"op":"link","range":"A2","url":"https://example.org/a?b=1&c=2","tip":"説明"}]"#,
    r#"[{"op":"note","at":"C2","text":"メモ","author":"ras"}]"#,
    r#"[{"op":"comment","range":"B3","text":"first","author":"田中","date":"2026-12-06T01:02:03.00"}]"#,
    r#"[{"op":"printArea","range":"A1:D6"}]"#,
    r#"[{"op":"pageBreak","at":"B4"}]"#,
    r#"[{"op":"pageSetup","orientation":"landscape","paperSize":"a3"}]"#,
    r#"[{"op":"name","name":"Rate","ref":"=0.1"}]"#,
    r#"[{"op":"calculation","mode":"manual","iterate":true,"maxIterations":50,"maxChange":0.01,"calcOnSave":false}]"#,
];

/// [`plain`] with a page break above its row 4.
fn broken() -> Vec<u8> {
    apply(&plain(), &Page::ops(r#"[{"op":"pageBreak","at":"A4"}]"#)).unwrap()
}

#[test]
fn what_sheets_have_besides_cells_is_edited_without_reading_the_cells_again() {
    let bytes = broken();
    for json in META {
        // On its own: undone, the file is the one before; made again, the one it made.
        let mut page = Page::open(&bytes);
        let undo = page.meta(json);
        let made = page.reads_the_same(json);
        // (A comment is given an id of its own each time.)
        if !json.contains("\"comment\"") {
            let file = apply(&bytes, &Page::ops(json)).unwrap();
            assert_eq!(changed(&file, &made), Vec::<String>::new(), "{json}");
        }
        let again = page.meta_undone(undo);
        let out = page.reads_the_same(json);
        assert_eq!(changed(&bytes, &out), Vec::<String>::new(), "{json}");
        page.meta_undone(again);
        let out = page.reads_the_same(json);
        assert_eq!(changed(&made, &out), Vec::<String>::new(), "{json}");
    }
    // One after the other on the same workbook, then undone from the last.
    let mut page = Page::open(&bytes);
    let mut undos = Vec::new();
    for json in META {
        undos.push(page.meta(json));
        page.reads_the_same(json);
    }
    let sheet = &page.data["sheets"][0];
    assert_eq!(page.data["sheets"][1]["visible"], "hidden");
    assert_eq!(sheet["frozen"], serde_json::json!([1, 1]));
    assert_eq!(page.live.book().outline_summary(0), (false, false));
    assert!(page.live.book().book_protection().0);
    while let Some(undo) = undos.pop() {
        page.meta_undone(undo);
        page.reads_the_same("undone");
    }
    let out = page.reads_the_same("all undone");
    assert_eq!(changed(&bytes, &out), Vec::<String>::new());
}

#[test]
fn conditional_formats_are_edited_without_reading_the_cells_again() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    let first = normal(&page.data);
    let styled = |page: &Page, at: &str| {
        let at = CellRef::parse(at).unwrap();
        let sheet = &page.data["sheets"][0];
        let cell = sheet["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|c| c["r"] == at.row && c["c"] == at.col)
            .cloned()
            .unwrap_or_default();
        let style = cell["s"].as_u64().unwrap_or(0) as usize;
        sheet["styles"][style]
            .as_str()
            .unwrap_or_default()
            .to_lowercase()
    };
    // A sheet's first rule: the cells it gives a format are drawn again, the rule listed.
    let one = r##"[{"op":"conditional","range":"B2:B5","type":"cellIs","operator":"greaterThan","values":["100"],"format":{"color":"#9C0006","fill":"#FFC7CE"}}]"##;
    let ruled = page.meta(one);
    page.reads_the_same(one);
    assert!(
        styled(&page, "B2").contains("ffc7ce"),
        "{}",
        styled(&page, "B2")
    );
    assert!(!styled(&page, "B3").contains("ffc7ce"));
    assert_eq!(page.data["sheets"][0]["condRules"][0]["id"], "m0");
    let made = apply(&bytes, &Page::ops(one)).unwrap();
    assert_eq!(changed(&made, &page.check()), Vec::<String>::new());
    // What is typed since is drawn as the rule has it, and written with it.
    page.edit(r#"{"op":"set","range":"B3","text":"500"}"#);
    assert!(styled(&page, "B3").contains("ffc7ce"));
    let written = page.check();
    assert!(
        String::from_utf8_lossy(
            &parts(&written)
                .iter()
                .find(|(n, _)| n.ends_with("sheet1.xml"))
                .unwrap()
                .1
        )
        .contains("<conditionalFormatting")
    );
    // Another, then the rules managed: the first deleted, the other over other cells.
    let two = r##"[{"op":"conditional","range":"C2:C5","type":"cellIs","operator":"lessThan","values":["5"],"format":{"bold":true,"fill":"#C6EFCE"}}]"##;
    let more = page.meta(two);
    page.reads_the_same(two);
    assert!(styled(&page, "C2").contains("c6efce"));
    let manage = r#"[{"op":"conditionalRules","rules":[{"id":"m1","range":"C3:C5"}]}]"#;
    let managed = page.meta(manage);
    page.reads_the_same(manage);
    assert!(!styled(&page, "C2").contains("c6efce"));
    assert!(!styled(&page, "B3").contains("ffc7ce"));
    assert_eq!(
        page.data["sheets"][0]["condRules"]
            .as_array()
            .unwrap()
            .len(),
        1
    );
    // Undone from the last, on the file written since.
    let managed = page.meta_undone(managed);
    page.reads_the_same("managed, undone");
    assert!(styled(&page, "C2").contains("c6efce"));
    assert!(styled(&page, "B3").contains("ffc7ce"));
    let more = page.meta_undone(more);
    page.reads_the_same("another, undone");
    let ruled = page.meta_undone(ruled);
    page.reads_the_same("the first, undone");
    assert!(!styled(&page, "B2").contains("ffc7ce"));
    assert!(page.data["sheets"][0].get("condRules").is_none());
    // (But for what was typed, the page is as it was at first.)
    let mut now = normal(&page.data);
    let cell = |sheets: &mut Vec<Json>| {
        let cells = sheets[0]["cells"].as_array_mut().unwrap();
        cells.retain(|c| {
            !(c["r"] == 2 && c["c"] == 1)
                && !(c["r"] == 2 && c["c"] == 3)
                && !(c["r"] == 3 && c["c"] == 3)
        });
    };
    let mut was = first.clone();
    cell(&mut now);
    cell(&mut was);
    assert_eq!(now[0]["cells"], was[0]["cells"]);
    // Made again.
    for step in [ruled, more, managed] {
        page.meta_undone(step);
        page.reads_the_same("made again");
    }
    assert!(!styled(&page, "C2").contains("c6efce"));
    assert_eq!(
        page.data["sheets"][0]["condRules"]
            .as_array()
            .unwrap()
            .len(),
        1
    );
    page.check();
}

#[test]
fn what_sheets_have_besides_cells_is_edited_on_a_workbook_typed_into() {
    let bytes = plain();
    let mut page = Page::open(&bytes);
    page.edit(r#"[{"op":"set","range":"A2","text":"なし"},{"op":"set","range":"C2","text":"5"}]"#);
    let frozen = page.meta(r#"[{"op":"freeze","at":"B2"}]"#);
    let ruled = page.meta(r#"[{"op":"validation","range":"C2:C3","type":"whole","operator":"between","formula1":"1","formula2":"4"}]"#);
    assert!(page.live.dirty());
    let sheet = |data: &Json| data["sheets"][0].clone();
    assert_eq!(
        sheet(&page.data)["frozen"],
        serde_json::json!([1, 1]),
        "{}",
        sheet(&page.data)["frozen"]
    );
    // (The rule is that of the file now: what is typed next is checked against it.)
    let refused = page.live.edit(&Page::ops(
        r#"[{"op":"set","range":"C3","text":"50"},{"op":"validate","range":"C3"}]"#,
    ));
    assert!(refused.is_err());
    // Written, the file has what was typed and what the edits made.
    let written = page.check();
    let mut book = Book::open_bytes(&written).unwrap();
    assert!(format!("{:?}", book.value(0, CellRef::new(1, 0))).contains("なし"));
    // Undone on the file written since: its cells are others, not what the edits changed.
    page.meta_undone(ruled);
    page.meta_undone(frozen);
    let back = page.check();
    let mut book = Book::open_bytes(&back).unwrap();
    assert!(format!("{:?}", book.value(0, CellRef::new(1, 0))).contains("なし"));
    let fresh = crate::view::data(&mut book, "book.xlsx", None, None).unwrap();
    let first = crate::view::data(
        &mut Book::open_bytes(&bytes).unwrap(),
        "book.xlsx",
        None,
        None,
    )
    .unwrap();
    assert_eq!(sheet(&fresh)["frozen"], sheet(&first)["frozen"]);
    assert_eq!(sheet(&fresh)["lists"], sheet(&first)["lists"]);
}

#[test]
fn a_name_defined_again_calculates_the_formulas_that_use_it() {
    let bytes = apply(
        &plain(),
        &Page::ops(
            r#"[{"op":"name","name":"Rate","ref":"=0.5"},{"op":"set","range":"A7","text":"=Rate*10"}]"#,
        ),
    )
    .unwrap();
    let mut page = Page::open(&bytes);
    assert_eq!(page.shown("Sheet1", "A7"), "5");
    let named = page.meta(r#"[{"op":"name","name":"Rate","ref":"=0.7","old":{"name":"Rate"}}]"#);
    // Drawn in part: the cell that shows something else.
    assert!(!page.last.is_null());
    assert_eq!(page.shown("Sheet1", "A7"), "7");
    page.meta_undone(named);
    assert_eq!(page.shown("Sheet1", "A7"), "5");
    // A note on a workbook typed into, its rows as the file has them.
    page.edit(r#"[{"op":"set","range":"B9","text":"x"}]"#);
    page.meta(r#"[{"op":"note","at":"B9","text":"メモ","author":"ras"}]"#);
    page.check();
}

/// What is typed into a cell of a workbook a program has open, with an input rule that calls a
/// function of the program: it stays until the function has run (which reads the cell as
/// typed), and is refused then, for the page to take back.
#[test]
fn an_entry_waits_for_the_programs_functions_of_its_input_rule() {
    use crate::Value;
    use crate::patch::live::Editing;
    // (The functions of the tests of `js.rs`: one list for the process.)
    Book::set_user_functions(&["RasTestTwice".to_string(), "RasTestTick".to_string()]);
    let base = apply(
        &Book::new_book().to_bytes().unwrap(),
        &Page::ops(
            r#"[{"op":"validation","range":"A1:A3","type":"custom","formula1":"RasTestTwice(A1)>5","error":"small"}]"#,
        ),
    )
    .unwrap();
    let mut book = Book::open_bytes(&base).unwrap();
    let mut editing = Editing::for_program();
    // The run time's part: twice the cell, as it is when the function runs.
    let refused = |book: &mut Book| -> Json {
        loop {
            let mut out = crate::js::call(book, "entryRefused", &[]).unwrap();
            if out.get("$udf").is_none() {
                return out;
            }
            while let Some(calls) = out.get("$udf").and_then(Json::as_array) {
                let results: Vec<Json> = calls
                    .iter()
                    .map(|c| {
                        let at = CellRef::new(
                            c["cell"][0].as_u64().unwrap() as u32 - 1,
                            c["cell"][1].as_u64().unwrap() as u32 - 1,
                        );
                        let v = match book.value(0, at) {
                            Value::Number(n) => n,
                            v => panic!("{v:?}"),
                        };
                        serde_json::json!([c["id"], v * 2.0])
                    })
                    .collect();
                out = crate::js::call(book, "udfResults", &[Json::Array(results)]).unwrap();
            }
        }
    };
    let typed = |a1: &str, text: &str| {
        Page::ops(&format!(
            r#"[{{"op":"set","range":"{a1}","text":"{text}"}},{{"op":"validate","range":"{a1}"}}]"#
        ))
    };
    // Not allowed: taken back once the function has run.
    let (undo, _) = editing.edit(&mut book, &typed("A1", "2")).unwrap();
    assert_eq!(book.value(0, CellRef::new(0, 0)), Value::Number(2.0));
    assert_eq!(refused(&mut book), Json::String("small".into()));
    editing.undo(&mut book, undo).unwrap();
    assert_eq!(book.value(0, CellRef::new(0, 0)), Value::Empty);
    // Allowed: it stays.
    editing.edit(&mut book, &typed("A1", "3")).unwrap();
    assert_eq!(refused(&mut book), Json::Null);
    assert_eq!(book.value(0, CellRef::new(0, 0)), Value::Number(3.0));
    // The value the function has for it is known: refused at once, nothing changed.
    assert_eq!(
        editing.edit(&mut book, &typed("A1", "2")).err(),
        Some("small".to_string())
    );
    assert_eq!(book.value(0, CellRef::new(0, 0)), Value::Number(3.0));
}

#[test]
fn large_sorts_move_the_cells_the_page_has() {
    // 20,000 rows of five columns of values and a formula: 120,000 cells.
    let rows: Vec<Json> = (0..20_000u32)
        .map(|i| {
            let k = (i * 7919) % 20_000;
            serde_json::json!([
                k.to_string(),
                format!("t{i}"),
                (i % 13).to_string(),
                (i % 5).to_string(),
                i.to_string(),
                format!("=A{}*2", i + 1)
            ])
        })
        .collect();
    let ops = serde_json::json!([{"op":"values","at":"A1","rows":rows},
        {"op":"set","sheet":"Other","range":"A1","text":"=Sheet1!A1+Sheet1!E1"}]);
    let bytes = apply(&plain(), &Page::ops(&ops.to_string())).unwrap();
    let mut page = Page::open(&bytes);
    let first = contents(&page.data);
    let sent = |page: &Page| -> usize {
        page.last["sheets"]
            .as_array()
            .unwrap()
            .iter()
            .map(|s| s["cells"].as_array().map_or(0, Vec::len))
            .sum()
    };
    let edit = r#"{"op":"sort","range":"A1:F20000","by":"A","header":false}"#;
    let (undo, part) = page.edit(edit);
    assert!(part);
    // The page moves the cells it has: only the formulas (and what they give) are sent.
    assert!(page.last["sheets"][0]["shift"].is_array());
    assert!(sent(&page) <= 20_001, "{}", sent(&page));
    assert_eq!(page.shown("Sheet1", "A1"), "0");
    assert_eq!(page.shown("Sheet1", "F1"), "0");
    // (What the page has is what drawing the workbook again gives, checked once at the end:
    // each check is seconds of this many cells.)
    let edited = contents(&page.data);
    // Undone: the rows go back to their places, moved again on the page.
    let (redo, part) = page.undo(undo);
    assert!(part);
    assert!(sent(&page) <= 20_001, "{}", sent(&page));
    same(&contents(&page.data), &first);
    let (_, part) = page.undo(redo);
    assert!(part);
    same(&contents(&page.data), &edited);
    page.check();
}

/// 数式 > 計算方法の設定 > 手動: a cell written does not calculate the formulas that read it
/// until 再計算実行 (F9); the page is told of the settings, and of the values calculated.
#[test]
fn manual_calculation_waits_for_calculate() {
    use crate::Value;
    let mut page = Page::open(&plain());
    let d4 = CellRef::new(1, 3);
    page.edit(r#"[{"op":"calculation","mode":"manual"}]"#);
    assert_eq!(page.data["calculation"]["mode"], "manual");
    page.edit(r#"[{"op":"set","range":"C2","text":"5"}]"#);
    assert_eq!(page.live.book().value(0, d4), Value::Number(360.0));
    page.edit(r#"[{"op":"calculate"}]"#);
    assert_eq!(page.live.book().value(0, d4), Value::Number(600.0));
    let (undo, _) = page.edit(r#"[{"op":"calculation","mode":"autoNoTable","iterate":true}]"#);
    assert_eq!(page.data["calculation"]["mode"], "autoNoTable");
    assert_eq!(page.data["calculation"]["iterate"], true);
    page.undo(undo);
    assert_eq!(page.data["calculation"]["mode"], "manual");
    assert_eq!(page.data["calculation"]["iterate"], false);
    // Read again, the file keeps it.
    let bytes = page.live.write().unwrap();
    assert_eq!(
        Book::open_bytes_as(&bytes, false).unwrap().calc_mode(),
        "manual"
    );
}
