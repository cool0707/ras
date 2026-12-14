//! The edits made on a workbook kept open, recorded and played again (RAS ROADMAP #77).
//!
//! A recording is JSON Lines (`*.edits.jsonl`): a step a line, in the order they were made.
//!
//! ```text
//! {"ras":"edits","version":1,"workbook":"Book.xlsx"}
//! {"edit":[{"op":"set","sheet":"Sheet1","range":"A1","text":"1"}]}
//! {"edit":{"op":"insert","sheet":"Sheet1","range":"3:3"}}
//! {"undo":true}
//! {"redo":true}
//! {"book":{"parts":[["[Content_Types].xml","9e1c0f2a"],...],"changed":{"xl/worksheets/sheet1.xml":"<?xml ..."}}}
//! ```
//!
//! `edit` is the edits of one step, as `ras book edit --op` and the page take them (one edit or
//! a list, undone together); `undo` and `redo` take back the last step and make it again, as
//! the page's 元に戻す and やり直し. `book` is what the macros changed: the workbook's file
//! as it was then ([`BookStep`]), by the parts that differ from the file of the last `book`
//! (the first, from the workbook opened and written as it is, [`written`]), the others told by
//! their CRC-32 only; the strings of its sheets in their cells, so that a sheet's part changes
//! only with the sheet ([`own_strings`]). The steps after it are made on that file (the page drops its steps to
//! undo when the macros change the workbook, as Excel does). The first line may say what the
//! recording is (`ras`), and the workbook it was made on (`workbook`, the file's name), and
//! (version 1) that the macros ran on it while it was recorded (`macros`: what they changed is
//! not recorded): it is not a step. RAS on web records the edits of its page (［ファイル］ >
//! 編集の記録を保存), `ras book replay` plays them again.
//!
//! Played again ([`replay`]), the steps are made on the workbook kept open as the page makes
//! them ([`Live`]: in place, undone by what they changed). Checked, the workbook after each
//! step is compared with the file its edits give made on the file from the first one
//! ([`super::apply`], without undo): what differs is told, by step. At a `book`, what the
//! macros changed is told as `ras book diff` tells it (the workbook played again, the file of
//! the `book`), as the playground tells what a run changed.

use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

use base64::Engine;
use serde_json::{Value as Json, json};

use super::live::{Live, Undo};
use super::{Kept, Result, apply, parse_ops};
use crate::book::Book;

/// The first line of a recording ([`header`]).
pub const KIND: &str = "edits";
/// The version of the recording's lines.
pub const VERSION: u64 = 2;

/// A step of a recording.
#[derive(Clone, Debug, PartialEq)]
pub enum Step {
    /// The edits of one step (one edit, or a list), as `ras book edit --op` takes them.
    Edit(Json),
    /// The last step made (or made again) taken back.
    Undo,
    /// The last step taken back made again.
    Redo,
    /// The workbook as the macros left it (its file).
    Book(BookStep),
}

/// The workbook's file as the macros left it, by what differs from the file of the step before
/// (the parts of its file).
#[derive(Clone, Debug, PartialEq)]
pub struct BookStep {
    /// The parts of the file, in their order, with their CRC-32.
    pub parts: Vec<(String, u32)>,
    /// The parts that are not those of the file before: their contents.
    pub changed: BTreeMap<String, Vec<u8>>,
}

impl BookStep {
    fn json(&self) -> Json {
        let parts: Vec<Json> = self
            .parts
            .iter()
            .map(|(name, crc)| json!([name, format!("{crc:08x}")]))
            .collect();
        // (XML as it is, to be read; pictures and the VBA project in base64.)
        let mut text = serde_json::Map::new();
        let mut binary = serde_json::Map::new();
        for (name, data) in &self.changed {
            match std::str::from_utf8(data) {
                Ok(t) => text.insert(name.clone(), json!(t)),
                Err(_) => binary.insert(
                    name.clone(),
                    json!(base64::engine::general_purpose::STANDARD.encode(data)),
                ),
            };
        }
        let mut j = json!({ "parts": parts, "changed": text });
        if !binary.is_empty() {
            j["binary"] = Json::Object(binary);
        }
        j
    }

    fn of(j: &Json) -> std::result::Result<BookStep, String> {
        let bad = || "book: parts, changed, binary".to_string();
        let mut parts = Vec::new();
        for p in j["parts"].as_array().ok_or_else(bad)? {
            let (Some(name), Some(crc)) = (p[0].as_str(), p[1].as_str()) else {
                return Err(bad());
            };
            let crc = u32::from_str_radix(crc, 16).map_err(|_| bad())?;
            parts.push((name.to_string(), crc));
        }
        let mut changed = BTreeMap::new();
        if let Some(text) = j.get("changed") {
            for (name, t) in text.as_object().ok_or_else(bad)? {
                changed.insert(
                    name.clone(),
                    t.as_str().ok_or_else(bad)?.as_bytes().to_vec(),
                );
            }
        }
        if let Some(binary) = j.get("binary") {
            for (name, t) in binary.as_object().ok_or_else(bad)? {
                let data = base64::engine::general_purpose::STANDARD
                    .decode(t.as_str().ok_or_else(bad)?)
                    .map_err(|_| bad())?;
                changed.insert(name.clone(), data);
            }
        }
        Ok(BookStep { parts, changed })
    }
}

/// The file of the workbook `original` (its file as opened) written as it is, in the form a
/// recording holds ([`own_strings`]): what the parts of the first [`BookStep`] are told
/// against. The formulas that change on their own are not calculated again, so that it is the
/// same file wherever it is written.
pub fn written(original: &[u8]) -> Result<Vec<u8>> {
    own_strings(&Book::open_bytes_as(original, false)?.to_bytes()?)
}

/// The shared strings' part as a recording holds it: no strings (the cells have theirs).
const NO_STRINGS: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"0\" uniqueCount=\"0\"/>";

/// The file `bytes` (written by the workbook's model) in the form a recording holds: the text
/// of the cells of shared strings in the cells themselves (`t="inlineStr"`), the shared
/// strings' part with none. The strings are numbered in the order of the sheets when the file
/// is written, so that a string new in a sheet changes the numbers of the sheets after it:
/// in this form a sheet's part changes only with the sheet (its phonetic guides are not read
/// back from it).
pub fn own_strings(bytes: &[u8]) -> Result<Vec<u8>> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|e| e.to_string())?;
    let Some(sst) = zip.index_for_name("xl/sharedStrings.xml") else {
        return Ok(bytes.to_vec());
    };
    let items = {
        let mut f = zip.by_index(sst).map_err(|e| e.to_string())?;
        let mut text = String::new();
        f.read_to_string(&mut text).map_err(|e| e.to_string())?;
        string_items(&text)?
    };
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for i in 0..zip.len() {
        let name = zip
            .by_index_raw(i)
            .map_err(|e| e.to_string())?
            .name()
            .to_string();
        let sheet = name.starts_with("xl/worksheets/")
            && name.ends_with(".xml")
            && !name.contains("/_rels/");
        if i == sst || sheet {
            let text = if i == sst {
                NO_STRINGS.to_string()
            } else {
                let mut f = zip.by_index(i).map_err(|e| e.to_string())?;
                let mut text = String::new();
                f.read_to_string(&mut text).map_err(|e| e.to_string())?;
                strings_in_cells(&text, &items).map_err(|e| format!("{name}: {e}"))?
            };
            out.start_file(name.as_str(), options)
                .map_err(|e| e.to_string())?;
            out.write_all(text.as_bytes()).map_err(|e| e.to_string())?;
        } else {
            let f = zip.by_index_raw(i).map_err(|e| e.to_string())?;
            out.raw_copy_file(f).map_err(|e| e.to_string())?;
        }
    }
    Ok(out.finish().map_err(|e| e.to_string())?.into_inner())
}

/// What each `<si>` of a shared strings' part holds, as it is written.
fn string_items(xml: &str) -> Result<Vec<String>> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut items = Vec::new();
    let mut from = None;
    loop {
        let at = reader.buffer_position() as usize;
        match reader.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) if e.name().as_ref() == b"si" => {
                from = Some(reader.buffer_position() as usize);
            }
            Event::Empty(e) if e.name().as_ref() == b"si" => items.push(String::new()),
            Event::End(e) if e.name().as_ref() == b"si" => {
                items.push(xml[from.take().unwrap_or(at)..at].to_string());
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(items)
}

/// The sheet's part `xml` with the text of its cells of shared strings (`t="s"`) in them.
fn strings_in_cells(xml: &str, items: &[String]) -> Result<String> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut out = String::with_capacity(xml.len());
    let mut copied = 0;
    // (A cell of a shared string: where its tag starts, the tag made again, its number.)
    let mut cell: Option<(usize, String, Option<usize>)> = None;
    let mut in_v = false;
    loop {
        let at = reader.buffer_position() as usize;
        match reader.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) if e.name().as_ref() == b"c" => {
                let shared = e
                    .attributes()
                    .flatten()
                    .any(|a| a.key.as_ref() == b"t" && a.value.as_ref() == b"s");
                if shared {
                    let mut tag = String::from("<c");
                    for a in e.attributes().flatten() {
                        let key = String::from_utf8_lossy(a.key.as_ref()).into_owned();
                        let value = if key == "t" {
                            "inlineStr".to_string()
                        } else {
                            String::from_utf8_lossy(&a.value).into_owned()
                        };
                        tag.push_str(&format!(" {key}=\"{value}\""));
                    }
                    tag.push('>');
                    cell = Some((at, tag, None));
                }
            }
            Event::Start(e) if e.name().as_ref() == b"v" && cell.is_some() => in_v = true,
            Event::Text(t) if in_v => {
                let n = std::str::from_utf8(t.as_ref())
                    .ok()
                    .and_then(|t| t.trim().parse::<usize>().ok());
                if let Some((_, _, index)) = cell.as_mut() {
                    *index = n;
                }
            }
            Event::End(e) if e.name().as_ref() == b"v" => in_v = false,
            Event::End(e) if e.name().as_ref() == b"c" => {
                if let Some((start, tag, index)) = cell.take() {
                    let item = index.and_then(|i| items.get(i)).ok_or_else(|| {
                        ras_i18n::tr!(
                            "共有文字列の番号が表にありません",
                            "A shared string's number is not in the table"
                        )
                        .to_string()
                    })?;
                    out.push_str(&xml[copied..start]);
                    out.push_str(&tag);
                    out.push_str("<is>");
                    out.push_str(item);
                    out.push_str("</is></c>");
                    copied = reader.buffer_position() as usize;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    out.push_str(&xml[copied..]);
    Ok(out)
}

/// The parts of a file: their names, CRC-32 and sizes, in their order.
fn entries(bytes: &[u8]) -> Result<Vec<(String, u32, u64)>> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|e| e.to_string())?;
    (0..zip.len())
        .map(|i| {
            let f = zip.by_index_raw(i).map_err(|e| e.to_string())?;
            Ok((f.name().to_string(), f.crc32(), f.size()))
        })
        .collect()
}

fn part(zip: &mut zip::ZipArchive<Cursor<&[u8]>>, name: &str) -> Result<Vec<u8>> {
    let mut f = zip.by_name(name).map_err(|e| format!("{name}: {e}"))?;
    let mut data = Vec::new();
    f.read_to_end(&mut data)
        .map_err(|e| format!("{name}: {e}"))?;
    Ok(data)
}

/// The step that makes the file `before` the file `now` (both written by the workbook's
/// model, in the form a recording holds: [`own_strings`]; the first `before`, [`written`]):
/// None when they have the same parts.
pub fn book_step(before: &[u8], now: &[u8]) -> Result<Option<Step>> {
    let was: BTreeMap<String, (u32, u64)> = entries(before)?
        .into_iter()
        .map(|(n, c, s)| (n, (c, s)))
        .collect();
    let is = entries(now)?;
    let same_names = is.len() == was.len() && is.iter().all(|(n, ..)| was.contains_key(n));
    let mut zip = zip::ZipArchive::new(Cursor::new(now)).map_err(|e| e.to_string())?;
    let mut changed = BTreeMap::new();
    for (name, crc, size) in &is {
        if was.get(name) != Some(&(*crc, *size)) {
            changed.insert(name.clone(), part(&mut zip, name)?);
        }
    }
    if changed.is_empty() && same_names {
        return Ok(None);
    }
    let parts = is.into_iter().map(|(n, c, _)| (n, c)).collect();
    Ok(Some(Step::Book(BookStep { parts, changed })))
}

/// The file `step` makes of the file `before`: its parts in their order, those it does not
/// hold taken from `before`. An error when a part is not the one the step tells (its CRC-32):
/// the file before was not the page's (a recording made by another version of RAS).
fn rebuild(before: &[u8], step: &BookStep) -> Result<Vec<u8>> {
    let mut zip = zip::ZipArchive::new(Cursor::new(before)).map_err(|e| e.to_string())?;
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let other = |name: &str| {
        ras_i18n::trf!(
            "{name} が記録のときのものと違います（記録を作った RAS と版が違う可能性があります）",
            "{name} is not the one recorded (the recording may have been made by another version of RAS)"
        )
    };
    for (name, crc) in &step.parts {
        if let Some(data) = step.changed.get(name) {
            if crc32fast::hash(data) != *crc {
                return Err(other(name));
            }
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Deflated);
            out.start_file(name.as_str(), options)
                .map_err(|e| e.to_string())?;
            out.write_all(data).map_err(|e| e.to_string())?;
        } else {
            let i = zip.index_for_name(name).ok_or_else(|| other(name))?;
            let f = zip.by_index_raw(i).map_err(|e| e.to_string())?;
            if f.crc32() != *crc {
                return Err(other(name));
            }
            out.raw_copy_file(f).map_err(|e| e.to_string())?;
        }
    }
    Ok(out.finish().map_err(|e| e.to_string())?.into_inner())
}

impl Step {
    /// The line of the step in a recording (without the line break).
    pub fn line(&self) -> String {
        match self {
            Step::Edit(ops) => json!({ "edit": ops }).to_string(),
            Step::Undo => json!({ "undo": true }).to_string(),
            Step::Redo => json!({ "redo": true }).to_string(),
            Step::Book(b) => json!({ "book": b.json() }).to_string(),
        }
    }
}

/// The first line of a recording of the edits of the workbook `workbook` (its file's name).
pub fn header(workbook: Option<&str>) -> String {
    let mut j = json!({ "ras": KIND, "version": VERSION });
    if let Some(name) = workbook {
        j["workbook"] = json!(name);
    }
    j.to_string()
}

/// A recording read: the workbook it names (`workbook` of its first line), and its steps.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Recording {
    pub workbook: Option<String>,
    /// The macros ran on the workbook while the edits were recorded (`macros` of the first
    /// line): what they changed is not in the recording, so that it may not be played again
    /// as it was.
    pub macros: bool,
    pub steps: Vec<Step>,
    /// The line of each step (from 1), for what is told of it.
    pub lines: Vec<usize>,
}

/// Reads a recording ([`Step::line`] a line; empty lines are left out).
pub fn parse(text: &str) -> Result<Recording> {
    let mut out = Recording::default();
    for (i, line) in text.lines().enumerate() {
        let n = i + 1;
        let line = line.trim();
        if line.is_empty() {
            continue;
        }
        let j: Json = serde_json::from_str(line).map_err(|e| {
            ras_i18n::trf!(
                "{n} 行目を JSON として読み取れません: {e}",
                "Line {n} cannot be read as JSON: {e}"
            )
        })?;
        if let Some(kind) = j.get("ras") {
            if kind != KIND {
                return Err(ras_i18n::trf!(
                    "{n} 行目: 編集の記録ではありません（ras は {kind}）",
                    "Line {n}: not a recording of edits (ras is {kind})"
                ));
            }
            if j.get("version").and_then(Json::as_u64).unwrap_or(VERSION) > VERSION {
                return Err(ras_i18n::trf!(
                    "{n} 行目: この RAS より新しい形式の記録です",
                    "Line {n}: the recording is of a newer format than this RAS reads"
                ));
            }
            out.workbook = j.get("workbook").and_then(Json::as_str).map(str::to_string);
            out.macros = j.get("macros") == Some(&Json::Bool(true));
            continue;
        }
        let step = if let Some(ops) = j.get("edit") {
            if !(ops.is_object() || ops.is_array()) {
                return Err(ras_i18n::trf!(
                    "{n} 行目: edit は編集のオブジェクトか配列です",
                    "Line {n}: edit is an edit object or an array of them"
                ));
            }
            Step::Edit(ops.clone())
        } else if let Some(b) = j.get("book") {
            Step::Book(
                BookStep::of(b).map_err(|e| ras_i18n::trf!("{n} 行目: {e}", "Line {n}: {e}"))?,
            )
        } else if j.get("undo") == Some(&Json::Bool(true)) {
            Step::Undo
        } else if j.get("redo") == Some(&Json::Bool(true)) {
            Step::Redo
        } else {
            return Err(ras_i18n::trf!(
                "{n} 行目: edit・undo・redo・book のどれでもありません",
                "Line {n}: none of edit, undo, redo and book"
            ));
        };
        out.steps.push(step);
        out.lines.push(n);
    }
    Ok(out)
}

/// What a step played again ([`replay`]) left different from the file its edits give.
#[derive(Clone, Debug, PartialEq)]
pub struct Difference {
    /// The step (from 1) and its line in the recording.
    pub step: usize,
    pub line: usize,
    /// What differs, as `ras book diff` tells it (the file of the edits first).
    pub text: String,
}

/// A recording played again.
pub struct Replayed {
    /// The workbook's file after the steps.
    pub bytes: Vec<u8>,
    /// With `check`: the steps after which the workbook was not the file its edits give.
    pub differences: Vec<Difference>,
    /// What the macros changed, at each `book` ([`Step::Book`]): the workbook played again to
    /// then, against the file of the step.
    pub macros: Vec<Difference>,
}

/// The most cells told of a difference.
const TOLD_CELLS: usize = 20;

/// Plays the steps of `recording` again on the workbook `base` (its file) kept open, as the
/// page made them: the file after them. `check`: after each, the workbook is compared with
/// the file the edits made (and not undone) give, made on the file one after another from
/// `base` ([`Replayed::differences`]), or from the file of the last `book`. An edit refused,
/// an undo or a redo with nothing to take back or make again, or a `book` that does not make
/// the file it tells, is an error that names its line.
pub fn replay(base: &[u8], recording: &Recording, check: bool) -> Result<Replayed> {
    let book = Book::open_bytes_as(base, false)?;
    let mut live = Live::new(base.to_vec(), Kept::of(book));
    // (The file the steps are checked from; that of the last `book`, as the page had it.)
    let mut from = base.to_vec();
    let mut page: Option<Vec<u8>> = None;
    let mut macros = Vec::new();
    // (What takes back the steps made, and makes again those taken back; with their edits.)
    let mut undos: Vec<(Undo, Vec<super::Op>)> = Vec::new();
    let mut redos: Vec<(Undo, Vec<super::Op>)> = Vec::new();
    let mut differences = Vec::new();
    for (i, step) in recording.steps.iter().enumerate() {
        let n = recording.lines.get(i).copied().unwrap_or(i + 1);
        let at = |e: String| ras_i18n::trf!("{n} 行目: {e}", "Line {n}: {e}");
        match step {
            Step::Edit(json) => {
                let first = live.book().sheet_name(0).map(str::to_string);
                let ops = parse_ops(json, first.as_deref()).map_err(at)?;
                let (undo, _) = live.edit(&ops).map_err(at)?;
                undos.push((undo, ops));
                redos.clear();
            }
            Step::Undo => {
                let (undo, ops) = undos.pop().ok_or_else(|| {
                    at(
                        ras_i18n::tr!("元に戻す操作がありません", "There is nothing to undo")
                            .into(),
                    )
                })?;
                let (again, _) = live.undo(undo).map_err(at)?;
                redos.push((again, ops));
            }
            Step::Redo => {
                let (again, ops) = redos.pop().ok_or_else(|| {
                    at(
                        ras_i18n::tr!("やり直す操作がありません", "There is nothing to redo")
                            .into(),
                    )
                })?;
                let (undo, _) = live.undo(again).map_err(at)?;
                undos.push((undo, ops));
            }
            Step::Book(b) => {
                let before = match page.take() {
                    Some(p) => p,
                    None => written(base).map_err(at)?,
                };
                let now = rebuild(&before, b).map_err(at)?;
                let played = live.write().map_err(at)?;
                if let Some(text) = differs(&played, &now).map_err(at)? {
                    macros.push(Difference {
                        step: i + 1,
                        line: n,
                        text,
                    });
                }
                let book = Book::open_bytes_as(&now, false).map_err(at)?;
                live = Live::new(now.clone(), Kept::of(book));
                // (The page drops its steps when the macros change the workbook.)
                undos.clear();
                redos.clear();
                from = now.clone();
                page = Some(now);
            }
        }
        if check {
            let mut expected = from.clone();
            for (_, ops) in &undos {
                expected = apply(&expected, ops).map_err(at)?;
            }
            let made = live.write().map_err(at)?;
            if let Some(text) = differs(&expected, &made)? {
                differences.push(Difference {
                    step: i + 1,
                    line: n,
                    text,
                });
            }
        }
    }
    let bytes = live.write()?;
    Ok(Replayed {
        bytes,
        differences,
        macros,
    })
}

/// What differs between the files `a` and `b` (cells with their formats, sheets, names,
/// objects...), as `ras book diff --styles` tells it; None when nothing does.
fn differs(a: &[u8], b: &[u8]) -> Result<Option<String>> {
    let mut x = Book::open_bytes(a)?;
    let mut y = Book::open_bytes(b)?;
    let d = crate::diff::diff_files(
        crate::diff::Opened {
            book: &mut x,
            bytes: a,
            dir: "",
        },
        crate::diff::Opened {
            book: &mut y,
            bytes: b,
            dir: "",
        },
        &crate::diff::Options { styles: true },
    )?;
    Ok((!d.is_empty()).then(|| crate::diff::text(&d, TOLD_CELLS)))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn base() -> Vec<u8> {
        let bytes = Book::new_book().to_bytes().unwrap();
        let ops = parse_ops(
            &serde_json::from_str(
                r#"[{"op":"values","at":"A1","rows":[["品名","数量"],["りんご","3"],["みかん","5"]]},
                {"op":"set","range":"C2","text":"=B2*100"},{"op":"set","range":"C3","text":"=B3*100"}]"#,
            )
            .unwrap(),
            Some("Sheet1"),
        )
        .unwrap();
        apply(&bytes, &ops).unwrap()
    }

    fn cell(bytes: &[u8], sheet: &str, at: &str) -> String {
        let mut b = Book::open_bytes(bytes).unwrap();
        let si = b.sheet_index(sheet).unwrap();
        let r = gridcraft_core::RangeRef::parse(at).unwrap();
        match b
            .get(si, r, crate::book::Read::Text)
            .unwrap()
            .remove(0)
            .remove(0)
        {
            crate::book::Val::Text(t) => t,
            other => format!("{other:?}"),
        }
    }

    #[test]
    fn a_recording_is_read_and_written_a_step_a_line() {
        let text = format!(
            "{}\n{}\n\n{}\n{}\n",
            header(Some("Book.xlsx")),
            Step::Edit(json!([{ "op": "set", "range": "A1", "text": "1" }])).line(),
            Step::Undo.line(),
            Step::Redo.line()
        );
        let r = parse(&text).unwrap();
        assert_eq!(r.workbook.as_deref(), Some("Book.xlsx"));
        assert_eq!(
            r.steps,
            vec![
                Step::Edit(json!([{ "op": "set", "range": "A1", "text": "1" }])),
                Step::Undo,
                Step::Redo
            ]
        );
        assert_eq!(r.lines, vec![2, 4, 5]);
        assert!(parse("{\"redo\":false}").is_err());
        assert!(parse("{\"ras\":\"other\"}").is_err());
        assert!(parse("{\"edit\":1}").is_err());
        assert!(parse("not json").unwrap_err().contains('1'));
    }

    #[test]
    fn steps_are_played_again_as_the_page_made_them_and_checked() {
        let text = [
            r#"{"edit":{"op":"set","range":"B2","text":"4"}}"#,
            r#"{"edit":[{"op":"insert","range":"2:2"},{"op":"set","range":"A2","text":"いちご"}]}"#,
            r#"{"edit":{"op":"sheet","action":"rename","sheet":"Sheet1","name":"売上"}}"#,
            r#"{"edit":{"op":"format","sheet":"売上","range":"A1:C1","set":{"bold":true}}}"#,
            r#"{"undo":true}"#,
            r#"{"undo":true}"#,
            r#"{"redo":true}"#,
            r#"{"edit":{"op":"sheet","action":"add","sheet":"売上","name":"集計"}}"#,
            r#"{"edit":{"op":"set","sheet":"集計","range":"A1","text":"=SUM(売上!C:C)"}}"#,
        ]
        .join("\n");
        let r = parse(&text).unwrap();
        let out = replay(&base(), &r, true).unwrap();
        assert_eq!(out.differences, vec![]);
        assert_eq!(cell(&out.bytes, "売上", "A2"), "いちご");
        assert_eq!(cell(&out.bytes, "売上", "C3"), "400");
        assert_eq!(cell(&out.bytes, "集計", "A1"), "900");
    }

    #[test]
    fn what_cannot_be_played_names_its_line() {
        let e = replay(&base(), &parse("{\"undo\":true}").unwrap(), false)
            .err()
            .unwrap();
        assert!(e.contains('1'), "{e}");
        let text = "{\"ras\":\"edits\",\"version\":1}\n{\"edit\":{\"op\":\"set\",\"sheet\":\"Nowhere\",\"range\":\"A1\",\"text\":\"1\"}}";
        let e = replay(&base(), &parse(text).unwrap(), false).err().unwrap();
        assert!(e.contains('2'), "{e}");
        let e = replay(&base(), &parse("{\"redo\":true}").unwrap(), false)
            .err()
            .unwrap();
        assert!(e.contains('1'), "{e}");
    }

    /// What the page does: its edits recorded, what the macros changed recorded as the parts
    /// of the file that differ from the file before.
    #[test]
    fn what_the_macros_changed_is_recorded_by_its_parts_and_played_again() {
        let ops = |j: &str| parse_ops(&serde_json::from_str(j).unwrap(), Some("Sheet1")).unwrap();
        let base = apply(
            &base(),
            &ops(
                r#"[{"op":"sheet","action":"add","sheet":"Sheet1","name":"Other"},
                {"op":"set","sheet":"Other","range":"A1","text":"other"}]"#,
            ),
        )
        .unwrap();
        let mut page = Live::new(
            base.clone(),
            Kept::of(Book::open_bytes_as(&base, false).unwrap()),
        );
        let mut lines = vec![header(Some("Book.xlsx"))];
        let edit = |page: &mut Live, j: &str, lines: &mut Vec<String>| {
            page.edit(&ops(j)).unwrap();
            lines.push(Step::Edit(serde_json::from_str(j).unwrap()).line());
        };
        edit(
            &mut page,
            r#"{"op":"set","range":"B2","text":"4"}"#,
            &mut lines,
        );
        // A macro wrote to Sheet1: not an edit of the recording.
        page.edit(&ops(r#"[{"op":"set","range":"D2","text":"=C2+1"},{"op":"set","range":"A5","text":"マクロ"}]"#))
            .unwrap();
        let now = own_strings(&page.write().unwrap()).unwrap();
        let Some(Step::Book(step)) = book_step(&written(&base).unwrap(), &now).unwrap() else {
            panic!("no step");
        };
        // (Sheet1 and its strings, not the other sheet.)
        let changed: Vec<&str> = step.changed.keys().map(String::as_str).collect();
        assert!(changed.contains(&"xl/worksheets/sheet1.xml"), "{changed:?}");
        assert!(
            !changed.contains(&"xl/worksheets/sheet2.xml"),
            "{changed:?}"
        );
        assert!(!changed.contains(&"xl/sharedStrings.xml"), "{changed:?}");
        assert!(step.changed.len() < step.parts.len());
        lines.push(Step::Book(step.clone()).line());
        assert_eq!(book_step(&now, &now).unwrap(), None);
        edit(
            &mut page,
            r#"{"op":"set","range":"B3","text":"6"}"#,
            &mut lines,
        );
        let text = lines.join("\n");
        let r = parse(&text).unwrap();
        assert_eq!(r.steps[1], Step::Book(step));
        let out = replay(&base, &r, true).unwrap();
        assert_eq!(out.differences, vec![]);
        assert_eq!(out.macros.len(), 1);
        assert_eq!(out.macros[0].line, 3);
        assert!(out.macros[0].text.contains("A5"), "{}", out.macros[0].text);
        assert!(out.macros[0].text.contains("D2"), "{}", out.macros[0].text);
        assert_eq!(cell(&out.bytes, "Sheet1", "A5"), "マクロ");
        assert_eq!(cell(&out.bytes, "Sheet1", "D2"), "401");
        assert_eq!(cell(&out.bytes, "Sheet1", "C3"), "600");
        // Played on another workbook: the parts are not those recorded.
        let e = replay(&super::tests::base(), &r, false).err().unwrap();
        assert!(e.contains('3'), "{e}");
    }

    #[test]
    fn a_file_with_the_strings_in_its_cells_is_the_same_workbook() {
        for file in ["edit.xlsm", "excel-smartart-object.xlsx"] {
            let path = format!("{}/tests/data/{file}", env!("CARGO_MANIFEST_DIR"));
            let bytes = Book::open_bytes_as(&std::fs::read(path).unwrap(), false)
                .unwrap()
                .to_bytes()
                .unwrap();
            let own = own_strings(&bytes).unwrap();
            assert_ne!(own, bytes, "{file}");
            assert_eq!(differs(&bytes, &own).unwrap(), None, "{file}");
            assert_eq!(own_strings(&own).unwrap().len(), own.len(), "{file}");
        }
    }
}
