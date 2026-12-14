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
//! ```
//!
//! `edit` is the edits of one step, as `ras book edit --op` and the page take them (one edit or
//! a list, undone together); `undo` and `redo` take back the last step and make it again, as
//! the page's 元に戻す and やり直し. The first line may say what the recording is (`ras`), and
//! the workbook it was made on (`workbook`, the file's name), and that the macros ran on it
//! while it was recorded (`macros`: what they changed is not recorded): it is not a step. RAS on web
//! records the edits of its page (［ファイル］ > 編集の記録を保存), `ras book replay` plays them
//! again.
//!
//! Played again ([`replay`]), the steps are made on the workbook kept open as the page makes
//! them ([`Live`]: in place, undone by what they changed). Checked, the workbook after each
//! step is compared with the file its edits give made on the file from the first one
//! ([`super::apply`], without undo): what differs is told, by step.

use serde_json::{Value as Json, json};

use super::live::{Live, Undo};
use super::{Kept, Result, apply, parse_ops};
use crate::book::Book;

/// The first line of a recording ([`header`]).
pub const KIND: &str = "edits";
/// The version of the recording's lines.
pub const VERSION: u64 = 1;

/// A step of a recording.
#[derive(Clone, Debug, PartialEq)]
pub enum Step {
    /// The edits of one step (one edit, or a list), as `ras book edit --op` takes them.
    Edit(Json),
    /// The last step made (or made again) taken back.
    Undo,
    /// The last step taken back made again.
    Redo,
}

impl Step {
    /// The line of the step in a recording (without the line break).
    pub fn line(&self) -> String {
        match self {
            Step::Edit(ops) => json!({ "edit": ops }).to_string(),
            Step::Undo => json!({ "undo": true }).to_string(),
            Step::Redo => json!({ "redo": true }).to_string(),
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
        } else if j.get("undo") == Some(&Json::Bool(true)) {
            Step::Undo
        } else if j.get("redo") == Some(&Json::Bool(true)) {
            Step::Redo
        } else {
            return Err(ras_i18n::trf!(
                "{n} 行目: edit・undo・redo のどれでもありません",
                "Line {n}: none of edit, undo and redo"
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
}

/// The most cells told of a difference.
const TOLD_CELLS: usize = 20;

/// Plays the steps of `recording` again on the workbook `base` (its file) kept open, as the
/// page made them: the file after them. `check`: after each, the workbook is compared with
/// the file the edits made (and not undone) give, made on the file one after another from
/// `base` ([`Replayed::differences`]). An edit refused, or an undo or a redo with nothing to
/// take back or make again, is an error that names its line.
pub fn replay(base: &[u8], recording: &Recording, check: bool) -> Result<Replayed> {
    let book = Book::open_bytes_as(base, false)?;
    let mut live = Live::new(base.to_vec(), Kept::of(book));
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
        }
        if check {
            let mut expected = base.to_vec();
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
    Ok(Replayed { bytes, differences })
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
}
