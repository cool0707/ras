//! `ras book new`: a workbook for tests and debugging made from CSV / JSON files, with the sheets
//! (names and code names) of the project's workbook (spec §14.14).

use std::path::Path;

use ras_i18n::{tr, trf};
use ras_workbook::book::{Book, Val};
use ras_workbook::{CellRef, RangeRef};

/// One `--sheet NAME[=FILE]`.
pub struct SheetSpec {
    pub name: String,
    pub file: Option<std::path::PathBuf>,
}

pub fn parse_sheet(text: &str) -> Result<SheetSpec, String> {
    let (name, file) = match text.split_once('=') {
        Some((n, f)) => (n.trim(), Some(std::path::PathBuf::from(f.trim()))),
        None => (text.trim(), None),
    };
    if name.is_empty() {
        return Err(trf!(
            "--sheet `{text}` は `シート名=ファイル` の形で指定してください",
            "--sheet `{text}`: write it as `sheet=file`"
        ));
    }
    Ok(SheetSpec {
        name: name.to_string(),
        file,
    })
}

/// The text of a file: UTF-8 (with or without a BOM), else Shift_JIS (as Excel writes a CSV in
/// Japanese Windows).
fn read_text(path: &Path) -> Result<String, String> {
    let bytes = std::fs::read(path).map_err(|e| format!("{}: {e}", path.display()))?;
    let bytes = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(&bytes);
    match std::str::from_utf8(bytes) {
        Ok(s) => Ok(s.to_string()),
        Err(_) => Ok(encoding_rs::SHIFT_JIS.decode(bytes).0.into_owned()),
    }
}

/// The rows of a CSV (RFC 4180: quoted fields with `""`, line breaks in quotes; `,` or a tab).
pub fn parse_csv(text: &str) -> Vec<Vec<String>> {
    let sep = if text
        .lines()
        .next()
        .is_some_and(|l| l.contains('\t') && !l.contains(','))
    {
        '\t'
    } else {
        ','
    };
    let mut rows = Vec::new();
    let mut row = Vec::new();
    let mut field = String::new();
    let mut quoted = false;
    let mut chars = text.chars().peekable();
    let mut any = false;
    while let Some(c) = chars.next() {
        any = true;
        if quoted {
            if c == '"' {
                if chars.peek() == Some(&'"') {
                    field.push('"');
                    chars.next();
                } else {
                    quoted = false;
                }
            } else {
                field.push(c);
            }
            continue;
        }
        match c {
            '"' if field.is_empty() => quoted = true,
            c if c == sep => row.push(std::mem::take(&mut field)),
            '\r' => {}
            '\n' => {
                row.push(std::mem::take(&mut field));
                rows.push(std::mem::take(&mut row));
                any = false;
            }
            c => field.push(c),
        }
    }
    if any {
        row.push(field);
        rows.push(row);
    }
    rows
}

/// A value of a CSV field as Excel reads it when it opens the CSV: a number, `TRUE` / `FALSE`,
/// a date (`2026/4/1`, `2026-04-01`), a formula (`=…`), else text.
fn csv_value(s: &str) -> Val {
    if s.is_empty() {
        return Val::Empty;
    }
    // The rest (numbers, dates, booleans, formulas) as typed into a cell.
    Val::Text(s.to_string())
}

/// The rows of a JSON file: an array of arrays, or an array of objects (their keys, in the order
/// of the first, as the header row).
pub fn parse_json(text: &str) -> Result<Vec<Vec<Val>>, String> {
    let v: serde_json::Value = serde_json::from_str(text).map_err(|e| e.to_string())?;
    let items = v.as_array().ok_or_else(|| {
        tr!(
            "JSON は配列（行の配列か、オブジェクトの配列）にしてください",
            "The JSON must be an array (of rows, or of objects)"
        )
        .to_string()
    })?;
    let val = |x: &serde_json::Value| match x {
        serde_json::Value::Null => Val::Empty,
        serde_json::Value::Bool(b) => Val::Bool(*b),
        serde_json::Value::Number(n) => Val::Num(n.as_f64().unwrap_or(0.0)),
        // Text as it is (a JSON string is not read as a number).
        serde_json::Value::String(s) if s.is_empty() => Val::Empty,
        serde_json::Value::String(s) => Val::Text(format!("'{s}")),
        other => Val::Text(format!("'{other}")),
    };
    if items.iter().all(|i| i.is_array()) {
        return Ok(items
            .iter()
            .map(|r| {
                r.as_array()
                    .map(|r| r.iter().map(val).collect())
                    .unwrap_or_default()
            })
            .collect());
    }
    let mut keys: Vec<String> = Vec::new();
    for i in items {
        let o = i.as_object().ok_or_else(|| {
            tr!(
                "JSON の配列の要素は、すべて配列か、すべてオブジェクトにしてください",
                "The elements of the JSON array must be all arrays or all objects"
            )
            .to_string()
        })?;
        for k in o.keys() {
            if !keys.contains(k) {
                keys.push(k.clone());
            }
        }
    }
    let mut rows = vec![keys
        .iter()
        .map(|k| Val::Text(format!("'{k}")))
        .collect::<Vec<_>>()];
    for i in items {
        rows.push(
            keys.iter()
                .map(|k| i.get(k).map(val).unwrap_or(Val::Empty))
                .collect(),
        );
    }
    Ok(rows)
}

/// The cells of a data file.
fn rows_of(path: &Path) -> Result<Vec<Vec<Val>>, String> {
    let text = read_text(path)?;
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    match ext.as_str() {
        "json" => parse_json(&text).map_err(|e| format!("{}: {e}", path.display())),
        "csv" | "tsv" | "txt" => Ok(parse_csv(&text)
            .iter()
            .map(|r| r.iter().map(|s| csv_value(s)).collect())
            .collect()),
        _ => Err(trf!(
            "{} は CSV（.csv / .tsv / .txt）か JSON（.json）にしてください",
            "{} must be a CSV (.csv / .tsv / .txt) or a JSON (.json) file",
            path.display()
        )),
    }
}

/// The sheets a new workbook gets from the project's workbook: (name, code name).
pub fn template_sheets(book: &Path) -> Result<Vec<(String, Option<String>)>, String> {
    let b = Book::open(book)?;
    Ok((0..b.sheet_count())
        .map(|i| {
            (
                b.sheet_name(i).unwrap_or_default().to_string(),
                b.code_name(i),
            )
        })
        .collect())
}

/// Makes the workbook `out`: the sheets of `template` (or only those of `sheets`), each filled
/// from its file. Returns the summary lines.
pub fn make(
    out: &Path,
    template: &[(String, Option<String>)],
    sheets: &[SheetSpec],
    base: &Path,
) -> Result<Vec<String>, String> {
    let mut book = Book::new_book();
    // The sheets, in the template's order, then the ones of `--sheet` it does not have.
    let mut plan: Vec<(String, Option<String>)> = template.to_vec();
    let find = |plan: &[(String, Option<String>)], n: &str| {
        plan.iter().position(|(name, code)| {
            name.eq_ignore_ascii_case(n)
                || code.as_deref().is_some_and(|c| c.eq_ignore_ascii_case(n))
        })
    };
    for s in sheets {
        if find(&plan, &s.name).is_none() {
            plan.push((s.name.clone(), None));
        }
    }
    if plan.is_empty() {
        return Err(tr!(
            "作るシートがありません（--sheet で指定するか、プロジェクトのブックのあるフォルダーで実行してください）",
            "No sheets to make (give them with --sheet, or run it in a project with a workbook)"
        )
        .into());
    }
    // The new workbook's own sheet is renamed into the first one; its code name is set after
    // all the sheets exist, so that a code name of the template does not clash with `Sheet1`.
    book.rename_sheet(0, "ras$tmp")?;
    for (i, (name, _)) in plan.iter().enumerate() {
        if i == 0 {
            book.rename_sheet(0, name)?;
        } else {
            book.add_sheet(i, Some(name))?;
        }
    }
    for (i, _) in plan.iter().enumerate() {
        book.set_code_name(i, &format!("ras$code{i}"))?;
    }
    for (i, (_, code)) in plan.iter().enumerate() {
        let code = code.clone().unwrap_or_else(|| format!("Sheet{}", i + 1));
        book.set_code_name(i, &code)?;
    }
    let mut lines = Vec::new();
    for s in sheets {
        let si = find(&plan, &s.name).unwrap_or_default();
        let Some(file) = &s.file else { continue };
        let path = base.join(file);
        let rows = rows_of(&path)?;
        let width = rows.iter().map(Vec::len).max().unwrap_or(0);
        if rows.is_empty() || width == 0 {
            continue;
        }
        let rows: Vec<Vec<Val>> = rows
            .into_iter()
            .map(|mut r| {
                r.resize(width, Val::Empty);
                r
            })
            .collect();
        let range = RangeRef::new(
            CellRef::new(0, 0),
            CellRef::new(rows.len() as u32 - 1, width as u32 - 1),
        );
        book.set_values(si, range, &rows)?;
        lines.push(trf!(
            "{}: {} から {} 行 × {} 列",
            "{}: {} rows × {} columns from {}",
            plan[si].0,
            if ras_i18n::is_ja() {
                file.display().to_string()
            } else {
                rows.len().to_string()
            },
            if ras_i18n::is_ja() {
                rows.len().to_string()
            } else {
                width.to_string()
            },
            if ras_i18n::is_ja() {
                width.to_string()
            } else {
                file.display().to_string()
            }
        ));
    }
    if let Some(dir) = out.parent().filter(|d| !d.as_os_str().is_empty()) {
        std::fs::create_dir_all(dir).map_err(|e| format!("{}: {e}", dir.display()))?;
    }
    book.save(out)?;
    Ok(lines)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn csv_is_read_as_rfc_4180() {
        let rows = parse_csv("a,\"b,c\",\"d\"\"e\"\r\n1,\"x\ny\",\n");
        assert_eq!(rows, vec![vec!["a", "b,c", "d\"e"], vec!["1", "x\ny", ""]]);
        assert_eq!(
            parse_csv("a\tb\n1\t2"),
            vec![vec!["a", "b"], vec!["1", "2"]]
        );
    }

    #[test]
    fn json_objects_become_a_header_and_rows() {
        let rows = parse_json(r#"[{"code":"A1","qty":3},{"code":"B2","note":"x"}]"#).unwrap();
        assert_eq!(rows.len(), 3);
        assert_eq!(rows[0].len(), 3);
        assert!(matches!(&rows[1][1], Val::Num(n) if *n == 3.0));
        assert!(matches!(&rows[2][1], Val::Empty));
    }
}
