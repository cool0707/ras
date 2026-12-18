//! The formula bar's debugging (the page's bug button): the values of the parts of a formula
//! (the arguments of its calls, the calls, the formula) worked out as if they were in its cell,
//! for the page to show beside them. Every host of the page answers it with [`values`]: the
//! editor's (`ras book eval`), the playground's and RAS on web's (`debugFormula` of ras-wasm).

use serde_json::{Value as Json, json};

use crate::book::Book;
use crate::{CellRef, Value};

/// The most cells of an array given: the page shows a few, and the rest on asking.
const MOST_CELLS: usize = 2000;

/// The values of `exprs` (formulas, `=` first) as if they were in the cell `at` (`A1`) of the
/// sheet named `sheet`, in their order: as [`value_json`] gives them.
pub fn values(book: &mut Book, sheet: &str, at: &str, exprs: &[String]) -> Result<Json, String> {
    let si = book.sheet_index(sheet).ok_or_else(|| {
        ras_i18n::trf!(
            "シート「{sheet}」がありません",
            "There is no sheet named \"{sheet}\""
        )
    })?;
    let at =
        CellRef::parse(at.trim_start_matches('$').replace('$', "").as_str()).ok_or_else(|| {
            ras_i18n::trf!(
                "セル番地 {at} が正しくありません",
                "The cell address {at} is not valid"
            )
        })?;
    Ok(Json::Array(
        exprs
            .iter()
            .map(|e| value_json(&book.evaluate_at(si, at, e)))
            .collect(),
    ))
}

/// A value for the page: a number, a text, a boolean, null (empty), `{ "e": "#N/A" }` (an
/// error), or `{ "rows", "cols", "a": [[...]] }` (an array: its first rows when it has more
/// than [`MOST_CELLS`] cells).
pub fn value_json(v: &Value) -> Json {
    match v {
        Value::Empty => Json::Null,
        Value::Number(n) => json!(n),
        Value::Text(s) => json!(s.as_ref()),
        Value::Bool(b) => json!(b),
        Value::Error(e) => json!({ "e": e.as_str() }),
        Value::Array(a) => {
            let rows = (MOST_CELLS / a.cols.max(1)).clamp(1, a.rows.max(1));
            let rows = rows.min(a.rows);
            let a_json: Vec<Json> = (0..rows)
                .map(|r| {
                    Json::Array(
                        (0..a.cols)
                            .map(|c| match a.get(r, c) {
                                Some(Value::Array(_)) | None => Json::Null,
                                Some(x) => value_json(x),
                            })
                            .collect(),
                    )
                })
                .collect();
            json!({ "rows": a.rows, "cols": a.cols, "a": a_json })
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::RangeRef;
    use crate::book::Val;

    #[test]
    fn the_parts_of_a_formula_as_if_in_its_cell() {
        let mut b = Book::new_book();
        let rows: Vec<Vec<Val>> = (1..=3).map(|n| vec![Val::Num(n as f64)]).collect();
        b.set_values(0, RangeRef::parse("A1:A3").unwrap(), &rows)
            .unwrap();
        let sheet = b.sheet_name(0).unwrap().to_string();
        let exprs: Vec<String> = [
            "=SUM(A1:A3)",
            "=A1:A3",
            "=NA()",
            "=\"x\"",
            "=ROW()",
            "=LET(x,2,x*3)",
        ]
        .iter()
        .map(|s| s.to_string())
        .collect();
        let got = values(&mut b, &sheet, "B5", &exprs).unwrap();
        assert_eq!(
            got,
            json!([6.0, { "rows": 3, "cols": 1, "a": [[1.0], [2.0], [3.0]] }, { "e": "#N/A" }, "x", 5.0, 6.0])
        );
        assert!(values(&mut b, "no such sheet", "A1", &exprs).is_err());
    }
}
