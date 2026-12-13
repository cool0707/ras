//! The names of the workbook as "名前の管理" changes them: defined, changed (renamed, made to
//! refer to something else, given a comment) and deleted: what an edit says, and the names it
//! cannot give.

use super::Result;

/// A name: `scope` the sheet it belongs to (None: the workbook), `refers` what it refers to
/// (`=Sheet1!$A$1:$B$5`, a formula, a constant).
#[derive(Clone, Debug, PartialEq)]
pub struct NameDef {
    pub name: String,
    pub scope: Option<String>,
    pub refers: String,
    pub comment: String,
}

#[derive(Clone, Debug, PartialEq)]
pub enum NameChange {
    /// A new name (`old` None), or the name `old` (name, scope) changed into `new` (its scope
    /// stays, as Excel's 名前の編集 has it).
    Define {
        old: Option<(String, Option<String>)>,
        new: NameDef,
    },
    Delete {
        name: String,
        scope: Option<String>,
    },
}

/// A name Excel takes: a letter, `_` or `\` first, then letters, digits, `_`, `.` and `\`; not
/// a cell's address (A1, R1C1), nor R or C.
pub(super) fn name_ok(name: &str) -> bool {
    super::insert::table_name_ok(name)
}

/// A sheet's `Print_Area` / `Print_Titles` is Excel's own name (`_xlnm.Print_Area`), as Excel
/// takes it when it is defined by that name.
pub(super) fn builtin(change: &NameChange) -> NameChange {
    let own = |name: &str, scope: &Option<String>| -> Option<String> {
        let n = name.trim();
        (scope.is_some()
            && ["Print_Area", "Print_Titles"]
                .iter()
                .any(|b| b.eq_ignore_ascii_case(n)))
        .then(|| {
            format!(
                "_xlnm.{}",
                if n.eq_ignore_ascii_case("Print_Area") {
                    "Print_Area"
                } else {
                    "Print_Titles"
                }
            )
        })
    };
    let mut change = change.clone();
    match &mut change {
        NameChange::Delete { name, scope } => {
            if let Some(n) = own(name, scope) {
                *name = n;
            }
        }
        NameChange::Define { new, .. } => {
            if let Some(n) = own(&new.name, &new.scope) {
                new.name = n;
            }
        }
    }
    change
}

/// What the name `new` refers to as the file writes it (without `=`), once its name and what it
/// refers to are found good.
pub(super) fn checked(new: &NameDef) -> Result<String> {
    let name = new.name.trim();
    if !name_ok(name) {
        return Err(ras_i18n::trf!(
            "名前 `{name}` は使えません（先頭は文字か _ か \\、ほかは文字・数字・_・.・\\ で、セルの番地と同じものは使えません）",
            "The name `{name}` cannot be used (it starts with a letter, _ or \\, the rest are letters, digits, _, . and \\, and it cannot be a cell address)"
        ));
    }
    let body = new.refers.trim();
    let body = body.strip_prefix('=').unwrap_or(body).trim();
    if body.is_empty() || gridcraft_formula::parse(body).is_err() {
        return Err(ras_i18n::trf!(
            "参照範囲 `={body}` が正しくありません",
            "The reference `={body}` is invalid"
        ));
    }
    Ok(gridcraft_xlsx_formulas::fmla::text_to_file(body))
}
