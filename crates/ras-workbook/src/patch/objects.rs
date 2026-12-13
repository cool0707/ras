//! The objects of a sheet's drawing found by what they show (`find`: their name, text, the cell
//! they start in, their order). The names of objects need not be different: copies keep the name
//! of what they were copied from when it is not one Excel gives (a report can hold many
//! "線吹き出し 2 (枠付き) 117").

use super::{ObjectId, Result, ShapeId};
use crate::{CellRef, RangeRef};
use serde_json::Value as Json;

/// Which object of the sheet an edit is for, when its name does not say (all that are given
/// must hold): its name, a text it shows, the cell its top left corner is in, a range that
/// cell is in, and which of those that match (1 from the first in the drawing's order).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Find {
    pub name: Option<String>,
    pub text: Option<String>,
    pub at: Option<CellRef>,
    pub within: Option<RangeRef>,
    pub nth: Option<usize>,
}

impl Find {
    /// `find` of an edit: `{ "name", "text", "at", "in", "nth" }` (one at least).
    pub(super) fn of_json(v: &Json) -> Result<Find> {
        let Some(o) = v.as_object() else {
            return Err(ras_i18n::tr!(
                "`find` は {\"name\", \"text\", \"at\", \"in\", \"nth\"} のオブジェクトで指定してください",
                "`find` must be an object of {\"name\", \"text\", \"at\", \"in\", \"nth\"}"
            )
            .into());
        };
        let text = |k: &str| o.get(k).and_then(Json::as_str).map(str::to_string);
        let range = |k: &str| -> Result<Option<RangeRef>> {
            match o.get(k).and_then(Json::as_str) {
                None => Ok(None),
                Some(t) => RangeRef::parse(&t.replace('$', ""))
                    .map(Some)
                    .ok_or_else(|| {
                        ras_i18n::trf!(
                            "`find.{k}` のセル `{t}` を読み取れません",
                            "Cannot read the cell `{t}` of `find.{k}`"
                        )
                    }),
            }
        };
        let at = range("at")?;
        if at.is_some_and(|r| !r.is_single()) {
            return Err(ras_i18n::tr!(
                "`find.at` はセル 1 つで指定してください（範囲は `in`）",
                "`find.at` must be one cell (use `in` for a range)"
            )
            .into());
        }
        let nth = match o.get("nth") {
            None | Some(Json::Null) => None,
            Some(v) => Some(v.as_u64().filter(|n| *n >= 1).ok_or(ras_i18n::tr!(
                "`find.nth` は 1 以上の整数で指定してください",
                "`find.nth` must be a whole number from 1"
            ))? as usize),
        };
        let find = Find {
            name: text("name").filter(|n| !n.is_empty()),
            text: text("text").filter(|t| !t.is_empty()),
            at: at.map(|r| r.start),
            within: range("in")?,
            nth,
        };
        if find == Find::default() {
            return Err(ras_i18n::tr!(
                "`find` に `name`・`text`・`at`・`in`・`nth` のどれかを指定してください",
                "Give `find` one of `name`, `text`, `at`, `in`, `nth`"
            )
            .into());
        }
        Ok(find)
    }
}

/// What `find` found: the object's name, its id in the drawing (a drawing object) or the
/// number of its shape (a control).
#[derive(Debug)]
pub(crate) struct Found {
    pub name: String,
    pub id: Option<ObjectId>,
    pub shape: Option<ShapeId>,
}

/// An object `find` looks among: its name, its id, the control it is the mirror of (the number
/// of the control's shape), its text, the cell of its top left corner.
pub(crate) struct Candidate {
    pub name: String,
    pub id: ObjectId,
    pub control: Option<ShapeId>,
    pub text: String,
    pub at: Option<CellRef>,
}

/// The object of `all` (those of the sheet `sheet`, in their order) that `find` says.
pub(crate) fn resolve_in(all: &[Candidate], sheet: &str, find: &Find) -> Result<Found> {
    let hits: Vec<&Candidate> = all
        .iter()
        .filter(|c| {
            find.name
                .as_ref()
                .is_none_or(|n| c.name.to_lowercase() == n.to_lowercase())
        })
        .filter(|c| {
            find.text
                .as_ref()
                .is_none_or(|t| c.text.contains(t.as_str()))
        })
        .filter(|c| find.at.is_none_or(|a| c.at == Some(a)))
        .filter(|c| {
            find.within
                .is_none_or(|r| c.at.is_some_and(|a| r.contains(a)))
        })
        .collect();
    let describe = |c: &Candidate| {
        let at = c.at.map(|a| a.a1()).unwrap_or_default();
        let text: String = c.text.chars().take(20).collect();
        ras_i18n::trf!(
            "「{}」（左上 {at}、文字「{text}」）",
            "\"{}\" (top left {at}, text \"{text}\")",
            c.name
        )
    };
    let pick = match (find.nth, hits.len()) {
        (_, 0) => {
            return Err(ras_i18n::trf!(
                "シート `{sheet}` に、`find` に合う図形・画像・コントロールがありません",
                "The sheet `{sheet}` has no shape, picture or control that matches `find`"
            ));
        }
        (Some(n), len) if n > len => {
            return Err(ras_i18n::trf!(
                "`find` に合うものは {len} 個で、`nth` の {n} 個目はありません",
                "{len} objects match `find`: there is no {n}th"
            ));
        }
        (Some(n), _) => hits[n - 1],
        (None, 1) => hits[0],
        (None, len) => {
            let list: Vec<String> = hits.iter().take(10).map(|c| describe(c)).collect();
            return Err(ras_i18n::trf!(
                "`find` に合うものが {len} 個あります。`text`・`at`・`in` で絞るか、`nth` で何個目かを指定してください: {}",
                "{len} objects match `find`; narrow it with `text`, `at` or `in`, or say which with `nth`: {}",
                list.join("、")
            ));
        }
    };
    Ok(Found {
        name: pick.name.clone(),
        id: pick.control.is_none().then_some(pick.id),
        shape: pick.control,
    })
}
