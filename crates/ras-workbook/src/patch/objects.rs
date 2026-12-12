//! The objects of a sheet's drawing found by what they show (`find`: their name, text, the cell
//! they start in, their order), and duplicated (`duplicate`, Excel's 複製 / `Shape.Duplicate`).
//! The names of objects need not be different: copies keep the name of what they were copied
//! from when it is not one Excel gives (a report can hold many "線吹き出し 2 (枠付き) 117").

use serde_json::Value as Json;

use super::drawing::{drawing_of, first, free_ids, id_of, name_of, object_of, sizes_of, units};
use super::insert::Sheet;
use super::scan::{self, Edits};
use super::{Place, Result};
use crate::{CellRef, RangeRef};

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
    pub id: Option<u32>,
    pub shape: Option<u32>,
}

/// The object of sheet `sheet` that `find` says. An error says why there is none, or lists
/// those that match when there are several (without `nth`).
pub(crate) fn resolve(bytes: &[u8], sheet: &str, find: &Find) -> Result<Found> {
    let drawings = crate::view::Drawings::read(bytes);
    let controls = drawings
        .sheet(sheet)
        .map(crate::view::model_controls)
        .unwrap_or_default();
    resolve_json(&drawings.shapes(sheet), &Json::Array(controls), sheet, find)
}

/// An object `find` looks among: its name, its id (a control's: the number of its shape), its
/// text, the cell of its top left corner.
pub(crate) struct Candidate {
    pub name: String,
    pub id: u32,
    pub control: bool,
    pub text: String,
    pub at: Option<CellRef>,
}

/// [`resolve_in`] among the objects `shapes` and the controls `controls` of the sheet `sheet`
/// (as [`crate::view::shapes_state`] and [`crate::view::controls_state`] give those of a sheet).
fn resolve_json(shapes: &[Json], controls: &Json, sheet: &str, find: &Find) -> Result<Found> {
    let control_text = |name: &str| -> String {
        controls
            .as_array()
            .and_then(|l| l.iter().find(|c| c["name"] == name))
            .and_then(|c| c["text"].as_str().or_else(|| c["caption"].as_str()))
            .unwrap_or_default()
            .to_string()
    };
    let mut all = Vec::new();
    for e in shapes {
        let kind = e["kind"].as_str().unwrap_or_default();
        if kind == "note" || kind == "vml" {
            continue;
        }
        let name = e["name"].as_str().unwrap_or_default().to_string();
        let from = &e["anchor"]["from"];
        let at = match (from[2].as_u64(), from[0].as_u64()) {
            (Some(r), Some(c)) => Some(CellRef::new(r as u32, c as u32)),
            _ => None,
        };
        let control = kind == "control";
        all.push(Candidate {
            text: if control {
                control_text(&name)
            } else {
                e["text"].as_str().unwrap_or_default().to_string()
            },
            id: e["id"].as_u64().unwrap_or(0) as u32,
            name,
            control,
            at,
        });
    }
    resolve_in(&all, sheet, find)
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
        id: (!pick.control).then_some(pick.id),
        shape: pick.control.then_some(pick.id),
    })
}

/// The object `name` (the one of id `id` when given) of sheet `sheet` duplicated, as Excel's
/// 複製 makes it: the copy last in the drawing (in front), with the smallest free ids; named
/// as the original when its name is one of its own (else with Excel's name and the copy's
/// number), or `rename`; at `place`, else 12 points right of and below the original.
/// Controls, charts and SmartArt are not copied here.
pub(super) fn duplicate(
    bytes: &[u8],
    sheet: &str,
    name: &str,
    id: Option<u32>,
    place: Option<&Place>,
    rename: Option<&str>,
) -> Result<Vec<u8>> {
    let missing = || {
        ras_i18n::trf!(
            "シート `{sheet}` に図形・画像 `{name}` がありません",
            "The sheet `{sheet}` has no shape or picture `{name}`"
        )
    };
    let mut s = Sheet::open(bytes, sheet)?;
    let d = drawing_of(&mut s, false)?.ok_or_else(missing)?;
    let doc = d.doc.clone();
    let root = scan::tree(&doc, &[]).ok_or(ras_i18n::tr!(
        "描画のパートを読み取れません",
        "Cannot read the drawing part"
    ))?;
    let all = units(&root);
    let unit = all
        .iter()
        .find(|u| {
            u.anchors.iter().any(|a| match id {
                Some(id) => id_of(&doc, a) == Some(id),
                None => name_of(&doc, a).as_deref() == Some(name),
            })
        })
        .ok_or_else(missing)?;
    let a = unit.anchors[0];
    if unit.anchors.iter().any(|a| first(a, "compatExt").is_some()) {
        return Err(ras_i18n::trf!(
            "`{name}` はコントロールのため、ここでは複製できません（Excel で行ってください）",
            "`{name}` is a control, so it cannot be duplicated here (do it in Excel)"
        ));
    }
    if unit.anchors.len() > 1 || first(a, "graphicFrame").is_some() {
        return Err(ras_i18n::trf!(
            "`{name}` はグラフ・SmartArt などのため、ここでは複製できません（Excel で行ってください）",
            "`{name}` is a chart, SmartArt or the like, so it cannot be duplicated here (do it in Excel)"
        ));
    }
    let obj = object_of(a).ok_or_else(missing)?;
    // Its objects (a group's too) and their new ids.
    let mut prs = Vec::new();
    collect(obj, "cNvPr", &mut prs);
    let fresh = free_ids(&doc, prs.len());
    let mut map = std::collections::HashMap::new();
    for (pr, new) in prs.iter().zip(&fresh) {
        if let Some(old) = pr.attr(&doc, "id").and_then(|v| v.parse::<u32>().ok()) {
            map.insert(old, *new);
        }
    }
    let span = a.span();
    let base = span.start;
    let mut edits = Edits::default();
    for (i, pr) in prs.iter().enumerate() {
        let new_id = fresh[i];
        let tag = pr.open.clone();
        scan::set_attr(&doc, tag.clone(), "id", &new_id.to_string(), &mut edits);
        let old_name = pr.attr(&doc, "name").unwrap_or_default();
        let old_id = pr
            .attr(&doc, "id")
            .and_then(|v| v.parse::<u32>().ok())
            .unwrap_or(0);
        let new_name = if i == 0
            && let Some(r) = rename
        {
            r.to_string()
        } else {
            let holder = owner(obj, pr);
            let element = holder.map(|h| h.local()).unwrap_or("sp");
            let prst = holder
                .and_then(|h| first(h, "prstGeom"))
                .and_then(|g| g.attr(&doc, "prst"))
                .unwrap_or_default();
            let text_box = holder
                .and_then(|h| first(h, "cNvSpPr"))
                .and_then(|c| c.attr(&doc, "txBox"))
                .is_some_and(|v| v == "1" || v == "true");
            match crate::view::default_names::default_base(
                element, &prst, text_box, old_id, &old_name,
            ) {
                Some(b) => format!("{b} {}", new_id - 1),
                None => old_name.clone(),
            }
        };
        if new_name != old_name {
            scan::set_attr(&doc, tag, "name", &new_name, &mut edits);
        }
    }
    // Connectors joined to objects of the copy are joined to their copies.
    let mut joins = Vec::new();
    collect(obj, "stCxn", &mut joins);
    collect(obj, "endCxn", &mut joins);
    for j in joins {
        if let Some(new) = j
            .attr(&doc, "id")
            .and_then(|v| v.parse::<u32>().ok())
            .and_then(|v| map.get(&v))
        {
            scan::set_attr(&doc, j.open.clone(), "id", &new.to_string(), &mut edits);
        }
    }
    // The edits are all within the original's anchor: the copy is its text with them (it ends
    // as far past where it ended as the text grew).
    let whole = edits.apply(&doc);
    let end = span.end + whole.len() - doc.len();
    let copy = whole[base..end].to_string();
    // In front of the others: last in the drawing.
    let root_end = root.inner.end;
    let mut add = Edits::default();
    add.insert(root_end, copy);
    let out_doc = add.apply(&doc);
    // Where it goes.
    let new_id = fresh[0];
    let place = match place {
        Some(p) => p.clone(),
        None => {
            let sizes = sizes_of(bytes, sheet)?;
            let (x, y, ..) = super::drawing::anchor_box(&doc, &sizes, a).ok_or_else(missing)?;
            // 12 points (16 pixels) right and down, from the cell the corner is then in.
            let (c, dx, r, dy) = sizes.marker(x + 16.0, y + 16.0);
            let (_, _, w, h) = super::drawing::anchor_box(&doc, &sizes, a).unwrap_or_default();
            Place::At {
                at: CellRef::new(r, c),
                dx,
                dy,
                width: Some(w - x),
                height: Some(h - y),
            }
        }
    };
    s.put(&d.part, out_doc);
    let out = s.finish(None)?;
    let change = super::ObjectChange {
        id: Some(new_id),
        place: Some(place),
        ..Default::default()
    };
    super::drawing::object(&out, sheet, name, &change)
}

fn collect<'a, 'd>(el: &'a scan::El<'d>, name: &str, out: &mut Vec<&'a scan::El<'d>>) {
    if el.local() == name {
        out.push(el);
    }
    for c in &el.children {
        collect(c, name, out);
    }
}

/// The object (`sp`, `pic`, `grpSp`, ...) whose `cNvPr` is `pr`, in `obj`.
fn owner<'a, 'd>(obj: &'a scan::El<'d>, pr: &scan::El<'d>) -> Option<&'a scan::El<'d>> {
    if obj
        .children
        .iter()
        .find(|c| c.local().starts_with("nv"))
        .and_then(|nv| nv.child("cNvPr"))
        .is_some_and(|p| p.open == pr.open)
    {
        return Some(obj);
    }
    obj.children.iter().find_map(|c| owner(c, pr))
}
