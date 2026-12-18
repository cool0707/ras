//! A sheet drawn again in part (RAS on web): what an edit of the cells changed of the sheets the
//! page was given, for it to draw only that ([`patch`]) instead of taking the whole workbook
//! again.

use std::collections::{BTreeMap, HashMap, HashSet};

use serde_json::{Map, Value as Json, json};

use super::SheetCache;
use crate::book::Book;
use crate::book::cond::CondFx;
use crate::book::live::{Changes, Moved};
use crate::book::view::{Again, SheetDrawn};
use crate::{CellRef, RangeRef};

/// The most cells drawn again in part: an edit that changes more has the sheets drawn again.
pub const MOST: usize = 100_000;
/// (Of cells that only look otherwise, [`Changes::looks`]: little is worked out of each.)
const LOOKS_MOST: usize = 2_000_000;

/// What [`SheetDrawn`] tells of a sheet besides what the page is given.
#[derive(Default)]
pub(crate) struct Meta {
    reach: Option<CellRef>,
    objects: bool,
    /// The cells its objects were drawn from (a chart, a control linked to a cell), by sheet:
    /// when one of them changes, the objects are drawn again (with the sheet).
    reads: Vec<(usize, RangeRef)>,
    /// What its conditional formats give its cells (None: it has none): a cell they give
    /// something else after an edit is drawn again, as the cells that changed are.
    cond: Option<HashMap<(u32, u32), CondFx>>,
}

impl Meta {
    /// (Takes what it keeps out of `drawn`.)
    pub(crate) fn of(drawn: &mut SheetDrawn, conditional: bool) -> Meta {
        Meta {
            reach: drawn.reach,
            objects: drawn.objects,
            reads: std::mem::take(&mut drawn.reads),
            cond: conditional.then(|| std::mem::take(&mut drawn.cond)),
        }
    }
}

/// What the page was given of a sheet: all of it but its cells.
pub(crate) struct Shape {
    head: Map<String, Json>,
    meta: Meta,
}

pub(crate) fn name_of(sheet: &Json) -> String {
    sheet["name"].as_str().unwrap_or_default().to_string()
}

impl Shape {
    pub(crate) fn of(sheet: &Json, meta: Meta) -> Shape {
        let head = sheet
            .as_object()
            .map(|o| {
                o.iter()
                    .filter(|(k, _)| k.as_str() != "cells")
                    .map(|(k, v)| (k.clone(), v.clone()))
                    .collect()
            })
            .unwrap_or_default();
        Shape { head, meta }
    }

    /// What the page was given of the sheet besides its cells, as text (for
    /// [`super::SheetCache::print`]).
    pub(crate) fn printed(&self) -> String {
        format!(
            "{}\n{:?}\n{}\n{:?}",
            serde_json::to_string(&self.head).unwrap_or_default(),
            self.meta.reach.map(|c| (c.row, c.col)),
            self.meta.objects,
            self.meta
                .reads
                .iter()
                .map(|(si, r)| (*si, r.start.row, r.start.col, r.end.row, r.end.col))
                .collect::<Vec<_>>(),
        )
    }

    /// The pages of the sheet worked out again ([`super::pages_again`]): what its objects gave
    /// when it was drawn (the cell they reach to, it has some).
    pub(crate) fn objects_reach(&self) -> (Option<CellRef>, bool) {
        (self.meta.reach, self.meta.objects)
    }

    /// The pages of the sheet, worked out again.
    pub(crate) fn set_pages(&mut self, pages: Json) {
        self.head.insert("pages".into(), pages);
    }

    /// What the conditional formats give the cells is taken from now on (nothing so far, when
    /// the sheet had none).
    pub(crate) fn cond_taken(&mut self) {
        self.meta.cond.get_or_insert_with(HashMap::new);
    }

    fn list(&self, key: &str) -> &[Json] {
        self.head
            .get(key)
            .and_then(Json::as_array)
            .map_or(&[], Vec::as_slice)
    }
}

/// What of a sheet's drawing is not a cell's own nor numbered by the cells (the keys of what
/// [`Book::sheet_view`] gives that are compared as they are).
fn plain_key(key: &str) -> bool {
    !matches!(key, "cells" | "styles" | "formats" | "icons" | "objects")
}

/// What an edit that changed `changes` (the cells written to, those calculated again) changed
/// of the sheets drawn of `book` (those `cache` has), as the page takes it to draw them again
/// in part:
///
/// ```json
/// { "sheets": [{ "name": "Sheet1",
///     "cells": [{ "r": 0, "c": 0, ... }],   // the cells as they are now (as `sheet.cells`)
///     "gone": [[0, 1]],                     // the cells that are no longer drawn
///     "styles": ["..."], "formats": [{}],   // added to the sheet's (the cells refer to them)
///     "icons": {},
///     "head": { "usedRange": "A1:B2" } }] } // what else of the sheet differs, by its key
/// ```
///
/// Cells that were only given other formats ([`Changes::looks`]) are told by `restyled` in
/// place of `cells`: four numbers for each, its row, its column and the numbers of its style and
/// of its format (`s` and `fm` of a cell; 0: none), `[0, 0, 3, 1, 0, 1, 3, 1]`. Those the page
/// has keep what else they have; the others are cells with nothing but formats.
///
/// The cells are those that changed and those the conditional formats of their sheets give
/// something else since (a rule may read any cell).
///
/// The objects of a sheet are drawn again, and given whole in `head` (`objects`), when a cell
/// they are drawn from changed (a chart, a control linked to a cell), when its rows or columns
/// were given other sizes, and for the sheets `redraw` names (their controls are in another
/// state: `controls`, as [`super::data_with`] takes it). The pictures they add to those the page
/// has come with them:
///
/// ```json
/// { "sheets": [...], "images": ["data:..."], "imagesFrom": 3 }
/// ```
///
/// None when the page has to take the sheets again ([`live_data`]): too many cells, everything
/// calculated again, objects to draw without the file they are read from.
pub fn patch(
    book: &mut Book,
    limits: Option<(u32, u32)>,
    cache: &mut SheetCache,
    changes: &Changes,
    controls: Option<&Json>,
    redraw: &[String],
) -> Result<Option<Json>, String> {
    if changes.all {
        return Ok(None);
    }
    let name = |book: &Book, si: &usize| book.sheet_name(*si).unwrap_or_default().to_string();
    // (The sheets whose objects the edit changed, with those the caller tells.)
    let mut redrawn: Vec<String> = redraw.to_vec();
    redrawn.extend(changes.objects.iter().map(|si| name(book, si)));
    // Cells inserted and deleted: what the page has of their sheets moved as they moved, their
    // objects drawn again (they moved with the cells), and what else they have.
    let Some(shifted) = shift_cache(book, cache, &changes.moves) else {
        return Ok(None);
    };
    redrawn.extend(shifted.iter().cloned());
    let redraw = &redrawn[..];
    // (What the conditional formats of the sheets whose rules changed give the cells: taken
    // again.)
    let cond: Vec<String> = changes.cond.iter().map(|si| name(book, si)).collect();
    cache.cond_taken(&cond);
    let Some(mut patch) = cells_patch(book, limits, cache, changes, controls, redraw)? else {
        return Ok(None);
    };
    // (Before the cells: the page moves those it has first.)
    if let Some(sheets) = patch["sheets"].as_array_mut() {
        for name in &shifted {
            let list: Vec<Json> = changes
                .moves
                .iter()
                .filter(|m| book.sheet_name(m.sheet()) == Some(name.as_str()))
                .map(Moved::json)
                .collect();
            if let Some(sheet) = sheets.iter_mut().find(|s| s["name"] == name.as_str()) {
                sheet["shift"] = Json::Array(list);
            }
        }
    }
    // What the page has of the sheets besides their cells, and of the workbook itself.
    // (Cells moved: the rules of any sheet may refer to them.)
    let heads = match changes.moves.is_empty() {
        true => changes.heads.clone(),
        false => (0..book.sheet_count()).collect(),
    };
    if !heads.is_empty() {
        let heads = super::heads_of(book, &heads);
        put_heads(&mut patch, cache, &heads);
    }
    // (The people of a comment: a comment written adds its author.)
    if !heads.is_empty() {
        patch["book"]["people"] = book.people();
    }
    if changes.names || !changes.moves.is_empty() {
        patch["book"]["names"] = super::names_of(book);
    }
    // (Any edit of the cells may make or break a loop of formulas.)
    if !changes.cells.is_empty() || !changes.written.is_empty() || changes.names {
        patch["book"]["circular"] = super::circular_of(book);
    }
    if changes.book {
        let protection = crate::patch::book_protection(book.workbook());
        patch["book"]["protection"] = protection.unwrap_or(Json::Null);
        patch["book"]["calculation"] = crate::patch::calculation_of(book);
    }
    Ok(Some(patch))
}

/// Moves what `cache` has of the sheets whose cells moved (cells inserted or deleted, rows
/// sorted: `moves`, in their order) as the page moves what it has: the cells kept whole, where the conditional
/// formats were found to give something. The names of those sheets the page has; None when
/// one of them is drawn only in part (the cells moved in from past where it is drawn are not
/// the page's): the sheets are then taken again.
fn shift_cache(book: &Book, cache: &mut SheetCache, moves: &[Moved]) -> Option<Vec<String>> {
    let mut names: Vec<String> = Vec::new();
    for m in moves {
        let name = book.sheet_name(m.sheet())?.to_string();
        let Some(shape) = cache.shapes.get(&name) else {
            continue;
        };
        if shape.head.get("truncated") == Some(&Json::Bool(true)) {
            return None;
        }
        if !names.contains(&name) {
            names.push(name);
        }
    }
    for m in moves {
        let Some(name) = book.sheet_name(m.sheet()) else {
            continue;
        };
        let mover = m.mover();
        if let Some(cond) = cache
            .shapes
            .get_mut(name)
            .and_then(|shape| shape.meta.cond.as_mut())
        {
            *cond = cond
                .drain()
                .filter_map(|((r, c), fx)| {
                    let to = mover(CellRef::new(r, c))?;
                    Some(((to.row, to.col), fx))
                })
                .collect();
        }
        // (Cells written as text as they were drawn: the sheet is drawn again when it is
        // taken again, not read here, megabytes for a large sheet.)
        if cache.sheets.get(name).is_some_and(super::is_written) {
            cache.sheets.remove(name);
        }
        if let Some(Json::Array(cells)) = cache
            .sheets
            .get_mut(name)
            .and_then(|whole| whole.get_mut("cells"))
        {
            shift_cells(cells, m);
        }
    }
    Some(names)
}

/// The cells of a sheet (by rows, as the page has them) moved as `m` moves them: those it
/// deletes are no longer there.
pub(crate) fn shift_cells(cells: &mut Vec<Json>, m: &Moved) {
    let mover = m.mover();
    let at = |c: &Json| {
        CellRef::new(
            c["r"].as_u64().unwrap_or(0) as u32,
            c["c"].as_u64().unwrap_or(0) as u32,
        )
    };
    cells.retain_mut(|cell| match mover(at(cell)) {
        Some(to) => {
            cell["r"] = to.row.into();
            cell["c"] = to.col.into();
            true
        }
        None => false,
    });
    // (Cells of some columns moved down or up, rows sorted: no longer by rows.)
    if m.reorders() {
        cells.sort_by_cached_key(|c| {
            let a = at(c);
            (a.row, a.col)
        });
    }
}

/// [`patch`] of the cells that changed (and of the objects drawn again).
fn cells_patch(
    book: &mut Book,
    limits: Option<(u32, u32)>,
    cache: &mut SheetCache,
    changes: &Changes,
    controls: Option<&Json>,
    redraw: &[String],
) -> Result<Option<Json>, String> {
    let (rows, cols) = limits.unwrap_or((crate::book::MAX_ROWS, crate::book::MAX_COLS));
    let looks = changes.looks;
    let most = if looks { LOOKS_MOST } else { MOST };
    // The cells that changed, by sheet (those that can be drawn).
    // (Lists by rows, each cell once when [`counted`]: a range is thousands of cells, mostly the
    // only one of its sheet.)
    let mut by_sheet: BTreeMap<usize, Vec<(u32, u32)>> = BTreeMap::new();
    let counted = |by_sheet: &mut BTreeMap<usize, Vec<(u32, u32)>>| {
        let mut count = 0usize;
        for list in by_sheet.values_mut() {
            list.sort_unstable();
            list.dedup();
            count += list.len();
        }
        count
    };
    let mut count = 0usize;
    // How far the sheets are drawn, now or before (the rows and columns past it have no cells
    // to draw: whole rows and columns given a format reach to the end of the sheet).
    let mut ends: HashMap<usize, (u32, u32)> = HashMap::new();
    for (si, range) in &changes.cells {
        let (rows, cols) = if range.count() <= 4096 {
            (rows, cols)
        } else {
            *ends.entry(*si).or_insert_with(|| {
                let name = book.sheet_name(*si).unwrap_or_default().to_string();
                let shape = cache.shapes.get(&name);
                let was = |key: &str| {
                    shape
                        .and_then(|s| s.head.get(key))
                        .and_then(Json::as_u64)
                        .unwrap_or(0) as u32
                };
                let reach = shape.and_then(|s| s.meta.reach);
                let now = book.drawn_end(*si, rows, cols, reach);
                (
                    was("rows").max(now.row + 1).min(rows),
                    was("cols").max(now.col + 1).min(cols),
                )
            })
        };
        if range.start.row >= rows || range.start.col >= cols {
            continue;
        }
        let end = CellRef::new(range.end.row.min(rows - 1), range.end.col.min(cols - 1));
        let cells =
            (u64::from(end.row - range.start.row) + 1) * (u64::from(end.col - range.start.col) + 1);
        if cells > most as u64 {
            return Ok(None);
        }
        let list = by_sheet.entry(*si).or_default();
        list.reserve(cells as usize);
        for row in range.start.row..=end.row {
            list.extend((range.start.col..=end.col).map(|col| (row, col)));
        }
        count += cells as usize;
        // (Ranges may be over one another: the cells counted once.)
        if count > most {
            count = counted(&mut by_sheet);
            if count > most {
                return Ok(None);
            }
        }
    }
    counted(&mut by_sheet);
    // The sheets whose objects are drawn again.
    let mut objects: HashSet<usize> = HashSet::new();
    // The rows or columns of a sheet given other sizes: what tells them is drawn again (no cell
    // is); its objects stand elsewhere (and are sized otherwise), drawn again.
    for si in &changes.sized {
        let name = book.sheet_name(*si).unwrap_or_default();
        if cache.shapes.get(name).is_some_and(|s| s.meta.objects) {
            objects.insert(*si);
        }
        by_sheet.entry(*si).or_default();
    }
    // The rows or columns of a sheet given other formats: what tells them is drawn again.
    for si in &changes.styled {
        by_sheet.entry(*si).or_default();
    }
    // An object drawn from a cell that changed is drawn again, with its sheet.
    let read = |(si, range): &(usize, RangeRef)| {
        changes
            .cells
            .iter()
            .any(|(ci, c)| ci == si && c.intersects(range))
    };
    // (Not when the cells only look otherwise: an object is drawn from what they hold and
    // show.)
    for si in 0..book.sheet_count() {
        let name = book.sheet_name(si).unwrap_or_default();
        let Some(shape) = cache.shapes.get(name) else {
            continue;
        };
        if redraw.iter().any(|r| r == name) || (!looks && shape.meta.reads.iter().any(read)) {
            objects.insert(si);
        }
    }
    for si in &objects {
        by_sheet.entry(*si).or_default();
    }
    // What the conditional formats give the cells now: a rule may read any cell, of any sheet
    // (what the cells hold, not how they look), and the rules may be others.
    if (!changes.cells.is_empty() && !looks) || !changes.cond.is_empty() {
        let limit = RangeRef::new(CellRef::new(0, 0), CellRef::new(rows - 1, cols - 1));
        for si in 0..book.sheet_count() {
            let name = book.sheet_name(si).unwrap_or_default().to_string();
            let Some(was) = cache.shapes.get(&name).and_then(|s| s.meta.cond.as_ref()) else {
                continue;
            };
            let now = book.cond_shown(si, limit);
            let list = by_sheet.entry(si).or_default();
            for at in was.keys().chain(now.keys()) {
                if was.get(at) != now.get(at) {
                    list.push(*at);
                }
            }
            if list.is_empty()
                && !changes.sized.contains(&si)
                && !changes.styled.contains(&si)
                && !objects.contains(&si)
            {
                by_sheet.remove(&si);
            }
            if counted(&mut by_sheet) > MOST {
                return Ok(None);
            }
            if let Some(shape) = cache.shapes.get_mut(&name) {
                shape.meta.cond = Some(now);
            }
        }
    }
    let mut out: Vec<Json> = Vec::new();
    let mut done: HashSet<String> = HashSet::new();
    // (What the objects are drawn with: the numbers of the pictures and of the markers the
    // page has.)
    let parted = cache.parted.clone();
    for (si, cells) in &by_sheet {
        let name = book.sheet_name(*si).unwrap_or_default().to_string();
        // (Not drawn yet: the page takes it whole later, as it is then.)
        let Some(shape) = cache.shapes.get(&name) else {
            continue;
        };
        let list: Vec<CellRef> = cells.iter().map(|(r, c)| CellRef::new(*r, *c)).collect();
        let icons = shape
            .head
            .get("icons")
            .and_then(Json::as_object)
            .cloned()
            .unwrap_or_default();
        // (Its objects drawn again: how far they reach is theirs now.)
        let with_objects = objects.contains(si);
        let again = Again {
            cells: &list,
            styles: shape.list("styles"),
            formats: shape.list("formats"),
            icons: &icons,
            objects: shape.meta.objects && !with_objects,
            reach: if with_objects { None } else { shape.meta.reach },
            cond: shape.meta.cond.as_ref(),
            looks,
        };
        let drawing = with_objects.then(|| crate::book::view::Drawing {
            controls,
            ids: &parted.ids,
            images: &parted.images,
            rows: None,
        });
        // (The cells written as text as they are drawn, as those of the sheet were: thousands
        // of cells when a formula many others read changes. Not when the sheet is kept as
        // values, into which the cells are put.)
        let written =
            cache.written && !looks && cache.sheets.get(&name).is_none_or(super::is_written);
        let mut drawn =
            book.sheet_drawn(*si, rows, cols, drawing.as_ref(), Some(&again), written)?;
        let meta = with_objects.then(|| Meta::of(&mut drawn, false));
        let present_written = std::mem::take(&mut drawn.present);
        let Json::Object(mut sheet) = drawn.sheet else {
            return Ok(None);
        };
        let objects_now = if with_objects {
            sheet.remove("objects")
        } else {
            None
        };
        let take = |sheet: &mut Map<String, Json>, key: &str| match sheet.remove(key) {
            Some(Json::Array(list)) => list,
            _ => Vec::new(),
        };
        let (now, now_text) = match sheet.remove("cells") {
            Some(Json::Array(list)) => (list, None),
            Some(Json::String(text)) if written => (Vec::new(), Some(text)),
            _ => (Vec::new(), None),
        };
        let styles = take(&mut sheet, "styles");
        let formats = take(&mut sheet, "formats");
        let icons_now = match sheet.remove("icons") {
            Some(Json::Object(o)) => o,
            _ => Map::new(),
        };
        let at = |c: &Json| {
            (
                c["r"].as_u64().unwrap_or(0) as u32,
                c["c"].as_u64().unwrap_or(0) as u32,
            )
        };
        let number = |v: &Json| v.as_u64().unwrap_or(0) as u32;
        // (Both by rows: the cells asked for that are not among those drawn.)
        let present: Vec<(u32, u32)> = if now_text.is_some() {
            present_written
        } else if looks {
            now.chunks_exact(4)
                .map(|c| (number(&c[0]), number(&c[1])))
                .collect()
        } else {
            now.iter().map(at).collect()
        };
        let mut drawn = present.iter().peekable();
        let gone: Vec<(u32, u32)> = cells
            .iter()
            .filter(|p| {
                while drawn.next_if(|k| k < p).is_some() {}
                drawn.peek() != Some(p)
            })
            .copied()
            .collect();
        let Some(shape) = cache.shapes.get_mut(&name) else {
            continue;
        };
        let (styles_from, formats_from) = (shape.list("styles").len(), shape.list("formats").len());
        let new_styles: Vec<Json> = styles.iter().skip(styles_from).cloned().collect();
        let new_formats: Vec<Json> = formats.iter().skip(formats_from).cloned().collect();
        let new_icons: Map<String, Json> = icons_now
            .iter()
            .filter(|(k, _)| !icons.contains_key(*k))
            .map(|(k, v)| (k.clone(), v.clone()))
            .collect();
        // What else differs of the sheet.
        let mut head = Map::new();
        for (key, value) in sheet {
            if plain_key(&key) && shape.head.get(&key) != Some(&value) {
                head.insert(key, value);
            }
        }
        if let Some(meta) = meta {
            shape.meta.objects = meta.objects;
            shape.meta.reach = meta.reach;
            shape.meta.reads = meta.reads;
        }
        if let Some(now) = objects_now
            && shape.head.get("objects") != Some(&now)
        {
            head.insert("objects".into(), now);
        }
        // Kept as the page has the sheet now.
        for (key, value) in &head {
            shape.head.insert(key.clone(), value.clone());
        }
        shape.head.insert("styles".into(), Json::Array(styles));
        shape.head.insert("formats".into(), Json::Array(formats));
        shape.head.insert("icons".into(), Json::Object(icons_now));
        // (Cells written as text as they were drawn: the sheet is drawn again when it is taken
        // again, not read here, megabytes for a large sheet.)
        if cache.sheets.get(&name).is_some_and(super::is_written) {
            cache.sheets.remove(&name);
        }
        if let Some(Json::Object(whole)) = cache.sheets.get_mut(&name) {
            for key in ["styles", "formats", "icons"] {
                whole.insert(key.into(), shape.head[key].clone());
            }
            for (key, value) in &head {
                whole.insert(key.clone(), value.clone());
            }
            if let Some(Json::Array(all)) = whole.get_mut("cells") {
                if looks {
                    restyle_cells(all, &now, &gone);
                } else {
                    put_cells(all, &now, &gone);
                }
            }
        }
        done.insert(name.clone());
        // (Put together of what there is: `json!` would copy the cells.)
        let mut sheet = Map::new();
        sheet.insert("name".into(), Json::String(name));
        let cells = if looks { "restyled" } else { "cells" };
        sheet.insert(
            cells.into(),
            match now_text {
                Some(text) => Json::String(text),
                None => Json::Array(now),
            },
        );
        sheet.insert("gone".into(), json!(gone));
        sheet.insert("stylesFrom".into(), styles_from.into());
        sheet.insert("styles".into(), Json::Array(new_styles));
        sheet.insert("formatsFrom".into(), formats_from.into());
        sheet.insert("formats".into(), Json::Array(new_formats));
        sheet.insert("icons".into(), Json::Object(new_icons));
        sheet.insert("head".into(), Json::Object(head));
        out.push(Json::Object(sheet));
    }
    // What the input rules give of the cells, of any sheet (a list may be on another one): the
    // values of their lists, the cells they do not allow.
    if !by_sheet.is_empty() && !looks {
        let rules = crate::book::rules::validations_by_sheet(book.workbook());
        let rules = Some(&rules).filter(|r| !r.is_empty());
        for si in 0..book.sheet_count() {
            let name = book.sheet_name(si).unwrap_or_default().to_string();
            let Some(shape) = cache.shapes.get_mut(&name) else {
                continue;
            };
            // (A sheet whose rules were all taken away: no lists any more.)
            let (lists, invalid) = match rules.and_then(|r| r.get(&name)) {
                Some(list) => (
                    book.rules_view(si, &name, list),
                    book.invalid_cells(si, list),
                ),
                None if shape.head.contains_key("lists") => (Vec::new(), Vec::new()),
                None => continue,
            };
            let mut head = Map::new();
            for (key, value) in [
                ("lists", Json::Array(lists)),
                ("invalid", Json::Array(invalid)),
            ] {
                if shape.head.get(key) != Some(&value) {
                    shape.head.insert(key.into(), value.clone());
                    head.insert(key.into(), value);
                }
            }
            if head.is_empty() {
                continue;
            }
            match out.iter_mut().find(|s| s["name"] == name.as_str()) {
                Some(s) => {
                    if let Some(h) = s["head"].as_object_mut() {
                        h.extend(head);
                    }
                }
                None => out.push(json!({ "name": name, "head": head })),
            }
        }
    }
    let mut patch = json!({ "sheets": out });
    let (from, images) = super::new_images(&parted);
    if !images.is_empty() {
        patch["images"] = json!(images);
        patch["imagesFrom"] = json!(from);
    }
    Ok(Some(patch))
}

/// Puts into `patch` (what [`patch`] gave after an edit) what the page has of the sheets
/// besides their cells that the edit changed (`heads`, [`crate::view::heads_of`]): told in
/// `head` as what else differs of them is.
pub fn put_heads(patch: &mut Json, cache: &mut SheetCache, heads: &[(String, Map<String, Json>)]) {
    for (name, now) in heads {
        let Some(shape) = cache.shapes.get_mut(name) else {
            continue;
        };
        let mut head = Map::new();
        for (key, value) in now {
            if shape.head.get(key).unwrap_or(&Json::Null) == value {
                continue;
            }
            head.insert(key.clone(), value.clone());
            let whole = cache.sheets.get_mut(name).and_then(Json::as_object_mut);
            // (Not there is not shown, or not protected.)
            if value.is_null() {
                shape.head.remove(key);
                if let Some(whole) = whole {
                    whole.remove(key);
                }
            } else {
                shape.head.insert(key.clone(), value.clone());
                if let Some(whole) = whole {
                    whole.insert(key.clone(), value.clone());
                }
            }
        }
        if head.is_empty() {
            continue;
        }
        let Some(sheets) = patch["sheets"].as_array_mut() else {
            continue;
        };
        match sheets.iter_mut().find(|s| s["name"] == name.as_str()) {
            Some(s) => {
                if let Some(h) = s["head"].as_object_mut() {
                    h.extend(head);
                }
            }
            None => sheets.push(json!({ "name": name, "head": head })),
        }
    }
}

/// `all` (the cells of a sheet, by rows) with the cells `now` (by rows too) as they are now and
/// without the cells `gone`: in one pass over them.
fn put_cells(all: &mut Vec<Json>, now: &[Json], gone: &[(u32, u32)]) {
    let at = |c: &Json| {
        (
            c["r"].as_u64().unwrap_or(0) as u32,
            c["c"].as_u64().unwrap_or(0) as u32,
        )
    };
    // (A few cells in a large sheet: each in its place.)
    if now.len() + gone.len() <= 8 {
        for p in gone {
            if let Ok(i) = all.binary_search_by_key(p, at) {
                all.remove(i);
            }
        }
        for cell in now {
            match all.binary_search_by_key(&at(cell), at) {
                Ok(i) => all[i] = cell.clone(),
                Err(i) => all.insert(i, cell.clone()),
            }
        }
        return;
    }
    let gone: HashSet<(u32, u32)> = gone.iter().copied().collect();
    let mut out = Vec::with_capacity(all.len() + now.len());
    let mut new = now.iter().peekable();
    for old in all.drain(..) {
        let key = at(&old);
        while let Some(cell) = new.next_if(|c| at(c) < key) {
            out.push(cell.clone());
        }
        match new.next_if(|c| at(c) == key) {
            Some(cell) => out.push(cell.clone()),
            None if gone.contains(&key) => {}
            None => out.push(old),
        }
    }
    out.extend(new.cloned());
    *all = out;
}

/// `all` (the cells of a sheet, by rows) with the cells of `restyled` (fours of numbers, by rows
/// too: row, column, style, format) given their styles and formats, those of them it has not
/// being cells with nothing else, and without the cells `gone`.
fn restyle_cells(all: &mut Vec<Json>, restyled: &[Json], gone: &[(u32, u32)]) {
    let at = |c: &Json| {
        (
            c["r"].as_u64().unwrap_or(0) as u32,
            c["c"].as_u64().unwrap_or(0) as u32,
        )
    };
    let number = |v: &Json| v.as_u64().unwrap_or(0) as u32;
    let key = |c: &[Json]| (number(&c[0]), number(&c[1]));
    let set = |cell: &mut Json, c: &[Json]| {
        let Some(o) = cell.as_object_mut() else {
            return;
        };
        for (name, v) in [("s", &c[2]), ("fm", &c[3])] {
            if number(v) == 0 {
                o.remove(name);
            } else if let Some(was) = o.get_mut(name) {
                *was = v.clone();
            } else {
                o.insert(name.into(), v.clone());
            }
        }
    };
    let fresh = |c: &[Json]| {
        let mut cell = json!({ "r": c[0], "c": c[1] });
        set(&mut cell, c);
        cell
    };
    let gone: HashSet<(u32, u32)> = gone.iter().copied().collect();
    let mut out = Vec::with_capacity(all.len() + restyled.len() / 4);
    let mut new = restyled.chunks_exact(4).peekable();
    for mut old in all.drain(..) {
        let k = at(&old);
        while let Some(c) = new.next_if(|c| key(c) < k) {
            out.push(fresh(c));
        }
        match new.next_if(|c| key(c) == k) {
            Some(c) => {
                set(&mut old, c);
                out.push(old);
            }
            None if gone.contains(&k) => {}
            None => out.push(old),
        }
    }
    out.extend(new.map(fresh));
    *all = out;
}

/// [`super::data_cached`] of a workbook kept open after an edit that changed `changes`, when
/// [`patch`] gives None: the sheets that can be taken again (`cache`) and that the edit left as
/// they were are, the others are drawn again.
pub fn live_data(
    book: &mut Book,
    file: &str,
    limits: Option<(u32, u32)>,
    controls: Option<&Json>,
    cache: &mut SheetCache,
    changes: &Changes,
) -> Result<Json, String> {
    let changed: HashSet<String> = changes
        .cells
        .iter()
        .map(|(si, _)| *si)
        .chain(changes.sized.iter().copied())
        .chain(changes.styled.iter().copied())
        .chain(changes.objects.iter().copied())
        .chain(changes.heads.iter().copied())
        .chain(changes.moves.iter().map(Moved::sheet))
        .filter_map(|si| book.sheet_name(si).map(str::to_string))
        .collect();
    cache.reuse = if changes.all {
        HashSet::new()
    } else {
        cache
            .sheets
            .keys()
            .filter(|name| !changed.contains(*name))
            .cloned()
            .collect()
    };
    super::data_cached(book, file, limits, None, controls, Some(cache))
}
