//! `ras book view`: a workbook drawn as a grid, the way Excel shows it, in one HTML page — for
//! people working without Excel. The cells a run changed are marked when another workbook is
//! given to compare with. The editor shows the same page in a panel.

use std::cell::{Cell, RefCell};

use serde_json::{Value as Json, json};

use crate::book::Book;
use crate::book::view::Drawing;
use crate::diff::{self, Diff};

mod again;
pub mod chart;
mod controls;
pub(crate) mod default_names;
pub mod drawing;
mod emf;
mod shape_menu;
#[cfg(test)]
pub(crate) mod tests;
pub(crate) mod xml;

#[cfg(test)]
pub(crate) use again::shift_cells;
pub use again::{MOST as PATCH_MOST, live_data, patch, put_heads};
pub use drawing::Parts;

/// The drawings of a workbook file (the objects drawn over its sheets, its controls, its
/// notes): the file read into umya-spreadsheet's model without the cells of its sheets
/// (`read_reader_without_cells`). What the objects of a file are drawn and listed from.
#[derive(Default)]
pub struct Drawings {
    /// None for a file that cannot be read.
    model: Option<umya_spreadsheet::Workbook>,
    theme: std::collections::HashMap<String, String>,
}

impl Drawings {
    /// Those of the workbook file `data` (the bytes of an .xlsx / .xlsm).
    pub fn read(data: &[u8]) -> Drawings {
        let model =
            umya_spreadsheet::reader::xlsx::read_reader_without_cells(std::io::Cursor::new(data))
                .ok();
        let theme = model
            .as_ref()
            .map(umya_spreadsheet::Workbook::theme_colors)
            .unwrap_or_default();
        Drawings { model, theme }
    }

    /// The sheet named `sheet`.
    pub(crate) fn sheet(&self, sheet: &str) -> Option<&umya_spreadsheet::Worksheet> {
        self.model.as_ref()?.sheet_by_name(sheet).ok()
    }
}

/// The controls of the sheets `sheets` of the workbook file `data` (its bytes), as the stand-in
/// for Excel takes them: `{ sheet: [{ name, activex, type, caption, value, ... }] }`.
pub fn controls_state(data: &[u8], sheets: &[String]) -> Json {
    let drawings = Drawings::read(data);
    let mut out = serde_json::Map::new();
    for sheet in sheets {
        let list = drawings
            .sheet(sheet)
            .map(model_controls)
            .unwrap_or_default();
        out.insert(sheet.clone(), Json::Array(list));
    }
    Json::Object(out)
}

/// The controls of the sheet `ws` of a workbook's model, as [`controls_state`] gives those
/// of a sheet of a file.
pub(crate) fn model_controls(ws: &umya_spreadsheet::Worksheet) -> Vec<Json> {
    controls::model_state(ws)
}

/// What Excel names and draws an object its VBA adds (`default_names::added`): `{ geom, ja, en }`.
pub fn added_object(kind: &str) -> Option<serde_json::Value> {
    default_names::added(kind)
        .map(|(geom, ja, en)| serde_json::json!({ "geom": geom, "ja": ja, "en": en }))
}

/// The size of a picture in pixels of 96 dpi, as Excel sizes it (None for what is not one).
pub fn picture_size(data: &[u8]) -> Option<(f64, f64)> {
    crate::patch::picture_size(data)
}

/// The drawing objects (pictures, shapes, charts; not the controls) of the sheets `sheets` of the
/// workbook file `data`, as the stand-in for Excel lists them in `Shapes`:
/// `{ sheet: [{ name, kind, fillPicture, hidden, macro, text, from, to, anchor, items }] }`
/// (`anchor`: `{ from, to, ext, pos }` as the file has it, in EMU; an object of a group has its
/// `part` of the group's box instead).
pub fn shapes_state(data: &[u8], sheets: &[String]) -> Json {
    let drawings = Drawings::read(data);
    let mut out = serde_json::Map::new();
    for sheet in sheets {
        out.insert(sheet.clone(), Json::Array(drawings.shapes(sheet)));
    }
    Json::Object(out)
}

impl Drawings {
    /// The drawing objects of the sheet named `sheet`, as [`shapes_state`] gives those of a
    /// sheet.
    pub(crate) fn shapes(&self, sheet: &str) -> Vec<Json> {
        match self.sheet(sheet) {
            Some(ws) => drawing::model_shapes(ws, &self.theme),
            None => Vec::new(),
        }
    }
}

const CSS: &str = include_str!("view/view.css");
/// The script of the page: one function, written in pieces by what they do (`view/js/`, read in
/// the order of their numbers). Each piece goes on from the one before; none stands alone.
const JS: &str = concat!(
    include_str!("view/js/01-grid.js"),
    include_str!("view/js/02-formula.js"),
    include_str!("view/js/02-selection.js"),
    include_str!("view/js/03-entry.js"),
    include_str!("view/js/04-edits.js"),
    include_str!("view/js/05-objects.js"),
    include_str!("view/js/06-pane.js"),
    include_str!("view/js/06-pivot.js"),
    include_str!("view/js/07-menus.js"),
    include_str!("view/js/08-formats.js"),
    include_str!("view/js/09-rules.js"),
    include_str!("view/js/10-ribbon.js"),
    include_str!("view/js/11-headers.js"),
    include_str!("view/js/12-move.js"),
    include_str!("view/js/13-cells.js"),
    include_str!("view/js/14-outline.js"),
    include_str!("view/js/15-charts.js"),
    include_str!("view/js/16-data.js"),
    include_str!("view/js/17-print.js"),
    include_str!("view/js/18-keys.js"),
    include_str!("view/js/18-diffrows.js"),
    include_str!("view/js/19-customui.js"),
    include_str!("view/js/20-refresh.js"),
);
const CHART_JS: &str = include_str!("view/chart.js");

/// What the page draws: the sheets of `book` (named `file`), with its objects, its rules and
/// its names as its model has them, and, with `changes`, what differs from another workbook.
pub fn data(
    book: &mut Book,
    file: &str,
    limits: Option<(u32, u32)>,
    changes: Option<(&str, &Diff)>,
) -> Result<Json, String> {
    data_with(book, file, limits, changes, None)
}

/// `data`, with the controls holding what `controls` gives them (by sheet name: the values the
/// stand-in for Excel holds of the controls while the program runs, `Controls::apply`).
pub fn data_with(
    book: &mut Book,
    file: &str,
    limits: Option<(u32, u32)>,
    changes: Option<(&str, &Diff)>,
    controls: Option<&Json>,
) -> Result<Json, String> {
    data_cached(book, file, limits, changes, controls, None)
}

/// The key of the values of the controls (by sheet name) under which the stand-in for Excel
/// passes on the sheets of the project's workbook whose objects the program changed, as its
/// workbook counts them ([`Book::objects_edited`]: `[{ "sheet": name, "edits": how many times
/// }]`): a name no sheet can have. For a page that draws a workbook read from what the
/// program's wrote ([`mark_edited`]), and to tell which sheets to draw the objects of again.
pub const EDITS_KEY: &str = "[edits]";

/// Tells `book`, read from what the program's workbook wrote, the sheets that one changed the
/// objects of (`controls`: what the stand-in gave, with [`EDITS_KEY`]): they are drawn from
/// `book`'s model, not from the file the page has the drawings of.
pub fn mark_edited(book: &mut Book, controls: Option<&Json>) {
    let names: Vec<String> = controls
        .and_then(|c| c.get(EDITS_KEY))
        .and_then(Json::as_array)
        .map(|l| {
            l.iter()
                .filter_map(|e| e["sheet"].as_str().map(str::to_string))
                .collect()
        })
        .unwrap_or_default();
    let known = book.objects_edited();
    let new: Vec<String> = names
        .into_iter()
        .filter(|n| !known.iter().any(|(k, _)| k == n))
        .collect();
    book.mark_objects(&new);
}

/// The sheets drawn before (what [`data_cached`] gives of each, by name), to be taken again
/// for those an edit left as they were.
#[derive(Default)]
pub struct SheetCache {
    /// The sheets of the workbook drawn last that can be taken again: those whose drawing
    /// depends on nothing but their cells (no objects, no conditional formats).
    pub sheets: std::collections::HashMap<String, Json>,
    /// Of them, those to take again now.
    pub reuse: std::collections::HashSet<String>,
    /// What the page was given of each sheet drawn, for giving it only what an edit of the
    /// cells changes of it ([`patch`]).
    pub(crate) shapes: std::collections::HashMap<String, again::Shape>,
    /// The sheets that can be taken again are not copied into `sheets` when they are drawn:
    /// the caller gives them once it has written the data ([`SheetCache::keep_lent`]), as they
    /// are in it.
    lend: bool,
    /// The names of the sheets to be given so.
    lent: Vec<String>,
    /// What the sheets drawn last share (the numbers of the pictures and of the SVG markers):
    /// the objects of a sheet drawn again in part ([`patch`]) go on from there.
    pub(crate) parted: std::rc::Rc<Parted>,
    /// The cells of the sheets drawn are written as JSON text as they are drawn, not as values
    /// ([`RAW_CELLS`]): the data is then written with [`json_text`].
    pub written: bool,
}

impl SheetCache {
    /// A cache of sheets, which keeps the sheets given to it
    /// after the data was written ([`SheetCache::keep_lent`]) instead of copies of them.
    pub fn lending() -> SheetCache {
        SheetCache {
            lend: true,
            written: true,
            ..Default::default()
        }
    }

    /// A cache of sheets whose cells are written as JSON text as they are drawn
    /// ([`SheetCache::written`]).
    pub fn written() -> SheetCache {
        SheetCache {
            written: true,
            ..Default::default()
        }
    }

    /// Makes it keep copies of the sheets given to it again (as [`SheetCache::default`]), once
    /// those it lent were taken back ([`SheetCache::keep_lent`]): for what draws the workbook
    /// next, which does not give them back.
    pub fn stop_lending(&mut self) {
        self.lend = false;
        self.lent.clear();
    }

    /// Takes out of `data` (what [`data_cached`] gave with this cache, once it is written) the
    /// sheets that can be taken again: kept, they are not copied.
    pub fn keep_lent(&mut self, data: &mut Json) {
        let names = std::mem::take(&mut self.lent);
        let Some(sheets) = data.get_mut("sheets").and_then(Json::as_array_mut) else {
            return;
        };
        for sheet in sheets {
            let name = again::name_of(sheet);
            if names.contains(&name) {
                self.sheets.insert(name, sheet.take());
            }
        }
    }

    /// A print of what the page was given of the sheets drawn (all of each but its cells: its
    /// styles and formats by their numbers, its sizes, its objects; and how many pictures):
    /// two drawings of the same file with the same print are the same to what is drawn again
    /// in part of them ([`patch`]). RAS on web tells with it that the workbook its macros'
    /// worker drew ahead is the one its page shows.
    pub fn print(&self) -> String {
        let mut names: Vec<&String> = self.shapes.keys().collect();
        names.sort();
        // (FNV-1a, 64 bits.)
        let mut hash: u64 = 0xcbf2_9ce4_8422_2325;
        let mut feed = |bytes: &[u8]| {
            for b in bytes {
                hash = (hash ^ u64::from(*b)).wrapping_mul(0x0000_0100_0000_01b3);
            }
        };
        for name in &names {
            feed(name.as_bytes());
            feed(&[0]);
            feed(self.shapes[*name].printed().as_bytes());
            feed(&[0]);
        }
        let images = self.parted.images.borrow().count();
        format!(
            "{}:{}:{}:{hash:016x}",
            names.len(),
            images,
            self.parted.ids.get()
        )
    }

    /// The sheets given their first conditional formats by an edit (by name): what the formats
    /// give their cells is told from now on, the cells they give something drawn again.
    pub fn cond_taken(&mut self, names: &[String]) {
        for name in names {
            if let Some(shape) = self.shapes.get_mut(name) {
                shape.cond_taken();
            }
        }
    }
}

/// The names of `book` as the page lists them (the `names` of [`data`]).
pub fn names_of(book: &Book) -> Json {
    Json::Array(book.names_listed())
}

/// [`data_with`], taking the sheets of `cache` it says to take again (as drawn of the
/// same workbook before an edit that left them as they were), and keeping in it those that can
/// be taken again next time.
pub fn data_cached(
    book: &mut Book,
    file: &str,
    limits: Option<(u32, u32)>,
    changes: Option<(&str, &Diff)>,
    controls: Option<&Json>,
    cache: Option<&mut SheetCache>,
) -> Result<Json, String> {
    data_parted(book, file, limits, changes, controls, cache, None)
}

/// What the sheets of a workbook drawn in parts share: the numbers of the pictures and of the
/// SVG markers ([`data_first`], then [`sheets_part`]).
#[derive(Default)]
pub struct Parted {
    ids: Cell<usize>,
    images: RefCell<drawing::Images>,
    /// The pictures given so far.
    given: Cell<usize>,
}

/// The pictures of `parted` not given yet: `(the number of the first, them)`.
pub(crate) fn new_images(parted: &Parted) -> (usize, Vec<String>) {
    let from = parted.given.get();
    let images = parted.images.borrow();
    let list = images.since(from).to_vec();
    parted.given.set(images.count());
    (from, list)
}

/// [`data_cached`] of the sheet `first` only: the others as they are before they are read
/// (`pending`, with no cells), to draw the workbook sooner. [`sheets_part`] gives them then.
/// `rows`: of the sheet `first`, only the cells of these rows (first and last, in their
/// order; [`Book::first_rows`]), the others to be given in part ([`patch`]).
#[allow(clippy::too_many_arguments)]
pub fn data_first(
    book: &mut Book,
    file: &str,
    limits: Option<(u32, u32)>,
    controls: Option<&Json>,
    cache: Option<&mut SheetCache>,
    first: &str,
    parted: &std::rc::Rc<Parted>,
    rows: Option<&[(u32, u32)]>,
) -> Result<Json, String> {
    let mut data = data_parted(
        book,
        file,
        limits,
        None,
        controls,
        cache,
        Some((first, parted, rows)),
    )?;
    data["images"] = json!(new_images(parted).1);
    Ok(data)
}

/// The pages of the sheets drawn last (those `cache` holds, as [`data_first`],
/// [`sheets_part`] and [`data_cached`] drew them) worked out again, after the widths of the
/// fonts' digits were given (`crate::book::set_font_digits`): `{ name: pages }`, for the page
/// to take in place of those it was given (the cells are not drawn again). The sheets `cache`
/// keeps to take again get them too.
pub fn pages_again(book: &mut Book, cache: &mut SheetCache) -> Result<Json, String> {
    let mut out = serde_json::Map::new();
    let mut names: Vec<String> = cache.shapes.keys().cloned().collect();
    names.sort();
    for name in names {
        let Some(si) = book.sheet_index(&name) else {
            continue;
        };
        let Some(shape) = cache.shapes.get_mut(&name) else {
            continue;
        };
        let (reach, objects) = shape.objects_reach();
        let pages = book
            .sheet_pages(si, reach, objects)
            .map_err(|e| e.to_string())?
            .unwrap_or(Json::Null);
        shape.set_pages(pages.clone());
        if let Some(kept) = cache.sheets.get_mut(&name) {
            kept["pages"] = pages.clone();
        }
        out.insert(name, pages);
    }
    Ok(Json::Object(out))
}

/// The sheets `names` of a workbook drawn first with [`data_first`] (as it gives them):
/// `{ sheets, images, imagesFrom }`, with the pictures they add to those given before. Those
/// that can be taken again are kept in `cache`.
pub fn sheets_part(
    book: &mut Book,
    limits: Option<(u32, u32)>,
    controls: Option<&Json>,
    cache: Option<&mut SheetCache>,
    names: &[String],
    parted: &std::rc::Rc<Parted>,
) -> Result<Json, String> {
    let (rows, cols) = limits.unwrap_or((crate::book::MAX_ROWS, crate::book::MAX_COLS));
    let drawing = Drawing {
        controls,
        ids: &parted.ids,
        images: &parted.images,
        rows: None,
    };
    let mut sheets = Vec::new();
    let mut kept = Vec::new();
    let mut metas = Vec::new();
    for si in 0..book.sheet_count() {
        let name = book.sheet_name(si).unwrap_or_default().to_string();
        if !names.contains(&name) {
            continue;
        }
        let written = cache.as_deref().is_some_and(|c| c.written);
        let mut drawn = book.sheet_drawn(si, rows, cols, Some(&drawing), None, written)?;
        metas.push(again::Meta::of(
            &mut drawn,
            book.has_conditional_formats(si),
        ));
        let sheet = drawn.sheet;
        if sheet["objects"].as_array().is_none_or(Vec::is_empty)
            && !book.has_conditional_formats(si)
        {
            kept.push((name, sheet.clone()));
        }
        sheets.push((si, sheet));
    }
    decorate(book, &mut sheets);
    if let Some(c) = cache {
        c.parted = parted.clone();
        c.sheets.extend(kept);
        for ((_, sheet), meta) in sheets.iter().zip(metas) {
            c.shapes
                .insert(again::name_of(sheet), again::Shape::of(sheet, meta));
        }
    }
    let (from, images) = new_images(parted);
    let sheets: Vec<Json> = sheets.into_iter().map(|(_, s)| s).collect();
    let mut out = json!({ "images": images, "imagesFrom": from });
    // (Put in as they are: written into the object above, every cell would be copied.)
    out["sheets"] = Json::Array(sheets);
    Ok(out)
}

/// The sheet [`data_first`] draws: its name, what the sheets drawn share, and the rows drawn of
/// it (`None`: all).
type First<'a> = (&'a str, &'a std::rc::Rc<Parted>, Option<&'a [(u32, u32)]>);

#[allow(clippy::too_many_arguments)]
fn data_parted(
    book: &mut Book,
    file: &str,
    limits: Option<(u32, u32)>,
    changes: Option<(&str, &Diff)>,
    controls: Option<&Json>,
    mut cache: Option<&mut SheetCache>,
    first: Option<First<'_>>,
) -> Result<Json, String> {
    let (rows, cols) = limits.unwrap_or((crate::book::MAX_ROWS, crate::book::MAX_COLS));
    let shared = first.map_or_else(
        || std::rc::Rc::new(Parted::default()),
        |(_, p, _)| p.clone(),
    );
    // (The sheet drawn first in part: `data_first`.)
    let window = first.and_then(|(_, _, w)| w);
    let drawing = Drawing {
        controls,
        ids: &shared.ids,
        images: &shared.images,
        rows: window,
    };
    let mut sheets = Vec::new();
    let mut kept = std::collections::HashMap::new();
    let mut lent: Vec<String> = Vec::new();
    // (What drawing each again in part needs; None: not drawn, its tab only.)
    let mut metas: Vec<Option<again::Meta>> = Vec::new();
    for si in 0..book.sheet_count() {
        let name = book.sheet_name(si).unwrap_or_default().to_string();
        if first.is_some_and(|(f, _, _)| f != name) {
            // (Not read yet: its tab only.)
            sheets.push((si, book.sheet_stub(si)));
            metas.push(None);
            continue;
        }
        let again = cache
            .as_deref_mut()
            .filter(|c| c.reuse.contains(&name))
            .and_then(|c| c.sheets.remove(&name));
        let sheet = match again {
            // (One taken again has no objects and no conditional formats.)
            Some(sheet) => {
                metas.push(Some(again::Meta::default()));
                sheet
            }
            None => {
                let written = cache.as_deref().is_some_and(|c| c.written);
                let mut drawn = book.sheet_drawn(si, rows, cols, Some(&drawing), None, written)?;
                metas.push(Some(again::Meta::of(
                    &mut drawn,
                    book.has_conditional_formats(si),
                )));
                drawn.sheet
            }
        };
        // (A sheet with objects has numbers of the workbook's images and of the objects in it;
        // one with conditional formats may show what other sheets hold. One drawn in part lacks
        // cells.)
        if let Some(c) = cache.as_deref()
            && window.is_none()
            && sheet["objects"].as_array().is_none_or(Vec::is_empty)
            && !book.has_conditional_formats(si)
        {
            if c.lend {
                lent.push(name);
            } else {
                kept.insert(name, sheet.clone());
            }
        }
        sheets.push((si, sheet));
    }
    decorate(book, &mut sheets);
    if let Some(c) = cache {
        c.parted = shared.clone();
        c.sheets = kept;
        c.lent = lent;
        c.reuse.clear();
        c.shapes = sheets
            .iter()
            .zip(metas)
            .filter_map(|((_, sheet), meta)| {
                Some((again::name_of(sheet), again::Shape::of(sheet, meta?)))
            })
            .collect();
    }
    let sheets: Vec<Json> = sheets.into_iter().map(|(_, s)| s).collect();
    let diff = changes.map(|(before, d)| {
        let mut by_sheet = serde_json::Map::new();
        for c in &d.cells {
            let side = |s: &Option<diff::Side>| {
                s.as_ref()
                    .map(diff::Side::shown)
                    .unwrap_or_else(|| ras_i18n::tr!("（空）", "(empty)").into())
            };
            let list = by_sheet.entry(c.sheet.clone()).or_insert_with(|| json!([]));
            if let Some(list) = list.as_array_mut() {
                // (`bt` / `at`: the values as shown, for the rows of the differences; `bf`: the
                // formula before.)
                let plain = |s: &Option<diff::Side>| s.as_ref().map(diff::Side::plain).unwrap_or_default();
                let mut x = json!({ "a": c.at.a1(), "before": side(&c.before), "after": side(&c.after), "bt": plain(&c.before), "at": plain(&c.after) });
                if let Some(f) = c.before.as_ref().and_then(|s| s.formula.as_ref()) {
                    x["bf"] = json!(f);
                }
                // (Moved by rows or columns inserted or deleted: where it was.)
                if let Some(f) = c.from {
                    x["from"] = json!(f.a1());
                }
                list.push(x);
            }
        }
        // The rows and columns inserted and deleted, by sheet, for the headers of the grid:
        // `{ c: columns, ins, at, n, text, removed: [[address, before]] }` (`at` 0-based, in the
        // workbook shown).
        let mut lines = serde_json::Map::new();
        let texts = diff::structure_lines(d);
        for (s, text) in d.structure.iter().zip(&texts) {
            if let diff::Structure::Lines {
                sheet,
                columns,
                inserted,
                at,
                count,
                from,
                removed,
            } = s
            {
                let list = lines.entry(sheet.clone()).or_insert_with(|| json!([]));
                if let Some(list) = list.as_array_mut() {
                    let removed: Vec<Json> = removed
                        .iter()
                        .take(500)
                        .map(|(a, s)| json!([a.a1(), diff::Side::shown(s), s.plain()]))
                        .collect();
                    list.push(json!({ "c": columns, "ins": inserted, "at": at, "n": count, "from": from, "text": text, "removed": removed }));
                }
            }
        }
        // The sheets added: their rows are all new.
        let added: Vec<&String> = d
            .structure
            .iter()
            .filter_map(|s| match s {
                diff::Structure::SheetAdded(n) => Some(n),
                _ => None,
            })
            .collect();
        json!({ "before": before, "structure": texts, "changes": by_sheet, "lines": lines, "added": added })
    });
    // The names defined, for the name box and "ジャンプ" (F5): those of a sheet with its name,
    // with their comments ("名前の管理").
    let names = book.names_listed();
    // The other workbooks it links to, with their state (データ > リンクの編集): 0 up to date,
    // 1 not found, 3 not read again.
    let external: Vec<Json> = book
        .link_sources()
        .into_iter()
        .map(|p| json!({ "path": p, "status": book.link_status(&p) }))
        .collect();
    // (Drawn in parts: those given with the sheets drawn.)
    let images = match first {
        Some(_) => Json::Null,
        None => {
            let mut images = shared.images.borrow_mut();
            let list = images.take();
            shared.given.set(images.count());
            json!(list)
        }
    };
    // ブックの保護 (シート構成): `{ structure, password }`.
    let protection = crate::patch::book_protection(book.workbook());
    let circular = circular_of(book);
    let shape_colors = new_shape_colors(&book.workbook().theme_colors());
    let mut data = json!({ "file": file, "names": names, "externalLinks": external, "protection": protection, "circular": circular, "diff": diff, "active": Json::Null, "images": images, "newShape": shape_colors, "people": book.people(), "calculation": crate::patch::calculation_of(book) });
    // (Put in as they are: written into the object above, every cell would be copied.)
    data["sheets"] = Json::Array(sheets);
    Ok(data)
}

/// The colors of a shape put on a sheet of a workbook of the theme `theme` (as its style gives
/// them: filled with accent1 and lined with it shaded, a line or a connector in accent1), for
/// the page to draw it with as it is put: `{ fill, line, connector }`.
fn new_shape_colors(theme: &std::collections::HashMap<String, String>) -> Json {
    use umya_spreadsheet::drawingml::color::modified;
    let accent = theme.get("accent1").map_or("4472C4", String::as_str);
    let shaded = modified(accent, &[("shade".to_string(), 0.15)]);
    let accent = format!("#{accent}");
    json!({ "fill": accent, "line": shaded.unwrap_or_else(|| accent.clone()), "connector": accent })
}

/// The circular references of the workbook, for the status bar (循環参照: B1): `[sheet, cell]`
/// for each, the sheet by its name and the cell as A1 ([`Book::circular_references`]).
pub(crate) fn circular_of(book: &mut Book) -> Json {
    let list: Vec<Json> = book
        .circular_references()
        .into_iter()
        .map(|(si, at)| json!([book.sheet_name(si).unwrap_or_default(), at.a1()]))
        .collect();
    Json::Array(list)
}

/// What the page has of the sheets besides their cells and objects ([`decorate`]): their
/// conditional formats as "ルールの管理" lists them (`condRules`), their input rules (`lists`,
/// and the cells they do not allow, `invalid`), their headings hidden, an advanced filter in
/// place, their protection.
fn decorate(book: &mut Book, sheets: &mut [(usize, Json)]) {
    let rules = crate::book::rules::validations_by_sheet(book.workbook());
    let hidden = crate::patch::hidden_headings(book.workbook());
    let advanced = crate::patch::advanced_sheets(book.workbook());
    let protections = crate::patch::protections(book.workbook());
    for (si, sheet) in sheets.iter_mut() {
        let si = *si;
        let name = sheet["name"].as_str().unwrap_or_default().to_string();
        let cond = book.cond_rules(si);
        if !cond.is_empty() {
            sheet["condRules"] = Json::Array(cond);
        }
        // (With the cells with values the input rules do not allow, "無効データのマーク".)
        if let Some(list) = rules.get(&name) {
            sheet["lists"] = Json::Array(book.rules_view(si, &name, list));
            sheet["invalid"] = Json::Array(book.invalid_cells(si, list));
        }
        if hidden.contains(&name) {
            sheet["headings"] = json!(false);
        }
        if advanced.contains(&name) {
            sheet["advancedFilter"] = json!(true);
        }
        if let Some(p) = protections.get(&name) {
            sheet["protection"] = p.clone();
        }
    }
}

/// What a page has of the sheets `sheets` besides their cells, for those an edit changed
/// ([`put_heads`]): `headings` (false, or null: shown), `protection` (null: none) and
/// `condRules` (null: none), as [`data`] gives them.
pub fn heads_of(book: &mut Book, sheets: &[usize]) -> Vec<(String, serde_json::Map<String, Json>)> {
    let hidden = crate::patch::hidden_headings(book.workbook());
    let protections = crate::patch::protections(book.workbook());
    sheets
        .iter()
        .map(|&si| {
            let name = book.sheet_name(si).unwrap_or_default().to_string();
            let mut head = serde_json::Map::new();
            let headings = match hidden.contains(&name) {
                true => Json::Bool(false),
                false => Json::Null,
            };
            head.insert("headings".into(), headings);
            let protection = protections.get(&name).cloned().unwrap_or(Json::Null);
            head.insert("protection".into(), protection);
            let cond = book.cond_rules(si);
            let cond = match cond.is_empty() {
                true => Json::Null,
                false => Json::Array(cond),
            };
            head.insert("condRules".into(), cond);
            (name, head)
        })
        .collect()
}

/// The icons of the icon sets as the grid draws them, for the menu and the dialogs of
/// conditional formats: `{ set: [SVG, ...] }`, from the icon of the lowest values.
pub fn icon_sets() -> Json {
    use crate::book::cond::{ICON_SETS, icon_svg};
    Json::Object(
        ICON_SETS
            .iter()
            .map(|(set, n)| {
                let icons: Vec<Json> = (0..*n)
                    .filter_map(|i| icon_svg(set, i))
                    .map(Json::from)
                    .collect();
                (set.to_string(), Json::Array(icons))
            })
            .collect(),
    )
}

/// The functions the stand-in works out, for completing formulas typed into the grid:
/// `[name, signature, description]` by name.
pub fn functions() -> Json {
    let mut list: Vec<(&str, &str, &str)> = gridcraft_functions::all()
        .iter()
        .map(|f| (f.name, f.signature, f.description))
        .collect();
    // Those the evaluator works out itself (they take references, names, LAMBDAs).
    for name in gridcraft_calc::SPECIAL_FUNCTIONS {
        if gridcraft_functions::lookup(name).is_some() {
            continue;
        }
        let (sig, desc) = SPECIAL
            .iter()
            .find(|(n, _, _)| n == name)
            .map(|(_, s, d)| (*s, *d))
            .unwrap_or(("", ""));
        list.push((name, sig, desc));
    }
    list.sort_by_key(|f| f.0);
    list.dedup_by_key(|f| f.0);
    Json::Array(
        list.into_iter()
            .map(|(name, sig, desc)| {
                let sig = if sig.is_empty() {
                    format!("{name}(...)")
                } else {
                    sig.to_string()
                };
                json!([name, sig, desc])
            })
            .collect(),
    )
}

const DESCRIPTIONS_JA: &str = include_str!("view/functions/descriptions_ja.tsv");
const ARGS_JA: &str = include_str!("view/functions/args_ja.tsv");
const CHOICES: &str = include_str!("view/functions/choices.tsv");

/// The lines of a table of `view/functions/` (not those of its comments), split at the tabs.
fn table(text: &str) -> impl Iterator<Item = Vec<&str>> {
    text.lines()
        .filter(|l| !l.is_empty() && !l.starts_with('#'))
        .map(|l| l.split('\t').collect())
}

/// What the page completes formulas with, in the display language: `functions` (as
/// [`functions`], the descriptions and the names of the arguments in Japanese when it is
/// Japanese) and `fnChoices` (the values an argument takes, `{ "MATCH:2": [[value, what]],
/// "@basis": [...] }`: the list shown at the argument).
pub fn put_functions(data: &mut Json) {
    let ja = ras_i18n::is_ja();
    let mut list = functions();
    // (The choices of an argument by its name, `@basis`, for each function that has one of that
    // name: by the English signatures, before they are put in Japanese.)
    let mut by_name: Vec<(String, String)> = Vec::new();
    for f in list.as_array().into_iter().flatten() {
        let (Some(name), Some(sig)) = (f[0].as_str(), f[1].as_str()) else {
            continue;
        };
        let inner = sig
            .find('(')
            .zip(sig.rfind(')'))
            .map(|(a, b)| &sig[a + 1..b])
            .unwrap_or("");
        for (i, a) in inner.split(',').enumerate() {
            let a = a.trim().trim_start_matches('[').trim_end_matches(']');
            by_name.push((format!("{name}:{i}"), format!("@{a}")));
        }
    }
    if ja {
        let desc: std::collections::HashMap<&str, &str> = table(DESCRIPTIONS_JA)
            .filter(|r| r.len() == 2)
            .map(|r| (r[0], r[1]))
            .collect();
        let args: std::collections::HashMap<&str, &str> = table(ARGS_JA)
            .filter(|r| r.len() == 2)
            .map(|r| (r[0], r[1]))
            .collect();
        for f in list.as_array_mut().into_iter().flatten() {
            let name = f[0].as_str().unwrap_or_default().to_string();
            if let Some(d) = desc.get(name.as_str()) {
                f[2] = json!(d);
            }
            if let Some(sig) = f[1].as_str() {
                f[1] = json!(signature_in(sig, &args));
            }
        }
    }
    let mut choices = serde_json::Map::new();
    for r in table(CHOICES).filter(|r| r.len() == 4) {
        let entry = choices.entry(r[0].to_string()).or_insert_with(|| json!([]));
        if let Json::Array(a) = entry {
            a.push(json!([r[1], if ja { r[2] } else { r[3] }]));
        }
    }
    for (key, at) in by_name {
        if !choices.contains_key(&key)
            && let Some(c) = choices.get(&at).cloned()
        {
            choices.insert(key, c);
        }
    }
    choices.retain(|k, _| !k.starts_with('@'));
    data["functions"] = list;
    data["fnChoices"] = Json::Object(choices);
}

/// A signature (`VLOOKUP(lookup_value, table_array, ...)`) with the names of its arguments
/// from `names` (a number at the end of a name, the brackets of one that may be left out,
/// stay).
fn signature_in(sig: &str, names: &std::collections::HashMap<&str, &str>) -> String {
    let (Some(open), Some(close)) = (sig.find('('), sig.rfind(')')) else {
        return sig.to_string();
    };
    let args: Vec<String> = sig[open + 1..close]
        .split(',')
        .map(|a| {
            let a = a.trim();
            let (lead, rest) = a.split_at(a.len() - a.trim_start_matches('[').len());
            let inner = rest.trim_end_matches(']');
            let tail = &rest[inner.len()..];
            let base = inner.trim_end_matches(|c: char| c.is_ascii_digit());
            let digits = &inner[base.len()..];
            match names.get(base) {
                Some(n) => format!("{lead}{n}{digits}{tail}"),
                None => a.to_string(),
            }
        })
        .collect();
    format!("{}{})", &sig[..=open], args.join(", "))
}

/// The signatures of the functions the evaluator works out itself, as Excel's help gives them.
const SPECIAL: &[(&str, &str, &str)] = &[
    (
        "AGGREGATE",
        "AGGREGATE(function_num, options, ref1, [ref2], ...)",
        "Returns an aggregate in a list or database, optionally ignoring hidden rows and errors.",
    ),
    (
        "AREAS",
        "AREAS(reference)",
        "Returns the number of areas in a reference.",
    ),
    (
        "BYCOL",
        "BYCOL(array, lambda)",
        "Applies a LAMBDA to each column and returns an array of the results.",
    ),
    (
        "BYROW",
        "BYROW(array, lambda)",
        "Applies a LAMBDA to each row and returns an array of the results.",
    ),
    (
        "CELL",
        "CELL(info_type, [reference])",
        "Returns information about the formatting, location or contents of a cell.",
    ),
    (
        "COLUMN",
        "COLUMN([reference])",
        "Returns the column number of a reference.",
    ),
    (
        "FORMULATEXT",
        "FORMULATEXT(reference)",
        "Returns the formula at the given reference as text.",
    ),
    (
        "INDIRECT",
        "INDIRECT(ref_text, [a1])",
        "Returns the reference specified by a text string.",
    ),
    (
        "ISFORMULA",
        "ISFORMULA(reference)",
        "Returns TRUE if the reference is to a cell that contains a formula.",
    ),
    (
        "ISOMITTED",
        "ISOMITTED(argument)",
        "Checks whether an argument of a LAMBDA is missing.",
    ),
    (
        "ISREF",
        "ISREF(value)",
        "Returns TRUE if the value is a reference.",
    ),
    (
        "LAMBDA",
        "LAMBDA([parameter1, ...], calculation)",
        "Creates a function that can be called with arguments.",
    ),
    (
        "LET",
        "LET(name1, name_value1, calculation_or_name2, ...)",
        "Assigns names to calculation results.",
    ),
    (
        "MAKEARRAY",
        "MAKEARRAY(rows, cols, lambda)",
        "Returns an array of the given size, its values worked out by a LAMBDA.",
    ),
    (
        "MAP",
        "MAP(array1, lambda_or_array2, ...)",
        "Returns an array of the values of the arrays mapped by a LAMBDA.",
    ),
    (
        "OFFSET",
        "OFFSET(reference, rows, cols, [height], [width])",
        "Returns a reference offset from a given reference.",
    ),
    (
        "PHONETIC",
        "PHONETIC(reference)",
        "Extracts the phonetic (furigana) characters from a text string.",
    ),
    (
        "REDUCE",
        "REDUCE([initial_value], array, lambda)",
        "Reduces an array to an accumulated value by applying a LAMBDA to each value.",
    ),
    (
        "ROW",
        "ROW([reference])",
        "Returns the row number of a reference.",
    ),
    (
        "SCAN",
        "SCAN([initial_value], array, lambda)",
        "Applies a LAMBDA to each value of an array and returns the values in between.",
    ),
    (
        "SHEET",
        "SHEET([value])",
        "Returns the sheet number of the referenced sheet.",
    ),
    (
        "SHEETS",
        "SHEETS([reference])",
        "Returns the number of sheets in a reference.",
    ),
    (
        "SUBTOTAL",
        "SUBTOTAL(function_num, ref1, [ref2], ...)",
        "Returns a subtotal in a list or database.",
    ),
    (
        "TEXT",
        "TEXT(value, format_text)",
        "Formats a number and converts it to text.",
    ),
    (
        "TRIMRANGE",
        "TRIMRANGE(range, [trim_rows], [trim_cols])",
        "Leaves out the empty rows and columns at the edges of a range.",
    ),
];

fn escape(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// What the `cells` of a sheet are when they were written as JSON text as they were drawn (a
/// sheet of a [`SheetCache::written`]): this, then the text. Drawing a large sheet so takes a
/// fraction of what it takes to make each cell a JSON value and write them (megabytes of data
/// for the page of a workbook of 20,000 rows), and keeping it a fraction of what keeping them
/// takes. [`json_text`] writes the data with them; [`is_written`] tells such a sheet.
pub const RAW_CELLS: &str = "\u{1}ras-cells\u{1}";

/// The text of the cells of `sheet` written as they were drawn ([`RAW_CELLS`]).
fn written_cells(cells: &Json) -> Option<&str> {
    cells.as_str()?.strip_prefix(RAW_CELLS)
}

/// Whether the cells of `sheet` were written as JSON text as it was drawn ([`RAW_CELLS`]).
pub fn is_written(sheet: &Json) -> bool {
    sheet.get("cells").and_then(written_cells).is_some()
}

/// `data` as JSON text, the cells of its sheets written as they were drawn ([`RAW_CELLS`])
/// put in as they are. (Anything else as `serde_json` writes it.)
pub fn json_text(data: &Json) -> String {
    let mut out = Vec::with_capacity(1 << 12);
    write_json(&mut out, data);
    String::from_utf8(out).unwrap_or_default()
}

fn write_json(out: &mut Vec<u8>, v: &Json) {
    match v {
        Json::Array(list) => {
            out.push(b'[');
            for (i, x) in list.iter().enumerate() {
                if i > 0 {
                    out.push(b',');
                }
                write_json(out, x);
            }
            out.push(b']');
        }
        Json::Object(map) => {
            out.push(b'{');
            for (i, (k, x)) in map.iter().enumerate() {
                if i > 0 {
                    out.push(b',');
                }
                let _ = serde_json::to_writer(&mut *out, k);
                out.push(b':');
                match (k.as_str(), written_cells(x)) {
                    ("cells", Some(text)) => out.extend_from_slice(text.as_bytes()),
                    _ => write_json(out, x),
                }
            }
            out.push(b'}');
        }
        _ => {
            let _ = serde_json::to_writer(&mut *out, v);
        }
    }
}

/// The page for `data`: everything in one file (no network, no other files).
pub fn page(data: &Json) -> String {
    page_of_text(
        &json_text(data),
        data["file"].as_str().unwrap_or("workbook"),
    )
}

/// [`page`] of the data as JSON text (`data`), for the workbook file `file`. The data is in a
/// JSON script element the page reads with `JSON.parse` (quicker than a script that is the
/// object: a large workbook's data is megabytes).
pub fn page_of_text(data: &str, file: &str) -> String {
    let (head, tail) = page_parts(file);
    let mut out = String::with_capacity(head.len() + data.len() + tail.len() + 64);
    out.push_str(&head);
    out.push_str(&embedded(data));
    out.push_str(&tail);
    out
}

/// The data as JSON text (`data`) as it goes into the page's JSON script element:
/// `</script>` (or `<!--`) inside the data would end the element. `<` is only ever in the
/// JSON's strings, where `\u003c` is the same.
pub fn embedded(data: &str) -> String {
    data.replace("</", "\\u003c/").replace("<!--", "\\u003c!--")
}

/// [`page_of_text`] in two parts, before and after the data ([`embedded`]): for a page that puts
/// megabytes of data in it itself, not read again and copied here (RAS on web).
pub fn page_parts(file: &str) -> (String, String) {
    let title = escape(file);
    // The display language: the page's script shows its UI in it (`<html lang>`), and the CSS picks the UI
    // fonts by it.
    let lang = ras_i18n::lang().tag();
    let name_label = ras_i18n::tr!("名前ボックス", "Name Box");
    let name_tip = ras_i18n::tr!(
        "セル番地や名前を入力して Enter で移動します（Ctrl+G でジャンプ）",
        "Type a cell address or a name and press Enter to go there (Ctrl+G to jump)"
    );
    let head = format!(
        "<!doctype html>\n<html lang=\"{lang}\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<title>{title}</title>\n<style>\n{CSS}</style>\n</head>\n<body>\n\
         <div id=\"ribbon\"></div>\n<div id=\"note\" hidden></div>\n\
         <div id=\"bar\"><input id=\"name\" type=\"text\" list=\"names\" autocomplete=\"off\" spellcheck=\"false\" aria-label=\"{name_label}\" title=\"{name_tip}\"><datalist id=\"names\"></datalist><div id=\"fxbox\"><span id=\"fxlabel\" aria-hidden=\"true\"><svg viewBox=\"0 0 16 16\" width=\"16\" height=\"16\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"1\" stroke-linecap=\"round\" stroke-linejoin=\"round\"><path d=\"M10.5 3.2c-.8-.9-2.4-.6-2.7.9L6.2 11.9c-.3 1.5-1.9 1.8-2.7.9M5 6.5h4.5\"/><path d=\"m9.5 8.5 4 5M13.5 8.5l-4 5\"/></svg></span><div id=\"fx\"></div><button id=\"fxdebug\" type=\"button\" hidden></button><button id=\"fxmore\" type=\"button\"></button></div></div>\n\
         <div id=\"main\"><div id=\"gridbox\"><div id=\"olcorner\" hidden></div><div id=\"olcols\" hidden></div><div id=\"olrows\" hidden></div><div id=\"grid\"></div></div><div id=\"side\"></div></div>\n\
         <div id=\"tabs\"></div>\n<div id=\"status\"><span id=\"mode\"></span><span id=\"circ\"></span><span id=\"summary\"></span><span id=\"stats\"></span><span id=\"zoom\"></span></div>\n\
         <script id=\"ras-data\" type=\"application/json\">"
    );
    let shapes = embedded(shape_menu::shape_menu());
    let previews = shape_menu::shape_previews();
    let tail = format!(
        "</script>\n<script>window.DATA = JSON.parse(document.getElementById(\"ras-data\").textContent);</script>\n<script>window.SHAPE_MENU = {shapes};window.SHAPE_PREVIEWS = \"{previews}\";</script>\n<script>\n{CHART_JS}</script>\n<script>\n{JS}</script>\n</body>\n</html>\n"
    );
    (head, tail)
}
