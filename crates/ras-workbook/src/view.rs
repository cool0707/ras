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
#[cfg(test)]
pub(crate) mod tests;
pub(crate) mod xml;

pub(crate) use again::MOST as PATCH_MOST;
pub use again::{live_data, patch, put_heads};
pub use drawing::Parts;

/// The drawings of a workbook file (the objects drawn over its sheets, its controls, its
/// notes): the file read into umya-spreadsheet's model without the cells of its sheets. What
/// the objects of a file are drawn and listed from.
#[derive(Default)]
pub struct Drawings {
    /// None for a file that has no drawing, or cannot be read.
    model: Option<umya_spreadsheet::Workbook>,
    theme: std::collections::HashMap<String, String>,
    /// The names of the sheets of a file that has no drawing.
    bare: Vec<String>,
}

impl Drawings {
    /// Those of the workbook file `data` (the bytes of an .xlsx / .xlsm).
    pub fn read(data: &[u8]) -> Drawings {
        // (Every object and control has a part among the drawings: a file without them is
        // not read.)
        let Ok(mut zr) = zip::ZipArchive::new(std::io::Cursor::new(data)) else {
            return Drawings::default();
        };
        if !zr.file_names().any(|n| n.starts_with("xl/drawings/")) {
            let mut text = String::new();
            if let Ok(f) = zr.by_name("xl/workbook.xml") {
                use std::io::Read as _;
                let _ = f.take(1 << 26).read_to_string(&mut text);
            }
            let mut sheets = Vec::new();
            let root = umya_spreadsheet::xml_tree::parse_lenient(text.as_bytes());
            if let Some(list) = root.as_ref().and_then(|r| r.child("sheets")) {
                list.find_all("sheet", &mut sheets);
            }
            return Drawings {
                bare: sheets
                    .iter()
                    .filter_map(|s| s.attr("name").map(str::to_string))
                    .collect(),
                ..Default::default()
            };
        }
        let read = |bytes: &[u8]| {
            umya_spreadsheet::reader::xlsx::read_reader(std::io::Cursor::new(bytes)).ok()
        };
        let model = crate::patch::live::without_cells(data)
            .ok()
            .and_then(|light| read(&light))
            .or_else(|| read(data));
        let theme = model
            .as_ref()
            .map(umya_spreadsheet::Workbook::theme_colors)
            .unwrap_or_default();
        Drawings {
            model,
            theme,
            bare: Vec::new(),
        }
    }

    /// The sheet named `sheet`.
    pub(crate) fn sheet(&self, sheet: &str) -> Option<&umya_spreadsheet::Worksheet> {
        self.model.as_ref()?.sheet_by_name(sheet).ok()
    }

    /// What the objects of the sheet named `sheet` are drawn from.
    pub(crate) fn parts(&self, sheet: &str) -> Parts {
        self.sheet(sheet)
            .map(|ws| Parts::of(ws, &self.theme))
            .unwrap_or_default()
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
            None if self.bare.iter().any(|n| n == sheet) => drawing::note_entries(&[]),
            None => Vec::new(),
        }
    }
}

const CSS: &str = include_str!("view/view.css");
/// The script of the page: one function, written in pieces by what they do (`view/js/`, read in
/// the order of their numbers). Each piece goes on from the one before; none stands alone.
const JS: &str = concat!(
    include_str!("view/js/01-grid.js"),
    include_str!("view/js/02-selection.js"),
    include_str!("view/js/03-entry.js"),
    include_str!("view/js/04-edits.js"),
    include_str!("view/js/05-objects.js"),
    include_str!("view/js/06-pane.js"),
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
    include_str!("view/js/19-customui.js"),
    include_str!("view/js/20-refresh.js"),
);
const CHART_JS: &str = include_str!("view/chart.js");

/// What the page draws: the sheets of `book` with the drawings of the workbook file `source`
/// (its bytes) and, with `changes`, what differs from another workbook.
pub fn data(
    book: &mut Book,
    file: &str,
    source: Option<&[u8]>,
    limits: Option<(u32, u32)>,
    changes: Option<(&str, &Diff)>,
) -> Result<Json, String> {
    data_with(book, file, source, limits, changes, None)
}

/// `data`, with the controls holding what `controls` gives them (by sheet name: the values the
/// stand-in for Excel holds of the controls while the program runs, `Controls::apply`). The
/// objects of the sheets the program changed them on ([`Book::objects_rev`]) are drawn as
/// `book`'s model has them, the others as the model of `source` has them ([`Drawings`]).
pub fn data_with(
    book: &mut Book,
    file: &str,
    source: Option<&[u8]>,
    limits: Option<(u32, u32)>,
    changes: Option<(&str, &Diff)>,
    controls: Option<&Json>,
) -> Result<Json, String> {
    data_cached(book, file, source, limits, changes, controls, None)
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
    /// The input rules of the file the sheets were drawn with, once they were read.
    pub(crate) rules: Option<std::collections::HashMap<String, Vec<crate::patch::Validation>>>,
    /// What the page has of the sheets from the file itself ([`decorate`]), of the file read
    /// last: a workbook kept open is drawn again and again with the same file.
    extras: Option<Extras>,
    /// The sheets that can be taken again are not copied into `sheets` when they are drawn:
    /// the caller gives them once it has written the data ([`SheetCache::keep_lent`]), as they
    /// are in it (with what the file they were drawn with adds to them: for sheets always
    /// drawn with the same file).
    lend: bool,
    /// The names of the sheets to be given so.
    lent: Vec<String>,
    /// What the sheets drawn last share (the numbers of the pictures and of the SVG markers):
    /// the objects of a sheet drawn again in part ([`patch`]) go on from there.
    pub(crate) parted: std::rc::Rc<Parted>,
    /// The drawings of the file the objects were drawn from, once read.
    pub(crate) drawings: Option<std::rc::Rc<Drawings>>,
}

impl SheetCache {
    /// A cache of sheets always drawn with the same file, which keeps the sheets given to it
    /// after the data was written ([`SheetCache::keep_lent`]) instead of copies of them.
    pub fn lending() -> SheetCache {
        SheetCache {
            lend: true,
            ..Default::default()
        }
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

    /// The file the sheets are drawn with is another one (an edit of it): what was read of it
    /// is read again.
    pub fn file_changed(&mut self) {
        self.rules = None;
        self.drawings = None;
    }

    /// [`SheetCache::file_changed`], by an edit made on the parts of the file, which was read
    /// back for what it changed (`back`): the input rules are those it read.
    pub fn read_back(&mut self, back: &mut crate::patch::live::ReadBack) {
        self.file_changed();
        self.rules = back.rules.take();
        // (A sheet given its first conditional format: what it gives the cells is told from
        // now on, the cells it gives something drawn again.)
        for name in &back.cond {
            if let Some(shape) = self.shapes.get_mut(name) {
                shape.cond_taken();
            }
        }
    }

    /// The drawings of the file `source` the objects are drawn from (read once).
    pub(crate) fn drawings_of(&mut self, source: &[u8]) -> std::rc::Rc<Drawings> {
        self.drawings
            .get_or_insert_with(|| std::rc::Rc::new(Drawings::read(source)))
            .clone()
    }
}

/// The names of the file `bytes` as the page lists them (the `names` of [`data`]; none when
/// the file cannot be read).
pub fn names_of(bytes: &[u8]) -> Json {
    Json::Array(crate::patch::names_of(bytes).unwrap_or_default())
}

/// [`data_with`], taking the sheets of `cache` it says to take again (as drawn of the
/// same workbook before an edit that left them as they were), and keeping in it those that can
/// be taken again next time.
pub fn data_cached(
    book: &mut Book,
    file: &str,
    source: Option<&[u8]>,
    limits: Option<(u32, u32)>,
    changes: Option<(&str, &Diff)>,
    controls: Option<&Json>,
    cache: Option<&mut SheetCache>,
) -> Result<Json, String> {
    data_parted(book, file, source, limits, changes, controls, cache, None)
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
#[allow(clippy::too_many_arguments)]
pub fn data_first(
    book: &mut Book,
    file: &str,
    source: Option<&[u8]>,
    limits: Option<(u32, u32)>,
    controls: Option<&Json>,
    cache: Option<&mut SheetCache>,
    first: &str,
    parted: &std::rc::Rc<Parted>,
) -> Result<Json, String> {
    let mut data = data_parted(
        book,
        file,
        source,
        limits,
        None,
        controls,
        cache,
        Some((first, parted)),
    )?;
    data["images"] = json!(new_images(parted).1);
    Ok(data)
}

/// The sheets `names` of a workbook drawn first with [`data_first`] (as it gives them):
/// `{ sheets, images, imagesFrom }`, with the pictures they add to those given before. Those
/// that can be taken again are kept in `cache`.
pub fn sheets_part(
    book: &mut Book,
    source: &[u8],
    limits: Option<(u32, u32)>,
    controls: Option<&Json>,
    cache: Option<&mut SheetCache>,
    names: &[String],
    parted: &std::rc::Rc<Parted>,
) -> Result<Json, String> {
    let (rows, cols) = limits.unwrap_or((crate::book::MAX_ROWS, crate::book::MAX_COLS));
    let drawings = match cache.as_deref() {
        Some(c) => c.drawings.clone(),
        None => None,
    }
    .unwrap_or_else(|| std::rc::Rc::new(Drawings::read(source)));
    let drawing = Drawing {
        controls,
        file: &drawings,
        ids: &parted.ids,
        images: &parted.images,
    };
    let mut sheets = Vec::new();
    let mut kept = Vec::new();
    let mut metas = Vec::new();
    for si in 0..book.sheet_count() {
        let name = book.sheet_name(si).unwrap_or_default().to_string();
        if !names.contains(&name) {
            continue;
        }
        let mut drawn = book.sheet_drawn(si, rows, cols, Some(&drawing), None)?;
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
    let wanted = names.iter().cloned().collect();
    crate::patch::with_sheets_read(wanted, || decorate(book, Some(source), &mut sheets, None));
    if let Some(c) = cache {
        c.parted = parted.clone();
        c.drawings = Some(drawings.clone());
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

#[allow(clippy::too_many_arguments)]
fn data_parted(
    book: &mut Book,
    file: &str,
    source: Option<&[u8]>,
    limits: Option<(u32, u32)>,
    changes: Option<(&str, &Diff)>,
    controls: Option<&Json>,
    mut cache: Option<&mut SheetCache>,
    first: Option<(&str, &std::rc::Rc<Parted>)>,
) -> Result<Json, String> {
    let (rows, cols) = limits.unwrap_or((crate::book::MAX_ROWS, crate::book::MAX_COLS));
    // (The file's drawings, read once for a cache drawn with the same file.)
    let drawings = source.map(|s| match cache.as_deref_mut() {
        Some(c) => c.drawings_of(s),
        None => std::rc::Rc::new(Drawings::read(s)),
    });
    let shared = first.map_or_else(|| std::rc::Rc::new(Parted::default()), |(_, p)| p.clone());
    let drawing = drawings.as_ref().map(|drawings| Drawing {
        controls,
        file: drawings,
        ids: &shared.ids,
        images: &shared.images,
    });
    let mut sheets = Vec::new();
    let mut kept = std::collections::HashMap::new();
    let mut lent: Vec<String> = Vec::new();
    // (What drawing each again in part needs; None: not drawn, its tab only.)
    let mut metas: Vec<Option<again::Meta>> = Vec::new();
    for si in 0..book.sheet_count() {
        let name = book.sheet_name(si).unwrap_or_default().to_string();
        if first.is_some_and(|(f, _)| f != name) {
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
                let mut drawn = book.sheet_drawn(si, rows, cols, drawing.as_ref(), None)?;
                metas.push(Some(again::Meta::of(
                    &mut drawn,
                    book.has_conditional_formats(si),
                )));
                drawn.sheet
            }
        };
        // (A sheet with objects has numbers of the workbook's images and of the objects in it;
        // one with conditional formats may show what other sheets hold.)
        if let Some(c) = cache.as_deref()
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
    match first {
        Some((f, _)) => crate::patch::with_sheets_read([f.to_string()].into(), || {
            decorate(book, source, &mut sheets, None)
        }),
        None => decorate(
            book,
            source,
            &mut sheets,
            cache.as_deref_mut().map(|c| &mut c.extras),
        ),
    }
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
                list.push(
                    json!({ "a": c.at.a1(), "before": side(&c.before), "after": side(&c.after) }),
                );
            }
        }
        json!({ "before": before, "structure": diff::structure_lines(d), "changes": by_sheet })
    });
    // The names defined, for the name box and "ジャンプ" (F5): those of a sheet with its name.
    let sheet_names: Vec<String> = sheets
        .iter()
        .map(|s| s["name"].as_str().unwrap_or_default().to_string())
        .collect();
    // (With their comments, from the file when there is one: "名前の管理".)
    let from_file = source.and_then(|b| crate::patch::names_of(b).ok());
    let names: Vec<Json> = match from_file {
        Some(list) => list,
        None => book
            .names()
            .into_iter()
            // Excel's own names (_xlnm.Print_Area, _FilterDatabase) are not offered.
            .filter(|(n, _, _)| !n.starts_with("_xlnm.") && !n.starts_with("_Filter"))
            .map(|(name, scope, refers)| {
                let mut j = json!({ "name": name, "ref": refers.trim_start_matches('=') });
                if let Some(s) = scope.and_then(|i| sheet_names.get(i)) {
                    j["sheet"] = json!(s);
                }
                j
            })
            .collect(),
    };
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
    // ブックの保護 (シート構成): `{ structure, password }`, as the file has it.
    let protection = match source {
        Some(b) => crate::patch::book_protection(b).ok().flatten(),
        None => {
            let (structure, password) = book.book_protection();
            structure.then(|| json!({ "structure": true, "password": password }))
        }
    };
    let mut data = json!({ "file": file, "names": names, "externalLinks": external, "protection": protection, "diff": diff, "active": Json::Null, "images": images });
    // (Put in as they are: written into the object above, every cell would be copied.)
    data["sheets"] = Json::Array(sheets);
    Ok(data)
}

/// What the page has of the sheets from the file itself (what [`decorate`] reads of it).
struct Extras {
    /// The file it was read from: how long it is, and a number made of it.
    of: (usize, u64),
    /// The conditional formats of the sheets, for "条件付き書式ルールの管理".
    cond: Option<std::collections::HashMap<String, Vec<Json>>>,
    /// The input rules of the sheets (データの入力規則).
    rules: Option<std::collections::HashMap<String, Vec<crate::patch::Validation>>>,
    /// The sheets that hide their row and column headings (表示 > 見出し).
    hidden: Option<std::collections::HashSet<String>>,
    /// The sheets an advanced filter filters in place (データ > クリア shows their rows again).
    advanced: Option<std::collections::HashSet<String>>,
    /// The sheets protected (シートの保護), as the file has them.
    protections: Option<std::collections::HashMap<String, Json>>,
}

impl Extras {
    fn key(source: &[u8]) -> (usize, u64) {
        use std::hash::{Hash, Hasher};
        let mut h = std::collections::hash_map::DefaultHasher::new();
        source.hash(&mut h);
        (source.len(), h.finish())
    }

    fn read(book: &Book, source: &[u8], of: (usize, u64)) -> Extras {
        Extras {
            of,
            cond: crate::patch::conditional_rules(source, book.theme()).ok(),
            rules: crate::patch::validation_rules(source).ok(),
            hidden: crate::patch::hidden_headings(source).ok(),
            advanced: crate::patch::advanced_sheets(source).ok(),
            protections: crate::patch::protections(source).ok(),
        }
    }
}

/// What the page has of the sheets `sheets` (with their numbers) from the file `source`: their
/// rules, their protections, ... `kept`: what was read of the file drawn with last, taken
/// again when `source` is that file (and kept of it when not).
fn decorate(
    book: &mut Book,
    source: Option<&[u8]>,
    sheets: &mut [(usize, Json)],
    kept: Option<&mut Option<Extras>>,
) {
    let Some(source) = source else {
        return;
    };
    let own;
    let extras: &Extras = match kept {
        Some(slot) => {
            let key = Extras::key(source);
            if slot.as_ref().is_none_or(|e| e.of != key) {
                *slot = Some(Extras::read(book, source, key));
            }
            slot.as_ref().expect("read just before")
        }
        None => {
            own = Extras::read(book, source, (0, 0));
            &own
        }
    };
    if let Some(rules) = &extras.cond {
        for (_, sheet) in sheets.iter_mut() {
            let name = sheet["name"].as_str().unwrap_or_default();
            if let Some(list) = rules.get(name) {
                sheet["condRules"] = Json::Array(list.clone());
            }
        }
    }
    // (With the cells with values the input rules do not allow, "無効データのマーク".)
    if let Some(rules) = &extras.rules {
        for (si, sheet) in sheets.iter_mut() {
            let si = *si;
            let name = sheet["name"].as_str().unwrap_or_default().to_string();
            if let Some(list) = rules.get(&name) {
                sheet["lists"] = Json::Array(book.rules_view(si, &name, list));
                sheet["invalid"] = Json::Array(book.invalid_cells(si, list));
            }
        }
    }
    if let Some(hidden) = &extras.hidden {
        for (_, sheet) in sheets.iter_mut() {
            if hidden.contains(sheet["name"].as_str().unwrap_or_default()) {
                sheet["headings"] = json!(false);
            }
        }
    }
    if let Some(list) = &extras.advanced {
        for (_, sheet) in sheets.iter_mut() {
            if list.contains(sheet["name"].as_str().unwrap_or_default()) {
                sheet["advancedFilter"] = json!(true);
            }
        }
    }
    if let Some(list) = &extras.protections {
        for (_, sheet) in sheets.iter_mut() {
            let name = sheet["name"].as_str().unwrap_or_default();
            if let Some(p) = list.get(name) {
                sheet["protection"] = p.clone();
            }
        }
    }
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

/// The page for `data`: everything in one file (no network, no other files).
pub fn page(data: &Json) -> String {
    page_of_text(
        &data.to_string(),
        data["file"].as_str().unwrap_or("workbook"),
    )
}

/// [`page`] of the data as JSON text (`data`), for the workbook file `file`. The data is in a
/// JSON script element the page reads with `JSON.parse` (quicker than a script that is the
/// object: a large workbook's data is megabytes).
pub fn page_of_text(data: &str, file: &str) -> String {
    // `</script>` (or `<!--`) inside the data would end the element: `<` is only ever in the
    // JSON's strings, where `\u003c` is the same.
    let embedded = data.replace("</", "\\u003c/").replace("<!--", "\\u003c!--");
    let title = escape(file);
    // The display language: the page's script shows its UI in it (`<html lang>`), and the CSS picks the UI
    // fonts by it.
    let lang = ras_i18n::lang().tag();
    let name_label = ras_i18n::tr!("名前ボックス", "Name Box");
    let name_tip = ras_i18n::tr!(
        "セル番地や名前を入力して Enter で移動します（Ctrl+G でジャンプ）",
        "Type a cell address or a name and press Enter to go there (Ctrl+G to jump)"
    );
    format!(
        "<!doctype html>\n<html lang=\"{lang}\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<title>{title}</title>\n<style>\n{CSS}</style>\n</head>\n<body>\n\
         <div id=\"ribbon\"></div>\n\
         <div id=\"bar\"><input id=\"name\" type=\"text\" list=\"names\" autocomplete=\"off\" spellcheck=\"false\" aria-label=\"{name_label}\" title=\"{name_tip}\"><datalist id=\"names\"></datalist><span id=\"fxlabel\" aria-hidden=\"true\">fx</span><div id=\"fx\"></div></div>\n\
         <div id=\"main\"><div id=\"gridbox\"><div id=\"olcorner\" hidden></div><div id=\"olcols\" hidden></div><div id=\"olrows\" hidden></div><div id=\"grid\"></div></div><div id=\"side\"></div></div>\n\
         <div id=\"note\" hidden></div>\n<div id=\"tabs\"></div>\n<div id=\"status\"><span id=\"mode\"></span><span id=\"summary\"></span><span id=\"stats\"></span><span id=\"zoom\"></span></div>\n\
         <script id=\"ras-data\" type=\"application/json\">{embedded}</script>\n<script>window.DATA = JSON.parse(document.getElementById(\"ras-data\").textContent);</script>\n<script>\n{CHART_JS}</script>\n<script>\n{JS}</script>\n</body>\n</html>\n"
    )
}
