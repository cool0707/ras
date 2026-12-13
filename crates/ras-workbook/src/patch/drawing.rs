//! Shapes, text boxes, lines and pictures put on a sheet as Excel's 挿入 > 図 puts them (the
//! sheet's drawing part, made when it has none; a picture's bytes in `xl/media/`), and the
//! objects of the drawing moved, resized, given a text or deleted as they are with the mouse in
//! Excel. Nothing else of the file changes.

use std::collections::HashSet;

use super::insert::{Sheet, place, relative, rid_attr, tree};
use super::scan::{self, Edits, El};
use super::{Effect, ObjectChange, Order, Place, Result};
use crate::book::Book;
use crate::book::view::Sizes;
use ras_ovba::package::content_types;

pub(super) const XDR_NS: &str =
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
pub(super) const A_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
/// EMU in a pixel at 96 dpi.
const EMU_PX: f64 = 9525.0;
/// The size of a shape put without one (px): Excel's when the sheet is clicked, not dragged.
const SHAPE_SIZE: (f64, f64) = (96.0, 96.0);
/// The size of a shape of `kind` put without one (px), as Excel 2021 puts it with a click: most
/// in a square of 96, some as they are drawn best (a triangle wider, an arrow long), a line
/// across it.
pub(super) fn shape_size(kind: &str) -> (f64, f64) {
    match kind {
        "textBox" => (144.0, 36.0),
        "triangle" => (111.36, 96.0),
        "rightArrow" | "leftArrow" => (102.72, 50.88),
        "upArrow" | "downArrow" => (50.88, 102.72),
        _ => SHAPE_SIZE,
    }
}

/// The largest box of an object (px).
pub(super) const MAX_SIZE: f64 = 100_000.0;

/// The shapes that can be put on a sheet: the preset geometry, and the name Excel gives a new
/// one (followed by its number). `textBox` is a rectangle with `txBox`; `line` and `arrow` are
/// connectors.
pub(super) const SHAPES: [(&str, &str); 24] = [
    ("rect", "正方形/長方形"),
    ("roundRect", "四角形: 角を丸くする"),
    ("ellipse", "楕円"),
    ("triangle", "二等辺三角形"),
    ("rtTriangle", "直角三角形"),
    ("diamond", "ひし形"),
    ("parallelogram", "平行四辺形"),
    ("trapezoid", "台形"),
    ("pentagon", "五角形"),
    ("hexagon", "六角形"),
    ("octagon", "八角形"),
    ("rightArrow", "矢印: 右"),
    ("leftArrow", "矢印: 左"),
    ("upArrow", "矢印: 上"),
    ("downArrow", "矢印: 下"),
    ("star5", "星: 5 pt"),
    ("heart", "ハート"),
    ("smileyFace", "スマイル"),
    ("wedgeRectCallout", "吹き出し: 四角形"),
    ("wedgeRoundRectCallout", "吹き出し: 角を丸めた四角形"),
    ("wedgeEllipseCallout", "吹き出し: 円形"),
    ("textBox", "テキスト ボックス"),
    ("line", "直線コネクタ"),
    ("arrow", "直線矢印コネクタ"),
];

// ---------------------------------------------------------------------------- where it goes

/// The box of a place on the sheet in pixels: (left, top, right, bottom). `own`: the size of
/// the object when the place gives none (one side given: the other keeps the proportion).
pub(super) fn box_of(sizes: &Sizes, place: &Place, own: (f64, f64)) -> (f64, f64, f64, f64) {
    match place {
        Place::Cells(range) => (
            sizes.x(range.start.col),
            sizes.y(range.start.row),
            sizes.x(range.end.col + 1),
            sizes.y(range.end.row + 1),
        ),
        Place::At {
            at,
            dx,
            dy,
            width,
            height,
        } => {
            let x = (sizes.x(at.col) + dx).max(0.0);
            let y = (sizes.y(at.row) + dy).max(0.0);
            let (w, h) = match (width, height) {
                (Some(w), Some(h)) => (*w, *h),
                (Some(w), None) if own.0 > 0.0 => (*w, own.1 * w / own.0),
                (None, Some(h)) if own.1 > 0.0 => (own.0 * h / own.1, *h),
                (Some(w), None) => (*w, own.1),
                (None, Some(h)) => (own.0, *h),
                (None, None) => own,
            };
            (x, y, x + w.max(0.0), y + h.max(0.0))
        }
    }
}

pub(super) fn emu(px: f64) -> i64 {
    (px * EMU_PX).round() as i64
}

/// A marker of an anchor (`from`, `to`) at a point of the sheet.
pub(super) fn marker_xml(x: &str, tag: &str, sizes: &Sizes, px: f64, py: f64) -> String {
    let (col, dx, row, dy) = sizes.marker(px, py);
    format!(
        "<{x}{tag}><{x}col>{col}</{x}col><{x}colOff>{}</{x}colOff><{x}row>{row}</{x}row><{x}rowOff>{}</{x}rowOff></{x}{tag}>",
        emu(dx),
        emu(dy)
    )
}

pub(super) fn sizes_of(bytes: &[u8], sheet: &str) -> Result<Sizes> {
    // (Of the workbook kept open, when the edit is made with it: the file is not read.)
    let kept = SIZES.with(|s| {
        s.borrow().as_ref().and_then(|list| {
            list.iter()
                .find(|(name, _)| name == sheet)
                .or_else(|| {
                    list.iter()
                        .find(|(name, _)| name.to_lowercase() == sheet.to_lowercase())
                })
                .map(|(_, sizes)| sizes.clone())
        })
    });
    if let Some(sizes) = kept {
        return Ok(sizes);
    }
    let book = Book::open_bytes(bytes)?;
    let si = book
        .find_sheet(sheet)
        .ok_or_else(|| ras_i18n::trf!("シート `{sheet}` がありません", "No sheet `{sheet}`"))?;
    book.sizes(si)
        .ok_or_else(|| ras_i18n::trf!("シート `{sheet}` がありません", "No sheet `{sheet}`"))
}

thread_local! {
    /// The sizes of the rows and columns of the sheets of the workbook an edit is made with
    /// ([`with_sizes`]), by their names.
    static SIZES: std::cell::RefCell<Option<Vec<(String, Sizes)>>> = const { std::cell::RefCell::new(None) };
}

/// `f`, with the sizes of the rows and columns of the sheets `sheets` taken from `book` (the
/// workbook of the file edited, kept open) instead of reading the file for them
/// ([`sizes_of`]).
pub(super) fn with_sizes<T>(book: &Book, sheets: &[&str], f: impl FnOnce() -> T) -> T {
    with_sizes_taken(sizes_taken(book, sheets), f)
}

/// The sizes [`with_sizes`] takes from `book`.
pub(super) fn sizes_taken(book: &Book, sheets: &[&str]) -> Vec<(String, Sizes)> {
    sheets
        .iter()
        .filter_map(|name| {
            let si = book.find_sheet(name)?;
            Some((book.sheet_name(si)?.to_string(), book.sizes(si)?))
        })
        .collect()
}

/// [`with_sizes`] of the sizes `list` ([`sizes_taken`]).
pub(super) fn with_sizes_taken<T>(list: Vec<(String, Sizes)>, f: impl FnOnce() -> T) -> T {
    let was = SIZES.with(|s| s.replace(Some(list)));
    let out = f();
    SIZES.with(|s| *s.borrow_mut() = was);
    out
}

// ---------------------------------------------------------------------------- the drawing

/// The drawing of a sheet: its part and XML; a new one when the sheet has none.
pub(super) struct Drawing {
    pub(super) part: String,
    pub(super) doc: String,
    /// The sheet's XML with the `<drawing>` that refers to a new drawing.
    pub(super) sheet_doc: Option<String>,
}

/// The sheet's drawing (made, with its relationship and content type, when it has none).
pub(super) fn drawing_of(s: &mut Sheet, make: bool) -> Result<Option<Drawing>> {
    let sdoc = s.doc.clone();
    let root = tree(&sdoc, &s.part)?;
    let rels = s.rels()?;
    let found = root
        .child("drawing")
        .and_then(|d| super::insert::prefixed_attr(&sdoc, d, "id"))
        .and_then(|id| rels.iter().find(|r| r.0 == id))
        .map(|r| r.2.clone());
    if let Some(part) = found {
        let doc = s
            .text(&part)?
            .ok_or_else(|| ras_i18n::trf!("{part} がありません", "{part} is missing"))?;
        return Ok(Some(Drawing {
            part,
            doc,
            sheet_doc: None,
        }));
    }
    if !make {
        return Ok(None);
    }
    let part = s.free("xl/drawings/drawing", ".xml");
    let doc = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<xdr:wsDr xmlns:xdr=\"{XDR_NS}\" xmlns:a=\"{A_NS}\"></xdr:wsDr>"
    );
    let id = s.add_rel("drawing", &relative(&s.part.clone(), &part), false)?;
    s.content_type(Some(&part), None, DRAWING_TYPE)?;
    let p = scan::prefix(root.name);
    let mut edits = Edits::default();
    edits.insert(
        place(&root, "drawing"),
        format!("<{p}drawing {}/>", rid_attr(&sdoc, &root, &id)),
    );
    Ok(Some(Drawing {
        part,
        doc,
        sheet_doc: Some(edits.apply(&sdoc)),
    }))
}

/// The prefix (with its colon) the root of a document gives a namespace; None when it does
/// not declare it.
pub(super) fn ns_prefix(doc: &str, root: &El, ns: &str) -> Option<String> {
    scan::attrs(doc, root.open.clone())
        .into_iter()
        .find(|(name, span)| {
            (*name == "xmlns" || name.starts_with("xmlns:"))
                && scan::unescape(&doc[span.clone()]) == ns
        })
        .map(|(name, _)| match name.strip_prefix("xmlns:") {
            Some(p) => format!("{p}:"),
            None => String::new(),
        })
}

/// The drawing with a new anchor (`make` writes it with the drawing's prefix for the
/// spreadsheet drawing and `a:` for DrawingML, and the id its object gets) at its end.
pub(super) fn append(doc: &str, make: impl FnOnce(&str, &str, u32) -> String) -> Result<String> {
    let root = scan::tree(doc, &[]).ok_or(ras_i18n::tr!(
        "描画のパートを読み取れません",
        "Cannot read the drawing part"
    ))?;
    let x = ns_prefix(doc, &root, XDR_NS).unwrap_or_else(|| scan::prefix(root.name).to_string());
    // `a:` declared on the anchor where the root does not have it so.
    let a_decl = if ns_prefix(doc, &root, A_NS).as_deref() == Some("a:") {
        String::new()
    } else {
        format!(" xmlns:a=\"{A_NS}\"")
    };
    let id = next_id(doc);
    let anchor = make(&x, &a_decl, id);
    let mut edits = Edits::default();
    if root.open.end == root.end {
        let head = doc[root.open.clone()].trim_end_matches("/>");
        edits.replace(
            root.open.clone(),
            format!("{head}>{anchor}</{}>", root.name),
        );
    } else {
        edits.insert(root.inner.end, anchor);
    }
    Ok(edits.apply(doc))
}

/// The id a new object of the drawing gets: the smallest one from 2 that no object has, as
/// Excel 2021 numbers the objects it adds and duplicates (one after a group's items, the ids of
/// the controls' mirrors from 1025).
pub(super) fn next_id(doc: &str) -> u32 {
    free_ids(doc, 1)[0]
}

/// Whether an object of the drawing has the id `id`.
pub(super) fn has_id(doc: &str, id: u32) -> bool {
    scan::tags(doc, 0)
        .filter(|t| !t.is_close() && t.local() == "cNvPr")
        .any(|t| {
            scan::attr(doc, t.start..t.end, "id").and_then(|v| v.parse::<u32>().ok()) == Some(id)
        })
}

/// The `n` smallest ids from 2 that no object of the drawing has.
pub(super) fn free_ids(doc: &str, n: usize) -> Vec<u32> {
    let taken: std::collections::HashSet<u32> = scan::tags(doc, 0)
        .filter(|t| !t.is_close() && t.local() == "cNvPr")
        .filter_map(|t| scan::attr(doc, t.start..t.end, "id")?.parse::<u32>().ok())
        .collect();
    (2..).filter(|i| !taken.contains(i)).take(n).collect()
}

/// The paragraphs of a text, one a line, as Excel writes those typed into a shape.
fn paragraphs(text: &str, algn: &str, ppr: Option<&str>, rpr: Option<&str>) -> String {
    let end_rpr = "<a:endParaRPr kumimoji=\"1\" lang=\"ja-JP\" altLang=\"en-US\" sz=\"1100\"/>";
    let rpr = rpr.map_or_else(
        || "<a:rPr kumimoji=\"1\" lang=\"ja-JP\" altLang=\"en-US\" sz=\"1100\"/>".to_string(),
        str::to_string,
    );
    let ppr = ppr.map_or_else(
        || {
            if algn.is_empty() {
                String::new()
            } else {
                format!("<a:pPr algn=\"{algn}\"/>")
            }
        },
        str::to_string,
    );
    let text = text.replace("\r\n", "\n").replace('\r', "\n");
    text.split('\n')
        .map(|line| {
            if line.is_empty() {
                format!("<a:p>{ppr}{end_rpr}</a:p>")
            } else {
                format!(
                    "<a:p>{ppr}<a:r>{rpr}<a:t>{}</a:t></a:r></a:p>",
                    scan::escape(line)
                )
            }
        })
        .collect()
}

// ---------------------------------------------------------------------------- shapes

/// The name Excel gives a shape of the preset geometry `prst` (one of the 111 of
/// `Shapes.AddShape`), followed by its number.
pub(super) fn preset_name(prst: &str) -> Option<&'static str> {
    crate::view::default_names::auto_shape_type(prst)
        .and_then(|t| crate::view::default_names::added(&t.to_string()))
        .map(|(_, ja, _)| ja)
}

/// The name Excel gives a new shape of `kind` (one of `SHAPES`, or another preset geometry of
/// `Shapes.AddShape`), followed by its number; None for a kind there is not.
pub(crate) fn shape_base(kind: &str) -> Option<&'static str> {
    SHAPES
        .iter()
        .find(|(k, _)| *k == kind)
        .map(|(_, n)| *n)
        .or_else(|| preset_name(kind))
}

/// The file with a shape (`kind`: one of `SHAPES`, or another preset geometry of
/// `Shapes.AddShape`) put at `place` on the sheet `sheet`, saying `text`. `flip`: a line drawn
/// right to left, bottom to top (flipped as Excel writes it). `named`: its name and id, when the
/// edit gives them (the id where the drawing has none of it).
pub(super) fn shape(
    bytes: &[u8],
    sheet: &str,
    kind: &str,
    place: &Place,
    text: &str,
    flip: (bool, bool),
    named: (Option<&str>, Option<u32>),
) -> Result<Vec<u8>> {
    let base = SHAPES
        .iter()
        .find(|(k, _)| *k == kind)
        .map(|(_, n)| *n)
        .or_else(|| preset_name(kind))
        .ok_or_else(|| {
            ras_i18n::trf!("図形 `{kind}` はありません", "There is no shape `{kind}`")
        })?;
    let sizes = sizes_of(bytes, sheet)?;
    let line = matches!(kind, "line" | "arrow");
    let own = shape_size(kind);
    let (x0, y0, x1, y1) = box_of(&sizes, place, own);
    let mut s = Sheet::open(bytes, sheet)?;
    let d = drawing_of(&mut s, true)?.ok_or(ras_i18n::tr!(
        "描画のパートを作れません",
        "Cannot create the drawing part"
    ))?;
    let own_id = named.1.filter(|i| !has_id(&d.doc, *i));
    let doc = append(&d.doc, |x, a_decl, id| {
        let id = own_id.unwrap_or(id);
        let name = scan::escape(
            &named
                .0
                .map_or_else(|| format!("{base} {}", id - 1), str::to_string),
        );
        let flips = format!(
            "{}{}",
            if flip.0 { " flipH=\"1\"" } else { "" },
            if flip.1 { " flipV=\"1\"" } else { "" }
        );
        let xfrm = format!(
            "<a:xfrm{flips}><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm>",
            emu(x0),
            emu(y0),
            emu(x1 - x0),
            emu(y1 - y0)
        );
        let object = if line {
            let (prst, ln) = if kind == "arrow" {
                (
                    "straightConnector1",
                    "<a:ln><a:tailEnd type=\"triangle\"/></a:ln>",
                )
            } else {
                ("line", "")
            };
            format!(
                "<{x}cxnSp macro=\"\"><{x}nvCxnSpPr><{x}cNvPr id=\"{id}\" name=\"{name}\"/><{x}cNvCxnSpPr/></{x}nvCxnSpPr><{x}spPr>{xfrm}<a:prstGeom prst=\"{prst}\"><a:avLst/></a:prstGeom>{ln}</{x}spPr><{x}style><a:lnRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"tx1\"/></a:fontRef></{x}style></{x}cxnSp>"
            )
        } else if kind == "textBox" {
            format!(
                "<{x}sp macro=\"\" textlink=\"\"><{x}nvSpPr><{x}cNvPr id=\"{id}\" name=\"{name}\"/><{x}cNvSpPr txBox=\"1\"/></{x}nvSpPr><{x}spPr>{xfrm}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill><a:ln w=\"9525\" cmpd=\"sng\"><a:solidFill><a:schemeClr val=\"lt1\"><a:shade val=\"50000\"/></a:schemeClr></a:solidFill></a:ln></{x}spPr><{x}style><a:lnRef idx=\"0\"><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/></a:lnRef><a:fillRef idx=\"0\"><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/></a:fillRef><a:effectRef idx=\"0\"><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"dk1\"/></a:fontRef></{x}style><{x}txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" wrap=\"square\" rtlCol=\"0\" anchor=\"t\"/><a:lstStyle/>{}</{x}txBody></{x}sp>",
                paragraphs(text, "l", None, None)
            )
        } else {
            format!(
                "<{x}sp macro=\"\" textlink=\"\"><{x}nvSpPr><{x}cNvPr id=\"{id}\" name=\"{name}\"/><{x}cNvSpPr/></{x}nvSpPr><{x}spPr>{xfrm}<a:prstGeom prst=\"{kind}\"><a:avLst/></a:prstGeom></{x}spPr><{x}style><a:lnRef idx=\"2\"><a:schemeClr val=\"accent1\"><a:shade val=\"15000\"/></a:schemeClr></a:lnRef><a:fillRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef></{x}style><{x}txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" anchor=\"ctr\"/><a:lstStyle/>{}</{x}txBody></{x}sp>",
                paragraphs(text, "ctr", None, None)
            )
        };
        format!(
            "<{x}twoCellAnchor{a_decl}>{}{}{object}<{x}clientData/></{x}twoCellAnchor>",
            marker_xml(x, "from", &sizes, x0, y0),
            marker_xml(x, "to", &sizes, x1, y1)
        )
    })?;
    s.put(&d.part, doc);
    s.finish(d.sheet_doc)
}

// ---------------------------------------------------------------------------- pictures

/// A picture's format (its extension and content type) and size in pixels of 96 dpi, from its
/// first bytes: as Excel sizes a picture, by the resolution it has (PNG's pHYs, JPEG's JFIF,
/// BMP's; 96 dpi where it has none, and for GIF). None for what Excel does not take as a
/// picture of its own.
pub(super) fn picture_info(data: &[u8]) -> Option<(&'static str, &'static str, (f64, f64))> {
    let be16 = |i: usize| Some(u16::from_be_bytes([*data.get(i)?, *data.get(i + 1)?]) as f64);
    let le16 = |i: usize| Some(u16::from_le_bytes([*data.get(i)?, *data.get(i + 1)?]) as f64);
    let be32 = |i: usize| Some(u32::from_be_bytes(data.get(i..i + 4)?.try_into().ok()?) as f64);
    let le32 = |i: usize| {
        Some(i32::from_le_bytes(data.get(i..i + 4)?.try_into().ok()?).unsigned_abs() as f64)
    };
    // Pixels of `dpi` (none or 0: 96) as pixels of 96 dpi.
    let at = |px: f64, dpi: Option<f64>| match dpi {
        Some(d) if d > 0.0 => px * 96.0 / d,
        _ => px,
    };
    const INCH_M: f64 = 0.0254;
    if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        let (w, h) = (be32(16)?, be32(20)?);
        // pHYs (pixels a metre) comes before the image data.
        let mut i = 8;
        let mut dpi = (None, None);
        while let (Some(len), Some(kind)) = (be32(i), data.get(i + 4..i + 8)) {
            match kind {
                b"pHYs" => {
                    if data.get(i + 16) == Some(&1) {
                        dpi = (
                            be32(i + 8).map(|x| x * INCH_M),
                            be32(i + 12).map(|y| y * INCH_M),
                        );
                    }
                    break;
                }
                b"IDAT" | b"IEND" => break,
                _ => i += 12 + len as usize,
            }
        }
        return Some(("png", "image/png", (at(w, dpi.0), at(h, dpi.1))));
    }
    if data.starts_with(b"GIF87a") || data.starts_with(b"GIF89a") {
        return Some(("gif", "image/gif", (le16(6)?, le16(8)?)));
    }
    if data.starts_with(b"BM") && data.len() > 26 {
        let (w, h) = (le32(18)?, le32(22)?);
        // (BITMAPINFOHEADER and later; the core header of 12 bytes has no resolution.)
        let (x, y) = if le32(14)? >= 40.0 {
            (le32(38).map(|x| x * INCH_M), le32(42).map(|y| y * INCH_M))
        } else {
            (None, None)
        };
        return Some(("bmp", "image/bmp", (at(w, x), at(h, y))));
    }
    if data.starts_with(&[0xFF, 0xD8]) {
        let mut dpi = (None, None);
        // The frame's header (SOFn) has the size; JFIF's (APP0), before it, the resolution.
        let mut i = 2;
        while i + 9 < data.len() {
            if data[i] != 0xFF {
                i += 1;
                continue;
            }
            let m = data[i + 1];
            if m == 0xFF {
                i += 1;
                continue;
            }
            if matches!(m, 0xD8 | 0x01 | 0xD0..=0xD7) {
                i += 2;
                continue;
            }
            let len = be16(i + 2)? as usize;
            if m == 0xE0 && data.get(i + 4..i + 9) == Some(b"JFIF\0") {
                // Units: 1 dots an inch, 2 a centimetre (0: only the aspect).
                let k = match data.get(i + 11) {
                    Some(1) => Some(1.0),
                    Some(2) => Some(2.54),
                    _ => None,
                };
                if let Some(k) = k {
                    dpi = (be16(i + 12).map(|x| x * k), be16(i + 14).map(|y| y * k));
                }
            }
            if (0xC0..=0xCF).contains(&m) && !matches!(m, 0xC4 | 0xC8 | 0xCC) {
                let (w, h) = (be16(i + 7)?, be16(i + 5)?);
                return Some(("jpeg", "image/jpeg", (at(w, dpi.0), at(h, dpi.1))));
            }
            i += 2 + len;
        }
        return None;
    }
    None
}

/// The file with the picture `data` (PNG, JPEG, GIF, BMP) put at `place` on the sheet `sheet`
/// (its own size where the place gives none), as Excel's 挿入 > 画像 puts one: moving with its
/// cells, not sized with them.
pub(super) fn picture(
    bytes: &[u8],
    sheet: &str,
    place: &Place,
    data: &[u8],
    named: (Option<&str>, Option<u32>),
) -> Result<Vec<u8>> {
    let (ext, mime, own) = picture_info(data).ok_or(ras_i18n::tr!(
        "画像の形式が読み取れません（PNG・JPEG・GIF・BMP の画像を指定してください）",
        "Cannot read the format of the picture (give a PNG, JPEG, GIF or BMP picture)"
    ))?;
    if own.0 <= 0.0 || own.1 <= 0.0 {
        return Err(ras_i18n::tr!(
            "画像の大きさが読み取れません",
            "Cannot read the size of the picture"
        )
        .into());
    }
    let sizes = sizes_of(bytes, sheet)?;
    let (x0, y0, x1, y1) = box_of(&sizes, place, own);
    let mut s = Sheet::open(bytes, sheet)?;
    let d = drawing_of(&mut s, true)?.ok_or(ras_i18n::tr!(
        "描画のパートを作れません",
        "Cannot create the drawing part"
    ))?;
    let media = s.free("xl/media/image", &format!(".{ext}"));
    s.put_bytes(&media, data.to_vec());
    s.content_type(None, Some(ext), mime)?;
    let rid = s.add_rel_of(&d.part, "image", &relative(&d.part, &media), false)?;
    let own_id = named.1.filter(|i| !has_id(&d.doc, *i));
    let doc = append(&d.doc, |x, a_decl, id| {
        let id = own_id.unwrap_or(id);
        let name = scan::escape(
            &named
                .0
                .map_or_else(|| format!("図 {}", id - 1), str::to_string),
        );
        format!(
            "<{x}twoCellAnchor editAs=\"oneCell\"{a_decl}>{}{}<{x}pic><{x}nvPicPr><{x}cNvPr id=\"{id}\" name=\"{name}\"/><{x}cNvPicPr><a:picLocks noChangeAspect=\"1\"/></{x}cNvPicPr></{x}nvPicPr><{x}blipFill><a:blip xmlns:r=\"{REL_NS}\" r:embed=\"{rid}\"/><a:stretch><a:fillRect/></a:stretch></{x}blipFill><{x}spPr><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></{x}spPr></{x}pic><{x}clientData/></{x}twoCellAnchor>",
            marker_xml(x, "from", &sizes, x0, y0),
            marker_xml(x, "to", &sizes, x1, y1),
            emu(x0),
            emu(y0),
            emu(x1 - x0),
            emu(y1 - y0)
        )
    })?;
    s.put(&d.part, doc);
    s.finish(d.sheet_doc)
}

/// The bytes of a picture given as base64 (a `data:` URL too).
pub(super) fn base64_decode(text: &str) -> Result<Vec<u8>> {
    let text = match text.split_once(";base64,") {
        Some((head, rest)) if head.starts_with("data:") => rest,
        _ => text,
    };
    let mut out = Vec::with_capacity(text.len() / 4 * 3);
    let (mut acc, mut bits) = (0u32, 0);
    for c in text.bytes() {
        let v = match c {
            b'A'..=b'Z' => c - b'A',
            b'a'..=b'z' => c - b'a' + 26,
            b'0'..=b'9' => c - b'0' + 52,
            b'+' | b'-' => 62,
            b'/' | b'_' => 63,
            b'=' => break,
            b' ' | b'\n' | b'\r' | b'\t' => continue,
            _ => {
                return Err(ras_i18n::tr!(
                    "`data` は base64 で指定してください",
                    "`data` must be base64"
                )
                .into());
            }
        };
        acc = acc << 6 | v as u32;
        bits += 6;
        if bits >= 8 {
            bits -= 8;
            out.push((acc >> bits) as u8);
            acc &= (1 << bits) - 1;
        }
    }
    Ok(out)
}

// ---------------------------------------------------------------------------- the objects

/// An object of the drawing as the grid lists it: its anchors (the alternatives of one in
/// `mc:AlternateContent`) and what is deleted with it.
pub(super) struct Unit<'a, 'd> {
    pub(super) span: std::ops::Range<usize>,
    pub(super) anchors: Vec<&'a El<'d>>,
}

const OBJECTS: [&str; 5] = ["sp", "cxnSp", "grpSp", "pic", "graphicFrame"];

pub(super) fn object_of<'a, 'd>(anchor: &'a El<'d>) -> Option<&'a El<'d>> {
    anchor
        .children
        .iter()
        .find(|c| OBJECTS.contains(&c.local()))
}

fn find_all<'a, 'd>(el: &'a El<'d>, name: &str, out: &mut Vec<&'a El<'d>>) {
    for c in &el.children {
        if c.local() == name {
            out.push(c);
        }
        find_all(c, name, out);
    }
}

pub(super) fn first<'a, 'd>(el: &'a El<'d>, name: &str) -> Option<&'a El<'d>> {
    let mut all = Vec::new();
    find_all(el, name, &mut all);
    all.into_iter().next()
}

/// The objects of the drawing, in order.
pub(super) fn units<'a, 'd>(root: &'a El<'d>) -> Vec<Unit<'a, 'd>> {
    let mut out = Vec::new();
    for c in &root.children {
        if c.local().ends_with("Anchor") {
            out.push(Unit {
                span: c.span(),
                anchors: vec![c],
            });
        } else if c.local() == "AlternateContent" {
            let mut anchors = Vec::new();
            for alt in &c.children {
                anchors.extend(
                    alt.children
                        .iter()
                        .filter(|a| a.local().ends_with("Anchor")),
                );
            }
            if !anchors.is_empty() {
                out.push(Unit {
                    span: c.span(),
                    anchors,
                });
            }
        }
    }
    out
}

pub(super) fn name_of(doc: &str, anchor: &El) -> Option<String> {
    let obj = object_of(anchor)?;
    let nv = obj.children.iter().find(|c| c.local().starts_with("nv"))?;
    nv.child("cNvPr")?.attr(doc, "name")
}

/// The id of an anchor's object (its `cNvPr`'s).
pub(super) fn id_of(doc: &str, anchor: &El) -> Option<u32> {
    let obj = object_of(anchor)?;
    let nv = obj.children.iter().find(|c| c.local().starts_with("nv"))?;
    nv.child("cNvPr")?.attr(doc, "id")?.parse().ok()
}

/// The name of an anchor's object (its `cNvPr`'s) set.
pub(super) fn set_name(doc: &str, anchor: &El, name: &str, edits: &mut Edits) {
    if let Some(pr) = object_of(anchor)
        .and_then(|o| o.children.iter().find(|c| c.local().starts_with("nv")))
        .and_then(|nv| nv.child("cNvPr"))
    {
        scan::set_attr(doc, pr.open.clone(), "name", name, edits);
    }
}

/// The point of a marker (`from`, `to`) of an anchor in pixels.
pub(super) fn marker_point(doc: &str, sizes: &Sizes, m: &El) -> Option<(f64, f64)> {
    let n = |name: &str| -> Option<f64> { m.child(name)?.text(doc).trim().parse().ok() };
    Some((
        sizes.x(n("col")? as u32) + n("colOff")? / EMU_PX,
        sizes.y(n("row")? as u32) + n("rowOff")? / EMU_PX,
    ))
}

/// The box of an anchor in pixels.
pub(super) fn anchor_box(doc: &str, sizes: &Sizes, a: &El) -> Option<(f64, f64, f64, f64)> {
    let ext = |el: &El| -> Option<(f64, f64)> {
        Some((
            el.attr(doc, "cx")?.parse::<f64>().ok()? / EMU_PX,
            el.attr(doc, "cy")?.parse::<f64>().ok()? / EMU_PX,
        ))
    };
    let (x, y) = match (a.child("from"), a.child("pos")) {
        (Some(f), _) => marker_point(doc, sizes, f)?,
        (None, Some(p)) => (
            p.attr(doc, "x")?.parse::<f64>().ok()? / EMU_PX,
            p.attr(doc, "y")?.parse::<f64>().ok()? / EMU_PX,
        ),
        _ => return None,
    };
    let (x2, y2) = match (a.child("to"), a.child("ext")) {
        (Some(t), _) => marker_point(doc, sizes, t)?,
        (None, Some(e)) => {
            let (w, h) = ext(e)?;
            (x + w, y + h)
        }
        _ => return None,
    };
    Some((x, y, x2, y2))
}

/// The file with the object named `name` (as the name box shows it) of the sheet `sheet`
/// changed: moved and sized (the size it has where the place gives none), given a text, a fill,
/// a line, a rotation, put elsewhere among the objects over one another, or (`delete`) taken
/// away with its picture or chart.
pub(super) fn object(
    bytes: &[u8],
    sheet: &str,
    name: &str,
    change: &ObjectChange,
) -> Result<Vec<u8>> {
    // A form control: moved, sized or deleted where all its places are; its text and settings
    // changed.
    let control_only = change.link.is_some()
        || change.items.is_some()
        || change.checked.is_some()
        || change.selected.is_some()
        || change.value.is_some()
        || change.min.is_some()
        || change.max.is_some()
        || change.step.is_some()
        || change.page.is_some();
    if let Some(id) = super::controls::find(bytes, sheet, name, change.shape)? {
        let mine = ObjectChange {
            shape: change.shape,
            place: change.place.clone(),
            text: change.text.clone(),
            delete: change.delete,
            link: change.link.clone(),
            items: change.items.clone(),
            checked: change.checked,
            selected: change.selected,
            value: change.value,
            min: change.min,
            max: change.max,
            step: change.step,
            page: change.page,
            // An ActiveX control's (its sheet's settings and its data).
            placement: change.placement.clone(),
            print: change.print,
            locked: change.locked,
            alt_text: change.alt_text.clone(),
            rename: change.rename.clone(),
            control_format: change.control_format.clone(),
            lock_text: change.lock_text,
            text_align: change.text_align.clone(),
            text_valign: change.text_valign.clone(),
            inset: change.inset,
            inset_auto: change.inset_auto,
            hidden: change.hidden,
            macro_name: change.macro_name.clone(),
            order: change.order,
            ..Default::default()
        };
        // Its format and settings (a form button's font, 配置, 余白; 保護, プロパティ, 代替テキスト).
        let formatted = change.placement.is_some()
            || change.print.is_some()
            || change.locked.is_some()
            || change.lock_text.is_some()
            || change.alt_text.is_some()
            || change.control_format.is_some()
            || change.text_align.is_some()
            || change.text_valign.is_some()
            || change.inset.is_some()
            || change.inset_auto.is_some();
        if *change != mine {
            return Err(ras_i18n::trf!(
                "`{}` はコントロールのため、塗りつぶし・線・回転などは変えられません",
                "`{}` is a control, so its fill, line, rotation and the like cannot be changed",
                if name.is_empty() {
                    format!("_x0000_s{id}")
                } else {
                    name.to_string()
                }
            ));
        }
        // (The sheet's controls kept in VML alone written as Excel 2010 saves them first, as
        // Excel does when it saves the sheet.)
        let mut out = super::controls::full_controls(bytes, sheet)?;
        if change.place.is_some() || change.delete {
            out = super::controls::change(&out, sheet, id, change.place.as_ref(), change.delete)?;
        }
        if !change.delete && (change.text.is_some() || control_only || formatted) {
            let (file, cell) = super::controls::configure(&out, sheet, id, change)?;
            out = file;
            // The linked cell gets the state or the value, as when the control is used.
            if let Some((link, text)) = cell
                && let Some((sheet, range)) = super::controls::linked(sheet, &link)
            {
                out = super::linked_set(out, super::Op::Set { sheet, range, text })?;
            }
        }
        if !change.delete && (change.hidden.is_some() || change.macro_name.is_some()) {
            out = super::controls::shown_and_macro(
                &out,
                sheet,
                id,
                change.hidden,
                change.macro_name.as_ref(),
            )?;
        }
        if let Some(order) = change.order.filter(|_| !change.delete) {
            out = super::controls::reorder(&out, sheet, id, order)?;
        }
        if let Some(new) = change.rename.as_deref().filter(|_| !change.delete) {
            out = super::controls::rename(&out, sheet, id, new)?;
        }
        return Ok(out);
    }
    if control_only {
        return Err(ras_i18n::trf!(
            "`{name}` はフォーム コントロールではないため、リンクするセル・値などはありません",
            "`{name}` is not a form control, so it has no linked cell, value, etc."
        ));
    }
    if change.control_format.is_some()
        || change.alt_text.is_some()
        || change.text_align.is_some()
        || change.text_valign.is_some()
        || change.inset_auto.is_some()
    {
        return Err(ras_i18n::trf!(
            "`{name}` はコントロールではないため、ここではフォント・文字の色・背景の色・配置・代替テキストなどは変えられません",
            "`{name}` is not a control, so its font, text color, background color, alignment, alternative text, etc. cannot be changed here"
        ));
    }
    if name.is_empty() && change.id.is_none() {
        return Err(ras_i18n::trf!(
            "シート `{sheet}` にコントロール `_x0000_s{}` がありません",
            "The sheet `{sheet}` has no control `_x0000_s{}`",
            change.shape.unwrap_or_default()
        ));
    }
    let sizes = sizes_of(bytes, sheet)?;
    let mut s = Sheet::open(bytes, sheet)?;
    let missing = || {
        ras_i18n::trf!(
            "シート `{sheet}` に図形・画像 `{name}` がありません",
            "The sheet `{sheet}` has no shape or picture `{name}`"
        )
    };
    let d = drawing_of(&mut s, false)?.ok_or_else(missing)?;
    let mut doc = d.doc.clone();
    // The object: by its id when the edit found it so (names can be the same), else by name.
    let is_it = |doc: &str, a: &El| match change.id {
        Some(id) => id_of(doc, a) == Some(id),
        None => name_of(doc, a).as_deref() == Some(name),
    };
    // An object of a group (by its id): changed in the group.
    if let Some(id) = change.id {
        let root = scan::tree(&doc, &[]).ok_or(ras_i18n::tr!(
            "描画のパートを読み取れません",
            "Cannot read the drawing part"
        ))?;
        let top = units(&root)
            .iter()
            .any(|u| u.anchors.iter().any(|a| is_it(&doc, a)));
        if !top && let Some(new) = group_member(&doc, &root, &sizes, id, name, change)? {
            if let Some(n) = &new.rename
                && n.to_lowercase() != name.to_lowercase()
            {
                super::controls::name_free(&mut s, sheet, n)?;
            }
            s.put(&d.part, new.doc);
            return s.finish(None);
        }
    }

    // One pass after another, each on the drawing the one before wrote: an edit of a pass may
    // span what another changes (the text of the object moved, its shape properties).
    for pass in 0..5 {
        let root = scan::tree(&doc, &[]).ok_or(ras_i18n::tr!(
            "描画のパートを読み取れません",
            "Cannot read the drawing part"
        ))?;
        let all = units(&root);
        let at = all
            .iter()
            .position(|u| u.anchors.iter().any(|a| is_it(&doc, a)))
            .ok_or_else(missing)?;
        let unit = &all[at];
        // A form or ActiveX control is drawn from the sheet's controls and its VML shape too.
        if unit.anchors.iter().any(|a| first(a, "compatExt").is_some()) {
            return Err(ras_i18n::trf!(
                "`{name}` はコントロールのため、ここでは変更・削除できません（Excel で行ってください）",
                "`{name}` is a control, so it cannot be changed or deleted here (do it in Excel)"
            ));
        }
        let mut edits = Edits::default();
        match pass {
            0 if change.delete => {
                edits.replace(unit.span.clone(), "");
                let removed = doc[unit.span.clone()].to_string();
                let after = edits.apply(&doc);
                let after = drop_unused(&mut s, &d.part, &removed, after)?;
                s.put(&d.part, after);
                return s.finish(None);
            }
            0 => {
                if let Some(place) = &change.place {
                    for a in &unit.anchors {
                        // The anchor of a shape turned sideways is its box turned (Excel's).
                        let rot = object_of(a).map_or(0.0, |o| rot_of(&doc, o));
                        let now = anchor_box(&doc, &sizes, a)
                            .map(|b| turn_box(b, rot))
                            .ok_or_else(|| {
                                ras_i18n::trf!(
                                    "`{name}` の位置を読み取れません",
                                    "Cannot read the position of `{name}`"
                                )
                            })?;
                        let own = (now.2 - now.0, now.3 - now.1);
                        let new = box_of(&sizes, place, own);
                        write_anchor(&doc, a, &sizes, turn_box(new, rot), &mut edits);
                        // The transform of the object says the same in EMU (a chart's frame
                        // keeps its own).
                        if let Some(obj) = object_of(a).filter(|o| o.local() != "graphicFrame") {
                            write_xfrm(&doc, obj, new, &mut edits);
                        }
                    }
                }
                if let Some(text) = &change.text {
                    for a in &unit.anchors {
                        let obj = object_of(a).filter(|o| o.local() == "sp").ok_or_else(|| {
                ras_i18n::trf!("`{name}` には文字を入れられません（図形・テキスト ボックスに入れられます）", "`{name}` cannot hold text (shapes and text boxes can)"
                )
            })?;
                        set_text(&doc, obj, text, &mut edits);
                    }
                }
            }
            1 => {
                for a in &unit.anchors {
                    let Some(obj) = object_of(a) else { continue };
                    style(&doc, &root, obj, name, change, &mut edits)?;
                    text_box(&doc, obj, name, change, &mut edits)?;
                    // Turned to or from sideways: the anchor turns with it.
                    if let Some(deg) = change.rotation {
                        let old = rot_of(&doc, obj);
                        if sideways(old) != sideways(deg)
                            && let Some(b) = anchor_box(&doc, &sizes, a)
                        {
                            let b = turn_box(turn_box(b, old), deg);
                            write_anchor(&doc, a, &sizes, b, &mut edits);
                        }
                    }
                }
            }
            // プロパティ: an anchor not of two cells made one, as Excel saves an object whose
            // オブジェクトの位置関係 is set (`editAs`).
            3 if change.placement.is_some() => {
                for a in &unit.anchors {
                    if a.local() == "twoCellAnchor" {
                        continue;
                    }
                    let b = anchor_box(&doc, &sizes, a).ok_or_else(|| {
                        ras_i18n::trf!(
                            "`{name}` の位置を読み取れません",
                            "Cannot read the position of `{name}`"
                        )
                    })?;
                    let x = scan::prefix(a.name);
                    let rest: String = a
                        .children
                        .iter()
                        .filter(|c| !matches!(c.local(), "from" | "to" | "pos" | "ext"))
                        .map(|c| doc[c.span()].to_string())
                        .collect();
                    edits.replace(
                        a.span(),
                        format!(
                            "<{x}twoCellAnchor>{}{}{rest}</{x}twoCellAnchor>",
                            marker_xml(x, "from", &sizes, b.0, b.1),
                            marker_xml(x, "to", &sizes, b.2, b.3)
                        ),
                    );
                }
            }
            3 => {}
            4 => {
                for a in &unit.anchors {
                    properties(&doc, a, name, change, &mut edits)?;
                }
            }
            _ => {
                if let Some(order) = change.order {
                    let to = match order {
                        Order::Front if at + 1 < all.len() => Some(root.inner.end),
                        Order::Forward if at + 1 < all.len() => Some(all[at + 1].span.end),
                        Order::Backward if at > 0 => Some(all[at - 1].span.start),
                        Order::Back if at > 0 => Some(all[0].span.start),
                        _ => None,
                    };
                    if let Some(to) = to {
                        edits.replace(unit.span.clone(), "");
                        edits.insert(to, doc[unit.span.clone()].to_string());
                    }
                }
            }
        }
        if !edits.is_empty() {
            doc = edits.apply(&doc);
        }
    }
    // Its name, last: the passes above find it by the name it had.
    if let Some(new) = change.rename.as_deref().filter(|n| *n != name) {
        if new.to_lowercase() != name.to_lowercase() {
            super::controls::name_free(&mut s, sheet, new)?;
        }
        let root = scan::tree(&doc, &[]).ok_or(ras_i18n::tr!(
            "描画のパートを読み取れません",
            "Cannot read the drawing part"
        ))?;
        let mut edits = Edits::default();
        for u in units(&root) {
            for a in u.anchors.iter().filter(|a| is_it(&doc, a)) {
                set_name(&doc, a, new, &mut edits);
            }
        }
        doc = edits.apply(&doc);
    }
    if doc == d.doc {
        return Ok(bytes.to_vec());
    }
    s.put(&d.part, doc);
    s.finish(None)
}

use crate::view::drawing::sideways;

/// What [`group_member`] made of the drawing.
struct MemberChanged {
    doc: String,
    rename: Option<String>,
}

/// The `cNvPr` of an object (of its `nv…Pr`).
fn c_nv_pr<'a, 'd>(obj: &'a El<'d>) -> Option<&'a El<'d>> {
    obj.children
        .iter()
        .find(|c| c.local().starts_with("nv"))?
        .child("cNvPr")
}

/// The transform of an object (`a:xfrm` of its shape properties, or a frame's own).
fn xfrm_of<'a, 'd>(obj: &'a El<'d>) -> Option<&'a El<'d>> {
    obj.children
        .iter()
        .find(|c| c.local() == "spPr" || c.local() == "grpSpPr")
        .and_then(|p| p.child("xfrm"))
        .or_else(|| obj.child("xfrm"))
}

/// The numbers of an element of a transform (`off`, `ext`, `chOff`, `chExt`): its `x`/`y` or
/// `cx`/`cy`.
fn pair(doc: &str, xfrm: &El, name: &str) -> Option<(f64, f64)> {
    let el = xfrm.child(name)?;
    let (a, b) = if name.ends_with("xt") {
        ("cx", "cy")
    } else {
        ("x", "y")
    };
    Some((
        el.attr(doc, a)?.parse().ok()?,
        el.attr(doc, b)?.parse().ok()?,
    ))
}

/// A rectangle of a transform: offset and size.
type Rect = ((f64, f64), (f64, f64));

/// A map of the coordinates of a group's objects onto the sheet (px = t + c × s).
#[derive(Clone, Copy)]
struct Map {
    t: (f64, f64),
    s: (f64, f64),
}

impl Map {
    /// The map of the coordinates of the objects of the group whose own rectangle (in this
    /// map's coordinates) is `own` and the rectangle of its objects `ch`.
    fn into(self, own: Rect, ch: Rect) -> Map {
        let k = |e: f64, c: f64| if c > 0.0 { e / c } else { 1.0 };
        let (kx, ky) = (k(own.1.0, ch.1.0), k(own.1.1, ch.1.1));
        Map {
            t: (
                self.t.0 + (own.0.0 - ch.0.0 * kx) * self.s.0,
                self.t.1 + (own.0.1 - ch.0.1 * ky) * self.s.1,
            ),
            s: (self.s.0 * kx, self.s.1 * ky),
        }
    }
}

/// The group's own rectangle and that of its objects (a group without `chOff`/`chExt` has its
/// objects in its own coordinates).
fn group_rects(doc: &str, group: &El) -> Option<(Rect, Rect)> {
    let x = xfrm_of(group)?;
    let own = (pair(doc, x, "off")?, pair(doc, x, "ext")?);
    let ch = match (pair(doc, x, "chOff"), pair(doc, x, "chExt")) {
        (Some(o), Some(e)) if e.0 > 0.0 && e.1 > 0.0 => (o, e),
        _ => own,
    };
    Some((own, ch))
}

/// The objects of a group.
fn members<'a, 'd>(group: &'a El<'d>) -> impl Iterator<Item = &'a El<'d>> {
    group
        .children
        .iter()
        .filter(|c| OBJECTS.contains(&c.local()))
}

/// The groups from the top one (the object of an anchor) down to the one that holds the
/// object `id`, and that object.
fn member_path<'a, 'd>(
    doc: &str,
    group: &'a El<'d>,
    id: u32,
    path: &mut Vec<&'a El<'d>>,
) -> Option<&'a El<'d>> {
    path.push(group);
    for m in members(group) {
        if c_nv_pr(m)
            .and_then(|p| p.attr(doc, "id"))
            .and_then(|v| v.parse::<u32>().ok())
            == Some(id)
        {
            return Some(m);
        }
        if m.local() == "grpSp"
            && let Some(found) = member_path(doc, m, id, path)
        {
            return Some(found);
        }
    }
    path.pop();
    None
}

/// The drawing `doc` with the object `id` of a group (as Excel's `GroupItems` has it)
/// changed: moved and sized (in the group's coordinates, the group made larger where the object
/// goes out of it, as Excel does), given a text, a name, a fill, a line, a rotation, hidden,
/// given a macro, or deleted (with the group when it was its last object). None when no group
/// holds such an object.
fn group_member(
    doc: &str,
    root: &El,
    sizes: &Sizes,
    id: u32,
    name: &str,
    change: &ObjectChange,
) -> Result<Option<MemberChanged>> {
    let mut found = None;
    for u in units(root) {
        for a in &u.anchors {
            let Some(top) = object_of(a).filter(|o| o.local() == "grpSp") else {
                continue;
            };
            let mut path = Vec::new();
            if let Some(m) = member_path(doc, top, id, &mut path) {
                found = Some((u.span.clone(), *a, path, m));
                break;
            }
        }
        if found.is_some() {
            break;
        }
    }
    let Some((span, anchor, path, member)) = found else {
        return Ok(None);
    };
    let label = || {
        c_nv_pr(member)
            .and_then(|p| p.attr(doc, "name"))
            .unwrap_or_else(|| name.to_string())
    };
    if change.placement.is_some()
        || change.print.is_some()
        || change.locked.is_some()
        || change.order.is_some()
        || change.alt_text.is_some()
    {
        return Err(ras_i18n::trf!(
            "`{}` はグループの中の図形のため、オブジェクトの位置関係・印刷・ロック・重なり順・代替テキストは変えられません（グループに対して行ってください）",
            "`{}` is in a group, so its placement, printing, locking, order and alternative text cannot be changed (change the group's)",
            label()
        ));
    }
    let mut edits = Edits::default();
    if change.delete {
        // (The groups it was the last object of go with it, the top one with its anchor.)
        let mut gone = member;
        let mut whole = false;
        for (i, g) in path.iter().enumerate().rev() {
            if members(g).count() > 1 {
                break;
            }
            gone = g;
            whole = i == 0;
        }
        if whole {
            edits.replace(span, "");
        } else {
            edits.replace(gone.span(), "");
        }
        return Ok(Some(MemberChanged {
            doc: edits.apply(doc),
            rename: None,
        }));
    }
    if let Some(place) = &change.place {
        let x = xfrm_of(member).ok_or_else(|| {
            ras_i18n::trf!(
                "`{}` の位置を読み取れません",
                "Cannot read the position of `{}`",
                label()
            )
        })?;
        // The map of each group's objects onto the sheet, from the top one.
        let top_box = anchor_box(doc, sizes, anchor).ok_or_else(|| {
            ras_i18n::trf!(
                "`{}` の位置を読み取れません",
                "Cannot read the position of `{}`",
                label()
            )
        })?;
        let (top_own, _) = group_rects(doc, path[0]).ok_or_else(|| {
            ras_i18n::trf!(
                "`{}` の位置を読み取れません",
                "Cannot read the position of `{}`",
                label()
            )
        })?;
        let k = |e: f64, c: f64| if e > 0.0 { c / e } else { 1.0 / EMU_PX };
        let sheet_map = Map {
            t: (
                top_box.0 - top_own.0.0 * k(top_own.1.0, top_box.2 - top_box.0),
                top_box.1 - top_own.0.1 * k(top_own.1.1, top_box.3 - top_box.1),
            ),
            s: (
                k(top_own.1.0, top_box.2 - top_box.0),
                k(top_own.1.1, top_box.3 - top_box.1),
            ),
        };
        let mut maps = vec![sheet_map];
        for g in &path {
            let (own, ch) = group_rects(doc, g).unwrap_or_default();
            let last = *maps.last().unwrap_or(&sheet_map);
            maps.push(last.into(own, ch));
        }
        let inner = *maps.last().unwrap_or(&sheet_map);
        let was = (
            pair(doc, x, "off").unwrap_or_default(),
            pair(doc, x, "ext").unwrap_or_default(),
        );
        let now_px = (
            inner.t.0 + was.0.0 * inner.s.0,
            inner.t.1 + was.0.1 * inner.s.1,
            inner.t.0 + (was.0.0 + was.1.0) * inner.s.0,
            inner.t.1 + (was.0.1 + was.1.1) * inner.s.1,
        );
        let b = box_of(sizes, place, (now_px.2 - now_px.0, now_px.3 - now_px.1));
        let to_child = |m: Map, b: (f64, f64, f64, f64)| -> Rect {
            let d = |v: f64| if v != 0.0 { v } else { 1.0 };
            (
                ((b.0 - m.t.0) / d(m.s.0), (b.1 - m.t.1) / d(m.s.1)),
                ((b.2 - b.0) / d(m.s.0), (b.3 - b.1) / d(m.s.1)),
            )
        };
        let mut rect = to_child(inner, b);
        let round = |r: Rect| -> Rect {
            (
                (r.0.0.round(), r.0.1.round()),
                (r.1.0.round().max(0.0), r.1.1.round().max(0.0)),
            )
        };
        rect = round(rect);
        set_rect(doc, x, "off", "ext", rect, &mut edits);
        // The groups made larger where it goes out of them, from the one that holds it up.
        let mut child: (&El, Rect) = (member, rect);
        for (i, g) in path.iter().enumerate().rev() {
            let Some((own, ch)) = group_rects(doc, g) else {
                break;
            };
            let mut lo = ch.0;
            let mut hi = (ch.0.0 + ch.1.0, ch.0.1 + ch.1.1);
            for m in members(g) {
                let r = if std::ptr::eq(m, child.0) {
                    child.1
                } else {
                    match xfrm_of(m)
                        .and_then(|x| Some((pair(doc, x, "off")?, pair(doc, x, "ext")?)))
                    {
                        Some(r) => r,
                        None => continue,
                    }
                };
                lo = (lo.0.min(r.0.0), lo.1.min(r.0.1));
                hi = (hi.0.max(r.0.0 + r.1.0), hi.1.max(r.0.1 + r.1.1));
            }
            let new_ch: Rect = (lo, (hi.0 - lo.0, hi.1 - lo.1));
            if new_ch == ch {
                break;
            }
            let k = |e: f64, c: f64| if c > 0.0 { e / c } else { 1.0 };
            let (kx, ky) = (k(own.1.0, ch.1.0), k(own.1.1, ch.1.1));
            let new_own = round((
                (
                    own.0.0 + (new_ch.0.0 - ch.0.0) * kx,
                    own.0.1 + (new_ch.0.1 - ch.0.1) * ky,
                ),
                (new_ch.1.0 * kx, new_ch.1.1 * ky),
            ));
            let Some(gx) = xfrm_of(g) else { break };
            set_rect(doc, gx, "off", "ext", new_own, &mut edits);
            set_rect(doc, gx, "chOff", "chExt", round(new_ch), &mut edits);
            if i == 0 {
                // The top group's anchor: its new box on the sheet.
                let m = maps[0];
                let b = (
                    m.t.0 + new_own.0.0 * m.s.0,
                    m.t.1 + new_own.0.1 * m.s.1,
                    m.t.0 + (new_own.0.0 + new_own.1.0) * m.s.0,
                    m.t.1 + (new_own.0.1 + new_own.1.1) * m.s.1,
                );
                write_anchor(doc, anchor, sizes, b, &mut edits);
            }
            child = (g, new_own);
        }
    }
    if let Some(text) = &change.text {
        if member.local() != "sp" {
            return Err(ras_i18n::trf!(
                "`{}` には文字を入れられません（図形・テキスト ボックスに入れられます）",
                "`{}` cannot hold text (shapes and text boxes can)",
                label()
            ));
        }
        set_text(doc, member, text, &mut edits);
    }
    style(doc, root, member, &label(), change, &mut edits)?;
    text_box(doc, member, &label(), change, &mut edits)?;
    let mut own: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(on) = change.lock_text {
        own.push(("fLocksText", (!on).then(|| "0".to_string())));
    }
    if let Some(m) = &change.macro_name {
        if member.local() == "grpSp" {
            return Err(ras_i18n::trf!(
                "`{}` にはマクロを登録できません",
                "A macro cannot be assigned to `{}`",
                label()
            ));
        }
        own.push((
            "macro",
            Some(m.as_deref().map(super::macro_value).unwrap_or_default()),
        ));
    }
    if !own.is_empty() {
        edits.replace(member.open.clone(), tag_with(doc, member, &own));
    }
    let rename = change.rename.clone().filter(|n| *n != label());
    if let Some(pr) = c_nv_pr(member)
        && (change.hidden.is_some() || rename.is_some())
    {
        let mut attrs: Vec<(&str, Option<String>)> = Vec::new();
        if let Some(n) = &rename {
            attrs.push(("name", Some(n.clone())));
        }
        if let Some(h) = change.hidden {
            attrs.push(("hidden", h.then(|| "1".to_string())));
        }
        edits.replace(pr.span(), with_attrs(&doc[pr.span()], &attrs));
    }
    Ok(Some(MemberChanged {
        doc: edits.apply(doc),
        rename,
    }))
}

/// The two elements `a` (`x`, `y`) and `b` (`cx`, `cy`) of a transform written for `r`.
fn set_rect(doc: &str, xfrm: &El, a: &str, b: &str, r: Rect, edits: &mut Edits) {
    if let Some(el) = xfrm.child(a) {
        scan::set_attr(
            doc,
            el.open.clone(),
            "x",
            &(r.0.0 as i64).to_string(),
            edits,
        );
        scan::set_attr(
            doc,
            el.open.clone(),
            "y",
            &(r.0.1 as i64).to_string(),
            edits,
        );
    }
    if let Some(el) = xfrm.child(b) {
        scan::set_attr(
            doc,
            el.open.clone(),
            "cx",
            &(r.1.0 as i64).to_string(),
            edits,
        );
        scan::set_attr(
            doc,
            el.open.clone(),
            "cy",
            &(r.1.1 as i64).to_string(),
            edits,
        );
    }
}

/// The rotation of an object (degrees; its transform's `rot`).
fn rot_of(doc: &str, obj: &El) -> f64 {
    obj.children
        .iter()
        .find(|c| c.local() == "spPr" || c.local() == "grpSpPr")
        .and_then(|p| p.child("xfrm"))
        .and_then(|x| x.attr(doc, "rot"))
        .and_then(|r| r.parse::<f64>().ok())
        .map_or(0.0, |r| r / 60000.0)
}

/// A box turned a quarter around its center (width and height swapped) when `rot` turns it
/// sideways: an object's box from its anchor, and its anchor from its box.
fn turn_box(b: (f64, f64, f64, f64), rot: f64) -> (f64, f64, f64, f64) {
    if !sideways(rot) {
        return b;
    }
    let (cx, cy) = ((b.0 + b.2) / 2.0, (b.1 + b.3) / 2.0);
    let (hw, hh) = ((b.2 - b.0) / 2.0, (b.3 - b.1) / 2.0);
    (cx - hh, cy - hw, cx + hh, cy + hw)
}

/// The anchor of an object written for a box (px): its markers, or its position and size.
pub(super) fn write_anchor(
    doc: &str,
    a: &El,
    sizes: &Sizes,
    b: (f64, f64, f64, f64),
    edits: &mut Edits,
) {
    let (x0, y0) = (b.0.max(0.0), b.1.max(0.0));
    let (x1, y1) = (b.2.max(x0), b.3.max(y0));
    let x = scan::prefix(a.name).to_string();
    for (tag, px, py) in [("from", x0, y0), ("to", x1, y1)] {
        if let Some(m) = a.child(tag) {
            edits.replace(m.span(), marker_xml(&x, tag, sizes, px, py));
        }
    }
    if let Some(p) = a.child("pos") {
        scan::set_attr(doc, p.open.clone(), "x", &emu(x0).to_string(), edits);
        scan::set_attr(doc, p.open.clone(), "y", &emu(y0).to_string(), edits);
    }
    if let Some(e) = a.child("ext") {
        scan::set_attr(doc, e.open.clone(), "cx", &emu(x1 - x0).to_string(), edits);
        scan::set_attr(doc, e.open.clone(), "cy", &emu(y1 - y0).to_string(), edits);
    }
}

/// The offset and size of an object's transform written for its box (px).
pub(super) fn write_xfrm(doc: &str, obj: &El, b: (f64, f64, f64, f64), edits: &mut Edits) {
    let Some(xfrm) = obj
        .children
        .iter()
        .find(|c| c.local() == "spPr" || c.local() == "grpSpPr")
        .and_then(|p| p.child("xfrm"))
    else {
        return;
    };
    if let Some(off) = xfrm.child("off") {
        scan::set_attr(doc, off.open.clone(), "x", &emu(b.0).to_string(), edits);
        scan::set_attr(doc, off.open.clone(), "y", &emu(b.1).to_string(), edits);
    }
    if let Some(ext) = xfrm.child("ext") {
        scan::set_attr(
            doc,
            ext.open.clone(),
            "cx",
            &emu(b.2 - b.0).to_string(),
            edits,
        );
        scan::set_attr(
            doc,
            ext.open.clone(),
            "cy",
            &emu(b.3 - b.1).to_string(),
            edits,
        );
    }
}

/// The fills of shape properties (`EG_FillProperties`).
const FILLS: [&str; 6] = [
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
];

/// The fill, line, rotation and flips of an object of the drawing changed (its shape
/// properties, `spPr`, written again with its children in the schema's order).
fn style(
    doc: &str,
    root: &El,
    obj: &El,
    name: &str,
    change: &ObjectChange,
    edits: &mut Edits,
) -> Result<()> {
    let kind = obj.local();
    let fill = change.fill.as_ref();
    let line = change.line.is_some() || change.line_width.is_some();
    let turn = change.rotation.is_some() || change.flip_h.is_some() || change.flip_v.is_some();
    let adjust = change.adjust.as_ref();
    let fx = change.shadow.is_some() || change.glow.is_some() || change.reflection.is_some();
    if !(fill.is_some() || line || turn || adjust.is_some() || fx) {
        return Ok(());
    }
    if adjust.is_some() && kind != "sp" && kind != "cxnSp" {
        return Err(ras_i18n::trf!(
            "`{name}` は図形ではないため、調整ハンドル（`adjust`）はありません",
            "`{name}` is not a shape, so it has no adjustment handles (`adjust`)"
        ));
    }
    if kind == "graphicFrame" {
        return Err(ras_i18n::trf!(
            "`{name}` はグラフのため、ここでは書式・回転を変えられません（Excel で行ってください）",
            "`{name}` is a chart, so its format and rotation cannot be changed here (do it in Excel)"
        ));
    }
    if fx && kind == "grpSp" {
        return Err(ras_i18n::trf!(
            "`{name}` はグループのため、効果を変えられません（グループの中の図形ごとに Excel で行ってください）",
            "`{name}` is a group, so its effects cannot be changed (do it in Excel for each shape in the group)"
        ));
    }
    if (fill.is_some() || line) && kind == "grpSp" {
        return Err(ras_i18n::trf!(
            "`{name}` はグループのため、塗りつぶし・線を変えられません（グループの中の図形ごとに Excel で行ってください）",
            "`{name}` is a group, so its fill and line cannot be changed (do it in Excel for each shape in the group)"
        ));
    }
    if fill.is_some() && kind == "cxnSp" {
        return Err(ras_i18n::trf!(
            "`{name}` は線のため、塗りつぶしはありません",
            "`{name}` is a line, so it has no fill"
        ));
    }
    let Some(props) = obj
        .children
        .iter()
        .find(|c| c.local() == "spPr" || c.local() == "grpSpPr")
    else {
        return Err(ras_i18n::trf!(
            "`{name}` の書式を読み取れません",
            "Cannot read the format of `{name}`"
        ));
    };
    // The prefix of DrawingML: as its children have it, as the drawing declares it, or `a:`
    // declared where it is written.
    let (a, decl) = match props
        .children
        .first()
        .map(|c| scan::prefix(c.name).to_string())
        .or_else(|| ns_prefix(doc, root, A_NS))
    {
        Some(p) => (p, String::new()),
        None => ("a:".to_string(), format!(" xmlns:a=\"{A_NS}\"")),
    };
    let color_xml = |c: &Option<String>| match c {
        Some(c) => format!("<{a}solidFill{decl}><{a}srgbClr val=\"{c}\"/></{a}solidFill>"),
        None => format!("<{a}noFill{decl}/>"),
    };
    let mut kids: Vec<(String, String)> = props
        .children
        .iter()
        .map(|c| (c.local().to_string(), doc[c.span()].to_string()))
        .collect();
    let mut changed = false;
    if let Some(adjust) = adjust {
        let Some(i) = kids.iter().position(|k| k.0 == "prstGeom") else {
            return Err(ras_i18n::trf!(
                "`{name}` は既定の図形（prstGeom）ではないため、調整ハンドルはありません",
                "`{name}` is not a preset shape (prstGeom), so it has no adjustment handles"
            ));
        };
        kids[i].1 = with_adjust(&kids[i].1, adjust).ok_or_else(|| {
            ras_i18n::trf!(
                "`{name}` の形状（prstGeom）を読み取れません",
                "Cannot read the geometry (prstGeom) of `{name}`"
            )
        })?;
        changed = true;
    }
    if turn {
        let Some(i) = kids.iter().position(|k| k.0 == "xfrm") else {
            return Err(ras_i18n::trf!(
                "`{name}` の位置と大きさ（xfrm）を読み取れません",
                "Cannot read the position and size (xfrm) of `{name}`"
            ));
        };
        let mut attrs: Vec<(&str, Option<String>)> = Vec::new();
        if let Some(deg) = change.rotation {
            let rot = ((deg * 60000.0).round() as i64).rem_euclid(21_600_000);
            attrs.push(("rot", (rot != 0).then(|| rot.to_string())));
        }
        for (key, on) in [("flipH", change.flip_h), ("flipV", change.flip_v)] {
            if let Some(on) = on {
                attrs.push((key, on.then(|| "1".to_string())));
            }
        }
        kids[i].1 = with_attrs(&kids[i].1, &attrs);
        changed = true;
    }
    if let Some(fill) = fill {
        kids.retain(|k| !FILLS.contains(&k.0.as_str()));
        let at = kids
            .iter()
            .rposition(|k| matches!(k.0.as_str(), "xfrm" | "custGeom" | "prstGeom"))
            .map_or(0, |i| i + 1);
        kids.insert(at, ("solidFill".into(), color_xml(fill)));
        changed = true;
    }
    if line {
        let w = change
            .line_width
            .map(|pt| ((pt * 12700.0).round() as i64).to_string());
        match kids.iter().position(|k| k.0 == "ln") {
            Some(i) => {
                let ln = match &w {
                    Some(w) => with_attrs(&kids[i].1, &[("w", Some(w.clone()))]),
                    None => kids[i].1.clone(),
                };
                let ln_el = scan::tree(&ln, &[]).ok_or(ras_i18n::tr!(
                    "線の書式を読み取れません",
                    "Cannot read the line format"
                ))?;
                let mut inner: Vec<String> = ln_el
                    .children
                    .iter()
                    .filter(|c| change.line.is_none() || !FILLS.contains(&c.local()))
                    .map(|c| ln[c.span()].to_string())
                    .collect();
                if let Some(c) = &change.line {
                    // (The line's fill comes first in it.)
                    inner.insert(0, color_xml(c));
                }
                kids[i].1 = format!(
                    "{}{}</{}>",
                    open_tag(&ln, &ln_el),
                    inner.concat(),
                    ln_el.name
                );
            }
            None => {
                let at = kids
                    .iter()
                    .rposition(|k| {
                        matches!(k.0.as_str(), "xfrm" | "custGeom" | "prstGeom")
                            || FILLS.contains(&k.0.as_str())
                    })
                    .map_or(0, |i| i + 1);
                let w = w.map(|w| format!(" w=\"{w}\"")).unwrap_or_default();
                let fill = change.line.as_ref().map(color_xml).unwrap_or_default();
                kids.insert(at, ("ln".into(), format!("<{a}ln{w}{decl}>{fill}</{a}ln>")));
            }
        }
        changed = true;
    }
    if fx {
        effects(&mut kids, &a, &decl, change, name)?;
        changed = true;
    }
    if changed {
        let body: String = kids.into_iter().map(|k| k.1).collect();
        edits.replace(
            props.span(),
            format!("{}{body}</{}>", open_tag(doc, props), props.name),
        );
    }
    Ok(())
}

/// The start tag of an element with attributes set, or (None) taken away.
pub(super) fn tag_with(doc: &str, el: &El, attrs: &[(&str, Option<String>)]) -> String {
    let tag = open_tag(doc, el);
    let close = format!("</{}>", el.name);
    let done = with_attrs(&format!("{tag}{close}"), attrs);
    done.strip_suffix(&close).map_or(tag, str::to_string)
}

/// プロパティ of an object changed: オブジェクトの位置関係 (its anchor's `editAs`; none for
/// `twoCell`, as Excel writes it), オブジェクトを印刷する and ロック (its `clientData`'s
/// `fPrintsWithSheet`, `fLocksWithSheet`: "0" when off), テキストをロックする (a shape's
/// `fLocksText`).
fn properties(
    doc: &str,
    a: &El,
    name: &str,
    change: &ObjectChange,
    edits: &mut Edits,
) -> Result<()> {
    let off = |on: bool| (!on).then(|| "0".to_string());
    if let Some(p) = &change.placement {
        edits.replace(
            a.open.clone(),
            tag_with(doc, a, &[("editAs", (p != "twoCell").then(|| p.clone()))]),
        );
    }
    let mut data: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(on) = change.print {
        data.push(("fPrintsWithSheet", off(on)));
    }
    if let Some(on) = change.locked {
        data.push(("fLocksWithSheet", off(on)));
    }
    if !data.is_empty() {
        let x = scan::prefix(a.name);
        match a.child("clientData") {
            Some(c) => edits.replace(c.span(), with_attrs(&doc[c.span()], &data)),
            None => edits.insert(a.inner.end, with_attrs(&format!("<{x}clientData/>"), &data)),
        }
    }
    // Of the object itself: テキストをロックする, the macro it runs (as `Shape.OnAction`
    // assigns it: `macro` of its element, as written).
    let mut own: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(on) = change.lock_text {
        object_of(a).filter(|o| o.local() == "sp").ok_or_else(|| {
            ras_i18n::trf!("`{name}` には文字がないため、テキストのロックはありません（図形・テキスト ボックスにあります）", "`{name}` has no text, so it has no text locking (shapes and text boxes have it)")
        })?;
        own.push(("fLocksText", off(on)));
    }
    if let Some(m) = &change.macro_name {
        object_of(a)
            .filter(|o| o.local() != "grpSp")
            .ok_or_else(|| {
                ras_i18n::trf!(
                    "`{name}` にはマクロを登録できません",
                    "A macro cannot be assigned to `{name}`"
                )
            })?;
        own.push((
            "macro",
            Some(m.as_deref().map(super::macro_value).unwrap_or_default()),
        ));
    }
    if let Some(obj) = object_of(a).filter(|_| !own.is_empty()) {
        edits.replace(obj.open.clone(), tag_with(doc, obj, &own));
    }
    // 表示 (`Shape.Visible`): its `cNvPr`'s `hidden`.
    if let Some(hidden) = change.hidden
        && let Some(pr) = first(a, "cNvPr")
    {
        edits.replace(
            pr.span(),
            with_attrs(
                &doc[pr.span()],
                &[("hidden", hidden.then(|| "1".to_string()))],
            ),
        );
    }
    Ok(())
}

/// The objects set not to size with the cells (`editAs="oneCell"`) or not to move with them
/// either (`absolute`) as they were (`before`) after the columns' widths or the rows' heights
/// changed (or rows and columns were hidden or shown again), as Excel keeps them: their anchor
/// written again for their size, or their place too.
pub(super) fn keep_placed(before: &[u8], after: Vec<u8>) -> Result<Vec<u8>> {
    let fixed = |bytes: &[u8]| -> bool {
        let Ok(mut zip) = zip::ZipArchive::new(std::io::Cursor::new(bytes)) else {
            return false;
        };
        let names: Vec<String> = zip
            .file_names()
            .filter(|n| n.starts_with("xl/drawings/") && n.ends_with(".xml"))
            .map(str::to_string)
            .collect();
        names.iter().any(|n| {
            let mut text = String::new();
            zip.by_name(n)
                .ok()
                .and_then(|mut f| std::io::Read::read_to_string(&mut f, &mut text).ok())
                .is_some()
                && (text.contains("editAs=\"oneCell\"") || text.contains("editAs=\"absolute\""))
        })
    };
    if before == after.as_slice() || !fixed(&after) {
        return Ok(after);
    }
    let (old, new) = (Book::open_bytes(before)?, Book::open_bytes(&after)?);
    let mut out = after;
    for si in 0..new.sheet_count() {
        let Some(sheet) = new.sheet_name(si).map(str::to_string) else {
            continue;
        };
        let (Some(was), Some(now)) = (
            old.find_sheet(&sheet).and_then(|i| old.sizes(i)),
            new.sizes(si),
        ) else {
            continue;
        };
        let mut s = Sheet::open(&out, &sheet)?;
        let Some(d) = drawing_of(&mut s, false)? else {
            continue;
        };
        let Some(root) = scan::tree(&d.doc, &[]) else {
            continue;
        };
        // Where each object was, read from the drawing as it was with the sizes as they were:
        // the edit has already moved the markers of the new drawing with the cells, so they
        // cannot be read with the old sizes (a picture in a tall row then came out several rows
        // taller). The objects are matched in order; when their number changed, the new markers
        // are read as before.
        let old_doc = match old
            .find_sheet(&sheet)
            .and_then(|_| Sheet::open(before, &sheet).ok())
        {
            Some(mut os) => drawing_of(&mut os, false)?.map(|od| od.doc),
            None => None,
        };
        let old_root = old_doc.as_deref().and_then(|doc| scan::tree(doc, &[]));
        let old_anchors: Vec<&scan::El> = old_root
            .as_ref()
            .map(|r| units(r).into_iter().flat_map(|u| u.anchors).collect())
            .unwrap_or_default();
        let new_count: usize = units(&root).iter().map(|u| u.anchors.len()).sum();
        let matched = old_anchors.len() == new_count;
        let mut edits = Edits::default();
        let mut index = 0usize;
        for unit in units(&root) {
            for a in unit.anchors {
                let i = index;
                index += 1;
                let mode = a.attr(&d.doc, "editAs");
                if a.local() != "twoCellAnchor"
                    || !matches!(mode.as_deref(), Some("oneCell" | "absolute"))
                {
                    continue;
                }
                let was_box = match (matched, old_doc.as_deref()) {
                    (true, Some(doc)) => anchor_box(doc, &was, old_anchors[i]),
                    _ => anchor_box(&d.doc, &was, a),
                };
                let (Some(b), Some(from)) = (was_box, a.child("from")) else {
                    continue;
                };
                let b = if mode.as_deref() == Some("absolute") {
                    b
                } else {
                    let Some((x, y)) = marker_point(&d.doc, &now, from) else {
                        continue;
                    };
                    (x, y, x + b.2 - b.0, y + b.3 - b.1)
                };
                // (Written again only where its markers change: an offset past its cell's
                // edge is one into the next.)
                let x = scan::prefix(a.name);
                let same = |tag: &str, px: f64, py: f64| {
                    a.child(tag)
                        .is_some_and(|m| d.doc[m.span()] == marker_xml(x, tag, &now, px, py))
                };
                if same("from", b.0, b.1) && same("to", b.2, b.3) {
                    continue;
                }
                write_anchor(&d.doc, a, &now, b, &mut edits);
            }
        }
        if !edits.is_empty() {
            s.put(&d.part, edits.apply(&d.doc));
            out = s.finish(None)?;
        }
    }
    Ok(out)
}

/// The effects of an effect list in the schema's order.
const EFFECTS: [&str; 8] = [
    "blur",
    "fillOverlay",
    "glow",
    "innerShdw",
    "outerShdw",
    "prstShdw",
    "reflection",
    "softEdge",
];

/// The effects of shape properties (their children `kids`) changed: 影 (`outerShdw`), 光彩
/// (`glow`), 反射 (`reflection`) set or taken away in its `effectLst` (made after the fill and
/// the line when it has none), the other effects it has kept. `a` is the prefix of DrawingML,
/// `decl` its declaration where it is not declared.
fn effects(
    kids: &mut Vec<(String, String)>,
    a: &str,
    decl: &str,
    change: &ObjectChange,
    name: &str,
) -> Result<()> {
    if kids.iter().any(|k| k.0 == "effectDag") {
        return Err(ras_i18n::trf!(
            "`{name}` の効果は組み合わせ（effectDag）で書かれているため、ここでは変えられません（Excel で行ってください）",
            "The effects of `{name}` are written as a combination (effectDag), so they cannot be changed here (do it in Excel)"
        ));
    }
    let at = kids.iter().position(|k| k.0 == "effectLst");
    let (mut list, open, close, p) = match at {
        Some(i) => {
            let text = &kids[i].1;
            let el = scan::tree(text, &[]).ok_or(ras_i18n::tr!(
                "効果の書式を読み取れません",
                "Cannot read the effect format"
            ))?;
            let list: Vec<(String, String)> = el
                .children
                .iter()
                .map(|c| (c.local().to_string(), text[c.span()].to_string()))
                .collect();
            (
                list,
                open_tag(text, &el),
                format!("</{}>", el.name),
                scan::prefix(el.name).to_string(),
            )
        }
        None => (
            Vec::new(),
            format!("<{a}effectLst{decl}>"),
            format!("</{a}effectLst>"),
            a.to_string(),
        ),
    };
    for (kind, eff) in [
        ("glow", &change.glow),
        ("outerShdw", &change.shadow),
        ("reflection", &change.reflection),
    ] {
        let Some(eff) = eff else { continue };
        let i = list.iter().position(|k| k.0 == kind);
        match (eff, i) {
            (None, Some(i)) => {
                list.remove(i);
            }
            (None, None) => {}
            (Some(e), i) => {
                let new =
                    effect_xml(kind, i.map(|i| list[i].1.as_str()), e, &p).ok_or_else(|| {
                        ras_i18n::trf!(
                            "`{name}` の効果（{kind}）を読み取れません",
                            "Cannot read the effect ({kind}) of `{name}`"
                        )
                    })?;
                match i {
                    Some(i) => list[i].1 = new,
                    None => list.push((kind.to_string(), new)),
                }
            }
        }
    }
    list.sort_by_key(|k| {
        EFFECTS
            .iter()
            .position(|e| *e == k.0)
            .unwrap_or(EFFECTS.len())
    });
    let body: String = list.into_iter().map(|k| k.1).collect();
    let text = format!("{open}{body}{close}");
    match at {
        Some(i) => kids[i].1 = text,
        None => {
            let at = kids
                .iter()
                .rposition(|k| {
                    matches!(k.0.as_str(), "xfrm" | "custGeom" | "prstGeom" | "ln")
                        || FILLS.contains(&k.0.as_str())
                })
                .map_or(0, |i| i + 1);
            kids.insert(at, ("effectLst".into(), text));
        }
    }
    Ok(())
}

/// An effect (its text) with the values given set: on what it has (`old`), else on Excel's first
/// preset of its kind (影: 外側 オフセット: 右下; 光彩: 5 pt, アクセント 1; 反射: 弱 接触).
fn effect_xml(kind: &str, old: Option<&str>, e: &Effect, p: &str) -> Option<String> {
    let base = match old {
        Some(t) => t.to_string(),
        None => match kind {
            "outerShdw" => format!(
                "<{p}outerShdw blurRad=\"50800\" dist=\"38100\" dir=\"2700000\" algn=\"tl\" rotWithShape=\"0\"><{p}prstClr val=\"black\"><{p}alpha val=\"40000\"/></{p}prstClr></{p}outerShdw>"
            ),
            "glow" => format!(
                "<{p}glow rad=\"63500\"><{p}schemeClr val=\"accent1\"><{p}satMod val=\"175000\"/><{p}alpha val=\"40000\"/></{p}schemeClr></{p}glow>"
            ),
            _ => format!(
                "<{p}reflection blurRad=\"6350\" stA=\"52000\" endA=\"300\" endPos=\"35000\" dir=\"5400000\" sy=\"-100000\" algn=\"bl\" rotWithShape=\"0\"/>"
            ),
        },
    };
    let emu = |pt: f64| Some(((pt * 12700.0).round() as i64).to_string());
    let mut attrs: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(b) = e.blur {
        attrs.push(("blurRad", emu(b)));
    }
    if let Some(d) = e.distance {
        attrs.push(("dist", emu(d)));
    }
    if let Some(deg) = e.angle {
        let dir = ((deg * 60000.0).round() as i64).rem_euclid(21_600_000);
        attrs.push(("dir", Some(dir.to_string())));
    }
    match kind {
        "glow" => {
            if let Some(s) = e.size {
                attrs.push(("rad", emu(s)));
            }
        }
        "reflection" => {
            if let Some(t) = e.transparency {
                attrs.push((
                    "stA",
                    Some((((100.0 - t) * 1000.0).round() as i64).to_string()),
                ));
            }
            if let Some(s) = e.size {
                attrs.push(("endPos", Some(((s * 1000.0).round() as i64).to_string())));
            }
        }
        _ => {}
    }
    let text = with_attrs(&base, &attrs);
    if kind == "reflection" || (e.color.is_none() && e.transparency.is_none()) {
        return Some(text);
    }
    // The color: the one given, else the one it has with its changes (but its alpha); then the
    // alpha of the transparency given, else of what it had.
    let el = scan::tree(&text, &[])?;
    let old_color = el.children.first();
    let old_alpha = old_color
        .and_then(|c| c.child("alpha"))
        .map(|al| text[al.span()].to_string());
    let alpha = match e.transparency {
        Some(t) => {
            let v = ((100.0 - t) * 1000.0).round() as i64;
            (v < 100_000).then(|| format!("<{p}alpha val=\"{v}\"/>"))
        }
        None => old_alpha,
    }
    .unwrap_or_default();
    let color = match (&e.color, old_color) {
        (Some(c), _) => format!("<{p}srgbClr val=\"{c}\">{alpha}</{p}srgbClr>"),
        (None, Some(c)) => {
            let mods: String = c
                .children
                .iter()
                .filter(|m| m.local() != "alpha")
                .map(|m| text[m.span()].to_string())
                .collect();
            format!("{}{mods}{alpha}</{}>", open_tag(&text, c), c.name)
        }
        (None, None) => format!("<{p}prstClr val=\"black\">{alpha}</{p}prstClr>"),
    };
    let rest: String = el
        .children
        .iter()
        .skip(usize::from(old_color.is_some()))
        .map(|c| text[c.span()].to_string())
        .collect();
    Some(format!(
        "{}{color}{rest}</{}>",
        open_tag(&text, &el),
        el.name
    ))
}

/// The text box of a shape changed (its `bodyPr`): the vertical alignment, the wrapping, the
/// margins, the text let out of the shape or not, the shape sized to its text or not. A shape
/// without a text body gets one, empty.
fn text_box(
    doc: &str,
    obj: &El,
    name: &str,
    change: &ObjectChange,
    edits: &mut Edits,
) -> Result<()> {
    if change.text_anchor.is_none()
        && change.text_wrap.is_none()
        && change.inset.is_none()
        && change.horz_overflow.is_none()
        && change.vert_overflow.is_none()
        && change.text_auto_fit.is_none()
    {
        return Ok(());
    }
    if obj.local() != "sp" {
        return Err(ras_i18n::trf!(
            "`{name}` には文字がないため、テキスト ボックスの設定はありません（図形・テキスト ボックスにあります）",
            "`{name}` has no text, so it has no text box settings (shapes and text boxes have them)"
        ));
    }
    let emu = |pt: f64| Some(((pt * 12700.0).round() as i64).to_string());
    let mut attrs: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(a) = &change.text_anchor {
        attrs.push(("anchor", Some(a.clone())));
    }
    if let Some(w) = change.text_wrap {
        attrs.push(("wrap", Some(if w { "square" } else { "none" }.into())));
    }
    if let Some(v) = &change.vert_overflow {
        attrs.push(("vertOverflow", Some(v.clone())));
    }
    if let Some(h) = &change.horz_overflow {
        attrs.push(("horzOverflow", Some(h.clone())));
    }
    if let Some(four) = change.inset {
        for (k, v) in ["lIns", "tIns", "rIns", "bIns"].into_iter().zip(four) {
            if let Some(pt) = v {
                attrs.push((k, emu(pt)));
            }
        }
    }
    match obj.child("txBody") {
        Some(body) => {
            let Some(pr) = body.child("bodyPr") else {
                return Err(ras_i18n::trf!(
                    "`{name}` の文字の書式（bodyPr）を読み取れません",
                    "Cannot read the text format (bodyPr) of `{name}`"
                ));
            };
            let pr_text = with_attrs(&doc[pr.span()], &attrs);
            edits.replace(pr.span(), with_auto_fit(&pr_text, change.text_auto_fit));
        }
        None => {
            // As a new shape's text body (centered), with what is set.
            let x = scan::prefix(obj.name);
            let pr = with_auto_fit(
                &with_attrs(
                    "<a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" anchor=\"ctr\"/>",
                    &attrs,
                ),
                change.text_auto_fit,
            );
            let at = obj.children.last().map_or(obj.inner.end, |c| c.end);
            edits.insert(
                at,
                format!("<{x}txBody>{pr}<a:lstStyle/><a:p><a:pPr algn=\"ctr\"/></a:p></{x}txBody>"),
            );
        }
    }
    Ok(())
}

/// A `bodyPr` (its text) with the shape sized to its text (`spAutoFit`) or not (`on`; None: as
/// it is): an autofit it has (`spAutoFit`, `normAutofit`, `noAutofit`) taken away first; the new
/// one after a text warp (`prstTxWarp`), as the schema orders them.
fn with_auto_fit(text: &str, on: Option<bool>) -> String {
    let Some(on) = on else {
        return text.to_string();
    };
    let Some(el) = scan::tree(text, &[]) else {
        return text.to_string();
    };
    let a = scan::prefix(el.name);
    let fits = ["spAutoFit", "normAutofit", "noAutofit"];
    let kids: Vec<&str> = el
        .children
        .iter()
        .filter(|c| !fits.contains(&c.local()))
        .map(|c| &text[c.span()])
        .collect();
    let mut inner: Vec<String> = kids.iter().map(|k| k.to_string()).collect();
    if on {
        let at = el
            .children
            .iter()
            .filter(|c| !fits.contains(&c.local()))
            .position(|c| c.local() == "prstTxWarp")
            .map_or(0, |i| i + 1);
        inner.insert(at, format!("<{a}spAutoFit/>"));
    }
    let open = open_tag(text, &el);
    if inner.is_empty() {
        format!("{}/>", open.trim_end_matches('>').trim_end_matches('/'))
    } else {
        format!("{open}{}</{}>", inner.concat(), el.name)
    }
}

/// A preset geometry (`prstGeom`, its text) with adjust values set: those it has by the names
/// given replaced, the others kept, the new ones after them (`<gd name="adj" fmla="val N"/>`).
fn with_adjust(text: &str, adjust: &[(String, i64)]) -> Option<String> {
    let el = scan::tree(text, &[])?;
    let a = scan::prefix(el.name);
    let gd = |n: &str, v: i64| format!("<{a}gd name=\"{n}\" fmla=\"val {v}\"/>");
    let mut kids: Vec<String> = Vec::new();
    let mut list: Vec<(Option<String>, String)> = Vec::new();
    let mut av: Option<&El> = None;
    for c in &el.children {
        if c.local() == "avLst" && av.is_none() {
            av = Some(c);
            kids.push(String::new());
        } else {
            kids.push(text[c.span()].to_string());
        }
    }
    if let Some(av) = av {
        for g in &av.children {
            list.push((g.attr(text, "name"), text[g.span()].to_string()));
        }
    }
    for (n, v) in adjust {
        match list.iter_mut().find(|g| g.0.as_deref() == Some(n.as_str())) {
            Some(g) => g.1 = gd(n, *v),
            None => list.push((Some(n.clone()), gd(n, *v))),
        }
    }
    let body: String = list.into_iter().map(|g| g.1).collect();
    let av_xml = match av {
        Some(av) => format!("{}{body}</{}>", open_tag(text, av), av.name),
        None => format!("<{a}avLst>{body}</{a}avLst>"),
    };
    match kids.iter().position(String::is_empty) {
        Some(i) => kids[i] = av_xml,
        // (avLst comes first in prstGeom.)
        None => kids.insert(0, av_xml),
    }
    Some(format!(
        "{}{}</{}>",
        open_tag(text, &el),
        kids.concat(),
        el.name
    ))
}

/// The start tag of an element written as one with content (`<a/>` → `<a>`).
fn open_tag(doc: &str, el: &El) -> String {
    let tag = &doc[el.open.clone()];
    match tag.strip_suffix("/>") {
        Some(head) if el.open.end == el.end => format!("{}>", head.trim_end()),
        _ => tag.to_string(),
    }
}

/// An element (its text) with attributes of its start tag set, or (None) taken away.
pub(super) fn with_attrs(text: &str, attrs: &[(&str, Option<String>)]) -> String {
    let mut text = text.to_string();
    for (name, value) in attrs {
        let Some(el) = scan::tree(&text, &[]) else {
            return text;
        };
        let mut edits = Edits::default();
        match value {
            Some(v) => scan::set_attr(&text, el.open.clone(), name, v, &mut edits),
            None => {
                if let Some(v) = scan::attr_span(&text, el.open.clone(), name) {
                    // ` name="value"`: from the space before it to the quote after it.
                    let head = &text[el.open.start..v.start - 1];
                    if let Some(eq) = head.rfind('=') {
                        let start = el.open.start + head[..eq].trim_end().len() - name.len();
                        let start = text[..start].trim_end().len();
                        edits.replace(start..v.end + 1, "");
                    }
                }
            }
        }
        text = edits.apply(&text);
    }
    text
}

/// The text of a shape replaced: its paragraphs, one a line, keep the first one's paragraph
/// and run properties (the font, the alignment); the body's properties stay.
pub(super) fn set_text(doc: &str, sp: &El, text: &str, edits: &mut Edits) {
    let x = scan::prefix(sp.name);
    let Some(body) = sp.child("txBody") else {
        // A shape without a text body gets one, centered as a new shape's.
        let at = sp.children.last().map_or(sp.inner.end, |c| c.end);
        edits.insert(
            at,
            format!(
                "<{x}txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" anchor=\"ctr\"/><a:lstStyle/>{}</{x}txBody>",
                paragraphs(text, "ctr", None, None)
            ),
        );
        return;
    };
    let paras: Vec<&El> = body.children.iter().filter(|c| c.local() == "p").collect();
    let a = paras.first().map_or("a:", |p| scan::prefix(p.name));
    let ppr = paras
        .first()
        .and_then(|p| p.child("pPr"))
        .map(|e| &doc[e.span()]);
    let rpr = paras.iter().find_map(|p| {
        p.children
            .iter()
            .find(|r| r.local() == "r")
            .and_then(|r| r.child("rPr"))
            .map(|e| &doc[e.span()])
    });
    let mut new = paragraphs(text, "", ppr, rpr);
    if a != "a:" {
        new = new
            .replace("<a:", &format!("<{a}"))
            .replace("</a:", &format!("</{a}"));
    }
    match (paras.first(), paras.last()) {
        (Some(f), Some(l)) => edits.replace(f.open.start..l.end, new),
        _ => {
            let at = body.children.last().map_or(body.inner.end, |c| c.end);
            edits.insert(at, new);
        }
    }
}

/// The drawing `doc` (with `removed` taken out of it) without the relationships only the
/// removed XML used, and the parts they pointed to when nothing else points to them.
pub(super) fn drop_unused(
    s: &mut Sheet,
    drawing: &str,
    removed: &str,
    doc: String,
) -> Result<String> {
    let rels = s.rels_of(drawing)?;
    let used = |text: &str, id: &str| {
        text.contains(&format!("=\"{id}\"")) || text.contains(&format!("='{id}'"))
    };
    let ids: HashSet<String> = rels
        .iter()
        .filter(|r| used(removed, &r.0) && !used(&doc, &r.0))
        .map(|r| r.0.clone())
        .collect();
    s.remove_rels_of(drawing, &ids)?;
    for (_, _, target, external) in rels.iter().filter(|r| ids.contains(&r.0)) {
        if !external {
            drop_part(s, target)?;
        }
    }
    Ok(doc)
}

/// A part taken out of the file when no relationship points to it any more, with its own
/// relationships and the parts only it pointed to (a chart's style and colors), and its content
/// type.
pub(super) fn drop_part(s: &mut Sheet, part: &str) -> Result<()> {
    if !s.has(part) || referenced(s, part)? {
        return Ok(());
    }
    let rels = s.rels_of(part)?;
    s.remove(part);
    s.remove(&ras_ovba::package::rels_part_for(part));
    remove_override(s, part)?;
    for (_, _, target, external) in rels {
        if !external {
            drop_part(s, &target)?;
        }
    }
    Ok(())
}

/// Whether a relationship of any part of the file points to `part`.
fn referenced(s: &mut Sheet, part: &str) -> Result<bool> {
    let owners: Vec<String> = s
        .pack
        .names()
        .iter()
        .filter(|n| n.ends_with(".rels"))
        .filter_map(|n| {
            let (dir, file) = n
                .rsplit_once("/_rels/")
                .or_else(|| n.strip_prefix("_rels/").map(|f| ("", f)))?;
            let file = file.strip_suffix(".rels")?;
            Some(if dir.is_empty() {
                file.to_string()
            } else {
                format!("{dir}/{file}")
            })
        })
        .collect();
    for owner in owners {
        if s.has(&ras_ovba::package::rels_part_for(&owner))
            && s.rels_of(&owner)?
                .iter()
                .any(|r| !r.3 && r.2.eq_ignore_ascii_case(part))
        {
            return Ok(true);
        }
    }
    Ok(false)
}

fn remove_override(s: &mut Sheet, part: &str) -> Result<()> {
    let Some(doc) = s.text(content_types::PART)? else {
        return Ok(());
    };
    let mut edits = Edits::default();
    content_types::remove_override(&doc, part, &mut edits);
    if !edits.is_empty() {
        let text = edits.apply(&doc);
        s.put(content_types::PART, text);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pictures_sized_by_their_resolution() {
        // A PNG of 60 × 40 pixels: 144 × 72 dpi (pHYs in pixels a metre) is 40 × 53.3 of 96 dpi.
        let png = |phys: Option<(u32, u32)>| {
            let mut d = b"\x89PNG\r\n\x1a\n".to_vec();
            d.extend(13u32.to_be_bytes());
            d.extend(b"IHDR");
            d.extend(60u32.to_be_bytes());
            d.extend(40u32.to_be_bytes());
            d.extend([8, 2, 0, 0, 0, 0, 0, 0, 0]);
            if let Some((x, y)) = phys {
                d.extend(9u32.to_be_bytes());
                d.extend(b"pHYs");
                d.extend(x.to_be_bytes());
                d.extend(y.to_be_bytes());
                d.extend([1, 0, 0, 0, 0]);
            }
            d.extend(0u32.to_be_bytes());
            d.extend(b"IEND");
            d
        };
        assert_eq!(picture_info(&png(None)).unwrap().2, (60.0, 40.0));
        let (w, h) = picture_info(&png(Some((5669, 2835)))).unwrap().2;
        assert!(
            (w - 40.0).abs() < 0.01 && (h - 53.33).abs() < 0.01,
            "{w} {h}"
        );
        // A JPEG of 60 × 40 at 144 dpi (JFIF) is 40 × 26.7.
        let mut jpg = vec![0xFF, 0xD8, 0xFF, 0xE0, 0, 16];
        jpg.extend(b"JFIF\0\x01\x01\x01\0\x90\0\x90\0\0");
        jpg.extend([
            0xFF, 0xC0, 0, 17, 8, 0, 40, 0, 60, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
        ]);
        let (w, h) = picture_info(&jpg).unwrap().2;
        assert!(
            (w - 40.0).abs() < 0.01 && (h - 26.67).abs() < 0.01,
            "{w} {h}"
        );
        // Units 0 (only the aspect): 96 dpi.
        jpg[13] = 0;
        assert_eq!(picture_info(&jpg).unwrap().2, (60.0, 40.0));
    }
}
