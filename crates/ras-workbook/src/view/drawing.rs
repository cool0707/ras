//! The drawings of a sheet for the grid: shapes, text boxes, lines and connectors, groups,
//! pictures (EMF too: `emf.rs`), WordArt and SmartArt as HTML/SVG in the order of the sheet's
//! drawing, its charts (read in `chart.rs`, drawn by the page), the form and ActiveX controls and
//! the embedded objects (`controls.rs`): everything a macro can be assigned to.
//!
//! Drawn as xljs prints sheets (`src/api/xlsx_shape.rs` there). The drawings are read from the
//! workbook's model ([`Parts`]: the drawing and the VML drawing as the model would write them,
//! with the parts they refer to), never from a file. What xljs and RAS share of reading them is
//! umya-spreadsheet's `drawingml` (in spreadsheet-core): the geometry of shapes, colours,
//! anchors and transforms, the controls.

use std::cell::{Cell, RefCell};
use std::collections::HashMap;
use std::fmt::Write as _;
use std::io::{Cursor, Read as _};

use umya_spreadsheet::drawingml::EMU_PT;
use umya_spreadsheet::drawingml::anchor::{Anchor, Xfrm, anchor_of, xfrm};
use umya_spreadsheet::drawingml::color::{alpha_of, color_of, fill_color, style_ref};
use umya_spreadsheet::drawingml::geometry as geom;
use umya_spreadsheet::metrics::shape_line_height;

use crate::book::wide;
use umya_spreadsheet::drawingml::model::SheetDrawing;
use umya_spreadsheet::drawingml::package::Package;
use umya_spreadsheet::tree::Tree;

use super::controls::{self, Controls};
use super::xml::Element;

/// The drawings of a sheet (shapes, pictures, charts, controls, embedded objects) as its
/// workbook's model has them now: its drawing with the parts it refers to (pictures, charts,
/// the data and the drawings of diagrams), as umya-spreadsheet's `SheetDrawing` reads them,
/// its VML drawing as the model would write it, its controls. Read from the model itself
/// (`drawingml::model`, `drawingml::controls::controls_of`): no part is written. Nothing of the
/// model is borrowed (the workbook calculates while its objects are drawn).
#[derive(Default, Debug)]
pub struct Parts {
    sheet: SheetDrawing,
    vml: Option<Tree>,
    pub(crate) controls: controls::Read,
}

impl Parts {
    /// Those of the sheet `ws`; `theme`: the colours of the workbook's theme
    /// (`Workbook::theme_colors`).
    pub fn of(ws: &umya_spreadsheet::Worksheet, theme: &HashMap<String, String>) -> Parts {
        let mut parts = Parts {
            sheet: SheetDrawing::of(ws, theme),
            ..Default::default()
        };
        parts.vml = ws.vml_tree();
        parts.controls = controls::Read::of(ws, parts.vml.as_ref().and_then(Tree::top));
        // The pictures shown in place of controls and embedded objects.
        for c in &mut parts.controls.list {
            let Some(name) = c.image.take() else {
                continue;
            };
            let part = format!("xl/media/{name}");
            if parts.sheet.bytes(&part).is_none() {
                let Some(data) = ws.picture(&name) else {
                    continue;
                };
                parts.sheet.add_part(&part, data.into_owned());
            }
            c.image = Some(part);
        }
        parts
    }

    pub(crate) fn bytes(&self, part: &str) -> Option<&[u8]> {
        self.sheet.bytes(part)
    }

    /// The sheet's drawing (`xdr:wsDr`) and its relationships.
    #[allow(clippy::type_complexity)]
    fn drawing(&self) -> Option<(Element<'_>, HashMap<String, (String, String)>)> {
        Some((self.sheet.drawing()?, self.sheet.drawing_rels()))
    }
}

/// The parts as XML and their relationships, for what `drawingml` reads of a part by its name
/// (the colours of a chart).
impl Package for Parts {
    fn xml(&self, part: &str) -> Option<Tree> {
        self.sheet.xml(part)
    }

    fn rels(&self, part: &str) -> HashMap<String, (String, String)> {
        self.sheet.rels(part)
    }

    fn theme_colors(&self) -> HashMap<String, String> {
        self.sheet.theme_colors()
    }
}

/// The name an embedded package (`Package`: a file embedded as it is) shows under its icon:
/// the label of its `\x01Ole10Native` stream (its Unicode form when it has one). None for other
/// objects and for what cannot be read.
pub(crate) fn package_label(data: &[u8]) -> Option<String> {
    use std::io::Read as _;
    let mut file = cfb::CompoundFile::open(Cursor::new(data)).ok()?;
    let mut s = Vec::new();
    file.open_stream("/\u{1}Ole10Native")
        .ok()?
        .read_to_end(&mut s)
        .ok()?;
    let u32_at = |i: usize| -> Option<usize> {
        Some(u32::from_le_bytes(s.get(i..i + 4)?.try_into().ok()?) as usize)
    };
    // Size, type (2), then the label, the path (both ANSI, NUL-terminated), a reserved value,
    // the temporary path (length, ANSI), the data (length, bytes); then, in newer files, the
    // temporary path, the label and the path again in UTF-16 (each a length in characters).
    let mut i = 6;
    let cstr = |i: &mut usize| -> Option<Vec<u8>> {
        let end = s.get(*i..)?.iter().position(|&b| b == 0)?;
        let v = s[*i..*i + end].to_vec();
        *i += end + 1;
        Some(v)
    };
    let ansi = cstr(&mut i)?;
    let _path = cstr(&mut i)?;
    i += 4;
    let temp = u32_at(i)?;
    i += 4 + temp;
    let size = u32_at(i)?;
    i += 4 + size;
    let wide = |i: &mut usize| -> Option<String> {
        let n = u32_at(*i)?;
        let bytes = s.get(*i + 4..*i + 4 + n * 2)?;
        *i += 4 + n * 2;
        let units: Vec<u16> = bytes
            .chunks_exact(2)
            .map(|c| u16::from_le_bytes([c[0], c[1]]))
            .collect();
        Some(String::from_utf16_lossy(&units))
    };
    let unicode = wide(&mut i).and_then(|_| wide(&mut i));
    match unicode.filter(|l| !l.is_empty()) {
        Some(label) => Some(label),
        // The ANSI label is in the code page of the PC that embedded it: only ASCII is sure.
        None => ansi
            .is_ascii()
            .then(|| String::from_utf8_lossy(&ansi).into_owned())
            .filter(|l| !l.is_empty()),
    }
}

// ---------------------------------------------------------------------------------------- text

pub(crate) fn esc(s: &str) -> String {
    let mut o = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => o.push_str("&amp;"),
            '<' => o.push_str("&lt;"),
            '>' => o.push_str("&gt;"),
            '"' => o.push_str("&quot;"),
            c => o.push(c),
        }
    }
    o
}

/// A quoted CSS string. Besides the quote and the backslash, < > and control characters are
/// escaped, so that the string cannot end the attribute it is in.
fn css_string(s: &str) -> String {
    let mut o = String::with_capacity(s.len() + 2);
    o.push('"');
    for c in s.chars() {
        match c {
            '"' | '\\' | '<' | '>' | '\0'..='\u{1f}' | '\u{7f}' => {
                let _ = write!(o, "\\{:X} ", c as u32);
            }
            c => o.push(c),
        }
    }
    o.push('"');
    o
}

/// A number for CSS (at most 3 decimals).
pub(crate) fn n(v: f64) -> String {
    let s = format!("{v:.3}");
    let s = s.trim_end_matches('0').trim_end_matches('.');
    if s == "-0" { "0".into() } else { s.to_string() }
}

/// A font-family list for an Excel font name (Japanese names also by their English names, which
/// every Windows knows).
pub(crate) fn font_family(name: &str) -> String {
    let alias = match name {
        "游ゴシック" => "Yu Gothic",
        "游ゴシック Light" => "Yu Gothic Light",
        "游ゴシック Medium" => "Yu Gothic Medium",
        "游明朝" => "Yu Mincho",
        "ＭＳ Ｐゴシック" => "MS PGothic",
        "ＭＳ ゴシック" => "MS Gothic",
        "ＭＳ Ｐ明朝" => "MS PMincho",
        "ＭＳ 明朝" => "MS Mincho",
        "メイリオ" => "Meiryo",
        "BIZ UDPゴシック" => "BIZ UDPGothic",
        "BIZ UDゴシック" => "BIZ UDGothic",
        "BIZ UDP明朝" => "BIZ UDPMincho",
        "BIZ UD明朝" => "BIZ UDMincho",
        _ => "",
    };
    let mut out = css_string(name);
    if !alias.is_empty() {
        out.push(',');
        out.push_str(&css_string(alias));
    }
    // (Aptos, which a browser does not have: see `font_family` of the cells.)
    if name.starts_with("Aptos") {
        out.push_str(",Corbel,Calibri");
    }
    if name.contains("明朝") || name.contains("Mincho") {
        out.push_str(",\"Yu Mincho\",serif");
    } else {
        out.push_str(",\"Yu Gothic\",Meiryo,sans-serif");
    }
    out
}

// ------------------------------------------------------------------------------------- objects

/// One object of a sheet's drawing.
#[derive(Debug)]
pub struct Obj {
    pub anchor: Anchor,
    /// The HTML of the object, filling a box of the anchor's size.
    pub html: String,
    /// Its name (as the name box of Excel shows it) and the macro it runs when clicked.
    pub name: String,
    pub macro_name: String,
    /// "shape", "picture", "group", "chart", "control".
    pub kind: &'static str,
    /// What the page draws of a chart (`chart::chart_spec`).
    pub chart: Option<serde_json::Value>,
    /// An ActiveX control: its class (`CommandButton`; empty when it is not one of Microsoft
    /// Forms 2.0), whose events the sheet's module receives.
    pub activex: Option<&'static str>,
    /// A macro can be assigned to it (`OnAction`): a shape, a picture, a chart, a form control.
    pub assignable: bool,
    /// A control's shape (`_x0000_s1025` in the VML drawing: 1025).
    pub shape_id: Option<umya_spreadsheet::ShapeId>,
    /// The text of a shape that can hold one (paragraphs on lines of their own).
    pub text: Option<String>,
    /// The element of the drawing (`sp`, `cxnSp`, `pic`, `grpSp`, `graphicFrame`; empty for
    /// a control), its rotation (degrees) and flips.
    pub element: &'static str,
    pub rot: f64,
    pub flip: (bool, bool),
    /// トリミング of a picture (`crop_of`; None: not cropped, or not a picture).
    pub crop: Option<[f64; 4]>,
    /// A form control's settings, for the grid's コントロールの書式設定: `type` (CheckBox, ...),
    /// `link`, `items`, `checked`, `val`, `min`, `max`, `inc`, `page`.
    pub form: Option<serde_json::Value>,
    /// The adjust handles of a preset shape (`adjust_of`), for the grid's 調整ハンドル.
    pub adjust: Option<serde_json::Value>,
    /// The preset of a shape (prstGeom's `prst`), which the grid draws it with as it is sized.
    pub prst: Option<String>,
    /// The paths of a freeform (`freeform_of`), for the grid's 頂点の編集.
    pub freeform: Option<serde_json::Value>,
    /// The fill and line of a shape or a picture as they are drawn (`paint_of`), for the grid's
    /// 図形の書式設定: `fill`, `line` ("#RRGGBB", null for none), `lineWidth` (points), and the
    /// effects drawn: `shadow` (color, transparency, blur, angle, distance), `glow` (color,
    /// transparency, size), `reflection` (transparency, size, distance, blur); null for none.
    pub paint: Option<serde_json::Value>,
    /// The text box of a shape (`text_box_of`): `anchor` (t, ctr, b), `wrap`, `inset` (left,
    /// top, right, bottom; points), `color` (of its text by its style).
    pub text_box: Option<serde_json::Value>,
    /// プロパティ (`props_of`): `placement` (twoCell, oneCell, absolute), `print`, `locked`,
    /// `lockText` (a shape's; null for others).
    pub props: Option<serde_json::Value>,
    /// Hidden (`Shape.Visible` False): not drawn (its `html` is empty), listed by the grid's
    /// オブジェクトの選択と表示.
    pub hidden: bool,
    /// The id of an object of the drawing (its `cNvPr`'s), which edits find it by.
    pub id: Option<u32>,
    /// The objects of a group (`members_of`), for オブジェクトの選択と表示.
    pub members: Option<serde_json::Value>,
    /// An Excel canvas (`canvas_spec`): the page of its HTML and the cells bound to it.
    pub canvas: Option<serde_json::Value>,
}

impl Obj {
    /// An object with nothing but what it is: its anchor, HTML, name, macro, kind and element.
    pub(crate) fn plain(
        anchor: Anchor,
        html: String,
        name: String,
        macro_name: String,
        kind: &'static str,
        element: &'static str,
    ) -> Obj {
        Obj {
            anchor,
            html,
            name,
            macro_name,
            kind,
            chart: None,
            activex: None,
            assignable: false,
            shape_id: None,
            text: None,
            element,
            rot: 0.0,
            flip: (false, false),
            crop: None,
            form: None,
            adjust: None,
            prst: None,
            freeform: None,
            paint: None,
            text_box: None,
            props: None,
            hidden: false,
            id: None,
            members: None,
            canvas: None,
        }
    }
}

/// The objects of a group in drawing order (the last one on top), as オブジェクトの選択と表示
/// lists them: `[{ id, name, el, hidden, items }]` (`items`: those of a group in it).
pub(crate) fn members_of(group: Element<'_>) -> serde_json::Value {
    let list: Vec<serde_json::Value> = group
        .elements()
        .filter(|c| OBJECTS.contains(&c.name()))
        .map(|c| {
            let pr = c
                .elements()
                .find(|n| n.name().starts_with("nv"))
                .and_then(|n| n.child("cNvPr"));
            let mut j = serde_json::json!({
                "id": pr.and_then(|p| p.attr("id")).and_then(|v| v.parse::<u32>().ok()),
                "name": pr.and_then(|p| p.attr("name")).unwrap_or(""),
                "el": c.name(),
            });
            if pr.is_some_and(|p| p.flag("hidden", false)) {
                j["hidden"] = serde_json::json!(true);
            }
            if c.name() == "grpSp" {
                j["items"] = members_of(c);
            }
            j
        })
        .collect();
    serde_json::Value::Array(list)
}

/// The pictures of a page: each one once (`data:` URLs), the objects refer to them by number
/// (`<img data-img="N">`).
#[derive(Default)]
pub struct Images {
    /// The pictures not taken out yet ([`Images::take`]): those from the number `taken` on.
    pub list: Vec<String>,
    by_part: HashMap<String, usize>,
    /// How many pictures were taken out of `list` (given to the page): the numbers of the
    /// pictures go on from there.
    pub(crate) taken: usize,
}

impl Images {
    pub(crate) fn add(&mut self, part: &str, data: &[u8], mime: &str) -> usize {
        if let Some(i) = self.by_part.get(part) {
            return *i;
        }
        self.list
            .push(format!("data:{mime};base64,{}", base64(data)));
        let i = self.taken + self.list.len() - 1;
        self.by_part.insert(part.to_string(), i);
        i
    }

    /// How many pictures there are (taken out or not).
    pub(crate) fn count(&self) -> usize {
        self.taken + self.list.len()
    }

    /// The pictures not taken out yet, taken out: their numbers stay theirs.
    pub(crate) fn take(&mut self) -> Vec<String> {
        self.taken += self.list.len();
        std::mem::take(&mut self.list)
    }

    /// The pictures from the number `from` on (those not taken out of them).
    pub(crate) fn since(&self, from: usize) -> &[String] {
        &self.list[from.saturating_sub(self.taken).min(self.list.len())..]
    }
}

pub(crate) fn base64(data: &[u8]) -> String {
    const T: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity(data.len().div_ceil(3) * 4);
    for c in data.chunks(3) {
        let b = [c[0], *c.get(1).unwrap_or(&0), *c.get(2).unwrap_or(&0)];
        let v = (b[0] as u32) << 16 | (b[1] as u32) << 8 | b[2] as u32;
        out.push(T[(v >> 18) as usize & 63] as char);
        out.push(T[(v >> 12) as usize & 63] as char);
        out.push(if c.len() > 1 {
            T[(v >> 6) as usize & 63] as char
        } else {
            '='
        });
        out.push(if c.len() > 2 {
            T[v as usize & 63] as char
        } else {
            '='
        });
    }
    out
}

/// The type of a picture by its part's name; None for what a browser cannot show (EMF, WMF).
pub(crate) fn image_mime(part: &str) -> Option<&'static str> {
    let ext = part.rsplit('.').next().unwrap_or("").to_ascii_lowercase();
    Some(match ext.as_str() {
        "png" => "image/png",
        "jpg" | "jpeg" | "jpe" => "image/jpeg",
        "gif" => "image/gif",
        "bmp" | "dib" => "image/bmp",
        "svg" => "image/svg+xml",
        "webp" => "image/webp",
        "ico" => "image/x-icon",
        "tif" | "tiff" => "image/tiff",
        _ => return None,
    })
}

/// Whether a rotation (degrees) turns an object sideways: Excel then anchors it by its box
/// turned a quarter around its center (from 45° to 135°, from 225° to 315°).
pub(crate) fn sideways(rot: f64) -> bool {
    let r = rot.rem_euclid(360.0);
    (45.0..135.0).contains(&r) || (225.0..315.0).contains(&r)
}

/// What the drawing of a sheet needs from the workbook.
pub struct Env<'a> {
    /// The size (pt) of an anchor's box on the sheet.
    pub size: &'a dyn Fn(&Anchor) -> Option<(f64, f64)>,
    /// The texts of the cells of a reference ("$A$1:$A$5", "Sheet2!A1:A3"), for the lists of
    /// controls.
    pub texts: &'a dyn Fn(&str) -> Vec<String>,
    /// The text of a cell, for the controls linked to one.
    pub value: &'a dyn Fn(&str) -> Option<String>,
    /// The cells of one area of a reference (rows of cells), for the series of charts; None
    /// when they cannot be read (another workbook, a sheet that is not there).
    pub range: &'a dyn Fn(&str) -> Option<Vec<Vec<super::chart::Point>>>,
    /// The workbook's default font (name, size): the Normal style's.
    pub font: (String, f64),
}

/// What drawing a shape needs.
pub(crate) struct Ctx<'a> {
    pub parts: &'a Parts,
    pub rels: HashMap<String, (String, String)>,
    pub theme: HashMap<String, String>,
    pub font: (String, f64),
    pub ids: &'a Cell<usize>,
    pub images: &'a RefCell<Images>,
}

const OBJECTS: [&str; 5] = ["sp", "cxnSp", "grpSp", "pic", "graphicFrame"];

/// The objects of a sheet's drawing in drawing order (later ones on top), with its controls.
/// `state`: the state of the controls as the stand-in for Excel has them (`Controls::apply`).
pub fn sheet_objects(
    parts: &Parts,
    env: &Env,
    ids: &Cell<usize>,
    images: &RefCell<Images>,
    state: Option<&serde_json::Value>,
) -> Vec<Obj> {
    let mut out = Vec::new();
    let theme = parts.theme_colors();
    let font = env.font.clone();
    let mut controls = Controls::read(parts, &font);
    if let Some(state) = state {
        controls.apply(state);
    }
    if let Some((drawing, rels)) = parts.drawing() {
        let ctx = Ctx {
            parts,
            rels,
            theme: theme.clone(),
            font: font.clone(),
            ids,
            images,
        };
        for a in drawing.elements() {
            if a.name().ends_with("Anchor") {
                anchor_object(&ctx, a, env, &mut controls, &mut out);
            } else if a.name() == "AlternateContent" {
                // What newer Excel wraps: the mirror of a form or ActiveX control (drawn from the
                // control), a slicer, a 3D model (the fallback, a picture).
                let choice: Vec<Element<'_>> = a
                    .children("Choice")
                    .flat_map(|c| c.elements().filter(|x| x.name().ends_with("Anchor")))
                    .collect();
                let mirror = choice.iter().find_map(|x| {
                    x.find("compatExt")
                        .and_then(|c| c.attr("spid"))
                        .and_then(controls::spid_number)
                        .map(|id| (*x, id))
                });
                if let Some((x, id)) = mirror {
                    let sp = x.elements().find(|c| OBJECTS.contains(&c.name()));
                    if let Some(o) = controls.take(id, Some(anchor_of(x)), sp, env, &ctx) {
                        out.push(o);
                    }
                    continue;
                }
                for x in a
                    .children("Fallback")
                    .flat_map(|f| f.elements().filter(|x| x.name().ends_with("Anchor")))
                {
                    anchor_object(&ctx, x, env, &mut controls, &mut out);
                }
            }
        }
    }
    // The controls without a mirror in the drawing (files of Excel 2007, ActiveX controls).
    let ctx = Ctx {
        parts,
        rels: HashMap::new(),
        theme: theme.clone(),
        font: font.clone(),
        ids,
        images,
    };
    out.extend(controls.rest(env, &ctx));
    out
}

fn anchor_object(
    ctx: &Ctx,
    a: Element<'_>,
    env: &Env,
    controls: &mut Controls,
    out: &mut Vec<Obj>,
) {
    let Some(obj) = a
        .elements()
        .find(|c| OBJECTS.contains(&c.name()))
        .or_else(|| {
            // Shapes that newer Excel wraps in mc:AlternateContent.
            a.find("Fallback")
                .and_then(|f| f.elements().find(|c| OBJECTS.contains(&c.name())))
        })
    else {
        return;
    };
    let anchor = anchor_of(a);
    let nv = obj
        .elements()
        .find(|c| c.name().starts_with("nv"))
        .and_then(|c| c.child("cNvPr"));
    let name = nv.and_then(|c| c.attr("name")).unwrap_or("").to_string();
    // A control's mirror without mc:AlternateContent.
    if let Some(id) = nv
        .and_then(|c| c.find("compatExt"))
        .and_then(|c| c.attr("spid"))
        .and_then(controls::spid_number)
    {
        if let Some(o) = controls.take(id, Some(anchor.clone()), Some(obj), env, ctx) {
            out.push(o);
        }
        return;
    }
    // "[0]!Macro1": a macro of this workbook.
    let macro_name = obj
        .attr("macro")
        .unwrap_or("")
        .trim_start_matches("[0]!")
        .to_string();
    let id = nv
        .and_then(|c| c.attr("id"))
        .and_then(|v| v.parse::<u32>().ok());
    // Hidden: not drawn, listed all the same (オブジェクトの選択と表示 shows it again).
    if nv.is_some_and(|c| c.flag("hidden", false)) {
        let (kind, element) = match obj.name() {
            "pic" => ("picture", "pic"),
            "grpSp" => ("group", "grpSp"),
            "cxnSp" => ("shape", "cxnSp"),
            "graphicFrame" if obj.find("relIds").is_some() => ("group", "graphicFrame"),
            "graphicFrame" => ("chart", "graphicFrame"),
            _ => ("shape", "sp"),
        };
        let mut o = Obj::plain(anchor, String::new(), name, macro_name, kind, element);
        o.hidden = true;
        o.id = id;
        o.members = (obj.name() == "grpSp").then(|| members_of(obj));
        o.props = Some(props_of(a, obj));
        out.push(o);
        return;
    }
    // An Excel canvas (挿入 > キャンバス): newer Excel puts it in mc:Choice, with an empty chart
    // as the fallback for those that cannot show it.
    if let Some((frame, canvas)) = a
        .find("Choice")
        .and_then(|c| c.find("graphicFrame"))
        .and_then(|frame| Some((frame, canvas_spec(ctx, frame, env)?)))
    {
        // (Its name and id are those of the frame chosen, not of the fallback's.)
        let nv = frame.find("cNvPr");
        let mut o = Obj::plain(
            anchor,
            "<div class=\"canvasbox\"></div>".into(),
            nv.and_then(|c| c.attr("name")).unwrap_or(&name).to_string(),
            macro_name,
            "chart",
            "graphicFrame",
        );
        o.id = nv
            .and_then(|c| c.attr("id"))
            .and_then(|v| v.parse::<u32>().ok())
            .or(id);
        o.props = Some(props_of(a, obj));
        o.canvas = Some(canvas);
        out.push(o);
        return;
    }
    if obj.name() == "graphicFrame" {
        let size = (env.size)(&anchor);
        // SmartArt: the shapes Excel keeps drawn.
        if let Some(html) = diagram_html(ctx, obj, size) {
            out.push(Obj {
                anchor,
                html,
                name,
                macro_name,
                kind: "group",
                chart: None,
                activex: None,
                assignable: true,
                shape_id: None,
                text: None,
                element: "graphicFrame",
                rot: 0.0,
                flip: (false, false),
                crop: None,
                form: None,
                adjust: None,
                prst: None,
                freeform: None,
                paint: None,
                text_box: None,
                props: Some(props_of(a, obj)),
                hidden: false,
                id,
                members: None,
                canvas: None,
            });
            return;
        }
        // A chart: drawn by the page; one the page does not draw is a box with its title.
        let (html, chart) = chart_html(ctx, obj, &name, env);
        if !html.is_empty() {
            out.push(Obj {
                anchor,
                html,
                name,
                macro_name,
                kind: "chart",
                chart,
                activex: None,
                assignable: true,
                shape_id: None,
                text: None,
                element: "graphicFrame",
                rot: 0.0,
                flip: (false, false),
                crop: None,
                form: None,
                adjust: None,
                prst: None,
                freeform: None,
                paint: None,
                text_box: None,
                props: Some(props_of(a, obj)),
                hidden: false,
                id,
                members: None,
                canvas: None,
            });
        }
        return;
    }
    // The box comes from the anchor (the shape's xfrm says the same in EMU).
    // (A shape turned sideways: its anchor is its box turned.)
    let turned = xfrm(obj).is_some_and(|x| sideways(x.rot));
    let ext = (env.size)(&anchor)
        .map(|(w, h)| if turned { (h, w) } else { (w, h) })
        .or_else(|| xfrm(obj).map(|x| x.ext))
        .filter(|e| e.0 > 0.0 && e.1 > 0.0);
    let html = object_html(ctx, obj, None, ext);
    if !html.is_empty() {
        let kind = match obj.name() {
            "pic" => "picture",
            "grpSp" => "group",
            _ => "shape",
        };
        out.push(Obj {
            anchor,
            html,
            name,
            macro_name,
            kind,
            chart: None,
            activex: None,
            // (A group has no macro of its own in the file.)
            assignable: obj.name() != "grpSp",
            shape_id: None,
            text: (obj.name() == "sp").then(|| shape_text(obj)),
            element: match obj.name() {
                "sp" => "sp",
                "cxnSp" => "cxnSp",
                "pic" => "pic",
                _ => "grpSp",
            },
            rot: xfrm(obj).map_or(0.0, |x| x.rot),
            flip: xfrm(obj).map_or((false, false), |x| (x.flip_h, x.flip_v)),
            crop: (obj.name() == "pic").then(|| crop_of(obj)).flatten(),
            form: None,
            adjust: matches!(obj.name(), "sp" | "cxnSp")
                .then(|| adjust_of(obj))
                .flatten(),
            prst: matches!(obj.name(), "sp" | "cxnSp")
                .then(|| {
                    obj.child("spPr")?
                        .child("prstGeom")?
                        .attr("prst")
                        .map(str::to_string)
                })
                .flatten(),
            freeform: (obj.name() == "sp").then(|| freeform_of(obj)).flatten(),
            paint: matches!(obj.name(), "sp" | "cxnSp" | "pic").then(|| paint_of(ctx, obj)),
            text_box: (obj.name() == "sp").then(|| text_box_of(ctx, obj)),
            props: Some(props_of(a, obj)),
            hidden: false,
            id,
            members: (obj.name() == "grpSp").then(|| members_of(obj)),
            canvas: None,
        });
    }
}

/// The プロパティ of an object as its anchor and its client data say them.
fn props_of(a: Element<'_>, obj: Element<'_>) -> serde_json::Value {
    let placement = match a.name() {
        "oneCellAnchor" => "oneCell",
        "absoluteAnchor" => "absolute",
        _ => a
            .attr("editAs")
            .filter(|m| matches!(*m, "oneCell" | "absolute"))
            .unwrap_or("twoCell"),
    };
    let on =
        |n: Option<Element<'_>>, k: &str| !matches!(n.and_then(|n| n.attr(k)), Some("0" | "false"));
    let data = a.child("clientData");
    serde_json::json!({
        "placement": placement,
        "print": on(data, "fPrintsWithSheet"),
        "locked": on(data, "fLocksWithSheet"),
        "lockText": (obj.name() == "sp").then(|| on(Some(obj), "fLocksText")),
    })
}

/// The adjust handles of the presets that have them (`handles.zip`, made by
/// `crates/ras-workbook/tools/make_handles.py` from the definitions of ECMA-376): by preset, its adjust
/// values (`av`), guides (`gd`), handles (`ah`) and paths (`path`).
fn handle_presets() -> &'static serde_json::Map<String, serde_json::Value> {
    static P: std::sync::OnceLock<serde_json::Map<String, serde_json::Value>> =
        std::sync::OnceLock::new();
    P.get_or_init(|| {
        let read = || -> Option<serde_json::Map<String, serde_json::Value>> {
            let mut zip =
                zip::ZipArchive::new(Cursor::new(&include_bytes!("handles.zip")[..])).ok()?;
            let mut f = zip.by_name("handles.json").ok()?;
            let mut text = String::new();
            f.read_to_string(&mut text).ok()?;
            serde_json::from_str(&text).ok()
        };
        read().unwrap_or_default()
    })
}

/// The adjust handles of a shape of a preset that has them: the preset's definition (as
/// `handle_presets` has it) with its name (`prst`) and the shape's own adjust values (`adj`:
/// by name, as its `avLst` gives them), which the page evaluates the handles and the outline
/// with. None for other shapes.
pub(crate) fn adjust_of(sp: Element<'_>) -> Option<serde_json::Value> {
    let g = sp.child("spPr")?.child("prstGeom")?;
    let prst = g.attr("prst")?;
    let mut def = handle_presets().get(prst)?.clone();
    let mut adj = serde_json::Map::new();
    for gd in g.child("avLst").into_iter().flat_map(|l| l.children("gd")) {
        let (Some(name), Some(f)) = (gd.attr("name"), gd.attr("fmla")) else {
            continue;
        };
        // (`val N`: what Excel writes.)
        if let Some(v) = f
            .strip_prefix("val ")
            .and_then(|v| v.trim().parse::<f64>().ok())
        {
            adj.insert(name.to_string(), serde_json::json!(v));
        }
    }
    let o = def.as_object_mut()?;
    o.insert("prst".into(), serde_json::json!(prst));
    o.insert("adj".into(), serde_json::Value::Object(adj));
    Some(def)
}

/// The paths of a freeform (a shape of `custGeom`) whose points are numbers, for 頂点の編集:
/// `[{ w, h, fill, stroke, c: [["M", x, y], ["L", x, y], ["C", x1, y1, x2, y2, x, y], ["Z"]] }]`
/// in the units of each path's box (a quadratic curve as the cubic one it is). None for other
/// shapes, and for a path of arcs or of points its guides give.
pub(crate) fn freeform_of(sp: Element<'_>) -> Option<serde_json::Value> {
    let g = sp.child("spPr")?.child("custGeom")?;
    let num = |e: Element<'_>, k: &str| e.attr(k)?.trim().parse::<f64>().ok();
    let mut out = Vec::new();
    for path in g.child("pathLst")?.children("path") {
        let (w, h) = (num(path, "w").unwrap_or(0.0), num(path, "h").unwrap_or(0.0));
        let pts = |e: Element<'_>| -> Option<Vec<(f64, f64)>> {
            e.children("pt")
                .map(|p| Some((num(p, "x")?, num(p, "y")?)))
                .collect()
        };
        let mut c = Vec::new();
        let mut last = (0.0, 0.0);
        for s in path.elements() {
            let p = pts(s)?;
            match (s.name(), p.as_slice()) {
                ("moveTo", &[q]) | ("lnTo", &[q]) => {
                    let op = if s.name() == "moveTo" { "M" } else { "L" };
                    c.push(serde_json::json!([op, q.0, q.1]));
                    last = q;
                }
                ("cubicBezTo", &[a, b, q]) => {
                    c.push(serde_json::json!(["C", a.0, a.1, b.0, b.1, q.0, q.1]));
                    last = q;
                }
                ("quadBezTo", &[a, q]) => {
                    let third = |p: f64, a: f64| p + (a - p) * 2.0 / 3.0;
                    c.push(serde_json::json!([
                        "C",
                        third(last.0, a.0),
                        third(last.1, a.1),
                        third(q.0, a.0),
                        third(q.1, a.1),
                        q.0,
                        q.1
                    ]));
                    last = q;
                }
                ("close", []) => c.push(serde_json::json!(["Z"])),
                _ => return None,
            }
        }
        if c.first().is_none_or(|m| m[0] != "M") {
            return None;
        }
        out.push(serde_json::json!({
            "w": w,
            "h": h,
            "fill": path.attr("fill").unwrap_or("norm"),
            "stroke": path.flag("stroke", true),
            "c": c,
        }));
    }
    (!out.is_empty()).then_some(serde_json::Value::Array(out))
}

/// The text of a shape: its paragraphs, one a line.
fn shape_text(sp: Element<'_>) -> String {
    let Some(body) = sp.child("txBody") else {
        return String::new();
    };
    body.children("p")
        .map(|p| {
            let mut line = String::new();
            for r in p.elements() {
                match r.name() {
                    "r" | "fld" => {
                        if let Some(t) = r.child("t") {
                            line.push_str(&t.text());
                        }
                    }
                    "br" => line.push('\n'),
                    _ => {}
                }
            }
            line
        })
        .collect::<Vec<_>>()
        .join("\n")
}

/// A chart: its spec for the page, or a box with its title when the page does not draw it (the
/// newer kinds: waterfall, treemap, ...; other graphics).
fn chart_html(
    ctx: &Ctx,
    frame: Element<'_>,
    name: &str,
    env: &Env,
) -> (String, Option<serde_json::Value>) {
    if frame
        .find("cNvPr")
        .and_then(|c| c.attr("hidden"))
        .is_some_and(|h| h == "1" || h == "true")
    {
        return (String::new(), None);
    }
    let Some(data) = frame.find("graphicData") else {
        return (String::new(), None);
    };
    let chart = data
        .elements()
        .find(|c| c.name() == "chart")
        .and_then(|c| c.attr("id"))
        .and_then(|id| ctx.rels.get(id));
    if let Some((_, part)) = chart
        && let Some(spec) = super::chart::chart_spec(ctx.parts, part, &ctx.theme, env)
    {
        return ("<div class=\"chartbox\"></div>".into(), Some(spec));
    }
    // chartEx (cx:chart) and the like: the title of the chart, if it has one.
    let part = chart.map(|(_, p)| p.clone()).or_else(|| {
        let id = data.elements().find_map(|c| c.attr("id"))?;
        ctx.rels.get(id).map(|(_, p)| p.clone())
    });
    let title = part.and_then(|p| ctx.parts.xml(&p)).and_then(|tree| {
        let t = tree.top()?.find("chart")?.child("title")?;
        let s: String = t.find_all("t").into_iter().map(|r| r.text()).collect();
        (!s.trim().is_empty()).then(|| s.trim().to_string())
    });
    let what = if chart.is_some() || data.attr("uri").is_some_and(|u| u.contains("chart")) {
        ras_i18n::tr!("このグラフ", "This chart")
    } else {
        ras_i18n::tr!("この図表", "This diagram")
    };
    let title = title.unwrap_or_else(|| name.to_string());
    let html = ras_i18n::trf!(
        "<div class=\"chartnote\"><svg viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M3 21h18M6 18V11M11 18V6M16 18v-9M21 18v-4\"/></svg><b>{}</b><span>{what}の種類は表示できません</span></div>",
        "<div class=\"chartnote\"><svg viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M3 21h18M6 18V11M11 18V6M16 18v-9M21 18v-4\"/></svg><b>{}</b><span>{what}: this type cannot be shown</span></div>",
        esc(&title)
    );
    (html, None)
}

/// An Excel canvas: a chartEx part (`cx:chartSpace`) holding a dashboard (`cx:dashboard`), an
/// HTML page whose script reads the cells bound to it by name (`getDataBindingValue`). What the
/// page draws of it: `{ html, bindings: [{ name, ref, values }] }`, `html` the page (the artifact
/// named by the dashboard's `entrypoint`), `values` the cells of each binding's reference by rows,
/// a number as a number and anything else as its text (empty: ""). None for other graphics.
pub(crate) fn canvas_spec(ctx: &Ctx, frame: Element<'_>, env: &Env) -> Option<serde_json::Value> {
    let data = frame.find("graphicData")?;
    let id = data
        .elements()
        .find(|c| c.name() == "chart")
        .and_then(|c| c.attr("id"))?;
    let (_, part) = ctx.rels.get(id)?;
    let tree = ctx.parts.xml(part)?;
    let top = tree.top()?;
    let dashboard = top.find("dashboard")?;
    let entry = dashboard.attr("entrypoint").unwrap_or("index");
    let artifacts = dashboard.find_all("artifact");
    let page = artifacts
        .iter()
        .find(|a| a.attr("name") == Some(entry))
        .or_else(|| artifacts.iter().find(|a| a.attr("type") == Some("html")))?;
    let html = page.all_text();
    let chart_data = top.find("chartData");
    let bindings: Vec<serde_json::Value> = dashboard
        .find_all("binding")
        .into_iter()
        .filter_map(|b| {
            let name = b.attr("name")?;
            // The reference of the binding: that of the dimension of its type in the data of
            // its id (a name Excel defines for it, `_xlchart.v7.0`, or a range).
            let dims = chart_data?
                .children("data")
                .find(|d| d.attr("id") == b.attr("id"))?;
            let dim = dims
                .elements()
                .find(|d| d.attr("type").is_some() && d.attr("type") == b.attr("type"))
                .or_else(|| dims.elements().next())?;
            let reference = dim.child("f").map(|f| f.text().trim().to_string())?;
            let values: Vec<serde_json::Value> = (env.range)(&reference)
                .unwrap_or_default()
                .into_iter()
                .map(|row| {
                    row.into_iter()
                        .map(|p| match p.number {
                            Some(n) => serde_json::json!(n),
                            None => serde_json::json!(p.text),
                        })
                        .collect()
                })
                .collect();
            Some(serde_json::json!({ "name": name, "ref": reference, "values": values }))
        })
        .collect();
    Some(serde_json::json!({ "html": html, "bindings": bindings }))
}

/// SmartArt (a graphic frame of a diagram) as the shapes Excel keeps drawn for it (the drawing
/// of its data model, `xl/diagrams/drawingN.xml`); None for other graphics. `size`: the frame's
/// box (pt).
fn diagram_html(ctx: &Ctx, frame: Element<'_>, size: Option<(f64, f64)>) -> Option<String> {
    let ids = frame.find("relIds")?;
    let (_, data) = ctx.rels.get(ids.attr("dm")?)?;
    let model = ctx.parts.xml(data)?;
    let drawing = model
        .top()?
        .find("dataModelExt")
        .and_then(|e| e.attr("relId"))
        .and_then(|id| ctx.rels.get(id))
        .map(|(_, p)| p.clone())
        .or_else(|| {
            // Without the extension: the diagram drawing of the data part, by its name.
            let n = data
                .rsplit('/')
                .next()?
                .trim_start_matches("data")
                .trim_end_matches(".xml")
                .to_string();
            Some(format!("xl/diagrams/drawing{n}.xml"))
        })?;
    let drawn = ctx.parts.xml(&drawing)?;
    let tree = drawn.top()?.find("spTree")?;
    // The frame's size in the diagram's coordinates (pt): its xfrm, else its box. (Excel saves
    // the xfrm of a frame in a sheet as 0 × 0: the anchor gives the size.)
    let ext = frame
        .child("xfrm")
        .and_then(|x| x.child("ext"))
        .and_then(|e| {
            Some((
                e.attr("cx")?.parse::<f64>().ok()? / EMU_PT,
                e.attr("cy")?.parse::<f64>().ok()? / EMU_PT,
            ))
        })
        .filter(|&(cx, cy)| cx > 0.0 && cy > 0.0);
    let (w, h) = size.or(ext)?;
    let (fw, fh) = ext.unwrap_or((w, h));
    if fw <= 0.0 || fh <= 0.0 {
        return None;
    }
    let mut out = String::new();
    let mut put = |c: Element<'_>| {
        let Some(cx) = xfrm(c) else { return };
        let place = (cx.off.0 / fw, cx.off.1 / fh, cx.ext.0 / fw, cx.ext.1 / fh);
        out.push_str(&object_html(
            ctx,
            c,
            Some(place),
            Some((cx.ext.0 * w / fw, cx.ext.1 * h / fh)),
        ));
    };
    for c in tree
        .elements()
        .filter(|c| matches!(c.name(), "sp" | "cxnSp" | "grpSp" | "pic"))
    {
        // The text in the box SmartArt gives it (txXfrm), not in the shape's own text box.
        match (c.child("txXfrm"), c.child("txBody")) {
            (Some(tx), Some(body)) => {
                let (shape, text) = smartart_text(c, tx, body);
                for t in [&shape, &text] {
                    if let Some(top) = t.top() {
                        put(top);
                    }
                }
            }
            _ => put(c),
        }
    }
    (!out.is_empty()).then(|| {
        format!("<div class=\"shape\" style=\"left:0;top:0;width:100%;height:100%\">{out}</div>")
    })
}

/// A shape `c` of a diagram's drawing whose text is in the box SmartArt gives it (`tx`: its
/// `txXfrm`; `body`: its `txBody`), as two: the shape without its text, and a shape of the text
/// alone in that box (no fill, no line), with the shape's style (the color of the text is its
/// `fontRef`: white on accent1).
fn smartart_text(c: Element<'_>, tx: Element<'_>, body: Element<'_>) -> (Tree, Tree) {
    let from = c.tree();
    let mut shape = Tree::new();
    if let Some(n) = shape.import(from, c.node()) {
        let root = shape.root();
        shape.append(root, n);
        let text: Vec<_> = shape
            .child_elements(n)
            .filter(|&x| matches!(shape.local_name(x), Some("txBody" | "txXfrm")))
            .collect();
        for x in text {
            shape.remove(x);
        }
    }
    let mut text = Tree::new();
    let sp = text.new_element("sp");
    let root = text.root();
    text.append(root, sp);
    let props = text.new_element("spPr");
    text.append(sp, props);
    let xfrm = text.new_element("xfrm");
    text.append(props, xfrm);
    for (name, value) in tx.attrs() {
        text.set_attribute(xfrm, name, value);
    }
    for child in from.children(tx.node()) {
        if let Some(n) = text.import(from, child) {
            text.append(xfrm, n);
        }
    }
    let none = text.new_element("noFill");
    text.append(props, none);
    let line = text.new_element("ln");
    text.append(props, line);
    let none = text.new_element("noFill");
    text.append(line, none);
    for part in [c.child("style"), Some(body)].into_iter().flatten() {
        if let Some(n) = text.import(from, part.node()) {
            text.append(sp, n);
        }
    }
    (shape, text)
}

/// The HTML of a shape, connector, picture or group. Without `place` it fills its container (a
/// top-level object, sized by its anchor); in a group, `place` is its box as fractions of the
/// group's box. `size` is the object's size in pt.
pub(crate) fn object_html(
    ctx: &Ctx,
    obj: Element<'_>,
    place: Option<(f64, f64, f64, f64)>,
    size: Option<(f64, f64)>,
) -> String {
    let nv = obj
        .elements()
        .find(|c| c.name().starts_with("nv"))
        .and_then(|c| c.child("cNvPr"));
    if nv
        .and_then(|c| c.attr("hidden"))
        .is_some_and(|h| h == "1" || h == "true")
    {
        return String::new();
    }
    let x = xfrm(obj).unwrap_or_default();
    let (w, h) = size.unwrap_or(x.ext);
    let pct = |v: f64| n(v * 100.0);
    let mut style = match place {
        Some((l, t, pw, ph)) => format!(
            "left:{}%;top:{}%;width:{}%;height:{}%;",
            pct(l),
            pct(t),
            pct(pw),
            pct(ph)
        ),
        None => "left:0;top:0;width:100%;height:100%;".to_string(),
    };
    // A rotated shape's reflection is not rotated with it: Excel mirrors the rotated shape about
    // a horizontal line below its lowest point. So it is drawn by an unrotated box around the
    // rotated shape (its bounding box), the shape in it.
    let mut outer = None;
    if x.rot != 0.0 {
        let _ = write!(style, "transform:rotate({}deg);", n(x.rot));
    }
    // The shape's effects (shadow, glow, reflection) on all of it, its text too (as Excel shows
    // them on the text of a shape without fill).
    if obj.name() != "grpSp" {
        let fx = obj.child("spPr").and_then(|p| p.child("effectLst"));
        style.push_str(&effect_css(fx, &ctx.theme, x.rot));
        let reflect = reflect_css(fx);
        if x.rot != 0.0 && !reflect.is_empty() && w > 0.0 && h > 0.0 {
            let t = x.rot.to_radians();
            let (bw, bh) = (
                w * t.cos().abs() + h * t.sin().abs(),
                w * t.sin().abs() + h * t.cos().abs(),
            );
            let (dx, dy) = ((bw - w) / 2.0, (bh - h) / 2.0);
            // The bounding box where the shape's box is (its size as a fraction of the shape's).
            let (l, t, pw, ph) = place.unwrap_or((0.0, 0.0, 1.0, 1.0));
            let (fx_, fy) = (dx / w, dy / h);
            outer = Some(format!(
                "left:{}%;top:{}%;width:{}%;height:{}%;{reflect}",
                pct(l - fx_ * pw),
                pct(t - fy * ph),
                pct(pw * bw / w),
                pct(ph * bh / h)
            ));
            let at = style.find("transform:").unwrap_or(0);
            style = format!(
                "left:{}%;top:{}%;width:{}%;height:{}%;{}",
                pct(dx / bw),
                pct(dy / bh),
                pct(w / bw),
                pct(h / bh),
                &style[at..]
            );
        } else {
            style.push_str(&reflect);
        }
    }
    let inner = match obj.name() {
        "grpSp" => group_html(ctx, obj, &x, w, h),
        "pic" => picture_html(ctx, obj, &x),
        "graphicFrame" => String::new(),
        _ => shape_html(ctx, obj, &x, w, h),
    };
    if inner.is_empty() {
        return String::new();
    }
    let html = format!("<div class=\"shape\" style=\"{style}\">{inner}</div>");
    match outer {
        Some(o) => format!("<div class=\"refl\" style=\"position:absolute;{o}\">{html}</div>"),
        None => html,
    }
}

fn group_html(ctx: &Ctx, g: Element<'_>, x: &Xfrm, w: f64, h: f64) -> String {
    // Children are in the group's child coordinates (chOff, chExt).
    let (cw, ch) = (
        if x.ch_ext.0 > 0.0 {
            x.ch_ext.0
        } else {
            x.ext.0.max(0.01)
        },
        if x.ch_ext.1 > 0.0 {
            x.ch_ext.1
        } else {
            x.ext.1.max(0.01)
        },
    );
    let mut out = String::new();
    for c in g
        .elements()
        .filter(|c| matches!(c.name(), "sp" | "cxnSp" | "grpSp" | "pic"))
    {
        let Some(cx) = xfrm(c) else { continue };
        let place = (
            (cx.off.0 - x.ch_off.0) / cw,
            (cx.off.1 - x.ch_off.1) / ch,
            cx.ext.0 / cw,
            cx.ext.1 / ch,
        );
        out.push_str(&object_html(
            ctx,
            c,
            Some(place),
            Some((cx.ext.0 * w / cw, cx.ext.1 * h / ch)),
        ));
    }
    if x.flip_h || x.flip_v {
        return format!(
            "<div style=\"position:absolute;inset:0;transform:scale({},{})\">{out}</div>",
            if x.flip_h { -1 } else { 1 },
            if x.flip_v { -1 } else { 1 }
        );
    }
    out
}

/// A percentage of DrawingML as a fraction: in 1/1000 percent (`25000`), or as ISO 29500 strict
/// writes it (`25%`).
pub(crate) fn fraction_of(v: &str) -> f64 {
    let v = v.trim();
    let f = match v.strip_suffix('%') {
        Some(p) => p.parse::<f64>().map(|x| x / 100.0),
        None => v.parse::<f64>().map(|x| x / 100_000.0),
    };
    f.ok().filter(|x| x.is_finite()).unwrap_or(0.0)
}

/// トリミング of a picture (the `srcRect` of its `blipFill`): how much is cut off at the left, the
/// top, the right and the bottom, as fractions of the picture (less than 0: the box is larger
/// than the picture there). None when it is not cropped (or nothing would be left).
fn crop_of(pic: Element<'_>) -> Option<[f64; 4]> {
    let r = pic.child("blipFill")?.child("srcRect")?;
    let crop = ["l", "t", "r", "b"].map(|k| r.attr(k).map_or(0.0, fraction_of));
    let left = (1.0 - crop[0] - crop[2]).min(1.0 - crop[1] - crop[3]);
    (crop != [0.0; 4] && left > 1e-6).then_some(crop)
}

fn picture_html(ctx: &Ctx, pic: Element<'_>, x: &Xfrm) -> String {
    // An SVG picture is a PNG fallback in a:blip with the SVG itself in the blip's extension
    // (asvg:svgBlip); use the SVG so that it stays sharp.
    let blip = pic.find("blip");
    let found = |b: Option<Element<'_>>| {
        let id = b?.attr("embed")?;
        let (_, part) = ctx.rels.get(id)?;
        Some((part.clone(), ctx.parts.bytes(part)?))
    };
    let Some((part, data)) = found(blip.and_then(|b| b.find("svgBlip"))).or_else(|| found(blip))
    else {
        return String::new();
    };
    let flip = if x.flip_h || x.flip_v {
        format!(
            "transform:scale({},{});",
            if x.flip_h { -1 } else { 1 },
            if x.flip_v { -1 } else { 1 }
        )
    } else {
        String::new()
    };
    let Some([l, t, r, b]) = crop_of(pic) else {
        return picture_of(ctx, &part, data, &flip);
    };
    // Cropped: the whole picture so large that what is left of it fills the box, which cuts off
    // the rest. (The box is flipped, not the picture in it: what is cut off is said of the
    // picture as it is.)
    let (w, h) = (1.0 - l - r, 1.0 - t - b);
    let pct = |v: f64| n(v * 100.0);
    format!(
        "<div class=\"crop\" style=\"position:absolute;inset:0;overflow:hidden;{flip}\"><div style=\"position:absolute;left:{}%;top:{}%;width:{}%;height:{}%\">{}</div></div>",
        pct(-l / w),
        pct(-t / h),
        pct(1.0 / w),
        pct(1.0 / h),
        picture_of(ctx, &part, data, "")
    )
}

/// An `<img>` filling its box for the picture `part`, or a box saying that it cannot be shown.
pub(crate) fn picture_of(ctx: &Ctx, part: &str, data: &[u8], style: &str) -> String {
    // EMF (a range copied as a picture, a linked picture, the preview of an object): as SVG.
    if part.to_ascii_lowercase().ends_with(".emf")
        && let Some(svg) = super::emf::to_svg(data)
    {
        let i = ctx
            .images
            .borrow_mut()
            .add(part, svg.as_bytes(), "image/svg+xml");
        return format!(
            "<img alt=\"\" data-img=\"{i}\" style=\"position:absolute;inset:0;width:100%;height:100%;{style}\">"
        );
    }
    let Some(mime) = image_mime(part) else {
        let kind = part.rsplit('.').next().unwrap_or("").to_ascii_uppercase();
        return ras_i18n::trf!(
            "<div class=\"noimage\">表示できない形式の画像（{}）</div>",
            "<div class=\"noimage\">A picture in a format that cannot be shown ({})</div>",
            esc(&kind)
        );
    };
    let svg;
    let data = if mime == "image/svg+xml" {
        svg = svg_stretched(data);
        svg.as_slice()
    } else {
        data
    };
    let i = ctx.images.borrow_mut().add(part, data, mime);
    format!(
        "<img alt=\"\" data-img=\"{i}\" style=\"position:absolute;inset:0;width:100%;height:100%;{style}\">"
    )
}

/// An SVG that fills the picture's box as Excel draws it: stretched (preserveAspectRatio="none")
/// and scaled (a viewBox from width and height when it has none; without one a browser draws it
/// at its own size).
fn svg_stretched(data: &[u8]) -> Vec<u8> {
    let s = String::from_utf8_lossy(data);
    let Some(start) = s
        .match_indices("<svg")
        .map(|(i, _)| i)
        .find(|&i| s[i + 4..].starts_with(|c: char| c.is_whitespace() || c == '>' || c == '/'))
    else {
        return data.to_vec();
    };
    let Some(len) = s[start..].find('>') else {
        return data.to_vec();
    };
    let mut end = start + len;
    if s[..end].ends_with('/') {
        end -= 1;
    }
    let tag = &s[start..end];
    let attr = |name: &str| {
        let i = tag.match_indices(name).map(|(i, _)| i).find(|&i| {
            tag[..i].ends_with(char::is_whitespace)
                && tag[i + name.len()..].trim_start().starts_with('=')
        })?;
        let rest = tag[i + name.len()..].trim_start()[1..].trim_start();
        let q = rest.chars().next().filter(|c| *c == '"' || *c == '\'')?;
        rest[1..].split(q).next()
    };
    let mut add = String::new();
    if attr("viewBox").is_none() {
        let size = |name| {
            attr(name)
                .and_then(|v| v.trim().trim_end_matches("px").trim().parse::<f64>().ok())
                .filter(|v| *v > 0.0)
        };
        if let (Some(w), Some(h)) = (size("width"), size("height")) {
            let _ = write!(add, " viewBox=\"0 0 {} {}\"", n(w), n(h));
        }
    }
    if attr("preserveAspectRatio").is_none() {
        add.push_str(" preserveAspectRatio=\"none\"");
    }
    format!("{}{add}{}", &s[..end], &s[end..]).into_bytes()
}

/// An arrowhead of a line end (headEnd / tailEnd), as an SVG marker.
fn marker(end: Option<Element<'_>>, color: &str, id: &str, width: f64) -> Option<String> {
    let e = end?;
    let kind = e.attr("type")?;
    let size = |k: &str| match e.attr(k) {
        Some("sm") => 2.0,
        Some("lg") => 5.0,
        _ => 3.0,
    };
    // As Excel: in proportion to the line, but not tiny on thin lines.
    let unit = width.max(2.0);
    let (mw, mh) = (size("w") * unit, size("len") * unit);
    let shape = match kind {
        "triangle" => "<path d=\"M0,0 L10,5 L0,10 Z\"/>".to_string(),
        "stealth" => "<path d=\"M0,0 L10,5 L0,10 L3,5 Z\"/>".to_string(),
        "arrow" => format!(
            "<path d=\"M0,0 L10,5 L0,10\" fill=\"none\" stroke=\"{color}\" stroke-width=\"1.5\"/>"
        ),
        "diamond" => "<path d=\"M0,5 L5,0 L10,5 L5,10 Z\"/>".to_string(),
        "oval" => "<circle cx=\"5\" cy=\"5\" r=\"5\"/>".to_string(),
        _ => return None,
    };
    let refx = if matches!(kind, "diamond" | "oval") {
        5
    } else {
        9
    };
    Some(format!(
        "<marker id=\"{id}\" viewBox=\"0 0 10 10\" refX=\"{refx}\" refY=\"5\" markerWidth=\"{}\" markerHeight=\"{}\" orient=\"auto-start-reverse\" markerUnits=\"userSpaceOnUse\" fill=\"{color}\" overflow=\"visible\">{shape}</marker>",
        n(mh),
        n(mw)
    ))
}

fn dash(ln: Option<Element<'_>>, width: f64) -> String {
    let Some(d) = ln
        .and_then(|l| l.child("prstDash"))
        .and_then(|p| p.attr("val"))
    else {
        return String::new();
    };
    let k = width.max(0.5);
    let pattern: &[f64] = match d {
        "dash" => &[4.0, 3.0],
        "sysDash" => &[3.0, 1.0],
        "dot" | "sysDot" => &[1.0, 1.0],
        "lgDash" => &[8.0, 3.0],
        "dashDot" | "sysDashDot" => &[4.0, 3.0, 1.0, 3.0],
        "lgDashDot" => &[8.0, 3.0, 1.0, 3.0],
        "lgDashDotDot" | "sysDashDotDot" => &[8.0, 3.0, 1.0, 3.0, 1.0, 3.0],
        _ => return String::new(),
    };
    let v: Vec<String> = pattern.iter().map(|x| n(x * k)).collect();
    format!(" stroke-dasharray=\"{}\"", v.join(" "))
}

/// The fill and line of a shape, a connector or a picture as `shape_html` draws them: its own,
/// else its style's (a picture has none but its own).
fn paint_of(ctx: &Ctx, sp: Element<'_>) -> serde_json::Value {
    let props = sp.child("spPr");
    let ln = props.and_then(|p| p.child("ln"));
    let color = |c: Option<(String, f64)>| match c {
        Some((c, _)) if c != "none" => serde_json::json!(c.to_ascii_uppercase()),
        _ => serde_json::Value::Null,
    };
    let fill = if sp.name() == "cxnSp" {
        None
    } else {
        fill_color(props, &ctx.theme)
            .or_else(|| style_ref(sp, "fillRef", &ctx.theme).map(|(c, _)| (c, 1.0)))
    };
    let line = fill_color(ln, &ctx.theme)
        .or_else(|| style_ref(sp, "lnRef", &ctx.theme).map(|(c, _)| (c, 1.0)));
    let width = ln
        .and_then(|l| l.attr("w"))
        .and_then(|v| v.parse::<f64>().ok())
        .map(|v| v / EMU_PT)
        .unwrap_or_else(
            || match style_ref(sp, "lnRef", &ctx.theme).map(|(_, i)| i) {
                Some(1) => 0.5,
                Some(3) => 1.5,
                Some(_) => 1.0,
                None => 0.75,
            },
        );
    let mut j = serde_json::json!({ "fill": color(fill), "line": color(line), "lineWidth": (width * 100.0).round() / 100.0 });
    // The effects drawn (effect_css, reflect_css): 影 (外側), 光彩, 反射; null: none.
    let fx = props.and_then(|p| p.child("effectLst"));
    let r2 = |v: f64| (v * 100.0).round() / 100.0;
    let num = |e: Element<'_>, k: &str, d: f64| {
        e.attr(k).and_then(|v| v.parse::<f64>().ok()).unwrap_or(d)
    };
    let pt = |e: Element<'_>, k: &str| r2(num(e, k, 0.0) / EMU_PT);
    let colored = |e: Element<'_>| {
        (
            color_of(e, &ctx.theme).map(|c| c.to_ascii_uppercase()),
            (100.0 - alpha_of(e) * 100.0).round(),
        )
    };
    j["shadow"] = match fx.and_then(|f| f.child("outerShdw")) {
        Some(s) => {
            let (c, t) = colored(s);
            serde_json::json!({
                "color": c.unwrap_or_else(|| "#000000".into()),
                "transparency": t,
                "blur": pt(s, "blurRad"),
                "angle": r2(num(s, "dir", 0.0) / 60000.0),
                "distance": pt(s, "dist"),
            })
        }
        None => serde_json::Value::Null,
    };
    j["glow"] = match fx.and_then(|f| f.child("glow")) {
        Some(g) => {
            let (c, t) = colored(g);
            serde_json::json!({
                "color": c.unwrap_or_else(|| "#000000".into()),
                "transparency": t,
                "size": pt(g, "rad"),
            })
        }
        None => serde_json::Value::Null,
    };
    j["reflection"] = match fx.and_then(|f| f.child("reflection")) {
        Some(r) => serde_json::json!({
            "transparency": r2(100.0 - num(r, "stA", 100_000.0) / 1000.0),
            "size": r2(num(r, "endPos", 100_000.0) / 1000.0),
            "distance": pt(r, "dist"),
            "blur": pt(r, "blurRad"),
        }),
        None => serde_json::Value::Null,
    };
    // 塗りつぶし (グラデーション): its stops, angle (linear) or path (from the center).
    j["gradient"] = match props.and_then(|p| p.child("gradFill")) {
        Some(g) if sp.name() != "cxnSp" => {
            let stops: Vec<serde_json::Value> = g
                .child("gsLst")
                .map(|l| {
                    l.children("gs")
                        .filter_map(|s| {
                            let c = color_of(s, &ctx.theme)?.to_ascii_uppercase();
                            Some(serde_json::json!([r2(num(s, "pos", 0.0) / 1000.0), c]))
                        })
                        .collect()
                })
                .unwrap_or_default();
            serde_json::json!({
                "stops": stops,
                "angle": r2(g.child("lin").map_or(0.0, |l| num(l, "ang", 0.0)) / 60000.0),
                "path": g.child("path").and_then(|p| p.attr("path")),
            })
        }
        _ => serde_json::Value::Null,
    };
    j["dash"] = serde_json::json!(
        ln.and_then(|l| l.child("prstDash"))
            .and_then(|d| d.attr("val"))
            .unwrap_or("solid")
    );
    j["softEdge"] = match fx.and_then(|f| f.child("softEdge")) {
        Some(e) => serde_json::json!(pt(e, "rad")),
        None => serde_json::Value::Null,
    };
    j["bevel"] = match props
        .and_then(|p| p.child("sp3d"))
        .and_then(|d| d.child("bevelT"))
    {
        Some(b) => serde_json::json!({
            "type": b.attr("prst").unwrap_or("circle"),
            "width": r2(num(b, "w", 76200.0) / EMU_PT),
            "height": r2(num(b, "h", 76200.0) / EMU_PT),
        }),
        None => serde_json::Value::Null,
    };
    // The font of its text (of its first run, else of its end of paragraph (no text yet), else
    // of the paragraph's defaults).
    if let Some(tx) = sp.child("txBody") {
        let rpr = tx
            .children("p")
            .find_map(|p| p.children("r").next().and_then(|r| r.child("rPr")))
            .or_else(|| tx.children("p").find_map(|p| p.child("endParaRPr")))
            .or_else(|| {
                tx.children("p")
                    .find_map(|p| p.child("pPr").and_then(|x| x.child("defRPr")))
            });
        let on = |k: &str| {
            rpr.and_then(|r| r.attr(k))
                .is_some_and(|v| v == "1" || v == "true")
        };
        j["font"] = serde_json::json!({
            "name": rpr
                .and_then(|r| r.child("latin").or_else(|| r.child("ea")))
                .and_then(|f| f.attr("typeface"))
                .filter(|f| !f.starts_with('+')),
            "size": rpr.map_or(11.0, |r| num(r, "sz", 1100.0) / 100.0),
            "bold": on("b"),
            "italic": on("i"),
            "underline": rpr.and_then(|r| r.attr("u")).is_some_and(|u| u != "none"),
            "color": rpr
                .and_then(|r| r.child("solidFill"))
                .and_then(|f| color_of(f, &ctx.theme))
                .map(|c| c.to_ascii_uppercase()),
        });
    }
    j
}

/// Whether the text of a shape (its text body `tx`) is let out of it, as
/// `TextFrame.HorizontalOverflow` / `VerticalOverflow` read it: 0 overflow, 1 clip (down also 2
/// ellipsis). Without the attributes, as the file format has it: let out; a shape without a text
/// body, as Excel makes one: clipped.
fn overflow_of(tx: Option<Element<'_>>) -> (u8, u8) {
    let Some(body) = tx.map(|t| t.child("bodyPr")) else {
        return (1, 1);
    };
    let way = |k: &str| match body.and_then(|b| b.attr(k)) {
        Some("clip") => 1,
        Some("ellipsis") => 2,
        _ => 0,
    };
    (way("horzOverflow"), way("vertOverflow"))
}

/// The text box of a shape as the stand-in sizes the shape to its text: `{ anchor ("t", "ctr",
/// "b"), wrap, inset: [left, top, right, bottom] (points), align ("l", "ctr", "r"), font, size,
/// room (`geometry_room`) }
/// (the font of its first run, else Calibri 11, as Excel's shapes have it).
fn fit_box_of(sp: Element<'_>) -> serde_json::Value {
    let tx = sp.child("txBody");
    let body = tx.and_then(|t| t.child("bodyPr"));
    let ins = |k: &str, d: f64| {
        body.and_then(|b| b.attr(k))
            .and_then(|v| v.parse::<f64>().ok())
            .unwrap_or(d)
            / EMU_PT
    };
    let p = tx.and_then(|t| t.children("p").next());
    let rpr = p
        .and_then(|p| p.elements().find(|c| c.name() == "r"))
        .and_then(|r| r.child("rPr"));
    let size = rpr
        .and_then(|r| r.attr("sz"))
        .and_then(|v| v.parse::<f64>().ok())
        .map_or(11.0, |v| v / 100.0);
    let font = rpr
        .and_then(|r| r.child("latin"))
        .and_then(|l| l.attr("typeface"))
        .filter(|f| !f.starts_with('+'))
        .unwrap_or("Calibri");
    let anchor = match body.and_then(|b| b.attr("anchor")) {
        Some(a @ ("ctr" | "b")) => a,
        Some(_) => "t",
        None if tx.is_none() => "ctr",
        None => "t",
    };
    let align = p
        .and_then(|p| p.child("pPr"))
        .and_then(|x| x.attr("algn"))
        .filter(|a| matches!(*a, "ctr" | "r"))
        .unwrap_or("l");
    let mut out = serde_json::json!({
        "anchor": anchor,
        "wrap": body.and_then(|b| b.attr("wrap")) != Some("none"),
        "inset": [ins("lIns", 91440.0), ins("tIns", 45720.0), ins("rIns", 91440.0), ins("bIns", 45720.0)],
        "align": align,
        "font": font,
        "size": size,
    });
    if let Some(room) = geometry_room(sp) {
        out["room"] = room;
    }
    out
}

/// The text box of a shape as `text_html` draws it (a shape without text: as one is given,
/// centered).
fn text_box_of(ctx: &Ctx, sp: Element<'_>) -> serde_json::Value {
    let tx = sp.child("txBody");
    let body = tx.and_then(|t| t.child("bodyPr"));
    let ins = |k: &str, d: f64| {
        let v = body
            .and_then(|b| b.attr(k))
            .and_then(|v| v.parse::<f64>().ok())
            .unwrap_or(d)
            / EMU_PT;
        (v * 100.0).round() / 100.0
    };
    let anchor = match body.and_then(|b| b.attr("anchor")) {
        Some(a @ ("ctr" | "b")) => a,
        Some(_) => "t",
        None if tx.is_none() => "ctr",
        None => "t",
    };
    let color = style_ref(sp, "fontRef", &ctx.theme)
        .map(|(c, _)| c)
        .unwrap_or_else(|| "#000000".into());
    let (horz, vert) = overflow_of(tx);
    let mut out = serde_json::json!({
        "anchor": anchor,
        "wrap": body.and_then(|b| b.attr("wrap")) != Some("none"),
        // テキストを図形からはみ出して表示する (both ways), テキストに合わせて図形のサイズを調整する.
        "overflow": horz == 0 && vert == 0,
        "autoFit": body.is_some_and(|b| b.child("spAutoFit").is_some()),
        "inset": [ins("lIns", 91440.0), ins("tIns", 45720.0), ins("rIns", 91440.0), ins("bIns", 45720.0)],
        "color": color,
    });
    if let Some(room) = geometry_room(sp) {
        out["room"] = room;
    }
    // The height of a line per point, of letters and of Japanese, in the fonts of its first run
    // (the text typed into it is laid out so).
    let p = tx.and_then(|t| t.children("p").next());
    let def = p
        .and_then(|p| p.child("pPr"))
        .and_then(|x| x.child("defRPr"))
        .or_else(|| {
            tx.and_then(|t| t.child("lstStyle"))
                .and_then(|l| l.child("lvl1pPr"))
                .and_then(|x| x.child("defRPr"))
        });
    let rpr = p
        .and_then(|p| p.elements().find(|c| c.name() == "r"))
        .and_then(|r| r.child("rPr"));
    let round = |v: f64| (v * 1000.0).round() / 1000.0;
    out["lines"] = serde_json::json!([
        round(line_ratio(rpr, def, false)),
        round(line_ratio(rpr, def, true))
    ]);
    out
}

/// What the text box of a shape's geometry leaves out of the shape at other heights, at its
/// width: `[[height, across, down], …]` in points (across: left plus right, down: top plus
/// bottom), heights from a 16th of its width to 64 times it (a rounded rectangle's corners
/// follow the shorter side). Excel sizes a shape to its text (テキストに合わせて図形のサイズを
/// 調整する) by that box: an oval as tall as its text over cos 45°, a diamond twice it. None
/// for a geometry whose text box is the shape's box (a rectangle, a text box).
fn geometry_room(sp: Element<'_>) -> Option<serde_json::Value> {
    let g = sp.child("spPr").and_then(|p| p.child("prstGeom"))?;
    let prst = g.attr("prst").unwrap_or("rect");
    let w = xfrm(sp)?.ext.0;
    if w <= 0.0 {
        return None;
    }
    let round = |v: f64| (v * 100.0).round() / 100.0;
    let mut any = false;
    let rows: Vec<serde_json::Value> = (0..=40)
        .filter_map(|i| {
            let h = w * 2f64.powf(i as f64 / 4.0 - 4.0);
            let (l, t, r, b) = geom::preset(prst, Some(g), w, h)?.text?;
            let (across, down) = (l.max(0.0) + (w - r).max(0.0), t.max(0.0) + (h - b).max(0.0));
            any |= across > 0.005 || down > 0.005;
            Some(serde_json::json!([round(h), round(across), round(down)]))
        })
        .collect();
    any.then_some(serde_json::Value::Array(rows))
}

fn shape_html(ctx: &Ctx, sp: Element<'_>, x: &Xfrm, w: f64, h: f64) -> String {
    let props = sp.child("spPr");
    let geom = if let Some(g) = props.and_then(|p| p.child("prstGeom")) {
        // Presets that are not defined are drawn as their rectangle.
        geom::preset(g.attr("prst").unwrap_or("rect"), Some(g), w, h)
            .or_else(|| geom::preset("rect", None, w, h))
    } else if let Some(g) = props.and_then(|p| p.child("custGeom")) {
        Some(geom::custom(g, w, h))
    } else if sp.name() == "cxnSp" {
        geom::preset("line", None, w, h)
    } else {
        None
    };
    let paths = geom
        .as_ref()
        .map(|g| g.paths.as_slice())
        .unwrap_or_default();
    let ln = props.and_then(|p| p.child("ln"));
    // Fill: the shape's own, else the theme's by its style.
    let fill = fill_color(props, &ctx.theme)
        .or_else(|| style_ref(sp, "fillRef", &ctx.theme).map(|(c, _)| (c, 1.0)))
        .unwrap_or(("none".into(), 1.0));
    let stroke = fill_color(ln, &ctx.theme)
        .or_else(|| style_ref(sp, "lnRef", &ctx.theme).map(|(c, _)| (c, 1.0)))
        .unwrap_or(("none".into(), 1.0));
    let width = ln
        .and_then(|l| l.attr("w"))
        .and_then(|v| v.parse::<f64>().ok())
        .map(|v| v / EMU_PT)
        .unwrap_or_else(
            || match style_ref(sp, "lnRef", &ctx.theme).map(|(_, i)| i) {
                Some(1) => 0.5,
                Some(3) => 1.5,
                Some(_) => 1.0,
                None => 0.75,
            },
        );
    let op = |name: &str, a: f64| {
        if a < 1.0 {
            format!(" {name}-opacity=\"{}\"", n(a))
        } else {
            String::new()
        }
    };
    let mut body = String::new();
    let mut defs = String::new();
    // A gradient fill of its own (fill_color gives its first stop).
    let gradient = props
        .and_then(|p| p.child("gradFill"))
        .filter(|_| sp.name() != "cxnSp" && fill.0 != "none")
        .and_then(|g| {
            let id = ctx.ids.get();
            ctx.ids.set(id + 1);
            let gid = format!("ras-g{id}");
            defs.push_str(&gradient_svg(g, &gid, &ctx.theme)?);
            Some(format!("url(#{gid})"))
        });
    // The arrowheads (made once, for the open paths).
    let mut ends: Option<String> = None;
    for p in paths {
        let f = if p.fill == geom::Fill::None || fill.0 == "none" {
            "none".to_string()
        } else if let Some(g) = &gradient {
            g.clone()
        } else {
            geom::shade(&fill.0, p.fill)
        };
        let s = if p.stroke { stroke.0.as_str() } else { "none" };
        if p.d.is_empty() || (f == "none" && s == "none") {
            continue;
        }
        let _ = write!(body, "<path d=\"{}\" fill=\"{f}\"", p.d);
        if f != "none" {
            body.push_str(&op("fill", fill.1));
        }
        if s == "none" {
            body.push_str(" stroke=\"none\"");
        } else {
            let _ = write!(
                body,
                " stroke=\"{s}\" stroke-width=\"{}\"{}{} stroke-linejoin=\"round\"",
                n(width),
                op("stroke", stroke.1),
                dash(ln, width)
            );
            if p.open {
                let e = ends.get_or_insert_with(|| {
                    let id = ctx.ids.get();
                    ctx.ids.set(id + 1);
                    let mut e = String::new();
                    for (k, attr) in [("headEnd", "marker-start"), ("tailEnd", "marker-end")] {
                        let mid = format!("ras-m{id}{k}");
                        if let Some(m) = marker(ln.and_then(|l| l.child(k)), s, &mid, width) {
                            defs.push_str(&m);
                            let _ = write!(e, " {attr}=\"url(#{mid})\"");
                        }
                    }
                    e
                });
                body.push_str(e);
            }
        }
        body.push_str("/>");
    }
    let mut svg = String::new();
    if !body.is_empty() {
        let flip = if x.flip_h || x.flip_v {
            format!(
                " transform=\"translate({},{}) scale({},{})\"",
                if x.flip_h { n(w) } else { "0".into() },
                if x.flip_v { n(h) } else { "0".into() },
                if x.flip_h { -1 } else { 1 },
                if x.flip_v { -1 } else { 1 }
            )
        } else {
            String::new()
        };
        // ぼかし and 面取り: a filter on the whole shape.
        let filter = edge_filter(props).map(|f| {
            let id = ctx.ids.get();
            ctx.ids.set(id + 1);
            let fid = format!("ras-f{id}");
            let _ = write!(
                defs,
                "<filter id=\"{fid}\" x=\"-10%\" y=\"-10%\" width=\"120%\" height=\"120%\" color-interpolation-filters=\"sRGB\">{f}</filter>"
            );
            format!(" filter=\"url(#{fid})\"")
        });
        let flip = format!("{flip}{}", filter.unwrap_or_default());
        let _ = write!(
            svg,
            "<svg viewBox=\"0 0 {w} {h}\" preserveAspectRatio=\"none\" style=\"position:absolute;inset:0;width:100%;height:100%;overflow:visible\">{}<g{flip}>{body}</g></svg>",
            if defs.is_empty() {
                String::new()
            } else {
                format!("<defs>{defs}</defs>")
            },
            w = n(w.max(0.01)),
            h = n(h.max(0.01)),
        );
    }
    // The text box of the geometry, mirrored with the shape.
    let rect = geom.as_ref().and_then(|g| g.text).map(|(l, t, r, b)| {
        let (l, r) = if x.flip_h { (w - r, w - l) } else { (l, r) };
        let (t, b) = if x.flip_v { (h - b, h - t) } else { (t, b) };
        (l.max(0.0), t.max(0.0), (w - r).max(0.0), (h - b).max(0.0))
    });
    let text = sp
        .child("txBody")
        .map(|t| text_html(ctx, sp, t, rect.unwrap_or_default(), (w, h), x.rot))
        .unwrap_or_default();
    format!("{svg}{text}")
}

/// The text of a shape (txBody). `bx` is the distance of the geometry's text box from the
/// shape's edges (left, top, right, bottom); `size` is the shape's size and `rot` its rotation
/// (degrees).
///
/// WordArt is text with effects (text_fill, the outline, effect_css) and maybe a text warp
/// (bodyPr's prstTxWarp): its lines are put in a .warp box with the warp's paths, and the page
/// lays the characters out along them (`warpText` in view/js).
pub(crate) fn text_html(
    ctx: &Ctx,
    sp: Element<'_>,
    tx: Element<'_>,
    bx: (f64, f64, f64, f64),
    size: (f64, f64),
    rot: f64,
) -> String {
    let body = tx.child("bodyPr");
    let ins = |k: &str, d: f64| {
        body.and_then(|b| b.attr(k))
            .and_then(|v| v.parse::<f64>().ok())
            .unwrap_or(d)
            / EMU_PT
    };
    let vert = matches!(
        body.and_then(|b| b.attr("vert")),
        Some("vert" | "eaVert" | "wordArtVert" | "mongolianVert")
    );
    let (li, ti, ri, bi) = (
        ins("lIns", 91440.0),
        ins("tIns", 45720.0),
        ins("rIns", 91440.0),
        ins("bIns", 45720.0),
    );
    // Text written down: the margins turn with it (its left one at the top, as Excel puts a
    // vertical text box's 0.25 cm above and below the text).
    let (li, ti, ri, bi) = if vert {
        (bi, li, ti, ri)
    } else {
        (li, ti, ri, bi)
    };
    let (l, t, r, b) = (bx.0 + li, bx.1 + ti, bx.2 + ri, bx.3 + bi);
    let anchor = match body.and_then(|b| b.attr("anchor")) {
        Some("ctr") => "center",
        Some("b") => "flex-end",
        _ => "flex-start",
    };
    let nowrap = body.and_then(|b| b.attr("wrap")) == Some("none");
    let base_color = style_ref(sp, "fontRef", &ctx.theme)
        .map(|(c, _)| c)
        .unwrap_or_else(|| "#000000".into());
    // Defaults from the list style (lvl1pPr/defRPr).
    let lst = tx.child("lstStyle").and_then(|l| l.child("lvl1pPr"));
    let mut paras = String::new();
    let mut any = false;
    // The reflection of the text (of its first run with one).
    let mut reflect = String::new();
    for p in tx.children("p") {
        let ppr = p.child("pPr");
        let algn = ppr
            .and_then(|x| x.attr("algn"))
            .or_else(|| lst.and_then(|x| x.attr("algn")));
        let align = match algn {
            Some("ctr") => "center",
            Some("r") => "right",
            Some("just") | Some("dist") => "justify",
            _ => "left",
        };
        let def = ppr
            .and_then(|x| x.child("defRPr"))
            .or_else(|| lst.and_then(|x| x.child("defRPr")));
        let mut runs = String::new();
        if let Some(bu) = ppr
            .and_then(|x| x.child("buChar"))
            .and_then(|c| c.attr("char"))
        {
            let _ = write!(runs, "{}&nbsp;", esc(bu));
        }
        let mut size_last = def
            .and_then(|d| d.attr("sz"))
            .and_then(|v| v.parse::<f64>().ok())
            .map(|v| v / 100.0);
        // The height of its lines per point: the tallest of its runs' (`line_ratio`).
        let mut ratio: f64 = 0.0;
        for c in p.elements() {
            match c.name() {
                "r" | "fld" => {
                    let s = c
                        .child("t")
                        .map(|t| t.text().into_owned())
                        .unwrap_or_default();
                    if s.is_empty() {
                        continue;
                    }
                    any = true;
                    let rpr = c.child("rPr");
                    ratio = ratio.max(line_ratio(rpr, def, s.chars().any(wide)));
                    let css = run_css(ctx, rpr, def, &base_color, rot);
                    if reflect.is_empty() {
                        reflect = reflect_css(
                            rpr.and_then(|r| r.child("effectLst"))
                                .or_else(|| def.and_then(|d| d.child("effectLst"))),
                        );
                    }
                    if let Some(sz) = rpr
                        .and_then(|x| x.attr("sz"))
                        .and_then(|v| v.parse::<f64>().ok())
                    {
                        size_last = Some(sz / 100.0);
                    }
                    let _ = write!(runs, "<span style=\"{css}\">{}</span>", esc(&s));
                }
                "br" => runs.push_str("<br>"),
                _ => {}
            }
        }
        if runs.is_empty() {
            // An empty paragraph keeps its line.
            let sz = p
                .child("endParaRPr")
                .and_then(|x| x.attr("sz"))
                .and_then(|v| v.parse::<f64>().ok())
                .map(|v| v / 100.0)
                .or(size_last)
                .unwrap_or(11.0);
            runs = format!("<span style=\"font-size:{}pt\">&nbsp;</span>", n(sz));
        }
        if ratio == 0.0 {
            ratio = line_ratio(p.child("endParaRPr"), def, false);
        }
        let _ = write!(
            paras,
            "<p style=\"margin:0;text-align:{align};line-height:{}\">{runs}</p>",
            n((ratio * 1000.0).round() / 1000.0)
        );
    }
    if !any {
        return String::new();
    }
    let family = esc(&font_family(&ctx.font.0));
    // A text warp: in the text box less its insets.
    let (ww, wh) = (size.0 - l - r, size.1 - t - b);
    if let Some(warp) = body.and_then(|b| b.child("prstTxWarp"))
        && ww > 0.0
        && wh > 0.0
        && let Some(paths) = geom::text_warp(warp.attr("prst").unwrap_or(""), Some(warp), ww, wh)
    {
        let paths: Vec<String> = paths
            .iter()
            .map(|p| {
                format!(
                    "[{}]",
                    p.iter()
                        .map(|(x, y)| format!("{},{}", n(*x), n(*y)))
                        .collect::<Vec<_>>()
                        .join(",")
                )
            })
            .collect();
        let spec = format!(
            "{{\"w\":{},\"h\":{},\"paths\":[{}]}}",
            n(ww),
            n(wh),
            paths.join(",")
        );
        return format!(
            "<div class=\"warp\" data-warp=\"{}\" style=\"position:absolute;left:{}pt;top:{}pt;width:{}pt;height:{}pt;overflow:visible;line-height:1.2;white-space:pre;font-family:{family};font-size:11pt;color:{base_color};{reflect}\">{paras}</div>",
            esc(&spec),
            n(l),
            n(t),
            n(ww),
            n(wh)
        );
    }
    if !reflect.is_empty() {
        // Reflected below the text, not below the box.
        paras = format!("<div style=\"{reflect}\">{paras}</div>");
    }
    let mut style = format!(
        "position:absolute;inset:0;box-sizing:border-box;padding:{}pt {}pt {}pt {}pt;display:flex;flex-direction:column;justify-content:{anchor};overflow:visible;line-height:1.2;font-family:{};font-size:11pt;color:{base_color};",
        n(t),
        n(r),
        n(b),
        n(l),
        family
    );
    style.push_str(if nowrap {
        "white-space:pre;"
    } else {
        "white-space:pre-wrap;overflow-wrap:anywhere;"
    });
    if vert {
        style.push_str("writing-mode:vertical-rl;");
    }
    // Text that is not let out of the shape: the lines that do not fit in the geometry's text
    // box less the margins are not drawn (the page cuts them off: `clipShapeText`), across too
    // when the text is not wrapped. As Excel 2021 cuts them: an oval or a pie keeps the lines
    // in the box inside it, a triangle those in its lower half.
    // (`data-clip-in`: that box from the shape's, top right bottom left, in points.)
    // A shape sized to its text (テキストに合わせて図形のサイズを調整する) lets nothing out, and
    // Excel ignores the setting then (its check box is off): its text is not cut, though the box
    // the stand-in sized it to be a little short of a geometry's text box (a rounded rectangle's,
    // inside its corners), which would otherwise leave no line in it.
    let (horz, down) = if body.is_some_and(|b| b.child("spAutoFit").is_some()) {
        (0, 0)
    } else {
        overflow_of(Some(tx))
    };
    let clip = match (horz != 0 && nowrap, down != 0) {
        (true, true) => " data-clip=\"hv\"",
        (true, false) => " data-clip=\"h\"",
        (false, true) => " data-clip=\"v\"",
        (false, false) => "",
    };
    let clip = if clip.is_empty() {
        String::new()
    } else {
        format!(
            "{clip} data-clip-in=\"{} {} {} {}\"",
            n(t),
            n(r),
            n(b),
            n(l)
        )
    };
    format!("<div class=\"stext\"{clip} style=\"{style}\">{paras}</div>")
}

/// The height of a line of a run of a shape's text per point of its size, as Excel lays it out
/// (umya-spreadsheet's `shape_line_height`): by its fonts (a:latin and a:ea of the run or of the
/// paragraph's defaults; the theme's, Calibri and 游ゴシック, for what they do not name) and
/// whether it has Japanese characters (`wide`).
fn line_ratio(rpr: Option<Element<'_>>, def: Option<Element<'_>>, wide: bool) -> f64 {
    let face = |k: &str| {
        [rpr, def]
            .into_iter()
            .flatten()
            .filter_map(|x| x.child(k).and_then(|c| c.attr("typeface")))
            .find(|f| !f.is_empty() && !f.starts_with('+'))
    };
    let latin = face("latin").unwrap_or("Calibri");
    let ea = face("ea").unwrap_or("游ゴシック");
    shape_line_height(latin, ea, wide, 1.0)
}

fn run_css(
    ctx: &Ctx,
    rpr: Option<Element<'_>>,
    def: Option<Element<'_>>,
    base_color: &str,
    rot: f64,
) -> String {
    let get = |k: &str| {
        rpr.and_then(|x| x.attr(k))
            .or_else(|| def.and_then(|x| x.attr(k)))
    };
    let mut css = String::new();
    if let Some(sz) = get("sz").and_then(|v| v.parse::<f64>().ok()) {
        let _ = write!(css, "font-size:{}pt;", n(sz / 100.0));
    }
    if matches!(get("b"), Some("1" | "true")) {
        css.push_str("font-weight:bold;");
    }
    if matches!(get("i"), Some("1" | "true")) {
        css.push_str("font-style:italic;");
    }
    let mut deco = Vec::new();
    if get("u").is_some_and(|u| u != "none") {
        deco.push("underline");
    }
    if get("strike").is_some_and(|s| s != "noStrike") {
        deco.push("line-through");
    }
    if !deco.is_empty() {
        let _ = write!(css, "text-decoration:{};", deco.join(" "));
    }
    match get("cap") {
        Some("all") => css.push_str("text-transform:uppercase;"),
        Some("small") => css.push_str("font-variant:small-caps;"),
        _ => {}
    }
    if let Some(spc) = get("spc")
        .and_then(|v| v.parse::<f64>().ok())
        .filter(|v| *v != 0.0)
    {
        let _ = write!(css, "letter-spacing:{}pt;", n(spc / 100.0));
    }
    let face = |n0: Option<Element<'_>>| -> Option<String> {
        let n0 = n0?;
        for k in ["ea", "latin"] {
            if let Some(f) = n0.child(k).and_then(|c| c.attr("typeface"))
                && !f.is_empty()
                && !f.starts_with('+')
            {
                return Some(f.to_string());
            }
        }
        None
    };
    if let Some(f) = face(rpr).or_else(|| face(def)) {
        let _ = write!(css, "font-family:{};", esc(&font_family(&f)));
    }
    css.push_str(&text_fill(rpr, def, &ctx.theme, base_color));
    // The outline of the characters.
    let ln = rpr
        .and_then(|x| x.child("ln"))
        .or_else(|| def.and_then(|x| x.child("ln")));
    if let Some((c, a)) = fill_color(ln, &ctx.theme).filter(|(c, _)| c != "none") {
        let w = ln
            .and_then(|l| l.attr("w"))
            .and_then(|v| v.parse::<f64>().ok())
            .map(|v| v / EMU_PT)
            .unwrap_or(0.75)
            .max(0.25);
        let _ = write!(css, "-webkit-text-stroke:{}pt {};", n(w), rgba(&c, a));
    }
    let fx = rpr
        .and_then(|x| x.child("effectLst"))
        .or_else(|| def.and_then(|x| x.child("effectLst")));
    css.push_str(&effect_css(fx, &ctx.theme, rot));
    css
}

/// The fill of a run's characters: a color, a gradient (as the background of the text) or none
/// (only the outline shows).
fn text_fill(
    rpr: Option<Element<'_>>,
    def: Option<Element<'_>>,
    theme: &HashMap<String, String>,
    base_color: &str,
) -> String {
    fn fill(r: Option<Element<'_>>) -> Option<Element<'_>> {
        r?.elements()
            .find(|c| matches!(c.name(), "solidFill" | "gradFill" | "noFill" | "pattFill"))
    }
    let Some(f) = fill(rpr).or_else(|| fill(def)) else {
        return String::new();
    };
    match f.name() {
        "noFill" => "color:transparent;".into(),
        "gradFill" => match gradient_css(f, theme) {
            Some(g) => format!(
                "background-image:{g};-webkit-background-clip:text;background-clip:text;color:transparent;"
            ),
            None => String::new(),
        },
        _ => {
            let f = if f.name() == "pattFill" {
                f.child("fgClr").unwrap_or(f)
            } else {
                f
            };
            match color_of(f, theme) {
                Some(c) if c != base_color || alpha_of(f) < 1.0 => {
                    format!("color:{};", rgba(&c, alpha_of(f)))
                }
                _ => String::new(),
            }
        }
    }
}

/// A CSS color of "#RRGGBB" with an alpha.
fn rgba(color: &str, alpha: f64) -> String {
    if alpha >= 1.0 {
        return color.to_string();
    }
    let v = color
        .strip_prefix('#')
        .and_then(|h| u32::from_str_radix(h, 16).ok())
        .unwrap_or(0);
    format!(
        "rgba({},{},{},{})",
        (v >> 16) & 0xff,
        (v >> 8) & 0xff,
        v & 0xff,
        n(alpha)
    )
}

/// The CSS color of a node with a color (a fill, a gradient stop, an effect).
fn css_color(node: Element<'_>, theme: &HashMap<String, String>) -> Option<String> {
    Some(rgba(&color_of(node, theme)?, alpha_of(node)))
}

/// A gradient fill (gradFill) as a CSS gradient: linear at its angle, or radial from the center
/// of its fillToRect.
fn gradient_css(g: Element<'_>, theme: &HashMap<String, String>) -> Option<String> {
    let mut stops: Vec<(f64, String)> = g
        .child("gsLst")?
        .children("gs")
        .filter_map(|s| {
            Some((
                s.attr("pos")
                    .and_then(|v| v.parse::<f64>().ok())
                    .unwrap_or(0.0)
                    / 1000.0,
                css_color(s, theme)?,
            ))
        })
        .collect();
    if stops.is_empty() {
        return None;
    }
    stops.sort_by(|a, b| a.0.total_cmp(&b.0));
    let list = stops
        .iter()
        .map(|(p, c)| format!("{c} {}%", n(*p)))
        .collect::<Vec<_>>()
        .join(",");
    if let Some(path) = g.child("path") {
        let r = path.child("fillToRect");
        let v = |k: &str| {
            r.and_then(|r| r.attr(k))
                .and_then(|v| v.parse::<f64>().ok())
                .unwrap_or(50000.0)
                / 1000.0
        };
        let (cx, cy) = (
            (v("l") + 100.0 - v("r")) / 2.0,
            (v("t") + 100.0 - v("b")) / 2.0,
        );
        let shape = if path.attr("path") == Some("circle") {
            "circle"
        } else {
            "ellipse"
        };
        return Some(format!(
            "radial-gradient({shape} farthest-corner at {}% {}%,{list})",
            n(cx),
            n(cy)
        ));
    }
    // DrawingML: 0 is left to right, clockwise; CSS: 90deg is left to right.
    let ang = g
        .child("lin")
        .and_then(|l| l.attr("ang"))
        .and_then(|v| v.parse::<f64>().ok())
        .unwrap_or(0.0)
        / 60000.0;
    Some(format!("linear-gradient({}deg,{list})", n(ang + 90.0)))
}

/// A gradient fill (gradFill) as an SVG gradient with the id `id`: linear at its angle across
/// the shape's box (as `scaled` has it), else radial from the center of its fillToRect.
fn gradient_svg(g: Element<'_>, id: &str, theme: &HashMap<String, String>) -> Option<String> {
    let mut stops: Vec<(f64, String, f64)> = g
        .child("gsLst")?
        .children("gs")
        .filter_map(|s| {
            Some((
                s.attr("pos")
                    .and_then(|v| v.parse::<f64>().ok())
                    .unwrap_or(0.0)
                    / 1000.0,
                color_of(s, theme)?,
                alpha_of(s),
            ))
        })
        .collect();
    if stops.is_empty() {
        return None;
    }
    stops.sort_by(|a, b| a.0.total_cmp(&b.0));
    let list: String = stops
        .iter()
        .map(|(p, c, a)| {
            format!(
                "<stop offset=\"{}%\" stop-color=\"{c}\"{}/>",
                n(*p),
                if *a < 1.0 {
                    format!(" stop-opacity=\"{}\"", n(*a))
                } else {
                    String::new()
                }
            )
        })
        .collect();
    if let Some(path) = g.child("path") {
        let r = path.child("fillToRect");
        let v = |k: &str| {
            r.and_then(|r| r.attr(k))
                .and_then(|v| v.parse::<f64>().ok())
                .unwrap_or(50000.0)
                / 100_000.0
        };
        let (cx, cy) = ((v("l") + 1.0 - v("r")) / 2.0, (v("t") + 1.0 - v("b")) / 2.0);
        // To the farthest corner.
        let rad = (cx.max(1.0 - cx).powi(2) + cy.max(1.0 - cy).powi(2)).sqrt();
        return Some(format!(
            "<radialGradient id=\"{id}\" cx=\"{}\" cy=\"{}\" r=\"{}\">{list}</radialGradient>",
            n(cx),
            n(cy),
            n(rad)
        ));
    }
    let ang = (g
        .child("lin")
        .and_then(|l| l.attr("ang"))
        .and_then(|v| v.parse::<f64>().ok())
        .unwrap_or(0.0)
        / 60000.0)
        .to_radians();
    let (c, s) = (ang.cos(), ang.sin());
    // From corner to corner of the box along the angle.
    let k = (c.abs() + s.abs()) / 2.0;
    Some(format!(
        "<linearGradient id=\"{id}\" x1=\"{}\" y1=\"{}\" x2=\"{}\" y2=\"{}\">{list}</linearGradient>",
        n(0.5 - c * k),
        n(0.5 - s * k),
        n(0.5 + c * k),
        n(0.5 + s * k)
    ))
}

/// ぼかし (softEdge of the effect list) and 面取り (the top bevel of sp3d) as the primitives of
/// an SVG filter: the bevel lit from the top left as Excel's 3 点照明, then the edges faded.
fn edge_filter(props: Option<Element<'_>>) -> Option<String> {
    let pt = |e: Element<'_>, k: &str, d: f64| {
        e.attr(k).and_then(|v| v.parse::<f64>().ok()).unwrap_or(d) / EMU_PT
    };
    let soft = props
        .and_then(|p| p.child("effectLst"))
        .and_then(|f| f.child("softEdge"))
        .map(|e| pt(e, "rad", 0.0))
        .filter(|r| *r > 0.0);
    let bevel = props
        .and_then(|p| p.child("sp3d"))
        .and_then(|d| d.child("bevelT"))
        .map(|b| (pt(b, "w", 76200.0), pt(b, "h", 76200.0)))
        .filter(|(w, h)| *w > 0.0 && *h > 0.0);
    if soft.is_none() && bevel.is_none() {
        return None;
    }
    let mut f = String::new();
    let mut last = "SourceGraphic";
    if let Some((w, h)) = bevel {
        let _ = write!(
            f,
            "<feGaussianBlur in=\"SourceAlpha\" stdDeviation=\"{}\" result=\"bb\"/><feDiffuseLighting in=\"bb\" surfaceScale=\"{}\" diffuseConstant=\"1\" lighting-color=\"#fff\" result=\"bl\"><feDistantLight azimuth=\"225\" elevation=\"45\"/></feDiffuseLighting><feComposite in=\"SourceGraphic\" in2=\"bl\" operator=\"arithmetic\" k1=\"1.414\" result=\"bm\"/><feComposite in=\"bm\" in2=\"SourceAlpha\" operator=\"in\" result=\"bv\"/>",
            n(w / 2.0),
            n(h)
        );
        last = "bv";
    }
    if let Some(r) = soft {
        let _ = write!(
            f,
            "<feMorphology in=\"SourceAlpha\" operator=\"erode\" radius=\"{}\" result=\"se\"/><feGaussianBlur in=\"se\" stdDeviation=\"{}\" result=\"sb\"/><feComposite in=\"{last}\" in2=\"sb\" operator=\"in\"/>",
            n(r / 2.0),
            n(r / 4.0)
        );
    }
    Some(f)
}

/// The glow and outer shadow of an effect list as a CSS filter. `rot` is the rotation of the
/// shape (a shadow that does not turn with it is turned back).
fn effect_css(fx: Option<Element<'_>>, theme: &HashMap<String, String>, rot: f64) -> String {
    let Some(fx) = fx else { return String::new() };
    let emu = |e: Element<'_>, k: &str| {
        e.attr(k).and_then(|v| v.parse::<f64>().ok()).unwrap_or(0.0) / EMU_PT
    };
    let mut f = Vec::new();
    // The glow first: the shadow falls from the glowing text.
    if let Some(g) = fx.child("glow")
        && let Some(c) = css_color(g, theme)
    {
        let r = n(emu(g, "rad") / 2.0);
        f.push(format!(
            "drop-shadow(0 0 {r}pt {c}) drop-shadow(0 0 {r}pt {c})"
        ));
    }
    if let Some(s) = fx.child("outerShdw")
        && let Some(c) = css_color(s, theme)
    {
        let mut dir = s
            .attr("dir")
            .and_then(|v| v.parse::<f64>().ok())
            .unwrap_or(0.0)
            / 60000.0;
        if matches!(s.attr("rotWithShape"), Some("0" | "false")) {
            dir -= rot;
        }
        let (dist, dir) = (emu(s, "dist"), dir.to_radians());
        f.push(format!(
            "drop-shadow({}pt {}pt {}pt {c})",
            n(dist * dir.cos()),
            n(dist * dir.sin()),
            n(emu(s, "blurRad") / 2.0)
        ));
    }
    if f.is_empty() {
        String::new()
    } else {
        format!("filter:{};", f.join(" "))
    }
}

/// The reflection of an effect list as -webkit-box-reflect (below, fading from stA at stPos to
/// endA at endPos).
fn reflect_css(fx: Option<Element<'_>>) -> String {
    let Some(r) = fx.and_then(|f| f.child("reflection")) else {
        return String::new();
    };
    let num = |k: &str, d: f64| r.attr(k).and_then(|v| v.parse::<f64>().ok()).unwrap_or(d);
    let (st_a, st_pos, end_a, end_pos) = (
        num("stA", 100000.0) / 100000.0,
        num("stPos", 0.0) / 1000.0,
        num("endA", 0.0) / 100000.0,
        num("endPos", 100000.0) / 1000.0,
    );
    format!(
        "-webkit-box-reflect:below {}pt linear-gradient(to top,rgba(0,0,0,{}) {}%,rgba(0,0,0,{}) {}%,transparent {}%);",
        n(num("dist", 0.0) / EMU_PT),
        n(st_a),
        n(st_pos),
        n(end_a),
        n(end_pos),
        n(end_pos)
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::view::xml::parse;

    fn ctx<'a>(
        parts: &'a Parts,
        rels: HashMap<String, (String, String)>,
        ids: &'a Cell<usize>,
        images: &'a RefCell<Images>,
    ) -> Ctx<'a> {
        Ctx {
            parts,
            rels,
            theme: HashMap::new(),
            font: ("Calibri".into(), 11.0),
            ids,
            images,
        }
    }

    #[test]
    fn base64_of_bytes() {
        assert_eq!(base64(b""), "");
        assert_eq!(base64(b"f"), "Zg==");
        assert_eq!(base64(b"fo"), "Zm8=");
        assert_eq!(base64(b"foo"), "Zm9v");
        assert_eq!(base64(b"foob"), "Zm9vYg==");
    }

    /// An SVG picture is drawn from the SVG, not from its PNG fallback; each picture once.
    #[test]
    fn svg_picture() {
        let svg = br#"<?xml version="1.0"?><svg xmlns="http://www.w3.org/2000/svg" width="20px" height="10"><rect width="20" height="10"/></svg>"#;
        let mut parts = Parts::default();
        parts.sheet.add_part("xl/media/image1.png", b"PNG".to_vec());
        parts.sheet.add_part("xl/media/image2.svg", svg.to_vec());
        let (ids, images) = (Cell::new(0), RefCell::new(Images::default()));
        let rels = HashMap::from([
            (
                "rId1".to_string(),
                ("image".to_string(), "xl/media/image1.png".to_string()),
            ),
            (
                "rId2".to_string(),
                ("image".to_string(), "xl/media/image2.svg".to_string()),
            ),
        ]);
        let ctx = ctx(&parts, rels, &ids, &images);
        let pic = parse(br#"<xdr:pic xmlns:xdr="x" xmlns:a="a" xmlns:r="r" xmlns:asvg="s"><xdr:blipFill><a:blip r:embed="rId1"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rId2"/></a:ext></a:extLst></a:blip></xdr:blipFill></xdr:pic>"#).unwrap();
        let html = picture_html(&ctx, pic, &Xfrm::default());
        assert!(html.contains("data-img=\"0\""), "{html}");
        assert!(images.borrow().list[0].starts_with("data:image/svg+xml;base64,"));
        // Without the extension: the PNG; the same picture again is the same entry.
        let pic = parse(
            br#"<xdr:pic xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><a:blip r:embed="rId1"/></xdr:pic>"#,
        )
        .unwrap();
        assert!(picture_html(&ctx, pic, &Xfrm::default()).contains("data-img=\"1\""));
        assert!(picture_html(&ctx, pic, &Xfrm::default()).contains("data-img=\"1\""));
        assert_eq!(images.borrow().list.len(), 2);
        assert_eq!(images.borrow().list[1], "data:image/png;base64,UE5H");
        // Cropped: the picture larger than its box, by what is cut off; the box flipped.
        let pic = parse(
            br#"<xdr:pic xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:blipFill><a:blip r:embed="rId1"/><a:srcRect l="25000" t="10%" r="25000"/></xdr:blipFill></xdr:pic>"#,
        )
        .unwrap();
        assert_eq!(crop_of(pic), Some([0.25, 0.1, 0.25, 0.0]));
        let flipped = Xfrm {
            flip_h: true,
            ..Default::default()
        };
        let html = picture_html(&ctx, pic, &flipped);
        assert!(
            html.starts_with("<div class=\"crop\" style=\"position:absolute;inset:0;overflow:hidden;transform:scale(-1,1);\"><div style=\"position:absolute;left:-50%;top:-11.111%;width:200%;height:111.111%\"><img "),
            "{html}"
        );
        // Not cropped (as Excel writes most pictures), or by all of it: as it is.
        for rect in ["<a:srcRect/>", r#"<a:srcRect l="50000" r="50000"/>"#] {
            let xml = format!(
                r#"<xdr:pic xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:blipFill><a:blip r:embed="rId1"/>{rect}</xdr:blipFill></xdr:pic>"#
            );
            assert_eq!(crop_of(parse(xml.as_bytes()).unwrap()), None);
        }
        // An SVG that says how to fit is kept as it is.
        let keep = br#"<svg viewBox="0 0 1 1" preserveAspectRatio="xMidYMid"/>"#;
        assert_eq!(svg_stretched(keep), keep.to_vec());
        // What a browser cannot show is said.
        assert!(
            picture_of(&ctx, "xl/media/image3.emf", b"", "")
                .contains("表示できない形式の画像（EMF）")
        );
    }

    /// A rotated shape's reflection: mirrored about a horizontal line below the rotated shape's
    /// lowest point (an unrotated box around it), not rotated with the shape.
    #[test]
    fn rotated_reflection() {
        let parts = Parts::default();
        let (ids, images) = (Cell::new(0), RefCell::new(Images::default()));
        let ctx = ctx(&parts, HashMap::new(), &ids, &images);
        let sp = parse(
            br#"<xdr:sp xmlns:xdr="x" xmlns:a="a"><xdr:nvSpPr><xdr:cNvPr id="2" name="R"/></xdr:nvSpPr><xdr:spPr><a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:effectLst><a:reflection dist="50800" endPos="50000"/></a:effectLst></xdr:spPr></xdr:sp>"#,
        )
        .unwrap();
        let html = object_html(&ctx, sp, None, Some((100.0, 50.0)));
        // 90°: its bounding box 50 x 100pt about the same center.
        assert!(
            html.starts_with("<div class=\"refl\" style=\"position:absolute;left:25%;top:-50%;width:50%;height:200%;-webkit-box-reflect:below 4pt ")
                && html.contains("<div class=\"shape\" style=\"left:-50%;top:25%;width:200%;height:50%;transform:rotate(90deg);\">"),
            "{html}"
        );
    }

    /// Text not let out of a shape sized to it (a rounded rectangle's, both set): not cut, as
    /// Excel ignores the overflow then; without the sizing, cut.
    #[test]
    fn auto_fit_text_not_clipped() {
        let parts = Parts::default();
        let (ids, images) = (Cell::new(0), RefCell::new(Images::default()));
        let ctx = ctx(&parts, HashMap::new(), &ids, &images);
        let shape = |fit: &str| {
            format!(
                r#"<xdr:sp xmlns:xdr="x" xmlns:a="a"><xdr:nvSpPr><xdr:cNvPr id="2" name="R"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="254000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" rtlCol="0" anchor="ctr">{fit}</a:bodyPr><a:lstStyle/><a:p><a:r><a:t>Text</a:t></a:r></a:p></xdr:txBody></xdr:sp>"#
            )
        };
        let html = |fit: &str| {
            let sp = parse(shape(fit).as_bytes()).unwrap();
            object_html(&ctx, sp, None, Some((100.0, 20.0)))
        };
        let fitted = html("<a:spAutoFit/>");
        assert!(
            fitted.contains("class=\"stext\" style=") && !fitted.contains("data-clip"),
            "{fitted}"
        );
        // (Cut at the text box inside its corners less the margins: the padding.)
        let cut = html("");
        assert!(
            cut.contains(
                "class=\"stext\" data-clip=\"v\" data-clip-in=\"4.576 8.176 4.576 8.176\""
            ) && cut.contains("padding:4.576pt 8.176pt 4.576pt 8.176pt"),
            "{cut}"
        );
    }

    /// A pie's text not let out of it: laid out in the box inside the pie (the padding) and cut
    /// there (`data-clip-in`), as Excel 2021 cuts it (the lines of an oval's box).
    #[test]
    fn clipped_at_the_text_box_of_the_geometry() {
        let parts = Parts::default();
        let (ids, images) = (Cell::new(0), RefCell::new(Images::default()));
        let ctx = ctx(&parts, HashMap::new(), &ids, &images);
        let sp = parse(
            br#"<xdr:sp xmlns:xdr="x" xmlns:a="a"><xdr:nvSpPr><xdr:cNvPr id="2" name="P"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="pie"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/><a:p><a:r><a:t>Text</a:t></a:r></a:p></xdr:txBody></xdr:sp>"#,
        )
        .unwrap();
        let html = object_html(&ctx, sp, None, Some((100.0, 100.0)));
        assert!(
            html.contains("data-clip=\"v\" data-clip-in=\"14.645 14.645 14.645 14.645\"")
                && html.contains("padding:14.645pt 14.645pt 14.645pt 14.645pt"),
            "{html}"
        );
    }

    /// An oval as Excel makes it: the theme's fill and line by its style, its text in the
    /// middle.
    #[test]
    fn oval_with_text() {
        let parts = Parts::default();
        let (ids, images) = (Cell::new(0), RefCell::new(Images::default()));
        let ctx = ctx(&parts, HashMap::new(), &ids, &images);
        let sp = parse(
            br#"<xdr:sp xmlns:xdr="x" xmlns:a="a"><xdr:nvSpPr><xdr:cNvPr id="2" name="Oval 1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr><xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style><xdr:txBody><a:bodyPr anchor="ctr"/><a:p><a:pPr algn="ctr"/><a:r><a:t>OK</a:t></a:r></a:p></xdr:txBody></xdr:sp>"#,
        )
        .unwrap();
        let html = object_html(&ctx, sp, None, Some((100.0, 50.0)));
        assert!(
            html.contains("<path d=\"M0,25 A50,25")
                && html.contains("fill=\"#4472C4\"")
                && html.contains("stroke=\"#223962\""),
            "{html}"
        );
        assert!(
            html.contains("justify-content:center")
                && html.contains("color:#FFFFFF")
                && html.contains(">OK</span>"),
            "{html}"
        );
    }
}

/// The drawing objects of the sheet `ws` as the stand-in for Excel lists them in `Shapes`:
/// pictures, shapes, text boxes, lines, groups and charts with their names and the cells they
/// are anchored to (`from` / `to`: [row, column], 0-based). Controls are not listed (they come
/// with `controls_state`, and their mirrors in the drawing are left out). Read from the model
/// itself (its drawing and its VML drawing as trees, `Worksheet::drawing_tree` and `vml_tree`;
/// a chart's part from the drawing), with no part written. `theme`: the theme's colours.
pub(crate) fn model_shapes(
    ws: &umya_spreadsheet::Worksheet,
    theme: &HashMap<String, String>,
) -> Vec<serde_json::Value> {
    let mut out = Vec::new();
    if let Some(tree) = ws.drawing_tree()
        && let Some(drawing) = tree.top()
    {
        // (A chart by the id of its frame.)
        let chart = |a: Element<'_>| {
            let id = a
                .find("graphicFrame")
                .and_then(|f| f.find("cNvPr"))
                .and_then(|c| c.attr("id"))
                .and_then(|v| v.parse::<u32>().ok())?;
            let xml = ws
                .worksheet_drawing()
                .chart_xml(umya_spreadsheet::ObjectId(id))?;
            crate::patch::Chart::read(&xml).map(|c| crate::patch::chart_json(&c))
        };
        drawing_shapes(drawing, theme, &chart, &mut out);
    }
    let roots: Vec<Tree> = ws.vml_tree().into_iter().collect();
    out.extend(note_entries(&roots));
    out
}

/// The objects of a drawing (`drawing`: `xdr:wsDr`) as [`model_shapes`] lists them, added to
/// `out`. `chart`: what the stand-in is told of the chart of an anchor (`chart::model`).
fn drawing_shapes(
    drawing: Element<'_>,
    theme: &HashMap<String, String>,
    chart: &dyn Fn(Element<'_>) -> Option<serde_json::Value>,
    out: &mut Vec<serde_json::Value>,
) {
    let charted = |a: Element<'_>, mut entry: serde_json::Value| {
        if let Some(model) = chart(a) {
            entry["chart"] = model;
        }
        entry
    };
    for a in drawing.elements() {
        if a.name().ends_with("Anchor") {
            out.extend(shape_entry(a, theme).map(|e| charted(a, e)));
        } else if a.name() == "AlternateContent" {
            // The mirror of a control (in mc:Choice) is the control's: where it is, and
            // its place in the order of the objects.
            if let Some(control) = control_entry(a) {
                out.push(control);
                continue;
            }
            for x in a
                .children("Fallback")
                .flat_map(|f| f.elements().filter(|x| x.name().ends_with("Anchor")))
            {
                out.extend(shape_entry(x, theme));
            }
        }
    }
}

/// One drawing object of `model_shapes` (None for a control's mirror and an empty anchor).
fn shape_entry(a: Element<'_>, theme: &HashMap<String, String>) -> Option<serde_json::Value> {
    let obj = a
        .elements()
        .find(|c| OBJECTS.contains(&c.name()))
        .or_else(|| {
            a.find("Fallback")
                .and_then(|f| f.elements().find(|c| OBJECTS.contains(&c.name())))
        })?;
    let anchor = anchor_of(a);
    let cell = |m: Option<(u32, i64, u32, i64)>| m.map(|(c, _, r, _)| serde_json::json!([r, c]));
    let from = cell(anchor.from);
    let to = cell(anchor.to).or_else(|| from.clone());
    let mut entry = object_entry(obj, &from, &to, theme)?;
    entry["anchor"] = anchor_json(&anchor);
    entry["editAs"] = serde_json::json!(edit_as(a));
    Some(entry)
}

/// Where an object is: its anchor as the file has it (EMU), for the stand-in to place it on the
/// rows and columns as they are when the program asks (`Shape.Top`, ...).
pub(super) fn anchor_json(anchor: &Anchor) -> serde_json::Value {
    let marker =
        |m: Option<(u32, i64, u32, i64)>| m.map(|(c, co, r, ro)| serde_json::json!([c, co, r, ro]));
    let pair = |p: Option<(i64, i64)>| p.map(|(x, y)| serde_json::json!([x, y]));
    serde_json::json!({
        "from": marker(anchor.from),
        "to": marker(anchor.to),
        "ext": pair(anchor.ext),
        "pos": pair(anchor.pos),
    })
}

/// How an object goes with the cells (`Shape.Placement`): "twoCell" (moves and sizes with them),
/// "oneCell" (moves only) or "absolute" (neither), from its anchor element.
fn edit_as(a: Element<'_>) -> &'static str {
    match (a.name(), a.attr("editAs")) {
        ("oneCellAnchor", _) | (_, Some("oneCell")) => "oneCell",
        ("absoluteAnchor", _) | (_, Some("absolute")) => "absolute",
        _ => "twoCell",
    }
}

/// The mirror of a control in the drawing (`mc:Choice` of an `mc:AlternateContent`): its shape
/// id (that of its VML shape), name and anchor, as `{ kind: "control", ... }` (None when it is
/// not one).
fn control_entry(alt: Element<'_>) -> Option<serde_json::Value> {
    let a = alt
        .children("Choice")
        .flat_map(|c| c.elements())
        .find(|x| x.name().ends_with("Anchor") && x.find("compatExt").is_some())?;
    let pr = a.find("cNvPr");
    Some(serde_json::json!({
        "kind": "control",
        "id": pr.and_then(|c| c.attr("id")).and_then(|v| v.parse::<u32>().ok()).unwrap_or(0),
        "name": pr.and_then(|c| c.attr("name")).unwrap_or(""),
        "anchor": anchor_json(&anchor_of(a)),
        "editAs": edit_as(a),
    }))
}

/// The notes of a sheet in its VML drawings, as `{ kind: "note", row, col, id, anchor }` (0-based
/// cell; the shape id, 1030 of `_x0000_s1030`, whose number in its block of 1024 Excel names its box
/// with: "Comment 6"; the box's anchor in EMU), and `{ kind: "vml", max }`: the largest shape id
/// of the drawings (a new note takes the next one).
pub(crate) fn note_entries(roots: &[Tree]) -> Vec<serde_json::Value> {
    let mut out = Vec::new();
    let mut max = 0u32;
    for root in roots.iter().filter_map(Tree::top) {
        for sh in root.find_all("shape") {
            let Some(id) = sh
                .attr("spid")
                .or_else(|| sh.attr("id"))
                .and_then(umya_spreadsheet::drawingml::controls::spid_number)
            else {
                continue;
            };
            max = max.max(id.0);
            let Some(data) = sh
                .child("ClientData")
                .filter(|d| d.attr("ObjectType") == Some("Note"))
            else {
                continue;
            };
            let num = |k: &str| {
                data.child(k)
                    .and_then(|c| c.all_text().trim().parse::<u32>().ok())
            };
            let (Some(row), Some(col)) = (num("Row"), num("Column")) else {
                continue;
            };
            // `x:Anchor`: the left column and its offset, the top row, the right column, the
            // bottom row, with offsets in pixels.
            let anchor = data.child("Anchor").and_then(|a| {
                let n: Vec<i64> = a
                    .all_text()
                    .split(',')
                    .filter_map(|v| v.trim().parse().ok())
                    .collect();
                (n.len() == 8).then(|| {
                    let px = |v: i64| v * 9525;
                    serde_json::json!({
                        "from": [n[0], px(n[1]), n[2], px(n[3])],
                        "to": [n[4], px(n[5]), n[6], px(n[7])],
                    })
                })
            });
            out.push(serde_json::json!({ "kind": "note", "row": row, "col": col, "id": id.0, "anchor": anchor }));
        }
    }
    out.push(serde_json::json!({ "kind": "vml", "max": max }));
    out
}

/// The line (outline) of a drawing object as the stand-in's `Shape.Line` gives it: whether it is
/// drawn, its dash (`prstDash`: "solid", "dash", "sysDot", ...), its color when the file gives one
/// as RGB ("#RRGGBB", else null: a theme or style color), its weight (points) and its ends
/// (`headEnd` / `tailEnd`: "none", "triangle", "arrow", ...). What `a:ln` does not say is its
/// style's (`lnRef`): drawn and solid when the style has a line, of the theme's color, and of the
/// width Excel gives the style's line (0.5 pt for the first, 1 for the second, 1.5 for the third).
fn line_entry(obj: Element<'_>, theme: &HashMap<String, String>) -> serde_json::Value {
    let ln = obj.child("spPr").and_then(|p| p.child("ln"));
    let styled = obj
        .child("style")
        .and_then(|s| s.child("lnRef"))
        .and_then(|r| r.attr("idx"))
        .is_some_and(|i| i != "0");
    let visible = match ln {
        Some(l) if l.child("noFill").is_some() => false,
        Some(l) if l.child("solidFill").is_some() || l.child("gradFill").is_some() => true,
        _ => styled || (obj.name() == "cxnSp" && ln.is_some()),
    };
    let style = style_ref(obj, "lnRef", theme);
    let color = fill_color(ln, theme)
        .map(|(c, _)| c)
        .or_else(|| style.as_ref().map(|(c, _)| c.clone()))
        .filter(|c| c.starts_with('#'))
        .map(|c| c.to_ascii_uppercase());
    let weight = ln
        .and_then(|l| l.attr("w"))
        .and_then(|v| v.parse::<f64>().ok())
        .map(|v| (v / EMU_PT * 100.0).round() / 100.0)
        .unwrap_or(match style.as_ref().map(|(_, i)| *i) {
            Some(1) => 0.5,
            Some(3) => 1.5,
            Some(_) => 1.0,
            None => 0.75,
        });
    let end = |k: &str| {
        ln.and_then(|l| l.child(k))
            .and_then(|e| e.attr("type"))
            .unwrap_or("none")
            .to_string()
    };
    serde_json::json!({
        "visible": visible,
        "dash": ln
            .and_then(|l| l.child("prstDash"))
            .and_then(|d| d.attr("val"))
            .unwrap_or("solid"),
        "color": color,
        "weight": weight,
        "head": end("headEnd"),
        "tail": end("tailEnd"),
    })
}

/// Where the object `child` of the group `group` is in the group's box, as parts of its width
/// and height: left, top, width, height (from their transforms; None without them).
fn part_of_group(group: Element<'_>, child: Element<'_>) -> Option<[f64; 4]> {
    let g = xfrm(group)?;
    let c = xfrm(child)?;
    let (cw, ch) = if g.ch_ext.0 > 0.0 && g.ch_ext.1 > 0.0 {
        g.ch_ext
    } else {
        g.ext
    };
    if cw <= 0.0 || ch <= 0.0 {
        return None;
    }
    let (ox, oy) = if g.ch_ext.0 > 0.0 { g.ch_off } else { g.off };
    Some([
        (c.off.0 - ox) / cw,
        (c.off.1 - oy) / ch,
        c.ext.0 / cw,
        c.ext.1 / ch,
    ])
}

/// A drawing object (`sp`, `pic`, `grpSp`, ...) anchored at `from` / `to`; the objects of a group
/// are its `items` (on the group's cells).
fn object_entry(
    obj: Element<'_>,
    from: &Option<serde_json::Value>,
    to: &Option<serde_json::Value>,
    theme: &HashMap<String, String>,
) -> Option<serde_json::Value> {
    let nv = obj.elements().find(|c| c.name().starts_with("nv"));
    let pr = nv.and_then(|c| c.child("cNvPr"));
    if pr.and_then(|c| c.find("compatExt")).is_some() {
        return None;
    }
    let text_box = nv
        .and_then(|c| c.child("cNvSpPr"))
        .is_some_and(|c| c.flag("txBox", false));
    let kind = match obj.name() {
        "pic" => "picture",
        "grpSp" => "group",
        "cxnSp" => "line",
        "graphicFrame" => "chart",
        _ if text_box => "textbox",
        _ => "shape",
    };
    let fill_picture = obj
        .child("spPr")
        .is_some_and(|s| s.child("blipFill").is_some());
    let items: Vec<serde_json::Value> = if obj.name() == "grpSp" {
        obj.elements()
            .filter(|c| OBJECTS.contains(&c.name()))
            .filter_map(|c| {
                let mut e = object_entry(c, from, to, theme)?;
                if let Some(p) = part_of_group(obj, c) {
                    e["part"] = serde_json::json!(p);
                }
                Some(e)
            })
            .collect()
    } else {
        Vec::new()
    };
    let props = obj.child("spPr").or_else(|| obj.child("grpSpPr"));
    let flip = |k: &str| {
        props
            .and_then(|p| p.child("xfrm"))
            .is_some_and(|x| x.flag(k, false))
    };
    let name = pr.and_then(|c| c.attr("name")).unwrap_or("");
    let id = pr
        .and_then(|c| c.attr("id"))
        .and_then(|v| v.parse::<u32>().ok())
        .unwrap_or(0);
    let prst = props
        .and_then(|p| p.child("prstGeom"))
        .and_then(|g| g.attr("prst"))
        .unwrap_or("");
    Some(serde_json::json!({
        "name": name,
        // As Excel's VBA reads it: "Rectangle 1" for Excel's "正方形/長方形 1".
        "vbaName": super::default_names::vba_name(obj.name(), prst, text_box, id, name),
        "id": id,
        "kind": kind,
        "fillPicture": fill_picture,
        "line": line_entry(obj, theme),
        // The preset geometry ("rect", "line", "straightConnector1", "borderCallout2", ...): Excel
        // tells a callout and a line from other shapes by it (`Shape.Type`).
        "geom": prst,
        "flipH": flip("flipH"),
        "flipV": flip("flipV"),
        "autoShapeType": super::default_names::auto_shape_type(prst),
        // Degrees clockwise (`Shape.Rotation`).
        "rot": xfrm(obj).map_or(0.0, |x| x.rot),
        "hidden": pr.is_some_and(|c| c.flag("hidden", false)),
        "macro": obj.attr("macro").unwrap_or("").trim_start_matches("[0]!"),
        "text": if obj.name() == "sp" { shape_text(obj) } else { String::new() },
        // `TextFrame.HorizontalOverflow` / `VerticalOverflow` and `AutoSize` (of a shape's text).
        "overflow": if obj.name() == "sp" { let (h, v) = overflow_of(obj.child("txBody")); serde_json::json!([h, v]) } else { serde_json::Value::Null },
        "autoSize": obj.child("txBody").and_then(|t| t.child("bodyPr")).is_some_and(|b| b.child("spAutoFit").is_some()),
        // What sizes the shape to its text (`TextFrame2.AutoSize`): its text box and font.
        "textBox": if obj.name() == "sp" { fit_box_of(obj) } else { serde_json::Value::Null },
        "from": from,
        "to": to,
        "items": items,
    }))
}

#[cfg(test)]
mod shape_tests {
    use super::*;
    use crate::view::xml::parse;

    #[test]
    fn a_group_lists_its_pictures() {
        let xml = r#"<xdr:twoCellAnchor xmlns:xdr="x" xmlns:a="a"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="グループ 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="図 2"/><xdr:cNvPicPr/></xdr:nvPicPr></xdr:pic><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="四角形 3"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:blipFill/></xdr:spPr></xdr:sp></xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>"#;
        let node = parse(xml.as_bytes()).unwrap();
        let g = shape_entry(node, &HashMap::new()).unwrap();
        assert_eq!(g["kind"], "group");
        assert_eq!(g["from"], serde_json::json!([4, 1]));
        assert_eq!(g["to"], serde_json::json!([9, 3]));
        let items = g["items"].as_array().unwrap();
        assert_eq!(items[0]["kind"], "picture");
        assert_eq!(items[1]["fillPicture"], true);
        assert_eq!(items[1]["from"], serde_json::json!([4, 1]));
    }

    #[test]
    fn shapes_have_their_lines_and_flips() {
        let xml = r#"<xdr:twoCellAnchor xmlns:xdr="x" xmlns:a="a"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="2" name="直線矢印コネクタ 1"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm flipH="1"><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:ln w="28575"><a:solidFill><a:srgbClr val="ff0000"/></a:solidFill><a:prstDash val="dash"/><a:tailEnd type="triangle"/></a:ln></xdr:spPr><xdr:style><a:lnRef idx="1"/></xdr:style></xdr:cxnSp><xdr:clientData/></xdr:twoCellAnchor>"#;
        let e = shape_entry(parse(xml.as_bytes()).unwrap(), &HashMap::new()).unwrap();
        assert_eq!(
            e["line"],
            serde_json::json!({ "visible": true, "dash": "dash", "color": "#FF0000", "weight": 2.25, "head": "none", "tail": "triangle" })
        );
        assert_eq!(e["flipH"], true);
        assert_eq!(e["flipV"], false);
        // A rectangle with its style's line only: drawn, solid; a text box with noFill: not drawn.
        let styled = r#"<xdr:oneCellAnchor xmlns:xdr="x" xmlns:a="a"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="10" cy="10"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="四角形 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:style><a:lnRef idx="2"/></xdr:style></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>"#;
        let e = shape_entry(parse(styled.as_bytes()).unwrap(), &HashMap::new()).unwrap();
        assert_eq!(e["line"]["visible"], true);
        assert_eq!(e["line"]["dash"], "solid");
        assert_eq!(e["line"]["color"], serde_json::Value::Null);
        let none = r#"<xdr:oneCellAnchor xmlns:xdr="x" xmlns:a="a"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="10" cy="10"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="テキスト ボックス 2"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:ln><a:noFill/></a:ln></xdr:spPr></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>"#;
        let e = shape_entry(parse(none.as_bytes()).unwrap(), &HashMap::new()).unwrap();
        assert_eq!(e["line"]["visible"], false);
    }

    #[test]
    fn shapes_have_their_anchors_and_places_in_a_group() {
        let xml = r#"<xdr:oneCellAnchor xmlns:xdr="x" xmlns:a="a"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="254000" cy="127000"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="グループ 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="127000"/><a:chOff x="100" y="200"/><a:chExt cx="1000" cy="2000"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="四角形 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="600" y="200"/><a:ext cx="500" cy="1000"/></a:xfrm></xdr:spPr></xdr:sp></xdr:grpSp><xdr:clientData/></xdr:oneCellAnchor>"#;
        let g = shape_entry(parse(xml.as_bytes()).unwrap(), &HashMap::new()).unwrap();
        assert_eq!(
            g["anchor"],
            serde_json::json!({ "from": [2, 12700, 3, 0], "to": null, "ext": [254000, 127000], "pos": null })
        );
        // The right half of the group's box, its top half.
        assert_eq!(
            g["items"][0]["part"],
            serde_json::json!([0.5, 0.0, 0.5, 0.5])
        );
    }
}
