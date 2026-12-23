//! A sheet as people see it in Excel, for the grid of `ras book view` and the editor: what the
//! cells show, with their main formats (font, fill, borders, alignment), the sizes of the rows
//! and columns, merged cells and the filter.
//!
//! How Excel's formats become CSS (theme colors, the kinds of border lines, column widths in
//! pixels, the alignment of values without one) follows xljs's printing of sheets
//! (`src/api/xlsx_print.rs` there), without its pages: this is the screen, not the paper.
//! The objects of the sheet's drawing (shapes, pictures, charts, controls) are drawn over the
//! cells (`crate::view::drawing`). Of the conditional formats, color scales and data bars are
//! drawn (`super::cond`); table styles are not.

use std::collections::HashMap;

use serde_json::{Value as Json, json};
use umya_spreadsheet::EnumTrait;
use umya_spreadsheet::Style;
use umya_spreadsheet::drawingml::anchor::Anchor;

use super::*;

/// The cells of a sheet by their row and column: looked up for every cell drawn, with a hash
/// that is a few instructions (the standard one is made to stand untrusted keys).
type AtMap<V> = HashMap<(u32, u32), V, std::hash::BuildHasherDefault<AtHasher>>;

#[derive(Default)]
struct AtHasher(u64);

impl std::hash::Hasher for AtHasher {
    fn write(&mut self, bytes: &[u8]) {
        for b in bytes {
            self.write_u32(u32::from(*b));
        }
    }

    fn write_u32(&mut self, n: u32) {
        self.0 = (self.0.rotate_left(5) ^ u64::from(n)).wrapping_mul(0x517c_c1b7_2722_0a95);
    }

    fn finish(&self) -> u64 {
        self.0
    }
}

/// The rows and columns of a sheet drawn at most.
pub const VIEW_ROWS: u32 = 500;
pub const VIEW_COLS: u32 = 100;
/// Those of RAS on web, where a workbook is used as in Excel (the grid draws them as far as
/// they are seen).
pub const WEB_ROWS: u32 = 100_000;
pub const WEB_COLS: u32 = 1_000;

/// Points in a pixel at 100% (96 pixels to the inch).
const PT_PX: f64 = 0.75;

/// A box of pixels in points (`[left, top, width, height]`), to a ten-thousandth of a point
/// (Excel gives them as `Single`).
fn points(x: f64, y: f64, x2: f64, y2: f64) -> [f64; 4] {
    let pt = |v: f64| (v * PT_PX * 10000.0).round() / 10000.0;
    [pt(x), pt(y), pt(x2 - x), pt(y2 - y)]
}

pub(crate) fn css_color(
    c: &umya_spreadsheet::Color,
    theme: &umya_spreadsheet::drawing::Theme,
) -> Option<String> {
    if c.automatic() {
        return None;
    }
    let s = c.argb_with_theme(theme);
    if s.is_empty() || s == "00000000" || s.len() < 6 || !s.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    Some(format!("#{}", &s[s.len() - 6..]))
}

/// A font-family list for an Excel font name (Japanese names also by their English names).
fn font_family(name: &str) -> String {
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
        "BIZ UDゴシック" => "BIZ UDGothic",
        "BIZ UDPゴシック" => "BIZ UDPGothic",
        "BIZ UD明朝 Medium" => "BIZ UDMincho Medium",
        "BIZ UDP明朝 Medium" => "BIZ UDPMincho Medium",
        _ => "",
    };
    let quote = |s: &str| format!("'{}'", s.replace(['\'', '\\', ';', '"'], ""));
    let mut out = quote(name);
    if !alias.is_empty() {
        out.push(',');
        out.push_str(&quote(alias));
    }
    // Aptos, Office's font since 2023, comes from the cloud with Office: a browser does not
    // have it. Segoe UI is as wide (Yu Gothic's letters are wider, and its `\` is a `¥`).
    if name.starts_with("Aptos") {
        out.push_str(",Corbel,Calibri");
    }
    out.push_str(if name.contains("明朝") || name.contains("Mincho") {
        ",'Yu Mincho',serif"
    } else {
        ",'Yu Gothic',Meiryo,sans-serif"
    });
    out
}

/// A border line as CSS: (width px, style).
fn line_css(style: &str) -> Option<(u32, &'static str)> {
    Some(match style {
        "thin" => (1, "solid"),
        "hair" | "dotted" => (1, "dotted"),
        "dashed" | "dashDot" | "dashDotDot" => (1, "dashed"),
        "medium" => (2, "solid"),
        "mediumDashed" | "mediumDashDot" | "slantDashDot" | "mediumDashDotDot" => (2, "dashed"),
        "thick" => (3, "solid"),
        "double" => (3, "double"),
        _ => return None,
    })
}

fn n(v: f64) -> String {
    let s = format!("{v:.2}");
    s.trim_end_matches('0').trim_end_matches('.').to_string()
}

/// The CSS of a cell's formats. `kind`: what its value is (the alignment without one follows it).
/// The tile of a pattern fill, a row of pixels per string ('1': the pattern's color).
fn pattern_tile(t: &str) -> Option<&'static [&'static str]> {
    Some(match t {
        "gray0625" => &["10000000", "00000000", "00001000", "00000000"],
        "gray125" => &["1000", "0000", "0010", "0000"],
        "lightGray" => &["1000", "0010"],
        "mediumGray" => &["10", "01"],
        "darkGray" => &["0111", "1101"],
        "darkHorizontal" => &["1", "1", "0", "0"],
        "darkVertical" => &["1100"],
        "darkDown" => &["1100", "0110", "0011", "1001"],
        "darkUp" => &["0011", "0110", "1100", "1001"],
        "darkGrid" => &["1100", "1100", "0011", "0011"],
        "darkTrellis" => &["1100", "1111", "0011", "1111"],
        "lightHorizontal" => &["1", "0", "0", "0"],
        "lightVertical" => &["1000"],
        "lightDown" => &["1000", "0100", "0010", "0001"],
        "lightUp" => &["0001", "0010", "0100", "1000"],
        "lightGrid" => &["1111", "1000", "1000", "1000"],
        "lightTrellis" => &["1001", "0110", "0110", "1001"],
        _ => return None,
    })
}

/// A pattern's tile as a layer of `background` (without the color): as many screen pixels at any
/// zoom (the grid sets `--pz` to 1 over its zoom), and from one origin for all the cells (the grid
/// sets `--px` and `--py`), so that the pattern runs on from a cell to the next, as Excel draws it.
/// (The tile 8 by 8 pixels, repeated as many times as it takes: the browser draws a smaller one
/// wrongly over a large area, the columns of a 2 by 2 tile as stripes.)
fn pattern_layer(tile: &[&str], color: &str) -> String {
    format!(
        "{} var(--px, 0px) var(--py, 0px)/calc(8px * var(--pz, 1)) calc(8px * var(--pz, 1)) repeat",
        pattern_image(tile, color)
    )
}

/// A pattern's tile as a CSS image in `color` (#RRGGBB), 8 by 8 pixels.
fn pattern_image(tile: &[&str], color: &str) -> String {
    let (w, h) = (8, 8);
    let mut d = String::new();
    for y in 0..h {
        let row = tile[y % tile.len()].as_bytes();
        for x in (0..w).filter(|x| row[x % row.len()] == b'1') {
            d.push_str(&format!("M{x} {y}h1v1h-1z"));
        }
    }
    format!(
        "url(\"data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' width='{w}' height='{h}' shape-rendering='crispEdges'><path fill='{}' d='{d}'/></svg>\")",
        color.replace('#', "%23")
    )
}

/// A border side as CSS (`side`: top, right, bottom, left), with Excel's kind of line in
/// `--xl-{side}` (the grid draws it from that: its dashes, and which of two lines on one edge
/// shows).
fn side_css(side: &str, style: &str, color: Option<String>) -> String {
    match line_css(style) {
        Some((w, line)) => format!(
            "border-{side}:{w}px {line} {};--xl-{side}:{style};",
            color.unwrap_or_else(|| "#000".into())
        ),
        None => String::new(),
    }
}

/// What a table's style gives a cell, as CSS put before the cell's own (which wins).
fn table_css(t: &super::tables::Overlay, theme: &umya_spreadsheet::drawing::Theme) -> String {
    let mut css = String::new();
    if let Some(c) = t.fill.as_ref().and_then(|c| css_color(c, theme)) {
        css.push_str(&format!(
            "background:{c};box-shadow:-1px 0 {c},0 -1px {c},-1px -1px {c};"
        ));
    }
    if t.bold == Some(true) {
        css.push_str("font-weight:bold;");
    }
    if t.italic == Some(true) {
        css.push_str("font-style:italic;");
    }
    if let Some(c) = t.color.as_ref().and_then(|c| css_color(c, theme)) {
        css.push_str(&format!("color:{c};"));
    }
    for (i, name) in ["top", "right", "bottom", "left"].into_iter().enumerate() {
        if let Some(s) = &t.sides[i] {
            css.push_str(&side_css(
                name,
                &s.style,
                s.color.as_ref().and_then(|c| css_color(c, theme)),
            ));
        }
    }
    css
}

/// What the conditional formats give a cell, as CSS put after the cell's own (which they
/// change).
fn cond_css(fx: &super::cond::CondFx, own: &Style) -> String {
    let mut css = String::new();
    if let Some(c) = &fx.fill {
        css.push_str(&format!(
            "background:{c};box-shadow:-1px 0 {c},0 -1px {c},-1px -1px {c};--fill:none;"
        ));
    } else if let Some((t, fg, bg)) = &fx.pattern
        && let Some(tile) = pattern_tile(t)
    {
        // As a cell's pattern: in its color (black) over its color under it (white).
        let fg = fg.clone().unwrap_or_else(|| "#000000".into());
        let bg = bg.clone().unwrap_or_else(|| "#FFFFFF".into());
        css.push_str(&format!(
            "background:{bg};box-shadow:none;--fill:{} {bg};",
            pattern_layer(tile, &fg)
        ));
    }
    if let Some(c) = &fx.color {
        css.push_str(&format!("color:{c};"));
    }
    if let Some(b) = fx.bold {
        css.push_str(if b {
            "font-weight:bold;"
        } else {
            "font-weight:normal;"
        });
    }
    if let Some(i) = fx.italic {
        css.push_str(if i {
            "font-style:italic;"
        } else {
            "font-style:normal;"
        });
    }
    if fx.underline.is_some() || fx.strike.is_some() {
        let f = own.font();
        let underline = fx.underline.unwrap_or_else(|| {
            f.is_some_and(|f| {
                let u = f.font_underline().val().value_string();
                !u.is_empty() && u != "none"
            })
        });
        let strike = fx
            .strike
            .unwrap_or_else(|| f.is_some_and(|f| f.strikethrough()));
        let mut deco = Vec::new();
        if underline {
            deco.push("underline");
        }
        if strike {
            deco.push("line-through");
        }
        css.push_str(&format!(
            "text-decoration:{};",
            if deco.is_empty() {
                "none".to_string()
            } else {
                deco.join(" ")
            }
        ));
    }
    for (i, name) in ["left", "right", "top", "bottom"].into_iter().enumerate() {
        if let Some(l) = &fx.sides[i] {
            css.push_str(&side_css(name, &l.style, l.color.clone()));
        }
    }
    css
}

/// A diagonal line of a cell as a CSS image stretched over it (`down`: ＼, else ／).
fn diagonal_image(down: bool, width: u32, color: &str) -> String {
    let d = if down { "M0 0L1 1" } else { "M0 1L1 0" };
    format!(
        "url(\"data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 1 1' preserveAspectRatio='none'><path d='{d}' stroke='{}' stroke-width='{width}' vector-effect='non-scaling-stroke'/></svg>\")",
        color.replace('#', "%23")
    )
}

fn style_css(st: &Style, theme: &umya_spreadsheet::drawing::Theme, kind: &str) -> String {
    let mut css = String::new();
    // The pattern of the fill (its image), drawn under the diagonal lines.
    let mut pattern = None;
    if let Some(pf) = st.fill().and_then(|f| f.pattern_fill()) {
        let t = pf.pattern_type().value_string();
        if !(t == "none" || t.is_empty()) {
            let fg = pf.foreground_color().and_then(|c| css_color(c, theme));
            if t == "solid" {
                if let Some(c) = fg {
                    // Over the gridlines around it too, as Excel fills cells.
                    css.push_str(&format!(
                        "background:{c};box-shadow:-1px 0 {c},0 -1px {c},-1px -1px {c};"
                    ));
                }
            } else if let Some(tile) = pattern_tile(t) {
                // The pattern in its color (black without one) over the cell's color (white).
                let fg = fg.unwrap_or_else(|| "#000000".into());
                let bg = pf
                    .background_color()
                    .and_then(|c| css_color(c, theme))
                    .unwrap_or_else(|| "#FFFFFF".into());
                // (The grid draws `--fill` 1px over the cells above and left, over the gridlines
                // there as Excel does: the cell's own color only would part two cells' patterns.)
                css.push_str(&format!("background:{bg};"));
                pattern = Some(format!("{} {bg}", pattern_layer(tile, &fg)));
            }
        }
    }
    if let Some(f) = st.font() {
        if !f.name().is_empty() {
            css.push_str(&format!("font-family:{};", font_family(f.name())));
        }
        // (Always: the grid's own font is the workbook's, of any size.)
        if f.size() > 0.0 {
            css.push_str(&format!("font-size:{}pt;", n(f.size())));
        }
        if f.bold() {
            css.push_str("font-weight:bold;");
        }
        if f.italic() {
            css.push_str("font-style:italic;");
        }
        let underline = f.font_underline().val().value_string().to_string();
        let mut deco = Vec::new();
        if !underline.is_empty() && underline != "none" {
            deco.push("underline");
        }
        if f.strikethrough() {
            deco.push("line-through");
        }
        if !deco.is_empty() {
            css.push_str(&format!("text-decoration:{};", deco.join(" ")));
        }
        if let Some(c) = css_color(f.color(), theme).filter(|c| c != "#000000") {
            css.push_str(&format!("color:{c};"));
        }
    }
    if let Some(b) = st.borders() {
        for (side, bd) in [
            ("top", b.top()),
            ("right", b.right()),
            ("bottom", b.bottom()),
            ("left", b.left()),
        ] {
            let color = bd.color().as_ref().and_then(|c| css_color(c, theme));
            css.push_str(&side_css(side, bd.border_style(), color));
        }
        // The diagonals (＼ and ／, one line for both), stretched over the cell.
        let d = b.diagonal();
        if let Some((w, _)) = line_css(d.border_style()) {
            let color = d
                .color()
                .as_ref()
                .and_then(|c| css_color(c, theme))
                .unwrap_or_else(|| "#000".into());
            let images: Vec<String> = [(b.diagonal_down(), true), (b.diagonal_up(), false)]
                .into_iter()
                .filter(|(on, _)| *on)
                .map(|(_, down)| diagonal_image(down, w, &color))
                .collect();
            if !images.is_empty() {
                if let Some(fill) = &mut pattern {
                    // Over the pattern, in the box drawn 1px larger than the cell.
                    let lines: Vec<String> = images
                        .iter()
                        .map(|i| format!("{i} 1px 1px/calc(100% - 1px) calc(100% - 1px) no-repeat"))
                        .collect();
                    *fill = format!("{},{fill}", lines.join(","));
                } else {
                    let n = images.len();
                    css.push_str(&format!(
                        "background-image:{};background-size:{};background-repeat:{};",
                        images.join(","),
                        vec!["100% 100%"; n].join(","),
                        vec!["no-repeat"; n].join(",")
                    ));
                }
            }
        }
    }
    if let Some(fill) = pattern {
        css.push_str(&format!("--fill:{fill};"));
    }
    let (mut h, mut v, mut wrap, mut indent) = (String::new(), String::new(), false, 0);
    let (mut rotation, mut shrink) = (0, false);
    if let Some(a) = st.alignment() {
        h = a.horizontal().value_string().to_string();
        v = a.vertical().value_string().to_string();
        wrap = a.wrap_text();
        indent = a.indent();
        rotation = a.text_rotation();
        shrink = a.shrink_to_fit();
    }
    let align = match h.as_str() {
        "center" | "centerContinuous" => "center",
        "right" => "right",
        "left" | "fill" | "justify" | "distributed" => "left",
        // Without one: numbers and dates to the right, booleans and errors in the middle.
        _ => match kind {
            "number" | "date" => "right",
            "boolean" | "error" => "center",
            _ => "left",
        },
    };
    if align != "left" {
        css.push_str(&format!("text-align:{align};"));
    }
    match v.as_str() {
        "top" => css.push_str("vertical-align:top;"),
        "center" | "justify" | "distributed" => css.push_str("vertical-align:middle;"),
        _ => {}
    }
    if wrap {
        css.push_str("white-space:pre-wrap;overflow-wrap:anywhere;");
    } else if shrink {
        // The page makes the font smaller until the text fits.
        css.push_str("--shrink:1;");
    }
    // Text at an angle: 1-90 degrees up, 91-180 down (as 1-90), 255 stacked letters.
    match rotation {
        255 => css.push_str("writing-mode:vertical-rl;text-orientation:upright;"),
        1..=90 => css.push_str(&format!("--rot:{rotation};")),
        91..=180 => css.push_str(&format!("--rot:{};", 90_i64 - i64::from(rotation))),
        _ => {}
    }
    if indent > 0 {
        css.push_str(&format!(
            "padding-{}:{}px;",
            if align == "right" { "right" } else { "left" },
            3 + indent * 9
        ));
    }
    // Not locked (セルのロック off): a protected sheet lets it be changed.
    if st.protection().is_some_and(|p| !super::format::locked(p)) {
        css.push_str("--unlocked:1;");
    }
    css
}

/// A cell's own formats as "セルの書式設定" (the page's pane) shows them: what the CSS says only
/// roughly (the kind of each border line, a pattern, the alignment, the protection), and only
/// what differs from a cell without formats.
fn style_json(st: &Style, theme: &umya_spreadsheet::drawing::Theme) -> Json {
    let mut j = serde_json::Map::new();
    let mut put = |k: &str, v: Json| {
        j.insert(k.into(), v);
    };
    if let Some(f) = st.font() {
        if !f.name().is_empty() {
            put("font", json!(f.name()));
        }
        if f.size() > 0.0 {
            put("size", json!(f.size()));
        }
        if f.bold() {
            put("b", json!(true));
        }
        if f.italic() {
            put("i", json!(true));
        }
        let u = f.font_underline().val().value_string();
        if !u.is_empty() && u != "none" {
            put("u", json!(u));
        }
        if f.strikethrough() {
            put("st", json!(true));
        }
        use umya_spreadsheet::VerticalAlignmentRunValues as R;
        match f.vertical_text_alignment().val() {
            R::Superscript => put("va", json!("superscript")),
            R::Subscript => put("va", json!("subscript")),
            _ => {}
        }
        if let Some(c) = css_color(f.color(), theme) {
            put("color", json!(c));
        }
    }
    if let Some(p) = st.fill().and_then(|f| f.pattern_fill()) {
        let t = p.pattern_type().value_string();
        if !(t == "none" || t.is_empty()) {
            put(
                "fill",
                json!({
                    "pattern": t,
                    "fg": p.foreground_color().and_then(|c| css_color(c, theme)),
                    "bg": p.background_color().and_then(|c| css_color(c, theme)),
                }),
            );
        }
    }
    if let Some(b) = st.borders() {
        let line = |bd: &umya_spreadsheet::Border| {
            let s = bd.border_style();
            (!s.is_empty() && s != "none").then(
                || json!({ "s": s, "c": bd.color().as_ref().and_then(|c| css_color(c, theme)) }),
            )
        };
        let mut sides = serde_json::Map::new();
        for (k, bd) in [
            ("left", b.left()),
            ("right", b.right()),
            ("top", b.top()),
            ("bottom", b.bottom()),
        ] {
            if let Some(l) = line(bd) {
                sides.insert(k.into(), l);
            }
        }
        if let Some(l) = line(b.diagonal()) {
            if b.diagonal_down() {
                sides.insert("diagDown".into(), l.clone());
            }
            if b.diagonal_up() {
                sides.insert("diagUp".into(), l);
            }
        }
        if !sides.is_empty() {
            put("borders", Json::Object(sides));
        }
    }
    if let Some(a) = st.alignment() {
        let h = a.horizontal().value_string();
        if !h.is_empty() && h != "general" {
            put("h", json!(h));
        }
        let v = a.vertical().value_string();
        if !v.is_empty() {
            put("v", json!(v));
        }
        if a.wrap_text() {
            put("wrap", json!(true));
        }
        if a.shrink_to_fit() {
            put("shrink", json!(true));
        }
        if a.indent() > 0 {
            put("indent", json!(a.indent()));
        }
        if a.text_rotation() > 0 {
            put("rot", json!(a.text_rotation()));
        }
        if a.reading_order() > 0 {
            put("ro", json!(a.reading_order()));
        }
    }
    if let Some(p) = st.protection() {
        if !super::format::locked(p) {
            put("unlocked", json!(true));
        }
        if p.clone().hidden() {
            put("hidden", json!(true));
        }
    }
    Json::Object(j)
}

/// A sheet with cells over this many places (its rows by its columns, of the cells it stores)
/// is drawn in part at first ([`Book::first_rows`]).
const PART_FROM: u64 = 30_000;
/// The rows of a sheet drawn in part at first, at a zoom of 100% ([`Book::first_rows`]): more
/// than a tall window shows.
const FIRST_ROWS: u32 = 120;

/// What the grid draws the objects of a sheet with (as the workbook's model has them): what the
/// page shares among its sheets (the ids of SVG markers, the pictures).
pub struct Drawing<'a> {
    pub ids: &'a std::cell::Cell<usize>,
    pub images: &'a std::cell::RefCell<crate::view::drawing::Images>,
    /// The state of the controls, by sheet name, as the stand-in for Excel has them (the run
    /// mode of the editor's panel): drawn in place of what the file holds.
    pub controls: Option<&'a Json>,
    /// Only the cells of these rows (first and last, in their order) are drawn, the sheet's
    /// other cells left out of `cells` (all else of it is drawn): those shown first of a large
    /// sheet, the others given later in part ([`Book::first_rows`]). None: all of them.
    pub rows: Option<&'a [(u32, u32)]>,
}

/// The sizes of a sheet's columns and rows in pixels, as Excel shows them at 100%: those of
/// umya-spreadsheet's (`drawingml::sizes::Sizes`), and which rows the grid fits itself.
#[derive(Clone, PartialEq)]
pub(crate) struct Sizes {
    sizes: umya_spreadsheet::drawingml::sizes::Sizes,
    /// The rows (1-based) shown as high as the file says (`Row::height_given`); the others Excel
    /// fits to their fonts when it opens the file. And those given it by hand (customHeight).
    fixed: std::collections::HashSet<u32>,
    custom: Vec<u32>,
}

impl Sizes {
    /// The sizes of the sheet `ws` of a workbook whose fonts are `fonts`.
    pub(crate) fn of(
        ws: &umya_spreadsheet::Worksheet,
        fonts: &umya_spreadsheet::metrics::ShownFonts,
    ) -> Sizes {
        let mut fixed = std::collections::HashSet::new();
        let mut custom = Vec::new();
        for r in ws.row_dimensions() {
            if r.height_given() {
                fixed.insert(r.row_num());
            }
            if r.custom_height() && r.row_num() > 0 {
                custom.push(r.row_num() - 1);
            }
        }
        custom.sort();
        Sizes {
            sizes: umya_spreadsheet::drawingml::sizes::Sizes::of(ws, fonts),
            fixed,
            custom,
        }
    }

    /// The sizes as the edits of the drawing (umya-spreadsheet's) take them.
    pub(crate) fn to_drawing(&self) -> umya_spreadsheet::drawingml::sizes::Sizes {
        self.sizes.clone()
    }

    /// The width of the column `c` (0-based).
    pub(crate) fn w(&self, c: u32) -> f64 {
        self.sizes.w(c)
    }

    /// The height of a row the sheet gives none (pixels at 100%).
    pub(crate) fn default_h(&self) -> f64 {
        self.sizes.default_h()
    }

    pub(crate) fn h(&self, r: u32) -> f64 {
        self.sizes.h(r)
    }

    /// The rows (0-based) not of the default height, with theirs (pixels).
    pub(crate) fn heights(&self) -> &std::collections::BTreeMap<u32, f64> {
        self.sizes.heights()
    }

    /// The left of the column `c`: the widths before it.
    pub(crate) fn x(&self, c: u32) -> f64 {
        self.sizes.x(c)
    }

    pub(crate) fn y(&self, r: u32) -> f64 {
        self.sizes.y(r)
    }

    /// The box of an anchor in pixels: (left, top, right, bottom).
    fn anchor(&self, an: &Anchor) -> Option<(f64, f64, f64, f64)> {
        self.sizes.anchor_box(an)
    }

    /// Where a point (pixels) is as a drawing's anchor has it: the column, the offset in it,
    /// the row, the offset in it (pixels). On a line between two cells, the later cell.
    pub(crate) fn marker(&self, x: f64, y: f64) -> (u32, f64, u32, f64) {
        self.sizes.marker(x, y)
    }

    /// The cell at a point (pixels).
    fn cell_at(&self, x: f64, y: f64) -> (u32, u32) {
        let (col, _, row, _) = self.sizes.marker(x, y);
        (row, col)
    }
}

impl Book {
    /// The sizes of the columns and rows of the sheet `si` in pixels, as the grid draws them.
    pub(crate) fn sizes(&self, si: usize) -> Option<Sizes> {
        let fonts = self.file.shown_fonts();
        self.file.sheet(si).ok().map(|ws| Sizes::of(ws, &fonts))
    }

    /// `Range.Left` / `Top` / `Width` / `Height` of the cells of `r` on sheet `si`: where they
    /// are in points from the top left of the sheet, as Excel gives them at 100% (a pixel is
    /// 0.75 pt), from the widths of the columns and the heights of the rows.
    pub fn range_box(&self, si: usize, r: RangeRef) -> Result<[f64; 4]> {
        self.check_sheet(si)?;
        let s = self
            .sizes(si)
            .ok_or_else(|| ras_i18n::tr!("シートがありません", "No such sheet").to_string())?;
        let (x, y) = (s.x(r.start.col), s.y(r.start.row));
        let (x2, y2) = (s.x(r.end.col + 1), s.y(r.end.row + 1));
        Ok(points(x, y, x2, y2))
    }

    /// `Shape.Left` / `Top` / `Width` / `Height` of a drawing object anchored at `an` on sheet
    /// `si` (points), as Excel places it from the anchor: the cells of its corners and the
    /// offsets in them (`twoCellAnchor`), its first corner and size (`oneCellAnchor`), or where
    /// it is on the sheet (`absoluteAnchor`). None for an anchor without them.
    pub fn anchor_box(&self, si: usize, an: &Anchor) -> Result<Option<[f64; 4]>> {
        self.check_sheet(si)?;
        let s = self
            .sizes(si)
            .ok_or_else(|| ras_i18n::tr!("シートがありません", "No such sheet").to_string())?;
        Ok(s.anchor(an).map(|(x, y, x2, y2)| points(x, y, x2, y2)))
    }

    /// The point `x`, `y` (points from the top left of sheet `si`) as a marker of a drawing's
    /// anchor: the column (0-based), the offset in it, the row, the offset in it (EMU). On a line
    /// between two cells, the later cell.
    pub fn marker_at(&self, si: usize, x: f64, y: f64) -> Result<(u32, i64, u32, i64)> {
        use umya_spreadsheet::drawingml::EMU_PX;
        self.check_sheet(si)?;
        let s = self
            .sizes(si)
            .ok_or_else(|| ras_i18n::tr!("シートがありません", "No such sheet").to_string())?;
        let (c, dx, r, dy) = s.marker(x.max(0.0) / PT_PX, y.max(0.0) / PT_PX);
        Ok((
            c,
            (dx * EMU_PX).round() as i64,
            r,
            (dy * EMU_PX).round() as i64,
        ))
    }

    /// The cell (0-based row, column) at the point `x`, `y` (points from the top left of the
    /// sheet `si`): on a line between two cells, the later one (`Shape.TopLeftCell`).
    pub fn cell_at_point(&self, si: usize, x: f64, y: f64) -> Result<CellRef> {
        self.check_sheet(si)?;
        let s = self
            .sizes(si)
            .ok_or_else(|| ras_i18n::tr!("シートがありません", "No such sheet").to_string())?;
        let (r, c) = s.cell_at(x.max(0.0) / PT_PX, y.max(0.0) / PT_PX);
        Ok(CellRef::new(r, c))
    }

    /// The sheet for the grid: `rows` × `cols` of it at most, from its first cell, with the
    /// objects of its drawing.
    pub fn sheet_view(
        &mut self,
        si: usize,
        rows: u32,
        cols: u32,
        drawing: Option<&Drawing>,
    ) -> Result<Json> {
        Ok(self
            .sheet_drawn(si, rows, cols, drawing, None, false)?
            .sheet)
    }

    /// The rows of the sheet `si` whose cells are drawn first when it is large
    /// ([`Drawing::rows`]; first and last, in their order): those at its top (past the rows of
    /// its frozen panes) and around its active cell, as many as a tall window shows at the
    /// sheet's zoom (the hidden ones not counted). The page is drawn of them sooner: its other
    /// cells, given later, are most of a large sheet (most of the time it took to open). None
    /// when the sheet is small enough to be drawn whole at once.
    pub fn first_rows(&self, si: usize) -> Option<Vec<(u32, u32)>> {
        let ws = self.file.sheet(si).ok()?;
        let bounds = self.stored_bounds(si)?;
        let last = bounds.end.row;
        if (u64::from(last) + 1) * (u64::from(bounds.end.col) + 1) < PART_FROM {
            return None;
        }
        let zoom = super::sheet_view::zoom(ws).unwrap_or(100).clamp(10, 400);
        let screen = FIRST_ROWS * 100 / zoom;
        let hidden: HashSet<u32> = ws
            .row_dimensions()
            .iter()
            .filter(|r| r.hidden() && r.row_num() > 0)
            .map(|r| r.row_num() - 1)
            .collect();
        // (The last of `screen` rows shown from `from` on, down or up.)
        let shown_to = |from: u32, down: bool| {
            let (mut r, mut n) = (from, 0);
            while n < screen && (if down { r < last } else { r > 0 }) {
                if !hidden.contains(&r) {
                    n += 1;
                }
                r = if down { r + 1 } else { r - 1 };
            }
            r
        };
        let frozen = super::sheet_view::frozen(ws).map_or(0, |(r, _)| r);
        let mut list = vec![(0, shown_to(frozen, true))];
        if let Some((active, _)) = super::sheet_view::selection(ws)
            && active.row <= last
        {
            list.push((shown_to(active.row, false), shown_to(active.row, true)));
        }
        list.sort_unstable();
        let mut out: Vec<(u32, u32)> = Vec::new();
        for (from, to) in list {
            match out.last_mut() {
                Some((_, end)) if from <= end.saturating_add(1) => *end = (*end).max(to),
                _ => out.push((from, to)),
            }
        }
        // (All of it: drawn whole.)
        if out
            .first()
            .is_some_and(|&(from, to)| from == 0 && to >= last)
        {
            return None;
        }
        Some(out)
    }

    /// What the conditional formats of the sheet give its cells (those of `shown`), as
    /// [`Book::sheet_drawn`] works it out.
    pub(crate) fn cond_shown(
        &mut self,
        si: usize,
        shown: RangeRef,
    ) -> HashMap<(u32, u32), super::cond::CondFx> {
        let theme = self.file.theme().clone();
        self.cond_effects(si, shown, &|c| css_color(c, &theme))
    }

    /// The last cell [`Book::sheet_drawn`] draws of the sheet now (of at most `rows` rows and
    /// `cols` columns): how far its cells and its merged cells go, and `reach`, the cell its
    /// objects reach to.
    pub(crate) fn drawn_end(
        &mut self,
        si: usize,
        rows: u32,
        cols: u32,
        reach: Option<CellRef>,
    ) -> CellRef {
        let mut used = self
            .used_range(si)
            .unwrap_or(RangeRef::cell(CellRef::new(0, 0)));
        if let Ok(ws) = self.file.sheet(si) {
            for m in ws.merge_cells() {
                if let Some(m) = RangeRef::parse(&m.range().replace('$', "")) {
                    used = used.union(&m);
                }
            }
        }
        if let Some(p) = reach {
            used = used.union(&RangeRef::cell(p));
        }
        CellRef::new(
            used.end.row.min(rows.saturating_sub(1)),
            used.end.col.min(cols.saturating_sub(1)),
        )
    }

    /// The pages of the sheet `si` ([`Book::sheet_drawn`]'s `pages`) worked out again for the
    /// sheet as it was drawn (`reach`, `objects`: what its objects gave, [`SheetDrawn`]): after
    /// the widths of the fonts' digits were given ([`super::set_font_digits`]), without drawing
    /// its cells again.
    pub(crate) fn sheet_pages(
        &mut self,
        si: usize,
        reach: Option<CellRef>,
        objects: bool,
    ) -> Result<Option<Json>> {
        let info = self.sheet_head(si)?;
        let mut used = drawn_used(&info);
        if let Some(p) = reach {
            used = used.union(&RangeRef::cell(p));
        }
        let printed = info.used_range.is_some() || objects;
        let fonts = self.file.shown_fonts();
        let Ok(ws) = self.file.sheet(si) else {
            return Err(ras_i18n::tr!("シートがありません", "No such sheet").into());
        };
        let sizes = Sizes::of(ws, &fonts);
        Ok(self.pages(si, printed.then_some(used), &sizes))
    }

    /// [`Book::sheet_view`], with what drawing the sheet again in part needs of it
    /// ([`SheetDrawn`]). `again`: only the cells it lists are drawn (the others are left out of
    /// `cells`; `objects` is empty), with the `styles`, `formats` and `icons` it gives and
    /// those the cells add to them, so that the numbers the cells drawn before refer to them by
    /// stay what they were. `written`: the cells written as JSON text as they are drawn
    /// ([`crate::view::RAW_CELLS`]; not those of which only the looks are asked for,
    /// [`Again::looks`]). With `again`, where they are is told apart ([`SheetDrawn::present`]).
    pub(crate) fn sheet_drawn(
        &mut self,
        si: usize,
        rows: u32,
        cols: u32,
        drawing: Option<&Drawing>,
        again: Option<&Again>,
        written: bool,
    ) -> Result<SheetDrawn> {
        let info = self.sheet_head(si)?;
        let mut used = drawn_used(&info);
        // (Something to print: the cells used, the objects.)
        let mut printed = info.used_range.is_some();
        let fonts = self.file.shown_fonts();
        let (sizes, grid_lines) = {
            let Ok(ws) = self.file.sheet(si) else {
                return Err(ras_i18n::tr!("シートがありません", "No such sheet").into());
            };
            (Sizes::of(ws, &fonts), super::sheet_view::grid_lines(ws))
        };
        // The objects of the drawing; the grid reaches to them.
        let (objects, reads) = match drawing {
            Some(d) => self.drawn(si, &info.name, d, &sizes),
            None => (Vec::new(), Vec::new()),
        };
        // (Hidden ones neither print nor make the grid reach farther.)
        printed |= objects.iter().any(|o| !o.hidden) || again.is_some_and(|a| a.objects);
        // (The cell the objects reach to, of those drawn now or before.)
        let mut reach: Option<CellRef> = again.and_then(|a| a.reach);
        for o in objects.iter().filter(|o| !o.hidden) {
            if let Some((_, _, x2, y2)) = sizes.anchor(&o.anchor) {
                let (r, c) = sizes.cell_at(x2, y2);
                reach = Some(match reach {
                    Some(p) => CellRef::new(p.row.max(r), p.col.max(c)),
                    None => CellRef::new(r, c),
                });
            }
        }
        if let Some(p) = reach {
            used = used.union(&RangeRef::cell(p));
        }
        // From A1, so that the grid reads as the sheet does.
        let end = CellRef::new(
            used.end.row.min(rows.saturating_sub(1)),
            used.end.col.min(cols.saturating_sub(1)),
        );
        let shown = RangeRef::new(CellRef::new(0, 0), end);
        let truncated = end != used.end;
        let only: Option<Vec<CellRef>> = again.map(|a| {
            let mut list: Vec<CellRef> = a
                .cells
                .iter()
                .copied()
                .filter(|p| shown.contains(*p))
                .collect();
            list.sort_by_key(|p| (p.row, p.col));
            list.dedup();
            list
        });
        let looks = again.is_some_and(|a| a.looks);
        // (Of a sheet drawn in part, the rows drawn: `Drawing::rows`.)
        let window: Option<&[(u32, u32)]> = match again {
            Some(_) => None,
            None => drawing.and_then(|d| d.rows),
        };
        let in_window =
            |row: u32| window.is_none_or(|w| w.iter().any(|(a, b)| *a <= row && row <= *b));
        let cells = match (&only, window) {
            (Some(list), _) if looks => self.cells_held_at(si, list)?,
            (Some(list), _) => self.cells_at(si, list)?,
            (None, Some(w)) => {
                let mut cells = Vec::new();
                for &(from, to) in w {
                    if from > end.row {
                        break;
                    }
                    let part = RangeRef::new(
                        CellRef::new(from, 0),
                        CellRef::new(to.min(end.row), end.col),
                    );
                    cells.extend(self.cells_drawn(si, part)?);
                }
                cells
            }
            (None, None) => self.cells_drawn(si, shown)?,
        };
        let mut by_at: AtMap<&CellInfo> = cells.iter().map(|c| ((c.at.row, c.at.col), c)).collect();

        let theme = self.file.theme().clone();
        let mut styles: Vec<String> = match again {
            Some(a) => a
                .styles
                .iter()
                .map(|s| s.as_str().unwrap_or_default().to_string())
                .collect(),
            None => vec![String::new()],
        };
        if styles.is_empty() {
            styles.push(String::new());
        }
        let mut style_index: HashMap<String, usize> = HashMap::new();
        for (i, css) in styles.iter().enumerate() {
            style_index.entry(css.clone()).or_insert(i);
        }
        let mut intern = |css: String| -> usize {
            if let Some(i) = style_index.get(&css) {
                return *i;
            }
            styles.push(css.clone());
            style_index.insert(css, styles.len() - 1);
            styles.len() - 1
        };
        // The cells' own formats as the pane of "セルの書式設定" shows them, each once: the first
        // that of a cell without formats (the Normal style's alignment).
        let base = {
            let mut st = Style::default();
            if let Some(a) = self.file.normal_style().alignment() {
                st.set_alignment(a.clone());
            }
            style_json(&st, &theme)
        };
        let mut formats: Vec<Json> = match again {
            Some(a) if !a.formats.is_empty() => a.formats.to_vec(),
            _ => vec![base.clone()],
        };
        let mut format_index: HashMap<String, usize> = HashMap::new();
        for (i, f) in formats.iter().enumerate() {
            format_index.entry(f.to_string()).or_insert(i);
        }
        let mut intern_format = |st: &Style| -> usize {
            let mut j = style_json(st, &theme);
            // The number format (and as Japanese Excel shows it, when not the same): what the
            // pane's 表示形式 shows for an empty cell, whose value does not say it.
            let n = super::style_format_code(st);
            if n != "General" {
                let shown = super::style_shown_code(st);
                if shown != n {
                    j["sn"] = json!(shown);
                }
                j["n"] = json!(n);
            }
            let key = j.to_string();
            if let Some(i) = format_index.get(&key) {
                return *i;
            }
            formats.push(j);
            format_index.insert(key, formats.len() - 1);
            formats.len() - 1
        };
        // The color scales and data bars of the conditional formats (worked out before, for a
        // sheet drawn again in part).
        let cond_own = match again.and_then(|a| a.cond) {
            Some(_) => HashMap::new(),
            None => self.cond_effects(si, shown, &|c| css_color(c, &theme)),
        };
        let cond = again.and_then(|a| a.cond).unwrap_or(&cond_own);
        // What the cells show in the number formats the conditional formats give them.
        let mut cond_texts: HashMap<(u32, u32), String> = HashMap::new();
        for ((row, col), fx) in cond {
            if let Some(code) = &fx.num_fmt
                && by_at.contains_key(&(*row, *col))
            {
                let v = self.value(si, CellRef::new(*row, *col));
                cond_texts.insert((*row, *col), self.display(&v, code));
            }
        }
        // The icons of icon sets, once each: "set:index" -> SVG.
        let mut icons = again.map(|a| a.icons.clone()).unwrap_or_default();
        // The workbook's own table styles.
        let custom = super::tables::custom_styles(&self.file);
        // The colors number formats give what the cells show (`[Red]`).
        let mut format_colors: AtMap<String> = AtMap::default();
        for c in &cells {
            if let Some(color) = self.format_color(si, c.at) {
                format_colors.insert((c.at.row, c.at.col), color);
            }
        }
        // (Most cells share a few formats: each worked out once.)
        let mut style_cache = StyleCache::default();
        // What dates are typed as (the formula bar), not as shown.
        let mut dates: AtMap<String> = AtMap::default();
        for c in &cells {
            if let (Val::Date(d), None) = (&c.value, &c.formula) {
                let era = super::era::shows_era(&self.shown_format_code(si, c.at));
                dates.insert((c.at.row, c.at.col), self.date_input_text(*d, era));
            }
        }
        let mut out_cells: Vec<Json> = Vec::new();
        // (Written as text as they are drawn: `written`.)
        let written = written && !looks;
        // (Where the cells drawn again are: the text is not read for it.)
        let mut present: Vec<(u32, u32)> = Vec::new();
        let mut text: Vec<u8> = Vec::new();
        if written {
            text.reserve(cells.len() * 48 + 64);
            text.extend_from_slice(crate::view::RAW_CELLS.as_bytes());
            text.push(b'[');
        }
        let col_w: Vec<f64> = (0..=end.col).map(|c| sizes.w(c)).collect();
        let font = self.default_font();
        // (null: a row Excel fits to its fonts, which the page works out.)
        let row_h: Vec<Option<f64>> = (0..=end.row)
            .map(|r| sizes.fixed.contains(&(r + 1)).then(|| sizes.h(r)))
            .collect();
        {
            let Ok(ws) = self.file.sheet(si) else {
                return Err(ras_i18n::tr!("シートがありません", "No such sheet").into());
            };
            // The cells with a value, then those with only formats (a fill, a border).
            let plain = Style::default();
            // A cell without a format of its own has the Normal style's alignment (its style is
            // empty).
            let normal = self.file.normal_style().alignment().map(|a| {
                let mut st = Style::default();
                st.set_alignment(a.clone());
                st
            });
            // The tables' styles under the cells' own formats.
            let mut tables = super::tables::overlays(ws, &custom);
            // (And the pivot tables' styles: pivot tables and tables do not overlap.)
            tables.extend(super::tables::pivot_overlays(&self.file, ws));
            // (By rows, as `cells` is: sorted below with those added after them, two runs.)
            let mut at: Vec<(u32, u32)> = cells.iter().map(|c| (c.at.row, c.at.col)).collect();
            // (A cell without a format in a row or a column that has one keeps theirs away: it
            // is drawn too, as the cell without a format it is.)
            let lined_rows: HashSet<u32> = ws
                .row_dimensions()
                .iter()
                .filter(|r| *r.style() != plain)
                .map(|r| r.row_num())
                .collect();
            let lined_cols: HashSet<u32> = ws
                .column_dimensions()
                .iter()
                .filter(|c| *c.style() != plain)
                .map(|c| c.col_num())
                .collect();
            let own = |col: u32, row: u32, c: &umya_spreadsheet::Cell| {
                *c.style() != plain || lined_rows.contains(&row) || lined_cols.contains(&col)
            };
            match &only {
                Some(list) => {
                    // (Of the cells asked for: the same ones.)
                    for p in list {
                        let key = (p.row, p.col);
                        if !by_at.contains_key(&key)
                            && (ws
                                .cell((p.col + 1, p.row + 1))
                                .is_some_and(|c| own(p.col + 1, p.row + 1, c))
                                || tables.contains_key(&key)
                                || cond.contains_key(&key))
                        {
                            at.push(key);
                        }
                    }
                }
                None => {
                    for (col, row, c) in ws.cells() {
                        let p = at_of(col, row);
                        if shown.contains(p)
                            && in_window(p.row)
                            && !by_at.contains_key(&(p.row, p.col))
                            && own(col, row, c)
                        {
                            at.push((p.row, p.col));
                        }
                    }
                    // Empty cells a table or a conditional format draws.
                    for (row, col) in tables.keys().chain(cond.keys()) {
                        if shown.contains(CellRef::new(*row, *col)) && in_window(*row) {
                            at.push((*row, *col));
                        }
                    }
                }
            }
            at.sort();
            at.dedup();
            // (The format met last for each kind of value, with its numbers.)
            let mut last: Vec<(Style, &'static str, usize, usize)> = Vec::new();
            for (row, col) in at {
                let info = by_at.remove(&(row, col));
                let kind = info
                    .map(|c| crate::dump::type_name(&c.value))
                    .unwrap_or("empty");
                let held;
                let style = match ws.cell((col + 1, row + 1)) {
                    Some(c) => c.style(),
                    None => {
                        held = self.style_at(si, CellRef::new(row, col));
                        &held
                    }
                };
                let style = match normal.as_ref() {
                    Some(n) if *style == plain => n,
                    _ => style,
                };
                let table = tables.get(&(row, col));
                let color = format_colors.get(&(row, col));
                let fx = cond.get(&(row, col));
                // (A cell drawn by its format alone, as the one before it: the same numbers.)
                let alone = table.is_none() && color.is_none() && fx.is_none();
                let memo = last.iter().position(|(_, k, ..)| *k == kind);
                let (s, fm) = match memo.map(|i| &last[i]) {
                    Some((st, _, s, fm)) if alone && st == style => (*s, *fm),
                    _ => {
                        let mut css = table.map(|t| table_css(t, &theme)).unwrap_or_default();
                        css.push_str(
                            &style_cache.css(style, kind, |st| style_css(st, &theme, kind)),
                        );
                        if let Some(color) = color {
                            css.push_str(&format!("color:#{color};"));
                        }
                        if let Some(fx) = fx {
                            css.push_str(&cond_css(fx, style));
                        }
                        let s = intern(css);
                        let fm = style_cache.format(style, &mut intern_format);
                        if alone {
                            let now = (style.clone(), kind, s, fm);
                            match memo {
                                Some(i) => last[i] = now,
                                None => last.push(now),
                            }
                        }
                        (s, fm)
                    }
                };
                if looks {
                    out_cells.extend([row.into(), col.into(), s.into(), fm.into()]);
                    continue;
                }
                if written && again.is_some() {
                    present.push((row, col));
                }
                let mut cell = match written {
                    true => CellOut::text(&mut text, row, col),
                    false => CellOut::Json(json!({ "r": row, "c": col })),
                };
                if fm != 0 {
                    cell.put("fm", &fm);
                }
                if let Some(b) = fx.and_then(|fx| fx.bar.as_ref()) {
                    // A gradient fades to white at the bar's end, as Excel draws it.
                    let bg = if b.gradient {
                        let light = super::cond::mix(&b.fill, "#FFFFFF", 0.9);
                        let to = if b.leftward { "left" } else { "right" };
                        format!("linear-gradient(to {to},{},{light})", b.fill)
                    } else {
                        b.fill.clone()
                    };
                    let mut bar = json!({ "x": b.start, "w": b.len, "bg": bg, "axis": b.axis });
                    if let Some(bd) = &b.border {
                        bar["bd"] = json!(bd);
                    }
                    if let (Some(_), Some(ac)) = (b.axis, &b.axis_color) {
                        bar["ac"] = json!(ac);
                    }
                    cell.put("bar", &bar);
                }
                if let Some((set, i)) = fx.and_then(|fx| fx.icon.as_ref())
                    && let Some(svg) = super::cond::icon_svg(set, *i)
                {
                    let key = format!("{set}:{i}");
                    icons.entry(key.clone()).or_insert_with(|| json!(svg));
                    cell.put("ic", &key);
                }
                if fx.is_some_and(|fx| fx.hide_value) {
                    cell.put("hv", &true);
                }
                if s != 0 {
                    cell.put("s", &s);
                }
                if let Some(c) = info {
                    cell.put("t", cond_texts.get(&(row, col)).unwrap_or(&c.text));
                    if let Some(f) = &c.formula {
                        cell.put("f", f);
                    }
                    if c.number_format != "General" {
                        cell.put("n", &c.number_format);
                        // The format Japanese Excel shows it by, when not the same (built-in
                        // formats: `yyyy/m/d` for `m/d/yyyy`), for the status bar.
                        let shown = self.shown_format_code(si, CellRef::new(row, col));
                        if shown != c.number_format {
                            cell.put("sn", &shown);
                        }
                    }
                    // The number (a date's serial): for the page to fit a General number to its
                    // column, as Excel does, and to sum the cells selected (the status bar).
                    if let Val::Num(x) | Val::Date(x) = c.value {
                        cell.put("x", &x);
                    }
                    cell.put("k", kind);
                    // What is typed into the cell (the formula bar): dates and numbers as
                    // values, not as shown.
                    if c.formula.is_none() {
                        let typed = match &c.value {
                            Val::Date(_) => dates.remove(&(row, col)),
                            Val::Num(x) if c.text != format!("{x}") => Some(format!("{x}")),
                            _ => None,
                        };
                        if let Some(v) = typed {
                            cell.put("v", &v);
                        }
                    }
                    // Text whose characters have formats of their own: its runs.
                    if c.formula.is_none()
                        && let Some(umya_spreadsheet::CellRawValue::RichText(rt)) =
                            ws.cell((col + 1, row + 1)).map(|x| x.raw_value())
                    {
                        let runs = super::rich::runs_of(rt, &theme);
                        if super::rich::is_rich(&runs) && super::rich::text_of(&runs) == c.text {
                            cell.put("rt", &super::rich::runs_json(&runs));
                        }
                    }
                    // Furigana (ROADMAP 81): `on` whether they are shown (ふりがなの表示), the
                    // readings over the characters of the text (`[start, end, reading]` in UTF-16
                    // code units), their kind and how they are aligned (`XlPhoneticCharacterType`
                    // and `XlPhoneticAlignment`'s numbers) and their font (`f`, as the runs' fonts).
                    // Text cells shown so or with readings.
                    if c.formula.is_none()
                        && let Some(x) = ws.cell((col + 1, row + 1))
                        && matches!(
                            x.raw_value(),
                            umya_spreadsheet::CellRawValue::String(_)
                                | umya_spreadsheet::CellRawValue::RichText(_)
                        )
                    {
                        let v = x.cell_value();
                        let runs = v.phonetic_runs();
                        if x.show_phonetic() || !runs.is_empty() {
                            let shown = v.phonetic_shown(ws.phonetic_properties());
                            let mut ph = json!({
                                "on": x.show_phonetic(),
                                "r": runs
                                    .into_iter()
                                    .map(|(s, e, r)| json!([s, e, r]))
                                    .collect::<Vec<_>>(),
                                "k": super::phonetic::type_number(shown.phonetic_type()),
                                "al": super::phonetic::alignment_number(shown.alignment()),
                            });
                            if let Some(f) = self.phonetic_font_json(shown.font_id(), &theme) {
                                ph["f"] = f;
                            }
                            cell.put("ph", &ph);
                        }
                    }
                }
                match cell {
                    CellOut::Json(cell) => out_cells.push(cell),
                    CellOut::Text(text) => text.push(b'}'),
                }
            }
        }
        // The formats of whole rows and columns: their empty cells have them (a row's before a
        // column's, as Excel).
        let (mut row_styles, mut row_formats) = (serde_json::Map::new(), serde_json::Map::new());
        let (mut col_styles, mut col_formats): (Vec<[u32; 3]>, Vec<[u32; 3]>) =
            (Vec::new(), Vec::new());
        if let Ok(ws) = self.file.sheet(si) {
            let plain = Style::default();
            for r in ws.row_dimensions() {
                if r.row_num() > 0 && r.row_num() <= end.row + 1 + 20_000 && *r.style() != plain {
                    let s = intern(style_css(r.style(), &theme, "empty"));
                    row_styles.insert((r.row_num() - 1).to_string(), json!(s));
                    row_formats.insert(
                        (r.row_num() - 1).to_string(),
                        json!(intern_format(r.style())),
                    );
                }
            }
            // (As runs of columns, `[first, last, index]`: a file gives the formats of columns as
            // ranges, read as one column each, often to the 16,384th. Each format is worked out
            // once for the columns next to each other that have it.)
            let mut last: Option<(&Style, usize, usize)> = None;
            let dims = ws.column_dimensions();
            for c in dims {
                if c.col_num() == 0 || *c.style() == plain {
                    continue;
                }
                let col = c.col_num() - 1;
                let (s, fm) = match last.filter(|(st, _, _)| *st == c.style()) {
                    Some((_, s, fm)) => (s, fm),
                    None => (
                        intern(style_css(c.style(), &theme, "empty")),
                        intern_format(c.style()),
                    ),
                };
                last = Some((c.style(), s, fm));
                for (runs, v) in [(&mut col_styles, s), (&mut col_formats, fm)] {
                    match runs.last_mut() {
                        Some([_, to, was]) if *to + 1 == col && *was == v as u32 => *to = col,
                        _ => runs.push([col, col, v as u32]),
                    }
                }
            }
        }
        // The fill of the Normal style: the cells without a format of their own, their row's or
        // their column's have it (a workbook whose Normal style is filled white shows no
        // gridlines).
        let base_style = self.file.normal_style().fill().and_then(|fill| {
            let mut st = Style::default();
            st.set_fill(fill.clone());
            let css = style_css(&st, &theme, "empty");
            (!css.is_empty()).then(|| intern(css))
        });
        // The sizes past the cells drawn, for the empty grid the page adds as it scrolls.
        // (`m` 0-based; `from` the first past the cells, 1-based.)
        let beyond = |m: &std::collections::BTreeMap<u32, f64>,
                      from: u32|
         -> serde_json::Map<String, Json> {
            m.range(from..)
                .take(20_000)
                .map(|(k, v)| (k.to_string(), json!(v)))
                .collect()
        };
        let objects_none = objects.iter().all(|o| o.hidden) && !again.is_some_and(|a| a.objects);
        let objects: Vec<Json> = objects
            .iter()
            .map(|o| {
                use umya_spreadsheet::drawingml::EMU_PX;
                let px = |v: i64| (v as f64 / EMU_PX * 100.0).round() / 100.0;
                let marker = |m: (u32, i64, u32, i64)| json!([m.0, px(m.1), m.2, px(m.3)]);
                let mut j = json!({ "kind": o.kind, "html": o.html });
                if let Some(f) = o.anchor.from {
                    j["from"] = marker(f);
                }
                if let Some(t) = o.anchor.to {
                    j["to"] = marker(t);
                }
                if let Some((x, y)) = o.anchor.pos {
                    j["pos"] = json!([px(x), px(y)]);
                }
                if let Some((w, h)) = o.anchor.ext {
                    j["ext"] = json!([px(w), px(h)]);
                }
                if !o.name.is_empty() {
                    j["name"] = json!(o.name);
                }
                if !o.macro_name.is_empty() {
                    j["macro"] = json!(o.macro_name);
                }
                if let Some(class) = o.activex {
                    j["activex"] = json!(class);
                }
                if o.assignable {
                    j["onAction"] = json!(true);
                }
                if let Some(id) = o.shape_id {
                    j["shapeId"] = json!(id.0);
                }
                if o.hidden {
                    j["hidden"] = json!(true);
                }
                if let Some(id) = o.id {
                    j["id"] = json!(id);
                }
                if let Some(m) = &o.members {
                    j["members"] = m.clone();
                }
                if let Some(text) = &o.text {
                    j["text"] = json!(text);
                }
                if !o.element.is_empty() {
                    j["el"] = json!(o.element);
                }
                if o.rot != 0.0 {
                    j["rot"] = json!(o.rot);
                }
                if o.flip.0 {
                    j["flipH"] = json!(true);
                }
                if o.flip.1 {
                    j["flipV"] = json!(true);
                }
                if let Some(c) = &o.crop {
                    j["crop"] = json!(c);
                }
                if let Some(f) = &o.form {
                    j["form"] = f.clone();
                }
                if let Some(c) = &o.chart {
                    j["chart"] = c.clone();
                }
                if let Some(c) = &o.canvas {
                    j["canvas"] = c.clone();
                }
                if let Some(a) = &o.adjust {
                    j["adjust"] = a.clone();
                }
                if let Some(p) = &o.prst {
                    j["prst"] = json!(p);
                }
                if let Some(f) = &o.freeform {
                    j["freeform"] = f.clone();
                }
                if let Some(p) = &o.paint {
                    j["paint"] = p.clone();
                }
                if let Some(t) = &o.text_box {
                    j["textBox"] = t.clone();
                }
                if let Some(p) = &o.props {
                    j["props"] = p.clone();
                }
                j
            })
            .collect();
        let merges: Vec<Json> = info
            .merged
            .iter()
            .filter_map(|m| RangeRef::parse(m))
            .filter(|m| shown.contains(m.start))
            .map(|m| {
                json!([
                    m.start.row,
                    m.start.col,
                    m.end.row.min(end.row),
                    m.end.col.min(end.col)
                ])
            })
            .collect();
        // The ranges dynamic-array formulas spill into (not legacy arrays, `{=...}`): Excel
        // draws a border around them while one of their cells is selected.
        let spills: Vec<Json> = self
            .spills(si)
            .map(|s| {
                s.areas()
                    .iter()
                    .filter(|(at, r)| {
                        !r.is_single()
                            && shown.contains(**at)
                            && self.formula_at(si, **at).is_some_and(|f| f.array.is_none())
                    })
                    .map(|(_, r)| json!([r.start.row, r.start.col, r.end.row, r.end.col]))
                    .collect()
            })
            .unwrap_or_default();
        // The columns the filter filters by now, for the buttons of its headings.
        let filter_columns: serde_json::Map<String, Json> = self
            .filter(si)
            .map(|f| {
                f.criteria
                    .iter()
                    .map(|(offset, c)| {
                        let shown = criterion_view(c);
                        (offset.to_string(), shown)
                    })
                    .collect()
            })
            .unwrap_or_default();
        // The filters of the tables: their names, ranges and what their columns filter by.
        let table_ranges: Vec<Json> = self
            .table_filters(si)
            .into_iter()
            .map(|(name, r, criteria)| {
                let columns: serde_json::Map<String, Json> = criteria
                    .iter()
                    .map(|(offset, c)| (offset.to_string(), criterion_view(c)))
                    .collect();
                json!({ "name": name, "range": [r.start.row, r.start.col, r.end.row, r.end.col], "columns": columns })
            })
            .collect();
        // The buttons of the tables' headings: [row, column, filtered (0 / 1)].
        let table_filters: Vec<Json> = match self.file.sheet(si) {
            Ok(ws) => ws
                .tables()
                .iter()
                .filter_map(super::sheet_view::table_filter)
                .flat_map(|(r, hidden, filtered)| {
                    (r.start.col..=r.end.col)
                        .map(move |c| (r.start.row, c, c - r.start.col))
                        .filter(move |(_, _, i)| !hidden.contains(i))
                        .map(move |(row, c, i)| json!([row, c, u8::from(filtered.contains(&i))]))
                })
                .collect(),
            _ => Vec::new(),
        };
        let notes = self.notes(si)?;
        let links = self.links(si);
        // The panes frozen (rows, columns), as the file keeps them.
        let screen = self.file.sheet(si).ok();
        let frozen = screen.and_then(super::sheet_view::frozen);
        // A split that is not frozen (表示 > 分割): the rows and columns above and to its left.
        let split = self
            .window_of(si)
            .ok()
            .filter(|w| w["split"] == true && w["frozen"] != true)
            .map(|w| json!([w["splitRow"], w["splitColumn"]]));
        let mut out = json!({
            "frozen": frozen.map(|(r, c)| json!([r, c])),
            "zoom": screen.and_then(super::sheet_view::zoom),
            // 表示 > 改ページ プレビュー (or ページ レイアウト), and the pages it shows.
            "view": screen.and_then(super::sheet_view::mode),
            "pages": self.pages(si, printed.then_some(used), &sizes),
            // The active cell and the range selected when the file was saved.
            "selection": screen
                .and_then(super::sheet_view::selection)
                .map(|(a, r)| json!([a.row, a.col, r.start.row, r.start.col, r.end.row, r.end.col])),
            "notes": notes,
            "links": links,
            "name": info.name,
            "codeName": info.code_name,
            "visible": crate::dump::visible_name(info.visible),
            "usedRange": info.used_range.map(|r| r.a1()),
            "rows": end.row + 1,
            "cols": end.col + 1,
            "truncated": truncated,
            "colWidths": col_w,
            "rowHeights": row_h,
            "rowStyles": row_styles,
            "colStyles": col_styles,
            "baseStyle": base_style,
            "rowFormats": row_formats,
            "colFormats": col_formats,
            "customRows": sizes.custom.iter().take(20_000).collect::<Vec<_>>(),
            // The workbook's font (the Normal style's): cells without a font of their own.
            "font": { "name": font.0, "size": font.1, "css": font_family(&font.0) },
            // Past the cells: the default sizes, the others, and how far the grid goes.
            "defaultWidth": sizes.sizes.default_w(),
            "defaultHeight": sizes.sizes.default_h(),
            "moreWidths": beyond(sizes.sizes.widths(), end.col + 1),
            "moreHeights": beyond(sizes.sizes.heights(), end.row + 1),
            "maxRows": if end.row < used.end.row { end.row + 1 } else { MAX_ROWS },
            "maxCols": if end.col < used.end.col { end.col + 1 } else { MAX_COLS },
            "gridLines": grid_lines,
            "styles": styles,
            "merges": merges,
            "spills": spills,
            "filter": info.filter,
            "filterColumns": filter_columns,
            "tableFilters": table_filters,
            // The sheet protected (シートの保護): with a password, and what it still allows.
            "tabColor": self.tab_color(si).map(|c| { let c = c as u32; format!("#{:02x}{:02x}{:02x}", c & 0xff, (c >> 8) & 0xff, (c >> 16) & 0xff) }),
        });
        out["split"] = split.unwrap_or(Json::Null);
        // (Put in as they are: written into the object above, the cells of a large sheet would
        // all be copied.)
        out["objects"] = Json::Array(objects);
        out["formats"] = Json::Array(formats);
        out["icons"] = Json::Object(icons);
        out["cells"] = match written {
            true => {
                text.push(b']');
                Json::String(String::from_utf8(text).unwrap_or_default())
            }
            false => Json::Array(out_cells),
        };
        // Every table: its name, its range (`ref`), whether it has a row of headings and how
        // many rows of totals, its columns' names; with a filter, the filter's (`range`,
        // `columns`).
        let mut tables: Vec<Json> = Vec::new();
        if let Ok(ws) = self.file.sheet(si) {
            for t in ws.tables() {
                let (a, b) = t.area();
                let at = RangeRef::new(
                    CellRef::new(a.row_num().saturating_sub(1), a.col_num().saturating_sub(1)),
                    CellRef::new(b.row_num().saturating_sub(1), b.col_num().saturating_sub(1)),
                );
                let mut j = json!({
                    "name": t.display_name(),
                    "ref": [at.start.row, at.start.col, at.end.row, at.end.col],
                    "header": t.header_row_count() > 0,
                    "totals": t.totals_row_count(),
                    "names": t.columns().iter().map(|c| c.name().to_string()).collect::<Vec<_>>(),
                });
                if let Some(f) = table_ranges.iter().find(|f| f["name"] == j["name"]) {
                    j["range"] = f["range"].clone();
                    j["columns"] = f["columns"].clone();
                }
                tables.push(j);
            }
        }
        out["tables"] = json!(tables);
        // The pivot tables (挿入 > ピボットテーブル): what `Book::pivots` tells of them, for the
        // list of their fields.
        out["pivots"] = json!(self.pivots(si));
        // The groups of rows and columns (データ > アウトライン).
        out["outline"] = self.outline_view(si).unwrap_or(Json::Null);
        // How it is printed (ページ レイアウト > ページ設定).
        out["page"] = self.page_setup(si).unwrap_or(Json::Null);
        // (The pictures of the headers and footers, to draw them.)
        for (at, src) in self.header_pictures(si) {
            if let Some(p) = out["page"]["pictures"].get_mut(&at) {
                p["src"] = json!(src);
            }
        }
        out["printArea"] = json!(self.print_area(si));
        // スレッド形式のコメント (校閲 > 新しいコメント).
        out["threads"] = self.threads(si).unwrap_or(Json::Null);
        Ok(SheetDrawn {
            sheet: out,
            reach,
            objects: !objects_none,
            reads,
            cond: cond_own,
            present,
        })
    }

    /// A sheet as the page has it before it is read (`pending`): its tab (name, visibility,
    /// colour) and an empty grid, drawn as [`Book::sheet_view`] draws it.
    pub fn sheet_stub(&mut self, si: usize) -> Json {
        let font = self.default_font();
        let mut out = json!({
            "name": self.sheet_name(si).unwrap_or_default(),
            "codeName": self.code_name(si),
            "visible": crate::dump::visible_name(self.visible(si)),
            "tabColor": self.tab_color(si).map(|c| { let c = c as u32; format!("#{:02x}{:02x}{:02x}", c & 0xff, (c >> 8) & 0xff, (c >> 16) & 0xff) }),
            "pending": true,
            "font": { "name": font.0, "size": font.1, "css": font_family(&font.0) },
        });
        // (The rest: an empty grid. Parsed, as too long for `json!`.)
        let rest: Json = serde_json::from_str(concat!(
            r#"{"frozen": null, "zoom": null, "view": null, "pages": null, "selection": null,"#,
            r#""split": null, "notes": [], "links": [], "usedRange": null, "rows": 1, "cols": 1,"#,
            r#""truncated": false, "colWidths": [64.0], "rowHeights": [null], "rowStyles": {},"#,
            r#""colStyles": [], "baseStyle": null, "rowFormats": {}, "colFormats": [],"#,
            r#""customRows": [], "defaultWidth": 64.0, "defaultHeight": 20.0, "moreWidths": {},"#,
            r#""moreHeights": {}, "maxRows": 1, "maxCols": 1, "gridLines": true, "objects": [],"#,
            r#""styles": [""], "formats": [{}], "icons": {}, "cells": [], "merges": [],"#,
            r#""spills": [], "filter": null, "filterColumns": {}, "tableFilters": [], "tables": [],"#,
            r#""outline": null, "page": null, "printArea": "", "threads": []}"#
        ))
        .expect("the JSON of an empty grid");
        if let (Some(o), Json::Object(rest)) = (out.as_object_mut(), rest) {
            o.extend(rest);
        }
        out
    }

    /// The workbook's default font (the Normal style's name and size).
    pub fn default_font(&self) -> (String, f64) {
        self.file
            .default_font()
            .filter(|(name, _)| !name.is_empty())
            .map(|(name, size)| (name, if size > 0.0 { size } else { 11.0 }))
            .unwrap_or(("游ゴシック".into(), 11.0))
    }

    /// The workbook's default font (the Normal style's), as Excel's 標準のフォント.
    pub fn set_default_font(&mut self, name: &str, size: f64) {
        self.file.set_default_font(name, size);
    }

    /// The notes (comments) of the sheet: `{ r, c, text, author }`. (Its input rules are read
    /// from the file: [`crate::view::data`].)
    fn notes(&mut self, si: usize) -> Result<Vec<Json>> {
        let Ok(ws) = self.file.sheet(si) else {
            return Err(ras_i18n::tr!("シートがありません", "No such sheet").into());
        };
        let notes: Vec<Json> = ws
            .comments()
            .iter()
            .map(|c| {
                let t = c.text();
                let text = t
                    .text()
                    .map(|t| t.value().to_string())
                    .or_else(|| t.rich_text().map(|r| r.text().into_owned()))
                    .unwrap_or_default();
                json!({
                    "r": c.coordinate().row_num().saturating_sub(1),
                    "c": c.coordinate().col_num().saturating_sub(1),
                    "text": text,
                    "author": c.author(),
                })
            })
            .collect();
        Ok(notes)
    }

    /// The hyperlinks of the sheet's cells: `{ r, c, url, sub, tip }` (`sub`: the place in the
    /// address, when it has one), or `{ r, c, to, tip }` for a place in the workbook
    /// (`Sheet2!A1`, a name); one for each cell of a link's range (the
    /// cells the sheet uses, and the first of the range: at most [`LINK_CELLS`] in all).
    fn links(&self, si: usize) -> Vec<Json> {
        const LINK_CELLS: usize = 100_000;
        let Ok(ws) = self.file.sheet(si) else {
            return Vec::new();
        };
        let (cols, rows) = ws.highest_column_and_row();
        let used = RangeRef::new(
            CellRef::new(0, 0),
            CellRef::new(rows.saturating_sub(1), cols.saturating_sub(1)),
        );
        let mut out: Vec<Json> = Vec::new();
        for h in ws.hyperlinks() {
            if h.url().is_empty() {
                continue;
            }
            let r = h.range();
            let shown = r.intersection(&used);
            let rest = shown
                .iter()
                .flat_map(|u| u.iter())
                .filter(|at| *at != r.start);
            for at in std::iter::once(r.start).chain(rest) {
                if out.len() >= LINK_CELLS {
                    break;
                }
                // (The link's range: [r1, c1, r2, c2].)
                let mut j = json!({ "r": at.row, "c": at.col, "range": [r.start.row, r.start.col, r.end.row, r.end.col] });
                j[if h.location() { "to" } else { "url" }] = json!(h.url());
                if !h.location() && !h.target_location().is_empty() {
                    j["sub"] = json!(h.target_location());
                }
                if !h.tooltip().is_empty() {
                    j["tip"] = json!(ras_ovba::xml::decode_xstring(h.tooltip()));
                }
                out.push(j);
            }
        }
        out.sort_by_key(|j| (j["r"].as_u64(), j["c"].as_u64()));
        out
    }

    /// What a list of an input rule offers: `"a,b,c"`, or the cells of a reference or a name
    /// (`$A$1:$A$5`, `Sheet2!$A$1:$A$3`, `Items`), at most 1000 of them, empty ones left out.
    pub(crate) fn list_values(&mut self, si: usize, sheet: &str, formula: &str) -> Vec<String> {
        let f = formula.trim().trim_start_matches('=');
        if let Some(inner) = f.strip_prefix('"') {
            let inner = inner
                .strip_suffix('"')
                .unwrap_or(inner)
                .replace("\"\"", "\"");
            return inner
                .split(',')
                .map(str::trim)
                .filter(|s| !s.is_empty())
                .map(str::to_string)
                .collect();
        }
        // A name: what it refers to (the sheet's own first).
        let mut text = f.to_string();
        let names = self.names();
        let named = names
            .iter()
            .filter(|(n, _, _)| n.eq_ignore_ascii_case(f))
            .min_by_key(|(_, scope, _)| if *scope == Some(si) { 0 } else { 1 });
        if let Some((_, _, refers)) = named {
            text = refers.trim().trim_start_matches('=').to_string();
        }
        let (on, body) = gridcraft_core::split_sheet(&text);
        let at = match on {
            Some(s) => match self.sheet_index(s.trim_start_matches("[0]")) {
                Some(i) => i,
                None => return Vec::new(),
            },
            None => self.sheet_index(sheet).unwrap_or(si),
        };
        let Some(range) = RangeRef::parse(&body.replace('$', "")).filter(|r| r.count() <= 100_000)
        else {
            return Vec::new();
        };
        let Ok(cells) = self.cells(at, range) else {
            return Vec::new();
        };
        let mut cells: Vec<CellInfo> = cells;
        cells.sort_by_key(|c| (c.at.row, c.at.col));
        cells
            .into_iter()
            .map(|c| c.text)
            .filter(|t| !t.is_empty())
            .take(1000)
            .collect()
    }

    /// The objects of the sheet's drawing, with what its controls need of the cells.
    fn drawn(
        &mut self,
        si: usize,
        sheet: &str,
        d: &Drawing,
        sizes: &Sizes,
    ) -> (Vec<crate::view::drawing::Obj>, Vec<(usize, RangeRef)>) {
        use crate::view::drawing::{Env, sheet_objects};
        let font = self.default_font();
        // (Read whole before the cells are: they are calculated while the objects are drawn.)
        let parts = {
            let theme = self.file.theme_colors();
            self.file
                .sheet(si)
                .map(|ws| crate::view::Parts::of(ws, &theme))
                .unwrap_or_default()
        };
        // The names of the workbook, for a reference that is one (a canvas's `_xlchart.v7.0`).
        let names = self.names();
        let me = std::cell::RefCell::new(&mut *self);
        // (The cells the objects were drawn from: a chart, a control linked to a cell.)
        let reads: std::cell::RefCell<Vec<(usize, RangeRef)>> = Default::default();
        let read = |at: Option<(usize, RangeRef)>| {
            if let Some(at) = at {
                let mut list = reads.borrow_mut();
                if !list.contains(&at) {
                    list.push(at);
                }
            }
        };
        // A reference of a control (`$A$1:$A$5`, `Sheet2!A1:A3`), or a name of one (the
        // sheet's own first): its sheet and its range.
        let resolve = |r: &str| -> Option<(usize, RangeRef)> {
            let mut r = r.trim().trim_start_matches('=');
            if !r.contains('!') && RangeRef::parse(&r.replace('$', "")).is_none() {
                let named = |scope: Option<usize>| {
                    names
                        .iter()
                        .find(|(n, s, _)| *s == scope && n.eq_ignore_ascii_case(r))
                };
                r = named(Some(si)).or_else(|| named(None))?.2.as_str();
                r = r.trim().trim_start_matches('=');
            }
            let (sheet, body) = gridcraft_core::split_sheet(r);
            let at = match sheet {
                Some(s) => me.borrow().sheet_index(s.trim_start_matches("[0]"))?,
                None => si,
            };
            Some((at, RangeRef::parse(&body.replace('$', ""))?))
        };
        let texts = |r: &str| -> Vec<String> {
            read(resolve(r));
            let Some((at, range)) = resolve(r).filter(|(_, g)| g.count() <= 1000) else {
                return Vec::new();
            };
            let Ok(cells) = me.borrow_mut().cells(at, range) else {
                return Vec::new();
            };
            let by: HashMap<(u32, u32), String> = cells
                .into_iter()
                .map(|c| ((c.at.row, c.at.col), c.text))
                .collect();
            range
                .iter()
                .map(|p| by.get(&(p.row, p.col)).cloned().unwrap_or_default())
                .collect()
        };
        let value = |r: &str| -> Option<String> {
            read(resolve(r));
            let (at, range) = resolve(r)?;
            let cells = me
                .borrow_mut()
                .cells(at, RangeRef::cell(range.start))
                .ok()?;
            cells.into_iter().next().map(|c| match c.value {
                Val::Bool(b) => {
                    if b {
                        "TRUE".to_string()
                    } else {
                        "FALSE".to_string()
                    }
                }
                _ => c.text,
            })
        };
        let range = |r: &str| -> Option<Vec<Vec<crate::view::chart::Point>>> {
            use crate::view::chart::Point;
            read(resolve(r));
            let (at, range) = resolve(r).filter(|(_, g)| g.count() <= 100_000)?;
            let cells = me.borrow_mut().cells(at, range).ok()?;
            let by: HashMap<(u32, u32), CellInfo> = cells
                .into_iter()
                .map(|c| ((c.at.row, c.at.col), c))
                .collect();
            Some(
                (range.start.row..=range.end.row)
                    .map(|row| {
                        (range.start.col..=range.end.col)
                            .map(|col| match by.get(&(row, col)) {
                                Some(c) => Point {
                                    number: match c.value {
                                        Val::Num(x) | Val::Date(x) => Some(x),
                                        _ => None,
                                    },
                                    text: c.text.clone(),
                                    format: c.number_format.clone(),
                                },
                                None => Point::default(),
                            })
                            .collect()
                    })
                    .collect(),
            )
        };
        let size = |an: &Anchor| {
            sizes
                .anchor(an)
                .map(|(x, y, x2, y2)| ((x2 - x) * 0.75, (y2 - y) * 0.75))
                .filter(|(w, h)| *w > 0.0 && *h > 0.0)
        };
        let env = Env {
            size: &size,
            texts: &texts,
            value: &value,
            range: &range,
            font,
        };
        let objects = sheet_objects(
            &parts,
            &env,
            d.ids,
            d.images,
            d.controls.and_then(|c| c.get(sheet)),
        );
        (objects, reads.into_inner())
    }
}

/// A sheet drawn ([`Book::sheet_drawn`]), and what drawing it again in part needs.
pub(crate) struct SheetDrawn {
    /// What [`Book::sheet_view`] gives.
    pub sheet: Json,
    /// The cell its objects reach to (the grid is drawn as far).
    pub reach: Option<CellRef>,
    /// It has objects.
    pub objects: bool,
    /// The cells some of them were drawn from (a chart, a control linked to a cell), by sheet.
    pub reads: Vec<(usize, RangeRef)>,
    /// What the conditional formats give the cells (empty for a sheet drawn again in part with
    /// [`Again::cond`]).
    pub cond: HashMap<(u32, u32), super::cond::CondFx>,
    /// Of a sheet drawn again in part with its cells written as text: where the cells drawn
    /// are (row, column), by rows.
    pub present: Vec<(u32, u32)>,
}

/// A cell as [`Book::sheet_drawn`] draws it: a JSON value, or written as JSON text after those
/// before it (`written`).
enum CellOut<'a> {
    Json(Json),
    Text(&'a mut Vec<u8>),
}

impl<'a> CellOut<'a> {
    /// The cell at `row`, `col` written after those in `text` (`[` and the cells, each closed).
    fn text(text: &'a mut Vec<u8>, row: u32, col: u32) -> CellOut<'a> {
        use std::io::Write;
        if text.last() != Some(&b'[') {
            text.push(b',');
        }
        let _ = write!(text, "{{\"r\":{row},\"c\":{col}");
        CellOut::Text(text)
    }

    /// Gives the cell `value` by the name `key` (a name JSON writes as it is).
    fn put<T: serde::Serialize + ?Sized>(&mut self, key: &str, value: &T) {
        match self {
            CellOut::Json(cell) => cell[key] = serde_json::to_value(value).unwrap_or(Json::Null),
            CellOut::Text(text) => {
                text.extend_from_slice(b",\"");
                text.extend_from_slice(key.as_bytes());
                text.extend_from_slice(b"\":");
                let _ = serde_json::to_writer(&mut **text, value);
            }
        }
    }
}

/// What a sheet drawn before is drawn again in part from ([`Book::sheet_drawn`]).
pub(crate) struct Again<'a> {
    /// The cells to draw.
    pub cells: &'a [CellRef],
    /// The `styles`, `formats` and `icons` of the sheet as it was drawn.
    pub styles: &'a [Json],
    pub formats: &'a [Json],
    pub icons: &'a serde_json::Map<String, Json>,
    /// It has objects (which are not drawn again), reaching to the cell `reach`.
    pub objects: bool,
    pub reach: Option<CellRef>,
    /// What the conditional formats give the cells now, when it was worked out already
    /// ([`Book::cond_shown`]).
    pub cond: Option<&'a HashMap<(u32, u32), super::cond::CondFx>>,
    /// Only how the cells look is asked for (they were given other formats, and hold and show
    /// what they did): `cells` is then four numbers for each cell drawn, its row, its column
    /// and the numbers of its style and of its format (`s`, `fm`; 0: none), and what the cells
    /// show is not worked out.
    pub looks: bool,
}

/// What a column of a filter filters by, for the page (`filterColumns`).
fn criterion_view(c: &gridcraft_model::FilterCriterion) -> Json {
    match c {
        gridcraft_model::FilterCriterion::Values { values, blanks } => {
            json!({ "values": values, "blanks": blanks })
        }
        gridcraft_model::FilterCriterion::Custom { a, b, and } => {
            json!({ "custom": { "a": [a.0, a.1], "b": b.as_ref().map(|b| json!([b.0, b.1])), "and": and } })
        }
        gridcraft_model::FilterCriterion::Top10 {
            bottom,
            percent,
            count,
        } => {
            json!({ "top": { "bottom": bottom, "percent": percent, "count": count } })
        }
        // By a color (`#RRGGBB`; null: no fill, the automatic font color)
        // or an icon (its set and its number from 0; null: no icon).
        gridcraft_model::FilterCriterion::FillColor(c) => json!({ "fill": match c {
                gridcraft_model::Color::Rgb(rgb) => json!(format!("#{rgb:06X}")),
                _ => Json::Null,
            } }),
        gridcraft_model::FilterCriterion::FontColor(c) => json!({ "font": match c {
                gridcraft_model::Color::Rgb(rgb) => json!(format!("#{rgb:06X}")),
                _ => Json::Null,
            } }),
        gridcraft_model::FilterCriterion::Icon { set, id } => {
            json!({ "icon": id.map(|i| json!({ "set": set, "index": i })) })
        }
        _ => json!({ "other": true }),
    }
}

/// The CSS and the number in the sheet's `formats` of each format met, worked out once: by
/// [`super::snapshot::style_hash`], the formats of a bucket compared themselves.
#[derive(Default)]
struct StyleCache {
    css: HashMap<(u64, &'static str), Vec<(Style, String)>>,
    formats: HashMap<u64, Vec<(Style, usize)>>,
}

impl StyleCache {
    fn css(
        &mut self,
        style: &Style,
        kind: &'static str,
        make: impl FnOnce(&Style) -> String,
    ) -> String {
        let bucket = self
            .css
            .entry((super::snapshot::style_hash(style), kind))
            .or_default();
        if let Some((_, css)) = bucket.iter().find(|(s, _)| s == style) {
            return css.clone();
        }
        let css = make(style);
        bucket.push((style.clone(), css.clone()));
        css
    }

    fn format(&mut self, style: &Style, make: &mut impl FnMut(&Style) -> usize) -> usize {
        let bucket = self
            .formats
            .entry(super::snapshot::style_hash(style))
            .or_default();
        if let Some((_, i)) = bucket.iter().find(|(s, _)| s == style) {
            return *i;
        }
        let i = make(style);
        bucket.push((style.clone(), i));
        i
    }
}

/// The cells a sheet is drawn over before its objects: those it uses (A1 when none), with its
/// merged cells, drawn even when they are empty ([`Book::sheet_drawn`], [`Book::sheet_pages`]).
fn drawn_used(info: &SheetInfo) -> RangeRef {
    let mut used = info
        .used_range
        .unwrap_or(RangeRef::cell(CellRef::new(0, 0)));
    for m in info.merged.iter().filter_map(|m| RangeRef::parse(m)) {
        used = used.union(&m);
    }
    used
}
