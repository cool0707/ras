//! The shapes of 挿入 > 図形, as Excel's gallery groups them: each with its name and its icon,
//! the outline of its preset geometry (`a:prstGeom`, drawn by spreadsheet-core) in a box of 20.

use std::fmt::Write as _;
use std::sync::OnceLock;

use serde_json::{Value as Json, json};
use umya_spreadsheet::drawingml::geometry as geom;
use umya_spreadsheet::tree::Tree;

use super::default_names::preset_names;

/// The kinds of Excel's 挿入 > 図形 by its groups: [heading (ja, en), kinds].
const GROUPS: &[((&str, &str), &[&str])] = &[
    (
        ("線", "Lines"),
        &[
            "line",
            "arrow",
            "doubleArrow",
            "elbowConnector",
            "elbowArrow",
            "elbowDoubleArrow",
            "curvedConnector",
            "curvedArrow",
            "curvedDoubleArrow",
            "curve",
            "freeform",
            "scribble",
        ],
    ),
    (
        ("四角形", "Rectangles"),
        &[
            "rect",
            "roundRect",
            "snip1Rect",
            "snip2SameRect",
            "snip2DiagRect",
            "snipRoundRect",
            "round1Rect",
            "round2SameRect",
            "round2DiagRect",
        ],
    ),
    (
        ("基本図形", "Basic Shapes"),
        &[
            "textBox",
            "verticalTextBox",
            "ellipse",
            "triangle",
            "rtTriangle",
            "parallelogram",
            "trapezoid",
            "diamond",
            "pentagon",
            "hexagon",
            "heptagon",
            "octagon",
            "decagon",
            "dodecagon",
            "pie",
            "chord",
            "teardrop",
            "frame",
            "halfFrame",
            "corner",
            "diagStripe",
            "plus",
            "plaque",
            "can",
            "cube",
            "bevel",
            "donut",
            "noSmoking",
            "blockArc",
            "foldedCorner",
            "smileyFace",
            "heart",
            "lightningBolt",
            "sun",
            "moon",
            "cloud",
            "arc",
            "bracketPair",
            "bracePair",
            "leftBracket",
            "rightBracket",
            "leftBrace",
            "rightBrace",
        ],
    ),
    (
        ("ブロック矢印", "Block Arrows"),
        &[
            "rightArrow",
            "leftArrow",
            "upArrow",
            "downArrow",
            "leftRightArrow",
            "upDownArrow",
            "quadArrow",
            "leftRightUpArrow",
            "bentArrow",
            "uturnArrow",
            "leftUpArrow",
            "bentUpArrow",
            "curvedRightArrow",
            "curvedLeftArrow",
            "curvedUpArrow",
            "curvedDownArrow",
            "stripedRightArrow",
            "notchedRightArrow",
            "homePlate",
            "chevron",
            "rightArrowCallout",
            "downArrowCallout",
            "leftArrowCallout",
            "upArrowCallout",
            "leftRightArrowCallout",
            "quadArrowCallout",
            "circularArrow",
        ],
    ),
    (
        ("数式図形", "Equation Shapes"),
        &[
            "mathPlus",
            "mathMinus",
            "mathMultiply",
            "mathDivide",
            "mathEqual",
            "mathNotEqual",
        ],
    ),
    (
        ("フローチャート", "Flowchart"),
        &[
            "flowChartProcess",
            "flowChartAlternateProcess",
            "flowChartDecision",
            "flowChartInputOutput",
            "flowChartPredefinedProcess",
            "flowChartInternalStorage",
            "flowChartDocument",
            "flowChartMultidocument",
            "flowChartTerminator",
            "flowChartPreparation",
            "flowChartManualInput",
            "flowChartManualOperation",
            "flowChartConnector",
            "flowChartOffpageConnector",
            "flowChartPunchedCard",
            "flowChartPunchedTape",
            "flowChartSummingJunction",
            "flowChartOr",
            "flowChartCollate",
            "flowChartSort",
            "flowChartExtract",
            "flowChartMerge",
            "flowChartOnlineStorage",
            "flowChartDelay",
            "flowChartMagneticTape",
            "flowChartMagneticDisk",
            "flowChartMagneticDrum",
            "flowChartDisplay",
        ],
    ),
    (
        ("星とリボン", "Stars and Banners"),
        &[
            "irregularSeal1",
            "irregularSeal2",
            "star4",
            "star5",
            "star6",
            "star7",
            "star8",
            "star10",
            "star12",
            "star16",
            "star24",
            "star32",
            "ribbon2",
            "ribbon",
            "ellipseRibbon2",
            "ellipseRibbon",
            "verticalScroll",
            "horizontalScroll",
            "wave",
            "doubleWave",
        ],
    ),
    (
        ("吹き出し", "Callouts"),
        &[
            "wedgeRectCallout",
            "wedgeRoundRectCallout",
            "wedgeEllipseCallout",
            "cloudCallout",
            "borderCallout1",
            "borderCallout2",
            "borderCallout3",
            "accentCallout1",
            "accentCallout2",
            "accentCallout3",
            "callout1",
            "callout2",
            "callout3",
            "accentBorderCallout1",
            "accentBorderCallout2",
            "accentBorderCallout3",
        ],
    ),
];

/// The names (as Excel's gallery shows them) and icons of the kinds that are not preset
/// geometries of their own: the text boxes, the connectors and the freeforms (drawn point by
/// point on the grid; `freeform` edits).
const OWN: &[(&str, &str, &str, &str)] = &[
    (
        "textBox",
        "テキスト ボックス",
        "Text Box",
        r#"<rect x="3" y="3.5" width="14" height="13"/><path d="M7 7h6M10 7v7"/>"#,
    ),
    (
        "verticalTextBox",
        "縦書きテキスト ボックス",
        "Vertical Text Box",
        r#"<rect x="3" y="3" width="14" height="14"/><path d="M13 6h-4M11 6v6M6 6v6"/>"#,
    ),
    (
        "curve",
        "曲線",
        "Curve",
        r#"<path d="M3 15C5 4 8 4 10 10s5 6 7-5"/>"#,
    ),
    (
        "freeform",
        "フリーフォーム: 図形",
        "Freeform: Shape",
        r#"<path d="M3 16 6 6l5 4 2-6c1 2 2 3 4 4l-3 8z"/>"#,
    ),
    (
        "scribble",
        "フリーフォーム: フリーハンド",
        "Freeform: Scribble",
        r#"<path d="M3 13c2-6 4-8 5-6s-3 7 0 7 3-9 6-9 0 8 2 8 1-3 1-3"/>"#,
    ),
    ("line", "直線", "Line", r#"<path d="M3.5 16.5 16.5 3.5"/>"#),
    (
        "arrow",
        "線矢印",
        "Line Arrow",
        r#"<path d="M3.5 16.5 16 4"/><path d="M11 4h5v5"/>"#,
    ),
    (
        "doubleArrow",
        "線矢印: 双方向",
        "Line Arrow: Double",
        r#"<path d="M4 16 16 4"/><path d="M11 4h5v5M4 11v5h5"/>"#,
    ),
    (
        "elbowConnector",
        "コネクタ: カギ線",
        "Connector: Elbow",
        r#"<path d="M3 16h7V4h7"/>"#,
    ),
    (
        "elbowArrow",
        "コネクタ: カギ線矢印",
        "Connector: Elbow Arrow",
        r#"<path d="M3 16h7V4h7"/><path d="m14 1.5 3 2.5-3 2.5"/>"#,
    ),
    (
        "elbowDoubleArrow",
        "コネクタ: カギ線双方向矢印",
        "Connector: Elbow Double-Arrow",
        r#"<path d="M3 16h7V4h7"/><path d="m14 1.5 3 2.5-3 2.5M6 13.5 3 16l3 2.5"/>"#,
    ),
    (
        "curvedConnector",
        "コネクタ: 曲線",
        "Connector: Curved",
        r#"<path d="M3 16C11 16 9 4 17 4"/>"#,
    ),
    (
        "curvedArrow",
        "コネクタ: 曲線矢印",
        "Connector: Curved Arrow",
        r#"<path d="M3 16C11 16 9 4 17 4"/><path d="m14 1.5 3 2.5-3 2.5"/>"#,
    ),
    (
        "curvedDoubleArrow",
        "コネクタ: 曲線双方向矢印",
        "Connector: Curved Double-Arrow",
        r#"<path d="M3 16C11 16 9 4 17 4"/><path d="m14 1.5 3 2.5-3 2.5M6 13.5 3 16l3 2.5"/>"#,
    ),
];

/// The box (width, height) a kind is drawn in for its icon, as Excel's gallery draws it: most
/// square, some wide or tall.
fn icon_box(kind: &str) -> (f64, f64) {
    match kind {
        "rightArrow"
        | "leftArrow"
        | "leftRightArrow"
        | "stripedRightArrow"
        | "notchedRightArrow"
        | "ribbon"
        | "ribbon2"
        | "ellipseRibbon"
        | "ellipseRibbon2"
        | "wave"
        | "doubleWave"
        | "horizontalScroll"
        | "flowChartTerminator" => (16.0, 9.0),
        "upArrow" | "downArrow" | "upDownArrow" => (9.0, 16.0),
        "leftBracket" | "rightBracket" | "leftBrace" | "rightBrace" => (6.0, 16.0),
        "upArrowCallout" | "downArrowCallout" | "verticalScroll" | "can" => (12.0, 16.0),
        k if k.starts_with("flowChart")
            && !matches!(
                k,
                "flowChartConnector"
                    | "flowChartSummingJunction"
                    | "flowChartOr"
                    | "flowChartCollate"
                    | "flowChartSort"
                    | "flowChartExtract"
                    | "flowChartMerge"
                    | "flowChartOffpageConnector"
                    | "flowChartMagneticDisk"
            ) =>
        {
            (16.0, 11.0)
        }
        k if k.contains("Rect")
            || k.contains("Callout")
            || k == "rect"
            || k == "parallelogram"
            || k == "trapezoid"
            || k == "homePlate"
            || k == "leftRightArrowCallout"
            || k == "bracketPair"
            || k == "bracePair"
            || k == "ellipse" =>
        {
            (16.0, 12.0)
        }
        _ => (15.0, 15.0),
    }
}

/// The adjust values a kind's icon is drawn with where Excel's gallery draws its corners larger
/// than a new shape has them (else the shape's own).
fn icon_adjusts(kind: &str) -> &'static str {
    match kind {
        "roundRect" => r#"<gd name="adj" fmla="val 30000"/>"#,
        "snip1Rect" | "round1Rect" => r#"<gd name="adj" fmla="val 35000"/>"#,
        "snip2SameRect" | "round2SameRect" | "round2DiagRect" => {
            r#"<gd name="adj1" fmla="val 35000"/>"#
        }
        "snip2DiagRect" => r#"<gd name="adj2" fmla="val 35000"/>"#,
        "snipRoundRect" => {
            r#"<gd name="adj1" fmla="val 30000"/><gd name="adj2" fmla="val 35000"/>"#
        }
        _ => "",
    }
}

/// The number Excel's gallery writes in the icon of a polygon or a star of many points.
fn icon_number(kind: &str) -> Option<&'static str> {
    Some(match kind {
        "heptagon" => "7",
        "octagon" | "star8" => "8",
        "decagon" | "star10" => "10",
        "dodecagon" | "star12" => "12",
        "star16" => "16",
        "star24" => "24",
        "star32" => "32",
        _ => return None,
    })
}

/// The icon of a preset geometry: the outlines of its paths that are drawn (a callout's line
/// too, which goes out of the shape's box), as large as fits in a box of 20 with a margin.
fn preset_icon(prst: &str) -> Option<String> {
    let (w, h) = icon_box(prst);
    let av = Tree::read(
        format!("<prstGeom><avLst>{}</avLst></prstGeom>", icon_adjusts(prst)).as_bytes(),
    );
    let g = geom::preset(prst, av.as_ref().and_then(Tree::top), w, h)?;
    // (A callout without a border is drawn with its box, as Excel's gallery draws it; other
    // filled paths that are not drawn, a bracket's, are not.)
    let boxed = prst.starts_with("callout") || prst.starts_with("accentCallout");
    let drawn: Vec<_> = g
        .paths
        .iter()
        .filter(|p| (p.stroke || (boxed && p.fill == geom::Fill::Norm)) && !p.d.is_empty())
        .collect();
    let (mut x0, mut y0, mut x1, mut y1) = (0.0_f64, 0.0_f64, w, h);
    for &(x, y) in drawn.iter().flat_map(|p| &p.points) {
        (x0, y0, x1, y1) = (x0.min(x), y0.min(y), x1.max(x), y1.max(y));
    }
    let scale = (16.0 / (x1 - x0).max(1.0))
        .min(16.0 / (y1 - y0).max(1.0))
        .min(1.2);
    let (dx, dy) = (
        10.0 - (x0 + x1) / 2.0 * scale,
        10.0 - (y0 + y1) / 2.0 * scale,
    );
    let round = |v: f64| (v * 1000.0).round() / 1000.0;
    let mut out = format!(
        r#"<g transform="translate({} {}) scale({})">"#,
        round(dx),
        round(dy),
        round(scale)
    );
    for p in drawn {
        let _ = write!(
            out,
            r#"<path d="{}" vector-effect="non-scaling-stroke"/>"#,
            p.d
        );
    }
    out.push_str("</g>");
    if let Some(n) = icon_number(prst) {
        let _ = write!(
            out,
            r#"<text x="10" y="10" dy=".35em" text-anchor="middle" font-size="{}" fill="currentColor" stroke="none">{n}</text>"#,
            if n.len() > 1 { 5 } else { 6 }
        );
    }
    Some(out)
}

/// The groups of 挿入 > 図形: `[[heading ja, heading en, [[kind, name ja, name en, icon]]]]`,
/// the icon the inside of an SVG of 20 × 20 drawn with lines.
pub(crate) fn shape_menu() -> &'static str {
    static MENU: OnceLock<String> = OnceLock::new();
    MENU.get_or_init(|| {
        let groups: Vec<Json> = GROUPS
            .iter()
            .map(|((ja, en), kinds)| {
                let items: Vec<Json> = kinds
                    .iter()
                    .filter_map(|&kind| {
                        if let Some(&(_, ja, en, icon)) = OWN.iter().find(|o| o.0 == kind) {
                            return Some(json!([kind, ja, en, icon]));
                        }
                        let (ja, en) = preset_names(kind)?;
                        Some(json!([kind, ja, en, preset_icon(kind)?]))
                    })
                    .collect();
                json!([ja, en, items])
            })
            .collect();
        serde_json::to_string(&groups).unwrap_or_else(|_| "[]".into())
    })
}

/// The definitions of the preset shapes (their adjust values, guides and paths, as
/// `previews.zip` has them: `tools/make_handles.py`), which the page draws a shape being put
/// with: JSON compressed with zlib, in base64 (the page reads it with `DecompressionStream`
/// when a shape is first drawn).
pub(crate) fn shape_previews() -> &'static str {
    static P: OnceLock<String> = OnceLock::new();
    P.get_or_init(|| {
        let read = || -> Option<String> {
            let mut zip =
                zip::ZipArchive::new(std::io::Cursor::new(&include_bytes!("previews.zip")[..]))
                    .ok()?;
            let mut json = Vec::new();
            std::io::Read::read_to_end(&mut zip.by_name("previews.json").ok()?, &mut json).ok()?;
            let mut z = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::best());
            std::io::Write::write_all(&mut z, &json).ok()?;
            Some(super::drawing::base64(&z.finish().ok()?))
        };
        read().unwrap_or_default()
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_previews_are_there_for_every_preset_of_the_menu() {
        use base64::Engine as _;
        let packed = base64::engine::general_purpose::STANDARD
            .decode(shape_previews())
            .unwrap();
        let mut json = String::new();
        std::io::Read::read_to_string(&mut flate2::read::ZlibDecoder::new(&packed[..]), &mut json)
            .unwrap();
        let defs: Json = serde_json::from_str(&json).unwrap();
        for kind in GROUPS.iter().flat_map(|g| g.1.iter()) {
            if OWN.iter().any(|o| o.0 == *kind) {
                continue;
            }
            assert!(
                defs[kind]["path"].as_array().is_some_and(|p| !p.is_empty()),
                "{kind}"
            );
        }
        for prst in [
            "line",
            "straightConnector1",
            "bentConnector3",
            "curvedConnector3",
        ] {
            assert!(defs[prst]["path"].is_array(), "{prst}");
        }
    }

    #[test]
    fn every_kind_of_the_menu_has_a_name_and_an_icon_and_can_be_put() {
        let menu: Json = serde_json::from_str(shape_menu()).unwrap();
        let listed: usize = GROUPS.iter().map(|g| g.1.len()).sum();
        let items: Vec<&Json> = menu
            .as_array()
            .unwrap()
            .iter()
            .flat_map(|g| g[2].as_array().unwrap())
            .collect();
        assert_eq!(items.len(), listed, "a kind without a name or an icon");
        for item in items {
            let kind = item[0].as_str().unwrap();
            assert!(item[3].as_str().unwrap().contains("<path"), "{kind}");
            // (曲線 and フリーハンド are drawn as freeforms.)
            let put = if matches!(kind, "curve" | "scribble") {
                "freeform"
            } else {
                kind
            };
            assert!(
                crate::patch::shape_base(put).is_some(),
                "{kind} cannot be put"
            );
        }
    }
}
