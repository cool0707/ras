//! What the workbook model does not hold of how a sheet is printed (`PageExtra`): 簡易印刷, the
//! notes and the errors, the headers and footers of the first and the even pages, and the
//! pictures of headers and footers. The pictures are shapes of a VML drawing of the sheet's
//! (`legacyDrawingHF`), named after their section (`LH`, `CFFIRST`, as Excel 2021 names them),
//! each with its image as a part of its own (`xl/media`).

use std::collections::HashMap;

use super::insert::{Sheet, idmap, place, relative, rid_attr, tree};
use super::scan::{self, Edits};
use super::setup::{HEADER_KINDS, HeaderPicture, PageExtra, PictureChange, split_header};
use super::{Pack, Result, WORKBOOK};

const VML_TYPE: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";

/// The picture shape type, as Excel writes it.
const PICTURE_SHAPETYPE: &str = "<v:shapetype id=\"_x0000_t75\" coordsize=\"21600,21600\" o:spt=\"75\"\n  o:preferrelative=\"t\" path=\"m@4@5l@4@11@9@11@9@5xe\" filled=\"f\" stroked=\"f\">\n  <v:stroke joinstyle=\"miter\"/>\n  <v:formulas>\n   <v:f eqn=\"if lineDrawn pixelLineWidth 0\"/>\n   <v:f eqn=\"sum @0 1 0\"/>\n   <v:f eqn=\"sum 0 0 @1\"/>\n   <v:f eqn=\"prod @2 1 2\"/>\n   <v:f eqn=\"prod @3 21600 pixelWidth\"/>\n   <v:f eqn=\"prod @3 21600 pixelHeight\"/>\n   <v:f eqn=\"sum @0 0 1\"/>\n   <v:f eqn=\"prod @6 1 2\"/>\n   <v:f eqn=\"prod @7 21600 pixelWidth\"/>\n   <v:f eqn=\"sum @8 21600 0\"/>\n   <v:f eqn=\"prod @7 21600 pixelHeight\"/>\n   <v:f eqn=\"sum @10 21600 0\"/>\n  </v:formulas>\n  <v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/>\n  <o:lock v:ext=\"edit\" aspectratio=\"t\"/>\n </v:shapetype>";

/// A shape of the drawing: its section, where it is in the drawing, its picture.
struct Shape {
    span: std::ops::Range<usize>,
    picture: HeaderPicture,
    relid: String,
}

/// A length of a VML style (`60pt`, `80px`, `1in`) in points.
fn points(text: &str) -> Option<f64> {
    let t = text.trim();
    let (n, k) = if let Some(n) = t.strip_suffix("pt") {
        (n, 1.0)
    } else if let Some(n) = t.strip_suffix("px") {
        (n, 0.75)
    } else if let Some(n) = t.strip_suffix("in") {
        (n, 72.0)
    } else if let Some(n) = t.strip_suffix("cm") {
        (n, 72.0 / 2.54)
    } else if let Some(n) = t.strip_suffix("mm") {
        (n, 72.0 / 25.4)
    } else {
        (t, 0.75)
    };
    n.trim().parse::<f64>().ok().map(|v| v * k)
}

/// The shapes of a VML drawing of headers and footers, their images read by `image` (the
/// relationship's id → the image's bytes).
fn shapes(doc: &str, image: &mut dyn FnMut(&str) -> Option<Vec<u8>>) -> Vec<Shape> {
    let mut out = Vec::new();
    let mut open: Option<(usize, HeaderPicture, String)> = None;
    for t in scan::tags(doc, 0) {
        match (t.local(), t.is_close()) {
            ("shape", false) => {
                let at = t.attr("id").unwrap_or_default();
                let style = t.attr("style").unwrap_or_default();
                let size = |key: &str| {
                    style.split(';').find_map(|kv| {
                        let (k, v) = kv.split_once(':')?;
                        (k.trim() == key).then(|| points(v)).flatten()
                    })
                };
                let picture = HeaderPicture {
                    at,
                    title: String::new(),
                    width: size("width").unwrap_or(0.0),
                    height: size("height").unwrap_or(0.0),
                    data: Vec::new(),
                };
                if t.is_empty() {
                    continue;
                }
                open = Some((t.start, picture, String::new()));
            }
            ("imagedata", false) => {
                if let Some((_, p, relid)) = open.as_mut() {
                    *relid = t
                        .attr("o:relid")
                        .or_else(|| t.attr("r:id"))
                        .unwrap_or_default();
                    p.title = t.attr("o:title").unwrap_or_default();
                }
            }
            ("shape", true) => {
                if let Some((start, mut picture, relid)) = open.take() {
                    picture.data = image(&relid).unwrap_or_default();
                    out.push(Shape {
                        span: start..t.end,
                        picture,
                        relid,
                    });
                }
            }
            _ => {}
        }
    }
    out
}

/// A picture as the drawing has it.
fn shape_xml(spid: u32, z: usize, relid: &str, p: &HeaderPicture) -> String {
    format!(
        "<v:shape id=\"{}\" o:spid=\"_x0000_s{spid}\" type=\"#_x0000_t75\"\n  style='position:absolute;margin-left:0;margin-top:0;width:{}pt;height:{}pt;\n  z-index:{z}'>\n  <v:imagedata o:relid=\"{relid}\" o:title=\"{}\"/>\n  <o:lock v:ext=\"edit\" rotation=\"t\"/>\n </v:shape>",
        p.at,
        round(p.width),
        round(p.height),
        scan::escape(&p.title)
    )
}

fn round(v: f64) -> f64 {
    (v * 100.0).round() / 100.0
}

/// The file with the pictures of sheet `sheet`'s headers and footers put or taken away.
pub(super) fn set_pictures(
    bytes: &[u8],
    sheet: &str,
    changes: &[(String, Option<PictureChange>)],
) -> Result<Vec<u8>> {
    let mut s = Sheet::open(bytes, sheet)?;
    let sdoc = s.doc.clone();
    let root = tree(&sdoc, &s.part)?;
    let p = scan::prefix(root.name);
    let mut sheet_edits = Edits::default();
    // The drawing the sheet has, if any.
    let found = root.child("legacyDrawingHF").and_then(|el| {
        let id = el.attr(&sdoc, "r:id").or_else(|| {
            scan::attrs(&sdoc, el.open.clone())
                .into_iter()
                .find(|(k, _)| scan::local(k) == "id")
                .map(|(_, v)| sdoc[v].to_string())
        })?;
        Some((el, id))
    });
    let rels = s.rels()?;
    let vml_part = found.as_ref().and_then(|(_, id)| {
        rels.iter()
            .find(|r| r.0 == *id && r.1.ends_with("/vmlDrawing"))
            .map(|r| r.2.clone())
    });
    let (mut doc, part) = match &vml_part {
        Some(part) => (s.text(part)?.unwrap_or_default(), part.clone()),
        None => {
            // A drawing of its own, its shapes numbered in a block of 1024 no other has.
            let vmls: Vec<String> = s
                .pack
                .names()
                .iter()
                .filter(|n| n.to_ascii_lowercase().ends_with(".vml"))
                .cloned()
                .collect();
            let mut block = 0;
            for n in vmls {
                if let Some(doc) = s.pack.text(&n)? {
                    block = idmap(&doc).into_iter().fold(block, u32::max);
                }
            }
            let doc = format!(
                "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"\n xmlns:o=\"urn:schemas-microsoft-com:office:office\"\n xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n <o:shapelayout v:ext=\"edit\">\n  <o:idmap v:ext=\"edit\" data=\"{}\"/>\n </o:shapelayout>{PICTURE_SHAPETYPE}</xml>",
                block + 1
            );
            (doc, s.free("xl/drawings/vmlDrawing", ".vml"))
        }
    };
    let vml_rels = s.rels_of(&part)?;
    let mut image = |relid: &str| -> Option<Vec<u8>> {
        let _ = relid;
        None
    };
    let now = shapes(&doc, &mut image);
    // Taken away: the shapes of the sections changed (their images' relationships too, when
    // no other shape uses them).
    let mut edits = Edits::default();
    let mut gone: Vec<String> = Vec::new();
    for shape in &now {
        if changes.iter().any(|(at, _)| *at == shape.picture.at) {
            edits.replace(shape.span.clone(), "");
            gone.push(shape.relid.clone());
        }
    }
    let kept: Vec<&Shape> = now
        .iter()
        .filter(|sh| !changes.iter().any(|(at, _)| *at == sh.picture.at))
        .collect();
    let mut unused: std::collections::HashSet<String> = gone
        .into_iter()
        .filter(|id| !kept.iter().any(|k| k.relid == *id))
        .collect();
    // Put: each picture an image of its own.
    let block = idmap(&doc).first().copied().unwrap_or(1);
    let used: Vec<u32> = scan::tags(&doc, 0)
        .filter(|t| t.local() == "shape" && !t.is_close())
        .filter_map(|t| t.attr("o:spid"))
        .filter_map(|id| id.trim_start_matches("_x0000_s").parse().ok())
        .collect();
    let mut next = used
        .iter()
        .copied()
        .max()
        .unwrap_or(block * 1024)
        .max(block * 1024)
        + 1;
    let mut added = String::new();
    let mut z = kept.len();
    for (at, change) in changes {
        let Some(change) = change else {
            continue;
        };
        let info = super::drawing::picture_info(&change.picture.data);
        let ext = info.map_or("png", |i| i.0);
        let kind = info.map_or("image/png", |i| i.1);
        let media = s.free("xl/media/image", &format!(".{ext}"));
        s.put_bytes(&media, change.picture.data.clone());
        s.content_type(None, Some(ext), kind)?;
        let relid = s.add_rel_of(&part, "image", &relative(&part, &media), false)?;
        z += 1;
        let picture = HeaderPicture {
            at: at.clone(),
            ..change.picture.clone()
        };
        added.push_str(&shape_xml(next, z, &relid, &picture));
        next += 1;
    }
    // (The relationships of `vml_rels` that no shape uses any more.)
    unused.retain(|id| vml_rels.iter().any(|r| r.0 == *id));
    let close = doc.rfind("</xml>").unwrap_or(doc.len());
    edits.insert(close, added);
    doc = edits.apply(&doc);
    let left = scan::tags(&doc, 0).any(|t| t.local() == "shape" && !t.is_close());
    if !unused.is_empty() {
        let targets: Vec<String> = vml_rels
            .iter()
            .filter(|r| unused.contains(&r.0))
            .map(|r| r.2.clone())
            .collect();
        s.remove_rels_of(&part, &unused)?;
        // (An image no other relationship of the file points at goes.)
        let all: Vec<String> = s
            .pack
            .names()
            .iter()
            .filter(|n| n.ends_with(".rels"))
            .cloned()
            .collect();
        for t in targets {
            let file = t.rsplit('/').next().unwrap_or(&t).to_string();
            let mut used = false;
            for n in &all {
                used |= s.text(n)?.is_some_and(|d| d.contains(&file));
            }
            if !used {
                s.remove(&t);
            }
        }
    }
    if left {
        s.put(&part, doc);
        if found.is_none() {
            let id = s.add_rel("vmlDrawing", &relative(&s.part.clone(), &part), false)?;
            s.content_type(None, Some("vml"), VML_TYPE)?;
            sheet_edits.insert(
                place(&root, "legacyDrawingHF"),
                format!("<{p}legacyDrawingHF {}/>", rid_attr(&sdoc, &root, &id)),
            );
        }
    } else if let Some((el, id)) = &found {
        // Nothing left: the drawing goes.
        sheet_edits.replace(el.span(), "");
        let ids: std::collections::HashSet<String> = [id.clone()].into_iter().collect();
        let owner = s.part.clone();
        s.remove_rels_of(&owner, &ids)?;
        let rels_of_vml = ras_ovba::package::rels_part_for(&part);
        s.remove(&rels_of_vml);
        s.remove(&part);
    }
    let out = if sheet_edits.is_empty() {
        None
    } else {
        Some(sheet_edits.apply(&sdoc))
    };
    s.finish(out)
}

/// [`PageExtra`] of the sheets of the file that have something other than the defaults (by
/// name).
pub(crate) fn page_extras(bytes: &[u8]) -> Result<HashMap<String, PageExtra>> {
    let mut pack = Pack::open(bytes)?;
    let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "xl/workbook.xml がありません",
        "xl/workbook.xml is missing"
    ))?;
    let mut out = HashMap::new();
    for (name, part) in super::sheet_parts(&mut pack, &workbook)? {
        let Some(found) = pack.find(&part) else {
            continue;
        };
        let Some(doc) = pack.text(&found)? else {
            continue;
        };
        let tail = &doc[doc.rfind("</sheetData>").unwrap_or(0)..];
        let worth = [
            "draft=",
            "cellComments=",
            "errors=",
            "differentFirst",
            "differentOddEven",
            "scaleWithDoc",
            "alignWithMargins",
            "evenHeader",
            "evenFooter",
            "firstHeader",
            "firstFooter",
            "legacyDrawingHF",
        ];
        if !worth.iter().any(|w| tail.contains(w)) {
            continue;
        }
        let Some(root) = scan::tree(&doc, &["sheetData", "extLst"]) else {
            continue;
        };
        let mut x = PageExtra::default();
        let on = |v: Option<String>| v.is_some_and(|v| v == "1" || v == "true");
        let off = |v: Option<String>| v.is_some_and(|v| v == "0" || v == "false");
        if let Some(ps) = root.child("pageSetup") {
            x.draft = on(ps.attr(&doc, "draft"));
            if let Some(c) = ps.attr(&doc, "cellComments") {
                x.comments = c;
            }
            if let Some(c) = ps.attr(&doc, "errors") {
                x.errors = c;
            }
        }
        if let Some(hf) = root.child("headerFooter") {
            x.different_first = on(hf.attr(&doc, "differentFirst"));
            x.different_odd_even = on(hf.attr(&doc, "differentOddEven"));
            x.scale_with_doc = !off(hf.attr(&doc, "scaleWithDoc"));
            x.align_with_margins = !off(hf.attr(&doc, "alignWithMargins"));
            let text = |name: &str| {
                hf.child(name)
                    .map(|e| split_header(&scan::unescape(&doc[e.inner.clone()])))
                    .unwrap_or_default()
            };
            x.even_header = text(HEADER_KINDS[2].0);
            x.even_footer = text(HEADER_KINDS[3].0);
            x.first_header = text(HEADER_KINDS[4].0);
            x.first_footer = text(HEADER_KINDS[5].0);
        }
        if let Some(el) = root.child("legacyDrawingHF") {
            let id = scan::attrs(&doc, el.open.clone())
                .into_iter()
                .find(|(k, _)| scan::local(k) == "id")
                .map(|(_, v)| doc[v].to_string())
                .unwrap_or_default();
            let rels = pack.rels(&found)?;
            if let Some(vml) = rels.iter().find(|r| r.0 == id).map(|r| r.2.clone())
                && let Some(vdoc) = pack.find(&vml).and_then(|v| pack.text(&v).ok().flatten())
            {
                let vrels = pack.rels(&vml)?;
                let mut image = |relid: &str| {
                    let target = vrels.iter().find(|r| r.0 == relid)?.2.clone();
                    let name = pack.find(&target)?;
                    pack.bytes(&name).ok().flatten()
                };
                x.pictures = shapes(&vdoc, &mut image)
                    .into_iter()
                    .map(|s| s.picture)
                    .filter(|p| !p.data.is_empty())
                    .collect();
            }
        }
        if x != PageExtra::default() {
            out.insert(name, x);
        }
    }
    Ok(out)
}
