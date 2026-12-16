//! Shapes, text boxes, lines and pictures put on a sheet as Excel's 挿入 > 図 puts them: the
//! shapes an edit can name, and what a picture is (its type and size). The workbook's model puts
//! them and moves, sizes, formats and deletes the objects of a sheet's drawing.

use super::Result;
use crate::book::view::Sizes;

/// The largest box of an object (px).
pub(super) const MAX_SIZE: f64 = 100_000.0;

/// The shapes that can be put on a sheet besides the preset geometries (`rect`, `ellipse`, ...
/// of [`preset_name`]): the kind, and the name Excel gives a new one (followed by its number).
/// `textBox` is a rectangle with `txBox` (`verticalTextBox` with its text written down);
/// `freeform` a shape of the path drawn (曲線, フリーフォーム, フリーハンド); the others are the
/// connectors of 挿入 > 図形 > 線 (spreadsheet-core's `CONNECTORS`).
pub(super) const SHAPES: [(&str, &str); 33] = [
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
    ("verticalTextBox", "テキスト ボックス"),
    ("freeform", "フリーフォーム: 図形"),
    ("line", "直線コネクタ"),
    ("arrow", "直線矢印コネクタ"),
    ("doubleArrow", "直線矢印コネクタ"),
    ("elbowConnector", "コネクタ: カギ線"),
    ("elbowArrow", "コネクタ: カギ線"),
    ("elbowDoubleArrow", "コネクタ: カギ線"),
    ("curvedConnector", "コネクタ: 曲線"),
    ("curvedArrow", "コネクタ: 曲線"),
    ("curvedDoubleArrow", "コネクタ: 曲線"),
];

// ---------------------------------------------------------------------------- where it goes

thread_local! {
    /// The sizes of the rows and columns of the sheets of the workbook an edit is made with
    /// ([`with_sizes`]), by their names.
    static SIZES: std::cell::RefCell<Option<Vec<(String, Sizes)>>> = const { std::cell::RefCell::new(None) };
}

// ---------------------------------------------------------------------------- the drawing

// ---------------------------------------------------------------------------- shapes

/// The name Excel gives a shape of the preset geometry `prst` (those of `Shapes.AddShape`
/// and of 挿入 > 図形), followed by its number.
pub(super) fn preset_name(prst: &str) -> Option<&'static str> {
    crate::view::default_names::preset_names(prst).map(|(ja, _)| ja)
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
