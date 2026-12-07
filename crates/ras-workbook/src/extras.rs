//! What `ras book dump` and `ras book diff` show of a sheet besides its cells and the rules on
//! them: the hyperlinks of its cells, its drawing objects and controls (by the names `ras book
//! edit`'s `object` and `find` take), how its window shows it (frozen panes, zoom, gridlines,
//! headings, view), its outline (the groups of its rows and columns) and its protection; and the
//! other workbooks the workbook links to. Each is an
//! [`Item`] with a key to compare it by (`diff`), a line of text and its JSON.

use std::collections::HashMap;

use serde_json::{Value as Json, json};

use crate::book::Book;
use crate::{CellRef, RangeRef};

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Kind {
    Link,
    Object,
    Window,
    Outline,
    PageSetup,
    Comment,
    Protection,
    ExternalLink,
    BookProtection,
}

impl Kind {
    /// What it is called in the text (`ハイパーリンク`).
    pub fn label(self) -> &'static str {
        match self {
            Kind::Link => ras_i18n::tr!("ハイパーリンク", "Hyperlink"),
            Kind::Object => ras_i18n::tr!("オブジェクト", "Object"),
            Kind::Window => ras_i18n::tr!("表示", "View"),
            Kind::Outline => ras_i18n::tr!("アウトライン", "Outline"),
            Kind::PageSetup => ras_i18n::tr!("ページ設定", "Page setup"),
            Kind::Comment => ras_i18n::tr!("コメント", "Comment"),
            Kind::Protection => ras_i18n::tr!("シートの保護", "Sheet protection"),
            Kind::ExternalLink => ras_i18n::tr!("外部リンク", "External link"),
            Kind::BookProtection => ras_i18n::tr!("ブックの保護", "Workbook protection"),
        }
    }

    /// Its name in JSON (`ras book diff --format json`).
    pub fn key(self) -> &'static str {
        match self {
            Kind::Link => "hyperlink",
            Kind::Object => "object",
            Kind::Window => "window",
            Kind::Outline => "outline",
            Kind::PageSetup => "pageSetup",
            Kind::Comment => "comment",
            Kind::Protection => "protection",
            Kind::ExternalLink => "externalLink",
            Kind::BookProtection => "protection",
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct Item {
    pub kind: Kind,
    /// What it is compared by: the cell of a link, the number of an object in the drawing
    /// (`#3`; the name of a control the drawing has no mirror of, with ` [2]` for the second of
    /// the same name).
    pub key: String,
    pub text: String,
    pub json: Json,
}

/// The items of sheet `si` of `book`, whose file is `bytes` (the objects and the protection are
/// read from it): its links, its objects, its window, its outline and its protection, in that
/// order.
pub fn sheet_items(book: &Book, bytes: &[u8], si: usize) -> Vec<Item> {
    let mut out = Vec::new();
    let all = RangeRef::new(
        CellRef::new(0, 0),
        CellRef::new(crate::book::MAX_ROWS - 1, crate::book::MAX_COLS - 1),
    );
    for l in book.hyperlinks(si, all).unwrap_or_default() {
        let mut to = l.address.clone();
        if !l.sub_address.is_empty() {
            if to.is_empty() {
                to = l.sub_address.clone();
            } else {
                to = format!("{to}#{}", l.sub_address);
            }
        }
        let mut text = format!("{} → {to}", l.at.a1());
        if !l.tip.is_empty() {
            text.push_str(&ras_i18n::trf!("（ヒント「{}」）", " (tip \"{}\")", l.tip));
        }
        out.push(Item {
            kind: Kind::Link,
            key: l.at.a1(),
            text,
            json: json!({ "cell": l.at.a1(), "address": l.address, "subAddress": l.sub_address, "screenTip": l.tip }),
        });
    }
    let name = book.sheet_name(si).unwrap_or_default().to_string();
    out.extend(objects(bytes, &name));
    if let Ok(w) = book.window_of(si) {
        if let Some(item) = window(&w) {
            out.push(item);
        }
    }
    if let Some(item) = book.outline_view(si).and_then(|v| outline(&v)) {
        out.push(item);
    }
    if let Some(item) = book.page_setup(si).ok().and_then(|p| page_setup(&p)) {
        out.push(item);
    }
    // スレッド形式のコメント: the comment of each cell with its replies.
    for t in book
        .threads(si)
        .ok()
        .and_then(|t| t.as_array().cloned())
        .unwrap_or_default()
    {
        let cell = t["cell"].as_str().unwrap_or_default().to_string();
        let said = |e: &Json| {
            format!(
                "{}: {}",
                e["author"].as_str().unwrap_or_default(),
                e["text"].as_str().unwrap_or_default().replace('\n', " ")
            )
        };
        let mut text = format!("{cell} {}", said(&t));
        for r in t["replies"].as_array().into_iter().flatten() {
            text.push_str(&ras_i18n::trf!(" ／ 返信 {}", " / reply {}", said(r)));
        }
        if t["resolved"] == json!(true) {
            text.push_str(ras_i18n::tr!("（解決済み）", " (resolved)"));
        }
        let mut j = t.clone();
        if let Some(o) = j.as_object_mut() {
            o.remove("r");
            o.remove("c");
        }
        out.push(Item {
            kind: Kind::Comment,
            key: cell,
            text,
            json: j,
        });
    }
    if let Some(p) = crate::patch::protections(bytes)
        .ok()
        .and_then(|mut all| all.remove(&name))
    {
        out.push(protection(&p));
    }
    out
}

/// What the workbook file `bytes` has beside its sheets: the other workbooks it links to
/// (`dir`: its folder), and the protection of its structure.
pub fn book_items(bytes: &[u8], dir: &str) -> Vec<Item> {
    let mut out: Vec<Item> = crate::external::workbook_links(bytes, dir)
        .into_iter()
        .map(|path| Item {
            kind: Kind::ExternalLink,
            key: path.clone(),
            text: path.clone(),
            json: json!(path),
        })
        .collect();
    if let Ok(Some(p)) = crate::patch::book_protection(bytes) {
        let password = p["password"] == json!(true);
        out.push(Item {
            kind: Kind::BookProtection,
            key: String::new(),
            text: if password {
                ras_i18n::tr!(
                    "シート構成（パスワードあり）",
                    "structure (with a password)"
                )
                .into()
            } else {
                ras_i18n::tr!("シート構成（パスワードなし）", "structure (no password)").into()
            },
            json: p,
        });
    }
    out
}

fn kind_label(kind: &str) -> &'static str {
    match kind {
        "picture" => ras_i18n::tr!("画像", "picture"),
        "group" => ras_i18n::tr!("グループ", "group"),
        "line" => ras_i18n::tr!("線", "line"),
        "chart" => ras_i18n::tr!("グラフ", "chart"),
        "textbox" => ras_i18n::tr!("テキスト ボックス", "text box"),
        _ => ras_i18n::tr!("図形", "shape"),
    }
}

/// The cell a marker of an anchor (`[col, colOff, row, rowOff]`) is in.
fn marker_cell(m: &Json) -> Option<CellRef> {
    Some(CellRef::new(m[2].as_u64()? as u32, m[0].as_u64()? as u32))
}

/// The drawing objects and the controls of a sheet, in the order of its drawing (the controls
/// the drawing has no mirror of, after them).
fn objects(bytes: &[u8], sheet: &str) -> Vec<Item> {
    let parts = crate::view::Parts::read(bytes);
    let controls = crate::view::controls_state(bytes, &[sheet.to_string()]);
    let controls: Vec<Json> = controls[sheet].as_array().cloned().unwrap_or_default();
    let mut used = vec![false; controls.len()];
    let mut seen: HashMap<String, usize> = HashMap::new();
    let mut out = Vec::new();
    // By its number in the drawing (renamed, it is the same object), else by its name.
    let mut push = |name: &str, id: Option<u64>, text: String, mut j: Json| {
        let n = seen.entry(name.to_lowercase()).or_insert(0);
        *n += 1;
        let key = match id {
            Some(id) => format!("#{id}"),
            None if *n == 1 => name.to_string(),
            None => format!("{name} [{n}]"),
        };
        j["name"] = json!(name);
        out.push(Item {
            kind: Kind::Object,
            key,
            text,
            json: j,
        });
    };
    for e in crate::view::drawing::sheet_shapes(&parts, sheet) {
        let kind = e["kind"].as_str().unwrap_or_default();
        if kind == "note" || kind == "vml" {
            continue;
        }
        let name = e["name"].as_str().unwrap_or_default();
        let from = marker_cell(&e["anchor"]["from"]);
        let to = marker_cell(&e["anchor"]["to"]);
        let place = match (from, to) {
            (Some(a), Some(b)) if a != b => format!("{}:{}", a.a1(), b.a1()),
            (Some(a), _) => a.a1(),
            _ => String::new(),
        };
        let mut j = json!({ "kind": kind });
        if let Some(a) = from {
            j["topLeftCell"] = json!(a.a1());
        }
        if let Some(b) = to {
            j["bottomRightCell"] = json!(b.a1());
        }
        let mut parts: Vec<String> = Vec::new();
        let mut details = Vec::new();
        if kind == "control" {
            let i = controls.iter().position(|c| {
                c["name"]
                    .as_str()
                    .is_some_and(|n| n.eq_ignore_ascii_case(name))
                    || (e["id"].as_u64().is_some_and(|id| id > 0) && c["shapeId"] == e["id"])
            });
            let c = i.map(|i| {
                used[i] = true;
                &controls[i]
            });
            let (k, d) = control_text(c, &mut j);
            parts.push(k);
            details = d;
        } else {
            parts.push(kind_label(kind).to_string());
        }
        parts.push(ras_i18n::trf!("「{name}」", "\"{name}\""));
        if !place.is_empty() {
            parts.push(place);
        }
        parts.append(&mut details);
        if kind != "control" {
            if let Some(vba) = e["vbaName"].as_str().filter(|v| *v != name) {
                parts.push(ras_i18n::trf!(
                    "（VBA では「{vba}」）",
                    "(\"{vba}\" in VBA)"
                ));
                j["vbaName"] = json!(vba);
            }
            let text = e["text"].as_str().unwrap_or_default();
            if !text.is_empty() {
                parts.push(ras_i18n::trf!(
                    "文字 {}",
                    "text {}",
                    serde_json::to_string(text).unwrap_or_default()
                ));
                j["text"] = json!(text);
            }
            // A chart: its kind and series (those `ras book edit`'s `chart` changes).
            if let Some(chart) = e.get("chart").filter(|c| c.is_object()) {
                let series = chart["series"].as_array().map_or(0, Vec::len);
                let mut what = ras_i18n::trf!(
                    "{}・系列 {series} 個",
                    "{}, {series} series",
                    chart["label"].as_str().unwrap_or_default()
                );
                if let Some(t) = chart["title"].as_str() {
                    what.push_str(&ras_i18n::trf!(
                        "・タイトル {}",
                        ", title {}",
                        serde_json::to_string(t).unwrap_or_default()
                    ));
                }
                parts.push(what);
                let mut c = chart.clone();
                if let Some(o) = c.as_object_mut() {
                    o.remove("label");
                    o.remove("xlType");
                }
                j["chart"] = c;
            }
            let m = e["macro"].as_str().unwrap_or_default();
            if !m.is_empty() {
                parts.push(ras_i18n::trf!("マクロ {m}", "macro {m}"));
                j["macro"] = json!(m);
            }
            if e["hidden"].as_bool() == Some(true) {
                parts.push(ras_i18n::tr!("非表示", "hidden").to_string());
                j["hidden"] = json!(true);
            }
            if let Some(items) = e["items"].as_array().filter(|i| !i.is_empty()) {
                let names: Vec<&str> = items.iter().filter_map(|i| i["name"].as_str()).collect();
                parts.push(ras_i18n::trf!(
                    "（中に {}）",
                    "(holding {})",
                    names.join(ras_i18n::tr!("・", ", "))
                ));
                j["items"] = json!(names);
            }
        }
        push(
            name,
            e["id"].as_u64().filter(|i| *i > 0),
            parts.join(" "),
            j,
        );
    }
    for (i, c) in controls.iter().enumerate() {
        if used[i] {
            continue;
        }
        let name = c["name"].as_str().unwrap_or_default();
        let mut j = json!({ "kind": "control" });
        let (k, d) = control_text(Some(c), &mut j);
        let mut parts = vec![k, ras_i18n::trf!("「{name}」", "\"{name}\"")];
        parts.extend(d);
        push(name, None, parts.join(" "), j);
    }
    out
}

/// The kind of a control (`フォームの CheckBox`) and what it holds (`文字 "はい"`, `リンク $A$1`,
/// `値 1`), and its JSON.
fn control_text(c: Option<&Json>, j: &mut Json) -> (String, Vec<String>) {
    let Some(c) = c else {
        return (
            ras_i18n::tr!("コントロール", "control").to_string(),
            Vec::new(),
        );
    };
    let activex = c["activex"].as_bool() == Some(true);
    let kind = c["type"].as_str().unwrap_or_default();
    j["type"] = json!(kind);
    j["activeX"] = json!(activex);
    let head = if activex {
        ras_i18n::trf!("ActiveX の {kind}", "ActiveX {kind}")
    } else {
        ras_i18n::trf!("フォームの {kind}", "form {kind}")
    };
    let mut parts = Vec::new();
    let caption = c["caption"]
        .as_str()
        .or_else(|| c["text"].as_str())
        .unwrap_or_default();
    if !caption.is_empty() {
        parts.push(ras_i18n::trf!(
            "文字 {}",
            "text {}",
            serde_json::to_string(caption).unwrap_or_default()
        ));
        j["text"] = json!(caption);
    }
    for (k, ja, en) in [
        ("linkedCell", "リンク", "linked cell"),
        ("listFillRange", "入力範囲", "input range"),
        ("macro", "マクロ", "macro"),
    ] {
        if let Some(v) = c[k].as_str().filter(|v| !v.is_empty()) {
            parts.push(format!("{} {v}", if ras_i18n::is_ja() { ja } else { en }));
            j[k] = json!(v);
        }
    }
    // (A button, a label or a group box has no value.)
    let valued = matches!(
        kind,
        "CheckBox"
            | "Radio"
            | "List"
            | "Drop"
            | "Scroll"
            | "Spin"
            | "OptionButton"
            | "ToggleButton"
            | "TextBox"
            | "ListBox"
            | "ComboBox"
            | "SpinButton"
            | "ScrollBar"
    );
    let value = &c["value"];
    let shown = match value {
        _ if !valued => None,
        Json::Null => None,
        Json::String(s) if s.is_empty() => None,
        Json::String(s) => Some(s.clone()),
        v => Some(v.to_string()),
    };
    if let Some(v) = shown {
        parts.push(ras_i18n::trf!("値 {v}", "value {v}"));
        j["value"] = value.clone();
    }
    if c["visible"].as_bool() == Some(false) {
        parts.push(ras_i18n::tr!("非表示", "hidden").to_string());
        j["hidden"] = json!(true);
    }
    if c["enabled"].as_bool() == Some(false) {
        parts.push(ras_i18n::tr!("無効", "disabled").to_string());
        j["enabled"] = json!(false);
    }
    (head, parts)
}

/// How the window shows the sheet, when it is not as a new sheet shows (`window_of`).
fn window(w: &Json) -> Option<Item> {
    let mut parts = Vec::new();
    let mut j = json!({});
    if w["frozen"].as_bool() == Some(true) {
        let (r, c) = (
            w["splitRow"].as_u64().unwrap_or(0),
            w["splitColumn"].as_u64().unwrap_or(0),
        );
        // The cell below and to the right of the frozen panes (Excel's ウィンドウ枠の固定 there).
        let at = CellRef::new(r as u32, c as u32).a1();
        parts.push(ras_i18n::trf!("ウィンドウ枠の固定 {at}", "frozen at {at}"));
        j["freeze"] = json!(at);
    }
    if w["frozen"].as_bool() != Some(true) && w["split"].as_bool() == Some(true) {
        // The cell below and to the right of the split (Excel's 分割 there), from the top left
        // cell shown; a split within a row or a column at the cell it is in.
        let n = |k: &str| w[k].as_f64().unwrap_or(0.0);
        let at = CellRef::new(
            (n("scrollRow") - 1.0 + n("splitRow").ceil()).max(0.0) as u32,
            (n("scrollColumn") - 1.0 + n("splitColumn").ceil()).max(0.0) as u32,
        )
        .a1();
        parts.push(ras_i18n::trf!("分割 {at}", "split at {at}"));
        j["split"] = json!(at);
    }
    let zoom = w["zoom"].as_u64().unwrap_or(100);
    let view = w["view"].as_i64().unwrap_or(1);
    // (A page break preview opens at 60% when the file does not say.)
    if zoom != 100 {
        parts.push(ras_i18n::trf!("倍率 {zoom}%", "zoom {zoom}%"));
        j["zoom"] = json!(zoom);
    }
    match view {
        2 => parts.push(ras_i18n::tr!("改ページ プレビュー", "page break preview").into()),
        3 => parts.push(ras_i18n::tr!("ページ レイアウト", "page layout").into()),
        _ => {}
    }
    if view != 1 {
        j["view"] = json!(match view {
            2 => "pageBreakPreview",
            3 => "pageLayout",
            _ => "normal",
        });
    }
    for (k, ja, en) in [
        ("gridlines", "枠線なし", "no gridlines"),
        ("headings", "見出しなし", "no headings"),
        ("zeros", "ゼロを表示しない", "zeros not shown"),
    ] {
        if w[k].as_bool() == Some(false) {
            parts.push(if ras_i18n::is_ja() { ja } else { en }.to_string());
            j[k] = json!(false);
        }
    }
    (!parts.is_empty()).then(|| Item {
        kind: Kind::Window,
        key: String::new(),
        text: parts.join(ras_i18n::tr!("、", ", ")),
        json: j,
    })
}

/// The groups of the sheet's rows and columns (`Book::outline_view`): the rows and columns side by
/// side at the same level (`OutlineLevel`: 2 for the first level of groups), the summaries
/// whose details are hidden, and the summaries above or to the left.
fn outline(v: &Json) -> Option<Item> {
    let col = |c: u32| gridcraft_core::addr::col_to_letters(c);
    let mut parts = Vec::new();
    let mut j = json!({});
    let mut collapsed: Vec<String> = Vec::new();
    for (key, columns) in [("rows", false), ("cols", true)] {
        let name = |lo: u32, hi: u32| {
            if columns {
                format!("{}:{}", col(lo), col(hi))
            } else {
                format!("{}:{}", lo + 1, hi + 1)
            }
        };
        let lines: Vec<(u32, u64, bool)> = v[key]
            .as_array()
            .map(|a| {
                a.iter()
                    .filter_map(|l| {
                        Some((l[0].as_u64()? as u32, l[1].as_u64()?, l[2].as_u64()? == 1))
                    })
                    .collect()
            })
            .unwrap_or_default();
        let mut runs: Vec<(u32, u32, u64)> = Vec::new();
        for (i, level, shut) in &lines {
            if *shut {
                collapsed.push(name(*i, *i));
            }
            if *level == 0 {
                continue;
            }
            match runs.last_mut() {
                Some(last) if last.1 + 1 == *i && last.2 == *level => last.1 = *i,
                _ => runs.push((*i, *i, *level)),
            }
        }
        if runs.is_empty() {
            continue;
        }
        // (The first of them in the text; all of them in the JSON.)
        let mut shown: Vec<String> = runs
            .iter()
            .take(12)
            .map(|(lo, hi, level)| {
                ras_i18n::trf!(
                    "{}（レベル {}）",
                    "{} (level {})",
                    name(*lo, *hi),
                    level + 1
                )
            })
            .collect();
        if runs.len() > 12 {
            shown.push("…".into());
        }
        parts.push(format!(
            "{} {}",
            if columns {
                ras_i18n::tr!("列", "columns")
            } else {
                ras_i18n::tr!("行", "rows")
            },
            shown.join(ras_i18n::tr!("・", ", "))
        ));
        j[if columns { "columns" } else { "rows" }] = runs
            .iter()
            .map(|(lo, hi, level)| json!({ "range": name(*lo, *hi), "level": level + 1 }))
            .collect();
    }
    if !collapsed.is_empty() {
        let mut shown: Vec<&str> = collapsed.iter().take(12).map(String::as_str).collect();
        if collapsed.len() > 12 {
            shown.push("…");
        }
        parts.push(ras_i18n::trf!(
            "詳細を表示しない {}",
            "detail hidden at {}",
            shown.join(ras_i18n::tr!("・", ", "))
        ));
        j["collapsed"] = json!(collapsed);
    }
    if v["below"].as_bool() == Some(false) {
        parts.push(ras_i18n::tr!("集計行は詳細の上", "summary rows above the detail").into());
        j["summaryBelow"] = json!(false);
    }
    if v["right"].as_bool() == Some(false) {
        parts.push(ras_i18n::tr!("集計列は詳細の左", "summary columns left of the detail").into());
        j["summaryRight"] = json!(false);
    }
    (!parts.is_empty()).then(|| Item {
        kind: Kind::Outline,
        key: String::new(),
        text: parts.join(ras_i18n::tr!("、", ", ")),
        json: j,
    })
}

/// How the sheet is printed (`Book::page_setup`), where it is not as a new sheet is: as the edit
/// `pageSetup` of `ras book edit` writes it (the margins in centimetres).
fn page_setup(p: &Json) -> Option<Item> {
    let sep = ras_i18n::tr!("・", ", ");
    let mut parts: Vec<String> = Vec::new();
    let mut j = json!({});
    let paper = p["paperSize"].as_u64().unwrap_or(9) as u32;
    let landscape = p["orientation"] == json!("landscape");
    if paper != 9 || landscape {
        let name = crate::patch::PAPERS
            .iter()
            .find(|(_, n)| *n == paper)
            .map(|(name, _)| name.to_uppercase());
        parts.push(format!(
            "{} {}",
            name.clone()
                .unwrap_or_else(|| ras_i18n::trf!("用紙 {paper}", "paper {paper}")),
            if landscape {
                ras_i18n::tr!("横", "landscape")
            } else {
                ras_i18n::tr!("縦", "portrait")
            }
        ));
        if paper != 9 {
            j["paperSize"] = name.map_or(json!(paper), |n| json!(n.to_lowercase()));
        }
        if landscape {
            j["orientation"] = json!("landscape");
        }
    }
    if p["fit"] == json!(true) {
        let pages = |v: &Json| match v.as_u64() {
            Some(0) | None => ras_i18n::tr!("自動", "automatic").to_string(),
            Some(n) => n.to_string(),
        };
        parts.push(ras_i18n::trf!(
            "横 {} × 縦 {} ページに合わせる",
            "fitted to {} page(s) wide by {} tall",
            pages(&p["fitWide"]),
            pages(&p["fitTall"])
        ));
        j["fitToPages"] = json!({ "wide": p["fitWide"], "tall": p["fitTall"] });
    } else if p["scale"] != json!(100) {
        parts.push(ras_i18n::trf!("拡大/縮小 {}%", "scale {}%", p["scale"]));
        j["scale"] = p["scale"].clone();
    }
    // The margins that are not a new sheet's, in centimetres.
    let cm = |inches: f64| (inches * 2.54 * 100.0).round() / 100.0;
    let labels = [
        ras_i18n::tr!("左", "left"),
        ras_i18n::tr!("右", "right"),
        ras_i18n::tr!("上", "top"),
        ras_i18n::tr!("下", "bottom"),
        ras_i18n::tr!("ヘッダー", "header"),
        ras_i18n::tr!("フッター", "footer"),
    ];
    let mut margins = Vec::new();
    for (i, name) in crate::patch::MARGIN_NAMES.iter().enumerate() {
        let v = p["margins"][i]
            .as_f64()
            .unwrap_or(crate::patch::MARGINS_NORMAL[i]);
        if (v - crate::patch::MARGINS_NORMAL[i]).abs() > 1e-9 {
            margins.push(format!("{} {} cm", labels[i], cm(v)));
            j["margins"][*name] = json!(cm(v));
        }
    }
    if !margins.is_empty() {
        parts.push(format!(
            "{} {}",
            ras_i18n::tr!("余白", "margins"),
            margins.join(sep)
        ));
    }
    for (key, label) in [
        ("header", ras_i18n::tr!("ヘッダー", "header")),
        ("footer", ras_i18n::tr!("フッター", "footer")),
        (
            "firstHeader",
            ras_i18n::tr!("先頭ページのヘッダー", "first page header"),
        ),
        (
            "firstFooter",
            ras_i18n::tr!("先頭ページのフッター", "first page footer"),
        ),
        (
            "evenHeader",
            ras_i18n::tr!("偶数ページのヘッダー", "even page header"),
        ),
        (
            "evenFooter",
            ras_i18n::tr!("偶数ページのフッター", "even page footer"),
        ),
    ] {
        let sections = [
            ("left", ras_i18n::tr!("左", "left")),
            ("center", ras_i18n::tr!("中央", "center")),
            ("right", ras_i18n::tr!("右", "right")),
        ];
        let mut texts = Vec::new();
        for (i, (name, shown)) in sections.iter().enumerate() {
            let text = p[key][i].as_str().unwrap_or_default();
            if !text.is_empty() {
                texts.push(ras_i18n::trf!("{}「{}」", "{} \"{}\"", shown, text));
                j[key][*name] = json!(text);
            }
        }
        if !texts.is_empty() {
            parts.push(format!("{label} {}", texts.join(sep)));
        }
    }
    let col = |c: u64| gridcraft_core::addr::col_to_letters(c as u32);
    if let (Some(a), Some(b)) = (p["titleRows"][0].as_u64(), p["titleRows"][1].as_u64()) {
        let text = format!("{}:{}", a + 1, b + 1);
        parts.push(ras_i18n::trf!("タイトル行 {text}", "title rows {text}"));
        j["titleRows"] = json!(text);
    }
    if let (Some(a), Some(b)) = (p["titleColumns"][0].as_u64(), p["titleColumns"][1].as_u64()) {
        let text = format!("{}:{}", col(a), col(b));
        parts.push(ras_i18n::trf!("タイトル列 {text}", "title columns {text}"));
        j["titleColumns"] = json!(text);
    }
    for (key, text) in [
        (
            "centerHorizontally",
            ras_i18n::tr!("水平方向の中央", "centered horizontally"),
        ),
        (
            "centerVertically",
            ras_i18n::tr!("垂直方向の中央", "centered vertically"),
        ),
        (
            "printGridlines",
            ras_i18n::tr!("枠線を印刷", "gridlines printed"),
        ),
        (
            "printHeadings",
            ras_i18n::tr!("見出しを印刷", "headings printed"),
        ),
        (
            "blackAndWhite",
            ras_i18n::tr!("白黒印刷", "black and white"),
        ),
        ("draft", ras_i18n::tr!("簡易印刷", "draft quality")),
        (
            "differentFirst",
            ras_i18n::tr!("先頭ページのみ別指定", "different first page"),
        ),
        (
            "differentOddEven",
            ras_i18n::tr!("奇数/偶数ページ別指定", "different odd and even pages"),
        ),
    ] {
        if p[key] == json!(true) {
            parts.push(text.to_string());
            j[key] = json!(true);
        }
    }
    for (key, text) in [
        (
            "scaleWithDoc",
            ras_i18n::tr!(
                "ヘッダー/フッターをドキュメントに合わせて拡大/縮小しない",
                "header and footer not scaled with the document"
            ),
        ),
        (
            "alignWithMargins",
            ras_i18n::tr!(
                "ヘッダー/フッターをページ余白に合わせて配置しない",
                "header and footer not aligned with the margins"
            ),
        ),
    ] {
        if p[key] == json!(false) {
            parts.push(text.to_string());
            j[key] = json!(false);
        }
    }
    match p["printComments"].as_str() {
        Some("atEnd") => parts.push(
            ras_i18n::tr!(
                "メモはシートの末尾に印刷",
                "notes printed at the end of the sheet"
            )
            .into(),
        ),
        Some("asDisplayed") => parts.push(
            ras_i18n::tr!("メモは画面表示イメージで印刷", "notes printed as displayed").into(),
        ),
        _ => {}
    }
    if let Some(c) = p["printComments"].as_str().filter(|c| *c != "none") {
        j["printComments"] = json!(c);
    }
    if let Some(c) = p["printErrors"].as_str().filter(|c| *c != "displayed") {
        let shown = match c {
            "blank" => ras_i18n::tr!("<空白>", "<blank>"),
            "dash" => "--",
            _ => "#N/A",
        };
        parts.push(ras_i18n::trf!(
            "セルのエラーは {shown}",
            "cell errors as {shown}"
        ));
        j["printErrors"] = json!(c);
    }
    // The pictures of the headers and footers: where, by name and size.
    if let Some(pictures) = p["pictures"].as_object().filter(|m| !m.is_empty()) {
        let mut list: Vec<String> = pictures
            .iter()
            .map(|(at, v)| {
                format!(
                    "{} \"{}\" {}×{} pt",
                    crate::patch::picture_key(at),
                    v["title"].as_str().unwrap_or_default(),
                    v["width"],
                    v["height"]
                )
            })
            .collect();
        list.sort();
        parts.push(format!(
            "{} {}",
            ras_i18n::tr!("ヘッダー/フッターの画像", "header/footer pictures"),
            list.join(sep)
        ));
    }
    if p["order"] == json!("overThenDown") {
        parts.push(ras_i18n::tr!("ページの方向は上から下", "pages over, then down").into());
        j["order"] = json!("overThenDown");
    }
    if let Some(n) = p["firstPageNumber"].as_u64() {
        parts.push(ras_i18n::trf!(
            "先頭ページ番号 {n}",
            "first page number {n}"
        ));
        j["firstPageNumber"] = json!(n);
    }
    (!parts.is_empty()).then(|| Item {
        kind: Kind::PageSetup,
        key: String::new(),
        text: parts.join(ras_i18n::tr!("、", ", ")),
        json: j,
    })
}

/// A protected sheet: whether it has a password, and what it still allows besides selecting cells.
fn protection(p: &Json) -> Item {
    let password = p["password"].as_bool() == Some(true);
    let allowed: Vec<String> = p["allow"]
        .as_object()
        .map(|o| {
            o.iter()
                .filter(|(k, v)| {
                    v.as_bool() == Some(true)
                        && !matches!(k.as_str(), "selectLockedCells" | "selectUnlockedCells")
                })
                .map(|(k, _)| k.clone())
                .collect()
        })
        .unwrap_or_default();
    let mut text = if password {
        ras_i18n::tr!("パスワードあり", "with a password").to_string()
    } else {
        ras_i18n::tr!("パスワードなし", "no password").to_string()
    };
    if !allowed.is_empty() {
        text.push_str(&ras_i18n::trf!(
            "、許可: {}",
            ", allowing {}",
            allowed.join(", ")
        ));
    }
    Item {
        kind: Kind::Protection,
        key: String::new(),
        text,
        json: json!({ "password": password, "allow": allowed }),
    }
}

#[cfg(test)]
mod tests {
    use crate::book::Book;
    use crate::diff::{Opened, Options, diff_files, text};
    use crate::dump::{self, Format};
    use crate::patch::{apply, parse_ops};

    const BOOK: &[u8] = include_bytes!("../tests/data/edit.xlsm");

    fn edit(bytes: &[u8], ops: &str) -> Vec<u8> {
        let ops = parse_ops(&serde_json::from_str(ops).unwrap(), Some("Data")).unwrap();
        apply(bytes, &ops).unwrap()
    }

    #[test]
    fn links_objects_window_and_protection_are_dumped_and_compared() {
        let before = edit(
            BOOK,
            r#"[{"op":"shape","shape":"rect","at":"E2","text":"No.1"},
                {"op":"link","range":"C2","url":"https://example.org/","tip":"説明"}]"#,
        );
        let after = edit(
            &before,
            r#"[{"op":"object","find":{"text":"No.1"},"rename":"枠","at":"F3"},
                {"op":"link","range":"C3","to":"Summary!A1"},
                {"op":"freeze","at":"B2"},
                {"op":"protect"}]"#,
        );
        let mut book = Book::open_bytes(&after).unwrap();
        let opts = dump::Options {
            format: Format::Json,
            file: Some(std::sync::Arc::new((after.clone(), String::new()))),
            ..dump::Options::default()
        };
        let out: serde_json::Value =
            serde_json::from_str(&dump::outline(&mut book, "a.xlsm", &opts).unwrap()).unwrap();
        let data = &out["sheets"][0];
        assert_eq!(data["name"], "Data");
        assert_eq!(data["hyperlinks"].as_array().unwrap().len(), 3, "{data}");
        assert_eq!(data["hyperlinks"][1]["subAddress"], "Summary!A1");
        // (After the chart the workbook has.)
        let shape = &data["objects"][1];
        assert_eq!(shape["name"], "枠");
        assert_eq!(shape["text"], "No.1");
        assert_eq!(shape["topLeftCell"], "F3");
        assert_eq!(data["window"]["freeze"], "B2");
        assert_eq!(data["protection"]["password"], false);
        assert_eq!(data["outline"], serde_json::Value::Null);

        let mut a = Book::open_bytes(&before).unwrap();
        let d = diff_files(
            Opened {
                book: &mut a,
                bytes: &before,
                dir: "",
            },
            Opened {
                book: &mut book,
                bytes: &after,
                dir: "",
            },
            &Options::default(),
        )
        .unwrap();
        let kinds: Vec<(&str, bool, bool)> = d
            .others
            .iter()
            .map(|o| (o.kind.key(), o.before.is_some(), o.after.is_some()))
            .collect();
        // The shape renamed and moved is the same one (its number in the drawing).
        assert_eq!(
            kinds,
            [
                ("hyperlink", false, true),
                ("object", true, true),
                ("window", false, true),
                ("protection", false, true)
            ],
            "{}",
            text(&d, 10)
        );
    }
}
