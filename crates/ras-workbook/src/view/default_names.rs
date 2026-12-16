//! The names Excel gives the drawing objects it makes ("正方形/長方形 1"), and the names its VBA
//! gives them (`Shape.Name`: "Rectangle 1"). Excel saves the name of the language it runs in; its
//! VBA reads a name in English when it is the name Excel gives that kind of object, with the
//! number of the object (its id less one). The table was made with Excel 2021 (Japanese): every
//! `msoAutoShapeType` added with `Shapes.AddShape`, its name in the file and in VBA.

/// The preset geometry of a shape (`prstGeom`), its name in Japanese and in English.
const SHAPES: &[(&str, &str, &str)] = &[
    ("rect", "正方形/長方形", "Rectangle"),
    ("parallelogram", "平行四辺形", "Parallelogram"),
    ("trapezoid", "台形", "Trapezoid"),
    ("diamond", "ひし形", "Diamond"),
    ("roundRect", "四角形: 角を丸くする", "Rounded Rectangle"),
    ("octagon", "八角形", "Octagon"),
    ("triangle", "二等辺三角形", "Isosceles Triangle"),
    ("rtTriangle", "直角三角形", "Right Triangle"),
    ("ellipse", "楕円", "Oval"),
    ("hexagon", "六角形", "Hexagon"),
    ("plus", "十字形", "Cross"),
    ("pentagon", "五角形", "Regular Pentagon"),
    ("can", "円柱", "Can"),
    ("cube", "直方体", "Cube"),
    ("bevel", "四角形: 角度付き", "Bevel"),
    ("foldedCorner", "四角形: メモ", "Folded Corner"),
    ("smileyFace", "スマイル", "Smiley Face"),
    ("donut", "円: 塗りつぶしなし", "Donut"),
    ("noSmoking", "\"禁止\"マーク", "\"No\" Symbol"),
    ("blockArc", "アーチ", "Block Arc"),
    ("heart", "ハート", "Heart"),
    ("lightningBolt", "稲妻", "Lightning Bolt"),
    ("sun", "太陽", "Sun"),
    ("moon", "月", "Moon"),
    ("arc", "円弧", "Arc"),
    ("bracketPair", "大かっこ", "Double Bracket"),
    ("bracePair", "中かっこ", "Double Brace"),
    ("plaque", "ブローチ", "Plaque"),
    ("leftBracket", "左大かっこ", "Left Bracket"),
    ("rightBracket", "右大かっこ", "Right Bracket"),
    ("leftBrace", "左中かっこ", "Left Brace"),
    ("rightBrace", "右中かっこ", "Right Brace"),
    ("rightArrow", "矢印: 右", "Right Arrow"),
    ("leftArrow", "矢印: 左", "Left Arrow"),
    ("upArrow", "矢印: 上", "Up Arrow"),
    ("downArrow", "矢印: 下", "Down Arrow"),
    ("leftRightArrow", "矢印: 左右", "Left-Right Arrow"),
    ("upDownArrow", "矢印: 上下", "Up-Down Arrow"),
    ("quadArrow", "矢印: 四方向", "Quad Arrow"),
    ("leftRightUpArrow", "矢印: 三方向", "Left-Right-Up Arrow"),
    ("bentArrow", "矢印: 折線", "Bent Arrow"),
    ("uturnArrow", "矢印: U ターン", "U-Turn Arrow"),
    ("leftUpArrow", "矢印: 二方向", "Left-Up Arrow"),
    ("bentUpArrow", "矢印: 上向き折線", "Bent-Up Arrow"),
    ("curvedRightArrow", "矢印: 右カーブ", "Curved Right Arrow"),
    ("curvedLeftArrow", "矢印: 左カーブ", "Curved Left Arrow"),
    ("curvedUpArrow", "矢印: 上カーブ", "Curved Up Arrow"),
    ("curvedDownArrow", "矢印: 下カーブ", "Curved Down Arrow"),
    (
        "stripedRightArrow",
        "矢印: ストライプ",
        "Striped Right Arrow",
    ),
    ("notchedRightArrow", "矢印: V 字型", "Notched Right Arrow"),
    ("homePlate", "矢印: 五方向", "Pentagon"),
    ("chevron", "矢印: 山形", "Chevron"),
    (
        "rightArrowCallout",
        "吹き出し: 右矢印",
        "Right Arrow Callout",
    ),
    ("leftArrowCallout", "吹き出し: 左矢印", "Left Arrow Callout"),
    ("upArrowCallout", "吹き出し: 上矢印", "Up Arrow Callout"),
    ("downArrowCallout", "吹き出し: 下矢印", "Down Arrow Callout"),
    (
        "leftRightArrowCallout",
        "吹き出し: 左右矢印",
        "Left-Right Arrow Callout",
    ),
    (
        "upDownArrowCallout",
        "吹き出し: 上下矢印",
        "Up-Down Arrow Callout",
    ),
    (
        "quadArrowCallout",
        "吹き出し: 四方向矢印",
        "Quad Arrow Callout",
    ),
    ("circularArrow", "矢印: 環状", "Circular Arrow"),
    (
        "flowChartProcess",
        "フローチャート: 処理",
        "Flowchart: Process",
    ),
    (
        "flowChartAlternateProcess",
        "フローチャート: 代替処理",
        "Flowchart: Alternate Process",
    ),
    (
        "flowChartDecision",
        "フローチャート: 判断",
        "Flowchart: Decision",
    ),
    (
        "flowChartInputOutput",
        "フローチャート: データ",
        "Flowchart: Data",
    ),
    (
        "flowChartPredefinedProcess",
        "フローチャート: 定義済み処理",
        "Flowchart: Predefined Process",
    ),
    (
        "flowChartInternalStorage",
        "フローチャート: 内部記憶",
        "Flowchart: Internal Storage",
    ),
    (
        "flowChartDocument",
        "フローチャート: 書類",
        "Flowchart: Document",
    ),
    (
        "flowChartMultidocument",
        "フローチャート: 複数書類",
        "Flowchart: Multidocument",
    ),
    (
        "flowChartTerminator",
        "フローチャート: 端子",
        "Flowchart: Terminator",
    ),
    (
        "flowChartPreparation",
        "フローチャート: 準備",
        "Flowchart: Preparation",
    ),
    (
        "flowChartManualInput",
        "フローチャート: 手操作入力",
        "Flowchart: Manual Input",
    ),
    (
        "flowChartManualOperation",
        "フローチャート: 手作業",
        "Flowchart: Manual Operation",
    ),
    (
        "flowChartConnector",
        "フローチャート: 結合子",
        "Flowchart: Connector",
    ),
    (
        "flowChartOffpageConnector",
        "フローチャート: 他ページ結合子",
        "Flowchart: Off-page Connector",
    ),
    (
        "flowChartPunchedCard",
        "フローチャート: カード",
        "Flowchart: Card",
    ),
    (
        "flowChartPunchedTape",
        "フローチャート: せん孔テープ",
        "Flowchart: Punched Tape",
    ),
    (
        "flowChartSummingJunction",
        "フローチャート: 和接合",
        "Flowchart: Summing Junction",
    ),
    ("flowChartOr", "フローチャート: 論理和", "Flowchart: Or"),
    (
        "flowChartCollate",
        "フローチャート: 照合",
        "Flowchart: Collate",
    ),
    ("flowChartSort", "フローチャート: 分類", "Flowchart: Sort"),
    (
        "flowChartExtract",
        "フローチャート: 抜出し",
        "Flowchart: Extract",
    ),
    (
        "flowChartMerge",
        "フローチャート: 組合せ",
        "Flowchart: Merge",
    ),
    (
        "flowChartOnlineStorage",
        "フローチャート: 記憶データ",
        "Flowchart: Stored Data",
    ),
    (
        "flowChartDelay",
        "フローチャート: 論理積ゲート",
        "Flowchart: Delay",
    ),
    (
        "flowChartMagneticTape",
        "フローチャート: 順次アクセス記憶",
        "Flowchart: Sequential Access Storage",
    ),
    (
        "flowChartMagneticDisk",
        "フローチャート: 磁気ディスク",
        "Flowchart: Magnetic Disk",
    ),
    (
        "flowChartMagneticDrum",
        "フローチャート: 直接アクセス記憶",
        "Flowchart: Direct Access Storage",
    ),
    (
        "flowChartDisplay",
        "フローチャート: 表示",
        "Flowchart: Display",
    ),
    ("irregularSeal1", "爆発: 8 pt", "Explosion 1"),
    ("irregularSeal2", "爆発: 14 pt", "Explosion 2"),
    ("star4", "星: 4 pt", "4-Point Star"),
    ("star5", "星: 5 pt", "5-Point Star"),
    ("star8", "星: 8 pt", "8-Point Star"),
    ("star16", "星: 16 pt", "16-Point Star"),
    ("star24", "星: 24 pt", "24-Point Star"),
    ("star32", "星: 32 pt", "32-Point Star"),
    ("ribbon2", "リボン: 上に曲がる", "Up Ribbon"),
    ("ribbon", "リボン: 下に曲がる", "Down Ribbon"),
    (
        "ellipseRibbon2",
        "リボン: カーブして上方向に曲がる",
        "Curved Up Ribbon",
    ),
    (
        "ellipseRibbon",
        "リボン: カーブして下方向に曲がる",
        "Curved Down Ribbon",
    ),
    ("verticalScroll", "スクロール: 縦", "Vertical Scroll"),
    ("horizontalScroll", "スクロール: 横", "Horizontal Scroll"),
    ("wave", "波線", "Wave"),
    ("doubleWave", "小波", "Double Wave"),
    (
        "wedgeRectCallout",
        "吹き出し: 四角形",
        "Rectangular Callout",
    ),
    (
        "wedgeRoundRectCallout",
        "吹き出し: 角を丸めた四角形",
        "Rounded Rectangular Callout",
    ),
    ("wedgeEllipseCallout", "吹き出し: 円形", "Oval Callout"),
    ("cloudCallout", "思考の吹き出し: 雲形", "Cloud Callout"),
    ("borderCallout1", "吹き出し: 線", "Line Callout 1"),
    ("borderCallout2", "吹き出し: 折線", "Line Callout 2"),
    ("borderCallout3", "吹き出し: 2 つ折線", "Line Callout 3"),
    (
        "callout1",
        "吹き出し: 線 (枠なし)",
        "Line Callout 1 (No Border)",
    ),
    (
        "accentCallout1",
        "吹き出し: 線 (強調線付き)",
        "Line Callout 1 (Accent Bar)",
    ),
    (
        "accentCallout2",
        "吹き出し: 折線 (強調線付き)",
        "Line Callout 2 (Accent Bar)",
    ),
    (
        "accentCallout3",
        "吹き出し: 2 つ折線 (強調線付き)",
        "Line Callout 3 (Accent Bar)",
    ),
    (
        "callout2",
        "吹き出し: 折線 (枠なし)",
        "Line Callout 2 (No Border)",
    ),
    (
        "callout3",
        "吹き出し: 2 つ折線 (枠なし)",
        "Line Callout 3 (No Border)",
    ),
    (
        "accentBorderCallout1",
        "吹き出し: 線 (枠付き、強調線付き)",
        "Line Callout 1 (Border and Accent Bar)",
    ),
    (
        "accentBorderCallout2",
        "吹き出し: 折線 (枠付き、強調線付き)",
        "Line Callout 2 (Border and Accent Bar)",
    ),
    (
        "accentBorderCallout3",
        "吹き出し: 2 つ折線 (枠付き、強調線付き)",
        "Line Callout 3 (Border and Accent Bar)",
    ),
    (
        "actionButtonBlank",
        "動作設定ボタン: 空白",
        "Action Button: Custom",
    ),
    (
        "actionButtonHome",
        "動作設定ボタン: ホームへ移動",
        "Action Button: Home",
    ),
    (
        "actionButtonHelp",
        "動作設定ボタン: ヘルプ",
        "Action Button: Help",
    ),
    (
        "actionButtonInformation",
        "動作設定ボタン: 情報の取得",
        "Action Button: Information",
    ),
    (
        "actionButtonBackPrevious",
        "動作設定ボタン: 戻る/前へ",
        "Action Button: Back or Previous",
    ),
    (
        "actionButtonForwardNext",
        "動作設定ボタン: 進む/次へ",
        "Action Button: Forward or Next",
    ),
    (
        "actionButtonBeginning",
        "動作設定ボタン: 最初に移動",
        "Action Button: Beginning",
    ),
    (
        "actionButtonEnd",
        "動作設定ボタン: 最後に移動",
        "Action Button: End",
    ),
    (
        "actionButtonReturn",
        "動作設定ボタン: 戻る",
        "Action Button: Return",
    ),
    (
        "actionButtonDocument",
        "動作設定ボタン: ドキュメント",
        "Action Button: Document",
    ),
    (
        "actionButtonSound",
        "動作設定ボタン: サウンド",
        "Action Button: Sound",
    ),
    (
        "actionButtonMovie",
        "動作設定ボタン: ビデオ",
        "Action Button: Movie",
    ),
    ("leftRightRibbon", "図形", "Shape"),
    ("diagStripe", "斜め縞", "Diagonal Stripe"),
    ("pie", "部分円", "Pie"),
    ("nonIsoscelesTrapezoid", "図形", "Shape"),
    ("decagon", "十角形", "Decagon"),
    ("heptagon", "七角形", "Heptagon"),
    ("dodecagon", "十二角形", "Dodecagon"),
    ("star6", "星: 6 pt", "6-Point Star"),
    ("star7", "星: 7 pt", "7-Point Star"),
    ("star10", "星: 10 pt", "10-Point Star"),
    ("star12", "星: 12 pt", "12-Point Star"),
    (
        "round1Rect",
        "四角形: 1 つの角を丸める",
        "Round Single Corner Rectangle",
    ),
    (
        "round2SameRect",
        "四角形: 上の 2 つの角を丸める",
        "Round Same Side Corner Rectangle",
    ),
    (
        "round2DiagRect",
        "四角形: 対角を丸める",
        "Round Diagonal Corner Rectangle",
    ),
    (
        "snipRoundRect",
        "四角形: 1 つの角を切り取り 1 つの角を丸める",
        "Snip and Round Single Corner Rectangle",
    ),
    (
        "snip1Rect",
        "四角形: 1 つの角を切り取る",
        "Snip Single Corner Rectangle",
    ),
    (
        "snip2SameRect",
        "四角形: 上の 2 つの角を切り取る",
        "Snip Same Side Corner Rectangle",
    ),
    (
        "snip2DiagRect",
        "四角形: 対角を切り取る",
        "Snip Diagonal Corner Rectangle",
    ),
    ("frame", "フレーム", "Frame"),
    ("halfFrame", "フレーム (半分)", "Half Frame"),
    ("teardrop", "涙形", "Teardrop"),
    ("chord", "弦", "Chord"),
    ("corner", "L 字", "L-Shape"),
    ("mathPlus", "加算記号", "Plus"),
    ("mathMinus", "減算記号", "Minus"),
    ("mathMultiply", "乗算記号", "Multiply"),
    ("mathDivide", "除算記号", "Division"),
    ("mathEqual", "次の値と等しい", "Equal"),
    ("mathNotEqual", "等号否定", "Not Equal"),
    ("gear6", "図形", "Shape"),
    ("gear9", "図形", "Shape"),
    ("funnel", "図形", "Shape"),
    ("pieWedge", "部分円", "Pie"),
    ("leftCircularArrow", "図形", "Shape"),
    ("leftRightCircularArrow", "図形", "Shape"),
    ("swooshArrow", "図形", "Shape"),
    ("cloud", "雲", "Cloud"),
    ("lineInv", "直線コネクタ", "Straight Connector"),
];

/// The other kinds of objects: the element (`sp` of a text box `txBox`, `sp` drawn freely
/// without a preset), their names in Japanese and in English.
const OTHERS: &[(&str, &str, &str)] = &[
    ("textBox", "テキスト ボックス", "TextBox"),
    ("freeform", "フリーフォーム: 図形", "Freeform"),
    ("pic", "図", "Picture"),
    ("grpSp", "グループ化", "Group"),
    ("graphicFrame", "グラフ", "Chart"),
];

/// The names Excel gives what its VBA adds (`kind`: the `msoAutoShapeType` of
/// `Shapes.AddShape`, 1 to 111 in the order of [`SHAPES`]; `textBox`, `pic` and `line` for
/// `AddTextbox`, `AddPicture` and `AddLine`): the preset geometry, the name in Japanese and in
/// English.
pub(crate) fn added(kind: &str) -> Option<(&'static str, &'static str, &'static str)> {
    if let Ok(t) = kind.parse::<usize>() {
        return SHAPES.get(t.checked_sub(1)?).filter(|_| t <= 111).copied();
    }
    if kind == "line" {
        let (ja, en) = connector("line")?;
        return Some(("line", ja, en));
    }
    let o = OTHERS.iter().find(|o| o.0 == kind)?;
    Some((if kind == "textBox" { "rect" } else { "" }, o.1, o.2))
}

/// The names of a shape of the preset geometry `prst` (any of [`SHAPES`] but the connector
/// `lineInv`), in Japanese and in English.
pub(crate) fn preset_names(prst: &str) -> Option<(&'static str, &'static str)> {
    SHAPES
        .iter()
        .find(|s| s.0 == prst && prst != "lineInv")
        .map(|s| (s.1, s.2))
}

/// The `msoAutoShapeType` of a shape of the preset geometry `prst` (1 to 111), as
/// `Shape.AutoShapeType` reads it.
pub(crate) fn auto_shape_type(prst: &str) -> Option<usize> {
    SHAPES
        .iter()
        .take(111)
        .position(|s| s.0 == prst)
        .map(|i| i + 1)
}

/// The names of the connectors (`cxnSp`) by their preset geometry.
fn connector(prst: &str) -> Option<(&'static str, &'static str)> {
    Some(match prst {
        "line" => ("直線コネクタ", "Straight Connector"),
        "straightConnector1" => ("直線矢印コネクタ", "Straight Arrow Connector"),
        p if p.starts_with("bentConnector") => ("コネクタ: カギ線", "Elbow Connector"),
        p if p.starts_with("curvedConnector") => ("コネクタ: 曲線", "Curved Connector"),
        _ => return None,
    })
}

/// The name Excel's VBA gives the object named `name` in the file, with the id `id`: the element
/// (`sp`, `cxnSp`, `pic`, `grpSp`, `graphicFrame`), its preset geometry (`prst`; "" for none) and
/// whether it is a text box. The name in English when it is the one Excel gives such an object
/// (in Japanese or English, with the number `id - 1`; a name of an older version of Excel,
/// "円/楕円 2", is not), else `name`.
pub(crate) fn vba_name(element: &str, prst: &str, text_box: bool, id: u32, name: &str) -> String {
    match default_of(element, prst, text_box, id, name) {
        Some((_, en)) => format!("{en} {}", id - 1),
        None => name.to_string(),
    }
}

/// When `name` is the name Excel gives the object (`vba_name`), the name of its kind as the
/// file has it ("正方形/長方形" of "正方形/長方形 1"): what Excel names a copy of it with the
/// copy's number.
pub(crate) fn default_base<'a>(
    element: &str,
    prst: &str,
    text_box: bool,
    id: u32,
    name: &'a str,
) -> Option<&'a str> {
    default_of(element, prst, text_box, id, name)?;
    name.rsplit_once(' ').map(|(base, _)| base)
}

/// The names of the kind of the object in Japanese and English, when `name` is one of them with
/// the number `id - 1`.
fn default_of(
    element: &str,
    prst: &str,
    text_box: bool,
    id: u32,
    name: &str,
) -> Option<(&'static str, &'static str)> {
    let number = id.checked_sub(1)?;
    let base = name.strip_suffix(&format!(" {number}"))?;
    let names = match element {
        "sp" if text_box => OTHERS.iter().find(|o| o.0 == "textBox").map(|o| (o.1, o.2)),
        "sp" if prst.is_empty() => OTHERS
            .iter()
            .find(|o| o.0 == "freeform")
            .map(|o| (o.1, o.2)),
        "sp" => SHAPES.iter().find(|s| s.0 == prst).map(|s| (s.1, s.2)),
        "cxnSp" => connector(prst),
        _ => OTHERS.iter().find(|o| o.0 == element).map(|o| (o.1, o.2)),
    };
    names.filter(|(ja, en)| base == *ja || base == *en)
}

#[cfg(test)]
mod tests {
    use super::vba_name;

    #[test]
    fn what_vba_adds_is_named_by_its_kind() {
        use super::{added, auto_shape_type};
        // msoShapeRectangle, msoShapeFlowchartProcess, msoShapeLineCallout1 (the table is in
        // the order of msoAutoShapeType up to 111).
        assert_eq!(added("1"), Some(("rect", "正方形/長方形", "Rectangle")));
        assert_eq!(added("61").unwrap().0, "flowChartProcess");
        assert_eq!(added("109").unwrap().2, "Line Callout 1");
        assert_eq!(added("112"), None);
        assert_eq!(added("textBox").unwrap().2, "TextBox");
        assert_eq!(added("line").unwrap().2, "Straight Connector");
        assert_eq!(added("pic").unwrap().1, "図");
        assert_eq!(auto_shape_type("star5"), Some(92));
        assert_eq!(auto_shape_type("star6"), None);
    }

    #[test]
    fn default_names_are_read_in_english() {
        assert_eq!(
            vba_name("sp", "rect", false, 2, "正方形/長方形 1"),
            "Rectangle 1"
        );
        assert_eq!(
            vba_name("sp", "rect", true, 4, "テキスト ボックス 3"),
            "TextBox 3"
        );
        assert_eq!(
            vba_name("sp", "borderCallout1", false, 6, "吹き出し: 線 5"),
            "Line Callout 1 5"
        );
        assert_eq!(vba_name("pic", "rect", false, 8, "図 7"), "Picture 7");
        assert_eq!(
            vba_name("grpSp", "", false, 13, "グループ化 12"),
            "Group 12"
        );
        assert_eq!(
            vba_name("cxnSp", "line", false, 5, "直線コネクタ 4"),
            "Straight Connector 4"
        );
        assert_eq!(
            vba_name(
                "cxnSp",
                "straightConnector1",
                false,
                9,
                "直線矢印コネクタ 8"
            ),
            "Straight Arrow Connector 8"
        );
        assert_eq!(
            vba_name("sp", "", false, 3, "フリーフォーム: 図形 2"),
            "Freeform 2"
        );
        assert_eq!(vba_name("sp", "ellipse", false, 3, "Oval 2"), "Oval 2");
        // Another number, another kind's name, a name of an older Excel, a name of its own: as they are.
        assert_eq!(
            vba_name("sp", "rect", false, 10, "正方形/長方形 99"),
            "正方形/長方形 99"
        );
        assert_eq!(vba_name("sp", "rect", false, 200, "楕円 199"), "楕円 199");
        assert_eq!(
            vba_name("sp", "ellipse", false, 3, "円/楕円 2"),
            "円/楕円 2"
        );
        assert_eq!(
            vba_name(
                "sp",
                "borderCallout2",
                false,
                118,
                "線吹き出し 2 (枠付き) 117"
            ),
            "線吹き出し 2 (枠付き) 117"
        );
        assert_eq!(vba_name("sp", "rect", false, 9, "MyBox"), "MyBox");
    }
}
