//! What a sheet keeps of how it is shown and printed, as an edit says it: its view (表示 >
//! ブックの表示・表示・ズーム: the page break preview, the gridlines, the headings, the zoom), its
//! page breaks (ページ レイアウト > ページ設定), and the sheets an advanced filter (データ > 詳細設定)
//! copied to.

use gridcraft_core::CellRef;

/// How a sheet is shown (`sheetView`): None leaves a setting as it is.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ViewChange {
    /// The zoom (10 to 400) of the view it is shown in (after `mode`).
    pub zoom: Option<u32>,
    pub mode: Option<ViewMode>,
    pub gridlines: Option<bool>,
    pub headings: Option<bool>,
}

/// 表示 > ブックの表示: 標準, 改ページ プレビュー, ページ レイアウト.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum ViewMode {
    Normal,
    PageBreakPreview,
    PageLayout,
}

impl ViewMode {
    pub fn parse(text: &str) -> Option<ViewMode> {
        match text {
            "normal" => Some(ViewMode::Normal),
            "pageBreakPreview" => Some(ViewMode::PageBreakPreview),
            "pageLayout" => Some(ViewMode::PageLayout),
            _ => None,
        }
    }
}

/// ページ レイアウト > 改ページ: a break put above and left of a cell, taken away there, or all
/// of them taken away.
#[derive(Clone, Debug, PartialEq)]
pub enum BreakChange {
    Insert(CellRef),
    Remove(CellRef),
    Reset,
    /// The break that starts a page at the row `from` (`columns`: at the column) dragged to
    /// `to`, or off the area printed (None), as the page break preview does it
    /// (`Book::plan_break_move`).
    Move {
        columns: bool,
        from: u32,
        to: Option<u32>,
    },
    /// The breaks of the rows (`columns`: of the columns) set by hand at `remove` taken away,
    /// one put at `add`.
    Edit {
        columns: bool,
        remove: Vec<u32>,
        add: Vec<u32>,
    },
}

/// The sheets of the file filtered in place by an advanced filter (in filter mode, without an
/// AutoFilter): "クリア" shows their rows again.
pub(crate) fn advanced_sheets(
    file: &umya_spreadsheet::Workbook,
) -> std::collections::HashSet<String> {
    file.sheet_collection()
        .iter()
        .filter(|ws| ws.filter_mode() && ws.auto_filter().is_none())
        .map(|ws| ws.name().to_string())
        .collect()
}
