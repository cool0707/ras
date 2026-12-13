//! Where the summaries of a sheet's groups are (データ > アウトライン > 設定: 詳細データの下,
//! 詳細データの右), which a sheet with a table cannot change.

use gridcraft_core::RangeRef;

/// `outline`: what is done to the outline of a sheet.
#[derive(Clone, Debug, PartialEq)]
pub enum OutlineChange {
    /// The details of the summary row (`columns`: column) `at` hidden or shown again
    /// (`Range.ShowDetail`; a line inside a group stands for the group's summary).
    Detail { at: u32, columns: bool, show: bool },
    /// The rows and the columns shown down to a level (1 to 8), the deeper ones hidden: the
    /// buttons 1 2 3 of the outline (`Outline.ShowLevels`). None leaves a direction as it is.
    Levels { rows: Option<u8>, cols: Option<u8> },
    /// The level (1 to 8; 1: in no group) of whole rows or columns (`Range.OutlineLevel`).
    Level {
        range: RangeRef,
        columns: bool,
        level: u8,
    },
    /// アウトラインのクリア: the rows and columns of the range (None: of the sheet) in no group.
    Clear { range: Option<RangeRef> },
    /// Where the summaries are: below the rows, right of the columns (None: as it is).
    Summary {
        below: Option<bool>,
        right: Option<bool>,
    },
}

/// What Excel does not do (error 1004 in VBA; its dialog does nothing).
pub(crate) fn summary_with_table() -> &'static str {
    ras_i18n::tr!(
        "テーブルのあるシートでは、集計行・集計列の位置を変更できません（Excel でもエラーになります）",
        "Where the summary rows and columns are cannot be changed on a sheet with a table (Excel raises an error too)"
    )
}
