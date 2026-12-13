//! Edits of a workbook file made as Excel makes them — cells typed into, cleared, copied and
//! moved, cells, rows and columns inserted and deleted — and written back into the file
//! (`ras book edit`, the grid of the editor).
//!
//! The edit itself is the stand-in's ([`Book`]): it knows what moves, which formulas follow and
//! what they come to. Saving the stand-in's workbook would lose what it does not hold (the
//! controls of the sheets, the signature of the VBA project, ...), so the file is not written
//! from it. Two snapshots of its cells — the workbook as read, and after the edit — tell which
//! cells changed, and only those are written again into the parts of the file; every other
//! byte of the package stays what it was.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;

use gridcraft_core::{CellRef, RangeRef};
use gridcraft_formula::adjust::{Axis, Edit};
use ras_ovba::package::{self, Package};
use serde_json::Value as Json;

use crate::book::live::Changes;
use crate::book::snapshot::{CellState, Raw, Snapshot, Styles};
use crate::book::{Book, MAX_COLS, MAX_ROWS, Paste, PasteOp, PasteWhat, SortKey, SortOn, Val};

mod chart;
mod comments;
mod conditional;
pub(crate) mod controls;
mod drawing;
mod headers;
mod insert;
pub mod live;
mod macros;
mod metadata;
mod model;
mod names;
mod objects;
mod outline;
mod page;
mod panes;
mod scan;
mod setup;
mod structure;
mod styles;
mod tabs;
#[cfg(test)]
mod tests;
mod validation;

#[cfg(test)]
pub(crate) use comments::threads_of;
pub(crate) use conditional::rules_of as conditional_rules;
pub(crate) use conditional::{COND_SIDES, check_managed, formula_of, operand};

/// The media type of a picture (`image/png` when it is not known).
pub(crate) fn picture_mime(data: &[u8]) -> &'static str {
    drawing::picture_info(data).map_or("image/png", |i| i.1)
}

/// The size of a picture in pixels of 96 dpi, as Excel sizes it (`drawing::picture_info`).
pub(crate) fn picture_size(data: &[u8]) -> Option<(f64, f64)> {
    drawing::picture_info(data).map(|i| i.2)
}
pub(crate) use chart::chart_doc;
pub(crate) use chart::chart_json;
pub use chart::{Categories, Chart, ChartEdit, ChartKind, ChartSeries, ChartTitle, SeriesName};
pub use conditional::{CondFormat, CondRule, Managed, Threshold};
pub(crate) use drawing::shape_base;
pub use model::{apply_on_model, edit_book, on_model};
pub(crate) use names::names_of;
pub use names::{NameChange, NameDef};
pub use objects::Find;
#[cfg(test)]
pub(crate) use objects::resolve as find_object;
pub(crate) use objects::{Candidate, Found as FoundObject, resolve_in as find_object_in};
pub use outline::OutlineChange;
pub(crate) use outline::summary_with_table;
pub(crate) use page::advanced_sheets;
pub use page::{BreakChange, ViewChange, ViewMode};
use scan::Edits;
pub use setup::{
    COMMENTS, ERRORS, HeaderPicture, PICTURE_PLACES, PageExtra, PictureChange, SetupChange,
    TitleLines, join_parts, picture_key,
};
pub(crate) use setup::{
    MARGIN_NAMES, MARGINS_NORMAL, PAPERS, changed_header, paper_known, split_header, titles_of,
    titles_text,
};
pub use tabs::BookProtect;

/// The icon sets of conditional formats, as the file names them (`XlIconSet` 1 to 20).
pub const ICON_SETS: [&str; 20] = [
    "3Arrows",
    "3ArrowsGray",
    "3Flags",
    "3TrafficLights1",
    "3TrafficLights2",
    "3Signs",
    "3Symbols",
    "3Symbols2",
    "4Arrows",
    "4ArrowsGray",
    "4RedToBlack",
    "4Rating",
    "4TrafficLights",
    "5Arrows",
    "5ArrowsGray",
    "5Rating",
    "5Quarters",
    "3Stars",
    "3Triangles",
    "5Boxes",
];
pub(crate) use tabs::{
    ALLOWS, book_protection, hash_fits, hashed, hidden_headings, protections, wrong_book_password,
    wrong_sheet_password,
};
pub use validation::Validation;

type Result<T> = std::result::Result<T, String>;

/// The most cells one entry (`set`, `values`, `copy`, `fill`) writes.
const MAX_CELLS: u64 = 200_000;

/// One edit, as the grid asks for it.
#[derive(Clone, Debug, PartialEq)]
pub enum Op {
    /// Text typed into every cell of `range` (a formula's relative references move from the
    /// first cell, as with Ctrl+Enter).
    Set {
        sheet: String,
        range: RangeRef,
        text: String,
    },
    /// Texts typed into the cells from `at` on, row by row (text pasted from outside).
    Values {
        sheet: String,
        at: CellRef,
        rows: Vec<Vec<String>>,
    },
    /// The contents of the cells go; their formats stay.
    Clear { sheet: String, range: RangeRef },
    /// Cells inserted at `range`: those there move down (`right`: to the right). Whole rows
    /// and columns when `range` spans the sheet.
    Insert {
        sheet: String,
        range: RangeRef,
        right: bool,
    },
    /// The cells of `range` deleted: those below move up (`left`: those to the right, left).
    Delete {
        sheet: String,
        range: RangeRef,
        left: bool,
    },
    /// The cells of `from` pasted at `to` (repeated over it when it is a multiple of `from`).
    Copy {
        sheet: String,
        from_sheet: String,
        from: RangeRef,
        to: RangeRef,
    },
    /// What of the cells of `from` is pasted at `to` ("形式を選択して貼り付け"): formulas, values,
    /// formats, ..., with an operation on the cells there, empty cells skipped, rows and
    /// columns swapped.
    PasteSpecial {
        sheet: String,
        from_sheet: String,
        from: RangeRef,
        to: RangeRef,
        paste: Paste,
    },
    /// The cells of `from` moved to `to` (cut and paste).
    Move {
        sheet: String,
        from_sheet: String,
        from: RangeRef,
        to: CellRef,
    },
    /// The first row of `range` copied into its other rows (`right`: the first column into
    /// the other columns).
    Fill {
        sheet: String,
        range: RangeRef,
        right: bool,
    },
    /// Formats given to the cells of `range` (`set`: what the grid's toolbar sets).
    Format {
        sheet: String,
        range: RangeRef,
        set: Vec<(String, Json)>,
    },
    /// The cells get the default format, and are no longer merged.
    ClearFormats { sheet: String, range: RangeRef },
    /// The width of whole columns, or the height of whole rows, in pixels as the grid draws.
    Size {
        sheet: String,
        range: RangeRef,
        columns: bool,
        px: f64,
    },
    /// Rows not given a height fit to their fonts: (row, px), as the grid works them out (the
    /// browser has the fonts). Rows given a height are left as they are.
    Fit {
        sheet: String,
        rows: Vec<(u32, f64)>,
    },
    /// The rows (`columns`: the columns) of `range` fit to what its cells show, as
    /// `Range.AutoFit` (the sizes estimated from the fonts' names and sizes).
    AutoFit {
        sheet: String,
        range: RangeRef,
        columns: bool,
    },
    /// Whole rows or columns hidden, or shown again.
    Hide {
        sheet: String,
        range: RangeRef,
        columns: bool,
        hidden: bool,
    },
    /// The cells of `range` merged (`across`: each of its rows on its own), or taken apart.
    Merge {
        sheet: String,
        range: RangeRef,
        across: bool,
        on: bool,
    },
    /// The rows of `range` sorted by the columns of `keys` (each descending or not, by values,
    /// a color or an icon), the first first. A single cell stands for the data around it; `header`: its first row is headings
    /// (None: guessed).
    Sort {
        sheet: String,
        range: RangeRef,
        keys: Vec<(u32, bool, SortOn)>,
        header: Option<bool>,
    },
    /// The sheet's filter put on `range` (a single cell: the data around it), or taken away.
    Filter {
        sheet: String,
        range: Option<RangeRef>,
    },
    /// The rows shown by a column of the filter: those whose cell shows one of a list of values
    /// (and the empty ones), passes one or two comparisons, or is among the largest or smallest;
    /// None: no longer filtered by the column.
    FilterBy {
        sheet: String,
        column: u32,
        show: Option<crate::book::FilterCriterion>,
        /// The table whose filter it is (its heading's button), else the sheet's filter.
        table: Option<String>,
    },
    /// The fill handle: `from` continued over `to` (a series of numbers or dates, texts that
    /// end in a number, formulas with their references moved; anything else repeated).
    Autofill {
        sheet: String,
        from: RangeRef,
        to: RangeRef,
    },
    /// The macro (`Sheet1.button1Click`) a shape or a form control runs when it is clicked:
    /// Excel's "マクロの登録". The object by its name, or a form control by its shape (`shape`:
    /// 1025 for `_x0000_s1025`).
    Macro {
        sheet: String,
        object: String,
        shape: Option<u32>,
        name: String,
    },
    /// The rows above `at` and the columns to its left frozen ("ウィンドウ枠の固定"); None (or
    /// A1): no longer frozen.
    Freeze { sheet: String, at: Option<CellRef> },
    /// The window split above `at` and to the left of it, counted from the top left cell shown
    /// (Excel's 表示 → 分割 there); None (or the top left cell): no longer split.
    Split { sheet: String, at: Option<CellRef> },
    /// A link to another workbook (`link`: its path as `ras book dump` lists it, or its file
    /// name) broken, changed to the workbook `to` or brought up to date ("リンクの編集"). The
    /// paths are from `folder`, the folder of the workbook edited (`ras book edit` gives it).
    ExternalLink {
        action: LinkAction,
        link: String,
        to: String,
        folder: Option<String>,
    },
    /// A hyperlink given to the cells of `range` (in place of the ones they have): Excel's
    /// "リンクの挿入"; None: their hyperlinks taken away ("ハイパーリンクの削除").
    Link {
        sheet: String,
        range: RangeRef,
        link: Option<Link>,
    },
    /// The note of the cell `at` (in place of the one it has): Excel's "新しいメモ" and
    /// "メモの編集"; None: taken away ("メモの削除").
    Note {
        sheet: String,
        at: CellRef,
        text: Option<String>,
        author: String,
    },
    /// A shape put on the sheet (挿入 > 図形; `kind` one of `drawing::SHAPES`: `rect`, `ellipse`,
    /// ..., `textBox`, `line`, `arrow`), saying `text`. `flip`: a line drawn right to left,
    /// bottom to top.
    Shape {
        sheet: String,
        kind: String,
        place: Place,
        text: String,
        flip: (bool, bool),
        /// Its name and id (None: as Excel names and numbers a new one; the id where the
        /// drawing has it already too).
        name: Option<String>,
        id: Option<u32>,
    },
    /// A picture (PNG, JPEG, GIF, BMP) put on the sheet (挿入 > 画像), named and numbered as
    /// `shape`'s.
    Picture {
        sheet: String,
        place: Place,
        data: Vec<u8>,
        name: Option<String>,
        id: Option<u32>,
    },
    /// An object of the sheet's drawing (a shape, a picture, a chart; by its name) moved and
    /// sized, given a text (a shape), a fill, a line, a rotation, brought forward or sent
    /// backward, or deleted.
    Object {
        sheet: String,
        name: String,
        /// Found by what it shows instead of its name.
        find: Option<Box<Find>>,
        change: Box<ObjectChange>,
    },
    /// A drawing object duplicated (複製): the copy at `place`, else 12 points right of and
    /// below the original; named `rename`, else as Excel names a copy.
    Duplicate {
        sheet: String,
        name: String,
        find: Option<Box<Find>>,
        place: Option<Place>,
        rename: Option<String>,
    },
    /// A form control put on the sheet (開発 > 挿入 > フォーム コントロール).
    Control { sheet: String, control: FormControl },
    /// An ActiveX control of Microsoft Forms 2.0 put on the sheet (開発 > 挿入 > ActiveX
    /// コントロール): `control` one of `controls::ACTIVEX_KINDS` (`commandButton`, `textBox`,
    /// ...), named `name` (None: as Excel names it, `CommandButton1`), showing `text` (its
    /// caption, its name when None; the value of a text or combo box).
    ActiveX {
        sheet: String,
        control: String,
        place: Place,
        name: Option<String>,
        text: Option<String>,
        /// Its font (None: Yu Gothic UI 10pt, as the playground and VS Code put; Segoe UI 10pt in
        /// a workbook that is not Japanese, [`japanese_book`]).
        font: Option<NewFont>,
    },
    /// The sheets changed from their tabs: one added, copied, removed or renamed (and its file
    /// in `objects/` left to the editor).
    Sheet { edit: ras_ovba::SheetEdit },
    /// The color of the tab of `sheet` ("シート見出しの色"): `#RRGGBB`, or none.
    TabColor {
        sheet: String,
        color: Option<String>,
    },
    /// The sheet hidden (ホーム > 書式 > 非表示/再表示 > シートを表示しない) or shown again.
    SheetVisible { sheet: String, visible: bool },
    /// The sheet moved before the sheet `before` (None: to the end) ("シートの移動またはコピー").
    MoveSheet {
        sheet: String,
        before: Option<String>,
    },
    /// The sheet protected or no longer (ホーム > 書式 > シートの保護).
    Protect {
        sheet: String,
        change: tabs::Protect,
    },
    /// The width of the columns given none (ホーム > 書式 > 既定の幅), in characters.
    StandardWidth { sheet: String, width: f64 },
    /// A table made of `range` (a single cell: the data around it), as Excel's "テーブルの作成"
    /// makes it. `header`: its first row is the headings; otherwise a row of headings (列1,
    /// 列2, ...) is inserted above it.
    Table {
        sheet: String,
        range: RangeRef,
        header: bool,
        name: Option<String>,
    },
    /// The table `table` made to cover `range` (テーブルのサイズ変更): see `insert::table_resize`.
    TableResize {
        sheet: String,
        table: String,
        range: RangeRef,
    },
    /// A conditional format put on the cells of `ranges` (ホーム > 条件付き書式), first in
    /// priority; None: the rules of those cells cleared ("選択したセルからルールをクリア",
    /// "シート全体からルールをクリア" with the whole sheet).
    Conditional {
        sheet: String,
        ranges: Vec<RangeRef>,
        rule: Option<CondRule>,
    },
    /// The conditional formats of the sheet as "条件付き書式ルールの管理" leaves them: in this
    /// order of priority; those not listed deleted.
    ConditionalRules { sheet: String, rules: Vec<Managed> },
    /// A name of the workbook defined, changed or deleted (数式 > 名前の管理).
    Name { change: NameChange },
    /// An input rule put on the cells of `ranges` (データ > データの入力規則), the rules they had
    /// taken off them; None: the rules of those cells cleared ("すべてクリア").
    Validation {
        sheet: String,
        ranges: Vec<RangeRef>,
        rule: Option<Validation>,
    },
    /// The cells of `range` checked against their input rules (after the edits before it, as
    /// Excel checks what is typed): a value a rule of the style "停止" does not allow stops the
    /// edit with the rule's message. (The grid checks the rules it can work out itself; it asks
    /// this for those it cannot: of a formula, of values that are formulas.)
    Validate { sheet: String, range: RangeRef },
    /// The text typed into the cells of `range` (by the `set` before it) laid out in runs of
    /// their own fonts (the `runs` of `set`): some of its characters red, bigger, struck
    /// through, as Excel formats the characters of a cell being typed into.
    Rich {
        sheet: String,
        range: RangeRef,
        runs: Vec<crate::book::rich::RichRun>,
    },
    /// データ > 重複の削除: the rows of `range` (a single cell: the data around it) that repeat
    /// an earlier row in the columns `columns` (None: all of them) deleted, the rows below them
    /// moving up inside the range. `header`: its first row is headings (None: guessed).
    RemoveDuplicates {
        sheet: String,
        range: RangeRef,
        columns: Option<Vec<u32>>,
        header: Option<bool>,
    },
    /// データ > 詳細設定 ("フィルター オプションの設定"): the rows of the list `list` (headings
    /// first; a single cell: the data around it) that pass the criteria of `criteria` (on a
    /// sheet), only the first of the same rows when `unique`; copied to `copy_to`, or the
    /// others hidden.
    AdvancedFilter {
        sheet: String,
        list: RangeRef,
        criteria: Option<(String, RangeRef)>,
        copy_to: Option<(String, RangeRef)>,
        unique: bool,
    },
    /// データ > クリア: the rows the filters of the sheet hide (an AutoFilter's, a table's, an
    /// advanced filter's) shown again.
    ShowAll { sheet: String },
    /// 表示: the page break preview, the gridlines, the headings and the zoom of the sheet,
    /// saved with the workbook.
    View { sheet: String, change: ViewChange },
    /// ページ レイアウト > 印刷範囲: the areas printed (none: the print area cleared).
    PrintArea { sheet: String, areas: Vec<RangeRef> },
    /// ページ レイアウト > 改ページ.
    PageBreak { sheet: String, change: BreakChange },
    /// データ > グループ化 (`on`) / グループ解除: whole rows or columns one level deeper in the
    /// outline of the sheet, or one less.
    Group {
        sheet: String,
        range: RangeRef,
        columns: bool,
        on: bool,
    },
    /// データ > アウトライン: the details of a group hidden or shown, the levels shown, a level
    /// given, the outline cleared, where the summaries are.
    Outline {
        sheet: String,
        change: OutlineChange,
    },
    /// 校閲 > 新しいコメント: the threaded comment of a cell written, replied to, resolved or
    /// taken away (by `author` at `date`: the user of the computer, now, when None).
    Comment {
        sheet: String,
        at: CellRef,
        change: crate::threads::Change,
        author: Option<String>,
        date: Option<String>,
    },
    /// 校閲 > ブックの保護: the structure of the workbook (its sheets) protected, or no longer.
    ProtectWorkbook { change: BookProtect },
    /// ページ レイアウト > ページ設定: how the sheet is printed (the paper, the orientation, the
    /// scale, the margins, the header and footer, the title rows and columns).
    PageSetup {
        sheet: String,
        change: Box<SetupChange>,
    },
    /// 挿入 > グラフ: a chart of a range of data put on the sheet, or one of its charts changed
    /// (its kind, its data, its title, its legend).
    Chart { sheet: String, edit: Box<ChartEdit> },
    /// データ > 区切り位置: the texts of the cells of `range` (one column) taken apart at
    /// delimiters or fixed widths and entered from `to` on (None: over them).
    TextToColumns {
        sheet: String,
        range: RangeRef,
        to: Option<CellRef>,
        how: Box<crate::book::TextColumns>,
    },
}

/// Where an object of the drawing goes.
#[derive(Clone, Debug, PartialEq)]
pub enum Place {
    /// Over the cells of a range: from the top left of its first cell to the bottom right of its
    /// last.
    Cells(RangeRef),
    /// `dx`, `dy` pixels (as the grid draws them at 100%) right of and below the top left of the
    /// cell `at`, `width` × `height` pixels (None: the object's own size; one of them: the other
    /// keeps the proportion).
    At {
        at: CellRef,
        dx: f64,
        dy: f64,
        width: Option<f64>,
        height: Option<f64>,
    },
}

/// A new form control.
#[derive(Clone, Debug, PartialEq)]
pub struct FormControl {
    /// `button`, `checkBox`, `optionButton`, `label`, `groupBox`, `listBox`, `comboBox`,
    /// `spinner`, `scrollBar`.
    pub kind: String,
    pub place: Place,
    /// What it shows (a button, a check box, ...; its name when None).
    pub text: Option<String>,
    /// The macro it runs (`Module1.run`).
    pub macro_name: Option<String>,
    /// The cell it is linked to (`$B$2`), and (a list or combo box) the cells of its items
    /// (`items` in the edit).
    pub link: Option<String>,
    pub range: Option<String>,
    /// A check box or an option button checked.
    pub checked: bool,
    /// A spin button's or a scroll bar's value, least and greatest, step and page.
    pub value: Option<i64>,
    pub min: Option<i64>,
    pub max: Option<i64>,
    pub step: Option<i64>,
    pub page: Option<i64>,
    /// A scroll bar across.
    pub horizontal: bool,
    /// The font of its text (None: Yu Gothic UI 10pt; Segoe UI 10pt in a workbook that is not
    /// Japanese, [`japanese_book`]).
    pub font: Option<NewFont>,
    /// Its name and the number of its shape (None: as Excel names and numbers a new one; the
    /// number where the sheet has it already too).
    pub name: Option<String>,
    pub shape: Option<u32>,
}

/// The font a new control is made with (`font` of `control` and `activeX`): its name, its size
/// in points and (an ActiveX control) its character set.
#[derive(Clone, Debug, PartialEq)]
pub struct NewFont {
    pub name: String,
    pub size: f64,
    pub charset: Option<u8>,
}

/// What an `object` edit changes of an object of the drawing (None: what it has stays).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ObjectChange {
    /// The object by the number of its shape (a form control: 1025 for `_x0000_s1025`), when
    /// it is not named.
    pub shape: Option<u32>,
    /// The drawing object of this id (its `cNvPr`'s), when it was found other than by its name
    /// (`find`: names can be the same).
    pub id: Option<u32>,
    /// Moved and sized.
    pub place: Option<Place>,
    /// The text of a shape.
    pub text: Option<String>,
    /// The fill (`RRGGBB`; None: 塗りつぶしなし), of a shape or a picture.
    pub fill: Option<Option<String>>,
    /// The color of the line (`RRGGBB`; None: 線なし), and its width in points.
    pub line: Option<Option<String>>,
    pub line_width: Option<f64>,
    /// The rotation clockwise in degrees, and whether it is flipped.
    pub rotation: Option<f64>,
    pub flip_h: Option<bool>,
    pub flip_v: Option<bool>,
    /// The adjust values of a preset shape (`a:avLst` of its `prstGeom`: `adj`, `adj1`, ...),
    /// as its 調整ハンドル change them; the others it has stay.
    pub adjust: Option<Vec<(String, i64)>>,
    /// Its place among the objects drawn over one another.
    pub order: Option<Order>,
    pub delete: bool,
    /// A form control's linked cell and (a list or combo box) the cells of its items (None in
    /// them: none), whether it is checked, a spin button's or scroll bar's value, least and
    /// greatest, step and page.
    pub link: Option<Option<String>>,
    pub items: Option<Option<String>>,
    pub checked: Option<bool>,
    /// The item selected in a list or combo box (1 for the first; 0: none).
    pub selected: Option<i64>,
    pub value: Option<i64>,
    pub min: Option<i64>,
    pub max: Option<i64>,
    pub step: Option<i64>,
    pub page: Option<i64>,
    /// The text box of a shape (its `bodyPr`): 垂直方向の配置 (`t`, `ctr`, `b`), 図形内でテキストを
    /// 折り返す, and the margins (左, 上, 右, 下; points; None in them: what it has stays).
    pub text_anchor: Option<String>,
    pub text_wrap: Option<bool>,
    pub inset: Option<[Option<f64>; 4]>,
    /// テキストを図形からはみ出して表示する: across and down (`overflow`, `clip`; down also
    /// `ellipsis`), as `TextFrame.HorizontalOverflow` / `VerticalOverflow` set them.
    pub horz_overflow: Option<String>,
    pub vert_overflow: Option<String>,
    /// テキストに合わせて図形のサイズを調整する (`spAutoFit`; `TextFrame2.AutoSize`).
    pub text_auto_fit: Option<bool>,
    /// A form button's 配置 (横位置: `left`, `center`, `right`, `justify`, `distributed`; 縦位置:
    /// `top`, `center`, `bottom`, `justify`, `distributed`) and its 余白 自動 (true) or given
    /// (`inset`).
    pub text_align: Option<String>,
    pub text_valign: Option<String>,
    pub inset_auto: Option<bool>,
    /// 効果 (its `effectLst`): 影 (外側), 光彩, 反射 (None in them: none; the values not given
    /// stay as it has them, or as Excel's first preset).
    pub shadow: Option<Option<Effect>>,
    pub glow: Option<Option<Effect>>,
    pub reflection: Option<Option<Effect>>,
    /// プロパティ: オブジェクトの位置関係 (`twoCell` セルに合わせて移動やサイズ変更をする,
    /// `oneCell` セルに合わせて移動するがサイズ変更はしない, `absolute` セルに合わせて移動や
    /// サイズ変更をしない), オブジェクトを印刷する, ロック, テキストをロックする.
    pub placement: Option<String>,
    pub print: Option<bool>,
    pub locked: Option<bool>,
    pub lock_text: Option<bool>,
    /// An ActiveX control's 代替テキスト (its `controlPr`'s `altText`; empty: none).
    pub alt_text: Option<String>,
    /// Its new name (名前ボックス): one no other object of the sheet has. An ActiveX control's
    /// is the name VBA knows it by (`CommandButton1`), so it must be an identifier.
    pub rename: Option<String>,
    /// Hidden (`Shape.Visible` False) or shown.
    pub hidden: Option<bool>,
    /// The macro it runs when it is clicked (マクロの登録; `Shape.OnAction`; None in it: none),
    /// written as given (`Module1.run`), as Excel writes what VBA assigns.
    pub macro_name: Option<Option<String>>,
    /// An ActiveX control's own properties (Microsoft Forms): its font, colors, ...
    pub control_format: Option<ControlFormat>,
}

/// What an ActiveX control's properties (Microsoft Forms 2.0, kept in its data) an `object`
/// edit changes (None: what it has stays): its font (名前, サイズ in points, 太字, 斜体, 下線,
/// 取り消し線), ForeColor and BackColor (`RRGGBB`; None in them: the default of its type),
/// BackStyle (true: 不透明), Enabled, WordWrap, AutoSize.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ControlFormat {
    pub font_name: Option<String>,
    pub font_size: Option<f64>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strike: Option<bool>,
    pub fore_color: Option<Option<String>>,
    pub back_color: Option<Option<String>>,
    pub opaque: Option<bool>,
    pub enabled: Option<bool>,
    pub word_wrap: Option<bool>,
    pub auto_size: Option<bool>,
}

/// An effect of a shape as 図形の書式設定 > 効果 sets it (None: what it has stays): 色
/// (`RRGGBB`), 透明度 (%), サイズ (光彩: points; 反射: %), ぼかし and 距離 (points), 角度 (°).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Effect {
    pub color: Option<String>,
    pub transparency: Option<f64>,
    pub size: Option<f64>,
    pub blur: Option<f64>,
    pub angle: Option<f64>,
    pub distance: Option<f64>,
}

/// Where an object goes among those drawn over one another (配置 > 前面へ移動, ...).
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Order {
    /// 最前面へ移動.
    Front,
    /// 前面へ移動: over the object drawn after it.
    Forward,
    /// 背面へ移動: under the object drawn before it.
    Backward,
    /// 最背面へ移動.
    Back,
}

/// Where a hyperlink goes.
/// What `externalLink` does to a link.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum LinkAction {
    /// The formulas that use it become their values (`Workbook.BreakLink`).
    Break,
    /// Its formulas use another workbook (`Workbook.ChangeLink`).
    Change,
    /// Its values read again from the workbook (`Workbook.UpdateLink`).
    Update,
}

/// The edits of the external links (`externalLink`) with the folder of the workbook edited:
/// the links relative to it are there, and so are the workbooks they are changed to.
pub fn in_folder(ops: &mut [Op], folder: &std::path::Path) {
    let dir = std::path::absolute(folder).unwrap_or_else(|_| folder.to_path_buf());
    for op in ops {
        if let Op::ExternalLink { folder, .. } = op
            && folder.is_none()
        {
            *folder = Some(dir.to_string_lossy().into_owned());
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct Link {
    /// A web page or a file (`https://...`, `mailto:...`), or (`location`) a place in the
    /// workbook: `Sheet2!A1`, a name.
    pub target: String,
    pub location: bool,
    /// What the cell shows ("表示文字列"); empty: what it has.
    pub display: String,
    /// The tip shown over the cell ("ヒント設定").
    pub tip: String,
}

impl Op {
    /// An edit whose effects on every sheet are in what [`Book::snapshot`] gives of it (the
    /// cells, their formats, the sizes of rows and columns, merged cells).
    fn cells_only(&self) -> bool {
        matches!(
            self,
            Op::Set { .. }
                | Op::Values { .. }
                | Op::Clear { .. }
                | Op::Format { .. }
                | Op::ClearFormats { .. }
                | Op::Fill { .. }
                | Op::Copy { .. }
                | Op::PasteSpecial { .. }
                | Op::Move { .. }
                | Op::Autofill { .. }
                | Op::Merge { .. }
                | Op::Rich { .. }
                | Op::Validate { .. }
                | Op::Size { .. }
                | Op::Hide { .. }
                | Op::Fit { .. }
                | Op::AutoFit { .. }
        )
    }

    /// An edit whose effects on what a page draws of every sheet are told by the cells that
    /// differ and by the rows, columns, merged cells and filter of the sheets that do
    /// ([`changed_cells`]): the edits of the cells, the sheet's filter put on, taken away, or
    /// given the rows to show.
    fn told_by_cells(&self) -> bool {
        self.cells_only() || matches!(self, Op::Filter { .. } | Op::FilterBy { table: None, .. })
    }

    /// An edit of the objects drawn over a sheet (a shape or a picture put, an object moved,
    /// sized, formatted, deleted or copied, its macro) that leaves the cells, their formats and
    /// the rows and columns of every sheet as they are: made on the parts of the file, the
    /// workbook read of it staying that of the file edited ([`apply_parts`]). Not a control's
    /// state or value, which its linked cell takes.
    pub fn parts_only(&self) -> bool {
        match self {
            Op::Shape { .. } | Op::Picture { .. } | Op::Duplicate { .. } | Op::Macro { .. } => true,
            Op::Object { change, .. } => {
                change.link.is_none()
                    && change.items.is_none()
                    && change.checked.is_none()
                    && change.selected.is_none()
                    && change.value.is_none()
                    && change.min.is_none()
                    && change.max.is_none()
                    && change.step.is_none()
                    && change.page.is_none()
            }
            _ => false,
        }
    }

    /// Whether the edit changes what a sheet has besides its cells, its rows and its columns,
    /// and leaves those as they are: panes frozen or split, how the sheet is shown, whether it
    /// is, the color of its tab, its protection and the workbook's, its page setup, print area
    /// and page breaks, where the summaries of its groups are, its conditional formats, an
    /// input rule, a hyperlink, a
    /// note or a comment, a name defined (not renamed: the formulas that use it follow). It is
    /// made on the parts of the file that hold it, and read back into the
    /// workbook kept open without its cells ([`live::edit_meta`]).
    pub fn meta_only(&self) -> bool {
        match self {
            Op::Freeze { .. }
            | Op::View { .. }
            | Op::TabColor { .. }
            | Op::Protect { .. }
            | Op::Validation { .. }
            | Op::Link { .. }
            | Op::Note { .. }
            | Op::Comment { .. }
            | Op::PrintArea { .. }
            | Op::PageSetup { .. }
            | Op::Split { .. }
            | Op::Conditional { .. }
            | Op::ConditionalRules { .. }
            | Op::SheetVisible { .. }
            | Op::ProtectWorkbook { .. }
            | Op::PageBreak { .. }
            | Op::Outline {
                change: OutlineChange::Summary { .. },
                ..
            } => true,
            Op::Name { change } => match change {
                NameChange::Define {
                    old: Some((old, _)),
                    new,
                } => old == new.name.trim(),
                _ => true,
            },
            _ => false,
        }
    }

    /// An object put over a sheet that is drawn from the workbook's cells, or is a control: a
    /// chart put or changed, a form control or an ActiveX control added (not with a state or a
    /// value its linked cell takes). As the edits of the objects ([`Op::parts_only`]), it
    /// leaves the cells as they are; the workbook kept open makes it on the parts of its file
    /// ([`live::Live::edit_parts`]).
    pub fn puts_object(&self) -> bool {
        match self {
            Op::Chart { .. } | Op::ActiveX { .. } => true,
            Op::Control { control, .. } => {
                control.link.is_none()
                    || match control.kind.as_str() {
                        "checkBox" => !control.checked,
                        "spinner" | "scrollBar" => control.value.is_none(),
                        _ => true,
                    }
            }
            _ => false,
        }
    }

    /// The sheet of an edit of its objects ([`Op::parts_only`], [`Op::puts_object`]).
    pub fn parts_sheet(&self) -> Option<&str> {
        match self {
            Op::Chart { sheet, .. } | Op::ActiveX { sheet, .. } | Op::Control { sheet, .. } => {
                Some(sheet)
            }
            Op::Shape { sheet, .. }
            | Op::Picture { sheet, .. }
            | Op::Duplicate { sheet, .. }
            | Op::Macro { sheet, .. }
            | Op::Object { sheet, .. } => Some(sheet),
            _ => None,
        }
    }

    fn structural(&self) -> bool {
        matches!(
            self,
            Op::FilterBy { table: Some(_), .. }
                | Op::Insert { .. }
                | Op::Delete { .. }
                | Op::Macro { .. }
                | Op::Freeze { .. }
                | Op::Split { .. }
                | Op::ExternalLink { .. }
                | Op::Link { .. }
                | Op::Note { .. }
                | Op::Table { .. }
                | Op::TableResize { .. }
                | Op::Shape { .. }
                | Op::Picture { .. }
                | Op::Object { .. }
                | Op::Duplicate { .. }
                | Op::Control { .. }
                | Op::ActiveX { .. }
                | Op::Sheet { .. }
                | Op::TabColor { .. }
                | Op::SheetVisible { .. }
                | Op::MoveSheet { .. }
                | Op::Protect { .. }
                | Op::Conditional { .. }
                | Op::ConditionalRules { .. }
                | Op::Name { .. }
                | Op::Validation { .. }
                | Op::AdvancedFilter { .. }
                | Op::ShowAll { .. }
                | Op::View { .. }
                | Op::PrintArea { .. }
                | Op::PageSetup { .. }
                | Op::Comment { .. }
                | Op::ProtectWorkbook { .. }
                | Op::PageBreak { .. }
                | Op::Outline {
                    change: OutlineChange::Summary { .. },
                    ..
                }
                | Op::Chart { .. }
        )
    }
}

fn range_of(o: &Json, key: &str) -> Result<RangeRef> {
    let text = o
        .get(key)
        .and_then(Json::as_str)
        .ok_or_else(|| ras_i18n::trf!("`{key}` がありません", "`{key}` is missing"))?;
    RangeRef::parse(&text.replace('$', "")).ok_or_else(|| {
        ras_i18n::trf!(
            "範囲 `{text}` を読み取れません（A1:B2、3:5、B:D のように指定してください）",
            "Cannot read the range `{text}` (write it like A1:B2, 3:5 or B:D)"
        )
    })
}

/// Whole rows (`3:5`) or whole columns (`B:D`: true) of `range`.
fn lines_of(o: &Json) -> Result<(RangeRef, bool)> {
    let range = range_of(o, "range")?;
    let text = o.get("range").and_then(Json::as_str).unwrap_or_default();
    let columns = text
        .trim_start_matches('$')
        .starts_with(|c: char| c.is_ascii_alphabetic());
    let whole = if columns {
        range.is_full_cols()
    } else {
        range.is_full_rows()
    };
    if !whole {
        return Err(ras_i18n::trf!(
            "範囲 `{text}` は、行（3:5）か列（B:D）で指定してください",
            "The range `{text}` must be rows (3:5) or columns (B:D)"
        ));
    }
    Ok((range, columns))
}

/// A column given by its letters (`"B"`).
fn column_of(o: &Json, key: &str) -> Result<u32> {
    let text = o
        .get(key)
        .and_then(Json::as_str)
        .ok_or_else(|| ras_i18n::trf!("`{key}` がありません", "`{key}` is missing"))?;
    gridcraft_core::addr::letters_to_col(&text.trim().to_ascii_uppercase()).ok_or_else(|| {
        ras_i18n::trf!(
            "列 `{text}` を読み取れません（B のように指定してください）",
            "Cannot read the column `{text}` (write it like B)"
        )
    })
}

/// A key of `sort`: the column `by`, `desc`, and what it sorts by when not the values:
/// `fillColor`, `fontColor` or `icon` (as `filterBy` takes them; the cells that show it go
/// first, last when `desc`).
fn sort_key_of(k: &Json) -> Result<(u32, bool, SortOn)> {
    let on = if ["fillColor", "fontColor", "icon"]
        .iter()
        .any(|key| k.get(key).is_some())
    {
        SortOn::of_criterion(criterion_of(k)?)
    } else {
        SortOn::Values
    };
    Ok((
        column_of(k, "by")?,
        k.get("desc").and_then(Json::as_bool).unwrap_or(false),
        on,
    ))
}

/// What a column of the filter shows: `values` (and `blanks`), `criteria` (one or two
/// comparisons `[op, value]`, op one of = <> > >= < <=, the value with `*` and `?`; `and`),
/// `top` / `bottom` (how many, `percent`), or what the cells look like: `fillColor` (`#RRGGBB`,
/// or `none` for no fill), `fontColor` (`#RRGGBB`, or `auto` for the automatic color), `icon`
/// (`{ set, index }`, the icon of a conditional format's icon set from 1, or `none`).
fn criterion_of(o: &Json) -> Result<crate::book::FilterCriterion> {
    use crate::book::FilterCriterion as C;
    let text = |v: &Json| match v {
        Json::String(s) => s.clone(),
        other => other.to_string(),
    };
    for (key, plain) in [("fillColor", "none"), ("fontColor", "auto")] {
        let Some(v) = o.get(key) else {
            continue;
        };
        let color = match v.as_str() {
            Some(s) if s == plain => gridcraft_model::Color::Auto,
            Some(s) => {
                let hex = s.trim_start_matches('#');
                (hex.len() == 6)
                    .then(|| gridcraft_model::Color::from_hex(hex))
                    .flatten()
                    .ok_or_else(|| {
                        ras_i18n::trf!(
                            "`{key}` は #RRGGBB か `{plain}` です",
                            "`{key}` is #RRGGBB or `{plain}`"
                        )
                    })?
            }
            None => {
                return Err(ras_i18n::trf!(
                    "`{key}` は #RRGGBB か `{plain}` です",
                    "`{key}` is #RRGGBB or `{plain}`"
                ));
            }
        };
        return Ok(if key == "fillColor" {
            C::FillColor(color)
        } else {
            C::FontColor(color)
        });
    }
    if let Some(v) = o.get("icon") {
        let wrong = || {
            ras_i18n::tr!("`icon` は { \"set\": \"3TrafficLights1\", \"index\": 1 }（アイコン セットの名前と、値の小さいほうから数えた番号）か \"none\" です", "`icon` is { \"set\": \"3TrafficLights1\", \"index\": 1 } (the name of the icon set, and the icon's number from the lowest values) or \"none\"").to_string()
        };
        if v.as_str() == Some("none") {
            return Ok(C::Icon {
                set: "3Arrows".to_string(),
                id: None,
            });
        }
        let set = v.get("set").and_then(Json::as_str).ok_or_else(wrong)?;
        if !crate::patch::ICON_SETS.contains(&set) {
            return Err(ras_i18n::trf!(
                "アイコン セット `{set}` はありません（{}）",
                "There is no icon set `{set}` ({})",
                crate::patch::ICON_SETS.join(ras_i18n::tr!("・", ", "))
            ));
        }
        let count = set.as_bytes()[0] - b'0';
        let index = v
            .get("index")
            .and_then(Json::as_u64)
            .filter(|n| (1..=u64::from(count)).contains(n))
            .ok_or_else(wrong)?;
        return Ok(C::Icon {
            set: set.to_string(),
            id: Some(index as u32 - 1),
        });
    }
    if let Some(list) = o.get("criteria").and_then(Json::as_array) {
        let test = |v: &Json| -> Result<(String, String)> {
            let pair = v.as_array().filter(|p| p.len() == 2);
            let (op, value) = pair
                .map(|p| (text(&p[0]), text(&p[1])))
                .ok_or(ras_i18n::tr!(
                    "`criteria` は [演算子, 値] の配列です（例: [[\">=\", \"100\"]]）",
                    "`criteria` is an array of [operator, value] (e.g. [[\">=\", \"100\"]])"
                ))?;
            if !["=", "<>", ">", ">=", "<", "<="].contains(&op.as_str()) {
                return Err(ras_i18n::trf!(
                    "演算子 `{op}` は指定できません（= <> > >= < <=）",
                    "The operator `{op}` is not allowed (= <> > >= < <=)"
                ));
            }
            Ok((op, value))
        };
        let a = test(
            list.first()
                .ok_or(ras_i18n::tr!("`criteria` が空です", "`criteria` is empty"))?,
        )?;
        let b = list.get(1).map(test).transpose()?;
        if list.len() > 2 {
            return Err(ras_i18n::tr!(
                "`criteria` は 2 つまでです",
                "`criteria` has at most 2 entries"
            )
            .into());
        }
        return Ok(C::Custom {
            a,
            b,
            and: o.get("and").and_then(Json::as_bool).unwrap_or(true),
        });
    }
    for (key, bottom) in [("top", false), ("bottom", true)] {
        if let Some(n) = o.get(key) {
            let percent = o.get("percent").and_then(Json::as_bool).unwrap_or(false);
            let count = n
                .as_u64()
                .filter(|n| (1..=if percent { 100 } else { 500 }).contains(n))
                .ok_or(ras_i18n::trf!(
                    "`{key}` は 1〜500 の数（`percent` なら 1〜100）です",
                    "`{key}` is a number from 1 to 500 (1 to 100 with `percent`)"
                ))?;
            return Ok(C::Top10 {
                bottom,
                percent,
                count: count as u32,
            });
        }
    }
    Ok(C::Values {
        values: o
            .get("values")
            .and_then(Json::as_array)
            .ok_or(ras_i18n::tr!(
                "`values`・`criteria`・`top`・`bottom`・`fillColor`・`fontColor`・`icon` のどれかを指定してください",
                "Give one of `values`, `criteria`, `top`, `bottom`, `fillColor`, `fontColor` or `icon`"
            ))?
            .iter()
            .map(text)
            .collect(),
        blanks: o.get("blanks").and_then(Json::as_bool).unwrap_or(false),
    })
}

/// The name an edit gives an object (`key`): None when it gives none.
fn object_name_of(o: &Json, key: &str) -> Result<Option<String>> {
    match o.get(key) {
        None | Some(Json::Null) => Ok(None),
        Some(v) => {
            let n = v.as_str().unwrap_or_default();
            if n.trim().is_empty()
                || n != n.trim()
                || n.chars().count() > 255
                || n.chars().any(char::is_control)
            {
                return Err(ras_i18n::trf!(
                    "`{key}` は名前（前後に空白のない 255 文字までの文字列）で指定してください",
                    "`{key}` must be a name (a string of up to 255 characters without spaces around it)"
                ));
            }
            Ok(Some(n.to_string()))
        }
    }
}

/// The id an edit gives an object of the drawing (`id`: its `cNvPr`'s; 2 and up).
fn object_id_of(o: &Json) -> Option<u32> {
    o.get("id")
        .and_then(Json::as_u64)
        .and_then(|n| u32::try_from(n).ok())
        .filter(|n| *n >= 2)
}

/// Where an object goes: `range` (over its cells), or `at` (a cell) with `dx`, `dy`, `width`,
/// `height` (pixels). None when the edit gives neither.
fn place_of(o: &Json) -> Result<Option<Place>> {
    if o.get("range").is_some() {
        return Ok(Some(Place::Cells(range_of(o, "range")?)));
    }
    if o.get("at").is_none() {
        return Ok(None);
    }
    let at = range_of(o, "at")?;
    if !at.is_single() {
        return Err(ras_i18n::tr!(
            "`at` はセル 1 つで指定してください（範囲に合わせるときは `range`）",
            "`at` must be a single cell (use `range` to fit a range)"
        )
        .into());
    }
    let number = |key: &str, min: f64| -> Result<Option<f64>> {
        match o.get(key) {
            None | Some(Json::Null) => Ok(None),
            Some(v) => v
                .as_f64()
                .filter(|x| x.is_finite() && *x >= min && *x <= drawing::MAX_SIZE)
                .map(Some)
                .ok_or_else(|| {
                    ras_i18n::trf!(
                        "`{key}` は {min} 以上 {} 以下の数（ピクセル）です",
                        "`{key}` is a number from {min} to {} (pixels)",
                        drawing::MAX_SIZE
                    )
                }),
        }
    };
    Ok(Some(Place::At {
        at: at.start,
        dx: number("dx", -drawing::MAX_SIZE)?.unwrap_or(0.0),
        dy: number("dy", -drawing::MAX_SIZE)?.unwrap_or(0.0),
        width: number("width", 0.0)?,
        height: number("height", 0.0)?,
    }))
}

/// A reference of an edit: a cell or a range, of this sheet or another (`$B$2`,
/// `Sheet2!$A$1:$A$5`); None when it is empty or not given.
fn reference_of(o: &Json, key: &str) -> Result<Option<String>> {
    let Some(r) = o
        .get(key)
        .and_then(Json::as_str)
        .map(|r| r.trim().trim_start_matches('=').to_string())
        .filter(|r| !r.is_empty())
    else {
        return Ok(None);
    };
    let cells = r.rsplit_once('!').map_or(r.as_str(), |(_, c)| c);
    if RangeRef::parse(&cells.replace('$', "")).is_none() || r.contains('"') {
        return Err(ras_i18n::trf!(
            "`{key}` `{r}` はセル参照で指定してください（$B$2、Sheet2!$A$1:$A$5 など）",
            "`{key}` `{r}` must be a cell reference ($B$2, Sheet2!$A$1:$A$5, etc.)"
        ));
    }
    Ok(Some(r))
}

/// A whole number of a control (a 32-bit one: a form control's are checked to be 0 to 30000
/// where they are written).
fn int_of(o: &Json, key: &str) -> Result<Option<i64>> {
    match o.get(key) {
        None | Some(Json::Null) => Ok(None),
        Some(v) => v
            .as_i64()
            .filter(|n| i32::try_from(*n).is_ok())
            .map(Some)
            .ok_or_else(|| {
                ras_i18n::trf!(
                    "`{key}` は整数で指定してください",
                    "`{key}` must be an integer"
                )
            }),
    }
}

/// The font of a new control (`"font": {"name": "Yu Gothic UI", "size": 10, "charset": 128}`;
/// `charset` may be left out); None when it is not given.
fn new_font_of(o: &Json) -> Result<Option<NewFont>> {
    let m = match o.get("font") {
        None | Some(Json::Null) => return Ok(None),
        Some(Json::Object(m)) => m,
        Some(_) => {
            return Err(ras_i18n::tr!(
                "`font` は {\"name\": \"Yu Gothic UI\", \"size\": 10} のように指定してください",
                "Write `font` like {\"name\": \"Segoe UI\", \"size\": 10}"
            )
            .into());
        }
    };
    let mut font = NewFont {
        name: String::new(),
        size: 0.0,
        charset: None,
    };
    for (k, v) in m {
        match k.as_str() {
            "name" => {
                let n = v
                    .as_str()
                    .map(str::trim)
                    .filter(|n| !n.is_empty() && n.chars().count() <= 31);
                font.name = n
                    .ok_or(ras_i18n::tr!(
                        "`font` の `name` はフォントの名前（31 文字まで）で指定してください",
                        "`name` of `font` must be a font name (up to 31 characters)"
                    ))?
                    .to_string();
            }
            "size" => {
                let x = v
                    .as_f64()
                    .filter(|x| x.is_finite() && (1.0..=409.0).contains(x));
                font.size = x.ok_or(ras_i18n::tr!(
                    "`font` の `size` は 1〜409（ポイント）で指定してください",
                    "`size` of `font` must be 1 to 409 (points)"
                ))?;
            }
            "charset" => {
                let c = v.as_u64().and_then(|c| u8::try_from(c).ok());
                font.charset = Some(c.ok_or(ras_i18n::tr!(
                    "`font` の `charset` は 0〜255 の整数で指定してください",
                    "`charset` of `font` must be an integer from 0 to 255"
                ))?);
            }
            _ => {
                return Err(ras_i18n::trf!(
                    "`font` の `{k}` は指定できません（name / size / charset）",
                    "`{k}` of `font` is not allowed (name / size / charset)"
                ));
            }
        }
    }
    if font.name.is_empty() || font.size == 0.0 {
        return Err(ras_i18n::tr!(
            "`font` には `name` と `size` を指定してください",
            "`font` needs `name` and `size`"
        )
        .into());
    }
    Ok(Some(font))
}

/// The edits of a JSON value: one object, or an array of them. `sheet`: the sheet of those that
/// name none.
pub fn parse_ops(json: &Json, sheet: Option<&str>) -> Result<Vec<Op>> {
    let list: Vec<&Json> = match json {
        Json::Array(a) => a.iter().collect(),
        other => vec![other],
    };
    let mut out = Vec::new();
    for o in list {
        let kind = o.get("op").and_then(Json::as_str).ok_or(ras_i18n::tr!(
            "編集の `op` がありません",
            "The edit has no `op`"
        ))?;
        let text = |key: &str| o.get(key).and_then(Json::as_str).map(str::to_string);
        let sheet = text("sheet")
            .or_else(|| sheet.map(str::to_string))
            .ok_or(ras_i18n::tr!(
                "シートが指定されていません（`sheet`）",
                "No sheet is given (`sheet`)"
            ))?;
        let from_sheet = text("fromSheet").unwrap_or_else(|| sheet.clone());
        let shift = text("shift").unwrap_or_default();
        out.push(match kind {
            "set" => Op::Set {
                sheet,
                range: range_of(o, "range")?,
                text: text("text").ok_or(ras_i18n::tr!("`text` がありません", "`text` is missing"))?,
            },
            "values" => {
                let at = range_of(o, "at")?.start;
                let rows = o
                    .get("rows")
                    .and_then(Json::as_array)
                    .ok_or(ras_i18n::tr!("`rows` がありません", "`rows` is missing"))?
                    .iter()
                    .map(|row| {
                        row.as_array()
                            .map(|cells| {
                                cells
                                    .iter()
                                    .map(|c| match c {
                                        Json::String(s) => s.clone(),
                                        Json::Null => String::new(),
                                        other => other.to_string(),
                                    })
                                    .collect()
                            })
                            .ok_or(ras_i18n::tr!("`rows` は行の配列の配列です", "`rows` is an array of arrays of rows"))
                    })
                    .collect::<std::result::Result<Vec<Vec<String>>, _>>()?;
                Op::Values { sheet, at, rows }
            }
            "clear" => Op::Clear {
                sheet,
                range: range_of(o, "range")?,
            },
            "insert" | "delete" => {
                let range = range_of(o, "range")?;
                // Whole rows go down (up), whole columns right (left), whatever is asked.
                let across = if range.is_full_rows() && !range.is_full_cols() {
                    false
                } else if range.is_full_cols() && !range.is_full_rows() {
                    true
                } else {
                    match shift.as_str() {
                        "" | "down" | "up" => false,
                        "right" | "left" => true,
                        other => return Err(ras_i18n::trf!("`shift` の `{other}` は指定できません", "`shift` `{other}` is not allowed")),
                    }
                };
                if kind == "insert" {
                    Op::Insert {
                        sheet,
                        range,
                        right: across,
                    }
                } else {
                    Op::Delete {
                        sheet,
                        range,
                        left: across,
                    }
                }
            }
            "copy" => Op::Copy {
                sheet,
                from_sheet,
                from: range_of(o, "from")?,
                to: range_of(o, "to")?,
            },
            "pasteSpecial" => Op::PasteSpecial {
                sheet,
                from_sheet,
                from: range_of(o, "from")?,
                to: range_of(o, "to")?,
                paste: Paste {
                    what: match text("paste").as_deref().unwrap_or("all") {
                        "all" => PasteWhat::All,
                        "allExceptBorders" => PasteWhat::AllExceptBorders,
                        "formulas" => PasteWhat::Formulas,
                        "formulasAndNumberFormats" => PasteWhat::FormulasAndNumberFormats,
                        "values" => PasteWhat::Values,
                        "valuesAndNumberFormats" => PasteWhat::ValuesAndNumberFormats,
                        "formats" => PasteWhat::Formats,
                        "columnWidths" => PasteWhat::ColumnWidths,
                        other => return Err(ras_i18n::trf!("`paste` の `{other}` は指定できません（all / allExceptBorders / formulas / formulasAndNumberFormats / values / valuesAndNumberFormats / formats / columnWidths）", "`paste` `{other}` is not allowed (all / allExceptBorders / formulas / formulasAndNumberFormats / values / valuesAndNumberFormats / formats / columnWidths)")),
                    },
                    op: match text("operation").as_deref().unwrap_or("none") {
                        "none" => PasteOp::None,
                        "add" => PasteOp::Add,
                        "subtract" => PasteOp::Subtract,
                        "multiply" => PasteOp::Multiply,
                        "divide" => PasteOp::Divide,
                        other => return Err(ras_i18n::trf!("`operation` の `{other}` は指定できません（none / add / subtract / multiply / divide）", "`operation` `{other}` is not allowed (none / add / subtract / multiply / divide)")),
                    },
                    skip_blanks: o.get("skipBlanks").and_then(Json::as_bool).unwrap_or(false),
                    transpose: o.get("transpose").and_then(Json::as_bool).unwrap_or(false),
                },
            },
            "move" => Op::Move {
                sheet,
                from_sheet,
                from: range_of(o, "from")?,
                to: range_of(o, "to")?.start,
            },
            "fill" => Op::Fill {
                sheet,
                range: range_of(o, "range")?,
                right: match text("dir").as_deref() {
                    None | Some("down") => false,
                    Some("right") => true,
                    Some(other) => return Err(ras_i18n::trf!("`dir` の `{other}` は指定できません", "`dir` `{other}` is not allowed")),
                },
            },
            "format" => Op::Format {
                sheet,
                range: range_of(o, "range")?,
                set: o
                    .get("set")
                    .and_then(Json::as_object)
                    .ok_or(ras_i18n::tr!("`set` がありません", "`set` is missing"))?
                    .iter()
                    .map(|(k, v)| (k.clone(), v.clone()))
                    .collect(),
            },
            "clearFormats" => Op::ClearFormats {
                sheet,
                range: range_of(o, "range")?,
            },
            "size" => {
                let (range, columns) = lines_of(o)?;
                Op::Size {
                    sheet,
                    range,
                    columns,
                    px: o
                        .get("px")
                        .and_then(Json::as_f64)
                        .filter(|px| (0.0..=4000.0).contains(px))
                        .ok_or(ras_i18n::tr!("`px` がありません", "`px` is missing"))?,
                }
            }
            "fit" if o.get("rows").is_none() => {
                let (range, columns) = match o.get("columns").and_then(Json::as_bool) {
                    Some(columns) => (range_of(o, "range")?, columns),
                    None => lines_of(o)?,
                };
                Op::AutoFit {
                    sheet,
                    range,
                    columns,
                }
            }
            "fit" => Op::Fit {
                sheet,
                rows: o
                    .get("rows")
                    .and_then(Json::as_array)
                    .ok_or(ras_i18n::tr!("`rows` がありません", "`rows` is missing"))?
                    .iter()
                    .map(|x| match x.as_array().map(Vec::as_slice) {
                        Some([r, px]) => match (r.as_u64(), px.as_f64()) {
                            (Some(r), Some(px)) if r < MAX_ROWS as u64 && (1.0..=545.0).contains(&px) => {
                                Ok((r as u32, px))
                            }
                            _ => Err(ras_i18n::tr!("`rows` は [行（0 から）, ピクセル] の配列で指定してください", "`rows` must be an array of [row (from 0), pixels]").to_string()),
                        },
                        _ => Err(ras_i18n::tr!("`rows` は [行（0 から）, ピクセル] の配列で指定してください", "`rows` must be an array of [row (from 0), pixels]").to_string()),
                    })
                    .collect::<Result<_>>()?,
            },
            "hide" => {
                let (range, columns) = lines_of(o)?;
                Op::Hide {
                    sheet,
                    range,
                    columns,
                    hidden: o.get("hidden").and_then(Json::as_bool).unwrap_or(true),
                }
            }
            "merge" | "unmerge" => Op::Merge {
                sheet,
                range: range_of(o, "range")?,
                across: o.get("across").and_then(Json::as_bool).unwrap_or(false),
                on: kind == "merge",
            },
            "sort" => Op::Sort {
                sheet,
                range: range_of(o, "range")?,
                keys: match o.get("keys").and_then(Json::as_array) {
                    // `keys`: [{ "by": "B", "desc": true }, ...] (Excel takes 64 at most).
                    Some(list) => {
                        if list.is_empty() || list.len() > 64 {
                            return Err(ras_i18n::tr!("`keys` には 1〜64 個の列を指定してください", "`keys` must have 1 to 64 columns").into());
                        }
                        list.iter().map(sort_key_of).collect::<Result<Vec<_>>>()?
                    }
                    None => vec![sort_key_of(o)?],
                },
                header: o.get("header").and_then(Json::as_bool),
            },
            "filter" => Op::Filter {
                sheet,
                range: if o.get("off").and_then(Json::as_bool).unwrap_or(false) {
                    None
                } else {
                    Some(range_of(o, "range")?)
                },
            },
            "filterBy" => Op::FilterBy {
                sheet,
                table: o.get("table").and_then(Json::as_str).map(str::to_string),
                column: column_of(o, "column")?,
                show: if o.get("clear").and_then(Json::as_bool).unwrap_or(false) {
                    None
                } else {
                    Some(criterion_of(o)?)
                },
            },
            "autofill" => Op::Autofill {
                sheet,
                from: range_of(o, "from")?,
                to: range_of(o, "to")?,
            },
            "macro" => {
                let name = text("macro").unwrap_or_default();
                let fine = !name.is_empty()
                    && name
                        .split('.')
                        .all(|p| !p.is_empty() && p.chars().all(|c| c.is_alphanumeric() || c == '_'));
                if !fine {
                    return Err(ras_i18n::trf!("マクロの名前 `{name}` は指定できません（Module1.macro1 のように指定してください）", "The macro name `{name}` is not allowed (write it like Module1.macro1)"));
                }
                let object = text("object").unwrap_or_default();
                let shape = o
                    .get("shape")
                    .and_then(Json::as_u64)
                    .and_then(|n| u32::try_from(n).ok());
                if object.is_empty() && shape.is_none() {
                    return Err(ras_i18n::tr!("`object`（オブジェクトの名前）か `shape` がありません", "`object` (the name of the object) or `shape` is missing").into());
                }
                Op::Macro {
                    sheet,
                    object,
                    shape,
                    name,
                }
            }
            "freeze" => Op::Freeze {
                sheet,
                at: if o.get("off").and_then(Json::as_bool).unwrap_or(false) {
                    None
                } else {
                    let at = range_of(o, "at")?;
                    if !at.is_single() {
                        return Err(ras_i18n::tr!("`at` はセル 1 つで指定してください（B2 なら 1 行目と A 列を固定します）", "`at` must be a single cell (B2 freezes row 1 and column A)").into());
                    }
                    Some(at.start)
                },
            },
            "split" => Op::Split {
                sheet,
                at: if o.get("off").and_then(Json::as_bool).unwrap_or(false) {
                    None
                } else {
                    let at = range_of(o, "at")?;
                    if !at.is_single() {
                        return Err(ras_i18n::tr!("`at` はセル 1 つで指定してください（C4 なら、表示されている左上のセルから 3 行と 2 列で分割します）", "`at` must be a single cell (C4 splits the window 3 rows and 2 columns from the top left cell shown)").into());
                    }
                    Some(at.start)
                },
            },
            "externalLink" => {
                let action = match text("action").as_deref() {
                    Some("break") => LinkAction::Break,
                    Some("change") => LinkAction::Change,
                    Some("update") => LinkAction::Update,
                    _ => return Err(ras_i18n::tr!("外部リンクの `action` は break・change・update のどれかです", "The `action` of an external link is break, change or update").into()),
                };
                let link = text("link").filter(|l| !l.trim().is_empty()).ok_or(ras_i18n::tr!("`link`（リンク元のブック）がありません", "`link` (the workbook linked to) is missing"))?;
                let to = text("to").unwrap_or_default();
                if action == LinkAction::Change && to.trim().is_empty() {
                    return Err(ras_i18n::tr!("`to`（新しいリンク元のブック）がありません", "`to` (the workbook to link to) is missing").into());
                }
                Op::ExternalLink { action, link, to, folder: text("folder") }
            }
            "link" => Op::Link {
                sheet,
                range: range_of(o, "range")?,
                link: if o.get("off").and_then(Json::as_bool).unwrap_or(false) {
                    None
                } else {
                    let (target, location) = match (text("url"), text("to")) {
                        (Some(url), None) if !url.trim().is_empty() => (url.trim().to_string(), false),
                        (None, Some(to)) if !to.trim().is_empty() => (to.trim().trim_start_matches('#').to_string(), true),
                        _ => return Err(ras_i18n::tr!("リンク先を `url`（Web ページ・ファイル）か `to`（ブック内の場所: Sheet2!A1、名前）のどちらか一方で指定してください", "Give the link target either as `url` (a web page or file) or as `to` (a place in the workbook: Sheet2!A1, a name), not both").into()),
                    };
                    if target.chars().count() > 2079 {
                        return Err(ras_i18n::tr!("リンク先が長すぎます（2079 文字まで）", "The link target is too long (at most 2079 characters)").into());
                    }
                    Some(Link {
                        target,
                        location,
                        display: text("display").unwrap_or_default(),
                        tip: text("tip").unwrap_or_default(),
                    })
                },
            },
            "note" => {
                let at = range_of(o, "at")?;
                if !at.is_single() {
                    return Err(ras_i18n::tr!("`at` はセル 1 つで指定してください", "`at` must be a single cell").into());
                }
                Op::Note {
                    sheet,
                    at: at.start,
                    text: if o.get("off").and_then(Json::as_bool).unwrap_or(false) {
                        None
                    } else {
                        Some(text("text").ok_or(ras_i18n::tr!("`text` がありません（メモを削除するときは `off`）", "`text` is missing (use `off` to delete the note)"))?)
                    },
                    author: text("author").unwrap_or_default(),
                }
            }
            "tableResize" => Op::TableResize {
                sheet,
                table: text("table").filter(|n| !n.trim().is_empty()).ok_or(ras_i18n::tr!("テーブルの名前 `table` がありません", "The name of the table, `table`, is missing"))?,
                range: range_of(o, "range")?,
            },
            "table" => Op::Table {
                sheet,
                range: range_of(o, "range")?,
                header: o.get("header").and_then(Json::as_bool).unwrap_or(true),
                name: text("name").filter(|n| !n.trim().is_empty()),
            },
            "shape" => {
                let kind = text("shape").unwrap_or_else(|| "rect".to_string());
                if !drawing::SHAPES.iter().any(|(k, _)| *k == kind) && drawing::preset_name(&kind).is_none() {
                    let all: Vec<&str> = drawing::SHAPES.iter().map(|(k, _)| *k).collect();
                    return Err(ras_i18n::trf!("図形 `{kind}` はありません（{}）", "There is no shape `{kind}` ({})", all.join(" / ")));
                }
                let flag = |key: &str| o.get(key).and_then(Json::as_bool).unwrap_or(false);
                Op::Shape {
                    sheet,
                    kind,
                    place: place_of(o)?.ok_or(ras_i18n::tr!("図形の位置 `at`（セル）か `range` がありません", "The position of the shape, `at` (a cell) or `range`, is missing"))?,
                    text: text("text").unwrap_or_default(),
                    flip: (flag("flipH"), flag("flipV")),
                    name: object_name_of(o, "name")?,
                    id: object_id_of(o),
                }
            }
            "picture" => {
                let data = match (text("data"), text("file")) {
                    (Some(data), None) => drawing::base64_decode(&data)?,
                    (None, Some(file)) => std::fs::read(&file).map_err(|e| format!("{file}: {e}"))?,
                    _ => return Err(ras_i18n::tr!("画像を `data`（base64）か `file`（ファイルのパス）のどちらか一方で指定してください", "Give the picture either as `data` (base64) or as `file` (a file path), not both").into()),
                };
                if data.len() > 64 << 20 {
                    return Err(ras_i18n::tr!("画像が大きすぎます（64 MB まで）", "The picture is too large (at most 64 MB)").into());
                }
                Op::Picture {
                    sheet,
                    place: place_of(o)?.ok_or(ras_i18n::tr!("画像の位置 `at`（セル）か `range` がありません", "The position of the picture, `at` (a cell) or `range`, is missing"))?,
                    data,
                    name: object_name_of(o, "name")?,
                    id: object_id_of(o),
                }
            }
            "object" => {
                let shape = o.get("shape").and_then(Json::as_u64).and_then(|n| u32::try_from(n).ok());
                let name = text("name").filter(|n| !n.is_empty()).unwrap_or_default();
                let find = o.get("find").map(Find::of_json).transpose()?.map(Box::new);
                let id = object_id_of(o);
                if name.is_empty() && shape.is_none() && find.is_none() && id.is_none() {
                    return Err(ras_i18n::tr!("`name`（図形・画像・コントロールの名前）・`shape`（コントロールのシェイプ番号）・`id`（描画のオブジェクトの番号）・`find`（文字・位置で探す）のどれかがありません", "`name` (the name of a shape, picture or control), `shape` (the shape number of a control), `id` (the number of an object of the drawing) or `find` (by text or place) is missing").into());
                }
                let macro_name = match o.get("macro") {
                    None => None,
                    Some(Json::Null) => Some(None),
                    Some(v) => {
                        let m = v.as_str().ok_or(ras_i18n::tr!("`macro` はマクロの名前（なしは空の文字列か null）で指定してください", "`macro` must be the name of a macro (an empty string or null for none)"))?;
                        Some(Some(m.to_string()).filter(|m| !m.is_empty()))
                    }
                };
                // A color "#RRGGBB", or null for none.
                let color = |key: &str| -> Result<Option<Option<String>>> {
                    match o.get(key) {
                        None => Ok(None),
                        Some(Json::Null) => Ok(Some(None)),
                        Some(v) => {
                            let c = v.as_str().unwrap_or("").trim().trim_start_matches('#');
                            if c.len() != 6 || !c.bytes().all(|b| b.is_ascii_hexdigit()) {
                                return Err(ras_i18n::trf!("`{key}` は \"#RRGGBB\" か null（なし）で指定してください", "`{key}` must be \"#RRGGBB\" or null (none)"));
                            }
                            Ok(Some(Some(c.to_ascii_uppercase())))
                        }
                    }
                };
                let number = |key: &str, max: f64| -> Result<Option<f64>> {
                    match o.get(key) {
                        None | Some(Json::Null) => Ok(None),
                        Some(v) => v
                            .as_f64()
                            .filter(|x| x.is_finite() && x.abs() <= max)
                            .map(Some)
                            .ok_or_else(|| ras_i18n::trf!("`{key}` は数で指定してください", "`{key}` must be a number")),
                    }
                };
                let line_width = number("lineWidth", 1584.0)?;
                if line_width.is_some_and(|w| w < 0.0) {
                    return Err(ras_i18n::tr!("`lineWidth` は 0〜1584（ポイント）で指定してください", "`lineWidth` must be 0 to 1584 (points)").into());
                }
                let adjust = match o.get("adjust") {
                    None | Some(Json::Null) => None,
                    Some(Json::Object(m)) if !m.is_empty() => {
                        let mut list = Vec::new();
                        for (k, v) in m {
                            if !(k.len() <= 32 && k.chars().all(|c| c.is_ascii_alphanumeric() || c == '_')) {
                                return Err(ras_i18n::trf!("`adjust` の `{k}` は調整値の名前（adj、adj1 など）ではありません", "`{k}` of `adjust` is not the name of an adjustment value (adj, adj1, etc.)"));
                            }
                            let v = v
                                .as_f64()
                                .filter(|x| x.is_finite() && x.abs() <= 2_147_483_647.0)
                                .ok_or_else(|| ras_i18n::trf!("`adjust` の `{k}` は数で指定してください", "`{k}` of `adjust` must be a number"))?;
                            list.push((k.clone(), v.round() as i64));
                        }
                        Some(list)
                    }
                    Some(_) => return Err(ras_i18n::tr!("`adjust` は調整値の名前と値（{\"adj\": 25000} など）で指定してください", "`adjust` takes names of adjustment values and their values ({\"adj\": 25000}, etc.)").into()),
                };
                let order = match text("order").as_deref() {
                    None => None,
                    Some("front") => Some(Order::Front),
                    Some("forward") => Some(Order::Forward),
                    Some("backward") => Some(Order::Backward),
                    Some("back") => Some(Order::Back),
                    Some(other) => return Err(ras_i18n::trf!("`order` `{other}` は指定できません（front / forward / backward / back）", "`order` `{other}` is not allowed (front / forward / backward / back)")),
                };
                let text_anchor = match text("textAnchor").as_deref() {
                    None => None,
                    Some(a @ ("t" | "ctr" | "b")) => Some(a.to_string()),
                    Some(other) => return Err(ras_i18n::trf!("`textAnchor` `{other}` は指定できません（t / ctr / b）", "`textAnchor` `{other}` is not allowed (t / ctr / b)")),
                };
                // (`textOverflow`: both ways, as the check box of the pane sets them.)
                let both = o.get("textOverflow").and_then(Json::as_bool).map(|on| if on { "overflow" } else { "clip" }.to_string());
                let horz_overflow = match text("horzOverflow").as_deref() {
                    None => both.clone(),
                    Some(a @ ("overflow" | "clip")) => Some(a.to_string()),
                    Some(other) => return Err(ras_i18n::trf!("`horzOverflow` `{other}` は指定できません（overflow / clip）", "`horzOverflow` `{other}` is not allowed (overflow / clip)")),
                };
                let vert_overflow = match text("vertOverflow").as_deref() {
                    None => both,
                    Some(a @ ("overflow" | "clip" | "ellipsis")) => Some(a.to_string()),
                    Some(other) => return Err(ras_i18n::trf!("`vertOverflow` `{other}` は指定できません（overflow / clip / ellipsis）", "`vertOverflow` `{other}` is not allowed (overflow / clip / ellipsis)")),
                };
                let inset = match o.get("inset") {
                    None | Some(Json::Null) => None,
                    Some(Json::Object(m)) => {
                        let mut four = [None; 4];
                        for (k, v) in m {
                            let i = ["left", "top", "right", "bottom"]
                                .iter()
                                .position(|x| x == k)
                                .ok_or_else(|| ras_i18n::trf!("`inset` の `{k}` は指定できません（left / top / right / bottom）", "`{k}` of `inset` is not allowed (left / top / right / bottom)"))?;
                            four[i] = Some(
                                v.as_f64()
                                    .filter(|x| x.is_finite() && (0.0..=1584.0).contains(x))
                                    .ok_or_else(|| ras_i18n::trf!("`inset` の `{k}` は 0〜1584（ポイント）で指定してください", "`{k}` of `inset` must be 0 to 1584 (points)"))?,
                            );
                        }
                        four.iter().any(Option::is_some).then_some(four)
                    }
                    Some(_) => return Err(ras_i18n::tr!("`inset` は {\"left\": 7.2, \"top\": 3.6} のように指定してください（ポイント）", "Write `inset` like {\"left\": 7.2, \"top\": 3.6} (points)").into()),
                };
                // An effect: null for none, or its values (each kind those it has).
                let effect = |key: &str, keys: &[&str]| -> Result<Option<Option<Effect>>> {
                    let m = match o.get(key) {
                        None => return Ok(None),
                        Some(Json::Null) => return Ok(Some(None)),
                        Some(Json::Object(m)) => m,
                        Some(_) => return Err(ras_i18n::trf!("`{key}` は null（なし）か {{{}}} のうち変えるもので指定してください", "`{key}` must be null (none) or the ones of {{{}}} to change", keys.iter().map(|k| format!("\"{k}\"")).collect::<Vec<_>>().join(", "))),
                    };
                    let mut e = Effect::default();
                    for (k, v) in m {
                        if !keys.contains(&k.as_str()) {
                            return Err(ras_i18n::trf!("`{key}` の `{k}` は指定できません（{}）", "`{k}` of `{key}` is not allowed ({})", keys.join(" / ")));
                        }
                        if k == "color" {
                            let c = v.as_str().unwrap_or("").trim().trim_start_matches('#');
                            if c.len() != 6 || !c.bytes().all(|b| b.is_ascii_hexdigit()) {
                                return Err(ras_i18n::trf!("`{key}` の `color` は \"#RRGGBB\" で指定してください", "`color` of `{key}` must be \"#RRGGBB\""));
                            }
                            e.color = Some(c.to_ascii_uppercase());
                            continue;
                        }
                        let (max, unit) = match k.as_str() {
                            "transparency" => (100.0, "%"),
                            "size" if key == "reflection" => (100.0, "%"),
                            "size" => (150.0, ras_i18n::tr!("ポイント", "points")),
                            "angle" => (360.0, "°"),
                            "blur" | "distance" => (200.0, ras_i18n::tr!("ポイント", "points")),
                            _ => unreachable!(),
                        };
                        let x = v
                            .as_f64()
                            .filter(|x| x.is_finite() && (0.0..=max).contains(x))
                            .ok_or_else(|| ras_i18n::trf!("`{key}` の `{k}` は 0〜{max}（{unit}）で指定してください", "`{k}` of `{key}` must be 0 to {max} ({unit})"))?;
                        *match k.as_str() {
                            "transparency" => &mut e.transparency,
                            "size" => &mut e.size,
                            "angle" => &mut e.angle,
                            "blur" => &mut e.blur,
                            _ => &mut e.distance,
                        } = Some(x);
                    }
                    Ok(Some(Some(e)))
                };
                let placement = match text("placement").as_deref() {
                    None => None,
                    Some(p @ ("twoCell" | "oneCell" | "absolute")) => Some(p.to_string()),
                    Some(other) => return Err(ras_i18n::trf!("`placement` `{other}` は指定できません（twoCell / oneCell / absolute）", "`placement` `{other}` is not allowed (twoCell / oneCell / absolute)")),
                };
                // An ActiveX control's font and properties.
                let font = match o.get("font") {
                    None | Some(Json::Null) => None,
                    Some(Json::Object(m)) => Some(m),
                    Some(_) => return Err(ras_i18n::tr!("`font` は {\"name\": \"游ゴシック\", \"size\": 11, \"bold\": true} のように指定してください", "Write `font` like {\"name\": \"Calibri\", \"size\": 11, \"bold\": true}").into()),
                };
                let mut format = ControlFormat::default();
                if let Some(m) = font {
                    for (k, v) in m {
                        match k.as_str() {
                            "name" => {
                                let n = v.as_str().map(str::trim).filter(|n| !n.is_empty() && n.chars().count() <= 31);
                                format.font_name = Some(n.ok_or(ras_i18n::tr!("`font` の `name` はフォントの名前（31 文字まで）で指定してください", "`name` of `font` must be a font name (up to 31 characters)"))?.to_string());
                            }
                            "size" => {
                                let x = v.as_f64().filter(|x| x.is_finite() && (1.0..=409.0).contains(x));
                                format.font_size = Some(x.ok_or(ras_i18n::tr!("`font` の `size` は 1〜409（ポイント）で指定してください", "`size` of `font` must be 1 to 409 (points)"))?);
                            }
                            "bold" | "italic" | "underline" | "strike" => {
                                let on = v.as_bool().ok_or_else(|| ras_i18n::trf!("`font` の `{k}` は true か false で指定してください", "`{k}` of `font` must be true or false"))?;
                                *match k.as_str() {
                                    "bold" => &mut format.bold,
                                    "italic" => &mut format.italic,
                                    "underline" => &mut format.underline,
                                    _ => &mut format.strike,
                                } = Some(on);
                            }
                            _ => return Err(ras_i18n::trf!("`font` の `{k}` は指定できません（name / size / bold / italic / underline / strike）", "`{k}` of `font` is not allowed (name / size / bold / italic / underline / strike)")),
                        }
                    }
                }
                format.fore_color = color("foreColor")?;
                format.back_color = color("backColor")?;
                format.opaque = match text("backStyle").as_deref() {
                    None => None,
                    Some("opaque") => Some(true),
                    Some("transparent") => Some(false),
                    Some(other) => return Err(ras_i18n::trf!("`backStyle` `{other}` は指定できません（opaque / transparent）", "`backStyle` `{other}` is not allowed (opaque / transparent)")),
                };
                format.enabled = o.get("enabled").and_then(Json::as_bool);
                format.word_wrap = o.get("wordWrap").and_then(Json::as_bool);
                format.auto_size = o.get("autoSize").and_then(Json::as_bool);
                let change = ObjectChange {
                    shape,
                    id,
                    hidden: o.get("hidden").and_then(Json::as_bool),
                    macro_name,
                    rename: match o.get("rename") {
                        None => None,
                        Some(v) => {
                            let n = v.as_str().unwrap_or_default();
                            if n.trim().is_empty() || n != n.trim() || n.chars().count() > 255 || n.chars().any(char::is_control) {
                                return Err(ras_i18n::tr!("`rename` は新しい名前（前後に空白のない 255 文字までの文字列）で指定してください", "`rename` must be the new name (a string of up to 255 characters without spaces around it)").into());
                            }
                            Some(n.to_string())
                        }
                    },
                    alt_text: match o.get("altText") {
                        None => None,
                        Some(v) => Some(v.as_str().map(str::to_string).ok_or(ras_i18n::tr!("`altText` は文字列で指定してください", "`altText` must be a string"))?),
                    },
                    control_format: (format != ControlFormat::default()).then_some(format),
                    placement,
                    print: o.get("print").and_then(Json::as_bool),
                    locked: o.get("locked").and_then(Json::as_bool),
                    lock_text: o.get("lockText").and_then(Json::as_bool),
                    shadow: effect("shadow", &["color", "transparency", "blur", "angle", "distance"])?,
                    glow: effect("glow", &["color", "transparency", "size"])?,
                    reflection: effect("reflection", &["transparency", "size", "blur", "distance"])?,
                    text_anchor,
                    text_align: match text("textAlign").as_deref() {
                        None => None,
                        Some(a @ ("left" | "center" | "right" | "justify" | "distributed")) => Some(a.to_string()),
                        Some(other) => return Err(ras_i18n::trf!("`textAlign` `{other}` は指定できません（left / center / right / justify / distributed）", "`textAlign` `{other}` is not allowed (left / center / right / justify / distributed)")),
                    },
                    text_valign: match text("textVAlign").as_deref() {
                        None => None,
                        Some(a @ ("top" | "center" | "bottom" | "justify" | "distributed")) => Some(a.to_string()),
                        Some(other) => return Err(ras_i18n::trf!("`textVAlign` `{other}` は指定できません（top / center / bottom / justify / distributed）", "`textVAlign` `{other}` is not allowed (top / center / bottom / justify / distributed)")),
                    },
                    inset_auto: o.get("insetAuto").and_then(Json::as_bool),
                    text_wrap: o.get("textWrap").and_then(Json::as_bool),
                    inset,
                    horz_overflow,
                    vert_overflow,
                    text_auto_fit: o.get("textAutoFit").and_then(Json::as_bool),
                    place: place_of(o)?,
                    text: text("text"),
                    fill: color("fill")?,
                    line: color("line")?,
                    line_width,
                    rotation: number("rotation", 1e6)?,
                    flip_h: o.get("flipH").and_then(Json::as_bool),
                    flip_v: o.get("flipV").and_then(Json::as_bool),
                    adjust,
                    order,
                    delete: o.get("delete").and_then(Json::as_bool).unwrap_or(false),
                    link: match o.get("link") {
                        None => None,
                        Some(Json::Null) => Some(None),
                        // (An empty text: no longer linked.)
                        Some(_) => Some(reference_of(o, "link")?),
                    },
                    items: match o.get("items") {
                        None => None,
                        Some(Json::Null) => Some(None),
                        Some(_) => Some(reference_of(o, "items")?),
                    },
                    checked: o.get("checked").and_then(Json::as_bool),
                    selected: int_of(o, "selected")?,
                    value: int_of(o, "value")?,
                    min: int_of(o, "min")?,
                    max: int_of(o, "max")?,
                    step: int_of(o, "step")?,
                    page: int_of(o, "page")?,
                };
                if change == (ObjectChange { shape, id, ..Default::default() }) {
                    return Err(ras_i18n::tr!("`at`・`range`（移動・サイズの変更）、`text`、`textAnchor`・`textWrap`・`inset`、`textAlign`・`textVAlign`・`insetAuto`、`fill`、`line`、`lineWidth`、`shadow`・`glow`・`reflection`、`placement`・`print`・`locked`・`lockText`、`altText`、`rotation`、`flipH`・`flipV`、`adjust`、`order`、`hidden`、`macro`、`delete`、コントロールの `link`・`items`・`checked`・`selected`・`value`・`min`・`max`・`step`・`page`、ActiveX コントロールの `font`・`foreColor`・`backColor`・`backStyle`・`enabled`・`wordWrap`・`autoSize` のどれかを指定してください", "Give one of `at`, `range` (move, resize), `text`, `textAnchor`, `textWrap`, `inset`, `textAlign`, `textVAlign`, `insetAuto`, `fill`, `line`, `lineWidth`, `shadow`, `glow`, `reflection`, `placement`, `print`, `locked`, `lockText`, `altText`, `rotation`, `flipH`, `flipV`, `adjust`, `order`, `hidden`, `macro`, `delete`, a control\'s `link`, `items`, `checked`, `selected`, `value`, `min`, `max`, `step`, `page`, or an ActiveX control\'s `font`, `foreColor`, `backColor`, `backStyle`, `enabled`, `wordWrap`, `autoSize`").into());
                }
                Op::Object { sheet, name, find, change: Box::new(change) }
            }
            "duplicate" => {
                let name = text("name").filter(|n| !n.is_empty()).unwrap_or_default();
                let find = o.get("find").map(Find::of_json).transpose()?.map(Box::new);
                if name.is_empty() && find.is_none() {
                    return Err(ras_i18n::tr!("複製する図形・画像の `name`（名前）か `find`（文字・位置で探す）がありません", "`name` (the name) or `find` (by text or place) of the shape or picture to duplicate is missing").into());
                }
                Op::Duplicate {
                    sheet,
                    name,
                    find,
                    place: place_of(o)?,
                    rename: text("rename").filter(|n| !n.is_empty()),
                }
            }
            "control" => {
                let kind = text("control").unwrap_or_else(|| "button".to_string());
                if !controls::KINDS.iter().any(|k| k.key == kind) {
                    let all: Vec<&str> = controls::KINDS.iter().map(|k| k.key).collect();
                    return Err(ras_i18n::trf!("コントロール `{kind}` はありません（{}）", "There is no control `{kind}` ({})", all.join(" / ")));
                }
                let macro_name = text("macro").filter(|m| !m.is_empty());
                if let Some(m) = &macro_name
                    && !m.split('.').all(|p| !p.is_empty() && p.chars().all(|c| c.is_alphanumeric() || c == '_'))
                {
                    return Err(ras_i18n::trf!("マクロの名前 `{m}` は指定できません（Module1.macro1 のように指定してください）", "The macro name `{m}` is not allowed (write it like Module1.macro1)"));
                }
                let reference = |key: &str| reference_of(o, key);
                let int = |key: &str| -> Result<Option<i64>> {
                    let n = int_of(o, key)?;
                    if n.is_some_and(|n| !(0..=30000).contains(&n)) {
                        return Err(ras_i18n::trf!("`{key}` は 0〜30000 の整数で指定してください", "`{key}` must be an integer from 0 to 30000"));
                    }
                    Ok(n)
                };
                let control = FormControl {
                    kind,
                    place: place_of(o)?.ok_or(ras_i18n::tr!("コントロールの位置 `at`（セル）か `range` がありません", "The position of the control, `at` (a cell) or `range`, is missing"))?,
                    text: text("text"),
                    macro_name,
                    link: reference("link")?,
                    range: reference("items")?,
                    checked: o.get("checked").and_then(Json::as_bool).unwrap_or(false),
                    value: int("value")?,
                    min: int("min")?,
                    max: int("max")?,
                    step: int("step")?,
                    page: int("page")?,
                    horizontal: o.get("horizontal").and_then(Json::as_bool).unwrap_or(false),
                    font: new_font_of(o)?,
                    name: object_name_of(o, "name")?,
                    shape: o.get("shape").and_then(Json::as_u64).and_then(|n| u32::try_from(n).ok()),
                };
                if let (Some(a), Some(b)) = (control.min, control.max)
                    && a > b
                {
                    return Err(ras_i18n::tr!("`min` は `max` 以下にしてください", "`min` must not be greater than `max`").into());
                }
                Op::Control { sheet, control }
            }
            "activeX" => {
                let control = text("control").unwrap_or_else(|| "commandButton".to_string());
                if !controls::ACTIVEX_KINDS.iter().any(|k| k.key == control) {
                    let all: Vec<&str> = controls::ACTIVEX_KINDS.iter().map(|k| k.key).collect();
                    return Err(ras_i18n::trf!("ActiveX コントロール `{control}` はありません（{}）", "There is no ActiveX control `{control}` ({})", all.join(" / ")));
                }
                // A name VBA can refer to (`Sheet1.CommandButton1`).
                let name = text("name").filter(|n| !n.is_empty());
                if let Some(n) = &name
                    && (n.chars().count() > 40
                        || !n.starts_with(char::is_alphabetic)
                        || !n.chars().all(|c| c.is_alphanumeric() || c == '_'))
                {
                    return Err(ras_i18n::trf!("名前 `{n}` は指定できません（文字で始まり、文字・数字・_ だけの 40 文字までの名前にしてください）", "The name `{n}` is not allowed (it must start with a letter and have only letters, digits and _, up to 40 characters)"));
                }
                let text = text("text");
                if text.is_some() && !controls::activex_text(&control) {
                    return Err(ras_i18n::trf!("ActiveX コントロール `{control}` には文字を指定できません", "The ActiveX control `{control}` cannot have text"));
                }
                Op::ActiveX {
                    sheet,
                    control,
                    place: place_of(o)?.ok_or(ras_i18n::tr!("コントロールの位置 `at`（セル）か `range` がありません", "The position of the control, `at` (a cell) or `range`, is missing"))?,
                    name,
                    text,
                    font: new_font_of(o)?,
                }
            }
            "sheet" => {
                // The name, and the code name, as given (empty: as Excel names it).
                let given = |key: &str| text(key).map(|t| t.trim().to_string()).filter(|t| !t.is_empty());
                let edit = match text("action").unwrap_or_default().as_str() {
                    "add" => ras_ovba::SheetEdit::Add {
                        name: given("name").ok_or(ras_i18n::tr!("新しいシートの名前 `name` がありません", "The name of the new sheet, `name`, is missing"))?,
                        code_name: given("codeName"),
                        place: ras_ovba::Place::After(sheet.clone()),
                    },
                    "copy" => ras_ovba::SheetEdit::Copy {
                        sheet: sheet.clone(),
                        name: given("name"),
                        code_name: given("codeName"),
                        // ("シートの移動またはコピー": before a sheet, or at the end.)
                        place: match (given("before"), given("after")) {
                            (Some(b), _) => Some(ras_ovba::Place::Before(b)),
                            (None, Some(a)) => Some(ras_ovba::Place::After(a)),
                            _ => None,
                        },
                    },
                    "remove" => ras_ovba::SheetEdit::Remove { sheet: sheet.clone() },
                    "rename" => ras_ovba::SheetEdit::Rename {
                        sheet: sheet.clone(),
                        name: given("name"),
                        code_name: given("codeName"),
                    },
                    other => return Err(ras_i18n::trf!("シートの操作 `{other}` はありません（add / copy / remove / rename）", "There is no sheet operation `{other}` (add / copy / remove / rename)")),
                };
                Op::Sheet { edit }
            }
            "tabColor" => Op::TabColor {
                sheet,
                color: tabs::color_of(o.get("color"))?,
            },
            "sheetVisible" => Op::SheetVisible {
                sheet,
                visible: o.get("visible").and_then(Json::as_bool).ok_or(ras_i18n::tr!("`visible` がありません", "`visible` is missing"))?,
            },
            "moveSheet" => Op::MoveSheet {
                sheet,
                before: text("before").filter(|b| !b.is_empty()),
            },
            "protect" => {
                let password = text("password").unwrap_or_default();
                Op::Protect {
                    sheet,
                    change: if o.get("on").and_then(Json::as_bool).unwrap_or(true) {
                        tabs::Protect::On {
                            password,
                            allow: match o.get("allow") {
                                None | Some(Json::Null) => vec!["selectLockedCells".into(), "selectUnlockedCells".into()],
                                Some(Json::Array(list)) => list
                                    .iter()
                                    .map(|a| a.as_str().map(str::to_string).ok_or(ras_i18n::tr!("`allow` は文字列の配列で指定してください", "`allow` must be an array of strings")))
                                    .collect::<std::result::Result<_, _>>()?,
                                Some(_) => return Err(ras_i18n::tr!("`allow` は文字列の配列で指定してください", "`allow` must be an array of strings").into()),
                            },
                        }
                    } else {
                        tabs::Protect::Off { password }
                    },
                }
            }
            "comment" => {
                let at = range_of(o, "range")?;
                if !at.is_single() {
                    return Err(ras_i18n::tr!("`range` はセル 1 つで指定してください", "`range` must be a single cell").into());
                }
                Op::Comment {
                    sheet,
                    at: at.start,
                    change: crate::threads::Change::of_json(o)?,
                    author: text("author"),
                    date: text("date"),
                }
            }
            "protectWorkbook" => {
                let password = text("password").unwrap_or_default();
                Op::ProtectWorkbook {
                    change: if o.get("on").and_then(Json::as_bool).unwrap_or(true) {
                        BookProtect::On { password }
                    } else {
                        BookProtect::Off { password }
                    },
                }
            }
            "removeDuplicates" => Op::RemoveDuplicates {
                sheet,
                range: range_of(o, "range")?,
                columns: match o.get("columns") {
                    None | Some(Json::Null) => None,
                    Some(Json::Array(list)) if !list.is_empty() => Some(
                        list.iter()
                            .map(|c| column_of(&serde_json::json!({ "c": c }), "c"))
                            .collect::<Result<Vec<_>>>()?,
                    ),
                    Some(_) => return Err(ras_i18n::tr!("`columns` は列の配列です（例: [\"A\", \"C\"]）", "`columns` is an array of columns (e.g. [\"A\", \"C\"])").into()),
                },
                header: o.get("header").and_then(Json::as_bool),
            },
            "advancedFilter" => {
                // `criteria` / `copyTo`: a range, on another sheet as `Sheet2!E1:E3`.
                let on_sheet = |key: &str| -> Result<Option<(String, RangeRef)>> {
                    let Some(t) = text(key).filter(|t| !t.trim().is_empty()) else {
                        return Ok(None);
                    };
                    let (on, body) = gridcraft_core::split_sheet(t.trim().trim_start_matches('='));
                    let r = RangeRef::parse(&body.replace('$', "")).ok_or_else(|| {
                        ras_i18n::trf!("`{key}` の範囲 `{t}` を読み取れません", "Cannot read the range `{t}` of `{key}`")
                    })?;
                    Ok(Some((on.map_or_else(|| sheet.clone(), |s| s.to_string()), r)))
                };
                let criteria = on_sheet("criteria")?;
                let copy_to = on_sheet("copyTo")?;
                Op::AdvancedFilter {
                    list: range_of(o, "range")?,
                    criteria,
                    copy_to,
                    unique: o.get("unique").and_then(Json::as_bool).unwrap_or(false),
                    sheet,
                }
            }
            "showAll" => Op::ShowAll { sheet },
            "view" => {
                let flag = |key: &str| -> Result<Option<bool>> {
                    match o.get(key) {
                        None | Some(Json::Null) => Ok(None),
                        Some(Json::Bool(b)) => Ok(Some(*b)),
                        Some(_) => Err(ras_i18n::trf!("`{key}` は true か false です", "`{key}` is true or false")),
                    }
                };
                let change = ViewChange {
                    zoom: match o.get("zoom") {
                        None | Some(Json::Null) => None,
                        Some(z) => Some(z.as_f64().map(f64::round).filter(|z| (10.0..=400.0).contains(z)).ok_or(ras_i18n::tr!("`zoom` は 10 から 400 の数値です", "`zoom` is a number from 10 to 400"))? as u32),
                    },
                    mode: match text("view") {
                        None => None,
                        Some(v) => Some(ViewMode::parse(&v).ok_or_else(|| ras_i18n::trf!("`view` の `{v}` は指定できません（normal・pageBreakPreview・pageLayout）", "`view` `{v}` is not allowed (normal, pageBreakPreview, pageLayout)"))?),
                    },
                    gridlines: flag("gridlines")?,
                    headings: flag("headings")?,
                };
                if change == ViewChange::default() {
                    return Err(ras_i18n::tr!("`zoom`・`view`・`gridlines`・`headings` のどれかを指定してください", "Give one of `zoom`, `view`, `gridlines` and `headings`").into());
                }
                Op::View { sheet, change }
            }
            "printArea" => Op::PrintArea {
                sheet,
                areas: if o.get("off").and_then(Json::as_bool).unwrap_or(false) {
                    Vec::new()
                } else {
                    let areas = areas_of(&text("range").ok_or(ras_i18n::tr!("`range` がありません（\"off\":true でクリア）", "`range` is missing (\"off\":true clears it)"))?)?;
                    if areas.is_empty() {
                        return Err(ras_i18n::tr!("`range` がありません", "`range` is missing").into());
                    }
                    areas
                },
            },
            "pageSetup" => {
                let change = SetupChange::of_json(o)?;
                if change.is_empty() {
                    return Err(ras_i18n::tr!("`orientation`・`paperSize`・`scale`・`fitToPages`・`margins`・`header`・`footer`・`titleRows`・`titleColumns`・`centerHorizontally`・`centerVertically`・`printGridlines`・`printHeadings`・`order`・`blackAndWhite`・`firstPageNumber` のどれかを指定してください", "Give one of `orientation`, `paperSize`, `scale`, `fitToPages`, `margins`, `header`, `footer`, `titleRows`, `titleColumns`, `centerHorizontally`, `centerVertically`, `printGridlines`, `printHeadings`, `order`, `blackAndWhite` and `firstPageNumber`").into());
                }
                Op::PageSetup {
                    sheet,
                    change: Box::new(change),
                }
            }
            "pageBreak" => Op::PageBreak {
                sheet,
                change: if o.get("reset").and_then(Json::as_bool).unwrap_or(false) {
                    BreakChange::Reset
                } else if let Some(way) = o.get("move") {
                    // The break of a row or a column dragged to another, or off the area.
                    let columns = match way.as_str() {
                        Some("row") => false,
                        Some("column") => true,
                        _ => return Err(ras_i18n::tr!("`move` は row（行の改ページ）か column（列の改ページ）です", "`move` is row (a break between rows) or column (between columns)").into()),
                    };
                    let line = |c: CellRef| if columns { c.col } else { c.row };
                    let from = line(range_of(o, "from")?.start);
                    let off = o.get("off").and_then(Json::as_bool).unwrap_or(false);
                    let to = match o.get("to") {
                        None | Some(Json::Null) if off => None,
                        None | Some(Json::Null) => return Err(ras_i18n::tr!("`to`（動かす先のセル）がありません（\"off\":true で範囲の外へ）", "`to` (the cell to move it to) is missing (\"off\":true drags it off the area)").into()),
                        Some(_) if off => return Err(ras_i18n::tr!("`to` と `off` は同時に指定できません", "`to` and `off` cannot be given together").into()),
                        Some(_) => Some(line(range_of(o, "to")?.start)),
                    };
                    BreakChange::Move { columns, from, to }
                } else {
                    let at = range_of(o, "at")?.start;
                    if o.get("off").and_then(Json::as_bool).unwrap_or(false) {
                        BreakChange::Remove(at)
                    } else {
                        BreakChange::Insert(at)
                    }
                },
            },
            "chart" => Op::Chart {
                sheet,
                edit: Box::new(ChartEdit::of_json(o, place_of(o)?)?),
            },
            "textToColumns" => {
                let how = crate::book::TextColumns::of_json(o)?;
                // (None of them said: nothing asked for. All of them false: one field a cell.)
                let said = ["tab", "comma", "semicolon", "space", "other", "fixedWidth"].iter().any(|k| o.get(*k).is_some());
                if !said {
                    return Err(ras_i18n::tr!("区切り文字（`tab`・`comma`・`semicolon`・`space`・`other`）か、固定長の `fixedWidth` を指定してください", "Give a delimiter (`tab`, `comma`, `semicolon`, `space`, `other`) or `fixedWidth` for fixed widths").into());
                }
                Op::TextToColumns {
                    sheet,
                    range: range_of(o, "range")?,
                    to: match o.get("to") {
                        None | Some(Json::Null) => None,
                        Some(_) => Some(range_of(o, "to")?.start),
                    },
                    how: Box::new(how),
                }
            }
            "group" | "ungroup" => {
                let (range, columns) = lines_of(o)?;
                Op::Group {
                    sheet,
                    range,
                    columns,
                    on: kind == "group",
                }
            }
            "outline" => {
                let flag = |key: &str| -> Result<Option<bool>> {
                    match o.get(key) {
                        None | Some(Json::Null) => Ok(None),
                        Some(Json::Bool(b)) => Ok(Some(*b)),
                        Some(_) => Err(ras_i18n::trf!("`{key}` は true か false です", "`{key}` is true or false")),
                    }
                };
                let level = |key: &str| -> Result<Option<u8>> {
                    match o.get(key) {
                        None | Some(Json::Null) => Ok(None),
                        Some(v) => Ok(Some(v.as_u64().filter(|n| (1..=8).contains(n)).ok_or_else(|| ras_i18n::trf!("`{key}` は 1 から 8 のレベルです", "`{key}` is a level from 1 to 8"))? as u8)),
                    }
                };
                let (rows, cols) = (level("rowLevels")?, level("columnLevels")?);
                let (below, right) = (flag("summaryBelow")?, flag("summaryRight")?);
                let change = if o.get("clear").and_then(Json::as_bool).unwrap_or(false) {
                    OutlineChange::Clear {
                        range: match o.get("range") {
                            None | Some(Json::Null) => None,
                            Some(_) => Some(range_of(o, "range")?),
                        },
                    }
                } else if let Some(show) = flag("show")? {
                    let (range, columns) = lines_of(o)?;
                    let (lo, hi) = if columns { (range.start.col, range.end.col) } else { (range.start.row, range.end.row) };
                    if lo != hi {
                        return Err(ras_i18n::tr!("`show` には、行か列を 1 つ指定してください（例: \"range\": \"6:6\"）", "Give one row or column with `show` (e.g. \"range\": \"6:6\")").into());
                    }
                    OutlineChange::Detail { at: lo, columns, show }
                } else if let Some(level) = level("level")? {
                    let (range, columns) = lines_of(o)?;
                    OutlineChange::Level { range, columns, level }
                } else if rows.is_some() || cols.is_some() {
                    OutlineChange::Levels { rows, cols }
                } else if below.is_some() || right.is_some() {
                    OutlineChange::Summary { below, right }
                } else {
                    return Err(ras_i18n::tr!("`show`・`rowLevels`・`columnLevels`・`level`・`clear`・`summaryBelow`・`summaryRight` のどれかを指定してください", "Give one of `show`, `rowLevels`, `columnLevels`, `level`, `clear`, `summaryBelow` and `summaryRight`").into());
                };
                Op::Outline { sheet, change }
            }
            "standardWidth" => Op::StandardWidth {
                sheet,
                width: o
                    .get("width")
                    .and_then(Json::as_f64)
                    .filter(|w| (0.0..=255.0).contains(w))
                    .ok_or(ras_i18n::tr!("`width`（0 から 255 の文字数）がありません", "`width` (0 to 255 characters) is missing"))?,
            },
            "conditional" => {
                let ranges = match o.get("range").and_then(Json::as_str) {
                    // (Clearing the whole sheet.)
                    None if o.get("clear").and_then(Json::as_bool).unwrap_or(false) => {
                        vec![RangeRef::new(CellRef::new(0, 0), CellRef::new(MAX_ROWS - 1, MAX_COLS - 1))]
                    }
                    None => return Err(ras_i18n::tr!("`range` がありません", "`range` is missing").into()),
                    Some(text) => areas_of(text)?,
                };
                if ranges.is_empty() {
                    return Err(ras_i18n::tr!("`range` がありません", "`range` is missing").into());
                }
                Op::Conditional {
                    sheet,
                    ranges,
                    rule: if o.get("clear").and_then(Json::as_bool).unwrap_or(false) {
                        None
                    } else {
                        Some(cond_rule_of(o)?)
                    },
                }
            }
            "name" => {
                let scope_of = |v: Option<&Json>| v.and_then(Json::as_str).filter(|s| !s.is_empty()).map(str::to_string);
                let name = text("name").ok_or(ras_i18n::tr!("`name`（名前）がありません", "`name` (the name) is missing"))?;
                Op::Name {
                    change: if o.get("delete").and_then(Json::as_bool).unwrap_or(false) {
                        NameChange::Delete { name, scope: scope_of(o.get("scope")) }
                    } else {
                        let old = match o.get("old") {
                            None | Some(Json::Null) => None,
                            Some(old) => Some((
                                old.get("name").and_then(Json::as_str).ok_or(ras_i18n::tr!("`old.name` がありません", "`old.name` is missing"))?.to_string(),
                                scope_of(old.get("scope")),
                            )),
                        };
                        NameChange::Define {
                            old,
                            new: NameDef {
                                name,
                                scope: scope_of(o.get("scope")),
                                refers: text("ref").ok_or(ras_i18n::tr!("`ref`（参照範囲）がありません", "`ref` (the range it refers to) is missing"))?,
                                comment: text("comment").unwrap_or_default(),
                            },
                        }
                    },
                }
            }
            "conditionalRules" => Op::ConditionalRules {
                sheet,
                rules: o
                    .get("rules")
                    .and_then(Json::as_array)
                    .ok_or(ras_i18n::tr!("`rules`（ルールの配列）がありません", "`rules` (an array of rules) is missing"))?
                    .iter()
                    .map(|r| {
                        Ok(Managed {
                            id: r.get("id").and_then(Json::as_str).map(str::to_string),
                            ranges: r.get("range").and_then(Json::as_str).map(areas_of).transpose()?,
                            stop: r.get("stop").and_then(Json::as_bool),
                            rule: if r.get("type").is_some() { Some(cond_rule_of(r)?) } else { None },
                        })
                    })
                    .collect::<Result<Vec<_>>>()?,
            },
            "validation" => {
                let clear = o.get("clear").and_then(Json::as_bool).unwrap_or(false);
                let ranges = match o.get("range").and_then(Json::as_str) {
                    None if clear => {
                        vec![RangeRef::new(CellRef::new(0, 0), CellRef::new(MAX_ROWS - 1, MAX_COLS - 1))]
                    }
                    None => return Err(ras_i18n::tr!("`range` がありません", "`range` is missing").into()),
                    Some(text) => areas_of(text)?,
                };
                if ranges.is_empty() {
                    return Err(ras_i18n::tr!("`range` がありません", "`range` is missing").into());
                }
                Op::Validation {
                    sheet,
                    ranges,
                    rule: if clear { None } else { Some(Validation::of_json(o)?) },
                }
            }
            "validate" => Op::Validate {
                sheet,
                range: range_of(o, "range")?,
            },
            other => return Err(ras_i18n::trf!("編集 `{other}` はありません（set / values / clear / insert / delete / copy / move / fill / autofill / pasteSpecial / format / clearFormats / size / hide / merge / unmerge / sort / filter / filterBy / macro / freeze / link / note / table / shape / picture / object / duplicate / control / activeX / sheet / tabColor / conditional / conditionalRules / validation / validate）", "There is no edit `{other}` (set / values / clear / insert / delete / copy / move / fill / autofill / pasteSpecial / format / clearFormats / size / hide / merge / unmerge / sort / filter / filterBy / macro / freeze / link / note / table / shape / picture / object / duplicate / control / activeX / sheet / tabColor / conditional / conditionalRules / validation / validate)")),
        });
        // The characters' formats of the text typed.
        if kind == "set"
            && let Some(runs) = o.get("runs").filter(|r| !r.is_null())
            && let Some(Op::Set { sheet, range, .. }) = out.last()
        {
            let op = Op::Rich {
                sheet: sheet.clone(),
                range: *range,
                runs: crate::book::rich::runs_from_json(runs)?,
            };
            out.push(op);
        }
    }
    Ok(out)
}

/// The ranges of a text (`A1:B5 C2:C9`, `A1:B5,C2:C9`).
fn areas_of(text: &str) -> Result<Vec<RangeRef>> {
    text.split([' ', ','])
        .filter(|r| !r.trim().is_empty())
        .map(|r| {
            RangeRef::parse(&r.replace('$', "")).ok_or_else(|| {
                ras_i18n::trf!(
                    "範囲 `{r}` を読み取れません（A1:B5 C2:C9 のように指定してください）",
                    "Cannot read the range `{r}` (write it like A1:B5 C2:C9)"
                )
            })
        })
        .collect()
}

/// A color of an edit, `#RRGGBB` or `RRGGBB`: `RRGGBB` in capitals.
fn hex_color(v: &Json, key: &str) -> Result<String> {
    let c = v.as_str().unwrap_or("").trim().trim_start_matches('#');
    if c.len() != 6 || !c.bytes().all(|b| b.is_ascii_hexdigit()) {
        return Err(ras_i18n::trf!(
            "`{key}` の色は \"#RRGGBB\" で指定してください",
            "The color of `{key}` must be \"#RRGGBB\""
        ));
    }
    Ok(c.to_ascii_uppercase())
}

impl CondFormat {
    /// The format of a rule as the edits give it (`format`: `numberFormat`, `color`, `bold`,
    /// `italic`, `underline`, `strike`, `fill`, `pattern`, `patternColor`, `border`, `borders`;
    /// each not given or null: None).
    pub(crate) fn of_json(f: &Json) -> Result<CondFormat> {
        let color = |key: &str| -> Result<Option<String>> {
            match f.get(key) {
                None | Some(Json::Null) => Ok(None),
                Some(v) => hex_color(v, key).map(Some),
            }
        };
        // (Not given, null: the cell's own; `false`: taken off it.)
        let tri = |key: &str| -> Result<Option<bool>> {
            match f.get(key) {
                None | Some(Json::Null) => Ok(None),
                Some(Json::Bool(b)) => Ok(Some(*b)),
                Some(_) => Err(ras_i18n::trf!(
                    "`format` の `{key}` は true か false で指定してください",
                    "`{key}` of `format` must be true or false"
                )),
            }
        };
        let one_of = |key: &str, list: &[&str]| -> Result<Option<String>> {
            match f.get(key) {
                None | Some(Json::Null) => Ok(None),
                Some(Json::String(v)) if list.contains(&v.as_str()) => Ok(Some(v.clone())),
                Some(_) => Err(ras_i18n::trf!(
                    "`format` の `{key}` は {} のどれかで指定してください",
                    "`{key}` of `format` must be one of {}",
                    list.join(ras_i18n::tr!("・", ", "))
                )),
            }
        };
        let underline = match f.get("underline") {
            Some(Json::Bool(true)) => Some("single".to_string()),
            Some(Json::Bool(false)) => Some("none".to_string()),
            _ => one_of("underline", conditional::COND_UNDERLINES)?,
        };
        let pattern = match f.get("pattern").and_then(Json::as_str) {
            Some("solid" | "none") => None,
            _ => one_of("pattern", conditional::COND_PATTERNS)?,
        };
        let number_format = match f.get("numberFormat") {
            None | Some(Json::Null) => None,
            Some(Json::String(c)) if !c.trim().is_empty() => Some(c.clone()),
            Some(_) => {
                return Err(ras_i18n::tr!(
                    "`format` の `numberFormat` は表示形式のコードで指定してください",
                    "`numberFormat` of `format` must be a number format code"
                )
                .into());
            }
        };
        // `border`: a thin line of a color around the cells; `borders`: each side's.
        let mut sides: [Option<(String, Option<String>)>; 4] = Default::default();
        if let Some(c) = color("border")? {
            sides = std::array::from_fn(|_| Some(("thin".to_string(), Some(c.clone()))));
        }
        match f.get("borders") {
            None | Some(Json::Null) => {}
            Some(Json::Object(by)) => {
                for (key, line) in by {
                    let i = conditional::COND_SIDES
                        .iter()
                        .position(|s| s == key)
                        .ok_or_else(|| ras_i18n::trf!("`borders` の `{key}` は left・right・top・bottom のどれかにしてください", "`{key}` of `borders` must be one of left, right, top, bottom"))?;
                    sides[i] = match line {
                        Json::Null | Json::Bool(false) => None,
                        Json::String(style) => Some((style.clone(), None)),
                        Json::Object(o) => Some((
                            o.get("style").and_then(Json::as_str).unwrap_or("thin").to_string(),
                            match o.get("color") {
                                None | Some(Json::Null) => None,
                                Some(c) => Some(hex_color(c, "borders")?),
                            },
                        )),
                        _ => return Err(ras_i18n::tr!("`borders` の各辺は { \"style\": \"thin\", \"color\": \"#RRGGBB\" } で指定してください", "Write each side of `borders` as { \"style\": \"thin\", \"color\": \"#RRGGBB\" }").into()),
                    };
                    if let Some((style, _)) = &sides[i]
                        && !conditional::COND_LINES.contains(&style.as_str())
                    {
                        return Err(ras_i18n::trf!("`borders` の線のスタイルは {} のどれかで指定してください", "The line style of `borders` must be one of {}",
                            conditional::COND_LINES.join(ras_i18n::tr!("・", ", "))
                        ));
                    }
                }
            }
            Some(_) => return Err(ras_i18n::tr!("`borders` は { \"left\": { \"style\": \"thin\", \"color\": \"#RRGGBB\" }, ... } で指定してください", "Write `borders` like { \"left\": { \"style\": \"thin\", \"color\": \"#RRGGBB\" }, ... }").into()),
        }
        Ok(CondFormat {
            number_format,
            color: color("color")?,
            bold: tri("bold")?,
            italic: tri("italic")?,
            underline,
            strike: tri("strike")?,
            fill: color("fill")?,
            pattern,
            pattern_color: color("patternColor")?,
            sides,
        })
    }
}

/// The rule of a `conditional` edit: `type` and what it takes (`operator` and `values`,
/// `formula`, `text`, `rank` / `bottom` / `percent`, `below` / `equal` / `stdDev`, `period`, `colors`,
/// `barOnly` / `solid` / `barBorder` / `direction` / `negativeFill` / `negativeFillSame` /
/// `negativeBorder` / `negativeBorderSame` / `axis` / `axisColor`, `icons` / `reverse` /
/// `iconOnly`, `thresholds`), the
/// `format` it gives (`numberFormat`, `color`, `bold`, `italic`, `underline`, `strike`, `fill`,
/// `pattern`, `patternColor`, `border`, `borders`) and `stop`.
fn cond_rule_of(o: &Json) -> Result<CondRule> {
    let text = |key: &str| o.get(key).and_then(Json::as_str).map(str::to_string);
    let flag = |key: &str| o.get(key).and_then(Json::as_bool).unwrap_or(false);
    let kind = text("type").ok_or(ras_i18n::tr!(
        "条件付き書式の `type` がありません",
        "The conditional format has no `type`"
    ))?;
    let mut values: Vec<String> = match o.get("values") {
        None | Some(Json::Null) => Vec::new(),
        Some(Json::Array(list)) => list
            .iter()
            .map(|v| match v {
                Json::String(s) => s.clone(),
                other => other.to_string(),
            })
            .collect(),
        Some(Json::String(s)) => vec![s.clone()],
        Some(other) => vec![other.to_string()],
    };
    if let Some(f) = text("formula") {
        values = vec![f];
    }
    let format = match o.get("format") {
        None | Some(Json::Null) => None,
        Some(f) => {
            let format = CondFormat::of_json(f)?;
            if format == CondFormat::default() {
                return Err(ras_i18n::tr!("`format` に書式（numberFormat・color・bold・italic・underline・strike・fill・pattern・patternColor・border・borders）を指定してください", "Give `format` some formatting (numberFormat, color, bold, italic, underline, strike, fill, pattern, patternColor, border, borders)").into());
            }
            Some(Box::new(format))
        }
    };
    let colors = match o.get("colors") {
        None | Some(Json::Null) => Vec::new(),
        Some(Json::Array(list)) => list
            .iter()
            .map(|c| hex_color(c, "colors"))
            .collect::<Result<_>>()?,
        Some(c) => vec![hex_color(c, "colors")?],
    };
    let solid = flag("solid");
    // A bar's border: given, or none (`false`); else as Excel's: a gradient's of its color.
    let bar_border = match o.get("barBorder") {
        _ if kind != "dataBar" => None,
        None if solid => None,
        None => colors.first().cloned(),
        Some(Json::Null | Json::Bool(false)) => None,
        Some(c) => Some(hex_color(c, "barBorder")?),
    };
    // A color of a bar's negative values or axis: `RRGGBB`, or empty (Excel's).
    let bar_color = |key: &str| -> Result<String> {
        match o.get(key) {
            None | Some(Json::Null) => Ok(String::new()),
            Some(c) => hex_color(c, key),
        }
    };
    let rule = CondRule {
        kind,
        operator: text("operator").unwrap_or_default(),
        values,
        text: text("text").unwrap_or_default(),
        rank: o
            .get("rank")
            .and_then(Json::as_u64)
            .map_or(10, |n| n.min(u32::MAX as u64) as u32),
        bottom: flag("bottom"),
        percent: flag("percent"),
        below: flag("below"),
        equal: flag("equal"),
        std_dev: o
            .get("stdDev")
            .and_then(Json::as_u64)
            .map_or(0, |n| n.min(u32::MAX as u64) as u32),
        period: text("period").unwrap_or_default(),
        colors,
        icons: text("icons").unwrap_or_default(),
        reverse: flag("reverse"),
        icon_only: flag("iconOnly"),
        bar_only: flag("barOnly"),
        solid,
        bar_border,
        direction: text("direction").unwrap_or_default(),
        negative_fill: bar_color("negativeFill")?,
        negative_fill_same: flag("negativeFillSame"),
        negative_border: bar_color("negativeBorder")?,
        negative_border_same: flag("negativeBorderSame"),
        axis: text("axis").unwrap_or_default(),
        axis_color: bar_color("axisColor")?,
        thresholds: match o.get("thresholds") {
            None | Some(Json::Null) => Vec::new(),
            Some(Json::Array(list)) => list
                .iter()
                .map(|t| {
                    let kind = t
                        .get("type")
                        .and_then(Json::as_str)
                        .ok_or(ras_i18n::tr!("`thresholds` の要素は { \"type\": \"num\", \"value\": 10 } のように指定してください", "Write each element of `thresholds` like { \"type\": \"num\", \"value\": 10 }"))?;
                    let value = match t.get("value") {
                        None | Some(Json::Null) => String::new(),
                        Some(Json::String(v)) => v.clone(),
                        Some(v) => v.to_string(),
                    };
                    Ok(conditional::Threshold {
                        kind: kind.to_string(),
                        value,
                        gte: t.get("gte").and_then(Json::as_bool).unwrap_or(true),
                    })
                })
                .collect::<Result<_>>()?,
            Some(_) => return Err(ras_i18n::tr!("`thresholds` は配列で指定してください", "`thresholds` must be an array").into()),
        },
        format,
        stop: flag("stop"),
        ..CondRule::default()
    };
    rule.check()?;
    Ok(rule)
}

thread_local! {
    /// Whether the workbook being edited was made by Japanese Excel ([`japanese_book`]): the
    /// default fonts of what an edit adds (controls, notes) follow it.
    static JAPANESE_BOOK: std::cell::Cell<bool> = const { std::cell::Cell::new(true) };
}

/// `f` run as for editing a workbook that is Japanese or not ([`editing_japanese_book`]).
pub(crate) fn as_japanese<T>(japanese: bool, f: impl FnOnce() -> T) -> T {
    let before = JAPANESE_BOOK.with(|j| j.replace(japanese));
    let out = f();
    JAPANESE_BOOK.with(|j| j.set(before));
    out
}

/// Whether the workbook `apply` is editing is a Japanese one (true outside `apply`).
pub(crate) fn editing_japanese_book() -> bool {
    JAPANESE_BOOK.with(|j| j.get())
}

/// Whether the workbook was made by Japanese Excel, judged by its default font (the first font
/// of its styles, which Excel takes from the language it is installed in): a Japanese face
/// (游ゴシック, ＭＳ Ｐゴシック, メイリオ, … or their English names) or the Japanese character set
/// (128). A workbook without styles, or with a font of another language (Calibri, Aptos,
/// 맑은 고딕, 等线), is not.
pub fn japanese_book(bytes: &[u8]) -> bool {
    let Ok(mut pack) = Pack::open(bytes) else {
        return false;
    };
    let Some(part) = pack.find("xl/styles.xml") else {
        return false;
    };
    let Ok(Some(doc)) = pack.text(&part) else {
        return false;
    };
    japanese_default_font(&doc)
}

/// [`japanese_book`] of the text of `xl/styles.xml`.
fn japanese_default_font(styles: &str) -> bool {
    let Some(fonts) = styles.find("<fonts").map(|i| &styles[i..]) else {
        return false;
    };
    let Some(font) = fonts.find("<font").and_then(|i| {
        // `<fonts …>` itself also starts with `<font`: the first element after it.
        let rest = &fonts[i + 6..];
        rest.find("<font").map(|j| &rest[j..])
    }) else {
        return false;
    };
    let font = &font[..font.find("</font>").unwrap_or(font.len())];
    let attr = |tag: &str| {
        let at = font.find(&format!("<{tag} "))?;
        let rest = &font[at..];
        let v = rest.find("val=\"")? + 5;
        let end = rest[v..].find('"')? + v;
        Some(rest[v..end].to_string())
    };
    if attr("charset").as_deref() == Some("128") {
        return true;
    }
    let Some(name) = attr("name") else {
        return false;
    };
    japanese_font_name(&name)
}

/// Whether a font is a Japanese one by its name (游ゴシック, ＭＳ Ｐゴシック, メイリオ, … or their
/// English names).
pub(crate) fn japanese_font_name(name: &str) -> bool {
    let lower = name.to_lowercase();
    let kana = name
        .chars()
        .any(|c| matches!(c, '\u{3040}'..='\u{30ff}' | '\u{ff01}'..='\u{ff5e}'));
    kana || name.contains('游')
        || [
            "yu gothic",
            "yu mincho",
            "meiryo",
            "ms gothic",
            "ms pgothic",
            "ms mincho",
            "ms pmincho",
            "ms ui gothic",
            "biz ud",
            "hiragino",
        ]
        .iter()
        .any(|f| lower.starts_with(f))
}

thread_local! {
    /// [`apply_keeping_book`] is running: the workbook [`verify`] read back is kept.
    static KEEP_VERIFIED: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    /// The file [`verify`] read back last, the workbook it read (with the values the file has),
    /// and the sheets the edit left as they were ([`apply_group`]'s, else None).
    static VERIFIED: std::cell::RefCell<Option<(Vec<u8>, Kept)>> = const { std::cell::RefCell::new(None) };
    /// The sheets [`apply_group`] left as they were, for [`verify`] to keep with the workbook.
    static UNCHANGED: std::cell::RefCell<Option<Vec<String>>> = const { std::cell::RefCell::new(None) };
    /// What the edits [`apply_group`] made changed of the sheets, when that is told by their
    /// cells ([`changed_cells`]), for [`verify`] to keep with the workbook.
    static CHANGED: std::cell::RefCell<Option<Changes>> = const { std::cell::RefCell::new(None) };
    /// A workbook read of a file before (with the values it has), for [`apply_group`] to edit
    /// instead of reading the file again when it edits that file ([`apply_reading`]).
    static READ: std::cell::RefCell<Option<(Vec<u8>, Kept)>> = const { std::cell::RefCell::new(None) };
    /// The workbooks the edits are done with, to be dropped when there is time
    /// ([`release_garbage`]): dropping one of a large workbook takes a while.
    static GARBAGE: std::cell::RefCell<Vec<Book>> = const { std::cell::RefCell::new(Vec::new()) };
    /// How many times [`apply_group`] ran in [`apply_keeping_book`].
    static GROUPS: std::cell::Cell<u32> = const { std::cell::Cell::new(0) };
    /// The edit [`apply_group`] makes is followed by another insertion or deletion
    /// ([`apply_ops`]): its file is not read back, the workbook edited is kept for the next.
    static FOLLOWED: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    /// The workbook [`apply_group`] edited last and did not read back, for the edit after it.
    static CHAIN: std::cell::RefCell<Option<Chain>> = const { std::cell::RefCell::new(None) };
}

/// A workbook edited whose file was written and not read back: the insertion or deletion after
/// it is made on it, and the file of the last one is read back ([`verify`]) against what all of
/// them left. Rows or columns deleted in several places are then one reading of the file.
struct Chain {
    /// The file written of it.
    bytes: Vec<u8>,
    book: Book,
    /// What [`Book::snapshot`] gave of it, with its formats.
    snapshot: Snapshot,
    styles: Styles,
}

/// Drops the workbook kept for the edit after ([`CHAIN`]).
fn unchain() {
    if let Some(c) = CHAIN.with(|c| c.borrow_mut().take()) {
        release_later(c.book);
    }
}

/// What [`apply_keeping_book`] gives besides the file.
pub struct Kept {
    /// The workbook of the file, as [`Book::open_bytes_as`] reads it (with the values the file
    /// has).
    pub book: Book,
    /// The sheets the edit left as they were, those of other sheets being only their cells:
    /// their cells, formats, sizes and merged cells are the same, and so are the names. None:
    /// not known.
    pub unchanged: Option<Vec<String>>,
    /// What the edit changed of the sheets, when their cells tell it (edits of the cells only,
    /// made together, that changed few cells): the cells that are others (`cells`), and the
    /// sheets whose rows, columns, merged cells or filter are (`sized`). A page that drew the
    /// workbook before the edit draws only these again ([`crate::view::patch`]). None: not
    /// known.
    pub changed: Option<Changes>,
    /// What [`Book::snapshot`] gave of the workbook as read, with its formats.
    snapshot: Option<(Snapshot, Styles)>,
}

impl Kept {
    /// A workbook read with [`Book::open_bytes_as`] (with the values the file has), to be edited
    /// with [`apply_reading`].
    pub fn of(book: Book) -> Kept {
        Kept {
            book,
            unchanged: None,
            changed: None,
            snapshot: None,
        }
    }
}

impl Kept {
    /// Takes what [`Book::snapshot`] gives of the workbook while it is still as its file has
    /// it (when it was not taken yet): the first edit written is then compared with it, not
    /// with the file read again. For a page to call while it is idle.
    pub fn snapshot_now(&mut self) {
        if self.snapshot.is_none() {
            let mut styles = Styles::default();
            let cells = self.book.snapshot(&mut styles, &[]);
            self.snapshot = Some((cells, styles));
        }
    }
}

/// Keeps `book` to be dropped later ([`release_garbage`]), when the page is idle: dropping a
/// large workbook takes long.
pub fn release_later(book: Book) {
    // (A few at most: where nothing drops them, the oldest now.)
    let old = GARBAGE.with(|g| {
        let mut g = g.borrow_mut();
        g.push(book);
        let over = g.len().saturating_sub(3);
        g.drain(..over).collect::<Vec<_>>()
    });
    drop(old);
}

/// Drops the workbooks kept to be dropped later ([`release_later`], the edits').
pub fn release_garbage() {
    let list = GARBAGE.with(|g| std::mem::take(&mut *g.borrow_mut()));
    drop(list);
}

/// [`apply`], with the workbook of the file made as [`Book::open_bytes_as`] reads it (`volatile`
/// false: the values the file has), when the check of the file read it back already: a page
/// that draws the workbook after an edit does not read it again.
/// [`apply_keeping_book`] with `read`, the workbook of the file `bytes` as
/// [`Book::open_bytes_as`] read it (with the values the file has; drawn since), edited instead of
/// reading the file again.
pub fn apply_reading(bytes: &[u8], ops: &[Op], read: Kept) -> Result<(Vec<u8>, Option<Kept>)> {
    READ.with(|r| *r.borrow_mut() = Some((bytes.to_vec(), read)));
    let out = apply_keeping_book(bytes, ops);
    READ.with(|r| *r.borrow_mut() = None);
    out
}

pub fn apply_keeping_book(bytes: &[u8], ops: &[Op]) -> Result<(Vec<u8>, Option<Kept>)> {
    let was = KEEP_VERIFIED.with(|k| k.replace(true));
    GROUPS.with(|g| g.set(0));
    let out = apply_file(bytes, ops);
    KEEP_VERIFIED.with(|k| k.set(was));
    let kept = VERIFIED.with(|v| v.borrow_mut().take());
    let out = out?;
    // (The sheets left as they were are known of one group of edits of the cells only.)
    let one = GROUPS.with(|g| g.get()) == 1 && ops.iter().all(Op::cells_only);
    // (So are the cells that changed, and with the sheet's filter put on or off.)
    let told = GROUPS.with(|g| g.get()) == 1 && ops.iter().all(Op::told_by_cells);
    let kept = kept.filter(|(b, _)| *b == out).map(|(_, mut kept)| {
        kept.unchanged = kept.unchanged.filter(|_| one);
        kept.changed = kept.changed.filter(|_| told);
        kept
    });
    Ok((out, kept))
}

/// The workbook file `bytes` (.xlsx / .xlsm) with `ops` made, in order: on the workbook's
/// model, written by it ([`apply_on_model`]), when the model makes them all ([`on_model`]);
/// else still on the file ([`apply_file`]).
pub fn apply(bytes: &[u8], ops: &[Op]) -> Result<Vec<u8>> {
    if !ops.is_empty() && ops.iter().all(on_model) {
        return apply_on_model(bytes, ops);
    }
    apply_file(bytes, ops)
}

/// [`apply`] made on the file, part by part. The editor ([`live`]) still makes its edits so
/// (its undo is the parts changed), until they are commands on the workbook it keeps open
/// (RAS ROADMAP #77). The default fonts of the controls and notes it adds are those of the
/// workbook's language ([`japanese_book`]).
pub fn apply_file(bytes: &[u8], ops: &[Op]) -> Result<Vec<u8>> {
    let japanese = japanese_book(bytes);
    let before = JAPANESE_BOOK.with(|j| j.replace(japanese));
    let out = apply_ops(bytes, ops);
    JAPANESE_BOOK.with(|j| j.set(before));
    out
}

/// [`apply`] of edits of the objects drawn over the sheets ([`Op::parts_only`]), with `book`
/// the workbook of the file `bytes` kept open: the file is not read for what the workbook
/// tells (where the rows and columns are), only its parts the edits change are, and `book` is
/// the workbook of the file made as well.
pub fn apply_parts(bytes: &[u8], ops: &[Op], book: &Book) -> Result<Vec<u8>> {
    let sheets: Vec<&str> = ops.iter().filter_map(Op::parts_sheet).collect();
    drawing::with_sizes(book, &sheets, || apply_file(bytes, ops))
}

/// [`apply_parts`] of edits that may put a chart ([`Op::puts_object`]): the cells of its data
/// are read of `book` (with what was typed into them since the file was written).
pub(crate) fn apply_objects(bytes: &[u8], ops: &[Op], book: &mut Book) -> Result<Vec<u8>> {
    let sheets: Vec<&str> = ops.iter().filter_map(Op::parts_sheet).collect();
    let sizes = drawing::sizes_taken(book, &sheets);
    let japanese = japanese_book(bytes);
    let before = JAPANESE_BOOK.with(|j| j.replace(japanese));
    let out = drawing::with_sizes_taken(sizes, || {
        let mut out = bytes.to_vec();
        for op in ops {
            out = match op {
                Op::Chart { sheet, edit } => chart::chart_on(&out, sheet, edit, book)?,
                op => apply_ops(&out, std::slice::from_ref(op))?,
            };
        }
        Ok(out)
    });
    JAPANESE_BOOK.with(|j| j.set(before));
    out
}

fn apply_ops(bytes: &[u8], ops: &[Op]) -> Result<Vec<u8>> {
    unchain();
    let out = apply_each(bytes, ops);
    FOLLOWED.with(|f| f.set(false));
    unchain();
    out
}

fn apply_each(bytes: &[u8], ops: &[Op]) -> Result<Vec<u8>> {
    let mut bytes = bytes.to_vec();
    FILTER_FORMATS.with(|f| f.set(false));
    // Edits that move no cells are made together; one that does (an insertion, a deletion) on
    // its own: where the cells of the file go is then one plain mapping.
    let mut at = 0;
    while at < ops.len() {
        let mut end = at + 1;
        if !ops[at].structural() {
            while end < ops.len() && !ops[end].structural() {
                end += 1;
            }
        }
        bytes = match &ops[at] {
            // The drawing, not the cells.
            Op::Macro {
                sheet,
                object,
                shape,
                name,
            } => macros::assign(&bytes, sheet, object, *shape, name)?,
            Op::Freeze { sheet, at } => panes::freeze(&bytes, sheet, *at)?,
            // The rows hidden and shown, and the table's filter in its part.
            Op::FilterBy {
                sheet,
                column,
                show,
                table: Some(name),
            } => {
                let out = cells(&bytes, &ops[at..end])?;
                table_filter(&out, sheet, name, *column, show.as_ref())?
            }
            Op::Split { sheet, at } => panes::split(&bytes, sheet, *at)?,
            Op::ExternalLink {
                action,
                link,
                to,
                folder,
            } => external_link(&bytes, *action, link, to, folder.as_deref())?,
            Op::Sheet { edit } => {
                let out = tabs::edit(&bytes, edit)?;
                // The formulas that used the sheet are `#REF!` now: their values as Excel has them.
                if matches!(edit, ras_ovba::SheetEdit::Remove { .. }) {
                    calculated(&out)?
                } else {
                    out
                }
            }
            Op::TabColor { sheet, color } => tabs::color(&bytes, sheet, color.as_deref())?,
            Op::SheetVisible { sheet, visible } => tabs::visible(&bytes, sheet, *visible)?,
            Op::MoveSheet { sheet, before } => tabs::move_to(&bytes, sheet, before.as_deref())?,
            Op::Protect { sheet, change } => tabs::protect(&bytes, sheet, change)?,
            Op::Conditional {
                sheet,
                ranges,
                rule,
            } => conditional::conditional(&bytes, sheet, ranges, rule.as_ref())?,
            Op::ConditionalRules { sheet, rules } => conditional::manage(&bytes, sheet, rules)?,
            Op::Name { change } => match change {
                // Renamed: the formulas that use it follow, as Excel has them (first: the
                // stand-in reads no formula that uses a name the workbook does not have).
                NameChange::Define {
                    old: Some((old, scope)),
                    new,
                } if old != new.name.trim() && names::name_ok(new.name.trim()) => {
                    let uses = rename_name_uses(&bytes, old, new.name.trim(), scope.as_deref())?;
                    names::change(&uses, change)?
                }
                _ => names::change(&bytes, change)?,
            },
            Op::Validation {
                sheet,
                ranges,
                rule,
            } => validation::validation(&bytes, sheet, ranges, rule.as_ref())?,
            Op::Link { sheet, range, link } => insert::link(&bytes, sheet, *range, link.as_ref())?,
            Op::Note {
                sheet,
                at,
                text,
                author,
            } => insert::note(&bytes, sheet, *at, text.as_deref(), author)?,
            Op::Shape {
                sheet,
                kind,
                place,
                text,
                flip,
                name,
                id,
            } => drawing::shape(
                &bytes,
                sheet,
                kind,
                place,
                text,
                *flip,
                (name.as_deref(), *id),
            )?,
            Op::Picture {
                sheet,
                place,
                data,
                name,
                id,
            } => drawing::picture(&bytes, sheet, place, data, (name.as_deref(), *id))?,
            Op::Object {
                sheet,
                name,
                find,
                change,
            } => match find {
                // Found on the workbook as the edits before left it.
                Some(f) => {
                    let found = objects::resolve(&bytes, sheet, f)?;
                    let change = ObjectChange {
                        id: found.id,
                        shape: found.shape.or(change.shape),
                        ..(**change).clone()
                    };
                    drawing::object(&bytes, sheet, &found.name, &change)?
                }
                None => drawing::object(&bytes, sheet, name, change)?,
            },
            Op::Duplicate {
                sheet,
                name,
                find,
                place,
                rename,
            } => {
                let (name, id) = match find {
                    Some(f) => {
                        let found = objects::resolve(&bytes, sheet, f)?;
                        if found.shape.is_some() {
                            return Err(ras_i18n::trf!(
                                "`{}` はコントロールのため、ここでは複製できません（Excel で行ってください）",
                                "`{}` is a control, so it cannot be duplicated here (do it in Excel)",
                                found.name
                            ));
                        }
                        (found.name, found.id)
                    }
                    None => (name.clone(), None),
                };
                objects::duplicate(&bytes, sheet, &name, id, place.as_ref(), rename.as_deref())?
            }
            Op::Control { sheet, control } => {
                let out = controls::add(&bytes, sheet, control)?;
                // The linked cell gets the state or the value given: what the control shows is
                // the cell's value (Excel writes it when the control is set so).
                let text = match control.kind.as_str() {
                    "checkBox" if control.checked => Some("TRUE".to_string()),
                    "spinner" | "scrollBar" => control.value.map(|v| v.to_string()),
                    _ => None,
                };
                match (
                    text,
                    control
                        .link
                        .as_deref()
                        .and_then(|l| controls::linked(sheet, l)),
                ) {
                    (Some(text), Some((sheet, range))) => {
                        linked_set(out, Op::Set { sheet, range, text })?
                    }
                    _ => out,
                }
            }
            Op::ActiveX {
                sheet,
                control,
                place,
                name,
                text,
                font,
            } => controls::add_activex(
                &controls::full_controls(&bytes, sheet)?,
                sheet,
                control,
                place,
                name.as_deref(),
                text.as_deref(),
                font.as_ref(),
            )?,
            Op::Table {
                sheet,
                range,
                header,
                name,
            } => {
                // The cells first (the row of headings inserted, the headings made texts), then
                // the table over them.
                let (ops, range) = insert::table_cells(&bytes, sheet, *range, *header)?;
                let bytes = if ops.is_empty() {
                    bytes
                } else {
                    apply_file(&bytes, &ops)?
                };
                insert::table(&bytes, sheet, range, name.as_deref())?
            }
            Op::TableResize {
                sheet,
                table,
                range,
            } => insert::table_resize(&bytes, sheet, table, *range)?,
            Op::View { sheet, change } => page::view(&bytes, sheet, change)?,
            Op::PrintArea { sheet, areas } => page::set_own_name(
                &bytes,
                sheet,
                "_xlnm.Print_Area",
                (!areas.is_empty()).then_some((sheet.as_str(), areas.as_slice())),
                false,
            )?,
            Op::PageBreak {
                sheet,
                change: BreakChange::Move { columns, from, to },
            } => {
                // What the move does is worked out on the workbook (its pages), then written.
                let mut book = Book::open_bytes(&bytes)?;
                let si = sheet_index(&book, sheet)?;
                let plan = book.plan_break_move(si, *columns, *from, *to)?;
                let edit = BreakChange::Edit {
                    columns: plan.columns,
                    remove: plan.remove,
                    add: plan.add,
                };
                let out = page::breaks(&bytes, sheet, &edit)?;
                match plan.scale {
                    Some(scale) => {
                        let change = SetupChange {
                            scale: Some(scale),
                            fit: Some(false),
                            ..Default::default()
                        };
                        setup::setup(&out, sheet, &change)?
                    }
                    None => out,
                }
            }
            Op::PageBreak { sheet, change } => page::breaks(&bytes, sheet, change)?,
            Op::PageSetup { sheet, change } => setup::setup(&bytes, sheet, change)?,
            Op::ProtectWorkbook { change } => tabs::protect_book(&bytes, change)?,
            Op::Comment {
                sheet,
                at,
                change,
                author,
                date,
            } => comments::comment(
                &bytes,
                sheet,
                *at,
                change,
                author.as_deref(),
                date.as_deref(),
            )?,
            Op::Outline {
                sheet,
                change: OutlineChange::Summary { below, right },
            } => outline::summary(&bytes, sheet, *below, *right)?,
            Op::Chart { sheet, edit } => chart::chart(&bytes, sheet, edit)?,
            Op::AdvancedFilter {
                sheet,
                list,
                criteria,
                copy_to,
                ..
            } => {
                let list = {
                    let mut book = Book::open_bytes(&bytes)?;
                    let si = sheet_index(&book, sheet)?;
                    advanced_list_of(&mut book, si, *list)
                };
                let out = cells(&bytes, &ops[at..end])?;
                // The names Excel gives the list, the criteria and where the rows went; the
                // sheet filtered in place is in filter mode.
                let out = page::set_own_name(
                    &out,
                    sheet,
                    "_xlnm._FilterDatabase",
                    Some((sheet.as_str(), &[list])),
                    true,
                )?;
                let out = match criteria {
                    Some((on, r)) => page::set_own_name(
                        &out,
                        sheet,
                        "_xlnm.Criteria",
                        Some((on.as_str(), &[*r])),
                        false,
                    )?,
                    None => out,
                };
                match copy_to {
                    Some((on, to)) => {
                        let first = if to.is_single() {
                            RangeRef::new(
                                to.start,
                                CellRef::new(
                                    to.start.row,
                                    (to.start.col + list.width() - 1).min(MAX_COLS - 1),
                                ),
                            )
                        } else {
                            RangeRef::new(to.start, CellRef::new(to.start.row, to.end.col))
                        };
                        page::set_own_name(
                            &out,
                            on,
                            "_xlnm.Extract",
                            Some((on.as_str(), &[first])),
                            false,
                        )?
                    }
                    None => page::filter_mode(&out, sheet, true)?,
                }
            }
            Op::ShowAll { sheet } => {
                let mut group = vec![ops[at].clone()];
                if let Some(list) = page::advanced_list(&bytes, sheet)?.filter(|l| l.height() > 1) {
                    group.push(Op::Hide {
                        sheet: sheet.clone(),
                        range: RangeRef::new(
                            CellRef::new(list.start.row + 1, 0),
                            CellRef::new(list.end.row, MAX_COLS - 1),
                        ),
                        columns: false,
                        hidden: false,
                    });
                }
                let out = cells(&bytes, &group)?;
                page::filter_mode(&out, sheet, false)?
            }
            _ => {
                // (Rows or columns inserted or deleted one after the other.)
                let moves = |op: &Op| matches!(op, Op::Insert { .. } | Op::Delete { .. });
                FOLLOWED.with(|f| f.set(moves(&ops[at]) && ops.get(end).is_some_and(moves)));
                let out = cells(&bytes, &ops[at..end]);
                FOLLOWED.with(|f| f.set(false));
                out?
            }
        };
        at = end;
    }
    // A filter by a color names a format of the styles: written once the cells are, when a
    // filter that has one was written (`structure::filter`).
    if FILTER_FORMATS.with(|f| f.replace(false)) {
        bytes = conditional::filter_formats(&bytes)?;
    }
    Ok(bytes)
}

thread_local! {
    /// The cells the controls edited write to (their linked cells), kept to be written by the
    /// workbook kept open instead of into the file ([`apply_linked`]).
    static LINKED: std::cell::RefCell<Option<Vec<Op>>> = const { std::cell::RefCell::new(None) };
}

/// The file `out` with the linked cell of a control written (`set`): into the file, or kept
/// for the workbook kept open to write ([`apply_linked`]).
pub(crate) fn linked_set(out: Vec<u8>, set: Op) -> Result<Vec<u8>> {
    let kept = LINKED.with(|l| match l.borrow_mut().as_mut() {
        Some(list) => {
            list.push(set.clone());
            true
        }
        None => false,
    });
    if kept { Ok(out) } else { apply_file(&out, &[set]) }
}

/// [`apply_objects`] of edits of controls, without the cells they are linked to being written
/// into the file: the file made, and the edits of those cells, for the workbook kept open
/// (`book`) to make.
pub(crate) fn apply_linked(
    bytes: &[u8],
    ops: &[Op],
    book: &mut Book,
) -> Result<(Vec<u8>, Vec<Op>)> {
    let was = LINKED.with(|l| l.replace(Some(Vec::new())));
    let out = apply_objects(bytes, ops, book);
    let cells = LINKED.with(|l| l.replace(was)).unwrap_or_default();
    Ok((out?, cells))
}

thread_local! {
    /// A sheet's filter was written with a criterion by color whose format is still to be put
    /// into the styles (`conditional::filter_formats`).
    pub(crate) static FILTER_FORMATS: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

/// For edits that give cells a cell style (`format`'s `style`: `Hyperlink`, `Normal`): the
/// file with ハイパーリンク in its styles where it is given (added as Excel adds it), and the
/// edits with the style's number (`xfId`) in their place. None when no edit gives a style.
fn with_cell_styles(bytes: &[u8], ops: &[Op]) -> Result<Option<(Vec<u8>, Vec<Op>)>> {
    let gives = |op: &Op, name: Option<&str>| matches!(op, Op::Format { set, .. } if set.iter().any(|(k, v)| k == "style" && name.is_none_or(|n| v.as_str() == Some(n))));
    if !ops.iter().any(|op| gives(op, None)) {
        return Ok(None);
    }
    let mut bytes = bytes.to_vec();
    let mut link_xf = 0;
    if ops.iter().any(|op| gives(op, Some("Hyperlink"))) {
        let mut pack = Pack::open(&bytes)?;
        let part = pack.find("xl/styles.xml").ok_or(ras_i18n::tr!(
            "ブックに xl/styles.xml がありません",
            "The workbook has no xl/styles.xml"
        ))?;
        let doc = pack
            .text(&part)?
            .ok_or_else(|| ras_i18n::trf!("{part} を読めません", "Cannot read {part}"))?;
        let (doc, xf_id) = styles::with_hyperlink_style(&doc)?;
        link_xf = xf_id;
        bytes = pack.rewrite(&BTreeMap::from([(part, doc.into_bytes())]), &HashSet::new())?;
    }
    let mut ops = ops.to_vec();
    for op in &mut ops {
        if let Op::Format { set, .. } = op {
            for (key, value) in set.iter_mut() {
                if key != "style" {
                    continue;
                }
                let (k, id) = match value.as_str() {
                    Some("Hyperlink") => ("hyperlinkXf", link_xf),
                    Some("Normal") => ("normalXf", 0),
                    _ => {
                        return Err(ras_i18n::trf!(
                            "書式 `style` の値 {value} は指定できません（Hyperlink か Normal です）",
                            "The value {value} of the format `style` is not allowed (it is Hyperlink or Normal)"
                        ));
                    }
                };
                *key = k.into();
                *value = id.into();
            }
        }
    }
    Ok(Some((bytes, ops)))
}

/// The cells an insertion or a deletion moves, as an edit of the formulas' references.
fn edit_of(range: RangeRef, across: bool, insert: bool) -> Edit {
    let axis = if across { Axis::Cols } else { Axis::Rows };
    let whole = match axis {
        Axis::Rows => range.is_full_rows(),
        Axis::Cols => range.is_full_cols(),
    };
    let (at, count) = match axis {
        Axis::Rows => (range.start.row, range.height()),
        Axis::Cols => (range.start.col, range.width()),
    };
    match (whole, insert) {
        (true, true) => Edit::Insert { axis, at, count },
        (true, false) => Edit::Delete { axis, at, count },
        (false, true) => Edit::InsertCells { axis, range },
        (false, false) => Edit::DeleteCells { axis, range },
    }
}

fn sheet_index(book: &Book, name: &str) -> Result<usize> {
    book.find_sheet(name)
        .ok_or_else(|| ras_i18n::trf!("シート `{name}` がありません", "No sheet `{name}`"))
}

fn sized(at: CellRef, height: u32, width: u32) -> Result<RangeRef> {
    at.offset(height as i64 - 1, width as i64 - 1)
        .map(|end| RangeRef::new(at, end))
        .ok_or_else(|| {
            ras_i18n::tr!(
                "貼り付け先がシートの外です",
                "The paste area is outside the sheet"
            )
            .to_string()
        })
}

fn limit(cells: u64) -> Result<()> {
    if cells > MAX_CELLS {
        return Err(ras_i18n::trf!(
            "範囲が大きすぎます（一度に書き込めるのは {MAX_CELLS} セルまでです）",
            "The range is too large (at most {MAX_CELLS} cells can be written at once)"
        ));
    }
    Ok(())
}

/// `from` pasted at `to`, repeated over it when it is a multiple of `from` (as Excel pastes).
fn copy(book: &mut Book, fi: usize, from: RangeRef, ti: usize, to: RangeRef) -> Result<RangeRef> {
    paste(book, fi, from, ti, to, &Paste::all())
}

/// Where [`paste`] writes a range pasted at another.
struct PasteTarget {
    /// The cells written to.
    cells: RangeRef,
    /// The rows and columns of one copy.
    size: (u32, u32),
    /// How many copies down and across.
    copies: (u32, u32),
}

/// Where [`paste`] writes `from` pasted at `to`.
fn paste_target(from: RangeRef, to: RangeRef, p: &Paste) -> Result<PasteTarget> {
    let (h, w) = if p.transpose {
        (from.width(), from.height())
    } else {
        (from.height(), from.width())
    };
    let (rows, cols) = if to.height() % h == 0 && to.width() % w == 0 {
        (to.height() / h, to.width() / w)
    } else {
        (1, 1)
    };
    let cells = sized(to.start, h * rows, w * cols)?;
    if u64::from(rows) * u64::from(cols) > 10_000 {
        return Err(
            ras_i18n::tr!("貼り付け先が大きすぎます", "The paste area is too large").into(),
        );
    }
    Ok(PasteTarget {
        cells,
        size: (h, w),
        copies: (rows, cols),
    })
}

/// What `p` says of `from` pasted at `to`, repeated over it when it is a multiple of `from`
/// (turned, when the rows and columns are swapped).
fn paste(
    book: &mut Book,
    fi: usize,
    from: RangeRef,
    ti: usize,
    to: RangeRef,
    p: &Paste,
) -> Result<RangeRef> {
    let PasteTarget {
        cells: target,
        size: (h, w),
        copies: (rows, cols),
    } = paste_target(from, to, p)?;
    for r in 0..rows {
        for c in 0..cols {
            let at = CellRef::new(to.start.row + r * h, to.start.col + c * w);
            book.paste(fi, from, ti, at, p)?;
        }
    }
    Ok(target)
}

/// The file with what the column `column` (of the sheet) of the filter of the table `name`
/// filters by written into the table's part (`filterColumn` of its `autoFilter`), or taken out.
fn table_filter(
    bytes: &[u8],
    sheet: &str,
    name: &str,
    column: u32,
    criterion: Option<&crate::book::FilterCriterion>,
) -> Result<Vec<u8>> {
    let mut s = insert::Sheet::open(bytes, sheet)?;
    let mut found = None;
    for (_, kind, part, _) in s.rels()? {
        if !kind.ends_with("/table") {
            continue;
        }
        let Some(doc) = s.text(&part)? else {
            continue;
        };
        let Some(root) = scan::tree(&doc, &[]) else {
            continue;
        };
        if root
            .attr(&doc, "displayName")
            .is_some_and(|n| n.eq_ignore_ascii_case(name))
        {
            found = Some((part, doc));
            break;
        }
    }
    let Some((part, doc)) = found else {
        return Err(ras_i18n::trf!(
            "テーブル `{name}` がありません",
            "No table `{name}`"
        ));
    };
    let root = scan::tree(&doc, &[])
        .ok_or_else(|| ras_i18n::trf!("{part} を読み取れません", "Cannot read {part}"))?;
    let Some(filter) = root.child("autoFilter") else {
        return Ok(bytes.to_vec());
    };
    let p = scan::prefix(root.name);
    let start = filter
        .attr(&doc, "ref")
        .and_then(|r| RangeRef::parse(&r.replace('$', "")))
        .map_or(0, |r| r.start.col);
    let offset = column.saturating_sub(start);
    // The columns as they are, that one put in its place (a hidden button stays).
    let mut columns: Vec<(u32, String)> = Vec::new();
    let mut hidden = false;
    for c in filter
        .children
        .iter()
        .filter(|c| c.local() == "filterColumn")
    {
        let id: u32 = c
            .attr(&doc, "colId")
            .and_then(|i| i.parse().ok())
            .unwrap_or(0);
        if id == offset {
            hidden = matches!(c.attr(&doc, "hiddenButton").as_deref(), Some("1" | "true"));
        } else {
            columns.push((id, doc[c.span()].to_string()));
        }
    }
    let inner = criterion.and_then(crate::book::snapshot::criterion_xml);
    // (A filter by a color names its format once the styles have it.)
    if inner.as_ref().is_some_and(|x| x.contains("dxfId=\"@")) {
        FILTER_FORMATS.with(|f| f.set(true));
    }
    let hide = if hidden { " hiddenButton=\"1\"" } else { "" };
    match inner {
        Some(inner) => columns.push((
            offset,
            format!("<{p}filterColumn colId=\"{offset}\"{hide}>{inner}</{p}filterColumn>"),
        )),
        None if hidden => columns.push((
            offset,
            format!("<{p}filterColumn colId=\"{offset}\"{hide}/>"),
        )),
        None => {}
    }
    columns.sort_by_key(|c| c.0);
    let open = &doc[filter.open.clone()];
    let head = open
        .strip_suffix("/>")
        .map_or(open.to_string(), |t| format!("{t}>"));
    let xml = if columns.is_empty() {
        format!("{}/>", head.trim_end_matches('>'))
    } else {
        format!(
            "{head}{}</{}>",
            columns.into_iter().map(|c| c.1).collect::<String>(),
            filter.name
        )
    };
    let mut edits = Edits::default();
    edits.replace(filter.span(), xml);
    let text = edits.apply(&doc);
    s.put(&part, text);
    s.finish(None)
}

/// The data a single cell stands for: the filter's range when the cell is in it, else the
/// cells around it; a range of several cells is itself.
fn around(book: &mut Book, si: usize, range: RangeRef) -> RangeRef {
    if !range.is_single() {
        return range;
    }
    match book.auto_filter(si) {
        Some((filter, _)) if filter.contains(range.start) => filter,
        _ => book.current_region(si, range.start),
    }
}

/// VBA's colour number (blue, green, red) of `#RRGGBB`.
fn colour(text: &str) -> Result<f64> {
    let hex = text.trim().trim_start_matches('#');
    let rgb = u32::from_str_radix(hex, 16)
        .ok()
        .filter(|_| hex.len() == 6)
        .ok_or_else(|| {
            ras_i18n::trf!(
                "色 `{text}` を読み取れません（#RRGGBB で指定してください）",
                "Cannot read the color `{text}` (write it as #RRGGBB)"
            )
        })?;
    Ok(f64::from(
        ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | (rgb >> 16),
    ))
}

/// `LineStyle` and `Weight` of a line of the ribbon's 線のスタイル.
fn border_line(name: &str) -> Option<(f64, f64)> {
    const THIN: f64 = 2.0;
    const MEDIUM: f64 = -4138.0;
    Some(match name {
        "thin" => (1.0, THIN),
        "hair" => (1.0, 1.0),
        "dotted" => (-4118.0, THIN),
        "dashed" => (-4115.0, THIN),
        "dashDot" => (4.0, THIN),
        "dashDotDot" => (5.0, THIN),
        "double" => (-4119.0, 4.0),
        "medium" => (1.0, MEDIUM),
        "mediumDashed" => (-4115.0, MEDIUM),
        "mediumDashDot" => (4.0, MEDIUM),
        "mediumDashDotDot" => (5.0, MEDIUM),
        "slantDashDot" => (13.0, MEDIUM),
        "thick" => (1.0, 4.0),
        _ => return None,
    })
}

/// One format of the toolbar given to the cells of `range`.
fn format(book: &mut Book, si: usize, range: RangeRef, key: &str, value: &Json) -> Result<()> {
    const NONE: f64 = -4142.0;
    let wrong = || {
        ras_i18n::trf!(
            "書式 `{key}` の値 {value} は指定できません",
            "The value {value} of the format `{key}` is not allowed"
        )
    };
    let flag = || value.as_bool().map(Val::Bool).ok_or_else(wrong);
    let text = || value.as_str().ok_or_else(wrong);
    let mut set = |prop: &str, v: Val| book.set_format(si, range, prop, &v);
    match key {
        "bold" => set("font.bold", flag()?),
        "italic" => set("font.italic", flag()?),
        // On or off, or the kind of line (セルの書式設定 > フォント > 下線).
        "underline" => match value {
            Json::String(kind) => set(
                "font.underline",
                Val::Num(match kind.as_str() {
                    "none" => NONE,
                    "single" => 2.0,
                    "double" => -4119.0,
                    "singleAccounting" => 4.0,
                    "doubleAccounting" => 5.0,
                    _ => return Err(wrong()),
                }),
            ),
            _ => set("font.underline", flag()?),
        },
        "superscript" => set("font.superscript", flag()?),
        "subscript" => set("font.subscript", flag()?),
        // セルの書式設定 > 保護 > 表示しない.
        "hidden" => set("formulahidden", flag()?),
        "shrink" => set("shrinktofit", flag()?),
        "indent" => set(
            "indentlevel",
            Val::Num(
                value
                    .as_f64()
                    .filter(|n| (0.0..=250.0).contains(n))
                    .ok_or_else(wrong)?
                    .round(),
            ),
        ),
        // The angle of the text (-90 to 90 degrees), or "vertical" (縦書き: letters stacked).
        "orientation" => set(
            "orientation",
            Val::Num(match value {
                Json::String(s) if s == "vertical" => -4166.0,
                _ => value
                    .as_f64()
                    .filter(|d| (-90.0..=90.0).contains(d))
                    .ok_or_else(wrong)?
                    .round(),
            }),
        ),
        // 文字の方向: "context" (the text's own), "ltr", "rtl".
        "readingOrder" => set(
            "readingorder",
            Val::Num(match text()? {
                "context" => -5002.0,
                "ltr" => -5003.0,
                "rtl" => -5004.0,
                _ => return Err(wrong()),
            }),
        ),
        // 塗りつぶし: { pattern, color, background } — the pattern's name (the file's: `solid`,
        // `lightGray`, ...; `none`), its color, and the cell's color under it (#RRGGBB, null
        // for none).
        "pattern" => {
            let o = value.as_object().ok_or_else(wrong)?;
            let color = |k: &str| -> Result<Option<f64>> {
                match o.get(k) {
                    None | Some(Json::Null) => Ok(None),
                    Some(c) => Ok(Some(colour(c.as_str().ok_or_else(wrong)?)?)),
                }
            };
            let (fg, bg) = (color("color")?, color("background")?);
            let kind = o.get("pattern").and_then(Json::as_str).ok_or_else(wrong)?;
            let code = match kind {
                "none" => NONE,
                "solid" => 1.0,
                "mediumGray" => -4124.0,
                "darkGray" => -4125.0,
                "lightGray" => -4126.0,
                "gray125" => 17.0,
                "gray0625" => 18.0,
                "darkHorizontal" => -4128.0,
                "darkVertical" => -4166.0,
                "darkDown" => -4121.0,
                "darkUp" => -4162.0,
                "darkGrid" => 9.0,
                "darkTrellis" => 10.0,
                "lightHorizontal" => 11.0,
                "lightVertical" => 12.0,
                "lightDown" => 13.0,
                "lightUp" => 14.0,
                "lightGrid" => 15.0,
                "lightTrellis" => 16.0,
                _ => return Err(wrong()),
            };
            // (Anew: no colors of a fill before.)
            set("interior.pattern", Val::Num(NONE))?;
            if code == NONE {
                return Ok(());
            }
            set("interior.pattern", Val::Num(code))?;
            // The file's foreground: a solid fill's color, a pattern's lines (black without
            // one); its background: the cell's color under a pattern (none: white).
            if code == 1.0 {
                return set("interior.color", Val::Num(fg.or(bg).ok_or_else(wrong)?));
            }
            set("interior.color", Val::Num(fg.unwrap_or(0.0)))?;
            match bg {
                Some(b) => set("interior.patterncolor", Val::Num(b)),
                None => Ok(()),
            }
        }
        // (`style` once the styles have ハイパーリンク: its number.) Its font: underlined, in the
        // theme's colour of links.
        "hyperlinkXf" => {
            let id = value.as_f64().ok_or_else(wrong)?;
            set("font.underline", Val::Bool(true))?;
            set("font.themecolor", Val::Num(10.0))?;
            set("style.xfid", Val::Num(id))
        }
        // (`style` Normal.) The standard style's font: not underlined, in the theme's text colour.
        "normalXf" => {
            set("font.underline", Val::Bool(false))?;
            set("font.themecolor", Val::Num(1.0))?;
            set("style.xfid", Val::Num(0.0))
        }
        "strike" => set("font.strikethrough", flag()?),
        // ホーム > 書式 > セルのロック.
        "locked" => set("locked", flag()?),
        "wrap" => set("wraptext", flag()?),
        "fontName" => set("font.name", Val::Text(text()?.to_string())),
        "fontSize" => set(
            "font.size",
            Val::Num(
                value
                    .as_f64()
                    .filter(|s| (1.0..=409.0).contains(s))
                    .ok_or_else(wrong)?,
            ),
        ),
        "color" => match value {
            // Automatic: black.
            Json::Null => set("font.color", Val::Num(0.0)),
            _ => set("font.color", Val::Num(colour(text()?)?)),
        },
        "fill" => match value {
            Json::Null => set("interior.pattern", Val::Num(NONE)),
            _ => set("interior.color", Val::Num(colour(text()?)?)),
        },
        "align" => set(
            "horizontalalignment",
            Val::Num(match text()? {
                "left" => -4131.0,
                "center" => -4108.0,
                "right" => -4152.0,
                "general" => 1.0,
                "fill" => 5.0,
                "justify" => -4130.0,
                "centerContinuous" => 7.0,
                "distributed" => -4117.0,
                _ => return Err(wrong()),
            }),
        ),
        "valign" => set(
            "verticalalignment",
            Val::Num(match text()? {
                "top" => -4160.0,
                "middle" => -4108.0,
                "bottom" => -4107.0,
                "justify" => -4130.0,
                "distributed" => -4117.0,
                _ => return Err(wrong()),
            }),
        ),
        "numberFormat" => book.set_number_format(si, range, text()?),
        // The sides of セルの書式設定 > 罫線, each { line, color } or null (none): `left`, `top`,
        // `right`, `bottom` of the range, `insideV` and `insideH` between its cells, `diagDown`
        // (＼) and `diagUp` (／) of each cell. The sides not named stay as they are.
        "borders" => {
            let o = value.as_object().ok_or_else(wrong)?;
            for (side, spec) in o {
                let index = match side.as_str() {
                    "left" => "7",
                    "top" => "8",
                    "bottom" => "9",
                    "right" => "10",
                    "insideV" => "11",
                    "insideH" => "12",
                    "diagDown" => "5",
                    "diagUp" => "6",
                    _ => return Err(wrong()),
                };
                if spec.is_null() {
                    set(&format!("borders.{index}.linestyle"), Val::Num(NONE))?;
                    continue;
                }
                let line = spec.get("line").and_then(Json::as_str).unwrap_or("thin");
                let (linestyle, weight) = border_line(line).ok_or_else(wrong)?;
                set(&format!("borders.{index}.linestyle"), Val::Num(linestyle))?;
                set(&format!("borders.{index}.weight"), Val::Num(weight))?;
                match spec.get("color") {
                    None | Some(Json::Null) => {
                        set(&format!("borders.{index}.colorindex"), Val::Num(-4105.0))?
                    }
                    Some(c) => set(
                        &format!("borders.{index}.color"),
                        Val::Num(colour(c.as_str().ok_or_else(wrong)?)?),
                    )?,
                }
            }
            Ok(())
        }
        "border" => {
            // A preset of the ribbon's menu: its name, or { preset, line, color } with the
            // line (`thin`, `dashed`, `double`, ...: the 線のスタイル) its plain sides take and
            // the color (#RRGGBB, null: automatic) of all its sides.
            let (preset, line, color) = match value {
                Json::Object(o) => (
                    o.get("preset").and_then(Json::as_str).ok_or_else(wrong)?,
                    match o.get("line") {
                        None | Some(Json::Null) => "thin",
                        Some(l) => l.as_str().ok_or_else(wrong)?,
                    },
                    match o.get("color") {
                        None | Some(Json::Null) => None,
                        Some(c) => Some(colour(c.as_str().ok_or_else(wrong)?)?),
                    },
                ),
                _ => (text()?, "thin", None),
            };
            let given = border_line(line).ok_or_else(wrong)?;
            let thick = border_line("thick").unwrap();
            let double = border_line("double").unwrap();
            // `Borders(index)`: 7 left, 8 top, 9 bottom, 10 right, 11 and 12 the lines inside,
            // 5 the diagonal down (＼) and 6 up (／) of each cell.
            let sides: Vec<(&str, (f64, f64))> = match preset {
                "all" => ["7", "8", "9", "10", "11", "12"]
                    .map(|s| (s, given))
                    .to_vec(),
                "outline" => ["7", "8", "9", "10"].map(|s| (s, given)).to_vec(),
                "thick" => ["7", "8", "9", "10"].map(|s| (s, thick)).to_vec(),
                "top" => vec![("8", given)],
                "bottom" => vec![("9", given)],
                "left" => vec![("7", given)],
                "right" => vec![("10", given)],
                "doubleBottom" => vec![("9", double)],
                "thickBottom" => vec![("9", thick)],
                "topBottom" => vec![("8", given), ("9", given)],
                "topThickBottom" => vec![("8", given), ("9", thick)],
                "topDoubleBottom" => vec![("8", given), ("9", double)],
                "diagonalDown" => vec![("5", given)],
                "diagonalUp" => vec![("6", given)],
                "none" => ["5", "6", "7", "8", "9", "10", "11", "12"]
                    .map(|s| (s, (NONE, 0.0)))
                    .to_vec(),
                _ => return Err(wrong()),
            };
            // (Set together: each is of every cell of its side of the range.)
            let mut props: Vec<(&str, &str, Val)> = Vec::new();
            for (side, (linestyle, weight)) in sides {
                props.push((side, "linestyle", Val::Num(linestyle)));
                if linestyle == NONE {
                    continue;
                }
                props.push((side, "weight", Val::Num(weight)));
                props.push((side, "colorindex", Val::Num(-4105.0)));
                if let Some(c) = color {
                    props.push((side, "color", Val::Num(c)));
                }
            }
            let props: Vec<(&str, &str, &Val)> =
                props.iter().map(|(s, w, v)| (*s, *w, v)).collect();
            book.set_borders(si, range, &props)
        }
        _ => Err(ras_i18n::trf!(
            "書式 `{key}` はありません",
            "There is no format `{key}`"
        )),
    }
}

/// A text with a number in it (the last one): what is before it, the number, how many digits
/// it has, and what is after it.
fn numbered(text: &str) -> Option<(&str, i64, usize, &str)> {
    let end = text.rfind(|c: char| c.is_ascii_digit())? + 1;
    let digits = text[..end]
        .chars()
        .rev()
        .take_while(char::is_ascii_digit)
        .count();
    if digits > 15 {
        return None;
    }
    let start = end - digits;
    Some((
        &text[..start],
        text[start..end].parse().ok()?,
        digits,
        &text[end..],
    ))
}

/// How `autofill` continues the cells (`Range.AutoFill`'s `Type`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Fill {
    /// As the fill handle does (`xlFillDefault`): numbers of two cells or more, dates and
    /// numbered texts as series, the others copied.
    Default,
    /// The cells copied again (`xlFillCopy`).
    Copy,
    /// As series (`xlFillSeries`): a number alone goes up by 1 too.
    Series,
}

/// The fill handle: the cells of `from` continued over `to`, which is `from` made longer one way.
pub(crate) fn autofill(
    book: &mut Book,
    si: usize,
    from: RangeRef,
    to: RangeRef,
    mode: Fill,
) -> Result<()> {
    use crate::book::Read;
    if !to.contains_range(&from) || to == from {
        return Err(ras_i18n::tr!(
            "オートフィルの範囲が正しくありません",
            "Invalid autofill range"
        )
        .into());
    }
    let down = to.start.col == from.start.col && to.end.col == from.end.col;
    let across = to.start.row == from.start.row && to.end.row == from.end.row;
    if down == across {
        return Err(ras_i18n::tr!(
            "オートフィルは、上下か左右のどちらかにだけ行えます",
            "Autofill works only up/down or left/right"
        )
        .into());
    }
    limit(to.count())?;
    // Along the fill: `n` lines of the source, the lines of `to` at -before..n+after.
    let (n, before, after) = if down {
        (
            from.height() as i64,
            (from.start.row - to.start.row) as i64,
            (to.end.row - from.end.row) as i64,
        )
    } else {
        (
            from.width() as i64,
            (from.start.col - to.start.col) as i64,
            (to.end.col - from.end.col) as i64,
        )
    };
    let lines: Vec<i64> = (-before..0).rev().chain(n..n + after).collect();
    let cell = |k: i64, j: u32| {
        if down {
            CellRef::new((from.start.row as i64 + k) as u32, from.start.col + j)
        } else {
            CellRef::new(from.start.row + j, (from.start.col as i64 + k) as u32)
        }
    };
    let width = if down { from.width() } else { from.height() };
    let typed = book.get(si, from, Read::Formula)?;
    let values = book.get(si, from, Read::Value)?;
    let source = |k: i64, j: u32| -> (usize, usize) {
        if down {
            (k as usize, j as usize)
        } else {
            (j as usize, k as usize)
        }
    };
    // What each line across the fill continues as: a series of numbers, of numbered texts, or
    // (None) its cells again.
    enum Series {
        Numbers(f64, f64),
        Texts(String, i64, i64, usize, String),
    }
    let mut series: Vec<Option<Series>> = Vec::new();
    for j in 0..width {
        let cells: Vec<(&Val, &Val)> = (0..n)
            .map(|k| {
                let (r, c) = source(k, j);
                (&typed[r][c], &values[r][c])
            })
            .collect();
        let formula = cells
            .iter()
            .any(|(t, _)| matches!(t, Val::Text(s) if s.starts_with('=')));
        let numbers: Option<Vec<f64>> = cells
            .iter()
            .map(|(_, v)| match v {
                Val::Num(x) | Val::Date(x) => Some(*x),
                _ => None,
            })
            .collect();
        let dates = cells.iter().all(|(_, v)| matches!(v, Val::Date(_)));
        let texts: Option<Vec<(&str, i64, usize, &str)>> = cells
            .iter()
            .map(|(_, v)| match v {
                Val::Text(s) => numbered(s),
                _ => None,
            })
            .collect();
        series.push(if formula || mode == Fill::Copy {
            None
        } else if let Some(xs) = numbers {
            if xs.len() >= 2 {
                // The line through the numbers (least squares), as Excel continues them.
                let m = xs.len() as f64;
                let mean_k = (m - 1.0) / 2.0;
                let mean_x = xs.iter().sum::<f64>() / m;
                let (mut num, mut den) = (0.0, 0.0);
                for (k, x) in xs.iter().enumerate() {
                    num += (k as f64 - mean_k) * (x - mean_x);
                    den += (k as f64 - mean_k).powi(2);
                }
                let slope = num / den;
                Some(Series::Numbers(mean_x - slope * mean_k, slope))
            } else if dates || mode == Fill::Series {
                // One date: the days after it (one number as a series: the numbers after it).
                Some(Series::Numbers(xs[0], 1.0))
            } else {
                None
            }
        } else if let Some(ts) = texts {
            let step = if ts.len() >= 2 { ts[1].1 - ts[0].1 } else { 1 };
            let regular = ts
                .windows(2)
                .all(|w| w[0].0 == w[1].0 && w[0].3 == w[1].3 && w[1].1 - w[0].1 == step);
            regular.then(|| {
                Series::Texts(
                    ts[0].0.to_string(),
                    ts[0].1,
                    step,
                    ts[0].2,
                    ts[0].3.to_string(),
                )
            })
        } else {
            None
        });
    }
    for k in lines {
        // The cells of the source again, with their formats; formulas with their references moved.
        let from_k = k.rem_euclid(n);
        let line = RangeRef::new(cell(from_k, 0), cell(from_k, width - 1));
        book.copy(si, line, si, cell(k, 0))?;
        for (j, s) in series.iter().enumerate() {
            let at = RangeRef::cell(cell(k, j as u32));
            match s {
                Some(Series::Numbers(first, step)) => {
                    // (Sums of tenths are not exact: 0.1, 0.2, 0.30000000000000004.)
                    let v = first + step * k as f64;
                    let v = (v * 1e10).round() / 1e10;
                    book.set_values(si, at, &[vec![Val::Num(v)]])?;
                }
                Some(Series::Texts(head, first, step, digits, tail)) => {
                    let v = (first + step * k).abs();
                    let text = format!("{head}{v:0digits$}{tail}");
                    book.set_values(si, at, &[vec![Val::Text(text)]])?;
                }
                None => {}
            }
        }
    }
    Ok(())
}

/// The rows `Op::Sort` of `range` sorts (a single cell stands for the data around it; without
/// the row of headings, guessed when `header` does not tell): None when there is nothing to
/// sort.
fn sorted_rows(
    book: &mut Book,
    si: usize,
    range: RangeRef,
    keys: &[(u32, bool, SortOn)],
    header: Option<bool>,
) -> Result<Option<RangeRef>> {
    let mut rows = around(book, si, range);
    if keys
        .iter()
        .any(|(by, _, _)| !(rows.start.col..=rows.end.col).contains(by))
    {
        return Err(ras_i18n::tr!(
            "並べ替えの列が、並べ替える範囲の外です",
            "The sort column is outside the range to sort"
        )
        .into());
    }
    if header.unwrap_or_else(|| book.guess_header(si, rows)) {
        if rows.height() < 2 {
            return Ok(None);
        }
        rows.start.row += 1;
    }
    Ok(Some(rows))
}

/// The rows `Op::RemoveDuplicates` of `range` takes the duplicates out of (as
/// [`sorted_rows`]), and the columns it compares: None when there is nothing to do.
fn deduped_rows(
    book: &mut Book,
    si: usize,
    range: RangeRef,
    columns: Option<&[u32]>,
    header: Option<bool>,
) -> Result<Option<(RangeRef, Vec<u32>)>> {
    let mut rows = around(book, si, range);
    let columns: Vec<u32> = match columns {
        Some(list) => list.to_vec(),
        None => (rows.start.col..=rows.end.col).collect(),
    };
    if columns
        .iter()
        .any(|c| !(rows.start.col..=rows.end.col).contains(c))
    {
        return Err(ras_i18n::tr!(
            "重複を調べる列が、範囲の外です",
            "A column to check for duplicates is outside the range"
        )
        .into());
    }
    if header.unwrap_or_else(|| book.guess_header(si, rows)) {
        if rows.height() < 2 {
            return Ok(None);
        }
        rows.start.row += 1;
    }
    Ok(Some((rows, columns)))
}

/// A macro as Excel writes it where an object or a control runs it: one of the workbook
/// (`Module1.run`) as `[0]!Module1.run`; one named with its workbook as it is.
pub(super) fn macro_value(name: &str) -> String {
    if name.contains('!') {
        name.to_string()
    } else {
        format!("[0]!{name}")
    }
}

/// The range `Op::Filter` puts the filter on (a single cell stands for the data around it).
fn filter_range(book: &mut Book, si: usize, range: Option<RangeRef>) -> Option<RangeRef> {
    range.map(|r| {
        if r.is_single() {
            book.current_region(si, r.start)
        } else {
            r
        }
    })
}

/// Makes one edit in the stand-in. `written`: the cells it wrote to; `moved`: the cells it
/// moved, for an insertion or a deletion.
fn run(
    book: &mut Book,
    op: &Op,
    written: &mut Vec<(usize, RangeRef)>,
    moved: &mut Option<(usize, Edit)>,
) -> Result<()> {
    match op {
        Op::Set { sheet, range, text } => {
            let si = sheet_index(book, sheet)?;
            limit(range.count())?;
            if text.is_empty() {
                book.clear(si, *range, false)?;
            } else {
                book.set_formulas(si, *range, &[vec![Val::Text(text.clone())]], true)?;
            }
            // What is typed is plain text (unless runs follow).
            book.clear_rich(si, *range);
            written.push((si, *range));
        }
        Op::Rich {
            sheet,
            range,
            runs,
        } => {
            let si = sheet_index(book, sheet)?;
            limit(range.count())?;
            book.set_rich(si, *range, runs)?;
            written.push((si, *range));
        }
        Op::Values { sheet, at, rows } => {
            let si = sheet_index(book, sheet)?;
            let width = rows.iter().map(Vec::len).max().unwrap_or(0);
            if width == 0 {
                return Ok(());
            }
            let range = sized(*at, rows.len() as u32, width as u32)?;
            limit(range.count())?;
            let rows: Vec<Vec<Val>> = rows
                .iter()
                .map(|row| {
                    (0..width)
                        .map(|i| Val::Text(row.get(i).cloned().unwrap_or_default()))
                        .collect()
                })
                .collect();
            // Each text as it is: a formula keeps the references it was written with.
            for (r, row) in rows.iter().enumerate() {
                for (c, v) in row.iter().enumerate() {
                    let at = CellRef::new(at.row + r as u32, at.col + c as u32);
                    book.set_formulas(si, RangeRef::cell(at), &[vec![v.clone()]], true)?;
                }
            }
            book.clear_rich(si, range);
            written.push((si, range));
        }
        Op::Clear { sheet, range } => {
            let si = sheet_index(book, sheet)?;
            book.clear(si, *range, false)?;
            written.push((si, *range));
        }
        Op::Insert {
            sheet,
            range,
            right,
        } => {
            let si = sheet_index(book, sheet)?;
            book.insert_cells(si, *range, *right, false)?;
            *moved = Some((si, edit_of(*range, *right, true)));
        }
        Op::Delete { sheet, range, left } => {
            let si = sheet_index(book, sheet)?;
            book.delete_cells(si, *range, *left)?;
            *moved = Some((si, edit_of(*range, *left, false)));
        }
        Op::Copy {
            sheet,
            from_sheet,
            from,
            to,
        } => {
            let (fi, ti) = (sheet_index(book, from_sheet)?, sheet_index(book, sheet)?);
            let target = copy(book, fi, *from, ti, *to)?;
            written.push((ti, target));
        }
        Op::PasteSpecial {
            sheet,
            from_sheet,
            from,
            to,
            paste: p,
        } => {
            let (fi, ti) = (sheet_index(book, from_sheet)?, sheet_index(book, sheet)?);
            let target = paste(book, fi, *from, ti, *to, p)?;
            written.push((ti, target));
        }
        Op::Move {
            sheet,
            from_sheet,
            from,
            to,
        } => {
            let (fi, ti) = (sheet_index(book, from_sheet)?, sheet_index(book, sheet)?);
            let target = sized(*to, from.height(), from.width())?;
            book.move_cells(fi, *from, ti, *to)?;
            written.push((fi, *from));
            written.push((ti, target));
        }
        Op::Format { sheet, range, set } => {
            let si = sheet_index(book, sheet)?;
            for (key, value) in set {
                format(book, si, *range, key, value)?;
            }
        }
        Op::ClearFormats { sheet, range } => {
            let si = sheet_index(book, sheet)?;
            book.clear_formats(si, *range)?;
        }
        Op::Size {
            sheet,
            range,
            columns,
            px,
        } => {
            let si = sheet_index(book, sheet)?;
            let (lo, hi) = if *columns {
                (range.start.col, range.end.col)
            } else {
                (range.start.row, range.end.row)
            };
            // As Excel: 0 hides the lines, a size shows hidden ones again.
            book.set_hidden(si, *columns, lo, hi, *px <= 0.0)?;
            if *px <= 0.0 {
                return Ok(());
            }
            if *columns {
                let chars = book.metrics().column_width_of_px(*px);
                book.set_format(si, *range, "columnwidth", &Val::Num(chars))?;
            } else {
                book.set_format(si, *range, "rowheight", &Val::Num(px * 0.75))?;
            }
        }
        Op::Fit { sheet, rows } => {
            let si = sheet_index(book, sheet)?;
            for (r, px) in rows {
                book.fit_row(si, *r, px * 0.75)?;
            }
        }
        Op::AutoFit {
            sheet,
            range,
            columns,
        } => {
            let si = sheet_index(book, sheet)?;
            book.auto_fit(si, *range, *columns)?;
        }
        Op::Hide {
            sheet,
            range,
            columns,
            hidden,
        } => {
            let si = sheet_index(book, sheet)?;
            let (lo, hi) = if *columns {
                (range.start.col, range.end.col)
            } else {
                (range.start.row, range.end.row)
            };
            book.set_hidden(si, *columns, lo, hi, *hidden)?;
        }
        Op::Merge {
            sheet,
            range,
            across,
            on,
        } => {
            let si = sheet_index(book, sheet)?;
            if !*on {
                book.set_format(si, *range, "mergecells", &Val::Bool(false))?;
                return Ok(());
            }
            limit(range.count())?;
            // A merged cell keeps what its first cell holds, as in Excel.
            let areas: Vec<RangeRef> = if *across {
                (range.start.row..=range.end.row)
                    .map(|r| {
                        RangeRef::new(
                            CellRef::new(r, range.start.col),
                            CellRef::new(r, range.end.col),
                        )
                    })
                    .collect()
            } else {
                vec![*range]
            };
            for area in areas {
                if area.width() > 1 {
                    let rest = RangeRef::new(
                        CellRef::new(area.start.row, area.start.col + 1),
                        CellRef::new(area.start.row, area.end.col),
                    );
                    book.clear(si, rest, false)?;
                }
                if area.height() > 1 {
                    let rest =
                        RangeRef::new(CellRef::new(area.start.row + 1, area.start.col), area.end);
                    book.clear(si, rest, false)?;
                }
            }
            book.merge_cells(si, *range, *across)?;
            written.push((si, *range));
        }
        Op::Sort {
            sheet,
            range,
            keys,
            header,
        } => {
            let si = sheet_index(book, sheet)?;
            let Some(rows) = sorted_rows(book, si, *range, keys, *header)? else {
                return Ok(());
            };
            let keys: Vec<SortKey> = keys
                .iter()
                .map(|(index, descending, on)| SortKey {
                    index: *index,
                    descending: *descending,
                    on: on.clone(),
                })
                .collect();
            book.sort(si, rows, &keys, false, false)?;
            written.push((si, rows));
        }
        Op::Filter { sheet, range } => {
            let si = sheet_index(book, sheet)?;
            let range = filter_range(book, si, *range);
            book.set_auto_filter(si, range)?;
        }
        Op::FilterBy {
            sheet,
            column,
            show,
            table: Some(name),
        } => {
            let si = sheet_index(book, sheet)?;
            let Some((_, range, _)) = book
                .table_filters(si)
                .into_iter()
                .find(|(n, _, _)| n.eq_ignore_ascii_case(name))
            else {
                return Err(ras_i18n::trf!("フィルターのあるテーブル `{name}` はありません", "No table `{name}` with a filter"));
            };
            let Some(offset) = column
                .checked_sub(range.start.col)
                .filter(|o| *o < range.width())
            else {
                return Err(ras_i18n::tr!("フィルターの範囲の外の列です", "The column is outside the range of the filter").into());
            };
            book.set_table_filter(si, name, offset, show.clone())?;
        }
        Op::FilterBy {
            sheet,
            column,
            show,
            table: None,
        } => {
            let si = sheet_index(book, sheet)?;
            let Some((range, _)) = book.auto_filter(si) else {
                return Err(ras_i18n::tr!("オートフィルターが設定されていません。", "No AutoFilter is set.").into());
            };
            let Some(offset) = column
                .checked_sub(range.start.col)
                .filter(|o| *o < range.width())
            else {
                return Err(ras_i18n::tr!("フィルターの範囲の外の列です", "The column is outside the range of the filter").into());
            };
            book.set_filter(si, offset, show.clone())?;
        }
        Op::Autofill { sheet, from, to } => {
            let si = sheet_index(book, sheet)?;
            autofill(book, si, *from, *to, Fill::Default)?;
            written.push((si, *to));
        }
        // (Made on the file by `apply`: it changes no cell.)
        Op::Macro { .. }
        | Op::Freeze { .. }
        | Op::Split { .. }
        | Op::ExternalLink { .. }
        | Op::Link { .. }
        | Op::Note { .. }
        | Op::Table { .. }
        | Op::TableResize { .. }
        | Op::Shape { .. }
        | Op::Picture { .. }
        | Op::Object { .. }
        | Op::Duplicate { .. }
        | Op::Control { .. }
        | Op::ActiveX { .. }
        | Op::Sheet { .. }
        | Op::TabColor { .. }
        | Op::SheetVisible { .. }
        | Op::MoveSheet { .. }
        | Op::Protect { .. }
        | Op::Conditional { .. }
        | Op::ConditionalRules { .. }
        | Op::Name { .. }
        | Op::Validation { .. }
        | Op::View { .. }
        | Op::PrintArea { .. }
        | Op::PageSetup { .. }
        | Op::Comment { .. }
        | Op::ProtectWorkbook { .. }
        | Op::PageBreak { .. }
        | Op::Outline {
            change: OutlineChange::Summary { .. },
            ..
        }
        | Op::Chart { .. }
        // (Checked by `apply_group`, which reads the rules of the file.)
        | Op::Validate { .. } => {}
        Op::TextToColumns {
            sheet,
            range,
            to,
            how,
        } => {
            let si = sheet_index(book, sheet)?;
            if let Some(cells) = book.text_to_columns(si, *range, *to, how)? {
                limit(cells.count())?;
                written.push((si, cells));
            }
        }
        Op::Group {
            sheet,
            range,
            columns,
            on,
        } => {
            let si = sheet_index(book, sheet)?;
            let (lo, hi) = if *columns {
                (range.start.col, range.end.col)
            } else {
                (range.start.row, range.end.row)
            };
            book.group_lines(si, *columns, lo, hi, *on)?;
        }
        Op::Outline { sheet, change } => {
            let si = sheet_index(book, sheet)?;
            match change {
                OutlineChange::Detail { at, columns, show } => {
                    book.set_show_detail(si, *columns, *at, *show)?
                }
                OutlineChange::Levels { rows, cols } => {
                    book.show_levels(si, rows.unwrap_or(0), cols.unwrap_or(0))?
                }
                OutlineChange::Level {
                    range,
                    columns,
                    level,
                } => {
                    let (lo, hi) = if *columns {
                        (range.start.col, range.end.col)
                    } else {
                        (range.start.row, range.end.row)
                    };
                    book.set_outline_level(si, *columns, lo, hi, *level)?
                }
                OutlineChange::Clear { range } => book.clear_outline(si, *range)?,
                OutlineChange::Summary { .. } => {}
            }
        }
        Op::StandardWidth { sheet, width } => {
            let si = sheet_index(book, sheet)?;
            book.set_standard_width(si, *width)?;
        }
        Op::RemoveDuplicates {
            sheet,
            range,
            columns,
            header,
        } => {
            let si = sheet_index(book, sheet)?;
            let Some((rows, columns)) = deduped_rows(book, si, *range, columns.as_deref(), *header)?
            else {
                return Ok(());
            };
            book.remove_duplicates(si, rows, &columns)?;
            written.push((si, rows));
        }
        Op::AdvancedFilter {
            sheet,
            list,
            criteria,
            copy_to,
            unique,
        } => {
            let si = sheet_index(book, sheet)?;
            let list = advanced_list_of(book, si, *list);
            let on = |book: &Book, x: &Option<(String, RangeRef)>| -> Result<Option<(usize, RangeRef)>> {
                Ok(match x {
                    Some((s, r)) => Some((sheet_index(book, s)?, *r)),
                    None => None,
                })
            };
            let criteria = on(book, criteria)?;
            let copy_to = on(book, copy_to)?;
            book.advanced_filter(si, list, criteria, copy_to, *unique)?;
            if let Some((ti, to)) = copy_to {
                let end = CellRef::new(
                    (to.start.row + list.height()).min(MAX_ROWS - 1),
                    (to.start.col + list.width()).min(MAX_COLS - 1),
                );
                written.push((ti, RangeRef::new(to.start, end)));
            }
        }
        Op::ShowAll { sheet } => {
            let si = sheet_index(book, sheet)?;
            // (An advanced filter's rows: shown by the `hide` after this, from the file.)
            if let Some((_, columns)) = book.auto_filter(si) {
                for c in columns {
                    book.set_filter(si, c, None)?;
                }
            }
        }
        Op::Fill {
            sheet,
            range,
            right,
        } => {
            let si = sheet_index(book, sheet)?;
            let (first, rest) = if *right {
                if range.width() < 2 {
                    return Ok(());
                }
                (
                    RangeRef::new(range.start, CellRef::new(range.end.row, range.start.col)),
                    RangeRef::new(
                        CellRef::new(range.start.row, range.start.col + 1),
                        range.end,
                    ),
                )
            } else {
                if range.height() < 2 {
                    return Ok(());
                }
                (
                    RangeRef::new(range.start, CellRef::new(range.start.row, range.end.col)),
                    RangeRef::new(
                        CellRef::new(range.start.row + 1, range.start.col),
                        range.end,
                    ),
                )
            };
            let target = copy(book, si, first, si, rest)?;
            written.push((si, target));
        }
    }
    Ok(())
}

/// The file with the edits `ops` made, and whether a column or row changed its size (or a sheet
/// was added or removed): only then may the objects of the drawings have to be placed again.
/// The file with edits of the cells made (then the objects that do not size or move with the
/// cells where they were).
fn cells(bytes: &[u8], ops: &[Op]) -> Result<Vec<u8>> {
    let (out, resized) = match with_cell_styles(bytes, ops)? {
        Some((styled, group)) => {
            // (A cell style changed: what other sheets show may differ.)
            GROUPS.with(|g| g.set(g.get() + 1));
            apply_group(&styled, &group)?
        }
        None => apply_group(bytes, ops)?,
    };
    // Only where a column or row changed its size or place do the objects move.
    let out = if resized {
        drawing::keep_placed(bytes, out)?
    } else {
        out
    };
    // (The workbook kept for the edit after is that of this file.)
    CHAIN.with(|c| {
        if let Some(c) = c.borrow_mut().as_mut() {
            c.bytes.clone_from(&out);
        }
    });
    Ok(out)
}

/// The list of an advanced filter: a single cell stands for the data around it; it ends with
/// the cells used.
pub(super) fn advanced_list_of(book: &mut Book, si: usize, list: RangeRef) -> RangeRef {
    let list = if list.is_single() {
        book.current_region(si, list.start)
    } else {
        list
    };
    let used = book.used_range(si).unwrap_or(list);
    RangeRef::new(
        list.start,
        CellRef::new(
            list.end.row.min(used.end.row.max(list.start.row)),
            list.end.col.min(used.end.col.max(list.start.col)),
        ),
    )
}

fn apply_group(bytes: &[u8], ops: &[Op]) -> Result<(Vec<u8>, bool)> {
    let mut styles = Styles::default();
    // The workbook as it was read, saved the way the edited one is: what differs between the
    // two is the edit, and nothing else of the file is written again.
    // (One reading: the snapshot of the workbook as read is taken before it is edited.)
    let read = READ
        .with(|r| r.borrow_mut().take())
        .filter(|(b, _)| b.as_slice() == bytes);
    // (Or the workbook the edit before left, whose file this is.)
    let chained = match read {
        Some(_) => None,
        None => CHAIN
            .with(|c| c.borrow_mut().take())
            .filter(|c| c.bytes.as_slice() == bytes),
    };
    let (mut book, before) = match (read, chained) {
        (_, Some(c)) => {
            styles = c.styles;
            (c.book, c.snapshot)
        }
        (
            Some((
                _,
                Kept {
                    book,
                    snapshot: Some((before, kept_styles)),
                    ..
                },
            )),
            None,
        ) => {
            styles = kept_styles;
            (book, before)
        }
        (Some((_, Kept { mut book, .. })), None) => {
            let before = book.snapshot(&mut styles, &[]);
            (book, before)
        }
        (None, None) => {
            let mut book = Book::open_bytes(bytes)?;
            let before = book.snapshot(&mut styles, &[]);
            (book, before)
        }
    };
    let sizes_before: Vec<_> = (0..book.sheet_count()).map(|si| book.sizes(si)).collect();
    let (mut written, mut moved) = (Vec::new(), None);
    // (The input rules of the file, as read.)
    let rules = ops
        .iter()
        .any(|op| matches!(op, Op::Validate { .. }))
        .then(|| crate::book::rules::validations_by_sheet(book.workbook()))
        .unwrap_or_default();
    for op in ops {
        if let Op::Validate { sheet, range } = op {
            let si = sheet_index(&book, sheet)?;
            let name = book.sheet_name(si).unwrap_or_default().to_string();
            if let Some(list) = rules.get(&name) {
                if let Some(message) = book.refused(si, list, *range) {
                    return Err(message);
                }
            }
            continue;
        }
        run(&mut book, op, &mut written, &mut moved)?;
    }
    let after = book.snapshot(&mut styles, &written);
    GROUPS.with(|g| g.set(g.get() + 1));
    if KEEP_VERIFIED.with(|k| k.get()) {
        let same = before.names == after.names && before.sheets.len() == after.sheets.len();
        let list = before
            .sheets
            .iter()
            .zip(&after.sheets)
            .filter(|(a, b)| same && a == b)
            .map(|(a, _)| a.name.clone())
            .collect();
        UNCHANGED.with(|u| *u.borrow_mut() = Some(list));
        let changed = same.then(|| changed_cells(&before, &after)).flatten();
        CHANGED.with(|c| *c.borrow_mut() = changed);
    }
    let resized = sizes_before.len() != book.sheet_count()
        || (0..book.sheet_count()).any(|si| sizes_before[si] != book.sizes(si));
    let plain = styles.plain();
    let out = write(
        bytes,
        &before,
        &after,
        &styles,
        plain,
        moved.as_ref().map(|(si, e)| (*si, e)),
    )?;
    // (Followed by another insertion or deletion: made on this workbook, and the file of the
    // last one is read back.)
    if FOLLOWED.with(|f| f.get()) {
        CHAIN.with(|c| {
            *c.borrow_mut() = Some(Chain {
                bytes: out.clone(),
                book,
                snapshot: after,
                styles,
            })
        });
        return Ok((out, resized));
    }
    verify(&out, &after)?;
    if KEEP_VERIFIED.with(|k| k.get()) {
        release_later(book);
    }
    Ok((out, resized))
}

/// The most cells [`changed_cells`] lists.
const CHANGED_MOST: usize = crate::view::PATCH_MOST;

/// What differs between two snapshots of a workbook with the same sheets: the cells that are
/// others, and the sheets (`sized`) whose rows, columns, merged cells or filter are. None when
/// more than [`CHANGED_MOST`] cells differ.
fn changed_cells(before: &Snapshot, after: &Snapshot) -> Option<Changes> {
    let mut out = Changes::default();
    for (si, (a, b)) in before.sheets.iter().zip(&after.sheets).enumerate() {
        if a == b {
            continue;
        }
        let from = out.cells.len();
        for (at, state) in &b.cells {
            if a.cells.get(at) != Some(state) {
                out.cells.push((si, RangeRef::new(*at, *at)));
            }
        }
        for at in a.cells.keys() {
            if !b.cells.contains_key(at) {
                out.cells.push((si, RangeRef::new(*at, *at)));
            }
        }
        if out.cells.len() > CHANGED_MOST {
            return None;
        }
        // (In the order of the cells: the maps give them in any.)
        out.cells[from..].sort_by_key(|(_, r)| (r.start.row, r.start.col));
        let lines = a.merges != b.merges
            || a.cols != b.cols
            || a.rows != b.rows
            || a.default_width != b.default_width
            || a.default_height != b.default_height
            || a.filter != b.filter;
        if lines {
            out.sized.push(si);
        }
    }
    Some(out)
}

/// The file with the formulas that use the name `old` (of the sheet `scope`) made to use `new`.
fn rename_name_uses(bytes: &[u8], old: &str, new: &str, scope: Option<&str>) -> Result<Vec<u8>> {
    let mut styles = Styles::default();
    let before = Book::open_bytes(bytes)?.snapshot(&mut styles, &[]);
    let mut book = Book::open_bytes(bytes)?;
    let si = match scope {
        Some(s) => Some(sheet_index(&book, s)?),
        None => None,
    };
    book.rename_name_uses(old, new, si);
    let after = book.snapshot(&mut styles, &[]);
    let plain = styles.plain();
    let out = write(bytes, &before, &after, &styles, plain, None)?;
    verify(&out, &after)?;
    Ok(out)
}

/// The file with a link to another workbook broken, changed or brought up to date: the cells
/// whose formulas use it written again, and the file's links as the workbook has them after.
fn external_link(
    bytes: &[u8],
    action: LinkAction,
    link: &str,
    to: &str,
    folder: Option<&str>,
) -> Result<Vec<u8>> {
    let mut styles = Styles::default();
    let before = Book::open_bytes(bytes)?.snapshot(&mut styles, &[]);
    let mut book = Book::open_bytes(bytes)?;
    if let Some(dir) = folder {
        book.set_folder(dir);
    }
    match action {
        LinkAction::Break => book.break_link(link)?,
        LinkAction::Change => book.change_link(link, to)?,
        LinkAction::Update => book.update_link(Some(link))?,
    }
    let after = book.snapshot(&mut styles, &[]);
    let plain = styles.plain();
    let out = write(bytes, &before, &after, &styles, plain, None)?;
    verify(&out, &after)?;
    book.write_links(&out)
}

/// The file with every formula calculated again (`CalculateFull`), the values written.
fn calculated(bytes: &[u8]) -> Result<Vec<u8>> {
    let mut styles = Styles::default();
    let before = Book::open_bytes(bytes)?.snapshot(&mut styles, &[]);
    let mut book = Book::open_bytes(bytes)?;
    book.calculate();
    let after = book.snapshot(&mut styles, &[]);
    let plain = styles.plain();
    let out = write(bytes, &before, &after, &styles, plain, None)?;
    verify(&out, &after)?;
    Ok(out)
}

/// Reads the new file back: its cells are those of the edited workbook, or nothing is written.
fn verify(bytes: &[u8], want: &Snapshot) -> Result<()> {
    let mut styles = Styles::default();
    // (With the values the file has: only the cells without a formula are compared, and the
    // workbook read is then that of the file as a page draws it, kept for it.)
    let mut book = Book::open_bytes_as(bytes, false).map_err(|e| {
        ras_i18n::trf!(
            "書き換えたブックを読み戻せませんでした（{e}）。ファイルは変更していません",
            "Could not read back the rewritten workbook ({e}). The file was not changed"
        )
    })?;
    let got = book.snapshot(&mut styles, &[]);
    let blank = CellState {
        formula: None,
        value: Raw::Empty,
        style: 0,
    };
    let mut wrong = Vec::new();
    for (si, sheet) in want.sheets.iter().enumerate() {
        let other = got.sheets.get(si);
        let keys: HashSet<&CellRef> = sheet
            .cells
            .keys()
            .chain(other.iter().flat_map(|o| o.cells.keys()))
            .collect();
        for at in keys {
            let a = sheet.cells.get(at).unwrap_or(&blank);
            let b = other.and_then(|o| o.cells.get(at)).unwrap_or(&blank);
            // A formula is worked out again when the file is read: only that it is one.
            let same = match (&a.formula, &b.formula) {
                (Some(_), Some(_)) => true,
                (None, None) => a.value == b.value,
                _ => false,
            };
            if !same {
                wrong.push(format!("{}!{}", sheet.name, at.a1()));
            }
        }
    }
    if wrong.is_empty() {
        if KEEP_VERIFIED.with(|k| k.get()) {
            let unchanged = UNCHANGED.with(|u| u.borrow_mut().take());
            let changed = CHANGED.with(|c| c.borrow_mut().take());
            let kept = Kept {
                book,
                unchanged,
                changed,
                snapshot: Some((got, styles)),
            };
            VERIFIED.with(|v| *v.borrow_mut() = Some((bytes.to_vec(), kept)));
        }
        return Ok(());
    }
    wrong.sort();
    wrong.truncate(5);
    Err(ras_i18n::trf!(
        "書き換えたブックのセルが編集の結果と一致しませんでした（{}）。ファイルは変更していません",
        "The cells of the rewritten workbook did not match the result of the edits ({}). The file was not changed",
        wrong.join(", ")
    ))
}

// ---------------------------------------------------------------------------- the package

/// The parts of the file: the package of `ras-ovba`, with its errors as messages.
pub(crate) struct Pack<'a>(Package<&'a [u8]>);

impl<'a> Pack<'a> {
    fn open(bytes: &'a [u8]) -> Result<Pack<'a>> {
        Package::open(bytes).map(Pack).map_err(|e| {
            ras_i18n::trf!(
                "ブックを開けません（{e}）",
                "Cannot open the workbook ({e})"
            )
        })
    }

    /// The entry of a part (part names do not differ by case).
    pub(crate) fn find(&self, part: &str) -> Option<String> {
        self.0.find(part).map(str::to_string)
    }

    pub(crate) fn names(&self) -> &[String] {
        self.0.names()
    }

    /// A part as text. An error when it is not UTF-8 (its positions could not be kept).
    pub(crate) fn text(&mut self, part: &str) -> Result<Option<String>> {
        let Some(data) = self.bytes(part)? else {
            return Ok(None);
        };
        String::from_utf8(data).map(Some).map_err(|_| {
            let name = self.find(part).unwrap_or_else(|| part.to_string());
            ras_i18n::trf!(
                "{name} は UTF-8 ではないため、書き換えられません",
                "{name} is not UTF-8, so it cannot be rewritten"
            )
        })
    }

    /// A part's bytes.
    pub(crate) fn bytes(&mut self, part: &str) -> Result<Option<Vec<u8>>> {
        self.0.read(part).map_err(|e| {
            let name = self.find(part).unwrap_or_else(|| part.to_string());
            format!("{name}: {e}")
        })
    }

    /// The relationships of a part to parts of the file: (id, type, the part it points to).
    pub(crate) fn rels(&mut self, part: &str) -> Result<Vec<(String, String, String)>> {
        let Some(doc) = self.text(&package::rels_part_for(part))? else {
            return Ok(Vec::new());
        };
        Ok(package::relationships(&doc)
            .into_iter()
            .filter(|r| !r.external && !r.id.is_empty())
            .map(|r| (r.id, r.rel_type, package::resolve_target(part, &r.target)))
            .collect())
    }

    /// The file with the parts of `replace` given new contents (those the file does not have
    /// added after the others) and those of `remove` left out; the others are copied as they
    /// are stored.
    fn rewrite(
        &mut self,
        replace: &BTreeMap<String, Vec<u8>>,
        remove: &HashSet<String>,
    ) -> Result<Vec<u8>> {
        let add: Vec<(String, Vec<u8>)> = replace
            .iter()
            .filter(|(name, _)| !self.0.names().contains(name))
            .map(|(name, data)| (name.clone(), data.clone()))
            .collect();
        self.0.rewrite(replace, remove, &add).map_err(|e| {
            ras_i18n::trf!(
                "ブックを書き出せません（{e}）",
                "Cannot write the workbook ({e})"
            )
        })
    }
}

const WORKBOOK: &str = "xl/workbook.xml";

thread_local! {
    /// The sheets what reads the sheets of a file for the page reads ([`with_sheets_read`]).
    static SHEETS_READ: std::cell::RefCell<Option<HashSet<String>>> = const { std::cell::RefCell::new(None) };
}

/// `f`, with what reads the sheets of a file (the rules, the protections, ... of the page)
/// reading only the sheets `names` (the others as if they had none).
pub(crate) fn with_sheets_read<T>(names: HashSet<String>, f: impl FnOnce() -> T) -> T {
    let was = SHEETS_READ.with(|s| s.replace(Some(names)));
    let out = f();
    SHEETS_READ.with(|s| *s.borrow_mut() = was);
    out
}

/// The parts of the sheets, by the names on their tabs.
fn sheet_parts(pack: &mut Pack, workbook: &str) -> Result<HashMap<String, String>> {
    let rels = pack.rels(WORKBOOK)?;
    let mut out = HashMap::new();
    for tag in scan::tags(workbook, 0).filter(|t| !t.is_close() && t.local() == "sheet") {
        let span = tag.start..tag.end;
        let (Some(name), Some(id)) = (
            scan::attr(workbook, span.clone(), "name"),
            scan::attr(workbook, span, "id"),
        ) else {
            continue;
        };
        if !SHEETS_READ.with(|s| s.borrow().as_ref().is_none_or(|s| s.contains(&name))) {
            continue;
        }
        if let Some((_, _, part)) = rels.iter().find(|r| r.0 == id) {
            out.insert(name, part.clone());
        }
    }
    Ok(out)
}

// ---------------------------------------------------------------------------- the cells of a sheet

/// A cell of the file.
struct SrcCell {
    at: CellRef,
    /// Its format (the index of its `xf`).
    s: u32,
    span: Range<usize>,
    open: Range<usize>,
    /// Its formula is shared with other cells: it is written out on its own when the sheet is.
    shared: bool,
    /// `cm`: the cell metadata of a dynamic-array formula.
    cm: Option<String>,
}

struct SrcRow {
    r: u32,
    open: Range<usize>,
    cells: Vec<SrcCell>,
}

#[derive(Default)]
struct SheetData {
    /// The namespace prefix of the sheet's elements (`x:`), usually none.
    prefix: String,
    rows: Vec<SrcRow>,
    /// The part has no cells that can be read (a chart sheet): it is left as it is.
    unread: bool,
}

fn read_sheet_data(doc: &str) -> Option<SheetData> {
    let mut tags = scan::tags(doc, 0);
    let head = tags.by_ref().find(|t| t.local() == "sheetData")?;
    let mut data = SheetData {
        prefix: scan::prefix(head.name).to_string(),
        ..Default::default()
    };
    if head.is_empty() {
        return Some(data);
    }
    let (mut next_row, mut next_col) = (0u32, 0u32);
    while let Some(tag) = tags.next() {
        if tag.is_close() {
            if tag.local() == "sheetData" {
                return Some(data);
            }
            continue;
        }
        let span = tag.start..tag.end;
        match tag.local() {
            "row" => {
                let r = scan::attr(doc, span.clone(), "r")
                    .and_then(|r| r.parse::<u32>().ok())
                    .filter(|r| *r > 0)
                    .map_or(next_row, |r| r - 1);
                next_row = r + 1;
                next_col = 0;
                data.rows.push(SrcRow {
                    r,
                    open: span,
                    cells: Vec::new(),
                });
            }
            "c" => {
                let row = data.rows.last_mut()?;
                let at = scan::attr(doc, span.clone(), "r")
                    .and_then(|r| CellRef::parse(&r))
                    .unwrap_or(CellRef::new(row.r, next_col));
                next_col = at.col + 1;
                let mut cell = SrcCell {
                    at,
                    s: scan::attr(doc, span.clone(), "s")
                        .and_then(|s| s.parse().ok())
                        .unwrap_or(0),
                    span: span.clone(),
                    open: span.clone(),
                    shared: false,
                    cm: scan::attr(doc, span, "cm"),
                };
                if tag.is_open() {
                    // To its end tag; what it holds does not nest cells.
                    loop {
                        let inner = tags.next()?;
                        if inner.is_close() && inner.name == tag.name {
                            cell.span.end = inner.end;
                            break;
                        }
                        if !inner.is_close()
                            && inner.local() == "f"
                            && scan::attr(doc, inner.start..inner.end, "t").as_deref()
                                == Some("shared")
                        {
                            cell.shared = true;
                        }
                    }
                }
                row.cells.push(cell);
            }
            _ => {}
        }
    }
    None
}

/// Where an insertion or a deletion puts a cell (None: it is deleted).
pub(crate) fn map_cell(p: CellRef, edit: &Edit) -> Option<CellRef> {
    let along = |v: u32, at: u32, count: u32, insert: bool| -> Option<u32> {
        if insert {
            Some(if v >= at { v + count } else { v })
        } else if v >= at + count {
            Some(v - count)
        } else if v >= at {
            None
        } else {
            Some(v)
        }
    };
    match edit {
        Edit::Insert { axis, at, count } | Edit::Delete { axis, at, count } => {
            let insert = matches!(edit, Edit::Insert { .. });
            match axis {
                Axis::Rows => along(p.row, *at, *count, insert).map(|r| CellRef::new(r, p.col)),
                Axis::Cols => along(p.col, *at, *count, insert).map(|c| CellRef::new(p.row, c)),
            }
        }
        Edit::InsertCells { axis, range } | Edit::DeleteCells { axis, range } => {
            let insert = matches!(edit, Edit::InsertCells { .. });
            match axis {
                Axis::Rows if (range.start.col..=range.end.col).contains(&p.col) => {
                    along(p.row, range.start.row, range.height(), insert)
                        .map(|r| CellRef::new(r, p.col))
                }
                Axis::Cols if (range.start.row..=range.end.row).contains(&p.row) => {
                    along(p.col, range.start.col, range.width(), insert)
                        .map(|c| CellRef::new(p.row, c))
                }
                _ => Some(p),
            }
        }
        _ => Some(p),
    }
    .filter(|q| q.row < MAX_ROWS && q.col < MAX_COLS)
}

/// The attributes of a start tag without those named, as they are written.
fn attrs_without(doc: &str, tag: Range<usize>, without: &[&str]) -> String {
    let mut out = String::new();
    for (name, value) in scan::attrs(doc, tag) {
        if !without.contains(&name) {
            out.push_str(&format!(" {name}=\"{}\"", &doc[value]));
        }
    }
    out
}

/// The attributes of a tag as they are written (` a="1" b="2"`), to change some of them.
pub(crate) struct Attrs(Vec<(String, String)>);

impl Attrs {
    pub(crate) fn parse(text: &str) -> Attrs {
        let tag = format!("<x{text}>");
        Attrs(
            scan::attrs(&tag, 0..tag.len())
                .into_iter()
                .map(|(name, value)| (name.to_string(), tag[value].to_string()))
                .collect(),
        )
    }

    /// Sets an attribute to `value` (as it is written: escaped).
    pub(crate) fn set(&mut self, name: &str, value: &str) {
        match self.0.iter_mut().find(|(n, _)| n == name) {
            Some((_, v)) => *v = value.to_string(),
            None => self.0.push((name.to_string(), value.to_string())),
        }
    }

    pub(crate) fn remove(&mut self, name: &str) {
        self.0.retain(|(n, _)| n != name);
    }

    pub(crate) fn text(&self) -> String {
        self.0
            .iter()
            .map(|(n, v)| format!(" {n}=\"{v}\""))
            .collect()
    }
}

pub(crate) fn number(n: f64) -> String {
    let s = format!("{n}");
    if s.len() > 24 { format!("{n:e}") } else { s }
}

/// A cell written anew.
fn cell_xml(p: &str, at: CellRef, s: u32, state: &CellState, cm: Option<&str>) -> String {
    let mut open = format!("<{p}c r=\"{}\"", at.a1());
    if s != 0 {
        open.push_str(&format!(" s=\"{s}\""));
    }
    let mut body = String::new();
    if let Some(f) = &state.formula {
        if f.area.is_some() || f.dynamic {
            let area = f.area.clone().unwrap_or_else(|| at.a1());
            body.push_str(&format!(
                "<{p}f t=\"array\" ref=\"{}\">{}</{p}f>",
                scan::escape(&area),
                scan::escape(&f.text)
            ));
            if let (true, Some(cm)) = (f.dynamic, cm) {
                open.push_str(&format!(" cm=\"{}\"", scan::escape(cm)));
            }
        } else {
            body.push_str(&format!("<{p}f>{}</{p}f>", scan::escape(&f.text)));
        }
    }
    let value = |v: &str| format!("<{p}v>{v}</{p}v>");
    match &state.value {
        Raw::Empty => {}
        Raw::Num(n) => body.push_str(&value(&number(*n))),
        Raw::Bool(b) => {
            open.push_str(" t=\"b\"");
            body.push_str(&value(if *b { "1" } else { "0" }));
        }
        Raw::Err(e) => {
            open.push_str(" t=\"e\"");
            body.push_str(&value(&scan::escape(e)));
        }
        Raw::Text(t) if state.formula.is_some() => {
            open.push_str(" t=\"str\"");
            body.push_str(&format!(
                "<{p}v xml:space=\"preserve\">{}</{p}v>",
                scan::escape(t)
            ));
        }
        Raw::Rich(runs) => {
            open.push_str(" t=\"inlineStr\"");
            body.push_str(&format!("<{p}is>{}</{p}is>", runs_xml(p, runs)));
        }
        Raw::Text(t) => {
            open.push_str(" t=\"inlineStr\"");
            body.push_str(&format!(
                "<{p}is><{p}t xml:space=\"preserve\">{}</{p}t></{p}is>",
                scan::escape(t)
            ));
        }
    }
    if body.is_empty() {
        format!("{open}/>")
    } else {
        format!("{open}>{body}</{p}c>")
    }
}

/// The runs of rich text as the file writes them (`<r><rPr>…</rPr><t>…</t></r>`, the elements
/// of `rPr` in the schema's order).
fn runs_xml(p: &str, runs: &[crate::book::rich::RichRun]) -> String {
    let mut out = String::new();
    for run in runs {
        out.push_str(&format!("<{p}r>"));
        if let Some(f) = &run.font {
            let val = |name: &str, v: &str| format!("<{p}{name} val=\"{}\"/>", scan::escape(v));
            out.push_str(&format!("<{p}rPr>"));
            if let Some(n) = &f.name {
                out.push_str(&val("rFont", n));
            }
            if let Some(c) = f.charset {
                out.push_str(&val("charset", &c.to_string()));
            }
            if let Some(c) = f.family {
                out.push_str(&val("family", &c.to_string()));
            }
            if f.bold {
                out.push_str(&format!("<{p}b/>"));
            }
            if f.italic {
                out.push_str(&format!("<{p}i/>"));
            }
            if f.strike {
                out.push_str(&format!("<{p}strike/>"));
            }
            if let Some(c) = &f.color {
                out.push_str(&format!("<{p}color rgb=\"FF{}\"/>", scan::escape(c)));
            }
            if let Some(s) = f.size {
                out.push_str(&val("sz", &number(s)));
            }
            match f.underline.as_deref() {
                None => {}
                Some("single") => out.push_str(&format!("<{p}u/>")),
                Some(u) => out.push_str(&val("u", u)),
            }
            if let Some(v) = &f.va {
                out.push_str(&val("vertAlign", v));
            }
            if let Some(s) = &f.scheme {
                out.push_str(&val("scheme", s));
            }
            out.push_str(&format!("</{p}rPr>"));
        }
        out.push_str(&format!(
            "<{p}t xml:space=\"preserve\">{}</{p}t></{p}r>",
            scan::escape(&run.text)
        ));
    }
    out
}

/// A cell of the file as it is, at `at`, with the format `s` when one is given.
fn verbatim(doc: &str, cell: &SrcCell, at: CellRef, s: Option<u32>) -> String {
    let text = &doc[cell.span.clone()];
    let s = s.filter(|s| *s != cell.s);
    if cell.at == at && s.is_none() {
        return text.to_string();
    }
    let open = 0..cell.open.len();
    let mut edits = Edits::default();
    if cell.at != at {
        scan::set_attr(text, open.clone(), "r", &at.a1(), &mut edits);
    }
    if let Some(s) = s {
        scan::set_attr(text, open, "s", &s.to_string(), &mut edits);
    }
    edits.apply(text)
}

/// A format to add to the file's.
pub(crate) enum NewXf {
    /// The `xf` with this index, with another number format.
    Derived(u32, String),
    /// A format of the workbook (an index into [`Styles`]) written out whole.
    Fresh(usize),
}

/// The formats of the file (`xf` indexes) for the formats of the cells.
struct Formats<'a> {
    styles: &'a Styles,
    known: HashMap<usize, u32>,
    new: Vec<NewXf>,
    /// The number of `xf` the file has.
    count: u32,
}

impl Formats<'_> {
    /// The `xf` for the format `style` of a cell that had the format `was` as the `xf` `s`.
    fn of(&mut self, style: usize, was: Option<(usize, u32)>) -> u32 {
        if let Some((old, s)) = was
            && old == style
        {
            return s;
        }
        if let Some(s) = self.known.get(&style) {
            return *s;
        }
        // The same format with another number format (a date typed into a cell) is made from
        // the format the file has, which may hold more than the workbook reads of it.
        let count = self.count;
        let base = was
            .filter(|(old, _)| self.styles.same_but_number_format(*old, style))
            .map(|(_, s)| s)
            .or_else(|| {
                let mut like: Vec<(usize, u32)> = self
                    .known
                    .iter()
                    .filter(|(k, _)| self.styles.same_but_number_format(**k, style))
                    .map(|(k, s)| (*k, *s))
                    .collect();
                like.sort();
                like.first().map(|(_, s)| *s)
            })
            .filter(|s| *s < count);
        let new = match base {
            Some(base) => NewXf::Derived(base, self.styles.number_format(style)),
            None => NewXf::Fresh(style),
        };
        let at = self
            .new
            .iter()
            .position(|n| match (n, &new) {
                (NewXf::Derived(a, x), NewXf::Derived(b, y)) => a == b && x == y,
                (NewXf::Fresh(a), NewXf::Fresh(b)) => a == b,
                _ => false,
            })
            .unwrap_or_else(|| {
                self.new.push(new);
                self.new.len() - 1
            });
        let s = self.count + at as u32;
        self.known.insert(style, s);
        s
    }
}

/// The sheet's XML with the cells of `after`; None when nothing of it changes.
#[allow(clippy::too_many_arguments)]
fn rewrite_sheet(
    doc: &str,
    data: &SheetData,
    si: usize,
    before: &Snapshot,
    after: &Snapshot,
    edit: Option<&Edit>,
    moved: Option<(&str, &Edit)>,
    formats: &mut Formats,
    plain: usize,
    dynamic: &metadata::DynamicCm,
) -> Result<Option<String>> {
    let (b, a) = (&before.sheets[si], &after.sheets[si]);
    // What whole rows and columns are given, and the filter: where no cells moved (rows and
    // columns inserted take theirs from their neighbours, in the XML).
    let still = edit.is_none();
    let rows_changed = still && a.rows != b.rows;
    let cols_changed = still && a.cols != b.cols;
    let filter_changed = still && a.filter != b.filter;
    let defaults_changed =
        still && (a.default_width != b.default_width || a.default_height != b.default_height);
    // The deepest levels of the outline, which the sheet says too (`sheetFormatPr`).
    let deepest = |s: &crate::book::snapshot::SheetState| {
        (
            s.rows.values().map(|r| r.level).max().unwrap_or(0),
            s.cols.values().map(|c| c.level).max().unwrap_or(0),
        )
    };
    let levels_changed = still && deepest(a) != deepest(b);
    let layout_changed = rows_changed || cols_changed || filter_changed || defaults_changed;
    let merges_changed = {
        let set = |m: &[RangeRef]| m.iter().map(RangeRef::a1).collect::<HashSet<String>>();
        set(&b.merges) != set(&a.merges)
    };
    let cells_changed = edit.is_some()
        || rows_changed
        || a.cells.len() != b.cells.len()
        || a.cells.iter().any(|(at, c)| b.cells.get(at) != Some(c));
    if !cells_changed && !merges_changed && !layout_changed && moved.is_none() {
        return Ok(None);
    }
    if data.unread {
        return if cells_changed || merges_changed || layout_changed {
            Err(ras_i18n::trf!(
                "シート `{}` のセルを読み取れないため、書き換えられません",
                "Cannot read the cells of the sheet `{}`, so it cannot be rewritten",
                a.name
            ))
        } else {
            Ok(None)
        };
    }
    let root = scan::tree(doc, &["sheetData"]).ok_or(ras_i18n::tr!(
        "シートの XML を読み取れません",
        "Cannot read the XML of the sheet"
    ))?;
    let mut edits = Edits::default();
    let p = data.prefix.as_str();

    let mut used: Option<RangeRef> = None;
    if cells_changed {
        let map = |at: CellRef| match edit {
            Some(e) => map_cell(at, e),
            None => Some(at),
        };
        // Where the cells of the file are after the edit, and what the cells were.
        let mut sources: HashMap<CellRef, &SrcCell> = HashMap::new();
        for cell in data.rows.iter().flat_map(|r| &r.cells) {
            if let Some(q) = map(cell.at) {
                sources.insert(q, cell);
            }
        }
        let mut old_at: HashMap<CellRef, CellRef> = HashMap::new();
        for at in b.cells.keys() {
            if let Some(q) = map(*at) {
                old_at.insert(q, *at);
            }
        }
        let mut rows: BTreeMap<u32, BTreeMap<u32, String>> = BTreeMap::new();
        // (In the order of the sheet: the formats added to the file are then the same every time.)
        let mut cells: Vec<(&CellRef, &CellState)> = a.cells.iter().collect();
        cells.sort_by_key(|(q, _)| (q.row, q.col));
        for (q, state) in cells {
            let src = sources.get(q).copied();
            let old = old_at.get(q).and_then(|at| b.cells.get(at));
            let same = old == Some(state);
            let opaque = state.formula.as_ref().is_some_and(|f| f.opaque);
            // Only its format changed: the cell as it is written, with the other format.
            let restyled = old.filter(|o| o.formula == state.formula && o.value == state.value);
            let xml = match src {
                Some(cell) if opaque || (same && !cell.shared) => verbatim(doc, cell, *q, None),
                Some(cell) if restyled.is_some() && !cell.shared => {
                    let was = restyled.map(|o| (o.style, cell.s));
                    verbatim(doc, cell, *q, Some(formats.of(state.style, was)))
                }
                _ => {
                    // A cell of the file with something in it that the workbook did not read
                    // would be written over without it.
                    if let Some(cell) = src
                        && old.is_none()
                        && ["<v", "<f", "<is"].iter().any(|tag| {
                            doc[cell.span.clone()].contains(&format!("{tag}>"))
                                || doc[cell.span.clone()].contains(&format!("{tag} "))
                        })
                    {
                        return Err(ras_i18n::trf!(
                            "シート `{}` のセル {} を読み取れていないため、書き換えられません（Excel で保存し直すと編集できることがあります）",
                            "The cell {1} of the sheet `{0}` could not be read, so it cannot be rewritten (saving it again in Excel may make it editable)",
                            a.name,
                            cell.at.a1()
                        ));
                    }
                    let was = match (old, src) {
                        (Some(old), Some(cell)) => Some((old.style, cell.s)),
                        _ => None,
                    };
                    let s = formats.of(state.style, was);
                    if s == 0 && state.formula.is_none() && state.value == Raw::Empty {
                        continue;
                    }
                    // (A dynamic-array formula written anew is marked as one.)
                    let new_dynamic = state.formula.as_ref().is_some_and(|f| f.dynamic);
                    let cm = match src.and_then(|c| c.cm.as_deref()) {
                        Some(cm) => Some(cm),
                        None if new_dynamic => dynamic.take(),
                        None => None,
                    };
                    cell_xml(p, *q, s, state, cm)
                }
            };
            rows.entry(q.row).or_default().insert(q.col, xml);
        }
        // Cells of the file the workbook does not hold (empty ones without a format).
        for (q, cell) in &sources {
            if !a.cells.contains_key(q) && !b.cells.contains_key(&cell.at) {
                rows.entry(q.row)
                    .or_default()
                    .insert(q.col, verbatim(doc, cell, *q, None));
            }
        }
        // The rows: their heights and formats go where their cells go.
        let mut row_attrs: BTreeMap<u32, String> = BTreeMap::new();
        for row in &data.rows {
            let to = match edit {
                Some(Edit::Insert {
                    axis: Axis::Rows, ..
                })
                | Some(Edit::Delete {
                    axis: Axis::Rows, ..
                }) => map_cell(CellRef::new(row.r, 0), edit.expect("matched")).map(|q| q.row),
                _ => Some(row.r),
            };
            if let Some(to) = to {
                let attrs = attrs_without(doc, row.open.clone(), &["r", "spans"]);
                if !attrs.is_empty() {
                    row_attrs.insert(to, attrs);
                }
            }
        }
        if let Some(Edit::Insert {
            axis: Axis::Rows,
            at,
            count,
        }) = edit
        {
            // The rows inserted are as high as the row above them, and formatted as it is.
            let from = if *at == 0 { 0 } else { at - 1 };
            if let Some(row) = data.rows.iter().find(|r| r.r == from) {
                let all = scan::attrs(doc, row.open.clone());
                let custom = all
                    .iter()
                    .any(|(n, v)| *n == "customHeight" && matches!(&doc[v.clone()], "1" | "true"));
                let mut attrs = String::new();
                for (name, value) in all {
                    let keep = match name {
                        "s" | "customFormat" => true,
                        "ht" | "customHeight" => custom,
                        _ => false,
                    };
                    if keep {
                        attrs.push_str(&format!(" {name}=\"{}\"", &doc[value]));
                    }
                }
                if !attrs.is_empty() {
                    for n in *at..at + count {
                        row_attrs.insert(n, attrs.clone());
                    }
                }
            }
        }
        if rows_changed {
            let rows: std::collections::BTreeSet<u32> =
                a.rows.keys().chain(b.rows.keys()).copied().collect();
            for r in rows {
                let (was, now) = (b.rows.get(&r), a.rows.get(&r));
                if was == now {
                    continue;
                }
                let mut attrs = Attrs::parse(row_attrs.get(&r).map_or("", String::as_str));
                let custom = now.is_some_and(|n| n.custom);
                let height = now.map_or(0.0, |n| n.height);
                if custom {
                    attrs.set("ht", &number(height));
                    attrs.set("customHeight", "1");
                } else if was.is_some_and(|w| w.custom) || was.map_or(0.0, |w| w.height) != height {
                    // A row fit to its fonts: the height Excel keeps for it, without customHeight.
                    if height > 0.0 {
                        attrs.set("ht", &number(height));
                    } else {
                        attrs.remove("ht");
                    }
                    attrs.remove("customHeight");
                }
                if now.is_some_and(|n| n.hidden) {
                    attrs.set("hidden", "1");
                } else {
                    attrs.remove("hidden");
                }
                match now.map_or(0, |n| n.level) {
                    0 => attrs.remove("outlineLevel"),
                    level => attrs.set("outlineLevel", &level.to_string()),
                }
                if now.is_some_and(|n| n.collapsed) {
                    attrs.set("collapsed", "1");
                } else {
                    attrs.remove("collapsed");
                }
                let style = now.map_or(plain, |n| n.style);
                if style != was.map_or(plain, |w| w.style) {
                    if style == plain {
                        attrs.remove("s");
                        attrs.remove("customFormat");
                    } else {
                        attrs.set("s", &formats.of(style, None).to_string());
                        attrs.set("customFormat", "1");
                    }
                }
                let text = attrs.text();
                if text.is_empty() {
                    row_attrs.remove(&r);
                } else {
                    row_attrs.insert(r, text);
                }
            }
        }
        let numbers: std::collections::BTreeSet<u32> =
            rows.keys().chain(row_attrs.keys()).copied().collect();
        let mut out = String::new();
        for r in numbers {
            let attrs = row_attrs.get(&r).map(String::as_str).unwrap_or("");
            match rows.get(&r) {
                Some(cells) if !cells.is_empty() => {
                    out.push_str(&format!("<{p}row r=\"{}\"{attrs}>", r + 1));
                    for (c, xml) in cells {
                        out.push_str(xml);
                        let at = RangeRef::cell(CellRef::new(r, *c));
                        used = Some(used.map_or(at, |u| u.union(&at)));
                    }
                    out.push_str(&format!("</{p}row>"));
                }
                _ => out.push_str(&format!("<{p}row r=\"{}\"{attrs}/>", r + 1)),
            }
        }
        let sheet_data = root.child("sheetData").ok_or(ras_i18n::tr!(
            "シートの XML に sheetData がありません",
            "The XML of the sheet has no sheetData"
        ))?;
        edits.replace(
            sheet_data.span(),
            if out.is_empty() {
                format!("<{p}sheetData/>")
            } else {
                format!("<{p}sheetData>{out}</{p}sheetData>")
            },
        );
        if let Some(dimension) = root.child("dimension") {
            let area = used.map_or_else(|| "A1".to_string(), |u| u.a1_cells());
            scan::set_attr(doc, dimension.open.clone(), "ref", &area, &mut edits);
        }
    }
    // (What is put in at the same place goes in the order asked for: the order of a sheet's
    // elements.)
    if filter_changed {
        structure::filter(doc, &root, p, a.filter.as_ref(), &mut edits);
    }
    if merges_changed {
        structure::merges(&root, p, &a.merges, &mut edits);
    }
    if cols_changed || defaults_changed || levels_changed {
        let columns: std::collections::BTreeSet<u32> =
            a.cols.keys().chain(b.cols.keys()).copied().collect();
        let mut changes = Vec::new();
        for c in columns {
            let (was, now) = (b.cols.get(&c), a.cols.get(&c));
            if was == now {
                continue;
            }
            let style = now.map_or(plain, |n| n.style);
            let xf = (style != plain).then(|| formats.of(style, None));
            changes.push((
                c,
                now.map(|n| {
                    // (Read and written back, a width is not to the last digit what it was.)
                    let kept = was.is_some_and(|w| w.sized && (w.width - n.width).abs() < 0.01);
                    let width = if kept {
                        structure::Width::Kept
                    } else if n.sized {
                        structure::Width::Own(n.width)
                    } else {
                        structure::Width::Other
                    };
                    (width, n.hidden, xf, n.level, n.collapsed)
                }),
            ));
        }
        if defaults_changed || levels_changed {
            let (width, height) = if defaults_changed {
                (a.default_width, a.default_height)
            } else {
                (0.0, 0.0)
            };
            let levels = levels_changed.then(|| deepest(a));
            structure::defaults(doc, &root, p, width, height, levels, &mut edits);
        }
        // (9.140625: the width of a column of a new workbook, in the file's units.)
        let other = if a.default_width > 0.0 {
            a.default_width
        } else {
            9.140625
        };
        structure::columns_set(doc, &root, p, &changes, other, &mut edits);
    }
    if let Some((target, moved)) = moved {
        structure::sheet(
            doc,
            &root,
            &a.name,
            edit.is_some(),
            target,
            moved,
            &mut edits,
        );
    }
    if edits.is_empty() {
        return Ok(None);
    }
    Ok(Some(edits.apply(doc)))
}

trait A1Cells {
    fn a1_cells(&self) -> String;
}

impl A1Cells for RangeRef {
    /// `A1:B2` also for whole rows and columns (the `ref` of a sheet's dimension).
    fn a1_cells(&self) -> String {
        if self.is_single() {
            self.start.a1()
        } else {
            format!("{}:{}", self.start.a1(), self.end.a1())
        }
    }
}

// ---------------------------------------------------------------------------- the file

fn write(
    bytes: &[u8],
    before: &Snapshot,
    after: &Snapshot,
    styles: &Styles,
    plain: usize,
    moved: Option<(usize, &Edit)>,
) -> Result<Vec<u8>> {
    if before.sheets.len() != after.sheets.len() {
        return Err(ras_i18n::tr!(
            "シートの数が変わる編集は行えません",
            "Edits that change the number of sheets are not possible"
        )
        .into());
    }
    let mut pack = Pack::open(bytes)?;
    let workbook = pack.text(WORKBOOK)?.ok_or(ras_i18n::tr!(
        "ブックに xl/workbook.xml がありません",
        "The workbook has no xl/workbook.xml"
    ))?;
    let parts = sheet_parts(&mut pack, &workbook)?;
    let dynamic = metadata::DynamicCm::of(&mut pack)?;
    let mut docs: Vec<(String, String, SheetData)> = Vec::new();
    for sheet in &after.sheets {
        let part = parts
            .get(&sheet.name)
            .and_then(|p| pack.find(p))
            .ok_or_else(|| {
                ras_i18n::trf!(
                    "シート `{}` のパートが見つかりません",
                    "The part of the sheet `{}` was not found",
                    sheet.name
                )
            })?;
        let doc = pack
            .text(&part)?
            .ok_or_else(|| ras_i18n::trf!("{part} を読めません", "Cannot read {part}"))?;
        let data = read_sheet_data(&doc).unwrap_or(SheetData {
            unread: true,
            ..Default::default()
        });
        docs.push((part, doc, data));
    }
    let style_part = pack.find("xl/styles.xml");
    let style_doc = match &style_part {
        Some(part) => pack.text(part)?,
        None => None,
    };
    // The formats of the file by the formats of the cells that have them.
    let mut formats = Formats {
        styles,
        // (Cells without a format have the first one.)
        known: HashMap::from([(plain, 0)]),
        new: Vec::new(),
        count: style_doc.as_deref().map_or(0, styles::xf_count),
    };
    for (si, (_, doc, data)) in docs.iter().enumerate() {
        let sheet = &before.sheets[si];
        for cell in data.rows.iter().flat_map(|r| &r.cells) {
            if let Some(state) = sheet.cells.get(&cell.at) {
                formats.known.entry(state.style).or_insert(cell.s);
            }
        }
        // The formats of whole rows and columns, for the cells typed into them.
        for row in &data.rows {
            if let (Some(state), Some(s)) = (
                sheet.rows.get(&row.r),
                scan::attr(doc, row.open.clone(), "s").and_then(|v| v.parse::<u32>().ok()),
            ) {
                formats.known.entry(state.style).or_insert(s);
            }
        }
        let end = doc.find("sheetData").unwrap_or(doc.len());
        for t in scan::tags(&doc[..end], 0).filter(|t| !t.is_close() && t.local() == "col") {
            let span = t.start..t.end;
            let (Some(n), Some(s)) = (
                scan::attr(doc, span.clone(), "min").and_then(|v| v.parse::<u32>().ok()),
                scan::attr(doc, span, "style").and_then(|v| v.parse::<u32>().ok()),
            ) else {
                continue;
            };
            if let Some(state) = n.checked_sub(1).and_then(|n| sheet.cols.get(&n)) {
                formats.known.entry(state.style).or_insert(s);
            }
        }
    }

    let mut replace: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut remove: HashSet<String> = HashSet::new();
    let target = moved.map(|(si, e)| (after.sheets[si].name.as_str(), e));
    let mut touched = false;
    let known = formats.known.clone();
    // Twice at most: a format to add that the file turns out to have (one added by an earlier
    // edit, which the workbook reads back as another) is used in its place the second time.
    let mut same: Vec<(usize, u32)> = Vec::new();
    let mut style_out = None;
    for pass in 0..2 {
        formats.known = known.clone();
        formats.known.extend(same.iter().copied());
        formats.new.clear();
        for (si, (part, doc, data)) in docs.iter().enumerate() {
            let edit = moved.filter(|(at, _)| *at == si).map(|(_, e)| e);
            if let Some(new) = rewrite_sheet(
                doc,
                data,
                si,
                before,
                after,
                edit,
                target,
                &mut formats,
                plain,
                &dynamic,
            )? {
                scan::tree(&new, &["sheetData"]).ok_or_else(|| {
                    ras_i18n::trf!(
                        "{part} を書き換えられませんでした",
                        "Could not rewrite {part}"
                    )
                })?;
                replace.insert(part.clone(), new.into_bytes());
                touched = true;
            }
        }
        if formats.new.is_empty() {
            break;
        }
        let (Some(part), Some(doc)) = (&style_part, &style_doc) else {
            return Err(ras_i18n::tr!(
                "ブックに xl/styles.xml がありません",
                "The workbook has no xl/styles.xml"
            )
            .into());
        };
        let (new, found) = styles::with_formats(doc, &formats.new, styles)?;
        if found.is_empty() || pass == 1 {
            style_out = Some((part.clone(), new));
            break;
        }
        same = found;
    }
    if let Some((part, doc)) = style_out {
        replace.insert(part, doc.into_bytes());
    }
    if let Some((si, edit)) = moved {
        let sheet = &after.sheets[si].name;
        let names: Vec<String> = after.sheets.iter().map(|s| s.name.clone()).collect();
        let sheets: Vec<(String, String)> = docs
            .iter()
            .enumerate()
            .map(|(i, d)| (names[i].clone(), d.0.clone()))
            .collect();
        structure::parts(&mut pack, &sheets, sheet, edit, &mut replace)?;
        touched = true;
    }
    if !touched && before.names == after.names {
        // Nothing to write: the file as it is.
        return Ok(bytes.to_vec());
    }
    structure::workbook(
        &mut pack,
        &workbook,
        before,
        after,
        moved,
        &mut replace,
        &mut remove,
    )?;
    dynamic.finish(&mut pack, &mut replace)?;
    pack.rewrite(&replace, &remove)
}
