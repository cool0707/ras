//! Pivot tables: what a sheet has of them, and making, changing, refreshing and deleting them,
//! as spreadsheet-core does it on its model (`umya_spreadsheet::structs::pivot`): the cache,
//! the table and the cells it lays out. Each change gives the command that undoes it.

use gridcraft_core::Value;
use gridcraft_core::{CellRef, RangeRef};
use serde_json::{Value as Json, json};
use umya_spreadsheet::command::{BookPart, Command};
use umya_spreadsheet::structs::pivot::{
    CacheSource, DATA_FIELD, DataFunction, NewPivotTable, PivotCache, PivotEdit, PivotError,
    PivotFieldPlace, PivotTable,
};

use super::{Book, Result};

/// A field of values asked for: the field it sums up, how, its name and the format of its
/// numbers.
#[derive(Clone, Debug, PartialEq)]
pub struct ValueSpec {
    pub field: String,
    /// `sum`, `count`, `average`, `max`, `min`, `product`, `countNums`, `stdDev`, `stdDevp`,
    /// `var`, `varp`.
    pub function: String,
    pub name: Option<String>,
    /// A format code (`#,##0`).
    pub format: Option<String>,
}

/// A change of a pivot table, its fields told by their names. What is not given stays.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct PivotChange {
    /// The fields of the rows, the columns and the filters, in their order (`Σ 値` / `Σ
    /// Values`: where the field of values goes, with more than one). A field taken off them is
    /// hidden.
    pub rows: Option<Vec<String>>,
    pub columns: Option<Vec<String>>,
    pub filters: Option<Vec<String>>,
    /// The fields of values, in their order (they replace those the table has).
    pub values: Option<Vec<ValueSpec>>,
    /// The items shown of a field (None: all).
    pub show: Vec<(String, Option<Vec<String>>)>,
    /// The item a filter shows (None: all).
    pub page: Vec<(String, Option<String>)>,
    pub subtotals: Vec<(String, bool)>,
    /// `ascending`, `descending`, `manual`.
    pub sort: Vec<(String, String)>,
    /// The grand totals of the rows and of the columns.
    pub grand_totals: Option<(Option<bool>, Option<bool>)>,
    /// `compact`, `outline`, `tabular`.
    pub layout: Option<String>,
    pub style: Option<String>,
    pub rename: Option<String>,
    /// Of its cache (and so of every pivot table of it): refreshed when the workbook is opened
    /// (ファイルを開くときにデータを更新する), and when its source changes (自動更新).
    pub refresh_on_load: Option<bool>,
    pub auto_refresh: Option<bool>,
}

impl PivotChange {
    /// Whether it changes nothing.
    pub fn is_empty(&self) -> bool {
        *self == PivotChange::default()
    }
}

/// The message of an error of spreadsheet-core.
fn message(e: &PivotError) -> String {
    let text: &str = match e {
        PivotError::NotFound => {
            ras_i18n::tr!("そのピボットテーブルはありません", "No such pivot table")
        }
        PivotError::NoSheet => ras_i18n::tr!("そのシートはありません", "No such sheet"),
        PivotError::NoCache => ras_i18n::tr!(
            "ピボットテーブルのキャッシュがありません",
            "The pivot table has no cache"
        ),
        PivotError::NoRecords => ras_i18n::tr!(
            "ピボットキャッシュにデータが保存されておらず、ソースもこのブックのセルではありません",
            "The pivot cache keeps no data and its source is not cells of this workbook"
        ),
        PivotError::NotShared => ras_i18n::tr!(
            "このフィールドは行・列・フィルターに置けません（キャッシュがアイテムを持っていません。更新してください）",
            "The field cannot go on the rows, columns or filters (the cache keeps no items of it: refresh it)"
        ),
        PivotError::NoField => ras_i18n::tr!("そのフィールドはありません", "No such field"),
        PivotError::NoItem => ras_i18n::tr!("そのアイテムはありません", "No such item"),
        PivotError::NoDataField => {
            ras_i18n::tr!("その値フィールドはありません", "No such value field")
        }
        PivotError::External => ras_i18n::tr!(
            "ソースがこのブックのセルではありません（外部データ・別のブック）",
            "The source is not cells of this workbook (external data, another workbook)"
        ),
        PivotError::NoSource => ras_i18n::tr!(
            "ソースの範囲が見つかりません",
            "The source range cannot be found"
        ),
        PivotError::EmptySource => ras_i18n::tr!(
            "ソースの範囲に見出しの下のデータがありません",
            "The source range has no data below its headings"
        ),
        PivotError::BadHeader => ras_i18n::tr!(
            "ピボットテーブルのフィールド名が正しくありません（ソースの見出しに空のセルがあります）",
            "The pivot table field name is not valid (a heading of the source is empty)"
        ),
        PivotError::NameTaken => ras_i18n::tr!(
            "そのシートには同じ名前のピボットテーブルがあります",
            "The sheet has a pivot table of that name"
        ),
        PivotError::Overlap => ras_i18n::tr!(
            "ピボットテーブルを別のピボットテーブルやテーブルに重ねることはできません",
            "A pivot table cannot overlap another pivot table or a table"
        ),
        PivotError::OffSheet => ras_i18n::tr!(
            "ピボットテーブルがシートの端を越えます",
            "The pivot table would go past the edge of the sheet"
        ),
        PivotError::Grouped => ras_i18n::tr!(
            "グループ化したフィールドと集計フィールドは置けません",
            "Grouped and calculated fields cannot be placed"
        ),
        PivotError::BadPlace => ras_i18n::tr!(
            "フィールドをそこには置けません",
            "The field cannot go there"
        ),
        _ => return e.to_string(),
    };
    text.to_string()
}

/// The name of the field of values on the rows or columns (`Σ 値`, `Σ Values`).
fn is_values(name: &str) -> bool {
    let n = name.trim();
    n.starts_with('Σ') || n == "$values"
}

/// Whether the table speaks Japanese Excel's words (`値` / `Values`).
fn japanese(t: &PivotTable) -> bool {
    t.data_caption() != "Values"
}

fn function_of(name: &str) -> Result<DataFunction> {
    let f = match name.to_ascii_lowercase().as_str() {
        "sum" | "合計" => DataFunction::Sum,
        "count" | "個数" => DataFunction::Count,
        "average" | "平均" => DataFunction::Average,
        "max" | "最大" => DataFunction::Max,
        "min" | "最小" => DataFunction::Min,
        "product" | "積" => DataFunction::Product,
        "countnums" | "数値の個数" => DataFunction::CountNums,
        "stddev" | "標本標準偏差" => DataFunction::StdDev,
        "stddevp" | "標準偏差" => DataFunction::StdDevp,
        "var" | "標本分散" => DataFunction::Var,
        "varp" | "分散" => DataFunction::Varp,
        _ => {
            return Err(ras_i18n::trf!(
                "集計の方法 `{name}` はありません（sum・count・average・max・min・product・countNums・stdDev・stdDevp・var・varp）",
                "There is no function `{name}` (sum, count, average, max, min, product, countNums, stdDev, stdDevp, var, varp)"
            ));
        }
    };
    Ok(f)
}

/// The name of a function as `PivotChange` and the info tell it.
fn function_name(f: DataFunction) -> &'static str {
    match f {
        DataFunction::Sum => "sum",
        DataFunction::Count => "count",
        DataFunction::Average => "average",
        DataFunction::Max => "max",
        DataFunction::Min => "min",
        DataFunction::Product => "product",
        DataFunction::CountNums => "countNums",
        DataFunction::StdDev => "stdDev",
        DataFunction::StdDevp => "stdDevp",
        DataFunction::Var => "var",
        DataFunction::Varp => "varp",
    }
}

/// The field of the cache named `name` (or shown as `name`).
fn field_of(t: &PivotTable, cache: &PivotCache, name: &str) -> Result<usize> {
    let want = name.trim();
    cache
        .field_index(want)
        .or_else(|| {
            (0..cache.fields().len()).find(|&f| t.field_name(cache, f).eq_ignore_ascii_case(want))
        })
        .ok_or_else(|| {
            ras_i18n::trf!(
                "フィールド `{name}` はありません",
                "There is no field `{name}`"
            )
        })
}

fn item_of(t: &PivotTable, cache: &PivotCache, field: usize, text: &str) -> Result<u32> {
    t.item_position(cache, field, text).ok_or_else(|| {
        ras_i18n::trf!(
            "アイテム `{text}` はありません",
            "There is no item `{text}`"
        )
    })
}

/// The edits of the fields (where they go, the fields of values, the look), and those of
/// their items, which need the items the fields get once placed.
fn edits_of(
    t: &PivotTable,
    cache: &PivotCache,
    change: &PivotChange,
    book: &mut Book,
) -> Result<Vec<PivotEdit>> {
    let mut out = Vec::new();
    let lists = [
        (&change.rows, PivotFieldPlace::Row),
        (&change.columns, PivotFieldPlace::Column),
        (&change.filters, PivotFieldPlace::Page),
    ];
    // (Fields taken off an axis given and placed on none of those given: hidden.)
    let mut named: Vec<usize> = Vec::new();
    for (list, _) in &lists {
        for n in list.iter().flat_map(|l| l.iter()) {
            if !is_values(n) {
                named.push(field_of(t, cache, n)?);
            }
        }
    }
    for (list, place) in &lists {
        if list.is_none() {
            continue;
        }
        let now: Vec<i32> = match place {
            PivotFieldPlace::Row => t.row_fields().to_vec(),
            PivotFieldPlace::Column => t.col_fields().to_vec(),
            _ => t.page_fields().iter().map(|p| p.field()).collect(),
        };
        for f in now {
            if let Ok(f) = usize::try_from(f)
                && !named.contains(&f)
            {
                out.push(PivotEdit::Place {
                    field: f,
                    place: PivotFieldPlace::Hidden,
                    position: None,
                });
            }
        }
    }
    for (list, place) in &lists {
        for (i, n) in list.iter().flat_map(|l| l.iter()).enumerate() {
            if is_values(n) {
                if *place == PivotFieldPlace::Page {
                    return Err(message(&PivotError::BadPlace));
                }
                out.push(PivotEdit::PlaceValues {
                    rows: *place == PivotFieldPlace::Row,
                    position: Some(i),
                });
            } else {
                out.push(PivotEdit::Place {
                    field: field_of(t, cache, n)?,
                    place: *place,
                    position: Some(i),
                });
            }
        }
    }
    if let Some(values) = &change.values {
        for index in (0..t.data_fields().len()).rev() {
            out.push(PivotEdit::RemoveData { index });
        }
        for v in values {
            let number_format = match v.format.as_deref().filter(|f| !f.is_empty()) {
                Some(code) => Some(book.file.number_format_id(code)),
                None => None,
            };
            out.push(PivotEdit::AddData {
                field: field_of(t, cache, &v.field)?,
                function: function_of(&v.function)?,
                name: v.name.clone().filter(|n| !n.trim().is_empty()),
                position: None,
                number_format,
            });
        }
    }
    for (name, on) in &change.subtotals {
        out.push(PivotEdit::Subtotals {
            field: field_of(t, cache, name)?,
            on: *on,
        });
    }
    for (name, order) in &change.sort {
        if !matches!(order.as_str(), "ascending" | "descending" | "manual") {
            return Err(ras_i18n::trf!(
                "並べ替え `{order}` はありません（ascending・descending・manual）",
                "There is no sort order `{order}` (ascending, descending, manual)"
            ));
        }
        out.push(PivotEdit::Sort {
            field: field_of(t, cache, name)?,
            order: order.clone(),
        });
    }
    if let Some((rows, columns)) = change.grand_totals {
        out.push(PivotEdit::GrandTotals {
            rows: rows.unwrap_or(t.row_grand_totals()),
            columns: columns.unwrap_or(t.col_grand_totals()),
        });
    }
    if let Some(form) = &change.layout {
        if !matches!(form.as_str(), "compact" | "outline" | "tabular") {
            return Err(ras_i18n::trf!(
                "レイアウト `{form}` はありません（compact・outline・tabular）",
                "There is no layout `{form}` (compact, outline, tabular)"
            ));
        }
        out.push(PivotEdit::Layout { form: form.clone() });
    }
    if let Some(name) = &change.style {
        out.push(PivotEdit::Style(if name.is_empty() {
            None
        } else {
            let mut s = t.style().cloned().unwrap_or_default();
            s.set_name(name);
            Some(s)
        }));
    }
    if let Some(name) = &change.rename {
        out.push(PivotEdit::Rename(name.clone()));
    }
    Ok(out)
}

/// The edits of the items of the fields (on the table with its fields placed).
fn item_edits(t: &PivotTable, cache: &PivotCache, change: &PivotChange) -> Result<Vec<PivotEdit>> {
    let mut out = Vec::new();
    for (name, shown) in &change.show {
        let field = field_of(t, cache, name)?;
        let visible = match shown {
            Some(list) => Some(
                list.iter()
                    .map(|i| item_of(t, cache, field, i))
                    .collect::<Result<Vec<u32>>>()?,
            ),
            None => None,
        };
        out.push(PivotEdit::Show { field, visible });
    }
    for (name, item) in &change.page {
        let field = field_of(t, cache, name)?;
        let item = match item {
            Some(i) => Some(item_of(t, cache, field, i)?),
            None => None,
        };
        out.push(PivotEdit::PageItem { field, item });
    }
    Ok(out)
}

/// A source as `pivot` takes it: `Sheet!A1:C9`, `A1:C9` (on `sheet`), the name of a table or
/// of a range of the workbook.
fn source_of(book: &mut Book, sheet: usize, text: &str) -> Result<CacheSource> {
    let text = text.trim();
    let (name, area) = match text.rsplit_once('!') {
        Some((s, a)) => (s.trim_matches('\'').replace("''", "'"), a.replace('$', "")),
        None => (
            book.sheet_name(sheet).unwrap_or_default().to_string(),
            text.replace('$', ""),
        ),
    };
    let Some(range) = RangeRef::parse(&area) else {
        if text.contains('!') {
            return Err(ras_i18n::trf!(
                "ソースの範囲 `{text}` を読み取れません",
                "Cannot read the source range `{text}`"
            ));
        }
        return Ok(CacheSource::named(text));
    };
    let si = book
        .find_sheet(&name)
        .ok_or_else(|| ras_i18n::trf!("シート `{name}` がありません", "No sheet `{name}`"))?;
    // (A single cell: the cells around it, as Excel's "ピボットテーブルの作成" takes them.)
    let range = if range.start == range.end {
        book.current_region(si, range.start)
    } else {
        range
    };
    let name = book.sheet_name(si).unwrap_or_default().to_string();
    Ok(CacheSource::range(&name, &range.a1()))
}

impl Book {
    /// Runs an edit of pivot tables on the file, its cells as calculated: what the cells
    /// show is read again.
    fn on_pivots<T>(&mut self, f: impl FnOnce(&mut Book) -> Result<T>) -> Result<T> {
        self.flush();
        self.store();
        let out = f(self);
        self.formulas_rewritten();
        self.pending.clear();
        self.mark_all();
        out
    }

    /// The pivot tables of the sheet `si` and what they show.
    pub fn pivots(&self, si: usize) -> Vec<Json> {
        let Ok(ws) = self.file.sheet(si) else {
            return Vec::new();
        };
        ws.pivot_tables()
            .iter()
            .filter_map(|t| {
                let cache = self.file.pivot_cache(t.cache_id())?;
                Some(pivot_json(t, cache, &self.file))
            })
            .collect()
    }

    /// The name of the pivot table of the sheet `si` over the cell `at`.
    pub fn pivot_at(&self, si: usize, at: CellRef) -> Option<String> {
        self.file.pivot_table_at(si, (at.col + 1, at.row + 1))
    }

    /// The area of the pivot table `name` of the sheet `si`, its filters with it.
    pub fn pivot_area(&self, si: usize, name: &str) -> Option<RangeRef> {
        let (t, _) = self.file.pivot_table(si, name)?;
        let [r1, c1, r2, c2] = whole_of(t)?;
        Some(RangeRef::new(CellRef::new(r1, c1), CellRef::new(r2, c2)))
    }

    /// A pivot table of `source` (`Sheet!A1:C9`, a table, a name) at `at` on the sheet `si`,
    /// with `change` made to it: its name and the command that undoes it.
    pub fn add_pivot(
        &mut self,
        si: usize,
        at: CellRef,
        source: &str,
        name: Option<&str>,
        change: &PivotChange,
    ) -> Result<(String, Command)> {
        self.check_sheet(si)?;
        let source = source_of(self, si, source)?;
        self.on_pivots(|book| {
            let (name, undo) = book
                .file
                .add_pivot_table(&NewPivotTable {
                    source,
                    sheet: si,
                    at: (at.col + 1, at.row + 1),
                    name: name.map(str::to_string).filter(|n| !n.trim().is_empty()),
                    japanese: true,
                })
                .map_err(|e| message(&e))?;
            if change.is_empty() {
                return Ok((name, undo));
            }
            match book.change_pivot(si, &name, change) {
                Ok(edit) => Ok((name, Command::Group(vec![edit, undo]))),
                Err(e) => {
                    let _ = book.file.run(undo);
                    Err(e)
                }
            }
        })
    }

    /// `change` made to the pivot table `name` of the sheet `si`: the command that undoes it.
    pub fn edit_pivot(&mut self, si: usize, name: &str, change: &PivotChange) -> Result<Command> {
        self.check_sheet(si)?;
        self.on_pivots(|book| book.change_pivot(si, name, change))
    }

    fn change_pivot(&mut self, si: usize, name: &str, change: &PivotChange) -> Result<Command> {
        let (t, _) = self.file.pivot_table(si, name).ok_or_else(|| {
            ras_i18n::trf!(
                "ピボットテーブル `{name}` はありません",
                "There is no pivot table `{name}`"
            )
        })?;
        // (The options of its cache: the caches as they were give them back.)
        if change.refresh_on_load.is_some() || change.auto_refresh.is_some() {
            let id = t.cache_id();
            let back = self.file.book_parts_now(&[BookPart::PivotCaches]);
            if let Some(cache) = self
                .file
                .pivot_caches_mut()
                .iter_mut()
                .find(|c| c.id() == id)
            {
                if let Some(on) = change.refresh_on_load {
                    cache.set_refresh_on_load(on);
                }
                if let Some(on) = change.auto_refresh {
                    cache.set_auto_refresh(on);
                }
            }
            let rest = PivotChange {
                refresh_on_load: None,
                auto_refresh: None,
                ..change.clone()
            };
            if rest.is_empty() {
                return Ok(back);
            }
            return match self.change_pivot(si, name, &rest) {
                Ok(edit) => Ok(Command::Group(vec![edit, back])),
                Err(e) => {
                    let _ = self.file.run(back);
                    Err(e)
                }
            };
        }
        let (t, cache) = self
            .file
            .pivot_table(si, name)
            .ok_or_else(|| message(&PivotError::NotFound))?;
        let (t, cache) = (t.clone(), cache.clone());
        let ja = japanese(&t);
        let edits = edits_of(&t, &cache, change, self)?;
        let first = self
            .file
            .edit_pivot_table(si, name, &edits, ja)
            .map_err(|e| message(&e))?;
        let name = change.rename.as_deref().unwrap_or(name);
        if change.show.is_empty() && change.page.is_empty() {
            return Ok(first);
        }
        let (t, cache) = self
            .file
            .pivot_table(si, name)
            .ok_or_else(|| message(&PivotError::NotFound))?;
        let items = item_edits(t, cache, change);
        let second = items.and_then(|edits| {
            self.file
                .edit_pivot_table(si, name, &edits, ja)
                .map_err(|e| message(&e))
        });
        match second {
            Ok(second) => Ok(Command::Group(vec![second, first])),
            Err(e) => {
                let _ = self.file.run(first);
                Err(e)
            }
        }
    }

    /// The pivot table `name` of the sheet `si` (None: every one of the sheet) refreshed
    /// from its source: the command that undoes it.
    pub fn refresh_pivot(&mut self, si: usize, name: Option<&str>) -> Result<Command> {
        self.check_sheet(si)?;
        let names: Vec<String> = match name {
            Some(n) => vec![n.to_string()],
            None => self
                .file
                .sheet(si)
                .map(|ws| {
                    ws.pivot_tables()
                        .iter()
                        .map(|t| t.name().to_string())
                        .collect()
                })
                .unwrap_or_default(),
        };
        self.on_pivots(|book| {
            let mut back = Vec::new();
            for n in &names {
                let ja = book
                    .file
                    .pivot_table(si, n)
                    .is_none_or(|(t, _)| japanese(t));
                match book.file.refresh_pivot_table(si, n, ja) {
                    Ok(c) => back.push(c),
                    Err(e) => {
                        back.reverse();
                        let _ = book.file.run(Command::Group(back));
                        return Err(message(&e));
                    }
                }
            }
            back.reverse();
            Ok(Command::Group(back))
        })
    }

    /// The caches refreshed when their sources change (自動更新), each with what its source
    /// holds now: to tell, after edits, which of them to refresh ([`Book::refresh_changed`]).
    /// Empty (and nothing read) when no cache is.
    pub fn auto_sources(&mut self) -> Vec<(u32, Vec<Value>)> {
        let ids: Vec<u32> = self
            .file
            .pivot_caches()
            .iter()
            .filter(|c| c.auto_refresh() == Some(true) && c.enable_refresh())
            .map(PivotCache::id)
            .collect();
        ids.into_iter()
            .filter_map(|id| Some((id, self.source_values(id)?)))
            .collect()
    }

    /// The values of the cells of the source of the cache `id`, row by row.
    fn source_values(&mut self, id: u32) -> Option<Vec<Value>> {
        let (si, [c1, r1, c2, r2]) = self.file.pivot_source_area(id)?;
        let mut out = Vec::new();
        for r in r1..=r2 {
            for c in c1..=c2 {
                out.push(self.value(si, CellRef::new(r - 1, c - 1)));
            }
        }
        // (Its size too: a row added to a table is a change.)
        out.push(Value::Number(f64::from(r2 - r1)));
        out.push(Value::Number(f64::from(c2 - c1)));
        Some(out)
    }

    /// The caches of `before` ([`Book::auto_sources`]) whose sources hold other values now
    /// refreshed, with their pivot tables: the command that undoes it (None: none was).
    /// A cache that cannot be refreshed now (its source gone, emptied) stays as it is, as
    /// Excel leaves it.
    pub fn refresh_changed(&mut self, before: Vec<(u32, Vec<Value>)>) -> Option<Command> {
        let mut back = Vec::new();
        for (id, was) in before {
            if self.source_values(id).is_some_and(|now| now == was) {
                continue;
            }
            if let Some(c) = self.refresh_cache(id) {
                back.push(c);
            }
        }
        back.reverse();
        (!back.is_empty()).then_some(Command::Group(back))
    }

    /// Refreshes the caches to be refreshed when the workbook is opened (ファイルを開くときに
    /// データを更新する, `RefreshOnFileOpen`), as Excel does when it opens the file: whether one
    /// was.
    pub fn refresh_on_load(&mut self) -> bool {
        let ids: Vec<u32> = self
            .file
            .pivot_caches()
            .iter()
            .filter(|c| c.refresh_on_load() && c.enable_refresh())
            .map(PivotCache::id)
            .collect();
        let mut any = false;
        for id in ids {
            any |= self.refresh_cache(id).is_some();
        }
        any
    }

    /// Refreshes the cache `id` and lays out its pivot tables again: the command that undoes
    /// it (None: it has no pivot table, or it could not be refreshed).
    fn refresh_cache(&mut self, id: u32) -> Option<Command> {
        let japanese = (0..self.file.sheet_collection().len()).find_map(|si| {
            let ws = self.file.sheet(si).ok()?;
            let t = ws.pivot_tables().iter().find(|t| t.cache_id() == id)?;
            Some(japanese(t))
        })?;
        self.on_pivots(|book| {
            book.file
                .refresh_pivot_cache(id, japanese)
                .map_err(|e| message(&e))
        })
        .ok()
    }

    /// The pivot table `name` of the sheet `si` deleted (its cells emptied): the command that
    /// undoes it.
    pub fn delete_pivot(&mut self, si: usize, name: &str) -> Result<Command> {
        self.check_sheet(si)?;
        self.on_pivots(|book| {
            book.file
                .remove_pivot_table(si, name)
                .map_err(|e| message(&e))
        })
    }
}

/// Whether the field `f` of `cache` holds nothing but numbers, dates and blanks (its shared
/// items, or the values of its records).
fn numbers_only(cache: &PivotCache, f: usize) -> bool {
    use umya_spreadsheet::structs::pivot::PivotValue as V;
    let plain = |v: &V| matches!(v, V::Number(_) | V::Date(_) | V::Missing);
    match cache.records() {
        Some(records) => records.iter().all(|r| plain(&cache.value(r, f))),
        None => cache
            .fields()
            .get(f)
            .is_some_and(|c| c.items().iter().all(|i| plain(i.value()))),
    }
}

/// The cells of a pivot table with its filters above it (`[row, col, row, col]` from 0): from
/// the cell it was put at to the last of the table, the filters two columns wide.
fn whole_of(t: &PivotTable) -> Option<[u32; 4]> {
    let (_, (c2, r2)) = t.location().bounds()?;
    let (c1, r1) = t.anchor();
    let c2 = if t.location().page_rows() > 0 {
        c2.max(c1 + 1)
    } else {
        c2
    };
    Some([r1 - 1, c1 - 1, r2 - 1, c2 - 1])
}

/// What a pivot table is and shows, as `pivots` gives it.
fn pivot_json(t: &PivotTable, cache: &PivotCache, file: &umya_spreadsheet::Workbook) -> Json {
    let ja = japanese(t);
    let values_name = if ja { "Σ 値" } else { "Σ Values" };
    let name_of = |f: i32| -> String {
        if f == DATA_FIELD {
            values_name.to_string()
        } else {
            t.field_name(cache, usize::try_from(f).unwrap_or(0))
        }
    };
    let rows: Vec<String> = t.row_fields().iter().map(|&f| name_of(f)).collect();
    let columns: Vec<String> = t.col_fields().iter().map(|&f| name_of(f)).collect();
    let filters: Vec<Json> = t
        .page_fields()
        .iter()
        .map(|p| {
            let f = usize::try_from(p.field()).unwrap_or(0);
            let items = t.item_texts(cache, f, ja);
            json!({
                "field": t.field_name(cache, f),
                "item": p.item().and_then(|i| items.get(i as usize)).map(|(s, _)| s.clone()),
            })
        })
        .collect();
    let values: Vec<Json> = t
        .data_fields()
        .iter()
        .enumerate()
        .map(|(i, d)| {
            json!({
                "name": t.data_field_name(cache, i, ja),
                "field": t.field_name(cache, d.field() as usize),
                "function": function_name(d.function()),
                // (The code of its format, as `values` takes it; None: General.)
                "numberFormat": d
                    .number_format_id()
                    .filter(|&id| id != 0)
                    .and_then(|id| file.number_format_code(id)),
            })
        })
        .collect();
    let fields: Vec<Json> = cache
        .fields()
        .iter()
        .enumerate()
        .map(|(i, f)| {
            let p = t.fields().get(i);
            let place = match p.and_then(|p| p.axis()) {
                Some(umya_spreadsheet::structs::pivot::PivotAxis::Row) => "row",
                Some(umya_spreadsheet::structs::pivot::PivotAxis::Column) => "column",
                Some(umya_spreadsheet::structs::pivot::PivotAxis::Page) => "filter",
                _ => "hidden",
            };
            let items = t.item_texts(cache, i, ja);
            json!({
                "name": t.field_name(cache, i),
                "sourceName": f.name(),
                "place": place,
                "values": p.is_some_and(|p| p.is_data_field()),
                "items": items.iter().map(|(s, _)| s).collect::<Vec<_>>(),
                "hidden": items.iter().filter(|(_, h)| *h).map(|(s, _)| s).collect::<Vec<_>>(),
                "subtotals": p.is_none_or(|p| p.subtotals()),
                "sort": p.map_or("manual", |p| p.sort()),
                "grouped": f.is_grouped() || f.formula().is_some(),
                // (Only numbers, dates or blanks: summed when it is checked, as Excel does.)
                "numbers": numbers_only(cache, i),
            })
        })
        .collect();
    let style = t.style();
    // (Its cells from 0, `[row, col, row, col]`: of the table, and with its filters above it.)
    let cells = t
        .location()
        .bounds()
        .map(|((c1, r1), (c2, r2))| [r1 - 1, c1 - 1, r2 - 1, c2 - 1]);
    let whole = whole_of(t);
    json!({
        "name": t.name(),
        "range": t.location().area(),
        "cells": cells,
        "whole": whole,
        "source": cache.source().text(),
        "cacheId": t.cache_id(),
        "refreshOnLoad": cache.refresh_on_load(),
        "autoRefresh": cache.auto_refresh() == Some(true),
        "fields": fields,
        "rows": rows,
        "columns": columns,
        "filters": filters,
        "values": values,
        "layout": t.layout_form(),
        "style": style.map(|s| s.name()),
        "rowGrandTotals": t.row_grand_totals(),
        "columnGrandTotals": t.col_grand_totals(),
        "valuesOnRows": t.data_on_rows(),
        "japanese": ja,
        "firstHeaderRow": t.location().first_header_row(),
        "firstDataRow": t.location().first_data_row(),
        "firstDataCol": t.location().first_data_col(),
        "pageRows": t.location().page_rows(),
        "styleShows": style.map(|s| json!({
            "rowHeaders": s.show_row_headers(),
            "columnHeaders": s.show_col_headers(),
            "rowStripes": s.show_row_stripes(),
            "columnStripes": s.show_col_stripes(),
            "lastColumn": s.show_last_column(),
        })),
    })
}

/// A change of a pivot table as JSON gives it (the keys of the `pivot` and `pivotEdit` edits,
/// and of the bridge of scripts).
pub fn change_of(o: &Json) -> Result<PivotChange> {
    let names = |key: &str| -> Result<Option<Vec<String>>> {
        match o.get(key) {
            None | Some(Json::Null) => Ok(None),
            Some(Json::Array(a)) => a
                .iter()
                .map(|v| {
                    v.as_str().map(str::to_string).ok_or_else(|| {
                        ras_i18n::trf!(
                            "`{key}` にはフィールドの名前を並べてください",
                            "`{key}` must list names of fields"
                        )
                    })
                })
                .collect::<Result<Vec<_>>>()
                .map(Some),
            Some(Json::String(s)) => Ok(Some(vec![s.clone()])),
            Some(_) => Err(ras_i18n::trf!(
                "`{key}` にはフィールドの名前を並べてください",
                "`{key}` must list names of fields"
            )),
        }
    };
    let map = |key: &str| -> Vec<(String, Json)> {
        o.get(key)
            .and_then(Json::as_object)
            .map(|m| m.iter().map(|(k, v)| (k.clone(), v.clone())).collect())
            .unwrap_or_default()
    };
    let values = match o.get("values") {
        None | Some(Json::Null) => None,
        Some(Json::Array(a)) => Some(
            a.iter()
                .map(|v| match v {
                    Json::String(f) => Ok(ValueSpec {
                        field: f.clone(),
                        function: "sum".into(),
                        name: None,
                        format: None,
                    }),
                    Json::Object(m) => Ok(ValueSpec {
                        field: m
                            .get("field")
                            .and_then(Json::as_str)
                            .ok_or_else(|| {
                                ras_i18n::tr!(
                                    "値フィールドに `field` がありません",
                                    "A value field has no `field`"
                                )
                                .to_string()
                            })?
                            .to_string(),
                        function: m
                            .get("function")
                            .and_then(Json::as_str)
                            .unwrap_or("sum")
                            .to_string(),
                        name: m.get("name").and_then(Json::as_str).map(str::to_string),
                        format: m.get("format").and_then(Json::as_str).map(str::to_string),
                    }),
                    _ => Err(ras_i18n::tr!(
                        "`values` にはフィールドの名前か {field, function, name, format} を並べてください",
                        "`values` must list names of fields or {field, function, name, format}"
                    )
                    .to_string()),
                })
                .collect::<Result<Vec<_>>>()?,
        ),
        Some(_) => {
            return Err(ras_i18n::tr!(
                "`values` にはフィールドの名前か {field, function, name, format} を並べてください",
                "`values` must list names of fields or {field, function, name, format}"
            )
            .to_string());
        }
    };
    let mut show = Vec::new();
    for (k, v) in map("show") {
        show.push((
            k,
            match v {
                Json::Null => None,
                Json::Array(a) => Some(
                    a.iter()
                        .map(|i| match i {
                            Json::String(s) => s.clone(),
                            other => other.to_string(),
                        })
                        .collect(),
                ),
                _ => {
                    return Err(ras_i18n::tr!(
                        "`show` の値はアイテムの並びか null です",
                        "The values of `show` are lists of items or null"
                    )
                    .to_string());
                }
            },
        ));
    }
    let page = map("filter")
        .into_iter()
        .map(|(k, v)| {
            let item = match v {
                Json::Null => None,
                Json::String(s) => Some(s),
                other => Some(other.to_string()),
            };
            (k, item)
        })
        .collect();
    let subtotals = map("subtotals")
        .into_iter()
        .filter_map(|(k, v)| Some((k, v.as_bool()?)))
        .collect();
    let sort = map("sort")
        .into_iter()
        .filter_map(|(k, v)| Some((k, v.as_str()?.to_string())))
        .collect();
    let grand_totals = o.get("grandTotals").map(|g| match g {
        Json::Bool(b) => (Some(*b), Some(*b)),
        _ => (
            g.get("rows").and_then(Json::as_bool),
            g.get("columns").and_then(Json::as_bool),
        ),
    });
    let text = |key: &str| o.get(key).and_then(Json::as_str).map(str::to_string);
    Ok(PivotChange {
        rows: names("rows")?,
        columns: names("columns")?,
        filters: names("filters")?,
        values,
        show,
        page,
        subtotals,
        sort,
        grand_totals,
        layout: text("layout"),
        style: o
            .get("style")
            .map(|s| s.as_str().unwrap_or_default().to_string()),
        rename: text("rename").filter(|n| !n.trim().is_empty()),
        refresh_on_load: o.get("refreshOnLoad").and_then(Json::as_bool),
        auto_refresh: o.get("autoRefresh").and_then(Json::as_bool),
    })
}
