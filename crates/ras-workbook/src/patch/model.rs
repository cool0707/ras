//! Edits of a workbook made on umya-spreadsheet's model ([`Book`]) and written by it, as
//! `ras book edit` makes them (`apply`): the edits of the cells, of the rows and the columns that
//! the stand-in makes itself (`run`), and the others.

use gridcraft_core::{CellRef, RangeRef};

use super::names::{self, NameChange};
use super::tabs::Protect;
use super::{
    BookProtect, BreakChange, LinkAction, MAX_COLS, Op, OutlineChange, Result, ViewMode, colour,
    run, sheet_index,
};
use crate::book::{Book, FILTER_DATABASE, Val};

/// The names changed as "名前の管理" changes them; a renamed one is followed by the formulas
/// that use it.
fn name(book: &mut Book, change: &NameChange) -> Result<()> {
    let change = &names::builtin(change);
    let index = |book: &Book, scope: &Option<String>| -> Result<Option<usize>> {
        scope.as_deref().map(|s| sheet_index(book, s)).transpose()
    };
    let missing = |n: &str| ras_i18n::trf!("名前 `{n}` がありません", "There is no name `{n}`");
    match change {
        NameChange::Delete { name, scope } => {
            let at = book
                .name_index(name, index(book, scope)?)
                .ok_or_else(|| missing(name))?;
            book.remove_name_at(at);
        }
        NameChange::Define { old, new } => {
            let name = new.name.trim();
            let text = names::checked(new)?;
            let was = match old {
                Some((n, s)) => Some(
                    book.name_index(n, index(book, s)?)
                        .ok_or_else(|| missing(n))?,
                ),
                // A sheet's print area (Excel's own name) is set again, as `PageSetup` does.
                None if name.starts_with("_xlnm.") => {
                    book.name_index(name, index(book, &new.scope)?)
                }
                None => None,
            };
            let scope = match was {
                Some(i) => book.name_scope(i),
                None => index(book, &new.scope)?,
            };
            if let Some(other) = book.name_index(name, scope)
                && was != Some(other)
            {
                return Err(ras_i18n::trf!(
                    "名前 `{name}` は既に存在します。一意の名前を入力してください",
                    "The name `{name}` already exists. Enter a unique name"
                ));
            }
            if book.all_table_names().contains(&name.to_lowercase()) {
                return Err(ras_i18n::trf!(
                    "名前 `{name}` は既にテーブルの名前に使われています",
                    "The name `{name}` is already used by a table"
                ));
            }
            book.put_name(was, name, scope, &text, &new.comment);
            // Renamed: the formulas that use it follow, as Excel has them.
            if let Some((old, _)) = old
                && old != name
            {
                book.rename_name_uses(old, name, scope);
            }
        }
    }
    Ok(())
}

/// A sheet added, copied, removed or renamed from its tab (its code name too), as `ras-ovba`
/// does it on a file ([`ras_ovba::edit_sheet_bytes`]), refused as it refuses it: the sheets are
/// found by their names or their code names, and the document modules of the VBA project
/// follow them.
fn sheet(book: &mut Book, edit: &ras_ovba::SheetEdit) -> Result<()> {
    use ras_ovba::{Place, SheetEdit, SheetError, valid_code_name, valid_sheet_name};
    let same = |a: &str, b: &str| a.to_lowercase() == b.to_lowercase();
    if book.project_protected() {
        return Err(ras_i18n::tr!(
            "VBA プロジェクトがロックされているため、シートを変更できません",
            "The VBA project is locked, so the sheets cannot be changed"
        )
        .to_string());
    }
    // (Written down first: another sheet coming or going would change them.)
    book.pin_code_names();
    let modules = book.project_modules();
    let find = |book: &Book, wanted: &str| -> Result<usize> {
        (0..book.sheet_count())
            .find(|&si| book.sheet_name(si).is_some_and(|n| same(n, wanted)))
            .or_else(|| {
                (0..book.sheet_count())
                    .find(|&si| book.code_name(si).is_some_and(|c| same(&c, wanted)))
            })
            .ok_or_else(|| SheetError::NotFound(wanted.to_string()).message())
    };
    let check_name = |book: &Book, name: &str, but: Option<usize>| -> Result<()> {
        if !valid_sheet_name(name) {
            return Err(SheetError::BadName(name.to_string()).message());
        }
        let taken = (0..book.sheet_count())
            .any(|si| Some(si) != but && book.sheet_name(si).is_some_and(|n| same(n, name)));
        if taken {
            return Err(SheetError::NameTaken(name.to_string()).message());
        }
        Ok(())
    };
    // The code names in use: those of the sheets and the workbook, and the modules (but the
    // sheet `but`'s own).
    let code_taken = |book: &Book, code: &str, but: Option<usize>| -> bool {
        let own = but.and_then(|si| book.code_name(si));
        std::iter::once(book.workbook_code_name())
            .chain((0..book.sheet_count()).filter_map(|si| book.code_name(si)))
            .chain(modules.iter().cloned())
            .any(|c| same(&c, code) && !own.as_deref().is_some_and(|o| same(o, &c)))
    };
    let check_code = |book: &Book, code: &str, but: Option<usize>| -> Result<()> {
        if !valid_code_name(code) {
            return Err(SheetError::BadCodeName(code.to_string()).message());
        }
        if code_taken(book, code, but) {
            return Err(SheetError::CodeNameTaken(code.to_string()).message());
        }
        Ok(())
    };
    let code_of = |book: &Book, given: &Option<String>| -> Result<String> {
        match given {
            Some(c) => check_code(book, c, None).map(|()| c.clone()),
            None => Ok((1..)
                .map(|n| format!("Sheet{n}"))
                .find(|c| !code_taken(book, c, None))
                .unwrap_or_default()),
        }
    };
    let place_of = |book: &Book, place: &Place| -> Result<usize> {
        Ok(match place {
            Place::End => book.sheet_count(),
            Place::Before(s) => find(book, s)?,
            Place::After(s) => find(book, s)? + 1,
        })
    };
    let mut rename = None;
    match edit {
        SheetEdit::Add {
            name,
            code_name,
            place,
        } => {
            check_name(book, name, None)?;
            let code = code_of(book, code_name)?;
            let at = place_of(book, place)?;
            let si = book.add_sheet(at, Some(name))?;
            book.set_code_name(si, &code)?;
        }
        SheetEdit::Copy {
            sheet,
            name,
            code_name,
            place,
        } => {
            let from = find(book, sheet)?;
            if let Some(name) = name {
                check_name(book, name, None)?;
            }
            let code = code_of(book, code_name)?;
            let at = match place {
                Some(p) => place_of(book, p)?,
                None => from + 1,
            };
            let si = book.copy_sheet(from, at)?;
            if let Some(name) = name {
                book.rename_sheet(si, name)?;
            }
            book.set_code_name(si, &code)?;
        }
        SheetEdit::Remove { sheet } => {
            let si = find(book, sheet)?;
            if !(0..book.sheet_count()).any(|i| i != si && book.visible(i) == -1) {
                return Err(SheetError::LastVisibleSheet.message());
            }
            book.delete_sheet(si)?;
        }
        SheetEdit::Rename {
            sheet,
            name,
            code_name,
        } => {
            let si = find(book, sheet)?;
            if let Some(name) = name {
                check_name(book, name, Some(si))?;
            }
            if let Some(code) = code_name {
                check_code(book, code, Some(si))?;
            }
            if let Some(name) = name {
                book.rename_sheet(si, name)?;
            }
            if let Some(code) = code_name {
                let old = book.code_name(si).unwrap_or_default();
                book.set_code_name(si, code)?;
                if old != *code {
                    rename = Some((old, code.clone()));
                }
            }
        }
    }
    book.project_follows_sheets(rename)
}

/// Makes the edits `ops` on `book`, in order. An input rule (`validate`) is checked against the
/// rules the workbook has.
pub fn edit_book(book: &mut Book, ops: &[Op]) -> Result<()> {
    // (The pivot caches refreshed when their sources change, 自動更新: what their sources
    // hold before the edits.)
    let watched = book.auto_sources();
    // (What they add, controls and notes, has the default fonts of the workbook's language.)
    super::as_japanese(super::japanese(book), || {
        let (mut written, mut moved) = (Vec::new(), None);
        for op in ops {
            // (Rows and columns inserted and deleted move the objects themselves.)
            let lines = matches!(op, Op::Insert { .. } | Op::Delete { .. } | Op::Table { .. });
            let placed = if lines {
                Vec::new()
            } else {
                placed_by_sizes(book)
            };
            edit_one(book, op, &mut written, &mut moved)?;
            place_again(book, placed);
        }
        book.refresh_changed(watched);
        Ok(())
    })
}

/// The sheets whose drawings have objects that do not size with the cells (`editAs` absolute
/// or oneCell), with the sizes of their rows and columns: where they go again when the sizes
/// change ([`place_again`]).
pub(super) fn placed_by_sizes(book: &Book) -> Vec<(usize, crate::book::view::Sizes)> {
    use umya_spreadsheet::structs::drawing::spreadsheet::{DrawingAnchor, EditAsValues};
    (0..book.sheet_count())
        .filter(|&si| {
            book.workbook().sheet(si).is_ok_and(|ws| {
                ws.worksheet_drawing().anchors().any(|a| {
                    matches!(a, DrawingAnchor::Two(t)
                        if !matches!(t.edit_as(), EditAsValues::TwoCell))
                })
            })
        })
        .filter_map(|si| Some((si, book.sizes(si)?)))
        .collect()
}

/// The objects of [`placed_by_sizes`] placed again as Excel places them when the rows and
/// columns of their sheets changed their sizes: the sheets whose objects moved.
pub(super) fn place_again(
    book: &mut Book,
    placed: Vec<(usize, crate::book::view::Sizes)>,
) -> Vec<usize> {
    let mut moved = Vec::new();
    for (si, was) in placed {
        let Some(now) = book.sizes(si).filter(|now| *now != was) else {
            continue;
        };
        if let Some(d) = book.drawing_mut(si) {
            d.keep_placed(&was.to_drawing(), &now.to_drawing());
            moved.push(si);
        }
    }
    moved
}

/// [`edit_book`] of one edit.
fn edit_one(
    book: &mut Book,
    op: &Op,
    written: &mut Vec<(usize, RangeRef)>,
    moved: &mut Option<(usize, gridcraft_formula::adjust::Edit)>,
) -> Result<()> {
    {
        if let Op::Validate { sheet, range } = op {
            let si = sheet_index(book, sheet)?;
            let rules = book.validation_rules(si);
            if let Some(message) = book.refused(si, &rules, *range) {
                return Err(message);
            }
            return Ok(());
        }
        match op {
            Op::Name { change } => name(book, change)?,
            Op::Sheet { edit } => sheet(book, edit)?,
            // The objects drawn over the sheet, as the model's edits of the objects make them.
            Op::Shape { sheet, .. }
            | Op::Picture { sheet, .. }
            | Op::Object { sheet, .. }
            | Op::Duplicate { sheet, .. }
            | Op::Control { sheet, .. }
            | Op::ActiveX { sheet, .. }
            | Op::Chart { sheet, .. } => {
                let si = sheet_index(book, sheet)?;
                book.edit_object_ops(si, std::slice::from_ref(op))?;
            }
            Op::Table {
                sheet,
                range,
                header,
                name,
            } => {
                // The cells first (the row of headings inserted, the headings made texts), then
                // the table over them.
                let (ops, range) = super::insert::table_cells_on(book, sheet, *range, *header)?;
                edit_book(book, &ops)?;
                super::insert::table_on_model(book, sheet, range, name.as_deref())?;
            }
            Op::TableResize {
                sheet,
                table,
                range,
            } => super::insert::table_resize_on_model(book, sheet, table, *range)?,
            Op::Pivot {
                sheet,
                at,
                source,
                name,
                change,
            } => {
                let si = sheet_index(book, sheet)?;
                book.add_pivot(si, *at, source, name.as_deref(), change)?;
            }
            Op::PivotEdit {
                sheet,
                table,
                change,
            } => {
                let si = sheet_index(book, sheet)?;
                book.edit_pivot(si, table, change)?;
            }
            Op::PivotRefresh { sheet, table } => {
                let si = sheet_index(book, sheet)?;
                book.refresh_pivot(si, table.as_deref())?;
            }
            Op::PivotDelete { sheet, table } => {
                let si = sheet_index(book, sheet)?;
                book.delete_pivot(si, table)?;
            }
            Op::Link {
                sheet,
                range,
                link,
                exact,
            } => {
                if range.count() > 1_000_000 {
                    return Err(ras_i18n::tr!(
                        "リンクを付ける範囲が大きすぎます",
                        "The range to link is too large"
                    )
                    .into());
                }
                let si = sheet_index(book, sheet)?;
                let link = link.as_ref().map(|l| {
                    let mut h = umya_spreadsheet::Hyperlink::default();
                    h.set_url(l.target.as_str())
                        .set_location(l.location)
                        .set_display(l.display.as_str())
                        .set_tooltip(ras_ovba::xml::encode_xstring(&l.tip));
                    h
                });
                book.link_range(si, *range, link, *exact)?;
            }
            Op::Phonetic {
                sheet,
                range,
                visible,
                readings,
                kind,
                alignment,
                font,
            } => {
                let si = sheet_index(book, sheet)?;
                if kind.is_some() || alignment.is_some() || font.is_some() {
                    book.set_phonetic_shown_in(si, *range, *kind, *alignment, font.as_ref())?;
                }
                if let Some(readings) = readings {
                    book.edit_readings(si, range.start, readings)?;
                }
                if let Some(on) = visible {
                    book.set_phonetic_visible(si, *range, *on)?;
                }
            }
            Op::Note {
                sheet,
                at,
                text,
                author,
            } => {
                let si = sheet_index(book, sheet)?;
                book.edit_note(si, *at, text.as_deref(), author)?;
            }
            Op::Validation {
                sheet,
                ranges,
                rule,
            } => {
                let si = sheet_index(book, sheet)?;
                book.set_validation(si, ranges, rule.as_ref())?;
            }
            Op::TabColor { sheet, color } => {
                let si = sheet_index(book, sheet)?;
                let color = color.as_deref().map(colour).transpose()?;
                book.set_tab_color(si, color);
            }
            Op::SheetVisible { sheet, visible } => {
                let si = sheet_index(book, sheet)?;
                book.set_visible(si, if *visible { -1 } else { 0 })?;
            }
            Op::MoveSheet { sheet, before } => {
                let from = sheet_index(book, sheet)?;
                // (Before the sheet `before`: where it is once this one is taken out.)
                let to = match before {
                    Some(b) => {
                        let b = sheet_index(book, b)?;
                        if from < b { b - 1 } else { b }
                    }
                    None => book.sheet_count() - 1,
                };
                book.move_sheet(from, to)?;
            }
            Op::PrintArea { sheet, areas } => {
                let si = sheet_index(book, sheet)?;
                let address: Vec<String> = areas.iter().map(|r| r.to_string()).collect();
                book.set_print_area(si, &address.join(","))?;
            }
            Op::PageSetup { sheet, change } => {
                let si = sheet_index(book, sheet)?;
                book.set_page_setup(si, change)?;
            }
            Op::PageBreak { sheet, change } => {
                let si = sheet_index(book, sheet)?;
                page_break(book, si, change)?;
            }
            Op::Protect { sheet, change } => {
                let si = sheet_index(book, sheet)?;
                match change {
                    Protect::On { password, allow } => book.protect_sheet(si, password, allow)?,
                    Protect::Off { password } => book.unprotect_sheet(si, password)?,
                }
            }
            Op::Calculation { change } => change.apply(book)?,
            Op::Calculate => book.recalculate(),
            Op::ProtectWorkbook { change } => match change {
                BookProtect::On { password } => book.protect_book(password),
                BookProtect::Off { password } => book.unprotect_book(password)?,
            },
            Op::Freeze { sheet, at } => {
                let si = sheet_index(book, sheet)?;
                freeze(book, si, *at)?;
            }
            Op::Split { sheet, at } => {
                let si = sheet_index(book, sheet)?;
                split(book, si, *at)?;
            }
            Op::View { sheet, change } => {
                let si = sheet_index(book, sheet)?;
                if let Some(z) = change.zoom.filter(|z| !(10..=400).contains(z)) {
                    return Err(ras_i18n::trf!(
                        "表示倍率 {z} は指定できません（10 から 400）",
                        "The zoom {z} is not allowed (10 to 400)"
                    ));
                }
                if let Some(mode) = change.mode {
                    let n = match mode {
                        ViewMode::Normal => 1.0,
                        ViewMode::PageBreakPreview => 2.0,
                        ViewMode::PageLayout => 3.0,
                    };
                    book.set_window(si, "view", &[Val::Num(n)])?;
                }
                if let Some(z) = change.zoom {
                    book.set_window(si, "zoom", &[Val::Num(f64::from(z))])?;
                }
                if let Some(on) = change.gridlines {
                    book.set_window(si, "gridlines", &[Val::Bool(on)])?;
                }
                if let Some(on) = change.headings {
                    book.set_window(si, "headings", &[Val::Bool(on)])?;
                }
            }
            Op::Outline {
                sheet,
                change: OutlineChange::Summary { below, right },
            } => {
                let si = sheet_index(book, sheet)?;
                book.set_outline_summary(si, *below, *right)?;
            }
            Op::Macro {
                sheet,
                object,
                shape,
                name,
            } => {
                // (The edit of the object that runs it, as the model's edits of the objects make it.)
                let si = sheet_index(book, sheet)?;
                let mut edit = serde_json::json!({ "op": "object", "macro": name });
                if !object.is_empty() {
                    edit["name"] = object.as_str().into();
                }
                if let Some(s) = shape {
                    edit["shape"] = s.0.into();
                }
                // (Refused as the file refuses it: no such object, or one that runs none, a group.)
                book.edit_objects(si, &edit).map_err(|_| {
                    ras_i18n::trf!(
                        "シート `{sheet}` に、マクロを登録できるオブジェクト `{}` がありません",
                        "The sheet `{sheet}` has no object `{}` that a macro can be assigned to",
                        if object.is_empty() {
                            shape.map(|s| format!("_x0000_s{s}")).unwrap_or_default()
                        } else {
                            object.to_string()
                        }
                    )
                })?;
            }
            Op::Conditional {
                sheet,
                ranges,
                rule,
            } => {
                let si = sheet_index(book, sheet)?;
                book.put_conditional(si, ranges, rule.as_ref())?;
            }
            Op::ConditionalRules { sheet, rules } => {
                let si = sheet_index(book, sheet)?;
                book.manage_conditions(si, rules)?;
            }
            Op::ExternalLink {
                action,
                link,
                to,
                folder,
            } => {
                if let Some(dir) = folder {
                    book.set_folder(dir);
                }
                match action {
                    LinkAction::Break => book.break_link(link)?,
                    LinkAction::Change => book.change_link(link, to)?,
                    LinkAction::Update => book.update_link(Some(link))?,
                }
            }
            Op::Comment {
                sheet,
                at,
                change,
                author,
                date,
            } => {
                let si = sheet_index(book, sheet)?;
                book.edit_thread(si, *at, change, author.as_deref(), date.as_deref())?;
            }
            Op::ShowAll { sheet } => {
                let si = sheet_index(book, sheet)?;
                // (The rows of a list an advanced filter filtered in place show again.)
                let list = book.advanced_list(si).filter(|l| l.height() > 1);
                run(book, op, written, moved)?;
                if let Some(list) = list {
                    let shown = Op::Hide {
                        sheet: sheet.clone(),
                        range: RangeRef::new(
                            CellRef::new(list.start.row + 1, 0),
                            CellRef::new(list.end.row, MAX_COLS - 1),
                        ),
                        columns: false,
                        hidden: false,
                    };
                    run(book, &shown, written, moved)?;
                }
                book.set_filter_mode(si, false);
            }
            Op::AdvancedFilter {
                sheet,
                list,
                criteria,
                copy_to,
                ..
            } => {
                let si = sheet_index(book, sheet)?;
                let list = super::advanced_list_of(book, si, *list);
                run(book, op, written, moved)?;
                // The names Excel gives the list, the criteria and where the rows went; the
                // sheet filtered in place is in filter mode.
                book.put_own_name(si, FILTER_DATABASE, Some((si, vec![list])), true);
                if let Some((on, r)) = criteria {
                    let on = sheet_index(book, on)?;
                    book.put_own_name(si, "_xlnm.Criteria", Some((on, vec![*r])), false);
                }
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
                        let on = sheet_index(book, on)?;
                        book.put_own_name(on, "_xlnm.Extract", Some((on, vec![first])), false);
                    }
                    None => book.set_filter_mode(si, true),
                }
            }
            Op::Format { sheet, range, set } if set.iter().any(|(k, _)| k == "style") => {
                // A cell style: Hyperlink added to the workbook's styles when it has none.
                let mut set = set.clone();
                for (key, value) in &mut set {
                    if key != "style" {
                        continue;
                    }
                    let (k, id) = match value.as_str() {
                        Some("Hyperlink") => ("hyperlinkXf", book.hyperlink_style()),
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
                let op = Op::Format {
                    sheet: sheet.clone(),
                    range: *range,
                    set,
                };
                run(book, &op, written, moved)?;
            }
            op => run(book, op, written, moved)?,
        }
    }
    Ok(())
}

/// ページ レイアウト > 改ページ on sheet `si`.
fn page_break(book: &mut Book, si: usize, change: &BreakChange) -> Result<()> {
    let has = |book: &Book, columns: bool, at: u32| {
        book.workbook().sheet(si).is_ok_and(|ws| {
            let list = if columns {
                ws.column_breaks().break_list()
            } else {
                ws.row_breaks().break_list()
            };
            list.iter().any(|b| b.id() == at)
        })
    };
    match change {
        // (A break there already, set by hand or not, stays as it is.)
        BreakChange::Insert(at) => {
            if at.row > 0 && !has(book, false, at.row) {
                book.set_page_break(si, false, at.row, true)?;
            }
            if at.col > 0 && !has(book, true, at.col) {
                book.set_page_break(si, true, at.col, true)?;
            }
        }
        BreakChange::Remove(at) => {
            book.set_page_break(si, false, at.row, false)?;
            book.set_page_break(si, true, at.col, false)?;
        }
        BreakChange::Reset => book.reset_page_breaks(si)?,
        BreakChange::Move { columns, from, to } => {
            book.move_page_break(si, *columns, *from, *to)?
        }
        BreakChange::Edit {
            columns,
            remove,
            add,
        } => {
            let manual: Vec<u32> = book
                .workbook()
                .sheet(si)
                .map(|ws| {
                    let list = if *columns {
                        ws.column_breaks().break_list()
                    } else {
                        ws.row_breaks().break_list()
                    };
                    list.iter()
                        .filter(|b| b.manual_page_break())
                        .map(|b| b.id())
                        .collect()
                })
                .unwrap_or_default();
            for at in remove.iter().filter(|at| manual.contains(at)) {
                book.set_page_break(si, *columns, *at, false)?;
            }
            for at in add {
                book.set_page_break(si, *columns, *at, true)?;
            }
        }
    }
    Ok(())
}

/// The rows above `at` and the columns to its left frozen on sheet `si` (None, or A1: none),
/// the sheet shown from A1 and `at` the active cell, as Excel's ウィンドウ枠の固定 leaves it.
fn freeze(book: &mut Book, si: usize, at: Option<CellRef>) -> Result<()> {
    let at = at.filter(|a| a.row > 0 || a.col > 0);
    book.set_window(si, "freeze", &[Val::Num(0.0), Val::Num(0.0)])?;
    // (Frozen at a split, the panes went back to the split.)
    book.set_split(si, 0.0, 0.0, false)?;
    book.set_window(si, "scroll", &[Val::Num(1.0), Val::Num(1.0)])?;
    let Some(at) = at else {
        return Ok(());
    };
    book.set_window(
        si,
        "freeze",
        &[Val::Num(f64::from(at.row)), Val::Num(f64::from(at.col))],
    )?;
    let (r, c) = (f64::from(at.row + 1), f64::from(at.col + 1));
    book.set_window(si, "select", &[r, c, r, c, r, c].map(Val::Num))
}

/// The window of sheet `si` split (not frozen) above and to the left of `at`, counted from
/// the top left cell shown (None, or that cell: not split). Frozen panes go: the window is
/// shown from where it was scrolled to above them.
fn split(book: &mut Book, si: usize, at: Option<CellRef>) -> Result<()> {
    let w = book.window_of(si)?;
    let n = |k: &str| w[k].as_u64().unwrap_or(1).max(1) as u32 - 1;
    let (top_row, top_col) = if w["frozen"] == true {
        (
            n("scrollRow").saturating_sub(w["splitRow"].as_u64().unwrap_or(0) as u32),
            n("scrollColumn").saturating_sub(w["splitColumn"].as_u64().unwrap_or(0) as u32),
        )
    } else {
        (n("scrollRow"), n("scrollColumn"))
    };
    let (rows, cols) = match at {
        Some(a) => (a.row.saturating_sub(top_row), a.col.saturating_sub(top_col)),
        None => (0, 0),
    };
    if w["frozen"] == true {
        book.set_window(si, "freeze", &[Val::Num(0.0), Val::Num(0.0)])?;
        book.set_window(
            si,
            "scroll",
            &[
                Val::Num(f64::from(top_row + 1)),
                Val::Num(f64::from(top_col + 1)),
            ],
        )?;
    }
    book.set_split(si, f64::from(rows), f64::from(cols), false)
}

/// The workbook file `bytes` with the edits `ops` made on its model, and
/// written by it (with the values the file has: what the edits do not change is not
/// calculated again). Edits that change nothing give `bytes` themselves (what the model
/// writes of the file as it is, on another thread meanwhile, is what the edited one is
/// compared with): a file is not written again for them.
pub fn apply_on_model(bytes: &[u8], ops: &[Op]) -> Result<Vec<u8>> {
    let edited = || -> Result<Vec<u8>> {
        let mut book = Book::open_bytes_as(bytes, false)?;
        edit_book(&mut book, ops)?;
        book.to_bytes()
    };
    // (The workbook written without the edits: when it is what they made, they changed
    // nothing, and the file is given back as it was. Read at the same time where there are
    // threads.)
    let unedited = || Book::open_bytes_as(bytes, false)?.to_bytes();
    #[cfg(not(target_arch = "wasm32"))]
    let (out, same) = std::thread::scope(|scope| {
        let same = scope.spawn(unedited);
        let out = edited();
        (out, same.join().ok())
    });
    #[cfg(target_arch = "wasm32")]
    let (out, same) = (edited(), None);
    let out = out?;
    if out == bytes {
        return Ok(bytes.to_vec());
    }
    let same = match same {
        Some(same) => same,
        None => unedited(),
    };
    Ok(match same {
        Ok(same) if same == out => bytes.to_vec(),
        _ => out,
    })
}
