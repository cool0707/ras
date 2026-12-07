//! The workbook that is open in Excel, and its VBA project (spec §14.3, §14.6).

use std::ffi::c_void;
use std::path::Path;

use windows::core::BOOL;
use windows::core::{Interface, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM};
use windows::Win32::Globalization::{
    MultiByteToWideChar, WideCharToMultiByte, CP_ACP, MULTI_BYTE_TO_WIDE_CHAR_FLAGS,
};
use windows::Win32::System::Com::{
    CLSIDFromProgID, CoTaskMemFree, CreateBindCtx, GetRunningObjectTable, IDispatch, IMoniker,
};
use windows::Win32::System::Ole::GetActiveObject;
use windows::Win32::UI::Shell::ShellExecuteW;
use windows::Win32::UI::WindowsAndMessaging::{
    EnumWindows, GetClassNameW, GetWindowThreadProcessId, SetForegroundWindow, SW_SHOWNORMAL,
};

use crate::disp::{init_com, wide, Arg, ComError, Obj};
use crate::plan::{Component, Kind, VbProject};
use crate::SyncError;
use ras_i18n::{tr, trf};

/// `vbext_ComponentType`.
const CT_STANDARD: i32 = 1;
const CT_CLASS: i32 = 2;
const CT_FORM: i32 = 3;
const CT_DOCUMENT: i32 = 100;
/// `vbext_VBAMode`: the project is neither running nor in break mode.
const VM_DESIGN: i32 = 2;
/// `vbext_ProjectProtection`: locked for viewing.
const PP_LOCKED: i32 = 1;
/// How long a macro start waits for Excel to become free.
const RUN_WAIT_MS: u128 = 30_000;
/// How long `open` waits for Excel to show the workbook.
const OPEN_WAIT_MS: u128 = 60_000;

fn same_path(a: &str, b: &str) -> bool {
    let norm = |s: &str| s.replace('/', "\\").to_lowercase();
    norm(a) == norm(b)
}

fn failed(what: &str, e: windows::core::Error) -> SyncError {
    SyncError::Failed(format!(
        "{what}: {} (0x{:08X})",
        e.message(),
        e.code().0 as u32
    ))
}

pub struct Book {
    app: Obj,
    workbook: Obj,
}

/// The workbook registered under `path` in the Running Object Table, in any Excel instance.
fn find_in_rot(path: &str) -> Result<Option<Obj>, SyncError> {
    unsafe {
        let rot = GetRunningObjectTable(0).map_err(|e| {
            failed(
                tr!(
                    "実行中の Excel の一覧を取得できません",
                    "Cannot get the list of running Excel instances"
                ),
                e,
            )
        })?;
        let monikers = rot.EnumRunning().map_err(|e| {
            failed(
                tr!(
                    "実行中の Excel の一覧を取得できません",
                    "Cannot get the list of running Excel instances"
                ),
                e,
            )
        })?;
        let ctx = CreateBindCtx(0).map_err(|e| {
            failed(
                tr!(
                    "実行中の Excel の一覧を取得できません",
                    "Cannot get the list of running Excel instances"
                ),
                e,
            )
        })?;
        loop {
            let mut item: [Option<IMoniker>; 1] = [None];
            let mut fetched = 0u32;
            if monikers.Next(&mut item, Some(&mut fetched)).is_err() || fetched == 0 {
                return Ok(None);
            }
            let Some(moniker) = item[0].take() else {
                continue;
            };
            let Ok(display) = moniker.GetDisplayName(&ctx, None) else {
                continue;
            };
            let name = display.to_string().unwrap_or_default();
            CoTaskMemFree(Some(display.0 as *const c_void));
            if !same_path(&name, path) {
                continue;
            }
            if let Ok(unknown) = rot.GetObject(&moniker) {
                if let Ok(ptr) = unknown.cast::<IDispatch>() {
                    return Ok(Some(Obj(ptr)));
                }
            }
        }
    }
}

/// Workbooks in a OneDrive / SharePoint folder are not registered under their local path:
/// the active Excel is asked for a workbook of that file name (spec §14.10).
fn find_by_name(path: &Path) -> Option<Obj> {
    let file_name = path.file_name()?.to_str()?;
    let prog_id = wide("Excel.Application");
    let app = unsafe {
        let clsid = CLSIDFromProgID(PCWSTR(prog_id.as_ptr())).ok()?;
        let mut unknown = None;
        GetActiveObject(&clsid, None, &mut unknown).ok()?;
        Obj(unknown?.cast::<IDispatch>().ok()?)
    };
    let workbook = app
        .object("Workbooks", &[])
        .ok()?
        .object("Item", &[Arg::Str(file_name)])
        .ok()?;
    let full_name = workbook.get("FullName", &[]).ok()?.string();
    let is_url = full_name.to_lowercase().starts_with("http");
    (is_url || same_path(&full_name, &path.to_string_lossy())).then_some(workbook)
}

/// Finds the open workbook; `None` when no Excel has it open.
pub fn find(path: &Path) -> Result<Option<Book>, SyncError> {
    init_com();
    let workbook = match find_in_rot(&path.to_string_lossy())? {
        Some(w) => Some(w),
        None => find_by_name(path),
    };
    let Some(workbook) = workbook else {
        return Ok(None);
    };
    let app = workbook.object("Application", &[])?;
    Ok(Some(Book { app, workbook }))
}

/// Opens the workbook the way a double click does, and waits until Excel shows it.
pub fn open(path: &Path) -> Result<Book, SyncError> {
    init_com();
    if !path.is_file() {
        return Err(SyncError::Failed(trf!(
            "{} が見つかりません",
            "{} not found",
            path.display()
        )));
    }
    let file = wide(&path.to_string_lossy());
    let verb = wide("open");
    let instance = unsafe {
        ShellExecuteW(
            None,
            PCWSTR(verb.as_ptr()),
            PCWSTR(file.as_ptr()),
            PCWSTR::null(),
            PCWSTR::null(),
            SW_SHOWNORMAL,
        )
    };
    if instance.0 as usize <= 32 {
        return Err(SyncError::Failed(trf!(
            "{} を開けませんでした（Excel がインストールされているか確認してください）",
            "Could not open {} (check that Excel is installed)",
            path.display()
        )));
    }
    let started = std::time::Instant::now();
    while started.elapsed().as_millis() < OPEN_WAIT_MS {
        std::thread::sleep(std::time::Duration::from_millis(500));
        if let Some(book) = find(path)? {
            return Ok(book);
        }
    }
    Err(SyncError::Failed(trf!("{} が Excel で開かれたことを確認できませんでした（保護ビューで開いた場合は「編集を有効にする」を押してください）", "Could not confirm that Excel opened {} (if it opened in Protected View, click \"Enable Editing\")", path.display())))
}

/// `msoAutomationSecurityForceDisable`: the workbook's macros (`Workbook_Open`, `Auto_Open`) do
/// not run.
const FORCE_DISABLE: i32 = 3;

/// Starts a new Excel that is not shown and opens the workbook in it, with its macros disabled,
/// its links not updated and no dialogs (`ras pack --via-excel`). The Excel quits with
/// [`Book::close_hidden`].
pub fn open_hidden(path: &Path) -> Result<Book, SyncError> {
    init_com();
    let app = Obj::create("Excel.Application").map_err(|e| {
        SyncError::Failed(trf!(
            "Excel を起動できませんでした（Excel がインストールされているか確認してください）: {}",
            "Could not start Excel (check that Excel is installed): {}",
            e.description
        ))
    })?;
    let _ = app.put("Visible", Arg::Bool(false));
    let _ = app.put("DisplayAlerts", Arg::Bool(false));
    let _ = app.put("EnableEvents", Arg::Bool(false));
    let _ = app.put("AutomationSecurity", Arg::Int(FORCE_DISABLE));
    let opened = app.object("Workbooks", &[]).and_then(|books| {
        books.object(
            "Open",
            &[
                Arg::Str(&path.to_string_lossy()),
                // UpdateLinks: none; ReadOnly: no.
                Arg::Int(0),
                Arg::Bool(false),
            ],
        )
    });
    match opened {
        Ok(workbook) => Ok(Book { app, workbook }),
        Err(e) => {
            let _ = app.call("Quit", &[]);
            Err(SyncError::Failed(trf!(
                "Excel で {} を開けませんでした: {}",
                "Excel could not open {}: {}",
                path.display(),
                e.description
            )))
        }
    }
}

impl Book {
    /// Saves the workbook when `save` (to `copy` instead, when given), closes it and quits the
    /// Excel [`open_hidden`] started.
    pub fn close_hidden(
        &self,
        save: bool,
        copy: Option<&std::path::Path>,
    ) -> Result<(), SyncError> {
        let saved = match (save, copy) {
            (false, _) => Ok(()),
            (true, Some(path)) => self.save_copy(path),
            (true, None) => self
                .workbook
                .call("Save", &[])
                .map(|_| ())
                .map_err(excel_refused),
        };
        let _ = self.workbook.call("Close", &[Arg::Bool(false)]);
        let _ = self.app.call("Quit", &[]);
        saved
    }

    /// False once the workbook was closed or Excel is gone. A busy Excel still has it.
    pub fn is_alive(&self) -> bool {
        match self.workbook.get("Name", &[]) {
            Ok(_) => true,
            Err(e) => e.is_busy(),
        }
    }

    /// The VBA project, when it can be written to right now.
    pub fn project(&self) -> Result<Project, SyncError> {
        let project = self.workbook.object("VBProject", &[]).map_err(|e| {
            if e.is_busy() {
                return SyncError::from(e);
            }
            SyncError::Failed(trf!(
                "VBA プロジェクトにアクセスできません。`ras setup` を実行するか、Excel の［ファイル］→［オプション］→［トラスト センター］→［トラスト センターの設定］→［マクロの設定］で「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にしてください。有効になっている場合は、プログラムから起動された Excel（以前のバージョンの RAS のデバッグ実行が起動したものなど）の可能性があります。Excel を終了し、ブックを開き直してください（{}）",
                "Cannot access the VBA project. Run `ras setup`, or in Excel turn on \"Trust access to the VBA project object model\" in File > Options > Trust Center > Trust Center Settings > Macro Settings. If it is on, this may be an Excel started by a program (such as one started by the debugging of an earlier version of RAS): quit Excel and open the workbook again ({})",
                e.description
            ))
        })?;
        if project.get("Protection", &[])?.int() == Some(PP_LOCKED) {
            return Err(SyncError::Failed(
                tr!(
                    "VBA プロジェクトがパスワードで保護されているため、同期できません",
                    "Cannot sync: the VBA project is protected with a password"
                )
                .into(),
            ));
        }
        // Rewriting code under a running or halted macro resets its state or crashes it (spec §14.6).
        if project.get("Mode", &[])?.int() != Some(VM_DESIGN) {
            return Err(SyncError::Busy(
                tr!(
                    "マクロの実行中か、中断モードです",
                    "a macro is running or in break mode"
                )
                .into(),
            ));
        }
        let book = self.workbook.get("Name", &[])?.string();
        Ok(Project {
            components: project.object("VBComponents", &[])?,
            app: self.app.clone(),
            book,
            code_name: self.code_name()?,
        })
    }

    /// The code name of the workbook (`ThisWorkbook`).
    pub fn code_name(&self) -> Result<String, SyncError> {
        Ok(self.workbook.get("CodeName", &[])?.string())
    }

    /// The worksheets of the workbook (code name and tab name), in workbook order.
    pub fn sheets(&self) -> Result<Vec<ras_form::import::Sheet>, SyncError> {
        let sheets = self.workbook.object("Worksheets", &[])?;
        let count = sheets.get("Count", &[])?.int().unwrap_or(0);
        let mut out = Vec::with_capacity(count as usize);
        for i in 1..=count {
            let sheet = sheets.object("Item", &[Arg::Int(i)])?;
            out.push(ras_form::import::Sheet {
                code_name: sheet.get("CodeName", &[])?.string(),
                name: sheet.get("Name", &[])?.string(),
            });
        }
        Ok(out)
    }

    /// The worksheets as objects, with their tab names, in workbook order.
    fn worksheet_objects(&self) -> Result<Vec<(Obj, String)>, SyncError> {
        let sheets = self.workbook.object("Worksheets", &[])?;
        let count = sheets.get("Count", &[])?.int().unwrap_or(0);
        let mut out = Vec::with_capacity(count as usize);
        for i in 1..=count {
            let sheet = sheets.object("Item", &[Arg::Int(i)])?;
            let name = sheet.get("Name", &[])?.string();
            out.push((sheet, name));
        }
        Ok(out)
    }

    /// The component of the VBA project that is the module of the worksheet with the tab name
    /// `name`. Looked up by the sheet's name, not its `CodeName`: Excel leaves the `CodeName`
    /// of a sheet it just added empty until the project is looked at.
    fn sheet_component(&self, name: &str) -> Result<Obj, SyncError> {
        let project = self.project()?;
        let count = project.components.get("Count", &[])?.int().unwrap_or(0);
        for i in 1..=count {
            let component = project.components.object("Item", &[Arg::Int(i)])?;
            if component.get("Type", &[])?.int() != Some(CT_DOCUMENT) {
                continue;
            }
            let Ok(properties) = component.object("Properties", &[]) else {
                continue;
            };
            let Ok(property) = properties.object("Item", &[Arg::Str("Name")]) else {
                continue;
            };
            if property
                .get("Value", &[])
                .map(|v| v.string())
                .is_ok_and(|v| v == name)
            {
                return Ok(component);
            }
        }
        Err(SyncError::Failed(trf!(
            "シート「{name}」のモジュールが VBA プロジェクトに見つかりません",
            "The module of sheet \"{name}\" is not in the VBA project"
        )))
    }

    /// Deletes a worksheet without Excel asking.
    fn delete_sheet(&self, sheet: &Obj) -> Result<(), SyncError> {
        let alerts = self
            .app
            .get("DisplayAlerts", &[])
            .ok()
            .and_then(|v| v.int())
            .is_none_or(|v| v != 0);
        let _ = self.app.put("DisplayAlerts", Arg::Bool(false));
        let result = sheet.call("Delete", &[]);
        let _ = self.app.put("DisplayAlerts", Arg::Bool(alerts));
        result.map(|_| ()).map_err(excel_refused)
    }

    /// Adds, copies, removes or renames a worksheet of the open workbook (spec §14.16). The
    /// workbook is not saved. The names are checked by the caller.
    pub fn edit_sheet(
        &self,
        edit: &ras_ovba::SheetEdit,
    ) -> Result<ras_ovba::SheetEditReport, SyncError> {
        use ras_ovba::{Place, SheetEdit};
        // A macro that runs, a cell being edited: nothing is changed (spec §14.6).
        self.project()?;
        let sheets = self.sheets()?;
        let objects = self.worksheet_objects()?;
        let same = |a: &str, b: &str| a.to_lowercase() == b.to_lowercase();
        let find = |wanted: &str| -> Result<usize, SyncError> {
            sheets
                .iter()
                .position(|s| same(&s.code_name, wanted))
                .or_else(|| sheets.iter().position(|s| same(&s.name, wanted)))
                .ok_or_else(|| {
                    SyncError::Failed(trf!(
                        "ブックに「{wanted}」というシートがありません",
                        "The workbook has no sheet \"{wanted}\""
                    ))
                })
        };
        // The new sheet gets its names; when that fails, it goes again.
        let finish = |sheet: Obj,
                      name: Option<&str>,
                      code_name: Option<&str>|
         -> Result<(String, String), SyncError> {
            let named = (|| {
                if let Some(name) = name {
                    sheet.put("Name", Arg::Str(name)).map_err(excel_refused)?;
                }
                let tab = sheet.get("Name", &[])?.string();
                let component = self.sheet_component(&tab)?;
                if let Some(code_name) = code_name {
                    component
                        .put("Name", Arg::Str(code_name))
                        .map_err(excel_refused)?;
                }
                Ok((tab, component.get("Name", &[])?.string()))
            })();
            if named.is_err() {
                let _ = self.delete_sheet(&sheet);
            }
            named
        };
        let mut report = ras_ovba::SheetEditReport::default();
        match edit {
            SheetEdit::Add {
                name,
                code_name,
                place,
            } => {
                let collection = self.workbook.object("Worksheets", &[])?;
                let sheet = match place {
                    Place::Before(s) => collection.object("Add", &[Arg::Obj(&objects[find(s)?].0)]),
                    Place::After(s) => {
                        collection.object("Add", &[Arg::Missing, Arg::Obj(&objects[find(s)?].0)])
                    }
                    Place::End => match objects.last() {
                        Some(last) => collection.object("Add", &[Arg::Missing, Arg::Obj(&last.0)]),
                        None => collection.object("Add", &[]),
                    },
                }
                .map_err(excel_refused)?;
                (report.name, report.code_name) = finish(sheet, Some(name), code_name.as_deref())?;
            }
            SheetEdit::Copy {
                sheet,
                name,
                code_name,
                place,
            } => {
                let index = find(sheet)?;
                let source = &objects[index].0;
                match place {
                    Some(Place::Before(s)) => {
                        source.call("Copy", &[Arg::Obj(&objects[find(s)?].0)])
                    }
                    Some(Place::After(s)) => {
                        source.call("Copy", &[Arg::Missing, Arg::Obj(&objects[find(s)?].0)])
                    }
                    Some(Place::End) => source.call(
                        "Copy",
                        &[Arg::Missing, Arg::Obj(&objects[objects.len() - 1].0)],
                    ),
                    None => source.call("Copy", &[Arg::Missing, Arg::Obj(source)]),
                }
                .map_err(excel_refused)?;
                // The copy is the active sheet of the workbook.
                let copy = self.workbook.object("ActiveSheet", &[])?;
                if objects.iter().any(|(_, tab)| {
                    copy.get("Name", &[])
                        .map(|v| v.string())
                        .is_ok_and(|v| v == *tab)
                }) {
                    return Err(SyncError::Failed(
                        tr!("シートを複製できませんでした", "Could not copy the sheet").into(),
                    ));
                }
                (report.name, report.code_name) =
                    finish(copy, name.as_deref(), code_name.as_deref())?;
                report.before = Some((sheets[index].name.clone(), sheets[index].code_name.clone()));
            }
            SheetEdit::Remove { sheet } => {
                let index = find(sheet)?;
                self.delete_sheet(&objects[index].0)?;
                if self.worksheet_objects()?.len() >= objects.len() {
                    return Err(SyncError::Failed(trf!("シート「{}」を削除できませんでした（表示されているシートがほかに無い場合、Excel は削除しません）", "Could not remove sheet \"{}\" (Excel does not remove the last visible sheet)", sheets[index].name)));
                }
                report.name = sheets[index].name.clone();
                report.code_name = sheets[index].code_name.clone();
            }
            SheetEdit::Rename {
                sheet,
                name,
                code_name,
            } => {
                let index = find(sheet)?;
                let old = &sheets[index];
                report.before = Some((old.name.clone(), old.code_name.clone()));
                report.name = old.name.clone();
                report.code_name = old.code_name.clone();
                // The code name first: it is the one Excel may refuse (a module of that name).
                if let Some(code_name) = code_name.as_ref().filter(|c| **c != old.code_name) {
                    self.sheet_component(&old.name)?
                        .put("Name", Arg::Str(code_name))
                        .map_err(excel_refused)?;
                    report.code_name = code_name.clone();
                }
                if let Some(name) = name.as_ref().filter(|n| **n != old.name) {
                    if let Err(e) = objects[index].0.put("Name", Arg::Str(name)) {
                        // Back to the code name it had.
                        if report.code_name != old.code_name {
                            let _ = self.sheet_component(&old.name).and_then(|c| {
                                c.put("Name", Arg::Str(&old.code_name))
                                    .map_err(SyncError::from)
                            });
                        }
                        return Err(excel_refused(e));
                    }
                    report.name = name.clone();
                }
            }
        }
        Ok(report)
    }

    /// Makes `change` to the sources embedded for RAS on web (spec §14.9.7), through
    /// `Workbook.CustomXMLParts`: the parts in the namespace of the embedding are deleted and,
    /// for new sources, one is added. Nothing changes when the workbook has them already.
    pub fn set_web(&self, change: &ras_ovba::WebChange) -> Result<ras_ovba::WebOutcome, SyncError> {
        use ras_ovba::{WebChange, WebOutcome};
        if *change == WebChange::Keep {
            return Ok(WebOutcome::Unchanged);
        }
        let parts = self.workbook.object("CustomXMLParts", &[])?;
        let found = parts.object("SelectByNamespace", &[Arg::Str(ras_ovba::WEB_NAMESPACE)])?;
        let count = found.get("Count", &[])?.int().unwrap_or(0);
        if let WebChange::Set { archive, ras } = change {
            if count == 1 {
                let xml = found
                    .object("Item", &[Arg::Int(1)])?
                    .get("XML", &[])?
                    .string();
                let same = ras_ovba::parse_web_xml(&xml).is_some_and(|e| {
                    e.intact
                        && e.archive == *archive
                        && e.ras == *ras
                        && e.format == ras_ovba::WEB_FORMAT
                });
                if same {
                    return Ok(WebOutcome::Unchanged);
                }
            }
        } else if count == 0 {
            return Ok(WebOutcome::Unchanged);
        }
        for i in (1..=count).rev() {
            found
                .object("Item", &[Arg::Int(i)])?
                .call("Delete", &[])
                .map_err(excel_refused)?;
        }
        match change {
            WebChange::Set { archive, ras } => {
                let xml = ras_ovba::web_part_xml(archive, ras);
                parts
                    .call("Add", &[Arg::Str(&xml)])
                    .map_err(excel_refused)?;
                Ok(WebOutcome::Written)
            }
            _ => Ok(WebOutcome::Removed),
        }
    }

    /// Writes a copy of the open workbook, as it is in Excel, to `path` (`SaveCopyAs`): the
    /// workbook itself stays as it is, unsaved changes and all.
    pub fn save_copy(&self, path: &std::path::Path) -> Result<(), SyncError> {
        self.workbook
            .call("SaveCopyAs", &[Arg::Str(&path.to_string_lossy())])
            .map(|_| ())
            .map_err(excel_refused)
    }

    /// `Application.Run` with the workbook-qualified name (spec §14.5); returns when the macro ends.
    pub fn run(&self, name: &str) -> Result<(), SyncError> {
        let book = self.workbook.get("Name", &[])?.string();
        let qualified = format!("'{}'!{name}", book.replace('\'', "''"));
        self.app
            .call_patiently("Run", &[Arg::Str(&qualified)], RUN_WAIT_MS)
            .map_err(|e| {
                if e.is_busy() {
                    SyncError::from(e)
                } else {
                    SyncError::Failed(trf!(
                        "マクロ `{name}` を実行できませんでした: {}",
                        "Could not run the macro `{name}`: {}",
                        e.description
                    ))
                }
            })?;
        Ok(())
    }

    /// Shows the user form `name` (`RAS_Runtime.RAS_ShowForm`) with Excel in front; returns
    /// when a modal form is closed, or at once for a modeless one.
    pub fn show_form(&self, name: &str) -> Result<(), SyncError> {
        self.activate();
        let book = self.workbook.get("Name", &[])?.string();
        let qualified = format!("'{}'!RAS_Runtime.RAS_ShowForm", book.replace('\'', "''"));
        // A modal form keeps the call waiting for as long as it is open.
        self.app
            .call_patiently("Run", &[Arg::Str(&qualified), Arg::Str(name)], RUN_WAIT_MS)
            .map_err(|e| {
                if e.is_busy() {
                    SyncError::from(e)
                } else {
                    SyncError::Failed(trf!(
                        "ユーザーフォーム `{name}` を表示できませんでした: {}",
                        "Could not show the user form `{name}`: {}",
                        e.description
                    ))
                }
            })?;
        Ok(())
    }

    /// Shows Excel with the workbook in front. Windows may refuse to change the foreground window.
    pub fn activate(&self) {
        let _ = self.app.put("Visible", Arg::Bool(true));
        let _ = self.workbook.call("Activate", &[]);
        if let Some(handle) = self.app.get("Hwnd", &[]).ok().and_then(|v| v.int()) {
            unsafe {
                let _ = SetForegroundWindow(HWND(handle as isize as *mut c_void));
            }
        }
    }
}

/// What Excel said when it did not do what it was asked (or that it is busy).
fn excel_refused(e: ComError) -> SyncError {
    if e.is_busy() {
        SyncError::from(e)
    } else {
        SyncError::Failed(trf!(
            "Excel が操作を受け付けませんでした: {}",
            "Excel did not accept the operation: {}",
            e.description
        ))
    }
}

pub struct Project {
    components: Obj,
    /// `Application`, to run the helper that unloads forms.
    app: Obj,
    /// `Workbook.Name`, to qualify that helper.
    book: String,
    /// `Workbook.CodeName`.
    code_name: String,
}

/// Name of the temporary module that unloads forms before they are replaced.
const UNLOAD_MODULE: &str = "RAS_SyncUnload";

/// VBA that unloads every loaded instance of the forms `names` and returns how many are still
/// loaded (a `QueryClose` handler can refuse to close).
fn unload_code(names: &[String]) -> String {
    let test = names
        .iter()
        .map(|n| format!("n = \"{}\"", n.to_lowercase().replace('"', "\"\"")))
        .collect::<Vec<_>>()
        .join(" Or ");
    format!(
        "Public Function RAS_UnloadForms() As Long\r\n\
         \x20   Dim i As Long, n As String\r\n\
         \x20   On Error Resume Next\r\n\
         \x20   For i = VBA.UserForms.Count - 1 To 0 Step -1\r\n\
         \x20       n = LCase$(TypeName(VBA.UserForms(i)))\r\n\
         \x20       If {test} Then Unload VBA.UserForms(i)\r\n\
         \x20   Next\r\n\
         \x20   For i = 0 To VBA.UserForms.Count - 1\r\n\
         \x20       n = LCase$(TypeName(VBA.UserForms(i)))\r\n\
         \x20       If {test} Then RAS_UnloadForms = RAS_UnloadForms + 1\r\n\
         \x20   Next\r\n\
         End Function\r\n"
    )
}

impl Project {
    fn component(&self, name: &str) -> Result<Obj, ComError> {
        self.components.object("Item", &[Arg::Str(name)])
    }

    /// Excel (this one) has a user form window, shown or hidden (`ThunderDFrame`).
    fn has_form_window(&self) -> bool {
        let Some(handle) = self.app.get("Hwnd", &[]).ok().and_then(|v| v.int()) else {
            return true;
        };
        let mut pid = 0u32;
        unsafe {
            GetWindowThreadProcessId(HWND(handle as isize as *mut c_void), Some(&mut pid));
        }
        if pid == 0 {
            return true;
        }
        unsafe extern "system" fn visit(window: HWND, state: LPARAM) -> BOOL {
            let (pid, found) = unsafe { &mut *(state.0 as *mut (u32, bool)) };
            let mut owner = 0u32;
            let mut class = [0u16; 32];
            unsafe {
                GetWindowThreadProcessId(window, Some(&mut owner));
                let n = GetClassNameW(window, &mut class);
                if owner == *pid
                    && String::from_utf16_lossy(&class[..n.max(0) as usize]) == "ThunderDFrame"
                {
                    *found = true;
                    return BOOL(0);
                }
            }
            BOOL(1)
        }
        let mut state = (pid, false);
        unsafe {
            let _ = EnumWindows(Some(visit), LPARAM(&mut state as *mut (u32, bool) as isize));
        }
        state.1
    }
}

/// Text in the ANSI code page of this Windows, which is what `VBComponents.Import` reads (spec §14.6).
fn to_ansi(text: &str) -> Vec<u8> {
    let units: Vec<u16> = text.encode_utf16().collect();
    if units.is_empty() {
        return Vec::new();
    }
    unsafe {
        let len = WideCharToMultiByte(CP_ACP, 0, &units, None, windows::core::PCSTR::null(), None);
        let mut out = vec![0u8; len.max(0) as usize];
        let written = WideCharToMultiByte(
            CP_ACP,
            0,
            &units,
            Some(&mut out),
            windows::core::PCSTR::null(),
            None,
        );
        out.truncate(written.max(0) as usize);
        out
    }
}

/// Text in the ANSI code page of this Windows (what `VBComponent.Export` writes), decoded.
fn from_ansi(bytes: &[u8]) -> String {
    if bytes.is_empty() {
        return String::new();
    }
    unsafe {
        let len = MultiByteToWideChar(CP_ACP, MULTI_BYTE_TO_WIDE_CHAR_FLAGS(0), bytes, None);
        let mut out = vec![0u16; len.max(0) as usize];
        let written = MultiByteToWideChar(
            CP_ACP,
            MULTI_BYTE_TO_WIDE_CHAR_FLAGS(0),
            bytes,
            Some(&mut out),
        );
        out.truncate(written.max(0) as usize);
        String::from_utf16_lossy(&out)
    }
}

impl Project {
    /// The user form `name` as `VBComponent.Export` writes it (`.frm` / `.frx`), read back with
    /// its designer storage. `codepage` is the code page its designer properties are stored in.
    pub fn export_form(
        &mut self,
        name: &str,
        codepage: u16,
    ) -> Result<ras_ovba::UserForm, SyncError> {
        let dir = std::env::temp_dir().join(format!("ras-sync-export-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir)
            .map_err(|e| SyncError::Failed(format!("{}: {e}", dir.display())))?;
        let frm = dir.join(format!("{name}.frm"));
        let result = (|| {
            self.component(name)?
                .call("Export", &[Arg::Str(&frm.to_string_lossy())])
                .map_err(|e| {
                    if e.is_busy() {
                        SyncError::from(e)
                    } else {
                        SyncError::Failed(trf!(
                            "ユーザーフォーム `{name}` を書き出せませんでした: {}",
                            "Could not export the user form `{name}`: {}",
                            e.description
                        ))
                    }
                })?;
            let text = std::fs::read(&frm)
                .map_err(|e| SyncError::Failed(format!("{}: {e}", frm.display())))?;
            let frx_path = frm.with_extension("frx");
            let frx = std::fs::read(&frx_path)
                .map_err(|e| SyncError::Failed(format!("{}: {e}", frx_path.display())))?;
            ras_ovba::import_user_form(&from_ansi(&text), &frx, codepage).map_err(|e| {
                SyncError::Failed(trf!(
                    "ユーザーフォーム `{name}` を読み取れませんでした: {e}",
                    "Could not read the user form `{name}`: {e}"
                ))
            })
        })();
        let _ = std::fs::remove_dir_all(&dir);
        result
    }
}

impl VbProject for Project {
    fn workbook_code_name(&mut self) -> Result<String, SyncError> {
        Ok(self.code_name.clone())
    }

    fn components(&mut self) -> Result<Vec<Component>, SyncError> {
        let count = self.components.get("Count", &[])?.int().unwrap_or(0);
        let mut out = Vec::with_capacity(count as usize);
        for i in 1..=count {
            let c = self.components.object("Item", &[Arg::Int(i)])?;
            let kind = match c.get("Type", &[])?.int() {
                Some(CT_STANDARD) => Kind::Standard,
                Some(CT_CLASS) => Kind::Class,
                Some(CT_FORM) => Kind::Form,
                Some(CT_DOCUMENT) => Kind::Document,
                _ => Kind::Other,
            };
            let module = c.object("CodeModule", &[])?;
            let lines = module.get("CountOfLines", &[])?.int().unwrap_or(0);
            let code = if lines > 0 {
                module
                    .get("Lines", &[Arg::Int(1), Arg::Int(lines)])?
                    .string()
            } else {
                String::new()
            };
            out.push(Component {
                name: c.get("Name", &[])?.string(),
                kind,
                code,
            });
        }
        Ok(out)
    }

    fn set_code(&mut self, name: &str, code: &str) -> Result<(), SyncError> {
        let module = self.component(name)?.object("CodeModule", &[])?;
        // Also for a new module: it starts with `Option Explicit` when the VBE is set to require declarations.
        let lines = module.get("CountOfLines", &[])?.int().unwrap_or(0);
        if lines > 0 {
            module.call("DeleteLines", &[Arg::Int(1), Arg::Int(lines)])?;
        }
        let text = code.trim_end_matches(['\r', '\n']);
        if !text.is_empty() {
            module.call("AddFromString", &[Arg::Str(text)])?;
        }
        Ok(())
    }

    fn add(&mut self, name: &str, kind: Kind) -> Result<(), SyncError> {
        let component = self.components.object(
            "Add",
            &[Arg::Int(if kind == Kind::Class {
                CT_CLASS
            } else {
                CT_STANDARD
            })],
        )?;
        if let Err(e) = component.put("Name", Arg::Str(name)) {
            let _ = self.components.call("Remove", &[Arg::Obj(&component)]);
            return Err(SyncError::Failed(trf!(
                "モジュール `{name}` を作成できませんでした: {}",
                "Could not create the module `{name}`: {}",
                e.description
            )));
        }
        Ok(())
    }

    fn import(&mut self, name: &str, file_text: &str) -> Result<(), SyncError> {
        let dir = std::env::temp_dir().join(format!("ras-sync-{}", std::process::id()));
        std::fs::create_dir_all(&dir)
            .map_err(|e| SyncError::Failed(format!("{}: {e}", dir.display())))?;
        let file = dir.join(format!("{name}.cls"));
        // A `.cls` with LF only is imported as a standard module.
        let text = file_text.replace("\r\n", "\n").replace('\n', "\r\n");
        std::fs::write(&file, to_ansi(&text))
            .map_err(|e| SyncError::Failed(format!("{}: {e}", file.display())))?;
        let imported = self
            .components
            .object("Import", &[Arg::Str(&file.to_string_lossy())]);
        let _ = std::fs::remove_dir_all(&dir);
        let component = imported?;
        let actual = component.get("Name", &[])?.string();
        if actual != name {
            // A component of that name was still there, so the VBE numbered the new one.
            let _ = self.components.call("Remove", &[Arg::Obj(&component)]);
            return Err(SyncError::Failed(trf!(
                "クラス `{name}` を取り込めませんでした（`{actual}` という名前になりました）",
                "Could not import the class `{name}` (it was named `{actual}`)"
            )));
        }
        Ok(())
    }

    fn import_form(&mut self, name: &str, files: &ras_ovba::FormFiles) -> Result<(), SyncError> {
        let dir = std::env::temp_dir().join(format!("ras-sync-{}", std::process::id()));
        std::fs::create_dir_all(&dir)
            .map_err(|e| SyncError::Failed(format!("{}: {e}", dir.display())))?;
        // The `.frm` names its `.frx` by file name: both lie in the same directory.
        let frm = dir.join(format!("{name}.frm"));
        let written = std::fs::write(&frm, to_ansi(&files.frm))
            .and_then(|()| std::fs::write(dir.join(format!("{name}.frx")), &files.frx));
        if let Err(e) = written {
            let _ = std::fs::remove_dir_all(&dir);
            return Err(SyncError::Failed(format!("{}: {e}", frm.display())));
        }
        let imported = self
            .components
            .object("Import", &[Arg::Str(&frm.to_string_lossy())]);
        let _ = std::fs::remove_dir_all(&dir);
        let component = imported.map_err(|e| {
            if e.is_busy() {
                SyncError::from(e)
            } else {
                SyncError::Failed(trf!(
                    "ユーザーフォーム `{name}` を取り込めませんでした: {}",
                    "Could not import the user form `{name}`: {}",
                    e.description
                ))
            }
        })?;
        let actual = component.get("Name", &[])?.string();
        let is_form = component.get("Type", &[])?.int() == Some(CT_FORM);
        if actual != name || !is_form {
            // A component of that name was still there (the VBE numbered the new one), or the files were not taken as a form.
            let _ = self.components.call("Remove", &[Arg::Obj(&component)]);
            return Err(SyncError::Failed(trf!("ユーザーフォーム `{name}` を取り込めませんでした（`{actual}` という{}になりました）", "Could not import the user form `{name}` (it became {} `{actual}`)", if is_form { tr!("名前", "the form named") } else { tr!("フォームではないモジュール", "a module that is not a form,") })));
        }
        Ok(())
    }

    fn unload_forms(&mut self, names: &[String]) -> Result<(), SyncError> {
        // A designer open in the VBE.
        for name in names {
            let Ok(component) = self.component(name) else {
                continue;
            };
            if component
                .get("HasOpenDesigner", &[])
                .ok()
                .and_then(|v| v.int())
                .is_some_and(|v| v != 0)
            {
                if let Ok(window) = component.object("DesignerWindow", &[]) {
                    let _ = window.call("Close", &[]);
                }
            }
        }
        // Loaded instances (a form closed with `Hide`, a modeless form) live in `VBA.UserForms`,
        // which only code of the project sees: a temporary module unloads them. Running it
        // compiles the project, which shows a compile error and waits for ever when the code
        // does not compile (a hand-written book being taken over): it is run only when Excel
        // has a form window at all (a loaded form has one, shown or not).
        if !self.has_form_window() {
            return Ok(());
        }
        if let Ok(stale) = self.component(UNLOAD_MODULE) {
            let _ = self.components.call("Remove", &[Arg::Obj(&stale)]);
        }
        let module = self.components.object("Add", &[Arg::Int(CT_STANDARD)])?;
        let result = (|| -> Result<i32, SyncError> {
            module.put("Name", Arg::Str(UNLOAD_MODULE))?;
            let code = module.object("CodeModule", &[])?;
            code.call("AddFromString", &[Arg::Str(&unload_code(names))])?;
            let qualified = format!(
                "'{}'!{UNLOAD_MODULE}.RAS_UnloadForms",
                self.book.replace('\'', "''")
            );
            let left = self
                .app
                .call_patiently("Run", &[Arg::Str(&qualified)], RUN_WAIT_MS)
                .map_err(|e| {
                    if e.is_busy() {
                        SyncError::from(e)
                    } else {
                        SyncError::Failed(trf!(
                            "読み込まれているユーザーフォームを閉じられませんでした: {}",
                            "Could not close the loaded user forms: {}",
                            e.description
                        ))
                    }
                })?;
            Ok(left.int().unwrap_or(0))
        })();
        let _ = self.components.call("Remove", &[Arg::Obj(&module)]);
        match result? {
            0 => Ok(()),
            _ => Err(SyncError::Failed(trf!(
                "ユーザーフォーム {} が読み込まれたままで閉じられないため、更新できません（QueryClose で閉じるのを取り消していないか確認してください。フォームを閉じると同期します）",
                "Cannot update the user forms {}: they are loaded and cannot be closed (check that QueryClose does not cancel the close; the sync happens once the forms are closed)",
                names.join(", ")
            ))),
        }
    }

    fn rename(&mut self, name: &str, new_name: &str) -> Result<(), SyncError> {
        self.component(name)?
            .put("Name", Arg::Str(new_name))
            .map_err(|e| {
                if e.is_busy() {
                    SyncError::from(e)
                } else {
                    SyncError::Failed(trf!(
                        "`{name}` の名前を変更できませんでした: {}",
                        "Could not rename `{name}`: {}",
                        e.description
                    ))
                }
            })
    }

    fn remove(&mut self, name: &str) -> Result<(), SyncError> {
        let component = self.component(name)?;
        self.components.call("Remove", &[Arg::Obj(&component)])?;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unload_code_names_the_forms() {
        let code = unload_code(&["frmInput".to_string(), "UserForm1".to_string()]);
        assert!(
            code.contains(
                "If n = \"frminput\" Or n = \"userform1\" Then Unload VBA.UserForms(i)\r\n"
            ),
            "{code}"
        );
        assert!(
            code.starts_with("Public Function RAS_UnloadForms() As Long\r\n    Dim i As Long"),
            "{code}"
        );
    }

    #[test]
    fn paths_and_ansi_text() {
        assert!(same_path("C:/Work/Book.xlsm", "c:\\work\\book.xlsm"));
        assert!(!same_path("C:\\Work\\Book.xlsm", "C:\\Work\\Other.xlsm"));
        assert_eq!(to_ansi("Sub A()\r\n"), b"Sub A()\r\n");
        assert!(to_ansi("").is_empty());
        assert_eq!(from_ansi(b"Sub A()\r\n"), "Sub A()\r\n");
        assert_eq!(from_ansi(&to_ansi("Caption = \"x\"")), "Caption = \"x\"");
        assert!(from_ansi(b"").is_empty());
    }

    /// No Excel on the build machines: looking for a workbook must simply find none.
    #[test]
    fn a_workbook_that_is_not_open_is_not_found() {
        let missing = std::env::temp_dir().join("ras-sync-no-such-book.xlsm");
        assert!(find(&missing).unwrap().is_none());
        assert!(matches!(open(&missing), Err(SyncError::Failed(_))));
    }
}
