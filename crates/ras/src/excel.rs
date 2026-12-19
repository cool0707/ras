//! `ras excel`: runs a procedure of the project, or compiles its VBA, in a real Excel that is
//! started for it alone (spec §14.17). The workbook is packed into a copy first; the dialogs
//! Excel shows meanwhile (MsgBox, run-time errors, compile errors) are read and answered, and
//! where VBA stopped is reported in the `.ras` sources.

// Excel is reached on Windows only: elsewhere the command reports so, and what the Windows
// code shares with the tests stays unused.
#![cfg_attr(not(windows), allow(dead_code, unused_imports))]

use std::path::{Path, PathBuf};
use std::process::ExitCode;

use clap::Subcommand;
use serde_json::{json, Value as Json};

use ras_i18n::{tr, trf};

use crate::BuildArgs;

#[derive(Subcommand)]
pub enum ExcelCommand {
    /// プロジェクトをブックのコピーに書き込み、Excel で関数を実行する（ダイアログを読み取って応答し、エラーの位置を .ras で示し、変更されたブックとの差分を表示する。Windows のみ）
    Run {
        /// 実行する関数（Module.func または func）
        entry: String,
        /// 関数に渡す引数（整数・true / false はその型で、それ以外は文字列で渡す）
        args: Vec<String>,
        #[command(flatten)]
        answers: Answers,
        #[command(flatten)]
        common: Common,
    },
    /// プロジェクトをブックのコピーに書き込み、Excel の VBE で VBA をコンパイルする（コンパイル エラーの位置を .ras で示す。Windows のみ）
    Compile {
        #[command(flatten)]
        common: Common,
    },
    /// 元のマクロのブックと、プロジェクトを書き込んだブックで同じ関数を同じ引数で実行し、結果のブック・戻り値・ダイアログを比べる（移植の確認。Windows のみ）
    Compare {
        /// 実行する関数（Module.func または func）
        entry: String,
        /// 関数に渡す引数（整数・true / false はその型で、それ以外は文字列で渡す）
        args: Vec<String>,
        /// 比べる元のブック（そのマクロのまま実行する）
        #[arg(long, value_name = "FILE")]
        baseline: PathBuf,
        /// 元のブックで実行するマクロ（省略時は実行する関数と同じ名前）
        #[arg(long, value_name = "MACRO")]
        baseline_entry: Option<String>,
        /// 比べないセル（シート名、または シート名!A1:C3。繰り返し指定できる）
        #[arg(long, value_name = "SHEET[!RANGE]")]
        ignore: Vec<String>,
        /// 応答（--msgbox・--inputbox は両方の実行で表示された順に使う。--dialog は移植の dialog モジュールに渡す）
        #[command(flatten)]
        answers: Answers,
        #[command(flatten)]
        common: Common,
    },
}

/// The answers of `ras excel run` for the dialogs the run shows.
#[derive(clap::Args, Default)]
pub struct Answers {
    /// MsgBox の応答（vbYes など。表示された順に使う。指定がなければ既定の応答）
    #[arg(long, value_name = "RESULT")]
    msgbox: Vec<String>,
    /// InputBox・Application.InputBox の応答（入力する文字列。表示された順に使い、OK を押す）
    #[arg(long, value_name = "TEXT")]
    inputbox: Vec<String>,
    /// ファイルを開くダイアログ（GetOpenFilename・FileDialog）の応答（パス。表示された順に使い、開くを押す。false でキャンセル）
    #[arg(long, value_name = "PATH")]
    open_file: Vec<String>,
    /// 名前を付けて保存するダイアログ（GetSaveAsFilename など）の応答（パス。表示された順に使い、保存を押す。false でキャンセル）
    #[arg(long, value_name = "PATH")]
    save_file: Vec<String>,
    /// dialog モジュールの choose / Dialog.show() の応答（押すボタン、または 見出し=値|…|ボタン。複数指定すると表示された順に使う）
    #[arg(long, value_name = "ANSWER")]
    dialog: Vec<String>,
}

#[derive(clap::Args)]
pub struct Common {
    /// 対象ブック（省略時は ras.toml の project.workbook）
    #[arg(long, value_name = "FILE")]
    book: Option<PathBuf>,
    /// Excel の画面を表示する
    #[arg(long)]
    visible: bool,
    /// 結果を JSON で標準出力に出す
    #[arg(long)]
    json: bool,
    /// ブックの VBE 上で編集された RAS 管理モジュール（ドリフト）と同名の手書きモジュールを上書きする
    #[arg(long)]
    overwrite: bool,
    /// これより長くかかったら Excel を終了させる（秒、0 で無制限）
    #[arg(long, value_name = "SECS", default_value_t = 600)]
    timeout: u64,
    /// 終了後も Excel を閉じずに残す（--visible と使う）
    #[arg(long)]
    keep_open: bool,
    #[command(flatten)]
    build: BuildArgs,
}

/// Where the VBA code a dialog points at is in the `.ras` sources.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct RasLocation {
    pub file: String,
    pub line: u32,
}

/// The source line of the code-pane line `line` of module `module`, from `build/<module>.rasmap`
/// (the nearest mapped line at or above it).
pub fn ras_location(build: &Path, module: &str, line: u32) -> Option<RasLocation> {
    let text = std::fs::read_to_string(build.join(format!("{module}.rasmap"))).ok()?;
    let map: Json = serde_json::from_str(&text).ok()?;
    let sources = map["sources"].as_array()?;
    let best = map["mappings"]
        .as_array()?
        .iter()
        .filter_map(|m| {
            let m = m.as_array()?;
            Some((
                m.first()?.as_u64()?,
                m.get(1)?.as_u64()?,
                m.get(2)?.as_u64()?,
            ))
        })
        .filter(|(vba, _, _)| *vba <= line as u64)
        .max_by_key(|(vba, _, _)| *vba)?;
    Some(RasLocation {
        file: sources.get(best.1 as usize)?.as_str()?.to_string(),
        line: best.2 as u32,
    })
}

/// The name `Application.Run` knows `entry` (`Module.func` or `func`) by: a RAS name that VBA
/// reserves is written with `_` after it (`write` → `write_`, the module `Borders` →
/// `Borders_`). Looked up in the generated modules of `build/`; `entry` itself when it is not
/// found there.
pub fn vba_entry(build: &Path, codepage: u16, entry: &str) -> String {
    let (module, func) = match entry.rsplit_once('.') {
        Some((m, f)) => (Some(m), f),
        None => (None, entry),
    };
    let Ok(dir) = std::fs::read_dir(build) else {
        return entry.to_string();
    };
    let mut files: Vec<PathBuf> = dir
        .flatten()
        .map(|e| e.path())
        .filter(|p| p.extension().is_some_and(|e| e == "bas"))
        .filter(|p| {
            module.is_none_or(|m| {
                p.file_stem().is_some_and(|s| {
                    let s = s.to_string_lossy();
                    s.eq_ignore_ascii_case(m)
                        || s.strip_suffix('_')
                            .is_some_and(|s| s.eq_ignore_ascii_case(m))
                })
            })
        })
        .collect();
    files.sort();
    for file in files {
        let Ok(bytes) = std::fs::read(&file) else {
            continue;
        };
        for line in ras_compiler::emit::decode(&bytes, codepage).lines() {
            let rest = line.strip_prefix("Public ").unwrap_or(line);
            let Some(rest) = rest
                .strip_prefix("Sub ")
                .or_else(|| rest.strip_prefix("Function "))
            else {
                continue;
            };
            let name = rest.split('(').next().unwrap_or_default().trim();
            if name.eq_ignore_ascii_case(func)
                || name
                    .strip_suffix('_')
                    .is_some_and(|n| n.eq_ignore_ascii_case(func))
            {
                let stem = file.file_stem().unwrap_or_default().to_string_lossy();
                return format!("{stem}.{name}");
            }
        }
    }
    entry.to_string()
}

/// What `Application.Run` is given for the procedure `vba` (`Module.proc`) of the workbook
/// `book_name`: `'Book.xlsm'!Module.proc`. A procedure of its module's name (`Cf2.cf2`) is not
/// found that way (nor alone), so the name is quoted: `'Book.xlsm'!'Cf2.cf2'` (Excel 2021).
pub fn run_name(book_name: &str, vba: &str) -> String {
    let book = book_name.replace('\'', "''");
    match vba.split_once('.') {
        Some((module, proc)) if module.eq_ignore_ascii_case(proc) => format!("'{book}'!'{vba}'"),
        _ => format!("'{book}'!{vba}"),
    }
}

/// The error a RAS macro entry reports itself (a `MsgBox` titled "RAS", spec §12.4).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct RasError {
    pub number: i32,
    pub description: String,
    pub location: Option<RasLocation>,
}

/// Reads the message of a RAS error box: the description, a blank line, `Where: Proc (file:line)`
/// and `Number: n` (the labels in the language of the build).
pub fn ras_error(title: &str, text: &str) -> Option<RasError> {
    if title != "RAS" {
        return None;
    }
    let lines: Vec<&str> = text
        .lines()
        .map(str::trim)
        .filter(|l| !l.is_empty())
        .collect();
    let number = lines
        .last()?
        .rsplit_once(':')?
        .1
        .trim()
        .parse::<i32>()
        .ok()?;
    let location = lines.iter().rev().find_map(|l| {
        let inner = l.strip_suffix(')')?.rsplit_once('(')?.1;
        let (file, line) = inner.rsplit_once(':')?;
        Some(RasLocation {
            file: file.to_string(),
            line: line.parse().ok()?,
        })
    });
    // The description is what comes before the place (when there is one) and the number.
    let tail = if lines.len() >= 3 { 2 } else { 1 };
    Some(RasError {
        number,
        description: lines[..lines.len() - tail].join(" "),
        location,
    })
}

/// A cell `ras excel compare --ignore` leaves out: a sheet (`Sheet`) or a range of one (`Sheet!A1:C3`).
#[derive(Clone, Debug)]
pub struct Ignored {
    sheet: String,
    range: Option<ras_workbook::RangeRef>,
}

impl Ignored {
    pub fn parse(text: &str) -> Result<Ignored, String> {
        let (sheet, range) = match text.rsplit_once('!') {
            Some((sheet, range)) => {
                let r =
                    ras_workbook::RangeRef::parse(&range.replace('$', "")).ok_or_else(|| {
                        trf!(
                        "--ignore の範囲 `{range}` を読み取れません（A1 や A1:C3 の形で書きます）",
                        "Cannot read the range `{range}` of --ignore (write it as A1 or A1:C3)"
                    )
                    })?;
                (sheet, Some(r))
            }
            None => (text, None),
        };
        let sheet = sheet.trim_matches('\'').to_string();
        Ok(Ignored { sheet, range })
    }

    fn covers(&self, sheet: &str, at: ras_workbook::CellRef) -> bool {
        self.sheet.eq_ignore_ascii_case(sheet) && self.range.is_none_or(|r| r.contains(at))
    }
}

/// Leaves out of `d` the cells that `ignored` covers.
pub fn without_ignored(
    mut d: ras_workbook::diff::Diff,
    ignored: &[Ignored],
) -> ras_workbook::diff::Diff {
    d.cells
        .retain(|c| !ignored.iter().any(|i| i.covers(&c.sheet, c.at)));
    d
}

/// What `ras excel compare` compares.
pub struct Comparison<'a> {
    pub entry: &'a str,
    pub args: &'a [String],
    pub baseline: &'a Path,
    pub baseline_entry: Option<&'a str>,
    pub ignore: &'a [String],
    pub answers: &'a Answers,
}

/// `ras excel run` / `ras excel compile`.
pub fn cmd(root: &Path, action: &ExcelCommand) -> Result<ExitCode, String> {
    #[cfg(windows)]
    {
        win::cmd(root, action)
    }
    #[cfg(not(windows))]
    {
        let _ = (root, action);
        Err(tr!(
            "ras excel は Windows でだけ使えます（Excel を COM で操作します）",
            "ras excel works on Windows only (it drives Excel over COM)"
        )
        .into())
    }
}

/// The output of a run, as text and as JSON.
#[derive(Default)]
struct Outcome {
    lines: Vec<String>,
    json: serde_json::Map<String, Json>,
    failed: bool,
}

/// How many run folders `build/excel/` keeps.
const KEEP_RUNS: usize = 5;

/// A new folder `build/excel/<stamp>` for a run; the older ones beyond [`KEEP_RUNS`] go.
fn run_dir(root: &Path) -> Result<PathBuf, String> {
    let base = root.join("build").join("excel");
    std::fs::create_dir_all(&base).map_err(|e| format!("{}: {e}", base.display()))?;
    let mut old: Vec<PathBuf> = std::fs::read_dir(&base)
        .map(|r| {
            r.flatten()
                .map(|e| e.path())
                .filter(|p| p.is_dir())
                .collect()
        })
        .unwrap_or_default();
    old.sort();
    while old.len() >= KEEP_RUNS {
        // A folder whose workbook another Excel still holds stays.
        let _ = std::fs::remove_dir_all(old.remove(0));
    }
    let stamp = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_millis())
        .unwrap_or_default();
    let dir = base.join(format!("run-{stamp}"));
    std::fs::create_dir_all(&dir).map_err(|e| format!("{}: {e}", dir.display()))?;
    Ok(dir)
}

/// Copies `book` into `dir` (as `dir/in/<name>`) and writes the project into the copy offline,
/// as `dir/<name>` (an `.xlsx` becomes an `.xlsm`). `None` when it could not be written (the
/// pack has reported why).
pub fn pack_copy(
    root: &Path,
    build: &BuildArgs,
    book: &Path,
    overwrite: bool,
    dir: &Path,
    test_bridge: bool,
) -> Result<Option<PathBuf>, String> {
    let name = book
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_default();
    let xlsx = Path::new(&name)
        .extension()
        .is_some_and(|e| e.eq_ignore_ascii_case("xlsx"));
    let packed_name = if xlsx {
        format!(
            "{}.xlsm",
            Path::new(&name)
                .file_stem()
                .unwrap_or_default()
                .to_string_lossy()
        )
    } else {
        name.clone()
    };
    let input = dir.join("in");
    std::fs::create_dir_all(&input).map_err(|e| format!("{}: {e}", input.display()))?;
    let copy = input.join(&name);
    std::fs::copy(book, &copy).map_err(|e| format!("{}: {e}", book.display()))?;
    let packed = dir.join(&packed_name);
    let code = crate::cmd_pack(
        root,
        build,
        &crate::PackArgs {
            book: Some(&copy),
            convert: xlsx,
            output: Some(&packed),
            overwrite,
            quiet: true,
            test_bridge,
            web: None,
            keep_web: true,
        },
    )?;
    Ok((code == ExitCode::SUCCESS).then_some(packed))
}

#[cfg(windows)]
pub use win::{open, start_excel, Excel};

#[cfg(windows)]
mod win {
    use super::*;
    use ras_excel::dialog::{Kind, Mode};
    use ras_excel::watch::{self, CallGuard, Event, Location};
    use ras_sync::disp::{Arg, ComError, Obj};
    use ras_workbook::diff;

    /// The Excel of a run: quit (and ended if it does not quit) when dropped.
    pub struct Excel {
        app: Option<Obj>,
        pub pid: u32,
        keep_open: bool,
    }

    impl Excel {
        fn app(&self) -> &Obj {
            self.app.as_ref().expect("Excel")
        }

        /// Whether its process still runs.
        pub fn is_running(&self) -> bool {
            watch::is_running(self.pid)
        }
    }

    impl Drop for Excel {
        fn drop(&mut self) {
            if self.keep_open {
                return;
            }
            if let Some(app) = self.app.take() {
                if let Ok(books) = app.object("Workbooks", &[]) {
                    let count = books
                        .get("Count", &[])
                        .ok()
                        .and_then(|v| v.int())
                        .unwrap_or(0);
                    for i in (1..=count).rev() {
                        if let Ok(b) = books.object("Item", &[Arg::Int(i)]) {
                            let _ = b.call("Close", &[Arg::Bool(false)]);
                        }
                    }
                }
                let _ = app.call("Quit", &[]);
            }
            for _ in 0..50 {
                if !watch::is_running(self.pid) {
                    return;
                }
                std::thread::sleep(std::time::Duration::from_millis(100));
            }
            watch::terminate(self.pid);
        }
    }

    fn com_error(e: ComError) -> String {
        e.description
    }

    pub fn cmd(root: &Path, action: &ExcelCommand) -> Result<ExitCode, String> {
        let (common, entry) = match action {
            ExcelCommand::Run {
                entry,
                args,
                answers,
                common,
            } => (common, Some((entry.as_str(), args.as_slice(), answers))),
            ExcelCommand::Compile { common } => (common, None),
            ExcelCommand::Compare {
                entry,
                args,
                baseline,
                baseline_entry,
                ignore,
                answers,
                common,
            } => {
                return compare(
                    root,
                    &Comparison {
                        entry,
                        args,
                        baseline,
                        baseline_entry: baseline_entry.as_deref(),
                        ignore,
                        answers,
                    },
                    common,
                )
            }
        };
        let cfg = ras_compiler::load_config(root)?;
        let Some(book) = crate::workbook_path(root, &cfg, common.book.as_deref()) else {
            return Err(tr!("対象ブックが指定されていません。--book か ras.toml の project.workbook で指定してください", "No workbook specified. Specify it with --book or project.workbook in ras.toml").into());
        };
        if !book.is_file() {
            return Err(trf!("{} が見つかりません", "{} not found", book.display()));
        }
        // The project is written into a copy: the workbook itself is not touched.
        let dir = run_dir(root)?;
        let Some(packed) = pack_copy(root, &common.build, &book, common.overwrite, &dir, false)?
        else {
            // Not written: compile errors and the like (reported by the pack).
            return Ok(ExitCode::from(2));
        };
        let packed_name = packed
            .file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_default();
        let before = dir.join("before");
        std::fs::create_dir_all(&before).map_err(|e| e.to_string())?;
        std::fs::copy(&packed, before.join(&packed_name)).map_err(|e| e.to_string())?;

        let mut out = Outcome::default();
        out.json
            .insert("workbook".into(), json!(packed.display().to_string()));
        let excel = start_excel(common.visible, common.keep_open && common.visible)?;
        if excel.pid != 0 {
            watch::set_quiet(true);
            watch::watch(excel.pid, Mode::Locate);
        }
        let wb = match open(&excel, &packed) {
            Ok(wb) => wb,
            Err(e) => {
                out.failed = true;
                out.lines.push(trf!(
                    "ブックを開けませんでした: {}",
                    "Could not open the workbook: {}",
                    e.description
                ));
                out.json.insert(
                    "error".into(),
                    json!({"number": e.number, "description": e.description}),
                );
                report_events(root, &excel, &mut out);
                return finish(common, out);
            }
        };
        let book_name = wb
            .get("Name", &[])
            .map(|v| v.string())
            .unwrap_or(packed_name.clone());
        match entry {
            None => compile(root, &excel, &wb, &mut out),
            Some((entry, args, answers)) => run(
                root,
                &excel,
                &book_name,
                entry,
                args,
                answers,
                common.timeout,
                &mut out,
            ),
        }
        if entry.is_some() && !watch::is_running(excel.pid) {
            out.lines.push(
                tr!(
                    "Excel が終了したため、ブックの変更は確認できません",
                    "Excel has ended, so the changes of the workbooks cannot be checked"
                )
                .into(),
            );
        } else if entry.is_some() {
            changes(&excel, &dir, &before, &mut out);
        }
        drop(wb);
        drop(excel);
        finish(common, out)
    }

    /// A new Excel of our own (not the user's), minimized unless `visible`.
    pub fn start_excel(visible: bool, keep_open: bool) -> Result<Excel, String> {
        // Errors that leave a class module (a class of the project, `Dialog`, a test's arrow
        // function) go on to the caller's handler, as they do in JavaScript, instead of stopping
        // VBA in the class.
        let app = ras_sync::setup::with_break_on_unhandled_errors(|| {
            let app = Obj::create("Excel.Application")?;
            // The VBE reads its options when it is first reached.
            let _ = app
                .object("VBE", &[])
                .and_then(|vbe| vbe.get("Version", &[]));
            Ok::<_, ComError>(app)
        })
        .map_err(|e| {
            trf!(
                "Excel を起動できませんでした: {}",
                "Could not start Excel: {}",
                e.description
            )
        })?;
        let hwnd = app.get("Hwnd", &[]).ok().and_then(|v| v.int()).unwrap_or(0);
        let pid = watch::process_of_window(hwnd as isize);
        let excel = Excel {
            app: Some(app),
            pid,
            keep_open,
        };
        let app = excel.app();
        // Shown even when not asked to: a hidden Excel behaves differently (`Worksheet.Activate`
        // does not switch to its workbook, and `Range.Select` then fails). Not minimized either:
        // a minimized Excel fails `Validation.Add` with error 1004 (Excel 2021). Out of sight
        // instead, at its normal size off the screen, placed before it is shown (it does not
        // take the focus, and Excel does not keep the place for the next start).
        if !visible {
            // xlNormal
            let _ = app.put("WindowState", Arg::Int(-4143));
            let _ = app.put("Left", Arg::Int(-30000));
            let _ = app.put("Top", Arg::Int(-30000));
        }
        let _ = app.put("Visible", Arg::Bool(true));
        // msoAutomationSecurityLow: the macros of the workbook run, as they do in the user's Excel.
        let _ = app.put("AutomationSecurity", Arg::Int(1));
        Ok(excel)
    }

    /// Opens `file` in `excel`.
    pub fn open(excel: &Excel, file: &Path) -> Result<Obj, ComError> {
        let path = file.display().to_string();
        let _guard = CallGuard::new();
        excel
            .app()
            .object("Workbooks", &[])
            .and_then(|b| b.object("Open", &[Arg::Str(&path)]))
    }

    /// Debug > Compile VBAProject of the VBE (control 578).
    fn compile(root: &Path, excel: &Excel, wb: &Obj, out: &mut Outcome) {
        let app = excel.app();
        let compiled = (|| -> Result<bool, ComError> {
            let vbe = app.object("VBE", &[])?;
            let project = wb.object("VBProject", &[])?;
            vbe.put_ref("ActiveVBProject", Arg::Obj(&project))?;
            let control = vbe
                .object("CommandBars", &[])?
                .object("FindControl", &[Arg::Int(1), Arg::Int(578)])?;
            // Disabled when the project is compiled already.
            if control.get("Enabled", &[])?.int().unwrap_or(0) == 0 {
                return Ok(false);
            }
            let _guard = CallGuard::new();
            control.call("Execute", &[])?;
            // The VBE shows a compile error after `Execute` has returned: the watcher goes on
            // (the guard) until a dialog has come and gone, or none came.
            let started = std::time::Instant::now();
            loop {
                std::thread::sleep(std::time::Duration::from_millis(150));
                let open = !watch::open_dialogs(excel.pid).is_empty();
                let waited = started.elapsed().as_millis();
                if waited > 60_000 || (!open && (watch::event_count() > 0 || waited > 2_000)) {
                    break;
                }
            }
            Ok(true)
        })();
        if let Err(e) = compiled {
            out.failed = true;
            out.lines.push(trf!(
                "VBE を操作できませんでした: {}{}",
                "Could not drive the VBE: {}{}",
                e.description,
                trust_hint()
            ));
            out.json.insert(
                "error".into(),
                json!({"number": e.number, "description": e.description}),
            );
            return;
        }
        let mut events = watch::take_events();
        // The VBE leaves the selection on the error (no break mode, nothing to reset).
        for e in events
            .iter_mut()
            .filter(|e| e.dialog.kind() == Kind::VbeMessage)
        {
            if e.location.is_none() {
                e.location = watch::locate_in(&app.0);
            }
        }
        let errors = events
            .iter()
            .filter(|e| e.dialog.kind() == Kind::VbeMessage)
            .count();
        report(root, &events, out);
        if errors > 0 {
            out.failed = true;
        } else {
            out.lines
                .push(tr!("コンパイル エラーはありません", "No compile errors").into());
        }
        out.json.insert("compiled".into(), json!(errors == 0));
    }

    fn arg(s: &str) -> Arg<'_> {
        match s {
            "true" => Arg::Bool(true),
            "false" => Arg::Bool(false),
            _ => s.parse::<i32>().map(Arg::Int).unwrap_or(Arg::Str(s)),
        }
    }

    /// What a call of a macro gave.
    struct Invoked {
        /// The text of the return value (`None` for Empty), or the error of the call.
        result: Result<Option<String>, ComError>,
        events: Vec<Event>,
        seconds: f64,
        timed_out: bool,
        /// The error RAS caught at a macro entry or an event, told by `RAS_LastError` (spec
        /// §12.4.1) instead of a dialog.
        last_error: Option<LastError>,
    }

    /// `RAS_LastError()`: `Array(number, description, macro or event, .ras file, line)`.
    #[derive(Clone, Debug, PartialEq)]
    struct LastError {
        number: i32,
        description: String,
        procedure: String,
        file: String,
        line: i32,
    }

    impl LastError {
        fn of(v: &ras_sync::disp::Value) -> Option<LastError> {
            let e = v.elements()?;
            let text = |i: usize| e.get(i).and_then(|v| v.text()).unwrap_or_default();
            let int = |i: usize| text(i).trim().parse::<i32>().unwrap_or(0);
            Some(LastError {
                number: int(0),
                description: text(1),
                procedure: text(2),
                file: text(3),
                line: int(4),
            })
        }

        fn json(&self) -> Json {
            json!({
                "number": self.number,
                "description": self.description,
                "procedure": self.procedure,
                "ras": (!self.file.is_empty()).then(|| json!({"file": self.file, "line": self.line})),
            })
        }
    }

    impl Invoked {
        /// It stopped at an error: the call failed, or a run-time error (answered with End, or
        /// reported by RAS itself) was shown.
        fn failed(&self) -> bool {
            self.timed_out
                || self.result.is_err()
                || self.last_error.is_some()
                || self.events.iter().any(|e| {
                    e.dialog.kind() == Kind::RuntimeError
                        || ras_error(&e.dialog.title, &e.dialog.texts.join("\n")).is_some()
                })
        }
    }

    /// `Application.Run "'<book>'!<vba>"` with `args`; Excel is ended after `timeout` seconds
    /// (0: no limit).
    fn invoke(excel: &Excel, book_name: &str, vba: &str, args: &[String], timeout: u64) -> Invoked {
        let app = excel.app();
        let macro_name = run_name(book_name, vba);
        let mut call_args = vec![Arg::Str(&macro_name)];
        call_args.extend(args.iter().map(|a| arg(a)));
        // The watchdog: an Excel that is still busy after `timeout` is ended.
        let (done, wait) = std::sync::mpsc::channel::<()>();
        let timed_out = std::sync::Arc::new(std::sync::atomic::AtomicBool::new(false));
        if timeout > 0 {
            let pid = excel.pid;
            let flag = timed_out.clone();
            std::thread::spawn(move || {
                if wait
                    .recv_timeout(std::time::Duration::from_secs(timeout))
                    .is_err_and(|e| e == std::sync::mpsc::RecvTimeoutError::Timeout)
                {
                    flag.store(true, std::sync::atomic::Ordering::SeqCst);
                    watch::terminate(pid);
                }
            });
        }
        // RAS's own error dialogs are turned off, and the error read afterwards (spec §12.4.1):
        // `Run` returns without waiting for a dialog. A workbook without the RAS runtime (the
        // baseline of `compare`) has no such procedures: its dialogs are read as before.
        let quiet = {
            let _guard = CallGuard::new();
            app.call_patiently(
                "Run",
                &[
                    Arg::Str(&run_name(book_name, "RAS_ErrorDialogs")),
                    Arg::Bool(false),
                ],
                10_000,
            )
            .is_ok()
        };
        let last_error = || {
            let _guard = CallGuard::new();
            app.call_patiently(
                "Run",
                &[Arg::Str(&run_name(book_name, "RAS_LastError"))],
                10_000,
            )
            .ok()
            .and_then(|v| LastError::of(&v))
        };
        if quiet {
            // What opening the workbook left (its dialog was shown then).
            let _ = last_error();
        }
        let started = std::time::Instant::now();
        let result = {
            let _guard = CallGuard::new();
            app.call_patiently("Run", &call_args, 10_000)
        };
        let _ = done.send(());
        let seconds = started.elapsed().as_secs_f64();
        let timed_out = timed_out.load(std::sync::atomic::Ordering::SeqCst);
        let last_error = if quiet && !timed_out && excel.is_running() {
            last_error()
        } else {
            None
        };
        let mut events = watch::take_events();
        // `Run` returns as soon as Debug is pressed, leaving VBA in break mode, before the watcher
        // gets to it: where it stopped is read here, and the project reset.
        if !timed_out {
            for e in events
                .iter_mut()
                .filter(|e| matches!(e.dialog.kind(), Kind::RuntimeError | Kind::VbeMessage))
            {
                if e.location.is_none() {
                    e.location = watch::locate_in(&app.0);
                }
                if !e.reset {
                    e.reset = watch::reset_in(&app.0);
                }
            }
        }
        Invoked {
            result: result.map(|v| v.text()),
            events,
            seconds,
            timed_out,
            last_error,
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn run(
        root: &Path,
        excel: &Excel,
        book_name: &str,
        entry: &str,
        args: &[String],
        answers: &Answers,
        timeout: u64,
        out: &mut Outcome,
    ) {
        let open_events = watch::take_events();
        report(root, &open_events, out);
        let codepage = ras_compiler::load_config(root)
            .map(|cfg| cfg.target.codepage)
            .unwrap_or(932);
        let msgbox = match msgbox_answers(answers) {
            Ok(m) => m,
            Err(e) => {
                out.failed = true;
                out.lines.push(e);
                return;
            }
        };
        watch::give_answers(
            msgbox,
            answers.inputbox.clone(),
            answers.open_file.clone(),
            answers.save_file.clone(),
        );
        let build = root.join("build");
        let answer_fn = vba_entry(&build, codepage, "RAS_Dialogs.answerDialog");
        let report_fn = vba_entry(&build, codepage, "RAS_Dialogs.RAS_DialogReport");
        if !answers.dialog.is_empty()
            && !give_dialog_answers(excel, book_name, &answer_fn, &answers.dialog, out)
        {
            return;
        }
        let vba = vba_entry(&build, codepage, entry);
        let ran = invoke(excel, book_name, &vba, args, timeout);
        out.lines.push(trf!(
            "実行: {}({})  {:.1} 秒",
            "Ran: {}({})  {:.1} s",
            entry,
            args.join(", "),
            ran.seconds
        ));
        report(root, &ran.events, out);
        if let Some(e) = &ran.last_error {
            out.lines.push(trf!(
                "エラー {}: {}（{}）",
                "Error {}: {} ({})",
                e.number,
                e.description,
                e.procedure
            ));
            if !e.file.is_empty() {
                out.lines.push(format!("    {}:{}", e.file, e.line));
            }
            out.json.insert("error".into(), e.json());
        }
        dialog_report(
            excel,
            book_name,
            &report_fn,
            !answers.dialog.is_empty(),
            out,
        );
        out.json.insert("entry".into(), json!(entry));
        out.json.insert("args".into(), json!(args));
        out.json.insert("seconds".into(), json!(ran.seconds));
        out.failed |= ran.failed();
        if ran.timed_out {
            out.lines.push(trf!("{timeout} 秒で終わらなかったため、Excel を終了させました（--timeout で変えられます）", "It did not end in {timeout} s, so Excel was ended (--timeout changes it)"));
            out.json.insert("timedOut".into(), json!(true));
            return;
        }
        match &ran.result {
            Ok(text) => {
                if let Some(t) = text {
                    out.lines.push(trf!("戻り値: {}", "Returned: {}", t));
                }
                out.json.insert("returned".into(), json!(text));
            }
            Err(e) => {
                // The error of the dialog says more than what Run reports after a reset.
                let shown = ran
                    .events
                    .iter()
                    .any(|e| matches!(e.dialog.kind(), Kind::RuntimeError | Kind::VbeMessage));
                if !shown {
                    out.lines.push(trf!(
                        "エラー {}: {}",
                        "Error {}: {}",
                        e.number,
                        e.description
                    ));
                }
                out.json.insert(
                    "error".into(),
                    json!({"number": e.number, "description": e.description}),
                );
            }
        }
    }

    /// The `--msgbox` / `--inputbox` / `--open-file` / `--save-file` answers no dialog used.
    fn unused_answers() -> Vec<String> {
        let (msgbox, inputbox, open, save) = watch::unused_answers();
        msgbox
            .iter()
            .map(|v| format!("--msgbox {}", crate::run::msgbox_name(*v as i64)))
            .chain(inputbox.iter().map(|t| format!("--inputbox {t}")))
            .chain(open.iter().map(|t| format!("--open-file {t}")))
            .chain(save.iter().map(|t| format!("--save-file {t}")))
            .collect()
    }

    /// The `--msgbox` answers as the results of `MsgBox` (`vbYes` → 6).
    fn msgbox_answers(answers: &Answers) -> Result<Vec<i32>, String> {
        answers
            .msgbox
            .iter()
            .map(|m| crate::run::msgbox_answer(m).map(|v| v as i32))
            .collect()
    }

    /// Gives `--dialog` to the `dialog` module of the workbook (`RAS_Dialogs.answerDialog`):
    /// false when it cannot (the project does not use the module).
    fn give_dialog_answers(
        excel: &Excel,
        book_name: &str,
        vba: &str,
        answers: &[String],
        out: &mut Outcome,
    ) -> bool {
        let app = excel.app();
        let macro_name = run_name(book_name, vba);
        for a in answers {
            let given = {
                let _guard = CallGuard::new();
                app.call_patiently("Run", &[Arg::Str(&macro_name), Arg::Str(a)], 10_000)
            };
            if let Err(e) = given {
                out.failed = true;
                out.lines.push(trf!(
                    "--dialog の応答を渡せませんでした（プロジェクトが dialog モジュールを使っていない可能性があります）: {}",
                    "Could not give the answers of --dialog (the project may not use the dialog module): {}",
                    e.description
                ));
                return false;
            }
        }
        true
    }

    /// The dialogs of the `dialog` module answered from `--dialog`, and the answers not used
    /// (`RAS_Dialogs.RAS_DialogReport`), with the MsgBox / InputBox answers not used.
    fn dialog_report(excel: &Excel, book_name: &str, vba: &str, asked: bool, out: &mut Outcome) {
        let mut unused = unused_answers();
        let mut answered: Vec<String> = Vec::new();
        if asked && watch::is_running(excel.pid) {
            let macro_name = run_name(book_name, vba);
            let told = {
                let _guard = CallGuard::new();
                excel
                    .app()
                    .call_patiently("Run", &[Arg::Str(&macro_name)], 10_000)
            };
            if let Ok(Some(text)) = told.map(|v| v.text()) {
                for line in text.lines().filter(|l| !l.is_empty()) {
                    match line.strip_prefix('?') {
                        Some(a) => unused.push(format!("--dialog {a}")),
                        None => answered.push(line.to_string()),
                    }
                }
            }
        }
        for a in &answered {
            out.lines.push(format!("[Dialog] {a}"));
        }
        for u in &unused {
            out.lines
                .push(trf!("使わなかった応答: {}", "Answer not used: {}", u));
        }
        if !answered.is_empty() {
            out.json.insert("answeredDialogs".into(), json!(answered));
        }
        if !unused.is_empty() {
            out.json.insert("unusedAnswers".into(), json!(unused));
        }
    }

    fn report_events(root: &Path, _excel: &Excel, out: &mut Outcome) {
        let events = watch::take_events();
        report(root, &events, out);
    }

    fn location_json(root: &Path, l: &Location) -> Json {
        let ras = ras_location(&root.join("build"), &l.module, l.line);
        json!({
            "module": l.module,
            "line": l.line,
            "code": l.code,
            "ras": ras.map(|r| json!({"file": r.file, "line": r.line})),
        })
    }

    /// The dialogs, as lines and as `dialogs` of the JSON.
    fn report(root: &Path, events: &[Event], out: &mut Outcome) {
        let list = out
            .json
            .entry("dialogs")
            .or_insert_with(|| json!([]))
            .as_array_mut()
            .map(std::mem::take)
            .unwrap_or_default();
        let mut list = list;
        for e in events {
            let d = &e.dialog;
            let kind = match d.kind() {
                Kind::RuntimeError => "runtimeError",
                Kind::VbeMessage => "compileError",
                Kind::Input => "input",
                Kind::File => "file",
                Kind::Message => "message",
                Kind::Other => "other",
            };
            let text = d.texts.join("\n");
            let one_line = text
                .lines()
                .map(str::trim)
                .filter(|l| !l.is_empty())
                .collect::<Vec<_>>()
                .join(" / ");
            let raised = ras_error(&d.title, &text);
            let label = match d.kind() {
                Kind::RuntimeError => match d.runtime_error() {
                    Some((n, desc)) => {
                        trf!("実行時エラー {}: {}", "Run-time error {}: {}", n, desc)
                    }
                    None => text.clone(),
                },
                // "Compile error:" and the message, as the VBE words it.
                Kind::VbeMessage => one_line.clone(),
                _ => match &raised {
                    Some(r) => trf!("エラー {}: {}", "Error {}: {}", r.number, r.description),
                    None => format!("[{}] {}", d.title, one_line),
                },
            };
            let answer = match &e.answer {
                Some(a) if !a.is_empty() => format!(" → {a}"),
                Some(_) => tr!(" → 閉じた", " → closed").into(),
                None => String::new(),
            };
            out.lines.push(format!("{label}{answer}"));
            if let Some(RasError {
                location: Some(r), ..
            }) = &raised
            {
                out.lines.push(format!("    {}:{}", r.file, r.line));
            } else if let Some(l) = &e.location {
                match ras_location(&root.join("build"), &l.module, l.line) {
                    Some(r) => out.lines.push(format!(
                        "    {}:{}  ({} {}: {})",
                        r.file, r.line, l.module, l.line, l.code
                    )),
                    None => out
                        .lines
                        .push(format!("    {} {}: {}", l.module, l.line, l.code)),
                }
            } else if matches!(d.kind(), Kind::RuntimeError | Kind::VbeMessage) {
                out.lines.push(
                    format!(
                        "    {}",
                        tr!(
                            "（位置は読み取れませんでした",
                            "(the location could not be read"
                        )
                    ) + &trust_hint()
                        + ")",
                );
            }
            let mut item = json!({
                "kind": kind,
                "title": d.title,
                "texts": d.texts,
                "answer": e.answer,
                "reset": e.reset,
                "location": e.location.as_ref().map(|l| location_json(root, l)),
            });
            if let Some((n, desc)) = d.runtime_error() {
                item["error"] = json!({"number": n, "description": desc});
            }
            if let Some(r) = &raised {
                item["kind"] = json!("rasError");
                item["error"] = json!({"number": r.number, "description": r.description});
                item["location"] = json!({
                    "ras": r.location.as_ref().map(|l| json!({"file": l.file, "line": l.line})),
                });
            }
            list.push(item);
        }
        out.json.insert("dialogs".into(), Json::Array(list));
    }

    fn trust_hint() -> String {
        tr!("。`ras setup` を実行するか、Excel の［トラスト センター］→［マクロの設定］で「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」をオンにしてください", ". Run `ras setup`, or turn on \"Trust access to the VBA project object model\" in Excel's Trust Center > Macro Settings").into()
    }

    /// A workbook open after a run, and the copy saved of it.
    struct Saved {
        name: String,
        /// Where it was opened from (empty for a new workbook that was never saved).
        full: String,
        /// The copy (`None` for a new workbook, or when it could not be saved).
        copy: Option<PathBuf>,
    }

    /// Saves a copy of each open workbook into `into`; what could not be saved goes to `out`.
    fn save_books(excel: &Excel, into: &Path, out: &mut Outcome) -> Vec<Saved> {
        let _ = std::fs::create_dir_all(into);
        let mut list = Vec::new();
        let Ok(books) = excel.app().object("Workbooks", &[]) else {
            return list;
        };
        let count = books
            .get("Count", &[])
            .ok()
            .and_then(|v| v.int())
            .unwrap_or(0);
        for i in 1..=count {
            let Ok(b) = books.object("Item", &[Arg::Int(i)]) else {
                continue;
            };
            let name = b.get("Name", &[]).map(|v| v.string()).unwrap_or_default();
            let dir_of = b.get("Path", &[]).map(|v| v.string()).unwrap_or_default();
            let full = if dir_of.is_empty() {
                String::new()
            } else {
                b.get("FullName", &[])
                    .map(|v| v.string())
                    .unwrap_or_default()
            };
            let mut copy = None;
            if !full.is_empty() {
                let file = into.join(&name);
                let saved = {
                    let _guard = CallGuard::new();
                    b.call("SaveCopyAs", &[Arg::Str(&file.display().to_string())])
                };
                match saved {
                    Ok(_) => copy = Some(file),
                    Err(e) => out.lines.push(trf!(
                        "{} を保存できませんでした: {}",
                        "Could not save {}: {}",
                        name,
                        com_error(e)
                    )),
                }
            }
            list.push(Saved { name, full, copy });
        }
        let _ = watch::take_events();
        list
    }

    /// Saves a copy of each open workbook and compares it with the file it was opened from.
    fn changes(excel: &Excel, dir: &Path, before: &Path, out: &mut Outcome) {
        let mut list = Vec::new();
        for book in save_books(excel, &dir.join("after"), out) {
            let Saved { name, full, copy } = book;
            let ours = Path::new(&full).parent() == Some(dir) && before.join(&name).is_file();
            let original = if ours {
                before.join(&name)
            } else {
                PathBuf::from(&full)
            };
            if full.is_empty() || !original.is_file() {
                out.lines.push(trf!(
                    "新しいブック {}（保存されていません）",
                    "New workbook {} (not saved)",
                    name
                ));
                list.push(json!({"name": name, "new": true}));
                continue;
            }
            let Some(copy) = copy else {
                continue;
            };
            match crate::book::compare(&original, &copy) {
                Ok(d) if d.is_empty() => {
                    out.lines.push(trf!("{}: 変更なし", "{}: unchanged", name));
                    list.push(json!({"name": name, "path": full, "changed": false}));
                }
                Ok(d) => {
                    out.lines.push(trf!("{} の変更:", "Changes of {}:", name));
                    out.lines
                        .extend(diff::text(&d, 50).lines().map(|l| format!("  {l}")));
                    list.push(json!({"name": name, "path": full, "changed": true, "saved": copy.display().to_string(), "diff": diff::to_json(&d)}));
                }
                Err(e) => out.lines.push(format!("{name}: {e}")),
            }
        }
        out.json.insert("workbooks".into(), Json::Array(list));
    }

    /// One side of `ras excel compare`: what the run gave and the workbooks it left.
    struct Side {
        label: String,
        book: PathBuf,
        macro_name: String,
        /// The run; `None` when the workbook could not be opened (`error`).
        ran: Option<Invoked>,
        error: Option<String>,
        /// The dialogs shown, as lines and as JSON (from opening the workbook on).
        lines: Vec<String>,
        dialogs: Vec<Json>,
        books: Vec<Saved>,
    }

    /// Opens `book` in an Excel of its own, runs `vba` and saves the open workbooks into `after`.
    /// `root`: where the `.rasmap` files are (the project for the port).
    #[allow(clippy::too_many_arguments)]
    fn run_side(
        root: &Path,
        label: String,
        common: &Common,
        book: &Path,
        vba: &str,
        args: &[String],
        answers: &Answers,
        dialog: Option<&str>,
        after: &Path,
    ) -> Side {
        let mut side = Side {
            label,
            book: book.to_path_buf(),
            macro_name: vba.to_string(),
            ran: None,
            error: None,
            lines: Vec::new(),
            dialogs: Vec::new(),
            books: Vec::new(),
        };
        let mut out = Outcome::default();
        let excel = match start_excel(common.visible, false) {
            Ok(e) => e,
            Err(e) => {
                side.error = Some(e);
                return side;
            }
        };
        if excel.pid != 0 {
            watch::set_quiet(true);
            watch::watch(excel.pid, Mode::Locate);
        }
        match open(&excel, book) {
            Ok(wb) => {
                let name = wb.get("Name", &[]).map(|v| v.string()).unwrap_or_default();
                let mut events = watch::take_events();
                // Each run uses the answers from the first.
                watch::give_answers(
                    msgbox_answers(answers).unwrap_or_default(),
                    answers.inputbox.clone(),
                    answers.open_file.clone(),
                    answers.save_file.clone(),
                );
                let given = match dialog {
                    Some(answer_fn) if !answers.dialog.is_empty() => {
                        give_dialog_answers(&excel, &name, answer_fn, &answers.dialog, &mut out)
                    }
                    _ => true,
                };
                let ran = invoke(&excel, &name, vba, args, common.timeout);
                events.extend(ran.events.iter().cloned());
                report(root, &events, &mut out);
                if !given {
                    side.error = out.lines.last().cloned();
                }
                let unused = unused_answers();
                if !unused.is_empty() {
                    out.lines.push(trf!(
                        "使わなかった応答: {}",
                        "Answers not used: {}",
                        unused.join(", ")
                    ));
                }
                if excel.is_running() {
                    side.books = save_books(&excel, after, &mut out);
                }
                side.ran = Some(ran);
            }
            Err(e) => {
                report(root, &watch::take_events(), &mut out);
                side.error = Some(trf!(
                    "ブックを開けませんでした: {}",
                    "Could not open the workbook: {}",
                    e.description
                ));
            }
        }
        side.lines = out.lines;
        side.dialogs = out
            .json
            .remove("dialogs")
            .and_then(|d| d.as_array().cloned())
            .unwrap_or_default();
        side
    }

    /// A dialog as compared: its kind, text and answer (not where VBA stopped, which differs).
    fn dialog_key(d: &Json) -> String {
        let texts: Vec<String> = d["texts"]
            .as_array()
            .map(|a| {
                a.iter()
                    .flat_map(|t| t.as_str().unwrap_or_default().lines())
                    .map(str::trim)
                    .filter(|l| !l.is_empty())
                    .map(str::to_string)
                    .collect()
            })
            .unwrap_or_default();
        format!(
            "[{}] {} → {}",
            d["kind"].as_str().unwrap_or_default(),
            texts.join(" / "),
            d["answer"].as_str().unwrap_or("-")
        )
    }

    /// What a run returned, as compared and shown.
    fn outcome_of(side: &Side) -> String {
        match (&side.error, &side.ran) {
            (Some(e), _) => e.clone(),
            (None, Some(r)) if r.timed_out => tr!("時間切れ", "timed out").into(),
            (None, Some(r)) => match (&r.last_error, &r.result) {
                (Some(e), _) => trf!("エラー {}", "error {}", e.number),
                (None, Ok(Some(t))) => trf!("戻り値 {}", "returned {}", t),
                (None, Ok(None)) => tr!("戻り値なし", "no return value").into(),
                // `Run` fails with 40040 once Debug is pressed: the dialog has the number.
                (None, Err(e)) => {
                    let shown = r.events.iter().find_map(|e| e.dialog.runtime_error());
                    trf!(
                        "エラー {}",
                        "error {}",
                        shown.map(|(n, _)| n).unwrap_or(e.number)
                    )
                }
            },
            (None, None) => String::new(),
        }
    }

    fn side_json(side: &Side) -> Json {
        let ran = side.ran.as_ref();
        json!({
            "workbook": side.book.display().to_string(),
            "macro": side.macro_name,
            "seconds": ran.map(|r| r.seconds),
            "timedOut": ran.is_some_and(|r| r.timed_out),
            "returned": ran.and_then(|r| r.result.as_ref().ok().cloned().flatten()),
            "error": ran.and_then(|r| match (&r.last_error, &r.result) {
                (Some(e), _) => Some(e.json()),
                (None, Err(e)) => Some(json!({"number": e.number, "description": e.description})),
                _ => None,
            }),
            "failed": ran.is_some_and(Invoked::failed),
            "openError": side.error,
            "dialogs": side.dialogs,
        })
    }

    /// `ras excel compare`: the original macro and the port, on the same input.
    pub fn compare(root: &Path, c: &Comparison, common: &Common) -> Result<ExitCode, String> {
        let ignored = c
            .ignore
            .iter()
            .map(|i| Ignored::parse(i))
            .collect::<Result<Vec<_>, _>>()?;
        let cfg = ras_compiler::load_config(root)?;
        let Some(book) = crate::workbook_path(root, &cfg, common.book.as_deref()) else {
            return Err(tr!("対象ブックが指定されていません。--book か ras.toml の project.workbook で指定してください", "No workbook specified. Specify it with --book or project.workbook in ras.toml").into());
        };
        for f in [&book, &c.baseline.to_path_buf()] {
            if !f.is_file() {
                return Err(trf!("{} が見つかりません", "{} not found", f.display()));
            }
        }
        let dir = run_dir(root)?;
        let Some(packed) = pack_copy(
            root,
            &common.build,
            &book,
            common.overwrite,
            &dir.join("port"),
            false,
        )?
        else {
            return Ok(ExitCode::from(2));
        };
        let port_vba = vba_entry(&root.join("build"), cfg.target.codepage, c.entry);
        let answer_fn = vba_entry(
            &root.join("build"),
            cfg.target.codepage,
            "RAS_Dialogs.answerDialog",
        );
        // A wrong --msgbox stops before Excel is started.
        msgbox_answers(c.answers)?;
        let base_vba = c.baseline_entry.unwrap_or(c.entry).to_string();
        // Both sides run with the workbook and the input files at the same paths (what a
        // macro writes of `ThisWorkbook.Path` or of its inputs is then the same), copied
        // afresh for each.
        let work = dir.join("book");
        let files = dir.join("files");
        let inputs: Vec<(PathBuf, PathBuf)> = c
            .args
            .iter()
            .filter(|a| Path::new(a).is_file())
            .map(|a| {
                let src = std::path::absolute(a).unwrap_or_else(|_| PathBuf::from(a));
                let dst = files.join(src.file_name().unwrap_or_default());
                (src, dst)
            })
            .collect();
        let args: Vec<String> = c
            .args
            .iter()
            .map(|a| {
                inputs
                    .iter()
                    .find(|(src, _)| std::path::absolute(a).is_ok_and(|p| &p == src))
                    .map(|(_, dst)| dst.display().to_string())
                    .unwrap_or_else(|| a.clone())
            })
            .collect();
        let mut sides = Vec::new();
        for (label, src, vba, maps) in [
            (
                "baseline",
                c.baseline.to_path_buf(),
                base_vba.as_str(),
                &dir,
            ),
            (
                "port",
                packed.clone(),
                port_vba.as_str(),
                &root.to_path_buf(),
            ),
        ] {
            let _ = std::fs::remove_dir_all(&work);
            let _ = std::fs::remove_dir_all(&files);
            std::fs::create_dir_all(&work).map_err(|e| format!("{}: {e}", work.display()))?;
            std::fs::create_dir_all(&files).map_err(|e| format!("{}: {e}", files.display()))?;
            let target = work.join(src.file_name().unwrap_or_default());
            std::fs::copy(&src, &target).map_err(|e| format!("{}: {e}", src.display()))?;
            for (from, to) in &inputs {
                std::fs::copy(from, to).map_err(|e| format!("{}: {e}", from.display()))?;
            }
            // The baseline's modules are not the project's: its locations stay in VBA. Only the
            // port has the `dialog` module that takes `--dialog`.
            let dialog = (label == "port").then_some(answer_fn.as_str());
            sides.push(run_side(
                maps,
                label.to_string(),
                common,
                &target,
                vba,
                &args,
                c.answers,
                dialog,
                &dir.join(label).join("after"),
            ));
        }
        let (base, port) = (&sides[0], &sides[1]);

        let mut out = Outcome::default();
        let mut same = true;
        out.lines.push(trf!(
            "比較: {}({})",
            "Compared: {}({})",
            c.entry,
            c.args.join(", ")
        ));
        for (side, name, src) in [
            (base, tr!("元", "Baseline"), c.baseline.to_path_buf()),
            (port, tr!("移植", "Port"), book.clone()),
        ] {
            let seconds = side.ran.as_ref().map(|r| r.seconds).unwrap_or_default();
            out.lines.push(format!(
                "  {name}: {} ({})  {:.1} {}",
                src.display(),
                side.macro_name,
                seconds,
                tr!("秒", "s")
            ));
        }
        if base.error.is_some() || port.error.is_some() {
            for side in [base, port] {
                if let Some(e) = &side.error {
                    out.lines.push(format!("{}: {e}", side.label));
                }
            }
            out.json.insert("baseline".into(), side_json(base));
            out.json.insert("port".into(), side_json(port));
            out.json.insert("same".into(), json!(false));
            out.failed = true;
            finish(common, out)?;
            return Ok(ExitCode::from(2));
        }
        // The result of the call.
        let (a, b) = (outcome_of(base), outcome_of(port));
        if a == b {
            out.lines
                .push(trf!("結果: 同じ（{}）", "Result: the same ({})", a));
        } else {
            same = false;
            out.lines.push(trf!(
                "結果: 違う — 元 {} / 移植 {}",
                "Result: differs — baseline {} / port {}",
                a,
                b
            ));
        }
        // The dialogs, in order. Those of an error are not: the error is the result above (the
        // baseline shows VBA's, the port RAS's or none, spec §12.4.1).
        let keys = |side: &Side| -> Vec<String> {
            side.dialogs
                .iter()
                .filter(|d| !matches!(d["kind"].as_str(), Some("runtimeError" | "rasError")))
                .map(dialog_key)
                .collect()
        };
        let (ka, kb) = (keys(base), keys(port));
        if ka == kb {
            out.lines.push(trf!(
                "ダイアログ: 同じ（{} 件）",
                "Dialogs: the same ({})",
                ka.len()
            ));
        } else {
            same = false;
            out.lines
                .push(tr!("ダイアログ: 違う", "Dialogs: differ").into());
            for i in 0..ka.len().max(kb.len()) {
                let (x, y) = (ka.get(i), kb.get(i));
                if x != y {
                    let none = || tr!("（なし）", "(none)").to_string();
                    out.lines.push(format!(
                        "  {}: {} {}",
                        i + 1,
                        tr!("元", "baseline"),
                        x.cloned().unwrap_or_else(none)
                    ));
                    out.lines.push(format!(
                        "  {}: {} {}",
                        i + 1,
                        tr!("移植", "port"),
                        y.cloned().unwrap_or_else(none)
                    ));
                }
            }
            for side in [base, port] {
                if side.lines.iter().any(|l| l.starts_with("    ")) {
                    out.lines.push(format!("  {}:", side.label));
                    out.lines
                        .extend(side.lines.iter().map(|l| format!("  {l}")));
                }
            }
        }
        // The workbooks: the one that ran on each side, then the others by name.
        let is_main = |s: &Side, b: &Saved| {
            Path::new(&b.full) == s.book.as_path()
                || b.full.eq_ignore_ascii_case(&s.book.display().to_string())
        };
        let mut pairs: Vec<(String, Option<&Saved>, Option<&Saved>)> = Vec::new();
        let main_a = base.books.iter().find(|b| is_main(base, b));
        let main_b = port.books.iter().find(|b| is_main(port, b));
        pairs.push((
            main_b
                .or(main_a)
                .map(|b| b.name.clone())
                .unwrap_or_default(),
            main_a,
            main_b,
        ));
        for b in base.books.iter().filter(|b| !is_main(base, b)) {
            let other = port
                .books
                .iter()
                .find(|x| !is_main(port, x) && x.name.eq_ignore_ascii_case(&b.name));
            pairs.push((b.name.clone(), Some(b), other));
        }
        for b in port.books.iter().filter(|b| !is_main(port, b)) {
            if !base
                .books
                .iter()
                .any(|x| !is_main(base, x) && x.name.eq_ignore_ascii_case(&b.name))
            {
                pairs.push((b.name.clone(), None, Some(b)));
            }
        }
        let mut list = Vec::new();
        for (i, (name, a, b)) in pairs.into_iter().enumerate() {
            let role = if i == 0 { "main" } else { "other" };
            let label = if i == 0 {
                trf!("{}（実行したブック）", "{} (the workbook run)", name)
            } else {
                name.clone()
            };
            match (
                a.and_then(|x| x.copy.as_ref()),
                b.and_then(|x| x.copy.as_ref()),
            ) {
                (Some(x), Some(y)) => match crate::book::compare(x, y) {
                    Ok(d) => {
                        let d = without_ignored(d, &ignored);
                        if d.is_empty() {
                            out.lines.push(trf!("{}: 同じ", "{}: the same", label));
                            list.push(json!({"name": name, "role": role, "same": true}));
                        } else {
                            same = false;
                            out.lines.push(trf!(
                                "{}: 違う（元 → 移植）",
                                "{}: differs (baseline → port)",
                                label
                            ));
                            out.lines
                                .extend(diff::text(&d, 50).lines().map(|l| format!("  {l}")));
                            list.push(json!({"name": name, "role": role, "same": false, "baseline": x.display().to_string(), "port": y.display().to_string(), "diff": diff::to_json(&d)}));
                        }
                    }
                    Err(e) => {
                        same = false;
                        out.lines.push(format!("{label}: {e}"));
                    }
                },
                (x, y) => {
                    same = false;
                    let only = if x.is_some() || (a.is_some() && b.is_none()) {
                        tr!("元でだけ開いていました", "open on the baseline only")
                    } else if y.is_some() || (b.is_some() && a.is_none()) {
                        tr!("移植でだけ開いていました", "open on the port only")
                    } else {
                        tr!(
                            "保存されていないため比べられません",
                            "not saved, so not compared"
                        )
                    };
                    out.lines.push(format!("{label}: {only}"));
                    list.push(json!({"name": name, "role": role, "same": false, "note": only}));
                }
            }
        }
        out.lines.push(if same {
            tr!("→ 同じです", "→ The same").into()
        } else {
            tr!("→ 違いがあります", "→ They differ").into()
        });
        out.json.insert("entry".into(), json!(c.entry));
        out.json.insert("args".into(), json!(c.args));
        out.json.insert("baseline".into(), side_json(base));
        out.json.insert("port".into(), side_json(port));
        out.json.insert("workbooks".into(), Json::Array(list));
        out.json.insert("same".into(), json!(same));
        out.failed = !same;
        finish(common, out)
    }

    fn finish(common: &Common, out: Outcome) -> Result<ExitCode, String> {
        let mut json = out.json;
        json.insert("ok".into(), json!(!out.failed));
        if common.json {
            println!(
                "{}",
                serde_json::to_string_pretty(&Json::Object(json)).unwrap_or_default()
            );
        } else {
            for l in &out.lines {
                println!("{l}");
            }
        }
        Ok(if out.failed {
            ExitCode::from(1)
        } else {
            ExitCode::SUCCESS
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_the_error_box_of_ras() {
        let text = "インデックスが有効範囲にありません。\r\n\r\n場所: Main.fail (src/main.ras:20)\r\nエラー番号: 9";
        assert_eq!(
            ras_error("RAS", text),
            Some(RasError {
                number: 9,
                description: "インデックスが有効範囲にありません。".into(),
                location: Some(RasLocation {
                    file: "src/main.ras".into(),
                    line: 20
                }),
            })
        );
        // Without a line number (erl = false) and in English.
        let en =
            "Subscript out of range\r\n\r\nLocation: Main.fail (src/main.ras)\r\nError number: 9";
        let e = ras_error("RAS", en).unwrap();
        assert_eq!(
            (e.number, e.description.as_str(), e.location),
            (9, "Subscript out of range", None)
        );
        assert_eq!(ras_error("Microsoft Excel", text), None);
        assert_eq!(ras_error("RAS", "Hello"), None);
    }

    #[test]
    fn ignores_sheets_and_ranges() {
        let at = |a: &str| ras_workbook::CellRef::parse(a).unwrap();
        let sheet = Ignored::parse("エラー").unwrap();
        assert!(sheet.covers("エラー", at("Z99")) && !sheet.covers("基本", at("A1")));
        let range = Ignored::parse("'ファイル選択'!$B$6:C7").unwrap();
        assert!(range.covers("ファイル選択", at("C7")) && !range.covers("ファイル選択", at("B8")));
        assert!(Ignored::parse("Sheet1!A1:").is_err());
    }

    #[test]
    fn maps_code_pane_lines_to_the_sources() {
        let dir = std::env::temp_dir().join(format!("ras-excel-map-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(
            dir.join("Main.rasmap"),
            r#"{"version":1,"module":"Main","file":"Main.bas","sources":["src/main.ras","src/util.ras"],"mappings":[[5,0,3],[9,1,12],[12,0,20]]}"#,
        )
        .unwrap();
        let at = |line| ras_location(&dir, "Main", line).map(|l| (l.file, l.line));
        assert_eq!(at(9), Some(("src/util.ras".into(), 12)));
        // A line without a mapping of its own: the nearest one above it.
        assert_eq!(at(11), Some(("src/util.ras".into(), 12)));
        assert_eq!(at(4), None);
        assert_eq!(ras_location(&dir, "Other", 9), None);
        // `write` is reserved in VBA: the generated procedure is `write_`.
        std::fs::write(
            dir.join("Main.bas"),
            "Attribute VB_Name = \"Main\"\r\nPublic Sub hello()\r\nEnd Sub\r\nPublic Function write_(ByVal t As String) As String\r\nEnd Function\r\n",
        )
        .unwrap();
        assert_eq!(vba_entry(&dir, 932, "write"), "Main.write_");
        assert_eq!(vba_entry(&dir, 932, "Main.hello"), "Main.hello");
        assert_eq!(vba_entry(&dir, 932, "Other.hello"), "Other.hello");
        assert_eq!(vba_entry(&dir, 932, "missing"), "missing");
        assert_eq!(
            run_name("Book.xlsm", "Main.hello"),
            "'Book.xlsm'!Main.hello"
        );
        assert_eq!(run_name("It's.xlsm", "Cf2.cf2"), "'It''s.xlsm'!'Cf2.cf2'");
        let _ = std::fs::remove_dir_all(&dir);
    }
}
