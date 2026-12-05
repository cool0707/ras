//! `ras test` (spec §14.12): runs the test files under Node on the stand-in for Excel, one
//! process a file, and reports the results.

use std::collections::HashSet;
use std::io::{Read, Seek, SeekFrom};
use std::path::{Path, PathBuf};
use std::process::{ExitCode, Stdio};
use std::time::{Duration, Instant};

use ras_compiler::testing::{self, Mode, TestFile, TestNode};
use ras_compiler::Program;
use ras_i18n::{tr, trf};
use serde_json::{json, Value as Json};

use crate::run::{find_book_addon, find_node, write_js, Node};

#[derive(clap::ValueEnum, Clone, Copy, PartialEq, Eq)]
pub enum Reporter {
    Pretty,
    Json,
    Junit,
}

#[derive(clap::Args, Clone)]
pub struct TestArgs {
    /// 実行するテストファイル（またはフォルダー）。省略時はすべてのテストファイル
    pub files: Vec<PathBuf>,
    /// フルネーム（describe > test）に指定した文字列を含むテストだけを実行する
    #[arg(short = 't', long = "name", value_name = "TEXT")]
    pub name: Option<String>,
    /// 実行せずにテストの一覧を出力する
    #[arg(long)]
    pub list: bool,
    /// 出力の形式
    #[arg(long, value_enum, default_value_t = Reporter::Pretty)]
    pub reporter: Reporter,
    /// 変更を監視して、影響するテストファイルを実行し直す
    #[arg(long)]
    pub watch: bool,
    /// RAS 上ではなく、起動した Excel で実行する（ブックのコピーにプロジェクトを書き込み、テストごとに開き直す。Windows のみ）
    #[arg(long)]
    pub excel: bool,
    /// test.only と、置き換えていないダイアログをエラーにする
    #[arg(long)]
    pub ci: bool,
    /// スナップショット（toMatchSnapshot）を記録し直し、使われていないものを削除する
    #[arg(short = 'u', long = "update-snapshots")]
    pub update_snapshots: bool,
    /// テストファイルを 1 つずつ実行する（既定では、Excel 互換レイヤーで実行するとき、複数のファイルを並行して実行する）
    #[arg(long)]
    pub sequence: bool,
    /// 失敗が N 件になったら打ち切る
    #[arg(long, value_name = "N", default_value_t = 0)]
    pub bail: u32,
    /// テストファイルを実行する Node をインスペクター付きで起動し、デバッガーが接続するまで最初の行で止める（タイムアウトは無効になる）
    #[arg(
        long = "inspect-brk",
        value_name = "[HOST:]PORT",
        num_args = 0..=1,
        require_equals = true,
        default_missing_value = "127.0.0.1:0"
    )]
    pub inspect_brk: Option<String>,
}

/// The address of the inspector in what Node prints when it starts with `--inspect-brk`
/// (`Debugger listening on ws://127.0.0.1:9229/<id>`).
fn inspector_url(output: &str) -> Option<&str> {
    let at = output.find("ws://")?;
    let rest = &output[at..];
    let end = rest.find(|c: char| c.is_whitespace()).unwrap_or(rest.len());
    // Only a complete line: the id may still be being written.
    rest[end..].starts_with(['\r', '\n']).then(|| &rest[..end])
}

/// The result of one test.
#[derive(Clone, Debug)]
struct TestResult {
    file: String,
    name: Vec<String>,
    line: u64,
    /// `passed` / `failed` / `skipped` / `todo`.
    status: String,
    duration_ms: u64,
    failure: Option<Json>,
    printed: Vec<String>,
    warnings: Vec<String>,
    workbook: Option<Json>,
    /// What a failed test changed in each workbook it saved: (the workbook, the differences
    /// from the start of the test).
    diffs: Vec<(String, Result<ras_workbook::diff::Diff, String>)>,
}

/// The cells of a failed test's differences shown (`ras book diff` shows them all).
const SHOWN_CELLS: usize = 20;

impl TestResult {
    fn json(&self) -> Json {
        let mut o = json!({ "type": "test", "file": self.file, "name": self.name, "line": self.line, "status": self.status, "durationMs": self.duration_ms, "printed": self.printed });
        if let Some(f) = &self.failure {
            o["failure"] = f.clone();
        }
        if !self.warnings.is_empty() {
            o["warnings"] = json!(self.warnings);
        }
        if let Some(w) = &self.workbook {
            o["workbook"] = w.clone();
        }
        if !self.diffs.is_empty() {
            o["diffs"] = self
                .diffs
                .iter()
                .map(|(w, d)| match d {
                    Ok(d) => json!({ "workbook": w, "diff": ras_workbook::diff::to_json(d) }),
                    Err(e) => json!({ "workbook": w, "diffError": e }),
                })
                .collect();
        }
        o
    }

    /// The differences of the workbooks a failed test saved from what they were when it
    /// started: the test run writes those as they were into `.before/` beside them (spec
    /// §14.12.8), read here and removed.
    fn read_diffs(&mut self, root: &Path) {
        let files: Vec<String> = match &self.workbook {
            Some(Json::String(w)) => vec![w.clone()],
            Some(Json::Array(ws)) => ws
                .iter()
                .filter_map(|w| w.as_str().map(str::to_string))
                .collect(),
            _ => Vec::new(),
        };
        for w in files {
            let after = root.join(&w);
            let (Some(dir), Some(name)) = (after.parent(), after.file_name()) else {
                continue;
            };
            let before = dir.join(".before").join(name);
            if before.is_file() {
                self.diffs.push((w, crate::book::compare(&before, &after)));
                let _ = std::fs::remove_file(&before);
                let _ = std::fs::remove_dir(dir.join(".before"));
                continue;
            }
            // `--excel`: the copy the test started from, kept for the editor in `.start/`.
            let start = dir.join(".start").join(name);
            if start.is_file() {
                self.diffs.push((w, crate::book::compare(&start, &after)));
            }
        }
    }

    fn full_name(&self) -> String {
        self.name.join(" > ")
    }
}

fn strings(v: &Json) -> Vec<String> {
    v.as_array()
        .map(|a| {
            a.iter()
                .filter_map(|x| x.as_str().map(str::to_string))
                .collect()
        })
        .unwrap_or_default()
}

fn result_of(file: &str, e: &Json) -> TestResult {
    TestResult {
        file: file.to_string(),
        name: strings(&e["name"]),
        line: e["line"].as_u64().unwrap_or(0),
        status: e["status"].as_str().unwrap_or("failed").to_string(),
        duration_ms: e["durationMs"].as_u64().unwrap_or(0),
        failure: e.get("failure").cloned(),
        printed: strings(&e["printed"]),
        warnings: strings(&e["warnings"]),
        workbook: e.get("workbook").cloned(),
        diffs: Vec::new(),
    }
}

/// The lines of a failure, as people read them.
fn failure_lines(f: &Json) -> Vec<String> {
    let mut out = Vec::new();
    let kind = f["kind"].as_str().unwrap_or("error");
    let head = match kind {
        "expect" => format!(
            "{}: {}",
            f["matcher"].as_str().unwrap_or("expect"),
            f["message"].as_str().unwrap_or_default()
        ),
        "timeout" => f["description"]
            .as_str()
            .unwrap_or(tr!("タイムアウトしました", "timed out"))
            .to_string(),
        "hook" => {
            let what = match (
                f["code"].as_i64(),
                f["description"].as_str(),
                f["message"].as_str(),
            ) {
                (Some(c), Some(d), _) => trf!("実行時エラー {c}: {d}", "run-time error {c}: {d}"),
                (_, _, Some(m)) => m.to_string(),
                _ => String::new(),
            };
            trf!(
                "{} が失敗しました: {what}",
                "{} failed: {what}",
                f["hook"].as_str().unwrap_or(tr!("フック", "hook"))
            )
        }
        _ => match f["code"].as_i64() {
            Some(c) => trf!(
                "実行時エラー {c}: {}",
                "Run-time error {c}: {}",
                f["description"].as_str().unwrap_or_default()
            ),
            None => f["description"].as_str().unwrap_or_default().to_string(),
        },
    };
    out.extend(head.lines().map(str::to_string));
    if let Some(l) = f["location"].as_object() {
        let col = l
            .get("column")
            .and_then(Json::as_u64)
            .filter(|c| *c > 0)
            .map(|c| format!(":{c}"))
            .unwrap_or_default();
        out.push(format!(
            "at {}:{}{col}",
            l.get("file").and_then(Json::as_str).unwrap_or_default(),
            l.get("line").and_then(Json::as_u64).unwrap_or(0)
        ));
    }
    out
}

fn xml(s: &str) -> String {
    s.chars()
        .map(|c| match c {
            '&' => "&amp;".to_string(),
            '<' => "&lt;".to_string(),
            '>' => "&gt;".to_string(),
            '"' => "&quot;".to_string(),
            c if (c as u32) < 0x20 && c != '\n' && c != '\t' => " ".to_string(),
            c => c.to_string(),
        })
        .collect()
}

fn junit(results: &[TestResult], seconds: f64) -> String {
    let mut files: Vec<&str> = results.iter().map(|r| r.file.as_str()).collect();
    files.dedup();
    let count = |rs: &[&TestResult], s: &str| rs.iter().filter(|r| r.status == s).count();
    let all: Vec<&TestResult> = results.iter().collect();
    let mut out = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n");
    out.push_str(&format!(
        "<testsuites tests=\"{}\" failures=\"{}\" skipped=\"{}\" time=\"{seconds:.3}\">\n",
        all.len(),
        count(&all, "failed"),
        count(&all, "skipped") + count(&all, "todo")
    ));
    for file in files {
        let rs: Vec<&TestResult> = results.iter().filter(|r| r.file == file).collect();
        let time: u64 = rs.iter().map(|r| r.duration_ms).sum();
        out.push_str(&format!(
            "  <testsuite name=\"{}\" tests=\"{}\" failures=\"{}\" skipped=\"{}\" time=\"{:.3}\">\n",
            xml(file),
            rs.len(),
            count(&rs, "failed"),
            count(&rs, "skipped") + count(&rs, "todo"),
            time as f64 / 1000.0
        ));
        for r in rs {
            out.push_str(&format!(
                "    <testcase classname=\"{}\" name=\"{}\" time=\"{:.3}\"",
                xml(file),
                xml(&r.full_name()),
                r.duration_ms as f64 / 1000.0
            ));
            let body = match (r.status.as_str(), &r.failure) {
                ("failed", f) => {
                    let lines = f.as_ref().map(failure_lines).unwrap_or_default();
                    let mut text = lines.join("\n");
                    if !r.printed.is_empty() {
                        text.push_str(&format!("\ndebug.print:\n{}", r.printed.join("\n")));
                    }
                    format!(
                        "      <failure message=\"{}\">{}</failure>\n",
                        xml(lines.first().map(String::as_str).unwrap_or("failed")),
                        xml(&text)
                    )
                }
                ("skipped", _) => "      <skipped/>\n".to_string(),
                ("todo", _) => "      <skipped message=\"todo\"/>\n".to_string(),
                _ => String::new(),
            };
            if body.is_empty() {
                out.push_str("/>\n");
            } else {
                out.push_str(&format!(">\n{body}    </testcase>\n"));
            }
        }
        out.push_str("  </testsuite>\n");
    }
    out.push_str("</testsuites>\n");
    out
}

// ---------------------------------------------------------------------------- the list

fn node_json(n: &TestNode) -> Json {
    let mut o = json!({ "type": if n.suite { "describe" } else { "test" }, "name": n.name, "line": n.line, "column": n.column });
    if n.mode != Mode::Run {
        o["mode"] = json!(n.mode.as_str());
    }
    if n.template {
        o["each"] = json!(true);
    }
    if n.suite {
        o["children"] = n.children.iter().map(node_json).collect();
    }
    o
}

fn print_tree(nodes: &[TestNode], depth: usize) {
    for n in nodes {
        let note = match n.mode {
            Mode::Run => "",
            Mode::Skip => tr!("（skip）", " (skip)"),
            Mode::Only => tr!("（only）", " (only)"),
            Mode::Todo => tr!("（todo）", " (todo)"),
        };
        let each = if n.template {
            tr!(
                "（each: 実行時にケースが決まります）",
                " (each: the cases are decided at run time)"
            )
        } else {
            ""
        };
        println!("{}{}{note}{each}", "  ".repeat(depth + 1), n.name);
        print_tree(&n.children, depth + 1);
    }
}

fn list(files: &[&TestFile], reporter: Reporter) {
    if reporter == Reporter::Json {
        let out: Vec<Json> = files.iter().map(|f| json!({ "file": f.file, "tests": f.nodes.iter().map(node_json).collect::<Vec<_>>() })).collect();
        println!(
            "{}",
            serde_json::to_string(&json!({ "files": out })).unwrap_or_default()
        );
        return;
    }
    for f in files {
        println!("{}", f.file);
        print_tree(&f.nodes, 0);
    }
}

// ---------------------------------------------------------------------------- running a file

struct Session<'a> {
    root: &'a Path,
    node: &'a Node,
    addon: &'a Path,
    args: &'a TestArgs,
    timeout_ms: u64,
    save_workbooks: &'a str,
    /// `--excel`: the Excel the tests run against.
    excel: Option<&'a ExcelTests>,
}

/// What running a test file gave: its results, and what kept it from running at all.
struct FileRun {
    results: Vec<TestResult>,
    fatal: Option<String>,
    /// The process was ended (a time-out) or ended before its tests did.
    ended_early: bool,
    /// What became of the snapshots of the file (the `snapshots` event).
    snapshots: Option<Json>,
    /// `--excel`: why the file's calls of the project ran as JavaScript instead of as the VBA
    /// in the workbook (the `excelCalls` event; spec §14.12.7). `None` when they ran as VBA.
    js_calls: Option<String>,
}

/// How many times longer a test may take with `--excel`.
const EXCEL_TIMEOUT_SCALE: u64 = 10;

/// `--excel` (spec §14.12.7): an Excel of our own, and the copy of the workbook it has open.
/// The project is written into the copy (as `ras pack` does), so the event handlers run as
/// VBA in Excel; each test starts from that copy again (the test run time reopens it).
pub struct ExcelTests {
    com_addon: PathBuf,
    /// The copy the tests work on (`build/test/excel/<book>`).
    workbook: PathBuf,
    /// The copy as written, which each test starts from (`build/test/excel/pristine/<book>`).
    pristine: PathBuf,
    /// The functions the tests call as the VBA of the copy (`ras_compiler::testbridge`).
    bridge: Option<Json>,
    /// Where the Excel that the tests started is recorded ([`end_left_excel`]).
    #[cfg_attr(not(windows), allow(dead_code))]
    record: PathBuf,
    #[cfg(windows)]
    excel: std::cell::RefCell<Option<crate::excel::Excel>>,
}

/// The record of the Excel that `ras test --excel` started: its process id and when it started.
fn excel_record(root: &Path) -> PathBuf {
    root.join("build").join(".test-excel")
}

/// Ends the Excel that an earlier `ras test --excel` started and left running (it was ended from
/// outside before it could quit Excel): that Excel holds the files of `build/test`. Only that
/// very process (the same id and start time), never another Excel of the user.
fn end_left_excel(root: &Path) {
    let record = excel_record(root);
    let Ok(text) = std::fs::read_to_string(&record) else {
        return;
    };
    let _ = std::fs::remove_file(&record);
    #[cfg(windows)]
    {
        use ras_excel::watch;
        let mut parts = text.split_whitespace();
        let (Some(pid), Some(at)) = (
            parts.next().and_then(|p| p.parse::<u32>().ok()),
            parts.next().and_then(|p| p.parse::<u64>().ok()),
        ) else {
            return;
        };
        if watch::process_started(pid) != Some(at) {
            return;
        }
        watch::terminate(pid);
        for _ in 0..50 {
            if !watch::is_running(pid) {
                break;
            }
            std::thread::sleep(Duration::from_millis(100));
        }
        eprintln!(
            "{}",
            trf!(
                "前に中断された ras test --excel が残した Excel（プロセス {pid}）を終了しました",
                "Ended the Excel (process {pid}) that an interrupted ras test --excel left running"
            )
        );
    }
    #[cfg(not(windows))]
    let _ = text;
}

impl ExcelTests {
    /// Writes the project into a copy of the workbook. `None` when it could not be written.
    fn prepare(root: &Path, prog: &Program) -> Result<Option<ExcelTests>, String> {
        if !cfg!(windows) {
            return Err(tr!(
                "Excel に対するテストの実行（--excel）は Windows でだけ行えます",
                "Running the tests against Excel (--excel) works on Windows only"
            )
            .into());
        }
        let com_addon = crate::run::find_com_addon()?;
        let Some(book) = crate::workbook_path(root, &prog.config, None) else {
            return Err(tr!(
                "Excel に対してテストを実行するには、ras.toml の project.workbook にブックを指定してください",
                "To run the tests against Excel, set the workbook in project.workbook of ras.toml"
            )
            .into());
        };
        let dir = root.join("build").join("test").join("excel");
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir).map_err(|e| format!("{}: {e}", dir.display()))?;
        let Some(workbook) =
            crate::excel::pack_copy(root, &crate::BuildArgs::default(), &book, false, &dir, true)?
        else {
            return Ok(None);
        };
        let pristine_dir = dir.join("pristine");
        std::fs::create_dir_all(&pristine_dir).map_err(|e| e.to_string())?;
        let pristine = pristine_dir.join(workbook.file_name().unwrap_or_default());
        std::fs::copy(&workbook, &pristine).map_err(|e| format!("{}: {e}", pristine.display()))?;
        // The functions the tests call as VBA (`[test] excel-calls = "vba"`).
        let bridge = if prog.config.test.excel_calls == "vba" {
            std::fs::read_to_string(dir.join(crate::TEST_BRIDGE_FILE))
                .ok()
                .and_then(|t| serde_json::from_str(&t).ok())
        } else {
            None
        };
        Ok(Some(ExcelTests {
            com_addon,
            workbook,
            pristine,
            bridge,
            record: excel_record(root),
            #[cfg(windows)]
            excel: std::cell::RefCell::new(None),
        }))
    }

    /// Starts Excel with the copy open, unless it runs already.
    fn ensure(&self) -> Result<(), String> {
        #[cfg(windows)]
        {
            let mut excel = self.excel.borrow_mut();
            if excel.as_ref().is_some_and(|e| e.is_running()) {
                return Ok(());
            }
            *excel = None;
            std::fs::copy(&self.pristine, &self.workbook)
                .map_err(|e| format!("{}: {e}", self.workbook.display()))?;
            let started = crate::excel::start_excel(false, false)?;
            // If `ras test` is ended from outside, Excel ends with it, and the next run ends it
            // if that could not be arranged: a left Excel holds `build/test` (spec §14.12.7).
            ras_excel::watch::end_with_this_process(started.pid);
            if let Some(at) = ras_excel::watch::process_started(started.pid) {
                let _ = std::fs::write(&self.record, format!("{} {at}", started.pid));
            }
            crate::excel::open(&started, &self.workbook).map_err(|e| {
                trf!(
                    "{} を開けませんでした: {}",
                    "Could not open {}: {}",
                    self.workbook.display(),
                    e.description
                )
            })?;
            *excel = Some(started);
        }
        Ok(())
    }

    /// Quits Excel (the next file starts another): after a file that was ended, Excel may still
    /// be busy with what it was asked to do.
    fn restart(&self) {
        #[cfg(windows)]
        {
            *self.excel.borrow_mut() = None;
        }
    }

    fn env(&self) -> Json {
        json!({
            "workbook": self.workbook.display().to_string(),
            "pristine": self.pristine.display().to_string(),
            "bridge": self.bridge,
        })
    }
}

fn run_file(
    s: &Session,
    file: &str,
    index: usize,
    bail_left: u32,
    on_result: &mut dyn FnMut(&TestResult),
    on_inspector: &mut dyn FnMut(&str, u32),
) -> Result<FileRun, String> {
    let dir = s.root.join("build").join("test");
    let events = dir.join(format!(".events-{index}.jsonl"));
    let log = dir.join(format!(".output-{index}.log"));
    let _ = std::fs::remove_file(&events);
    let stem = Path::new(file)
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_default();
    let stem = stem.strip_suffix(".ras").unwrap_or(&stem).to_string();
    let options = json!({
        "filter": s.args.name,
        "ci": s.args.ci,
        "bail": bail_left,
        "saveWorkbooks": s.save_workbooks,
        "workbooksDir": format!("build/test/workbooks/{stem}"),
        "timeoutMs": s.timeout_ms,
        "updateSnapshots": s.args.update_snapshots,
        "file": file,
    });
    let out = std::fs::File::create(&log).map_err(|e| format!("{}: {e}", log.display()))?;
    let err = out.try_clone().map_err(|e| e.to_string())?;
    let mut cmd = s.node.command();
    cmd.arg("--enable-source-maps");
    if let Some(addr) = &s.args.inspect_brk {
        cmd.arg(format!("--inspect-brk={addr}"));
    }
    cmd.arg(dir.join("ras-test-main.js"))
        .arg(file)
        .current_dir(s.root);
    cmd.env("RAS_BOOK_ADDON", s.addon)
        .env("RAS_TEST_EVENTS", &events)
        .env("RAS_TEST_OPTIONS", options.to_string());
    cmd.env_remove("RAS_COM_ADDON")
        .env_remove("RAS_TEST_EXCEL")
        .env_remove("RAS_MOCK_HOST")
        .env_remove("RAS_RUN_REPORT");
    if let Some(excel) = s.excel {
        excel.ensure()?;
        cmd.env("RAS_COM_ADDON", &excel.com_addon)
            .env("RAS_TEST_EXCEL", excel.env().to_string());
    }
    cmd.stdin(Stdio::null()).stdout(out).stderr(err);
    let mut child = cmd.spawn().map_err(|e| {
        trf!(
            "{} を起動できません: {e}",
            "cannot start {}: {e}",
            s.node.program.display()
        )
    })?;
    // Node ends with `ras test` too (it holds the files of `build/test` and talks to Excel).
    #[cfg(windows)]
    ras_excel::watch::end_with_this_process(child.id());

    let mut run = FileRun {
        results: Vec::new(),
        fatal: None,
        ended_early: false,
        snapshots: None,
        js_calls: None,
    };
    let mut collected: Vec<(Vec<String>, u64)> = Vec::new();
    let mut reported: HashSet<Vec<String>> = HashSet::new();
    let mut current: Option<(Vec<String>, u64, Instant, u64)> = None;
    let mut offset = 0u64;
    let mut pending = String::new();
    let mut done = false;
    let mut timed_out = false;
    // With `--inspect-brk`: the inspector's address, once Node has printed it.
    let mut inspector_announced = s.args.inspect_brk.is_none();
    let mut read_events = |run: &mut FileRun,
                           current: &mut Option<(Vec<String>, u64, Instant, u64)>,
                           collected: &mut Vec<(Vec<String>, u64)>,
                           reported: &mut HashSet<Vec<String>>,
                           done: &mut bool| {
        let Ok(mut f) = std::fs::File::open(&events) else {
            return;
        };
        if f.seek(SeekFrom::Start(offset)).is_err() {
            return;
        }
        let mut buf = Vec::new();
        if f.read_to_end(&mut buf).is_err() {
            return;
        }
        offset += buf.len() as u64;
        pending.push_str(&String::from_utf8_lossy(&buf));
        while let Some(at) = pending.find('\n') {
            let line: String = pending.drain(..=at).collect();
            let Ok(e) = serde_json::from_str::<Json>(line.trim()) else {
                continue;
            };
            match e["type"].as_str().unwrap_or_default() {
                "collected" => {
                    *collected = e["tests"]
                        .as_array()
                        .map(|a| {
                            a.iter()
                                .map(|t| (strings(&t["name"]), t["line"].as_u64().unwrap_or(0)))
                                .collect()
                        })
                        .unwrap_or_default();
                }
                "start" => {
                    *current = Some((
                        strings(&e["name"]),
                        e["line"].as_u64().unwrap_or(0),
                        Instant::now(),
                        // Against Excel every call crosses processes (spec §14.12.7).
                        e["timeoutMs"].as_u64().unwrap_or(s.timeout_ms)
                            * if s.excel.is_some() {
                                EXCEL_TIMEOUT_SCALE
                            } else {
                                1
                            },
                    ))
                }
                "test" => {
                    *current = None;
                    let mut r = result_of(file, &e);
                    r.read_diffs(s.root);
                    reported.insert(r.name.clone());
                    on_result(&r);
                    run.results.push(r);
                }
                "hookError" => {
                    let mut name = strings(&e["name"]);
                    name.push("afterAll".into());
                    let r = TestResult {
                        file: file.to_string(),
                        name,
                        line: 0,
                        status: "failed".into(),
                        duration_ms: 0,
                        failure: e.get("failure").cloned(),
                        printed: Vec::new(),
                        warnings: Vec::new(),
                        workbook: None,
                        diffs: Vec::new(),
                    };
                    on_result(&r);
                    run.results.push(r);
                }
                "fatal" => {
                    let at = match (e["file"].as_str(), e["line"].as_u64()) {
                        (Some(f), Some(l)) if l > 0 => trf!("（{f}:{l}）", " ({f}:{l})"),
                        _ => String::new(),
                    };
                    run.fatal = Some(format!("{}{at}", e["message"].as_str().unwrap_or_default()));
                }
                "snapshots" => run.snapshots = Some(e.clone()),
                "excelCalls" => run.js_calls = e["reason"].as_str().map(str::to_string),
                "done" => *done = true,
                _ => {}
            }
        }
    };
    let status = loop {
        if !inspector_announced {
            if let Some(url) = std::fs::read_to_string(&log)
                .ok()
                .as_deref()
                .and_then(inspector_url)
            {
                inspector_announced = true;
                on_inspector(url, child.id());
            }
        }
        read_events(
            &mut run,
            &mut current,
            &mut collected,
            &mut reported,
            &mut done,
        );
        if let Some(status) = child.try_wait().map_err(|e| e.to_string())? {
            read_events(
                &mut run,
                &mut current,
                &mut collected,
                &mut reported,
                &mut done,
            );
            break status;
        }
        if let Some((_, _, started, limit)) = &current {
            // JavaScript cannot be stopped from inside: the process is ended (spec §14.12.4).
            // Not while a debugger may hold it at a breakpoint.
            if s.args.inspect_brk.is_none() && started.elapsed() > Duration::from_millis(*limit) {
                timed_out = true;
                let _ = child.kill();
                let status = child.wait().map_err(|e| e.to_string())?;
                read_events(
                    &mut run,
                    &mut current,
                    &mut collected,
                    &mut reported,
                    &mut done,
                );
                break status;
            }
        }
        std::thread::sleep(Duration::from_millis(5));
    };
    let _ = std::fs::remove_file(&events);
    let output = std::fs::read_to_string(&log).unwrap_or_default();
    let _ = std::fs::remove_file(&log);
    run.ended_early = timed_out || !done;
    if !done && run.fatal.is_none() {
        // The process ended before its tests did: a time-out, or it crashed.
        let mut extra: Vec<TestResult> = Vec::new();
        let mut push = |name: Vec<String>, line: u64, failure: Json, duration_ms: u64| {
            extra.push(TestResult {
                file: file.to_string(),
                name,
                line,
                status: "failed".into(),
                duration_ms,
                failure: Some(failure),
                printed: Vec::new(),
                warnings: Vec::new(),
                workbook: None,
                diffs: Vec::new(),
            });
        };
        let code = status
            .code()
            .map(|c| c.to_string())
            .unwrap_or_else(|| tr!("なし", "none").into());
        let why = if timed_out {
            tr!(
                "タイムアウトでテストファイルの実行を打ち切ったため、実行されませんでした",
                "not run: the test file was stopped by the timeout"
            )
            .to_string()
        } else {
            trf!(
                "テストの実行が途中で終了したため、実行されませんでした（終了コード {code}）",
                "not run: the test run ended early (exit code {code})"
            )
        };
        if let Some((name, line, started, limit)) = current.take() {
            reported.insert(name.clone());
            let failure = if timed_out {
                json!({ "kind": "timeout", "description": trf!("{limit} ミリ秒以内に終わりませんでした（タイムアウト）", "did not finish within {limit} ms (timeout)") })
            } else {
                json!({ "kind": "error", "description": trf!("テストの実行中にプロセスが終了しました（終了コード {code}）", "the process ended while the test was running (exit code {code})") })
            };
            push(name, line, failure, started.elapsed().as_millis() as u64);
        }
        if collected.is_empty() && !timed_out {
            let tail: Vec<&str> = output
                .lines()
                .rev()
                .take(20)
                .collect::<Vec<_>>()
                .into_iter()
                .rev()
                .collect();
            run.fatal = Some(trf!(
                "テストを実行できませんでした（終了コード {code}）\n{}",
                "could not run the tests (exit code {code})\n{}",
                tail.join("\n")
            ));
        }
        for (name, line) in collected {
            if !reported.contains(&name) {
                push(
                    name,
                    line,
                    json!({ "kind": if timed_out { "timeout" } else { "error" }, "description": why }),
                    0,
                );
            }
        }
        for r in extra {
            on_result(&r);
            run.results.push(r);
        }
    }
    Ok(run)
}

/// What became of the snapshots of a test file (spec §14.12.4).
fn report_snapshots(reporter: Reporter, e: &Json) {
    let n = |k: &str| e[k].as_u64().unwrap_or(0);
    match reporter {
        Reporter::Json => println!("{e}"),
        Reporter::Junit => {}
        Reporter::Pretty => {
            let mut parts = Vec::new();
            if n("written") > 0 {
                parts.push(trf!("記録 {}", "recorded {}", n("written")));
            }
            if n("updated") > 0 {
                parts.push(trf!("記録し直し {}", "recorded again {}", n("updated")));
            }
            if n("removed") > 0 {
                parts.push(trf!("削除 {}", "removed {}", n("removed")));
            }
            if n("unused") > 0 {
                parts.push(trf!(
                    "使われていない {}（すべてのテストを ras test -u で実行すると削除）",
                    "unused {} (ras test -u running every test removes them)",
                    n("unused")
                ));
            }
            if !parts.is_empty() {
                println!(
                    "  {}",
                    trf!(
                        "スナップショット: {}（{}）",
                        "Snapshots: {} ({})",
                        parts.join(tr!("、", ", ")),
                        e["file"].as_str().unwrap_or_default()
                    )
                );
            }
        }
    }
}

// ---------------------------------------------------------------------------- the command

/// The test files `args` selects: those given (files, or folders holding them), or all.
fn select<'a>(
    root: &Path,
    files: &'a [TestFile],
    given: &[PathBuf],
) -> Result<Vec<&'a TestFile>, String> {
    if given.is_empty() {
        return Ok(files.iter().collect());
    }
    let cwd = std::env::current_dir().map_err(|e| e.to_string())?;
    let norm = |p: &Path| p.canonicalize().unwrap_or_else(|_| p.to_path_buf());
    let root_abs = norm(root);
    let mut out: Vec<&TestFile> = Vec::new();
    for g in given {
        // As typed from the current directory, or from the project root.
        let candidates = [norm(&cwd.join(g)), norm(&root.join(g))];
        let before = out.len();
        for f in files {
            let path = root_abs.join(&f.file);
            if candidates.iter().any(|c| path == *c || path.starts_with(c))
                && !out.iter().any(|x| x.file == f.file)
            {
                out.push(f);
            }
        }
        if out.len() == before
            && !files.iter().any(|f| {
                candidates
                    .iter()
                    .any(|c| root_abs.join(&f.file) == *c || root_abs.join(&f.file).starts_with(c))
            })
        {
            return Err(trf!("{} にテストファイルがありません（テストファイルは ras.toml の [test] include に一致する .ras ファイルです）", "no test files in {} (test files are the .ras files that match [test] include in ras.toml)", g.display()));
        }
    }
    Ok(out)
}

fn status_mark(status: &str) -> &'static str {
    match status {
        "passed" => "✓",
        "failed" => "✗",
        "todo" => "□",
        _ => "-",
    }
}

fn print_result(r: &TestResult) {
    let time = if r.status == "passed" || r.status == "failed" {
        format!(" ({} ms)", r.duration_ms)
    } else {
        String::new()
    };
    let note = match r.status.as_str() {
        "skipped" => tr!("（スキップ）", " (skipped)"),
        "todo" => tr!("（未実装）", " (todo)"),
        _ => "",
    };
    println!("  {} {}{note}{time}", status_mark(&r.status), r.full_name());
    if r.status == "failed" {
        if let Some(f) = &r.failure {
            for l in failure_lines(f) {
                println!("      {l}");
            }
        }
        if !r.printed.is_empty() {
            println!("      debug.print:");
            for l in &r.printed {
                println!("        {l}");
            }
        }
        match &r.workbook {
            Some(Json::String(w)) => println!("      {}: {w}", tr!("ブック", "workbook")),
            Some(Json::Array(ws)) => println!(
                "      {}: {}",
                tr!("ブック", "workbooks"),
                ws.iter()
                    .filter_map(Json::as_str)
                    .collect::<Vec<_>>()
                    .join(", ")
            ),
            _ => {}
        }
        for (w, d) in &r.diffs {
            if r.diffs.len() > 1 {
                println!("      {}: {w}", tr!("変わったセル", "changed cells"));
            } else {
                println!(
                    "      {}:",
                    tr!("テストの初めからの変更", "changed since the test started")
                );
            }
            let text = match d {
                Ok(d) => ras_workbook::diff::text(d, SHOWN_CELLS),
                Err(e) => format!("{e}\n"),
            };
            for l in text.lines() {
                println!("        {l}");
            }
        }
    }
    for w in &r.warnings {
        println!("      {}: {w}", tr!("警告", "warning"));
    }
}

/// Runs the selected test files once. Returns the exit code.
/// What is reported after the results of a file: its snapshots, the error that kept it from
/// running. True on such an error.
fn finish_file(reporter: Reporter, f: &TestFile, run: &FileRun) -> bool {
    if let Some(snap) = &run.snapshots {
        report_snapshots(reporter, snap);
    }
    if let Some(reason) = &run.js_calls {
        match reporter {
            Reporter::Json => println!(
                "{}",
                json!({ "type": "excelCalls", "file": f.file, "vba": false, "reason": reason })
            ),
            _ => println!(
                "  {}",
                trf!(
                    "注意: このファイルのテストは、プロジェクトのコードを VBA でなく JavaScript で実行しました（{reason} を使うため）。`ras pack` で書く VBA の不具合は、このファイルでは見つかりません。",
                    "Note: the tests of this file ran the project's code as JavaScript, not as VBA (they use {reason}). Faults of the VBA that `ras pack` writes are not found by this file."
                )
            ),
        }
    }
    if reporter == Reporter::Pretty && run.results.is_empty() && run.fatal.is_none() {
        println!(
            "  {}",
            tr!("（実行するテストはありません）", "(no tests to run)")
        );
    }
    let Some(message) = &run.fatal else {
        return false;
    };
    match reporter {
        Reporter::Json => println!(
            "{}",
            json!({ "type": "error", "file": f.file, "message": message })
        ),
        _ => eprintln!("error: {}: {message}", f.file),
    }
    if reporter == Reporter::Pretty && run.results.is_empty() {
        println!(
            "  {}",
            tr!("（実行するテストはありません）", "(no tests to run)")
        );
    }
    true
}

fn run_once(
    root: &Path,
    prog: &Program,
    files: &[&TestFile],
    args: &TestArgs,
    node: &Node,
    addon: &Path,
) -> Result<u8, String> {
    if args.ci {
        if let Some(f) = files.iter().find(|f| f.has_only()) {
            return Err(trf!("{}: `only` の付いたテストがあります（--ci では `test.only` / `describe.only` を使えません）", "{}: a test is marked `only` (`test.only` / `describe.only` cannot be used with --ci)", f.file));
        }
    }
    let out = ras_compiler::build_js(prog, "../../");
    if out.diagnostics.iter().any(|d| d.is_error()) {
        let errors = crate::report(prog, &out.diagnostics, false);
        return Err(crate::errors_found(errors));
    }
    // Before `build/test` is written again: a left Excel would hold its files.
    end_left_excel(root);
    write_js(&root.join("build").join("test"), &out.files)?;
    let excel_tests = if args.excel || prog.config.test.excel == "com" {
        match ExcelTests::prepare(root, prog)? {
            Some(e) => {
                if matches!(args.reporter, Reporter::Pretty) {
                    println!(
                        "{}",
                        trf!(
                            "Excel で実行します（ブックのコピー: {}）",
                            "Running in Excel (copy of the workbook: {})",
                            e.workbook.display()
                        )
                    );
                }
                Some(e)
            }
            None => return Ok(2),
        }
    } else {
        None
    };
    let excel = excel_tests.as_ref();
    let session = Session {
        root,
        node,
        addon,
        args,
        timeout_ms: prog.config.test.timeout_ms,
        save_workbooks: &prog.config.test.save_workbooks,
        excel,
    };
    let started = Instant::now();
    let mut results: Vec<TestResult> = Vec::new();
    let mut fatal = false;
    // The files run at the same time on the stand-in (each in its own process, with its own
    // workbooks); one by one in Excel, with a debugger, with `--bail` or `--sequence`.
    let parallel = files.len() > 1
        && !args.sequence
        && excel.is_none()
        && args.inspect_brk.is_none()
        && args.bail == 0;
    if parallel {
        let jobs = std::thread::available_parallelism()
            .map(|n| n.get())
            .unwrap_or(1)
            .min(files.len())
            .max(1);
        let next = std::sync::atomic::AtomicUsize::new(0);
        // (The program is not shared with the threads: only what they need of it.)
        let names: Vec<&str> = files.iter().map(|f| f.file.as_str()).collect();
        let timeout_ms = prog.config.test.timeout_ms;
        let save_workbooks = prog.config.test.save_workbooks.as_str();
        let runs: Vec<std::sync::Mutex<Option<Result<FileRun, String>>>> =
            files.iter().map(|_| std::sync::Mutex::new(None)).collect();
        std::thread::scope(|scope| {
            for _ in 0..jobs {
                scope.spawn(|| {
                    let session = Session {
                        root,
                        node,
                        addon,
                        args,
                        timeout_ms,
                        save_workbooks,
                        excel: None,
                    };
                    loop {
                        let index = next.fetch_add(1, std::sync::atomic::Ordering::SeqCst);
                        let Some(file) = names.get(index) else { break };
                        let run = run_file(&session, file, index, 0, &mut |_| {}, &mut |_, _| {});
                        if let Ok(mut slot) = runs[index].lock() {
                            *slot = Some(run);
                        }
                    }
                });
            }
        });
        // Reported in the order of the files, as one by one.
        for (f, slot) in files.iter().zip(runs) {
            let run = slot.into_inner().ok().flatten().unwrap_or_else(|| {
                Err(tr!(
                    "テストファイルを実行できませんでした",
                    "could not run the test file"
                )
                .into())
            })?;
            match args.reporter {
                Reporter::Pretty => println!("{}", f.file),
                Reporter::Json => println!("{}", json!({ "type": "file", "file": f.file })),
                Reporter::Junit => {}
            }
            for r in &run.results {
                match args.reporter {
                    Reporter::Pretty => print_result(r),
                    Reporter::Json => println!("{}", r.json()),
                    Reporter::Junit => {}
                }
            }
            fatal |= finish_file(args.reporter, f, &run);
            results.extend(run.results);
        }
    }
    for (index, f) in files.iter().enumerate().filter(|_| !parallel) {
        let failed = results.iter().filter(|r| r.status == "failed").count() as u32;
        if args.bail > 0 && failed >= args.bail {
            break;
        }
        match args.reporter {
            Reporter::Pretty => println!("{}", f.file),
            Reporter::Json => println!("{}", json!({ "type": "file", "file": f.file })),
            Reporter::Junit => {}
        }
        let reporter = args.reporter;
        let mut on_result = |r: &TestResult| match reporter {
            Reporter::Pretty => print_result(r),
            Reporter::Json => println!("{}", r.json()),
            Reporter::Junit => {}
        };
        let file = &f.file;
        // The pid lets a debugger's client end a process it holds at a breakpoint (`ras test`
        // itself waits for it).
        let mut on_inspector = |url: &str, pid: u32| match reporter {
            Reporter::Json => println!(
                "{}",
                json!({ "type": "inspector", "file": file, "url": url, "pid": pid })
            ),
            _ => eprintln!(
                "{}",
                trf!(
                    "デバッガーの接続を待っています: {url}",
                    "Waiting for the debugger: {url}"
                )
            ),
        };
        let run = run_file(
            &session,
            &f.file,
            index,
            if args.bail > 0 { args.bail - failed } else { 0 },
            &mut on_result,
            &mut on_inspector,
        )?;
        if run.ended_early {
            if let Some(excel) = excel {
                excel.restart();
            }
        }
        fatal |= finish_file(args.reporter, f, &run);
        results.extend(run.results);
    }
    let count = |s: &str| results.iter().filter(|r| r.status == s).count();
    let (passed, failed, skipped, todo) = (
        count("passed"),
        count("failed"),
        count("skipped"),
        count("todo"),
    );
    let seconds = started.elapsed().as_secs_f64();
    match args.reporter {
        Reporter::Pretty => {
            if !ras_i18n::is_ja() {
                let mut parts = vec![format!("{passed} passed")];
                for (n, label) in [(failed, "failed"), (skipped, "skipped"), (todo, "todo")] {
                    if n > 0 {
                        parts.push(format!("{n} {label}"));
                    }
                }
                println!(
                    "\n{} test(s): {} ({seconds:.2} s)",
                    results.len(),
                    parts.join(", ")
                );
            } else {
                let mut parts = vec![format!("成功 {passed}")];
                for (n, label) in [(failed, "失敗"), (skipped, "スキップ"), (todo, "未実装")]
                {
                    if n > 0 {
                        parts.push(format!("{label} {n}"));
                    }
                }
                println!(
                    "\nテスト {} 件: {}（{seconds:.2} 秒）",
                    results.len(),
                    parts.join("、")
                );
            }
        }
        Reporter::Json => println!(
            "{}",
            json!({ "type": "summary", "files": files.len(), "tests": results.len(), "passed": passed, "failed": failed, "skipped": skipped, "todo": todo, "durationMs": (seconds * 1000.0) as u64 })
        ),
        Reporter::Junit => print!("{}", junit(&results, seconds)),
    }
    Ok(if fatal {
        2
    } else if failed > 0 {
        1
    } else {
        0
    })
}

/// The test files that (transitively) import one of the changed files, or are one of them.
fn affected<'a>(
    prog: &Program,
    files: &[&'a TestFile],
    changed: &HashSet<PathBuf>,
) -> Vec<&'a TestFile> {
    let norm = |p: &Path| p.canonicalize().unwrap_or_else(|_| p.to_path_buf());
    let changed: HashSet<PathBuf> = changed.iter().map(|p| norm(p)).collect();
    let hit: HashSet<usize> = (0..prog.modules.len())
        .filter(|&m| changed.contains(&norm(&prog.modules[m].path)))
        .collect();
    // A change of something that is no module (ras.toml, a workbook, a form's design): everything.
    if hit.len() < changed.len() {
        return files.to_vec();
    }
    files
        .iter()
        .copied()
        .filter(|f| {
            let mut seen = HashSet::new();
            let mut stack = vec![f.module];
            while let Some(m) = stack.pop() {
                if hit.contains(&m) {
                    return true;
                }
                if seen.insert(m) {
                    stack.extend(prog.modules[m].imports.iter().copied());
                }
            }
            false
        })
        .collect()
}

pub fn cmd(root: &Path, args: &TestArgs) -> Result<ExitCode, String> {
    // Loads and checks the project with its tests; `None` (after printing) when it has errors.
    let load = || -> Result<Option<Program>, String> {
        let prog = crate::analyze_with_tests(root)?;
        let errors = crate::report(&prog, &prog.diagnostics, false);
        if errors > 0 {
            eprintln!("{}", crate::errors_found(errors));
            return Ok(None);
        }
        Ok(Some(prog))
    };
    let Some(prog) = load()? else {
        return Ok(ExitCode::from(2));
    };
    let all = testing::list(&prog);
    let files = select(root, &all, &args.files)?;
    if args.list {
        list(&files, args.reporter);
        return Ok(ExitCode::SUCCESS);
    }
    if files.is_empty() {
        println!("{}", tr!("テストファイルがありません（test/**/*.test.ras に置きます。場所は ras.toml の [test] include で変えられます）", "No test files (they go in test/**/*.test.ras; [test] include in ras.toml changes where)"));
        return Ok(ExitCode::SUCCESS);
    }
    let node = find_node()?;
    let addon = find_book_addon()?;
    let code = run_once(root, &prog, &files, args, &node, &addon)?;
    if !args.watch {
        return Ok(ExitCode::from(code));
    }

    use notify::{RecursiveMode, Watcher};
    let (tx, rx) = std::sync::mpsc::channel();
    let mut watcher = notify::recommended_watcher(move |res: notify::Result<notify::Event>| {
        if let Ok(ev) = res {
            let _ = tx.send(ev);
        }
    })
    .map_err(|e| e.to_string())?;
    for p in ["src", "types", "forms", "test", "ras.toml"]
        .iter()
        .map(|sub| root.join(sub))
        .chain(crate::shared_dirs(root))
    {
        if p.exists() {
            watcher
                .watch(&p, RecursiveMode::Recursive)
                .map_err(|e| e.to_string())?;
        }
    }
    println!(
        "{}",
        tr!(
            "変更を監視しています（Ctrl+C で終了）",
            "Watching for changes (Ctrl+C to stop)"
        )
    );
    while let Ok(first) = rx.recv() {
        // Debounce: editors write files in several steps.
        let mut changed: HashSet<PathBuf> = HashSet::new();
        let mut take = |ev: notify::Event| {
            if !matches!(ev.kind, notify::EventKind::Access(_)) {
                changed.extend(ev.paths.into_iter().filter(|p| {
                    p.extension().is_some_and(|e| {
                        ["ras", "toml", "json", "xlsx", "xlsm", "csv", "txt"]
                            .iter()
                            .any(|k| e.eq_ignore_ascii_case(k))
                    })
                }));
            }
        };
        take(first);
        let deadline = Instant::now() + Duration::from_millis(150);
        while let Ok(ev) = rx.recv_timeout(deadline.saturating_duration_since(Instant::now())) {
            take(ev);
        }
        if changed.is_empty() {
            continue;
        }
        let prog = match load() {
            Ok(Some(p)) => p,
            Ok(None) => continue,
            Err(e) => {
                eprintln!("error: {e}");
                continue;
            }
        };
        let all = testing::list(&prog);
        let files = match select(root, &all, &args.files) {
            Ok(f) => affected(&prog, &f, &changed),
            Err(e) => {
                eprintln!("error: {e}");
                continue;
            }
        };
        if files.is_empty() {
            continue;
        }
        println!();
        if let Err(e) = run_once(root, &prog, &files, args, &node, &addon) {
            eprintln!("error: {e}");
        }
    }
    Ok(ExitCode::SUCCESS)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_record_of_an_excel_that_no_longer_runs_is_forgotten() {
        // The id of no running process: nothing is ended, and the record goes.
        let root = std::env::temp_dir().join(format!("ras-test-record-{}", std::process::id()));
        std::fs::create_dir_all(root.join("build")).unwrap();
        let record = excel_record(&root);
        std::fs::write(&record, "4294967290 1").unwrap();
        end_left_excel(&root);
        assert!(!record.exists());
        // No record: nothing to do.
        end_left_excel(&root);
        let _ = std::fs::remove_dir_all(&root);
    }

    #[cfg(windows)]
    #[test]
    fn a_process_is_known_by_its_id_and_start_time() {
        let me = std::process::id();
        let at = ras_excel::watch::process_started(me);
        assert!(at.is_some());
        assert_eq!(ras_excel::watch::process_started(me), at);
        assert_eq!(ras_excel::watch::process_started(4294967290), None);
    }
}
