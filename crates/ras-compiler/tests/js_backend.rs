//! The JavaScript back end (spec §14.10): the generated code must run under Node with the
//! semantics the VBA build has, and its source maps must lead back to the RAS source.
//!
//! The tests that execute code need `node` on PATH and are skipped without it.

#![allow(clippy::field_reassign_with_default)]

use std::path::{Path, PathBuf};
use std::process::Command;

use ras_compiler::{
    analyze, build_js, form_source, object_source, Config, Context, FormDecl, JsOutput, ModuleKind,
    Program, SourceInput,
};

fn compile(files: &[(&str, &str)]) -> (Program, JsOutput) {
    let mut context = Context::default();
    context.sheet_code_names = vec!["Sheet1".into()];
    let sources = files
        .iter()
        .map(|(key, text)| SourceInput {
            path: PathBuf::from(format!("src/{key}.ras")),
            rel_path: format!("src/{key}.ras"),
            key: (*key).to_string(),
            kind: ModuleKind::User,
            text: (*text).to_string(),
        })
        .collect();
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    assert!(!out.files.is_empty(), "no output: {:?}", out.diagnostics);
    (prog, out)
}

fn has_node() -> bool {
    let found = Command::new("node")
        .arg("--version")
        .output()
        .is_ok_and(|o| o.status.success());
    if !found {
        eprintln!("skipped: node is not installed");
    }
    found
}

/// A project directory with the sources in `src/` and the debug build in `build/debug/`.
struct Project(PathBuf);

impl Project {
    fn new(name: &str, files: &[(&str, &str)], out: &JsOutput) -> Self {
        let root = std::env::temp_dir().join(format!("ras-js-{}-{name}", std::process::id()));
        let _ = std::fs::remove_dir_all(&root);
        for (key, text) in files {
            let p = root.join("src").join(format!("{key}.ras"));
            std::fs::create_dir_all(p.parent().unwrap()).unwrap();
            std::fs::write(p, text).unwrap();
        }
        for f in &out.files {
            let p = root.join("build").join("debug").join(&f.rel_path);
            std::fs::create_dir_all(p.parent().unwrap()).unwrap();
            std::fs::write(p, &f.text).unwrap();
        }
        Project(root)
    }

    /// Runs an entry point; returns (stdout, stderr, success).
    fn run(&self, entry: &str, mock: Option<&Path>) -> (String, String, bool) {
        self.run_with(entry, mock, &[])
    }

    fn run_with(
        &self,
        entry: &str,
        mock: Option<&Path>,
        env: &[(&str, &str)],
    ) -> (String, String, bool) {
        let mut cmd = Command::new("node");
        cmd.arg("--enable-source-maps")
            .arg(self.0.join("build").join("debug").join("ras-main.js"))
            .arg(entry)
            .current_dir(&self.0);
        cmd.env_remove("RAS_COM_ADDON").env_remove("RAS_MOCK_HOST");
        if let Some(m) = mock {
            cmd.env("RAS_MOCK_HOST", m);
        }
        cmd.env_remove("RAS_BREAK_ON_ENTRY")
            .envs(env.iter().copied());
        let o = cmd.output().expect("node");
        (
            String::from_utf8_lossy(&o.stdout).replace("\r\n", "\n"),
            String::from_utf8_lossy(&o.stderr).into_owned(),
            o.status.success(),
        )
    }
}

impl Drop for Project {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests")
        .join("js")
        .join(name)
}

#[test]
fn language_semantics_match_the_vba_build() {
    let files = [
        ("main", include_str!("js/semantics.ras")),
        ("lib", include_str!("js/lib.ras")),
    ];
    let (_, out) = compile(&files);
    assert_eq!(out.entries, vec!["Main.run"]);
    if !has_node() {
        return;
    }
    let p = Project::new("semantics", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        include_str!("js/semantics.out").replace("\r\n", "\n")
    );
}

const REPORT: &str = r#"import { lastRow } from "./sheetutil";
const TAX_RATE = 0.1;

@fast
export function rebuildReport() {
    const ws = Sheet1;
    const last = ws.lastRow();
    let total = 0.0;
    for (let r = 2; r <= last; r++) {
        const price: double = ws.cells(r, 3).value;
        const qty: double = ws.cells(r, 4).value;
        total += price * qty;
    }
    for (let r = 2; r <= last; r++) {
        ws.cells(r, 5).formula = `=ROUND(C${r}*D${r}*${1 + TAX_RATE},0)`;
    }
    status(`合計: ${total.toFixed(0)} 円`);
}

export function countCustomers(): int {
    const names = Sheet1.range("A2:A1000").toColumn();
    const seen = new Map<string, boolean>();
    for (const n of names) {
        const name = `${n}`;
        if (name.trim().length > 0) seen.set(name, true);
    }
    console.log(`customers=${seen.size} sheet=${Sheet1.name}`);
    return seen.size;
}

export function listSheets() {
    // After `filter`, the index counts the members that passed (the hidden sheet is skipped).
    const visible = worksheets.filter(ws => ws.visible == xlSheetVisible).map((ws, i) => `${i}:${ws.name}`);
    worksheets.forEach((ws, i) => { if (i == 2) console.log(i, ws.name); });
    const hidden = worksheets.find(ws => ws.visible != xlSheetVisible);
    // A late-bound member is found whatever its casing, as in VBA.
    const first: any = worksheets.toArray()[0];
    console.log(visible.join(","), hidden.name, worksheets.count, worksheets.some(ws => ws.name == "Summary"), first.name);
}
"#;

const SHEETUTIL: &str = "export function lastRow(this: Excel.Worksheet, col: int = 1): int {\n    return this.cells(this.rows.count, col).end(xlUp).row;\n}\n";

#[test]
fn host_access_goes_through_the_run_time() {
    let files = [("report", REPORT), ("sheetutil", SHEETUTIL)];
    let (_, out) = compile(&files);
    // Macro entries first, then every other function that can be started without arguments.
    assert_eq!(
        out.entries,
        vec![
            "Report.rebuildReport",
            "Report.listSheets",
            "Report.countCustomers"
        ]
    );
    let js = &out
        .files
        .iter()
        .find(|f| f.rel_path == "report.js")
        .unwrap()
        .text;
    assert!(
        js.contains("$rt.cnum($rt.get($rt.call(ws, \"Cells\", [r, 3]), \"Value\"))"),
        "{js}"
    );
    assert!(
        js.contains("$rt.put($rt.call(ws, \"Cells\", [r, 5]), \"Formula\","),
        "{js}"
    );
    assert!(js.contains("$m_sheetutil.lastRow(ws)"), "{js}");
    if !has_node() {
        return;
    }
    let p = Project::new("host", &files, &out);
    let mock = fixture("mock_excel.js");
    let (stdout, stderr, ok) = p.run("Report.rebuildReport", Some(&mock));
    assert!(ok, "{stderr}");
    // Empty cells read as 0 and numeric strings convert, as they do when VBA assigns a Variant to a Double.
    assert_eq!(stdout, "E2==ROUND(C2*D2*1.1,0)\nE5==ROUND(C5*D5*1.1,0)\nScreenUpdating=false StatusBar=合計: 1292 円 StatusBar=false ScreenUpdating=true\n");
    // The entry can be named without its module when that is unambiguous.
    let (stdout, stderr, ok) = p.run("countCustomers", Some(&mock));
    assert!(ok, "{stderr}");
    assert!(stdout.starts_with("customers=2 sheet=Data\n"), "{stdout}");
    // Array-style methods of a host collection (spec §4.4).
    assert!(
        js.contains("Array.from($rt.iter($rt.global(\"Worksheets\"))).filter("),
        "{js}"
    );
    let (stdout, stderr, ok) = p.run("listSheets", Some(&mock));
    assert!(ok, "{stderr}");
    assert!(
        stdout.starts_with("2 Summary\n0:Data,1:Summary Hidden 3 true Data\n"),
        "{stdout}"
    );
    // Without Excel, the first host access fails with an explanation and a RAS source position.
    let (_, stderr, ok) = p.run("Report.rebuildReport", None);
    assert!(!ok);
    assert!(
        stderr.contains("Excel への接続が必要") && stderr.contains("report.ras:6"),
        "{stderr}"
    );
}

#[test]
fn source_maps_lead_back_to_ras_lines() {
    let src = "function f(z: int): int {\n    return 10 / z;\n}\nexport function run() {\n    try {\n        f(0);\n    } catch (e) {\n        console.log(e.code, e.rasLine, e.rasFile.endsWith(\"m.ras\"));\n    }\n}\n";
    let files = [("m", src)];
    let (_, out) = compile(&files);
    let map: serde_json::Value = serde_json::from_str(
        &out.files
            .iter()
            .find(|f| f.rel_path == "m.js.map")
            .unwrap()
            .text,
    )
    .unwrap();
    assert_eq!(map["version"], 3);
    assert_eq!(map["sources"][0], "../../src/m.ras");
    assert!(map["mappings"].as_str().unwrap().len() > 10);
    let js = &out
        .files
        .iter()
        .find(|f| f.rel_path == "m.js")
        .unwrap()
        .text;
    assert!(js.ends_with("//# sourceMappingURL=m.js.map\n"));
    // The project's files are read from the disk; the standard library's text is in its map.
    assert!(map.get("sourcesContent").is_none());
    let lib = out
        .files
        .iter()
        .find(|f| f.rel_path == "ras_collections.js.map")
        .expect("the standard library's module");
    let lib: serde_json::Value = serde_json::from_str(&lib.text).unwrap();
    assert!(lib["sources"][0]
        .as_str()
        .unwrap()
        .ends_with("<stdlib>/ras_collections.ras"));
    assert!(lib["sourcesContent"][0]
        .as_str()
        .unwrap()
        .contains("export class"));
    assert!(
        !js.contains('\u{1}') && !js.contains('\u{2}'),
        "position markers must be stripped"
    );
    if !has_node() {
        return;
    }
    let p = Project::new("maps", &files, &out);
    let (stdout, stderr, ok) = p.run("run", None);
    assert!(ok, "{stderr}");
    assert_eq!(stdout, "11 2 true\n");
}

#[test]
fn debugger_statements_pause_the_debug_run() {
    let src = "export function run() {\n    let n = 1;\n    debugger;\n    try { debugger } catch { resume; }\n    console.log(n);\n}\n";
    let files = [("m", src)];
    let (_, out) = compile(&files);
    let js = &out
        .files
        .iter()
        .find(|f| f.rel_path == "m.js")
        .unwrap()
        .text;
    // (Besides the pause of the debug run at the entry point's first statement.)
    let written = js
        .lines()
        .filter(|l| l.contains("debugger;") && !l.contains("breakOnEntry"))
        .count();
    assert_eq!(written, 2, "{js}");
    if !has_node() {
        return;
    }
    // Without a debugger attached, the statement does nothing.
    let p = Project::new("debugger", &files, &out);
    let (stdout, stderr, ok) = p.run("run", None);
    assert!(ok, "{stderr}");
    assert_eq!(stdout, "1\n");
}

/// The original line (1-based) of each generated line's first segment in a source map.
fn mapped_lines(mappings: &str) -> Vec<Option<i64>> {
    const B64: &str = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut line = 0i64;
    let mut out = Vec::new();
    for group in mappings.split(';') {
        let mut first = None;
        for seg in group.split(',').filter(|s| !s.is_empty()) {
            let (mut fields, mut v, mut shift) = (Vec::new(), 0i64, 0);
            for c in seg.chars() {
                let d = B64.find(c).unwrap() as i64;
                v += (d & 31) << shift;
                if d & 32 != 0 {
                    shift += 5;
                } else {
                    fields.push(if v & 1 == 1 { -(v >> 1) } else { v >> 1 });
                    (v, shift) = (0, 0);
                }
            }
            if fields.len() > 2 {
                line += fields[2];
                first.get_or_insert(line + 1);
            }
        }
        out.push(first);
    }
    out
}

#[test]
fn entry_points_pause_at_their_first_statement_in_the_debug_run() {
    let src = "function helper(n: int): int {\n    return n + 1;\n}\nexport function run() {\n    // comment\n    let n = helper(1);\n    console.log(n);\n}\n@fast\nexport function quick() {\n    console.log(\"q\");\n}\nexport function empty() {\n}\n";
    let files = [("m", src)];
    let (_, out) = compile(&files);
    let file = |name: &str| &out.files.iter().find(|f| f.rel_path == name).unwrap().text;
    let js = file("m.js");
    const PAUSE: &str = "if ($rt.breakOnEntry) { $rt.breakOnEntry = false; debugger; }";
    // In the entry points only (not in `helper`, which has a parameter), before their first statement.
    assert_eq!(js.matches(PAUSE).count(), 3, "{js}");
    let lines: Vec<&str> = js.lines().collect();
    let at: Vec<usize> = (0..lines.len())
        .filter(|&i| lines[i].contains(PAUSE))
        .collect();
    assert!(
        lines[at[0] + 1].trim_start().starts_with("let n = "),
        "{js}"
    );
    assert!(
        lines[at[1] - 1].trim() == "try {" && lines[at[1] - 2].contains("$rt.suspend(63)"),
        "{js}"
    );
    // Mapped to the line of the first statement (an empty body: the function's own line).
    let map: serde_json::Value = serde_json::from_str(file("m.js.map")).unwrap();
    let mapped = mapped_lines(map["mappings"].as_str().unwrap());
    assert_eq!(
        at.iter().map(|&i| mapped[i]).collect::<Vec<_>>(),
        [Some(6), Some(11), Some(13)]
    );
    if !has_node() {
        return;
    }
    // Without a debugger attached, the pause does nothing.
    let p = Project::new("break-on-entry", &files, &out);
    let (stdout, stderr, ok) = p.run_with("M.run", None, &[("RAS_BREAK_ON_ENTRY", "1")]);
    assert!(ok, "{stderr}");
    assert_eq!(stdout, "2\n");
}

#[test]
fn uncaught_errors_show_only_ras_frames() {
    let src = "function f(z: int): int {\n    return 10 / z;\n}\nfunction g(): int {\n    return f(0);\n}\nexport function run() {\n    g();\n}\n";
    let files = [("m", src)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("uncaught", &files, &out);
    let (_, stderr, ok) = p.run("run", None);
    assert!(!ok);
    let frames: Vec<&str> = stderr
        .lines()
        .filter(|l| l.trim_start().starts_with("at "))
        .collect();
    assert_eq!(
        frames,
        [
            "    at f (src/m.ras:2:5)",
            "    at g (src/m.ras:5:5)",
            "    at run (src/m.ras:8:5) {"
        ],
        "{stderr}"
    );
    assert!(
        stderr.contains("rasFile: 'src/m.ras'") && stderr.contains("rasLine: 2"),
        "{stderr}"
    );
    assert!(
        !stderr.contains("ras-runtime.js") && !stderr.contains("node:internal"),
        "{stderr}"
    );
}

#[test]
fn modules_in_subdirectories_and_import_cycles() {
    let a = "import { pong } from \"./util/b\";\nexport let hits = 0;\nexport function ping(n: int): int {\n    hits++;\n    return n <= 0 ? 0 : pong(n - 1) + 1;\n}\nexport function run() {\n    console.log(ping(5), hits);\n}\n";
    let b = "import { ping } from \"../a\";\nexport function pong(n: int): int {\n    return n <= 0 ? 0 : ping(n - 1) + 1;\n}\n";
    let files = [("a", a), ("util/b", b)];
    let (_, out) = compile(&files);
    let map: serde_json::Value = serde_json::from_str(
        &out.files
            .iter()
            .find(|f| f.rel_path == "util/b.js.map")
            .unwrap()
            .text,
    )
    .unwrap();
    assert_eq!(map["sources"][0], "../../../src/util/b.ras");
    if !has_node() {
        return;
    }
    let p = Project::new("cycle", &files, &out);
    let (stdout, stderr, ok) = p.run("A.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(stdout, "5 3\n");
}

#[test]
fn standard_modules_are_called_by_name_without_import() {
    let a = "export let hits = 0;\nexport function ping(n: int): int {\n    hits++;\n    return n <= 0 ? 0 : B.pong(n - 1) + 1;\n}\nexport function run() {\n    console.log(ping(5), A.hits);\n}\n";
    let b = "export function pong(n: int): int {\n    return n <= 0 ? 0 : A.ping(n - 1) + 1;\n}\n";
    let files = [("a", a), ("util/b", b)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("module_names", &files, &out);
    let (stdout, stderr, ok) = p.run("A.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(stdout, "5 3\n");
}

/// The callback methods of a 2-D array take it a row at a time, and a `map` that gives an array a
/// row makes a 2-D array (its short rows filled with the zero value), as in the VBA build.
#[test]
fn two_dimensional_arrays_go_a_row_at_a_time() {
    let src = "/** 2 次元配列の行ごとのメソッドと、配列を返す map を確かめ、結果を 1 つの文字列で返す。 */\nexport function jag(): string {\n    const out: string[] = [];\n    // 配列を返す map は 2 次元配列（短い行は既定値で埋める）\n    const rows = [\"a\\tb\", \"c\\td\\te\", \"f\\tg\"].map(r => r.split(\"\\t\"));\n    out.push(`${rows.rows} ${rows.cols} ${rows[1][2]} [${rows[0][2]}]`);\n    // 行ごとのメソッド\n    const kept = rows.filter(c => c[0] != \"c\");\n    out.push(`${kept.rows} ${kept[1][1]}`);\n    out.push(rows.map(c => c[1]).join(\",\"));\n    const found = rows.find(c => c[0] == \"c\");\n    out.push(`${found.length} ${found[2]}`);\n    out.push(`${rows.find(c => c[0] == \"z\").length}`);\n    out.push(`${rows.findIndex(c => c[1] == \"g\")} ${rows.some(c => c[2] == \"e\")} ${rows.every(c => c.length == 3)}`);\n    out.push(rows.reduce((n, c) => n + c[0], \"\"));\n    rows.forEach((c, i) => debug.print(`${i} ${c.join(\"|\")}`));\n    // 連鎖\n    out.push(rows.filter(c => c[2] == \"\").map(c => c[0] + c[1]).join(\",\"));\n    const nums = [[1, 2], [3, 4], [5, 6]];\n    out.push(nums.filter(r => r[0] > 1).map(r => r[0] * r[1]).join(\",\"));\n    const empty: string[] = [];\n    const e = empty.map(s => [s]);\n    out.push(`${e.rows} ${rows.filter(c => false).rows}`);\n    // 自分自身への代入\n    let m = nums;\n    m = m.filter(r => r[1] != 4);\n    out.push(`${m.rows} ${m[1][0]}`);\n    return out.join(\"/\");\n}\n\nexport function show() {\n    debug.print(jag());\n}\n";
    let files = [("main", src)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("rows", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.show", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "0 a|b|
1 c|d|e
2 f|g|
3 3 e []/2 g/b,d,g/3 e/0/2 true true/acf/ab,fg/12,30/0 0/2 5
"
    );
}

/// A row of a 2-D array is a copy (`m[i]`, `for...of`), and `push` adds one, widening the array
/// or filling the row with the zero value, as in the VBA build.
#[test]
fn rows_of_two_dimensional_arrays_are_copied_and_pushed() {
    let src = r#"/** 2 次元配列の行の取り出し・for...of・push を確かめ、結果を 1 つの文字列で返す。 */
export function jag(): string {
    const out: string[] = [];
    const m: int[][] = [];
    for (let i = 0; i < 3; i++) {
        m.push([i, i * 10]);
    }
    // 長い行は列を広げ、短い行は既定値で埋める
    m.push([7, 8, 9]);
    m.push([5]);
    out.push(`${m.rows} ${m.cols} ${m[0].join(",")} ${m[^1].join(",")}`);
    // 行は写し
    const r = m[1];
    r.push(99);
    r[0] = -1;
    out.push(`${m[1].join(",")} ${r.join(",")}`);
    m[1][2] = 4;
    m[^2][0] += 1;
    let s = "";
    for (const row of m) {
        s += `[${row.join(",")}]`;
    }
    out.push(s);
    // 空の行だけでは行が増えない
    const e: string[][] = [];
    e.push([]);
    out.push(`${e.rows}`);
    try {
        const z = m[9];
        out.push(`${z.length}`);
    } catch (err) {
        out.push(`err ${err.code}`);
    }
    return out.join("/");
}

export function show() {
    debug.print(jag());
}
"#;
    let files = [("main", src)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("jagged", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.show", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "5 3 0,0,0 5,0,0/1,10,0 -1,10,0,99/[0,0,0][1,10,4][2,20,0][8,8,9][5,0,0]/0/err 9\n"
    );
}

#[test]
fn unsupported_constructs_are_reported() {
    let src = "declare module \"user32\" {\n    function GetForegroundWindow(): ptr;\n}\nexport function run() {\n    const h = GetForegroundWindow();\n}\n";
    let (_, out) = compile(&[("m", src)]);
    let codes: Vec<&str> = out.diagnostics.iter().map(|d| d.code).collect();
    assert_eq!(codes, vec!["W1410"]);
}

const FORM_MAIN: &str = r#"export function run() {
    frmInput.show();
    console.log(frmInput.summary());
    unload(frmInput);
    frmInput.show(vbModeless);
    console.log(`end ${frmInput.caption}`);
}
"#;

/// A form's code-behind runs in the debug build; the form is drawn by a host (the VS Code
/// extension), here a test double that plays a user (spec §14.10.7).
#[test]
fn forms_run_with_a_host() {
    let spec = include_str!("js/forms/frmInput.form.json");
    let code = include_str!("js/forms/frmInput.ras");
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: FORM_MAIN.into(),
        },
        form_source(
            PathBuf::from("forms/frmInput.ras"),
            "frmInput",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    assert!(!out.files.is_empty(), "no output: {:?}", out.diagnostics);
    assert_eq!(out.entries, vec!["Main.run", "frmInput.show"]);
    let js = &out
        .files
        .iter()
        .find(|f| f.rel_path == "@forms/frmInput.js")
        .expect("the form's module")
        .text;
    assert!(js.contains("$rt.form(\"frmInput\", {"), "{js}");
    assert!(js.contains("$rt.put($me, \"Caption\","), "{js}");
    assert!(
        js.contains("fn: ($a) => closing($a[0], $a[1].v)"),
        "byref parameters get the cell: {js}"
    );
    // Handlers attached at run time (spec §12.2.3): the form is their owner.
    assert!(
        js.contains("$rt.listen($rt.get($me, \"chkAgree\"), \"Click\", "),
        "{js}"
    );
    assert!(
        js.contains(
            "firstSpin = $rt.listen($rt.get($me, \"spnQty\"), \"SpinUp\", spunOnce, $me, -1)"
        ),
        "{js}"
    );
    let manifest = &out
        .files
        .iter()
        .find(|f| f.rel_path == "ras-debug.json")
        .unwrap()
        .text;
    assert!(
        manifest.contains("\"forms\": [\n    \"frmInput\"\n  ]"),
        "{manifest}"
    );
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-forms", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", FORM_MAIN);
    write("forms/frmInput.ras", code);
    write("forms/frmInput.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.run", Some(&fixture("mock_forms.js")));
    assert!(ok, "{stderr}");
    let expected = "\
show frmInput modal=true \"入力 1\" txtName:TextBox cboKind:ComboBox chkAgree:CheckBox chkMaybe:CheckBox fraSize:Frame fraSize/optS:OptionButton fraSize/optM:OptionButton spnQty:SpinButton lstStaff:ListBox btnOK:CommandButton btnBoom:CommandButton
draw txtName= seq=undefined
focus txtName
draw txtName=NG seq=1
focus txtName
draw txtName=NG seq=1
focus txtName
draw txtName=YAMADA seq=2
focus txtName
focus cboKind
agree false 1
focus chkAgree
maybe=Null
focus chkMaybe
maybe=True
focus chkMaybe
maybe=False
focus chkMaybe
optS=false optM=true
focus optM
up 2
first spin
spin spnQty
focus spnQty
up 3
spin spnQty
focus spnQty
up 3
spin spnQty
error frmInput.btnBoom_Click: 実行時エラー 9: インデックスが有効範囲にありません。 (3)（forms/frmInput.ras:56）
clicked btnBoom
focus btnBoom
QueryClose mode=0
focus btnBoom
hide
clicked btnOK
YAMADA/予約:1/3/false/3/1/002:佐藤:山田/入力用:120
QueryClose mode=1
Terminate
show frmInput modal=false \"入力 1\" txtName:TextBox cboKind:ComboBox chkAgree:CheckBox chkMaybe:CheckBox fraSize:Frame fraSize/optS:OptionButton fraSize/optM:OptionButton spnQty:SpinButton lstStaff:ListBox btnOK:CommandButton btnBoom:CommandButton
draw txtName= seq=undefined
focus txtName
end 入力 1
QueryClose mode=0
focus txtName
Terminate
B2=false
";
    assert_eq!(stdout, expected, "{stderr}");
    assert!(
        stderr.contains("[ras] frmInput.btnBoom_Click: 実行時エラー 9"),
        "{stderr}"
    );
    // Without a host (outside VS Code), showing a form explains where it can be shown.
    let (_, stderr, ok) = p.run("frmInput.show", None);
    assert!(!ok);
    assert!(stderr.contains("VS Code"), "{stderr}");
}

const UNIONS: &str = r#"
class Circle {
    r: double = 1;
    area(): double { return 3 * this.r * this.r; }
    label(): string { return "circle"; }
}
class Square {
    s: double = 2;
    area(): double { return this.s * this.s; }
    label(): string { return "square"; }
}

function describe(x: Circle | Square): string {
    if (x instanceof Circle) {
        return `${x.label()} r=${x.r} a=${x.area()}`;
    }
    return `${x.label()} s=${x.s} a=${x.area()}`;
}

function kind(v: string | int | boolean): string {
    if (typeof v == "String") return `s:${v.length}`;
    if (typeof v == "Long") return `i:${v + 1}`;
    return `b:${v}`;
}

export function run() {
    const shapes: (Circle | Square)[] = [new Circle(), new Square()];
    for (const s of shapes) console.log(describe(s), s.area());
    let v: string | int | boolean = "abc";
    console.log(kind(v), v == "abc", v == 3);
    v = 7;
    console.log(kind(v), v == 7, v == "7");
    v = true;
    console.log(kind(v));
    const w: string | double = 4;
    console.log(typeof w);
}
"#;

#[test]
fn union_types_narrow_like_the_vba_build() {
    let files = [("main", UNIONS)];
    let (_, out) = compile(&files);
    let js = &out
        .files
        .iter()
        .find(|f| f.rel_path == "main.js")
        .unwrap()
        .text;
    // Values of different kinds are not equal; a number's `TypeName` follows the static type when it can.
    assert!(js.contains("$rt.unionEq(v, \"abc\")"), "{js}");
    assert!(js.contains("$rt.typeName(w, \"Double\")"), "{js}");
    if !has_node() {
        return;
    }
    let p = Project::new("unions", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "circle r=1 a=3 3\nsquare s=2 a=4 4\ns:3 true false\ni:8 true false\nb:true\nDouble\n"
    );
}

const SCRIPTING: &str = r#"
export function files() {
    const fso = new Scripting.FileSystemObject();
    if (fso.folderExists("work")) fso.deleteFolder("work");
    const work = fso.createFolder("work");
    const out = fso.createTextFile(fso.buildPath(work.path, "名簿.txt"));
    out.writeLine("佐藤,41");
    out.write("鈴木,");
    out.writeLine("29");
    out.close();
    const f = fso.getFile("work\\名簿.txt");
    console.log(`${f.name} ${f.size} ${fso.getBaseName(f.path)} ${fso.getExtensionName(f.path)} ${f.parentFolder.name} ${typeof f}`);
    const ts = fso.openTextFile(f.path, forReading);
    while (!ts.atEndOfStream) {
        const at = ts.line;
        console.log(`${at}:${ts.readLine()}`);
    }
    ts.close();
    const more = f.openAsTextStream(forAppending);
    more.writeLine("高橋,35");
    more.close();
    console.log(`${fso.openTextFile(f.path).readAll().length}`);
    // Unicode: UTF-16 with a byte order mark.
    const u = fso.createTextFile("work/u.txt", true, true);
    u.write("あ");
    u.close();
    console.log(`${fso.getFile("work/u.txt").size} ${fso.openTextFile("work/u.txt", forReading, false, tristateTrue).readAll()}`);
    // Copies with wildcards, the collections of a folder, moves and deletes.
    work.subFolders.add("copy");
    fso.copyFile("work\\*.txt", "work\\copy\\");
    let names = "";
    for (const file of fso.getFolder("work/copy").files) names += `${file.name};`;
    fso.moveFile("work/copy/u.txt", "work/v.txt");
    fso.deleteFile("work/copy/*.txt");
    console.log(`${names} ${work.files.count} ${work.subFolders.count} ${work.subFolders("copy").files.count} ${fso.fileExists("work/v.txt")}`);
    console.log(`${fso.getParentFolderName("C:\\a\\b.txt")} ${fso.getFileName("C:\\a\\b.txt")} ${fso.getBaseName("a/b.tar.gz")} ${fso.getDriveName("C:\\a")}`);
    try {
        fso.getFile("work/none.txt");
    } catch (e) {
        console.log(`${e.code}`);
    }
    try {
        fso.createFolder("work");
    } catch (e) {
        console.log(`${e.code}`);
    }
    work.delete();
    console.log(`${fso.folderExists("work")}`);
}

export function dictionary() {
    const d = createObject("Scripting.Dictionary");
    d.add("b", 2);
    d.add("a", 1);
    d["c"] = 3;
    d["a"] = 10;
    console.log(`${d.count} ${d.exists("a")} ${d.exists("A")} ${d("a")} ${d.item("b")} ${d.keys().join(",")} ${d.items().join(",")}`);
    let keys = "";
    for (const k of d) keys += `${k}`;
    try {
        d.add("a", 0);
    } catch (e) {
        console.log(`${keys} ${e.code}`);
    }
    d.remove("b");
    const missing = d("zz");
    console.log(`${d.count} ${typeof missing}`);
    const t = new Scripting.Dictionary();
    t.compareMode = vbTextCompare;
    t.add("Key", 1);
    console.log(`${t.exists("KEY")} ${typeof t}`);
}

export function regex() {
    const re = new VBScript.RegExp();
    re.pattern = "(\\d{4})/(\\d{1,2})";
    re.global = true;
    const text = "2026/3 と 2025/12";
    const found = re.execute(text);
    console.log(`${re.test(text)} ${found.count} ${found(1).value} ${found(1).firstIndex} ${found(0).subMatches(1)} ${found.item(0).length}`);
    let years = "";
    for (const m of found) years += `${m.subMatches(0)};`;
    console.log(`${years} ${re.replace(text, "$2月")}`);
    re.global = false;
    console.log(`${re.replace(text, "$1年")} ${re.execute(text).count}`);
    re.pattern = "^abc";
    re.ignoreCase = true;
    console.log(`${re.test("ABCdef")}`);
    re.pattern = "(";
    try {
        re.test("x");
    } catch (e) {
        console.log(`${e.code}`);
    }
    try {
        createObject("ADODB.Connection");
    } catch (e) {
        console.log(`${e.code}`);
    }
}
"#;

#[test]
fn scripting_objects_run_without_com() {
    let files = [("tools", SCRIPTING)];
    let (prog, out) = compile(&files);
    // The VBA build creates them by their ProgID, late-bound: no reference to their libraries.
    let vba = ras_compiler::build(&prog, &ras_compiler::BuildOptions::default());
    let bas = &vba
        .files
        .iter()
        .find(|f| f.file_name == "Tools.bas")
        .expect("Tools.bas")
        .code;
    for want in [
        "Dim fso As Object",
        "Set fso = CreateObject(\"Scripting.FileSystemObject\")",
        "Set ts = fso.OpenTextFile(f.Path, 1&)",
        "Set d = CreateObject(\"Scripting.Dictionary\")",
        "Set re = CreateObject(\"VBScript.RegExp\")",
        "re.Global = True",
    ] {
        assert!(bas.contains(want), "{want}\n{bas}");
    }
    if !has_node() {
        return;
    }
    let p = Project::new("scripting", &files, &out);
    let (stdout, stderr, ok) = p.run("Tools.files", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout.lines().collect::<Vec<_>>(),
        vec![
            "名簿.txt 18 名簿 txt work File",
            "1:佐藤,41",
            "2:鈴木,29",
            "21",
            "4 あ",
            "u.txt;名簿.txt; 3 1 0 true",
            "C:\\a b.txt b.tar C:",
            "53",
            "58",
            "false",
        ]
    );
    let (stdout, stderr, ok) = p.run("Tools.dictionary", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout.lines().collect::<Vec<_>>(),
        vec![
            "3 true false 10 2 b,a,c 2,10,3",
            "bac 457",
            "3 Empty",
            "true Dictionary"
        ]
    );
    let (stdout, stderr, ok) = p.run("Tools.regex", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout.lines().collect::<Vec<_>>(),
        vec![
            "true 2 2025/12 9 3 6",
            "2026;2025; 3月 と 12月",
            "2026年 と 2025/12 1",
            "true",
            "5020",
            "429"
        ]
    );
}

const REGEX_LITERALS: &str = r#"
export function literals() {
    const re = /(\d{4})\/(\d{1,2})/g;
    const text = "2026/3 と 2025/12";
    console.log(`${re.test(text)} ${re.execute(text).count} ${re.global} ${re.ignoreCase} ${typeof re}`);
    console.log(`${/^abc/i.test("ABCdef")} ${/^abc/.test("ABCdef")} ${/^b$/m.test("a\nb")}`);
    let n = 0;
    for (const m of /[a-z]+/g.execute("ab cd e")) n += m.length;
    console.log(`${n} ${10 / 4 / 5} ${!/x/.test("y")}`);
}

export function widths() {
    const guide = /^ｶﾞｲﾄﾞ\s[a-c]+\d$/w;
    console.log(`${guide.test("ガイド　ａb１")} ${guide.test("ｶﾞｲﾄﾞ ab1")} ${guide.test("ガイド ａB１")}`);
    console.log(`${/^ｶﾞｲﾄﾞ\s[a-c]+\d$/iw.test("ガイド ａB１")} ${/^[a-c]+$/.test("ａ")}`);
    console.log(/ｱ/gw.replace("アｱあ", "x") + /１\.５/w.replace("1.5 １．５", "y"));
    console.log(/[^０-９]/gw.replace("a1ｂ２", "") + /[パ]+/w.execute("ﾊﾟパﾊ")(0).value);
    // `ｶﾞ` is `ガ`, not `カ` and a mark.
    console.log(`${/カ/w.test("ｶﾞ")} ${/^[カ]$/w.test("ｶ")} ${/[^ガ]/gw.replace("ガｶﾞカｶ", "")} ${/[ァ-ヶー]+/w.execute("abﾃﾞｰﾀです")(0).value}`);
}

export function shared(text: string): int {
    const digits = /\d+/g;
    const word = /[a-z]+/;
    const own = /x/;
    own.ignoreCase = true;
    keep(word);
    let n = 0;
    for (const s of text.split(" ")) {
        if (/^#/.test(s)) continue;
        n += digits.execute(s).count + (own.test(s) ? 100 : 0);
    }
    return n;
}

function keep(re: VBScript.RegExp) {}

export function sharedCount() {
    console.log(shared("a1 #9 b22x X3"));
}
"#;

#[test]
fn regular_expression_literals_make_regexp_objects() {
    let files = [("tools", REGEX_LITERALS)];
    let (prog, out) = compile(&files);
    let vba = ras_compiler::build(&prog, &ras_compiler::BuildOptions::default());
    let file = |name: &str| {
        &vba.files
            .iter()
            .find(|f| f.file_name == name)
            .unwrap_or_else(|| panic!("{name}"))
            .code
    };
    let bas = file("Tools.bas");
    for want in [
        "Dim re As Object",
        "Set re = RAS_RegExp(\"(\\d{4})\\/(\\d{1,2})\", \"g\")",
        // Used only to match: one object, made once.
        "RAS_SharedRegExp(\"^abc\", \"i\").Test(\"ABCdef\")",
        "RAS_SharedRegExp(\"^abc\").Test(\"ABCdef\")",
        "For Each m In RAS_SharedRegExp(\"[a-z]+\", \"g\").Execute(\"ab cd e\")",
        "Set digits = RAS_SharedRegExp(\"\\d+\", \"g\")",
        "If RAS_SharedRegExp(\"^#\").Test(s) Then",
        // Passed on or changed: an object of its own.
        "Set word = RAS_RegExp(\"[a-z]+\")",
        "Set own = RAS_RegExp(\"x\")",
        // `w` is compiled into the pattern.
        "Set guide = RAS_SharedRegExp(\"^(?:ガ|ｶﾞ)[ｲイ](?:ド|ﾄﾞ)[\\s\\u3000][a-cａ-ｃ]+[0-9０-９]$\")",
        "RAS_SharedRegExp(\"[ｱア]\", \"g\")",
        "RAS_SharedRegExp(\"[1１][.．][5５]\")",
    ] {
        assert!(bas.contains(want), "{want}\n{bas}");
    }
    let runtime = file("RAS_Runtime.bas");
    for want in [
        "Set RAS_RegExp = CreateObject(\"VBScript.RegExp\")",
        "Private ras_regExps As Object",
        "If Not ras_regExps.Exists(key) Then ras_regExps.Add key, RAS_RegExp(pattern, flags)",
    ] {
        assert!(runtime.contains(want), "{want}\n{runtime}");
    }
    if !has_node() {
        return;
    }
    let p = Project::new("regex-literals", &files, &out);
    let (stdout, stderr, ok) = p.run("Tools.literals", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout.lines().collect::<Vec<_>>(),
        vec!["true 2 true false RegExp", "true false true", "5 0 true"]
    );
    let (stdout, stderr, ok) = p.run("Tools.widths", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout.lines().collect::<Vec<_>>(),
        vec![
            "true true false",
            "true false",
            "xxあy １．５",
            "1２ﾊﾟパ",
            "false true ガｶﾞ ﾃﾞｰﾀ"
        ]
    );
    let (stdout, stderr, ok) = p.run("Tools.sharedCount", None);
    assert!(ok, "{stderr}");
    assert_eq!(stdout.trim(), "203");
}

/// A function of a module named as one of VBA's would hide it for the whole project:
/// `RAS_Runtime` calls `Left$`, and Excel then stops at a compile error (seen with Excel 2021).
#[test]
fn a_function_named_as_one_of_vba_is_renamed_in_the_vba_build() {
    let source = "let trim = 0;\n\n@macro\nfunction left() {\n    trim += 1;\n}\n\nexport function format(): int {\n    left();\n    return trim;\n}\n";
    let (prog, _) = compile(&[("main", source)]);
    let vba = ras_compiler::build(&prog, &ras_compiler::BuildOptions::default());
    let all: String = vba
        .files
        .iter()
        .map(|f| f.code.as_str())
        .collect::<Vec<_>>()
        .join("\n");
    let main = &vba
        .files
        .iter()
        .find(|f| f.file_name == "Main.bas")
        .expect("Main.bas")
        .code;
    for want in ["Sub left_()", "Function format_() As Long", "trim_ As Long"] {
        assert!(all.contains(want), "{want}\n{all}");
    }
    for bad in ["Sub left()", "Function format()", " trim As Long"] {
        assert!(!main.contains(bad), "{bad}\n{main}");
    }
}

const FILE_IO: &str = r#"
class Rec { n: int = 0; }
export function run() {
    if (dir("work", vbDirectory) != "") {
        kill("work\\*");
        rmDir("work");
    }
    mkDir("work");
    const path = "work\\out.txt";
    const f = freeFile();
    fileOpen(f, path, forOutput);
    printLine(f, "名前", 1, 2.5, true);
    print(f, "no newline");
    printLine(f);
    writeLine(f, "x,y", 3, false, -1.5);
    write(f, "y");
    writeLine(f, 7);
    fileClose(f);
    console.log(`len=${fileLen(path)} free=${freeFile()}`);
    fileOpen(1, path, forInput, accessRead, lockShared);
    for (let i = 0; i < 2; i++) console.log(`[${lineInput(1)}]`);
    let s = "";
    let n = 0;
    let b = true;
    let d = 0.0;
    const r = new Rec();
    input(1, s, n, b, d);
    console.log(`${s}|${n}|${b}|${d}`);
    input(1, s, r.n);
    console.log(`${s}|${r.n}|${eof(1)}|${seek(1)}`);
    seek(1, 1);
    console.log(inputString(1, 3));
    fileClose(1);
    fileOpen(2, "work/b.bin", forBinary);
    filePut(2, 42, 1);
    filePut(2, "あいう");
    const arr: int[] = [7, 8];
    filePut(2, arr);
    let back = 0;
    fileGet(2, back, 1);
    let txt = "xxx";
    fileGet(2, txt);
    const arr2: int[] = [0, 0];
    fileGet(2, arr2);
    console.log(`${back} ${txt} ${arr2.join(",")} lof=${lof(2)} loc=${loc(2)} mode=${fileAttr(2, 1) == forBinary} eof=${eof(2)}`);
    fileGet(2, back);
    console.log(`eof=${eof(2)}`);
    fileClose();
    fileOpen(3, "work/r.dat", forRandom, accessDefault, lockDefault, 16);
    filePut(3, "abc", 2);
    let rs = "";
    fileGet(3, rs, 2);
    console.log(`${rs} ${loc(3)} ${lof(3)}`);
    reset();
    rename("work/b.bin", "work/c.bin");
    let names = "";
    let e = dir("work\\*.*");
    while (e != "") {
        names += `${e};`;
        e = dir();
    }
    console.log(names);
    try {
        fileOpen(9, "work/none.txt", forInput);
    } catch (err) {
        console.log(`${err.code}`);
    }
    try {
        printLine(5, "x");
    } catch (err) {
        console.log(`${err.code}`);
    }
    fileOpen(4, "work/c.bin", forBinary, accessRead);
    try {
        filePut(4, 1);
    } catch (err) {
        console.log(`${err.code}`);
    }
    try {
        kill("work/c.bin");
    } catch (err) {
        console.log(`${err.code}`);
    }
    fileClose(4);
    kill("work\\*.*");
    rmDir("work");
    console.log(`${dir("work", vbDirectory) == ""}`);
}
"#;

#[test]
fn files_opened_by_number_run_without_excel() {
    let files = [("Main", FILE_IO)];
    let (_prog, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("fileio", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout.lines().collect::<Vec<_>>(),
        vec![
            "len=55 free=1",
            "[名前12.5true]",
            "[no newline]",
            "x,y|3|false|-1.5",
            "y|7|true|56",
            "名前1",
            "42 あいう 7,8 lof=18 loc=18 mode=true eof=false",
            "eof=true",
            "abc 2 21",
            "c.bin;out.txt;r.dat;",
            "53",
            "52",
            "75",
            "75",
            "true",
        ]
    );
}

const ASK_MAIN: &str = r#"export function run() {
    const color = new frmAsk("色", "青").showModal();
    console.log(`color: ${color}`);
    const a = new frmAsk("A");
    const b = new frmAsk("B");
    console.log(`${a.describe()} ${b.describe()}`);
    a.note = "first";
    b.note += "+b";
    console.log(`notes: ${a.note} ${b.note} ${frmAsk.note}`);
    console.log(`cancelled: [${a.showModal()}]`);
    console.log(`closed: [${b.showModal()}]`);
    frmAsk.txtAnswer.text = "既定";
    console.log(`default: ${frmAsk.showModal()}`);
}
"#;

/// `new frmAsk(...)` runs the form's `constructor`; instances keep their own variables;
/// `showModal()` returns what `this.close(value)` passed (spec §14.11.9).
#[test]
fn forms_take_arguments_and_return_values() {
    let spec = include_str!("js/forms/frmAsk.form.json");
    let code = include_str!("js/forms/frmAsk.ras");
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: ASK_MAIN.into(),
        },
        form_source(
            PathBuf::from("forms/frmAsk.ras"),
            "frmAsk",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    assert!(!out.files.is_empty(), "no output: {:?}", out.diagnostics);
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-ask", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", ASK_MAIN);
    write("forms/frmAsk.ras", code);
    write("forms/frmAsk.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.run", Some(&fixture("mock_ask.js")));
    assert!(ok, "{stderr}");
    let expected = "\
show frmAsk#1 \"色\" modal=true
asking 色 (1)
hide #1
bye 色
color: 色=赤
A/0 B/0
notes: first none+b none
show frmAsk#2 \"A\" modal=true
asking A (1)
hide #2
bye A
cancelled: []
show frmAsk#3 \"B\" modal=true
asking B (1)
hide #3
bye B
closed: []
show frmAsk#4 \"質問\" modal=true
asking  (1)
hide #4
bye 
default: =既定
";
    assert_eq!(stdout, expected, "{stderr}");
}

const ORDER_MAIN: &str =
    "export function run() {\n    console.log(new frmOrder().showModal());\n}\n";

/// The validation of a form (spec §14.11.12) in the debug run: a rule checks its control when
/// the focus leaves it, the error goes to the label `<control>Error` (made under the control when
/// the form has none, transparent), a committed control is checked again as it changes, rules
/// change with what was entered (`txtCorp` shows its error in the label the form passes as
/// `errorLabel`), and `validateAll` shows every error and focuses the first.
#[test]
fn forms_validate_their_input() {
    let spec = include_str!("js/forms/frmOrder.form.json");
    let code = include_str!("js/forms/frmOrder.ras");
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: ORDER_MAIN.into(),
        },
        form_source(
            PathBuf::from("forms/frmOrder.ras"),
            "frmOrder",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    assert!(!out.files.is_empty(), "no output: {:?}", out.diagnostics);
    // The library is no entry point of the project.
    assert_eq!(out.entries, vec!["Main.run", "frmOrder.show"]);
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-order", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", ORDER_MAIN);
    write("forms/frmOrder.ras", code);
    write("forms/frmOrder.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.run", Some(&fixture("mock_validation.js")));
    assert!(ok, "{stderr}");
    let expected = "\
show txtName,txtAge,txtAgeError,cboKind,fraCorp,txtCorp,lblCorpMessage,chkAgree,btnOK
  focus txtName
> {\"t\":\"focus\",\"control\":\"txtName\"}
> {\"t\":\"focus\",\"control\":\"txtAge\"}
  txtNameError \"名前を入力してください\" visible=true back=0 fore=204 at 12,31 150x17
  focus txtAge
> {\"t\":\"input\",\"control\":\"txtAge\",\"text\":\"abc\",\"seq\":1}
> {\"t\":\"focus\",\"control\":\"cboKind\"}
  txtAgeError \"整数で入力してください\" visible=true back=1 fore=2147483666 at 170,48 120x18
  focus cboKind
> {\"t\":\"focus\",\"control\":\"txtAge\"}
  cboKindError \"入力してください\" visible=true back=0 fore=204 at 12,103 150x17
  focus txtAge
> {\"t\":\"input\",\"control\":\"txtAge\",\"text\":\"30\",\"seq\":2}
  txtAgeError \"\" visible=false back=1 fore=2147483666 at 170,48 120x18
  focus txtAge
> {\"t\":\"select\",\"control\":\"cboKind\",\"index\":1}
  cboKindError \"\" visible=false back=0 fore=204 at 12,103 150x17
  focus cboKind
> {\"t\":\"click\",\"control\":\"btnOK\"}
  chkAgreeError \"同意が必要です\" visible=true back=0 fore=204 at 12,199 150x17
  fraCorp/lblCorpMessage \"法人名を入力してください\" visible=true back=1 fore=2147483666 at 6,30 180x14
  focus txtName
> {\"t\":\"input\",\"control\":\"txtName\",\"text\":\"山田\",\"seq\":3}
  txtNameError \"\" visible=false back=0 fore=204 at 12,31 150x17
  focus txtName
> {\"t\":\"click\",\"control\":\"chkAgree\"}
  chkAgreeError \"\" visible=false back=0 fore=204 at 12,199 150x17
  focus chkAgree
> {\"t\":\"input\",\"control\":\"txtCorp\",\"text\":\"ABC\",\"seq\":4}
  fraCorp/lblCorpMessage \"\" visible=false back=1 fore=2147483666 at 6,30 180x14
  focus txtCorp
> {\"t\":\"click\",\"control\":\"btnOK\"}
hide 
山田
";
    assert_eq!(stdout, expected, "{stderr}");
}

const SCHEMAS: &str = r#"import * as z from "validation";

export function run() {
    const limit = 3;
    const cases: [z.ValidationSchema, string][] = [
        [z.string().required(), "  "],
        [z.string(), ""],
        [z.string().max(3), "abcd"],
        [z.string().min(2, "2 文字以上"), "a"],
        [z.string().length(3), "ab"],
        [z.string().regex("^[0-9]+$"), "12a"],
        [z.string().email(), "a@b.jp"],
        [z.string().email(), "a@b"],
        [z.string().oneOf(["A", "B"]), "C"],
        [z.string().refine(v => v.length < limit, "短く"), "abc"],
        [z.int(), "1.5"],
        [z.int().min(1.0).max(10.0), "11"],
        [z.int("整数で"), "x"],
        [z.number().positive(), "0"],
        [z.number().nonnegative(), "-0.5"],
        [z.number(), " 2.5 "],
        [z.date(), "2026/13/40"],
        [z.date().min(cDbl(dateSerial(2026, 1, 1))), "2025/12/31"],
        [z.boolean().required(), "false"],
        [z.boolean(), "false"],
        [z.string().required().noTrim().min(2), " a"],
    ];
    for (const [s, v] of cases) {
        console.log(`[${v}] ${s.check(v)}`);
    }
}
"#;

/// The rules of `ValidationSchema` (spec §14.11.12).
#[test]
fn validation_schemas_check_values() {
    let files = [("main", SCHEMAS)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("schemas", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "\
[  ] 入力してください
[] 
[abcd] 3 文字以内で入力してください
[a] 2 文字以上
[ab] 3 文字で入力してください
[12a] 形式が正しくありません
[a@b.jp] 
[a@b] メールアドレスの形式で入力してください
[C] 一覧から選択してください
[abc] 短く
[1.5] 整数で入力してください
[11] 10 以下で入力してください
[x] 整数で
[0] 0 より大きい値を入力してください
[-0.5] 0 以上で入力してください
[ 2.5 ] 
[2026/13/40] 日付で入力してください
[2025/12/31] 2026/01/01 以上で入力してください
[false] チェックしてください
[false] 
[ a] 
",
        "{stderr}"
    );
}

const DATES: &str = r#"export function run() {
    // The end of the month is kept, not carried over (unlike JavaScript's setMonth).
    console.log(dateAdd("m", 1, dateSerial(2026, 1, 31)), dateAdd("m", 1, dateSerial(2024, 1, 31)), dateAdd("m", -1, dateSerial(2026, 3, 31)));
    console.log(dateAdd("m", 13, dateSerial(2026, 1, 31)), dateAdd("yyyy", 1, dateSerial(2024, 2, 29)), dateAdd("q", 1, dateSerial(2026, 11, 30)));
    console.log(dateAdd("d", 1, dateSerial(2026, 12, 31)), dateAdd("d", -1, dateSerial(2026, 1, 1)), dateAdd("h", 25, dateSerial(2026, 12, 31) + timeSerial(23, 0, 0)));
    console.log(dateAdd("m", 1, dateSerial(2026, 1, 31) + timeSerial(10, 30, 0)));
    // DateSerial carries months and days over, and reads two-digit years as VBA does.
    console.log(dateSerial(2026, 14, 0), dateSerial(2026, 1, -1), dateSerial(2026, 0, 1), dateSerial(26, 1, 1), dateSerial(30, 1, 1));
    // Before 1899-12-30 the time is a fraction of the same sign as the day.
    const early = dateAdd("h", -18, dateSerial(1899, 12, 30));
    console.log(cDbl(early), early, day(early), hour(early), dateDiff("d", early, dateSerial(1899, 12, 30)));
    console.log(dateSerial(1899, 12, 29) + timeSerial(6, 0, 0));
    // Out of 100–9999: error 5.
    try { console.log(dateAdd("d", 1, dateSerial(9999, 12, 31))); } catch (e) { console.log(`error ${e.code}`); }
    try { console.log(dateAdd("yyyy", -2000, dateSerial(2026, 1, 1))); } catch (e) { console.log(`error ${e.code}`); }
}
"#;

/// `DateAdd` / `DateSerial` / `Date` values compute as VBA does.
#[test]
fn dates_compute_as_in_vba() {
    let files = [("main", DATES)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("dates", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "\
2026/02/28 2024/02/29 2026/02/28
2027/02/28 2025/02/28 2027/02/28
2027/01/01 2025/12/31 2027/01/02
2026/02/28 10:30:00
2027/01/31 2025/12/30 2025/12/01 2026/01/01 1930/01/01
-1.25 1899/12/29 6:00:00 29 6 1
18:00:00
error 5
error 5
",
        "{stderr}"
    );
}

/// Anchored controls (spec §14.11.16) follow the size of the form in the debug run, and
/// `UserForm.Resize` runs after they have moved.
#[test]
fn anchored_controls_follow_the_form() {
    let spec = include_str!("js/forms/frmAnchor.form.json");
    let code = include_str!("js/forms/frmAnchor.ras");
    let main = "export function main() {\n    new frmAnchor();\n}\n";
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: main.into(),
        },
        form_source(
            PathBuf::from("forms/frmAnchor.ras"),
            "frmAnchor",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-anchor", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", main);
    write("forms/frmAnchor.ras", code);
    write("forms/frmAnchor.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.main", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "\
start: ok=150,140 fra=200x100 in=100 fix=8 mid=80,116 fp=96/104
resize 300x180
resize 300x200
grown: ok=210,160 fra=260x120 in=160 fix=8 mid=110,126 fp=156/164
resize 240x200
resize 240x180
back: ok=150,140 fra=200x100 in=100 fix=8 mid=80,116 fp=96/104
",
        "{stderr}"
    );
}

/// The least and greatest size of a form (spec §14.11.17) hold in the debug run: a size outside
/// them is put back before the anchored controls move.
#[test]
fn form_sizes_keep_within_their_limits() {
    let spec = include_str!("js/forms/frmLimits.form.json");
    let code = include_str!("js/forms/frmLimits.ras");
    let main = "export function main() {\n    new frmLimits();\n}\n";
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: main.into(),
        },
        form_source(
            PathBuf::from("forms/frmLimits.ras"),
            "frmLimits",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-limits", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", main);
    write("forms/frmLimits.ras", code);
    write("forms/frmLimits.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.main", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "\
start: 240x180 ok=150,140
resize 200x180
narrow: 200x180 ok=110,140
resize 400x180
resize 400x150
wide: 400x150 ok=310,110
",
        "{stderr}"
    );
}

/// The keys and the mouse of a form's panel reach the form's code in the debug run (spec
/// §14.10.7): KeyDown / KeyPress / KeyUp of the control that has the focus (the form's own
/// without one), MouseDown / MouseUp; a keystroke whose KeyCode / KeyAscii is set to 0 leaves
/// the text as it was, and a KeyAscii changed types the new character.
#[test]
fn forms_hear_keys_and_the_mouse() {
    let spec = include_str!("js/forms/frmKeys.form.json");
    let code = include_str!("js/forms/frmKeys.ras");
    let main = "export function main() {\n    frmKeys.show();\n}\n";
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: main.into(),
        },
        form_source(
            PathBuf::from("forms/frmKeys.ras"),
            "frmKeys",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-keys", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", main);
    write("forms/frmKeys.ras", code);
    write("forms/frmKeys.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.main", Some(&fixture("mock_keys.js")));
    assert!(ok, "{stderr}");
    let expected = "\
draw  seq=undefined
KeyDown 49 0 false
KeyPress 49
KeyUp 49 text=1
KeyDown 88 0 false
KeyPress 120
draw 1X seq=2
KeyUp 88 text=1X
KeyDown 189 0 false
KeyPress 45
draw 1X seq=3
KeyUp 189 text=1X
KeyDown 46 0 false
draw 1X seq=4
KeyUp 46 text=1X
KeyDown 27 0 true
KeyPress 27
KeyUp 27 text=1X
form KeyDown 13
MouseDown 2 1 3.5,4
MouseUp 2 1 3.5,4
Click
";
    assert_eq!(stdout, expected, "{stderr}");
}

/// `rule(..., errorLabel: label)` (spec §14.11.12): the error moves to the label passed, the one
/// shown before is cleared, and calling `rule` again without a label keeps the last one.
#[test]
fn validators_show_errors_in_the_labels_passed() {
    let spec = include_str!("js/forms/frmLabels.form.json");
    let code = include_str!("js/forms/frmLabels.ras");
    let main = "export function main() {\n    new frmLabels().showModal();\n}\n";
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: main.into(),
        },
        form_source(
            PathBuf::from("forms/frmLabels.ras"),
            "frmLabels",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-labels", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", main);
    write("forms/frmLabels.ras", code);
    write("forms/frmLabels.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.main", Some(&fixture("mock_labels.js")));
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "\
txtAError \"必須\" visible=true
auto=[]false one=[必須]true
one=[]false two=[必須]true
two=[必須]true (kept)
",
        "{stderr}"
    );
}

const UPLOAD_MAIN: &str = "export function run() {\n    frmUpload.show();\n    console.log(frmUpload.pbUpload.value);\n}\n";

/// A progress bar of a form (spec §14.11.13) in the debug run: its labels are drawn as the form
/// is written into the workbook, and setting its properties moves them.
#[test]
fn progress_bars_move_their_labels() {
    let spec = include_str!("js/forms/frmUpload.form.json");
    let code = include_str!("js/forms/frmUpload.ras");
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: UPLOAD_MAIN.into(),
        },
        form_source(
            PathBuf::from("forms/frmUpload.ras"),
            "frmUpload",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    assert!(!out.files.is_empty(), "no output: {:?}", out.diagnostics);
    assert_eq!(out.entries, vec!["Main.run", "frmUpload.show"]);
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-upload", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", UPLOAD_MAIN);
    write("forms/frmUpload.ras", code);
    write("forms/frmUpload.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.run", Some(&fixture("mock_progress.js")));
    assert!(ok, "{stderr}");
    // After the form is closed, `frmUpload.pbUpload` loads it again (as VBA does): 56 as designed.
    let expected = "\
Upload progress 56 56%
show pbUpload_Track,pbUpload_Bar,pbUpload_Caption,pbUpload_Value,btnStart
  pbUpload_Track \"\" visible=true back=14145495 at 12,31.5 240x4.5
  pbUpload_Bar \"\" visible=true back=2147483661 at 12,31.5 134.25x4.5
  pbUpload_Caption \"Upload progress\" visible=true back=2147483663 at 12,12 204x16.5
  pbUpload_Value \"56%\" visible=true back=2147483663 at 216,12 36x16.5
> {\"t\":\"click\",\"control\":\"btnStart\"}
25% 0.25
  pbUpload_Caption \"Uploading\" visible=true back=2147483663 at 12,12 120x16.5
  pbUpload_Bar \"\" visible=true back=2147483661 at 12,31.5 120x4.5
  pbUpload_Value \"100%\" visible=false back=2147483663 at 132,12 0.75x16.5
  pbUpload_Track \"\" visible=true back=14145495 at 12,31.5 120x4.5
Upload progress 56 56%
56
";
    assert_eq!(stdout, expected, "{stderr}");
}

const OPEN_MAIN: &str = "export function run() {\n    console.log(new frmOpen().showModal());\n}\n";

/// A file picker of a form (spec §14.11.14) in the debug run: a pasted path loses its quotes when
/// the box is left, the button shows `Application.FileDialog` set up as designed (from the path
/// in the box) and puts the chosen paths in the box, and `@on("fpInput.Change")` hears it.
#[test]
fn file_pickers_browse_in_the_debug_run() {
    let spec = include_str!("js/forms/frmOpen.form.json");
    let code = include_str!("js/forms/frmOpen.ras");
    let mut context = Context::default();
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let sources = vec![
        SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: OPEN_MAIN.into(),
        },
        form_source(
            PathBuf::from("forms/frmOpen.ras"),
            "frmOpen",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    assert!(!out.files.is_empty(), "no output: {:?}", out.diagnostics);
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-open", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", OPEN_MAIN);
    write("forms/frmOpen.ras", code);
    write("forms/frmOpen.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.run", Some(&fixture("mock_picker.js")));
    assert!(ok, "{stderr}");
    // Pasted with quotes, then left: the quotes go (a second Change). The button opens the
    // dialog where the box points.
    let expected = "\
show fpInput_Text:TextBox,fpInput_Button:CommandButton,btnOK:CommandButton
  fpInput_Text \"\" at 12,12 216x18.75
> {\"t\":\"focus\",\"control\":\"fpInput_Text\"}
> {\"t\":\"input\",\"control\":\"fpInput_Text\",\"text\":\"\\\"C:\\\\My Docs\\\\a.xlsx\\\"\",\"seq\":1}
change 1: \"C:\\My Docs\\a.xlsx\"
> {\"t\":\"focus\",\"control\":\"btnOK\"}
change 1: C:\\My Docs\\a.xlsx
  fpInput_Text \"C:\\My Docs\\a.xlsx\" at 12,12 216x18.75
> {\"t\":\"click\",\"control\":\"fpInput_Button\"}
dialog 3 \"ブックを選択\" multi=true filters=Excel=*.xlsx; *.xlsm initial=C:\\My Docs\\a.xlsx
change 2: C:\\x.xlsx; C:\\y.xlsm
  fpInput_Button \"...\" at 228,12 24x18.75
  fpInput_Text \"C:\\x.xlsx; C:\\y.xlsm\" at 12,12 216x18.75
> {\"t\":\"click\",\"control\":\"btnOK\"}
hide 
C:\\x.xlsx | C:\\y.xlsm
";
    assert_eq!(stdout, expected, "{stderr}");
}

const DIALOG_MAIN: &str = r#"import { Dialog, choose, Progress } from "dialog";
import * as z from "validation";

export function run() {
    console.log(choose("変更を保存しますか？", ["変更を確定", "別名で確定", "キャンセル"], title: "保存", cancel: 2));

    const d = new Dialog("エクスポート", "出力の設定");
    const kind = d.select("形式", ["CSV", "TSV"]);
    const file = d.file("出力先", dialogType: 2).required("出力先を選んでください");
    const head = d.checkbox("見出しを出力する", true);
    const name = d.text("名前").rule(z.string().max(5));
    const eol = d.radio("改行", ["CRLF", "LF"]);
    const sheets = d.list("シート", ["A", "B", "C"], multi: true);
    d.onChange((f) => { file.enabled = head.checked; });
    console.log(d.show(), kind.text, kind.index, file.text, head.checked, name.text, eol.text, sheets.selected.join(","));
    // Shown again, the values are where they were left.
    console.log(d.show(), kind.text, name.text);

    const p = new Progress("集計中", max: 1000.0);
    let i = 0;
    while (i < 1000 && !p.cancelled) {
        i++;
        p.value = i;
        const t = timer();
        while (timer() - t < 0.02) {
            // working
        }
    }
    p.close();
    console.log("stopped", i < 1000, p.value == i);
}
"#;

/// The dialogs built in code (spec §14.11.15) in the debug run: the bundled form is filled with
/// the controls, the buttons and fields respond, the rules hold OK back, the values are kept
/// after the dialog closes, and a modeless progress bar hears its cancel button on DoEvents.
#[test]
fn dialogs_built_in_code_run_in_the_debug_run() {
    let (prog, out) = compile(&[("main", DIALOG_MAIN)]);
    assert!(prog.modules.iter().any(|m| m.vba_name == "RAS_Dialog"));
    // The bundled form is not one to start a debug run with.
    assert_eq!(out.entries, vec!["Main.run"]);
    if !has_node() {
        return;
    }
    let p = Project::new("dialogs", &[("main", DIALOG_MAIN)], &out);
    let (stdout, stderr, ok) = p.run("Main.run", Some(&fixture("mock_dialog.js")));
    assert!(ok, "{stdout}\n{stderr}");
    let expected = std::fs::read_to_string(fixture("dialog.expected.txt")).unwrap_or_default();
    if std::env::var_os("RAS_BLESS").is_some() {
        std::fs::write(fixture("dialog.expected.txt"), &stdout).unwrap();
        return;
    }
    assert_eq!(stdout, expected.replace("\r\n", "\n"), "{stderr}");
}

const SLEEP_MAIN: &str = r#"import { Progress } from "dialog";

export function run() {
    // A cancel button pressed while `sleep` waits: read before the bar draws itself again.
    const p = new Progress("待機中");
    sleep(30);
    console.log("slept");
    console.log("sleep", p.cancelled);
    p.close();

    // `waitUntil` hears it too, and stops waiting for it.
    const q = new Progress("待機中");
    console.log("waitUntil", waitUntil(() => q.cancelled, 5000));
    q.close();
    console.log("timeout", waitUntil(() => false, 30));
}
"#;

/// `sleep` / `waitUntil` in the debug run wait in short slices and call `DoEvents` between them,
/// as `RAS_Sleep` / `RAS_WaitUntil` do (spec §10.4.1): a modeless form responds meanwhile.
#[test]
fn sleep_lets_the_forms_shown_respond() {
    let (_, out) = compile(&[("main", SLEEP_MAIN)]);
    if !has_node() {
        return;
    }
    let p = Project::new("sleep", &[("main", SLEEP_MAIN)], &out);
    let (stdout, stderr, ok) = p.run("Main.run", Some(&fixture("mock_sleep.js")));
    assert!(ok, "{stdout}\n{stderr}");
    let expected = "\
show modal=false
> (DoEvents) click btnCancel
slept
sleep true
show modal=false
> (DoEvents) click btnCancel
waitUntil true
timeout false
";
    assert_eq!(stdout, expected, "{stderr}");
}

const VBA_ARRAYS: &str = r#"let shared: any;
let calls = 0;

class Holder {
    grid: any;
    fill(n: int) {
        redim(this.grid, 1, n, 1, 2);
        this.grid[1, 2] = "x";
        this.grid[1, 2] += "y";
    }
}

function make(n: int): any {
    let a: any;
    redim(a, 1, n);
    for (let i = 1; i <= n; i++) {
        a[i] = i * 10;
    }
    return a;
}

function total(v: any): int {
    let t = 0;
    for (const x of v) {
        t += x;
    }
    return t;
}

function grow(byref v: any) {
    redimPreserve(v, lBound(v), uBound(v) + 1);
    v[uBound(v)] = 99;
}

function poke(v: any) {
    v[1] = -1;
}

function next(): int {
    calls++;
    return 1;
}

function basics() {
    let a: any;
    const n = 3;
    redim(a, 1, n);
    a[1] = "a";
    console.log(typeName(a), lBound(a), uBound(a), a[2] == null, a[1], isArray(a));
    // Several dimensions; the subscripts of `+=` are evaluated once.
    redim(a, 1, n, 0, n - 1);
    a[1, 0] = 5;
    a[next(), 0] += 1;
    console.log(a[1, 0], lBound(a, 2), uBound(a, 2), calls);
    // An array is a value: a copy on assignment and for an `any` parameter; `byref` shares it.
    const b = a;
    b[1, 0] = 7;
    let m = make(3);
    poke(m);
    grow(m);
    console.log(a[1, 0], b[1, 0], total(m), uBound(m), m[1]);
    // `redimPreserve` keeps the elements in their order (the lower bound may change too).
    redim(shared, 0, 1);
    shared[0] = 1;
    redimPreserve(shared, -1, 2);
    console.log(lBound(shared), uBound(shared), shared[-1], shared[0] == null);
    // `for...of` visits every element, the first subscript fastest; only the last dimension is resized.
    let t: any;
    redim(t, 1, 2, 1, 2);
    t[1, 1] = "a"; t[2, 1] = "b"; t[1, 2] = "c"; t[2, 2] = "d";
    let s = "";
    for (const x of t) s += x;
    redimPreserve(t, 1, 2, 0, 3);
    console.log(s, t[1, 0] + t[2, 1], uBound(t, 2), t[2, 3] == null);
    const h = new Holder();
    h.fill(2);
    let k: any;
    redim(k, 1, 2, 1, 2, 1, 2);
    k[2, 2, 2] = 8;
    console.log(h.grid[1, 2], k[2, 2, 2], uBound(k, 3));
    // `erase`: still an array, without elements and bounds.
    erase(a);
    console.log(isArray(a), typeName(a));
}

function errors() {
    let a: any;
    let e: any;
    let five: any = 5;
    redim(a, 1, 3);
    let s = "";
    let r: any;
    try { r = a[0]; } catch (x) { s += `low ${x.code}|`; }
    try { r = a[1, 1]; } catch (x) { s += `dims ${x.code}|`; }
    try { a[4] = 1; } catch (x) { s += `high ${x.code}|`; }
    try { r = five[1]; } catch (x) { s += `scalar ${x.code}|`; }
    try { r = uBound(a, 2); } catch (x) { s += `ubound2 ${x.code}|`; }
    try { redimPreserve(e, 0, 1); } catch (x) { s += `preserveEmpty ${x.code}|`; }
    try { erase(e); } catch (x) { s += `eraseEmpty ${x.code}|`; }
    try { redim(a, 1, 0); } catch (x) { s += `empty ${x.code}|`; }
    redim(a, 1, 2, 1, 2);
    try { redimPreserve(a, 1, 3, 1, 2); } catch (x) { s += `first ${x.code}|`; }
    try { redimPreserve(a, 1, 2); } catch (x) { s += `count ${x.code}|`; }
    erase(a);
    try { r = uBound(a); } catch (x) { s += `erased ${x.code}|`; }
    try { for (const x of a) { r = x; } } catch (x) { s += `each ${x.code}`; }
    console.log(s);
    // `redim` replaces whatever the variable holds; the arrays of `array` / `split` are resized too.
    redim(five, 1, 2);
    let sp: any = split("a,b", ",");
    redimPreserve(sp, 0, 2);
    let ar: any = array(1, 2);
    redimPreserve(ar, 0, 2);
    console.log(typeName(five), sp[1], uBound(sp), ar[1], uBound(ar), ar[2] == null);
    // Several subscripts on a 2-D RAS array held in an `any` (0-based, as in the VBA build).
    const grid = new Array<int>(2, 3);
    grid[0][1] = 2;
    grid[1][2] = 6;
    const g: any = grid;
    g[1, 2] = 60;
    console.log(g[0, 1], g[1, 2], grid[1][2], lBound(g, 2), uBound(g), uBound(g, 2));
}

export function run() {
    basics();
    errors();
}
"#;

/// Arrays with their own bounds held in an `any` (spec §4.6). The expected output is what the
/// VBA build prints in Excel.
#[test]
fn vba_arrays_in_any_run_as_in_the_vba_build() {
    let files = [("Main", VBA_ARRAYS)];
    let (_prog, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("vbarrays", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout.lines().collect::<Vec<_>>(),
        vec![
            "Variant() 1 3 true a true",
            "6 0 2 1",
            "6 7 159 4 10",
            "-1 2 1 true",
            "abcd ad 3 true",
            "xy 8 2",
            "true Variant()",
            "low 9|dims 9|high 9|scalar 13|ubound2 9|preserveEmpty 13|eraseEmpty 13|empty 9|first 9|count 9|erased 9|each 92",
            "Variant() b 2 2 2 true",
            "2 60 6 0 1 2",
        ]
    );
}

const TYPED_BOUNDS: &str = r#"function sum(xs: int[]): int {
    let t = 0;
    for (const x of xs) t += x;
    return t;
}

function grow(byref xs: string[]) {
    redimPreserve(xs, lBound(xs), uBound(xs) + 1);
    xs[uBound(xs)] = "new";
}

export function run() {
    // VBA's `Dim a(1 To 3) As Long`: the elements are zeros, the subscripts 1..3.
    let a: int[] = [];
    redim(a, 1, 3);
    console.log(a[1], lBound(a), uBound(a), a.length);
    for (let i = 1; i <= 3; i++) a[i] = i * i;
    a[3] += 1;
    console.log(a[1], a[3], a[^1], sum(a));
    // An array is a value: the copy has the same bounds.
    const b = a;
    b[1] = 100;
    console.log(a[1], b[1], lBound(b));
    let s = "";
    try { a[0] = 1; } catch (e) { s += `low ${e.code}|`; }
    try { a[4] = 1; } catch (e) { s += `high ${e.code}|`; }
    console.log(s);
    redimPreserve(a, 1, 5);
    console.log(a[3], a[5], uBound(a));
    let names: string[] = [];
    redim(names, 0, 1);
    names[1] = "x";
    grow(names);
    console.log(names.length, names[0] == "", names[1], names[2]);
    const v: any = a;
    console.log(lBound(v), uBound(v), v[2]);
}
"#;

#[test]
fn typed_arrays_take_the_bounds_of_redim() {
    let files = [("Main", TYPED_BOUNDS)];
    let (_prog, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("typedbounds", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout.lines().collect::<Vec<_>>(),
        vec![
            "0 1 3 3",
            "1 10 10 15",
            "1 100 1",
            "low 9|high 9|",
            "10 0 5",
            "3 true x new",
            "1 5 4",
        ]
    );
}

const PROPS_COUNTER: &str = r#"let n = 0;
const labels = new Map<string, string>();

export get total(): int {
    return n;
}
export set total(v: int) {
    n = v;
}

export get label(key: string): string {
    return labels.has(key) ? labels.get(key) : "?";
}
export set label(key: string, v: string) {
    labels.set(key, v);
}
"#;

const PROPS_SHEET: &str = r#"let n = 0;
let tags: string[] = ["", ""];

export get count(): int {
    return n;
}
export set count(v: int) {
    n = v;
}

export get tag(i: int): string {
    return tags[i];
}
export set tag(i: int, v: string) {
    tags[i] = v;
}

export function bump(): int {
    this.count += 10;
    tag(0) = "b";
    return count;
}
"#;

const PROPS_MAIN: &str = r#"import { total } from "src/counter";

class Bag {
    private d = new Map<string, int>();
    private last = "";
    get item(key: string): int {
        return this.d.get(key);
    }
    set item(key: string, value: int) {
        this.last = key;
        this.d.set(key, value);
    }
    get recent(): string {
        return this.last;
    }
    static get twice(n: int): int {
        return n * 2;
    }
}

export function run() {
    // A module's accessors: its properties, here and from other modules.
    total = 3;
    total += 4;
    Counter.total++;
    Counter.label("a") = "x";
    Counter.label("a") += "y";
    console.log(total, Counter.total, Counter.label("a"), Counter.label("b"));
    // Accessors with parameters of a class.
    const b = new Bag();
    b.item("k") = 1;
    b.item("k") += 2;
    b.item("k")++;
    console.log(b.item("k"), Bag.twice(4), b.recent);
    // The same object, late-bound.
    const o: object = b;
    o.item("z") = 5;
    const a: any = b;
    a.item("z") += 1;
    console.log(o.item("z"), a.recent);
    // The accessors of a sheet's file.
    Sheet1.count = 2;
    Sheet1.count += 1;
    Sheet1.tag(1) = "s";
    console.log(Sheet1.count, Sheet1.tag(1), Sheet1.bump(), Sheet1.tag(0));
    // Properties with arguments of host objects: a cell range takes the value.
    const ws = Sheet1;
    ws.cells(1, 2) = "x";
    ws.range("A1") = 3;
    ws.range("A1") += 4;
    ws.range("A3").offset(1, 0) = "o";
    ws.range(5, 1, 5, 2) = 7;
    console.log(ws.range("B1").value, ws.range("A1").value, ws.range("A4").value, ws.range("B5").value);
    const d = new Scripting.Dictionary();
    d.item("a") = 1;
    d("b") = 2;
    d["c"] = 3;
    d.item("a") += 10;
    console.log(d.item("a"), d("b"), d["c"]);
    // The accessors of a form: each instance has its own.
    frmProps.count = 5;
    const f = new frmProps();
    f.count = 1;
    f.mark(0) = "f";
    console.log(f.pick(), f.mark(0), frmProps.count);
}
"#;

/// Accessors (spec §3.6) in the debug run: those of a module are the functions `$get_name` /
/// `$set_name`, a property with parameters of a class is a method and its setter `$set_name`,
/// and `obj.name(args) = v` of a host or late-bound object goes through `$rt.putIndexed`.
#[test]
fn accessors_are_properties_in_the_debug_run() {
    let spec = include_str!("js/forms/frmProps.form.json");
    let code = include_str!("js/forms/frmProps.ras");
    let mut context = Context::default();
    context.sheet_code_names = vec!["Sheet1".into()];
    context.forms = vec![FormDecl::from_form_json(spec).unwrap()];
    let src = |key: &str, text: &str| SourceInput {
        path: PathBuf::from(format!("src/{key}.ras")),
        rel_path: format!("src/{key}.ras"),
        key: key.into(),
        kind: ModuleKind::User,
        text: text.into(),
    };
    let sources = vec![
        src("main", PROPS_MAIN),
        src("counter", PROPS_COUNTER),
        object_source(
            PathBuf::from("objects/Sheet1.ras"),
            "Sheet1",
            PROPS_SHEET.to_string(),
        ),
        form_source(
            PathBuf::from("forms/frmProps.ras"),
            "frmProps",
            code.to_string(),
        ),
    ];
    let prog = analyze(sources, Config::default(), context);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "unexpected errors: {errors:#?}");
    let out = build_js(&prog, "../../");
    assert!(!out.files.is_empty(), "no output: {:?}", out.diagnostics);
    // The accessors are no entry points.
    assert_eq!(
        out.entries,
        vec!["Main.run", "Sheet1.bump", "frmProps.show"]
    );
    let js = |name: &str| -> &str {
        &out.files
            .iter()
            .find(|f| f.rel_path == name)
            .unwrap_or_else(|| panic!("{name}"))
            .text
    };
    let counter = js("counter.js");
    for want in [
        "exports.$get_total = $get_total;",
        "function $set_total(v) {",
        "function $set_label(key, v) {",
    ] {
        assert!(counter.contains(want), "{want}\n{counter}");
    }
    let main = js("main.js");
    for want in [
        "$m_counter.$set_total(3)",
        "$m_counter.$set_label(\"a\", ($m_counter.$get_label(\"a\") + \"y\"))",
        "    item(key) {",
        "    $set_item(key, value) {",
        "    get recent() {",
        "    static twice(n) {",
        "b.$set_item(\"k\", 1)",
        "$rt.putIndexed(o, \"item\", [\"z\"], 5)",
        "$rt.put($rt.call(ws, \"Cells\", [1, 2]), \"Value\", \"x\")",
        "$rt.putIndexed(d, \"Item\", [\"a\"], 1)",
        "$rt.setItem(d, [\"b\"], 2)",
        "f.$set_mark(0, \"f\")",
    ] {
        assert!(main.contains(want), "{want}\n{main}");
    }
    let form = js("@forms/frmProps.js");
    for want in [
        "members: { \"$get_count\": $get_count, \"$set_count\": $set_count,",
        "$rt.putIndexed($rt.get($me, \"lstItems\"), \"Selected\", [0], true)",
        "$rt.putIndexed($rt.get($me, \"lstItems\"), \"List\", [2, 1], \"9\")",
    ] {
        assert!(form.contains(want), "{want}\n{form}");
    }
    if !has_node() {
        return;
    }
    let root = std::env::temp_dir().join(format!("ras-js-{}-props", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    let write = |rel: &str, text: &str| {
        let p = root.join(rel);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    };
    write("src/main.ras", PROPS_MAIN);
    write("src/counter.ras", PROPS_COUNTER);
    write("objects/Sheet1.ras", PROPS_SHEET);
    write("forms/frmProps.ras", code);
    write("forms/frmProps.form.json", spec);
    for f in &out.files {
        write(&format!("build/debug/{}", f.rel_path), &f.text);
    }
    let p = Project(root);
    let (stdout, stderr, ok) = p.run("Main.run", Some(&fixture("mock_props.js")));
    assert!(ok, "{stdout}\n{stderr}");
    let expected = "\
8 8 xy ?
4 8 k
6 z
3 s 13 b
x 7 o 7
11 2 3
3 mc9 f 5
";
    assert_eq!(stdout, expected, "{stderr}");
}

const FORMATS_MAIN: &str = r#"import * as fs from "fs";
import * as csv from "csv";
import * as json from "json";
import * as xml from "xml";

export function run() {
    // Text files in an encoding given (spec §15.4.4).
    fs.writeText("sjis.txt", "売上\r\nｶﾅ", "shift_jis");
    fs.writeText("bom.txt", "a", "utf8bom");
    fs.writeText("bom.txt", "い", "utf8bom", append: true);
    fs.writeText("plain.txt", "う\n");
    fs.writeText("euc.txt", "日本", "euc-jp");
    fs.writeLines("lines.txt", ["x", "y"], "utf16le");
    console.log("fs", fs.detectEncoding("sjis.txt"), fs.detectEncoding("bom.txt"), fs.detectEncoding("plain.txt"), fs.detectEncoding("lines.txt"),
        fs.readText("sjis.txt").replaceAll("\r\n", "/"), fs.readText("bom.txt"), fs.readText("euc.txt", "EUC-JP"), fs.readLines("lines.txt").join("+"),
        fs.encodingName("Shift_JIS"), fs.encodingName("UTF-8"));
    try {
        fs.readText("missing.txt");
    } catch (e) {
        console.log("missing", e.code);
    }
    // CSV (spec §15.4.5).
    const rows = csv.parse("名前,数量,日付\r\n\"a,\"\"b\"\"\",1,2026/4/1\n\nc,\"1,234\",x\n\"two\nlines\",007,TRUE", cast: true);
    console.log("csv", rows.rows, rows.cols, rows[1][0], typeName(rows[1][1]), typeName(rows[1][2]), rows[2][1], rows[3][0].replaceAll("\n", "|"), rows[3][1], rows[3][2]);
    csv.write("out.csv", rows, "shift_jis");
    const back = csv.read("out.csv");
    console.log("csv-back", back[1][0], back[1][2], back[3][2], csv.stringify(csv.parse("p\tq\n", delimiter: "\t"), delimiter: ";").replaceAll("\r\n", "/"));
    // JSON (spec §15.4.6).
    const v = json.parse("{\"name\": \"山田\", \"n\": 3, \"x\": 1.5, \"ok\": true, \"none\": null, \"items\": [1, \"a\\u3042\", {\"k\": []}, [2, [3]]]}");
    const m = v as Map<string, any>;
    console.log("json", json.isMap(v), m.get("name"), m.get("n") + 1, json.get(v, "items[1]"), json.get(v, "items.3.1.0"), json.get(v, "no.where") == null);
    console.log(json.stringify(v));
    const table = new Array<any>(2, 2);
    table[0][0] = "a";
    table[0][1] = 1;
    table[1][0] = dateSerial(2026, 4, 1);
    table[1][1] = dateSerial(2026, 4, 1) + timeSerial(9, 30, 0);
    console.log(json.stringify(table));
    // Out of the range or of the shape: `null` / a clear error instead of errors 6 and 9.
    let cube: any;
    redim(cube, 0, 1, 0, 1, 0, 1);
    let cubeError = "";
    try {
        json.stringify(cube);
    } catch (e) {
        cubeError = e.description;
    }
    console.log("json-get", json.get(table, "[1][0]"), json.get(table, "1.1") == table[1][1], json.get(table, "[2][0]") == null,
        json.get(v, "items[999999999999]") == null, json.get(cube, "[0][0][0]") == null, cubeError);
    console.log(json.stringify(json.parse("{\"a\":[1,{\"b\":2}]}"), 2).replaceAll("\n", "/"));
    json.write("out.json", v);
    console.log("json-back", json.stringify(json.read("out.json")) == json.stringify(v));
    try {
        json.parse("{\"a\": 1,\n \"b\" 2}");
    } catch (e) {
        console.log(e.description);
    }
    // XML (spec §15.4.7).
    const root = xml.parse("<?xml version=\"1.0\"?>\n<!DOCTYPE r>\n<r xmlns:ns=\"urn:x\" v='1'>\n  <item id=\"1\"><name>a &amp; b</name><memo><![CDATA[<b>]]></memo></item>\n  <ns:item id=\"2\"><name>x<i>y</i>&#x3042;</name></ns:item>\n  <!-- c -->\n</r>");
    console.log("xml", root.name, root.attr("v"), root.attr("none", "-"), root.elements("item").length, root.descendants("name").length, root.childCount,
        root.element("item/name").text, root.elements("item")[1].childText("name"), root.childText("item/memo"), root.element("none") == null);
    console.log(xml.stringify(root).replaceAll("\n", "/"));
    const doc = xml.element("data");
    doc.addElement("item", "1 < 2").setAttr("q", "\"x\"");
    doc.addComment("note").addElement("empty");
    xml.write("out.xml", doc, encoding: "shift_jis");
    console.log(fs.readText("out.xml", "sjis").replaceAll("\r\n", "/").replaceAll("\n", "/"));
    fs.writeText("decl.xml", "<?xml version=\"1.0\" encoding=\"Shift_JIS\"?><a>ｶﾅ</a>", "shift_jis");
    console.log("xml-back", xml.read("out.xml").element("item").attr("q"), xml.read("decl.xml").text, doc.remove(doc.element("item")), doc.childCount);
    console.log("xml-ref", xml.parse("<a>&#9999999999;|&#x110000;|&#x10FFFF;</a>").text.length);
    try {
        xml.parse("<a>\n<b></a>");
    } catch (e) {
        console.log(e.description);
    }
}
"#;

#[test]
fn text_files_csv_json_and_xml_run_in_the_debug_run() {
    let files = [("main", FORMATS_MAIN)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("formats", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stdout}\n{stderr}");
    let expected = "\
fs cp932 utf8bom utf8 utf16le 売上/ｶﾅ aい 日本 x+y cp932 utf8
missing 53
csv 4 3 a,\"b\" Long Date 1234 two|lines 007 true
csv-back a,\"b\" 2026/04/01 TRUE p;q/
json true 山田 4 aあ 3 true
{\"name\":\"山田\",\"n\":3,\"x\":1.5,\"ok\":true,\"none\":null,\"items\":[1,\"aあ\",{\"k\":[]},[2,[3]]]}
[[\"a\",1],[\"2026-04-01\",\"2026-04-01T09:30:00\"]]
json-get 2026/04/01 true true true true 3 次元以上の配列は JSON にできません。配列の配列か 2 次元の配列にしてください
{/  \"a\": [/    1,/    {/      \"b\": 2/    }/  ]/}
json-back true
JSON の構文が正しくありません: キーの後ろに : がありません（2 行 6 列、「2}」）
xml r 1 - 2 2 3 a & b xyあ <b> true
<r xmlns:ns=\"urn:x\" v=\"1\">/  <item id=\"1\">/    <name>a &amp; b</name>/    <memo><![CDATA[<b>]]></memo>/  </item>/  <ns:item id=\"2\">/    <name>x<i>y</i>あ</name>/  </ns:item>/  <!-- c -->/</r>
<?xml version=\"1.0\" encoding=\"Shift_JIS\"?>/<data>/  <item q=\"&quot;x&quot;\">1 &lt; 2</item>/  <!--note-->/  <empty/>/</data>/
xml-back \"x\" ｶﾅ true 2
xml-ref 27
XML の構文が正しくありません: </a> は <b> の終わりのタグではありません（2 行 7 列）
";
    assert_eq!(stdout, expected, "{stderr}");
    let bytes = |name: &str| std::fs::read(p.0.join(name)).unwrap();
    assert_eq!(bytes("sjis.txt"), b"\x94\x84\x8f\xe3\r\n\xb6\xc5");
    assert_eq!(bytes("bom.txt"), "\u{feff}aい".as_bytes());
    assert_eq!(bytes("plain.txt"), "う\n".as_bytes());
    assert_eq!(
        bytes("lines.txt"),
        b"\xff\xfex\x00\r\x00\n\x00y\x00\r\x00\n\x00"
    );
    assert!(bytes("out.csv").starts_with(b"\x96\xbc\x91\x4f,"));
}

/// The debug run gives what VBA gives (checked in Excel with the adversarial tests).
#[test]
fn debug_run_matches_vba_on_edge_cases() {
    let src = r#"class Box {
    public id: int;
    constructor(id: int) { this.id = id; }
}
function tryIt(f: () => string): string {
    try {
        return f();
    } catch (e) {
        return `error ${e.code}`;
    }
}
export function run(): void {
    const minVal: int = -2147483647 - 1;
    debug.print(tryIt(() => `${-minVal}`));
    debug.print(1e308 % 1e-10 > 0.0, 7.5 % 2.0, -7.5 % 2.0);
    const xs: int[] = [3, 1, 2];
    xs.sort((a, b) => -1);
    debug.print(xs.join(","));
    const keys: int[] = [2, 1, 1, 2, 1];
    const seq: int[] = [0, 1, 2, 3, 4];
    seq.sort((a, b) => keys[a] - keys[b]);
    debug.print(seq.join(","));
    const mixed: any[] = [null, 0, "", false, dbNull];
    debug.print(mixed.indexOf(0), mixed.indexOf(""), mixed.indexOf(false), [10, 20, 10, 30].indexOf(10, -2));
    const boxes: any[] = [new Box(1), 42];
    boxes.reverse();
    debug.print(`${boxes[0]}`);
    debug.print(tryIt(() => chrW(0x1F600)));
    debug.print(tryIt(() => `${round(1.5, 23)}`));
    debug.print(tryIt(() => `${cDbl("1e309")}`), isNumeric("1e309"));
    const u: int[] | int = [1, 2];
    debug.print(u == u);
}
"#;
    let files = [("main", src)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("vba-edges", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "error 6\ntrue 1.5 -1.5\n2,1,3\n1,2,4,0,3\n1 2 3 2\n42\nerror 5\nerror 5\nerror 6 false\nfalse\n"
    );
}

/// `==` / `!=` with `dbNull` as VBA does it (checked in Excel): false as a condition, error 94 as a value.
#[test]
fn comparing_with_db_null_follows_vba() {
    let src = r#"function stored(a: any, b: any): string {
    try { const r = a == b; return `${r}`; } catch (e) { return `error ${e.code}`; }
}
function anded(a: any, b: any): string {
    try { const c = true; const r = c && a == b; return `${r}`; } catch (e) { return `error ${e.code}`; }
}
export function run(): void {
    let out = "";
    const a: any = 1;
    const b: any = dbNull;
    if (a == b) out += "eq|"; else out += "not eq|";
    if (a != b) out += "ne|"; else out += "not ne|";
    if (!(a == b)) out += "!eq|"; else out += "not !eq|";
    out += (a == b ? "t" : "f") + "|";
    out += stored(a, b) + "|" + anded(a, b) + "|";
    const x: any = 2;
    out += stored(a, x) + "|" + (a != x ? "ne" : "eq");
    debug.print(out);
}
"#;
    let files = [("main", src)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("db-null", &files, &out);
    let (stdout, stderr, ok) = p.run("Main.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "not eq|not ne|not !eq|f|error 94|error 94|false|ne\n"
    );
}

#[test]
fn a_field_typed_by_its_initializer_is_known_in_a_method_checked_from_another_module() {
    // `c`'s initializer is checked first and checks `size`, which infers its return type, before
    // the class fields of `b`: the field's type comes from its initializer on first use.
    let a = "export class Item {\n    n: int = 1;\n    check(k: int) {\n        debug.print(k);\n    }\n}\n";
    let b = "import { Item } from \"src/a\";\nexport class Rule {\n    private usageItem = new Item();\n    size() {\n        this.usageItem.check(2);\n        return this.usageItem.n;\n    }\n}\n";
    let c = "import { Rule } from \"src/b\";\nexport let s = new Rule().size();\n";
    let files = [("a", a), ("b", b), ("c", c)];
    let (_, out) = compile(&files);
    let js = &out
        .files
        .iter()
        .find(|f| f.rel_path == "b.js")
        .unwrap()
        .text;
    assert!(js.contains("this.usageItem.check(2);"), "{js}");
    assert!(js.contains("return this.usageItem.n;"), "{js}");
}

#[test]
fn a_conditional_into_any_keeps_each_branch_as_it_is() {
    // As the VBA build stores each branch into the Variant: the number is not made a string.
    let src = "export function pick(flag: boolean, n: int): any {\n    const v: any = flag ? \"text\" : n;\n    return v;\n}\n";
    let files = [("m", src)];
    let (_, out) = compile(&files);
    let js = &out
        .files
        .iter()
        .find(|f| f.rel_path == "m.js")
        .unwrap()
        .text;
    assert!(!js.contains("cstr(n)"), "{js}");
}

#[test]
fn instanceof_through_an_alias() {
    let src = r#"
class Circle { r: double = 1; }
class Square { s: double = 2; }
type C = Circle;
export function f(x: Circle | Square): boolean {
    return x instanceof C;
}
"#;
    let (_, out) = compile(&[("main", src)]);
    let js = &out
        .files
        .iter()
        .find(|f| f.rel_path == "main.js")
        .unwrap()
        .text;
    assert!(js.contains("(x instanceof Circle)"), "{js}");
}

/// A late-bound member (of an `any`) reaches the members of the object and of its class, not
/// what JavaScript gives every object: `constructor` would reach `Function` (RAS on web runs
/// programs of workbooks from others).
#[test]
fn late_bound_members_do_not_reach_javascript_itself() {
    let a = "class Greeter {\n    name = \"x\";\n    greet(): string {\n        return \"hi \" + this.name;\n    }\n}\nexport function run() {\n    const g: any = new Greeter();\n    console.log(g.GREET(), g.Name);\n    for (const name of [\"constructor\", \"__proto__\", \"toString\", \"hasOwnProperty\"]) {\n        try {\n            const v: any = callByName(g, name, VBA.VbCallType.VbGet);\n            console.log(\"reached \" + name);\n        } catch (e) {\n            console.log(name + \" \" + e.code);\n        }\n    }\n    try {\n        const c: any = g.constructor;\n        console.log(\"reached\");\n    } catch (e) {\n        console.log(\"constructor \" + e.code);\n    }\n}\n";
    let files = [("a", a)];
    let (_, out) = compile(&files);
    if !has_node() {
        return;
    }
    let p = Project::new("hidden_members", &files, &out);
    let (stdout, stderr, ok) = p.run("A.run", None);
    assert!(ok, "{stderr}");
    assert_eq!(
        stdout,
        "hi x x\nconstructor 438\n__proto__ 438\ntoString 438\nhasOwnProperty 438\nconstructor 438\n"
    );
}
