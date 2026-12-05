//! Completion of decorators after `@` and of the events of `@on("…")` / `x.on("…")`
//! (spec §16.2.1).

#![allow(clippy::field_reassign_with_default)]

use std::path::PathBuf;

use ras_compiler::query::{completions, Completion};
use ras_compiler::{
    analyze, form_source, object_source, Config, Context, FormControl, FormDecl, ModuleKind,
    SourceInput,
};

fn control(name: &str, ty: &str) -> FormControl {
    FormControl {
        name: name.into(),
        control_type: ty.into(),
    }
}

fn context() -> Context {
    let mut context = Context::default();
    context.sheet_code_names = vec!["Sheet1".into()];
    context.sheet_controls_known = true;
    context.sheet_controls = vec![FormDecl {
        name: "Sheet1".into(),
        controls: vec![control("CommandButton1", "CommandButton")],
        resizable: false,
    }];
    context.forms = vec![FormDecl {
        name: "frmInput".into(),
        controls: vec![
            control("txtName", "TextBox"),
            control("btnOK", "CommandButton"),
        ],
        resizable: false,
    }];
    context
}

/// The completion at `|` of `text` in the file `path` (`src/<key>.ras`, `objects/<name>.ras`
/// or `forms/<name>.ras`).
fn complete(path: &str, text: &str) -> (Vec<Completion>, usize) {
    let offset = text.find('|').unwrap();
    let text = text.replace('|', "");
    let source = if let Some(name) = path
        .strip_prefix("objects/")
        .and_then(|p| p.strip_suffix(".ras"))
    {
        object_source(PathBuf::from(path), name, text)
    } else if let Some(name) = path
        .strip_prefix("forms/")
        .and_then(|p| p.strip_suffix(".ras"))
    {
        form_source(PathBuf::from(path), name, text)
    } else {
        let key = path
            .strip_prefix("src/")
            .and_then(|p| p.strip_suffix(".ras"))
            .unwrap();
        SourceInput {
            path: PathBuf::from(path),
            rel_path: path.to_string(),
            key: key.to_string(),
            kind: ModuleKind::User,
            text,
        }
    };
    let prog = analyze(vec![source], Config::default(), context());
    let m = prog
        .modules
        .iter()
        .position(|md| md.rel_path == path)
        .unwrap();
    (completions(&prog, m, offset as u32), offset)
}

fn labels(path: &str, text: &str) -> Vec<String> {
    complete(path, text)
        .0
        .into_iter()
        .map(|c| c.label)
        .collect()
}

fn has(list: &[String], want: &[&str]) {
    for w in want {
        assert!(list.iter().any(|l| l == w), "{w} missing: {list:?}");
    }
}

fn lacks(list: &[String], unwanted: &[&str]) {
    for w in unwanted {
        assert!(!list.iter().any(|l| l == w), "{w} offered: {list:?}");
    }
}

#[test]
fn decorators_of_a_function() {
    let l = labels("src/main.ras", "@|\nexport function run() {\n}\n");
    has(
        &l,
        &["fast", "macro", "on", "init", "udf", "silent", "onError"],
    );
    lacks(&l, &["bulk", "predeclared", "alias", "run", "let"]);
    // While typing the name, and after another decorator.
    let l = labels("src/main.ras", "@fast\n@si|\nexport function run() {\n}\n");
    has(&l, &["silent"]);
    // `@on` puts the cursor in the quotes.
    let (items, _) = complete("src/main.ras", "@|\nfunction run() {\n}\n");
    let on = items.iter().find(|c| c.label == "on").unwrap();
    assert_eq!(on.insert.as_deref(), Some("on(\"$0\")"));
    assert!(on.snippet);
}

#[test]
fn decorators_of_a_loop_a_class_and_a_declare() {
    let l = labels(
        "src/main.ras",
        "export function run() {\n    @|\n    for (let i = 0; i < 3; i++) {\n    }\n}\n",
    );
    has(&l, &["bulk", "nobulk", "doevents", "nodoevents"]);
    lacks(&l, &["fast", "macro", "on"]);
    let l = labels(
        "src/main.ras",
        "@|\nexport class Point {\n    x: int = 0;\n}\n",
    );
    has(&l, &["predeclared"]);
    lacks(&l, &["fast", "bulk"]);
    let l = labels(
        "src/main.ras",
        "declare module \"user32\" {\n    @|\n    function GetWindowTextW(h: ptr): int;\n}\n",
    );
    has(&l, &["alias", "fallback"]);
    lacks(&l, &["fast"]);
}

#[test]
fn no_decorators_in_comments_or_strings() {
    assert!(labels("src/main.ras", "/**\n * @|\n */\nfunction run() {\n}\n").is_empty());
    assert!(labels("src/main.ras", "/** @| */\nfunction run() {\n}\n").is_empty());
    assert!(labels("src/main.ras", "// @|\nfunction run() {\n}\n").is_empty());
    assert!(labels(
        "src/main.ras",
        "function run() {\n    msgBox(\"a@|\");\n}\n"
    )
    .is_empty());
}

#[test]
fn events_of_a_sheet() {
    let (items, offset) = complete(
        "objects/Sheet1.ras",
        "@on(\"Worksheet.Ch|\")\nfunction changed(target: Range) {\n}\n",
    );
    let l: Vec<String> = items.iter().map(|c| c.label.clone()).collect();
    has(
        &l,
        &[
            "Worksheet.Change",
            "Worksheet.SelectionChange",
            "CommandButton1.Click",
        ],
    );
    lacks(&l, &["Workbook.Open"]);
    // The item replaces what is written in the quotes.
    let change = items
        .iter()
        .find(|c| c.label == "Worksheet.Change")
        .unwrap();
    let range = change.range.unwrap();
    assert_eq!(
        u32::from(range.start()) as usize,
        offset - "Worksheet.Ch".len()
    );
    assert_eq!(u32::from(range.end()) as usize, offset);
    assert_eq!(change.detail, "(Target: Range)");
}

#[test]
fn events_of_the_workbook_and_of_a_form() {
    let l = labels(
        "objects/ThisWorkbook.ras",
        "@on(\"|\")\nfunction opened() {\n}\n",
    );
    has(
        &l,
        &[
            "Workbook.Open",
            "Workbook.BeforeClose",
            "Workbook.SheetChange",
        ],
    );
    lacks(&l, &["Worksheet.Change"]);
    let l = labels("forms/frmInput.ras", "@on(\"|\")\nfunction ok() {\n}\n");
    has(
        &l,
        &[
            "UserForm.Initialize",
            "UserForm.QueryClose",
            "btnOK.Click",
            "txtName.Change",
            "txtName.Exit",
        ],
    );
}

#[test]
fn events_of_a_field() {
    let l = labels(
        "src/main.ras",
        "export class Watcher {\n    app: Excel.Application = application;\n    @on(\"|\")\n    opened(wb: Workbook) {\n    }\n}\n",
    );
    has(&l, &["app.WorkbookOpen", "app.SheetChange"]);
}

#[test]
fn events_of_on() {
    let l = labels(
        "forms/frmInput.ras",
        "@on(\"UserForm.Initialize\")\nfunction init() {\n    this.btnOK.on(\"|\", () => {});\n}\n",
    );
    has(&l, &["Click"]);
    let l = labels(
        "src/main.ras",
        "export function run() {\n    application.on(\"Sheet|\", (sh, target) => {});\n}\n",
    );
    has(&l, &["SheetChange", "SheetActivate"]);
    lacks(&l, &["run", "msgBox"]);
    // While the string is not closed yet, and on the members of a collection.
    let l = labels(
        "forms/frmInput.ras",
        "@on(\"UserForm.Initialize\")\nfunction init() {\n    this.txtName.on(\"Ch|\n}\n",
    );
    has(&l, &["Change"]);
    let l = labels(
        "forms/frmInput.ras",
        "@on(\"UserForm.Initialize\")\nfunction init() {\n    this.controls.on(\"|\", (c) => {});\n}\n",
    );
    has(&l, &["Click", "Change"]);
    let l = labels(
        "objects/ThisWorkbook.ras",
        "@on(\"Workbook.|\nfunction opened() {\n}\n",
    );
    has(&l, &["Workbook.Open"]);
    // A string that is not an event: nothing.
    assert!(labels(
        "src/main.ras",
        "export function run() {\n    msgBox(\"|\");\n}\n"
    )
    .is_empty());
}

/// The members and functions the compiler has built in are offered as the checker takes them
/// (the tables of `intrinsics.rs`, which both read).
#[test]
fn built_in_members_and_functions_are_offered() {
    let of = |text: &str| labels("src/main.ras", text);
    has(
        &of("export function f(s: string) {\n    s.|\n}\n"),
        &["trim", "trimLeft", "trimRight", "padLeft", "padRight"],
    );
    // An array of two dimensions: its own members, and a row at a time.
    let grid = of("export function f(g: int[][]) {\n    g.|\n}\n");
    has(
        &grid,
        &["rows", "cols", "transpose", "push", "map", "filter"],
    );
    assert!(!grid.iter().any(|l| l == "join"), "{grid:?}");
    let list = of("export function f(a: int[]) {\n    a.|\n}\n");
    has(&list, &["length", "pop", "join"]);
    assert!(!list.iter().any(|l| l == "rows"), "{list:?}");
    has(
        &of("export function f(n: double) {\n    n.|\n}\n"),
        &["toString", "toFixed"],
    );
    has(
        &of("export function f() {\n    console.|\n}\n"),
        &["log", "warn", "error", "time", "timeEnd"],
    );
    has(
        &of("export function f() {\n    |\n}\n"),
        &[
            "parseInt",
            "letValue",
            "dynamicArray",
            "isAllocated",
            "redim",
        ],
    );
}
