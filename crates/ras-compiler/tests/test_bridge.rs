//! `RAS_TestBridge`: the module through which `ras test --excel` calls the project's functions
//! as VBA (spec §14.12.7).

#![allow(clippy::field_reassign_with_default)]

use ras_compiler::{
    compile_str_in, testbridge, BuildOptions, BuildOutput, Config, Context, Program,
};

fn compile(files: &[(&str, &str)], test_bridge: bool) -> (Program, BuildOutput) {
    let mut context = Context::default();
    context.sheet_code_names = vec!["Sheet1".into()];
    compile_str_in(
        files,
        Config::default(),
        context,
        &BuildOptions {
            test_bridge,
            ..Default::default()
        },
    )
}

fn code(out: &BuildOutput, module: &str) -> Option<String> {
    out.files
        .iter()
        .find(|f| f.name == module)
        .map(|f| f.code.replace("\r\n", "\n"))
}

const CHECKS: &str = r#"
export enum Level { Low, High }

export function count(path: string, grade: Level = Level.Low): int {
    return path.length + grade;
}

export function sheetOf(cell: Excel.Range): Excel.Worksheet {
    return cell.worksheet;
}

export function describe(v: any): string {
    return typeName(v);
}

export function same(v: any): any {
    return v;
}

export function clear(sheet: Excel.Worksheet): void {
    sheet.cells.clearContents();
}

export function words(s: string): string[] {
    return s.split(" ");
}

export function first(items: string[]): string {
    return items[0];
}

export function bump(byref n: int): void {
    n = n + 1;
}

function hidden(): int {
    return 1;
}

export class Box {
    size: int = 0;
}

export function boxOf(n: int): Box {
    const b = new Box();
    b.size = n + hidden();
    return b;
}
"#;

#[test]
fn the_bridge_calls_the_functions_whose_values_pass_through_application_run() {
    let (prog, out) = compile(&[("Checks", CHECKS)], true);
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .chain(out.diagnostics.iter())
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "{errors:?}");
    let bridge = code(&out, testbridge::MODULE_NAME).expect("no bridge");
    // Numbers, strings, enums, `any` and Excel's objects; optional parameters by count.
    assert!(bridge.contains("Public Function RASTB_1(ByVal n As Long, Optional ByVal a1 As Variant, Optional ByVal a2 As Variant) As Variant"), "{bridge}");
    assert!(bridge.contains("    Case 1\n        r(1) = Checks.count(a1)\n    Case 2\n        r(1) = Checks.count(a1, a2)\n"), "{bridge}");
    assert!(bridge.contains("Set r(1) = Checks.sheetOf(a1)"), "{bridge}");
    assert!(bridge.contains("r(1) = Checks.describe(a1)"), "{bridge}");
    assert!(
        bridge.contains("RAS_Assign r(1), Checks.same(a1)"),
        "{bridge}"
    );
    assert!(bridge.contains("Call Checks.clear(a1)"), "{bridge}");
    // Arrays, `byref`, RAS classes and what is not exported stay JavaScript.
    for name in ["words", "first", "bump", "boxOf", "hidden"] {
        assert!(
            !bridge.contains(&format!("Checks.{name}(")),
            "{name}: {bridge}"
        );
    }
    // What the bridge needs of the run time is there, though nothing else uses it.
    let runtime = code(&out, "RAS_Runtime").expect("no runtime");
    for proc in [
        "Function RAS_Enter(",
        "Sub RAS_Leave(",
        "Sub RAS_ErrCapture(",
        "Function RAS_CaughtError(",
        "Sub RAS_Assign(",
    ] {
        assert!(runtime.contains(proc), "{proc}");
    }
    assert!(code(&out, "RAS_Error").is_some());

    let calls = testbridge::calls(&prog, &out.files).expect("no calls");
    let functions = calls["functions"].as_array().unwrap();
    let names: Vec<&str> = functions
        .iter()
        .map(|f| f["name"].as_str().unwrap())
        .collect();
    assert_eq!(names, ["count", "sheetOf", "describe", "same", "clear"]);
    assert_eq!(functions[0]["macro"], "RASTB_1");
    assert_eq!(functions[0]["module"], "./Checks.js");
    assert_eq!(
        (functions[0]["min"].as_u64(), functions[0]["max"].as_u64()),
        (Some(1), Some(2))
    );
    assert_eq!(calls["modules"], serde_json::json!(["./Checks.js"]));
}

#[test]
fn the_bridge_is_only_in_the_build_for_the_tests() {
    let (_, out) = compile(&[("Checks", CHECKS)], false);
    assert!(code(&out, testbridge::MODULE_NAME).is_none());
    // Nothing to call: no bridge.
    let (prog, out) = compile(
        &[(
            "Words",
            "export function words(s: string): string[] {\n    return s.split(\" \");\n}\n",
        )],
        true,
    );
    assert!(code(&out, testbridge::MODULE_NAME).is_none());
    assert!(testbridge::calls(&prog, &out.files).is_none());
}

/// Runs `bridgeTestCalls` of the run time on a test file of JavaScript written next to the
/// project's build: why it does not bridge (`null` when it does), and whether `count` was replaced.
fn decide(name: &str, test_js: &str, helper_js: Option<&str>) -> String {
    let (prog, out) = compile(&[("Checks", CHECKS)], true);
    let calls = testbridge::calls(&prog, &out.files).expect("no calls");
    let js = ras_compiler::build_js(&prog, "../../");
    let dir = std::env::temp_dir().join(format!("ras-bridge-{}-{name}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    for f in &js.files {
        let p = dir.join(&f.rel_path);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, &f.text).unwrap();
    }
    let tests = dir.join("@test").join("test");
    std::fs::create_dir_all(&tests).unwrap();
    std::fs::write(tests.join("x.test.js"), test_js).unwrap();
    if let Some(h) = helper_js {
        std::fs::write(tests.join("helper.js"), h).unwrap();
    }
    std::fs::write(dir.join("bridge.json"), calls.to_string()).unwrap();
    let script = "const rt = require('./ras-runtime.js');\nconst before = require('./Checks.js').count;\nconst why = rt.bridgeTestCalls(require('./bridge.json'), './@test/test/x.test.js');\nconsole.log(`${why} ${require('./Checks.js').count !== before}`);\n";
    std::fs::write(dir.join("decide.js"), script).unwrap();
    let o = std::process::Command::new("node")
        .arg("decide.js")
        .current_dir(&dir)
        .output()
        .expect("node");
    let _ = std::fs::remove_dir_all(&dir);
    assert!(o.status.success(), "{}", String::from_utf8_lossy(&o.stderr));
    String::from_utf8_lossy(&o.stdout).trim().to_string()
}

#[test]
fn a_test_file_calls_the_vba_only_when_it_uses_the_project_only_through_the_bridge() {
    if std::process::Command::new("node")
        .arg("--version")
        .output()
        .is_err()
    {
        eprintln!("skipped: node is not installed");
        return;
    }
    const HEAD: &str = "\"use strict\";\nconst $rt = require(\"./../../ras-runtime.js\");\nconst $m_Checks = require(\"./../../Checks.js\");\n";
    // Only functions the bridge calls: bridged.
    let ok = format!(
        "{HEAD}$rt.test.expect($m_Checks.count(\"ab\")).toBe(2);\n$m_Checks.clear(null);\n"
    );
    assert_eq!(decide("ok", &ok, None), "null true");
    // A class of the project, a function the bridge does not call, the module itself: JavaScript.
    let class = format!("{HEAD}const b = new $m_Checks.Box();\n$m_Checks.count(\"a\");\n");
    assert_eq!(decide("class", &class, None), "Checks.Box false");
    let words = format!("{HEAD}$m_Checks.words(\"a b\");\n");
    assert_eq!(decide("words", &words, None), "Checks.words false");
    let module = format!("{HEAD}const m = $m_Checks;\n");
    assert_eq!(decide("module", &module, None), "Checks false");
    // `printed` and the replacements: JavaScript.
    let printed = format!(
        "{HEAD}$m_Checks.count(\"a\");\n$rt.test.expect($rt.test.printed()).toEqual([]);\n"
    );
    assert_eq!(decide("printed", &printed, None), "printed false");
    let mock = format!("{HEAD}$rt.test.mockMsgBox(1);\n$m_Checks.count(\"a\");\n");
    assert_eq!(decide("mock", &mock, None), "mockMsgBox false");
    // What a helper module of the tests does counts too.
    let with_helper = format!(
        "{HEAD}const $m__test_helper = require(\"./helper.js\");\n$m_Checks.count(\"a\");\n"
    );
    let helper = format!("{HEAD}exports.make = () => new $m_Checks.Box();\n");
    assert_eq!(
        decide("helper", &with_helper, Some(&helper)),
        "Checks.Box false"
    );
    // Modules that are not the project's (`path`, `fs`) do not matter.
    let std = format!("{HEAD}const $m_path = require(\"./../../path.js\");\n$m_path.join(\"a\", \"b\");\n$m_Checks.count(\"a\");\n");
    assert_eq!(decide("std", &std, None), "null true");
}
