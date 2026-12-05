//! Ribbon callbacks (`@ribbon`, spec §12.5): public procedures Excel calls by name, wrapped like
//! macro entries; a callback that gives a value passes it through `ByRef returnedVal`; the
//! `onLoad` callback keeps the `IRibbonUI` for `ribbonUI()`.

#![allow(clippy::field_reassign_with_default)]

use ras_compiler::{compile_str, BuildOptions, BuildOutput, Config, Program};

fn compile(files: &[(&str, &str)]) -> (Program, BuildOutput) {
    compile_str(
        files,
        Config::default(),
        &BuildOptions {
            erl: Some(false),
            ..Default::default()
        },
    )
}

fn errors(prog: &Program, out: &BuildOutput) -> Vec<String> {
    prog.diagnostics
        .iter()
        .chain(out.diagnostics.iter())
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect()
}

fn code(out: &BuildOutput, module: &str) -> String {
    out.files
        .iter()
        .find(|f| f.name == module)
        .unwrap_or_else(|| panic!("no module {module}"))
        .code
        .replace("\r\n", "\n")
}

const RIBBON: &str = r#"@ribbon
function onLoad(ribbon: Office.IRibbonUI) {
}

@ribbon
function onRefresh(control: Office.IRibbonControl) {
    const ui = ribbonUI();
    if (ui !== null) {
        ui.invalidate();
    }
}

@ribbon
function getLabel(control: Office.IRibbonControl): string {
    return "[" + control.tag + "]";
}

@ribbon
function getImage(control: Office.IRibbonControl): object {
    return null;
}

@ribbon
function getEnabled(control: Office.IRibbonControl): boolean {
    return getLabel(control) != "[]";
}
"#;

#[test]
fn ribbon_callbacks_are_public_procedures_of_the_callback_signatures() {
    let (prog, out) = compile(&[("Toolbar", RIBBON)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let bas = code(&out, "Toolbar");
    // Called by Excel: no `Option Private Module`.
    assert!(!bas.contains("Option Private Module"), "{bas}");
    // `onLoad` keeps the ribbon; reentrant (Excel loads the ribbon whenever it likes).
    assert!(
        bas.contains("Public Sub onLoad(ByVal ribbon As IRibbonUI)"),
        "{bas}"
    );
    assert!(bas.contains("RAS_Enter(\"Toolbar.onLoad\", 1&)"), "{bas}");
    assert!(bas.contains("    RAS_RibbonSet ribbon\n"), "{bas}");
    // An action: a macro entry like a button's.
    assert!(
        bas.contains("Public Sub onRefresh(ByVal control As IRibbonControl)"),
        "{bas}"
    );
    assert!(bas.contains("RAS_Enter(\"Toolbar.onRefresh\")"), "{bas}");
    assert!(bas.contains("RAS_Ribbon()"), "{bas}");
    // A callback that gives a value: the function under another name, and the `Sub` Excel calls.
    assert!(
        bas.contains("Private Function RAS_Rb_getLabel(ByVal control As IRibbonControl) As String"),
        "{bas}"
    );
    assert!(bas.contains("Public Sub getLabel(ByVal control As IRibbonControl, ByRef returnedVal As Variant)\n    returnedVal = RAS_Rb_getLabel(control)\nEnd Sub"), "{bas}");
    assert!(
        bas.contains("Set returnedVal = RAS_Rb_getImage(control)"),
        "{bas}"
    );
    // RAS calls the function itself.
    assert!(
        bas.contains("RAS_Rb_getEnabled = RAS_Rb_getLabel(control) <> \"[]\""),
        "{bas}"
    );
    // Not in Excel's macro list (they take arguments).
    assert!(
        !out.macros
            .iter()
            .any(|m| m.contains("getLabel") || m.contains("onLoad")),
        "{:?}",
        out.macros
    );
    let rt = code(&out, "RAS_Runtime");
    assert!(rt.contains("Public Sub RAS_RibbonSet("), "{rt}");
    assert!(
        rt.contains("Public Function RAS_Ribbon() As Object"),
        "{rt}"
    );
    assert!(rt.contains("RAS_CopyMemory"), "{rt}");
}

#[test]
fn a_ribbon_callback_takes_no_byref_rest_or_other_entry_decorator() {
    let src = "@ribbon @macro\nfunction a(x: int) {}\n@ribbon\nfunction b(byref x: int) {}\n@ribbon\nfunction c(...xs: int[]) {}\n@ribbon\nfunction d<T>(x: T) {}\n";
    let (prog, out) = compile(&[("Main", src)]);
    let errs = errors(&prog, &out);
    let n = errs.iter().filter(|e| e.starts_with("E0163")).count();
    assert_eq!(n, 4, "{errs:?}");
}
