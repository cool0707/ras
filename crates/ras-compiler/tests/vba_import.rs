//! `import { … } from "vba:Module1"` (spec §14.7): the public procedures, constants, variables
//! and enums of a standard module of `vba/` that RAS does not manage, called with their types
//! through the module.

use std::path::PathBuf;

use ras_compiler::model::ModuleKind;
use ras_compiler::{analyze, build, vba2ras, BuildOptions, Config, SourceInput};

const LEGACY: &str = "Attribute VB_Name = \"Legacy\"\r\n\
Option Explicit\r\n\
Public Const RATE = 0.1\r\n\
Public Const TITLE As String = \"x\"\r\n\
Const SECRET = 1\r\n\
Public gCount As Long\r\n\
Dim hidden As Long\r\n\
Public Enum Color\r\n\
    Red = 1\r\n\
    Green\r\n\
End Enum\r\n\
Public Function Tax(ByVal price As Long, Optional ByVal r As Double = 0.1) As Double\r\n\
    Tax = price * r\r\n\
End Function\r\n\
Sub Log(msg As String, ParamArray rest() As Variant)\r\n\
End Sub\r\n\
Private Sub Hidden2()\r\n\
End Sub\r\n\
Public Function Target(ws As Worksheet) As Range\r\n\
End Function\r\n\
Public Property Get Value() As Long\r\n\
End Property\r\n";

fn source(key: &str, rel: &str, kind: ModuleKind, text: String) -> SourceInput {
    SourceInput {
        path: PathBuf::from(rel),
        rel_path: rel.to_string(),
        key: key.to_string(),
        kind,
        text,
    }
}

fn compile(main: &str) -> (Vec<String>, String) {
    let sources = vec![
        source("Main", "src/Main.ras", ModuleKind::User, main.to_string()),
        source(
            "vba:Legacy",
            "vba/Legacy.bas",
            ModuleKind::TypeDef,
            vba2ras::declarations(LEGACY),
        ),
    ];
    let prog = analyze(sources, Config::default(), Default::default());
    let out = build(
        &prog,
        &BuildOptions {
            erl: Some(false),
            ..Default::default()
        },
    );
    let errors = prog
        .diagnostics
        .iter()
        .chain(out.diagnostics.iter())
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    let code = out
        .files
        .iter()
        .find(|f| f.name == "Main")
        .map(|f| f.code.replace("\r\n", "\n"))
        .unwrap_or_default();
    (errors, code)
}

#[test]
fn declarations_of_the_public_names() {
    let d = vba2ras::declarations(LEGACY);
    for line in [
        "export declare const RATE: double = 0.1;",
        "export declare const TITLE: string = \"x\";",
        "export declare let gCount: int;",
        "export enum Color { Red = 1, Green }",
        "export declare function Tax(price: int, r?: double): double;",
        "export declare function Log(msg: string, ...rest: any[]): void;",
        "export declare function Target(ws: Excel.Worksheet): Excel.Range;",
    ] {
        assert!(d.contains(line), "{line} not in\n{d}");
    }
    for name in ["SECRET", "hidden", "Hidden2", "Value"] {
        assert!(!d.contains(name), "{name} in\n{d}");
    }
}

#[test]
fn imported_names_are_called_through_the_module() {
    let (errors, code) = compile(
        r#"import { Tax, Log, RATE, TITLE, gCount, Color } from "vba:legacy";
import * as L from "vba:Legacy";

export function f(): void {
    const t = Tax(100, RATE);
    Log(TITLE + t);
    gCount = gCount + 1;
    const c = Color.Green;
    L.Log("a");
}
"#,
    );
    assert!(errors.is_empty(), "{errors:?}");
    for line in [
        "t = Legacy.Tax(100&, Legacy.RATE)",
        "Legacy.Log Legacy.TITLE & RAS_NumStr(t)",
        "Legacy.gCount = Legacy.gCount + 1&",
        "Legacy.Log \"a\"",
    ] {
        assert!(code.contains(line), "{line} not in\n{code}");
    }
}

#[test]
fn names_are_not_global_and_types_are_checked() {
    let (errors, _) = compile("export function f(): void {\n    Tax(1);\n}\n");
    assert!(errors.iter().any(|e| e.starts_with("E0201")), "{errors:?}");
    let (errors, _) = compile(
        "import { Tax } from \"vba:Legacy\";\nexport function f(): void {\n    Tax(\"a\");\n}\n",
    );
    assert!(!errors.is_empty());
    let (errors, _) =
        compile("import { SECRET } from \"vba:Legacy\";\nexport function f(): void {\n}\n");
    assert!(errors.iter().any(|e| e.starts_with("E0123")), "{errors:?}");
    let (errors, _) =
        compile("import { Foo } from \"vba:Missing\";\nexport function f(): void {\n}\n");
    assert!(errors.iter().any(|e| e.starts_with("E0120")), "{errors:?}");
}
