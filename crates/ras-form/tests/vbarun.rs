//! The VBA of a workbook converted to run as it is (`ras_form::vbarun`, spec §14.10.12).

use ras_form::import::{BookModule, ImportKind};
use ras_form::vbarun::{convert, Converted, Source};
use ras_ovba::ModuleKind;

fn module(name: &str, kind: ModuleKind, code: &str) -> BookModule {
    BookModule {
        name: name.into(),
        kind,
        code: format!(
            "Attribute VB_Name = \"{name}\"\r\n{}",
            code.replace('\n', "\r\n")
        ),
    }
}

fn run(modules: &[BookModule]) -> Converted {
    let sheets = vec![("Sheet1".to_string(), "Sheet1".to_string())];
    convert(&Source {
        file_name: "Book.xlsm",
        modules,
        workbook_code_name: "ThisWorkbook",
        sheets: &sheets,
        sheet_controls: &[],
        forms: &[],
        codepage: 932,
    })
}

fn text<'a>(c: &'a Converted, path: &str) -> &'a str {
    &c.files
        .iter()
        .find(|f| f.path == path)
        .unwrap_or_else(|| {
            panic!(
                "no {path} in {:?}",
                c.files.iter().map(|f| &f.path).collect::<Vec<_>>()
            )
        })
        .text
}

#[test]
fn a_statement_that_cannot_be_converted_raises_an_error_and_the_rest_runs() {
    let c = run(&[module(
        "Main",
        ModuleKind::Standard,
        "Sub Go()\n    Dim n As Long\n    n = 1\n    If n > 3 Then n = AddressOf Twice\n    Debug.Print n\nEnd Sub\n\nFunction Twice(ByVal x As Long) As Long\n    Twice = x * 2\nEnd Function\n",
    )]);
    assert_eq!(c.errors, Vec::<String>::new());
    let ras = text(&c, "src/Main.ras");
    assert!(ras.contains("throw new Error("), "{ras}");
    // (`Debug.Print` writes as VBA does.)
    assert!(ras.contains("vbaDebugPrint([n], \"v\", true);"), "{ras}");
    assert!(text(&c, "src/RasVbaPrint.ras").contains("export function vbaDebugPrint("));
    assert!(!ras.contains("vba`"), "{ras}");
    let m = &c.modules[0];
    assert_eq!(m.kind, ImportKind::Standard);
    assert_eq!(m.procedures, ["Go", "Twice"]);
    assert_eq!(m.kept, Vec::<String>::new());
    assert_eq!(m.partial.len(), 1);
    assert_eq!(m.partial[0].procedure, "Go");
    assert!(m.partial[0].stubs.iter().all(|s| s.raises));
    assert!(m.partial[0]
        .stubs
        .iter()
        .any(|s| s.source == "If n > 3 Then n = AddressOf Twice"));
    assert_eq!(c.counts(), (2, 1, 0));
    assert!(text(&c, "ras.toml").contains("workbook = \"Book.xlsm\""));
}

#[test]
fn a_procedure_that_does_not_compile_stays_vba_and_the_others_run() {
    let c = run(&[module(
        "Main",
        ModuleKind::Standard,
        "Sub Bad()\n    Dim x As Long\n    x = NoSuchFunction(1).Foo\nEnd Sub\n\nSub Good()\n    Debug.Print 1\nEnd Sub\n",
    )]);
    assert_eq!(c.errors, Vec::<String>::new());
    let m = &c.modules[0];
    assert_eq!(m.kept, ["Bad"]);
    assert_eq!(m.procedures, ["Good"]);
    assert!(
        c.messages().iter().any(|l| l.contains("Main.Bad")),
        "{:?}",
        c.messages()
    );
}

#[test]
fn sheets_the_workbook_and_classes_are_converted_with_what_they_share() {
    let c = run(&[
        module(
            "Main",
            ModuleKind::Standard,
            "Public Sub Go()\n    Dim c As Counter\n    Set c = New Counter\n    c.Add 2\n    Debug.Print c.Total, Helper(3)\n    Sheet1.Fill\nEnd Sub\n",
        ),
        module("Util", ModuleKind::Standard, "Public Function Helper(ByVal n As Long) As Long\n    Helper = n + 1\nEnd Function\n"),
        module(
            "Counter",
            ModuleKind::Class,
            "Private mTotal As Long\n\nPublic Sub Add(ByVal n As Long)\n    mTotal = mTotal + n\nEnd Sub\n\nPublic Property Get Total() As Long\n    Total = mTotal\nEnd Property\n",
        ),
        module(
            "Sheet1",
            ModuleKind::Document,
            "Public Sub Fill()\n    Range(\"A1\").Value = 1\nEnd Sub\n\nPrivate Sub Worksheet_Change(ByVal Target As Range)\n    Debug.Print Target.Address\nEnd Sub\n",
        ),
        module("ThisWorkbook", ModuleKind::Document, "Private Sub Workbook_Open()\n    Debug.Print \"open\"\nEnd Sub\n"),
    ]);
    assert_eq!(c.errors, Vec::<String>::new());
    assert_eq!(c.counts(), (7, 0, 0), "{:#?}", c.modules);
    assert!(text(&c, "src/Main.ras").contains("import { Helper } from \"src/Util\";"));
    assert!(text(&c, "objects/Sheet1.ras").contains("@on(\"Worksheet.Change\")"));
    assert!(text(&c, "objects/ThisWorkbook.ras").contains("@on(\"Workbook.Open\")"));
    assert!(text(&c, "src/Counter.ras").contains("class Counter"));
}

#[test]
fn a_method_that_does_not_compile_raises_an_error_when_called() {
    let c = run(&[module(
        "Counter",
        ModuleKind::Class,
        "Public Sub Bad()\n    Dim x As Long\n    x = NoSuchFunction(1).Foo\nEnd Sub\n\nPublic Sub Good()\n    Debug.Print 1\nEnd Sub\n",
    )]);
    assert_eq!(c.errors, Vec::<String>::new());
    let m = &c.modules[0];
    assert_eq!(m.kept, ["Bad"]);
    assert_eq!(m.procedures, ["Good"]);
    assert!(text(&c, "src/Counter.ras").contains("throw new Error("));
}

#[test]
fn a_module_without_code_is_left_out() {
    let c = run(&[module("Sheet1", ModuleKind::Document, "Option Explicit\n")]);
    assert_eq!(c.modules, []);
    assert_eq!(c.files.len(), 1);
}

/// VBA's `Optional ByRef` runs as it is (`target.vba-run`): an argument left out is a cell of
/// its own. A project of RAS does not allow it (E0154).
#[test]
fn an_optional_byref_argument_runs() {
    let c = run(&[module(
        "Main",
        ModuleKind::Standard,
        "Function Found(ByVal key As String, Optional ByRef count As Long = 5) As Boolean\n    count = count + 1\n    Found = (key = \"b\")\nEnd Function\n",
    )]);
    assert_eq!(c.errors, Vec::<String>::new());
    assert_eq!(c.modules[0].kept, Vec::<String>::new());
    let ras = text(&c, "src/Main.ras");
    assert!(ras.contains("byref count: int = 5"), "{ras}");
    assert!(text(&c, "ras.toml").contains("vba-run = true"));

    let config = ras_compiler::Config::from_toml("[project]\nname = \"p\"\n").unwrap();
    let mut project = ras_compiler::Project::new(config);
    project.add_file("src/Main.ras", "src/Main.ras".into(), ras);
    let prog = project.analyze();
    assert!(
        prog.diagnostics.iter().any(|d| d.code == "E0154"),
        "{:?}",
        prog.diagnostics
    );
}

/// A module without `Option Explicit`: the names nothing declares are variables, as in VBA.
#[test]
fn undeclared_names_run_without_option_explicit() {
    let c = run(&[module(
        "Loose",
        ModuleKind::Standard,
        "Public Sub Loose()\n    For i = 1 To 4\n        Total = Total + i\n    Next i\n    Debug.Print \"total \" & Total\nEnd Sub\n",
    )]);
    let ras = text(&c, "src/Loose.ras");
    assert_eq!(c.errors, Vec::<String>::new(), "{ras}");
    assert_eq!(c.modules[0].kept, Vec::<String>::new(), "{ras}");
    assert!(ras.contains("let Total: any;"), "{ras}");
}

/// An undeclared name in a procedure with an error handler (a state machine) is a variable too.
#[test]
fn undeclared_names_in_a_handler_procedure() {
    let c = run(&[module(
        "Loose",
        ModuleKind::Standard,
        "Public Sub Loose()\n    testName = \"x\"\n    On Error GoTo Failed\n    Debug.Print testName\n    Exit Sub\nFailed:\n    Debug.Print Err.Number\nEnd Sub\n",
    )]);
    let ras = text(&c, "src/Loose.ras");
    assert_eq!(c.errors, Vec::<String>::new(), "{ras}");
    assert!(ras.contains("let testName: any;"), "{ras}");
}

/// Each line of a converted file names the line of the code pane it comes from, the
/// corrections the checker made included (the debug run of the VBA, spec §14.10.12).
#[test]
fn the_lines_of_a_converted_file_name_the_lines_of_the_code_pane() {
    let c = run(&[module(
        "Main",
        ModuleKind::Standard,
        "Option Explicit\n\nSub Go()\n    Dim n As Long\n    n = 3\n    If n Then\n        Debug.Print Range(\"A1\") + 1\n    End If\nEnd Sub\n",
    )]);
    assert_eq!(c.errors, Vec::<String>::new());
    let ras = text(&c, "src/Main.ras");
    let m = &c.modules[0];
    let lines: Vec<&str> = ras.lines().collect();
    assert_eq!(m.lines.len(), lines.len(), "{ras}\n{:?}", m.lines);
    let line_of = |want: &str| {
        m.lines[lines
            .iter()
            .position(|l| l.contains(want))
            .unwrap_or_else(|| panic!("no `{want}` in\n{ras}"))]
    };
    assert_eq!(line_of("function Go()"), 3);
    assert_eq!(line_of("n = 3;"), 5);
    assert_eq!(line_of("if ("), 6);
    assert_eq!(line_of("vbaDebugPrint("), 7);
}
