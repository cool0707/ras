//! End-to-end test of the `ras` binary: init → check → build → pack → unpack.

use std::path::Path;
use std::process::Command;

fn ras(dir: &Path, args: &[&str]) -> (bool, String) {
    let out = Command::new(env!("CARGO_BIN_EXE_ras"))
        .args(args)
        // The messages the tests compare are the Japanese ones.
        .env("RAS_LANG", "ja")
        .current_dir(dir)
        .output()
        .expect("run ras");
    let text = format!(
        "{}{}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    (out.status.success(), text)
}

fn temp_dir(name: &str) -> std::path::PathBuf {
    let dir = std::env::temp_dir().join(format!("ras-cli-test-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

#[test]
fn init_build_pack_unpack_round_trip() {
    let dir = temp_dir("roundtrip");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    assert!(
        dir.join("ras.toml").is_file()
            && dir.join("src/main.ras").is_file()
            && dir.join("Book.xlsm").is_file()
    );

    std::fs::write(
        dir.join("src/report.ras"),
        "/** 日本語の説明。 */\n@fast\nexport function fill() {\n    const ws = Sheet1;\n    for (let r = 1; r <= 10; r++) {\n        ws.cells(r, 1).value = r * 2;\n    }\n}\n",
    )
    .unwrap();
    // The module of the sheet (spec §12.2).
    std::fs::create_dir_all(dir.join("objects")).unwrap();
    std::fs::write(dir.join("objects/Sheet1.ras"), "@on(\"Worksheet.Change\")\nfunction changed(target: Excel.Range) {\n    status(\"変更: \" + target.address);\n}\n").unwrap();

    let (ok, out) = ras(&dir, &["check"]);
    assert!(ok, "{out}");
    let (ok, out) = ras(&dir, &["build"]);
    assert!(ok, "{out}");
    // Module files are written in the target code page (CP932), not UTF-8.
    let bytes = std::fs::read(dir.join("build/Report.bas")).unwrap();
    let (text, _, bad) = encoding_rs::SHIFT_JIS.decode(&bytes);
    assert!(!bad);
    assert!(
        text.contains("Attribute VB_Name = \"Report\"\r\n"),
        "{text}"
    );
    assert!(text.contains("' 日本語の説明。"), "{text}");
    assert!(
        text.contains("ws.Range(ws.Cells(1, 1), ws.Cells(10, 1)).Value = ras_buf1"),
        "{text}"
    );
    assert!(
        std::str::from_utf8(&bytes).is_err(),
        "file must not be UTF-8"
    );
    assert!(dir.join("build/Report.rasmap").is_file());
    assert!(dir.join("build/Sheet1.doccls").is_file());

    // The sheet code names come from the workbook: an unknown sheet is rejected.
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(out.contains("作成"), "{out}");
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(
        out.contains("作成 0 / 更新 0 / 削除 0"),
        "second pack must be a no-op: {out}"
    );
    // A relative `--project`: the sheet code names are still read from the workbook.
    let (ok, out) = ras(
        dir.parent().unwrap(),
        &[
            "--project",
            dir.file_name().unwrap().to_str().unwrap(),
            "pack",
        ],
    );
    assert!(ok && out.contains("作成 0 / 更新 0 / 削除 0"), "{out}");

    // Read the workbook back with the offline reader.
    let book = ras_ovba::unpack(&dir.join("Book.xlsm")).unwrap();
    let project = book.project.expect("VBA project");
    assert_eq!(project.codepage, 932);
    let names: Vec<&str> = project.modules.iter().map(|m| m.name.as_str()).collect();
    for expected in [
        "ThisWorkbook",
        "Sheet1",
        "Main",
        "Report",
        "RAS_Runtime",
        "RAS_Glue",
    ] {
        assert!(
            names.contains(&expected),
            "{expected} missing from {names:?}"
        );
    }
    let report = project.modules.iter().find(|m| m.name == "Report").unwrap();
    assert!(report.source.contains("' 日本語の説明。"));
    let sheet = project.modules.iter().find(|m| m.name == "Sheet1").unwrap();
    assert!(
        sheet.source.contains("' RAS-GENERATED hash=")
            && sheet.source.contains("Option Explicit")
            && sheet
                .source
                .contains("Private Sub Worksheet_Change(ByVal Target As Range)"),
        "{}",
        sheet.source
    );
    assert!(
        !sheet.source.contains("'--- RAS BEGIN ---"),
        "{}",
        sheet.source
    );

    // Removing a source file removes its module; unpack reports only RAS-managed modules.
    std::fs::remove_file(dir.join("src/main.ras")).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok && out.contains("削除 1"), "{out}");
    let (ok, out) = ras(&dir, &["unpack"]);
    assert!(ok && out.contains("ドリフト 0 個"), "{out}");
    assert!(
        !dir.join("build/Main.bas").exists(),
        "stale build output must be removed"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// What only the VBE would report, or what would lose hand-written code, is refused before anything is written.
#[test]
fn pack_refuses_to_clobber_hand_written_code() {
    let dir = temp_dir("handwritten");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    // Without the take-over of hand-written code (see `hand_written_vba_is_taken_over`).
    let mut toml = std::fs::read_to_string(dir.join("ras.toml")).unwrap();
    toml.push_str("\n[sync]\npull-unmanaged = false\n");
    std::fs::write(dir.join("ras.toml"), toml).unwrap();
    let book = dir.join("Book.xlsm");
    // A workbook that already has a hand-written module `Main` and a hand-written `Workbook_Open`.
    ras_ovba::pack(&ras_ovba::PackRequest {
        book: book.clone(),
        codepage: 932,
        modules: vec![
            ras_ovba::VbaModule {
                name: "MAIN".into(),
                kind: ras_ovba::ModuleKind::Standard,
                source: "Option Explicit\r\nSub Legacy()\r\nEnd Sub\r\n".into(),
            },
            ras_ovba::VbaModule {
                name: "ThisWorkbook".into(),
                kind: ras_ovba::ModuleKind::Document,
                source: "Private Sub Workbook_Open()\r\nEnd Sub\r\n".into(),
            },
        ],
        ..Default::default()
    })
    .unwrap();
    let before = std::fs::read(&book).unwrap();

    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        !ok && out.contains("同名のモジュール")
            && out.contains("MAIN")
            && out.contains("--overwrite"),
        "{out}"
    );
    assert_eq!(
        std::fs::read(&book).unwrap(),
        before,
        "nothing may be written"
    );

    // The generated `ThisWorkbook` (the calls of `@init`) would replace the hand-written `Workbook_Open`.
    std::fs::rename(dir.join("src/main.ras"), dir.join("src/app.ras")).unwrap();
    std::fs::write(
        dir.join("src/setup.ras"),
        "@init\nfunction prepare() {\n    status(\"ready\");\n}\n",
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        !ok && out.contains("ThisWorkbook")
            && out.contains("同名のモジュール")
            && out.contains("--overwrite"),
        "{out}"
    );
    assert_eq!(
        std::fs::read(&book).unwrap(),
        before,
        "nothing may be written"
    );

    // A leftover owner file is named in the message.
    std::fs::write(dir.join("~$Book.xlsm"), b"").unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        !ok && out.contains("Excel で開かれている")
            && out.contains("~$Book.xlsm")
            && out.contains("削除"),
        "{out}"
    );
    std::fs::remove_file(dir.join("~$Book.xlsm")).unwrap();

    // With --overwrite the module is replaced (the previous workbook is kept in build/backup/).
    std::fs::remove_file(dir.join("src/setup.ras")).unwrap();
    std::fs::rename(dir.join("src/app.ras"), dir.join("src/main.ras")).unwrap();
    let (ok, out) = ras(&dir, &["pack", "--overwrite"]);
    assert!(ok, "{out}");
    assert!(std::fs::read_dir(dir.join("build/backup")).unwrap().count() >= 1);
    let _ = std::fs::remove_dir_all(&dir);
}

/// The hand-written VBA of a workbook — standard modules, the code of sheets and of
/// `ThisWorkbook`, forms made in the VBE — is converted to RAS and taken over (spec §14.7.1).
#[test]
fn hand_written_vba_is_taken_over() {
    let dir = temp_dir("takeover");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    std::fs::remove_file(dir.join("src/main.ras")).unwrap();
    let book = dir.join("Book.xlsm");
    let mut spec = ras_form::FormSpec::new_form("frmHello");
    spec.form.caption = Some("こんにちは".into());
    let designer = ras_form::compile(&spec, 932).unwrap();
    ras_ovba::pack(&ras_ovba::PackRequest {
        book: book.clone(),
        codepage: 932,
        modules: vec![
            ras_ovba::VbaModule {
                name: "mod_Util".into(),
                kind: ras_ovba::ModuleKind::Standard,
                source: "Attribute VB_Name = \"mod_Util\"\r\nOption Explicit\r\nPublic Function Twice(ByVal n As Long) As Long\r\n    Twice = n * 2\r\nEnd Function\r\n".into(),
            },
            ras_ovba::VbaModule {
                name: "Module1".into(),
                kind: ras_ovba::ModuleKind::Standard,
                source: "Attribute VB_Name = \"Module1\"\r\nDefLng A-Z\r\nSub Hello()\r\n    MsgBox mod_Util.Twice(21)\r\n    frmHello.Show\r\nEnd Sub\r\n".into(),
            },
            ras_ovba::VbaModule {
                name: "Sheet1".into(),
                kind: ras_ovba::ModuleKind::Document,
                source: "Option Explicit\r\nPrivate Sub Worksheet_Change(ByVal Target As Range)\r\n    Range(\"B1\").Value = Twice(Target.Value)\r\nEnd Sub\r\n".into(),
            },
        ],
        forms: vec![ras_ovba::UserForm { name: "frmHello".into(), code: "Private Sub UserForm_Click()\r\n    Me.Hide\r\nEnd Sub\r\n".into(), streams: designer.streams, storages: designer.storages }],
        ..Default::default()
    })
    .unwrap();

    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    for file in [
        "src/mod_Util.ras",
        "src/Module1.ras",
        "objects/Sheet1.ras",
        "forms/frmHello.form.json",
        "forms/frmHello.ras",
        "vba/mod_Util.bas",
        "vba/Module1.bas",
        "vba/Sheet1.cls",
        "vba/frmHello.frm",
    ] {
        assert!(dir.join(file).is_file(), "{file} missing: {out}");
    }
    assert!(
        out.contains("src/Module1.ras")
            && out.contains("TODO(VBA)")
            && out.contains("`Module1` は置き換えずに"),
        "{out}"
    );
    let read = |file: &str| std::fs::read_to_string(dir.join(file)).unwrap();
    // Taken over: the marker line became a comment, the hand-written code is gone from the workbook.
    for file in [
        "src/mod_Util.ras",
        "objects/Sheet1.ras",
        "forms/frmHello.ras",
    ] {
        assert!(
            !read(file).contains("RAS-IMPORTED") && read(file).starts_with("// ブックの VBA（"),
            "{file}: {}",
            read(file)
        );
    }
    assert!(
        read("objects/Sheet1.ras").contains("@on(\"Worksheet.Change\")"),
        "{}",
        read("objects/Sheet1.ras")
    );
    assert!(
        read("objects/Sheet1.ras").contains("this.range(\"B1\").value"),
        "{}",
        read("objects/Sheet1.ras")
    );
    assert!(
        read("objects/Sheet1.ras").contains("import { Twice } from \"src/mod_Util\";"),
        "{}",
        read("objects/Sheet1.ras")
    );
    // Pending: `Module1` has a TODO, the workbook keeps it.
    let module1 = read("src/Module1.ras");
    assert!(
        module1.starts_with("// RAS-IMPORTED Module1 ") && module1.contains("// TODO(VBA):"),
        "{module1}"
    );
    assert!(
        !module1.contains("import ") && module1.contains("ModUtil.Twice(21)"),
        "{module1}"
    );

    let source_of = |name: &str| {
        let project = ras_ovba::unpack(&book).unwrap().project.unwrap();
        project
            .modules
            .iter()
            .find(|m| m.name == name)
            .map(|m| m.source.clone())
    };
    assert!(source_of("mod_Util").is_none(), "replaced by ModUtil");
    assert!(source_of("ModUtil").unwrap().contains("' RAS-GENERATED"));
    assert!(
        source_of("Module1").unwrap().contains("DefLng A-Z"),
        "pending: kept as it was"
    );
    let sheet = source_of("Sheet1").unwrap();
    // The module of the sheet is generated whole from `objects/Sheet1.ras`.
    assert!(
        sheet.contains("' RAS-GENERATED hash=")
            && sheet.contains("Me.Range(\"B1\")")
            && !sheet.contains("'--- RAS BEGIN ---")
            && sheet.matches("Option Explicit").count() == 1,
        "{sheet}"
    );
    let form = ras_ovba::unpack_user_forms(&book)
        .unwrap()
        .into_iter()
        .find(|f| f.name == "frmHello")
        .unwrap();
    assert!(ras_ovba::is_generated_form(&form.code), "{}", form.code);

    // The TODO is fixed: the next pack replaces `Module1`.
    let fixed: String = module1
        .lines()
        .filter(|l| !l.trim_start().starts_with("//"))
        .map(|l| format!("{l}\n"))
        .collect();
    std::fs::write(
        dir.join("src/Module1.ras"),
        format!("{}\n{fixed}", module1.lines().next().unwrap()),
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(
        source_of("Module1").unwrap().contains("' RAS-GENERATED"),
        "{out}"
    );
    assert!(!read("src/Module1.ras").contains("RAS-IMPORTED"));
    // Nothing more to take over.
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        ok && !out.contains("取り込みました") && out.contains("作成 0 / 更新 0 / 削除 0"),
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// Code added in the VBE to modules RAS generated is taken over into their files (spec §14.7.3).
#[test]
fn code_added_in_the_vbe_is_taken_over() {
    let dir = temp_dir("added");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    std::fs::create_dir_all(dir.join("objects")).unwrap();
    let sheet_ras = "@on(\"Worksheet.Change\")\nfunction changed(target: Excel.Range) {\n    this.range(\"D1\").value = target.address;\n}\n";
    std::fs::write(dir.join("objects/Sheet1.ras"), sheet_ras).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    // What was written is kept, to compare with later.
    assert!(
        dir.join("build/sync/Sheet1.vba").is_file() && dir.join("build/sync/Main.vba").is_file()
    );
    let book = dir.join("Book.xlsm");
    let source_of = |name: &str| {
        ras_ovba::unpack(&book)
            .unwrap()
            .project
            .unwrap()
            .modules
            .into_iter()
            .find(|m| m.name == name)
            .unwrap()
            .source
    };
    let read = |file: &str| std::fs::read_to_string(dir.join(file)).unwrap();
    // As the VBE would: a procedure and a variable in the sheet's module, a procedure in `Main`.
    let edit = |name: &str, kind: ras_ovba::ModuleKind, change: &dyn Fn(String) -> String| {
        ras_ovba::pack(&ras_ovba::PackRequest {
            book: book.clone(),
            codepage: 932,
            modules: vec![ras_ovba::VbaModule {
                name: name.into(),
                kind,
                source: change(source_of(name)),
            }],
            ..Default::default()
        })
        .unwrap();
    };
    edit("Sheet1", ras_ovba::ModuleKind::Document, &|s| {
        format!("{}\r\nPrivate Sub Worksheet_Activate()\r\n    Range(\"A1\").Value = Counter\r\nEnd Sub\r\n", s.replace("Option Compare Binary\r\n", "Option Compare Binary\r\nPrivate Counter As Long\r\n"))
    });
    edit("Main", ras_ovba::ModuleKind::Standard, &|s| {
        format!("{s}\r\nPublic Sub Extra()\r\n    MsgBox \"extra\"\r\nEnd Sub\r\n")
    });
    assert!(source_of("Sheet1").contains("Private Counter As Long"));

    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(
        out.contains("VBE で足されたコード")
            && out.contains("objects/Sheet1.ras")
            && out.contains("Worksheet_Activate")
            && out.contains("src/main.ras")
            && out.contains("Extra"),
        "{out}"
    );
    let sheet = read("objects/Sheet1.ras");
    assert!(
        sheet.starts_with(sheet_ras)
            && sheet.contains("// VBE で追加されたコードを取り込みました（"),
        "{sheet}"
    );
    assert!(
        sheet.contains("let Counter: int;")
            && sheet.contains("@on(\"Worksheet.Activate\")")
            && sheet.contains("this.range(\"A1\").value = Counter;"),
        "{sheet}"
    );
    assert!(
        read("src/main.ras").contains("export function Extra() {"),
        "{}",
        read("src/main.ras")
    );
    assert!(read("vba/Sheet1.cls").contains("Private Sub Worksheet_Activate()"));
    // The modules are written again from their files: no drift is left.
    assert!(
        ras_compiler::emit::has_drifted(&source_of("Sheet1")) == Some(false)
            && source_of("Sheet1").contains("Private Sub Worksheet_Activate()"),
        "{}",
        source_of("Sheet1")
    );
    assert_eq!(
        ras_compiler::emit::has_drifted(&source_of("Main")),
        Some(false)
    );
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        ok && !out.contains("取り込みました") && out.contains("作成 0 / 更新 0 / 削除 0"),
        "{out}"
    );

    // What does not compile as RAS is not taken over: the module stays as drift.
    let before = read("src/main.ras");
    edit("Main", ras_ovba::ModuleKind::Standard, &|s| {
        format!("{s}\r\nPublic Sub Broken()\r\n    NoSuchProcedure 1\r\nEnd Sub\r\n")
    });
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        !ok && out.contains("コンパイル エラーになるため取り込みませんでした")
            && out.contains("ドリフト"),
        "{out}"
    );
    assert_eq!(read("src/main.ras"), before);

    // A procedure RAS wrote was changed: drift; what was added next to it is taken over all the same.
    let (ok, out) = ras(&dir, &["pack", "--overwrite"]);
    assert!(ok, "{out}");
    edit("Sheet1", ras_ovba::ModuleKind::Document, &|s| {
        format!(
            "{}\r\nPrivate Sub Worksheet_Deactivate()\r\nEnd Sub\r\n",
            s.replace("changed Target", "changed Target: Beep")
        )
    });
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        !ok && out.contains("ドリフト")
            && out.contains("Sheet1")
            && out.contains("Worksheet_Deactivate"),
        "{out}"
    );
    assert!(read("objects/Sheet1.ras").contains("@on(\"Worksheet.Deactivate\")"));
    assert!(source_of("Sheet1").contains("Beep"), "left as it is");
    let _ = std::fs::remove_dir_all(&dir);
}

/// `ras sheet` in a workbook with a VBA project: the document modules follow the sheets, and
/// `ras pack` writes them from the files of `objects/` (spec §14.16).
#[test]
fn sheets_and_their_modules() {
    let dir = temp_dir("sheet-modules");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    let book = dir.join("Book.xlsm");
    let modules = || {
        ras_ovba::unpack(&book)
            .unwrap()
            .project
            .map(|p| {
                p.modules
                    .into_iter()
                    .map(|m| (m.name, m.source))
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default()
    };
    let source = |name: &str| {
        modules()
            .into_iter()
            .find(|(n, _)| n == name)
            .map(|(_, s)| s)
    };
    assert!(ras(&dir, &["pack"]).0);

    let (ok, out) = ras(&dir, &["sheet", "add", "集計"]);
    assert!(ok && out.contains("objects/Sheet2.ras"), "{out}");
    assert!(source("Sheet2").is_some(), "the new sheet has its module");
    std::fs::write(
        dir.join("objects/Sheet2.ras"),
        "@on(\"Worksheet.Activate\")\nfunction shown() {\n    this.range(\"A1\").value = 1;\n}\n",
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(source("Sheet2")
        .unwrap()
        .contains("Private Sub Worksheet_Activate()"));

    // The code name: the module, the file and what was written follow.
    let (ok, out) = ras(&dir, &["sheet", "rename", "集計", "--code-name", "Summary"]);
    assert!(
        ok && out.contains("objects/Sheet2.ras → objects/Summary.ras"),
        "{out}"
    );
    assert!(
        source("Sheet2").is_none()
            && source("Summary")
                .unwrap()
                .contains("Private Sub Worksheet_Activate()"),
        "{:?}",
        modules().iter().map(|m| &m.0).collect::<Vec<_>>()
    );
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(
        source("Summary")
            .unwrap()
            .contains("RAS_EventError \"Summary.Activate\""),
        "{}",
        source("Summary").unwrap()
    );

    // A copy gets the file, and its module the code at the next pack.
    let (ok, out) = ras(
        &dir,
        &[
            "sheet",
            "copy",
            "Summary",
            "集計の写し",
            "--code-name",
            "Summary2",
        ],
    );
    assert!(ok, "{out}");
    assert!(ras(&dir, &["pack"]).0);
    assert!(source("Summary2")
        .unwrap()
        .contains("Private Sub Worksheet_Activate()"));

    let (ok, out) = ras(&dir, &["sheet", "remove", "Summary", "--force"]);
    assert!(ok, "{out}");
    assert!(
        source("Summary").is_none() && source("Summary2").is_some() && source("Main").is_some()
    );
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok && out.contains("作成 0 / 更新 0 / 削除 0"), "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn errors_are_reported_with_source_position() {
    let dir = temp_dir("errors");
    assert!(ras(&dir, &["init", "."]).0);
    std::fs::write(
        dir.join("src/main.ras"),
        "export function f(): int {\n    const a = 1;\n    a = 2;\n    return a;\n}\n",
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["build"]);
    assert!(!ok);
    assert!(
        out.contains("error[E0323]") && out.contains("src/main.ras:3:5"),
        "{out}"
    );
    assert!(
        !dir.join("build").exists(),
        "nothing is written when there are errors"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn fmt_check_and_unimplemented_commands() {
    let dir = temp_dir("fmt");
    assert!(ras(&dir, &["init", "."]).0);
    std::fs::write(
        dir.join("src/main.ras"),
        "export function f() {\nmsgBox(\"x\");\n}\n",
    )
    .unwrap();
    let (ok, _) = ras(&dir, &["fmt", "--check"]);
    assert!(!ok);
    assert!(ras(&dir, &["fmt"]).0);
    assert_eq!(
        std::fs::read_to_string(dir.join("src/main.ras")).unwrap(),
        "export function f() {\n    msgBox(\"x\");\n}\n"
    );
    assert!(ras(&dir, &["fmt", "--check"]).0);
    // `--pull` reads the workbook file: without one it says where to give it.
    let (ok, out) = ras(&dir, &["sync", "--pull"]);
    assert!(!ok && out.contains("project.workbook"), "{out}");
    // Live sync needs the workbook open in Excel (and Windows): without it the command says what to do instead.
    let (ok, out) = ras(&dir, &["sync"]);
    assert!(!ok && out.contains("project.workbook"), "{out}");
    let book = temp_dir("sync-closed");
    assert!(ras(&book, &["init", ".", "--workbook", "Book.xlsm"]).0);
    let (ok, out) = ras(&book, &["sync"]);
    assert!(!ok && out.contains("ras pack"), "{out}");
    let _ = std::fs::remove_dir_all(&book);
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn bundled_example_project_builds() {
    let example = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../examples/sales-report");
    let out_dir = temp_dir("example");
    // Work on a copy so that the repository stays clean.
    for sub in ["src", "types", "objects"] {
        std::fs::create_dir_all(out_dir.join(sub)).unwrap();
        for entry in std::fs::read_dir(example.join(sub)).unwrap() {
            let entry = entry.unwrap();
            std::fs::copy(entry.path(), out_dir.join(sub).join(entry.file_name())).unwrap();
        }
    }
    std::fs::copy(example.join("ras.toml"), out_dir.join("ras.toml")).unwrap();
    let (ok, out) = ras(&out_dir, &["build"]);
    assert!(ok, "{out}");
    let bytes = std::fs::read(out_dir.join("build/Report.bas")).unwrap();
    let (text, _, _) = encoding_rs::SHIFT_JIS.decode(&bytes);
    // read loop → one Range read; formula loop → one Range write; the inline helper is expanded
    assert!(
        text.contains("RAS_Read2D(ws.Range(ws.Cells(2, 3), ws.Cells(last, 4)))"),
        "{text}"
    );
    assert!(text.contains(".Formula = ras_buf"), "{text}");
    assert!(text.contains("' @inline nonNegative"), "{text}");
    assert!(out_dir.join("build/Sheet1.doccls").is_file());
    let _ = std::fs::remove_dir_all(&out_dir);
}

#[test]
fn check_fix_rewrites_vba_spellings() {
    let dir = temp_dir("fix");
    assert!(ras(&dir, &["init", "."]).0);
    // Written the way VBA spells it, in a file with a byte-order mark.
    let old = "\u{feff}export function f(ws: Excel.Worksheet) {\n    ws.Cells(1, 1).Value = Application.Name;\n    MsgBox(\"済\");\n}\n";
    std::fs::write(dir.join("src/main.ras"), old).unwrap();
    let (ok, out) = ras(&dir, &["check"]);
    assert!(
        ok && out.contains("warning[W0304]") && out.contains("`cells`"),
        "{out}"
    );
    assert_eq!(
        std::fs::read_to_string(dir.join("src/main.ras")).unwrap(),
        old,
        "`check` alone changes nothing"
    );
    let (ok, out) = ras(&dir, &["check", "--fix"]);
    assert!(
        ok && out.contains("5 箇所を修正しました") && !out.contains("W0304"),
        "{out}"
    );
    assert_eq!(
        std::fs::read_to_string(dir.join("src/main.ras")).unwrap(),
        "\u{feff}export function f(ws: Excel.Worksheet) {\n    ws.cells(1, 1).value = application.name;\n    msgBox(\"済\");\n}\n"
    );
    // The generated VBA is the same either way.
    assert!(ras(&dir, &["build"]).0);
    // (the module is written in the project's code page, not UTF-8)
    let text =
        String::from_utf8_lossy(&std::fs::read(dir.join("build/Main.bas")).unwrap()).to_string();
    assert!(
        text.contains("ws.Cells(1&, 1&).Value = Application.Name") && text.contains("MsgBox \""),
        "{text}"
    );
}

/// `ras form new` / `ras form check` and writing forms with `ras pack` (spec §14.11).
#[test]
fn forms_are_created_checked_and_packed() {
    let dir = temp_dir("forms");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    let (ok, out) = ras(&dir, &["form", "new", "frmInput"]);
    assert!(ok, "{out}");
    let spec_path = dir.join("forms/frmInput.form.json");
    let spec: serde_json::Value =
        serde_json::from_str(&std::fs::read_to_string(&spec_path).unwrap()).unwrap();
    assert_eq!(spec["kind"], "ras.userform");
    assert_eq!(spec["form"]["width"], 240.0);
    // The code-behind is RAS: a new one only holds comments.
    let template = std::fs::read_to_string(dir.join("forms/frmInput.ras")).unwrap();
    assert!(template.lines().all(|l| l.starts_with("//")), "{template}");
    let (ok, out) = ras(&dir, &["form", "new", "frmInput"]);
    assert!(!ok && out.contains("既に存在します"), "{out}");
    let (ok, out) = ras(&dir, &["form", "new", "1bad"]);
    assert!(!ok, "{out}");

    // Validation errors point into the file.
    let mut broken = spec.clone();
    broken["controls"] =
        serde_json::json!([{ "id": "a", "name": "txtA", "type": "TextBox", "colour": 1 }]);
    std::fs::write(&spec_path, serde_json::to_string_pretty(&broken).unwrap()).unwrap();
    let (ok, out) = ras(&dir, &["form", "check"]);
    assert!(
        !ok && out.contains("error[UFV001]") && out.contains("forms/frmInput.form.json:"),
        "{out}"
    );
    let (ok, out) = ras(&dir, &["check"]);
    assert!(!ok && out.contains("UFV001"), "{out}");
    // As JSON, the same shape as the compiler's diagnostics.
    let (ok, out) = ras(&dir, &["check", "--message-format", "json"]);
    let line = out
        .lines()
        .find(|l| l.contains("UFV001"))
        .unwrap_or_else(|| panic!("{out}"));
    let v: serde_json::Value = serde_json::from_str(line).unwrap();
    assert!(!ok);
    assert_eq!(v["type"], "diagnostic");
    assert_eq!(v["severity"], "error");
    assert_eq!(v["file"], "forms/frmInput.form.json");
    assert!(v["range"]["start"]["line"].as_u64().unwrap() > 1, "{v}");
    let (ok, out) = ras(&dir, &["build"]);
    assert!(!ok && out.contains("UFV001"), "{out}");

    let mut good = spec.clone();
    good["form"]["caption"] = "入力".into();
    good["controls"] = serde_json::json!([
        { "id": "name", "name": "txtName", "type": "TextBox", "left": 12, "top": 12 },
        { "id": "ok", "name": "btnOK", "type": "CommandButton", "caption": "OK", "left": 12, "top": 40 }
    ]);
    std::fs::write(&spec_path, serde_json::to_string_pretty(&good).unwrap()).unwrap();
    // Errors in the code-behind are compile errors of the project.
    std::fs::write(
        dir.join("forms/frmInput.ras"),
        "@on(\"btnOK.Click\")\nfunction ok() {\n    this.txtNone.text = \"\";\n}\n",
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["form", "check"]);
    assert!(!ok && out.contains("forms/frmInput.ras:3:"), "{out}");
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(!ok && out.contains("forms/frmInput.ras:3:"), "{out}");
    std::fs::write(
        dir.join("forms/frmInput.ras"),
        "@on(\"btnOK.Click\")\nfunction ok() {\n    unload(this);\n}\n",
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["form", "check"]);
    assert!(ok, "{out}");
    let (ok, out) = ras(&dir, &["check"]);
    assert!(ok, "{out}");
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        ok && out.contains("作成 0 / 更新 0 / 削除 0"),
        "second pack must be a no-op: {out}"
    );

    let book = ras_ovba::unpack(&dir.join("Book.xlsm")).unwrap();
    let project = book.project.expect("VBA project");
    let form = project
        .modules
        .iter()
        .find(|m| m.name == "frmInput")
        .expect("form module");
    assert_eq!(form.kind, ras_ovba::ModuleKind::Form);
    let code: Vec<&str> = form
        .source
        .split("\r\n")
        .skip_while(|l| l.starts_with("Attribute "))
        .collect();
    assert!(
        code[0].starts_with("' RAS-FORM forms/frmInput.form.json design=")
            && code[0].contains(" code="),
        "{}",
        form.source
    );
    assert!(
        form.source.contains("Private Sub btnOK_Click()\r\n"),
        "{}",
        form.source
    );
    assert!(form.source.contains("Unload Me\r\n"), "{}", form.source);
    assert!(
        !dir.join("build/frmInput.frmcode").exists(),
        "forms are not build products"
    );

    // Changing the design updates the form; unpack leaves generated forms alone.
    good["form"]["width"] = 300.into();
    std::fs::write(&spec_path, serde_json::to_string_pretty(&good).unwrap()).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok && out.contains("更新 1"), "{out}");
    let (ok, out) = ras(&dir, &["unpack"]);
    assert!(ok, "{out}");
    assert!(!dir.join("vba/frmInput.frm").exists());

    // A form of the same name made in the VBE is not replaced without --overwrite.
    let other = temp_dir("forms-handmade");
    let (ok, out) = ras(&other, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    let mut hand_made = ras_form::FormSpec::new_form("frmInput");
    hand_made.form.caption = Some("VBE".into());
    let designer = ras_form::compile(&hand_made, 932).unwrap();
    ras_ovba::pack(&ras_ovba::PackRequest {
        book: other.join("Book.xlsm"),
        codepage: 932,
        forms: vec![ras_ovba::UserForm {
            name: "frmInput".into(),
            code: "Sub Old()\r\nEnd Sub\r\n".into(),
            streams: designer.streams,
            storages: designer.storages,
        }],
        ..Default::default()
    })
    .unwrap();
    std::fs::create_dir_all(other.join("forms")).unwrap();
    std::fs::copy(&spec_path, other.join("forms/frmInput.form.json")).unwrap();
    let (ok, out) = ras(&other, &["pack"]);
    assert!(
        !ok && out.contains("frmInput") && out.contains("--overwrite"),
        "{out}"
    );
    let (ok, out) = ras(&other, &["pack", "--overwrite"]);
    assert!(ok, "{out}");

    let _ = std::fs::remove_dir_all(&dir);
    let _ = std::fs::remove_dir_all(&other);
}

/// A 2×2 bitmap, 24 bits per pixel.
fn tiny_bmp() -> Vec<u8> {
    let mut data = vec![0u8; 54 + 16];
    data[..2].copy_from_slice(b"BM");
    data[2..6].copy_from_slice(&70u32.to_le_bytes());
    data[10..14].copy_from_slice(&54u32.to_le_bytes());
    data[14..18].copy_from_slice(&40u32.to_le_bytes());
    data[18..22].copy_from_slice(&2i32.to_le_bytes());
    data[22..26].copy_from_slice(&2i32.to_le_bytes());
    data[26..28].copy_from_slice(&1u16.to_le_bytes());
    data[28..30].copy_from_slice(&24u16.to_le_bytes());
    data[54..].copy_from_slice(&[0, 0, 255, 0, 255, 0, 0, 0, 255, 0, 0, 255, 255, 255, 0, 0]);
    data
}

/// Pictures and list items are written by `ras pack`, and `ras form pull` takes a form back
/// out of the workbook (spec §14.11).
#[test]
fn form_pictures_lists_and_pull() {
    let dir = temp_dir("forms-pull");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    std::fs::create_dir_all(dir.join("forms/assets")).unwrap();
    std::fs::write(dir.join("forms/assets/logo.bmp"), tiny_bmp()).unwrap();
    let spec = serde_json::json!({
        "schemaVersion": 1, "kind": "ras.userform", "basis": "designer",
        "form": { "name": "frmOrder", "caption": "注文", "width": 240, "height": 180 },
        "controls": [
            { "id": "logo", "name": "imgLogo", "type": "Image", "left": 6, "top": 6, "width": 32, "height": 32, "picture": { "path": "forms/assets/logo.bmp" }, "pictureSizeMode": 3 },
            { "id": "kind", "name": "cboKind", "type": "ComboBox", "left": 48, "top": 6, "list": ["通常", "お急ぎ"], "selectedIndex": 0 },
            { "id": "items", "name": "lstItems", "type": "ListBox", "left": 6, "top": 48, "list": ["A", "B", "C"] },
            { "id": "note", "name": "txtNote", "type": "TextBox", "left": 6, "top": 130, "tag": "note", "controlTipText": "備考" }
        ]
    });
    let spec_path = dir.join("forms/frmOrder.form.json");
    std::fs::write(&spec_path, serde_json::to_string_pretty(&spec).unwrap()).unwrap();
    let hand =
        "@on(\"UserForm.Initialize\")\nfunction init() {\n    this.txtNote.text = \"\";\n}\n";
    std::fs::write(dir.join("forms/frmOrder.ras"), hand).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(
        !out.contains("UFV013"),
        "list and tag are supported fields: {out}"
    );

    // The picture is in the designer storage, the list items in the code.
    let book = dir.join("Book.xlsm");
    let stored = ras_ovba::unpack_user_forms(&book).unwrap();
    let form = stored
        .iter()
        .find(|f| f.name == "frmOrder")
        .expect("the form");
    let bmp = tiny_bmp();
    assert!(
        form.streams["o"]
            .windows(bmp.len())
            .any(|w| w == bmp.as_slice()),
        "picture not stored"
    );
    assert!(form.code.contains("Private Sub RAS_FormInit()\n    If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth\n    If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight\n    With Me.cboKind\n        .AddItem \"通常\"\n        .AddItem \"お急ぎ\"\n        .ListIndex = 0\n    End With\n"), "{}", form.code);
    assert!(
        form.code
            .contains("Private Sub UserForm_Initialize()\n    RAS_FormInit '--- RAS ---\n"),
        "{}",
        form.code
    );
    assert!(
        form.code.contains("Me.txtNote.Text = \"\""),
        "{}",
        form.code
    );

    // A selection has to name an item; a broken picture is an error that points into the file.
    let mut bad = spec.clone();
    bad["controls"][1]["selectedIndex"] = 5.into();
    std::fs::write(&spec_path, serde_json::to_string_pretty(&bad).unwrap()).unwrap();
    let (ok, out) = ras(&dir, &["form", "check"]);
    assert!(!ok && out.contains("error[UFV020]"), "{out}");
    let mut bad = spec.clone();
    bad["controls"][0]["picture"]["path"] = "forms/assets/missing.bmp".into();
    std::fs::write(&spec_path, serde_json::to_string_pretty(&bad).unwrap()).unwrap();
    let (ok, out) = ras(&dir, &["form", "check"]);
    assert!(
        !ok && out.contains("missing.bmp") && out.contains("forms/frmOrder.form.json:"),
        "{out}"
    );
    std::fs::write(&spec_path, serde_json::to_string_pretty(&spec).unwrap()).unwrap();

    // Pull into an empty project: design, code-behind and picture come back.
    let other = temp_dir("forms-pull-target");
    let (ok, out) = ras(&other, &["init", "."]);
    assert!(ok, "{out}");
    let book_arg = book.to_string_lossy().to_string();
    let (ok, out) = ras(&other, &["form", "pull", "--book", &book_arg]);
    assert!(
        ok && out.contains("frmOrder") && out.contains("1 個を forms/ に取り出しました"),
        "{out}"
    );
    // The code comes back as RAS: the generated event procedure becomes the handler again.
    let pulled_code = std::fs::read_to_string(other.join("forms/frmOrder.ras")).unwrap();
    assert!(
        pulled_code.contains(
            "@on(\"UserForm.Initialize\")\nfunction init() {\n    this.txtNote.text = \"\";\n}\n"
        ),
        "{pulled_code}"
    );
    assert_eq!(
        std::fs::read(other.join("forms/assets/frmOrder.imgLogo.bmp")).unwrap(),
        bmp
    );
    let pulled: serde_json::Value = serde_json::from_str(
        &std::fs::read_to_string(other.join("forms/frmOrder.form.json")).unwrap(),
    )
    .unwrap();
    assert_eq!(pulled["form"]["caption"], "注文");
    assert_eq!(
        pulled["controls"][0]["picture"]["path"],
        "forms/assets/frmOrder.imgLogo.bmp"
    );
    assert_eq!(pulled["controls"][0]["pictureSizeMode"], 3);
    assert_eq!(pulled["controls"][3]["tag"], "note");
    assert_eq!(pulled["controls"][3]["controlTipText"], "備考");
    assert!(
        pulled["controls"][1].get("list").is_none(),
        "list items are not stored in the workbook"
    );
    let (ok, out) = ras(&other, &["form", "check"]);
    assert!(ok, "the pulled form is a valid form: {out}");

    // Existing files stay unless --force is given; unknown names are reported.
    let (ok, out) = ras(&other, &["form", "pull", "frmOrder", "--book", &book_arg]);
    assert!(
        ok && out.contains("既にあるため") && out.contains("0 個を forms/ に取り出しました"),
        "{out}"
    );
    let (ok, out) = ras(&other, &["form", "pull", "frmNone", "--book", &book_arg]);
    assert!(
        !ok && out.contains("frmNone") && out.contains("frmOrder"),
        "{out}"
    );

    // Pulling over the project the form came from keeps the list items.
    let (ok, out) = ras(&dir, &["form", "pull", "--force"]);
    assert!(ok, "{out}");
    let again: serde_json::Value =
        serde_json::from_str(&std::fs::read_to_string(&spec_path).unwrap()).unwrap();
    assert_eq!(
        again["controls"][1]["list"],
        serde_json::json!(["通常", "お急ぎ"])
    );
    assert_eq!(again["controls"][1]["selectedIndex"], 0);
    assert_eq!(
        again["controls"][0]["picture"]["path"],
        "forms/assets/logo.bmp"
    );
    // The code-behind the form was compiled from stays as it is.
    assert!(out.contains("既存の forms/frmOrder.ras"), "{out}");
    assert_eq!(
        std::fs::read_to_string(dir.join("forms/frmOrder.ras")).unwrap(),
        hand
    );
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(
        ok && out.contains("作成 0 / 更新 0 / 削除 0"),
        "pulling a generated form back changes nothing: {out}"
    );

    let _ = std::fs::remove_dir_all(&dir);
    let _ = std::fs::remove_dir_all(&other);
}

/// `[[shared]]` (spec §15.2.1): modules of folders outside the project, shared by several
/// projects, are built and packed as files of `src/`, and reported where they are on disk.
#[test]
fn shared_modules_are_built_and_packed() {
    let base = temp_dir("shared");
    let dir = base.join("checker");
    std::fs::create_dir_all(&dir).unwrap();
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    // Used by every project, mounted at src/ (the default): `import "src/str"`.
    std::fs::create_dir_all(base.join("common/lib")).unwrap();
    std::fs::write(
        base.join("common/str.ras"),
        "export function padLeft(s: string, n: int): string {\n    return s.padStart(n, \"0\");\n}\n",
    )
    .unwrap();
    std::fs::write(
        base.join("common/lib/num.ras"),
        "import { padLeft } from \"src/str\";\n\nexport function code(n: int): string {\n    return padLeft(cStr(n), 4);\n}\n",
    )
    .unwrap();
    // Used by the projects of one form, mounted at src/form2e.
    std::fs::create_dir_all(base.join("form2e")).unwrap();
    std::fs::write(
        base.join("form2e/layout.ras"),
        "import { code } from \"src/lib/num\";\n\nexport function header(): string {\n    return code(7);\n}\n",
    )
    .unwrap();
    let toml = std::fs::read_to_string(dir.join("ras.toml")).unwrap();
    std::fs::write(
        dir.join("ras.toml"),
        format!("{toml}\n[[shared]]\npath = \"../common\"\n\n[[shared]]\npath = \"../form2e\"\ninto = \"src/form2e\"\n"),
    )
    .unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        "import { header } from \"src/form2e/layout\";\n\n@macro\nexport function run() {\n    Sheet1.range(\"A1\").value = header() + Str.padLeft(\"1\", 2);\n}\n",
    )
    .unwrap();

    let (ok, out) = ras(&dir, &["check"]);
    assert!(ok, "{out}");
    let (ok, out) = ras(&dir, &["build"]);
    assert!(ok, "{out}");
    // `Str` is a function of VBA: the module is `Str_`.
    for module in ["Main", "Str_", "Num", "Layout"] {
        assert!(
            dir.join(format!("build/{module}.bas")).is_file(),
            "{module}"
        );
    }
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    // The shared modules in the workbook are the project's: nothing to take over or update.
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(out.contains("作成 0 / 更新 0 / 削除 0"), "{out}");
    assert!(!dir.join("src/str.ras").exists() && !dir.join("src/Str.ras").exists());

    // An error in a shared module is told at the file in the shared folder.
    std::fs::write(
        base.join("form2e/layout.ras"),
        "export function header(): string {\n    return nothing();\n}\n",
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["check"]);
    assert!(!ok);
    assert!(out.contains("../form2e/layout.ras:2:12"), "{out}");
    let (_, out) = ras(&dir, &["check", "--message-format", "json"]);
    assert!(out.contains("\"file\":\"../form2e/layout.ras\""), "{out}");

    // A file of the project at the same place as a shared one: the module names collide.
    std::fs::write(
        base.join("form2e/layout.ras"),
        "export function header(): string {\n    return \"\";\n}\n",
    )
    .unwrap();
    std::fs::write(dir.join("src/str.ras"), "export function other() {}\n").unwrap();
    let (ok, out) = ras(&dir, &["check"]);
    assert!(!ok, "{out}");
    std::fs::remove_file(dir.join("src/str.ras")).unwrap();

    // A folder that is not there, and a place outside src/.
    std::fs::write(
        dir.join("ras.toml"),
        format!("{toml}\n[[shared]]\npath = \"../nowhere\"\n"),
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["check"]);
    assert!(!ok);
    assert!(out.contains("共有するモジュールのフォルダー"), "{out}");
    std::fs::write(
        dir.join("ras.toml"),
        format!("{toml}\n[[shared]]\npath = \"../common\"\ninto = \"objects\"\n"),
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["check"]);
    assert!(!ok);
    assert!(
        out.contains("shared.into = \"objects\" は指定できません"),
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&base);
}

/// `ras project rename`: ras.toml, the workbook file and the folder, together.
#[test]
fn project_rename_changes_the_name_the_workbook_and_the_folder() {
    let base = temp_dir("rename");
    let dir = base.join("old");
    std::fs::create_dir_all(&dir).unwrap();
    assert!(ras(&dir, &["init", ".", "--workbook", "Old.xlsm"]).0);
    std::fs::write(
        dir.join("src/main.ras"),
        "export function f() {\n    workbooks(\"Old.xlsm\").activate();\n}\n",
    )
    .unwrap();

    let (ok, out) = ras(&dir, &["project", "rename", "売上 集計", "--dry-run"]);
    assert!(ok, "{out}");
    assert!(
        out.contains("ブック: Old.xlsm → 売上 集計.xlsm") && out.contains("何も変えていません"),
        "{out}"
    );
    assert!(dir.join("Old.xlsm").is_file());

    let (ok, out) = ras(&dir, &["project", "rename", "売上 集計"]);
    assert!(ok, "{out}");
    assert!(out.contains("src/main.ras:2:"), "{out}");
    let moved = base.join("売上 集計");
    assert!(!dir.exists() && moved.join("売上 集計.xlsm").is_file());
    let toml = std::fs::read_to_string(moved.join("ras.toml")).unwrap();
    assert!(
        toml.contains("name = \"売上集計\"\nworkbook = \"売上 集計.xlsm\"\n"),
        "{toml}"
    );
    let (ok, out) = ras(&moved, &["check"]);
    assert!(ok, "{out}");

    // The folder kept; a name that is taken.
    let (ok, out) = ras(&moved, &["project", "rename", "新", "--keep-folder"]);
    assert!(ok, "{out}");
    assert!(moved.join("新.xlsm").is_file());
    std::fs::create_dir_all(base.join("other")).unwrap();
    let (ok, out) = ras(&moved, &["project", "rename", "other"]);
    assert!(!ok && out.contains("既にあります"), "{out}");
    assert!(moved.join("新.xlsm").is_file(), "nothing changed");
    let (ok, out) = ras(&moved, &["project", "rename", "a/b"]);
    assert!(!ok, "{out}");
    let _ = std::fs::remove_dir_all(&base);
}

#[test]
fn ribbon_xml_is_packed_into_the_workbook_and_unpacked_from_it() {
    let dir = temp_dir("ribbon");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    std::fs::write(
        dir.join("src/main.ras"),
        "@ribbon\nfunction onLoad(ribbon: Office.IRibbonUI) {\n}\n\n@ribbon\nfunction onRun(control: Office.IRibbonControl) {\n    ribbonUI().invalidate();\n}\n\n@ribbon\nfunction getLabel(control: Office.IRibbonControl): string {\n    return control.id;\n}\n",
    )
    .unwrap();
    let ribbon = r#"<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="onLoad">
  <ribbon><tabs><tab id="t" label="RAS"><group id="g" label="G">
    <button id="b1" getLabel="getLabel" onAction="Main.onRun"/>
    <button id="b2" label="2" onAction="missing" getEnabled="onRun"/>
  </group></tab></tabs></ribbon>
</customUI>
"#;
    std::fs::write(dir.join("ribbon.xml"), ribbon).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    // Callbacks that are no `@ribbon` function, or of the other kind, are warned about.
    assert!(out.contains("onAction=\"missing\""), "{out}");
    assert!(out.contains("getEnabled=\"onRun\""), "{out}");
    assert!(!out.contains("getLabel=\"getLabel\""), "{out}");
    assert!(!out.contains("onAction=\"Main.onRun\""), "{out}");
    assert_eq!(
        ras_ovba::workbook_custom_ui(&dir.join("Book.xlsm"))
            .unwrap()
            .as_deref(),
        Some(ribbon)
    );
    // Written once: the second pack leaves the workbook as it is.
    let before = std::fs::read(dir.join("Book.xlsm")).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert_eq!(std::fs::read(dir.join("Book.xlsm")).unwrap(), before);

    // A ribbon of Office 2007 replaces that of Office 2010.
    let old = ribbon.replace("2009/07/customui", "2006/01/customui");
    std::fs::write(dir.join("ribbon.xml"), &old).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert_eq!(
        ras_ovba::workbook_custom_ui(&dir.join("Book.xlsm"))
            .unwrap()
            .as_deref(),
        Some(old.as_str())
    );

    // `ras unpack` takes the ribbon of the workbook into a project without one.
    std::fs::remove_file(dir.join("ribbon.xml")).unwrap();
    let (ok, out) = ras(&dir, &["unpack"]);
    assert!(ok, "{out}");
    assert_eq!(
        std::fs::read_to_string(dir.join("ribbon.xml")).unwrap(),
        old
    );

    // Not a ribbon: an error, and nothing written.
    std::fs::write(dir.join("ribbon.xml"), "<ribbon/>").unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(!ok, "{out}");
    assert!(out.contains("customUI"), "{out}");
}

#[test]
fn typegen_writes_type_definitions_that_a_project_uses_late_bound() {
    let dir = temp_dir("typegen");
    let (ok, out) = ras(&dir, &["init", "."]);
    assert!(ok, "{out}");
    let fixtures = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/typelib");
    let tlb = fixtures.join("TestComServer.tlb");
    let (ok, out) = ras(&dir, &["typegen", tlb.to_str().unwrap()]);
    assert!(ok, "{out}");
    let d_ras = std::fs::read_to_string(dir.join("types/TestComServerLib.d.ras")).unwrap();
    for expected in [
        "declare namespace TestComServerLib {",
        "    interface ITestComServer {",
        "        /** returns the id of the server */\n        readonly id: int;",
        "        name: string;",
        "        eval(what: string): any;",
        "        /** @param value default 32.78 */\n        do_cy(value?: currency): void;",
        "        MixedInOut(a: int, byref b: int, c: int, byref d: int): void;",
        "     * @progId TestComServerLib.TestComServer\n     */\n    interface TestComServer extends ITestComServer {",
        "Events: ITestComServerEvents",
    ] {
        assert!(d_ras.contains(expected), "{expected}\n---\n{d_ras}");
    }
    // A dispinterface; `--stdout` and `-o`.
    let disp = fixtures.join("TestDispServer.tlb");
    let (ok, out) = ras(&dir, &["typegen", disp.to_str().unwrap(), "--stdout"]);
    assert!(ok, "{out}");
    assert!(out.contains("    interface DTestDispServer {\n        /** the id of the server */\n        readonly id: int;"), "{out}");
    assert!(!dir.join("types/TestDispServerLib.d.ras").exists());
    let mylib = fixtures.join("mylib.tlb");
    let (ok, out) = ras(
        &dir,
        &["typegen", mylib.to_str().unwrap(), "-o", "types/my.d.ras"],
    );
    assert!(ok, "{out}");
    let my = std::fs::read_to_string(dir.join("types/my.d.ras")).unwrap();
    assert!(
        my.contains("    interface IMyInterface {\n        Name: string;"),
        "{my}"
    );

    std::fs::write(
        dir.join("src/main.ras"),
        "export function run() {\n    const s = new TestComServerLib.TestComServer();\n    s.name = \"x\";\n    let b = 0;\n    let d = 0;\n    s.MixedInOut(1, b, 2, d);\n    const t: TestLib.MyServer = createObject(\"TestLib.MyServer\");\n    debug.print(s.eval(\"1\"), s.id, t.Name, b, d);\n}\n",
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["build"]);
    assert!(ok, "{out}");
    let bas = std::fs::read_to_string(dir.join("build/Main.bas")).unwrap();
    for expected in [
        "Dim s As Object",
        "Set s = CreateObject(\"TestComServerLib.TestComServer\")",
        "s.MixedInOut 1&, b, 2&, d",
        "Set t = CreateObject(\"TestLib.MyServer\")",
    ] {
        assert!(bas.contains(expected), "{expected}\n---\n{bas}");
    }

    // Not a type library.
    std::fs::write(dir.join("x.tlb"), "hello").unwrap();
    let (ok, out) = ras(&dir, &["typegen", "x.tlb"]);
    assert!(!ok, "{out}");
    assert!(out.contains("not a type library"), "{out}");
}

#[test]
fn unmanaged_modules_of_vba_are_written_back_and_pulled() {
    let dir = temp_dir("unmanaged");
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    let toml = std::fs::read_to_string(dir.join("ras.toml")).unwrap();
    let toml = if toml.contains("pull-unmanaged") {
        toml.replace("pull-unmanaged = true", "pull-unmanaged = false")
    } else {
        format!("{toml}\n[sync]\npull-unmanaged = false\n")
    };
    std::fs::write(dir.join("ras.toml"), toml).unwrap();
    std::fs::create_dir_all(dir.join("vba")).unwrap();
    let legacy = "Attribute VB_Name = \"Legacy\"\nOption Explicit\n\nPublic Function Tax(ByVal price As Long) As Double\n    Tax = price * 0.1\nEnd Function\n";
    std::fs::write(dir.join("vba/Legacy.bas"), legacy).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        "import { Tax } from \"vba:Legacy\";\n\nexport function f(): double {\n    return Tax(100);\n}\n",
    )
    .unwrap();
    let book = dir.join("Book.xlsm");
    let source = |name: &str| -> Option<String> {
        ras_ovba::unpack(&book)
            .unwrap()
            .project?
            .modules
            .into_iter()
            .find(|m| m.name == name)
            .map(|m| m.source.replace("\r\n", "\n"))
    };
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(source("Legacy").unwrap().contains("Tax = price * 0.1"));
    assert!(source("Main").unwrap().contains("Legacy.Tax(100&)"));

    // Changed in the workbook only (as in the VBE): not written over, taken by `--pull`.
    let edit = |text: &str| {
        let req = ras_ovba::PackRequest {
            book: book.clone(),
            modules: vec![ras_ovba::VbaModule {
                name: "Legacy".into(),
                kind: ras_ovba::ModuleKind::Standard,
                source: text.replace('\n', "\r\n"),
            }],
            ..Default::default()
        };
        ras_ovba::pack(&req).unwrap();
    };
    edit(&legacy.replace("0.1", "0.08"));
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(out.contains("ras sync --pull"), "{out}");
    assert!(source("Legacy").unwrap().contains("0.08"));
    let (ok, out) = ras(&dir, &["sync", "--pull"]);
    assert!(ok, "{out}");
    let pulled = std::fs::read_to_string(dir.join("vba/Legacy.bas")).unwrap();
    assert!(pulled.contains("0.08"), "{pulled}");

    // Changed in vba/ only: written by `ras pack`, kept by `--pull`.
    std::fs::write(dir.join("vba/Legacy.bas"), pulled.replace("0.08", "0.1")).unwrap();
    let (ok, out) = ras(&dir, &["sync", "--pull"]);
    assert!(ok, "{out}");
    assert!(std::fs::read_to_string(dir.join("vba/Legacy.bas"))
        .unwrap()
        .contains("0.1"));
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(source("Legacy").unwrap().contains("price * 0.1"));

    // Changed on both sides: an error, until `--overwrite`.
    edit(&legacy.replace("0.1", "0.2"));
    std::fs::write(dir.join("vba/Legacy.bas"), legacy.replace("0.1", "0.3")).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(!ok, "{out}");
    assert!(out.contains("Legacy"), "{out}");
    let (ok, out) = ras(&dir, &["sync", "--pull"]);
    assert!(!ok, "{out}");
    let (ok, out) = ras(&dir, &["pack", "--overwrite"]);
    assert!(ok, "{out}");
    assert!(source("Legacy").unwrap().contains("0.3"));
}

#[cfg(not(windows))]
#[test]
fn setup_and_pack_via_excel_need_windows() {
    let dir = temp_dir("via-excel");
    assert!(ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]).0);
    let (ok, out) = ras(&dir, &["setup", "--check"]);
    assert!(!ok && out.contains("Windows"), "{out}");
    let (ok, out) = ras(&dir, &["pack", "--via-excel"]);
    assert!(!ok && out.contains("Windows"), "{out}");
    // Nothing was written into the workbook.
    let (ok, out) = ras(&dir, &["pack", "--via-excel", "--convert"]);
    assert!(!ok && out.contains("--convert"), "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn pack_web_embeds_the_sources_and_unpack_web_takes_them_out() {
    let base = temp_dir("web");
    let dir = base.join("proj");
    std::fs::create_dir_all(&dir).unwrap();
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    std::fs::write(
        dir.join("src/report.ras"),
        "/** 日本語の説明。 */\nexport function fill() {\n    Sheet1.cells(1, 1).value = 2;\n}\n",
    )
    .unwrap();
    std::fs::create_dir_all(dir.join("test")).unwrap();
    std::fs::write(
        dir.join("test/report.test.ras"),
        "import { fill } from \"src/report\";\ntest(\"fill\", () => {\n    fill();\n});\n",
    )
    .unwrap();
    let book = dir.join("Book.xlsm");

    let (ok, out) = ras(&dir, &["pack", "--web"]);
    assert!(ok, "{out}");
    assert!(
        out.contains("RAS on web 用に、ソースをブックに埋め込みました"),
        "{out}"
    );
    let bytes = std::fs::read(&book).unwrap();
    let embedded = ras_plan_read(&bytes);
    let paths: Vec<&str> = embedded.0.iter().map(|(p, _)| p.as_str()).collect();
    assert!(paths.contains(&"ras.toml"), "{paths:?}");
    assert!(paths.contains(&"src/report.ras"), "{paths:?}");
    assert!(!paths.iter().any(|p| p.starts_with("test/")), "{paths:?}");
    let toml =
        String::from_utf8_lossy(&embedded.0.iter().find(|(p, _)| p == "ras.toml").unwrap().1)
            .into_owned();
    assert!(!toml.contains("workbook"), "{toml}");
    // The manifest records the modules just written.
    assert!(
        embedded.1["modules"]["Report"].is_string(),
        "{}",
        embedded.1
    );
    // The VBA is what it would be without --web.
    let vba = ras_ovba::unpack(&book).unwrap().project.unwrap();
    assert!(vba.modules.iter().any(|m| m.name == "Report"));

    // The same sources again: the workbook does not change.
    let (ok, out) = ras(&dir, &["pack", "--web"]);
    assert!(ok, "{out}");
    assert!(!out.contains("埋め込みました"), "{out}");
    assert_eq!(std::fs::read(&book).unwrap(), bytes);

    // `ras unpack --web` gives back a project that builds.
    let out_dir = base.join("restored");
    let (ok, out) = ras(
        &dir,
        &["unpack", "--web", "--out", out_dir.to_str().unwrap()],
    );
    assert!(ok, "{out}");
    assert_eq!(
        std::fs::read_to_string(out_dir.join("src/report.ras")).unwrap(),
        std::fs::read_to_string(dir.join("src/report.ras")).unwrap()
    );
    let restored = std::fs::read_to_string(out_dir.join("ras.toml")).unwrap();
    // Relative to the extracted project (not Windows' `\\?\C:\…`).
    assert!(
        restored.contains("workbook = \"../proj/Book.xlsm\""),
        "{restored}"
    );
    let (ok, out) = ras(&out_dir, &["check"]);
    assert!(ok, "{out}");
    // Not over files that are there.
    let (ok, out) = ras(
        &dir,
        &["unpack", "--web", "--out", out_dir.to_str().unwrap()],
    );
    assert!(!ok, "{out}");

    // Without --web the sources are taken away, unless `[pack] web = true`.
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(out.contains("取り除きました"), "{out}");
    assert!(ras_ovba::read_web(&std::fs::read(&book).unwrap())
        .unwrap()
        .is_none());
    let toml = std::fs::read_to_string(dir.join("ras.toml")).unwrap();
    let toml = if toml.contains("[pack]\n") {
        toml.replacen("[pack]\n", "[pack]\nweb = true\n", 1)
    } else {
        format!("{toml}\n[pack]\nweb = true\n")
    };
    std::fs::write(dir.join("ras.toml"), toml).unwrap();
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    assert!(ras_ovba::read_web(&std::fs::read(&book).unwrap())
        .unwrap()
        .is_some());
    let (ok, out) = ras(&dir, &["pack", "--no-web"]);
    assert!(ok, "{out}");
    assert!(ras_ovba::read_web(&std::fs::read(&book).unwrap())
        .unwrap()
        .is_none());
    let (ok, out) = ras(&dir, &["unpack", "--web"]);
    assert!(!ok, "{out}");
    assert!(out.contains("埋め込まれていません"), "{out}");
}

#[test]
fn pack_web_records_the_document_modules_it_leaves_as_they_are() {
    let base = temp_dir("web-documents");
    let dir = base.join("proj");
    std::fs::create_dir_all(&dir).unwrap();
    let (ok, out) = ras(&dir, &["init", ".", "--workbook", "Book.xlsm"]);
    assert!(ok, "{out}");
    std::fs::create_dir_all(dir.join("objects")).unwrap();
    std::fs::write(
        dir.join("objects/Sheet1.ras"),
        "@on(\"Worksheet.Activate\")\nfunction activated() {\n    this.cells(1, 1).value = 1;\n}\n",
    )
    .unwrap();
    std::fs::write(
        dir.join("src/report.ras"),
        "export function fill() {\n    Sheet1.cells(1, 1).value = 2;\n}\n",
    )
    .unwrap();
    let book = dir.join("Book.xlsm");
    let (ok, out) = ras(&dir, &["pack"]);
    assert!(ok, "{out}");
    // Only a standard module changes: the sheet's module is left as it was.
    std::fs::write(
        dir.join("src/report.ras"),
        "export function fill() {\n    Sheet1.cells(1, 1).value = 3;\n}\n",
    )
    .unwrap();
    let (ok, out) = ras(&dir, &["pack", "--web"]);
    assert!(ok, "{out}");
    let bytes = std::fs::read(&book).unwrap();
    let (_, manifest) = ras_plan_read(&bytes);
    assert!(manifest["modules"]["Sheet1"].is_string(), "{manifest}");
    let unpacked = ras_ovba::unpack(&book).unwrap();
    let f = ras_plan::web::freshness(&manifest, &unpacked);
    assert_eq!(f["fresh"], true, "{f}");
    assert_eq!(f["stale"], serde_json::json!([]), "{f}");
    let _ = std::fs::remove_dir_all(&base);
}

/// The files and the manifest embedded in a workbook.
fn ras_plan_read(bytes: &[u8]) -> (Vec<(String, Vec<u8>)>, serde_json::Value) {
    let embed = ras_ovba::read_web(bytes).unwrap().expect("embedded");
    assert!(embed.intact);
    let mut files = ras_ovba::read_web_archive(&embed.archive).unwrap();
    let i = files
        .iter()
        .position(|(p, _)| p == "manifest.json")
        .expect("manifest");
    let manifest = serde_json::from_slice(&files.remove(i).1).unwrap();
    (files, manifest)
}
