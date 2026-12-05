//! The bundled libraries in a project for a code page other than Japanese (`[target] codepage =
//! 1252`): the text they put in the workbook (dialog captions, validation and error messages) is
//! the English of each `__l("日本語", "English")`.

#![allow(clippy::field_reassign_with_default)]

use std::path::PathBuf;

use ras_compiler::{analyze, build, BuildOptions, Config, ModuleKind, SourceInput};

const MAIN: &str = r#"import { Dialog, Progress } from "dialog";
import * as json from "json";
import * as z from "validation";

export function ask(): int {
    const d = new Dialog("Input");
    const name = d.text("Name").rule(z.int());
    if (!d.ok()) return -1;
    console.log(name.text);
    const p = new Progress("Working");
    p.close();
    const v = json.parse("{\"a\": [1, 2]}");
    console.log(json.stringify(v));
    return 0;
}
"#;

fn compile(codepage: u16) -> Vec<ras_compiler::OutputFile> {
    let mut config = Config::default();
    config.target.codepage = codepage;
    let prog = analyze(
        vec![SourceInput {
            path: PathBuf::from("src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: MAIN.into(),
        }],
        config,
        Default::default(),
    );
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {:?}: {}", d.code, d.module, d.message))
        .collect();
    assert!(errors.is_empty(), "{errors:#?}");
    build(&prog, &BuildOptions::default()).files
}

fn japanese(c: char) -> bool {
    matches!(c, '\u{3000}'..='\u{30ff}' | '\u{3400}'..='\u{9fff}' | '\u{ff00}'..='\u{ffef}')
}

fn all_code(files: &[ras_compiler::OutputFile]) -> String {
    files
        .iter()
        .map(|f| format!("' ==== {}\n{}\n", f.name, f.code))
        .collect()
}

#[test]
fn libraries_write_english_for_a_western_code_page() {
    let files = compile(1252);
    let code = all_code(&files);
    for english in [
        "\"Cancel\"",
        "Canceling",
        "Enter an integer",
        "Invalid JSON syntax: ",
        "Missing , or ] after an array value",
    ] {
        assert!(code.contains(english), "no {english}:\n{code}");
    }
    let lines: Vec<&str> = code.lines().filter(|l| l.chars().any(japanese)).collect();
    assert!(
        lines.is_empty(),
        "Japanese in the VBA:\n{}",
        lines.join("\n")
    );
}

#[test]
fn libraries_write_japanese_for_the_japanese_code_page() {
    let code = all_code(&compile(932));
    for japanese in [
        "\"キャンセル\"",
        "中止中",
        "整数で入力してください",
        "JSON の構文が正しくありません: ",
    ] {
        assert!(code.contains(japanese), "no {japanese}:\n{code}");
    }
    assert!(!code.contains("Enter an integer"), "{code}");
}
