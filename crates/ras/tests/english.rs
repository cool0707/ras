//! The `ras` binary with `RAS_LANG=en`: its own messages, `--help` and `ras explain` are English.

use std::path::{Path, PathBuf};
use std::process::Command;

fn ras_en(dir: &Path, args: &[&str]) -> (bool, String) {
    let out = Command::new(env!("CARGO_BIN_EXE_ras"))
        .args(args)
        .env("RAS_LANG", "en")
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

fn temp_dir(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!("ras-english-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

fn japanese(s: &str) -> bool {
    s.chars().any(|c| {
        matches!(c, '\u{3040}'..='\u{30ff}' | '\u{3400}'..='\u{9fff}' | '\u{ff00}'..='\u{ffef}')
    })
}

#[test]
fn help_is_english() {
    let dir = temp_dir("help");
    let (ok, text) = ras_en(&dir, &["--help"]);
    assert!(ok, "{text}");
    assert!(
        text.contains("Create ras.toml and a project skeleton"),
        "{text}"
    );
    assert!(!japanese(&text), "{text}");
    let (ok, text) = ras_en(&dir, &["check", "--help"]);
    assert!(ok, "{text}");
    assert!(text.contains("The VBA that runs in Excel"), "{text}");
    assert!(!japanese(&text), "{text}");
    let (ok, text) = ras_en(&dir, &["book", "edit", "--help"]);
    assert!(ok, "{text}");
    assert!(!japanese(&text), "{text}");
}

#[test]
fn init_check_and_explain_in_english() {
    let dir = temp_dir("init");
    let (ok, text) = ras_en(&dir, &["init"]);
    assert!(ok, "{text}");
    assert!(text.contains("Created"), "{text}");
    // A project made in English targets the Western code page, with English comments.
    let toml = std::fs::read_to_string(dir.join("ras.toml")).unwrap();
    assert!(toml.contains("codepage = 1252"), "{toml}");
    assert!(!japanese(&toml), "{toml}");
    let main = std::fs::read_to_string(dir.join("src/main.ras")).unwrap();
    assert!(!japanese(&main), "{main}");
    let agents = std::fs::read_to_string(dir.join("AGENTS.md")).unwrap();
    assert!(agents.starts_with("# Guide for AI agents"), "{agents}");

    let (ok, text) = ras_en(&dir, &["cheatsheet"]);
    assert!(ok, "{text}");
    assert!(!text.is_empty() && !text.contains("早見表"), "{text}");

    let (ok, text) = ras_en(&dir, &["check"]);
    assert!(ok, "{text}");
    assert!(text.contains("No problems found"), "{text}");

    std::fs::write(
        dir.join("src/main.ras"),
        "export function run() {\n    const n: int = \"x\";\n}\n",
    )
    .unwrap();
    let (ok, text) = ras_en(&dir, &["check"]);
    assert!(!ok, "{text}");
    assert!(text.contains("error[E0301]"), "{text}");
    assert!(text.contains("1 error(s)"), "{text}");
    assert!(text.contains("ras explain <code>"), "{text}");

    let (ok, text) = ras_en(&dir, &["explain", "E0301"]);
    assert!(ok, "{text}");
    assert!(
        text.starts_with("E0301 — Type not assignable (error)"),
        "{text}"
    );
    assert!(!japanese(&text), "{text}");

    let (ok, text) = ras_en(&dir, &["explain", "E9999"]);
    assert!(!ok);
    assert!(
        text.contains("There is no diagnostic code `E9999`"),
        "{text}"
    );
}
