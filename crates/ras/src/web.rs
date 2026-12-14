//! RAS on web (spec §14.9.7): the sources `ras pack --web` embeds in the workbook, and
//! `ras unpack --web`, which takes them out as a project.

use std::path::{Path, PathBuf};

use ras_i18n::{tr, trf};

use crate::report;

/// The version of `ras` the embedding records.
pub const RAS_VERSION: &str = env!("CARGO_PKG_VERSION");

/// What `ras pack` does to the embedded sources: `--web` / `--no-web`, else `[pack] web`.
/// Without either, a pack takes them away (no sources older than the VBA stay in the workbook).
pub fn wanted(flag: Option<bool>, config: &ras_compiler::Config) -> bool {
    flag.unwrap_or(config.pack.web)
}

/// The files of `forms/` that are not code (the designs and their pictures), by their paths in
/// the project.
fn form_files(root: &Path) -> Result<Vec<(String, Vec<u8>)>, String> {
    let dir = root.join("forms");
    let mut out = Vec::new();
    let Ok(entries) = std::fs::read_dir(&dir) else {
        return Ok(out);
    };
    let mut paths: Vec<PathBuf> = Vec::new();
    let mut stack: Vec<PathBuf> = entries.flatten().map(|e| e.path()).collect();
    while let Some(p) = stack.pop() {
        if p.is_dir() {
            if let Ok(entries) = std::fs::read_dir(&p) {
                stack.extend(entries.flatten().map(|e| e.path()));
            }
        } else {
            paths.push(p);
        }
    }
    paths.sort();
    for p in paths {
        let rel = p
            .strip_prefix(root)
            .unwrap_or(&p)
            .to_string_lossy()
            .replace('\\', "/");
        if rel.ends_with(".ras") {
            continue;
        }
        let data = std::fs::read(&p).map_err(|e| format!("{}: {e}", p.display()))?;
        out.push((rel, data));
    }
    Ok(out)
}

/// The change of the embedded sources for `ras pack --web`: the project's files and a record of
/// the modules written (`modules`: name and code as they go into the workbook). Reports what
/// RAS on web cannot run (`ras check --target stand-in`) as warnings; an error of the build for
/// the browser is an error.
pub fn embedding<'a>(
    root: &Path,
    book: &Path,
    prog: &ras_compiler::Program,
    modules: impl IntoIterator<Item = (&'a str, &'a str)>,
) -> Result<ras_ovba::WebChange, String> {
    // What runs in the browser is the debug build (JavaScript) of the same program.
    let js = ras_compiler::build_js(prog, "../../");
    if report(prog, &js.diagnostics, false) > 0 {
        return Err(tr!(
            "RAS on web 用の変換（JavaScript）でエラーがあるため、ソースを埋め込めません",
            "Cannot embed the sources: the build for RAS on web (JavaScript) has errors"
        )
        .into());
    }
    report(prog, &ras_compiler::standin::check(prog), false);
    let loaded = ras_sync::load_project(root, Some(book), false)?;
    let toml_path = root.join("ras.toml");
    let toml =
        std::fs::read_to_string(&toml_path).map_err(|e| format!("{}: {e}", toml_path.display()))?;
    let files = ras_plan::web::web_files(&loaded.project, &toml, form_files(root)?)?;
    let modules = ras_plan::web::module_hashes(modules);
    let archive = ras_plan::web::web_archive(
        &files,
        &prog.config.project.name,
        prog.config.target.codepage,
        &modules,
        RAS_VERSION,
    )?;
    const LARGE: usize = 5 << 20;
    if archive.len() > LARGE {
        eprintln!(
            "warning: {}",
            trf!(
                "埋め込むソースが大きくなっています（{} KB）。ブックを開くのが遅くなります",
                "The embedded sources are large ({} KB); the workbook will open more slowly",
                archive.len() / 1024
            )
        );
    }
    Ok(ras_ovba::WebChange::Set {
        archive,
        ras: RAS_VERSION.into(),
    })
}

/// Tells what a pack did to the embedded sources.
pub fn tell(outcome: ras_ovba::WebOutcome, quiet: bool) {
    if quiet {
        return;
    }
    match outcome {
        ras_ovba::WebOutcome::Written => println!(
            "{}",
            tr!(
                "RAS on web 用に、ソースをブックに埋め込みました",
                "Embedded the sources in the workbook for RAS on web"
            )
        ),
        ras_ovba::WebOutcome::Removed => println!(
            "{}",
            tr!(
                "ブックに埋め込まれていたソースを取り除きました（--web を付けずに書き込んだため。RAS on web で動かすには --web を付けてください）",
                "Removed the sources embedded in the workbook (written without --web; to run it on RAS on web, add --web)"
            )
        ),
        ras_ovba::WebOutcome::Unchanged => {}
    }
}

/// `ras unpack --web`: the sources embedded in `book` written into `out` as a project folder,
/// with `ras.toml`'s `workbook` set to `book`. Refuses to write over files that are there.
pub fn unpack(book: &Path, out: &Path) -> Result<std::process::ExitCode, String> {
    let bytes = std::fs::read(book).map_err(|e| format!("{}: {e}", book.display()))?;
    let Some(embedded) =
        ras_plan::web::read_embedded(&bytes).map_err(|e| format!("{}: {e}", book.display()))?
    else {
        return Err(trf!(
            "{} にはソースが埋め込まれていません（`ras pack --web` で書き込んだブックにあります）",
            "{} has no embedded sources (`ras pack --web` writes them)",
            book.display()
        ));
    };
    let there: Vec<String> = embedded
        .files
        .iter()
        .map(|(p, _)| p.clone())
        .filter(|p| out.join(p).exists())
        .collect();
    if !there.is_empty() {
        return Err(trf!(
            "{} には同じ名前のファイルがあるため、取り出せません: {}\n  空のフォルダーを --out で指定してください",
            "Cannot extract into {}: files of the same names are there: {}\n  Give an empty folder with --out",
            out.display(),
            there.join(", ")
        ));
    }
    std::fs::create_dir_all(out).map_err(|e| format!("{}: {e}", out.display()))?;
    let book_path = workbook_path(book, out);
    for (path, data) in &embedded.files {
        let target = out.join(path);
        if let Some(dir) = target.parent() {
            std::fs::create_dir_all(dir).map_err(|e| format!("{}: {e}", dir.display()))?;
        }
        let data = if path == "ras.toml" {
            with_workbook(&String::from_utf8_lossy(data), &book_path).into_bytes()
        } else {
            data.clone()
        };
        std::fs::write(&target, data).map_err(|e| format!("{}: {e}", target.display()))?;
    }
    println!(
        "{}",
        trf!(
            "{} に埋め込まれたソース（{} ファイル。RAS {} が書き込みました）を {} に取り出しました",
            "Extracted the sources embedded in {} ({} files, written by RAS {}) into {}",
            book.display(),
            embedded.files.len(),
            embedded.ras,
            out.display()
        )
    );
    Ok(std::process::ExitCode::SUCCESS)
}

/// `book` as the extracted project in `out` names it: relative to `out` when both are on the
/// same drive, else the full path (without Windows' `\\?\` prefix).
fn workbook_path(book: &Path, out: &Path) -> std::path::PathBuf {
    fn full(p: &Path) -> std::path::PathBuf {
        let p = std::fs::canonicalize(p).unwrap_or_else(|_| p.to_path_buf());
        match p.to_string_lossy().strip_prefix(r"\\?\") {
            Some(rest) if !rest.starts_with(r"UNC\") => rest.into(),
            _ => p.clone(),
        }
    }
    let (book, out) = (full(book), full(out));
    let (b, o): (Vec<_>, Vec<_>) = (book.components().collect(), out.components().collect());
    if b.first() != o.first() {
        return book;
    }
    let same = b.iter().zip(&o).take_while(|(x, y)| x == y).count();
    let mut rel = std::path::PathBuf::new();
    for _ in same..o.len() {
        rel.push("..");
    }
    for c in &b[same..] {
        rel.push(c);
    }
    rel
}

/// `ras.toml` with `project.workbook` set to `book`.
fn with_workbook(text: &str, book: &Path) -> String {
    let Ok(mut table) = text.parse::<toml::Table>() else {
        return text.to_string();
    };
    if let Some(toml::Value::Table(project)) = table.get_mut("project") {
        project.insert(
            "workbook".into(),
            toml::Value::String(book.to_string_lossy().replace('\\', "/")),
        );
    }
    toml::to_string(&table).unwrap_or_else(|_| text.to_string())
}

/// `ras pack`'s argument for `--web` / `--no-web`.
pub fn flag(web: bool, no_web: bool) -> Option<bool> {
    match (web, no_web) {
        (true, _) => Some(true),
        (_, true) => Some(false),
        _ => None,
    }
}
