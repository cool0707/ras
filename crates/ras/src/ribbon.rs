//! The ribbon of the workbook (`ribbon.xml`, spec §12.5): written into the workbook by
//! `ras pack`, its callbacks checked against the `@ribbon` functions of the project.

use std::path::Path;

use ras_compiler::{ModuleKind, Program};
use ras_i18n::trf;

/// The file of the ribbon XML, at the root of the project.
pub const FILE: &str = "ribbon.xml";

/// The ribbon XML of the project, `None` when it has no `ribbon.xml`. Each callback the XML
/// names that is no `@ribbon` function of the project is reported as a warning.
pub fn load(root: &Path, prog: &Program) -> Result<Option<String>, String> {
    let path = root.join(FILE);
    let text = match std::fs::read_to_string(&path) {
        Ok(text) => text,
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => return Ok(None),
        Err(e) => return Err(format!("{}: {e}", path.display())),
    };
    let text = text.trim_start_matches('\u{feff}').to_string();
    for w in check(prog, &text) {
        eprintln!("warning: {FILE}: {w}");
    }
    Ok(Some(text))
}

/// The warnings for the callbacks of `text` (see [`load`]).
pub fn check(prog: &Program, text: &str) -> Vec<String> {
    let callbacks: Vec<(String, String, bool)> = prog
        .fns
        .iter()
        .filter(|f| f.is_ribbon() && prog.modules[f.module].kind == ModuleKind::User)
        .map(|f| {
            (
                prog.modules[f.module].vba_name.clone(),
                f.proc_ident(),
                f.ribbon_returns(),
            )
        })
        .collect();
    let mut warnings = Vec::new();
    let mut seen = Vec::new();
    for (attr, value) in ras_ovba::custom_ui_callbacks(text) {
        if seen.contains(&(attr.clone(), value.clone())) {
            continue;
        }
        seen.push((attr.clone(), value.clone()));
        // `Module.name`, or `'Book.xlsm'!Module.name`.
        let full = value.rsplit('!').next().unwrap_or(&value);
        let (module, name) = match full.rsplit_once('.') {
            Some((m, n)) => (Some(m), n),
            None => (None, full),
        };
        let found = callbacks.iter().find(|(m, n, _)| {
            n.eq_ignore_ascii_case(name) && module.is_none_or(|x| x.eq_ignore_ascii_case(m))
        });
        let gives = attr.starts_with("get") || attr == "loadImage";
        match found {
            None => warnings.push(trf!(
                "{attr}=\"{value}\": `@ribbon` を付けた関数 `{name}` がありません",
                "{attr}=\"{value}\": there is no function `{name}` with `@ribbon`"
            )),
            Some((_, _, returns)) if *returns != gives => warnings.push(if gives {
                trf!(
                    "{attr}=\"{value}\": `{attr}` は値を返すコールバックですが、`{name}` は値を返しません",
                    "{attr}=\"{value}\": `{attr}` is a callback that gives a value, but `{name}` returns none"
                )
            } else {
                trf!(
                    "{attr}=\"{value}\": `{attr}` は値を返さないコールバックですが、`{name}` は値を返します",
                    "{attr}=\"{value}\": `{attr}` is a callback that gives no value, but `{name}` returns one"
                )
            }),
            Some(_) => {}
        }
    }
    warnings
}

/// `ras unpack`: the ribbon XML of the workbook into `ribbon.xml`, when the project has none.
/// When the project has one that differs, a warning says so (`ras pack` writes the project's).
pub fn unpack(root: &Path, book: &Path) -> Result<(), String> {
    let Some(text) =
        ras_ovba::workbook_custom_ui(book).map_err(|e| format!("{}: {e}", book.display()))?
    else {
        return Ok(());
    };
    let path = root.join(FILE);
    match std::fs::read_to_string(&path) {
        Ok(own) => {
            if own.trim_start_matches('\u{feff}') != text.trim_start_matches('\u{feff}') {
                eprintln!(
                    "warning: {}",
                    trf!(
                        "ブックのリボンは {FILE} と違います（`ras pack` は {FILE} で置き換えます）",
                        "the ribbon of the workbook differs from {FILE} (`ras pack` replaces it with {FILE})"
                    )
                );
            }
        }
        Err(_) => {
            std::fs::write(&path, text.as_bytes())
                .map_err(|e| format!("{}: {e}", path.display()))?;
            println!(
                "{}",
                trf!(
                    "ブックのリボンを {FILE} に取り出しました",
                    "Extracted the ribbon of the workbook into {FILE}"
                )
            );
        }
    }
    Ok(())
}
