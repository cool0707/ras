//! The modules of `vba/`: the hand-written VBA that RAS does not manage (spec §14.7, §14.9.4).
//!
//! `ras unpack` and `ras sync --pull` take them out of the workbook; with
//! `[sync] pull-unmanaged = false`, `ras pack` writes the standard and class modules of `vba/`
//! back into the workbook. What was last taken out or written is kept in `build/unmanaged/`
//! (the base): it tells which side changed a module since then. A module both sides changed is a
//! conflict, which `--overwrite` settles (for `ras pack` the file wins, for `ras sync --pull` the
//! workbook).

use std::path::{Path, PathBuf};

use ras_i18n::trf;

/// The directory of the files of the unmanaged modules.
pub fn dir(root: &Path) -> PathBuf {
    root.join("vba")
}

/// Where the base of each module is kept.
fn base_dir(root: &Path) -> PathBuf {
    root.join("build").join("unmanaged")
}

fn base_path(root: &Path, name: &str) -> PathBuf {
    base_dir(root).join(format!("{}.vba", name.to_lowercase()))
}

/// The base of the module `name`: the text it had in both places at the last unpack, pull or
/// pack.
fn base(root: &Path, name: &str) -> Option<String> {
    std::fs::read_to_string(base_path(root, name)).ok()
}

/// Records `text` as the base of the module `name`.
pub fn save_base(root: &Path, name: &str, text: &str) -> Result<(), String> {
    let path = base_path(root, name);
    std::fs::create_dir_all(base_dir(root)).map_err(|e| e.to_string())?;
    std::fs::write(&path, normalize(text)).map_err(|e| format!("{}: {e}", path.display()))
}

/// The text of a module as `vba/` keeps it: LF line ends, from its `Attribute VB_Name` line on
/// (a file exported from the VBE starts with `VERSION` and `BEGIN … END`), without trailing
/// blank lines.
pub fn normalize(text: &str) -> String {
    let text = text
        .strip_prefix('\u{feff}')
        .unwrap_or(text)
        .replace("\r\n", "\n");
    let text = match text.find("Attribute VB_Name") {
        Some(i) => &text[i..],
        None => text.as_str(),
    };
    let mut out = text.trim_end().to_string();
    out.push('\n');
    out
}

/// The kind of a file of `vba/` by its extension: `.bas` a standard module, `.cls` a class
/// module (or the module of a sheet or of the workbook), `.frm` a user form.
fn kind_of(path: &Path) -> Option<ras_ovba::ModuleKind> {
    let ext = path.extension()?.to_str()?.to_ascii_lowercase();
    match ext.as_str() {
        "bas" => Some(ras_ovba::ModuleKind::Standard),
        "cls" => Some(ras_ovba::ModuleKind::Class),
        "frm" => Some(ras_ovba::ModuleKind::Form),
        _ => None,
    }
}

/// The files of `vba/`: (module name, kind, path), sorted by name.
fn files(root: &Path) -> Vec<(String, ras_ovba::ModuleKind, PathBuf)> {
    let Ok(entries) = std::fs::read_dir(dir(root)) else {
        return Vec::new();
    };
    let mut out: Vec<_> = entries
        .flatten()
        .map(|e| e.path())
        .filter(|p| p.is_file())
        .filter_map(|p| {
            let kind = kind_of(&p)?;
            let name = p.file_stem()?.to_str()?.to_string();
            Some((name, kind, p))
        })
        .collect();
    out.sort_by_key(|a| a.0.to_lowercase());
    out
}

/// The source to store for the file of a module: its text with CRLF line ends, starting with
/// the `Attribute` lines VBA needs (a new class gets those of a class added in the VBE).
fn stream_source(name: &str, kind: ras_ovba::ModuleKind, text: &str) -> String {
    let mut text = normalize(text);
    if !text.starts_with("Attribute VB_Name") {
        let mut head = format!("Attribute VB_Name = \"{name}\"\n");
        if kind == ras_ovba::ModuleKind::Class {
            head.push_str(
                "Attribute VB_GlobalNameSpace = False\nAttribute VB_Creatable = False\n\
                 Attribute VB_PredeclaredId = False\nAttribute VB_Exposed = False\n",
            );
        }
        text = head + &text;
    }
    text.replace('\n', "\r\n")
}

/// What `ras pack` writes back from `vba/` (see [`write_back`]).
#[derive(Default)]
pub struct WriteBack {
    /// The modules to write into the workbook.
    pub modules: Vec<ras_ovba::VbaModule>,
    /// The bases to record once they are written: (name, text).
    pub bases: Vec<(String, String)>,
    /// Modules changed in the workbook only: not written, the workbook's code is kept.
    pub changed_in_book: Vec<String>,
    /// Forms of `vba/`, which are not written back.
    pub forms: Vec<String>,
}

impl WriteBack {
    /// Records the bases of what was written.
    pub fn finish(&self, root: &Path) -> Result<(), String> {
        for (name, text) in &self.bases {
            save_base(root, name, text)?;
        }
        Ok(())
    }

    /// Warnings for the user.
    pub fn warnings(&self) -> Vec<String> {
        let mut out = Vec::new();
        if !self.changed_in_book.is_empty() {
            out.push(trf!(
                "次のモジュールは、前回の取り出し・書き込みのあとにブック側だけが変わっているので、vba/ から書き込みませんでした: {}\n  ブックの内容を vba/ に取り込むには `ras sync --pull` を使ってください",
                "These modules changed only in the workbook since the last extraction or write, so they were not written from vba/: {}\n  To take the workbook's code into vba/, use `ras sync --pull`",
                self.changed_in_book.join(", ")
            ));
        }
        if !self.forms.is_empty() {
            out.push(trf!(
                "vba/ のユーザーフォームはブックに書き込みません（デザイナーの .frx を持たないため）: {}",
                "The user forms of vba/ are not written into the workbook (they have no .frx designer): {}",
                self.forms.join(", ")
            ));
        }
        out
    }
}

/// With `[sync] pull-unmanaged = false`: the standard and class modules of `vba/` to write into
/// the workbook whose project is `project`. A module RAS generates (`is_ras`) or that is the
/// module of a sheet, of the workbook or of a form in the workbook is left out. A module both
/// the file and the workbook changed since its base is an error unless `overwrite`.
pub fn write_back(
    root: &Path,
    project: Option<&ras_ovba::VbaProjectInfo>,
    is_ras: &dyn Fn(&str) -> bool,
    overwrite: bool,
) -> Result<WriteBack, String> {
    let mut out = WriteBack::default();
    let mut conflicts = Vec::new();
    for (name, kind, path) in files(root) {
        if is_ras(&name) {
            continue;
        }
        let current = project
            .into_iter()
            .flat_map(|p| &p.modules)
            .find(|m| m.name.eq_ignore_ascii_case(&name));
        if kind == ras_ovba::ModuleKind::Form {
            out.forms.push(name);
            continue;
        }
        // A module of RAS, of a sheet or of the workbook, or one of another kind.
        if let Some(m) = current {
            if ras_compiler::emit::has_drifted(&m.source).is_some() || m.kind != kind {
                continue;
            }
        }
        let text =
            std::fs::read_to_string(&path).map_err(|e| format!("{}: {e}", path.display()))?;
        let local = normalize(&text);
        let module = |source: String| ras_ovba::VbaModule {
            name: name.clone(),
            kind,
            source,
        };
        let Some(m) = current else {
            out.modules.push(module(stream_source(&name, kind, &text)));
            out.bases.push((name, local));
            continue;
        };
        let book = normalize(&m.source);
        if book == local {
            out.bases.push((name, local));
            continue;
        }
        let base = base(root, &name);
        let book_changed = base.as_deref() != Some(book.as_str());
        let file_changed = base.as_deref() != Some(local.as_str());
        match (file_changed, book_changed) {
            (true, false) => {}
            (false, true) => {
                out.changed_in_book.push(name);
                continue;
            }
            _ if overwrite => {}
            _ => {
                conflicts.push(name);
                continue;
            }
        }
        // (The workbook's name keeps its case: `Module1` for `vba/module1.bas`.)
        out.modules.push(ras_ovba::VbaModule {
            name: m.name.clone(),
            ..module(stream_source(&m.name, kind, &text))
        });
        out.bases.push((name, local));
    }
    if !conflicts.is_empty() {
        return Err(trf!(
            "次のモジュールは、前回の取り出し・書き込みのあとに vba/ とブックの両方で変わっています: {}\n  ブック側の内容を vba/ に取り込むには `ras sync --pull --overwrite`、vba/ の内容で置き換えるには `ras pack --overwrite` を使ってください",
            "These modules changed both in vba/ and in the workbook since the last extraction or write: {}\n  To take the workbook's code into vba/, use `ras sync --pull --overwrite`; to replace it with vba/, use `ras pack --overwrite`",
            conflicts.join(", ")
        ));
    }
    Ok(out)
}

/// How [`extract`] treats a file of `vba/` that differs from the workbook.
#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Extract {
    /// `ras unpack`: the workbook's code replaces it.
    Replace,
    /// `ras sync --pull`: a file changed since its base is kept (`ras pack` writes it back), one
    /// both sides changed is an error unless `overwrite`.
    Pull { overwrite: bool },
}

/// What [`extract`] did.
#[derive(Default)]
pub struct Extracted {
    pub written: usize,
    pub managed: usize,
    pub drifted: usize,
    /// Files changed only in `vba/`: kept.
    pub kept: Vec<String>,
}

/// Takes the unmanaged modules of the workbook's `project` out into `vba/` (UTF-8, LF; spec
/// §14.9.4) and records their bases. RAS-managed modules edited in the VBE are saved into
/// `build/drift/`.
pub fn extract(
    root: &Path,
    project: &ras_ovba::VbaProjectInfo,
    mode: Extract,
) -> Result<Extracted, String> {
    let vba_dir = dir(root);
    let drift_dir = root.join("build").join("drift");
    let mut out = Extracted::default();
    let mut writes: Vec<(PathBuf, String, Option<String>)> = Vec::new();
    let mut conflicts = Vec::new();
    let existing = files(root);
    for m in &project.modules {
        match ras_compiler::emit::has_drifted(&m.source) {
            Some(false) => {
                out.managed += 1;
                continue;
            }
            Some(true) => {
                // RAS-managed module edited in the VBE: keep the VBE side for the user to compare.
                let code: String = m
                    .source
                    .replace("\r\n", "\n")
                    .lines()
                    .skip_while(|l| l.starts_with("Attribute ") || l.starts_with("VERSION "))
                    .map(|l| format!("{l}\n"))
                    .collect();
                std::fs::create_dir_all(&drift_dir).map_err(|e| e.to_string())?;
                std::fs::write(drift_dir.join(format!("{}.vba", m.name)), &code)
                    .map_err(|e| e.to_string())?;
                eprintln!("warning: {}", trf!("RAS 管理モジュール `{}` は VBE 上で編集されています。VBE 側の内容を build/drift/{}.vba に保存しました", "the RAS-managed module `{}` was edited in the VBE; the VBE version was saved to build/drift/{}.vba", m.name, m.name));
                out.drifted += 1;
                continue;
            }
            None if m.kind == ras_ovba::ModuleKind::Form
                && ras_ovba::is_generated_form(&m.source) =>
            {
                out.managed += 1;
                continue;
            }
            None => {}
        }
        let ext = match m.kind {
            ras_ovba::ModuleKind::Standard => "bas",
            ras_ovba::ModuleKind::Form => "frm",
            _ => "cls",
        };
        // Document modules: only the hand-written part outside the RAS-managed region.
        let document = m.kind == ras_ovba::ModuleKind::Document;
        let text = if document {
            ras_ovba::merge_managed_region(&m.source, "").replace("\r\n", "\n")
        } else {
            m.source.replace("\r\n", "\n")
        };
        if document
            && text
                .lines()
                .all(|l| l.starts_with("Attribute ") || l.trim().is_empty())
        {
            continue;
        }
        // The file it has (whatever the case of its name).
        let path = existing
            .iter()
            .find(|(n, k, _)| {
                n.eq_ignore_ascii_case(&m.name)
                    && (*k == m.kind || (document && *k == ras_ovba::ModuleKind::Class))
            })
            .map(|(_, _, p)| p.clone())
            .unwrap_or_else(|| vba_dir.join(format!("{}.{ext}", m.name)));
        // Only standard and class modules are written back: the base is theirs.
        let tracked = matches!(
            m.kind,
            ras_ovba::ModuleKind::Standard | ras_ovba::ModuleKind::Class
        );
        if let (Extract::Pull { overwrite }, true, Ok(local)) =
            (mode, tracked, std::fs::read_to_string(&path))
        {
            let (local, book) = (normalize(&local), normalize(&text));
            if local != book {
                let base = base(root, &m.name);
                let file_changed = base.as_deref() != Some(local.as_str());
                let book_changed = base.as_deref() != Some(book.as_str());
                match (file_changed, book_changed) {
                    (true, false) => {
                        out.kept.push(m.name.clone());
                        continue;
                    }
                    (false, true) => {}
                    _ if overwrite => {}
                    _ => {
                        conflicts.push(m.name.clone());
                        continue;
                    }
                }
            }
        }
        writes.push((path, text, tracked.then(|| m.name.clone())));
    }
    if !conflicts.is_empty() {
        return Err(trf!(
            "次のモジュールは、前回の取り出し・書き込みのあとに vba/ とブックの両方で変わっています: {}\n  ブック側の内容で vba/ を置き換えるには `ras sync --pull --overwrite`、vba/ の内容をブックに書き込むには `ras pack --overwrite` を使ってください",
            "These modules changed both in vba/ and in the workbook since the last extraction or write: {}\n  To replace vba/ with the workbook's code, use `ras sync --pull --overwrite`; to write vba/ into the workbook, use `ras pack --overwrite`",
            conflicts.join(", ")
        ));
    }
    for (path, text, base_name) in writes {
        std::fs::create_dir_all(&vba_dir).map_err(|e| e.to_string())?;
        std::fs::write(&path, &text).map_err(|e| format!("{}: {e}", path.display()))?;
        if let Some(name) = base_name {
            save_base(root, &name, &text)?;
        }
        out.written += 1;
    }
    if !out.kept.is_empty() {
        eprintln!(
            "{}",
            trf!(
                "vba/ 側だけが変わっているモジュールは、そのまま残しました（`ras pack` でブックに書き込めます）: {}",
                "Kept the modules changed only in vba/ (`ras pack` writes them into the workbook): {}",
                out.kept.join(", ")
            )
        );
    }
    Ok(out)
}
