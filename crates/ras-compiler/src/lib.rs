//! RAS compiler: declaration collection, type checking, lowering to VBA.
//!
//! ```text
//! sources ──collect──▶ Program ──check──▶ typed Program ──lower──▶ VBA modules ──emit──▶ files
//! ```
//!
//! The public modules are what the tools (`ras`, the language server, the sync, the playground)
//! work with: the model of a program, the queries on it, the output and the conversions. The
//! passes themselves (`check`, `convert`, `lower` ...) are private: they are run by [`analyze`]
//! and [`build`].

#![allow(
    clippy::too_many_arguments,
    clippy::type_complexity,
    clippy::wrong_self_convention,
    clippy::should_implement_trait,
    clippy::field_reassign_with_default,
    clippy::needless_range_loop
)]

pub mod apidoc;
mod astutil;
mod check;
pub mod collect;
pub mod config;
mod convert;
pub mod diag;
pub mod emit;
mod formula;
mod handlers;
pub mod hints;
mod intrinsics;
mod js;
mod lower;
pub mod model;
pub mod names;
mod partial;
pub mod precision;
pub mod query;
pub mod refs;
mod regex;
mod runtime;
pub mod standin;
pub mod testbridge;
pub mod testgen;
pub mod testing;
pub mod testvba;
mod userform;
pub mod vba;
pub mod vba2ras;
mod vbacheck;
pub mod vbatext;

use std::path::{Path, PathBuf};

pub use collect::SourceInput;
pub use config::{Config, Context, FormControl, FormDecl, SyncCfg};
pub use diag::{apply_fixes, Diagnostic, Fix, Related, Severity};
pub use emit::OutputFile;
pub use handlers::shape_macro_object;
pub use js::{build_js, JsFile, JsOutput};
pub use model::{ModuleId, ModuleKind, OptNote, Program};

/// Type definitions and library modules bundled with the compiler (spec §15.3).
const STDLIB: &[(&str, ModuleKind, &str)] = &[
    (
        "core.d",
        ModuleKind::TypeDef,
        include_str!("../stdlib/core.d.ras"),
    ),
    (
        "vba.d",
        ModuleKind::TypeDef,
        include_str!("../stdlib/vba.d.ras"),
    ),
    (
        "excel.d",
        ModuleKind::TypeDef,
        include_str!("../stdlib/excel.d.ras"),
    ),
    (
        "office.d",
        ModuleKind::TypeDef,
        include_str!("../stdlib/office.d.ras"),
    ),
    (
        "msforms.d",
        ModuleKind::TypeDef,
        include_str!("../stdlib/msforms.d.ras"),
    ),
    (
        "scripting.d",
        ModuleKind::TypeDef,
        include_str!("../stdlib/scripting.d.ras"),
    ),
    (
        collect::TEST_DEFS_MODULE,
        ModuleKind::TypeDef,
        include_str!("../stdlib/test.d.ras"),
    ),
    (
        "win32",
        ModuleKind::Std,
        include_str!("../stdlib/win32.ras"),
    ),
    (
        collect::STRUCT_MAP_MODULE,
        ModuleKind::Std,
        include_str!("../stdlib/ras_collections.ras"),
    ),
    (
        collect::VALIDATION_MODULE,
        ModuleKind::Std,
        include_str!("../stdlib/validation.ras"),
    ),
    (
        "progressbar",
        ModuleKind::Std,
        include_str!("../stdlib/progressbar.ras"),
    ),
    (
        "filepicker",
        ModuleKind::Std,
        include_str!("../stdlib/filepicker.ras"),
    ),
    // The bundled helpers (collect::BUNDLED_LIBS): the extension methods of strings, arrays,
    // ranges, sheets and books are in scope everywhere; `path`, `fs`, `csv`, `json` and `xml` are
    // imported.
    (
        "ras_text",
        ModuleKind::Std,
        include_str!("../stdlib/ras_text.ras"),
    ),
    (
        "ras_range",
        ModuleKind::Std,
        include_str!("../stdlib/ras_range.ras"),
    ),
    (
        "ras_sheet",
        ModuleKind::Std,
        include_str!("../stdlib/ras_sheet.ras"),
    ),
    (
        "ras_book",
        ModuleKind::Std,
        include_str!("../stdlib/ras_book.ras"),
    ),
    (
        "ras_array",
        ModuleKind::Std,
        include_str!("../stdlib/ras_array.ras"),
    ),
    ("path", ModuleKind::Std, include_str!("../stdlib/path.ras")),
    ("fs", ModuleKind::Std, include_str!("../stdlib/fs.ras")),
    ("csv", ModuleKind::Std, include_str!("../stdlib/csv.ras")),
    ("json", ModuleKind::Std, include_str!("../stdlib/json.ras")),
    ("xml", ModuleKind::Std, include_str!("../stdlib/xml.ras")),
];

fn stdlib_inputs(codepage: u16) -> Vec<SourceInput> {
    let japanese = ras_i18n::target_is_japanese(codepage);
    STDLIB
        .iter()
        .map(|(key, kind, text)| SourceInput {
            path: PathBuf::from(format!("<stdlib>/{key}.ras")),
            rel_path: format!("<stdlib>/{key}.ras"),
            key: (*key).to_string(),
            kind: kind.clone(),
            text: choose_text(text, japanese),
        })
        .collect()
}

/// The library's text with each `__l("日本語", "English")` replaced by one of its two strings:
/// the Japanese when the project targets the Japanese code page, the English otherwise. This is
/// how the libraries write what ends up in the workbook (the captions of the dialogs, the
/// messages of their errors), which the user of the macro reads. The strings are `"…"` or
/// `` `…` `` literals; the lines of the text stay where they are.
fn choose_text(text: &str, japanese: bool) -> String {
    const CALL: &str = "__l(";
    fn literal(s: &str) -> Option<usize> {
        let quote = s.chars().next().filter(|c| *c == '"' || *c == '`')?;
        let mut escaped = false;
        for (i, c) in s.char_indices().skip(1) {
            if escaped {
                escaped = false;
            } else if c == '\\' {
                escaped = true;
            } else if c == quote {
                return Some(i + 1);
            }
        }
        None
    }
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(at) = rest.find(CALL) {
        let preceded = rest[..at].chars().next_back();
        out.push_str(&rest[..at]);
        let after = &rest[at + CALL.len()..];
        let parsed = (|| {
            if preceded.is_some_and(|c| c.is_alphanumeric() || c == '_' || c == '.') {
                return None;
            }
            let a = after.trim_start();
            let ja_len = literal(a)?;
            let (ja, a2) = a.split_at(ja_len);
            let a2 = a2.trim_start().strip_prefix(',')?.trim_start();
            let en_len = literal(a2)?;
            let (en, a3) = a2.split_at(en_len);
            let a3 = a3.trim_start().strip_prefix(')')?;
            let consumed = &after[..after.len() - a3.len()];
            Some((ja, en, a3, consumed.matches('\n').count()))
        })();
        match parsed {
            Some((ja, en, tail, newlines)) => {
                out.push_str(if japanese { ja } else { en });
                out.push_str(&"\n".repeat(newlines));
                rest = tail;
            }
            None => {
                out.push_str(CALL);
                rest = after;
            }
        }
    }
    out.push_str(rest);
    out
}

/// Parses, collects and type-checks a project. Never fails: problems are in `Program::diagnostics`.
pub fn analyze(sources: Vec<SourceInput>, config: Config, mut context: Context) -> Program {
    let mut inputs = stdlib_inputs(config.target.codepage);
    inputs.extend(sources);
    // A form with a composed control (a progress bar ...) needs code that attaches it
    // (spec §14.11.13), with or without a code-behind of its own.
    for decl in &context.forms {
        let has_bar = decl
            .controls
            .iter()
            .any(|c| collect::composite(&c.control_type).is_some());
        let key = format!("{}{}", collect::FORM_KEY_PREFIX, decl.name);
        if has_bar && !inputs.iter().any(|i| i.key.eq_ignore_ascii_case(&key)) {
            inputs.push(form_source(
                PathBuf::from(format!("forms/{}.ras", decl.name)),
                &decl.name,
                String::new(),
            ));
        }
    }
    // The dialogs built in code (spec §14.11.15): the library and the empty form it fills, only
    // when a module imports it (the form is written into the workbook with the project's forms).
    if uses_dialog(&inputs) {
        add_dialog(&mut inputs, &config, &mut context);
    }
    let mut prog = collect::collect(inputs, config, context);
    check::check(&mut prog);
    handlers::check(&mut prog);
    convert::check(&mut prog);
    partial::check(&mut prog);
    testing::check(&mut prog);
    prog
}

/// Key of the bundled library of dialogs built in code (spec §14.11.15).
pub const DIALOG_MODULE: &str = collect::DIALOG_MODULE;
/// The bundled form the dialogs fill (`RAS_Dialog`): no controls of its own.
pub const DIALOG_FORM: &str = collect::DIALOG_FORM;
/// Path the bundled form's code-behind is reported under.
pub const DIALOG_FORM_PATH: &str = "<stdlib>/RAS_Dialog.ras";

/// The design of the bundled form (a FormSpec): the dialogs size it and add its controls.
pub fn dialog_form_spec() -> String {
    format!(
        "{{\n  \"schemaVersion\": 1,\n  \"kind\": \"ras.userform\",\n  \"basis\": \"designer\",\n  \"form\": {{ \"name\": \"{DIALOG_FORM}\", \"caption\": \"\", \"width\": 240, \"height\": 120 }},\n  \"controls\": []\n}}\n"
    )
}

/// Whether a source imports the bundled dialogs: an `import … from "dialog"` statement whose
/// `import` starts a line (the sources are not parsed yet; a comment does not count).
fn uses_dialog(inputs: &[SourceInput]) -> bool {
    inputs.iter().any(|i| {
        i.kind == ModuleKind::User
            && ["\"dialog\"", "'dialog'"].iter().any(|q| {
                i.text.match_indices(q).any(|(at, _)| {
                    let before = i.text[..at].trim_end();
                    let Some(head) = before.strip_suffix("from") else {
                        return false;
                    };
                    let Some(start) = head.rfind("import") else {
                        return false;
                    };
                    let line = head[..start].rsplit('\n').next().unwrap_or("");
                    line.trim().is_empty() && !head[start..].contains(';')
                })
            })
    })
}

/// Adds the library of dialogs and its form (spec §14.11.15).
fn add_dialog(inputs: &mut Vec<SourceInput>, config: &Config, context: &mut Context) {
    if inputs.iter().any(|i| i.key == DIALOG_MODULE) {
        return;
    }
    inputs.push(SourceInput {
        path: PathBuf::from(format!("<stdlib>/{DIALOG_MODULE}.ras")),
        rel_path: format!("<stdlib>/{DIALOG_MODULE}.ras"),
        key: DIALOG_MODULE.to_string(),
        kind: ModuleKind::Std,
        text: choose_text(
            include_str!("../stdlib/dialog.ras"),
            ras_i18n::target_is_japanese(config.target.codepage),
        ),
    });
    if !context
        .forms
        .iter()
        .any(|f| f.name.eq_ignore_ascii_case(DIALOG_FORM))
    {
        context.forms.push(FormDecl {
            name: DIALOG_FORM.to_string(),
            controls: Vec::new(),
            resizable: false,
        });
    }
    let key = format!("{}{DIALOG_FORM}", collect::FORM_KEY_PREFIX);
    inputs.retain(|i| !i.key.eq_ignore_ascii_case(&key));
    inputs.push(SourceInput {
        path: PathBuf::from(DIALOG_FORM_PATH),
        rel_path: DIALOG_FORM_PATH.to_string(),
        key,
        kind: ModuleKind::User,
        text: include_str!("../stdlib/dialog_form.ras").to_string(),
    });
}

#[derive(Debug, Clone, Default)]
pub struct BuildOptions {
    /// `--release`: optimisation level 2 unless overridden, no `Erl` line numbers.
    pub release: bool,
    /// Override of `[build] erl`.
    pub erl: Option<bool>,
    /// Omit `Attribute` lines (code destined for `CodeModule.AddFromString`, spec §16.1.3).
    pub no_attributes: bool,
    /// Add the module through which `ras test --excel` calls the project's functions as VBA
    /// (`RAS_TestBridge`, [`testbridge`]); only into the copy of the workbook the tests use.
    pub test_bridge: bool,
}

pub struct BuildOutput {
    pub files: Vec<OutputFile>,
    /// Diagnostics produced while generating code (in addition to `Program::diagnostics`).
    pub diagnostics: Vec<Diagnostic>,
    pub notes: Vec<(ModuleId, OptNote)>,
    /// Macro entry points (`Module.proc`).
    pub macros: Vec<String>,
}

/// Generates VBA for an analysed program. Returns no files when the program has errors.
pub fn build(prog: &Program, opts: &BuildOptions) -> BuildOutput {
    if prog.diagnostics.iter().any(|d| d.is_error()) {
        return BuildOutput {
            files: Vec::new(),
            diagnostics: Vec::new(),
            notes: Vec::new(),
            macros: Vec::new(),
        };
    }
    let lowered = lower::lower(prog);
    let erl = opts.erl.unwrap_or(prog.config.build.erl && !opts.release);
    let (mut files, mut diagnostics) = emit::finalize(
        prog,
        &lowered,
        &emit::EmitOptions {
            erl,
            attributes: !opts.no_attributes,
            test_bridge: opts.test_bridge,
        },
    );
    // A problem the check of the generated VBA finds (E0904) follows from an error of the
    // program the lowering reported, when there is one: that one is reported instead.
    if lowered.diagnostics.iter().any(|d| d.is_error()) {
        diagnostics.retain(|d| d.code != "E0904");
    }
    diagnostics.extend(lowered.diagnostics.iter().cloned());
    if diagnostics.iter().any(|d| d.is_error()) {
        files.clear();
    }
    BuildOutput {
        files,
        diagnostics,
        notes: lowered.notes,
        macros: lowered.macros,
    }
}

/// Reads the project as [`load_project`] does, with its tests (spec §14.12.2): the test files
/// (`[test] include`, `test/**/*.test.ras`) and the helper modules of `test/`. They are
/// type-checked and run by `ras test`, and are no part of what is built into the workbook.
pub fn load_project_with_tests(root: &Path) -> Result<Project, String> {
    let Project {
        config,
        mut context,
        mut sources,
    } = load_project(root)?;
    let mut files = Vec::new();
    walk_tests(root, root, &mut files).map_err(|e| format!("{}: {e}", root.display()))?;
    files.sort();
    for path in files {
        let rel = path
            .strip_prefix(root)
            .unwrap_or(&path)
            .to_string_lossy()
            .replace('\\', "/");
        let is_test = config.test.is_test_file(&rel);
        if !is_test && !rel.starts_with("test/") {
            continue;
        }
        if rel.ends_with(".d.ras") {
            continue;
        }
        let text =
            std::fs::read_to_string(&path).map_err(|e| format!("{}: {e}", path.display()))?;
        let text = text
            .strip_prefix('\u{feff}')
            .map(str::to_string)
            .unwrap_or(text);
        if is_test {
            context.test_files.push(rel.clone());
        }
        sources.push(SourceInput {
            key: format!(
                "{}{}",
                collect::TEST_KEY_PREFIX,
                rel.strip_suffix(".ras").unwrap_or(&rel)
            ),
            rel_path: rel,
            kind: ModuleKind::User,
            text,
            path,
        });
    }
    Ok(Project {
        config,
        context,
        sources,
    })
}

/// The `.ras` files of the project outside what holds no sources (`build/`, hidden folders,
/// `node_modules/`).
fn walk_tests(root: &Path, dir: &Path, out: &mut Vec<PathBuf>) -> std::io::Result<()> {
    let entries = match std::fs::read_dir(dir) {
        Ok(e) => e,
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => return Ok(()),
        Err(e) => return Err(e),
    };
    for entry in entries {
        let path = entry?.path();
        let name = path
            .file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_default();
        if path.is_dir() {
            if dir == root && matches!(name.as_str(), "build" | "node_modules" | "vba" | "types")
                || name.starts_with('.')
            {
                continue;
            }
            walk_tests(root, &path, out)?;
        } else if name.ends_with(".ras") {
            out.push(path);
        }
    }
    Ok(())
}

/// A project as it is read from its folder: what [`analyze`] takes.
#[derive(Clone, Default)]
pub struct Project {
    /// `ras.toml`.
    pub config: Config,
    /// What was found around it. The loaders of this crate fill in the forms and the test
    /// files; the sheets of the workbook are the driver's to add (this crate reads no workbook).
    pub context: Context,
    pub sources: Vec<SourceInput>,
}

impl Project {
    /// [`analyze`] of the project.
    pub fn analyze(self) -> Program {
        analyze(self.sources, self.config, self.context)
    }
}

/// Reads the `ras.toml` of the project rooted at `root`, and none of its sources: for what
/// only needs the settings.
pub fn load_config(root: &Path) -> Result<Config, String> {
    let toml_path = root.join("ras.toml");
    match std::fs::read_to_string(&toml_path) {
        Ok(text) => Config::from_toml(&text).map_err(|e| format!("{}: {e}", toml_path.display())),
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => Err(ras_i18n::trf!(
            "{} が見つかりません。`ras init` でプロジェクトを作成してください",
            "{} not found. Create a project with `ras init`",
            toml_path.display()
        )),
        Err(e) => Err(format!("{}: {e}", toml_path.display())),
    }
}

/// Reads `ras.toml` and every source file of the project rooted at `root` (spec §15.1).
/// Files matching `[test] include` are tests, wherever they are: they are left out.
pub fn load_project(root: &Path) -> Result<Project, String> {
    let config = load_config(root)?;
    let mut sources = Vec::new();
    for (dir, kind) in [("src", ModuleKind::User), ("types", ModuleKind::TypeDef)] {
        let base = root.join(dir);
        let mut files = Vec::new();
        walk(&base, &mut files).map_err(|e| format!("{}: {e}", base.display()))?;
        files.sort();
        for path in files {
            let rel = path
                .strip_prefix(&base)
                .unwrap_or(&path)
                .to_string_lossy()
                .replace('\\', "/");
            if config.test.is_test_file(&format!("{dir}/{rel}")) {
                continue;
            }
            let is_typedef = rel.ends_with(".d.ras");
            let key = rel.strip_suffix(".ras").unwrap_or(&rel).to_string();
            let text =
                std::fs::read_to_string(&path).map_err(|e| format!("{}: {e}", path.display()))?;
            // A leading byte-order mark is not part of the source.
            let text = text
                .strip_prefix('\u{feff}')
                .map(str::to_string)
                .unwrap_or(text);
            sources.push(SourceInput {
                rel_path: format!("{dir}/{rel}"),
                key,
                kind: if is_typedef {
                    ModuleKind::TypeDef
                } else {
                    kind.clone()
                },
                text,
                path,
            });
        }
    }
    sources.extend(load_shared(root, &config)?);
    let (form_sources, forms) = load_forms(root)?;
    sources.extend(form_sources);
    sources.extend(load_objects(root)?);
    let vba = load_vba_imports(root, &sources);
    sources.extend(vba);
    Ok(Project {
        config,
        context: Context {
            forms,
            ..Default::default()
        },
        sources,
    })
}

/// The type definitions of the standard modules of `vba/` that a source imports
/// (`import { … } from "vba:Module1"`, spec §14.7), made from their public declarations
/// ([`vba2ras::declarations`]). Each is a type definition module with the key
/// `vba:<module>`; a module that is not imported is not read.
pub fn load_vba_imports(root: &Path, sources: &[SourceInput]) -> Vec<SourceInput> {
    let mut wanted: Vec<String> = Vec::new();
    for src in sources {
        if src.kind == ModuleKind::TypeDef {
            continue;
        }
        let mut rest = src.text.as_str();
        while let Some(at) = rest.find("\"vba:") {
            rest = &rest[at + 5..];
            let end = rest.find(['"', '\n']).unwrap_or(rest.len());
            let name = rest[..end].trim();
            if !name.is_empty() && !wanted.iter().any(|w| w.eq_ignore_ascii_case(name)) {
                wanted.push(name.to_string());
            }
        }
    }
    if wanted.is_empty() {
        return Vec::new();
    }
    let dir = root.join("vba");
    let Ok(entries) = std::fs::read_dir(&dir) else {
        return Vec::new();
    };
    let mut files: Vec<PathBuf> = entries.flatten().map(|e| e.path()).collect();
    files.sort();
    let mut out = Vec::new();
    for path in files {
        let Some(stem) = path
            .file_stem()
            .and_then(|s| s.to_str())
            .map(str::to_string)
        else {
            continue;
        };
        let is_bas = path
            .extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("bas"));
        if !is_bas || !wanted.iter().any(|w| w.eq_ignore_ascii_case(&stem)) {
            continue;
        }
        let Ok(code) = std::fs::read_to_string(&path) else {
            continue;
        };
        let file = path
            .file_name()
            .and_then(|n| n.to_str())
            .unwrap_or_default();
        out.push(SourceInput {
            key: format!("vba:{stem}"),
            rel_path: format!("vba/{file}"),
            kind: ModuleKind::TypeDef,
            text: vba2ras::declarations(&code),
            path,
        });
    }
    out
}

/// The folders of `[[shared]]` (spec §15.2.1): each folder, and where its files are in the
/// project (`src`, `src/common`).
pub fn shared_dirs(root: &Path, config: &Config) -> Vec<(PathBuf, String)> {
    config
        .shared
        .iter()
        .map(|s| {
            (
                normalize_path(&root.join(&s.path)),
                s.into_dir().to_string(),
            )
        })
        .collect()
}

/// `a/b/../c` → `a/c`, without asking the file system: the paths of the files of a shared folder
/// (`checker/../common`) are those an editor has open (`common`).
fn normalize_path(path: &Path) -> PathBuf {
    use std::path::Component;
    let mut out = PathBuf::new();
    for c in path.components() {
        match c {
            Component::CurDir => {}
            Component::ParentDir
                if matches!(out.components().next_back(), Some(Component::Normal(_))) =>
            {
                out.pop();
            }
            c => out.push(c),
        }
    }
    out
}

/// Reads the modules of the folders of `[[shared]]` (spec §15.2.1). A file is a module of
/// `src/` at the place `into` gives it: its key and `import` path are those of a file there,
/// and its `rel_path` (what messages and source maps show) is where it is on disk, relative to
/// the project root (`../common/str.ras`).
pub fn load_shared(root: &Path, config: &Config) -> Result<Vec<SourceInput>, String> {
    let mut sources = Vec::new();
    for shared in &config.shared {
        let dir = normalize_path(&root.join(&shared.path));
        if !dir.is_dir() {
            return Err(ras_i18n::trf!(
                "共有するモジュールのフォルダー {} が見つかりません（ras.toml の shared.path = \"{}\"）",
                "The folder of shared modules {} was not found (shared.path = \"{}\" in ras.toml)",
                dir.display(),
                shared.path
            ));
        }
        let into = shared.into_dir();
        let mut files = Vec::new();
        walk(&dir, &mut files).map_err(|e| format!("{}: {e}", dir.display()))?;
        files.sort();
        for path in files {
            let rel = path
                .strip_prefix(&dir)
                .unwrap_or(&path)
                .to_string_lossy()
                .replace('\\', "/");
            let in_project = format!("{into}/{rel}");
            if config.test.is_test_file(&in_project) {
                continue;
            }
            let key = in_project
                .strip_prefix("src/")
                .unwrap_or(&in_project)
                .strip_suffix(".ras")
                .unwrap_or(&in_project)
                .to_string();
            let text =
                std::fs::read_to_string(&path).map_err(|e| format!("{}: {e}", path.display()))?;
            let text = text
                .strip_prefix('\u{feff}')
                .map(str::to_string)
                .unwrap_or(text);
            sources.push(SourceInput {
                rel_path: shared_display_path(root, &shared.path, &rel),
                kind: if rel.ends_with(".d.ras") {
                    ModuleKind::TypeDef
                } else {
                    ModuleKind::User
                },
                key,
                text,
                path,
            });
        }
    }
    Ok(sources)
}

/// Where the file `rel` of the shared folder `folder` (as `ras.toml` writes it) is, relative to
/// the project root and `/`-separated (`../common/str.ras`); absolute when it is on another drive.
fn shared_display_path(root: &Path, folder: &str, rel: &str) -> String {
    let folder = folder.replace('\\', "/");
    if !Path::new(&folder).is_absolute() && !folder.starts_with('/') {
        return normalize_rel(&format!("{folder}/{rel}"));
    }
    let target = Path::new(&folder).join(rel);
    if let (Ok(from), Ok(to)) = (root.canonicalize(), target.canonicalize()) {
        let a: Vec<_> = from.components().collect();
        let b: Vec<_> = to.components().collect();
        let common = a.iter().zip(&b).take_while(|(x, y)| x == y).count();
        // Paths on different drives have nothing in common (not even the drive).
        if common > 0 {
            let mut parts: Vec<String> = vec!["..".to_string(); a.len() - common];
            parts.extend(
                b[common..]
                    .iter()
                    .map(|c| c.as_os_str().to_string_lossy().to_string()),
            );
            return parts.join("/");
        }
    }
    target.to_string_lossy().replace('\\', "/")
}

/// `a/./b/../c` → `a/c`; leading `..` stay.
fn normalize_rel(path: &str) -> String {
    let mut parts: Vec<&str> = Vec::new();
    for seg in path.split('/') {
        match seg {
            "" | "." => {}
            ".." if parts.last().is_some_and(|p| *p != "..") => {
                parts.pop();
            }
            s => parts.push(s),
        }
    }
    parts.join("/")
}

/// Directory of the files of the sheets and of `ThisWorkbook` (spec §12.2): the VBE's
/// "Microsoft Excel Objects".
pub const OBJECTS_DIR: &str = "objects";

/// Path of the file of a sheet (by its code name) or of `ThisWorkbook`: `objects/<CodeName>.ras`.
pub fn object_code_path(root: &Path, code_name: &str) -> PathBuf {
    root.join(OBJECTS_DIR).join(format!("{code_name}.ras"))
}

/// Reads the files of the sheets and of `ThisWorkbook` of the project at `root`
/// (`objects/<CodeName>.ras`, spec §12.2). Sub-directories are not read.
pub fn load_objects(root: &Path) -> Result<Vec<SourceInput>, String> {
    let dir = root.join(OBJECTS_DIR);
    let Ok(entries) = std::fs::read_dir(&dir) else {
        return Ok(Vec::new());
    };
    let mut paths: Vec<PathBuf> = entries
        .flatten()
        .map(|e| e.path())
        .filter(|p| p.is_file())
        .collect();
    paths.sort();
    let mut sources = Vec::new();
    for path in paths {
        let file_name = path
            .file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_default();
        let Some(stem) = file_name.strip_suffix(".ras") else {
            continue;
        };
        if stem.ends_with(".d") {
            continue;
        }
        let text =
            std::fs::read_to_string(&path).map_err(|e| format!("{}: {e}", path.display()))?;
        let text = text
            .strip_prefix('\u{feff}')
            .map(str::to_string)
            .unwrap_or(text);
        sources.push(object_source(path.clone(), stem, text));
    }
    Ok(sources)
}

/// The source input of the file `objects/<name>.ras`.
pub fn object_source(path: PathBuf, name: &str, text: String) -> SourceInput {
    SourceInput {
        path,
        rel_path: format!("{OBJECTS_DIR}/{name}.ras"),
        key: format!("{}{name}", collect::OBJECT_KEY_PREFIX),
        kind: ModuleKind::User,
        text,
    }
}

/// Path of a form's RAS code-behind: `forms/<Name>.ras` (spec §14.11.1).
pub fn form_code_path(root: &Path, name: &str) -> PathBuf {
    root.join("forms").join(format!("{name}.ras"))
}

/// Reads the RAS code-behinds of the forms of the project at `root` (`forms/<Name>.ras`) and
/// the declarations (name and controls) of every `forms/<Name>.form.json`.
pub fn load_forms(root: &Path) -> Result<(Vec<SourceInput>, Vec<FormDecl>), String> {
    let dir = root.join("forms");
    let Ok(entries) = std::fs::read_dir(&dir) else {
        return Ok((Vec::new(), Vec::new()));
    };
    let mut paths: Vec<PathBuf> = entries
        .flatten()
        .map(|e| e.path())
        .filter(|p| p.is_file())
        .collect();
    paths.sort();
    let mut sources = Vec::new();
    let mut forms = Vec::new();
    for path in paths {
        let file_name = path
            .file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_default();
        if let Some(stem) = file_name.strip_suffix(".form.json") {
            let Ok(text) = std::fs::read_to_string(&path) else {
                continue;
            };
            if let Some(mut decl) = FormDecl::from_form_json(&text) {
                // The file name is the form's name (a mismatch is reported by the form checks).
                decl.name = stem.to_string();
                forms.push(decl);
            }
        } else if let Some(stem) = file_name.strip_suffix(".ras") {
            if stem.contains('.') {
                continue;
            }
            let text =
                std::fs::read_to_string(&path).map_err(|e| format!("{}: {e}", path.display()))?;
            let text = text
                .strip_prefix('\u{feff}')
                .map(str::to_string)
                .unwrap_or(text);
            sources.push(form_source(path.clone(), stem, text));
        }
    }
    Ok((sources, forms))
}

/// The source input of the code-behind `forms/<name>.ras`.
pub fn form_source(path: PathBuf, name: &str, text: String) -> SourceInput {
    SourceInput {
        path,
        rel_path: format!("forms/{name}.ras"),
        key: format!("{}{name}", collect::FORM_KEY_PREFIX),
        kind: ModuleKind::User,
        text,
    }
}

fn walk(dir: &Path, out: &mut Vec<PathBuf>) -> std::io::Result<()> {
    let entries = match std::fs::read_dir(dir) {
        Ok(e) => e,
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => return Ok(()),
        Err(e) => return Err(e),
    };
    for entry in entries {
        let path = entry?.path();
        if path.is_dir() {
            walk(&path, out)?;
        } else if path.extension().is_some_and(|e| e == "ras") {
            out.push(path);
        }
    }
    Ok(())
}

/// `file:line:col: severity[code]: message` lines for every diagnostic, sorted by position.
pub fn render_diagnostics(prog: &Program, diags: &[Diagnostic]) -> String {
    let mut items: Vec<&Diagnostic> = diags.iter().collect();
    items.sort_by_key(|d| (d.module, u32::from(d.span.start()), d.severity));
    let mut out = String::new();
    for d in items {
        let sev = match d.severity {
            Severity::Error => "error",
            Severity::Warning => "warning",
            Severity::Info => "info",
            Severity::Hint => "hint",
        };
        match d.module {
            Some(m) => {
                let md = &prog.modules[m];
                let (line, col) = md.line_col_utf16(u32::from(d.span.start()));
                out.push_str(&format!(
                    "{}:{}:{}: {sev}[{}]: {}\n",
                    md.rel_path,
                    line + 1,
                    col + 1,
                    d.code,
                    d.message
                ));
            }
            None => out.push_str(&format!("{sev}[{}]: {}\n", d.code, d.message)),
        }
    }
    out
}

/// Compiles in-memory sources (tests, playground). `files` are `(import key, text)` pairs.
pub fn compile_str(
    files: &[(&str, &str)],
    config: Config,
    opts: &BuildOptions,
) -> (Program, BuildOutput) {
    compile_str_in(files, config, Context::default(), opts)
}

/// [`compile_str`] of a project with a workbook or forms: `context` says what they are.
pub fn compile_str_in(
    files: &[(&str, &str)],
    config: Config,
    context: Context,
    opts: &BuildOptions,
) -> (Program, BuildOutput) {
    let sources = files
        .iter()
        .map(|(key, text)| match key.strip_prefix("objects/") {
            // `objects/Sheet1`: the file of a sheet or of `ThisWorkbook` (spec §12.2).
            Some(name) => object_source(
                PathBuf::from(format!("objects/{name}.ras")),
                name,
                (*text).to_string(),
            ),
            None => SourceInput {
                path: PathBuf::from(format!("src/{key}.ras")),
                rel_path: format!("src/{key}.ras"),
                key: (*key).to_string(),
                kind: if key.ends_with(".d") {
                    ModuleKind::TypeDef
                } else {
                    ModuleKind::User
                },
                text: (*text).to_string(),
            },
        })
        .collect();
    let prog = analyze(sources, config, context);
    let out = build(&prog, opts);
    (prog, out)
}

#[cfg(test)]
mod choose_text_tests {
    use super::choose_text;

    #[test]
    fn picks_one_of_the_two_strings() {
        let src = "a = __l(\"中止\", \"Stop\");\nb = __l(`x ${y}「\\``,\n  `x ${y} \\``); c = f__l(\"1\", \"2\");";
        assert_eq!(
            choose_text(src, true),
            "a = \"中止\";\nb = `x ${y}「\\``\n; c = f__l(\"1\", \"2\");"
        );
        assert_eq!(
            choose_text(src, false),
            "a = \"Stop\";\nb = `x ${y} \\``\n; c = f__l(\"1\", \"2\");"
        );
        assert_eq!(choose_text("__l(\"a\"", false), "__l(\"a\"");
    }
}
