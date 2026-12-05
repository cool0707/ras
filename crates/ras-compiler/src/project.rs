//! Reading a project (spec §15.1): what each file of its folder is, by its path from the
//! project root, whether the files come from the disk or from what an editor holds.

use std::path::{Path, PathBuf};

use crate::collect::{self, SourceInput};
use crate::config::{Config, Context, FormDecl};
use crate::model::{ModuleId, ModuleKind, Program};
use crate::{load_config, load_shared, load_vba_imports, OBJECTS_DIR};
use crate::{BuildOptions, BuildOutput};

/// What a file of a project is, by its path from the project root.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum FileKind {
    /// `src/**/*.ras`: a module; `key` is its path in `src/` without `.ras`.
    Module { key: String },
    /// `src/**/*.d.ras`, `types/**/*.ras`: type definitions; `key` as for a module.
    TypeDef { key: String },
    /// `objects/<name>.ras`: the module of a sheet or of `ThisWorkbook` (spec §12.2).
    Object { name: String },
    /// `forms/<name>.ras`: the code-behind of a form (spec §14.11.1).
    FormCode { name: String },
    /// `forms/<name>.form.json`: the design of a form.
    FormDesign { name: String },
    /// A test file (`[test] include`, spec §14.12.2).
    Test,
    /// Another `.ras` file of `test/`: a helper of the tests.
    TestHelper,
}

impl FileKind {
    /// A test file or a helper of the tests: no part of what is built into the workbook.
    pub fn is_test(&self) -> bool {
        matches!(self, FileKind::Test | FileKind::TestHelper)
    }
}

/// What the file `rel` (relative to the project root, `/`-separated) is; `None` for a file
/// that holds no source of the project.
pub fn file_kind(rel: &str, config: &Config) -> Option<FileKind> {
    if let Some(name) = rel
        .strip_prefix("forms/")
        .and_then(|n| n.strip_suffix(".form.json"))
        .filter(|n| !n.is_empty() && !n.contains('/'))
    {
        return Some(FileKind::FormDesign {
            name: name.to_string(),
        });
    }
    let stem = rel.strip_suffix(".ras")?;
    let typedef = rel.ends_with(".d.ras");
    let is_test = config.test.is_test_file(rel);
    let (top, _) = rel.split_once('/').unwrap_or(("", rel));
    match top {
        "build" | "node_modules" | "vba" => return None,
        // A test file among the type definitions is no file of the project.
        "types" => {
            return (!is_test).then(|| FileKind::TypeDef {
                key: stem["types/".len()..].to_string(),
            })
        }
        _ => {}
    }
    if is_test {
        return (!typedef).then_some(FileKind::Test);
    }
    if let Some(key) = stem.strip_prefix("src/") {
        let key = key.to_string();
        return Some(if typedef {
            FileKind::TypeDef { key }
        } else {
            FileKind::Module { key }
        });
    }
    if let Some(name) = stem.strip_prefix(&format!("{OBJECTS_DIR}/")) {
        return (!name.contains('/') && !typedef).then(|| FileKind::Object {
            name: name.to_string(),
        });
    }
    if let Some(name) = stem.strip_prefix("forms/") {
        return (!name.contains(['.', '/'])).then(|| FileKind::FormCode {
            name: name.to_string(),
        });
    }
    (rel.starts_with("test/") && !typedef).then_some(FileKind::TestHelper)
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

/// Whether two paths name the same file (an editor's and the disk's spelling of it may differ
/// in case and separators).
pub fn same_file(a: &Path, b: &Path) -> bool {
    let norm = |p: &Path| p.to_string_lossy().replace('\\', "/").to_lowercase();
    a == b
        || norm(a) == norm(b)
        || matches!((a.canonicalize(), b.canonicalize()), (Ok(x), Ok(y)) if x == y)
}

/// A project as it is read from its folder: what [`crate::analyze`] takes.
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
    /// A project of `ras.toml` with no files yet.
    pub fn new(config: Config) -> Self {
        Project {
            config,
            ..Default::default()
        }
    }

    /// [`crate::analyze`] of the project.
    pub fn analyze(self) -> Program {
        crate::analyze(self.sources, self.config, self.context)
    }

    /// Analyses the project as an editor shows it: with its tests (their diagnostics,
    /// completion, ...), and, when it has tests, without them for the build.
    pub fn analyze_for_editor(self) -> EditorAnalysis {
        let without_tests = self.has_tests().then(|| self.without_tests().analyze());
        EditorAnalysis {
            prog: self.analyze(),
            without_tests,
        }
    }

    /// Whether the project holds tests (test files or helpers of `test/`).
    pub fn has_tests(&self) -> bool {
        self.sources.iter().any(is_test_source)
    }

    /// The project without its tests: what is built into the workbook (`ras build`).
    pub fn without_tests(&self) -> Project {
        let mut context = self.context.clone();
        context.test_files.clear();
        Project {
            config: self.config.clone(),
            context,
            sources: self
                .sources
                .iter()
                .filter(|s| !is_test_source(s))
                .cloned()
                .collect(),
        }
    }

    /// Adds the file `rel` (relative to the project root) with its text, as what
    /// [`file_kind`] says it is. Returns what it is; `None` (and nothing added) for a file that
    /// holds no source of the project.
    pub fn add_file(&mut self, rel: &str, path: PathBuf, text: &str) -> Option<FileKind> {
        let kind = file_kind(rel, &self.config)?;
        // A leading byte-order mark is not part of the source.
        let text = text.strip_prefix('\u{feff}').unwrap_or(text).to_string();
        let module = |key: &str, kind: ModuleKind| SourceInput {
            path: path.clone(),
            rel_path: rel.to_string(),
            key: key.to_string(),
            kind,
            text: text.clone(),
        };
        match &kind {
            FileKind::Module { key } => self.sources.push(module(key, ModuleKind::User)),
            FileKind::TypeDef { key } => self.sources.push(module(key, ModuleKind::TypeDef)),
            FileKind::Object { name } => self.sources.push(object_source(path, name, text)),
            FileKind::FormCode { name } => self.sources.push(form_source(path, name, text)),
            FileKind::FormDesign { name } => {
                self.context.forms.retain(|f| f.name != *name);
                if let Some(mut decl) = FormDecl::from_form_json(&text) {
                    // The file name is the form's name (a mismatch is reported by the form checks).
                    decl.name = name.clone();
                    self.context.forms.push(decl);
                }
            }
            FileKind::Test | FileKind::TestHelper => {
                if kind == FileKind::Test {
                    self.context.test_files.push(rel.to_string());
                }
                let key = format!("{}{}", collect::TEST_KEY_PREFIX, stem_of(rel));
                self.sources.push(module(&key, ModuleKind::User));
            }
        }
        Some(kind)
    }

    /// Puts `text`, what an editor holds for the file at `path`, in place of what was read
    /// from the disk. A file the project does not have yet is added as what its place in the
    /// project (`root`) makes it; a file outside any project is a module of its own.
    pub fn overlay(&mut self, root: Option<&Path>, path: &Path, text: &str) {
        if let Some(s) = self.sources.iter_mut().find(|s| same_file(&s.path, path)) {
            s.text = text.to_string();
            return;
        }
        let rel = root
            .and_then(|r| path.strip_prefix(r).ok())
            .map(|p| p.to_string_lossy().replace('\\', "/"));
        if let Some(rel) = rel {
            if self.add_file(&rel, path.to_path_buf(), text).is_some() {
                return;
            }
        }
        let name = path
            .file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_default();
        self.sources.push(SourceInput {
            path: path.to_path_buf(),
            rel_path: name.clone(),
            key: name.trim_end_matches(".ras").to_string(),
            kind: if name.ends_with(".d.ras") {
                ModuleKind::TypeDef
            } else {
                ModuleKind::User
            },
            text: text.to_string(),
        });
    }
}

/// A project analysed as an editor shows it ([`Project::analyze_for_editor`]).
pub struct EditorAnalysis {
    /// The project with its tests.
    pub prog: Program,
    /// The project without them, when it has tests: what is built.
    without_tests: Option<Program>,
}

impl EditorAnalysis {
    /// Builds the VBA as `ras build` does, without the tests: an error in a test does not keep
    /// it from being built. Its diagnostics and notes are about the modules of `prog`.
    pub fn build(&self, opts: &BuildOptions) -> BuildOutput {
        let Some(from) = &self.without_tests else {
            return crate::build(&self.prog, opts);
        };
        let mut out = crate::build(from, opts);
        let map = |m: ModuleId| {
            let md = &from.modules[m];
            self.prog
                .modules
                .iter()
                .position(|x| x.kind == md.kind && x.key == md.key)
        };
        for d in &mut out.diagnostics {
            d.module = d.module.and_then(map);
        }
        let notes = std::mem::take(&mut out.notes);
        out.notes = notes
            .into_iter()
            .filter_map(|(m, note)| Some((map(m)?, note)))
            .collect();
        out
    }
}

/// A new standard module `src/…/<stem>.ras` ([`new_module`]).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct NewModule {
    /// The VBA module it becomes.
    pub vba_name: String,
    /// Why it cannot be made: a name that cannot be one, or one a module, a form or a sheet
    /// of the project has.
    pub error: Option<String>,
}

/// What a new standard module named `stem` (its file name without `.ras`) would be in the
/// project `prog`.
pub fn new_module(prog: &Program, stem: &str) -> NewModule {
    let vba_name = collect::vba_module_name(stem);
    let taken = || {
        prog.modules
            .iter()
            .filter(|m| m.kind == ModuleKind::User && !m.is_bundled() && !m.is_test())
            .map(|m| m.vba_name.as_str())
            .chain(prog.context.forms.iter().map(|f| f.name.as_str()))
            .any(|n| n.eq_ignore_ascii_case(&vba_name))
    };
    let error = if stem.is_empty() {
        Some(ras_i18n::tr!("名前を入力してください。", "Enter a name.").to_string())
    } else if !stem
        .chars()
        .all(|c| c.is_ascii_alphanumeric() || c == '_' || c == '-')
    {
        Some(
            ras_i18n::tr!(
                "英数字と _ - だけからなる名前を入力してください。",
                "Enter a name made of letters, digits, _ and - only."
            )
            .to_string(),
        )
    } else if vba_name.eq_ignore_ascii_case("vba") {
        Some(ras_i18n::tr!("この名前は使えません。", "This name cannot be used.").to_string())
    } else if taken() {
        Some(ras_i18n::trf!(
            "VBA のモジュール名 {vba_name} は、ほかのモジュール・フォーム・シートが使っています。",
            "The VBA module name {vba_name} is used by another module, form or sheet."
        ))
    } else {
        None
    };
    NewModule { vba_name, error }
}

/// A test file or a helper of the tests, as [`Project::add_file`] adds them.
fn is_test_source(s: &SourceInput) -> bool {
    s.kind == ModuleKind::User && s.key.starts_with(collect::TEST_KEY_PREFIX)
}

/// `rel` without `.ras`.
fn stem_of(rel: &str) -> &str {
    rel.strip_suffix(".ras").unwrap_or(rel)
}

/// Reads `ras.toml` and every source file of the project rooted at `root` (spec §15.1).
/// Files matching `[test] include` are tests, wherever they are: they are left out.
pub fn load_project(root: &Path) -> Result<Project, String> {
    read_project(root, false)
}

/// Reads the project as [`load_project`] does, with its tests (spec §14.12.2): the test files
/// (`[test] include`, `test/**/*.test.ras`) and the helper modules of `test/`. They are
/// type-checked and run by `ras test`, and are no part of what is built into the workbook.
pub fn load_project_with_tests(root: &Path) -> Result<Project, String> {
    read_project(root, true)
}

fn read_project(root: &Path, tests: bool) -> Result<Project, String> {
    let mut project = Project::new(load_config(root)?);
    let mut files = Vec::new();
    if tests {
        walk(root, root, &mut files).map_err(|e| format!("{}: {e}", root.display()))?;
    } else {
        for dir in ["src", "types", OBJECTS_DIR, "forms"] {
            let dir = root.join(dir);
            walk(root, &dir, &mut files).map_err(|e| format!("{}: {e}", dir.display()))?;
        }
    }
    let mut files: Vec<(String, PathBuf, FileKind)> = files
        .into_iter()
        .filter_map(|path| {
            let rel = path
                .strip_prefix(root)
                .unwrap_or(&path)
                .to_string_lossy()
                .replace('\\', "/");
            let kind = file_kind(&rel, &project.config)?;
            (tests || !kind.is_test()).then_some((rel, path, kind))
        })
        .collect();
    // In the order the modules have always had: `src/`, `types/`, the shared folders, the
    // forms, the sheets, then the tests.
    let order = |rel: &str, kind: &FileKind| match kind {
        FileKind::Module { .. } | FileKind::TypeDef { .. } if rel.starts_with("src/") => 0,
        FileKind::Module { .. } | FileKind::TypeDef { .. } => 1,
        FileKind::FormCode { .. } | FileKind::FormDesign { .. } => 3,
        FileKind::Object { .. } => 4,
        FileKind::Test | FileKind::TestHelper => 6,
    };
    files.sort_by(|a, b| (order(&a.0, &a.2), &a.0).cmp(&(order(&b.0, &b.2), &b.0)));
    // The shared folders come before the forms, and the `vba:` imports (of what the
    // modules import) after the sheets.
    let mut shared = false;
    let mut vba = false;
    for (rel, path, kind) in files {
        let at = order(&rel, &kind);
        if !shared && at > 2 {
            project.sources.extend(load_shared(root, &project.config)?);
            shared = true;
        }
        if !vba && at > 5 {
            let imports = load_vba_imports(root, &project.sources);
            project.sources.extend(imports);
            vba = true;
        }
        let text = match std::fs::read_to_string(&path) {
            Ok(t) => t,
            // An unreadable design is reported by the checks of the forms.
            Err(_) if matches!(kind, FileKind::FormDesign { .. }) => continue,
            Err(e) => return Err(format!("{}: {e}", path.display())),
        };
        project.add_file(&rel, path, &text);
    }
    if !shared {
        project.sources.extend(load_shared(root, &project.config)?);
    }
    if !vba {
        let imports = load_vba_imports(root, &project.sources);
        project.sources.extend(imports);
    }
    Ok(project)
}

/// The files of `dir` and of its folders that may be sources of the project: not those of
/// `build/`, `node_modules/` and `vba/` of the root, nor of hidden folders.
fn walk(root: &Path, dir: &Path, out: &mut Vec<PathBuf>) -> std::io::Result<()> {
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
            if dir == root && matches!(name.as_str(), "build" | "node_modules" | "vba")
                || name.starts_with('.')
            {
                continue;
            }
            walk(root, &path, out)?;
        } else if name.ends_with(".ras") || name.ends_with(".form.json") {
            out.push(path);
        }
    }
    Ok(())
}

/// Reads the RAS code-behinds of the forms of the project at `root` (`forms/<Name>.ras`) and
/// the declarations (name and controls) of every `forms/<Name>.form.json`.
pub fn load_forms(root: &Path) -> Result<(Vec<SourceInput>, Vec<FormDecl>), String> {
    let mut project = Project::default();
    let mut files = Vec::new();
    let dir = root.join("forms");
    walk(root, &dir, &mut files).map_err(|e| format!("{}: {e}", dir.display()))?;
    files.sort();
    for path in files {
        let rel = path
            .strip_prefix(root)
            .unwrap_or(&path)
            .to_string_lossy()
            .replace('\\', "/");
        let text = match std::fs::read_to_string(&path) {
            Ok(t) => t,
            Err(_) if !rel.ends_with(".ras") => continue,
            Err(e) => return Err(format!("{}: {e}", path.display())),
        };
        project.add_file(&rel, path, &text);
    }
    Ok((project.sources, project.context.forms))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn kind(rel: &str) -> Option<FileKind> {
        file_kind(rel, &Config::default())
    }

    #[test]
    fn files_are_known_by_their_place_in_the_project() {
        let module = |k: &str| Some(FileKind::Module { key: k.into() });
        let typedef = |k: &str| Some(FileKind::TypeDef { key: k.into() });
        assert_eq!(kind("src/main.ras"), module("main"));
        assert_eq!(kind("src/lib/str.ras"), module("lib/str"));
        assert_eq!(kind("src/api.d.ras"), typedef("api.d"));
        assert_eq!(kind("types/excel.d.ras"), typedef("excel.d"));
        assert_eq!(
            kind("objects/Sheet1.ras"),
            Some(FileKind::Object {
                name: "Sheet1".into()
            })
        );
        // Only the files directly in `objects/`, and no type definitions there.
        assert_eq!(kind("objects/sub/Sheet1.ras"), None);
        assert_eq!(kind("objects/Sheet1.d.ras"), None);
        assert_eq!(
            kind("forms/frmInput.ras"),
            Some(FileKind::FormCode {
                name: "frmInput".into()
            })
        );
        assert_eq!(
            kind("forms/frmInput.form.json"),
            Some(FileKind::FormDesign {
                name: "frmInput".into()
            })
        );
        // By default the tests are those of `test/` (`[test] include`).
        assert_eq!(kind("src/a.test.ras"), module("a.test"));
        assert_eq!(kind("test/a.test.ras"), Some(FileKind::Test));
        assert_eq!(kind("test/helper.ras"), Some(FileKind::TestHelper));
        assert_eq!(kind("test/helper.d.ras"), None);
        assert_eq!(kind("build/Main.ras"), None);
        assert_eq!(kind("notes.ras"), None);
        assert_eq!(kind("src/readme.md"), None);
    }

    #[test]
    fn an_editor_buffer_replaces_the_file_or_is_added_by_its_place() {
        let root = Path::new("/p");
        let mut project = Project::default();
        project.add_file("src/a.ras", root.join("src/a.ras"), "\u{feff}old");
        assert_eq!(project.sources[0].text, "old");
        project.overlay(Some(root), &root.join("src/a.ras"), "new");
        assert_eq!(project.sources[0].text, "new");
        project.overlay(Some(root), &root.join("src/lib/b.ras"), "b");
        assert_eq!(project.sources[1].key, "lib/b");
        project.overlay(Some(root), &root.join("test/b.test.ras"), "t");
        assert_eq!(project.context.test_files, ["test/b.test.ras"]);
        assert!(project.has_tests());
        assert!(!project.without_tests().has_tests());
        project.overlay(Some(root), Path::new("/elsewhere/c.ras"), "c");
        assert_eq!(project.sources.last().unwrap().key, "c");
    }

    #[test]
    fn a_new_module_takes_a_name_no_module_form_or_sheet_has() {
        let mut project = Project::default();
        let root = Path::new("/p");
        for (rel, text) in [
            ("src/lib/str_util.ras", "export function f() {}"),
            ("objects/Sheet1.ras", ""),
            ("forms/frmInput.form.json", "{}"),
            ("test/report.test.ras", ""),
        ] {
            project.add_file(rel, root.join(rel), text);
        }
        project.context.forms.push(FormDecl {
            name: "frmInput".into(),
            ..Default::default()
        });
        let prog = project.analyze();
        let ok = |stem: &str| new_module(&prog, stem).error.is_none();
        assert_eq!(new_module(&prog, "report").vba_name, "Report");
        assert!(ok("report"), "a test is no module of the workbook");
        assert!(!ok("str-util"));
        assert!(!ok("sheet1"));
        assert!(!ok("frm_input"));
        assert!(!ok(""));
        assert!(!ok("a b"));
        assert!(!ok("vba"));
        // A reserved word becomes another name (spec §15.1).
        assert_eq!(new_module(&prog, "circle").vba_name, "Circle_");
    }
}
