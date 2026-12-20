//! The VBA of a workbook converted to a RAS project in memory, to run it as it is on the
//! JavaScript run time (RAS language specification §14.10.12): what `ras run --vba` and RAS
//! on web do with a workbook that has no RAS sources.
//!
//! Unlike the take-over of a sync ([`crate::import`]), nobody corrects the result, and
//! nothing is written: [`convert`] returns the files of the project. A statement that cannot
//! be converted raises an error when it is reached (`vba2ras::convert_running`); a procedure
//! whose conversion does not compile stays VBA, and calling it raises an error. What cannot
//! run is listed in [`Converted::modules`], so that it can be shown before anything runs.

use std::path::PathBuf;

use ras_compiler::collect::vba_module_name;
use ras_compiler::vba2ras::{self, Peer, Stub, Target};
use ras_compiler::{Config, FormControl, FormDecl, Project};
use ras_ovba::{ModuleKind, UserForm};

use crate::import::{BookModule, ImportKind};

/// The workbook whose VBA is converted.
pub struct Source<'a> {
    /// Its file name (`Book.xlsm`): the `workbook` of the project.
    pub file_name: &'a str,
    /// The components of its VBA project.
    pub modules: &'a [BookModule],
    /// The code name of the workbook (`ThisWorkbook`); the other document modules are sheets.
    pub workbook_code_name: &'a str,
    /// Its sheets: (code name, name on the tab).
    pub sheets: &'a [(String, String)],
    /// The ActiveX controls on the sheets, by the sheet's code name.
    pub sheet_controls: &'a [FormDecl],
    /// The designers of its user forms.
    pub forms: &'a [UserForm],
    /// The code page of the VBA project.
    pub codepage: u16,
}

/// A file of the converted project.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct File {
    /// Its path from the project root (`src/Module1.ras`).
    pub path: String,
    /// Its text.
    pub text: String,
}

/// A procedure that was converted but cannot run to its end as the VBA does.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Partial {
    /// Its name in the VBA.
    pub procedure: String,
    /// The statements that could not be converted.
    pub stubs: Vec<Stub>,
}

/// What became of a component of the workbook.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Module {
    /// Its name in the workbook.
    pub name: String,
    /// What it is.
    pub kind: ImportKind,
    /// The RAS file it became.
    pub path: String,
    /// The procedures converted, by their names in the VBA ([`Module::partial`] included).
    pub procedures: Vec<String>,
    /// The procedures with statements that could not be converted: they raise an error when
    /// such a statement is reached.
    pub partial: Vec<Partial>,
    /// The procedures that could not be converted at all: calling one raises an error.
    pub kept: Vec<String>,
    /// What could not be converted outside the procedures (declarations): (line of `path`, message).
    pub notes: Vec<(usize, String)>,
    /// What the design of a form could not carry over.
    pub warnings: Vec<String>,
    /// For each line of the RAS file, the line of the component's code pane it was converted
    /// from (1-based; 0 for none): the debug run of the VBA maps the RAS back to it.
    pub lines: Vec<usize>,
}

/// Result of [`convert`].
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Converted {
    /// The project: `ras.toml` and the converted files.
    pub files: Vec<File>,
    /// The components converted.
    pub modules: Vec<Module>,
    /// Components that were not converted, with the reason.
    pub skipped: Vec<String>,
    /// What still does not compile (`path:line: code message`): nothing can run then.
    pub errors: Vec<String>,
}

impl Converted {
    /// Number of procedures converted, and of those among them that cannot run to their end.
    pub fn counts(&self) -> (usize, usize, usize) {
        let all = self.modules.iter().map(|m| m.procedures.len()).sum();
        let partial = self.modules.iter().map(|m| m.partial.len()).sum();
        let kept = self.modules.iter().map(|m| m.kept.len()).sum();
        (all, partial, kept)
    }

    /// Lines that tell what was converted and what cannot run.
    pub fn messages(&self) -> Vec<String> {
        let mut out = Vec::new();
        let (all, partial, kept) = self.counts();
        out.push(ras_i18n::trf!(
            "ブックの VBA を変換しました: モジュール {} 個、プロシージャ {} 個（うち一部が動かないもの {partial} 個、動かないもの {kept} 個）",
            "Converted the VBA of the workbook: {} modules, {} procedures ({partial} of them run in part, {kept} cannot run)",
            self.modules.len(),
            all + kept
        ));
        for m in &self.modules {
            for name in &m.kept {
                out.push(ras_i18n::trf!(
                    "  {}.{name}: 変換できないため動きません（呼び出すとエラーになります）",
                    "  {}.{name}: could not be converted and cannot run (calling it raises an error)",
                    m.name
                ));
            }
            for p in &m.partial {
                for s in &p.stubs {
                    out.push(if s.raises {
                        ras_i18n::trf!(
                            "  {}.{}: `{}` は動きません（ここでエラーになります）: {}",
                            "  {}.{}: `{}` cannot run (it raises an error there): {}",
                            m.name,
                            p.procedure,
                            s.source,
                            s.reason
                        )
                    } else {
                        format!("  {}.{}: {}", m.name, p.procedure, s.reason)
                    });
                }
            }
            for (line, message) in &m.notes {
                out.push(format!("  {}:{line}: {message}", m.path));
            }
            for w in &m.warnings {
                out.push(format!("  {}: {w}", m.name));
            }
        }
        out.extend(self.skipped.iter().cloned());
        if !self.errors.is_empty() {
            out.push(
                ras_i18n::tr!(
                    "変換した結果をコンパイルできないため、実行できません:",
                    "The conversion does not compile, so nothing can run:"
                )
                .to_string(),
            );
            out.extend(self.errors.iter().map(|e| format!("  {e}")));
        }
        out
    }
}

/// A component being converted.
struct Unit {
    name: String,
    kind: ImportKind,
    /// Its code pane.
    code: String,
    /// The RAS file it becomes.
    path: String,
    controls: Vec<FormControl>,
    form: Option<FormDecl>,
    /// The procedures to keep as VBA: their conversion does not compile.
    keep: Vec<String>,
    /// The names its procedures use without declaring them (a module without `Option
    /// Explicit`): variables of each procedure that writes them, as VBA makes them.
    implicit: Vec<String>,
    converted: vba2ras::Converted,
    warnings: Vec<String>,
}

impl Unit {
    fn convert(&mut self, peers: &[Peer]) {
        let target = match self.kind {
            ImportKind::Document { workbook } => Target::Document {
                code_name: &self.name,
                workbook,
                controls: &self.controls,
            },
            ImportKind::Class => Target::Class { name: &self.name },
            ImportKind::Form => match &self.form {
                Some(form) => Target::Form(form),
                None => return,
            },
            ImportKind::Standard => Target::Standard,
        };
        self.converted =
            vba2ras::convert_running(&self.code, &target, peers, &self.keep, &self.implicit);
    }

    /// The procedure of the VBA the line `line` (1-based) of the converted file is in.
    fn procedure_at(&self, line: usize) -> Option<&str> {
        self.converted
            .procs
            .iter()
            .find(|(from, to, _)| (*from..=*to).contains(&line))
            .map(|(_, _, name)| name.as_str())
    }
}

/// The lines of the VBA (`lines`, one for each line of `text`) of the lines of `text` once
/// `fixes` are applied to it as [`ras_compiler::apply_fixes`] applies them: a line of a
/// replacement is of the line the replaced text starts on.
fn fixed_lines(text: &str, fixes: &[&ras_compiler::Fix], lines: &[usize]) -> Vec<usize> {
    let mut sorted: Vec<&ras_compiler::Fix> = fixes.to_vec();
    sorted.sort_by_key(|f| u32::from(f.span.start()));
    let of = |line: usize| lines.get(line).copied().unwrap_or(0);
    let bytes = text.as_bytes();
    let mut out = vec![of(0)];
    // The line of `text` at `pos`.
    let mut line = 0usize;
    let mut pos = 0usize;
    for f in sorted {
        let (start, end) = (
            u32::from(f.span.start()) as usize,
            u32::from(f.span.end()) as usize,
        );
        if start < pos || end > text.len() {
            continue;
        }
        for b in &bytes[pos..start] {
            if *b == b'\n' {
                line += 1;
                out.push(of(line));
            }
        }
        out.extend(f.replacement.matches('\n').map(|_| of(line)));
        line += bytes[start..end].iter().filter(|b| **b == b'\n').count();
        pos = end;
    }
    for b in &bytes[pos..] {
        if *b == b'\n' {
            line += 1;
            out.push(of(line));
        }
    }
    // (`text` ends with a line end: no line after it.)
    if text.ends_with('\n') {
        out.pop();
    }
    out
}

fn code_pane(code: &str) -> String {
    code.replace("\r\n", "\n")
        .lines()
        .skip_while(|l| l.starts_with("Attribute ") || l.starts_with("VERSION "))
        .map(|l| format!("{l}\n"))
        .collect()
}

/// Whether `name` can be a variable that VBA makes up: a name, not a constant of a library
/// (`xlUp`, `vbYes`, `msoBarPopup`, `fmAlignLeft`, `adOpenStatic`).
fn is_variable_name(name: &str) -> bool {
    let library = ["xl", "vb", "mso", "fm", "ad"].iter().any(|p| {
        name.strip_prefix(p)
            .is_some_and(|rest| rest.starts_with(|c: char| c.is_ascii_uppercase()))
    });
    !library
        && name.chars().next().is_some_and(|c| !c.is_ascii_digit())
        && name.chars().all(|c| c.is_alphanumeric() || c == '_')
}

fn has_code(code: &str) -> bool {
    code.lines().map(str::trim).any(|l| {
        !l.is_empty()
            && !l.starts_with('\'')
            && !l.starts_with("Attribute ")
            && !l.to_ascii_lowercase().starts_with("option ")
            && !l.to_ascii_lowercase().starts_with("rem ")
    })
}

fn toml_string(text: &str) -> String {
    format!("\"{}\"", text.replace('\\', "\\\\").replace('"', "\\\""))
}

/// The `ras.toml` of the converted project.
fn project_toml(source: &Source) -> String {
    let stem = source
        .file_name
        .rsplit_once('.')
        .map_or(source.file_name, |(stem, _)| stem);
    format!(
        "[project]\nname = {}\nworkbook = {}\n\n[target]\nhost = \"excel\"\ncodepage = {}\nvba-run = true\n",
        toml_string(stem),
        toml_string(source.file_name),
        source.codepage
    )
}

/// The controls of a form of a workbook as the compiler takes them (for the code editor's
/// completion of `Me.`), or `None` when its designer cannot be read.
pub fn form_decl(form: &UserForm, codepage: u16) -> Option<FormDecl> {
    design(form, codepage).ok().map(|d| d.1)
}

/// The design of a form in memory: its `.form.json`, and the form as the compiler takes it.
/// The pictures of the form are left out (there are no files to keep them in).
fn design(form: &UserForm, codepage: u16) -> Result<(String, FormDecl, Vec<String>), String> {
    let name = &form.name;
    if form.streams.is_empty() {
        return Err(ras_i18n::trf!(
            "フォーム `{name}` のデザイナーのデータがブックにありません",
            "The workbook has no designer data for the form `{name}`"
        ));
    }
    let snapshot = crate::snapshot(name, &form.streams, &form.storages, codepage)
        .map_err(|e| ras_i18n::trf!("フォーム `{name}`: {e}", "Form `{name}`: {e}"))?;
    let mut spec = snapshot.spec;
    spec.warnings = None;
    crate::progress::collapse(&mut spec);
    crate::picker::collapse(&mut spec);
    crate::placeholder::collapse(&mut spec);
    let decl = crate::workspace::decl_of(&spec);
    let mut warnings: Vec<String> = snapshot
        .warnings
        .iter()
        .map(|w| {
            if w.control.is_empty() {
                w.message.clone()
            } else {
                format!("{}: {}", w.control, w.message)
            }
        })
        .collect();
    if !snapshot.pictures.is_empty() {
        warnings.push(
            ras_i18n::tr!(
                "フォームの画像は表示されません",
                "the pictures of the form are not shown"
            )
            .to_string(),
        );
    }
    Ok((spec.to_json(), decl, warnings))
}

/// Converts the VBA of a workbook to a RAS project (see the module documentation).
pub fn convert(source: &Source) -> Converted {
    let mut out = Converted::default();
    let toml = project_toml(source);
    let mut files: Vec<File> = Vec::new();
    let mut units: Vec<Unit> = Vec::new();
    for module in source.modules {
        let code = code_pane(&module.code);
        let kind = match module.kind {
            ModuleKind::Standard => ImportKind::Standard,
            ModuleKind::Class => ImportKind::Class,
            ModuleKind::Form => ImportKind::Form,
            ModuleKind::Document => ImportKind::Document {
                workbook: module.name.eq_ignore_ascii_case(source.workbook_code_name),
            },
            #[allow(unreachable_patterns)]
            _ => continue,
        };
        let name = module.name.clone();
        let mut unit = Unit {
            path: match kind {
                ImportKind::Document { workbook: true } => {
                    format!("{}/ThisWorkbook.ras", ras_compiler::OBJECTS_DIR)
                }
                ImportKind::Document { workbook: false } => {
                    format!("{}/{name}.ras", ras_compiler::OBJECTS_DIR)
                }
                ImportKind::Form => format!("forms/{name}.ras"),
                _ => format!("src/{name}.ras"),
            },
            controls: source
                .sheet_controls
                .iter()
                .find(|d| d.name.eq_ignore_ascii_case(&name))
                .map(|d| d.controls.clone())
                .unwrap_or_default(),
            name,
            kind,
            code,
            form: None,
            keep: Vec::new(),
            implicit: Vec::new(),
            converted: vba2ras::Converted::default(),
            warnings: Vec::new(),
        };
        if kind == ImportKind::Form {
            // (A form without code still has its design: another module may show it.)
            let found = source
                .forms
                .iter()
                .find(|f| f.name.eq_ignore_ascii_case(&unit.name))
                .ok_or_else(|| {
                    ras_i18n::trf!(
                        "フォーム `{}` のデザイナーのデータがブックにありません",
                        "The workbook has no designer data for the form `{}`",
                        unit.name
                    )
                })
                .and_then(|form| design(form, source.codepage));
            match found {
                Ok((json, decl, warnings)) => {
                    files.push(File {
                        path: format!("forms/{}.form.json", unit.name),
                        text: json,
                    });
                    unit.form = Some(decl);
                    unit.warnings = warnings;
                    unit.code = crate::codebehind::code_behind(&unit.code);
                }
                Err(e) => {
                    out.skipped.push(ras_i18n::trf!(
                        "ユーザーフォーム `{}` は変換できませんでした: {e}",
                        "The user form `{}` could not be converted: {e}",
                        unit.name
                    ));
                    continue;
                }
            }
        } else if !has_code(&unit.code) {
            continue;
        }
        if matches!(kind, ImportKind::Standard | ImportKind::Class)
            && !vba_module_name(&unit.name).eq_ignore_ascii_case(&unit.name)
        {
            out.skipped.push(ras_i18n::trf!(
                "モジュール `{}` は、RAS のモジュール名にできない名前のため変換できませんでした",
                "The module `{}` could not be converted: its name cannot be the name of a RAS module",
                unit.name
            ));
            continue;
        }
        units.push(unit);
    }

    // Names the converted modules make public to each other.
    let peers: Vec<Peer> = units
        .iter()
        .map(|u| {
            let target = match u.kind {
                ImportKind::Document { workbook } => Target::Document {
                    code_name: &u.name,
                    workbook,
                    controls: &u.controls,
                },
                ImportKind::Class => Target::Class { name: &u.name },
                // (The public procedures of a form: its event procedures are private.)
                ImportKind::Standard | ImportKind::Form => Target::Standard,
            };
            Peer {
                vba_name: u.name.clone(),
                key: match u.kind {
                    ImportKind::Document { workbook: true } => "ThisWorkbook".to_string(),
                    ImportKind::Form => String::new(),
                    _ => u.name.clone(),
                },
                document: matches!(u.kind, ImportKind::Document { .. }),
                names: vba2ras::public_names(&u.code, &target),
                form: u.kind == ImportKind::Form,
                spellings: vba2ras::spellings(&u.code),
            }
        })
        .collect();
    for u in &mut units {
        u.convert(&peers);
    }
    // `Debug.Print` as VBA writes it, for the modules that print (and for the checks below).
    let print_path = format!("src/{}.ras", vba2ras::PRINT_MODULE);
    let print_import = format!("from \"src/{}\";", vba2ras::PRINT_MODULE);
    if units
        .iter()
        .any(|u| u.converted.text.contains(&print_import))
    {
        files.push(File {
            path: print_path,
            text: vba2ras::PRINT_MODULE_TEXT.to_string(),
        });
    }

    // The types are only known once every converted file is in the project: what the checker
    // knows how to correct is corrected (as the take-over does, `ras_sync::repair_imported`),
    // and a procedure that still does not compile stays VBA.
    let analyze = |units: &[Unit], files: &[File]| -> Result<ras_compiler::Program, String> {
        let config = Config::from_toml(&toml).map_err(|e| format!("ras.toml: {e}"))?;
        let mut project = Project::new(config);
        project.context.sheet_code_names = source.sheets.iter().map(|s| s.0.clone()).collect();
        project.context.sheet_names = source.sheets.iter().map(|s| s.1.clone()).collect();
        project.context.sheet_controls = source.sheet_controls.to_vec();
        project.context.sheet_controls_known = true;
        for f in files {
            project.add_file(&f.path, PathBuf::from(&f.path), &f.text);
        }
        for u in units {
            project.add_file(&u.path, PathBuf::from(&u.path), &u.converted.text);
        }
        Ok(project.analyze())
    };
    let line_of = |text: &str, offset: usize| {
        text.as_bytes()[..offset.min(text.len())]
            .iter()
            .filter(|b| **b == b'\n')
            .count()
            + 1
    };
    let mut errors = Vec::new();
    for round in 0..12 {
        // A correction can uncover the next one (`!n` → `~n` → `~n != 0`).
        let mut prog = None;
        for _ in 0..8 {
            let p = match analyze(&units, &files) {
                Ok(p) => p,
                Err(e) => {
                    out.errors.push(e);
                    return out;
                }
            };
            let mut changed = false;
            for md in &p.modules {
                let Some(unit) = units.iter_mut().find(|u| u.path == md.rel_path) else {
                    continue;
                };
                let fixes: Vec<&ras_compiler::Fix> = p
                    .repairs
                    .iter()
                    .chain(p.fixes.iter())
                    .filter(|f| f.module == md.id)
                    .collect();
                if fixes.is_empty() {
                    continue;
                }
                let fixed = ras_compiler::apply_fixes(&md.text, &fixes);
                if fixed != *md.text {
                    unit.converted.lines = fixed_lines(&md.text, &fixes, &unit.converted.lines);
                    unit.converted.text = fixed;
                    changed = true;
                }
            }
            prog = Some(p);
            if !changed {
                break;
            }
        }
        let Some(prog) = prog else { break };
        errors.clear();
        let mut kept = false;
        let mut declared = false;
        let mut keep: Vec<(String, String)> = Vec::new();
        for d in prog.diagnostics.iter().filter(|d| d.is_error()) {
            // A name nothing declares, in a module without `Option Explicit`: a variable, as
            // VBA makes it (`Case Default` is `Case Empty`). Not a call of a procedure that
            // is not there, nor a constant of a library (`msoBarPopup`): VBA knows those.
            if d.code == "E0201" {
                if let Some(md) = d.module.map(|m| &prog.modules[m]) {
                    let from = u32::from(d.span.start()) as usize;
                    let to = u32::from(d.span.end()) as usize;
                    let name = md.text.get(from..to).unwrap_or_default().to_string();
                    let called = md.text[to.min(md.text.len())..]
                        .trim_start()
                        .starts_with('(');
                    if let Some(unit) = units.iter_mut().find(|u| u.path == md.rel_path) {
                        if !vba2ras::option_explicit(&unit.code)
                            && is_variable_name(&name)
                            && !called
                            && !unit.implicit.iter().any(|n| n.eq_ignore_ascii_case(&name))
                        {
                            unit.implicit.push(name);
                            declared = true;
                            continue;
                        }
                    }
                }
            }
            let located = d.module.map(|m| &prog.modules[m]).map(|md| {
                let line = line_of(&md.text, u32::from(d.span.start()) as usize);
                (md.rel_path.clone(), line)
            });
            let at = match &located {
                Some((path, line)) => format!("{path}:{line}: "),
                None => String::new(),
            };
            errors.push(format!("{at}{} {}", d.code, d.message));
            let Some((path, line)) = located else {
                continue;
            };
            let Some(unit) = units.iter_mut().find(|u| u.path == path) else {
                continue;
            };
            let Some(name) = unit.procedure_at(line).map(str::to_string) else {
                continue;
            };
            if !unit.keep.iter().any(|k| k.eq_ignore_ascii_case(&name)) {
                keep.push((path, name));
            }
        }
        // (Not while names were declared: the procedures are checked again with them.)
        if !declared {
            for (path, name) in keep {
                if let Some(unit) = units.iter_mut().find(|u| u.path == path) {
                    if !unit.keep.iter().any(|k| k.eq_ignore_ascii_case(&name)) {
                        unit.keep.push(name);
                        kept = true;
                    }
                }
            }
        }
        // (Names declared are not errors any more: the modules are converted again with them.)
        if (errors.is_empty() && !declared) || !(kept || declared) || round == 11 {
            break;
        }
        // (The corrections are made again: they are the same for what did not change.)
        for u in units
            .iter_mut()
            .filter(|u| !u.keep.is_empty() || !u.implicit.is_empty())
        {
            u.convert(&peers);
        }
    }
    out.errors = errors;

    files.insert(
        0,
        File {
            path: "ras.toml".into(),
            text: toml.clone(),
        },
    );
    for u in units {
        let mut partial: Vec<Partial> = Vec::new();
        let mut notes = u.converted.todos.clone();
        for stub in &u.converted.stubs {
            match u.procedure_at(stub.line) {
                Some(name) => match partial.iter_mut().find(|p| p.procedure == name) {
                    Some(p) => p.stubs.push(stub.clone()),
                    None => partial.push(Partial {
                        procedure: name.to_string(),
                        stubs: vec![stub.clone()],
                    }),
                },
                None => notes.push((stub.line, stub.reason.clone())),
            }
        }
        // A procedure whose body is only the error cannot run at all.
        let mut kept = u.converted.raw.clone();
        partial.retain(|p| {
            let whole = u.keep.iter().any(|k| k.eq_ignore_ascii_case(&p.procedure));
            if whole {
                kept.push(p.procedure.clone());
            }
            !whole
        });
        let mut procedures: Vec<String> = Vec::new();
        for (_, _, name) in &u.converted.procs {
            if !procedures.contains(name) && !kept.contains(name) {
                procedures.push(name.clone());
            }
        }
        out.modules.push(Module {
            name: u.name,
            kind: u.kind,
            path: u.path.clone(),
            procedures,
            partial,
            kept,
            notes,
            warnings: u.warnings,
            lines: u.converted.lines.clone(),
        });
        files.push(File {
            path: u.path,
            text: u.converted.text,
        });
    }
    out.files = files;
    out
}

/// [`convert`] of the workbook file `bytes` named `file_name`. An error when the workbook
/// cannot be read, has no VBA project, or its project is protected.
pub fn convert_bytes(bytes: &[u8], file_name: &str) -> Result<Converted, String> {
    convert_bytes_with(bytes, file_name, &[])
}

/// [`convert_bytes`] with the code of some components replaced first: `edits` are (name of
/// the component, its code pane without `Attribute` lines), as RAS on web's editor of the VBA
/// has them before they are written into the workbook (spec §14.10.11).
pub fn convert_bytes_with(
    bytes: &[u8],
    file_name: &str,
    edits: &[(String, String)],
) -> Result<Converted, String> {
    let unpacked = ras_ovba::unpack_bytes(bytes.to_vec()).map_err(|e| e.to_string())?;
    let Some(project) = &unpacked.project else {
        return Err(ras_i18n::tr!(
            "このブックに VBA プロジェクトはありません",
            "The workbook has no VBA project"
        )
        .to_string());
    };
    let modules: Vec<BookModule> = project
        .modules
        .iter()
        .map(|m| BookModule {
            name: m.name.clone(),
            kind: m.kind,
            code: match edits.iter().find(|(n, _)| n.eq_ignore_ascii_case(&m.name)) {
                Some((_, code)) => ras_ovba::replace_document_code(&m.source, code),
                None => m.source.clone(),
            },
        })
        .collect();
    let forms = if modules.iter().any(|m| m.kind == ModuleKind::Form) {
        ras_ovba::unpack_user_forms_bytes(bytes.to_vec()).map_err(|e| e.to_string())?
    } else {
        Vec::new()
    };
    let sheet_controls: Vec<FormDecl> = ras_ovba::workbook_sheet_controls_bytes(bytes.to_vec())
        .ok()
        .flatten()
        .unwrap_or_default()
        .into_iter()
        .filter(|s| !s.controls.is_empty())
        .map(|s| FormDecl {
            name: s.code_name,
            controls: s
                .controls
                .into_iter()
                .map(|c| FormControl {
                    name: c.name,
                    control_type: c.class,
                })
                .collect(),
            resizable: false,
        })
        .collect();
    let sheets: Vec<(String, String)> = unpacked
        .code_names
        .sheets
        .iter()
        .map(|s| (s.code_name.clone(), s.sheet_name.clone()))
        .collect();
    Ok(convert(&Source {
        file_name,
        modules: &modules,
        workbook_code_name: &unpacked.code_names.workbook,
        sheets: &sheets,
        sheet_controls: &sheet_controls,
        forms: &forms,
        codepage: project.codepage,
    }))
}
