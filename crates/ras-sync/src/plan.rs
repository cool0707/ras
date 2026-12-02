//! What a sync does to a VBA project (spec §14.6, §14.7), independent of how the project is reached.
//!
//! [`apply`] compares the generated modules with the components of the open project and
//! creates, rewrites or removes what differs. The project is behind [`VbProject`], so the
//! rules are tested without Excel.

use ras_compiler::emit::{has_drifted, same_code, OutputFile};
use ras_compiler::vba::VModuleKind;

use crate::SyncError;
use ras_i18n::trf;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    Standard,
    Class,
    Form,
    /// `ThisWorkbook` and the sheet modules.
    Document,
    Other,
}

/// A component of the project with its code-pane text.
#[derive(Debug, Clone)]
pub struct Component {
    pub name: String,
    pub kind: Kind,
    pub code: String,
}

/// The VBA project of the open workbook.
pub trait VbProject {
    fn components(&mut self) -> Result<Vec<Component>, SyncError>;
    /// Replaces the whole code-pane text of an existing component.
    fn set_code(&mut self, name: &str, code: &str) -> Result<(), SyncError>;
    /// Adds an empty standard or class module with the given name.
    fn add(&mut self, name: &str, kind: Kind) -> Result<(), SyncError>;
    /// Imports an exported module file (`VERSION 1.0 CLASS` … with its `Attribute` lines).
    fn import(&mut self, name: &str, file_text: &str) -> Result<(), SyncError>;
    /// Imports a user form from its `.frm` text and `.frx` contents.
    fn import_form(&mut self, name: &str, files: &ras_ovba::FormFiles) -> Result<(), SyncError>;
    /// Gives a component another name.
    fn rename(&mut self, name: &str, new_name: &str) -> Result<(), SyncError>;
    /// Makes the forms `names` ready to be renamed or rewritten: closes their designer windows
    /// and unloads their loaded instances (a form hidden with `Hide`, a modeless form). The VBE
    /// refuses to rename a loaded form.
    fn unload_forms(&mut self, names: &[String]) -> Result<(), SyncError>;
    fn remove(&mut self, name: &str) -> Result<(), SyncError>;
}

/// The user forms generated from `forms/` (spec §14.11).
#[derive(Debug, Clone, Copy)]
pub struct Forms<'a> {
    /// Code (starting with the marker line) and designer storage of every form.
    pub forms: &'a [ras_ovba::UserForm],
    /// Code page the designer properties are stored in (`target.codepage`).
    pub codepage: u16,
}

impl Forms<'_> {
    /// No forms.
    pub const NONE: Forms<'static> = Forms {
        forms: &[],
        codepage: 932,
    };
}

#[derive(Debug, Clone, Default)]
pub struct SyncOptions {
    /// Replace generated modules that were edited in the VBE (drift) and hand-written modules of the same name.
    pub overwrite: bool,
    /// Hand-written components whose code was taken over into the project (spec §14.7.1): they
    /// are replaced by what the project generates — a standard module or form of that name,
    /// the whole code of a document module — or, a standard module the project generates
    /// under another name, removed.
    pub adopt: Vec<String>,
    /// Components taken over into files that still need the user's attention: `(component,
    /// generated module)`. Neither is written, the component stays as it is.
    pub pending: Vec<(String, String)>,
    /// Modules a sync of this project wrote code into before (`build/sync/`): generated code
    /// in a sheet that is not one of them came with a copy of another sheet.
    pub written: Vec<String>,
}

impl SyncOptions {
    fn adopts(&self, name: &str) -> bool {
        self.adopt.iter().any(|n| same_name(n, name))
    }

    fn is_pending(&self, name: &str) -> bool {
        self.pending
            .iter()
            .any(|(component, generated)| same_name(component, name) || same_name(generated, name))
    }
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Report {
    pub created: Vec<String>,
    pub updated: Vec<String>,
    pub removed: Vec<String>,
    pub unchanged: Vec<String>,
    /// Generated modules that were edited in the VBE and therefore left alone (spec §14.7).
    pub drifted: Vec<String>,
    /// Components left alone because their converted file needs attention ([`SyncOptions::pending`]).
    pub pending: Vec<String>,
    /// Document modules that hold generated code that no file of the project generates and
    /// that this project did not write: left alone (spec §14.6).
    pub foreign: Vec<Foreign>,
}

/// A document module left alone because it holds generated code this project did not write
/// ([`DocumentAction::Foreign`]), and where that code may have come from.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Foreign {
    pub name: String,
    /// The workbook's module (`ThisWorkbook`): it cannot come with a copy of a sheet.
    pub workbook: bool,
    /// Another sheet of the book whose module holds the same code: this sheet is its copy.
    pub copy_of: Option<String>,
}

impl Foreign {
    /// `documents`: the code names and the code of the book's document modules.
    pub fn new<'a>(
        name: &str,
        workbook: bool,
        documents: impl IntoIterator<Item = (&'a str, &'a str)>,
    ) -> Self {
        let mut code = "";
        let mut others = Vec::new();
        for (n, c) in documents {
            if same_name(n, name) {
                code = c;
            } else {
                others.push((n, c));
            }
        }
        let body = code_body(code);
        let copy_of = (!workbook && !body.trim().is_empty())
            .then(|| others.iter().find(|(_, c)| code_body(c) == body))
            .flatten()
            .map(|(n, _)| n.to_string());
        Foreign {
            name: name.to_string(),
            workbook,
            copy_of,
        }
    }

    /// Where the code came from, in a few words (for a list).
    pub fn origin(&self) -> String {
        match (&self.copy_of, self.workbook) {
            (_, true) => trf!(
                "別の RAS プロジェクトが書き込んだもの",
                "written by another RAS project"
            ),
            (Some(src), false) => trf!("シート `{src}` の複製", "a copy of sheet `{src}`"),
            (None, false) => trf!(
                "シートの複製か、別の RAS プロジェクトが書き込んだもの",
                "a copy of a sheet, or written by another RAS project"
            ),
        }
    }

    /// The warning: what was found, where it may have come from, what to do. `command` is the
    /// command that left it (`ras pack` / `ras sync`).
    pub fn warning(&self, command: &str) -> String {
        let name = &self.name;
        let remove = trf!(
            "このプロジェクトで使わないコードなら、`{command} --overwrite` で消せます（--overwrite は VBE で編集した RAS 管理モジュールなども上書きします）",
            "If this project does not use the code, `{command} --overwrite` removes it (--overwrite also overwrites RAS-managed modules edited in the VBE and the like)"
        );
        match (&self.copy_of, self.workbook) {
            (_, true) => trf!(
                "ブックのモジュール `{name}` には、このプロジェクトが書き込んでいない RAS の生成コードがあります。別の RAS プロジェクトがこのブックに書き込んだか、このプロジェクトの書き込みの記録（build/sync/）を消す前に、このプロジェクトが書き込んだものです。そのまま残しています。そのコードが呼ぶモジュールがブックに無いと、VBA のコンパイル エラーになります。{remove}",
                "The workbook's module `{name}` has code generated by RAS that this project did not write: another RAS project wrote it into this workbook, or this project did before its record of what it wrote (build/sync/) was deleted. It is left as it is. If the modules that code calls are not in the workbook, VBA reports a compile error. {remove}"
            ),
            (Some(src), false) => trf!(
                "シート `{name}` のモジュールには RAS が生成したコードがありますが、対応するファイル（objects/{name}.ras）がありません。シート `{src}` を複製したときに、コードごと複製されたものです。そのまま残しています。objects/{src}.ras を objects/{name}.ras に複製すると、このプロジェクトで管理できます（Excel で開いた状態の `ras sync` は自動で複製します）",
                "The module of sheet `{name}` has code generated by RAS but no file (objects/{name}.ras): it was copied along with sheet `{src}`. It is left as it is. Copy objects/{src}.ras to objects/{name}.ras to manage it in this project (`ras sync` with the workbook open in Excel copies it for you)"
            ),
            (None, false) => trf!(
                "シート `{name}` のモジュールには RAS が生成したコードがありますが、対応するファイル（objects/{name}.ras）がありません。別のブックからシートをコードごと複製したか、別の RAS プロジェクト（またはこのプロジェクトの書き込みの記録（build/sync/）を消す前のこのプロジェクト）が書き込んだものです。そのまま残しています。複製したシートなら、コピー元のファイルを objects/{name}.ras に複製すると管理できます。{remove}",
                "The module of sheet `{name}` has code generated by RAS but no file (objects/{name}.ras): the sheet was copied with its code from another workbook, or another RAS project wrote it (or this project did, before its record build/sync/ was deleted). It is left as it is. If the sheet is a copy, copy the file of the original sheet to objects/{name}.ras to manage it. {remove}"
            ),
        }
    }
}

/// The code of a module without its `Attribute` / `VERSION` header, with LF line ends.
fn code_body(code: &str) -> String {
    code.replace("\r\n", "\n")
        .lines()
        .skip_while(|l| l.starts_with("Attribute ") || l.starts_with("VERSION "))
        .map(|l| format!("{l}\n"))
        .collect()
}

impl Report {
    /// Number of modules that were written or removed.
    pub fn changed(&self) -> usize {
        self.created.len() + self.updated.len() + self.removed.len()
    }

    pub fn summary(&self) -> String {
        trf!(
            "作成 {} / 更新 {} / 削除 {} / 変更なし {}",
            "created {} / updated {} / removed {} / unchanged {}",
            self.created.len(),
            self.updated.len(),
            self.removed.len(),
            self.unchanged.len()
        )
    }
}

/// Whether a module holds anything besides `Attribute` lines, `Option` statements and blank lines.
pub fn has_code(source: &str) -> bool {
    source.lines().map(str::trim).any(|l| {
        !l.is_empty()
            && !l.starts_with("Attribute ")
            && !l.starts_with("VERSION ")
            && !l.to_ascii_lowercase().starts_with("option ")
    })
}

/// Whether code holds statements: anything besides `Attribute` lines, `Option` statements,
/// comments and blank lines.
fn has_statements(source: &str) -> bool {
    source.lines().map(str::trim).any(|l| {
        let lower = l.to_ascii_lowercase();
        !l.is_empty()
            && !l.starts_with('\'')
            && !l.starts_with("Attribute ")
            && !l.starts_with("VERSION ")
            && !lower.starts_with("option ")
            && !lower.starts_with("rem ")
    })
}

/// What a sync does with a document module — the workbook's or a sheet's (spec §14.6).
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DocumentAction {
    /// Nothing: it holds what its file generates, or no code and no file.
    Unchanged,
    /// Its whole code becomes this (empty: no code).
    Write(String),
    /// Hand-written code no file of the project generates code for: left as it is.
    Keep,
    /// Generated code that was edited in the VBE (spec §14.7).
    Drifted,
    /// Hand-written code that what the file generates would replace.
    HandWritten,
    /// Generated code this project did not write into the module, which has no file: it came
    /// with a copy of a sheet. Left as it is (spec §14.6).
    Foreign,
}

/// Decides what to do with a document module (spec §14.6). `current` is its code (with or
/// without the `Attribute` header), `generated` what its file generates (`None`: no file, or a
/// file without code). `adopt`: its hand-written code, or what was added to it in the VBE,
/// was taken over into the project (spec §14.7.1, §14.7.3). `own`: a sync of this project
/// wrote code into this module before.
///
/// The module is written as a whole. The RAS-managed region that earlier versions kept
/// inside a document module is removed first; what is left decides.
pub fn document_action(
    current: &str,
    generated: Option<&str>,
    adopt: bool,
    overwrite: bool,
    own: bool,
) -> DocumentAction {
    let pane: String = current
        .replace("\r\n", "\n")
        .lines()
        .skip_while(|l| l.starts_with("Attribute ") || l.starts_with("VERSION "))
        .map(|l| format!("{l}\r\n"))
        .collect();
    let legacy = pane.lines().any(|l| l.trim() == ras_ovba::RAS_BEGIN_MARKER);
    let rest = if legacy {
        ras_ovba::merge_managed_region(&pane, "")
    } else {
        pane.clone()
    };
    match (generated, has_drifted(&rest)) {
        (Some(code), Some(false)) if !legacy && same_code(&pane, code) => DocumentAction::Unchanged,
        (Some(code), Some(false)) => DocumentAction::Write(code.to_string()),
        (_, Some(true)) if !overwrite && !adopt => DocumentAction::Drifted,
        (Some(code), Some(true)) => DocumentAction::Write(code.to_string()),
        (Some(code), None) if has_statements(&rest) && !adopt && !overwrite => {
            let _ = code;
            DocumentAction::HandWritten
        }
        (Some(code), None) => DocumentAction::Write(code.to_string()),
        // Generated earlier, no longer generated.
        (None, Some(_)) if own || overwrite => DocumentAction::Write(String::new()),
        (None, Some(_)) => DocumentAction::Foreign,
        (None, None) if has_statements(&rest) => {
            if adopt {
                DocumentAction::Write(String::new())
            } else if legacy {
                DocumentAction::Write(rest)
            } else {
                DocumentAction::Keep
            }
        }
        (None, None) if legacy => DocumentAction::Write(rest),
        (None, None) => DocumentAction::Unchanged,
    }
}

fn same_name(a: &str, b: &str) -> bool {
    a.to_lowercase() == b.to_lowercase()
}

fn kind_of(k: &VModuleKind) -> Kind {
    match k {
        VModuleKind::Standard => Kind::Standard,
        VModuleKind::Class => Kind::Class,
        VModuleKind::Document => Kind::Document,
        VModuleKind::Form => Kind::Form,
    }
}

/// A class whose attributes differ from what `VBComponents.Add` creates can only be created by `Import`.
fn needs_import(f: &OutputFile) -> bool {
    f.kind == VModuleKind::Class
        && f.full_text
            .lines()
            .take_while(|l| !l.starts_with("' RAS-GENERATED"))
            .any(|l| {
                l.starts_with("Attribute VB_")
                    && !l.starts_with("Attribute VB_Name")
                    && l.trim_end().ends_with("= True")
            })
}

/// The marker line of a form written from `forms/`: `' RAS-FORM <file> design=<hash> code=<hash>`.
fn form_marker(code: &str) -> Option<&str> {
    code.lines()
        .map(str::trim_end)
        .find(|l| {
            !l.trim().is_empty() && !l.starts_with("Attribute ") && !l.starts_with("VERSION ")
        })
        .filter(|l| l.starts_with(ras_ovba::RAS_FORM_MARKER))
}

/// The `design=` field of a marker line.
fn design_of(marker: &str) -> Option<&str> {
    marker
        .split_whitespace()
        .find_map(|field| field.strip_prefix("design="))
}

/// A component name that no component of the project has.
fn spare_name(existing: &[Component]) -> String {
    (1..)
        .map(|n| format!("RasOld{n}"))
        .find(|candidate| !existing.iter().any(|c| same_name(&c.name, candidate)))
        .expect("a free name")
}

enum Op<'a> {
    Create(&'a OutputFile),
    CreateForm(&'a ras_ovba::UserForm),
    /// The designer changed: the form is imported anew. `aside` is the name the old one gets meanwhile.
    ReplaceForm {
        old: String,
        aside: String,
        form: &'a ras_ovba::UserForm,
    },
    /// Rewrite the code of the existing component `name` (its spelling in the project).
    Write {
        name: String,
        code: String,
        before: String,
    },
    /// A component of the same name but of the other kind (module / class) is replaced.
    Replace {
        old: Component,
        file: &'a OutputFile,
    },
    Remove(Component),
}

/// How to take back an operation that was already carried out.
enum Undo {
    Remove(String),
    Restore {
        name: String,
        code: String,
    },
    Recreate(Component),
    /// Remove the new form `name` and give the old one, set aside as `aside`, its name back.
    PutBack {
        name: String,
        aside: String,
    },
}

fn create(project: &mut dyn VbProject, f: &OutputFile) -> Result<(), SyncError> {
    if needs_import(f) {
        return project.import(&f.name, &f.full_text);
    }
    project.add(&f.name, kind_of(&f.kind))?;
    if let Err(e) = project.set_code(&f.name, &f.code) {
        let _ = project.remove(&f.name);
        return Err(e);
    }
    Ok(())
}

fn undo(project: &mut dyn VbProject, journal: Vec<Undo>) -> Vec<String> {
    let mut failed = Vec::new();
    for step in journal.into_iter().rev() {
        let (name, result) = match step {
            Undo::Remove(name) => (name.clone(), project.remove(&name)),
            Undo::Restore { name, code } => (name.clone(), project.set_code(&name, &code)),
            Undo::Recreate(c) => (
                c.name.clone(),
                project
                    .add(&c.name, c.kind)
                    .and_then(|()| project.set_code(&c.name, &c.code)),
            ),
            Undo::PutBack { name, aside } => (
                name.clone(),
                project
                    .remove(&name)
                    .and_then(|()| project.rename(&aside, &name)),
            ),
        };
        if result.is_err() {
            failed.push(name);
        }
    }
    failed
}

/// `f`, or for `RAS_Glue`, without the calls of `RAS_InitAll` to the modules a pending take-over
/// leaves as they are in the workbook (their hand-written code has no `RAS_ModInit`).
pub fn without_pending_inits(f: &OutputFile, opts: &SyncOptions) -> OutputFile {
    if f.name != "RAS_Glue" || opts.pending.is_empty() {
        return f.clone();
    }
    ras_compiler::emit::without_lines(f, |line| {
        line.trim()
            .strip_suffix(".RAS_ModInit")
            .is_some_and(|m| opts.is_pending(m))
    })
}

/// Brings the project in line with the generated modules.
///
/// Nothing is written when a check fails. When a write fails half-way, the modules already
/// written are put back as they were (spec §14.6 "一括性").
///
/// A form is imported as a whole when it is new or its design changed (the marker line of its
/// code records a hash of the design); otherwise only its code is rewritten. A form made in the
/// VBE is replaced only with `overwrite`.
pub fn apply(
    project: &mut dyn VbProject,
    files: &[OutputFile],
    forms: Forms,
    opts: &SyncOptions,
) -> Result<Report, SyncError> {
    // The code of a form (`forms/<Name>.ras`) travels with its designer (`forms`), not as a module of its own.
    // What a pending take-over generates is not written yet.
    let mut report = Report::default();
    for (component, _) in &opts.pending {
        report.pending.push(component.clone());
    }
    let files: Vec<OutputFile> = files
        .iter()
        .filter(|f| f.kind != VModuleKind::Form && !opts.is_pending(&f.name))
        .map(|f| without_pending_inits(f, opts))
        .collect();
    let files = &files[..];
    let existing = project.components()?;
    let find = |name: &str| existing.iter().find(|c| same_name(&c.name, name));
    let mut ops: Vec<Op> = Vec::new();
    let mut hand_written = Vec::new();

    // Document modules are written as a whole from their files (spec §12.2, §14.6).
    for f in files.iter().filter(|f| f.kind == VModuleKind::Document) {
        if find(&f.name).filter(|c| c.kind == Kind::Document).is_none() {
            return Err(SyncError::Failed(trf!("ブックに `{}` というコード名のシート（またはブック）がありません。Excel 側でシートを追加するか、objects/ のファイル名を直してください", "The workbook has no sheet (or workbook) with the code name `{}`. Add the sheet in Excel, or correct the file name in objects/", f.name)));
        }
    }
    for doc in existing.iter().filter(|c| c.kind == Kind::Document) {
        if opts.is_pending(&doc.name) {
            continue;
        }
        let generated = files
            .iter()
            .find(|f| f.kind == VModuleKind::Document && same_name(&f.name, &doc.name));
        let own = opts.written.iter().any(|n| same_name(n, &doc.name));
        match document_action(
            &doc.code,
            generated.map(|f| f.code.as_str()),
            opts.adopts(&doc.name),
            opts.overwrite,
            own,
        ) {
            DocumentAction::Unchanged => {
                if generated.is_some() {
                    report.unchanged.push(doc.name.clone());
                }
            }
            DocumentAction::Write(code) => ops.push(Op::Write {
                name: doc.name.clone(),
                code,
                before: doc.code.clone(),
            }),
            DocumentAction::Keep => {}
            DocumentAction::Drifted => report.drifted.push(doc.name.clone()),
            DocumentAction::HandWritten => hand_written.push(doc.name.clone()),
            DocumentAction::Foreign => report.foreign.push(Foreign::new(
                &doc.name,
                same_name(&doc.name, "ThisWorkbook"),
                existing
                    .iter()
                    .filter(|c| c.kind == Kind::Document)
                    .map(|c| (c.name.as_str(), c.code.as_str())),
            )),
        }
    }

    for f in files {
        if f.kind == VModuleKind::Document {
            continue;
        }
        let Some(c) = find(&f.name) else {
            ops.push(Op::Create(f));
            continue;
        };
        if !matches!(c.kind, Kind::Standard | Kind::Class) {
            return Err(SyncError::Failed(trf!("`{}` という名前は、ブックのシートやフォームがすでに使っています。RAS 側のファイル名を変えてください", "The name `{}` is already used by a sheet or form of the workbook. Rename the RAS file", c.name)));
        }
        match has_drifted(&c.code) {
            None if has_code(&c.code) && !opts.overwrite && !opts.adopts(&c.name) => {
                hand_written.push(c.name.clone());
                continue;
            }
            // (What was added to it in the VBE was taken over: written again from its file.)
            Some(true) if !opts.overwrite && !opts.adopts(&c.name) => {
                report.drifted.push(c.name.clone());
                continue;
            }
            _ => {}
        }
        if c.kind != kind_of(&f.kind) {
            ops.push(Op::Replace {
                old: c.clone(),
                file: f,
            });
        } else if same_code(&c.code, &f.code) {
            report.unchanged.push(c.name.clone());
        } else {
            ops.push(Op::Write {
                name: c.name.clone(),
                code: f.code.clone(),
                before: c.code.clone(),
            });
        }
    }
    if !hand_written.is_empty() {
        return Err(SyncError::Failed(trf!(
            "ブックには RAS が生成したものではない同名のモジュールがあります: {}\n  このまま同期すると手書きのコードが失われます。VBE でモジュール名を変えるか、RAS 側のファイル名を変えてください。置き換えてよい場合は上書きを指定してください",
            "The workbook has modules of the same name that RAS did not generate: {}\n  Syncing now would lose the hand-written code. Rename the modules in the VBE, or rename the RAS files. To replace them, ask for an overwrite",
            hand_written.join(", ")
        )));
    }

    let mut hand_made = Vec::new();
    let mut set_aside: Vec<Component> = existing.clone();
    for form in forms.forms.iter().filter(|f| !opts.is_pending(&f.name)) {
        if files.iter().any(|f| same_name(&f.name, &form.name)) {
            return Err(SyncError::Failed(trf!("ユーザーフォーム `{}` と同じ名前の RAS モジュールがあります。どちらかの名前を変えてください", "A RAS module has the same name as the user form `{}`. Rename one of them", form.name)));
        }
        let Some(c) = find(&form.name) else {
            ops.push(Op::CreateForm(form));
            continue;
        };
        if c.kind != Kind::Form {
            return Err(SyncError::Failed(trf!("ブックには `{}` という名前のフォームではないモジュールがあります。フォーム名を変えてください", "The workbook has a module named `{}` that is not a form. Rename the form", c.name)));
        }
        let (old, new) = (form_marker(&c.code), form_marker(&form.code));
        match old {
            None if !opts.overwrite && !opts.adopts(&c.name) => hand_made.push(c.name.clone()),
            Some(old) if Some(old) == new => report.unchanged.push(c.name.clone()),
            Some(old) if design_of(old).is_some() && design_of(old) == new.and_then(design_of) => {
                ops.push(Op::Write {
                    name: c.name.clone(),
                    code: form.code.clone(),
                    before: c.code.clone(),
                });
            }
            _ => {
                let aside = spare_name(&set_aside);
                set_aside.push(Component {
                    name: aside.clone(),
                    kind: Kind::Form,
                    code: String::new(),
                });
                ops.push(Op::ReplaceForm {
                    old: c.name.clone(),
                    aside,
                    form,
                });
            }
        }
    }
    if !hand_made.is_empty() {
        return Err(SyncError::Failed(trf!(
            "ブックには forms/ から生成したものではない同名のユーザーフォームがあります: {}\n  このまま同期すると VBE で作ったフォームとそのコードが失われます。フォーム名を変えるか、`ras form pull` で forms/ に取り出してください。置き換えてよい場合は上書きを指定してください",
            "The workbook has user forms of the same name that were not generated from forms/: {}\n  Syncing now would lose the forms made in the VBE and their code. Rename the forms, or extract them into forms/ with `ras form pull`. To replace them, ask for an overwrite",
            hand_made.join(", ")
        )));
    }

    // What RAS generated earlier and no longer generates (document modules: above).
    for c in &existing {
        if c.kind == Kind::Document || files.iter().any(|f| same_name(&f.name, &c.name)) {
            continue;
        }
        if opts.is_pending(&c.name) {
            continue;
        }
        match c.kind {
            Kind::Standard | Kind::Class => match has_drifted(&c.code) {
                Some(true) if !opts.overwrite => report.drifted.push(c.name.clone()),
                Some(_) => ops.push(Op::Remove(c.clone())),
                // Taken over into a RAS module of another name (`mod_Main` → `ModMain`).
                None if c.kind == Kind::Standard && opts.adopts(&c.name) => {
                    ops.push(Op::Remove(c.clone()))
                }
                None => {}
            },
            _ => {}
        }
    }

    // Forms that are replaced or whose code is rewritten must not be loaded.
    let mut busy_forms: Vec<String> = Vec::new();
    for op in &ops {
        let name = match op {
            Op::ReplaceForm { old, .. } => old,
            Op::Write { name, .. } if find(name).is_some_and(|c| c.kind == Kind::Form) => name,
            _ => continue,
        };
        if !busy_forms.iter().any(|n| same_name(n, name)) {
            busy_forms.push(name.clone());
        }
    }
    if !busy_forms.is_empty() {
        project.unload_forms(&busy_forms)?;
    }

    let export = |form: &ras_ovba::UserForm| {
        ras_ovba::export_user_form(form, forms.codepage).map_err(|e| {
            SyncError::Failed(trf!(
                "ユーザーフォーム `{}` を書き出せません: {e}",
                "Cannot export the user form `{}`: {e}",
                form.name
            ))
        })
    };
    let mut journal: Vec<Undo> = Vec::new();
    // Old forms that were set aside; they go once everything else worked.
    let mut leftovers: Vec<String> = Vec::new();
    let mut failure = None;
    for op in ops {
        let result = match op {
            Op::CreateForm(form) => export(form)
                .and_then(|files| project.import_form(&form.name, &files))
                .map(|()| {
                    journal.push(Undo::Remove(form.name.clone()));
                    report.created.push(form.name.clone());
                }),
            Op::ReplaceForm { old, aside, form } => export(form).and_then(|files| {
                project.rename(&old, &aside)?;
                if let Err(e) = project.import_form(&form.name, &files) {
                    let _ = project.rename(&aside, &old);
                    return Err(e);
                }
                journal.push(Undo::PutBack {
                    name: form.name.clone(),
                    aside: aside.clone(),
                });
                leftovers.push(aside);
                report.updated.push(form.name.clone());
                Ok(())
            }),
            Op::Create(f) => create(project, f).map(|()| {
                journal.push(Undo::Remove(f.name.clone()));
                report.created.push(f.name.clone());
            }),
            Op::Write { name, code, before } => project.set_code(&name, &code).map(|()| {
                journal.push(Undo::Restore {
                    name: name.clone(),
                    code: before,
                });
                report.updated.push(name);
            }),
            Op::Replace { old, file } => project.remove(&old.name).and_then(|()| {
                journal.push(Undo::Recreate(old.clone()));
                create(project, file).map(|()| {
                    journal.push(Undo::Remove(file.name.clone()));
                    report.updated.push(file.name.clone());
                })
            }),
            Op::Remove(c) => project.remove(&c.name).map(|()| {
                report.removed.push(c.name.clone());
                journal.push(Undo::Recreate(c));
            }),
        };
        if let Err(e) = result {
            failure = Some(e);
            break;
        }
    }
    let Some(error) = failure else {
        let stuck: Vec<String> = leftovers
            .into_iter()
            .filter(|name| project.remove(name).is_err())
            .collect();
        if !stuck.is_empty() {
            return Err(SyncError::Failed(trf!("フォームは更新しましたが、置き換え前のフォームを削除できませんでした。VBE で削除してください: {}", "The forms were updated, but the forms they replaced could not be removed. Remove them in the VBE: {}", stuck.join(", "))));
        }
        return Ok(report);
    };
    let not_restored = undo(project, journal);
    Err(match error {
        // Nothing to add: the caller retries later.
        SyncError::Busy(_) if not_restored.is_empty() => error,
        e if not_restored.is_empty() => SyncError::Failed(trf!(
            "{e}（書き込み済みのモジュールは元に戻しました）",
            "{e} (the modules already written were put back)"
        )),
        e => SyncError::Failed(trf!(
            "{e}（元に戻せなかったモジュール: {}）",
            "{e} (modules that could not be put back: {})",
            not_restored.join(", ")
        )),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use ras_compiler::emit::recorded_hash;

    /// A project in memory that behaves like the VBE where the rules depend on it.
    #[derive(Default)]
    struct Fake {
        components: Vec<Component>,
        /// `set_code` fails for this module.
        fail_on: Option<String>,
        imported: Vec<String>,
        /// Forms that were imported, with the size of their `.frx`.
        imported_forms: Vec<(String, usize)>,
        /// `import_form` fails for this form.
        fail_import: Option<String>,
        /// Forms that were unloaded before they were written.
        unloaded: Vec<String>,
        /// `unload_forms` fails (a form refused to close).
        fail_unload: bool,
    }

    impl Fake {
        fn with(components: &[(&str, Kind, &str)]) -> Fake {
            Fake {
                components: components
                    .iter()
                    .map(|(n, k, c)| Component {
                        name: n.to_string(),
                        kind: *k,
                        code: c.to_string(),
                    })
                    .collect(),
                ..Fake::default()
            }
        }

        fn code(&self, name: &str) -> Option<&str> {
            self.components
                .iter()
                .find(|c| c.name == name)
                .map(|c| c.code.as_str())
        }
    }

    impl VbProject for Fake {
        fn components(&mut self) -> Result<Vec<Component>, SyncError> {
            Ok(self.components.clone())
        }

        fn set_code(&mut self, name: &str, code: &str) -> Result<(), SyncError> {
            if self.fail_on.as_deref() == Some(name) {
                return Err(SyncError::Failed("書き込めません".into()));
            }
            let c = self
                .components
                .iter_mut()
                .find(|c| same_name(&c.name, name))
                .ok_or_else(|| SyncError::Failed(format!("no {name}")))?;
            c.code = code.to_string();
            Ok(())
        }

        fn add(&mut self, name: &str, kind: Kind) -> Result<(), SyncError> {
            assert!(
                !self.components.iter().any(|c| same_name(&c.name, name)),
                "{name} exists"
            );
            // With "Require Variable Declaration" a new module is not empty.
            self.components.push(Component {
                name: name.to_string(),
                kind,
                code: "Option Explicit\r\n".into(),
            });
            Ok(())
        }

        fn import(&mut self, name: &str, file_text: &str) -> Result<(), SyncError> {
            let code = file_text
                .lines()
                .skip_while(|l| !l.starts_with("' RAS-GENERATED"))
                .map(|l| format!("{l}\r\n"))
                .collect();
            self.components.push(Component {
                name: name.to_string(),
                kind: Kind::Class,
                code,
            });
            self.imported.push(name.to_string());
            Ok(())
        }

        fn import_form(
            &mut self,
            name: &str,
            files: &ras_ovba::FormFiles,
        ) -> Result<(), SyncError> {
            if self.fail_import.as_deref() == Some(name) {
                return Err(SyncError::Failed("取り込めません".into()));
            }
            assert!(
                !self.components.iter().any(|c| same_name(&c.name, name)),
                "{name} exists"
            );
            assert!(
                files
                    .frm
                    .contains(&format!("OleObjectBlob   =   \"{name}.frx\":0000")),
                "{}",
                files.frm
            );
            assert!(files.frx.starts_with(b"LB"));
            let code = files
                .frm
                .split("\r\n")
                .skip_while(|l| !l.starts_with("Attribute VB_Exposed"))
                .skip(1)
                .collect::<Vec<_>>()
                .join("\r\n");
            self.components.push(Component {
                name: name.to_string(),
                kind: Kind::Form,
                code,
            });
            self.imported_forms
                .push((name.to_string(), files.frx.len()));
            Ok(())
        }

        fn unload_forms(&mut self, names: &[String]) -> Result<(), SyncError> {
            if self.fail_unload {
                return Err(SyncError::Failed("閉じられません".into()));
            }
            self.unloaded.extend(names.iter().cloned());
            Ok(())
        }

        fn rename(&mut self, name: &str, new_name: &str) -> Result<(), SyncError> {
            assert!(
                !self.components.iter().any(|c| same_name(&c.name, new_name)),
                "{new_name} exists"
            );
            let c = self
                .components
                .iter_mut()
                .find(|c| same_name(&c.name, name))
                .ok_or_else(|| SyncError::Failed(format!("no {name}")))?;
            c.name = new_name.to_string();
            Ok(())
        }

        fn remove(&mut self, name: &str) -> Result<(), SyncError> {
            let before = self.components.len();
            self.components.retain(|c| !same_name(&c.name, name));
            if self.components.len() == before {
                return Err(SyncError::Failed(format!("no {name}")));
            }
            Ok(())
        }
    }

    /// Compiles a one-file project and returns its generated modules.
    fn build(source: &str) -> Vec<OutputFile> {
        build_with(source, &[])
    }

    /// Builds `src/main.ras` and the files of `objects/` (name, text).
    fn build_with(source: &str, objects: &[(&str, &str)]) -> Vec<OutputFile> {
        let dir = std::env::temp_dir().join(format!(
            "ras-sync-plan-{}-{:?}",
            std::process::id(),
            std::thread::current().id()
        ));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(dir.join("src")).unwrap();
        std::fs::create_dir_all(dir.join("objects")).unwrap();
        std::fs::write(dir.join("ras.toml"), "[project]\nname = \"T\"\n").unwrap();
        std::fs::write(dir.join("src").join("main.ras"), source).unwrap();
        for (name, text) in objects {
            std::fs::write(dir.join("objects").join(format!("{name}.ras")), text).unwrap();
        }
        let (mut config, sources) = ras_compiler::load_project(&dir).unwrap();
        config.sheet_code_names = vec!["Sheet1".into()];
        let prog = ras_compiler::analyze(sources, config);
        let out = ras_compiler::build(
            &prog,
            &ras_compiler::BuildOptions {
                release: false,
                erl: None,
                no_attributes: true,
                test_bridge: false,
            },
        );
        let _ = std::fs::remove_dir_all(&dir);
        assert!(
            !out.files.is_empty(),
            "{:?} {:?}",
            prog.diagnostics,
            out.diagnostics
        );
        out.files
    }

    const HELLO: &str = "export function hello() {\n    msgBox(\"hi\");\n}\n";

    fn documents() -> Fake {
        Fake::with(&[
            ("ThisWorkbook", Kind::Document, ""),
            ("Sheet1", Kind::Document, ""),
        ])
    }

    #[test]
    fn creates_then_skips_then_updates() {
        let files = build(HELLO);
        let mut book = documents();
        let report = apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        assert!(report.created.contains(&"Main".to_string()), "{report:?}");
        let main = book.code("Main").unwrap().to_string();
        assert!(main.starts_with("' RAS-GENERATED hash="), "{main}");
        assert_eq!(
            main.matches("Option Explicit").count(),
            1,
            "the line a new module starts with must not be kept: {main}"
        );

        // The VBE stores the text with its own casing and without the last line terminator.
        let stored = main.trim_end().replace("MsgBox", "msgbox");
        book.components
            .iter_mut()
            .find(|c| c.name == "Main")
            .unwrap()
            .code = stored;
        let again = apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        assert_eq!(again.changed(), 0, "{again:?}");
        assert!(again.unchanged.contains(&"Main".to_string()));

        let changed = build(&HELLO.replace("hi", "bye"));
        let report = apply(&mut book, &changed, Forms::NONE, &SyncOptions::default()).unwrap();
        assert_eq!(report.updated, ["Main"]);
        assert!(book.code("Main").unwrap().contains("bye"));
    }

    #[test]
    fn drifted_modules_are_left_alone_until_overwrite() {
        let files = build(HELLO);
        let mut book = documents();
        apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        let edited = book
            .code("Main")
            .unwrap()
            .replace("\"hi\"", "\"edited in the VBE\"");
        book.components
            .iter_mut()
            .find(|c| c.name == "Main")
            .unwrap()
            .code = edited.clone();

        let changed = build(&HELLO.replace("hi", "bye"));
        let report = apply(&mut book, &changed, Forms::NONE, &SyncOptions::default()).unwrap();
        assert_eq!(report.drifted, ["Main"]);
        assert_eq!(book.code("Main").unwrap(), edited);

        let report = apply(
            &mut book,
            &changed,
            Forms::NONE,
            &SyncOptions {
                overwrite: true,
                ..SyncOptions::default()
            },
        )
        .unwrap();
        assert_eq!(report.updated, ["Main"]);
        assert!(report.drifted.is_empty());
        assert!(book.code("Main").unwrap().contains("bye"));
    }

    #[test]
    fn hand_written_module_of_the_same_name_stops_the_sync() {
        let files = build(HELLO);
        let hand = "Option Explicit\r\nSub Mine()\r\nEnd Sub\r\n";
        let mut book = documents();
        book.components.push(Component {
            name: "main".into(),
            kind: Kind::Standard,
            code: hand.into(),
        });
        let err = apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap_err();
        assert!(err.to_string().contains("main"), "{err}");
        assert_eq!(book.code("main").unwrap(), hand);
        assert_eq!(
            book.components.len(),
            3,
            "nothing may be written when a check fails"
        );

        apply(
            &mut book,
            &files,
            Forms::NONE,
            &SyncOptions {
                overwrite: true,
                ..SyncOptions::default()
            },
        )
        .unwrap();
        assert!(book.code("main").unwrap().contains("RAS-GENERATED"));
    }

    #[test]
    fn modules_that_are_no_longer_generated_are_removed_but_hand_written_ones_stay() {
        let files = build(HELLO);
        let mut book = documents();
        book.components.push(Component {
            name: "Legacy".into(),
            kind: Kind::Standard,
            code: "Sub Old()\r\nEnd Sub\r\n".into(),
        });
        apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        // The module generated above goes away when the generated set no longer has it.
        let mut renamed = files.clone();
        for f in &mut renamed {
            if f.name == "Main" {
                f.name = "Other".into();
            }
        }
        let report = apply(&mut book, &renamed, Forms::NONE, &SyncOptions::default()).unwrap();
        assert_eq!(report.removed, ["Main"]);
        assert!(report.created.contains(&"Other".to_string()));
        assert!(book.code("Main").is_none() && book.code("Legacy").is_some());
    }

    const ON_OPEN: &str = "@on(\"Workbook.Open\")\nfunction opened() {\n    msgBox(\"open\");\n}\n";
    const ON_CHANGE: &str = "@on(\"Worksheet.Change\")\nfunction changed(target: Excel.Range) {\n    msgBox(target.address);\n}\n";

    #[test]
    fn document_modules_are_written_whole() {
        let files = build_with(HELLO, &[("ThisWorkbook", ON_OPEN), ("Sheet1", ON_CHANGE)]);
        let doc = files
            .iter()
            .find(|f| f.name == "Sheet1")
            .expect("the module of the sheet");
        let mut book = documents();
        let report = apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        assert!(
            report.updated.contains(&"Sheet1".to_string())
                && report.updated.contains(&"ThisWorkbook".to_string()),
            "{report:?}"
        );
        let code = book.code("Sheet1").unwrap().to_string();
        assert_eq!(code, doc.code);
        assert!(
            code.starts_with("' RAS-GENERATED hash=")
                && code.contains("Option Explicit")
                && !code.contains(ras_ovba::RAS_BEGIN_MARKER),
            "{code}"
        );
        assert_eq!(
            apply(&mut book, &files, Forms::NONE, &SyncOptions::default())
                .unwrap()
                .changed(),
            0
        );

        // Without the file: generated code this project did not write came with a copy of a
        // sheet and stays; what it wrote goes, and the module is left without code.
        let without = build_with(HELLO, &[("ThisWorkbook", ON_OPEN)]);
        let report = apply(&mut book, &without, Forms::NONE, &SyncOptions::default()).unwrap();
        assert_eq!(
            (
                report
                    .foreign
                    .iter()
                    .map(|f| f.name.clone())
                    .collect::<Vec<_>>(),
                report.changed()
            ),
            (vec!["Sheet1".to_string()], 0),
            "{report:?}"
        );
        let own = SyncOptions {
            written: vec!["sheet1".into()],
            ..SyncOptions::default()
        };
        let report = apply(&mut book, &without, Forms::NONE, &own).unwrap();
        assert_eq!(report.updated, ["Sheet1"], "{report:?}");
        assert_eq!(book.code("Sheet1").unwrap(), "");

        // Edited in the VBE: drift, left alone until `overwrite`.
        let mut book = documents();
        apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        let edited = format!(
            "{}Private Sub Added()\r\nEnd Sub\r\n",
            book.code("Sheet1").unwrap()
        );
        book.components
            .iter_mut()
            .find(|c| c.name == "Sheet1")
            .unwrap()
            .code = edited.clone();
        let report = apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        assert_eq!(report.drifted, ["Sheet1"], "{report:?}");
        assert_eq!(book.code("Sheet1").unwrap(), edited);
        // What was added to it was taken over into its file (spec §14.7.3): written again.
        let report = apply(&mut book, &files, Forms::NONE, &adopting(&["Sheet1"])).unwrap();
        assert_eq!(report.updated, ["Sheet1"], "{report:?}");
        book.components
            .iter_mut()
            .find(|c| c.name == "Sheet1")
            .unwrap()
            .code = edited;
        apply(
            &mut book,
            &files,
            Forms::NONE,
            &SyncOptions {
                overwrite: true,
                ..SyncOptions::default()
            },
        )
        .unwrap();
        assert_eq!(book.code("Sheet1").unwrap(), doc.code);
    }

    #[test]
    fn hand_written_code_of_a_document_module() {
        let hand = "Option Explicit\r\nPrivate Sub Hand()\r\nEnd Sub\r\n";
        // No file generates code for the sheet: its code stays (and that of `ThisWorkbook`
        // where nothing needs to be initialised).
        let mut book = Fake::with(&[
            ("ThisWorkbook", Kind::Document, hand),
            ("Sheet1", Kind::Document, hand),
        ]);
        let report = apply(
            &mut book,
            &build(HELLO),
            Forms::NONE,
            &SyncOptions::default(),
        )
        .unwrap();
        assert!(
            !report.updated.contains(&"Sheet1".to_string()),
            "{report:?}"
        );
        assert_eq!(book.code("Sheet1").unwrap(), hand);
        assert_eq!(book.code("ThisWorkbook").unwrap(), hand);
        // The file of the sheet has code: it would replace the hand-written code.
        let files = build_with(HELLO, &[("Sheet1", ON_CHANGE)]);
        let mut book = Fake::with(&[
            ("ThisWorkbook", Kind::Document, ""),
            ("Sheet1", Kind::Document, hand),
        ]);
        let err = apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap_err();
        assert!(format!("{err:?}").contains("Sheet1"), "{err:?}");
        assert_eq!(book.code("Sheet1").unwrap(), hand);
        assert!(book.code("Main").is_none(), "nothing is written");
        apply(
            &mut book,
            &files,
            Forms::NONE,
            &SyncOptions {
                overwrite: true,
                ..SyncOptions::default()
            },
        )
        .unwrap();
        assert!(book
            .code("Sheet1")
            .unwrap()
            .starts_with("' RAS-GENERATED hash="));
    }

    #[test]
    fn the_region_of_earlier_versions_goes() {
        let region = format!("{}\r\nPrivate Sub Worksheet_Change(ByVal Target As Range)\r\n    Sheet1Events.changed Target\r\nEnd Sub\r\n{}\r\n", ras_ovba::RAS_BEGIN_MARKER, ras_ovba::RAS_END_MARKER);
        // Only the region: the module is written from its file, or left without the region.
        let mut book = Fake::with(&[
            ("ThisWorkbook", Kind::Document, ""),
            ("Sheet1", Kind::Document, region.as_str()),
        ]);
        apply(
            &mut book,
            &build(HELLO),
            Forms::NONE,
            &SyncOptions::default(),
        )
        .unwrap();
        assert_eq!(book.code("Sheet1").unwrap(), "");
        let files = build_with(HELLO, &[("Sheet1", ON_CHANGE)]);
        let mut book = Fake::with(&[
            ("ThisWorkbook", Kind::Document, ""),
            ("Sheet1", Kind::Document, region.as_str()),
        ]);
        apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        assert!(
            book.code("Sheet1")
                .unwrap()
                .starts_with("' RAS-GENERATED hash=")
                && !book
                    .code("Sheet1")
                    .unwrap()
                    .contains(ras_ovba::RAS_BEGIN_MARKER)
        );
        // Hand-written code next to the region is hand-written code.
        let mixed = format!("Private Sub Hand()\r\nEnd Sub\r\n{region}");
        let mut book = Fake::with(&[
            ("ThisWorkbook", Kind::Document, ""),
            ("Sheet1", Kind::Document, mixed.as_str()),
        ]);
        assert!(apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).is_err());
        apply(
            &mut book,
            &build(HELLO),
            Forms::NONE,
            &SyncOptions::default(),
        )
        .unwrap();
        assert_eq!(
            book.code("Sheet1").unwrap(),
            "Private Sub Hand()\r\nEnd Sub\r\n"
        );
    }

    #[test]
    fn a_failed_write_puts_back_what_was_written() {
        let two = "export function hello() {\n    msgBox(\"hi\");\n}\n";
        let files = build(two);
        let mut book = documents();
        apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        let before: Vec<(String, String)> = book
            .components
            .iter()
            .map(|c| (c.name.clone(), c.code.clone()))
            .collect();

        // Every generated module changes; the last one cannot be written.
        let mut changed = build(&two.replace("hi", "bye"));
        let extra = OutputFile {
            name: "Extra".into(),
            file_name: "Extra.bas".into(),
            ..changed[0].clone()
        };
        changed.push(extra);
        book.fail_on = Some("Extra".into());
        let err = apply(&mut book, &changed, Forms::NONE, &SyncOptions::default()).unwrap_err();
        assert!(err.to_string().contains("元に戻しました"), "{err}");
        let after: Vec<(String, String)> = book
            .components
            .iter()
            .map(|c| (c.name.clone(), c.code.clone()))
            .collect();
        assert_eq!(after, before);
    }

    #[test]
    fn classes_with_attributes_are_imported() {
        let files = build(HELLO);
        let mut class = files[0].clone();
        class.name = "Registry".into();
        class.kind = VModuleKind::Class;
        class.full_text = format!("VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\nAttribute VB_Name = \"Registry\"\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = False\r\n{}", class.code);
        let mut plain = class.clone();
        plain.name = "Plain".into();
        plain.full_text = plain
            .full_text
            .replace("VB_PredeclaredId = True", "VB_PredeclaredId = False");
        let mut book = documents();
        apply(
            &mut book,
            &[class.clone(), plain],
            Forms::NONE,
            &SyncOptions::default(),
        )
        .unwrap();
        assert_eq!(book.imported, ["Registry"]);
        assert_eq!(
            recorded_hash(book.code("Registry").unwrap()),
            recorded_hash(&class.code)
        );
        assert!(book
            .components
            .iter()
            .any(|c| c.name == "Plain" && c.kind == Kind::Class));
    }

    /// A form as `ras_form::workspace::build` hands it over: marker line, code, designer streams.
    fn form(name: &str, design: &str, body: &str) -> ras_ovba::UserForm {
        let frame = format!("VERSION 5.00\r\nBegin {{C62A69F0-16DC-11CE-9E98-00AA00574A4F}} {name}\r\n   Caption = \"{name}\"\r\n   ClientHeight = 3600\r\n   ClientWidth = 4800\r\n   StartUpPosition = 1\r\nEnd\r\n");
        let mut streams = std::collections::BTreeMap::new();
        streams.insert("f".to_string(), design.as_bytes().to_vec());
        streams.insert("o".to_string(), Vec::new());
        streams.insert("\u{1}CompObj".to_string(), vec![0; 28]);
        streams.insert("\u{3}VBFrame".to_string(), frame.into_bytes());
        let code = format!(
            "' RAS-FORM forms/{name}.form.json design={design} code={:x}\n{body}",
            body.len()
        );
        ras_ovba::UserForm {
            name: name.into(),
            code,
            streams,
            storages: [(String::new(), [0; 16])].into(),
        }
    }

    fn with_forms(forms: &[ras_ovba::UserForm]) -> Forms<'_> {
        Forms {
            forms,
            codepage: 932,
        }
    }

    #[test]
    fn forms_are_imported_and_updated() {
        let mut book = documents();
        let first = [form("frmInput", "d1", "Sub A()\nEnd Sub\n")];
        let report = apply(&mut book, &[], with_forms(&first), &SyncOptions::default()).unwrap();
        assert_eq!(report.created, ["frmInput"]);
        assert_eq!(book.imported_forms.len(), 1);
        let code = book.code("frmInput").unwrap().to_string();
        assert!(
            code.starts_with("' RAS-FORM forms/frmInput.form.json design=d1 "),
            "{code}"
        );

        // The VBE stores the code its own way; the marker line decides.
        let stored = code.replace("Sub A()", "Sub a()").trim_end().to_string();
        book.components
            .iter_mut()
            .find(|c| c.name == "frmInput")
            .unwrap()
            .code = stored;
        let report = apply(&mut book, &[], with_forms(&first), &SyncOptions::default()).unwrap();
        assert_eq!(
            (report.changed(), report.unchanged.as_slice()),
            (0, ["frmInput".to_string()].as_slice())
        );

        // Only the code changed: it is rewritten in place.
        let code_only = [form("frmInput", "d1", "Sub A()\n    Beep\nEnd Sub\n")];
        let report = apply(
            &mut book,
            &[],
            with_forms(&code_only),
            &SyncOptions::default(),
        )
        .unwrap();
        assert_eq!(report.updated, ["frmInput"]);
        assert_eq!(book.imported_forms.len(), 1, "no import for a code change");
        assert_eq!(
            book.unloaded,
            ["frmInput"],
            "a loaded form is closed before its code is written"
        );
        assert!(book.code("frmInput").unwrap().contains("Beep"));

        // The design changed: the form is imported again and the old one is gone.
        let redesigned = [form("frmInput", "d2", "Sub A()\n    Beep\nEnd Sub\n")];
        let report = apply(
            &mut book,
            &[],
            with_forms(&redesigned),
            &SyncOptions::default(),
        )
        .unwrap();
        assert_eq!(report.updated, ["frmInput"]);
        assert_eq!(book.imported_forms.len(), 2);
        assert!(book.code("frmInput").unwrap().contains("design=d2 "));
        assert_eq!(
            book.components
                .iter()
                .filter(|c| c.kind == Kind::Form)
                .count(),
            1,
            "{:?}",
            book.components
        );
        assert_eq!(
            book.unloaded,
            ["frmInput", "frmInput"],
            "a loaded form is closed before it is replaced"
        );

        // A form that cannot be closed is not touched.
        let again = [form("frmInput", "d3", "")];
        book.fail_unload = true;
        let before = book.code("frmInput").unwrap().to_string();
        assert!(apply(&mut book, &[], with_forms(&again), &SyncOptions::default()).is_err());
        assert_eq!(book.code("frmInput").unwrap(), before);
        book.fail_unload = false;

        // A form that is no longer in forms/ stays in the workbook.
        let report = apply(&mut book, &[], Forms::NONE, &SyncOptions::default()).unwrap();
        assert_eq!(report.changed(), 0);
        assert!(book.code("frmInput").is_some());
    }

    #[test]
    fn a_form_made_in_the_vbe_is_not_replaced_silently() {
        let hand = "Private Sub UserForm_Click()\r\nEnd Sub\r\n";
        let mut book = documents();
        book.components.push(Component {
            name: "FrmInput".into(),
            kind: Kind::Form,
            code: hand.into(),
        });
        let forms = [form("frmInput", "d1", "")];
        let err = apply(&mut book, &[], with_forms(&forms), &SyncOptions::default()).unwrap_err();
        assert!(
            err.to_string().contains("FrmInput") && err.to_string().contains("ras form pull"),
            "{err}"
        );
        assert_eq!(book.code("FrmInput").unwrap(), hand);

        let report = apply(
            &mut book,
            &[],
            with_forms(&forms),
            &SyncOptions {
                overwrite: true,
                ..SyncOptions::default()
            },
        )
        .unwrap();
        assert_eq!(report.updated, ["frmInput"]);
        assert!(book.code("frmInput").unwrap().starts_with("' RAS-FORM "));
        assert!(book.code("FrmInput").is_none() && book.components.len() == 3);

        // Names used by something else.
        let mut book = documents();
        book.components.push(Component {
            name: "frmInput".into(),
            kind: Kind::Standard,
            code: String::new(),
        });
        assert!(apply(
            &mut book,
            &[],
            with_forms(&forms),
            &SyncOptions {
                overwrite: true,
                ..SyncOptions::default()
            }
        )
        .is_err());
        let files = build(HELLO);
        let clash = [form("Main", "d1", "")];
        let err = apply(
            &mut documents(),
            &files,
            with_forms(&clash),
            &SyncOptions::default(),
        )
        .unwrap_err();
        assert!(
            err.to_string().contains("同じ名前の RAS モジュール"),
            "{err}"
        );
    }

    #[test]
    fn a_failed_form_import_keeps_the_old_form() {
        let mut book = documents();
        let first = [
            form("frmInput", "d1", "Sub A()\nEnd Sub\n"),
            form("frmOther", "d1", ""),
        ];
        apply(&mut book, &[], with_forms(&first), &SyncOptions::default()).unwrap();
        let before: Vec<(String, String)> = book
            .components
            .iter()
            .map(|c| (c.name.clone(), c.code.clone()))
            .collect();

        // The first form is replaced, the import of the second one fails: both are as before.
        let changed = [
            form("frmInput", "d2", "Sub A()\nEnd Sub\n"),
            form("frmOther", "d2", ""),
        ];
        book.fail_import = Some("frmOther".into());
        let err = apply(
            &mut book,
            &[],
            with_forms(&changed),
            &SyncOptions::default(),
        )
        .unwrap_err();
        assert!(err.to_string().contains("元に戻しました"), "{err}");
        let mut after: Vec<(String, String)> = book
            .components
            .iter()
            .map(|c| (c.name.clone(), c.code.clone()))
            .collect();
        let mut expected = before.clone();
        after.sort();
        expected.sort();
        assert_eq!(after, expected);
    }

    fn adopting(names: &[&str]) -> SyncOptions {
        SyncOptions {
            adopt: names.iter().map(|n| n.to_string()).collect(),
            ..SyncOptions::default()
        }
    }

    #[test]
    fn hand_written_code_taken_over_into_the_project_is_replaced() {
        let files = build(HELLO);
        let hand = "Sub Hello()\r\n    MsgBox \"hi\"\r\nEnd Sub\r\n";
        // A module of the same name.
        let mut book = documents();
        book.components.push(Component {
            name: "main".into(),
            kind: Kind::Standard,
            code: hand.into(),
        });
        let report = apply(&mut book, &files, Forms::NONE, &adopting(&["Main"])).unwrap();
        assert_eq!(report.updated, ["main"]);
        assert!(book.code("main").unwrap().starts_with("' RAS-GENERATED "));
        // A module the project generates under another name (`mod_Main` → `Main`) goes.
        let mut book = documents();
        book.components.push(Component {
            name: "mod_Main".into(),
            kind: Kind::Standard,
            code: hand.into(),
        });
        let report = apply(&mut book, &files, Forms::NONE, &adopting(&["mod_Main"])).unwrap();
        assert!(report.created.contains(&"Main".to_string()), "{report:?}");
        assert_eq!(report.removed, ["mod_Main"]);
        assert!(book.code("mod_Main").is_none());
        // Without the take-over, it stays (and another hand-written module is still refused).
        let mut book = documents();
        book.components.push(Component {
            name: "mod_Main".into(),
            kind: Kind::Standard,
            code: hand.into(),
        });
        apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        assert_eq!(book.code("mod_Main").unwrap(), hand);
        let mut book = documents();
        book.components.push(Component {
            name: "mod_Main".into(),
            kind: Kind::Standard,
            code: hand.into(),
        });
        book.components.push(Component {
            name: "Main".into(),
            kind: Kind::Standard,
            code: hand.into(),
        });
        assert!(apply(&mut book, &files, Forms::NONE, &adopting(&["mod_Main"])).is_err());
    }

    #[test]
    fn hand_written_document_code_taken_over_goes() {
        let files = build_with(HELLO, &[("Sheet1", ON_CHANGE)]);
        let hand = "Option Explicit\r\nPrivate Sub Worksheet_Change(ByVal Target As Range)\r\n    MsgBox Target.Address\r\nEnd Sub\r\n";
        let mut book = documents();
        book.components
            .iter_mut()
            .find(|c| c.name == "Sheet1")
            .unwrap()
            .code = hand.into();
        // Not taken over: the hand-written code is not replaced.
        assert!(apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).is_err());
        let report = apply(&mut book, &files, Forms::NONE, &adopting(&["Sheet1"])).unwrap();
        assert!(report.updated.contains(&"Sheet1".to_string()), "{report:?}");
        let code = book.code("Sheet1").unwrap();
        assert!(code.starts_with("' RAS-GENERATED hash="), "{code}");
        assert_eq!(code.matches("Sub Worksheet_Change(").count(), 1, "{code}");
        assert!(!code.contains("MsgBox Target.Address"), "{code}");

        // A file that generates nothing for the sheet: its hand-written code still goes.
        let mut book = documents();
        book.components
            .iter_mut()
            .find(|c| c.name == "Sheet1")
            .unwrap()
            .code = hand.into();
        apply(
            &mut book,
            &build(HELLO),
            Forms::NONE,
            &adopting(&["Sheet1"]),
        )
        .unwrap();
        assert_eq!(book.code("Sheet1").unwrap(), "");
    }

    #[test]
    fn a_form_made_in_the_vbe_and_taken_over_is_replaced() {
        let mut book = documents();
        book.components.push(Component {
            name: "frmInput".into(),
            kind: Kind::Form,
            code: "Private Sub UserForm_Click()\r\nEnd Sub\r\n".into(),
        });
        let forms = [form("frmInput", "d1", "")];
        let report = apply(&mut book, &[], with_forms(&forms), &adopting(&["frmInput"])).unwrap();
        assert_eq!(report.updated, ["frmInput"]);
        assert!(book.code("frmInput").unwrap().starts_with("' RAS-FORM "));
    }

    #[test]
    fn pending_take_overs_are_left_alone() {
        let hand = "Sub Hello()\r\nEnd Sub\r\n";
        let sheet = "Private Sub Worksheet_Change(ByVal Target As Range)\r\nEnd Sub\r\n";
        let files = build_with(HELLO, &[("Sheet1", ON_CHANGE)]);
        let mut book = documents();
        book.components.push(Component {
            name: "mod_Main".into(),
            kind: Kind::Standard,
            code: hand.into(),
        });
        book.components.push(Component {
            name: "frmInput".into(),
            kind: Kind::Form,
            code: "Private Sub UserForm_Click()\r\nEnd Sub\r\n".into(),
        });
        book.components
            .iter_mut()
            .find(|c| c.name == "Sheet1")
            .unwrap()
            .code = sheet.into();
        let forms = [form("frmInput", "d1", "")];
        let opts = SyncOptions {
            pending: vec![
                ("mod_Main".into(), "Main".into()),
                ("Sheet1".into(), "Sheet1".into()),
                ("frmInput".into(), "frmInput".into()),
            ],
            ..SyncOptions::default()
        };
        let report = apply(&mut book, &files, with_forms(&forms), &opts).unwrap();
        assert_eq!(report.pending, ["mod_Main", "Sheet1", "frmInput"]);
        assert!(book.code("Main").is_none(), "the generated module waits");
        assert_eq!(book.code("mod_Main").unwrap(), hand);
        assert_eq!(book.code("Sheet1").unwrap(), sheet);
        assert!(!book.code("frmInput").unwrap().starts_with("' RAS-FORM "));
    }
}

#[cfg(test)]
mod foreign_tests {
    use super::Foreign;

    #[test]
    fn the_warning_tells_where_the_code_may_have_come_from() {
        let code = "Attribute VB_Name = \"Sheet2\"\r\n' RAS-GENERATED hash=1\r\nPrivate Sub Worksheet_Activate()\r\nEnd Sub\r\n";
        let source = code.replace("Sheet2", "Sheet1");
        let docs = [
            ("Sheet1", source.as_str()),
            ("Sheet2", code),
            ("ThisWorkbook", ""),
        ];
        // A sheet whose code another sheet of the book has: a copy of it.
        let copy = Foreign::new("Sheet2", false, docs);
        assert_eq!(copy.copy_of.as_deref(), Some("Sheet1"));
        assert!(copy.warning("ras pack").contains("シート `Sheet1` を複製"));
        // No such sheet: a copy from another book or another project; both are told.
        let docs = [("Sheet2", code), ("ThisWorkbook", "")];
        let unknown = Foreign::new("Sheet2", false, docs);
        assert_eq!(unknown.copy_of, None);
        let w = unknown.warning("ras pack");
        assert!(
            w.contains("別のブック") && w.contains("別の RAS プロジェクト"),
            "{w}"
        );
        // The workbook's module cannot be a copy of a sheet.
        let docs = [("Sheet1", code), ("ThisWorkbook", code)];
        let book = Foreign::new("ThisWorkbook", true, docs);
        assert_eq!(book.copy_of, None);
        let w = book.warning("ras sync");
        assert!(
            w.contains("別の RAS プロジェクト") && w.contains("ras sync --overwrite"),
            "{w}"
        );
        assert!(!w.contains("複製"), "{w}");
    }
}
