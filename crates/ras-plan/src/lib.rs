//! What writing the generated VBA does to a workbook (spec §14.6, §14.7, §14.9), whichever way
//! the workbook is reached.
//!
//! [`plan`] compares the generated modules and user forms with the components of the workbook
//! and decides what to create, rewrite or remove, and what stops the write. It reads nothing and
//! writes nothing: the live sync carries a [`Plan`] out over COM (`ras_sync::plan::apply`), and
//! `ras pack` and the playground write it into the workbook file ([`Plan::pack_parts`]).

pub mod web;

use ras_compiler::emit::{has_drifted, same_code, OutputFile};
use ras_compiler::vba::VModuleKind;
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
    pub fn adopts(&self, name: &str) -> bool {
        self.adopt.iter().any(|n| same_name(n, name))
    }

    pub fn is_pending(&self, name: &str) -> bool {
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
    /// Hand-written standard and class modules of the same name that an overwrite replaces.
    pub replaced: Vec<String>,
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

/// VBA names compare case-insensitively (as `ras_ovba` compares them).
pub fn same_name(a: &str, b: &str) -> bool {
    a.to_lowercase() == b.to_lowercase()
}

/// The kind of component a generated module becomes.
pub fn kind_of(k: &VModuleKind) -> Kind {
    match k {
        VModuleKind::Standard => Kind::Standard,
        VModuleKind::Class => Kind::Class,
        VModuleKind::Document => Kind::Document,
        VModuleKind::Form => Kind::Form,
    }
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

/// The module kind of the file format for a generated module.
pub fn module_kind(k: &VModuleKind) -> ras_ovba::ModuleKind {
    match k {
        VModuleKind::Standard => ras_ovba::ModuleKind::Standard,
        VModuleKind::Class => ras_ovba::ModuleKind::Class,
        VModuleKind::Document => ras_ovba::ModuleKind::Document,
        VModuleKind::Form => ras_ovba::ModuleKind::Form,
    }
}

/// The workbook as a plan sees it.
#[derive(Debug, Clone)]
pub struct Book {
    /// Its VBA components. A sheet the workbook has no module for yet is a document module
    /// with no code.
    pub components: Vec<Component>,
    /// The code name of the workbook (`ThisWorkbook` unless it was renamed): what
    /// `objects/ThisWorkbook.ras` generates is written into this module (spec §12.2).
    pub workbook: String,
}

impl Book {
    /// The workbook of a file: its modules, and the sheets it records code names for.
    pub fn of_file(book: &ras_ovba::UnpackedBook) -> Book {
        let mut components: Vec<Component> = book
            .project
            .iter()
            .flat_map(|p| &p.modules)
            .map(|m| Component {
                name: m.name.clone(),
                kind: match m.kind {
                    ras_ovba::ModuleKind::Standard => Kind::Standard,
                    ras_ovba::ModuleKind::Class => Kind::Class,
                    ras_ovba::ModuleKind::Document => Kind::Document,
                    ras_ovba::ModuleKind::Form => Kind::Form,
                },
                code: m.source.clone(),
            })
            .collect();
        let code_names = std::iter::once(&book.code_names.workbook)
            .chain(book.code_names.sheets.iter().map(|s| &s.code_name));
        for name in code_names {
            if !name.is_empty() && !components.iter().any(|c| same_name(&c.name, name)) {
                components.push(Component {
                    name: name.clone(),
                    kind: Kind::Document,
                    code: String::new(),
                });
            }
        }
        Book {
            components,
            workbook: book.code_names.workbook.clone(),
        }
    }

    fn find(&self, name: &str) -> Option<&Component> {
        self.components.iter().find(|c| same_name(&c.name, name))
    }

    /// The name of the generated module for the document module `name`.
    fn generated_name<'a>(&self, name: &'a str) -> &'a str {
        if same_name(name, &self.workbook) {
            "ThisWorkbook"
        } else {
            name
        }
    }

    /// The document module a generated document module `name` is written into.
    fn document_of<'a>(&'a self, name: &'a str) -> &'a str {
        if same_name(name, "ThisWorkbook") && !self.workbook.is_empty() {
            &self.workbook
        } else {
            name
        }
    }
}

/// One change to the workbook.
#[derive(Debug, Clone)]
pub enum Op<'a> {
    /// A new standard or class module.
    Create(OutputFile),
    /// The existing standard or class module `old` gets what `file` generates. Of the other
    /// kind (module / class), it is replaced.
    Update { old: Component, file: OutputFile },
    /// The whole code of the document module `name` (its spelling in the workbook) becomes `code`.
    WriteDocument {
        name: String,
        code: String,
        before: String,
    },
    /// A new user form.
    CreateForm(&'a ras_ovba::UserForm),
    /// The design of the form `old` changed: it is imported anew.
    ReplaceForm {
        old: String,
        form: &'a ras_ovba::UserForm,
    },
    /// Only the code of the form `name` (its spelling in the workbook) changed.
    WriteForm {
        name: String,
        form: &'a ras_ovba::UserForm,
        before: String,
    },
    /// A module RAS generated earlier and no longer generates.
    Remove(Component),
}

/// What writing the project into a workbook does.
#[derive(Debug, Clone, Default)]
pub struct Plan<'a> {
    /// The changes, in the order they are carried out.
    pub ops: Vec<Op<'a>>,
    /// The generated standard and class modules that are written (pending ones left out).
    pub modules: Vec<OutputFile>,
    /// The user forms that are written (pending ones left out).
    pub forms: Vec<&'a ras_ovba::UserForm>,
    /// The document modules whose generated code is already in the workbook (name, code): not
    /// written, but part of what the workbook holds after the write.
    pub kept_documents: Vec<(String, String)>,
    /// What is left alone and why (`created`, `updated` and `removed` are filled in by whoever
    /// carries the plan out).
    pub report: Report,
}

/// Why nothing is written.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum PlanError {
    /// `objects/<name>.ras` names no sheet of the workbook.
    NoDocument(String),
    /// A generated module has the name of a sheet, a form or another component of the workbook.
    NameTaken(String),
    /// Modules of the same name that RAS did not generate (without an overwrite).
    HandWritten(Vec<String>),
    /// A user form has the name of a generated module.
    FormNameClash(String),
    /// The workbook has a component of a form's name that is not a form.
    NotAForm(String),
    /// Forms of the same name that were not generated from `forms/` (without an overwrite).
    HandMadeForms(Vec<String>),
}

impl std::fmt::Display for PlanError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let text = match self {
            PlanError::NoDocument(name) => trf!("ブックに `{name}` というコード名のシート（またはブック）がありません（objects/{name}.ras）。Excel 側でシートを追加するか、objects/ のファイル名を直してください。シートのコード名を変えたときは、ファイル名も変えてください", "The workbook has no sheet (or workbook) with the code name `{name}` (objects/{name}.ras). Add the sheet in Excel, or correct the file name in objects/. When you change a sheet's code name, rename its file too"),
            PlanError::NameTaken(name) => trf!("`{name}` という名前は、ブックのシートやフォームがすでに使っています。RAS 側のファイル名を変えてください", "The name `{name}` is already used by a sheet or form of the workbook. Rename the RAS file"),
            PlanError::HandWritten(names) => trf!(
                "ブックには RAS が生成したものではない同名のモジュールがあります: {}\n  このまま同期すると手書きのコードが失われます。VBE でモジュール名を変えるか、RAS 側のファイル名を変えてください。置き換えてよい場合は上書きを指定してください",
                "The workbook has modules of the same name that RAS did not generate: {}\n  Syncing now would lose the hand-written code. Rename the modules in the VBE, or rename the RAS files. To replace them, ask for an overwrite",
                names.join(", ")
            ),
            PlanError::FormNameClash(name) => trf!("ユーザーフォーム `{name}` と同じ名前の RAS モジュールがあります。どちらかの名前を変えてください", "A RAS module has the same name as the user form `{name}`. Rename one of them"),
            PlanError::NotAForm(name) => trf!("ブックには `{name}` という名前のフォームではないモジュールがあります。フォーム名を変えてください", "The workbook has a module named `{name}` that is not a form. Rename the form"),
            PlanError::HandMadeForms(names) => trf!(
                "ブックには forms/ から生成したものではない同名のユーザーフォームがあります: {}\n  このまま同期すると VBE で作ったフォームとそのコードが失われます。フォーム名を変えるか、`ras form pull` で forms/ に取り出してください。置き換えてよい場合は上書きを指定してください",
                "The workbook has user forms of the same name that were not generated from forms/: {}\n  Syncing now would lose the forms made in the VBE and their code. Rename the forms, or extract them into forms/ with `ras form pull`. To replace them, ask for an overwrite",
                names.join(", ")
            ),
        };
        f.write_str(&text)
    }
}

impl std::error::Error for PlanError {}

/// Decides how to bring `book` in line with the generated modules `files` and the user forms
/// `forms` (spec §14.6, §14.7).
///
/// Document modules are written as a whole from their files. Generated modules edited in the
/// VBE (drift) are left alone and reported unless `opts.overwrite`; whether that stops the
/// write is the caller's choice. A form is imported as a whole when it is new or its design
/// changed (the marker line of its code records a hash of the design); otherwise only its
/// code is rewritten.
pub fn plan<'a>(
    book: &Book,
    files: &[OutputFile],
    forms: &'a [ras_ovba::UserForm],
    opts: &SyncOptions,
) -> Result<Plan<'a>, PlanError> {
    // The code of a form (`forms/<Name>.ras`) travels with its designer (`forms`), not as a module of its own.
    // What a pending take-over generates is not written yet.
    let mut plan = Plan::default();
    for (component, _) in &opts.pending {
        plan.report.pending.push(component.clone());
    }
    let files: Vec<OutputFile> = files
        .iter()
        .filter(|f| f.kind != VModuleKind::Form && !opts.is_pending(&f.name))
        .map(|f| without_pending_inits(f, opts))
        .collect();
    let existing = &book.components;
    let mut hand_written = Vec::new();
    let report = &mut plan.report;

    // Document modules are written as a whole from their files (spec §12.2, §14.6).
    for f in files.iter().filter(|f| f.kind == VModuleKind::Document) {
        let target = book.document_of(&f.name);
        if book
            .find(target)
            .filter(|c| c.kind == Kind::Document)
            .is_none()
        {
            return Err(PlanError::NoDocument(f.name.clone()));
        }
    }
    let documents = || {
        existing
            .iter()
            .filter(|c| c.kind == Kind::Document)
            .map(|c| (c.name.as_str(), c.code.as_str()))
    };
    for doc in existing.iter().filter(|c| c.kind == Kind::Document) {
        let generated_name = book.generated_name(&doc.name);
        if opts.is_pending(&doc.name) || opts.is_pending(generated_name) {
            continue;
        }
        let generated = files
            .iter()
            .find(|f| f.kind == VModuleKind::Document && same_name(&f.name, generated_name));
        let own = opts.written.iter().any(|n| same_name(n, generated_name));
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
                    plan.kept_documents
                        .push((doc.name.clone(), doc.code.clone()));
                }
            }
            DocumentAction::Write(code) => plan.ops.push(Op::WriteDocument {
                name: doc.name.clone(),
                code,
                before: doc.code.clone(),
            }),
            DocumentAction::Keep => {}
            DocumentAction::Drifted => report.drifted.push(doc.name.clone()),
            DocumentAction::HandWritten => hand_written.push(doc.name.clone()),
            DocumentAction::Foreign => report.foreign.push(Foreign::new(
                &doc.name,
                same_name(&doc.name, &book.workbook),
                documents(),
            )),
        }
    }

    for f in files.iter().filter(|f| f.kind != VModuleKind::Document) {
        plan.modules.push(f.clone());
        let Some(c) = book.find(&f.name) else {
            plan.ops.push(Op::Create(f.clone()));
            continue;
        };
        if !matches!(c.kind, Kind::Standard | Kind::Class) {
            return Err(PlanError::NameTaken(c.name.clone()));
        }
        match has_drifted(&c.code) {
            None if has_code(&c.code) && !opts.adopts(&c.name) => {
                if !opts.overwrite {
                    hand_written.push(c.name.clone());
                    continue;
                }
                report.replaced.push(c.name.clone());
            }
            // (What was added to it in the VBE was taken over: written again from its file.)
            Some(true) if !opts.overwrite && !opts.adopts(&c.name) => {
                report.drifted.push(c.name.clone());
                continue;
            }
            _ => {}
        }
        if c.kind == kind_of(&f.kind) && same_code(&c.code, &f.code) {
            report.unchanged.push(c.name.clone());
        } else {
            plan.ops.push(Op::Update {
                old: c.clone(),
                file: f.clone(),
            });
        }
    }
    if !hand_written.is_empty() {
        return Err(PlanError::HandWritten(hand_written));
    }

    let mut hand_made = Vec::new();
    for form in forms.iter().filter(|f| !opts.is_pending(&f.name)) {
        if files.iter().any(|f| same_name(&f.name, &form.name)) {
            return Err(PlanError::FormNameClash(form.name.clone()));
        }
        plan.forms.push(form);
        let Some(c) = book.find(&form.name) else {
            plan.ops.push(Op::CreateForm(form));
            continue;
        };
        if c.kind != Kind::Form {
            return Err(PlanError::NotAForm(c.name.clone()));
        }
        let (old, new) = (form_marker(&c.code), form_marker(&form.code));
        match old {
            None if !opts.overwrite && !opts.adopts(&c.name) => hand_made.push(c.name.clone()),
            Some(old) if Some(old) == new => plan.report.unchanged.push(c.name.clone()),
            Some(old) if design_of(old).is_some() && design_of(old) == new.and_then(design_of) => {
                plan.ops.push(Op::WriteForm {
                    name: c.name.clone(),
                    form,
                    before: c.code.clone(),
                });
            }
            _ => plan.ops.push(Op::ReplaceForm {
                old: c.name.clone(),
                form,
            }),
        }
    }
    if !hand_made.is_empty() {
        return Err(PlanError::HandMadeForms(hand_made));
    }

    // What RAS generated earlier and no longer generates (document modules: above).
    for c in existing {
        if c.kind == Kind::Document
            || files.iter().any(|f| same_name(&f.name, &c.name))
            || opts.is_pending(&c.name)
        {
            continue;
        }
        match c.kind {
            Kind::Standard | Kind::Class => match has_drifted(&c.code) {
                Some(true) if !opts.overwrite => plan.report.drifted.push(c.name.clone()),
                Some(_) => plan.ops.push(Op::Remove(c.clone())),
                // Taken over into a RAS module of another name (`mod_Main` → `ModMain`).
                None if c.kind == Kind::Standard && opts.adopts(&c.name) => {
                    plan.ops.push(Op::Remove(c.clone()))
                }
                None => {}
            },
            _ => {}
        }
    }
    Ok(plan)
}

/// What a [`Plan`] writes into a workbook file: the parts of a [`ras_ovba::PackRequest`].
#[derive(Debug, Clone, Default)]
pub struct PackParts {
    pub modules: Vec<ras_ovba::VbaModule>,
    pub document_code: Vec<ras_ovba::DocumentCode>,
    pub remove_modules: Vec<String>,
    pub forms: Vec<ras_ovba::UserForm>,
    /// The document modules left as they are because they already hold their generated code
    /// (not written; see [`PackParts::generated_code`]).
    pub kept_document_code: Vec<ras_ovba::DocumentCode>,
}

impl PackParts {
    /// The generated code the workbook holds after the write, by module (name, code): what is
    /// written and the document modules left as they were. What the embedded sources record
    /// (spec §14.9.7): a module missing here reads as written by another build.
    pub fn generated_code(&self) -> impl Iterator<Item = (&str, &str)> {
        self.modules
            .iter()
            .map(|m| (m.name.as_str(), m.source.as_str()))
            .chain(
                self.document_code
                    .iter()
                    .chain(&self.kept_document_code)
                    .map(|d| (d.code_name.as_str(), d.code.as_str())),
            )
            .chain(
                self.forms
                    .iter()
                    .map(|f| (f.name.as_str(), f.code.as_str())),
            )
    }
}

impl Plan<'_> {
    /// The plan as a write into the workbook file. Every generated module and form is given:
    /// the file format keeps what did not change as it was.
    pub fn pack_parts(&self) -> PackParts {
        let mut parts = PackParts {
            modules: self
                .modules
                .iter()
                .map(|f| ras_ovba::VbaModule {
                    name: f.name.clone(),
                    kind: module_kind(&f.kind),
                    source: f.stream_text(),
                })
                .collect(),
            forms: self.forms.iter().map(|f| (*f).clone()).collect(),
            kept_document_code: self
                .kept_documents
                .iter()
                .map(|(name, code)| ras_ovba::DocumentCode {
                    code_name: name.clone(),
                    code: code.clone(),
                })
                .collect(),
            ..PackParts::default()
        };
        for op in &self.ops {
            match op {
                Op::WriteDocument { name, code, .. } => {
                    parts.document_code.push(ras_ovba::DocumentCode {
                        code_name: name.clone(),
                        code: code.clone(),
                    })
                }
                Op::Remove(c) => parts.remove_modules.push(c.name.clone()),
                _ => {}
            }
        }
        parts
    }
}
