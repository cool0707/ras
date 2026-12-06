//! The live sync carries out a [`Plan`] over the VBE object model (spec §14.6, §14.7).
//!
//! The rules — what is written, what is left alone, what stops the sync — are those of
//! [`ras_plan`], shared with `ras pack` and the playground. The project is behind
//! [`VbProject`], so the execution is tested without Excel.

pub use ras_plan::*;

use ras_compiler::emit::OutputFile;
use ras_compiler::vba::VModuleKind;

use crate::SyncError;
use ras_i18n::trf;

/// The VBA project of the open workbook.
pub trait VbProject {
    fn components(&mut self) -> Result<Vec<Component>, SyncError>;
    /// The code name of the workbook (`ThisWorkbook` unless it was renamed).
    fn workbook_code_name(&mut self) -> Result<String, SyncError>;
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

/// A component name that no component of the project has.
fn spare_name(existing: &[Component]) -> String {
    (1..)
        .map(|n| format!("RasOld{n}"))
        .find(|candidate| !existing.iter().any(|c| same_name(&c.name, candidate)))
        .expect("a free name")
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

/// Brings the project in line with the generated modules ([`plan`]).
///
/// Nothing is written when a check fails. Modules edited in the VBE are left alone and
/// reported ([`Report::drifted`]). When a write fails half-way, the modules already written
/// are put back as they were (spec §14.6 "一括性").
pub fn apply(
    project: &mut dyn VbProject,
    files: &[OutputFile],
    forms: Forms,
    opts: &SyncOptions,
) -> Result<Report, SyncError> {
    let book = Book {
        components: project.components()?,
        workbook: project.workbook_code_name()?,
    };
    let plan = ras_plan::plan(&book, files, forms.forms, opts)
        .map_err(|e| SyncError::Failed(e.to_string()))?;
    let mut report = plan.report;
    let existing = &book.components;

    // Forms that are replaced or whose code is rewritten must not be loaded.
    let mut busy_forms: Vec<String> = Vec::new();
    for op in &plan.ops {
        let name = match op {
            Op::ReplaceForm { old, .. } => old,
            Op::WriteForm { name, .. } => name,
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
    let mut set_aside: Vec<Component> = existing.clone();
    let mut journal: Vec<Undo> = Vec::new();
    // Old forms that were set aside; they go once everything else worked.
    let mut leftovers: Vec<String> = Vec::new();
    let mut failure = None;
    for op in plan.ops {
        let result = match op {
            Op::CreateForm(form) => export(form)
                .and_then(|files| project.import_form(&form.name, &files))
                .map(|()| {
                    journal.push(Undo::Remove(form.name.clone()));
                    report.created.push(form.name.clone());
                }),
            Op::ReplaceForm { old, form } => export(form).and_then(|files| {
                let aside = spare_name(&set_aside);
                set_aside.push(Component {
                    name: aside.clone(),
                    kind: Kind::Form,
                    code: String::new(),
                });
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
            Op::Create(f) => create(project, &f).map(|()| {
                journal.push(Undo::Remove(f.name.clone()));
                report.created.push(f.name.clone());
            }),
            Op::WriteDocument { name, code, before } => {
                write(project, &mut journal, &mut report, name, &code, before)
            }
            Op::WriteForm { name, form, before } => {
                write(project, &mut journal, &mut report, name, &form.code, before)
            }
            Op::Update { old, file } if old.kind == kind_of(&file.kind) => {
                let before = old.code.clone();
                write(
                    project,
                    &mut journal,
                    &mut report,
                    old.name,
                    &file.code,
                    before,
                )
            }
            // A module of the same name but of the other kind (module / class) is replaced.
            Op::Update { old, file } => project.remove(&old.name).and_then(|()| {
                journal.push(Undo::Recreate(old.clone()));
                create(project, &file).map(|()| {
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

/// Rewrites the whole code of the existing component `name`.
fn write(
    project: &mut dyn VbProject,
    journal: &mut Vec<Undo>,
    report: &mut Report,
    name: String,
    code: &str,
    before: String,
) -> Result<(), SyncError> {
    project.set_code(&name, code)?;
    journal.push(Undo::Restore {
        name: name.clone(),
        code: before,
    });
    report.updated.push(name);
    Ok(())
}

#[cfg(test)]
mod tests;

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
