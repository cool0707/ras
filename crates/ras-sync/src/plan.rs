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
        /// The code name of the workbook; empty: `ThisWorkbook`.
        workbook: String,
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
        fn workbook_code_name(&mut self) -> Result<String, SyncError> {
            Ok(if self.workbook.is_empty() {
                "ThisWorkbook".to_string()
            } else {
                self.workbook.clone()
            })
        }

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
        let mut project = ras_compiler::load_project(&dir).unwrap();
        project.context.sheet_code_names = vec!["Sheet1".into()];
        let prog = project.analyze();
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

    #[test]
    fn this_workbook_is_written_into_the_renamed_workbook_module() {
        let files = build_with(HELLO, &[("ThisWorkbook", ON_OPEN)]);
        let mut book = Fake::with(&[
            ("DieseArbeitsmappe", Kind::Document, ""),
            ("Sheet1", Kind::Document, ""),
        ]);
        book.workbook = "DieseArbeitsmappe".into();
        let report = apply(&mut book, &files, Forms::NONE, &SyncOptions::default()).unwrap();
        assert!(
            report.updated.contains(&"DieseArbeitsmappe".to_string()),
            "{report:?}"
        );
        assert!(book
            .code("DieseArbeitsmappe")
            .unwrap()
            .contains("Workbook_Open"));
    }

    fn file_book(components: &[(&str, Kind, &str)]) -> Book {
        Book {
            components: Fake::with(components).components,
            workbook: "ThisWorkbook".into(),
        }
    }

    #[test]
    fn a_name_that_differs_in_case_is_the_same_module() {
        let files = build(HELLO);
        let generated = files.iter().find(|f| f.name == "Main").unwrap();
        let book = file_book(&[
            ("ThisWorkbook", Kind::Document, ""),
            ("main", Kind::Standard, &generated.code),
        ]);
        let plan = plan(&book, &files, &[], &SyncOptions::default()).unwrap();
        assert!(plan.pack_parts().remove_modules.is_empty());
        assert!(plan.report.unchanged.contains(&"main".to_string()));
    }

    #[test]
    fn a_pending_module_is_not_removed() {
        let files = build(HELLO);
        let generated = files.iter().find(|f| f.name == "Main").unwrap();
        let book = file_book(&[
            ("ThisWorkbook", Kind::Document, ""),
            ("Main", Kind::Standard, &generated.code),
            ("mod_Main", Kind::Standard, "Sub A()\nEnd Sub\n"),
        ]);
        let opts = SyncOptions {
            pending: vec![("mod_Main".into(), "Main".into())],
            ..SyncOptions::default()
        };
        let plan = plan(&book, &files, &[], &opts).unwrap();
        assert!(plan.pack_parts().remove_modules.is_empty());
        assert!(plan.modules.iter().all(|f| f.name != "Main"));
    }

    #[test]
    fn a_form_or_sheet_of_a_module_name_stops_even_an_overwrite() {
        let files = build(HELLO);
        let opts = SyncOptions {
            overwrite: true,
            ..SyncOptions::default()
        };
        for kind in [Kind::Form, Kind::Document] {
            let book = file_book(&[("ThisWorkbook", Kind::Document, ""), ("Main", kind, "")]);
            assert_eq!(
                plan(&book, &files, &[], &opts).unwrap_err(),
                PlanError::NameTaken("Main".into())
            );
        }
    }

    #[test]
    fn an_overwrite_reports_the_hand_written_modules_it_replaces_and_clears_old_sheet_code() {
        let files = build(HELLO);
        let old = build_with(HELLO, &[("Sheet1", ON_CHANGE)]);
        let sheet = old.iter().find(|f| f.name == "Sheet1").unwrap();
        let book = file_book(&[
            ("ThisWorkbook", Kind::Document, ""),
            ("Sheet1", Kind::Document, &sheet.code),
            ("Main", Kind::Standard, "Sub Hand()\nEnd Sub\n"),
        ]);
        let opts = SyncOptions {
            overwrite: true,
            ..SyncOptions::default()
        };
        let plan = plan(&book, &files, &[], &opts).unwrap();
        assert_eq!(plan.report.replaced, ["Main"]);
        let parts = plan.pack_parts();
        assert!(
            parts
                .document_code
                .iter()
                .any(|d| d.code_name == "Sheet1" && d.code.is_empty()),
            "{:?}",
            parts.document_code
        );
    }

    #[test]
    fn a_sheet_without_a_module_yet_takes_its_code_in_a_file() {
        let files = build_with(HELLO, &[("Sheet1", ON_CHANGE)]);
        let book = ras_ovba::UnpackedBook {
            project: None,
            code_names: ras_ovba::CodeNames {
                workbook: "ThisWorkbook".into(),
                sheets: vec![ras_ovba::SheetCodeName {
                    sheet_name: "Sheet1".into(),
                    code_name: "Sheet1".into(),
                }],
            },
            has_signature: false,
        };
        let plan = plan(&Book::of_file(&book), &files, &[], &SyncOptions::default()).unwrap();
        assert!(plan
            .pack_parts()
            .document_code
            .iter()
            .any(|d| d.code_name == "Sheet1"));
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
