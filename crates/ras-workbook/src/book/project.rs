//! The VBA project of a macro workbook kept in line with its sheets, on the model: the document
//! module of each sheet is named after its code name, as Excel keeps it (a sheet added gets
//! one, a removed one's goes, one given another code name has its module renamed). What
//! `ras-ovba` does on a file when it edits the sheets ([`ras_ovba::edit_sheet_bytes`]), on the
//! project the model holds.

use umya_spreadsheet::vba::{
    DocumentKind, DocumentSpec, ProjectEdit, VbaProject, build_project,
};

use super::{Book, Result};

/// The code name of a workbook that has none written ("ThisWorkbook").
const WORKBOOK_CODE_NAME: &str = "ThisWorkbook";

impl Book {
    /// The names of the modules of the workbook's VBA project (none without one).
    pub fn project_modules(&self) -> Vec<String> {
        self.file
            .macros_code()
            .and_then(|bin| VbaProject::read(bin).ok())
            .map(|p| p.modules().iter().map(|m| m.name().to_string()).collect())
            .unwrap_or_default()
    }

    /// Whether the workbook's VBA project is locked for viewing: its modules cannot be changed.
    pub fn project_protected(&self) -> bool {
        self.file
            .macros_code()
            .and_then(|bin| VbaProject::read(bin).ok())
            .is_some_and(|p| p.is_protected())
    }

    /// The code name of the workbook (its document module): "ThisWorkbook" when the file has
    /// none.
    pub fn workbook_code_name(&self) -> String {
        self.file
            .code_name()
            .filter(|c| !c.is_empty())
            .unwrap_or(WORKBOOK_CODE_NAME)
            .to_string()
    }

    /// The workbook and its sheets given the code names they go by when none is written
    /// (`ThisWorkbook`, `Sheet<n>`: the first free, in their order), as `ras-ovba` writes them
    /// before a sheet comes or goes, which would otherwise change them.
    pub fn pin_code_names(&mut self) {
        if self.file.code_name().is_none_or(str::is_empty) {
            self.file.set_code_name(WORKBOOK_CODE_NAME);
        }
        let mut used: Vec<String> = std::iter::once(self.workbook_code_name())
            .chain((0..self.sheet_count()).filter_map(|si| self.code_name(si)))
            .map(|c| c.to_lowercase())
            .collect();
        for si in 0..self.sheet_count() {
            if self.code_name(si).is_some() {
                continue;
            }
            let free = (1..)
                .map(|n| format!("Sheet{n}"))
                .find(|c| !used.contains(&c.to_lowercase()))
                .unwrap_or_default();
            used.push(free.to_lowercase());
            if let Ok(ws) = self.file.sheet_mut(si) {
                ws.set_code_name(free);
            }
        }
    }

    /// The VBA project brought in line with the sheets: the module `rename` (old, new) renamed,
    /// the document modules of sheets that are gone removed, the new sheets given theirs. The
    /// project's signature no longer signs it when it changed. Nothing without a project.
    pub fn project_follows_sheets(&mut self, rename: Option<(String, String)>) -> Result<()> {
        let Some(bin) = self.file.macros_code() else {
            return Ok(());
        };
        let loaded = VbaProject::read(bin).map_err(project_error)?;
        let mut documents = vec![DocumentSpec {
            code_name: self.workbook_code_name(),
            kind: DocumentKind::Workbook,
        }];
        documents.extend(
            (0..self.sheet_count())
                .filter_map(|si| self.code_name(si))
                .map(|code_name| DocumentSpec {
                    code_name,
                    kind: DocumentKind::Worksheet,
                }),
        );
        let edit = ProjectEdit {
            rename: rename.into_iter().collect(),
            keep_documents: Some(documents.iter().map(|d| d.code_name.clone()).collect()),
            ..ProjectEdit::default()
        };
        let built = build_project(Some(&loaded), &documents, &edit).map_err(project_error)?;
        let before: Vec<&str> = loaded.modules().iter().map(|m| m.name()).collect();
        let after: Vec<&str> = built.modules.iter().map(|m| m.name.as_str()).collect();
        if before != after {
            self.file.set_macros_code(built.bytes);
        }
        Ok(())
    }
}

fn project_error(e: impl std::fmt::Display) -> String {
    ras_i18n::trf!(
        "VBA プロジェクトをシートに合わせられません（{e}）",
        "Cannot bring the VBA project in line with the sheets ({e})"
    )
}
