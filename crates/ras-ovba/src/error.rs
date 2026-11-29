//! Error type shared by the whole crate.

use std::fmt;

use umya_spreadsheet::vba::VbaError;

/// Everything that can go wrong while reading or writing a VBA project.
#[derive(Debug)]
#[non_exhaustive]
pub enum OvbaError {
    /// File-system level failure.
    Io(std::io::Error),
    /// The OPC (zip) container could not be read or written.
    Zip(zip::result::ZipError),
    /// The compound file (`vbaProject.bin`) could not be read or written
    /// ([`VbaError::Cfb`]).
    Cfb(std::io::Error),
    /// The data does not follow \[MS-OVBA\] / the OPC conventions.
    Format(String),
    /// The VBA project is password protected / locked for viewing
    /// (`DPB` / `CMG` in the `PROJECT` stream). Nothing is read or written.
    Protected,
    /// The workbook is open in Excel (owner file `~$name` exists, or the
    /// file is share-locked). Nothing is written.
    Locked,
    /// Document code was supplied for a code name that does not exist in the
    /// workbook. Sheets are never created by this crate.
    UnknownCodeName(String),
    /// The file type or the requested operation is outside the supported
    /// scope (`.xls`, new user forms, ...).
    UnsupportedFormat(String),
    /// The file that was just written did not read back as expected.
    Verify(String),
    /// Text cannot be represented in the project code page, or the code page
    /// itself is not supported.
    Encoding(String),
    /// The request itself is inconsistent (bad module name, removal of a
    /// document module, ...).
    InvalidRequest(String),
    /// The generated code for a document module defines a procedure that
    /// the hand-written part of that module defines as well. The VBE would
    /// refuse the module with "Ambiguous name detected" when the workbook
    /// is opened. Nothing is written.
    /// A change to the sheets of the workbook that cannot be made (see
    /// [`SheetError`](crate::SheetError)). Nothing is written.
    Sheet(crate::SheetError),
    /// (No longer reported: a document module is written as a whole.)
    DuplicateProcedure {
        /// Code name of the document module.
        module: String,
        /// Name of the procedure, as written in the hand-written part.
        procedure: String,
    },
}

impl fmt::Display for OvbaError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        use ras_i18n::{tr, trf};
        let text = match self {
            OvbaError::Io(e) => trf!("ファイルの読み書きに失敗しました: {e}", "Reading or writing a file failed: {e}"),
            OvbaError::Zip(e) => trf!("ブックのファイルを読み取れません: {e}", "Cannot read the workbook file: {e}"),
            OvbaError::Cfb(e) => trf!("ブックの VBA プロジェクトを読み取れません: {e}", "Cannot read the VBA project of the workbook: {e}"),
            OvbaError::Format(m) => trf!("ブックの VBA プロジェクトの内容が正しくありません: {m}", "The VBA project of the workbook is malformed: {m}"),
            OvbaError::Protected => tr!(
                "VBA プロジェクトがパスワードで保護されているため、読み書きできません",
                "The VBA project is protected with a password, so it cannot be read or written"
            )
            .to_string(),
            OvbaError::Locked => tr!(
                "ブックが Excel で開かれているか、ほかのプログラムが使っています",
                "The workbook is open in Excel or used by another program"
            )
            .to_string(),
            OvbaError::UnknownCodeName(n) => trf!(
                "ブックに `{n}` というコード名のシート（またはブック）がありません",
                "The workbook has no sheet (or workbook) with the code name `{n}`"
            ),
            OvbaError::UnsupportedFormat(m) => trf!("対応していない形式です: {m}", "Unsupported format: {m}"),
            OvbaError::Verify(m) => trf!("書き込んだ内容を確かめたところ、正しく書き込めていませんでした: {m}", "Checking what was written showed it was not written correctly: {m}"),
            OvbaError::Encoding(m) => trf!("文字コードを変換できません: {m}", "Cannot convert the character encoding: {m}"),
            OvbaError::InvalidRequest(m) => trf!("指定が正しくありません: {m}", "Invalid request: {m}"),
            OvbaError::Sheet(e) => e.message(),
            OvbaError::DuplicateProcedure { module, procedure } => trf!(
                "ドキュメントモジュール `{module}` には手書きの `{procedure}` があり、RAS が生成するプロシージャと名前が重なります",
                "The document module `{module}` has a hand-written `{procedure}` whose name clashes with a procedure RAS generates"
            ),
        };
        f.write_str(&text)
    }
}

impl std::error::Error for OvbaError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            OvbaError::Io(e) | OvbaError::Cfb(e) => Some(e),
            OvbaError::Zip(e) => Some(e),
            _ => None,
        }
    }
}

impl From<std::io::Error> for OvbaError {
    fn from(e: std::io::Error) -> Self {
        OvbaError::Io(e)
    }
}

/// The errors of the VBA project itself ([`umya_spreadsheet::vba`]), with the
/// same messages.
impl From<VbaError> for OvbaError {
    fn from(e: VbaError) -> Self {
        match e {
            VbaError::Cfb(e) => OvbaError::Cfb(e),
            VbaError::Format(m) => OvbaError::Format(m),
            VbaError::MissingModuleStream { module, stream } => OvbaError::Format(format!(
                "module `{module}` has no stream `{stream}` in the VBA storage"
            )),
            VbaError::Protected => OvbaError::Protected,
            VbaError::UnknownCodeName(n) => OvbaError::UnknownCodeName(n),
            VbaError::UnsupportedFormat(m) => OvbaError::UnsupportedFormat(m),
            VbaError::Verify(m) => OvbaError::Verify(m),
            VbaError::Encoding(m) => OvbaError::Encoding(m),
            VbaError::InvalidRequest(m) => OvbaError::InvalidRequest(m),
            other => OvbaError::Format(other.to_string()),
        }
    }
}

impl From<zip::result::ZipError> for OvbaError {
    fn from(e: zip::result::ZipError) -> Self {
        match e {
            zip::result::ZipError::Io(io) => OvbaError::Io(io),
            other => OvbaError::Zip(other),
        }
    }
}
