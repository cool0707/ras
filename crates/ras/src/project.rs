//! `ras project rename`: the name of a project, its workbook file and its folder, together.

use std::path::{Path, PathBuf};
use std::process::ExitCode;

use ras_i18n::{tr, trf};

#[derive(clap::Subcommand)]
pub enum ProjectCommand {
    /// プロジェクトの名前を変える（ras.toml の project.name、プロジェクトのフォルダーの中のブックのファイル名と project.workbook、プロジェクトのフォルダーの名前）
    Rename {
        /// 新しい名前
        name: String,
        /// プロジェクトのフォルダーの名前は変えない
        #[arg(long)]
        keep_folder: bool,
        /// ブックのファイル名は変えない
        #[arg(long)]
        keep_workbook: bool,
        /// 何を変えるかを表示するだけで、変えない
        #[arg(long)]
        dry_run: bool,
    },
}

pub fn run(root: &Path, action: &ProjectCommand) -> Result<ExitCode, String> {
    match action {
        ProjectCommand::Rename {
            name,
            keep_folder,
            keep_workbook,
            dry_run,
        } => rename(root, name, !keep_folder, !keep_workbook, *dry_run),
    }
}

/// What a name of a file or a folder cannot have (on Windows, where the projects go).
fn name_error(name: &str) -> Option<String> {
    let bad = ['/', '\\', ':', '*', '?', '"', '<', '>', '|'];
    if name.trim().is_empty() || name == "." || name == ".." {
        return Some(tr!("名前を指定してください", "Give a name").into());
    }
    if name.chars().any(|c| bad.contains(&c) || c.is_control())
        || name.ends_with(['.', ' '])
        || name != name.trim_start()
    {
        return Some(trf!(
            "`{name}` はファイル・フォルダーの名前に使えません（\\ / : * ? \" < > | と、末尾の . と空白は使えません）",
            "`{name}` cannot be the name of a file or a folder (\\ / : * ? \" < > | and a . or a space at the end cannot be used)"
        ));
    }
    None
}

/// `project.name` for a name: what `ras init` keeps of a folder's name (letters, digits, `_`).
fn project_name(name: &str) -> String {
    let kept: String = name
        .chars()
        .filter(|c| c.is_alphanumeric() || *c == '_')
        .collect();
    if kept.is_empty() {
        "RASProject".into()
    } else {
        kept
    }
}

/// The text of `ras.toml` with `key` of `[section]` set to the string `value`, comments and the
/// rest kept. The key is added at the end of the section when it is not there.
pub fn set_toml_string(text: &str, section: &str, key: &str, value: &str) -> String {
    let quoted = toml_string(value);
    let mut out: Vec<String> = Vec::new();
    let mut in_section = false;
    let mut seen_section = false;
    let mut done = false;
    let mut insert_at = None;
    for line in text.lines() {
        let trimmed = line.trim();
        if trimmed.starts_with('[') {
            if in_section && !done {
                insert_at = Some(out.len());
            }
            in_section = trimmed
                .trim_start_matches('[')
                .split(']')
                .next()
                .is_some_and(|s| s.trim() == section)
                && !trimmed.starts_with("[[");
            seen_section |= in_section;
        } else if in_section && !done {
            if let Some((k, rest)) = line.split_once('=') {
                if k.trim() == key {
                    let indent = &line[..line.len() - line.trim_start().len()];
                    let comment = trailing_comment(rest);
                    out.push(format!("{indent}{key} = {quoted}{comment}"));
                    done = true;
                    continue;
                }
            }
        }
        out.push(line.to_string());
    }
    if !done {
        if in_section {
            insert_at = Some(out.len());
        }
        match insert_at {
            Some(mut at) => {
                // After the section's last setting, before the blank lines that end it.
                while at > 0 && out[at - 1].trim().is_empty() {
                    at -= 1;
                }
                out.insert(at, format!("{key} = {quoted}"));
            }
            None if !seen_section => {
                out.insert(0, format!("[{section}]\n{key} = {quoted}\n"));
            }
            None => {}
        }
    }
    let mut s = out.join("\n");
    if text.ends_with('\n') {
        s.push('\n');
    }
    s
}

/// ` # comment` after the value of `key = value # comment`, with the spaces before it.
fn trailing_comment(rest: &str) -> &str {
    let mut in_str: Option<char> = None;
    let mut escaped = false;
    for (i, c) in rest.char_indices() {
        match in_str {
            Some(q) => {
                if escaped {
                    escaped = false;
                } else if c == '\\' && q == '"' {
                    escaped = true;
                } else if c == q {
                    in_str = None;
                }
            }
            None if c == '"' || c == '\'' => in_str = Some(c),
            None if c == '#' => {
                let start = rest[..i].trim_end().len();
                return &rest[start..];
            }
            None => {}
        }
    }
    ""
}

fn toml_string(s: &str) -> String {
    let mut out = String::from("\"");
    for c in s.chars() {
        match c {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            c => out.push(c),
        }
    }
    out.push('"');
    out
}

fn rename(
    root: &Path,
    name: &str,
    folder: bool,
    workbook: bool,
    dry_run: bool,
) -> Result<ExitCode, String> {
    if let Some(e) = name_error(name) {
        return Err(e);
    }
    let root = root.canonicalize().unwrap_or_else(|_| root.to_path_buf());
    let toml_path = root.join("ras.toml");
    let text =
        std::fs::read_to_string(&toml_path).map_err(|e| format!("{}: {e}", toml_path.display()))?;
    let config = ras_compiler::Config::from_toml(&text)
        .map_err(|e| format!("{}: {e}", toml_path.display()))?;
    let mut changes: Vec<String> = Vec::new();
    let mut new_text = text.clone();

    let new_project_name = project_name(name);
    if config.project.name != new_project_name {
        new_text = set_toml_string(&new_text, "project", "name", &new_project_name);
        changes.push(trf!(
            "ras.toml の project.name: {} → {new_project_name}",
            "project.name in ras.toml: {} → {new_project_name}",
            config.project.name
        ));
    }

    // The workbook: renamed when it is in the project's folder.
    let mut book_move: Option<(PathBuf, PathBuf)> = None;
    let mut old_book_name = None;
    if let (true, Some(written)) = (workbook, config.project.workbook.as_deref()) {
        let path = Path::new(written);
        let full = if path.is_absolute() {
            path.to_path_buf()
        } else {
            root.join(path)
        };
        let inside = full
            .canonicalize()
            .ok()
            .is_some_and(|p| p.starts_with(&root));
        let ext = full
            .extension()
            .map(|e| e.to_string_lossy().to_string())
            .unwrap_or_else(|| "xlsm".into());
        let file_name = format!("{name}.{ext}");
        if !full.is_file() {
            changes.push(trf!(
                "ブック {} がありません（ファイル名は変えません）",
                "The workbook {} is not there (its file name is not changed)",
                written
            ));
        } else if !inside {
            changes.push(trf!(
                "ブック {} はプロジェクトのフォルダーの外にあるので、ファイル名は変えません",
                "The workbook {} is outside the project's folder: its file name is not changed",
                written
            ));
        } else if full
            .file_name()
            .is_some_and(|n| n.to_string_lossy() != file_name)
        {
            if crate::is_open_in_excel(&full) {
                return Err(trf!(
                    "{} は Excel で開いています。閉じてから実行してください（--keep-workbook でブックの名前を変えずに実行できます）",
                    "{} is open in Excel. Close it and try again (--keep-workbook renames the rest without the workbook)",
                    full.display()
                ));
            }
            let to = full.with_file_name(&file_name);
            if to.exists() && !same_file_ignoring_case(&full, &to) {
                return Err(trf!("{} は既にあります", "{} already exists", to.display()));
            }
            let new_written = match written.rsplit_once(['/', '\\']) {
                Some((dir, _)) => format!("{dir}/{file_name}"),
                None => file_name.clone(),
            };
            new_text = set_toml_string(&new_text, "project", "workbook", &new_written);
            changes.push(trf!(
                "ブック: {written} → {new_written}",
                "Workbook: {written} → {new_written}"
            ));
            old_book_name = full.file_name().map(|n| n.to_string_lossy().to_string());
            book_move = Some((full, to));
        }
    }

    // The folder.
    let mut folder_move: Option<(PathBuf, PathBuf)> = None;
    if folder
        && root
            .file_name()
            .is_some_and(|n| n.to_string_lossy() != name)
    {
        let parent = root.parent().ok_or_else(|| {
            tr!(
                "プロジェクトのフォルダーの名前は変えられません",
                "The project's folder cannot be renamed"
            )
            .to_string()
        })?;
        let to = parent.join(name);
        if to.exists() && !same_file_ignoring_case(&root, &to) {
            return Err(trf!(
                "{} は既にあります（--keep-folder でフォルダーの名前を変えずに実行できます）",
                "{} already exists (--keep-folder renames the rest without the folder)",
                to.display()
            ));
        }
        changes.push(trf!(
            "フォルダー: {} → {}",
            "Folder: {} → {}",
            root.display(),
            to.display()
        ));
        folder_move = Some((root.clone(), to));
    }

    if changes.is_empty() {
        println!(
            "{}",
            trf!("名前は既に {name} です", "The name is {name} already")
        );
        return Ok(ExitCode::SUCCESS);
    }
    for c in &changes {
        println!("  {c}");
    }
    if dry_run {
        println!(
            "{}",
            tr!(
                "（--dry-run: 何も変えていません）",
                "(--dry-run: nothing was changed)"
            )
        );
        return Ok(ExitCode::SUCCESS);
    }

    if let Some((from, to)) = &book_move {
        std::fs::rename(from, to).map_err(|e| format!("{}: {e}", from.display()))?;
    }
    if new_text != text {
        if let Err(e) = std::fs::write(&toml_path, &new_text) {
            // Put the workbook back: ras.toml still names it.
            if let Some((from, to)) = &book_move {
                let _ = std::fs::rename(to, from);
            }
            return Err(format!("{}: {e}", toml_path.display()));
        }
    }
    if let Some((from, to)) = &folder_move {
        // A process cannot rename the folder it is in on Windows.
        if let Some(parent) = from.parent() {
            let _ = std::env::set_current_dir(parent);
        }
        if let Err(e) = std::fs::rename(from, to) {
            return Err(trf!(
                "フォルダーの名前を変えられませんでした（{e}）。エディタなどがフォルダーを開いていれば閉じてから、--keep-folder を付けずにもう一度実行してください。ras.toml とブックは変えました",
                "The folder could not be renamed ({e}). Close the editors and the like that have it open and run this again without --keep-folder. ras.toml and the workbook were changed"
            ));
        }
    }
    let at = folder_move
        .as_ref()
        .map(|(_, to)| to.clone())
        .unwrap_or(root);
    println!(
        "{}",
        trf!(
            "プロジェクトの名前を {name} にしました",
            "Renamed the project to {name}"
        )
    );
    if let Some(old) = old_book_name {
        warn_book_name_in_sources(&at, &old);
    }
    Ok(ExitCode::SUCCESS)
}

fn same_file_ignoring_case(a: &Path, b: &Path) -> bool {
    let norm = |p: &Path| p.to_string_lossy().to_lowercase();
    norm(a) == norm(b)
}

/// The places in the sources that name the workbook by its old file name (`Workbooks("Old.xlsm")`):
/// they are not changed, and are told.
fn warn_book_name_in_sources(root: &Path, old: &str) {
    let mut hits = Vec::new();
    let mut files = Vec::new();
    for dir in ["src", "objects", "forms", "test"] {
        walk(&root.join(dir), &mut files);
    }
    files.sort();
    let lower = old.to_lowercase();
    for file in files {
        let Ok(text) = std::fs::read_to_string(&file) else {
            continue;
        };
        for (i, line) in text.lines().enumerate() {
            if line.to_lowercase().contains(&lower) {
                let rel = file
                    .strip_prefix(root)
                    .unwrap_or(&file)
                    .to_string_lossy()
                    .replace('\\', "/");
                hits.push(format!("  {rel}:{}: {}", i + 1, line.trim()));
            }
        }
    }
    if !hits.is_empty() {
        eprintln!(
            "{}",
            trf!(
                "警告: 次の箇所が元のブックの名前（{old}）を書いています。必要なら直してください:",
                "warning: these places name the workbook by its old name ({old}). Change them if needed:"
            )
        );
        for h in hits {
            eprintln!("{h}");
        }
    }
}

fn walk(dir: &Path, out: &mut Vec<PathBuf>) {
    let Ok(entries) = std::fs::read_dir(dir) else {
        return;
    };
    for e in entries.flatten() {
        let p = e.path();
        if p.is_dir() {
            walk(&p, out);
        } else if p.extension().is_some_and(|x| x == "ras") {
            out.push(p);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_setting_is_changed_in_place_with_its_comment() {
        let text = "[project]\nname = \"Old\"   # 名前\nworkbook = \"books/Old.xlsm\"\n\n[build]\nname = \"x\"\n";
        let s = set_toml_string(text, "project", "name", "新しい");
        assert_eq!(s, "[project]\nname = \"新しい\"   # 名前\nworkbook = \"books/Old.xlsm\"\n\n[build]\nname = \"x\"\n");
        // Added at the end of the section when it is not there.
        let s = set_toml_string(
            "[project]\nname = \"A\"\n\n[build]\n",
            "project",
            "workbook",
            "A.xlsm",
        );
        assert_eq!(
            s,
            "[project]\nname = \"A\"\nworkbook = \"A.xlsm\"\n\n[build]\n"
        );
        let s = set_toml_string("[build]\nerl = true\n", "project", "name", "A");
        assert_eq!(s, "[project]\nname = \"A\"\n\n[build]\nerl = true\n");
        assert_eq!(trailing_comment(" \"a # b\" # c"), " # c");
    }

    #[test]
    fn names_of_files_and_projects() {
        assert!(name_error("売上集計 2026").is_none());
        assert!(
            name_error("a/b").is_some() && name_error("a.").is_some() && name_error("").is_some()
        );
        assert_eq!(project_name("売上集計 2026-v2"), "売上集計2026v2");
    }
}
