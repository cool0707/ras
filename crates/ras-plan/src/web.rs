//! What `ras pack --web` embeds in a workbook for RAS on web (spec §14.9.7): the files of the
//! project that are built into the workbook (not its tests), `ras.toml` without what only the
//! developer's machine has, and a `manifest.json` that records the VBA the same pack wrote, by
//! the hashes of its modules. [`freshness`] compares that record with the VBA of a workbook.
//!
//! The files are given by the driver (the CLI reads them from the project's folder, the
//! playground has them in memory); this module decides what of them goes in.

use std::collections::BTreeMap;

use ras_compiler::emit::{has_drifted, recorded_hash};
use ras_compiler::project::Project;
use ras_i18n::trf;
use serde_json::{json, Value as Json};

/// The file of the archive that describes it.
pub const MANIFEST: &str = "manifest.json";

/// The tables of `ras.toml` that the embedded copy keeps: what the compiler reads to build the
/// program. The rest (`[pack]`, `[sync]`, `[test]`, `[[shared]]`, `project.workbook`) is about
/// the developer's machine.
const KEPT_TABLES: [&str; 7] = [
    "project", "target", "build", "doevents", "doEvents", "lint", "init",
];

/// `ras.toml` as the embedding holds it.
pub fn web_toml(text: &str) -> Result<String, String> {
    let mut table: toml::Table = text.parse().map_err(|e| format!("ras.toml: {e}"))?;
    table.retain(|k, _| KEPT_TABLES.contains(&k));
    if let Some(toml::Value::Table(project)) = table.get_mut("project") {
        project.remove("workbook");
    }
    toml::to_string(&table).map_err(|e| format!("ras.toml: {e}"))
}

/// The path in the project of a source of `project`: where it is, or for a file of a shared
/// folder (`[[shared]]`), where it is taken in (`src/<key>.ras`).
fn source_path(rel: &str, key: &str) -> String {
    let inside = ["src/", "objects/", "forms/", "types/"]
        .iter()
        .any(|d| rel.starts_with(d));
    if inside {
        rel.to_string()
    } else {
        format!("src/{key}.ras")
    }
}

/// The files to embed: `ras.toml` (as [`web_toml`] makes it), the sources of `project` that
/// are not tests, and `others` (the designs of the forms and their pictures: paths in `forms/`),
/// sorted by path.
pub fn web_files(
    project: &Project,
    toml_text: &str,
    others: Vec<(String, Vec<u8>)>,
) -> Result<Vec<(String, Vec<u8>)>, String> {
    let mut files: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    for s in &project.without_tests().sources {
        files.insert(source_path(&s.rel_path, &s.key), s.text.as_bytes().to_vec());
    }
    for (path, data) in others {
        let path = path.replace('\\', "/");
        if path.starts_with("forms/") && !path.ends_with(".ras") {
            files.insert(path, data);
        }
    }
    let mut out = vec![("ras.toml".to_string(), web_toml(toml_text)?.into_bytes())];
    out.extend(files);
    Ok(out)
}

/// The hashes of the generated code of `modules` (name, code as written into the workbook),
/// by name: what [`freshness`] compares the workbook's VBA with. Code without a hash line
/// (hand-written) is left out.
pub fn module_hashes<'a>(
    modules: impl IntoIterator<Item = (&'a str, &'a str)>,
) -> BTreeMap<String, String> {
    modules
        .into_iter()
        .filter_map(|(name, code)| {
            recorded_hash(code).map(|h| (name.to_string(), format!("{h:08X}")))
        })
        .collect()
}

/// The archive to embed: `files` (of [`web_files`]) and the manifest.
pub fn web_archive(
    files: &[(String, Vec<u8>)],
    project_name: &str,
    codepage: u16,
    modules: &BTreeMap<String, String>,
    ras_version: &str,
) -> Result<Vec<u8>, String> {
    let manifest = json!({
        "format": ras_ovba::WEB_FORMAT,
        "ras": ras_version,
        "project": project_name,
        "codepage": codepage,
        "modules": modules,
        "files": files.iter().map(|(p, _)| p).collect::<Vec<_>>(),
    });
    let mut all = files.to_vec();
    all.push((
        MANIFEST.to_string(),
        serde_json::to_vec_pretty(&manifest).unwrap_or_default(),
    ));
    ras_ovba::web_archive(&all).map_err(|e| e.to_string())
}

/// The embedded project of a workbook, as RAS on web and `ras unpack --web` read it.
#[derive(Debug, Clone)]
pub struct Embedded {
    /// The files, the manifest left out.
    pub files: Vec<(String, Vec<u8>)>,
    /// The manifest (`{}` when the archive has none).
    pub manifest: Json,
    /// The version of `ras` that wrote it.
    pub ras: String,
    /// The SHA-256 of the archive (hex): what RAS on web remembers a trusted workbook by.
    pub sha256: String,
}

/// The project embedded in the workbook `bytes`: `None` when it has none. A damaged one is an
/// error.
pub fn read_embedded(bytes: &[u8]) -> Result<Option<Embedded>, String> {
    let Some(embed) = ras_ovba::read_web(bytes).map_err(|e| e.to_string())? else {
        return Ok(None);
    };
    if !embed.intact {
        return Err(trf!(
            "ブックに埋め込まれたソースが壊れています（ハッシュが一致しません）",
            "The sources embedded in the workbook are damaged (the hash does not match)"
        ));
    }
    if embed.format > ras_ovba::WEB_FORMAT {
        return Err(trf!(
            "ブックに埋め込まれたソースは、新しい形式（{}）です。新しい RAS を使ってください（RAS {} が書き込みました）",
            "The sources embedded in the workbook are in a newer form ({}). Use a newer RAS (RAS {} wrote them)",
            embed.format,
            embed.ras
        ));
    }
    let sha256 = ras_ovba::web_hash(&embed.archive);
    let mut files = ras_ovba::read_web_archive(&embed.archive).map_err(|e| e.to_string())?;
    let manifest = match files.iter().position(|(p, _)| p == MANIFEST) {
        Some(i) => serde_json::from_slice(&files.remove(i).1).unwrap_or_else(|_| json!({})),
        None => json!({}),
    };
    Ok(Some(Embedded {
        files,
        manifest,
        ras: embed.ras,
        sha256,
    }))
}

/// How the VBA of a workbook stands to the embedded sources (spec §14.9.7): the modules whose
/// VBA another build wrote (`stale`), whose VBA was edited after it was written (`edited`), that
/// the manifest has and the workbook does not (`missing`), and the hand-written modules with
/// code (`handwritten`), which RAS on web cannot run.
pub fn freshness(manifest: &Json, book: &ras_ovba::UnpackedBook) -> Json {
    let recorded: BTreeMap<String, String> = manifest["modules"]
        .as_object()
        .map(|m| {
            m.iter()
                .map(|(k, v)| (k.to_lowercase(), v.as_str().unwrap_or_default().to_string()))
                .collect()
        })
        .unwrap_or_default();
    let mut stale = Vec::new();
    let mut edited = Vec::new();
    let mut handwritten = Vec::new();
    let mut seen = Vec::new();
    for m in book.project.iter().flat_map(|p| &p.modules) {
        let key = m.name.to_lowercase();
        let hash = recorded_hash(&m.source).map(|h| format!("{h:08X}"));
        match (recorded.get(&key), hash) {
            (Some(want), Some(have)) => {
                seen.push(key);
                if !want.eq_ignore_ascii_case(&have) {
                    stale.push(m.name.clone());
                } else if has_drifted(&m.source) == Some(true) {
                    edited.push(m.name.clone());
                }
            }
            (Some(_), None) => {
                seen.push(key);
                stale.push(m.name.clone());
            }
            (None, Some(_)) => stale.push(m.name.clone()),
            // (The code of a form has no hash: forms RAS writes are not hand-written.)
            (None, None) if is_generated_form(manifest, &m.name) => {}
            (None, None) => {
                if crate::has_code(&m.source) {
                    handwritten.push(m.name.clone());
                }
            }
        }
    }
    let missing: Vec<&String> = manifest["modules"]
        .as_object()
        .into_iter()
        .flat_map(|m| m.keys())
        .filter(|k| !seen.contains(&k.to_lowercase()))
        .collect();
    let fresh = stale.is_empty() && edited.is_empty() && missing.is_empty();
    json!({
        "fresh": fresh,
        "stale": stale,
        "edited": edited,
        "missing": missing,
        "handwritten": handwritten,
    })
}

/// Whether `name` is a form RAS writes from the embedded sources: one of `forms/` (its design
/// `forms/<name>.form.json` is in the manifest's `files`), or the bundled form of the dialogs.
fn is_generated_form(manifest: &Json, name: &str) -> bool {
    if name.eq_ignore_ascii_case(ras_compiler::DIALOG_FORM) {
        return true;
    }
    let design = format!("forms/{name}.form.json").to_lowercase();
    manifest["files"]
        .as_array()
        .into_iter()
        .flatten()
        .filter_map(|f| f.as_str())
        .any(|f| f.to_lowercase() == design)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_toml_keeps_what_the_compiler_reads() {
        let text = "[project]\nname = \"P\"\nworkbook = \"C:/work/P.xlsm\"\n\n[target]\ncodepage = 1252\n\n[pack]\nweb = true\n\n[[shared]]\npath = \"../common\"\n\n[test]\ntimeout-ms = 5\n";
        let out = web_toml(text).unwrap();
        assert!(out.contains("name = \"P\""), "{out}");
        assert!(out.contains("codepage = 1252"), "{out}");
        assert!(!out.contains("workbook"), "{out}");
        assert!(!out.contains("shared"), "{out}");
        assert!(!out.contains("pack"), "{out}");
        assert!(!out.contains("timeout"), "{out}");
        ras_compiler::Config::from_toml(&out).unwrap();
    }

    #[test]
    fn the_files_leave_out_the_tests_and_take_in_the_shared_ones() {
        let config = ras_compiler::Config::from_toml("[project]\nname = \"P\"\n").unwrap();
        let mut project = Project::new(config);
        project.add_file(
            "src/main.ras",
            "src/main.ras".into(),
            "export function f() {}\n",
        );
        project.add_file(
            "test/main.test.ras",
            "test/main.test.ras".into(),
            "test(\"x\", () => {});\n",
        );
        project.add_file(
            "test/helper.ras",
            "test/helper.ras".into(),
            "export function h() {}\n",
        );
        project.add_file("objects/Sheet1.ras", "objects/Sheet1.ras".into(), "\n");
        project.sources.push(ras_compiler::collect::SourceInput {
            path: "../common/str.ras".into(),
            rel_path: "../common/str.ras".into(),
            key: "lib/str".into(),
            kind: ras_compiler::model::ModuleKind::User,
            text: "export function s() {}\n".into(),
        });
        let files = web_files(
            &project,
            "[project]\nname = \"P\"\n",
            vec![
                ("forms/F.form.json".into(), b"{}".to_vec()),
                ("forms/F.ras".into(), b"ignored".to_vec()),
                ("vba/Legacy.bas".into(), b"x".to_vec()),
            ],
        )
        .unwrap();
        let paths: Vec<&str> = files.iter().map(|(p, _)| p.as_str()).collect();
        assert_eq!(
            paths,
            [
                "ras.toml",
                "forms/F.form.json",
                "objects/Sheet1.ras",
                "src/lib/str.ras",
                "src/main.ras"
            ]
        );
    }

    #[test]
    fn the_archive_reads_back_with_its_manifest() {
        let files = vec![
            (
                "ras.toml".to_string(),
                b"[project]\nname = \"P\"\n".to_vec(),
            ),
            (
                "src/main.ras".to_string(),
                b"export function f() {}\n".to_vec(),
            ),
        ];
        let modules = module_hashes([
            (
                "Main",
                "' RAS-GENERATED hash=0000ABCD\r\nSub F()\r\nEnd Sub\r\n",
            ),
            ("Legacy", "Sub G()\r\nEnd Sub\r\n"),
        ]);
        assert_eq!(modules.len(), 1);
        assert_eq!(modules["Main"], "0000ABCD");
        let archive = web_archive(&files, "P", 932, &modules, "0.3.0").unwrap();
        let book = ras_ovba::create_workbook(ras_ovba::BookKind::Xlsm, &["Sheet1"]);
        let (bytes, _) = ras_ovba::edit_web_bytes(
            &book,
            &ras_ovba::WebChange::Set {
                archive,
                ras: "0.3.0".into(),
            },
        )
        .unwrap();
        let e = read_embedded(&bytes).unwrap().unwrap();
        assert_eq!(e.files, files);
        assert_eq!(e.ras, "0.3.0");
        assert_eq!(e.manifest["modules"]["Main"], "0000ABCD");
        assert_eq!(e.manifest["project"], "P");
        assert!(read_embedded(&book).unwrap().is_none());
    }

    fn unpacked(modules: &[(&str, ras_ovba::ModuleKind, &str)]) -> ras_ovba::UnpackedBook {
        ras_ovba::UnpackedBook {
            project: Some(ras_ovba::VbaProjectInfo {
                modules: modules
                    .iter()
                    .map(|(n, k, s)| ras_ovba::VbaModule {
                        name: n.to_string(),
                        kind: *k,
                        source: s.to_string(),
                    })
                    .collect(),
                name: "P".into(),
                codepage: 932,
                is_protected: false,
                stomped_modules: Vec::new(),
            }),
            code_names: ras_ovba::CodeNames {
                workbook: "ThisWorkbook".into(),
                sheets: Vec::new(),
            },
            has_signature: false,
        }
    }

    #[test]
    fn the_vba_is_compared_with_the_manifest() {
        use ras_ovba::ModuleKind::*;
        let body = "Sub F()\r\nEnd Sub\r\n";
        let hash = ras_compiler::emit::drift_hash(body);
        let code = format!("' RAS-GENERATED hash={hash:08X}\r\n{body}");
        let manifest = json!({ "modules": module_hashes([("Main", code.as_str())]) });
        let f = freshness(&manifest, &unpacked(&[("Main", Standard, &code)]));
        assert_eq!(f["fresh"], true, "{f}");
        // Another build's VBA.
        let other = "' RAS-GENERATED hash=00000001\r\nSub G()\r\nEnd Sub\r\n";
        let f = freshness(&manifest, &unpacked(&[("Main", Standard, other)]));
        assert_eq!(f["stale"], json!(["Main"]), "{f}");
        // Edited in the VBE after it was written.
        let edited = format!("{code}Sub H()\r\nEnd Sub\r\n");
        let f = freshness(&manifest, &unpacked(&[("Main", Standard, &edited)]));
        assert_eq!(f["edited"], json!(["Main"]), "{f}");
        // Missing, and a hand-written module.
        let f = freshness(
            &manifest,
            &unpacked(&[("Legacy", Standard, "Sub X()\r\nEnd Sub\r\n")]),
        );
        assert_eq!(f["missing"], json!(["Main"]), "{f}");
        assert_eq!(f["handwritten"], json!(["Legacy"]), "{f}");
        assert_eq!(f["fresh"], false);
    }

    #[test]
    fn forms_ras_writes_are_not_hand_written() {
        use ras_ovba::ModuleKind::*;
        // (The code of a form has no hash line.)
        let form = "Private Sub UserForm_Click()
End Sub
";
        let manifest =
            json!({ "modules": {}, "files": ["forms/Entry.form.json", "forms/Entry.ras"] });
        let f = freshness(
            &manifest,
            &unpacked(&[
                ("Entry", Form, form),
                ("RAS_Dialog", Form, form),
                ("Other", Form, form),
            ]),
        );
        assert_eq!(f["handwritten"], json!(["Other"]), "{f}");
        assert_eq!(f["fresh"], true, "{f}");
    }
}
