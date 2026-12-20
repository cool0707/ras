//! The compiler and the stand-in for Excel as WebAssembly: what the playground (`web/`) runs in
//! the browser, without the `ras` program, Node or Excel.
//!
//! - [`compile`]: `ras check` / `ras build` / `ras build --target js` of a project held in memory.
//! - [`Analysis`]: the completion, hovers and parameter information of the editor (what the
//!   language server answers, spec §16.2).
//! - [`format`]: `ras fmt` of one file; [`explain`]: `ras explain <code>`; [`encode_vba`]: the
//!   bytes of a `.bas` / `.cls` as `ras build` writes them.
//! - [`Book`]: the workbook of the stand-in for Excel, as the `ras_book` addon gives it to Node
//!   (`crates/ras-book`); its methods are those of `ras_workbook::js`.
//! - [`pack_book`]: `ras pack` into the bytes of a workbook (with the user forms of `forms/`);
//!   [`new_form_spec`]: the design of a new form (`ras form new`); [`sheet_controls`]: the
//!   ActiveX controls of the sheets of a workbook, for the compiler.
//! - [`diff_text`], [`view_page`]: what `ras run` prints of the cells a program changed, and the
//!   page of `ras book view`; [`edit_book`]: `ras book edit`, for the edits made on that page.
//!
//! Everything crosses as JSON text, numbers and bytes, so that the JavaScript side needs nothing
//! but what `wasm-bindgen` generates.

use std::path::{Path, PathBuf};

use ras_compiler::vba::VModuleKind;
use ras_compiler::{BuildOptions, Config, FileKind, Project, Severity};
use ras_i18n::{tr, trf};
use ras_workbook::patch::Kept;
use ras_workbook::patch::live::{Editing, Live, Undo};
use ras_workbook::{book, diff, js, view};
use serde_json::{Value as Json, json};
use wasm_bindgen::prelude::*;

mod kept;
use kept::{Drawn, drawn_key};

// (Faster than Rust's own allocator on wasm32, dlmalloc: a large workbook makes millions of
// small allocations as it is read and drawn.)
#[cfg(all(target_family = "wasm", not(target_feature = "atomics")))]
#[global_allocator]
static ALLOC: talc::wasm::WasmDynamicTalc = talc::wasm::new_wasm_dynamic_allocator();

/// Sets the language of the messages (diagnostics, hovers, errors) from a locale tag such as the
/// browser's `navigator.language`: Japanese for `ja…`, English otherwise. Returns `"ja"` / `"en"`.
#[wasm_bindgen]
pub fn set_language(tag: &str) -> String {
    // (What is drawn is in the language.)
    DRAWN.with(|d| *d.borrow_mut() = None);
    let lang = ras_i18n::Lang::from_tag(tag);
    ras_i18n::set_lang(lang);
    lang.tag().to_string()
}

/// The directory the debug build is written to, relative to the project (as `ras run` does).
const DEBUG_DIR: &str = "build/debug";

fn severity(s: Severity) -> &'static str {
    match s {
        Severity::Error => "error",
        Severity::Warning => "warning",
        Severity::Info => "info",
        Severity::Hint => "hint",
    }
}

/// Compiles a project held in memory. `input` is JSON:
///
/// ```json
/// { "files": [{ "path": "src/main.ras", "text": "..." }],
///   "toml": "[project]\nname = \"Playground\"",
///   "sheets": ["Sheet1"],
///   "sheetControls": [{ "name": "Sheet1", "controls": [{ "name": "CommandButton1", "type": "CommandButton" }] }],
///   "release": false,
///   "js": true }
/// ```
///
/// Paths are those of the project: `src/`, `types/` (`.d.ras`), `objects/` (the sheets and
/// `ThisWorkbook`), `forms/` (`<Name>.form.json` and its code-behind `<Name>.ras`) and `test/`.
/// `sheets` are the code names of the sheets of the workbook, `sheetControls` the ActiveX
/// controls on them (as [`sheet_controls`] reads them; without it they are unknown).
///
/// Returns JSON: `{ diagnostics: [{ path, line, col, endLine, endCol, severity, code, message }],
/// vba: [{ name, fileName, text, file }], js: [{ path, text }] | null, entries, runTargets, macros, tests, error }`,
/// lines and columns from 0 (columns in UTF-16 code units). `js` is the debug build, laid out as
/// `build/debug` (the paths are relative to it).
#[wasm_bindgen]
pub fn compile(input: &str) -> String {
    compile_json(input).to_string()
}

/// The project of an input of [`compile`], with its tests.
struct Input {
    json: Json,
    project: Project,
    /// The designs of the forms (`forms/<Name>.form.json`).
    forms: Vec<ras_form::workspace::LoadedForm>,
}

fn read_input(input: &str) -> Result<Input, String> {
    let input: Json = serde_json::from_str(input)
        .map_err(|e| trf!("入力を読み取れません: {e}", "Cannot read the input: {e}"))?;
    let config = Config::from_toml(input["toml"].as_str().unwrap_or_default())
        .map_err(|e| format!("ras.toml: {e}"))?;
    let mut project = Project::new(config);
    let context = &mut project.context;
    if let Some(sheets) = input["sheets"].as_array() {
        context.sheet_code_names = sheets
            .iter()
            .filter_map(|s| s.as_str().map(str::to_string))
            .collect();
    }
    if let Some(sheets) = input["sheetControls"].as_array() {
        context.sheet_controls = sheets
            .iter()
            .map(|s| ras_compiler::FormDecl {
                name: s["name"].as_str().unwrap_or_default().to_string(),
                controls: s["controls"]
                    .as_array()
                    .into_iter()
                    .flatten()
                    .map(|c| ras_compiler::FormControl {
                        name: c["name"].as_str().unwrap_or_default().to_string(),
                        control_type: c["type"].as_str().unwrap_or_default().to_string(),
                    })
                    .collect(),
                resizable: false,
            })
            .filter(|s| !s.controls.is_empty())
            .collect();
        context.sheet_controls_known = true;
    }
    let mut forms = Vec::new();
    for f in input["files"].as_array().into_iter().flatten() {
        let (Some(path), Some(text)) = (f["path"].as_str(), f["text"].as_str()) else {
            continue;
        };
        if let Some(FileKind::FormDesign { .. }) = project.add_file(path, PathBuf::from(path), text)
        {
            let file_name = &path["forms/".len()..];
            forms.push(ras_form::workspace::loaded(
                Path::new("forms"),
                file_name,
                text.to_string(),
            ));
        }
    }
    Ok(Input {
        json: input,
        project,
        forms,
    })
}

fn compile_json(input: &str) -> Json {
    let Input {
        json: input,
        project,
        forms,
    } = match read_input(input) {
        Ok(i) => i,
        Err(e) => return json!({ "error": e }),
    };
    let opts = BuildOptions {
        release: input["release"].as_bool().unwrap_or(false),
        ..BuildOptions::default()
    };
    // The VBA is built without the tests (`ras build`); they are checked and run (`ras check`,
    // `ras test`) with the rest.
    let has_tests = project.has_tests();
    let analysis = project.analyze_for_editor();
    let out = analysis.build(&opts);
    let prog = analysis.prog;
    let js = (input["js"].as_bool().unwrap_or(false)
        && !prog.diagnostics.iter().any(|d| d.is_error()))
    .then(|| ras_compiler::build_js(&prog, "../../"));
    let mut diags: Vec<&ras_compiler::Diagnostic> = prog
        .diagnostics
        .iter()
        .chain(&out.diagnostics)
        .chain(js.iter().flat_map(|j| &j.diagnostics))
        .filter(|d| prog.shows(d))
        .collect();
    let at = |d: &ras_compiler::Diagnostic| {
        d.module
            .map(|m| (prog.modules[m].rel_path.clone(), u32::from(d.span.start())))
    };
    diags.sort_by_key(|d| (at(d), d.severity));
    diags.dedup_by(|a, b| a.code == b.code && a.message == b.message && at(a) == at(b));
    let codepage = prog.config.target.codepage;
    let mut diagnostics: Vec<Json> = diags
        .iter()
        .map(|d| {
            let Some(m) = d.module else {
                return json!({ "path": null, "line": 0, "col": 0, "endLine": 0, "endCol": 0,
                    "severity": severity(d.severity), "code": d.code, "message": d.message });
            };
            let md = &prog.modules[m];
            let (line, col) = md.line_col_utf16(u32::from(d.span.start()));
            let (end_line, end_col) = md.line_col_utf16(u32::from(d.span.end()));
            json!({ "path": md.rel_path, "line": line, "col": col, "endLine": end_line, "endCol": end_col,
                "severity": severity(d.severity), "code": d.code, "message": d.message })
        })
        .collect();
    // The forms' designs (`ras check` checks them with the code compiled for them).
    diagnostics.extend(
        build_forms(&forms, codepage, &out.files)
            .problems
            .iter()
            .map(form_problem),
    );
    let vba: Vec<Json> = out
        .files
        .iter()
        .map(|f| json!({ "name": f.name, "fileName": f.file_name, "text": f.code.replace("\r\n", "\n"), "file": f.full_text }))
        .collect();
    let js_files = js.as_ref().map(|j| {
        j.files
            .iter()
            .map(|f| json!({ "path": f.rel_path, "text": f.text }))
            .collect::<Vec<_>>()
    });
    // The functions the editor offers "テストを生成" for (spec §14.12.10).
    let test_targets: Vec<Json> = (0..prog.modules.len())
        .flat_map(|m| ras_compiler::testgen::targets(&prog, m))
        .filter_map(|f| {
            let d = &prog.fns[f];
            let md = &prog.modules[d.module];
            let decl = d.decl.as_ref()?;
            let (line, _) = md.line_col_utf16(u32::from(decl.span.start()));
            Some(json!({ "path": md.rel_path, "name": d.name, "line": line, "testPath": ras_compiler::testgen::test_path(md) }))
        })
        .collect();
    // The functions the editor offers "実行" / "デバッグ実行" for: the entry points of the run
    // (as the run / debug lenses of the language server, spec §14.10.10).
    let fns = &prog.fns;
    let run_targets: Vec<Json> = prog
        .modules
        .iter()
        .filter(|md| !md.is_test() && !md.is_form() && !md.rel_path.starts_with("<stdlib>/"))
        .flat_map(|md| md.fns.iter().map(move |&f| (md, &fns[f])))
        .filter(|(_, d)| d.is_debug_entry())
        .filter_map(|(md, d)| {
            let decl = d.decl.as_ref().filter(|x| x.body.is_some())?;
            let (line, _) = md.line_col_utf16(u32::from(decl.span.start()));
            let entry = format!("{}.{}", md.vba_name, d.name);
            Some(json!({ "path": md.rel_path, "name": entry, "line": line }))
        })
        .collect();
    // The tests of the test files, for the editor's buttons that run them (as `ras test --list`).
    let test_list: Vec<Json> = ras_compiler::testing::list(&prog)
        .iter()
        .map(|f| json!({ "path": f.file, "nodes": f.nodes.iter().map(test_node).collect::<Vec<_>>() }))
        .collect();
    json!({
        "diagnostics": diagnostics,
        "testTargets": test_targets,
        "runTargets": run_targets,
        "testList": test_list,
        "vba": vba,
        "js": js_files,
        "debugDir": DEBUG_DIR,
        "entries": js.as_ref().map(|j| j.entries.clone()).unwrap_or_default(),
        "macros": out.macros,
        "tests": has_tests,
        "codepage": codepage,
        "error": null,
    })
}

/// A `describe` or a `test` of a test file (`line` from 1; `each`: the name is a template).
fn test_node(n: &ras_compiler::testing::TestNode) -> Json {
    json!({
        "suite": n.suite,
        "name": n.name,
        "line": n.line,
        "each": n.template,
        "children": n.children.iter().map(test_node).collect::<Vec<_>>(),
    })
}

/// A project analysed for the editor (as the language server keeps one, spec §16.2): what the
/// completion, the hovers and the parameter information are answered from.
#[wasm_bindgen]
pub struct Analysis {
    prog: ras_compiler::Program,
}

#[wasm_bindgen]
impl Analysis {
    /// Analyses the project `input` (as for [`compile`]), with its tests.
    #[wasm_bindgen(constructor)]
    pub fn new(input: &str) -> Result<Analysis, JsError> {
        let Input { project, .. } = read_input(input).map_err(err)?;
        Ok(Analysis {
            prog: project.analyze(),
        })
    }

    /// What a new standard module `<stem>.ras` would be in the project. Returns JSON:
    /// `{ vbaName, error }` (`error` is null when it can be made).
    #[wasm_bindgen(js_name = newModuleName)]
    pub fn new_module_name(&self, stem: &str) -> String {
        let m = ras_compiler::new_module(&self.prog, stem);
        json!({ "vbaName": m.vba_name, "error": m.error }).to_string()
    }

    /// The completion at a position of the file `path` (line and column from 0, the column in
    /// UTF-16 code units). `named_only` offers only the names of the arguments of the call
    /// (after a `(` or a `,` was typed, spec §3.3).
    ///
    /// Returns JSON: `[{ label, kind, detail, doc, sort, insert, snippet, range, import }]`. `kind`
    /// is an LSP `CompletionItemKind`, `doc` Markdown, `sort` the group (smaller first), `insert`
    /// the text inserted instead of the label (with `snippet`: `$0` is where the cursor goes, and
    /// the list is opened again there), `range` (`{ line, col, endLine, endCol }`) what it
    /// replaces when that is not the word at the cursor, and `import`
    /// (`{ line, col, endLine, endCol, text }`) the edit that imports the name.
    pub fn completions(&self, path: &str, line: u32, col: u32, named_only: bool) -> String {
        let prog = &self.prog;
        let Some(m) = prog.modules.iter().position(|md| md.rel_path == path) else {
            return "[]".to_string();
        };
        let md = &prog.modules[m];
        let offset = md.offset_of(line, col);
        let list = if named_only {
            ras_compiler::query::named_arg_completions(prog, m, offset)
        } else {
            ras_compiler::query::completions(prog, m, offset)
        };
        let range = |span: ras_syntax::TextRange| {
            let (line, col) = md.line_col_utf16(u32::from(span.start()));
            let (end_line, end_col) = md.line_col_utf16(u32::from(span.end()));
            json!({ "line": line, "col": col, "endLine": end_line, "endCol": end_col })
        };
        let items: Vec<Json> = list
            .into_iter()
            .map(|c| {
                let mut v = json!({ "label": c.label, "kind": c.kind, "detail": c.detail,
                    "doc": c.doc, "sort": c.sort, "insert": c.insert });
                if c.snippet {
                    v["snippet"] = json!(true);
                }
                if let Some(span) = c.range {
                    v["range"] = range(span);
                }
                if let Some((span, text)) = c.import {
                    v["import"] = range(span);
                    v["import"]["text"] = json!(text);
                }
                v
            })
            .collect();
        Json::Array(items).to_string()
    }

    /// What the name at a position of the file `path` is (positions as for
    /// [`Analysis::completions`]).
    ///
    /// Returns JSON: `{ markdown, line, col, endLine, endCol }` (the description and the range
    /// of the name), or `null`.
    pub fn hover(&self, path: &str, line: u32, col: u32) -> String {
        let prog = &self.prog;
        let Some(m) = prog.modules.iter().position(|md| md.rel_path == path) else {
            return "null".to_string();
        };
        let md = &prog.modules[m];
        let Some(h) = ras_compiler::query::hover(prog, m, md.offset_of(line, col)) else {
            return "null".to_string();
        };
        let (start_line, start_col) = md.line_col_utf16(u32::from(h.span.start()));
        let (end_line, end_col) = md.line_col_utf16(u32::from(h.span.end()));
        json!({ "markdown": h.markdown, "line": start_line, "col": start_col,
            "endLine": end_line, "endCol": end_col })
        .to_string()
    }

    /// The parameters of the call whose arguments a position of the file `path` is in
    /// (positions as for [`Analysis::completions`]).
    ///
    /// Returns JSON: `{ signatures: [{ label, doc, params: [{ from, to, doc }], active }], active }`,
    /// or `null`. A signature's `params` are ranges of its label (UTF-16 code units) with the
    /// `@param` description, its `active` the parameter being written (or `null`); the outer
    /// `active` is the signature that fits the arguments. The descriptions are Markdown.
    #[wasm_bindgen(js_name = signatureHelp)]
    pub fn signature_help(&self, path: &str, line: u32, col: u32) -> String {
        let prog = &self.prog;
        let Some(m) = prog.modules.iter().position(|md| md.rel_path == path) else {
            return "null".to_string();
        };
        let offset = prog.modules[m].offset_of(line, col);
        let Some(h) = ras_compiler::query::signature_help(prog, m, offset) else {
            return "null".to_string();
        };
        let signatures: Vec<Json> = h
            .signatures
            .into_iter()
            .map(|s| {
                let params: Vec<Json> = s
                    .params
                    .iter()
                    .map(|((from, to), doc)| json!({ "from": from, "to": to, "doc": doc }))
                    .collect();
                json!({ "label": s.label, "doc": s.doc, "params": params, "active": s.active })
            })
            .collect();
        json!({ "signatures": signatures, "active": h.active_signature }).to_string()
    }
}

/// A VBA project analysed for the code editor's VBA mode (spec §14.10.11): the completion, the
/// hovers, the parameter information, the definitions and the spellings of its names, from
/// `ras_compiler::vbalang`.
#[wasm_bindgen]
pub struct VbaAnalysis {
    a: ras_compiler::vbalang::Analysis,
}

#[wasm_bindgen]
impl VbaAnalysis {
    /// Analyses the project `input`: JSON `{ workbook, modules: [{ name, kind, code, controls }] }`,
    /// `kind` one of `standard`, `class`, `form`, `document`, `controls` `[[name, type]]` (a form's
    /// controls, a sheet's ActiveX controls), `workbook` the code name of the workbook's module.
    #[wasm_bindgen(constructor)]
    pub fn new(input: &str) -> Result<VbaAnalysis, JsError> {
        use ras_compiler::vbalang::{ModuleInput, ModuleKind};
        let v: Json = serde_json::from_str(input).map_err(|e| err(e.to_string()))?;
        let modules: Vec<ModuleInput> = v["modules"]
            .as_array()
            .map(|list| {
                list.iter()
                    .map(|m| ModuleInput {
                        name: m["name"].as_str().unwrap_or_default().to_string(),
                        kind: match m["kind"].as_str() {
                            Some("class") => ModuleKind::Class,
                            Some("form") => ModuleKind::Form,
                            Some("document") => ModuleKind::Document,
                            _ => ModuleKind::Standard,
                        },
                        code: m["code"].as_str().unwrap_or_default().to_string(),
                        controls: m["controls"]
                            .as_array()
                            .map(|c| {
                                c.iter()
                                    .filter_map(|x| {
                                        Some((
                                            x[0].as_str()?.to_string(),
                                            x[1].as_str()?.to_string(),
                                        ))
                                    })
                                    .collect()
                            })
                            .unwrap_or_default(),
                    })
                    .collect()
            })
            .unwrap_or_default();
        let workbook = v["workbook"].as_str().unwrap_or("ThisWorkbook");
        Ok(VbaAnalysis {
            a: ras_compiler::vbalang::Analysis::new(&modules, workbook),
        })
    }

    /// The completion at a position of the module `module` (line and column from 0, the column in
    /// UTF-16 code units). `auto`: asked while typing without a word (after a space, a `(`, a
    /// `,`): only what follows there (names of arguments, members of an enum, words after a
    /// keyword).
    ///
    /// Returns JSON: `[{ label, kind, detail, doc, sort, insert, snippet }]` (as
    /// [`Analysis::completions`]).
    pub fn completions(&self, module: &str, line: u32, col: u32, auto: bool) -> String {
        let Some(m) = self.a.module_index(module) else {
            return "[]".to_string();
        };
        let offset = self.a.offset(m, line as usize, col as usize);
        let items: Vec<Json> = self
            .a
            .completions(m, offset, auto)
            .into_iter()
            .map(|c| {
                let mut v = json!({ "label": c.label, "kind": c.kind, "detail": c.detail,
                    "doc": c.doc, "sort": c.sort, "insert": c.insert });
                if c.snippet {
                    v["snippet"] = json!(true);
                }
                v
            })
            .collect();
        Json::Array(items).to_string()
    }

    /// What the name at a position is. Returns JSON `{ markdown, line, col, endLine, endCol }`, or
    /// `null` (as [`Analysis::hover`]).
    pub fn hover(&self, module: &str, line: u32, col: u32) -> String {
        let Some(m) = self.a.module_index(module) else {
            return "null".to_string();
        };
        let Some(h) = self
            .a
            .hover(m, self.a.offset(m, line as usize, col as usize))
        else {
            return "null".to_string();
        };
        let (l, c) = self.a.position(m, h.from);
        let (el, ec) = self.a.position(m, h.to);
        json!({ "markdown": h.markdown, "line": l, "col": c, "endLine": el, "endCol": ec })
            .to_string()
    }

    /// The parameters of the call whose arguments a position is in, with parentheses or (a
    /// statement) without. Returns JSON as [`Analysis::signature_help`], or `null`.
    #[wasm_bindgen(js_name = signatureHelp)]
    pub fn signature_help(&self, module: &str, line: u32, col: u32) -> String {
        let Some(m) = self.a.module_index(module) else {
            return "null".to_string();
        };
        let offset = self.a.offset(m, line as usize, col as usize);
        let Some((s, anchor)) = self.a.signature_help(m, offset) else {
            return "null".to_string();
        };
        let (al, ac) = self.a.position(m, anchor);
        let params: Vec<Json> = s
            .params
            .iter()
            .map(|((from, to), doc)| json!({ "from": from, "to": to, "doc": doc }))
            .collect();
        json!({ "signatures": [{ "label": s.label, "doc": s.doc, "params": params, "active": s.active }],
            "active": 0, "line": al, "col": ac })
        .to_string()
    }

    /// Where the name at a position is declared, when it is the project's. Returns JSON
    /// `{ module, line, col }`, or `null`.
    pub fn definition(&self, module: &str, line: u32, col: u32) -> String {
        let Some(m) = self.a.module_index(module) else {
            return "null".to_string();
        };
        let Some(loc) = self
            .a
            .definition(m, self.a.offset(m, line as usize, col as usize))
        else {
            return "null".to_string();
        };
        let (l, c) = self.a.position(loc.module, loc.offset);
        json!({ "module": self.a.name_of_module(loc.module), "line": l, "col": c }).to_string()
    }

    /// The spellings of the keywords and the names (lower-cased → as VBA writes them), with
    /// which the editor re-cases a line as the VBE does. Returns JSON `{ lower: spelled }`.
    pub fn spellings(&self) -> String {
        json!(self.a.spellings()).to_string()
    }
}

/// The skeleton of a test of the function `name` of the module `path` (spec §14.12.10), for its
/// test file in the project `input` (as for [`compile`]).
///
/// Returns JSON: `{ path, created, text, line }`: the test file (relative to the project), whether
/// it is new, its text with the test added, and the line (from 0) of the test; or `{ error }`.
#[wasm_bindgen(js_name = generateTest)]
pub fn generate_test(input: &str, path: &str, name: &str) -> String {
    generate_test_json(input, path, name).to_string()
}

fn generate_test_json(input: &str, path: &str, name: &str) -> Json {
    let Input {
        json: input,
        project,
        ..
    } = match read_input(input) {
        Ok(i) => i,
        Err(e) => return json!({ "error": e }),
    };
    let prog = project.analyze();
    let Some(f) = prog
        .modules
        .iter()
        .position(|m| m.rel_path == path)
        .and_then(|m| {
            prog.modules[m]
                .fns
                .iter()
                .copied()
                .find(|&f| prog.fns[f].name == name)
        })
    else {
        return json!({ "error": trf!("{path} に関数 {name} がありません", "{path} has no function {name}") });
    };
    let test_path = ras_compiler::testgen::test_path(&prog.modules[prog.fns[f].module]);
    let existing = input["files"]
        .as_array()
        .into_iter()
        .flatten()
        .find(|f| f["path"].as_str() == Some(&test_path))
        .and_then(|f| f["text"].as_str());
    match ras_compiler::testgen::generate(&prog, f, existing) {
        Some(g) => json!({ "path": g.path, "created": g.created, "text": g.text, "line": g.line }),
        None => {
            json!({ "error": trf!("{name} のテストは生成できません（テストを生成できるのは、src/ のモジュールで export された関数だけです）", "Cannot generate a test for {name} (tests can only be generated for functions exported by modules of src/)") })
        }
    }
}

/// The forms validated and generated with the code compiled for their code-behinds.
fn build_forms(
    forms: &[ras_form::workspace::LoadedForm],
    codepage: u16,
    files: &[ras_compiler::OutputFile],
) -> ras_form::workspace::Built {
    let compiled: std::collections::HashMap<String, String> = files
        .iter()
        .filter(|f| f.kind == VModuleKind::Form)
        .map(|f| (f.name.clone(), f.code.clone()))
        .collect();
    // Pictures are files of the project, which the playground does not have.
    ras_form::workspace::build(forms, Path::new("/"), codepage, &compiled)
}

/// A problem of a form as a diagnostic of [`compile`] (its position from 1 to from 0).
fn form_problem(p: &ras_form::workspace::Problem) -> Json {
    let (line, col) = p
        .position
        .map_or((0, 0), |(l, c)| (l.saturating_sub(1), c.saturating_sub(1)));
    let severity = match p.severity {
        ras_form::Severity::Error => "error",
        ras_form::Severity::Warning => "warning",
    };
    json!({ "path": p.rel_path, "line": line, "col": col, "endLine": line, "endCol": col,
        "severity": severity, "code": p.code, "message": p.message })
}

/// `ras explain <code>`: what a diagnostic means and how to fix it, or `undefined`.
#[wasm_bindgen]
pub fn explain(code: &str) -> Option<String> {
    ras_explain::find(code).map(ras_explain::text)
}

/// `ras fmt` of one file: the formatted text, or `undefined` when it does not parse.
#[wasm_bindgen]
pub fn format(text: &str) -> Option<String> {
    ras_syntax::format(text)
}

/// The bytes of a VBA file as `ras build` writes it: in the code page of `[target] codepage`
/// (932: Shift_JIS), which the VBE reads an imported `.bas` / `.cls` in.
#[wasm_bindgen(js_name = encodeVba)]
pub fn encode_vba(text: &str, codepage: u16) -> Vec<u8> {
    ras_compiler::emit::encode(text, codepage)
}

/// A workbook with the project's VBA written into it ([`pack_book`]).
#[wasm_bindgen]
pub struct PackedBook {
    bytes: Vec<u8>,
    name: String,
    report: String,
}

#[wasm_bindgen]
impl PackedBook {
    #[wasm_bindgen(getter)]
    pub fn bytes(&self) -> Vec<u8> {
        self.bytes.clone()
    }
    /// The file name: `.xlsm` for a `.xlsx`.
    #[wasm_bindgen(getter)]
    pub fn name(&self) -> String {
        self.name.clone()
    }
    /// JSON: `{ created, updated, removed, unchanged, warnings, replaced }` (`replaced`: modules
    /// of the workbook that RAS had not generated, replaced by the project's of the same name).
    #[wasm_bindgen(getter)]
    pub fn report(&self) -> String {
        self.report.clone()
    }
}

/// `ras pack --overwrite` in memory: writes the VBA of the project (`input` as for [`compile`])
/// into the workbook `bytes` named `name`, and returns the new workbook (a `.xlsx` becomes a
/// `.xlsm`), by the rules of `ras pack` ([`ras_plan`]). Modules that RAS generated earlier and
/// the project no longer has are removed, and so is the generated code of sheets that no longer
/// have a file; modules of the same name are replaced. The user forms of the project are written with their
/// code (forms with pictures cannot be: the playground has no picture files). With `web`, the
/// sources are embedded for RAS on web (`ras pack --web`, spec §14.9.7); without it, sources
/// embedded earlier are taken away.
#[wasm_bindgen(js_name = packBook)]
pub fn pack_book(input: &str, bytes: &[u8], name: &str, web: bool) -> Result<PackedBook, JsError> {
    let i = read_input(input).map_err(err)?;
    let mut project = i.project.without_tests();
    let existing = ras_ovba::unpack_bytes(bytes.to_vec()).map_err(|e| err(e.to_string()))?;
    project.context.sheet_code_names = existing
        .code_names
        .sheets
        .iter()
        .map(|s| s.code_name.clone())
        .collect();
    if let Ok(Some(sheets)) = ras_ovba::workbook_sheet_controls_bytes(bytes.to_vec()) {
        project.context.sheet_controls = sheet_decls(sheets);
        project.context.sheet_controls_known = true;
    }
    let codepage = project.config.target.codepage;
    let prog = project.analyze();
    let out = ras_compiler::build(&prog, &BuildOptions::default());
    let user_forms = build_forms(&i.forms, codepage, &out.files);
    if user_forms.errors() > 0 {
        let text: Vec<String> = user_forms
            .problems
            .iter()
            .filter(|p| p.severity == ras_form::Severity::Error)
            .map(ToString::to_string)
            .collect();
        return Err(err(trf!(
            "ユーザーフォームにエラーがあるため書き込めません:\n{}",
            "Cannot write: the user forms have errors:\n{}",
            text.join("\n")
        )));
    }
    let errors: Vec<&ras_compiler::Diagnostic> = prog
        .diagnostics
        .iter()
        .chain(&out.diagnostics)
        .filter(|d| d.is_error())
        .collect();
    if !errors.is_empty() {
        return Err(err(trf!(
            "エラーがあるため書き込めません:\n{}",
            "Cannot write: there are errors:\n{}",
            ras_compiler::render_diagnostics(&prog, &prog.diagnostics)
        )));
    }
    // `ras pack --overwrite`: what RAS generated earlier and hand-written modules of the same
    // name are replaced. The playground keeps no record of what it wrote.
    let opts = ras_plan::SyncOptions {
        overwrite: true,
        ..ras_plan::SyncOptions::default()
    };
    let plan = ras_plan::plan(
        &ras_plan::Book::of_file(&existing),
        &out.files,
        &user_forms.forms,
        &opts,
    )
    .map_err(|e| err(e.to_string()))?;
    let replaced = plan.report.replaced.clone();
    let parts = plan.pack_parts();
    let web = if web {
        let js = ras_compiler::build_js(&prog, "../../");
        if js.diagnostics.iter().any(|d| d.is_error()) {
            return Err(err(trf!(
                "RAS on web 用の変換（JavaScript）でエラーがあるため、ソースを埋め込めません:\n{}",
                "Cannot embed the sources: the build for RAS on web (JavaScript) has errors:\n{}",
                ras_compiler::render_diagnostics(&prog, &js.diagnostics)
            )));
        }
        let others: Vec<(String, Vec<u8>)> = i.json["files"]
            .as_array()
            .into_iter()
            .flatten()
            .filter_map(|f| {
                let path = f["path"].as_str()?;
                path.ends_with(".form.json").then(|| {
                    (
                        path.to_string(),
                        f["text"].as_str().unwrap_or_default().as_bytes().to_vec(),
                    )
                })
            })
            .collect();
        let files = ras_plan::web::web_files(
            &i.project,
            i.json["toml"].as_str().unwrap_or_default(),
            others,
        )
        .map_err(err)?;
        let modules = ras_plan::web::module_hashes(parts.generated_code());
        let archive = ras_plan::web::web_archive(
            &files,
            &prog.config.project.name,
            codepage,
            &modules,
            RAS_VERSION,
        )
        .map_err(err)?;
        ras_ovba::WebChange::Set {
            archive,
            ras: RAS_VERSION.into(),
        }
    } else {
        ras_ovba::WebChange::Remove
    };
    let book = PathBuf::from(name);
    let output = match book.extension().and_then(|e| e.to_str()) {
        Some(e) if e.eq_ignore_ascii_case("xlsx") => book.with_extension("xlsm"),
        Some(e) if e.eq_ignore_ascii_case("xltx") => book.with_extension("xltm"),
        _ => book.clone(),
    };
    let req = ras_ovba::PackRequest {
        book,
        output: Some(output.clone()),
        convert: true,
        codepage,
        project_name: None,
        modules: parts.modules,
        document_code: parts.document_code,
        remove_modules: parts.remove_modules,
        rename_modules: Vec::new(),
        prune_documents: false,
        forms: parts.forms,
        custom_ui: None,
        web,
        backup_dir: None,
        backup_generations: 0,
    };
    let (bytes, rep) =
        ras_ovba::pack_bytes(&req, bytes.to_vec()).map_err(|e| err(e.to_string()))?;
    Ok(PackedBook {
        bytes,
        name: output.to_string_lossy().into_owned(),
        report: json!({
            "created": rep.created,
            "updated": rep.updated,
            "removed": rep.removed,
            "unchanged": rep.unchanged,
            "warnings": rep.warnings,
            "replaced": replaced,
            "web": match rep.web {
                ras_ovba::WebOutcome::Written => "written",
                ras_ovba::WebOutcome::Removed => "removed",
                ras_ovba::WebOutcome::Unchanged => "unchanged",
            },
        })
        .to_string(),
    })
}

/// The version of RAS (of the compiler in this module), which the embedded sources record.
const RAS_VERSION: &str = env!("CARGO_PKG_VERSION");

/// The version of RAS this module was built from.
#[wasm_bindgen(js_name = rasVersion)]
pub fn ras_version() -> String {
    RAS_VERSION.into()
}

/// The VBA of the workbook `bytes` named `name` converted to a RAS project that runs it as it is
/// (`ras_form::vbarun`, spec §14.10.12), as JSON: `{ files, modules, skipped, errors, counts,
/// messages }`. `files` (`{ path, text }`) is the project as [`read_web`] gives an embedded one;
/// `modules` tells what became of each component (`{ name, path, procedures, partial: [{
/// procedure, stubs: [{ line, reason, source, raises }] }], kept, notes, warnings, lines }`,
/// `lines`: for each line of the RAS file, the line of the component's code pane it was
/// converted from, 1-based, 0 for none); with
/// `errors` the project does not compile and nothing can run; `counts` is `{ procedures, partial,
/// kept }`, and `messages` the lines that tell all this to a person. `{ error }` when the
/// workbook cannot be read or has no VBA.
/// `edits` (JSON `{ "<component>": "<code>" }`, or empty) replaces the code of components first
/// (their code panes, without `Attribute` lines): the VBA edited in RAS on web's editor.
#[wasm_bindgen(js_name = convertVba)]
pub fn convert_vba(bytes: &[u8], name: &str, edits: &str) -> String {
    let edits = match vba_edits(edits) {
        Ok(e) => e,
        Err(e) => return json!({ "error": e }).to_string(),
    };
    let c = match ras_form::vbarun::convert_bytes_with(bytes, name, &edits) {
        Ok(c) => c,
        Err(e) => return json!({ "error": e }).to_string(),
    };
    let (procedures, partial, kept) = c.counts();
    let modules: Vec<Json> = c
        .modules
        .iter()
        .map(|m| {
            json!({
                "name": m.name,
                "path": m.path,
                "procedures": m.procedures,
                "partial": m.partial.iter().map(|p| json!({
                    "procedure": p.procedure,
                    "stubs": p.stubs.iter().map(|s| json!({
                        "line": s.line,
                        "reason": s.reason,
                        "source": s.source,
                        "raises": s.raises,
                    })).collect::<Vec<_>>(),
                })).collect::<Vec<_>>(),
                "kept": m.kept,
                "notes": m.notes.iter().map(|(line, message)| json!({ "line": line, "message": message })).collect::<Vec<_>>(),
                "warnings": m.warnings,
                "lines": m.lines,
            })
        })
        .collect();
    json!({
        "files": c.files.iter().map(|f| json!({ "path": f.path, "text": f.text })).collect::<Vec<_>>(),
        "modules": modules,
        "skipped": c.skipped,
        "errors": c.errors,
        "counts": { "procedures": procedures + kept, "partial": partial, "kept": kept },
        "messages": c.messages(),
    })
    .to_string()
}

/// The edits of the VBA as [`convert_vba`] and [`write_vba`] take them: (component, code).
fn vba_edits(edits: &str) -> Result<Vec<(String, String)>, String> {
    if edits.trim().is_empty() {
        return Ok(Vec::new());
    }
    let map: serde_json::Map<String, Json> =
        serde_json::from_str(edits).map_err(|e| e.to_string())?;
    Ok(map
        .into_iter()
        .map(|(k, v)| (k, v.as_str().unwrap_or_default().to_string()))
        .collect())
}

/// The components of the VBA project of the workbook `bytes`, as RAS on web's editor shows them
/// (spec §14.10.11), as JSON: `{ workbook, codepage, modules: [{ name, kind, code, controls }] }` (`kind`:
/// `standard`, `class`, `form` or `document`; `code`: the code pane, without the `Attribute`
/// lines at its top; `controls`, of a form: `[[name, type]]` of its controls), in the order of
/// the project. `{ error }` when the workbook cannot be read,
/// has no VBA project or its project is protected.
#[wasm_bindgen(js_name = vbaModules)]
pub fn vba_modules(bytes: &[u8]) -> String {
    let unpacked = match ras_ovba::unpack_bytes(bytes.to_vec()) {
        Ok(u) => u,
        Err(e) => return json!({ "error": e.to_string() }).to_string(),
    };
    let Some(project) = &unpacked.project else {
        return json!({ "error": tr!("このブックに VBA プロジェクトはありません", "The workbook has no VBA project") }).to_string();
    };
    // The controls of the forms (for the completion of `Me.` in their code).
    let forms = if project
        .modules
        .iter()
        .any(|m| m.kind == ras_ovba::ModuleKind::Form)
    {
        ras_ovba::unpack_user_forms_bytes(bytes.to_vec()).unwrap_or_default()
    } else {
        Vec::new()
    };
    let modules: Vec<Json> = project
        .modules
        .iter()
        .filter_map(|m| {
            let kind = match m.kind {
                ras_ovba::ModuleKind::Standard => "standard",
                ras_ovba::ModuleKind::Class => "class",
                ras_ovba::ModuleKind::Form => "form",
                ras_ovba::ModuleKind::Document => "document",
                #[allow(unreachable_patterns)]
                _ => return None,
            };
            let code: String = m
                .source
                .replace("\r\n", "\n")
                .split_inclusive('\n')
                .skip_while(|l| l.starts_with("Attribute ") || l.starts_with("VERSION "))
                .collect();
            let mut v = json!({ "name": m.name, "kind": kind, "code": code });
            if let Some(decl) = forms
                .iter()
                .find(|f| f.name.eq_ignore_ascii_case(&m.name))
                .and_then(|f| ras_form::vbarun::form_decl(f, project.codepage))
            {
                v["controls"] = decl
                    .controls
                    .iter()
                    .map(|c| json!([c.name, c.control_type]))
                    .collect();
            }
            Some(v)
        })
        .collect();
    json!({ "workbook": unpacked.code_names.workbook, "codepage": project.codepage, "modules": modules }).to_string()
}

/// The workbook `bytes` named `name` with the code of components of its VBA project replaced
/// (`edits` as for [`convert_vba`]), what RAS on web saves after its editor of the VBA (spec
/// §14.10.11). The designers of forms, the `Attribute` lines and the other components stay.
#[wasm_bindgen(js_name = writeVba)]
pub fn write_vba(bytes: &[u8], name: &str, edits: &str) -> Result<PackedBook, JsError> {
    let edits = vba_edits(edits).map_err(err)?;
    let unpacked = ras_ovba::unpack_bytes(bytes.to_vec()).map_err(|e| err(e.to_string()))?;
    let Some(project) = &unpacked.project else {
        return Err(err(tr!(
            "このブックに VBA プロジェクトはありません",
            "The workbook has no VBA project"
        )
        .to_string()));
    };
    let mut modules = Vec::new();
    let mut document_code = Vec::new();
    let mut form_code: Vec<(String, String)> = Vec::new();
    for (component, code) in &edits {
        let Some(m) = project
            .modules
            .iter()
            .find(|m| m.name.eq_ignore_ascii_case(component))
        else {
            return Err(err(trf!(
                "VBA のモジュール {} はありません",
                "The VBA project has no module {}",
                component
            )));
        };
        match m.kind {
            ras_ovba::ModuleKind::Document => document_code.push(ras_ovba::DocumentCode {
                code_name: m.name.clone(),
                code: code.clone(),
            }),
            ras_ovba::ModuleKind::Form => form_code.push((m.name.clone(), code.clone())),
            _ => modules.push(ras_ovba::VbaModule {
                name: m.name.clone(),
                kind: m.kind,
                source: ras_ovba::replace_document_code(&m.source, code),
            }),
        }
    }
    let forms = if form_code.is_empty() {
        Vec::new()
    } else {
        let mut forms =
            ras_ovba::unpack_user_forms_bytes(bytes.to_vec()).map_err(|e| err(e.to_string()))?;
        forms.retain(|f| {
            form_code
                .iter()
                .any(|(n, _)| n.eq_ignore_ascii_case(&f.name))
        });
        for f in &mut forms {
            if let Some((_, code)) = form_code
                .iter()
                .find(|(n, _)| n.eq_ignore_ascii_case(&f.name))
            {
                f.code = code.replace("\r\n", "\n").replace('\n', "\r\n");
            }
        }
        forms
    };
    let book = PathBuf::from(name);
    let req = ras_ovba::PackRequest {
        book: book.clone(),
        output: Some(book.clone()),
        codepage: project.codepage,
        modules,
        document_code,
        forms,
        ..ras_ovba::PackRequest::default()
    };
    let (bytes, rep) =
        ras_ovba::pack_bytes(&req, bytes.to_vec()).map_err(|e| err(e.to_string()))?;
    Ok(PackedBook {
        bytes,
        name: name.to_string(),
        report: json!({
            "created": rep.created,
            "updated": rep.updated,
            "removed": rep.removed,
            "unchanged": rep.unchanged,
            "warnings": rep.warnings,
            "replaced": Vec::<String>::new(),
            "web": "unchanged",
        })
        .to_string(),
    })
}

/// What RAS on web needs of a workbook (spec §14.10.11), as JSON: `{ embedded: false, vba,
/// handwritten }` without embedded sources (`vba`: it has a VBA project; `handwritten`: its
/// modules with code that RAS did not generate); with them, also `files` (`{ path, text }`, or
/// `{ path, bytes }` for a file that is not UTF-8), `manifest`, `ras` (the version that wrote
/// them), `sha256` (of the embedding) and `freshness` (how its VBA stands to them: `ras_plan::web::freshness`). `{ error }`
/// when the workbook or the embedding cannot be read.
#[wasm_bindgen(js_name = readWeb)]
pub fn read_web(bytes: &[u8]) -> String {
    let unpacked = match ras_ovba::unpack_bytes(bytes.to_vec()) {
        Ok(u) => u,
        Err(e) => return json!({ "error": e.to_string() }).to_string(),
    };
    let handwritten: Vec<String> = unpacked
        .project
        .iter()
        .flat_map(|p| &p.modules)
        .filter(|m| {
            ras_compiler::emit::recorded_hash(&m.source).is_none() && ras_plan::has_code(&m.source)
        })
        .map(|m| m.name.clone())
        .collect();
    let vba = unpacked.project.is_some();
    match ras_plan::web::read_embedded(bytes) {
        Err(e) => json!({ "error": e, "vba": vba }).to_string(),
        Ok(None) => {
            json!({ "embedded": false, "vba": vba, "handwritten": handwritten }).to_string()
        }
        Ok(Some(e)) => {
            let files: Vec<Json> = e
                .files
                .iter()
                .map(|(path, data)| match std::str::from_utf8(data) {
                    Ok(text) => json!({ "path": path, "text": text }),
                    Err(_) => json!({ "path": path, "bytes": data }),
                })
                .collect();
            json!({
                "embedded": true,
                "vba": vba,
                "handwritten": handwritten,
                "files": files,
                "manifest": e.manifest,
                "ras": e.ras,
                "sha256": e.sha256,
                "freshness": ras_plan::web::freshness(&e.manifest, &unpacked),
            })
            .to_string()
        }
    }
}

/// The workbook `saved` (the stand-in's `Book.toBytes` of the workbook `original` was read
/// from) with the embedded sources and the ribbon of `original` kept: what RAS on web saves.
/// The widths of the widest digits of fonts (`{"name": em}`), as the page measured them in the
/// browser: the printed pages worked out from then on take them (the columns print as wide as
/// the digits are).
#[wasm_bindgen(js_name = setFontDigits)]
pub fn set_font_digits(digits: &str) -> Result<(), JsError> {
    let map: std::collections::HashMap<String, f64> =
        serde_json::from_str(digits).map_err(|e| {
            err(trf!(
                "フォントの幅を読み取れません: {e}",
                "Cannot read the widths of the fonts: {e}"
            ))
        })?;
    ras_workbook::book::set_font_digits(&map);
    kept::FONTS_TOLD.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    Ok(())
}

/// The workbook's file `bytes` in the form an edits' recording holds it (RAS ROADMAP #77,
/// `patch::record::own_strings`): what [`record_book`] takes.
#[wasm_bindgen(js_name = recordForm)]
pub fn record_form(bytes: &[u8]) -> Result<Vec<u8>, JsError> {
    ras_workbook::patch::record::own_strings(bytes).map_err(err)
}

/// The step of an edits' recording that tells the workbook as the macros left it: the parts of
/// its file `now` ([`record_form`]) that are not those of the file of the step before
/// (`before`; for the first, the workbook `original` as it was opened, written as it is).
/// None when nothing differs.
#[wasm_bindgen(js_name = recordBook)]
pub fn record_book(
    original: &[u8],
    before: Option<Vec<u8>>,
    now: &[u8],
) -> Result<Option<String>, JsError> {
    let before = match before {
        Some(b) => b,
        None => ras_workbook::patch::record::written(original).map_err(err)?,
    };
    let step = ras_workbook::patch::record::book_step(&before, now).map_err(err)?;
    Ok(step.map(|s| s.line()))
}

#[wasm_bindgen(js_name = keepParts)]
pub fn keep_parts(original: &[u8], saved: &[u8]) -> Result<Vec<u8>, JsError> {
    ras_ovba::carry_parts(original, saved).map_err(|e| err(e.to_string()))
}

/// The ActiveX controls of the sheets as the compiler takes them (one entry per sheet with any).
fn sheet_decls(sheets: Vec<ras_ovba::SheetControls>) -> Vec<ras_compiler::FormDecl> {
    sheets
        .into_iter()
        .filter(|s| !s.controls.is_empty())
        .map(|s| ras_compiler::FormDecl {
            name: s.code_name,
            controls: s
                .controls
                .into_iter()
                .map(|c| ras_compiler::FormControl {
                    name: c.name,
                    control_type: c.class,
                })
                .collect(),
            resizable: false,
        })
        .collect()
}

/// The ActiveX controls on the sheets of a workbook (spec §12.2.1), as `sheetControls` of the
/// input of [`compile`]: `[{ name: <code name>, controls: [{ name, type }] }]`, or `null` when
/// they cannot be read (an `.xlsb`, bytes that are not a workbook).
#[wasm_bindgen(js_name = sheetControls)]
pub fn sheet_controls(bytes: &[u8]) -> String {
    match ras_ovba::workbook_sheet_controls_bytes(bytes.to_vec()) {
        Ok(Some(sheets)) => Json::Array(
            sheet_decls(sheets)
                .into_iter()
                .map(|s| {
                    json!({ "name": s.name, "controls": s.controls.iter()
                        .map(|c| json!({ "name": c.name, "type": c.control_type }))
                        .collect::<Vec<_>>() })
                })
                .collect(),
        )
        .to_string(),
        _ => "null".to_string(),
    }
}

/// A new form `name` (`ras form new`): the text of its `forms/<name>.form.json`.
#[wasm_bindgen(js_name = newFormSpec)]
pub fn new_form_spec(name: &str) -> String {
    ras_form::FormSpec::new_form(name).to_json()
}

fn err(e: String) -> JsError {
    JsError::new(&e)
}

/// `v` as JSON text (written straight into the text: quicker than `to_string` for the
/// megabytes of a large workbook's cells).
fn text(v: &Json) -> String {
    // (The cells of the sheets drawn for a page are written as they were drawn.)
    view::json_text(v)
}

/// The cells of a sheet of a patch are written apart from this many bytes of their text
/// ([`patch_text`]).
const APART_FROM: usize = 1 << 15;

/// What changed of the sheets drawn (`patch`: `{ "sheets": [...] }`, [`view::patch`]) as the
/// text the host reads: the JSON of `v`, which holds `patch` (`at`: under that key, else `v`
/// is the patch), on one line; then, when a sheet has many cells that changed, the JSON text of
/// its `cells` on a line of its own (JSON text has no line break), the sheet having the number
/// of that line (from 0, after the first) as `cellsText` in place of `cells`. The host hands
/// such text to the page as it is, which alone reads it: tens of thousands of cells (a formula
/// they all read changed) took longer to be read by the host and copied to the page than to be
/// calculated and drawn.
fn patch_text(mut v: Json, at: Option<&str>) -> String {
    let mut parts: Vec<String> = Vec::new();
    let patch = match at {
        Some(key) => v.get_mut(key),
        None => Some(&mut v),
    };
    let sheets = patch
        .and_then(|p| p.get_mut("sheets"))
        .and_then(Json::as_array_mut);
    for sheet in sheets.into_iter().flatten() {
        let Some(sheet) = sheet.as_object_mut() else {
            continue;
        };
        let apart = sheet
            .get("cells")
            .and_then(Json::as_str)
            .and_then(|t| t.strip_prefix(view::RAW_CELLS))
            .is_some_and(|t| t.len() >= APART_FROM);
        if apart && let Some(Json::String(cells)) = sheet.remove("cells") {
            sheet.insert("cellsText".into(), parts.len().into());
            parts.push(cells);
        }
    }
    let mut out = text(&v);
    out.reserve(parts.iter().map(|p| p.len() + 1).sum());
    for p in &parts {
        out.push('\n');
        out.push_str(p.strip_prefix(view::RAW_CELLS).unwrap_or(p));
    }
    out
}

/// The workbook of the stand-in for Excel: the `Book` of the `ras_book` addon, for the browser.
/// Files are bytes here (`fromBytes`, `toBytes`, `saveBytes`); the playground keeps them.
#[wasm_bindgen]
pub struct Book {
    inner: book::Book,
    saved_path: String,
    /// What a page was given of the workbook to draw ([`Book::view_data`]), to give it only
    /// what changes then ([`Book::view_changes`]).
    viewed: Option<Drawn>,
    /// The edits of the page made on the workbook itself ([`Book::edit_cells`]), as those of
    /// the workbook a page keeps open without a program ([`edit_live`]).
    editing: Option<Editing>,
    /// What the edits of the page made on the workbook changed ([`Book::edit_cells`],
    /// [`Book::restore_cells`]), for the page to be given it with what the program changes
    /// then.
    held: Option<book::live::Changes>,
    /// The sheets whose formulas those edits calculated, for the program's `Calculate` events
    /// (told with what `calculatedSheets` tells).
    calculated: Vec<usize>,
    /// The page's edits (or undoing them) changed the objects drawn over the sheets, not told
    /// yet ([`Book::take_objects_edited`]).
    objects_edited: bool,
    /// The page's edits (or undoing them) changed the sheets or the names, not told yet
    /// ([`Book::take_structure_edited`]).
    structure_edited: bool,
    /// The sheets (their names and code names) as the program last had them, before the page's
    /// edits not told yet changed them: how it finds the sheets it holds again.
    sheets_before: Option<Vec<(String, Option<String>)>>,
}

impl Book {
    /// What changed of the workbook since this was last asked: what it notes, with what the
    /// edits of the page made on it changed ([`Book::edit_cells`], [`Book::restore_cells`]).
    fn take_changes(&mut self) -> book::live::Changes {
        let now = self.inner.take_changes();
        self.hold(now);
        self.held.take().unwrap_or_default()
    }

    /// Notes the sheets as they are, before the page's edits change them (unless edits not told
    /// yet did already: [`Book::take_structure_edited`]).
    fn note_sheets(&mut self) {
        if self.sheets_before.is_none() {
            let list = (0..self.inner.sheet_count())
                .map(|i| {
                    let name = self.inner.sheet_name(i).unwrap_or_default().to_string();
                    (name, self.inner.code_name(i))
                })
                .collect();
            self.sheets_before = Some(list);
        }
    }

    /// An edit refused changed nothing: the sheets noted before it are forgotten, unless edits
    /// not told yet changed them ([`Book::note_sheets`]).
    fn untold(&mut self) {
        if !self.structure_edited {
            self.sheets_before = None;
        }
    }

    /// Keeps `more` (what changed) for [`Book::take_changes`].
    fn hold(&mut self, more: book::live::Changes) {
        match &mut self.held {
            Some(held) => kept::merge(held, more),
            None => self.held = Some(more),
        }
    }

    /// The workbook, edited in place by the page.
    fn in_place(&mut self) -> kept::Programs<'_> {
        let editing = self.editing.get_or_insert_with(Editing::for_program);
        kept::Programs {
            book: &mut self.inner,
            editing,
        }
    }

    /// Keeps what the page's edits (or undoing them) changed, `changes`, for the page to be
    /// given it, with the sheets whose formulas they calculated.
    fn edited(&mut self, changes: book::live::Changes) {
        let calculated = self
            .editing
            .as_mut()
            .map(Editing::take_calculated)
            .unwrap_or_default();
        for si in calculated {
            if !self.calculated.contains(&si) {
                self.calculated.push(si);
            }
        }
        self.objects_edited |= !changes.objects.is_empty();
        self.structure_edited |= changes.all || changes.names || !changes.moves.is_empty();
        if !self.structure_edited {
            self.sheets_before = None;
        }
        self.hold(changes);
    }
}

#[wasm_bindgen]
impl Book {
    #[wasm_bindgen(js_name = fromBytes)]
    pub fn from_bytes(data: &[u8]) -> Result<Book, JsError> {
        // (Read ahead of this, the once: [`read_ahead`].)
        let ahead = AHEAD.with(|a| {
            let mut a = a.borrow_mut();
            if a.as_ref().is_some_and(|a| a.bytes.as_slice() == data) {
                a.take()
            } else {
                None
            }
        });
        let (mut inner, viewed) = match ahead {
            Some(a) => (a.book, a.drawn),
            None => (book::Book::open_bytes(data).map_err(err)?, None),
        };
        if viewed.is_some() {
            // (Drawn ahead as its page shows it, [`draw_ahead`]: what changes from now on is
            // what [`Book::view_changes`] gives.)
            inner.track_changes();
            inner.take_changes();
        }
        // (Its pivot tables to be refreshed on opening are, as Excel refreshes them: what that
        // changes is drawn again, as what changes once it was drawn ahead.)
        inner.refresh_on_load();
        Ok(Book {
            inner,
            saved_path: String::new(),
            viewed,
            editing: None,
            held: None,
            calculated: Vec::new(),
            objects_edited: false,
            structure_edited: false,
            sheets_before: None,
        })
    }

    pub fn create() -> Book {
        Book {
            inner: book::Book::new_book(),
            saved_path: String::new(),
            viewed: None,
            editing: None,
            held: None,
            calculated: Vec::new(),
            objects_edited: false,
            structure_edited: false,
            sheets_before: None,
        }
    }

    #[wasm_bindgen(js_name = toBytes)]
    pub fn to_bytes(&mut self) -> Result<Vec<u8>, JsError> {
        self.inner.to_bytes().map_err(err)
    }

    /// The bytes `save(path)` writes; `savedPath` is then the path they go to (`.xlsx` for a
    /// workbook without macros saved as `.xlsm`).
    #[wasm_bindgen(js_name = saveBytes)]
    pub fn save_bytes(&mut self, path: &str) -> Result<Vec<u8>, JsError> {
        let (written, bytes) = self.inner.save_bytes(Path::new(path)).map_err(err)?;
        self.saved_path = written.to_string_lossy().into_owned();
        Ok(bytes)
    }

    #[wasm_bindgen(getter, js_name = savedPath)]
    pub fn saved_path(&self) -> String {
        self.saved_path.clone()
    }

    /// A method of the addon's `Book` (`ras_workbook::js::METHODS`): `args` is the JSON array of
    /// its arguments; returns the JSON of its result.
    pub fn call(&mut self, method: &str, args: &str) -> Result<String, JsError> {
        let args: Vec<Json> = serde_json::from_str(args).map_err(|e| err(e.to_string()))?;
        // (What the call changed of the workbook's drawing is noted in it, when a page draws it.)
        let out = js::call_noting(&mut self.inner, method, &args).map_err(err)?;
        // (The sheets the page's edits calculated, with those of what the program wrote.)
        if method == "calculatedSheets"
            && !self.calculated.is_empty()
            && let Some(list) = out.as_array()
        {
            let mut all: Vec<Json> = list.clone();
            for si in std::mem::take(&mut self.calculated) {
                if !all.iter().any(|v| v.as_u64() == Some(si as u64)) {
                    all.push(si.into());
                }
            }
            return Ok(text(&Json::Array(all)));
        }
        Ok(text(&out))
    }

    /// What a page draws of the workbook as it is now (as [`view_run_data`] gives it of its
    /// file), for a program that has it open (RAS on web: the macros of a workbook): `drawings`
    /// is the file its drawings are read from, `controls` the state the program gave its
    /// controls. From then on what changes of the workbook is listed, for
    /// [`Book::view_changes`] to give only that.
    #[wasm_bindgen(js_name = viewData)]
    pub fn view_data(
        &mut self,
        name: &str,
        drawings: &[u8],
        sheet: Option<String>,
        controls: Option<String>,
        run: Option<bool>,
        excel: Option<bool>,
    ) -> Result<String, JsError> {
        let controls = controls_json(controls)?;
        let limits = view_limits(excel);
        self.inner.track_changes();
        // The sheets drawn before that did not change since are taken again (those with
        // objects, the controls among them, are drawn again).
        let mut viewed = match self.viewed.take() {
            Some(v) if v.key == drawn_key(limits, None) && v.bytes == drawings => v,
            _ => {
                let mut v = Drawn::new(drawings, limits, None);
                v.cache = view::SheetCache::lending();
                v.left = Some(book::live::Changes {
                    all: true,
                    ..Default::default()
                });
                v
            }
        };
        let more = self.take_changes();
        let focus = focus_of(&self.inner, sheet);
        let data = viewed.data(&mut self.inner, name, controls, more);
        let mut data = match data {
            Ok(data) => data,
            Err(e) => {
                self.viewed = Some(viewed);
                return Err(e);
            }
        };
        run_data(&mut data, focus, run, excel, drawings);
        let out = text(&data);
        // (Kept as they were written, not copied: megabytes for a large workbook.)
        viewed.cache.keep_lent(&mut data);
        self.viewed = Some(viewed);
        Ok(out)
    }

    /// The print of the sheets a page was given of the workbook ([`Book::view_data`], or drawn
    /// ahead of the program: [`draw_ahead`]), None when none was: the page that drew the
    /// workbook's file itself with the same print ([`view_print`]) has the same sheets, and
    /// takes what changes since ([`Book::view_changes`]) as it is.
    #[wasm_bindgen(js_name = viewPrint)]
    pub fn view_print(&self) -> Option<String> {
        self.viewed.as_ref().map(drawn_print)
    }

    /// What changed of the workbook since the page was last given it ([`Book::view_data`], or
    /// this): `{ "sheets": [...] }`, which the page draws again in part
    /// (`{ type: "patch", patch }`; [`ras_workbook::view::patch`]), with the objects of the
    /// sheets whose controls are in another state (`controls`) drawn again. None when it has to
    /// be given all of it again ([`Book::view_data`]): something else than cells changed, too
    /// many cells. (With many cells of a sheet, their text comes on a line of its own after
    /// the JSON: [`patch_text`].)
    #[wasm_bindgen(js_name = viewChanges)]
    pub fn view_changes(
        &mut self,
        controls: Option<String>,
        excel: Option<bool>,
    ) -> Result<Option<String>, JsError> {
        let controls = controls_json(controls)?;
        let Some(mut viewed) = self.viewed.take() else {
            return Ok(None);
        };
        let changes = self.take_changes();
        let patch = viewed.patch(&mut self.inner, view_limits(excel), changes, controls, &[]);
        self.viewed = Some(viewed);
        Ok(patch?.map(|p| patch_text(p, None)))
    }

    /// Makes the edits `ops` (the page's, as [`edit_book`] takes them) on the workbook itself,
    /// as on the workbook the page keeps open without a program ([`edit_live`]): cells typed
    /// into, formats, rows and columns, the objects drawn over the sheets, and the others too
    /// (cells inserted and deleted, sheets added, removed, moved and renamed, names, tables,
    /// links...; RAS ROADMAP #77). The number to undo them with ([`Book::restore_cells`]). An
    /// edit refused (an input rule, one that cannot be read or made) throws, having changed
    /// nothing.
    #[wasm_bindgen(js_name = editCells)]
    pub fn edit_cells(&mut self, ops: &str) -> Result<u32, JsError> {
        let first = self.inner.sheet_name(0).map(str::to_string);
        let ops = kept::parse(ops, first.as_deref())?;
        // (What changed before is told with what the edits change.)
        let before = self.inner.take_changes();
        self.hold(before);
        self.note_sheets();
        let (undo, changes) =
            kept::edit(&mut self.in_place(), &ops).inspect_err(|_| self.untold())?;
        self.edited(changes);
        Ok(undo)
    }

    /// Whether the page's edits (or undoing them) changed the sheets of the workbook or what
    /// else a program holds of it besides its cells (sheets added, removed, moved, renamed;
    /// cells inserted or deleted; names) since this was last asked: the sheets as they were
    /// before (JSON, `[[name, codeName], ...]` in their order), for the program to find the
    /// sheets it holds again in it, as when it reads the workbook again; None when they did not.
    #[wasm_bindgen(js_name = takeStructureEdited)]
    pub fn take_structure_edited(&mut self) -> Option<String> {
        let before = self.sheets_before.take();
        if !std::mem::take(&mut self.structure_edited) {
            return None;
        }
        let list: Vec<Json> = before
            .unwrap_or_default()
            .into_iter()
            .map(|(name, code)| serde_json::json!([name, code]))
            .collect();
        Some(Json::Array(list).to_string())
    }

    /// Whether the page's edits (or undoing them) changed the objects drawn over the sheets
    /// (shapes, pictures, charts, controls) since this was last asked: the program reads them
    /// again.
    #[wasm_bindgen(js_name = takeObjectsEdited)]
    pub fn take_objects_edited(&mut self) -> bool {
        std::mem::take(&mut self.objects_edited)
    }

    /// Undoes the edits [`Book::edit_cells`] gave the number `undo` for (or makes them again,
    /// with the number this gave): the number to make them again with (to undo them again).
    #[wasm_bindgen(js_name = restoreCells)]
    pub fn restore_cells(&mut self, undo: u32) -> Result<u32, JsError> {
        let before = self.inner.take_changes();
        self.hold(before);
        self.note_sheets();
        let (again, changes) =
            kept::undo(&mut self.in_place(), undo).inspect_err(|_| self.untold())?;
        self.edited(changes);
        Ok(again)
    }

    #[wasm_bindgen(js_name = isFunction)]
    pub fn is_function(name: &str) -> bool {
        book::Book::is_function(name)
    }

    /// The size of the text of a shape in points (`[width, height]`), as Excel sizes the shape
    /// to it (`wrap`: the width it is wrapped in).
    #[wasm_bindgen(js_name = textSize)]
    pub fn text_size(text: &str, font: &str, size: f64, wrap: Option<f64>) -> Vec<f64> {
        let (w, h) = book::text_box_size(text, font, size, wrap);
        vec![w, h]
    }

    /// The names of the program's `@udf` functions, which the formulas of the workbooks opened
    /// after this call (`ras_workbook::js`).
    #[wasm_bindgen(js_name = setUserFunctions)]
    pub fn set_user_functions(names: Vec<String>) {
        book::Book::set_user_functions(&names);
    }

    /// The names of the methods `call` takes, as a JSON array.
    pub fn methods() -> String {
        json!(js::METHODS).to_string()
    }

    /// The addon's `Book.controls(path, sheets)` for the bytes of the file: the controls of the
    /// sheets `sheets` (a JSON array of their names), as JSON.
    pub fn controls(data: &[u8], sheets: &str) -> String {
        let sheets: Vec<String> = serde_json::from_str(sheets).unwrap_or_default();
        view::controls_state(data, &sheets).to_string()
    }

    /// The addon's `Book.shapes(path, sheets)` for the bytes of the file: the drawing objects of
    /// the sheets `sheets` (a JSON array of their names), as JSON.
    pub fn shapes(data: &[u8], sheets: &str) -> String {
        let sheets: Vec<String> = serde_json::from_str(sheets).unwrap_or_default();
        view::shapes_state(data, &sheets).to_string()
    }
}

fn open(bytes: &[u8]) -> Result<book::Book, JsError> {
    book::Book::open_bytes(bytes).map_err(err)
}

/// The cells and structure that differ between two workbooks, as `ras run` prints them.
#[wasm_bindgen(js_name = diffText)]
pub fn diff_text(before: &[u8], after: &[u8], max_cells: usize) -> Result<String, JsError> {
    let d = diff::diff(&mut open(before)?, &mut open(after)?).map_err(err)?;
    Ok(if d.is_empty() {
        String::new()
    } else {
        diff::text(&d, max_cells)
    })
}

/// The differences between two workbooks as `ras book diff --format <format>` writes them into a
/// file (`csv`, with a BOM for Excel; `markdown`, `text`, `json`): everything, without limits.
/// `html` is the page of `viewPage` with `before`.
#[wasm_bindgen(js_name = diffExport)]
pub fn diff_export(
    before: &[u8],
    after: &[u8],
    before_name: &str,
    after_name: &str,
    format: &str,
) -> Result<String, JsError> {
    let (mut a, mut b) = (open(before)?, open(after)?);
    let d = diff::diff_files(
        diff::Opened {
            book: &mut a,
            bytes: before,
            dir: "",
        },
        diff::Opened {
            book: &mut b,
            bytes: after,
            dir: "",
        },
        &diff::Options::default(),
    )
    .map_err(err)?;
    Ok(match format {
        "csv" => format!("\u{feff}{}", diff::csv(&d)),
        "markdown" => diff::markdown(&d, &format!("{before_name} → {after_name}"), usize::MAX),
        "json" => format!(
            "{}\n",
            serde_json::to_string_pretty(&diff::to_json(&d)).unwrap_or_default()
        ),
        _ => diff::text(&d, usize::MAX),
    })
}

/// The page of `ras book view` for a workbook: with `before`, what differs from it is marked.
/// `editable`: the page of `ras book view --editable`, whose edits are posted to the page that
/// holds it (its parent window), which makes them with [`edit_book`] and draws the page again.
/// `excel`: the page of RAS on web, where the workbook is used as in Excel, not developed: the
/// hidden sheets have no tabs (as Excel's; "再表示…" shows them again, the very hidden ones
/// never), and Ctrl+S, Ctrl+Shift+S, Ctrl+O and Alt+F8 and a file dropped on it are posted to
/// the page that holds it (`{ type: "shortcut", key }`, `{ type: "openFile", file }`) instead
/// of what the browser does with them, as are the keys `Application.OnKey` takes (`{ type:
/// "key", key }`). The workbook's own ribbon (`customUI`) adds its tabs; their callbacks are
/// asked of the page (`{ type: "ribbon", … }`).
#[wasm_bindgen(js_name = viewPage)]
pub fn view_page(
    bytes: &[u8],
    name: &str,
    before: Option<Vec<u8>>,
    before_name: &str,
    editable: bool,
    excel: Option<bool>,
) -> Result<String, JsError> {
    let data = view_page_json(bytes, name, before, before_name, editable, excel)?;
    Ok(view::page(&data))
}

/// What [`view_page`] draws, as JSON (the page's `DATA`): RAS on web draws the page with
/// [`view_page_of`], and then posts it to the page drawn (`{ type: "data", data }`), which draws
/// again in place what changed.
#[wasm_bindgen(js_name = viewPageData)]
pub fn view_page_data(
    bytes: &[u8],
    name: &str,
    before: Option<Vec<u8>>,
    before_name: &str,
    editable: bool,
    excel: Option<bool>,
) -> Result<String, JsError> {
    let data = view_page_json(bytes, name, before, before_name, editable, excel)?;
    Ok(text(&data))
}

/// [`view_page_data`] of the editable page (`editable`: true, no `before`) drawn sooner: only the
/// sheet `sheet` (else the first visible) with its cells, the others `pending` until
/// [`view_page_sheets`] gives them. As `[data, index]`: `index` the sheets' `name`, `visible` and
/// `pending` alone (JSON), for the host not to read the data itself.
#[wasm_bindgen(js_name = viewPageFirst)]
pub fn view_page_first(
    bytes: &[u8],
    name: &str,
    excel: Option<bool>,
    sheet: Option<String>,
) -> Result<Vec<String>, JsError> {
    let mut b = saved_book(bytes)?;
    let count = b.book.sheet_count();
    let named = |i: usize| b.book.sheet_name(i).unwrap_or_default().to_string();
    let first = sheet
        .filter(|s| (0..count).any(|i| named(i) == *s))
        .or_else(|| (0..count).find(|&i| b.book.visible(i) == -1).map(named))
        .unwrap_or_else(|| named(0));
    let limits = view_limits(excel);
    let mut drawn = Drawn::new(bytes, limits, None);
    // (The sheets kept as they were written, not copied: megabytes for a large sheet.)
    drawn.cache = view::SheetCache::lending();
    let parted = std::rc::Rc::new(view::Parted::default());
    // Of a large sheet, the cells of the rows shown first; the others are given in part
    // ([`more_live`]) once the page is drawn.
    let si = (0..count).find(|&i| named(i) == first);
    let rows = si.and_then(|si| b.book.first_rows(si));
    let mut data = view::data_first(
        &mut b.book,
        name,
        Some(limits),
        None,
        Some(&mut drawn.cache),
        &first,
        &parted,
        rows.as_deref(),
    )
    .map_err(err)?;
    if let (Some(si), Some(rows)) = (si, &rows) {
        drawn.owed = rows_left(&mut b.book, si, rows, limits);
    }
    data["editable"] = true.into();
    data["host"] = "parent".into();
    view::put_functions(&mut data);
    data["iconSets"] = view::icon_sets();
    if excel == Some(true) {
        excel_data(&mut data, bytes);
    }
    // (What the page that draws it needs of the sheets, not to read megabytes of data again.
    // `later`: the sheet drawn first with some of its rows, the others given by `more_live`.)
    let later = !drawn.owed.is_empty();
    let index: Vec<Json> = data["sheets"]
        .as_array()
        .map(|list| {
            list.iter()
                .map(|s| {
                    let mut x = json!({ "name": s["name"], "visible": s["visible"], "pending": s["pending"] });
                    if later && s["name"].as_str() == Some(first.as_str()) {
                        x["later"] = true.into();
                    }
                    x
                })
                .collect()
        })
        .unwrap_or_default();
    let out = text(&data);
    drawn.cache.keep_lent(&mut data);
    drawn.cache.stop_lending();
    DRAWN.with(|d| *d.borrow_mut() = Some(drawn));
    PARTED.with(|p| *p.borrow_mut() = Some((bytes.to_vec(), parted)));
    keep_read(bytes, b);
    Ok(vec![out, text(&Json::Array(index))])
}

/// The cells of the sheet `si` of `b` that [`view_page_first`] left out, drawing only those of
/// the rows `rows` (first and last, in their order; [`book::Book::first_rows`]): the other rows
/// of its used range, as the page is given them ([`kept::Drawn::owed`]), at most `limits`.
fn rows_left(
    b: &mut book::Book,
    si: usize,
    rows: &[(u32, u32)],
    limits: (u32, u32),
) -> Vec<(usize, ras_workbook::RangeRef)> {
    use ras_workbook::{CellRef, RangeRef};
    let Some(used) = b.used_range(si) else {
        return Vec::new();
    };
    let (last, cols) = (
        used.end.row.min(limits.0.saturating_sub(1)),
        used.end.col.min(limits.1.saturating_sub(1)),
    );
    let mut out = Vec::new();
    let mut next = 0u32;
    let mut put = |from: u32, to: u32| {
        if from <= to && from <= last {
            out.push((
                si,
                RangeRef::new(CellRef::new(from, 0), CellRef::new(to.min(last), cols)),
            ));
        }
    };
    for &(from, to) in rows {
        if from > next {
            put(next, from - 1);
        }
        next = next.max(to.saturating_add(1));
    }
    put(next, last);
    out
}

/// The sheets `names` of the workbook [`view_page_first`] drew of the file `bytes`, as
/// `{ sheets, images, imagesFrom }` (the pictures they add to those given before). An error
/// when it drew another file since (the page is then drawn again whole).
#[wasm_bindgen(js_name = viewPageSheets)]
pub fn view_page_sheets(
    bytes: &[u8],
    names: Vec<String>,
    excel: Option<bool>,
) -> Result<String, JsError> {
    let parted = PARTED
        .with(|p| p.borrow_mut().take())
        .filter(|(b, _)| b.as_slice() == bytes);
    // (The workbook typed into since it was drawn: its sheets as they are now.)
    let mut live = LIVE
        .with(|l| l.borrow_mut().take())
        .filter(|l| l.base() == bytes);
    let read = match live {
        Some(_) => None,
        None => READ
            .with(|r| r.borrow_mut().take())
            .filter(|(b, _)| b.as_slice() == bytes),
    };
    let (Some((pb, parted)), true) = (parted, live.is_some() || read.is_some()) else {
        return Err(JsError::new("the workbook drawn changed"));
    };
    let limits = view_limits(excel);
    let key = drawn_key(limits, None);
    let mut drawn = DRAWN
        .with(|d| d.borrow_mut().take())
        .filter(|d| d.key == key && d.bytes.as_slice() == bytes);
    let mut read = read;
    let book = match (&mut live, &mut read) {
        (Some(l), _) => l.book(),
        (None, Some((_, kept))) => &mut kept.book,
        (None, None) => unreachable!(),
    };
    let out = view::sheets_part(
        book,
        Some(limits),
        None,
        drawn.as_mut().map(|d| &mut d.cache),
        &names,
        &parted,
    );
    if let Some(l) = &mut live {
        // (Drawing calculates nothing new: what it is told to have changed was drawn.)
        l.book().take_changes();
    }
    if drawn.is_some() {
        DRAWN.with(|d| *d.borrow_mut() = drawn);
    }
    PARTED.with(|p| *p.borrow_mut() = Some((pb, parted)));
    if live.is_some() {
        LIVE.with(|l| *l.borrow_mut() = live);
    }
    if read.is_some() {
        READ.with(|r| *r.borrow_mut() = read);
    }
    Ok(text(&out.map_err(err)?))
}

/// The pages of the sheets the page drew of the file `bytes` ([`view_page_first`],
/// [`view_page_sheets`], [`view_page_data`]) worked out again, after the page told the widths of
/// the fonts' digits ([`set_font_digits`]): `{ name: pages }`, which the page takes in place of
/// those it has (`{ type: "pages", pages }`) instead of being drawn again whole; the sheets it
/// reads later are drawn with them. An error when the sheets kept are of another file or were
/// drawn otherwise (the page is then drawn again whole).
#[wasm_bindgen(js_name = viewPagesAgain)]
pub fn view_pages_again(bytes: &[u8], excel: Option<bool>) -> Result<String, JsError> {
    let limits = view_limits(excel);
    let Some(mut drawn) = DRAWN
        .with(|d| d.borrow_mut().take())
        .filter(|d| d.bytes.as_slice() == bytes && d.limits == limits && d.controls.is_none())
    else {
        return Err(JsError::new("the workbook drawn changed"));
    };
    let mut live = LIVE
        .with(|l| l.borrow_mut().take())
        .filter(|l| l.base() == bytes);
    let mut read = match live {
        Some(_) => None,
        None => READ
            .with(|r| r.borrow_mut().take())
            .filter(|(b, _)| b.as_slice() == bytes),
    };
    let out = match (&mut live, &mut read) {
        (Some(l), _) => Some(view::pages_again(l.book(), &mut drawn.cache)),
        (None, Some((_, kept))) => Some(view::pages_again(&mut kept.book, &mut drawn.cache)),
        (None, None) => None,
    };
    if live.is_some() {
        LIVE.with(|l| *l.borrow_mut() = live);
    }
    if read.is_some() {
        READ.with(|r| *r.borrow_mut() = read);
    }
    let Some(Ok(out)) = out else {
        return Err(JsError::new("the workbook drawn changed"));
    };
    // (Its sheets are as drawn with the widths told now.)
    drawn.key = drawn_key(limits, None);
    DRAWN.with(|d| *d.borrow_mut() = Some(drawn));
    Ok(text(&out))
}

/// The page of the data [`view_page_data`] or [`view_run_data`] gave.
#[wasm_bindgen(js_name = viewPageOf)]
pub fn view_page_of(data: &str) -> Result<String, JsError> {
    // (Only the file's name is read of it: the data goes into the page as it is.)
    #[derive(serde::Deserialize)]
    struct Head {
        file: Option<String>,
    }
    let head: Head = serde_json::from_str(data).map_err(|e| err(e.to_string()))?;
    Ok(view::page_of_text(
        data,
        head.file.as_deref().unwrap_or("workbook"),
    ))
}

/// The page of the workbook file `file` ([`view_page_of`]) in two parts, before and after its
/// data, which goes in between as [`view::embedded`] gives it: RAS on web puts the data of a
/// workbook just read in itself, not copied here and read again (megabytes).
#[wasm_bindgen(js_name = viewPageParts)]
pub fn view_page_parts(file: &str) -> Vec<String> {
    let (head, tail) = view::page_parts(file);
    vec![head, tail]
}

/// The rows and columns of a sheet drawn at most: RAS on web's (`excel`) draws them as far as
/// they are seen, more of them.
fn view_limits(excel: Option<bool>) -> (u32, u32) {
    if excel == Some(true) {
        (book::WEB_ROWS, book::WEB_COLS)
    } else {
        (book::VIEW_ROWS, book::VIEW_COLS)
    }
}

fn view_page_json(
    bytes: &[u8],
    name: &str,
    before: Option<Vec<u8>>,
    before_name: &str,
    editable: bool,
    excel: Option<bool>,
) -> Result<Json, JsError> {
    // (The page that edits the workbook: RAND, NOW and the like as the file has them, as
    // `ras book view --editable` shows them.)
    let mut b = if editable {
        saved_book(bytes)?
    } else {
        Kept::of(book::Book::open_bytes_as(bytes, true).map_err(err)?)
    };
    let changes = match before {
        Some(old) => Some(diff::diff(&mut open(&old)?, &mut b.book).map_err(err)?),
        None => None,
    };
    let compared = changes.is_some();
    let mut data = match changes {
        None if editable => data_drawn(&mut b.book, name, bytes, view_limits(excel), None)?,
        _ => view::data(
            &mut b.book,
            name,
            Some(view_limits(excel)),
            changes.as_ref().map(|d| (before_name, d)),
        )
        .map_err(err)?,
    };
    if editable {
        data["editable"] = true.into();
        data["host"] = "parent".into();
        // For the completion of formulas typed into the cells.
        view::put_functions(&mut data);
        // For the menu and the dialogs of conditional formats.
        data["iconSets"] = view::icon_sets();
    }
    // (A workbook compared with another: its differences are exported by the page that holds
    // it, asked with `{ type: "exportDiff", format }`.)
    if compared {
        data["host"] = "parent".into();
    }
    if excel == Some(true) {
        excel_data(&mut data, bytes);
    }
    if editable {
        keep_read(bytes, b);
    }
    Ok(data)
}

/// What the page of RAS on web draws as Excel draws it (`excel`): the hidden sheets without
/// their tabs, the keys and the files dropped told to the host, the workbook's own ribbon
/// (`customUI`: its XML, read from `file`).
fn excel_data(data: &mut Json, file: &[u8]) {
    data["excel"] = true.into();
    if let Ok(Some(xml)) = ras_ovba::workbook_custom_ui_bytes(file) {
        data["customUI"] = xml.into();
    }
}

/// The page of the run mode (`ras book view --editable --run`): the project's workbook as the
/// program left it (`bytes`), drawn with the drawings of the workbook file (`drawings`) and the
/// controls in the state the program gave them (`controls`, JSON as `Book.controls` gives it),
/// at the sheet `sheet` (its code name or name) when given. `run`: false draws it in the edit
/// mode (the design mode of RAS on web, where the program keeps running); true or not given, in
/// the run mode. `excel`: as [`view_page`]'s.
#[wasm_bindgen(js_name = viewRunPage)]
pub fn view_run_page(
    bytes: &[u8],
    name: &str,
    drawings: &[u8],
    sheet: Option<String>,
    controls: Option<String>,
    run: Option<bool>,
    excel: Option<bool>,
) -> Result<String, JsError> {
    let data = view_run_json(bytes, name, drawings, sheet, controls, run, excel)?;
    Ok(view::page(&data))
}

/// What [`view_run_page`] draws, as JSON (as [`view_page_data`]'s).
#[wasm_bindgen(js_name = viewRunData)]
pub fn view_run_data(
    bytes: &[u8],
    name: &str,
    drawings: &[u8],
    sheet: Option<String>,
    controls: Option<String>,
    run: Option<bool>,
    excel: Option<bool>,
) -> Result<String, JsError> {
    let data = view_run_json(bytes, name, drawings, sheet, controls, run, excel)?;
    Ok(text(&data))
}

fn view_run_json(
    bytes: &[u8],
    name: &str,
    drawings: &[u8],
    sheet: Option<String>,
    controls: Option<String>,
    run: Option<bool>,
    excel: Option<bool>,
) -> Result<Json, JsError> {
    let mut kept = saved_book(bytes)?;
    let b = &mut kept.book;
    let controls = controls_json(controls)?;
    let focus = focus_of(b, sheet);
    // (The sheets the program changed the objects of, which the stand-in tells with the values
    // of the controls: drawn from this workbook, read from what the program's wrote.)
    view::mark_edited(b, controls.as_ref());
    // (The sheets of the program's workbook taken again only when it is also the file the
    // drawings are read from: the file of an edit made on the page, and the program changed
    // none of its objects: `data_with` draws them as it left them.)
    let edited = !b.objects_edited().is_empty();
    let mut data = if bytes == drawings && !edited {
        data_drawn(b, name, bytes, view_limits(excel), controls.as_ref())?
    } else {
        view::data_with(b, name, Some(view_limits(excel)), None, controls.as_ref()).map_err(err)?
    };
    run_data(&mut data, focus, run, excel, drawings);
    keep_read(bytes, kept);
    Ok(data)
}

/// The sheets whose controls are in another state in `now` than in `was` (JSON, as
/// `Book.controls` gives it: by sheet name).
fn controls_changed(was: Option<&Json>, now: Option<&Json>) -> Vec<String> {
    let empty = serde_json::Map::new();
    let was = was.and_then(Json::as_object).unwrap_or(&empty);
    let now = now.and_then(Json::as_object).unwrap_or(&empty);
    let mut out: Vec<String> = Vec::new();
    for name in was.keys().chain(now.keys()) {
        if name == view::EDITS_KEY {
            // The program's edits of the objects: the sheets whose edits are others.
            let of = |m: &serde_json::Map<String, Json>, sheet: &str| -> Vec<Json> {
                m.get(view::EDITS_KEY)
                    .and_then(Json::as_array)
                    .map(|a| a.iter().filter(|e| e["sheet"] == sheet).cloned().collect())
                    .unwrap_or_default()
            };
            let sheets = |m: &serde_json::Map<String, Json>| -> Vec<String> {
                m.get(view::EDITS_KEY)
                    .and_then(Json::as_array)
                    .map(|a| {
                        a.iter()
                            .filter_map(|e| e["sheet"].as_str().map(str::to_string))
                            .collect()
                    })
                    .unwrap_or_default()
            };
            for sheet in sheets(was).into_iter().chain(sheets(now)) {
                if of(was, &sheet) != of(now, &sheet) && !out.contains(&sheet) {
                    out.push(sheet);
                }
            }
            continue;
        }
        if was.get(name) != now.get(name) && !out.contains(name) {
            out.push(name.clone());
        }
    }
    out
}

/// The state of the controls a program gave (JSON, as `Book.controls` gives it).
fn controls_json(controls: Option<String>) -> Result<Option<Json>, JsError> {
    match controls {
        Some(t) => Ok(Some(
            serde_json::from_str(&t).map_err(|e| err(e.to_string()))?,
        )),
        None => Ok(None),
    }
}

/// The name of the sheet `sheet` names (by its code name, else by its name).
fn sheet_named(b: &book::Book, wanted: &str) -> Option<usize> {
    let count = b.sheet_count();
    let by_code = (0..count).find(|&si| {
        b.code_name(si)
            .is_some_and(|c| c.eq_ignore_ascii_case(wanted))
    });
    by_code.or_else(|| {
        (0..count).find(|&si| {
            b.sheet_name(si)
                .is_some_and(|n| n.eq_ignore_ascii_case(wanted))
        })
    })
}

/// The sheet the page of the run mode shows: `sheet` (its code name or name), by its name.
fn focus_of(b: &book::Book, sheet: Option<String>) -> Option<String> {
    let si = sheet_named(b, &sheet?)?;
    b.sheet_name(si).map(str::to_string)
}

/// What the page of the run mode is given besides the workbook's sheets.
fn run_data(
    data: &mut Json,
    focus: Option<String>,
    run: Option<bool>,
    excel: Option<bool>,
    drawings: &[u8],
) {
    if let Some(focus) = focus {
        data["active"] = focus.into();
        data["focus"] = true.into();
    }
    data["editable"] = true.into();
    data["host"] = "parent".into();
    view::put_functions(data);
    data["iconSets"] = view::icon_sets();
    data["run"] = run.unwrap_or(true).into();
    if excel == Some(true) {
        excel_data(data, drawings);
    }
}

/// `ras book edit`: the bytes of the workbook with the edits the page posted (JSON: one edit or
/// an array of them; those that name no sheet are of the first sheet), made on its model and
/// written by it.
#[wasm_bindgen(js_name = editBook)]
pub fn edit_book(bytes: &[u8], ops: &str) -> Result<Vec<u8>, JsError> {
    let first = first_sheet(bytes)?;
    let json: Json = serde_json::from_str(ops).map_err(|e| {
        err(trf!(
            "編集の JSON を読み取れません: {e}",
            "Cannot read the JSON of the edits: {e}"
        ))
    })?;
    let ops = ras_workbook::patch::parse_ops(&json, first.as_deref()).map_err(err)?;
    // (What an edit before left to drop, if the page did not have the time.)
    ras_workbook::patch::release_garbage();
    let mut kept = saved_book(bytes)?;
    // (Refused, the workbook is as it was: kept for the next edit.)
    if let Err(e) = Editing::new().edit(&mut kept.book, &ops) {
        keep_read(bytes, kept);
        return Err(err(e));
    }
    let out = kept.book.to_bytes().map_err(err)?;
    // (Writing calculates and stores: nothing of it is a change to draw.)
    kept.book.take_changes();
    // (The next edit or drawing of the file it made: of this workbook.)
    keep_read(&out, kept);
    Ok(out)
}

/// The formula bar's debugging: the values of `exprs` (a JSON array of formulas) as if they were
/// in the cell `at` of `sheet`, as JSON (`ras_workbook::formula_debug::values`), of the workbook
/// of the file `bytes` (the one edited in place, when it is of that file).
#[wasm_bindgen(js_name = debugFormula)]
pub fn debug_formula(bytes: &[u8], sheet: &str, at: &str, exprs: &str) -> Result<String, JsError> {
    let exprs: Vec<String> = serde_json::from_str(exprs).map_err(|e| {
        err(trf!(
            "数式の JSON を読み取れません: {e}",
            "Cannot read the JSON of the formulas: {e}"
        ))
    })?;
    let mut live = live_of(bytes)?;
    let out = ras_workbook::formula_debug::values(live.book(), sheet, at, &exprs);
    LIVE.with(|l| *l.borrow_mut() = Some(live));
    Ok(out.map_err(err)?.to_string())
}

/// The first worksheet's name, from the workbook's list (not the whole workbook read): the
/// sheet of the edits that name none.
fn first_sheet(bytes: &[u8]) -> Result<Option<String>, JsError> {
    Ok(match ras_ovba::workbook_sheets_bytes(bytes.to_vec()) {
        Ok(list) => list.into_iter().find(|s| s.worksheet).map(|s| s.name),
        Err(_) => open(bytes)?.sheet_name(0).map(str::to_string),
    })
}

thread_local! {
    /// The workbook drawn or edited last (with the values its file has), and its file: the next edit of
    /// the file edits it.
    static READ: std::cell::RefCell<Option<(Vec<u8>, Kept)>> = const { std::cell::RefCell::new(None) };
    /// The sheets of the workbook drawn last, for drawing it again after an edit.
    static DRAWN: std::cell::RefCell<Option<Drawn>> = const { std::cell::RefCell::new(None) };
    /// The file drawn first in part ([`view_page_first`]), and what its parts share.
    static PARTED: std::cell::RefCell<Option<(Vec<u8>, std::rc::Rc<view::Parted>)>> = const { std::cell::RefCell::new(None) };
    /// The workbook edited in place ([`edit_live`]): kept open with what was edited since its
    /// file was read, which is written only when the file is needed ([`live_bytes`]).
    static LIVE: std::cell::RefCell<Option<Live>> = const { std::cell::RefCell::new(None) };
    /// What to undo (and to make again) the edits of [`LIVE`] with, by the numbers the page
    /// was given.
    static UNDOS: std::cell::RefCell<(u32, std::collections::HashMap<u32, Undo>)> = std::cell::RefCell::new((0, std::collections::HashMap::new()));
}

thread_local! {
    /// The workbook read ahead of the program that opens it ([`read_ahead`]), and its file:
    /// [`Book::from_bytes`] of the same file takes it.
    static AHEAD: std::cell::RefCell<Option<Ahead>> = const { std::cell::RefCell::new(None) };
}

/// A workbook read ahead ([`read_ahead`]): its file, and its sheets as its page was given them
/// when they were drawn ahead too ([`draw_ahead`]).
struct Ahead {
    bytes: Vec<u8>,
    book: book::Book,
    drawn: Option<Drawn>,
}

/// Reads the workbook of the file `bytes` ahead of the program that opens it: RAS on web's
/// worker of the macros, as the workbook is shown, before its macros are enabled (a second for a
/// large workbook). The next [`Book::from_bytes`] of the same file takes it.
#[wasm_bindgen(js_name = readAhead)]
pub fn read_ahead(bytes: &[u8]) -> Result<(), JsError> {
    let book = book::Book::open_bytes(bytes).map_err(err)?;
    AHEAD.with(|a| {
        *a.borrow_mut() = Some(Ahead {
            bytes: bytes.to_vec(),
            book,
            drawn: None,
        });
    });
    Ok(())
}

/// The sheets of [`view_page_first`]'s data still to be read (`pending`), in the order the
/// page reads them: the visible ones first, in the order of their tabs.
fn pending_order(data: &Json) -> Vec<String> {
    let sheets = data["sheets"].as_array().map(Vec::as_slice).unwrap_or(&[]);
    let pending = |visible: bool| {
        sheets
            .iter()
            .filter(move |s| s["pending"] == true && (s["visible"] == "visible") == visible)
            .filter_map(|s| s["name"].as_str().map(str::to_string))
    };
    pending(true).chain(pending(false)).collect()
}

/// Draws the workbook read ahead ([`read_ahead`]) as the page drew it of the same file
/// ([`view_page_first`] of its first sheet, then [`view_page_sheets`] of the others in the
/// page's order), for the program that opens it ([`Book::from_bytes`]) to give the page only
/// what it changes of it ([`Book::view_changes`]) instead of the whole workbook again: the
/// print of what was drawn ([`Book::view_print`]), which is that of the page's
/// ([`view_print`]) when both drew the same. None when no workbook was read ahead.
#[wasm_bindgen(js_name = drawAhead)]
pub fn draw_ahead(name: &str, excel: Option<bool>) -> Result<Option<String>, JsError> {
    let Some(mut ahead) = AHEAD.with(|a| a.borrow_mut().take()) else {
        return Ok(None);
    };
    let limits = view_limits(excel);
    let drawn = (|| -> Result<Drawn, String> {
        let b = &mut ahead.book;
        let count = b.sheet_count();
        let named = |i: usize| b.sheet_name(i).unwrap_or_default().to_string();
        let first = (0..count)
            .find(|&i| b.visible(i) == -1)
            .map(named)
            .unwrap_or_else(|| named(0));
        let mut drawn = Drawn::new(&ahead.bytes, limits, None);
        drawn.cache = view::SheetCache::lending();
        let parted = std::rc::Rc::new(view::Parted::default());
        let mut data = view::data_first(
            b,
            name,
            Some(limits),
            None,
            Some(&mut drawn.cache),
            &first,
            &parted,
            None,
        )?;
        let rest = pending_order(&data);
        drawn.cache.keep_lent(&mut data);
        drawn.cache.stop_lending();
        for sheet in rest {
            view::sheets_part(
                b,
                Some(limits),
                None,
                Some(&mut drawn.cache),
                &[sheet],
                &parted,
            )?;
        }
        Ok(drawn)
    })();
    let print = drawn.as_ref().ok().map(drawn_print);
    ahead.drawn = drawn.ok();
    AHEAD.with(|a| *a.borrow_mut() = Some(ahead));
    Ok(print)
}

/// The print of the sheets `d` holds as a page was given them (what they were drawn with, and
/// [`view::SheetCache::print`]).
fn drawn_print(d: &Drawn) -> String {
    format!("{}\n{}", d.key, d.cache.print())
}

/// The print of the sheets the page drew of the file `bytes` ([`view_page_first`],
/// [`view_page_sheets`]), as it has them now; None when the sheets kept are of another file.
/// The macros' worker that drew the same ahead ([`draw_ahead`]) has the same print.
#[wasm_bindgen(js_name = viewPrint)]
pub fn view_print(bytes: &[u8]) -> Option<String> {
    DRAWN.with(|d| {
        d.borrow()
            .as_ref()
            .filter(|d| d.bytes.as_slice() == bytes && d.controls.is_none())
            .map(drawn_print)
    })
}

thread_local! {
    /// The workbook to draw again that [`edit_live`] or [`undo_live`] answered with last, until
    /// the page takes it ([`take_live_data`]).
    static LIVE_DATA: std::cell::RefCell<Option<String>> = const { std::cell::RefCell::new(None) };
}

/// The workbook to draw again (as [`view_page_data`] gives it) after the edit [`edit_live`] or
/// [`undo_live`] answered `"data": true` for.
#[wasm_bindgen(js_name = takeLiveData)]
pub fn take_live_data() -> Option<String> {
    LIVE_DATA.with(|d| d.borrow_mut().take())
}

/// The code names of the sheets of the workbook of the file `bytes`, in their order, as a JSON
/// array (null for a sheet without one): of the workbook kept open of the file when there is
/// one (the one drawn, the one typed into), which is not read again for it.
#[wasm_bindgen(js_name = sheetCodeNames)]
pub fn sheet_code_names(bytes: &[u8]) -> Result<String, JsError> {
    let names = |b: &book::Book| -> String {
        json!(
            (0..b.sheet_count())
                .map(|si| b.code_name(si))
                .collect::<Vec<_>>()
        )
        .to_string()
    };
    let live = LIVE.with(|l| {
        l.borrow_mut()
            .as_mut()
            .filter(|l| l.base() == bytes)
            .map(|l| names(l.book()))
    });
    if let Some(out) = live {
        return Ok(out);
    }
    let read = READ.with(|r| {
        r.borrow()
            .as_ref()
            .filter(|(of, _)| of.as_slice() == bytes)
            .map(|(_, k)| names(&k.book))
    });
    if let Some(out) = read {
        return Ok(out);
    }
    Ok(names(&open(bytes)?))
}

/// The steps to undo kept at most (the page keeps 50 of each kind: twice that, and those it
/// forgot to tell).
const UNDOS_KEPT: usize = 200;

/// Keeps `undo` under a number for the page to undo with.
fn keep_undo(undo: Undo) -> u32 {
    UNDOS.with(|u| {
        let mut u = u.borrow_mut();
        u.0 += 1;
        let id = u.0;
        u.1.insert(id, undo);
        if u.1.len() > UNDOS_KEPT
            && let Some(oldest) = u.1.keys().min().copied()
        {
            u.1.remove(&oldest);
        }
        id
    })
}

/// The workbook kept open for typing, when it is that of the file `bytes` and nothing was
/// typed since the file was read or written: taken to be edited as a file is.
fn live_closed(bytes: &[u8]) -> Option<Kept> {
    let live = LIVE.with(|l| l.borrow_mut().take())?;
    if live.base() == bytes && !live.dirty() {
        return Some(live.close().1);
    }
    if live.base() == bytes {
        // (Typed into and not written: the page asks for its file first. Kept.)
        LIVE.with(|l| *l.borrow_mut() = Some(live));
        return None;
    }
    // Of another file (the page went back to an earlier one, opened another): no longer needed.
    ras_workbook::patch::release_later(live.close().1.book);
    None
}

/// [`LIVE`] for the file `bytes`: the one there is, else made of the workbook drawn of the file
/// (read now when there is none).
fn live_of(bytes: &[u8]) -> Result<Live, JsError> {
    if let Some(live) = LIVE.with(|l| l.borrow_mut().take()) {
        if live.base() == bytes {
            return Ok(live);
        }
        ras_workbook::patch::release_later(live.close().1.book);
    }
    let read = READ
        .with(|r| r.borrow_mut().take())
        .filter(|(b, _)| b.as_slice() == bytes);
    Ok(match read {
        Some((base, kept)) => Live::new(base, kept),
        None => Live::new(bytes.to_vec(), saved_book(bytes)?),
    })
}

/// What the page draws of an edit made on `live` that changed `changes`: `{ patch }` (the
/// cells that changed, [`Drawn::patch`]) when the sheets drawn can be drawn again in part, else
/// `{ data: true }`, the workbook (as [`view_page_data`] gives it) being kept for
/// [`take_live_data`]. `near`: the rows the page shows with their cells, what changed far from
/// them being left for [`more_live`] when it is much ([`Drawn::patch_near`]).
fn live_drawn(
    live: &mut Live,
    name: &str,
    excel: Option<bool>,
    changes: ras_workbook::book::live::Changes,
    near: Option<&kept::Near>,
) -> Result<Json, JsError> {
    live_drawn_as(live, name, excel, changes, false, near)
}

/// [`live_drawn`] of at most `most` of the cells the page was not given yet
/// ([`kept::Drawn::patch_owed`]).
fn live_owed(live: &mut Live, name: &str, excel: Option<bool>, most: u64) -> Result<Json, JsError> {
    let limits = view_limits(excel);
    let key = drawn_key(limits, None);
    let base = live.base().to_vec();
    let Some(mut drawn) = DRAWN
        .with(|d| d.borrow_mut().take())
        .filter(|d| d.key == key && d.bytes == base)
    else {
        return live_drawn(live, name, excel, Default::default(), None);
    };
    let out = match drawn.patch_owed(live.book(), limits, most) {
        Ok(Some(patch)) => {
            drawn.cache.reuse.clear();
            DRAWN.with(|d| *d.borrow_mut() = Some(drawn));
            return Ok(json!({ "patch": patch }));
        }
        Ok(None) => Ok(()),
        Err(e) => Err(e),
    };
    DRAWN.with(|d| *d.borrow_mut() = Some(drawn));
    out?;
    // (Given whole: with the cells left.)
    live_drawn_as(live, name, excel, Default::default(), true, None)
}

/// [`live_drawn`]; `whole`: never in part (the sheets drawn that are no longer kept are drawn
/// again whole, the others taken as they were drawn).
fn live_drawn_as(
    live: &mut Live,
    name: &str,
    excel: Option<bool>,
    changes: ras_workbook::book::live::Changes,
    whole: bool,
    near: Option<&kept::Near>,
) -> Result<Json, JsError> {
    let limits = view_limits(excel);
    let key = drawn_key(limits, None);
    let base = live.base().to_vec();
    let drawn = DRAWN
        .with(|d| d.borrow_mut().take())
        .filter(|d| d.key == key && d.bytes == base);
    let mut out = json!({});
    let mut drawn = match drawn {
        Some(mut drawn) if whole => {
            out["data"] = drawn.data(live.book(), name, None, changes)?;
            drawn
        }
        Some(mut drawn) => {
            match drawn.patch_near(live.book(), limits, changes, near)? {
                Some(patch) => out["patch"] = patch,
                None => out["data"] = drawn.data(live.book(), name, None, Default::default())?,
            }
            drawn
        }
        None => {
            let mut drawn = Drawn::new(&base, limits, None);
            out["data"] = view::data_cached(
                live.book(),
                name,
                Some(limits),
                None,
                None,
                Some(&mut drawn.cache),
            )
            .map_err(err)?;
            // (Drawing calculated nothing that was not drawn.)
            live.book().take_changes();
            drawn
        }
    };
    if let Some(mut data) = out.get_mut("data").map(Json::take) {
        data["editable"] = true.into();
        data["host"] = "parent".into();
        view::put_functions(&mut data);
        data["iconSets"] = view::icon_sets();
        if excel == Some(true) {
            excel_data(&mut data, &base);
        }
        // (Drawn whole: no sheet is left to be given in part.)
        PARTED.with(|p| *p.borrow_mut() = None);
        // (Large: taken apart from the answer, which the page reads as JSON.)
        LIVE_DATA.with(|d| *d.borrow_mut() = Some(text(&data)));
        out["data"] = true.into();
    }
    drawn.cache.reuse.clear();
    DRAWN.with(|d| *d.borrow_mut() = Some(drawn));
    Ok(out)
}

/// The edits the page made of the workbook of the file `bytes` (`ops`: the edits it posted, as
/// [`edit_book`] takes them), made on the workbook kept open and not on its file: an edit of a
/// large workbook does not read and write all of it. Gives JSON `{ "live": true, "undo": 3,
/// "patch": { … } }` or `{ …, "data": true }`: `undo` is the number to undo it with
/// ([`undo_live`]); `patch` what changed of the sheets drawn, which the page draws again in
/// part (`{ type: "patch", patch }`); with `data`, that cannot be, and [`take_live_data`]
/// gives the workbook to draw again (as [`view_page_data`] gives it). An edit refused (an
/// input rule, one that cannot be read) throws, having changed nothing. (With many cells of a
/// sheet in `patch`, their text comes on a line of its own after the JSON: [`patch_text`].)
///
/// `near` tells the rows the page shows with their cells (`{ "sheet": "Sheet1", "rows": [[0,
/// 127]] }`, first and last, in their order): when the edit changed many cells far from them
/// (a formula thousands of others read), `patch` has those near them alone and `"more": true`,
/// and [`more_live`] gives the others, which the page asks for once it has drawn these.
///
/// The file is `bytes` until [`live_bytes`] writes what was edited: every other function given
/// the file is to be given that one.
#[wasm_bindgen(js_name = editLive)]
pub fn edit_live(
    bytes: &[u8],
    ops: &str,
    name: &str,
    excel: Option<bool>,
    near: Option<String>,
) -> Result<String, JsError> {
    let near = near.as_deref().and_then(kept::Near::parse);
    ras_workbook::patch::release_garbage();
    let mut live = live_of(bytes)?;
    // (The sheet of the edits that name none: the first one, as the workbook has it now.)
    let first = live.book().sheet_name(0).map(str::to_string);
    let made = kept::parse(ops, first.as_deref())
        .and_then(|ops| kept::edit(&mut live, &ops))
        .and_then(|(undo, changes)| {
            let mut out = live_drawn(&mut live, name, excel, changes, near.as_ref())?;
            out["live"] = true.into();
            out["undo"] = undo.into();
            Ok(out)
        });
    LIVE.with(|l| *l.borrow_mut() = Some(live));
    Ok(patch_text(made?, Some("patch")))
}

/// Undoes the edit [`edit_live`] gave the number `undo` for (or makes again the one
/// [`undo_live`] gave it for): as [`edit_live`] answers, `undo` being the number to make it
/// again with (to undo it again with). The edits are undone from the last one, and made again
/// in their order.
#[wasm_bindgen(js_name = undoLive)]
pub fn undo_live(
    bytes: &[u8],
    undo: u32,
    name: &str,
    excel: Option<bool>,
    near: Option<String>,
) -> Result<String, JsError> {
    let near = near.as_deref().and_then(kept::Near::parse);
    let mut live = live_of(bytes)?;
    let out = kept::undo(&mut live, undo).and_then(|(again, changes)| {
        let mut out = live_drawn(&mut live, name, excel, changes, near.as_ref())?;
        out["live"] = true.into();
        out["undo"] = again.into();
        Ok(out)
    });
    LIVE.with(|l| *l.borrow_mut() = Some(live));
    Ok(patch_text(out?, Some("patch")))
}

/// The cells an edit or a step undone changed that the page was not given yet (a patch with
/// `"more": true`, [`edit_live`]), and those of the rows of a large sheet [`view_page_first`]
/// left out (`later` in its index): as [`edit_live`] answers without `undo`, the patch having
/// `"rest": true` (nothing was edited: the page takes the cells as it is, whatever it is
/// doing). None when it was given them all (with what changed after them).
///
/// `most`: at most so many cells (as places, rows by columns: the rows of them in their order),
/// the patch then having `"more": true` when some are left, which a later call gives.
#[wasm_bindgen(js_name = moreLive)]
pub fn more_live(
    bytes: &[u8],
    name: &str,
    excel: Option<bool>,
    most: Option<u32>,
) -> Result<Option<String>, JsError> {
    let owed = DRAWN.with(|d| {
        d.borrow()
            .as_ref()
            .is_some_and(|d| d.bytes == bytes && !d.owed.is_empty())
    });
    // (The workbook kept open, else the one read as it was drawn, which is kept open now.)
    let kept = LIVE.with(|l| l.borrow().as_ref().is_some_and(|l| l.base() == bytes))
        || READ.with(|r| {
            r.borrow()
                .as_ref()
                .is_some_and(|(b, _)| b.as_slice() == bytes)
        });
    if !owed || !kept {
        return Ok(None);
    }
    let mut live = live_of(bytes)?;
    let out = match most {
        Some(most) => live_owed(&mut live, name, excel, u64::from(most)),
        None => live_drawn(&mut live, name, excel, Default::default(), None),
    };
    LIVE.with(|l| *l.borrow_mut() = Some(live));
    let mut out = out?;
    out["live"] = true.into();
    if let Some(patch) = out.get_mut("patch") {
        patch["rest"] = true.into();
    }
    Ok(Some(patch_text(out, Some("patch"))))
}

/// Learns what at most `most` formulas with INDIRECT, OFFSET and the like of the workbook of
/// the file `bytes` read, when it is kept open (the one drawn, the one edited): the number still
/// to learn (0 when none is kept). The page calls it while it is idle after drawing a workbook,
/// so that its first edit does not calculate them all ([`book::Book::learn_pending`]).
#[wasm_bindgen(js_name = learnLive)]
pub fn learn_live(bytes: &[u8], most: u32) -> u32 {
    let most = most as usize;
    let live = LIVE.with(|l| {
        l.borrow_mut()
            .as_mut()
            .filter(|l| l.base() == bytes)
            .map(|l| l.book().learn_pending(most))
    });
    let left = live.or_else(|| {
        READ.with(|r| {
            r.borrow_mut()
                .as_mut()
                .filter(|(b, _)| b.as_slice() == bytes)
                .map(|(_, k)| k.book.learn_pending(most))
        })
    });
    u32::try_from(left.unwrap_or(0)).unwrap_or(u32::MAX)
}

/// Forgets the steps to undo `undos` (the page no longer keeps them).
#[wasm_bindgen(js_name = forgetLive)]
pub fn forget_live(undos: Vec<u32>) {
    UNDOS.with(|u| {
        let mut u = u.borrow_mut();
        for id in &undos {
            u.1.remove(id);
        }
    });
}

/// The file of the workbook kept open ([`edit_live`]) with what was edited since `bytes` was
/// read, written by its model: `bytes` when nothing was. The file given is the workbook's from
/// then on.
#[wasm_bindgen(js_name = liveBytes)]
pub fn live_bytes(bytes: &[u8]) -> Result<Vec<u8>, JsError> {
    let Some(mut live) = LIVE
        .with(|l| l.borrow_mut().take())
        .filter(|l| l.base() == bytes)
    else {
        return Ok(bytes.to_vec());
    };
    let out = live.write().map_err(err);
    LIVE.with(|l| *l.borrow_mut() = Some(live));
    let out = out?;
    // What was drawn of the workbook is drawn of this file.
    DRAWN.with(|d| {
        if let Some(d) = d.borrow_mut().as_mut().filter(|d| d.bytes == bytes) {
            d.bytes = out.clone();
        }
    });
    PARTED.with(|p| {
        if let Some(p) = p.borrow_mut().as_mut().filter(|p| p.0 == bytes) {
            p.0 = out.clone();
        }
    });
    Ok(out)
}

/// `view::data_with` of the page drawn after an edit: the sheets the edit left as they were
/// taken from those drawn before (when `bytes` is the file the edit made of it).
fn data_drawn(
    b: &mut book::Book,
    name: &str,
    bytes: &[u8],
    limits: (u32, u32),
    controls: Option<&Json>,
) -> Result<Json, JsError> {
    let key = drawn_key(limits, controls);
    let mut drawn = DRAWN
        .with(|d| d.borrow_mut().take())
        .filter(|d| d.key == key && d.bytes.as_slice() == bytes)
        .unwrap_or_else(|| Drawn::new(bytes, limits, controls));
    drawn.cache.reuse = drawn.cache.sheets.keys().cloned().collect();
    let data = view::data_cached(
        b,
        name,
        Some(limits),
        None,
        controls,
        Some(&mut drawn.cache),
    )
    .map_err(err)?;
    DRAWN.with(|d| *d.borrow_mut() = Some(drawn));
    Ok(data)
}

/// Keeps `b`, the workbook of the file `bytes` just drawn, for the next edit of the file.
fn keep_read(bytes: &[u8], b: Kept) {
    READ.with(|r| {
        let mut r = r.borrow_mut();
        // (The bytes of the file kept before, when they are the same: not copied again.)
        let bytes = match r.take() {
            Some((was, old)) => {
                ras_workbook::patch::release_later(old.book);
                if was.as_slice() == bytes {
                    was
                } else {
                    bytes.to_vec()
                }
            }
            None => bytes.to_vec(),
        };
        *r = Some((bytes, b));
    });
}

/// The workbook of the file `bytes` with the values it has (`Book::open_bytes_as(bytes, false)`):
/// the one kept open of it ([`edit_book`], the one drawn, the one typed into with nothing typed
/// since its file was written), else read now.
fn saved_book(bytes: &[u8]) -> Result<Kept, JsError> {
    if let Some(k) = live_closed(bytes) {
        return Ok(k);
    }
    if let Some((_, k)) = READ
        .with(|r| r.borrow_mut().take())
        .filter(|(b, _)| b.as_slice() == bytes)
    {
        return Ok(k);
    }
    // (The workbook typed into is of this file, with what was typed not written: the caller
    // was to ask for its file first. Read again.)
    Ok(Kept::of(
        book::Book::open_bytes_as(bytes, false).map_err(err)?,
    ))
}

/// Drops what the last edit no longer needs (the workbooks it was done with): the page calls it
/// once the workbook edited is drawn, so that this does not delay the drawing.
#[wasm_bindgen]
pub fn release() {
    ras_workbook::patch::release_garbage();
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn leaves_out_the_warnings_of_the_bundled_libraries() {
        // The dialog library warns of members its type definitions lack: not the project's.
        let out: Json = serde_json::from_str(&compile(
            &json!({
                "files": [{ "path": "src/main.ras", "text": "import { choose } from \"dialog\";\nexport function f() {\n    debug.print(choose(\"x\", [\"a\", \"b\"]));\n}\n" }],
                "toml": "[project]\nname = \"P\"\n",
                "sheets": ["Sheet1"],
                "js": true,
            })
            .to_string(),
        ))
        .unwrap();
        assert_eq!(out["diagnostics"], json!([]), "{out}");
    }

    #[test]
    fn compiles_a_project_in_memory() {
        let out: Json = serde_json::from_str(&compile(
            &json!({
                "files": [{ "path": "src/main.ras", "text": "export function hello() {\n    debug.print(\"hi\");\n}\n" }],
                "toml": "[project]\nname = \"Playground\"\n",
                "sheets": ["Sheet1"],
                "js": true,
            })
            .to_string(),
        ))
        .unwrap();
        assert_eq!(out["error"], Json::Null);
        let errors: Vec<&Json> = out["diagnostics"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|d| d["severity"] == "error")
            .collect();
        assert!(errors.is_empty(), "{errors:?}");
        let vba = out["vba"].as_array().unwrap();
        assert!(
            vba.iter()
                .any(|f| f["text"].as_str().unwrap().contains("Public Sub hello()")),
            "{vba:?}"
        );
        let js = out["js"].as_array().unwrap();
        assert!(js.iter().any(|f| f["path"] == "ras-main.js"));
        assert!(
            out["entries"]
                .as_array()
                .unwrap()
                .contains(&json!("Main.hello"))
        );
    }

    #[test]
    fn draws_the_sheets_in_parts_as_whole() {
        use ras_workbook::RangeRef;
        let mut b = book::Book::new_book();
        for (i, name) in ["B", "C"].iter().enumerate() {
            b.add_sheet(i + 1, Some(name)).unwrap();
        }
        for si in 0..3 {
            let rows: Vec<Vec<book::Val>> = (0..40)
                .map(|r| {
                    vec![
                        book::Val::Num((r * (si + 1)) as f64),
                        book::Val::Text(format!("s{si}r{r}")),
                    ]
                })
                .collect();
            b.set_values(si, RangeRef::parse("A1:B40").unwrap(), &rows)
                .unwrap();
        }
        let bytes = b.to_bytes().unwrap();
        let whole: Json = serde_json::from_str(
            &view_page_data(&bytes, "b.xlsx", None, "", true, Some(true)).unwrap_or_default(),
        )
        .unwrap();
        let [data, index] = <[String; 2]>::try_from(
            view_page_first(&bytes, "b.xlsx", Some(true), None).unwrap_or_default(),
        )
        .unwrap();
        let first: Json = serde_json::from_str(&data).unwrap();
        let sheets = first["sheets"].as_array().unwrap();
        // (With the index of its sheets, which the page's host reads instead of the data.)
        let index: Json = serde_json::from_str(&index).unwrap();
        assert_eq!(
            index,
            json!([
                { "name": sheets[0]["name"], "visible": sheets[0]["visible"], "pending": null },
                { "name": "B", "visible": sheets[1]["visible"], "pending": true },
                { "name": "C", "visible": sheets[2]["visible"], "pending": true },
            ])
        );
        assert_eq!(sheets.len(), 3);
        // The first visible sheet with its cells, the others to come.
        assert_eq!(sheets[0], whole["sheets"][0]);
        assert!(sheets[1]["pending"] == true && sheets[2]["pending"] == true);
        assert_eq!(sheets[1]["name"], "B");
        for (i, name) in ["B", "C"].iter().enumerate() {
            let part: Json = serde_json::from_str(
                &view_page_sheets(&bytes, vec![name.to_string()], Some(true)).unwrap_or_default(),
            )
            .unwrap();
            assert_eq!(part["sheets"][0], whole["sheets"][i + 1], "{name}");
            assert_eq!(part["imagesFrom"], 0);
        }
    }

    #[test]
    fn typing_is_made_on_the_workbook_kept_open_and_written_when_asked() {
        use ras_workbook::RangeRef;
        let ok = |r: Result<String, JsError>| -> Json {
            serde_json::from_str(&r.unwrap_or_default()).unwrap()
        };
        let mut b = book::Book::new_book();
        let rows: Vec<Vec<book::Val>> = (0..5)
            .map(|r| {
                vec![
                    book::Val::Num(f64::from(r)),
                    book::Val::Text(format!("r{r}")),
                ]
            })
            .collect();
        b.set_values(0, RangeRef::parse("A1:B5").unwrap(), &rows)
            .unwrap();
        let bytes = b.to_bytes().unwrap();
        let cell = |data: &Json, r: u64, c: u64| -> Json {
            data["sheets"][0]["cells"]
                .as_array()
                .and_then(|l| l.iter().find(|x| x["r"] == r && x["c"] == c))
                .map_or(Json::Null, |x| x["t"].clone())
        };
        let page = ok(view_page_first(&bytes, "b.xlsx", Some(true), None).map(|v| v[0].clone()));
        assert_eq!(cell(&page, 1, 1), "r1");
        // A sheet added: made on the workbook kept open too, which is given again whole; and
        // taken out again.
        let added = ok(edit_live(
            &bytes,
            r#"[{"op":"sheet","action":"add","name":"More"}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(added["live"], true, "{added}");
        assert_eq!(added["data"], true, "{added}");
        let data: Json = serde_json::from_str(&take_live_data().unwrap()).unwrap();
        assert_eq!(data["sheets"].as_array().map(Vec::len), Some(2));
        let gone = ok(undo_live(
            &bytes,
            added["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(gone["data"], true, "{gone}");
        let data: Json = serde_json::from_str(&take_live_data().unwrap()).unwrap();
        assert_eq!(data["sheets"].as_array().map(Vec::len), Some(1));
        // The format of a whole column is: only how its cells look is given back (four numbers
        // for each), and it is taken back.
        let bold = ok(edit_live(
            &bytes,
            r#"[{"op":"format","range":"A:A","set":{"bold":true}}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(bold["live"], true, "{bold}");
        let looks = &bold["patch"]["sheets"][0];
        assert_eq!(
            looks["restyled"].as_array().map(Vec::len),
            Some(20),
            "{bold}"
        );
        assert!(looks.get("cells").is_none(), "{bold}");
        let plain = ok(undo_live(
            &bytes,
            bold["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(plain["live"], true, "{plain}");
        // Typed: only the cell is given back, and the file is as it was.
        let typed = ok(edit_live(
            &bytes,
            r#"[{"op":"set","range":"B2","text":"typed"},{"op":"set","range":"C1","text":"=A2+10"}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(typed["live"], true, "{typed}");
        let cells = typed["patch"]["sheets"][0]["cells"].as_array().unwrap();
        assert_eq!(cells.len(), 2, "{typed}");
        assert!(
            cells
                .iter()
                .any(|c| c["r"] == 1 && c["c"] == 1 && c["t"] == "typed")
        );
        assert!(
            cells
                .iter()
                .any(|c| c["r"] == 0 && c["c"] == 2 && c["t"] == "11")
        );
        // Undone, and made again.
        let undone = ok(undo_live(
            &bytes,
            typed["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        let back = &undone["patch"]["sheets"][0];
        assert!(
            back["cells"]
                .as_array()
                .unwrap()
                .iter()
                .any(|c| c["r"] == 1 && c["c"] == 1 && c["t"] == "r1"),
            "{undone}"
        );
        assert_eq!(back["gone"], json!([[0, 2]]), "{undone}");
        let again = ok(undo_live(
            &bytes,
            undone["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(again["live"], true);
        // The file with what was typed: the workbook's from then on, drawn as typed.
        let written = live_bytes(&bytes).unwrap_or_default();
        assert_ne!(written, bytes);
        let mut read = book::Book::open_bytes(&written).unwrap();
        let shown = format!(
            "{:?} {:?}",
            read.value(0, ras_workbook::CellRef::new(1, 1)),
            read.value(0, ras_workbook::CellRef::new(0, 2))
        );
        assert!(shown.contains("typed") && shown.contains("11"), "{shown}");
        assert_eq!(live_bytes(&written).unwrap_or_default(), written);
        let page: Json = serde_json::from_str(
            &view_page_data(&written, "b.xlsx", None, "", true, Some(true)).unwrap_or_default(),
        )
        .unwrap();
        assert_eq!(cell(&page, 1, 1), "typed");
        assert_eq!(cell(&page, 0, 2), "11");
        // Typed again after the file was written.
        let more = ok(edit_live(
            &written,
            r#"[{"op":"clear","range":"B2"}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(
            more["patch"]["sheets"][0]["gone"],
            json!([[1, 1]]),
            "{more}"
        );
    }

    /// A workbook with cells on two sheets and two shapes on the first.
    fn with_shapes() -> Vec<u8> {
        use ras_workbook::RangeRef;
        let mut b = book::Book::new_book();
        b.add_sheet(1, Some("Other")).unwrap();
        let rows: Vec<Vec<book::Val>> = (0..5)
            .map(|r| {
                vec![
                    book::Val::Num(f64::from(r)),
                    book::Val::Text(format!("r{r}")),
                ]
            })
            .collect();
        for si in 0..2 {
            b.set_values(si, RangeRef::parse("A1:B5").unwrap(), &rows)
                .unwrap();
        }
        let ops = ras_workbook::patch::parse_ops(
            &json!([
                { "op": "shape", "shape": "rect", "at": "B2", "width": 100, "height": 50 },
                { "op": "shape", "shape": "ellipse", "at": "D8", "width": 80, "height": 40 }
            ]),
            Some("Sheet1"),
        )
        .unwrap();
        ras_workbook::patch::apply(&b.to_bytes().unwrap(), &ops).unwrap()
    }

    /// The objects of the sheet `sheet` of the file `bytes`, as the stand-in for Excel lists them
    /// (read from the workbook's model).
    fn shapes_of(bytes: &[u8], sheet: &str) -> Json {
        let b = book::Book::open_bytes_as(bytes, false).unwrap();
        let si = b.find_sheet(sheet).unwrap();
        b.shapes_state(si)
    }

    #[test]
    fn groups_tables_charts_and_rules_are_made_on_the_workbook_kept_open() {
        let ok = |r: Result<String, JsError>| -> Json {
            serde_json::from_str(&r.unwrap_or_default()).unwrap()
        };
        let mut bytes = with_shapes();
        ok(view_page_data(&bytes, "b.xlsx", None, "", true, Some(true)));
        // Every edit is made on the workbook kept open: what undoes it is a step of it, and
        // what it changed is drawn again (in part, or the workbook whole).
        for ops in [
            r#"[{"op":"group","range":"2:3"}]"#,
            r#"[{"op":"outline","range":"4:4","show":false}]"#,
            r#"[{"op":"standardWidth","width":12}]"#,
            r#"[{"op":"fit","range":"A:B"}]"#,
            r#"[{"op":"textToColumns","range":"A2:A3","to":"J2","comma":true}]"#,
            r#"[{"op":"removeDuplicates","range":"J2:J3","header":false}]"#,
            r#"[{"op":"split","at":"C4"}]"#,
            r#"[{"op":"protectWorkbook"}]"#,
            r#"[{"op":"calculation","mode":"manual"}]"#,
            r#"[{"op":"outline","summaryBelow":false}]"#,
            r##"[{"op":"conditional","range":"B2:B5","type":"cellIs","operator":"greaterThan","values":["100"],"format":{"fill":"#FFC7CE"}}]"##,
            r#"[{"op":"chart","source":"A1:C3","at":"G2"}]"#,
            r#"[{"op":"control","control":"button","at":"C8"}]"#,
        ] {
            let made = ok(edit_live(&bytes, ops, "b.xlsx", Some(true), None));
            assert_eq!(made["live"], true, "{ops}: {made}");
            assert!(made.get("file").is_none(), "{ops}: {made}");
            assert!(made.get("patch").is_some(), "{ops}: {made}");
            if ops.contains("protectWorkbook") {
                assert_eq!(made["patch"]["book"]["protection"]["structure"], true);
            }
            if ops.contains("calculation") {
                assert_eq!(made["patch"]["book"]["calculation"]["mode"], "manual");
            }
            if ops.contains("conditional") {
                let head = &made["patch"]["sheets"][0]["head"];
                assert_eq!(head["condRules"][0]["id"], "m0", "{made}");
            }
            if ops.contains("chart") || ops.contains("control") {
                let head = &made["patch"]["sheets"][0]["head"];
                assert!(head.get("objects").is_some(), "{made}");
            }
            // Undone and made again: drawn in part too.
            let undone = ok(undo_live(
                &bytes,
                made["undo"].as_u64().unwrap() as u32,
                "b.xlsx",
                Some(true),
                None,
            ));
            assert!(undone.get("patch").is_some(), "{ops}: {undone}");
            let again = ok(undo_live(
                &bytes,
                undone["undo"].as_u64().unwrap() as u32,
                "b.xlsx",
                Some(true),
                None,
            ));
            assert!(again.get("patch").is_some(), "{ops}: {again}");
            bytes = live_bytes(&bytes).ok().unwrap();
        }
        // A table, a control with its linked cell: what the page draws is what reading the
        // file gives.
        for ops in [
            r#"[{"op":"table","range":"A1:D3"}]"#,
            r#"[{"op":"control","control":"checkBox","at":"C10","link":"$F$10","checked":true}]"#,
        ] {
            let made = ok(edit_live(&bytes, ops, "b.xlsx", Some(true), None));
            assert_eq!(made["live"], true, "{ops}: {made}");
            assert!(made.get("undo").is_some(), "{ops}: {made}");
            if made["data"] == true {
                take_live_data();
            }
            bytes = live_bytes(&bytes).ok().unwrap();
            let data = ok(view_page_data(&bytes, "b.xlsx", None, "", true, Some(true)));
            let read = ok(view_page_data(&bytes, "c.xlsx", None, "", true, Some(true)));
            ok(view_page_data(&bytes, "b.xlsx", None, "", true, Some(true)));
            for key in ["cells", "tables", "objects"] {
                assert_eq!(
                    data["sheets"][0][key], read["sheets"][0][key],
                    "{ops}: {key}"
                );
            }
        }
    }

    #[test]
    fn cells_are_inserted_sorted_and_filtered_on_the_workbook_kept_open() {
        let ok = |r: Result<String, JsError>| -> Json {
            serde_json::from_str(&r.unwrap_or_default()).unwrap()
        };
        let bytes = with_shapes();
        ok(view_page_data(&bytes, "b.xlsx", None, "", true, Some(true)));
        let cell = |file: &[u8], at: &str| {
            let mut read = book::Book::open_bytes(file).unwrap();
            format!(
                "{:?}",
                read.value(0, ras_workbook::CellRef::parse(at).unwrap())
            )
        };
        let was = cell(&bytes, "A2");
        // Typed, then rows inserted: the page is told the rows moved, and given what changed.
        let typed = ok(edit_live(
            &bytes,
            r#"[{"op":"set","range":"B2","text":"typed"}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(typed["live"], true);
        let made = ok(edit_live(
            &bytes,
            r#"[{"op":"insert","range":"2:3"}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(made["live"], true, "{made}");
        let sheet = &made["patch"]["sheets"][0];
        assert_eq!(sheet["shift"][0]["at"], 1, "{made}");
        assert_eq!(sheet["shift"][0]["count"], 2, "{made}");
        assert_eq!(sheet["shift"][0]["insert"], true, "{made}");
        // Written: the cells moved, and what the page draws is what reading the file gives.
        let file = live_bytes(&bytes).ok().unwrap();
        assert!(cell(&file, "B4").contains("typed"));
        assert_eq!(cell(&file, "A4"), was);
        // Undone: the rows go again, what was typed stays.
        let undone = ok(undo_live(
            &file,
            made["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(
            undone["patch"]["sheets"][0]["shift"][0]["insert"], false,
            "{undone}"
        );
        let back = live_bytes(&file).ok().unwrap();
        assert!(cell(&back, "B2").contains("typed"));
        assert_eq!(cell(&back, "A2"), was);
        // Sorted and filtered: drawn in part.
        let sorted = ok(edit_live(
            &back,
            r#"[{"op":"sort","range":"A2:D3","by":"B","header":false}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(sorted["live"], true, "{sorted}");
        assert!(sorted.get("patch").is_some(), "{sorted}");
        let filtered = ok(edit_live(
            &back,
            r#"[{"op":"filter","range":"A1:D5"},{"op":"filterBy","column":"A","values":["みかん"]}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(filtered["live"], true, "{filtered}");
        let head = &filtered["patch"]["sheets"][0]["head"];
        assert_eq!(head["filter"], "A1:D5", "{filtered}");
        let all = ok(undo_live(
            &back,
            filtered["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(
            all["patch"]["sheets"][0]["head"]["filter"],
            Json::Null,
            "{all}"
        );
        let written = live_bytes(&back).ok().unwrap();
        assert_ne!(written, back);
        forget_live(vec![
            typed["undo"].as_u64().unwrap() as u32,
            undone["undo"].as_u64().unwrap() as u32,
            sorted["undo"].as_u64().unwrap() as u32,
            all["undo"].as_u64().unwrap() as u32,
        ]);
    }

    #[test]
    fn what_sheets_have_besides_cells_is_edited_on_the_workbook_kept_open() {
        let ok = |r: Result<String, JsError>| -> Json {
            serde_json::from_str(&r.unwrap_or_default()).unwrap()
        };
        let bytes = with_shapes();
        ok(view_page_data(&bytes, "b.xlsx", None, "", true, Some(true)));
        let typed = ok(edit_live(
            &bytes,
            r#"[{"op":"set","range":"B2","text":"typed"}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(typed["live"], true);
        let edit = |op: &str| -> Json {
            let made = ok(edit_live(&bytes, op, "b.xlsx", Some(true), None));
            assert_eq!(made["live"], true, "{op}: {made}");
            made
        };
        let head = |made: &Json| made["patch"]["sheets"][0]["head"].clone();
        // Only what they change of the sheet is given: no cell.
        let frozen = edit(r#"[{"op":"freeze","at":"B3"}]"#);
        assert_eq!(head(&frozen)["frozen"], json!([2, 1]), "{frozen}");
        assert_eq!(frozen["patch"]["sheets"][0]["cells"], json!([]), "{frozen}");
        let hidden = edit(r#"[{"op":"view","headings":false}]"#);
        assert_eq!(head(&hidden)["headings"], false, "{hidden}");
        let shown = edit(r#"[{"op":"view","headings":true}]"#);
        assert_eq!(head(&shown)["headings"], Json::Null, "{shown}");
        assert!(head(&shown).as_object().unwrap().contains_key("headings"));
        let colored = edit(r##"[{"op":"tabColor","color":"#ff0000"}]"##);
        assert_eq!(head(&colored)["tabColor"], "#ff0000", "{colored}");
        let ruled = edit(r#"[{"op":"validation","range":"D2:D3","type":"list","formula1":"a,b"}]"#);
        assert!(
            !head(&ruled)["lists"].as_array().unwrap().is_empty(),
            "{ruled}"
        );
        // A name: the page is given the names it lists.
        let named = edit(r#"[{"op":"name","name":"Rate","ref":"=0.1"}]"#);
        assert_eq!(
            named["patch"]["book"]["names"][0]["name"], "Rate",
            "{named}"
        );
        // Written, the file has what was typed and what the edits made.
        let written = live_bytes(&bytes).ok().unwrap();
        let mut read = book::Book::open_bytes(&written).unwrap();
        assert!(format!("{:?}", read.value(0, ras_workbook::CellRef::new(1, 1))).contains("typed"));
        assert_eq!(read.window_of(0).unwrap()["frozen"], true);
        assert!(read.names().iter().any(|(n, _, _)| n == "Rate"));
        // Undone, out of their order: each puts back what it changed.
        let back = ok(undo_live(
            &written,
            colored["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(head(&back)["tabColor"], Json::Null, "{back}");
        let back = ok(undo_live(
            &written,
            frozen["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(head(&back)["frozen"], Json::Null, "{back}");
        let file = live_bytes(&written).ok().unwrap();
        let mut read = book::Book::open_bytes(&file).unwrap();
        assert_eq!(read.window_of(0).unwrap()["frozen"], false);
        assert!(format!("{:?}", read.value(0, ras_workbook::CellRef::new(1, 1))).contains("typed"));
    }

    #[test]
    fn objects_are_edited_on_the_workbook_kept_open() {
        let ok = |r: Result<String, JsError>| -> Json {
            serde_json::from_str(&r.unwrap_or_default()).unwrap()
        };
        let bytes = with_shapes();
        let page = ok(view_page_data(&bytes, "b.xlsx", None, "", true, Some(true)));
        let name = page["sheets"][0]["objects"][0]["name"]
            .as_str()
            .unwrap()
            .to_string();
        assert_eq!(page["sheets"][0]["objects"][0]["from"][0], 1, "{page}");
        let typed = ok(edit_live(
            &bytes,
            r#"[{"op":"set","range":"B2","text":"typed"}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(typed["live"], true);
        let op = json!([{ "op": "object", "sheet": "Sheet1", "name": name, "at": "C4", "dx": 3, "dy": 2, "width": 120, "height": 60 }]);
        let moved = ok(edit_live(
            &bytes,
            &op.to_string(),
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(moved["live"], true, "{moved}");
        // Only the objects of its sheet are given again: no cell, no other sheet.
        let sheets = moved["patch"]["sheets"].as_array().unwrap();
        assert_eq!(sheets.len(), 1, "{moved}");
        assert_eq!(sheets[0]["name"], "Sheet1");
        assert_eq!(sheets[0]["cells"], json!([]), "{moved}");
        let objects = sheets[0]["head"]["objects"].as_array().unwrap();
        assert_eq!(objects.len(), 2, "{moved}");
        assert_eq!(objects[0]["from"], json!([2, 3.0, 3, 2.0]), "{moved}");
        // The file written is the one the edit of the file makes of it.
        let ops = ras_workbook::patch::parse_ops(&op, Some("Sheet1")).unwrap();
        let wanted = ras_workbook::patch::apply(&bytes, &ops).unwrap();
        let file = live_bytes(&bytes).ok().unwrap();
        assert_eq!(shapes_of(&file, "Sheet1"), shapes_of(&wanted, "Sheet1"));
        assert_ne!(shapes_of(&file, "Sheet1"), shapes_of(&bytes, "Sheet1"));
        // Typed again, then undone in turn: the cell, the object; and the object moved again.
        let more = ok(edit_live(
            &file,
            r#"[{"op":"set","range":"A1","text":"7"}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        ok(undo_live(
            &file,
            more["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        let back = ok(undo_live(
            &file,
            moved["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(
            back["patch"]["sheets"][0]["head"]["objects"][0]["from"][0], 1,
            "{back}"
        );
        let undone = live_bytes(&file).ok().unwrap();
        assert_eq!(shapes_of(&undone, "Sheet1"), shapes_of(&bytes, "Sheet1"));
        ok(undo_live(
            &undone,
            back["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        ));
        let file = live_bytes(&undone).ok().unwrap();
        assert_eq!(shapes_of(&file, "Sheet1"), shapes_of(&wanted, "Sheet1"));
        // A shape put on a sheet without any (its drawing is made): drawn of that sheet only.
        let put = ok(edit_live(
            &file,
            r#"[{"op":"shape","sheet":"Other","shape":"rect","at":"B2","width":50,"height":50}]"#,
            "b.xlsx",
            Some(true),
            None,
        ));
        assert_eq!(put["patch"]["sheets"][0]["name"], "Other", "{put}");
        assert_eq!(
            put["patch"]["sheets"][0]["head"]["objects"]
                .as_array()
                .map(Vec::len),
            Some(1),
            "{put}"
        );
        // The file written has both: the cell and the objects.
        let written = live_bytes(&file).unwrap_or_default();
        let mut read = book::Book::open_bytes(&written).unwrap();
        let shown = format!("{:?}", read.value(0, ras_workbook::CellRef::new(1, 1)));
        assert!(shown.contains("typed"), "{shown}");
        assert_eq!(shapes_of(&written, "Sheet1"), shapes_of(&wanted, "Sheet1"));
        let put_on = shapes_of(&written, "Other")
            .as_array()
            .map_or(0, |l| l.iter().filter(|o| o["kind"] == "shape").count());
        assert_eq!(put_on, 1);
        // And the page drawn again of it is as the page patched.
        let page = ok(view_page_data(
            &written,
            "b.xlsx",
            None,
            "",
            true,
            Some(true),
        ));
        assert_eq!(
            page["sheets"][0]["objects"][0]["from"],
            json!([2, 3.0, 3, 2.0])
        );
        assert_eq!(
            page["sheets"][1]["objects"].as_array().map(Vec::len),
            Some(1)
        );
    }

    #[test]
    fn a_program_s_objects_are_edited_on_its_workbook() {
        let ok = |r: Result<String, JsError>| -> Json {
            serde_json::from_str(&r.unwrap_or_default()).unwrap()
        };
        let file = with_shapes();
        let mut own = Book::from_bytes(&file).unwrap_or_else(|_| panic!("opens"));
        let page = ok(own.view_data("b.xlsm", &file, None, None, None, Some(true)));
        let name = page["sheets"][0]["objects"][0]["name"]
            .as_str()
            .unwrap()
            .to_string();
        assert!(!own.take_objects_edited());
        // The program wrote a cell, then the page moved a shape: both are drawn again, the
        // cell as a cell, the objects of the sheet whole.
        own.call("setValues", &json!([0, 1, 1, 1, 1, [[99]]]).to_string())
            .unwrap_or_default();
        let op = json!([{ "op": "object", "sheet": "Sheet1", "name": name, "at": "C4", "width": 120, "height": 60 }]);
        let undo = own.edit_cells(&op.to_string()).unwrap_or_default();
        assert!(own.take_objects_edited());
        assert!(!own.take_objects_edited());
        let ops = ras_workbook::patch::parse_ops(&op, Some("Sheet1")).unwrap();
        let wanted = ras_workbook::patch::apply(&file, &ops).unwrap();
        assert_eq!(own.inner.shapes_state(0), shapes_of(&wanted, "Sheet1"));
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        let sheet = &patch["sheets"][0];
        assert_eq!(sheet["cells"].as_array().map(Vec::len), Some(1), "{patch}");
        assert_eq!(
            sheet["head"]["objects"][0]["from"],
            json!([2, 0.0, 3, 0.0]),
            "{patch}"
        );
        // Undone: as it was.
        own.restore_cells(undo).unwrap_or_default();
        assert!(own.take_objects_edited());
        assert_eq!(own.inner.shapes_state(0), shapes_of(&file, "Sheet1"));
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        assert_eq!(
            patch["sheets"][0]["head"]["objects"][0]["from"][0], 1,
            "{patch}"
        );
    }

    #[test]
    fn a_program_s_cells_inserted_and_sorted_are_moved_on_its_page() {
        use ras_workbook::RangeRef;
        let mut b = book::Book::new_book();
        let rows: Vec<Vec<book::Val>> = (0..6)
            .map(|r| {
                vec![
                    book::Val::Num(f64::from((r * 7) % 6)),
                    book::Val::Text(format!("r{r}")),
                ]
            })
            .collect();
        b.set_values(0, RangeRef::parse("A1:B6").unwrap(), &rows)
            .unwrap();
        b.set_formulas(
            0,
            RangeRef::parse("C1").unwrap(),
            &[vec![book::Val::Text("=SUM(A1:A6)".into())]],
            false,
        )
        .unwrap();
        let file = b.to_bytes().unwrap();
        let mut own = Book::from_bytes(&file).unwrap_or_else(|_| panic!("opens"));
        let ok = |r: Result<Option<String>, JsError>| -> Json {
            serde_json::from_str(&r.unwrap().expect("drawn in part")).unwrap()
        };
        let mut page: Json = serde_json::from_str(
            &own.view_data("b.xlsm", &file, None, None, None, Some(true))
                .unwrap_or_default(),
        )
        .unwrap();
        // What the page has after a patch, and what drawing the workbook again gives.
        let cells = |data: &Json| -> Vec<(u64, u64, Json)> {
            data["sheets"][0]["cells"]
                .as_array()
                .unwrap()
                .iter()
                .map(|c| {
                    (
                        c["r"].as_u64().unwrap(),
                        c["c"].as_u64().unwrap(),
                        c["t"].clone(),
                    )
                })
                .collect()
        };
        let put = |page: &mut Json, patch: &Json| {
            let p = &patch["sheets"][0];
            assert_eq!(p["name"], "Sheet1", "{patch}");
            let all = page["sheets"][0]["cells"].as_array_mut().unwrap();
            for m in p["shift"].as_array().into_iter().flatten() {
                let m = book::live::Moved::of_json(m).unwrap();
                let mover = m.mover();
                all.retain_mut(|c| {
                    let at = ras_workbook::CellRef::new(
                        c["r"].as_u64().unwrap() as u32,
                        c["c"].as_u64().unwrap() as u32,
                    );
                    match mover(at) {
                        Some(to) => {
                            c["r"] = to.row.into();
                            c["c"] = to.col.into();
                            true
                        }
                        None => false,
                    }
                });
                all.sort_by_key(|c| (c["r"].as_u64(), c["c"].as_u64()));
            }
            let key = |c: &Json| (c["r"].as_u64(), c["c"].as_u64());
            for g in p["gone"].as_array().into_iter().flatten() {
                all.retain(|c| {
                    (c["r"].as_u64(), c["c"].as_u64()) != (g[0].as_u64(), g[1].as_u64())
                });
            }
            for c in p["cells"].as_array().into_iter().flatten() {
                match all.binary_search_by_key(&key(c), key) {
                    Ok(i) => all[i] = c.clone(),
                    Err(i) => all.insert(i, c.clone()),
                }
            }
        };
        let fresh = |own: &mut Book| -> Json {
            let bytes = own.to_bytes().unwrap_or_default();
            serde_json::from_str(
                &view_page_data(&bytes, "b.xlsx", None, "", true, Some(true)).unwrap_or_default(),
            )
            .unwrap()
        };
        // The program wrote a cell (not drawn yet), then the page inserted rows above it: the
        // page is told the rows moved, and given the cell where it is now.
        own.call(
            "setValues",
            &json!([0, 5, 2, 5, 2, [["written"]]]).to_string(),
        )
        .unwrap_or_default();
        let inserted = own
            .edit_cells(r#"{"op":"insert","sheet":"Sheet1","range":"2:3"}"#)
            .unwrap_or_default();
        let patch = ok(own.view_changes(None, Some(true)));
        assert!(patch["sheets"][0]["shift"].is_array(), "{patch}");
        put(&mut page, &patch);
        assert_eq!(cells(&page), cells(&fresh(&mut own)));
        assert!(cells(&page).contains(&(6, 1, json!("written"))));
        // Sorted, while the program writes again: the rows' new order.
        let sorted = own
            .edit_cells(r#"{"op":"sort","sheet":"Sheet1","range":"A4:B8","by":"A","header":false}"#)
            .unwrap_or_default();
        own.call("setValues", &json!([0, 1, 4, 1, 4, [["d1"]]]).to_string())
            .unwrap_or_default();
        let patch = ok(own.view_changes(None, Some(true)));
        assert!(
            patch["sheets"][0]["shift"][0]["order"].is_array(),
            "{patch}"
        );
        put(&mut page, &patch);
        assert_eq!(cells(&page), cells(&fresh(&mut own)));
        // Undone, both: the rows go back.
        own.restore_cells(sorted).unwrap_or_default();
        own.restore_cells(inserted).unwrap_or_default();
        let patch = ok(own.view_changes(None, Some(true)));
        assert_eq!(
            patch["sheets"][0]["shift"].as_array().map(Vec::len),
            Some(2),
            "{patch}"
        );
        put(&mut page, &patch);
        assert_eq!(cells(&page), cells(&fresh(&mut own)));
    }

    #[test]
    fn a_workbook_drawn_ahead_is_the_page_s_when_its_program_starts() {
        use ras_workbook::RangeRef;
        let mut b = book::Book::new_book();
        b.add_sheet(1, Some("Other")).unwrap();
        for si in 0..2 {
            let rows: Vec<Vec<book::Val>> = (0..5)
                .map(|r| vec![book::Val::Num(f64::from(r) + 1.0)])
                .collect();
            b.set_values(si, RangeRef::parse("A1:A5").unwrap(), &rows)
                .unwrap();
        }
        b.set_formulas(
            0,
            RangeRef::parse("B1").unwrap(),
            &[vec![book::Val::Text("=A1*2".into())]],
            false,
        )
        .unwrap();
        let file = b.to_bytes().unwrap();
        // The page: the first sheet, then the other.
        assert_eq!(view_print(&file), None);
        view_page_first(&file, "b.xlsm", Some(true), None).unwrap_or_default();
        let first = view_print(&file).unwrap();
        view_page_sheets(&file, vec!["Other".to_string()], Some(true)).unwrap_or_default();
        let page = view_print(&file).unwrap();
        // (The print is of what the page was given.)
        assert_ne!(first, page);
        // The worker of its macros: read and drawn ahead, with the same print.
        assert_eq!(draw_ahead("b.xlsm", Some(true)).unwrap_or_default(), None);
        read_ahead(&file).unwrap_or_default();
        let ahead = draw_ahead("b.xlsm", Some(true)).unwrap_or_default();
        assert_eq!(ahead.as_deref(), Some(page.as_str()));
        // Its program opens the workbook: the one drawn ahead, of which only what the program
        // changes is drawn again (what it does at its start changes nothing drawn).
        let mut own = Book::from_bytes(&file).unwrap_or_else(|_| panic!("opens"));
        assert_eq!(own.view_print().as_deref(), Some(page.as_str()));
        let call = |own: &mut Book, method: &str, args: Json| {
            own.call(method, &args.to_string()).unwrap_or_default()
        };
        call(&mut own, "setFolder", json!(["/project"]));
        call(&mut own, "setManual", json!([false]));
        call(&mut own, "setIteration", json!([false, 100, 0.001]));
        let patch = own.view_changes(None, Some(true)).unwrap_or_default();
        assert_eq!(patch.as_deref(), Some(r#"{"sheets":[]}"#));
        call(&mut own, "setValues", json!([0, 1, 1, 1, 1, 21]));
        let patch: Json = serde_json::from_str(
            &own.view_changes(None, Some(true))
                .unwrap_or_default()
                .unwrap_or_default(),
        )
        .unwrap();
        let cells = patch["sheets"][0]["cells"].as_array().unwrap();
        assert!(cells.iter().any(|c| c["r"] == 0 && c["c"] == 1), "{patch}");
        // (Another file is not the one read ahead: it has nothing drawn.)
        let other = Book::from_bytes(&file).unwrap_or_else(|_| panic!("opens"));
        assert_eq!(other.view_print(), None);
    }

    #[test]
    fn a_program_s_workbook_is_drawn_again_in_part() {
        use ras_workbook::RangeRef;
        let mut b = book::Book::new_book();
        b.add_sheet(1, Some("Other")).unwrap();
        let rows: Vec<Vec<book::Val>> = (0..5)
            .map(|r| {
                vec![
                    book::Val::Num(f64::from(r)),
                    book::Val::Text(format!("r{r}")),
                ]
            })
            .collect();
        b.set_values(0, RangeRef::parse("A1:B5").unwrap(), &rows)
            .unwrap();
        b.set_formulas(
            0,
            RangeRef::parse("C1").unwrap(),
            &[vec![book::Val::Text("=A2*2".into())]],
            false,
        )
        .unwrap();
        let file = b.to_bytes().unwrap();
        let mut own = Book::from_bytes(&file).unwrap_or_else(|_| panic!("opens"));
        let ok = |r: Result<String, JsError>| -> Json {
            serde_json::from_str(&r.unwrap_or_default()).unwrap()
        };
        let cell = |sheet: &Json, r: u64, c: u64| -> Json {
            sheet["cells"]
                .as_array()
                .and_then(|l| l.iter().find(|x| x["r"] == r && x["c"] == c))
                .map_or(Json::Null, |x| x["t"].clone())
        };
        let call = |own: &mut Book, method: &str, args: Json| {
            own.call(method, &args.to_string()).unwrap_or_default()
        };
        let page = ok(own.view_data("b.xlsm", &file, None, None, None, Some(true)));
        assert_eq!(page["run"], true);
        assert_eq!(cell(&page["sheets"][0], 0, 2), "2");
        // Nothing changed: nothing to draw.
        let none = own.view_changes(None, Some(true)).unwrap_or_default();
        assert_eq!(none.as_deref(), Some(r#"{"sheets":[]}"#));
        // The cell typed into (made on the workbook, as without a program) and what is
        // calculated from it.
        let undo = own
            .edit_cells(r#"[{"op":"set","sheet":"Sheet1","range":"A2","text":"21"}]"#)
            .unwrap_or_default();
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        let sheet = &patch["sheets"][0];
        assert_eq!(cell(sheet, 1, 0), "21", "{patch}");
        assert_eq!(cell(sheet, 0, 2), "42", "{patch}");
        assert_eq!(sheet["cells"].as_array().unwrap().len(), 2, "{patch}");
        // Put back, and typed again.
        let again = own.restore_cells(undo).unwrap_or_default();
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        assert_eq!(cell(&patch["sheets"][0], 1, 0), "1", "{patch}");
        assert_eq!(cell(&patch["sheets"][0], 0, 2), "2", "{patch}");
        own.restore_cells(again).unwrap_or_default();
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        assert_eq!(cell(&patch["sheets"][0], 0, 2), "42", "{patch}");
        // A format: the cells of its range again, with the format added to the sheet's.
        call(
            &mut own,
            "setFormat",
            json!([0, 2, 2, 2, 2, "font.bold", true]),
        );
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        let sheet = &patch["sheets"][0];
        assert_eq!(cell(sheet, 1, 1), "r1", "{patch}");
        assert_eq!(sheet["styles"].as_array().unwrap().len(), 1, "{patch}");
        // The formats the page gives to cells: made on the workbook, and taken back.
        let css = |patch: &Json, r: u32, c: u32| {
            let sheet = &patch["sheets"][0];
            let from = sheet["stylesFrom"].as_u64().unwrap_or(0);
            // (Formats that leave what the cells show: four numbers for each cell.)
            sheet["restyled"]
                .as_array()
                .and_then(|cells| cells.chunks_exact(4).find(|x| x[0] == r && x[1] == c))
                .and_then(|x| x[2].as_u64())
                // (One of those the patch adds.)
                .and_then(|s| s.checked_sub(from))
                .and_then(|s| sheet["styles"][s as usize].as_str())
                .unwrap_or_default()
                .to_string()
        };
        let edits = r##"[{"op":"format","sheet":"Sheet1","range":"A2:B2","set":{"italic":true,"fill":"#FFEE00"}}]"##;
        let undo = own.edit_cells(edits).unwrap_or_default();
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        assert!(css(&patch, 1, 0).contains("italic"), "{patch}");
        assert!(css(&patch, 1, 0).contains("#FFEE00"), "{patch}");
        let again = own.restore_cells(undo).unwrap_or_default();
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        let back = patch["sheets"][0]["restyled"].as_array().unwrap();
        assert!(
            back.chunks_exact(4).any(|x| x[0] == 1 && x[1] == 0),
            "{patch}"
        );
        // (Its style is one the page has already: none is added.)
        assert_eq!(patch["sheets"][0]["styles"], json!([]), "{patch}");
        own.restore_cells(again).unwrap_or_default();
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        assert!(css(&patch, 1, 0).is_empty(), "{patch}");
        assert!(
            patch["sheets"][0]["restyled"]
                .as_array()
                .is_some_and(|c| !c.is_empty())
        );
        // The format of a whole column too (the column's own): only how its cells look is
        // drawn again, and it is taken back.
        let edits = r##"{"op":"format","sheet":"Sheet1","range":"A:A","set":{"bold":true}}"##;
        let undo = own.edit_cells(edits).unwrap_or_default();
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        let looks = &patch["sheets"][0];
        assert!(
            looks["restyled"].as_array().is_some_and(|c| !c.is_empty()),
            "{patch}"
        );
        assert!(looks["head"].get("colStyles").is_some(), "{patch}");
        // (A2.)
        let bold = |own: &mut Book| call(own, "format", json!([0, 2, 1, 2, 1, "font.bold"]));
        assert_eq!(bold(&mut own), "true");
        own.restore_cells(undo).unwrap_or_default();
        assert_eq!(bold(&mut own), "false");
        let patch = ok(own
            .view_changes(None, Some(true))
            .map(Option::unwrap_or_default));
        assert!(patch["sheets"][0]["restyled"].is_array(), "{patch}");
        // Rows inserted: made in place too, and told as a change of the structure, with the
        // sheets as they were before.
        let inserted = own
            .edit_cells(r##"{"op":"insert","sheet":"Sheet1","range":"2:2"}"##)
            .unwrap_or_default();
        assert!(inserted > 0);
        assert_eq!(
            own.take_structure_edited().as_deref(),
            Some(r#"[["Sheet1","Sheet1"],["Other","Sheet2"]]"#)
        );
        assert_eq!(own.take_structure_edited(), None);
        own.restore_cells(inserted).unwrap_or_default();
        assert!(own.take_structure_edited().is_some());
        own.view_changes(None, Some(true)).unwrap_or_default();

        // Something else (a sheet added): all of it again, the sheets left as they were taken
        // as they are.
        call(&mut own, "addSheet", json!([2, "New"]));
        assert_eq!(own.view_changes(None, Some(true)).unwrap_or_default(), None);
        let page = ok(own.view_data(
            "b.xlsm",
            &file,
            Some("New".into()),
            None,
            Some(false),
            Some(true),
        ));
        assert_eq!(page["sheets"].as_array().unwrap().len(), 3);
        assert_eq!(page["active"], "New");
        assert_eq!(page["run"], false);
        assert_eq!(cell(&page["sheets"][0], 1, 0), "21");
        // The file, when it is asked for, has it all.
        let written = own.to_bytes().unwrap_or_default();
        let read: Json = serde_json::from_str(
            &view_page_data(&written, "b.xlsx", None, "", true, Some(true)).unwrap_or_default(),
        )
        .unwrap();
        assert_eq!(cell(&read["sheets"][0], 1, 0), "21");
        assert_eq!(cell(&read["sheets"][0], 0, 2), "42");
        let a2 = read["sheets"][0]["cells"]
            .as_array()
            .and_then(|cells| cells.iter().find(|x| x["r"] == 1 && x["c"] == 0))
            .and_then(|x| x["s"].as_u64())
            .and_then(|s| read["sheets"][0]["styles"][s as usize].as_str())
            .unwrap_or_default();
        assert!(a2.contains("italic") && a2.contains("#FFEE00"), "{a2}");
    }

    #[test]
    fn packs_the_vba_into_a_workbook() {
        let xlsx = book::Book::new_book().to_bytes().unwrap();
        let input = json!({
            "files": [
                { "path": "src/main.ras", "text": "export function hello() {\n    msgBox(\"こんにちは\");\n}\n" },
                { "path": "objects/Sheet1.ras", "text": "@on(\"Worksheet.Change\")\nfunction onChange(target: Excel.Range) {\n    debug.print(target.address);\n}\n" },
                { "path": "test/main.test.ras", "text": "test(\"t\", () => {\n    expect(1).toBe(1);\n});\n" },
            ],
            "toml": "[project]\nname = \"P\"\n",
        })
        .to_string();
        let packed =
            pack_book(&input, &xlsx, "Book.xlsx", false).unwrap_or_else(|_| panic!("pack"));
        assert_eq!(packed.name(), "Book.xlsm");
        let report: Json = serde_json::from_str(&packed.report()).unwrap();
        assert!(
            report["created"]
                .as_array()
                .unwrap()
                .contains(&json!("Main")),
            "{report}"
        );
        let unpacked = ras_ovba::unpack_bytes(packed.bytes()).unwrap();
        let project = unpacked.project.expect("a VBA project");
        let main = project
            .modules
            .iter()
            .find(|m| m.name == "Main")
            .expect("Main");
        assert!(
            main.source.contains("Public Sub hello()"),
            "{}",
            main.source
        );
        assert!(main.source.contains("こんにちは"));
        let sheet = project
            .modules
            .iter()
            .find(|m| m.name == "Sheet1")
            .expect("Sheet1");
        assert!(
            sheet.source.contains("Worksheet_Change"),
            "{}",
            sheet.source
        );
        // The tests are not part of the workbook.
        assert!(!project.modules.iter().any(|m| m.name.starts_with("T_")));

        // Packed again without `hello`: the module RAS generated goes.
        let input = json!({
            "files": [{ "path": "src/other.ras", "text": "export function f() {\n}\n" }],
            "toml": "[project]\nname = \"P\"\n",
        })
        .to_string();
        let again = pack_book(&input, &packed.bytes(), "Book.xlsm", false)
            .unwrap_or_else(|_| panic!("pack"));
        let report: Json = serde_json::from_str(&again.report()).unwrap();
        assert!(
            report["removed"]
                .as_array()
                .unwrap()
                .contains(&json!("Main")),
            "{report}"
        );
    }

    #[test]
    fn reports_errors_with_positions() {
        let out: Json = serde_json::from_str(&compile(
            &json!({
                "files": [{ "path": "src/main.ras", "text": "export function f() {\n    let x: int = \"a\";\n}\n" }],
                "toml": "[project]\nname = \"P\"\n",
            })
            .to_string(),
        ))
        .unwrap();
        let d = out["diagnostics"]
            .as_array()
            .unwrap()
            .iter()
            .find(|d| d["severity"] == "error")
            .cloned()
            .expect("an error");
        assert_eq!(d["path"], "src/main.ras");
        assert_eq!(d["line"], 1);
        assert!(out["vba"].as_array().unwrap().is_empty());
    }

    #[test]
    fn completes_members_names_and_imports() {
        let input = json!({
            "files": [
                { "path": "src/main.ras", "text": "export function hello(名前: string) {\n    let ws = [\"a\"];\n    ws.\n    tw\n    hello(\n}\n" },
                { "path": "src/util.ras", "text": "/** 2 倍にします。 */\nexport function twice(n: int): int {\n    return n * 2;\n}\n" },
            ],
            "toml": "[project]\nname = \"P\"\n",
        })
        .to_string();
        let a = Analysis::new(&input).unwrap_or_else(|_| panic!("analyze"));
        let at = |line, col, named| -> Vec<Json> {
            serde_json::from_str(&a.completions("src/main.ras", line, col, named)).unwrap()
        };
        // the members of the type of `ws` (the next line begins with a word)
        let members = at(2, 7, false);
        assert!(members.iter().any(|c| c["label"] == "map"), "{members:?}");
        assert!(members.iter().all(|c| c["label"] != "hello"));
        // the names in scope, and an export of a module that is not imported, with its import
        let names = at(3, 6, false);
        assert!(names.iter().any(|c| c["label"] == "名前"));
        let twice = names.iter().find(|c| c["label"] == "twice").expect("twice");
        assert_eq!(twice["doc"], "2 倍にします。");
        assert_eq!(twice["import"]["line"], 0);
        assert!(
            twice["import"]["text"]
                .as_str()
                .unwrap()
                .contains("import { twice }"),
            "{twice}"
        );
        // only the names of the arguments after `(`
        let named = at(4, 10, true);
        assert_eq!(named.len(), 1, "{named:?}");
        assert_eq!(named[0]["insert"], "名前: ");
        // a file that is not of the project
        assert_eq!(a.completions("src/none.ras", 0, 0, false), "[]");
    }

    #[test]
    fn describes_names_and_calls() {
        let input = json!({
            "files": [
                { "path": "src/main.ras", "text": "/**\n * 面積を返します。\n * @param width 幅\n */\nfunction area(width: int, height: int): int {\n    return width * height;\n}\nexport function f() {\n    area(1, \n}\n" },
            ],
            "toml": "[project]\nname = \"P\"\n",
        })
        .to_string();
        let a = Analysis::new(&input).unwrap_or_else(|_| panic!("analyze"));
        let hover: Json = serde_json::from_str(&a.hover("src/main.ras", 8, 5)).unwrap();
        assert!(
            hover["markdown"]
                .as_str()
                .unwrap()
                .contains("area(width: int, height: int): int")
                && hover["markdown"]
                    .as_str()
                    .unwrap()
                    .contains("面積を返します。"),
            "{hover}"
        );
        assert_eq!(
            (&hover["line"], &hover["col"], &hover["endCol"]),
            (&json!(8), &json!(4), &json!(8))
        );
        assert_eq!(a.hover("src/main.ras", 8, 0), "null");
        let help: Json = serde_json::from_str(&a.signature_help("src/main.ras", 8, 12)).unwrap();
        let sig = &help["signatures"][help["active"].as_u64().unwrap() as usize];
        assert_eq!(sig["label"], "area(width: int, height: int): int");
        assert_eq!(sig["active"], 1);
        assert_eq!(
            sig["params"][0],
            json!({ "from": 5, "to": 15, "doc": "幅" })
        );
        assert_eq!(a.signature_help("src/main.ras", 7, 0), "null");
    }

    #[test]
    fn the_vba_of_a_workbook_is_converted_to_a_project_that_compiles() {
        let book = ras_ovba::create_workbook(ras_ovba::BookKind::Xlsm, &["Sheet1"]);
        let req = ras_ovba::PackRequest {
            book: "Book.xlsm".into(),
            output: Some("Book.xlsm".into()),
            modules: vec![ras_ovba::VbaModule {
                name: "Main".into(),
                kind: ras_ovba::ModuleKind::Standard,
                source: "Attribute VB_Name = \"Main\"\r\nSub Go()\r\n    Range(\"A1\").Value = 1\r\n    GoSub X\r\nEnd Sub\r\n".into(),
            }],
            ..Default::default()
        };
        let (packed, _) = ras_ovba::pack_bytes(&req, book).unwrap();
        let out: Json = serde_json::from_str(&convert_vba(&packed, "Legacy.xlsm", "")).unwrap();
        assert_eq!(out["errors"], json!([]), "{out}");
        assert_eq!(
            out["counts"],
            json!({ "procedures": 1, "partial": 1, "kept": 0 })
        );
        assert_eq!(
            out["modules"][0]["partial"][0]["stubs"][0]["source"],
            "GoSub X"
        );
        // The files are what `compile` takes, as those of an embedded project.
        let files = out["files"].as_array().unwrap();
        let toml = files.iter().find(|f| f["path"] == "ras.toml").unwrap()["text"].clone();
        assert!(
            toml.as_str()
                .unwrap()
                .contains("workbook = \"Legacy.xlsm\"")
        );
        let sources: Vec<&Json> = files.iter().filter(|f| f["path"] != "ras.toml").collect();
        let compiled = compile_json(
            &json!({ "files": sources, "toml": toml, "sheets": ["Sheet1"], "js": true })
                .to_string(),
        );
        assert!(compiled["js"].is_array(), "{compiled}");
        // No VBA: nothing to convert.
        let plain = ras_ovba::create_workbook(ras_ovba::BookKind::Xlsx, &["Sheet1"]);
        let out: Json = serde_json::from_str(&convert_vba(&plain, "Plain.xlsx", "")).unwrap();
        assert!(out["error"].is_string(), "{out}");
    }

    #[test]
    fn the_vba_edited_is_converted_and_written_into_the_workbook() {
        let book = ras_ovba::create_workbook(ras_ovba::BookKind::Xlsm, &["Sheet1"]);
        let req = ras_ovba::PackRequest {
            book: "Book.xlsm".into(),
            output: Some("Book.xlsm".into()),
            modules: vec![ras_ovba::VbaModule {
                name: "Main".into(),
                kind: ras_ovba::ModuleKind::Standard,
                source: "Attribute VB_Name = \"Main\"\r\nSub Go()\r\n    Range(\"A1\").Value = 1\r\nEnd Sub\r\n".into(),
            }],
            document_code: vec![ras_ovba::DocumentCode {
                code_name: "ThisWorkbook".into(),
                code: "Private Sub Workbook_Open()\r\nEnd Sub\r\n".into(),
            }],
            ..Default::default()
        };
        let (packed, _) = ras_ovba::pack_bytes(&req, book).unwrap();
        let modules: Json = serde_json::from_str(&vba_modules(&packed)).unwrap();
        let main = modules["modules"]
            .as_array()
            .unwrap()
            .iter()
            .find(|m| m["name"] == "Main")
            .unwrap();
        assert_eq!(main["kind"], "standard");
        assert_eq!(
            main["code"],
            "Sub Go()\n    Range(\"A1\").Value = 1\nEnd Sub\n"
        );
        assert_eq!(modules["workbook"], "ThisWorkbook");
        // Converted with the edits: the RAS of the code edited.
        let code = "Sub Go()\n    Range(\"A1\").Value = 2\nEnd Sub\n\nSub More()\n    Debug.Print 1\nEnd Sub\n";
        let edits = json!({ "Main": code, "ThisWorkbook": "Private Sub Workbook_Open()\n    Debug.Print \"open\"\nEnd Sub\n" }).to_string();
        let out: Json = serde_json::from_str(&convert_vba(&packed, "Book.xlsm", &edits)).unwrap();
        assert_eq!(out["errors"], json!([]), "{out}");
        let main_ras = out["files"]
            .as_array()
            .unwrap()
            .iter()
            .find(|f| f["path"] == "src/Main.ras")
            .unwrap()["text"]
            .as_str()
            .unwrap()
            .to_string();
        assert!(
            main_ras.contains("= 2;") && main_ras.contains("function More()"),
            "{main_ras}"
        );
        // Written: the components edited have the code edited, their `Attribute` lines kept.
        let written = write_vba(&packed, "Book.xlsm", &edits).unwrap();
        let again: Json = serde_json::from_str(&vba_modules(&written.bytes)).unwrap();
        let of = |name: &str| {
            again["modules"]
                .as_array()
                .unwrap()
                .iter()
                .find(|m| m["name"] == name)
                .unwrap()["code"]
                .clone()
        };
        assert_eq!(of("Main"), code);
        assert!(
            of("ThisWorkbook")
                .as_str()
                .unwrap()
                .contains("Debug.Print \"open\"")
        );
        let unpacked = ras_ovba::unpack_bytes(written.bytes.clone()).unwrap();
        let source = &unpacked
            .project
            .unwrap()
            .modules
            .into_iter()
            .find(|m| m.name == "Main")
            .unwrap()
            .source;
        assert!(
            source.starts_with("Attribute VB_Name = \"Main\""),
            "{source}"
        );
    }

    #[test]
    fn a_saved_workbook_keeps_its_vba_ribbon_and_embedded_sources() {
        let book = ras_ovba::create_workbook(ras_ovba::BookKind::Xlsm, &["Sheet1"]);
        let req = ras_ovba::PackRequest {
            book: "Book.xlsm".into(),
            output: Some("Book.xlsm".into()),
            modules: vec![ras_ovba::VbaModule {
                name: "Main".into(),
                kind: ras_ovba::ModuleKind::Standard,
                source: "Attribute VB_Name = \"Main\"\r\n' RAS-GENERATED hash=00000000\r\nSub F()\r\nEnd Sub\r\n".into(),
            }],
            custom_ui: Some("<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"><ribbon/></customUI>".into()),
            web: ras_ovba::WebChange::Set {
                archive: ras_ovba::web_archive(&[("ras.toml".into(), b"x".to_vec())]).unwrap(),
                ras: "0.3.0".into(),
            },
            ..Default::default()
        };
        let (packed, _) = ras_ovba::pack_bytes(&req, book).unwrap();
        let mut b = book::Book::open_bytes(&packed).unwrap();
        let saved = b.to_bytes().unwrap();
        let names = |bytes: &[u8]| {
            ras_ovba::package::Package::open(bytes.to_vec())
                .unwrap()
                .names()
                .to_vec()
        };
        let kept = ras_ovba::carry_parts(&packed, &saved).unwrap();
        // What was lost is put back.
        let (bare, _) = ras_ovba::edit_web_bytes(&saved, &ras_ovba::WebChange::Remove).unwrap();
        assert!(
            ras_ovba::read_web(&ras_ovba::carry_parts(&packed, &bare).unwrap())
                .unwrap()
                .is_some()
        );
        let vba = ras_ovba::unpack_bytes(kept.clone())
            .unwrap()
            .project
            .unwrap();
        assert!(vba.modules.iter().any(|m| m.name == "Main"));
        assert!(ras_ovba::read_web(&kept).unwrap().unwrap().intact);
        let mut p = ras_ovba::package::Package::open(kept.clone()).unwrap();
        assert!(
            p.read("customUI/customUI14.xml").unwrap().is_some(),
            "{:?}",
            names(&kept)
        );
        // The workbook still opens.
        book::Book::open_bytes(&kept).unwrap();
    }

    #[test]
    fn a_large_sheet_is_drawn_first_with_the_rows_shown_and_given_the_others_in_parts() {
        use ras_workbook::RangeRef;
        const ROWS: u32 = 5000;
        let mut b = book::Book::new_book();
        let cols = ["A", "B", "C", "D", "E", "F", "G"];
        for (i, col) in cols.iter().enumerate() {
            let list: Vec<Vec<book::Val>> = (0..ROWS)
                .map(|r| vec![book::Val::Num(f64::from(r * 10) + i as f64)])
                .collect();
            let range = RangeRef::parse(&format!("{col}1:{col}{ROWS}")).unwrap();
            b.set_values(0, range, &list).unwrap();
        }
        let formulas: Vec<Vec<book::Val>> = (1..=ROWS)
            .map(|r| vec![book::Val::Text(format!("=A{r}+B{r}"))])
            .collect();
        let all_h = RangeRef::parse(&format!("H1:H{ROWS}")).unwrap();
        b.set_formulas(0, all_h, &formulas, false).unwrap();
        let bytes = b.to_bytes().unwrap();
        // The cells of a sheet of the page's data or of a patch, by their place.
        type Cells = std::collections::BTreeMap<(u64, u64), Json>;
        let put = |into: &mut Cells, list: &[Json]| {
            for c in list {
                into.insert(
                    (c["r"].as_u64().unwrap(), c["c"].as_u64().unwrap()),
                    c.clone(),
                );
            }
        };
        let patch_cells = |text: &str| -> (Json, Vec<Json>, Vec<(u64, u64)>) {
            let mut lines = text.split('\n');
            let out: Json = serde_json::from_str(lines.next().unwrap()).unwrap();
            let sheet = &out["patch"]["sheets"][0];
            let cells = match sheet["cellsText"].as_u64() {
                Some(at) => serde_json::from_str(lines.nth(at as usize).unwrap()).unwrap(),
                None => sheet["cells"].as_array().cloned().unwrap_or_default(),
            };
            let gone = sheet["gone"]
                .as_array()
                .map(|g| {
                    g.iter()
                        .map(|p| (p[0].as_u64().unwrap(), p[1].as_u64().unwrap()))
                        .collect()
                })
                .unwrap_or_default();
            (out, cells, gone)
        };
        let first = view_page_first(&bytes, "b.xlsx", Some(true), None)
            .ok()
            .unwrap();
        let index: Json = serde_json::from_str(&first[1]).unwrap();
        assert_eq!(index[0]["later"], true, "{index}");
        let data: Json = serde_json::from_str(&first[0]).unwrap();
        let mut have = Cells::new();
        put(&mut have, data["sheets"][0]["cells"].as_array().unwrap());
        // The rows a window shows, not all of them; the sheet as large as it is.
        let last = have.keys().map(|k| k.0).max().unwrap();
        assert!((100..400).contains(&last), "{last}");
        assert_eq!(data["sheets"][0]["rows"], ROWS);
        // The others a part at a time, the last without `more`.
        let parts = std::cell::Cell::new(0);
        let taken = |have: &mut Cells, most: u32| -> bool {
            let Some(text) = more_live(&bytes, "b.xlsx", Some(true), Some(most))
                .ok()
                .unwrap()
            else {
                return false;
            };
            let (out, cells, gone) = patch_cells(&text);
            assert_eq!(out["patch"]["rest"], true);
            for g in gone {
                have.remove(&g);
            }
            put(have, &cells);
            parts.set(parts.get() + 1);
            out["patch"]["more"] == true
        };
        while taken(&mut have, 8000) {}
        assert!(parts.get() >= 4, "{}", parts.get());
        assert!(
            more_live(&bytes, "b.xlsx", Some(true), Some(8000))
                .ok()
                .unwrap()
                .is_none()
        );
        let whole: Json = serde_json::from_str(
            &view_page_data(&bytes, "b.xlsx", None, "", true, Some(true))
                .ok()
                .unwrap(),
        )
        .unwrap();
        let mut all = Cells::new();
        put(&mut all, whole["sheets"][0]["cells"].as_array().unwrap());
        assert_eq!(have.len(), all.len());
        assert!(
            have == all,
            "the cells given in parts are not those of the sheet drawn whole"
        );

        // Rows inserted at the top while some are still to be given: the page moves those it
        // has, the others come where they are now.
        let first = view_page_first(&bytes, "b.xlsx", Some(true), None)
            .ok()
            .unwrap();
        let data: Json = serde_json::from_str(&first[0]).unwrap();
        let mut have = Cells::new();
        put(&mut have, data["sheets"][0]["cells"].as_array().unwrap());
        assert!(taken(&mut have, 8000));
        let near = r#"{"sheet":"Sheet1","rows":[[0,127]]}"#;
        let edited = edit_live(
            &bytes,
            r#"[{"op":"insert","range":"A1:A3","shift":"down"}]"#,
            "b.xlsx",
            Some(true),
            Some(near.to_string()),
        )
        .ok()
        .unwrap();
        let (out, cells, gone) = patch_cells(&edited);
        assert_eq!(out["patch"]["more"], true, "{out}");
        let shift = &out["patch"]["sheets"][0]["shift"][0];
        assert_eq!(shift["at"], 0, "{out}");
        // (As the page moves the cells it has: those of column A down by 3.)
        let moved: Cells = have
            .into_iter()
            .map(|((r, c), mut cell)| {
                if c == 0 {
                    cell["r"] = (r + 3).into();
                    ((r + 3, c), cell)
                } else {
                    ((r, c), cell)
                }
            })
            .collect();
        let mut have = moved;
        for g in gone {
            have.remove(&g);
        }
        put(&mut have, &cells);
        while taken(&mut have, 8000) {}
        let now = live_bytes(&bytes).ok().unwrap();
        let whole: Json = serde_json::from_str(
            &view_page_data(&now, "b.xlsx", None, "", true, Some(true))
                .ok()
                .unwrap(),
        )
        .unwrap();
        let mut all = Cells::new();
        put(&mut all, whole["sheets"][0]["cells"].as_array().unwrap());
        let differ: Vec<_> = all
            .iter()
            .filter(|(k, v)| have.get(k) != Some(v))
            .map(|(k, _)| *k)
            .take(5)
            .collect();
        assert!(
            differ.is_empty() && have.len() == all.len(),
            "{differ:?} {} {}",
            have.len(),
            all.len()
        );
    }

    #[test]
    fn many_cells_that_changed_are_given_as_text_and_those_far_from_the_rows_shown_later() {
        use ras_workbook::RangeRef;
        const ROWS: u32 = 6000;
        let mut b = book::Book::new_book();
        let nums: Vec<Vec<book::Val>> = (0..ROWS)
            .map(|r| vec![book::Val::Num(f64::from(r))])
            .collect();
        let all = |col: &str| RangeRef::parse(&format!("{col}1:{col}{ROWS}")).unwrap();
        b.set_values(0, all("A"), &nums).unwrap();
        let formulas: Vec<Vec<book::Val>> = (1..=ROWS)
            .map(|r| vec![book::Val::Text(format!("=A{r}*$D$1"))])
            .collect();
        b.set_formulas(0, all("B"), &formulas, false).unwrap();
        b.set_values(
            0,
            RangeRef::parse("D1").unwrap(),
            &[vec![book::Val::Num(2.0)]],
        )
        .unwrap();
        let bytes = b.to_bytes().unwrap();
        view_page_first(&bytes, "b.xlsx", Some(true), None)
            .ok()
            .unwrap();
        // The answer and the cells of the one sheet of its patch: read from the line after the
        // JSON when they are there (`cellsText`).
        let read = |text: &str| -> (Json, Vec<Json>, bool) {
            let mut lines = text.split('\n');
            let out: Json = serde_json::from_str(lines.next().unwrap()).unwrap();
            let sheet = &out["patch"]["sheets"][0];
            let apart = sheet["cellsText"].as_u64();
            let cells = match apart {
                Some(at) => serde_json::from_str(lines.nth(at as usize).unwrap()).unwrap(),
                None => sheet["cells"].as_array().cloned().unwrap_or_default(),
            };
            (out, cells, apart.is_some())
        };
        let shown = |cells: &[Json], row: u64| -> Json {
            cells
                .iter()
                .find(|x| x["r"] == row && x["c"] == 1)
                .map_or(Json::Null, |x| x["t"].clone())
        };
        let set = |n: u32, near: Option<&str>| {
            edit_live(
                &bytes,
                &format!(r#"[{{"op":"set","range":"D1","text":"{n}"}}]"#),
                "b.xlsx",
                Some(true),
                near.map(str::to_string),
            )
            .ok()
            .unwrap()
        };
        // No rows told: every cell at once, their text on a line of its own.
        let (out, cells, apart) = read(&set(3, None));
        assert!(apart, "{out}");
        assert_eq!(out["patch"]["more"], Json::Null);
        // (B1 is 0 as it was.)
        assert_eq!(cells.len() as u32, ROWS);
        assert_eq!(shown(&cells, 5999), "17997");
        assert!(
            more_live(&bytes, "b.xlsx", Some(true), None)
                .ok()
                .unwrap()
                .is_none()
        );
        // The page shows the first rows and some further down: their cells first.
        let near = r#"{"sheet":"Sheet1","rows":[[0,127],[3008,3071]]}"#;
        let (out, cells, _) = read(&set(4, Some(near)));
        assert_eq!(out["patch"]["more"], true, "{out}");
        assert_eq!(cells.len(), 128 + 64);
        assert_eq!(shown(&cells, 100), "400");
        assert_eq!(shown(&cells, 3010), "12040");
        assert_eq!(shown(&cells, 128), Json::Null);
        // Then the others, when asked for: once.
        let rest = more_live(&bytes, "b.xlsx", Some(true), None)
            .ok()
            .unwrap()
            .unwrap();
        let (out, cells, apart) = read(&rest);
        assert!(apart, "{out}");
        assert_eq!(out["live"], true);
        assert_eq!(out["patch"]["rest"], true);
        assert_eq!(out["undo"], Json::Null);
        assert_eq!(cells.len() as u32, ROWS - 128 - 64);
        assert_eq!(shown(&cells, 128), "512");
        assert_eq!(shown(&cells, 5999), "23996");
        assert_eq!(shown(&cells, 100), Json::Null);
        assert!(
            more_live(&bytes, "b.xlsx", Some(true), None)
                .ok()
                .unwrap()
                .is_none()
        );
        // Cells left that are not asked for come with what changes next.
        let (out, _, _) = read(&set(5, Some(near)));
        assert_eq!(out["patch"]["more"], true, "{out}");
        let typed = edit_live(
            &bytes,
            r#"[{"op":"set","range":"F1","text":"x"}]"#,
            "b.xlsx",
            Some(true),
            None,
        )
        .ok()
        .unwrap();
        let (out, cells, _) = read(&typed);
        assert_eq!(out["patch"]["more"], Json::Null, "{out}");
        assert_eq!(cells.len() as u32, ROWS - 128 - 64 + 1);
        assert_eq!(shown(&cells, 5999), "29995");
        assert!(
            more_live(&bytes, "b.xlsx", Some(true), None)
                .ok()
                .unwrap()
                .is_none()
        );
        // A step taken back is given in two parts as well.
        let back: Json = serde_json::from_str(typed.split('\n').next().unwrap()).unwrap();
        undo_live(
            &bytes,
            back["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            None,
        )
        .ok()
        .unwrap();
        let (out, _, _) = read(&set(6, Some(near)));
        assert_eq!(out["patch"]["more"], true, "{out}");
        let undone = undo_live(
            &bytes,
            out["undo"].as_u64().unwrap() as u32,
            "b.xlsx",
            Some(true),
            Some(near.to_string()),
        )
        .ok()
        .unwrap();
        let (out, cells, _) = read(&undone);
        assert_eq!(out["patch"]["more"], true, "{out}");
        assert_eq!(shown(&cells, 100), "500");
        let (_, cells, _) = read(
            &more_live(&bytes, "b.xlsx", Some(true), None)
                .ok()
                .unwrap()
                .unwrap(),
        );
        assert_eq!(shown(&cells, 5999), "29995");
    }
}
