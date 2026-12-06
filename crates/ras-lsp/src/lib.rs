//! Language server for RAS (`ras lsp --stdio`, spec §16.2).
//!
//! Transport is `lsp-server`; the protocol payloads are handled as JSON
//! values. Every change re-analyses the project (sources on disk overlaid
//! with the unsaved editor buffers).

use std::collections::{HashMap, HashSet};
use std::error::Error;
use std::path::{Path, PathBuf};

use lsp_server::{
    Connection, ErrorCode, Message, Notification, Request, RequestId, Response, ResponseError,
};
use ras_compiler::model::ModuleKind;
use ras_compiler::testgen;
use ras_compiler::{
    hints, query, refs, same_file, BuildOptions, BuildOutput, Diagnostic, ModuleId, Program,
    Severity,
};
use ras_i18n::{tr, trf};
use serde_json::{json, Value};

mod sync;

type Res<T> = Result<T, Box<dyn Error + Send + Sync>>;

const COMMANDS: &[&str] = &[
    "ras.showGeneratedVba",
    "ras.syncNow",
    "ras.openInExcel",
    "ras.runMacro",
    "ras.showForm",
    "ras.listMacros",
    "ras.sheet",
    "ras.generateTest",
    "ras.newModuleName",
];

fn percent_decode(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 3 <= bytes.len() {
            if let Some(v) = std::str::from_utf8(&bytes[i + 1..i + 3])
                .ok()
                .and_then(|h| u8::from_str_radix(h, 16).ok())
            {
                out.push(v);
                i += 3;
                continue;
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// `file:///c%3A/dir/a.ras` → `c:/dir/a.ras`; `file:///home/a.ras` → `/home/a.ras`.
pub fn uri_to_path(uri: &str) -> Option<PathBuf> {
    let rest = uri.strip_prefix("file://")?;
    let rest = rest.strip_prefix("localhost").unwrap_or(rest);
    let decoded = percent_decode(rest);
    let bytes = decoded.as_bytes();
    // Windows drive letter: `/c:/...`
    if bytes.len() >= 3 && bytes[0] == b'/' && bytes[1].is_ascii_alphabetic() && bytes[2] == b':' {
        return Some(PathBuf::from(&decoded[1..]));
    }
    Some(PathBuf::from(decoded))
}

pub fn path_to_uri(path: &Path) -> String {
    let s = path.to_string_lossy().replace('\\', "/");
    let mut out = String::from("file://");
    if !s.starts_with('/') {
        out.push('/');
    }
    for b in s.bytes() {
        match b {
            b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'/' | b'-' | b'_' | b'.' | b'~' | b':' => {
                out.push(b as char)
            }
            _ => out.push_str(&format!("%{b:02X}")),
        }
    }
    out
}

struct Server {
    root: Option<PathBuf>,
    /// Unsaved editor contents: path → (uri as sent by the client, text).
    open: HashMap<PathBuf, (String, String)>,
    prog: Option<Program>,
    build: Option<BuildOutput>,
    /// URIs that currently show diagnostics (to clear them when they are fixed).
    published: HashSet<String>,
}

impl Server {
    fn find_root(&mut self, hint: &Path) {
        if self
            .root
            .as_ref()
            .is_some_and(|r| r.join("ras.toml").is_file())
        {
            return;
        }
        let mut dir = hint.parent();
        while let Some(d) = dir {
            if d.join("ras.toml").is_file() {
                self.root = Some(d.to_path_buf());
                return;
            }
            dir = d.parent();
        }
    }

    /// Re-analyses the project with the open buffers overlaid ([`ras_compiler::Project::analyze_for_editor`]).
    fn analyze(&mut self) {
        // The project on disk with its tests, as `ras check` reads it: what the editor shows.
        let mut project = self
            .root
            .as_ref()
            .and_then(|r| ras_sync::load_project(r, None, true).ok())
            .map(|l| l.project)
            .unwrap_or_default();
        for (path, (_, text)) in &self.open {
            project.overlay(self.root.as_deref(), path, text);
        }
        let analysis = project.analyze_for_editor();
        let build = analysis.build(&BuildOptions::default());
        let prog = analysis.prog;
        self.build = Some(build);
        self.prog = Some(prog);
    }

    fn module_for(&self, path: &Path) -> Option<ModuleId> {
        let prog = self.prog.as_ref()?;
        prog.modules
            .iter()
            .position(|m| m.kind != ModuleKind::Std && same_file(&m.path, path))
    }

    fn uri_for(&self, prog: &Program, m: ModuleId) -> String {
        let path = &prog.modules[m].path;
        match self.open.iter().find(|(p, _)| same_file(p, path)) {
            Some((_, (uri, _))) => uri.clone(),
            None => path_to_uri(path),
        }
    }

    fn range(prog: &Program, m: ModuleId, span: ras_syntax::TextRange) -> Value {
        let md = &prog.modules[m];
        let (sl, sc) = md.line_col_utf16(span.start().into());
        let (el, ec) = md.line_col_utf16(span.end().into());
        json!({ "start": { "line": sl, "character": sc }, "end": { "line": el, "character": ec } })
    }

    /// "Run in Excel" / "Debug" above each function that can be started on its own. The
    /// commands are the VS Code extension's: `ras.client.runMacro` runs the macro in the
    /// workbook open in Excel (live sync, Windows only), `ras.debug.start` debugs the
    /// function with the JavaScript run time (spec §14.10).
    fn run_lenses(prog: &Program, m: ModuleId, uri: &str) -> Vec<Value> {
        let md = &prog.modules[m];
        let mut lenses = Vec::new();
        // Tests run with `ras test` (the Test Explorer of the extension), not on their own.
        if md.is_test() {
            return lenses;
        }
        // A form's code-behind: one pair at the top that shows the form (spec §14.10.7). Its
        // functions need the form loaded and are not started on their own.
        if let Some(form) = md.form.as_ref().filter(|_| md.is_form()) {
            if form.decl.is_none() {
                return lenses;
            }
            let range = json!({ "start": { "line": 0, "character": 0 }, "end": { "line": 0, "character": 0 } });
            let name = &md.vba_name;
            if cfg!(windows) {
                lenses.push(json!({ "range": range, "command": { "title": tr!("$(play) Excel で実行", "$(play) Run in Excel"), "tooltip": trf!("{name} を Excel で表示します（ブックへ同期してから表示）", "Show {name} in Excel (after syncing the workbook)"), "command": "ras.client.showForm", "arguments": [name] } }));
            }
            let entry = format!("{name}.show");
            lenses.push(json!({ "range": range, "command": { "title": tr!("$(debug-alt) デバッグ実行", "$(debug-alt) Debug"), "tooltip": trf!("{name} を表示してデバッグ実行します（フォームは VS Code に表示されます）", "Show {name} and debug it (the form is shown in VS Code)"), "command": "ras.debug.start", "arguments": [{ "entry": entry, "uri": uri }] } }));
            return lenses;
        }
        for &f in &md.fns {
            let d = &prog.fns[f];
            let Some(decl) = d.decl.as_ref().filter(|x| x.body.is_some()) else {
                continue;
            };
            if !d.is_debug_entry() {
                continue;
            }
            // Above the declaration with its decorators (the first statement for top-level code).
            let range = Self::range(prog, m, ras_syntax::TextRange::empty(decl.span.start()));
            if cfg!(windows) && d.is_macro_entry() {
                let name = format!("{}.{}", md.vba_name, d.proc_ident());
                lenses.push(json!({ "range": range, "command": { "title": tr!("$(play) Excel で実行", "$(play) Run in Excel"), "tooltip": trf!("{name} を Excel で実行します（ブックへ同期してから実行）", "Run {name} in Excel (after syncing the workbook)"), "command": "ras.client.runMacro", "arguments": [name] } }));
            }
            let entry = format!("{}.{}", md.vba_name, d.name);
            lenses.push(json!({ "range": range, "command": { "title": tr!("$(debug-alt) デバッグ実行", "$(debug-alt) Debug"), "tooltip": trf!("{entry} をデバッグ実行します", "Debug {entry}"), "command": "ras.debug.start", "arguments": [{ "entry": entry, "uri": uri }] } }));
        }
        lenses
    }

    fn publish_diagnostics(&mut self, conn: &Connection) -> Res<()> {
        let Some(prog) = &self.prog else {
            return Ok(());
        };
        let mut by_uri: HashMap<String, Vec<Value>> = HashMap::new();
        let to_json = |d: &Diagnostic, m: ModuleId| {
            let severity = match d.severity {
                Severity::Error => 1,
                Severity::Warning => 2,
                Severity::Info => 3,
                Severity::Hint => 4,
            };
            let related: Vec<Value> = prog
                .related
                .iter()
                .filter(|r| r.module == m && r.start == u32::from(d.span.start()) && r.code == d.code)
                .map(|r| json!({ "location": { "uri": self.uri_for(prog, r.at_module), "range": Self::range(prog, r.at_module, r.at) }, "message": r.message }))
                .collect();
            let mut v = json!({ "range": Self::range(prog, m, d.span), "severity": severity, "code": d.code, "source": "ras", "message": d.message });
            if !related.is_empty() {
                v["relatedInformation"] = json!(related);
            }
            v
        };
        let build_diags = self.build.iter().flat_map(|b| b.diagnostics.iter());
        // Hints of what may give another result on RAS than in VBA (I0520).
        let hints = ras_compiler::precision::check(prog);
        for d in prog
            .diagnostics
            .iter()
            .chain(build_diags)
            .chain(hints.iter())
        {
            // (One of the bundled library has no file to be shown in.)
            let Some(m) = d.module.filter(|&m| !prog.modules[m].is_bundled()) else {
                continue;
            };
            if !prog.shows(d) {
                continue;
            }
            by_uri
                .entry(self.uri_for(prog, m))
                .or_default()
                .push(to_json(d, m));
        }
        // Optimisations that could not be applied are shown as hints (spec §6 rule 13).
        for (m, note) in self.build.iter().flat_map(|b| b.notes.iter()) {
            if !note.applied && prog.modules[*m].kind == ModuleKind::User {
                by_uri.entry(self.uri_for(prog, *m)).or_default().push(json!({
                    "range": Self::range(prog, *m, note.span), "severity": 4, "code": note.kind, "source": "ras", "message": note.message
                }));
            }
        }
        let mut uris: HashSet<String> = by_uri.keys().cloned().collect();
        uris.extend(self.published.iter().cloned());
        for uri in &uris {
            let diagnostics = by_uri.remove(uri).unwrap_or_default();
            conn.sender.send(Message::Notification(Notification::new(
                "textDocument/publishDiagnostics".into(),
                json!({ "uri": uri, "diagnostics": diagnostics }),
            )))?;
        }
        self.published = uris;
        Ok(())
    }

    /// (module, byte offset) of a `textDocument/position` request.
    fn locate(&self, params: &Value) -> Option<(ModuleId, u32)> {
        let uri = params["textDocument"]["uri"].as_str()?;
        let m = self.module_for(&uri_to_path(uri)?)?;
        let md = &self.prog.as_ref()?.modules[m];
        let line = params["position"]["line"].as_u64()? as u32;
        let ch = params["position"]["character"].as_u64()? as u32;
        Some((m, md.offset_of(line, ch)))
    }

    /// Location (`{ uri, range }`) of a span, or `None` inside the bundled library.
    fn location(&self, prog: &Program, m: ModuleId, span: ras_syntax::TextRange) -> Option<Value> {
        if prog.modules[m].path.starts_with("<stdlib>") {
            return None;
        }
        Some(json!({ "uri": self.uri_for(prog, m), "range": Self::range(prog, m, span) }))
    }

    /// The module of a request's `textDocument`.
    fn doc_module(&self, p: &Value) -> Option<ModuleId> {
        p["textDocument"]["uri"]
            .as_str()
            .and_then(uri_to_path)
            .and_then(|path| self.module_for(&path))
    }

    /// Requests that can fail with a message for the user (rename).
    fn handle_request(&mut self, req: &Request) -> Result<Value, String> {
        let p = &req.params;
        let Some(prog) = &self.prog else {
            return Ok(Value::Null);
        };
        match req.method.as_str() {
            "textDocument/prepareRename" => {
                let Some((m, off)) = self.locate(p) else {
                    return Ok(Value::Null);
                };
                let (span, name) = refs::prepare_rename(prog, m, off)?;
                Ok(json!({ "range": Self::range(prog, m, span), "placeholder": name }))
            }
            "textDocument/rename" => {
                let Some((m, off)) = self.locate(p) else {
                    return Ok(Value::Null);
                };
                let new = p["newName"].as_str().unwrap_or("").trim();
                let edits = refs::rename(prog, m, off, new)?;
                let mut changes: serde_json::Map<String, Value> = serde_json::Map::new();
                for e in edits {
                    let edit =
                        json!({ "range": Self::range(prog, e.module, e.span), "newText": e.text });
                    changes
                        .entry(self.uri_for(prog, e.module))
                        .or_insert_with(|| json!([]))
                        .as_array_mut()
                        .unwrap()
                        .push(edit);
                }
                Ok(json!({ "changes": changes }))
            }
            _ => Ok(self.handle(req)),
        }
    }

    fn handle(&mut self, req: &Request) -> Value {
        let p = &req.params;
        let Some(prog) = &self.prog else {
            return Value::Null;
        };
        match req.method.as_str() {
            "textDocument/hover" => {
                let Some((m, off)) = self.locate(p) else {
                    return Value::Null;
                };
                match query::hover(prog, m, off) {
                    Some(h) => {
                        json!({ "contents": { "kind": "markdown", "value": h.markdown }, "range": Self::range(prog, m, h.span) })
                    }
                    None => Value::Null,
                }
            }
            "textDocument/completion" => {
                let Some((m, off)) = self.locate(p) else {
                    return json!([]);
                };
                // Typing `(` or `,` only offers the names of the arguments (spec §3.3); the
                // list is incomplete so that the next keystroke asks for everything again.
                let by_char = p["context"]["triggerKind"] == 2
                    && matches!(p["context"]["triggerCharacter"].as_str(), Some("(" | ","));
                let list = if by_char {
                    query::named_arg_completions(prog, m, off)
                } else {
                    query::completions(prog, m, off)
                };
                let items: Vec<Value> = list
                    .into_iter()
                    .map(|c| {
                        let mut v = json!({ "label": c.label, "kind": c.kind, "detail": c.detail, "sortText": format!("{}{}", c.sort, c.label) });
                        if let Some(doc) = c.doc {
                            v["documentation"] = json!({ "kind": "markdown", "value": doc });
                        }
                        if let Some(t) = &c.insert {
                            v["insertText"] = json!(t);
                        }
                        if let Some(t) = c.filter {
                            v["filterText"] = json!(t);
                        }
                        if let Some(span) = c.range {
                            let text = c.insert.clone().unwrap_or_else(|| c.label.clone());
                            v["textEdit"] = json!({ "range": Self::range(prog, m, span), "newText": text });
                        }
                        if c.parameter_hints {
                            v["command"] = json!({ "title": "", "command": "editor.action.triggerParameterHints" });
                        }
                        // `@on("$0")`: the cursor in the quotes, and the list of the events.
                        if c.snippet {
                            v["insertTextFormat"] = json!(2);
                            v["command"] = json!({ "title": "", "command": "editor.action.triggerSuggest" });
                        }
                        if let Some((span, text)) = c.import {
                            v["additionalTextEdits"] = json!([{ "range": Self::range(prog, m, span), "newText": text }]);
                        }
                        v
                    })
                    .collect();
                json!({ "isIncomplete": by_char, "items": items })
            }
            "textDocument/definition" => {
                let Some((m, off)) = self.locate(p) else {
                    return Value::Null;
                };
                match query::definition(prog, m, off) {
                    Some((tm, span)) if !prog.modules[tm].path.starts_with("<stdlib>") => {
                        json!({ "uri": self.uri_for(prog, tm), "range": Self::range(prog, tm, span) })
                    }
                    _ => Value::Null,
                }
            }
            "textDocument/typeDefinition" => {
                let Some((m, off)) = self.locate(p) else {
                    return Value::Null;
                };
                query::type_definition(prog, m, off)
                    .and_then(|(tm, span)| self.location(prog, tm, span))
                    .unwrap_or(Value::Null)
            }
            "textDocument/references" => {
                let Some((m, off)) = self.locate(p) else {
                    return json!([]);
                };
                let with_decl = p["context"]["includeDeclaration"].as_bool().unwrap_or(true);
                let locations: Vec<Value> = refs::references(prog, m, off)
                    .iter()
                    .filter(|r| with_decl || !r.decl)
                    .filter_map(|r| self.location(prog, r.module, r.span))
                    .collect();
                Value::Array(locations)
            }
            "textDocument/documentHighlight" => {
                let Some((m, off)) = self.locate(p) else {
                    return json!([]);
                };
                let highlights: Vec<Value> = refs::references(prog, m, off)
                    .iter()
                    .filter(|r| r.module == m)
                    // DocumentHighlightKind: 2 = Read, 3 = Write.
                    .map(|r| json!({ "range": Self::range(prog, m, r.span), "kind": if r.decl || r.write { 3 } else { 2 } }))
                    .collect();
                Value::Array(highlights)
            }
            "textDocument/signatureHelp" => {
                let Some((m, off)) = self.locate(p) else {
                    return Value::Null;
                };
                let Some(h) = query::signature_help(prog, m, off) else {
                    return Value::Null;
                };
                let sigs: Vec<Value> = h
                    .signatures
                    .into_iter()
                    .map(|s| {
                        let params: Vec<Value> = s
                            .params
                            .iter()
                            .map(|((a, b), doc)| {
                                let mut v = json!({ "label": [a, b] });
                                if let Some(d) = doc {
                                    v["documentation"] = json!({ "kind": "markdown", "value": d });
                                }
                                v
                            })
                            .collect();
                        // Outside the parameters: none is highlighted.
                        let active = s.active.unwrap_or(params.len() as u32);
                        let mut sig = json!({ "label": s.label, "parameters": params, "activeParameter": active });
                        if let Some(d) = s.doc {
                            sig["documentation"] = json!({ "kind": "markdown", "value": d });
                        }
                        sig
                    })
                    .collect();
                let active = sigs
                    .get(h.active_signature as usize)
                    .map(|s| s["activeParameter"].clone())
                    .unwrap_or(json!(0));
                json!({ "signatures": sigs, "activeSignature": h.active_signature, "activeParameter": active })
            }
            "workspace/symbol" => {
                let q = p["query"].as_str().unwrap_or("");
                let list: Vec<Value> = query::workspace_symbols(prog, q)
                    .into_iter()
                    .take(1000)
                    .filter_map(|(m, s, container)| {
                        let mut v = json!({ "name": s.name, "kind": s.kind, "location": self.location(prog, m, s.name_span)? });
                        if let Some(c) = container {
                            v["containerName"] = json!(c);
                        }
                        Some(v)
                    })
                    .collect();
                Value::Array(list)
            }
            "textDocument/inlayHint" => {
                let Some(m) = self.doc_module(p) else {
                    return json!([]);
                };
                let md = &prog.modules[m];
                let pos = |v: &Value| {
                    md.offset_of(
                        v["line"].as_u64().unwrap_or(0) as u32,
                        v["character"].as_u64().unwrap_or(0) as u32,
                    )
                };
                let (from, to) = (pos(&p["range"]["start"]), pos(&p["range"]["end"]));
                let list: Vec<Value> = hints::inlay_hints(prog, m, from, to)
                    .into_iter()
                    .map(|h| {
                        let (line, character) = md.line_col_utf16(h.offset);
                        let mut v = json!({ "position": { "line": line, "character": character }, "label": h.label, "kind": h.kind, "paddingLeft": h.pad_left, "paddingRight": h.pad_right });
                        if let Some(t) = h.tooltip {
                            v["tooltip"] = json!(t);
                        }
                        v
                    })
                    .collect();
                Value::Array(list)
            }
            "textDocument/semanticTokens/full" => {
                let Some(m) = self.doc_module(p) else {
                    return Value::Null;
                };
                json!({ "data": hints::semantic_tokens(prog, m) })
            }
            "textDocument/foldingRange" => {
                let Some(m) = self.doc_module(p) else {
                    return json!([]);
                };
                let list: Vec<Value> = hints::folding_ranges(prog, m)
                    .into_iter()
                    .map(|f| {
                        let mut v = json!({ "startLine": f.start, "endLine": f.end });
                        if let Some(k) = f.kind {
                            v["kind"] = json!(k);
                        }
                        v
                    })
                    .collect();
                Value::Array(list)
            }
            "textDocument/documentSymbol" => {
                let Some(m) = p["textDocument"]["uri"]
                    .as_str()
                    .and_then(uri_to_path)
                    .and_then(|path| self.module_for(&path))
                else {
                    return json!([]);
                };
                fn conv(prog: &Program, m: ModuleId, s: &query::Symbol) -> Value {
                    json!({
                        "name": if s.name.is_empty() { tr!("(無名)", "(anonymous)") } else { &s.name }, "kind": s.kind, "detail": s.detail,
                        "range": Server::range(prog, m, s.span.cover(s.name_span)), "selectionRange": Server::range(prog, m, s.name_span),
                        "children": s.children.iter().map(|c| conv(prog, m, c)).collect::<Vec<_>>(),
                    })
                }
                Value::Array(
                    query::symbols(prog, m)
                        .iter()
                        .map(|s| conv(prog, m, s))
                        .collect(),
                )
            }
            "textDocument/formatting" => {
                let Some(m) = p["textDocument"]["uri"]
                    .as_str()
                    .and_then(uri_to_path)
                    .and_then(|path| self.module_for(&path))
                else {
                    return Value::Null;
                };
                let md = &prog.modules[m];
                // The mechanical fixes (`ras check --fix`: `Cells` → `cells`, W0304) are applied before formatting.
                let mut seen = HashSet::new();
                let fixes: Vec<&ras_compiler::Fix> = prog
                    .fixes
                    .iter()
                    .filter(|f| f.module == m && seen.insert(u32::from(f.span.start())))
                    .collect();
                let fixed = ras_compiler::apply_fixes(&md.text, &fixes);
                match ras_syntax::format(&fixed).or(Some(fixed)) {
                    Some(text) if text != *md.text => {
                        let end = md.line_col_utf16(md.text.len() as u32);
                        json!([{ "range": { "start": { "line": 0, "character": 0 }, "end": { "line": end.0, "character": end.1 } }, "newText": text }])
                    }
                    _ => json!([]),
                }
            }
            "textDocument/codeLens" => {
                let Some(m) = p["textDocument"]["uri"]
                    .as_str()
                    .and_then(uri_to_path)
                    .and_then(|path| self.module_for(&path))
                else {
                    return json!([]);
                };
                let uri = p["textDocument"]["uri"].as_str().unwrap_or("");
                let mut lenses = Self::run_lenses(prog, m, uri);
                // "Generate a test" above each function a test file can import (spec §14.12.10).
                if self.root.is_some() {
                    lenses.extend(testgen::targets(prog, m).into_iter().filter_map(|f| {
                        let d = &prog.fns[f];
                        let decl = d.decl.as_ref()?;
                        let range = Self::range(prog, m, ras_syntax::TextRange::empty(decl.span.start()));
                        let path = testgen::test_path(&prog.modules[m]);
                        Some(json!({ "range": range, "command": { "title": tr!("$(beaker) テストを生成", "$(beaker) Generate a test"), "tooltip": trf!("{} のテストの雛形を {path} に追加します", "Add a test skeleton for {} to {path}", d.name), "command": "ras.client.generateTest", "arguments": [{ "uri": uri, "name": d.name }] } }))
                    }));
                }
                lenses.extend(
                    self.build
                        .iter()
                        .flat_map(|b| b.notes.iter())
                        .filter(|(nm, note)| *nm == m && note.applied)
                        .map(|(_, note)| json!({ "range": Self::range(prog, m, note.span), "command": { "title": note.message, "command": "" } })),
                );
                Value::Array(lenses)
            }
            "textDocument/codeAction" => {
                // Quick fixes for the diagnostics that can be corrected mechanically (`cells` for `Cells`).
                let Some(uri) = p["textDocument"]["uri"].as_str() else {
                    return json!([]);
                };
                let Some(m) = uri_to_path(uri).and_then(|path| self.module_for(&path)) else {
                    return json!([]);
                };
                let md = &prog.modules[m];
                let pos = |v: &Value| {
                    md.offset_of(
                        v["line"].as_u64().unwrap_or(0) as u32,
                        v["character"].as_u64().unwrap_or(0) as u32,
                    )
                };
                let (from, to) = (pos(&p["range"]["start"]), pos(&p["range"]["end"]));
                let mut seen = HashSet::new();
                let fixes: Vec<&ras_compiler::Fix> = prog
                    .fixes
                    .iter()
                    .filter(|f| f.module == m && seen.insert(u32::from(f.span.start())))
                    .collect();
                let edit = |f: &ras_compiler::Fix| json!({ "range": Self::range(prog, m, f.span), "newText": f.replacement });
                let mut actions: Vec<Value> = fixes
                    .iter()
                    .filter(|f| u32::from(f.span.start()) <= to && from <= u32::from(f.span.end()))
                    .map(|f| json!({ "title": trf!("`{}` に修正", "Change to `{}`", f.replacement), "kind": "quickfix", "isPreferred": true, "edit": { "changes": { uri: [edit(f)] } } }))
                    .collect();
                if !actions.is_empty() && fixes.len() > 1 {
                    let all: Vec<Value> = fixes.iter().map(|f| edit(f)).collect();
                    actions.push(json!({ "title": trf!("このファイルの同種の警告をすべて修正（{} 箇所）", "Fix all warnings of this kind in this file ({} places)", all.len()), "kind": "quickfix", "edit": { "changes": { uri: all } } }));
                }
                // `source.fixAll` (run on save through `editor.codeActionsOnSave`) applies every mechanical fix of the file.
                let only: Vec<&str> = p["context"]["only"]
                    .as_array()
                    .map(|a| a.iter().filter_map(|k| k.as_str()).collect())
                    .unwrap_or_default();
                if !only.is_empty() && !only.contains(&"quickfix") {
                    let wants_fix_all = only
                        .iter()
                        .any(|k| matches!(*k, "source" | "source.fixAll" | "source.fixAll.ras"));
                    if !wants_fix_all || fixes.is_empty() {
                        return json!([]);
                    }
                    let all: Vec<Value> = fixes.iter().map(|f| edit(f)).collect();
                    return json!([{ "title": trf!("機械的に直せる警告をすべて修正（{} 箇所）", "Fix all mechanically fixable warnings ({} places)", all.len()), "kind": "source.fixAll.ras", "edit": { "changes": { uri: all } } }]);
                }
                // Names used without their `import`.
                for fix in query::import_fixes(prog, m, from, to) {
                    let edit =
                        json!({ "range": Self::range(prog, m, fix.span), "newText": fix.text });
                    actions.push(json!({ "title": fix.title, "kind": "quickfix", "edit": { "changes": { uri: [edit] } } }));
                }
                Value::Array(actions)
            }
            "workspace/executeCommand" => self.execute_command(prog, p),
            _ => Value::Null,
        }
    }

    /// The commands that talk to Excel are carried out by the sync thread, which answers the request itself.
    fn sync_job(req: &Request) -> Option<sync::Job> {
        if req.method != "workspace/executeCommand" {
            return None;
        }
        let args = &req.params["arguments"];
        let id = req.id.clone();
        match req.params["command"].as_str()? {
            "ras.syncNow" => Some(sync::Job::Sync {
                id,
                overwrite: args[0]["overwrite"].as_bool().unwrap_or(false),
            }),
            "ras.openInExcel" => Some(sync::Job::Open { id }),
            "ras.runMacro" => Some(sync::Job::Run {
                id,
                name: args[0].as_str()?.to_string(),
            }),
            "ras.showForm" => Some(sync::Job::ShowForm {
                id,
                name: args[0].as_str()?.to_string(),
            }),
            // `{ action: "add" | "copy" | "remove" | "rename" | "list", … }` (spec §14.16).
            "ras.sheet" if args[0]["action"] == "snapshot" => Some(sync::Job::SheetSnapshot { id }),
            "ras.sheet" => {
                sync::sheet_edit(&args[0]).map(|(edit, force)| sync::Job::Sheet { id, edit, force })
            }
            _ => None,
        }
    }

    fn generate_test(&self, prog: &Program, arg: &Value) -> Option<Value> {
        let m = self.module_for(&uri_to_path(arg["uri"].as_str()?)?)?;
        // The function named (the code lens), or the one at the position (the command palette).
        let f = match arg["name"].as_str() {
            Some(name) => *prog.modules[m]
                .fns
                .iter()
                .find(|&&f| prog.fns[f].name == name)?,
            None => {
                let md = &prog.modules[m];
                let line = arg["position"]["line"].as_u64()? as u32;
                let ch = arg["position"]["character"].as_u64()? as u32;
                let off = md.offset_of(line, ch);
                testgen::targets(prog, m).into_iter().find(|&f| {
                    prog.fns[f].decl.as_ref().is_some_and(|d| {
                        u32::from(d.span.start()) <= off && off <= u32::from(d.span.end())
                    })
                })?
            }
        };
        let file = self
            .root
            .as_ref()?
            .join(testgen::test_path(&prog.modules[m]));
        // The text of the test file: unsaved in the editor, or on disk.
        let existing = match self.open.iter().find(|(p, _)| same_file(p, &file)) {
            Some((_, (_, text))) => Some(text.clone()),
            None => std::fs::read_to_string(&file).ok(),
        };
        let existing =
            existing.map(|t| t.strip_prefix('\u{feff}').map(str::to_string).unwrap_or(t));
        let g = testgen::generate(prog, f, existing.as_deref())?;
        let base = existing.as_deref().unwrap_or("");
        let pos = |off: u32| {
            let before = &base[..off as usize];
            let line = before.matches('\n').count();
            let col: usize = before[before.rfind('\n').map_or(0, |i| i + 1)..]
                .encode_utf16()
                .count();
            json!({ "line": line, "character": col })
        };
        let edits: Vec<Value> = g
            .edits
            .iter()
            .map(|e| json!({ "range": { "start": pos(e.start), "end": pos(e.end) }, "newText": e.text }))
            .collect();
        let uri = match self.open.iter().find(|(p, _)| same_file(p, &file)) {
            Some((_, (uri, _))) => uri.clone(),
            None => path_to_uri(&file),
        };
        Some(
            json!({ "uri": uri, "path": g.path, "created": g.created, "edits": edits, "line": g.line }),
        )
    }

    fn execute_command(&self, prog: &Program, p: &Value) -> Value {
        let args = &p["arguments"];
        match p["command"].as_str().unwrap_or("") {
            "ras.showGeneratedVba" => {
                let Some((m, off)) = self.locate(&args[0]) else {
                    return Value::Null;
                };
                let md = &prog.modules[m];
                let Some(build) = &self.build else {
                    return Value::Null;
                };
                let Some(file) = build.files.iter().find(|f| f.name == md.vba_name) else {
                    return Value::Null;
                };
                let line = file
                    .vba_line_for(&md.rel_path, md.line_of(off))
                    .map(|l| l as i64 - 1)
                    .unwrap_or(-1);
                json!({ "moduleName": file.name, "text": file.code, "line": line })
            }
            // `{ uri, name }` (or `{ uri, position }`) → the skeleton of a test of the function `name` of the module `uri`
            // for its test file: `{ uri, path, created, edits, line }` (spec §14.12.10).
            "ras.generateTest" => self.generate_test(prog, &args[0]).unwrap_or(Value::Null),
            // `{ stem }` → what a new standard module `<stem>.ras` would be: `{ vbaName, error }`.
            "ras.newModuleName" => {
                let m = ras_compiler::new_module(prog, args[0]["stem"].as_str().unwrap_or(""));
                json!({ "vbaName": m.vba_name, "error": m.error })
            }
            "ras.listMacros" => json!(self
                .build
                .as_ref()
                .map(|b| b.macros.clone())
                .unwrap_or_default()),
            _ => Value::Null,
        }
    }
}

/// Runs the language server on stdin / stdout until the client shuts it down.
pub fn run_stdio() -> Res<()> {
    ras_i18n::init();
    let (conn, io_threads) = Connection::stdio();
    run(&conn)?;
    drop(conn);
    io_threads.join()?;
    Ok(())
}

fn respond(conn: &Connection, id: RequestId, result: Value) -> Res<()> {
    conn.sender.send(Message::Response(Response {
        id,
        result: Some(result),
        error: None,
    }))?;
    Ok(())
}

pub fn run(conn: &Connection) -> Res<()> {
    let (id, params) = conn.initialize_start()?;
    // The messages follow the editor's display language (`locale`, LSP 3.16), else the system's.
    // (`run_stdio` has chosen from the system already.)
    if let Some(locale) = params["locale"].as_str() {
        ras_i18n::set_lang(ras_i18n::Lang::from_tag(locale));
    }
    let root = params["workspaceFolders"][0]["uri"]
        .as_str()
        .or(params["rootUri"].as_str())
        .and_then(uri_to_path);
    conn.initialize_finish(
        id,
        json!({
            "capabilities": {
                "textDocumentSync": 1,
                "hoverProvider": true,
                "completionProvider": { "triggerCharacters": [".", "(", ",", "@", "\"", "'"] },
                "definitionProvider": true,
                "typeDefinitionProvider": true,
                "referencesProvider": true,
                "documentHighlightProvider": true,
                "renameProvider": { "prepareProvider": true },
                "signatureHelpProvider": { "triggerCharacters": ["(", ","], "retriggerCharacters": [")"] },
                "documentSymbolProvider": true,
                "workspaceSymbolProvider": true,
                "inlayHintProvider": true,
                "semanticTokensProvider": { "legend": { "tokenTypes": hints::TOKEN_TYPES, "tokenModifiers": hints::TOKEN_MODIFIERS }, "full": true },
                "foldingRangeProvider": true,
                "documentFormattingProvider": true,
                "codeActionProvider": { "codeActionKinds": ["quickfix", "source.fixAll.ras"] },
                "codeLensProvider": { "resolveProvider": false },
                "executeCommandProvider": { "commands": COMMANDS },
            },
            "serverInfo": { "name": "ras", "version": env!("CARGO_PKG_VERSION") },
        }),
    )?;
    let mut server = Server {
        root,
        open: HashMap::new(),
        prog: None,
        build: None,
        published: HashSet::new(),
    };
    server.analyze();
    server.publish_diagnostics(conn)?;
    let sender = conn.sender.clone();
    let jobs = sync::spawn(Box::new(move |m| {
        let _ = sender.send(m);
    }));
    if let Some(root) = server.root.clone().filter(|r| r.join("ras.toml").is_file()) {
        let _ = jobs.send(sync::Job::Root(root));
    }

    for msg in &conn.receiver {
        match msg {
            Message::Request(req) => {
                if conn.handle_shutdown(&req)? {
                    return Ok(());
                }
                if let Some(job) = Server::sync_job(&req) {
                    let _ = jobs.send(job);
                    continue;
                }
                match server.handle_request(&req) {
                    Ok(result) => respond(conn, req.id, result)?,
                    Err(message) => {
                        let error = ResponseError {
                            code: ErrorCode::RequestFailed as i32,
                            message,
                            data: None,
                        };
                        conn.sender.send(Message::Response(Response {
                            id: req.id,
                            result: None,
                            error: Some(error),
                        }))?;
                    }
                }
            }
            Message::Notification(n) => {
                let p = &n.params;
                let doc_path = p["textDocument"]["uri"].as_str().and_then(uri_to_path);
                let changed = match n.method.as_str() {
                    "textDocument/didOpen" => match (
                        doc_path,
                        p["textDocument"]["uri"].as_str(),
                        p["textDocument"]["text"].as_str(),
                    ) {
                        (Some(path), Some(uri), Some(text)) => {
                            let before = server.root.clone();
                            server.find_root(&path);
                            if let Some(root) =
                                server.root.clone().filter(|r| Some(r) != before.as_ref())
                            {
                                let _ = jobs.send(sync::Job::Root(root));
                            }
                            server
                                .open
                                .insert(path, (uri.to_string(), text.to_string()));
                            true
                        }
                        _ => false,
                    },
                    "textDocument/didChange" => match (
                        doc_path,
                        p["textDocument"]["uri"].as_str(),
                        p["contentChanges"]
                            .as_array()
                            .and_then(|c| c.last())
                            .and_then(|c| c["text"].as_str()),
                    ) {
                        (Some(path), Some(uri), Some(text)) => {
                            server
                                .open
                                .insert(path, (uri.to_string(), text.to_string()));
                            true
                        }
                        _ => false,
                    },
                    "textDocument/didClose" => {
                        if let Some(path) = doc_path {
                            server.open.remove(&path);
                        }
                        true
                    }
                    "textDocument/didSave" | "workspace/didChangeWatchedFiles" => {
                        let _ = jobs.send(sync::Job::Saved);
                        true
                    }
                    _ => false,
                };
                if changed {
                    server.analyze();
                    server.publish_diagnostics(conn)?;
                }
            }
            Message::Response(_) => {}
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests;
