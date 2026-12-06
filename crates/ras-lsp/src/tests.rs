use super::*;

#[test]
fn uri_round_trip() {
    assert_eq!(
        uri_to_path("file:///home/u/a%20b/%E8%A1%A8.ras").unwrap(),
        PathBuf::from("/home/u/a b/表.ras")
    );
    assert_eq!(
        uri_to_path("file:///c%3A/Users/u/a.ras").unwrap(),
        PathBuf::from("c:/Users/u/a.ras")
    );
    assert_eq!(
        path_to_uri(Path::new("/home/u/a b/表.ras")),
        "file:///home/u/a%20b/%E8%A1%A8.ras"
    );
    assert_eq!(
        path_to_uri(Path::new("C:\\Users\\u\\a.ras")),
        "file:///C:/Users/u/a.ras"
    );
    assert!(uri_to_path("untitled:Untitled-1").is_none());
}

/// Drives the server over an in-memory connection, as an editor would.
#[test]
fn serves_an_editing_session() {
    let dir = std::env::temp_dir().join(format!("ras-lsp-test-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(dir.join("ras.toml"), "[project]\nname = \"T\"\n").unwrap();
    let file = dir.join("src").join("main.ras");
    let good = "/** 2 倍にする。 */\nexport function twice(x: int): int {\n    return x * 2;\n}\n\nexport function run() {\n    const words = [\"a\"];\n    msgBox(words.join(\",\") + twice(2));\n}\n\n/** 後で実行する。 */\n@fast\nexport function later() {\n}\n";
    std::fs::write(&file, good).unwrap();
    let uri = path_to_uri(&file);

    let (server_conn, client) = Connection::memory();
    let handle = std::thread::spawn(move || run(&server_conn).map_err(|e| e.to_string()));
    let send = |m: Message| client.sender.send(m).unwrap();
    let next_id = std::cell::Cell::new(0);
    let request = |method: &str, params: Value| -> Value {
        next_id.set(next_id.get() + 1);
        let id = next_id.get();
        send(Message::Request(Request {
            id: id.into(),
            method: method.into(),
            params,
        }));
        loop {
            match client
                .receiver
                .recv_timeout(std::time::Duration::from_secs(30))
                .unwrap()
            {
                Message::Response(r) if r.id == id.into() => {
                    return r.result.unwrap_or(Value::Null)
                }
                _ => {}
            }
        }
    };
    let caps = request(
        "initialize",
        json!({ "rootUri": path_to_uri(&dir), "capabilities": {} }),
    );
    assert_eq!(caps["capabilities"]["hoverProvider"], true);
    send(Message::Notification(Notification::new(
        "initialized".into(),
        json!({}),
    )));

    // hover on `twice` at its call site shows the signature and the JSDoc
    let hover = request(
        "textDocument/hover",
        json!({ "textDocument": { "uri": uri }, "position": { "line": 7, "character": 30 } }),
    );
    let text = hover["contents"]["value"].as_str().unwrap();
    assert!(
        text.contains("function twice(x: int): int") && text.contains("2 倍にする。"),
        "{text}"
    );

    // go to definition
    let def = request(
        "textDocument/definition",
        json!({ "textDocument": { "uri": uri }, "position": { "line": 7, "character": 30 } }),
    );
    assert_eq!(def["range"]["start"]["line"], 1);

    // member completion after `words.` while typing (the buffer has a syntax error)
    let broken = good.replace("msgBox(words.join(\",\") + twice(2));", "words.");
    send(Message::Notification(Notification::new(
        "textDocument/didOpen".into(),
        json!({ "textDocument": { "uri": uri, "languageId": "ras", "version": 1, "text": broken } }),
    )));
    let comp = request(
        "textDocument/completion",
        json!({ "textDocument": { "uri": uri }, "position": { "line": 7, "character": 10 } }),
    );
    let labels: Vec<&str> = comp["items"]
        .as_array()
        .unwrap()
        .iter()
        .map(|i| i["label"].as_str().unwrap())
        .collect();
    assert!(
        labels.contains(&"map") && labels.contains(&"length") && !labels.contains(&"msgBox"),
        "{labels:?}"
    );

    // host members are completed in camelCase; a collection also offers the array-style methods
    let host = good.replace("msgBox(words.join(\",\") + twice(2));", "worksheets.");
    send(Message::Notification(Notification::new(
        "textDocument/didChange".into(),
        json!({ "textDocument": { "uri": uri, "version": 2 }, "contentChanges": [{ "text": host }] }),
    )));
    let comp = request(
        "textDocument/completion",
        json!({ "textDocument": { "uri": uri }, "position": { "line": 7, "character": 15 } }),
    );
    let labels: Vec<&str> = comp["items"]
        .as_array()
        .unwrap()
        .iter()
        .map(|i| i["label"].as_str().unwrap())
        .collect();
    assert!(
        labels.contains(&"count") && labels.contains(&"filter") && !labels.contains(&"Count"),
        "{labels:?}"
    );

    // the type library's spelling is accepted with a warning and a quick fix
    let cased = good.replace("msgBox(", "MsgBox(");
    send(Message::Notification(Notification::new(
        "textDocument/didChange".into(),
        json!({ "textDocument": { "uri": uri, "version": 2 }, "contentChanges": [{ "text": cased }] }),
    )));
    let actions = request(
        "textDocument/codeAction",
        json!({ "textDocument": { "uri": uri }, "range": { "start": { "line": 7, "character": 5 }, "end": { "line": 7, "character": 5 } }, "context": { "diagnostics": [] } }),
    );
    assert_eq!(
        actions[0]["edit"]["changes"][&uri][0]["newText"], "msgBox",
        "{actions}"
    );
    let hover = request(
        "textDocument/hover",
        json!({ "textDocument": { "uri": uri }, "position": { "line": 7, "character": 5 } }),
    );
    assert!(
        hover["contents"]["value"]
            .as_str()
            .unwrap()
            .contains("function msgBox(")
            && hover["contents"]["value"]
                .as_str()
                .unwrap()
                .contains("// VBA: MsgBox"),
        "{hover}"
    );

    // diagnostics follow the edits: an error appears and is cleared again
    let with_error = good.replace("return x * 2;", "return \"s\";");
    send(Message::Notification(Notification::new(
        "textDocument/didChange".into(),
        json!({ "textDocument": { "uri": uri, "version": 2 }, "contentChanges": [{ "text": with_error }] }),
    )));
    let mut saw_error = false;
    send(Message::Notification(Notification::new(
        "textDocument/didChange".into(),
        json!({ "textDocument": { "uri": uri, "version": 3 }, "contentChanges": [{ "text": good }] }),
    )));
    let symbols = {
        next_id.set(next_id.get() + 1);
        let id = next_id.get();
        send(Message::Request(Request {
            id: id.into(),
            method: "textDocument/documentSymbol".into(),
            params: json!({ "textDocument": { "uri": uri } }),
        }));
        let mut last_diags: Option<usize> = None;
        loop {
            match client
                .receiver
                .recv_timeout(std::time::Duration::from_secs(30))
                .unwrap()
            {
                Message::Notification(n)
                    if n.method == "textDocument/publishDiagnostics" && n.params["uri"] == uri =>
                {
                    let errors = n.params["diagnostics"]
                        .as_array()
                        .unwrap()
                        .iter()
                        .filter(|d| d["severity"] == 1)
                        .count();
                    saw_error |= errors > 0;
                    last_diags = Some(errors);
                }
                Message::Response(r) if r.id == id.into() => {
                    assert_eq!(last_diags, Some(0), "errors must be cleared after the fix");
                    break r.result.unwrap();
                }
                _ => {}
            }
        }
    };
    assert!(saw_error, "the type error must have been published");
    let names: Vec<&str> = symbols
        .as_array()
        .unwrap()
        .iter()
        .map(|s| s["name"].as_str().unwrap())
        .collect();
    assert_eq!(names, vec!["twice", "run", "later"]);

    // generated VBA for the cursor position, and the macro list
    let vba = request(
        "workspace/executeCommand",
        json!({ "command": "ras.showGeneratedVba", "arguments": [{ "textDocument": { "uri": uri }, "position": { "line": 2, "character": 4 } }] }),
    );
    assert_eq!(vba["moduleName"], "Main");
    let line = vba["line"].as_i64().unwrap();
    assert!(
        vba["text"]
            .as_str()
            .unwrap()
            .lines()
            .nth(line as usize)
            .unwrap()
            .contains("twice = x * 2&"),
        "{vba}"
    );
    let macros = request(
        "workspace/executeCommand",
        json!({ "command": "ras.listMacros", "arguments": [] }),
    );
    assert_eq!(macros, json!(["Main.run", "Main.later"]));

    // run / debug lenses above the functions that can be started on their own
    let lenses = request(
        "textDocument/codeLens",
        json!({ "textDocument": { "uri": uri } }),
    );
    let runs: Vec<(u64, String, Value)> = lenses
        .as_array()
        .unwrap()
        .iter()
        .filter(|l| {
            l["command"]["command"] != "" && l["command"]["command"] != "ras.client.generateTest"
        })
        .map(|l| {
            (
                l["range"]["start"]["line"].as_u64().unwrap(),
                l["command"]["command"].as_str().unwrap().to_string(),
                l["command"]["arguments"][0].clone(),
            )
        })
        .collect();
    let mut expected = vec![];
    if cfg!(windows) {
        expected.push((5, "ras.client.runMacro".to_string(), json!("Main.run")));
    }
    expected.push((
        5,
        "ras.debug.start".to_string(),
        json!({ "entry": "Main.run", "uri": uri }),
    ));
    if cfg!(windows) {
        expected.push((11, "ras.client.runMacro".to_string(), json!("Main.later")));
    }
    expected.push((
        11,
        "ras.debug.start".to_string(),
        json!({ "entry": "Main.later", "uri": uri }),
    ));
    assert_eq!(
        runs, expected,
        "twice takes an argument, so it gets no lens; later's sits on its decorator: {lenses}"
    );
    let sync = request(
        "workspace/executeCommand",
        json!({ "command": "ras.syncNow", "arguments": [] }),
    );
    assert_eq!(sync["ok"], false);

    // formatting
    let messy = good.replace("    return x * 2;", "return x * 2;");
    send(Message::Notification(Notification::new(
        "textDocument/didChange".into(),
        json!({ "textDocument": { "uri": uri, "version": 4 }, "contentChanges": [{ "text": messy }] }),
    )));
    let edits = request(
        "textDocument/formatting",
        json!({ "textDocument": { "uri": uri }, "options": { "tabSize": 4, "insertSpaces": true } }),
    );
    assert_eq!(edits[0]["newText"].as_str().unwrap(), good);

    // formatting also applies the W0304 fixes, and so does `source.fixAll` on save
    let messy_cased = messy.replace("msgBox(", "MsgBox(");
    send(Message::Notification(Notification::new(
        "textDocument/didChange".into(),
        json!({ "textDocument": { "uri": uri, "version": 5 }, "contentChanges": [{ "text": messy_cased }] }),
    )));
    let edits = request(
        "textDocument/formatting",
        json!({ "textDocument": { "uri": uri }, "options": { "tabSize": 4, "insertSpaces": true } }),
    );
    assert_eq!(edits[0]["newText"].as_str().unwrap(), good);
    let fix_all = request(
        "textDocument/codeAction",
        json!({ "textDocument": { "uri": uri }, "range": { "start": { "line": 0, "character": 0 }, "end": { "line": 0, "character": 0 } }, "context": { "diagnostics": [], "only": ["source.fixAll"] } }),
    );
    assert_eq!(fix_all[0]["kind"], "source.fixAll.ras", "{fix_all}");
    assert_eq!(
        fix_all[0]["edit"]["changes"][&uri][0]["newText"], "msgBox",
        "{fix_all}"
    );
    let organize = request(
        "textDocument/codeAction",
        json!({ "textDocument": { "uri": uri }, "range": { "start": { "line": 0, "character": 0 }, "end": { "line": 0, "character": 0 } }, "context": { "diagnostics": [], "only": ["source.organizeImports"] } }),
    );
    assert_eq!(organize, json!([]));

    request("shutdown", Value::Null);
    send(Message::Notification(Notification::new(
        "exit".into(),
        Value::Null,
    )));
    handle.join().unwrap().unwrap();
    let _ = std::fs::remove_dir_all(&dir);
}

/// Argument names are offered inside an argument list (spec §3.3).
#[test]
fn completes_named_arguments() {
    let dir = std::env::temp_dir().join(format!("ras-lsp-named-test-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(dir.join("ras.toml"), "[project]\nname = \"T\"\n").unwrap();
    let file = dir.join("src").join("main.ras");
    let head = "function label(a: int, b: int = 2, c: string = \"x\"): string {\n    return c;\n}\n\nfunction first<T>(xs: T[], fallback?: T): T {\n    return xs[0];\n}\n\nfunction lastRow(this: Excel.Worksheet, col: int = 1): int {\n    return col;\n}\n\nclass Point {\n    x: double;\n    y: double;\n    constructor(x: double, y: double = 0) {\n        this.x = x;\n        this.y = y;\n    }\n}\n\nexport function run(ws: Excel.Worksheet) {\n    ";
    std::fs::write(&file, format!("{head}\n}}\n")).unwrap();
    let uri = path_to_uri(&file);

    let (server_conn, client) = Connection::memory();
    let handle = std::thread::spawn(move || run(&server_conn).map_err(|e| e.to_string()));
    let send = |m: Message| client.sender.send(m).unwrap();
    let next_id = std::cell::Cell::new(0);
    let request = |method: &str, params: Value| -> Value {
        next_id.set(next_id.get() + 1);
        let id = next_id.get();
        send(Message::Request(Request {
            id: id.into(),
            method: method.into(),
            params,
        }));
        loop {
            match client
                .receiver
                .recv_timeout(std::time::Duration::from_secs(30))
                .unwrap()
            {
                Message::Response(r) if r.id == id.into() => {
                    return r.result.unwrap_or(Value::Null)
                }
                _ => {}
            }
        }
    };
    request(
        "initialize",
        json!({ "rootUri": path_to_uri(&dir), "capabilities": {} }),
    );
    send(Message::Notification(Notification::new(
        "initialized".into(),
        json!({}),
    )));
    let version = std::cell::Cell::new(0);
    // Completion at the end of `typed` (written in `run`), optionally triggered by a character.
    let complete = |typed: &str, trigger: Option<&str>| -> (Vec<String>, Value) {
        version.set(version.get() + 1);
        let text = format!("{head}{typed}\n}}\n");
        send(Message::Notification(Notification::new(
            "textDocument/didChange".into(),
            json!({ "textDocument": { "uri": uri, "version": version.get() }, "contentChanges": [{ "text": text }] }),
        )));
        let line = text[..head.len() + typed.len()].matches('\n').count();
        let character = typed.rsplit('\n').next().unwrap().encode_utf16().count() + 4;
        let mut params = json!({ "textDocument": { "uri": uri }, "position": { "line": line, "character": character } });
        if let Some(c) = trigger {
            params["context"] = json!({ "triggerKind": 2, "triggerCharacter": c });
        }
        let comp = request("textDocument/completion", params);
        let labels = comp["items"]
            .as_array()
            .unwrap()
            .iter()
            .map(|i| i["label"].as_str().unwrap().to_string())
            .collect();
        (labels, comp)
    };
    let named = |labels: &[String]| -> Vec<String> {
        labels
            .iter()
            .filter(|l| l.ends_with(':'))
            .cloned()
            .collect()
    };

    // typing `(` offers only the names, inserted as `name: `
    let (labels, comp) = complete("label(", Some("("));
    assert_eq!(labels, ["a:", "b:", "c:"]);
    assert_eq!(comp["isIncomplete"], true);
    assert_eq!(comp["items"][0]["insertText"], "a: ");
    assert_eq!(comp["items"][0]["filterText"], "a");
    assert!(
        comp["items"][1]["detail"]
            .as_str()
            .unwrap()
            .contains("省略可"),
        "{comp}"
    );

    // parameters given positionally are left out; ordinary names are offered too
    let (labels, _) = complete("label(1, ", Some(","));
    assert_eq!(labels, ["b:", "c:"]);
    let (labels, _) = complete("label(1, b", None);
    assert_eq!(named(&labels), ["b:", "c:"]);
    assert!(labels.iter().any(|l| l == "ws"), "{labels:?}");

    // after a named argument only the remaining names can follow
    let (labels, _) = complete("label(c: \"a, b\", ", None);
    assert_eq!(labels, ["a:", "b:"]);
    let (labels, _) = complete("const s = label(a: label(1), ", Some(","));
    assert_eq!(labels, ["b:", "c:"]);

    // the value of a named argument, nested parentheses and other brackets are not argument names
    assert!(named(&complete("label(a: ", None).0).is_empty());
    assert!(complete("label((", Some("(")).0.is_empty());
    assert!(complete("const xs = [1, ", Some(",")).0.is_empty());
    assert!(complete("if (", Some("(")).0.is_empty());

    // extension methods (without `this`), constructors and host functions
    assert_eq!(complete("ws.lastRow(", Some("(")).0, ["col:"]);
    assert_eq!(complete("lastRow(", Some("(")).0, ["col:"]);
    assert_eq!(
        complete("const n = first<int>([1], ", Some(",")).0,
        ["fallback:"]
    );
    assert_eq!(complete("const p = new Point(1, ", Some(",")).0, ["y:"]);
    let (labels, _) = complete("msgBox(\"x\", ", Some(","));
    assert!(
        labels.iter().any(|l| l == "title:") && !labels.iter().any(|l| l == "prompt:"),
        "{labels:?}"
    );
    let (labels, _) = complete("ws.range(\"A:A\").find(\"x\", ", Some(","));
    assert!(
        labels.iter().any(|l| l == "lookAt:") && !labels.iter().any(|l| l == "what:"),
        "{labels:?}"
    );

    // in the formula of `` fx`…` ``: Excel's functions, `NAME(` replacing the word written
    // (with its `.`), then the signature (spec §2.7)
    let (labels, comp) = complete("const v = fx`1 + stdev.", None);
    assert!(labels.iter().any(|l| l == "STDEV.S"), "{labels:?}");
    assert!(
        !labels.iter().any(|l| l == "ws" || l == "label"),
        "{labels:?}"
    );
    let item = comp["items"]
        .as_array()
        .unwrap()
        .iter()
        .find(|i| i["label"] == "STDEV.S")
        .unwrap();
    assert_eq!(item["textEdit"]["newText"], "STDEV.S(");
    assert_eq!(
        item["textEdit"]["range"]["end"]["character"]
            .as_u64()
            .unwrap()
            - item["textEdit"]["range"]["start"]["character"]
                .as_u64()
                .unwrap(),
        "stdev.".len() as u64
    );
    assert_eq!(
        item["command"]["command"],
        "editor.action.triggerParameterHints"
    );
    assert!(complete("const v = fx`VLOOKUP(", Some("(")).0.is_empty());
    assert!(complete("const v = fx`COUNTIF(A:A, \"su", None)
        .0
        .is_empty());
    // `${…}` is RAS again
    let (labels, _) = complete("const v = fx`SUM(${w", None);
    assert!(labels.iter().any(|l| l == "ws"), "{labels:?}");
    let typed = "const v = fx`VLOOKUP(A1, B:C, ";
    complete(typed, None);
    let line = head.matches('\n').count();
    let character = typed.encode_utf16().count() as u32 + 4;
    let sig = request(
        "textDocument/signatureHelp",
        json!({ "textDocument": { "uri": uri }, "position": { "line": line, "character": character } }),
    );
    assert_eq!(
        sig["signatures"][0]["label"],
        "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])"
    );
    assert_eq!(sig["activeParameter"], 2, "{sig}");
    let hover = request(
        "textDocument/hover",
        json!({ "textDocument": { "uri": uri }, "position": { "line": line, "character": 4 + 15 } }),
    );
    assert!(
        hover["contents"]["value"]
            .as_str()
            .unwrap()
            .contains("VLOOKUP(lookup_value"),
        "{hover}"
    );

    request("shutdown", Value::Null);
    send(Message::Notification(Notification::new(
        "exit".into(),
        Value::Null,
    )));
    handle.join().unwrap().unwrap();
    let _ = std::fs::remove_dir_all(&dir);
}

/// References, highlights, rename, parameter information and the other navigation requests (spec §16.2).
#[test]
fn finds_references_and_renames() {
    let dir = std::env::temp_dir().join(format!("ras-lsp-refs-test-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(dir.join("ras.toml"), "[project]\nname = \"T\"\n").unwrap();
    let util_file = dir.join("src").join("util.ras");
    let main_file = dir.join("src").join("main.ras");
    let util = "/**\n * 2 倍にする。\n * @param x 元の値\n */\nexport function twice(x: int, byref out: int): int {\n    out = x * 2;\n    return out;\n}\n\nexport class Point {\n    x: double = 0;\n}\n";
    let main = "import { twice, Point } from \"src/util\";\n\nexport function run() {\n    let r = 0;\n    const a = twice(1, r);\n    const p: Point = new Point();\n    msgBox(twice(a, r) + p.x);\n}\n";
    std::fs::write(&util_file, util).unwrap();
    std::fs::write(&main_file, main).unwrap();
    let (util_uri, main_uri) = (path_to_uri(&util_file), path_to_uri(&main_file));

    let (server_conn, client) = Connection::memory();
    let handle = std::thread::spawn(move || run(&server_conn).map_err(|e| e.to_string()));
    let send = |m: Message| client.sender.send(m).unwrap();
    let next_id = std::cell::Cell::new(0);
    let call = |method: &str, params: Value| -> Response {
        next_id.set(next_id.get() + 1);
        let id = next_id.get();
        send(Message::Request(Request {
            id: id.into(),
            method: method.into(),
            params,
        }));
        loop {
            match client
                .receiver
                .recv_timeout(std::time::Duration::from_secs(30))
                .unwrap()
            {
                Message::Response(r) if r.id == id.into() => return r,
                _ => {}
            }
        }
    };
    let request = |method: &str, params: Value| -> Value {
        call(method, params).result.unwrap_or(Value::Null)
    };
    let at = |uri: &str, line: u32, character: u32| json!({ "textDocument": { "uri": uri }, "position": { "line": line, "character": character } });
    let caps = request(
        "initialize",
        json!({ "rootUri": path_to_uri(&dir), "capabilities": {} }),
    );
    for cap in [
        "referencesProvider",
        "documentHighlightProvider",
        "renameProvider",
        "signatureHelpProvider",
        "typeDefinitionProvider",
        "workspaceSymbolProvider",
        "inlayHintProvider",
        "semanticTokensProvider",
        "foldingRangeProvider",
    ] {
        assert!(!caps["capabilities"][cap].is_null(), "{cap}: {caps}");
    }
    send(Message::Notification(Notification::new(
        "initialized".into(),
        json!({}),
    )));
    send(Message::Notification(Notification::new(
        "textDocument/didOpen".into(),
        json!({ "textDocument": { "uri": main_uri, "languageId": "ras", "version": 1, "text": main } }),
    )));

    // references of `twice` from a call in main.ras: the declaration, the import and two calls
    let refs = request(
        "textDocument/references",
        json!({ "textDocument": { "uri": main_uri }, "position": { "line": 4, "character": 15 }, "context": { "includeDeclaration": true } }),
    );
    let found: Vec<(String, u64)> = refs
        .as_array()
        .unwrap()
        .iter()
        .map(|r| {
            (
                r["uri"].as_str().unwrap().to_string(),
                r["range"]["start"]["line"].as_u64().unwrap(),
            )
        })
        .collect();
    assert_eq!(
        found,
        vec![
            (main_uri.clone(), 0),
            (main_uri.clone(), 4),
            (main_uri.clone(), 6),
            (util_uri.clone(), 4)
        ],
        "{refs}"
    );
    let refs = request(
        "textDocument/references",
        json!({ "textDocument": { "uri": main_uri }, "position": { "line": 4, "character": 15 }, "context": { "includeDeclaration": false } }),
    );
    assert_eq!(refs.as_array().unwrap().len(), 3);

    // highlights of `r` in run: the declaration and the byref uses
    let hl = request("textDocument/documentHighlight", at(&main_uri, 3, 8));
    let kinds: Vec<u64> = hl
        .as_array()
        .unwrap()
        .iter()
        .map(|h| h["kind"].as_u64().unwrap())
        .collect();
    assert_eq!(kinds, vec![3, 2, 2], "{hl}");

    // rename `twice` across both files
    let prep = request("textDocument/prepareRename", at(&main_uri, 6, 12));
    assert_eq!(prep["placeholder"], "twice", "{prep}");
    let edit = request(
        "textDocument/rename",
        json!({ "textDocument": { "uri": main_uri }, "position": { "line": 6, "character": 12 }, "newName": "doubled" }),
    );
    assert_eq!(
        edit["changes"][&main_uri].as_array().unwrap().len(),
        3,
        "{edit}"
    );
    assert_eq!(
        edit["changes"][&util_uri].as_array().unwrap().len(),
        1,
        "{edit}"
    );
    assert_eq!(edit["changes"][&util_uri][0]["newText"], "doubled");
    // a rename the server refuses comes back as an error with the reason
    let refused = call(
        "textDocument/rename",
        json!({ "textDocument": { "uri": main_uri }, "position": { "line": 6, "character": 12 }, "newName": "Dim" }),
    );
    let error = refused.error.expect("an error");
    assert!(error.message.contains("予約語"), "{}", error.message);
    let refused = call("textDocument/prepareRename", at(&main_uri, 6, 6));
    assert!(
        refused.error.is_some(),
        "msgBox is declared in the type definitions"
    );

    // parameter information inside `twice(a, |`
    let help = request("textDocument/signatureHelp", at(&main_uri, 6, 20));
    assert_eq!(
        help["signatures"][0]["label"], "twice(x: int, byref out: int): int",
        "{help}"
    );
    assert_eq!(help["activeParameter"], 1, "{help}");
    assert!(
        help["signatures"][0]["documentation"]["value"]
            .as_str()
            .unwrap()
            .contains("2 倍にする。"),
        "{help}"
    );
    assert_eq!(
        help["signatures"][0]["parameters"][0]["label"],
        json!([6, 12])
    );
    assert_eq!(
        help["signatures"][0]["parameters"][0]["documentation"]["value"],
        "元の値"
    );

    // type definition of `p` goes to class Point
    let def = request("textDocument/typeDefinition", at(&main_uri, 6, 25));
    assert_eq!(def["uri"], util_uri, "{def}");
    assert_eq!(def["range"]["start"]["line"], 9);

    // workspace symbols
    let syms = request("workspace/symbol", json!({ "query": "twi" }));
    assert_eq!(syms.as_array().unwrap().len(), 1, "{syms}");
    assert_eq!(syms[0]["name"], "twice");

    // inlay hints: the inferred type of `a` and `byref` at both calls
    let hints = request(
        "textDocument/inlayHint",
        json!({ "textDocument": { "uri": main_uri }, "range": { "start": { "line": 0, "character": 0 }, "end": { "line": 8, "character": 0 } } }),
    );
    let labels: Vec<&str> = hints
        .as_array()
        .unwrap()
        .iter()
        .map(|h| h["label"].as_str().unwrap())
        .collect();
    assert_eq!(labels, vec![": int", ": int", "byref", "byref"], "{hints}");

    // a name of another module that is not imported: a quick fix and a completion add the import
    let unimported = "export function run() {\n    const q = new Point();\n    tw\n}\n";
    send(Message::Notification(Notification::new(
        "textDocument/didChange".into(),
        json!({ "textDocument": { "uri": main_uri, "version": 2 }, "contentChanges": [{ "text": unimported }] }),
    )));
    let actions = request(
        "textDocument/codeAction",
        json!({ "textDocument": { "uri": main_uri }, "range": { "start": { "line": 1, "character": 20 }, "end": { "line": 1, "character": 20 } }, "context": { "diagnostics": [] } }),
    );
    assert_eq!(
        actions[0]["title"], "\"src/util\" から `Point` をインポート",
        "{actions}"
    );
    assert_eq!(
        actions[0]["edit"]["changes"][&main_uri][0]["newText"],
        "import { Point } from \"src/util\";\n"
    );
    let comp = request("textDocument/completion", at(&main_uri, 2, 6));
    let item = comp["items"]
        .as_array()
        .unwrap()
        .iter()
        .find(|i| i["label"] == "twice")
        .expect("twice is offered");
    assert_eq!(
        item["additionalTextEdits"][0]["newText"], "import { twice } from \"src/util\";\n",
        "{item}"
    );
    send(Message::Notification(Notification::new(
        "textDocument/didChange".into(),
        json!({ "textDocument": { "uri": main_uri, "version": 3 }, "contentChanges": [{ "text": main }] }),
    )));

    // semantic tokens and folding ranges
    let toks = request(
        "textDocument/semanticTokens/full",
        json!({ "textDocument": { "uri": main_uri } }),
    );
    assert!(
        toks["data"]
            .as_array()
            .is_some_and(|d| !d.is_empty() && d.len() % 5 == 0),
        "{toks}"
    );
    let folds = request(
        "textDocument/foldingRange",
        json!({ "textDocument": { "uri": main_uri } }),
    );
    assert!(
        folds
            .as_array()
            .unwrap()
            .iter()
            .any(|f| f["startLine"] == 2 && f["endLine"] == 6),
        "{folds}"
    );

    request("shutdown", Value::Null);
    send(Message::Notification(Notification::new(
        "exit".into(),
        Value::Null,
    )));
    handle.join().unwrap().unwrap();
    let _ = std::fs::remove_dir_all(&dir);
}

/// Without the workbook open in Excel the sync thread reports "not connected" and the commands say why.
#[test]
fn reports_sync_status_when_the_workbook_is_not_open() {
    let dir = std::env::temp_dir().join(format!("ras-lsp-sync-test-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("ras.toml"),
        "[project]\nname = \"T\"\nworkbook = \"Book.xlsm\"\n",
    )
    .unwrap();
    std::fs::write(
        dir.join("src").join("main.ras"),
        "export function run() {\n}\n",
    )
    .unwrap();

    let (server_conn, client) = Connection::memory();
    let handle = std::thread::spawn(move || run(&server_conn).map_err(|e| e.to_string()));
    let send = |m: Message| client.sender.send(m).unwrap();
    let mut status = None;
    let mut wait_for = |id: i32| loop {
        match client
            .receiver
            .recv_timeout(std::time::Duration::from_secs(30))
            .unwrap()
        {
            Message::Response(r) if r.id == id.into() => return r.result.unwrap_or(Value::Null),
            Message::Notification(n) if n.method == "ras/syncStatus" => status = Some(n.params),
            _ => {}
        }
    };
    send(Message::Request(Request {
        id: 1.into(),
        method: "initialize".into(),
        params: json!({ "rootUri": path_to_uri(&dir), "capabilities": {} }),
    }));
    wait_for(1);
    send(Message::Notification(Notification::new(
        "initialized".into(),
        json!({}),
    )));
    send(Message::Notification(Notification::new(
        "textDocument/didSave".into(),
        json!({ "textDocument": { "uri": path_to_uri(&dir.join("src").join("main.ras")) } }),
    )));
    send(Message::Request(Request {
        id: 2.into(),
        method: "workspace/executeCommand".into(),
        params: json!({ "command": "ras.syncNow", "arguments": [] }),
    }));
    let sync = wait_for(2);
    assert_eq!(sync["ok"], false, "{sync}");
    assert!(
        sync["message"].as_str().is_some_and(|m| !m.is_empty()),
        "{sync}"
    );
    assert_eq!(
        sync["offline"], true,
        "no Excel has the workbook: the editor writes to the file instead: {sync}"
    );
    send(Message::Request(Request {
        id: 3.into(),
        method: "workspace/executeCommand".into(),
        params: json!({ "command": "ras.runMacro", "arguments": ["Main.run"] }),
    }));
    assert_eq!(wait_for(3)["ok"], false);
    send(Message::Request(Request {
        id: 4.into(),
        method: "shutdown".into(),
        params: Value::Null,
    }));
    wait_for(4);
    let status = status.expect("a ras/syncStatus notification");
    assert_eq!(status["connected"], false, "{status}");
    assert_eq!(status["pending"], 0, "{status}");
    assert!(
        status["workbook"]
            .as_str()
            .is_some_and(|w| w.ends_with("Book.xlsm")),
        "{status}"
    );
    send(Message::Notification(Notification::new(
        "exit".into(),
        Value::Null,
    )));
    handle.join().unwrap().unwrap();
    let _ = std::fs::remove_dir_all(&dir);
}

/// A form's code-behind gets one run / debug pair at its top, which shows the form (spec §14.10.7).
#[test]
fn form_code_behind_has_a_run_lens_for_the_form() {
    let dir = std::env::temp_dir().join(format!("ras-lsp-form-lens-test-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::create_dir_all(dir.join("forms")).unwrap();
    std::fs::write(dir.join("ras.toml"), "[project]\nname = \"T\"\n").unwrap();
    std::fs::write(
        dir.join("src").join("main.ras"),
        "export function run() {\n    frmInput.show();\n}\n",
    )
    .unwrap();
    std::fs::write(
            dir.join("forms").join("frmInput.form.json"),
            r#"{ "schemaVersion": 1, "kind": "ras.userform", "form": { "name": "frmInput" }, "controls": [{ "id": "ok", "name": "btnOK", "type": "CommandButton" }] }"#,
        )
        .unwrap();
    let file = dir.join("forms").join("frmInput.ras");
    let text = "@on(\"btnOK.Click\")\nfunction ok() {\n    unload(this);\n}\n\nexport function value(): string {\n    return \"\";\n}\n";
    std::fs::write(&file, text).unwrap();
    let uri = path_to_uri(&file);

    let (server_conn, client) = Connection::memory();
    let handle = std::thread::spawn(move || run(&server_conn).map_err(|e| e.to_string()));
    let send = |m: Message| client.sender.send(m).unwrap();
    let next_id = std::cell::Cell::new(0);
    let request = |method: &str, params: Value| -> Value {
        next_id.set(next_id.get() + 1);
        let id = next_id.get();
        send(Message::Request(Request {
            id: id.into(),
            method: method.into(),
            params,
        }));
        loop {
            match client
                .receiver
                .recv_timeout(std::time::Duration::from_secs(30))
                .unwrap()
            {
                Message::Response(r) if r.id == id.into() => {
                    return r.result.unwrap_or(Value::Null)
                }
                _ => {}
            }
        }
    };
    request(
        "initialize",
        json!({ "rootUri": path_to_uri(&dir), "capabilities": {} }),
    );
    send(Message::Notification(Notification::new(
        "initialized".into(),
        json!({}),
    )));
    send(Message::Notification(Notification::new(
        "textDocument/didOpen".into(),
        json!({ "textDocument": { "uri": uri, "languageId": "ras", "version": 1, "text": text } }),
    )));
    let lenses = request(
        "textDocument/codeLens",
        json!({ "textDocument": { "uri": uri } }),
    );
    let runs: Vec<(u64, String, Value)> = lenses
        .as_array()
        .unwrap()
        .iter()
        .filter(|l| l["command"]["command"] != "")
        .map(|l| {
            (
                l["range"]["start"]["line"].as_u64().unwrap(),
                l["command"]["command"].as_str().unwrap().to_string(),
                l["command"]["arguments"][0].clone(),
            )
        })
        .collect();
    let mut expected = vec![];
    if cfg!(windows) {
        expected.push((0, "ras.client.showForm".to_string(), json!("frmInput")));
    }
    expected.push((
        0,
        "ras.debug.start".to_string(),
        json!({ "entry": "frmInput.show", "uri": uri }),
    ));
    assert_eq!(
        runs, expected,
        "the exported function of the form gets no lens of its own: {lenses}"
    );
    // The server advertises the command that shows a form in Excel.
    assert!(COMMANDS.contains(&"ras.showForm"));

    request("shutdown", Value::Null);
    send(Message::Notification(Notification::new(
        "exit".into(),
        Value::Null,
    )));
    handle.join().unwrap().unwrap();
    let _ = std::fs::remove_dir_all(&dir);
}

/// "テストを生成" above the exported functions of `src/`, and the command that writes the
/// skeleton of the test into the test file (spec §14.12.10).
#[test]
fn generate_test_lens_and_command() {
    let dir = std::env::temp_dir().join(format!("ras-lsp-testgen-test-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::create_dir_all(dir.join("test")).unwrap();
    std::fs::write(dir.join("ras.toml"), "[project]\nname = \"T\"\n").unwrap();
    let file = dir.join("src").join("calc.ras");
    let text = "export function sumTo(n: int): int {\n    return n;\n}\n\nfunction hidden() {}\n";
    std::fs::write(&file, text).unwrap();
    let uri = path_to_uri(&file);
    // An unsaved test file in the editor is the one added to.
    let test_file = dir.join("test").join("calc.test.ras");
    let test_uri = path_to_uri(&test_file);
    let test_text = "describe(\"other\", () => {});\n";

    let (server_conn, client) = Connection::memory();
    let handle = std::thread::spawn(move || run(&server_conn).map_err(|e| e.to_string()));
    let send = |m: Message| client.sender.send(m).unwrap();
    let next_id = std::cell::Cell::new(0);
    let request = |method: &str, params: Value| -> Value {
        next_id.set(next_id.get() + 1);
        let id = next_id.get();
        send(Message::Request(Request {
            id: id.into(),
            method: method.into(),
            params,
        }));
        loop {
            match client
                .receiver
                .recv_timeout(std::time::Duration::from_secs(30))
                .unwrap()
            {
                Message::Response(r) if r.id == id.into() => {
                    return r.result.unwrap_or(Value::Null)
                }
                _ => {}
            }
        }
    };
    request(
        "initialize",
        json!({ "rootUri": path_to_uri(&dir), "capabilities": {} }),
    );
    send(Message::Notification(Notification::new(
        "initialized".into(),
        json!({}),
    )));
    send(Message::Notification(Notification::new(
        "textDocument/didOpen".into(),
        json!({ "textDocument": { "uri": uri, "languageId": "ras", "version": 1, "text": text } }),
    )));
    let lenses = request(
        "textDocument/codeLens",
        json!({ "textDocument": { "uri": uri } }),
    );
    let gen: Vec<&Value> = lenses
        .as_array()
        .unwrap()
        .iter()
        .filter(|l| l["command"]["command"] == "ras.client.generateTest")
        .collect();
    assert_eq!(gen.len(), 1, "{lenses}");
    assert_eq!(gen[0]["range"]["start"]["line"], 0);
    assert_eq!(
        gen[0]["command"]["arguments"][0],
        json!({ "uri": uri, "name": "sumTo" })
    );
    assert!(COMMANDS.contains(&"ras.generateTest"));

    // No test file yet: the whole file is created.
    let r = request(
        "workspace/executeCommand",
        json!({ "command": "ras.generateTest", "arguments": [{ "uri": uri, "name": "sumTo" }] }),
    );
    assert_eq!(r["created"], true, "{r}");
    assert_eq!(r["path"], "test/calc.test.ras");
    assert_eq!(r["uri"], test_uri);
    assert_eq!(r["line"], 3);
    assert!(r["edits"][0]["newText"]
        .as_str()
        .unwrap()
        .starts_with("import { sumTo } from \"src/calc\";\n"));

    send(Message::Notification(Notification::new(
        "textDocument/didOpen".into(),
        json!({ "textDocument": { "uri": test_uri, "languageId": "ras", "version": 1, "text": test_text } }),
    )));
    let r = request(
        "workspace/executeCommand",
        json!({ "command": "ras.generateTest", "arguments": [{ "uri": uri, "name": "sumTo" }] }),
    );
    assert_eq!(r["created"], false, "{r}");
    let at = request(
        "workspace/executeCommand",
        json!({ "command": "ras.generateTest", "arguments": [{ "uri": uri, "position": { "line": 1, "character": 4 } }] }),
    );
    assert_eq!(at, r, "the function at the position");
    let none = request(
        "workspace/executeCommand",
        json!({ "command": "ras.generateTest", "arguments": [{ "uri": uri, "position": { "line": 4, "character": 2 } }] }),
    );
    assert_eq!(none, Value::Null, "not exported");
    let edits = r["edits"].as_array().unwrap();
    assert_eq!(edits.len(), 2, "{r}");
    assert_eq!(
        edits[0]["range"]["start"],
        json!({ "line": 0, "character": 0 })
    );
    assert_eq!(
        edits[1]["range"]["start"],
        json!({ "line": 1, "character": 0 })
    );

    request("shutdown", Value::Null);
    send(Message::Notification(Notification::new(
        "exit".into(),
        Value::Null,
    )));
    handle.join().unwrap().unwrap();
    let _ = std::fs::remove_dir_all(&dir);
}

/// The test files are analysed with the project (the API of tests is known in them, spec
/// §14.12.2), but they are not built into the VBA, and an error in one does not stop the
/// VBA from being built.
#[test]
fn test_files_are_analysed_but_not_built() {
    let dir = std::env::temp_dir().join(format!("ras-lsp-tests-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::create_dir_all(dir.join("test")).unwrap();
    std::fs::write(dir.join("ras.toml"), "[project]\nname = \"T\"\n").unwrap();
    std::fs::write(
        dir.join("src").join("calc.ras"),
        "export function twice(n: int): int {\n    return n * 2;\n}\n",
    )
    .unwrap();
    let test_file = dir.join("test").join("calc.test.ras");
    std::fs::write(
            &test_file,
            "import { twice } from \"src/calc\";\n\ndescribe(\"twice\", () => {\n    test(\"of 2\", () => {\n        expect(twice(2)).toBe(4);\n    });\n});\n",
        )
        .unwrap();
    let mut server = Server {
        root: Some(dir.clone()),
        open: HashMap::new(),
        prog: None,
        build: None,
        published: HashSet::new(),
    };
    let errors = |server: &Server| -> Vec<String> {
        let prog = server.prog.as_ref().unwrap();
        prog.diagnostics
            .iter()
            .filter(|d| d.is_error())
            .map(|d| format!("{} {}", d.code, d.message))
            .collect()
    };

    server.analyze();
    assert_eq!(errors(&server), Vec::<String>::new());
    let prog = server.prog.as_ref().unwrap();
    let m = server
        .module_for(&test_file)
        .expect("the test file is a module");
    assert!(prog.modules[m].is_test());
    // No "Debug" lens: tests run with `ras test`.
    assert!(Server::run_lenses(prog, m, "file:///t").is_empty());
    let build = server.build.as_ref().unwrap();
    assert!(
        build.files.iter().any(|f| f.name == "Calc"),
        "{:?}",
        build.files.iter().map(|f| &f.name).collect::<Vec<_>>()
    );
    assert!(build.files.iter().all(|f| !f.code.contains("describe")));

    // An error in the test (unsaved, in the editor) is reported, and the VBA is still built.
    let broken = "test(\"bad\", () => {\n    const x: int = \"s\";\n});\n";
    server.open.insert(
        test_file.clone(),
        (path_to_uri(&test_file), broken.to_string()),
    );
    server.analyze();
    assert_eq!(errors(&server).len(), 1, "{:?}", errors(&server));
    let prog = server.prog.as_ref().unwrap();
    let d = prog.diagnostics.iter().find(|d| d.is_error()).unwrap();
    assert_eq!(d.module, server.module_for(&test_file));
    assert!(server
        .build
        .as_ref()
        .unwrap()
        .files
        .iter()
        .any(|f| f.name == "Calc"));

    // A new test file that is not saved yet is a test file too.
    let new_file = dir.join("test").join("new.test.ras");
    server.open.clear();
    server.open.insert(
        new_file.clone(),
        (
            path_to_uri(&new_file),
            "test(\"n\", () => {\n    expect(1).toBe(1);\n});\n".to_string(),
        ),
    );
    server.analyze();
    assert_eq!(errors(&server), Vec::<String>::new());
    let m = server.module_for(&new_file).unwrap();
    assert!(server.prog.as_ref().unwrap().is_test_file(m));
    let _ = std::fs::remove_dir_all(&dir);
}

/// A module of a shared folder (`[[shared]]`, spec §15.2.1) is the file the editor has open:
/// its edits are analysed with the project and its diagnostics go to its own URI.
#[test]
fn shared_modules_are_the_files_the_editor_has_open() {
    let base = std::env::temp_dir().join(format!("ras-lsp-shared-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&base);
    let dir = base.join("checker");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::create_dir_all(base.join("common")).unwrap();
    std::fs::write(
        dir.join("ras.toml"),
        "[project]\nname = \"T\"\n\n[[shared]]\npath = \"../common\"\n",
    )
    .unwrap();
    let shared = base.join("common").join("str.ras");
    std::fs::write(
        &shared,
        "export function twice(n: int): int {\n    return n * 2;\n}\n",
    )
    .unwrap();
    std::fs::write(
        dir.join("src").join("main.ras"),
        "import { twice } from \"src/str\";\n\nexport function run() {\n    msgBox(twice(2));\n}\n",
    )
    .unwrap();
    let mut server = Server {
        root: Some(dir.clone()),
        open: HashMap::new(),
        prog: None,
        build: None,
        published: HashSet::new(),
    };
    server.analyze();
    let prog = server.prog.as_ref().unwrap();
    assert!(!prog.diagnostics.iter().any(|d| d.is_error()));
    let m = server
        .module_for(&shared)
        .expect("the shared file is a module");
    assert_eq!(prog.modules[m].rel_path, "../common/str.ras");
    assert_eq!(server.uri_for(prog, m), path_to_uri(&shared));

    // An unsaved edit of the shared file is what is analysed.
    server.open.insert(
        shared.clone(),
        (
            path_to_uri(&shared),
            "export function twice(n: int): int {\n    return nothing;\n}\n".into(),
        ),
    );
    server.analyze();
    let prog = server.prog.as_ref().unwrap();
    let m = server.module_for(&shared).unwrap();
    assert!(prog
        .diagnostics
        .iter()
        .any(|d| d.is_error() && d.module == Some(m)));
    let _ = std::fs::remove_dir_all(&base);
}
