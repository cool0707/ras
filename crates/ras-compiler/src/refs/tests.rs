use super::*;
use crate::{analyze, Config, SourceInput};
use std::path::PathBuf;

fn program(files: &[(&str, &str)]) -> Program {
    let sources = files
        .iter()
        .map(|(key, text)| SourceInput {
            path: PathBuf::from(format!("/p/src/{key}.ras")),
            rel_path: format!("src/{key}.ras"),
            key: key.to_string(),
            kind: ModuleKind::User,
            text: text.to_string(),
        })
        .collect();
    analyze(sources, Config::default(), Default::default())
}

fn module(prog: &Program, key: &str) -> ModuleId {
    prog.module_by_key(key).unwrap()
}

/// Byte offset of the `n`-th (0-based) occurrence of `needle` in module `key`, plus `delta`.
fn at(prog: &Program, key: &str, needle: &str, n: usize) -> u32 {
    let text = &prog.modules[module(prog, key)].text;
    text.match_indices(needle)
        .nth(n)
        .unwrap_or_else(|| panic!("{needle} #{n} in {key}"))
        .0 as u32
}

/// The text after applying `edits` to module `key`.
fn apply(prog: &Program, key: &str, edits: &[Edit]) -> String {
    let m = module(prog, key);
    let mut text = prog.modules[m].text.to_string();
    let mut mine: Vec<&Edit> = edits.iter().filter(|e| e.module == m).collect();
    mine.sort_by_key(|e| std::cmp::Reverse(u32::from(e.span.start())));
    for e in mine {
        text.replace_range(
            usize::from(e.span.start())..usize::from(e.span.end()),
            &e.text,
        );
    }
    text
}

fn errors(prog: &Program) -> Vec<String> {
    prog.diagnostics
        .iter()
        .filter(|d| d.severity == crate::Severity::Error)
        .map(|d| d.message.clone())
        .collect()
}

#[test]
fn renames_a_function_across_modules() {
    let util = "/** 2 倍。 */\nexport function twice(x: int): int {\n    return x * 2;\n}\n\n@onError(twice)\nfunction guarded() {\n}\n";
    let main = "import { twice } from \"./util\";\nimport * as u from \"./util\";\n\nexport function run() {\n    const a = twice(1) + u.twice(2);\n}\n";
    let prog = program(&[("util", util), ("main", main)]);
    assert!(errors(&prog).is_empty(), "{:?}", errors(&prog));
    let off = at(&prog, "main", "twice(1)", 0);
    let refs = references(&prog, module(&prog, "main"), off);
    assert_eq!(refs.len(), 5, "{refs:?}");
    assert_eq!(refs.iter().filter(|r| r.decl).count(), 1);
    let edits = rename(&prog, module(&prog, "main"), off, "doubled").unwrap();
    assert_eq!(
        apply(&prog, "util", &edits),
        util.replace("twice", "doubled")
    );
    assert_eq!(
        apply(&prog, "main", &edits),
        main.replace("twice", "doubled")
    );
    let renamed = program(&[
        ("util", &apply(&prog, "util", &edits)),
        ("main", &apply(&prog, "main", &edits)),
    ]);
    assert!(errors(&renamed).is_empty(), "{:?}", errors(&renamed));
}

/// The name of a function as the handler of `on` (spec §12.2.3) is a reference to it.
#[test]
fn renames_a_function_named_as_an_event_handler() {
    let util = "export function reload() {\n}\n";
    let main = "import { reload } from \"./util\";\nimport * as u from \"./util\";\n\nfunction changed(target: Excel.Range) {\n}\n\nexport function run(ws: Excel.Worksheet, shp: Excel.Shape) {\n    ws.on(\"Change\", changed);\n    shp.on(\"Click\", reload);\n    shp.addEventListener(\"Click\", u.reload);\n}\n";
    let prog = program(&[("util", util), ("main", main)]);
    assert!(errors(&prog).is_empty(), "{:?}", errors(&prog));
    let m = module(&prog, "main");
    let refs = references(&prog, m, at(&prog, "main", "changed", 0));
    assert_eq!(refs.len(), 2, "{refs:?}");
    let edits = rename(&prog, m, at(&prog, "main", "reload);", 0), "refresh").unwrap();
    assert_eq!(
        apply(&prog, "util", &edits),
        util.replace("reload", "refresh")
    );
    assert_eq!(
        apply(&prog, "main", &edits),
        main.replace("reload", "refresh")
    );
}

#[test]
fn renames_a_parameter_with_named_arguments_and_docs() {
    let src = "/**\n * ラベル。\n * @param count 個数\n * @param {string} unit 単位\n */\nexport function label(count: int, unit: string = \"個\"): string {\n    return count + unit;\n}\n\nexport function run() {\n    const s = label(unit: \"本\", count: 3);\n    const t = label(2);\n}\n";
    let prog = program(&[("main", src)]);
    assert!(errors(&prog).is_empty(), "{:?}", errors(&prog));
    let m = module(&prog, "main");
    let edits = rename(&prog, m, at(&prog, "main", "count + unit", 0), "n").unwrap();
    let out = apply(&prog, "main", &edits);
    assert!(
        out.contains("@param n 個数")
            && out.contains("label(n: int")
            && out.contains("return n + unit")
            && !out.contains("count: 3")
            && out.contains("n: 3"),
        "{out}"
    );
    let edits = rename(&prog, m, at(&prog, "main", "unit: \"本\"", 0), "suffix").unwrap();
    let out = apply(&prog, "main", &edits);
    assert!(
        out.contains("@param {string} suffix 単位")
            && out.contains("suffix: string")
            && out.contains("label(suffix: \"本\""),
        "{out}"
    );
}

#[test]
fn locals_are_scoped_to_their_function() {
    let src = "export function a() {\n    let total = 0;\n    total += 1;\n    const xs = [1].map(v => v + total);\n}\n\nexport function b() {\n    let total = 2;\n    msgBox(total);\n}\n";
    let prog = program(&[("main", src)]);
    let m = module(&prog, "main");
    let refs = references(&prog, m, at(&prog, "main", "total", 0));
    assert_eq!(refs.len(), 3, "{refs:?}");
    assert!(refs[0].decl && refs[1].write && !refs[2].write, "{refs:?}");
    let edits = rename(&prog, m, at(&prog, "main", "total", 1), "sum").unwrap();
    assert_eq!(
        apply(&prog, "main", &edits),
        src.replacen("total", "sum", 3)
    );
    // the lambda parameter
    let edits = rename(&prog, m, at(&prog, "main", "v =>", 0), "item").unwrap();
    assert!(apply(&prog, "main", &edits).contains("map(item => item + total)"));
}

#[test]
fn rejects_bad_names() {
    let src = "let counter = 0;\n\nexport function run() {\n    let other = 1;\n    counter = other + range(\"A1\").row;\n}\n\nfunction helper(): int {\n    let value2 = 3;\n    return counter;\n}\n";
    let prog = program(&[("main", src)]);
    let m = module(&prog, "main");
    let off = at(&prog, "main", "counter", 0);
    let err = |new: &str| rename(&prog, m, off, new).unwrap_err();
    assert!(err("1x").contains("識別子"));
    assert!(err("function").contains("キーワード"));
    assert!(err("Dim").contains("予約語"));
    assert!(err("Other").contains("大文字小文字"), "{}", err("Other"));
    assert!(err("helper").contains("既に宣言"), "{}", err("helper"));
    assert!(err("range").contains("別のもの"), "{}", err("range"));
    assert!(err("value2").contains("ローカル変数"), "{}", err("value2"));
    assert!(rename(&prog, m, off, "count2").is_ok());
    // a local cannot take a name its function already uses
    let off = at(&prog, "main", "other", 0);
    assert!(rename(&prog, m, off, "counter")
        .unwrap_err()
        .contains("別のもの"));
    // host names and `this` cannot be renamed
    assert!(prepare_rename(&prog, m, at(&prog, "main", "range", 0)).is_err());
    assert!(prepare_rename(&prog, m, at(&prog, "main", "row", 0)).is_err());
}

#[test]
fn renames_interface_members_with_their_implementations() {
    let src = "interface Shape {\n    area(): double;\n    name: string;\n}\n\nclass Square implements Shape {\n    name: string = \"sq\";\n    side: double = 1;\n    area(): double {\n        return this.side * this.side;\n    }\n}\n\nclass Circle implements Shape {\n    name: string = \"c\";\n    area(): double {\n        return 3.14;\n    }\n}\n\nexport function run() {\n    const s: Shape = new Square();\n    const sq = new Square();\n    msgBox(s.area() + sq.area());\n    sq.name = \"x\";\n}\n";
    let prog = program(&[("main", src)]);
    assert!(errors(&prog).is_empty(), "{:?}", errors(&prog));
    let m = module(&prog, "main");
    let edits = rename(&prog, m, at(&prog, "main", "area", 0), "size").unwrap();
    let out = apply(&prog, "main", &edits);
    assert_eq!(out.matches("size()").count(), 5, "{out}");
    assert!(!out.contains("area"), "{out}");
    let edits = rename(&prog, m, at(&prog, "main", "sq.name", 0) + 3, "title").unwrap();
    let out = apply(&prog, "main", &edits);
    assert!(!out.contains("name"), "{out}");
    // a member that exists already
    assert!(rename(&prog, m, at(&prog, "main", "side", 0), "area")
        .unwrap_err()
        .contains("既に"));
    // the class name: declaration, `implements`, type annotations and `new`
    let refs = references(&prog, m, at(&prog, "main", "Shape", 0));
    assert_eq!(refs.len(), 4, "{refs:?}");
    let edits = rename(&prog, m, at(&prog, "main", "Square", 2), "Box").unwrap();
    assert_eq!(apply(&prog, "main", &edits), src.replace("Square", "Box"));
}

#[test]
fn struct_fields_enums_and_shorthand() {
    let src = "struct Point {\n    x: double;\n    y: double;\n}\n\nenum Color {\n    Red,\n    Blue,\n}\n\nexport function run() {\n    const x = 1.0;\n    const p: Point = { x, y: 2 };\n    const c = Color.Red;\n    msgBox(p.x + p.y);\n}\n";
    let prog = program(&[("main", src)]);
    assert!(errors(&prog).is_empty(), "{:?}", errors(&prog));
    let m = module(&prog, "main");
    let edits = rename(&prog, m, at(&prog, "main", "p.x", 0) + 2, "left").unwrap();
    let out = apply(&prog, "main", &edits);
    assert!(
        out.contains("left: double")
            && out.contains("{ left: x, y: 2 }")
            && out.contains("p.left + p.y"),
        "{out}"
    );
    let edits = rename(&prog, m, at(&prog, "main", "const x", 0) + 6, "x0").unwrap();
    assert!(apply(&prog, "main", &edits).contains("{ x: x0, y: 2 }"));
    let edits = rename(&prog, m, at(&prog, "main", "Red", 1), "Crimson").unwrap();
    assert_eq!(apply(&prog, "main", &edits), src.replace("Red", "Crimson"));
    let refs = references(&prog, m, at(&prog, "main", "Point", 0));
    assert_eq!(refs.len(), 2, "{refs:?}");
}

#[test]
fn an_import_alias_is_not_renamed_from_its_uses() {
    let util = "export function twice(x: int): int {\n    return x * 2;\n}\n";
    let main = "import { twice as dbl } from \"./util\";\n\nexport function run() {\n    msgBox(dbl(1));\n}\n";
    let prog = program(&[("util", util), ("main", main)]);
    let m = module(&prog, "main");
    assert!(prepare_rename(&prog, m, at(&prog, "main", "dbl(1)", 0))
        .unwrap_err()
        .contains("別名"));
    let edits = rename(
        &prog,
        module(&prog, "util"),
        at(&prog, "util", "twice", 0),
        "doubled",
    )
    .unwrap();
    assert_eq!(
        apply(&prog, "main", &edits),
        main.replace("twice", "doubled")
    );
    assert_eq!(
        references(&prog, m, at(&prog, "main", "dbl(1)", 0)).len(),
        3
    );
}

#[test]
fn imports_are_added_next_to_the_existing_ones() {
    let strs = "export function isBlank(this: string): boolean {\n    return this.length == 0;\n}\n\nexport function pad(s: string): string {\n    return s;\n}\n";
    let main = "import { pad } from \"src/lib/str\";\n\nexport function run() {\n    msgBox(trim2(\"a\") + \"b\".isBlank());\n}\n";
    let prog = program(&[
        ("lib/str", strs),
        (
            "lib/more",
            "export function trim2(s: string): string {\n    return s;\n}\n",
        ),
        ("app/main", main),
    ]);
    let m = module(&prog, "app/main");
    let (lib, more) = (module(&prog, "lib/str"), module(&prog, "lib/more"));
    assert_eq!(crate::query::import_source(&prog, m, lib), "src/lib/str");
    assert_eq!(
        crate::query::import_source(&prog, lib, more),
        "src/lib/more"
    );
    // added to the import of the same module, or as a new line after the imports
    let (span, text) = crate::query::import_edit(&prog, m, lib, "isBlank").unwrap();
    assert_eq!((u32::from(span.start()), text.as_str()), (12, ", isBlank"));
    let (span, text) = crate::query::import_edit(&prog, m, more, "trim2").unwrap();
    assert_eq!(
        (u32::from(span.start()), text.as_str()),
        (35, "import { trim2 } from \"src/lib/more\";\n")
    );
    let fixes = crate::query::import_fixes(&prog, m, 0, main.len() as u32);
    let titles: Vec<&str> = fixes.iter().map(|f| f.title.as_str()).collect();
    assert_eq!(
        titles,
        [
            "\"src/lib/more\" から `trim2` をインポート",
            "\"src/lib/str\" から `isBlank` をインポート"
        ]
    );
}

#[test]
fn form_code_behind_members() {
    let mut context = crate::Context::default();
    context.forms.push(crate::FormDecl {
        name: "frmInput".into(),
        controls: vec![crate::FormControl {
            name: "btnOK".into(),
            control_type: "CommandButton".into(),
        }],
        resizable: false,
    });
    let form = "export function entered(): string {\n    return this.btnOK.caption;\n}\n";
    let main = "export function run() {\n    msgBox(frmInput.entered());\n}\n";
    let sources = vec![
        SourceInput {
            path: PathBuf::from("/p/forms/frmInput.ras"),
            rel_path: "forms/frmInput.ras".into(),
            key: "<forms>/frmInput".into(),
            kind: ModuleKind::User,
            text: form.into(),
        },
        SourceInput {
            path: PathBuf::from("/p/src/main.ras"),
            rel_path: "src/main.ras".into(),
            key: "main".into(),
            kind: ModuleKind::User,
            text: main.into(),
        },
    ];
    let prog = analyze(sources, Config::default(), context);
    assert!(errors(&prog).is_empty(), "{:?}", errors(&prog));
    let f = module(&prog, "<forms>/frmInput");
    let off = at(&prog, "<forms>/frmInput", "entered", 0);
    let edits = rename(&prog, f, off, "typedName").unwrap();
    assert_eq!(
        apply(&prog, "main", &edits),
        main.replace("entered", "typedName")
    );
    assert!(rename(&prog, f, off, "btnOK")
        .unwrap_err()
        .contains("コントロール"));
    assert!(rename(&prog, f, off, "show")
        .unwrap_err()
        .contains("コントロール"));
    assert!(
        prepare_rename(&prog, f, at(&prog, "<forms>/frmInput", "btnOK", 0))
            .unwrap_err()
            .contains("form.json")
    );
}
