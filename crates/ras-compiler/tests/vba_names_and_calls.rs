//! VBA that compiles where RAS code is valid: a module qualifier hidden by a member of the
//! same name, a property read as a statement, a private method reached from an arrow function,
//! and an array from a `Map` passed to an array parameter. (Each was a compile error in Excel.)

#![allow(clippy::field_reassign_with_default)]

use ras_compiler::{compile_str, BuildOptions, BuildOutput, Config, Program};

fn compile(files: &[(&str, &str)]) -> (Program, BuildOutput) {
    let mut cfg = Config::default();
    cfg.sheet_code_names = vec!["Sheet1".into()];
    compile_str(
        files,
        cfg,
        &BuildOptions {
            erl: Some(false),
            ..Default::default()
        },
    )
}

fn errors(prog: &Program, out: &BuildOutput) -> Vec<String> {
    prog.diagnostics
        .iter()
        .chain(out.diagnostics.iter())
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect()
}

fn code(out: &BuildOutput, module: &str) -> String {
    out.files
        .iter()
        .find(|f| f.name == module)
        .unwrap_or_else(|| panic!("no module {module}"))
        .code
        .replace("\r\n", "\n")
}

const TEXT: &str =
    "export function splitBy(s: string): string[] {\n    return s.split(\",\");\n}\n";

#[test]
fn a_module_hidden_by_a_member_of_the_same_name_is_not_written_as_a_qualifier() {
    // In the class, `Text` is its field `text` (VBA does not tell names apart by case).
    let item = "import { splitBy } from \"src/Text\";\nexport class Item {\n    text: string = \"\";\n    parts(): string[] {\n        return splitBy(this.text);\n    }\n}\n";
    let (prog, out) = compile(&[("Text", TEXT), ("Item", item)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let cls = code(&out, "Item");
    assert!(cls.contains("parts = splitBy(text)"), "{cls}");
    assert!(!cls.contains("Text.splitBy"), "{cls}");

    // When the member's name is the function's too, nothing finds it: E0644.
    let both = "import { splitBy } from \"src/Text\";\nexport class Item {\n    text: string = \"\";\n    splitBy(): int {\n        return 0;\n    }\n    parts(): string[] {\n        return splitBy(this.text);\n    }\n}\n";
    let (prog, out) = compile(&[("Text", TEXT), ("Item", both)]);
    let codes: Vec<&str> = out
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| d.code)
        .collect();
    assert_eq!(codes, vec!["E0644"], "{:?}", errors(&prog, &out));
}

#[test]
fn a_property_read_as_a_statement_goes_to_a_temporary() {
    let src = "export function touch(ws: Excel.Worksheet) {\n    ws.range(\"A1\");\n}\n";
    let (prog, out) = compile(&[("m", src)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let bas = code(&out, "M");
    assert!(bas.contains("Set ras_t1 = ws.Range(\"A1\")"), "{bas}");
}

#[test]
fn a_private_method_called_from_an_arrow_function_is_public() {
    let src = "export class Box {\n    private helper(): int {\n        return 1;\n    }\n    run(): int {\n        const f = () => this.helper();\n        return f();\n    }\n}\n";
    let (prog, out) = compile(&[("m", src)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let cls = code(&out, "Box");
    assert!(cls.contains("Public Function helper() As Long"), "{cls}");
}

#[test]
fn an_array_from_a_map_is_passed_to_an_array_parameter_through_a_temporary() {
    let src = "function count(xs: int[]): int {\n    return xs.length;\n}\nfunction make(): int[] {\n    return [1, 2];\n}\nexport function run(): int {\n    const m = new Map<string, int[]>();\n    m.set(\"a\", [1, 2, 3]);\n    return count(m.get(\"a\")) + count(make());\n}\n";
    let (prog, out) = compile(&[("m", src)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let bas = code(&out, "M");
    assert!(bas.contains("ras_t3 = RAS_MapGet(m_2, \"a\")"), "{bas}");
    assert!(bas.contains("count(ras_t3) + count(make())"), "{bas}");
}

#[test]
fn a_two_dimensional_array_goes_a_row_at_a_time() {
    // `map` that gives an array a row: the rows are gathered in a Variant, then made a 2-D array
    // (it was `rows_(i) = Split(...)` into a `String()`, a type mismatch in Excel).
    let src = "export function run(): string {\n    const rows = [\"a b\", \"c d e\"].map(r => r.split(\" \"));\n    const kept = rows.filter(c => c[0] != \"c\");\n    const found = rows.find(c => c[0] == \"c\");\n    const nums = [[1, 2], [3, 4]];\n    return `${rows[1][2]}${kept[0][1]}${found[2]}${nums[1][0]}${rows.some(c => c[2] == \"e\")}`;\n}\n";
    let (prog, out) = compile(&[("Main", src)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let bas = code(&out, "Main");
    assert!(!bas.contains("rows_(ras_i) = Split"), "{bas}");
    assert!(bas.contains("ReDim rows_(0 To "), "{bas}");
    // The callbacks see a copy of each row.
    assert!(
        bas.contains("RAS_Len2(rows_)") && bas.contains(") = rows_(ras_i"),
        "{bas}"
    );
    // `find` of a row: the loop is there (it was left out, the result never set).
    assert!(bas.matches("For ras_i").count() >= 4, "{bas}");
    // A 2-D literal: one cell at a time.
    assert!(
        bas.contains("ReDim nums(0 To 1, 0 To 1)") && bas.contains("nums(1, 0) = 3&"),
        "{bas}"
    );

    // `map` cannot give a 2-D array a row.
    let three =
        "export function run() {\n    const m = [[1, 2]];\n    const t = [1].map(x => m);\n}\n";
    let (prog, out) = compile(&[("Main", three)]);
    assert!(
        errors(&prog, &out).iter().any(|e| e.starts_with("E0370")),
        "{:?}",
        errors(&prog, &out)
    );
}
