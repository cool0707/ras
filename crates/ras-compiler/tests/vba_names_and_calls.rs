//! VBA that compiles where RAS code is valid: a module qualifier hidden by a member of the
//! same name, a property read as a statement, a private method reached from an arrow function,
//! and an array from a `Map` passed to an array parameter. (Each was a compile error in Excel.)

#![allow(clippy::field_reassign_with_default)]

use ras_compiler::{compile_str_in, BuildOptions, BuildOutput, Config, Context, Program};

fn compile(files: &[(&str, &str)]) -> (Program, BuildOutput) {
    let mut context = Context::default();
    context.sheet_code_names = vec!["Sheet1".into()];
    compile_str_in(
        files,
        Config::default(),
        context,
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
fn a_module_named_like_a_member_of_the_sheet_is_not_written_as_a_qualifier_there() {
    // In a sheet's module, `Cells` is the sheet's `Cells` (error 438 in Excel, ROADMAP 42). A module
    // named like a type (`Shapes`) is renamed instead (`Shapes_`).
    let shapes = "export class Bell {\n    ring(): int { return 1; }\n}\nexport function twice(n: int): int { return n * 2; }\n";
    let sheet = "import { Bell, twice } from \"src/cells\";\nexport function f(): int {\n    const b = new Bell();\n    return b.ring() + twice(1);\n}\n";
    let main = "import { Bell, twice } from \"src/cells\";\nexport function g(): int {\n    return new Bell().ring() + twice(1);\n}\n";
    let (prog, out) = compile(&[("cells", shapes), ("objects/Sheet1", sheet), ("main", main)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let doc = code(&out, "Sheet1");
    assert!(doc.contains("= New_Bell()"), "{doc}");
    assert!(doc.contains("twice(1&)"), "{doc}");
    assert!(!doc.contains("Cells."), "{doc}");
    // Elsewhere the module is still the qualifier.
    let m = code(&out, "Main");
    assert!(
        m.contains("Cells.New_Bell()") && m.contains("Cells.twice(1&)"),
        "{m}"
    );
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

#[test]
fn rows_of_a_two_dimensional_array_are_taken_out_iterated_and_pushed() {
    // `m[i]` and `for...of` copy a row; `push` copies the array into a new one of one more row
    // (`ReDim Preserve` cannot change the rows), widened when the row is longer.
    let src = "export function run(): string {\n    const m: int[][] = [];\n    for (let i = 0; i < 3; i++) {\n        m.push([i, i * 2]);\n    }\n    m.push([7, 8, 9]);\n    const r = m[1];\n    let s = 0;\n    for (const row of m) {\n        s += row.length;\n    }\n    return `${r[1]} ${m[^1][2]} ${s}`;\n}\n";
    let (prog, out) = compile(&[("Main", src)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let bas = code(&out, "Main");
    // The loop doubles the capacity in rows and cuts the array to its length after the loop.
    assert!(bas.contains("ras_cap_m = ras_cap_m * 2& + 8&"), "{bas}");
    assert!(bas.contains("ElseIf ras_len_m < ras_cap_m Then"), "{bas}");
    // The push after the loop: a new array of one more row.
    assert!(bas.contains("m = ras_t"), "{bas}");
    assert!(!bas.contains("ReDim Preserve m("), "{bas}");
    // A row outside the array is error 9; the row is copied cell by cell.
    assert!(bas.contains("Err.Raise 9&"), "{bas}");
    assert!(bas.contains("row_(ras_j"), "{bas}");

    // A row is a copy: it cannot be assigned to or changed in place.
    for bad in [
        "    m[0] = [1, 2];\n",
        "    m[0].push(1);\n",
        "    m[^1] = [];\n",
    ] {
        let src = format!("export function run() {{\n    const m: int[][] = [];\n{bad}}}\n");
        let (prog, out) = compile(&[("Main", &src)]);
        assert!(
            errors(&prog, &out).iter().any(|e| e.starts_with("E0321")),
            "{bad}: {:?}",
            errors(&prog, &out)
        );
    }
    // A cell of a row is still written in place.
    let ok = "export function run() {\n    const m: int[][] = [];\n    m.push([1]);\n    m[0][0] = 2;\n    m[^1][0] += 1;\n}\n";
    let (prog, out) = compile(&[("Main", ok)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    assert!(code(&out, "Main").contains("m(0, 0) = 2&"));

    // `xs[^1]` in a loop that pushes counts from the end of the elements: the array is not
    // given extra capacity there (it read `xs(capacity - 1)`).
    let last = "export function run(): int {\n    const xs: int[] = [];\n    let s = 0;\n    for (let i = 0; i < 5; i++) {\n        xs.push(i);\n        s += xs[^1];\n    }\n    return s;\n}\n";
    let (prog, out) = compile(&[("Main", last)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    assert!(
        !code(&out, "Main").contains("ras_cap_xs"),
        "{}",
        code(&out, "Main")
    );
}

/// A member of a class whose signature has a struct is `Friend` in VBA: its size is measured
/// like that of a `Public` or `Private` procedure.
#[test]
fn a_friend_procedure_near_the_64kb_limit_is_reported() {
    let mut src = String::from(
        "struct Point {\n    x: int;\n}\n\nexport class Sums {\n    sum(p: Point): int {\n        let s = 0;\n",
    );
    for i in 0..2000 {
        src.push_str(&format!("        s = s + p.x + {i};\n"));
    }
    src.push_str("        return s;\n    }\n}\n");
    let (prog, out) = compile(&[("Sums", &src)]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    assert!(
        code(&out, "Sums").contains("Friend Function sum("),
        "{}",
        &code(&out, "Sums")[..400]
    );
    let w = out
        .diagnostics
        .iter()
        .find(|d| d.code == "W0903")
        .expect("W0903");
    assert!(w.message.contains("`sum`"), "{}", w.message);
}

#[test]
fn a_procedure_near_the_64kb_limit_is_reported_with_its_inline_expansions() {
    let src = |calls: usize| {
        let mut s = String::from("inline function clamp(x: int, lo: int, hi: int): int {\n    if (x < lo) { return lo; }\n    if (x > hi) { return hi; }\n    return x;\n}\n\nexport function main(): int {\n    let s = 0;\n");
        for i in 0..calls {
            s.push_str(&format!("    s += clamp(s + {i}, 0, 1000);\n"));
        }
        s.push_str("    return s;\n}\n");
        s
    };
    // Small: nothing to report, and the `inline` function is not emitted.
    let (prog, out) = compile(&[("Main", &src(10))]);
    assert!(prog
        .diagnostics
        .iter()
        .chain(&out.diagnostics)
        .all(|d| d.code != "W0903"));
    assert!(!code(&out, "Main").contains("Function clamp"));

    // Many expansions: the expansion stops at its budget, the rest are calls to a definition
    // emitted after all, and the size is warned of at the function, naming the expansions.
    let (prog, out) = compile(&[("Main", &src(400))]);
    assert!(errors(&prog, &out).is_empty(), "{:?}", errors(&prog, &out));
    let w = out
        .diagnostics
        .iter()
        .find(|d| d.code == "W0903")
        .expect("W0903");
    assert!(w.module.is_some() && u32::from(w.span.start()) > 0, "{w:?}");
    assert!(
        w.message.contains("`clamp`") && w.message.contains("noinline"),
        "{}",
        w.message
    );
    let bas = code(&out, "Main");
    assert!(
        bas.contains("Private Function clamp("),
        "the calls not expanded need it"
    );
    assert!(bas.contains("= s + clamp(s + 399&"), "{bas}");
}
