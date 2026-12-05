//! Test files lowered to VBA for `ras test --excel` (spec §14.12.7): the test API as calls of
//! `RAS_Test`, the arrow functions that record their errors, and which files can run so.

use std::path::PathBuf;

use ras_compiler::{
    analyze, build, collect, testvba, BuildOptions, Config, Context, ModuleKind, Program,
    SourceInput,
};

fn program(test: &str) -> Program {
    let context = Context {
        test_files: vec!["test/a.test.ras".into()],
        ..Context::default()
    };
    let src = |key: &str, rel: &str, text: &str| SourceInput {
        path: PathBuf::from(rel),
        rel_path: rel.into(),
        key: key.into(),
        kind: ModuleKind::User,
        text: text.into(),
    };
    analyze(
        vec![
            src(
                "calc",
                "src/calc.ras",
                "export function add(a: int, b: int): int { return a + b; }\n",
            ),
            src(
                &format!("{}test/a.test", collect::TEST_KEY_PREFIX),
                "test/a.test.ras",
                test,
            ),
        ],
        Config::default(),
        context,
    )
}

fn test_module(prog: &Program) -> usize {
    (0..prog.modules.len())
        .find(|&m| prog.is_test_file(m))
        .expect("no test file")
}

fn all_code(prog: &Program) -> String {
    let errors: Vec<String> = prog
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "{errors:#?}");
    let out = build(prog, &BuildOptions::default());
    let errors: Vec<String> = out
        .diagnostics
        .iter()
        .filter(|d| d.is_error())
        .map(|d| format!("{}: {}", d.code, d.message))
        .collect();
    assert!(errors.is_empty(), "{errors:#?}");
    out.files
        .iter()
        .map(|f| format!("===== {}\n{}", f.name, f.code.replace("\r\n", "\n")))
        .collect()
}

#[test]
fn the_test_api_becomes_calls_of_the_vba_test_runtime() {
    let prog = program(
        "import { add } from \"src/calc\";\nlet n = 0;\ndescribe(\"add\", () => {\n    beforeEach(() => { n = 1; });\n    test(\"adds\", () => {\n        expect(add(1, 2)).toBe(3);\n        expect(n).not.toBe(2);\n    });\n    test.skip(\"later\", () => {});\n    test.each([[1, 2], [3, 4]])(\"%i\", (a: int, b: int) => { expect(a < b).toBeTruthy(); });\n});\n",
    );
    assert_eq!(testvba::unsupported(&prog, test_module(&prog)), None);
    let code = all_code(&prog);
    for want in [
        "    RAS_Test.Describe \"add\", ras_t1, \"\"\n",
        "    RAS_Test.Hook \"beforeEach\", ras_t1\n",
        "    RAS_Test.Test \"adds\", ras_t2, \"\"\n",
        "RAS_Test.Test \"later\", ras_t3, \"skip\"\n",
        "RAS_Test.TestEach ras_t4, \"%i\", ras_t5, \"\"\n",
        "RAS_Test.Match \"toBe\", False, Calc.add(1&, 2&), \"test/a.test.ras\", 6&, 3&\n",
        "RAS_Test.Match \"toBe\", True, T_test_a_test.n, \"test/a.test.ras\", 7&, 2&\n",
        "RAS_Test.Match \"toBeTruthy\", False, a < b, \"test/a.test.ras\", 10&\n",
        // The arrow functions of the test file record their errors, not raise them out of the class.
        "    On Error GoTo RAS_TestTrap\n",
        "RAS_TestTrap:\n    RAS_Test.Trap Err.Number, Err.Description, Erl, \"test/a.test.ras\"\n",
        "Public Function RAS_TestRun(",
    ] {
        assert!(code.contains(want), "missing {want:?} in\n{code}");
    }
}

#[test]
fn a_file_that_uses_more_than_the_vba_test_runtime_has_stays_javascript() {
    for (text, why) in [
        ("test(\"t\", () => { mockMsgBox(() => 1); });\n", "mockMsgBox"),
        ("test(\"t\", () => { expect(1).toMatchSnapshot(); });\n", "toMatchSnapshot"),
        ("test(\"t\", () => { const m = expect(1); m.toBe(1); });\n", "expect（判定を続けて書かない形）"),
        ("struct P { x: int; }\ntest(\"t\", () => { const p: P = { x: 1 }; expect(p).toEqual(p); });\n", "expect（構造体）"),
    ] {
        let prog = program(text);
        assert_eq!(testvba::unsupported(&prog, test_module(&prog)).as_deref(), Some(why), "{text}");
        // Such a file is no VBA (and the build then has no test runtime).
        let code = all_code(&prog);
        assert!(!code.contains("T_test_a_test"), "{code}");
        assert!(!code.contains("RAS_TestRun"), "{code}");
    }
}
