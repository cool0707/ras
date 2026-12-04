//! Test files run as VBA in the workbook (`ras test --excel`, spec §14.12.7).
//!
//! A test file that uses only the part of the test API that the VBA test runtime has
//! ([`unsupported`] says what else it uses) is lowered into the copy of the workbook with the
//! project: its `describe` / `test` / hooks / `expect` become calls of the module `RAS_Test`
//! (`lower::testapi`), whose `RAS_TestRun` runs one test of the file. `ras test` then runs each
//! test of the file as VBA (one `Application.Run` a test), so the tests go through the VBA that
//! `ras pack` writes, with all of the project's code (classes, module variables) in VBA.

use std::collections::HashSet;

use ras_syntax::ast::{Expr, ExprKind};

use crate::astutil::{visit_module, Visit};
use crate::model::*;

/// The VBA module of the test runtime.
pub const RUNTIME_MODULE: &str = "RAS_Test";

/// The test API the VBA test runtime has.
const SUPPORTED: &[&str] = &[
    "describe",
    "test",
    "it",
    "beforeAll",
    "afterAll",
    "beforeEach",
    "afterEach",
    "expect",
    "tempDir",
    "projectDir",
];

/// Why test file `m` cannot run as VBA: what it (or a test helper module it imports) uses
/// that the VBA test runtime does not have. `None` when it can.
pub fn unsupported(prog: &Program, m: ModuleId) -> Option<String> {
    let mut seen = HashSet::new();
    unsupported_in(prog, m, &mut seen)
}

fn unsupported_in(prog: &Program, m: ModuleId, seen: &mut HashSet<ModuleId>) -> Option<String> {
    if !seen.insert(m) {
        return None;
    }
    let md = &prog.modules[m];
    let mut v = Find {
        prog,
        info: &md.info,
        found: None,
        expects: 0,
        matched: 0,
    };
    visit_module(&md.ast, &mut v);
    if v.found.is_some() {
        return v.found;
    }
    if v.expects != v.matched {
        return Some("expect（判定を続けて書かない形）".into());
    }
    for &i in &md.imports {
        if prog.modules[i].is_test() {
            if let Some(why) = unsupported_in(prog, i, seen) {
                return Some(why);
            }
        }
    }
    None
}

impl Find<'_> {
    fn is_expect(&self, e: &Expr) -> bool {
        matches!(&e.peel().kind, ExprKind::Name(id) if id.text == "expect")
            && matches!(self.info.res.get(&e.peel().id), Some(Res::Fn(f)) if self.prog.modules[self.prog.fns[*f].module].key == "test.d")
    }

    /// `expect(...)` and its `.not`s.
    fn is_matchers(&self, e: &Expr) -> bool {
        match &e.peel().kind {
            ExprKind::Call { callee, .. } => self.is_expect(callee),
            ExprKind::Member { object, name, .. } if name.text == "not" => self.is_matchers(object),
            _ => false,
        }
    }
}

struct Find<'a> {
    prog: &'a Program,
    info: &'a TypeInfo,
    found: Option<String>,
    /// `expect(...)` calls, and those a matcher is called on: they must be the same number.
    expects: usize,
    matched: usize,
}

impl<'a> Visit<'a> for Find<'a> {
    fn expr(&mut self, e: &'a Expr) {
        if self.found.is_some() {
            return;
        }
        match &e.kind {
            ExprKind::Name(id) => {
                let module = match self.info.res.get(&e.id) {
                    Some(Res::Global(v)) => self.prog.vars[*v].module,
                    Some(Res::Fn(f)) => self.prog.fns[*f].module,
                    _ => return,
                };
                if self.prog.modules[module].key == "test.d"
                    && !SUPPORTED.contains(&id.text.as_str())
                {
                    self.found = Some(id.text.clone());
                }
            }
            ExprKind::Member { name, .. } if name.text == "toMatchSnapshot" => {
                self.found = Some("toMatchSnapshot".into());
            }
            ExprKind::Call { callee, args, .. } => {
                if self.is_expect(callee) {
                    self.expects += 1;
                }
                if matches!(&callee.peel().kind, ExprKind::Member { object, name, .. } if name.text != "not" && self.is_matchers(object))
                {
                    self.matched += 1;
                }
                // A structure is no Variant of VBA: `expect` and the matchers cannot take one.
                if (self.is_expect(callee)
                    || matches!(&callee.peel().kind, ExprKind::Member { object, .. } if self.is_matchers(object)))
                    && args.iter().any(|a| self.info.ty(a.id).has_struct())
                {
                    self.found = Some("expect（構造体）".into());
                }
            }
            _ => {}
        }
    }
}

const TEMPLATE: &str = include_str!("test_runtime.vba");

/// Whether the program has a test file that runs as VBA: the build then has the test runtime.
pub fn has_vba_tests(prog: &Program) -> bool {
    (0..prog.modules.len()).any(|m| prog.is_test_file(m) && unsupported(prog, m).is_none())
}

/// The modules of the test runtime (`RAS_Test` and the class `RAS_Expect`): name, whether a
/// class, code. The messages are Japanese with code page 932, English otherwise.
pub fn runtime_modules(codepage: u16) -> Vec<(String, bool, String)> {
    let japanese = codepage == 932;
    let mut out: Vec<(String, bool, String)> = Vec::new();
    for line in TEMPLATE.lines() {
        if let Some(rest) = line.strip_prefix("'@@ ") {
            let mut parts = rest.split_whitespace();
            let class = parts.next() == Some("class");
            out.push((
                parts.next().unwrap_or_default().to_string(),
                class,
                String::new(),
            ));
        } else if let Some(m) = out.last_mut() {
            m.2.push_str(&choose_language(line, japanese));
            m.2.push_str("\r\n");
        }
    }
    out
}

/// `{{日本語@@English}}` → one of the two.
fn choose_language(line: &str, japanese: bool) -> String {
    let mut out = String::new();
    let mut rest = line;
    while let Some(start) = rest.find("{{") {
        let Some(end) = rest[start..].find("}}") else {
            break;
        };
        out.push_str(&rest[..start]);
        let inner = &rest[start + 2..start + end];
        let (ja, en) = inner.split_once("@@").unwrap_or((inner, inner));
        out.push_str(if japanese { ja } else { en });
        rest = &rest[start + end + 2..];
    }
    out.push_str(rest);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_runtime_has_two_modules_in_one_language() {
        let ja = runtime_modules(932);
        assert_eq!(
            ja.iter()
                .map(|(n, c, _)| (n.as_str(), *c))
                .collect::<Vec<_>>(),
            vec![(RUNTIME_MODULE, false)]
        );
        assert!(ja[0].2.contains("\"期待値 \""));
        assert!(!ja[0].2.contains("{{") && !ja[0].2.contains("@@"));
        let en = runtime_modules(1252);
        assert!(en[0].2.contains("\"expected \""));
        assert!(!en
            .iter()
            .any(|(_, _, code)| code.chars().any(|c| !c.is_ascii())));
    }
}
