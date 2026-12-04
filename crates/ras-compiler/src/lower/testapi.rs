//! The test API of a test file lowered to VBA (`ras test --excel`, spec §14.12.7).
//!
//! In a test file that runs as VBA in the workbook ([`crate::testvba`]), `describe` / `test` /
//! the hooks / `expect` are calls of the module `RAS_Test` the copy of the workbook gets: they
//! record the tests while the file's `Main` runs, and `RAS_TestRun` runs one of them. The
//! JavaScript build of a test file calls the same API of `ras-runtime.js` (`$rt.test`).

use ras_syntax::ast::{Expr, ExprKind};

use super::*;
use crate::testvba::RUNTIME_MODULE;

/// What a callee of the test API is.
enum Api {
    /// `describe` / `test` / `it` and their `.skip` / `.only` / `.todo`: the kind and the mode.
    Declare(&'static str, &'static str),
    /// `test.each(table)` / `describe.each(table)` and the mode; the table.
    Each(&'static str, &'static str),
    Hook(String),
    Expect,
    /// `tempDir` / `projectDir`.
    Dir(&'static str),
    /// A matcher of `expect(...)` (or of `expect(...).not`).
    Matcher(String),
}

impl<'p> Lowerer<'p> {
    /// The name of the test API that `e` names (`describe`, `beforeEach`, …), if it does.
    fn test_api_name(&self, e: &Expr) -> Option<String> {
        let ExprKind::Name(id) = &e.peel().kind else {
            return None;
        };
        let module = match self.info().res.get(&e.peel().id)? {
            Res::Global(v) => self.prog.vars[*v].module,
            Res::Fn(f) => self.prog.fns[*f].module,
            _ => return None,
        };
        (self.prog.modules[module].key == "test.d").then(|| id.text.clone())
    }

    /// Whether `e` is `expect(...)`, possibly followed by `.not`s: an object of matchers.
    fn is_matchers(&self, e: &Expr) -> bool {
        match &e.peel().kind {
            ExprKind::Call { callee, .. } => {
                self.test_api_name(callee).as_deref() == Some("expect")
            }
            ExprKind::Member { object, name, .. } if name.text == "not" => self.is_matchers(object),
            _ => false,
        }
    }

    fn test_api(&self, callee: &Expr) -> Option<Api> {
        let c = callee.peel();
        if let Some(n) = self.test_api_name(c) {
            return Some(match n.as_str() {
                "describe" => Api::Declare("Describe", ""),
                "test" | "it" => Api::Declare("Test", ""),
                "beforeAll" | "afterAll" | "beforeEach" | "afterEach" => Api::Hook(n),
                "expect" => Api::Expect,
                "tempDir" => Api::Dir("TempDir"),
                "projectDir" => Api::Dir("ProjectDir"),
                _ => return None,
            });
        }
        match &c.kind {
            ExprKind::Member { object, name, .. } => {
                if self.is_matchers(object) {
                    return Some(Api::Matcher(name.text.clone()));
                }
                let kind = match self.test_api_name(object).as_deref() {
                    Some("describe") => "Describe",
                    Some("test" | "it") => "Test",
                    _ => return None,
                };
                let mode = match name.text.as_str() {
                    "skip" => "skip",
                    "only" => "only",
                    "todo" => "todo",
                    _ => return None,
                };
                Some(Api::Declare(kind, mode))
            }
            // `test.each(table)(...)`: the table is the argument of the inner call.
            ExprKind::Call { callee: inner, .. } => {
                let ExprKind::Member { object, name, .. } = &inner.peel().kind else {
                    return None;
                };
                if name.text != "each" {
                    return None;
                }
                let kind = match self.test_api_name(object).as_deref() {
                    Some("describe") => "Describe",
                    Some("test" | "it") => "Test",
                    _ => return None,
                };
                Some(Api::Each(kind, ""))
            }
            _ => None,
        }
    }

    /// `expect(x)` with its `.not`s: the call of `expect`, and whether negated (an odd number).
    fn expect_chain<'e>(&self, e: &'e Expr) -> Option<(&'e Expr, bool)> {
        match &e.peel().kind {
            ExprKind::Member { object, name, .. } if name.text == "not" => {
                let (c, n) = self.expect_chain(object)?;
                Some((c, !n))
            }
            ExprKind::Call { callee, .. }
                if self.test_api_name(callee).as_deref() == Some("expect") =>
            {
                Some((e.peel(), false))
            }
            _ => None,
        }
    }

    /// A call of the test API in a test file lowered to VBA; `None` when `e` is no such call.
    pub(crate) fn test_api_call(&mut self, e: &Expr, want: bool) -> Option<Option<VExpr>> {
        if !self.prog.modules[self.src_module()].is_test() {
            return None;
        }
        let ExprKind::Call { callee, args, .. } = &e.kind else {
            return None;
        };
        let api = self.test_api(callee)?;
        let refs: Vec<&Expr> = args
            .iter()
            .filter(|a| !matches!(a.kind, ExprKind::Undefined))
            .collect();
        let target = |m: &str| VExpr::Name(RUNTIME_MODULE.into()).member(m);
        Some(match api {
            Api::Declare(kind, mode) => {
                // (name, body[, options]): the options (a time-out) are the JavaScript side's.
                let mut argv = self.operands(&refs[..refs.len().min(2)]);
                if argv.len() < 2 {
                    argv.push(lit("Nothing"));
                }
                argv.push(self.str_lit(mode));
                self.finish_call(target(kind), argv, want, false)
            }
            Api::Each(kind, mode) => {
                let ExprKind::Call { args: inner, .. } = &callee.peel().kind else {
                    return None;
                };
                let table = inner.first()?;
                let mut all: Vec<&Expr> = vec![table];
                all.extend(refs.iter().take(2));
                let mut argv = self.operands(&all);
                argv.push(self.str_lit(mode));
                self.finish_call(target(&format!("{kind}Each")), argv, want, false)
            }
            Api::Hook(kind) => {
                let mut argv = vec![self.str_lit(&kind)];
                argv.extend(self.operands(&refs));
                self.finish_call(target("Hook"), argv, want, false)
            }
            // (Only as `expect(x).matcher(...)`: `crate::testvba::unsupported` sees to it.)
            Api::Expect => want.then(|| lit("Empty")),
            Api::Dir(name) => self.finish_call(target(name), Vec::new(), want, false),
            // `RAS_Test.Match "toBe", negated, actual, file, line, expected...`: a procedure of a
            // standard module, not a class (an error leaving a class unhandled stops there).
            Api::Matcher(name) => {
                let ExprKind::Member { object, .. } = &callee.peel().kind else {
                    return None;
                };
                let (call_e, negated) = self.expect_chain(object)?;
                let ExprKind::Call { args: actual, .. } = &call_e.kind else {
                    return None;
                };
                let mut all: Vec<&Expr> = actual.iter().take(1).collect();
                let has_actual = !all.is_empty();
                all.extend(refs.iter());
                let mut vals = self.operands(&all);
                let actual_v = if has_actual {
                    vals.remove(0)
                } else {
                    lit("Empty")
                };
                let file = self.prog.modules[self.src_module()].rel_path.clone();
                let line = self.line_of(call_e.span);
                let mut argv = vec![
                    self.str_lit(&name),
                    lit(if negated { "True" } else { "False" }),
                    actual_v,
                    self.str_lit(&file),
                    lit(format!("{line}&")),
                ];
                argv.extend(vals);
                self.finish_call(target("Match"), argv, want, false)
            }
        })
    }
}
