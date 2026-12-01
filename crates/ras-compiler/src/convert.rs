//! W0315: a value of a cell converted with `cInt` / `cLng` / `cDbl` / `cDate` … without checking
//! that it is a number or a date.
//!
//! A cell holds what people typed: "十二" in a column of quantities, "未定" for a date. VBA's
//! conversions raise a type mismatch (13) on such text, and the macro stops in the middle of its
//! work. The run on the stand-in passes when the test's workbook happens to hold only numbers, so
//! the compiler tells before. A conversion is checked when its argument is a cell's value (of type
//! `cellValue`) or a variable that was given one (`const v = ws.range("A1").value`); it is quiet
//! when the same function asks `isNumeric(…)` (`isDate(…)` for `cDate`) or `typeof …` about the
//! same expression.

use std::collections::{HashMap, HashSet};

use ras_syntax::ast::{ClassMember, Expr, ExprKind, FnDecl, Item, Span, Stmt, StmtKind, UnaryOp};

use crate::astutil::{visit_module, Visit};
use crate::diag::{Diagnostic, Severity};
use crate::model::*;

/// VBA's conversions that raise error 13 on text that is not a number (`CDate`: not a date).
const NUMERIC: &[&str] = &[
    "CByte", "CInt", "CLng", "CLngLng", "CLngPtr", "CSng", "CDbl", "CCur", "CDec",
];

/// The functions of the module, by the range of their source: (start, end).
fn functions(module: &ras_syntax::ast::Module) -> Vec<(u32, u32)> {
    let mut out = Vec::new();
    let mut add = |d: &FnDecl| out.push((u32::from(d.span.start()), u32::from(d.span.end())));
    for item in &module.items {
        match item {
            Item::Fn(d) => add(d),
            Item::Accessor(a) => add(&a.func),
            Item::Class(c) => {
                for m in &c.members {
                    match m {
                        ClassMember::Method(m) => add(&m.func),
                        ClassMember::Ctor(d) => add(d),
                        ClassMember::Accessor(a) => add(&a.func),
                        ClassMember::Field(_) => {}
                    }
                }
            }
            _ => {}
        }
    }
    out
}

struct Walker<'p> {
    prog: &'p Program,
    module: ModuleId,
    fns: Vec<(u32, u32)>,
    /// Locals given a cell's value, by (function, local).
    from_cell: HashSet<(u32, LocalId)>,
    /// What each function checks: (function, `isNumeric` / `isDate`, the expression's text).
    checked: HashSet<(u32, &'static str, String)>,
    /// The conversions to report, in order: (function, where, argument, check, the type of an
    /// implicit conversion).
    found: Vec<(u32, Span, &'p Expr, &'static str, Option<String>)>,
}

impl<'p> Walker<'p> {
    /// The function the offset is in (the innermost).
    fn function(&self, at: Span) -> u32 {
        let at = u32::from(at.start());
        self.fns
            .iter()
            .filter(|(s, e)| *s <= at && at < *e)
            .min_by_key(|(s, e)| e - s)
            .map_or(u32::MAX, |(s, _)| *s)
    }

    fn text(&self, e: &Expr) -> String {
        let text = &self.prog.modules[self.module].text;
        let (s, t) = (usize::from(e.span.start()), usize::from(e.span.end()));
        text.get(s..t)
            .unwrap_or_default()
            .chars()
            .filter(|c| !c.is_whitespace())
            .collect()
    }

    /// The VBA function of the standard library `e` calls (`CInt`, `IsNumeric` …).
    fn vba_call(&self, e: &Expr) -> Option<&'p str> {
        let prog = self.prog;
        match prog.modules[self.module]
            .info
            .calls
            .get(&e.id)
            .map(|c| &c.target)
        {
            Some(CallTarget::Host(f) | CallTarget::Fn(f))
                if prog.modules[prog.fns[*f].module].key == "vba.d" =>
            {
                Some(prog.fns[*f].vba_name())
            }
            _ => None,
        }
    }

    /// `e` is a cell's value, or holds one (a call given one that gives back text or `any`,
    /// as `Excel.errorToNull(…)` and `trim(…)` do).
    fn is_cell(&self, e: &Expr) -> bool {
        let info = &self.prog.modules[self.module].info;
        let e = e.peel();
        match info.ty(e.id) {
            Type::CellValue => return true,
            Type::Any | Type::Str => {}
            _ => return false,
        }
        match &e.kind {
            ExprKind::Name(_) => match info.res.get(&e.id) {
                Some(Res::Local(l)) => self.from_cell.contains(&(self.function(e.span), *l)),
                _ => false,
            },
            ExprKind::Call { args, .. } => args.iter().any(|a| self.is_cell(a)),
            _ => false,
        }
    }
}

/// The check a value converted to type `t` needs: `IsNumeric` for a number, `IsDate` for a date.
fn check_for(t: &Type) -> Option<&'static str> {
    match t {
        Type::Byte
        | Type::Short
        | Type::Int
        | Type::Long
        | Type::Float
        | Type::Double
        | Type::Currency
        | Type::Decimal => Some("IsNumeric"),
        Type::Date => Some("IsDate"),
        _ => None,
    }
}

impl<'a> Walker<'a> {
    /// A value converted implicitly, without `cInt` and the like: given to a variable, an
    /// argument or a field of a number's or a date's type (VBA converts it as `CInt` would).
    fn implicit_to(&mut self, value: &'a Expr, to: &Type) {
        let Some(check) = check_for(to) else { return };
        if !matches!(
            self.prog.modules[self.module].info.ty(value.peel().id),
            Type::CellValue | Type::Any | Type::Str
        ) {
            return;
        }
        let f = self.function(value.span);
        self.found
            .push((f, value.span, value, check, Some(self.prog.show(to))));
    }

    fn implicit(&mut self, e: &'a Expr) {
        let prog = self.prog;
        let info = &prog.modules[self.module].info;
        match &e.kind {
            ExprKind::Assign {
                op: None,
                target,
                value,
            } => {
                let t = info.ty(target.id);
                self.implicit_to(value, &t);
            }
            ExprKind::Call { args, .. } => {
                let f = match info.calls.get(&e.id).map(|c| &c.target) {
                    Some(CallTarget::Fn(f) | CallTarget::Method(f)) => *f,
                    _ => return,
                };
                let params = &prog.fns[f].params;
                for (a, p) in args.iter().zip(params) {
                    if p.rest || matches!(a.kind, ras_syntax::ast::ExprKind::NamedArg { .. }) {
                        break;
                    }
                    self.implicit_to(a, &p.ty);
                }
            }
            _ => {}
        }
    }
}

impl<'a> Visit<'a> for Walker<'a> {
    fn stmt(&mut self, s: &'a Stmt) {
        if let StmtKind::Var(d) = &s.kind {
            let info = &self.prog.modules[self.module].info;
            if let (Some(init), Some(l), Some(_)) = (
                &d.init,
                info.decl_locals.get(&u32::from(d.name.span.start())),
                &d.ty,
            ) {
                let at = u32::from(d.name.span.start());
                if let Some(f) = crate::query::fn_at(self.prog, self.module, at) {
                    if let Some(local) = self.prog.fns[f].locals.get(*l) {
                        let t = local.ty.clone();
                        self.implicit_to(init, &t);
                    }
                }
            }
            if let (Some(init), Some(l)) = (
                &d.init,
                info.decl_locals.get(&u32::from(d.name.span.start())),
            ) {
                if self.is_cell(init) {
                    let f = self.function(d.name.span);
                    self.from_cell.insert((f, *l));
                }
            }
        }
    }

    fn expr(&mut self, e: &'a Expr) {
        self.implicit(e);
        match &e.kind {
            ExprKind::Unary {
                op: UnaryOp::TypeOf,
                operand,
            } => {
                let f = self.function(e.span);
                let t = self.text(operand);
                self.checked.insert((f, "IsNumeric", t.clone()));
                self.checked.insert((f, "IsDate", t));
            }
            ExprKind::Call { args, .. } => {
                let Some(name) = self.vba_call(e) else { return };
                let Some(arg) = args.first() else { return };
                let f = self.function(e.span);
                match name {
                    "IsNumeric" => {
                        self.checked.insert((f, "IsNumeric", self.text(arg)));
                    }
                    "IsDate" => {
                        self.checked.insert((f, "IsDate", self.text(arg)));
                    }
                    "CDate" => self.found.push((f, e.span, arg, "IsDate", None)),
                    n if NUMERIC.contains(&n) => {
                        self.found.push((f, e.span, arg, "IsNumeric", None))
                    }
                    _ => {}
                }
            }
            _ => {}
        }
    }
}

/// The warnings for the modules of the project (not its tests: a test's values are its own).
/// A W0313 (an error value) for the same argument is left out: this one says it too.
pub fn check(prog: &mut Program) {
    let mut out = Vec::new();
    for m in 0..prog.modules.len() {
        let md = &prog.modules[m];
        if md.kind != ModuleKind::User || md.is_test() {
            continue;
        }
        let mut w = Walker {
            prog,
            module: m,
            fns: functions(&md.ast),
            from_cell: HashSet::new(),
            checked: HashSet::new(),
            found: Vec::new(),
        };
        visit_module(&md.ast, &mut w);
        let mut seen = HashMap::new();
        for (f, call, arg, check, implicit) in std::mem::take(&mut w.found) {
            let text = w.text(arg);
            if !w.is_cell(arg) || w.checked.contains(&(f, check, text)) {
                continue;
            }
            if seen.insert(u32::from(call.start()), ()).is_some() {
                continue;
            }
            let shown = crate::check::cell_value_label(arg.peel());
            let conv = &md.text[usize::from(call.start())..]
                .split('(')
                .next()
                .unwrap_or_default()
                .trim()
                .to_string();
            let message = if let Some(to) = implicit {
                let test = if check == "IsDate" {
                    "isDate"
                } else {
                    "isNumeric"
                };
                ras_i18n::trf!("`{shown}` はセルの値で、{} でない文字列やエラー値のことがあります。型 `{to}` に入れると VBA が暗黙に変換し、そのとき実行時エラー（型が一致しません）になります。`{test}({shown})` で確かめてから入れてください", "`{shown}` is a cell's value: it may be text that is not {}, or an error value. Given to the type `{to}`, VBA converts it implicitly and then raises a run-time error (type mismatch). Check it with `{test}({shown})` before giving it", if check == "IsDate" { ras_i18n::tr!("日付", "a date") } else { ras_i18n::tr!("数値", "a number") })
            } else if check == "IsDate" {
                ras_i18n::trf!("`{shown}` はセルの値で、日付でない文字列やエラー値のことがあります。そのまま `{conv}` で変換すると、そのとき実行時エラー（型が一致しません）になります。`isDate({shown})` で確かめてから変換してください", "`{shown}` is a cell's value: it may be text that is not a date, or an error value. Converted by `{conv}` as it is, it then raises a run-time error (type mismatch). Check it with `isDate({shown})` before converting it")
            } else {
                ras_i18n::trf!("`{shown}` はセルの値で、数値でない文字列（「十二」など）やエラー値のことがあります。そのまま `{conv}` で変換すると、そのとき実行時エラー（型が一致しません）になります。`isNumeric({shown})` で確かめてから変換するか、文字列を 0 にしてよければ `val(cStr(…))` を使ってください", "`{shown}` is a cell's value: it may be text that is not a number (\"twelve\"), or an error value. Converted by `{conv}` as it is, it then raises a run-time error (type mismatch). Check it with `isNumeric({shown})` before converting it, or use `val(cStr(…))` when text may become 0")
            };
            out.push((
                arg.peel().span,
                Diagnostic {
                    severity: Severity::Warning,
                    code: "W0315",
                    message,
                    module: Some(m),
                    span: call,
                },
            ));
        }
    }
    let args: HashSet<(ModuleId, u32)> = out
        .iter()
        .map(|(a, d)| (d.module.unwrap_or_default(), u32::from(a.start())))
        .collect();
    prog.diagnostics.retain(|d| {
        d.code != "W0313"
            || !d
                .module
                .is_some_and(|m| args.contains(&(m, u32::from(d.span.start()))))
    });
    prog.diagnostics.extend(out.into_iter().map(|(_, d)| d));
}
