//! W0316: a sheet's name found by a partial match; W0317: `Range.find` without `lookAt`.
//!
//! A macro that looks for the sheet "照明" with `inStr(ws.name, "照明") > 0`, `like(ws.name,
//! "*照明*")` or `/照明/.test(ws.name)` also takes the sheet "照明制御", and which one it takes
//! depends on the order of the sheets: in the original of 様式2Eチェッカー the comments went to
//! the wrong sheet that way. A heading found by `range.find("数量")` without `lookAt` matches
//! "数量単位" too (the default is a partial match, and Excel keeps the last search's setting).
//! These warnings tell before. When the workbook's sheets are known, the warning names the sheets
//! the pattern matches.

use std::collections::HashSet;

use ras_syntax::ast::{ClassMember, Expr, ExprKind, FnDecl, Item, Span, Stmt, StmtKind};

use crate::astutil::{visit_module, Visit};
use crate::diag::{Diagnostic, Severity};
use crate::intrinsics::Intr;
use crate::model::*;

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

/// How a pattern matches a name.
enum Pattern {
    /// `inStr` / `includes` / `indexOf`: the text anywhere.
    Contains(String),
    StartsWith(String),
    EndsWith(String),
    /// `like` with `*` at an end.
    Like(String),
    /// A regular expression without `^…$`.
    Regex(String),
}

impl Pattern {
    /// Whether `name` matches (for the sheets the warning names); `None`: not known.
    fn matches(&self, name: &str) -> Option<bool> {
        let lower = name.to_lowercase();
        Some(match self {
            Pattern::Contains(t) => lower.contains(&t.to_lowercase()),
            Pattern::StartsWith(t) => lower.starts_with(&t.to_lowercase()),
            Pattern::EndsWith(t) => lower.ends_with(&t.to_lowercase()),
            Pattern::Like(p) => like(name, p),
            Pattern::Regex(p) => {
                // Plain text only: the sheets a pattern with special characters matches are
                // not worked out here.
                if p.chars().any(|c| "\\.[](){}*+?|^$".contains(c)) {
                    return None;
                }
                lower.contains(&p.to_lowercase())
            }
        })
    }

    /// The exact form to suggest.
    fn exact(&self, shown: &str) -> String {
        let text = match self {
            Pattern::Contains(t) | Pattern::StartsWith(t) | Pattern::EndsWith(t) => t.clone(),
            Pattern::Like(p) => p.trim_matches('*').to_string(),
            Pattern::Regex(p) => p.trim_start_matches('^').trim_end_matches('$').to_string(),
        };
        format!("{shown} == \"{text}\"")
    }
}

/// VBA's `Like` with `*` and `?` (the other forms are taken as text).
fn like(name: &str, pattern: &str) -> bool {
    fn go(n: &[char], p: &[char]) -> bool {
        match p.split_first() {
            None => n.is_empty(),
            Some(('*', rest)) => (0..=n.len()).any(|i| go(&n[i..], rest)),
            Some(('?', rest)) => !n.is_empty() && go(&n[1..], rest),
            Some((c, rest)) => {
                n.first()
                    .is_some_and(|x| x.to_lowercase().eq(c.to_lowercase()))
                    && go(&n[1..], rest)
            }
        }
    }
    let n: Vec<char> = name.chars().collect();
    let p: Vec<char> = pattern.chars().collect();
    go(&n, &p)
}

struct Walker<'p> {
    prog: &'p Program,
    module: ModuleId,
    fns: Vec<(u32, u32)>,
    /// Locals given a sheet's name, by (function, local).
    sheet_names: HashSet<(u32, LocalId)>,
    /// Locals given a regular expression literal: (function, local) → the pattern.
    regexes: Vec<((u32, LocalId), String)>,
    out: Vec<Diagnostic>,
}

impl<'p> Walker<'p> {
    fn function(&self, at: Span) -> u32 {
        let at = u32::from(at.start());
        self.fns
            .iter()
            .filter(|(s, e)| *s <= at && at < *e)
            .min_by_key(|(s, e)| e - s)
            .map_or(u32::MAX, |(s, _)| *s)
    }

    fn info(&self) -> &'p TypeInfo {
        &self.prog.modules[self.module].info
    }

    fn local(&self, e: &Expr) -> Option<(u32, LocalId)> {
        match (&e.kind, self.info().res.get(&e.id)) {
            (ExprKind::Name(_), Some(Res::Local(l))) => Some((self.function(e.span), *l)),
            _ => None,
        }
    }

    /// `e` is the name of a sheet: `ws.name` of a worksheet (or of `Sheets`' item), or a local
    /// given one.
    fn is_sheet_name(&self, e: &Expr) -> bool {
        let e = e.peel();
        if let Some(l) = self.local(e) {
            return self.sheet_names.contains(&l);
        }
        let ExprKind::Member { object, name, .. } = &e.kind else {
            return false;
        };
        if !name.text.eq_ignore_ascii_case("name") {
            return false;
        }
        let prog = self.prog;
        match self.info().ty(object.peel().id) {
            Type::Class(c, _) => {
                let d = &prog.classes[c];
                d.kind == ClassKind::Host
                    && d.namespace.as_deref() == Some("Excel")
                    && matches!(d.name.as_str(), "Worksheet" | "Chart")
            }
            _ => false,
        }
    }

    /// The text of a string literal.
    fn literal(e: &Expr) -> Option<&str> {
        match &e.peel().kind {
            ExprKind::Str(s) => Some(s),
            _ => None,
        }
    }

    /// The pattern of a regular expression literal, or of a local given one.
    fn regex(&self, e: &Expr) -> Option<String> {
        let e = e.peel();
        if let ExprKind::Regex(r) = &e.kind {
            return Some(r.pattern.clone());
        }
        let l = self.local(e)?;
        self.regexes
            .iter()
            .find(|(k, _)| *k == l)
            .map(|(_, p)| p.clone())
    }

    fn intrinsic(&self, e: &Expr) -> Option<Intr> {
        match self.info().calls.get(&e.id).map(|c| &c.target) {
            Some(CallTarget::Intrinsic(i)) => Some(*i),
            _ => None,
        }
    }

    /// The function of the type definitions `e` calls, with its class (`(Some("Range"), "Find")`).
    fn host_call(&self, e: &Expr) -> Option<(Option<&'p str>, &'p str, &'p str)> {
        let prog = self.prog;
        match self.info().calls.get(&e.id).map(|c| &c.target) {
            Some(CallTarget::Host(f) | CallTarget::Method(f) | CallTarget::Fn(f)) => {
                let d = &prog.fns[*f];
                let FnKind::Host { class } = d.kind else {
                    return None;
                };
                Some((
                    class.map(|c| prog.classes[c].name.as_str()),
                    prog.modules[d.module].key.as_str(),
                    d.vba_name(),
                ))
            }
            _ => None,
        }
    }

    fn warn_sheet(&mut self, span: Span, shown: &str, pattern: Pattern) {
        let sheets = &self.prog.context.sheet_names;
        let hits: Vec<&str> = sheets
            .iter()
            .filter(|s| pattern.matches(s) == Some(true))
            .map(String::as_str)
            .collect();
        let exact = pattern.exact(shown);
        let mut message = ras_i18n::trf!(
            "シートの名前を部分一致で探しています。名前の一部が同じほかのシート（「照明」に対する「照明制御」など）にも一致し、どちらを選ぶかはシートの並びで決まります。名前全体と比べてください（`{exact}`、正規表現なら `^…$`）",
            "This looks for a sheet's name by a partial match. It also matches another sheet whose name contains the same text (\"Light\" and \"Light control\"), and which one it takes depends on the order of the sheets. Compare the whole name (`{exact}`, or `^…$` in a regular expression)"
        );
        if hits.len() >= 2 {
            let list = hits
                .iter()
                .map(|s| format!("「{s}」"))
                .collect::<Vec<_>>()
                .join("");
            message.push_str(&ras_i18n::trf!(
                "。ブックでは{list}の {} 個のシートに一致します",
                ". In the workbook it matches {} sheets: {list}",
                hits.len()
            ));
        }
        self.out.push(Diagnostic {
            severity: Severity::Warning,
            code: "W0316",
            message,
            module: Some(self.module),
            span,
        });
    }
}

impl<'a> Visit<'a> for Walker<'a> {
    fn stmt(&mut self, s: &'a Stmt) {
        if let StmtKind::Var(d) = &s.kind {
            let info = self.info();
            if let (Some(init), Some(l)) = (
                &d.init,
                info.decl_locals.get(&u32::from(d.name.span.start())),
            ) {
                let key = (self.function(d.name.span), *l);
                if self.is_sheet_name(init) {
                    self.sheet_names.insert(key);
                }
                if let ExprKind::Regex(r) = &init.peel().kind {
                    self.regexes.push((key, r.pattern.clone()));
                }
            }
        }
    }

    fn expr(&mut self, e: &'a Expr) {
        let ExprKind::Call { callee, args, .. } = &e.kind else {
            return;
        };
        // `ws.name.includes("照明")`, `.startsWith`, `.endsWith`, `.indexOf`
        if let (Some(i), ExprKind::Member { object, .. }) = (self.intrinsic(e), &callee.kind) {
            if self.is_sheet_name(object) {
                if let Some(t) = args.first().and_then(Walker::literal) {
                    let p = match i {
                        Intr::StrIncludes | Intr::StrIndexOf | Intr::StrLastIndexOf => {
                            Some(Pattern::Contains(t.into()))
                        }
                        Intr::StrStartsWith => Some(Pattern::StartsWith(t.into())),
                        Intr::StrEndsWith => Some(Pattern::EndsWith(t.into())),
                        _ => None,
                    };
                    if let Some(p) = p {
                        let shown = crate::check::cell_value_label(object.peel());
                        self.warn_sheet(e.span, &shown, p);
                    }
                }
                return;
            }
        }
        // `like(ws.name, "*照明*")`
        if self.intrinsic(e) == Some(Intr::Like) {
            if let (Some(n), Some(p)) = (args.first(), args.get(1).and_then(Walker::literal)) {
                if self.is_sheet_name(n) && (p.starts_with('*') || p.ends_with('*')) {
                    let shown = crate::check::cell_value_label(n.peel());
                    self.warn_sheet(e.span, &shown, Pattern::Like(p.into()));
                }
            }
            return;
        }
        let Some((class, module, name)) = self.host_call(e) else {
            return;
        };
        match (class, module, name) {
            // `inStr(ws.name, "照明")`, `inStr(1, ws.name, "照明")`
            (None, "vba.d", "InStr" | "InStrRev") => {
                let (n, t) = if args.len() >= 3 && name == "InStr" {
                    (args.get(1), args.get(2))
                } else {
                    (args.first(), args.get(1))
                };
                if let (Some(n), Some(t)) = (n, t.and_then(Walker::literal)) {
                    if self.is_sheet_name(n) {
                        let shown = crate::check::cell_value_label(n.peel());
                        self.warn_sheet(e.span, &shown, Pattern::Contains(t.into()));
                    }
                }
            }
            // `/照明/.test(ws.name)`
            (Some("RegExp"), _, "Test" | "Execute") => {
                let ExprKind::Member { object, .. } = &callee.kind else {
                    return;
                };
                if let (Some(p), Some(n)) = (self.regex(object), args.first()) {
                    if self.is_sheet_name(n) && !(p.starts_with('^') && p.ends_with('$')) {
                        let shown = crate::check::cell_value_label(n.peel());
                        self.warn_sheet(e.span, &shown, Pattern::Regex(p));
                    }
                }
            }
            // `range.find("数量")` without `lookAt`
            (Some("Range"), _, "Find") => {
                let named = args.iter().any(|a| {
                    matches!(&a.kind, ExprKind::NamedArg { name, .. } if name.text.eq_ignore_ascii_case("lookAt"))
                });
                let positional = args
                    .iter()
                    .filter(|a| !matches!(a.kind, ExprKind::NamedArg { .. }))
                    .count();
                if !named
                    && positional < 4
                    && args
                        .first()
                        .is_some_and(|a| Walker::literal(a).is_some_and(|t| !t.contains('*')))
                {
                    let at = match &callee.kind {
                        ExprKind::Member { name, .. } => name.span,
                        _ => callee.span,
                    };
                    self.out.push(Diagnostic {
                        severity: Severity::Warning,
                        code: "W0317",
                        message: ras_i18n::trf!(
                            "`lookAt` のない `find` は、前回の検索の設定（既定は部分一致 `xlPart`）で探すため、「数量」で「数量単位」のセルも見つかります。セル全体と比べるなら `lookAt: xlWhole` を付けるか、見出しを探すなら `ws.find(\"…\")` を使ってください",
                            "`find` without `lookAt` uses the setting of the last search (a partial match, `xlPart`, by default), so \"Qty\" also finds a cell \"Qty unit\". Give `lookAt: xlWhole` to compare whole cells, or use `ws.find(\"…\")` to find a heading"
                        ),
                        module: Some(self.module),
                        span: at,
                    });
                }
            }
            _ => {}
        }
    }
}

/// The warnings for the modules of the project (not its tests).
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
            sheet_names: HashSet::new(),
            regexes: Vec::new(),
            out: Vec::new(),
        };
        visit_module(&md.ast, &mut w);
        out.append(&mut w.out);
    }
    prog.diagnostics.extend(out);
}

#[cfg(test)]
mod tests {
    use super::like;

    #[test]
    fn like_matches_as_vba() {
        assert!(like("照明制御", "*照明*"));
        assert!(like("照明", "照明*"));
        assert!(!like("制御", "照明*"));
        assert!(like("Sheet12", "sheet??"));
    }
}
