//! I0520: what may give another result on RAS (`ras run`, `ras test`, the debug run without
//! Excel) than in VBA (spec §14.10.5): the text of a date (it depends on the locale of Windows),
//! `typeof` of a union of several numeric types, and the arithmetic of `long`, `currency` and
//! `decimal` (doubles on RAS). Hints of the language server, and of `ras check --target
//! stand-in`: the VBA itself is right.

use ras_syntax::ast::{BinaryOp, Expr, ExprKind, Span, TemplatePart, UnaryOp};

use crate::astutil::{visit_module, Visit};
use crate::diag::{Diagnostic, Severity};
use crate::model::*;

struct Walker<'p> {
    prog: &'p Program,
    module: ModuleId,
    out: Vec<Diagnostic>,
}

impl Walker<'_> {
    fn ty(&self, e: &Expr) -> Type {
        self.prog.modules[self.module].info.ty(e.peel().id)
    }

    fn hint(&mut self, span: Span, message: String) {
        if self.out.iter().any(|d| d.span == span) {
            return;
        }
        self.out.push(Diagnostic {
            severity: Severity::Hint,
            code: "I0520",
            message,
            module: Some(self.module),
            span,
        });
    }

    fn date_text(&mut self, span: Span) {
        self.hint(span, ras_i18n::tr!(
            "日付を書式なしで文字列にしています。VBA ではその Windows の地域の設定の表記（日本では `2026/04/01`）になり、RAS 上の実行（ras run・ras test）では常に `2026/04/01` の形です。表記を決めるなら `format(d, \"yyyy/mm/dd\")` を使ってください",
            "A date is made text without a format. In VBA it is written as the regional settings of Windows have it (`4/1/2026` in the US); on RAS (ras run, ras test) always as `2026/04/01`. Use `format(d, \"yyyy/mm/dd\")` to decide how it is written"
        ).to_string());
    }

    /// The VBA function of the standard library `e` calls.
    fn vba_call(&self, e: &Expr) -> Option<&str> {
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
}

fn numeric_kinds(t: &Type) -> usize {
    match t {
        Type::Union(ts) => {
            let mut kinds: Vec<u8> = ts
                .iter()
                .filter_map(|t| match t {
                    Type::Byte => Some(0),
                    Type::Short => Some(1),
                    Type::Int | Type::Enum(_) => Some(2),
                    Type::Long => Some(3),
                    Type::Float => Some(4),
                    Type::Double => Some(5),
                    Type::Currency => Some(6),
                    Type::Decimal => Some(7),
                    _ => None,
                })
                .collect();
            kinds.sort_unstable();
            kinds.dedup();
            kinds.len()
        }
        _ => 0,
    }
}

impl<'a> Visit<'a> for Walker<'_> {
    fn expr(&mut self, e: &'a Expr) {
        match &e.kind {
            ExprKind::Template(parts) => {
                for p in parts {
                    if let TemplatePart::Expr(x) = p {
                        if self.ty(x) == Type::Date {
                            self.date_text(x.span);
                        }
                    }
                }
            }
            ExprKind::Call { args, .. } => match self.vba_call(e) {
                Some("CStr") if args.first().is_some_and(|a| self.ty(a) == Type::Date) => {
                    self.date_text(e.span)
                }
                Some("Format") if args.len() == 1 && self.ty(&args[0]) == Type::Date => {
                    self.date_text(e.span)
                }
                _ => {}
            },
            ExprKind::Unary {
                op: UnaryOp::TypeOf,
                operand,
            } => {
                if numeric_kinds(&self.ty(operand)) >= 2 {
                    self.hint(e.span, ras_i18n::tr!(
                        "数値の型を複数含むユニオン型の `typeof` は、RAS 上の実行（ras run・ras test）では整数を \"Long\"、ほかを \"Double\" とするため、VBA と結果が異なることがあります",
                        "`typeof` of a union of several numeric types gives \"Long\" for a whole number and \"Double\" otherwise on RAS (ras run, ras test), which may differ from VBA"
                    ).to_string());
                }
            }
            ExprKind::Binary { op, lhs, rhs } => {
                let (l, r) = (self.ty(lhs), self.ty(rhs));
                let exact = |t: &Type| matches!(t, Type::Currency | Type::Decimal);
                if matches!(op, BinaryOp::Eq | BinaryOp::Ne) && (exact(&l) || exact(&r)) {
                    self.hint(e.span, ras_i18n::tr!(
                        "`currency` / `decimal` は RAS 上の実行（ras run・ras test）では倍精度の浮動小数点数で計算するため、等しいかどうかの比較が VBA と異なることがあります（`0.1m + 0.2m == 0.3m` は VBA では真、RAS 上では偽）",
                        "`currency` / `decimal` are computed as doubles on RAS (ras run, ras test), so a comparison for equality may differ from VBA (`0.1m + 0.2m == 0.3m` is true in VBA, false on RAS)"
                    ).to_string());
                } else if matches!(op, BinaryOp::Mul | BinaryOp::Pow) && self.ty(e) == Type::Long {
                    self.hint(e.span, ras_i18n::tr!(
                        "`long` の掛け算・べき乗は、RAS 上の実行（ras run・ras test）では倍精度の浮動小数点数で計算するため、2^53（約 9×10^15）を超えると下の桁が VBA と異なります",
                        "`long` multiplication and powers are computed as doubles on RAS (ras run, ras test): beyond 2^53 (about 9×10^15) the low digits differ from VBA"
                    ).to_string());
                }
            }
            _ => {}
        }
    }
}

/// The hints for the modules of the project (not its tests).
pub fn check(prog: &Program) -> Vec<Diagnostic> {
    let mut out = Vec::new();
    for m in 0..prog.modules.len() {
        let md = &prog.modules[m];
        if md.kind != ModuleKind::User || md.is_test() {
            continue;
        }
        let mut w = Walker {
            prog,
            module: m,
            out: Vec::new(),
        };
        visit_module(&md.ast, &mut w);
        out.append(&mut w.out);
    }
    out
}
