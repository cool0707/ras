//! Binary operators.

use super::*;

impl Checker<'_> {
    pub(super) fn binary(&mut self, e: &Expr, op: BinaryOp, lhs: &Expr, rhs: &Expr) -> Type {
        match op {
            BinaryOp::And | BinaryOp::Or => {
                let mark = self.prog.repairs.len();
                self.cond(lhs);
                let lt = self.cond_type.clone();
                let (t, f) = self.guard_facts(lhs, &Vec::new());
                let facts = if op == BinaryOp::And { t } else { f };
                self.with_facts(facts, &mut |n| assigns_in_expr(rhs, n), |ck| ck.cond(rhs));
                let rt = self.cond_type.clone();
                self.repair_bitwise(op, lhs, rhs, [&lt, &rt], mark);
                Type::Bool
            }
            BinaryOp::Coalesce => {
                let a = self.value(lhs, None);
                let b = self.value(rhs, Some(&a));
                if !(a.is_object() || matches!(a, Type::Any | Type::CellValue | Type::Error)) {
                    self.err(lhs.span, "E0394", ras_i18n::trf!("`??` の左辺はオブジェクト型か `any` である必要があります（`{}` は null になりません）", "The left side of `??` must be an object type or `any` (`{}` is never null)", self.show(&a)));
                    return Type::Error;
                }
                // An error value is not null: it stays (spec §2.6.6).
                if a == Type::CellValue {
                    return Type::CellValue;
                }
                if a == Type::Any || a == Type::Null {
                    return if b == Type::Null { Type::Any } else { b };
                }
                self.coerce(rhs, &b, &a);
                a
            }
            _ => {
                let a = self.value(lhs, None);
                let b = self.value(rhs, None);
                if matches!(op, BinaryOp::Eq | BinaryOp::Ne) {
                    self.lint_typeof_name(lhs, rhs);
                    self.lint_db_null_comparison(e.span, lhs, rhs, &a, &b);
                }
                self.binary_types(e.span, op, &a, &b, lhs, rhs)
            }
        }
    }

    /// A comparison VBA makes after its implicit conversions: a Range stands for its value,
    /// `True` compared with a number is -1.
    pub(super) fn repair_comparison(&mut self, a: &Type, b: &Type, lhs: &Expr, rhs: &Expr) {
        for (t, e, other) in [(a, lhs, b), (b, rhs, a)] {
            if self.repaired_bitwise(e) {
                // (Compared as the number it becomes.)
                continue;
            }
            if let Some(member) = self.default_value_member(t) {
                if !other.is_object() && *other != Type::Null {
                    self.repair(
                        e.span,
                        "E0396",
                        format!("{}.{member}", self.source_operand(e)),
                    );
                }
            } else if let (ExprKind::Bool(v), true) = (&e.peel().kind, self.is_numeric(other)) {
                self.repair(e.span, "E0396", if *v { "-1" } else { "0" });
            } else if matches!(t, Type::Str | Type::Date) && self.is_numeric(other) {
                // A string compared with a number is compared as a number; a date, as the
                // number of days it is (`d > 0`: a date was set).
                self.repair(e.span, "E0396", format!("cDbl({})", self.source(e.span)));
            } else if *t == Type::Bool && self.is_numeric(other) {
                self.repair(
                    e.span,
                    "E0396",
                    format!("({} ? -1 : 0)", self.source_operand(e)),
                );
            }
        }
    }

    /// `e` is an `a && b` that [`Self::repair_bitwise`] makes `a & b`: once that is done, it is a
    /// number, and what it needs then is seen in the next round.
    pub(super) fn repaired_bitwise(&self, e: &Expr) -> bool {
        match &e.peel().kind {
            ExprKind::Binary {
                op: BinaryOp::And | BinaryOp::Or,
                lhs,
                rhs,
            } => self
                .bitwise
                .contains(&(self.module, Span::new(lhs.span.start(), rhs.span.end()))),
            _ => false,
        }
    }

    /// `a && b` between integers was VBA's bitwise `And` (`flags And mask`): `a & b`. `mark` is
    /// where the repairs of the operands start; they give way to this one.
    pub(super) fn repair_bitwise(
        &mut self,
        op: BinaryOp,
        lhs: &Expr,
        rhs: &Expr,
        types: [&Type; 2],
        mark: usize,
    ) {
        // (An operand of unknown type goes along with an integer: VBA's `And` is bitwise.)
        let integer = |t: &&Type| t.is_integer() || matches!(t, Type::Enum(_));
        if !types.iter().any(integer)
            || !types
                .iter()
                .all(|t| integer(t) || matches!(t, Type::Any | Type::CellValue))
        {
            return;
        }
        let gap = Span::new(lhs.span.end(), rhs.span.start());
        let (logical, bitwise) = if op == BinaryOp::And {
            ("&&", "&")
        } else {
            ("||", "|")
        };
        let text = self.source(gap);
        if text.trim() != logical {
            return;
        }
        self.prog.repairs.truncate(mark);
        self.repair(gap, "E0303", text.replace(logical, bitwise));
        self.bitwise
            .insert((self.module, Span::new(lhs.span.start(), rhs.span.end())));
    }

    /// `typeof x == "string"`: RAS's `typeof` is VBA's `TypeName` (`"String"`, `"Long"`, `"Worksheet"` ...).
    pub(super) fn lint_typeof_name(&mut self, lhs: &Expr, rhs: &Expr) {
        let (lit, other) = match (&lhs.peel().kind, &rhs.peel().kind) {
            (
                ExprKind::Unary {
                    op: UnaryOp::TypeOf,
                    ..
                },
                ExprKind::Str(s),
            ) => (rhs, s),
            (
                ExprKind::Str(s),
                ExprKind::Unary {
                    op: UnaryOp::TypeOf,
                    ..
                },
            ) => (lhs, s),
            _ => return,
        };
        let hint = match other.as_str() {
            "string" => "\"String\"",
            "number" => ras_i18n::tr!("\"Long\" / \"Double\" など", "\"Long\" / \"Double\" etc."),
            "boolean" => "\"Boolean\"",
            "object" => ras_i18n::tr!(
                "\"Object\" かクラス名（`instanceof` を使うと型が絞り込まれます）",
                "\"Object\" or a class name (`instanceof` narrows the type)"
            ),
            "undefined" => "\"Empty\"",
            "function" | "bigint" | "symbol" => ras_i18n::tr!("VBA の型名", "a VBA type name"),
            _ => return,
        };
        self.warn(lit.span, "W0312", ras_i18n::trf!("`typeof` は VBA の `TypeName` と同じ型名を返すため、`\"{other}\"` とは一致しません。{hint} と比較してください", "`typeof` returns the type names of VBA's `TypeName`, so it never equals `\"{other}\"`. Compare it with {hint}."));
    }

    pub(super) fn binary_types(
        &mut self,
        span: Span,
        op: BinaryOp,
        a: &Type,
        b: &Type,
        lhs: &Expr,
        rhs: &Expr,
    ) -> Type {
        // `v == null` is `IsEmpty` / `IsNull`, which take an error value.
        let null_check =
            matches!(op, BinaryOp::Eq | BinaryOp::Ne) && (*a == Type::Null || *b == Type::Null);
        if !null_check {
            let what = if op.is_comparison() {
                ras_i18n::tr!("比較する", "comparing it")
            } else {
                ras_i18n::tr!("演算に使う", "using it in arithmetic")
            };
            self.warn_cell_value(lhs, a, what);
            self.warn_cell_value(rhs, b, what);
        }
        if a.is_error() || b.is_error() {
            return if op.is_comparison() {
                Type::Bool
            } else {
                Type::Error
            };
        }
        match op {
            BinaryOp::Add if *a == Type::Str || *b == Type::Str => {
                let other = if *a == Type::Str { b } else { a };
                // VBA's `+` of a number and a string adds numbers (`n + "14"` is not "…14"):
                // in code converted from VBA the string is read as a number.
                if self.is_numeric(other) {
                    let text = if *a == Type::Str { lhs } else { rhs };
                    if !matches!(text.peel().kind, ExprKind::Str(_) | ExprKind::Template(_)) {
                        let fixed = format!("cDbl({})", self.source(text.span));
                        self.repair(text.span, "plus", fixed);
                    }
                }
                if !self.stringifiable(other) {
                    self.err(
                        span,
                        "E0381",
                        ras_i18n::trf!(
                            "`{}` は文字列と連結できません",
                            "`{}` cannot be concatenated with a string",
                            self.show(other)
                        ),
                    );
                }
                Type::Str
            }
            BinaryOp::Add | BinaryOp::Sub | BinaryOp::Mul | BinaryOp::Div | BinaryOp::Rem => {
                if (!self.is_numeric(a) || !self.is_numeric(b))
                    && !(matches!(a, Type::Date) || matches!(b, Type::Date))
                {
                    self.err(
                        span,
                        "E0387",
                        ras_i18n::trf!(
                            "演算子 `{}` は `{}` と `{}` には使えません",
                            "The operator `{}` cannot be applied to `{}` and `{}`",
                            op.symbol(),
                            self.show(a),
                            self.show(b)
                        ),
                    );
                    return Type::Error;
                }
                if op == BinaryOp::Sub && *a == Type::Date && *b == Type::Date {
                    return Type::Double;
                }
                match self.promote(a, b) {
                    Some(t) => {
                        self.check_const_overflow(span, op, &t, lhs, rhs);
                        t
                    }
                    None => {
                        self.err(
                            span,
                            "E0395",
                            ras_i18n::trf!(
                                "`{}` と `{}` の混在した演算には明示的な型変換（`as`）が必要です",
                                "An operation mixing `{}` and `{}` needs an explicit conversion (`as`)",
                                self.show(a),
                                self.show(b)
                            ),
                        );
                        Type::Error
                    }
                }
            }
            BinaryOp::Pow => {
                if !self.is_numeric(a) || !self.is_numeric(b) {
                    self.err(
                        span,
                        "E0387",
                        ras_i18n::tr!("`**` は数値にのみ使えます", "`**` only applies to numbers"),
                    );
                }
                Type::Double
            }
            BinaryOp::Eq | BinaryOp::Ne => {
                if !self.comparable(a, b, true) {
                    self.repair_comparison(a, b, lhs, rhs);
                    let hint = self.comparison_hint(a, b, lhs, rhs);
                    self.err(
                        span,
                        "E0396",
                        ras_i18n::trf!(
                            "`{}` と `{}` は比較できません{}",
                            "`{}` and `{}` cannot be compared{}",
                            self.show(a),
                            self.show(b),
                            hint
                        ),
                    );
                }
                Type::Bool
            }
            BinaryOp::Lt | BinaryOp::Le | BinaryOp::Gt | BinaryOp::Ge => {
                if !self.comparable(a, b, false) {
                    self.repair_comparison(a, b, lhs, rhs);
                    let hint = self.comparison_hint(a, b, lhs, rhs);
                    self.err(
                        span,
                        "E0396",
                        ras_i18n::trf!(
                            "`{}` と `{}` は大小比較できません{}",
                            "`{}` and `{}` cannot be ordered{}",
                            self.show(a),
                            self.show(b),
                            hint
                        ),
                    );
                }
                Type::Bool
            }
            BinaryOp::BitAnd
            | BinaryOp::BitOr
            | BinaryOp::BitXor
            | BinaryOp::Shl
            | BinaryOp::Shr => {
                let int_like = |t: &Type| {
                    t.is_integer() || matches!(t, Type::Enum(_) | Type::Any | Type::CellValue)
                };
                if !int_like(a) || !int_like(b) {
                    self.err(
                        span,
                        "E0387",
                        ras_i18n::trf!(
                            "ビット演算子 `{}` は整数にのみ使えます",
                            "The bitwise operator `{}` only applies to integers",
                            op.symbol()
                        ),
                    );
                    return Type::Error;
                }
                if matches!(op, BinaryOp::Shl | BinaryOp::Shr) {
                    return if *a == Type::Long {
                        Type::Long
                    } else {
                        Type::Int
                    };
                }
                self.promote(a, b).unwrap_or(Type::Int)
            }
            BinaryOp::And | BinaryOp::Or | BinaryOp::Coalesce => Type::Bool,
        }
    }

    /// Constant integer expressions that overflow are compile errors (spec §2.3).
    pub(super) fn check_const_overflow(
        &mut self,
        span: Span,
        op: BinaryOp,
        ty: &Type,
        lhs: &Expr,
        rhs: &Expr,
    ) {
        let (Some(a), Some(b)) = (const_int(lhs), const_int(rhs)) else {
            return;
        };
        let r = match op {
            BinaryOp::Add => a.checked_add(b),
            BinaryOp::Sub => a.checked_sub(b),
            BinaryOp::Mul => a.checked_mul(b),
            BinaryOp::Div | BinaryOp::Rem if b == 0 => {
                self.err(
                    span,
                    "E0397",
                    ras_i18n::tr!(
                        "定数式でのゼロ除算です",
                        "Division by zero in a constant expression"
                    ),
                );
                return;
            }
            _ => return,
        };
        let fits = match (r, ty) {
            (Some(v), Type::Int) => i32::try_from(v).is_ok(),
            (Some(v), Type::Long) => i64::try_from(v).is_ok(),
            (None, _) => false,
            _ => true,
        };
        if !fits {
            self.err(span, "E0397", ras_i18n::trf!("定数式が `{}` の範囲を超えます（オーバーフロー）。片方を `long`（`123L`）か `double` にしてください", "The constant expression overflows `{}`. Make one operand `long` (`123L`) or `double`.", self.show(ty)));
        }
    }

    // ------------------------------------------------------------------ lambdas
}
