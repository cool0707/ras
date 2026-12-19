//! Expressions: values, literals and names.

use super::*;

impl Checker<'_> {
    /// Checks an expression that must produce a value.
    pub(super) fn value(&mut self, e: &Expr, expect: Option<&Type>) -> Type {
        let t = self.expr(e, expect);
        match &t {
            Type::Void => {
                self.err(
                    e.span,
                    "E0370",
                    ras_i18n::tr!(
                        "この式は値を返しません（`void`）",
                        "This expression has no value (`void`)"
                    ),
                );
                Type::Error
            }
            Type::Ns(_) => {
                self.err(
                    e.span,
                    "E0370",
                    ras_i18n::tr!(
                        "ここには値が必要です（モジュール・名前空間・型は値として使えません）",
                        "A value is required here (modules, namespaces and types are not values)"
                    ),
                );
                Type::Error
            }
            _ => t,
        }
    }

    pub(super) fn expr(&mut self, e: &Expr, expect: Option<&Type>) -> Type {
        self.fx.cost += 1;
        let t = self.expr_inner(e, expect);
        let info = self.info();
        if let Some(slot) = info.expr_types.get_mut(e.id as usize) {
            *slot = t.clone();
        }
        t
    }

    pub(super) fn comparable(&self, a: &Type, b: &Type, equality: bool) -> bool {
        use Type::*;
        if a.is_error() || b.is_error() || a.is_any() || b.is_any() {
            return true;
        }
        // A union equals a value when one of its members can; ordering needs every member to be ordered.
        if let Some(ms) = a.union_members() {
            return if equality {
                ms.iter().any(|m| self.comparable(m, b, true))
            } else {
                ms.iter().all(|m| self.comparable(m, b, false))
            };
        }
        if let Some(ms) = b.union_members() {
            return if equality {
                ms.iter().any(|m| self.comparable(a, m, true))
            } else {
                ms.iter().all(|m| self.comparable(a, m, false))
            };
        }
        if a.is_numeric() && b.is_numeric() {
            return true;
        }
        match (a, b) {
            (Str, Str) | (Date, Date) => true,
            (Bool, Bool) => equality,
            (Param(x), Param(y)) => {
                x == y
                    && (equality
                        || matches!(
                            self.constraint_of(x),
                            Constraint::Comparable | Constraint::Numeric
                        ))
            }
            (Param(x), other) | (other, Param(x)) => match self.constraint_of(x) {
                Constraint::Numeric => other.is_numeric(),
                Constraint::ObjectType => equality && (other.is_object()),
                _ => false,
            },
            _ if a.is_object() && b.is_object() => equality,
            _ => false,
        }
    }

    pub(super) fn expr_inner(&mut self, e: &Expr, expect: Option<&Type>) -> Type {
        match &e.kind {
            ExprKind::Error => Type::Error,
            // Only reachable where the parser allows them but the context does not (spec §4.5).
            ExprKind::FromEnd(x) => {
                self.err(e.span, "E0386", ras_i18n::tr!("`^`（末尾からの位置）は、配列・文字列の添字か範囲の端にそのまま書いてください（`xs[^1]`、`xs[..^1]`。式は `xs[^(i + 1)]` のように括弧で囲みます）", "Write `^` (a position from the end) directly in an array or string index or at the end of a range (`xs[^1]`, `xs[..^1]`; put an expression in parentheses, as in `xs[^(i + 1)]`)"));
                self.value(x, None);
                Type::Error
            }
            ExprKind::Subscripts(subs) => {
                self.err(
                    e.span,
                    "E0417",
                    ras_i18n::tr!(
                        "複数の添字（`v[i, j]`）は、`any` の値の添字にだけ書けます",
                        "Multiple indexes (`v[i, j]`) are only allowed on `any` values"
                    ),
                );
                for x in subs {
                    self.value(x, None);
                }
                Type::Error
            }
            ExprKind::Range { start, end } => {
                self.err(
                    e.span,
                    "E0386",
                    ras_i18n::tr!("範囲（`..`）は配列・文字列の添字と `for...of` でだけ使えます", "Ranges (`..`) are only allowed in array and string indexes and in `for...of`"),
                );
                for x in [start, end].into_iter().flatten() {
                    self.value(x, None);
                }
                Type::Error
            }
            ExprKind::Int { value, suffix, .. } => {
                if *suffix == ast::NumSuffix::L {
                    if i64::try_from(*value).is_err() {
                        self.err(
                            e.span,
                            "E0380",
                            ras_i18n::tr!(
                                "整数リテラルが `long` の範囲を超えています",
                                "Integer literal is out of the range of `long`"
                            ),
                        );
                    }
                    Type::Long
                } else if i32::try_from(*value).is_ok() {
                    Type::Int
                } else if i64::try_from(*value).is_ok() {
                    Type::Long
                } else {
                    self.err(
                        e.span,
                        "E0380",
                        ras_i18n::tr!(
                            "整数リテラルが `long` の範囲を超えています",
                            "Integer literal is out of the range of `long`"
                        ),
                    );
                    Type::Error
                }
            }
            ExprKind::Float { suffix, .. } => match suffix {
                ast::NumSuffix::F => Type::Float,
                ast::NumSuffix::M => Type::Decimal,
                _ => Type::Double,
            },
            ExprKind::Str(_) => Type::Str,
            // A `VBScript.RegExp` (spec §2.8).
            ExprKind::Regex(_) => match self.prog.class_of_prog_id("VBScript.RegExp") {
                Some(c) => Type::Class(c, Vec::new()),
                None => Type::Any,
            },
            ExprKind::Template(parts) => {
                for p in parts {
                    if let ast::TemplatePart::Expr(x) = p {
                        let t = self.value(x, None);
                        // VBA's `&` makes a Boolean `True` / `False` (`CStr`), the template
                        // `true` / `false`: code converted from VBA says `cStr` (only it is
                        // repaired; nothing is wrong with the template itself).
                        if t == Type::Bool {
                            let fixed = format!("cStr({})", self.source(x.span));
                            self.repair(x.span, "E0381", fixed);
                        }
                        if !self.stringifiable(&t) {
                            if let Some(member) = self.default_value_member(&t) {
                                let fixed = format!("{}.{member}", self.source_operand(x));
                                self.repair(x.span, "E0381", fixed);
                            }
                            let hint = self.default_value_hint(x, &t);
                            self.err(
                                x.span,
                                "E0381",
                                ras_i18n::trf!(
                                    "`{}` は文字列に埋め込めません{}",
                                    "`{}` cannot be embedded in a string{}",
                                    self.show(&t),
                                    hint
                                ),
                            );
                        }
                    }
                }
                Type::Str
            }
            ExprKind::Bool(_) => Type::Bool,
            ExprKind::Null | ExprKind::Undefined => Type::Null,
            ExprKind::Name(id) => match self.name_access(e, id) {
                Access::Value(t) => {
                    self.check_readable(e, &id.text);
                    t
                }
                Access::Func { f, .. } if self.prog.fns[f].accessor_kind().is_some() => {
                    self.err(
                        e.span,
                        "E0382",
                        ras_i18n::trf!(
                            "プロパティ `{}` には引数が必要です（`{}(...)` と書きます）",
                            "The property `{}` takes arguments (write `{}(...)`)",
                            id.text,
                            id.text
                        ),
                    );
                    Type::Error
                }
                Access::Func { f, .. } => {
                    let def = &self.prog.fns[f];
                    if matches!(def.kind, FnKind::Host { .. })
                        && def.required_params() == 0
                        && def.ret_ty() != Type::Void
                    {
                        // Host functions without required arguments read like properties (`Now`, `Cells`).
                        def.ret_ty()
                    } else {
                        self.err(e.span, "E0382", ras_i18n::trf!("関数 `{}` を値として使うことはできません。呼び出すか、アロー関数 `(x) => {}(x)` で包んでください", "The function `{}` cannot be used as a value. Call it, or wrap it in an arrow function `(x) => {}(x)`.", id.text, id.text));
                        Type::Error
                    }
                }
                Access::Intrinsic(i) => {
                    if i.is_property() {
                        self.intrinsic_call(e, i, None, None, &[], expect)
                    } else {
                        self.err(
                            e.span,
                            "E0382",
                            ras_i18n::trf!(
                                "組み込み関数 `{}` は呼び出して使ってください",
                                "The built-in function `{}` must be called",
                                id.text
                            ),
                        );
                        Type::Error
                    }
                }
                Access::Dynamic => Type::Any,
                Access::Error => Type::Error,
            },
            ExprKind::This => {
                if let Some(l) = self.fx.this_local {
                    self.set_res(e.id, Res::Local(l));
                    if let Some(lam) = self.current_lambda() {
                        self.capture(l, &[lam], e.span);
                    }
                    return self.fx.locals[l].ty.clone();
                }
                match self.fx.class {
                    Some(c) if !self.fx.is_static => {
                        let args = self.prog.classes[c]
                            .type_params
                            .iter()
                            .map(|p| Type::Param(p.name.clone()))
                            .collect();
                        Type::Class(c, args)
                    }
                    _ => {
                        self.err(e.span, "E0383", ras_i18n::tr!("`this` はクラスのインスタンスメソッド、拡張メソッド、フォームのコードビハインドの中でのみ使えます", "`this` is only allowed in instance methods of classes, extension methods and a form's code-behind"));
                        Type::Error
                    }
                }
            }
            ExprKind::Super => {
                self.err(
                    e.span,
                    "E0140",
                    ras_i18n::tr!(
                        "`super` には対応していません（クラスの継承は未対応です）",
                        "`super` is not supported (class inheritance is not supported)"
                    ),
                );
                Type::Error
            }
            ExprKind::Paren(inner) | ExprKind::NonNull(inner) => self.expr(inner, expect),
            ExprKind::Array(items) if matches!(expect, Some(Type::Struct(s)) if self.prog.structs[*s].kind == StructKind::Tuple) =>
            {
                let Some(Type::Struct(s)) = expect else {
                    unreachable!()
                };
                let fields = self.prog.structs[*s].fields.clone();
                if items.len() != fields.len() {
                    self.err(
                        e.span,
                        "E0392",
                        ras_i18n::trf!(
                            "`{}` には {} 個の要素が必要です（{} 個あります）",
                            "`{}` needs {} elements ({} given)",
                            self.show(&Type::Struct(*s)),
                            fields.len(),
                            items.len()
                        ),
                    );
                }
                for (i, it) in items.iter().enumerate() {
                    let want = fields.get(i).map(|f| f.1.clone());
                    let t = self.value(it, want.as_ref());
                    if let Some(w) = &want {
                        self.coerce(it, &t, w);
                    }
                }
                Type::Struct(*s)
            }
            ExprKind::Array(items) => {
                let elem_expect = match expect {
                    Some(Type::Array(el)) if !matches!(**el, Type::Array(_)) => {
                        Some((**el).clone())
                    }
                    _ => None,
                };
                if let Some(Type::Array(el)) = expect {
                    if matches!(**el, Type::Array(_)) && !items.is_empty() {
                        self.err(e.span, "E0384", ras_i18n::tr!("2次元配列は配列リテラルでは作れません。`new Array<T>(行数, 列数)` を使ってください", "A 2-D array cannot be created with an array literal. Use `new Array<T>(rows, columns)`."));
                    }
                }
                let mut elem: Option<Type> = elem_expect.clone();
                for it in items {
                    let t = self.value(it, elem_expect.as_ref());
                    match &elem_expect {
                        Some(want) => self.coerce(it, &t, want),
                        None => {
                            elem = Some(match elem.take() {
                                None => t,
                                Some(prev) => self.unify_branches(it.span, &prev, &t),
                            });
                        }
                    }
                }
                match elem {
                    Some(Type::Null) | None => match expect {
                        Some(t @ Type::Array(_)) => t.clone(),
                        Some(t @ (Type::Any | Type::CellValue)) => Type::array(t.clone()),
                        _ => {
                            self.err(e.span, "E0385", ras_i18n::tr!("配列リテラルの要素の型を決められません。`let a: int[] = []` のように型注釈を付けてください", "Cannot determine the element type of the array literal. Add a type annotation, as in `let a: int[] = []`."));
                            Type::Error
                        }
                    },
                    Some(t) => Type::array(t),
                }
            }
            ExprKind::Object(props) => self.struct_literal(e, props, expect),
            ExprKind::Arrow(arrow) => self.arrow(e, arrow, expect),
            ExprKind::Unary { op, operand } => {
                let t = self.value(operand, None);
                if *op != UnaryOp::TypeOf {
                    let what = if *op == UnaryOp::Not {
                        ras_i18n::tr!("条件に使う", "using it as a condition")
                    } else {
                        ras_i18n::tr!("演算に使う", "using it in arithmetic")
                    };
                    self.warn_cell_value(operand, &t, what);
                }
                match op {
                    UnaryOp::Not => {
                        if !matches!(t, Type::Bool | Type::Any | Type::CellValue | Type::Error) {
                            // VBA's `Not` of a number is bitwise.
                            if t.is_integer() || matches!(t, Type::Enum(_)) {
                                let not = Span::new(e.span.start(), operand.span.start());
                                if self.source(not).trim() == "!" {
                                    self.repair(not, "E0303", "~");
                                }
                            }
                            self.err(
                                operand.span,
                                "E0303",
                                ras_i18n::trf!(
                                    "`!` は `boolean` にのみ使えます（`{}` です）",
                                    "`!` only applies to `boolean` (this is `{}`)",
                                    self.show(&t)
                                ),
                            );
                        }
                        Type::Bool
                    }
                    UnaryOp::Neg | UnaryOp::Plus => {
                        if !self.is_numeric(&t) {
                            self.err(
                                operand.span,
                                "E0387",
                                ras_i18n::trf!(
                                    "数値が必要です（`{}` です）",
                                    "Expected a number (this is `{}`)",
                                    self.show(&t)
                                ),
                            );
                            return Type::Error;
                        }
                        if let (UnaryOp::Neg, Some(v)) = (op, const_int(e)) {
                            // `-2147483648` is an int even though the digits alone are not.
                            if i32::try_from(v).is_ok()
                                && t == Type::Long
                                && !matches!(
                                    operand.peel().kind,
                                    ExprKind::Int {
                                        suffix: ast::NumSuffix::L,
                                        ..
                                    }
                                )
                            {
                                return Type::Int;
                            }
                        }
                        match t {
                            Type::Byte | Type::Short | Type::Enum(_) => Type::Int,
                            other => other,
                        }
                    }
                    UnaryOp::BitNot => {
                        if !(t.is_integer()
                            || matches!(
                                t,
                                Type::Any | Type::CellValue | Type::Error | Type::Enum(_)
                            ))
                        {
                            self.err(
                                operand.span,
                                "E0387",
                                ras_i18n::tr!(
                                    "`~` は整数にのみ使えます",
                                    "`~` only applies to integers"
                                ),
                            );
                            return Type::Error;
                        }
                        match t {
                            Type::Byte | Type::Short | Type::Enum(_) => Type::Int,
                            other => other,
                        }
                    }
                    UnaryOp::TypeOf => Type::Str,
                }
            }
            ExprKind::IncDec { operand, .. } => {
                let t = self.lvalue(operand, true);
                self.warn_cell_value(
                    operand,
                    &t,
                    ras_i18n::tr!("演算に使う", "using it in arithmetic"),
                );
                if !self.is_numeric(&t) {
                    self.err(
                        operand.span,
                        "E0387",
                        ras_i18n::trf!(
                            "`++` / `--` は数値にのみ使えます（`{}` です）",
                            "`++` / `--` only apply to numbers (this is `{}`)",
                            self.show(&t)
                        ),
                    );
                    return Type::Error;
                }
                t
            }
            ExprKind::Binary { op, lhs, rhs } => self.binary(e, *op, lhs, rhs),
            ExprKind::Assign { op, target, value } => {
                let tt = self.lvalue(target, op.is_some());
                match op {
                    None => {
                        let vt = self.value(value, Some(&tt));
                        // `ws.cells(1, 2) = v` sets the default member (`.Value`): VBA would
                        // need `Set` for an object, and the property cannot be `Set`.
                        let info = &self.prog.modules[self.module].info;
                        if vt.is_object()
                            && vt != Type::Null
                            && self.prog.default_member_target(info, target).is_some()
                        {
                            self.err(value.span, "E0325", ras_i18n::trf!("ここにオブジェクト（`{}`）は代入できません（セル範囲を返すプロパティへの代入は、その `value` への代入になります。値を代入してください）", "An object (`{}`) cannot be assigned here (assigning to a property that returns a cell range assigns to its `value`; assign a value)", self.show(&vt)));
                        } else {
                            self.coerce(value, &vt, &tt);
                        }
                    }
                    Some(op) => {
                        let vt = self.value(value, None);
                        let rt = self.binary_types(e.span, *op, &tt, &vt, target, value);
                        if !rt.is_error() && !self.assignable(&rt, &tt) {
                            self.err(
                                e.span,
                                "E0301",
                                ras_i18n::trf!(
                                    "`{}=` の結果（`{}`）を `{}` に代入できません",
                                    "The result of `{}=` (`{}`) is not assignable to `{}`",
                                    op.symbol(),
                                    self.show(&rt),
                                    self.show(&tt)
                                ),
                            );
                        }
                    }
                }
                tt
            }
            ExprKind::Ternary { cond, then, els } => {
                self.cond(cond);
                let (t, f) = self.guard_facts(cond, &Vec::new());
                let a = self.with_facts(t, &mut |n| assigns_in_expr(then, n), |ck| {
                    ck.value(then, expect)
                });
                let b = self.with_facts(f, &mut |n| assigns_in_expr(els, n), |ck| {
                    ck.value(els, expect.or(Some(&a)))
                });
                match expect {
                    Some(want)
                        if self.assignable(&a, want)
                            && self.assignable(&b, want)
                            && !want.is_any() =>
                    {
                        want.clone()
                    }
                    // Into an `any` (a Variant), each branch is stored as it is (the VBA build
                    // does so): neither is converted to the other's type.
                    Some(want) if want.is_any() && a != b && !a.is_error() && !b.is_error() => {
                        want.clone()
                    }
                    _ => self.unify_branches(e.span, &a, &b),
                }
            }
            ExprKind::Call {
                callee,
                type_args,
                args,
            } => self.call(e, callee, type_args, args, expect),
            ExprKind::New { ty, args } => self.new_expr(e, ty, args),
            ExprKind::NamedArg { value, .. } => {
                self.err(e.span, "E0411", ras_i18n::tr!("名前付き引数は、宣言された関数・メソッド・コンストラクタの呼び出しにだけ書けます", "Named arguments are only allowed in calls of declared functions, methods and constructors"));
                self.expr(value, None);
                Type::Error
            }
            ExprKind::Member {
                object,
                name,
                optional,
            } => {
                if *optional {
                    self.err(e.span, "E0388", ras_i18n::tr!("オプショナルチェーン（`?.`）には対応していません。`!= null` で判定してください", "Optional chaining (`?.`) is not supported. Test with `!= null`."));
                }
                let ot = self.expr(object, None);
                match self.member_access(e, object, &ot, name) {
                    Access::Value(t) => {
                        self.check_readable(e, &name.text);
                        t
                    }
                    Access::Func { f, .. } if self.prog.fns[f].accessor_kind().is_some() => {
                        self.err(
                            name.span,
                            "E0382",
                            ras_i18n::trf!(
                                "プロパティ `{}` には引数が必要です（`{}(...)` と書きます）",
                                "The property `{}` takes arguments (write `{}(...)`)",
                                name.text,
                                name.text
                            ),
                        );
                        Type::Error
                    }
                    Access::Func { f, env, recv } => {
                        let def = &self.prog.fns[f];
                        let host = matches!(def.kind, FnKind::Host { .. });
                        let union_ok = self.fx.union_calls.get(&e.id).is_none_or(|o| {
                            o.iter()
                                .all(|(g, _)| self.prog.fns[*g].required_params() == 0)
                        });
                        if host
                            && def.required_params() == 0
                            && def.ret_ty() != Type::Void
                            && recv != Recv::Extension
                            && union_ok
                        {
                            let ret = def.ret_ty().subst(&env);
                            self.union_call_ret(e.id, ret)
                        } else {
                            self.err(
                                name.span,
                                "E0382",
                                ras_i18n::trf!(
                                    "メソッド `{}` は呼び出して使ってください（`()` が必要です）",
                                    "The method `{}` must be called (it needs `()`)",
                                    name.text
                                ),
                            );
                            Type::Error
                        }
                    }
                    Access::Intrinsic(i) => {
                        if i.is_property() {
                            self.intrinsic_call(e, i, Some(object), Some(&ot), &[], expect)
                        } else {
                            self.err(
                                name.span,
                                "E0382",
                                ras_i18n::trf!(
                                    "メソッド `{}` は呼び出して使ってください（`()` が必要です）",
                                    "The method `{}` must be called (it needs `()`)",
                                    name.text
                                ),
                            );
                            Type::Error
                        }
                    }
                    Access::Dynamic => Type::Any,
                    Access::Error => Type::Error,
                }
            }
            ExprKind::Index { object, index } => {
                let ot = self.value(object, None);
                if matches!(index.kind, ExprKind::Range { .. } | ExprKind::FromEnd(_)) {
                    return self.range_index(&ot, index);
                }
                if let ExprKind::Subscripts(subs) = &index.kind {
                    return self.subscripts_index(e, &ot, index, subs);
                }
                match &ot {
                    Type::Array(el) => {
                        let it = self.value(index, Some(&Type::Int));
                        self.warn_cell_value(
                            index,
                            &it,
                            ras_i18n::tr!("添字に使う", "using it as an index"),
                        );
                        if !(it.is_integer()
                            || matches!(
                                it,
                                Type::Any | Type::CellValue | Type::Error | Type::Enum(_)
                            ))
                        {
                            self.err(
                                index.span,
                                "E0389",
                                ras_i18n::trf!(
                                    "配列の添字は整数である必要があります（`{}` です）",
                                    "An array index must be an integer (this is `{}`)",
                                    self.show(&it)
                                ),
                            );
                        }
                        // `a[r]` of a 2-D array is a copy of the row (`T[]`).
                        (**el).clone()
                    }
                    Type::Str => {
                        let it = self.value(index, Some(&Type::Int));
                        self.warn_cell_value(
                            index,
                            &it,
                            ras_i18n::tr!("添字に使う", "using it as an index"),
                        );
                        if !(it.is_integer()
                            || matches!(it, Type::Any | Type::CellValue | Type::Error))
                        {
                            self.err(
                                index.span,
                                "E0389",
                                ras_i18n::tr!(
                                    "文字列の添字は整数である必要があります",
                                    "A string index must be an integer"
                                ),
                            );
                        }
                        Type::Str
                    }
                    Type::Map(k, v) => {
                        let it = self.value(index, Some(k));
                        self.coerce(index, &it, k);
                        (**v).clone()
                    }
                    Type::Struct(s) if self.prog.structs[*s].kind == StructKind::Tuple => {
                        self.value(index, Some(&Type::Int));
                        let fields = &self.prog.structs[*s].fields;
                        match &index.peel().kind {
                            ExprKind::Int { value, .. }
                                if (*value as usize) < fields.len() && *value >= 0 =>
                            {
                                fields[*value as usize].1.clone()
                            }
                            ExprKind::Int { .. } => {
                                let (n, shown) = (fields.len(), self.show(&ot));
                                self.err(
                                    index.span,
                                    "E0389",
                                    ras_i18n::trf!(
                                        "`{shown}` の要素は {n} 個です",
                                        "`{shown}` has {n} elements"
                                    ),
                                );
                                Type::Error
                            }
                            _ => {
                                self.err(
                                    index.span,
                                    "E0389",
                                    ras_i18n::tr!(
                                        "タプルの添字は整数リテラル（`t[0]`）で書いてください",
                                        "Index a tuple with an integer literal (`t[0]`)"
                                    ),
                                );
                                Type::Error
                            }
                        }
                    }
                    Type::Class(c, args) if self.prog.classes[*c].call_sig.is_some() => {
                        let sig = self.prog.classes[*c].call_sig.unwrap();
                        let env = self.prog.class_env(*c, args);
                        self.value(index, None);
                        self.info().calls.insert(
                            e.id,
                            CallInfo {
                                target: CallTarget::DefaultMember(sig),
                                type_args: Vec::new(),
                            },
                        );
                        self.prog.fns[sig].ret_ty().subst(&env)
                    }
                    Type::Any | Type::Object => {
                        let it = self.value(index, None);
                        self.warn_cell_value(
                            index,
                            &it,
                            ras_i18n::tr!("添字に使う", "using it as an index"),
                        );
                        Type::Any
                    }
                    // The elements of a cell value (a 2-D array) may be error values.
                    Type::CellValue => {
                        let it = self.value(index, None);
                        self.warn_cell_value(
                            index,
                            &it,
                            ras_i18n::tr!("添字に使う", "using it as an index"),
                        );
                        Type::CellValue
                    }
                    Type::Error => {
                        self.value(index, None);
                        Type::Error
                    }
                    other => {
                        let shown = self.show(other);
                        self.value(index, None);
                        self.err(
                            e.span,
                            "E0389",
                            ras_i18n::trf!(
                                "`{shown}` は添字で参照できません",
                                "`{shown}` cannot be indexed"
                            ),
                        );
                        Type::Error
                    }
                }
            }
            ExprKind::As { expr, ty } => {
                let tps = self.fx.type_params.clone();
                let target = resolve_type(self.prog, self.module, &tps, ty);
                let from = self.value(expr, Some(&target));
                // `v as any` says the value is wanted as it is; any other type converts it.
                if !target.is_any() {
                    self.warn_cell_value(
                        expr,
                        &from,
                        ras_i18n::tr!("型を変換する", "converting it"),
                    );
                }
                if !self.castable(&from, &target) {
                    self.err(
                        e.span,
                        "E0390",
                        ras_i18n::trf!(
                            "`{}` を `{}` に変換できません",
                            "Cannot convert `{}` to `{}`",
                            self.show(&from),
                            self.show(&target)
                        ),
                    );
                }
                target
            }
            ExprKind::InstanceOf { expr, ty } => {
                let from = self.value(expr, None);
                let tps = self.fx.type_params.clone();
                let target = resolve_type(self.prog, self.module, &tps, ty);
                self.info().instanceof_types.insert(e.id, target.clone());
                if !(from.is_object()
                    || from.is_mixed_union()
                    || matches!(from, Type::Any | Type::CellValue | Type::Error))
                {
                    self.err(
                        expr.span,
                        "E0391",
                        ras_i18n::tr!(
                            "`instanceof` の左辺はオブジェクトである必要があります",
                            "The left side of `instanceof` must be an object"
                        ),
                    );
                }
                if !matches!(target, Type::Class(..) | Type::Error) {
                    self.err(
                        ty.span(),
                        "E0391",
                        ras_i18n::tr!(
                            "`instanceof` の右辺はクラスかインターフェイスである必要があります",
                            "The right side of `instanceof` must be a class or an interface"
                        ),
                    );
                }
                Type::Bool
            }
        }
    }

    /// `{ a: 1, b: "x" }`: a value of the expected struct type, or of the anonymous
    /// struct with these fields when nothing more specific is expected.
    pub(super) fn struct_literal(
        &mut self,
        e: &Expr,
        props: &[ast::ObjectProp],
        expect: Option<&Type>,
    ) -> Type {
        let mut ok = true;
        for (i, p) in props.iter().enumerate() {
            if props[..i]
                .iter()
                .any(|q| q.key.text.eq_ignore_ascii_case(&p.key.text))
            {
                self.err(
                    p.key.span,
                    "E0392",
                    ras_i18n::trf!(
                        "フィールド `{}` が重複しています",
                        "Duplicate field `{}`",
                        p.key.text
                    ),
                );
                ok = false;
            }
        }
        if props.is_empty() {
            self.err(
                e.span,
                "E0392",
                ras_i18n::tr!(
                    "空のオブジェクトリテラルは使えません",
                    "Empty object literals are not allowed"
                ),
            );
            return Type::Error;
        }
        let target = match expect {
            Some(Type::Struct(s)) if self.prog.structs[*s].kind != StructKind::Tuple => Some(*s),
            _ => None,
        };
        match target {
            Some(s) => {
                let def = self.prog.structs[s].clone();
                for p in props {
                    match def.fields.iter().find(|f| f.0 == p.key.text) {
                        Some((_, fty)) => {
                            let t = self.value(&p.value, Some(fty));
                            self.coerce(&p.value, &t, fty);
                        }
                        None => {
                            self.value(&p.value, None);
                            self.err(
                                p.key.span,
                                "E0202",
                                ras_i18n::trf!(
                                    "`{}` にフィールド `{}` はありません",
                                    "`{}` has no field `{}`",
                                    self.show(&Type::Struct(s)),
                                    p.key.text
                                ),
                            );
                        }
                    }
                }
                let missing: Vec<String> = def
                    .fields
                    .iter()
                    .zip(&def.optional)
                    .filter(|(f, opt)| !**opt && !props.iter().any(|p| p.key.text == f.0))
                    .map(|(f, _)| format!("`{}`", f.0))
                    .collect();
                if !missing.is_empty() {
                    self.err(e.span, "E0392", ras_i18n::trf!("フィールド {} がありません（省略できるのは `name?: T` と宣言したフィールドだけです）", "Missing fields {} (only fields declared as `name?: T` can be omitted)", missing.join(ras_i18n::tr!("、", ", "))));
                }
                Type::Struct(s)
            }
            None => {
                let mut fields = Vec::new();
                for p in props {
                    let t = self.value(&p.value, None);
                    match &t {
                        Type::Null => {
                            self.err(p.value.span, "E0392", ras_i18n::tr!("`null` のフィールドの型を決められません。`struct` を宣言して型注釈を付けてください", "Cannot determine the type of a `null` field. Declare a `struct` and add a type annotation."));
                            ok = false;
                        }
                        Type::Error => ok = false,
                        t if t.contains_param() => {
                            self.err(p.value.span, "E0392", ras_i18n::tr!("型パラメータを含む値は無名のオブジェクトにできません。`struct` を宣言してください", "A value containing type parameters cannot be an anonymous object. Declare a `struct`."));
                            ok = false;
                        }
                        _ => {}
                    }
                    fields.push((p.key.text.clone(), t, false));
                }
                if !ok {
                    return Type::Error;
                }
                Type::Struct(
                    self.prog
                        .intern_struct(self.module, StructKind::Object, fields),
                )
            }
        }
    }

    pub(super) fn stringifiable(&self, t: &Type) -> bool {
        if let Some(ms) = t.union_members() {
            return ms.iter().all(|m| self.stringifiable(m));
        }
        t.is_numeric()
            || matches!(
                t,
                Type::Str
                    | Type::Bool
                    | Type::Date
                    | Type::Any
                    | Type::CellValue
                    | Type::Error
                    | Type::Param(_)
            )
    }

    pub(super) fn castable(&self, from: &Type, to: &Type) -> bool {
        use Type::*;
        if self.assignable(from, to) || self.assignable(to, from) {
            return true;
        }
        if let Some(fs) = from.union_members() {
            return fs.iter().any(|f| self.castable(f, to));
        }
        if let Some(ts) = to.union_members() {
            return ts.iter().any(|t| self.castable(from, t));
        }
        match (from, to) {
            (a, b) if a.is_numeric() && b.is_numeric() => true,
            (Bool, b) if b.is_numeric() => true,
            (Date, Double) | (Double, Date) | (Date, Float) | (Float, Date) => true,
            (Class(..), Class(..)) => true,
            (Param(_), _) | (_, Param(_)) => true,
            _ => false,
        }
    }

    pub(super) fn capture(&mut self, local: LocalId, lambdas: &[ExprId], span: Span) {
        self.fx.locals[local].captured = true;
        self.fx.captures.push((local, span));
        for lam in lambdas {
            let list = self.info().lambda_captures.entry(*lam).or_default();
            if !list.contains(&local) {
                list.push(local);
            }
        }
    }
}
