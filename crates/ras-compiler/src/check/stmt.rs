//! Statements, and the facts (narrowed types) they establish.

use super::*;

impl Checker<'_> {
    pub(super) fn block(&mut self, b: &ast::Block) {
        self.push_scope();
        self.stmts(&b.stmts);
        self.pop_scope();
    }

    /// A statement list. After `if (!(x instanceof T)) return;` the rest of the list sees `x` as `T`.
    pub(super) fn stmts(&mut self, stmts: &[Stmt]) {
        let mark = self.fx.narrowed.len();
        for (i, s) in stmts.iter().enumerate() {
            self.stmt(s);
            if let StmtKind::If { cond, then, els } = &s.kind {
                let then_exits = stmt_exits(then);
                let else_exits = els.as_ref().is_some_and(|e| stmt_exits(e));
                if then_exits != else_exits {
                    let (t, f) = self.guard_facts(cond, &Vec::new());
                    let facts = if then_exits { f } else { t };
                    let rest = &stmts[i + 1..];
                    let facts = self.stable_facts(facts, &mut |name| {
                        rest.iter().any(|r| assigns_in_stmt(r, name))
                    });
                    self.fx.narrowed.extend(facts);
                }
            }
        }
        self.fx.narrowed.truncate(mark);
    }

    /// Runs `f` with `facts` in effect (those whose local `region` does not assign).
    pub(super) fn with_facts<R>(
        &mut self,
        facts: Facts,
        assigned: &mut dyn FnMut(&str) -> bool,
        f: impl FnOnce(&mut Self) -> R,
    ) -> R {
        let facts = self.stable_facts(facts, assigned);
        let mark = self.fx.narrowed.len();
        self.fx.narrowed.extend(facts);
        let r = f(self);
        self.fx.narrowed.truncate(mark);
        r
    }

    /// Drops the facts about locals that are assigned in the region they would apply to.
    pub(super) fn stable_facts(
        &self,
        facts: Facts,
        assigned: &mut dyn FnMut(&str) -> bool,
    ) -> Facts {
        facts
            .into_iter()
            .filter(|(l, _)| !assigned(&self.fx.locals[*l].name))
            .collect()
    }

    // ------------------------------------------------------------------ narrowing (spec §2.6.4)

    /// The current type of a local: its declared type unless narrowed here.
    pub(super) fn local_ty(&self, l: LocalId) -> Type {
        self.fx
            .narrowed
            .iter()
            .rev()
            .find(|(x, _)| *x == l)
            .map(|(_, t)| t.clone())
            .unwrap_or_else(|| self.fx.locals[l].ty.clone())
    }

    pub(super) fn fact_ty(&self, env: &Facts, l: LocalId) -> Type {
        env.iter()
            .rev()
            .find(|(x, _)| *x == l)
            .map(|(_, t)| t.clone())
            .unwrap_or_else(|| self.local_ty(l))
    }

    /// A local variable or parameter that a type guard can narrow.
    pub(super) fn guarded_local(&self, e: &Expr) -> Option<LocalId> {
        let inner = e.peel();
        if !matches!(inner.kind, ExprKind::Name(_)) {
            return None;
        }
        match self.prog.modules[self.module].info.res.get(&inner.id) {
            Some(Res::Local(l))
                if self
                    .fx
                    .locals
                    .get(*l)
                    .is_some_and(|d| d.kind != LocalKind::This) =>
            {
                Some(*l)
            }
            _ => None,
        }
    }

    /// What `cond` being true / false tells about the types of locals (`env`: facts already known).
    pub(super) fn guard_facts(&self, cond: &Expr, env: &Facts) -> (Facts, Facts) {
        let none = || (Vec::new(), Vec::new());
        match &cond.kind {
            ExprKind::Paren(inner) => self.guard_facts(inner, env),
            ExprKind::Unary {
                op: UnaryOp::Not,
                operand,
            } => {
                let (t, f) = self.guard_facts(operand, env);
                (f, t)
            }
            ExprKind::Binary {
                op: BinaryOp::And,
                lhs,
                rhs,
            } => {
                let (ta, _) = self.guard_facts(lhs, env);
                let env2: Facts = env.iter().cloned().chain(ta.iter().cloned()).collect();
                let (tb, _) = self.guard_facts(rhs, &env2);
                (ta.into_iter().chain(tb).collect(), Vec::new())
            }
            ExprKind::Binary {
                op: BinaryOp::Or,
                lhs,
                rhs,
            } => {
                let (ta, fa) = self.guard_facts(lhs, env);
                let env2: Facts = env.iter().cloned().chain(fa.iter().cloned()).collect();
                let (tb, fb) = self.guard_facts(rhs, &env2);
                // True when `lhs` is true, or when `lhs` is false and `rhs` is true.
                let mut locals: Vec<LocalId> = Vec::new();
                for (l, _) in ta.iter().chain(tb.iter()) {
                    if !locals.contains(l) {
                        locals.push(*l);
                    }
                }
                let t = locals
                    .into_iter()
                    .map(|l| {
                        let a = ta
                            .iter()
                            .rev()
                            .find(|(x, _)| *x == l)
                            .map(|(_, t)| t.clone())
                            .unwrap_or_else(|| self.fact_ty(env, l));
                        let b = tb
                            .iter()
                            .rev()
                            .find(|(x, _)| *x == l)
                            .map(|(_, t)| t.clone())
                            .unwrap_or_else(|| self.fact_ty(&env2, l));
                        (l, Type::union([a, b]))
                    })
                    .collect();
                (t, fa.into_iter().chain(fb).collect())
            }
            ExprKind::InstanceOf { expr, .. } => {
                let (Some(l), Some(target)) = (
                    self.guarded_local(expr),
                    self.prog.modules[self.module]
                        .info
                        .instanceof_types
                        .get(&cond.id),
                ) else {
                    return none();
                };
                if !matches!(target, Type::Class(..)) {
                    return none();
                }
                let cur = self.fact_ty(env, l);
                let t = vec![(l, self.narrow_to(&cur, target))];
                let f = self
                    .narrow_away(&cur, |m| self.is_subtype(m, target))
                    .map(|ty| vec![(l, ty)])
                    .unwrap_or_default();
                (t, f)
            }
            ExprKind::Binary {
                op: op @ (BinaryOp::Eq | BinaryOp::Ne),
                lhs,
                rhs,
            } => {
                let guard = |a: &Expr, b: &Expr| match (&a.peel().kind, &b.peel().kind) {
                    (
                        ExprKind::Unary {
                            op: UnaryOp::TypeOf,
                            operand,
                        },
                        ExprKind::Str(name),
                    ) => self.guarded_local(operand).map(|l| (l, name.clone())),
                    _ => None,
                };
                let Some((l, name)) = guard(lhs, rhs).or_else(|| guard(rhs, lhs)) else {
                    return none();
                };
                let cur = self.fact_ty(env, l);
                let t = self
                    .narrow_typeof(&cur, &name)
                    .map(|ty| vec![(l, ty)])
                    .unwrap_or_default();
                let f = if cur == Type::CellValue {
                    // `typeof v != "Error"`: not an error value (spec §2.6.6).
                    if name.eq_ignore_ascii_case("Error") {
                        vec![(l, Type::Any)]
                    } else {
                        Vec::new()
                    }
                } else {
                    self.narrow_away(&cur, |m| {
                        self.type_name_of(m)
                            .is_some_and(|n| n.eq_ignore_ascii_case(&name))
                    })
                    .map(|ty| vec![(l, ty)])
                    .unwrap_or_default()
                };
                if *op == BinaryOp::Eq {
                    (t, f)
                } else {
                    (f, t)
                }
            }
            // `isError(v)` (spec §2.6.6): `v` is an error value only when it is true;
            // `isNumeric(v)`, `isEmpty(v)` ... are false for error values.
            ExprKind::Call { args, .. } => {
                let Some(l) = args
                    .first()
                    .and_then(|a| self.guarded_local(named_value(a)))
                else {
                    return none();
                };
                if self.fact_ty(env, l) != Type::CellValue {
                    return none();
                }
                let calls = &self.prog.modules[self.module].info.calls;
                let f = match calls.get(&cond.id).map(|c| &c.target) {
                    Some(
                        CallTarget::Fn(f)
                        | CallTarget::Host(f)
                        | CallTarget::Method(f)
                        | CallTarget::DefaultMember(f),
                    ) => *f,
                    _ => return none(),
                };
                // Only the bundled `IsError` (VBA's, `WorksheetFunction`'s), not one of the user's.
                if self.prog.modules[self.prog.fns[f].module].kind == ModuleKind::User {
                    return none();
                }
                let name = self.prog.fns[f].vba_name();
                if name.eq_ignore_ascii_case("IsError") {
                    (Vec::new(), vec![(l, Type::Any)])
                } else if [
                    "IsNumeric",
                    "IsDate",
                    "IsEmpty",
                    "IsNull",
                    "IsObject",
                    "IsArray",
                ]
                .iter()
                .any(|n| n.eq_ignore_ascii_case(name))
                {
                    (vec![(l, Type::Any)], Vec::new())
                } else {
                    none()
                }
            }
            _ => none(),
        }
    }

    pub(super) fn scoped_stmt(&mut self, s: &Stmt) {
        match &s.kind {
            StmtKind::Block(b) => self.block(b),
            _ => {
                self.push_scope();
                self.stmt(s);
                self.pop_scope();
            }
        }
    }

    pub(super) fn cond(&mut self, e: &Expr) {
        let t = self.value(e, Some(&Type::Bool));
        self.cond_type = t.clone();
        self.warn_cell_value(
            e,
            &t,
            ras_i18n::tr!("条件に使う", "using it as a condition"),
        );
        if !matches!(t, Type::Bool | Type::Any | Type::CellValue | Type::Error) {
            // VBA: a number is true unless it is 0; a Range stands for its value.
            if self.is_numeric(&t) || matches!(t, Type::Enum(_)) {
                self.repair(e.span, "E0303", format!("{} != 0", self.source_operand(e)));
            } else if let Some(member) = self.default_value_member(&t) {
                self.repair(
                    e.span,
                    "E0303",
                    format!("{}.{member}", self.source_operand(e)),
                );
            }
            let hint = self.default_value_hint(e, &t);
            if hint.is_empty() {
                self.err(e.span, "E0303", ras_i18n::trf!("条件式は `boolean` である必要があります（`{}` です）。比較演算子で明示してください", "A condition must be `boolean` (this is `{}`). Use a comparison operator.", self.show(&t)));
            } else {
                self.err(
                    e.span,
                    "E0303",
                    ras_i18n::trf!(
                        "条件式は `boolean` である必要があります（`{}` です）{}",
                        "A condition must be `boolean` (this is `{}`){}",
                        self.show(&t),
                        hint
                    ),
                );
            }
        }
    }

    pub(super) fn loop_decorators(&mut self, decorators: &[ast::Decorator]) {
        for d in decorators {
            if !matches!(
                d.name.text.as_str(),
                "bulk" | "nobulk" | "doevents" | "nodoevents"
            ) {
                self.warn(
                    d.span,
                    "W0110",
                    ras_i18n::trf!(
                        "不明なループデコレータ `@{}` は無視されます",
                        "Unknown loop decorator `@{}` is ignored",
                        d.name.text
                    ),
                );
            }
        }
    }

    pub(super) fn stmt(&mut self, s: &Stmt) {
        self.fx.cost += 1;
        match &s.kind {
            StmtKind::Empty | StmtKind::Error | StmtKind::Debugger => {}
            StmtKind::Var(v) => self.var_stmt(v),
            StmtKind::Expr(e) => {
                let t = self.expr(e, None);
                let effectful = matches!(
                    e.peel().kind,
                    ExprKind::Call { .. }
                        | ExprKind::Assign { .. }
                        | ExprKind::IncDec { .. }
                        | ExprKind::New { .. }
                        | ExprKind::Error
                );
                if !effectful && !t.is_error() {
                    self.warn(
                        e.span,
                        "W0311",
                        ras_i18n::tr!(
                            "この式の値は使われていません",
                            "The value of this expression is unused"
                        ),
                    );
                }
            }
            StmtKind::Block(b) => self.block(b),
            StmtKind::If { cond, then, els } => {
                self.cond(cond);
                let (t, f) = self.guard_facts(cond, &Vec::new());
                self.with_facts(t, &mut |n| assigns_in_stmt(then, n), |ck| {
                    ck.scoped_stmt(then)
                });
                if let Some(e) = els {
                    self.with_facts(f, &mut |n| assigns_in_stmt(e, n), |ck| ck.scoped_stmt(e));
                }
            }
            StmtKind::For {
                decorators,
                init,
                cond,
                update,
                body,
            } => {
                self.loop_decorators(decorators);
                self.fx.has_loops = true;
                self.push_scope();
                for i in init {
                    self.stmt(i);
                }
                if let Some(c) = cond {
                    self.cond(c);
                }
                for u in update {
                    self.expr(u, None);
                }
                let facts = cond
                    .as_ref()
                    .map(|c| self.guard_facts(c, &Vec::new()).0)
                    .unwrap_or_default();
                self.fx.loops.push(None);
                self.with_facts(
                    facts,
                    &mut |n| {
                        assigns_in_stmt(body, n) || update.iter().any(|u| assigns_in_expr(u, n))
                    },
                    |ck| ck.scoped_stmt(body),
                );
                self.fx.loops.pop();
                self.pop_scope();
            }
            StmtKind::ForOf {
                decorators,
                kind,
                name,
                ty,
                iter,
                body,
            } => {
                self.loop_decorators(decorators);
                self.fx.has_loops = true;
                let it = match &iter.kind {
                    ExprKind::Range { .. } => Type::Error,
                    _ => self.value(iter, None),
                };
                let elem = match &it {
                    _ if matches!(iter.kind, ExprKind::Range { .. }) => self.range_iter(iter),
                    Type::Array(e) => (**e).clone(),
                    Type::Any | Type::Object => Type::Any,
                    // The elements of a cell value (a 2-D array) may be error values.
                    Type::CellValue => Type::CellValue,
                    Type::Class(c, args) if self.prog.classes[*c].kind == ClassKind::Host => {
                        match self.prog.classes[*c].call_sig {
                            Some(sig) => {
                                let env = self.prog.class_env(*c, args);
                                self.prog.fns[sig].ret_ty().subst(&env)
                            }
                            None => Type::Any,
                        }
                    }
                    Type::Error => Type::Error,
                    other => {
                        let shown = self.show(other);
                        let hint = if matches!(other, Type::Map(..)) {
                            ras_i18n::tr!(
                                "（`map.keys()` を列挙してください）",
                                " (iterate over `map.keys()`)"
                            )
                        } else {
                            ""
                        };
                        self.err(
                            iter.span,
                            "E0304",
                            ras_i18n::trf!(
                                "`{shown}` は `for...of` で列挙できません{hint}",
                                "`{shown}` cannot be iterated with `for...of`{hint}"
                            ),
                        );
                        Type::Error
                    }
                };
                let var_ty = match ty {
                    Some(t) => {
                        let tps = self.fx.type_params.clone();
                        let declared = resolve_type(self.prog, self.module, &tps, t);
                        if !self.assignable(&elem, &declared)
                            && !self.implicit_narrowing(t.span(), &elem, &declared)
                        {
                            self.err(
                                t.span(),
                                "E0301",
                                ras_i18n::trf!(
                                    "要素の型 `{}` を `{}` に代入できません",
                                    "The element type `{}` is not assignable to `{}`",
                                    self.show(&elem),
                                    self.show(&declared)
                                ),
                            );
                        }
                        declared
                    }
                    None => elem,
                };
                self.push_scope();
                let _ = kind;
                self.declare_local(name, var_ty, LocalKind::Iter);
                self.fx.loops.push(None);
                self.scoped_stmt(body);
                self.fx.loops.pop();
                self.pop_scope();
            }
            StmtKind::While {
                decorators,
                cond,
                body,
            } => {
                self.loop_decorators(decorators);
                self.fx.has_loops = true;
                self.cond(cond);
                let (t, _) = self.guard_facts(cond, &Vec::new());
                self.fx.loops.push(None);
                self.with_facts(t, &mut |n| assigns_in_stmt(body, n), |ck| {
                    ck.scoped_stmt(body)
                });
                self.fx.loops.pop();
            }
            StmtKind::DoWhile {
                decorators,
                body,
                cond,
            } => {
                self.loop_decorators(decorators);
                self.fx.has_loops = true;
                self.fx.loops.push(None);
                self.scoped_stmt(body);
                self.fx.loops.pop();
                self.cond(cond);
            }
            StmtKind::Switch { disc, cases } => {
                let dt = self.value(disc, None);
                self.warn_cell_value(
                    disc,
                    &dt,
                    ras_i18n::tr!("`switch` で比べる", "comparing it in `switch`"),
                );
                self.fx.switch_depth += 1;
                let mut seen_default = false;
                for c in cases {
                    match &c.test {
                        Some(t) => {
                            let tt = self.value(t, Some(&dt));
                            if !self.comparable(&dt, &tt, true) {
                                self.err(t.span, "E0305", ras_i18n::trf!("`case` の値（`{}`）を `switch` の値（`{}`）と比較できません", "The `case` value (`{}`) cannot be compared with the `switch` value (`{}`)", self.show(&tt), self.show(&dt)));
                            }
                        }
                        None => {
                            if seen_default {
                                self.err(
                                    c.span,
                                    "E0306",
                                    ras_i18n::tr!(
                                        "`default` は 1 つだけ書けます",
                                        "Only one `default` is allowed"
                                    ),
                                );
                            }
                            seen_default = true;
                        }
                    }
                    self.push_scope();
                    self.stmts(&c.body);
                    self.pop_scope();
                }
                self.fx.switch_depth -= 1;
            }
            StmtKind::Try(t) => {
                self.block(&t.block);
                if let Some(c) = &t.catch {
                    if c.contains_resume() {
                        // spec §5.2 / §6 rule 4: `catch { resume; }` must contain nothing else.
                        if !c.is_resume_block() {
                            self.err(
                                c.span,
                                "E0350",
                                ras_i18n::tr!("`resume;` を書いた `catch` ブロックには他の文を書けません", "A `catch` block with `resume;` cannot contain other statements"),
                            );
                        }
                        if c.param.is_some() {
                            self.err(
                                c.span,
                                "E0350",
                                ras_i18n::tr!(
                                    "`catch { resume; }` ではエラー変数を受け取れません",
                                    "`catch { resume; }` cannot take an error variable"
                                ),
                            );
                        }
                        if t.finally.is_some() {
                            self.err(
                                c.span,
                                "E0350",
                                ras_i18n::tr!(
                                    "`catch { resume; }` に `finally` は付けられません",
                                    "`catch { resume; }` cannot have `finally`"
                                ),
                            );
                        }
                        self.fx.blockers.push("resume");
                    } else {
                        self.push_scope();
                        if let Some(p) = &c.param {
                            let ty = self.error_type();
                            self.declare_local(p, ty, LocalKind::Catch);
                        }
                        self.stmts(&c.body.stmts);
                        self.pop_scope();
                    }
                }
                if let Some(f) = &t.finally {
                    self.block(f);
                }
            }
            StmtKind::Throw(e) => {
                let t = self.value(e, None);
                let err_ty = self.error_type();
                if !(t == err_ty
                    || matches!(t, Type::Str | Type::Any | Type::CellValue | Type::Error))
                {
                    self.err(e.span, "E0351", ras_i18n::tr!("`throw` できるのは `new Error(\"...\")`・`catch` で受け取ったエラー・文字列のいずれかです", "`throw` takes `new Error(\"...\")`, an error caught by `catch`, or a string"));
                }
            }
            StmtKind::Return(value) => {
                if self.fx.in_field_init {
                    return;
                }
                if let Some(lr) = self.fx.lambda_rets.last() {
                    let expected = lr.expected.clone();
                    let t = match value {
                        Some(v) => self.value(v, expected.as_ref()),
                        None => Type::Void,
                    };
                    match (&expected, value) {
                        (Some(exp), Some(v)) if *exp != Type::Void => self.coerce(v, &t, exp),
                        _ => {}
                    }
                    if expected.is_none() {
                        let prev = self.fx.lambda_rets.last().unwrap().inferred.clone();
                        let merged = match prev {
                            Some(p) => self.unify_branches(s.span, &p, &t),
                            None => t,
                        };
                        self.fx.lambda_rets.last_mut().unwrap().inferred = Some(merged);
                    }
                    return;
                }
                let declared = self.fx.ret.clone();
                match (declared, value) {
                    (Some(Type::Void), Some(v)) => {
                        let t = self.expr(v, None);
                        if t != Type::Void && !t.is_error() {
                            self.err(
                                v.span,
                                "E0307",
                                ras_i18n::tr!("戻り値のない関数（`void`）から値は返せません", "A function without a return value (`void`) cannot return a value"),
                            );
                        }
                    }
                    (Some(d), Some(v)) => {
                        let t = self.value(v, Some(&d));
                        self.coerce(v, &t, &d);
                    }
                    (Some(d), None) => {
                        if d != Type::Void && !d.is_error() {
                            self.err(
                                s.span,
                                "E0307",
                                ras_i18n::trf!(
                                    "`{}` 型の値を返す必要があります",
                                    "A value of type `{}` must be returned",
                                    self.show(&d)
                                ),
                            );
                        }
                    }
                    (None, Some(v)) => {
                        let t = self.value(v, None);
                        let merged = match self.fx.inferred.clone() {
                            Some(p) => self.unify_branches(v.span, &p, &t),
                            None => {
                                if t == Type::Null {
                                    self.err(
                                        v.span,
                                        "E0308",
                                        ras_i18n::tr!("`null` を返す関数には戻り値の型注釈が必要です", "A function that returns `null` needs a return type annotation"),
                                    );
                                    Type::Error
                                } else {
                                    t
                                }
                            }
                        };
                        self.fx.inferred = Some(merged);
                    }
                    (None, None) => {
                        if self.fx.inferred.is_none() {
                            self.fx.inferred = Some(Type::Void);
                        }
                    }
                }
            }
            StmtKind::Break(label) => {
                if self.current_lambda().is_some() {
                    self.err(
                        s.span,
                        "E0309",
                        ras_i18n::tr!(
                            "アロー関数の中から外側のループを `break` できません",
                            "Cannot `break` out of an enclosing loop from inside an arrow function"
                        ),
                    );
                } else if let Some(l) = label {
                    if !self
                        .fx
                        .loops
                        .iter()
                        .any(|x| x.as_deref() == Some(l.text.as_str()))
                    {
                        self.err(
                            l.span,
                            "E0309",
                            ras_i18n::trf!(
                                "ラベル `{}` の付いたループがありません",
                                "No loop has the label `{}`",
                                l.text
                            ),
                        );
                    }
                } else if self.fx.loops.is_empty() && self.fx.switch_depth == 0 {
                    self.err(
                        s.span,
                        "E0309",
                        ras_i18n::tr!(
                            "`break` はループか `switch` の中でのみ使えます",
                            "`break` is only allowed inside a loop or `switch`"
                        ),
                    );
                }
            }
            StmtKind::Continue(label) => {
                if self.current_lambda().is_some() {
                    self.err(
                        s.span,
                        "E0309",
                        ras_i18n::tr!(
                            "アロー関数の中から外側のループを `continue` できません",
                            "Cannot `continue` an enclosing loop from inside an arrow function"
                        ),
                    );
                } else if let Some(l) = label {
                    if !self
                        .fx
                        .loops
                        .iter()
                        .any(|x| x.as_deref() == Some(l.text.as_str()))
                    {
                        self.err(
                            l.span,
                            "E0309",
                            ras_i18n::trf!(
                                "ラベル `{}` の付いたループがありません",
                                "No loop has the label `{}`",
                                l.text
                            ),
                        );
                    }
                } else if self.fx.loops.is_empty() {
                    self.err(
                        s.span,
                        "E0309",
                        ras_i18n::tr!(
                            "`continue` はループの中でのみ使えます",
                            "`continue` is only allowed inside a loop"
                        ),
                    );
                }
            }
            StmtKind::Labeled { label, body } => {
                let is_loop = matches!(
                    body.kind,
                    StmtKind::For { .. }
                        | StmtKind::ForOf { .. }
                        | StmtKind::While { .. }
                        | StmtKind::DoWhile { .. }
                );
                if !is_loop {
                    self.err(
                        label.span,
                        "E0309",
                        ras_i18n::tr!(
                            "ラベルはループにのみ付けられます",
                            "Only loops can have labels"
                        ),
                    );
                    self.stmt(body);
                    return;
                }
                if self
                    .fx
                    .loops
                    .iter()
                    .any(|x| x.as_deref() == Some(label.text.as_str()))
                {
                    self.err(
                        label.span,
                        "E0101",
                        ras_i18n::trf!(
                            "ラベル `{}` は既に使われています",
                            "The label `{}` is already used",
                            label.text
                        ),
                    );
                }
                // The loop statement pushes its own (unlabelled) entry; label it afterwards.
                self.labeled_loop(label, body);
            }
            StmtKind::Resume => {
                self.err(
                    s.span,
                    "E0350",
                    ras_i18n::tr!(
                        "`resume;` は `catch { resume; }` の形でのみ使えます",
                        "`resume;` is only allowed in the form `catch { resume; }`"
                    ),
                );
            }
            StmtKind::Fn(f) => {
                self.err(f.name.span, "E0352", ras_i18n::tr!("関数の中に関数は宣言できません。アロー関数を変数に代入するか、モジュールの最上位に宣言してください", "Functions cannot be declared inside a function. Assign an arrow function to a variable, or declare it at the top level of the module."));
            }
        }
    }

    pub(super) fn labeled_loop(&mut self, label: &Ident, body: &Stmt) {
        // Re-implements the loop push so that the entry carries the label.
        let depth = self.fx.loops.len();
        self.fx.loops.push(Some(label.text.clone()));
        // Mark: the nested statement will push another entry; keep ours below it.
        self.stmt(body);
        self.fx.loops.truncate(depth);
    }

    pub(super) fn error_type(&mut self) -> Type {
        match self.prog.globals.get("RAS_Error") {
            Some(Sym::Class(c)) => Type::Class(*c, Vec::new()),
            _ => Type::Any,
        }
    }

    pub(super) fn var_stmt(&mut self, v: &ast::VarDecl) {
        let tps = self.fx.type_params.clone();
        let declared =
            v.ty.as_ref()
                .map(|t| resolve_type(self.prog, self.module, &tps, t));
        if declared == Some(Type::Void) {
            self.err(
                v.span,
                "E0360",
                ras_i18n::tr!(
                    "`void` 型の変数は宣言できません",
                    "A variable of type `void` cannot be declared"
                ),
            );
        }
        // Top-level variables of the module are globals initialised inside Main / the module initializer.
        let offset = u32::from(v.name.span.start());
        let global = if self.fx.is_toplevel && self.fx.scopes.len() == 1 {
            match self.prog.modules[self.module].scope.get(&v.name.text) {
                Some(Sym::Var(id)) if self.prog.vars[*id].name_span == v.name.span => Some(*id),
                _ => None,
            }
        } else {
            None
        };
        let init_ty = match &v.init {
            Some(init) => {
                if v.kind == ast::VarKind::Using {
                    self.fx.blockers.push("using");
                }
                let t = self.value(init, declared.as_ref());
                if let Some(d) = &declared {
                    self.coerce(init, &t, d);
                }
                Some(t)
            }
            None => None,
        };
        let ty = match (declared, init_ty) {
            (Some(d), _) => d,
            (None, Some(Type::Null)) => {
                self.err(
                    v.name.span,
                    "E0132",
                    ras_i18n::tr!(
                        "`null` で初期化する変数には型注釈が必要です",
                        "A variable initialized with `null` needs a type annotation"
                    ),
                );
                Type::Error
            }
            (None, Some(t)) => t,
            (None, None) => {
                if global.is_none() {
                    self.err(
                        v.name.span,
                        "E0132",
                        ras_i18n::tr!(
                            "型注釈か初期化式が必要です",
                            "A type annotation or an initializer is required"
                        ),
                    );
                }
                Type::Error
            }
        };
        if v.kind == ast::VarKind::Const && v.init.is_none() && global.is_none() {
            self.err(
                v.name.span,
                "E0133",
                ras_i18n::tr!(
                    "`const` には初期化式が必要です",
                    "`const` requires an initializer"
                ),
            );
        }
        if v.kind == ast::VarKind::Using {
            let ok = match &ty {
                Type::Class(c, _) => !self.prog.find_methods(*c, "dispose").is_empty(),
                Type::Int => v.init.as_ref().is_some_and(|i| {
                    matches!(
                        self.info().calls.get(&i.peel().id).map(|c| &c.target),
                        Some(CallTarget::Intrinsic(Intr::FastMode))
                    )
                }),
                Type::Error | Type::Any | Type::CellValue | Type::Object => true,
                _ => false,
            };
            if !ok {
                self.err(v.span, "E0361", ras_i18n::tr!("`using` で束縛できるのは `dispose()` メソッドを持つオブジェクトか `fastMode()` です", "`using` can only bind an object with a `dispose()` method, or `fastMode()`"));
            }
        }
        match global {
            Some(id) => {
                if self.prog.vars[id].ty == Type::Void || self.prog.vars[id].ty.is_error() {
                    self.prog.vars[id].ty = ty;
                }
                if let Some(init) = &v.init {
                    self.prog.vars[id].const_value = if v.kind == ast::VarKind::Const {
                        self.const_fold(init)
                    } else {
                        None
                    };
                }
                self.info().decl_globals.insert(offset, id);
            }
            None => {
                let kind = match v.kind {
                    ast::VarKind::Let => LocalKind::Let,
                    ast::VarKind::Const => LocalKind::Const,
                    ast::VarKind::Using => LocalKind::Using,
                };
                self.declare_local(&v.name, ty, kind);
            }
        }
    }

    /// Marks the regular expression literals of a function body that only ever match
    /// (spec §2.8): the receiver of `test` / `execute` / `replace` itself, or the value of a
    /// `const` that is used for nothing else. Their object cannot be changed or kept by the
    /// program, so one object serves every evaluation.
    pub(super) fn share_regexes(&mut self, body: &[Stmt]) {
        let matches_only = |name: &str| {
            ["test", "execute", "replace"]
                .iter()
                .any(|m| name.eq_ignore_ascii_case(m))
        };
        let info = &self.prog.modules[self.module].info;
        let mut shared: Vec<ExprId> = Vec::new();
        // `const re = /…/` → the literal, by the local.
        let mut consts: HashMap<LocalId, ExprId> = HashMap::new();
        // The names that are the receiver of a matching method.
        let mut receivers: HashSet<ExprId> = HashSet::new();
        crate::astutil::walk_stmts(
            body,
            &mut |s| {
                if let StmtKind::Var(v) = &s.kind {
                    let local = info.decl_locals.get(&u32::from(v.name.span.start()));
                    let init = v.init.as_ref().map(|i| i.peel());
                    if let (ast::VarKind::Const, Some(local), Some(init)) = (v.kind, local, init) {
                        if matches!(init.kind, ExprKind::Regex(_)) {
                            consts.insert(*local, init.id);
                        }
                    }
                }
                true
            },
            &mut |e| {
                if let ExprKind::Call { callee, .. } = &e.kind {
                    if let ExprKind::Member { object, name, .. } = &callee.peel().kind {
                        if matches_only(&name.text) {
                            match object.peel().kind {
                                ExprKind::Regex(_) => shared.push(object.peel().id),
                                ExprKind::Name(_) => {
                                    receivers.insert(object.peel().id);
                                }
                                _ => {}
                            }
                        }
                    }
                }
                true
            },
        );
        if !consts.is_empty() {
            // Any other use of the constant (passed on, assigned, a property set) keeps its own object.
            crate::astutil::walk_stmts(body, &mut |_| true, &mut |e| {
                if let (ExprKind::Name(_), Some(Res::Local(l))) = (&e.kind, info.res.get(&e.id)) {
                    if !receivers.contains(&e.id) {
                        consts.remove(l);
                    }
                }
                true
            });
            shared.extend(consts.into_values());
        }
        self.info().shared_regex.extend(shared);
    }

    // ------------------------------------------------------------------ expressions
}
