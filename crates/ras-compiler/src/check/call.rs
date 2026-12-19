//! Calls: of functions, properties and lambdas, and `new`.

use super::*;

impl Checker<'_> {
    pub(super) fn arrow(&mut self, e: &Expr, arrow: &ast::ArrowFn, expect: Option<&Type>) -> Type {
        if self.fx.in_field_init {
            self.err(e.span, "E0398", ras_i18n::tr!("フィールドの初期化式ではアロー関数を使えません。コンストラクタで初期化してください", "Arrow functions are not allowed in field initializers. Initialize the field in the constructor."));
        }
        let expected = match expect {
            Some(Type::Func(f)) => Some((**f).clone()),
            _ => None,
        };
        let tps = self.fx.type_params.clone();
        self.fx.scopes.push(Scope {
            names: HashMap::new(),
            lambda: Some(e.id),
        });
        let mut param_types = Vec::new();
        let mut locals = Vec::new();
        for (i, p) in arrow.params.iter().enumerate() {
            let ty = match &p.ty {
                Some(t) => resolve_type(self.prog, self.module, &tps, t),
                None => match expected.as_ref().and_then(|f| f.params.get(i)) {
                    Some(t)
                        if !t.contains_param()
                            || self
                                .fx
                                .type_params
                                .iter()
                                .any(|tp| matches!(t, Type::Param(n) if *n == tp.name)) =>
                    {
                        t.clone()
                    }
                    Some(t) if !t.contains_param() => t.clone(),
                    _ => {
                        self.err(p.name.span, "E0150", ras_i18n::trf!("引数 `{}` の型を推論できません。`({}: 型) => ...` のように型注釈を付けてください", "Cannot infer the type of the argument `{}`. Add a type annotation, as in `({}: Type) => ...`.", p.name.text, p.name.text));
                        Type::Error
                    }
                },
            };
            if p.mode == PassMode::ByRef {
                self.err(
                    p.span,
                    "E0399",
                    ras_i18n::tr!(
                        "アロー関数の引数に `byref` は使えません",
                        "Arrow function arguments cannot be `byref`"
                    ),
                );
            }
            if p.rest {
                self.err(
                    p.span,
                    "E0152",
                    ras_i18n::tr!("可変長引数（`...`）は、関数・クラスのメソッド・コンストラクタにだけ書けます", "Rest arguments (`...`) are only allowed on functions, class methods and constructors"),
                );
            }
            let l = self.declare_local(&p.name, ty.clone(), LocalKind::LambdaParam);
            locals.push(l);
            param_types.push(ty);
        }
        if let Some(f) = &expected {
            if arrow.params.len() > f.params.len() {
                self.err(
                    arrow.span,
                    "E0400",
                    ras_i18n::trf!(
                        "アロー関数の引数が多すぎます（最大 {} 個）",
                        "The arrow function has too many arguments (at most {})",
                        f.params.len()
                    ),
                );
            }
        }
        self.info().lambda_params.insert(e.id, locals);
        self.info().lambda_captures.entry(e.id).or_default();
        let declared_ret = arrow
            .ret
            .as_ref()
            .map(|t| resolve_type(self.prog, self.module, &tps, t));
        let expected_ret = declared_ret.clone().or_else(|| {
            expected.as_ref().map(|f| f.ret.clone()).filter(|r| {
                !r.contains_param()
                    || self
                        .fx
                        .type_params
                        .iter()
                        .any(|tp| matches!(r, Type::Param(n) if *n == tp.name))
            })
        });
        let saved_loops = std::mem::take(&mut self.fx.loops);
        let saved_switch = std::mem::replace(&mut self.fx.switch_depth, 0);
        let ret = match &arrow.body {
            ast::ArrowBody::Expr(body) => {
                let t = self.expr(body, expected_ret.as_ref());
                match &expected_ret {
                    Some(want) if *want != Type::Void => {
                        if t == Type::Void {
                            self.err(
                                body.span,
                                "E0370",
                                ras_i18n::tr!(
                                    "この式は値を返しません（`void`）",
                                    "This expression has no value (`void`)"
                                ),
                            );
                        } else {
                            self.coerce(body, &t, want);
                        }
                        want.clone()
                    }
                    Some(want) => want.clone(),
                    None => {
                        if matches!(t, Type::Ns(_)) {
                            self.err(
                                body.span,
                                "E0370",
                                ras_i18n::tr!("ここには値が必要です", "A value is required here"),
                            );
                            Type::Error
                        } else {
                            t
                        }
                    }
                }
            }
            ast::ArrowBody::Block(b) => {
                self.fx.lambda_rets.push(LambdaRet {
                    expected: expected_ret.clone(),
                    inferred: None,
                });
                self.block(b);
                let lr = self.fx.lambda_rets.pop().unwrap();
                expected_ret.clone().or(lr.inferred).unwrap_or(Type::Void)
            }
        };
        self.fx.loops = saved_loops;
        self.fx.switch_depth = saved_switch;
        self.fx.scopes.pop();
        Type::Func(Box::new(FuncType {
            params: param_types,
            ret,
        }))
    }

    // ------------------------------------------------------------------ calls

    pub(super) fn call(
        &mut self,
        e: &Expr,
        callee: &Expr,
        type_args: &[ast::TypeRef],
        args: &[Expr],
        expect: Option<&Type>,
    ) -> Type {
        let orig_args = args;
        let c = callee.peel();
        let (access, recv): (Access, Option<(&Expr, Type)>) = match &c.kind {
            ExprKind::Name(id) => {
                let a = self.name_access(c, id);
                if let Access::Value(t) = &a {
                    let t = t.clone();
                    if let Some(slot) = self.info().expr_types.get_mut(c.id as usize) {
                        *slot = t;
                    }
                }
                (a, None)
            }
            ExprKind::Member {
                object,
                name,
                optional,
            } => {
                if *optional {
                    self.err(
                        c.span,
                        "E0388",
                        ras_i18n::tr!(
                            "オプショナルチェーン（`?.`）には対応していません",
                            "Optional chaining (`?.`) is not supported"
                        ),
                    );
                }
                let ot = self.expr(object, None);
                let a = self.member_access(c, object, &ot, name);
                if let Access::Value(t) = &a {
                    let t = t.clone();
                    if let Some(slot) = self.info().expr_types.get_mut(c.id as usize) {
                        *slot = t;
                    }
                }
                (a, Some((&**object, ot)))
            }
            _ => (Access::Value(self.value(callee, None)), None),
        };
        if !type_args.is_empty() && !matches!(access, Access::Func { .. }) {
            self.err(
                e.span,
                "E0401",
                ras_i18n::tr!(
                    "型引数はジェネリック関数の呼び出しにのみ指定できます",
                    "Type arguments are only allowed in calls of generic functions"
                ),
            );
        }
        let positional;
        let args: &[Expr] = if has_named(args) {
            let sig = match &access {
                Access::Func { f, recv, .. } => Some((*f, usize::from(*recv == Recv::Extension))),
                Access::Value(Type::Class(cid, _)) => {
                    self.prog.classes[*cid].call_sig.map(|f| (f, 0))
                }
                _ => None,
            };
            let intr_params = match &access {
                // `range.extend(down: 3)` (spec §9.4).
                Access::Intrinsic(Intr::RangeExtend) => {
                    Some(("extend", intrinsics::RANGE_EXTEND_PARAMS))
                }
                _ => None,
            };
            match (sig, intr_params) {
                (Some((f, skip)), _) => match self.reorder_named(e, f, skip, args) {
                    Some(v) => {
                        positional = v;
                        &positional
                    }
                    None => return Type::Error,
                },
                (None, Some((member, names))) => {
                    let params: Vec<NamedParam> = names
                        .iter()
                        .map(|n| NamedParam {
                            name: (*n).to_string(),
                            required: false,
                            rest: false,
                        })
                        .collect();
                    let shown = format!("`{member}`");
                    match self.reorder_named_params(e, &shown, &params, args) {
                        Some(v) => {
                            positional = v;
                            &positional
                        }
                        None => return Type::Error,
                    }
                }
                // A late-bound call: VBA finds the parameters by name at run time.
                (None, None) if matches!(access, Access::Dynamic) => args,
                (None, None) => {
                    if !matches!(access, Access::Error | Access::Value(Type::Error)) {
                        self.err(e.span, "E0411", ras_i18n::tr!("名前付き引数は、宣言された関数・メソッド・コンストラクタの呼び出しにだけ書けます", "Named arguments are only allowed in calls of declared functions, methods and constructors"));
                    }
                    for a in args {
                        self.expr(named_value(a), None);
                    }
                    return Type::Error;
                }
            }
        } else {
            args
        };
        match access {
            Access::Error => {
                for a in args {
                    self.expr(a, None);
                }
                Type::Error
            }
            Access::Dynamic => {
                for a in args {
                    if !matches!(a.kind, ExprKind::Undefined) {
                        self.value(named_value(a), None);
                    }
                }
                self.info().calls.insert(
                    e.id,
                    CallInfo {
                        target: CallTarget::Dynamic,
                        type_args: Vec::new(),
                    },
                );
                Type::Any
            }
            Access::Intrinsic(i) if i.is_property() => {
                let name = match &c.kind {
                    ExprKind::Member { name, .. } => name.text.clone(),
                    ExprKind::Name(id) => id.text.clone(),
                    _ => String::new(),
                };
                self.err(
                    e.span,
                    "E0382",
                    ras_i18n::trf!(
                        "`{name}` はプロパティです。`()` を付けずに使ってください",
                        "`{name}` is a property. Use it without `()`."
                    ),
                );
                for a in args {
                    self.expr(a, None);
                }
                Type::Error
            }
            Access::Intrinsic(i) => {
                self.info().calls.insert(
                    e.id,
                    CallInfo {
                        target: CallTarget::Intrinsic(i),
                        type_args: Vec::new(),
                    },
                );
                let (robj, rty) = match &recv {
                    Some((o, t)) if matches!(i, Intr::EventOn | Intr::RangeExtend) => {
                        (Some(*o), Some(t.clone()))
                    }
                    // A host collection is seen as an array of its members.
                    Some((o, t)) => (
                        Some(*o),
                        Some(
                            self.prog
                                .collection_elem(t)
                                .map(Type::array)
                                .unwrap_or_else(|| t.clone()),
                        ),
                    ),
                    None => (None, None),
                };
                self.intrinsic_call(e, i, robj, rty.as_ref(), args, expect)
            }
            // `ws.range(top, left, bottom, right)`: the cells from (top, left) to (bottom, right)
            // (spec §9.4.2).
            Access::Func { f, .. } if args.len() == 4 && self.prog.is_sheet_range(f) => {
                self.info().calls.insert(
                    e.id,
                    CallInfo {
                        target: CallTarget::Intrinsic(Intr::SheetRange),
                        type_args: Vec::new(),
                    },
                );
                for a in args {
                    self.arg(std::slice::from_ref(a), 0, &Type::Int);
                }
                self.prog.fns[f].ret.clone().unwrap_or(Type::Error)
            }
            // A property with parameters: `item("k")` calls the getter, `item("k") = v` the setter.
            Access::Func { f, env, recv: rk } if self.prog.fns[f].accessor_kind().is_some() => {
                self.property_call(e, c, env, rk, args)
            }
            Access::Func { f, env, recv: rk } => {
                let def_kind = self.prog.fns[f].kind.clone();
                let target = match (&def_kind, rk) {
                    (_, Recv::Extension) => CallTarget::Ext(f),
                    (FnKind::Host { .. }, _) => CallTarget::Host(f),
                    (_, Recv::Instance) => CallTarget::Method(f),
                    _ => CallTarget::Fn(f),
                };
                let qualify = matches!(&def_kind, FnKind::Host { class: Some(_) })
                    && self.prog.fns[f].vba_name() == "Range";
                if qualify {
                    self.fx.qualify_depth += 1;
                }
                let recv_arg = if rk == Recv::Extension { recv } else { None };
                let (ret, targs) = self.check_fn_call(e, f, env, recv_arg, type_args, args);
                let ret = if self.fx.union_calls.contains_key(&c.id) {
                    let name = match &c.kind {
                        ExprKind::Member { name, .. } => name.text.clone(),
                        _ => String::new(),
                    };
                    let named = !std::ptr::eq(args.as_ptr(), orig_args.as_ptr());
                    self.check_union_call(e, c, &name, named, args);
                    self.union_call_ret(c.id, ret)
                } else {
                    ret
                };
                if qualify {
                    self.fx.qualify_depth -= 1;
                }
                if let Some(cur) = self.fx.fn_id {
                    let _ = cur;
                    if !self.fx.calls.contains(&f) {
                        self.fx.calls.push(f);
                    }
                }
                self.lint_member_call(c);
                self.info().calls.insert(
                    e.id,
                    CallInfo {
                        target,
                        type_args: targs,
                    },
                );
                ret
            }
            Access::Value(t) => match &t {
                Type::Func(ft) => {
                    if args.len() != ft.params.len() {
                        self.err(
                            e.span,
                            "E0402",
                            ras_i18n::trf!(
                                "引数の数が合いません（{} 個必要ですが {} 個渡されています）",
                                "Wrong number of arguments ({} expected, {} given)",
                                ft.params.len(),
                                args.len()
                            ),
                        );
                    }
                    for (i, a) in args.iter().enumerate() {
                        let pt = ft.params.get(i).cloned();
                        let at = self.value(a, pt.as_ref());
                        if let Some(pt) = pt {
                            self.coerce(a, &at, &pt);
                        }
                    }
                    self.info().calls.insert(
                        e.id,
                        CallInfo {
                            target: CallTarget::Closure,
                            type_args: Vec::new(),
                        },
                    );
                    ft.ret.clone()
                }
                Type::Class(cid, cargs) if self.prog.classes[*cid].call_sig.is_some() => {
                    let sig = self.prog.classes[*cid].call_sig.unwrap();
                    let env = self.prog.class_env(*cid, cargs);
                    let (ret, _) = self.check_fn_call(e, sig, env, None, &[], args);
                    self.info().calls.insert(
                        e.id,
                        CallInfo {
                            target: CallTarget::DefaultMember(sig),
                            type_args: Vec::new(),
                        },
                    );
                    ret
                }
                Type::Any | Type::CellValue | Type::Object => {
                    for a in args {
                        self.value(a, None);
                    }
                    self.info().calls.insert(
                        e.id,
                        CallInfo {
                            target: CallTarget::Dynamic,
                            type_args: Vec::new(),
                        },
                    );
                    Type::Any
                }
                Type::Ns(NsRef::Class(cid)) => {
                    let name = self.prog.classes[*cid].name.clone();
                    for a in args {
                        self.expr(a, None);
                    }
                    self.err(
                        e.span,
                        "E0403",
                        ras_i18n::trf!(
                            "クラスのインスタンスを作るには `new {name}(...)` と書いてください",
                            "To create an instance of the class, write `new {name}(...)`"
                        ),
                    );
                    Type::Error
                }
                Type::Error => {
                    for a in args {
                        self.expr(a, None);
                    }
                    Type::Error
                }
                other => {
                    let shown = self.show(other);
                    for a in args {
                        self.expr(a, None);
                    }
                    self.err(
                        callee.span,
                        "E0403",
                        ras_i18n::trf!("`{shown}` は呼び出せません", "`{shown}` is not callable"),
                    );
                    Type::Error
                }
            },
        }
    }

    /// A call of a property with parameters (spec §3.6.2). The target of an assignment
    /// (`obj.item("k") = v`) is checked against the setter, whose last parameter is the value:
    /// the type of the call is then the type of that parameter.
    pub(super) fn property_call(
        &mut self,
        e: &Expr,
        callee: &Expr,
        env: HashMap<String, Type>,
        rk: Recv,
        args: &[Expr],
    ) -> Type {
        let (get, set) = match self.info().res.get(&callee.id) {
            Some(Res::Property { get, set }) => (*get, *set),
            _ => (None, None),
        };
        let name = match &callee.kind {
            ExprKind::Member { name, .. } => name.text.clone(),
            ExprKind::Name(id) => id.text.clone(),
            _ => String::new(),
        };
        let (writes, reads) = match self.fx.write_target {
            Some((id, reads)) if id == e.id => (true, reads),
            _ => (false, true),
        };
        if reads && get.is_none() {
            self.err(
                callee.span,
                "E0326",
                ras_i18n::trf!(
                    "`{name}` には getter がないため、値を読み取れません",
                    "`{name}` has no getter, so its value cannot be read"
                ),
            );
        }
        if writes && set.is_none() {
            self.err(
                callee.span,
                "E0323",
                ras_i18n::trf!(
                    "`{name}` には setter がありません",
                    "`{name}` has no setter"
                ),
            );
        }
        let chosen = if writes { set.or(get) } else { get.or(set) };
        let Some(f) = chosen else {
            for a in args {
                self.expr(a, None);
            }
            return Type::Error;
        };
        let (ret, _) = self.check_fn_call(e, f, env, None, &[], args);
        for g in [get, set].into_iter().flatten() {
            if !self.fx.calls.contains(&g) {
                self.fx.calls.push(g);
            }
        }
        let target = if rk == Recv::Instance {
            CallTarget::Method(f)
        } else {
            CallTarget::Fn(f)
        };
        self.info().calls.insert(
            e.id,
            CallInfo {
                target,
                type_args: Vec::new(),
            },
        );
        ret
    }

    /// Lint rule 10: `.Select` / `.Activate`.
    pub(super) fn lint_member_call(&mut self, callee: &Expr) {
        if let ExprKind::Member { name, .. } = &callee.kind {
            let Some(Res::Method(m)) = self.info().res.get(&callee.id).cloned() else {
                return;
            };
            let host = self.prog.fns[m].vba_name().to_string();
            if matches!(host.as_str(), "Select" | "Activate") {
                self.diag(
                    Severity::Info,
                    name.span,
                    "I0402",
                    ras_i18n::trf!(
                        "`.{}` は遅く不安定です。対象のオブジェクトを直接操作してください",
                        "`.{}` is slow and fragile. Work on the target object directly.",
                        name.text
                    ),
                );
            }
        }
    }

    /// Checks the arguments of a call to `f`; returns the return type and the type arguments.
    pub(super) fn check_fn_call(
        &mut self,
        call: &Expr,
        f: FnId,
        mut env: HashMap<String, Type>,
        recv: Option<(&Expr, Type)>,
        explicit: &[ast::TypeRef],
        args: &[Expr],
    ) -> (Type, Vec<Type>) {
        let def = self.prog.fns[f].clone();
        let tparams = def.type_params.clone();
        if !explicit.is_empty() {
            if explicit.len() != tparams.len() {
                self.err(
                    call.span,
                    "E0401",
                    ras_i18n::trf!(
                        "`{}` の型引数は {} 個です（{} 個指定されています）",
                        "`{}` takes {} type arguments ({} given)",
                        def.name,
                        tparams.len(),
                        explicit.len()
                    ),
                );
            }
            let tps = self.fx.type_params.clone();
            for (tp, t) in tparams.iter().zip(explicit.iter()) {
                let ty = resolve_type(self.prog, self.module, &tps, t);
                env.insert(tp.name.clone(), ty);
            }
        }
        // A setter is called by an assignment: its last parameter is the assigned value.
        let mut params: &[ParamDef] = def.index_params();
        if let Some((robj, rty)) = &recv {
            let p0 = &params[0];
            self.unify(&p0.ty, rty, &mut env, &tparams);
            if p0.mode == PassMode::ByRef {
                self.byref_arg(
                    robj,
                    rty,
                    &p0.ty.subst(&env),
                    ras_i18n::tr!("レシーバ", "the receiver"),
                );
            }
            params = &params[1..];
        }
        // `...rest: any[]` (spec §3.5): the arguments from its position on are its elements.
        let rest = params.last().filter(|p| p.rest).cloned();
        if rest.is_some() {
            params = &params[..params.len() - 1];
        }
        let required = params
            .iter()
            .filter(|p| !p.optional && p.default.is_none())
            .count();
        if args.len() < required || (args.len() > params.len() && rest.is_none()) {
            let want = if rest.is_some() {
                ras_i18n::trf!("{required} 個以上", "at least {required}")
            } else if required == params.len() {
                ras_i18n::trf!("{required} 個", "{required}")
            } else {
                ras_i18n::trf!("{required}〜{} 個", "{required} to {}", params.len())
            };
            let shown = if def.name.is_empty() {
                ras_i18n::tr!("既定メンバー", "the default member").to_string()
            } else {
                format!("`{}`", def.name)
            };
            self.err(
                call.span,
                "E0402",
                ras_i18n::trf!(
                    "{shown} の引数の数が合いません（{want}必要ですが {} 個渡されています）",
                    "Wrong number of arguments for {shown} ({want} expected, {} given)",
                    args.len()
                ),
            );
        }
        let mut arg_types: Vec<Option<Type>> = vec![None; args.len()];
        // pass 1: everything except lambdas, so that their parameter types can be inferred
        for (i, a) in args.iter().enumerate() {
            let Some(p) = params.get(i) else {
                match &rest {
                    Some(r) => {
                        let want = r.ty.elem().cloned().unwrap_or(Type::Any).subst(&env);
                        let at = self.value(a, Some(&want));
                        self.coerce(a, &at, &want);
                    }
                    None => {
                        self.expr(a, None);
                    }
                }
                continue;
            };
            if matches!(a.kind, ExprKind::Undefined) && (p.optional || p.default.is_some()) {
                self.expr(a, None);
                continue;
            }
            if is_lambda(a) {
                continue;
            }
            let pt = p.ty.subst(&env);
            let has_unbound = self.has_unbound(&pt, &tparams, &env);
            let at = self.value(a, if has_unbound { None } else { Some(&pt) });
            self.unify(&p.ty, &at, &mut env, &tparams);
            arg_types[i] = Some(at);
        }
        // pass 2: lambdas
        for (i, a) in args.iter().enumerate() {
            let Some(p) = params.get(i) else { continue };
            if !is_lambda(a) {
                continue;
            }
            let pt = self.subst_bound(&p.ty, &tparams, &env);
            let at = self.value(a, Some(&pt));
            self.unify(&p.ty, &at, &mut env, &tparams);
            arg_types[i] = Some(at);
        }
        let mut targs = Vec::new();
        for tp in &tparams {
            match env.get(&tp.name) {
                Some(t) => {
                    if !self.satisfies(t, &tp.constraint) {
                        let c = match &tp.constraint {
                            Constraint::Comparable => "Comparable".to_string(),
                            Constraint::Numeric => "Numeric".to_string(),
                            Constraint::ObjectType => "ObjectType".to_string(),
                            Constraint::Type(t) => self.show(t),
                            Constraint::None => String::new(),
                        };
                        self.err(
                            call.span,
                            "E0404",
                            ras_i18n::trf!(
                                "型引数 `{} = {}` は制約 `{c}` を満たしません",
                                "The type argument `{} = {}` does not satisfy the constraint `{c}`",
                                tp.name,
                                self.show(t)
                            ),
                        );
                    }
                    targs.push(t.clone());
                }
                // `expect(null)`: nothing to infer from.
                None if self.prog.modules[def.module].key == crate::collect::TEST_DEFS_MODULE => {
                    env.insert(tp.name.clone(), Type::Any);
                    targs.push(Type::Any);
                }
                None => {
                    self.err(call.span, "E0405", ras_i18n::trf!("`{}` の型引数 `{}` を推論できません。`{}<型>(...)` のように明示してください", "Cannot infer the type argument `{1}` of `{0}`. Specify it explicitly, as in `{2}<Type>(...)`.", def.name, tp.name, def.name));
                    env.insert(tp.name.clone(), Type::Error);
                    targs.push(Type::Error);
                }
            }
        }
        if let Some((robj, rty)) = &recv {
            let want = def.params[0].ty.subst(&env);
            if !self.assignable(rty, &want) {
                self.err(
                    robj.span,
                    "E0301",
                    ras_i18n::trf!(
                        "レシーバの型 `{}` は `{}` ではありません",
                        "The receiver type `{}` is not `{}`",
                        self.show(rty),
                        self.show(&want)
                    ),
                );
            }
        }
        for (i, a) in args.iter().enumerate() {
            let (Some(p), Some(at)) = (params.get(i), &arg_types[i]) else {
                continue;
            };
            let want = p.ty.subst(&env);
            if p.mode == PassMode::ByRef {
                self.byref_arg(
                    a,
                    at,
                    &want,
                    &ras_i18n::trf!("`byref` 引数 `{}`", "the `byref` argument `{}`", p.name),
                );
            } else if matches!(want, Type::Array(_)) && matches!(at, Type::Array(_)) {
                // VBA passes arrays by reference: the element types must match exactly.
                if *at != want && !at.is_error() && !want.is_error() {
                    self.err(a.span, "E0301", ras_i18n::trf!("配列 `{}` を `{}` の引数に渡せません（要素の型が一致している必要があります）", "The array `{}` cannot be passed as an argument of type `{}` (the element types must match)", self.show(at), self.show(&want)));
                }
            } else {
                self.coerce(a, at, &want);
            }
        }
        let ret = match def.params.last() {
            Some(value) if def.is_setter() => value.ty.subst(&env),
            _ => self.fn_ret(f, call.span).subst(&env),
        };
        // `createObject("Scripting.FileSystemObject")`: the type of what a ProgID written out creates.
        if def.host_name.as_deref() == Some("CreateObject")
            && self.prog.modules[def.module]
                .rel_path
                .starts_with("<stdlib>/")
        {
            if let [arg] = args {
                if let ExprKind::Str(id) = &arg.peel().kind {
                    if let Some(c) = self.prog.class_of_prog_id(id) {
                        return (Type::Class(c, Vec::new()), targs);
                    }
                }
            }
        }
        (ret, targs)
    }

    pub(super) fn has_unbound(
        &self,
        t: &Type,
        tparams: &[TypeParamDef],
        env: &HashMap<String, Type>,
    ) -> bool {
        match t {
            Type::Param(n) => tparams.iter().any(|p| &p.name == n) && !env.contains_key(n),
            Type::Array(e) => self.has_unbound(e, tparams, env),
            Type::Class(_, args) => args.iter().any(|a| self.has_unbound(a, tparams, env)),
            Type::Map(k, v) => {
                self.has_unbound(k, tparams, env) || self.has_unbound(v, tparams, env)
            }
            Type::Func(f) => {
                f.params.iter().any(|p| self.has_unbound(p, tparams, env))
                    || self.has_unbound(&f.ret, tparams, env)
            }
            _ => false,
        }
    }

    /// Substitutes bound type parameters; unbound ones of the callee become `Error` (to be inferred).
    pub(super) fn subst_bound(
        &self,
        t: &Type,
        tparams: &[TypeParamDef],
        env: &HashMap<String, Type>,
    ) -> Type {
        match t {
            Type::Param(n) if tparams.iter().any(|p| &p.name == n) => {
                env.get(n).cloned().unwrap_or(Type::Param(format!("?{n}")))
            }
            Type::Array(e) => Type::Array(Box::new(self.subst_bound(e, tparams, env))),
            Type::Class(c, args) => Type::Class(
                *c,
                args.iter()
                    .map(|a| self.subst_bound(a, tparams, env))
                    .collect(),
            ),
            Type::Map(k, v) => Type::Map(
                Box::new(self.subst_bound(k, tparams, env)),
                Box::new(self.subst_bound(v, tparams, env)),
            ),
            Type::Func(f) => Type::Func(Box::new(FuncType {
                params: f
                    .params
                    .iter()
                    .map(|p| self.subst_bound(p, tparams, env))
                    .collect(),
                ret: self.subst_bound(&f.ret, tparams, env),
            })),
            other => other.subst(env),
        }
    }

    /// spec §6 rule 5: `byref` needs an assignable variable of exactly the parameter's type.
    pub(super) fn byref_arg(&mut self, a: &Expr, at: &Type, want: &Type, what: &str) {
        let inner = a.peel();
        let is_lvalue = match &inner.kind {
            ExprKind::Name(_) => matches!(
                self.info().res.get(&inner.id),
                Some(Res::Local(_) | Res::Global(_))
            ),
            ExprKind::Member { .. } => matches!(
                self.info().res.get(&inner.id),
                Some(Res::Field(..) | Res::Dynamic | Res::Global(_))
            ),
            ExprKind::Index { .. } | ExprKind::This => true,
            ExprKind::Error => true,
            _ => false,
        };
        // (A `byref` parameter of type `any` also takes a value, as VBA's `ByRef … As Variant`
        // does: a temporary is passed. It is how VBA code passes arrays without copying them.)
        if !is_lvalue && want.is_any() {
            return;
        }
        if !is_lvalue {
            self.err(
                a.span,
                "E0406",
                ras_i18n::trf!("{what} にはリテラルや式ではなく変数を渡してください（参照渡しです）", "Pass a variable, not a literal or an expression, as {what} (it is passed by reference)"),
            );
            return;
        }
        if let Some(l) = self.guarded_local(a) {
            if self.local_ty(l) != self.fx.locals[l].ty {
                let name = self.fx.locals[l].name.clone();
                self.err(a.span, "E0415", ras_i18n::trf!("型が絞り込まれている `{name}` は {what} に渡せません（参照渡しで書き換えられると絞り込みが成り立たなくなります）。別の変数に代入して渡してください", "`{name}`, whose type is narrowed, cannot be passed as {what} (an assignment through the reference would break the narrowing). Assign it to another variable and pass that."));
                return;
            }
        }
        if at != want && !at.is_error() && !want.is_error() && !want.is_any() {
            self.err(a.span, "E0407", ras_i18n::trf!("{what} には `{}` 型の変数が必要です（`{}` は渡せません。参照渡しでは型が完全に一致している必要があります）", "A variable of type `{}` is required for {what} (`{}` cannot be passed: passing by reference requires exactly the same type)", self.show(want), self.show(at)));
        }
        // The callee may assign through the reference.
        if let ExprKind::Name(id) = &inner.kind {
            match self.info().res.get(&inner.id).cloned() {
                Some(Res::Local(l)) => {
                    let (kind, crossed) = (
                        self.fx.locals[l].kind.clone(),
                        self.lookup_local(&id.text).map(|x| x.1).unwrap_or_default(),
                    );
                    if kind == LocalKind::Const && !want.is_any() {
                        self.err(
                            a.span,
                            "E0323",
                            ras_i18n::trf!(
                                "`const` の `{}` は `byref` 引数に渡せません",
                                "The `const` `{}` cannot be passed to a `byref` argument",
                                id.text
                            ),
                        );
                    }
                    if !crossed.is_empty() {
                        self.err(a.span, "E0322", ras_i18n::trf!("アロー関数の中から外側の変数 `{}` を `byref` で渡すことはできません", "The outer variable `{}` cannot be passed `byref` from inside an arrow function", id.text));
                    }
                    self.fx.locals[l].reassigned = true;
                }
                Some(Res::Global(v)) => {
                    if self.prog.vars[v].is_const && !want.is_any() {
                        self.err(
                            a.span,
                            "E0323",
                            ras_i18n::trf!(
                                "`const` の `{}` は `byref` 引数に渡せません",
                                "The `const` `{}` cannot be passed to a `byref` argument",
                                id.text
                            ),
                        );
                    }
                    self.prog.vars[v].reassigned = true;
                }
                _ => {}
            }
        }
    }

    pub(super) fn new_expr(&mut self, e: &Expr, ty: &ast::TypeRef, args: &[Expr]) -> Type {
        if !has_named(args) {
            return self.new_expr_inner(e, ty, args);
        }
        let resolved = if BuiltinNew::of(ty).is_some() {
            None
        } else {
            // Resolved again (with its diagnostics) by `new_expr_inner`.
            let n = self.prog.diagnostics.len();
            let tps = self.fx.type_params.clone();
            let t = resolve_type(self.prog, self.module, &tps, ty);
            self.prog.diagnostics.truncate(n);
            Some(t)
        };
        let ctor = match &resolved {
            Some(Type::Class(c, _)) if self.prog.classes[*c].kind == ClassKind::Class => {
                self.prog.classes[*c].ctor
            }
            _ => None,
        };
        match ctor {
            Some(f) => match self.reorder_named(e, f, 0, args) {
                Some(v) => self.new_expr_inner(e, ty, &v),
                None => Type::Error,
            },
            None => {
                if !matches!(resolved, Some(Type::Error)) {
                    self.err(e.span, "E0411", ras_i18n::tr!("名前付き引数は、宣言された関数・メソッド・コンストラクタの呼び出しにだけ書けます", "Named arguments are only allowed in calls of declared functions, methods and constructors"));
                }
                let values: Vec<Expr> = args.iter().map(|a| named_value(a).clone()).collect();
                self.new_expr_inner(e, ty, &values);
                Type::Error
            }
        }
    }

    /// Puts the arguments of a call with named arguments into parameter order (spec §3.3).
    /// `skip` leading parameters are not written in the argument list (the receiver of an
    /// extension method). Returns `None` after reporting an error; every value is then checked.
    pub(super) fn reorder_named(
        &mut self,
        call: &Expr,
        f: FnId,
        skip: usize,
        args: &[Expr],
    ) -> Option<Rc<[Expr]>> {
        let def = &self.prog.fns[f];
        let params: Vec<NamedParam> = def
            .index_params()
            .iter()
            .skip(skip)
            .map(|p| NamedParam {
                name: p.name.clone(),
                required: !p.optional && p.default.is_none() && !p.rest,
                rest: p.rest,
            })
            .collect();
        let shown = if def.name.is_empty() {
            ras_i18n::tr!("既定メンバー", "The default member").to_string()
        } else {
            format!("`{}`", def.name)
        };
        self.reorder_named_params(call, &shown, &params, args)
    }

    /// [`Self::reorder_named`] for the parameters `params` of `shown`.
    pub(super) fn reorder_named_params(
        &mut self,
        call: &Expr,
        shown: &str,
        params: &[NamedParam],
        args: &[Expr],
    ) -> Option<Rc<[Expr]>> {
        let mut slots: Vec<Option<Expr>> = Vec::new();
        let mut hole = None;
        let mut ok = true;
        let mut named_seen = false;
        for (i, a) in args.iter().enumerate() {
            let ExprKind::NamedArg {
                name,
                value,
                hole: h,
            } = &a.kind
            else {
                if named_seen {
                    self.err(
                        a.span,
                        "E0413",
                        ras_i18n::tr!(
                            "名前付き引数の後ろに、名前のない引数は書けません",
                            "Unnamed arguments cannot follow named arguments"
                        ),
                    );
                    ok = false;
                } else {
                    slots.resize(slots.len().max(i + 1), None);
                    slots[i] = Some(a.clone());
                }
                continue;
            };
            named_seen = true;
            hole.get_or_insert(*h);
            match params.iter().position(|p| p.name == name.text) {
                Some(j) if params[j].rest => {
                    self.err(
                        name.span,
                        "E0412",
                        ras_i18n::trf!(
                            "可変長引数 `...{}` には名前を付けて渡せません",
                            "The rest argument `...{}` cannot be passed by name",
                            name.text
                        ),
                    );
                    ok = false;
                }
                Some(j) => {
                    slots.resize(slots.len().max(j + 1), None);
                    if slots[j].is_some() {
                        self.err(
                            name.span,
                            "E0413",
                            ras_i18n::trf!(
                                "引数 `{}` が二重に指定されています",
                                "The argument `{}` is specified twice",
                                name.text
                            ),
                        );
                        ok = false;
                    } else {
                        slots[j] = Some((**value).clone());
                    }
                }
                None => {
                    let msg = match params
                        .iter()
                        .find(|p| p.name.eq_ignore_ascii_case(&name.text))
                    {
                        Some(p) => ras_i18n::trf!(
                            "{shown} に引数 `{}` はありません。`{}` ではありませんか",
                            "{shown} has no argument `{}`. Did you mean `{}`?",
                            name.text,
                            p.name
                        ),
                        None if params.is_empty() => ras_i18n::trf!(
                            "{shown} は引数を取りません",
                            "{shown} takes no arguments"
                        ),
                        None => {
                            let list = params
                                .iter()
                                .map(|p| format!("`{}`", p.name))
                                .collect::<Vec<_>>()
                                .join(", ");
                            ras_i18n::trf!(
                                "{shown} に引数 `{}` はありません（引数: {list}）",
                                "{shown} has no argument `{}` (arguments: {list})",
                                name.text
                            )
                        }
                    };
                    // VBA's named arguments are named whatever their case (`fileName:=`), and
                    // VBA's `String:=` of its string functions is RAS's `s` (`left(s, length)`).
                    if let Some(p) = params.iter().find(|p| {
                        p.name.eq_ignore_ascii_case(&name.text)
                            || (p.name == "s" && name.text.eq_ignore_ascii_case("string"))
                    }) {
                        let spelled = p.name.clone();
                        self.repair(name.span, "E0412", spelled);
                    }
                    self.err(name.span, "E0412", msg);
                    ok = false;
                }
            }
        }
        if ok {
            let missing: Vec<String> = params
                .iter()
                .enumerate()
                .filter(|(j, p)| p.required && slots.get(*j).is_none_or(|s| s.is_none()))
                .map(|(_, p)| format!("`{}`", p.name))
                .collect();
            if !missing.is_empty() {
                self.err(
                    call.span,
                    "E0414",
                    ras_i18n::trf!(
                        "{shown} の必須の引数 {} が指定されていません",
                        "{shown} is missing the required arguments {}",
                        missing.join(", ")
                    ),
                );
                ok = false;
            }
        }
        if !ok {
            for a in args {
                self.expr(named_value(a), None);
            }
            return None;
        }
        let hole = hole.expect("a named argument");
        let span = Span::empty(call.span.end());
        let v: Rc<[Expr]> = slots
            .into_iter()
            .map(|s| {
                s.unwrap_or(Expr {
                    id: hole,
                    kind: ExprKind::Undefined,
                    span,
                })
            })
            .collect();
        self.info().positional_args.insert(call.id, v.clone());
        Some(v)
    }

    pub(super) fn new_expr_inner(&mut self, e: &Expr, ty: &ast::TypeRef, args: &[Expr]) -> Type {
        // Built-in constructors.
        if let (Some(builtin), ast::TypeRef::Named { args: targs, .. }) = (BuiltinNew::of(ty), ty) {
            self.info().calls.insert(
                e.id,
                CallInfo {
                    target: CallTarget::New(builtin),
                    type_args: Vec::new(),
                },
            );
            {
                match builtin {
                    BuiltinNew::Error => {
                        if args.is_empty() || args.len() > 2 {
                            self.err(
                                e.span,
                                "E0402",
                                ras_i18n::tr!(
                                    "`new Error(message, code?)` の形で使ってください",
                                    "Use it in the form `new Error(message, code?)`"
                                ),
                            );
                        }
                        for (i, a) in args.iter().enumerate() {
                            let want = if i == 0 { Type::Str } else { Type::Int };
                            let t = self.value(a, Some(&want));
                            self.coerce(a, &t, &want);
                        }
                        return self.error_type();
                    }
                    BuiltinNew::Array => {
                        let tps = self.fx.type_params.clone();
                        let elem = match targs.first() {
                            Some(t) if targs.len() == 1 => {
                                resolve_type(self.prog, self.module, &tps, t)
                            }
                            _ => {
                                self.err(
                                    e.span,
                                    "E0401",
                                    ras_i18n::tr!(
                                        "`new Array<T>(長さ)` のように要素の型を指定してください",
                                        "Specify the element type, as in `new Array<T>(length)`"
                                    ),
                                );
                                Type::Error
                            }
                        };
                        if args.is_empty() || args.len() > 2 {
                            self.err(e.span, "E0402", ras_i18n::tr!("`new Array<T>(長さ)` または `new Array<T>(行数, 列数)` の形で使ってください", "Use it in the form `new Array<T>(length)` or `new Array<T>(rows, columns)`"));
                        }
                        for a in args {
                            let t = self.value(a, Some(&Type::Int));
                            if !(t.is_integer()
                                || matches!(t, Type::Any | Type::CellValue | Type::Error))
                            {
                                self.err(
                                    a.span,
                                    "E0389",
                                    ras_i18n::tr!(
                                        "配列の長さは整数である必要があります",
                                        "The length of an array must be an integer"
                                    ),
                                );
                            }
                        }
                        return if args.len() == 2 {
                            Type::array(Type::array(elem))
                        } else {
                            Type::array(elem)
                        };
                    }
                    BuiltinNew::Map => {
                        let tps = self.fx.type_params.clone();
                        if targs.len() != 2 {
                            self.err(
                                e.span,
                                "E0401",
                                ras_i18n::tr!(
                                    "`new Map<K, V>()` のようにキーと値の型を指定してください",
                                    "Specify the key and value types, as in `new Map<K, V>()`"
                                ),
                            );
                            return Type::Error;
                        }
                        let k = resolve_type(self.prog, self.module, &tps, &targs[0]);
                        let v = resolve_type(self.prog, self.module, &tps, &targs[1]);
                        if !args.is_empty() {
                            self.err(
                                e.span,
                                "E0402",
                                ras_i18n::tr!(
                                    "`new Map<K, V>()` は引数を取りません",
                                    "`new Map<K, V>()` takes no arguments"
                                ),
                            );
                        }
                        if !(k.is_numeric()
                            || matches!(
                                k,
                                Type::Str
                                    | Type::Any
                                    | Type::CellValue
                                    | Type::Date
                                    | Type::Error
                                    | Type::Param(_)
                            ))
                        {
                            self.err(
                                targs[0].span(),
                                "E0408",
                                ras_i18n::tr!(
                                    "`Map` のキーには数値・文字列・日付のいずれかを使ってください",
                                    "The keys of a `Map` must be numbers, strings or dates"
                                ),
                            );
                        }
                        // A map of structs is an instance of the bundled class (see `resolve_type`).
                        if let (Type::Struct(_), Some(c)) =
                            (&v, crate::collect::struct_map_class(self.prog))
                        {
                            let targs = vec![k, v];
                            self.info().calls.insert(
                                e.id,
                                CallInfo {
                                    target: CallTarget::Ctor(c),
                                    type_args: targs.clone(),
                                },
                            );
                            return Type::Class(c, targs);
                        }
                        return Type::Map(Box::new(k), Box::new(v));
                    }
                }
            }
        }
        let tps = self.fx.type_params.clone();
        let t = resolve_type(self.prog, self.module, &tps, ty);
        match &t {
            Type::Class(c, targs) => {
                let def = self.prog.classes[*c].clone();
                match def.kind {
                    ClassKind::Interface => {
                        self.err(
                            e.span,
                            "E0409",
                            ras_i18n::trf!(
                                "インターフェイス `{}` のインスタンスは作れません",
                                "Cannot create an instance of the interface `{}`",
                                def.name
                            ),
                        );
                    }
                    ClassKind::Host if self.prog.form_module_of(*c).is_some() => {
                        return self.new_form(e, *c, args, t.clone());
                    }
                    ClassKind::Host => {
                        if def.namespace.as_deref() != Some("VBA")
                            && self.prog.class_prog_id(*c).is_none()
                        {
                            self.err(
                                e.span,
                                "E0409",
                                ras_i18n::trf!(
                                    "`{}` は `new` で作成できません",
                                    "`{}` cannot be created with `new`",
                                    self.prog.class_display(*c)
                                ),
                            );
                        }
                        for a in args {
                            self.value(a, None);
                        }
                        self.info().calls.insert(
                            e.id,
                            CallInfo {
                                target: CallTarget::Ctor(*c),
                                type_args: targs.clone(),
                            },
                        );
                        return t;
                    }
                    ClassKind::Class => {}
                }
                match def.ctor {
                    Some(ctor) => {
                        let env = self.prog.class_env(*c, targs);
                        self.check_fn_call(e, ctor, env, None, &[], args);
                        if !self.fx.calls.contains(&ctor) {
                            self.fx.calls.push(ctor);
                        }
                    }
                    None => {
                        if !args.is_empty() {
                            self.err(
                                e.span,
                                "E0402",
                                ras_i18n::trf!(
                                    "クラス `{}` にはコンストラクタがないため、引数は渡せません",
                                    "The class `{}` has no constructor, so no arguments can be passed",
                                    def.name
                                ),
                            );
                        }
                        for a in args {
                            self.expr(a, None);
                        }
                    }
                }
                self.info().calls.insert(
                    e.id,
                    CallInfo {
                        target: CallTarget::Ctor(*c),
                        type_args: targs.clone(),
                    },
                );
                t
            }
            Type::Error => {
                for a in args {
                    self.expr(a, None);
                }
                Type::Error
            }
            other => {
                let shown = self.show(other);
                for a in args {
                    self.expr(a, None);
                }
                self.err(
                    e.span,
                    "E0409",
                    ras_i18n::trf!(
                        "`{shown}` は `new` で作成できません",
                        "`{shown}` cannot be created with `new`"
                    ),
                );
                Type::Error
            }
        }
    }

    // ------------------------------------------------------------------ forms (spec §14.11.9)
}
