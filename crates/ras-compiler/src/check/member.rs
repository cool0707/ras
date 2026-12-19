//! Member access: of names, classes, extensions, the host's objects and unions.

use super::*;

impl Checker<'_> {
    pub(super) fn name_access(&mut self, e: &Expr, id: &Ident) -> Access {
        if let Some((local, crossed)) = self.lookup_local(&id.text) {
            self.fx.locals[local].used = true;
            if !crossed.is_empty() {
                self.capture(local, &crossed, e.span);
            }
            self.set_res(e.id, Res::Local(local));
            return Access::Value(self.local_ty(local));
        }
        match self.lookup_sym(&id.text) {
            Some(Sym::Var(v)) => {
                let ty = self.var_type(v, e.span);
                let owner = self.prog.vars[v].module;
                // Constants may also be read from arrow functions (they are copied when a closure is created).
                let in_own_main = self.fx.is_toplevel
                    && owner == self.module
                    && (self.current_lambda().is_none() || self.prog.vars[v].is_const);
                if !in_own_main {
                    self.prog.vars[v].used_outside_main = true;
                }
                if !self.fx.var_refs.contains(&v) {
                    self.fx.var_refs.push(v);
                }
                if self.prog.vars[v].declared {
                    let host = self.prog.vars[v].vba_name().to_string();
                    self.lint_host_global(e, &host, &id.text);
                }
                self.set_res(e.id, Res::Global(v));
                Access::Value(ty)
            }
            // A property of a module (`get total()` / `set total(v)`, spec §3.6).
            Some(Sym::Fn(f)) if self.prog.fns[f].accessor.is_some() => {
                let (get, set) = self.accessors(f);
                self.property_access(e, get, set, HashMap::new(), Recv::None, e.span)
            }
            Some(Sym::Fn(f)) => {
                self.set_res(e.id, Res::Fn(f));
                if matches!(self.prog.fns[f].kind, FnKind::Host { .. }) {
                    let host = self.prog.fns[f].vba_name().to_string();
                    self.lint_host_global(e, &host, &id.text);
                }
                Access::Func {
                    f,
                    env: HashMap::new(),
                    recv: Recv::None,
                }
            }
            Some(Sym::Class(c)) => {
                self.set_res(e.id, Res::Class(c));
                Access::Value(Type::Ns(NsRef::Class(c)))
            }
            Some(Sym::Enum(en)) => {
                self.set_res(e.id, Res::Enum(en));
                Access::Value(Type::Ns(NsRef::Enum(en)))
            }
            Some(Sym::EnumMember(en, i)) => {
                self.set_res(e.id, Res::EnumMember(en, i));
                Access::Value(Type::Enum(en))
            }
            Some(Sym::Module(m)) => {
                self.set_res(e.id, Res::Module(m));
                Access::Value(Type::Ns(NsRef::Module(m)))
            }
            Some(Sym::Namespace(n)) => {
                self.set_res(e.id, Res::Namespace(n.clone()));
                Access::Value(Type::Ns(NsRef::Host(n)))
            }
            Some(Sym::Struct(_) | Sym::Alias(_)) => {
                self.err(
                    e.span,
                    "E0370",
                    ras_i18n::trf!(
                        "`{}` は型です。値として使うことはできません",
                        "`{}` is a type and cannot be used as a value",
                        id.text
                    ),
                );
                Access::Error
            }
            None => {
                if self.prog.namespaces.contains_key(&id.text) {
                    self.set_res(e.id, Res::Namespace(id.text.clone()));
                    return Access::Value(Type::Ns(NsRef::Host(id.text.clone())));
                }
                if let Some(ns) = intrinsics::BUILTIN_NAMESPACES
                    .iter()
                    .find(|n| **n == id.text)
                {
                    self.set_res(e.id, Res::Builtin(ns));
                    return Access::Value(Type::Ns(NsRef::Builtin(ns)));
                }
                if let Some(i) = intrinsics::global_fn(&id.text) {
                    self.set_res(e.id, Res::Intrinsic(i));
                    return Access::Intrinsic(i);
                }
                // VBA does not distinguish case: `Cells` is the bundled `cells`.
                if let Some(js) = self
                    .prog
                    .host_global_names
                    .get(&id.text.to_lowercase())
                    .cloned()
                {
                    if js != id.text && self.lookup_sym(&js).is_some_and(|s| self.is_host_sym(&s)) {
                        self.warn_host_case(id, &js);
                        return self.name_access(
                            e,
                            &Ident {
                                text: js,
                                span: id.span,
                            },
                        );
                    }
                }
                if id.text == "Error" {
                    self.err(
                        e.span,
                        "E0201",
                        ras_i18n::tr!(
                            "`Error` は `throw new Error(\"...\")` の形で使ってください",
                            "Use `Error` in the form `throw new Error(\"...\")`"
                        ),
                    );
                } else if !id.text.is_empty() {
                    self.err(
                        e.span,
                        "E0201",
                        ras_i18n::trf!(
                            "名前 `{}` が見つかりません",
                            "Cannot find the name `{}`",
                            id.text
                        ),
                    );
                }
                Access::Error
            }
        }
    }

    /// The accessors of the property `f` belongs to that this module can use: those of a class
    /// (their visibility is checked by the caller), those of its own module and the exported
    /// ones of another module.
    pub(super) fn accessors(&self, f: FnId) -> (Option<FnId>, Option<FnId>) {
        let (get, set) = self.prog.accessor_pair(f);
        let visible = |g: &FnId| {
            let d = &self.prog.fns[*g];
            d.accessor.is_none() || d.module == self.module || d.exported
        };
        (get.filter(visible), set.filter(visible))
    }

    /// A property made of a getter and / or a setter (spec §3.6). Without parameters it is a
    /// value; with parameters it is called (`item("k")`) and assigned to as a call
    /// (`item("k") = v`): `call` picks the accessor.
    pub(super) fn property_access(
        &mut self,
        e: &Expr,
        get: Option<FnId>,
        set: Option<FnId>,
        env: HashMap<String, Type>,
        recv: Recv,
        span: Span,
    ) -> Access {
        self.set_res(e.id, Res::Property { get, set });
        let Some(first) = get.or(set) else {
            return Access::Error;
        };
        let indexed = get.is_some_and(|g| !self.prog.fns[g].params.is_empty())
            || set.is_some_and(|s| self.prog.fns[s].params.len() > 1);
        if indexed {
            return Access::Func {
                f: first,
                env,
                recv,
            };
        }
        for f in [get, set].into_iter().flatten() {
            if !self.fx.calls.contains(&f) {
                self.fx.calls.push(f);
            }
        }
        let ty = match (get, set) {
            (Some(g), _) => self.fn_ret(g, span).subst(&env),
            (None, Some(s)) => self.prog.fns[s]
                .params
                .last()
                .map(|p| p.ty.subst(&env))
                .unwrap_or(Type::Error),
            _ => Type::Error,
        };
        Access::Value(ty)
    }

    /// Reading a property that only has a setter (`E0326`). Not for the target of `x = v`.
    pub(super) fn check_readable(&mut self, e: &Expr, name: &str) {
        if matches!(self.fx.write_target, Some((id, _)) if id == e.id) {
            return;
        }
        if let Some(Res::Property {
            get: None,
            set: Some(_),
        }) = self.info().res.get(&e.id)
        {
            self.err(
                e.span,
                "E0326",
                ras_i18n::trf!(
                    "`{name}` には getter がないため、値を読み取れません",
                    "`{name}` has no getter, so its value cannot be read"
                ),
            );
        }
    }

    pub(super) fn is_host_sym(&self, s: &Sym) -> bool {
        match s {
            Sym::Var(v) => self.prog.vars[*v].declared,
            Sym::Fn(f) => matches!(self.prog.fns[*f].kind, FnKind::Host { .. }),
            _ => false,
        }
    }

    /// A bundled host name written with another casing (usually the type library's `Cells`).
    /// Whether the controls on the sheets are known (the project's workbook was read): a member
    /// a sheet does not have is then an error, not a late-bound call (spec §12.2.1).
    pub(super) fn knows_document_members(&self, _module: ModuleId) -> bool {
        self.prog.context.sheet_controls_known
    }

    pub(super) fn warn_host_case(&mut self, written: &Ident, js: &str) {
        self.warn(written.span, "W0304", ras_i18n::trf!("`{}` は RAS では `{js}` と書きます（Excel / VBA のメンバーは camelCase で参照します）", "`{}` is written `{js}` in RAS (Excel / VBA members are referred to in camelCase)", written.text));
        self.prog.fixes.push(crate::diag::Fix {
            module: self.module,
            span: written.span,
            replacement: js.to_string(),
            code: "W0304",
        });
    }

    /// The RAS name of the member of host class `c` that VBA would find for `name` (ignoring case).
    pub(super) fn host_member_ci(&self, c: ClassId, name: &str) -> Option<String> {
        let def = &self.prog.classes[c];
        if def.kind != ClassKind::Host {
            return None;
        }
        let hit =
            |n: &str, host: &str| n.eq_ignore_ascii_case(name) || host.eq_ignore_ascii_case(name);
        if let Some(f) = def.fields.iter().find(|f| hit(&f.name, f.vba_name())) {
            return Some(f.name.clone());
        }
        if let Some(&m) = def
            .methods
            .iter()
            .find(|&&m| hit(&self.prog.fns[m].name, self.prog.fns[m].vba_name()))
        {
            return Some(self.prog.fns[m].name.clone());
        }
        def.extends.iter().find_map(|b| match b {
            Type::Class(b, _) => self.host_member_ci(*b, name),
            _ => None,
        })
    }

    /// Lint rules 9 and 10 of spec §6. `name` is the type library's spelling, `shown` the one in the source.
    pub(super) fn lint_host_global(&mut self, e: &Expr, name: &str, shown: &str) {
        let shown = self
            .prog
            .host_global_names
            .get(&shown.to_lowercase())
            .cloned()
            .unwrap_or_else(|| shown.to_string());
        match name {
            "Range" | "Cells" | "Rows" | "Columns" | "ActiveSheet" | "ActiveCell"
            | "ActiveWorkbook" => {
                if self.fx.qualify_depth > 0 && matches!(name, "Range" | "Cells") {
                    self.info().auto_qualified.insert(e.id);
                } else {
                    self.warn(e.span, "W0401", ras_i18n::trf!("修飾されていない `{shown}` はアクティブなシート／ブックに依存します。`ws.{shown}` のようにシートを明示してください", "An unqualified `{shown}` depends on the active sheet / workbook. Name the sheet explicitly, as in `ws.{shown}`."));
                }
            }
            "Selection" => self.diag(
                Severity::Info,
                e.span,
                "I0402",
                ras_i18n::trf!(
                    "`{shown}` への依存は遅く不安定です。対象の Range を直接操作してください",
                    "Relying on `{shown}` is slow and fragile. Work on the target Range directly."
                ),
            ),
            _ => {}
        }
    }

    pub(super) fn class_member(
        &mut self,
        e: &Expr,
        c: ClassId,
        targs: &[Type],
        name: &Ident,
        static_access: bool,
    ) -> Option<Access> {
        let env = self.prog.class_env(c, targs);
        if let Some((owner, idx)) = self.prog.find_field(c, &name.text) {
            let field = self.prog.classes[owner].fields[idx].clone();
            if field.is_static == static_access {
                if field.vis != Visibility::Public && self.fx.class != Some(owner) {
                    self.err(
                        name.span,
                        "E0392",
                        ras_i18n::trf!(
                            "`{}` は private なのでクラスの外からは参照できません",
                            "`{}` is private and cannot be accessed outside the class",
                            name.text
                        ),
                    );
                }
                self.set_res(e.id, Res::Field(owner, idx));
                let ty = if field.ty == Type::Void {
                    // A form's `export let` without a type annotation (spec §14.11.2): the type
                    // of the variable, inferred from its initializer.
                    let var = self.prog.form_module_of(owner).and_then(|m| {
                        let vars = &self.prog.modules[m].vars;
                        vars.iter()
                            .copied()
                            .find(|&v| self.prog.vars[v].name == field.name)
                    });
                    match var {
                        Some(v) => {
                            let ty = self.var_type(v, name.span);
                            self.prog.classes[owner].fields[idx].ty = ty.clone();
                            ty
                        }
                        // A class field typed by its initializer, not checked yet.
                        None if field.init.is_some()
                            && self.prog.classes[owner].kind == ClassKind::Class =>
                        {
                            self.check_class_field(owner, idx);
                            self.prog.classes[owner].fields[idx].ty.subst(&env)
                        }
                        None => Type::Error,
                    }
                } else {
                    field.ty.subst(&env)
                };
                return Some(Access::Value(ty));
            }
        }
        let methods = self.prog.find_methods(c, &name.text);
        let mut getter = None;
        let mut setter = None;
        for &m in &methods {
            let def = &self.prog.fns[m];
            let (is_static, kind) = match def.kind {
                FnKind::Method { is_static, .. } => (is_static, 0),
                FnKind::Getter { is_static, .. } => (is_static, 1),
                FnKind::Setter { is_static, .. } => (is_static, 2),
                // An exported function or accessor of a form's (a sheet's) file.
                _ => (
                    false,
                    match def.accessor {
                        Some(ast::AccessorKind::Get) => 1,
                        Some(ast::AccessorKind::Set) => 2,
                        None => 0,
                    },
                ),
            };
            if is_static != static_access {
                continue;
            }
            if def.vis != Visibility::Public && self.fx.class != Some(c) {
                self.err(
                    name.span,
                    "E0392",
                    ras_i18n::trf!(
                        "`{}` は private なのでクラスの外からは参照できません",
                        "`{}` is private and cannot be accessed outside the class",
                        name.text
                    ),
                );
            }
            match kind {
                1 => getter = Some(m),
                2 => setter = Some(m),
                _ => {
                    self.set_res(e.id, Res::Method(m));
                    let recv = if static_access {
                        Recv::None
                    } else {
                        Recv::Instance
                    };
                    return Some(Access::Func { f: m, env, recv });
                }
            }
        }
        if getter.is_some() || setter.is_some() {
            let recv = if static_access {
                Recv::None
            } else {
                Recv::Instance
            };
            return Some(self.property_access(e, getter, setter, env, recv, name.span));
        }
        None
    }

    /// Finds the best extension method `name` applicable to a receiver of type `recv` (spec §3.2.3).
    pub(super) fn find_ext(
        &mut self,
        recv: &Type,
        name: &Ident,
    ) -> Option<(FnId, HashMap<String, Type>)> {
        let own: Vec<FnId> = self.prog.modules[self.module]
            .ext_methods
            .iter()
            .copied()
            .filter(|&f| self.prog.fns[f].name == name.text)
            .collect();
        // The module's own and imported extension methods hide those of the bundled
        // libraries (spec §3.2.4).
        if let Some(found) = self.best_ext(own, recv, name) {
            return Some(found);
        }
        let bundled: Vec<FnId> = self
            .prog
            .bundled_ext
            .iter()
            .copied()
            .filter(|&f| self.prog.fns[f].name == name.text)
            .collect();
        self.best_ext(bundled, recv, name)
    }

    pub(super) fn best_ext(
        &mut self,
        candidates: Vec<FnId>,
        recv: &Type,
        name: &Ident,
    ) -> Option<(FnId, HashMap<String, Type>)> {
        let mut best: Vec<(u8, FnId, HashMap<String, Type>)> = Vec::new();
        for f in candidates {
            let def = &self.prog.fns[f];
            let Some(p0) = def.params.first() else {
                continue;
            };
            let mut env = HashMap::new();
            self.unify(&p0.ty, recv, &mut env, &def.type_params);
            let want = p0.ty.subst(&env);
            let score = if want == *recv {
                if def.type_params.is_empty() {
                    0
                } else {
                    1
                }
            } else if self.assignable(recv, &want) && !matches!(want, Type::Param(_)) {
                2
            } else {
                continue;
            };
            best.push((score, f, env));
        }
        best.sort_by_key(|b| b.0);
        match best.len() {
            0 => None,
            1 => best.pop().map(|(_, f, env)| (f, env)),
            _ => {
                if best[0].0 == best[1].0 {
                    self.err(
                        name.span,
                        "E0393",
                        ras_i18n::trf!(
                            "拡張メソッド `{}` の候補が複数あり、どれを呼ぶか決められません",
                            "The extension method `{}` has several candidates, so it is ambiguous which one to call",
                            name.text
                        ),
                    );
                }
                let (_, f, env) = best.swap_remove(0);
                Some((f, env))
            }
        }
    }

    pub(super) fn ext_access(&mut self, e: &Expr, recv: &Type, name: &Ident) -> Option<Access> {
        let (f, env) = self.find_ext(recv, name)?;
        self.set_res(e.id, Res::ExtMethod(f));
        Some(Access::Func {
            f,
            env,
            recv: Recv::Extension,
        })
    }

    pub(super) fn member_access(
        &mut self,
        e: &Expr,
        object: &Expr,
        ot: &Type,
        name: &Ident,
    ) -> Access {
        if name.text.is_empty() {
            return Access::Error;
        }
        match ot {
            Type::Error => Access::Error,
            Type::Ns(NsRef::Module(m)) => {
                match self.prog.modules[*m].exports.get(&name.text).cloned() {
                    Some(Sym::Fn(f)) if self.prog.fns[f].accessor.is_some() => {
                        let (get, set) = self.accessors(f);
                        self.property_access(e, get, set, HashMap::new(), Recv::None, name.span)
                    }
                    Some(Sym::Fn(f)) => {
                        self.set_res(e.id, Res::Fn(f));
                        Access::Func {
                            f,
                            env: HashMap::new(),
                            recv: Recv::None,
                        }
                    }
                    Some(Sym::Var(v)) => {
                        let ty = self.var_type(v, e.span);
                        self.prog.vars[v].used_outside_main = true;
                        self.set_res(e.id, Res::Global(v));
                        Access::Value(ty)
                    }
                    Some(Sym::Class(c)) => {
                        self.set_res(e.id, Res::Class(c));
                        Access::Value(Type::Ns(NsRef::Class(c)))
                    }
                    Some(Sym::Enum(en)) => {
                        self.set_res(e.id, Res::Enum(en));
                        Access::Value(Type::Ns(NsRef::Enum(en)))
                    }
                    _ => {
                        let key = self.prog.modules[*m].key.clone();
                        self.err(
                            name.span,
                            "E0123",
                            ras_i18n::trf!(
                                "モジュール `{key}` に `export` された `{}` はありません",
                                "Module `{key}` has no exported `{}`",
                                name.text
                            ),
                        );
                        Access::Error
                    }
                }
            }
            Type::Ns(NsRef::Host(ns)) => {
                let excel_intr = match name.text.as_str() {
                    "match" => Some(Intr::ExcelMatch),
                    "errorToNull" => Some(Intr::ExcelErrorToNull),
                    _ => None,
                };
                if let (true, Some(intr)) = (ns == "Excel", excel_intr) {
                    self.set_res(e.id, Res::Intrinsic(intr));
                    return Access::Intrinsic(intr);
                }
                match self
                    .prog
                    .namespaces
                    .get(ns)
                    .and_then(|n| n.get(&name.text))
                    .cloned()
                {
                    Some(Sym::Class(c)) => {
                        self.set_res(e.id, Res::Class(c));
                        Access::Value(Type::Ns(NsRef::Class(c)))
                    }
                    Some(Sym::Enum(en)) => {
                        self.set_res(e.id, Res::Enum(en));
                        Access::Value(Type::Ns(NsRef::Enum(en)))
                    }
                    Some(Sym::Fn(f)) => {
                        self.set_res(e.id, Res::Fn(f));
                        Access::Func {
                            f,
                            env: HashMap::new(),
                            recv: Recv::None,
                        }
                    }
                    Some(Sym::Var(v)) => {
                        self.set_res(e.id, Res::Global(v));
                        Access::Value(self.prog.vars[v].ty.clone())
                    }
                    _ => {
                        let js = crate::names::js_name(&name.text);
                        if js != name.text
                            && matches!(
                                self.prog.namespaces.get(ns).and_then(|n| n.get(&js)),
                                Some(Sym::Fn(_) | Sym::Var(_))
                            )
                        {
                            self.warn_host_case(name, &js);
                            return self.member_access(
                                e,
                                object,
                                ot,
                                &Ident {
                                    text: js,
                                    span: name.span,
                                },
                            );
                        }
                        self.err(
                            name.span,
                            "E0202",
                            ras_i18n::trf!(
                                "名前空間 `{ns}` に `{}` はありません",
                                "Namespace `{ns}` has no `{}`",
                                name.text
                            ),
                        );
                        Access::Error
                    }
                }
            }
            Type::Ns(NsRef::Enum(en)) => match self.prog.enums[*en]
                .members
                .iter()
                .position(|m| m.name == name.text)
            {
                Some(i) => {
                    self.set_res(e.id, Res::EnumMember(*en, i));
                    Access::Value(Type::Enum(*en))
                }
                None => {
                    let ename = self.prog.enums[*en].name.clone();
                    self.err(
                        name.span,
                        "E0202",
                        ras_i18n::trf!(
                            "列挙型 `{ename}` に `{}` はありません",
                            "Enum `{ename}` has no `{}`",
                            name.text
                        ),
                    );
                    Access::Error
                }
            },
            Type::Ns(NsRef::Class(c)) => match self.class_member(e, *c, &[], name, true) {
                Some(a) => a,
                None => {
                    let cname = self.prog.classes[*c].name.clone();
                    self.err(
                        name.span,
                        "E0202",
                        ras_i18n::trf!(
                            "クラス `{cname}` に static メンバー `{}` はありません",
                            "Class `{cname}` has no static member `{}`",
                            name.text
                        ),
                    );
                    Access::Error
                }
            },
            Type::Ns(NsRef::Builtin(ns)) => match intrinsics::builtin_ns_member(ns, &name.text) {
                Some(i) => {
                    self.set_res(e.id, Res::Intrinsic(i));
                    Access::Intrinsic(i)
                }
                None => {
                    self.err(
                        name.span,
                        "E0202",
                        ras_i18n::trf!(
                            "`{ns}` に `{}` はありません",
                            "`{ns}` has no `{}`",
                            name.text
                        ),
                    );
                    Access::Error
                }
            },
            Type::Class(c, targs) => {
                // 1. members of the type win over extension methods (spec §3.2.3 rule 1)
                if let Some(a) = self.class_member(e, *c, targs, name, false) {
                    return a;
                }
                if let Some(a) = self.ext_access(e, ot, name) {
                    return a;
                }
                if let Some(i) = intrinsics::host_member(self.prog, ot, &name.text) {
                    self.set_res(e.id, Res::Intrinsic(i));
                    return Access::Intrinsic(i);
                }
                // Array-style methods of host collections (spec §4.4).
                if self.prog.collection_elem(ot).is_some() {
                    if let Some(i) = intrinsics::collection_member(&name.text) {
                        self.set_res(e.id, Res::Intrinsic(i));
                        return Access::Intrinsic(i);
                    }
                }
                if let Some(js) = self
                    .host_member_ci(*c, &name.text)
                    .filter(|js| *js != name.text)
                {
                    self.warn_host_case(name, &js);
                    return self.member_access(
                        e,
                        object,
                        ot,
                        &Ident {
                            text: js,
                            span: name.span,
                        },
                    );
                }
                let def = &self.prog.classes[*c];
                // A form's members are all known: its controls, the UserForm members, its exports.
                let object = self.prog.modules[def.module]
                    .form
                    .as_ref()
                    .filter(|f| f.class == Some(*c))
                    .map(|f| f.kind);
                if object == Some(ObjectKind::Form) {
                    let shown = self.prog.class_display(*c);
                    self.err(name.span, "E0202", ras_i18n::trf!("フォーム `{shown}` にコントロールやメンバー `{}` はありません（コントロールは forms/{shown}.form.json に、公開する関数は export して書きます）", "Form `{shown}` has no control or member `{}` (controls go in forms/{shown}.form.json; write public functions with `export`)", name.text));
                    Access::Error
                } else if object.is_some() && self.knows_document_members(def.module) {
                    // A sheet's members are all known too: those of the worksheet, the controls
                    // on it and the exports of its file (spec §12.2).
                    let shown = self.prog.class_display(*c);
                    let what = if object == Some(ObjectKind::Workbook) {
                        ras_i18n::tr!("ブック", "The workbook").to_string()
                    } else {
                        ras_i18n::trf!("シート `{shown}` ", "The sheet `{shown}`")
                    };
                    self.err(name.span, "E0202", ras_i18n::trf!("{what}にメンバーやコントロール `{}` はありません（公開する関数は objects/{shown}.ras に export して書きます。Excel で足したコントロールは、ブックを保存すると使えます）", "{what} has no member or control `{}` (write public functions with `export` in objects/{shown}.ras; controls added in Excel become available once the workbook is saved)", name.text));
                    Access::Error
                } else if def.kind == ClassKind::Host {
                    let shown = self.prog.class_display(*c);
                    self.warn(name.span, "W0301", ras_i18n::trf!("`{shown}` の型定義に `{}` はありません。遅延バインディングとして扱います", "The type definitions of `{shown}` have no `{}`; it is treated as late-bound", name.text));
                    self.set_res(e.id, Res::Dynamic);
                    Access::Dynamic
                } else {
                    let shown = self.prog.class_display(*c);
                    self.err(
                        name.span,
                        "E0202",
                        ras_i18n::trf!(
                            "`{shown}` にメンバー `{}` はありません",
                            "`{shown}` has no member `{}`",
                            name.text
                        ),
                    );
                    Access::Error
                }
            }
            Type::Union(members) => self.union_member_access(e, object, ot, members, name),
            Type::Struct(s) => match self.prog.structs[*s]
                .fields
                .iter()
                .find(|f| f.0 == name.text)
                .map(|f| f.1.clone())
            {
                Some(ty) => {
                    self.set_res(e.id, Res::Dynamic);
                    Access::Value(ty)
                }
                None => {
                    self.err(
                        name.span,
                        "E0202",
                        ras_i18n::trf!(
                            "構造体にフィールド `{}` はありません",
                            "The struct has no field `{}`",
                            name.text
                        ),
                    );
                    Access::Error
                }
            },
            Type::Any | Type::CellValue | Type::Object => {
                // spec §3.2.3 rule 5
                let has_ext = self.prog.modules[self.module]
                    .ext_methods
                    .iter()
                    .any(|&f| self.prog.fns[f].name == name.text);
                if has_ext {
                    self.warn(name.span, "W0302", ras_i18n::trf!("レシーバが `{}` 型のため、拡張メソッド `{}` は使われず遅延バインディングの呼び出しになります", "The receiver has type `{}`, so the extension method `{}` is not used and the call is late-bound", self.show(ot), name.text));
                } else if !matches!(ot, Type::Object)
                    && name.text != "toString"
                    && intrinsics::string_member(&name.text).is_some()
                {
                    // `strConv(s, vbNarrow).trim()`: `Trim` of a Variant is no member of anything
                    // (run-time error 424); the string member needs a `string`.
                    self.warn(name.span, "W0307", ras_i18n::trf!("`{0}` 型の値の `{1}` は、文字列のメソッドではなく遅延バインディングの呼び出しになります（値が文字列なら実行時エラー 424）。文字列なら `(… as string).{1}` と書いてください", "`{1}` on a value of type `{0}` is a late-bound call, not the string method (run-time error 424 when the value is a string). If it is a string, write `(… as string).{1}`", self.show(ot), name.text));
                }
                self.set_res(e.id, Res::Dynamic);
                Access::Dynamic
            }
            Type::Param(p) => {
                if let Constraint::Type(Type::Class(c, targs)) = self.constraint_of(p) {
                    if let Some(a) = self.class_member(e, c, &targs, name, false) {
                        return a;
                    }
                }
                if let Some(a) = self.ext_access(e, ot, name) {
                    return a;
                }
                self.err(name.span, "E0202", ras_i18n::trf!("型パラメータ `{p}` にメンバー `{}` はありません（`{p} extends インターフェイス` で制約を付けてください）", "The type parameter `{p}` has no member `{}` (add a constraint with `{p} extends SomeInterface`)", name.text));
                Access::Error
            }
            _ => {
                // user extension methods take priority over built-in members (spec §3.2.4)
                let builtin = match ot {
                    // `controls.on("Click", …)` on an array of objects (spec §12.2.3).
                    Type::Array(_)
                        if ot.dims() == 1
                            && intrinsics::EVENT_MEMBERS.contains(&name.text.as_str())
                            && matches!(ot.elem(), Some(Type::Class(..))) =>
                    {
                        Some(Intr::EventOn)
                    }
                    Type::Array(_) => intrinsics::array_member(&name.text, ot.dims()),
                    Type::Str => intrinsics::string_member(&name.text),
                    Type::Map(..) => intrinsics::map_member(&name.text),
                    Type::Bool => intrinsics::member(intrinsics::BOOL_MEMBERS, &name.text),
                    Type::Date => intrinsics::member(intrinsics::DATE_MEMBERS, &name.text),
                    t if t.is_numeric() => {
                        intrinsics::member(intrinsics::NUMBER_MEMBERS, &name.text)
                    }
                    _ => None,
                };
                if let Some(a) = self.ext_access(e, ot, name) {
                    if builtin.is_some() {
                        self.warn(name.span, "W0303", ras_i18n::trf!("ユーザー定義の拡張メソッド `{}` が標準ライブラリの同名メソッドより優先されます", "The user-defined extension method `{}` takes precedence over the standard library method of the same name", name.text));
                    }
                    return a;
                }
                match builtin {
                    Some(i) => {
                        self.set_res(e.id, Res::Intrinsic(i));
                        let _ = object;
                        Access::Intrinsic(i)
                    }
                    None => {
                        self.err(
                            name.span,
                            "E0202",
                            ras_i18n::trf!(
                                "`{}` にメンバー `{}` はありません",
                                "`{}` has no member `{}`",
                                self.show(ot),
                                name.text
                            ),
                        );
                        Access::Error
                    }
                }
            }
        }
    }

    /// Instance member `name` of a class (or host interface), without reporting anything.
    pub(super) fn lookup_instance_member(
        &mut self,
        c: ClassId,
        targs: &[Type],
        name: &str,
    ) -> Option<UnionMember> {
        let env = self.prog.class_env(c, targs);
        if let Some((owner, idx)) = self.prog.find_field(c, name) {
            let field = &self.prog.classes[owner].fields[idx];
            if !field.is_static {
                let ty = if field.ty == Type::Void {
                    Type::Error
                } else {
                    field.ty.subst(&env)
                };
                return Some(UnionMember::Value {
                    res: Res::Field(owner, idx),
                    ty,
                    writable: !field.readonly,
                    owner,
                    public: field.vis == Visibility::Public,
                });
            }
        }
        let mut getter = None;
        let mut setter = None;
        for m in self.prog.find_methods(c, name) {
            let def = &self.prog.fns[m];
            let public = def.vis == Visibility::Public;
            match def.kind {
                FnKind::Getter {
                    is_static: false, ..
                } => getter = Some(m),
                FnKind::Setter {
                    is_static: false, ..
                } => setter = Some(m),
                FnKind::Method {
                    is_static: true, ..
                }
                | FnKind::Getter { .. }
                | FnKind::Setter { .. } => {}
                _ if def.accessor == Some(ast::AccessorKind::Get) => getter = Some(m),
                _ if def.accessor == Some(ast::AccessorKind::Set) => setter = Some(m),
                _ => {
                    return Some(UnionMember::Method {
                        f: m,
                        env,
                        owner: c,
                        public,
                    })
                }
            }
        }
        let f = getter.or(setter)?;
        let public = self.prog.fns[f].vis == Visibility::Public;
        let ty = match (getter, setter) {
            (Some(g), _) => self.fn_ret(g, Span::default()).subst(&env),
            (None, Some(st)) => self.prog.fns[st]
                .params
                .last()
                .map(|p| p.ty.subst(&env))
                .unwrap_or(Type::Error),
            _ => Type::Error,
        };
        // A property with parameters is not a value: not reachable through a union.
        if [getter, setter]
            .into_iter()
            .flatten()
            .any(|g| !self.prog.fns[g].index_params().is_empty())
        {
            return None;
        }
        Some(UnionMember::Value {
            res: Res::Property {
                get: getter,
                set: setter,
            },
            ty,
            writable: setter.is_some(),
            owner: c,
            public,
        })
    }

    /// `x.name` where `x` is a union: a member that every member type has (spec §2.6.3).
    pub(super) fn union_member_access(
        &mut self,
        e: &Expr,
        object: &Expr,
        ot: &Type,
        members: &[Type],
        name: &Ident,
    ) -> Access {
        let shown = self.show(ot);
        let classes: Vec<(ClassId, Vec<Type>)> = members
            .iter()
            .filter_map(|m| match m {
                Type::Class(c, args) => Some((*c, args.clone())),
                _ => None,
            })
            .collect();
        if classes.len() != members.len() {
            if let Some(a) = self.ext_access(e, ot, name) {
                return a;
            }
            self.err(name.span, "E0202", ras_i18n::trf!("ユニオン型 `{shown}` のメンバー `{}` は参照できません。`instanceof` / `typeof` で型を絞り込んでください", "The member `{}` of the union type `{shown}` cannot be accessed. Narrow the type with `instanceof` / `typeof`.", name.text));
            return Access::Error;
        }
        let mut found = Vec::new();
        let mut missing = Vec::new();
        for (c, targs) in &classes {
            match self.lookup_instance_member(*c, targs, &name.text) {
                Some(m) => found.push(m),
                None => missing.push(*c),
            }
        }
        if !missing.is_empty() {
            if let Some(a) = self.ext_access(e, ot, name) {
                return a;
            }
            // VBA spelling of a host member (`s.Name`).
            let js = classes
                .iter()
                .find_map(|(c, _)| self.host_member_ci(*c, &name.text))
                .filter(|js| *js != name.text);
            if let Some(js) = js {
                self.warn_host_case(name, &js);
                return self.member_access(
                    e,
                    object,
                    ot,
                    &Ident {
                        text: js,
                        span: name.span,
                    },
                );
            }
            let names: Vec<String> = missing
                .iter()
                .map(|c| self.prog.class_display(*c))
                .collect();
            let hosts_only = missing.iter().all(|c| {
                let d = &self.prog.classes[*c];
                d.kind == ClassKind::Host
                    && !self.prog.modules[d.module]
                        .form
                        .as_ref()
                        .is_some_and(|f| f.class == Some(*c))
            });
            if hosts_only && found.is_empty() {
                self.warn(
                    name.span,
                    "W0301",
                    ras_i18n::trf!(
                        "`{}` の型定義に `{}` はありません。遅延バインディングとして扱います",
                        "The type definitions of `{}` have no `{}`; it is treated as late-bound",
                        names.join("` / `"),
                        name.text
                    ),
                );
                self.set_res(e.id, Res::Dynamic);
                return Access::Dynamic;
            }
            if hosts_only {
                // `activeSheet.cells(1, 1)`: typed by the members that have it, called by late binding.
                self.warn(
                    name.span,
                    "W0305",
                    ras_i18n::trf!("`{}` は `{}` にないため、値が `{}` のときは実行時エラーになります（ユニオン型 `{shown}` のうち一部の型のメンバーです。`instanceof` で型を絞り込んでください）", "`{}` is not a member of `{}`, so a run-time error occurs when the value is `{}` (it is a member of only some types of the union type `{shown}`; narrow the type with `instanceof`)", name.text, names.join("` / `"), names.join("` / `")),
                );
            } else {
                self.err(
                name.span,
                "E0202",
                    ras_i18n::trf!("`{}` に `{}` はありません（ユニオン型 `{shown}` では、すべての型に共通するメンバーだけを参照できます。`instanceof` で型を絞り込んでください）", "`{}` has no `{}` (on the union type `{shown}` only members common to all its types can be accessed; narrow the type with `instanceof`)", names.join("` / `"), name.text),
                );
                return Access::Error;
            }
        }
        for m in &found {
            let (owner, public) = match m {
                UnionMember::Value { owner, public, .. }
                | UnionMember::Method { owner, public, .. } => (*owner, *public),
            };
            if !public && self.fx.class != Some(owner) {
                self.err(
                    name.span,
                    "E0392",
                    ras_i18n::trf!(
                        "`{}` は private なのでクラスの外からは参照できません",
                        "`{}` is private and cannot be accessed outside the class",
                        name.text
                    ),
                );
                return Access::Error;
            }
        }
        if found.iter().all(|m| matches!(m, UnionMember::Value { .. })) {
            let mut res = None;
            let mut tys = Vec::new();
            let mut writable = true;
            for m in found {
                if let UnionMember::Value {
                    res: r,
                    ty,
                    writable: w,
                    ..
                } = m
                {
                    res.get_or_insert(r);
                    tys.push(ty);
                    writable &= w;
                }
            }
            let same = tys.windows(2).all(|w| w[0] == w[1]).then(|| tys[0].clone());
            let ty = match &same {
                Some(t) => t.clone(),
                None if tys
                    .iter()
                    .any(|t| matches!(t, Type::Void | Type::Ns(_)) || t.has_struct()) =>
                {
                    self.err(name.span, "E0202", ras_i18n::trf!("`{}` の型が型ごとに異なるため、ユニオン型 `{shown}` からは参照できません", "The type of `{}` differs between the types, so it cannot be accessed on the union type `{shown}`", name.text));
                    return Access::Error;
                }
                None => Type::union(tys),
            };
            self.set_res(e.id, res.unwrap());
            self.fx.union_props.insert(e.id, (writable, same));
            return Access::Value(ty);
        }
        if found
            .iter()
            .all(|m| matches!(m, UnionMember::Method { .. }))
        {
            let mut methods: Vec<(FnId, HashMap<String, Type>)> = found
                .into_iter()
                .filter_map(|m| match m {
                    UnionMember::Method { f, env, .. } => Some((f, env)),
                    _ => None,
                })
                .collect();
            if methods
                .iter()
                .any(|(f, _)| !self.prog.fns[*f].type_params.is_empty())
            {
                self.err(name.span, "E0202", ras_i18n::trf!("ジェネリックなメソッド `{}` はユニオン型 `{shown}` からは呼び出せません。`instanceof` で型を絞り込んでください", "The generic method `{}` cannot be called on the union type `{shown}`. Narrow the type with `instanceof`.", name.text));
                return Access::Error;
            }
            // The signature with the fewest parameters checks the call; the others are compared with it.
            let primary = methods
                .iter()
                .enumerate()
                .min_by_key(|(_, (f, _))| self.prog.fns[*f].params.len())
                .map(|(i, _)| i)
                .unwrap_or(0);
            let (f, env) = methods.remove(primary);
            self.set_res(e.id, Res::Method(f));
            self.fx.union_calls.insert(e.id, methods);
            return Access::Func {
                f,
                env,
                recv: Recv::Instance,
            };
        }
        self.err(name.span, "E0202", ras_i18n::trf!("`{}` は型によってプロパティとメソッドが異なるため、ユニオン型 `{shown}` からは参照できません", "`{}` is a property in some types and a method in others, so it cannot be accessed on the union type `{shown}`", name.text));
        Access::Error
    }

    /// Return type of a method reached through a union (the union of the members' return types).
    pub(super) fn union_call_ret(&self, callee: ExprId, ret: Type) -> Type {
        let Some(others) = self.fx.union_calls.get(&callee) else {
            return ret;
        };
        let mut rets = vec![ret];
        rets.extend(
            others
                .iter()
                .map(|(g, env)| self.prog.fns[*g].ret_ty().subst(env)),
        );
        if rets.contains(&Type::Void) {
            Type::Void
        } else {
            Type::union(rets)
        }
    }

    /// Arguments of a call through a union-typed receiver, against the methods of the other members.
    pub(super) fn check_union_call(
        &mut self,
        call: &Expr,
        callee: &Expr,
        name: &str,
        named: bool,
        args: &[Expr],
    ) {
        let Some(others) = self.fx.union_calls.get(&callee.id).cloned() else {
            return;
        };
        let primary = match self.info().res.get(&callee.id) {
            Some(Res::Method(f)) => Some(*f),
            _ => None,
        };
        for (g, env) in others {
            let d = self.prog.fns[g].clone();
            let owner = match d.kind {
                FnKind::Method { class, .. }
                | FnKind::Abstract { class }
                | FnKind::Host { class: Some(class) } => self.prog.class_display(class),
                _ => d.name.clone(),
            };
            let rest = d.params.last().is_some_and(|p| p.rest);
            let (min, max) = (d.required_params(), d.params.len());
            if args.len() < min || (args.len() > max && !rest) {
                let count = if rest {
                    ras_i18n::trf!("{min} 個以上", "at least {min}")
                } else if min == max {
                    ras_i18n::trf!("{min} 個", "{min}")
                } else {
                    ras_i18n::trf!("{min}〜{max} 個", "{min} to {max}")
                };
                self.err(call.span, "E0402", ras_i18n::trf!("`{owner}.{name}` の引数は {count}です（ユニオン型のすべての型で呼び出せる必要があります）", "`{owner}.{name}` takes {count} arguments here (it must be callable on every type of the union)"));
                continue;
            }
            if named {
                if let Some(p) = primary {
                    let pp = &self.prog.fns[p].params;
                    let same = (0..args.len()).all(|i| match (pp.get(i), d.params.get(i)) {
                        (Some(a), Some(b)) => a.name.eq_ignore_ascii_case(&b.name),
                        _ => false,
                    });
                    if !same {
                        self.err(call.span, "E0411", ras_i18n::trf!("`{owner}.{name}` とは引数の名前・順序が異なるため、名前付き引数は使えません", "The argument names or order differ from `{owner}.{name}`, so named arguments cannot be used"));
                        continue;
                    }
                }
            }
            for (i, a) in args.iter().enumerate() {
                if matches!(a.kind, ExprKind::Undefined) {
                    continue;
                }
                let Some(p) = d
                    .params
                    .get(i)
                    .or(if rest { d.params.last() } else { None })
                else {
                    continue;
                };
                let want = if p.rest && i + 1 >= d.params.len() {
                    p.ty.elem().cloned().unwrap_or(Type::Any).subst(&env)
                } else {
                    p.ty.subst(&env)
                };
                let at = self.info().ty(a.id);
                let ok = if p.mode == PassMode::ByRef {
                    at == want || want.is_any() || at.is_error()
                } else {
                    self.assignable(&at, &want)
                };
                if !ok {
                    self.err(a.span, "E0301", ras_i18n::trf!("`{owner}.{name}` の引数 `{}` には `{}` 型が必要です（`{}` は渡せません）", "The argument `{}` of `{owner}.{name}` requires type `{}` (`{}` cannot be passed)", p.name, self.show(&want), self.show(&at)));
                }
            }
        }
    }
}
