//! User forms, ranges, arguments and the `@on` handlers of events.

use super::*;

impl Checker<'_> {
    /// `new frmInput(args)`: a new instance of a form, its `constructor` called with `args`.
    pub(super) fn new_form(&mut self, e: &Expr, c: ClassId, args: &[Expr], t: Type) -> Type {
        let m = self.prog.form_module_of(c).unwrap();
        match self.prog.modules[m].form.as_ref().and_then(|f| f.ctor) {
            Some(ctor) => {
                self.check_fn_call(e, ctor, HashMap::new(), None, &[], args);
                if !self.fx.calls.contains(&ctor) {
                    self.fx.calls.push(ctor);
                }
            }
            None => {
                if !args.is_empty() {
                    let name = self.prog.class_display(c);
                    self.err(
                        e.span,
                        "E0402",
                        ras_i18n::trf!("フォーム `{name}` には `constructor` がないため、引数は渡せません（forms/{name}.ras に `function constructor(...)` を書きます）", "The form `{name}` has no `constructor`, so no arguments can be passed (write `function constructor(...)` in forms/{name}.ras)"),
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
                target: CallTarget::Ctor(c),
                type_args: Vec::new(),
            },
        );
        t
    }

    pub(super) fn form_of(&self, recv: Option<&Type>) -> Option<ModuleId> {
        match recv {
            Some(Type::Class(c, _)) => self.prog.form_module_of(*c),
            _ => None,
        }
    }

    /// `form.showModal()`: what `this.close(value)` of the form's code-behind passes.
    pub(super) fn form_show_modal(
        &mut self,
        call: &Expr,
        recv: Option<&Type>,
        args: &[Expr],
    ) -> Type {
        self.arg_count(call, args, 0, 0);
        let Some(m) = self.form_of(recv) else {
            return Type::Error;
        };
        if let Some(f) = self.prog.modules[m].form.as_mut() {
            f.modal = true;
        }
        // The type comes from the whole code-behind.
        let fns = self.prog.modules[m].fns.clone();
        let mut incomplete = false;
        for f in fns {
            if self.in_progress.contains(&f) {
                incomplete = true;
            } else {
                self.ensure_fn(f);
            }
        }
        if incomplete {
            let name = self.prog.modules[m].vba_name.clone();
            self.err(call.span, "E0634", ras_i18n::trf!("フォーム `{name}` のコードビハインドの中では、同じフォームの `showModal()` の戻り値の型を決められません（`this.close(...)` を調べ終わっていないため）。別のモジュールの関数から呼んでください", "Inside the code-behind of the form `{name}`, the return type of the same form's `showModal()` cannot be determined (its `this.close(...)` calls have not all been checked yet). Call it from a function in another module."));
            return Type::Error;
        }
        self.prog.modules[m]
            .form
            .as_ref()
            .and_then(|f| f.result.clone())
            .unwrap_or(Type::Void)
    }

    /// `this.close(value?)` in a form's code-behind: closes the form; `showModal()` returns `value`.
    pub(super) fn form_close(
        &mut self,
        call: &Expr,
        recv_expr: Option<&Expr>,
        recv: Option<&Type>,
        args: &[Expr],
    ) -> Type {
        let m = self.form_of(recv);
        let own = m == Some(self.module)
            && recv_expr.is_some_and(|r| matches!(r.peel().kind, ExprKind::This));
        if !own {
            self.err(call.span, "E0635", ras_i18n::tr!("`close` はフォームのコードビハインドの中で `this.close(値)` と書きます（ほかのモジュールからは閉じられません。値を返すフォームは `showModal()` で表示します）", "Write `close` as `this.close(value)` in a form's code-behind (a form cannot be closed from other modules; show a form that returns a value with `showModal()`)"));
            for a in args {
                self.expr(a, None);
            }
            return Type::Void;
        }
        let m = m.unwrap();
        if !self.arg_count(call, args, 0, 1) {
            return Type::Void;
        }
        let prev = self.prog.modules[m]
            .form
            .as_ref()
            .and_then(|f| f.result.clone());
        let ty = match args.first() {
            None => prev.clone().unwrap_or(Type::Void),
            Some(a) => {
                let t = self.value(a, prev.as_ref().filter(|p| **p != Type::Void));
                if t == Type::Void {
                    self.err(
                        a.span,
                        "E0307",
                        ras_i18n::tr!(
                            "`close` に渡す値がありません（値を返さない関数の呼び出しです）",
                            "No value is passed to `close` (the call returns no value)"
                        ),
                    );
                    Type::Error
                } else if t.has_struct() {
                    self.err(a.span, "E0636", ras_i18n::tr!("`close` に構造体は渡せません（クラスのインスタンスか、ユニオン型・配列などにしてください）", "A struct cannot be passed to `close` (use a class instance, a union type, an array or similar)"));
                    Type::Error
                } else {
                    match prev.clone() {
                        Some(p) if p != Type::Void && !p.is_error() => {
                            self.unify_branches(a.span, &p, &t)
                        }
                        _ if t == Type::Null => {
                            self.err(a.span, "E0308", ras_i18n::tr!("`this.close(null)` だけでは戻り値の型が決まりません。`null as Excel.Range` のように型を付けてください", "`this.close(null)` alone does not determine the return type. Give it a type, as in `null as Excel.Range`."));
                            Type::Error
                        }
                        _ => t,
                    }
                }
            }
        };
        if let Some(f) = self.prog.modules[m].form.as_mut() {
            f.modal = true;
            f.result = Some(ty);
        }
        Type::Void
    }

    // ------------------------------------------------------------------ intrinsics

    pub(super) fn arg_count(&mut self, call: &Expr, args: &[Expr], min: usize, max: usize) -> bool {
        if args.len() < min || args.len() > max {
            let want = if min == max {
                format!("{min}")
            } else {
                format!("{min}〜{max}")
            };
            self.err(
                call.span,
                "E0402",
                ras_i18n::trf!(
                    "引数の数が合いません（{want} 個必要ですが {} 個渡されています）",
                    "Wrong number of arguments ({want} expected, {} given)",
                    args.len()
                ),
            );
            for a in args {
                self.expr(a, None);
            }
            return false;
        }
        true
    }

    /// Checks `args[i]` (when present) against `want`.
    /// An end of a range, or the operand of `^`: an integer.
    pub(super) fn range_bound(&mut self, x: &Expr) -> Type {
        let it = self.value(x, Some(&Type::Int));
        self.warn_cell_value(x, &it, ras_i18n::tr!("添字に使う", "using it as an index"));
        if !(it.is_integer()
            || matches!(
                it,
                Type::Any | Type::CellValue | Type::Error | Type::Enum(_)
            ))
        {
            self.err(
                x.span,
                "E0389",
                ras_i18n::trf!(
                    "範囲の端・`^` の位置は整数である必要があります（`{}` です）",
                    "The ends of a range and `^` positions must be integers (this is `{}`)",
                    self.show(&it)
                ),
            );
        }
        it
    }

    /// The index `^n` or `a..b` of `object` (spec §4.5).
    pub(super) fn range_index(&mut self, ot: &Type, index: &Expr) -> Type {
        let is_range = matches!(index.kind, ExprKind::Range { .. });
        let ok = match ot {
            Type::Array(el) if is_range && matches!(**el, Type::Array(_)) => {
                self.err(
                    index.span,
                    "E0386",
                    ras_i18n::tr!(
                        "2次元配列は範囲（`..`）で切り出せません",
                        "A 2-D array cannot be sliced with a range (`..`)"
                    ),
                );
                false
            }
            Type::Array(_) | Type::Str => true,
            Type::Error => false,
            other => {
                let shown = self.show(other);
                self.err(
                    index.span,
                    "E0386",
                    ras_i18n::trf!("`{shown}` は範囲（`..`）・末尾からの位置（`^`）で参照できません（配列と文字列だけです）", "`{shown}` cannot be indexed with a range (`..`) or a position from the end (`^`) (only arrays and strings can)"),
                );
                false
            }
        };
        let bounds: Vec<&Expr> = match &index.kind {
            ExprKind::Range { start, end } => {
                [start, end].into_iter().flatten().map(|b| &**b).collect()
            }
            _ => vec![index],
        };
        for b in bounds {
            match &b.kind {
                // Only the first problem is reported when the indexed value is wrong.
                ExprKind::FromEnd(x) if !ok => {
                    self.value(x, None);
                }
                _ if !ok => {
                    self.value(b, None);
                }
                ExprKind::FromEnd(x) => {
                    self.range_bound(x);
                    if let Some(t) = self.info().expr_types.get_mut(b.id as usize) {
                        *t = Type::Int;
                    }
                }
                _ => {
                    self.range_bound(b);
                }
            }
        }
        if !ok {
            return Type::Error;
        }
        match ot {
            Type::Array(el) if !is_range => (**el).clone(),
            _ => ot.clone(),
        }
    }

    /// `for (const i of a..b)`: the type of the loop variable (spec §4.5).
    pub(super) fn range_iter(&mut self, iter: &Expr) -> Type {
        let ExprKind::Range { start, end } = &iter.kind else {
            return Type::Error;
        };
        let mut ty = Type::Int;
        for b in [start, end].into_iter().flatten() {
            if let ExprKind::FromEnd(x) = &b.kind {
                self.err(
                    b.span,
                    "E0386",
                    ras_i18n::tr!(
                        "`for...of` の範囲に `^`（末尾からの位置）は使えません",
                        "`^` (a position from the end) is not allowed in a `for...of` range"
                    ),
                );
                self.value(x, None);
                continue;
            }
            if self.range_bound(b) == Type::Long {
                ty = Type::Long;
            }
        }
        if end.is_none() {
            self.err(
                iter.span,
                "E0386",
                ras_i18n::tr!(
                    "`for...of` の範囲には終わりを書いてください（`0..n`）",
                    "A `for...of` range needs an end (`0..n`)"
                ),
            );
        }
        if let Some(t) = self.info().expr_types.get_mut(iter.id as usize) {
            *t = ty.clone();
        }
        ty
    }

    pub(super) fn arg(&mut self, args: &[Expr], i: usize, want: &Type) -> Type {
        match args.get(i) {
            Some(a) => {
                let t = self.value(a, Some(want));
                self.coerce(a, &t, want);
                t
            }
            None => Type::Error,
        }
    }

    /// Checks a callback argument; returns its return type.
    pub(super) fn lambda_arg(
        &mut self,
        args: &[Expr],
        i: usize,
        params: Vec<Type>,
        ret: Option<Type>,
    ) -> Type {
        let Some(a) = args.get(i) else {
            return Type::Error;
        };
        let unknown = Type::Param("?ret".into());
        let expect = Type::Func(Box::new(FuncType {
            params: params.clone(),
            ret: ret.clone().unwrap_or(unknown),
        }));
        let t = self.value(a, Some(&expect));
        match t {
            Type::Func(f) => {
                if f.params.len() > params.len() {
                    self.err(
                        a.span,
                        "E0400",
                        ras_i18n::trf!(
                            "コールバックの引数が多すぎます（最大 {} 個）",
                            "The callback has too many arguments (at most {})",
                            params.len()
                        ),
                    );
                }
                for (have, want) in f.params.iter().zip(params.iter()) {
                    if !self.assignable(want, have) {
                        self.err(
                            a.span,
                            "E0301",
                            ras_i18n::trf!(
                                "コールバックの引数の型 `{}` に `{}` を渡せません",
                                "Cannot pass `{1}` to the callback argument of type `{0}`",
                                self.show(have),
                                self.show(want)
                            ),
                        );
                    }
                }
                if let Some(r) = &ret {
                    if *r != Type::Void && !self.assignable(&f.ret, r) {
                        self.err(
                            a.span,
                            "E0301",
                            ras_i18n::trf!(
                                "コールバックは `{}` を返す必要があります（`{}` を返しています）",
                                "The callback must return `{}` (it returns `{}`)",
                                self.show(r),
                                self.show(&f.ret)
                            ),
                        );
                    }
                }
                f.ret
            }
            Type::Error => Type::Error,
            other => {
                let shown = self.show(&other);
                self.err(
                    a.span,
                    "E0301",
                    ras_i18n::trf!(
                        "ここには関数が必要です（`{shown}` です）",
                        "A function is required here (this is `{shown}`)"
                    ),
                );
                Type::Error
            }
        }
    }

    /// The RAS type of a VBA type an event declares a parameter with (`MSForms.ReturnBoolean`,
    /// `Range`, `Integer`); `any` for a class the type definitions do not have.
    pub(super) fn event_param_type(&self, vba: &str) -> Type {
        event_param_type(self.prog, vba)
    }

    /// The function `e` names, when it is the name of a function of the project (`refresh`,
    /// `report.refresh`, `Sheet1.refresh`) and not a value.
    pub(super) fn function_name(&mut self, e: &Expr) -> Option<FnId> {
        let p = e.peel();
        let access = match &p.kind {
            ExprKind::Name(id)
                if self.lookup_local(&id.text).is_none()
                    && matches!(self.lookup_sym(&id.text), Some(Sym::Fn(_))) =>
            {
                self.name_access(p, id)
            }
            ExprKind::Member {
                object,
                name,
                optional: false,
            } => {
                let o = object.peel();
                let ExprKind::Name(id) = &o.kind else {
                    return None;
                };
                if self.lookup_local(&id.text).is_some()
                    || !matches!(
                        self.lookup_sym(&id.text),
                        Some(Sym::Module(_) | Sym::Var(_))
                    )
                {
                    return None;
                }
                let ot = self.expr(object, None);
                let is_fn = match &ot {
                    Type::Ns(NsRef::Module(m)) => matches!(
                        self.prog.modules[*m].exports.get(&name.text),
                        Some(Sym::Fn(_))
                    ),
                    Type::Class(c, _) => {
                        self.prog.find_field(*c, &name.text).is_none()
                            && self
                                .prog
                                .find_methods(*c, &name.text)
                                .iter()
                                .any(|&f| matches!(self.prog.fns[f].kind, FnKind::Free))
                    }
                    _ => false,
                };
                if !is_fn {
                    return None;
                }
                self.member_access(p, object, &ot, name)
            }
            _ => return None,
        };
        match access {
            Access::Func { f, .. }
                if matches!(self.prog.fns[f].kind, FnKind::Free)
                    && self.prog.fns[f].accessor.is_none() =>
            {
                Some(f)
            }
            _ => None,
        }
    }

    /// Checks the handler of an `on` call that is wrong already, without asking for the types
    /// of the parameters of an arrow function.
    pub(super) fn skip_handler(&mut self, handler: &Expr) {
        if is_lambda(handler) {
            let any = Type::Func(Box::new(FuncType {
                params: vec![Type::Any; 16],
                ret: Type::Param("?ret".into()),
            }));
            self.fx.event_handlers += 1;
            self.expr(handler, Some(&any));
            self.fx.event_handlers -= 1;
        } else if self.function_name(handler).is_none() {
            self.expr(handler, None);
        }
    }

    /// `target.on("<Event>", handler)` / `target.addEventListener(…)` (spec §12.2.3): the
    /// handler is called for the events of the object from now on. An object with events is
    /// listened to by a generated class (VBA's `WithEvents`); one with an `OnAction` property
    /// gets the name of the macro.
    pub(super) fn event_on(&mut self, call: &Expr, recv: Option<&Type>, args: &[Expr]) -> Type {
        let listener = match self.prog.globals.get("RAS_Listener") {
            Some(Sym::Class(c)) => Type::Class(*c, Vec::new()),
            _ => Type::Object,
        };
        if !self.arg_count(call, args, 2, 2) {
            return Type::Error;
        }
        let event = match &args[0].peel().kind {
            ExprKind::Str(s) => Some(s.clone()),
            _ => None,
        };
        self.expr(&args[0], Some(&Type::Str));
        let Some(event) = event else {
            self.err(args[0].span, "E0616", ras_i18n::tr!("`on` のイベントの名前は、文字列リテラルで書きます（`on(\"Click\", …)`。イベントごとに受け取るクラスを生成するため、実行時に決まる名前は使えません）", "Write the event name of `on` as a string literal (`on(\"Click\", …)`); a class is generated for each event, so a name decided at run time cannot be used"));
            self.skip_handler(&args[1]);
            return Type::Error;
        };
        // An array or a collection of objects: each member gets the handler.
        let any_control = |prog: &Program, c: ClassId| {
            prog.classes[c].namespace.as_deref() == Some("MSForms")
                && prog.classes[c].name == "Control"
        };
        let (class, each) = match recv {
            Some(t @ Type::Array(_)) => match t.elem() {
                Some(Type::Class(c, _)) => (*c, true),
                _ => {
                    self.skip_handler(&args[1]);
                    return Type::Error;
                }
            },
            Some(t @ Type::Class(c, _)) => match self.prog.collection_elem(t) {
                Some(Type::Class(m, _))
                    if crate::handlers::listen_target(self.prog, *c).is_none()
                        && (any_control(self.prog, m)
                            || crate::handlers::listen_target(self.prog, m).is_some()) =>
                {
                    (m, true)
                }
                _ => (*c, false),
            },
            _ => {
                self.skip_handler(&args[1]);
                return Type::Error;
            }
        };
        let shown = self.prog.class_display(class);
        // A `MSForms.Control` is any control: the events that controls have, with the
        // arguments that all of those controls pass.
        let dynamic = any_control(self.prog, class);
        let mut control_classes: Vec<(ClassId, Vec<(String, Vec<(String, String, bool)>)>)> =
            Vec::new();
        let target = if dynamic {
            let mut ids: Vec<ClassId> = self
                .prog
                .namespaces
                .get("MSForms")
                .map(|n| {
                    n.values()
                        .filter_map(|s| {
                            if let Sym::Class(c) = s {
                                Some(*c)
                            } else {
                                None
                            }
                        })
                        .collect()
                })
                .unwrap_or_default();
            ids.sort_by(|a, b| self.prog.classes[*a].name.cmp(&self.prog.classes[*b].name));
            let mut events: Vec<(String, Vec<(String, String, bool)>)> = Vec::new();
            for c in ids {
                let Some(crate::handlers::ListenTarget::Events(_, own)) =
                    crate::handlers::listen_target(self.prog, c)
                else {
                    continue;
                };
                for (name, params) in &own {
                    match events.iter_mut().find(|e| e.0.eq_ignore_ascii_case(name)) {
                        Some(e) => {
                            let common =
                                e.1.iter()
                                    .zip(params.iter())
                                    .take_while(|(a, b)| a.1 == b.1 && a.2 == b.2)
                                    .count();
                            e.1.truncate(common);
                        }
                        None => events.push((name.clone(), params.clone())),
                    }
                }
                control_classes.push((c, own));
            }
            events.sort_by(|a, b| a.0.cmp(&b.0));
            Some(crate::handlers::ListenTarget::Events(class, events))
        } else {
            crate::handlers::listen_target(self.prog, class)
        };
        match target {
            None => {
                let def = &self.prog.classes[class];
                let hint = if self.prog.modules[def.module].is_form() {
                    ras_i18n::tr!("フォーム自身のイベントは、コードビハインドの `@on(\"UserForm.<イベント>\")` で受け取ります", "Handle the form's own events with `@on(\"UserForm.<Event>\")` in its code-behind.").to_string()
                } else {
                    ras_i18n::tr!("`on` を使えるのは、イベントを持つオブジェクト（`MSForms.CommandButton` などのコントロール、`Excel.Application`・`Excel.Workbook`・`Excel.Worksheet`・`Excel.Chart`・`Excel.QueryTable`）と、`onAction` を持つオブジェクト（`Excel.Shape`）です", "`on` works on objects with events (controls such as `MSForms.CommandButton`, `Excel.Application`, `Excel.Workbook`, `Excel.Worksheet`, `Excel.Chart`, `Excel.QueryTable`) and on objects with `onAction` (`Excel.Shape`).").to_string()
                };
                self.err(
                    call.span,
                    "E0616",
                    ras_i18n::trf!(
                        "`{shown}` にイベントハンドラは付けられません。{hint}",
                        "`{shown}` cannot have event handlers. {hint}"
                    ),
                );
                self.skip_handler(&args[1]);
                Type::Error
            }
            Some(crate::handlers::ListenTarget::OnAction) => {
                if !event.eq_ignore_ascii_case("Click") {
                    self.err(args[0].span, "E0611", ras_i18n::trf!("`{shown}` で受け取れるイベントは `Click` だけです（`OnAction` に登録したマクロが、クリックされたときに呼ばれます）", "`{shown}` only has the `Click` event (the macro registered in `OnAction` is called when it is clicked)"));
                }
                match self.function_name(&args[1]) {
                    Some(f) => {
                        let d = &self.prog.fns[f];
                        let home = &self.prog.modules[d.module];
                        if !d.is_macro_entry()
                            || home.is_form()
                            || home.kind != ModuleKind::User
                            || home.is_test()
                        {
                            let name = d.name.clone();
                            self.err(args[1].span, "E0617", ras_i18n::trf!("関数 `{name}` は `OnAction` に登録できません。登録できるのは、Excel がマクロとして呼べる関数（`src/` か `objects/` のファイルの、引数も戻り値もない `export function`、または `@macro` を付けた関数）です", "The function `{name}` cannot be registered in `OnAction`. Only functions Excel can call as macros can be registered (an `export function` without arguments or return value in a file under `src/` or `objects/`, or a function with `@macro`)."));
                        }
                        let sig = Type::Func(Box::new(FuncType {
                            params: Vec::new(),
                            ret: Type::Void,
                        }));
                        if let Some(slot) =
                            self.info().expr_types.get_mut(args[1].peel().id as usize)
                        {
                            *slot = sig;
                        }
                        self.info().event_binds.insert(
                            call.id,
                            EventBind {
                                kind: EventBindKind::OnAction { each },
                                handler_fn: Some(f),
                            },
                        );
                    }
                    None => {
                        self.skip_handler(&args[1]);
                        self.err(args[1].span, "E0617", ras_i18n::trf!("`{shown}` の `on` には、マクロにできる関数の名前を渡します（`shape.on(\"Click\", refresh)`）。Excel はマクロの名前をブックに保存するので、アロー関数や変数に入れた関数は登録できません", "The `on` of `{shown}` takes the name of a function that can be a macro (`shape.on(\"Click\", refresh)`). Excel saves the macro name in the workbook, so arrow functions and functions stored in variables cannot be registered."));
                    }
                }
                Type::Void
            }
            Some(crate::handlers::ListenTarget::Events(event_class, events)) => {
                let Some((name, params)) = events
                    .iter()
                    .find(|e| e.0.eq_ignore_ascii_case(&event))
                    .cloned()
                else {
                    let form_only = ["Enter", "Exit", "BeforeUpdate", "AfterUpdate"]
                        .iter()
                        .any(|x| x.eq_ignore_ascii_case(&event))
                        && self.prog.classes[event_class].namespace.as_deref() == Some("MSForms");
                    let hint = if form_only {
                        ras_i18n::trf!("`{event}` はフォームが起こすイベントで、`on` では受け取れません。コードビハインドの `@on(\"<コントロール名>.{event}\")` で受け取ります", "`{event}` is raised by the form and cannot be handled with `on`; handle it with `@on(\"<ControlName>.{event}\")` in the code-behind")
                    } else {
                        ras_i18n::trf!(
                            "使えるイベント: {}",
                            "available events: {}",
                            events
                                .iter()
                                .map(|e| e.0.as_str())
                                .collect::<Vec<_>>()
                                .join(", ")
                        )
                    };
                    self.err(
                        args[0].span,
                        "E0611",
                        ras_i18n::trf!(
                            "`{shown}` にイベント `{event}` はありません（{hint}）",
                            "`{shown}` has no event `{event}` ({hint})"
                        ),
                    );
                    self.skip_handler(&args[1]);
                    return if each { Type::Void } else { listener };
                };
                // Every member is listened to: there is not one listener to give back.
                let listener = if each { Type::Void } else { listener };
                let classes: Vec<ClassId> = if dynamic {
                    control_classes
                        .iter()
                        .filter(|(_, own)| own.iter().any(|e| e.0.eq_ignore_ascii_case(&name)))
                        .map(|(c, _)| *c)
                        .collect()
                } else {
                    vec![event_class]
                };
                let mut param_types: Vec<Type> =
                    params.iter().map(|p| self.event_param_type(&p.1)).collect();
                // The handler of the members of an array or a collection is told which member
                // the event is of: it comes first, before the arguments of the event.
                if each {
                    param_types.insert(0, Type::Class(class, Vec::new()));
                }
                let limit = param_types.len();
                let (argc, handler_fn) = match self.function_name(&args[1]) {
                    Some(f) => {
                        self.ensure_fn(f);
                        let d = &self.prog.fns[f];
                        let fname = d.name.clone();
                        let have: Vec<(Type, bool)> = d
                            .params
                            .iter()
                            .map(|p| (p.ty.clone(), p.mode == PassMode::ByRef))
                            .collect();
                        let generic = d.is_generic();
                        let test = self.prog.modules[d.module].is_test()
                            && !self.prog.modules[self.module].is_test();
                        if generic || test {
                            self.err(args[1].span, "E0617", ras_i18n::trf!("関数 `{fname}` はイベントハンドラにできません（ジェネリック関数・テストの関数は使えません）", "The function `{fname}` cannot be an event handler (generic functions and test functions cannot be used)"));
                        } else if have.len() > limit {
                            self.err(args[1].span, "E0612", ras_i18n::trf!("イベント `{name}` のハンドラに渡される引数は {limit} 個ですが、ハンドラ `{fname}` は {} 個受け取ります", "The handler of the event `{name}` receives {limit} arguments, but the handler `{fname}` takes {}", have.len()));
                        } else {
                            for (i, (ty, byref)) in have.iter().enumerate() {
                                if *byref {
                                    self.err(args[1].span, "E0617", ras_i18n::trf!("`on` に渡す関数 `{fname}` の引数に `byref` は使えません（イベントの引数は値で渡されます。取り消すには `false` を返します）", "The arguments of the function `{fname}` passed to `on` cannot be `byref` (event arguments are passed by value; return `false` to cancel)"));
                                } else if !self.assignable(&param_types[i], ty) {
                                    self.err(args[1].span, "E0301", ras_i18n::trf!("イベント `{name}` の {} 番目の引数 `{}` を、ハンドラ `{fname}` の引数 `{}` に渡せません", "Argument {} of the event `{name}` (`{}`) cannot be passed to the argument of the handler `{fname}` (`{}`)", i + 1, self.show(&param_types[i]), self.show(ty)));
                                }
                            }
                        }
                        let sig = Type::Func(Box::new(FuncType {
                            params: have.iter().map(|h| h.0.clone()).collect(),
                            ret: self.prog.fns[f].ret_ty(),
                        }));
                        if let Some(slot) =
                            self.info().expr_types.get_mut(args[1].peel().id as usize)
                        {
                            *slot = sig;
                        }
                        if !self.fx.calls.contains(&f) {
                            self.fx.calls.push(f);
                        }
                        (have.len().min(limit), Some(f))
                    }
                    None => {
                        // (Said once, in the words of events.)
                        if let ExprKind::Arrow(arrow) = &args[1].peel().kind {
                            if arrow.params.len() > limit {
                                self.err(args[1].span, "E0612", ras_i18n::trf!("イベント `{name}` のハンドラに渡される引数は {limit} 個ですが、ハンドラは {} 個受け取ります", "The handler of the event `{name}` receives {limit} arguments, but the handler takes {}", arrow.params.len()));
                                self.skip_handler(&args[1]);
                                return listener;
                            }
                        }
                        self.fx.event_handlers += 1;
                        self.lambda_arg(args, 1, param_types, None);
                        self.fx.event_handlers -= 1;
                        let argc = match self.info().ty(args[1].id) {
                            Type::Func(f) => f.params.len(),
                            _ => 0,
                        };
                        (argc.min(limit), None)
                    }
                };
                self.info().event_binds.insert(
                    call.id,
                    EventBind {
                        kind: EventBindKind::Listener {
                            classes,
                            dynamic,
                            each,
                            event: name,
                            params,
                            argc,
                        },
                        handler_fn,
                    },
                );
                listener
            }
        }
    }
}
