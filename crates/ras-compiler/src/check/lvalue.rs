//! What can be assigned to.

use super::*;

impl Checker<'_> {
    /// Checks an assignment target and returns its type.
    /// `reads`: the target is read too (`+=`, `++`).
    pub(super) fn lvalue(&mut self, target: &Expr, reads: bool) -> Type {
        let inner = target.peel();
        let saved = self.fx.write_target.replace((inner.id, reads));
        let t = self.expr(target, None);
        self.fx.write_target = saved;
        if reads {
            if let Some(Res::Property {
                get: None,
                set: Some(_),
            }) = self.info().res.get(&inner.id)
            {
                self.err(target.span, "E0326", ras_i18n::tr!("このプロパティには getter がないため、`+=` や `++` は使えません（値を読み取れません）", "This property has no getter, so `+=` and `++` cannot be used (its value cannot be read)"));
            }
        }
        if self.is_row_of_2d(inner) {
            self.err(target.span, "E0321", ras_i18n::tr!("2次元配列の行（`a[行]`）は写しなので代入できません。`a[行][列]` に要素ごとに代入してください", "A row of a 2-D array (`a[row]`) is a copy and cannot be assigned to. Assign to the elements with `a[row][column]`."));
            return t;
        }
        match &inner.kind {
            ExprKind::Name(id) => {
                let res = self.info().res.get(&inner.id).cloned();
                match res {
                    Some(Res::Local(l)) => {
                        let (kind, crossed) = (
                            self.fx.locals[l].kind.clone(),
                            self.lookup_local(&id.text).map(|x| x.1).unwrap_or_default(),
                        );
                        if !crossed.is_empty() {
                            self.err(target.span, "E0322", ras_i18n::trf!("アロー関数の中から外側の変数 `{}` は書き換えられません。`for...of` を使ってください", "The outer variable `{}` cannot be modified from inside an arrow function. Use `for...of`.", id.text));
                        }
                        match kind {
                            LocalKind::Const | LocalKind::Using | LocalKind::Catch => {
                                self.err(target.span, "E0323", ras_i18n::trf!("`{}` は `const` のため再代入できません", "`{}` is `const` and cannot be reassigned", id.text))
                            }
                            LocalKind::Param if matches!(self.fx.locals[l].ty, Type::Array(_)) && !self.fx.locals[l].byref => self.err(
                                target.span,
                                "E0324",
                                ras_i18n::trf!("配列の引数 `{}` への再代入は呼び出し元の配列も置き換えます。`byref` を明示するか、ローカル変数にコピーしてください", "Reassigning the array argument `{}` also replaces the caller's array. Mark it `byref` explicitly, or copy it to a local variable.", id.text),
                            ),
                            _ => {}
                        }
                        self.fx.locals[l].reassigned = true;
                    }
                    Some(Res::Global(v)) => {
                        let var = &self.prog.vars[v];
                        // (A `Public` variable of a module of `vba/` is assigned: spec §14.7.)
                        let vba_var = self.prog.modules[var.module].key.starts_with("vba:");
                        if var.is_const || (var.declared && !vba_var) {
                            self.err(
                                target.span,
                                "E0323",
                                ras_i18n::trf!(
                                    "`{}` は再代入できません",
                                    "`{}` cannot be reassigned",
                                    id.text
                                ),
                            );
                        }
                        // (The handler of an event keeps its state there: spec §12.2.3.)
                        if self.current_lambda().is_some() && self.fx.event_handlers == 0 {
                            self.err(
                                target.span,
                                "E0322",
                                ras_i18n::trf!(
                                    "アロー関数の中からモジュール変数 `{}` は書き換えられません",
                                    "The module variable `{}` cannot be modified from inside an arrow function",
                                    id.text
                                ),
                            );
                        }
                        self.prog.vars[v].reassigned = true;
                    }
                    // A property of the module (spec §3.6).
                    Some(Res::Property { set: None, .. }) => self.err(
                        target.span,
                        "E0323",
                        ras_i18n::trf!(
                            "`{}` には setter がありません",
                            "`{}` has no setter",
                            id.text
                        ),
                    ),
                    Some(Res::Property { .. }) => {}
                    Some(_) if !t.is_error() => self.err(
                        target.span,
                        "E0325",
                        ras_i18n::tr!("ここには代入できません", "Cannot assign here"),
                    ),
                    _ => {}
                }
            }
            ExprKind::This => match self.fx.this_local {
                Some(l) if self.fx.locals[l].byref => self.fx.locals[l].reassigned = true,
                _ => self.err(
                    target.span,
                    "E0325",
                    ras_i18n::tr!(
                        "`this` に代入するには `byref this: T` と宣言してください",
                        "To assign to `this`, declare it as `byref this: T`"
                    ),
                ),
            },
            ExprKind::Member { name, object, .. } => {
                // A struct returned by a call is a copy: writing to its field would be lost.
                let mut root: &Expr = object.peel();
                let mut through_struct = matches!(self.info().ty(root.id), Type::Struct(_));
                while let ExprKind::Member { object: o, .. } = &root.kind {
                    if !matches!(self.info().ty(o.id), Type::Struct(_)) {
                        break;
                    }
                    root = o.peel();
                    through_struct = true;
                }
                if through_struct && matches!(root.kind, ExprKind::Call { .. }) {
                    self.err(target.span, "E0325", ras_i18n::tr!("関数やメソッドが返した構造体はコピーなので、フィールドに代入しても元は変わりません。変数に受けて書き換え、必要なら設定し直してください", "A struct returned by a function or method is a copy, so assigning to its fields does not change the original. Store it in a variable, modify that, and set it back if needed."));
                }
                if let Some((writable, same)) = self.fx.union_props.get(&inner.id).cloned() {
                    if !writable {
                        self.err(
                            name.span,
                            "E0323",
                            ras_i18n::trf!(
                                "`{}` はユニオン型のいずれかの型で読み取り専用です",
                                "`{}` is read-only in one of the types of the union",
                                name.text
                            ),
                        );
                    } else if same.is_none() {
                        self.err(name.span, "E0325", ras_i18n::trf!("`{}` の型がユニオン型の型ごとに異なるため代入できません。`instanceof` で型を絞り込んでください", "The type of `{}` differs between the types of the union, so it cannot be assigned. Narrow the type with `instanceof`.", name.text));
                    }
                    return t;
                }
                let res = self.info().res.get(&inner.id).cloned();
                match res {
                    Some(Res::Field(c, i)) => {
                        let f = &self.prog.classes[c].fields[i];
                        let in_ctor = self.fx.class == Some(c)
                            && self.fx.fn_id.is_some_and(|f| {
                                matches!(self.prog.fns[f].kind, FnKind::Ctor { .. })
                            });
                        if f.readonly && !in_ctor {
                            self.err(
                                name.span,
                                "E0323",
                                ras_i18n::trf!(
                                    "`{}` は読み取り専用です",
                                    "`{}` is read-only",
                                    name.text
                                ),
                            );
                        }
                    }
                    Some(Res::Property { set: None, .. }) => self.err(
                        name.span,
                        "E0323",
                        ras_i18n::trf!(
                            "`{}` には setter がありません",
                            "`{}` has no setter",
                            name.text
                        ),
                    ),
                    Some(Res::Property { .. } | Res::Dynamic | Res::Global(_)) => {}
                    // A host property whose parameters are all omitted (`listBox.list = rows`).
                    Some(Res::Method(f))
                        if self.prog.fns[f].is_host_property()
                            && self.prog.fns[f].required_params() == 0 =>
                    {
                        return self.host_property_value(target, &t);
                    }
                    Some(_) if !t.is_error() => self.err(
                        target.span,
                        "E0325",
                        ras_i18n::tr!("ここには代入できません", "Cannot assign here"),
                    ),
                    _ => {}
                }
            }
            // `obj.item(key) = v`: a property with parameters (spec §3.6.2, §3.6.3).
            ExprKind::Call { .. } => {
                let call = self.info().calls.get(&inner.id).map(|c| c.target.clone());
                match call {
                    // Checked against the setter by `property_call`.
                    Some(CallTarget::Fn(f) | CallTarget::Method(f))
                        if self.prog.fns[f].accessor_kind().is_some() => {}
                    // A late-bound member: VBA finds the property at run time.
                    Some(CallTarget::Dynamic) => {}
                    Some(CallTarget::Host(f) | CallTarget::DefaultMember(f))
                        if self.prog.fns[f].is_host_property() =>
                    {
                        return self.host_property_value(target, &t);
                    }
                    Some(CallTarget::Intrinsic(Intr::SheetRange)) => {
                        return self.host_property_value(target, &t);
                    }
                    Some(CallTarget::Host(f) | CallTarget::DefaultMember(f)) if !t.is_error() => {
                        let name = self.prog.fns[f].name.clone();
                        let shown = if name.is_empty() {
                            ras_i18n::tr!("既定メンバー", "the default member").to_string()
                        } else {
                            format!("`{name}`")
                        };
                        self.err(target.span, "E0325", ras_i18n::trf!("ここには代入できません（{shown} は、型定義で引数のあるプロパティ（`@property`）とされていません。メソッドの結果には代入できません）", "Cannot assign here ({shown} is not declared as a property with arguments (`@property`) in the type definitions, and the result of a method cannot be assigned to)"));
                    }
                    _ => {
                        if !t.is_error() {
                            // `RangeOf(…) = v` in VBA: the default member of the Range the
                            // function returns.
                            if let Some(member) = self.default_value_member(&t) {
                                let fixed = format!("{}.{member}", self.source(target.span));
                                self.repair(target.span, "E0325", fixed);
                            }
                            self.err(
                                target.span,
                                "E0325",
                                ras_i18n::tr!("ここには代入できません", "Cannot assign here"),
                            );
                        }
                    }
                }
            }
            ExprKind::Index { object, index } => {
                let ot = self.info().ty(object.id);
                if matches!(index.kind, ExprKind::Range { .. }) && !ot.is_error() {
                    self.err(
                        target.span,
                        "E0386",
                        ras_i18n::tr!(
                            "範囲（`a[1..3]`）には代入できません。要素ごとに代入してください",
                            "Cannot assign to a range (`a[1..3]`). Assign each element."
                        ),
                    );
                } else if ot == Type::Str {
                    self.err(
                        target.span,
                        "E0325",
                        ras_i18n::tr!(
                            "文字列の 1 文字を書き換えることはできません",
                            "A single character of a string cannot be modified"
                        ),
                    );
                }
                // Writing an element of a captured array from a lambda mutates outer state.
                if let ExprKind::Name(id) = &object.peel().kind {
                    if let Some((l, crossed)) = self.lookup_local(&id.text) {
                        if !crossed.is_empty() {
                            self.err(
                                target.span,
                                "E0322",
                                ras_i18n::trf!(
                                    "アロー関数の中から外側の配列 `{}` は書き換えられません",
                                    "The outer array `{}` cannot be modified from inside an arrow function",
                                    id.text
                                ),
                            );
                        }
                        self.fx.locals[l].reassigned |= false;
                    }
                }
            }
            ExprKind::Error => {}
            _ => {
                if !t.is_error() {
                    self.err(
                        target.span,
                        "E0325",
                        ras_i18n::tr!("ここには代入できません", "Cannot assign here"),
                    );
                }
            }
        }
        t
    }

    /// The type of the value assigned through a host property with parameters (spec §3.6.3):
    /// that of the property; for one that returns a cell range, that of the range's `value`
    /// (VBA assigns to the default member). Another object cannot be assigned to.
    pub(super) fn host_property_value(&mut self, target: &Expr, t: &Type) -> Type {
        if let Some(v) = self.prog.default_value_type(t) {
            return v;
        }
        if t.is_object() && !t.is_error() {
            self.err(target.span, "E0325", ras_i18n::trf!("ここには代入できません（`{}` を返すプロパティです。代入するメンバーを書いてください）", "Cannot assign here (it is a property that returns `{}`; write the member to assign to)", self.show(t)));
            return Type::Error;
        }
        t.clone()
    }
}
