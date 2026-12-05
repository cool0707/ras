//! Declarations: properties, class fields, struct members and `implements`.

use super::*;

impl Checker<'_> {
    /// The getter and the setter of a property agree (spec §3.6): the same parameters before
    /// the setter's value, whose type is the getter's. VBA rejects `Property Get` / `Let`
    /// procedures that differ.
    pub(super) fn check_accessor_pairs(&mut self) {
        for f in 0..self.prog.fns.len() {
            if !self.prog.fns[f].is_getter() {
                continue;
            }
            let (_, Some(s)) = self.prog.accessor_pair(f) else {
                continue;
            };
            let get = self.prog.fns[f].clone();
            let set = self.prog.fns[s].clone();
            if self.prog.modules[set.module].kind == ModuleKind::TypeDef {
                continue;
            }
            self.module = set.module;
            let lead = set.index_params();
            let omittable = |p: &ParamDef| p.optional || p.default.is_some();
            let same = lead.len() == get.params.len()
                && lead.iter().zip(&get.params).all(|(a, b)| {
                    (a.ty == b.ty || a.ty.is_error() || b.ty.is_error())
                        && omittable(a) == omittable(b)
                });
            if !same {
                self.err(set.name_span, "E0155", ras_i18n::trf!("`{}` の getter と setter で、引数の数・型・省略できるかどうかが一致していません（setter の引数は、getter の引数の後ろに、代入された値を受け取る引数を 1 つ足したものです）", "The getter and setter of `{}` differ in the number, types or optionality of their arguments (the setter takes the getter's arguments followed by one argument that receives the assigned value)", set.name));
                continue;
            }
            let Some(value) = set.params.last() else {
                continue;
            };
            let ret = get.ret_ty();
            if value.ty != ret && !value.ty.is_error() && !ret.is_error() {
                self.err(
                    value.span,
                    "E0155",
                    ras_i18n::trf!(
                        "`{}` の getter の型（`{}`）と setter の値の型（`{}`）が一致していません",
                        "The type of the getter of `{}` (`{}`) does not match the value type of its setter (`{}`)",
                        set.name,
                        self.show(&ret),
                        self.show(&value.ty)
                    ),
                );
            }
        }
    }

    pub(super) fn check_class_fields(&mut self, c: ClassId) {
        if self.prog.classes[c].kind != ClassKind::Class {
            return;
        }
        for i in 0..self.prog.classes[c].fields.len() {
            self.check_class_field(c, i);
        }
    }

    /// Checks the initializer of field `i` of class `c` once, and infers the field's type from
    /// it when it has no annotation. A method checked early (called from another module's
    /// top-level code, a test) can use the field before `check_class_fields` reaches the class.
    pub(super) fn check_class_field(&mut self, c: ClassId, i: usize) {
        if !self.fields_checked.insert((c, i)) {
            return;
        }
        let class = self.prog.classes[c].clone();
        let field = &class.fields[i];
        let Some(init) = &field.init else { return };
        let saved_module = self.module;
        let saved_fx = std::mem::replace(
            &mut self.fx,
            FnCtx {
                class: Some(c),
                is_static: field.is_static,
                type_params: class.type_params.clone(),
                in_field_init: true,
                ..Default::default()
            },
        );
        self.module = class.module;
        self.push_scope();
        let expect = (field.ty != Type::Void).then(|| field.ty.clone());
        let t = self.value(init, expect.as_ref());
        match expect {
            Some(e) => self.coerce(init, &t, &e),
            None => {
                if t == Type::Null {
                    self.err(
                        init.span,
                        "E0132",
                        ras_i18n::tr!(
                            "`null` で初期化するフィールドには型注釈が必要です",
                            "A field initialized with `null` needs a type annotation"
                        ),
                    );
                }
                self.prog.classes[c].fields[i].ty = if t == Type::Null { Type::Error } else { t };
            }
        }
        self.fx = saved_fx;
        self.module = saved_module;
    }

    /// VBA class modules cannot expose a `Type` from a standard module: struct-typed
    /// fields must be private, and interfaces cannot mention structs at all.
    pub(super) fn check_struct_members(&mut self, c: ClassId) {
        let class = self.prog.classes[c].clone();
        self.module = class.module;
        match class.kind {
            ClassKind::Class => {
                for f in &class.fields {
                    if f.ty.has_struct() && f.vis == ast::Visibility::Public && !f.is_static {
                        self.err(f.span, "E0394", ras_i18n::trf!("構造体型のフィールド `{}` は `private` にしてください（VBA のクラスは構造体のフィールドを公開できません。メソッドで受け渡してください）", "Make the struct field `{}` `private` (a VBA class cannot expose a struct field; pass it through methods)", f.name));
                    }
                }
            }
            ClassKind::Interface => {
                for &m in &class.methods {
                    let d = &self.prog.fns[m];
                    if d.params.iter().any(|p| p.ty.has_struct()) || d.ret_ty().has_struct() {
                        let (span, name) = (d.name_span, d.name.clone());
                        self.err(span, "E0394", ras_i18n::trf!("インターフェイスのメソッド `{name}` の引数・戻り値に構造体は使えません（VBA の制限です）", "The arguments and return value of the interface method `{name}` cannot be structs (a VBA limitation)"));
                    }
                }
                for f in &class.fields {
                    if f.ty.has_struct() {
                        self.err(f.span, "E0394", ras_i18n::trf!("インターフェイスのフィールド `{}` に構造体は使えません（VBA の制限です）", "The interface field `{}` cannot be a struct (a VBA limitation)", f.name));
                    }
                }
            }
            ClassKind::Host => {}
        }
    }

    pub(super) fn check_implements(&mut self, c: ClassId) {
        let class = self.prog.classes[c].clone();
        if class.kind != ClassKind::Class {
            return;
        }
        self.module = class.module;
        for iface in &class.implements {
            let Type::Class(i, iargs) = iface else {
                continue;
            };
            let env = self.prog.class_env(*i, iargs);
            let idef = self.prog.classes[*i].clone();
            // VBA cannot implement a member whose name has `_` (`Implements` takes the procedure
            // `I_do_it` apart at the wrong underscore): reserved words get one too (`print_`).
            let members = idef
                .methods
                .iter()
                .map(|&m| self.prog.fns[m].name.clone())
                .chain(idef.fields.iter().map(|f| f.name.clone()));
            for name in members.collect::<Vec<_>>() {
                let vba = crate::names::member_ident(&name);
                if vba.contains('_') {
                    let why = if name.contains('_') {
                        ras_i18n::tr!("名前に `_` を含む", "its name contains `_`").to_string()
                    } else {
                        ras_i18n::trf!(
                            "VBA の予約語と同じ名前の（VBA では `{vba}` になる）",
                            "its name is a VBA reserved word (it becomes `{vba}` in VBA)"
                        )
                    };
                    self.err(class.name_span, "E0342", ras_i18n::trf!("インターフェイス `{}` のメンバー `{name}` は、{why}ため、VBA のクラスで実装できません。インターフェイスのメンバーの名前を変えてください", "The member `{name}` of the interface `{}` cannot be implemented by a VBA class because {why}. Rename the interface member.", idef.name));
                }
            }
            for &m in &idef.methods {
                let want = self.prog.fns[m].clone();
                let found = class.methods.iter().copied().find(|&f| {
                    let d = &self.prog.fns[f];
                    d.name == want.name
                        && matches!(
                            d.kind,
                            FnKind::Method {
                                is_static: false,
                                ..
                            }
                        )
                });
                match found {
                    None => self.err(class.name_span, "E0340", ras_i18n::trf!("クラス `{}` はインターフェイス `{}` のメソッド `{}` を実装していません", "The class `{0}` does not implement the method `{2}` of the interface `{1}`", class.name, idef.name, want.name)),
                    Some(f) => {
                        let have = self.prog.fns[f].clone();
                        let same = have.params.len() == want.params.len()
                            && have.params.iter().zip(want.params.iter()).all(|(a, b)| a.ty == b.ty.subst(&env) && a.mode == b.mode)
                            && have.ret_ty() == want.ret_ty().subst(&env);
                        if !same {
                            self.err(have.name_span, "E0341", ras_i18n::trf!("`{}` のシグネチャがインターフェイス `{}` と一致しません", "The signature of `{}` does not match the interface `{}`", have.name, idef.name));
                        }
                        if have.vis != Visibility::Public {
                            self.err(have.name_span, "E0341", ras_i18n::trf!("インターフェイスを実装するメソッド `{}` は public である必要があります", "The method `{}` implements an interface, so it must be public", have.name));
                        }
                    }
                }
            }
            for field in &idef.fields {
                let ok = class.fields.iter().any(|f| {
                    f.name == field.name
                        && f.ty == field.ty.subst(&env)
                        && f.vis == Visibility::Public
                }) || class.methods.iter().any(|&f| {
                    self.prog.fns[f].name == field.name
                        && matches!(self.prog.fns[f].kind, FnKind::Getter { .. })
                });
                if !ok {
                    self.err(class.name_span, "E0340", ras_i18n::trf!("クラス `{}` はインターフェイス `{}` のプロパティ `{}` を実装していません", "The class `{0}` does not implement the property `{2}` of the interface `{1}`", class.name, idef.name, field.name));
                }
            }
        }
    }

    // ------------------------------------------------------------------ statements
}
