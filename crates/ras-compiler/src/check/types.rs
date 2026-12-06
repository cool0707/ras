//! Types: what a value can be given, unified, coerced and narrowed to.

use super::*;

impl Checker<'_> {
    pub(super) fn constraint_of(&self, param: &str) -> Constraint {
        self.fx
            .type_params
            .iter()
            .find(|p| p.name == param)
            .map(|p| p.constraint.clone())
            .unwrap_or(Constraint::None)
    }

    pub(super) fn satisfies(&self, ty: &Type, c: &Constraint) -> bool {
        if ty.is_error() {
            return true;
        }
        match c {
            Constraint::None => true,
            Constraint::Comparable => {
                (ty.is_numeric() || matches!(ty, Type::Str | Type::Date))
                    || matches!(ty, Type::Param(p) if matches!(self.constraint_of(p), Constraint::Comparable | Constraint::Numeric))
            }
            Constraint::Numeric => {
                ty.is_numeric()
                    || matches!(ty, Type::Param(p) if self.constraint_of(p) == Constraint::Numeric)
            }
            Constraint::ObjectType => {
                (ty.is_object() && *ty != Type::Null)
                    || matches!(ty, Type::Param(p) if self.constraint_of(p) == Constraint::ObjectType)
            }
            Constraint::Type(t) => self.assignable(ty, t),
        }
    }

    pub(super) fn is_numeric(&self, t: &Type) -> bool {
        t.is_numeric()
            || matches!(t, Type::Any | Type::CellValue | Type::Error)
            || matches!(t, Type::Param(p) if self.constraint_of(p) == Constraint::Numeric)
    }

    /// C#-style binary numeric promotion (spec §2.3). `None` when the mix needs an explicit cast.
    pub(super) fn promote(&self, a: &Type, b: &Type) -> Option<Type> {
        use Type::*;
        if a.is_error() || b.is_error() {
            return Some(Error);
        }
        if a.is_any() || b.is_any() {
            return Some(Any);
        }
        if let (Param(x), Param(y)) = (a, b) {
            return (x == y).then(|| a.clone());
        }
        if let Param(_) = a {
            return self.assignable(b, a).then(|| a.clone());
        }
        if let Param(_) = b {
            return self.assignable(a, b).then(|| b.clone());
        }
        match (a, b) {
            (Currency, Currency) => return Some(Currency),
            (Decimal, Decimal) => return Some(Decimal),
            (Currency, x) | (x, Currency) => return x.is_integer().then_some(Currency),
            (Decimal, x) | (x, Decimal) => return x.is_integer().then_some(Decimal),
            (Ptr, x) | (x, Ptr) => return (x.is_integer() || *x == Ptr).then_some(Ptr),
            (Date, x) | (x, Date) => return (x.is_numeric() || *x == Date).then_some(Date),
            _ => {}
        }
        let (ra, rb) = (a.rank()?, b.rank()?);
        Some(match ra.max(rb) {
            1 => Int,
            2 => Long,
            3 => Float,
            _ => Double,
        })
    }

    pub(super) fn unify(
        &self,
        pattern: &Type,
        actual: &Type,
        env: &mut HashMap<String, Type>,
        tparams: &[TypeParamDef],
    ) {
        match (pattern, actual) {
            (Type::Param(n), a) if tparams.iter().any(|p| &p.name == n) => {
                if matches!(a, Type::Null | Type::Error | Type::Void | Type::Ns(_)) {
                    return;
                }
                match env.get(n) {
                    None => {
                        env.insert(n.clone(), a.clone());
                    }
                    Some(bound) => {
                        if !self.assignable(a, bound) && self.assignable(bound, a) {
                            env.insert(n.clone(), a.clone());
                        }
                    }
                }
            }
            (Type::Array(p), Type::Array(a)) => self.unify(p, a, env, tparams),
            (Type::Class(c1, pa), Type::Class(c2, aa)) if c1 == c2 => {
                for (p, a) in pa.iter().zip(aa.iter()) {
                    self.unify(p, a, env, tparams);
                }
            }
            (Type::Map(pk, pv), Type::Map(ak, av)) => {
                self.unify(pk, ak, env, tparams);
                self.unify(pv, av, env, tparams);
            }
            (Type::Func(pf), Type::Func(af)) => {
                for (p, a) in pf.params.iter().zip(af.params.iter()) {
                    self.unify(p, a, env, tparams);
                }
                self.unify(&pf.ret, &af.ret, env, tparams);
            }
            _ => {}
        }
    }

    /// W0314: `==` / `!=` where one side is, or may be, VBA's `Null` (`dbNull`). VBA's `=` with
    /// `Null` is `Null`: false as the condition of an `if`, run-time error 94 when it is stored.
    pub(super) fn lint_db_null_comparison(
        &mut self,
        span: Span,
        lhs: &Expr,
        rhs: &Expr,
        a: &Type,
        b: &Type,
    ) {
        // `x == null` is `RAS_IsNullish`, which takes `Null` too; a union compares with `RAS_UnionEq`.
        if [a, b]
            .iter()
            .any(|t| matches!(t, Type::Null) || t.is_value_union())
        {
            return;
        }
        let what = ras_i18n::tr!(
            "VBA の `=` / `<>` は `Null` と比べると結果も `Null` になり、`if` の条件では `==` も `!=` も偽、変数に入れたり `&&` / `||` で使ったりすると実行時エラー 94（Null の使い方が不正です）になります",
            "VBA's `=` / `<>` with `Null` gives `Null`: as the condition of an `if`, `==` and `!=` are both false, and stored in a variable or used with `&&` / `||` it raises run-time error 94 (invalid use of Null)"
        );
        for e in [lhs, rhs] {
            match &e.peel().kind {
                ExprKind::Name(n)
                    if n.text == "dbNull" && self.lookup_local("dbNull").is_none() =>
                {
                    self.warn(span, "W0314", ras_i18n::trf!("`dbNull`（VBA の `Null`）とは `==` / `!=` で比べられません。{what}。`isNull(x)` を使ってください", "`dbNull` (VBA's `Null`) cannot be compared with `==` / `!=`. {what}. Use `isNull(x)`."));
                    return;
                }
                ExprKind::Name(n)
                    if self.fx.db_null_names.contains(&n.text)
                        && self.lookup_local(&n.text).is_some() =>
                {
                    let n = &n.text;
                    self.warn(span, "W0314", ras_i18n::trf!("`{n}` には `dbNull`（VBA の `Null`）を入れています。{what}。`isNull({n})` で確かめてから比べてください", "`{n}` is assigned `dbNull` (VBA's `Null`). {what}. Check it with `isNull({n})` before comparing."));
                    return;
                }
                _ => {}
            }
        }
    }

    /// W0313 (spec §2.6.6): a `cellValue` used where VBA raises a type mismatch (13) when it is
    /// an error value (`#N/A` ...). `what` says how it is used.
    pub(super) fn warn_cell_value(&mut self, e: &Expr, t: &Type, what: &str) {
        if *t != Type::CellValue || self.prog.modules[self.module].is_test() {
            return;
        }
        let shown = cell_value_label(e);
        self.warn(e.span, "W0313", ras_i18n::trf!("`{shown}` は `cellValue`（セルのエラー値 `#N/A` などのことがある値）です。そのまま{what}と、エラー値のとき実行時エラー（型が一致しません）になります。`isError()` で確かめて絞り込むか、`Excel.errorToNull()` で `any` にしてください", "`{shown}` is a `cellValue` (it may hold a cell error value such as `#N/A`), so {what} without a check raises a run-time error (type mismatch) when it holds an error value. Narrow it with `isError()`, or make it `any` with `Excel.errorToNull()`."));
    }

    /// Reports an error unless a value of type `from` (expression `e`) can be stored into `to`.
    pub(super) fn coerce(&mut self, e: &Expr, from: &Type, to: &Type) {
        if *from == Type::CellValue && !matches!(to, Type::CellValue | Type::Error) {
            let what = if *to == Type::Any {
                ras_i18n::tr!(
                    "`any` の変数・引数に入れる",
                    "storing it in an `any` variable or argument"
                )
            } else {
                ras_i18n::tr!("型を変換する", "converting it")
            };
            self.warn_cell_value(e, from, what);
        }
        if self.assignable(from, to) || self.implicit_narrowing(e.span, from, to) {
            return;
        }
        // Integer constants may be stored into narrower integer types when they fit (spec §2.2).
        if let Some(v) = const_int(e) {
            let fits = match to {
                Type::Byte => (0..=255).contains(&v),
                Type::Short => (-32768..=32767).contains(&v),
                Type::Int => (i32::MIN as i128..=i32::MAX as i128).contains(&v),
                _ => false,
            };
            if fits && from.is_integer() {
                return;
            }
        }
        let hint = if from.is_numeric() && to.is_numeric() {
            ras_i18n::trf!(
                "（縮小変換です。`as {}` で明示的に変換してください）",
                " (a narrowing conversion; convert explicitly with `as {}`)",
                self.show(to)
            )
        } else if matches!(to, Type::Str)
            && (from.is_numeric() || matches!(from, Type::Bool | Type::Date))
        {
            ras_i18n::tr!(
                "（`.toString()` かテンプレート文字列 `${x}` で文字列に変換してください）",
                " (convert it to a string with `.toString()` or a template string `${x}`)"
            )
            .to_string()
        } else if from.has_struct() && (to.is_any() || *to == Type::Object) {
            ras_i18n::tr!("（構造体は `any` に入れられません。フィールドを個別に渡すか、参照が必要なら `class` を使ってください）", " (a struct cannot be stored in `any`; pass the fields one by one, or use a `class` if you need a reference)").to_string()
        } else if matches!((from, to), (Type::Struct(_), Type::Struct(_))) {
            ras_i18n::tr!("（別の構造体型です。リテラルなら `const p: T = { ... }` のように型注釈を付け、そうでなければフィールドを個別に代入してください）", " (a different struct type; for a literal, add a type annotation as in `const p: T = { ... }`, otherwise assign the fields one by one)").to_string()
        } else {
            String::new()
        };
        self.repair_conversion(e, from, to);
        self.err(
            e.span,
            "E0301",
            ras_i18n::trf!(
                "型 `{}` を `{}` に代入できません{hint}",
                "Type `{}` is not assignable to `{}`{hint}",
                self.show(from),
                self.show(to)
            ),
        );
    }

    /// A union stored where only some of its members fit (`const ws: Excel.Worksheet = activeSheet`):
    /// allowed like VBA's `Set ws = ActiveSheet`, which checks at run time, with a warning (spec §2.6.2).
    pub(super) fn implicit_narrowing(&mut self, span: Span, from: &Type, to: &Type) -> bool {
        let Some(ms) = from.union_members() else {
            return false;
        };
        if to.has_struct() || matches!(to, Type::Void | Type::Ns(_)) {
            return false;
        }
        let rest: Vec<String> = ms
            .iter()
            .filter(|m| !self.assignable(m, to))
            .map(|m| self.show(m))
            .collect();
        if rest.len() == ms.len() {
            return false;
        }
        let what = if to.is_object() {
            ras_i18n::tr!(
                "実行時エラー（型が一致しません）になります",
                "a run-time error (type mismatch) occurs"
            )
        } else {
            ras_i18n::tr!(
                "VBA の暗黙の型変換になり、変換できなければ実行時エラーになります",
                "VBA converts it implicitly, with a run-time error if it cannot"
            )
        };
        let (shown_from, shown_to) = (self.show(from), self.show(to));
        self.warn(
            span,
            "W0306",
            ras_i18n::trf!("`{shown_from}` を `{shown_to}` として扱います。値が `{}` のときは{what}（`instanceof` / `typeof` で絞り込むか、`as {shown_to}` で変換してください）", "`{shown_from}` is treated as `{shown_to}`. When the value is `{}`, {what} (narrow it with `instanceof` / `typeof`, or convert it with `as {shown_to}`)", rest.join("` / `")),
        );
        true
    }

    pub(super) fn unify_branches(&mut self, span: Span, a: &Type, b: &Type) -> Type {
        if self.assignable(b, a) && *a != Type::Null {
            a.clone()
        } else if self.assignable(a, b) {
            b.clone()
        } else if let Some(p) = self.promote(a, b) {
            p
        } else {
            let unionable = |t: &Type| {
                t.is_value()
                    && !t.has_struct()
                    && !t.contains_param()
                    && !matches!(t, Type::Null | Type::WStr | Type::AStr)
            };
            let hint = if unionable(a) && unionable(b) {
                ras_i18n::trf!(
                    "（どちらの型も受けるには `{}` のようにユニオン型の型注釈を付けてください）",
                    " (to accept both types, add a union type annotation such as `{}`)",
                    self.show(&Type::union([a.clone(), b.clone()]))
                )
            } else {
                String::new()
            };
            self.err(
                span,
                "E0302",
                ras_i18n::trf!(
                    "型が一致しません: `{}` と `{}`{hint}",
                    "Mismatched types: `{}` and `{}`{hint}",
                    self.show(a),
                    self.show(b)
                ),
            );
            Type::Error
        }
    }

    // ------------------------------------------------------------------ scopes

    /// `a` is always an instance of `b`.
    pub(super) fn is_subtype(&self, a: &Type, b: &Type) -> bool {
        match (a, b) {
            (_, Type::Object) => a.is_object(),
            (Type::Class(x, xa), Type::Class(y, ya)) => {
                if x == y {
                    xa == ya || self.prog.classes[*x].kind == ClassKind::Host
                } else {
                    self.prog.class_conforms(*x, *y)
                }
            }
            _ => a == b,
        }
    }

    /// The type of a value of type `cur` for which `instanceof target` is true.
    pub(super) fn narrow_to(&self, cur: &Type, target: &Type) -> Type {
        let members: Vec<Type> = match cur {
            Type::Union(ms) => ms.clone(),
            t => vec![t.clone()],
        };
        let mut kept = Vec::new();
        for m in members {
            if self.is_subtype(&m, target) {
                kept.push(m);
            } else if self.is_subtype(target, &m) || m.is_any() {
                kept.push(target.clone());
            }
        }
        if kept.is_empty() {
            target.clone()
        } else {
            Type::union(kept)
        }
    }

    /// A union without the members for which `drop` holds (`None` unless something is dropped and something remains).
    pub(super) fn narrow_away(&self, cur: &Type, drop: impl Fn(&Type) -> bool) -> Option<Type> {
        let ms = cur.union_members()?;
        let rest: Vec<Type> = ms.iter().filter(|m| !drop(m)).cloned().collect();
        (rest.len() < ms.len() && !rest.is_empty()).then(|| Type::union(rest))
    }

    /// `typeof x == "String"`: the members of `cur` whose values have that `TypeName`.
    pub(super) fn narrow_typeof(&self, cur: &Type, name: &str) -> Option<Type> {
        match cur {
            Type::Union(ms) => {
                let kept: Vec<Type> = ms
                    .iter()
                    .filter(|m| {
                        self.type_name_of(m)
                            .is_some_and(|n| n.eq_ignore_ascii_case(name))
                    })
                    .cloned()
                    .collect();
                (!kept.is_empty()).then(|| Type::union(kept))
            }
            Type::Any => type_of_type_name(name),
            // `typeof v == "String"`: not an error value (spec §2.6.6).
            Type::CellValue if name.eq_ignore_ascii_case("Error") => Some(Type::CellValue),
            Type::CellValue => Some(type_of_type_name(name).unwrap_or(Type::Any)),
            _ => None,
        }
    }

    /// What VBA's `TypeName` (RAS `typeof`) returns for a value of type `t`, when it is fixed.
    pub(super) fn type_name_of(&self, t: &Type) -> Option<String> {
        Some(match t {
            // Only a host type's name is fixed: a RAS class may be renamed in VBA (`Circle` → `Circle_`).
            Type::Class(c, _) if self.prog.classes[*c].kind == ClassKind::Host => {
                self.prog.classes[*c].name.clone()
            }
            Type::Class(..) => return None,
            Type::Map(..) => "Dictionary".into(),
            Type::Enum(_) => "Long".into(),
            Type::Decimal => "Decimal".into(),
            // `TypeName` of an array: the element type and `()` (`"Variant()"`, `"String()"`).
            Type::Array(e) if !e.is_array() => {
                let elem = match &**e {
                    Type::Any | Type::CellValue | Type::Decimal | Type::Error | Type::Union(_) => {
                        "Variant".to_string()
                    }
                    Type::Object | Type::Map(..) | Type::Func(_) => "Object".to_string(),
                    other => self.type_name_of(other)?,
                };
                format!("{elem}()")
            }
            other => other.vba_primitive()?.to_string(),
        })
    }
}
