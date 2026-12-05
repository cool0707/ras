//! Type checking of function bodies, plus the lint rules of spec §6.

use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use ras_syntax::ast::{
    self, BinaryOp, Expr, ExprId, ExprKind, Ident, PassMode, Span, Stmt, StmtKind, UnaryOp,
    Visibility,
};

use crate::collect::{const_int, resolve_type};
use crate::diag::{Diagnostic, Severity};
use crate::intrinsics::{self, Intr};
use crate::model::*;

#[derive(Default)]
struct Scope {
    names: HashMap<String, LocalId>,
    /// Set on the scope that holds an arrow function's parameters.
    lambda: Option<ExprId>,
}

#[derive(Default)]
struct LambdaRet {
    expected: Option<Type>,
    inferred: Option<Type>,
}

#[derive(Default)]
struct FnCtx {
    /// Depth of arrow functions that are the handler of an `on` call (spec §12.2.3): they
    /// may assign to module variables.
    event_handlers: u32,
    fn_id: Option<FnId>,
    class: Option<ClassId>,
    is_static: bool,
    this_local: Option<LocalId>,
    type_params: Vec<TypeParamDef>,
    locals: Vec<LocalDef>,
    scopes: Vec<Scope>,
    ret: Option<Type>,
    inferred: Option<Type>,
    lambda_rets: Vec<LambdaRet>,
    loops: Vec<Option<String>>,
    switch_depth: usize,
    calls: Vec<FnId>,
    var_refs: Vec<VarId>,
    has_loops: bool,
    blockers: Vec<&'static str>,
    cost: u32,
    /// `Main` / module initializer: top-level `let` are module variables.
    is_toplevel: bool,
    /// The target of the assignment being checked (peeled) and whether it is read too
    /// (`+=`, `++`): a property with parameters is assigned to through its setter.
    write_target: Option<(ExprId, bool)>,
    captures: Vec<(LocalId, Span)>,
    /// Inside the arguments of `ws.Range(...)`: unqualified `Cells` / `Range` are auto-qualified.
    qualify_depth: usize,
    in_field_init: bool,
    /// Variables the body assigns `dbNull` to (W0314).
    db_null_names: HashSet<String>,
    /// Locals whose type is narrowed by `instanceof` / `typeof` here (innermost last).
    narrowed: Vec<(LocalId, Type)>,
    /// `x instanceof T` → the resolved `T`.
    instanceof_types: HashMap<ExprId, Type>,
    /// Method of a union-typed receiver (callee member expression) → the methods of the other members.
    union_calls: HashMap<ExprId, Vec<(FnId, HashMap<String, Type>)>>,
    /// Property of a union-typed receiver → (every member's is writable, the type they share).
    union_props: HashMap<ExprId, (bool, Option<Type>)>,
}

/// Narrowed types of locals that hold when a condition is true (or false).
type Facts = Vec<(LocalId, Type)>;

/// A member found on one member type of a union.
enum UnionMember {
    Value {
        res: Res,
        ty: Type,
        writable: bool,
        owner: ClassId,
        public: bool,
    },
    Method {
        f: FnId,
        env: HashMap<String, Type>,
        owner: ClassId,
        public: bool,
    },
}

pub(crate) struct Checker<'a> {
    pub prog: &'a mut Program,
    module: ModuleId,
    fx: FnCtx,
    in_progress: HashSet<FnId>,
    /// Type of the condition checked last (`Self::cond`).
    cond_type: Type,
    /// `a && b` repaired to `a & b` (`Self::repair_bitwise`), by module: its value is a number,
    /// which no other repair of the expression knows yet.
    bitwise: HashSet<(ModuleId, Span)>,
    /// Class fields whose initializers are checked (`Self::check_class_field`): a field whose
    /// type is inferred from its initializer is checked when it is first used.
    fields_checked: HashSet<(ClassId, usize)>,
}

/// How a name or member can be used.
enum Access {
    /// Has a value of this type (variable, field, property, enum member).
    Value(Type),
    /// A function or method; `recv` tells how the receiver is passed.
    Func {
        f: FnId,
        env: HashMap<String, Type>,
        recv: Recv,
    },
    Intrinsic(Intr),
    Dynamic,
    Error,
}

#[derive(Clone, Copy, PartialEq)]
enum Recv {
    None,
    Instance,
    Extension,
}

pub fn check(prog: &mut Program) {
    let mut ck = Checker {
        prog,
        module: 0,
        fx: FnCtx::default(),
        in_progress: HashSet::new(),
        cond_type: Type::Error,
        bitwise: HashSet::new(),
        fields_checked: HashSet::new(),
    };
    for f in 0..ck.prog.fns.len() {
        if matches!(ck.prog.fns[f].kind, FnKind::Main | FnKind::ModInit) {
            ck.ensure_fn(f);
        }
    }
    // A form's `export let` is a field of the form's type (spec §14.11.2): with its type, now
    // that the initializers are checked.
    for c in 0..ck.prog.classes.len() {
        let Some(m) = ck.prog.form_module_of(c) else {
            continue;
        };
        for i in 0..ck.prog.classes[c].fields.len() {
            if ck.prog.classes[c].fields[i].ty != Type::Void {
                continue;
            }
            let name = &ck.prog.classes[c].fields[i].name;
            let vars = &ck.prog.modules[m].vars;
            if let Some(&v) = vars.iter().find(|&&v| ck.prog.vars[v].name == *name) {
                ck.prog.classes[c].fields[i].ty = ck.prog.vars[v].ty.clone();
            }
        }
    }
    for c in 0..ck.prog.classes.len() {
        ck.check_class_fields(c);
    }
    for f in 0..ck.prog.fns.len() {
        ck.ensure_fn(f);
    }
    for c in 0..ck.prog.classes.len() {
        ck.check_implements(c);
        ck.check_struct_members(c);
    }
    ck.check_accessor_pairs();
    ck.lints();
}

/// A value of type `from` can be given where `to` is expected. `in_test`: in a test module
/// (it runs only as JavaScript); `constraint`: the constraint of a type parameter in scope.
pub(crate) fn assignable_in(
    prog: &Program,
    from: &Type,
    to: &Type,
    in_test: bool,
    constraint: &dyn Fn(&str) -> Constraint,
) -> bool {
    use Type::*;
    let rec = |f: &Type, t: &Type| assignable_in(prog, f, t, in_test, constraint);
    if from == to {
        return true;
    }
    match (from, to) {
        (Error, _) | (_, Error) => true,
        (Void, _) | (_, Void) | (Ns(_), _) | (_, Ns(_)) => false,
        // Structs (and arrays of them) cannot be stored in a Variant.
        // (A test only runs as JavaScript, where a struct is an object like any other.)
        (f, t) | (t, f) if t.is_any() && f.has_struct() => in_test,
        (_, t) | (t, _) if t.is_any() => true,
        // `A | B` fits where each of its members fits; a value fits a union when it fits one of the members.
        (Union(fs), _) => fs.iter().all(|f| rec(f, to)),
        (Null, Union(ts)) => ts.iter().any(|t| t.is_object()),
        (_, Union(ts)) => ts.iter().any(|t| rec(from, t)),
        (Null, t) => {
            t.is_object() || matches!(t, Param(p) if constraint(p) == Constraint::ObjectType)
        }
        (Byte, Short | Int | Long | Float | Double | Currency | Decimal) => true,
        (Short, Int | Long | Float | Double | Currency | Decimal) => true,
        (Int, Long | Float | Double | Currency | Decimal | Ptr) => true,
        (Long, Float | Double | Decimal) => true,
        (Float, Double) => true,
        (Enum(_), Int | Long | Double | Float) => true,
        (Byte | Short | Int, Enum(_)) => true,
        (Str, WStr | AStr) => true,
        // The element type of a host collection (`Excel.Sheets<T>`) is a typing aid: the COM interface is the same.
        (Class(a, _), Class(b, _)) if a == b && prog.classes[*a].kind == ClassKind::Host => true,
        (Class(a, aa), Class(b, bb)) => {
            (a == b && aa == bb) || (a != b && prog.class_conforms(*a, *b))
        }
        (Class(..) | Map(..) | Func(_), Object) => true,
        (Object, Class(..) | Map(..) | Func(_)) => true,
        (Array(a), Array(b)) => a.is_error() || b.is_error(),
        (Func(a), Func(b)) => {
            a.params.len() <= b.params.len()
                && a.params.iter().zip(b.params.iter()).all(|(x, y)| rec(y, x))
                && (b.ret == Void || rec(&a.ret, &b.ret))
        }
        _ => false,
    }
}

/// The RAS type of an argument of an event, from its VBA type (`Integer` → `short`, `Range` →
/// `Excel.Range`, `MSForms.ReturnBoolean` as it is). `any` for a type that is not known.
pub(crate) fn event_param_type(prog: &Program, vba: &str) -> Type {
    match vba {
        "Integer" => Type::Short,
        "Long" => Type::Int,
        "Single" => Type::Float,
        "Double" => Type::Double,
        "String" => Type::Str,
        "Boolean" => Type::Bool,
        "Object" => Type::Object,
        "Variant" => Type::Any,
        other => {
            let (ns, name) = other.split_once('.').unwrap_or(("Excel", other));
            match prog.namespaces.get(ns).and_then(|n| n.get(name)) {
                Some(Sym::Class(c)) => Type::Class(*c, Vec::new()),
                Some(Sym::Enum(e)) => Type::Enum(*e),
                _ => Type::Any,
            }
        }
    }
}

fn has_named(args: &[Expr]) -> bool {
    args.iter()
        .any(|a| matches!(a.kind, ExprKind::NamedArg { .. }))
}

/// A parameter as named arguments see it (spec §3.3).
struct NamedParam {
    name: String,
    required: bool,
    rest: bool,
}

/// The value of an argument, without its name.
fn named_value(a: &Expr) -> &Expr {
    match &a.kind {
        ExprKind::NamedArg { value, .. } => value,
        _ => a,
    }
}

fn is_lambda(e: &Expr) -> bool {
    matches!(e.peel().kind, ExprKind::Arrow(_))
}

impl Checker<'_> {
    // ------------------------------------------------------------------ plumbing

    fn diag(
        &mut self,
        severity: Severity,
        span: Span,
        code: &'static str,
        message: impl Into<String>,
    ) {
        // Tests only run as JavaScript, where an arrow function is a closure: the hooks and
        // tests of a `describe` share its variables (spec §14.12.3).
        if matches!(code, "E0320" | "E0322") && self.prog.modules[self.module].is_test() {
            return;
        }
        self.prog.diagnostics.push(Diagnostic {
            severity,
            code,
            message: message.into(),
            module: Some(self.module),
            span,
        });
    }

    fn err(&mut self, span: Span, code: &'static str, message: impl Into<String>) {
        self.diag(Severity::Error, span, code, message);
    }

    fn warn(&mut self, span: Span, code: &'static str, message: impl Into<String>) {
        self.diag(Severity::Warning, span, code, message);
    }

    /// Records how the error `code` at `span` is corrected in code converted from VBA, so that
    /// it does what the VBA did (`Program::repairs`).
    fn repair(&mut self, span: Span, code: &'static str, replacement: impl Into<String>) {
        self.prog.repairs.push(crate::diag::Fix {
            module: self.module,
            span,
            replacement: replacement.into(),
            code,
        });
    }

    /// The source text of `span`.
    fn source(&self, span: Span) -> String {
        let text = &self.prog.modules[self.module].text;
        text.get(u32::from(span.start()) as usize..u32::from(span.end()) as usize)
            .unwrap_or_default()
            .to_string()
    }

    /// The source of `e`, in parentheses unless a member, a cast or an operator can follow it as it is.
    fn source_operand(&self, e: &Expr) -> String {
        let text = self.source(e.span);
        match e.kind {
            ExprKind::Name(_)
            | ExprKind::This
            | ExprKind::Paren(_)
            | ExprKind::Call { .. }
            | ExprKind::Member { .. }
            | ExprKind::Index { .. }
            | ExprKind::Str(_)
            | ExprKind::Template(_)
            | ExprKind::Regex(_)
            | ExprKind::Bool(_)
            | ExprKind::Int { .. }
            | ExprKind::Float { .. } => text,
            _ => format!("({text})"),
        }
    }

    /// The member VBA reads when an object of type `t` is used as a value (`Range` → `value`,
    /// and the `MSForms.ReturnInteger` and the like of the events' arguments → `value`).
    fn default_value_member(&self, t: &Type) -> Option<&'static str> {
        let Type::Class(c, _) = t else { return None };
        let def = &self.prog.classes[*c];
        if def.kind != ClassKind::Host {
            return None;
        }
        let returned = def.namespace.as_deref() == Some("MSForms")
            && matches!(
                def.name.as_str(),
                "ReturnBoolean"
                    | "ReturnInteger"
                    | "ReturnSingle"
                    | "ReturnString"
                    | "ReturnEffect"
            );
        (def.name == "Range" || returned).then_some("value")
    }

    /// The hint of an error on `e` of type `t`, which VBA would read through its default member:
    /// "（`keyCode.value` で値を使ってください）". Empty for the other types.
    fn default_value_hint(&self, e: &Expr, t: &Type) -> String {
        match self.default_value_member(t) {
            Some(member) => ras_i18n::trf!(
                "（値は `{}.{}` で使ってください）",
                ". Use `{}.{}` for its value",
                self.source_operand(e),
                member
            ),
            None => String::new(),
        }
    }

    /// [`Self::default_value_hint`] for either operand of a comparison with a value.
    fn comparison_hint(&self, a: &Type, b: &Type, lhs: &Expr, rhs: &Expr) -> String {
        for (t, e, other) in [(a, lhs, b), (b, rhs, a)] {
            if !other.is_object() && *other != Type::Null {
                let hint = self.default_value_hint(e, t);
                if !hint.is_empty() {
                    return hint;
                }
            }
        }
        String::new()
    }

    /// Repairs `e` of type `from` used where `to` is wanted, as VBA's implicit conversions do:
    /// the default member of a `Range`, `CLng` and the like between numbers, strings, dates and
    /// booleans.
    fn repair_conversion(&mut self, e: &Expr, from: &Type, to: &Type) {
        // (Not twice: a cast that does not help stays an error.)
        if matches!(e.peel().kind, ExprKind::As { .. }) || self.repaired_bitwise(e) {
            return;
        }
        if let Some(member) = self.default_value_member(from) {
            if !to.is_object() {
                self.repair(
                    e.span,
                    "E0301",
                    format!("{}.{member}", self.source_operand(e)),
                );
            }
            return;
        }
        let scalar = |t: &Type| {
            t.is_numeric() || matches!(t, Type::Str | Type::Bool | Type::Date | Type::Enum(_))
        };
        if !scalar(from) || !scalar(to) {
            return;
        }
        // `true` stored in a number is -1.
        if let (ExprKind::Bool(b), true) = (&e.peel().kind, to.is_numeric()) {
            self.repair(e.span, "E0301", if *b { "-1" } else { "0" });
            return;
        }
        // A Boolean stored in a number: True is -1 in VBA (`as int` gives 1).
        if *from == Type::Bool && (to.is_numeric() || matches!(to, Type::Enum(_))) {
            if matches!(e.peel().kind, ExprKind::Ternary { .. }) {
                return;
            }
            let fixed = format!("({} ? -1 : 0)", self.source_operand(e));
            self.repair(e.span, "E0301", fixed);
            return;
        }
        // A number stored in a Boolean: true unless 0.
        if *to == Type::Bool && (from.is_numeric() || matches!(from, Type::Enum(_))) {
            self.repair(e.span, "E0301", format!("{} != 0", self.source_operand(e)));
            return;
        }
        // To and from a string: the conversion functions of VBA.
        let function = match (from, to) {
            (_, Type::Str) => Some("cStr"),
            (Type::Str, Type::Int | Type::Enum(_)) => Some("cLng"),
            (Type::Str, Type::Short) => Some("cInt"),
            (Type::Str, Type::Byte) => Some("cByte"),
            (Type::Str, Type::Double) => Some("cDbl"),
            (Type::Str, Type::Float) => Some("cSng"),
            (Type::Str, Type::Currency) => Some("cCur"),
            (Type::Str, Type::Date) => Some("cDate"),
            (Type::Str, Type::Bool) => Some("cBool"),
            // (A number is the days since 1899-12-30.)
            (n, Type::Date) if n.is_numeric() => Some("cDate"),
            _ => None,
        };
        if let Some(function) = function {
            if matches!(&e.peel().kind, ExprKind::Call { callee, .. }
                if matches!(&callee.kind, ExprKind::Name(n) if n.text == function))
            {
                return;
            }
            self.repair(
                e.span,
                "E0301",
                format!("{function}({})", self.source(e.span)),
            );
            return;
        }
        let target = self.show(to);
        self.repair(
            e.span,
            "E0301",
            format!("{} as {target}", self.source_operand(e)),
        );
    }

    fn show(&self, t: &Type) -> String {
        self.prog.show(t)
    }

    fn info(&mut self) -> &mut TypeInfo {
        &mut self.prog.modules[self.module].info
    }

    /// The value of a constant expression: literals, and whole-number arithmetic and string
    /// concatenation with the constants declared before (`const first = header + 1`).
    fn const_fold(&self, e: &Expr) -> Option<ConstVal> {
        if let Some(v) = const_value(e) {
            return Some(v);
        }
        match &e.peel().kind {
            ExprKind::Name(_) => match self.prog.modules[self.module].info.res.get(&e.peel().id) {
                Some(Res::Global(v)) if self.prog.vars[*v].is_const => {
                    self.prog.vars[*v].const_value.clone()
                }
                _ => None,
            },
            ExprKind::Binary { op, lhs, rhs } => {
                match (self.const_fold(lhs)?, self.const_fold(rhs)?) {
                    (ConstVal::Int(a), ConstVal::Int(b)) => {
                        let v = match op {
                            BinaryOp::Add => a.checked_add(b)?,
                            BinaryOp::Sub => a.checked_sub(b)?,
                            BinaryOp::Mul => a.checked_mul(b)?,
                            _ => return None,
                        };
                        i32::try_from(v).ok().map(|_| ConstVal::Int(v))
                    }
                    (ConstVal::Str(a), ConstVal::Str(b)) if *op == BinaryOp::Add => {
                        Some(ConstVal::Str(a + &b))
                    }
                    _ => None,
                }
            }
            _ => None,
        }
    }

    fn set_res(&mut self, id: ExprId, res: Res) {
        self.info().res.insert(id, res);
    }

    // ------------------------------------------------------------------ type relations

    pub(crate) fn assignable(&self, from: &Type, to: &Type) -> bool {
        assignable_in(
            self.prog,
            from,
            to,
            self.prog.modules[self.module].is_test(),
            &|p| self.constraint_of(p),
        )
    }

    fn constraint_of(&self, param: &str) -> Constraint {
        self.fx
            .type_params
            .iter()
            .find(|p| p.name == param)
            .map(|p| p.constraint.clone())
            .unwrap_or(Constraint::None)
    }

    fn satisfies(&self, ty: &Type, c: &Constraint) -> bool {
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

    fn is_numeric(&self, t: &Type) -> bool {
        t.is_numeric()
            || matches!(t, Type::Any | Type::CellValue | Type::Error)
            || matches!(t, Type::Param(p) if self.constraint_of(p) == Constraint::Numeric)
    }

    /// C#-style binary numeric promotion (spec §2.3). `None` when the mix needs an explicit cast.
    fn promote(&self, a: &Type, b: &Type) -> Option<Type> {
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

    fn unify(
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
    fn lint_db_null_comparison(&mut self, span: Span, lhs: &Expr, rhs: &Expr, a: &Type, b: &Type) {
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
    fn warn_cell_value(&mut self, e: &Expr, t: &Type, what: &str) {
        if *t != Type::CellValue || self.prog.modules[self.module].is_test() {
            return;
        }
        let shown = cell_value_label(e);
        self.warn(e.span, "W0313", ras_i18n::trf!("`{shown}` は `cellValue`（セルのエラー値 `#N/A` などのことがある値）です。そのまま{what}と、エラー値のとき実行時エラー（型が一致しません）になります。`isError()` で確かめて絞り込むか、`Excel.errorToNull()` で `any` にしてください", "`{shown}` is a `cellValue` (it may hold a cell error value such as `#N/A`), so {what} without a check raises a run-time error (type mismatch) when it holds an error value. Narrow it with `isError()`, or make it `any` with `Excel.errorToNull()`."));
    }

    /// Reports an error unless a value of type `from` (expression `e`) can be stored into `to`.
    fn coerce(&mut self, e: &Expr, from: &Type, to: &Type) {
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
    fn implicit_narrowing(&mut self, span: Span, from: &Type, to: &Type) -> bool {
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

    fn unify_branches(&mut self, span: Span, a: &Type, b: &Type) -> Type {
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

    fn push_scope(&mut self) {
        self.fx.scopes.push(Scope::default());
    }

    fn pop_scope(&mut self) {
        self.fx.scopes.pop();
    }

    fn declare_local(&mut self, name: &Ident, ty: Type, kind: LocalKind) -> LocalId {
        let id = self.fx.locals.len();
        self.fx.locals.push(LocalDef {
            name: name.text.clone(),
            ty,
            kind,
            byref: false,
            reassigned: false,
            captured: false,
            span: name.span,
            used: false,
        });
        if name.text.is_empty() {
            return id;
        }
        let dup = self
            .fx
            .scopes
            .last()
            .is_some_and(|s| s.names.contains_key(&name.text));
        if dup {
            self.err(
                name.span,
                "E0101",
                ras_i18n::trf!(
                    "`{}` はこのスコープで既に宣言されています",
                    "`{}` is already declared in this scope",
                    name.text
                ),
            );
        }
        if let Some(s) = self.fx.scopes.last_mut() {
            s.names.insert(name.text.clone(), id);
        }
        let offset = u32::from(name.span.start());
        self.info().decl_locals.insert(offset, id);
        id
    }

    /// Finds a local; also returns the arrow functions whose boundary the reference crosses.
    fn lookup_local(&self, name: &str) -> Option<(LocalId, Vec<ExprId>)> {
        let mut crossed = Vec::new();
        for scope in self.fx.scopes.iter().rev() {
            if let Some(&id) = scope.names.get(name) {
                return Some((id, crossed));
            }
            if let Some(l) = scope.lambda {
                crossed.push(l);
            }
        }
        None
    }

    fn lookup_sym(&self, name: &str) -> Option<Sym> {
        self.prog.modules[self.module]
            .scope
            .get(name)
            .or_else(|| self.prog.globals.get(name))
            .cloned()
    }

    fn current_lambda(&self) -> Option<ExprId> {
        self.fx.scopes.iter().rev().find_map(|s| s.lambda)
    }

    // ------------------------------------------------------------------ functions

    pub(crate) fn ensure_fn(&mut self, f: FnId) {
        if self.prog.fns[f].checked || self.in_progress.contains(&f) {
            return;
        }
        let Some(decl) = self.prog.fns[f].decl.clone() else {
            self.prog.fns[f].checked = true;
            return;
        };
        let Some(body) = &decl.body else {
            self.prog.fns[f].checked = true;
            return;
        };
        self.in_progress.insert(f);
        let saved_module = self.module;
        let saved_fx = std::mem::take(&mut self.fx);
        let def = self.prog.fns[f].clone();
        self.module = def.module;
        let (class, is_static) = match def.kind {
            FnKind::Method { class, is_static }
            | FnKind::Getter { class, is_static }
            | FnKind::Setter { class, is_static } => (Some(class), is_static),
            FnKind::Ctor { class } => (Some(class), false),
            // A form's code-behind: `this` is the form (spec §14.11.2).
            FnKind::Free | FnKind::ModInit if !def.is_extension => (
                self.prog.modules[def.module]
                    .form
                    .as_ref()
                    .and_then(|f| f.class),
                false,
            ),
            _ => (None, false),
        };
        let mut type_params = class
            .map(|c| self.prog.classes[c].type_params.clone())
            .unwrap_or_default();
        type_params.extend(def.type_params.iter().cloned());
        self.fx = FnCtx {
            fn_id: Some(f),
            class,
            is_static,
            type_params,
            locals: def.locals.clone(),
            ret: def.ret.clone(),
            is_toplevel: matches!(def.kind, FnKind::Main | FnKind::ModInit),
            ..Default::default()
        };
        self.push_scope();
        for (i, p) in decl.params.iter().enumerate() {
            if p.is_this {
                self.fx.this_local = Some(i);
            } else if !p.name.text.is_empty()
                && self.fx.scopes[0]
                    .names
                    .insert(p.name.text.clone(), i)
                    .is_some()
            {
                self.err(
                    p.name.span,
                    "E0101",
                    ras_i18n::trf!(
                        "引数 `{}` が重複しています",
                        "Duplicate argument `{}`",
                        p.name.text
                    ),
                );
            }
            let offset = u32::from(p.name.span.start());
            self.info().decl_locals.insert(offset, i);
        }
        for (i, p) in decl.params.iter().enumerate() {
            if let Some(d) = &p.default {
                let pt = def.params[i].ty.clone();
                let t = self.value(d, Some(&pt));
                self.coerce(d, &t, &pt);
            }
        }
        self.fx.db_null_names = db_null_names(&body.stmts);
        self.stmts(&body.stmts);
        self.pop_scope();
        self.share_regexes(&body.stmts);

        let ret = match &def.ret {
            Some(t) => t.clone(),
            None => self.fx.inferred.clone().unwrap_or(Type::Void),
        };
        if ret != Type::Void
            && !ret.is_error()
            && !matches!(def.kind, FnKind::Ctor { .. })
            && !always_returns(&body.stmts)
        {
            self.warn(
                def.name_span,
                "W0310",
                ras_i18n::trf!(
                    "`{}`: 値を返さずに終了する経路があります（その場合は型の既定値が返ります）",
                    "`{}`: some paths end without returning a value (they return the default value of the type)",
                    def.name
                ),
            );
        }
        for (local, span) in std::mem::take(&mut self.fx.captures) {
            let l = &self.fx.locals[local];
            if l.reassigned && l.kind != LocalKind::Const {
                let name = l.name.clone();
                self.err(span, "E0320", ras_i18n::trf!("アロー関数から参照できるのは再代入されない変数だけです（`{name}` は再代入されています）", "An arrow function can only refer to variables that are not reassigned (`{name}` is reassigned)"));
            }
        }
        let fx = std::mem::replace(&mut self.fx, saved_fx);
        let d = &mut self.prog.fns[f];
        d.locals = fx.locals;
        d.ret = Some(ret);
        d.calls = fx.calls;
        d.var_refs = fx.var_refs;
        d.has_loops = fx.has_loops;
        d.inline_blockers = fx.blockers;
        d.cost = fx.cost;
        d.checked = true;
        self.module = saved_module;
        self.in_progress.remove(&f);
    }

    /// Return type of a function, checking its body first when it has to be inferred.
    fn fn_ret(&mut self, f: FnId, span: Span) -> Type {
        if self.prog.fns[f].ret.is_none() {
            if self.in_progress.contains(&f) {
                let name = self.prog.fns[f].name.clone();
                self.err(
                    span,
                    "E0330",
                    ras_i18n::trf!(
                        "再帰する関数 `{name}` には戻り値の型注釈が必要です",
                        "The recursive function `{name}` needs a return type annotation"
                    ),
                );
                return Type::Error;
            }
            self.ensure_fn(f);
        }
        self.prog.fns[f].ret_ty()
    }

    fn var_type(&mut self, v: VarId, span: Span) -> Type {
        if self.prog.vars[v].ty == Type::Void {
            // Inferred from the initializer, which runs in the module's Main / initializer.
            let m = self.prog.vars[v].module;
            let init = self.prog.modules[m]
                .main_fn
                .or(self.prog.modules[m].init_fn);
            match init {
                Some(f) if !self.in_progress.contains(&f) => self.ensure_fn(f),
                _ => {}
            }
            if self.prog.vars[v].ty == Type::Void {
                let name = self.prog.vars[v].name.clone();
                self.err(span, "E0331", ras_i18n::trf!("`{name}` の型を推論できません（初期化より前に参照されています）。型注釈を付けてください", "Cannot infer the type of `{name}` (it is referred to before it is initialized). Add a type annotation."));
                self.prog.vars[v].ty = Type::Error;
            }
        }
        self.prog.vars[v].ty.clone()
    }

    /// The getter and the setter of a property agree (spec §3.6): the same parameters before
    /// the setter's value, whose type is the getter's. VBA rejects `Property Get` / `Let`
    /// procedures that differ.
    fn check_accessor_pairs(&mut self) {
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

    fn check_class_fields(&mut self, c: ClassId) {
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
    fn check_class_field(&mut self, c: ClassId, i: usize) {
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
    fn check_struct_members(&mut self, c: ClassId) {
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

    fn check_implements(&mut self, c: ClassId) {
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

    fn block(&mut self, b: &ast::Block) {
        self.push_scope();
        self.stmts(&b.stmts);
        self.pop_scope();
    }

    /// A statement list. After `if (!(x instanceof T)) return;` the rest of the list sees `x` as `T`.
    fn stmts(&mut self, stmts: &[Stmt]) {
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
    fn with_facts<R>(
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
    fn stable_facts(&self, facts: Facts, assigned: &mut dyn FnMut(&str) -> bool) -> Facts {
        facts
            .into_iter()
            .filter(|(l, _)| !assigned(&self.fx.locals[*l].name))
            .collect()
    }

    // ------------------------------------------------------------------ narrowing (spec §2.6.4)

    /// The current type of a local: its declared type unless narrowed here.
    fn local_ty(&self, l: LocalId) -> Type {
        self.fx
            .narrowed
            .iter()
            .rev()
            .find(|(x, _)| *x == l)
            .map(|(_, t)| t.clone())
            .unwrap_or_else(|| self.fx.locals[l].ty.clone())
    }

    fn fact_ty(&self, env: &Facts, l: LocalId) -> Type {
        env.iter()
            .rev()
            .find(|(x, _)| *x == l)
            .map(|(_, t)| t.clone())
            .unwrap_or_else(|| self.local_ty(l))
    }

    /// A local variable or parameter that a type guard can narrow.
    fn guarded_local(&self, e: &Expr) -> Option<LocalId> {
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
    fn guard_facts(&self, cond: &Expr, env: &Facts) -> (Facts, Facts) {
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
                    self.fx.instanceof_types.get(&cond.id),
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

    /// `a` is always an instance of `b`.
    fn is_subtype(&self, a: &Type, b: &Type) -> bool {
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
    fn narrow_to(&self, cur: &Type, target: &Type) -> Type {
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
    fn narrow_away(&self, cur: &Type, drop: impl Fn(&Type) -> bool) -> Option<Type> {
        let ms = cur.union_members()?;
        let rest: Vec<Type> = ms.iter().filter(|m| !drop(m)).cloned().collect();
        (rest.len() < ms.len() && !rest.is_empty()).then(|| Type::union(rest))
    }

    /// `typeof x == "String"`: the members of `cur` whose values have that `TypeName`.
    fn narrow_typeof(&self, cur: &Type, name: &str) -> Option<Type> {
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
    fn type_name_of(&self, t: &Type) -> Option<String> {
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
            other => crate::query::vba_type(other)
                .filter(|n| !matches!(*n, "Variant" | "Object" | "LongPtr"))?
                .to_string(),
        })
    }

    fn scoped_stmt(&mut self, s: &Stmt) {
        match &s.kind {
            StmtKind::Block(b) => self.block(b),
            _ => {
                self.push_scope();
                self.stmt(s);
                self.pop_scope();
            }
        }
    }

    fn cond(&mut self, e: &Expr) {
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

    fn loop_decorators(&mut self, decorators: &[ast::Decorator]) {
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

    fn stmt(&mut self, s: &Stmt) {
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

    fn labeled_loop(&mut self, label: &Ident, body: &Stmt) {
        // Re-implements the loop push so that the entry carries the label.
        let depth = self.fx.loops.len();
        self.fx.loops.push(Some(label.text.clone()));
        // Mark: the nested statement will push another entry; keep ours below it.
        self.stmt(body);
        self.fx.loops.truncate(depth);
    }

    fn error_type(&mut self) -> Type {
        match self.prog.globals.get("RAS_Error") {
            Some(Sym::Class(c)) => Type::Class(*c, Vec::new()),
            _ => Type::Any,
        }
    }

    fn var_stmt(&mut self, v: &ast::VarDecl) {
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
    fn share_regexes(&mut self, body: &[Stmt]) {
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

    /// Checks an expression that must produce a value.
    fn value(&mut self, e: &Expr, expect: Option<&Type>) -> Type {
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

    fn expr(&mut self, e: &Expr, expect: Option<&Type>) -> Type {
        self.fx.cost += 1;
        let t = self.expr_inner(e, expect);
        let info = self.info();
        if let Some(slot) = info.expr_types.get_mut(e.id as usize) {
            *slot = t.clone();
        }
        t
    }

    fn comparable(&self, a: &Type, b: &Type, equality: bool) -> bool {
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

    fn expr_inner(&mut self, e: &Expr, expect: Option<&Type>) -> Type {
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
                self.fx.instanceof_types.insert(e.id, target.clone());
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
    fn struct_literal(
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

    fn stringifiable(&self, t: &Type) -> bool {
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

    fn castable(&self, from: &Type, to: &Type) -> bool {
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

    fn capture(&mut self, local: LocalId, lambdas: &[ExprId], span: Span) {
        self.fx.locals[local].captured = true;
        self.fx.captures.push((local, span));
        for lam in lambdas {
            let list = self.info().lambda_captures.entry(*lam).or_default();
            if !list.contains(&local) {
                list.push(local);
            }
        }
    }

    fn name_access(&mut self, e: &Expr, id: &Ident) -> Access {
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
    fn accessors(&self, f: FnId) -> (Option<FnId>, Option<FnId>) {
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
    fn property_access(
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
    fn check_readable(&mut self, e: &Expr, name: &str) {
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

    fn is_host_sym(&self, s: &Sym) -> bool {
        match s {
            Sym::Var(v) => self.prog.vars[*v].declared,
            Sym::Fn(f) => matches!(self.prog.fns[*f].kind, FnKind::Host { .. }),
            _ => false,
        }
    }

    /// A bundled host name written with another casing (usually the type library's `Cells`).
    /// Whether the controls on the sheets are known (the project's workbook was read): a member
    /// a sheet does not have is then an error, not a late-bound call (spec §12.2.1).
    fn knows_document_members(&self, _module: ModuleId) -> bool {
        self.prog.config.sheet_controls_known
    }

    fn warn_host_case(&mut self, written: &Ident, js: &str) {
        self.warn(written.span, "W0304", ras_i18n::trf!("`{}` は RAS では `{js}` と書きます（Excel / VBA のメンバーは camelCase で参照します）", "`{}` is written `{js}` in RAS (Excel / VBA members are referred to in camelCase)", written.text));
        self.prog.fixes.push(crate::diag::Fix {
            module: self.module,
            span: written.span,
            replacement: js.to_string(),
            code: "W0304",
        });
    }

    /// The RAS name of the member of host class `c` that VBA would find for `name` (ignoring case).
    fn host_member_ci(&self, c: ClassId, name: &str) -> Option<String> {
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
    fn lint_host_global(&mut self, e: &Expr, name: &str, shown: &str) {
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

    fn class_member(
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
    fn find_ext(&mut self, recv: &Type, name: &Ident) -> Option<(FnId, HashMap<String, Type>)> {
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

    fn best_ext(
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

    fn ext_access(&mut self, e: &Expr, recv: &Type, name: &Ident) -> Option<Access> {
        let (f, env) = self.find_ext(recv, name)?;
        self.set_res(e.id, Res::ExtMethod(f));
        Some(Access::Func {
            f,
            env,
            recv: Recv::Extension,
        })
    }

    fn member_access(&mut self, e: &Expr, object: &Expr, ot: &Type, name: &Ident) -> Access {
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
                    Type::Bool => (name.text == "toString").then_some(Intr::BoolToString),
                    Type::Date => (name.text == "toString").then_some(Intr::DateToString),
                    t if t.is_numeric() => match name.text.as_str() {
                        "toString" => Some(Intr::NumToString),
                        "toFixed" => Some(Intr::NumToFixed),
                        _ => None,
                    },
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
    fn lookup_instance_member(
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
    fn union_member_access(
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
    fn union_call_ret(&self, callee: ExprId, ret: Type) -> Type {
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
    fn check_union_call(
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

    /// Checks an assignment target and returns its type.
    /// `reads`: the target is read too (`+=`, `++`).
    fn lvalue(&mut self, target: &Expr, reads: bool) -> Type {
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
    fn host_property_value(&mut self, target: &Expr, t: &Type) -> Type {
        if let Some(v) = self.prog.default_value_type(t) {
            return v;
        }
        if t.is_object() && !t.is_error() {
            self.err(target.span, "E0325", ras_i18n::trf!("ここには代入できません（`{}` を返すプロパティです。代入するメンバーを書いてください）", "Cannot assign here (it is a property that returns `{}`; write the member to assign to)", self.show(t)));
            return Type::Error;
        }
        t.clone()
    }

    fn binary(&mut self, e: &Expr, op: BinaryOp, lhs: &Expr, rhs: &Expr) -> Type {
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
    fn repair_comparison(&mut self, a: &Type, b: &Type, lhs: &Expr, rhs: &Expr) {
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
            } else if *t == Type::Str && self.is_numeric(other) {
                // A string compared with a number is compared as a number.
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
    fn repaired_bitwise(&self, e: &Expr) -> bool {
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
    fn repair_bitwise(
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
    fn lint_typeof_name(&mut self, lhs: &Expr, rhs: &Expr) {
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

    fn binary_types(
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
    fn check_const_overflow(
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

    fn arrow(&mut self, e: &Expr, arrow: &ast::ArrowFn, expect: Option<&Type>) -> Type {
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

    fn call(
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
    fn property_call(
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
    fn lint_member_call(&mut self, callee: &Expr) {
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
    fn check_fn_call(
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

    fn has_unbound(&self, t: &Type, tparams: &[TypeParamDef], env: &HashMap<String, Type>) -> bool {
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
    fn subst_bound(&self, t: &Type, tparams: &[TypeParamDef], env: &HashMap<String, Type>) -> Type {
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
    fn byref_arg(&mut self, a: &Expr, at: &Type, want: &Type, what: &str) {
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

    fn new_expr(&mut self, e: &Expr, ty: &ast::TypeRef, args: &[Expr]) -> Type {
        if !has_named(args) {
            return self.new_expr_inner(e, ty, args);
        }
        let builtin = matches!(ty, ast::TypeRef::Named { path, .. } if path.len() == 1 && matches!(path[0].text.as_str(), "Error" | "Map" | "Array"));
        let resolved = if builtin {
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
    fn reorder_named(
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
    fn reorder_named_params(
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

    fn new_expr_inner(&mut self, e: &Expr, ty: &ast::TypeRef, args: &[Expr]) -> Type {
        // Built-in constructors.
        if let ast::TypeRef::Named {
            path, args: targs, ..
        } = ty
        {
            if path.len() == 1 {
                match path[0].text.as_str() {
                    "Error" => {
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
                    "Array" => {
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
                    "Map" => {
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
                    _ => {}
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

    /// `new frmInput(args)`: a new instance of a form, its `constructor` called with `args`.
    fn new_form(&mut self, e: &Expr, c: ClassId, args: &[Expr], t: Type) -> Type {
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

    fn form_of(&self, recv: Option<&Type>) -> Option<ModuleId> {
        match recv {
            Some(Type::Class(c, _)) => self.prog.form_module_of(*c),
            _ => None,
        }
    }

    /// `form.showModal()`: what `this.close(value)` of the form's code-behind passes.
    fn form_show_modal(&mut self, call: &Expr, recv: Option<&Type>, args: &[Expr]) -> Type {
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
    fn form_close(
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

    fn arg_count(&mut self, call: &Expr, args: &[Expr], min: usize, max: usize) -> bool {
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
    fn range_bound(&mut self, x: &Expr) -> Type {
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
    fn range_index(&mut self, ot: &Type, index: &Expr) -> Type {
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
    fn range_iter(&mut self, iter: &Expr) -> Type {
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

    fn arg(&mut self, args: &[Expr], i: usize, want: &Type) -> Type {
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
    fn lambda_arg(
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
    fn event_param_type(&self, vba: &str) -> Type {
        event_param_type(self.prog, vba)
    }

    /// The function `e` names, when it is the name of a function of the project (`refresh`,
    /// `report.refresh`, `Sheet1.refresh`) and not a value.
    fn function_name(&mut self, e: &Expr) -> Option<FnId> {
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
    fn skip_handler(&mut self, handler: &Expr) {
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
    fn event_on(&mut self, call: &Expr, recv: Option<&Type>, args: &[Expr]) -> Type {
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
                    if crate::lower::listen_target(self.prog, *c).is_none()
                        && (any_control(self.prog, m)
                            || crate::lower::listen_target(self.prog, m).is_some()) =>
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
                let Some(crate::lower::ListenTarget::Events(_, own)) =
                    crate::lower::listen_target(self.prog, c)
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
            Some(crate::lower::ListenTarget::Events(class, events))
        } else {
            crate::lower::listen_target(self.prog, class)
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
            Some(crate::lower::ListenTarget::OnAction) => {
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
            Some(crate::lower::ListenTarget::Events(event_class, events)) => {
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

    fn intrinsic_call(
        &mut self,
        call: &Expr,
        intr: Intr,
        recv_expr: Option<&Expr>,
        recv: Option<&Type>,
        args: &[Expr],
        expect: Option<&Type>,
    ) -> Type {
        use Intr::*;
        let _ = expect;
        // The callback methods of a 2-D array take it a row (`T[]`) at a time; `filter` keeps
        // rows, so it gives the same 2-D type.
        let rows = recv.is_some_and(|t| t.dims() == 2) && (intr.row_wise() || intr == ArrPush);
        let elem = match recv.and_then(|t| t.elem().cloned()) {
            Some(t) if rows => Type::array(t),
            Some(t) => t,
            None => Type::Error,
        };
        let recv_ty = recv.cloned();
        let arr = || match &recv_ty {
            Some(t) if rows => t.clone(),
            _ => Type::array(elem.clone()),
        };
        if recv.is_some_and(|t| t.is_array()) && elem.has_struct() {
            // These go through run-time helpers that take the array as a Variant.
            if matches!(
                intr,
                ArrIndexOf | ArrIncludes | ArrJoin | ArrSort | ArrReverse
            ) {
                self.err(call.span, "E0393", ras_i18n::tr!("構造体の配列では `indexOf` / `includes` / `join` / `sort` / `reverse` を使えません。ループか `findIndex` などのコールバック付きメソッドを使ってください", "`indexOf` / `includes` / `join` / `sort` / `reverse` cannot be used on arrays of structs. Use a loop or a method with a callback such as `findIndex`."));
                for a in args {
                    self.expr(a, None);
                }
                return Type::Error;
            }
            if intr.takes_lambda() && args.first().is_some_and(|a| !is_lambda(a)) {
                self.err(args[0].span, "E0393", ras_i18n::tr!("構造体の配列のコールバックには、アロー関数を直接書いてください（変数に入れた関数は使えません）", "Write an arrow function directly as the callback of an array of structs (a function stored in a variable cannot be used)"));
            }
        }
        // Mutating array methods need an assignable receiver.
        if matches!(intr, ArrPush | ArrPop | ArrSort | ArrReverse | ArrClear) {
            if let Some(r) = recv_expr {
                self.mutable_array_receiver(r);
            }
        }
        match intr {
            ArrLength | ArrRows | ArrCols | StrLength | MapSize => Type::Int,
            CollToArray => {
                self.arg_count(call, args, 0, 0);
                arr()
            }
            ArrPush => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &elem);
                }
                Type::Void
            }
            ArrPop => {
                self.arg_count(call, args, 0, 0);
                elem
            }
            ArrMap => {
                if !self.arg_count(call, args, 1, 1) {
                    return Type::Error;
                }
                let r = self.lambda_arg(args, 0, vec![elem, Type::Int], None);
                if r == Type::Void {
                    self.err(
                        args[0].span,
                        "E0370",
                        ras_i18n::tr!(
                            "`map` のコールバックは値を返す必要があります",
                            "The callback of `map` must return a value"
                        ),
                    );
                    return Type::Error;
                }
                // An array a row gives a 2-D array; there are no arrays of more dimensions.
                if r.dims() == 2 {
                    self.err(
                        args[0].span,
                        "E0370",
                        ras_i18n::tr!(
                            "`map` のコールバックは 2 次元配列を返せません（結果が 3 次元になるため）",
                            "The callback of `map` cannot return a 2-D array (the result would have three dimensions)"
                        ),
                    );
                    return Type::Error;
                }
                Type::array(r)
            }
            ArrFilter => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem.clone(), Type::Int], Some(Type::Bool));
                }
                arr()
            }
            ArrForEach => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem, Type::Int], Some(Type::Void));
                }
                Type::Void
            }
            ArrReduce => {
                if !self.arg_count(call, args, 2, 2) {
                    return Type::Error;
                }
                let acc = self.value(&args[1], None);
                let acc = if acc == Type::Null { Type::Any } else { acc };
                self.lambda_arg(
                    args,
                    0,
                    vec![acc.clone(), elem, Type::Int],
                    Some(acc.clone()),
                );
                acc
            }
            ArrSome | ArrEvery => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem, Type::Int], Some(Type::Bool));
                }
                Type::Bool
            }
            ArrFind => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem.clone(), Type::Int], Some(Type::Bool));
                }
                elem
            }
            ArrFindIndex => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem, Type::Int], Some(Type::Bool));
                }
                Type::Int
            }
            ArrIndexOf => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &elem);
                    self.arg(args, 1, &Type::Int);
                }
                Type::Int
            }
            ArrIncludes => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &elem);
                }
                Type::Bool
            }
            ArrJoin => {
                if self.arg_count(call, args, 0, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                if !self.stringifiable(&elem) {
                    self.err(
                        call.span,
                        "E0381",
                        ras_i18n::tr!(
                            "`join` は数値・文字列などの配列にのみ使えます",
                            "`join` only works on arrays of numbers, strings and similar"
                        ),
                    );
                }
                Type::Str
            }
            ArrSlice => {
                if self.arg_count(call, args, 0, 2) {
                    self.arg(args, 0, &Type::Int);
                    self.arg(args, 1, &Type::Int);
                }
                arr()
            }
            ArrStep => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                    if let ExprKind::Int { value, .. } = &args[0].peel().kind {
                        if *value < 1 {
                            self.err(
                                args[0].span,
                                "E0386",
                                ras_i18n::tr!("`step` の間隔は 1 以上にしてください（逆順は `toReversed()`）", "The `step` interval must be 1 or more (for reverse order use `toReversed()`)"),
                            );
                        }
                    }
                }
                arr()
            }
            ArrToReversed => {
                self.arg_count(call, args, 0, 0);
                arr()
            }
            // Rows and columns swapped: the same type as the receiver (`T[][]`).
            ArrTranspose => {
                self.arg_count(call, args, 0, 0);
                Type::array(arr())
            }
            ArrSort => {
                if self.arg_count(call, args, 0, 1) && !args.is_empty() {
                    self.lambda_arg(
                        args,
                        0,
                        vec![elem.clone(), elem.clone()],
                        Some(Type::Double),
                    );
                } else if !self.satisfies(&elem, &Constraint::Comparable) {
                    self.err(call.span, "E0404", ras_i18n::tr!("この配列の要素は大小比較できません。`sort((a, b) => ...)` のように比較関数を渡してください", "The elements of this array cannot be ordered. Pass a comparison function, as in `sort((a, b) => ...)`."));
                }
                Type::Void
            }
            ArrReverse | ArrClear => {
                self.arg_count(call, args, 0, 0);
                Type::Void
            }
            ArrConcat => {
                if self.arg_count(call, args, 1, 1) {
                    let t = self.value(&args[0], Some(&arr()));
                    if t != arr() && !t.is_error() {
                        self.err(
                            args[0].span,
                            "E0301",
                            ras_i18n::tr!(
                                "`concat` には同じ要素型の配列を渡してください",
                                "Pass an array of the same element type to `concat`"
                            ),
                        );
                    }
                }
                arr()
            }
            // `s.trim(chars)`: the characters to remove instead of spaces (spec §15.4.1).
            StrTrim | StrTrimStart | StrTrimEnd => {
                if self.arg_count(call, args, 0, 1) && !args.is_empty() {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Str
            }
            StrUpper | StrLower | StrToString => {
                self.arg_count(call, args, 0, 0);
                Type::Str
            }
            StrSubstring | StrSlice | StrSubstr => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &Type::Int);
                    self.arg(args, 1, &Type::Int);
                }
                Type::Str
            }
            StrIndexOf | StrLastIndexOf => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &Type::Str);
                    self.arg(args, 1, &Type::Int);
                }
                Type::Int
            }
            StrIncludes | StrStartsWith | StrEndsWith => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Bool
            }
            StrPadStart | StrPadEnd => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &Type::Int);
                    self.arg(args, 1, &Type::Str);
                }
                Type::Str
            }
            StrRepeat => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Str
            }
            StrReplace | StrReplaceAll => {
                if self.arg_count(call, args, 2, 2) {
                    self.arg(args, 0, &Type::Str);
                    self.arg(args, 1, &Type::Str);
                }
                Type::Str
            }
            // `s.split(",")` or `s.split(/\s*,\s*/)` (spec §15.4.1).
            StrSplit => {
                if self.arg_count(call, args, 1, 1) {
                    let t = self.value(&args[0], Some(&Type::Str));
                    if !self.prog.is_regexp(&t) {
                        self.coerce(&args[0], &t, &Type::Str);
                    }
                }
                Type::array(Type::Str)
            }
            StrCharAt => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Str
            }
            StrCharCodeAt => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Int
            }
            NumToString | BoolToString | DateToString => {
                self.arg_count(call, args, 0, 0);
                Type::Str
            }
            NumToFixed => {
                if self.arg_count(call, args, 0, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Str
            }
            MapGet | MapHas | MapDelete => {
                let (k, v) = match recv {
                    Some(Type::Map(k, v)) => ((**k).clone(), (**v).clone()),
                    _ => (Type::Error, Type::Error),
                };
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &k);
                }
                match intr {
                    MapGet => v,
                    MapHas => Type::Bool,
                    _ => Type::Void,
                }
            }
            MapSet => {
                let (k, v) = match recv {
                    Some(Type::Map(k, v)) => ((**k).clone(), (**v).clone()),
                    _ => (Type::Error, Type::Error),
                };
                if self.arg_count(call, args, 2, 2) {
                    self.arg(args, 0, &k);
                    self.arg(args, 1, &v);
                }
                Type::Void
            }
            MapKeys | MapValues => {
                self.arg_count(call, args, 0, 0);
                match recv {
                    Some(Type::Map(k, v)) => Type::array(if intr == MapKeys {
                        (**k).clone()
                    } else {
                        (**v).clone()
                    }),
                    _ => Type::Error,
                }
            }
            MapClear => {
                self.arg_count(call, args, 0, 0);
                Type::Void
            }
            MathAbs => {
                if !self.arg_count(call, args, 1, 1) {
                    return Type::Error;
                }
                let t = self.value(&args[0], None);
                if !self.is_numeric(&t) {
                    self.err(
                        args[0].span,
                        "E0387",
                        ras_i18n::tr!("数値が必要です", "Expected a number"),
                    );
                    return Type::Error;
                }
                match t {
                    Type::Byte | Type::Short | Type::Enum(_) => Type::Int,
                    other => other,
                }
            }
            MathFloor | MathCeil | MathTrunc | MathSqrt | MathSin | MathCos | MathTan
            | MathAtan | MathLog | MathExp => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Double);
                }
                Type::Double
            }
            MathRound | MathBankersRound => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &Type::Double);
                    self.arg(args, 1, &Type::Int);
                }
                Type::Double
            }
            MathPow => {
                if self.arg_count(call, args, 2, 2) {
                    self.arg(args, 0, &Type::Double);
                    self.arg(args, 1, &Type::Double);
                }
                Type::Double
            }
            MathMin | MathMax => {
                if args.len() < 2 {
                    self.err(
                        call.span,
                        "E0402",
                        ras_i18n::tr!(
                            "2 つ以上の引数が必要です",
                            "At least two arguments are required"
                        ),
                    );
                    for a in args {
                        self.expr(a, None);
                    }
                    return Type::Error;
                }
                let mut ty: Option<Type> = None;
                for a in args {
                    let t = self.value(a, None);
                    if !self.is_numeric(&t) && !matches!(t, Type::Date) {
                        self.err(
                            a.span,
                            "E0387",
                            ras_i18n::tr!("数値が必要です", "Expected a number"),
                        );
                        continue;
                    }
                    ty = Some(match ty {
                        None => t,
                        Some(p) => match self.promote(&p, &t) {
                            Some(x) => x,
                            None => {
                                self.err(
                                    a.span,
                                    "E0395",
                                    ras_i18n::tr!("型の混在した比較には明示的な型変換（`as`）が必要です", "A comparison of mixed types needs an explicit conversion (`as`)"),
                                );
                                Type::Error
                            }
                        },
                    });
                }
                ty.unwrap_or(Type::Error)
            }
            MathRandom => {
                self.arg_count(call, args, 0, 0);
                Type::Double
            }
            MathSign => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Double);
                }
                Type::Int
            }
            MathPi => Type::Double,
            ParseInt => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Int
            }
            ParseFloat => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Double
            }
            ToStr => {
                if self.arg_count(call, args, 1, 1) {
                    let t = self.value(&args[0], None);
                    if !self.stringifiable(&t) {
                        self.err(
                            args[0].span,
                            "E0381",
                            ras_i18n::trf!(
                                "`{}` は文字列に変換できません",
                                "`{}` cannot be converted to a string",
                                self.show(&t)
                            ),
                        );
                    }
                }
                Type::Str
            }
            ConsoleLog => {
                for a in args {
                    let t = self.value(a, None);
                    if t.has_struct() {
                        self.err(
                            a.span,
                            "E0301",
                            ras_i18n::trf!(
                                "`{}` はそのまま出力できません。フィールドを個別に渡してください",
                                "`{}` cannot be output as is. Pass the fields one by one.",
                                self.show(&t)
                            ),
                        );
                    }
                }
                Type::Void
            }
            IsNullish => Type::Bool,
            // `dynamicArray()`: what VBA's `Dim a()` declares — an array without elements yet
            // (`isArray` is true, `uBound` raises error 9 until `redim`).
            DynamicArray => {
                self.arg_count(call, args, 0, 0);
                Type::Any
            }
            // `isAllocated(a)`: whether the array has elements to index (false for what
            // `dynamicArray()` gives and after `erase`): the `Not Not a` of VBA code.
            IsAllocated => {
                if self.arg_count(call, args, 1, 1) {
                    self.value(&args[0], None);
                }
                Type::Bool
            }
            // `letValue(x)`: what VBA's `v = x` stores — the default member of an object
            // (`v = ws.Range("A1")` is the value of the cell), `x` itself otherwise. Where the
            // type tells which, the take-over of a workbook's VBA writes that instead.
            LetValue => {
                if !self.arg_count(call, args, 1, 1) {
                    return Type::Any;
                }
                let arg = &args[0];
                let t = self.value(arg, None);
                if let Some(member) = self.default_value_member(&t) {
                    let fixed = format!("{}.{member}", self.source_operand(arg));
                    self.repair(call.span, "letValue", fixed);
                    return Type::Any;
                }
                let object = t.is_object() || t.is_dynamic() || t.union_members().is_some();
                if !object {
                    let fixed = self.source(arg.span);
                    self.repair(call.span, "letValue", fixed);
                    return t;
                }
                Type::Any
            }
            // `like(text, pattern)`: VBA's `text Like pattern` (spec §13.3).
            Like => {
                if self.arg_count(call, args, 2, 2) {
                    self.arg(args, 0, &Type::Str);
                    self.arg(args, 1, &Type::Str);
                }
                Type::Bool
            }
            FastMode => {
                if self.arg_count(call, args, 0, 1) {
                    if let Some(a) = args.first() {
                        match &a.kind {
                            ExprKind::Object(props) => {
                                for p in props {
                                    let known = matches!(p.key.text.as_str(), "screen" | "events" | "calc" | "alerts" | "statusBar" | "cursor" | "interactive");
                                    if !known {
                                        self.err(p.key.span, "E0410", ras_i18n::trf!("`fastMode` に `{}` というオプションはありません（screen / events / calc / alerts / statusBar / cursor / interactive）", "`fastMode` has no option `{}` (screen / events / calc / alerts / statusBar / cursor / interactive)", p.key.text));
                                    }
                                    if !matches!(p.value.kind, ExprKind::Bool(_)) {
                                        self.err(p.value.span, "E0410", ras_i18n::tr!("`fastMode` のオプションには `true` か `false` を直接書いてください", "Write `true` or `false` directly for `fastMode` options"));
                                    }
                                }
                            }
                            _ => self.err(a.span, "E0410", ras_i18n::tr!("`fastMode({ calc: false })` のようにオブジェクトリテラルで指定してください", "Pass an object literal, as in `fastMode({ calc: false })`")),
                        }
                    }
                }
                Type::Int
            }
            SuspendScreen | ResumeScreen | SuspendEvents | ResumeEvents | SuspendCalc
            | ResumeCalc | SuspendAlerts | ResumeAlerts | SuspendAll | ResumeAll | YieldNow => {
                self.arg_count(call, args, 0, 0);
                Type::Void
            }
            Status => {
                if self.arg_count(call, args, 0, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Void
            }
            RibbonUI => {
                self.arg_count(call, args, 0, 0);
                self.prog
                    .classes
                    .iter()
                    .position(|c| c.name == "IRibbonUI")
                    .map_or(Type::Object, |c| Type::Class(c, Vec::new()))
            }
            Sleep => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Void
            }
            // `console.time(label = "default")` / `timeLog` / `timeEnd` (spec §15.4.5).
            ConsoleTime | ConsoleTimeLog | ConsoleTimeEnd => {
                if self.arg_count(call, args, 0, 1) && !args.is_empty() {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Void
            }
            WaitUntil => {
                if self.arg_count(call, args, 1, 2) {
                    self.lambda_arg(args, 0, vec![], Some(Type::Bool));
                    self.arg(args, 1, &Type::Int);
                }
                Type::Bool
            }
            PlatformIs64 | PlatformIsVba7 => Type::Bool,
            EventOn => self.event_on(call, recv, args),
            FormShowModal => self.form_show_modal(call, recv, args),
            FormClose => self.form_close(call, recv_expr, recv, args),
            FileOpen | FileClose | FileReset | FilePrint | FilePrintLine | FileWrite
            | FileWriteLine | FileInput | FileLineInput | FileInputString | FileGet | FilePut
            | FileSeek | FileLock | FileUnlock | FileWidth | FileRename => {
                self.file_io_call(call, intr, args)
            }
            Redim | RedimPreserve | Erase => self.redim_call(call, intr, args),
            // Cell values may be error values (spec §2.6.6).
            RangeToArray | SheetUsedTable => {
                self.arg_count(call, args, 0, 0);
                Type::array(Type::array(Type::CellValue))
            }
            RangeToColumn | RangeToRow => {
                self.arg_count(call, args, 0, 0);
                Type::array(Type::CellValue)
            }
            // `range.extend(up, down, left, right)`: the rows and columns added on each side
            // (spec §9.4). Omitted (`undefined`) arguments are 0.
            SheetRange => recv.cloned().unwrap_or(Type::Error),
            // `range.lastCell`: the bottom-right cell (spec §9.4.3).
            RangeLastCell => recv.cloned().unwrap_or(Type::Error),
            RangeExtend => {
                if self.arg_count(call, args, 0, 4) {
                    for a in args {
                        if !matches!(a.kind, ExprKind::Undefined) {
                            self.arg(std::slice::from_ref(a), 0, &Type::Int);
                        }
                    }
                }
                recv.cloned().unwrap_or(Type::Error)
            }
            RangeFromArray => {
                if self.arg_count(call, args, 1, 1) {
                    let t = self.value(&args[0], None);
                    if !matches!(
                        t,
                        Type::Array(_) | Type::Any | Type::CellValue | Type::Error
                    ) {
                        self.err(
                            args[0].span,
                            "E0301",
                            ras_i18n::tr!(
                                "`fromArray` には配列を渡してください",
                                "Pass an array to `fromArray`"
                            ),
                        );
                    }
                }
                Type::Void
            }
            ExcelMatch => {
                if self.arg_count(call, args, 2, 3) {
                    self.value(&args[0], None);
                    self.value(&args[1], None);
                    self.arg(args, 2, &Type::Int);
                }
                Type::Any
            }
            // `Excel.errorToNull(v)`: the value with error values (#N/A ...) as null (spec §13.3).
            ExcelErrorToNull => {
                if !self.arg_count(call, args, 1, 1) {
                    return Type::Any;
                }
                match self.value(&args[0], None) {
                    Type::Null | Type::Error => Type::Any,
                    t => t.without_cell_errors(),
                }
            }
        }
    }

    /// `a[r]` (or `a[^r]`) of a 2-D array: a copy of the row (spec §4.5).
    fn is_row_of_2d(&mut self, e: &Expr) -> bool {
        match &e.peel().kind {
            ExprKind::Index { object, index } => {
                !matches!(index.kind, ExprKind::Range { .. } | ExprKind::Subscripts(_))
                    && self.info().ty(object.id).dims() == 2
            }
            _ => false,
        }
    }

    fn mutable_array_receiver(&mut self, recv: &Expr) {
        let inner = recv.peel();
        if self.is_row_of_2d(inner) {
            self.err(recv.span, "E0321", ras_i18n::tr!("2次元配列の行（`a[行]`）は写しなので、`push` などのメソッドで書き換えても元の配列は変わりません。`a[行][列]` に要素ごとに代入してください", "A row of a 2-D array (`a[row]`) is a copy, so modifying it with a method such as `push` does not change the array. Assign to the elements with `a[row][column]`."));
            return;
        }
        if let ExprKind::Name(id) = &inner.kind {
            if let Some((l, crossed)) = self.lookup_local(&id.text) {
                if !crossed.is_empty() {
                    self.err(
                        recv.span,
                        "E0322",
                        ras_i18n::trf!(
                            "アロー関数の中から外側の配列 `{}` は書き換えられません",
                            "The outer array `{}` cannot be modified from inside an arrow function",
                            id.text
                        ),
                    );
                }
                let _ = l;
            }
            if let Some(Res::Global(v)) = self.info().res.get(&inner.id).cloned() {
                self.prog.vars[v].reassigned = true;
            }
        } else if !matches!(
            inner.kind,
            ExprKind::Member { .. } | ExprKind::This | ExprKind::Index { .. } | ExprKind::Error
        ) {
            self.err(
                recv.span,
                "E0325",
                ras_i18n::tr!(
                    "配列を書き換えるメソッドは、変数かフィールドに対して呼んでください",
                    "Call methods that modify an array on a variable or a field"
                ),
            );
        }
    }

    // ------------------------------------------------------------------ lints (spec §6)

    fn lints(&mut self) {
        self.lint_unload_of_modal_forms();
        self.lint_inline_recursion();
        self.lint_identifier_case();
        self.lint_docs();
    }

    /// `unload(this)` in the code-behind of a form shown by `showModal()` or closed by
    /// `this.close()` (spec §14.11.9): once VBA has unloaded the form, `RAS_ShowModal` cannot
    /// read the result back reliably.
    fn lint_unload_of_modal_forms(&mut self) {
        struct Finder<'a> {
            spans: Vec<Span>,
            _m: std::marker::PhantomData<&'a ()>,
        }
        impl<'a> crate::astutil::Visit<'a> for Finder<'a> {
            fn expr(&mut self, e: &'a Expr) {
                if let ExprKind::Call { callee, args, .. } = &e.kind {
                    if matches!(&callee.peel().kind, ExprKind::Name(n) if n.text.eq_ignore_ascii_case("unload"))
                        && args.len() == 1
                        && matches!(args[0].peel().kind, ExprKind::This)
                    {
                        self.spans.push(e.span);
                    }
                }
            }
        }
        for m in 0..self.prog.modules.len() {
            let md = &self.prog.modules[m];
            if !md
                .form
                .as_ref()
                .is_some_and(|f| f.kind == ObjectKind::Form && f.modal)
            {
                continue;
            }
            // A function of the code-behind named `unload` is not the statement.
            if md
                .fns
                .iter()
                .any(|&f| self.prog.fns[f].name.eq_ignore_ascii_case("unload"))
            {
                continue;
            }
            let ast = md.ast.clone();
            let mut finder = Finder {
                spans: Vec::new(),
                _m: std::marker::PhantomData,
            };
            crate::astutil::visit_module(&ast, &mut finder);
            self.module = m;
            for span in finder.spans {
                self.warn(span, "W0631", ras_i18n::tr!("`showModal()` で表示するフォームを `unload(this)` で閉じると、`showModal()` の戻り値は保証されません（VBA はアンロードしたフォームの変数を参照すると読み込み直します）。`this.close(値)` / `this.close()` で閉じてください", "If a form shown with `showModal()` is closed with `unload(this)`, the return value of `showModal()` is not guaranteed (VBA reloads an unloaded form when its variables are accessed). Close it with `this.close(value)` / `this.close()`."));
            }
        }
    }

    /// Rule 8: `inline` functions must not be (mutually) recursive.
    fn lint_inline_recursion(&mut self) {
        for f in 0..self.prog.fns.len() {
            if self.prog.fns[f].inline != ast::InlineMode::Inline {
                continue;
            }
            let mut seen = HashSet::new();
            let mut stack: Vec<FnId> = self.prog.fns[f].calls.clone();
            let mut recursive = false;
            while let Some(g) = stack.pop() {
                if g == f {
                    recursive = true;
                    break;
                }
                if seen.insert(g) {
                    stack.extend(self.prog.fns[g].calls.iter().copied());
                }
            }
            if recursive {
                let d = &self.prog.fns[f];
                let (m, span, name) = (d.module, d.name_span, d.name.clone());
                self.module = m;
                self.err(span, "E0420", ras_i18n::trf!("`inline` 関数 `{name}` は（直接または間接に）再帰しているため展開できません", "The `inline` function `{name}` is (directly or indirectly) recursive, so it cannot be inlined"));
            }
        }
    }

    /// Rule 6: identifiers that differ only by case collide in VBA.
    fn lint_identifier_case(&mut self) {
        let mut seen: HashMap<String, String> = HashMap::new();
        let mut items: Vec<(ModuleId, Span, String)> = Vec::new();
        for m in &self.prog.modules {
            if m.kind != ModuleKind::User {
                continue;
            }
            for &f in &m.fns {
                let d = &self.prog.fns[f];
                if !matches!(d.kind, FnKind::Main | FnKind::ModInit)
                    && !d.name.is_empty()
                    && d.name != "constructor"
                {
                    items.push((m.id, d.name_span, d.name.clone()));
                }
                for l in &d.locals {
                    if !l.name.is_empty() && l.kind != LocalKind::This {
                        items.push((m.id, l.span, l.name.clone()));
                    }
                }
            }
            for &c in &m.classes {
                let d = &self.prog.classes[c];
                // The form of a code-behind: its controls are named in the designer.
                if d.kind == ClassKind::Host {
                    continue;
                }
                items.push((m.id, d.name_span, d.name.clone()));
                for fld in &d.fields {
                    items.push((m.id, fld.span, fld.name.clone()));
                }
            }
            for &v in &m.vars {
                let d = &self.prog.vars[v];
                items.push((m.id, d.name_span, d.name.clone()));
            }
            for &e in &m.enums {
                let d = &self.prog.enums[e];
                items.push((m.id, d.name_span, d.name.clone()));
            }
        }
        let mut reported: HashSet<String> = HashSet::new();
        for (m, span, name) in items {
            let lower = name.to_lowercase();
            match seen.get(&lower) {
                Some(first) if *first != name => {
                    if reported.insert(format!("{lower}/{name}")) {
                        self.module = m;
                        let first = first.clone();
                        self.err(span, "E0430", ras_i18n::trf!("`{name}` と `{first}` は大文字小文字だけが異なります。VBA は大文字小文字を区別しないため共存できません", "`{name}` and `{first}` differ only in case. VBA is case-insensitive, so they cannot coexist."));
                    }
                }
                Some(_) => {}
                None => {
                    seen.insert(lower, name);
                }
            }
        }
    }

    /// `[lint] require-docs` and `@param` name checks (spec §16.1.2).
    fn lint_docs(&mut self) {
        let require = self.prog.config.lint.require_docs;
        for f in 0..self.prog.fns.len() {
            let d = &self.prog.fns[f];
            if self.prog.modules[d.module].kind != ModuleKind::User
                || matches!(d.kind, FnKind::Main | FnKind::ModInit)
            {
                continue;
            }
            let (m, span, name, exported) = (d.module, d.name_span, d.name.clone(), d.exported);
            match d.doc.clone() {
                Some(doc) => {
                    let params: Vec<String> = d.params.iter().map(|p| p.name.clone()).collect();
                    for line in doc.lines() {
                        let Some(rest) = line.trim().strip_prefix("@param") else {
                            continue;
                        };
                        let mut rest = rest.trim_start();
                        // JSDoc type annotations (`{string}`) are ignored.
                        if rest.starts_with('{') {
                            rest = rest.split_once('}').map(|x| x.1).unwrap_or("").trim_start();
                        }
                        let pname = rest.split_whitespace().next().unwrap_or("");
                        if !pname.is_empty() && !params.iter().any(|p| p == pname) {
                            self.module = m;
                            self.warn(span, "W0440", ras_i18n::trf!("`@param {pname}`: `{name}` に `{pname}` という引数はありません", "`@param {pname}`: `{name}` has no argument named `{pname}`"));
                        }
                    }
                }
                None if require && exported => {
                    self.module = m;
                    self.warn(
                        span,
                        "W0441",
                        ras_i18n::trf!(
                            "`export` された `{name}` にドキュメントコメントがありません",
                            "The exported `{name}` has no doc comment"
                        ),
                    );
                }
                None => {}
            }
        }
    }
}

/// Compile-time constant value of an initializer (for VBA `Const`).
pub fn const_value(e: &Expr) -> Option<ConstVal> {
    match &e.peel().kind {
        ExprKind::Int { .. } | ExprKind::Unary { .. } | ExprKind::Binary { .. }
            if const_int(e).is_some() =>
        {
            const_int(e).map(ConstVal::Int)
        }
        ExprKind::Float { text, suffix } if *suffix != ast::NumSuffix::M => {
            text.parse().ok().map(ConstVal::Float)
        }
        ExprKind::Unary {
            op: UnaryOp::Neg,
            operand,
        } => match const_value(operand) {
            Some(ConstVal::Float(f)) => Some(ConstVal::Float(-f)),
            _ => None,
        },
        ExprKind::Str(s) => Some(ConstVal::Str(s.clone())),
        ExprKind::Bool(b) => Some(ConstVal::Bool(*b)),
        _ => None,
    }
}

/// Conservative "all paths return or throw" analysis.
fn always_returns(stmts: &[Stmt]) -> bool {
    stmts.iter().any(stmt_returns)
}

fn stmt_returns(s: &Stmt) -> bool {
    match &s.kind {
        StmtKind::Return(_) | StmtKind::Throw(_) => true,
        StmtKind::Block(b) => always_returns(&b.stmts),
        StmtKind::If {
            then,
            els: Some(els),
            ..
        } => stmt_returns(then) && stmt_returns(els),
        StmtKind::Try(t) => {
            t.finally.as_ref().is_some_and(|f| always_returns(&f.stmts))
                || (always_returns(&t.block.stmts)
                    && t.catch
                        .as_ref()
                        .is_none_or(|c| always_returns(&c.body.stmts)))
        }
        StmtKind::Switch { cases, .. } => {
            cases.iter().any(|c| c.test.is_none())
                && cases
                    .iter()
                    .all(|c| always_returns(&c.body) || c.body.is_empty())
                && cases.last().is_some_and(|c| always_returns(&c.body))
        }
        StmtKind::While { cond, body, .. } => {
            matches!(cond.peel().kind, ExprKind::Bool(true)) && !contains_break(body)
        }
        StmtKind::For {
            cond: None, body, ..
        } => !contains_break(body),
        StmtKind::DoWhile { body, .. } => stmt_returns(body),
        StmtKind::Labeled { body, .. } => stmt_returns(body),
        _ => false,
    }
}

/// Control never reaches the statement after `s`.
fn stmt_exits(s: &Stmt) -> bool {
    match &s.kind {
        StmtKind::Return(_) | StmtKind::Throw(_) | StmtKind::Break(_) | StmtKind::Continue(_) => {
            true
        }
        StmtKind::Block(b) => b.stmts.iter().any(stmt_exits),
        StmtKind::If {
            then,
            els: Some(els),
            ..
        } => stmt_exits(then) && stmt_exits(els),
        _ => stmt_returns(s),
    }
}

/// `target` (of an assignment) writes the variable `name`.
fn assigns_target(target: &Expr, name: &str) -> bool {
    match &target.peel().kind {
        ExprKind::Name(id) => id.text == name,
        ExprKind::Array(items) => items.iter().any(|i| assigns_target(i, name)),
        _ => false,
    }
}

/// `e` contains an assignment to the variable `name`.
fn assigns_in_expr(e: &Expr, name: &str) -> bool {
    crate::astutil::any_expr_in(e, &mut |x| match &x.kind {
        ExprKind::Assign { target, .. } => assigns_target(target, name),
        ExprKind::IncDec { operand, .. } => assigns_target(operand, name),
        _ => false,
    })
}

fn assigns_in_stmt(s: &Stmt, name: &str) -> bool {
    crate::astutil::any_expr(s, &mut |x| match &x.kind {
        ExprKind::Assign { target, .. } => assigns_target(target, name),
        ExprKind::IncDec { operand, .. } => assigns_target(operand, name),
        _ => false,
    })
}

/// How a `cellValue` expression is shown in W0313 (`ws.range(…).value`, `data[…][…]`).
pub(crate) fn cell_value_label(e: &Expr) -> String {
    match &e.kind {
        ExprKind::Paren(inner) | ExprKind::NonNull(inner) => cell_value_label(inner),
        ExprKind::Name(id) => id.text.clone(),
        ExprKind::This => "this".into(),
        ExprKind::Member { object, name, .. } => {
            format!("{}.{}", cell_value_label(object), name.text)
        }
        ExprKind::Call { callee, .. } => format!("{}(…)", cell_value_label(callee)),
        ExprKind::Index { object, .. } => format!("{}[…]", cell_value_label(object)),
        _ => "…".into(),
    }
}

/// The type whose values `TypeName` reports as `name` (`"String"` → `string`, `"Variant()"` → `any[]`).
fn type_of_type_name(name: &str) -> Option<Type> {
    if let Some(elem) = name.strip_suffix("()") {
        return Some(Type::array(if elem == "Variant" {
            Type::Any
        } else {
            type_of_type_name(elem)?
        }));
    }
    Some(match name {
        "String" => Type::Str,
        "Boolean" => Type::Bool,
        "Byte" => Type::Byte,
        "Integer" => Type::Short,
        "Long" => Type::Int,
        "LongLong" => Type::Long,
        "Single" => Type::Float,
        "Double" => Type::Double,
        "Currency" => Type::Currency,
        "Decimal" => Type::Decimal,
        "Date" => Type::Date,
        _ => return None,
    })
}

fn contains_break(s: &Stmt) -> bool {
    match &s.kind {
        StmtKind::Break(_) => true,
        StmtKind::Block(b) => b.stmts.iter().any(contains_break),
        StmtKind::If { then, els, .. } => {
            contains_break(then) || els.as_ref().is_some_and(|e| contains_break(e))
        }
        StmtKind::Try(t) => {
            t.block.stmts.iter().any(contains_break)
                || t.catch
                    .as_ref()
                    .is_some_and(|c| c.body.stmts.iter().any(contains_break))
                || t.finally
                    .as_ref()
                    .is_some_and(|f| f.stmts.iter().any(contains_break))
        }
        StmtKind::Labeled { body, .. } => contains_break(body),
        // `break` inside a nested loop / switch belongs to that construct.
        _ => false,
    }
}

impl Checker<'_> {
    /// `v[i, j]`: the element of a VBA array of several dimensions held in an `any`
    /// (spec §4.6). The subscripts are passed as written (the bounds are the array's own).
    fn subscripts_index(&mut self, e: &Expr, ot: &Type, index: &Expr, subs: &[Expr]) -> Type {
        for x in subs {
            let it = self.value(x, None);
            self.warn_cell_value(x, &it, ras_i18n::tr!("添字に使う", "using it as an index"));
        }
        if let Some(t) = self.info().expr_types.get_mut(index.id as usize) {
            *t = Type::Any;
        }
        match ot {
            Type::Any | Type::Object => Type::Any,
            // The elements of a cell value (a 2-D array) may be error values.
            Type::CellValue => Type::CellValue,
            Type::Error => Type::Error,
            other => {
                let shown = self.show(other);
                let hint = match other {
                    Type::Array(el) if matches!(**el, Type::Array(_)) => {
                        ras_i18n::tr!(
                            "。2 次元配列の要素は `a[r][c]` と書きます",
                            "; write an element of a 2-D array as `a[r][c]`"
                        )
                    }
                    _ => "",
                };
                self.err(
                    e.span,
                    "E0417",
                    ras_i18n::trf!("複数の添字（`v[i, j]`）は `any` の値（VBA の多次元配列）にだけ使えます（`{shown}` には使えません{hint}）", "Multiple indexes (`v[i, j]`) are only allowed on `any` values (VBA multi-dimensional arrays), not on `{shown}`{hint}"),
                );
                Type::Error
            }
        }
    }

    /// `redim(a, lo, hi, …)` / `redimPreserve(a, lo, hi, …)` / `erase(a)`: VBA's `ReDim` /
    /// `ReDim Preserve` / `Erase` on an array held in an `any` variable (spec §4.6).
    fn redim_call(&mut self, call: &Expr, intr: Intr, args: &[Expr]) -> Type {
        let name = match intr {
            Intr::Redim => "redim",
            Intr::RedimPreserve => "redimPreserve",
            _ => "erase",
        };
        let Some(target) = args.first() else {
            self.err(
                call.span,
                "E0418",
                ras_i18n::trf!("`{name}` の 1 番目の引数には、`any` の変数（ローカル変数・引数・モジュール変数・クラスのフィールド）を書いてください", "The first argument of `{name}` must be an `any` variable (a local variable, argument, module variable or class field)"),
            );
            return Type::Void;
        };
        let inner = target.peel();
        // (Only a variable is checked as an assignment target: one error for anything else.)
        let t = match &inner.kind {
            ExprKind::Name(_) | ExprKind::Member { .. } | ExprKind::Error => {
                self.lvalue(target, false)
            }
            _ => self.value(target, None),
        };
        let is_var = match &inner.kind {
            ExprKind::Name(_) => matches!(
                self.info().res.get(&inner.id),
                Some(Res::Local(_) | Res::Global(_))
            ),
            ExprKind::Member { .. } => match self.info().res.get(&inner.id).cloned() {
                Some(Res::Field(c, _)) => self.prog.classes[c].kind != ClassKind::Host,
                Some(Res::Global(_)) => true,
                _ => false,
            },
            ExprKind::Error => true,
            _ => false,
        };
        // A typed array (`int[]`, `string[][]`) takes the bounds VBA code gives it too: it is
        // VBA's `Dim a() As Long`. (Its `length`, `push` and `for...of` count from 0: an array
        // with other bounds is read with `lBound` / `uBound`.)
        if t.is_array() {
            let dims = t.dims();
            if !is_var {
                self.err(
                    target.span,
                    "E0418",
                    ras_i18n::trf!("`{name}` の 1 番目の引数には、変数（ローカル変数・引数・モジュール変数・クラスのフィールド）を書いてください", "The first argument of `{name}` must be a variable (a local variable, argument, module variable or class field)"),
                );
            } else if intr != Intr::Erase && args.len() > 1 && (args.len() - 1) != dims * 2 {
                self.err(
                    call.span,
                    "E0418",
                    ras_i18n::trf!("`{}` は {dims} 次元の配列です。添字の範囲を {dims} 次元ぶん（下限と上限の 2 つずつ）書いてください", "`{}` is a {dims}-dimensional array. Give index bounds for all {dims} dimensions (a lower and an upper bound for each).", self.show(&t)),
                );
            }
        } else if !is_var {
            self.err(
                target.span,
                "E0418",
                ras_i18n::trf!("`{name}` の 1 番目の引数には、`any` の変数（ローカル変数・引数・モジュール変数・クラスのフィールド）を書いてください", "The first argument of `{name}` must be an `any` variable (a local variable, argument, module variable or class field)"),
            );
        } else if !matches!(t, Type::Any | Type::Error) {
            self.err(
                target.span,
                "E0418",
                ras_i18n::trf!("`{name}` は `any` の変数（VBA の `Variant` に入れた配列）にだけ使えます（`{}` には使えません）", "`{name}` only works on `any` variables (arrays stored in a VBA `Variant`), not on `{}`", self.show(&t)),
            );
        }
        let bounds = &args[1..];
        if intr == Intr::Erase {
            if !bounds.is_empty() {
                self.arg_count(call, args, 1, 1);
            }
            return Type::Void;
        }
        for i in 0..bounds.len() {
            self.arg(bounds, i, &Type::Int);
        }
        if bounds.is_empty() || bounds.len() % 2 != 0 {
            self.err(
                call.span,
                "E0418",
                ras_i18n::trf!("`{name}` の添字の範囲は、次元ごとに下限と上限の 2 つずつ書いてください（`{name}(a, 1, n)` は `ReDim a(1 To n)`、`{name}(a, 1, rows, 0, cols - 1)` は 2 次元）", "Give the index bounds of `{name}` as a lower and an upper bound for each dimension (`{name}(a, 1, n)` is `ReDim a(1 To n)`; `{name}(a, 1, rows, 0, cols - 1)` is 2-D)"),
            );
        } else if bounds.len() > 120 {
            self.err(
                call.span,
                "E0418",
                ras_i18n::trf!(
                    "`{name}` の次元は 60 までです",
                    "`{name}` supports at most 60 dimensions"
                ),
            );
        }
        Type::Void
    }

    /// The statements of the files opened by number (`fileOpen`, `printLine` …; spec §15.3.2).
    fn file_io_call(&mut self, call: &Expr, intr: Intr, args: &[Expr]) -> Type {
        use Intr::*;
        let (min, max) = match intr {
            FileOpen => (3, 6),
            FileClose => (0, usize::MAX),
            FileReset => (0, 0),
            FilePrint | FilePrintLine | FileWrite | FileWriteLine => (1, usize::MAX),
            FileInput => (2, usize::MAX),
            FileLineInput => (1, 1),
            FileInputString | FileWidth | FileRename => (2, 2),
            FileGet | FilePut => (2, 3),
            FileSeek => (1, 2),
            FileLock | FileUnlock => (1, 3),
            _ => (0, usize::MAX),
        };
        if !self.arg_count(call, args, min, max) {
            return match intr {
                FileLineInput | FileInputString => Type::Str,
                FileSeek if args.len() == 1 => Type::Int,
                _ => Type::Void,
            };
        }
        let name = intrinsics::GLOBAL_FNS
            .iter()
            .find(|n| intrinsics::global_fn(n) == Some(intr))
            .copied()
            .unwrap_or("");
        match intr {
            FileOpen => {
                self.arg(args, 0, &Type::Int);
                self.arg(args, 1, &Type::Str);
                self.file_const(
                    args,
                    2,
                    "OpenMode",
                    ras_i18n::tr!("モード", "mode"),
                    "forInput / forOutput / forAppend / forBinary / forRandom",
                );
                self.file_const(
                    args,
                    3,
                    "OpenAccess",
                    ras_i18n::tr!("アクセス", "access"),
                    "accessRead / accessWrite / accessReadWrite / accessDefault",
                );
                self.file_const(
                    args,
                    4,
                    "OpenShare",
                    ras_i18n::tr!("ロック", "lock"),
                    "lockShared / lockRead / lockWrite / lockReadWrite / lockDefault",
                );
                self.arg(args, 5, &Type::Int);
                Type::Void
            }
            FileClose | FileLock | FileUnlock | FileWidth | FileLineInput | FileInputString => {
                for i in 0..args.len() {
                    self.arg(args, i, &Type::Int);
                }
                match intr {
                    FileLineInput | FileInputString => Type::Str,
                    _ => Type::Void,
                }
            }
            FileReset => Type::Void,
            FileRename => {
                self.arg(args, 0, &Type::Str);
                self.arg(args, 1, &Type::Str);
                Type::Void
            }
            FileSeek => {
                self.arg(args, 0, &Type::Int);
                if args.len() == 2 {
                    self.arg(args, 1, &Type::Int);
                    Type::Void
                } else {
                    Type::Int
                }
            }
            FilePrint | FilePrintLine | FileWrite | FileWriteLine => {
                self.arg(args, 0, &Type::Int);
                for a in &args[1..] {
                    let t = self.value(a, None);
                    if !self.stringifiable(&t) {
                        self.err(
                            a.span,
                            "E0381",
                            ras_i18n::trf!("`{name}` に `{}` の値は書き込めません（数値・文字列・真偽値・日付を渡してください）", "`{name}` cannot write a `{}` value (pass a number, string, boolean or date)", self.show(&t)),
                        );
                    }
                }
                Type::Void
            }
            FileInput => {
                self.arg(args, 0, &Type::Int);
                for a in &args[1..] {
                    let t = self.value(a, None);
                    if self.stringifiable(&t) {
                        self.byref_arg(
                            a,
                            &t,
                            &t,
                            ras_i18n::tr!("`input` の読み込み先", "the target of `input`"),
                        );
                    } else {
                        self.err(
                            a.span,
                            "E0381",
                            ras_i18n::trf!("`input` で `{}` の変数には読み込めません（数値・文字列・真偽値・日付の変数を渡してください）", "`input` cannot read into a `{}` variable (pass a number, string, boolean or date variable)", self.show(&t)),
                        );
                    }
                }
                Type::Void
            }
            FileGet | FilePut => {
                self.arg(args, 0, &Type::Int);
                let a = &args[1];
                let t = self.value(a, None);
                let elem = match &t {
                    Type::Array(e) => (**e).clone(),
                    other => other.clone(),
                };
                let ok = !matches!(elem, Type::Array(_) | Type::Any | Type::CellValue)
                    && self.stringifiable(&elem)
                    && elem.union_members().is_none()
                    || t.is_error();
                if !ok {
                    self.err(
                        a.span,
                        "E0381",
                        ras_i18n::trf!("`{name}` で `{}` は読み書きできません（数値・文字列・真偽値・日付の変数か、その 1 次元配列を渡してください）", "`{name}` cannot read or write `{}` (pass a number, string, boolean or date variable, or a one-dimensional array of them)", self.show(&t)),
                    );
                } else if intr == FileGet && !t.is_array() {
                    self.byref_arg(
                        a,
                        &t,
                        &t,
                        ras_i18n::tr!("`fileGet` の読み込み先", "the target of `fileGet`"),
                    );
                } else if intr == FileGet {
                    // An array is filled in place (as many elements as it has).
                    self.lvalue_array(a);
                }
                self.arg(args, 2, &Type::Int);
                Type::Void
            }
            _ => Type::Void,
        }
    }

    /// The array `fileGet` fills: a variable, field or element, not an expression.
    fn lvalue_array(&mut self, a: &Expr) {
        let inner = a.peel();
        let ok = match &inner.kind {
            ExprKind::Name(_) => matches!(
                self.info().res.get(&inner.id),
                Some(Res::Local(_) | Res::Global(_))
            ),
            ExprKind::Member { .. } => matches!(
                self.info().res.get(&inner.id),
                Some(Res::Field(..) | Res::Dynamic | Res::Global(_))
            ),
            ExprKind::Index { .. } | ExprKind::Error => true,
            _ => false,
        };
        if !ok {
            self.err(
                a.span,
                "E0406",
                ras_i18n::tr!(
                    "`fileGet` の読み込み先にはリテラルや式ではなく変数を渡してください",
                    "Pass a variable, not a literal or an expression, as the target of `fileGet`"
                ),
            );
        }
    }

    /// An argument of `fileOpen` that becomes a keyword of VBA's `Open`: a constant of `FileIO.<enum_name>`.
    fn file_const(&mut self, args: &[Expr], i: usize, enum_name: &str, what: &str, names: &str) {
        let Some(a) = args.get(i) else { return };
        let t = self.value(a, None);
        if t.is_error() {
            return;
        }
        let inner = a.peel();
        let ok = match self.info().res.get(&inner.id).cloned() {
            Some(Res::EnumMember(en, _)) => self.prog.enums[en].name == enum_name,
            _ => false,
        };
        if !ok {
            self.err(
                a.span,
                "E0416",
                ras_i18n::trf!("`fileOpen` の{what}には定数（{names}）を直接書いてください（VBA の `Open` 文のキーワードになるため、変数や式は渡せません）", "Write a constant ({names}) directly as the {what} of `fileOpen` (it becomes a keyword of VBA's `Open` statement, so variables and expressions cannot be passed)"),
            );
        }
    }
}

#[allow(dead_code)]
fn _unused(_: Rc<()>) {}

/// Names the statements assign `dbNull` to (`let x: any = dbNull`, `x = dbNull`), unless they
/// also check them with `isNull(x)`.
fn db_null_names(stmts: &[Stmt]) -> HashSet<String> {
    let is_db_null = |e: &Expr| matches!(&e.peel().kind, ExprKind::Name(n) if n.text == "dbNull");
    let mut out = HashSet::new();
    let mut checked_names = HashSet::new();
    let names = std::cell::RefCell::new(&mut out);
    let checked = std::cell::RefCell::new(&mut checked_names);
    crate::astutil::walk_stmts(
        stmts,
        &mut |s| {
            if let StmtKind::Var(v) = &s.kind {
                if v.init.as_ref().is_some_and(is_db_null) {
                    names.borrow_mut().insert(v.name.text.clone());
                }
            }
            true
        },
        &mut |e| {
            if let ExprKind::Assign {
                op: None,
                target,
                value,
            } = &e.kind
            {
                if let (ExprKind::Name(n), true) = (&target.peel().kind, is_db_null(value)) {
                    names.borrow_mut().insert(n.text.clone());
                }
            }
            if let ExprKind::Call { callee, args, .. } = &e.kind {
                if let (ExprKind::Name(f), [arg]) = (&callee.peel().kind, args.as_slice()) {
                    if let (true, ExprKind::Name(n)) = (f.text == "isNull", &arg.peel().kind) {
                        checked.borrow_mut().insert(n.text.clone());
                    }
                }
            }
            true
        },
    );
    out.retain(|n| !checked_names.contains(n));
    out
}
