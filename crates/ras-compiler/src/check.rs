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

mod arrays;
mod binary;
mod call;
mod decls;
mod expr;
mod forms;
mod intrinsic;
mod lints;
mod lvalue;
mod member;
mod stmt;
mod types;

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
        // A string and an array of bytes, as VBA assigns them: the bytes of the string (UTF-16).
        (Str, Array(b)) | (Array(b), Str) if **b == Byte => true,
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
        // (`Err`: its default member is `Number`, as in `result = Err`.)
        if def.namespace.as_deref() == Some("VBA") && def.name == "ErrObject" {
            return Some("number");
        }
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
            // A number with a fraction stored in a whole number is rounded, as `CLng` rounds
            // (`as int` would cut it: `String(5.8, "a")` is 6 of them).
            (
                Type::Double | Type::Float | Type::Currency | Type::Decimal,
                Type::Int | Type::Enum(_),
            ) => Some("cLng"),
            (Type::Double | Type::Float | Type::Currency | Type::Decimal, Type::Short) => {
                Some("cInt")
            }
            (Type::Double | Type::Float | Type::Currency | Type::Decimal, Type::Byte) => {
                Some("cByte")
            }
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
