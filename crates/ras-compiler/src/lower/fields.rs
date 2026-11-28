//! Public fields of classes used from outside the class.
//!
//! VBA cannot declare a public array in a class module, and a public field is a property of the
//! object: what is passed or changed through `obj.f` is a copy. So `obj.items.push(1)` written as
//! `ReDim Preserve obj.items(…)` does not compile, `obj.items(0) = 1` changes nothing, and
//! `inc(obj.count)` with a `byref` parameter leaves the field as it was.
//!
//! A public array field is a private backing variable `f_<name>` with the whole array as a
//! property `<name>` (Get / Let), the element as a property with the subscripts `RAS_<name>(i)`
//! (Get / Let / Set) and the length as `RAS_Len_<name>` (`accessors`). The lowering marks the
//! field where it is reached from outside the class (`array_marker`; public scalar fields with
//! `scalar_marker`, `byref` arguments with `byref_arg`), and `rewrite` then turns each use into
//! what VBA can do:
//!
//! * an element read or written: the element property (`obj.RAS_items(0) = 1`);
//! * the length (`RAS_Len(obj.items)`): the length property;
//! * `ReDim` / `Erase` of the array, the array passed to a procedure (`RAS_Sort obj.items`, a
//!   `byref` parameter): a local copy, changed and assigned back (`t = obj.items`, …,
//!   `obj.items = t`);
//! * an element or a scalar field passed to a `byref` parameter: a local, assigned back;
//! * anything else (`x = obj.items`, `For Each v In obj.items`): the whole array property.
//!
//! The marks are printed as the plain name when they are left (`VExpr` printing), so code that
//! `rewrite` does not see is printed as before.

use crate::model::Type;
use crate::vba::*;

/// How an element (or scalar field) is assigned.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum ElemKind {
    /// A value: `Let`.
    Value,
    /// An object reference: `Set`.
    Object,
    /// A `Variant` that may hold either.
    Any,
}

impl ElemKind {
    pub(crate) fn of(t: &Type) -> ElemKind {
        if t.is_object() {
            ElemKind::Object
        } else if matches!(
            t,
            Type::Any | Type::CellValue | Type::Error | Type::Null | Type::Union(_)
        ) {
            ElemKind::Any
        } else {
            ElemKind::Value
        }
    }

    fn code(self) -> char {
        match self {
            ElemKind::Value => 'v',
            ElemKind::Object => 'o',
            ElemKind::Any => 'a',
        }
    }

    fn from_code(c: &str) -> ElemKind {
        match c {
            "o" => ElemKind::Object,
            "a" => ElemKind::Any,
            _ => ElemKind::Value,
        }
    }
}

/// The start of a marked member name (never part of a VBA name).
const MARK: char = '\u{1}';
/// The callee that marks a `byref` argument: `Call(Name(BYREF), [lvalue])`.
const BYREF: &str = "\u{1}byref";

/// A marked field: `obj.<name>` of a public field of a RAS class.
#[derive(Clone, Debug, PartialEq)]
struct Field {
    /// An array (`true`) or a scalar field.
    array: bool,
    name: String,
    /// The VBA type of a copy: of the elements of a typed array (`Long` of `Long()`), the
    /// array itself (`Variant`), or the scalar.
    ty: String,
    /// The copy is a typed array (`Dim t() As Long`).
    typed: bool,
    /// The elements (of an array) or the value (of a scalar).
    kind: ElemKind,
}

/// The member name of a public array field reached from outside its class.
pub(crate) fn array_marker(name: &str, ty: &str, typed: bool, kind: ElemKind) -> String {
    format!(
        "{MARK}a|{name}|{ty}|{}|{}",
        if typed { 1 } else { 0 },
        kind.code()
    )
}

/// The member name of a public scalar field reached from outside its class.
pub(crate) fn scalar_marker(name: &str, ty: &str, kind: ElemKind) -> String {
    format!("{MARK}s|{name}|{ty}|0|{}", kind.code())
}

/// A `byref` argument (an lvalue the callee may change).
pub(crate) fn byref_arg(lvalue: VExpr) -> VExpr {
    VExpr::Call(Box::new(VExpr::Name(BYREF.into())), vec![lvalue])
}

/// The VBA name a member is printed with: a marked field is its plain name.
pub(crate) fn printed_member(name: &str) -> &str {
    if !name.starts_with(MARK) {
        return name;
    }
    name.split('|').nth(1).unwrap_or(name)
}

/// The argument a `byref` mark wraps, when `callee` is the mark.
pub(crate) fn byref_inner<'a>(callee: &VExpr, args: &'a [VExpr]) -> Option<&'a VExpr> {
    match (callee, args) {
        (VExpr::Name(n), [x]) if n == BYREF => Some(x),
        _ => None,
    }
}

fn parse(name: &str) -> Option<Field> {
    let rest = name.strip_prefix(MARK)?;
    let parts: Vec<&str> = rest.split('|').collect();
    if parts.len() != 5 {
        return None;
    }
    Some(Field {
        array: parts[0] == "a",
        name: parts[1].to_string(),
        ty: parts[2].to_string(),
        typed: parts[3] == "1",
        kind: ElemKind::from_code(parts[4]),
    })
}

/// `obj.<marked field>`: the object and the field.
fn marked(e: &VExpr) -> Option<(&VExpr, Field)> {
    match e {
        VExpr::Member(o, n) => parse(n).map(|f| (&**o, f)),
        _ => None,
    }
}

fn marked_array(e: &VExpr) -> Option<(&VExpr, Field)> {
    marked(e).filter(|(_, f)| f.array)
}

/// The class members of a public array field `name` (backed by `backing`): the whole array, the
/// element property with `dims` subscripts and the length property.
pub(crate) fn accessors(
    name: &str,
    backing: &str,
    ety: &str,
    dims: usize,
    kind: ElemKind,
) -> Vec<VProc> {
    let subs: Vec<String> = ["ras_i", "ras_j"][..dims]
        .iter()
        .map(|s| s.to_string())
        .collect();
    let param = |n: &str, ty: &str| VParam {
        name: n.into(),
        byref: false,
        ty: ty.into(),
        is_array: false,
        optional_default: None,
        param_array: false,
    };
    let sub_params: Vec<VParam> = subs.iter().map(|s| param(s, "Long")).collect();
    let item = VExpr::Name(backing.into()).index(subs.iter().map(|s| name_expr(s)).collect());
    let prop = format!("RAS_{name}");
    let proc = |kind: ProcKind, name: &str, params: Vec<VParam>, ret: Option<String>, body| VProc {
        kind,
        public: true,
        friend: false,
        name: name.into(),
        params,
        ret,
        locals: vec![],
        body,
        leading_comments: vec![],
        attributes: vec![],
        source: None,
    };
    let get_body = match kind {
        ElemKind::Value => vec![assign(name_expr(&prop), item.clone())],
        ElemKind::Object => vec![set(name_expr(&prop), item.clone())],
        ElemKind::Any => vec![VStmt::If {
            cond: call("IsObject", vec![item.clone()]),
            then: vec![set(name_expr(&prop), item.clone())],
            elifs: vec![],
            els: vec![assign(name_expr(&prop), item.clone())],
        }],
    };
    let mut out = vec![
        proc(
            ProcKind::PropertyGet,
            name,
            vec![],
            Some("Variant".into()),
            vec![assign(name_expr(name), name_expr(backing))],
        ),
        proc(
            ProcKind::PropertyLet,
            name,
            vec![param("ras_v", "Variant")],
            None,
            vec![assign(name_expr(backing), name_expr("ras_v"))],
        ),
    ];
    out.push(proc(
        ProcKind::PropertyGet,
        &prop,
        sub_params.clone(),
        Some(ety.into()),
        get_body,
    ));
    let mut with_value = sub_params.clone();
    with_value.push(param("ras_v", ety));
    if kind != ElemKind::Object {
        out.push(proc(
            ProcKind::PropertyLet,
            &prop,
            with_value.clone(),
            None,
            vec![assign(item.clone(), name_expr("ras_v"))],
        ));
    }
    if kind != ElemKind::Value {
        out.push(proc(
            ProcKind::PropertySet,
            &prop,
            with_value,
            None,
            vec![set(item, name_expr("ras_v"))],
        ));
    }
    let len = format!("RAS_Len_{name}");
    out.push(proc(
        ProcKind::PropertyGet,
        &len,
        vec![],
        Some("Long".into()),
        vec![assign(
            name_expr(&len),
            call("RAS_Len", vec![name_expr(backing)]),
        )],
    ));
    out
}

fn name_expr(s: &str) -> VExpr {
    VExpr::Name(s.into())
}

/// Rewrites the marked fields of every procedure (see the module documentation).
pub(crate) fn rewrite(modules: &mut [VModule]) {
    for m in modules {
        for p in &mut m.procs {
            let mut rw = Rewriter {
                locals: &mut p.locals,
                n: 0,
            };
            let body = std::mem::take(&mut p.body);
            p.body = rw.block(body);
        }
    }
}

struct Rewriter<'a> {
    locals: &'a mut Vec<(String, String, bool)>,
    n: usize,
}

/// Statements around the one being rewritten: before it (copies) and after it (assigned back).
#[derive(Default)]
struct Around {
    before: Vec<VStmt>,
    after: Vec<VStmt>,
    /// Copies may be made (a statement that is evaluated once, not a loop's condition).
    copies: bool,
}

fn assign_kind(target: VExpr, value: VExpr, kind: ElemKind) -> VStmt {
    match kind {
        ElemKind::Value => assign(target, value),
        ElemKind::Object => set(target, value),
        ElemKind::Any => VStmt::If {
            cond: call("IsObject", vec![value.clone()]),
            then: vec![set(target.clone(), value.clone())],
            elifs: vec![],
            els: vec![assign(target, value)],
        },
    }
}

impl Rewriter<'_> {
    fn temp(&mut self, ty: &str, array: bool) -> String {
        loop {
            self.n += 1;
            let name = format!("ras_fld{}", self.n);
            if !self.locals.iter().any(|l| l.0.eq_ignore_ascii_case(&name)) {
                self.locals.push((name.clone(), ty.to_string(), array));
                return name;
            }
        }
    }

    fn block(&mut self, stmts: Vec<VStmt>) -> Vec<VStmt> {
        let mut out = Vec::with_capacity(stmts.len());
        for s in stmts {
            self.stmt(s, &mut out);
        }
        out
    }

    fn stmt(&mut self, s: VStmt, out: &mut Vec<VStmt>) {
        let mut ar = Around {
            copies: true,
            ..Default::default()
        };
        let s = match s {
            VStmt::Assign { target, value, set } => {
                let value = self.expr(value, &mut ar);
                let target = self.target(target, &mut ar);
                VStmt::Assign { target, value, set }
            }
            VStmt::Call { target, args } => {
                let target = self.expr(target, &mut ar);
                // A procedure may change an array it is given (`RAS_Sort obj.items`).
                let args = args
                    .into_iter()
                    .map(|a| self.arg(a, true, &mut ar))
                    .collect();
                VStmt::Call { target, args }
            }
            VStmt::If {
                cond,
                then,
                elifs,
                els,
            } => {
                let cond = self.expr(cond, &mut ar);
                let then = self.block(then);
                let elifs = elifs
                    .into_iter()
                    .map(|(c, b)| {
                        let mut late = Around::default();
                        (self.expr(c, &mut late), self.block(b))
                    })
                    .collect();
                let els = self.block(els);
                VStmt::If {
                    cond,
                    then,
                    elifs,
                    els,
                }
            }
            VStmt::For {
                var,
                from,
                to,
                step,
                body,
            } => {
                let from = self.expr(from, &mut ar);
                let to = self.expr(to, &mut ar);
                let step = step.map(|x| self.expr(x, &mut ar));
                VStmt::For {
                    var,
                    from,
                    to,
                    step,
                    body: self.block(body),
                }
            }
            VStmt::ForEach { var, coll, body } => {
                let coll = self.expr(coll, &mut ar);
                VStmt::ForEach {
                    var,
                    coll,
                    body: self.block(body),
                }
            }
            VStmt::Do { pre, post, body } => {
                // Evaluated again on every pass: no copies.
                let mut late = Around::default();
                let pre = pre.map(|x| self.expr(x, &mut late));
                let post = post.map(|x| self.expr(x, &mut late));
                VStmt::Do {
                    pre,
                    post,
                    body: self.block(body),
                }
            }
            VStmt::Select { expr, cases, els } => {
                let expr = self.expr(expr, &mut ar);
                let cases = cases
                    .into_iter()
                    .map(|(vs, b)| {
                        let mut late = Around::default();
                        let vs = vs.into_iter().map(|v| self.expr(v, &mut late)).collect();
                        (vs, self.block(b))
                    })
                    .collect();
                let els = els.map(|b| self.block(b));
                VStmt::Select { expr, cases, els }
            }
            VStmt::ReDim {
                preserve,
                target,
                dims,
            } => {
                let dims = dims
                    .into_iter()
                    .map(|(a, b)| (self.expr(a, &mut ar), self.expr(b, &mut ar)))
                    .collect();
                let target = match marked_array(&target) {
                    Some((o, f)) => {
                        let o = self.expr(o.clone(), &mut ar);
                        let o = self.stable(o, &mut ar);
                        let t = self.copy_of(&o, &f, preserve, &mut ar);
                        ar.after
                            .push(assign(o.member(f.name.clone()), name_expr(&t)));
                        name_expr(&t)
                    }
                    None => self.target(target, &mut ar),
                };
                VStmt::ReDim {
                    preserve,
                    target,
                    dims,
                }
            }
            VStmt::Erase(target) => match marked_array(&target) {
                Some((o, f)) => {
                    let o = self.expr(o.clone(), &mut ar);
                    let o = self.stable(o, &mut ar);
                    let t = self.copy_of(&o, &f, false, &mut ar);
                    ar.after
                        .push(assign(o.member(f.name.clone()), name_expr(&t)));
                    VStmt::Erase(name_expr(&t))
                }
                None => VStmt::Erase(self.target(target, &mut ar)),
            },
            other => other,
        };
        out.append(&mut ar.before);
        out.push(s);
        out.append(&mut ar.after);
    }

    /// `o` evaluated once: a simple reference as it is, anything else in an object variable.
    fn stable(&mut self, o: VExpr, ar: &mut Around) -> VExpr {
        if is_simple(&o) || !ar.copies {
            return o;
        }
        let t = self.temp("Object", false);
        ar.before.push(set(name_expr(&t), o));
        name_expr(&t)
    }

    /// A local copy of the array `o.f` (filled before the statement when `fill`).
    fn copy_of(&mut self, o: &VExpr, f: &Field, fill: bool, ar: &mut Around) -> String {
        let t = self.temp(&f.ty, f.typed);
        if fill {
            ar.before
                .push(assign(name_expr(&t), o.clone().member(f.name.clone())));
        }
        t
    }

    /// An argument of a call; `changes`: the callee may change an array it is given.
    fn arg(&mut self, a: VExpr, changes: bool, ar: &mut Around) -> VExpr {
        if let VExpr::Call(callee, args) = &a {
            if let Some(x) = byref_inner(callee, args) {
                return self.byref(x.clone(), ar);
            }
        }
        if ar.copies {
            if let Some((o, f)) = marked_array(&a) {
                // A typed array parameter takes no property: a copy of the array.
                let o = self.expr(o.clone(), ar);
                let o = self.stable(o, ar);
                let t = self.copy_of(&o, &f, true, ar);
                if changes {
                    ar.after
                        .push(assign(o.member(f.name.clone()), name_expr(&t)));
                }
                return name_expr(&t);
            }
        }
        self.expr(a, ar)
    }

    /// A `byref` argument: a field or an element is copied to a local and assigned back.
    fn byref(&mut self, x: VExpr, ar: &mut Around) -> VExpr {
        if !ar.copies {
            return self.target(x, ar);
        }
        if let Some((o, f)) = marked(&x) {
            let o = self.expr(o.clone(), ar);
            let o = self.stable(o, ar);
            let field = o.clone().member(f.name.clone());
            if f.array {
                let t = self.copy_of(&o, &f, true, ar);
                ar.after.push(assign(field, name_expr(&t)));
                return name_expr(&t);
            }
            let t = self.temp(&f.ty, false);
            ar.before
                .push(assign_kind(name_expr(&t), field.clone(), f.kind));
            ar.after.push(assign_kind(field, name_expr(&t), f.kind));
            return name_expr(&t);
        }
        if let VExpr::Call(callee, subs) = &x {
            if let Some((o, f)) = marked_array(callee) {
                let o = self.expr(o.clone(), ar);
                let o = self.stable(o, ar);
                let subs: Vec<VExpr> = subs
                    .iter()
                    .map(|s| {
                        let s = self.expr(s.clone(), ar);
                        if is_simple(&s) || s.as_long().is_some() {
                            s
                        } else {
                            let t = self.temp("Long", false);
                            ar.before.push(assign(name_expr(&t), s));
                            name_expr(&t)
                        }
                    })
                    .collect();
                let item = o.member(format!("RAS_{}", f.name)).index(subs);
                let ty = if f.typed {
                    f.ty.clone()
                } else {
                    "Variant".into()
                };
                let t = self.temp(&ty, false);
                ar.before
                    .push(assign_kind(name_expr(&t), item.clone(), f.kind));
                ar.after.push(assign_kind(item, name_expr(&t), f.kind));
                return name_expr(&t);
            }
        }
        self.target(x, ar)
    }

    /// An assignment target.
    fn target(&mut self, t: VExpr, ar: &mut Around) -> VExpr {
        match t {
            VExpr::Call(callee, args) => {
                if let Some((o, f)) = marked_array(&callee) {
                    let o = self.expr(o.clone(), ar);
                    let args = args.into_iter().map(|a| self.expr(a, ar)).collect();
                    return VExpr::Call(Box::new(o.member(format!("RAS_{}", f.name))), args);
                }
                let callee = self.target(*callee, ar);
                let args = args.into_iter().map(|a| self.expr(a, ar)).collect();
                VExpr::Call(Box::new(callee), args)
            }
            VExpr::Member(o, n) => {
                let o = self.expr(*o, ar);
                VExpr::Member(Box::new(o), printed_member(&n).to_string())
            }
            other => self.expr(other, ar),
        }
    }

    /// An expression that is read.
    fn expr(&mut self, e: VExpr, ar: &mut Around) -> VExpr {
        match e {
            VExpr::Call(callee, args) => {
                if let Some(x) = byref_inner(&callee, &args) {
                    return self.byref(x.clone(), ar);
                }
                if let Some((o, f)) = marked_array(&callee) {
                    // An element: the element property.
                    let o = self.expr(o.clone(), ar);
                    let args = args.into_iter().map(|a| self.expr(a, ar)).collect();
                    return VExpr::Call(Box::new(o.member(format!("RAS_{}", f.name))), args);
                }
                if callee.is_name("RAS_Len") {
                    if let [a] = args.as_slice() {
                        if let Some((o, f)) = marked_array(a) {
                            let o = self.expr(o.clone(), ar);
                            return o.member(format!("RAS_Len_{}", f.name));
                        }
                    }
                }
                let callee = self.expr(*callee, ar);
                let args = args.into_iter().map(|a| self.arg(a, false, ar)).collect();
                VExpr::Call(Box::new(callee), args)
            }
            VExpr::Member(o, n) => {
                let o = self.expr(*o, ar);
                VExpr::Member(Box::new(o), printed_member(&n).to_string())
            }
            VExpr::Not(x) => VExpr::Not(Box::new(self.expr(*x, ar))),
            VExpr::Neg(x) => VExpr::Neg(Box::new(self.expr(*x, ar))),
            VExpr::Bin(op, l, r) => {
                let l = self.expr(*l, ar);
                let r = self.expr(*r, ar);
                VExpr::Bin(op, Box::new(l), Box::new(r))
            }
            VExpr::Named(n, v) => {
                let v = self.arg(*v, false, ar);
                VExpr::Named(n, Box::new(v))
            }
            other => other,
        }
    }
}

/// A reference evaluated again without a cost or an effect (`b`, `Me`, `b.inner`).
fn is_simple(e: &VExpr) -> bool {
    match e {
        VExpr::Name(_) | VExpr::Lit(_) => true,
        VExpr::Member(o, _) => is_simple(o),
        _ => false,
    }
}
