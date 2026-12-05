//! Expression lowering.

use std::collections::HashMap;

use ras_syntax::ast::{self, BinaryOp, Expr, ExprKind, InlineMode, NumSuffix, PassMode, UnaryOp};

use super::fusion::RangeEnd;
use super::stmt::{flatten_if, needs_handler};
use super::{Binding, Frame, Lowerer, RetMode};
use crate::diag::Severity;
use crate::intrinsics::Intr;
use crate::model::*;
use crate::names;
use crate::vba::*;

/// Formats a `Double` literal (always with a type suffix or exponent, spec §2.2).
pub(crate) fn double_lit(f: f64) -> String {
    if !f.is_finite() {
        return "0#".into();
    }
    if f == f.trunc() && f.abs() < 1e15 {
        return format!("{f:.0}#");
    }
    let s = format!("{f}");
    let a = f.abs();
    if s.contains('e') || (a != 0.0 && !(1e-5..1e15).contains(&a)) {
        // An exponent form is a Double by itself.
        let e = format!("{f:E}");
        match e.split_once('E') {
            Some((m, x)) => {
                let m = if m.contains('.') {
                    m.to_string()
                } else {
                    format!("{m}.0")
                };
                let x = if x.starts_with('-') {
                    x.to_string()
                } else {
                    format!("+{x}")
                };
                format!("{m}E{x}")
            }
            None => format!("{s}#"),
        }
    } else {
        format!("{s}#")
    }
}

fn int_lit(value: i128, ty: &Type, hex: bool) -> VExpr {
    let suffix = if *ty == Type::Long { "^" } else { "&" };
    if value == i32::MIN as i128 && *ty != Type::Long {
        // `-2147483648&` does not compile: the positive part overflows first.
        return lit("(-2147483647& - 1&)");
    }
    if hex && value >= 0 {
        // As the VBE stores it: above &HFFFF the literal is a Long without the `&` (`&HFFFFFF&`
        // reads back as `&HFFFFFF`, and the module would look edited: spec §14.7).
        let suffix = if suffix == "&" && value > 0xFFFF {
            ""
        } else {
            suffix
        };
        return lit(format!("&H{value:X}{suffix}"));
    }
    lit(format!("{value}{suffix}"))
}

/// `CDec` expression for a decimal literal, independent of the locale's decimal separator.
fn decimal_lit(text: &str) -> VExpr {
    let t = text.to_ascii_lowercase();
    if t.contains('e') {
        return call("CDec", vec![lit(double_lit(t.parse().unwrap_or(0.0)))]);
    }
    match t.split_once('.') {
        Some((int, frac)) => {
            let digits = format!("{int}{frac}");
            let digits = digits.trim_start_matches('0');
            let digits = if digits.is_empty() { "0" } else { digits };
            let scale = format!("1{}", "0".repeat(frac.len()));
            lit(format!("(CDec(\"{digits}\") / CDec(\"{scale}\"))"))
        }
        None => call("CDec", vec![lit(format!("\"{t}\""))]),
    }
}

/// Text of a parameter default when it is a plain literal (usable after `Optional ... =`).
pub(crate) fn literal_default(d: &Expr, ty: &Type) -> Option<String> {
    match &d.peel().kind {
        ExprKind::Int { value, .. } => Some(match ty {
            Type::Double => format!("{value}#"),
            Type::Float => format!("{value}!"),
            Type::Long => format!("{value}^"),
            Type::Byte | Type::Short => format!("{value}"),
            _ => i32::try_from(*value).ok().map(|v| format!("{v}&"))?,
        }),
        ExprKind::Unary {
            op: UnaryOp::Neg,
            operand,
        } => match &operand.peel().kind {
            ExprKind::Int { value, .. } if *value < i32::MAX as i128 => Some(format!(
                "-{value}{}",
                if *ty == Type::Double { "#" } else { "&" }
            )),
            ExprKind::Float {
                text,
                suffix: NumSuffix::None | NumSuffix::D,
            } => Some(double_lit(-text.parse::<f64>().ok()?)),
            _ => None,
        },
        ExprKind::Float {
            text,
            suffix: NumSuffix::None | NumSuffix::D,
        } => Some(double_lit(text.parse().ok()?)),
        ExprKind::Str(s) if s.chars().all(|c| !c.is_control() && c.is_ascii()) => {
            Some(format!("\"{}\"", s.replace('"', "\"\"")))
        }
        ExprKind::Bool(b) => Some(if *b { "True".into() } else { "False".into() }),
        // `dbNull`: VBA's `Null` (`Optional ByVal headers As Variant = Null`).
        ExprKind::Name(n) if n.text == "dbNull" && matches!(ty, Type::Any) => Some("Null".into()),
        // `ws: Excel.Worksheet = null`: `Optional ByVal ws As Worksheet = Nothing`.
        ExprKind::Null if ty.is_object() => Some("Nothing".into()),
        _ => None,
    }
}

/// Bit mask of `fastMode({...})`: screen=1 events=2 calc=4 alerts=8 statusBar=16 cursor=32 interactive=64.
pub(crate) fn fast_mode_mask(call_expr: &Expr) -> i64 {
    let mut mask = 63;
    if let ExprKind::Call { args, .. } = &call_expr.peel().kind {
        if let Some(ExprKind::Object(props)) = args.first().map(|a| &a.kind) {
            for p in props {
                let bit = match p.key.text.as_str() {
                    "screen" => 1,
                    "events" => 2,
                    "calc" => 4,
                    "alerts" => 8,
                    "statusBar" => 16,
                    "cursor" => 32,
                    "interactive" => 64,
                    _ => 0,
                };
                match (&p.value.kind, bit) {
                    // `interactive: false` *adds* blocking of user input (spec §10.1).
                    (ExprKind::Bool(false), 64) => mask |= 64,
                    (ExprKind::Bool(true), 64) => mask &= !64,
                    (ExprKind::Bool(false), b) => mask &= !b,
                    (ExprKind::Bool(true), b) => mask |= b,
                    _ => {}
                }
            }
        }
    }
    mask
}

/// VBA functions that have a faster `$` variant returning `String` (spec §8.5).
const DOLLAR_FUNCS: &[&str] = &[
    "Left", "Right", "Mid", "Trim", "LTrim", "RTrim", "UCase", "LCase", "Space", "String", "Chr",
    "ChrW", "Hex", "Oct", "Str", "Format", "Environ", "Dir", "CurDir",
];

pub(crate) fn simple(v: &VExpr) -> bool {
    match v {
        VExpr::Lit(_) | VExpr::Name(_) => true,
        VExpr::Neg(x) => simple(x),
        _ => false,
    }
}

impl<'p> Lowerer<'p> {
    pub(crate) fn str_lit(&self, s: &str) -> VExpr {
        let mut parts: Vec<VExpr> = Vec::new();
        let mut cur = String::new();
        let flush = |cur: &mut String, parts: &mut Vec<VExpr>| {
            if !cur.is_empty() {
                parts.push(lit(format!("\"{}\"", cur.replace('"', "\"\""))));
                cur.clear();
            }
        };
        let mut chars = s.chars().peekable();
        while let Some(c) = chars.next() {
            let special = match c {
                '\r' if chars.peek() == Some(&'\n') => {
                    chars.next();
                    Some(lit("vbCrLf"))
                }
                '\r' => Some(lit("vbCr")),
                '\n' => Some(lit("vbLf")),
                '\t' => Some(lit("vbTab")),
                '\0' => Some(lit("vbNullChar")),
                c if c.is_control() => Some(call("ChrW", vec![long(c as i64)])),
                // Characters the target code page cannot store become ChrW (spec §13.7).
                c if !c.is_ascii() && !self.encodable(c.encode_utf8(&mut [0; 4])) => {
                    let mut units = [0u16; 2];
                    let enc = c.encode_utf16(&mut units);
                    let mut e = call("ChrW", vec![lit(format!("&H{:X}&", enc[0]))]);
                    if enc.len() == 2 {
                        e = bin("&", e, call("ChrW", vec![lit(format!("&H{:X}&", enc[1]))]));
                    }
                    Some(e)
                }
                _ => None,
            };
            match special {
                Some(e) => {
                    flush(&mut cur, &mut parts);
                    parts.push(e);
                }
                None => {
                    cur.push(c);
                    // Keep literals well below VBA's 1023-character line limit (spec §13.8).
                    if cur.len() > 400 {
                        flush(&mut cur, &mut parts);
                    }
                }
            }
        }
        flush(&mut cur, &mut parts);
        let mut it = parts.into_iter();
        match it.next() {
            None => lit("\"\""),
            Some(first) => it.fold(first, |acc, p| bin("&", acc, p)),
        }
    }

    fn null_for(&mut self, ty: &Type) -> VExpr {
        if ty.is_object() || ty.is_mixed_union() {
            lit("Nothing")
        } else {
            self.default_value(ty).unwrap_or_else(|| lit("Empty"))
        }
    }

    /// Stores `v` in a fresh temporary and returns it.
    pub(crate) fn spill(&mut self, v: VExpr, ty: &Type) -> VExpr {
        if simple(&v) {
            return v;
        }
        let t = VExpr::Name(self.temp(ty));
        self.store(&t, ty, v, ty);
        t
    }

    /// Lowers operands left to right. When a later operand needs statements, earlier
    /// operands are saved in temporaries first so that evaluation order is kept (spec §8.3).
    pub(crate) fn operands(&mut self, es: &[&Expr]) -> Vec<VExpr> {
        let mut out: Vec<VExpr> = Vec::with_capacity(es.len());
        for (i, e) in es.iter().enumerate() {
            let mark = self.out_len();
            let v = self.expr(e);
            if self.out_len() > mark {
                let mut at = mark;
                for j in 0..i {
                    if simple(&out[j]) && !matches!(out[j], VExpr::Name(_)) {
                        continue;
                    }
                    if let VExpr::Name(n) = &out[j] {
                        if n.starts_with("ras_t") {
                            continue;
                        }
                    }
                    let ty = self.ty(es[j]);
                    if ty == Type::Null || !ty.is_value() {
                        continue;
                    }
                    let prev = std::mem::replace(&mut out[j], VExpr::Missing);
                    let t = VExpr::Name(self.temp(&ty));
                    let (stmts, _) = self.capture(|lw| lw.store(&t, &ty, prev, &ty));
                    let block = self.pc.blocks.last_mut().unwrap();
                    for s in stmts {
                        block.insert(at, s);
                        at += 1;
                    }
                    out[j] = t;
                }
            }
            out.push(v);
        }
        out
    }

    pub(crate) fn cond(&mut self, e: &Expr) -> VExpr {
        self.expr(e)
    }

    /// How a value of type `vty` is assigned to a target of type `tty`.
    pub(crate) fn store(&mut self, target: &VExpr, tty: &Type, value: VExpr, vty: &Type) {
        if *vty == Type::Null {
            if tty.is_object() || tty.is_mixed_union() {
                self.emit(set(target.clone(), lit("Nothing")));
            } else if let Some(d) = self.default_value(tty) {
                self.emit(assign(target.clone(), d));
            }
            return;
        }
        if tty.is_array() || vty.is_array() {
            self.emit(assign(target.clone(), value));
            return;
        }
        if *tty == Type::Decimal
            && !matches!(
                vty,
                Type::Decimal | Type::Any | Type::CellValue | Type::Error
            )
        {
            self.emit(assign(target.clone(), call("CDec", vec![value])));
            return;
        }
        // `x = letValue(e)`: VBA's `x = e` as it is — the default member of an object, and no
        // copy of what a function returns.
        if let VExpr::Call(f, args) = &value {
            if matches!(&**f, VExpr::Name(n) if n == "RAS_LetValue") && args.len() == 1 {
                self.emit(assign(target.clone(), args[0].clone()));
                return;
            }
        }
        // A value stored in a union keeps the member type it is converted to (`int` into `string | double`
        // becomes a Double), so that `typeof` sees that member (spec §2.6.2).
        let value = self.to_union_member(value, vty, tty);
        let v_obj = vty.is_object();
        // `dbNull` (VBA's `Null`) is an `any` that is never an object.
        let v_dyn = vty.is_dynamic() && !matches!(&value, VExpr::Name(n) if n == "Null");
        let t_dyn = tty.is_dynamic();
        if v_obj || (v_dyn && tty.is_object()) {
            self.emit(set(target.clone(), value));
        } else if v_dyn && t_dyn {
            // The value may or may not be an object: decide at run time (spec §2.3).
            // (Not an element `x(key)` of what may be a Dictionary or another object: it is
            // a property, and passed by reference the value would go into a copy.)
            let direct = match target {
                VExpr::Name(n) => *n != self.pc.proc_name && !self.pc.dynamic_elements.contains(n),
                VExpr::Call(f, _) => {
                    matches!(**f, VExpr::Name(_))
                        && !self.pc.dynamic_elements.contains(&target.print())
                }
                _ => false,
            };
            // `cur = cur(i)`: an element of the array passed by reference locks the array that the
            // assignment replaces (error 10).
            let root = match target {
                VExpr::Name(n) => Some(n.clone()),
                VExpr::Call(f, _) => match &**f {
                    VExpr::Name(n) => Some(n.clone()),
                    _ => None,
                },
                _ => None,
            };
            let direct = direct && !root.is_some_and(|n| mentions(&value, &n));
            if direct {
                self.emit(call_stmt("RAS_Assign", vec![target.clone(), value]));
            } else {
                let t = VExpr::Name(self.temp(&Type::Any));
                self.emit(call_stmt("RAS_Assign", vec![t.clone(), value]));
                self.emit(if_else(
                    call("IsObject", vec![t.clone()]),
                    vec![set(target.clone(), t.clone())],
                    vec![assign(target.clone(), t)],
                ));
            }
        } else {
            self.emit(assign(target.clone(), value));
        }
    }

    /// Converts a value that is not one of the members of the value union `tty` to the member it widens to.
    pub(crate) fn to_union_member(&mut self, v: VExpr, vty: &Type, tty: &Type) -> VExpr {
        let Some(ms) = tty.union_members() else {
            return v;
        };
        if vty.union_members().is_some()
            || vty.is_dynamic()
            || vty.is_object()
            || ms.contains(vty)
            || !tty.is_value_union()
        {
            return v;
        }
        let widened = |m: &Type| {
            matches!(
                (vty, m),
                (
                    Type::Byte,
                    Type::Short
                        | Type::Int
                        | Type::Long
                        | Type::Float
                        | Type::Double
                        | Type::Currency
                        | Type::Decimal
                ) | (
                    Type::Short,
                    Type::Int
                        | Type::Long
                        | Type::Float
                        | Type::Double
                        | Type::Currency
                        | Type::Decimal
                ) | (
                    Type::Int | Type::Enum(_),
                    Type::Long
                        | Type::Float
                        | Type::Double
                        | Type::Currency
                        | Type::Decimal
                        | Type::Ptr
                ) | (Type::Long, Type::Float | Type::Double | Type::Decimal)
                    | (Type::Float, Type::Double)
                    | (Type::Byte | Type::Short, Type::Enum(_))
                    | (Type::Enum(_), Type::Int)
            )
        };
        match ms.iter().find(|m| widened(m)) {
            Some(m) => {
                let m = m.clone();
                self.convert(v, vty, &m)
            }
            None => v,
        }
    }

    pub(crate) fn clear_array(&mut self, target: &VExpr, ty: &Type) {
        if self.vtype(ty).1 {
            self.emit(VStmt::Erase(target.clone()));
        } else {
            // An array that lives in a Variant (`any[]`): an empty array, not Empty, so that
            // `ReDim Preserve` (`push`) works on it (on Empty it is a type mismatch).
            self.emit(assign(target.clone(), call("Array", vec![])));
        }
    }

    pub(crate) fn reset_var(&mut self, target: &VExpr, ty: &Type) {
        if ty.is_array() {
            self.clear_array(target, ty);
        } else if let Type::Struct(s) = ty {
            // A `Type` has no literal default: reset field by field.
            let def = &self.prog.structs[*s];
            for (fname, fty) in &def.fields {
                self.reset_var(&target.clone().member(names::member_ident(fname)), fty);
            }
        } else if let Some(d) = self.default_value(ty) {
            if ty.is_object() {
                self.emit(set(target.clone(), d));
            } else {
                self.emit(assign(target.clone(), d));
            }
        }
    }

    /// An array expression that can be used several times (a variable or field; otherwise a temporary copy).
    pub(crate) fn stable_array(&mut self, e: &Expr) -> VExpr {
        let ty = self.ty(e);
        let is_place = match &e.peel().kind {
            ExprKind::Name(_) | ExprKind::This => true,
            ExprKind::Member { .. } => {
                matches!(self.info().res.get(&e.peel().id), Some(Res::Field(..)))
            }
            _ => false,
        };
        let v = self.expr(e);
        // A temporary that holds a new array (`xs[1..]`, `xs.filter(...)`) is not copied again.
        if is_place || matches!(&v, VExpr::Name(n) if n.starts_with("ras_t")) {
            v
        } else {
            let t = VExpr::Name(self.temp(&ty));
            self.emit(assign(t.clone(), v));
            t
        }
    }

    fn to_string(&mut self, v: VExpr, ty: &Type) -> VExpr {
        match ty {
            Type::Str => v,
            Type::Byte
            | Type::Short
            | Type::Int
            | Type::Long
            | Type::Enum(_)
            | Type::Ptr
            | Type::Date => call("CStr", vec![v]),
            Type::Float | Type::Double | Type::Currency | Type::Decimal => {
                call("RAS_NumStr", vec![v])
            }
            Type::Bool => call("RAS_BoolStr", vec![v]),
            _ => call("RAS_Str", vec![v]),
        }
    }

    fn convert(&mut self, v: VExpr, from: &Type, to: &Type) -> VExpr {
        use Type::*;
        if from == to || matches!(to, Any | CellValue | Error) {
            return v;
        }
        let fix = |v: VExpr| {
            if from.is_integer() || matches!(from, Enum(_) | Bool) {
                v
            } else {
                call("Fix", vec![v])
            }
        };
        // `True` is -1 in VBA: booleans convert to 1 / 0 (spec §13.2).
        let v = if *from == Bool && to.is_numeric() {
            VExpr::Neg(Box::new(call("CLng", vec![v])))
        } else {
            v
        };
        match to {
            Int | Enum(_) => {
                if matches!(from, Bool | Enum(_) | Byte | Short) {
                    if *from == Bool {
                        v
                    } else {
                        call("CLng", vec![v])
                    }
                } else {
                    // CLng rounds half to even; RAS truncates toward zero like C# (spec §2.3).
                    call("CLng", vec![fix(v)])
                }
            }
            Short => call("CInt", vec![fix(v)]),
            Byte => call("CByte", vec![fix(v)]),
            Long => call("CLngLng", vec![fix(v)]),
            Double => call("CDbl", vec![v]),
            Float => call("CSng", vec![v]),
            Currency => call("CCur", vec![v]),
            Decimal => call("CDec", vec![v]),
            Date => call("CDate", vec![v]),
            Ptr => call("CLngPtr", vec![v]),
            Str => self.to_string(v, from),
            Bool => call("CBool", vec![v]),
            _ => v,
        }
    }

    // ------------------------------------------------------------------ expressions

    pub(crate) fn expr(&mut self, e: &Expr) -> VExpr {
        if let Some(slot) = self.bulk_slot(e) {
            return slot;
        }
        match &e.kind {
            // Ranges, `^n` and `i, j` are lowered by the index that holds them (rejected elsewhere).
            ExprKind::Error
            | ExprKind::Super
            | ExprKind::Range { .. }
            | ExprKind::Subscripts(_) => lit("Empty"),
            ExprKind::FromEnd(x) => self.expr(x),
            ExprKind::Object(_) => match self.ty(e) {
                ty @ Type::Struct(_) => {
                    let t = VExpr::Name(self.temp(&ty));
                    let once = self.runs_once();
                    self.struct_lit_fill(e, &t, once);
                    t
                }
                _ => lit("Empty"),
            },
            ExprKind::Array(_) if matches!(self.ty(e), Type::Struct(_)) => {
                let ty = self.ty(e);
                let t = VExpr::Name(self.temp(&ty));
                let once = self.runs_once();
                self.struct_lit_fill(e, &t, once);
                t
            }
            ExprKind::Int { value, hex, .. } => int_lit(*value, &self.ty(e), *hex),
            ExprKind::Float { text, suffix } => match suffix {
                NumSuffix::F => {
                    let f: f64 = text.parse().unwrap_or(0.0);
                    lit(if f == f.trunc() && f.abs() < 1e7 {
                        format!("{f:.0}!")
                    } else {
                        format!("{f}!")
                    })
                }
                NumSuffix::M => decimal_lit(text),
                _ => lit(double_lit(text.parse().unwrap_or(0.0))),
            },
            ExprKind::Str(s) => self.str_lit(s),
            // `RAS_RegExp("a+", "gi")`: a `VBScript.RegExp` with that pattern and flags.
            ExprKind::Regex(re) => {
                let mut args = vec![self.str_lit(&crate::regex::pattern_of(re))];
                let flags = re.object_flags();
                if !flags.is_empty() {
                    args.push(self.str_lit(&flags));
                }
                // One object for every evaluation when nothing can change it (spec §2.8).
                let shared = self.info().shared_regex.contains(&e.id);
                call(
                    if shared {
                        "RAS_SharedRegExp"
                    } else {
                        "RAS_RegExp"
                    },
                    args,
                )
            }
            ExprKind::Template(parts) => {
                let mut acc: Option<VExpr> = None;
                for p in parts {
                    let v = match p {
                        ast::TemplatePart::Str(s) => self.str_lit(s),
                        ast::TemplatePart::Expr(x) => {
                            let ty = self.ty(x);
                            let v = self.expr(x);
                            self.to_string(v, &ty)
                        }
                    };
                    acc = Some(match acc {
                        None => v,
                        Some(a) => bin("&", a, v),
                    });
                }
                acc.unwrap_or_else(|| lit("\"\""))
            }
            ExprKind::Bool(b) => lit(if *b { "True" } else { "False" }),
            ExprKind::Null | ExprKind::Undefined => lit("Nothing"),
            ExprKind::Name(id) => self.name_expr(e, &id.text),
            ExprKind::This => match self.info().res.get(&e.id) {
                Some(Res::Local(l)) => self.local_expr(*l),
                _ => self.frame().this.clone().unwrap_or_else(|| lit("Me")),
            },
            ExprKind::Paren(inner) | ExprKind::NonNull(inner) => self.expr(inner),
            ExprKind::Array(_) => self.array_value(e),
            ExprKind::Arrow(a) => self.closure_value(e, a),
            ExprKind::Unary { op, operand } => {
                if let (UnaryOp::Neg, ExprKind::Int { value, .. }) = (op, &operand.peel().kind) {
                    return int_lit(-*value, &self.ty(e), false);
                }
                let v = self.expr(operand);
                match op {
                    UnaryOp::Not => v.not(),
                    UnaryOp::Neg => match v {
                        VExpr::Lit(s)
                            if !s.starts_with('-')
                                && !s.starts_with('(')
                                && !s.starts_with('"')
                                && !s.starts_with('&') =>
                        {
                            lit(format!("-{s}"))
                        }
                        other => VExpr::Neg(Box::new(other)),
                    },
                    UnaryOp::Plus => v,
                    UnaryOp::BitNot => VExpr::Not(Box::new(v)),
                    UnaryOp::TypeOf => call("TypeName", vec![v]),
                }
            }
            ExprKind::IncDec {
                inc,
                prefix,
                operand,
            } => {
                let (t, ty) = self.lvalue_ex(operand, true);
                let one = self.one_for(&ty);
                let next = bin(if *inc { "+" } else { "-" }, t.clone(), one);
                if *prefix {
                    self.emit(assign(t.clone(), next));
                    t
                } else {
                    let old = VExpr::Name(self.temp(&ty));
                    self.emit(assign(old.clone(), t.clone()));
                    self.emit(assign(t, next));
                    old
                }
            }
            ExprKind::Binary { op, lhs, rhs } => self.binary(e, *op, lhs, rhs),
            ExprKind::Assign { op, target, value } => self.assign_expr(*op, target, value),
            ExprKind::Ternary { .. } => {
                let ty = self.ty(e);
                let t = VExpr::Name(self.temp(&ty));
                self.expr_into(e, &t, &ty);
                t
            }
            ExprKind::Call { .. } => self.call(e, true).unwrap_or_else(|| lit("Empty")),
            ExprKind::New { ty, args } => self.new_expr(e, ty, self.info().call_args(e.id, args)),
            // Reordered into the call's arguments by the checker (spec §3.3).
            ExprKind::NamedArg { value, .. } => self.expr(value),
            ExprKind::Member { object, name, .. } => self.member_expr(e, object, &name.text),
            ExprKind::Index { object, index } => self.index_expr(e, object, index),
            ExprKind::As { expr, .. } => {
                let from = self.ty(expr);
                let to = self.ty(e);
                if from == Type::Null {
                    return self.null_for(&to);
                }
                let v = self.expr(expr);
                self.convert(v, &from, &to)
            }
            ExprKind::InstanceOf { expr, ty } => {
                let v = self.expr(expr);
                let tps: Vec<TypeParamDef> = Vec::new();
                let _ = tps;
                let target = self.resolve_static_type(ty);
                let cname = match &target {
                    Type::Class(c, args) => self.class_name(*c, args),
                    _ => "Object".into(),
                };
                lit(format!("(TypeOf {} Is {cname})", v.print()))
            }
        }
    }

    /// Resolves a type written in an expression (`x instanceof T`) in the current instantiation.
    fn resolve_static_type(&mut self, t: &ast::TypeRef) -> Type {
        let ast::TypeRef::Named { path, args, .. } = t else {
            return Type::Error;
        };
        let m = self.src_module();
        let sym = if path.len() == 1 {
            if let Some(b) = self.frame().env.get(&path[0].text) {
                return b.clone();
            }
            self.prog.modules[m]
                .scope
                .get(&path[0].text)
                .or_else(|| self.prog.globals.get(&path[0].text))
                .cloned()
        } else {
            match self.prog.modules[m].scope.get(&path[0].text) {
                Some(Sym::Module(t)) => self.prog.modules[*t].exports.get(&path[1].text).cloned(),
                _ => self
                    .prog
                    .namespaces
                    .get(&path[0].text)
                    .and_then(|n| n.get(&path[1].text))
                    .cloned(),
            }
        };
        match sym {
            Some(Sym::Class(c)) => {
                let targs = args.iter().map(|a| self.resolve_static_type(a)).collect();
                Type::Class(c, targs)
            }
            _ => Type::Error,
        }
    }

    fn one_for(&self, ty: &Type) -> VExpr {
        lit(match ty {
            Type::Long => "1^",
            Type::Double => "1#",
            Type::Float => "1!",
            Type::Byte | Type::Short => "1",
            _ => "1&",
        })
    }

    fn name_expr(&mut self, e: &Expr, text: &str) -> VExpr {
        match self.info().res.get(&e.id) {
            Some(Res::Local(l)) => self.local_expr(*l),
            Some(Res::Global(v)) => match self.pc.demoted.get(v) {
                Some(n) => VExpr::Name(n.clone()),
                None => self.var_ref(*v),
            },
            Some(Res::Fn(f)) => {
                // Host function read like a property (`Now`, `Cells`).
                let n = VExpr::Name(self.prog.fns[*f].vba_name().to_string());
                match (
                    &self.pc.qualifier,
                    self.info().auto_qualified.contains(&e.id),
                ) {
                    (Some(q), true) => q.clone().member(self.prog.fns[*f].vba_name().to_string()),
                    _ => n,
                }
            }
            Some(Res::EnumMember(en, i)) => self.enum_value(*en, *i),
            Some(Res::Intrinsic(i)) => self
                .intrinsic(e, *i, None, &[], true)
                .unwrap_or_else(|| lit("Empty")),
            // A property of the module (spec §3.6): `Property Get` is read like a variable.
            Some(Res::Property { get: Some(g), .. }) => {
                let g = *g;
                self.property_ref(g, None)
            }
            _ => VExpr::Name(names::valid_ident(text)),
        }
    }

    /// A property made of accessors, as VBA reads or assigns it: `f` is the accessor used.
    /// For a property of a module (of a form, a sheet), `object` is the instance it is reached
    /// through (`frmInput.total`), `None` for the module itself (`total`, `Module1.total`).
    fn property_ref(&mut self, f: FnId, object: Option<VExpr>) -> VExpr {
        match object {
            Some(o) if !o.is_lit("Me") => {
                let name = self.fn_name(f, &[]);
                o.member(name)
            }
            // The module's own property; `this.total` in the file of a form.
            _ if self.prog.fns[f].accessor.is_some() => {
                let callee = self.fn_callee(f, &[]);
                // Inside `Property Get total`, `total = v` would set the result: the setter
                // is reached through the module.
                let own_getter = self.prog.fns[f].is_setter()
                    && self.frame().fn_id.is_some_and(|g| {
                        self.prog.fns[g].is_getter() && self.prog.accessor_pair(g).1 == Some(f)
                    })
                    && self.pc.frames.len() == 1;
                match callee {
                    VExpr::Name(name) if own_getter => {
                        let md = &self.prog.modules[self.prog.fns[f].module];
                        if md.form.is_some() {
                            lit("Me").member(name)
                        } else {
                            VExpr::Name(md.vba_name.clone()).member(name)
                        }
                    }
                    other => other,
                }
            }
            // Private members cannot be reached through `Me.`.
            _ => VExpr::Name(self.fn_name(f, &[])),
        }
    }

    fn enum_value(&self, en: EnumId, i: usize) -> VExpr {
        let d = &self.prog.enums[en];
        if d.host && !d.late_bound {
            VExpr::Name(d.members[i].name.clone())
        } else {
            // RAS enums are emitted as literals so that private enums work from any module.
            long(d.members[i].value)
        }
    }

    fn member_expr(&mut self, e: &Expr, object: &Expr, member: &str) -> VExpr {
        let info = self.info();
        let res = info.res.get(&e.id).cloned();
        let obj_is_ns = matches!(info.ty(object.id), Type::Ns(_));
        match res {
            Some(Res::Field(c, idx)) => {
                let fty = self.ty(e);
                let o = if obj_is_ns {
                    None
                } else {
                    Some(self.expr(object))
                };
                self.field_target(c, idx, &fty, o)
            }
            Some(Res::Global(v)) => self.var_ref(v),
            Some(Res::EnumMember(en, i)) => self.enum_value(en, i),
            Some(Res::Intrinsic(i)) => self
                .intrinsic(e, i, Some(object), &[], true)
                .unwrap_or_else(|| lit("Empty")),
            Some(Res::Fn(f)) => VExpr::Name(self.prog.fns[f].vba_name().to_string()),
            // A property of a module, of a form or of a sheet (spec §3.6).
            Some(Res::Property { get: Some(g), .. }) if self.prog.fns[g].accessor.is_some() => {
                let o = if obj_is_ns {
                    None
                } else {
                    Some(self.expr(object))
                };
                self.property_ref(g, o)
            }
            Some(Res::Property { get: Some(g), .. }) if obj_is_ns => {
                // static getter
                let callee = self.static_callee(g);
                VExpr::Call(Box::new(callee), vec![])
            }
            Some(Res::Method(f)) => {
                let o = self.expr(object);
                o.member(self.prog.fns[f].vba_name().to_string())
            }
            _ => {
                let o = self.expr(object);
                let own = o.is_lit("Me");
                if own {
                    // Private members cannot be reached through `Me.`.
                    VExpr::Name(names::member_ident(member))
                } else {
                    o.member(
                        self.late_member_name(object, member)
                            .unwrap_or_else(|| names::member_ident(member)),
                    )
                }
            }
        }
    }

    /// A member reached by late binding (`activeSheet.cells`): when a bundled host interface has a
    /// member of that name, it is written with the type library's spelling (`Cells`). VBA finds it
    /// either way; this keeps the VBE from showing two spellings of one name.
    fn late_member_name(&self, object: &Expr, written: &str) -> Option<String> {
        let late = match self.ty(object) {
            Type::Any | Type::CellValue | Type::Object | Type::Union(_) => true,
            Type::Class(c, _) => self.prog.classes[c].kind == ClassKind::Host,
            _ => false,
        };
        if !late {
            return None;
        }
        self.prog
            .host_member_spelling
            .get(&written.to_lowercase())
            .cloned()
    }

    fn static_callee(&mut self, f: FnId) -> VExpr {
        let name = self.fn_name(f, &[]);
        let m = self.prog.fns[f].module;
        self.module_member(m, name)
    }

    fn index_expr(&mut self, e: &Expr, object: &Expr, index: &Expr) -> VExpr {
        let ot = self.ty(object);
        if matches!(index.kind, ExprKind::Range { .. }) {
            return self.range_expr(e, object, index);
        }
        if let ExprKind::Subscripts(subs) = &index.kind {
            // `v[i, j]` → `v(i, j)`: the subscripts as written (spec §4.6).
            let all: Vec<&Expr> = std::iter::once(object).chain(subs.iter()).collect();
            let mut ops = self.operands(&all).into_iter();
            let o = ops.next().unwrap();
            return o.index(ops.collect());
        }
        match &ot {
            Type::Array(_) => {
                // `a[r][c]` on a 2-D array is one access `a(r, c)`.
                if let ExprKind::Index {
                    object: base,
                    index: row,
                } = &object.peel().kind
                {
                    if self.ty(base).dims() == 2 {
                        let from_end = has_from_end(row) || has_from_end(index);
                        let b = if from_end {
                            self.stable_array(base)
                        } else {
                            self.expr(base)
                        };
                        let ix = self.operands(&[row, index]);
                        let ix = self.from_end_2d(&b, row, index, ix);
                        return b.index(ix);
                    }
                }
                if ot.dims() == 2 {
                    // `m[r]` alone: a copy of the row (spec §4.5).
                    let b = self.stable_array(object);
                    let k = self.expr(index);
                    let r = if has_from_end(index) {
                        bin("-", call("RAS_Len", vec![b.clone()]), k)
                    } else {
                        k
                    };
                    return self.row_of(&b, &ot, r);
                }
                if has_from_end(index) {
                    let b = self.stable_array(object);
                    let k = self.expr(index);
                    let len = self.len_of(b.clone(), &ot);
                    return b.index(vec![bin("-", len, k)]);
                }
                let b = self.expr(object);
                let i = self.expr(index);
                b.index(vec![i])
            }
            Type::Str => {
                let ops = self.operands(&[object, index]);
                let mut it = ops.into_iter();
                let (s, i) = (it.next().unwrap(), it.next().unwrap());
                if has_from_end(index) {
                    // `s[^k]` → `Mid$(s, Len(s) - k + 1, 1)`
                    let s = self.spill(s, &Type::Str);
                    let at = bin("-", call("Len", vec![s.clone()]), i).plus(1);
                    return call("Mid$", vec![s, at, long(1)]);
                }
                call("Mid$", vec![s, i.plus(1), long(1)])
            }
            Type::Struct(_) => {
                let b = self.expr(object);
                b.member(tuple_field(index))
            }
            Type::Map(_, v) => {
                let ops = self.operands(&[object, index]);
                let mut it = ops.into_iter();
                let (d, k) = (it.next().unwrap(), it.next().unwrap());
                self.map_get(d, k, &self.subst(v))
            }
            _ => {
                let _ = e;
                let ops = self.operands(&[object, index]);
                let mut it = ops.into_iter();
                let (o, i) = (it.next().unwrap(), it.next().unwrap());
                o.index(vec![i])
            }
        }
    }

    /// The indices `[r, c]` of a 2-D access whose row or column counts from the end (`a[^1][0]`).
    fn from_end_2d(&mut self, b: &VExpr, row: &Expr, col: &Expr, ix: Vec<VExpr>) -> Vec<VExpr> {
        let mut it = ix.into_iter();
        let (r, c) = (it.next().unwrap(), it.next().unwrap());
        let r = if has_from_end(row) {
            bin("-", call("RAS_Len", vec![b.clone()]), r)
        } else {
            r
        };
        let c = if has_from_end(col) {
            bin("-", call("RAS_Len2", vec![b.clone()]), c)
        } else {
            c
        };
        vec![r, c]
    }

    /// The ends of the range `index` (spec §4.5).
    fn range_ends(&mut self, index: &Expr) -> (RangeEnd, RangeEnd) {
        let ExprKind::Range { start, end } = &index.kind else {
            return (RangeEnd::Abs(long(0)), RangeEnd::Len);
        };
        let one = |lw: &mut Self, b: &Option<Box<Expr>>, missing: RangeEnd| match b.as_deref() {
            None => missing,
            Some(x) => match &x.kind {
                ExprKind::FromEnd(k) => RangeEnd::FromEnd(lw.expr(k)),
                _ => RangeEnd::Abs(lw.expr(x)),
            },
        };
        let s = one(self, start, RangeEnd::Abs(long(0)));
        let e = one(self, end, RangeEnd::Len);
        (s, e)
    }

    /// `xs[a..b]` / `s[a..b]` (spec §4.5).
    fn range_expr(&mut self, e: &Expr, object: &Expr, index: &Expr) -> VExpr {
        let ty = self.ty(e);
        if ty == Type::Str {
            let s = self.expr(object);
            let s = self.spill(s, &Type::Str);
            let (a, b) = self.range_ends(index);
            let len = || call("Len", vec![s.clone()]);
            let end = |r: RangeEnd| match r {
                RangeEnd::Abs(v) | RangeEnd::Js(v) => v,
                RangeEnd::FromEnd(k) => bin("-", len(), k),
                RangeEnd::Len => len(),
            };
            let (a, b) = (end(a), end(b));
            return call("RAS_StrRange", vec![s.clone(), a, b]);
        }
        let t = VExpr::Name(self.temp(&ty));
        self.range_into(object, index, &t, &ty);
        t
    }

    fn range_into(&mut self, object: &Expr, index: &Expr, dest: &VExpr, ty: &Type) {
        let src = self.stable_array(object);
        let (a, b) = self.range_ends(index);
        self.copy_range(src, ty, a, b, dest);
    }

    fn map_get(&mut self, d: VExpr, k: VExpr, vty: &Type) -> VExpr {
        // `d(k)` would silently add a missing key.
        if vty.is_object() {
            return call("RAS_MapGetObj", vec![d, k]);
        }
        let v = call("RAS_MapGet", vec![d, k]);
        // A missing key yields the zero value of the value type, not Empty (`CStr(Empty)` is "", not "0").
        let conv = match vty {
            Type::Int | Type::Enum(_) => "CLng",
            Type::Short => "CInt",
            Type::Byte => "CByte",
            Type::Long => "CLngLng",
            Type::Double => "CDbl",
            Type::Float => "CSng",
            Type::Currency => "CCur",
            Type::Decimal => "CDec",
            Type::Date => "CDate",
            Type::Ptr => "CLngPtr",
            Type::Bool => "CBool",
            Type::Str => "CStr",
            _ => return v,
        };
        call(conv, vec![v])
    }

    /// Lowers an assignment target to a VBA l-value plus its type.
    pub(crate) fn lvalue(&mut self, e: &Expr) -> (VExpr, Type) {
        self.lvalue_ex(e, false)
    }

    /// `stable`: the target is read and written (`a[i()] += 1`), so indices and receivers
    /// with side effects are evaluated once into temporaries.
    pub(crate) fn lvalue_ex(&mut self, e: &Expr, stable: bool) -> (VExpr, Type) {
        let ty = self.ty(e);
        if let Some(slot) = self.bulk_slot(e.peel()) {
            return (slot, Type::Any);
        }
        let inner = e.peel();
        let v = match &inner.kind {
            ExprKind::Index { object, index } => {
                let ot = self.ty(object);
                if ot.is_array() {
                    if let ExprKind::Index {
                        object: base,
                        index: row,
                    } = &object.peel().kind
                    {
                        if self.ty(base).dims() == 2 {
                            let (b, _) = self.lvalue_ex(base, stable);
                            let r = self.expr(row);
                            let r = if stable { self.spill(r, &Type::Int) } else { r };
                            let c = self.expr(index);
                            let c = if stable { self.spill(c, &Type::Int) } else { c };
                            let ix = self.from_end_2d(&b, row, index, vec![r, c]);
                            return (b.index(ix), ty);
                        }
                    }
                    let (b, _) = self.lvalue_ex(object, stable);
                    let i = self.expr(index);
                    let i = if stable { self.spill(i, &Type::Int) } else { i };
                    if has_from_end(index) {
                        let len = self.len_of(b.clone(), &ot);
                        return (b.clone().index(vec![bin("-", len, i)]), ty);
                    }
                    b.index(vec![i])
                } else if matches!(ot, Type::Struct(_)) {
                    let (b, _) = self.lvalue_ex(object, stable);
                    b.member(tuple_field(index))
                } else {
                    // An element of the array a `Variant` variable holds is written in place
                    // (a copy of the variable would take the write: arrays are values).
                    let o = if self.is_variant_var(object) {
                        self.lvalue_ex(object, stable).0
                    } else {
                        let o = self.expr(object);
                        if stable {
                            self.spill(o, &ot)
                        } else {
                            o
                        }
                    };
                    // `v[i, j]` → `v(i, j)` (spec §4.6).
                    let subs = match &index.kind {
                        ExprKind::Subscripts(subs) => subs.iter().collect(),
                        _ => vec![&**index],
                    };
                    let mut ix = Vec::with_capacity(subs.len());
                    for s in subs {
                        let it = self.ty(s);
                        let i = self.expr(s);
                        ix.push(if stable { self.spill(i, &it) } else { i });
                    }
                    let element = o.index(ix);
                    self.pc.dynamic_elements.insert(element.print());
                    element
                }
            }
            ExprKind::Member { object, name, .. } => {
                let res = self.info().res.get(&inner.id).cloned();
                let obj_is_ns = matches!(self.info().ty(object.id), Type::Ns(_));
                match res {
                    Some(Res::Field(c, idx)) => {
                        let o = if obj_is_ns {
                            None
                        } else {
                            let ot = self.ty(object);
                            let o = self.expr(object);
                            Some(if stable { self.spill_object(o, &ot) } else { o })
                        };
                        self.field_target(c, idx, &ty, o)
                    }
                    Some(Res::Global(v)) => self.var_ref(v),
                    // A property of a module, of a form or of a sheet (spec §3.6).
                    Some(Res::Property { get, set })
                        if get
                            .or(set)
                            .is_some_and(|f| self.prog.fns[f].accessor.is_some()) =>
                    {
                        let f = set.or(get).unwrap();
                        let o = if obj_is_ns {
                            None
                        } else {
                            let ot = self.ty(object);
                            let o = self.expr(object);
                            Some(if stable { self.spill_object(o, &ot) } else { o })
                        };
                        let v = self.property_ref(f, o);
                        self.pc.dynamic_elements.insert(v.print());
                        v
                    }
                    _ => {
                        let ot = self.ty(object);
                        let o = self.expr(object);
                        let o = if stable { self.spill_object(o, &ot) } else { o };
                        if o.is_lit("Me") {
                            let member = names::member_ident(&name.text);
                            // (A property of the class is no variable to pass by reference.)
                            if matches!(res, Some(Res::Property { .. })) {
                                self.pc.dynamic_elements.insert(member.clone());
                            }
                            VExpr::Name(member)
                        } else {
                            o.member(
                                self.late_member_name(object, &name.text)
                                    .unwrap_or_else(|| names::member_ident(&name.text)),
                            )
                        }
                    }
                }
            }
            ExprKind::Name(_) => match self.info().res.get(&inner.id).cloned() {
                // A property of the module: assigned through `Property Let` / `Set`.
                Some(Res::Property { get, set }) if get.or(set).is_some() => {
                    let v = self.property_ref(set.or(get).unwrap(), None);
                    self.pc.dynamic_elements.insert(v.print());
                    v
                }
                _ => self.expr(inner),
            },
            // `obj.item(key) = v`: a property with parameters (spec §3.6.2, §3.6.3).
            ExprKind::Call { args, .. } => {
                let args = self.info().call_args(inner.id, args);
                let v = self.expr(inner);
                let v = match v {
                    // Read and written (`+=`): the receiver and the arguments are evaluated once.
                    VExpr::Call(callee, argv) if stable => {
                        let callee = match *callee {
                            VExpr::Member(o, name) => {
                                let o = self.spill_object(*o, &Type::Object);
                                o.member(name)
                            }
                            other => other,
                        };
                        let argv = argv
                            .into_iter()
                            .enumerate()
                            .map(|(i, a)| {
                                let at = args.get(i).map(|x| self.ty(x)).unwrap_or(Type::Any);
                                match a {
                                    VExpr::Missing => a,
                                    _ if at == Type::Null => a,
                                    _ => self.spill(a, &at),
                                }
                            })
                            .collect();
                        VExpr::Call(Box::new(callee), argv)
                    }
                    other => other,
                };
                // (A property: passed by reference, the value would go into a copy.)
                self.pc.dynamic_elements.insert(v.print());
                // A cell range is assigned to through its default member (`.Value`).
                let info = self.info();
                let ty = self.prog.default_member_target(info, inner).unwrap_or(ty);
                return (v, ty);
            }
            _ => self.expr(inner),
        };
        // `listBox.list = rows`: a host property with parameters, all omitted.
        if matches!(inner.kind, ExprKind::Member { .. }) {
            let info = self.info();
            if let Some(vt) = self.prog.default_member_target(info, inner) {
                return (v, vt);
            }
        }
        (v, ty)
    }

    /// `e` is a variable or field of type `any` / `cellValue` (a VBA `Variant` variable).
    fn is_variant_var(&self, e: &Expr) -> bool {
        let inner = e.peel();
        if !matches!(self.ty(inner), Type::Any | Type::CellValue) {
            return false;
        }
        match (&inner.kind, self.info().res.get(&inner.id)) {
            (ExprKind::Name(_), Some(Res::Local(_) | Res::Global(_))) => true,
            (ExprKind::Member { .. }, Some(Res::Global(_))) => true,
            (ExprKind::Member { .. }, Some(Res::Field(c, _))) => {
                self.prog.classes[*c].kind != ClassKind::Host
            }
            _ => false,
        }
    }

    /// `ws.cells(1, 2) = v`: VBA assigns to the default member of the cell range the property
    /// returns (`.Value`), with `Let` whatever the value is.
    fn default_member_assign(&mut self, target: &Expr, value: &Expr) -> Option<VExpr> {
        let info = self.info();
        self.prog.default_member_target(info, target)?;
        let (t, _) = self.lvalue_ex(target, false);
        let v = if self.ty(value) == Type::Null {
            lit("Empty")
        } else {
            self.expr(value)
        };
        self.emit(assign(t.clone(), v));
        Some(t)
    }

    /// Keeps member chains (`ws.Range("A1").Font`) as they are, but evaluates calls only once.
    fn spill_object(&mut self, o: VExpr, ty: &Type) -> VExpr {
        fn pure_chain(v: &VExpr) -> bool {
            match v {
                VExpr::Lit(_) | VExpr::Name(_) => true,
                VExpr::Member(o, _) => pure_chain(o),
                _ => false,
            }
        }
        if pure_chain(&o) {
            o
        } else {
            let t = VExpr::Name(self.temp(ty));
            self.emit(set(t.clone(), o));
            t
        }
    }

    fn arith(
        &mut self,
        op: BinaryOp,
        l: VExpr,
        lt: &Type,
        r: VExpr,
        rt: &Type,
        result: &Type,
    ) -> VExpr {
        let small = |t: &Type| matches!(t, Type::Byte | Type::Short);
        // `Integer * Integer` overflows as Integer in VBA: promote to Long (spec §2.3).
        let l = if small(lt) && small(rt) && op.is_arithmetic() {
            call("CLng", vec![l])
        } else {
            l
        };
        let int_like = |t: &Type| t.is_integer() || matches!(t, Type::Enum(_));
        match op {
            BinaryOp::Add if *result == Type::Str => {
                let a = self.to_string(l, lt);
                let b = self.to_string(r, rt);
                bin("&", a, b)
            }
            BinaryOp::Add => bin("+", l, r),
            BinaryOp::Sub => bin("-", l, r),
            BinaryOp::Mul => bin("*", l, r),
            // Integer division truncates toward zero, like C# (spec §2.3).
            BinaryOp::Div if int_like(lt) && int_like(rt) => bin("\\", l, r),
            BinaryOp::Div => bin("/", l, r),
            BinaryOp::Rem if int_like(lt) && int_like(rt) => bin("Mod", l, r),
            // VBA's Mod rounds real operands first.
            BinaryOp::Rem => call("RAS_FMod", vec![l, r]),
            BinaryOp::Pow => bin("^", l, r),
            BinaryOp::Lt => bin("<", l, r),
            BinaryOp::Le => bin("<=", l, r),
            BinaryOp::Gt => bin(">", l, r),
            BinaryOp::Ge => bin(">=", l, r),
            BinaryOp::BitAnd => bin("And", l, r),
            BinaryOp::BitOr => bin("Or", l, r),
            BinaryOp::BitXor => bin("Xor", l, r),
            BinaryOp::Shl => call("RAS_Shl", vec![l, r]),
            BinaryOp::Shr => call("RAS_Shr", vec![l, r]),
            BinaryOp::Eq => bin("=", l, r),
            BinaryOp::Ne => bin("<>", l, r),
            BinaryOp::And => bin("And", l, r),
            BinaryOp::Or | BinaryOp::Coalesce => bin("Or", l, r),
        }
    }

    /// Operands that can be evaluated eagerly without raising or side effects.
    fn is_safe_operand(&self, e: &Expr) -> bool {
        match &e.peel().kind {
            ExprKind::Int { .. }
            | ExprKind::Float { .. }
            | ExprKind::Str(_)
            | ExprKind::Bool(_)
            | ExprKind::Null => true,
            ExprKind::Name(_) => matches!(
                self.info().res.get(&e.peel().id),
                Some(Res::Local(_) | Res::EnumMember(..))
            ),
            ExprKind::Unary {
                op: UnaryOp::Not,
                operand,
            } => self.is_safe_operand(operand),
            ExprKind::Binary { op, lhs, rhs } => {
                (op.is_comparison() || matches!(op, BinaryOp::And | BinaryOp::Or))
                    && self.is_safe_operand(lhs)
                    && self.is_safe_operand(rhs)
                    && !self.ty(lhs).is_object()
                    && !matches!(self.ty(lhs), Type::Any | Type::CellValue | Type::Union(_))
                    && !matches!(self.ty(rhs), Type::Any | Type::CellValue | Type::Union(_))
            }
            _ => false,
        }
    }

    fn binary(&mut self, e: &Expr, op: BinaryOp, lhs: &Expr, rhs: &Expr) -> VExpr {
        let (lt, rt) = (self.ty(lhs), self.ty(rhs));
        match op {
            BinaryOp::And | BinaryOp::Or => {
                let l = self.expr(lhs);
                let (pre, r) = self.capture(|lw| lw.expr(rhs));
                if pre.is_empty() && self.is_safe_operand(rhs) {
                    return bin(if op == BinaryOp::And { "And" } else { "Or" }, l, r);
                }
                // VBA's And / Or evaluate both sides: short-circuit by hand (spec §13.2).
                let t = VExpr::Name(self.temp(&Type::Bool));
                self.emit(assign(t.clone(), l));
                let mut body = pre;
                body.push(assign(t.clone(), r));
                let c = if op == BinaryOp::And {
                    t.clone()
                } else {
                    t.clone().not()
                };
                self.emit(if_then(c, body));
                t
            }
            BinaryOp::Coalesce => {
                let ty = self.ty(e);
                let l = self.expr(lhs);
                let l = self.spill(l, &lt);
                let t = VExpr::Name(self.temp(&ty));
                let test = if lt.is_object() {
                    bin("Is", l.clone(), lit("Nothing"))
                } else {
                    call("RAS_IsNullish", vec![l.clone()])
                };
                let (then_b, _) = self.capture(|lw| lw.expr_into(rhs, &t, &ty));
                let (else_b, _) = self.capture(|lw| lw.store(&t, &ty, l, &lt));
                self.emit(if_else(test, then_b, else_b));
                t
            }
            BinaryOp::Eq | BinaryOp::Ne => {
                let negate = op == BinaryOp::Ne;
                let v = if lt == Type::Null && rt == Type::Null {
                    lit("True")
                } else if lt == Type::Null || rt == Type::Null {
                    let (other, oty) = if lt == Type::Null {
                        (rhs, &rt)
                    } else {
                        (lhs, &lt)
                    };
                    let v = self.expr(other);
                    if oty.is_object() {
                        bin("Is", v, lit("Nothing"))
                    } else if oty.is_dynamic() {
                        call("RAS_IsNullish", vec![v])
                    } else {
                        lit("False")
                    }
                } else {
                    let ops = self.operands(&[lhs, rhs]);
                    let mut it = ops.into_iter();
                    let (l, r) = (it.next().unwrap(), it.next().unwrap());
                    // A union may hold a value of another kind: such values are not equal (spec §2.6.2).
                    if lt.is_value_union() || rt.is_value_union() {
                        call("RAS_UnionEq", vec![l, r])
                    // Objects compare by identity (spec §13.2).
                    } else if lt.is_object() || rt.is_object() {
                        bin("Is", l, r)
                    } else {
                        bin("=", l, r)
                    }
                };
                if negate {
                    v.not()
                } else {
                    v
                }
            }
            _ => {
                let result = self.ty(e);
                let ops = self.operands(&[lhs, rhs]);
                let mut it = ops.into_iter();
                let (l, r) = (it.next().unwrap(), it.next().unwrap());
                self.arith(op, l, &lt, r, &rt, &result)
            }
        }
    }

    /// Buffer element standing in for a cell access inside a bulk-transfer loop (spec §9).
    fn bulk_slot(&self, e: &Expr) -> Option<VExpr> {
        if self.pc.bulk.is_empty() || self.pc.frames.len() != self.pc.bulk_depth {
            return None;
        }
        self.pc.bulk.get(&e.id).map(|s| s.element.clone())
    }

    fn assign_expr(&mut self, op: Option<BinaryOp>, target: &Expr, value: &Expr) -> VExpr {
        if let (None, Some(slot)) = (op, self.bulk_slot(target.peel())) {
            // Cell values are never objects: a plain element assignment.
            let v = self.expr(value);
            self.emit(assign(slot.clone(), v));
            return slot;
        }
        if op.is_none() {
            if let Some(t) = self.default_member_assign(target, value) {
                return t;
            }
        }
        let info = self.info();
        let through_default = self.prog.default_member_target(info, target).is_some();
        let (t, tty) = self.lvalue_ex(target, op.is_some());
        match op {
            None => self.expr_into(value, &t, &tty),
            Some(op) => {
                let vty = self.ty(value);
                let v = self.expr(value);
                let result = if tty == Type::Str {
                    Type::Str
                } else {
                    tty.clone()
                };
                let combined = self.arith(op, t.clone(), &tty, v, &vty, &result);
                if through_default {
                    // The value of a cell: never an object.
                    self.emit(assign(t.clone(), combined));
                } else {
                    self.store(&t, &tty, combined, &result);
                }
            }
        }
        t
    }

    /// Evaluates `e` directly into `target` (avoids temporaries for ternaries, arrays and fused loops).
    pub(crate) fn expr_into(&mut self, e: &Expr, target: &VExpr, ty: &Type) {
        let inner = e.peel();
        match &inner.kind {
            ExprKind::Ternary { cond, then, els } => {
                // `IIf` evaluates both branches: always an If statement (spec §13.2).
                let c = self.cond(cond);
                let (tb, _) = self.capture(|lw| lw.expr_into(then, target, ty));
                let (eb, _) = self.capture(|lw| lw.expr_into(els, target, ty));
                self.emit(flatten_if(c, tb, eb));
            }
            ExprKind::Object(_) | ExprKind::Array(_)
                if matches!(self.ty(inner), Type::Struct(_)) =>
            {
                self.struct_lit_into(inner, target)
            }
            // `x = Excel.errorToNull(v)`: the assignment copies `v` into `x` anyway (arrays are
            // values), so the error values are cleared in `x` itself, without another copy
            // (spec §13.3). (Not the return variable: `f` as an argument inside `f` is a call.)
            ExprKind::Call { args, .. }
                if args.len() == 1
                    && matches!(
                        self.info().calls.get(&inner.id).map(|c| &c.target),
                        Some(CallTarget::Intrinsic(Intr::ExcelErrorToNull))
                    )
                    && matches!(target, VExpr::Name(n) if *n != self.pc.proc_name) =>
            {
                self.expr_into(&args[0], target, ty);
                self.emit(call_stmt("RAS_ErrorToNullInPlace", vec![target.clone()]));
            }
            // (`f(i) = x` inside function `f` would be a recursive call, so the return variable is excluded)
            ExprKind::Array(_)
            | ExprKind::New { .. }
            | ExprKind::Call { .. }
            | ExprKind::Index { .. }
                if self.ty(inner).is_array()
                    && matches!(target, VExpr::Name(n) if *n != self.pc.proc_name || self.pc.rets.len() > 1) =>
            {
                if !self.array_into(inner, target, ty) {
                    let v = self.expr(inner);
                    let vt = self.ty(inner);
                    self.store(target, ty, v, &vt);
                }
            }
            _ => {
                let vt = self.ty(inner);
                let v = if vt == Type::Null {
                    lit("Nothing")
                } else {
                    self.expr(inner)
                };
                self.store(target, ty, v, &vt);
            }
        }
    }

    /// Builds a struct literal (`{ a: 1 }`, tuple `[1, "x"]`) in `target`, field by field.
    /// The fields are written straight into `target` when the values cannot observe it;
    /// otherwise into a temporary that is copied afterwards.
    pub(crate) fn struct_lit_into(&mut self, e: &Expr, target: &VExpr) {
        fn root(v: &VExpr) -> Option<&str> {
            match v {
                VExpr::Name(n) => Some(n),
                VExpr::Member(o, _) => root(o),
                VExpr::Call(f, _) => root(f),
                _ => None,
            }
        }
        let values: Vec<&Expr> = match &e.kind {
            ExprKind::Object(props) => props.iter().map(|p| &p.value).collect(),
            ExprKind::Array(items) => items.iter().collect(),
            _ => Vec::new(),
        };
        let direct = match root(target) {
            // The return variable cannot be read back (`f.x` on the right would be a call).
            Some(r) if *r == self.pc.proc_name && matches!(target, VExpr::Name(_)) => {
                self.pc.rets.len() == 1
            }
            Some(r) => {
                self.pc.locals.iter().any(|l| l.0 == r)
                    && !values.iter().any(|v| self.ast_mentions(v, r))
                    && !target_index_mentions(target, r)
            }
            None => false,
        };
        if direct {
            let fresh = match target {
                VExpr::Name(n) => {
                    (*n == self.pc.proc_name && self.pc.rets.len() == 1)
                        || self.pc.fresh_target.as_deref() == Some(n.as_str())
                }
                _ => false,
            };
            self.pc.fresh_target = None;
            self.struct_lit_fill(e, target, fresh);
        } else {
            self.pc.fresh_target = None;
            let ty = self.ty(e);
            let t = VExpr::Name(self.temp(&ty));
            let once = self.runs_once();
            self.struct_lit_fill(e, &t, once);
            self.emit(assign(target.clone(), t));
        }
    }

    /// The code being lowered runs at most once per call of the procedure.
    fn runs_once(&self) -> bool {
        self.pc.loop_depth == 0 && self.frame().inl.is_none()
    }

    /// Assigns every field of the struct literal `e` to `target.field` (omitted fields are reset).
    /// `fresh`: `target` still has its zero value.
    pub(crate) fn struct_lit_fill(&mut self, e: &Expr, target: &VExpr, fresh: bool) {
        let Type::Struct(s) = self.ty(e) else { return };
        let def = &self.prog.structs[s];
        let parts: Vec<(usize, &Expr)> = match &e.kind {
            ExprKind::Object(props) => props
                .iter()
                .filter_map(|p| {
                    def.fields
                        .iter()
                        .position(|f| f.0 == p.key.text)
                        .map(|i| (i, &p.value))
                })
                .collect(),
            ExprKind::Array(items) => items.iter().enumerate().take(def.fields.len()).collect(),
            _ => Vec::new(),
        };
        // Source order, so that side effects happen as written.
        for (i, v) in &parts {
            let (fname, fty) = &def.fields[*i];
            self.expr_into(v, &target.clone().member(names::member_ident(fname)), fty);
        }
        for (i, (fname, fty)) in def.fields.iter().enumerate() {
            if !fresh && !parts.iter().any(|p| p.0 == i) {
                self.reset_var(&target.clone().member(names::member_ident(fname)), fty);
            }
        }
    }

    /// `RAS_Len(arr)`. An array of structs cannot be passed as a Variant: it is measured by
    /// a helper generated next to the struct's `Type`.
    pub(crate) fn len_of(&mut self, arr: VExpr, ty: &Type) -> VExpr {
        if let Some(Type::Struct(s)) = ty.elem() {
            self.struct_len_used.insert(*s);
            return call(format!("RAS_Len_{}", self.struct_name(*s)), vec![arr]);
        }
        call("RAS_Len", vec![arr])
    }

    fn array_value(&mut self, e: &Expr) -> VExpr {
        let ty = self.ty(e);
        let t = VExpr::Name(self.temp(&ty));
        if !self.array_into(e, &t, &ty) {
            self.clear_array(&t, &ty);
        }
        t
    }

    /// Builds the array produced by `e` in the variable `dest`. Returns false when `e` is not such an expression.
    fn array_into(&mut self, e: &Expr, dest: &VExpr, ty: &Type) -> bool {
        match &e.kind {
            ExprKind::Array(items) => {
                if items.is_empty() {
                    self.clear_array(dest, ty);
                    return true;
                }
                if ty.dims() == 2 {
                    self.rows_literal_into(items, dest, ty);
                    return true;
                }
                let refs: Vec<&Expr> = items.iter().collect();
                let vals = self.operands(&refs);
                // The elements may read the old contents of `dest`.
                let dest_name = dest.print();
                let aliased = vals.iter().any(|v| mentions(v, &dest_name));
                let real = if aliased {
                    VExpr::Name(self.temp(ty))
                } else {
                    dest.clone()
                };
                self.emit(VStmt::ReDim {
                    preserve: false,
                    target: real.clone(),
                    dims: vec![(long(0), long(items.len() as i64 - 1))],
                });
                let elem_ty = ty.elem().cloned().unwrap_or(Type::Any);
                for (i, (v, item)) in vals.into_iter().zip(items.iter()).enumerate() {
                    let vt = self.ty(item);
                    self.store(&real.clone().index(vec![long(i as i64)]), &elem_ty, v, &vt);
                }
                if aliased {
                    self.emit(assign(dest.clone(), real));
                }
                true
            }
            ExprKind::New {
                ty: ast::TypeRef::Named { path, .. },
                args,
            } if path.len() == 1 && path[0].text == "Array" => {
                let refs: Vec<&Expr> = args.iter().collect();
                let sizes = self.operands(&refs);
                let dims: Vec<(VExpr, VExpr)> = sizes
                    .iter()
                    .map(|s| (long(0), s.clone().plus(-1)))
                    .collect();
                let redim = VStmt::ReDim {
                    preserve: false,
                    target: dest.clone(),
                    dims,
                };
                let consts: Vec<Option<i64>> = sizes.iter().map(|s| s.as_long()).collect();
                if consts.iter().all(|c| matches!(c, Some(n) if *n > 0)) {
                    self.emit(redim);
                } else if consts.iter().any(|c| matches!(c, Some(n) if *n <= 0)) {
                    self.clear_array(dest, ty);
                } else {
                    // `ReDim a(0 To -1)` is an error: a zero-length array is an unallocated one.
                    let mut cond: Option<VExpr> = None;
                    for s in &sizes {
                        if s.as_long().is_none() {
                            let c = bin(">", s.clone(), long(0));
                            cond = Some(match cond {
                                None => c,
                                Some(p) => bin("And", p, c),
                            });
                        }
                    }
                    let (clear, _) = self.capture(|lw| lw.clear_array(dest, ty));
                    self.emit(if_else(cond.unwrap(), vec![redim], clear));
                }
                true
            }
            ExprKind::Index { object, index } if matches!(index.kind, ExprKind::Range { .. }) => {
                self.range_into(object, index, dest, ty);
                true
            }
            ExprKind::Call { callee, args, .. } => {
                let Some(CallTarget::Intrinsic(i)) =
                    self.info().calls.get(&e.id).map(|c| c.target.clone())
                else {
                    return false;
                };
                let ExprKind::Member { object, .. } = &callee.peel().kind else {
                    return false;
                };
                self.array_intrinsic(e, i, object, args, dest, ty)
            }
            _ => false,
        }
    }

    /// A 2-D array literal (`[[1, 2], [3, 4]]`) built into `dest`: as many columns as the longest
    /// row, the short rows left at the zero value. Rows written as literals go straight into their
    /// cells; other rows (`[a, b]` of arrays) are gathered first (`rows_into`).
    fn rows_literal_into(&mut self, items: &[Expr], dest: &VExpr, ty: &Type) {
        let inner = ty.elem().cloned().unwrap_or(Type::Any);
        let dest_name = dest.print();
        let literal_rows: Option<Vec<&Vec<Expr>>> = items
            .iter()
            .map(|r| match &r.peel().kind {
                ExprKind::Array(cells) => Some(cells),
                _ => None,
            })
            .collect();
        match literal_rows {
            Some(rows) => {
                let width = rows.iter().map(|r| r.len()).max().unwrap_or(0);
                let mut cells = Vec::new();
                for r in &rows {
                    let refs: Vec<&Expr> = r.iter().collect();
                    let vals = self.operands(&refs);
                    cells.push(vals.into_iter().zip(r.iter()).collect::<Vec<_>>());
                }
                if width == 0 {
                    self.clear_array(dest, ty);
                    return;
                }
                let aliased = cells.iter().flatten().any(|(v, _)| mentions(v, &dest_name));
                let real = if aliased {
                    VExpr::Name(self.temp(ty))
                } else {
                    dest.clone()
                };
                self.emit(VStmt::ReDim {
                    preserve: false,
                    target: real.clone(),
                    dims: vec![
                        (long(0), long(rows.len() as i64 - 1)),
                        (long(0), long(width as i64 - 1)),
                    ],
                });
                for (i, row) in cells.into_iter().enumerate() {
                    for (j, (v, item)) in row.into_iter().enumerate() {
                        let vt = self.ty(item);
                        self.store(
                            &real.clone().index(vec![long(i as i64), long(j as i64)]),
                            &inner,
                            v,
                            &vt,
                        );
                    }
                }
                if aliased {
                    self.emit(assign(dest.clone(), real));
                }
            }
            None => {
                let parts_ty = Type::array(Type::Any);
                let parts = VExpr::Name(self.temp(&parts_ty));
                self.emit(VStmt::ReDim {
                    preserve: false,
                    target: parts.clone(),
                    dims: vec![(long(0), long(items.len() as i64 - 1))],
                });
                for (i, item) in items.iter().enumerate() {
                    let v = self.expr(item);
                    let vt = self.ty(item);
                    self.store(
                        &parts.clone().index(vec![long(i as i64)]),
                        &Type::Any,
                        v,
                        &vt,
                    );
                }
                self.rows_into(&parts, dest, ty);
            }
        }
    }

    /// Statement-context expression: no value is needed.
    pub(crate) fn expr_stmt(&mut self, e: &Expr) {
        let inner = e.peel();
        match &inner.kind {
            ExprKind::Assign { op, target, value } => {
                self.assign_expr(*op, target, value);
            }
            ExprKind::IncDec { inc, operand, .. } => {
                let (t, ty) = self.lvalue_ex(operand, true);
                let one = self.one_for(&ty);
                self.emit(assign(t.clone(), bin(if *inc { "+" } else { "-" }, t, one)));
            }
            // A property read for its side effects (`this.range(address);`): VBA cannot call
            // a `Property Get` as a statement, so its value goes to a temporary.
            ExprKind::Call { .. } if self.is_property_call(inner) => {
                let ty = self.ty(inner);
                let v = self.expr(inner);
                let t = VExpr::Name(self.temp(&ty));
                self.store(&t, &ty, v, &ty);
            }
            ExprKind::Call { .. } => {
                self.call(inner, false);
            }
            ExprKind::New { .. } => {
                let ty = self.ty(inner);
                let v = self.expr(inner);
                let t = VExpr::Name(self.temp(&ty));
                self.store(&t, &ty, v, &ty);
            }
            _ => {
                // Evaluate for side effects only.
                let _ = self.expr(inner);
            }
        }
    }

    /// A call of a property with arguments: a host member declared `@property`, or a getter.
    fn is_property_call(&self, e: &Expr) -> bool {
        let f = match self.info().calls.get(&e.id).map(|c| &c.target) {
            Some(CallTarget::Host(f) | CallTarget::Method(f) | CallTarget::Fn(f)) => *f,
            _ => return false,
        };
        let def = &self.prog.fns[f];
        def.is_host_property() || def.is_getter()
    }

    // ------------------------------------------------------------------ calls

    /// An optional `any` parameter of the function being lowered, written as an argument: when
    /// it was omitted, it stays omitted for the Excel / VBA member it is passed on to.
    fn is_omittable_param(&mut self, a: &Expr) -> bool {
        let a = match &a.kind {
            ExprKind::NamedArg { value, .. } => &**value,
            _ => a,
        };
        let Some(Res::Local(l)) = self.info().res.get(&a.peel().id).cloned() else {
            return false;
        };
        let Some(f) = self.frame().fn_id else {
            return false;
        };
        self.prog.fns[f].params.iter().any(|p| {
            p.local == l && p.optional && p.default.is_none() && !p.rest && p.ty == Type::Any
        })
    }

    /// `forward_omitted`: the arguments of a host call that are such parameters.
    fn forward_omitted(&mut self, args: &[Expr], argv: &mut [VExpr]) {
        for (a, v) in args.iter().zip(argv.iter_mut()) {
            if matches!(v, VExpr::Name(_)) && self.is_omittable_param(a) {
                *v = call("RAS_Opt", vec![v.clone()]);
            }
        }
    }

    pub(crate) fn finish_call(
        &mut self,
        target: VExpr,
        args: Vec<VExpr>,
        want: bool,
        bare_when_empty: bool,
    ) -> Option<VExpr> {
        if want {
            // (`Array` alone is no expression in VBA: `Array()`.)
            Some(
                if args.is_empty() && bare_when_empty && !target.is_name("Array") {
                    target
                } else {
                    VExpr::Call(Box::new(target), args)
                },
            )
        } else {
            self.emit(VStmt::Call { target, args });
            None
        }
    }

    /// Lowers the arguments of a call to `f` (parameters from `skip` on), filling in defaults.
    fn call_args(&mut self, f: FnId, skip: usize, args: &[Expr], targs: &[Type]) -> Vec<VExpr> {
        let def = &self.prog.fns[f];
        let env: HashMap<String, Type> = def
            .type_params
            .iter()
            .zip(targs.iter())
            .map(|(p, a)| (p.name.clone(), a.clone()))
            .collect();
        let host = matches!(def.kind, FnKind::Host { .. } | FnKind::Declare { .. });
        // (A setter is the target of an assignment: its last parameter is the assigned value.)
        let params = def.index_params();
        let params = &params[skip.min(params.len())..];
        // By-value arguments are lowered together so that evaluation order is preserved.
        let byval: Vec<&Expr> = args
            .iter()
            .enumerate()
            .filter(|(i, a)| {
                !matches!(a.kind, ExprKind::Undefined)
                    && params.get(*i).is_none_or(|p| p.mode == PassMode::ByVal)
            })
            .map(|(_, a)| a)
            .collect();
        let mut vals = self.operands(&byval).into_iter();
        let mut out = Vec::new();
        for (i, p) in params.iter().enumerate() {
            let pty = p.ty.subst(&env);
            if p.rest {
                // `...rest` (spec §3.5): every argument from here on is an element (`ParamArray`).
                let ety = pty.elem().cloned().unwrap_or(Type::Any);
                for a in args.iter().skip(i) {
                    if matches!(a.kind, ExprKind::Undefined) {
                        out.push(VExpr::Missing);
                        continue;
                    }
                    let v = vals.next().unwrap_or(VExpr::Missing);
                    let at = self.ty(a);
                    out.push(if at == Type::Null {
                        self.null_for(&ety)
                    } else {
                        self.to_union_member(v, &at, &ety)
                    });
                }
                return out;
            }
            match args
                .get(i)
                .filter(|a| !matches!(a.kind, ExprKind::Undefined))
            {
                Some(a) if p.mode == PassMode::ByRef => {
                    out.push(super::fields::byref_arg(self.lvalue(a).0))
                }
                Some(a) => {
                    let v = vals.next().unwrap_or(VExpr::Missing);
                    let at = self.ty(a);
                    let v = if at == Type::Null {
                        self.null_for(&pty)
                    } else {
                        self.to_union_member(v, &at, &pty)
                    };
                    // A typed array parameter (`xs() As Long`) takes an array variable or a
                    // function returning that type: a value read from a Variant
                    // (`map.get(k)`, a late-bound member) goes through a temporary first.
                    let v = if !host && self.vtype(&pty).1 && !self.is_typed_array_value(a, &v) {
                        let t = VExpr::Name(self.temp(&pty));
                        self.store(&t, &pty, v, &at);
                        t
                    } else {
                        v
                    };
                    // W-API strings are passed as pointers (spec §11.2).
                    out.push(if pty == Type::WStr {
                        call("StrPtr", vec![v])
                    } else {
                        v
                    });
                }
                None if host => out.push(VExpr::Missing),
                None => {
                    let v = match &p.default {
                        Some(d) => match literal_default(d, &pty) {
                            Some(text) => lit(text),
                            None => {
                                // Lower the default in the callee's own context.
                                self.pc.frames.push(Frame {
                                    module: def.module,
                                    fn_id: Some(f),
                                    env: env.clone(),
                                    locals: HashMap::new(),
                                    this: None,
                                    inl: None,
                                });
                                let v = self.expr(d);
                                self.pc.frames.pop();
                                v
                            }
                        },
                        None => self.null_for(&pty),
                    };
                    out.push(v);
                }
            }
        }
        // Extra arguments (late-bound / arity errors already reported).
        for a in args.iter().skip(params.len()) {
            let v = self.expr(a);
            out.push(v);
        }
        out
    }

    /// Whether the lowered argument `v` (of expression `a`) is already a VBA typed array: a
    /// variable, or a call of a RAS function (whose result is declared with the array type).
    /// In a closure, the parameters and the captured variables are Variants.
    fn is_typed_array_value(&self, a: &Expr, v: &VExpr) -> bool {
        let a = a.peel();
        match self.info().res.get(&a.id) {
            Some(Res::Local(l)) if self.pc.variant_arrays.contains(l) => return false,
            Some(Res::Global(g))
                if self.pc.in_closure
                    && self.pc.demoted.get(g).is_some_and(|n| n.starts_with("Me.")) =>
            {
                return false
            }
            _ => {}
        }
        if matches!(v, VExpr::Name(_)) {
            return true;
        }
        if let Some(Res::Local(_) | Res::Global(_) | Res::Field(..)) = self.info().res.get(&a.id) {
            return true;
        }
        matches!(
            self.info().calls.get(&a.id).map(|c| &c.target),
            Some(CallTarget::Fn(_) | CallTarget::Method(_) | CallTarget::Ext(_))
        )
    }

    fn should_inline(&mut self, f: FnId, span: ast::Span) -> bool {
        let prog = self.prog;
        let def = &prog.fns[f];
        let Some(body) = def.decl.as_ref().and_then(|d| d.body.as_ref()) else {
            return false;
        };
        if self.opt == 0 || def.inline == InlineMode::NoInline || !matches!(def.kind, FnKind::Free)
        {
            return false;
        }
        // A `...rest` parameter is filled by the call itself (`ParamArray`, spec §3.5).
        if self.pc.inline_stack.contains(&f) || def.params.last().is_some_and(|p| p.rest) {
            return false;
        }
        let explicit = def.inline == InlineMode::Inline;
        let in_loop = self.pc.loop_depth > 0;
        if !explicit && !(in_loop && self.opt >= 1) && !(self.opt >= 2 && def.cost <= 10) {
            return false;
        }
        let refuse = |lw: &mut Self, why: &str| {
            if explicit || in_loop {
                lw.note(
                    span,
                    false,
                    "inline",
                    ras_i18n::trf!(
                        "`{}` はインライン展開されません: {why}",
                        "`{}` is not inlined: {why}",
                        def.name
                    ),
                );
            }
            false
        };
        if !def.inline_blockers.is_empty() || needs_handler(&body.stmts) {
            return refuse(
                self,
                ras_i18n::tr!("`try` / `using` を含むため、展開するとエラー状態が呼び出し元に漏れます", "it contains `try` / `using`, so inlining it would leak the error state into the caller"),
            );
        }
        // Private members of another module are not visible from the expansion site (spec §8.2).
        let cross = def.module != self.pc.emit_module || self.pc.in_class || self.pc.in_closure;
        // `this` of a function of a form (a sheet) is the module: not inside a closure class.
        if self.pc.in_closure && prog.modules[def.module].form.is_some() {
            return refuse(
                self,
                ras_i18n::tr!(
                    "フォーム・シートのファイルの関数は、アロー関数の中には展開しません",
                    "functions of form and sheet files are not inlined into arrow functions"
                ),
            );
        }
        if cross {
            let private_fn = def.calls.iter().any(|&g| {
                prog.fns[g].module == def.module
                    && !prog.fns[g].exported
                    && matches!(prog.fns[g].kind, FnKind::Free | FnKind::Declare { .. })
            });
            let private_var = def
                .var_refs
                .iter()
                .any(|&v| !prog.vars[v].exported && !prog.vars[v].declared);
            if private_fn || private_var {
                return refuse(
                    self,
                    ras_i18n::tr!(
                        "別モジュールの非公開の関数・変数を参照しています",
                        "it refers to private functions or variables of another module"
                    ),
                );
            }
        }
        // The expansions made so far stay below the size `ras check` warns of (spec §13.8).
        let inlined: usize = self.pc.inline_sizes.iter().map(|x| x.1).sum();
        if self.pc.stmt_count > 3000 || inlined > INLINE_BUDGET {
            return refuse(
                self,
                ras_i18n::tr!("呼び出し元プロシージャが大きくなりすぎるため打ち切りました（VBA の 64KB 制限）", "stopped because the calling procedure would get too large (VBA's 64KB limit)"),
            );
        }
        if explicit {
            return true;
        }
        let threshold = if in_loop {
            self.cfg.inline_threshold()
        } else {
            10
        };
        if def.cost > threshold {
            return refuse(
                self,
                &ras_i18n::trf!(
                    "本体のコスト {} が閾値 {threshold} を超えています",
                    "the body's cost {} exceeds the threshold {threshold}",
                    def.cost
                ),
            );
        }
        true
    }

    /// Arguments that may be substituted textually into an inlined body (spec §8.3).
    fn is_simple_arg(&self, a: &Expr) -> bool {
        let info = self.info();
        match &a.peel().kind {
            ExprKind::Int { .. }
            | ExprKind::Float { .. }
            | ExprKind::Str(_)
            | ExprKind::Bool(_) => true,
            ExprKind::Unary {
                op: UnaryOp::Neg,
                operand,
            } => matches!(
                operand.peel().kind,
                ExprKind::Int { .. } | ExprKind::Float { .. }
            ),
            ExprKind::Name(_) | ExprKind::This => match info.res.get(&a.peel().id) {
                Some(Res::Local(_)) | Some(Res::EnumMember(..)) => true,
                Some(Res::Global(v)) => self.prog.vars[*v].is_const,
                _ => false,
            },
            ExprKind::Index { object, index } => {
                self.ty(object).dims() == 1
                    && matches!(info.res.get(&object.peel().id), Some(Res::Local(_)))
                    && matches!(&index.peel().kind, ExprKind::Int { .. } | ExprKind::Name(_))
                    && (matches!(index.peel().kind, ExprKind::Int { .. })
                        || matches!(info.res.get(&index.peel().id), Some(Res::Local(_))))
            }
            _ => false,
        }
    }

    /// Expands a call to `f` in place (spec §8).
    fn inline_call(
        &mut self,
        e: &Expr,
        f: FnId,
        targs: &[Type],
        recv: Option<&Expr>,
        args: &[Expr],
        want: bool,
    ) -> Option<VExpr> {
        let prog = self.prog;
        let def = &prog.fns[f];
        let decl = def.decl.clone().unwrap();
        let body = decl.body.as_ref().unwrap();
        self.pc.inl_n += 1;
        let n = self.pc.inl_n;
        let md = &prog.modules[def.module];
        let mark = self.out_len();
        self.emit(VStmt::Comment(format!(
            "@inline {} ({}:{})",
            def.name,
            md.rel_path,
            md.line_of(u32::from(def.name_span.start()))
        )));
        let env: HashMap<String, Type> = def
            .type_params
            .iter()
            .zip(targs.iter())
            .map(|(p, a)| (p.name.clone(), a.clone()))
            .collect();
        let all: Vec<&Expr> = recv.into_iter().chain(args.iter()).collect();
        let mut locals: HashMap<LocalId, Binding> = HashMap::new();
        for (i, p) in def.params.iter().enumerate() {
            let pty = p.ty.subst(&env);
            let reassigned = def.locals[p.local].reassigned;
            let arg = all
                .get(i)
                .copied()
                .filter(|a| !matches!(a.kind, ExprKind::Undefined));
            let binding = match arg {
                Some(a) if p.mode == PassMode::ByRef => Binding::Expr(self.lvalue(a).0),
                Some(a) => {
                    let at = self.ty(a);
                    if (self.is_simple_arg(a) && !reassigned)
                        || (pty.is_array() && matches!(a.peel().kind, ExprKind::Name(_)))
                    {
                        Binding::Expr(self.expr(a))
                    } else {
                        let t = self
                            .declare(&format!("ras_inl{n}_{}", names::valid_ident(&p.name)), &pty);
                        if at == Type::Null {
                            self.store(&VExpr::Name(t.clone()), &pty, lit("Nothing"), &Type::Null);
                        } else {
                            self.expr_into(a, &VExpr::Name(t.clone()), &pty);
                        }
                        Binding::Var(t)
                    }
                }
                None => {
                    let v = match &p.default {
                        Some(d) => match literal_default(d, &pty) {
                            Some(text) => lit(text),
                            None => {
                                self.pc.frames.push(Frame {
                                    module: def.module,
                                    fn_id: Some(f),
                                    env: env.clone(),
                                    locals: HashMap::new(),
                                    this: None,
                                    inl: None,
                                });
                                let v = self.expr(d);
                                self.pc.frames.pop();
                                v
                            }
                        },
                        None => self.null_for(&pty),
                    };
                    if reassigned || !simple(&v) {
                        let t = self
                            .declare(&format!("ras_inl{n}_{}", names::valid_ident(&p.name)), &pty);
                        self.store(&VExpr::Name(t.clone()), &pty, v, &pty);
                        Binding::Var(t)
                    } else {
                        Binding::Expr(v)
                    }
                }
            };
            locals.insert(p.local, binding);
        }
        let ret_ty = def.ret_ty().subst(&env);
        let ret_var =
            (ret_ty != Type::Void).then(|| self.declare(&format!("ras_inl{n}_ret"), &ret_ty));
        let end_label = self.unique(&format!("RAS_InlEnd_{n}"));
        let tries_base = self.pc.tries.len();
        self.pc.frames.push(Frame {
            module: def.module,
            fn_id: Some(f),
            env,
            locals,
            this: None,
            inl: Some(n),
        });
        self.pc.rets.push(RetMode::Inline {
            var: ret_var.clone(),
            ty: ret_ty.clone(),
            label: end_label.clone(),
            used: false,
            tries_base,
        });
        self.pc.inline_stack.push(f);
        self.stmts(&body.stmts, true);
        self.pc.inline_stack.pop();
        self.pc.frames.pop();
        if let Some(RetMode::Inline { used: true, .. }) = self.pc.rets.pop() {
            self.emit(VStmt::Label(end_label));
        }
        self.note(
            e.span,
            true,
            "inline",
            ras_i18n::trf!("`{}` をインライン展開しました", "Inlined `{}`", def.name),
        );
        // What the expansion added to the procedure, for its size check (spec §13.8). (The
        // function of the procedure is at the bottom of the stack.)
        if self.pc.inline_stack.len() <= 1 {
            let size = self
                .pc
                .blocks
                .last()
                .and_then(|b| b.get(mark..))
                .map_or(0, |added| code_size(&print_stmts(added)));
            self.pc.inline_sizes.push((def.name.clone(), size));
        }
        if want {
            Some(ret_var.map(VExpr::Name).unwrap_or_else(|| lit("Empty")))
        } else {
            None
        }
    }

    pub(crate) fn call(&mut self, e: &Expr, want: bool) -> Option<VExpr> {
        let ExprKind::Call { callee, args, .. } = &e.kind else {
            return None;
        };
        if let Some(r) = self.test_api_call(e, want) {
            return r;
        }
        let info = self.info();
        let args = info.call_args(e.id, args);
        let Some(ci) = info.calls.get(&e.id) else {
            return Some(lit("Empty"));
        };
        let targs: Vec<Type> = ci.type_args.iter().map(|t| self.subst(t)).collect();
        let c = callee.peel();
        let recv = match &c.kind {
            ExprKind::Member { object, .. } => Some(&**object),
            _ => None,
        };
        match ci.target.clone() {
            CallTarget::Intrinsic(i) => self.intrinsic(e, i, recv, args, want),
            CallTarget::Fn(f) => {
                if self.should_inline(f, e.span) {
                    return self.inline_call(e, f, &targs, None, args, want);
                }
                let def = &self.prog.fns[f];
                let target = match def.kind {
                    FnKind::Method { .. } | FnKind::Getter { .. } | FnKind::Setter { .. } => {
                        self.static_callee(f)
                    }
                    _ => self.fn_callee(f, &targs),
                };
                let argv = self.call_args(f, 0, args, &targs);
                self.finish_call(target, argv, want, false)
            }
            CallTarget::Ext(f) => {
                let Some(r) = recv else {
                    return Some(lit("Empty"));
                };
                if self.should_inline(f, e.span) {
                    return self.inline_call(e, f, &targs, Some(r), args, want);
                }
                let def = &self.prog.fns[f];
                // The receiver is evaluated first, exactly once (spec §3.2.2).
                let byref = def
                    .params
                    .first()
                    .is_some_and(|p| p.mode == PassMode::ByRef);
                let rv = if byref {
                    super::fields::byref_arg(self.lvalue(r).0)
                } else {
                    let rt = self.ty(r);
                    let v = self.expr(r);
                    let has_effects = args.iter().any(|a| !self.is_simple_arg(a));
                    if has_effects && !rt.is_array() {
                        self.spill(v, &rt)
                    } else {
                        v
                    }
                };
                let target = self.fn_callee(f, &targs);
                let mut argv = vec![rv];
                argv.extend(self.call_args(f, 1, args, &targs));
                self.finish_call(target, argv, want, false)
            }
            CallTarget::Method(f) => {
                let Some(r) = recv else {
                    return Some(lit("Empty"));
                };
                let o = self.expr(r);
                let name = self.fn_name(f, &[]);
                let target = if o.is_lit("Me") {
                    VExpr::Name(name)
                } else {
                    // A private method reached from outside the class's VBA module (an arrow
                    // function's class calling `this.helper()`) must be public there.
                    if self.prog.fns[f].vis != ast::Visibility::Public {
                        self.force_public.insert(f);
                    }
                    o.member(name)
                };
                let argv = self.call_args(f, 0, args, &[]);
                self.finish_call(target, argv, want, false)
            }
            CallTarget::Host(f) => {
                let def = &self.prog.fns[f];
                // An array in a host result (`getOpenFilename(..., true)`) is 1-based: RAS arrays are 0-based.
                let rebase =
                    matches!(def.ret_ty(), Type::Union(ms) if ms.iter().any(|m| m.is_array()));
                let mut fname = def.vba_name().to_string();
                let outer_qualifier = self.pc.qualifier.clone();
                let target = match (recv, &def.kind) {
                    (Some(r), FnKind::Host { class: Some(_) }) => {
                        let rt = self.ty(r);
                        let mut o = self.expr(r);
                        // `ws.Range(Cells(1, 1), Cells(2, 2))`: inner references follow the receiver (spec §13.4).
                        let info = self.info();
                        let qualifies = fname == "Range"
                            && args.iter().any(|a| {
                                crate::astutil::any_expr_in(a, &mut |x| {
                                    info.auto_qualified.contains(&x.id)
                                })
                            });
                        if qualifies {
                            o = self.spill_object(o, &rt);
                            self.pc.qualifier = Some(o.clone());
                        }
                        o.member(fname)
                    }
                    // A procedure a sheet's (a form's) file keeps as VBA (`declare function`
                    // with a `vba` block, spec §14.7.4), called on the sheet.
                    (Some(r), _)
                        if self.prog.modules[def.module].form.is_some()
                            && matches!(self.ty(r), Type::Class(..)) =>
                    {
                        let o = self.expr(r);
                        if o.is_lit("Me") {
                            VExpr::Name(fname)
                        } else {
                            o.member(fname)
                        }
                    }
                    _ => {
                        if def.ret_ty() == Type::Str && DOLLAR_FUNCS.contains(&fname.as_str()) {
                            fname.push('$');
                        }
                        match (
                            &self.pc.qualifier,
                            self.info().auto_qualified.contains(&c.id),
                        ) {
                            (Some(q), true) => q.clone().member(fname),
                            _ => VExpr::Name(fname),
                        }
                    }
                };
                let mut argv = self.call_args(f, 0, args, &[]);
                self.forward_omitted(args, &mut argv);
                self.pc.qualifier = outer_qualifier;
                let r = self.finish_call(target, argv, want, true);
                if rebase {
                    r.map(|v| call("RAS_Rebase1", vec![v]))
                } else {
                    r
                }
            }
            CallTarget::DefaultMember(_) => {
                let o = self.expr(callee);
                let refs: Vec<&Expr> = args.iter().collect();
                let argv = self.operands(&refs);
                self.finish_call(o, argv, want, false)
            }
            CallTarget::Closure => {
                let o = self.expr(callee);
                let refs: Vec<&Expr> = args.iter().collect();
                let argv = self.operands(&refs);
                self.finish_call(o.member("Apply"), argv, want, false)
            }
            CallTarget::Dynamic | CallTarget::Ctor(_) => {
                let target = match &c.kind {
                    ExprKind::Member { object, name, .. } => {
                        let o = self.expr(object);
                        o.member(
                            self.late_member_name(object, &name.text)
                                .unwrap_or_else(|| name.text.clone()),
                        )
                    }
                    _ => self.expr(callee),
                };
                let refs: Vec<&Expr> = args
                    .iter()
                    .filter(|a| !matches!(a.kind, ExprKind::Undefined))
                    .collect();
                let mut vals = self.operands(&refs).into_iter();
                let argv: Vec<VExpr> = args
                    .iter()
                    .map(|a| {
                        if matches!(a.kind, ExprKind::Undefined) {
                            VExpr::Missing
                        } else {
                            let v = vals.next().unwrap_or(VExpr::Missing);
                            let v = if self.is_omittable_param(a) {
                                call("RAS_Opt", vec![v])
                            } else {
                                v
                            };
                            // A named argument of a late-bound call: VBA finds the parameter.
                            match &a.kind {
                                ExprKind::NamedArg { name, .. } => {
                                    VExpr::Named(name.text.clone(), Box::new(v))
                                }
                                _ => v,
                            }
                        }
                    })
                    .collect();
                self.finish_call(target, argv, want, true)
            }
        }
    }

    fn new_expr(&mut self, e: &Expr, ty: &ast::TypeRef, args: &[Expr]) -> VExpr {
        if let ast::TypeRef::Named { path, .. } = ty {
            if path.len() == 1 {
                match path[0].text.as_str() {
                    "Error" => {
                        let refs: Vec<&Expr> = args.iter().collect();
                        let argv = self.operands(&refs);
                        return call("RAS_MakeError", argv);
                    }
                    "Map" if matches!(self.ty(e), Type::Map(..)) => {
                        return call("CreateObject", vec![lit("\"Scripting.Dictionary\"")])
                    }
                    "Array" => return self.array_value(e),
                    _ => {}
                }
            }
        }
        match self.info().calls.get(&e.id).map(|c| c.target.clone()) {
            Some(CallTarget::Ctor(c)) => {
                let def = &self.prog.classes[c];
                let targs: Vec<Type> = match self.ty(e) {
                    Type::Class(_, a) => a,
                    _ => Vec::new(),
                };
                let cname = self.class_name(c, &targs);
                if def.kind == ClassKind::Host && self.prog.form_module_of(c).is_none() {
                    // Without a reference to its library: by its ProgID (spec §15.3).
                    if let Some(id) = self.prog.class_prog_id(c) {
                        return call("CreateObject", vec![lit(format!("\"{id}\""))]);
                    }
                    return lit(format!("New {cname}"));
                }
                // A user form (spec §14.11.9): a factory that makes it and runs its `constructor`.
                if def.kind == ClassKind::Host {
                    if let Some(m) = self.prog.form_module_of(c) {
                        // (`New frmInput.RAS_ShowModal()` would not be VBA: always a call.)
                        let ctor = self.prog.modules[m].form.as_ref().and_then(|f| f.ctor);
                        let factory = self.form_factory(m, ctor);
                        let argv = match ctor {
                            Some(ctor) => self.call_args(ctor, 0, args, &[]),
                            None => Vec::new(),
                        };
                        return VExpr::Call(Box::new(factory), argv);
                    }
                }
                let factory = VExpr::Name(self.prog.modules[def.module].vba_name.clone())
                    .member(format!("New_{cname}"));
                let argv = match def.ctor {
                    Some(ctor) => self.call_args(ctor, 0, args, &[]),
                    None => Vec::new(),
                };
                VExpr::Call(Box::new(factory), argv)
            }
            _ => lit("Nothing"),
        }
    }

    // ------------------------------------------------------------------ intrinsics

    fn arg_or(&mut self, args: &[Expr], i: usize, default: VExpr) -> VExpr {
        match args.get(i) {
            Some(a) => self.expr(a),
            None => default,
        }
    }

    pub(crate) fn intrinsic(
        &mut self,
        e: &Expr,
        intr: Intr,
        recv: Option<&Expr>,
        args: &[Expr],
        want: bool,
    ) -> Option<VExpr> {
        use Intr::*;
        let recv_ty = recv.map(|r| self.ty(r)).unwrap_or(Type::Error);
        // Array-producing and callback-taking members are expanded as loops.
        if matches!(
            intr,
            ArrMap
                | ArrFilter
                | ArrForEach
                | ArrReduce
                | ArrSome
                | ArrEvery
                | ArrFind
                | ArrFindIndex
                | ArrSlice
                | ArrStep
                | ArrToReversed
                | ArrTranspose
                | ArrConcat
                | MapKeys
                | MapValues
                | CollToArray
        ) {
            let r = recv?;
            let ty = self.ty(e);
            // (`find` / `reduce` give an array when the elements are arrays: a row of a 2-D array.)
            let scalar = matches!(
                intr,
                ArrForEach | ArrReduce | ArrSome | ArrEvery | ArrFind | ArrFindIndex
            );
            if ty.is_array() && !scalar {
                let t = VExpr::Name(self.temp(&ty));
                self.array_intrinsic(e, intr, r, args, &t, &ty);
                return Some(t);
            }
            return self.scalar_fusion(e, intr, r, args, want);
        }
        let stmt = |lw: &mut Self, name: &str, argv: Vec<VExpr>| -> Option<VExpr> {
            lw.emit(call_stmt(name, argv));
            None
        };
        if intr == EventOn {
            return self.event_on(e, recv?, args, want);
        }
        if intr.is_file_io() {
            return self.file_io(intr, args, want);
        }
        if matches!(intr, Redim | RedimPreserve | Erase) {
            return self.redim(intr, args);
        }
        let v = match intr {
            EventOn | Redim | RedimPreserve | Erase => unreachable!(),
            FileOpen | FileClose | FileReset | FilePrint | FilePrintLine | FileWrite
            | FileWriteLine | FileInput | FileLineInput | FileInputString | FileGet | FilePut
            | FileSeek | FileLock | FileUnlock | FileWidth | FileRename => unreachable!(),
            ArrLength => {
                let a = self.expr(recv?);
                match self.pc.push_caps.get(&a.print()) {
                    Some((len, _)) => name(len.clone()),
                    None => self.len_of(a, &recv_ty),
                }
            }
            ArrRows => {
                let a = self.expr(recv?);
                match self.pc.push_caps.get(&a.print()) {
                    Some((len, _)) => name(len.clone()),
                    None => call("RAS_Len", vec![a]),
                }
            }
            ArrCols => call("RAS_Len2", vec![self.expr(recv?)]),
            StrLength => call("Len", vec![self.expr(recv?)]),
            MapSize => self.expr(recv?).member("Count"),
            ArrPush => {
                let r = recv?;
                let (arr, _) = self.lvalue(r);
                if recv_ty.dims() == 2 {
                    let v = self.expr(&args[0]);
                    let caps = self.pc.push_caps.get(&arr.print()).cloned();
                    self.push_row(&arr, &recv_ty, v, caps);
                    return None;
                }
                let elem_ty = recv_ty.elem().cloned().unwrap_or(Type::Any);
                let vt = self.ty(&args[0]);
                let is_struct_lit = matches!(vt, Type::Struct(_))
                    && matches!(
                        args[0].peel().kind,
                        ExprKind::Object(_) | ExprKind::Array(_)
                    );
                if let (true, Some((len, cap))) =
                    (is_struct_lit, self.pc.push_caps.get(&arr.print()).cloned())
                {
                    // The literal is built in place: no temporary and no copy of the struct.
                    self.emit(if_then(
                        bin(">=", name(len.clone()), name(cap.clone())),
                        vec![
                            assign(
                                name(cap.clone()),
                                bin("+", bin("*", name(cap.clone()), long(2)), long(8)),
                            ),
                            VStmt::ReDim {
                                preserve: true,
                                target: arr.clone(),
                                dims: vec![(long(0), name(cap).plus(-1))],
                            },
                        ],
                    ));
                    self.struct_lit_into(args[0].peel(), &arr.index(vec![name(len.clone())]));
                    self.emit(assign(name(len.clone()), name(len).plus(1)));
                    return None;
                }
                let v = self.expr(&args[0]);
                if let Some((len, cap)) = self.pc.push_caps.get(&arr.print()).cloned() {
                    // Capacity doubling instead of `ReDim Preserve` per element (spec §13.3).
                    self.emit(if_then(
                        bin(">=", name(len.clone()), name(cap.clone())),
                        vec![
                            assign(
                                name(cap.clone()),
                                bin("+", bin("*", name(cap.clone()), long(2)), long(8)),
                            ),
                            VStmt::ReDim {
                                preserve: true,
                                target: arr.clone(),
                                dims: vec![(long(0), name(cap).plus(-1))],
                            },
                        ],
                    ));
                    self.store(&arr.index(vec![name(len.clone())]), &elem_ty, v, &vt);
                    self.emit(assign(name(len.clone()), name(len).plus(1)));
                } else {
                    let v = self.spill(v, &vt);
                    let n = VExpr::Name(self.temp(&Type::Int));
                    let len = self.len_of(arr.clone(), &recv_ty);
                    self.emit(assign(n.clone(), len));
                    self.emit(VStmt::ReDim {
                        preserve: true,
                        target: arr.clone(),
                        dims: vec![(long(0), n.clone())],
                    });
                    self.store(&arr.index(vec![n]), &elem_ty, v, &vt);
                    if self.pc.loop_depth > 0 {
                        self.note(e.span, false, "push", ras_i18n::tr!("このループ内の `push` は 1 要素ごとに `ReDim Preserve` します（配列がループ内で他の用途にも使われているため、容量倍増方式にできません）", "this `push` in a loop does a `ReDim Preserve` per element (the array is used for other things in the loop, so its capacity cannot be doubled)"));
                    }
                }
                return None;
            }
            ArrPop => {
                let (arr, _) = self.lvalue(recv?);
                let elem_ty = recv_ty.elem().cloned().unwrap_or(Type::Any);
                let n = VExpr::Name(self.temp(&Type::Int));
                let out = VExpr::Name(self.temp(&elem_ty));
                let len = self.len_of(arr.clone(), &recv_ty);
                self.emit(assign(n.clone(), len.plus(-1)));
                self.reset_var(&out, &elem_ty);
                let (mut body, _) = self.capture(|lw| {
                    lw.store(&out, &elem_ty, arr.clone().index(vec![n.clone()]), &elem_ty)
                });
                let (clear, _) = self.capture(|lw| lw.clear_array(&arr, &recv_ty));
                body.push(if_else(
                    bin("=", n.clone(), long(0)),
                    clear,
                    vec![VStmt::ReDim {
                        preserve: true,
                        target: arr.clone(),
                        dims: vec![(long(0), n.clone().plus(-1))],
                    }],
                ));
                self.emit(if_then(bin(">=", n, long(0)), body));
                return want.then_some(out);
            }
            ArrIndexOf | ArrIncludes => {
                let mut all = vec![recv?];
                all.extend(args.iter());
                let mut ops = self.operands(&all);
                if intr == ArrIncludes {
                    bin(">=", call("RAS_IndexOf", ops), long(0))
                } else {
                    if ops.len() == 2 {
                        ops.push(long(0));
                    }
                    call("RAS_IndexOf", ops)
                }
            }
            ArrJoin => {
                let a = self.expr(recv?);
                let sep = self.arg_or(args, 0, lit("\",\""));
                call("RAS_Join", vec![a, sep])
            }
            ArrSort => {
                let (arr, _) = self.lvalue(recv?);
                return match args.first() {
                    Some(cmp) => {
                        let c = self.expr(cmp);
                        stmt(self, "RAS_SortBy", vec![arr, c])
                    }
                    None => stmt(self, "RAS_Sort", vec![arr]),
                };
            }
            ArrReverse => {
                let (arr, _) = self.lvalue(recv?);
                return stmt(self, "RAS_Reverse", vec![arr]);
            }
            ArrClear => {
                let (arr, _) = self.lvalue(recv?);
                self.clear_array(&arr, &recv_ty);
                return None;
            }
            StrTrim | StrTrimStart | StrTrimEnd if !args.is_empty() => {
                let mut ops = self.operands(&[recv?, &args[0]]);
                ops.push(long(match intr {
                    StrTrimStart => 1,
                    StrTrimEnd => 2,
                    _ => 3,
                }));
                call("RAS_TrimChars", ops)
            }
            StrTrim => call("Trim$", vec![self.expr(recv?)]),
            StrTrimStart => call("LTrim$", vec![self.expr(recv?)]),
            StrTrimEnd => call("RTrim$", vec![self.expr(recv?)]),
            StrUpper => call("UCase$", vec![self.expr(recv?)]),
            StrLower => call("LCase$", vec![self.expr(recv?)]),
            StrToString => self.expr(recv?),
            StrSubstring => {
                // 0-based [start, end) → Mid$(s, start + 1, end - start) (spec §13.3)
                let mut all = vec![recv?];
                all.extend(args.iter());
                let ops = self.operands(&all);
                let start = self.spill(ops[1].clone(), &Type::Int);
                match ops.get(2) {
                    Some(end) => {
                        let len = match start.as_long() {
                            Some(k) => end.clone().plus(-k),
                            None => bin("-", end.clone(), start.clone()),
                        };
                        call("Mid$", vec![ops[0].clone(), start.plus(1), len])
                    }
                    None => call("Mid$", vec![ops[0].clone(), start.plus(1)]),
                }
            }
            StrSubstr => {
                let mut all = vec![recv?];
                all.extend(args.iter());
                let ops = self.operands(&all);
                let mut a = vec![ops[0].clone(), ops[1].clone().plus(1)];
                a.extend(ops.get(2).cloned());
                call("Mid$", a)
            }
            StrSlice => {
                let mut all = vec![recv?];
                all.extend(args.iter());
                call("RAS_StrSlice", self.operands(&all))
            }
            StrIndexOf => {
                let mut all = vec![recv?];
                all.extend(args.iter());
                let ops = self.operands(&all);
                let from = ops.get(2).cloned().map(|f| f.plus(1)).unwrap_or(long(1));
                call(
                    "InStr",
                    vec![
                        from,
                        ops[0].clone(),
                        ops[1].clone(),
                        name("vbBinaryCompare"),
                    ],
                )
                .plus(-1)
            }
            // With where to start: the match starts there or before it, which `InStrRev`
            // (it takes where the match ends, and no position past the end) does not say.
            StrLastIndexOf if args.len() > 1 => {
                let mut all = vec![recv?];
                all.extend(args.iter());
                call("RAS_StrLastIndexOf", self.operands(&all))
            }
            StrLastIndexOf => {
                let ops = self.operands(&[recv?, &args[0]]);
                call(
                    "InStrRev",
                    vec![
                        ops[0].clone(),
                        ops[1].clone(),
                        lit("-1"),
                        name("vbBinaryCompare"),
                    ],
                )
                .plus(-1)
            }
            StrIncludes => {
                let ops = self.operands(&[recv?, &args[0]]);
                bin(
                    ">",
                    call(
                        "InStr",
                        vec![
                            long(1),
                            ops[0].clone(),
                            ops[1].clone(),
                            name("vbBinaryCompare"),
                        ],
                    ),
                    long(0),
                )
            }
            StrStartsWith | StrEndsWith => {
                let ops = self.operands(&[recv?, &args[0]]);
                let p = self.spill(ops[1].clone(), &Type::Str);
                let f = if intr == StrStartsWith {
                    "Left$"
                } else {
                    "Right$"
                };
                bin(
                    "=",
                    call(f, vec![ops[0].clone(), call("Len", vec![p.clone()])]),
                    p,
                )
            }
            StrPadStart | StrPadEnd => {
                let mut all = vec![recv?];
                all.extend(args.iter());
                let mut ops = self.operands(&all);
                if ops.len() == 2 {
                    ops.push(lit("\" \""));
                }
                call(
                    if intr == StrPadStart {
                        "RAS_PadStart"
                    } else {
                        "RAS_PadEnd"
                    },
                    ops,
                )
            }
            StrRepeat => call("RAS_Repeat", self.operands(&[recv?, &args[0]])),
            StrReplace | StrReplaceAll => {
                let mut ops = self.operands(&[recv?, &args[0], &args[1]]);
                ops.extend([
                    long(1),
                    if intr == StrReplace {
                        long(1)
                    } else {
                        lit("-1")
                    },
                    name("vbBinaryCompare"),
                ]);
                call("Replace", ops)
            }
            StrSplit if self.prog.is_regexp(&self.ty(&args[0])) => {
                let ops = self.operands(&[recv?, &args[0]]);
                call("RAS_SplitRegExp", ops)
            }
            StrSplit => {
                let mut ops = self.operands(&[recv?, &args[0]]);
                ops.extend([lit("-1"), name("vbBinaryCompare")]);
                call("Split", ops)
            }
            StrCharAt => {
                let ops = self.operands(&[recv?, &args[0]]);
                call(
                    "Mid$",
                    vec![ops[0].clone(), ops[1].clone().plus(1), long(1)],
                )
            }
            StrCharCodeAt => {
                let ops = self.operands(&[recv?, &args[0]]);
                // AscW returns a signed Integer.
                bin(
                    "And",
                    call(
                        "AscW",
                        vec![call(
                            "Mid$",
                            vec![ops[0].clone(), ops[1].clone().plus(1), long(1)],
                        )],
                    ),
                    lit("&HFFFF&"),
                )
            }
            NumToString | BoolToString | DateToString => {
                let v = self.expr(recv?);
                self.to_string(v, &recv_ty)
            }
            NumToFixed => {
                let v = self.expr(recv?);
                let d = self.arg_or(args, 0, long(0));
                call("RAS_ToFixed", vec![v, d])
            }
            MapGet => {
                let ops = self.operands(&[recv?, &args[0]]);
                let vty = match &recv_ty {
                    Type::Map(_, v) => (**v).clone(),
                    _ => Type::Any,
                };
                self.map_get(ops[0].clone(), ops[1].clone(), &vty)
            }
            MapSet => {
                let ops = self.operands(&[recv?, &args[0], &args[1]]);
                let vty = match &recv_ty {
                    Type::Map(_, v) => (**v).clone(),
                    _ => Type::Any,
                };
                let at = self.ty(&args[1]);
                // `d(key)` is the Dictionary's Item property: passed by reference, the value would
                // go into a copy (and the key would be added with Empty).
                let element = ops[0].clone().index(vec![ops[1].clone()]);
                self.pc.dynamic_elements.insert(element.print());
                self.store(&element, &vty, ops[2].clone(), &at);
                return None;
            }
            MapHas => {
                let ops = self.operands(&[recv?, &args[0]]);
                ops[0].clone().member("Exists").index(vec![ops[1].clone()])
            }
            MapDelete => {
                let ops = self.operands(&[recv?, &args[0]]);
                let kt = self.ty(&args[0]);
                let k = self.spill(ops[1].clone(), &kt);
                self.emit(if_then(
                    ops[0].clone().member("Exists").index(vec![k.clone()]),
                    vec![VStmt::Call {
                        target: ops[0].clone().member("Remove"),
                        args: vec![k],
                    }],
                ));
                return None;
            }
            MapClear => {
                let d = self.expr(recv?);
                self.emit(VStmt::Call {
                    target: d.member("RemoveAll"),
                    args: vec![],
                });
                return None;
            }
            MathAbs => call("Abs", vec![self.expr(&args[0])]),
            MathFloor => call("Int", vec![self.expr(&args[0])]),
            MathCeil => {
                let v = self.expr(&args[0]);
                VExpr::Neg(Box::new(call("Int", vec![VExpr::Neg(Box::new(v))])))
            }
            MathTrunc => call("Fix", vec![self.expr(&args[0])]),
            // VBA's Round is banker's rounding; Math.round rounds half away from zero (spec §13.2).
            MathRound => {
                let refs: Vec<&Expr> = args.iter().collect();
                call("RAS_Round", self.operands(&refs))
            }
            MathBankersRound => {
                let refs: Vec<&Expr> = args.iter().collect();
                call("Round", self.operands(&refs))
            }
            MathSqrt => call("Sqr", vec![self.expr(&args[0])]),
            MathPow => {
                let ops = self.operands(&[&args[0], &args[1]]);
                bin("^", ops[0].clone(), ops[1].clone())
            }
            MathSin => call("Sin", vec![self.expr(&args[0])]),
            MathCos => call("Cos", vec![self.expr(&args[0])]),
            MathTan => call("Tan", vec![self.expr(&args[0])]),
            MathAtan => call("Atn", vec![self.expr(&args[0])]),
            MathLog => call("Log", vec![self.expr(&args[0])]),
            MathExp => call("Exp", vec![self.expr(&args[0])]),
            MathRandom => call("Rnd", vec![]),
            MathSign => call("Sgn", vec![self.expr(&args[0])]),
            MathPi => lit("3.14159265358979#"),
            MathMin | MathMax => {
                let ty = self.ty(e);
                let t = VExpr::Name(self.temp(&ty));
                let first = self.expr(&args[0]);
                self.emit(assign(t.clone(), first));
                for a in &args[1..] {
                    let at = self.ty(a);
                    let v = self.expr(a);
                    let v = self.spill(v, &at);
                    let cmp = bin(
                        if intr == MathMin { "<" } else { ">" },
                        v.clone(),
                        t.clone(),
                    );
                    self.emit(if_then(cmp, vec![assign(t.clone(), v)]));
                }
                t
            }
            ParseInt => call(
                "CLng",
                vec![call("Fix", vec![call("Val", vec![self.expr(&args[0])])])],
            ),
            ParseFloat => call("Val", vec![self.expr(&args[0])]),
            ToStr => {
                let at = self.ty(&args[0]);
                let v = self.expr(&args[0]);
                self.to_string(v, &at)
            }
            ConsoleLog => {
                let mut acc: Option<VExpr> = None;
                for a in args {
                    let at = self.ty(a);
                    let v = self.expr(a);
                    let s = self.to_string(v, &at);
                    acc = Some(match acc {
                        None => s,
                        Some(p) => bin("&", bin("&", p, lit("\" \"")), s),
                    });
                }
                self.emit(VStmt::Call {
                    target: name("Debug").member("Print"),
                    args: acc.into_iter().collect(),
                });
                return None;
            }
            IsNullish => lit("False"),
            DynamicArray => call("RAS_DynamicArray", vec![]),
            IsAllocated => {
                let v = self.operands(&[&args[0]]);
                call("RAS_IsAllocated", v)
            }
            LetValue => {
                let v = self.operands(&[&args[0]]);
                call("RAS_LetValue", v)
            }
            Like => {
                let mut v = self.operands(&[&args[0], &args[1]]).into_iter();
                bin("Like", v.next().unwrap(), v.next().unwrap())
            }
            FastMode => {
                self.diag(Severity::Warning, self.src_module(), e.span, "W0630", ras_i18n::tr!("`fastMode()` は `using _ = fastMode();` の形で使ってください（このままでは何も行われません）", "use `fastMode()` as `using _ = fastMode();` (as written it does nothing)"));
                long(fast_mode_mask(e))
            }
            SuspendScreen => return stmt(self, "RAS_Suspend", vec![long(1)]),
            ResumeScreen => return stmt(self, "RAS_Resume", vec![long(1)]),
            SuspendEvents => return stmt(self, "RAS_Suspend", vec![long(2)]),
            ResumeEvents => return stmt(self, "RAS_Resume", vec![long(2)]),
            SuspendCalc => return stmt(self, "RAS_Suspend", vec![long(4)]),
            ResumeCalc => return stmt(self, "RAS_Resume", vec![long(4)]),
            SuspendAlerts => return stmt(self, "RAS_Suspend", vec![long(8)]),
            ResumeAlerts => return stmt(self, "RAS_Resume", vec![long(8)]),
            SuspendAll => return stmt(self, "RAS_SuspendAll", vec![]),
            ResumeAll => return stmt(self, "RAS_ResumeAll", vec![]),
            Status => {
                let v = self.arg_or(args, 0, lit("vbNullString"));
                return stmt(self, "RAS_Status", vec![v]);
            }
            RibbonUI => call("RAS_Ribbon", vec![]),
            Sleep => {
                let v = self.expr(&args[0]);
                return stmt(self, "RAS_Sleep", vec![v]);
            }
            ConsoleTime | ConsoleTimeLog | ConsoleTimeEnd => {
                let label = self.arg_or(args, 0, lit("\"default\""));
                return match intr {
                    ConsoleTime => stmt(self, "RAS_ConsoleTime", vec![label]),
                    ConsoleTimeLog => stmt(self, "RAS_ConsoleTimeLog", vec![label, lit("False")]),
                    _ => stmt(self, "RAS_ConsoleTimeLog", vec![label, lit("True")]),
                };
            }
            WaitUntil => {
                let f = self.expr(&args[0]);
                let timeout = self.arg_or(args, 1, lit("-1&"));
                let c = call("RAS_WaitUntil", vec![f, timeout]);
                if !want {
                    self.emit(VStmt::Call {
                        target: name("RAS_WaitUntil"),
                        args: match c {
                            VExpr::Call(_, a) => a,
                            _ => vec![],
                        },
                    });
                    return None;
                }
                c
            }
            YieldNow => return stmt(self, "RAS_YieldNow", vec![]),
            PlatformIs64 => call("RAS_Is64", vec![]),
            PlatformIsVba7 => call("RAS_IsVBA7", vec![]),
            RangeToArray => call("RAS_Read2D", vec![self.expr(recv?)]),
            SheetUsedTable => call("RAS_Read2D", vec![self.expr(recv?).member("UsedRange")]),
            RangeToColumn => call("RAS_ToColumn", vec![self.expr(recv?)]),
            RangeToRow => call("RAS_ToRow", vec![self.expr(recv?)]),
            RangeLastCell => call("RAS_LastCell", vec![self.expr(recv?)]),
            // `ws.range(top, left, bottom, right)` (spec §9.4.2): the sheet is evaluated once.
            SheetRange => {
                let ws = self.expr(recv?);
                let ws = self.spill_object(ws, &recv_ty);
                let a: Vec<VExpr> = args.iter().map(|a| self.expr(a)).collect();
                let cell = |r: &VExpr, c: &VExpr| {
                    ws.clone().member("Cells").index(vec![r.clone(), c.clone()])
                };
                ws.clone()
                    .member("Range")
                    .index(vec![cell(&a[0], &a[1]), cell(&a[2], &a[3])])
            }
            // `range.extend(up, down, left, right)` (spec §9.4): omitted sides are 0.
            RangeExtend => {
                let mut argv = vec![self.expr(recv?)];
                for i in 0..4 {
                    argv.push(match args.get(i) {
                        Some(a) if !matches!(a.kind, ExprKind::Undefined) => self.expr(a),
                        _ => lit("0"),
                    });
                }
                call("RAS_RangeExtend", argv)
            }
            // A user form (spec §14.11.9): procedures generated by `emit_form_modal`.
            FormShowModal => {
                let target = self.expr(recv?).member("RAS_ShowModal");
                if !want || self.ty(e) == Type::Void {
                    self.emit(VStmt::Call {
                        target,
                        args: vec![],
                    });
                    return None;
                }
                VExpr::Call(Box::new(target), vec![])
            }
            FormClose => {
                let r = recv?;
                let form = self
                    .prog
                    .form_module_of(match self.ty(r) {
                        Type::Class(c, _) => c,
                        _ => return None,
                    })
                    .and_then(|m| self.prog.modules[m].form.as_ref())
                    .and_then(|f| f.result.clone())
                    .unwrap_or(Type::Void);
                let target = self.expr(r).member("RAS_Close");
                let mut argv = Vec::new();
                if form != Type::Void && !form.is_error() {
                    let v = match args.first() {
                        Some(a) => {
                            let from = self.ty(a);
                            let v = self.expr(a);
                            if self.vtype(&form).1 {
                                v
                            } else {
                                self.convert(v, &from, &form)
                            }
                        }
                        None => self.default_value(&form).unwrap_or_else(|| lit("Empty")),
                    };
                    argv.push(v);
                }
                self.emit(VStmt::Call { target, args: argv });
                return None;
            }
            RangeFromArray => {
                let ops = self.operands(&[recv?, &args[0]]);
                return stmt(self, "RAS_FromArray", ops);
            }
            ExcelMatch => {
                let refs: Vec<&Expr> = args.iter().collect();
                let mut ops = self.operands(&refs);
                if ops.len() == 2 {
                    ops.push(long(0));
                }
                call("RAS_Match", ops)
            }
            ExcelErrorToNull => call("RAS_ErrorToNull", self.operands(&[&args[0]])),
            ArrMap | ArrFilter | ArrForEach | ArrReduce | ArrSome | ArrEvery | ArrFind
            | ArrFindIndex | ArrSlice | ArrStep | ArrToReversed | ArrTranspose | ArrConcat
            | MapKeys | MapValues | CollToArray => {
                unreachable!()
            }
        };
        if want {
            Some(v)
        } else {
            // Value not needed: nothing to emit for pure intrinsics.
            None
        }
    }
}

/// The size (`vba::code_size`) of the inline expansions in one procedure after which no more
/// are made: below the size from which a procedure is warned of as near VBA's 64KB limit.
const INLINE_BUDGET: usize = 24_000;

/// `^n` as an index (spec §4.5).
pub(crate) fn has_from_end(index: &Expr) -> bool {
    matches!(index.kind, ExprKind::FromEnd(_))
}

/// VBA field name of a tuple element (`t[1]` → `item1`).
pub(crate) fn tuple_field(index: &Expr) -> String {
    match &index.peel().kind {
        ExprKind::Int { value, .. } => format!("item{value}"),
        _ => "item0".into(),
    }
}

/// True when an index inside the assignment target `v` (`a(i).f`) mentions `name`.
fn target_index_mentions(v: &VExpr, name: &str) -> bool {
    match v {
        VExpr::Member(o, _) => target_index_mentions(o, name),
        VExpr::Call(f, args) => {
            target_index_mentions(f, name) || args.iter().any(|a| mentions(a, name))
        }
        _ => false,
    }
}

/// True when the printed form of `v` mentions the identifier `name`.
pub(crate) fn mentions(v: &VExpr, name: &str) -> bool {
    match v {
        VExpr::Name(n) => n == name,
        VExpr::Lit(_) | VExpr::Missing => false,
        VExpr::Member(o, _) => mentions(o, name),
        VExpr::Call(f, args) => mentions(f, name) || args.iter().any(|a| mentions(a, name)),
        VExpr::Not(x) | VExpr::Neg(x) | VExpr::Named(_, x) => mentions(x, name),
        VExpr::Bin(_, l, r) => mentions(l, name) || mentions(r, name),
    }
}

// ---------------------------------------------------------------------------------------------
// Files opened by number (spec §15.3.2): VBA statements with their own syntax.

/// `#n`: a file number (an expression in parentheses unless it is a name or literal).
fn file_number(v: &VExpr) -> String {
    // `#1`, not `#1&`.
    if let VExpr::Lit(t) = v {
        if let Some(digits) = t.strip_suffix('&') {
            if !digits.is_empty() && digits.bytes().all(|b| b.is_ascii_digit()) {
                return format!("#{digits}");
            }
        }
    }
    if simple(v) {
        format!("#{}", v.print())
    } else {
        format!("#({})", v.print())
    }
}

impl<'p> Lowerer<'p> {
    /// The value of a `FileIO` constant (`forOutput`), checked by the checker.
    fn file_const(&self, a: Option<&Expr>) -> Option<i64> {
        let a = a?;
        match self.info().res.get(&a.peel().id) {
            Some(Res::EnumMember(en, i)) => Some(self.prog.enums[*en].members[*i].value),
            _ => None,
        }
    }

    /// A variable a statement reads into (`Input #`, `Get #`): the place itself when it is a
    /// plain variable, else a temporary copied there afterwards.
    /// `keep`: the statement reads as much as the variable holds (`Get #` into a string or
    /// an array), so the temporary starts with its value.
    fn file_target(&mut self, a: &Expr, keep: bool, after: &mut Vec<VStmt>) -> VExpr {
        let (place, ty) = self.lvalue_ex(a, true);
        if matches!(place, VExpr::Name(_)) {
            return place;
        }
        let t = VExpr::Name(self.temp(&ty));
        let set = ty.is_object();
        if keep {
            self.emit(VStmt::Assign {
                target: t.clone(),
                value: place.clone(),
                set,
            });
        }
        after.push(VStmt::Assign {
            target: place,
            value: t.clone(),
            set,
        });
        t
    }

    /// `redim(a, lo, hi, …)` → `ReDim a(lo To hi, …)`, `redimPreserve` → `ReDim Preserve`,
    /// `erase(a)` → `Erase a`: the array of a `Variant` variable (spec §4.6).
    fn redim(&mut self, intr: Intr, args: &[Expr]) -> Option<VExpr> {
        let (target, _) = self.lvalue(&args[0]);
        if intr == Intr::Erase {
            self.emit(VStmt::Erase(target));
            return None;
        }
        let bounds: Vec<&Expr> = args[1..].iter().collect();
        let ops = self.operands(&bounds);
        let dims = ops
            .chunks_exact(2)
            .map(|d| (d[0].clone(), d[1].clone()))
            .collect();
        self.emit(VStmt::ReDim {
            preserve: intr == Intr::RedimPreserve,
            target,
            dims,
        });
        None
    }

    pub(crate) fn file_io(&mut self, intr: Intr, args: &[Expr], want: bool) -> Option<VExpr> {
        use Intr::*;
        let raw = |lw: &mut Self, text: String| {
            lw.emit(VStmt::Raw(text));
        };
        match intr {
            FileOpen => {
                let mut es: Vec<&Expr> = vec![&args[0], &args[1]];
                if let Some(r) = args.get(5) {
                    es.push(r);
                }
                let ops = self.operands(&es);
                let mode = match self.file_const(args.get(2)) {
                    Some(1) => "Input",
                    Some(2) => "Output",
                    Some(4) => "Random",
                    Some(8) => "Append",
                    _ => "Binary",
                };
                let mut text = format!("Open {} For {mode}", ops[1].print());
                match self.file_const(args.get(3)) {
                    Some(1) => text.push_str(" Access Read"),
                    Some(2) => text.push_str(" Access Write"),
                    Some(3) => text.push_str(" Access Read Write"),
                    _ => {}
                }
                match self.file_const(args.get(4)) {
                    Some(0) => text.push_str(" Lock Read Write"),
                    Some(1) => text.push_str(" Lock Write"),
                    Some(2) => text.push_str(" Lock Read"),
                    Some(3) => text.push_str(" Shared"),
                    _ => {}
                }
                text.push_str(&format!(" As {}", file_number(&ops[0])));
                if let Some(len) = ops.get(2) {
                    text.push_str(&format!(" Len = {}", len.print()));
                }
                raw(self, text);
                None
            }
            FileClose => {
                let es: Vec<&Expr> = args.iter().collect();
                let ops = self.operands(&es);
                let list: Vec<String> = ops.iter().map(file_number).collect();
                raw(
                    self,
                    if list.is_empty() {
                        "Close".into()
                    } else {
                        format!("Close {}", list.join(", "))
                    },
                );
                None
            }
            FileReset => {
                raw(self, "Reset".into());
                None
            }
            FileRename => {
                let ops = self.operands(&[&args[0], &args[1]]);
                raw(
                    self,
                    format!("Name {} As {}", ops[0].print(), ops[1].print()),
                );
                None
            }
            FileWidth => {
                let ops = self.operands(&[&args[0], &args[1]]);
                raw(
                    self,
                    format!("Width {}, {}", file_number(&ops[0]), ops[1].print()),
                );
                None
            }
            FileLock | FileUnlock => {
                let es: Vec<&Expr> = args.iter().collect();
                let ops = self.operands(&es);
                let kw = if intr == FileLock { "Lock" } else { "Unlock" };
                let mut text = format!("{kw} {}", file_number(&ops[0]));
                match ops.len() {
                    2 => text.push_str(&format!(", {}", ops[1].print())),
                    3 => text.push_str(&format!(", {} To {}", ops[1].print(), ops[2].print())),
                    _ => {}
                }
                raw(self, text);
                None
            }
            FileSeek => {
                if args.len() == 1 {
                    let n = self.expr(&args[0]);
                    let v = call("Seek", vec![n]);
                    if !want {
                        return None;
                    }
                    return Some(v);
                }
                let ops = self.operands(&[&args[0], &args[1]]);
                raw(
                    self,
                    format!("Seek {}, {}", file_number(&ops[0]), ops[1].print()),
                );
                None
            }
            FilePrint | FilePrintLine => {
                let es: Vec<&Expr> = args.iter().collect();
                let mut ops = self.operands(&es);
                let n = ops.remove(0);
                let mut list = Vec::new();
                for (a, v) in args[1..].iter().zip(ops) {
                    let at = self.ty(a);
                    list.push(self.to_string(v, &at).print());
                }
                let text = match (intr == FilePrintLine, list.is_empty()) {
                    (true, true) => format!("Print {},", file_number(&n)),
                    (false, true) => return None,
                    (true, false) => format!("Print {}, {}", file_number(&n), list.join("; ")),
                    (false, false) => format!("Print {}, {};", file_number(&n), list.join("; ")),
                };
                raw(self, text);
                None
            }
            FileWrite | FileWriteLine => {
                let es: Vec<&Expr> = args.iter().collect();
                let ops = self.operands(&es);
                let list: Vec<String> = ops[1..].iter().map(|v| v.print()).collect();
                let text = match (intr == FileWriteLine, list.is_empty()) {
                    (true, true) => format!("Write {},", file_number(&ops[0])),
                    (false, true) => return None,
                    (true, false) => format!("Write {}, {}", file_number(&ops[0]), list.join(", ")),
                    (false, false) => {
                        format!("Write {}, {},", file_number(&ops[0]), list.join(", "))
                    }
                };
                raw(self, text);
                None
            }
            FileInput => {
                let n = self.expr(&args[0]);
                let n = self.spill(n, &Type::Int);
                let mut after = Vec::new();
                let targets: Vec<String> = args[1..]
                    .iter()
                    .map(|a| self.file_target(a, false, &mut after).print())
                    .collect();
                raw(
                    self,
                    format!("Input {}, {}", file_number(&n), targets.join(", ")),
                );
                for s in after {
                    self.emit(s);
                }
                None
            }
            FileLineInput => {
                let n = self.expr(&args[0]);
                let t = VExpr::Name(self.temp(&Type::Str));
                raw(
                    self,
                    format!("Line Input {}, {}", file_number(&n), t.print()),
                );
                want.then_some(t)
            }
            FileInputString => {
                let ops = self.operands(&[&args[0], &args[1]]);
                let v = lit(format!(
                    "Input$({}, {})",
                    ops[1].print(),
                    file_number(&ops[0])
                ));
                if want {
                    Some(v)
                } else {
                    // `Input$` is a function: its value goes somewhere.
                    let t = VExpr::Name(self.temp(&Type::Str));
                    self.emit(assign(t, v));
                    None
                }
            }
            FileGet | FilePut => {
                let n = self.expr(&args[0]);
                let n = self.spill(n, &Type::Int);
                let mut after = Vec::new();
                let var = if intr == FileGet {
                    self.file_target(&args[1], true, &mut after)
                } else {
                    // `Put` writes the bytes of the variable's type: an expression is stored
                    // in a variable of its RAS type first (`Put #1, , 5&` would be the literal's).
                    let ty = self.ty(&args[1]);
                    let v = self.expr(&args[1]);
                    if matches!(v, VExpr::Name(_)) {
                        v
                    } else {
                        let t = VExpr::Name(self.temp(&ty));
                        self.store(&t, &ty, v, &ty);
                        t
                    }
                };
                let rec = match args.get(2) {
                    Some(r) => self.expr(r).print(),
                    None => String::new(),
                };
                let kw = if intr == FileGet { "Get" } else { "Put" };
                raw(
                    self,
                    format!("{kw} {}, {rec}, {}", file_number(&n), var.print()),
                );
                for s in after {
                    self.emit(s);
                }
                None
            }
            _ => None,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn doubles() {
        assert_eq!(double_lit(1.5), "1.5#");
        assert_eq!(double_lit(1000.0), "1000#");
        assert_eq!(double_lit(0.1), "0.1#");
        assert_eq!(double_lit(1e30), "1.0E+30");
        assert_eq!(double_lit(2.5e-10), "2.5E-10");
    }

    #[test]
    fn decimals_do_not_depend_on_locale() {
        assert_eq!(decimal_lit("1.5").print(), "(CDec(\"15\") / CDec(\"10\"))");
        assert_eq!(decimal_lit("12").print(), "CDec(\"12\")");
        assert_eq!(decimal_lit("0.05").print(), "(CDec(\"5\") / CDec(\"100\"))");
    }

    #[test]
    fn int_min() {
        assert_eq!(
            int_lit(-2147483648, &Type::Int, false).print(),
            "(-2147483647& - 1&)"
        );
        assert_eq!(int_lit(255, &Type::Int, true).print(), "&HFF&");
        assert_eq!(int_lit(0xFFFF, &Type::Int, true).print(), "&HFFFF&");
        assert_eq!(int_lit(0x10000, &Type::Int, true).print(), "&H10000");
        assert_eq!(int_lit(123, &Type::Long, false).print(), "123^");
    }
}
