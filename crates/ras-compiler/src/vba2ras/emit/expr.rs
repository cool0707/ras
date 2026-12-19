//! Expressions.

use super::*;

impl Emitter<'_> {
    pub(super) fn cond(&mut self, e: &Expr) -> Result<String, String> {
        Ok(self.cond_expr(e)?.0)
    }

    /// A condition: a control stands for its value (a CheckBox).
    pub(super) fn cond_expr(&mut self, e: &Expr) -> EResult {
        self.value_expr(e)
    }

    /// An expression used as a value: a bare control is its `value`.
    pub(super) fn value_expr(&mut self, e: &Expr) -> EResult {
        let (t, p) = self.expr(e)?;
        if self.is_control_ref(e) {
            return Ok((format!("{t}.value"), prec::PRIMARY));
        }
        Ok((t, p))
    }

    /// A control, or a `MSForms.Return…` argument: used as a value, it stands for its `Value`.
    pub(super) fn is_control_ref(&self, e: &Expr) -> bool {
        if self.var_of(e).is_some_and(|v| v.has_value_member()) {
            return true;
        }
        match e {
            Expr::Ident(n, _) => {
                !self.locals.contains_key(&n.to_lowercase())
                    && self.controls.contains_key(&n.to_lowercase())
            }
            Expr::Member(Some(o), n) => {
                matches!(**o, Expr::Me) && self.controls.contains_key(&n.to_lowercase())
            }
            Expr::Member(None, n) => {
                self.with_stack.last().is_some_and(|w| w == "this")
                    && self.controls.contains_key(&n.to_lowercase())
            }
            _ => false,
        }
    }

    pub(super) fn operand(&mut self, e: &Expr, min: u8) -> Result<String, String> {
        let (t, p) = self.value_expr(e)?;
        Ok(if p < min { format!("({t})") } else { t })
    }

    /// An operand of an arithmetic operator, of a comparison or of `&`: a Range stands for
    /// its `Value`.
    pub(super) fn value_operand(&mut self, e: &Expr, min: u8) -> Result<String, String> {
        let t = self.operand(e, min)?;
        Ok(if self.is_range_call(e) {
            format!("{t}.value")
        } else {
            t
        })
    }

    pub(super) fn is_boolean_like(e: &Expr) -> bool {
        match e {
            Expr::Bool(_) => true,
            Expr::Binary(op, ..) => matches!(
                op.as_str(),
                "=" | "<>" | "<" | ">" | "<=" | ">=" | "is" | "like" | "and" | "or" | "not"
            ),
            Expr::Unary("not", _) => true,
            Expr::Paren(inner) => Self::is_boolean_like(inner),
            _ => false,
        }
    }

    /// A Boolean: written as one, or a variable declared `Boolean`.
    fn is_boolean(&self, e: &Expr) -> bool {
        Self::is_boolean_like(e) || self.var_of(e).is_some_and(|v| v.ty == "boolean")
    }

    /// Known to be a floating-point value (then `/` divides as in VBA without a cast).
    pub(super) fn is_float(&self, e: &Expr) -> bool {
        match e {
            Expr::Num(_, f) => *f,
            Expr::Paren(inner) | Expr::Unary("-", inner) => self.is_float(inner),
            Expr::Binary(op, a, b) if matches!(op.as_str(), "+" | "-" | "*" | "/" | "^") => {
                op == "/" || self.is_float(a) || self.is_float(b)
            }
            _ => self
                .var_of(e)
                .is_some_and(|v| matches!(v.ty.as_str(), "double" | "float" | "currency")),
        }
    }

    pub(super) fn is_number(e: &Expr) -> bool {
        match e {
            Expr::Num(..) => true,
            Expr::Unary("-", inner) | Expr::Paren(inner) => Self::is_number(inner),
            _ => false,
        }
    }

    pub(super) fn expr(&mut self, e: &Expr) -> EResult {
        use prec::*;
        Ok(match e {
            Expr::Num(n, _) => (n.clone(), PRIMARY),
            Expr::Str(s) => (ras_string(s), PRIMARY),
            Expr::Formula(f) => (formula_string(f), PRIMARY),
            Expr::Date(d) => match date_literal(d) {
                Some(text) => (text, PRIMARY),
                None => {
                    return Err(ras_i18n::trf!(
                        "日付リテラル #{d}# を読めません（dateSerial などで書いてください）",
                        "cannot read the date literal #{d}# (write it with dateSerial or similar)"
                    ))
                }
            },
            Expr::Bool(b) => ((if *b { "true" } else { "false" }).into(), PRIMARY),
            Expr::Nothing => ("null".into(), PRIMARY),
            // `null` in a Variant is `Empty` (spec §2.1).
            Expr::Empty => ("null".into(), PRIMARY),
            Expr::Null => ("dbNull".into(), PRIMARY),
            Expr::Me => match self.self_ref() {
                Some(me) => (me, PRIMARY),
                None => {
                    return Err(ras_i18n::tr!(
                        "標準モジュールの Me には対応していません",
                        "Me in a standard module is not supported"
                    )
                    .into())
                }
            },
            Expr::Ident(name, _) => (self.name_ref(name, false), PRIMARY),
            Expr::Member(obj, name) => (self.member(obj.as_deref(), name, false)?, PRIMARY),
            Expr::Call(callee, args) => (self.call(callee, args)?, PRIMARY),
            Expr::Paren(inner) => {
                let (t, _) = self.expr(inner)?;
                (format!("({t})"), PRIMARY)
            }
            Expr::New(t) => {
                let ty = self.type_of(t);
                if ty == "object" {
                    return Err(ras_i18n::trf!(
                        "New {t} には対応していません",
                        "New {t} is not supported"
                    ));
                }
                (format!("new {ty}()"), PRIMARY)
            }
            // `TypeOf x Is T`: `x instanceof T`.
            Expr::TypeOf(inner, ty) => {
                let x = self.operand(inner, REL)?;
                let ty = self.ras_type(Some(ty), None, false);
                if ty == "any" || !ty.chars().next().is_some_and(|c| c.is_uppercase()) {
                    return Err(ras_i18n::trf!(
                        "TypeOf … Is {ty} には対応していません",
                        "TypeOf … Is {ty} is not supported"
                    ));
                }
                (format!("{x} instanceof {ty}"), REL)
            }
            Expr::Unary(op, inner) => match *op {
                "-" => (format!("-{}", self.operand(inner, UNARY)?), UNARY),
                // `Not Not a` of an array: whether it has been dimensioned.
                _ if matches!(&**inner, Expr::Unary("not", a) if self.is_array_var(a)) => {
                    let Expr::Unary(_, a) = &**inner else {
                        unreachable!()
                    };
                    (format!("isAllocated({})", self.expr(a)?.0), PRIMARY)
                }
                // `Not a` of an array is -1 until it is dimensioned (`(Not a) = -1`).
                _ if self.is_array_var(inner) => (
                    format!("(isAllocated({}) ? 1 : -1)", self.expr(inner)?.0),
                    PRIMARY,
                ),
                _ => {
                    // `Not`: logical unless applied to a number.
                    if Self::is_number(inner) {
                        (format!("~{}", self.operand(inner, UNARY)?), UNARY)
                    } else {
                        (format!("!{}", self.operand(inner, UNARY)?), UNARY)
                    }
                }
            },
            // `Option Compare Text` (run as it is): strings compare as text.
            Expr::Binary(op, a, b)
                if self.compare_text
                    && matches!(op.as_str(), "=" | "<>" | "<" | ">" | "<=" | ">=")
                    && !Self::is_number(a)
                    && !Self::is_number(b) =>
            {
                let f = self.support("vbaTextCompare");
                let x = self.value_operand(a, 0)?;
                let y = self.value_operand(b, 0)?;
                let op = match op.as_str() {
                    "=" => "==",
                    "<>" => "!=",
                    other => other,
                };
                let p = if matches!(op, "==" | "!=") { EQ } else { REL };
                (format!("{f}({x}, {y}) {op} 0"), p)
            }
            Expr::Binary(op, a, b) if self.compare_text && op == "like" => {
                let f = self.support("vbaLikeText");
                let x = self.value_operand(a, 0)?;
                let y = self.value_operand(b, 0)?;
                (format!("{f}({x}, {y})"), PRIMARY)
            }
            Expr::Binary(op, a, b) => match op.as_str() {
                "&" => (self.concat(e)?, PRIMARY),
                "+" | "-" => (
                    format!(
                        "{} {op} {}",
                        self.value_operand(a, ADD)?,
                        self.value_operand(b, ADD + 1)?
                    ),
                    ADD,
                ),
                "*" => (
                    format!(
                        "{} * {}",
                        self.value_operand(a, MUL)?,
                        self.value_operand(b, MUL + 1)?
                    ),
                    MUL,
                ),
                "/" => {
                    // VBA's `/` always divides as Double; RAS divides integers as integers.
                    let float = self.is_float(a) || self.is_float(b);
                    if float {
                        (
                            format!(
                                "{} / {}",
                                self.value_operand(a, MUL)?,
                                self.value_operand(b, MUL + 1)?
                            ),
                            MUL,
                        )
                    } else {
                        (
                            format!(
                                "({} as double) / {}",
                                self.value_operand(a, CAST)?,
                                self.value_operand(b, MUL + 1)?
                            ),
                            MUL,
                        )
                    }
                }
                // Booleans: VBA computes with -1 / 0, and the result is an `Integer`.
                "mod" | "\\" if self.is_boolean(a) && self.is_boolean(b) => (
                    format!(
                        "(cInt({}) {} cInt({})) as short",
                        self.value_operand(a, 0)?,
                        if op == "mod" { "%" } else { "/" },
                        self.value_operand(b, 0)?
                    ),
                    CAST,
                ),
                // VBA rounds both to whole numbers first (`9.9 \ 2` is 5), as `CLng` does.
                "\\" => (
                    format!(
                        "cLng({}) / cLng({})",
                        self.value_operand(a, 0)?,
                        self.value_operand(b, 0)?
                    ),
                    MUL,
                ),
                "mod" => (
                    format!(
                        "{} % {}",
                        self.value_operand(a, MUL)?,
                        self.value_operand(b, MUL + 1)?
                    ),
                    MUL,
                ),
                "^" => (
                    format!(
                        "{} ** {}",
                        self.value_operand(a, POW + 1)?,
                        self.value_operand(b, POW)?
                    ),
                    POW,
                ),
                "=" => (
                    format!(
                        "{} == {}",
                        self.value_operand(a, REL)?,
                        self.value_operand(b, REL)?
                    ),
                    EQ,
                ),
                // `a Is b`: the same object. What is not known to be an object (an element of
                // an array, a Variant) is compared as one, not by its value.
                "is" => {
                    let nothing = matches!(**a, Expr::Nothing) || matches!(**b, Expr::Nothing);
                    let side = |cv: &mut Self, e: &Expr| -> Result<String, String> {
                        let known = cv.var_of(e).is_some_and(|v| Self::is_object_type(&v.ty));
                        if nothing || known || matches!(e, Expr::Me) {
                            cv.operand(e, REL)
                        } else {
                            Ok(format!("({} as object)", cv.operand(e, CAST + 1)?))
                        }
                    };
                    (format!("{} == {}", side(self, a)?, side(self, b)?), EQ)
                }
                "<>" => (
                    format!(
                        "{} != {}",
                        self.value_operand(a, REL)?,
                        self.value_operand(b, REL)?
                    ),
                    EQ,
                ),
                "<" | ">" | "<=" | ">=" => (
                    format!(
                        "{} {op} {}",
                        self.value_operand(a, ADD)?,
                        self.value_operand(b, ADD)?
                    ),
                    REL,
                ),
                // `a Eqv b`: the same (each bit); `a Imp b`: `a` implies `b`.
                "eqv" | "imp" => {
                    let bitwise = (Self::is_number(a) || Self::is_number(b))
                        && !Self::is_boolean_like(a)
                        && !Self::is_boolean_like(b);
                    match (op.as_str(), bitwise) {
                        ("eqv", false) => (
                            format!("{} == {}", self.operand(a, REL)?, self.operand(b, REL)?),
                            EQ,
                        ),
                        ("imp", false) => (
                            format!(
                                "!{} || {}",
                                self.operand(a, UNARY)?,
                                self.operand(b, OR + 1)?
                            ),
                            OR,
                        ),
                        ("eqv", true) => (
                            format!(
                                "~({} ^ {})",
                                self.operand(a, BITXOR)?,
                                self.operand(b, BITXOR + 1)?
                            ),
                            UNARY,
                        ),
                        _ => (
                            format!(
                                "~{} | {}",
                                self.operand(a, UNARY)?,
                                self.operand(b, BITOR + 1)?
                            ),
                            BITOR,
                        ),
                    }
                }
                "and" | "or" | "xor" => {
                    let bitwise = (Self::is_number(a) || Self::is_number(b))
                        && !Self::is_boolean_like(a)
                        && !Self::is_boolean_like(b);
                    match (op.as_str(), bitwise) {
                        ("and", false) => (
                            format!("{} && {}", self.operand(a, AND)?, self.operand(b, AND + 1)?),
                            AND,
                        ),
                        ("or", false) => (
                            format!("{} || {}", self.operand(a, OR)?, self.operand(b, OR + 1)?),
                            OR,
                        ),
                        ("xor", false) => (
                            format!("{} != {}", self.operand(a, REL)?, self.operand(b, REL)?),
                            EQ,
                        ),
                        ("and", true) => (
                            format!(
                                "{} & {}",
                                self.operand(a, BITAND)?,
                                self.operand(b, BITAND + 1)?
                            ),
                            BITAND,
                        ),
                        ("or", true) => (
                            format!(
                                "{} | {}",
                                self.operand(a, BITOR)?,
                                self.operand(b, BITOR + 1)?
                            ),
                            BITOR,
                        ),
                        _ => (
                            format!(
                                "{} ^ {}",
                                self.operand(a, BITXOR)?,
                                self.operand(b, BITXOR + 1)?
                            ),
                            BITXOR,
                        ),
                    }
                }
                "like" => (
                    format!(
                        "like({}, {})",
                        self.value_operand(a, 0)?,
                        self.value_operand(b, 0)?
                    ),
                    PRIMARY,
                ),
                _ => {
                    return Err(ras_i18n::trf!(
                        "{op} 演算子には対応していません",
                        "the {op} operator is not supported"
                    ))
                }
            },
        })
    }

    /// `a & b & c` as a template literal.
    pub(super) fn concat(&mut self, e: &Expr) -> Result<String, String> {
        fn parts<'e>(e: &'e Expr, out: &mut Vec<&'e Expr>) {
            match e {
                Expr::Binary(op, a, b) if op == "&" => {
                    parts(a, out);
                    parts(b, out);
                }
                other => out.push(other),
            }
        }
        let mut list = Vec::new();
        parts(e, &mut list);
        let mut s = String::from("`");
        for p in list {
            match p {
                Expr::Str(text) => {
                    for ch in text.chars() {
                        match ch {
                            '`' => s.push_str("\\`"),
                            '\\' => s.push_str("\\\\"),
                            '$' => s.push_str("\\$"),
                            '\n' => s.push_str("\\n"),
                            '\r' => s.push_str("\\r"),
                            '\t' => s.push_str("\\t"),
                            other => s.push(other),
                        }
                    }
                }
                other => {
                    let t = self.value_operand(other, 0)?;
                    // Run as it is: a value whose type shows at run time is joined as VBA's
                    // `&` joins it (`True`, not `true`; `Null` as nothing).
                    if self.run && !matches!(other, Expr::Num(..) | Expr::Date(..)) {
                        let f = self.support("vbaText");
                        s.push_str(&format!("${{{f}({t})}}"));
                    } else {
                        s.push_str(&format!("${{{t}}}"));
                    }
                }
            }
        }
        s.push('`');
        Ok(s)
    }

    /// A name used on its own. `called`: arguments follow.
    pub(super) fn name_ref(&mut self, name: &str, called: bool) -> String {
        let lower = name.to_lowercase();
        if let Some(v) = self.locals.get(&lower) {
            return v.name.clone();
        }
        if let Some((fname, result)) = &self.result {
            if *fname == lower && !called {
                self.result_used = true;
                return result.clone();
            }
        }
        if let Some(c) = self.controls.get(&lower) {
            return format!("this.{c}");
        }
        if let Some(v) = self.module_vars.get(&lower) {
            return if self.fields.contains(&lower) {
                format!("this.{}", v.name)
            } else {
                v.name.clone()
            };
        }
        if let Some(p) = self.procs.get(&lower) {
            // The members of a class are reached through `this`.
            let name = if matches!(self.target, Target::Class { .. }) {
                format!("this.{}", p.name)
            } else {
                p.name.clone()
            };
            // (A property whose parameters are all optional, read without them: a call.)
            return if called || !p.is_function || (p.property && p.params == 0) {
                name
            } else {
                format!("{name}()")
            };
        }
        if let Some(m) = self.enum_members.get(&lower) {
            return m.clone();
        }
        if let Some(e) = self.enums.get(&lower) {
            return e.clone();
        }
        if let Target::Form(form) = self.target {
            if lower == form.name.to_lowercase() {
                return "this".into();
            }
        }
        // In a document module, the members of its sheet (workbook) come before the globals.
        // (In a form, a function of VBA called with arguments stays the function: `Left(s, 2)`.)
        let function = called
            && matches!(self.target, Target::Form(_))
            && self.host.globals.get(&lower).is_some_and(|g| g.1);
        if let (Some(members), Some(me), false) =
            (self.document_members(), self.self_ref(), function)
        {
            if let Some((ras, is_fn)) = members.get(&lower) {
                return if *is_fn && !called {
                    format!("{me}.{ras}()")
                } else {
                    format!("{me}.{ras}")
                };
            }
        }
        // Run as it is: `Erl` is 0 (the line number of the error, and the procedures converted
        // have none); `Error` / `Error$` without an argument is the description of the error.
        if self.run && !called && lower == "erl" {
            return "0".into();
        }
        if self.run && !called && lower == "error" {
            return "err.description".into();
        }
        if lower == "vbnullstring" {
            return "\"\"".into();
        }
        if let Some(name) = self.peer_name(&lower) {
            return if name.is_function && !called && !name.property {
                format!("{}()", name.ras)
            } else {
                name.ras
            };
        }
        if let Some(member) = self.peer_enum_member(None, &lower) {
            return member;
        }
        if let Some((ras, is_fn, _)) = self.host.globals.get(&lower) {
            return if *is_fn && !called {
                format!("{ras}()")
            } else {
                ras.clone()
            };
        }
        Self::user_ident(name)
    }

    pub(super) fn member(
        &mut self,
        obj: Option<&Expr>,
        name: &str,
        called: bool,
    ) -> Result<String, String> {
        let lower = name.to_lowercase();
        // `Module1.Foo`: a public name of another module that is converted too.
        if let Some(Expr::Ident(module, _)) = obj {
            let shadowed = {
                let m = module.to_lowercase();
                self.locals.contains_key(&m)
                    || self.module_vars.contains_key(&m)
                    || self.procs.contains_key(&m)
            };
            if !shadowed {
                // `Level.lvHigh`: a member of an enum keeps the name it is declared with.
                let enum_lower = module.to_lowercase();
                if self.enums.contains_key(&enum_lower) {
                    if let Some(m) = self.enum_members.get(&lower) {
                        if m.to_lowercase().starts_with(&format!("{enum_lower}.")) {
                            return Ok(m.clone());
                        }
                    }
                } else if let Some(m) = self.peer_enum_member(Some(&enum_lower), &lower) {
                    return Ok(m);
                }
                // `VBA.Left`, `Math.Round`, `Strings.Mid`: the libraries of VBA are globals.
                if VBA_LIBRARIES.contains(&enum_lower.as_str())
                    && self.host.globals.contains_key(&lower)
                    && !self.procs.contains_key(&lower)
                {
                    return Ok(self.name_ref(name, called));
                }
                if let Some((alias, n)) = self.peer_member(module, &lower) {
                    return Ok(if n.is_function && !called && !n.property {
                        format!("{alias}.{}()", n.ras)
                    } else {
                        format!("{alias}.{}", n.ras)
                    });
                }
            }
        }
        let receiver = match obj {
            Some(o) => Some(self.expr(o)?.0),
            None => match self.with_stack.last() {
                Some(w) => Some(w.clone()),
                None => {
                    return Err(ras_i18n::trf!(
                        "With の外の .{name} には対応していません",
                        ".{name} outside With is not supported"
                    ))
                }
            },
        };
        let receiver = receiver.unwrap_or_default();
        // A variable of a class, of a form or of a sheet of the project (or the object of a
        // `With` of one): its members keep the names they are declared with.
        let typed = match obj {
            Some(o) => self.var_of(o).map(|v| v.ty),
            None => self.with_types.get(&receiver).cloned(),
        };
        if let Some(ty) = typed {
            let var = VarInfo {
                name: receiver.clone(),
                ty,
            };
            let peers = self.peers;
            let declared = peers.iter().find_map(|p| {
                if (p.form || p.document) && p.vba_name.eq_ignore_ascii_case(&var.ty) {
                    return p
                        .names
                        .iter()
                        .find(|n| n.vba.to_lowercase() == lower)
                        .map(|n| n.ras.clone());
                }
                p.names
                    .iter()
                    .find(|n| n.class && n.ras == var.ty)
                    .and_then(|n| {
                        n.members
                            .iter()
                            .find(|m| m.trim_end_matches("()").to_lowercase() == lower)
                    })
                    .cloned()
            });
            if let Some(member) = declared {
                // (A function of a class read without arguments is a call.)
                let member = if called {
                    member.trim_end_matches("()").to_string()
                } else {
                    member
                };
                return Ok(format!("{receiver}.{member}"));
            }
        }
        if Some(&receiver) == self.self_ref().as_ref() {
            if let Some(c) = self.controls.get(&lower) {
                return Ok(format!("this.{c}"));
            }
            if let Some(p) = self.procs.get(&lower).cloned() {
                // Private procedures are called directly; exported ones are members of the form.
                let form = !matches!(self.target, Target::Standard);
                let class = matches!(self.target, Target::Class { .. });
                let base = if (p.exported && form) || class {
                    format!("this.{}", p.name)
                } else {
                    p.name.clone()
                };
                return Ok(
                    if called || !p.is_function || (p.property && p.params == 0) {
                        base
                    } else {
                        format!("{base}()")
                    },
                );
            }
            if let Some(v) = self.module_vars.get(&lower) {
                return Ok(if self.fields.contains(&lower) {
                    format!("this.{}", v.name)
                } else {
                    v.name.clone()
                });
            }
        }
        if self.in_catch && receiver == "err" {
            match lower.as_str() {
                "number" => return Ok("e.code".into()),
                "description" => return Ok("e.description".into()),
                "source" => return Ok("e.source".into()),
                _ => {}
            }
        }
        let wrapped = if receiver.chars().all(|c| {
            c.is_alphanumeric()
                || c == '_'
                || c == '.'
                || c == '('
                || c == ')'
                || c == '['
                || c == ']'
                || c == '"'
                || c == ','
                || c == ' '
        }) && !receiver.starts_with('(')
        {
            receiver
        } else {
            format!("({receiver})")
        };
        Ok(format!("{wrapped}.{}", names::js_name(name)))
    }

    /// A function of the module the VBA run as it is has ([`PRINT_MODULE`]), imported.
    pub(super) fn support(&mut self, name: &str) -> String {
        self.imports
            .entry(PRINT_MODULE.to_string())
            .or_default()
            .insert(name.to_string());
        name.to_string()
    }

    /// The arguments of a string function of VBA under `Option Compare Text` with the compare
    /// given (`vbTextCompare`), when the call leaves it out.
    fn text_compare_args(&self, callee: &Expr, args: &[Arg]) -> Option<Vec<Arg>> {
        let Expr::Ident(name, _) = callee else {
            return None;
        };
        let lower = name.to_lowercase();
        let lower = lower.strip_prefix("vba.").unwrap_or(&lower);
        if !self.compare_text
            || self.locals.contains_key(lower)
            || self.procs.contains_key(lower)
            || args.iter().any(|a| a.name.is_some() || a.value.is_none())
        {
            return None;
        }
        let num = |n: &str| Expr::Num(n.to_string(), false);
        // What comes before the compare, by the number of arguments given.
        let fill: Vec<Expr> = match (lower, args.len()) {
            ("instr", 2) => {
                let mut v = vec![num("1")];
                v.extend(args.iter().map(|a| a.value.clone().unwrap()));
                v
            }
            ("instr", 3)
            | ("instrrev", 3)
            | ("strcomp", 2)
            | ("replace", 5)
            | ("split", 3)
            | ("filter", 3) => args.iter().map(|a| a.value.clone().unwrap()).collect(),
            ("instrrev", 2) => {
                let mut v: Vec<Expr> = args.iter().map(|a| a.value.clone().unwrap()).collect();
                v.push(Expr::Unary("-", Box::new(num("1"))));
                v
            }
            ("replace", 3) | ("replace", 4) => {
                let mut v: Vec<Expr> = args.iter().map(|a| a.value.clone().unwrap()).collect();
                if v.len() == 3 {
                    v.push(num("1"));
                }
                v.push(Expr::Unary("-", Box::new(num("1"))));
                v
            }
            ("split", 1) | ("split", 2) => {
                let mut v: Vec<Expr> = args.iter().map(|a| a.value.clone().unwrap()).collect();
                if v.len() == 1 {
                    v.push(Expr::Str(" ".into()));
                }
                v.push(Expr::Unary("-", Box::new(num("1"))));
                v
            }
            ("filter", 2) => {
                let mut v: Vec<Expr> = args.iter().map(|a| a.value.clone().unwrap()).collect();
                v.push(Expr::Bool(true));
                v
            }
            _ => return None,
        };
        let mut out: Vec<Arg> = fill
            .into_iter()
            .map(|v| Arg {
                name: None,
                value: Some(v),
            })
            .collect();
        out.push(Arg {
            name: None,
            value: Some(Expr::Ident("vbTextCompare".into(), None)),
        });
        Some(out)
    }

    pub(super) fn call(&mut self, callee: &Expr, args: &[Arg]) -> Result<String, String> {
        if let Some(with) = self.text_compare_args(callee, args) {
            return self.call(callee, &with);
        }
        // Run as it is: `Error(n)`, the message of the error `n`.
        if let (
            true,
            Expr::Ident(name, _),
            [Arg {
                name: None,
                value: Some(n),
            }],
        ) = (self.run, callee, args)
        {
            if name.eq_ignore_ascii_case("error") && !self.procs.contains_key("error") {
                let f = self.support("vbaError");
                let n = self.value_expr(n)?.0;
                return Ok(format!("{f}({n})"));
            }
        }
        // `Array(…)` in a module with `Option Base 1` starts at 1 (a function of the file).
        if let (true, Expr::Ident(name, _), Target::Standard) =
            (self.option_base, callee, self.target)
        {
            let lower = name.to_lowercase();
            if (lower == "array" || lower == "vba.array")
                && !self.locals.contains_key(&lower)
                && !self.procs.contains_key(&lower)
                && args.iter().all(|a| a.name.is_none() && a.value.is_some())
            {
                let mut items = Vec::new();
                for a in args {
                    items.push(self.value_expr(a.value.as_ref().unwrap())?.0);
                }
                let helper = match &self.base1_array {
                    Some(h) => h.clone(),
                    None => {
                        let h = self.fresh("arrayBase1");
                        self.base1_array = Some(h.clone());
                        h
                    }
                };
                return Ok(format!("{helper}({})", items.join(", ")));
            }
        }
        // An array field of a `Type` that is a `struct`: `x.ax(1)` → `x.ax[1]`.
        if let Expr::Member(Some(obj), field) = callee {
            let found = self.var_of(obj).and_then(|v| {
                self.struct_arrays
                    .get(&v.ty.to_lowercase())
                    .and_then(|a| a.get(&field.to_lowercase()))
                    .cloned()
            });
            if let Some((name, _)) = found {
                if !args.is_empty() && args.iter().all(|a| a.name.is_none() && a.value.is_some()) {
                    let mut subscripts = Vec::new();
                    for a in args {
                        subscripts.push(self.value_expr(a.value.as_ref().unwrap())?.0);
                    }
                    let base = self.expr(obj)?.0;
                    return Ok(format!("{base}.{name}[{}]", subscripts.join("][")));
                }
            }
        }
        // Arrays: `a(i)` → `a[i]`, `a(i, j)` → `a[i][j]`.
        if let Expr::Ident(name, _) = callee {
            let lower = name.to_lowercase();
            let var = self
                .locals
                .get(&lower)
                .or_else(|| self.module_vars.get(&lower))
                .cloned();
            if let Some(v) = var {
                let subscripted = v.indexable()
                    || v.ty == "object"
                    || v.ty.ends_with(".Dictionary")
                    || v.ty.ends_with(".Collection");
                if subscripted
                    && !args.is_empty()
                    && args.iter().all(|a| a.name.is_none() && a.value.is_some())
                {
                    let mut subscripts = Vec::new();
                    for a in args {
                        subscripts.push(self.value_expr(a.value.as_ref().unwrap())?.0);
                    }
                    // An array of RAS (`xs[i][j]`); anything else — an array in a Variant, a
                    // Dictionary, a Collection — takes its subscripts as VBA does (`v[i, j]`).
                    let base = self.name_ref(name, false);
                    return Ok(if v.ty.ends_with("[]") {
                        format!("{base}[{}]", subscripts.join("]["))
                    } else {
                        format!("{base}[{}]", subscripts.join(", "))
                    });
                }
            }
        }
        // `Names(1)` where `Names` takes no argument: a subscript of what it returns.
        if let Expr::Ident(name, _) = callee {
            let lower = name.to_lowercase();
            let own = (!self.locals.contains_key(&lower))
                .then(|| self.procs.get(&lower).cloned())
                .flatten();
            if let Some(p) = own {
                if p.params == 0
                    && p.is_function
                    && !args.is_empty()
                    && args.iter().all(|a| a.name.is_none() && a.value.is_some())
                {
                    let mut subscripts = Vec::new();
                    for a in args {
                        subscripts.push(self.value_expr(a.value.as_ref().unwrap())?.0);
                    }
                    let base = self.name_ref(name, false);
                    return Ok(format!("{base}[{}]", subscripts.join(", ")));
                }
            }
        }
        // The functions of the files opened by number that RAS writes differently.
        if let Expr::Ident(name, _) = callee {
            let lower = name.to_lowercase();
            if !self.procs.contains_key(&lower) {
                let value = |cv: &mut Self, i: usize| -> Result<String, String> {
                    match args.get(i).and_then(|a| a.value.as_ref()) {
                        Some(v) => Ok(cv.value_expr(v)?.0),
                        None => Err(ras_i18n::trf!(
                            "{name} の引数がありません",
                            "{name} has no arguments"
                        )),
                    }
                };
                match lower.as_str() {
                    "input" if args.len() == 2 => {
                        let (count, n) = (value(self, 0)?, value(self, 1)?);
                        return Ok(format!("inputString({n}, {count})"));
                    }
                    "seek" if args.len() == 1 => return Ok(format!("seek({})", value(self, 0)?)),
                    "inputb" => {
                        return Err(ras_i18n::tr!(
                            "InputB には対応していません",
                            "InputB is not supported"
                        )
                        .into())
                    }
                    _ => {}
                }
            }
        }
        let f = match callee {
            Expr::Ident(name, _) => self.name_ref(name, true),
            Expr::Member(obj, name) => self.member(obj.as_deref(), name, true)?,
            other => self.expr(other)?.0,
        };
        // A procedure of the project: its parameters keep the names they are declared with.
        let peers = self.peers;
        let user_fn = match callee {
            Expr::Ident(name, _) => {
                let lower = name.to_lowercase();
                self.procs.contains_key(&lower)
                    || peers.iter().any(|p| {
                        !p.document
                            && !p.form
                            && p.names.iter().any(|n| n.vba.to_lowercase() == lower)
                    })
            }
            Expr::Member(Some(obj), name) => match &**obj {
                Expr::Ident(module, _) => peers.iter().any(|p| {
                    p.vba_name.eq_ignore_ascii_case(module)
                        && p.names.iter().any(|n| n.vba.eq_ignore_ascii_case(name))
                }),
                Expr::Me => self.procs.contains_key(&name.to_lowercase()),
                _ => false,
            },
            _ => false,
        };
        // Trailing omitted arguments are dropped.
        let mut n = args.len();
        while n > 0 && args[n - 1].value.is_none() {
            n -= 1;
        }
        // A control passed to a procedure of the project is the control itself, unless the
        // parameter is a number or a string (then its value, as VBA's default member gives).
        let own_types = match callee {
            Expr::Ident(name, _) => self
                .procs
                .get(&name.to_lowercase())
                .map(|p| p.param_types.clone()),
            _ => None,
        };
        let mut parts = Vec::new();
        for (i, a) in args[..n].iter().enumerate() {
            let v = match &a.value {
                Some(v) if user_fn && a.name.is_none() && self.is_control_ref(v) => {
                    let scalar = own_types
                        .as_ref()
                        .and_then(|types| types.get(i))
                        .is_some_and(|t| !Self::is_object_type(t) && t != "any");
                    if scalar {
                        self.value_expr(v)?.0
                    } else {
                        self.expr(v)?.0
                    }
                }
                Some(v) => self.value_expr(v)?.0,
                None => "undefined".into(),
            };
            match &a.name {
                Some(name) if user_fn => parts.push(format!("{}: {v}", Self::user_ident(name))),
                Some(name) => parts.push(format!("{}: {v}", names::js_name(name))),
                None => parts.push(v),
            }
        }
        Ok(format!("{f}({})", parts.join(", ")))
    }
}

/// A date literal of VBA (`1/2/2024`, `2024-01-02 10:30`, `Jan 2, 2024`, `10:30:00 PM`) as
/// calls of `dateSerial` / `timeSerial`. VBA reads `a/b/c` as month/day/year.
fn date_literal(text: &str) -> Option<String> {
    const MONTHS: [&str; 12] = [
        "jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec",
    ];
    let lower = text.trim().to_ascii_lowercase();
    let mut date: Option<(u32, u32, u32)> = None;
    let mut time: Option<(u32, u32, u32)> = None;
    let mut pm: Option<bool> = None;
    let mut numbers: Vec<u32> = Vec::new();
    let mut month: Option<u32> = None;
    for word in lower.split([' ', ',']).filter(|w| !w.is_empty()) {
        if word == "am" || word == "pm" {
            pm = Some(word == "pm");
        } else if word.contains(':') {
            let mut parts = word.split(':').map(|p| p.parse::<u32>().ok());
            let h = parts.next()??;
            let m = parts.next().unwrap_or(Some(0))?;
            let s = parts.next().unwrap_or(Some(0))?;
            time = Some((h, m, s));
        } else if word.contains(['/', '-']) {
            let parts: Vec<&str> = word.split(['/', '-']).collect();
            let n = |i: usize| parts.get(i).and_then(|p| p.parse::<u32>().ok());
            let named = |i: usize| {
                parts
                    .get(i)
                    .and_then(|p| MONTHS.iter().position(|m| p.starts_with(m)))
                    .map(|m| m as u32 + 1)
            };
            date = Some(match parts.len() {
                // `2024-01-02`: year first.
                3 if parts[0].len() == 4 => (n(0)?, n(1)?, n(2)?),
                // `2-Jan-2024`
                3 if named(1).is_some() => (n(2)?, named(1)?, n(0)?),
                3 => (n(2)?, n(0)?, n(1)?),
                _ => return None,
            });
        } else if let Some(m) = MONTHS.iter().position(|m| word.starts_with(m)) {
            month = Some(m as u32 + 1);
        } else {
            numbers.push(word.parse().ok()?);
        }
    }
    if let (Some(m), [a, b]) = (month, numbers.as_slice()) {
        // `Jan 2, 2024` / `2 Jan 2024`
        date = Some((*b, m, *a));
    } else if month.is_some() || !numbers.is_empty() {
        return None;
    }
    if let Some((y, m, d)) = &mut date {
        if !(1..=12).contains(m) || !(1..=31).contains(d) {
            return None;
        }
        // Two digits: 0–29 are 2000–2029, 30–99 are 1930–1999.
        if *y < 30 {
            *y += 2000;
        } else if *y < 100 {
            *y += 1900;
        }
    }
    if let (Some((h, _, _)), Some(pm)) = (&mut time, pm) {
        if *h > 12 {
            return None;
        }
        *h = *h % 12 + if pm { 12 } else { 0 };
    }
    let date = date.map(|(y, m, d)| format!("dateSerial({y}, {m}, {d})"));
    let time = time.map(|(h, m, s)| format!("timeSerial({h}, {m}, {s})"));
    match (date, time) {
        (Some(d), Some(t)) => Some(format!("({d} + {t})")),
        (Some(d), None) => Some(d),
        (None, Some(t)) => Some(t),
        (None, None) => None,
    }
}
