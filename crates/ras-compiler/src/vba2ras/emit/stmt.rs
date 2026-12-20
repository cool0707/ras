//! Statements, and the try statements `restructure` made.

use super::*;

impl Emitter<'_> {
    pub(super) fn block(&mut self, stmts: &[Stmt]) {
        let mut i = 0;
        while i < stmts.len() {
            let s = &stmts[i];
            if s.blank_before && i > 0 {
                self.blank();
            }
            // `Fn = x` followed by `Exit Function` (or the end): `return x;`
            if let (
                Some((fname, _)),
                StmtKind::Assign {
                    target: Expr::Ident(n, _),
                    value,
                    set,
                },
            ) = (self.result.clone(), &s.kind)
            {
                if n.to_lowercase() == fname && !self.locals.contains_key(&fname) {
                    let next_exit = stmts.get(i + 1).is_some_and(|n| matches!(&n.kind, StmtKind::Exit(w) if w == "function" || w == "property"));
                    let last = i + 1 == stmts.len() && self.indent == self.base_indent + 1;
                    if next_exit || last {
                        match self.assigned_value(value, *set, self.result_type.clone().as_deref())
                        {
                            Ok(v) => self.line(format!("return {v};{}", self.trailing(s))),
                            Err(reason) => self.todo(s.line, s.line, &reason),
                        }
                        i += if next_exit { 2 } else { 1 };
                        continue;
                    }
                }
            }
            self.stmt(s);
            i += 1;
        }
    }

    pub(super) fn stmt(&mut self, s: &Stmt) {
        self.vba_at(s.line);
        if self.try_stmt(s) {
            return;
        }
        let tail = self.trailing(s);
        // Leaving the procedure from a handler clears `Err` (run as it is).
        if self.run
            && matches!(&s.kind, StmtKind::Exit(w) if w == "sub" || w == "function" || w == "property")
        {
            if self.in_catch {
                self.line("err.clear();");
            } else if let Some(handling) = self.machine_handling.clone() {
                self.line(format!("if ({handling}) {{"));
                self.line("    err.clear();");
                self.line("}");
            }
        }
        match &s.kind {
            StmtKind::Nothing => {
                if let Some(c) = &s.comment {
                    self.comment(c);
                }
            }
            StmtKind::Todo(reason) => self.todo(s.line, s.line, reason),
            StmtKind::GoTo(_) => self.todo(
                s.line,
                s.line,
                ras_i18n::tr!("この GoTo には対応していません（ブロックの中へ、または別のブロックへ飛びます）", "this GoTo is not supported (it jumps into a block, or to another block)"),
            ),
            StmtKind::Break(label) => {
                self.line(format!("break to{};{tail}", Self::user_ident(label)));
            }
            StmtKind::Continue(Some(label)) => {
                self.line(format!("continue again{};{tail}", Self::user_ident(label)));
            }
            StmtKind::Continue(None) => match self.loops.last() {
                Some(LoopCtx {
                    label: Some(label),
                    pseudo: 1..,
                    ..
                }) => self.line(format!("continue {label};{tail}")),
                _ => self.line(format!("continue;{tail}")),
            },
            StmtKind::File { func, args, result } => {
                match self.file_stmt(func, args, result.as_ref()) {
                    Ok(text) => self.line(format!("{text};{tail}")),
                    Err(reason) => self.todo(s.line, s.line, &reason),
                }
            }
            StmtKind::Dim { vars, .. } => {
                // `Static` variables are declared at module level (see `procedure`).
                let vars: Vec<VarDecl> = vars
                    .iter()
                    .filter(|v| !self.statics.contains(&v.name.to_lowercase()))
                    .cloned()
                    .collect();
                if vars.is_empty() {
                    if let Some(c) = &s.comment {
                        self.comment(c);
                    }
                } else {
                    self.var_decls(&vars, s);
                }
            }
            StmtKind::Const(_) if self.machine => {
                if let Some(c) = &s.comment {
                    self.comment(c);
                }
            }
            StmtKind::Const(vars) => self.const_decls(vars, s),
            StmtKind::ReDim { preserve, vars } => {
                let func = if *preserve { "redimPreserve" } else { "redim" };
                for (target, dims) in vars {
                    let text = self
                        .lvalue(target)
                        .and_then(|t| Ok(format!("{func}({t}, {});", self.bounds(dims)?)));
                    match text {
                        Ok(text) => self.line(format!("{text}{tail}")),
                        Err(reason) => self.todo(s.line, s.line, &reason),
                    }
                }
            }
            StmtKind::Erase(vars) => {
                for v in vars {
                    match self.lvalue(v) {
                        Ok(t) => self.line(format!("erase({t});{tail}")),
                        Err(reason) => self.todo(s.line, s.line, &reason),
                    }
                }
            }
            StmtKind::Assign { target, value, set } => match self.assign(target, value, *set) {
                Ok(text) => self.line(format!("{text};{tail}")),
                Err(reason) => self.todo(s.line, s.line, &reason),
            },
            StmtKind::DebugPrint { items, newline } => match self.debug_print(items, *newline) {
                Ok(text) => self.line(format!("{text};{tail}")),
                Err(reason) => self.todo(s.line, s.line, &reason),
            },
            StmtKind::Call(e) => match self.call_stmt(e) {
                Ok(text) => self.line(format!("{text};{tail}")),
                Err(reason) => self.todo(s.line, s.line, &reason),
            },
            StmtKind::If { arms, els } => {
                for (i, (cond, body)) in arms.iter().enumerate() {
                    let c = match self.cond(cond) {
                        Ok(c) => c,
                        Err(reason) => {
                            self.todo(s.line, s.line, &reason);
                            "false".into()
                        }
                    };
                    if i == 0 {
                        self.line(format!("if ({c}) {{{tail}"));
                    } else {
                        self.out_close_open(&format!("}} else if ({c}) {{"));
                    }
                    self.indent += 1;
                    self.block(body);
                    self.indent -= 1;
                }
                if let Some(els) = els {
                    self.out_close_open("} else {");
                    self.indent += 1;
                    self.block(els);
                    self.indent -= 1;
                }
                self.line("}");
            }
            StmtKind::Select {
                subject,
                cases,
                els,
            } => self.select(s, subject, cases, els.as_deref()),
            StmtKind::For {
                var,
                from,
                to,
                step,
                body,
            } => {
                let declared = matches!(var, Expr::Ident(n, _) if self.locals.contains_key(&n.to_lowercase()) || self.module_vars.contains_key(&n.to_lowercase()));
                let r = self
                    .for_head(var, from, to, step.as_ref(), declared)
                    .map(|(init, cond, next)| format!("for ({init}; {cond}; {next})"));
                for (name, value) in std::mem::take(&mut self.for_temps) {
                    self.line(format!("const {name}: any = {value};"));
                }
                match r {
                    Ok(head) => {
                        let label = self.enter_loop(body, true);
                        self.line(format!("{label}{head} {{{tail}"));
                        self.indent += 1;
                        self.loop_flags.push(None);
                        self.block(body);
                        self.loop_flags.pop();
                        self.indent -= 1;
                        self.line("}");
                        self.loops.pop();
                    }
                    Err(reason) => self.todo_block(s, &reason, body),
                }
            }
            StmtKind::ForEach { var, coll, body } => match self.expr(coll) {
                Ok((c, _)) => {
                    // (Over a typed array as VBA's `For Each` goes, whatever its bounds:
                    // `for...of` on an array of RAS counts from 0.)
                    let c = if self.var_of(coll).is_some_and(|v| v.ty.ends_with("[]")) {
                        format!("({c} as any)")
                    } else {
                        c
                    };
                    let name = Self::user_ident(var);
                    // The variable of the loop is a variable of the procedure (`Dim`): the
                    // code after the loop reads it. It holds the element the loop was left
                    // at (`Exit For`), and an object variable is Nothing after the last one.
                    let declared = self
                        .locals
                        .get(&var.to_lowercase())
                        .or_else(|| self.module_vars.get(&var.to_lowercase()))
                        .cloned();
                    if let Some(outer) = declared {
                        let target = self.name_ref(var, false);
                        let mut item = format!("{name}Item");
                        while self.locals.contains_key(&item.to_lowercase())
                            || self.module_vars.contains_key(&item.to_lowercase())
                        {
                            item.push('_');
                        }
                        let object = Self::is_object_type(&outer.ty);
                        let mut leaves = false;
                        fn exits(stmts: &[Stmt], found: &mut bool) {
                            for s in stmts {
                                match &s.kind {
                                    StmtKind::Exit(w) if w == "for" => *found = true,
                                    StmtKind::If { arms, els } => {
                                        arms.iter().for_each(|(_, b)| exits(b, found));
                                        if let Some(e) = els {
                                            exits(e, found);
                                        }
                                    }
                                    StmtKind::Select { cases, els, .. } => {
                                        cases.iter().for_each(|(_, b)| exits(b, found));
                                        if let Some(e) = els {
                                            exits(e, found);
                                        }
                                    }
                                    StmtKind::Do { body, .. } | StmtKind::With { body, .. } => {
                                        exits(body, found)
                                    }
                                    _ => {}
                                }
                            }
                        }
                        exits(body, &mut leaves);
                        let flag = (object && leaves).then(|| format!("{name}Left"));
                        if let Some(flag) = &flag {
                            self.line(format!("let {flag} = false;"));
                        }
                        let label = self.enter_loop(body, true);
                        self.line(format!("{label}for (const {item} of {c}) {{{tail}"));
                        self.indent += 1;
                        self.line(format!("{target} = {item};"));
                        self.loop_flags.push(flag.clone());
                        self.block(body);
                        self.loop_flags.pop();
                        self.indent -= 1;
                        self.line("}");
                        self.loops.pop();
                        match (&flag, object) {
                            (Some(flag), _) => {
                                self.line(format!("if (!{flag}) {{"));
                                self.line(format!("    {target} = null;"));
                                self.line("}");
                            }
                            (None, true) => self.line(format!("{target} = null;")),
                            _ => {}
                        }
                    } else {
                        let saved = self.locals.insert(
                            var.to_lowercase(),
                            VarInfo {
                                name: name.clone(),
                                ty: "any".into(),
                            },
                        );
                        let label = self.enter_loop(body, true);
                        self.line(format!("{label}for (const {name} of {c}) {{{tail}"));
                        self.indent += 1;
                        self.loop_flags.push(None);
                        self.block(body);
                        self.loop_flags.pop();
                        self.indent -= 1;
                        self.line("}");
                        self.loops.pop();
                        if let Some(v) = saved {
                            self.locals.insert(var.to_lowercase(), v);
                        }
                    }
                }
                Err(reason) => self.todo_block(s, &reason, body),
            },
            StmtKind::Do { pre, post, body } => {
                let conds = (|| -> Result<(String, String), String> {
                    Ok((self.loop_cond(pre)?, self.loop_cond(post)?))
                })();
                match conds {
                    Err(reason) => self.todo_block(s, &reason, body),
                    Ok((before, after)) => {
                        let label = self.enter_loop(body, false);
                        if post.is_none() {
                            self.line(format!("{label}while ({before}) {{{tail}"));
                        } else if pre.is_none() {
                            self.line(format!("{label}do {{{tail}"));
                        } else {
                            // Conditions on both `Do` and `Loop`.
                            self.line(format!("{label}while ({before}) {{{tail}"));
                        }
                        self.indent += 1;
                        self.block(body);
                        if pre.is_some() && post.is_some() {
                            let stop = if after.starts_with('!') && !after.contains(' ') {
                                after[1..].to_string()
                            } else {
                                format!("!({after})")
                            };
                            self.line(format!("if ({stop}) {{"));
                            self.line("    break;");
                            self.line("}");
                        }
                        self.indent -= 1;
                        if post.is_some() && pre.is_none() {
                            self.line(format!("}} while ({after});"));
                        } else {
                            self.line("}");
                        }
                        self.loops.pop();
                    }
                }
            }
            StmtKind::With { obj, body } => match self.with_target(obj) {
                Ok((text, temp)) => {
                    if let Some(init) = temp {
                        self.line(format!("{init}{tail}"));
                    }
                    let class = match obj {
                        Expr::New(c) => Some(c.clone()),
                        _ => self.var_of(obj).map(|v| v.ty),
                    };
                    if let Some(c) = class {
                        self.with_types.insert(text.clone(), c);
                    }
                    self.with_stack.push(text.clone());
                    self.block(body);
                    self.with_stack.pop();
                    // (`With New C`: the object ends with the block, run as it is.)
                    if self.run && matches!(obj, Expr::New(_)) {
                        self.line(format!("vbaTerminate({text});"));
                    }
                }
                Err(reason) => self.todo_block(s, &reason, body),
            },
            StmtKind::Exit(what) => match what.as_str() {
                "sub" | "property" if self.result.is_none() => self.line(format!("return;{tail}")),
                "function" | "property" => {
                    let r = self.result.clone().map(|r| r.1).unwrap_or_default();
                    self.result_used = true;
                    self.line(format!("return {r};{tail}"));
                }
                "sub" => self.line(format!("return;{tail}")),
                "for" | "do" => {
                    // (The loop over a collection notes that it was left: its variable
                    // keeps the element.)
                    if let (true, Some(Some(flag))) =
                        (what == "for", self.loop_flags.last().cloned())
                    {
                        self.line(format!("{flag} = true;"));
                    }
                    // `Exit For` leaves the nearest `For`, across a `Do` or a block made of
                    // `GoTo` as well: by the label of the loop.
                    let is_for = what == "for";
                    let at = self.loops.iter().rposition(|l| l.is_for == is_for);
                    let label = at.and_then(|at| {
                        let l = &self.loops[at];
                        (at + 1 < self.loops.len() || l.pseudo > 0)
                            .then(|| l.label.clone())
                            .flatten()
                    });
                    match label {
                        Some(label) => self.line(format!("break {label};{tail}")),
                        None => self.line(format!("break;{tail}")),
                    }
                }
                _ => self.todo(s.line, s.line, ras_i18n::tr!("この Exit には対応していません", "this Exit is not supported")),
            },
            // A label nothing jumps to any more (line numbers included: `Erl`, also what RAS
            // writes) is dropped.
            StmtKind::Label(_) => {
                if let Some(c) = &s.comment {
                    self.comment(c);
                }
            }
            StmtKind::Stop => self.line(format!("debugger;{tail}")),
            StmtKind::GoSub(_) | StmtKind::Return | StmtKind::OnGoTo { .. } => self.todo(
                s.line,
                s.line,
                ras_i18n::tr!("GoSub / Return / On … GoTo には対応していません", "GoSub / Return / On … GoTo is not supported"),
            ),
            StmtKind::Resume(_) => self.todo(
                s.line,
                s.line,
                ras_i18n::tr!("この Resume には対応していません（try / catch に書き換えてください）", "this Resume is not supported (rewrite it with try / catch)"),
            ),
            StmtKind::OnErrorResumeNext
            | StmtKind::OnErrorGoTo0
            | StmtKind::OnErrorReset
            | StmtKind::OnErrorGoTo(_) => self
                .todo(
                    s.line,
                    s.line,
                    ras_i18n::tr!("この位置の On Error には対応していません（try / catch に書き換えてください）", "On Error at this position is not supported (rewrite it with try / catch)"),
                ),
        }
    }

    /// The blocks and loops made of `GoTo` open inside the loop being emitted.
    fn pseudo(&mut self, by: isize) {
        if let Some(top) = self.loops.last_mut() {
            top.pseudo = top.pseudo.saturating_add_signed(by);
        }
    }

    /// Starts a loop of VBA: its label (`loop1: `) when a statement of its body leaves or
    /// continues it from inside another loop of the output; otherwise nothing.
    pub(super) fn enter_loop(&mut self, body: &[Stmt], is_for: bool) -> String {
        fn crossing(stmts: &[Stmt], is_for: bool, pseudo: bool, other: bool) -> bool {
            stmts.iter().any(|s| match &s.kind {
                StmtKind::Exit(w) => {
                    (pseudo || other) && (w == "for") == is_for && (w == "for" || w == "do")
                }
                StmtKind::Continue(None) => pseudo && !other,
                StmtKind::For { body, .. } | StmtKind::ForEach { body, .. } => {
                    !is_for && crossing(body, is_for, pseudo, true)
                }
                StmtKind::Do { body, .. } => is_for && crossing(body, is_for, pseudo, true),
                StmtKind::With {
                    obj: Expr::Ident(marker, None),
                    body,
                } if marker.starts_with(BLOCK) || marker.starts_with(LOOP) => {
                    crossing(body, is_for, true, other)
                }
                StmtKind::With { body, .. } => crossing(body, is_for, pseudo, other),
                StmtKind::If { arms, els } => {
                    arms.iter().any(|(_, b)| crossing(b, is_for, pseudo, other))
                        || els
                            .as_ref()
                            .is_some_and(|b| crossing(b, is_for, pseudo, other))
                }
                StmtKind::Select { cases, els, .. } => {
                    cases
                        .iter()
                        .any(|(_, b)| crossing(b, is_for, pseudo, other))
                        || els
                            .as_ref()
                            .is_some_and(|b| crossing(b, is_for, pseudo, other))
                }
                _ => false,
            })
        }
        let label = crossing(body, is_for, false, false).then(|| {
            self.loop_n += 1;
            format!("loop{}", self.loop_n)
        });
        let prefix = label.as_ref().map(|l| format!("{l}: ")).unwrap_or_default();
        self.loops.push(LoopCtx {
            is_for,
            label,
            pseudo: 0,
        });
        prefix
    }

    /// The condition of `Do While c` / `Loop Until c` as the loop goes on (`true` without).
    pub(super) fn loop_cond(&mut self, c: &Option<(bool, Expr)>) -> Result<String, String> {
        match c {
            None => Ok("true".into()),
            Some((false, e)) => self.cond(e),
            Some((true, e)) => {
                let (t, p) = self.cond_expr(e)?;
                Ok(if p >= prec::UNARY {
                    format!("!{t}")
                } else {
                    format!("!({t})")
                })
            }
        }
    }

    /// `For v = from To to Step step`: what starts it (`v = 1`), the condition it goes on
    /// with (`v <= n`) and its step (`v++`).
    pub(super) fn for_head(
        &mut self,
        var: &Expr,
        from: &Expr,
        to: &Expr,
        step: Option<&Expr>,
        declared: bool,
    ) -> Result<(String, String, String), String> {
        let v = self.lvalue(var)?;
        let (f, _) = self.expr(from)?;
        let (t, _) = self.expr(to)?;
        // Run as it is: VBA evaluates the end and the step once, before the loop (the body may
        // change what they are made of).
        let literal = |e: &Expr| {
            matches!(e, Expr::Num(..))
                || matches!(e, Expr::Unary("-", x) if matches!(**x, Expr::Num(..)))
        };
        let t = if self.run && !literal(to) {
            self.for_n += 1;
            let name = format!("forTo{}", self.for_n);
            self.for_temps.push((name.clone(), t));
            name
        } else {
            t
        };
        let step_temp = match step {
            Some(st) if self.run && !literal(st) => {
                let (sv, _) = self.expr(st)?;
                let name = format!("forStep{}", self.for_n.max(1));
                self.for_n += 1;
                self.for_temps.push((name.clone(), sv));
                Some(name)
            }
            _ => None,
        };
        if let Some(sv) = step_temp {
            return Ok((
                init(&v, &f, declared),
                format!("({sv} >= 0 && {v} <= {t}) || ({sv} < 0 && {v} >= {t})"),
                format!("{v} += {sv}"),
            ));
        }
        fn init(v: &str, f: &str, declared: bool) -> String {
            if declared {
                format!("{v} = {f}")
            } else {
                format!("let {v} = {f}")
            }
        }
        let init = if declared {
            format!("{v} = {f}")
        } else {
            format!("let {v} = {f}")
        };
        Ok(match step {
            None => (init, format!("{v} <= {t}"), format!("{v}++")),
            Some(st) => {
                let negative = matches!(st, Expr::Unary("-", _));
                let (sv, _) = self.expr(st)?;
                match (negative, sv.as_str()) {
                    (true, "-1") => (init, format!("{v} >= {t}"), format!("{v}--")),
                    (true, _) => (init, format!("{v} >= {t}"), format!("{v} += {sv}")),
                    (false, "1") => (init, format!("{v} <= {t}"), format!("{v}++")),
                    (false, _) if matches!(st, Expr::Num(..)) => {
                        (init, format!("{v} <= {t}"), format!("{v} += {sv}"))
                    }
                    // The sign of the step decides the direction at run time.
                    _ => {
                        let sv = self.operand(st, prec::REL)?;
                        (
                            init,
                            format!("({sv} >= 0 && {v} <= {t}) || ({sv} < 0 && {v} >= {t})"),
                            format!("{v} += {sv}"),
                        )
                    }
                }
            }
        })
    }

    /// Replaces the `{` line just closed: `} else {`.
    pub(super) fn out_close_open(&mut self, text: &str) {
        self.line(text);
    }

    pub(super) fn todo_block(&mut self, s: &Stmt, reason: &str, body: &[Stmt]) {
        self.todo(s.line, s.line, reason);
        self.line("{");
        self.indent += 1;
        self.block(body);
        self.indent -= 1;
        self.line("}");
    }

    /// The selector of `Select Case` as the conditions name it, and what gives a temporary
    /// its value (`sel1 = …`): a selector with side effects or a cost is evaluated once.
    pub(super) fn select_subject(
        &mut self,
        subject: &Expr,
    ) -> Result<(String, Option<String>), String> {
        let subj = self.value_expr(subject)?;
        let simple = matches!(subject, Expr::Ident(..) | Expr::Me)
            || matches!(subject, Expr::Member(Some(o), _) if matches!(**o, Expr::Ident(..) | Expr::Me));
        if simple {
            return Ok((subj.0, None));
        }
        self.with_n += 1;
        let name = format!("sel{}", self.with_n);
        Ok((name.clone(), Some(format!("{name} = {}", subj.0))))
    }

    /// The condition of a `Case`: its items joined with `||`.
    pub(super) fn case_cond(&mut self, s: &Stmt, subj_text: &str, items: &[CaseItem]) -> String {
        let wrap = |t: &str, p: u8| {
            if p > prec::REL {
                t.to_string()
            } else {
                format!("({t})")
            }
        };
        let mut conds = Vec::new();
        for item in items {
            // `Option Compare Text` (run as it is): strings compare as text.
            if self.compare_text {
                let f = self.support("vbaTextCompare");
                let c = match item {
                    CaseItem::Value(v) => self
                        .value_expr(v)
                        .map(|(t, _)| format!("{f}({subj_text}, {t}) == 0")),
                    CaseItem::Range(a, b) => self.value_expr(a).and_then(|(a, _)| {
                        self.value_expr(b).map(|(b, _)| {
                            format!("({f}({subj_text}, {a}) >= 0 && {f}({subj_text}, {b}) <= 0)")
                        })
                    }),
                    CaseItem::Is(op, v) => {
                        let op = match op.as_str() {
                            "=" => "==",
                            "<>" => "!=",
                            other => other,
                        }
                        .to_string();
                        self.value_expr(v)
                            .map(|(t, _)| format!("{f}({subj_text}, {t}) {op} 0"))
                    }
                };
                match c {
                    Ok(c) => conds.push(c),
                    Err(reason) => {
                        self.todo(s.line, s.line, &reason);
                        conds.push("false".into());
                    }
                }
                continue;
            }
            let c = match item {
                CaseItem::Value(v) => self
                    .expr(v)
                    .map(|(t, p)| format!("{subj_text} == {}", wrap(&t, p))),
                CaseItem::Range(a, b) => self.expr(a).and_then(|(a, ap)| {
                    self.expr(b).map(|(b, bp)| {
                        format!(
                            "{subj_text} >= {} && {subj_text} <= {}",
                            wrap(&a, ap),
                            wrap(&b, bp)
                        )
                    })
                }),
                CaseItem::Is(op, v) => {
                    let op = match op.as_str() {
                        "=" => "==",
                        "<>" => "!=",
                        other => other,
                    };
                    let op = op.to_string();
                    self.expr(v)
                        .map(|(t, p)| format!("{subj_text} {op} {}", wrap(&t, p)))
                }
            };
            match c {
                Ok(c) => conds.push(if items.len() > 1 && matches!(item, CaseItem::Range(..)) {
                    format!("({c})")
                } else {
                    c
                }),
                Err(reason) => {
                    self.todo(s.line, s.line, &reason);
                    conds.push("false".into());
                }
            }
        }
        conds.join(" || ")
    }

    pub(super) fn select(
        &mut self,
        s: &Stmt,
        subject: &Expr,
        cases: &[(Vec<CaseItem>, Vec<Stmt>)],
        els: Option<&[Stmt]>,
    ) {
        let tail = self.trailing(s);
        let subj_text = match self.select_subject(subject) {
            Ok((text, init)) => {
                if let Some(init) = init {
                    // (`Select Case Empty`: a constant that is `null` says its type.)
                    let init = match init.strip_suffix(" = null") {
                        Some(name) => format!("{name}: any = null"),
                        None => init,
                    };
                    self.line(format!("const {init};"));
                }
                text
            }
            Err(reason) => {
                self.todo(s.line, s.line, &reason);
                return;
            }
        };
        let mut first = true;
        for (items, body) in cases {
            let cond = self.case_cond(s, &subj_text, items);
            if first {
                self.line(format!("if ({cond}) {{{tail}"));
                first = false;
            } else {
                self.line(format!("}} else if ({cond}) {{"));
            }
            self.indent += 1;
            self.block(body);
            self.indent -= 1;
        }
        let els = els.filter(|e| {
            e.iter()
                .any(|s| !matches!(s.kind, StmtKind::Nothing) || s.comment.is_some())
        });
        if let Some(els) = els {
            if first {
                self.line("{");
            } else {
                self.line("} else {");
            }
            self.indent += 1;
            self.block(els);
            self.indent -= 1;
            self.line("}");
        } else if !first {
            self.line("}");
        }
    }

    pub(super) fn with_target(&mut self, obj: &Expr) -> Result<(String, Option<String>), String> {
        let (text, _) = self.expr(obj)?;
        // A path without calls is repeated as written; anything else is evaluated once.
        let pure = text
            .chars()
            .all(|c| c.is_alphanumeric() || c == '_' || c == '.');
        if pure {
            return Ok((text, None));
        }
        self.with_n += 1;
        let name = format!("w{}", self.with_n);
        Ok((name.clone(), Some(format!("const {name} = {text};"))))
    }

    pub(super) fn assign(
        &mut self,
        target: &Expr,
        value: &Expr,
        set: bool,
    ) -> Result<String, String> {
        // Run as it is: the object a local of its own lets go of (`Set x = Nothing`, or another
        // `New`) ends (`Class_Terminate`), after the new one is made, as in VBA.
        if let (true, Expr::Ident(n, _), Expr::New(_) | Expr::Nothing) = (set, target, value) {
            if self.owned.contains(&n.to_lowercase()) {
                let t = self.lvalue(target)?;
                let v = match value {
                    Expr::Nothing => "null".to_string(),
                    _ => self.expr(value)?.0,
                };
                return Ok(format!("{t} = vbaTerminate({t}, {v})"));
            }
        }
        if let (Some((fname, result)), Expr::Ident(n, _)) = (self.result.clone(), target) {
            if n.to_lowercase() == fname && !self.locals.contains_key(&fname) {
                self.result_used = true;
                let v = self.assigned_value(value, set, self.result_type.clone().as_deref())?;
                return Ok(format!("{result} = {v}"));
            }
        }
        // `Mid(s, start, length) = x`: the characters of `s` from `start` become those of `x`
        // (as many as `length`, as `x` has and as `s` has room for).
        if let Expr::Call(callee, args) = target {
            let mid = matches!(&**callee, Expr::Ident(n, _)
                if n.eq_ignore_ascii_case("Mid") && self.var_of(callee).is_none() && !self.procs.contains_key("mid"));
            if let (true, [text, start, rest @ ..]) = (mid, args.as_slice()) {
                if let (Some(text), Some(start), true) =
                    (&text.value, &start.value, rest.len() <= 1)
                {
                    let s = self.lvalue(text)?;
                    let start = self.operand(start, prec::MUL)?;
                    let mut piece = self.value_expr(value)?.0;
                    if let Some(length) = rest.first().and_then(|a| a.value.as_ref()) {
                        piece = format!("left({piece}, {})", self.value_expr(length)?.0);
                    }
                    return Ok(format!("{s} = left(left({s}, {start} - 1) + {piece} + mid({s}, {start} + len({piece})), len({s}))"));
                }
            }
        }
        let mut t = self.lvalue(target)?;
        // `ws.Cells(1, 2) = x`, `Range("A1") = x`: the default member of the Range.
        // (`lst.Selected(i) = True` is an assignment to a property with arguments.)
        if self.is_range_call(target) {
            t.push_str(".value");
        }
        // VBA's True is -1 when it is stored in a number (`Cancel = True` in QueryClose).
        if let (Some(var), Expr::Bool(b)) = (self.var_of(target), value) {
            if var.is_numeric() {
                return Ok(format!("{t} = {}", if *b { "-1" } else { "0" }));
            }
        }
        // (A property takes its value as VBA's `=` gives it.)
        let target_type = match target {
            Expr::Member(..) => Some("string".to_string()),
            _ => self.var_of(target).map(|v| v.ty),
        };
        let v = self.assigned_value(value, set, target_type.as_deref())?;
        Ok(format!("{t} = {v}"))
    }

    /// `Cells(1, 2)`, `ws.Range("A1")`, `c.Offset(1, 0)`: a call that returns a Range.
    pub(super) fn is_range_call(&self, e: &Expr) -> bool {
        let Expr::Call(callee, _) = e else {
            return false;
        };
        let member = match &**callee {
            // (Not an array field of a `struct`: `g.cells(3, 1)` of a `Type` with `cells(…)`.)
            Expr::Member(Some(obj), name)
                if self.var_of(obj).is_some_and(|v| {
                    self.struct_arrays
                        .get(&v.ty.to_lowercase())
                        .is_some_and(|a| a.contains_key(&name.to_lowercase()))
                }) =>
            {
                return false
            }
            Expr::Member(_, name) => name,
            Expr::Ident(name, _) if self.var_of(callee).is_none() => name,
            _ => return false,
        };
        let lower = member.to_lowercase();
        RANGE_MEMBERS.contains(&lower.as_str()) && !self.procs.contains_key(&lower)
    }

    /// The value an assignment stores: without `Set`, a Range stands for its `Value`.
    pub(super) fn assigned_value(
        &mut self,
        value: &Expr,
        set: bool,
        target: Option<&str>,
    ) -> Result<String, String> {
        let (v, _) = self.value_expr(value)?;
        if set {
            return Ok(v);
        }
        if self.is_range_call(value) {
            return Ok(format!("{v}.value"));
        }
        // What a call or a member gives may be an object: `letValue` takes its default
        // member as `=` does (where the type is known, the take-over writes the result).
        let variable = match value {
            Expr::Ident(_, _) => self.var_of(value),
            Expr::Call(callee, _) => self.var_of(callee),
            _ => None,
        };
        // (Stored in a number or a string, VBA takes the default member by itself; a member
        // like `.Value` or `.Name` is no object.)
        let scalar_target = target.is_some_and(|t| !Self::is_object_type(t) && t != "any");
        let member = match value {
            Expr::Member(_, name) => name.as_str(),
            Expr::Call(callee, _) => match &**callee {
                Expr::Member(_, name) => name.as_str(),
                _ => "",
            },
            _ => "",
        };
        let scalar_member = SCALAR_MEMBERS.contains(&member.to_lowercase().as_str());
        let may_be_object = match value {
            _ if scalar_target || scalar_member => false,
            Expr::Call(..) | Expr::Member(..) => variable.is_none() && !self.is_control_ref(value),
            // A variable that holds a Range, or a function called without parentheses.
            Expr::Ident(name, _) => match &variable {
                Some(v) => v.ty == "Excel.Range",
                None => {
                    let lower = name.to_lowercase();
                    let peers = self.peers;
                    self.procs.get(&lower).is_some_and(|p| p.is_function)
                        || (!self.procs.contains_key(&lower)
                            && peers.iter().any(|p| {
                                !p.document
                                    && !p.form
                                    && p.names
                                        .iter()
                                        .any(|n| n.is_function && n.vba.to_lowercase() == lower)
                            }))
                }
            },
            _ => false,
        };
        Ok(if may_be_object {
            format!("letValue({v})")
        } else {
            v
        })
    }

    /// The variable an expression names.
    /// A variable declared as an array (`Dim a() As Long`).
    pub(super) fn is_array_var(&self, e: &Expr) -> bool {
        let e = match e {
            Expr::Paren(inner) => inner,
            other => other,
        };
        matches!(e, Expr::Ident(n, _) if self.array_vars.contains(&n.to_lowercase()))
            && self.var_of(e).is_some()
    }

    pub(super) fn var_of(&self, e: &Expr) -> Option<VarInfo> {
        let Expr::Ident(n, _) = e else { return None };
        let lower = n.to_lowercase();
        self.locals
            .get(&lower)
            .or_else(|| self.module_vars.get(&lower))
            .cloned()
    }

    /// An assignment target; a control assigned directly gets its default member `value`.
    pub(super) fn lvalue(&mut self, e: &Expr) -> Result<String, String> {
        let (t, _) = self.expr(e)?;
        if self.is_control_ref(e) {
            return Ok(format!("{t}.value"));
        }
        Ok(t)
    }

    /// A statement of the files opened by number as a call of its RAS function (spec §15.3.2).
    pub(super) fn file_stmt(
        &mut self,
        func: &str,
        args: &[FileArg],
        result: Option<&Expr>,
    ) -> Result<String, String> {
        let mut parts = Vec::new();
        for a in args {
            parts.push(match a {
                FileArg::Value(e) => self.value_expr(e)?.0,
                FileArg::Target(e) => self.lvalue(e)?,
                FileArg::Word(w) => (*w).to_string(),
            });
        }
        let call = format!("{func}({})", parts.join(", "));
        match result {
            Some(target) => Ok(format!("{} = {call}", self.lvalue(target)?)),
            None => Ok(call),
        }
    }

    /// `Debug.Print` of the VBA run as it is: a call of `vbaDebugPrint` of [`PRINT_MODULE`],
    /// which writes the items as VBA does.
    pub(super) fn debug_print(
        &mut self,
        items: &[PrintItem],
        newline: bool,
    ) -> Result<String, String> {
        let mut values = Vec::new();
        let mut kinds = String::new();
        for item in items {
            let (value, kind) = match item {
                PrintItem::Value(e) => (self.value_expr(e)?.0, 'v'),
                PrintItem::Spc(e) => (self.value_expr(e)?.0, 's'),
                PrintItem::Tab(Some(e)) => (self.value_expr(e)?.0, 't'),
                PrintItem::Tab(None) | PrintItem::Zone => ("0".to_string(), ','),
            };
            values.push(value);
            kinds.push(kind);
        }
        self.imports
            .entry(PRINT_MODULE.to_string())
            .or_default()
            .insert("vbaDebugPrint".to_string());
        Ok(format!(
            "vbaDebugPrint([{}], \"{kinds}\", {newline})",
            values.join(", ")
        ))
    }

    pub(super) fn call_stmt(&mut self, e: &Expr) -> Result<String, String> {
        match e {
            Expr::Call(..) => Ok(self.expr(e)?.0),
            Expr::Ident(name, _) => {
                let lower = name.to_lowercase();
                // `Unload Me` style statements were parsed as calls with arguments.
                if self.procs.contains_key(&lower) && !self.locals.contains_key(&lower) {
                    return Ok(format!("{}()", self.name_ref(name, true)));
                }
                let (t, _) = self.expr(e)?;
                Ok(if t.ends_with(')') {
                    t
                } else {
                    format!("{t}()")
                })
            }
            Expr::Member(..) => {
                let (t, _) = self.expr(e)?;
                // (A function of another module is already called: `Module1.Check()`.)
                Ok(if t.ends_with(')') {
                    t
                } else {
                    format!("{t}()")
                })
            }
            _ => Err(ras_i18n::tr!(
                "この文には対応していません",
                "this statement is not supported"
            )
            .into()),
        }
    }

    /// `With` nodes that stand for try statements.
    pub(super) fn try_stmt(&mut self, s: &Stmt) -> bool {
        let StmtKind::With {
            obj: Expr::Ident(marker, None),
            body,
        } = &s.kind
        else {
            return false;
        };
        if let Some(label) = marker.strip_prefix(BLOCK) {
            let name = format!("to{}", Self::user_ident(label));
            self.line(format!("{name}: do {{"));
            self.indent += 1;
            self.pseudo(1);
            self.block(body);
            self.pseudo(-1);
            self.indent -= 1;
            self.line("} while (false);");
            return true;
        }
        if let Some(label) = marker.strip_prefix(LOOP) {
            let name = format!("again{}", Self::user_ident(label));
            self.line(format!("{name}: while (true) {{"));
            self.indent += 1;
            self.pseudo(1);
            // (A loop that ends with the jump back needs no way out at its end.)
            let endless = matches!(body.last(), Some(Stmt { kind: StmtKind::Continue(Some(l)), comment: None, .. }) if l == label);
            if endless {
                self.block(&body[..body.len() - 1]);
            } else {
                self.block(body);
                self.line("break;");
            }
            self.pseudo(-1);
            self.indent -= 1;
            self.line("}");
            return true;
        }
        match marker.as_str() {
            TRY_RESUME | TRY_RESUME_OFF => {
                // (Run as it is: `On Error` clears `Err`, as in VBA.)
                if self.run {
                    self.line("err.clear();");
                }
                self.line("try {");
                self.indent += 1;
                self.block(body);
                self.indent -= 1;
                self.line("} catch {");
                self.line("    resume;");
                self.line("}");
                if self.run && marker == TRY_RESUME_OFF {
                    self.line("err.clear();");
                }
            }
            TRY_CATCH => {
                if self.run {
                    self.line("err.clear();");
                }
                self.line("try {");
                self.indent += 1;
                self.block(body);
                self.indent -= 1;
            }
            CATCH => {
                self.line("} catch (e) {");
                self.indent += 1;
                let saved = std::mem::replace(&mut self.in_catch, true);
                self.block(body);
                self.in_catch = saved;
                self.indent -= 1;
                self.line("}");
            }
            _ => return false,
        }
        true
    }
}
