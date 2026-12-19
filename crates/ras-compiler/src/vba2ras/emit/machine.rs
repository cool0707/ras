//! A procedure as a state machine, for what the blocks of RAS cannot say: a `GoTo` into a
//! block, `GoSub` / `Return`, `On … GoTo`, `Resume` / `Resume Next` and an `On Error` anywhere.
//!
//! The statements become the states of a `switch` in a loop; a jump sets the state and starts
//! the loop again:
//!
//! ```text
//! let pc: int = 0;
//! run: while (true) {
//!     switch (pc) {
//!         case 0:
//!             …
//!             if (!(n < 3)) {
//!                 pc = 2;
//!                 continue run;
//!             }
//!         case 1:
//!             …
//!     }
//!     break;
//! }
//! ```
//!
//! With `On Error` or `Resume` in the procedure, every statement is a state of its own (the
//! state says which statement failed, `Resume Next` goes on with the one after it) and the
//! `switch` stands in a `try`: its `catch` skips the statement (`On Error Resume Next`), or
//! goes to the handler (`On Error GoTo`).

use super::*;

/// What a state machine runs, in the order of the source.
enum Ins {
    /// A statement written as the blocks of RAS.
    Stmt(Box<Stmt>),
    /// Lines written as they are.
    Text(Vec<String>),
    /// A statement that could not be converted: its line and the reason.
    Todo(usize, String),
    /// The place a jump goes to.
    Mark(usize),
    Jump(usize),
    /// Jumps when the condition holds.
    JumpIf(String, usize),
    /// Jumps, to come back at the second mark with `Return`.
    GoSub(usize, usize),
    Return,
    OnError(Handler),
    Resume(Option<Target>),
    /// The object of a `With` for the statements up to `EndWith`.
    With(String),
    EndWith,
}

enum Handler {
    Off,
    Next,
    To(usize),
    /// `On Error GoTo -1`
    Reset,
}

enum Target {
    Next,
    Mark(usize),
}

#[derive(Default)]
struct Lower {
    ins: Vec<Ins>,
    marks: usize,
    /// The mark of each label (lower-cased).
    labels: HashMap<String, usize>,
    /// The labels (lower-cased) something jumps to.
    targets: HashSet<String>,
    /// One state for each statement (the procedure handles errors).
    exact: bool,
    /// The loops being lowered: `For` (not `Do`), and the mark after each.
    loops: Vec<(bool, usize)>,
    /// The variables made for the machine, with their types and initial values.
    temps: Vec<String>,
    gosub: bool,
}

impl Lower {
    fn mark(&mut self) -> usize {
        self.marks += 1;
        self.marks - 1
    }

    /// The mark of the label `name`; without the label, a TODO.
    fn label(&mut self, name: &str, line: usize) -> Option<usize> {
        let found = self.labels.get(&name.to_lowercase()).copied();
        if found.is_none() {
            self.ins.push(Ins::Todo(
                line,
                ras_i18n::trf!(
                    "飛び先のラベル {name} がありません",
                    "the label {name} to jump to is missing"
                ),
            ));
        }
        found
    }
}

/// `!(cond)`
fn not(cond: &str) -> String {
    let simple = cond
        .chars()
        .all(|c| c.is_alphanumeric() || c == '_' || c == '.');
    if simple {
        format!("!{cond}")
    } else {
        format!("!({cond})")
    }
}

/// Whether `stmts` leave a loop that is not among them (`Exit For` / `Exit Do`).
fn leaves_loop(stmts: &[Stmt], in_for: bool, in_do: bool) -> bool {
    stmts.iter().any(|s| match &s.kind {
        StmtKind::Exit(w) => (w == "for" && !in_for) || (w == "do" && !in_do),
        StmtKind::For { body, .. } | StmtKind::ForEach { body, .. } => {
            leaves_loop(body, true, in_do)
        }
        StmtKind::Do { body, .. } => leaves_loop(body, in_for, true),
        StmtKind::With { body, .. } => leaves_loop(body, in_for, in_do),
        StmtKind::If { arms, els } => {
            arms.iter().any(|(_, b)| leaves_loop(b, in_for, in_do))
                || els.as_ref().is_some_and(|b| leaves_loop(b, in_for, in_do))
        }
        StmtKind::Select { cases, els, .. } => {
            cases.iter().any(|(_, b)| leaves_loop(b, in_for, in_do))
                || els.as_ref().is_some_and(|b| leaves_loop(b, in_for, in_do))
        }
        _ => false,
    })
}

impl Emitter<'_> {
    /// The body of a procedure as a state machine.
    pub(super) fn machine(&mut self, body: &[Stmt]) {
        let at = Stmt {
            kind: StmtKind::Nothing,
            line: body.first().map(|s| s.line).unwrap_or_default(),
            comment: None,
            blank_before: false,
        };
        // The declarations come first: the states are entered in any order.
        let mut dims: Vec<VarDecl> = Vec::new();
        let mut consts: Vec<Stmt> = Vec::new();
        let mut loop_vars: Vec<String> = Vec::new();
        let mut lw = Lower::default();
        each_stmt(body, &mut |s| match &s.kind {
            StmtKind::Dim { vars, .. } => dims.extend(vars.iter().cloned()),
            StmtKind::Const(_) => consts.push(s.clone()),
            StmtKind::For {
                var: Expr::Ident(n, _),
                ..
            } => loop_vars.push(n.to_lowercase()),
            StmtKind::ForEach { var, .. } => loop_vars.push(var.to_lowercase()),
            StmtKind::Label(l) => {
                let id = lw.mark();
                lw.labels.insert(l.to_lowercase(), id);
            }
            StmtKind::GoTo(l)
            | StmtKind::GoSub(l)
            | StmtKind::OnErrorGoTo(l)
            | StmtKind::Resume(Resume::Label(l)) => {
                lw.targets.insert(l.to_lowercase());
            }
            StmtKind::OnGoTo { labels, .. } => {
                lw.targets.extend(labels.iter().map(|l| l.to_lowercase()));
            }
            _ => {}
        });
        each_stmt(body, &mut |s| {
            lw.exact |= matches!(
                s.kind,
                StmtKind::OnErrorResumeNext
                    | StmtKind::OnErrorGoTo0
                    | StmtKind::OnErrorReset
                    | StmtKind::OnErrorGoTo(_)
                    | StmtKind::Resume(_)
            );
        });
        dims.retain(|v| !self.statics.contains(&v.name.to_lowercase()));
        if !dims.is_empty() {
            self.var_decls(&dims, &at);
            self.statics
                .extend(dims.iter().map(|v| v.name.to_lowercase()));
        }
        for c in &consts {
            if let StmtKind::Const(vars) = &c.kind {
                self.const_decls(vars, c);
            }
        }
        // A variable used without `Dim` is a Variant of the procedure.
        let mut implicit: Vec<String> = assigned_names(body)
            .into_iter()
            .filter(|n| !n.starts_with("()"))
            .chain(loop_vars)
            .collect();
        implicit.sort();
        implicit.dedup();
        for lower in implicit {
            if self.is_known(&lower) {
                continue;
            }
            let mut written = lower.clone();
            each_stmt(body, &mut |s| {
                for t in &self.lines[s.line].toks {
                    if let Tok::Word(w, _) = t {
                        if w.to_lowercase() == lower {
                            written = w.clone();
                        }
                    }
                }
            });
            let name = Self::user_ident(&written);
            self.line(format!("let {name}: any;"));
            self.locals.insert(
                lower,
                VarInfo {
                    name,
                    ty: "any".into(),
                },
            );
        }
        let pc = self.machine_name("pc");
        let run = self.machine_name("flow");
        let on_err = self.machine_name("onErr");
        let err_pc = self.machine_name("errPc");
        let handling = self.machine_name("handling");
        let ret = self.machine_name("returns");
        self.machine = true;
        self.machine_handling = lw.exact.then(|| handling.clone());
        self.lower(body, &mut lw);
        debug_assert!(self.with_stack.is_empty());

        // The states: every instruction (a procedure that handles errors), or the
        // instructions from one place jumped to to the next.
        let code = |i: &Ins| match i {
            Ins::Stmt(s) => !matches!(s.kind, StmtKind::Nothing),
            Ins::Mark(_) | Ins::With(_) | Ins::EndWith => false,
            _ => true,
        };
        let mut used: HashSet<usize> = HashSet::new();
        for i in &lw.ins {
            match i {
                Ins::Jump(m) | Ins::JumpIf(_, m) => {
                    used.insert(*m);
                }
                Ins::GoSub(m, back) => {
                    used.insert(*m);
                    used.insert(*back);
                }
                Ins::OnError(Handler::To(m)) | Ins::Resume(Some(Target::Mark(m))) => {
                    used.insert(*m);
                }
                _ => {}
            }
        }
        let mut state_of_mark: HashMap<usize, usize> = HashMap::new();
        // For each instruction: the state it starts.
        let mut starts: Vec<Option<usize>> = Vec::with_capacity(lw.ins.len());
        let mut states = 0;
        let mut pending: Vec<usize> = Vec::new();
        let mut open = false;
        for i in &lw.ins {
            if let Ins::Mark(m) = i {
                pending.push(*m);
            }
            if !code(i) {
                starts.push(None);
                continue;
            }
            let jumped_to = pending.iter().any(|m| used.contains(m));
            if lw.exact || !open || jumped_to {
                for m in pending.drain(..) {
                    state_of_mark.insert(m, states);
                }
                starts.push(Some(states));
                states += 1;
                open = true;
            } else {
                pending.clear();
                starts.push(None);
            }
        }
        // The marks at the end: the state after the last.
        let last = pending.iter().any(|m| used.contains(m)) || lw.exact;
        for m in pending.drain(..) {
            state_of_mark.insert(m, states);
        }
        let state = |m: &usize| state_of_mark.get(m).copied().unwrap_or(states);

        for t in &lw.temps {
            self.line(t.clone());
        }
        self.line(format!("let {pc}: int = 0;"));
        if lw.exact {
            self.line(format!("let {on_err}: int = 0;"));
            self.line(format!("let {err_pc}: int = 0;"));
            self.line(format!("let {handling}: boolean = false;"));
        }
        if lw.gosub {
            self.line(format!("let {ret}: int[] = [];"));
        }
        self.line(format!("{run}: while (true) {{"));
        self.indent += 1;
        if lw.exact {
            self.line("try {");
            self.indent += 1;
        }
        self.line(format!("switch ({pc}) {{"));
        self.indent += 2;
        let mut dead = false;
        for (i, start) in lw.ins.iter().zip(&starts) {
            if let Some(n) = start {
                self.indent -= 1;
                self.line(format!("case {n}:"));
                self.indent += 1;
                if lw.exact {
                    self.line(format!("{pc} = {n};"));
                }
                dead = false;
            }
            // (What follows a jump up to the next state is never reached.)
            if dead && code(i) {
                continue;
            }
            let goto = |em: &mut Self, n: usize| {
                em.line(format!("{pc} = {n};"));
                em.line(format!("continue {run};"));
            };
            match i {
                Ins::Stmt(s) => self.stmt(s),
                Ins::Text(lines) => {
                    for l in lines {
                        self.line(l.clone());
                    }
                }
                Ins::Todo(line, reason) => self.todo(*line, *line, reason),
                Ins::Mark(_) => {}
                Ins::Jump(m) => {
                    goto(self, state(m));
                    dead = true;
                }
                Ins::JumpIf(cond, m) => {
                    self.line(format!("if ({cond}) {{"));
                    self.indent += 1;
                    goto(self, state(m));
                    self.indent -= 1;
                    self.line("}");
                }
                Ins::GoSub(m, back) => {
                    self.line(format!("{ret}.push({});", state(back)));
                    goto(self, state(m));
                    dead = true;
                }
                Ins::Return => {
                    self.line(format!("{pc} = {ret}.pop();"));
                    self.line(format!("continue {run};"));
                    dead = true;
                }
                Ins::OnError(h) => {
                    match h {
                        Handler::Off => self.line(format!("{on_err} = 0;")),
                        Handler::Next => self.line(format!("{on_err} = -1;")),
                        Handler::To(m) => self.line(format!("{on_err} = {};", state(m))),
                        Handler::Reset => self.line(format!("{handling} = false;")),
                    }
                    self.line("err.clear();");
                }
                Ins::Resume(to) => {
                    self.line(format!("{handling} = false;"));
                    self.line("err.clear();");
                    match to {
                        None => self.line(format!("{pc} = {err_pc};")),
                        Some(Target::Next) => self.line(format!("{pc} = {err_pc} + 1;")),
                        Some(Target::Mark(m)) => self.line(format!("{pc} = {};", state(m))),
                    }
                    self.line(format!("continue {run};"));
                }
                Ins::With(text) => self.with_stack.push(text.clone()),
                Ins::EndWith => {
                    self.with_stack.pop();
                }
            }
        }
        if last {
            self.indent -= 1;
            self.line(format!("case {states}:"));
            self.indent += 1;
            if lw.exact {
                self.line(format!("{pc} = {states};"));
            }
        }
        self.indent -= 2;
        self.line("}");
        self.line("break;");
        if lw.exact {
            self.indent -= 1;
            // The statement that failed is skipped (`On Error Resume Next`), or the handler
            // runs (`On Error GoTo`); without either, and in a handler, the error goes on.
            self.line("} catch (e) {");
            self.indent += 1;
            self.line(format!("if ({on_err} == -1) {{"));
            self.line(format!("    {pc} = {pc} + 1;"));
            self.line(format!("    continue {run};"));
            self.line("}");
            self.line(format!("if ({handling} || {on_err} == 0) {{"));
            self.line("    throw e;");
            self.line("}");
            self.line(format!("{err_pc} = {pc};"));
            self.line(format!("{handling} = true;"));
            self.line(format!("{pc} = {on_err};"));
            self.indent -= 1;
            self.line("}");
        }
        self.indent -= 1;
        self.line("}");
        self.machine = false;
        self.machine_handling = None;
    }

    /// A name for a variable of the machine that the procedure does not use.
    fn machine_name(&mut self, base: &str) -> String {
        let mut name = base.to_string();
        while self.is_known(&name.to_lowercase()) {
            name.push('_');
        }
        self.locals.insert(
            name.to_lowercase(),
            VarInfo {
                name: name.clone(),
                ty: "any".into(),
            },
        );
        name
    }

    /// Whether a name (lower-cased) means something where the procedure stands.
    fn is_known(&mut self, lower: &str) -> bool {
        self.locals.contains_key(lower)
            || self.result.as_ref().is_some_and(|r| r.0 == lower)
            || self.controls.contains_key(lower)
            || self.module_vars.contains_key(lower)
            || self.procs.contains_key(lower)
            || self.enum_members.contains_key(lower)
            || self.enums.contains_key(lower)
            || self
                .document_members()
                .is_some_and(|m| m.contains_key(lower))
            || self.peer_name(lower).is_some()
            || self.peer_enum_member(None, lower).is_some()
            || self.host.globals.contains_key(lower)
    }

    /// Runs `f`; a TODO it wrote goes where the statement is in the machine.
    fn noted<T>(&mut self, lw: &mut Lower, line: usize, f: impl FnOnce(&mut Self) -> T) -> T {
        let (lines, stubs) = (self.out.len(), self.stubs.len());
        let r = f(self);
        if self.out.len() > lines {
            self.out.truncate(lines);
            for stub in self.stubs.split_off(stubs) {
                lw.ins.push(Ins::Todo(line, stub.reason));
            }
        }
        r
    }

    /// A condition, or `false` after a TODO.
    fn machine_cond(&mut self, lw: &mut Lower, line: usize, r: Result<String, String>) -> String {
        match r {
            Ok(c) => c,
            Err(reason) => {
                lw.ins.push(Ins::Todo(line, reason));
                "false".into()
            }
        }
    }

    /// Whether a statement with blocks is taken apart into states.
    fn taken_apart(&self, lw: &Lower, s: &Stmt) -> bool {
        if lw.exact {
            return true;
        }
        let mut found = !lw.loops.is_empty() && leaves_loop(std::slice::from_ref(s), false, false);
        each_stmt(std::slice::from_ref(s), &mut |s| {
            found |= match &s.kind {
                StmtKind::GoTo(_)
                | StmtKind::GoSub(_)
                | StmtKind::Return
                | StmtKind::OnGoTo { .. } => true,
                StmtKind::Label(l) => lw.targets.contains(&l.to_lowercase()),
                _ => false,
            };
        });
        found
    }

    fn lower(&mut self, stmts: &[Stmt], lw: &mut Lower) {
        for s in stmts {
            let line = s.line;
            match &s.kind {
                StmtKind::Dim { .. } | StmtKind::Const(_) => {
                    if s.comment.is_some() {
                        lw.ins.push(Ins::Stmt(Box::new(Stmt {
                            kind: StmtKind::Nothing,
                            ..s.clone()
                        })));
                    }
                }
                StmtKind::Label(l) => {
                    if let Some(&id) = lw.labels.get(&l.to_lowercase()) {
                        lw.ins.push(Ins::Mark(id));
                    }
                }
                StmtKind::GoTo(l) => {
                    if let Some(id) = lw.label(l, line) {
                        lw.ins.push(Ins::Jump(id));
                    }
                }
                StmtKind::GoSub(l) => {
                    if let Some(id) = lw.label(l, line) {
                        let back = lw.mark();
                        lw.gosub = true;
                        lw.ins.push(Ins::GoSub(id, back));
                        lw.ins.push(Ins::Mark(back));
                    }
                }
                StmtKind::Return => {
                    lw.gosub = true;
                    lw.ins.push(Ins::Return);
                }
                StmtKind::OnGoTo {
                    subject,
                    labels,
                    gosub,
                } => match self.value_expr(subject) {
                    Err(reason) => lw.ins.push(Ins::Todo(line, reason)),
                    Ok((subject, _)) => {
                        self.with_n += 1;
                        let sel = self.machine_name(&format!("sel{}", self.with_n));
                        lw.temps.push(format!("let {sel}: any;"));
                        lw.ins.push(Ins::Text(vec![format!("{sel} = {subject};")]));
                        let end = lw.mark();
                        for (k, l) in labels.iter().enumerate() {
                            let Some(id) = lw.label(l, line) else {
                                continue;
                            };
                            if *gosub {
                                let skip = lw.mark();
                                lw.gosub = true;
                                lw.ins
                                    .push(Ins::JumpIf(format!("{sel} != {}", k + 1), skip));
                                lw.ins.push(Ins::GoSub(id, end));
                                lw.ins.push(Ins::Mark(skip));
                            } else {
                                lw.ins.push(Ins::JumpIf(format!("{sel} == {}", k + 1), id));
                            }
                        }
                        lw.ins.push(Ins::Mark(end));
                    }
                },
                StmtKind::OnErrorResumeNext => lw.ins.push(Ins::OnError(Handler::Next)),
                StmtKind::OnErrorGoTo0 => lw.ins.push(Ins::OnError(Handler::Off)),
                StmtKind::OnErrorReset => lw.ins.push(Ins::OnError(Handler::Reset)),
                StmtKind::OnErrorGoTo(l) => {
                    if let Some(id) = lw.label(l, line) {
                        lw.ins.push(Ins::OnError(Handler::To(id)));
                    }
                }
                StmtKind::Resume(how) => match how {
                    Resume::Same => lw.ins.push(Ins::Resume(None)),
                    Resume::Next => lw.ins.push(Ins::Resume(Some(Target::Next))),
                    Resume::Label(l) => {
                        if let Some(id) = lw.label(l, line) {
                            lw.ins.push(Ins::Resume(Some(Target::Mark(id))));
                        }
                    }
                },
                StmtKind::Exit(w) if w == "for" || w == "do" => {
                    match lw.loops.iter().rev().find(|l| l.0 == (w == "for")) {
                        Some(&(_, end)) => lw.ins.push(Ins::Jump(end)),
                        None => lw.ins.push(Ins::Todo(
                            line,
                            ras_i18n::tr!(
                                "この Exit には対応していません",
                                "this Exit is not supported"
                            )
                            .into(),
                        )),
                    }
                }
                StmtKind::If { arms, els } if self.taken_apart(lw, s) => {
                    let end = lw.mark();
                    for (cond, body) in arms {
                        let next = lw.mark();
                        let c = self.cond(cond);
                        let c = self.machine_cond(lw, line, c);
                        lw.ins.push(Ins::JumpIf(not(&c), next));
                        self.lower(body, lw);
                        lw.ins.push(Ins::Jump(end));
                        lw.ins.push(Ins::Mark(next));
                    }
                    if let Some(els) = els {
                        self.lower(els, lw);
                    }
                    lw.ins.push(Ins::Mark(end));
                }
                StmtKind::Select {
                    subject,
                    cases,
                    els,
                } if self.taken_apart(lw, s) => {
                    let subject = match self.select_subject(subject) {
                        Ok((text, None)) => text,
                        Ok((text, Some(init))) => {
                            lw.temps.push(format!("let {text}: any;"));
                            lw.ins.push(Ins::Text(vec![format!("{init};")]));
                            text
                        }
                        Err(reason) => {
                            lw.ins.push(Ins::Todo(line, reason));
                            continue;
                        }
                    };
                    let end = lw.mark();
                    for (items, body) in cases {
                        let next = lw.mark();
                        let c = self.noted(lw, line, |em| em.case_cond(s, &subject, items));
                        lw.ins.push(Ins::JumpIf(not(&c), next));
                        self.lower(body, lw);
                        lw.ins.push(Ins::Jump(end));
                        lw.ins.push(Ins::Mark(next));
                    }
                    if let Some(els) = els {
                        self.lower(els, lw);
                    }
                    lw.ins.push(Ins::Mark(end));
                }
                StmtKind::For {
                    var,
                    from,
                    to,
                    step,
                    body,
                } if self.taken_apart(lw, s) => {
                    let head = self.for_head(var, from, to, step.as_ref(), true);
                    // (The end and the step that are evaluated once.)
                    for (name, value) in std::mem::take(&mut self.for_temps) {
                        lw.temps.push(format!("let {name}: any;"));
                        lw.ins.push(Ins::Text(vec![format!("{name} = {value};")]));
                    }
                    match head {
                        Err(reason) => lw.ins.push(Ins::Todo(line, reason)),
                        Ok((init, cond, next)) => {
                            let (top, end) = (lw.mark(), lw.mark());
                            lw.ins.push(Ins::Text(vec![format!("{init};")]));
                            lw.ins.push(Ins::Mark(top));
                            lw.ins.push(Ins::JumpIf(not(&cond), end));
                            lw.loops.push((true, end));
                            self.lower(body, lw);
                            lw.loops.pop();
                            lw.ins.push(Ins::Text(vec![format!("{next};")]));
                            lw.ins.push(Ins::Jump(top));
                            lw.ins.push(Ins::Mark(end));
                        }
                    }
                }
                StmtKind::ForEach { var, coll, body } if self.taken_apart(lw, s) => {
                    match self.expr(coll) {
                        Err(reason) => lw.ins.push(Ins::Todo(line, reason)),
                        Ok((c, _)) => {
                            // The elements are taken first: a state cannot stand in the
                            // middle of a `for … of`.
                            let c = if self.var_of(coll).is_some_and(|v| v.ty.ends_with("[]")) {
                                format!("({c} as any)")
                            } else {
                                c
                            };
                            self.with_n += 1;
                            let items = self.machine_name(&format!("items{}", self.with_n));
                            let index = self.machine_name(&format!("index{}", self.with_n));
                            lw.temps.push(format!("let {items}: any[] = [];"));
                            lw.temps.push(format!("let {index}: int = 0;"));
                            let target = self.name_ref(var, false);
                            let object = self
                                .locals
                                .get(&var.to_lowercase())
                                .or_else(|| self.module_vars.get(&var.to_lowercase()))
                                .is_some_and(|v| Self::is_object_type(&v.ty));
                            let (top, done, end) = (lw.mark(), lw.mark(), lw.mark());
                            lw.ins.push(Ins::Text(vec![
                                format!("{items} = [];"),
                                format!("for (const {items}Item of {c}) {{"),
                                format!("    {items}.push({items}Item);"),
                                "}".into(),
                                format!("{index} = 0;"),
                            ]));
                            lw.ins.push(Ins::Mark(top));
                            lw.ins
                                .push(Ins::JumpIf(format!("{index} >= {items}.length"), done));
                            lw.ins.push(Ins::Text(vec![
                                format!("{target} = {items}[{index}];"),
                                format!("{index}++;"),
                            ]));
                            lw.loops.push((true, end));
                            self.lower(body, lw);
                            lw.loops.pop();
                            lw.ins.push(Ins::Jump(top));
                            lw.ins.push(Ins::Mark(done));
                            // (An object variable is Nothing after the last element.)
                            if object {
                                lw.ins.push(Ins::Text(vec![format!("{target} = null;")]));
                            }
                            lw.ins.push(Ins::Mark(end));
                        }
                    }
                }
                StmtKind::Do { pre, post, body } if self.taken_apart(lw, s) => {
                    let (top, end) = (lw.mark(), lw.mark());
                    lw.ins.push(Ins::Mark(top));
                    if pre.is_some() {
                        let c = self.loop_cond(pre);
                        let c = self.machine_cond(lw, line, c);
                        lw.ins.push(Ins::JumpIf(not(&c), end));
                    }
                    lw.loops.push((false, end));
                    self.lower(body, lw);
                    lw.loops.pop();
                    if post.is_some() {
                        let c = self.loop_cond(post);
                        let c = self.machine_cond(lw, line, c);
                        lw.ins.push(Ins::JumpIf(c, top));
                    } else {
                        lw.ins.push(Ins::Jump(top));
                    }
                    lw.ins.push(Ins::Mark(end));
                }
                StmtKind::With { obj, body } if self.taken_apart(lw, s) => {
                    match self.with_target(obj) {
                        Err(reason) => lw.ins.push(Ins::Todo(line, reason)),
                        Ok((text, init)) => {
                            if let Some(init) = init {
                                lw.temps.push(format!("let {text}: any;"));
                                let init = init.strip_prefix("const ").unwrap_or(&init);
                                lw.ins.push(Ins::Text(vec![init.to_string()]));
                            }
                            lw.ins.push(Ins::With(text.clone()));
                            self.with_stack.push(text);
                            self.lower(body, lw);
                            self.with_stack.pop();
                            lw.ins.push(Ins::EndWith);
                        }
                    }
                }
                _ => lw.ins.push(Ins::Stmt(Box::new(s.clone()))),
            }
        }
    }
}
