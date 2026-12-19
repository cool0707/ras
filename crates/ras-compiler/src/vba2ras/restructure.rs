//! `GoTo` and `On Error` turned into blocks and try statements, where they can be.

use super::*;

/// Calls `f` with each list of statements directly inside `s`.
pub(super) fn child_lists(s: &mut Stmt, f: &mut dyn FnMut(&mut Vec<Stmt>)) {
    match &mut s.kind {
        StmtKind::If { arms, els } => {
            for (_, body) in arms {
                f(body);
            }
            if let Some(body) = els {
                f(body);
            }
        }
        StmtKind::Select { cases, els, .. } => {
            for (_, body) in cases {
                f(body);
            }
            if let Some(body) = els {
                f(body);
            }
        }
        StmtKind::For { body, .. }
        | StmtKind::ForEach { body, .. }
        | StmtKind::Do { body, .. }
        | StmtKind::With { body, .. } => f(body),
        _ => {}
    }
}

/// Calls `f` with every statement of `stmts`, nested ones included, to change it.
pub(super) fn each_stmt_mut(stmts: &mut [Stmt], f: &mut dyn FnMut(&mut Stmt)) {
    for s in stmts {
        f(s);
        child_lists(s, &mut |list| each_stmt_mut(list, f));
    }
}

/// Whether a statement of `stmts` (nested ones included) jumps to `label` with `GoTo`.
pub(super) fn jumps_to(stmts: &[Stmt], label: &str) -> bool {
    let mut found = false;
    each_stmt(stmts, &mut |s| {
        found |= matches!(&s.kind, StmtKind::GoTo(l) if l.eq_ignore_ascii_case(label));
    });
    found
}

/// `Exit Sub` / `Exit Function` / `Exit Property`.
pub(super) fn is_exit_proc(s: &Stmt) -> bool {
    matches!(&s.kind, StmtKind::Exit(w) if w == "sub" || w == "function" || w == "property")
}

/// A loop of VBA (not one of the markers).
pub(super) fn is_loop(s: &Stmt) -> bool {
    matches!(
        s.kind,
        StmtKind::For { .. } | StmtKind::ForEach { .. } | StmtKind::Do { .. }
    )
}

/// Calls `f` with every statement of `stmts`, nested ones included.
pub(super) fn each_stmt(stmts: &[Stmt], f: &mut dyn FnMut(&Stmt)) {
    for s in stmts {
        f(s);
        match &s.kind {
            StmtKind::If { arms, els } => {
                for (_, body) in arms {
                    each_stmt(body, f);
                }
                if let Some(body) = els {
                    each_stmt(body, f);
                }
            }
            StmtKind::Select { cases, els, .. } => {
                for (_, body) in cases {
                    each_stmt(body, f);
                }
                if let Some(body) = els {
                    each_stmt(body, f);
                }
            }
            StmtKind::For { body, .. }
            | StmtKind::ForEach { body, .. }
            | StmtKind::Do { body, .. }
            | StmtKind::With { body, .. } => each_stmt(body, f),
            _ => {}
        }
    }
}

/// Lower-cased names assigned anywhere in `stmts` (`x = …`, `Set x = …`, loop variables).
pub(super) fn assigned_names(stmts: &[Stmt]) -> HashSet<String> {
    let mut out = HashSet::new();
    pub(super) fn root(e: &Expr) -> Option<String> {
        match e {
            Expr::Ident(n, _) => Some(n.to_lowercase()),
            // An element (`a(i) = x`): `()a`. It changes the caller's array, not its Dictionary.
            Expr::Call(callee, _) => match &**callee {
                Expr::Ident(n, _) => Some(format!("(){}", n.to_lowercase())),
                _ => None,
            },
            _ => None,
        }
    }
    pub(super) fn walk(stmts: &[Stmt], out: &mut HashSet<String>) {
        for s in stmts {
            match &s.kind {
                StmtKind::Assign { target, .. } => out.extend(root(target)),
                StmtKind::ReDim { vars, .. } => {
                    out.extend(vars.iter().filter_map(|(target, _)| root(target)));
                }
                StmtKind::Erase(vars) => out.extend(vars.iter().filter_map(root)),
                StmtKind::File { args, result, .. } => {
                    out.extend(result.as_ref().and_then(root));
                    for a in args {
                        if let FileArg::Target(t) = a {
                            out.extend(root(t));
                        }
                    }
                }
                StmtKind::For { var, body, .. } => {
                    out.extend(root(var));
                    walk(body, out);
                }
                StmtKind::ForEach { var, body, .. } => {
                    out.insert(var.to_lowercase());
                    walk(body, out);
                }
                StmtKind::If { arms, els } => {
                    for (_, b) in arms {
                        walk(b, out);
                    }
                    if let Some(e) = els {
                        walk(e, out);
                    }
                }
                StmtKind::Select { cases, els, .. } => {
                    for (_, b) in cases {
                        walk(b, out);
                    }
                    if let Some(e) = els {
                        walk(e, out);
                    }
                }
                StmtKind::Do { body, .. } | StmtKind::With { body, .. } => walk(body, out),
                _ => {}
            }
        }
    }
    walk(stmts, &mut out);
    out
}

/// Turns `On Error` patterns of a procedure body into try / catch statements:
///
/// * `On Error Resume Next` … `On Error GoTo 0` (or the end of the block) → `try { … } catch { resume; }`
/// * `On Error GoTo L` … `Exit Sub` / `L:` … (end) → `try { … } catch (e) { … }`
/// * the same with a part that both ways go through (`Done:` … `Exit Sub` / `L:` …
///   `Resume Done`) → `try { … } catch (e) { … }` and that part after it
/// * the same without `Exit Sub` (the statements after `L:` run without an error as well)
///   → `try { … } catch (e) { }` and those statements after it
///
/// `top`: `stmts` is the body of the procedure (its end is the end of the procedure).
/// What does not fit stays as it is, for the state machine (or a TODO).
pub(super) fn restructure(stmts: &[Stmt], top: bool) -> Vec<Stmt> {
    let mut out: Vec<Stmt> = Vec::new();
    let mut i = 0;
    while i < stmts.len() {
        let s = &stmts[i];
        match &s.kind {
            StmtKind::OnErrorResumeNext => {
                let end = stmts[i + 1..]
                    .iter()
                    .position(|x| {
                        matches!(
                            x.kind,
                            StmtKind::OnErrorGoTo0
                                | StmtKind::OnErrorResumeNext
                                | StmtKind::OnErrorGoTo(_)
                        )
                    })
                    .map(|p| i + 1 + p)
                    .unwrap_or(stmts.len());
                let body = restructure(&stmts[i + 1..end], false);
                // (Ended by another `On Error`, which clears `Err`.)
                let marker = if end < stmts.len() {
                    TRY_RESUME_OFF
                } else {
                    TRY_RESUME
                };
                out.push(Stmt {
                    kind: StmtKind::With {
                        obj: Expr::Ident(marker.into(), None),
                        body,
                    },
                    ..s.clone()
                });
                i = if end < stmts.len() && matches!(stmts[end].kind, StmtKind::OnErrorGoTo0) {
                    end + 1
                } else {
                    end
                };
            }
            StmtKind::OnErrorGoTo(label) => {
                let Some(at) = stmts[i + 1..]
                    .iter()
                    .position(
                        |x| matches!(&x.kind, StmtKind::Label(l) if l.eq_ignore_ascii_case(label)),
                    )
                    .map(|p| i + 1 + p)
                else {
                    out.push(s.clone());
                    i += 1;
                    continue;
                };
                let mut body: Vec<Stmt> = stmts[i + 1..at].to_vec();
                let mut handler: Vec<Stmt> = stmts[at + 1..].to_vec();
                let last = body
                    .iter()
                    .rposition(|x| !matches!(x.kind, StmtKind::Nothing));
                let exits = last.is_some_and(|l| is_exit_proc(&body[l]));
                let marker = |name: &str, body: Vec<Stmt>, line: usize| Stmt {
                    kind: StmtKind::With {
                        obj: Expr::Ident(name.into(), None),
                        body,
                    },
                    line,
                    comment: None,
                    blank_before: false,
                };
                // A handler that is `Resume Next` alone: `On Error Resume Next`.
                let code: Vec<&Stmt> = handler
                    .iter()
                    .filter(|h| !matches!(h.kind, StmtKind::Nothing | StmtKind::Label(_)))
                    .collect();
                if exits
                    && matches!(code.as_slice(), [h] if matches!(h.kind, StmtKind::Resume(Resume::Next)))
                {
                    if top {
                        body.remove(last.expect("the Exit"));
                    }
                    out.push(Stmt {
                        blank_before: s.blank_before,
                        ..marker(TRY_RESUME, restructure(&body, false), s.line)
                    });
                    break;
                }
                // `Resume Done` leaves the handler for `Done:` as a `GoTo` does (and clears
                // `Err`, as every `Resume` does).
                fn resume_as_jumps(list: &mut Vec<Stmt>) {
                    let mut i = 0;
                    while i < list.len() {
                        child_lists(&mut list[i], &mut |l| resume_as_jumps(l));
                        if let StmtKind::Resume(Resume::Label(l)) = &list[i].kind {
                            list[i].kind = StmtKind::GoTo(l.clone());
                            let at = Stmt {
                                kind: StmtKind::Call(Expr::Call(
                                    Box::new(Expr::Member(
                                        Some(Box::new(Expr::Ident("Err".into(), None))),
                                        "Clear".into(),
                                    )),
                                    Vec::new(),
                                )),
                                comment: None,
                                blank_before: false,
                                ..list[i].clone()
                            };
                            list.insert(i, at);
                            i += 1;
                        }
                        i += 1;
                    }
                }
                resume_as_jumps(&mut handler);
                if !exits {
                    // Without an error the statements after the label run as well.
                    out.push(Stmt {
                        blank_before: s.blank_before,
                        ..marker(TRY_CATCH, restructure(&body, false), s.line)
                    });
                    out.push(marker(CATCH, Vec::new(), stmts[at].line));
                    out.extend(restructure(&handler, top));
                    break;
                }
                // The part the handler goes back to (`Done:` … `Exit Sub`) follows the try.
                let split = body
                    .iter()
                    .position(|x| matches!(&x.kind, StmtKind::Label(l) if jumps_to(&handler, l)));
                let mut tail = match split {
                    Some(m) => body.split_off(m),
                    None => Vec::new(),
                };
                // The `Exit Sub` before the handler.
                if top {
                    let list = if tail.is_empty() {
                        &mut body
                    } else {
                        &mut tail
                    };
                    if let Some(l) = list
                        .iter()
                        .rposition(|x| !matches!(x.kind, StmtKind::Nothing))
                    {
                        list.remove(l);
                    }
                }
                out.push(Stmt {
                    blank_before: s.blank_before,
                    ..marker(TRY_CATCH, restructure(&body, false), s.line)
                });
                // (A handler that ends with the jump to what follows it just ends.)
                if let (Some(StmtKind::Label(next)), Some(l)) = (
                    tail.first().map(|t| &t.kind),
                    handler
                        .iter()
                        .rposition(|x| !matches!(x.kind, StmtKind::Nothing)),
                ) {
                    if matches!(&handler[l].kind, StmtKind::GoTo(g) if g.eq_ignore_ascii_case(next))
                    {
                        handler.remove(l);
                    }
                }
                out.push(marker(CATCH, restructure(&handler, false), stmts[at].line));
                out.extend(restructure(&tail, top));
                break;
            }
            _ => {
                let mut s = s.clone();
                child_lists(&mut s, &mut |list| *list = restructure(list, false));
                out.push(s);
                i += 1;
            }
        }
    }
    out
}

/// Turns the `GoTo` that stay inside a list of statements into blocks and loops:
///
/// * to the label that ends the body of a loop (`GoTo NextRow` … `NextRow:` / `Next`) →
///   `continue;`
/// * to a label further down (`GoTo Finally` … `Finally:`) → the statements from the first
///   jump to the label become a block that the jump leaves
///   (`toL: do { … break toL; … } while (false);`)
/// * to a label further up (`Again:` … `GoTo Again`) → the statements from the label to the
///   last jump become a loop that the jump starts again
///   (`againL: while (true) { … continue againL; … break; }`)
///
/// A `GoTo` it cannot turn (into a block, or out of the list its label is in) stays, for the
/// state machine (or a TODO). `in_loop`: `stmts` is the body of a loop.
pub(super) fn jumps(mut stmts: Vec<Stmt>, in_loop: bool) -> Vec<Stmt> {
    // The lists inside first.
    for s in &mut stmts {
        let looped = is_loop(s);
        child_lists(s, &mut |list| {
            *list = jumps(std::mem::take(list), looped);
        });
    }
    // The label that ends the body of the loop.
    let last = stmts
        .iter()
        .rposition(|s| !matches!(s.kind, StmtKind::Nothing));
    if let (true, Some(at)) = (in_loop, last) {
        if let StmtKind::Label(label) = stmts[at].kind.clone() {
            // (A jump from a loop inside would continue that loop.)
            let mut nested = false;
            for s in stmts[..at].iter().filter(|s| is_loop(s)) {
                nested |= jumps_to(std::slice::from_ref(s), &label);
            }
            if !nested && jumps_to(&stmts[..at], &label) {
                each_stmt_mut(&mut stmts[..at], &mut |s| {
                    if matches!(&s.kind, StmtKind::GoTo(l) if l.eq_ignore_ascii_case(&label)) {
                        s.kind = StmtKind::Continue(None);
                    }
                });
            }
        }
    }
    loop {
        // The smallest region first: one inside another is made before it.
        let mut best: Option<(usize, usize, usize, bool)> = None;
        for (at, s) in stmts.iter().enumerate() {
            let StmtKind::Label(label) = &s.kind else {
                continue;
            };
            let holds = |x: &Stmt| jumps_to(std::slice::from_ref(x), label);
            if let Some(first) = stmts[..at].iter().position(holds) {
                if best.is_none_or(|b| at - first < b.0) {
                    best = Some((at - first, first, at, true));
                }
            }
            if let Some(last) = stmts[at + 1..].iter().rposition(holds) {
                let last = at + 1 + last;
                if best.is_none_or(|b| last - at < b.0) {
                    best = Some((last - at, at + 1, last + 1, false));
                }
            }
        }
        let Some((_, mut from, mut to, forward)) = best else {
            break;
        };
        // (A `try` and its `catch` stay together.)
        let is = |s: &Stmt, name: &str| matches!(&s.kind, StmtKind::With { obj: Expr::Ident(m, None), .. } if m == name);
        if is(&stmts[from], CATCH) {
            from -= 1;
        }
        if is(&stmts[to - 1], TRY_CATCH) {
            to += 1;
        }
        let label = match &stmts[if forward { to } else { from - 1 }].kind {
            StmtKind::Label(l) => l.clone(),
            _ => unreachable!(),
        };
        let mut body: Vec<Stmt> = stmts.drain(from..to).collect();
        each_stmt_mut(&mut body, &mut |s| {
            if matches!(&s.kind, StmtKind::GoTo(l) if l.eq_ignore_ascii_case(&label)) {
                s.kind = if forward {
                    StmtKind::Break(label.clone())
                } else {
                    StmtKind::Continue(Some(label.clone()))
                };
            }
        });
        let first = &mut body[0];
        let (line, blank_before) = (first.line, std::mem::take(&mut first.blank_before));
        stmts.insert(
            from,
            Stmt {
                kind: StmtKind::With {
                    obj: Expr::Ident(
                        format!("{}{label}", if forward { BLOCK } else { LOOP }),
                        None,
                    ),
                    body,
                },
                line,
                comment: None,
                blank_before,
            },
        );
    }
    stmts
}

/// Whether statements are left that only the state machine runs: a `GoTo` that `jumps` could
/// not turn, `GoSub`, `Return`, `On … GoTo`, `Resume`, an `On Error` that `restructure`
/// could not turn.
pub(super) fn unstructured(stmts: &[Stmt]) -> bool {
    let mut found = false;
    each_stmt(stmts, &mut |s| {
        found |= matches!(
            s.kind,
            StmtKind::GoTo(_)
                | StmtKind::GoSub(_)
                | StmtKind::Return
                | StmtKind::OnGoTo { .. }
                | StmtKind::Resume(_)
                | StmtKind::OnErrorResumeNext
                | StmtKind::OnErrorGoTo0
                | StmtKind::OnErrorReset
                | StmtKind::OnErrorGoTo(_)
        );
    });
    found
}

/// Marker of a block made by `jumps`, followed by its label.
pub(super) const BLOCK: &str = "\u{0}block:";
/// Marker of a loop made by `jumps`, followed by its label.
pub(super) const LOOP: &str = "\u{0}loop:";

// Markers for the try statements made by `restructure` (reusing `With` nodes).
pub(super) const TRY_RESUME: &str = "\u{0}try_resume";
/// `TRY_RESUME` ended by another `On Error` statement.
pub(super) const TRY_RESUME_OFF: &str = "\u{0}try_resume_off";
pub(super) const TRY_CATCH: &str = "\u{0}try_catch";
pub(super) const CATCH: &str = "\u{0}catch";
