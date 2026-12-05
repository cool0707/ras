//! `GoTo` and `On Error` turned into blocks and try statements, where they can be.

use super::*;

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
pub(super) fn restructure(stmts: &[Stmt]) -> Vec<Stmt> {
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
                let body = restructure(&stmts[i + 1..end]);
                out.push(Stmt {
                    kind: StmtKind::With {
                        obj: Expr::Ident(TRY_RESUME.into(), None),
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
                    out.push(Stmt {
                        kind: StmtKind::Todo(ras_i18n::trf!(
                            "On Error GoTo {label} の飛び先がありません",
                            "the target of On Error GoTo {label} is missing"
                        )),
                        ..s.clone()
                    });
                    i += 1;
                    continue;
                };
                let mut body: Vec<Stmt> = stmts[i + 1..at].to_vec();
                // The `Exit Sub` before the handler.
                if let Some(last) = body
                    .iter()
                    .rposition(|x| !matches!(x.kind, StmtKind::Nothing))
                {
                    if matches!(&body[last].kind, StmtKind::Exit(w) if w == "sub" || w == "function" || w == "property")
                    {
                        body.remove(last);
                    }
                }
                let mut handler: Vec<Stmt> = stmts[at + 1..].to_vec();
                for h in handler.iter_mut() {
                    if let StmtKind::Todo(reason) = &h.kind {
                        if reason.starts_with("Resume") {
                            h.kind = StmtKind::Todo(ras_i18n::tr!("エラー処理の Resume には対応していません（catch の後に処理が続きます）", "Resume in an error handler is not supported (execution continues after the catch)").into());
                        }
                    }
                }
                handler.retain(|h| !matches!(h.kind, StmtKind::Label(_)));
                out.push(Stmt {
                    kind: StmtKind::With {
                        obj: Expr::Ident(TRY_CATCH.into(), None),
                        body: restructure(&body),
                    },
                    ..s.clone()
                });
                out.push(Stmt {
                    kind: StmtKind::With {
                        obj: Expr::Ident(CATCH.into(), None),
                        body: restructure(&handler),
                    },
                    line: stmts[at].line,
                    comment: None,
                    blank_before: false,
                });
                i = stmts.len();
            }
            _ => {
                let mut s = s.clone();
                s.kind = match s.kind {
                    StmtKind::If { arms, els } => StmtKind::If {
                        arms: arms
                            .into_iter()
                            .map(|(c, b)| (c, restructure(&b)))
                            .collect(),
                        els: els.map(|e| restructure(&e)),
                    },
                    StmtKind::For {
                        var,
                        from,
                        to,
                        step,
                        body,
                    } => StmtKind::For {
                        var,
                        from,
                        to,
                        step,
                        body: restructure(&body),
                    },
                    StmtKind::ForEach { var, coll, body } => StmtKind::ForEach {
                        var,
                        coll,
                        body: restructure(&body),
                    },
                    StmtKind::Do { pre, post, body } => StmtKind::Do {
                        pre,
                        post,
                        body: restructure(&body),
                    },
                    StmtKind::With { obj, body } => StmtKind::With {
                        obj,
                        body: restructure(&body),
                    },
                    StmtKind::Select {
                        subject,
                        cases,
                        els,
                    } => StmtKind::Select {
                        subject,
                        cases: cases
                            .into_iter()
                            .map(|(c, b)| (c, restructure(&b)))
                            .collect(),
                        els: els.map(|e| restructure(&e)),
                    },
                    other => other,
                };
                out.push(s);
                i += 1;
            }
        }
    }
    out
}

/// `GoTo L` that jumps forward to a label `L:` of an enclosing list of statements (the usual
/// `GoTo Finally`): the statements before the label become a block that the jump leaves
/// (`toL: do { … break toL; … } while (false);`), and what follows the label follows the block.
pub(super) fn forward_jumps(stmts: Vec<Stmt>) -> Vec<Stmt> {
    pub(super) fn jumps_to(stmts: &[Stmt], label: &str) -> bool {
        let mut found = false;
        each_stmt(stmts, &mut |s| {
            found |= matches!(&s.kind, StmtKind::GoTo(l) if l.eq_ignore_ascii_case(label));
        });
        found
    }
    // The last label that is only jumped to from before it.
    let at = stmts.iter().rposition(|s| match &s.kind {
        StmtKind::Label(l) => {
            let index = stmts
                .iter()
                .position(|x| std::ptr::eq(x, s))
                .unwrap_or_default();
            jumps_to(&stmts[..index], l) && !jumps_to(&stmts[index..], l)
        }
        _ => false,
    });
    let mut out = match at {
        Some(at) => {
            let StmtKind::Label(label) = stmts[at].kind.clone() else {
                unreachable!()
            };
            let mut rest = stmts;
            let after = rest.split_off(at + 1);
            let head = rest.pop().expect("the label");
            let mut out = vec![Stmt {
                kind: StmtKind::With {
                    obj: Expr::Ident(format!("{BLOCK}{label}"), None),
                    body: forward_jumps(rest),
                },
                comment: None,
                ..head
            }];
            out.extend(after);
            return out;
        }
        None => stmts,
    };
    // The lists inside.
    for s in &mut out {
        let kind = std::mem::replace(&mut s.kind, StmtKind::Nothing);
        s.kind = match kind {
            StmtKind::If { arms, els } => StmtKind::If {
                arms: arms
                    .into_iter()
                    .map(|(c, b)| (c, forward_jumps(b)))
                    .collect(),
                els: els.map(forward_jumps),
            },
            StmtKind::For {
                var,
                from,
                to,
                step,
                body,
            } => StmtKind::For {
                var,
                from,
                to,
                step,
                body: forward_jumps(body),
            },
            StmtKind::ForEach { var, coll, body } => StmtKind::ForEach {
                var,
                coll,
                body: forward_jumps(body),
            },
            StmtKind::Do { pre, post, body } => StmtKind::Do {
                pre,
                post,
                body: forward_jumps(body),
            },
            StmtKind::With { obj, body } => StmtKind::With {
                obj,
                body: forward_jumps(body),
            },
            StmtKind::Select {
                subject,
                cases,
                els,
            } => StmtKind::Select {
                subject,
                cases: cases
                    .into_iter()
                    .map(|(c, b)| (c, forward_jumps(b)))
                    .collect(),
                els: els.map(forward_jumps),
            },
            other => other,
        };
    }
    out
}

/// Marker of a block made by `forward_jumps`, followed by its label.
pub(super) const BLOCK: &str = "\u{0}block:";

// Markers for the try statements made by `restructure` (reusing `With` nodes).
pub(super) const TRY_RESUME: &str = "\u{0}try_resume";
pub(super) const TRY_CATCH: &str = "\u{0}try_catch";
pub(super) const CATCH: &str = "\u{0}catch";
