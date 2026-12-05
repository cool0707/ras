//! The lint rules of spec §6 run over a whole function.

use super::*;

impl Checker<'_> {
    pub(super) fn lints(&mut self) {
        self.lint_unload_of_modal_forms();
        self.lint_inline_recursion();
        self.lint_identifier_case();
        self.lint_docs();
    }

    /// `unload(this)` in the code-behind of a form shown by `showModal()` or closed by
    /// `this.close()` (spec §14.11.9): once VBA has unloaded the form, `RAS_ShowModal` cannot
    /// read the result back reliably.
    pub(super) fn lint_unload_of_modal_forms(&mut self) {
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
    pub(super) fn lint_inline_recursion(&mut self) {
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
    pub(super) fn lint_identifier_case(&mut self) {
        let mut seen: HashMap<String, String> = HashMap::new();
        let items = self.prog.user_identifiers();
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
    pub(super) fn lint_docs(&mut self) {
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
