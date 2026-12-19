//! The parser: logical lines into procedures and statements.

use super::*;

pub(super) struct Parser<'a> {
    pub(super) lines: &'a [Line],
    /// Current line and token.
    pub(super) li: usize,
    pub(super) ti: usize,
    /// `Next i, j` closes more than one loop.
    pub(super) pending_next: usize,
    /// Variables declared `WithEvents`.
    pub(super) with_events: Vec<String>,
    /// The VBA is read to be run as it is: `Debug.Print` keeps its items (`DebugPrint`).
    pub(super) run: bool,
}

pub(super) type PResult<T> = Result<T, String>;

impl<'a> Parser<'a> {
    pub(super) fn new(lines: &'a [Line]) -> Parser<'a> {
        Parser {
            lines,
            li: 0,
            ti: 0,
            pending_next: 0,
            with_events: Vec::new(),
            run: false,
        }
    }

    pub(super) fn at_end(&self) -> bool {
        self.li >= self.lines.len()
    }

    pub(super) fn toks(&self) -> &'a [Tok] {
        self.lines.get(self.li).map(|l| &l.toks[..]).unwrap_or(&[])
    }

    pub(super) fn peek(&self) -> Option<&'a Tok> {
        self.toks().get(self.ti)
    }

    pub(super) fn peek_at(&self, n: usize) -> Option<&'a Tok> {
        self.toks().get(self.ti + n)
    }

    pub(super) fn bump(&mut self) -> Option<&'a Tok> {
        let t = self.toks().get(self.ti);
        if t.is_some() {
            self.ti += 1;
        }
        t
    }

    pub(super) fn eat_kw(&mut self, kw: &str) -> bool {
        if self.peek().is_some_and(|t| t.is_kw(kw)) {
            self.ti += 1;
            true
        } else {
            false
        }
    }

    pub(super) fn eat_op(&mut self, op: &str) -> bool {
        if self.peek().is_some_and(|t| t.is_op(op)) {
            self.ti += 1;
            true
        } else {
            false
        }
    }

    pub(super) fn expect_op(&mut self, op: &str) -> PResult<()> {
        if self.eat_op(op) {
            Ok(())
        } else {
            Err(ras_i18n::trf!("`{op}` がありません", "`{op}` is missing"))
        }
    }

    /// End of the current statement: end of line, `:` or (in a single-line `If`) `Else`.
    pub(super) fn at_stmt_end(&self) -> bool {
        matches!(self.peek(), None | Some(Tok::Colon))
    }

    pub(super) fn next_line(&mut self) {
        self.li += 1;
        self.ti = 0;
    }

    /// Moves past the end of the current statement.
    pub(super) fn finish_stmt(&mut self) {
        if self.peek() == Some(&Tok::Colon) {
            self.ti += 1;
            if self.peek().is_none() {
                self.next_line();
            }
        } else {
            self.next_line();
        }
    }

    /// Whether the statement at the cursor starts with these keywords.
    pub(super) fn starts_with(&self, kws: &[&str]) -> bool {
        kws.iter()
            .enumerate()
            .all(|(i, kw)| self.peek_at(i).is_some_and(|t| t.is_kw(kw)))
    }

    pub(super) fn ident(&mut self) -> PResult<(String, Option<char>)> {
        match self.bump() {
            Some(Tok::Word(w, s)) => Ok((w.clone(), *s)),
            Some(Tok::Bracketed(w)) => Ok((w.clone(), None)),
            _ => Err(ras_i18n::tr!("名前がありません", "a name is missing").into()),
        }
    }

    pub(super) fn module(&mut self) -> Vec<Item> {
        let mut items = Vec::new();
        while !self.at_end() {
            let start = self.li;
            if self.ti == 0 && self.lines[self.li].bad {
                items.push(Item::Todo {
                    from: start,
                    to: start,
                    reason: ras_i18n::tr!("読み取れない行です", "cannot read this line").into(),
                });
                self.next_line();
                continue;
            }
            if self.toks().is_empty() {
                items.push(Item::Stmt(self.comment_stmt()));
                continue;
            }
            let mut j = 0;
            let mut vis = None;
            while let Some(Tok::Word(w, None)) = self.peek_at(j) {
                let lw = w.to_ascii_lowercase();
                if ["public", "private", "friend", "global", "static"].contains(&lw.as_str()) {
                    if lw != "static" {
                        vis = Some(w.clone());
                    }
                    j += 1;
                } else {
                    break;
                }
            }
            let head = self.peek_at(j).cloned();
            let kw = |k: &str| head.as_ref().is_some_and(|t| t.is_kw(k));
            if kw("Sub") || kw("Function") || kw("Property") {
                match self.procedure() {
                    Ok(p) => items.push(Item::Proc(p)),
                    Err(reason) => {
                        let to = self.skip_to_end_of_proc(start);
                        items.push(Item::Todo {
                            from: start,
                            to,
                            reason,
                        });
                    }
                }
                continue;
            }
            if kw("Enum") {
                match self.enumeration(vis.as_deref()) {
                    Ok(e) => items.push(e),
                    Err(reason) => {
                        let to = self.skip_to("End", "Enum", start);
                        items.push(Item::Todo {
                            from: start,
                            to,
                            reason,
                        });
                    }
                }
                continue;
            }
            if kw("Type") {
                // (A `Type` without `Private` is public.)
                let public = !vis
                    .as_deref()
                    .is_some_and(|v| v.eq_ignore_ascii_case("private"));
                match self.user_type(j + 1, start, public) {
                    Ok(item) => items.push(item),
                    Err(reason) => {
                        let to = self.skip_to("End", "Type", start);
                        items.push(Item::Todo {
                            from: start,
                            to,
                            reason,
                        });
                    }
                }
                continue;
            }
            if kw("Option") {
                // (`Option Base 1` is read by the emitter; `Option Explicit` has no counterpart.
                // Run as it is, `Option Compare Text` is: the emitter compares as text.)
                if self.starts_with(&["Option", "Compare", "Text"]) && !self.run {
                    items.push(Item::Todo {
                        from: start,
                        to: start,
                        reason: ras_i18n::tr!(
                            "Option Compare Text には対応していません（文字列の比較は大文字と小文字を区別します）",
                            "Option Compare Text is not supported (strings are compared case-sensitively)"
                        )
                        .into(),
                    });
                }
                self.next_line();
                continue;
            }
            // `Attribute x.VB_VarHelpID = -1`: what the VBE keeps with a `WithEvents` variable.
            if kw("Attribute") {
                self.next_line();
                continue;
            }
            if kw("Declare") {
                let signature = self.declare_signature().ok();
                self.li = start;
                self.next_line();
                items.push(Item::Declare {
                    line: start,
                    signature,
                });
                continue;
            }
            if kw("Event") {
                let signature = self.event_signature();
                self.li = start;
                self.next_line();
                items.push(match signature {
                    Ok(p) => Item::Event(p),
                    Err(reason) => Item::Todo {
                        from: start,
                        to: start,
                        reason,
                    },
                });
                continue;
            }
            if kw("Implements") {
                items.push(Item::Todo {
                    from: start,
                    to: start,
                    reason: ras_i18n::tr!(
                        "Implements には対応していません",
                        "Implements is not supported"
                    )
                    .into(),
                });
                self.next_line();
                continue;
            }
            // Module-level declarations and anything else.
            let stmt = self.statement();
            items.push(Item::Stmt(stmt));
        }
        items
    }

    pub(super) fn comment_stmt(&mut self) -> Stmt {
        let line = &self.lines[self.li];
        let s = Stmt {
            kind: StmtKind::Nothing,
            line: self.li,
            comment: line.comment.clone(),
            blank_before: line.blank_before,
        };
        self.next_line();
        s
    }

    /// Skips to the line that starts with `End <what>`; returns its index.
    pub(super) fn skip_to(&mut self, end: &str, what: &str, from: usize) -> usize {
        self.li = from;
        self.ti = 0;
        while !self.at_end() {
            let hit = self.starts_with(&[end, what]);
            let at = self.li;
            self.next_line();
            if hit {
                return at;
            }
        }
        self.lines.len().saturating_sub(1)
    }

    /// `Type Name` (the name at token `at` of line `from`), its fields and `End Type`.
    pub(super) fn user_type(&mut self, at: usize, from: usize, public: bool) -> PResult<Item> {
        self.li = from;
        self.ti = at;
        let (name, _) = self.ident()?;
        self.end_of_stmt()?;
        let mut fields = Vec::new();
        loop {
            if self.at_end() {
                return Err(ras_i18n::tr!("End Type がありません", "End Type is missing").into());
            }
            if self.toks().is_empty() {
                self.next_line();
                continue;
            }
            if self.starts_with(&["End", "Type"]) {
                let to = self.li;
                self.next_line();
                return Ok(Item::Type {
                    name,
                    public,
                    fields,
                    from,
                    to,
                });
            }
            let comment = self.lines[self.li].comment.clone();
            let (field, suffix) = self.ident()?;
            let mut v = VarDecl {
                name: field,
                suffix,
                ty: None,
                dims: None,
                value: None,
            };
            if self.eat_op("(") {
                v.dims = Some(self.bounds()?);
            }
            if self.eat_kw("As") {
                v.ty = Some(self.type_name()?);
            }
            self.end_of_stmt()?;
            fields.push((v, comment));
        }
    }

    pub(super) fn skip_to_end_of_proc(&mut self, from: usize) -> usize {
        self.li = from;
        self.ti = 0;
        while !self.at_end() {
            let hit = self.starts_with(&["End", "Sub"])
                || self.starts_with(&["End", "Function"])
                || self.starts_with(&["End", "Property"]);
            let at = self.li;
            self.next_line();
            if hit {
                return at;
            }
        }
        self.lines.len().saturating_sub(1)
    }

    pub(super) fn type_name(&mut self) -> PResult<TypeName> {
        let new = self.eat_kw("New");
        let (mut name, _) = self.ident()?;
        while self.eat_op(".") {
            let (part, _) = self.ident()?;
            name = format!("{name}.{part}");
        }
        if self.eat_op("*") {
            // `String * 10`
            self.bump();
        }
        Ok(TypeName { name, new })
    }

    pub(super) fn procedure(&mut self) -> PResult<Proc> {
        let line = self.li;
        let mut vis = None;
        let mut is_static = false;
        loop {
            if let Some(Tok::Word(w, None)) = self.peek() {
                let lw = w.to_ascii_lowercase();
                if ["public", "private", "friend"].contains(&lw.as_str()) {
                    vis = Some(w.clone());
                    self.ti += 1;
                    continue;
                }
                if lw == "static" {
                    is_static = true;
                    self.ti += 1;
                    continue;
                }
            }
            break;
        }
        let kind = if self.eat_kw("Sub") {
            "Sub".to_string()
        } else if self.eat_kw("Function") {
            "Function".to_string()
        } else if self.eat_kw("Property") {
            match self.ident()?.0.to_ascii_lowercase().as_str() {
                "get" => "Get".into(),
                "let" => "Let".into(),
                "set" => "Set".into(),
                _ => {
                    return Err(ras_i18n::tr!(
                        "Property の種類が不明です",
                        "unknown kind of Property"
                    )
                    .into())
                }
            }
        } else {
            return Err(
                ras_i18n::tr!("プロシージャを読めません", "cannot read the procedure").into(),
            );
        };
        let (name, suffix) = self.ident()?;
        let mut params = Vec::new();
        if self.eat_op("(") && !self.eat_op(")") {
            loop {
                params.push(self.param()?);
                if self.eat_op(")") {
                    break;
                }
                self.expect_op(",")?;
            }
        }
        let mut ret = None;
        let mut ret_array = false;
        if self.eat_kw("As") {
            ret = Some(self.type_name()?);
            if self.eat_op("(") {
                self.expect_op(")")?;
                ret_array = true;
            }
        }
        if !self.at_stmt_end() {
            return Err(ras_i18n::tr!(
                "プロシージャの宣言を読めません",
                "cannot read the procedure's declaration"
            )
            .into());
        }
        self.finish_stmt();
        let end_kw = match kind.as_str() {
            "Sub" => "Sub",
            "Function" => "Function",
            _ => "Property",
        };
        let body = self.block(&|p| p.starts_with(&["End", end_kw]))?;
        if self.at_end() {
            return Err(ras_i18n::trf!(
                "End {end_kw} がありません",
                "End {end_kw} is missing"
            ));
        }
        let end = self.li;
        self.finish_stmt();
        Ok(Proc {
            kind,
            vis,
            is_static,
            name,
            suffix,
            params,
            ret,
            ret_array,
            body,
            line,
            end,
        })
    }

    /// The signature of a `Declare` statement on the current line, as a procedure without a
    /// body: `[Private] Declare [PtrSafe] Function Name Lib "x" [Alias "y"] (params) As T`.
    pub(super) fn declare_signature(&mut self) -> PResult<Proc> {
        let line = self.li;
        let mut vis = None;
        while let Some(Tok::Word(w, None)) = self.peek() {
            if w.eq_ignore_ascii_case("Declare") {
                break;
            }
            vis = Some(w.clone());
            self.ti += 1;
        }
        if !self.eat_kw("Declare") {
            return Err(ras_i18n::tr!("Declare を読めません", "cannot read Declare").into());
        }
        self.eat_kw("PtrSafe");
        let kind = if self.eat_kw("Function") {
            "Function"
        } else if self.eat_kw("Sub") {
            "Sub"
        } else {
            return Err(ras_i18n::tr!("Declare を読めません", "cannot read Declare").into());
        };
        let (name, suffix) = self.ident()?;
        if !self.eat_kw("Lib") {
            return Err(ras_i18n::tr!("Declare の Lib がありません", "Declare has no Lib").into());
        }
        self.bump();
        if self.eat_kw("Alias") {
            self.bump();
        }
        let mut params = Vec::new();
        if self.eat_op("(") && !self.eat_op(")") {
            loop {
                params.push(self.param()?);
                if self.eat_op(")") {
                    break;
                }
                self.expect_op(",")?;
            }
        }
        let mut ret = None;
        let mut ret_array = false;
        if self.eat_kw("As") {
            ret = Some(self.type_name()?);
            if self.eat_op("(") {
                self.expect_op(")")?;
                ret_array = true;
            }
        }
        if !self.at_stmt_end() {
            return Err(ras_i18n::tr!("Declare を読めません", "cannot read Declare").into());
        }
        Ok(Proc {
            kind: kind.into(),
            vis,
            is_static: false,
            name,
            suffix,
            params,
            ret,
            ret_array,
            body: Vec::new(),
            line,
            end: line,
        })
    }

    /// `[Public] Event Name(parameters)`.
    pub(super) fn event_signature(&mut self) -> PResult<Proc> {
        let line = self.li;
        while let Some(Tok::Word(w, None)) = self.peek() {
            if w.eq_ignore_ascii_case("Event") {
                break;
            }
            self.ti += 1;
        }
        if !self.eat_kw("Event") {
            return Err(ras_i18n::tr!("Event を読めません", "cannot read Event").into());
        }
        let (name, suffix) = self.ident()?;
        let mut params = Vec::new();
        if self.eat_op("(") && !self.eat_op(")") {
            loop {
                params.push(self.param()?);
                if self.eat_op(")") {
                    break;
                }
                self.expect_op(",")?;
            }
        }
        if !self.at_stmt_end() {
            return Err(ras_i18n::tr!("Event を読めません", "cannot read Event").into());
        }
        Ok(Proc {
            kind: "Sub".into(),
            vis: None,
            is_static: false,
            name,
            suffix,
            params,
            ret: None,
            ret_array: false,
            body: Vec::new(),
            line,
            end: line,
        })
    }

    pub(super) fn param(&mut self) -> PResult<Param> {
        let mut p = Param {
            name: String::new(),
            suffix: None,
            byval: None,
            optional: false,
            paramarray: false,
            ty: None,
            array: false,
            default: None,
        };
        loop {
            if self.eat_kw("Optional") {
                p.optional = true;
            } else if self.eat_kw("ByVal") {
                p.byval = Some(true);
            } else if self.eat_kw("ByRef") {
                p.byval = Some(false);
            } else if self.eat_kw("ParamArray") {
                p.paramarray = true;
            } else {
                break;
            }
        }
        let (name, suffix) = self.ident()?;
        p.name = name;
        p.suffix = suffix;
        if self.eat_op("(") {
            self.expect_op(")")?;
            p.array = true;
        }
        if self.eat_kw("As") {
            p.ty = Some(self.type_name()?);
        }
        if self.eat_op("=") {
            p.default = Some(self.expr()?);
        }
        Ok(p)
    }

    pub(super) fn enumeration(&mut self, vis: Option<&str>) -> PResult<Item> {
        let line = self.li;
        while !self.eat_kw("Enum") {
            self.bump()
                .ok_or(ras_i18n::tr!("Enum を読めません", "cannot read Enum"))?;
        }
        let (name, _) = self.ident()?;
        self.next_line();
        let mut members = Vec::new();
        while !self.at_end() && !self.starts_with(&["End", "Enum"]) {
            let comment = self.lines[self.li].comment.clone();
            if self.toks().is_empty() {
                self.next_line();
                continue;
            }
            let (m, _) = self.ident()?;
            let value = if self.eat_op("=") {
                Some(self.expr()?)
            } else {
                None
            };
            members.push((m, value, comment));
            self.next_line();
        }
        if self.at_end() {
            return Err(ras_i18n::tr!("End Enum がありません", "End Enum is missing").into());
        }
        self.next_line();
        Ok(Item::Enum {
            name,
            public: vis.is_some_and(|v| v.eq_ignore_ascii_case("public")),
            members,
            line,
        })
    }

    /// Statements until `stop` holds at the start of a statement.
    pub(super) fn block(&mut self, stop: &dyn Fn(&Parser) -> bool) -> PResult<Vec<Stmt>> {
        let mut out = Vec::new();
        loop {
            if self.at_end() || self.pending_next > 0 {
                return Ok(out);
            }
            if self.ti == 0 {
                if self.lines[self.li].bad {
                    let line = &self.lines[self.li];
                    out.push(Stmt {
                        kind: StmtKind::Todo(
                            ras_i18n::tr!("読み取れない行です", "cannot read this line").into(),
                        ),
                        line: self.li,
                        comment: None,
                        blank_before: line.blank_before,
                    });
                    self.next_line();
                    continue;
                }
                if let Some(label) = self.lines[self.li].label.clone() {
                    let line = &self.lines[self.li];
                    out.push(Stmt {
                        kind: StmtKind::Label(label),
                        line: self.li,
                        comment: None,
                        blank_before: line.blank_before,
                    });
                }
                if self.toks().is_empty() {
                    let line = &self.lines[self.li];
                    if line.comment.is_some() || line.label.is_none() {
                        out.push(self.comment_stmt());
                    } else {
                        self.next_line();
                    }
                    continue;
                }
            }
            if stop(self) {
                return Ok(out);
            }
            out.push(self.statement());
        }
    }

    /// One statement; problems become a `Todo` that covers the rest of the line.
    pub(super) fn statement(&mut self) -> Stmt {
        let li = self.li;
        let first = self.ti == 0;
        let line = &self.lines[li];
        let blank_before = first && line.blank_before;
        let save = (self.li, self.ti);
        let kind = match self.statement_kind() {
            Ok(k) => k,
            Err(reason) => {
                // Skip the rest of the line.
                if self.li == save.0 {
                    self.next_line();
                }
                StmtKind::Todo(reason)
            }
        };
        // The comment belongs to the last statement of its line.
        let comment = if self.li != li {
            self.lines[li].comment.clone()
        } else {
            None
        };
        Stmt {
            kind,
            line: li,
            comment,
            blank_before,
        }
    }

    /// Parses a statement and moves past its end.
    pub(super) fn statement_kind(&mut self) -> PResult<StmtKind> {
        let Some(head) = self.peek().cloned() else {
            self.finish_stmt();
            return Ok(StmtKind::Nothing);
        };
        let kw = |k: &str| head.is_kw(k);
        // `Attribute Foo.VB_Description = "…"` in a procedure: an attribute of it, which the
        // code pane does not show.
        if kw("Attribute")
            && self.peek_at(2).is_some_and(|t| t.is_op("."))
            && matches!(self.peek_at(3), Some(Tok::Word(w, _)) if w.get(..3).is_some_and(|p| p.eq_ignore_ascii_case("VB_")))
        {
            self.next_line();
            return Ok(StmtKind::Nothing);
        }
        if kw("Dim") || kw("Private") || kw("Public") || kw("Global") || kw("Static") || kw("Const")
        {
            let mut is_static = false;
            let mut is_const = false;
            let mut with_events = false;
            while let Some(Tok::Word(w, None)) = self.peek() {
                match w.to_ascii_lowercase().as_str() {
                    "dim" | "private" | "public" | "global" => self.ti += 1,
                    "static" => {
                        is_static = true;
                        self.ti += 1;
                    }
                    "const" => {
                        is_const = true;
                        self.ti += 1;
                    }
                    // The events of the object the variable holds: `@on("<variable>.<Event>")`.
                    "withevents" => {
                        with_events = true;
                        self.ti += 1;
                    }
                    _ => break,
                }
            }
            let mut vars = Vec::new();
            loop {
                let (name, suffix) = self.ident()?;
                if with_events {
                    self.with_events.push(name.clone());
                }
                let mut v = VarDecl {
                    name,
                    suffix,
                    ty: None,
                    dims: None,
                    value: None,
                };
                if self.eat_op("(") {
                    v.dims = Some(self.bounds()?);
                }
                if self.eat_kw("As") {
                    v.ty = Some(self.type_name()?);
                }
                if is_const {
                    self.expect_op("=")?;
                    v.value = Some(self.expr()?);
                }
                vars.push(v);
                if !self.eat_op(",") {
                    break;
                }
            }
            self.end_of_stmt()?;
            return Ok(if is_const {
                StmtKind::Const(vars)
            } else {
                StmtKind::Dim { vars, is_static }
            });
        }
        if kw("If") {
            return self.if_stmt();
        }
        if kw("Select") {
            return self.select_stmt();
        }
        if kw("For") {
            return self.for_stmt();
        }
        if kw("Do") {
            self.ti += 1;
            let pre = self.loop_cond()?;
            self.end_of_stmt()?;
            let body = self.block(&|p| p.starts_with(&["Loop"]))?;
            if self.at_end() {
                return Err(ras_i18n::tr!("Loop がありません", "Loop is missing").into());
            }
            self.ti += 1;
            let post = self.loop_cond()?;
            self.end_of_stmt()?;
            return Ok(StmtKind::Do { pre, post, body });
        }
        if kw("While") {
            self.ti += 1;
            let cond = self.expr()?;
            self.end_of_stmt()?;
            let body = self.block(&|p| p.starts_with(&["Wend"]))?;
            if self.at_end() {
                return Err(ras_i18n::tr!("Wend がありません", "Wend is missing").into());
            }
            self.ti += 1;
            self.end_of_stmt()?;
            return Ok(StmtKind::Do {
                pre: Some((false, cond)),
                post: None,
                body,
            });
        }
        if kw("With") {
            self.ti += 1;
            let obj = self.expr()?;
            self.end_of_stmt()?;
            let body = self.block(&|p| p.starts_with(&["End", "With"]))?;
            if self.at_end() {
                return Err(ras_i18n::tr!("End With がありません", "End With is missing").into());
            }
            self.ti += 2;
            self.end_of_stmt()?;
            return Ok(StmtKind::With { obj, body });
        }
        if kw("Exit") {
            self.ti += 1;
            let (what, _) = self.ident()?;
            self.end_of_stmt()?;
            return Ok(StmtKind::Exit(what.to_ascii_lowercase()));
        }
        if kw("On") {
            self.ti += 1;
            if self.eat_kw("Error") {
                if self.eat_kw("Resume") && self.eat_kw("Next") {
                    self.end_of_stmt()?;
                    return Ok(StmtKind::OnErrorResumeNext);
                }
                if self.eat_kw("GoTo") {
                    let minus = self.eat_op("-");
                    let target = match self.bump() {
                        Some(Tok::Num(n, _)) => n.clone(),
                        Some(Tok::Word(w, _)) if !minus => w.clone(),
                        _ => {
                            return Err(ras_i18n::tr!(
                                "On Error GoTo の飛び先がありません",
                                "On Error GoTo has no target"
                            )
                            .into())
                        }
                    };
                    self.end_of_stmt()?;
                    return Ok(match (minus, target.as_str()) {
                        (true, _) => StmtKind::OnErrorReset,
                        (false, "0") => StmtKind::OnErrorGoTo0,
                        _ => StmtKind::OnErrorGoTo(target),
                    });
                }
                return Err(ras_i18n::tr!(
                    "この On Error は読めません",
                    "cannot read this On Error"
                )
                .into());
            }
            // `On n GoTo a, b, c` / `On n GoSub a, b, c`
            let subject = self.expr()?;
            let gosub = if self.eat_kw("GoSub") {
                true
            } else if self.eat_kw("GoTo") {
                false
            } else {
                return Err(ras_i18n::tr!(
                    "On … GoTo / GoSub を読めません",
                    "cannot read On … GoTo / GoSub"
                )
                .into());
            };
            let mut labels = Vec::new();
            loop {
                labels.push(self.label()?);
                if !self.eat_op(",") {
                    break;
                }
            }
            self.end_of_stmt()?;
            return Ok(StmtKind::OnGoTo {
                subject,
                labels,
                gosub,
            });
        }
        if kw("GoTo") || kw("GoSub") {
            let gosub = kw("GoSub");
            self.ti += 1;
            let label = self.label()?;
            self.end_of_stmt()?;
            return Ok(if gosub {
                StmtKind::GoSub(label)
            } else {
                StmtKind::GoTo(label)
            });
        }
        if kw("Return") {
            self.ti += 1;
            self.end_of_stmt()?;
            return Ok(StmtKind::Return);
        }
        if kw("Resume") {
            self.ti += 1;
            let how = if self.eat_kw("Next") {
                Resume::Next
            } else if self.at_stmt_end() || self.peek().is_some_and(|t| t.is_kw("Else")) {
                Resume::Same
            } else {
                match self.label()? {
                    // `Resume 0` is `Resume`.
                    l if l == "0" => Resume::Same,
                    l => Resume::Label(l),
                }
            };
            self.end_of_stmt()?;
            return Ok(StmtKind::Resume(how));
        }
        if kw("ReDim") {
            self.ti += 1;
            let preserve = self.eat_kw("Preserve");
            let mut vars = Vec::new();
            loop {
                let (name, suffix) = self.ident()?;
                let mut target = Expr::Ident(name, suffix);
                while self.eat_op(".") {
                    let (member, _) = self.ident()?;
                    target = Expr::Member(Some(Box::new(target)), member);
                }
                self.expect_op("(")?;
                let bounds = self.bounds()?;
                if self.eat_kw("As") {
                    self.type_name()?;
                }
                vars.push((target, bounds));
                if !self.eat_op(",") {
                    break;
                }
            }
            self.end_of_stmt()?;
            return Ok(StmtKind::ReDim { preserve, vars });
        }
        if kw("Erase") {
            self.ti += 1;
            let mut vars = Vec::new();
            loop {
                vars.push(self.postfix()?);
                if !self.eat_op(",") {
                    break;
                }
            }
            self.end_of_stmt()?;
            return Ok(StmtKind::Erase(vars));
        }
        if kw("Stop") {
            self.ti += 1;
            self.end_of_stmt()?;
            return Ok(StmtKind::Stop);
        }
        let alone = self
            .peek_at(1)
            .is_none_or(|t| *t == Tok::Colon || t.is_kw("Else"));
        // Run as it is: the whole program ends (`vbaEnd()`, `target.vba-run`).
        if kw("End") && alone && self.run {
            self.ti += 1;
            self.end_of_stmt()?;
            return Ok(StmtKind::Call(Expr::Call(
                Box::new(Expr::Ident("vbaEnd".into(), None)),
                Vec::new(),
            )));
        }
        if kw("End") && self.peek_at(1).is_none_or(|t| *t == Tok::Colon) {
            return Err(ras_i18n::tr!(
                "End（プログラム全体の終了）には対応していません",
                "End (ending the whole program) is not supported"
            )
            .into());
        }
        // `RaiseEvent Changed(1)`: a call of the class's `event Changed(index: int);`.
        if kw("RaiseEvent") {
            self.ti += 1;
            let e = self.postfix()?;
            self.end_of_stmt()?;
            return Ok(StmtKind::Call(e));
        }
        // `LSet s = x` / `RSet s = x`: `x` in the length of `s`, padded with spaces on the
        // right (left). (`LSet` between variables of user-defined types is not this.)
        if kw("LSet") || kw("RSet") {
            let left = kw("LSet");
            self.ti += 1;
            let target = self.postfix()?;
            self.expect_op("=")?;
            let value = self.expr()?;
            self.end_of_stmt()?;
            let call = |name: &str, args: Vec<Expr>| {
                Expr::Call(
                    Box::new(Expr::Ident(name.into(), None)),
                    args.into_iter()
                        .map(|a| Arg {
                            name: None,
                            value: Some(a),
                        })
                        .collect(),
                )
            };
            let length = call("Len", vec![target.clone()]);
            let pad = call("Space", vec![length.clone()]);
            let value = match value {
                Expr::Binary(..) => Expr::Paren(Box::new(value)),
                other => other,
            };
            let value = if left {
                call(
                    "Left",
                    vec![
                        Expr::Binary("&".into(), Box::new(value), Box::new(pad)),
                        length,
                    ],
                )
            } else {
                call(
                    "Right",
                    vec![
                        Expr::Binary("&".into(), Box::new(pad), Box::new(value)),
                        length,
                    ],
                )
            };
            return Ok(StmtKind::Assign {
                target,
                value,
                set: false,
            });
        }
        if let Some(k) = self.file_statement()? {
            return Ok(k);
        }
        if kw("Set") || kw("Let") {
            let set = kw("Set");
            self.ti += 1;
            let target = self.postfix()?;
            self.expect_op("=")?;
            let value = self.expr()?;
            self.end_of_stmt()?;
            return Ok(StmtKind::Assign { target, value, set });
        }
        if kw("Call") {
            self.ti += 1;
            let e = self.postfix()?;
            self.end_of_stmt()?;
            return Ok(StmtKind::Call(e));
        }
        if self.run
            && self.peek().is_some_and(|t| t.is_kw("Debug"))
            && self.peek_at(1).is_some_and(|t| t.is_op("."))
            && self.peek_at(2).is_some_and(|t| t.is_kw("Print"))
        {
            self.ti += 3;
            return self.debug_print();
        }
        // An assignment or a call.
        let target = self.postfix()?;
        if self.eat_op("=") {
            let value = self.expr()?;
            self.end_of_stmt()?;
            return Ok(StmtKind::Assign {
                target,
                value,
                set: false,
            });
        }
        if self.at_stmt_end() || self.peek().is_some_and(|t| t.is_kw("Else")) {
            self.end_of_stmt()?;
            return Ok(StmtKind::Call(target));
        }
        // `Debug.Print a; b, c`: `;` joins what it separates, `,` goes to the next column.
        let debug_print = matches!(&target, Expr::Member(Some(o), m)
            if m.eq_ignore_ascii_case("Print") && matches!(&**o, Expr::Ident(d, None) if d.eq_ignore_ascii_case("Debug")));
        if debug_print && self.print_has_semicolon() {
            let mut text: Option<Expr> = None;
            let join = |text: &mut Option<Expr>, e: Expr| {
                *text = Some(match text.take() {
                    None => e,
                    Some(t) => Expr::Binary("&".into(), Box::new(t), Box::new(e)),
                });
            };
            while !self.at_stmt_end() && !self.peek().is_some_and(|t| t.is_kw("Else")) {
                if self.eat_op(";") {
                    continue;
                }
                if self.eat_op(",") {
                    join(&mut text, Expr::Ident("vbTab".into(), None));
                    continue;
                }
                let mut e = self.expr()?;
                // `Spc(n)`: n spaces; `Tab(n)`: the column n (a tab here).
                if let Expr::Call(callee, args) = &e {
                    if let Expr::Ident(n, None) = &**callee {
                        if n.eq_ignore_ascii_case("Spc") {
                            e = Expr::Call(
                                Box::new(Expr::Ident("Space".into(), None)),
                                args.clone(),
                            );
                        } else if n.eq_ignore_ascii_case("Tab") {
                            e = Expr::Ident("vbTab".into(), None);
                        }
                    }
                }
                join(&mut text, e);
            }
            self.end_of_stmt()?;
            let args = vec![Arg {
                name: None,
                value: Some(text.unwrap_or(Expr::Str(String::new()))),
            }];
            return Ok(StmtKind::Call(Expr::Call(Box::new(target), args)));
        }
        // `Foo a, b`: arguments without parentheses.
        let (callee, mut args) = match target {
            // `Foo (a), b`: the parentheses belonged to the first argument.
            Expr::Call(callee, inner)
                if self.peek().is_some_and(|t| t.is_op(","))
                    && inner.len() == 1
                    && inner[0].name.is_none() =>
            {
                (
                    *callee,
                    vec![Arg {
                        name: None,
                        value: inner[0].value.clone().map(|v| Expr::Paren(Box::new(v))),
                    }],
                )
            }
            other => (other, Vec::new()),
        };
        if !args.is_empty() {
            self.expect_op(",")?;
        }
        loop {
            if self.peek().is_some_and(|t| t.is_op(",")) {
                args.push(Arg {
                    name: None,
                    value: None,
                });
                self.ti += 1;
                continue;
            }
            args.push(self.arg()?);
            if !self.eat_op(",") {
                break;
            }
            if self.at_stmt_end() {
                args.push(Arg {
                    name: None,
                    value: None,
                });
                break;
            }
        }
        self.end_of_stmt()?;
        Ok(StmtKind::Call(Expr::Call(Box::new(callee), args)))
    }

    /// The bounds of an array after `(`, up to and including `)`: `(lower, upper)` for each
    /// dimension (`1 To n`, or `n` alone). Empty for `()`.
    pub(super) fn bounds(&mut self) -> PResult<Vec<(Option<Expr>, Expr)>> {
        let mut dims = Vec::new();
        if self.eat_op(")") {
            return Ok(dims);
        }
        loop {
            let first = self.expr()?;
            if self.eat_kw("To") {
                dims.push((Some(first), self.expr()?));
            } else {
                dims.push((None, first));
            }
            if self.eat_op(")") {
                return Ok(dims);
            }
            self.expect_op(",")?;
        }
    }

    /// The statements of the files opened by number; `None` when the statement is not one.
    pub(super) fn file_statement(&mut self) -> PResult<Option<StmtKind>> {
        let Some(Tok::Word(head, None)) = self.peek().cloned() else {
            return Ok(None);
        };
        let head = head.to_ascii_lowercase();
        let next = self.peek_at(1).cloned();
        let hash_next = next.as_ref().is_some_and(|t| t.is_op("#"));
        // `Name = …`, `Width = …`: variables, not the statements.
        let assigns = next
            .as_ref()
            .is_some_and(|t| t.is_op("=") || t.is_op(".") || t.is_op("(") || t.is_op("!"));
        let has_word = |p: &Self, w: &str| {
            p.toks()[p.ti..]
                .iter()
                .take_while(|t| **t != Tok::Colon)
                .any(|t| t.is_kw(w))
        };
        let file = |args: Vec<FileArg>, func: &'static str| StmtKind::File {
            func,
            args,
            result: None,
        };
        let kind = match head.as_str() {
            "open" if !assigns && has_word(self, "For") => {
                self.ti += 1;
                let path = self.expr()?;
                if !self.eat_kw("For") {
                    return Err(
                        ras_i18n::tr!("Open … For を読めません", "cannot read Open … For").into(),
                    );
                }
                let (mode, _) = self.ident()?;
                let mode = match mode.to_ascii_lowercase().as_str() {
                    "input" => "forInput",
                    "output" => "forOutput",
                    "append" => "forAppend",
                    "binary" => "forBinary",
                    "random" => "forRandom",
                    _ => {
                        return Err(ras_i18n::trf!(
                            "Open のモード `{mode}` を読めません",
                            "cannot read the Open mode `{mode}`"
                        ))
                    }
                };
                let mut access = None;
                if self.eat_kw("Access") {
                    access = Some(if self.eat_kw("Read") {
                        if self.eat_kw("Write") {
                            "accessReadWrite"
                        } else {
                            "accessRead"
                        }
                    } else if self.eat_kw("Write") {
                        "accessWrite"
                    } else {
                        return Err(ras_i18n::tr!(
                            "Open … Access を読めません",
                            "cannot read Open … Access"
                        )
                        .into());
                    });
                }
                let mut share = None;
                if self.eat_kw("Shared") {
                    share = Some("lockShared");
                } else if self.eat_kw("Lock") {
                    share = Some(if self.eat_kw("Read") {
                        if self.eat_kw("Write") {
                            "lockReadWrite"
                        } else {
                            "lockRead"
                        }
                    } else if self.eat_kw("Write") {
                        "lockWrite"
                    } else {
                        return Err(ras_i18n::tr!(
                            "Open … Lock を読めません",
                            "cannot read Open … Lock"
                        )
                        .into());
                    });
                }
                if !self.eat_kw("As") {
                    return Err(
                        ras_i18n::tr!("Open … As を読めません", "cannot read Open … As").into(),
                    );
                }
                let n = self.file_number()?;
                let len = if self.eat_kw("Len") {
                    self.expect_op("=")?;
                    Some(self.expr()?)
                } else {
                    None
                };
                let mut args = vec![FileArg::Value(n), FileArg::Value(path), FileArg::Word(mode)];
                if access.is_some() || share.is_some() || len.is_some() {
                    args.push(FileArg::Word(access.unwrap_or("accessDefault")));
                }
                if share.is_some() || len.is_some() {
                    args.push(FileArg::Word(share.unwrap_or("lockDefault")));
                }
                if let Some(len) = len {
                    args.push(FileArg::Value(len));
                }
                file(args, "fileOpen")
            }
            "close" if !assigns => {
                self.ti += 1;
                let mut args = Vec::new();
                if !self.at_stmt_end() {
                    loop {
                        args.push(FileArg::Value(self.file_number()?));
                        if !self.eat_op(",") {
                            break;
                        }
                    }
                }
                file(args, "fileClose")
            }
            "reset" if next.is_none() || next == Some(Tok::Colon) => {
                self.ti += 1;
                file(vec![], "reset")
            }
            "name" if !assigns && has_word(self, "As") => {
                self.ti += 1;
                let from = self.expr()?;
                if !self.eat_kw("As") {
                    return Err(
                        ras_i18n::tr!("Name … As を読めません", "cannot read Name … As").into(),
                    );
                }
                let to = self.expr()?;
                file(vec![FileArg::Value(from), FileArg::Value(to)], "rename")
            }
            "print" if hash_next => {
                self.ti += 1;
                let n = self.file_number()?;
                let mut args = vec![FileArg::Value(n)];
                let mut newline = true;
                if self.eat_op(",") {
                    while !self.at_stmt_end() && !self.peek().is_some_and(|t| t.is_kw("Else")) {
                        if self.eat_op(";") {
                            newline = false;
                            continue;
                        }
                        if self
                            .peek()
                            .is_some_and(|t| t.is_op(",") || t.is_kw("Spc") || t.is_kw("Tab"))
                        {
                            return Err(ras_i18n::tr!("Print # の `,`（次のタブ位置）・Spc・Tab には対応していません（`;` で区切るか、文字列を組み立ててください）", "`,` (next tab position), Spc and Tab in Print # are not supported (separate with `;` or build the string)").into());
                        }
                        args.push(FileArg::Value(self.expr()?));
                        newline = true;
                    }
                }
                file(args, if newline { "printLine" } else { "print" })
            }
            "write" if hash_next => {
                self.ti += 1;
                let n = self.file_number()?;
                let mut args = vec![FileArg::Value(n)];
                let mut newline = true;
                if self.eat_op(",") {
                    while !self.at_stmt_end() && !self.peek().is_some_and(|t| t.is_kw("Else")) {
                        args.push(FileArg::Value(self.expr()?));
                        newline = true;
                        if self.eat_op(",") || self.eat_op(";") {
                            newline = false;
                        } else {
                            break;
                        }
                    }
                }
                file(args, if newline { "writeLine" } else { "write" })
            }
            "input" if hash_next => {
                self.ti += 1;
                let n = self.file_number()?;
                self.expect_op(",")?;
                let mut args = vec![FileArg::Value(n)];
                loop {
                    args.push(FileArg::Target(self.postfix()?));
                    if !self.eat_op(",") {
                        break;
                    }
                }
                file(args, "input")
            }
            "line" if next.as_ref().is_some_and(|t| t.is_kw("Input")) => {
                self.ti += 2;
                let n = self.file_number()?;
                self.expect_op(",")?;
                let target = self.postfix()?;
                StmtKind::File {
                    func: "lineInput",
                    args: vec![FileArg::Value(n)],
                    result: Some(target),
                }
            }
            "get" | "put" if !assigns && next.is_some() => {
                self.ti += 1;
                let n = self.file_number()?;
                self.expect_op(",")?;
                let rec = if self.peek().is_some_and(|t| t.is_op(",")) {
                    None
                } else {
                    Some(self.expr()?)
                };
                self.expect_op(",")?;
                let var = self.postfix()?;
                let get = head == "get";
                let mut args = vec![
                    FileArg::Value(n),
                    if get {
                        FileArg::Target(var)
                    } else {
                        FileArg::Value(var)
                    },
                ];
                if let Some(r) = rec {
                    args.push(FileArg::Value(r));
                }
                file(args, if get { "fileGet" } else { "filePut" })
            }
            "seek" if !assigns && next.is_some() => {
                self.ti += 1;
                let n = self.file_number()?;
                self.expect_op(",")?;
                let pos = self.expr()?;
                file(vec![FileArg::Value(n), FileArg::Value(pos)], "seek")
            }
            "lock" | "unlock" if !assigns && next.is_some() => {
                self.ti += 1;
                let n = self.file_number()?;
                let mut args = vec![FileArg::Value(n)];
                if self.eat_op(",") {
                    // `Lock #1, To 5` starts at the first record.
                    let from = if self.peek().is_some_and(|t| t.is_kw("To")) {
                        Expr::Num("1".into(), false)
                    } else {
                        self.expr()?
                    };
                    args.push(FileArg::Value(from));
                    if self.eat_kw("To") {
                        args.push(FileArg::Value(self.expr()?));
                    }
                }
                file(args, if head == "lock" { "lock" } else { "unlock" })
            }
            "width" if hash_next => {
                self.ti += 1;
                let n = self.file_number()?;
                self.expect_op(",")?;
                let w = self.expr()?;
                file(vec![FileArg::Value(n), FileArg::Value(w)], "fileWidth")
            }
            _ => return Ok(None),
        };
        Ok(Some(self.finish_file(kind)?))
    }

    pub(super) fn finish_file(&mut self, kind: StmtKind) -> PResult<StmtKind> {
        self.end_of_stmt()?;
        Ok(kind)
    }

    /// `#n` or `n`.
    pub(super) fn file_number(&mut self) -> PResult<Expr> {
        self.eat_op("#");
        self.expr()
    }

    /// A line label or a line number (the target of `GoTo`).
    pub(super) fn label(&mut self) -> PResult<String> {
        match self.bump() {
            Some(Tok::Num(n, _)) => Ok(n.clone()),
            Some(Tok::Word(w, _)) => Ok(w.clone()),
            _ => Err(ras_i18n::tr!(
                "飛び先のラベルがありません",
                "the label to jump to is missing"
            )
            .into()),
        }
    }

    /// The items of `Debug.Print`, after `Debug.Print` (when the VBA is run as it is).
    fn debug_print(&mut self) -> PResult<StmtKind> {
        let mut items = Vec::new();
        let mut newline = true;
        while !self.at_stmt_end() && !self.peek().is_some_and(|t| t.is_kw("Else")) {
            if self.eat_op(";") {
                newline = false;
                continue;
            }
            if self.eat_op(",") {
                items.push(PrintItem::Zone);
                newline = false;
                continue;
            }
            newline = true;
            let e = self.expr()?;
            let item = match &e {
                Expr::Ident(n, None) if n.eq_ignore_ascii_case("Tab") => PrintItem::Tab(None),
                Expr::Call(callee, args) => match (&**callee, args.as_slice()) {
                    (
                        Expr::Ident(n, None),
                        [Arg {
                            name: None,
                            value: Some(v),
                        }],
                    ) if n.eq_ignore_ascii_case("Spc") => PrintItem::Spc(v.clone()),
                    (
                        Expr::Ident(n, None),
                        [Arg {
                            name: None,
                            value: Some(v),
                        }],
                    ) if n.eq_ignore_ascii_case("Tab") => PrintItem::Tab(Some(v.clone())),
                    _ => PrintItem::Value(e),
                },
                _ => PrintItem::Value(e),
            };
            items.push(item);
        }
        self.end_of_stmt()?;
        Ok(StmtKind::DebugPrint { items, newline })
    }

    /// Whether the rest of the statement (the items of `Debug.Print`) has a `;` of its own.
    pub(super) fn print_has_semicolon(&self) -> bool {
        let mut depth = 0usize;
        let mut n = 0;
        while let Some(t) = self.peek_at(n) {
            match t {
                Tok::Colon => break,
                t if t.is_op("(") => depth += 1,
                t if t.is_op(")") => depth = depth.saturating_sub(1),
                t if t.is_op(";") && depth == 0 => return true,
                t if t.is_kw("Else") && depth == 0 => break,
                _ => {}
            }
            n += 1;
        }
        false
    }

    pub(super) fn end_of_stmt(&mut self) -> PResult<()> {
        if self.peek().is_some_and(|t| t.is_kw("Else")) {
            // Single-line If: the caller continues with `Else`.
            return Ok(());
        }
        if !self.at_stmt_end() {
            return Err(ras_i18n::tr!(
                "文の終わりを読めません",
                "cannot read the end of the statement"
            )
            .into());
        }
        self.finish_stmt();
        Ok(())
    }

    pub(super) fn loop_cond(&mut self) -> PResult<Option<(bool, Expr)>> {
        if self.eat_kw("While") {
            return Ok(Some((false, self.expr()?)));
        }
        if self.eat_kw("Until") {
            return Ok(Some((true, self.expr()?)));
        }
        Ok(None)
    }

    pub(super) fn if_stmt(&mut self) -> PResult<StmtKind> {
        self.ti += 1;
        let cond = self.expr()?;
        if !self.eat_kw("Then") {
            return Err(ras_i18n::tr!("Then がありません", "Then is missing").into());
        }
        if !self.at_stmt_end() || self.peek() == Some(&Tok::Colon) && self.peek_at(1).is_some() {
            // Single-line If: `If c Then a: b Else d`
            if self.peek() == Some(&Tok::Colon) {
                self.ti += 1;
            }
            let line = self.li;
            let then = self.inline_stmts(line)?;
            let els = if self.li == line && self.eat_kw("Else") {
                Some(self.inline_stmts(line)?)
            } else {
                None
            };
            if self.li == line {
                self.next_line();
            }
            return Ok(StmtKind::If {
                arms: vec![(cond, then)],
                els,
            });
        }
        self.finish_stmt();
        let mut arms = Vec::new();
        let mut els = None;
        let stop = |p: &Parser| {
            p.starts_with(&["ElseIf"])
                || p.starts_with(&["Else"])
                || p.starts_with(&["End", "If"])
                || p.starts_with(&["EndIf"])
        };
        let body = self.block(&stop)?;
        arms.push((cond, body));
        loop {
            if self.at_end() {
                return Err(ras_i18n::tr!("End If がありません", "End If is missing").into());
            }
            if self.eat_kw("ElseIf") {
                let c = self.expr()?;
                if !self.eat_kw("Then") {
                    return Err(ras_i18n::tr!("Then がありません", "Then is missing").into());
                }
                self.end_of_stmt()?;
                let body = self.block(&stop)?;
                arms.push((c, body));
            } else if self.eat_kw("Else") {
                if self.peek() == Some(&Tok::Colon) {
                    self.ti += 1;
                }
                if self.peek().is_none() {
                    self.next_line();
                }
                els = Some(self.block(&stop)?);
            } else {
                // End If
                if !self.eat_kw("EndIf") {
                    self.ti += 2;
                }
                self.end_of_stmt()?;
                break;
            }
        }
        Ok(StmtKind::If { arms, els })
    }

    /// Statements of a single-line If, up to `Else` or the end of the line.
    pub(super) fn inline_stmts(&mut self, line: usize) -> PResult<Vec<Stmt>> {
        let mut out = Vec::new();
        while self.li == line
            && self.peek().is_some()
            && !self.peek().is_some_and(|t| t.is_kw("Else"))
        {
            let kind = self.statement_kind()?;
            out.push(Stmt {
                kind,
                line,
                comment: None,
                blank_before: false,
            });
        }
        Ok(out)
    }

    pub(super) fn select_stmt(&mut self) -> PResult<StmtKind> {
        self.ti += 1;
        if !self.eat_kw("Case") {
            return Err(
                ras_i18n::tr!("Select Case を読めません", "cannot read Select Case").into(),
            );
        }
        let subject = self.expr()?;
        self.end_of_stmt()?;
        let stop = |p: &Parser| p.starts_with(&["Case"]) || p.starts_with(&["End", "Select"]);
        // Comments before the first Case are dropped with their lines.
        let _ = self.block(&stop)?;
        let mut cases = Vec::new();
        let mut els = None;
        loop {
            if self.at_end() {
                return Err(
                    ras_i18n::tr!("End Select がありません", "End Select is missing").into(),
                );
            }
            if self.starts_with(&["End", "Select"]) {
                self.ti += 2;
                self.end_of_stmt()?;
                break;
            }
            self.ti += 1; // Case
            if self.eat_kw("Else") {
                if self.peek() == Some(&Tok::Colon) {
                    self.ti += 1;
                }
                if self.peek().is_none() {
                    self.next_line();
                }
                els = Some(self.block(&stop)?);
                continue;
            }
            let mut items = Vec::new();
            loop {
                if self.eat_kw("Is") {
                    let op = match self.bump() {
                        Some(Tok::Op(op)) if ["=", "<>", "<", ">", "<=", ">="].contains(op) => {
                            op.to_string()
                        }
                        _ => {
                            return Err(ras_i18n::tr!(
                                "Case Is の比較演算子を読めません",
                                "cannot read the comparison operator of Case Is"
                            )
                            .into())
                        }
                    };
                    items.push(CaseItem::Is(op, self.expr()?));
                } else {
                    let a = self.expr()?;
                    if self.eat_kw("To") {
                        items.push(CaseItem::Range(a, self.expr()?));
                    } else {
                        items.push(CaseItem::Value(a));
                    }
                }
                if !self.eat_op(",") {
                    break;
                }
            }
            if self.peek() == Some(&Tok::Colon) {
                self.ti += 1;
            }
            if self.peek().is_none() {
                self.next_line();
            }
            let body = self.block(&stop)?;
            cases.push((items, body));
        }
        Ok(StmtKind::Select {
            subject,
            cases,
            els,
        })
    }

    pub(super) fn for_stmt(&mut self) -> PResult<StmtKind> {
        self.ti += 1;
        if self.eat_kw("Each") {
            let (var, _) = self.ident()?;
            if !self.eat_kw("In") {
                return Err(ras_i18n::tr!(
                    "For Each … In を読めません",
                    "cannot read For Each … In"
                )
                .into());
            }
            let coll = self.expr()?;
            self.end_of_stmt()?;
            let body = self.loop_body()?;
            return Ok(StmtKind::ForEach { var, coll, body });
        }
        let var = self.postfix()?;
        self.expect_op("=")?;
        let from = self.expr()?;
        if !self.eat_kw("To") {
            return Err(ras_i18n::tr!("For … To を読めません", "cannot read For … To").into());
        }
        let to = self.expr()?;
        let step = if self.eat_kw("Step") {
            Some(self.expr()?)
        } else {
            None
        };
        self.end_of_stmt()?;
        let body = self.loop_body()?;
        Ok(StmtKind::For {
            var,
            from,
            to,
            step,
            body,
        })
    }

    pub(super) fn loop_body(&mut self) -> PResult<Vec<Stmt>> {
        let body = self.block(&|p| p.starts_with(&["Next"]))?;
        if self.pending_next > 0 {
            self.pending_next -= 1;
            return Ok(body);
        }
        if self.at_end() {
            return Err(ras_i18n::tr!("Next がありません", "Next is missing").into());
        }
        self.ti += 1;
        let mut names: usize = 0;
        while !self.at_stmt_end() {
            self.bump();
            names += 1;
            if !self.eat_op(",") {
                break;
            }
        }
        // `Next j, i` also closes the enclosing loop.
        self.pending_next = names.saturating_sub(1);
        self.end_of_stmt()?;
        Ok(body)
    }

    // ----------------------------------------------------------------------------- expressions

    pub(super) fn expr(&mut self) -> PResult<Expr> {
        self.binary(0)
    }

    pub(super) fn binary(&mut self, level: usize) -> PResult<Expr> {
        // Lowest to highest precedence.
        const LEVELS: &[&[&str]] = &[&["imp"], &["eqv"], &["xor"], &["or"], &["and"]];
        if level < LEVELS.len() {
            let mut lhs = self.binary(level + 1)?;
            while let Some(Tok::Word(w, None)) = self.peek() {
                let lw = w.to_ascii_lowercase();
                if !LEVELS[level].contains(&lw.as_str()) {
                    break;
                }
                self.ti += 1;
                let rhs = self.binary(level + 1)?;
                lhs = Expr::Binary(lw, Box::new(lhs), Box::new(rhs));
            }
            return Ok(lhs);
        }
        self.not_expr()
    }

    pub(super) fn not_expr(&mut self) -> PResult<Expr> {
        if self.eat_kw("Not") {
            return Ok(Expr::Unary("not", Box::new(self.not_expr()?)));
        }
        self.comparison()
    }

    pub(super) fn comparison(&mut self) -> PResult<Expr> {
        let mut lhs = self.concat()?;
        loop {
            let op = match self.peek() {
                Some(Tok::Op(op)) if ["=", "<>", "<", ">", "<=", ">="].contains(op) => {
                    op.to_string()
                }
                Some(t) if t.is_kw("Is") => "is".into(),
                Some(t) if t.is_kw("Like") => "like".into(),
                _ => break,
            };
            self.ti += 1;
            let rhs = self.concat()?;
            lhs = Expr::Binary(op, Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    pub(super) fn concat(&mut self) -> PResult<Expr> {
        let mut lhs = self.additive()?;
        while self.eat_op("&") {
            let rhs = self.additive()?;
            lhs = Expr::Binary("&".into(), Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    pub(super) fn additive(&mut self) -> PResult<Expr> {
        let mut lhs = self.modulo()?;
        loop {
            let op = if self.eat_op("+") {
                "+"
            } else if self.eat_op("-") {
                "-"
            } else {
                break;
            };
            let rhs = self.modulo()?;
            lhs = Expr::Binary(op.into(), Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    pub(super) fn modulo(&mut self) -> PResult<Expr> {
        let mut lhs = self.intdiv()?;
        while self.eat_kw("Mod") {
            let rhs = self.intdiv()?;
            lhs = Expr::Binary("mod".into(), Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    pub(super) fn intdiv(&mut self) -> PResult<Expr> {
        let mut lhs = self.multiplicative()?;
        while self.eat_op("\\") {
            let rhs = self.multiplicative()?;
            lhs = Expr::Binary("\\".into(), Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    pub(super) fn multiplicative(&mut self) -> PResult<Expr> {
        let mut lhs = self.unary()?;
        loop {
            let op = if self.eat_op("*") {
                "*"
            } else if self.eat_op("/") {
                "/"
            } else {
                break;
            };
            let rhs = self.unary()?;
            lhs = Expr::Binary(op.into(), Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    pub(super) fn unary(&mut self) -> PResult<Expr> {
        if self.eat_op("-") {
            return Ok(Expr::Unary("-", Box::new(self.unary()?)));
        }
        if self.eat_op("+") {
            return self.unary();
        }
        self.power()
    }

    pub(super) fn power(&mut self) -> PResult<Expr> {
        let mut lhs = self.postfix()?;
        while self.eat_op("^") {
            // `2 ^ -1`
            let rhs = if self.eat_op("-") {
                Expr::Unary("-", Box::new(self.postfix()?))
            } else {
                self.postfix()?
            };
            lhs = Expr::Binary("^".into(), Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    pub(super) fn postfix(&mut self) -> PResult<Expr> {
        let mut e = if self.peek().is_some_and(|t| t.is_op(".")) {
            // `.member` inside `With`
            self.ti += 1;
            let (name, _) = self.ident()?;
            Expr::Member(None, name)
        } else {
            self.primary()?
        };
        loop {
            if self.eat_op(".") {
                let (name, _) = self.ident()?;
                e = Expr::Member(Some(Box::new(e)), name);
            } else if self.eat_op("!") {
                // `rs!Name`: the default member with the name as a string (`rs("Name")`).
                let (name, _) = self.ident()?;
                e = Expr::Call(
                    Box::new(e),
                    vec![Arg {
                        name: None,
                        value: Some(Expr::Str(name)),
                    }],
                );
            } else if self.peek().is_some_and(|t| t.is_op("(")) {
                self.ti += 1;
                let mut args = Vec::new();
                if !self.eat_op(")") {
                    loop {
                        if self.peek().is_some_and(|t| t.is_op(",")) {
                            args.push(Arg {
                                name: None,
                                value: None,
                            });
                        } else if self.peek().is_some_and(|t| t.is_op(")")) {
                            args.push(Arg {
                                name: None,
                                value: None,
                            });
                            self.ti += 1;
                            break;
                        } else {
                            args.push(self.arg()?);
                        }
                        if self.eat_op(")") {
                            break;
                        }
                        self.expect_op(",")?;
                    }
                }
                e = Expr::Call(Box::new(e), args);
            } else {
                break;
            }
        }
        Ok(e)
    }

    pub(super) fn arg(&mut self) -> PResult<Arg> {
        if let (Some(Tok::Word(w, _)), Some(Tok::Op(":="))) = (self.peek(), self.peek_at(1)) {
            let name = w.clone();
            self.ti += 2;
            return Ok(Arg {
                name: Some(name),
                value: Some(self.expr()?),
            });
        }
        if self.eat_kw("ByVal") {
            return Err(ras_i18n::tr!(
                "引数の ByVal には対応していません",
                "ByVal on this argument is not supported"
            )
            .into());
        }
        Ok(Arg {
            name: None,
            value: Some(self.expr()?),
        })
    }

    pub(super) fn primary(&mut self) -> PResult<Expr> {
        let Some(t) = self.bump().cloned() else {
            return Err(ras_i18n::tr!("式がありません", "an expression is missing").into());
        };
        Ok(match t {
            Tok::Num(n, f) => Expr::Num(n, f),
            Tok::Str(s) => Expr::Str(s),
            Tok::Date(d) => Expr::Date(d),
            Tok::Op("(") => {
                let e = self.expr()?;
                self.expect_op(")")?;
                Expr::Paren(Box::new(e))
            }
            Tok::Bracketed(w) if is_bracketed_name(&w) => Expr::Ident(w, None),
            Tok::Bracketed(w) => Expr::Formula(w),
            Tok::Word(w, s) => match w.to_ascii_lowercase().as_str() {
                "true" => Expr::Bool(true),
                "false" => Expr::Bool(false),
                "nothing" => Expr::Nothing,
                "empty" => Expr::Empty,
                "null" => Expr::Null,
                "me" => Expr::Me,
                "new" => Expr::New(self.type_name()?.name),
                "typeof" => {
                    let e = self.postfix()?;
                    if !self.eat_kw("Is") {
                        return Err(ras_i18n::tr!(
                            "TypeOf … Is を読めません",
                            "cannot read TypeOf … Is"
                        )
                        .into());
                    }
                    Expr::TypeOf(Box::new(e), self.type_name()?)
                }
                "addressof" => {
                    return Err(ras_i18n::tr!(
                        "AddressOf には対応していません",
                        "AddressOf is not supported"
                    )
                    .into())
                }
                _ if is_keyword(&w) && !is_name_keyword(&w) => {
                    return Err(ras_i18n::trf!(
                        "`{w}` を式として読めません",
                        "cannot read `{w}` as an expression"
                    ));
                }
                _ => Expr::Ident(w, s),
            },
            // A file number among the arguments (`Input(5, #1)`).
            Tok::Op("#") => return self.primary(),
            Tok::Op(op) => {
                return Err(ras_i18n::trf!(
                    "`{op}` を式として読めません",
                    "cannot read `{op}` as an expression"
                ))
            }
            Tok::Colon => {
                return Err(ras_i18n::tr!("式がありません", "an expression is missing").into())
            }
        })
    }
}

/// Members of Excel's objects that take arguments and return a `Range`: assigned to, or used
/// as a value, VBA means the `Value` of the range.
pub(super) const RANGE_MEMBERS: &[&str] = &["cells", "range", "offset", "resize"];

/// Members that are a number or a string whatever the object: no default member to take.
pub(super) const SCALAR_MEMBERS: &[&str] = &[
    "value",
    "value2",
    "text",
    "name",
    "count",
    "row",
    "column",
    "address",
    "formula",
    "caption",
    "path",
    "fullname",
    "codename",
    "exists",
    "number",
    "description",
];

/// The libraries of VBA whose members are globals (`VBA.Left`, `Math.Round`).
pub(super) const VBA_LIBRARIES: &[&str] = &[
    "vba",
    "math",
    "strings",
    "interaction",
    "information",
    "conversion",
    "datetime",
    "filesystem",
    "financial",
    "constants",
];
