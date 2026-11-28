//! Syntax kinds (tokens and tree nodes) and the `logos` lexer.

use logos::Logos;

/// Every token kind and node kind of the RAS concrete syntax tree.
#[allow(non_camel_case_types, clippy::upper_case_acronyms)]
#[derive(Logos, Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
#[repr(u16)]
pub enum SyntaxKind {
    // ---- trivia ----
    #[regex(r"[ \t\r\n\u{00A0}\u{FEFF}\u{3000}]+")]
    WHITESPACE,
    #[regex(r"//[^\n]*", allow_greedy = true)]
    LINE_COMMENT,
    #[regex(r"/\*([^*]|\*+[^*/])*\*+/")]
    BLOCK_COMMENT,

    // ---- literals ----
    #[regex(r"[0-9][0-9_]*[lL]?")]
    #[regex(r"0[xX][0-9a-fA-F_]+[lL]?")]
    #[regex(r"0[bB][01_]+[lL]?")]
    // `0cAA` — an Excel column number in letters (A = 1, spec §2.2). No suffix: `L` is a letter.
    #[regex(r"0[cC][A-Za-z0-9_]*")]
    INT_LIT,
    #[regex(r"[0-9][0-9_]*\.[0-9][0-9_]*([eE][+-]?[0-9]+)?[fFdDmM]?")]
    #[regex(r"[0-9][0-9_]*[eE][+-]?[0-9]+[fFdDmM]?")]
    #[regex(r"[0-9][0-9_]*[fFdDmM]")]
    FLOAT_LIT,
    #[regex(r#""([^"\\\n]|\\[^\n])*""#)]
    #[regex(r#"'([^'\\\n]|\\[^\n])*'"#)]
    STRING_LIT,
    // A template literal; the expressions in `${…}` may hold strings and templates of their own.
    #[token("`", lex_template)]
    TEMPLATE_LIT,
    /// `/pattern/flags` (spec §2.8). Not a `logos` token: [`lex`] makes it of a `/` where an
    /// expression starts.
    REGEX_LIT,

    #[regex(r"[\p{XID_Start}_$][\p{XID_Continue}$]*")]
    IDENT,

    // ---- keywords (reserved) ----
    #[token("let")]
    LET_KW,
    #[token("const")]
    CONST_KW,
    #[token("function")]
    FUNCTION_KW,
    #[token("return")]
    RETURN_KW,
    #[token("if")]
    IF_KW,
    #[token("else")]
    ELSE_KW,
    #[token("for")]
    FOR_KW,
    #[token("while")]
    WHILE_KW,
    #[token("do")]
    DO_KW,
    #[token("break")]
    BREAK_KW,
    #[token("continue")]
    CONTINUE_KW,
    #[token("switch")]
    SWITCH_KW,
    #[token("case")]
    CASE_KW,
    #[token("default")]
    DEFAULT_KW,
    #[token("try")]
    TRY_KW,
    #[token("catch")]
    CATCH_KW,
    #[token("finally")]
    FINALLY_KW,
    #[token("throw")]
    THROW_KW,
    #[token("new")]
    NEW_KW,
    #[token("class")]
    CLASS_KW,
    #[token("extends")]
    EXTENDS_KW,
    #[token("interface")]
    INTERFACE_KW,
    #[token("enum")]
    ENUM_KW,
    #[token("import")]
    IMPORT_KW,
    #[token("export")]
    EXPORT_KW,
    #[token("this")]
    THIS_KW,
    #[token("super")]
    SUPER_KW,
    #[token("null")]
    NULL_KW,
    #[token("undefined")]
    UNDEFINED_KW,
    #[token("true")]
    TRUE_KW,
    #[token("false")]
    FALSE_KW,
    #[token("void")]
    VOID_KW,
    #[token("typeof")]
    TYPEOF_KW,
    #[token("instanceof")]
    INSTANCEOF_KW,
    #[token("in")]
    IN_KW,
    #[token("var")]
    VAR_KW,
    #[token("debugger")]
    DEBUGGER_KW,
    // RAS additions (spec §1)
    #[token("byref")]
    BYREF_KW,
    #[token("byval")]
    BYVAL_KW,
    #[token("inline")]
    INLINE_KW,
    #[token("noinline")]
    NOINLINE_KW,
    #[token("resume")]
    RESUME_KW,

    // ---- punctuation ----
    #[token("(")]
    L_PAREN,
    #[token(")")]
    R_PAREN,
    #[token("{")]
    L_BRACE,
    #[token("}")]
    R_BRACE,
    #[token("[")]
    L_BRACK,
    #[token("]")]
    R_BRACK,
    #[token(";")]
    SEMI,
    #[token(",")]
    COMMA,
    #[token(".")]
    DOT,
    #[token("...")]
    DOT3,
    #[token("..")]
    DOT2,
    #[token("?.")]
    QUESTION_DOT,
    #[token(":")]
    COLON,
    #[token("?")]
    QUESTION,
    #[token("=>")]
    FAT_ARROW,
    #[token("=")]
    EQ,
    #[token("==")]
    EQ2,
    #[token("===")]
    EQ3,
    #[token("!=")]
    NEQ,
    #[token("!==")]
    NEQ2,
    #[token("<")]
    LT,
    /// `>` is always lexed alone; `>=`, `>>`, `>>=` are recombined by the parser
    /// so that `Map<K, V[]>` and `Stack<Map<K, V>>` parse without re-lexing.
    #[token(">")]
    GT,
    #[token("<=")]
    LTEQ,
    #[token("+")]
    PLUS,
    #[token("-")]
    MINUS,
    #[token("*")]
    STAR,
    #[token("/")]
    SLASH,
    #[token("%")]
    PERCENT,
    #[token("**")]
    STAR2,
    #[token("++")]
    PLUS2,
    #[token("--")]
    MINUS2,
    #[token("+=")]
    PLUSEQ,
    #[token("-=")]
    MINUSEQ,
    #[token("*=")]
    STAREQ,
    #[token("/=")]
    SLASHEQ,
    #[token("%=")]
    PERCENTEQ,
    #[token("&=")]
    AMPEQ,
    #[token("|=")]
    PIPEEQ,
    #[token("^=")]
    CARETEQ,
    #[token("<<=")]
    SHLEQ,
    #[token("&&")]
    AMP2,
    #[token("||")]
    PIPE2,
    #[token("??")]
    QUESTION2,
    #[token("!")]
    BANG,
    #[token("&")]
    AMP,
    #[token("|")]
    PIPE,
    #[token("^")]
    CARET,
    #[token("~")]
    TILDE,
    #[token("<<")]
    SHL,
    #[token("@")]
    AT,

    ERROR_TOKEN,
    EOF,

    // ---- nodes ----
    SOURCE_FILE,
    ERROR,
    NAME,
    DECORATOR,
    // items
    IMPORT_DECL,
    IMPORT_SPEC,
    IMPORT_NAMESPACE,
    FN_DECL,
    TYPE_PARAMS,
    TYPE_PARAM,
    TYPE_ARGS,
    PARAM_LIST,
    PARAM,
    CLASS_DECL,
    EXTENDS_CLAUSE,
    IMPLEMENTS_CLAUSE,
    FIELD_DECL,
    METHOD_DECL,
    CTOR_DECL,
    ACCESSOR_DECL,
    INTERFACE_DECL,
    PROP_SIG,
    METHOD_SIG,
    INDEX_SIG,
    ENUM_DECL,
    ENUM_MEMBER,
    TYPE_ALIAS,
    DECLARE_MODULE,
    STRUCT_DECL,
    NAMESPACE_DECL,
    VAR_DECL,
    VAR_DECLARATOR,
    OBJECT_PATTERN,
    ARRAY_PATTERN,
    PATTERN_ELEM,
    // statements
    BLOCK,
    EXPR_STMT,
    IF_STMT,
    ELSE_CLAUSE,
    FOR_STMT,
    FOR_INIT,
    FOR_COND,
    FOR_UPDATE,
    FOR_OF_STMT,
    WHILE_STMT,
    DO_WHILE_STMT,
    SWITCH_STMT,
    CASE_CLAUSE,
    TRY_STMT,
    CATCH_CLAUSE,
    FINALLY_CLAUSE,
    THROW_STMT,
    RETURN_STMT,
    BREAK_STMT,
    CONTINUE_STMT,
    LABELED_STMT,
    RESUME_STMT,
    DEBUGGER_STMT,
    EMPTY_STMT,
    // expressions
    LITERAL,
    NAME_REF,
    THIS_EXPR,
    SUPER_EXPR,
    PAREN_EXPR,
    ARRAY_EXPR,
    OBJECT_EXPR,
    OBJECT_PROP,
    ARROW_EXPR,
    UNARY_EXPR,
    POSTFIX_EXPR,
    NON_NULL_EXPR,
    BINARY_EXPR,
    ASSIGN_EXPR,
    TERNARY_EXPR,
    CALL_EXPR,
    NEW_EXPR,
    MEMBER_EXPR,
    INDEX_EXPR,
    /// `a..b` / `..b` / `a..` — only as an index (`xs[1..^1]`) or the source of `for...of`.
    RANGE_EXPR,
    /// `^n` — the n-th position from the end, inside an index (`xs[^1]`, `xs[..^1]`).
    FROM_END_EXPR,
    /// `` fx`SUM(A1:A3)` `` — a tag followed by a template literal (spec §2.7).
    TAGGED_TEMPLATE,
    AS_EXPR,
    ARG_LIST,
    /// `name: value` inside an argument list.
    NAMED_ARG,
    // types
    NAMED_TYPE,
    ARRAY_TYPE,
    FN_TYPE,
    PAREN_TYPE,
    UNION_TYPE,
    TUPLE_TYPE,
    OBJECT_TYPE,

    #[doc(hidden)]
    __LAST,
}

use SyntaxKind::*;

impl SyntaxKind {
    pub fn is_trivia(self) -> bool {
        matches!(self, WHITESPACE | LINE_COMMENT | BLOCK_COMMENT)
    }

    pub fn is_keyword(self) -> bool {
        (self as u16) >= (LET_KW as u16) && (self as u16) <= (RESUME_KW as u16)
    }

    pub fn is_expr(self) -> bool {
        matches!(
            self,
            LITERAL
                | NAME_REF
                | THIS_EXPR
                | SUPER_EXPR
                | PAREN_EXPR
                | ARRAY_EXPR
                | OBJECT_EXPR
                | ARROW_EXPR
                | UNARY_EXPR
                | POSTFIX_EXPR
                | NON_NULL_EXPR
                | BINARY_EXPR
                | ASSIGN_EXPR
                | TERNARY_EXPR
                | CALL_EXPR
                | NEW_EXPR
                | MEMBER_EXPR
                | INDEX_EXPR
                | RANGE_EXPR
                | FROM_END_EXPR
                | TAGGED_TEMPLATE
                | AS_EXPR
                | NAMED_ARG
                | ERROR
        )
    }

    pub fn is_type(self) -> bool {
        matches!(
            self,
            NAMED_TYPE | ARRAY_TYPE | FN_TYPE | PAREN_TYPE | UNION_TYPE | TUPLE_TYPE | OBJECT_TYPE
        )
    }

    pub fn is_stmt(self) -> bool {
        matches!(
            self,
            BLOCK
                | EXPR_STMT
                | IF_STMT
                | FOR_STMT
                | FOR_OF_STMT
                | WHILE_STMT
                | DO_WHILE_STMT
                | SWITCH_STMT
                | TRY_STMT
                | THROW_STMT
                | RETURN_STMT
                | BREAK_STMT
                | CONTINUE_STMT
                | LABELED_STMT
                | RESUME_STMT
                | DEBUGGER_STMT
                | EMPTY_STMT
                | VAR_DECL
                | FN_DECL
        )
    }

    pub fn is_item(self) -> bool {
        matches!(
            self,
            IMPORT_DECL
                | FN_DECL
                | CLASS_DECL
                | INTERFACE_DECL
                | ENUM_DECL
                | TYPE_ALIAS
                | DECLARE_MODULE
                | STRUCT_DECL
                | NAMESPACE_DECL
                | VAR_DECL
        )
    }
}

impl From<SyntaxKind> for rowan::SyntaxKind {
    fn from(kind: SyntaxKind) -> Self {
        Self(kind as u16)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub enum RasLanguage {}

impl rowan::Language for RasLanguage {
    type Kind = SyntaxKind;

    fn kind_from_raw(raw: rowan::SyntaxKind) -> SyntaxKind {
        assert!(raw.0 < __LAST as u16);
        // SAFETY: `SyntaxKind` is `repr(u16)` with contiguous discriminants and the
        // value was bounds-checked against `__LAST` above.
        unsafe { std::mem::transmute::<u16, SyntaxKind>(raw.0) }
    }

    fn kind_to_raw(kind: SyntaxKind) -> rowan::SyntaxKind {
        kind.into()
    }
}

pub type SyntaxNode = rowan::SyntaxNode<RasLanguage>;
pub type SyntaxToken = rowan::SyntaxToken<RasLanguage>;
pub type SyntaxElement = rowan::SyntaxElement<RasLanguage>;

/// The rest of a template literal after its opening back-tick.
fn lex_template(lex: &mut logos::Lexer<SyntaxKind>) -> bool {
    match template_end(lex.remainder().as_bytes(), 0) {
        Some(end) => {
            lex.bump(end);
            true
        }
        None => false,
    }
}

/// Where the template literal whose body starts at `from` ends: the offset after its closing
/// back-tick. `None` when it is not closed.
fn template_end(bytes: &[u8], from: usize) -> Option<usize> {
    let mut i = from;
    while i < bytes.len() {
        match bytes[i] {
            b'\\' => i += 2,
            b'`' => return Some(i + 1),
            b'$' if bytes.get(i + 1) == Some(&b'{') => i = template_expr_end(bytes, i + 2)?,
            _ => i += 1,
        }
    }
    None
}

/// Where the expression of a `${…}` that starts at `from` (after the `${`) ends: the offset
/// after its closing `}`. Braces inside the strings and templates of the expression do not count.
pub(crate) fn template_expr_end(bytes: &[u8], from: usize) -> Option<usize> {
    let mut depth = 1usize;
    let mut i = from;
    while i < bytes.len() {
        match bytes[i] {
            b'{' => {
                depth += 1;
                i += 1;
            }
            b'}' => {
                depth -= 1;
                i += 1;
                if depth == 0 {
                    return Some(i);
                }
            }
            quote @ (b'"' | b'\'') => {
                i += 1;
                while i < bytes.len() && bytes[i] != quote && bytes[i] != b'\n' {
                    i += if bytes[i] == b'\\' { 2 } else { 1 };
                }
                i += 1;
            }
            b'`' => i = template_end(bytes, i + 1)?,
            _ => i += 1,
        }
    }
    None
}

/// One lexed token: its kind and the byte range in the source.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Token {
    pub kind: SyntaxKind,
    pub start: u32,
    pub end: u32,
}

/// Lexes the whole input. Never fails: unknown input becomes `ERROR_TOKEN`s.
/// The concatenation of all token texts is exactly `text` (lossless).
pub fn lex(text: &str) -> Vec<Token> {
    let mut lexer = SyntaxKind::lexer(text);
    let mut out: Vec<Token> = Vec::new();
    while let Some(res) = lexer.next() {
        let mut span = lexer.span();
        let mut kind = res.unwrap_or(ERROR_TOKEN);
        // A `/` where an expression starts opens a regular expression literal.
        if matches!(kind, SLASH | SLASHEQ) && regex_can_start(text, &out) {
            if let Some(len) = regex_len(&text.as_bytes()[span.start..]) {
                lexer.bump(len - span.len());
                span = lexer.span();
                kind = REGEX_LIT;
            }
        }
        // Merge adjacent error bytes into one token.
        if kind == ERROR_TOKEN {
            if let Some(last) = out.last_mut() {
                if last.kind == ERROR_TOKEN && last.end as usize == span.start {
                    last.end = span.end as u32;
                    continue;
                }
            }
        }
        out.push(Token {
            kind,
            start: span.start as u32,
            end: span.end as u32,
        });
    }
    out
}

/// Whether a `/` after the tokens `before` starts a regular expression literal (an expression
/// starts there) rather than divides (a value ends there).
fn regex_can_start(text: &str, before: &[Token]) -> bool {
    let mut sig = before.iter().rev().filter(|t| !t.kind.is_trivia());
    let Some(last) = sig.next() else {
        return true;
    };
    let prev = sig.next().map(|t| t.kind);
    // `for (const m of /\d+/g.execute(s))`: the `of` after what is declared.
    if last.kind == IDENT
        && &text[last.start as usize..last.end as usize] == "of"
        && matches!(prev, Some(IDENT | R_BRACK | R_BRACE))
    {
        return true;
    }
    let last = last.kind;
    let ends_value = |k: SyntaxKind| {
        matches!(
            k,
            IDENT
                | INT_LIT
                | FLOAT_LIT
                | STRING_LIT
                | TEMPLATE_LIT
                | REGEX_LIT
                | R_PAREN
                | R_BRACK
                | R_BRACE
                | THIS_KW
                | SUPER_KW
                | TRUE_KW
                | FALSE_KW
                | NULL_KW
                | UNDEFINED_KW
                | PLUS2
                | MINUS2
                | ERROR_TOKEN
        )
    };
    if ends_value(last) {
        return false;
    }
    // `x.default / 2`: a keyword as the name of a member.
    if last.is_keyword() && matches!(prev, Some(DOT | QUESTION_DOT)) {
        return false;
    }
    // `x! / 2`: the `!` of a non-null assertion.
    if last == BANG && prev.is_some_and(ends_value) {
        return false;
    }
    true
}

/// The length of the regular expression literal at the start of `bytes` (which starts with its
/// `/`): up to the closing `/` on the same line (not one inside `[…]` or after `\`) and the
/// flags after it. `None` when there is none.
fn regex_len(bytes: &[u8]) -> Option<usize> {
    let mut i = 1;
    let mut in_class = false;
    loop {
        match *bytes.get(i)? {
            b'\n' | b'\r' => return None,
            b'\\' => {
                if matches!(bytes.get(i + 1), None | Some(b'\n' | b'\r')) {
                    return None;
                }
                i += 2;
                continue;
            }
            b'[' => in_class = true,
            b']' => in_class = false,
            b'/' if !in_class => break,
            _ => {}
        }
        i += 1;
    }
    i += 1;
    while bytes
        .get(i)
        .is_some_and(|b| b.is_ascii_alphanumeric() || matches!(b, b'_' | b'$'))
    {
        i += 1;
    }
    Some(i)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn regex_literals() {
        // Where an expression starts: a literal, with its flags.
        assert_eq!(
            kinds("x = /a\\/[/]b/gi; f(/=+/, !/c/.test(s)); return /d/"),
            vec![
                IDENT, EQ, REGEX_LIT, SEMI, IDENT, L_PAREN, REGEX_LIT, COMMA, BANG, REGEX_LIT, DOT,
                IDENT, L_PAREN, IDENT, R_PAREN, R_PAREN, SEMI, RETURN_KW, REGEX_LIT
            ]
        );
        // Where a value ends: a division.
        assert_eq!(
            kinds("a / b / c; (a) / 2 / x[0] / 1; x! / y / z; o.default / 2 / 1; n /= 2 / 1"),
            vec![
                IDENT, SLASH, IDENT, SLASH, IDENT, SEMI, L_PAREN, IDENT, R_PAREN, SLASH, INT_LIT,
                SLASH, IDENT, L_BRACK, INT_LIT, R_BRACK, SLASH, INT_LIT, SEMI, IDENT, BANG, SLASH,
                IDENT, SLASH, IDENT, SEMI, IDENT, DOT, DEFAULT_KW, SLASH, INT_LIT, SLASH, INT_LIT,
                SEMI, IDENT, SLASHEQ, INT_LIT, SLASH, INT_LIT
            ]
        );
        assert_eq!(
            kinds("for (const m of /a/g.execute(s)) of / 2 / 1"),
            vec![
                FOR_KW, L_PAREN, CONST_KW, IDENT, IDENT, REGEX_LIT, DOT, IDENT, L_PAREN, IDENT,
                R_PAREN, R_PAREN, IDENT, SLASH, INT_LIT, SLASH, INT_LIT
            ]
        );
        // Not closed on its line: not a literal.
        assert_eq!(kinds("x = /a\n/"), vec![IDENT, EQ, SLASH, IDENT, SLASH]);
        // Japanese text in the pattern.
        assert_eq!(kinds("x = /\\あ[ア-ン]/w"), vec![IDENT, EQ, REGEX_LIT]);
    }

    fn kinds(src: &str) -> Vec<SyntaxKind> {
        lex(src)
            .into_iter()
            .map(|t| t.kind)
            .filter(|k| !k.is_trivia())
            .collect()
    }

    #[test]
    fn nested_templates() {
        // A template inside `${…}`, and braces and back-ticks inside its strings.
        assert_eq!(
            kinds("`a${f(`b${c}`, \"}`\")}d` + `e\\`` x"),
            vec![TEMPLATE_LIT, PLUS, TEMPLATE_LIT, IDENT]
        );
        assert_eq!(kinds("`a${b"), vec![ERROR_TOKEN, IDENT, L_BRACE, IDENT]);
    }

    #[test]
    fn numbers() {
        assert_eq!(
            kinds("123 123L 0xFF 0cA 0cXFD 1.5 1e3 2d 1.5f 1.5m"),
            vec![
                INT_LIT, INT_LIT, INT_LIT, INT_LIT, INT_LIT, FLOAT_LIT, FLOAT_LIT, FLOAT_LIT,
                FLOAT_LIT, FLOAT_LIT
            ]
        );
    }

    #[test]
    fn keywords_and_idents() {
        assert_eq!(
            kinds("byref x inlined 変数 resume"),
            vec![BYREF_KW, IDENT, IDENT, IDENT, RESUME_KW]
        );
    }

    #[test]
    fn lossless() {
        let src = "let s = \"a\\\"b\"; // c\n/* d */ `t${x}` § @x";
        let toks = lex(src);
        let joined: String = toks
            .iter()
            .map(|t| &src[t.start as usize..t.end as usize])
            .collect();
        assert_eq!(joined, src);
    }

    #[test]
    fn range_dots() {
        assert_eq!(
            kinds("1..3 a...b x..^1 1.5..2"),
            vec![
                INT_LIT, DOT2, INT_LIT, IDENT, DOT3, IDENT, IDENT, DOT2, CARET, INT_LIT, FLOAT_LIT,
                DOT2, INT_LIT
            ]
        );
    }

    #[test]
    fn member_after_index() {
        assert_eq!(
            kinds("a[0].length"),
            vec![IDENT, L_BRACK, INT_LIT, R_BRACK, DOT, IDENT]
        );
    }
}
