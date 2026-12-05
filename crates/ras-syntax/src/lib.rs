//! RAS syntax: `logos` lexer, hand-written recursive-descent parser building a
//! lossless `rowan` tree (CST), and an owned AST lowered from it.

pub mod ast;
mod format;
mod kind;
mod lower;
mod parser;

pub use format::format;
pub use kind::{lex, RasLanguage, SyntaxElement, SyntaxKind, SyntaxNode, SyntaxToken, Token};
pub use lower::{doc_comment, localize_doc, string_value, unescape, FORMULA_TAG};
pub use parser::SyntaxError;
pub use rowan::{GreenNode, TextRange, TextSize};

/// Result of parsing one source file.
#[derive(Debug, Clone)]
pub struct Parse {
    pub green: GreenNode,
    pub errors: Vec<SyntaxError>,
    pub ast: ast::Module,
}

impl Parse {
    /// Root of the lossless concrete syntax tree.
    pub fn syntax(&self) -> SyntaxNode {
        SyntaxNode::new_root(self.green.clone())
    }
}

/// Parses a `.ras` / `.d.ras` source file. Never fails; syntax problems are
/// reported in `Parse::errors` and the tree always covers the whole input.
pub fn parse(text: &str) -> Parse {
    let mut p = parser::Parser::new(text);
    p.source_file();
    let (green, mut errors) = p.finish_tree();
    let root = SyntaxNode::new_root(green.clone());
    let mut lower = lower::Lower::new();
    let ast = lower.module(&root);
    errors.extend(lower.errors);
    errors.sort_by_key(|e| e.range.start());
    Parse { green, errors, ast }
}

#[cfg(test)]
mod tests;

#[cfg(test)]
mod prop {
    use proptest::prelude::*;

    proptest! {
        #![proptest_config(ProptestConfig::with_cases(400))]

        /// The parser must terminate, never panic and stay lossless on arbitrary input.
        #[test]
        fn parser_is_total_and_lossless(src in "[ -~\\n\\t]{0,200}") {
            let p = super::parse(&src);
            prop_assert_eq!(p.syntax().text().to_string(), src);
        }

        #[test]
        fn parser_survives_token_soup(toks in proptest::collection::vec(
            prop_oneof![
                Just("function"), Just("class"), Just("("), Just(")"), Just("{"), Just("}"), Just("["), Just("]"),
                Just("<"), Just(">"), Just("="), Just("=>"), Just(","), Just(";"), Just(":"), Just("?"), Just("."),
                Just("x"), Just("1"), Just("\"s\""), Just("let"), Just("for"), Just("of"), Just("@d"), Just("export"),
                Just("declare"), Just("if"), Just("else"), Just("try"), Just("catch"), Just("new"), Just("as"),
                Just("+"), Just("++"), Just("!"), Just("switch"), Just("case"), Just("interface"), Just("enum"),
                Just("import"), Just("from"), Just("this"), Just("byref"), Just("return"), Just("`a${b}`"),
            ], 0..60)) {
            let src = toks.join(" ");
            let p = super::parse(&src);
            prop_assert_eq!(p.syntax().text().to_string(), src);
        }
    }
}
