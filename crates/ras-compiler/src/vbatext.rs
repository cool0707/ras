//! Reading VBA source a line at a time: where its string literals and its comment are, whether
//! it goes on on the next line, and whether it starts a procedure.
//!
//! This is not a parser. It is what the places that look at VBA as text share: the check of the
//! generated code (`vbacheck`), the output (`emit`), the runtime's dead code elimination
//! (`runtime`), the conversion from VBA (`vba2ras`), and the form code and its comparison in
//! `ras-form`.

/// What a character of a line belongs to.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Part {
    Code,
    /// A string literal, its quotes included.
    Str,
    /// The comment, its `'` or `Rem` included.
    Comment,
}

/// The characters of a line, each with its byte offset and the part of the line it is in.
pub struct Parts<'a> {
    chars: std::str::CharIndices<'a>,
    state: Part,
    /// Where a `Rem` comment starts.
    rem: Option<usize>,
}

/// The characters of `line` with the part of the line each is in.
pub fn parts(line: &str) -> Parts<'_> {
    let indent = line.len() - line.trim_start().len();
    let rest = &line[indent..];
    let rem = rest
        .get(..3)
        .is_some_and(|head| head.eq_ignore_ascii_case("rem"))
        && rest[3..].chars().next().is_none_or(char::is_whitespace);
    Parts {
        chars: line.char_indices(),
        state: Part::Code,
        rem: rem.then_some(indent),
    }
}

impl Iterator for Parts<'_> {
    type Item = (usize, char, Part);

    fn next(&mut self) -> Option<Self::Item> {
        let (i, c) = self.chars.next()?;
        match self.state {
            Part::Comment => Some((i, c, Part::Comment)),
            Part::Str => {
                // (`""` in a literal leaves and enters it again.)
                if c == '"' {
                    self.state = Part::Code;
                }
                Some((i, c, Part::Str))
            }
            Part::Code => {
                if c == '\'' || self.rem == Some(i) {
                    self.state = Part::Comment;
                } else if c == '"' {
                    self.state = Part::Str;
                    return Some((i, c, Part::Str));
                }
                Some((i, c, self.state))
            }
        }
    }
}

/// The byte offset at which the comment of `line` starts (its `'` or `Rem`).
pub fn comment_start(line: &str) -> Option<usize> {
    parts(line)
        .find(|&(_, _, part)| part == Part::Comment)
        .map(|(i, _, _)| i)
}

/// The code of `line` and the text of its comment (after the `'`, or after `Rem` and the blanks
/// that follow it).
pub fn split_comment(line: &str) -> (&str, Option<&str>) {
    match comment_start(line) {
        None => (line, None),
        Some(at) => {
            let comment = &line[at..];
            let text = match comment.strip_prefix('\'') {
                Some(text) => text,
                None => comment[3..].trim_start(),
            };
            (&line[..at], Some(text))
        }
    }
}

/// Whether a string literal of `code` (a line without its comment) is not closed.
pub fn has_open_string(code: &str) -> bool {
    code.matches('"').count() % 2 == 1
}

/// `line` without its comment and without its string literals (their quotes too).
pub fn code_outside_strings(line: &str) -> String {
    parts(line)
        .filter(|&(_, _, part)| part == Part::Code)
        .map(|(_, c, _)| c)
        .collect()
}

/// Whether `code` (a line without its comment) goes on on the next line: it ends with ` _`.
pub fn is_continued(code: &str) -> bool {
    let trimmed = code.trim_end();
    trimmed.ends_with(" _") || trimmed == "_"
}

/// `line` without its indentation and without the line number in front of the statement (RAS
/// numbers the statements for `Erl`).
pub fn strip_line_number(line: &str) -> &str {
    let trimmed = line.trim_start();
    let digits = trimmed.len()
        - trimmed
            .trim_start_matches(|c: char| c.is_ascii_digit())
            .len();
    if digits > 0 && trimmed[digits..].starts_with([' ', '\t']) {
        trimmed[digits..].trim_start()
    } else {
        trimmed
    }
}

/// What a procedure is.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ProcKind {
    Sub,
    Function,
    PropertyGet,
    PropertyLet,
    PropertySet,
}

impl ProcKind {
    /// The keyword that follows `End` (and `Exit`): `Sub`, `Function` or `Property`.
    pub fn keyword(self) -> &'static str {
        match self {
            ProcKind::Sub => "Sub",
            ProcKind::Function => "Function",
            _ => "Property",
        }
    }

    /// `Get`, `Let` or `Set` of a property procedure.
    pub fn accessor(self) -> Option<&'static str> {
        match self {
            ProcKind::PropertyGet => Some("Get"),
            ProcKind::PropertyLet => Some("Let"),
            ProcKind::PropertySet => Some("Set"),
            _ => None,
        }
    }
}

/// The first line of a procedure.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct ProcHeader<'a> {
    pub kind: ProcKind,
    pub name: &'a str,
}

/// The words in front of `Sub` / `Function` / `Property` in the first line of a procedure.
pub const PROC_MODIFIERS: [&str; 4] = ["public", "private", "friend", "static"];

/// The procedure that `line` starts: `[Public | Private | Friend] [Static] Sub | Function |
/// Property Get | Let | Set` and a name. (`Declare` statements are not procedures.)
pub fn procedure_header(line: &str) -> Option<ProcHeader<'_>> {
    let mut rest = line.trim_start();
    let mut word = || {
        let len = rest
            .find(|c: char| !(c.is_alphanumeric() || c == '_'))
            .unwrap_or(rest.len());
        let (word, after) = rest.split_at(len);
        rest = after.trim_start();
        word
    };
    let mut keyword = word();
    while PROC_MODIFIERS
        .iter()
        .any(|m| keyword.eq_ignore_ascii_case(m))
    {
        keyword = word();
    }
    let kind = if keyword.eq_ignore_ascii_case("sub") {
        ProcKind::Sub
    } else if keyword.eq_ignore_ascii_case("function") {
        ProcKind::Function
    } else if keyword.eq_ignore_ascii_case("property") {
        let accessor = word();
        if accessor.eq_ignore_ascii_case("get") {
            ProcKind::PropertyGet
        } else if accessor.eq_ignore_ascii_case("let") {
            ProcKind::PropertyLet
        } else if accessor.eq_ignore_ascii_case("set") {
            ProcKind::PropertySet
        } else {
            return None;
        }
    } else {
        return None;
    };
    let name = word();
    (!name.is_empty()).then_some(ProcHeader { kind, name })
}

/// The names of the procedures of `code`, in order. A declaration whose name is on a
/// continuation line is not found.
pub fn procedure_names(code: &str) -> Vec<&str> {
    code.lines()
        .filter_map(procedure_header)
        .map(|h| h.name)
        .collect()
}

/// Whether `line` is the last line of a procedure (`End Sub`, `End Function`, `End Property`),
/// with or without a comment after it.
pub fn is_procedure_end(line: &str) -> bool {
    let (code, _) = split_comment(line);
    let mut words = code.split_whitespace();
    words.next().is_some_and(|w| w.eq_ignore_ascii_case("end"))
        && words.next().is_some_and(|w| {
            ["sub", "function", "property"]
                .iter()
                .any(|k| w.eq_ignore_ascii_case(k))
        })
        && words.next().is_none()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_comment_starts_outside_string_literals() {
        assert_eq!(split_comment("x = 1 ' note"), ("x = 1 ", Some(" note")));
        assert_eq!(split_comment("x = \"it's\""), ("x = \"it's\"", None));
        assert_eq!(
            split_comment("x = \"a\"\"'b\" ' c"),
            ("x = \"a\"\"'b\" ", Some(" c"))
        );
        // `Rem` is a comment where a statement starts, with a blank or nothing after it.
        assert_eq!(
            split_comment("  Rem it's a note"),
            ("  ", Some("it's a note"))
        );
        assert_eq!(split_comment("REM"), ("", Some("")));
        assert_eq!(split_comment("Remove x"), ("Remove x", None));
        // A name that is not ASCII at the start of the line.
        assert_eq!(split_comment("合計 = 1"), ("合計 = 1", None));
        assert_eq!(comment_start("' all of it"), Some(0));
    }

    #[test]
    fn the_code_of_a_line_is_what_is_outside_its_strings_and_comment() {
        assert_eq!(code_outside_strings("a = \"b ' c\" & d ' e"), "a =  & d ");
        assert!(has_open_string("a = \"b"));
        assert!(!has_open_string("a = \"b\"\"c\""));
        assert!(is_continued("a = b + _"));
        assert!(is_continued("_"));
        assert!(!is_continued("a = b_"));
    }

    #[test]
    fn line_numbers_are_left_out() {
        assert_eq!(strip_line_number("    10  x = 1"), "x = 1");
        assert_eq!(strip_line_number("  x = 1"), "x = 1");
        assert_eq!(strip_line_number("10"), "10");
    }

    #[test]
    fn procedures_are_found() {
        let code = "Option Explicit\r\n' Sub Commented()\r\nPrivate Sub Workbook_Open()\r\nEnd Sub\r\n  public static function F(x) As Long\r\nEnd Function\r\nFriend Property Get P() As Long\r\nEnd Property\r\nProperty Let P(v As Long)\r\nEnd Property\r\nSub NoParens\r\nExit Sub\r\nDim Subtotal As Long\r\n";
        assert_eq!(
            procedure_names(code),
            ["Workbook_Open", "F", "P", "P", "NoParens"]
        );
    }

    #[test]
    fn the_first_and_last_lines_of_a_procedure_are_told() {
        let header = |line| procedure_header(line).map(|h| (h.kind, h.name));
        assert_eq!(header("Sub Main()"), Some((ProcKind::Sub, "Main")));
        assert_eq!(
            header("Friend Function sum(ByRef p As Point) As Long"),
            Some((ProcKind::Function, "sum"))
        );
        assert_eq!(
            header("  private static property GET 値() As Long"),
            Some((ProcKind::PropertyGet, "値"))
        );
        assert_eq!(
            header("Public Property Let Name(v As String)").map(|h| h.0.accessor()),
            Some(Some("Let"))
        );
        assert_eq!(
            header("Private Declare PtrSafe Function GetTickCount Lib \"kernel32\" () As Long"),
            None
        );
        assert_eq!(header("Exit Sub"), None);
        assert_eq!(header("Subtotal = 1"), None);
        assert_eq!(header("Property = 1"), None);
        assert!(is_procedure_end("End Sub"));
        assert!(is_procedure_end("  end function ' done"));
        assert!(!is_procedure_end("End If"));
        assert!(!is_procedure_end("End Sub x"));
    }
}
