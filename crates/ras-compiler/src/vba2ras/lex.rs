//! The lexer: VBA lines as tokens, joined into logical lines.

use super::*;

#[derive(Clone, Debug, PartialEq)]
pub(super) enum Tok {
    /// An identifier or keyword (type-declaration character removed), and that character.
    Word(String, Option<char>),
    /// `[name]`: an identifier that may be a keyword.
    Bracketed(String),
    /// A number already written as RAS (`123`, `1.5`, `0xFF`).
    Num(String, bool),
    Str(String),
    Date(String),
    Op(&'static str),
    /// Statement separator `:`.
    Colon,
}

impl Tok {
    pub(super) fn is_kw(&self, kw: &str) -> bool {
        matches!(self, Tok::Word(w, None) if w.eq_ignore_ascii_case(kw))
    }

    pub(super) fn is_op(&self, op: &str) -> bool {
        matches!(self, Tok::Op(o) if *o == op)
    }
}

/// One logical line: continuation lines joined, its comment split off.
#[derive(Clone, Debug)]
pub(super) struct Line {
    pub(super) toks: Vec<Tok>,
    pub(super) comment: Option<String>,
    /// Original text (all physical lines).
    pub(super) src: String,
    /// A label at the start (`Handler:` or a line number).
    pub(super) label: Option<String>,
    pub(super) blank_before: bool,
    /// The line could not be read.
    pub(super) bad: bool,
    /// Index of the physical line it starts on (0-based).
    pub(super) first: usize,
}

pub(super) const OPS: &[&str] = &[
    ":=", "<>", "<=", ">=", "=", "<", ">", "+", "-", "*", "/", "\\", "^", "&", "(", ")", ",", ".",
    "!", ";",
];

/// Words after which a `#` is a file number (`Print #1`, `As #f`), not a date literal.
pub(super) const FILE_NUMBER_AFTER: &[&str] = &[
    "print", "write", "input", "get", "put", "close", "seek", "lock", "unlock", "width", "as",
    "eof", "lof", "loc", "fileattr",
];

pub(super) fn lex(code: &str) -> Result<Vec<Tok>, ()> {
    let chars: Vec<char> = code.chars().collect();
    let mut out = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if c.is_whitespace() {
            i += 1;
            continue;
        }
        if c == '"' {
            let mut s = String::new();
            i += 1;
            loop {
                match chars.get(i) {
                    None => return Err(()),
                    Some('"') if chars.get(i + 1) == Some(&'"') => {
                        s.push('"');
                        i += 2;
                    }
                    Some('"') => {
                        i += 1;
                        break;
                    }
                    Some(ch) => {
                        s.push(*ch);
                        i += 1;
                    }
                }
            }
            out.push(Tok::Str(s));
            continue;
        }
        if c == '#' {
            // A file number: `Print #1, …`, `Open … As #f`, `Close #1, #2`, `Input(5, #1)`.
            let file_number = match out.last() {
                Some(Tok::Word(w, None)) => {
                    FILE_NUMBER_AFTER.contains(&w.to_ascii_lowercase().as_str())
                }
                Some(Tok::Op(",") | Tok::Op("(")) => true,
                _ => false,
            };
            // Date literal `#1/2/2020#` (a `#` elsewhere is a file number or a suffix).
            if let Some(end) = chars[i + 1..].iter().position(|&ch| ch == '#') {
                let inner: String = chars[i + 1..i + 1 + end].iter().collect();
                if !inner.is_empty()
                    && inner
                        .chars()
                        .all(|ch| ch.is_ascii_alphanumeric() || " /-:.,".contains(ch))
                    && (!file_number || inner.contains(['/', '-', ':']) || {
                        // `#Jan 1, 2020#`: a month written as a name.
                        let lower = inner.to_ascii_lowercase();
                        [
                            "jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct",
                            "nov", "dec",
                        ]
                        .iter()
                        .any(|m| {
                            lower
                                .split(|c: char| !c.is_ascii_alphabetic())
                                .any(|w| w.starts_with(m))
                        })
                    })
                {
                    out.push(Tok::Date(inner));
                    i += end + 2;
                    continue;
                }
            }
            if file_number {
                out.push(Tok::Op("#"));
                i += 1;
                continue;
            }
            return Err(());
        }
        if c == '&'
            && matches!(chars.get(i + 1), Some('H' | 'h' | 'O' | 'o'))
            && chars.get(i + 2).is_some_and(|ch| ch.is_ascii_hexdigit())
        {
            let octal = matches!(chars[i + 1], 'O' | 'o');
            let mut j = i + 2;
            while j < chars.len() && chars[j].is_ascii_hexdigit() {
                j += 1;
            }
            let digits: String = chars[i + 2..j].iter().collect();
            if matches!(chars.get(j), Some('&' | '%' | '^')) {
                j += 1;
            }
            let text = if octal {
                i64::from_str_radix(&digits, 8)
                    .map(|v| v.to_string())
                    .map_err(|_| ())?
            } else {
                format!("0x{}", digits.to_uppercase())
            };
            out.push(Tok::Num(text, false));
            i = j;
            continue;
        }
        if c.is_ascii_digit()
            || (c == '.' && chars.get(i + 1).is_some_and(|ch| ch.is_ascii_digit()))
        {
            let mut j = i;
            while j < chars.len() && (chars[j].is_ascii_digit() || chars[j] == '.') {
                j += 1;
            }
            if j < chars.len()
                && matches!(chars[j], 'E' | 'e' | 'D' | 'd')
                && chars
                    .get(j + 1)
                    .is_some_and(|ch| ch.is_ascii_digit() || *ch == '-' || *ch == '+')
            {
                j += 2;
                while j < chars.len() && chars[j].is_ascii_digit() {
                    j += 1;
                }
            }
            let mut text: String = chars[i..j]
                .iter()
                .collect::<String>()
                .replace(['D', 'd'], "e");
            let mut float = text.contains(['.', 'e', 'E']);
            match chars.get(j) {
                Some('#') | Some('!') | Some('@') => {
                    float = true;
                    j += 1;
                }
                Some('&') | Some('%') | Some('^') => j += 1,
                _ => {}
            }
            if text.starts_with('.') {
                text.insert(0, '0');
            }
            if float && !text.contains(['.', 'e', 'E']) {
                text.push_str(".0");
            }
            out.push(Tok::Num(text, float));
            i = j;
            continue;
        }
        if c.is_alphabetic() || c == '_' {
            let mut j = i;
            while j < chars.len() && (chars[j].is_alphanumeric() || chars[j] == '_') {
                j += 1;
            }
            let word: String = chars[i..j].iter().collect();
            let suffix = match chars.get(j) {
                // `x&` is a suffix only when not followed by an operand (`a &b` is a concatenation).
                Some(&ch @ ('$' | '%' | '&' | '!' | '#' | '@'))
                    if !chars
                        .get(j + 1)
                        .is_some_and(|n| n.is_alphanumeric() || *n == '"' || *n == '_') =>
                {
                    j += 1;
                    Some(ch)
                }
                _ => None,
            };
            out.push(Tok::Word(word, suffix));
            i = j;
            continue;
        }
        if c == '[' {
            let end = chars[i..].iter().position(|&ch| ch == ']').ok_or(())?;
            out.push(Tok::Bracketed(chars[i + 1..i + end].iter().collect()));
            i += end + 1;
            continue;
        }
        if c == ':' && chars.get(i + 1) != Some(&'=') {
            out.push(Tok::Colon);
            i += 1;
            continue;
        }
        let rest: String = chars[i..chars.len().min(i + 2)].iter().collect();
        let Some(op) = OPS.iter().find(|op| rest.starts_with(**op)) else {
            return Err(());
        };
        out.push(Tok::Op(op));
        i += op.chars().count();
    }
    Ok(out)
}

/// Splits a physical line into code and comment (`'` or `Rem` outside strings).
/// A variable declared as an array of fixed size (`a(1 To 8)`).
pub(super) fn fixed_array(v: &VarDecl) -> bool {
    v.dims.as_ref().is_some_and(|d| !d.is_empty())
}

/// The bounds of a fixed-size array whose bounds are numbers (`ax(3)`, `ax(1 To 3, 0 To 1)`),
/// the lower bound of a dimension without one being `base` (`Option Base`).
pub(super) fn literal_bounds(v: &VarDecl, base: i64) -> Option<Vec<(i64, i64)>> {
    fn number(e: &Expr) -> Option<i64> {
        match e {
            Expr::Num(n, false) => n.parse().ok(),
            Expr::Unary("-", inner) => number(inner).map(|n| -n),
            Expr::Paren(inner) => number(inner),
            _ => None,
        }
    }
    let dims = v.dims.as_ref().filter(|d| !d.is_empty())?;
    dims.iter()
        .map(|(lo, hi)| {
            let lo = match lo {
                Some(e) => number(e)?,
                None => base,
            };
            Some((lo, number(hi)?))
        })
        .collect()
}

/// `line` with the first whole-word `word` (any case) replaced by `with`.
pub(super) fn replace_word(line: &str, word: &str, with: &str) -> String {
    let lower = line.to_lowercase();
    let is_ident = |c: char| c.is_alphanumeric() || c == '_';
    for (i, _) in lower.match_indices(&word.to_lowercase()) {
        let before = line[..i].chars().next_back();
        let after = line[i + word.len()..].chars().next();
        if !before.is_some_and(is_ident) && !after.is_some_and(is_ident) {
            return format!("{}{with}{}", &line[..i], &line[i + word.len()..]);
        }
    }
    line.to_string()
}

pub(super) fn split_comment(line: &str) -> (String, Option<String>) {
    let (code, comment) = vbatext::split_comment(line);
    (code.to_string(), comment.map(str::to_string))
}

pub(super) fn logical_lines(code: &str) -> Vec<Line> {
    let text = code.replace("\r\n", "\n").replace('\r', "\n");
    let physical: Vec<&str> = text.lines().collect();
    let mut out = Vec::new();
    let mut i = 0;
    let mut blank = false;
    while i < physical.len() {
        let first = i;
        let mut src = physical[i].to_string();
        let (mut code, mut comment) = split_comment(physical[i]);
        // ` _` at the end continues the statement on the next line.
        while comment.is_none() && vbatext::is_continued(&code) && i + 1 < physical.len() {
            i += 1;
            src.push('\n');
            src.push_str(physical[i]);
            let trimmed = code.trim_end();
            code = format!("{} ", &trimmed[..trimmed.len() - 1]);
            let (next, c) = split_comment(physical[i]);
            code.push_str(next.trim_start());
            comment = c;
        }
        i += 1;
        if code.trim().is_empty() && comment.is_none() {
            blank = true;
            continue;
        }
        // A label: `Name:` or a line number at the start.
        let mut label = None;
        let trimmed = code.trim_start();
        let word: String = trimmed
            .chars()
            .take_while(|c| c.is_alphanumeric() || *c == '_')
            .collect();
        if !word.is_empty() {
            let after = &trimmed[word.len()..];
            if word.chars().all(|c| c.is_ascii_digit()) {
                label = Some(word.clone());
                code = after.to_string();
            } else if after.starts_with(':')
                && !after.starts_with(":=")
                && (!is_keyword(&word) || is_name_keyword(&word))
            {
                label = Some(word.clone());
                code = after[1..].to_string();
            }
        }
        let (toks, bad) = match lex(&code) {
            Ok(t) => (t, false),
            Err(()) => (Vec::new(), true),
        };
        out.push(Line {
            toks,
            comment,
            src,
            label,
            blank_before: blank,
            bad,
            first,
        });
        blank = false;
    }
    out
}

pub(super) const KEYWORDS: &[&str] = &[
    "and",
    "as",
    "byref",
    "byval",
    "call",
    "case",
    "const",
    "declare",
    "dim",
    "do",
    "each",
    "else",
    "elseif",
    "end",
    "enum",
    "eqv",
    "erase",
    "error",
    "event",
    "exit",
    "false",
    "for",
    "friend",
    "function",
    "get",
    "global",
    "gosub",
    "goto",
    "if",
    "imp",
    "implements",
    "in",
    "is",
    "let",
    "like",
    "loop",
    "me",
    "mod",
    "new",
    "next",
    "not",
    "nothing",
    "on",
    "option",
    "optional",
    "or",
    "paramarray",
    "preserve",
    "private",
    "property",
    "public",
    "raiseevent",
    "redim",
    "resume",
    "return",
    "select",
    "set",
    "static",
    "step",
    "stop",
    "sub",
    "then",
    "to",
    "true",
    "type",
    "typeof",
    "until",
    "wend",
    "while",
    "with",
    "withevents",
    "xor",
];

pub(super) fn is_keyword(word: &str) -> bool {
    KEYWORDS.contains(&word.to_ascii_lowercase().as_str())
}

/// Keywords of statements that VBA also accepts as the name of a variable, of a function or
/// of a label (`Step = 1`, `Error:`).
pub(super) fn is_name_keyword(word: &str) -> bool {
    [
        "mid", "string", "date", "error", "get", "input", "len", "step",
    ]
    .contains(&word.to_ascii_lowercase().as_str())
}

/// Conditional compilation (`#If … Then` / `#ElseIf` / `#Else` / `#End If`, `#Const`) decided
/// as 64-bit Excel for Windows compiles it (`VBA7`, `Win64` and `Win32` are true, `Mac` and
/// `Win16` false): the lines left out and the directives themselves become blank lines.
pub(super) fn conditional(text: &str) -> String {
    if !text.lines().any(|l| l.trim_start().starts_with('#')) {
        return text.to_string();
    }
    let mut consts: HashMap<String, i64> = [
        ("vba7", -1),
        ("win64", -1),
        ("win32", -1),
        ("vba6", 0),
        ("win16", 0),
        ("mac", 0),
        ("true", -1),
        ("false", 0),
    ]
    .into_iter()
    .map(|(k, v)| (k.to_string(), v))
    .collect();
    // One entry for each open `#If`: (the enclosing lines are kept, a branch was taken, this
    // branch is kept).
    let mut stack: Vec<(bool, bool, bool)> = Vec::new();
    let mut out = Vec::new();
    let mut lines = text.lines();
    while let Some(line) = lines.next() {
        let trimmed = line.trim_start();
        let active = stack.last().is_none_or(|s| s.2);
        let Some(rest) = trimmed.strip_prefix('#') else {
            out.push(if active { line } else { "" });
            continue;
        };
        let (code, _) = split_comment(rest);
        let mut code = code.trim().to_string();
        // (A directive continued on the next line.)
        let mut extra = 0;
        while vbatext::is_continued(&code) {
            let Some(next) = lines.next() else { break };
            let t = code.trim_end();
            code = format!("{} {}", &t[..t.len() - 1], split_comment(next).0.trim());
            extra += 1;
        }
        let lower = code.to_ascii_lowercase();
        let word = |w: &str| {
            lower.starts_with(w)
                && !lower[w.len()..]
                    .chars()
                    .next()
                    .is_some_and(|c| c.is_alphanumeric() || c == '_')
        };
        let cond = |from: usize, consts: &HashMap<String, i64>| {
            let c = lower[from..].trim();
            let c = c.strip_suffix("then").unwrap_or(c);
            cond_value(c, consts) != 0
        };
        if word("if") {
            let taken = active && cond(2, &consts);
            stack.push((active, taken, taken));
        } else if word("elseif") {
            if let Some(top) = stack.last_mut() {
                let taken = top.0 && !top.1 && cond(6, &consts);
                top.1 |= taken;
                top.2 = taken;
            }
        } else if word("else") {
            if let Some(top) = stack.last_mut() {
                top.2 = top.0 && !top.1;
                top.1 = true;
            }
        } else if word("end") {
            stack.pop();
        } else if word("const") {
            if let (true, Some((name, value))) = (active, lower[5..].split_once('=')) {
                let v = cond_value(value, &consts);
                consts.insert(name.trim().to_string(), v);
            }
        } else {
            // Not a directive (`#1/2/2024#` cannot start a line; a file number neither).
            out.push(if active { line } else { "" });
            out.extend(std::iter::repeat_n("", extra));
            continue;
        }
        out.push("");
        out.extend(std::iter::repeat_n("", extra));
    }
    out.join("\n")
}

/// The value of a conditional compilation expression: constants, numbers, `Not`, `And`, `Or`,
/// comparisons and parentheses. A name that is not defined is 0, as in VBA.
fn cond_value(text: &str, consts: &HashMap<String, i64>) -> i64 {
    let mut toks: Vec<String> = Vec::new();
    let chars: Vec<char> = text.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if c.is_whitespace() {
            i += 1;
        } else if c.is_alphanumeric() || c == '_' {
            let start = i;
            while i < chars.len() && (chars[i].is_alphanumeric() || chars[i] == '_') {
                i += 1;
            }
            toks.push(chars[start..i].iter().collect::<String>().to_lowercase());
        } else if (c == '<' || c == '>') && matches!(chars.get(i + 1), Some('=' | '>')) {
            toks.push(chars[i..i + 2].iter().collect());
            i += 2;
        } else {
            toks.push(c.to_string());
            i += 1;
        }
    }
    struct P<'a> {
        toks: Vec<String>,
        at: usize,
        consts: &'a HashMap<String, i64>,
    }
    impl P<'_> {
        fn peek(&self) -> &str {
            self.toks.get(self.at).map(String::as_str).unwrap_or("")
        }
        fn or(&mut self) -> i64 {
            let mut v = self.and();
            while self.peek() == "or" {
                self.at += 1;
                v |= self.and();
            }
            v
        }
        fn and(&mut self) -> i64 {
            let mut v = self.not();
            while self.peek() == "and" {
                self.at += 1;
                v &= self.not();
            }
            v
        }
        fn not(&mut self) -> i64 {
            if self.peek() == "not" {
                self.at += 1;
                return !self.not();
            }
            self.rel()
        }
        fn rel(&mut self) -> i64 {
            let a = self.atom();
            let op = self.peek().to_string();
            let test: fn(i64, i64) -> bool = match op.as_str() {
                "=" => |a, b| a == b,
                "<>" => |a, b| a != b,
                "<" => |a, b| a < b,
                ">" => |a, b| a > b,
                "<=" => |a, b| a <= b,
                ">=" => |a, b| a >= b,
                _ => return a,
            };
            self.at += 1;
            let b = self.atom();
            if test(a, b) {
                -1
            } else {
                0
            }
        }
        fn atom(&mut self) -> i64 {
            let t = self.peek().to_string();
            self.at += 1;
            match t.as_str() {
                "(" => {
                    let v = self.or();
                    self.at += 1;
                    v
                }
                "-" => -self.atom(),
                _ => t
                    .parse()
                    .ok()
                    .or_else(|| self.consts.get(&t).copied())
                    .unwrap_or(0),
            }
        }
    }
    P {
        toks,
        at: 0,
        consts,
    }
    .or()
}
