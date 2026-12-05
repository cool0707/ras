//! A check of the VBA the compiler generated (spec §13.8): what the VBE would refuse to compile.
//!
//! Without Excel, a compile error of the generated code (a block left open, a name declared
//! twice, a `Declare` without `PtrSafe` on 64-bit Office) is found only when the workbook is
//! opened. Such an error is a defect of the compiler, not of the program, so `ras build` checks
//! the generated modules and reports what it finds as one (E0904).
//!
//! The code is checked for both 32-bit and 64-bit Office (VBA7, with `Win64` false and true):
//! the conditional compilation (`#If … Then` / `#ElseIf` / `#Else` / `#End If`) is resolved for
//! each, and the lines that remain are checked:
//!
//! * the blocks (`Sub` / `Function` / `Property`, `If`, `For`, `Do`, `While`, `Select Case`,
//!   `With`, `Type`, `Enum`) close in order, and no procedure is inside another;
//! * a name is declared once at module level (a `Property Get` and its `Let` / `Set` share one),
//!   and once in a procedure;
//! * string literals and parentheses are balanced on each logical line;
//! * on 64-bit, every `Declare` is `PtrSafe`;
//! * a line has at most 1023 characters and 24 line continuations.

use std::collections::HashMap;

/// The configurations the code is checked for: (description, `VBA7`, `Win64`).
const CONFIGS: &[(&str, bool, bool)] = &[("32bit", true, false), ("64bit", true, true)];

/// The problems of `code` (one VBA module), as messages in the display language. Empty when it
/// looks compilable.
pub fn check(code: &str) -> Vec<String> {
    let mut out = Vec::new();
    for (line_no, line) in code.lines().enumerate() {
        if line.chars().count() > 1023 {
            out.push(ras_i18n::trf!(
                "{} 行目が 1023 文字を超えています",
                "line {} is longer than 1023 characters",
                line_no + 1
            ));
        }
    }
    let logical = logical_lines(code, &mut out);
    for &(name, vba7, win64) in CONFIGS {
        let lines = resolve(&logical, vba7, win64, &mut out, name);
        for p in check_lines(&lines, win64) {
            let msg = ras_i18n::trf!("{p}（{name}）", "{p} ({name})");
            if !out.contains(&msg) {
                out.push(msg);
            }
        }
    }
    // The same problem in both configurations is reported once.
    let mut seen = Vec::new();
    out.retain(|m| {
        let key = m
            .trim_end_matches("（32bit）")
            .trim_end_matches("（64bit）")
            .trim_end_matches(" (32bit)")
            .trim_end_matches(" (64bit)")
            .to_string();
        if seen.contains(&key) {
            false
        } else {
            seen.push(key);
            true
        }
    });
    out
}

/// A line of code with the continuations joined: (first physical line, 1-based; the text without
/// its comment).
type Logical = (usize, String);

/// Strips a comment (outside a string literal); `None` when a string literal is not closed.
fn strip_comment(line: &str) -> Option<String> {
    let mut out = String::new();
    let mut in_str = false;
    let mut chars = line.chars().peekable();
    while let Some(c) = chars.next() {
        if in_str {
            out.push(c);
            if c == '"' {
                if chars.peek() == Some(&'"') {
                    out.push(chars.next().unwrap_or('"'));
                } else {
                    in_str = false;
                }
            }
            continue;
        }
        match c {
            '"' => {
                in_str = true;
                out.push(c);
            }
            '\'' => break,
            _ => out.push(c),
        }
    }
    if in_str {
        return None;
    }
    // `Rem` comments.
    let t = out.trim_start();
    if t.eq_ignore_ascii_case("rem") || t.get(..4).is_some_and(|p| p.eq_ignore_ascii_case("rem ")) {
        return Some(String::new());
    }
    Some(out)
}

fn logical_lines(code: &str, out: &mut Vec<String>) -> Vec<Logical> {
    let mut lines = Vec::new();
    let mut current: Option<(usize, String, usize)> = None;
    for (i, raw) in code.lines().enumerate() {
        let no = i + 1;
        if raw.starts_with("Attribute ") && current.is_none() {
            continue;
        }
        let Some(text) = strip_comment(raw) else {
            out.push(ras_i18n::trf!(
                "{no} 行目の文字列リテラルが閉じていません",
                "the string literal on line {no} is not closed"
            ));
            continue;
        };
        let trimmed = text.trim_end();
        let continued = trimmed.ends_with(" _") || trimmed == "_";
        let body = if continued {
            trimmed[..trimmed.len() - 1].to_string()
        } else {
            text.clone()
        };
        match current.as_mut() {
            Some((_, acc, n)) => {
                acc.push_str(&body);
                *n += 1;
            }
            None => current = Some((no, body, 0)),
        }
        if !continued {
            if let Some((first, text, n)) = current.take() {
                if n > 24 {
                    out.push(ras_i18n::trf!(
                        "{first} 行目からの行継続が 24 個を超えています",
                        "the line from line {first} has more than 24 line continuations"
                    ));
                }
                lines.push((first, text));
            }
        }
    }
    if let Some((first, text, _)) = current {
        lines.push((first, text));
    }
    lines
}

/// The words of a line, outside string literals (upper case), for matching keywords.
fn words(line: &str) -> Vec<String> {
    let mut out = Vec::new();
    let mut word = String::new();
    let mut in_str = false;
    for c in line.chars() {
        if c == '"' {
            in_str = !in_str;
            if !word.is_empty() {
                out.push(std::mem::take(&mut word));
            }
            continue;
        }
        if in_str {
            continue;
        }
        if c.is_alphanumeric() || c == '_' || c == '#' || c == '$' {
            word.push(c);
        } else {
            if !word.is_empty() {
                out.push(std::mem::take(&mut word));
            }
            if c == ':' || c == '(' || c == ')' || c == '=' || c == ',' {
                out.push(c.to_string());
            }
        }
    }
    if !word.is_empty() {
        out.push(word);
    }
    out.into_iter().map(|w| w.to_uppercase()).collect()
}

/// The value of the condition of `#If` / `#ElseIf` (`VBA7`, `Win64`, `Not`, `And`, `Or`,
/// `True`, `False`); `None` when it has anything else.
fn condition(text: &str, vba7: bool, win64: bool) -> Option<bool> {
    let w = words(text);
    // Between the directive and `Then`.
    let cond: Vec<&str> = w
        .iter()
        .skip(1)
        .take_while(|x| *x != "THEN")
        .map(String::as_str)
        .collect();
    // Or of Ands of (Not) atoms, no parentheses.
    let mut any = false;
    for term in cond.split(|x| *x == "OR") {
        let mut all = true;
        for factor in term.split(|x| *x == "AND") {
            let (neg, atom) = match factor {
                ["NOT", a] => (true, *a),
                [a] => (false, *a),
                _ => return None,
            };
            let v = match atom {
                "VBA7" => vba7,
                "WIN64" => win64,
                "WIN32" => true,
                "VBA6" => true,
                "MAC" => false,
                "TRUE" => true,
                "FALSE" => false,
                _ => return None,
            };
            all &= v != neg;
        }
        any |= all;
    }
    Some(any)
}

/// The lines compiled in a configuration.
fn resolve(
    lines: &[Logical],
    vba7: bool,
    win64: bool,
    out: &mut Vec<String>,
    name: &str,
) -> Vec<Logical> {
    // Per open `#If`: (whether an earlier branch was taken, whether this branch is active).
    let mut stack: Vec<(bool, bool)> = Vec::new();
    let mut result = Vec::new();
    let active = |stack: &[(bool, bool)]| stack.iter().all(|(_, on)| *on);
    for (no, text) in lines {
        let w = words(text);
        let first = w.first().map(String::as_str).unwrap_or_default();
        match first {
            "#IF" => {
                let v = condition(text, vba7, win64).unwrap_or(false);
                stack.push((v, v));
            }
            "#ELSEIF" => match stack.last_mut() {
                Some((taken, on)) => {
                    let v = !*taken && condition(text, vba7, win64).unwrap_or(false);
                    *on = v;
                    *taken |= v;
                }
                None => out.push(ras_i18n::trf!(
                    "{no} 行目の `#ElseIf` に対応する `#If` がありません（{name}）",
                    "`#ElseIf` on line {no} has no `#If` ({name})"
                )),
            },
            "#ELSE" => match stack.last_mut() {
                Some((taken, on)) => {
                    *on = !*taken;
                    *taken = true;
                }
                None => out.push(ras_i18n::trf!(
                    "{no} 行目の `#Else` に対応する `#If` がありません（{name}）",
                    "`#Else` on line {no} has no `#If` ({name})"
                )),
            },
            "#END" => {
                if stack.pop().is_none() {
                    out.push(ras_i18n::trf!(
                        "{no} 行目の `#End If` に対応する `#If` がありません（{name}）",
                        "`#End If` on line {no} has no `#If` ({name})"
                    ));
                }
            }
            "#CONST" => {}
            _ => {
                if active(&stack) {
                    result.push((*no, text.clone()));
                }
            }
        }
    }
    if !stack.is_empty() {
        out.push(ras_i18n::trf!(
            "`#If` が閉じていません（{name}）",
            "an `#If` is not closed ({name})"
        ));
    }
    result
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Block {
    Proc,
    If,
    For,
    Do,
    While,
    Select,
    With,
    Type,
    Enum,
}

impl Block {
    fn end(self) -> &'static str {
        match self {
            Block::Proc => "End Sub / End Function / End Property",
            Block::If => "End If",
            Block::For => "Next",
            Block::Do => "Loop",
            Block::While => "Wend",
            Block::Select => "End Select",
            Block::With => "End With",
            Block::Type => "End Type",
            Block::Enum => "End Enum",
        }
    }
}

/// The statements of a logical line (split at `:` outside strings; a label `Name:` stays).
fn statements(text: &str) -> Vec<String> {
    let mut out = Vec::new();
    let mut cur = String::new();
    let mut in_str = false;
    let mut chars = text.chars().peekable();
    while let Some(c) = chars.next() {
        if c == '"' {
            in_str = !in_str;
        }
        // `:=` is a named argument.
        if c == ':' && !in_str && chars.peek() != Some(&'=') {
            out.push(std::mem::take(&mut cur));
            continue;
        }
        cur.push(c);
    }
    out.push(cur);
    out.into_iter()
        .map(|s| {
            // A line number (`Erl`) before the statement.
            let t = s.trim();
            let digits = t.chars().take_while(char::is_ascii_digit).count();
            if digits > 0 && t[digits..].starts_with(char::is_whitespace) {
                t[digits..].trim().to_string()
            } else {
                t.to_string()
            }
        })
        .filter(|s| !s.is_empty() && !s.chars().all(|c| c.is_ascii_digit()))
        .collect()
}

/// The name a procedure header declares, with its kind (`SUB`, `FUNCTION`, `PROPERTY GET`…).
fn proc_header(w: &[String]) -> Option<(String, String)> {
    let mut i = 0;
    while i < w.len() && matches!(w[i].as_str(), "PUBLIC" | "PRIVATE" | "FRIEND" | "STATIC") {
        i += 1;
    }
    match w.get(i).map(String::as_str) {
        Some("SUB") | Some("FUNCTION") => Some((w[i].clone(), w.get(i + 1)?.clone())),
        Some("PROPERTY") => Some((format!("PROPERTY {}", w.get(i + 1)?), w.get(i + 2)?.clone())),
        _ => None,
    }
}

fn balanced_parens(text: &str) -> bool {
    let mut depth = 0i32;
    let mut in_str = false;
    for c in text.chars() {
        match c {
            '"' => in_str = !in_str,
            '(' if !in_str => depth += 1,
            ')' if !in_str => {
                depth -= 1;
                if depth < 0 {
                    return false;
                }
            }
            _ => {}
        }
    }
    depth == 0
}

/// The variables a `Dim` / `Private` / `Public` / `Static` / `Const` statement declares.
fn declared_names(w: &[String], text: &str) -> Vec<String> {
    let _ = w;
    // After the keyword(s): `a As Long, b(1 To 3) As String, c`.
    let t = text.trim();
    let mut rest = t;
    loop {
        let lower = rest.to_ascii_lowercase();
        let mut cut = None;
        for kw in [
            "dim ",
            "private ",
            "public ",
            "static ",
            "const ",
            "global ",
            "withevents ",
        ] {
            if lower.starts_with(kw) {
                cut = Some(kw.len());
            }
        }
        match cut {
            Some(n) => rest = rest[n..].trim_start(),
            None => break,
        }
    }
    let mut parts = Vec::new();
    let mut depth = 0i32;
    let mut in_str = false;
    let mut cur = String::new();
    for c in rest.chars() {
        match c {
            '"' => in_str = !in_str,
            '(' if !in_str => depth += 1,
            ')' if !in_str => depth -= 1,
            ',' if !in_str && depth == 0 => {
                parts.push(std::mem::take(&mut cur));
                continue;
            }
            _ => {}
        }
        cur.push(c);
    }
    parts.push(cur);
    parts
        .iter()
        .map(|p| {
            p.trim_start()
                .chars()
                .take_while(|c| c.is_alphanumeric() || *c == '_')
                .collect::<String>()
                .to_uppercase()
        })
        .filter(|n| !n.is_empty())
        .collect()
}

fn check_lines(lines: &[Logical], win64: bool) -> Vec<String> {
    let mut out = Vec::new();
    let mut stack: Vec<(Block, usize)> = Vec::new();
    // Module level: name → (kind, line). A property's Get / Let / Set share a name.
    let mut module_names: HashMap<String, (String, usize)> = HashMap::new();
    let mut locals: HashMap<String, usize> = HashMap::new();
    let mut in_type = false;
    for (no, text) in lines {
        let no = *no;
        if !balanced_parens(text) {
            out.push(ras_i18n::trf!(
                "{no} 行目の括弧が対応していません",
                "the parentheses on line {no} do not match"
            ));
        }
        for stmt in statements(text) {
            let w = words(&stmt);
            let Some(first) = w.first().map(String::as_str) else {
                continue;
            };
            let close = |stack: &mut Vec<(Block, usize)>,
                         b: Block,
                         out: &mut Vec<String>,
                         what: &str| {
                match stack.last() {
                    Some((top, _)) if *top == b => {
                        stack.pop();
                    }
                    Some((top, at)) => out.push(ras_i18n::trf!(
                        "{no} 行目の `{what}` の前に、{at} 行目のブロックが閉じていません（`{}` が必要です）",
                        "before `{what}` on line {no}, the block of line {at} is not closed (it needs `{}`)",
                        top.end()
                    )),
                    None => out.push(ras_i18n::trf!(
                        "{no} 行目の `{what}` に対応するブロックがありません",
                        "`{what}` on line {no} closes no block"
                    )),
                }
            };
            if in_type {
                if first == "END" && w.get(1).is_some_and(|x| x == "TYPE") {
                    in_type = false;
                    close(&mut stack, Block::Type, &mut out, "End Type");
                }
                continue;
            }
            // Declarations.
            if let Some((kind, name)) = proc_header(&w) {
                if stack.iter().any(|(b, _)| *b == Block::Proc) {
                    out.push(ras_i18n::trf!(
                        "{no} 行目のプロシージャ `{name}` が、ほかのプロシージャの中にあります",
                        "the procedure `{name}` on line {no} is inside another procedure"
                    ));
                }
                if !stack.is_empty() {
                    let (b, at) = stack[0];
                    out.push(ras_i18n::trf!(
                        "{at} 行目のブロックが閉じていません（`{}` が必要です）",
                        "the block of line {at} is not closed (it needs `{}`)",
                        b.end()
                    ));
                    stack.clear();
                }
                let key = if kind.starts_with("PROPERTY") {
                    format!("{name} {kind}")
                } else {
                    name.clone()
                };
                let clash = module_names.get(&name).filter(|(k, _)| {
                    !(k.starts_with("PROPERTY") && kind.starts_with("PROPERTY") && *k != kind)
                });
                if let Some((_, at)) = clash {
                    out.push(ras_i18n::trf!(
                        "{no} 行目の `{name}` は {at} 行目で既に宣言されています",
                        "`{name}` on line {no} is already declared on line {at}"
                    ));
                }
                let _ = key;
                module_names
                    .entry(name.clone())
                    .or_insert((kind.clone(), no));
                if kind.starts_with("PROPERTY") {
                    module_names.insert(format!("{name} {kind}"), (kind, no));
                }
                stack.push((Block::Proc, no));
                locals.clear();
                // The parameters are locals too.
                continue;
            }
            let in_proc = stack.iter().any(|(b, _)| *b == Block::Proc);
            let decl_kw = matches!(
                first,
                "DIM" | "PRIVATE" | "PUBLIC" | "STATIC" | "CONST" | "GLOBAL"
            );
            if first == "DECLARE" || (decl_kw && w.iter().take(3).any(|x| x == "DECLARE")) {
                if win64 && !w.iter().any(|x| x == "PTRSAFE") {
                    out.push(ras_i18n::trf!(
                        "{no} 行目の `Declare` に `PtrSafe` がありません（64bit の Office ではコンパイル エラーになります）",
                        "`Declare` on line {no} has no `PtrSafe` (a compile error on 64-bit Office)"
                    ));
                }
                let pos = w.iter().position(|x| x == "SUB" || x == "FUNCTION");
                if let Some(name) = pos.and_then(|p| w.get(p + 1)) {
                    if let Some((_, at)) = module_names.get(name) {
                        out.push(ras_i18n::trf!(
                            "{no} 行目の `{name}` は {at} 行目で既に宣言されています",
                            "`{name}` on line {no} is already declared on line {at}"
                        ));
                    }
                    module_names.insert(name.clone(), ("DECLARE".into(), no));
                }
                continue;
            }
            if decl_kw && w.get(1).is_some_and(|x| x == "TYPE" || x == "ENUM")
                || first == "TYPE"
                || first == "ENUM"
            {
                let is_type = w.iter().take(2).any(|x| x == "TYPE");
                let name = w
                    .iter()
                    .skip_while(|x| *x != "TYPE" && *x != "ENUM")
                    .nth(1)
                    .cloned()
                    .unwrap_or_default();
                if let Some((_, at)) = module_names.get(&name) {
                    out.push(ras_i18n::trf!(
                        "{no} 行目の `{name}` は {at} 行目で既に宣言されています",
                        "`{name}` on line {no} is already declared on line {at}"
                    ));
                }
                module_names.insert(name, ("TYPE".into(), no));
                if is_type {
                    in_type = true;
                    stack.push((Block::Type, no));
                } else {
                    stack.push((Block::Enum, no));
                }
                continue;
            }
            if decl_kw && w.get(1).is_some_and(|x| x == "EVENT") {
                if let Some(name) = w.get(2) {
                    if let Some((_, at)) = module_names.get(name) {
                        out.push(ras_i18n::trf!(
                            "{no} 行目の `{name}` は {at} 行目で既に宣言されています",
                            "`{name}` on line {no} is already declared on line {at}"
                        ));
                    }
                    module_names.insert(name.clone(), ("EVENT".into(), no));
                }
                continue;
            }
            if decl_kw
                && !matches!(
                    w.get(1).map(String::as_str),
                    Some("SUB" | "FUNCTION" | "PROPERTY")
                )
            {
                for name in declared_names(&w, &stmt) {
                    if in_proc {
                        if let Some(at) = locals.get(&name) {
                            out.push(ras_i18n::trf!(
                                "{no} 行目のローカル変数 `{name}` は {at} 行目で既に宣言されています",
                                "the local variable `{name}` on line {no} is already declared on line {at}"
                            ));
                        }
                        locals.insert(name, no);
                    } else {
                        if let Some((_, at)) = module_names.get(&name) {
                            out.push(ras_i18n::trf!(
                                "{no} 行目の `{name}` は {at} 行目で既に宣言されています",
                                "`{name}` on line {no} is already declared on line {at}"
                            ));
                        }
                        module_names.insert(name, ("VAR".into(), no));
                    }
                }
                continue;
            }
            if stack.last().is_some_and(|(b, _)| *b == Block::Enum) {
                if first == "END" && w.get(1).is_some_and(|x| x == "ENUM") {
                    stack.pop();
                }
                continue;
            }
            // Blocks.
            match first {
                "END" => match w.get(1).map(String::as_str) {
                    Some("SUB") | Some("FUNCTION") | Some("PROPERTY") => {
                        let what = format!("End {}", titled(&w[1]));
                        close(&mut stack, Block::Proc, &mut out, &what);
                    }
                    Some("IF") => close(&mut stack, Block::If, &mut out, "End If"),
                    Some("SELECT") => close(&mut stack, Block::Select, &mut out, "End Select"),
                    Some("WITH") => close(&mut stack, Block::With, &mut out, "End With"),
                    Some("ENUM") => close(&mut stack, Block::Enum, &mut out, "End Enum"),
                    _ => {}
                },
                "IF" => {
                    // A block `If` ends with `Then`; a one-line `If` has a statement after it.
                    if w.last().is_some_and(|x| x == "THEN") {
                        stack.push((Block::If, no));
                    }
                }
                "ELSEIF" | "ELSE" => {
                    if !matches!(stack.last(), Some((Block::If, _))) {
                        out.push(ras_i18n::trf!(
                            "{no} 行目の `{}` に対応する `If` がありません",
                            "`{}` on line {no} has no `If`",
                            titled(first)
                        ));
                    }
                }
                "FOR" => stack.push((Block::For, no)),
                "NEXT" => close(&mut stack, Block::For, &mut out, "Next"),
                "DO" => stack.push((Block::Do, no)),
                "LOOP" => close(&mut stack, Block::Do, &mut out, "Loop"),
                "WHILE" => stack.push((Block::While, no)),
                "WEND" => close(&mut stack, Block::While, &mut out, "Wend"),
                "SELECT" => stack.push((Block::Select, no)),
                "CASE" => {
                    if !matches!(stack.last(), Some((Block::Select, _))) {
                        out.push(ras_i18n::trf!(
                            "{no} 行目の `Case` が `Select Case` の中にありません",
                            "`Case` on line {no} is not inside `Select Case`"
                        ));
                    }
                }
                "WITH" => stack.push((Block::With, no)),
                _ => {}
            }
        }
    }
    for (b, at) in stack {
        out.push(ras_i18n::trf!(
            "{at} 行目のブロックが閉じていません（`{}` が必要です）",
            "the block of line {at} is not closed (it needs `{}`)",
            b.end()
        ));
    }
    out
}

fn titled(w: &str) -> String {
    let lower = w.to_lowercase();
    let mut c = lower.chars();
    match c.next() {
        Some(f) => f.to_uppercase().chain(c).collect(),
        None => String::new(),
    }
}

#[cfg(test)]
mod tests {
    use super::check;

    #[test]
    fn good_code_passes() {
        let code = "Option Explicit\r\n#If VBA7 Then\r\nPrivate Declare PtrSafe Function GetTickCount Lib \"kernel32\" () As Long\r\n#Else\r\nPrivate Declare Function GetTickCount Lib \"kernel32\" () As Long\r\n#End If\r\nPrivate m_x As Long\r\nPublic Property Get X() As Long\r\n    X = m_x\r\nEnd Property\r\nPublic Property Let X(ByVal v As Long)\r\n    m_x = v\r\nEnd Property\r\nPublic Function F(ByVal a As Long) As String\r\n    Dim i As Long, s As String\r\n    If a > 0 Then s = \"x:\" Else s = \"y\"\r\n    For i = 1 To a: s = s & \"'\": Next\r\n    Select Case a\r\n    Case 1: s = \"(\"\r\n10  If a = 3 Then\r\n20  End If\r\n    Case Else\r\n        Do While i > 0\r\n            i = i - 1\r\n        Loop\r\n    End Select\r\n    If a = 1 Then\r\n        MsgBox s, _\r\n            vbOKOnly ' comment (\r\n    ElseIf a = 2 Then\r\n    Else\r\n    End If\r\n    F = s\r\nEnd Function\r\n";
        assert_eq!(check(code), Vec::<String>::new());
    }

    /// A line that starts with a name that is not ASCII (`build.erl = false`: no line number
    /// in front of it) is not a `Rem` comment, and is read by characters.
    #[test]
    fn lines_that_start_with_names_that_are_not_ascii() {
        let code = "Public Sub A()\r\n    Dim 合計 As Long\r\n    合計 = 1\r\n    値 = 合計\r\n    Rem 合計\r\nEnd Sub\r\n";
        assert_eq!(check(code), Vec::<String>::new());
    }

    #[test]
    fn defects_are_found() {
        let p = check("Public Sub A()\r\n    If x Then\r\n    y = 1\r\nEnd Sub\r\n");
        assert!(p.iter().any(|m| m.contains("End If")), "{p:?}");
        let p = check("Public Sub A()\r\nEnd Sub\r\nPrivate Sub a()\r\nEnd Sub\r\n");
        assert!(p.iter().any(|m| m.contains("`A`")), "{p:?}");
        let p =
            check("Public Sub A()\r\n    Dim x As Long\r\n    Dim y, x As String\r\nEnd Sub\r\n");
        assert!(p.iter().any(|m| m.contains("`X`")), "{p:?}");
        let p = check("Private Declare Function GetTickCount Lib \"kernel32\" () As Long\r\n");
        assert!(
            p.iter()
                .any(|m| m.contains("PtrSafe") && m.contains("64bit")),
            "{p:?}"
        );
        let p = check("Public Sub A()\r\n    x = (1 + 2\r\nEnd Sub\r\n");
        assert_eq!(p.len(), 1, "{p:?}");
        let p = check("Public Sub A()\r\n    x = \"abc\r\nEnd Sub\r\n");
        assert_eq!(p.len(), 1, "{p:?}");
    }
}
