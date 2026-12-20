//! A language service for VBA as RAS on web's code editor edits it (spec §14.10.11): the
//! completion of the members of the object before a `.` (`Cells(1, 2).`, `ws.Range("A1").`,
//! the object of a `With`), of the names in scope, of the keywords that follow others and of
//! the names of the arguments of a call; hovers, parameter information, the definition of a
//! name, and the spellings VBA gives the names (as the VBE re-cases what is typed).
//!
//! The Excel and VBA objects are those of the bundled type definitions (`stdlib/*.d.ras`, the
//! names as the type libraries spell them); the project's are read from its modules here, by a
//! scan that takes code being typed (it does not need whole statements). The type of a variable
//! is its declaration's (`Dim ws As Worksheet`), else what was last `Set` into it before the
//! cursor (`Set ws = wb.Worksheets("Input")`, `Set d = CreateObject("Scripting.Dictionary")`),
//! else that of the collection a `For Each` goes over.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use crate::model::{ClassId, EnumId, FnId, FnKind, Program, Sym, Type, VarId};
use crate::query::kind;
use crate::Config;

// ---------------------------------------------------------------------------------------------
// The project

/// What a component of the VBA project is.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ModuleKind {
    Standard,
    Class,
    Form,
    /// A sheet's or the workbook's module (`Sheet1`, `ThisWorkbook`).
    Document,
}

/// A component of the VBA project: its code pane.
#[derive(Clone, Debug)]
pub struct ModuleInput {
    pub name: String,
    pub kind: ModuleKind,
    pub code: String,
    /// The controls of a form, or the ActiveX controls of a sheet: (name, type: `TextBox`).
    pub controls: Vec<(String, String)>,
}

/// An item of [`Analysis::completions`] (as `query::Completion`, for the editor).
#[derive(Clone, Debug, PartialEq)]
pub struct Item {
    pub label: String,
    pub kind: u32,
    pub detail: String,
    pub doc: Option<String>,
    /// The group: smaller first.
    pub sort: u8,
    /// Inserted instead of the label.
    pub insert: Option<String>,
    /// `insert` is a snippet: `$0` is where the cursor goes.
    pub snippet: bool,
}

/// [`Analysis::hover`]: the description (Markdown) of the name at a position, and the name's
/// range (byte offsets of the module).
#[derive(Clone, Debug)]
pub struct Hover {
    pub from: usize,
    pub to: usize,
    pub markdown: String,
}

/// A signature of [`Analysis::signature_help`].
#[derive(Clone, Debug)]
pub struct Signature {
    pub label: String,
    pub doc: Option<String>,
    /// Ranges of the parameters in the label (in chars), with their descriptions.
    pub params: Vec<((usize, usize), Option<String>)>,
    pub active: Option<usize>,
}

/// Where a name is declared: the module (its index) and the byte offset of the name.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Location {
    pub module: usize,
    pub offset: usize,
}

// ---------------------------------------------------------------------------------------------
// The host: the bundled type definitions

/// A name of the host visible everywhere.
#[derive(Clone, Copy, Debug)]
enum Global {
    Fn(FnId),
    Var(VarId),
    EnumMember(EnumId, usize),
    Namespace(&'static str),
}

struct Host {
    prog: Program,
    /// Class names (lower-cased) → class, by the order VBA finds them in the references.
    classes: HashMap<String, ClassId>,
    enums: HashMap<String, EnumId>,
    globals: HashMap<String, Global>,
    /// The namespace (`Excel`, `VBA`) of the file of a global (by its module).
    global_ns: HashMap<String, &'static str>,
}

/// The host namespaces, in the order VBA looks through the references of an Excel project.
const NAMESPACES: &[&str] = &[
    "VBA",
    "Excel",
    "Office",
    "MSForms",
    "Scripting",
    "VBScript",
    "ADODB",
    "FileIO",
];

impl Host {
    fn new() -> Host {
        let prog: Program = crate::analyze(Vec::new(), Config::default(), Default::default());
        let mut classes = HashMap::new();
        let mut enums = HashMap::new();
        for ns in NAMESPACES {
            let Some(members) = prog.namespaces.get(*ns) else {
                continue;
            };
            let mut names: Vec<(&String, &Sym)> = members.iter().collect();
            names.sort_by(|a, b| a.0.cmp(b.0));
            for (name, sym) in names {
                match sym {
                    Sym::Class(c) => {
                        classes.entry(name.to_lowercase()).or_insert(*c);
                    }
                    Sym::Enum(e) => {
                        enums.entry(name.to_lowercase()).or_insert(*e);
                    }
                    _ => {}
                }
            }
        }
        let mut globals = HashMap::new();
        let mut global_ns = HashMap::new();
        let ns_of_module = |m: usize| -> Option<&'static str> {
            let path = prog.modules.get(m)?.path.to_string_lossy().to_lowercase();
            ["vba", "excel", "office", "msforms", "scripting"]
                .iter()
                .find(|n| path.ends_with(&format!("{n}.d.ras")))
                .map(|n| match *n {
                    "vba" => "VBA",
                    "excel" => "Excel",
                    "office" => "Office",
                    "msforms" => "MSForms",
                    _ => "Scripting",
                })
        };
        let mut names: Vec<(&String, &Sym)> = prog.globals.iter().collect();
        names.sort_by(|a, b| a.0.cmp(b.0));
        for (_, sym) in names {
            let (name, g, module) = match sym {
                Sym::Fn(f) => {
                    let d = &prog.fns[*f];
                    if !matches!(d.kind, FnKind::Host { class: None }) {
                        continue;
                    }
                    (d.vba_name().to_string(), Global::Fn(*f), d.module)
                }
                Sym::Var(v) => {
                    let d = &prog.vars[*v];
                    if !d.declared {
                        continue;
                    }
                    (
                        d.host_name.clone().unwrap_or(d.name.clone()),
                        Global::Var(*v),
                        d.module,
                    )
                }
                Sym::EnumMember(e, i) => {
                    let d = &prog.enums[*e];
                    if !d.host {
                        continue;
                    }
                    (
                        d.members[*i].name.clone(),
                        Global::EnumMember(*e, *i),
                        d.module,
                    )
                }
                _ => continue,
            };
            if let Some(ns) = ns_of_module(module) {
                global_ns.insert(name.to_lowercase(), ns);
            }
            globals.entry(name.to_lowercase()).or_insert(g);
        }
        for ns in NAMESPACES {
            globals
                .entry(ns.to_lowercase())
                .or_insert(Global::Namespace(ns));
        }
        Host {
            prog,
            classes,
            enums,
            globals,
            global_ns,
        }
    }
}

thread_local! {
    static HOST: RefCell<Option<Rc<Host>>> = const { RefCell::new(None) };
}

fn host() -> Rc<Host> {
    HOST.with(|h| {
        h.borrow_mut()
            .get_or_insert_with(|| Rc::new(Host::new()))
            .clone()
    })
}

// ---------------------------------------------------------------------------------------------
// Tokens

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum K {
    Ident,
    Num,
    Str,
    Date,
    Op,
    Comment,
    /// A line of conditional compilation (`#If …`).
    Directive,
    Newline,
}

#[derive(Clone, Copy, Debug)]
struct Tok {
    k: K,
    s: usize,
    e: usize,
}

fn is_ident_start(c: char) -> bool {
    c.is_alphabetic()
}

fn is_ident_char(c: char) -> bool {
    c.is_alphanumeric() || c == '_'
}

/// The tokens of a module (its text with LF line ends). A ` _` that continues a line takes the
/// line end with it; `Rem` and `'` start comments.
fn tokenize(text: &str) -> Vec<Tok> {
    let b: Vec<(usize, char)> = text.char_indices().collect();
    let at = |i: usize| b.get(i).map(|x| x.1).unwrap_or('\0');
    let off = |i: usize| b.get(i).map(|x| x.0).unwrap_or(text.len());
    let mut out: Vec<Tok> = Vec::new();
    let mut i = 0;
    // At the start of a statement (a `#` there is a directive, `Rem` a comment).
    let mut line_start = true;
    while i < b.len() {
        let c = at(i);
        if c == ' ' || c == '\t' || c == '\r' {
            i += 1;
            continue;
        }
        let s = off(i);
        if c == '\n' {
            out.push(Tok {
                k: K::Newline,
                s,
                e: s + 1,
            });
            i += 1;
            line_start = true;
            continue;
        }
        // ` _` at the end of the line: the statement goes on on the next line.
        if c == '_' && !is_ident_char(at(i + 1)) {
            let mut j = i + 1;
            while at(j) == ' ' || at(j) == '\t' || at(j) == '\r' {
                j += 1;
            }
            if at(j) == '\n' || j >= b.len() {
                i = j + 1;
                continue;
            }
        }
        let start = line_start;
        line_start = false;
        if c == '\'' {
            let mut j = i;
            while j < b.len() && at(j) != '\n' {
                j += 1;
            }
            out.push(Tok {
                k: K::Comment,
                s,
                e: off(j),
            });
            i = j;
            continue;
        }
        if c == '"' {
            let mut j = i + 1;
            loop {
                if j >= b.len() || at(j) == '\n' {
                    break;
                }
                if at(j) == '"' {
                    if at(j + 1) == '"' {
                        j += 2;
                        continue;
                    }
                    j += 1;
                    break;
                }
                j += 1;
            }
            out.push(Tok {
                k: K::Str,
                s,
                e: off(j),
            });
            i = j;
            continue;
        }
        if c == '#' && start {
            let mut j = i;
            while j < b.len() && at(j) != '\n' {
                j += 1;
            }
            out.push(Tok {
                k: K::Directive,
                s,
                e: off(j),
            });
            i = j;
            continue;
        }
        if c == '#' {
            // A date literal `#1/2/2026#`, else the `#` of a file number.
            let mut j = i + 1;
            while j < b.len() && at(j) != '#' && at(j) != '\n' && j - i < 40 {
                j += 1;
            }
            let inner: String = b[i + 1..j.min(b.len())].iter().map(|x| x.1).collect();
            if at(j) == '#' && inner.chars().any(|c| c.is_ascii_digit()) && !inner.contains(',') {
                out.push(Tok {
                    k: K::Date,
                    s,
                    e: off(j + 1),
                });
                i = j + 1;
                continue;
            }
            out.push(Tok {
                k: K::Op,
                s,
                e: off(i + 1),
            });
            i += 1;
            continue;
        }
        if c.is_ascii_digit()
            || (c == '.'
                && at(i + 1).is_ascii_digit()
                && !matches!(out.last(), Some(t) if t.k == K::Ident || (t.k == K::Op && &text[t.s..t.e] == ")")))
        {
            let mut j = i;
            while at(j).is_ascii_digit() || at(j) == '.' {
                j += 1;
            }
            if matches!(at(j), 'e' | 'E')
                && (at(j + 1).is_ascii_digit()
                    || (matches!(at(j + 1), '+' | '-') && at(j + 2).is_ascii_digit()))
            {
                j += 2;
                while at(j).is_ascii_digit() {
                    j += 1;
                }
            }
            if matches!(at(j), '#' | '!' | '@' | '%' | '&' | '^') && !is_ident_char(at(j + 1)) {
                j += 1;
            }
            out.push(Tok {
                k: K::Num,
                s,
                e: off(j),
            });
            i = j;
            continue;
        }
        if c == '&' && matches!(at(i + 1), 'h' | 'H' | 'o' | 'O') && at(i + 2).is_ascii_hexdigit() {
            let mut j = i + 2;
            while at(j).is_ascii_hexdigit() {
                j += 1;
            }
            if matches!(at(j), '&' | '%' | '^') {
                j += 1;
            }
            out.push(Tok {
                k: K::Num,
                s,
                e: off(j),
            });
            i = j;
            continue;
        }
        if c == '[' {
            let mut j = i + 1;
            while j < b.len() && at(j) != ']' && at(j) != '\n' {
                j += 1;
            }
            let e = if at(j) == ']' { j + 1 } else { j };
            out.push(Tok {
                k: K::Ident,
                s,
                e: off(e),
            });
            i = e;
            continue;
        }
        if is_ident_start(c) || (c == '_' && is_ident_char(at(i + 1))) {
            let mut j = i;
            while is_ident_char(at(j)) {
                j += 1;
            }
            // A type character: `Left$`, `n%`.
            if (at(j) == '$'
                || (matches!(at(j), '%' | '&' | '!' | '#' | '@' | '^')
                    && !is_ident_char(at(j + 1))
                    && at(j + 1) != '#'))
                && !(at(j) == '!' && is_ident_start(at(j + 1)))
            {
                j += 1;
            }
            let word = &text[s..off(j)];
            if start && word.eq_ignore_ascii_case("rem") && !is_ident_char(at(j)) {
                let mut k = j;
                while k < b.len() && at(k) != '\n' {
                    k += 1;
                }
                out.push(Tok {
                    k: K::Comment,
                    s,
                    e: off(k),
                });
                i = k;
                continue;
            }
            out.push(Tok {
                k: K::Ident,
                s,
                e: off(j),
            });
            i = j;
            continue;
        }
        let two: String = [c, at(i + 1)].iter().collect();
        if matches!(two.as_str(), ":=" | "<>" | "<=" | ">=") {
            out.push(Tok {
                k: K::Op,
                s,
                e: off(i + 2),
            });
            i += 2;
            continue;
        }
        out.push(Tok {
            k: K::Op,
            s,
            e: off(i + 1),
        });
        // (After `:` a statement starts.)
        if c == ':' {
            line_start = true;
        }
        i += 1;
    }
    out
}

// ---------------------------------------------------------------------------------------------
// Declarations

#[derive(Clone, Debug, PartialEq, Eq)]
enum ProcKind {
    Sub,
    Function,
    Get,
    Let,
    Set,
    Declare,
    Event,
}

#[derive(Clone, Debug)]
struct Param {
    name: String,
    ty: Option<String>,
    optional: bool,
    byval: bool,
    paramarray: bool,
    array: bool,
    default: Option<String>,
    offset: usize,
}

#[derive(Clone, Debug)]
struct Var {
    name: String,
    /// The type as written (`Excel.Range`, `Long`), `None` without `As`.
    ty: Option<String>,
    array: bool,
    is_const: bool,
    public: bool,
    /// `Const X = 1`: its value as written.
    value: Option<String>,
    offset: usize,
    /// The statement as written (for a hover).
    decl: String,
}

#[derive(Clone, Debug)]
struct Proc {
    name: String,
    kind: ProcKind,
    public: bool,
    params: Vec<Param>,
    ret: Option<String>,
    ret_array: bool,
    /// Byte offsets: of the name, the start of the header, the end of the `End …` line.
    offset: usize,
    start: usize,
    end: usize,
    doc: Option<String>,
    locals: Vec<Var>,
    /// `Set x = …` / `x = …`: (variable, lower-cased; offset; the tokens of what is assigned).
    assigns: Vec<(String, usize, std::ops::Range<usize>)>,
    /// `For Each x In …`: (variable, lower-cased; offset; the collection's tokens).
    each: Vec<(String, usize, std::ops::Range<usize>)>,
    /// `With …` blocks: (from, to, the tokens of the object).
    withs: Vec<(usize, usize, std::ops::Range<usize>)>,
    labels: Vec<(String, usize)>,
}

#[derive(Clone, Debug)]
struct UserType {
    name: String,
    public: bool,
    fields: Vec<Var>,
    offset: usize,
}

#[derive(Clone, Debug)]
struct UserEnum {
    name: String,
    public: bool,
    members: Vec<(String, Option<String>, usize)>,
    offset: usize,
}

struct Module {
    name: String,
    kind: ModuleKind,
    text: String,
    toks: Vec<Tok>,
    /// The statements: ranges of `toks` (comments and line ends left out).
    stmts: Vec<std::ops::Range<usize>>,
    procs: Vec<Proc>,
    vars: Vec<Var>,
    types: Vec<UserType>,
    enums: Vec<UserEnum>,
    controls: Vec<(String, String)>,
    /// Starts of the lines.
    lines: Vec<usize>,
}

impl Module {
    fn tx(&self, t: &Tok) -> &str {
        &self.text[t.s..t.e]
    }

    fn word(&self, i: usize) -> Option<String> {
        self.toks
            .get(i)
            .filter(|t| t.k == K::Ident)
            .map(|t| self.tx(t).to_lowercase())
    }

    fn op(&self, i: usize, op: &str) -> bool {
        self.toks
            .get(i)
            .is_some_and(|t| t.k == K::Op && self.tx(t) == op)
    }

    fn is_kw(&self, i: usize, kw: &str) -> bool {
        self.toks
            .get(i)
            .is_some_and(|t| t.k == K::Ident && self.tx(t).eq_ignore_ascii_case(kw))
    }

    fn proc_at(&self, offset: usize) -> Option<&Proc> {
        self.procs
            .iter()
            .find(|p| p.start <= offset && offset <= p.end)
    }

    /// The text of the tokens `r`, with single spaces between words.
    fn joined(&self, r: std::ops::Range<usize>) -> String {
        match (
            self.toks.get(r.start),
            r.end.checked_sub(1).and_then(|e| self.toks.get(e)),
        ) {
            (Some(a), Some(b)) if r.start < r.end => {
                let mut s = String::new();
                let mut last_space = false;
                for c in self.text[a.s..b.e].chars() {
                    let space = c.is_whitespace();
                    if space {
                        if !last_space {
                            s.push(' ');
                        }
                    } else {
                        s.push(c);
                    }
                    last_space = space;
                }
                s.replace(" _ ", " ")
            }
            _ => String::new(),
        }
    }
}

/// Removes a type character (`Left$` → `Left`) and brackets (`[My Name]`).
fn bare(name: &str) -> &str {
    let n = name.trim_end_matches(['$', '%', '&', '!', '#', '@', '^']);
    n.strip_prefix('[')
        .and_then(|x| x.strip_suffix(']'))
        .unwrap_or(n)
}

/// The type a type character gives (`n%` is an `Integer`).
fn suffix_type(name: &str) -> Option<&'static str> {
    Some(match name.chars().last()? {
        '$' => "String",
        '%' => "Integer",
        '&' => "Long",
        '!' => "Single",
        '#' => "Double",
        '@' => "Currency",
        '^' => "LongLong",
        _ => return None,
    })
}

fn parse_module(m: &ModuleInput) -> Module {
    let text = m.code.replace("\r\n", "\n").replace('\r', "\n");
    let toks = tokenize(&text);
    let mut lines = vec![0];
    lines.extend(text.match_indices('\n').map(|(i, _)| i + 1));
    let mut module = Module {
        name: m.name.clone(),
        kind: m.kind,
        text,
        toks,
        stmts: Vec::new(),
        procs: Vec::new(),
        vars: Vec::new(),
        types: Vec::new(),
        enums: Vec::new(),
        controls: m.controls.clone(),
        lines,
    };
    // The statements.
    let mut start = 0;
    for (i, t) in module.toks.iter().enumerate() {
        let end = t.k == K::Newline
            || t.k == K::Comment
            || t.k == K::Directive
            || (t.k == K::Op && module.text[t.s..t.e] == *":");
        if end {
            if start < i {
                module.stmts.push(start..i);
            }
            start = i + 1;
        }
    }
    if start < module.toks.len() {
        module.stmts.push(start..module.toks.len());
    }
    declarations(&mut module);
    module
}

/// The comment lines right above the line at `offset`: the documentation of what is declared there.
fn doc_above(m: &Module, offset: usize) -> Option<String> {
    let line = m.lines.partition_point(|&s| s <= offset).saturating_sub(1);
    let mut out: Vec<String> = Vec::new();
    let mut l = line;
    while l > 0 {
        l -= 1;
        let from = m.lines[l];
        let to = m.lines.get(l + 1).map_or(m.text.len(), |e| e - 1);
        let text = m.text[from..to].trim();
        let Some(c) = text.strip_prefix('\'') else {
            break;
        };
        let c = c.trim_start_matches('\'').trim();
        // Rubberduck's `'@Description("…")`.
        if let Some(d) = c
            .strip_prefix("@Description(\"")
            .or_else(|| c.strip_prefix("@Description \""))
            .and_then(|d| d.split('"').next())
        {
            out.push(d.to_string());
            continue;
        }
        if c.starts_with('@') {
            continue;
        }
        out.push(c.to_string());
    }
    out.reverse();
    let doc = out.join("\n").trim().to_string();
    (!doc.is_empty()).then_some(doc)
}

/// Reads `[Optional] [ByVal|ByRef] [ParamArray] name[()] [As Type] [= default]`, comma-separated.
fn params(m: &Module, from: usize, to: usize) -> Vec<Param> {
    let mut out = Vec::new();
    for r in split_commas(m, from, to) {
        let mut i = r.start;
        let mut p = Param {
            name: String::new(),
            ty: None,
            optional: false,
            byval: false,
            paramarray: false,
            array: false,
            default: None,
            offset: 0,
        };
        while i < r.end {
            match m.word(i).as_deref() {
                Some("optional") => p.optional = true,
                Some("byval") => p.byval = true,
                Some("byref") => {}
                Some("paramarray") => p.paramarray = true,
                _ => break,
            }
            i += 1;
        }
        let Some(t) = m.toks.get(i).filter(|t| t.k == K::Ident && i < r.end) else {
            continue;
        };
        p.name = bare(m.tx(t)).to_string();
        p.offset = t.s;
        p.ty = suffix_type(m.tx(t)).map(str::to_string);
        i += 1;
        if m.op(i, "(") && m.op(i + 1, ")") {
            p.array = true;
            i += 2;
        }
        if m.is_kw(i, "as") {
            let (ty, next) = type_name(m, i + 1, r.end);
            p.ty = ty;
            i = next;
        }
        if m.op(i, "=") {
            p.default = Some(m.joined(i + 1..r.end));
        }
        out.push(p);
    }
    out
}

/// A type name at `i` (`Long`, `Excel.Range`, `New Collection`): the name, and the index after it.
fn type_name(m: &Module, mut i: usize, end: usize) -> (Option<String>, usize) {
    if m.is_kw(i, "new") {
        i += 1;
    }
    let mut name = String::new();
    while i < end {
        let Some(t) = m.toks.get(i).filter(|t| t.k == K::Ident) else {
            break;
        };
        name.push_str(bare(m.tx(t)));
        i += 1;
        if m.op(i, ".") && i + 1 < end {
            name.push('.');
            i += 1;
        } else {
            break;
        }
    }
    // `String * 10`
    if m.op(i, "*") {
        i += 2;
    }
    ((!name.is_empty()).then_some(name), i)
}

/// The ranges between the commas of `from..to` that are not in parentheses.
fn split_commas(m: &Module, from: usize, to: usize) -> Vec<std::ops::Range<usize>> {
    let mut out = Vec::new();
    let mut depth = 0i32;
    let mut start = from;
    for i in from..to {
        if m.op(i, "(") {
            depth += 1;
        } else if m.op(i, ")") {
            depth -= 1;
        } else if depth == 0 && m.op(i, ",") {
            out.push(start..i);
            start = i + 1;
        }
    }
    if start < to {
        out.push(start..to);
    }
    out
}

/// The index of the `)` that closes the `(` at `open` (or `to`).
fn closing(m: &Module, open: usize, to: usize) -> usize {
    let mut depth = 0;
    for i in open..to {
        if m.op(i, "(") {
            depth += 1;
        } else if m.op(i, ")") {
            depth -= 1;
            if depth == 0 {
                return i;
            }
        }
    }
    to
}

/// `name[(…)] [As [New] Type] [= value]`, comma-separated: variables or constants.
fn var_list(
    m: &Module,
    from: usize,
    to: usize,
    is_const: bool,
    public: bool,
    decl: &str,
) -> Vec<Var> {
    let mut out = Vec::new();
    for r in split_commas(m, from, to) {
        let mut i = r.start;
        let events = m.is_kw(i, "withevents");
        if events {
            i += 1;
        }
        let Some(t) = m.toks.get(i).filter(|t| t.k == K::Ident && i < r.end) else {
            continue;
        };
        let mut v = Var {
            name: bare(m.tx(t)).to_string(),
            ty: suffix_type(m.tx(t)).map(str::to_string),
            array: false,
            is_const,
            public,
            value: None,
            offset: t.s,
            decl: decl.to_string(),
        };
        i += 1;
        if m.op(i, "(") {
            v.array = true;
            i = closing(m, i, r.end) + 1;
        }
        if m.is_kw(i, "as") {
            let (ty, next) = type_name(m, i + 1, r.end);
            v.ty = ty;
            i = next;
        }
        if m.op(i, "=") {
            v.value = Some(m.joined(i + 1..r.end));
        }
        out.push(v);
    }
    out
}

fn declarations(m: &mut Module) {
    let stmts = m.stmts.clone();
    let mut procs: Vec<Proc> = Vec::new();
    let mut vars: Vec<Var> = Vec::new();
    let mut types: Vec<UserType> = Vec::new();
    let mut enums: Vec<UserEnum> = Vec::new();
    // The procedure open, the `Type` / `Enum` open, the `With`s open.
    let mut cur: Option<Proc> = None;
    let mut in_type: Option<UserType> = None;
    let mut in_enum: Option<UserEnum> = None;
    let mut withs: Vec<(usize, std::ops::Range<usize>)> = Vec::new();
    for r in stmts {
        let (a, z) = (r.start, r.end);
        let first = m.word(a).unwrap_or_default();
        let decl = m.joined(a..z);
        let stmt_start = m.toks[a].s;
        let stmt_end = m.toks[z - 1].e;
        if let Some(t) = in_type.as_mut() {
            if first == "end" && m.is_kw(a + 1, "type") {
                types.push(in_type.take().unwrap());
            } else {
                t.fields.extend(var_list(m, a, z, false, true, &decl));
            }
            continue;
        }
        if let Some(e) = in_enum.as_mut() {
            if first == "end" && m.is_kw(a + 1, "enum") {
                enums.push(in_enum.take().unwrap());
            } else if let Some(t) = m.toks.get(a).filter(|t| t.k == K::Ident) {
                let value = m.op(a + 1, "=").then(|| m.joined(a + 2..z));
                e.members.push((bare(m.tx(t)).to_string(), value, t.s));
            }
            continue;
        }
        // Modifiers.
        let mut i = a;
        let mut public = true;
        let mut scoped = false;
        while let Some(w) = m.word(i) {
            match w.as_str() {
                "public" | "global" => scoped = true,
                "private" => {
                    public = false;
                    scoped = true;
                }
                "friend" => scoped = true,
                "static" => {}
                _ => break,
            }
            i += 1;
        }
        let w = m.word(i).unwrap_or_default();
        let header = match w.as_str() {
            "sub" => Some((ProcKind::Sub, i + 1)),
            "function" => Some((ProcKind::Function, i + 1)),
            "property" => match m.word(i + 1).as_deref() {
                Some("get") => Some((ProcKind::Get, i + 2)),
                Some("let") => Some((ProcKind::Let, i + 2)),
                Some("set") => Some((ProcKind::Set, i + 2)),
                _ => None,
            },
            "declare" => {
                let mut j = i + 1;
                if m.is_kw(j, "ptrsafe") {
                    j += 1;
                }
                (m.is_kw(j, "function") || m.is_kw(j, "sub")).then_some((ProcKind::Declare, j + 1))
            }
            "event" if cur.is_none() => Some((ProcKind::Event, i + 1)),
            _ => None,
        };
        if let Some((pk, at)) = header.filter(|_| cur.is_none()) {
            let Some(t) = m.toks.get(at).filter(|t| t.k == K::Ident && at < z) else {
                continue;
            };
            let name = bare(m.tx(t)).to_string();
            let mut j = at + 1;
            // `Lib "x" Alias "y"`
            while j < z && !m.op(j, "(") {
                j += 1;
            }
            let (ps, after) = if m.op(j, "(") {
                let close = closing(m, j, z);
                (params(m, j + 1, close.min(z)), close + 1)
            } else {
                (Vec::new(), j)
            };
            let (mut ret, mut ret_array) = (suffix_type(m.tx(t)).map(str::to_string), false);
            if m.is_kw(after, "as") {
                let (ty, next) = type_name(m, after + 1, z);
                ret = ty;
                ret_array = m.op(next, "(");
            }
            let p = Proc {
                name,
                kind: pk.clone(),
                public: public || !scoped,
                params: ps,
                ret,
                ret_array,
                offset: t.s,
                start: stmt_start,
                end: stmt_end,
                doc: doc_above(m, stmt_start),
                locals: Vec::new(),
                assigns: Vec::new(),
                each: Vec::new(),
                withs: Vec::new(),
                labels: Vec::new(),
            };
            if matches!(pk, ProcKind::Declare | ProcKind::Event) {
                procs.push(p);
            } else {
                cur = Some(p);
                withs.clear();
            }
            continue;
        }
        if first == "end" {
            let what = m.word(a + 1).unwrap_or_default();
            if matches!(what.as_str(), "sub" | "function" | "property") {
                if let Some(mut p) = cur.take() {
                    p.end = stmt_end;
                    for (from, expr) in withs.drain(..) {
                        p.withs.push((from, stmt_start, expr));
                    }
                    procs.push(p);
                }
                continue;
            }
            if what == "with" {
                if let (Some(p), Some((from, expr))) = (cur.as_mut(), withs.pop()) {
                    p.withs.push((from, stmt_start, expr));
                }
                continue;
            }
        }
        if cur.is_none() {
            match w.as_str() {
                "type" if m.toks.get(i + 1).is_some_and(|t| t.k == K::Ident) => {
                    let t = m.toks[i + 1];
                    in_type = Some(UserType {
                        name: bare(m.tx(&t)).to_string(),
                        public,
                        fields: Vec::new(),
                        offset: t.s,
                    });
                    continue;
                }
                "enum" if m.toks.get(i + 1).is_some_and(|t| t.k == K::Ident) => {
                    let t = m.toks[i + 1];
                    in_enum = Some(UserEnum {
                        name: bare(m.tx(&t)).to_string(),
                        public,
                        members: Vec::new(),
                        offset: t.s,
                    });
                    continue;
                }
                _ => {}
            }
            // Module-level variables and constants.
            let is_const = w == "const";
            if is_const
                || w == "dim"
                || (scoped
                    && !matches!(
                        w.as_str(),
                        "sub" | "function" | "property" | "type" | "enum" | "declare" | "event"
                    ))
            {
                let from = if is_const || w == "dim" { i + 1 } else { i };
                // (`Private` alone is `Dim`: `Public x As Long`.)
                let is_pub = scoped && public;
                vars.extend(var_list(m, from, z, is_const, is_pub, &decl));
            }
            continue;
        }
        let p = cur.as_mut().unwrap();
        // A label (`Retry:`, a line number).
        if z == a + 1
            && m.toks
                .get(z)
                .is_some_and(|t| t.k == K::Op && m.tx(t) == ":")
        {
            if let Some(t) = m.toks.get(a) {
                p.labels.push((bare(m.tx(t)).to_string(), t.s));
            }
            continue;
        }
        match first.as_str() {
            "dim" | "static" | "const" => {
                p.locals
                    .extend(var_list(m, a + 1, z, first == "const", false, &decl));
            }
            "redim" => {
                let from = if m.is_kw(a + 1, "preserve") {
                    a + 2
                } else {
                    a + 1
                };
                for v in var_list(m, from, z, false, false, &decl) {
                    if !p
                        .locals
                        .iter()
                        .any(|x| x.name.eq_ignore_ascii_case(&v.name))
                        && !p
                            .params
                            .iter()
                            .any(|x| x.name.eq_ignore_ascii_case(&v.name))
                    {
                        p.locals.push(Var { array: true, ..v });
                    }
                }
            }
            "for" => {
                if m.is_kw(a + 1, "each") {
                    if let Some(t) = m.toks.get(a + 2).filter(|t| t.k == K::Ident) {
                        let mut j = a + 3;
                        while j < z && !m.is_kw(j, "in") {
                            j += 1;
                        }
                        p.each.push((bare(m.tx(t)).to_lowercase(), t.s, j + 1..z));
                    }
                }
            }
            "with" => withs.push((stmt_end, a + 1..z)),
            "set" => {
                if let Some(t) = m.toks.get(a + 1).filter(|t| t.k == K::Ident) {
                    if m.op(a + 2, "=") {
                        p.assigns
                            .push((bare(m.tx(t)).to_lowercase(), stmt_end, a + 3..z));
                    }
                }
            }
            _ => {
                if let Some(t) = m.toks.get(a).filter(|t| t.k == K::Ident) {
                    if m.op(a + 1, "=") {
                        p.assigns
                            .push((bare(m.tx(t)).to_lowercase(), stmt_end, a + 2..z));
                    } else if first == "let" && m.op(a + 2, "=") {
                        if let Some(t) = m.toks.get(a + 1) {
                            p.assigns
                                .push((bare(m.tx(t)).to_lowercase(), stmt_end, a + 3..z));
                        }
                    }
                }
            }
        }
    }
    // A procedure not ended yet (being typed) goes to the end of the module.
    if let Some(mut p) = cur.take() {
        p.end = m.text.len();
        for (from, expr) in withs.drain(..) {
            p.withs.push((from, m.text.len(), expr));
        }
        procs.push(p);
    }
    if let Some(t) = in_type.take() {
        types.push(t);
    }
    if let Some(e) = in_enum.take() {
        enums.push(e);
    }
    m.procs = procs;
    m.vars = vars;
    m.types = types;
    m.enums = enums;
}

// ---------------------------------------------------------------------------------------------
// Types

/// What an expression is, as far as the editor can tell.
#[derive(Clone, Debug, PartialEq)]
enum Ty {
    Unknown,
    /// `Long`, `String`, `Variant`, `Object` …
    Prim(String),
    Host(ClassId, Vec<Type>),
    Union(Vec<(ClassId, Vec<Type>)>),
    /// A value of an enum of the host.
    HostEnum(EnumId),
    /// The enum itself (`XlDirection.`).
    HostEnumNs(EnumId),
    /// A namespace of the host (`Excel.`, `VBA.`).
    Ns(&'static str),
    /// An object of a class module, a form, a sheet's module (by its module's index).
    User(usize),
    /// A standard module (`Module1.`).
    Module(usize),
    /// A value of a `Type` (module, its index).
    UserType(usize, usize),
    UserEnum(usize, usize),
    UserEnumNs(usize, usize),
    Array(Box<Ty>),
}

/// A name resolved: what it is, whether parentheses after it are its arguments, and where it is
/// declared (for the project's names).
#[derive(Clone, Debug)]
struct Res {
    ty: Ty,
    takes_args: bool,
    what: What,
}

/// What a name is, for hovers, signatures and the definition.
#[derive(Clone, Debug)]
enum What {
    None,
    HostFn(FnId),
    HostVar(VarId),
    HostField(ClassId, usize),
    HostEnumMember(EnumId, usize),
    HostClass(ClassId),
    HostEnum(EnumId),
    Namespace(&'static str),
    /// A procedure (module, index).
    Proc(usize, usize),
    /// A variable or constant: (module, procedure or none, declaration).
    Var(usize, Option<usize>, Box<Var>),
    Param(usize, usize, usize),
    Module(usize),
    UserType(usize, usize),
    UserField(usize, usize, usize),
    UserEnum(usize, usize),
    UserEnumMember(usize, usize, usize),
    Control(usize, usize),
    Label(usize, usize),
}

fn res(ty: Ty, what: What) -> Res {
    Res {
        ty,
        takes_args: false,
        what,
    }
}

/// The analysis of a VBA project.
pub struct Analysis {
    host: Rc<Host>,
    modules: Vec<Module>,
    /// The code name of the workbook (`ThisWorkbook`).
    workbook: String,
}

/// Where in the project an expression is read: the module, and the offset (for the variables of
/// the procedure there and the `With` it is in).
#[derive(Clone, Copy)]
struct Ctx {
    module: usize,
    offset: usize,
}

const PRIMS: &[&str] = &[
    "Boolean", "Byte", "Currency", "Date", "Decimal", "Double", "Integer", "Long", "LongLong",
    "LongPtr", "Object", "Single", "String", "Variant",
];

impl Analysis {
    /// The analysis of the project `modules`; `workbook`: the code name of the workbook.
    pub fn new(modules: &[ModuleInput], workbook: &str) -> Analysis {
        Analysis {
            host: host(),
            modules: modules.iter().map(parse_module).collect(),
            workbook: workbook.to_string(),
        }
    }

    fn prog(&self) -> &Program {
        &self.host.prog
    }

    /// The module named `name` (its index).
    pub fn module_index(&self, name: &str) -> Option<usize> {
        self.modules
            .iter()
            .position(|m| m.name.eq_ignore_ascii_case(name))
    }

    /// The name of the module `module`.
    pub fn name_of_module(&self, module: usize) -> &str {
        &self.modules[module].name
    }

    /// The byte offset of `line` and `col` (0-based; the column in UTF-16 code units).
    pub fn offset(&self, module: usize, line: usize, col: usize) -> usize {
        let m = &self.modules[module];
        let Some(&start) = m.lines.get(line) else {
            return m.text.len();
        };
        let end = m.lines.get(line + 1).map_or(m.text.len(), |e| e - 1);
        let mut units = 0;
        for (i, c) in m.text[start..end].char_indices() {
            if units >= col {
                return start + i;
            }
            units += c.len_utf16();
        }
        end
    }

    /// The line and column (0-based, UTF-16) of a byte offset.
    pub fn position(&self, module: usize, offset: usize) -> (usize, usize) {
        let m = &self.modules[module];
        let line = m.lines.partition_point(|&s| s <= offset).saturating_sub(1);
        let col = m.text[m.lines[line]..offset.min(m.text.len())]
            .encode_utf16()
            .count();
        (line, col)
    }

    // ----------------------------------------------------------------------- types

    /// A type of the host as the editor has it (`subst`: the type arguments of the class it is of).
    fn of_type(&self, t: &Type, subst: &[(String, Type)]) -> Ty {
        match t {
            Type::Class(c, args) => {
                let args = args.iter().map(|a| substitute(a, subst)).collect();
                Ty::Host(*c, args)
            }
            Type::Union(list) => {
                let classes: Vec<(ClassId, Vec<Type>)> = list
                    .iter()
                    .filter_map(|t| match substitute(t, subst) {
                        Type::Class(c, a) => Some((c, a)),
                        _ => None,
                    })
                    .collect();
                match classes.len() {
                    0 => Ty::Prim("Variant".into()),
                    1 => Ty::Host(classes[0].0, classes[0].1.clone()),
                    _ => Ty::Union(classes),
                }
            }
            Type::Param(name) => match subst.iter().find(|(n, _)| n == name) {
                Some((_, t)) => self.of_type(&t.clone(), &[]),
                None => Ty::Unknown,
            },
            Type::Enum(e) => Ty::HostEnum(*e),
            Type::Array(t) => Ty::Array(Box::new(self.of_type(t, subst))),
            Type::Void => Ty::Unknown,
            t => Ty::Prim(crate::query::vba_type(t).unwrap_or("Variant").to_string()),
        }
    }

    /// A type name as VBA code writes it (`Range`, `Excel.Range`, `Class1`, `Long`).
    fn named_type(&self, name: &str, from: usize) -> Ty {
        let lower = name.to_lowercase();
        if let Some(p) = PRIMS.iter().find(|p| p.eq_ignore_ascii_case(name)) {
            return Ty::Prim(p.to_string());
        }
        if let Some((ns, n)) = lower.split_once('.') {
            if let Some(ns) = NAMESPACES.iter().find(|x| x.eq_ignore_ascii_case(ns)) {
                return match self.prog().namespaces.get(*ns).and_then(|m| {
                    m.iter()
                        .find(|(k, _)| k.eq_ignore_ascii_case(n))
                        .map(|x| x.1)
                }) {
                    Some(Sym::Class(c)) => Ty::Host(*c, Vec::new()),
                    Some(Sym::Enum(e)) => Ty::HostEnum(*e),
                    _ => Ty::Unknown,
                };
            }
            // `Module1.MyType`
            if let Some(mi) = self.module_index(ns) {
                return self.user_type_named(mi, n).unwrap_or(Ty::Unknown);
            }
            return Ty::Unknown;
        }
        // The project's own types first (as VBA finds them): this module's, then the others'.
        if let Some(t) = self.user_type_named(from, &lower) {
            return t;
        }
        for (mi, m) in self.modules.iter().enumerate() {
            if mi != from {
                if let Some(t) = self.user_type_named(mi, &lower) {
                    return t;
                }
            }
            if m.name.eq_ignore_ascii_case(name)
                && matches!(
                    m.kind,
                    ModuleKind::Class | ModuleKind::Form | ModuleKind::Document
                )
            {
                return Ty::User(mi);
            }
        }
        if let Some(c) = self.host.classes.get(&lower) {
            return Ty::Host(*c, Vec::new());
        }
        if let Some(e) = self.host.enums.get(&lower) {
            return Ty::HostEnum(*e);
        }
        Ty::Unknown
    }

    fn user_type_named(&self, mi: usize, lower: &str) -> Option<Ty> {
        let m = &self.modules[mi];
        if let Some(i) = m.types.iter().position(|t| t.name.to_lowercase() == lower) {
            return Some(Ty::UserType(mi, i));
        }
        m.enums
            .iter()
            .position(|e| e.name.to_lowercase() == lower)
            .map(|i| Ty::UserEnum(mi, i))
    }

    fn var_type(&self, v: &Var, mi: usize) -> Ty {
        let t = match &v.ty {
            Some(t) => self.named_type(t, mi),
            None => Ty::Prim("Variant".into()),
        };
        if v.array {
            Ty::Array(Box::new(t))
        } else {
            t
        }
    }

    fn proc_type(&self, p: &Proc, mi: usize) -> Ty {
        let t = match (&p.ret, &p.kind) {
            (Some(t), _) => self.named_type(t, mi),
            (None, ProcKind::Function | ProcKind::Get) => Ty::Prim("Variant".into()),
            _ => Ty::Unknown,
        };
        if p.ret_array {
            Ty::Array(Box::new(t))
        } else {
            t
        }
    }

    /// Whether a type tells nothing of the members (`Variant`, `Object`): what is assigned says more.
    fn vague(t: &Ty) -> bool {
        matches!(t, Ty::Unknown) || matches!(t, Ty::Prim(p) if p == "Variant" || p == "Object")
    }

    // ----------------------------------------------------------------------- names

    /// The name `name` (lower-cased, without type character) where `ctx` is.
    fn resolve(&self, name: &str, ctx: Ctx, depth: u8) -> Option<Res> {
        let m = &self.modules[ctx.module];
        if name == "me" {
            return match m.kind {
                ModuleKind::Standard => None,
                _ => Some(res(Ty::User(ctx.module), What::Module(ctx.module))),
            };
        }
        // The procedure's own names.
        if let Some((pi, p)) = m.procs.iter().enumerate().find(|(_, p)| {
            p.start <= ctx.offset
                && ctx.offset <= p.end
                && !matches!(p.kind, ProcKind::Declare | ProcKind::Event)
        }) {
            if let Some((i, param)) = p
                .params
                .iter()
                .enumerate()
                .find(|(_, x)| x.name.to_lowercase() == name)
            {
                let mut t = param.ty.as_deref().map_or(Ty::Prim("Variant".into()), |t| {
                    self.named_type(t, ctx.module)
                });
                if param.array || param.paramarray {
                    t = Ty::Array(Box::new(t));
                }
                if Self::vague(&t) {
                    t = self.assigned(ctx, p, name, depth).unwrap_or(t);
                }
                return Some(res(t, What::Param(ctx.module, pi, i)));
            }
            if let Some(v) = p.locals.iter().find(|v| v.name.to_lowercase() == name) {
                let mut t = self.var_type(v, ctx.module);
                if Self::vague(&t) {
                    t = self.assigned(ctx, p, name, depth).unwrap_or(t);
                }
                return Some(res(t, What::Var(ctx.module, Some(pi), Box::new(v.clone()))));
            }
            if p.name.to_lowercase() == name && matches!(p.kind, ProcKind::Function | ProcKind::Get)
            {
                return Some(Res {
                    ty: self.proc_type(p, ctx.module),
                    takes_args: !p.params.is_empty(),
                    what: What::Proc(ctx.module, pi),
                });
            }
            // A variable VBA makes up (`For Each c In …` without `Dim c`, a module without `Option Explicit`).
            if (p.each.iter().any(|(n, _, _)| n == name)
                || p.assigns.iter().any(|(n, _, _)| n == name))
                && self.module_name(ctx.module, name).is_none()
                && !self.host.globals.contains_key(name)
            {
                let t = self
                    .assigned(ctx, p, name, depth)
                    .unwrap_or(Ty::Prim("Variant".into()));
                return Some(res(t, What::None));
            }
            if let Some((li, _)) = p
                .labels
                .iter()
                .enumerate()
                .find(|(_, l)| l.0.to_lowercase() == name)
            {
                return Some(res(Ty::Unknown, What::Label(pi, li)));
            }
        }
        if let Some(r) = self.module_name(ctx.module, name) {
            return Some(r);
        }
        // The public names of the other modules.
        for (mi, other) in self.modules.iter().enumerate() {
            if mi == ctx.module || other.kind != ModuleKind::Standard {
                continue;
            }
            if let Some(r) = self.module_name(mi, name).filter(|r| self.public(r)) {
                return Some(r);
            }
        }
        // A module's name.
        if let Some(mi) = self
            .modules
            .iter()
            .position(|x| x.name.to_lowercase() == name)
        {
            let other = &self.modules[mi];
            return Some(match other.kind {
                ModuleKind::Standard => res(Ty::Module(mi), What::Module(mi)),
                // (A class is a type, not an object: `Class1.` has nothing.)
                ModuleKind::Class => res(Ty::Unknown, What::Module(mi)),
                _ => res(Ty::User(mi), What::Module(mi)),
            });
        }
        if name == self.workbook.to_lowercase() {
            if let Some(c) = self.host.classes.get("workbook") {
                return Some(res(Ty::Host(*c, Vec::new()), What::None));
            }
        }
        self.host_name(name)
    }

    /// What `name` is of the host (a function, an object, a constant, a namespace, a class).
    fn host_name(&self, name: &str) -> Option<Res> {
        let prog = self.prog();
        match self.host.globals.get(name) {
            Some(Global::Fn(f)) => {
                let d = &prog.fns[*f];
                return Some(Res {
                    ty: self.of_type(&d.ret_ty(), &[]),
                    takes_args: true,
                    what: What::HostFn(*f),
                });
            }
            Some(Global::Var(v)) => {
                return Some(res(self.of_type(&prog.vars[*v].ty, &[]), What::HostVar(*v)))
            }
            Some(Global::EnumMember(e, i)) => {
                return Some(res(Ty::HostEnum(*e), What::HostEnumMember(*e, *i)))
            }
            Some(Global::Namespace(ns)) => return Some(res(Ty::Ns(ns), What::Namespace(ns))),
            None => {}
        }
        if let Some(e) = self.host.enums.get(name) {
            return Some(res(Ty::HostEnumNs(*e), What::HostEnum(*e)));
        }
        if let Some(c) = self.host.classes.get(name) {
            return Some(res(Ty::Unknown, What::HostClass(*c)));
        }
        None
    }

    /// Whether a name of a module can be used from the others.
    fn public(&self, r: &Res) -> bool {
        match &r.what {
            What::Proc(mi, pi) => self.modules[*mi].procs[*pi].public,
            What::Var(_, None, v) => v.public,
            What::UserType(mi, i) => self.modules[*mi].types[*i].public,
            What::UserEnum(mi, i) => self.modules[*mi].enums[*i].public,
            What::UserEnumMember(mi, i, _) => self.modules[*mi].enums[*i].public,
            _ => false,
        }
    }

    /// A name of the module `mi` (its procedures, variables, constants, types, enums and their
    /// members; a form's or a sheet's controls).
    fn module_name(&self, mi: usize, name: &str) -> Option<Res> {
        let m = &self.modules[mi];
        if let Some((pi, p)) = m
            .procs
            .iter()
            .enumerate()
            .find(|(_, p)| p.name.to_lowercase() == name && !matches!(p.kind, ProcKind::Event))
        {
            return Some(Res {
                ty: self.proc_type(p, mi),
                takes_args: !p.params.is_empty()
                    || matches!(p.kind, ProcKind::Sub | ProcKind::Declare),
                what: What::Proc(mi, pi),
            });
        }
        if let Some(v) = m.vars.iter().find(|v| v.name.to_lowercase() == name) {
            return Some(res(
                self.var_type(v, mi),
                What::Var(mi, None, Box::new(v.clone())),
            ));
        }
        if let Some(i) = m.types.iter().position(|t| t.name.to_lowercase() == name) {
            return Some(res(Ty::Unknown, What::UserType(mi, i)));
        }
        if let Some(i) = m.enums.iter().position(|e| e.name.to_lowercase() == name) {
            return Some(res(Ty::UserEnumNs(mi, i), What::UserEnum(mi, i)));
        }
        for (ei, e) in m.enums.iter().enumerate() {
            if let Some(k) = e.members.iter().position(|x| x.0.to_lowercase() == name) {
                return Some(res(Ty::UserEnum(mi, ei), What::UserEnumMember(mi, ei, k)));
            }
        }
        if let Some(ci) = m.controls.iter().position(|c| c.0.to_lowercase() == name) {
            return Some(res(
                self.control_type(&m.controls[ci].1),
                What::Control(mi, ci),
            ));
        }
        None
    }

    fn control_type(&self, ty: &str) -> Ty {
        let short = ty.rsplit('.').next().unwrap_or(ty).to_lowercase();
        let ns = self.prog().namespaces.get("MSForms");
        match ns.and_then(|n| n.iter().find(|(k, _)| k.to_lowercase() == short)) {
            Some((_, Sym::Class(c))) => Ty::Host(*c, Vec::new()),
            _ => Ty::Unknown,
        }
    }

    /// What was assigned to the variable `name` of the procedure `p` before `ctx`, or what the
    /// `For Each` over it goes through.
    fn assigned(&self, ctx: Ctx, p: &Proc, name: &str, depth: u8) -> Option<Ty> {
        if depth > 6 {
            return None;
        }
        let m = &self.modules[ctx.module];
        let last = p
            .assigns
            .iter()
            .rfind(|(n, at, _)| n == name && *at <= ctx.offset)
            .or_else(|| p.assigns.iter().find(|(n, _, _)| n == name));
        if let Some((_, at, expr)) = last {
            let t = self.expr_type(
                Ctx {
                    module: ctx.module,
                    offset: *at,
                },
                expr.clone(),
                depth + 1,
            );
            if !Self::vague(&t) {
                return Some(t);
            }
        }
        let each = p
            .each
            .iter()
            .rfind(|(n, at, _)| n == name && *at <= ctx.offset)
            .or_else(|| p.each.iter().find(|(n, _, _)| n == name));
        if let Some((_, at, expr)) = each {
            let coll = self.expr_type(
                Ctx {
                    module: ctx.module,
                    offset: *at,
                },
                expr.clone(),
                depth + 1,
            );
            let t = self.element(&coll);
            if !Self::vague(&t) {
                return Some(t);
            }
        }
        let _ = m;
        None
    }

    /// What `For Each` goes through in a collection of the type `t`: an array's elements, the
    /// type of its default member (`Item`), the cells of a `Range`.
    fn element(&self, t: &Ty) -> Ty {
        match t {
            Ty::Array(e) => (**e).clone(),
            Ty::Host(..) => self.index(t),
            _ => Ty::Unknown,
        }
    }

    // ----------------------------------------------------------------------- expressions

    /// The type of the expression of the tokens `r` (a chain of names and calls; `New C`;
    /// `CreateObject("…")`).
    fn expr_type(&self, ctx: Ctx, r: std::ops::Range<usize>, depth: u8) -> Ty {
        let m = &self.modules[ctx.module];
        if r.start >= r.end {
            return Ty::Unknown;
        }
        if m.is_kw(r.start, "new") {
            let (name, _) = type_name(m, r.start + 1, r.end);
            return name.map_or(Ty::Unknown, |n| self.named_type(&n, ctx.module));
        }
        // `CreateObject("Scripting.Dictionary")`
        if (m.is_kw(r.start, "createobject") || m.is_kw(r.start, "getobject"))
            && m.op(r.start + 1, "(")
        {
            if let Some(t) = m.toks.get(r.start + 2).filter(|t| t.k == K::Str) {
                let id = m.tx(t).trim_matches('"').to_lowercase();
                if let Some((_, ns, name)) = crate::model::PROG_IDS
                    .iter()
                    .find(|(p, ..)| p.to_lowercase() == id)
                {
                    if let Some(Sym::Class(c)) =
                        self.prog().namespaces.get(*ns).and_then(|n| n.get(*name))
                    {
                        return Ty::Host(*c, Vec::new());
                    }
                }
            }
        }
        match self.chain(ctx, r.clone(), depth) {
            Some((res, end)) if end == r.end => res.ty,
            // `"a" & x`: a string.
            _ if (r.start..r.end).any(|i| m.op(i, "&")) => Ty::Prim("String".into()),
            _ => Ty::Unknown,
        }
    }

    /// The chain of names, members and calls at the start of `r` (`ws.Range("A1").Offset(1)`,
    /// `.Cells(1, 2)` in a `With`): what it is, and the index of the token after it.
    fn chain(&self, ctx: Ctx, r: std::ops::Range<usize>, depth: u8) -> Option<(Res, usize)> {
        let m = &self.modules[ctx.module];
        let mut i = r.start;
        let mut cur: Res;
        if m.op(i, ".") || m.op(i, "!") {
            // The object of the `With` the expression is in.
            let w = self.with_at(ctx, depth)?;
            cur = res(w, What::None);
        } else {
            let t = m.toks.get(i).filter(|t| t.k == K::Ident)?;
            cur = self.resolve(&bare(m.tx(t)).to_lowercase(), ctx, depth)?;
            i += 1;
        }
        while i < r.end {
            if m.op(i, "(") {
                let close = closing(m, i, r.end);
                if close >= r.end {
                    return Some((cur, i));
                }
                if cur.takes_args {
                    cur.takes_args = false;
                } else {
                    cur = res(self.index(&cur.ty), What::None);
                }
                i = close + 1;
            } else if (m.op(i, ".") || m.op(i, "!"))
                && m.toks.get(i + 1).is_some_and(|t| t.k == K::Ident)
                && i + 1 < r.end
            {
                let bang = m.op(i, "!");
                let name = bare(m.tx(&m.toks[i + 1])).to_lowercase();
                cur = if bang {
                    res(self.index(&cur.ty), What::None)
                } else {
                    self.member(&cur.ty, &name)?
                };
                i += 2;
            } else {
                break;
            }
        }
        Some((cur, i))
    }

    /// The object of the innermost `With` around `ctx`.
    fn with_at(&self, ctx: Ctx, depth: u8) -> Option<Ty> {
        let m = &self.modules[ctx.module];
        let p = m.proc_at(ctx.offset)?;
        let (from, _, expr) = p
            .withs
            .iter()
            .filter(|(from, to, _)| *from <= ctx.offset && ctx.offset <= *to)
            .max_by_key(|(from, _, _)| *from)?;
        if depth > 8 {
            return None;
        }
        Some(self.expr_type(
            Ctx {
                module: ctx.module,
                offset: *from,
            },
            expr.clone(),
            depth + 1,
        ))
    }

    /// What indexing a value of `t` gives (`x(1)`): an array's element, the default member.
    fn index(&self, t: &Ty) -> Ty {
        let prog = self.prog();
        match t {
            Ty::Array(e) => (**e).clone(),
            Ty::Host(c, args) => {
                let d = &prog.classes[*c];
                let subst = subst_of(prog, *c, args);
                if let Some(f) = d.call_sig {
                    return self.of_type(&prog.fns[f].ret_ty(), &subst);
                }
                match self.member(t, "item") {
                    Some(r) => r.ty,
                    None => Ty::Unknown,
                }
            }
            Ty::Union(list) => list
                .first()
                .map_or(Ty::Unknown, |(c, a)| self.index(&Ty::Host(*c, a.clone()))),
            _ => Ty::Unknown,
        }
    }

    /// The member `name` (lower-cased) of a value of `t`.
    fn member(&self, t: &Ty, name: &str) -> Option<Res> {
        let prog = self.prog();
        match t {
            Ty::Host(c, args) => {
                let subst = subst_of(prog, *c, args);
                let mut stack = vec![*c];
                let mut seen = HashSet::new();
                while let Some(c) = stack.pop() {
                    if !seen.insert(c) {
                        continue;
                    }
                    let d = &prog.classes[c];
                    if let Some(i) = d
                        .fields
                        .iter()
                        .position(|f| f.vba_name().to_lowercase() == name)
                    {
                        return Some(res(
                            self.of_type(&d.fields[i].ty, &subst),
                            What::HostField(c, i),
                        ));
                    }
                    if let Some(&f) = d
                        .methods
                        .iter()
                        .find(|&&f| prog.fns[f].vba_name().to_lowercase() == name)
                    {
                        let fd = &prog.fns[f];
                        return Some(Res {
                            ty: self.of_type(&fd.ret_ty(), &subst),
                            takes_args: true,
                            what: What::HostFn(f),
                        });
                    }
                    for b in &d.extends {
                        if let Type::Class(b, _) = b {
                            stack.push(*b);
                        }
                    }
                }
                None
            }
            Ty::Union(list) => list
                .iter()
                .find_map(|(c, a)| self.member(&Ty::Host(*c, a.clone()), name)),
            Ty::User(mi) => {
                let m = &self.modules[*mi];
                if let Some(r) = self
                    .module_name(*mi, name)
                    .filter(|r| self.public(r) || matches!(r.what, What::Control(..)))
                {
                    return Some(r);
                }
                // A form is a `UserForm`, a sheet a `Worksheet`, the workbook a `Workbook`.
                let base = match m.kind {
                    ModuleKind::Form => "userform",
                    ModuleKind::Document if m.name.eq_ignore_ascii_case(&self.workbook) => {
                        "workbook"
                    }
                    ModuleKind::Document => "worksheet",
                    _ => return None,
                };
                let c = if base == "userform" {
                    match prog
                        .namespaces
                        .get("MSForms")
                        .and_then(|n| n.get("UserForm"))
                    {
                        Some(Sym::Class(c)) => *c,
                        _ => return None,
                    }
                } else {
                    *self.host.classes.get(base)?
                };
                self.member(&Ty::Host(c, Vec::new()), name)
            }
            Ty::Module(mi) => self.module_name(*mi, name).filter(|r| self.public(r)),
            Ty::UserType(mi, ti) => {
                let ty = &self.modules[*mi].types[*ti];
                let k = ty
                    .fields
                    .iter()
                    .position(|f| f.name.to_lowercase() == name)?;
                Some(res(
                    self.var_type(&ty.fields[k], *mi),
                    What::UserField(*mi, *ti, k),
                ))
            }
            Ty::UserEnumNs(mi, ei) => {
                let k = self.modules[*mi].enums[*ei]
                    .members
                    .iter()
                    .position(|x| x.0.to_lowercase() == name)?;
                Some(res(
                    Ty::UserEnum(*mi, *ei),
                    What::UserEnumMember(*mi, *ei, k),
                ))
            }
            Ty::HostEnumNs(e) => {
                let k = prog.enums[*e]
                    .members
                    .iter()
                    .position(|x| x.name.to_lowercase() == name)?;
                Some(res(Ty::HostEnum(*e), What::HostEnumMember(*e, k)))
            }
            Ty::Ns(ns) => {
                if let Some(sym) = prog.namespaces.get(*ns).and_then(|n| {
                    n.iter()
                        .find(|(k, _)| k.to_lowercase() == name)
                        .map(|x| x.1)
                }) {
                    return match sym {
                        Sym::Class(c) => Some(res(Ty::Unknown, What::HostClass(*c))),
                        Sym::Enum(e) => Some(res(Ty::HostEnumNs(*e), What::HostEnum(*e))),
                        _ => None,
                    };
                }
                if self.host.global_ns.get(name) == Some(ns) {
                    return self.host_name(name);
                }
                None
            }
            _ => None,
        }
    }

    // ----------------------------------------------------------------------- what is shown

    fn type_text(&self, t: &Ty) -> String {
        let prog = self.prog();
        match t {
            Ty::Unknown => "Variant".into(),
            Ty::Prim(p) => p.clone(),
            Ty::Host(c, _) => prog.classes[*c].name.clone(),
            Ty::Union(list) => list
                .first()
                .map_or("Object".into(), |(c, _)| prog.classes[*c].name.clone()),
            Ty::HostEnum(e) | Ty::HostEnumNs(e) => prog.enums[*e].name.clone(),
            Ty::Ns(n) => n.to_string(),
            Ty::User(mi) | Ty::Module(mi) => self.modules[*mi].name.clone(),
            Ty::UserType(mi, i) => self.modules[*mi].types[*i].name.clone(),
            Ty::UserEnum(mi, i) | Ty::UserEnumNs(mi, i) => self.modules[*mi].enums[*i].name.clone(),
            Ty::Array(e) => format!("{}()", self.type_text(e)),
        }
    }

    /// The type of a host type as VBA writes it (`Range`, `Long`, `Variant`).
    fn host_type_text(&self, t: &Type, subst: &[(String, Type)]) -> String {
        match t {
            Type::Void => String::new(),
            _ => self.type_text(&self.of_type(t, subst)),
        }
    }

    /// `Function Cells([Row], [Col]) As Range`, with the ranges (in chars) of the parameters.
    fn host_signature(&self, f: FnId, subst: &[(String, Type)]) -> (String, Vec<(usize, usize)>) {
        let prog = self.prog();
        let d = &prog.fns[f];
        let ret = self.host_type_text(&d.ret_ty(), subst);
        let kw = if d.is_host_property() || matches!(d.kind, FnKind::Getter { .. }) {
            "Property"
        } else if ret.is_empty() {
            "Sub"
        } else {
            "Function"
        };
        let mut label = format!("{kw} {}(", d.vba_name());
        let mut ranges = Vec::new();
        for (i, p) in d.params.iter().enumerate() {
            if i > 0 {
                label.push_str(", ");
            }
            let from = label.chars().count();
            let mut text = pascal(&p.name);
            if p.rest {
                text = format!("ParamArray {text}()");
            }
            let ty = self.host_type_text(&p.ty, subst);
            if !ty.is_empty() && ty != "Variant" && !p.rest {
                text.push_str(&format!(" As {ty}"));
            }
            if p.optional || p.default.is_some() || p.rest {
                text = format!("[{text}]");
            }
            label.push_str(&text);
            ranges.push((from, label.chars().count()));
        }
        label.push(')');
        if !ret.is_empty() {
            label.push_str(&format!(" As {ret}"));
        }
        (label, ranges)
    }

    /// The signature of a procedure of the project, with the ranges of its parameters.
    fn user_signature(&self, p: &Proc) -> (String, Vec<(usize, usize)>) {
        let kw = match p.kind {
            ProcKind::Sub => "Sub",
            ProcKind::Function => "Function",
            ProcKind::Get => "Property Get",
            ProcKind::Let => "Property Let",
            ProcKind::Set => "Property Set",
            ProcKind::Declare => {
                if p.ret.is_some() {
                    "Declare Function"
                } else {
                    "Declare Sub"
                }
            }
            ProcKind::Event => "Event",
        };
        let mut label = format!("{kw} {}(", p.name);
        let mut ranges = Vec::new();
        for (i, a) in p.params.iter().enumerate() {
            if i > 0 {
                label.push_str(", ");
            }
            let from = label.chars().count();
            let mut text = String::new();
            if a.optional {
                text.push_str("Optional ");
            }
            if a.byval {
                text.push_str("ByVal ");
            }
            if a.paramarray {
                text.push_str("ParamArray ");
            }
            text.push_str(&a.name);
            if a.array {
                text.push_str("()");
            }
            if let Some(t) = &a.ty {
                text.push_str(&format!(" As {t}"));
            }
            if let Some(d) = &a.default {
                text.push_str(&format!(" = {d}"));
            }
            label.push_str(&text);
            ranges.push((from, label.chars().count()));
        }
        label.push(')');
        if let Some(t) = &p.ret {
            label.push_str(&format!(" As {t}{}", if p.ret_array { "()" } else { "" }));
        }
        (label, ranges)
    }

    /// How a name is shown (its declaration as VBA writes it) and its documentation.
    fn describe(&self, what: &What, ty: &Ty) -> Option<(String, Option<String>)> {
        let prog = self.prog();
        Some(match what {
            What::HostFn(f) => {
                let d = &prog.fns[*f];
                let subst = match (&d.kind, ty) {
                    (FnKind::Host { class: Some(c) }, Ty::Host(..)) => subst_of(prog, *c, &[]),
                    _ => Vec::new(),
                };
                (
                    self.host_signature(*f, &subst).0,
                    clean_doc(d.doc.as_deref()),
                )
            }
            What::HostVar(v) => {
                let d = &prog.vars[*v];
                let name = d.host_name.clone().unwrap_or(d.name.clone());
                let text = if d.is_const {
                    format!("Const {name} As {}", self.host_type_text(&d.ty, &[]))
                } else {
                    format!("Property {name} As {}", self.type_text(ty))
                };
                (text, clean_doc(d.doc.as_deref()))
            }
            What::HostField(c, i) => {
                let f = &prog.classes[*c].fields[*i];
                let ro = if f.readonly {
                    ras_i18n::tr!("（読み取り専用）", " (read-only)")
                } else {
                    ""
                };
                (
                    format!(
                        "Property {}.{} As {}{ro}",
                        prog.classes[*c].name,
                        f.vba_name(),
                        self.type_text(ty)
                    ),
                    clean_doc(f.doc.as_deref()),
                )
            }
            What::HostEnumMember(e, i) => {
                let d = &prog.enums[*e];
                (
                    format!(
                        "Const {} = {} ' {}",
                        d.members[*i].name, d.members[*i].value, d.name
                    ),
                    clean_doc(d.members[*i].doc.as_deref()),
                )
            }
            What::HostClass(c) => (
                format!("Class {}", prog.classes[*c].name),
                clean_doc(prog.classes[*c].doc.as_deref()),
            ),
            What::HostEnum(e) => (
                format!("Enum {}", prog.enums[*e].name),
                clean_doc(prog.enums[*e].doc.as_deref()),
            ),
            What::Namespace(n) => (format!("Library {n}"), None),
            What::Proc(mi, pi) => {
                let p = &self.modules[*mi].procs[*pi];
                let scope = if p.public { "Public" } else { "Private" };
                (
                    format!("{scope} {}", self.user_signature(p).0),
                    p.doc.clone(),
                )
            }
            What::Var(mi, _, v) => {
                let doc = doc_above(&self.modules[*mi], v.offset);
                let written = match &v.ty {
                    Some(t) => t.clone(),
                    None if Self::vague(ty) => "Variant".into(),
                    None => self.type_text(ty),
                };
                let text = if v.is_const {
                    format!(
                        "Const {} As {written}{}",
                        v.name,
                        v.value
                            .as_ref()
                            .map(|x| format!(" = {x}"))
                            .unwrap_or_default()
                    )
                } else {
                    let shown = if v
                        .ty
                        .as_ref()
                        .is_some_and(|t| Self::vague(&self.named_type(t, *mi)))
                        && !Self::vague(ty)
                    {
                        format!(
                            "{} ' {}",
                            ty_decl(&v.name, v.ty.as_deref(), v.array),
                            self.type_text(ty)
                        )
                    } else {
                        ty_decl(&v.name, Some(&written), v.array)
                    };
                    format!("Dim {shown}")
                };
                (text, doc)
            }
            What::Param(mi, pi, i) => {
                let a = &self.modules[*mi].procs[*pi].params[*i];
                (
                    format!(
                        "{}{}{} As {}",
                        if a.optional { "Optional " } else { "" },
                        if a.byval { "ByVal " } else { "" },
                        a.name,
                        a.ty.clone().unwrap_or_else(|| self.type_text(ty))
                    ),
                    None,
                )
            }
            What::Module(mi) => {
                let m = &self.modules[*mi];
                let k = match m.kind {
                    ModuleKind::Standard => ras_i18n::tr!("標準モジュール", "Module"),
                    ModuleKind::Class => ras_i18n::tr!("クラス モジュール", "Class module"),
                    ModuleKind::Form => ras_i18n::tr!("ユーザーフォーム", "User form"),
                    ModuleKind::Document => {
                        ras_i18n::tr!("Microsoft Excel オブジェクト", "Microsoft Excel object")
                    }
                };
                (format!("{} ' {k}", m.name), None)
            }
            What::UserType(mi, i) => {
                let t = &self.modules[*mi].types[*i];
                let fields: Vec<String> = t
                    .fields
                    .iter()
                    .map(|f| format!("    {}", ty_decl(&f.name, f.ty.as_deref(), f.array)))
                    .collect();
                (
                    format!("Type {}\n{}\nEnd Type", t.name, fields.join("\n")),
                    doc_above(&self.modules[*mi], t.offset),
                )
            }
            What::UserField(mi, ti, k) => {
                let f = &self.modules[*mi].types[*ti].fields[*k];
                (
                    format!(
                        "{}.{}",
                        self.modules[*mi].types[*ti].name,
                        ty_decl(&f.name, f.ty.as_deref(), f.array)
                    ),
                    None,
                )
            }
            What::UserEnum(mi, i) => {
                let e = &self.modules[*mi].enums[*i];
                (
                    format!("Enum {}", e.name),
                    doc_above(&self.modules[*mi], e.offset),
                )
            }
            What::UserEnumMember(mi, i, k) => {
                let e = &self.modules[*mi].enums[*i];
                let (name, value, _) = &e.members[*k];
                (
                    format!(
                        "{}.{name}{}",
                        e.name,
                        value
                            .as_ref()
                            .map(|v| format!(" = {v}"))
                            .unwrap_or_default()
                    ),
                    None,
                )
            }
            What::Control(mi, ci) => {
                let (name, ty) = &self.modules[*mi].controls[*ci];
                (format!("{name} As {ty}"), None)
            }
            What::Label(_, _) => return None,
            What::None => {
                if Self::vague(ty) {
                    return None;
                }
                (format!("As {}", self.type_text(ty)), None)
            }
        })
    }

    /// The location a name is declared at, when it is the project's.
    fn location(&self, what: &What) -> Option<Location> {
        let (module, offset) = match what {
            What::Proc(mi, pi) => (*mi, self.modules[*mi].procs[*pi].offset),
            What::Var(mi, _, v) => (*mi, v.offset),
            What::Param(mi, pi, i) => (*mi, self.modules[*mi].procs[*pi].params[*i].offset),
            What::Module(mi) => (*mi, 0),
            What::UserType(mi, i) => (*mi, self.modules[*mi].types[*i].offset),
            What::UserField(mi, ti, k) => (*mi, self.modules[*mi].types[*ti].fields[*k].offset),
            What::UserEnum(mi, i) => (*mi, self.modules[*mi].enums[*i].offset),
            What::UserEnumMember(mi, i, k) => (*mi, self.modules[*mi].enums[*i].members[*k].2),
            _ => return None,
        };
        Some(Location { module, offset })
    }

    // ----------------------------------------------------------------------- members listed

    fn host_members(&self, c: ClassId, args: &[Type], out: &mut Vec<Item>) {
        let prog = self.prog();
        let subst = subst_of(prog, c, args);
        let mut stack = vec![c];
        let mut seen = HashSet::new();
        while let Some(c) = stack.pop() {
            if !seen.insert(c) {
                continue;
            }
            let d = &prog.classes[c];
            for f in &d.fields {
                let name = f.vba_name();
                if out.iter().any(|o| o.label.eq_ignore_ascii_case(name)) {
                    continue;
                }
                let ty = self.of_type(&f.ty, &subst);
                out.push(Item {
                    label: name.to_string(),
                    kind: kind::PROPERTY,
                    detail: format!("{} As {}", name, self.type_text(&ty)),
                    doc: clean_doc(f.doc.as_deref()),
                    sort: 0,
                    insert: None,
                    snippet: false,
                });
            }
            for &m in &d.methods {
                let fd = &prog.fns[m];
                let name = fd.vba_name();
                if name.is_empty() || out.iter().any(|o| o.label.eq_ignore_ascii_case(name)) {
                    continue;
                }
                let k = if fd.is_host_property() {
                    kind::PROPERTY
                } else {
                    kind::METHOD
                };
                out.push(Item {
                    label: name.to_string(),
                    kind: k,
                    detail: self.host_signature(m, &subst).0,
                    doc: clean_doc(fd.doc.as_deref()),
                    sort: 0,
                    insert: None,
                    snippet: false,
                });
            }
            for b in &d.extends {
                if let Type::Class(b, _) = b {
                    stack.push(*b);
                }
            }
        }
    }

    fn user_items(&self, mi: usize, only_public: bool, sort: u8, out: &mut Vec<Item>) {
        let m = &self.modules[mi];
        for p in &m.procs {
            if (only_public && !p.public)
                || matches!(p.kind, ProcKind::Event)
                || out.iter().any(|o| o.label.eq_ignore_ascii_case(&p.name))
            {
                continue;
            }
            let k = match p.kind {
                ProcKind::Get | ProcKind::Let | ProcKind::Set => kind::PROPERTY,
                _ => kind::FUNCTION,
            };
            out.push(Item {
                label: p.name.clone(),
                kind: k,
                detail: self.user_signature(p).0,
                doc: p.doc.clone(),
                sort,
                insert: None,
                snippet: false,
            });
        }
        for v in &m.vars {
            if only_public && !v.public {
                continue;
            }
            out.push(Item {
                label: v.name.clone(),
                kind: if v.is_const {
                    kind::CONSTANT
                } else {
                    kind::VARIABLE
                },
                detail: v.decl.clone(),
                doc: doc_above(m, v.offset),
                sort,
                insert: None,
                snippet: false,
            });
        }
        for e in &m.enums {
            if only_public && !e.public {
                continue;
            }
            out.push(Item {
                label: e.name.clone(),
                kind: kind::ENUM,
                detail: format!("Enum {}", e.name),
                doc: None,
                sort,
                insert: None,
                snippet: false,
            });
            for (name, value, _) in &e.members {
                out.push(Item {
                    label: name.clone(),
                    kind: kind::ENUM_MEMBER,
                    detail: format!(
                        "{}.{name}{}",
                        e.name,
                        value
                            .as_ref()
                            .map(|v| format!(" = {v}"))
                            .unwrap_or_default()
                    ),
                    doc: None,
                    sort: sort + 1,
                    insert: None,
                    snippet: false,
                });
            }
        }
        for t in &m.types {
            if only_public && !t.public {
                continue;
            }
            out.push(Item {
                label: t.name.clone(),
                kind: kind::CLASS,
                detail: format!("Type {}", t.name),
                doc: None,
                sort,
                insert: None,
                snippet: false,
            });
        }
        for (name, ty) in &m.controls {
            out.push(Item {
                label: name.clone(),
                kind: kind::FIELD,
                detail: format!("{name} As {ty}"),
                doc: None,
                sort,
                insert: None,
                snippet: false,
            });
        }
    }

    /// The members of a value of `t` (after its `.`).
    fn members(&self, t: &Ty) -> Vec<Item> {
        let prog = self.prog();
        let mut out = Vec::new();
        match t {
            Ty::Host(c, args) => self.host_members(*c, args, &mut out),
            Ty::Union(list) => {
                for (c, a) in list {
                    self.host_members(*c, a, &mut out);
                }
            }
            Ty::User(mi) => {
                let m = &self.modules[*mi];
                self.user_items(*mi, true, 0, &mut out);
                for (name, ty) in &m.controls {
                    if !out.iter().any(|o| &o.label == name) {
                        out.push(Item {
                            label: name.clone(),
                            kind: kind::FIELD,
                            detail: format!("{name} As {ty}"),
                            doc: None,
                            sort: 0,
                            insert: None,
                            snippet: false,
                        });
                    }
                }
                let base = match m.kind {
                    ModuleKind::Form => match prog
                        .namespaces
                        .get("MSForms")
                        .and_then(|n| n.get("UserForm"))
                    {
                        Some(Sym::Class(c)) => Some(*c),
                        _ => None,
                    },
                    ModuleKind::Document if m.name.eq_ignore_ascii_case(&self.workbook) => {
                        self.host.classes.get("workbook").copied()
                    }
                    ModuleKind::Document => self.host.classes.get("worksheet").copied(),
                    _ => None,
                };
                if let Some(c) = base {
                    let mut host = Vec::new();
                    self.host_members(c, &[], &mut host);
                    for mut h in host {
                        h.sort = 1;
                        out.push(h);
                    }
                }
            }
            Ty::Module(mi) => self.user_items(*mi, true, 0, &mut out),
            Ty::UserType(mi, ti) => {
                for f in &self.modules[*mi].types[*ti].fields {
                    out.push(Item {
                        label: f.name.clone(),
                        kind: kind::FIELD,
                        detail: ty_decl(&f.name, f.ty.as_deref(), f.array),
                        doc: None,
                        sort: 0,
                        insert: None,
                        snippet: false,
                    });
                }
            }
            Ty::UserEnumNs(mi, ei) => {
                let e = &self.modules[*mi].enums[*ei];
                for (name, value, _) in &e.members {
                    out.push(Item {
                        label: name.clone(),
                        kind: kind::ENUM_MEMBER,
                        detail: format!(
                            "{}.{name}{}",
                            e.name,
                            value
                                .as_ref()
                                .map(|v| format!(" = {v}"))
                                .unwrap_or_default()
                        ),
                        doc: None,
                        sort: 0,
                        insert: None,
                        snippet: false,
                    });
                }
            }
            Ty::HostEnumNs(e) => self.enum_members(*e, 0, &mut out),
            Ty::Ns(ns) => {
                if let Some(members) = prog.namespaces.get(*ns) {
                    for (name, sym) in members {
                        let (k, detail) = match sym {
                            Sym::Class(_) => (kind::CLASS, format!("Class {name}")),
                            Sym::Enum(_) => (kind::ENUM, format!("Enum {name}")),
                            _ => continue,
                        };
                        out.push(Item {
                            label: name.clone(),
                            kind: k,
                            detail,
                            doc: None,
                            sort: 1,
                            insert: None,
                            snippet: false,
                        });
                    }
                }
                for (name, g) in &self.host.globals {
                    if self.host.global_ns.get(name) == Some(ns)
                        && !matches!(g, Global::EnumMember(..))
                    {
                        if let Some(item) = self.global_item(*g, 0) {
                            out.push(item);
                        }
                    }
                }
            }
            _ => {}
        }
        out
    }

    fn enum_members(&self, e: EnumId, sort: u8, out: &mut Vec<Item>) {
        let d = &self.prog().enums[e];
        for m in &d.members {
            out.push(Item {
                label: m.name.clone(),
                kind: kind::ENUM_MEMBER,
                detail: format!("= {} ({})", m.value, d.name),
                doc: clean_doc(m.doc.as_deref()),
                sort,
                insert: None,
                snippet: false,
            });
        }
    }

    fn global_item(&self, g: Global, sort: u8) -> Option<Item> {
        let prog = self.prog();
        Some(match g {
            Global::Fn(f) => {
                let d = &prog.fns[f];
                Item {
                    label: d.vba_name().to_string(),
                    kind: kind::FUNCTION,
                    detail: self.host_signature(f, &[]).0,
                    doc: clean_doc(d.doc.as_deref()),
                    sort,
                    insert: None,
                    snippet: false,
                }
            }
            Global::Var(v) => {
                let d = &prog.vars[v];
                let name = d.host_name.clone().unwrap_or(d.name.clone());
                Item {
                    label: name.clone(),
                    kind: if d.is_const {
                        kind::CONSTANT
                    } else {
                        kind::VARIABLE
                    },
                    detail: format!("{name} As {}", self.type_text(&self.of_type(&d.ty, &[]))),
                    doc: clean_doc(d.doc.as_deref()),
                    sort,
                    insert: None,
                    snippet: false,
                }
            }
            Global::EnumMember(e, i) => {
                let d = &prog.enums[e];
                Item {
                    label: d.members[i].name.clone(),
                    kind: kind::ENUM_MEMBER,
                    detail: format!("= {} ({})", d.members[i].value, d.name),
                    doc: None,
                    sort,
                    insert: None,
                    snippet: false,
                }
            }
            Global::Namespace(n) => Item {
                label: n.to_string(),
                kind: kind::MODULE,
                detail: format!("Library {n}"),
                doc: None,
                sort,
                insert: None,
                snippet: false,
            },
        })
    }

    // ----------------------------------------------------------------------- the position

    /// The index of the first token of the statement `offset` is in, and the index of the first
    /// token at or after `offset` (the tokens before the cursor are `stmt..upto`).
    fn statement_at(&self, mi: usize, offset: usize) -> (usize, usize) {
        let m = &self.modules[mi];
        let upto = m.toks.partition_point(|t| t.e <= offset);
        let mut start = upto;
        while start > 0 {
            let t = &m.toks[start - 1];
            if t.k == K::Newline
                || t.k == K::Comment
                || t.k == K::Directive
                || (t.k == K::Op && m.tx(t) == ":")
            {
                break;
            }
            start -= 1;
        }
        (start, upto)
    }

    /// The start of the chain that ends at the token `end` (exclusive): back over names, `.`,
    /// `!` and what is in parentheses.
    fn chain_start(&self, mi: usize, stmt: usize, end: usize) -> usize {
        let m = &self.modules[mi];
        let mut i = end;
        while i > stmt {
            let t = &m.toks[i - 1];
            let txt = m.tx(t);
            if t.k == K::Op && txt == ")" {
                // Back to its `(`.
                let mut depth = 0;
                let mut j = i;
                while j > stmt {
                    j -= 1;
                    if m.op(j, ")") {
                        depth += 1;
                    } else if m.op(j, "(") {
                        depth -= 1;
                        if depth == 0 {
                            break;
                        }
                    }
                }
                if depth != 0 {
                    return i;
                }
                // (A `(` after a name or a member is a call; alone, an expression in parentheses.)
                if j > stmt
                    && m.toks[j - 1].k == K::Ident
                    && (!is_keyword(&m.tx(&m.toks[j - 1]).to_lowercase())
                        || j >= stmt + 2 && m.op(j - 2, "."))
                {
                    i = j;
                    continue;
                }
                return i;
            }
            if t.k == K::Op && (txt == "." || txt == "!") {
                i -= 1;
                continue;
            }
            if t.k == K::Ident {
                // A member (after `.` or `!`) goes on to what is before it; a name not after one
                // starts the chain, unless it is a keyword (`If`, `=`… are not in it).
                let member = i >= stmt + 2 && (m.op(i - 2, ".") || m.op(i - 2, "!"));
                if member {
                    i -= 1;
                    continue;
                }
                let lower = txt.to_lowercase();
                return if is_keyword(&lower) && lower != "me" {
                    i
                } else {
                    i - 1
                };
            }
            break;
        }
        i
    }

    /// The token at or just before `offset`, of the kind of a name.
    fn ident_at(&self, mi: usize, offset: usize) -> Option<usize> {
        let m = &self.modules[mi];
        let i = m.toks.partition_point(|t| t.e < offset);
        let t = m.toks.get(i)?;
        (t.k == K::Ident && t.s <= offset && offset <= t.e).then_some(i)
    }

    // ----------------------------------------------------------------------- answers

    /// What a name ending at the token `i` is (the chain it ends).
    fn res_at(&self, mi: usize, i: usize) -> Option<Res> {
        let m = &self.modules[mi];
        let (stmt, _) = self.statement_at(mi, m.toks[i].s);
        let start = self.chain_start(mi, stmt, i + 1);
        let ctx = Ctx {
            module: mi,
            offset: m.toks[i].s,
        };
        let (r, end) = self.chain(ctx, start..i + 1, 0)?;
        (end == i + 1).then_some(r)
    }

    /// The description of the name at `offset`.
    pub fn hover(&self, mi: usize, offset: usize) -> Option<Hover> {
        let i = self.ident_at(mi, offset)?;
        let m = &self.modules[mi];
        let t = m.toks[i];
        // A keyword: nothing (unless it is a name of the project or of the host).
        let r = self.res_at(mi, i)?;
        let (code, doc) = self.describe(&r.what, &r.ty)?;
        let mut md = format!("```vba\n{code}\n```");
        if let Some(d) = doc {
            md.push_str("\n\n");
            md.push_str(&d);
        }
        Some(Hover {
            from: t.s,
            to: t.e,
            markdown: md,
        })
    }

    /// The declaration of the name at `offset`, when it is the project's.
    pub fn definition(&self, mi: usize, offset: usize) -> Option<Location> {
        let i = self.ident_at(mi, offset)?;
        let r = self.res_at(mi, i)?;
        if let What::Label(pi, li) = &r.what {
            let m = &self.modules[mi];
            let p = m.proc_at(offset)?;
            let _ = pi;
            return p.labels.get(*li).map(|l| Location {
                module: mi,
                offset: l.1,
            });
        }
        self.location(&r.what)
    }

    /// The signatures of the call whose arguments `offset` is in: in parentheses
    /// (`Cells(1, |`), or a statement that calls without them (`MsgBox "a", |`).
    pub fn signature_help(&self, mi: usize, offset: usize) -> Option<(Signature, usize)> {
        let m = &self.modules[mi];
        let (stmt, upto, callee_end, args_from) = self.callee(mi, offset)?;
        let start = self.chain_start(mi, stmt, callee_end);
        let ctx = Ctx { module: mi, offset };
        let (r, end) = self.chain(ctx, start..callee_end, 0)?;
        if end != callee_end {
            return None;
        }
        // The argument being written: the commas before the cursor, or its name (`ReadOnly:=`).
        let mut active = 0usize;
        let mut named: Option<String> = None;
        let mut depth = 0;
        for i in args_from..upto {
            if m.op(i, "(") {
                depth += 1;
            } else if m.op(i, ")") {
                depth -= 1;
            } else if depth == 0 && m.op(i, ",") {
                active += 1;
                named = None;
            } else if depth == 0 && m.op(i, ":=") && i > args_from {
                named = m.word(i - 1);
            }
        }
        let anchor = if args_from > 0 && m.op(args_from - 1, "(") {
            m.toks[args_from - 1].s
        } else {
            m.toks[start].s
        };
        let prog = self.prog();
        let sig = match &r.what {
            What::HostFn(f) => {
                let d = &prog.fns[*f];
                let (label, ranges) = self.host_signature(*f, &[]);
                let (body, docs) =
                    crate::query::split_doc(&clean_doc(d.doc.as_deref()).unwrap_or_default());
                let params = d
                    .params
                    .iter()
                    .zip(ranges)
                    .map(|(p, r)| {
                        (
                            r,
                            docs.iter()
                                .find(|(n, _)| n.eq_ignore_ascii_case(&p.name))
                                .map(|x| x.1.clone()),
                        )
                    })
                    .collect();
                let active = match &named {
                    Some(n) => d.params.iter().position(|p| p.name.to_lowercase() == *n),
                    None => (!d.params.is_empty()
                        && (active < d.params.len() || d.params.last().is_some_and(|p| p.rest)))
                    .then(|| active.min(d.params.len() - 1)),
                };
                Signature {
                    label,
                    doc: (!body.is_empty()).then_some(body),
                    params,
                    active,
                }
            }
            What::Proc(pmi, pi) => {
                let p = &self.modules[*pmi].procs[*pi];
                let (label, ranges) = self.user_signature(p);
                let params = ranges.into_iter().map(|r| (r, None)).collect();
                let active = match &named {
                    Some(n) => p.params.iter().position(|x| x.name.to_lowercase() == *n),
                    None => (active < p.params.len()
                        || p.params.last().is_some_and(|x| x.paramarray))
                    .then(|| active.min(p.params.len().saturating_sub(1))),
                };
                Signature {
                    label,
                    doc: p.doc.clone(),
                    params,
                    active,
                }
            }
            _ => {
                // The default member of an object (`Worksheets(`, `rng(`).
                let Ty::Host(c, args) = &r.ty else {
                    return None;
                };
                let d = &prog.classes[*c];
                let f = d.call_sig.or_else(|| {
                    d.methods
                        .iter()
                        .copied()
                        .find(|&f| prog.fns[f].vba_name().eq_ignore_ascii_case("item"))
                })?;
                let subst = subst_of(prog, *c, args);
                let (label, ranges) = self.host_signature(f, &subst);
                let label =
                    label
                        .replacen("Function (", "Item(", 1)
                        .replacen("Property (", "Item(", 1);
                Signature {
                    label,
                    doc: clean_doc(prog.fns[f].doc.as_deref()),
                    params: ranges.into_iter().map(|r| (r, None)).collect(),
                    active: Some(active),
                }
            }
        };
        Some((sig, anchor))
    }

    /// The completion at `offset`. `auto`: asked without a word typed nor a `.` (after a space or
    /// a `(`): only what follows there (the names of arguments, the members of an enum, the
    /// words after a keyword).
    pub fn completions(&self, mi: usize, offset: usize, auto: bool) -> Vec<Item> {
        let m = &self.modules[mi];
        // Not in a comment; in a string only the ProgIDs of `CreateObject("`.
        let at = m.toks.partition_point(|t| t.e < offset);
        if let Some(t) = m.toks.get(at) {
            if (t.k == K::Comment || t.k == K::Directive) && t.s < offset {
                return Vec::new();
            }
            if t.k == K::Str
                && t.s < offset
                && (offset < t.e || !m.tx(t).ends_with('"') || t.e - t.s == 1)
            {
                let called = at >= 2
                    && m.op(at - 1, "(")
                    && (m.is_kw(at - 2, "createobject") || m.is_kw(at - 2, "getobject"));
                if !called {
                    return Vec::new();
                }
                return crate::model::PROG_IDS
                    .iter()
                    .filter(|(id, ..)| !id.starts_with("new:"))
                    .map(|(id, ns, name)| Item {
                        label: id.to_string(),
                        kind: kind::CLASS,
                        detail: format!("{ns}.{name}"),
                        doc: None,
                        sort: 0,
                        insert: None,
                        snippet: false,
                    })
                    .collect();
            }
        }
        // The word being typed.
        let mut ws = offset;
        while ws > 0 {
            let c = m.text[..ws].chars().next_back().unwrap();
            if is_ident_char(c) {
                ws -= c.len_utf8();
            } else {
                break;
            }
        }
        let word = &m.text[ws..offset];
        if word.chars().next().is_some_and(|c| c.is_ascii_digit()) {
            return Vec::new();
        }
        let (stmt, upto) = self.statement_at(mi, ws);
        let before: Vec<usize> = (stmt..upto).collect();
        let last = before.last().copied();
        let ctx = Ctx {
            module: mi,
            offset: ws,
        };
        let in_proc = m.proc_at(ws).is_some_and(|p| {
            !matches!(p.kind, ProcKind::Declare | ProcKind::Event)
                && m.toks.get(stmt).is_none_or(|t| t.s > p.start)
        });
        // After `.`: the members.
        if let Some(l) = last.filter(|&l| m.op(l, ".") && m.toks[l].e == ws) {
            let start = self.chain_start(mi, stmt, l);
            if start == l {
                // `.` alone: the object of the `With`.
                return self
                    .with_at(ctx, 0)
                    .map(|t| self.members(&t))
                    .unwrap_or_default();
            }
            return match self.chain(ctx, start..l, 0) {
                Some((r, end)) if end == l => self.members(&r.ty),
                _ => Vec::new(),
            };
        }
        if last.is_some_and(|l| m.op(l, "!") && m.toks[l].e == ws) {
            return Vec::new();
        }
        let prev = last.and_then(|l| m.word(l));
        let prev2 = before.len().checked_sub(2).and_then(|i| m.word(before[i]));
        let first = m.word(stmt).unwrap_or_default();
        // Words that follow a keyword.
        let follow: Option<&[&str]> = match prev.as_deref() {
            Some("exit") if before.len() == 1 => {
                Some(&["Sub", "Function", "Property", "Do", "For"])
            }
            Some("end") if before.len() == 1 => Some(&[
                "Sub", "Function", "Property", "If", "With", "Select", "Type", "Enum",
            ]),
            Some("option") if before.len() == 1 => {
                Some(&["Explicit", "Base", "Compare", "Private Module"])
            }
            Some("compare") if prev2.as_deref() == Some("option") => {
                Some(&["Binary", "Text", "Database"])
            }
            Some("error") if prev2.as_deref() == Some("on") => {
                Some(&["GoTo", "Resume Next", "GoTo 0"])
            }
            Some("resume") if prev2.as_deref() == Some("error") => Some(&["Next"]),
            Some("property") if before.len() <= 3 => Some(&["Get", "Let", "Set"]),
            Some("select") if before.len() == 1 => Some(&["Case"]),
            Some("do") | Some("loop") if before.len() == 1 => Some(&["While", "Until"]),
            Some("for") if before.len() == 1 => Some(&["Each"]),
            Some("byval") | Some("byref") | Some("optional") => None,
            _ => None,
        };
        if let Some(words) = follow {
            return words.iter().map(|w| keyword_item(w, 0)).collect();
        }
        // After `As` / `New` / `Implements`: the types.
        if matches!(
            prev.as_deref(),
            Some("as") | Some("new") | Some("implements")
        ) {
            return self.type_items(mi, prev.as_deref() == Some("as"));
        }
        if matches!(prev.as_deref(), Some("goto") | Some("gosub"))
            || (prev.as_deref() == Some("resume") && first == "resume")
        {
            return m
                .proc_at(ws)
                .map(|p| {
                    p.labels
                        .iter()
                        .map(|(l, _)| Item {
                            label: l.clone(),
                            kind: kind::CONSTANT,
                            detail: ras_i18n::tr!("行ラベル", "Line label").to_string(),
                            doc: None,
                            sort: 0,
                            insert: None,
                            snippet: false,
                        })
                        .collect()
                })
                .unwrap_or_default();
        }
        let mut out: Vec<Item> = Vec::new();
        // In the arguments of a call: the names of its parameters (`ReadOnly:=`), and the members
        // of the enum the argument is of.
        if let Some((sig_target, active, used)) = self.call_at(mi, ws) {
            self.argument_items(
                &sig_target,
                active,
                if auto { None } else { Some(&used) },
                &mut out,
            );
        }
        // After `=` / `<>` (or `Case`) of what is of an enum: its members.
        if let Some(l) = last.filter(|&l| m.op(l, "=") || m.op(l, "<>") || m.is_kw(l, "case")) {
            let target_end = l;
            let start = if m.is_kw(l, "case") {
                // `Select Case x`: the subject of the `Select`.
                None
            } else {
                Some(self.chain_start(mi, stmt, target_end))
            };
            if let Some(start) = start.filter(|&s| s < target_end) {
                if let Some((r, end)) = self.chain(ctx, start..target_end, 0) {
                    if end == target_end {
                        self.enum_items_of(&r.ty, &mut out);
                    }
                }
            }
        }
        if auto {
            return out;
        }
        let at_start = before.is_empty() || (before.len() == 1 && m.is_kw(stmt, "call"));
        if at_start {
            for (k, snippet) in if in_proc {
                STATEMENT_SNIPPETS
            } else {
                MODULE_SNIPPETS
            } {
                out.push(Item {
                    label: k.to_string(),
                    kind: 15,
                    detail: snippet
                        .replace("$0", "")
                        .replace('\n', " ")
                        .split_whitespace()
                        .take(4)
                        .collect::<Vec<_>>()
                        .join(" "),
                    doc: None,
                    sort: 4,
                    insert: Some(snippet.to_string()),
                    snippet: true,
                });
            }
            for k in if in_proc {
                STATEMENT_KEYWORDS
            } else {
                MODULE_KEYWORDS
            } {
                if !out.iter().any(|o| o.label == *k) {
                    out.push(keyword_item(k, 4));
                }
            }
        } else {
            for k in EXPRESSION_KEYWORDS {
                out.push(keyword_item(k, 5));
            }
        }
        if !in_proc && !at_start {
            // A declaration of the module: the types after `As` were handled; nothing else.
            return out;
        }
        self.name_items(mi, ws, &mut out);
        out
    }

    /// The call whose arguments `offset` is in: the statement's first token, the token at the
    /// cursor, the end of the callee (`MsgBox`, `ws.Range("A1").Copy`) and where its arguments
    /// start: in parentheses (`Cells(1, |`), or a statement that calls without them
    /// (`MsgBox "a", |`, `rng.Copy Destination:=|`).
    fn callee(&self, mi: usize, offset: usize) -> Option<(usize, usize, usize, usize)> {
        let m = &self.modules[mi];
        let (stmt, upto) = self.statement_at(mi, offset);
        // The innermost `(` open before the cursor.
        let mut open: Vec<usize> = Vec::new();
        for i in stmt..upto {
            if m.op(i, "(") {
                open.push(i);
            } else if m.op(i, ")") {
                open.pop();
            }
        }
        if let Some(&p) = open.last() {
            return (p > stmt && m.toks[p - 1].k == K::Ident).then_some((stmt, upto, p, p + 1));
        }
        let mut j = stmt;
        if m.is_kw(j, "call") {
            j += 1;
        }
        let start = j;
        while j < upto {
            if m.toks[j].k == K::Ident || m.op(j, ".") {
                j += 1;
            } else if m.op(j, "(") && m.op(closing(m, j, upto) + 1, ".") {
                j = closing(m, j, upto) + 1;
            } else {
                break;
            }
        }
        // (The callee alone, the cursor right after it: not yet in the arguments.)
        let at_end = j >= upto && m.toks.get(j.wrapping_sub(1)).is_none_or(|t| t.e >= offset);
        if j == start || at_end || m.op(j, "=") || is_keyword(&m.word(start).unwrap_or_default()) {
            return None;
        }
        Some((stmt, upto, j, j))
    }

    /// The call whose arguments `offset` is in (`Res` of the callee), the argument's index and
    /// the names of the arguments already given.
    fn call_at(&self, mi: usize, offset: usize) -> Option<(Res, usize, Vec<String>)> {
        let m = &self.modules[mi];
        let (stmt, upto, callee_end, args_from) = self.callee(mi, offset)?;
        let start = self.chain_start(mi, stmt, callee_end);
        let (r, end) = self.chain(Ctx { module: mi, offset }, start..callee_end, 0)?;
        if end != callee_end || !matches!(r.what, What::HostFn(_) | What::Proc(..)) {
            return None;
        }
        let mut active = 0;
        let mut used = Vec::new();
        let mut depth = 0;
        for i in args_from..upto {
            if m.op(i, "(") {
                depth += 1;
            } else if m.op(i, ")") {
                depth -= 1;
            } else if depth == 0 && m.op(i, ",") {
                active += 1;
            } else if depth == 0 && m.op(i, ":=") && i > args_from {
                if let Some(w) = m.word(i - 1) {
                    used.push(w);
                }
            }
        }
        Some((r, active, used))
    }

    /// The items of an argument: the members of the enum the parameter is of, and the names of the
    /// parameters not given yet (`used`: the names given; `None`: no names, as while typing).
    fn argument_items(&self, r: &Res, active: usize, used: Option<&[String]>, out: &mut Vec<Item>) {
        let prog = self.prog();
        let params: Vec<(String, Ty)> = match &r.what {
            What::HostFn(f) => prog.fns[*f]
                .params
                .iter()
                .map(|p| (pascal(&p.name), self.of_type(&p.ty, &[])))
                .collect(),
            What::Proc(mi, pi) => self.modules[*mi].procs[*pi]
                .params
                .iter()
                .map(|p| {
                    (
                        p.name.clone(),
                        p.ty.as_deref()
                            .map_or(Ty::Unknown, |t| self.named_type(t, *mi)),
                    )
                })
                .collect(),
            _ => return,
        };
        if let Some((_, t)) = params.get(active) {
            self.enum_items_of(t, out);
        }
        let Some(used) = used else {
            return;
        };
        for (name, _) in &params {
            if used.iter().any(|u| u.eq_ignore_ascii_case(name)) {
                continue;
            }
            out.push(Item {
                label: format!("{name}:="),
                kind: kind::FIELD,
                detail: ras_i18n::tr!("名前付き引数", "Named argument").to_string(),
                doc: None,
                sort: 1,
                insert: None,
                snippet: false,
            });
        }
    }

    fn enum_items_of(&self, t: &Ty, out: &mut Vec<Item>) {
        match t {
            Ty::HostEnum(e) => self.enum_members(*e, 0, out),
            Ty::UserEnum(mi, ei) => {
                let e = &self.modules[*mi].enums[*ei];
                for (name, value, _) in &e.members {
                    out.push(Item {
                        label: name.clone(),
                        kind: kind::ENUM_MEMBER,
                        detail: format!(
                            "{}.{name}{}",
                            e.name,
                            value
                                .as_ref()
                                .map(|v| format!(" = {v}"))
                                .unwrap_or_default()
                        ),
                        doc: None,
                        sort: 0,
                        insert: None,
                        snippet: false,
                    });
                }
            }
            Ty::Prim(p) if p == "Boolean" => {
                out.push(keyword_item("True", 0));
                out.push(keyword_item("False", 0));
            }
            _ => {}
        }
    }

    /// The types (after `As`, `New`): the project's, VBA's, and the host's classes and enums.
    fn type_items(&self, mi: usize, prims: bool) -> Vec<Item> {
        let prog = self.prog();
        let mut out = Vec::new();
        if prims {
            for p in PRIMS {
                out.push(keyword_item(p, 0));
            }
        }
        for (i, m) in self.modules.iter().enumerate() {
            if matches!(m.kind, ModuleKind::Class | ModuleKind::Form) {
                out.push(Item {
                    label: m.name.clone(),
                    kind: kind::CLASS,
                    detail: format!("Class {}", m.name),
                    doc: None,
                    sort: 0,
                    insert: None,
                    snippet: false,
                });
            }
            for t in &m.types {
                if i == mi || t.public {
                    out.push(Item {
                        label: t.name.clone(),
                        kind: kind::CLASS,
                        detail: format!("Type {}", t.name),
                        doc: None,
                        sort: 0,
                        insert: None,
                        snippet: false,
                    });
                }
            }
            for e in &m.enums {
                if i == mi || e.public {
                    out.push(Item {
                        label: e.name.clone(),
                        kind: kind::ENUM,
                        detail: format!("Enum {}", e.name),
                        doc: None,
                        sort: 0,
                        insert: None,
                        snippet: false,
                    });
                }
            }
        }
        let mut seen = HashSet::new();
        for ns in NAMESPACES {
            let Some(members) = prog.namespaces.get(*ns) else {
                continue;
            };
            let mut names: Vec<(&String, &Sym)> = members.iter().collect();
            names.sort_by(|a, b| a.0.cmp(b.0));
            for (name, sym) in names {
                let (k, doc) = match sym {
                    Sym::Class(c) => (kind::CLASS, prog.classes[*c].doc.as_deref()),
                    Sym::Enum(e) if prims => (kind::ENUM, prog.enums[*e].doc.as_deref()),
                    _ => continue,
                };
                if !seen.insert(name.to_lowercase()) {
                    continue;
                }
                out.push(Item {
                    label: name.clone(),
                    kind: k,
                    detail: format!("{ns}.{name}"),
                    doc: clean_doc(doc),
                    sort: 2,
                    insert: None,
                    snippet: false,
                });
            }
            out.push(Item {
                label: ns.to_string(),
                kind: kind::MODULE,
                detail: format!("Library {ns}"),
                doc: None,
                sort: 3,
                insert: None,
                snippet: false,
            });
        }
        out
    }

    /// The names in scope at `offset`: the procedure's, the module's, the project's, the host's.
    fn name_items(&self, mi: usize, offset: usize, out: &mut Vec<Item>) {
        let m = &self.modules[mi];
        let mut seen: HashSet<String> = out.iter().map(|o| o.label.to_lowercase()).collect();
        let mut push = |item: Item, out: &mut Vec<Item>| {
            if seen.insert(item.label.to_lowercase()) {
                out.push(item);
            }
        };
        if let Some(p) = m.proc_at(offset) {
            for a in &p.params {
                push(
                    Item {
                        label: a.name.clone(),
                        kind: kind::VARIABLE,
                        detail: ty_decl(&a.name, a.ty.as_deref(), a.array),
                        doc: None,
                        sort: 0,
                        insert: None,
                        snippet: false,
                    },
                    out,
                );
            }
            for v in &p.locals {
                push(
                    Item {
                        label: v.name.clone(),
                        kind: if v.is_const {
                            kind::CONSTANT
                        } else {
                            kind::VARIABLE
                        },
                        detail: v.decl.clone(),
                        doc: None,
                        sort: 0,
                        insert: None,
                        snippet: false,
                    },
                    out,
                );
            }
            for (n, at, _) in p.each.iter().chain(p.assigns.iter()) {
                if *at <= offset
                    && !self.host.globals.contains_key(n)
                    && self.module_name(mi, n).is_none()
                {
                    // (A variable VBA makes up: as it was written.)
                    let spelled = m
                        .toks
                        .iter()
                        .find(|t| t.k == K::Ident && m.tx(t).eq_ignore_ascii_case(n))
                        .map(|t| bare(m.tx(t)).to_string())
                        .unwrap_or(n.clone());
                    push(
                        Item {
                            label: spelled,
                            kind: kind::VARIABLE,
                            detail: "Variant".into(),
                            doc: None,
                            sort: 0,
                            insert: None,
                            snippet: false,
                        },
                        out,
                    );
                }
            }
        }
        let mut own = Vec::new();
        self.user_items(mi, false, 1, &mut own);
        for i in own {
            push(i, out);
        }
        if m.kind != ModuleKind::Standard {
            push(
                Item {
                    label: "Me".into(),
                    kind: kind::KEYWORD,
                    detail: format!("Me ' {}", m.name),
                    doc: None,
                    sort: 1,
                    insert: None,
                    snippet: false,
                },
                out,
            );
        }
        for (i, other) in self.modules.iter().enumerate() {
            if i == mi {
                continue;
            }
            push(
                Item {
                    label: other.name.clone(),
                    kind: kind::MODULE,
                    detail: self
                        .describe(&What::Module(i), &Ty::Unknown)
                        .map(|x| x.0)
                        .unwrap_or_default(),
                    doc: None,
                    sort: 2,
                    insert: None,
                    snippet: false,
                },
                out,
            );
            if other.kind == ModuleKind::Standard {
                let mut items = Vec::new();
                self.user_items(i, true, 2, &mut items);
                for item in items {
                    push(item, out);
                }
            }
        }
        // The host's: functions and objects first, then the constants.
        let mut names: Vec<(&String, &Global)> = self.host.globals.iter().collect();
        names.sort_by(|a, b| a.0.cmp(b.0));
        for (_, g) in names {
            let sort = if matches!(g, Global::EnumMember(..)) {
                5
            } else {
                3
            };
            if let Some(item) = self.global_item(*g, sort) {
                // (The constants without their descriptions: there are thousands.)
                push(item, out);
            }
        }
    }

    /// The spellings of the names (lower-cased → as VBA writes them): the keywords, the
    /// project's names as declared, the host's names. What the editor re-cases a line with.
    pub fn spellings(&self) -> HashMap<String, String> {
        let prog = self.prog();
        let mut out: HashMap<String, String> = HashMap::new();
        for (lower, spelled) in &prog.host_member_spelling {
            out.insert(lower.clone(), spelled.clone());
        }
        for g in self.host.globals.values() {
            let name = match g {
                Global::Fn(f) => prog.fns[*f].vba_name().to_string(),
                Global::Var(v) => prog.vars[*v]
                    .host_name
                    .clone()
                    .unwrap_or(prog.vars[*v].name.clone()),
                Global::EnumMember(e, i) => prog.enums[*e].members[*i].name.clone(),
                Global::Namespace(n) => n.to_string(),
            };
            out.insert(name.to_lowercase(), name);
        }
        for ns in NAMESPACES {
            if let Some(members) = prog.namespaces.get(*ns) {
                for name in members.keys() {
                    out.insert(name.to_lowercase(), name.clone());
                }
            }
        }
        for p in PRIMS {
            out.insert(p.to_lowercase(), p.to_string());
        }
        // The project's names (they win over the host's, as in VBA).
        for m in &self.modules {
            out.insert(m.name.to_lowercase(), m.name.clone());
            let mut put = |name: &str| {
                out.insert(name.to_lowercase(), name.to_string());
            };
            for p in &m.procs {
                put(&p.name);
                for a in &p.params {
                    put(&a.name);
                }
                for v in &p.locals {
                    put(&v.name);
                }
                for (l, _) in &p.labels {
                    put(l);
                }
            }
            for v in &m.vars {
                put(&v.name);
            }
            for t in &m.types {
                put(&t.name);
                for f in &t.fields {
                    put(&f.name);
                }
            }
            for e in &m.enums {
                put(&e.name);
                for (n, _, _) in &e.members {
                    put(n);
                }
            }
            for (c, _) in &m.controls {
                put(c);
            }
        }
        for k in KEYWORDS {
            out.insert(k.to_lowercase(), k.to_string());
        }
        out
    }
}

/// The type arguments of a value of the class `c` (`Sheets<Worksheet>`): with its defaults.
fn subst_of(prog: &Program, c: ClassId, args: &[Type]) -> Vec<(String, Type)> {
    prog.classes[c]
        .type_params
        .iter()
        .enumerate()
        .filter_map(|(i, p)| {
            args.get(i)
                .cloned()
                .or_else(|| p.default.clone())
                .map(|t| (p.name.clone(), t))
        })
        .collect()
}

fn substitute(t: &Type, subst: &[(String, Type)]) -> Type {
    match t {
        Type::Param(n) => subst
            .iter()
            .find(|(x, _)| x == n)
            .map(|x| x.1.clone())
            .unwrap_or(Type::Any),
        Type::Class(c, args) => {
            Type::Class(*c, args.iter().map(|a| substitute(a, subst)).collect())
        }
        Type::Array(e) => Type::Array(Box::new(substitute(e, subst))),
        Type::Union(list) => Type::Union(list.iter().map(|a| substitute(a, subst)).collect()),
        t => t.clone(),
    }
}

/// `rowOffset` → `RowOffset`: the names of the parameters as the type libraries spell them.
fn pascal(name: &str) -> String {
    let mut c = name.chars();
    match c.next() {
        Some(f) => f.to_uppercase().chain(c).collect(),
        None => String::new(),
    }
}

fn ty_decl(name: &str, ty: Option<&str>, array: bool) -> String {
    format!(
        "{name}{}{}",
        if array { "()" } else { "" },
        ty.map(|t| format!(" As {t}")).unwrap_or_default()
    )
}

/// The documentation of a type definition without what is for the compiler (`@property`,
/// `@emitAs` …); `@see` becomes a line that says where to read more.
fn clean_doc(doc: Option<&str>) -> Option<String> {
    let doc = doc?;
    let mut out: Vec<String> = Vec::new();
    for line in doc.lines() {
        let t = line.trim();
        if let Some(url) = t.strip_prefix("@see") {
            out.push(String::new());
            out.push(format!("{} {}", ras_i18n::tr!("参照:", "See:"), url.trim()));
            continue;
        }
        if t.starts_with('@') && !t.starts_with("@param") {
            continue;
        }
        out.push(line.to_string());
    }
    let s = out.join("\n").trim().to_string();
    (!s.is_empty()).then_some(s)
}

fn keyword_item(word: &str, sort: u8) -> Item {
    Item {
        label: word.to_string(),
        kind: kind::KEYWORD,
        detail: String::new(),
        doc: None,
        sort,
        insert: None,
        snippet: false,
    }
}

/// The keywords of VBA, as VBA spells them.
pub const KEYWORDS: &[&str] = &[
    "AddressOf",
    "Alias",
    "And",
    "Any",
    "Append",
    "As",
    "Base",
    "Binary",
    "Boolean",
    "ByRef",
    "Byte",
    "ByVal",
    "Call",
    "Case",
    "CBool",
    "CByte",
    "CCur",
    "CDate",
    "CDbl",
    "CDec",
    "CInt",
    "CLng",
    "CLngLng",
    "CLngPtr",
    "Close",
    "Compare",
    "Const",
    "CSng",
    "CStr",
    "Currency",
    "CVar",
    "CVErr",
    "Database",
    "Date",
    "Debug",
    "Declare",
    "DefBool",
    "DefByte",
    "DefCur",
    "DefDate",
    "DefDbl",
    "DefInt",
    "DefLng",
    "DefObj",
    "DefSng",
    "DefStr",
    "DefVar",
    "Dim",
    "Do",
    "Double",
    "Each",
    "Else",
    "ElseIf",
    "Empty",
    "End",
    "Enum",
    "Eqv",
    "Erase",
    "Error",
    "Event",
    "Exit",
    "Explicit",
    "False",
    "For",
    "Friend",
    "Function",
    "Get",
    "Global",
    "GoSub",
    "GoTo",
    "If",
    "Imp",
    "Implements",
    "In",
    "Input",
    "Integer",
    "Is",
    "Let",
    "Lib",
    "Like",
    "Line",
    "Lock",
    "Long",
    "LongLong",
    "LongPtr",
    "Loop",
    "LSet",
    "Me",
    "Mod",
    "Module",
    "New",
    "Next",
    "Not",
    "Nothing",
    "Null",
    "Object",
    "On",
    "Open",
    "Option",
    "Optional",
    "Or",
    "Output",
    "ParamArray",
    "Preserve",
    "Print",
    "Private",
    "Property",
    "PtrSafe",
    "Public",
    "Put",
    "RaiseEvent",
    "Random",
    "Read",
    "ReDim",
    "Rem",
    "Resume",
    "Return",
    "RSet",
    "Seek",
    "Select",
    "Set",
    "Shared",
    "Single",
    "Spc",
    "Static",
    "Step",
    "Stop",
    "String",
    "Sub",
    "Tab",
    "Text",
    "Then",
    "To",
    "True",
    "Type",
    "TypeOf",
    "Unlock",
    "Until",
    "Variant",
    "Wend",
    "While",
    "With",
    "WithEvents",
    "Write",
    "Xor",
];

/// Keywords that are not names (a chain does not start or go on through them).
fn is_keyword(lower: &str) -> bool {
    matches!(
        lower,
        "and"
            | "or"
            | "not"
            | "xor"
            | "eqv"
            | "imp"
            | "mod"
            | "like"
            | "is"
            | "as"
            | "new"
            | "then"
            | "else"
            | "elseif"
            | "if"
            | "to"
            | "step"
            | "in"
            | "each"
            | "for"
            | "next"
            | "do"
            | "loop"
            | "while"
            | "until"
            | "wend"
            | "with"
            | "select"
            | "case"
            | "set"
            | "let"
            | "call"
            | "dim"
            | "redim"
            | "preserve"
            | "const"
            | "private"
            | "public"
            | "global"
            | "static"
            | "byval"
            | "byref"
            | "optional"
            | "paramarray"
            | "sub"
            | "function"
            | "property"
            | "end"
            | "exit"
            | "goto"
            | "gosub"
            | "return"
            | "resume"
            | "on"
            | "error"
            | "typeof"
            | "addressof"
            | "nothing"
            | "true"
            | "false"
            | "empty"
            | "null"
            | "raiseevent"
            | "stop"
    )
}

const STATEMENT_KEYWORDS: &[&str] = &[
    "Call",
    "Const",
    "Debug",
    "Dim",
    "Do",
    "Else",
    "ElseIf",
    "End",
    "Erase",
    "Exit",
    "For",
    "GoTo",
    "If",
    "Loop",
    "Next",
    "On Error",
    "RaiseEvent",
    "ReDim",
    "Resume",
    "Select Case",
    "Set",
    "Static",
    "Stop",
    "Wend",
    "While",
    "With",
];

const MODULE_KEYWORDS: &[&str] = &[
    "Const",
    "Declare",
    "Dim",
    "Enum",
    "Event",
    "Function",
    "Implements",
    "Option Explicit",
    "Private",
    "Property",
    "Public",
    "Sub",
    "Type",
];

const EXPRESSION_KEYWORDS: &[&str] = &[
    "And", "Empty", "False", "Is", "Like", "Mod", "New", "Not", "Nothing", "Null", "Or", "True",
    "TypeOf",
];

/// Blocks inserted whole (`$0`: where the cursor goes).
const STATEMENT_SNIPPETS: &[(&str, &str)] = &[
    ("If…Then…End If", "If $0 Then\n\nEnd If"),
    ("For…Next", "For i = 1 To $0\n\nNext i"),
    ("For Each…Next", "For Each $0 In \n\nNext"),
    ("Do While…Loop", "Do While $0\n\nLoop"),
    ("With…End With", "With $0\n\nEnd With"),
    (
        "Select Case…End Select",
        "Select Case $0\n    Case \n\n    Case Else\n\nEnd Select",
    ),
    ("On Error GoTo…", "On Error GoTo $0"),
];

const MODULE_SNIPPETS: &[(&str, &str)] = &[
    ("Sub…End Sub", "Sub $0()\n\nEnd Sub"),
    ("Function…End Function", "Function $0() As \n\nEnd Function"),
    (
        "Property Get…End Property",
        "Property Get $0() As \n\nEnd Property",
    ),
    ("Enum…End Enum", "Enum $0\n\nEnd Enum"),
    ("Type…End Type", "Type $0\n\nEnd Type"),
];

#[cfg(test)]
mod tests {
    use super::*;

    fn project(code: &str) -> Analysis {
        Analysis::new(
            &[
                ModuleInput { name: "Module1".into(), kind: ModuleKind::Standard, code: code.into(), controls: Vec::new() },
                ModuleInput { name: "Sheet1".into(), kind: ModuleKind::Document, code: String::new(), controls: vec![("btnGo".into(), "CommandButton".into())] },
                ModuleInput { name: "ThisWorkbook".into(), kind: ModuleKind::Document, code: String::new(), controls: Vec::new() },
                ModuleInput { name: "Counter".into(), kind: ModuleKind::Class, code: "Public Count As Long\n\nPublic Function Add(ByVal n As Long) As Long\n    Count = Count + n\n    Add = Count\nEnd Function\n".into(), controls: Vec::new() },
            ],
            "ThisWorkbook",
        )
    }

    /// The labels of the completion at the `|` of `code`.
    fn complete(code: &str) -> Vec<String> {
        complete_as(code, false)
    }

    /// The same, asked while typing (`auto`).
    fn complete_as(code: &str, auto: bool) -> Vec<String> {
        let at = code.find('|').expect("no |");
        let text = code.replacen('|', "", 1);
        let a = project(&text);
        a.completions(0, at, auto)
            .into_iter()
            .map(|i| i.label)
            .collect()
    }

    fn has(list: &[String], want: &[&str]) {
        for w in want {
            assert!(list.iter().any(|l| l == w), "no {w} in {list:?}");
        }
    }

    #[test]
    fn members_of_cells_with_arguments() {
        let l = complete("Sub A()\n    Cells(1, 2).|\nEnd Sub\n");
        has(&l, &["Value", "Offset", "Resize", "Font", "Interior"]);
        let l = complete("Sub A()\n    Cells(1, 2).Font.|\nEnd Sub\n");
        has(&l, &["Bold", "Color", "Size"]);
    }

    #[test]
    fn members_of_variables_declared_and_set() {
        has(
            &complete("Sub A()\n    Dim ws As Worksheet\n    ws.|\nEnd Sub\n"),
            &["Range", "Cells", "Name"],
        );
        has(&complete("Sub A()\n    Dim ws\n    Set ws = ThisWorkbook.Worksheets(\"Input\")\n    ws.|\nEnd Sub\n"), &["Range", "Cells", "UsedRange"]);
        has(&complete("Sub A()\n    Dim d As Object\n    Set d = CreateObject(\"Scripting.Dictionary\")\n    d.|\nEnd Sub\n"), &["Add", "Exists", "Keys"]);
        has(&complete("Sub A()\n    Dim rng As Range\n    Set rng = ActiveSheet.Range(\"A1\").Resize(10, 3)\n    rng.Font.|\nEnd Sub\n"), &["Bold"]);
        has(&complete("Sub A()\n    Dim c As Range\n    For Each c In Range(\"A1:A3\")\n        c.|\n    Next\nEnd Sub\n"), &["Value"]);
        has(
            &complete("Sub A()\n    For Each ws In Worksheets\n        ws.|\n    Next\nEnd Sub\n"),
            &["Range", "Name"],
        );
    }

    #[test]
    fn members_in_a_with_block() {
        has(
            &complete(
                "Sub A()\n    With Sheet1.Range(\"A1\")\n        .|\n    End With\nEnd Sub\n",
            ),
            &["Value", "Font"],
        );
        has(
            &complete(
                "Sub A()\n    With Worksheets(1)\n        .Cells(1, 1).|\n    End With\nEnd Sub\n",
            ),
            &["Value"],
        );
    }

    #[test]
    fn members_of_the_project() {
        has(
            &complete("Sub A()\n    Dim c As New Counter\n    c.|\nEnd Sub\n"),
            &["Add", "Count"],
        );
        has(
            &complete("Sub A()\n    Sheet1.|\nEnd Sub\n"),
            &["btnGo", "Range", "Cells"],
        );
        has(&complete("Sub A()\n    Module1.|\nEnd Sub\nPublic Function Twice(x As Long) As Long\nEnd Function\n"), &["Twice"]);
    }

    #[test]
    fn names_keywords_and_types() {
        let l = complete("Sub A()\n    Dim total As Long\n    t|\nEnd Sub\n");
        has(&l, &["total", "MsgBox", "Cells", "If…Then…End If"]);
        has(
            &complete("Sub A()\n    Dim ws As |\nEnd Sub\n"),
            &["Worksheet", "Long", "Counter"],
        );
        has(&complete("Sub A()\n    Exit |\nEnd Sub\n"), &["Sub", "For"]);
        has(
            &complete_as("Sub A()\n    Application.Calculation = |\nEnd Sub\n", true),
            &["xlCalculationManual"],
        );
        has(
            &complete("Sub A()\n    MsgBox \"a\", |\nEnd Sub\n"),
            &["vbYesNo", "Title:="],
        );
        let auto = complete_as("Sub A()\n    MsgBox \"a\", |\nEnd Sub\n", true);
        has(&auto, &["vbYesNo"]);
        assert!(!auto.iter().any(|l| l == "Title:="));
        assert!(complete("Sub A()\n    ' Cells(1, 2).|\nEnd Sub\n").is_empty());
    }

    #[test]
    fn more_chains() {
        has(
            &complete("Sub A()\n    ActiveSheet.|\nEnd Sub\n"),
            &["Range"],
        );
        has(
            &complete("Sub A()\n    Application.WorksheetFunction.|\nEnd Sub\n"),
            &["Sum", "VLookup"],
        );
        has(
            &complete("Sub A()\n    Worksheets(\"a\").Range(\"A1\").Va|\nEnd Sub\n"),
            &["Value"],
        );
        has(&complete("Sub A()\n    Cells.|\nEnd Sub\n"), &["Value"]);
        has(&complete("Sub A()\n    Dim v As Variant\n    v = Range(\"A1\").CurrentRegion\n    Debug.|\nEnd Sub\n"), &["Print"]);
        has(
            &complete_as("Sub A()\n    Range(\"A1\").End(|\nEnd Sub\n", true),
            &["xlUp"],
        );
        has(
            &complete("Sub A()\n    Range(\"A1\").End(xlUp).|\nEnd Sub\n"),
            &["Row"],
        );
        has(
            &complete("Sub A()\n    Range(\"A1\").Copy |\nEnd Sub\n"),
            &["Destination:="],
        );
        has(
            &complete("Sub A()\n    Workbooks.Open |\nEnd Sub\n"),
            &["Filename:=", "ReadOnly:="],
        );
        has(
            &complete("Private Sub UserForm_Initialize()\n    Me.|\nEnd Sub\n")
                .into_iter()
                .collect::<Vec<_>>(),
            &[],
        );
    }

    #[test]
    fn hover_and_signature() {
        let code = "Sub A()\n    Dim ws As Worksheet\n    ws.Cells(1, 2).Value = 1\nEnd Sub\n";
        let a = project(code);
        let at = code.find("Cells").unwrap() + 2;
        let h = a.hover(0, at).unwrap();
        assert!(
            h.markdown.contains("Cells(") && h.markdown.contains("As Range"),
            "{}",
            h.markdown
        );
        let at = code.find("ws.Cells").unwrap();
        assert!(a
            .hover(0, at)
            .unwrap()
            .markdown
            .contains("Dim ws As Worksheet"));
        let code = "Sub A()\n    Range(\"A1\").Offset(1, \nEnd Sub\n";
        let a = project(code);
        let (sig, _) = a.signature_help(0, code.find(", \n").unwrap() + 2).unwrap();
        assert!(
            sig.label.contains("Offset(") && sig.active == Some(1),
            "{sig:?}"
        );
        let code = "Sub A()\n    MsgBox \"hi\", \nEnd Sub\n";
        let a = project(code);
        let (sig, _) = a.signature_help(0, code.find(", \n").unwrap() + 2).unwrap();
        assert!(
            sig.label.starts_with("Function MsgBox(") && sig.active == Some(1),
            "{sig:?}"
        );
        let code = "Sub A()\n    MsgBox \nEnd Sub\n";
        let a = project(code);
        let (sig, _) = a.signature_help(0, code.find(" \n").unwrap() + 1).unwrap();
        assert_eq!(sig.active, Some(0), "{sig:?}");
        assert!(a.signature_help(0, code.find(" \n").unwrap()).is_none());
    }

    #[test]
    fn definition_and_spellings() {
        let code = "Sub A()\n    B 1\nEnd Sub\n\nSub B(ByVal n As Long)\nEnd Sub\n";
        let a = project(code);
        let loc = a.definition(0, code.find("B 1").unwrap()).unwrap();
        assert_eq!(loc.offset, code.find("B(ByVal").unwrap());
        let s = a.spellings();
        assert_eq!(s.get("msgbox").map(String::as_str), Some("MsgBox"));
        assert_eq!(s.get("dim").map(String::as_str), Some("Dim"));
        assert_eq!(
            s.get("screenupdating").map(String::as_str),
            Some("ScreenUpdating")
        );
    }
}
