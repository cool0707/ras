//! Conversion of VBA to RAS, used by `ras form pull` to turn the code of a
//! form made in the VBE into a RAS code-behind (`forms/<Name>.ras`, spec §14.11.6),
//! and by the sync to take over the hand-written standard modules and document
//! modules of a workbook (`src/<Name>.ras`, spec §14.7.1).
//!
//! The conversion is syntactic: VBA is parsed into a small tree and printed as RAS.
//! Host names are written as RAS spells them (`MsgBox` → `msgBox`, `.Text` → `.text`),
//! controls of the form become `this.<control>`, event procedures (`btnOK_Click`,
//! `Worksheet_Change`) become `@on("btnOK.Click")` / `@on("Sheet1.Change")` handlers.
//! What has no RAS counterpart (`GoTo`, `ReDim`, `Resume Next` in a handler,
//! user-defined types …) is kept as a `// TODO(VBA):`
//! comment with the original line and reported, so that nothing is lost silently.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use crate::config::{Config, FormDecl};
use crate::model::{Program, Sym};
use crate::names;
use crate::vbatext;

mod ast;
mod emit;
mod lex;
mod parse;
mod restructure;

use ast::*;
use emit::*;
use lex::*;
use parse::*;
use restructure::*;

/// Result of a conversion.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Converted {
    /// The RAS source (LF line ends).
    pub text: String,
    /// What could not be converted: (1-based line in `text`, message).
    pub todos: Vec<(usize, String)>,
    /// The procedures kept as VBA (`` vba`…` `` blocks, spec §14.7.4).
    pub raw: Vec<String>,
    /// The procedures converted to RAS: (first line, last line in `text`, 1-based; name in the VBA).
    pub procs: Vec<(usize, usize, String)>,
    /// [`convert_running`] only: what could not be converted inside a procedure that was
    /// converted all the same.
    pub stubs: Vec<Stub>,
    /// For each line of `text`, the line of the VBA it was converted from (1-based; 0 for a
    /// line of no line of the VBA, such as an `import`): what maps the converted file back
    /// to the VBA (the debug run of VBA, spec §14.10.12).
    pub lines: Vec<usize>,
}

/// A statement of the VBA that [`convert_running`] could not convert: the converted procedure
/// raises an error where it stood (or, with `raises` false, differs from the VBA in what
/// `reason` says).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Stub {
    /// 1-based line in the converted text (the comment above the statement).
    pub line: usize,
    /// Why it could not be converted.
    pub reason: String,
    /// The statement in the VBA (its first line).
    pub source: String,
    /// Whether running it raises an error.
    pub raises: bool,
}

/// Converts the code of a form (its code pane, without `Attribute` lines) to a RAS code-behind.
pub fn convert_form(vba: &str, form: &FormDecl) -> Converted {
    convert(vba, &Target::Form(form), &[])
}

/// What a module of VBA becomes in RAS.
#[derive(Clone, Copy, Debug)]
pub enum Target<'a> {
    /// The code-behind of a form (`forms/<Name>.ras`).
    Form(&'a FormDecl),
    /// A module of `src/`, from a standard module.
    Standard,
    /// The file of a sheet or of `ThisWorkbook` (`objects/<CodeName>.ras`, spec §12.2), from
    /// the hand-written code of that document module: the sheet with this code name, or
    /// `ThisWorkbook` (`workbook`). Its event procedures become `@on` handlers
    /// (`Worksheet.Change`; `CommandButton1.Click` for a control on the sheet); `Me` and its own
    /// members used without a qualifier (`Range`, `Me.Cells`, a control) become `this.…`.
    Document {
        code_name: &'a str,
        workbook: bool,
        controls: &'a [crate::config::FormControl],
    },
    /// A class of `src/<Name>.ras`, from the class module `name`: its variables are the
    /// fields, its procedures the methods and accessors, `Class_Initialize` the constructor.
    Class { name: &'a str },
}

/// Another module converted with this one, whose public names the converted code may use:
/// they are imported from the RAS module it becomes.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Peer {
    /// Name of the VBA module (for a document module, its code name).
    pub vba_name: String,
    /// Key of the RAS module it becomes: its path in `src/` without `.ras` (`Module1`).
    pub key: String,
    /// A sheet or `ThisWorkbook`: its public procedures stay members of the sheet
    /// (`Sheet1.Foo`), which every module can refer to without an import (spec §12.2).
    pub document: bool,
    /// Its public names: VBA name and RAS name, and whether it is a function.
    pub names: Vec<PublicName>,
    /// A form: its public procedures are members of the form (`frmInput.Foo`), and its name
    /// is a type (`New frmInput`).
    pub form: bool,
    /// The names its VBA writes, as it spells them ([`spellings`]): the VBA editor spells a
    /// name one way in the whole project, and a name the conversion makes up (`result`) is
    /// spelled that way too.
    pub spellings: Vec<String>,
}

/// A public name of a [`Peer`].
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct PublicName {
    pub vba: String,
    pub ras: String,
    pub is_function: bool,
    /// The members of an enum, or the public members of a class, as they are declared.
    pub members: Vec<String>,
    /// A `Property`: read and assigned like a variable.
    pub property: bool,
    /// A class (the class module itself).
    pub class: bool,
    /// A `Type` (a `struct`).
    pub structure: bool,
}

/// Converts a module of VBA (its code pane, without `Attribute` lines). Names that the
/// `peers` make public are imported from them.
pub fn convert(vba: &str, target: &Target, peers: &[Peer]) -> Converted {
    convert_with(vba, target, peers, None, false, &[])
}

/// The module (its key in `src/`) that [`convert_running`] imports `vbaDebugPrint` from:
/// `Debug.Print` as VBA writes it. Its text is [`PRINT_MODULE_TEXT`].
pub const PRINT_MODULE: &str = "RasVbaPrint";

/// The module [`PRINT_MODULE`]: the numbers with the space of their sign before them and a
/// space after, dates with a space after, `,` and `Tab` to the next column of 14 characters,
/// `Spc(n)`, `Tab(n)` (the next line when the line is past it), and a line that a `;` or `,`
/// at its end leaves to the next `Debug.Print` (as Excel 2021 writes them).
pub const PRINT_MODULE_TEXT: &str = r#"// `Debug.Print` of the VBA run as it is (`ras run --vba`): what VBA writes.
// (Names of their own: VBA's names are one namespace, whatever their case.)

let rvpPending: string = "";

function rvpItem(rvpValue: any): string {
    const rvpType: string = typeName(rvpValue);
    if (rvpType == "Range") {
        return rvpItem(rvpValue.value);
    }
    if (rvpType == "Byte" || rvpType == "Integer" || rvpType == "Long" || rvpType == "LongLong" || rvpType == "Single" || rvpType == "Double" || rvpType == "Currency" || rvpType == "Decimal") {
        const rvpText: string = cStr(rvpValue);
        return left(rvpText, 1) == "-" ? `${rvpText} ` : ` ${rvpText} `;
    }
    if (rvpType == "Date") {
        return `${cStr(rvpValue)} `;
    }
    if (rvpType == "Error") {
        return replace(`${rvpValue}`, "Error", "エラー");
    }
    if (rvpType == "Boolean") {
        return cStr(rvpValue);
    }
    if (rvpType == "Null") {
        return "Null";
    }
    if (rvpType == "Empty") {
        return "";
    }
    return `${rvpValue}`;
}

/** `Option Compare Text`: strings compared as text (`StrComp(…, vbTextCompare)`), anything else as it is. */
export function vbaTextCompare(rvpA: any, rvpB: any): int {
    if (typeof rvpA == "String" && typeof rvpB == "String") {
        return strComp(rvpA, rvpB, vbTextCompare);
    }
    if (rvpA == rvpB) {
        return 0;
    }
    return rvpA < rvpB ? -1 : 1;
}

/** A value joined with `&`: what VBA's `&` makes of it. */
export function vbaText(rvpValue: any): string {
    if (typeof rvpValue == "Boolean") {
        return cStr(rvpValue);
    }
    if (isNull(rvpValue)) {
        return "";
    }
    // (`Err`: its default member, `Number`.)
    if (typeName(rvpValue) == "ErrObject") {
        return cStr(rvpValue.number);
    }
    return `${rvpValue}`;
}

/** `Error(n)`: the message of the error `n`, as VBA has it. */
export function vbaError(rvpNumber: any): string {
    try {
        err.raise(cLng(rvpNumber));
    } catch (rvpError) {
        return rvpError.description;
    }
    return "";
}

/** `Like` under `Option Compare Text`: without case, width and kana. */
export function vbaLikeText(rvpText: any, rvpPattern: any): boolean {
    return like(vbaTextFold(cStr(rvpText)), vbaTextFold(cStr(rvpPattern)));
}

/** A string as text comparison sees it: katakana, narrow, lower case. */
function vbaTextFold(rvpText: string): string {
    return lCase(strConv(strConv(rvpText, vbKatakana), vbNarrow));
}

/** The items (`rvpKinds`: `v` a value, `s` `Spc(n)`, `t` `Tab(n)`, `,` the next column). */
export function vbaDebugPrint(rvpItems: any[], rvpKinds: string, rvpNewline: boolean) {
    let rvpLine: string = rvpPending;
    for (let rvpI = 0; rvpI < rvpItems.length; rvpI++) {
        const rvpKind: string = mid(rvpKinds, rvpI + 1, 1);
        if (rvpKind == "v") {
            rvpLine = rvpLine + rvpItem(rvpItems[rvpI]);
        } else if (rvpKind == "s") {
            rvpLine = rvpLine + space(rvpItems[rvpI]);
        } else if (rvpKind == "t") {
            const rvpColumn: int = rvpItems[rvpI] < 1 ? 1 : rvpItems[rvpI];
            if (len(rvpLine) > rvpColumn - 1) {
                debug.print(rvpLine);
                rvpLine = "";
            }
            rvpLine = rvpLine + space(rvpColumn - 1 - len(rvpLine));
        } else {
            rvpLine = rvpLine + space(14 - (len(rvpLine) % 14));
        }
    }
    if (rvpNewline) {
        debug.print(rvpLine);
        rvpPending = "";
    } else {
        rvpPending = rvpLine;
    }
}
"#;

/// [`convert_keeping`] for running the VBA of a workbook as it is, without anyone correcting
/// the result (spec §14.10.12): a statement that cannot be converted becomes a statement that
/// raises an error when it is reached, and the rest of its procedure is converted
/// ([`Converted::stubs`]). A procedure named in `keep` stays VBA (calling it raises an error);
/// one that cannot stay VBA (of a class, a `Property`) gets a body that raises an error.
/// `implicit`: names (of a module without `Option Explicit`) that the procedures use without
/// declaring them; each procedure that writes one declares it, as VBA does.
pub fn convert_running(
    vba: &str,
    target: &Target,
    peers: &[Peer],
    keep: &[String],
    implicit: &[String],
) -> Converted {
    convert_with(vba, target, peers, Some(keep), true, implicit)
}

/// [`convert`] for the take-over of a workbook's VBA (spec §14.7.4): what RAS cannot express
/// stays VBA instead of a `// TODO(VBA):` comment — a `Declare`, a region in `#If … #End If`,
/// and the whole procedure that holds such a statement or that is named in `keep` (one whose
/// conversion did not compile), each as a `` vba`…` `` block with a `declare function` for
/// the code that calls it.
pub fn convert_keeping(vba: &str, target: &Target, peers: &[Peer], keep: &[String]) -> Converted {
    convert_with(vba, target, peers, Some(keep), false, &[])
}

fn convert_with(
    vba: &str,
    target: &Target,
    peers: &[Peer],
    keep: Option<&[String]>,
    run: bool,
    implicit: &[String],
) -> Converted {
    if vba.trim().is_empty() {
        return Converted::default();
    }
    let host = HostIndex::new();
    // Run as it is: conditional compilation is decided as Excel for Windows decides it.
    let decided;
    let vba = if run {
        decided = conditional(vba);
        decided.as_str()
    } else {
        vba
    };
    let lines = logical_lines(vba);
    let mut parser = Parser::new(&lines);
    parser.run = run;
    let items = parser.module();
    let mut em = Emitter::new(&host, *target, peers, &lines);
    em.fallback = keep.is_some();
    em.run = run;
    em.implicit = implicit.iter().map(|n| n.to_lowercase()).collect();
    em.compare_text = run
        && lines.iter().any(|l| {
            matches!(l.toks.as_slice(), [a, b, c]
                if a.is_kw("Option") && b.is_kw("Compare") && c.is_kw("Text"))
        });
    em.keep = keep
        .unwrap_or_default()
        .iter()
        .map(|n| n.to_lowercase())
        .collect();
    em.with_events = parser.with_events;
    em.module(&items);
    em.finish()
}

/// Whether a module of VBA says `Option Explicit` (without it, VBA takes a name it does not
/// know for a variable).
pub fn option_explicit(vba: &str) -> bool {
    logical_lines(vba)
        .iter()
        .any(|l| matches!(l.toks.as_slice(), [a, b] if a.is_kw("Option") && b.is_kw("Explicit")))
}

/// The names a module of VBA writes, each once, as it spells them (for a [`Peer`]).
pub fn spellings(vba: &str) -> Vec<String> {
    let mut seen = HashSet::new();
    let mut out = Vec::new();
    for line in logical_lines(vba) {
        for t in line.toks {
            if let Tok::Word(w, _) = t {
                if seen.insert(w.clone()) {
                    out.push(w);
                }
            }
        }
    }
    out
}

/// The public names of a module of VBA, as [`convert`] names them in RAS (for a [`Peer`]).
/// Event procedures of a document module are not public names.
pub fn public_names(vba: &str, target: &Target) -> Vec<PublicName> {
    let host = HostIndex::new();
    let lines = logical_lines(vba);
    let mut parser = Parser::new(&lines);
    let items = parser.module();
    let mut em = Emitter::new(&host, *target, &[], &lines);
    em.with_events = parser.with_events;
    let mut out: Vec<PublicName> = Vec::new();
    let name = |vba: &str, ras: String| PublicName {
        vba: vba.to_string(),
        ras,
        is_function: false,
        members: Vec::new(),
        property: false,
        class: false,
        structure: false,
    };
    for item in &items {
        match item {
            Item::Proc(p) if em.event_of(&p.name).is_none() && !is_private(p.vis.as_deref()) => {
                let property = matches!(p.kind.as_str(), "Get" | "Let" | "Set");
                let is_function = p.kind == "Function" || p.kind == "Get";
                // The `Get` and the `Let` of a property are one name.
                match out.iter_mut().find(|n| n.vba.eq_ignore_ascii_case(&p.name)) {
                    Some(n) => n.is_function |= is_function,
                    None => out.push(PublicName {
                        is_function,
                        property,
                        ..name(&p.name, Emitter::user_ident(&p.name))
                    }),
                }
            }
            Item::Stmt(
                s @ Stmt {
                    kind: StmtKind::Dim { vars, .. } | StmtKind::Const(vars),
                    ..
                },
            ) if is_public_decl(&lines[s.line]) => {
                for v in vars {
                    out.push(name(&v.name, Emitter::user_ident(&v.name)));
                }
            }
            Item::Enum {
                name: enum_name,
                public: true,
                members,
                ..
            } => out.push(PublicName {
                members: members.iter().map(|(m, _, _)| m.clone()).collect(),
                ..name(enum_name, enum_name.clone())
            }),
            // (One kept as VBA is no name of RAS.)
            Item::Type {
                name: type_name,
                public: true,
                fields,
                ..
            } if matches!(target, Target::Standard)
                && !fields.iter().any(|(v, _)| fixed_array(v)) =>
            {
                out.push(PublicName {
                    structure: true,
                    ..name(type_name, type_name.clone())
                })
            }
            _ => {}
        }
    }
    // A class module is one name, the class; its public enums are names of the file too.
    if let Target::Class { name: class } = target {
        let (enums, members): (Vec<PublicName>, Vec<PublicName>) =
            out.into_iter().partition(|n| !n.members.is_empty());
        // (A function is noted with `()`: read without arguments, it is still a call.)
        let mut names = vec![PublicName {
            members: members
                .into_iter()
                .map(|n| {
                    if n.is_function && !n.property {
                        format!("{}()", n.ras)
                    } else {
                        n.ras
                    }
                })
                .collect(),
            class: true,
            ..name(class, class.to_string())
        }];
        names.extend(enums);
        return names;
    }
    out
}
/// The type definitions of the public names of a standard module of VBA that RAS does not
/// manage (`vba/<module>.bas`), for `import { … } from "vba:<module>"` (spec §14.7): a
/// `declare function` for each `Sub` / `Function`, a `declare const` / `declare let` for each
/// `Public` constant / variable, and its public enums. `Property` procedures, `Type`s and
/// `Declare` statements are left out. A name that is a keyword of RAS gets a `_` (see
/// [`vba_name_of`]). `vba` may start with the module's `Attribute` lines.
pub fn declarations(vba: &str) -> String {
    let code: String = vba
        .replace("\r\n", "\n")
        .lines()
        .filter(|l| !l.starts_with("Attribute ") && !l.starts_with("VERSION "))
        .map(|l| format!("{l}\n"))
        .collect();
    let host = HostIndex::new();
    let lines = logical_lines(&code);
    let mut parser = Parser::new(&lines);
    let items = parser.module();
    let mut em = Emitter::new(&host, Target::Standard, &[], &lines);
    // The declarations must match the procedures exactly (a `ByRef … As Integer`).
    em.exact_integer = true;
    for item in &items {
        if let Item::Enum { name, .. } = item {
            em.enums.insert(name.to_lowercase(), name.clone());
        }
    }
    for item in &items {
        match item {
            Item::Proc(p)
                if matches!(p.kind.as_str(), "Sub" | "Function")
                    && !is_private(p.vis.as_deref()) =>
            {
                em.declare_line(p);
            }
            Item::Stmt(
                s @ Stmt {
                    kind: StmtKind::Dim { vars, .. } | StmtKind::Const(vars),
                    ..
                },
            ) if is_public_decl(&lines[s.line]) => {
                let keyword = if matches!(s.kind, StmtKind::Const(_)) {
                    "const"
                } else {
                    "let"
                };
                for v in vars {
                    let ty = match (&v.ty, &v.value) {
                        (None, Some(Expr::Str(_))) if v.suffix.is_none() => "string".to_string(),
                        (None, Some(Expr::Bool(_))) if v.suffix.is_none() => "boolean".to_string(),
                        (None, Some(Expr::Num(n, _))) if v.suffix.is_none() => {
                            if n.contains(['.', 'e', 'E', '#', '!']) {
                                "double".to_string()
                            } else {
                                "int".to_string()
                            }
                        }
                        _ => em.ras_type(v.ty.as_ref(), v.suffix, v.dims.is_some()),
                    };
                    let name = Emitter::user_ident(&v.name);
                    // The value of a constant, for the debug run (spec §14.10).
                    let value = match &v.value {
                        Some(e) if keyword == "const" => const_literal(e),
                        _ => None,
                    }
                    .map(|v| format!(" = {v}"))
                    .unwrap_or_default();
                    if em.declared.insert(name.to_lowercase()) {
                        em.line(format!("export declare {keyword} {name}: {ty}{value};"));
                    }
                }
            }
            Item::Enum {
                name,
                public: true,
                members,
                ..
            } => {
                // Only members whose values are numbers (or follow the one before).
                let mut body = Vec::new();
                for (m, value, _) in members {
                    match value {
                        None => body.push(m.clone()),
                        Some(Expr::Num(n, _)) => body.push(format!("{m} = {n}")),
                        Some(Expr::Unary("-", v)) if matches!(**v, Expr::Num(..)) => {
                            let Expr::Num(n, _) = &**v else {
                                unreachable!()
                            };
                            body.push(format!("{m} = -{n}"))
                        }
                        Some(_) => {
                            body.clear();
                            break;
                        }
                    }
                }
                if !body.is_empty() {
                    em.line(format!("export enum {name} {{ {} }}", body.join(", ")));
                }
            }
            _ => {}
        }
    }
    let mut out = em.out.join("\n");
    out.push('\n');
    out
}

/// A literal constant of VBA as RAS writes it (`"a""b"` → `"a\"b"`, `1#` → `1.0`).
fn const_literal(e: &Expr) -> Option<String> {
    match e {
        Expr::Str(s) => Some(format!(
            "\"{}\"",
            s.replace('\\', "\\\\").replace('"', "\\\"")
        )),
        Expr::Bool(b) => Some(b.to_string()),
        Expr::Num(n, _) => {
            let digits = n.trim_end_matches(['#', '!', '@', '&', '%', '^']);
            let v: f64 = digits.parse().ok()?;
            if digits.contains(['.', 'e', 'E']) || n.ends_with(['#', '!', '@']) {
                Some(format!("{v:?}"))
            } else {
                Some(digits.to_string())
            }
        }
        Expr::Unary("-", v) => const_literal(v).map(|v| format!("-{v}")),
        _ => None,
    }
}

/// The VBA name of a name that [`declarations`] declares (`Next_` → `Next`).
pub fn vba_name_of(ras: &str) -> String {
    match ras.strip_suffix('_') {
        Some(base) if Emitter::user_ident(base) == ras => base.to_string(),
        _ => ras.to_string(),
    }
}

fn is_private(vis: Option<&str>) -> bool {
    vis.is_some_and(|v| v.eq_ignore_ascii_case("private") || v.eq_ignore_ascii_case("friend"))
}

/// A module-level `Public` / `Global` declaration.
fn is_public_decl(line: &Line) -> bool {
    line.toks
        .first()
        .is_some_and(|t| t.is_kw("Public") || t.is_kw("Global"))
}

// ---------------------------------------------------------------------------------------------
// Host names

/// The names of the bundled type definitions, from an analysed empty program.
struct HostIndex {
    /// Lower-cased name → (RAS name, is a function, number of required parameters).
    globals: HashMap<String, (String, bool, usize)>,
    /// Lower-cased class name → qualified RAS type (`Excel.Range`, `MSForms.TextBox`).
    classes: HashMap<String, String>,
    /// Members of `Excel.Worksheet` and `Excel.Workbook`: lower-cased VBA name → (RAS name, is a method).
    worksheet: HashMap<String, (String, bool)>,
    workbook: HashMap<String, (String, bool)>,
    /// Members of `MSForms.UserForm`.
    userform: HashMap<String, (String, bool)>,
}

impl HostIndex {
    fn new() -> HostIndex {
        let prog: Program = crate::analyze(Vec::new(), Config::default(), Default::default());
        let mut globals = HashMap::new();
        for (name, sym) in &prog.globals {
            let entry = match sym {
                Sym::Fn(f) => (name.clone(), true, prog.fns[*f].required_params()),
                _ => (name.clone(), false, 0),
            };
            globals.insert(name.to_lowercase(), entry);
        }
        let mut classes = HashMap::new();
        // Earlier namespaces win: `MSForms.Label`, not a later `Label`.
        for ns in [
            "MSForms",
            "Excel",
            "VBA",
            "Office",
            "Scripting",
            "VBScript",
            "ADODB",
        ] {
            let Some(members) = prog.namespaces.get(ns) else {
                continue;
            };
            for (name, sym) in members {
                if matches!(sym, Sym::Class(_) | Sym::Enum(_)) {
                    classes
                        .entry(name.to_lowercase())
                        .or_insert_with(|| format!("{ns}.{name}"));
                }
            }
        }
        let members = |namespace: &str, class: &str| {
            let mut out = HashMap::new();
            let Some(Sym::Class(id)) = prog.namespaces.get(namespace).and_then(|ns| ns.get(class))
            else {
                return out;
            };
            let def = &prog.classes[*id];
            for f in &def.fields {
                out.insert(f.vba_name().to_lowercase(), (f.name.clone(), false));
            }
            for &m in &def.methods {
                let f = &prog.fns[m];
                out.entry(f.vba_name().to_lowercase())
                    .or_insert_with(|| (f.name.clone(), true));
            }
            out
        };
        let (worksheet, workbook) = (members("Excel", "Worksheet"), members("Excel", "Workbook"));
        let userform = members("MSForms", "UserForm");
        HostIndex {
            globals,
            classes,
            worksheet,
            workbook,
            userform,
        }
    }
}
