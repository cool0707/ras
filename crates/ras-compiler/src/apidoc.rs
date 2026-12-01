//! Looking up the API in the type definitions from the command line (`ras doc`, spec §14.15).
//!
//! The same information as the hover of the language server: the signature, the doc comment,
//! the spelling in VBA and whether the Excel stand-in has the member. An AI agent, which works
//! from the command line, can look up a member instead of guessing it.

use crate::model::*;
use crate::query::signature;
use crate::standin::{self, Availability};

/// One entry of the API.
#[derive(Clone, Debug)]
pub struct Entry {
    /// The qualified name in RAS (`Excel.Range.find`, `msgBox`).
    pub name: String,
    pub kind: EntryKind,
    /// The declaration in RAS syntax.
    pub signature: String,
    /// The spelling in VBA (`Range.Find`), when it differs from the RAS name.
    pub vba: Option<String>,
    /// The doc comment, in the display language.
    pub doc: Option<String>,
    /// Whether the Excel stand-in has it (members of the objects the stand-in models).
    pub standin: Option<Availability>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum EntryKind {
    Class,
    Interface,
    Enum,
    EnumMember,
    Method,
    Property,
    Function,
    Variable,
    Module,
}

impl EntryKind {
    pub fn key(self) -> &'static str {
        match self {
            EntryKind::Class => "class",
            EntryKind::Interface => "interface",
            EntryKind::Enum => "enum",
            EntryKind::EnumMember => "enum-member",
            EntryKind::Method => "method",
            EntryKind::Property => "property",
            EntryKind::Function => "function",
            EntryKind::Variable => "variable",
            EntryKind::Module => "module",
        }
    }
}

/// What a name resolves to.
#[derive(Clone, Copy, Debug)]
enum Found {
    Class(ClassId),
    Enum(EnumId),
    Module(ModuleId),
    Fn(FnId),
    Var(VarId),
    EnumMember(EnumId, usize),
    Field(ClassId, usize),
}

/// The namespaces searched for a name given without one, in this order.
const NAMESPACE_ORDER: &[&str] = &["Excel", "VBA", "Office", "MSForms", "Scripting"];

fn namespaces(prog: &Program) -> Vec<&str> {
    let mut v: Vec<&str> = NAMESPACE_ORDER
        .iter()
        .copied()
        .filter(|n| prog.namespaces.contains_key(*n))
        .collect();
    let mut rest: Vec<&str> = prog
        .namespaces
        .keys()
        .map(String::as_str)
        .filter(|n| !NAMESPACE_ORDER.contains(n))
        .collect();
    rest.sort_unstable();
    v.extend(rest);
    v
}

fn from_sym(sym: &Sym) -> Option<Found> {
    Some(match sym {
        Sym::Class(c) => Found::Class(*c),
        Sym::Enum(e) => Found::Enum(*e),
        Sym::Module(m) => Found::Module(*m),
        Sym::Fn(f) => Found::Fn(*f),
        Sym::Var(v) => Found::Var(*v),
        Sym::EnumMember(e, i) => Found::EnumMember(*e, *i),
        _ => return None,
    })
}

fn get_ci<'a>(map: &'a std::collections::HashMap<String, Sym>, name: &str) -> Option<&'a Sym> {
    map.get(name).or_else(|| {
        let mut keys: Vec<&String> = map
            .keys()
            .filter(|k| k.eq_ignore_ascii_case(name))
            .collect();
        keys.sort_unstable();
        keys.first().and_then(|k| map.get(*k))
    })
}

/// The first part of a qualified name: a namespace, a type, a global or a module. With `member`
/// (more parts follow) a type comes before a global of the same name (`Range.find` is of the
/// class, not of the function `range`); otherwise the name written in the same case does.
fn resolve_head(prog: &Program, name: &str, member: bool) -> Option<Found> {
    let is_type = |f: &Found| matches!(f, Found::Class(_) | Found::Enum(_) | Found::Module(_));
    let mut candidates: Vec<(bool, Found)> = Vec::new();
    let mut add = |map: &std::collections::HashMap<String, Sym>| {
        if let Some(f) = map.get(name).and_then(from_sym) {
            candidates.push((true, f));
        }
        if let Some(f) = get_ci(map, name).and_then(from_sym) {
            candidates.push((false, f));
        }
    };
    add(&prog.globals);
    for ns in namespaces(prog) {
        add(&prog.namespaces[ns]);
    }
    // The project's own classes and enums, and the modules (`path`, `json`, `src/report`).
    for (i, c) in prog.classes.iter().enumerate() {
        if c.kind != ClassKind::Host && c.name.eq_ignore_ascii_case(name) {
            candidates.push((c.name == name, Found::Class(i)));
        }
    }
    for (i, e) in prog.enums.iter().enumerate() {
        if !e.host && e.name.eq_ignore_ascii_case(name) {
            candidates.push((e.name == name, Found::Enum(i)));
        }
    }
    for (i, m) in prog.modules.iter().enumerate() {
        if m.kind != ModuleKind::TypeDef
            && (m.key.eq_ignore_ascii_case(name) || m.vba_name.eq_ignore_ascii_case(name))
        {
            candidates.push((m.key == name, Found::Module(i)));
        }
    }
    let rank = |(exact, f): &(bool, Found)| {
        if member {
            (!is_type(f), !*exact)
        } else {
            (!*exact, false)
        }
    };
    candidates.iter().min_by_key(|c| rank(c)).map(|c| c.1)
}

/// Member `name` of what `of` is.
fn resolve_member(prog: &Program, of: Found, name: &str) -> Option<Found> {
    match of {
        Found::Class(c) => {
            let mut seen = Vec::new();
            class_member(prog, c, name, &mut seen)
        }
        Found::Enum(e) => prog.enums[e]
            .members
            .iter()
            .position(|m| m.name.eq_ignore_ascii_case(name))
            .map(|i| Found::EnumMember(e, i)),
        Found::Module(m) => get_ci(&prog.modules[m].exports, name).and_then(from_sym),
        Found::Var(v) => match &prog.vars[v].ty {
            Type::Class(c, _) => resolve_member(prog, Found::Class(*c), name),
            _ => None,
        },
        _ => None,
    }
}

fn class_member(prog: &Program, c: ClassId, name: &str, seen: &mut Vec<ClassId>) -> Option<Found> {
    if seen.contains(&c) {
        return None;
    }
    seen.push(c);
    let d = &prog.classes[c];
    let matches =
        |f: &FnDef| f.name.eq_ignore_ascii_case(name) || f.vba_name().eq_ignore_ascii_case(name);
    // A getter before its setter, so a property is shown as read.
    let mut methods: Vec<FnId> = d
        .methods
        .iter()
        .copied()
        .filter(|&f| matches(&prog.fns[f]))
        .collect();
    methods.sort_by_key(|&f| !prog.fns[f].is_getter());
    if let Some(&f) = methods.first() {
        return Some(Found::Fn(f));
    }
    if let Some(i) = d.fields.iter().position(|fl| {
        fl.name.eq_ignore_ascii_case(name) || fl.vba_name().eq_ignore_ascii_case(name)
    }) {
        return Some(Found::Field(c, i));
    }
    for t in d.extends.iter().chain(&d.implements) {
        if let Type::Class(b, _) = t {
            if let Some(f) = class_member(prog, *b, name, seen) {
                return Some(f);
            }
        }
    }
    None
}

fn resolve(prog: &Program, query: &str) -> Option<Found> {
    let parts: Vec<&str> = query.split('.').map(str::trim).collect();
    if parts.iter().any(|p| p.is_empty()) {
        return None;
    }
    // `Excel.Range.find`: a namespace first.
    let (mut cur, rest) = match prog
        .namespaces
        .keys()
        .find(|k| k.eq_ignore_ascii_case(parts[0]))
    {
        Some(ns) if parts.len() > 1 => (
            get_ci(&prog.namespaces[ns], parts[1]).and_then(from_sym)?,
            &parts[2..],
        ),
        _ => (resolve_head(prog, parts[0], parts.len() > 1)?, &parts[1..]),
    };
    for p in rest {
        cur = resolve_member(prog, cur, p)?;
    }
    Some(cur)
}

fn kind_of_fn(d: &FnDef) -> EntryKind {
    if d.is_getter() || d.is_setter() || d.is_host_property() {
        EntryKind::Property
    } else {
        match d.kind {
            FnKind::Method { .. } | FnKind::Ctor { .. } | FnKind::Abstract { .. } => {
                EntryKind::Method
            }
            FnKind::Host { class: Some(_) } => EntryKind::Method,
            _ => EntryKind::Function,
        }
    }
}

/// The owner of a function, for its qualified name.
fn fn_owner(prog: &Program, d: &FnDef) -> Option<String> {
    match d.kind {
        FnKind::Method { class, .. }
        | FnKind::Ctor { class }
        | FnKind::Getter { class, .. }
        | FnKind::Setter { class, .. }
        | FnKind::Host { class: Some(class) } => Some(prog.class_display(class)),
        FnKind::Abstract { class } => Some(prog.class_display(class)),
        _ => {
            let m = &prog.modules[d.module];
            (m.kind != ModuleKind::TypeDef).then(|| m.key.clone())
        }
    }
}

fn entry(prog: &Program, f: Found) -> Entry {
    match f {
        Found::Class(c) => {
            let d = &prog.classes[c];
            let kind = if d.kind == ClassKind::Class {
                EntryKind::Class
            } else {
                EntryKind::Interface
            };
            Entry {
                name: prog.class_display(c),
                kind,
                signature: format!(
                    "{} {}",
                    if kind == EntryKind::Class {
                        "class"
                    } else {
                        "interface"
                    },
                    prog.class_display(c)
                ),
                vba: None,
                doc: d.doc.clone(),
                standin: None,
            }
        }
        Found::Enum(e) => {
            let d = &prog.enums[e];
            Entry {
                name: d.name.clone(),
                kind: EntryKind::Enum,
                signature: format!("enum {}", d.name),
                vba: None,
                doc: d.doc.clone(),
                standin: None,
            }
        }
        Found::EnumMember(e, i) => {
            let d = &prog.enums[e];
            let m = &d.members[i];
            Entry {
                name: format!("{}.{}", d.name, m.name),
                kind: EntryKind::EnumMember,
                signature: format!("{}.{} = {}", d.name, m.name, m.value),
                vba: None,
                doc: m.doc.clone(),
                standin: None,
            }
        }
        Found::Module(m) => {
            let d = &prog.modules[m];
            Entry {
                name: d.key.clone(),
                kind: EntryKind::Module,
                signature: format!("module \"{}\"", d.key),
                vba: Some(d.vba_name.clone()),
                doc: None,
                standin: None,
            }
        }
        Found::Fn(f) => {
            let d = &prog.fns[f];
            let owner = fn_owner(prog, d);
            let name = match &owner {
                Some(o) => format!("{o}.{}", d.name),
                None => d.name.clone(),
            };
            let vba = d.host_name.as_ref().map(|h| match d.kind {
                FnKind::Host { class: Some(c) } => format!("{}.{h}", prog.classes[c].name),
                _ => h.clone(),
            });
            Entry {
                name,
                kind: kind_of_fn(d),
                signature: signature(prog, f),
                vba,
                doc: d.doc.clone(),
                standin: standin::fn_availability(prog, f),
            }
        }
        Found::Field(c, i) => {
            let fl = &prog.classes[c].fields[i];
            Entry {
                name: format!("{}.{}", prog.class_display(c), fl.name),
                kind: EntryKind::Property,
                signature: format!(
                    "{}{}: {}",
                    if fl.readonly { "readonly " } else { "" },
                    fl.name,
                    prog.show(&fl.ty)
                ),
                vba: fl
                    .host_name
                    .as_ref()
                    .map(|_| format!("{}.{}", prog.classes[c].name, fl.emitted_name())),
                doc: fl.doc.clone(),
                standin: standin::field_availability(prog, c, i),
            }
        }
        Found::Var(v) => {
            let d = &prog.vars[v];
            Entry {
                name: d.name.clone(),
                kind: EntryKind::Variable,
                signature: format!(
                    "{} {}: {}",
                    if d.is_const { "const" } else { "let" },
                    d.name,
                    prog.show(&d.ty)
                ),
                vba: d.host_name.clone(),
                doc: d.doc.clone(),
                standin: None,
            }
        }
    }
}

/// The entry `query` names (`Range.find`, `Excel.Worksheet`, `msgBox`, `xlUp`, `path.join`).
pub fn lookup(prog: &Program, query: &str) -> Option<Entry> {
    resolve(prog, query).map(|f| entry(prog, f))
}

/// The members of what `query` names (a class, an interface, an enum or a module), sorted by
/// name; `None` when it names nothing that has members.
pub fn members(prog: &Program, query: &str) -> Option<Vec<Entry>> {
    let found = resolve(prog, query)?;
    let mut out: Vec<Entry> = match found {
        Found::Class(c) => class_members(prog, c),
        Found::Enum(e) => (0..prog.enums[e].members.len())
            .map(|i| entry(prog, Found::EnumMember(e, i)))
            .collect(),
        Found::Module(m) => prog.modules[m]
            .exports
            .values()
            .filter_map(from_sym)
            .map(|f| entry(prog, f))
            .collect(),
        Found::Var(v) => match &prog.vars[v].ty {
            Type::Class(c, _) => return members(prog, &prog.class_display(*c)),
            _ => return None,
        },
        _ => return None,
    };
    if !matches!(found, Found::Enum(_)) {
        out.sort_by_key(|a| a.name.to_lowercase());
    }
    Some(out)
}

/// The members of class `c` and of what it extends and implements (not sorted).
fn class_members(prog: &Program, c: ClassId) -> Vec<Entry> {
    let mut out = Vec::new();
    let mut names = std::collections::HashSet::new();
    let mut stack = vec![c];
    let mut seen = Vec::new();
    while let Some(c) = stack.pop() {
        if seen.contains(&c) {
            continue;
        }
        seen.push(c);
        let d = &prog.classes[c];
        let mut fns: Vec<FnId> = d.methods.clone();
        fns.sort_by_key(|&f| !prog.fns[f].is_getter());
        for f in fns {
            let fd = &prog.fns[f];
            if fd.name.is_empty()
                || fd.vis == ras_syntax::ast::Visibility::Private
                || matches!(fd.kind, FnKind::Ctor { .. })
                || !names.insert(fd.name.to_lowercase())
            {
                continue;
            }
            out.push(entry(prog, Found::Fn(f)));
        }
        for (i, fl) in d.fields.iter().enumerate() {
            if fl.vis == ras_syntax::ast::Visibility::Private
                || !names.insert(fl.name.to_lowercase())
            {
                continue;
            }
            out.push(entry(prog, Found::Field(c, i)));
        }
        for t in d.extends.iter().chain(&d.implements) {
            if let Type::Class(b, _) = t {
                stack.push(*b);
            }
        }
    }
    out
}

/// Names like `query` (for "did you mean"): types and members whose name contains the last part.
pub fn similar(prog: &Program, query: &str, limit: usize) -> Vec<String> {
    let parts: Vec<&str> = query.split('.').collect();
    let last = parts.last().copied().unwrap_or_default().to_lowercase();
    if last.is_empty() {
        return Vec::new();
    }
    // Members of the type the query names, when it names one.
    if parts.len() > 1 {
        let owner = parts[..parts.len() - 1].join(".");
        if let Some(ms) = members(prog, &owner) {
            let v: Vec<String> = ms
                .into_iter()
                .filter(|e| {
                    let n = e.name.rsplit('.').next().unwrap_or_default().to_lowercase();
                    n.contains(&last) || last.contains(&n) || distance(&n, &last) <= 2
                })
                .map(|e| e.name)
                .take(limit)
                .collect();
            if !v.is_empty() {
                return v;
            }
        }
    }
    let mut v: Vec<String> = Vec::new();
    for ns in namespaces(prog) {
        for (k, s) in &prog.namespaces[ns] {
            if k.to_lowercase().contains(&last) && matches!(s, Sym::Class(_) | Sym::Enum(_)) {
                v.push(format!("{ns}.{k}"));
            }
        }
    }
    for (k, s) in &prog.globals {
        if k.to_lowercase().contains(&last) && matches!(s, Sym::Fn(_) | Sym::Var(_)) {
            v.push(k.clone());
        }
    }
    v.sort_by_key(|n| (n.len(), n.clone()));
    v.truncate(limit);
    v
}

/// The edit distance of two names.
fn distance(a: &str, b: &str) -> usize {
    let b: Vec<char> = b.chars().collect();
    let mut row: Vec<usize> = (0..=b.len()).collect();
    for (i, ca) in a.chars().enumerate() {
        let mut prev = row[0];
        row[0] = i + 1;
        for (j, &cb) in b.iter().enumerate() {
            let cur = row[j + 1];
            row[j + 1] = (prev + usize::from(ca != cb)).min(row[j] + 1).min(cur + 1);
            prev = cur;
        }
    }
    row[b.len()]
}

/// The members of every object the Excel stand-in models, with whether it has each (the list of
/// `ras doc --stand-in`, published in the reference). The functions of VBA come last.
pub fn standin_table(prog: &Program) -> Vec<(String, Vec<Entry>)> {
    let mut classes: Vec<ClassId> = (0..prog.classes.len())
        .filter(|&c| standin::models_class(prog, c))
        .collect();
    classes.sort_by_key(|&c| prog.class_display(c));
    let mut out: Vec<(String, Vec<Entry>)> = classes
        .into_iter()
        .filter_map(|c| {
            let name = prog.class_display(c);
            let mut ms: Vec<Entry> = class_members(prog, c);
            ms.sort_by_key(|a| a.name.to_lowercase());
            let ms: Vec<Entry> = ms.into_iter().filter(|e| e.standin.is_some()).collect();
            (!ms.is_empty()).then_some((name, ms))
        })
        .collect();
    // The global functions and properties: of `Application` (excel.d) and of VBA (vba.d).
    for (key, title) in [("excel.d", "Excel (global)"), ("vba.d", "VBA")] {
        let mut v: Vec<Entry> = prog
            .fns
            .iter()
            .enumerate()
            .filter(|(_, d)| {
                matches!(d.kind, FnKind::Host { class: None })
                    && prog.modules[d.module].key == key
                    && !d.name.is_empty()
            })
            .map(|(f, _)| entry(prog, Found::Fn(f)))
            .filter(|e| e.standin.is_some())
            .collect();
        v.sort_by_key(|a| a.name.to_lowercase());
        v.dedup_by(|a, b| a.name.eq_ignore_ascii_case(&b.name));
        if !v.is_empty() {
            out.push((title.to_string(), v));
        }
    }
    out
}
