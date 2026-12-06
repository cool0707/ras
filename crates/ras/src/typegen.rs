//! `ras typegen` (spec §15.3): the type definitions (`.d.ras`) of a COM type library, in the
//! form of the bundled ones — a `declare namespace` named after the library, with its enums and
//! its interfaces (properties and methods spelled as in the library), and the coclasses as
//! interfaces with their ProgID (`@progId`), which `new` and `createObject` use.

use std::cell::RefCell;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::fmt::Write as _;

use crate::typelib::*;

/// The GUIDs of `IUnknown` and `IDispatch`: the base of interfaces that have no other.
const IUNKNOWN: &str = "{00000000-0000-0000-C000-000000000046}";
const IDISPATCH: &str = "{00020400-0000-0000-C000-000000000046}";

/// What the project declares already, besides what `ras typegen` writes: from the bundled type
/// definitions and the project's other `types/*.d.ras`.
#[derive(Default)]
pub struct Declared {
    /// Enum members (lowercase name → where): enum members are global names.
    pub members: HashMap<String, String>,
    /// Types of the library's namespace (lowercase): `ADODB.Stream` comes with RAS.
    pub types: HashSet<String>,
}

/// The text of the `.d.ras` of `lib`. `source` names the file it was read from (for the header).
/// What `declared` has already — an enum member of that name, or of a name an earlier enum of
/// the library used (Word has many `emptyenum`), a type of that name — is left out with a
/// comment.
pub fn generate(lib: &TypeLib, source: &str, declared: &Declared) -> String {
    let g = Gen {
        lib,
        taken: &declared.members,
        seen: RefCell::default(),
    };
    let declared_type = |out: &mut String, kind: &str, t: &TypeInfo| {
        let taken = declared.types.contains(&ident(&t.name).to_lowercase());
        if taken {
            let _ = writeln!(out, "    // (declared already) {kind} {}", ident(&t.name));
        }
        taken
    };
    let mut out = String::new();
    let _ = writeln!(
        out,
        "// The type definitions of the type library {} (`ras typegen`).",
        lib.name
    );
    let _ = writeln!(
        out,
        "// Generated from {source}; regenerate it rather than editing it."
    );
    if let Some(guid) = lib.guid {
        let _ = writeln!(
            out,
            "// LIBID {guid}, version {}.{}",
            lib.version.0, lib.version.1
        );
    }
    let _ = writeln!(
        out,
        "// The generated VBA uses late binding: variables are `Object`, enums are numbers, and the"
    );
    let _ = writeln!(
        out,
        "// classes are created with `CreateObject` (spec §15.3)."
    );
    out.push('\n');
    if let Some(doc) = &lib.doc {
        doc_comment(&mut out, "", std::slice::from_ref(doc));
    }
    let _ = writeln!(out, "declare namespace {} {{", ident(&lib.name));
    let mut first = true;
    let mut sep = |out: &mut String| {
        if !first {
            out.push('\n');
        }
        first = false;
    };
    for t in lib.types.iter().filter(|t| t.kind == TypeKind::Enum) {
        sep(&mut out);
        if !declared_type(&mut out, "enum", t) {
            g.enumeration(&mut out, t);
        }
    }
    for t in lib.types.iter().filter(|t| {
        matches!(t.kind, TypeKind::Interface | TypeKind::Dispatch)
            && t.flags & TYPEFLAG_FRESTRICTED == 0
    }) {
        sep(&mut out);
        if !declared_type(&mut out, "interface", t) {
            g.interface(&mut out, t);
        }
    }
    for t in lib.types.iter().filter(|t| t.kind == TypeKind::CoClass) {
        sep(&mut out);
        if !declared_type(&mut out, "interface", t) {
            g.coclass(&mut out, t);
        }
    }
    out.push_str("}\n");
    out
}

struct Gen<'a> {
    lib: &'a TypeLib,
    taken: &'a HashMap<String, String>,
    /// The enum members written so far (lowercase name → its enum).
    seen: RefCell<HashMap<String, String>>,
}

/// A name usable as an identifier of RAS.
fn ident(name: &str) -> String {
    let mut s: String = name
        .chars()
        .map(|c| {
            if c.is_alphanumeric() || c == '_' {
                c
            } else {
                '_'
            }
        })
        .collect();
    if s.is_empty() || s.starts_with(|c: char| c.is_ascii_digit()) {
        s.insert(0, '_');
    }
    s
}

fn param_ident(name: &str, index: usize) -> String {
    if name.is_empty() {
        return format!("arg{}", index + 1);
    }
    let s = ident(name);
    if ras_compiler::names::is_ras_keyword(&s) {
        format!("{s}_")
    } else {
        s
    }
}

fn doc_comment(out: &mut String, indent: &str, lines: &[String]) {
    let lines: Vec<String> = lines
        .iter()
        .flat_map(|l| {
            l.lines()
                .map(|s| s.trim().replace("*/", "* /"))
                .collect::<Vec<_>>()
        })
        .filter(|l| !l.is_empty())
        .collect();
    match lines.as_slice() {
        [] => {}
        [one] => {
            let _ = writeln!(out, "{indent}/** {one} */");
        }
        many => {
            let _ = writeln!(out, "{indent}/**");
            for l in many {
                let _ = writeln!(out, "{indent} * {l}");
            }
            let _ = writeln!(out, "{indent} */");
        }
    }
}

fn literal(v: &Value) -> Option<String> {
    Some(match v {
        Value::Int(n) => n.to_string(),
        Value::Float(f) => {
            if f.fract() == 0.0 && f.abs() < 1e15 {
                format!("{f:.1}")
            } else {
                f.to_string()
            }
        }
        Value::Bool(b) => b.to_string(),
        Value::Str(s) => format!("{s:?}"),
        Value::Other(_) => return None,
    })
}

impl Gen<'_> {
    /// The RAS type of a type of the library.
    fn ty(&self, t: &TypeDesc) -> String {
        match t {
            TypeDesc::Base(vt) => match *vt {
                VT_I2 | VT_I1 => "short",
                VT_I4 | VT_INT | VT_ERROR | VT_UI2 | VT_UI4 | VT_UINT => "int",
                VT_UI1 => "byte",
                VT_R4 => "float",
                VT_R8 => "double",
                VT_CY => "currency",
                VT_DATE => "date",
                VT_BSTR | VT_LPSTR | VT_LPWSTR => "string",
                VT_BOOL => "boolean",
                VT_DISPATCH | VT_UNKNOWN => "object",
                VT_DECIMAL => "decimal",
                VT_VOID | VT_HRESULT => "void",
                _ => "any",
            }
            .to_string(),
            TypeDesc::Ptr(inner) => match self.ty(inner).as_str() {
                "void" => "any".into(),
                t => t.into(),
            },
            TypeDesc::Array(inner) => {
                let e = self.ty(inner);
                if e == "void" {
                    "any[]".into()
                } else {
                    format!("{e}[]")
                }
            }
            TypeDesc::Local(i) => match self.lib.types.get(*i) {
                Some(t) => match t.kind {
                    TypeKind::Enum
                    | TypeKind::Interface
                    | TypeKind::Dispatch
                    | TypeKind::CoClass => {
                        if t.flags & TYPEFLAG_FRESTRICTED != 0 {
                            "object".into()
                        } else {
                            ident(&t.name)
                        }
                    }
                    TypeKind::Alias => match t.impls.first() {
                        Some(a) if a.ty != TypeDesc::Local(*i) => self.ty(&a.ty),
                        _ => "any".into(),
                    },
                    // Structures and unions cannot be late-bound.
                    _ => "any".into(),
                },
                None => "any".into(),
            },
            TypeDesc::Imported(guid) => {
                let g = guid.map(|g| g.to_string()).unwrap_or_default();
                if g == IUNKNOWN || g == IDISPATCH {
                    "object".into()
                } else {
                    // A type of another library (stdole's IPictureDisp, …): its kind is not known here.
                    "any".into()
                }
            }
        }
    }

    fn enumeration(&self, out: &mut String, t: &TypeInfo) {
        doc_comment(out, "    ", &t.doc.iter().cloned().collect::<Vec<_>>());
        let _ = writeln!(out, "    enum {} {{", ident(&t.name));
        let mut members = Vec::new();
        for v in &t.vars {
            let Some(Value::Int(n)) = v.value else {
                continue;
            };
            let name = ident(&v.name);
            let lower = name.to_lowercase();
            let earlier = self.taken.get(&lower).cloned().or_else(|| {
                self.seen
                    .borrow()
                    .get(&lower)
                    .map(|e| format!("{}.{e}", self.lib.name))
            });
            match earlier {
                Some(at) => members.push(Err(format!("{name} = {n}: {at}"))),
                None => {
                    self.seen.borrow_mut().insert(lower, t.name.clone());
                    members.push(Ok((v, name, n)));
                }
            }
        }
        let last = members.iter().rposition(Result::is_ok);
        for (i, m) in members.iter().enumerate() {
            match m {
                Ok((v, name, n)) => {
                    doc_comment(out, "        ", &v.doc.iter().cloned().collect::<Vec<_>>());
                    let comma = if Some(i) == last { "" } else { "," };
                    let _ = writeln!(out, "        {name} = {n}{comma}");
                }
                // Enum members are global names: one cannot be declared twice.
                Err(note) => {
                    let _ = writeln!(out, "        // (declared already) {note}");
                }
            }
        }
        out.push_str("    }\n");
    }

    /// The parameters of a function as RAS writes them, and its return type.
    fn signature(&self, f: &Func) -> (Vec<String>, String) {
        let mut ret = self.ty(&f.ret);
        let mut shown: Vec<&Param> = Vec::new();
        for p in &f.params {
            if p.flags & PARAMFLAG_FRETVAL != 0 {
                ret = self.ty(&p.ty);
            } else if p.flags & PARAMFLAG_FLCID == 0 {
                shown.push(p);
            }
        }
        if matches!(f.ret, TypeDesc::Base(VT_HRESULT))
            && !f.params.iter().any(|p| p.flags & PARAMFLAG_FRETVAL != 0)
        {
            ret = "void".into();
        }
        let n = shown.len();
        let first_vararg_opt = if f.optional > 0 {
            n.saturating_sub(f.optional as usize)
        } else {
            n
        };
        let mut optional = false;
        let mut used = HashSet::new();
        let params = shown
            .iter()
            .enumerate()
            .map(|(i, p)| {
                optional |= p.flags & (PARAMFLAG_FOPT | PARAMFLAG_FHASDEFAULT) != 0
                    || i >= first_vararg_opt;
                let mut name = param_ident(&p.name, i);
                while !used.insert(name.to_lowercase()) {
                    name.push('_');
                }
                let out = p.flags & PARAMFLAG_FOUT != 0 && matches!(p.ty, TypeDesc::Ptr(_));
                let ty = self.ty(&p.ty);
                let ty = if f.optional == -1 && i + 1 == n {
                    // `vararg`: the rest of the arguments.
                    return format!("...{name}: any[]");
                } else {
                    ty
                };
                match (out, optional) {
                    (true, _) => format!("byref {name}: {ty}"),
                    (false, true) => format!("{name}?: {ty}"),
                    (false, false) => format!("{name}: {ty}"),
                }
            })
            .collect();
        (params, ret)
    }

    fn param_docs(&self, f: &Func) -> Vec<String> {
        f.params
            .iter()
            .filter(|p| p.flags & PARAMFLAG_FHASDEFAULT != 0)
            .filter_map(|p| {
                let v = literal(p.default.as_ref()?)?;
                Some(format!("@param {} default {v}", param_ident(&p.name, 0)))
            })
            .collect()
    }

    fn interface(&self, out: &mut String, t: &TypeInfo) {
        let mut docs: Vec<String> = t.doc.iter().cloned().collect();
        if let Some(g) = t.guid {
            docs.push(format!("IID {g}"));
        }
        doc_comment(out, "    ", &docs);
        let base = t
            .impls
            .first()
            .map(|b| self.ty(&b.ty))
            .filter(|b| b != "object" && b != "any" && b != &t.name);
        match base {
            Some(b) => {
                let _ = writeln!(out, "    interface {} extends {b} {{", ident(&t.name));
            }
            None => {
                let _ = writeln!(out, "    interface {} {{", ident(&t.name));
            }
        }
        let funcs: Vec<&Func> = t
            .funcs
            .iter()
            .filter(|f| f.flags & FUNCFLAG_FRESTRICTED == 0 && f.memid != -4 && !f.name.is_empty())
            .collect();
        // Properties: a getter without arguments (and its setter), or a variable of a dispinterface.
        let mut props: BTreeMap<usize, String> = BTreeMap::new();
        let mut done: HashSet<String> = HashSet::new();
        for (i, f) in funcs.iter().enumerate() {
            let key = f.name.to_lowercase();
            if done.contains(&key) || f.invkind == INVOKE_FUNC {
                continue;
            }
            let same: Vec<&&Func> = funcs
                .iter()
                .filter(|g| g.name.eq_ignore_ascii_case(&f.name) && g.invkind != INVOKE_FUNC)
                .collect();
            let getter = same.iter().find(|g| g.invkind == INVOKE_PROPERTYGET);
            let setter = same
                .iter()
                .find(|g| g.invkind & (INVOKE_PROPERTYPUT | INVOKE_PROPERTYPUTREF) != 0);
            let (params, ty) = match (getter, setter) {
                (Some(g), _) => self.signature(g),
                (None, Some(s)) => {
                    let (mut params, _) = self.signature(s);
                    let value = params.pop().unwrap_or_default();
                    let ty = value.rsplit(": ").next().unwrap_or("any").to_string();
                    (params, ty)
                }
                (None, None) => continue,
            };
            done.insert(key);
            let doc: Vec<String> = getter
                .or(setter)
                .and_then(|g| g.doc.clone())
                .into_iter()
                .collect();
            let mut text = String::new();
            if params.is_empty() {
                doc_comment(&mut text, "        ", &doc);
                let ro = if setter.is_none() { "readonly " } else { "" };
                let _ = writeln!(text, "        {ro}{}: {ty};", ident(&f.name));
            } else {
                // A property with arguments (`Item(index)`); the default one is also the call signature.
                let mut d = doc.clone();
                d.push("@property".into());
                if getter.is_some_and(|g| g.memid == 0) {
                    doc_comment(&mut text, "        ", &d);
                    let _ = writeln!(text, "        ({}): {ty};", params.join(", "));
                }
                doc_comment(&mut text, "        ", &d);
                let _ = writeln!(
                    text,
                    "        {}({}): {ty};",
                    ident(&f.name),
                    params.join(", ")
                );
            }
            props.insert(i, text);
        }
        for v in t.vars.iter().filter(|v| v.flags & VARFLAG_FRESTRICTED == 0) {
            doc_comment(out, "        ", &v.doc.iter().cloned().collect::<Vec<_>>());
            let ro = if v.flags & VARFLAG_FREADONLY != 0 {
                "readonly "
            } else {
                ""
            };
            let _ = writeln!(out, "        {ro}{}: {};", ident(&v.name), self.ty(&v.ty));
        }
        for text in props.values() {
            out.push_str(text);
        }
        let methods: Vec<&&Func> = funcs.iter().filter(|f| f.invkind == INVOKE_FUNC).collect();
        if !methods.is_empty() && (!props.is_empty() || !t.vars.is_empty()) {
            out.push('\n');
        }
        for (i, f) in methods.iter().enumerate() {
            if i > 0 {
                out.push('\n');
            }
            let (params, ret) = self.signature(f);
            let mut doc: Vec<String> = f.doc.iter().cloned().collect();
            doc.extend(self.param_docs(f));
            doc_comment(out, "        ", &doc);
            let _ = writeln!(
                out,
                "        {}({}): {ret};",
                ident(&f.name),
                params.join(", ")
            );
        }
        out.push_str("    }\n");
    }

    fn coclass(&self, out: &mut String, t: &TypeInfo) {
        let default = t
            .impls
            .iter()
            .find(|i| i.flags & IMPLTYPEFLAG_FDEFAULT != 0 && i.flags & IMPLTYPEFLAG_FSOURCE == 0)
            .or_else(|| t.impls.iter().find(|i| i.flags & IMPLTYPEFLAG_FSOURCE == 0));
        let mut docs: Vec<String> = t.doc.iter().cloned().collect();
        if let Some(g) = t.guid {
            docs.push(format!("CLSID {g}"));
        }
        let events: Vec<String> = t
            .impls
            .iter()
            .filter(|i| i.flags & IMPLTYPEFLAG_FSOURCE != 0)
            .map(|i| self.ty(&i.ty))
            .collect();
        if !events.is_empty() {
            docs.push(format!("Events: {}", events.join(", ")));
        }
        // Not every class can be created; those that can usually have this ProgID.
        docs.push(format!("@progId {}.{}", self.lib.name, t.name));
        doc_comment(out, "    ", &docs);
        let base = default
            .map(|d| self.ty(&d.ty))
            .filter(|b| b != "object" && b != "any");
        match base {
            Some(b) => {
                let _ = writeln!(out, "    interface {} extends {b} {{", ident(&t.name));
            }
            None => {
                let _ = writeln!(out, "    interface {} {{", ident(&t.name));
            }
        }
        out.push_str("    }\n");
    }
}
