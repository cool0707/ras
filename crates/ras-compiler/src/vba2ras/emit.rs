//! The emitter: the tree printed as RAS.

use super::*;

mod expr;
mod machine;
mod stmt;

/// The lines of RAS written so far, each with the line of the VBA it was written for (1-based,
/// 0 for none): what maps the converted file back to the VBA (`Converted::lines`).
#[derive(Default)]
pub(super) struct Out {
    text: Vec<String>,
    src: Vec<usize>,
    /// The line of the VBA being converted (1-based; 0: none), which the lines written take.
    pub(super) at: usize,
}

impl std::ops::Deref for Out {
    type Target = Vec<String>;

    fn deref(&self) -> &Vec<String> {
        &self.text
    }
}

impl Out {
    pub(super) fn push(&mut self, line: String) {
        self.text.push(line);
        self.src.push(self.at);
    }

    pub(super) fn pop(&mut self) -> Option<String> {
        self.src.pop();
        self.text.pop()
    }

    pub(super) fn truncate(&mut self, len: usize) {
        self.text.truncate(len);
        self.src.truncate(len);
    }

    /// A line put at `index`: of the VBA the line there was written for.
    pub(super) fn insert(&mut self, index: usize, line: String) {
        let at = self.src.get(index).copied().unwrap_or(self.at);
        self.text.insert(index, line);
        self.src.insert(index, at);
    }

    /// The lines from `start` on, to change their text.
    pub(super) fn lines_mut(&mut self, start: usize) -> &mut [String] {
        &mut self.text[start..]
    }

    /// The lines, and the line of the VBA of each.
    pub(super) fn take(&mut self) -> (Vec<String>, Vec<usize>) {
        (
            std::mem::take(&mut self.text),
            std::mem::take(&mut self.src),
        )
    }
}

#[derive(Clone, Debug)]
pub(super) struct VarInfo {
    /// RAS spelling.
    pub(super) name: String,
    /// RAS type (`int`, `MSForms.ReturnBoolean`, `string[]`).
    pub(super) ty: String,
}

impl VarInfo {
    /// Indexed with `[]` rather than called (`a(i)` → `a[i]`).
    pub(super) fn indexable(&self) -> bool {
        !Emitter::is_object_type(&self.ty)
    }

    /// `MSForms.ReturnBoolean` and the like: the value is the default member `Value`.
    pub(super) fn has_value_member(&self) -> bool {
        self.ty.starts_with("MSForms.Return")
    }

    pub(super) fn is_numeric(&self) -> bool {
        matches!(
            self.ty.as_str(),
            "int" | "short" | "byte" | "long" | "float" | "double" | "currency" | "decimal"
        )
    }
}

#[derive(Clone, Debug)]
pub(super) struct ProcInfo {
    /// RAS name.
    pub(super) name: String,
    pub(super) is_function: bool,
    pub(super) exported: bool,
    /// A `Property`: read and assigned like a variable.
    pub(super) property: bool,
    /// Number of parameters (of a property: without the value of `Let` / `Set`).
    pub(super) params: usize,
    /// The RAS types of the parameters.
    pub(super) param_types: Vec<String>,
}

/// Precedence of an emitted RAS expression (higher binds tighter).
pub(super) mod prec {
    pub const OR: u8 = 1;
    pub const AND: u8 = 2;
    pub const BITOR: u8 = 3;
    pub const BITXOR: u8 = 4;
    pub const BITAND: u8 = 5;
    pub const EQ: u8 = 6;
    pub const REL: u8 = 7;
    pub const ADD: u8 = 9;
    pub const MUL: u8 = 10;
    pub const POW: u8 = 11;
    pub const UNARY: u8 = 12;
    pub const CAST: u8 = 8;
    pub const PRIMARY: u8 = 20;
}

pub(super) type EResult = Result<(String, u8), String>;

pub(super) struct Emitter<'a> {
    pub(super) host: &'a HostIndex,
    pub(super) target: Target<'a>,
    pub(super) peers: &'a [Peer],
    pub(super) lines: &'a [Line],
    pub(super) out: Out,
    pub(super) todos: Vec<(usize, String)>,
    pub(super) indent: usize,
    /// Variables declared `WithEvents`: their event procedures are handlers.
    pub(super) with_events: Vec<String>,
    pub(super) controls: HashMap<String, String>,
    pub(super) module_vars: HashMap<String, VarInfo>,
    pub(super) procs: HashMap<String, ProcInfo>,
    /// Members of user enums: lower-cased member → `Enum.member`.
    pub(super) enum_members: HashMap<String, String>,
    pub(super) enums: HashMap<String, String>,
    /// Locals of the procedure being emitted.
    pub(super) locals: HashMap<String, VarInfo>,
    /// Lower-cased name of the function being emitted and its result variable.
    pub(super) result: Option<(String, String)>,
    /// The RAS type the function being emitted returns.
    pub(super) result_type: Option<String>,
    pub(super) result_used: bool,
    pub(super) with_stack: Vec<String>,
    pub(super) with_n: usize,
    /// `Option Base 1`: an array declared without its lower bound starts at 1.
    pub(super) option_base: bool,
    /// The function that `Array(…)` calls under `Option Base 1`, once it is used.
    pub(super) base1_array: Option<String>,
    /// Inside a `catch (e)` converted from an `On Error GoTo` handler.
    pub(super) in_catch: bool,
    /// Names already used at module level (RAS names, lower-cased).
    pub(super) taken: HashSet<String>,
    /// `Integer` is `short` (parameters of event procedures).
    pub(super) exact_integer: bool,
    /// Code compiled by RAS: handler (lower-cased) → its events (`btnOK.Click`, re-entrant).
    pub(super) handlers: HashMap<String, Vec<(String, bool)>>,
    /// Event procedures RAS generated (skipped) and `RAS_ModInit`.
    pub(super) glue: HashSet<String>,
    /// Initial values of module variables, from a generated `RAS_ModInit` (lower-cased name → RAS).
    pub(super) inits: HashMap<String, String>,
    /// Names imported from peers: module key → RAS names.
    pub(super) imports: BTreeMap<String, BTreeSet<String>>,
    /// `Static` variables of the procedure being emitted (lower-cased), declared at module level.
    pub(super) statics: HashSet<String>,
    /// Indentation of the declarations of the module: 1 inside the `class { … }` of a class module.
    pub(super) base_indent: usize,
    /// The variables of a class module (lower-cased): fields, referred to with `this.`.
    pub(super) fields: HashSet<String>,
    /// The loops of VBA being emitted, innermost last.
    pub(super) loops: Vec<LoopCtx>,
    pub(super) loop_n: usize,
    /// Emitting the states of a state machine (`emit/machine.rs`): declarations were made
    /// before it.
    pub(super) machine: bool,
    /// In a state machine that handles errors: its variable that tells a handler runs.
    pub(super) machine_handling: Option<String>,
    pub(super) loop_flags: Vec<Option<String>>,
    /// What RAS cannot express stays VBA (`` vba`…` `` blocks) instead of a TODO comment.
    pub(super) fallback: bool,
    /// The conversion is for running the VBA as it is (`convert_running`): what cannot be
    /// converted inside a procedure raises an error there.
    pub(super) run: bool,
    /// Where the emitter is in a procedure: 0 outside, 1 in its header, 2 in its body.
    pub(super) in_proc: u8,
    /// What `run` could not convert inside the procedures.
    pub(super) stubs: Vec<Stub>,
    /// Procedures (lower-cased) to keep as VBA whatever their conversion gives.
    pub(super) keep: HashSet<String>,
    /// Arrays (lower-cased) with more than one dimension, from their `Dim` / `ReDim`.
    pub(super) array_dims: HashMap<String, usize>,
    /// Variables declared as arrays (`Dim a() As Long`).
    pub(super) array_vars: HashSet<String>,
    /// Names (lower-cased) of the `Declare`d functions of the module: a procedure that calls
    /// one stays VBA (the types of its arguments are the API's business).
    pub(super) api: HashSet<String>,
    /// `Type`s kept as VBA (lower-cased): `any` where code that RAS declares takes them.
    pub(super) raw_types: HashSet<String>,
    /// `Type`s of the module that are `struct`s: lower-cased → as declared.
    pub(super) structs: HashMap<String, String>,
    /// The procedures kept as VBA.
    pub(super) raw: Vec<String>,
    /// The names (lower-cased) a `declare function` was written for.
    pub(super) declared: HashSet<String>,
    /// The procedures converted: (first line, last line in `out`, 1-based; name in the VBA).
    pub(super) spans: Vec<(usize, usize, String)>,
    /// Names (lower-cased) that a module without `Option Explicit` uses without declaring
    /// them (`convert_running`): each procedure that writes one declares it (`Variant`).
    pub(super) implicit: HashSet<String>,
    /// `Option Compare Text`, run as it is: strings are compared as text (`vbaTextCompare`).
    pub(super) compare_text: bool,
    /// What the `For` just read evaluates once before its loop (run as it is): the end and
    /// the step that are not numbers, each a temporary (name, value).
    pub(super) for_temps: Vec<(String, String)>,
    pub(super) for_n: usize,
    /// The `Type`s that are `struct`s (lower-cased) → their array fields (lower-cased → as
    /// declared, with their dimensions): `x.ax(1)` is an element of one.
    pub(super) struct_arrays: HashMap<String, HashMap<String, (String, usize)>>,
    /// Run as it is: the locals (lower-cased) of the procedure being emitted that hold only
    /// objects of their own (`New`, `Nothing`) and give them to nothing else — their
    /// `Class_Terminate` is called when they let go of them (`vbaTerminate`).
    pub(super) owned: Vec<String>,
    /// The class of the object of a `With` (`With New C`, `With x` of a class), by the text
    /// the members reached through it are written with (`w1`, `x`).
    pub(super) with_types: HashMap<String, String>,
}

impl<'a> Emitter<'a> {
    pub(super) fn new(
        host: &'a HostIndex,
        target: Target<'a>,
        peers: &'a [Peer],
        lines: &'a [Line],
    ) -> Emitter<'a> {
        let controls = match target {
            Target::Form(form) => form
                .controls
                .iter()
                .map(|c| (c.name.to_lowercase(), c.name.clone()))
                .collect(),
            Target::Document { controls, .. } => controls
                .iter()
                .map(|c| (c.name.to_lowercase(), c.name.clone()))
                .collect(),
            _ => HashMap::new(),
        };
        Emitter {
            host,
            target,
            peers,
            lines,
            out: Out::default(),
            todos: Vec::new(),
            indent: 0,
            with_events: Vec::new(),
            controls,
            module_vars: HashMap::new(),
            procs: HashMap::new(),
            enum_members: HashMap::new(),
            enums: HashMap::new(),
            locals: HashMap::new(),
            result: None,
            result_type: None,
            result_used: false,
            with_stack: Vec::new(),
            with_n: 0,
            base1_array: None,
            option_base: lines.iter().any(|l| {
                matches!(l.toks.as_slice(), [a, b, Tok::Num(n, _)]
                    if a.is_kw("Option") && b.is_kw("Base") && n == "1")
            }),
            in_catch: false,
            taken: HashSet::new(),
            exact_integer: false,
            handlers: HashMap::new(),
            glue: HashSet::new(),
            inits: HashMap::new(),
            imports: BTreeMap::new(),
            statics: HashSet::new(),
            base_indent: 0,
            fields: HashSet::new(),
            loops: Vec::new(),
            loop_n: 0,
            machine: false,
            machine_handling: None,
            loop_flags: Vec::new(),
            fallback: false,
            run: false,
            in_proc: 0,
            stubs: Vec::new(),
            keep: HashSet::new(),
            array_dims: HashMap::new(),
            array_vars: HashSet::new(),
            api: HashSet::new(),
            raw_types: HashSet::new(),
            structs: HashMap::new(),
            raw: Vec::new(),
            declared: HashSet::new(),
            spans: Vec::new(),
            implicit: HashSet::new(),
            compare_text: false,
            for_temps: Vec::new(),
            for_n: 0,
            struct_arrays: HashMap::new(),
            owned: Vec::new(),
            with_types: HashMap::new(),
        }
    }

    pub(super) fn finish(mut self) -> Converted {
        self.out.at = 0;
        if let Some(name) = self.base1_array.clone() {
            self.blank();
            self.line("/** VBA's `Array(…)` under `Option Base 1`: its elements from 1. */");
            // (Names of its own: VBA's names are one namespace, whatever their case.)
            self.line(format!("function {name}(...{name}Items: any[]): any {{"));
            self.line(format!("    if ({name}Items.length == 0) {{"));
            self.line("        return array();");
            self.line("    }");
            self.line(format!("    let {name}Result: any = dynamicArray();"));
            self.line(format!("    redim({name}Result, 1, {name}Items.length);"));
            self.line(format!(
                "    for (let {name}I = 0; {name}I < {name}Items.length; {name}I++) {{"
            ));
            self.line(format!(
                "        {name}Result[{name}I + 1] = {name}Items[{name}I];"
            ));
            self.line("    }");
            self.line(format!("    return {name}Result;"));
            self.line("}");
        }
        while self.out.last().is_some_and(|l| l.is_empty()) {
            self.out.pop();
        }
        // Imports of the names used from the peers.
        // Module keys are relative to `src/`; an import names the path from the project root.
        let from = |key: &str| format!("src/{key}");
        let mut head: Vec<String> = Vec::new();
        for (key, names) in &self.imports {
            head.push(format!(
                "import {{ {} }} from \"{}\";",
                names.iter().cloned().collect::<Vec<_>>().join(", "),
                from(key)
            ));
        }
        if !head.is_empty() && !self.out.is_empty() {
            head.push(String::new());
        }
        let shift = head.len();
        let mut lines = vec![0; shift];
        let (mut body, src) = self.out.take();
        head.append(&mut body);
        lines.extend(src);
        let mut text = head.join("\n");
        if !text.is_empty() {
            text.push('\n');
        }
        let todos = self
            .todos
            .into_iter()
            .map(|(line, message)| (line + shift, message))
            .collect();
        let procs = self
            .spans
            .into_iter()
            .map(|(from, to, name)| (from + shift, to + shift, name))
            .collect();
        let stubs = self
            .stubs
            .into_iter()
            .map(|s| Stub {
                line: s.line + shift,
                ..s
            })
            .collect();
        Converted {
            text,
            todos,
            raw: self.raw,
            procs,
            stubs,
            lines,
        }
    }

    /// What `Me` is: the form, the sheet, or the workbook.
    pub(super) fn self_ref(&self) -> Option<String> {
        match self.target {
            Target::Form(_) | Target::Document { .. } | Target::Class { .. } => Some("this".into()),
            Target::Standard => None,
        }
    }

    /// Members of the document a document module belongs to (`Range` of a sheet).
    pub(super) fn document_members(&self) -> Option<&'a HashMap<String, (String, bool)>> {
        match self.target {
            Target::Document { workbook: true, .. } => Some(&self.host.workbook),
            Target::Document { .. } => Some(&self.host.worksheet),
            // (What VBA's own functions also name — `Left`, `Width` — stays the function.)
            Target::Form(_) => Some(&self.host.userform),
            _ => None,
        }
    }

    /// A public name of a peer used without a qualifier: imported by name.
    pub(super) fn peer_name(&mut self, lower: &str) -> Option<PublicName> {
        let peers = self.peers;
        let (peer, name) = peers
            .iter()
            .filter(|p| !p.document && !p.form)
            .find_map(|p| {
                p.names
                    .iter()
                    .find(|n| n.vba.to_lowercase() == lower)
                    .map(|n| (p, n))
            })?;
        self.imports
            .entry(peer.key.clone())
            .or_default()
            .insert(name.ras.clone());
        Some(name.clone())
    }

    /// A member of a public enum of a peer (`lvHigh`, or `Level.lvHigh` with `of`): the enum
    /// is imported and the member written with it (`Level.lvHigh`).
    pub(super) fn peer_enum_member(&mut self, of: Option<&str>, lower: &str) -> Option<String> {
        let peers = self.peers;
        let (peer, name, member) =
            peers
                .iter()
                .filter(|p| !p.document && !p.form)
                .find_map(|p| {
                    p.names
                        .iter()
                        // (The members of a class need an object.)
                        .filter(|n| !n.class && of.is_none_or(|e| n.vba.to_lowercase() == e))
                        .find_map(|n| {
                            n.members
                                .iter()
                                .find(|m| m.to_lowercase() == lower)
                                .map(|m| (p, n, m))
                        })
                })?;
        if !self.taken.contains(&name.ras.to_lowercase()) {
            self.imports
                .entry(peer.key.clone())
                .or_default()
                .insert(name.ras.clone());
        }
        Some(format!("{}.{member}", name.ras))
    }

    /// `Module1.Foo`: a public name of a peer used with its module's name.
    pub(super) fn peer_member(
        &mut self,
        module: &str,
        lower: &str,
    ) -> Option<(String, PublicName)> {
        let peers = self.peers;
        let peer = peers
            .iter()
            .find(|p| p.vba_name.eq_ignore_ascii_case(module))?;
        let name = peer.names.iter().find(|n| n.vba.to_lowercase() == lower)?;
        if peer.document || peer.form {
            // A member of the sheet (of the workbook, of the form): `Sheet1.foo`, `thisWorkbook.foo`.
            let object = if peer.vba_name.eq_ignore_ascii_case("ThisWorkbook") {
                "thisWorkbook".to_string()
            } else {
                peer.vba_name.clone()
            };
            return Some((object, name.clone()));
        }
        // The module's name is a global: `Module1.Total(1)` needs no `import` (spec §12.1.2).
        Some((crate::collect::vba_module_name(&peer.key), name.clone()))
    }

    /// The lines written next are of the logical line `index` of the VBA (`Out::at`).
    pub(super) fn vba_at(&mut self, index: usize) {
        self.out.at = self.lines.get(index).map_or(0, |l| l.first + 1);
    }

    pub(super) fn line(&mut self, s: impl AsRef<str>) {
        let s = s.as_ref();
        if s.is_empty() {
            self.out.push(String::new());
        } else {
            self.out.push(format!("{}{s}", "    ".repeat(self.indent)));
        }
    }

    pub(super) fn blank(&mut self) {
        if self
            .out
            .last()
            .is_some_and(|l| !l.is_empty() && !l.trim_end().ends_with('{'))
        {
            self.out.push(String::new());
        }
    }

    pub(super) fn comment(&mut self, c: &str) {
        let c = c.trim_end();
        if c.is_empty() {
            self.line("//");
        } else if c.starts_with(' ') {
            self.line(format!("//{c}"));
        } else {
            self.line(format!("// {c}"));
        }
    }

    /// Keeps original VBA lines as comments and records the problem.
    pub(super) fn todo(&mut self, from: usize, to: usize, reason: &str) {
        if self.run && self.in_proc > 0 {
            let last = to.min(self.lines.len().saturating_sub(1));
            let source = self
                .lines
                .get(from)
                .and_then(|l| l.src.lines().next())
                .unwrap_or_default()
                .trim()
                .to_string();
            self.line(format!("// VBA: {reason}"));
            let raises = self.in_proc == 2;
            self.stubs.push(Stub {
                line: self.out.len(),
                reason: reason.to_string(),
                source: source.clone(),
                raises,
            });
            for l in from..=last {
                for src in self.lines[l].src.lines() {
                    self.line(format!("//   {}", src.trim()));
                }
            }
            if raises {
                let message = ras_i18n::trf!(
                    "VBA の `{source}` は変換できないため実行できません（{reason}）",
                    "The VBA `{source}` could not be converted and cannot run ({reason})"
                );
                self.line(format!("throw new Error({});", string_literal(&message)));
            }
            return;
        }
        self.line(format!("// TODO(VBA): {reason}"));
        self.todos.push((self.out.len(), reason.to_string()));
        for l in from..=to.min(self.lines.len().saturating_sub(1)) {
            for src in self.lines[l].src.lines() {
                self.line(format!("//   {}", src.trim()));
            }
        }
    }

    /// A RAS identifier for a user name (RAS keywords get a trailing `_`).
    pub(super) fn user_ident(name: &str) -> String {
        if names::is_ras_keyword(name)
            || [
                "of",
                "as",
                "from",
                "struct",
                "declare",
                "module",
                "namespace",
                "type",
                "Math",
                "console",
                "platform",
            ]
            .contains(&name)
        {
            format!("{name}_")
        } else {
            name.to_string()
        }
    }

    pub(super) fn ras_type(
        &mut self,
        t: Option<&TypeName>,
        suffix: Option<char>,
        array: bool,
    ) -> String {
        // (The elements of an array keep their exact type: an `Integer()` cannot be assigned
        // to a `Long()`.)
        let exact = self.exact_integer;
        self.exact_integer = exact || array;
        let base = self.scalar_type(t, suffix);
        self.exact_integer = exact;
        self.array_type(base, array)
    }

    pub(super) fn scalar_type(&mut self, t: Option<&TypeName>, suffix: Option<char>) -> String {
        match t {
            Some(t) => self.type_of(&t.name),
            None => match suffix {
                Some('$') => "string".into(),
                Some('%') if self.exact_integer || self.run => "short".into(),
                Some('%') => "int".into(),
                Some('&') => "int".into(),
                Some('!') => "float".into(),
                Some('#') => "double".into(),
                Some('@') => "currency".into(),
                _ => "any".into(),
            },
        }
    }

    pub(super) fn array_type(&mut self, base: String, array: bool) -> String {
        // An array of VBA has the bounds its code gives it (`ReDim a(1 To n)`). An array of
        // numbers or strings stays a typed array (its elements are converted as they are
        // stored: `Dim a() As Long`); any other is kept in a Variant.
        if array {
            match base.as_str() {
                "int" | "short" | "byte" | "long" | "float" | "double" | "currency" | "string"
                | "boolean" | "date" => format!("{base}[]"),
                // (An array of a `Type` cannot be kept in a Variant.)
                _ if self.is_struct(&base) => format!("{base}[]"),
                _ => "any".into(),
            }
        } else {
            base
        }
    }

    /// `ty` is a `struct` of this module or of a peer.
    pub(super) fn is_struct(&self, ty: &str) -> bool {
        self.structs.values().any(|s| s == ty)
            || self
                .peers
                .iter()
                .any(|p| p.names.iter().any(|n| n.structure && n.ras == ty))
    }

    /// The type of the array `name`, with the number of dimensions its `Dim` / `ReDim` give it
    /// (`int[]` → `int[][]`).
    pub(super) fn dimensioned(&self, ty: String, name: &str) -> String {
        let dims = self
            .array_dims
            .get(&name.to_lowercase())
            .copied()
            .unwrap_or(1);
        if ty.ends_with("[]") && dims > 1 {
            format!("{ty}{}", "[]".repeat(dims - 1))
        } else {
            ty
        }
    }

    pub(super) fn type_of(&mut self, name: &str) -> String {
        let lower = name.to_ascii_lowercase();
        let lower = lower.strip_prefix("vba.").unwrap_or(&lower).to_string();
        match lower.as_str() {
            "long" => "int".into(),
            // VBA's 16-bit Integer overflows at 32767; `int` keeps the code working (the
            // parameters of event procedures and of their handlers keep `short`, their
            // declaration must match).
            // (Run as it is: VBA's `Integer` as it is, its overflow and `TypeName` with it.)
            "integer" if self.exact_integer || self.run => "short".into(),
            "integer" => "int".into(),
            "byte" => "byte".into(),
            "single" => "float".into(),
            "double" => "double".into(),
            "currency" => "currency".into(),
            "string" => "string".into(),
            "boolean" => "boolean".into(),
            "date" => "date".into(),
            "variant" => "any".into(),
            "object" => "object".into(),
            "longlong" => "long".into(),
            "longptr" => "ptr".into(),
            "decimal" => "decimal".into(),
            _ => {
                let short = lower.rsplit('.').next().unwrap_or(&lower).to_string();
                if let Some(e) = self.enums.get(&short) {
                    return e.clone();
                }
                if let Some(s) = self.structs.get(&short) {
                    return s.clone();
                }
                // A public `Type` of another module that is converted too.
                if let Some((peer, name)) = self.peers.iter().find_map(|p| {
                    p.names
                        .iter()
                        .find(|n| n.structure && n.vba.to_lowercase() == short)
                        .map(|n| (p, n))
                }) {
                    self.imports
                        .entry(peer.key.clone())
                        .or_default()
                        .insert(name.ras.clone());
                    return name.ras.clone();
                }
                // The class of this file, a class or a form of the project.
                if matches!(self.target, Target::Class { name } if name.to_lowercase() == short) {
                    return name.rsplit('.').next().unwrap_or(name).to_string();
                }
                let peers = self.peers;
                if let Some(form) = peers
                    .iter()
                    .find(|p| p.form && p.vba_name.to_lowercase() == short)
                {
                    return form.vba_name.clone();
                }
                if let Some((peer, class)) = peers.iter().find_map(|p| {
                    p.names
                        .iter()
                        .find(|n| n.class && n.vba.to_lowercase() == short)
                        .map(|n| (p, n))
                }) {
                    self.imports
                        .entry(peer.key.clone())
                        .or_default()
                        .insert(class.ras.clone());
                    return class.ras.clone();
                }
                // A public enum of another module that is converted too.
                if let Some((peer, name)) = peers
                    .iter()
                    .filter(|p| !p.document && !p.form)
                    .find_map(|p| {
                        p.names
                            .iter()
                            .find(|n| !n.members.is_empty() && n.vba.to_lowercase() == short)
                            .map(|n| (p, n))
                    })
                {
                    self.imports
                        .entry(peer.key.clone())
                        .or_default()
                        .insert(name.ras.clone());
                    return name.ras.clone();
                }
                if let Target::Form(form) = self.target {
                    if short == form.name.to_ascii_lowercase() || short == "userform" {
                        return "MSForms.UserForm".into();
                    }
                }
                match self.host.classes.get(&short) {
                    Some(q) => q.clone(),
                    None => "object".into(),
                }
            }
        }
    }

    pub(super) fn is_object_type(t: &str) -> bool {
        !matches!(
            t,
            "int"
                | "short"
                | "byte"
                | "float"
                | "double"
                | "currency"
                | "string"
                | "boolean"
                | "date"
                | "any"
                | "long"
                | "ptr"
                | "decimal"
        ) && !t.ends_with("[]")
    }

    // ----------------------------------------------------------------------------- module

    pub(super) fn module(&mut self, items: &[Item]) {
        // The dimensions of the arrays, from every `Dim a(…)` and `ReDim a(…)`.
        let mut dims: HashMap<String, usize> = HashMap::new();
        let mut note = |s: &Stmt| match &s.kind {
            StmtKind::Dim { vars, .. } => {
                for v in vars {
                    if let Some(d) = v.dims.as_ref().filter(|d| !d.is_empty()) {
                        dims.insert(v.name.to_lowercase(), d.len());
                    }
                }
            }
            StmtKind::ReDim { vars, .. } => {
                for (target, bounds) in vars {
                    if let Expr::Ident(name, _) | Expr::Member(_, name) = target {
                        dims.insert(name.to_lowercase(), bounds.len());
                    }
                }
            }
            _ => {}
        };
        for item in items {
            match item {
                Item::Stmt(s) => note(s),
                Item::Proc(p) => each_stmt(&p.body, &mut note),
                _ => {}
            }
        }
        self.array_dims = dims;
        // Names first: procedures, module variables, enums.
        for item in items {
            match item {
                Item::Proc(p) | Item::Event(p) => {
                    if self.event_of(&p.name).is_none() {
                        let form = matches!(self.target, Target::Form(_));
                        // What RAS generated for `constructor` and `this.close(value)`
                        // (spec §14.11.9).
                        let name = match p.name.to_lowercase().as_str() {
                            "ras_construct" if form => "constructor".to_string(),
                            "ras_close" if form => "this.close".to_string(),
                            _ => Self::user_ident(&p.name),
                        };
                        self.taken.insert(name.to_lowercase());
                        let exported =
                            !is_private(p.vis.as_deref()) && !(form && name == "constructor");
                        let property = matches!(p.kind.as_str(), "Get" | "Let" | "Set");
                        let is_function = p.kind == "Function" || p.kind == "Get";
                        let params = match p.kind.as_str() {
                            "Let" | "Set" => p.params.len().saturating_sub(1),
                            _ => p.params.len(),
                        };
                        let param_types: Vec<String> = p
                            .params
                            .iter()
                            .map(|prm| self.ras_type(prm.ty.as_ref(), prm.suffix, prm.array))
                            .collect();
                        // The `Get` and the `Let` of a property are one name.
                        match self.procs.get_mut(&p.name.to_lowercase()) {
                            Some(info) if property => {
                                info.is_function |= is_function;
                                info.exported |= exported;
                            }
                            _ => {
                                self.procs.insert(
                                    p.name.to_lowercase(),
                                    ProcInfo {
                                        name,
                                        is_function,
                                        exported,
                                        property,
                                        params,
                                        param_types,
                                    },
                                );
                            }
                        }
                    }
                }
                Item::Stmt(Stmt {
                    kind: StmtKind::Dim { vars, .. } | StmtKind::Const(vars),
                    ..
                }) => {
                    let field = matches!(self.target, Target::Class { .. })
                        && matches!(item, Item::Stmt(s) if matches!(s.kind, StmtKind::Dim { .. }));
                    // (Kept as VBA by `module_stmt`.)
                    if self.fallback
                        && !field
                        && !(self.run && matches!(self.target, Target::Standard))
                        && vars.iter().any(fixed_array)
                    {
                        for v in vars {
                            self.api.insert(v.name.to_lowercase());
                            self.taken.insert(Self::user_ident(&v.name).to_lowercase());
                        }
                        continue;
                    }
                    for v in vars {
                        let ty = self.ras_type(v.ty.as_ref(), v.suffix, v.dims.is_some());
                        if v.dims.is_some() {
                            self.array_vars.insert(v.name.to_lowercase());
                        }
                        if v.dims.is_some() {
                            self.array_vars.insert(v.name.to_lowercase());
                        }
                        let ty = self.dimensioned(ty, &v.name);
                        let name = Self::user_ident(&v.name);
                        self.taken.insert(name.to_lowercase());
                        if field {
                            self.fields.insert(v.name.to_lowercase());
                        }
                        self.module_vars
                            .insert(v.name.to_lowercase(), VarInfo { name, ty });
                    }
                }
                Item::Declare {
                    signature: Some(p), ..
                } => {
                    self.api.insert(p.name.to_lowercase());
                    self.taken.insert(p.name.to_lowercase());
                }
                // A `Type` with an array of fixed size stays VBA, and so does the code that
                // uses it (spec §14.7.4); so does one of a sheet, the workbook or a form, whose
                // files cannot have a `struct`.
                Item::Type { name, fields, .. } => {
                    self.taken.insert(name.to_lowercase());
                    // (A fixed-size array whose bounds are numbers is a field with its bounds.)
                    let base = i64::from(self.option_base);
                    if !fields
                        .iter()
                        .any(|(v, _)| fixed_array(v) && literal_bounds(v, base).is_none())
                        && matches!(self.target, Target::Standard | Target::Class { .. })
                    {
                        self.structs.insert(name.to_lowercase(), name.clone());
                        let arrays = fields
                            .iter()
                            .filter(|(v, _)| v.dims.is_some())
                            .map(|(v, _)| {
                                let dims = v.dims.as_ref().map_or(1, |d| d.len().max(1));
                                (v.name.to_lowercase(), (Self::user_ident(&v.name), dims))
                            })
                            .collect();
                        self.struct_arrays.insert(name.to_lowercase(), arrays);
                    } else {
                        self.raw_types.insert(name.to_lowercase());
                        if self.fallback && !matches!(self.target, Target::Class { .. }) {
                            self.api.insert(name.to_lowercase());
                        }
                    }
                }
                Item::Enum { name, members, .. } => {
                    self.enums.insert(name.to_lowercase(), name.clone());
                    self.taken.insert(name.to_lowercase());
                    for (m, _, _) in members {
                        self.enum_members
                            .insert(m.to_lowercase(), format!("{name}.{m}"));
                    }
                }
                _ => {}
            }
        }
        // The handlers of events get their names now: an event procedure can be called by
        // its name (`Worksheet_Activate`), which is then a call of the handler.
        for item in items {
            let Item::Proc(p) = item else { continue };
            let Some((object, event)) = self.event_of(&p.name) else {
                continue;
            };
            let base = format!(
                "{}{event}",
                if object == "Workbook" || object == "Worksheet" {
                    "on".to_string()
                } else {
                    names::js_name(&object)
                }
            );
            let name = self.fresh(&base);
            let param_types: Vec<String> = p
                .params
                .iter()
                .map(|prm| self.ras_type(prm.ty.as_ref(), prm.suffix, prm.array))
                .collect();
            self.procs.insert(
                p.name.to_lowercase(),
                ProcInfo {
                    name,
                    is_function: false,
                    exported: false,
                    property: false,
                    params: p.params.len(),
                    param_types,
                },
            );
        }
        self.find_glue(items);
        // A class module: its constants and enums come before the class, the rest is the
        // body of the class.
        let class = match self.target {
            Target::Class { name } => Some(name),
            _ => None,
        };
        let before_class = |item: &Item| {
            matches!(
                item,
                Item::Enum { .. }
                    | Item::Stmt(Stmt {
                        kind: StmtKind::Const(_),
                        ..
                    })
            )
        };
        // `#If … #End If` around declarations and procedures (a standard module): the whole
        // region stays VBA. First item of a region → (its last item, first line, last line).
        let mut regions: HashMap<usize, (usize, usize, usize)> = HashMap::new();
        let mut in_region: HashSet<usize> = HashSet::new();
        if self.fallback && !matches!(self.target, Target::Class { .. }) {
            let lines = self.lines;
            let directive = |item: &Item| match item {
                Item::Todo { from, .. } => {
                    let text = lines[*from].src.trim_start().to_ascii_lowercase();
                    text.starts_with('#').then_some(text)
                }
                _ => None,
            };
            let mut i = 0;
            while i < items.len() {
                if directive(&items[i]).is_some_and(|d| d.starts_with("#if")) {
                    let mut depth = 1;
                    let mut j = i + 1;
                    while j < items.len() && depth > 0 {
                        match directive(&items[j]) {
                            Some(d) if d.starts_with("#if") => depth += 1,
                            Some(d) if d.starts_with("#end if") => depth -= 1,
                            _ => {}
                        }
                        j += 1;
                    }
                    if let (0, Item::Todo { from, .. }, Item::Todo { to, .. }) =
                        (depth, &items[i], &items[j - 1])
                    {
                        if self.raw_text(*from, *to).is_some() {
                            regions.insert(i, (j - 1, *from, *to));
                            in_region.extend(i..j);
                            i = j;
                            continue;
                        }
                    }
                }
                i += 1;
            }
        }
        let mut first = true;
        for (in_class, index, item) in [false, true].into_iter().flat_map(|in_class| {
            items
                .iter()
                .enumerate()
                .map(move |(index, item)| (in_class, index, item))
        }) {
            match class {
                Some(_) if before_class(item) == in_class => continue,
                None if in_class => continue,
                _ => {}
            }
            if in_region.contains(&index) {
                if let Some(&(last, from, to)) = regions.get(&index) {
                    if !first {
                        self.blank();
                    }
                    let text = self.raw_text(from, to).unwrap_or_default();
                    self.raw_block(&text);
                    for inner in &items[index..=last] {
                        match inner {
                            Item::Proc(p) if !matches!(p.kind.as_str(), "Get" | "Let" | "Set") => {
                                self.declare_line(p)
                            }
                            Item::Declare {
                                signature: Some(p), ..
                            } => self.declare_line(p),
                            _ => {}
                        }
                    }
                    first = false;
                }
                continue;
            }
            if let (Some(name), true, 0) = (class, in_class, self.base_indent) {
                self.blank();
                self.line(format!("export class {name} {{"));
                self.indent = 1;
                self.base_indent = 1;
                first = true;
            }
            if let Item::Proc(p) = item {
                if self.glue.contains(&p.name.to_lowercase()) {
                    continue;
                }
            }
            // The variables of `showModal()` (spec §14.11.9).
            if let Item::Stmt(Stmt {
                kind: StmtKind::Dim { vars, .. },
                ..
            }) = item
            {
                if matches!(self.target, Target::Form(_))
                    && !vars.is_empty()
                    && vars.iter().all(|v| {
                        v.name.eq_ignore_ascii_case("RAS_Result")
                            || v.name.eq_ignore_ascii_case("RAS_Modal")
                    })
                {
                    continue;
                }
            }
            self.vba_at(match item {
                Item::Stmt(s) => s.line,
                Item::Proc(p) | Item::Event(p) => p.line,
                Item::Enum { line, .. } | Item::Declare { line, .. } => *line,
                Item::Type { from, .. } | Item::Todo { from, .. } => *from,
            });
            match item {
                Item::Stmt(s) => {
                    if s.blank_before && !first {
                        self.blank();
                    }
                    self.module_stmt(s);
                }
                Item::Proc(p) => {
                    if !first {
                        self.blank();
                    }
                    // A procedure of a standard module with something that RAS cannot
                    // express stays VBA, with a declaration for the code that calls it.
                    let mark = (self.out.len(), self.todos.len(), self.stubs.len());
                    let saved = (self.imports.clone(), self.taken.clone());
                    self.procedure(p);
                    let lines = self.lines;
                    let calls_api = !self.api.is_empty()
                        && lines[p.line..=p.end].iter().any(|l| {
                            l.toks.iter().any(
                                |t| matches!(t, Tok::Word(w, _) if self.api.contains(&w.to_lowercase())),
                            )
                        });
                    // (Run as it is: the call of the API raises the error, not the procedure.)
                    let keep = self.todos.len() > mark.1
                        || (calls_api && !self.run)
                        || self.keep.contains(&p.name.to_lowercase());
                    // (`Workbook_Open` is generated: it starts the project, spec §12.3. One that
                    // stays VBA is renamed, and the `Workbook.Open` handler calls it.)
                    let open = matches!(self.target, Target::Document { workbook: true, .. })
                        && p.name.eq_ignore_ascii_case("Workbook_Open");
                    let raw = (keep
                        && self.fallback
                        && !matches!(self.target, Target::Class { .. })
                        && !matches!(p.kind.as_str(), "Get" | "Let" | "Set"))
                    .then(|| self.raw_text(p.line, p.end))
                    .flatten();
                    if let (Some(text), true) = (&raw, open) {
                        self.out.truncate(mark.0);
                        self.todos.truncate(mark.1);
                        self.stubs.truncate(mark.2);
                        (self.imports, self.taken) = saved;
                        let renamed = self.fresh("Workbook_Open_VBA");
                        let (head, rest) = text.split_once('\n').unwrap_or((text.as_str(), ""));
                        let head = replace_word(head, "Workbook_Open", &renamed);
                        self.raw_block(&format!("{head}\n{rest}"));
                        self.line(format!("declare function {renamed}(): void;"));
                        self.blank();
                        let handler = match self.procs.get(&p.name.to_lowercase()) {
                            Some(info) => info.name.clone(),
                            None => self.fresh("onOpen"),
                        };
                        self.line("@on(\"Workbook.Open\")");
                        self.line(format!("function {handler}() {{"));
                        self.line(format!("    {renamed}();"));
                        self.line("}");
                        self.raw.push(p.name.clone());
                    } else if let Some(text) = raw {
                        self.out.truncate(mark.0);
                        self.todos.truncate(mark.1);
                        self.stubs.truncate(mark.2);
                        (self.imports, self.taken) = saved;
                        self.raw_block(&text);
                        // (An event procedure is called by Excel only.)
                        if self.event_of(&p.name).is_none() {
                            self.declare_line(p);
                        }
                        self.raw.push(p.name.clone());
                    } else {
                        self.spans
                            .push((mark.0 + 1, self.out.len(), p.name.clone()));
                    }
                }
                Item::Event(p) => {
                    if !first {
                        self.blank();
                    }
                    if matches!(self.target, Target::Class { .. }) {
                        let params = self.declared_params(p);
                        let name = Self::user_ident(&p.name);
                        self.line(format!("event {name}({});", params.join(", ")));
                    } else {
                        self.todo(
                            p.line,
                            p.line,
                            ras_i18n::tr!(
                                "Event はクラス モジュールにだけ書けます",
                                "Event can only be declared in a class module"
                            ),
                        );
                    }
                }
                Item::Declare { line, signature } => {
                    if !first {
                        self.blank();
                    }
                    match self
                        .raw_text(*line, *line)
                        .filter(|_| self.fallback && !matches!(self.target, Target::Class { .. }))
                    {
                        Some(text) => {
                            self.raw_block(&text);
                            if let Some(p) = signature {
                                self.declare_line(p);
                            }
                        }
                        None => self.todo(*line, *line, ras_i18n::tr!("Declare には対応していません。src/ のモジュールに `declare module` で宣言してください", "Declare is not supported. Declare it with `declare module` in a module in src/")),
                    }
                }
                Item::Enum {
                    name,
                    public,
                    members,
                    line,
                } => {
                    if !first {
                        self.blank();
                    }
                    let export = match self.target {
                        Target::Form(_) => {
                            if *public {
                                self.todo(*line, *line, ras_i18n::tr!("Public な列挙型はフォームのコードビハインドで公開できません（フォームの中だけで使います）", "a Public enum cannot be public in a form's code-behind (it is used only in the form)"));
                            }
                            ""
                        }
                        Target::Document { .. } => {
                            if *public {
                                self.todo(*line, *line, ras_i18n::tr!("Public な列挙型はシート・ThisWorkbook のファイルで公開できません（このファイルの中だけで使います。ほかのモジュールでも使うなら src/ のモジュールに移してください）", "a Public enum cannot be public in a sheet's or ThisWorkbook's file (it is used only in this file; to use it from other modules, move it to a module in src/)"));
                            }
                            ""
                        }
                        _ if *public => "export ",
                        _ => "",
                    };
                    self.line(format!("{export}enum {name} {{"));
                    self.indent += 1;
                    let n = members.len();
                    for (i, (m, value, comment)) in members.iter().enumerate() {
                        let sep = if i + 1 < n { "," } else { "" };
                        let value = match value.as_ref().map(|v| self.expr(v)) {
                            Some(Ok((v, _))) => format!(" = {v}"),
                            _ => String::new(),
                        };
                        let comment = comment
                            .as_ref()
                            .map(|c| format!(" // {}", c.trim()))
                            .unwrap_or_default();
                        self.line(format!("{m}{value}{sep}{comment}"));
                    }
                    self.indent -= 1;
                    self.line("}");
                }
                Item::Todo { from, to, reason } => {
                    if !first {
                        self.blank();
                    }
                    self.todo(*from, *to, reason);
                }
                Item::Type {
                    name,
                    public,
                    fields,
                    from,
                    to,
                } => {
                    if !first {
                        self.blank();
                    }
                    self.user_type(name, *public, fields, *from, *to);
                }
            }
            first = false;
        }
        if let Some(name) = class {
            if self.base_indent == 0 {
                self.blank();
                self.line(format!("export class {name} {{"));
            }
            while self.out.last().is_some_and(|l| l.is_empty()) {
                self.out.pop();
            }
            self.indent = 0;
            self.base_indent = 0;
            self.line("}");
        }
    }

    /// The lines `from..=to` of the VBA as they are, for a `` vba`…` `` block; `None` when
    /// they hold what such a block cannot (a back-tick, `${`).
    pub(super) fn raw_text(&self, from: usize, to: usize) -> Option<String> {
        let mut text = String::new();
        for (i, line) in self.lines[from..=to.min(self.lines.len() - 1)]
            .iter()
            .enumerate()
        {
            if i > 0 && line.blank_before {
                text.push('\n');
            }
            text.push_str(&line.src);
            text.push('\n');
        }
        (!text.contains('`') && !text.contains("${")).then_some(text)
    }

    /// Writes a block of VBA that goes into the module as it is (spec §14.7.4).
    pub(super) fn raw_block(&mut self, text: &str) {
        self.out.push("vba`".into());
        let lines: Vec<String> = text.lines().map(|l| self.generated_names(l)).collect();
        for line in lines {
            self.out.push(line);
        }
        self.out.push("`;".into());
    }

    /// A line of VBA with the names of the project as the generated VBA spells them: the
    /// members of an enum (`Level.lvHigh`, `lvHigh` → `Level_lvHigh`) and the procedures that
    /// have the name of a function of VBA (`Trim` → `Trim_`).
    pub(super) fn generated_names(&self, line: &str) -> String {
        let (code, comment) = split_comment(line);
        if comment.is_some() && code.trim().is_empty() {
            return line.to_string();
        }
        // Enum (lower-cased) → its members (lower-cased → as declared).
        let mut enums: HashMap<String, HashMap<String, String>> = HashMap::new();
        for (member, qualified) in &self.enum_members {
            if let Some((e, m)) = qualified.split_once('.') {
                enums
                    .entry(e.to_string())
                    .or_default()
                    .insert(member.clone(), m.to_string());
            }
        }
        let mut renamed: HashMap<String, String> = HashMap::new();
        let mut modules: HashSet<String> = HashSet::new();
        for peer in self.peers.iter().filter(|p| !p.document && !p.form) {
            modules.insert(peer.vba_name.to_lowercase());
            for n in &peer.names {
                if !n.members.is_empty() && !n.class {
                    let members = enums.entry(n.ras.clone()).or_default();
                    for m in &n.members {
                        members.insert(m.to_lowercase(), m.clone());
                    }
                } else if !n.class && names::module_ident(&n.ras) != n.ras {
                    renamed.insert(n.vba.to_lowercase(), names::module_ident(&n.ras));
                }
            }
        }
        if matches!(self.target, Target::Standard) {
            for (lower, p) in &self.procs {
                if names::module_ident(&p.name) != p.name {
                    renamed.insert(lower.clone(), names::module_ident(&p.name));
                }
            }
        }
        // What is kept as VBA keeps its name.
        for kept in self.raw.iter().chain(self.keep.iter()) {
            renamed.remove(&kept.to_lowercase());
        }
        let enum_of = |name: &str| {
            enums
                .iter()
                .find(|(e, _)| e.eq_ignore_ascii_case(name))
                .map(|(e, members)| (names::member_ident(e), members))
        };
        let chars: Vec<char> = code.chars().collect();
        let mut out = String::new();
        // The identifier before the current one, and whether a `.` joins them.
        let mut previous: Option<String> = None;
        let mut dotted = false;
        let mut i = 0;
        while i < chars.len() {
            let c = chars[i];
            if c == '"' {
                // A string literal, as it is.
                out.push(c);
                i += 1;
                while i < chars.len() {
                    out.push(chars[i]);
                    i += 1;
                    if chars[i - 1] == '"' {
                        if chars.get(i) == Some(&'"') {
                            out.push('"');
                            i += 1;
                        } else {
                            break;
                        }
                    }
                }
                previous = None;
                dotted = false;
                continue;
            }
            if c.is_alphabetic() || c == '_' {
                let start = i;
                while i < chars.len() && (chars[i].is_alphanumeric() || chars[i] == '_') {
                    i += 1;
                }
                let word: String = chars[start..i].iter().collect();
                let lower = word.to_lowercase();
                // (`dotted` without a name before it: a member inside `With`.)
                let qualifier = previous.take().filter(|_| dotted);
                let replaced = match &qualifier {
                    // `Level.lvHigh`: the enum goes, the member takes its generated name.
                    Some(q) => match enum_of(q) {
                        Some((e, members)) => members.get(&lower).map(|m| {
                            out.truncate(out.trim_end().len() - 1 - q.len());
                            format!("{e}_{m}")
                        }),
                        None if modules.contains(&q.to_lowercase()) => renamed.get(&lower).cloned(),
                        None => None,
                    },
                    None if dotted => None,
                    // (A keyword is no member without its enum: `On Error`.)
                    None if is_keyword(&word) || names::is_reserved(&word) => {
                        renamed.get(&lower).cloned()
                    }
                    None => renamed.get(&lower).cloned().or_else(|| {
                        let found: Vec<String> = enums
                            .iter()
                            .filter_map(|(e, members)| {
                                members
                                    .get(&lower)
                                    .map(|m| format!("{}_{m}", names::member_ident(e)))
                            })
                            .collect();
                        (found.len() == 1).then(|| found[0].clone())
                    }),
                };
                out.push_str(replaced.as_deref().unwrap_or(&word));
                previous = Some(word);
                dotted = false;
                continue;
            }
            if c == '.' {
                dotted = true;
            } else if !c.is_whitespace() {
                previous = None;
                dotted = false;
            }
            out.push(c);
            i += 1;
        }
        match comment {
            Some(comment) => format!("{out}'{comment}"),
            None => out,
        }
    }

    /// The declaration of a procedure that stays VBA, for the RAS code that calls it.
    /// The parameters of a declaration without a body (`declare function`, `event`).
    /// A `Type`: a `struct`; one with an array of fixed size stays VBA (a `vba` block).
    pub(super) fn user_type(
        &mut self,
        name: &str,
        public: bool,
        fields: &[(VarDecl, Option<String>)],
        from: usize,
        to: usize,
    ) {
        if self.raw_types.contains(&name.to_lowercase()) {
            match self
                .raw_text(from, to)
                .filter(|_| self.fallback && !matches!(self.target, Target::Class { .. }))
            {
                Some(text) => self.raw_block(&text),
                None if matches!(self.target, Target::Standard | Target::Class { .. }) => self.todo(from, to, ras_i18n::tr!("大きさを指定した配列のフィールドがあるユーザー定義型（Type）には対応していません", "user-defined types (Type) with a fixed-size array field are not supported")),
                None => self.todo(from, to, ras_i18n::tr!("ユーザー定義型（Type）には対応していません。src/ のモジュールに struct として宣言してください", "user-defined types (Type) are not supported. Declare it as a struct in a module in src/")),
            }
            return;
        }
        let export = match self.target {
            Target::Standard if public => "export ",
            _ => "",
        };
        self.line(format!("{export}struct {name} {{"));
        self.indent += 1;
        let base = i64::from(self.option_base);
        for (v, comment) in fields {
            let mut extra = 0;
            if let Some(bounds) = literal_bounds(v, base) {
                let b: Vec<String> = bounds.iter().map(|(lo, hi)| format!("{lo} {hi}")).collect();
                self.line(format!("/** @bounds {} */", b.join(" ")));
                extra = bounds.len() - 1;
            }
            let ty = self.ras_type(v.ty.as_ref(), v.suffix, v.dims.is_some());
            let ty = format!("{ty}{}", "[]".repeat(extra));
            let comment = comment
                .as_ref()
                .map(|c| format!(" // {}", c.trim()))
                .unwrap_or_default();
            self.line(format!("{}: {ty};{comment}", Self::user_ident(&v.name)));
        }
        self.indent -= 1;
        self.line("}");
    }

    pub(super) fn declared_params(&mut self, p: &Proc) -> Vec<String> {
        let mut params = Vec::new();
        for prm in &p.params {
            let name = Self::user_ident(&prm.name);
            if prm.paramarray {
                params.push(format!("...{name}: any[]"));
                continue;
            }
            let ty = match &prm.ty {
                Some(t) if self.raw_types.contains(&t.name.to_lowercase()) => "any".to_string(),
                _ => self.ras_type(prm.ty.as_ref(), prm.suffix, prm.array),
            };
            let optional = if prm.optional || prm.default.is_some() {
                "?"
            } else {
                ""
            };
            let byref = if prm.byval != Some(true) && ty == "any" && optional.is_empty() {
                "byref "
            } else {
                ""
            };
            params.push(format!("{byref}{name}{optional}: {ty}"));
        }
        params
    }

    pub(super) fn declare_line(&mut self, p: &Proc) {
        let params = self.declared_params(p);
        let ret = if p.kind == "Function" {
            self.ras_type(p.ret.as_ref(), p.suffix, p.ret_array)
        } else {
            "void".to_string()
        };
        let export = if is_private(p.vis.as_deref()) {
            ""
        } else {
            "export "
        };
        let name = Self::user_ident(&p.name);
        // (Declared in both branches of an `#If`: one declaration.)
        if !self.declared.insert(name.to_lowercase()) {
            return;
        }
        self.line(format!(
            "{export}declare function {name}({}): {ret};",
            params.join(", ")
        ));
    }

    pub(super) fn module_stmt(&mut self, s: &Stmt) {
        match &s.kind {
            StmtKind::Dim { vars, is_static: _ } => {
                let public = is_public_decl(&self.lines[s.line]);
                // The fields of a class.
                if matches!(self.target, Target::Class { .. }) {
                    let start = self.out.len();
                    self.var_decls(vars, s);
                    for line in self.out.lines_mut(start) {
                        let indent = line.len() - line.trim_start().len();
                        if line[indent..].starts_with("let ") {
                            line.replace_range(
                                indent..indent + 4,
                                if public { "" } else { "private " },
                            );
                        }
                    }
                    return;
                }
                // An array of fixed size stays VBA, with the code that uses it (spec §14.7.4).
                if self.fallback
                    && !(self.run && matches!(self.target, Target::Standard))
                    && vars.iter().any(fixed_array)
                {
                    if let Some(text) = self.raw_text(s.line, s.line) {
                        self.raw_block(&text);
                        return;
                    }
                }
                let form = !matches!(self.target, Target::Standard);
                if public && matches!(self.target, Target::Document { .. }) {
                    self.todo(s.line, s.line, ras_i18n::tr!("Public 変数はシート・ThisWorkbook のファイルで公開できません（このファイルの中だけの変数にしました。外から使うときは export した関数で受け渡してください）", "a Public variable cannot be public in a sheet's or ThisWorkbook's file (made it a variable of this file only; to use it from outside, pass it through exported functions)"));
                }
                let start = self.out.len();
                self.var_decls(vars, s);
                // (A public variable of a form is a member of the form.)
                if public && (!form || matches!(self.target, Target::Form(_))) {
                    self.export_lines(start);
                }
            }
            StmtKind::Const(vars) => {
                let public = is_public_decl(&self.lines[s.line]);
                let form = !matches!(self.target, Target::Standard);
                if public && matches!(self.target, Target::Document { .. }) {
                    self.todo(s.line, s.line, ras_i18n::tr!("Public 定数はシート・ThisWorkbook のファイルで公開できません（このファイルの中だけの定数にしました。ほかのモジュールでも使うなら src/ のモジュールに移してください）", "a Public constant cannot be public in a sheet's or ThisWorkbook's file (made it a constant of this file only; to use it from other modules, move it to a module in src/)"));
                } else if public && form {
                    self.todo(s.line, s.line, ras_i18n::tr!("Public 定数はフォームのコードビハインドで公開できません（フォームの中だけの定数にしました）", "a Public constant cannot be public in a form's code-behind (made it a constant of the form only)"));
                }
                let start = self.out.len();
                self.const_decls(vars, s);
                if public && !form {
                    self.export_lines(start);
                }
            }
            StmtKind::Nothing => {
                if let Some(c) = &s.comment {
                    self.comment(c);
                }
            }
            StmtKind::Todo(reason) => self.todo(s.line, s.line, reason),
            _ => self.todo(
                s.line,
                s.line,
                ras_i18n::tr!(
                    "モジュールレベルの文には対応していません",
                    "module-level statements are not supported"
                ),
            ),
        }
    }

    /// Adds `export` to the `let` / `const` declarations written from line `start` on.
    pub(super) fn export_lines(&mut self, start: usize) {
        let outer = self.indent * 4;
        for line in self.out.lines_mut(start) {
            let indent = line.len() - line.trim_start().len();
            if indent == outer
                && (line[indent..].starts_with("let ") || line[indent..].starts_with("const "))
            {
                line.insert_str(indent, "export ");
            }
        }
    }

    pub(super) fn trailing(&self, s: &Stmt) -> String {
        s.comment
            .as_ref()
            .map(|c| format!(" // {}", c.trim()))
            .unwrap_or_default()
    }

    pub(super) fn var_decls(&mut self, vars: &[VarDecl], s: &Stmt) {
        for (i, v) in vars.iter().enumerate() {
            let ty = self.ras_type(v.ty.as_ref(), v.suffix, v.dims.is_some());
            if v.dims.is_some() {
                self.array_vars.insert(v.name.to_lowercase());
            }
            let ty = self.dimensioned(ty, &v.name);
            // (A typed array without elements yet is VBA's `Dim a() As Long` itself.)
            let empty = if ty.ends_with("[]") { " = []" } else { "" };
            let name = Self::user_ident(&v.name);
            let comment = if i + 1 == vars.len() {
                self.trailing(s)
            } else {
                String::new()
            };
            if self.result.is_some() || self.indent > self.base_indent {
                self.locals.insert(
                    v.name.to_lowercase(),
                    VarInfo {
                        name: name.clone(),
                        ty: ty.clone(),
                    },
                );
            }
            if v.ty.as_ref().is_some_and(|t| t.new) {
                self.line(format!("let {name}: {ty} = new {ty}();{comment}"));
            } else if let Some(dims) = v.dims.as_ref().filter(|d| !d.is_empty()) {
                if self.indent == self.base_indent && matches!(self.target, Target::Standard) {
                    // A variable of the module that is an array with a size: a function
                    // gives it its bounds.
                    match self.bounds(dims) {
                        Ok(bounds) => {
                            let init = self.fresh(&format!("{name}_init"));
                            self.line(format!("let {name}: {ty} = {init}();{comment}"));
                            self.line(format!("function {init}(): {ty} {{"));
                            let start = if empty.is_empty() {
                                " = dynamicArray()"
                            } else {
                                empty
                            };
                            self.line(format!("    let sized: {ty}{start};"));
                            self.line(format!("    redim(sized, {bounds});"));
                            self.line("    return sized;");
                            self.line("}");
                        }
                        Err(reason) => {
                            self.todo(s.line, s.line, &reason);
                            self.line(format!("let {name}: {ty}{empty};{comment}"));
                        }
                    }
                } else if self.indent == self.base_indent {
                    self.todo(s.line, s.line, ras_i18n::tr!("モジュールレベルの大きさを指定した配列には対応していません（使う前に redim で大きさを決めてください）", "module-level arrays with a size are not supported (set the size with redim before use)"));
                    self.line(format!("let {name}: {ty}{empty};{comment}"));
                } else {
                    match self.bounds(dims) {
                        Ok(bounds) => {
                            self.line(format!("let {name}: {ty}{empty};{comment}"));
                            self.line(format!("redim({name}, {bounds});"));
                        }
                        Err(reason) => {
                            self.todo(s.line, s.line, &reason);
                            self.line(format!("let {name}: {ty}{empty};{comment}"));
                        }
                    }
                }
            } else if v.dims.is_some() && !empty.is_empty() {
                self.line(format!("let {name}: {ty}{empty};{comment}"));
            } else if v.dims.is_some() {
                // `Dim a()`: an array without elements yet (not the `Empty` of a Variant).
                self.line(format!("let {name}: {ty} = dynamicArray();{comment}"));
            } else if let Some(init) = self
                .inits
                .get(&v.name.to_lowercase())
                .filter(|_| self.indent == self.base_indent)
                .cloned()
            {
                self.line(format!("let {name}: {ty} = {init};{comment}"));
            } else {
                self.line(format!("let {name}: {ty};{comment}"));
            }
        }
    }

    /// The bounds of an array as the arguments of `redim`: `lower, upper` for each dimension.
    pub(super) fn bounds(&mut self, dims: &[(Option<Expr>, Expr)]) -> Result<String, String> {
        let mut parts = Vec::new();
        for (lower, upper) in dims {
            parts.push(match lower {
                Some(lower) => self.value_expr(lower)?.0,
                None if self.option_base => "1".to_string(),
                None => "0".to_string(),
            });
            parts.push(self.value_expr(upper)?.0);
        }
        Ok(parts.join(", "))
    }

    pub(super) fn const_decls(&mut self, vars: &[VarDecl], s: &Stmt) {
        for (i, v) in vars.iter().enumerate() {
            let name = Self::user_ident(&v.name);
            let comment = if i + 1 == vars.len() {
                self.trailing(s)
            } else {
                String::new()
            };
            let ty = if v.ty.is_some() || v.suffix.is_some() {
                format!(": {}", self.ras_type(v.ty.as_ref(), v.suffix, false))
            } else {
                String::new()
            };
            if self.indent > self.base_indent {
                let ty = self.ras_type(v.ty.as_ref(), v.suffix, false);
                self.locals.insert(
                    v.name.to_lowercase(),
                    VarInfo {
                        name: name.clone(),
                        ty,
                    },
                );
            }
            match v.value.as_ref().map(|e| self.expr(e)) {
                Some(Ok((value, _))) => self.line(format!("const {name}{ty} = {value};{comment}")),
                Some(Err(reason)) => self.todo(s.line, s.line, &reason),
                None => {}
            }
        }
    }

    /// Recognises what RAS generated for a form compiled from a `.ras` code-behind (spec §14.11.2):
    /// event procedures that only call handlers (`@on`), and `RAS_ModInit` (initial values of
    /// the form's variables). They are turned back into decorators and initialisers.
    pub(super) fn find_glue(&mut self, items: &[Item]) {
        let procs: HashSet<String> = items
            .iter()
            .filter_map(|i| match i {
                Item::Proc(p) => Some(p.name.to_lowercase()),
                _ => None,
            })
            .collect();
        let called = |e: &Expr| -> Option<String> {
            let name = match e {
                Expr::Ident(n, _) => n,
                Expr::Call(c, _) => match &**c {
                    Expr::Ident(n, _) => n,
                    _ => return None,
                },
                _ => return None,
            };
            procs
                .contains(&name.to_lowercase())
                .then(|| name.to_lowercase())
        };
        let is_flag =
            |e: &Expr| matches!(e, Expr::Ident(n, _) if n.to_lowercase().starts_with("ras_busy"));
        for item in items {
            let Item::Proc(p) = item else { continue };
            if matches!(self.target, Target::Form(_))
                && (p.name.eq_ignore_ascii_case("RAS_ShowModal")
                    || p.name.eq_ignore_ascii_case("RAS_Close"))
            {
                self.glue.insert(p.name.to_lowercase());
                continue;
            }
            if p.name.eq_ignore_ascii_case("RAS_ModInit") {
                let mut inits = Vec::new();
                let all = p.body.iter().all(|st| match &st.kind {
                    StmtKind::Assign {
                        target: Expr::Ident(n, _),
                        value,
                        ..
                    } if self.module_vars.contains_key(&n.to_lowercase()) => {
                        inits.push((n.to_lowercase(), value.clone()));
                        true
                    }
                    StmtKind::Nothing | StmtKind::Label(_) => true,
                    _ => false,
                });
                if all {
                    for (n, v) in inits {
                        if let Ok((t, _)) = self.expr(&v) {
                            self.inits.insert(n, t);
                        }
                    }
                    self.glue.insert(p.name.to_lowercase());
                }
                continue;
            }
            let Some((object, event)) = self.event_of(&p.name) else {
                continue;
            };
            let mut found: Vec<(String, bool)> = Vec::new();
            let mut generated = false;
            let ok = p.body.iter().all(|st| match &st.kind {
                StmtKind::Dim { is_static: true, vars } => vars.iter().all(|v| v.name.to_lowercase().starts_with("ras_busy")),
                StmtKind::OnErrorGoTo(l) => l.eq_ignore_ascii_case("RAS_OnError"),
                StmtKind::Label(l) => l.eq_ignore_ascii_case("RAS_OnError"),
                StmtKind::Exit(w) => w == "sub",
                StmtKind::Assign { target, .. } => is_flag(target),
                StmtKind::Nothing => true,
                // The close button of a form shown by `showModal()` (spec §14.11.9).
                StmtKind::If { arms, .. }
                    if arms.len() == 1 && format!("{:?}", arms[0].0).contains("\"RAS_Modal\"") =>
                {
                    true
                }
                StmtKind::Call(e) => {
                    if let Expr::Call(c, _) | Expr::Member(Some(c), _) = e {
                        if matches!(&**c, Expr::Ident(n, _) if n.eq_ignore_ascii_case("RAS_EventError")) {
                            generated = true;
                            return true;
                        }
                    }
                    match called(e) {
                        Some(h) if h == "ras_modinit" => true,
                        Some(h) => {
                            found.push((h, true));
                            true
                        }
                        None => false,
                    }
                }
                StmtKind::If { arms, els: None } if arms.len() == 1 && matches!(&arms[0].0, Expr::Unary("not", f) if is_flag(f)) => arms[0].1.iter().all(|inner| match &inner.kind {
                    StmtKind::Assign { target, .. } => is_flag(target),
                    StmtKind::Call(e) => match called(e) {
                        Some(h) => {
                            found.push((h, false));
                            true
                        }
                        None => false,
                    },
                    _ => false,
                }),
                _ => false,
            });
            if ok && generated {
                self.glue.insert(p.name.to_lowercase());
                for (h, reentrant) in found {
                    self.handlers
                        .entry(h)
                        .or_default()
                        .push((format!("{object}.{event}"), reentrant));
                }
            }
        }
    }

    /// `(object, event)` when `name` is an event procedure of the form or one of its controls,
    /// or of the sheet or workbook of a document module (`Sheet1`, `Change`; `Workbook`, `Open`).
    pub(super) fn event_of(&self, name: &str) -> Option<(String, String)> {
        // `app_SheetChange` of `Private WithEvents app As Application` (spec §12.2.2): where
        // VBA allows such a variable, in the module of a form, of a sheet or of the workbook,
        // and in a class.
        if !matches!(self.target, Target::Standard) {
            for (i, _) in name.match_indices('_') {
                let (object, event) = (&name[..i], &name[i + 1..]);
                if let Some(variable) = self
                    .with_events
                    .iter()
                    .find(|v| !event.is_empty() && v.eq_ignore_ascii_case(object))
                {
                    return Some((Self::user_ident(variable), event.to_string()));
                }
            }
        }
        match self.target {
            Target::Form(form) => {
                for (i, _) in name.match_indices('_') {
                    let (object, event) = (&name[..i], &name[i + 1..]);
                    let host_type = if object.eq_ignore_ascii_case("UserForm") {
                        Some(("UserForm".to_string(), "UserForm".to_string()))
                    } else {
                        form.controls
                            .iter()
                            .find(|c| c.name.eq_ignore_ascii_case(object))
                            .map(|c| (c.control_type.clone(), c.name.clone()))
                    };
                    if let Some((ty, object)) = host_type {
                        if let Some(def) = crate::userform::find_event(&ty, event) {
                            return Some((object, def.name.to_string()));
                        }
                    }
                }
                None
            }
            Target::Standard | Target::Class { .. } => None,
            Target::Document {
                workbook, controls, ..
            } => {
                let prefix = if workbook { "Workbook" } else { "Worksheet" };
                if let Some((object, event)) = name.split_once('_') {
                    if object.eq_ignore_ascii_case(prefix) {
                        let event = crate::handlers::document_event(workbook, event)?;
                        return Some((prefix.to_string(), event.to_string()));
                    }
                }
                // An ActiveX control on the sheet (spec §12.2.1).
                for (i, _) in name.match_indices('_') {
                    let (object, event) = (&name[..i], &name[i + 1..]);
                    if let Some(c) = controls
                        .iter()
                        .find(|c| c.name.eq_ignore_ascii_case(object))
                    {
                        if let Some((event, _)) =
                            crate::handlers::sheet_control_event(&c.control_type, event)
                        {
                            return Some((c.name.clone(), event));
                        }
                        // A control that is not an MSForms one: its events are not known, the
                        // procedure is taken as it is declared.
                        if crate::userform::events_of(&c.control_type).is_empty()
                            && !event.is_empty()
                        {
                            return Some((c.name.clone(), event.to_string()));
                        }
                    }
                }
                None
            }
        }
    }

    /// `Worksheet_Xxx` / `Workbook_Xxx` of a document module for an event RAS cannot handle.
    pub(super) fn unsupported_event(&self, name: &str) -> bool {
        let Target::Document { workbook, .. } = self.target else {
            return false;
        };
        let prefix = if workbook { "workbook_" } else { "worksheet_" };
        name.to_lowercase().starts_with(prefix) && self.event_of(name).is_none()
    }

    /// `name` as the VBA of the project spells it (this module's, or another's), or as it is.
    pub(super) fn spelling(&self, name: &str) -> String {
        let own = self
            .lines
            .iter()
            .flat_map(|l| l.toks.iter())
            .find_map(|t| match t {
                Tok::Word(w, _) if w.eq_ignore_ascii_case(name) => Some(w.clone()),
                _ => None,
            });
        own.or_else(|| {
            self.peers
                .iter()
                .flat_map(|p| p.spellings.iter())
                .find(|w| w.eq_ignore_ascii_case(name))
                .cloned()
        })
        .unwrap_or_else(|| name.to_string())
    }

    /// A name not used at module level yet.
    pub(super) fn fresh(&mut self, base: &str) -> String {
        let mut name = base.to_string();
        let mut n = 2;
        // (Nor a public name of another module, whatever its case: `onWindowResize` of
        // `Workbook_WindowResize` and a module's `OnWindowResize` are one name in VBA, E0430.)
        while self.taken.contains(&name.to_lowercase())
            || self.controls.contains_key(&name.to_lowercase())
            || self
                .peers
                .iter()
                .any(|p| p.names.iter().any(|n| n.ras.eq_ignore_ascii_case(&name)))
        {
            name = format!("{base}{n}");
            n += 1;
        }
        self.taken.insert(name.to_lowercase());
        name
    }

    pub(super) fn procedure(&mut self, p: &Proc) {
        self.in_proc = 1;
        let declared;
        let p = match self.implicit_dim(p) {
            Some(with) => {
                declared = with;
                &declared
            }
            None => p,
        };
        self.procedure_text(p);
        self.in_proc = 0;
    }

    /// `p` with a `Dim` of the names it uses without declaring them, as VBA without `Option
    /// Explicit` makes them: variables of the procedure, `Empty` at first.
    fn implicit_dim(&self, p: &Proc) -> Option<Proc> {
        if self.implicit.is_empty() {
            return None;
        }
        let mut own: HashSet<String> = p.params.iter().map(|x| x.name.to_lowercase()).collect();
        each_stmt(&p.body, &mut |s| {
            if let StmtKind::Dim { vars, .. } | StmtKind::Const(vars) = &s.kind {
                own.extend(vars.iter().map(|v| v.name.to_lowercase()));
            }
        });
        let mut vars: Vec<VarDecl> = Vec::new();
        for line in self.lines.get(p.line..=p.end).unwrap_or_default() {
            for t in &line.toks {
                if let Tok::Word(w, suffix) = t {
                    let lower = w.to_lowercase();
                    if self.implicit.contains(&lower)
                        && !own.contains(&lower)
                        && !vars.iter().any(|v| v.name.eq_ignore_ascii_case(w))
                    {
                        vars.push(VarDecl {
                            name: w.clone(),
                            suffix: *suffix,
                            ty: None,
                            dims: None,
                            value: None,
                        });
                    }
                }
            }
        }
        if vars.is_empty() {
            return None;
        }
        let mut with = p.clone();
        with.body.insert(
            0,
            Stmt {
                kind: StmtKind::Dim {
                    vars,
                    is_static: false,
                },
                line: p.line,
                comment: None,
                blank_before: false,
            },
        );
        Some(with)
    }

    /// Run as it is: the locals of `p` whose `Class_Terminate` the conversion calls — each
    /// declared with `Dim` as a class of the project (or `Object`), set only to `New …` or
    /// `Nothing`, used only through its members (`x.Foo`), `With x`, `Is` and `TypeOf`
    /// (given to nothing that could keep it).
    fn owned_locals(&self, p: &Proc) -> Vec<String> {
        if !self.run {
            return Vec::new();
        }
        let mut candidates: Vec<String> = Vec::new();
        each_stmt(&p.body, &mut |s| {
            if let StmtKind::Dim { vars, .. } = &s.kind {
                for v in vars {
                    let Some(t) = &v.ty else { continue };
                    let lower = t.name.to_lowercase();
                    let builtin = matches!(
                        lower.as_str(),
                        "long"
                            | "integer"
                            | "byte"
                            | "single"
                            | "double"
                            | "currency"
                            | "string"
                            | "boolean"
                            | "date"
                            | "variant"
                            | "longlong"
                            | "longptr"
                            | "decimal"
                            | "collection"
                    );
                    if v.dims.is_none()
                        && !builtin
                        && !lower.contains('.')
                        && !self.structs.contains_key(&lower)
                        && !self.enums.contains_key(&lower)
                    {
                        candidates.push(v.name.to_lowercase());
                    }
                }
            }
        });
        let lines = self.lines.get(p.line + 1..=p.end).unwrap_or_default();
        candidates.retain(|name| {
            lines.iter().all(|line| {
                let toks = &line.toks;
                let declaration = toks
                    .first()
                    .is_some_and(|t| t.is_kw("Dim") || t.is_kw("Static"));
                toks.iter().enumerate().all(|(i, t)| {
                    let Tok::Word(w, _) = t else { return true };
                    if !w.eq_ignore_ascii_case(name) || declaration {
                        return true;
                    }
                    let before = i.checked_sub(1).and_then(|j| toks.get(j));
                    let after = toks.get(i + 1);
                    if after.is_some_and(|t| t.is_op(".") || t.is_kw("Is")) {
                        return true;
                    }
                    if before.is_some_and(|t| t.is_kw("With") || t.is_kw("Is") || t.is_kw("TypeOf"))
                    {
                        return true;
                    }
                    // `Set x = New C` / `Set x = Nothing`.
                    before.is_some_and(|t| t.is_kw("Set"))
                        && after.is_some_and(|t| t.is_op("="))
                        && toks
                            .get(i + 2)
                            .is_some_and(|t| t.is_kw("New") || t.is_kw("Nothing"))
                })
            })
        });
        candidates
    }

    fn procedure_text(&mut self, p: &Proc) {
        self.locals.clear();
        self.with_stack.clear();
        self.with_n = 0;
        self.loop_n = 0;
        self.loops.clear();
        self.result = None;
        self.result_type = None;
        self.result_used = false;
        let event = self.event_of(&p.name);
        if self.unsupported_event(&p.name) {
            self.todo(p.line, p.line, ras_i18n::tr!("RAS が対応していないイベントのプロシージャです（ふつうの関数にしました。イベントでは呼ばれません）", "a procedure of an event RAS does not support (made it an ordinary function; it is not called by the event)"));
        }
        // `Static` variables keep their values between calls: variables of the module, named
        // after the procedure.
        self.statics.clear();
        let mut statics = Vec::new();
        each_stmt(&p.body, &mut |s| {
            if let StmtKind::Dim { vars, is_static } = &s.kind {
                if *is_static || p.is_static {
                    statics.extend(vars.iter().cloned());
                }
            }
        });
        for v in &statics {
            let ty = self.ras_type(v.ty.as_ref(), v.suffix, v.dims.is_some());
            if v.dims.is_some() {
                self.array_vars.insert(v.name.to_lowercase());
            }
            let prefix = match p.kind.as_str() {
                "Get" | "Let" | "Set" => format!("{}{}", p.kind.to_ascii_lowercase(), p.name),
                _ => p.name.clone(),
            };
            let name = self.fresh(&format!("{prefix}_{}", v.name));
            let init = if v.ty.as_ref().is_some_and(|t| t.new) {
                format!(" = new {ty}()")
            } else if v.dims.is_some() {
                " = dynamicArray()".to_string()
            } else {
                String::new()
            };
            self.line(format!("let {name}: {ty}{init};"));
            self.statics.insert(v.name.to_lowercase());
            self.locals
                .insert(v.name.to_lowercase(), VarInfo { name, ty });
        }
        let assigned = assigned_names(&p.body);
        // The handler of an event procedure RAS generated takes the event's arguments as well.
        let exact = (event.is_some() && !matches!(self.target, Target::Standard))
            || self.handlers.contains_key(&p.name.to_lowercase());
        let mut params = Vec::new();
        for prm in &p.params {
            let name = Self::user_ident(&prm.name);
            self.exact_integer = exact;
            let ty = self.ras_type(prm.ty.as_ref(), prm.suffix, prm.array || prm.paramarray);
            let ty = self.dimensioned(ty, &prm.name);
            self.exact_integer = false;
            self.locals.insert(
                prm.name.to_lowercase(),
                VarInfo {
                    name: name.clone(),
                    ty: ty.clone(),
                },
            );
            // `ParamArray xs()`: a rest parameter (an array that starts at 0, as in VBA).
            if prm.paramarray {
                let info = VarInfo {
                    name: name.clone(),
                    ty: "any[]".into(),
                };
                self.locals.insert(prm.name.to_lowercase(), info);
                params.push(format!("...{name}: any[]"));
                continue;
            }
            // VBA passes by reference unless ByVal: kept only when the procedure assigns to it.
            // (An array is always passed by reference; its elements count as the array.)
            let lower = prm.name.to_lowercase();
            // A Variant (an array) stays by reference as VBA passes it: no copy of the array.
            // (An array of RAS is always passed by reference.)
            // An array that the procedure replaces (`ReDim`) is the caller's (E0324).
            let byref = prm.byval != Some(true)
                && !prm.paramarray
                && if ty.ends_with("[]") {
                    assigned.contains(&lower)
                } else {
                    (ty == "any" && event.is_none() && !prm.optional && prm.default.is_none())
                        || assigned.contains(&lower)
                        || (!Self::is_object_type(&ty) && assigned.contains(&format!("(){lower}")))
                };
            let mut s = format!("{}{name}", if byref { "byref " } else { "" });
            match (&prm.default, prm.optional) {
                (Some(d), _) => match self.expr(d) {
                    Ok((d, _)) => s.push_str(&format!(": {ty} = {d}")),
                    Err(_) => s.push_str(&format!("?: {ty}")),
                },
                (None, true) => s.push_str(&format!("?: {ty}")),
                (None, false) => s.push_str(&format!(": {ty}")),
            }
            params.push(s);
        }
        let header = match &event {
            Some((object, event)) => {
                let base = format!(
                    "{}{event}",
                    if object == "Workbook" || object == "Worksheet" {
                        "on".to_string()
                    } else {
                        names::js_name(object)
                    }
                );
                let name = match self.procs.get(&p.name.to_lowercase()) {
                    Some(info) => info.name.clone(),
                    None => self.fresh(&base),
                };
                self.line(format!("@on(\"{object}.{event}\")"));
                if matches!(self.target, Target::Class { .. }) {
                    format!("private {name}({})", params.join(", "))
                } else {
                    format!("function {name}({})", params.join(", "))
                }
            }
            None => {
                for (event, reentrant) in self
                    .handlers
                    .get(&p.name.to_lowercase())
                    .cloned()
                    .unwrap_or_default()
                {
                    self.line(if reentrant {
                        format!("@on(\"{event}\", {{ reentrant: true }})")
                    } else {
                        format!("@on(\"{event}\")")
                    });
                }
                let info = self
                    .procs
                    .get(&p.name.to_lowercase())
                    .cloned()
                    .unwrap_or(ProcInfo {
                        name: p.name.clone(),
                        is_function: false,
                        exported: false,
                        property: false,
                        params: 0,
                        param_types: Vec::new(),
                    });
                // A class: methods and accessors, each `private` or public; `Class_Initialize`
                // is the constructor. Elsewhere: functions and accessors of the file.
                let class = matches!(self.target, Target::Class { .. });
                // (Run as it is, `Class_Terminate` is called from outside: `vbaTerminate`.)
                let terminate = class && p.name.eq_ignore_ascii_case("Class_Terminate");
                let export = match (class, is_private(p.vis.as_deref())) {
                    (true, true) if terminate && self.run => "",
                    (true, true) => "private ",
                    (true, false) => "",
                    (false, _) if info.exported => "export ",
                    (false, _) => "",
                };
                let name = info.name.clone();
                let keyword = match p.kind.as_str() {
                    "Get" => "get ",
                    "Let" | "Set" => "set ",
                    _ if class => "",
                    _ => "function ",
                };
                let constructor = class && p.name.eq_ignore_ascii_case("Class_Initialize");
                if terminate && !self.run {
                    self.todo(p.line, p.line, ras_i18n::tr!("Class_Terminate には対応していません（ふつうのメソッドにしました。オブジェクトが破棄されるときには呼ばれません）", "Class_Terminate is not supported (made it an ordinary method; it is not called when the object is destroyed)"));
                }
                let ret = if p.kind == "Function" || p.kind == "Get" {
                    let t = self.ras_type(p.ret.as_ref(), p.suffix, p.ret_array);
                    let t = self.dimensioned(t, &p.name);
                    // (VBA does not tell `Result` from `result`: a variable of that name
                    // declared in the body counts.)
                    // (Nor a variable of the module: the function would not see it any more.)
                    let mut declared = self.locals.contains_key("result")
                        || self.module_vars.contains_key("result");
                    each_stmt(&p.body, &mut |s| {
                        if let StmtKind::Dim { vars, .. } | StmtKind::Const(vars) = &s.kind {
                            declared |= vars.iter().any(|v| v.name.eq_ignore_ascii_case("result"));
                        }
                    });
                    // The VBA editor spells a name one way in the whole project: the variable
                    // is spelled as the project spells `result` (`Result`), or RAS takes the
                    // two spellings for two names that VBA cannot tell apart (E0430).
                    let result = if declared {
                        "ras_result".to_string()
                    } else {
                        self.spelling("result")
                    };
                    self.result = Some((p.name.to_lowercase(), result));
                    self.result_type = Some(t.clone());
                    format!(": {t}")
                } else {
                    // A Sub that calls itself needs its return type written (E0330).
                    let lower = p.name.to_lowercase();
                    let lines = self.lines;
                    let mut recursive = false;
                    each_stmt(&p.body, &mut |s| {
                        recursive |= lines[s.line]
                            .toks
                            .iter()
                            .any(|t| matches!(t, Tok::Word(w, _) if w.to_lowercase() == lower));
                    });
                    if recursive && keyword != "set " && !constructor {
                        ": void".to_string()
                    } else {
                        String::new()
                    }
                };
                if constructor {
                    "constructor()".to_string()
                } else {
                    format!("{export}{keyword}{name}({}){ret}", params.join(", "))
                }
            }
        };
        let ret_ty = header.rsplit_once("): ").map(|(_, t)| t.to_string());
        self.line(format!("{header} {{"));
        self.indent += 1;
        let start = self.out.len();
        self.in_proc = 2;
        // Run as it is: a procedure whose conversion does not compile and that cannot stay VBA.
        if self.run
            && self.keep.contains(&p.name.to_lowercase())
            && (matches!(self.target, Target::Class { .. })
                || matches!(p.kind.as_str(), "Get" | "Let" | "Set"))
        {
            let reason = ras_i18n::tr!(
                "変換した結果をコンパイルできませんでした",
                "its conversion did not compile"
            );
            self.line(format!("// VBA: {reason}"));
            self.stubs.push(Stub {
                line: self.out.len(),
                reason: reason.to_string(),
                source: self.lines[p.line]
                    .src
                    .lines()
                    .next()
                    .unwrap_or_default()
                    .trim()
                    .to_string(),
                raises: true,
            });
            let message = ras_i18n::trf!(
                "VBA のプロシージャ `{}` は変換できないため実行できません（{reason}）",
                "The VBA procedure `{}` could not be converted and cannot run ({reason})",
                p.name
            );
            self.line(format!("throw new Error({});", string_literal(&message)));
            self.indent -= 1;
            self.line("}");
            self.result = None;
            return;
        }
        let body = jumps(restructure(&p.body, true), false);
        // The objects the procedure's own locals hold are let go of when it ends, as VBA's
        // reference counting lets go of them (`Class_Terminate`), however it ends.
        self.owned = self.owned_locals(p);
        let finally = !self.owned.is_empty();
        if finally {
            // (Declared before the `try`, for the `finally` to see them.)
            let mut decls: Vec<VarDecl> = Vec::new();
            each_stmt(&body, &mut |s| {
                if let StmtKind::Dim { vars, .. } = &s.kind {
                    decls.extend(
                        vars.iter()
                            .filter(|v| self.owned.contains(&v.name.to_lowercase()))
                            .cloned(),
                    );
                }
            });
            let at = Stmt {
                kind: StmtKind::Nothing,
                line: p.line,
                comment: None,
                blank_before: false,
            };
            self.var_decls(&decls, &at);
            self.statics
                .extend(decls.iter().map(|v| v.name.to_lowercase()));
            self.line("try {");
            self.indent += 1;
        }
        let owned: Vec<String> = self
            .owned
            .iter()
            .map(|n| {
                self.locals
                    .get(n)
                    .map_or_else(|| n.clone(), |v| v.name.clone())
            })
            .collect();
        if self.run && unstructured(&body) {
            // What the blocks of RAS cannot say runs as a state machine.
            self.machine(&p.body);
        } else {
            // A variable of VBA belongs to the whole procedure wherever its `Dim` stands; one
            // declared inside a block (an `If`, a loop, what became a `try`) is declared here.
            let top: HashSet<String> = body
                .iter()
                .filter_map(|s| match &s.kind {
                    StmtKind::Dim { vars, .. } => Some(vars.iter().map(|v| v.name.to_lowercase())),
                    _ => None,
                })
                .flatten()
                .collect();
            let mut nested: Vec<VarDecl> = Vec::new();
            each_stmt(&body, &mut |s| {
                if let StmtKind::Dim { vars, .. } = &s.kind {
                    nested.extend(
                        vars.iter()
                            .filter(|v| !top.contains(&v.name.to_lowercase()))
                            .cloned(),
                    );
                }
            });
            nested.retain(|v| !self.statics.contains(&v.name.to_lowercase()));
            if !nested.is_empty() {
                let at = Stmt {
                    kind: StmtKind::Nothing,
                    line: p.line,
                    comment: None,
                    blank_before: false,
                };
                self.var_decls(&nested, &at);
                self.statics
                    .extend(nested.iter().map(|v| v.name.to_lowercase()));
            }
            self.block(&body);
        }
        if finally {
            self.indent -= 1;
            self.line("} finally {");
            for name in &owned {
                self.line(format!("    vbaTerminate({name});"));
            }
            self.line("}");
        }
        self.owned.clear();
        if let (Some((_, result)), Some(t)) = (self.result.clone(), ret_ty) {
            if self.result_used {
                let init = match t.as_str() {
                    "int" | "short" | "byte" | "long" | "currency" | "ptr" => " = 0",
                    "float" | "double" => " = 0.0",
                    "string" => " = \"\"",
                    "boolean" => " = false",
                    t if t.ends_with("[]") => " = []",
                    _ if p.ret_array => " = dynamicArray()",
                    _ => "",
                };
                self.out.insert(
                    start,
                    format!("{}let {result}: {t}{init};", "    ".repeat(self.indent)),
                );
                if !self
                    .out
                    .last()
                    .is_some_and(|l| l.trim_start().starts_with("return "))
                {
                    self.line(format!("return {result};"));
                }
            }
        }
        self.indent -= 1;
        // (The end of the function is the `End Sub` of the VBA.)
        self.vba_at(p.end);
        self.line("}");
        self.result = None;
    }
}

/// A loop of VBA being emitted.
pub(super) struct LoopCtx {
    /// `For` / `For Each` (not `Do`).
    pub(super) is_for: bool,
    /// Its label, when a statement inside leaves or continues it across another loop.
    pub(super) label: Option<String>,
    /// The blocks and loops made of `GoTo` (`jumps`) open inside it.
    pub(super) pseudo: usize,
}

/// `text` as a string literal of RAS.
pub(super) fn string_literal(text: &str) -> String {
    let mut out = String::from("\"");
    for c in text.chars() {
        match c {
            '"' | '\\' => {
                out.push('\\');
                out.push(c);
            }
            '\n' | '\r' | '\t' => out.push(' '),
            c => out.push(c),
        }
    }
    out.push('"');
    out
}

/// Whether `[w]` in an expression is a name written in brackets (`[_Default]`, `[My Name]`)
/// rather than the shorthand of `Evaluate`: a cell (`[A1]`) or anything with a reference's or a
/// formula's characters (`[A1:B3]`, `[Sheet1!A1]`, `[SUM(A1:A3)]`) is a formula.
pub(super) fn is_bracketed_name(w: &str) -> bool {
    let cell = {
        let t = w.trim_start_matches('$');
        let letters = t.chars().take_while(|c| c.is_ascii_alphabetic()).count();
        let rest = t[letters..].trim_start_matches('$');
        (1..=3).contains(&letters) && !rest.is_empty() && rest.chars().all(|c| c.is_ascii_digit())
    };
    !cell
        && !w.trim().is_empty()
        && !w.chars().any(|c| {
            matches!(
                c,
                ':' | '!'
                    | '$'
                    | '('
                    | ')'
                    | ','
                    | '"'
                    | '+'
                    | '-'
                    | '*'
                    | '/'
                    | '^'
                    | '&'
                    | '='
                    | '<'
                    | '>'
                    | '{'
                    | '}'
                    | '#'
                    | '\''
            )
        })
}

/// `[formula]` as `` fx`formula` ``.
pub(super) fn formula_string(f: &str) -> String {
    let mut out = String::from("fx`");
    let mut chars = f.chars().peekable();
    while let Some(ch) = chars.next() {
        match ch {
            '`' | '\\' => {
                out.push('\\');
                out.push(ch);
            }
            '$' if chars.peek() == Some(&'{') => out.push_str("\\$"),
            other => out.push(other),
        }
    }
    out.push('`');
    out
}

/// A RAS string literal.
pub(super) fn ras_string(s: &str) -> String {
    let mut out = String::from("\"");
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            other => out.push(other),
        }
    }
    out.push('"');
    out
}
