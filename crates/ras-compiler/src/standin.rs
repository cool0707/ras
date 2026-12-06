//! What a program uses that the stand-in for Excel does not have (`ras check --target stand-in`).
//!
//! Without Excel (`ras run`, `ras test`, the debug run on macOS and Linux) the program works on
//! the stand-in of the debug run time (spec §14.10.8). A member it does not implement raises
//! error 438 there, an operation that needs Excel itself 445, a COM object it cannot make 429 —
//! found only when that line runs. These warnings tell before.
//!
//! What the stand-in has is `stdlib/standin.json`, listed from its implementation by
//! `tools/standin/members.js`.

use std::collections::{HashMap, HashSet};
use std::sync::OnceLock;

use ras_syntax::ast::{Expr, ExprKind, Ident, Span};

use crate::astutil::{visit_module, Visit};
use crate::diag::{Diagnostic, Severity};
use crate::model::*;
use crate::refs::Target;

const MEMBERS_JSON: &str = include_str!("../stdlib/standin.json");

struct Members {
    members: HashSet<String>,
    excel: HashSet<String>,
    /// A format (`Font`, `Interior`, `PageSetup`…): it takes every setting, and saves in the
    /// workbook only these (the others it remembers while the program runs).
    saved: Option<HashSet<String>>,
}

/// The objects of the stand-in by the name of their Excel class, names in lower case.
fn table() -> &'static HashMap<String, Members> {
    static TABLE: OnceLock<HashMap<String, Members>> = OnceLock::new();
    TABLE.get_or_init(|| {
        let v: serde_json::Value = serde_json::from_str(MEMBERS_JSON).unwrap_or_default();
        let set = |x: &serde_json::Value| {
            x.as_array()
                .map(|a| {
                    a.iter()
                        .filter_map(|s| s.as_str().map(str::to_lowercase))
                        .collect()
                })
                .unwrap_or_default()
        };
        v.as_object()
            .map(|o| {
                o.iter()
                    .map(|(k, m)| {
                        (
                            k.clone(),
                            Members {
                                members: set(&m["members"]),
                                excel: set(&m["excel"]),
                                saved: m.get("saved").map(set),
                            },
                        )
                    })
                    .collect()
            })
            .unwrap_or_default()
    })
}

/// The object of the stand-in for a host class of Excel or Office, by its class's name
/// (`Excel.Worksheets` are its `Sheets`).
fn stand_in_class(def: &ClassDef) -> Option<&'static str> {
    if def.kind != ClassKind::Host {
        return None;
    }
    let name = match (def.namespace.as_deref(), def.name.as_str()) {
        (Some("Excel"), "Worksheets") => "Sheets",
        (Some("Excel"), "WorksheetFunction") => return Some("WorksheetFunction"),
        (Some("Excel" | "Office"), n) => n,
        _ => return None,
    };
    table().get_key_value(name).map(|(k, _)| k.as_str())
}

/// A class of Excel the stand-in has no object for (`Chart`): a value of it is never had on
/// the stand-in.
fn absent_class(def: &ClassDef) -> bool {
    def.kind == ClassKind::Host
        && def.namespace.as_deref() == Some("Excel")
        && stand_in_class(def).is_none()
}

/// The classes of Excel the stand-in has no object for (`Excel.Chart`…), by name.
pub fn absent_classes(prog: &Program) -> Vec<String> {
    let mut v: Vec<String> = prog
        .classes
        .iter()
        .filter(|d| absent_class(d))
        .map(|d| format!("Excel.{}", d.name))
        .collect();
    v.sort();
    v.dedup();
    v
}

/// The ProgIDs the run time makes without COM.
const CREATABLE: &[&str] = &[
    "scripting.filesystemobject",
    "scripting.dictionary",
    "vbscript.regexp",
    "adodb.stream",
    "excel.application",
];

/// The literal `pathName` and `className` of `getObject(...)` (by position or by name).
fn get_object_args(args: &[Expr]) -> (Option<&str>, Option<&str>) {
    let (mut path, mut class) = (None, None);
    for (i, a) in args.iter().enumerate() {
        let (slot, value) = match &a.kind {
            ExprKind::NamedArg { name, value, .. } => (
                if name.text.eq_ignore_ascii_case("className") {
                    1
                } else {
                    0
                },
                value.peel(),
            ),
            _ => (i, a.peel()),
        };
        if let ExprKind::Str(s) = &value.kind {
            match slot {
                0 => path = Some(s.as_str()),
                1 => class = Some(s.as_str()),
                _ => {}
            }
        }
    }
    (path, class)
}

/// Whether a member works on the Excel stand-in (`ras run`, `ras test`, the debug run without Excel).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Availability {
    /// The stand-in has it.
    Available,
    /// The stand-in does not have it (run-time error 438; 445 for a function of VBA).
    Missing,
    /// It needs Excel itself (run-time error 445).
    NeedsExcel,
    /// A setting of a format: taken, but not saved in the workbook.
    NotSaved,
    /// A worksheet function the stand-in does not calculate (run-time error 438).
    NotCalculated,
}

impl Availability {
    /// A short description, in the display language.
    pub fn describe(self) -> &'static str {
        match self {
            Availability::Available => ras_i18n::tr!("使える", "available"),
            Availability::Missing => {
                ras_i18n::tr!("無い（実行時エラー 438）", "missing (run-time error 438)")
            }
            Availability::NeedsExcel => ras_i18n::tr!(
                "Excel が必要（実行時エラー 445）",
                "needs Excel (run-time error 445)"
            ),
            Availability::NotSaved => ras_i18n::tr!(
                "設定できるがブックに保存されない",
                "can be set, but is not saved in the workbook"
            ),
            Availability::NotCalculated => ras_i18n::tr!(
                "計算できない（実行時エラー 438）",
                "not calculated (run-time error 438)"
            ),
        }
    }

    /// The key in machine-readable output.
    pub fn key(self) -> &'static str {
        match self {
            Availability::Available => "available",
            Availability::Missing => "missing",
            Availability::NeedsExcel => "needs-excel",
            Availability::NotSaved => "not-saved",
            Availability::NotCalculated => "not-calculated",
        }
    }
}

/// How the stand-in's object `class` has member `host`, when the stand-in has that object.
fn member_status(functions: &HashSet<String>, class: &str, host: &str) -> Option<Availability> {
    let lower = host.to_lowercase();
    if class == "WorksheetFunction" || (class == "Application" && functions.contains(&lower)) {
        let calculated = crate::formula::lookup(&host.replace('_', ".")).is_some();
        return Some(if calculated {
            Availability::Available
        } else {
            Availability::NotCalculated
        });
    }
    let m = table().get(class)?;
    if let Some(saved) = &m.saved {
        let item = class == "Borders" && matches!(lower.as_str(), "item" | "count");
        return Some(if item || saved.contains(&lower) {
            Availability::Available
        } else {
            Availability::NotSaved
        });
    }
    if class == "Application" && lower == "run" {
        return Some(Availability::NeedsExcel);
    }
    if m.excel.contains(&lower) {
        return Some(Availability::NeedsExcel);
    }
    Some(if m.members.contains(&lower) {
        Availability::Available
    } else {
        Availability::Missing
    })
}

/// The functions of `Excel.WorksheetFunction` (lower case): `Application` has them too.
fn worksheet_functions(prog: &Program) -> HashSet<String> {
    prog.namespaces
        .get("Excel")
        .and_then(|ns| match ns.get("WorksheetFunction") {
            Some(Sym::Class(c)) => Some(
                prog.classes[*c]
                    .methods
                    .iter()
                    .map(|&f| prog.fns[f].vba_name().to_lowercase())
                    .collect(),
            ),
            _ => None,
        })
        .unwrap_or_default()
}

/// Whether host function `f` works on the stand-in, when the stand-in models it.
pub fn fn_availability(prog: &Program, f: FnId) -> Option<Availability> {
    let d = &prog.fns[f];
    match d.kind {
        FnKind::Host { class: Some(c) } => {
            if absent_class(&prog.classes[c]) {
                return Some(Availability::Missing);
            }
            let class = stand_in_class(&prog.classes[c])?;
            member_status(&worksheet_functions(prog), class, d.vba_name())
        }
        FnKind::Host { class: None } => match prog.modules[d.module].key.as_str() {
            "excel.d" => member_status(&worksheet_functions(prog), "Application", d.vba_name()),
            "vba.d" => member_status(&HashSet::new(), "VBA", d.vba_name()),
            _ if prog.modules[d.module].kind == ModuleKind::TypeDef
                && !prog.modules[d.module].rel_path.starts_with("<stdlib>/") =>
            {
                Some(Availability::NeedsExcel)
            }
            _ => None,
        },
        _ => None,
    }
}

/// Whether property `i` of host class `c` works on the stand-in, when the stand-in models it.
pub fn field_availability(prog: &Program, c: ClassId, i: usize) -> Option<Availability> {
    if absent_class(&prog.classes[c]) {
        return Some(Availability::Missing);
    }
    let class = stand_in_class(&prog.classes[c])?;
    member_status(
        &worksheet_functions(prog),
        class,
        prog.classes[c].fields[i].emitted_name(),
    )
}

/// Whether what `res` names works on the stand-in, when the stand-in models it.
pub fn availability(prog: &Program, res: &Res) -> Option<Availability> {
    match res {
        Res::Field(c, i) => field_availability(prog, *c, *i),
        Res::Fn(f) | Res::Method(f) => fn_availability(prog, *f),
        Res::Property { get, set } => fn_availability(prog, get.or(*set)?),
        _ => None,
    }
}

/// Whether host class `c` is an object the stand-in models.
pub fn models_class(prog: &Program, c: ClassId) -> bool {
    stand_in_class(&prog.classes[c]).is_some()
}

struct Walker<'p> {
    prog: &'p Program,
    module: ModuleId,
    /// The functions of `Excel.WorksheetFunction`: `Application` has them too.
    functions: &'p HashSet<String>,
    seen: HashSet<(u32, &'static str)>,
    out: Vec<Diagnostic>,
}

impl Walker<'_> {
    fn warn(&mut self, span: Span, code: &'static str, message: String) {
        if self.seen.insert((u32::from(span.start()), code)) {
            self.out.push(Diagnostic {
                severity: Severity::Warning,
                code,
                message,
                module: Some(self.module),
                span,
            });
        }
    }

    /// A member `host` (the type library's spelling) of the stand-in's object `class`, written `shown`.
    fn member(&mut self, span: Span, class: &str, host: &str, shown: &str) {
        let Some(status) = member_status(self.functions, class, host) else {
            return;
        };
        let lower = host.to_lowercase();
        match status {
            Availability::Available => {}
            Availability::NotCalculated => {
                self.warn(span, "W0510", ras_i18n::trf!("`{shown}` は Excel 互換レイヤーでは計算できません（RAS 上の実行では実行時エラー 438 になります）", "`{shown}` is not calculated by the Excel stand-in (when running on RAS it raises run-time error 438)"));
            }
            Availability::NotSaved => {
                self.warn(span, "W0513", ras_i18n::trf!("`{shown}` は Excel 互換レイヤーではブックに保存されません（実行中に設定した値を返すだけで、ブックの元の値は読めません）", "`{shown}` is not saved in the workbook by the Excel stand-in (it only gives back what was set while the program runs, not what the workbook has)"));
            }
            Availability::NeedsExcel if class == "Application" && lower == "run" => {
                self.warn(span, "W0511", ras_i18n::trf!("`{shown}`（手書き VBA の実行）には Excel が必要です（RAS 上の実行では実行時エラー 445 になります）。テストでは `mockRun`、`ras run` では `--replace-run` で置き換えられます", "`{shown}` (running hand-written VBA) needs Excel (when running on RAS it raises run-time error 445). Replace it with `mockRun` in tests and `--replace-run` in `ras run`"));
            }
            Availability::NeedsExcel => {
                self.warn(
                    span,
                    "W0511",
                    ras_i18n::trf!(
                        "`{shown}` には Excel が必要です（RAS 上の実行では実行時エラー 445 になります）",
                        "`{shown}` needs Excel (when running on RAS it raises run-time error 445)"
                    ),
                );
            }
            Availability::Missing => {
                let msg = if class == "VBA" {
                    ras_i18n::trf!(
                        "`{shown}` は RAS 上の実行では使えません（実行時エラー 445 になります）",
                        "`{shown}` is not available when running on RAS (it raises run-time error 445)"
                    )
                } else {
                    ras_i18n::trf!("`{shown}` は Excel 互換レイヤーの `{class}` にありません（RAS 上の実行では実行時エラー 438 になります）", "`{shown}` is not in the Excel stand-in's `{class}` (when running on RAS it raises run-time error 438)")
                };
                self.warn(span, "W0510", msg);
            }
        }
    }

    /// The integer an argument is, when it is written as one (a number or a member of an enum).
    fn int(&self, e: &Expr) -> Option<i128> {
        let e = e.peel();
        if let Some(n) = crate::collect::const_int(e) {
            return Some(n);
        }
        match self.prog.modules[self.module].info.res.get(&e.id) {
            Some(Res::EnumMember(en, i)) => Some(self.prog.enums[*en].members[*i].value as i128),
            _ => None,
        }
    }

    /// What the stand-in cannot do by the values of the arguments of a call of the host's
    /// method `f` (`ws.move()` makes a new workbook; filtering and sorting by colour).
    fn arguments(&mut self, span: Span, f: FnId, args: &[Expr]) {
        let prog = self.prog;
        let d = &prog.fns[f];
        let FnKind::Host { class: Some(c) } = d.kind else {
            return;
        };
        let class = &prog.classes[c];
        if class.namespace.as_deref() != Some("Excel") {
            return;
        }
        // The argument for the parameter `index` (named `name`), if it is given.
        let arg = |index: usize, name: &str| -> Option<&Expr> {
            for a in args {
                if let ExprKind::NamedArg { name: n, value, .. } = &a.kind {
                    if n.text.eq_ignore_ascii_case(name) {
                        return Some(value);
                    }
                }
            }
            args.get(index)
                .filter(|a| !matches!(a.kind, ExprKind::NamedArg { .. }))
        };
        let method = d.vba_name();
        match (class.name.as_str(), method) {
            ("Range", "AutoFilter") => {
                let op = arg(2, "operator").and_then(|e| self.int(e));
                if op.is_some_and(|op| (8..=10).contains(&op)) {
                    self.warn(span, "W0514", ras_i18n::trf!("色・アイコンによるフィルターは Excel 互換レイヤーにありません（RAS 上の実行では実行時エラー 1004 になります）", "Filtering by colour or icon is not in the Excel stand-in (when running on RAS it raises run-time error 1004)"));
                }
            }
            ("SortFields", "Add" | "Add2") => {
                let on = arg(1, "sortOn").and_then(|e| self.int(e));
                if on.is_some_and(|on| on != 0) {
                    self.warn(span, "W0514", ras_i18n::trf!("値以外（色・アイコン）による並べ替えは Excel 互換レイヤーにありません（RAS 上の実行では実行時エラー 1004 になります）", "Sorting by anything but values (colours, icons) is not in the Excel stand-in (when running on RAS it raises run-time error 1004)"));
                }
            }
            _ => {}
        }
    }

    /// Whether `name` (as `Application.Run` takes it: `Module.proc`, `proc`, `'Book.xlsm'!Module.proc`)
    /// is a function of the project's own modules.
    fn is_project_macro(&self, name: &str) -> bool {
        let name = name.rsplit('!').next().unwrap_or(name).trim();
        let (module, proc) = match name.rsplit_once('.') {
            Some((m, p)) => (Some(m), p),
            None => (None, name),
        };
        self.prog.fns.iter().any(|d| {
            let md = &self.prog.modules[d.module];
            md.kind == ModuleKind::User
                && d.name.eq_ignore_ascii_case(proc)
                && module.is_none_or(|m| md.vba_name.eq_ignore_ascii_case(m))
        })
    }

    fn host_fn(&mut self, span: Span, f: FnId) {
        let prog = self.prog;
        let d = &prog.fns[f];
        match d.kind {
            FnKind::Host { class: Some(c) } => {
                if let Some(class) = stand_in_class(&prog.classes[c]) {
                    self.member(span, class, d.vba_name(), &d.name);
                }
            }
            FnKind::Host { class: None } => match prog.modules[d.module].key.as_str() {
                "excel.d" => self.member(span, "Application", d.vba_name(), &d.name),
                "vba.d" => self.member(span, "VBA", d.vba_name(), &d.name),
                // Declared in the project's own type definitions: a procedure of the workbook.
                _ if prog.modules[d.module].kind == ModuleKind::TypeDef
                    && !prog.modules[d.module].rel_path.starts_with("<stdlib>/") =>
                {
                    self.warn(span, "W0511", ras_i18n::trf!("`{}`（手書き VBA）には Excel が必要です（RAS 上の実行では実行時エラー 445 になります）。テストでは `mockRun`、`ras run` では `--replace-run` で置き換えられます", "`{}` (hand-written VBA) needs Excel (when running on RAS it raises run-time error 445). Replace it with `mockRun` in tests and `--replace-run` in `ras run`", d.name));
                }
                _ => {}
            },
            _ => {}
        }
    }
}

impl<'a> Visit<'a> for Walker<'_> {
    /// A type of Excel the stand-in has no object for (`Excel.Chart`), written in the program:
    /// a value of it is had only from Excel.
    fn named_type(&mut self, path: &'a [Ident], span: Span, tps: &[&'a str]) {
        let Some(Target::Class(c)) = crate::refs::type_target(self.prog, self.module, path, tps)
        else {
            return;
        };
        if absent_class(&self.prog.classes[c]) {
            let shown = format!("Excel.{}", self.prog.classes[c].name);
            self.warn(span, "W0510", ras_i18n::trf!("`{shown}` は Excel 互換レイヤーにありません（RAS 上の実行ではこのオブジェクトを得られず、メンバーを使うと実行時エラーになります）", "`{shown}` is not in the Excel stand-in (when running on RAS no such object is had, and using its members raises a run-time error)"));
        }
    }

    fn expr(&mut self, e: &'a Expr) {
        let prog = self.prog;
        let info = &prog.modules[self.module].info;
        match &e.kind {
            ExprKind::Member { name, .. } => match info.res.get(&e.id) {
                Some(Res::Field(c, i)) => {
                    if let Some(class) = stand_in_class(&prog.classes[*c]) {
                        let f = &prog.classes[*c].fields[*i];
                        self.member(name.span, class, f.emitted_name(), &f.name);
                    }
                }
                Some(Res::Method(f) | Res::Fn(f)) => self.host_fn(name.span, *f),
                _ => {}
            },
            ExprKind::Name(id) => match info.res.get(&e.id) {
                Some(Res::Fn(f)) => self.host_fn(id.span, *f),
                Some(Res::Global(v)) => {
                    let d = &prog.vars[*v];
                    // (The sheets' code names and the forms are globals too, of the project.)
                    let own = prog
                        .context
                        .sheet_code_names
                        .iter()
                        .any(|n| n.eq_ignore_ascii_case(&d.name))
                        || prog
                            .context
                            .forms
                            .iter()
                            .any(|f| f.name.eq_ignore_ascii_case(&d.name));
                    if d.declared
                        && !own
                        && prog.modules[d.module].key == "excel.d"
                        && !matches!(d.vba_name(), "Application" | "ThisWorkbook")
                    {
                        self.member(id.span, "Application", d.vba_name(), &d.name);
                    }
                }
                _ => {}
            },
            ExprKind::Call { callee, args, .. } => {
                if let Some(CallTarget::Host(f) | CallTarget::Method(f)) =
                    info.calls.get(&e.id).map(|c| &c.target)
                {
                    let at = match &callee.kind {
                        ExprKind::Member { name, .. } => name.span,
                        _ => callee.span,
                    };
                    self.arguments(at, *f, args);
                    // `application.run("Module.proc")` of a macro of the project runs on RAS too:
                    // not the warning of hand-written VBA (its member is visited after this).
                    let run = &prog.fns[*f];
                    if run.vba_name() == "Run"
                        && prog.modules[run.module].key == "excel.d"
                        && matches!(args.first().map(|a| &a.peel().kind), Some(ExprKind::Str(s)) if self.is_project_macro(s))
                    {
                        self.seen.insert((u32::from(at.start()), "W0511"));
                    }
                }
                // createObject("ADODB.Connection")
                let is_create = matches!(info.calls.get(&e.id).map(|c| &c.target), Some(CallTarget::Host(f)) if prog.fns[*f].vba_name() == "CreateObject" && prog.modules[prog.fns[*f].module].key == "vba.d");
                if let (true, Some(ExprKind::Str(id))) =
                    (is_create, args.first().map(|a| &a.peel().kind))
                {
                    if !CREATABLE.contains(&id.trim().to_lowercase().as_str()) {
                        self.warn(callee.span, "W0512", ras_i18n::trf!("`createObject(\"{id}\")` は RAS 上の実行では作成できません（実行時エラー 429 になります）。テストでは `mockCreateObject`、`ras run` では `--replace-object` で置き換えられます", "`createObject(\"{id}\")` cannot be created when running on RAS (it raises run-time error 429). Replace it with `mockCreateObject` in tests and `--replace-object` in `ras run`"));
                    }
                }
                // getObject(className: "Word.Application"): on RAS only Excel (and, with the
                // path "", what createObject makes).
                let is_get = matches!(info.calls.get(&e.id).map(|c| &c.target), Some(CallTarget::Host(f)) if prog.fns[*f].vba_name() == "GetObject" && prog.modules[prog.fns[*f].module].key == "vba.d");
                if is_get {
                    let (path, class) = get_object_args(args);
                    if let Some(id) = class {
                        let lower = id.trim().to_lowercase();
                        let creates = path == Some("") && CREATABLE.contains(&lower.as_str());
                        if !lower.starts_with("excel.") && !creates {
                            self.warn(callee.span, "W0512", ras_i18n::trf!("`getObject` の `\"{id}\"` は RAS 上の実行では得られません（実行時エラー 429 になります。RAS 上で得られるのは Excel のオブジェクトと、パスが \"\" のとき createObject で作れるもの）", "`getObject` of `\"{id}\"` cannot be got when running on RAS (it raises run-time error 429; on RAS only Excel's objects, and with the path \"\" what createObject makes, can be got)"));
                        }
                    }
                }
            }
            ExprKind::New { .. } => {
                if let Type::Class(c, _) = info.ty(e.id) {
                    let d = &prog.classes[c];
                    if d.kind == ClassKind::Host {
                        let id =
                            format!("{}.{}", d.namespace.as_deref().unwrap_or_default(), d.name);
                        if !CREATABLE.contains(&id.to_lowercase().as_str())
                            && id != "VBA.Collection"
                        {
                            self.warn(e.span, "W0512", ras_i18n::trf!("`new {id}()` は RAS 上の実行では作成できません（実行時エラー 429 になります）。テストでは `mockCreateObject`、`ras run` では `--replace-object` で置き換えられます", "`new {id}()` cannot be created when running on RAS (it raises run-time error 429). Replace it with `mockCreateObject` in tests and `--replace-object` in `ras run`"));
                        }
                    }
                }
            }
            _ => {}
        }
    }
}

/// The warnings for the modules of the project (its tests included, when they are loaded).
pub fn check(prog: &Program) -> Vec<Diagnostic> {
    let functions = worksheet_functions(prog);
    let mut out = Vec::new();
    for m in 0..prog.modules.len() {
        if prog.modules[m].kind != ModuleKind::User {
            continue;
        }
        let mut w = Walker {
            prog,
            module: m,
            functions: &functions,
            seen: HashSet::new(),
            out: Vec::new(),
        };
        visit_module(&prog.modules[m].ast, &mut w);
        out.append(&mut w.out);
    }
    // What runs on RAS but may give another result than VBA (I0520).
    out.extend(crate::precision::check(prog));
    out
}
