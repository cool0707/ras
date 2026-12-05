//! Lowering: typed AST → VBA AST.
//!
//! One `VModule` is produced per RAS module / class instantiation, plus the
//! document-module code for event handlers and the generated init glue.

mod bulk;
mod events;
pub(crate) mod expr;
pub(crate) mod fields;
mod fusion;
mod rows;
mod stmt;
mod testapi;

use std::collections::{HashMap, HashSet};

use ras_syntax::ast::{self, Expr, ExprId, InlineMode, PassMode, Span, Visibility};

use crate::check::const_value;
use crate::config::Config;
use crate::diag::{Diagnostic, Severity};
use crate::model::*;
use crate::names;
use crate::vba::name as vname;
use crate::vba::*;

pub struct Lowered {
    pub modules: Vec<VModule>,
    pub diagnostics: Vec<Diagnostic>,
    pub notes: Vec<(ModuleId, OptNote)>,
    /// Names of macro entry points (`Module.proc`).
    pub macros: Vec<String>,
    /// The RAS function of each procedure built from one, by (VBA module, procedure) name
    /// (lowercase): where the size check of the procedure points (spec §13.8).
    pub procs: HashMap<(String, String), ProcOrigin>,
}

/// The RAS function a VBA procedure was built from, and the inline expansions in it.
#[derive(Clone, Debug)]
pub struct ProcOrigin {
    pub module: ModuleId,
    pub span: Span,
    pub function: String,
    /// (function, size in bytes as `vba::code_size` counts) of each inline expansion made in
    /// the procedure itself (not those inside another expansion), in order.
    pub inlined: Vec<(String, usize)>,
}

#[derive(Clone, Debug)]
pub(crate) enum Binding {
    /// A VBA variable.
    Var(String),
    /// Direct substitution (inlined arguments, fused lambda parameters, captured values).
    Expr(VExpr),
}

pub(crate) struct Frame {
    /// Module whose `TypeInfo` describes the code being lowered.
    pub module: ModuleId,
    pub fn_id: Option<FnId>,
    pub env: HashMap<String, Type>,
    pub locals: HashMap<LocalId, Binding>,
    /// Value of `this` in class methods.
    pub this: Option<VExpr>,
    /// Inline instance number: locals are named `ras_inl{N}_{name}`.
    pub inl: Option<u32>,
}

pub(crate) enum RetMode {
    /// Assign to the procedure name, then `Exit` (or jump to the exit label).
    Proc,
    /// Inlined body / fused lambda block: assign to `var`, jump to `label` unless in tail position.
    Inline {
        var: Option<String>,
        ty: Type,
        label: String,
        used: bool,
        tries_base: usize,
    },
}

#[derive(Clone, PartialEq)]
pub(crate) enum LoopKind {
    For,
    Do,
    Switch,
}

pub(crate) struct Breakable {
    pub kind: LoopKind,
    /// RAS label (`outer: for ...`).
    pub label: Option<String>,
    pub break_label: Option<String>,
    pub continue_label: Option<String>,
    /// `tries.len()` when the loop was entered.
    pub tries_base: usize,
}

pub(crate) enum PendingExit {
    Return,
    Jump(String, usize),
    Rethrow,
}

pub(crate) enum TryKind {
    /// `On Error Resume Next` region.
    ResumeNext,
    /// try/catch without finally (only `ras_tryId` needs restoring).
    Catch,
    /// A region whose exits must run a `finally` block first.
    Finally {
        label: String,
        exit_var: String,
        pending: Vec<PendingExit>,
    },
}

pub(crate) struct TryCtx {
    pub kind: TryKind,
    /// `ras_tryId` value to restore when leaving the region.
    pub outer_id: u32,
}

#[derive(Default)]
pub(crate) struct ProcCtx {
    pub emit_module: ModuleId,
    pub in_class: bool,
    /// The VBA type of `this` (the class, or the form / sheet / `ThisWorkbook` module), when
    /// there is one: a closure keeps `this` in a field of that type, so that it can call the
    /// `Friend` members (a form's `RAS_Close`), which late binding cannot reach.
    pub this_vba: Option<String>,
    /// Lower-cased names already used in this procedure.
    pub names: HashSet<String>,
    pub locals: Vec<(String, String, bool)>,
    pub frames: Vec<Frame>,
    pub rets: Vec<RetMode>,
    pub blocks: Vec<Vec<VStmt>>,
    pub label_n: u32,
    pub temp_n: u32,
    pub inl_n: u32,
    pub yield_n: u32,
    pub try_n: u32,
    pub buf_n: u32,
    pub breakables: Vec<Breakable>,
    pub tries: Vec<TryCtx>,
    /// Current `ras_tryId` value while lowering.
    pub cur_try_id: u32,
    pub handler_arms: Vec<(u32, Vec<VStmt>)>,
    pub uses_handler: bool,
    /// The `Apply` of an arrow function of a test file that runs as VBA (spec §14.12.7): an
    /// error ends it at `RAS_TestTrap`, which records it for the test runtime instead of raising
    /// it (an error that leaves a class module unhandled stops there with the VBE's default
    /// "Break in Class Module").
    pub test_trap: bool,
    /// Elements written as `x(key)` whose `x` is not known to be an array (a Dictionary, a
    /// late-bound object, what a Variant holds), as printed: they are properties, not
    /// variables, and cannot be passed by reference.
    pub dynamic_elements: HashSet<String>,
    pub uses_try_id: bool,
    pub exit_kw: &'static str,
    /// VBA name of the procedure (return value variable of functions).
    pub proc_name: String,
    pub ret_ty: Type,
    /// `Module.proc`, used as error source.
    pub display_name: String,
    pub exit_label: Option<String>,
    pub exit_label_used: bool,
    pub loop_depth: usize,
    /// Receiver to prepend to auto-qualified `Cells` / `Range` (spec §13.4).
    pub qualifier: Option<VExpr>,
    pub bulk: HashMap<ExprId, bulk::BulkSlot>,
    /// `frames.len()` of the code the bulk slots belong to.
    pub bulk_depth: usize,
    /// No yield points while lowering a bulk-transfer loop (spec §10.4.3).
    pub suppress_yield: bool,
    /// Arrays in capacity-doubling mode: VBA array name → (length var, capacity var).
    pub push_caps: HashMap<String, (String, String)>,
    pub inline_stack: Vec<FnId>,
    /// (function, size) of the inline expansions made in this procedure (`ProcOrigin::inlined`).
    pub inline_sizes: Vec<(String, usize)>,
    pub stmt_count: usize,
    /// True while lowering the body of a closure class (`Apply`).
    pub in_closure: bool,
    /// The arrow function being lowered into a closure class.
    pub closure_span: Option<Span>,
    /// Variable being initialised by its declaration, when the declaration runs only once
    /// (omitted fields of a struct literal need no reset then).
    pub fresh_target: Option<String>,
    /// Top-level variables of a script module that became locals of `Main`.
    pub demoted: HashMap<VarId, String>,
    /// Array locals that are held in a Variant in this procedure: the parameters of a closure's
    /// `Apply` and the captured arrays (`Public` array fields are not allowed in a class).
    /// A typed array parameter (`xs() As String`) does not take them directly.
    pub variant_arrays: HashSet<LocalId>,
}

pub(crate) struct Lowerer<'p> {
    pub prog: &'p Program,
    pub cfg: &'p Config,
    pub opt: u8,
    pub out: Vec<VModule>,
    index: HashMap<String, usize>,
    fn_insts: HashMap<(FnId, String), String>,
    fn_queue: Vec<(FnId, Vec<Type>)>,
    class_insts: HashMap<(ClassId, String), String>,
    class_queue: Vec<(ClassId, Vec<Type>)>,
    used_declares: HashSet<FnId>,
    /// Structs whose arrays are measured (`RAS_Len_<Struct>` helpers to generate).
    pub(crate) struct_len_used: std::collections::BTreeSet<StructId>,
    pub lambda_n: u32,
    pub diags: Vec<Diagnostic>,
    pub notes: Vec<(ModuleId, OptNote)>,
    pub global_names: HashSet<String>,
    no_yield: HashSet<FnId>,
    yield_plans: HashMap<FnId, std::rc::Rc<HashSet<u32>>>,
    pub pc: ProcCtx,
    procs: HashMap<(String, String), ProcOrigin>,
    /// `inline` functions emitted because a call to them was not expanded.
    inline_fallbacks: HashSet<FnId>,
    force_public: HashSet<FnId>,
    force_public_vars: HashSet<VarId>,
    /// Variables and fields declared `WithEvents` (spec §12.2.2).
    with_events: HashSet<EventSource>,
    fn_procs: HashMap<FnId, Vec<(usize, String)>>,
    /// Procedures to call from `RAS_InitAll`, in order.
    init_calls: Vec<String>,
    macros: Vec<String>,
    instance_counts: HashMap<FnId, usize>,
    reported_3d: bool,
    /// Listener classes of the `on` calls (spec §12.2.3).
    listeners: Vec<events::ListenerClass>,
    /// Per event: the classes whose listener is chosen by the type of the target at run time
    /// (type name, listener class), and whether arrays and collections are listened to.
    dispatchers: Vec<events::Dispatcher>,
    /// Forms whose code attaches event handlers: they are detached when the form is unloaded.
    form_listens: HashSet<ModuleId>,
    /// Forms whose factory `RAS_Glue.New_<Form>` (spec §14.11.9) is generated.
    form_factories: HashSet<ModuleId>,
    /// No "this arrow function becomes a class" hint (the handler of an `on` call).
    quiet_closures: bool,
}

/// Workbook / worksheet event signatures: (name, VBA type, by reference).
/// Events of the workbook and of a sheet that `@on` handles (spec §12.2), as `event_params` names them.
const WORKBOOK_EVENTS: &[&str] = &[
    "Open",
    "Activate",
    "Deactivate",
    "AddinInstall",
    "AddinUninstall",
    "AfterXmlExport",
    "BeforeClose",
    "BeforeSave",
    "AfterSave",
    "BeforePrint",
    "NewSheet",
    "SheetActivate",
    "SheetDeactivate",
    "SheetCalculate",
    "SheetChange",
    "SheetSelectionChange",
    "SheetBeforeDoubleClick",
    "SheetBeforeRightClick",
    "SheetFollowHyperlink",
    "WindowActivate",
    "WindowDeactivate",
    "WindowResize",
];
const SHEET_EVENTS: &[&str] = &[
    "Activate",
    "Deactivate",
    "Calculate",
    "Change",
    "SelectionChange",
    "BeforeDoubleClick",
    "BeforeRightClick",
    "FollowHyperlink",
    "BeforeDelete",
];

/// The event `event` (any case) of the workbook or of a sheet, spelled as `@on` takes it;
/// `None` when `@on` does not handle it.
pub(crate) fn document_event(target_is_workbook: bool, event: &str) -> Option<&'static str> {
    let events = if target_is_workbook {
        WORKBOOK_EVENTS
    } else {
        SHEET_EVENTS
    };
    events
        .iter()
        .copied()
        .find(|e| e.eq_ignore_ascii_case(event))
        .filter(|e| event_params(target_is_workbook, e).is_some())
}

/// The events of the workbook or of a sheet that `@on` handles, with their parameters (name,
/// VBA type, by reference).
pub(crate) fn document_events(
    target_is_workbook: bool,
) -> Vec<(&'static str, Vec<(&'static str, &'static str, bool)>)> {
    let names = if target_is_workbook {
        WORKBOOK_EVENTS
    } else {
        SHEET_EVENTS
    };
    names
        .iter()
        .filter_map(|n| Some((*n, event_params(target_is_workbook, n)?)))
        .collect()
}

/// The events of a control on a sheet (spec §12.2.1): those of the control on a form, without
/// what a form raises (`Enter`, `Exit`, `BeforeUpdate`, `AfterUpdate`) and with what a sheet
/// raises (`GotFocus`, `LostFocus`).
pub(crate) fn sheet_control_events(control_type: &str) -> Vec<String> {
    let mut names: Vec<String> = crate::userform::events_of(control_type)
        .iter()
        .map(|e| e.name.clone())
        .filter(|n| !FORM_ONLY_EVENTS.iter().any(|x| x.eq_ignore_ascii_case(n)))
        .collect();
    if !names.is_empty() {
        names.extend(SHEET_ONLY_EVENTS.iter().map(|s| s.to_string()));
    }
    names
}

const FORM_ONLY_EVENTS: [&str; 4] = ["Enter", "Exit", "BeforeUpdate", "AfterUpdate"];
const SHEET_ONLY_EVENTS: [&str; 2] = ["GotFocus", "LostFocus"];

/// Name and parameters (name, VBA type, by reference) of an event of a control on a sheet.
pub(crate) fn sheet_control_event(
    control_type: &str,
    event: &str,
) -> Option<(String, Vec<(String, String, bool)>)> {
    if FORM_ONLY_EVENTS
        .iter()
        .any(|x| x.eq_ignore_ascii_case(event))
    {
        return None;
    }
    if let Some(name) = SHEET_ONLY_EVENTS
        .iter()
        .find(|x| x.eq_ignore_ascii_case(event))
    {
        return if crate::userform::events_of(control_type).is_empty() {
            None
        } else {
            Some((name.to_string(), Vec::new()))
        };
    }
    let def = crate::userform::find_event(control_type, event)?;
    Some((
        def.name.clone(),
        def.params
            .iter()
            .map(|p| (p.name.clone(), p.vba_type.clone(), p.byref))
            .collect(),
    ))
}

/// The events an object of the host class `class` raises for a `WithEvents` variable
/// (spec §12.2.2): name and parameters (name, VBA type, by reference). `None` for a class
/// whose events are not known.
pub(crate) fn host_events(
    prog: &Program,
    class: ClassId,
) -> Option<Vec<(String, Vec<(String, String, bool)>)>> {
    type Sig = (&'static str, &'static [(&'static str, &'static str, bool)]);
    const WB: (&str, &str, bool) = ("Wb", "Workbook", false);
    const SH: (&str, &str, bool) = ("Sh", "Object", false);
    const TARGET: (&str, &str, bool) = ("Target", "Range", false);
    const CANCEL: (&str, &str, bool) = ("Cancel", "Boolean", true);
    const WN: (&str, &str, bool) = ("Wn", "Window", false);
    const PVW: (&str, &str, bool) = ("Pvw", "ProtectedViewWindow", false);
    const APPLICATION: &[Sig] = &[
        ("NewWorkbook", &[WB]),
        ("SheetActivate", &[SH]),
        ("SheetDeactivate", &[SH]),
        ("SheetCalculate", &[SH]),
        ("SheetBeforeDelete", &[SH]),
        ("SheetChange", &[SH, TARGET]),
        ("SheetSelectionChange", &[SH, TARGET]),
        ("SheetBeforeDoubleClick", &[SH, TARGET, CANCEL]),
        ("SheetBeforeRightClick", &[SH, TARGET, CANCEL]),
        (
            "SheetFollowHyperlink",
            &[SH, ("Target", "Hyperlink", false)],
        ),
        (
            "SheetPivotTableUpdate",
            &[SH, ("Target", "PivotTable", false)],
        ),
        ("WindowActivate", &[WB, WN]),
        ("WindowDeactivate", &[WB, WN]),
        ("WindowResize", &[WB, WN]),
        ("WorkbookOpen", &[WB]),
        ("WorkbookActivate", &[WB]),
        ("WorkbookDeactivate", &[WB]),
        ("WorkbookAddinInstall", &[WB]),
        ("WorkbookAddinUninstall", &[WB]),
        ("WorkbookBeforeClose", &[WB, CANCEL]),
        ("WorkbookBeforePrint", &[WB, CANCEL]),
        (
            "WorkbookBeforeSave",
            &[WB, ("SaveAsUI", "Boolean", false), CANCEL],
        ),
        ("WorkbookAfterSave", &[WB, ("Success", "Boolean", false)]),
        ("WorkbookNewSheet", &[WB, SH]),
        ("WorkbookNewChart", &[WB, ("Ch", "Chart", false)]),
        ("AfterCalculate", &[]),
        ("ProtectedViewWindowOpen", &[PVW]),
        ("ProtectedViewWindowActivate", &[PVW]),
        ("ProtectedViewWindowDeactivate", &[PVW]),
        ("ProtectedViewWindowResize", &[PVW]),
        ("ProtectedViewWindowBeforeEdit", &[PVW, CANCEL]),
    ];
    const ELEMENT: [(&str, &str, bool); 3] = [
        ("ElementID", "Long", false),
        ("Arg1", "Long", false),
        ("Arg2", "Long", false),
    ];
    const MOUSE: &[(&str, &str, bool)] = &[
        ("Button", "Long", false),
        ("Shift", "Long", false),
        ("x", "Long", false),
        ("y", "Long", false),
    ];
    const CHART: &[Sig] = &[
        ("Activate", &[]),
        ("Deactivate", &[]),
        ("Calculate", &[]),
        ("Resize", &[]),
        (
            "BeforeDoubleClick",
            &[ELEMENT[0], ELEMENT[1], ELEMENT[2], CANCEL],
        ),
        ("BeforeRightClick", &[CANCEL]),
        ("Select", &ELEMENT),
        (
            "SeriesChange",
            &[
                ("SeriesIndex", "Long", false),
                ("PointIndex", "Long", false),
            ],
        ),
        ("MouseDown", MOUSE),
        ("MouseMove", MOUSE),
        ("MouseUp", MOUSE),
    ];
    const QUERY_TABLE: &[Sig] = &[
        ("BeforeRefresh", &[CANCEL]),
        ("AfterRefresh", &[("Success", "Boolean", false)]),
    ];
    let own = |list: &[Sig]| {
        list.iter()
            .map(|(name, params)| {
                (
                    name.to_string(),
                    params
                        .iter()
                        .map(|p| (p.0.to_string(), p.1.to_string(), p.2))
                        .collect(),
                )
            })
            .collect()
    };
    let document = |workbook: bool| {
        let names = if workbook {
            WORKBOOK_EVENTS
        } else {
            SHEET_EVENTS
        };
        names
            .iter()
            .filter_map(|name| {
                event_params(workbook, name).map(|sig| {
                    (
                        name.to_string(),
                        sig.into_iter()
                            .map(|p| (p.0.to_string(), p.1.to_string(), p.2))
                            .collect(),
                    )
                })
            })
            .collect()
    };
    let def = &prog.classes[class];
    match (def.namespace.as_deref(), def.name.as_str()) {
        (Some("Excel"), "Application") => Some(own(APPLICATION)),
        (Some("Excel"), "Workbook") => Some(document(true)),
        (Some("Excel"), "Worksheet") => Some(document(false)),
        (Some("Excel"), "Chart") => Some(own(CHART)),
        (Some("Excel"), "QueryTable") => Some(own(QUERY_TABLE)),
        // What a form raises for its controls (`Enter`, `Exit` …) does not reach a variable.
        (Some("MSForms"), name) => {
            let events: Vec<(String, Vec<(String, String, bool)>)> =
                crate::userform::events_of(name)
                    .into_iter()
                    .filter(|e| {
                        !FORM_ONLY_EVENTS
                            .iter()
                            .any(|x| x.eq_ignore_ascii_case(&e.name))
                    })
                    .map(|e| {
                        (
                            e.name.clone(),
                            e.params
                                .iter()
                                .map(|p| (p.name.clone(), p.vba_type.clone(), p.byref))
                                .collect(),
                        )
                    })
                    .collect();
            if events.is_empty() {
                None
            } else {
                Some(events)
            }
        }
        _ => None,
    }
}

/// What `target.on(…)` can attach a handler to on an object of a class (spec §12.2.3).
pub(crate) enum ListenTarget {
    /// An object with events: the host class a `WithEvents` variable is declared as, and its
    /// events (name and parameters).
    Events(ClassId, Vec<(String, Vec<(String, String, bool)>)>),
    /// An object with an `OnAction` property (a shape, a button of the Forms toolbar).
    OnAction,
}

/// How an object of class `class` is listened to: by the events of the class or of the host
/// class it extends (the class of a sheet's file extends `Excel.Worksheet`), or by `OnAction`.
/// `None` for a class without either. A form is none: its events are the form module's.
pub(crate) fn listen_target(prog: &Program, class: ClassId) -> Option<ListenTarget> {
    let mut cur = Some(class);
    for _ in 0..16 {
        let c = cur?;
        let def = &prog.classes[c];
        if def.kind != ClassKind::Host
            || (def.namespace.as_deref() == Some("MSForms") && def.name == "UserForm")
        {
            return None;
        }
        if let Some(events) = host_events(prog, c) {
            return Some(ListenTarget::Events(c, events));
        }
        if def.fields.iter().any(|f| {
            f.vba_name().eq_ignore_ascii_case("OnAction") && f.ty == Type::Str && !f.readonly
        }) {
            return Some(ListenTarget::OnAction);
        }
        cur = def.extends.iter().find_map(|t| match t {
            Type::Class(b, _) => Some(*b),
            _ => None,
        });
    }
    None
}

/// The parameters of the `@on` handler `d` that cannot take the arguments of the event
/// procedure `proc_name` (parameters: name, VBA type, by reference), with the message. The
/// event procedure passes its own parameters on: a `byref` one must be of the argument's type
/// (VBA's "ByRef argument type mismatch"; `any` and `Object` take any object), another must be
/// one the argument can be given to, as with `on` (spec §12.2.1).
fn handler_param_errors(
    prog: &Program,
    d: &FnDef,
    proc_name: &str,
    params: &[(String, String, bool)],
) -> Vec<(Span, String)> {
    let mut errors = Vec::new();
    for (p, (name, vba, byref)) in d.params.iter().zip(params) {
        let event = crate::check::event_param_type(prog, vba);
        // A type RAS does not know (a class of another library): as the handler declares it.
        if event.is_any() || p.ty.is_error() {
            continue;
        }
        let shown = prog.show(&event);
        let have = prog.show(&p.ty);
        let fname = &d.name;
        let pname = &p.name;
        if p.mode == PassMode::ByRef {
            let same = match (&event, &p.ty) {
                (Type::Class(a, _), Type::Class(b, _)) => a == b,
                (e, Type::Object) => e.is_object(),
                (e, h) => e == h || h.is_any(),
            };
            if !same {
                errors.push((p.span, ras_i18n::trf!("イベント `{proc_name}` の引数 `{name}` は `{shown}` です。`byref` で受け取るハンドラ `{fname}` の引数 `{pname}` も `{shown}` にしてください（今は `{have}`）", "Argument `{name}` of the event `{proc_name}` is `{shown}`; the argument `{pname}` of the handler `{fname}`, received `byref`, must be `{shown}` too (it is `{have}`)")));
            }
        } else if !crate::check::assignable_in(prog, &event, &p.ty, false, &|_| Constraint::None) {
            let hint = if *byref {
                ras_i18n::trf!(
                    "。書き換えて返すには `byref {pname}: {shown}` と宣言します",
                    ". To change it, declare `byref {pname}: {shown}`"
                )
            } else {
                String::new()
            };
            errors.push((p.span, ras_i18n::trf!("イベント `{proc_name}` の引数 `{name}`（`{shown}`）を、ハンドラ `{fname}` の引数 `{pname}`（`{have}`）に渡せません{hint}", "Argument `{name}` of the event `{proc_name}` (`{shown}`) cannot be passed to the argument `{pname}` of the handler `{fname}` (`{have}`){hint}")));
        }
    }
    errors
}

/// An event of the workbook or of a sheet with its parameters (name, VBA type, by reference).
fn document_event_sig(
    target_is_workbook: bool,
    event: &str,
) -> Option<(&'static str, Vec<(&'static str, &'static str, bool)>)> {
    let name = document_event(target_is_workbook, event)?;
    Some((name, event_params(target_is_workbook, name)?))
}

fn event_params(
    target_is_workbook: bool,
    event: &str,
) -> Option<Vec<(&'static str, &'static str, bool)>> {
    let p = |n, t, r| (n, t, r);
    Some(if target_is_workbook {
        match event {
            "Open" | "Activate" | "Deactivate" | "AddinInstall" | "AddinUninstall"
            | "AfterXmlExport" => vec![],
            "BeforeClose" => vec![p("Cancel", "Boolean", true)],
            "BeforeSave" => vec![
                p("SaveAsUI", "Boolean", false),
                p("Cancel", "Boolean", true),
            ],
            "AfterSave" => vec![p("Success", "Boolean", false)],
            "BeforePrint" => vec![p("Cancel", "Boolean", true)],
            "NewSheet" | "SheetActivate" | "SheetDeactivate" | "SheetCalculate" => {
                vec![p("Sh", "Object", false)]
            }
            "SheetChange" | "SheetSelectionChange" => {
                vec![p("Sh", "Object", false), p("Target", "Range", false)]
            }
            "SheetBeforeDoubleClick" | "SheetBeforeRightClick" => {
                vec![
                    p("Sh", "Object", false),
                    p("Target", "Range", false),
                    p("Cancel", "Boolean", true),
                ]
            }
            "SheetFollowHyperlink" => {
                vec![p("Sh", "Object", false), p("Target", "Hyperlink", false)]
            }
            "WindowActivate" | "WindowDeactivate" | "WindowResize" => {
                vec![p("Wn", "Window", false)]
            }
            _ => return None,
        }
    } else {
        match event {
            "Activate" | "Deactivate" | "Calculate" => vec![],
            "Change" | "SelectionChange" => vec![p("Target", "Range", false)],
            "BeforeDoubleClick" | "BeforeRightClick" => {
                vec![p("Target", "Range", false), p("Cancel", "Boolean", true)]
            }
            "FollowHyperlink" => vec![p("Target", "Hyperlink", false)],
            "BeforeDelete" => vec![],
            _ => return None,
        }
    })
}

pub fn lower(prog: &Program) -> Lowered {
    let mut lw = Lowerer {
        prog,
        cfg: &prog.config,
        opt: prog.config.opt_level(),
        out: Vec::new(),
        index: HashMap::new(),
        fn_insts: HashMap::new(),
        fn_queue: Vec::new(),
        class_insts: HashMap::new(),
        class_queue: Vec::new(),
        used_declares: HashSet::new(),
        struct_len_used: Default::default(),
        lambda_n: 0,
        diags: Vec::new(),
        notes: Vec::new(),
        global_names: HashSet::new(),
        no_yield: HashSet::new(),
        yield_plans: HashMap::new(),
        pc: ProcCtx::default(),
        procs: HashMap::new(),
        inline_fallbacks: HashSet::new(),
        force_public: HashSet::new(),
        force_public_vars: HashSet::new(),
        with_events: HashSet::new(),
        fn_procs: HashMap::new(),
        init_calls: Vec::new(),
        macros: Vec::new(),
        instance_counts: HashMap::new(),
        reported_3d: false,
        listeners: Vec::new(),
        dispatchers: Vec::new(),
        form_listens: HashSet::new(),
        form_factories: HashSet::new(),
        quiet_closures: false,
    };
    lw.run();
    fields::rewrite(&mut lw.out);
    Lowered {
        modules: lw.out,
        diagnostics: lw.diags,
        notes: lw.notes,
        macros: lw.macros,
        procs: lw.procs,
    }
}

impl<'p> Lowerer<'p> {
    // ------------------------------------------------------------------ diagnostics

    pub(crate) fn diag(
        &mut self,
        severity: Severity,
        module: ModuleId,
        span: Span,
        code: &'static str,
        message: impl Into<String>,
    ) {
        self.diags.push(Diagnostic {
            severity,
            code,
            message: message.into(),
            module: Some(module),
            span,
        });
    }

    pub(crate) fn err(&mut self, span: Span, code: &'static str, message: impl Into<String>) {
        let m = self.src_module();
        self.diag(Severity::Error, m, span, code, message);
    }

    /// Records an optimisation note (spec §6 rule 13) for hints / CodeLens.
    pub(crate) fn note(
        &mut self,
        span: Span,
        applied: bool,
        kind: &'static str,
        message: impl Into<String>,
    ) {
        let m = self.src_module();
        self.notes.push((
            m,
            OptNote {
                span,
                applied,
                kind,
                message: message.into(),
            },
        ));
    }

    // ------------------------------------------------------------------ driver

    fn run(&mut self) {
        let prog = self.prog;
        // Names that locals must not shadow.
        for m in &prog.modules {
            if m.kind == ModuleKind::TypeDef {
                continue;
            }
            self.global_names.insert(m.vba_name.to_lowercase());
            let bundled =
                m.kind == ModuleKind::Std && crate::collect::bundled_lib(&m.key).is_some();
            for &f in &m.fns {
                // Members of bundled classes (`keys`, `values`, `size` …) are not module-level names.
                let member = matches!(
                    prog.fns[f].kind,
                    FnKind::Method { .. }
                        | FnKind::Getter { .. }
                        | FnKind::Setter { .. }
                        | FnKind::Ctor { .. }
                );
                if m.kind == ModuleKind::Std && member {
                    continue;
                }
                // A bundled library's functions are `RAS_<Name>` in VBA.
                if bundled {
                    self.global_names
                        .insert(prog.fns[f].proc_ident().to_lowercase());
                    continue;
                }
                self.global_names.insert(prog.fns[f].name.to_lowercase());
            }
            for &v in &m.vars {
                // A bundled library's variables are private to its module.
                if bundled && !prog.vars[v].exported {
                    continue;
                }
                self.global_names.insert(prog.vars[v].name.to_lowercase());
            }
            for &c in &m.classes {
                self.global_names
                    .insert(prog.classes[c].name.to_lowercase());
            }
            for &e in &m.enums {
                self.global_names.insert(prog.enums[e].name.to_lowercase());
            }
        }
        // spec §10.4.3: no DoEvents in UDFs, event handlers, @init and anything they may call.
        let mut stack: Vec<FnId> = prog
            .fns
            .iter()
            .filter(|f| {
                f.attrs.udf
                    || !f.attrs.on_events.is_empty()
                    || f.attrs.init
                    || matches!(f.kind, FnKind::ModInit)
            })
            .map(|f| f.id)
            .collect();
        while let Some(f) = stack.pop() {
            if self.no_yield.insert(f) {
                stack.extend(prog.fns[f].calls.iter().copied());
            }
        }

        self.collect_with_events();
        for m in 0..prog.modules.len() {
            // A test file (or helper) that uses what the VBA test runtime does not have runs
            // as JavaScript only (spec §14.12.7): it is no VBA.
            if prog.modules[m].kind == ModuleKind::User
                && !(prog.modules[m].is_test() && crate::testvba::unsupported(prog, m).is_some())
            {
                self.emit_module(m);
            }
        }
        loop {
            if let Some((f, targs)) = self.fn_queue.pop() {
                self.emit_fn_instance(f, &targs);
            } else if let Some((c, targs)) = self.class_queue.pop() {
                self.emit_class(c, &targs);
            } else {
                break;
            }
        }
        self.emit_dispatchers();
        self.emit_listeners();
        self.emit_struct_helpers();
        self.emit_std_declares();
        self.emit_events();
        self.emit_module_vars();
        self.emit_init_glue();
        // Visibility fix-ups for functions referenced from other VBA modules.
        for f in self.force_public.clone() {
            for (mi, name) in self.fn_procs.get(&f).cloned().unwrap_or_default() {
                for p in self.out[mi].procs.iter_mut().filter(|p| p.name == name) {
                    p.public = true;
                }
            }
        }
        // spec §2.4.1: warn when one generic definition expands into many instances.
        let limit = self.cfg.build.generic_instance_limit;
        for (f, n) in self.instance_counts.clone() {
            if n > limit {
                let d = &prog.fns[f];
                self.diag(
                    Severity::Warning,
                    d.module,
                    d.name_span,
                    "W0501",
                    ras_i18n::trf!(
                        "ジェネリック関数 `{}` から {n} 個の実装が出力されます（閾値 {limit}）",
                        "generic function `{}` is emitted as {n} instances (threshold {limit})",
                        d.name
                    ),
                );
            }
        }
        for f in &prog.fns {
            if f.is_generic()
                && f.exported
                && !self.instance_counts.contains_key(&f.id)
                && prog.modules[f.module].kind == ModuleKind::User
            {
                self.diag(
                    Severity::Info,
                    f.module,
                    f.name_span,
                    "I0502",
                    ras_i18n::trf!(
                        "ジェネリック関数 `{}` は一度も呼ばれていないため、何も出力されません",
                        "generic function `{}` is never called, so nothing is emitted for it",
                        f.name
                    ),
                );
            }
        }
        // A sheet's file without code leaves the module of the sheet without code (spec §12.2).
        self.out.retain(|m| {
            !(m.decls.is_empty()
                && m.procs.is_empty()
                && matches!(m.kind, VModuleKind::Standard | VModuleKind::Document))
        });
    }

    pub(crate) fn vmodule(&mut self, name: &str, kind: VModuleKind) -> usize {
        if let Some(&i) = self.index.get(name) {
            return i;
        }
        let i = self.out.len();
        self.out.push(VModule::new(name, kind));
        self.index.insert(name.to_string(), i);
        i
    }

    fn std_vmodule(&mut self, m: ModuleId) -> usize {
        let md = &self.prog.modules[m];
        if let Some(form) = &md.form {
            // A form's code-behind is the form's code module (spec §14.11); the file of a sheet
            // or of `ThisWorkbook` is that document module (spec §12.2).
            let kind = if form.kind == ObjectKind::Form {
                VModuleKind::Form
            } else {
                VModuleKind::Document
            };
            let i = self.vmodule(&md.vba_name.clone(), kind);
            if self.out[i].sources.is_empty() {
                self.out[i].sources.push(md.rel_path.clone());
            }
            return i;
        }
        let i = self.vmodule(&md.vba_name.clone(), VModuleKind::Standard);
        if self.out[i].sources.is_empty() {
            self.out[i].sources.push(md.rel_path.clone());
            self.out[i].private_module = true;
        }
        i
    }

    fn emit_module(&mut self, m: ModuleId) {
        let prog = self.prog;
        let md = &prog.modules[m];
        let mi = self.std_vmodule(m);
        let has_public = md.fns.iter().any(|&f| {
            let d = &prog.fns[f];
            matches!(d.kind, FnKind::Free | FnKind::Main)
                && (d.exported || d.attrs.macro_entry || d.is_ribbon())
        });
        self.out[mi].private_module = !has_public && md.raw_vba.is_empty();
        // VBA written as it is (spec §14.7.4): declarations go with the declarations of the
        // module, procedures after its procedures.
        for raw in &md.raw_vba {
            let has_procedure = raw.lines().any(|l| {
                let words: Vec<String> = l
                    .split_whitespace()
                    .take(4)
                    .map(str::to_ascii_lowercase)
                    .collect();
                let skip = words
                    .iter()
                    .take_while(|w| ["public", "private", "friend", "static"].contains(&w.as_str()))
                    .count();
                matches!(
                    words.get(skip).map(String::as_str),
                    Some("sub" | "function" | "property")
                )
            });
            if has_procedure {
                self.out[mi].raw_procs.push(raw.clone());
            } else {
                self.out[mi]
                    .decls
                    .push(raw.trim_matches(['\r', '\n']).to_string());
            }
        }
        for &e in &md.enums {
            let d = &prog.enums[e];
            let vis = if d.exported { "Public" } else { "Private" };
            let mut s = format!("{vis} Enum {}\n", names::member_ident(&d.name));
            for mem in &d.members {
                s.push_str(&format!(
                    "    {} = {}\n",
                    self.enum_member_name(e, &mem.name),
                    mem.value
                ));
            }
            s.push_str("End Enum");
            self.out[mi].decls.push(s);
        }
        // A `Type` must be declared before the types that contain it ("forward reference" error).
        let mut order: Vec<StructId> = Vec::new();
        fn visit(
            prog: &Program,
            home: &[StructId],
            s: StructId,
            order: &mut Vec<StructId>,
            depth: usize,
        ) {
            if order.contains(&s) || !home.contains(&s) || depth > 64 {
                return;
            }
            for (_, fty) in &prog.structs[s].fields {
                let inner = match fty {
                    Type::Array(_) => fty.elem(),
                    other => Some(other),
                };
                if let Some(Type::Struct(d)) = inner {
                    if *d != s {
                        visit(prog, home, *d, order, depth + 1);
                    }
                }
            }
            if !order.contains(&s) {
                order.push(s);
            }
        }
        for &sid in &md.structs {
            visit(prog, &md.structs, sid, &mut order, 0);
        }
        for sid in order {
            let d = &prog.structs[sid];
            let mut s = format!("Public Type {}\n", self.struct_name(sid));
            for (fname, fty) in &d.fields {
                let (t, arr) = self.vtype(fty);
                s.push_str(&format!(
                    "    {}{} As {t}\n",
                    names::member_ident(fname),
                    if arr { "()" } else { "" }
                ));
            }
            s.push_str("End Type");
            self.out[mi].decls.push(s);
        }
        let declares: Vec<FnId> = md
            .fns
            .iter()
            .copied()
            .filter(|&f| matches!(prog.fns[f].kind, FnKind::Declare { .. }))
            .collect();
        if !declares.is_empty() {
            let block = self.declare_block(&declares, false);
            self.out[mi].decls.push(block);
        }
        for &f in &md.fns {
            let d = &prog.fns[f];
            if !matches!(d.kind, FnKind::Free | FnKind::Main | FnKind::ModInit)
                || d.is_generic()
                || d.decl.as_ref().is_none_or(|x| x.body.is_none())
            {
                continue;
            }
            // Non-exported `inline` functions are fully expanded and not emitted (spec §8.1).
            if self.only_inlined(f) {
                continue;
            }
            self.emit_fn_instance(f, &[]);
        }
        for &c in &md.classes {
            if prog.classes[c].type_params.is_empty() {
                self.class_name(c, &[]);
            }
        }
        if md.is_form() {
            // Variables of a form are initialised by `UserForm_Initialize` (see `emit_form_events`).
            self.emit_form_events(m);
            return;
        }
        // The events of a sheet's (the workbook's) file are generated by `emit_events`; its
        // variables are initialised with those of the standard modules.
        if let Some(f) = md.init_fn {
            self.init_calls
                .push(format!("{}.{}", md.vba_name, prog.fns[f].name));
        }
        for &f in &md.fns {
            if prog.fns[f].attrs.init {
                self.init_calls
                    .push(format!("{}.{}", md.vba_name, prog.fns[f].proc_ident()));
                self.force_public.insert(f);
            }
        }
    }

    pub(crate) fn enum_member_name(&self, e: EnumId, member: &str) -> String {
        let d = &self.prog.enums[e];
        if d.host {
            member.to_string()
        } else {
            format!("{}_{}", names::member_ident(&d.name), member)
        }
    }

    /// `Declare` statements for both VBA7 and VBA6 (spec §11.3).
    fn declare_block(&mut self, fns: &[FnId], force_public: bool) -> String {
        let prog = self.prog;
        let mut vba7 = Vec::new();
        let mut vba6 = Vec::new();
        let mut win64 = Vec::new();
        for &f in fns {
            let d = &prog.fns[f];
            let FnKind::Declare { lib, alias } = &d.kind else {
                continue;
            };
            let vis = if d.exported || force_public {
                "Public"
            } else {
                "Private"
            };
            let uses_long = d.params.iter().any(|p| p.ty == Type::Long) || d.ret_ty() == Type::Long;
            let line = |ptr: &str, ptrsafe: bool| {
                let params = d
                    .params
                    .iter()
                    .map(|p| {
                        let (ty, arr) = match &p.ty {
                            Type::Ptr | Type::WStr => (ptr.to_string(), false),
                            Type::Array(e) => (decl_scalar(e, ptr), true),
                            other => (decl_scalar(other, ptr), false),
                        };
                        let byref =
                            p.mode == PassMode::ByRef || arr || matches!(p.ty, Type::Struct(_));
                        let ty = match &p.ty {
                            Type::Struct(s) => self.struct_name(*s),
                            _ => ty,
                        };
                        format!(
                            "{} {}{} As {ty}",
                            if byref { "ByRef" } else { "ByVal" },
                            names::member_ident(&p.name),
                            if arr { "()" } else { "" }
                        )
                    })
                    .collect::<Vec<_>>()
                    .join(", ");
                let ret = d.ret_ty();
                let kw = if ret == Type::Void { "Sub" } else { "Function" };
                let alias = alias
                    .as_ref()
                    .map(|a| format!(" Alias \"{a}\""))
                    .unwrap_or_default();
                let ret_s = if ret == Type::Void {
                    String::new()
                } else {
                    format!(" As {}", decl_scalar(&ret, ptr))
                };
                format!(
                    "{vis} Declare {}{kw} {} Lib \"{lib}\"{alias} ({params}){ret_s}",
                    if ptrsafe { "PtrSafe " } else { "" },
                    names::member_ident(&d.name)
                )
            };
            if uses_long {
                win64.push(line("LongPtr", true));
            } else {
                vba7.push(line("LongPtr", true));
                vba6.push(line("Long", false));
            }
        }
        let mut s = String::new();
        if !vba7.is_empty() {
            if self.cfg.target.vba6 {
                s.push_str("#If VBA7 Then\n");
                s.push_str(&vba7.join("\n"));
                s.push_str("\n#Else\n");
                s.push_str(&vba6.join("\n"));
                s.push_str("\n#End If");
            } else {
                s.push_str(&vba7.join("\n"));
            }
        }
        if !win64.is_empty() {
            if !s.is_empty() {
                s.push('\n');
            }
            // `long` (LongLong) only exists in 64-bit Office.
            s.push_str("#If Win64 Then\n");
            s.push_str(&win64.join("\n"));
            s.push_str("\n#End If");
        }
        s
    }

    /// `RAS_Len_<Struct>(arr)`: length of an array of structs (0 when unallocated).
    fn emit_struct_helpers(&mut self) {
        for s in self.struct_len_used.clone() {
            let d = &self.prog.structs[s];
            let tname = self.struct_name(s);
            let fname = format!("RAS_Len_{tname}");
            let mi = self.std_vmodule(d.module);
            let arr = || vname("arr");
            self.out[mi].procs.push(VProc {
                kind: ProcKind::Function,
                public: true,
                friend: false,
                name: fname.clone(),
                params: vec![VParam {
                    name: "arr".into(),
                    byref: true,
                    ty: tname,
                    is_array: true,
                    optional_default: None,
                    param_array: false,
                }],
                ret: Some("Long".into()),
                locals: vec![],
                body: vec![
                    VStmt::Raw("On Error Resume Next".into()),
                    assign(
                        vname(fname),
                        bin(
                            "+",
                            bin(
                                "-",
                                call("UBound", vec![arr()]),
                                call("LBound", vec![arr()]),
                            ),
                            long(1),
                        ),
                    ),
                ],
                leading_comments: vec![],
                attributes: vec![],
                source: None,
            });
        }
    }

    fn emit_std_declares(&mut self) {
        let prog = self.prog;
        let mut by_module: HashMap<ModuleId, Vec<FnId>> = HashMap::new();
        let mut used: Vec<FnId> = self.used_declares.iter().copied().collect();
        used.sort_unstable();
        for f in used {
            by_module.entry(prog.fns[f].module).or_default().push(f);
        }
        let mut mods: Vec<ModuleId> = by_module.keys().copied().collect();
        mods.sort_unstable();
        for m in mods {
            let mi = self.std_vmodule(m);
            let block = self.declare_block(&by_module[&m], true);
            self.out[mi].decls.insert(0, block);
        }
    }

    pub(crate) fn is_demoted(&self, v: VarId) -> bool {
        let d = &self.prog.vars[v];
        self.prog.modules[d.module].main_fn.is_some()
            && !d.used_outside_main
            && !d.exported
            && !d.declared
    }

    /// VBA `Const` text for a constant variable, when it can be one.
    pub(crate) fn const_literal(&self, v: VarId) -> Option<String> {
        let d = &self.prog.vars[v];
        if !d.is_const || d.declared {
            return None;
        }
        let val = d
            .const_value
            .clone()
            .or_else(|| d.init.as_ref().and_then(|i| const_value(i)))?;
        match (&val, &d.ty) {
            (ConstVal::Int(i), Type::Int | Type::Enum(_)) => i32::try_from(*i)
                .ok()
                .filter(|x| *x != i32::MIN)
                .map(|x| format!("{x}&")),
            (ConstVal::Int(i), Type::Short | Type::Byte) => Some(format!("{i}")),
            (ConstVal::Int(i), Type::Double) => Some(format!("{i}#")),
            (ConstVal::Int(i), Type::Float) => Some(format!("{i}!")),
            (ConstVal::Float(f), Type::Double) => Some(expr::double_lit(*f)),
            (ConstVal::Bool(b), Type::Bool) => {
                Some(if *b { "True".into() } else { "False".into() })
            }
            (ConstVal::Str(s), Type::Str) => {
                let plain =
                    s.chars().all(|c| !c.is_control()) && s.len() < 500 && self.encodable(s);
                plain.then(|| format!("\"{}\"", s.replace('"', "\"\"")))
            }
            _ => None,
        }
    }

    pub(crate) fn encodable(&self, s: &str) -> bool {
        crate::emit::encodable(s, self.cfg.target.codepage)
    }

    fn emit_module_vars(&mut self) {
        let prog = self.prog;
        for m in 0..prog.modules.len() {
            if prog.modules[m].kind == ModuleKind::TypeDef {
                continue;
            }
            let mut lines = Vec::new();
            for &v in &prog.modules[m].vars {
                let d = &prog.vars[v];
                if d.declared || self.is_demoted(v) {
                    continue;
                }
                let public = d.exported || self.force_public_vars.contains(&v);
                let vis = if public { "Public" } else { "Private" };
                let name = names::module_ident(&d.name);
                let (ty, arr) = self.vtype(&d.ty);
                // A form's `export let` (spec §14.11.2): VBA has no `Public` arrays and
                // structures in an object module.
                if d.exported && prog.modules[m].form.is_some() && (arr || d.ty.has_struct()) {
                    self.diag(Severity::Error, m, d.name_span, "E0643", ras_i18n::trf!("フォームの変数 `{}` は `export` できません（VBA はフォームのモジュールの配列・構造体を公開できないためです）。関数を通して読み書きしてください","variable `{}` of a form cannot be `export`ed (VBA cannot make arrays and structs of a form's module public). Read and write it through functions", d.name));
                }
                if self.with_events.contains(&EventSource::Var(v)) {
                    // Its object's events are handled (spec §12.2.2).
                    lines.push(format!("Private WithEvents {name} As {ty}"));
                } else if let Some(c) = self.const_literal(v) {
                    lines.push(format!("{vis} Const {name} As {ty} = {c}"));
                } else {
                    lines.push(ptr_conditional(
                        &format!("{vis} {name}{} As {ty}", if arr { "()" } else { "" }),
                        self.cfg.target.vba6,
                    ));
                }
            }
            if !lines.is_empty() {
                if prog.modules[m].kind == ModuleKind::Std
                    && !self.index.contains_key(&prog.modules[m].vba_name)
                {
                    continue;
                }
                let mi = self.std_vmodule(m);
                self.out[mi].decls.push(lines.join("\n"));
            }
        }
    }

    // ------------------------------------------------------------------ types and names

    /// VBA type for a declaration: (type name, is array).
    pub(crate) fn vtype(&mut self, t: &Type) -> (String, bool) {
        match t {
            Type::Array(_) => {
                let elem = t.elem().unwrap().clone();
                if elem.is_array() && !self.reported_3d {
                    self.reported_3d = true;
                    let m = self.src_module();
                    self.diag(
                        Severity::Error,
                        m,
                        Span::default(),
                        "E0603",
                        ras_i18n::tr!(
                            "3 次元以上の配列には対応していません（`T[][]` までです）",
                            "arrays of three or more dimensions are not supported (up to `T[][]`)"
                        ),
                    );
                }
                // Arrays of `any` live in a plain Variant so that Range data is never copied (spec §9.2.1).
                if matches!(
                    elem,
                    Type::Any | Type::CellValue | Type::Error | Type::Null | Type::Decimal
                ) {
                    ("Variant".into(), false)
                } else {
                    (self.vscalar(&elem), true)
                }
            }
            other => (self.vscalar(other), false),
        }
    }

    fn vscalar(&mut self, t: &Type) -> String {
        match t {
            Type::Byte => "Byte".into(),
            Type::Short => "Integer".into(),
            Type::Int => "Long".into(),
            Type::Long => "LongLong".into(),
            Type::Float => "Single".into(),
            Type::Double => "Double".into(),
            Type::Currency => "Currency".into(),
            Type::Ptr | Type::WStr => "LongPtr".into(),
            Type::Date => "Date".into(),
            Type::Str | Type::AStr => "String".into(),
            Type::Bool => "Boolean".into(),
            Type::Object | Type::Map(..) | Type::Func(_) => "Object".into(),
            // A union of object types lives in an `Object`, any other union in a `Variant` (spec §2.6.1).
            Type::Union(_) if t.is_object() => "Object".into(),
            Type::Class(c, args) => self.class_name(*c, args),
            Type::Enum(e) => {
                let d = &self.prog.enums[*e];
                if d.host && !d.late_bound {
                    d.name.clone()
                } else {
                    // Private enums of other modules are not visible as a type; `Long` is equivalent.
                    "Long".into()
                }
            }
            Type::Struct(s) => self.struct_name(*s),
            _ => "Variant".into(),
        }
    }

    /// Name of the VBA `Type` of a struct. A `Public Type` is visible in the whole project, so
    /// structs of different modules that share a name get the module name appended (all but the first).
    pub(crate) fn struct_name(&self, s: StructId) -> String {
        let d = &self.prog.structs[s];
        let base = names::member_ident(&d.name);
        let first = self
            .prog
            .structs
            .iter()
            .find(|o| o.name.eq_ignore_ascii_case(&d.name))
            .map(|o| o.id);
        if first == Some(s) {
            base
        } else {
            format!("{base}_{}", self.prog.modules[d.module].vba_name)
        }
    }

    /// Name fragment used in mangled generic names (spec §2.4.1).
    fn mangle_one(&mut self, t: &Type) -> String {
        match t {
            // Structural, so that `T = int[]` and `T = int[][]` get different implementations.
            Type::Array(inner) => format!("{}Arr", self.mangle_one(inner)),
            other => self.vscalar(other),
        }
    }

    pub(crate) fn mangle(&mut self, targs: &[Type]) -> String {
        targs
            .iter()
            .map(|t| self.mangle_one(t))
            .collect::<Vec<_>>()
            .join("_")
    }

    pub(crate) fn shorten(name: String, max: usize) -> String {
        if name.chars().count() <= max {
            return name;
        }
        let hash = crc32fast::hash(name.as_bytes());
        let keep: String = name.chars().take(max - 9).collect();
        format!("{keep}_{hash:08X}")
    }

    /// VBA class name of a class instantiation; schedules its emission.
    pub(crate) fn class_name(&mut self, c: ClassId, args: &[Type]) -> String {
        let def = &self.prog.classes[c];
        if def.kind == ClassKind::Host {
            return match def.namespace.as_deref() {
                // What `on` returns is an instance of one of the listener classes (spec §12.2.3).
                None if def.name == "RAS_Listener" => "Object".into(),
                // (`model::referenced_namespace` names the same libraries.)
                Some("Excel") | Some("VBA") | Some("Office") | None => def.name.clone(),
                // `StdFont` is stdole's; the rest are qualified (`Label`, `Image` … would be ambiguous).
                Some("MSForms") if def.name == "StdFont" => def.name.clone(),
                Some("MSForms") => format!("MSForms.{}", def.name),
                // `Scripting`, `VBScript` and libraries from `ras typegen` are late-bound (spec §15.3).
                Some(_) => "Object".into(),
            };
        }
        let mangled = self.mangle(args);
        if let Some(n) = self.class_insts.get(&(c, mangled.clone())) {
            return n.clone();
        }
        let base = names::member_ident(&def.name);
        let name = if args.is_empty() {
            base
        } else {
            format!("{base}__{mangled}")
        };
        // Class module names are limited to 31 characters.
        let name = Self::shorten(name, 31);
        self.class_insts.insert((c, mangled), name.clone());
        self.class_queue.push((c, args.to_vec()));
        name
    }

    /// Unqualified VBA procedure name for a function instantiation; schedules emission when needed.
    /// A non-exported `inline` function: every call to it is expanded, so it is not emitted
    /// (spec §8.1), unless a call is left as a call (`fn_name`).
    fn only_inlined(&self, f: FnId) -> bool {
        let d = &self.prog.fns[f];
        d.inline == InlineMode::Inline
            && !d.exported
            && self.opt > 0
            && matches!(d.kind, FnKind::Free)
            && !d.is_generic()
            && d.inline_blockers.is_empty()
            && !d.params.last().is_some_and(|p| p.rest)
    }

    pub(crate) fn fn_name(&mut self, f: FnId, targs: &[Type]) -> String {
        // A call to an `inline` function that was not expanded (the procedure got too large,
        // spec §8.2): the function is emitted after all.
        if self.only_inlined(f) && self.inline_fallbacks.insert(f) {
            self.fn_queue.push((f, Vec::new()));
        }
        let def = &self.prog.fns[f];
        let base = match &def.kind {
            FnKind::Ctor { .. } => "RAS_Init".to_string(),
            // A form's `constructor` (spec §14.11.9).
            FnKind::Free if self.is_form_ctor(f) => "RAS_Construct".to_string(),
            FnKind::Method {
                class,
                is_static: true,
            }
            | FnKind::Getter {
                class,
                is_static: true,
            }
            | FnKind::Setter {
                class,
                is_static: true,
            } => {
                format!(
                    "{}_{}",
                    names::member_ident(&self.prog.classes[*class].name),
                    def.name
                )
            }
            FnKind::Host { .. } => def.vba_name().to_string(),
            // The `Sub` of the callback's name passes the value back (spec §12.5).
            FnKind::Free if def.ribbon_returns() => format!("RAS_Rb_{}", def.proc_ident()),
            _ => def.proc_ident(),
        };
        if let FnKind::Declare { .. } = def.kind {
            if self.prog.modules[def.module].kind == ModuleKind::Std {
                self.used_declares.insert(f);
            }
            return base;
        }
        let needs_queue = def.is_generic() || self.prog.modules[def.module].kind == ModuleKind::Std;
        if !needs_queue {
            return base;
        }
        let mangled = self.mangle(targs);
        if let Some(n) = self.fn_insts.get(&(f, mangled.clone())) {
            return n.clone();
        }
        let name = if targs.is_empty() {
            base
        } else {
            Self::shorten(format!("{base}__{mangled}"), 255)
        };
        self.fn_insts.insert((f, mangled), name.clone());
        if matches!(def.kind, FnKind::Free) {
            let count = {
                let c = self.instance_counts.entry(f).or_default();
                if def.is_generic() {
                    *c += 1;
                }
                *c
            };
            // A recursion whose type arguments keep growing (`f<T>` calling `f<T[]>`) never ends (spec §2.4.1).
            if count == 257 {
                self.diag(Severity::Error, def.module, def.name_span, "E0602", ras_i18n::trf!("ジェネリック関数 `{}` の展開が終わりません（呼び出しのたびに型引数が大きくなる再帰は使えません）","the instantiation of generic function `{}` does not terminate (recursion whose type arguments grow with each call is not allowed)", def.name));
            }
            if count <= 256 {
                self.fn_queue.push((f, targs.to_vec()));
            }
        }
        name
    }

    /// Expression naming a free function from the current procedure (module-qualified when needed).
    pub(crate) fn fn_callee(&mut self, f: FnId, targs: &[Type]) -> VExpr {
        let name = self.fn_name(f, targs);
        let def = &self.prog.fns[f];
        let same_module =
            def.module == self.pc.emit_module && !self.pc.in_class && !self.pc.in_closure;
        if same_module {
            return VExpr::Name(name);
        }
        if !def.exported {
            self.force_public.insert(f);
        }
        if let Some(me) = self.closure_form(def.module) {
            return me.member(name);
        }
        self.module_member(def.module, name)
    }

    /// `Module.name`, a member of another module. Where the module's name means something else
    /// (a member of the class or the module being written, a local of the procedure: VBA does not
    /// tell names apart by case, so `Text.f` in a class with a field `text` is that field's `f`),
    /// the member is written alone when that finds it; otherwise it is error E0644.
    pub(crate) fn module_member(&mut self, module: ModuleId, name: String) -> VExpr {
        let qualifier = self.prog.modules[module].vba_name.clone();
        if !self.hides_name(&qualifier) {
            return VExpr::Name(qualifier).member(name);
        }
        if !self.hides_name(&name) && self.public_name_count(&name) == 1 {
            return VExpr::Name(name);
        }
        let m = self.src_module();
        let span = self.pc.closure_span.unwrap_or_default();
        let span = if span == Span::default() {
            self.frame()
                .fn_id
                .map(|f| self.prog.fns[f].name_span)
                .unwrap_or_default()
        } else {
            span
        };
        let q = &qualifier;
        self.diag(Severity::Error, m, span, "E0644", ras_i18n::trf!("`{q}.{name}` を VBA で書けません。ここでは `{q}` が、同じ名前（大文字小文字を区別しない）のメンバー・変数を指すためです。ファイル（モジュール）の名前か、そのメンバー・変数の名前を変えてください", "`{q}.{name}` cannot be written in VBA: here `{q}` means a member or variable of the same name (VBA does not tell names apart by case). Rename the file (the module) or that member or variable"));
        VExpr::Name(qualifier).member(name)
    }

    /// Whether `name` means a member of the class or the module being written, or a local of
    /// the procedure (compared without case, as VBA does).
    fn hides_name(&self, name: &str) -> bool {
        if self.pc.names.contains(&name.to_ascii_lowercase()) {
            return true;
        }
        let eq = |n: &str| n.eq_ignore_ascii_case(name);
        let class = self
            .pc
            .frames
            .first()
            .and_then(|fr| fr.fn_id)
            .and_then(|f| match self.prog.fns[f].kind {
                FnKind::Method { class, .. }
                | FnKind::Getter { class, .. }
                | FnKind::Setter { class, .. }
                | FnKind::Ctor { class } => Some(class),
                _ => None,
            });
        if self.pc.in_class {
            if let Some(c) = class {
                let cd = &self.prog.classes[c];
                if cd.fields.iter().any(|x| eq(&x.name))
                    || cd.methods.iter().any(|&f| eq(self.prog.fns[f].vba_name()))
                {
                    return true;
                }
            }
            return false;
        }
        let md = &self.prog.modules[self.pc.emit_module];
        md.fns.iter().any(|&f| {
            !matches!(self.prog.fns[f].kind, FnKind::Main | FnKind::ModInit)
                && eq(self.prog.fns[f].vba_name())
        }) || md.vars.iter().any(|&v| eq(&self.prog.vars[v].name))
    }

    /// How many modules of the project have a function or a variable named `name`.
    fn public_name_count(&self, name: &str) -> usize {
        self.prog
            .modules
            .iter()
            .filter(|md| {
                md.fns
                    .iter()
                    .any(|&f| self.prog.fns[f].vba_name().eq_ignore_ascii_case(name))
                    || md
                        .vars
                        .iter()
                        .any(|&v| self.prog.vars[v].name.eq_ignore_ascii_case(name))
            })
            .count()
    }

    /// Inside an arrow function of a form's code-behind, the form the closure was created in:
    /// the functions and variables of the code-behind are that instance's, not those of the
    /// form's default instance (which naming the form would load).
    fn closure_form(&self, module: ModuleId) -> Option<VExpr> {
        if self.pc.in_closure
            && self.prog.modules[module].is_form()
            && self.frame().module == module
        {
            self.frame().this.clone()
        } else {
            None
        }
    }

    pub(crate) fn var_ref(&mut self, v: VarId) -> VExpr {
        let d = &self.prog.vars[v];
        if d.declared {
            return VExpr::Name(d.emitted_name().to_string());
        }
        let name = names::module_ident(&d.name);
        let same_module =
            d.module == self.pc.emit_module && !self.pc.in_class && !self.pc.in_closure;
        if same_module {
            return VExpr::Name(name);
        }
        // A constant of a form (a sheet) stays private there: its value.
        let object_module = self.prog.modules[d.module].form.is_some();
        if object_module && !d.exported {
            if let Some(c) = self.const_literal(v) {
                return lit(c);
            }
            // VBA has no `Public` arrays and structures in an object module.
            let ty = d.ty.clone();
            if self.vtype(&ty).1 || ty.has_struct() {
                let m = self.src_module();
                let span = self.pc.closure_span.unwrap_or_default();
                self.diag(Severity::Error, m, span, "E0642", ras_i18n::trf!("アロー関数の中から、フォーム・シートのファイルの配列・構造体の変数 `{}` は参照できません（アロー関数は別のクラスになり、VBA はオブジェクト モジュールの配列・構造体を公開できないためです）。アロー関数の外で値を取り出すか、関数を通して読み書きしてください","an arrow function cannot refer to array or struct variable `{}` of a form or sheet file (the arrow function becomes a separate class, and VBA cannot make arrays and structs of an object module public). Read the value outside the arrow function, or read and write it through functions", d.name));
            }
        }
        if !d.exported {
            self.force_public_vars.insert(v);
        }
        if let Some(me) = self.closure_form(d.module) {
            return me.member(name);
        }
        self.module_member(d.module, name)
    }

    /// Initial value of a type (`None` for arrays, structs and other types without a literal default).
    pub(crate) fn default_value(&mut self, t: &Type) -> Option<VExpr> {
        Some(match t {
            Type::Byte | Type::Short => lit("0"),
            Type::Int | Type::Enum(_) => lit("0&"),
            Type::Long => lit("0^"),
            Type::Float => lit("0!"),
            Type::Double => lit("0#"),
            Type::Currency => lit("0@"),
            Type::Ptr => lit("0"),
            Type::Date => call("CDate", vec![lit("0")]),
            Type::Str => lit("vbNullString"),
            Type::Bool => lit("False"),
            Type::Any
            | Type::CellValue
            | Type::Decimal
            | Type::Error
            | Type::Null
            | Type::Param(_) => lit("Empty"),
            Type::Object | Type::Class(..) | Type::Map(..) | Type::Func(_) => lit("Nothing"),
            Type::Union(_) if t.is_object() => lit("Nothing"),
            Type::Union(_) => lit("Empty"),
            Type::Array(_) if self.vtype(t) == ("Variant".to_string(), false) => lit("Empty"),
            _ => return None,
        })
    }

    // ------------------------------------------------------------------ procedure context helpers

    pub(crate) fn frame(&self) -> &Frame {
        self.pc.frames.last().expect("no frame")
    }

    pub(crate) fn src_module(&self) -> ModuleId {
        self.pc
            .frames
            .last()
            .map(|f| f.module)
            .unwrap_or(self.pc.emit_module)
    }

    pub(crate) fn info(&self) -> &'p TypeInfo {
        &self.prog.modules[self.src_module()].info
    }

    /// Static type of an expression in the current instantiation.
    pub(crate) fn ty(&self, e: &Expr) -> Type {
        let t = self.info().ty(e.id);
        match self.pc.frames.last() {
            Some(f) if !f.env.is_empty() => t.subst(&f.env),
            _ => t,
        }
    }

    pub(crate) fn subst(&self, t: &Type) -> Type {
        match self.pc.frames.last() {
            Some(f) if !f.env.is_empty() => t.subst(&f.env),
            _ => t.clone(),
        }
    }

    pub(crate) fn emit(&mut self, s: VStmt) {
        self.pc.stmt_count += 1;
        self.pc.blocks.last_mut().expect("no block").push(s);
    }

    /// Runs `f`, collecting the statements it emits into a separate block.
    pub(crate) fn capture<R>(&mut self, f: impl FnOnce(&mut Self) -> R) -> (Vec<VStmt>, R) {
        self.pc.blocks.push(Vec::new());
        let r = f(self);
        (self.pc.blocks.pop().unwrap(), r)
    }

    pub(crate) fn out_len(&self) -> usize {
        self.pc.blocks.last().map_or(0, |b| b.len())
    }

    /// Reserves a procedure-unique identifier based on `base` (`x`, `x_2`, …; spec §13.1).
    pub(crate) fn unique(&mut self, base: &str) -> String {
        let mut candidate = base.to_string();
        let mut n = 1;
        loop {
            let lower = candidate.to_lowercase();
            if !self.pc.names.contains(&lower) && !self.global_names.contains(&lower) {
                self.pc.names.insert(lower);
                return candidate;
            }
            n += 1;
            candidate = format!("{base}_{n}");
        }
    }

    /// Declares a hoisted local (`Dim` at the top of the procedure).
    pub(crate) fn declare(&mut self, base: &str, t: &Type) -> String {
        let name = self.unique(base);
        let (ty, arr) = self.vtype(t);
        self.pc.locals.push((name.clone(), ty, arr));
        name
    }

    pub(crate) fn declare_raw(&mut self, base: &str, ty: &str, arr: bool) -> String {
        let name = self.unique(base);
        self.pc.locals.push((name.clone(), ty.to_string(), arr));
        name
    }

    pub(crate) fn temp(&mut self, t: &Type) -> String {
        self.pc.temp_n += 1;
        let base = format!("ras_t{}", self.pc.temp_n);
        self.declare(&base, t)
    }

    pub(crate) fn label(&mut self, prefix: &str) -> String {
        self.pc.label_n += 1;
        let base = format!("{prefix}_{}", self.pc.label_n);
        self.unique(&base)
    }

    /// Name for a user local in the current frame (`ras_inl{N}_{name}` inside inlined bodies).
    /// VBA identifier of a local variable or parameter. Besides the reserved and well-known names,
    /// the name of any bundled host global is avoided: a local `workbooks` would shadow `Workbooks`,
    /// and the VBE would rewrite the casing of every use of it (spec §13.6).
    pub(crate) fn local_ident(&self, name: &str) -> String {
        let base = names::local_ident(name);
        if base == name
            && self
                .prog
                .host_global_names
                .contains_key(&name.to_lowercase())
        {
            format!("{base}_")
        } else {
            base
        }
    }

    pub(crate) fn local_name(&mut self, name: &str, t: &Type) -> String {
        let base = match self.frame().inl {
            Some(n) => format!("ras_inl{n}_{}", names::valid_ident(name)),
            None => self.local_ident(name),
        };
        self.declare(&base, t)
    }

    pub(crate) fn bind(&mut self, local: LocalId, b: Binding) {
        self.pc.frames.last_mut().unwrap().locals.insert(local, b);
    }

    pub(crate) fn local_expr(&self, local: LocalId) -> VExpr {
        match self.frame().locals.get(&local) {
            Some(Binding::Var(n)) => VExpr::Name(n.clone()),
            Some(Binding::Expr(e)) => e.clone(),
            None => VExpr::Name(format!("ras_unbound_{local}")),
        }
    }

    pub(crate) fn local_ty(&self, local: LocalId) -> Type {
        let f = self.frame();
        match f.fn_id {
            Some(id) => self.prog.fns[id]
                .locals
                .get(local)
                .map(|l| l.ty.subst(&f.env))
                .unwrap_or(Type::Error),
            None => Type::Error,
        }
    }

    pub(crate) fn line_of(&self, span: Span) -> u32 {
        self.prog.modules[self.src_module()].line_of(u32::from(span.start()))
    }

    // ------------------------------------------------------------------ functions

    fn yield_plan(&mut self, f: FnId) -> std::rc::Rc<HashSet<u32>> {
        if let Some(p) = self.yield_plans.get(&f) {
            return p.clone();
        }
        let def = &self.prog.fns[f];
        let mut set = HashSet::new();
        let enabled = self.cfg.doevents.enabled
            && !def.attrs.nodoevents
            && (!self.no_yield.contains(&f) || def.attrs.doevents);
        if let Some(body) = def.decl.as_ref().and_then(|d| d.body.as_ref()) {
            stmt::plan_yields(self, f, &body.stmts, enabled, &mut set);
        }
        let rc = std::rc::Rc::new(set);
        self.yield_plans.insert(f, rc.clone());
        rc
    }

    pub(crate) fn current_yield_plan(&mut self) -> std::rc::Rc<HashSet<u32>> {
        match self.frame().fn_id {
            Some(f) => self.yield_plan(f),
            None => std::rc::Rc::new(HashSet::new()),
        }
    }

    fn doc_lines(doc: &Option<String>) -> (Vec<String>, Option<String>) {
        let Some(doc) = doc else {
            return (Vec::new(), None);
        };
        // The summary is the first paragraph (spec §16.1.3).
        let summary: Vec<&str> = doc
            .lines()
            .take_while(|l| !l.trim().is_empty() && !l.trim_start().starts_with('@'))
            .collect();
        if summary.is_empty() {
            return (Vec::new(), None);
        }
        let one_line = summary.join(" ");
        (
            summary.iter().map(|s| s.to_string()).collect(),
            Some(one_line),
        )
    }

    fn emit_fn_instance(&mut self, f: FnId, targs: &[Type]) {
        let prog = self.prog;
        let def = &prog.fns[f];
        let mi = self.std_vmodule(def.module);
        let name = self.fn_name(f, targs);
        let env: HashMap<String, Type> = def
            .type_params
            .iter()
            .zip(targs.iter())
            .map(|(p, a)| (p.name.clone(), a.clone()))
            .collect();
        // In a form, only `export` makes a member public: handlers are called from the form itself.
        // In a sheet's file too, where the handlers are called from the sheet's own module.
        let public = (def.exported && !def.ribbon_returns())
            || (def.is_ribbon() && !def.ribbon_returns())
            || (!def.attrs.form_member
                && (def.attrs.macro_entry
                    || (!def.attrs.on_events.is_empty() && !def.attrs.doc_member)
                    || matches!(def.kind, FnKind::Main | FnKind::ModInit)));
        if let Some(mut p) = self.build_proc(f, env.clone(), None, name.clone(), public) {
            if self.is_form_ctor(f) {
                // Called by the factory in `RAS_Glue`; `Friend` takes structs too.
                p.public = true;
                p.friend = true;
            }
            self.fn_procs.entry(f).or_default().push((mi, name));
            let twin = self.set_twin(f, &env, &p);
            let callback = def.ribbon_returns().then(|| self.ribbon_callback(f, &p));
            self.out[mi].procs.push(p);
            self.out[mi].procs.extend(twin);
            self.out[mi].procs.extend(callback);
        }
        if def.is_macro_entry() {
            self.macros.push(format!(
                "{}.{}",
                prog.modules[def.module].vba_name,
                def.proc_ident()
            ));
        }
    }

    /// The `Sub` Excel calls for a ribbon callback that gives a value (spec §12.5): it takes the
    /// callback's arguments and a last `ByRef returnedVal`, and stores in it what the function
    /// (emitted as `RAS_Rb_<name>`) returns.
    fn ribbon_callback(&self, f: FnId, inner: &VProc) -> VProc {
        let def = &self.prog.fns[f];
        let mut params: Vec<VParam> = inner
            .params
            .iter()
            .map(|p| VParam {
                optional_default: None,
                ..p.clone()
            })
            .collect();
        let args: Vec<String> = params.iter().map(|p| p.name.clone()).collect();
        let mut ret = "returnedVal".to_string();
        while args.iter().any(|a| a.eq_ignore_ascii_case(&ret)) {
            ret.push('_');
        }
        params.push(VParam {
            name: ret.clone(),
            byref: true,
            ty: "Variant".into(),
            is_array: false,
            optional_default: None,
            param_array: false,
        });
        let call = format!("{}({})", inner.name, args.join(", "));
        let line = if def.ret_ty().is_object() {
            format!("Set {ret} = {call}")
        } else {
            format!("{ret} = {call}")
        };
        VProc {
            kind: ProcKind::Sub,
            public: true,
            friend: false,
            name: def.proc_ident(),
            params,
            ret: None,
            locals: Vec::new(),
            body: vec![VStmt::Raw(line)],
            leading_comments: Vec::new(),
            attributes: Vec::new(),
            source: inner.source,
        }
    }

    /// The argument of type `IRibbonUI` of a function (that of a ribbon's `onLoad` callback).
    fn ribbon_ui_param(&self, f: FnId) -> Option<usize> {
        self.prog.fns[f].params.iter().position(|p| match &p.ty {
            Type::Class(c, _) => self.prog.classes[*c].name.eq_ignore_ascii_case("IRibbonUI"),
            _ => false,
        })
    }

    /// The `Property Set` that goes with the `Property Let` of a setter whose value is a
    /// `Variant` (`any`): such a property is assigned to with `Let` or with `Set`, whichever
    /// the value needs (spec §2.3), and VBA wants a procedure for each.
    fn set_twin(&self, f: FnId, env: &HashMap<String, Type>, p: &VProc) -> Option<VProc> {
        let value = self.prog.fns[f].params.last()?;
        if p.kind != ProcKind::PropertyLet || !value.ty.subst(env).is_dynamic() {
            return None;
        }
        let mut twin = p.clone();
        twin.kind = ProcKind::PropertySet;
        twin.leading_comments.clear();
        twin.attributes.clear();
        Some(twin)
    }

    /// Builds the VBA procedure for function `f` instantiated with `env`.
    pub(crate) fn build_proc(
        &mut self,
        f: FnId,
        env: HashMap<String, Type>,
        class: Option<(ClassId, Vec<Type>)>,
        name: String,
        public: bool,
    ) -> Option<VProc> {
        let prog = self.prog;
        let def = &prog.fns[f];
        let decl = def.decl.clone()?;
        let body = decl.body.as_ref()?;
        let md = &prog.modules[def.module];
        let this_vba = match &class {
            Some((c, args)) => Some(self.class_name(*c, args)),
            None => md.form.is_some().then(|| md.vba_name.clone()),
        };
        let saved = std::mem::take(&mut self.pc);
        self.pc.emit_module = def.module;
        self.pc.in_class = class.is_some();
        self.pc.this_vba = this_vba;
        self.pc.blocks.push(Vec::new());
        self.pc.names.insert(name.to_lowercase());
        if let Some((c, _)) = &class {
            for fld in &prog.classes[*c].fields {
                self.pc.names.insert(fld.name.to_lowercase());
            }
            for &m in &prog.classes[*c].methods {
                self.pc.names.insert(prog.fns[m].name.to_lowercase());
            }
        }
        let ret_ty = def.ret_ty().subst(&env);
        let env_copy = env.clone();
        let is_instance = matches!(
            def.kind,
            FnKind::Method {
                is_static: false,
                ..
            } | FnKind::Getter {
                is_static: false,
                ..
            } | FnKind::Setter {
                is_static: false,
                ..
            } | FnKind::Ctor { .. }
        );
        let mut frame = Frame {
            module: def.module,
            fn_id: Some(f),
            env,
            locals: HashMap::new(),
            this: is_instance.then(|| lit("Me")),
            inl: None,
        };
        let mut params = Vec::new();
        // `...rest` (spec §3.5): the `ParamArray` and the local array it is copied into.
        let mut rest_copy = None;
        // A constructor is reached through its factory, which takes the `ParamArray`.
        let is_ctor = matches!(def.kind, FnKind::Ctor { .. }) || self.is_form_ctor(f);
        for p in &def.params {
            let pty = p.ty.subst(&frame.env);
            let base = if def.locals[p.local].kind == LocalKind::This {
                "this_".to_string()
            } else {
                self.local_ident(&p.name)
            };
            let pname = self.unique(&base);
            if p.rest && !is_ctor {
                let local = self.declare(&format!("ras_{base}"), &pty);
                frame.locals.insert(p.local, Binding::Var(local.clone()));
                rest_copy = Some((pname.clone(), local));
                params.push(VParam {
                    name: pname,
                    byref: true,
                    ty: "Variant".into(),
                    is_array: true,
                    optional_default: None,
                    param_array: true,
                });
                continue;
            }
            let (ty, is_array) = self.vtype(&pty);
            let byref = p.mode == PassMode::ByRef || is_array || matches!(pty, Type::Struct(_));
            // Constant defaults are also declared as `Optional` so that callers outside RAS can omit them.
            // (The value a setter receives is never omitted.)
            let setter_value = def.is_setter() && p.local + 1 == def.params.len();
            let optional_default = if byref || setter_value {
                None
            } else {
                match &p.default {
                    Some(d) => expr::literal_default(d, &pty),
                    None if p.optional => self
                        .default_value(&pty)
                        .map(|v| v.print())
                        // (`= Nothing` is a default VBA accepts: code outside RAS — a
                        // `vba` block, a macro of a button — can leave the argument out.)
                        .filter(|s| !s.starts_with("CDate")),
                    None => None,
                }
            };
            frame.locals.insert(p.local, Binding::Var(pname.clone()));
            params.push(VParam {
                name: pname,
                byref,
                ty,
                is_array,
                optional_default,
                param_array: false,
            });
        }
        if matches!(def.kind, FnKind::ModInit) && !def.attrs.form_member {
            // A dummy parameter keeps the initializer out of Excel's macro list.
            params.push(VParam {
                name: "ras_dummy".into(),
                byref: false,
                ty: "Long".into(),
                is_array: false,
                optional_default: Some("0&".into()),
                param_array: false,
            });
        }
        // `Optional` parameters must be trailing in VBA (before the value of a `Property Let`).
        let mut seen_required = false;
        let skip = usize::from(def.is_setter());
        for p in params.iter_mut().rev().skip(skip) {
            if p.optional_default.is_none() {
                seen_required = true;
            } else if seen_required {
                p.optional_default = None;
            }
        }
        let (kind, exit_kw) = match (def.accessor_kind(), &ret_ty) {
            (Some(ast::AccessorKind::Get), _) => (ProcKind::PropertyGet, "Property"),
            (Some(ast::AccessorKind::Set), _) => {
                let obj = def
                    .params
                    .last()
                    .is_some_and(|p| p.ty.subst(&frame.env).is_object());
                (
                    if obj {
                        ProcKind::PropertySet
                    } else {
                        ProcKind::PropertyLet
                    },
                    "Property",
                )
            }
            (_, Type::Void) => (ProcKind::Sub, "Sub"),
            _ => (ProcKind::Function, "Function"),
        };
        let entry = def.is_macro_entry() || def.is_ribbon();
        let fast = def.attrs.fast;
        self.pc.exit_kw = exit_kw;
        self.pc.proc_name = name.clone();
        self.pc.ret_ty = ret_ty.clone();
        self.pc.display_name = format!("{}.{}", md.vba_name, def.name);
        self.pc.uses_handler = entry || fast || stmt::needs_handler(&body.stmts);
        if entry || fast {
            let l = self.unique("RAS_Exit");
            self.pc.exit_label = Some(l);
        }
        self.pc.frames.push(frame);
        self.pc.rets.push(RetMode::Proc);
        self.pc.inline_stack.push(f);

        let mut prologue = Vec::new();
        let mut epilogue = Vec::new();
        if entry {
            let mut flags = 0;
            // Excel asks a ribbon callback for a value whenever it draws the ribbon, also while
            // a macro runs (spec §12.5): it is no command the user gives twice.
            let ribbon_load = def.is_ribbon() && self.ribbon_ui_param(f).is_some();
            if def.attrs.reentrant || def.ribbon_returns() || ribbon_load {
                flags |= 1;
            }
            if def.attrs.silent {
                flags |= 2;
            }
            if def.attrs.nocancel {
                flags |= 4;
            }
            let mut args = vec![lit(format!("\"{}\"", self.pc.display_name))];
            if flags != 0 {
                args.push(long(flags));
            }
            prologue.push(VStmt::Raw(format!(
                "If Not {} Then Exit {exit_kw}",
                call("RAS_Enter", args).print()
            )));
        }
        if self.pc.uses_handler {
            prologue.push(VStmt::Raw("On Error GoTo RAS_Handler".into()));
            self.pc.names.insert("ras_handler".into());
        }
        if fast {
            prologue.push(call_stmt("RAS_SuspendAll", vec![]));
            epilogue.push(call_stmt("RAS_ResumeAll", vec![]));
        }
        if entry {
            epilogue.push(call_stmt("RAS_Leave", vec![]));
        }
        for s in prologue {
            self.emit(s);
        }
        // The `onLoad` callback keeps the `IRibbonUI` it is given (spec §12.5).
        if let Some(i) = self.ribbon_ui_param(f).filter(|_| def.is_ribbon()) {
            let ribbon = params[i].name.clone();
            self.emit(call_stmt("RAS_RibbonSet", vec![vname(&ribbon)]));
        }
        if let Some((from, to)) = rest_copy {
            self.emit(param_array_copy(&from, &to));
        }
        let has_epilogue = !epilogue.is_empty();
        self.stmts(&body.stmts, true);
        if let Some(l) = self.pc.exit_label.clone() {
            if self.pc.exit_label_used || has_epilogue {
                self.emit(VStmt::Label(l));
            }
        }
        for s in epilogue.clone() {
            self.emit(s);
        }
        if self.pc.uses_handler {
            self.emit(VStmt::Exit(exit_kw));
            self.emit(VStmt::Label("RAS_Handler".into()));
            let file = lit(format!("\"{}\"", md.rel_path.replace('"', "")));
            self.emit(call_stmt(
                "RAS_ErrCapture",
                vec![
                    name_member("Err", "Number"),
                    name_member("Err", "Source"),
                    name_member("Err", "Description"),
                    lit("Erl"),
                    file,
                ],
            ));
            let arms = std::mem::take(&mut self.pc.handler_arms);
            if !arms.is_empty() {
                let cases = arms
                    .into_iter()
                    .map(|(id, body)| (vec![long(id as i64)], body))
                    .collect();
                self.emit(VStmt::Select {
                    expr: vname("ras_tryId"),
                    cases,
                    els: None,
                });
            }
            if entry {
                // Outermost entry: restore application state and report; nested: propagate to the caller.
                let exit_label = self.pc.exit_label.clone().unwrap();
                let mut fail_args = vec![lit(format!("\"{}\"", self.pc.display_name))];
                if let Some(h) = &def.attrs.on_error {
                    fail_args.push(lit(format!("\"{}\"", h.replace('"', ""))));
                }
                self.emit(VStmt::Raw(format!(
                    "If {} Then Resume {exit_label}",
                    call("RAS_Fail", fail_args).print()
                )));
            }
            for s in epilogue {
                self.emit(s);
            }
            self.emit(call_stmt("RAS_Rethrow", vec![]));
        }
        if self.pc.uses_try_id {
            self.pc
                .locals
                .insert(0, ("ras_tryId".into(), "Long".into(), false));
        }
        let body_stmts = self.pc.blocks.pop().unwrap();
        let locals = std::mem::take(&mut self.pc.locals);
        let inlined = std::mem::take(&mut self.pc.inline_sizes);
        self.pc = saved;
        let module_vba = match &class {
            Some((c, args)) => self.class_name(*c, args),
            None => md.vba_name.clone(),
        };
        self.procs.insert(
            (module_vba.to_lowercase(), name.to_lowercase()),
            ProcOrigin {
                module: def.module,
                span: def.name_span,
                function: def.name.clone(),
                inlined,
            },
        );

        let (leading_comments, summary) = Self::doc_lines(&def.doc);
        let mut attributes = Vec::new();
        // A property has one description: that of its getter when it has one.
        let described = !def.is_setter() || prog.accessor_pair(f).0.is_none();
        if let (true, true, Some(s)) = (public, described, summary) {
            // Characters outside the target code page cannot appear in an Attribute line.
            let text: String = s
                .chars()
                .filter(|c| !c.is_control() && self.encodable(c.encode_utf8(&mut [0; 4])))
                .take(240)
                .collect();
            if !text.trim().is_empty() {
                attributes.push(format!(
                    "Attribute {name}.VB_Description = \"{}\"",
                    text.replace('"', "\"\"")
                ));
            }
        }
        let (rt, rarr) = self.vtype(&ret_ty);
        let ret = match kind {
            ProcKind::Function | ProcKind::PropertyGet => {
                Some(if rarr { format!("{rt}()") } else { rt })
            }
            _ => None,
        };
        // A class module cannot expose a `Type` of a standard module through a public member.
        let friend = class.is_some()
            && public
            && (ret_ty.has_struct()
                || def
                    .params
                    .iter()
                    .any(|p| p.ty.subst(&env_copy).has_struct()));
        Some(VProc {
            kind,
            public,
            friend,
            name,
            params,
            ret,
            locals,
            body: body_stmts,
            leading_comments,
            attributes,
            source: Some(0),
        })
    }

    // ------------------------------------------------------------------ classes

    fn emit_class(&mut self, c: ClassId, targs: &[Type]) {
        let prog = self.prog;
        let def = &prog.classes[c];
        let name = self.class_name(c, targs);
        let env = prog.class_env(c, targs);
        let md = &prog.modules[def.module];
        let ci = self.vmodule(&name, VModuleKind::Class);
        self.out[ci].sources.push(md.rel_path.clone());
        if def.predeclared {
            self.out[ci]
                .class_attrs
                .push(("VB_PredeclaredId".into(), "True".into()));
        }
        let (doc, _) = Self::doc_lines(&def.doc);
        self.out[ci].leading_comments = doc;

        if def.kind == ClassKind::Interface {
            for fld in &def.fields {
                let (ty, arr) = self.vtype(&fld.ty.subst(&env));
                let ty = if arr { "Variant".to_string() } else { ty };
                self.out[ci]
                    .decls
                    .push(format!("Public {} As {ty}", names::member_ident(&fld.name)));
            }
            for &m in &def.methods {
                let p = self.signature_stub(m, &env, names::member_ident(&prog.fns[m].name), true);
                self.out[ci].procs.push(p);
            }
            return;
        }

        for iface in &def.implements {
            if let Type::Class(i, iargs) = iface.subst(&env) {
                let iname = self.class_name(i, &iargs);
                self.out[ci].implements.push(iname);
            }
        }
        let mi = self.std_vmodule(def.module);
        let mut init_stmts: Vec<(usize, bool)> = Vec::new();
        for (idx, fld) in def.fields.iter().enumerate() {
            let fty = fld.ty.subst(&env);
            let (ty, arr) = self.vtype(&fty);
            let fname = names::member_ident(&fld.name);
            if fld.is_static {
                let vis = "Public";
                let sname = format!("{}_{}", names::member_ident(&def.name), fld.name);
                self.out[mi].decls.push(ptr_conditional(
                    &format!("{vis} {sname}{} As {ty}", if arr { "()" } else { "" }),
                    self.cfg.target.vba6,
                ));
            } else if fld.vis == Visibility::Public && fty.is_array() {
                // VBA does not allow public array fields, and an array in a public Variant field
                // cannot be changed through the object (`ReDim obj.f(…)`, `obj.f(0) = 1`): a
                // private backing field, the whole array as a Variant property, and properties
                // of an element and of the length (`fields::rewrite` uses them from outside).
                let backing = format!("f_{fname}");
                self.out[ci].decls.push(if arr {
                    format!("Private {backing}() As {ty}")
                } else {
                    format!("Private {backing} As Variant")
                });
                let dims = fty.dims();
                let kind = fields::ElemKind::of(fty.elem().unwrap_or(&Type::Any));
                let ety = if arr {
                    ty.clone()
                } else {
                    "Variant".to_string()
                };
                self.out[ci]
                    .procs
                    .extend(fields::accessors(&fname, &backing, &ety, dims, kind));
            } else {
                let vis = if fld.vis == Visibility::Public {
                    "Public"
                } else {
                    "Private"
                };
                let with_events = if self.with_events.contains(&EventSource::Field(c, idx)) {
                    "WithEvents "
                } else {
                    ""
                };
                self.out[ci].decls.push(ptr_conditional(
                    &format!(
                        "{vis} {with_events}{fname}{} As {ty}",
                        if arr { "()" } else { "" }
                    ),
                    self.cfg.target.vba6,
                ));
            }
            if fld.init.is_some() {
                init_stmts.push((idx, fld.is_static));
            }
        }
        // Field initializers run in Class_Initialize (instance) / the init glue (static).
        for is_static in [false, true] {
            let fields: Vec<usize> = init_stmts
                .iter()
                .filter(|x| x.1 == is_static)
                .map(|x| x.0)
                .collect();
            if fields.is_empty() {
                continue;
            }
            let saved = std::mem::take(&mut self.pc);
            self.pc.emit_module = def.module;
            self.pc.in_class = !is_static;
            self.pc.this_vba = (!is_static).then(|| name.clone());
            self.pc.blocks.push(Vec::new());
            self.pc.exit_kw = "Sub";
            self.pc.frames.push(Frame {
                module: def.module,
                fn_id: None,
                env: env.clone(),
                locals: HashMap::new(),
                this: (!is_static).then(|| lit("Me")),
                inl: None,
            });
            self.pc.rets.push(RetMode::Proc);
            for idx in fields {
                let fld = &def.fields[idx];
                let fty = fld.ty.subst(&env);
                let target = self.field_target(c, idx, &fty, None);
                let init = fld.init.clone().unwrap();
                self.expr_into(&init, &target, &fty);
            }
            let body = self.pc.blocks.pop().unwrap();
            let locals = std::mem::take(&mut self.pc.locals);
            self.pc = saved;
            if is_static {
                let pname = format!("RAS_StaticInit_{name}");
                self.out[mi].procs.push(VProc {
                    kind: ProcKind::Sub,
                    public: true,
                    friend: false,
                    name: pname.clone(),
                    params: vec![VParam {
                        name: "ras_dummy".into(),
                        byref: false,
                        ty: "Long".into(),
                        is_array: false,
                        optional_default: Some("0&".into()),
                        param_array: false,
                    }],
                    ret: None,
                    locals,
                    body,
                    leading_comments: vec![],
                    attributes: vec![],
                    source: Some(0),
                });
                self.init_calls.push(format!("{}.{pname}", md.vba_name));
            } else {
                self.out[ci].procs.push(VProc {
                    kind: ProcKind::Sub,
                    public: false,
                    friend: false,
                    name: "Class_Initialize".into(),
                    params: vec![],
                    ret: None,
                    locals,
                    body,
                    leading_comments: vec![],
                    attributes: vec![],
                    source: Some(0),
                });
            }
        }
        // Event procedures of the fields whose objects are listened to (spec §12.2.2).
        let handlers: Vec<FnId> = def
            .methods
            .iter()
            .copied()
            .filter(|&m| !prog.fns[m].attrs.on_events.is_empty())
            .collect();
        self.emit_with_events(ci, &name, &handlers, true);
        for &m in &def.methods {
            let d = &prog.fns[m];
            if d.is_generic() {
                self.diag(Severity::Error, d.module, d.name_span, "E0601", ras_i18n::tr!("クラスのジェネリックメソッドにはまだ対応していません。モジュールのジェネリック関数（拡張メソッド）を使ってください", "generic methods of classes are not supported yet. Use a generic function of a module (an extension method)"));
                continue;
            }
            // An event (spec §12.2.2): VBA's `Event`, and the procedure that raises it.
            if d.attrs.event {
                let mut p = self.signature_stub(m, &env, d.proc_ident(), true);
                let event = names::member_ident(&d.name);
                let list = |f: &dyn Fn(&VParam) -> String| {
                    p.params.iter().map(f).collect::<Vec<_>>().join(", ")
                };
                self.out[ci].decls.push(format!(
                    "Public Event {event}({})",
                    list(&|x| format!(
                        "{} {}{} As {}",
                        if x.byref { "ByRef" } else { "ByVal" },
                        x.name,
                        if x.is_array { "()" } else { "" },
                        x.ty
                    ))
                ));
                let args = list(&|x| x.name.clone());
                p.body = vec![VStmt::Raw(if args.is_empty() {
                    format!("RaiseEvent {event}")
                } else {
                    format!("RaiseEvent {event}({args})")
                })];
                self.out[ci].procs.push(p);
                continue;
            }
            let is_static = matches!(
                d.kind,
                FnKind::Method {
                    is_static: true,
                    ..
                } | FnKind::Getter {
                    is_static: true,
                    ..
                } | FnKind::Setter {
                    is_static: true,
                    ..
                }
            );
            let pname = self.fn_name(m, &[]);
            if is_static {
                if let Some(p) = self.build_proc(m, env.clone(), None, pname, true) {
                    let twin = self.set_twin(m, &env, &p);
                    self.out[mi].procs.push(p);
                    self.out[mi].procs.extend(twin);
                }
            } else if let Some(p) = self.build_proc(
                m,
                env.clone(),
                Some((c, targs.to_vec())),
                pname.clone(),
                d.vis == Visibility::Public,
            ) {
                // (A private method called from an arrow function's class is made public.)
                self.fn_procs.entry(m).or_default().push((ci, pname));
                let twin = self.set_twin(m, &env, &p);
                self.out[ci].procs.push(p);
                self.out[ci].procs.extend(twin);
            }
        }
        // Constructor + factory function (`New_Foo(args)`).
        let mut factory_params = Vec::new();
        let mut factory_args = Vec::new();
        let mut factory_locals = Vec::new();
        let fname = format!("New_{name}");
        let mut body = Vec::new();
        if let Some(ctor) = def.ctor {
            if let Some(p) = self.build_proc(
                ctor,
                env.clone(),
                Some((c, targs.to_vec())),
                "RAS_Init".into(),
                true,
            ) {
                factory_params = p.params.clone();
                let has_rest = prog.fns[ctor].params.last().is_some_and(|x| x.rest);
                (factory_locals, body, factory_args) = factory_rest(&mut factory_params, has_rest);
                self.out[ci].procs.push(p);
            }
        }
        body.push(set(vname(fname.clone()), lit(format!("New {name}"))));
        if def.ctor.is_some() {
            body.push(VStmt::Call {
                target: vname(fname.clone()).member("RAS_Init"),
                args: factory_args,
            });
        }
        self.out[mi].procs.push(VProc {
            kind: ProcKind::Function,
            public: true,
            friend: false,
            name: fname,
            params: factory_params,
            ret: Some(name.clone()),
            locals: factory_locals,
            body,
            leading_comments: vec![],
            attributes: vec![],
            source: None,
        });
        // Interface forwarding stubs: `Private Function IShape_area() ...`.
        for iface in &def.implements {
            let Type::Class(i, iargs) = iface.subst(&env) else {
                continue;
            };
            let iname = self.class_name(i, &iargs);
            let ienv = prog.class_env(i, &iargs);
            let idef = &prog.classes[i];
            for &m in &idef.methods {
                let mname = names::member_ident(&prog.fns[m].name);
                let mut p = self.signature_stub(m, &ienv, format!("{iname}_{mname}"), false);
                let args: Vec<VExpr> = p.params.iter().map(|x| vname(x.name.clone())).collect();
                let target = lit("Me").member(mname);
                let ret = prog.fns[m].ret_ty().subst(&ienv);
                p.body = if ret == Type::Void {
                    vec![VStmt::Call { target, args }]
                } else {
                    let value = if args.is_empty() {
                        target
                    } else {
                        target.index(args)
                    };
                    vec![VStmt::Assign {
                        target: vname(p.name.clone()),
                        value,
                        set: ret.is_object(),
                    }]
                };
                self.out[ci].procs.push(p);
            }
            for fld in &idef.fields {
                let fty = fld.ty.subst(&ienv);
                let (ty, arr) = self.vtype(&fty);
                let ty = if arr { "Variant".to_string() } else { ty };
                let pname = format!("{iname}_{}", names::member_ident(&fld.name));
                let me = lit("Me").member(names::member_ident(&fld.name));
                let obj = fty.is_object();
                self.out[ci].procs.push(VProc {
                    kind: ProcKind::PropertyGet,
                    public: false,
                    friend: false,
                    name: pname.clone(),
                    params: vec![],
                    ret: Some(ty.clone()),
                    locals: vec![],
                    body: vec![VStmt::Assign {
                        target: vname(pname.clone()),
                        value: me.clone(),
                        set: obj,
                    }],
                    leading_comments: vec![],
                    attributes: vec![],
                    source: None,
                });
                if !fld.readonly {
                    self.out[ci].procs.push(VProc {
                        kind: if obj {
                            ProcKind::PropertySet
                        } else {
                            ProcKind::PropertyLet
                        },
                        public: false,
                        friend: false,
                        name: pname,
                        params: vec![VParam {
                            name: "ras_v".into(),
                            byref: false,
                            ty,
                            is_array: false,
                            optional_default: None,
                            param_array: false,
                        }],
                        ret: None,
                        locals: vec![],
                        body: vec![VStmt::Assign {
                            target: me,
                            value: vname("ras_v"),
                            set: obj,
                        }],
                        leading_comments: vec![],
                        attributes: vec![],
                        source: None,
                    });
                }
            }
        }
    }

    /// An empty procedure with the signature of `f` (interface members and forwarding stubs).
    fn signature_stub(
        &mut self,
        f: FnId,
        env: &HashMap<String, Type>,
        name: String,
        public: bool,
    ) -> VProc {
        let def = &self.prog.fns[f];
        let mut params = Vec::new();
        for p in &def.params {
            let pty = p.ty.subst(env);
            let (ty, is_array) = self.vtype(&pty);
            let byref = p.mode == PassMode::ByRef || is_array;
            params.push(VParam {
                name: self.local_ident(&p.name),
                byref,
                ty,
                is_array,
                optional_default: None,
                param_array: false,
            });
        }
        let ret_ty = def.ret_ty().subst(env);
        let (rt, rarr) = self.vtype(&ret_ty);
        let (kind, ret) = if ret_ty == Type::Void {
            (ProcKind::Sub, None)
        } else {
            (
                ProcKind::Function,
                Some(if rarr { format!("{rt}()") } else { rt }),
            )
        };
        let (leading_comments, _) = Self::doc_lines(&def.doc);
        VProc {
            kind,
            public,
            friend: false,
            name,
            params,
            ret,
            locals: vec![],
            body: vec![],
            leading_comments,
            attributes: vec![],
            source: None,
        }
    }

    /// Assignment target for a field of class `c` (`obj.field`, bare `field` inside the class, or the static variable).
    pub(crate) fn field_target(
        &mut self,
        c: ClassId,
        idx: usize,
        fty: &Type,
        object: Option<VExpr>,
    ) -> VExpr {
        let def = &self.prog.classes[c];
        let fld = &def.fields[idx];
        if def.kind == ClassKind::Host {
            // A property of a host object keeps the type library's spelling, reserved word or not (`ws.Type`).
            let fname = fld.emitted_name().to_string();
            return match object {
                Some(o) => o.member(fname),
                None => VExpr::Name(fname),
            };
        }
        let fname = names::member_ident(&fld.name);
        if fld.is_static {
            let sname = format!("{}_{}", names::member_ident(&def.name), fld.name);
            let md = &self.prog.modules[def.module];
            return VExpr::Name(md.vba_name.clone()).member(sname);
        }
        let public_array = fld.vis == Visibility::Public && fty.is_array();
        match object {
            // Inside the class the (backing) field is addressed directly.
            None => VExpr::Name(if public_array {
                format!("f_{fname}")
            } else {
                fname
            }),
            Some(o) if o.is_lit("Me") => VExpr::Name(if public_array {
                format!("f_{fname}")
            } else {
                fname
            }),
            // From outside the class, through its properties: marked for `fields::rewrite`.
            Some(o) if public_array && def.kind == ClassKind::Class => {
                let (ty, arr) = self.vtype(fty);
                let kind = fields::ElemKind::of(fty.elem().unwrap_or(&Type::Any));
                o.member(fields::array_marker(&fname, &ty, arr, kind))
            }
            Some(o) if fld.vis == Visibility::Public && def.kind == ClassKind::Class => {
                let (ty, _) = self.vtype(fty);
                o.member(fields::scalar_marker(
                    &fname,
                    &ty,
                    fields::ElemKind::of(fty),
                ))
            }
            Some(o) => o.member(fname),
        }
    }

    // ------------------------------------------------------------------ events and init glue (spec §12)

    /// Event procedures of the sheets and of the workbook (spec §12.2): the handlers of
    /// `objects/<CodeName>.ras` (`@on("Worksheet.Change")`, `@on("CommandButton1.Click")`) and of
    /// `objects/ThisWorkbook.ras` (`@on("Workbook.Open")`) are called from the event procedure
    /// generated in the same module. `ThisWorkbook` also gets the calls that make sure the
    /// project is initialised (spec §12.3), file or not.
    fn emit_events(&mut self) {
        let prog = self.prog;
        // `@on` belongs to the file of what raises the event.
        for f in &prog.fns {
            if prog.modules[f.module].form.is_some()
                || prog.modules[f.module].kind != ModuleKind::User
            {
                continue;
            }
            // (Methods of a class: `emit_with_events`.)
            if !matches!(f.kind, FnKind::Free) {
                continue;
            }
            for ev in &f.attrs.on_events {
                if let Some(EventSource::Var(v)) = prog.event_source(f.id, &ev.target) {
                    self.diag(Severity::Error, f.module, ev.span, "E0610", ras_i18n::trf!("`@on(\"{}.{}\")`: 標準モジュールの変数 `{}` のイベントは受け取れません（VBA の `WithEvents` は、標準モジュールに置けません）。変数とハンドラを、クラスのフィールドとメソッドにするか、`objects/` のシート・`ThisWorkbook` のファイルに移してください","`@on(\"{}.{}\")`: the events of variable `{}` of a standard module cannot be received (VBA's `WithEvents` cannot be used in a standard module). Make the variable and the handler a field and a method of a class, or move them to a sheet's or `ThisWorkbook`'s file in `objects/`", ev.target, ev.event, prog.vars[v].name));
                    continue;
                }
                let wb = ev.target.eq_ignore_ascii_case("Workbook")
                    || ev.target.eq_ignore_ascii_case("ThisWorkbook");
                let file = if wb {
                    "objects/ThisWorkbook.ras".to_string()
                } else if ev.target.eq_ignore_ascii_case("Worksheet") {
                    ras_i18n::tr!(
                        "objects/<シートのコード名>.ras",
                        "objects/<sheet code name>.ras"
                    )
                    .to_string()
                } else {
                    format!("objects/{}.ras", ev.target)
                };
                let on = if wb {
                    format!("Workbook.{}", ev.event)
                } else {
                    format!("Worksheet.{}", ev.event)
                };
                self.diag(Severity::Error, f.module, ev.span, "E0610", ras_i18n::trf!("`@on(\"{}.{}\")`: イベントハンドラは、そのイベントを起こすシート・ブックのファイルに書きます。`{file}` に `@on(\"{on}\")` として書いてください（`src/` のファイルは標準モジュールで、イベントを受け取れません）","`@on(\"{}.{}\")`: an event handler goes in the file of the sheet or workbook that raises the event. Write it in `{file}` as `@on(\"{on}\")` (files in `src/` are standard modules and cannot receive events)", ev.target, ev.event));
            }
        }
        // (module, object, event procedure) → handlers in declaration order
        struct Proc {
            module: ModuleId,
            object: String,
            event: String,
            params: Vec<(String, String, bool)>,
            handlers: Vec<(FnId, bool)>,
        }
        let mut table: Vec<Proc> = Vec::new();
        // (module, object) of the shapes and form controls whose macro is generated: public.
        let mut macros: Vec<(ModuleId, String)> = Vec::new();
        let docs: Vec<ModuleId> = (0..prog.modules.len())
            .filter(|&m| prog.modules[m].document().is_some())
            .collect();
        for &m in &docs {
            let md = &prog.modules[m];
            let Some(doc) = md.document() else { continue };
            let is_wb = doc.kind == ObjectKind::Workbook;
            let own = if is_wb { "Workbook" } else { "Worksheet" };
            for &f in &md.fns {
                let d = &prog.fns[f];
                for ev in &d.attrs.on_events {
                    // A variable whose object is listened to: `emit_with_events` below.
                    if prog.event_source(f, &ev.target).is_some() {
                        continue;
                    }
                    let other = if is_wb { "Worksheet" } else { "Workbook" };
                    if ev.target.eq_ignore_ascii_case(other)
                        || (!is_wb && ev.target.eq_ignore_ascii_case("ThisWorkbook"))
                    {
                        let msg = if is_wb {
                            ras_i18n::trf!("`@on(\"{}.{}\")`: シートのイベントは、そのシートのファイル（`objects/<シートのコード名>.ras`）に書きます。すべてのシートのイベントをブックで受け取るには `@on(\"Workbook.Sheet{}\")` を使います","`@on(\"{}.{}\")`: a sheet's events go in the sheet's file (`objects/<sheet code name>.ras`). To receive the events of all sheets in the workbook, use `@on(\"Workbook.Sheet{}\")`", ev.target, ev.event, ev.event)
                        } else {
                            ras_i18n::trf!("`@on(\"{}.{}\")`: ブックのイベントは `objects/ThisWorkbook.ras` に書きます","`@on(\"{}.{}\")`: the workbook's events go in `objects/ThisWorkbook.ras`", ev.target, ev.event)
                        };
                        self.diag(Severity::Error, m, ev.span, "E0610", msg);
                        continue;
                    }
                    let own_event = ev.target.eq_ignore_ascii_case(own)
                        || (is_wb && ev.target.eq_ignore_ascii_case("ThisWorkbook"))
                        || (!is_wb && ev.target.to_lowercase() == md.vba_name.to_lowercase());
                    let (object, event, params): (String, String, Vec<(String, String, bool)>) =
                        if own_event {
                            match document_event_sig(is_wb, &ev.event) {
                                Some((name, sig)) => (
                                    own.to_string(),
                                    name.to_string(),
                                    sig.into_iter()
                                        .map(|p| (p.0.to_string(), p.1.to_string(), p.2))
                                        .collect(),
                                ),
                                None => {
                                    self.diag(
                                        Severity::Error,
                                        m,
                                        ev.span,
                                        "E0611",
                                        ras_i18n::trf!(
                                            "`@on(\"{}.{}\")`: イベント `{}` には対応していません",
                                            "`@on(\"{}.{}\")`: event `{}` is not supported",
                                            ev.target,
                                            ev.event,
                                            ev.event
                                        ),
                                    );
                                    continue;
                                }
                            }
                        } else if let Some(name) = self.sheet_shape(doc, &ev.target, &ev.event) {
                            // A shape or a form control: the macro its OnAction runs, public
                            // and named as Excel names a new one (`ボタン1_click`).
                            macros.push((m, name.clone()));
                            (name, "click".to_string(), Vec::new())
                        } else if let Some(name) = self.untyped_control(doc, &ev.target) {
                            // A control whose events are not known (not an MSForms control, or no
                            // workbook to read the controls from): the event procedure is declared
                            // as the handler is (spec §12.2.1).
                            let params = self
                                .fn_procs
                                .get(&f)
                                .and_then(|procs| procs.first())
                                .and_then(|(mi, proc)| {
                                    self.out[*mi].procs.iter().find(|p| &p.name == proc)
                                })
                                .map(|p| {
                                    p.params
                                        .iter()
                                        .map(|x| (x.name.clone(), x.ty.clone(), x.byref))
                                        .collect()
                                })
                                .unwrap_or_default();
                            (name, ev.event.clone(), params)
                        } else if let Some(control) = doc.decl.as_ref().and_then(|x| {
                            x.controls
                                .iter()
                                .find(|c| c.name.eq_ignore_ascii_case(&ev.target))
                        }) {
                            match sheet_control_event(&control.control_type, &ev.event) {
                                Some((name, params)) => (control.name.clone(), name, params),
                                None => {
                                    let known = sheet_control_events(&control.control_type);
                                    let hint = if known.is_empty() {
                                        ras_i18n::trf!(
                                            "{} のイベントは扱えません",
                                            "the events of {} are not supported",
                                            control.control_type
                                        )
                                    } else {
                                        ras_i18n::trf!(
                                            "使えるイベント: {}",
                                            "available events: {}",
                                            known.join(", ")
                                        )
                                    };
                                    self.diag(Severity::Error, m, ev.span, "E0611", ras_i18n::trf!("`@on(\"{}.{}\")`: {} にイベント `{}` はありません（{hint}）","`@on(\"{}.{}\")`: {} has no event `{}` ({hint})", ev.target, ev.event, control.name, ev.event));
                                    continue;
                                }
                            }
                        } else {
                            let what = if is_wb {
                                ras_i18n::tr!("ブック", "the workbook").to_string()
                            } else {
                                ras_i18n::trf!("シート `{}` ", "sheet `{}`", md.vba_name)
                            };
                            let whose = if is_wb {
                                ras_i18n::tr!("ブック", "the workbook's")
                            } else {
                                ras_i18n::tr!("シート", "the sheet's")
                            };
                            self.diag(Severity::Error, m, ev.span, "E0613", ras_i18n::trf!("`@on(\"{}.{}\")`: {what}にコントロール `{}` がありません（{}自身のイベントは `{own}.イベント`）", "`@on(\"{}.{}\")`: {what} has no control `{}` ({} own events are `{own}.<event>`)", ev.target, ev.event, ev.target, whose));
                            continue;
                        };
                    if d.params.len() > params.len() {
                        self.diag(Severity::Error, m, ev.span, "E0612", ras_i18n::trf!("イベント `{object}_{event}` の引数は {} 個ですが、ハンドラ `{}` は {} 個受け取ります","event `{object}_{event}` has {} arguments, but handler `{}` takes {}", params.len(), d.name, d.params.len()));
                        continue;
                    }
                    let errors =
                        handler_param_errors(prog, d, &format!("{object}_{event}"), &params);
                    if !errors.is_empty() {
                        for (span, message) in errors {
                            self.diag(Severity::Error, d.module, span, "E0301", message);
                        }
                        continue;
                    }
                    match table
                        .iter_mut()
                        .find(|t| t.module == m && t.object == object && t.event == event)
                    {
                        Some(t) => t.handlers.push((f, ev.reentrant)),
                        None => table.push(Proc {
                            module: m,
                            object,
                            event,
                            params,
                            handlers: vec![(f, ev.reentrant)],
                        }),
                    }
                }
            }
        }
        for &m in &docs {
            let vi = self.std_vmodule(m);
            let name = prog.modules[m].vba_name.clone();
            let handlers = prog.modules[m].fns.clone();
            self.emit_with_events(vi, &name, &handlers, true);
        }
        let needs_init = !self.init_calls.is_empty()
            || !table.is_empty()
            || docs.iter().any(|&m| {
                prog.modules[m]
                    .fns
                    .iter()
                    .any(|&f| !prog.fns[f].attrs.on_events.is_empty())
            });
        // Initialisation must run from every entry path (spec §12.3).
        let wb_module = docs.iter().copied().find(|&m| {
            prog.modules[m]
                .document()
                .is_some_and(|d| d.kind == ObjectKind::Workbook)
        });
        // `usize::MAX`: `ThisWorkbook` of a project without `objects/ThisWorkbook.ras`.
        let wb_key = wb_module.unwrap_or(usize::MAX);
        if needs_init {
            for ev in ["Open", "Activate", "WindowActivate"] {
                if !table
                    .iter()
                    .any(|t| t.module == wb_key && t.object == "Workbook" && t.event == ev)
                {
                    let params = document_event_sig(true, ev)
                        .map(|(_, sig)| {
                            sig.into_iter()
                                .map(|p| (p.0.to_string(), p.1.to_string(), p.2))
                                .collect()
                        })
                        .unwrap_or_default();
                    table.push(Proc {
                        module: wb_key,
                        object: "Workbook".into(),
                        event: ev.to_string(),
                        params,
                        handlers: Vec::new(),
                    });
                }
            }
        }
        let mut has_open_handlers = false;
        for t in table {
            let is_wb = t.module == wb_key;
            let (di, doc) = if t.module == usize::MAX {
                (
                    self.vmodule("ThisWorkbook", VModuleKind::Document),
                    "ThisWorkbook".to_string(),
                )
            } else {
                (
                    self.std_vmodule(t.module),
                    prog.modules[t.module].vba_name.clone(),
                )
            };
            // A control's (an ActiveX control's, a shape's): its event in RAS's spelling
            // (`CommandButton1_click`, VBA ignores the case); the sheet's and the workbook's own
            // as VBE declares them (`Worksheet_Change`).
            let proc_name = if t.object == "Workbook" || t.object == "Worksheet" {
                format!("{}_{}", t.object, t.event)
            } else {
                let mut ev = t.event.chars();
                let first = ev
                    .next()
                    .map(|c| c.to_lowercase().collect::<String>())
                    .unwrap_or_default();
                format!("{}_{first}{}", t.object, ev.as_str())
            };
            if t.module != usize::MAX {
                // A function of the file named like the event procedure would clash with it.
                for &f in &prog.modules[t.module].fns {
                    let d = &prog.fns[f];
                    if d.proc_ident().eq_ignore_ascii_case(&proc_name) {
                        self.diag(Severity::Error, t.module, d.name_span, "E0614", ras_i18n::trf!("関数 `{}` の名前はイベント プロシージャ `{proc_name}` と同じです。別の名前にしてください（`@on(\"{}.{}\")` で受け取ります）","function `{}` has the same name as event procedure `{proc_name}`. Rename it (receive the event with `@on(\"{}.{}\")`)", d.name, t.object, t.event));
                    }
                }
            }
            let open = is_wb && t.object == "Workbook" && t.event == "Open";
            let mut calls = Vec::new();
            let mut locals = Vec::new();
            for (i, (h, reentrant)) in t.handlers.iter().enumerate() {
                let d = &prog.fns[*h];
                let args: Vec<VExpr> = t
                    .params
                    .iter()
                    .take(d.params.len())
                    .map(|p| vname(p.0.clone()))
                    .collect();
                let call = VStmt::Call {
                    target: VExpr::Name(d.proc_ident()),
                    args,
                };
                if *reentrant || open {
                    calls.push(call);
                } else {
                    // Re-entrancy guard: ignore events raised by the handler itself (spec §12.2).
                    let flag = format!("ras_busy{}", i + 1);
                    locals.push(flag.clone());
                    calls.push(if_then(
                        vname(flag.clone()).not(),
                        vec![
                            assign(vname(flag.clone()), lit("True")),
                            call,
                            assign(vname(flag), lit("False")),
                        ],
                    ));
                }
            }
            let event_name = if t.object == "Workbook" || t.object == "Worksheet" {
                format!("{doc}.{}", t.event)
            } else {
                format!("{doc}.{proc_name}")
            };
            let error = call_stmt(
                "RAS_EventError",
                vec![
                    lit(format!("\"{event_name}\"")),
                    name_member("Err", "Number"),
                    name_member("Err", "Source"),
                    name_member("Err", "Description"),
                ],
            );
            let mut body = Vec::new();
            if open {
                // At once, or when the workbook is activated if it is leaving the protected
                // view (spec §12.3 path 1): `RAS_Glue` calls the handlers back.
                body.push(call_stmt("RAS_WorkbookOpen", vec![]));
                if !calls.is_empty() {
                    has_open_handlers = true;
                    let params = vec![VParam {
                        name: "ras_dummy".into(),
                        byref: false,
                        ty: "Long".into(),
                        is_array: false,
                        optional_default: Some("0&".into()),
                        param_array: false,
                    }];
                    self.out[di].procs.push(VProc {
                        kind: ProcKind::Sub,
                        public: true,
                        friend: false,
                        name: "RAS_WorkbookOpened".into(),
                        params,
                        ret: None,
                        locals: vec![],
                        body: calls,
                        leading_comments: vec![],
                        attributes: vec![],
                        source: None,
                    });
                }
            } else {
                for flag in &locals {
                    body.push(VStmt::Raw(format!("Static {flag} As Boolean")));
                }
                body.push(VStmt::Raw("On Error GoTo RAS_OnError".into()));
                body.push(call_stmt("RAS_EnsureInit", vec![]));
                if is_wb
                    && needs_init
                    && t.object == "Workbook"
                    && (t.event == "Activate" || t.event == "WindowActivate")
                {
                    // What `Workbook_Open` left for now (the workbook was in the protected view).
                    body.push(call_stmt("RAS_OpenDeferred", vec![]));
                }
                body.extend(calls);
                body.push(VStmt::Exit("Sub"));
                body.push(VStmt::Label("RAS_OnError".into()));
                for flag in &locals {
                    body.push(assign(vname(flag.clone()), lit("False")));
                }
                body.push(error);
            }
            let params = t
                .params
                .iter()
                .map(|p| VParam {
                    name: p.0.clone(),
                    byref: p.2,
                    ty: p.1.clone(),
                    is_array: false,
                    optional_default: None,
                    param_array: false,
                })
                .collect();
            let public = macros
                .iter()
                .any(|(mm, o)| *mm == t.module && *o == t.object);
            self.out[di].procs.push(VProc {
                kind: ProcKind::Sub,
                public,
                friend: false,
                name: proc_name,
                params,
                ret: None,
                locals: vec![],
                body,
                leading_comments: vec![],
                attributes: vec![],
                source: None,
            });
        }
        let deferred_open: Vec<VStmt> = if has_open_handlers {
            vec![VStmt::Call {
                target: vname("ThisWorkbook").member("RAS_WorkbookOpened"),
                args: vec![],
            }]
        } else {
            Vec::new()
        };
        if needs_init {
            let ri = self.vmodule("RAS_Glue", VModuleKind::Standard);
            self.out[ri].private_module = true;
            let mut body = vec![
                VStmt::Raw("On Error GoTo RAS_OnError".into()),
                call_stmt("RAS_EnsureInit", vec![]),
            ];
            body.extend(deferred_open);
            body.push(VStmt::Exit("Sub"));
            body.push(VStmt::Label("RAS_OnError".into()));
            body.push(call_stmt(
                "RAS_EventError",
                vec![
                    lit("\"Workbook.Open\""),
                    name_member("Err", "Number"),
                    name_member("Err", "Source"),
                    name_member("Err", "Description"),
                ],
            ));
            let simple = |name: &str, body: Vec<VStmt>| VProc {
                kind: ProcKind::Sub,
                public: true,
                friend: false,
                name: name.into(),
                params: vec![],
                ret: None,
                locals: vec![],
                body,
                leading_comments: vec![],
                attributes: vec![],
                source: None,
            };
            self.out[ri].procs.push(simple("RAS_DeferredInit", body));
            // `Workbook_Open` while the workbook leaves the protected view ("Enable Editing") comes
            // before Excel is ready for it: calls of the object model fail with error 1004. As
            // Microsoft says to ("Object Model calls may fail from WorkbookOpen event when exiting
            // Protected View"), what the event does then waits for `Workbook_Activate`. Not
            // `Application.OnTime`: Excel opens a workbook again to make a call it was asked for,
            // when the workbook is closed before it, and the call cannot be taken back while the
            // workbook closes (seen with Excel 2021).
            self.out[ri]
                .decls
                .push("Private ras_open_deferred As Boolean".into());
            let open = vec![
                VStmt::Raw("If RAS_InProtectedView() Then".into()),
                VStmt::Raw("    ras_open_deferred = True".into()),
                VStmt::Raw("Else".into()),
                VStmt::Raw("    RAS_DeferredInit".into()),
                VStmt::Raw("End If".into()),
            ];
            self.out[ri].procs.push(simple("RAS_WorkbookOpen", open));
            let later = vec![
                VStmt::Raw("If Not ras_open_deferred Then Exit Sub".into()),
                VStmt::Raw("ras_open_deferred = False".into()),
                VStmt::Raw("RAS_DeferredInit".into()),
            ];
            self.out[ri].procs.push(simple("RAS_OpenDeferred", later));
            // Late-bound: Excel 2007 has no protected view (and no `ProtectedViewWindows`).
            let in_view = vec![
                VStmt::Raw("Dim app As Object".into()),
                VStmt::Raw("Dim w As Object".into()),
                VStmt::Raw("On Error Resume Next".into()),
                VStmt::Raw("Set app = Application".into()),
                VStmt::Raw("Set w = app.ProtectedViewWindows.Item(ThisWorkbook.Name)".into()),
                VStmt::Raw("RAS_InProtectedView = Not w Is Nothing".into()),
            ];
            let mut f = simple("RAS_InProtectedView", in_view);
            f.kind = ProcKind::Function;
            f.public = false;
            f.ret = Some("Boolean".into());
            self.out[ri].procs.push(f);
            // spec §12.3 path 2
            self.out[ri].procs.push(simple(
                "Auto_Open",
                vec![call_stmt("RAS_EnsureInit", vec![])],
            ));
        }
    }

    /// The class whose events a `WithEvents` variable of type `t` receives: one host class that
    /// VBA can declare by name (a late-bound one is an `Object`, which has no events).
    fn event_class(&mut self, t: &Type) -> Option<ClassId> {
        match t {
            Type::Class(c, args)
                if args.is_empty()
                    && self.prog.classes[*c].kind == ClassKind::Host
                    && self.class_name(*c, &[]) != "Object" =>
            {
                Some(*c)
            }
            // A class of the project that declares events (`event Changed();`).
            Type::Class(c, args)
                if args.is_empty()
                    && self.prog.classes[*c].kind == ClassKind::Class
                    && self.prog.classes[*c]
                        .methods
                        .iter()
                        .any(|&m| self.prog.fns[m].attrs.event) =>
            {
                Some(*c)
            }
            _ => None,
        }
    }

    /// Finds the variables and fields named by `@on("<name>.<Event>")` (spec §12.2.2) and
    /// checks that VBA can declare them `WithEvents`.
    fn collect_with_events(&mut self) {
        let prog = self.prog;
        for f in &prog.fns {
            if prog.modules[f.module].kind != ModuleKind::User || prog.modules[f.module].is_test() {
                continue;
            }
            for ev in &f.attrs.on_events {
                let Some(source) = prog.event_source(f.id, &ev.target) else {
                    continue;
                };
                if self.with_events.contains(&source) {
                    continue;
                }
                let (name, ty, problem) = match source {
                    EventSource::Var(v) => {
                        let d = &prog.vars[v];
                        // A standard module: reported by `emit_events`.
                        if prog.modules[f.module].form.is_none() {
                            continue;
                        }
                        let problem = if d.is_const {
                            Some(ras_i18n::tr!("`const` にはできません（代入したオブジェクトのイベントを受け取るため、`let` で宣言します）", "it cannot be `const` (declare it with `let`: the events of the object assigned to it are received)"))
                        } else if d.exported {
                            Some(ras_i18n::tr!(
                                "`export` できません",
                                "it cannot be `export`ed"
                            ))
                        } else {
                            None
                        };
                        (d.name.clone(), d.ty.clone(), problem)
                    }
                    EventSource::Field(c, i) => {
                        let fld = &prog.classes[c].fields[i];
                        let problem = if !prog.classes[c].type_params.is_empty() {
                            Some(ras_i18n::tr!(
                                "ジェネリック クラスのフィールドにはできません",
                                "it cannot be a field of a generic class"
                            ))
                        } else {
                            None
                        };
                        (fld.name.clone(), fld.ty.clone(), problem)
                    }
                };
                let problem = match problem {
                    Some(p) => Some(p.to_string()),
                    None if self.event_class(&ty).is_none() => Some(ras_i18n::trf!("型 `{}` のイベントは受け取れません（`Excel.Application`・`Excel.Workbook`・`Excel.Worksheet`・`MSForms.CommandButton` のように、イベントを持つクラスの型を 1 つだけ書きます。`object`・`any`・ユニオン型・配列・`event` を宣言していないクラスは使えません）","the events of type `{}` cannot be received (write exactly one class type that has events, such as `Excel.Application`, `Excel.Workbook`, `Excel.Worksheet` or `MSForms.CommandButton`; `object`, `any`, union types, arrays and classes that declare no `event` cannot be used)", prog.show(&ty))),
                    None => None,
                };
                match problem {
                    Some(p) => self.diag(
                        Severity::Error,
                        f.module,
                        ev.span,
                        "E0615",
                        ras_i18n::trf!(
                            "`@on(\"{}.{}\")`: `{name}` のイベントは受け取れません: {p}",
                            "`@on(\"{}.{}\")`: the events of `{name}` cannot be received: {p}",
                            ev.target,
                            ev.event
                        ),
                    ),
                    None => {
                        self.with_events.insert(source);
                    }
                }
            }
        }
    }

    /// Event procedures for the objects that variables (fields) hold (spec §12.2.2): the
    /// `@on("<variable>.<Event>")` handlers among `fns` are called from
    /// `Private Sub <variable>_<Event>(…)`, generated in the module `vi` (named `owner`) that
    /// declares the variable `WithEvents`.
    fn emit_with_events(&mut self, vi: usize, owner: &str, fns: &[FnId], ensure_init: bool) {
        let prog = self.prog;
        struct Proc {
            object: String,
            event: String,
            params: Vec<(String, String, bool)>,
            handlers: Vec<(FnId, bool)>,
        }
        let mut table: Vec<Proc> = Vec::new();
        for &f in fns {
            let d = &prog.fns[f];
            for ev in &d.attrs.on_events {
                let Some(source) = prog.event_source(f, &ev.target) else {
                    continue;
                };
                if !self.with_events.contains(&source) {
                    continue;
                }
                let (object, ty) = match source {
                    EventSource::Var(v) => (
                        names::module_ident(&prog.vars[v].name),
                        prog.vars[v].ty.clone(),
                    ),
                    EventSource::Field(c, i) => (
                        names::member_ident(&prog.classes[c].fields[i].name),
                        prog.classes[c].fields[i].ty.clone(),
                    ),
                };
                let Some(class) = self.event_class(&ty) else {
                    continue;
                };
                let own: Option<Vec<_>> =
                    (prog.classes[class].kind == ClassKind::Class).then(|| {
                        let env = HashMap::new();
                        prog.classes[class]
                            .methods
                            .iter()
                            .filter(|&&m| prog.fns[m].attrs.event)
                            .map(|&m| {
                                let stub = self.signature_stub(m, &env, String::new(), true);
                                (
                                    names::member_ident(&prog.fns[m].name),
                                    stub.params
                                        .into_iter()
                                        .map(|x| (x.name, x.ty, x.byref))
                                        .collect::<Vec<_>>(),
                                )
                            })
                            .collect()
                    });
                let (event, params) = match own.or_else(|| host_events(prog, class)) {
                    Some(events) => match events
                        .into_iter()
                        .find(|e| e.0.eq_ignore_ascii_case(&ev.event))
                    {
                        Some(e) => e,
                        None => {
                            self.diag(Severity::Error, d.module, ev.span, "E0611", ras_i18n::trf!("`@on(\"{}.{}\")`: `{}` にイベント `{}` はありません（または対応していません）","`@on(\"{}.{}\")`: `{}` has no event `{}` (or it is not supported)", ev.target, ev.event, prog.class_display(class), ev.event));
                            continue;
                        }
                    },
                    // A class whose events are not known: declared as the handler is.
                    None => {
                        let mut params = Vec::new();
                        for p in &d.params {
                            let (ty, is_array) = self.vtype(&p.ty);
                            params.push((
                                names::member_ident(&p.name),
                                ty,
                                p.mode == PassMode::ByRef || is_array,
                            ));
                        }
                        (ev.event.clone(), params)
                    }
                };
                if d.params.len() > params.len() {
                    self.diag(Severity::Error, d.module, ev.span, "E0612", ras_i18n::trf!("イベント `{object}_{event}` の引数は {} 個ですが、ハンドラ `{}` は {} 個受け取ります","event `{object}_{event}` has {} arguments, but handler `{}` takes {}", params.len(), d.name, d.params.len()));
                    continue;
                }
                let errors = handler_param_errors(prog, d, &format!("{object}_{event}"), &params);
                if !errors.is_empty() {
                    for (span, message) in errors {
                        self.diag(Severity::Error, d.module, span, "E0301", message);
                    }
                    continue;
                }
                match table
                    .iter_mut()
                    .find(|t| t.object.eq_ignore_ascii_case(&object) && t.event == event)
                {
                    Some(t) => t.handlers.push((f, ev.reentrant)),
                    None => table.push(Proc {
                        object,
                        event,
                        params,
                        handlers: vec![(f, ev.reentrant)],
                    }),
                }
            }
        }
        for t in table {
            let proc_name = format!("{}_{}", t.object, t.event);
            for &f in fns {
                let d = &prog.fns[f];
                if d.proc_ident().eq_ignore_ascii_case(&proc_name) {
                    self.diag(Severity::Error, d.module, d.name_span, "E0614", ras_i18n::trf!("関数 `{}` の名前はイベント プロシージャ `{proc_name}` と同じです。別の名前にしてください（`@on(\"{}.{}\")` で受け取ります）","function `{}` has the same name as event procedure `{proc_name}`. Rename it (receive the event with `@on(\"{}.{}\")`)", d.name, t.object, t.event));
                }
            }
            let mut calls = Vec::new();
            let mut locals = Vec::new();
            for (i, (h, reentrant)) in t.handlers.iter().enumerate() {
                let d = &prog.fns[*h];
                let args: Vec<VExpr> = t
                    .params
                    .iter()
                    .take(d.params.len())
                    .map(|p| vname(p.0.clone()))
                    .collect();
                let call = VStmt::Call {
                    target: VExpr::Name(d.proc_ident()),
                    args,
                };
                if *reentrant {
                    calls.push(call);
                } else {
                    let flag = format!("ras_busy{}", i + 1);
                    locals.push(flag.clone());
                    calls.push(if_then(
                        vname(flag.clone()).not(),
                        vec![
                            assign(vname(flag.clone()), lit("True")),
                            call,
                            assign(vname(flag), lit("False")),
                        ],
                    ));
                }
            }
            let mut body = Vec::new();
            for flag in &locals {
                body.push(VStmt::Raw(format!("Static {flag} As Boolean")));
            }
            body.push(VStmt::Raw("On Error GoTo RAS_OnError".into()));
            if ensure_init {
                body.push(call_stmt("RAS_EnsureInit", vec![]));
            }
            body.extend(calls);
            body.push(VStmt::Exit("Sub"));
            body.push(VStmt::Label("RAS_OnError".into()));
            for flag in &locals {
                body.push(assign(vname(flag.clone()), lit("False")));
            }
            body.push(call_stmt(
                "RAS_EventError",
                vec![
                    lit(format!("\"{owner}.{proc_name}\"")),
                    name_member("Err", "Number"),
                    name_member("Err", "Source"),
                    name_member("Err", "Description"),
                ],
            ));
            let params = t
                .params
                .iter()
                .map(|p| VParam {
                    name: p.0.clone(),
                    byref: p.2,
                    ty: p.1.clone(),
                    is_array: false,
                    optional_default: None,
                    param_array: false,
                })
                .collect();
            self.out[vi].procs.push(VProc {
                kind: ProcKind::Sub,
                public: false,
                friend: false,
                name: proc_name,
                params,
                ret: None,
                locals: vec![],
                body,
                leading_comments: vec![],
                attributes: vec![],
                source: None,
            });
        }
    }

    /// The shape or form control `target` of a sheet whose macro (`OnAction`) an
    /// `@on("<name>.Click")` handler is called from (spec §12.2.1): a name that is not an ActiveX
    /// control of the sheet (one that is no VBA name, `ボタン 1`, whether the controls are known
    /// or not). The object of its macro, `ボタン1` (the macro is `ボタン1_click`).
    fn sheet_shape(&self, doc: &FormModule, target: &str, event: &str) -> Option<String> {
        if doc.kind != ObjectKind::Sheet || !event.eq_ignore_ascii_case("Click") {
            return None;
        }
        let control = doc.decl.as_ref().is_some_and(|x| {
            x.controls
                .iter()
                .any(|c| c.name.eq_ignore_ascii_case(target))
        });
        let vba_name = !target.is_empty()
            && target.chars().next().is_some_and(|c| c.is_alphabetic())
            && target.chars().all(|c| c.is_alphanumeric() || c == '_');
        if control || (vba_name && !self.cfg.sheet_controls_known) {
            return None;
        }
        Some(shape_macro_object(target))
    }

    /// The name of the control `target` of a sheet when its events are not known: a control
    /// that is not an MSForms one, or any name when the controls of the workbook were not read.
    fn untyped_control(&self, doc: &FormModule, target: &str) -> Option<String> {
        if doc.kind != ObjectKind::Sheet {
            return None;
        }
        match doc.decl.as_ref().and_then(|x| {
            x.controls
                .iter()
                .find(|c| c.name.eq_ignore_ascii_case(target))
        }) {
            Some(c) if crate::userform::events_of(&c.control_type).is_empty() => {
                Some(c.name.clone())
            }
            Some(_) => None,
            None if !self.cfg.sheet_controls_known => Some(target.to_string()),
            None => None,
        }
    }

    /// The `constructor` of a form's code-behind (spec §14.11.9).
    pub(crate) fn is_form_ctor(&self, f: FnId) -> bool {
        let m = self.prog.fns[f].module;
        self.prog.modules[m]
            .form
            .as_ref()
            .is_some_and(|x| x.ctor == Some(f))
    }

    /// `RAS_Glue.New_<Form>(args)`: a new instance of the form, its `constructor` run with the
    /// arguments (spec §14.11.9). A form's own module cannot hold it (calling it would load
    /// the default instance).
    pub(crate) fn form_factory(&mut self, m: ModuleId, ctor: Option<FnId>) -> VExpr {
        let form = self.prog.modules[m].vba_name.clone();
        let fname = format!("New_{form}");
        if self.form_factories.insert(m) {
            let gi = self.vmodule("RAS_Glue", VModuleKind::Standard);
            self.out[gi].private_module = true;
            let mut body = Vec::new();
            let mut params = Vec::new();
            let mut locals = Vec::new();
            let mut construct = None;
            if let Some(ctor) = ctor {
                params = self
                    .signature_stub(ctor, &HashMap::new(), fname.clone(), true)
                    .params;
                let has_rest = self.prog.fns[ctor].params.last().is_some_and(|x| x.rest);
                let args;
                (locals, body, args) = factory_rest(&mut params, has_rest);
                construct = Some(VStmt::Call {
                    target: vname(fname.clone()).member(self.fn_name(ctor, &[])),
                    args,
                });
            }
            body.push(set(vname(fname.clone()), lit(format!("New {form}"))));
            body.extend(construct);
            self.out[gi].procs.push(VProc {
                kind: ProcKind::Function,
                public: true,
                friend: false,
                name: fname.clone(),
                params,
                ret: Some(form.clone()),
                locals,
                body,
                leading_comments: vec![],
                attributes: vec![],
                source: None,
            });
        }
        vname("RAS_Glue").member(fname)
    }

    /// What `showModal()` and `this.close(value)` call (spec §14.11.9):
    ///
    /// ```vb
    /// Private RAS_Result As String
    /// Private RAS_Modal As Boolean
    ///
    /// Friend Function RAS_ShowModal() As String
    ///     RAS_Modal = True
    ///     Me.Show vbModal
    ///     RAS_Modal = False
    ///     RAS_ShowModal = RAS_Result
    ///     Unload Me
    /// End Function
    ///
    /// Friend Sub RAS_Close(ByVal ras_value As String)
    ///     RAS_Result = ras_value
    ///     If RAS_Modal Then
    ///         Me.Hide
    ///     Else
    ///         Unload Me
    ///     End If
    /// End Sub
    /// ```
    ///
    /// The close button of the title bar hides the form too (see `emit_form_events`), so that
    /// `RAS_ShowModal` finds the form still loaded when `Show` returns.
    fn emit_form_modal(&mut self, m: ModuleId, fi: usize) {
        let result = self.prog.modules[m]
            .form
            .as_ref()
            .and_then(|f| f.result.clone())
            .filter(|t| !t.is_error())
            .unwrap_or(Type::Void);
        let has_value = result != Type::Void;
        let (vt, is_array) = self.vtype(&result);
        let vt = if is_array { "Variant".to_string() } else { vt };
        let is_obj = result.is_object();
        let mut decls = vec!["Private RAS_Modal As Boolean".to_string()];
        if has_value {
            decls.insert(0, format!("Private RAS_Result As {vt}"));
        }
        for d in decls {
            self.out[fi].decls.push(d);
        }
        let assign_value = |target: &str, value: &str| VStmt::Assign {
            target: vname(target.to_string()),
            value: vname(value.to_string()),
            set: is_obj,
        };
        let mut body = vec![
            assign(vname("RAS_Modal"), lit("True")),
            VStmt::Raw("Me.Show vbModal".into()),
            assign(vname("RAS_Modal"), lit("False")),
        ];
        if has_value {
            body.push(assign_value("RAS_ShowModal", "RAS_Result"));
        }
        body.push(VStmt::Raw("Unload Me".into()));
        self.out[fi].procs.push(VProc {
            kind: if has_value {
                ProcKind::Function
            } else {
                ProcKind::Sub
            },
            public: true,
            friend: true,
            name: "RAS_ShowModal".into(),
            params: vec![],
            ret: has_value.then(|| vt.clone()),
            locals: vec![],
            body,
            leading_comments: vec![],
            attributes: vec![],
            source: None,
        });
        let mut body = Vec::new();
        let mut params = Vec::new();
        if has_value {
            params.push(VParam {
                name: "ras_value".into(),
                byref: false,
                ty: vt.clone(),
                is_array: false,
                optional_default: None,
                param_array: false,
            });
            body.push(assign_value("RAS_Result", "ras_value"));
        }
        body.push(VStmt::Raw(
            "If RAS_Modal Then Me.Hide Else Unload Me".into(),
        ));
        self.out[fi].procs.push(VProc {
            kind: ProcKind::Sub,
            public: true,
            friend: true,
            name: "RAS_Close".into(),
            params,
            ret: None,
            locals: vec![],
            body,
            leading_comments: vec![],
            attributes: vec![],
            source: None,
        });
    }

    /// Event procedures of a form (spec §14.11.2): `@on("btnOK.Click")` handlers are called from
    /// `Private Sub btnOK_Click()`, generated in the form's code module with the same re-entrancy
    /// guard and error dialog as document-module events (spec §12.2). `UserForm_Initialize`
    /// also runs the initialisers of the form's variables.
    fn emit_form_events(&mut self, m: ModuleId) {
        let prog = self.prog;
        let md = &prog.modules[m];
        let Some(form) = &md.form else { return };
        let Some(decl) = &form.decl else { return };
        let fi = self.std_vmodule(m);
        // (object, event) → handlers in declaration order.
        let mut table: Vec<(
            (String, &'static crate::userform::EventDef),
            Vec<(FnId, bool)>,
        )> = Vec::new();
        for &f in &md.fns {
            let d = &prog.fns[f];
            for ev in &d.attrs.on_events {
                // A variable whose object is listened to (spec §12.2.2): `emit_with_events`.
                if prog.event_source(f, &ev.target).is_some() {
                    continue;
                }
                let host_type = if ev.target.eq_ignore_ascii_case("UserForm")
                    || ev.target.eq_ignore_ascii_case(&decl.name)
                {
                    Some(("UserForm".to_string(), "UserForm".to_string()))
                } else {
                    decl.controls
                        .iter()
                        .find(|c| c.name.eq_ignore_ascii_case(&ev.target))
                        .map(|c| {
                            // A composed control raises the events of one of its parts.
                            match crate::collect::composite(&c.control_type).and_then(|k| k.events)
                            {
                                Some((suffix, host)) => {
                                    (host.to_string(), format!("{}{suffix}", c.name))
                                }
                                None => (c.control_type.clone(), c.name.clone()),
                            }
                        })
                };
                let Some((host_type, object)) = host_type else {
                    self.diag(Severity::Error, m, ev.span, "E0613", ras_i18n::trf!("`@on(\"{}.{}\")`: フォーム `{}` にコントロール `{}` がありません（フォーム自身のイベントは `UserForm.イベント`）","`@on(\"{}.{}\")`: form `{}` has no control `{}` (the form's own events are `UserForm.<event>`)", ev.target, ev.event, decl.name, ev.target));
                    continue;
                };
                let Some(def) = crate::userform::find_event(&host_type, &ev.event) else {
                    let known: Vec<&str> = crate::userform::events_of(&host_type)
                        .iter()
                        .map(|e| e.name.as_str())
                        .collect();
                    let hint = if known.is_empty() {
                        if host_type.eq_ignore_ascii_case("Page") {
                            ras_i18n::tr!(
                                "ページのイベントは親の MultiPage で受け取ります",
                                "a page's events are received by its parent MultiPage"
                            )
                            .to_string()
                        } else {
                            ras_i18n::trf!(
                                "{host_type} のイベントは扱えません",
                                "the events of {host_type} are not supported"
                            )
                        }
                    } else {
                        ras_i18n::trf!(
                            "使えるイベント: {}",
                            "available events: {}",
                            known.join(", ")
                        )
                    };
                    self.diag(
                        Severity::Error,
                        m,
                        ev.span,
                        "E0611",
                        ras_i18n::trf!(
                            "`@on(\"{}.{}\")`: {} にイベント `{}` はありません（{hint}）",
                            "`@on(\"{}.{}\")`: {} has no event `{}` ({hint})",
                            ev.target,
                            ev.event,
                            object,
                            ev.event
                        ),
                    );
                    continue;
                };
                if d.params.len() > def.params.len() {
                    self.diag(Severity::Error, m, ev.span, "E0612", ras_i18n::trf!("イベント `{object}_{}` の引数は {} 個（{}）ですが、ハンドラ `{}` は {} 個受け取ります","event `{object}_{}` has {} arguments ({}), but handler `{}` takes {}", def.name, def.params.len(), def.ras_params(), d.name, d.params.len()));
                    continue;
                }
                let params: Vec<(String, String, bool)> = def
                    .params
                    .iter()
                    .map(|p| (p.name.clone(), p.vba_type.clone(), p.byref))
                    .collect();
                let errors =
                    handler_param_errors(prog, d, &format!("{object}_{}", def.name), &params);
                if !errors.is_empty() {
                    for (span, message) in errors {
                        self.diag(Severity::Error, m, span, "E0301", message);
                    }
                    continue;
                }
                let key = (object, def);
                match table
                    .iter_mut()
                    .find(|t| t.0 .0 == key.0 && t.0 .1.name == key.1.name)
                {
                    Some(t) => t.1.push((f, ev.reentrant)),
                    None => table.push((key, vec![(f, ev.reentrant)])),
                }
            }
        }
        // The form's validators (spec §14.11.12): (object, event, method of `FormValidator`).
        let validators: Vec<String> = prog
            .form_validators(m)
            .into_iter()
            .filter(|&v| !self.is_demoted(v))
            .map(|v| names::module_ident(&prog.vars[v].name))
            .collect();
        let mut hooks: Vec<(String, &'static str, &'static str)> = Vec::new();
        if !validators.is_empty() {
            for c in &decl.controls {
                let events: &[(&'static str, &'static str)] =
                    if VALIDATED_CONTROLS.contains(&c.control_type.as_str()) {
                        &[("Exit", "commit"), ("Change", "edit")]
                    } else if VALIDATED_CONTAINERS.contains(&c.control_type.as_str()) {
                        &[("Exit", "commitActive")]
                    } else {
                        &[]
                    };
                for &(event, method) in events {
                    let Some(def) = crate::userform::find_event(&c.control_type, event) else {
                        continue;
                    };
                    if !table
                        .iter()
                        .any(|t| t.0 .0 == c.name && t.0 .1.name == def.name)
                    {
                        table.push(((c.name.clone(), def), Vec::new()));
                    }
                    hooks.push((c.name.clone(), def.name.as_str(), method));
                }
            }
        }
        let handlers = md.fns.clone();
        self.emit_with_events(fi, &decl.name, &handlers, false);
        // The composed controls (progress bars ..., spec §14.11.13): an object of the bundled
        // class per control, a public member of the form under the control's name, attached to
        // its parts when the form loads; the events of parts it handles are passed to it.
        let mut attach = Vec::new();
        let mut part_hooks: Vec<(String, &'static str, String)> = Vec::new();
        let mut decl_lines = Vec::new();
        for c in &decl.controls {
            let Some(kind) = crate::collect::composite(&c.control_type) else {
                continue;
            };
            let Some(class) = crate::collect::composite_class(prog, &c.control_type) else {
                continue;
            };
            let class_name = self.class_name(class, &[]);
            let method = |name: &str| {
                prog.find_methods(class, name)
                    .first()
                    .map(|&f| prog.fns[f].proc_ident())
                    .unwrap_or_else(|| name.to_string())
            };
            let name = &c.name;
            decl_lines.push(format!("Public {name} As {class_name}"));
            attach.push(VStmt::Raw(format!("Set {name} = New {class_name}")));
            attach.push(VStmt::Raw(format!(
                "{name}.{} Me, \"{name}\"",
                method("RAS_Attach")
            )));
            for &(suffix, host, event, handler) in kind.hooks {
                let Some(def) = crate::userform::find_event(host, event) else {
                    continue;
                };
                let object = format!("{name}{suffix}");
                if !table
                    .iter()
                    .any(|t| t.0 .0.eq_ignore_ascii_case(&object) && t.0 .1.name == def.name)
                {
                    table.push(((object.clone(), def), Vec::new()));
                }
                part_hooks.push((
                    object,
                    def.name.as_str(),
                    format!("If Not {name} Is Nothing Then {name}.{}", method(handler)),
                ));
            }
        }
        if !decl_lines.is_empty() {
            self.out[fi].decls.push(decl_lines.join("\n"));
        }
        let init_fn = md.init_fn;
        if (init_fn.is_some() || !attach.is_empty())
            && !table
                .iter()
                .any(|t| t.0 .0 == "UserForm" && t.0 .1.name == "Initialize")
        {
            if let Some(def) = crate::userform::find_event("UserForm", "Initialize") {
                table.insert(0, (("UserForm".to_string(), def), Vec::new()));
            }
        }
        // The handlers the form's code attached with `on` go with the form (spec §12.2.3).
        let listens = self.form_listens.contains(&m);
        if listens
            && !table
                .iter()
                .any(|t| t.0 .0 == "UserForm" && t.0 .1.name == "Terminate")
        {
            if let Some(def) = crate::userform::find_event("UserForm", "Terminate") {
                table.push((("UserForm".to_string(), def), Vec::new()));
            }
        }
        // A form shown by `showModal()` is hidden, not unloaded, by the close button of its
        // title bar: `RAS_ShowModal` unloads it (spec §14.11.9).
        let modal = form.modal;
        if modal {
            self.emit_form_modal(m, fi);
            if !table
                .iter()
                .any(|t| t.0 .0 == "UserForm" && t.0 .1.name == "QueryClose")
            {
                if let Some(def) = crate::userform::find_event("UserForm", "QueryClose") {
                    table.push((("UserForm".to_string(), def), Vec::new()));
                }
            }
        }
        for ((object, def), handlers) in table {
            let proc_name = format!("{object}_{}", def.name);
            // A function of the code-behind named like the event procedure would clash with it.
            for &f in &md.fns {
                let d = &prog.fns[f];
                if d.proc_ident().eq_ignore_ascii_case(&proc_name) {
                    self.diag(Severity::Error, m, d.name_span, "E0614", ras_i18n::trf!("関数 `{}` の名前はイベント プロシージャ `{proc_name}` と同じです。別の名前にしてください（`@on(\"{object}.{}\")` で受け取ります）","function `{}` has the same name as event procedure `{proc_name}`. Rename it (receive the event with `@on(\"{object}.{}\")`)", d.name, def.name));
                }
            }
            let mut body = Vec::new();
            let mut calls = Vec::new();
            let mut locals = Vec::new();
            if object == "UserForm" && def.name == "Initialize" {
                calls.append(&mut attach);
                if let Some(f) = init_fn {
                    calls.push(call_stmt(prog.fns[f].proc_ident(), vec![]));
                }
            }
            for (i, (h, reentrant)) in handlers.iter().enumerate() {
                let d = &prog.fns[*h];
                let args: Vec<VExpr> = def
                    .params
                    .iter()
                    .take(d.params.len())
                    .map(|p| vname(p.name.clone()))
                    .collect();
                let call = VStmt::Call {
                    target: VExpr::Name(d.proc_ident()),
                    args,
                };
                if *reentrant {
                    calls.push(call);
                } else {
                    // Re-entrancy guard: ignore events raised by the handler itself (spec §12.2).
                    let flag = format!("ras_busy{}", i + 1);
                    locals.push(flag.clone());
                    calls.push(if_then(
                        vname(flag.clone()).not(),
                        vec![
                            assign(vname(flag.clone()), lit("True")),
                            call,
                            assign(vname(flag), lit("False")),
                        ],
                    ));
                }
            }
            for flag in &locals {
                body.push(VStmt::Raw(format!("Static {flag} As Boolean")));
            }
            let unlisten = listens && object == "UserForm" && def.name == "Terminate";
            body.push(VStmt::Raw("On Error GoTo RAS_OnError".into()));
            for (_, _, stmt) in part_hooks
                .iter()
                .filter(|h| h.0.eq_ignore_ascii_case(&object) && h.1 == def.name)
            {
                body.push(VStmt::Raw(stmt.clone()));
            }
            body.extend(calls);
            for (_, _, method) in hooks.iter().filter(|h| h.0 == object && h.1 == def.name) {
                for v in &validators {
                    body.push(VStmt::Raw(format!(
                        "If Not {v} Is Nothing Then {v}.{} Me.{object}",
                        names::member_ident(method)
                    )));
                }
            }
            if unlisten {
                body.push(call_stmt("RAS_UnlistenOwner", vec![lit("Me")]));
            }
            if modal && object == "UserForm" && def.name == "QueryClose" {
                body.push(VStmt::Raw(
                    "If RAS_Modal And Cancel = 0 And CloseMode = vbFormControlMenu Then Cancel = 1: Me.Hide".into(),
                ));
            }
            body.push(VStmt::Exit("Sub"));
            body.push(VStmt::Label("RAS_OnError".into()));
            for flag in &locals {
                body.push(assign(vname(flag.clone()), lit("False")));
            }
            if unlisten {
                body.push(call_stmt("RAS_UnlistenOwner", vec![lit("Me")]));
            }
            body.push(call_stmt(
                "RAS_EventError",
                vec![
                    lit(format!("\"{}.{proc_name}\"", decl.name)),
                    name_member("Err", "Number"),
                    name_member("Err", "Source"),
                    name_member("Err", "Description"),
                ],
            ));
            let params = def
                .params
                .iter()
                .map(|p| VParam {
                    name: p.name.clone(),
                    byref: p.byref,
                    ty: p.vba_type.clone(),
                    is_array: false,
                    optional_default: None,
                    param_array: false,
                })
                .collect();
            self.out[fi].procs.push(VProc {
                kind: ProcKind::Sub,
                public: false,
                friend: false,
                name: proc_name,
                params,
                ret: None,
                locals: vec![],
                body,
                leading_comments: vec![],
                attributes: vec![],
                source: None,
            });
        }
    }

    fn emit_init_glue(&mut self) {
        // `RAS_InitAll` is called once by the runtime's `RAS_EnsureInit`.
        let ri = self.vmodule("RAS_Glue", VModuleKind::Standard);
        self.out[ri].private_module = true;
        let mut body: Vec<VStmt> = Vec::new();
        for c in std::mem::take(&mut self.init_calls) {
            let (m, p) = c.split_once('.').unwrap();
            body.push(VStmt::Call {
                target: vname(m).member(p),
                args: vec![],
            });
        }
        if body.is_empty() && self.out[ri].procs.is_empty() {
            // Nothing to initialise: the runtime gets an empty stub only if something refers to it.
            self.index.remove("RAS_Glue");
            self.out.remove(ri);
            for v in self.index.values_mut() {
                if *v > ri {
                    *v -= 1;
                }
            }
            return;
        }
        self.out[ri].procs.insert(
            0,
            VProc {
                kind: ProcKind::Sub,
                public: true,
                friend: false,
                name: "RAS_InitAll".into(),
                params: vec![VParam {
                    name: "ras_dummy".into(),
                    byref: false,
                    ty: "Long".into(),
                    is_array: false,
                    optional_default: Some("0&".into()),
                    param_array: false,
                }],
                ret: None,
                locals: vec![],
                body,
                leading_comments: vec![],
                attributes: vec![],
                source: None,
            },
        );
    }
}

/// Copies the `ParamArray` `from` into the Variant `to`, the `any[]` the function works with
/// (spec §3.5): VBA does not let a `ParamArray` be passed on by reference, which the array
/// operations do. With no extra argument it is the empty array VBA gives (`0 To -1`), so that
/// `UBound` and `For Each` work on it as on the `ParamArray`.
///
/// ```vb
/// ras_rest = rest
/// ```
pub(crate) fn param_array_copy(from: &str, to: &str) -> VStmt {
    assign(vname(to), vname(from))
}

/// The parameters of a factory that passes its arguments on to a constructor: a `...rest`
/// array becomes the `ParamArray`, copied into the local `ras_<name>` that is passed on
/// (spec §3.6). Returns the locals and the statements of the copy and the arguments to pass.
pub(crate) fn factory_rest(
    params: &mut [VParam],
    has_rest: bool,
) -> (Vec<(String, String, bool)>, Vec<VStmt>, Vec<VExpr>) {
    let mut args: Vec<VExpr> = params.iter().map(|x| vname(x.name.clone())).collect();
    let Some(p) = params.last_mut().filter(|_| has_rest) else {
        return (Vec::new(), Vec::new(), args);
    };
    p.param_array = true;
    let local = format!("ras_{}", p.name);
    let copy = param_array_copy(&p.name, &local);
    *args.last_mut().unwrap() = vname(local.clone());
    (
        vec![(local, "Variant".to_string(), false)],
        vec![copy],
        args,
    )
}

pub(crate) fn name_member(obj: &str, member: &str) -> VExpr {
    VExpr::Name(obj.to_string()).member(member)
}

/// VBA type used in a `Declare` statement.
fn decl_scalar(t: &Type, ptr: &str) -> String {
    match t {
        Type::Byte => "Byte".into(),
        Type::Short => "Integer".into(),
        Type::Int | Type::Enum(_) => "Long".into(),
        Type::Long => "LongLong".into(),
        Type::Float => "Single".into(),
        Type::Double => "Double".into(),
        Type::Currency => "Currency".into(),
        Type::Ptr | Type::WStr => ptr.into(),
        Type::Date => "Date".into(),
        Type::Str | Type::AStr => "String".into(),
        Type::Bool => "Boolean".into(),
        Type::Object | Type::Class(..) => "Object".into(),
        _ => "Any".into(),
    }
}

/// Wraps a declaration that mentions `LongPtr` in `#If VBA7` when VBA6 output is enabled (spec §11.3).
pub(crate) fn ptr_conditional(decl: &str, vba6: bool) -> String {
    if vba6 && decl.contains("LongPtr") {
        format!(
            "#If VBA7 Then\n{decl}\n#Else\n{}\n#End If",
            decl.replace("LongPtr", "Long")
        )
    } else if decl.contains("LongLong") {
        format!("#If Win64 Then\n{decl}\n#End If")
    } else {
        decl.to_string()
    }
}

#[allow(dead_code)]
fn _keep(_: &ast::Block, _: ExprId) {}

/// The object part of the macro generated for a shape or form control named `name` (spec
/// §12.2.1), as Excel names a new macro: its letters, digits and `_` (`ボタン 1` → `ボタン1`),
/// `Shape` before one that does not start with a letter.
pub fn shape_macro_object(name: &str) -> String {
    let kept: String = name
        .chars()
        .filter(|c| c.is_alphanumeric() || *c == '_')
        .collect();
    if kept.chars().next().is_some_and(|c| c.is_alphabetic()) {
        kept
    } else {
        format!("Shape{kept}")
    }
}
