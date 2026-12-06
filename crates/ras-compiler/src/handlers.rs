//! The `@on` handlers (spec §12.2, §12.2.1, §12.2.2, §14.11): which event procedure each one
//! is called from, checked once after the type check.
//!
//! [`check`] resolves every `@on("<target>.<Event>")` — the workbook's or a sheet's own event,
//! a control or a shape of a sheet, a form or one of its controls, or the object a variable
//! or a field holds (`WithEvents`) — reports what cannot be (E0610–E0615, and the parameters
//! that cannot take the event's arguments, E0301), and records the result in
//! [`Program::events`]. The VBA and the JavaScript back ends read that table; they do not
//! resolve the handlers again.
//!
//! The tables of the events themselves (the workbook's, a sheet's, a sheet control's, those of
//! the host classes) are here too, for the checker, the completion and `vba2ras`.

use std::collections::HashSet;

use ras_syntax::ast::{PassMode, Span};

use crate::diag::{Diagnostic, Severity};
use crate::model::*;
use crate::names;
use crate::userform::EventDef;

/// What raises the events of an event procedure.
#[derive(Clone, Debug)]
pub(crate) enum Raiser {
    /// The workbook's or the sheet's own event (`Worksheet_Change`).
    Document,
    /// An ActiveX control on a sheet whose events are known.
    SheetControl,
    /// A control on a sheet whose events are not known (not an MSForms control, or no workbook
    /// to read the controls from): the procedure is declared as its first handler is.
    UntypedControl,
    /// A shape or a control of the Forms toolbar on a sheet: the public macro its `OnAction`
    /// runs (`ボタン1_click`).
    Shape,
    /// A form or one of its controls.
    Form(&'static EventDef),
    /// The object a variable or a field holds (VBA's `WithEvents`).
    Source(EventSource),
}

/// The parameters of an event procedure.
#[derive(Clone, Debug)]
pub(crate) enum Params {
    /// Name, VBA type, by reference.
    Known(Vec<(String, String, bool)>),
    /// Those of the `event` method of a class of the project.
    ClassEvent(FnId),
    /// Not known: as the first handler declares them.
    AsHandler,
}

/// An `@on` handler of an event procedure.
#[derive(Clone, Debug)]
pub(crate) struct Handler {
    pub f: FnId,
    pub reentrant: bool,
    /// The target as the handler wrote it (`ボタン 1`, `app`).
    pub target: String,
    /// The event as the handler wrote it.
    pub event: String,
}

/// One event procedure and the handlers it calls, in the order they are declared.
#[derive(Clone, Debug)]
pub(crate) struct EventProc {
    /// The module of the handlers: the procedure goes into it (a sheet's, the workbook's or a
    /// form's file), or into the class of [`Raiser::Source`]'s field.
    pub module: ModuleId,
    pub raiser: Raiser,
    /// What raises the event, as VBA names it: `Workbook`, `Worksheet`, `UserForm`, a control,
    /// the object of a shape's macro, a variable or a field.
    pub object: String,
    /// The event, spelled as its procedure is named (`Change`, `SheetChange`, `click` for a
    /// shape).
    pub event: String,
    pub params: Params,
    pub handlers: Vec<Handler>,
}

impl EventProc {
    /// The name of the event procedure (`Worksheet_Change`, `CommandButton1_click`).
    pub(crate) fn proc_name(&self) -> String {
        match self.raiser {
            Raiser::SheetControl | Raiser::UntypedControl | Raiser::Shape => {
                // A control's: its event in RAS's spelling (VBA ignores the case).
                let mut ev = self.event.chars();
                let first = ev
                    .next()
                    .map(|c| c.to_lowercase().collect::<String>())
                    .unwrap_or_default();
                format!("{}_{first}{}", self.object, ev.as_str())
            }
            _ => format!("{}_{}", self.object, self.event),
        }
    }
}

/// The resolved `@on` handlers of a program.
#[derive(Clone, Debug, Default)]
pub(crate) struct EventTable {
    pub procs: Vec<EventProc>,
    /// The variables and fields declared `WithEvents`.
    pub with_events: HashSet<EventSource>,
}

impl EventTable {
    /// The event procedures of the module `m` (of a class's fields: of its module too).
    pub(crate) fn of_module(&self, m: ModuleId) -> impl Iterator<Item = &EventProc> {
        self.procs.iter().filter(move |p| p.module == m)
    }
}

/// Resolves and checks the `@on` handlers of the program (see the module).
pub(crate) fn check(prog: &mut Program) {
    let mut c = Checker {
        prog,
        diags: Vec::new(),
        table: EventTable::default(),
    };
    c.standard_modules();
    c.with_events();
    c.documents();
    c.sources();
    c.forms();
    c.name_clashes();
    let (diags, table) = (c.diags, c.table);
    prog.diagnostics.extend(diags);
    prog.events = table;
}

struct Checker<'a> {
    prog: &'a Program,
    diags: Vec<Diagnostic>,
    table: EventTable,
}

impl Checker<'_> {
    fn err(&mut self, module: ModuleId, span: Span, code: &'static str, message: String) {
        self.diags.push(Diagnostic {
            severity: Severity::Error,
            code,
            message,
            module: Some(module),
            span,
        });
    }

    /// Adds `f` to the procedure (module, raiser, object, event), or a new procedure.
    fn add(&mut self, f: FnId, ev: &OnEvent, proc: EventProc) {
        let same_raiser = |a: &Raiser, b: &Raiser| match (a, b) {
            (Raiser::Source(x), Raiser::Source(y)) => x == y,
            (Raiser::Source(_), _) | (_, Raiser::Source(_)) => false,
            _ => true,
        };
        let handler = Handler {
            f,
            reentrant: ev.reentrant,
            target: ev.target.clone(),
            event: ev.event.clone(),
        };
        match self.table.procs.iter_mut().find(|p| {
            p.module == proc.module
                && same_raiser(&p.raiser, &proc.raiser)
                && p.object.eq_ignore_ascii_case(&proc.object)
                && p.event == proc.event
        }) {
            Some(p) => p.handlers.push(handler),
            None => self.table.procs.push(EventProc {
                handlers: vec![handler],
                ..proc
            }),
        }
    }

    /// `@on` in a file of `src/`: a standard module receives no events (E0610).
    fn standard_modules(&mut self) {
        let prog = self.prog;
        for f in &prog.fns {
            if prog.modules[f.module].form.is_some()
                || prog.modules[f.module].kind != ModuleKind::User
                || !matches!(f.kind, FnKind::Free)
            {
                continue;
            }
            for ev in &f.attrs.on_events {
                if let Some(EventSource::Var(v)) = prog.event_source(f.id, &ev.target) {
                    self.err(f.module, ev.span, "E0610", ras_i18n::trf!("`@on(\"{}.{}\")`: 標準モジュールの変数 `{}` のイベントは受け取れません（VBA の `WithEvents` は、標準モジュールに置けません）。変数とハンドラを、クラスのフィールドとメソッドにするか、`objects/` のシート・`ThisWorkbook` のファイルに移してください","`@on(\"{}.{}\")`: the events of variable `{}` of a standard module cannot be received (VBA's `WithEvents` cannot be used in a standard module). Make the variable and the handler a field and a method of a class, or move them to a sheet's or `ThisWorkbook`'s file in `objects/`", ev.target, ev.event, prog.vars[v].name));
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
                self.err(f.module, ev.span, "E0610", ras_i18n::trf!("`@on(\"{}.{}\")`: イベントハンドラは、そのイベントを起こすシート・ブックのファイルに書きます。`{file}` に `@on(\"{on}\")` として書いてください（`src/` のファイルは標準モジュールで、イベントを受け取れません）","`@on(\"{}.{}\")`: an event handler goes in the file of the sheet or workbook that raises the event. Write it in `{file}` as `@on(\"{on}\")` (files in `src/` are standard modules and cannot receive events)", ev.target, ev.event));
            }
        }
    }

    /// Finds the variables and fields named by `@on("<name>.<Event>")` (spec §12.2.2) and
    /// checks that VBA can declare them `WithEvents` (E0615).
    fn with_events(&mut self) {
        let prog = self.prog;
        for f in &prog.fns {
            if prog.modules[f.module].kind != ModuleKind::User || prog.modules[f.module].is_test() {
                continue;
            }
            for ev in &f.attrs.on_events {
                let Some(source) = prog.event_source(f.id, &ev.target) else {
                    continue;
                };
                if self.table.with_events.contains(&source) {
                    continue;
                }
                let (name, ty, problem) = match source {
                    EventSource::Var(v) => {
                        let d = &prog.vars[v];
                        // A standard module: reported by `standard_modules`.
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
                    None if event_class(prog, &ty).is_none() => Some(ras_i18n::trf!("型 `{}` のイベントは受け取れません（`Excel.Application`・`Excel.Workbook`・`Excel.Worksheet`・`MSForms.CommandButton` のように、イベントを持つクラスの型を 1 つだけ書きます。`object`・`any`・ユニオン型・配列・`event` を宣言していないクラスは使えません）","the events of type `{}` cannot be received (write exactly one class type that has events, such as `Excel.Application`, `Excel.Workbook`, `Excel.Worksheet` or `MSForms.CommandButton`; `object`, `any`, union types, arrays and classes that declare no `event` cannot be used)", prog.show(&ty))),
                    None => None,
                };
                match problem {
                    Some(p) => self.err(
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
                        self.table.with_events.insert(source);
                    }
                }
            }
        }
    }

    /// The handlers of the workbook's and the sheets' own events and of the controls and
    /// shapes of the sheets (spec §12.2, §12.2.1).
    fn documents(&mut self) {
        let prog = self.prog;
        for (m, md) in prog.modules.iter().enumerate() {
            let Some(doc) = md.document() else { continue };
            let is_wb = doc.kind == ObjectKind::Workbook;
            let own = if is_wb { "Workbook" } else { "Worksheet" };
            for &f in &md.fns {
                let d = &prog.fns[f];
                for ev in &d.attrs.on_events {
                    // A variable whose object is listened to: `sources`.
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
                        self.err(m, ev.span, "E0610", msg);
                        continue;
                    }
                    let own_event = ev.target.eq_ignore_ascii_case(own)
                        || (is_wb && ev.target.eq_ignore_ascii_case("ThisWorkbook"))
                        || (!is_wb && ev.target.to_lowercase() == md.vba_name.to_lowercase());
                    let (raiser, object, event, params) = if own_event {
                        match document_event_sig(is_wb, &ev.event) {
                            Some((name, sig)) => (
                                Raiser::Document,
                                own.to_string(),
                                name.to_string(),
                                Params::Known(
                                    sig.into_iter()
                                        .map(|p| (p.0.to_string(), p.1.to_string(), p.2))
                                        .collect(),
                                ),
                            ),
                            None => {
                                self.err(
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
                    } else if let Some(name) = sheet_shape(prog, doc, &ev.target, &ev.event) {
                        // A shape or a form control: the macro its OnAction runs, public
                        // and named as Excel names a new one (`ボタン1_click`).
                        (
                            Raiser::Shape,
                            name,
                            "click".to_string(),
                            Params::Known(Vec::new()),
                        )
                    } else if let Some(name) = untyped_control(prog, doc, &ev.target) {
                        (
                            Raiser::UntypedControl,
                            name,
                            ev.event.clone(),
                            Params::AsHandler,
                        )
                    } else if let Some(control) = doc.decl.as_ref().and_then(|x| {
                        x.controls
                            .iter()
                            .find(|c| c.name.eq_ignore_ascii_case(&ev.target))
                    }) {
                        match sheet_control_event(&control.control_type, &ev.event) {
                            Some((name, params)) => (
                                Raiser::SheetControl,
                                control.name.clone(),
                                name,
                                Params::Known(params),
                            ),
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
                                self.err(m, ev.span, "E0611", ras_i18n::trf!("`@on(\"{}.{}\")`: {} にイベント `{}` はありません（{hint}）","`@on(\"{}.{}\")`: {} has no event `{}` ({hint})", ev.target, ev.event, control.name, ev.event));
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
                        self.err(m, ev.span, "E0613", ras_i18n::trf!("`@on(\"{}.{}\")`: {what}にコントロール `{}` がありません（{}自身のイベントは `{own}.イベント`）", "`@on(\"{}.{}\")`: {what} has no control `{}` ({} own events are `{own}.<event>`)", ev.target, ev.event, ev.target, whose));
                        continue;
                    };
                    let proc = EventProc {
                        module: m,
                        raiser,
                        object,
                        event,
                        params,
                        handlers: Vec::new(),
                    };
                    if self.handler_fits(f, ev, &proc) {
                        self.add(f, ev, proc);
                    }
                }
            }
        }
    }

    /// The handlers of the objects that variables and fields hold (spec §12.2.2): of the
    /// files of the sheets, the workbook and the forms, and of the classes.
    fn sources(&mut self) {
        let prog = self.prog;
        for (m, md) in prog.modules.iter().enumerate() {
            if md.form.is_some() {
                let fns = md.fns.clone();
                self.sources_of(m, &fns);
            }
        }
        for def in &prog.classes {
            if def.kind != ClassKind::Class {
                continue;
            }
            let handlers: Vec<FnId> = def
                .methods
                .iter()
                .copied()
                .filter(|&f| !prog.fns[f].attrs.on_events.is_empty())
                .collect();
            if let Some(&first) = handlers.first() {
                self.sources_of(prog.fns[first].module, &handlers);
            }
        }
    }

    fn sources_of(&mut self, m: ModuleId, fns: &[FnId]) {
        let prog = self.prog;
        for &f in fns {
            let d = &prog.fns[f];
            for ev in &d.attrs.on_events {
                let Some(source) = prog.event_source(f, &ev.target) else {
                    continue;
                };
                if !self.table.with_events.contains(&source) {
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
                let Some(class) = event_class(prog, &ty) else {
                    continue;
                };
                let (event, params) = if prog.classes[class].kind == ClassKind::Class {
                    match prog.classes[class].methods.iter().copied().find(|&e| {
                        prog.fns[e].attrs.event
                            && names::member_ident(&prog.fns[e].name)
                                .eq_ignore_ascii_case(&ev.event)
                    }) {
                        Some(e) => (
                            names::member_ident(&prog.fns[e].name),
                            Params::ClassEvent(e),
                        ),
                        None => {
                            self.no_event(d.module, ev, class);
                            continue;
                        }
                    }
                } else {
                    match host_events(prog, class) {
                        Some(events) => match events
                            .into_iter()
                            .find(|e| e.0.eq_ignore_ascii_case(&ev.event))
                        {
                            Some((name, params)) => (name, Params::Known(params)),
                            None => {
                                self.no_event(d.module, ev, class);
                                continue;
                            }
                        },
                        // A class whose events are not known: declared as the handler is.
                        None => (ev.event.clone(), Params::AsHandler),
                    }
                };
                let proc = EventProc {
                    module: m,
                    raiser: Raiser::Source(source),
                    object,
                    event,
                    params,
                    handlers: Vec::new(),
                };
                if self.handler_fits(f, ev, &proc) {
                    self.add(f, ev, proc);
                }
            }
        }
    }

    fn no_event(&mut self, m: ModuleId, ev: &OnEvent, class: ClassId) {
        let shown = self.prog.class_display(class);
        self.err(
            m,
            ev.span,
            "E0611",
            ras_i18n::trf!(
                "`@on(\"{}.{}\")`: `{}` にイベント `{}` はありません（または対応していません）",
                "`@on(\"{}.{}\")`: `{}` has no event `{}` (or it is not supported)",
                ev.target,
                ev.event,
                shown,
                ev.event
            ),
        );
    }

    /// The handlers of the forms and their controls (spec §14.11.5).
    fn forms(&mut self) {
        let prog = self.prog;
        for (m, md) in prog.modules.iter().enumerate() {
            let Some(form) = &md.form else { continue };
            if form.kind != ObjectKind::Form {
                continue;
            }
            let Some(decl) = &form.decl else { continue };
            for &f in &md.fns {
                let d = &prog.fns[f];
                for ev in &d.attrs.on_events {
                    // A variable whose object is listened to (spec §12.2.2): `sources`.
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
                                match crate::collect::composite(&c.control_type)
                                    .and_then(|k| k.events)
                                {
                                    Some((suffix, host)) => {
                                        (host.to_string(), format!("{}{suffix}", c.name))
                                    }
                                    None => (c.control_type.clone(), c.name.clone()),
                                }
                            })
                    };
                    let Some((host_type, object)) = host_type else {
                        self.err(m, ev.span, "E0613", ras_i18n::trf!("`@on(\"{}.{}\")`: フォーム `{}` にコントロール `{}` がありません（フォーム自身のイベントは `UserForm.イベント`）","`@on(\"{}.{}\")`: form `{}` has no control `{}` (the form's own events are `UserForm.<event>`)", ev.target, ev.event, decl.name, ev.target));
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
                        self.err(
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
                    let params = def
                        .params
                        .iter()
                        .map(|p| (p.name.clone(), p.vba_type.clone(), p.byref))
                        .collect();
                    let proc = EventProc {
                        module: m,
                        raiser: Raiser::Form(def),
                        object,
                        event: def.name.clone(),
                        params: Params::Known(params),
                        handlers: Vec::new(),
                    };
                    if self.handler_fits(f, ev, &proc) {
                        self.add(f, ev, proc);
                    }
                }
            }
        }
    }

    /// Whether the handler `f` can take the arguments of the procedure (E0612, E0301).
    fn handler_fits(&mut self, f: FnId, ev: &OnEvent, proc: &EventProc) -> bool {
        let prog = self.prog;
        let d = &prog.fns[f];
        let params: Vec<(String, Type, bool)> = match &proc.params {
            Params::AsHandler => return true,
            Params::Known(params) => params
                .iter()
                .map(|(name, vba, byref)| {
                    (
                        name.clone(),
                        crate::check::event_param_type(prog, vba),
                        *byref,
                    )
                })
                .collect(),
            Params::ClassEvent(e) => prog.fns[*e]
                .params
                .iter()
                .map(|p| (p.name.clone(), p.ty.clone(), p.mode == PassMode::ByRef))
                .collect(),
        };
        let object = &proc.object;
        let event = &proc.event;
        if d.params.len() > params.len() {
            let message = match proc.raiser {
                Raiser::Form(def) => ras_i18n::trf!("イベント `{object}_{}` の引数は {} 個（{}）ですが、ハンドラ `{}` は {} 個受け取ります","event `{object}_{}` has {} arguments ({}), but handler `{}` takes {}", def.name, def.params.len(), def.ras_params(), d.name, d.params.len()),
                _ => ras_i18n::trf!("イベント `{object}_{event}` の引数は {} 個ですが、ハンドラ `{}` は {} 個受け取ります","event `{object}_{event}` has {} arguments, but handler `{}` takes {}", params.len(), d.name, d.params.len()),
            };
            self.err(d.module, ev.span, "E0612", message);
            return false;
        }
        let errors = handler_param_errors(prog, d, &format!("{object}_{event}"), &params);
        let fits = errors.is_empty();
        for (span, message) in errors {
            self.err(d.module, span, "E0301", message);
        }
        fits
    }

    /// A function named like an event procedure it would clash with (E0614).
    fn name_clashes(&mut self) {
        let prog = self.prog;
        let mut found = Vec::new();
        for p in &self.table.procs {
            let proc_name = p.proc_name();
            // The functions of the module, or the methods of the class whose field it is.
            let fns: &[FnId] = match p.raiser {
                Raiser::Source(EventSource::Field(c, _)) => &prog.classes[c].methods,
                _ => &prog.modules[p.module].fns,
            };
            for &f in fns {
                let d = &prog.fns[f];
                if d.proc_ident().eq_ignore_ascii_case(&proc_name) {
                    let on = format!("{}.{}", p.object, p.event);
                    found.push((d.module, d.name_span, ras_i18n::trf!("関数 `{}` の名前はイベント プロシージャ `{proc_name}` と同じです。別の名前にしてください（`@on(\"{on}\")` で受け取ります）","function `{}` has the same name as event procedure `{proc_name}`. Rename it (receive the event with `@on(\"{on}\")`)", d.name)));
                }
            }
        }
        for (m, span, message) in found {
            self.err(m, span, "E0614", message);
        }
    }
}

/// The class whose events a `WithEvents` variable of type `t` receives: one host class that
/// VBA can declare by name (a late-bound one is an `Object`, which has no events), or a class
/// of the project that declares events (`event Changed();`).
pub(crate) fn event_class(prog: &Program, t: &Type) -> Option<ClassId> {
    match t {
        Type::Class(c, args)
            if args.is_empty()
                && prog.classes[*c].kind == ClassKind::Host
                && host_class_name(&prog.classes[*c]) != "Object" =>
        {
            Some(*c)
        }
        Type::Class(c, args)
            if args.is_empty()
                && prog.classes[*c].kind == ClassKind::Class
                && prog.classes[*c]
                    .methods
                    .iter()
                    .any(|&m| prog.fns[m].attrs.event) =>
        {
            Some(*c)
        }
        _ => None,
    }
}

/// The name VBA declares an object of a host class as (`Range`, `MSForms.TextBox`), or
/// `Object` for one that is late-bound.
pub(crate) fn host_class_name(def: &ClassDef) -> String {
    match def.namespace.as_deref() {
        // What `on` returns is an instance of one of the listener classes (spec §12.2.3).
        None if def.name == "RAS_Listener" => "Object".into(),
        // (`model::referenced_namespace` names the same libraries.)
        Some("Excel") | Some("VBA") | Some("Office") | None => def.name.clone(),
        // `StdFont` is stdole's; the rest are qualified (`Label`, `Image` … would be ambiguous).
        Some("MSForms") if def.name == "StdFont" => def.name.clone(),
        Some("MSForms") => format!("MSForms.{}", def.name),
        // `Scripting`, `VBScript` and libraries from `ras typegen` are late-bound (spec §15.3).
        Some(_) => "Object".into(),
    }
}

/// The shape or form control `target` of a sheet whose macro (`OnAction`) an
/// `@on("<name>.Click")` handler is called from (spec §12.2.1): a name that is not an ActiveX
/// control of the sheet (one that is no VBA name, `ボタン 1`, whether the controls are known
/// or not). The object of its macro, `ボタン1` (the macro is `ボタン1_click`).
fn sheet_shape(prog: &Program, doc: &FormModule, target: &str, event: &str) -> Option<String> {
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
    if control || (vba_name && !prog.context.sheet_controls_known) {
        return None;
    }
    Some(shape_macro_object(target))
}

/// The name of the control `target` of a sheet when its events are not known: a control
/// that is not an MSForms one, or any name when the controls of the workbook were not read.
fn untyped_control(prog: &Program, doc: &FormModule, target: &str) -> Option<String> {
    if doc.kind != ObjectKind::Sheet {
        return None;
    }
    match doc.decl.as_ref().and_then(|x| {
        x.controls
            .iter()
            .find(|c| c.name.eq_ignore_ascii_case(target))
    }) {
        Some(c) if crate::userform::events_of(&c.control_type).is_empty() => Some(c.name.clone()),
        Some(_) => None,
        None if !prog.context.sheet_controls_known => Some(target.to_string()),
        None => None,
    }
}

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

/// The parameters of the `@on` handler `d` that cannot take the arguments of the event
/// procedure `proc_name` (parameters: name, type, by reference), with the message. The
/// event procedure passes its own parameters on: a `byref` one must be of the argument's type
/// (VBA's "ByRef argument type mismatch"; `any` and `Object` take any object), another must be
/// one the argument can be given to, as with `on` (spec §12.2.1).
fn handler_param_errors(
    prog: &Program,
    d: &FnDef,
    proc_name: &str,
    params: &[(String, Type, bool)],
) -> Vec<(Span, String)> {
    let mut errors = Vec::new();
    for (p, (name, event, byref)) in d.params.iter().zip(params) {
        // A type RAS does not know (a class of another library): as the handler declares it.
        if event.is_any() || event.is_error() || p.ty.is_error() {
            continue;
        }
        let shown = prog.show(event);
        let have = prog.show(&p.ty);
        let fname = &d.name;
        let pname = &p.name;
        if p.mode == PassMode::ByRef {
            let same = match (event, &p.ty) {
                (Type::Class(a, _), Type::Class(b, _)) => a == b,
                (e, Type::Object) => e.is_object(),
                (e, h) => e == h || h.is_any(),
            };
            if !same {
                errors.push((p.span, ras_i18n::trf!("イベント `{proc_name}` の引数 `{name}` は `{shown}` です。`byref` で受け取るハンドラ `{fname}` の引数 `{pname}` も `{shown}` にしてください（今は `{have}`）", "Argument `{name}` of the event `{proc_name}` is `{shown}`; the argument `{pname}` of the handler `{fname}`, received `byref`, must be `{shown}` too (it is `{have}`)")));
            }
        } else if !crate::check::assignable_in(prog, event, &p.ty, false, &|_| Constraint::None) {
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

/// An event of the workbook or of a sheet with its parameters (name, VBA type, by reference).
pub(crate) fn document_event_sig(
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
