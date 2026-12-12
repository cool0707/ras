//! The `@udf` functions of the project, called from the formulas of the cells (spec §14.10.8).
//!
//! The functions are the program's (JavaScript), which the workbook cannot call while it
//! calculates: the program may read the workbook from them. So a calculation asks for them
//! instead. A call the workbook has no value for yet is `#BUSY!` and waits; the binding
//! ([`crate::js::call`]) hands the calls that wait to the program before it runs the next method,
//! the program calls the functions and gives back what they returned (`udfResults`), and the
//! cells that called them are calculated again with those values. A value is kept for the same
//! call (cell, function, arguments), as Excel calls a function again only when its arguments
//! change, unless it called `Application.Volatile`: then the cells that called it are calculated
//! again (and the function called again) whenever the workbook calculates, as Excel's volatile
//! functions are. `Application.CalculateFull` calls every function again.
//!
//! The formulas worked out on the side call them too ([`Book::evaluate_expr`]: the conditional
//! formats, the input rules, `Evaluate` and the formulas that read another workbook), with the
//! values kept of the calls of the cells, and theirs kept with them: a call is the same one
//! wherever its formula is. One without a value yet is `#BUSY!` there as well and waits with
//! those of the cells, but no cell is calculated when its value comes. What asked is asked
//! again instead:
//!
//! * a method of the program that only reads (`Evaluate`, `DisplayFormat`, …) is not answered
//!   until the functions have run ([`crate::js::call`] has the run time call it again): the
//!   program gets the value at once, as from Excel, and a function runs while the method that
//!   needs it is being called, as Excel runs it;
//! * the formulas that read another workbook are worked out again when the values come
//!   ([`Book::udf_results`]);
//! * the conditional formats and the input rules of the sheets drawn are worked out before the
//!   workbook is drawn ([`Book::settle_rules`], which the run time calls when it has run what
//!   was asked of it), so that they are drawn with the values; a drawing that asked all the
//!   same is made again when the values come;
//! * what is typed into a cell with an input rule that waits for a function stays until the
//!   function has run, and is refused then ([`Book::entry_refused`]).
//!
//! A value is kept until the arguments of the call are others (the values of the cells it is
//! given among them), and a volatile one until the workbook calculates.

use std::collections::{HashMap, HashSet};
use std::sync::{Arc, Mutex, RwLock};

use gridcraft_calc::{UserArg, UserCall, UserFunctions};
use gridcraft_core::{Array, CellError, CellRef, RangeRef, Value};
use gridcraft_xlsx_formulas::fmla;
use serde_json::{Value as Json, json};

use super::Book;
use super::Result;
use crate::patch::Validation;

/// The names of the project's `@udf` functions (in capitals): set once by the program, before it
/// opens workbooks (`Book.setUserFunctions`), since a workbook keeps the saved values of the
/// formulas that call functions it does not know.
static NAMES: RwLock<Vec<String>> = RwLock::new(Vec::new());

/// The values kept of the calls are forgotten past this many (and asked for again).
const KEPT: usize = 100_000;

/// `Book.setUserFunctions`: the names of the program's `@udf` functions.
pub fn set_names(names: &[String]) {
    if let Ok(mut n) = NAMES.write() {
        *n = names.iter().map(|s| s.to_ascii_uppercase()).collect();
    }
}

/// Whether `name` (of a call in a formula) is one of the program's functions.
pub(crate) fn is_name(name: &str) -> bool {
    let bare = match name.get(..7) {
        Some(p) if p.eq_ignore_ascii_case("_xludf.") => &name[7..],
        _ => name,
    };
    NAMES
        .read()
        .is_ok_and(|n| n.iter().any(|x| x.eq_ignore_ascii_case(bare)))
}

/// The functions of a workbook, when the program has any.
pub(crate) fn of_program() -> Option<Arc<Udfs>> {
    let names: HashSet<String> = NAMES.read().ok()?.iter().cloned().collect();
    (!names.is_empty()).then(|| {
        Arc::new(Udfs {
            names,
            state: Mutex::new(State::default()),
        })
    })
}

pub(crate) struct Udfs {
    names: HashSet<String>,
    state: Mutex<State>,
}

#[derive(Default)]
struct State {
    /// What the calls returned, by `key`.
    kept: HashMap<String, Value>,
    /// The calls that wait to be handed to the program.
    asked: Vec<Asked>,
    /// The calls handed to the program, by their id, until it gives their values. A call is
    /// handed once: what the program reads while it runs the functions does not hand them again
    /// (the cells that wait for them are `#BUSY!` to it).
    handed: HashMap<u64, Asked>,
    next_id: u64,
    /// A formula of the workbook called one of the functions.
    used: bool,
    /// The cells whose calls of the functions were volatile (`Application.Volatile`).
    volatile: HashSet<(usize, CellRef)>,
    /// A formula is being worked out on the side ([`Book::evaluate_expr`]), and by what
    /// ([`Side`]): the calls it makes are asked for it, not for a cell.
    side: Option<Side>,
    /// How many calls the formulas worked out on the side have asked for.
    side_asked: u64,
    /// The calls of the formulas worked out on the side that were volatile, by `key`.
    side_volatile: HashSet<String>,
}

/// What works a formula out on the side.
#[derive(Clone, Copy, PartialEq)]
pub(super) enum Side {
    /// A method of the program ([`crate::js::call`]), which sees to what it asked for.
    Method,
    /// Something else (the workbook drawn, an edit of a page): what it made is made again when
    /// the values come.
    Drawing,
}

struct Asked {
    key: String,
    name: String,
    sheet: usize,
    at: CellRef,
    args: Vec<UserArg>,
    /// What asked, when a formula worked out on the side did (None: the formula of the cell).
    side: Option<Side>,
}

fn key(call: &UserCall) -> String {
    format!(
        "{}!{},{}:{}{:?}",
        call.sheet, call.at.row, call.at.col, call.name, call.args
    )
}

impl UserFunctions for Udfs {
    fn has(&self, name: &str) -> bool {
        self.names.contains(&name.to_ascii_uppercase())
    }

    fn call(&self, call: &UserCall) -> Option<Value> {
        let mut st = self.state.lock().ok()?;
        let side = st.side;
        if side.is_none() {
            st.used = true;
        }
        let k = key(call);
        if let Some(v) = st.kept.get(&k) {
            return Some(v.clone());
        }
        // (An argument that waits for a function itself: the call is asked for once it has its
        // value.)
        let waits = |v: &Value| match v {
            Value::Array(a) => a.iter().any(|x| *x == Value::Error(CellError::Busy)),
            v => *v == Value::Error(CellError::Busy),
        };
        if call.args.iter().any(|a| match a {
            UserArg::Missing => false,
            UserArg::Value(v) | UserArg::Ref { value: v, .. } => waits(v),
        }) {
            return Some(Value::Error(CellError::Busy));
        }
        if !st
            .asked
            .iter()
            .chain(st.handed.values())
            .any(|a| a.key == k)
        {
            if side.is_some() {
                st.side_asked += 1;
            }
            st.asked.push(Asked {
                key: k,
                name: call.name.to_string(),
                sheet: call.sheet,
                at: call.at,
                args: call.args.clone(),
                side,
            });
        }
        Some(Value::Error(CellError::Busy))
    }
}

impl Udfs {
    fn used(&self) -> bool {
        self.state.lock().is_ok_and(|s| s.used)
    }

    fn set_used(&self) {
        if let Ok(mut s) = self.state.lock() {
            s.used = true;
        }
    }

    /// The formulas worked out from now on are worked out on the side by `side` (None: they
    /// are those of the cells again); what was set before.
    pub(super) fn set_side(&self, side: Option<Side>) -> Option<Side> {
        match self.state.lock() {
            Ok(mut st) => std::mem::replace(&mut st.side, side),
            Err(_) => None,
        }
    }

    fn side_asked(&self) -> u64 {
        self.state.lock().map_or(0, |s| s.side_asked)
    }

    /// Forgets what the volatile calls returned (they are asked for again), and gives their cells.
    fn forget_volatile(&self) -> Vec<(usize, CellRef)> {
        let Ok(mut st) = self.state.lock() else {
            return Vec::new();
        };
        for k in std::mem::take(&mut st.side_volatile) {
            st.kept.remove(&k);
        }
        if st.volatile.is_empty() {
            return Vec::new();
        }
        let cells: Vec<(usize, CellRef)> = st.volatile.iter().copied().collect();
        let prefixes: Vec<String> = cells
            .iter()
            .map(|(si, at)| format!("{si}!{},{}:", at.row, at.col))
            .collect();
        st.kept
            .retain(|k, _| !prefixes.iter().any(|p| k.starts_with(p.as_str())));
        cells
    }

    /// Forgets what every call returned (`CalculateFull`).
    fn forget_all(&self) {
        if let Ok(mut st) = self.state.lock() {
            st.kept.clear();
            st.side_volatile.clear();
        }
    }

    /// Hands the calls that wait to the program, as `Book::udf_calls` gives them.
    fn hand(&self) -> Json {
        let Ok(mut st) = self.state.lock() else {
            return json!([]);
        };
        let asked = std::mem::take(&mut st.asked);
        if st.handed.len() > KEPT {
            st.handed.clear();
        }
        let mut out = Vec::with_capacity(asked.len());
        for a in asked {
            let id = st.next_id;
            st.next_id += 1;
            out.push(json!({
                "id": id,
                "name": a.name,
                "sheet": a.sheet,
                "cell": [a.at.row + 1, a.at.col + 1],
                "args": a.args.iter().map(arg_json).collect::<Vec<_>>(),
            }));
            st.handed.insert(id, a);
        }
        Json::Array(out)
    }
}

/// Whether formula `e` calls one of the program's functions.
pub(super) fn calls_one(e: &gridcraft_formula::Expr) -> bool {
    let mut found = false;
    e.walk(&mut |x| {
        if let gridcraft_formula::Expr::Call(name, _) = x
            && !found
        {
            found = is_name(name);
        }
    });
    found
}

/// An argument as the program takes it: a value (`{ "value": … }`, an array as rows), a reference
/// (`{ "ref": [[sheet, top, left, bottom, right], …], "value": … }`: a `Range` for a parameter
/// that is not of a scalar type) or left out (`{}`).
fn arg_json(a: &UserArg) -> Json {
    match a {
        UserArg::Missing => json!({}),
        UserArg::Value(v) => json!({ "value": crate::js::value_json(v) }),
        UserArg::Ref { areas, value } => json!({
            "ref": areas
                .iter()
                .map(|ar| {
                    json!([
                        ar.sheet,
                        ar.range.start.row + 1,
                        ar.range.start.col + 1,
                        ar.range.end.row + 1,
                        ar.range.end.col + 1
                    ])
                })
                .collect::<Vec<_>>(),
            "value": crate::js::value_json(value),
        }),
    }
}

/// What a function returned (as `get` gives values; an array, of one or two dimensions, spills).
fn result_value(v: &Json) -> Result<Value> {
    let one = |v: &Json| -> Result<Value> {
        Ok(match v {
            // A `Range` (or any object) the program could not make a value: `#VALUE!`, as Excel.
            Json::Object(o) if o.get("$t").is_none() => Value::Error(CellError::Value),
            Json::Array(_) => Value::Error(CellError::Value),
            v => super::value_of_val(&crate::js::from_json(v)?),
        })
    };
    match v {
        Json::Array(rows) if !rows.is_empty() => {
            let rows: Vec<&Json> = rows.iter().collect();
            let two = rows.iter().all(|r| r.is_array());
            let grid: Vec<Vec<Value>> = if two {
                rows.iter()
                    .map(|r| {
                        r.as_array()
                            .map(|r| r.iter().map(one).collect::<Result<Vec<_>>>())
                            .unwrap_or_else(|| Ok(Vec::new()))
                    })
                    .collect::<Result<_>>()?
            } else {
                // A one-dimensional array is a row, as in VBA.
                vec![rows.iter().map(|v| one(v)).collect::<Result<Vec<_>>>()?]
            };
            let cols = grid.iter().map(Vec::len).max().unwrap_or(0);
            if cols == 0 {
                return Ok(Value::Error(CellError::Value));
            }
            let n = grid.len();
            let data = grid
                .into_iter()
                .flat_map(|mut r| {
                    r.resize(cols, Value::Error(CellError::NA));
                    r
                })
                .collect();
            Ok(Array::new(n, cols, data)
                .map(Value::from)
                .unwrap_or(Value::Error(CellError::Value)))
        }
        Json::Array(_) => Ok(Value::Error(CellError::Value)),
        v => one(v),
    }
}

impl Book {
    /// Calculates what waits to be (unless calculation is manual), and hands the calls of the
    /// program's functions that wait for it: `[{ "id", "name", "sheet", "cell": [row, col],
    /// "args" }]` (`sheet` 0-based, `cell` 1-based; see `arg_json`). Empty without any.
    pub fn udf_calls(&mut self) -> Json {
        let Some(u) = self.udfs.clone() else {
            return json!([]);
        };
        if self.manual() || !(self.rebuild || !self.pending.is_empty()) {
            return u.hand();
        }
        // Calculating before every method once something was written costs: only when a formula
        // calls the functions (among those written, or all of them after a change of sheets).
        if !u.used() {
            if self.rebuild {
                self.udf_scan();
            } else if self.pending.iter().any(|&(si, at)| self.calls_udf(si, at)) {
                u.set_used();
            }
        }
        if u.used() {
            self.recalculate();
        }
        u.hand()
    }

    fn calls_udf(&self, si: usize, at: CellRef) -> bool {
        self.formula_at(si, at)
            .and_then(|f| f.expr_arc())
            .is_some_and(|e| calls_one(&e))
    }

    /// Notes whether a formula of the workbook calls the program's functions.
    pub(super) fn udf_scan(&mut self) {
        let Some(u) = &self.udfs else { return };
        let found = (0..self.sheets.len()).any(|si| {
            self.formulas(si)
                .iter()
                .any(|(_, f)| f.expr_arc().is_some_and(|e| calls_one(&e)))
        });
        if found {
            u.set_used();
        }
    }

    /// The calls that wait to be handed to the program (after a method calculated formulas).
    pub(crate) fn udf_waiting(&self) -> Json {
        match &self.udfs {
            Some(u) => u.hand(),
            None => json!([]),
        }
    }

    /// The cells with volatile calls of the functions are calculated with what waits to be (when
    /// something does, or `always`: `Application.Calculate`).
    pub(super) fn udf_volatile(&mut self, always: bool) {
        if !(always || self.rebuild || !self.pending.is_empty()) {
            return;
        }
        if let Some(u) = &self.udfs {
            let cells = u.forget_volatile();
            self.pending.extend(cells);
        }
    }

    /// `Application.Calculate` (and that of a sheet or a range): the cells with volatile calls of
    /// the functions wait to be calculated.
    pub fn touch_volatile(&mut self) {
        self.udf_volatile(true);
    }

    /// `CalculateFull`: every function is called again.
    pub(super) fn udf_forget(&mut self) {
        if let Some(u) = &self.udfs {
            u.forget_all();
        }
    }

    /// `udfResults`: what the program's functions returned for the calls `udf_calls` gave
    /// (`[[id, value, volatile], …]`; `volatile`: the function called `Application.Volatile`; a
    /// call left out is asked for again when the formula is calculated). The cells that called
    /// them are calculated again (with their dependents, unless calculation is manual).
    pub fn udf_results(&mut self, results: &Json) -> Result<()> {
        let Some(u) = self.udfs.clone() else {
            return Ok(());
        };
        let mut cells = Vec::new();
        // Values came for formulas worked out on the side; for what was drawn (or typed).
        let (mut side, mut drawn) = (false, false);
        {
            let Ok(mut st) = u.state.lock() else {
                return Ok(());
            };
            if st.kept.len() > KEPT {
                st.kept.clear();
                st.side_volatile.clear();
            }
            for r in results.as_array().map(Vec::as_slice).unwrap_or_default() {
                let id = r.get(0).and_then(Json::as_u64).unwrap_or(u64::MAX);
                let Some(a) = st.handed.remove(&id) else {
                    continue;
                };
                let v = result_value(r.get(1).unwrap_or(&Json::Null))?;
                let volatile = r.get(2).and_then(Json::as_bool) == Some(true);
                if let Some(by) = a.side {
                    // (No cell is calculated for it.)
                    side = true;
                    drawn |= by == Side::Drawing;
                    if volatile {
                        st.side_volatile.insert(a.key.clone());
                    } else {
                        st.side_volatile.remove(&a.key);
                    }
                    st.kept.insert(a.key, v);
                    continue;
                }
                st.kept.insert(a.key, v);
                if volatile {
                    st.volatile.insert((a.sheet, a.at));
                } else {
                    st.volatile.remove(&(a.sheet, a.at));
                }
                if !cells.contains(&(a.sheet, a.at)) {
                    cells.push((a.sheet, a.at));
                }
            }
        }
        if !cells.is_empty() {
            // What was written before is calculated with them.
            if !self.manual() {
                self.recalculate();
            }
            self.calc
                .calculate_changed(&mut super::grid::grid!(self), &cells);
        }
        if side {
            self.links_settle();
        }
        if drawn {
            // What was drawn without the values is drawn again.
            self.mark_all();
        }
        Ok(())
    }

    // ---- the formulas worked out on the side

    /// Whether the program has functions the formulas can call.
    pub(crate) fn has_udfs(&self) -> bool {
        self.udfs.is_some()
    }

    /// How many calls the formulas worked out on the side have asked the program for: another
    /// number after something was worked out tells that it has values to wait for.
    pub(crate) fn side_asked(&self) -> u64 {
        self.udfs.as_ref().map_or(0, |u| u.side_asked())
    }

    /// Whether formula `e` (of sheet `si`) calls one of the program's functions, in itself or
    /// through the names it uses.
    fn side_calls(&self, si: usize, e: &gridcraft_formula::Expr, depth: usize) -> bool {
        if calls_one(e) {
            return true;
        }
        if depth > 8 {
            return false;
        }
        let mut used: Vec<&str> = Vec::new();
        e.walk(&mut |x| {
            if let gridcraft_formula::Expr::Name(n) = x {
                used.push(n);
            }
        });
        if used.is_empty() {
            return false;
        }
        let names = self.names();
        used.iter().any(|n| {
            names
                .iter()
                .filter(|(name, scope, _)| {
                    name.eq_ignore_ascii_case(n) && scope.is_none_or(|s| s == si)
                })
                .any(|(_, _, refers)| self.side_text_calls(si, refers, depth + 1))
        })
    }

    /// [`Book::side_calls`] of a formula as the file has it.
    fn side_text_calls(&self, si: usize, formula: &str, depth: usize) -> bool {
        let body = fmla::from_file(formula.trim().trim_start_matches('='));
        gridcraft_formula::parse(&body).is_ok_and(|e| self.side_calls(si, &e, depth))
    }

    /// The input rules of sheet `si` whose formulas call the program's functions.
    fn rules_calling(&self, si: usize) -> Vec<Validation> {
        self.validation_rules(si)
            .into_iter()
            .filter(|r| {
                [&r.formula1, &r.formula2]
                    .iter()
                    .any(|f| !f.trim().is_empty() && self.side_text_calls(si, f, 0))
            })
            .collect()
    }

    /// Works out the conditional formats of sheet `si` when their formulas call the program's
    /// functions: the calls without a value yet are asked for.
    pub(crate) fn settle_formats(&mut self, si: usize) {
        if self.udfs.is_none() {
            return;
        }
        let calling = self
            .cond_formulas(si)
            .iter()
            .any(|f| self.side_text_calls(si, f, 0));
        if calling {
            self.cond_shown(si, super::grid::WHOLE);
        }
    }

    /// Works out the conditional formats and the input rules that call the program's functions
    /// (those of every sheet): the calls without a value yet are asked for, so that the sheets
    /// are drawn with their values once the program has given them. Nothing without such
    /// rules.
    pub fn settle_rules(&mut self) {
        if self.udfs.is_none() {
            return;
        }
        self.drawn_now = self.side_now;
        for si in 0..self.sheets.len() {
            self.settle_formats(si);
            let rules = self.rules_calling(si);
            if !rules.is_empty() {
                let name = self.sheet_name(si).unwrap_or_default().to_string();
                self.invalid_cells(si, &rules);
                self.rules_view(si, &name, &rules);
            }
        }
    }

    /// What was typed into the cells of `range` waits for the program's functions to be
    /// allowed or refused by the input rules `rules` ([`Book::refused`]).
    pub(super) fn entry_waits(&mut self, si: usize, rules: &[Validation], range: RangeRef) {
        if self.entries.len() >= ENTRIES {
            self.entries.remove(0);
        }
        let rules = rules
            .iter()
            .filter(|r| r.ranges.iter().any(|x| x.intersection(&range).is_some()))
            .cloned()
            .collect();
        self.entries.push((si, range, rules));
    }

    /// The message that refuses what was typed into the cells whose input rules waited for the
    /// program's functions ([`Book::refused`] answered None for them, and they hold what was
    /// typed): None when the rules allow it, and while they still wait.
    pub fn entry_refused(&mut self) -> Option<String> {
        if self.entries.is_empty() {
            return None;
        }
        let entries = std::mem::take(&mut self.entries);
        let asked = self.side_asked();
        let message = entries
            .iter()
            .find_map(|(si, range, rules)| self.refusal(*si, rules, *range));
        if self.side_asked() != asked {
            self.entries = entries;
            return None;
        }
        message
    }
}

/// At most this many entries wait for the program's functions ([`Book::entry_waits`]).
const ENTRIES: usize = 64;
