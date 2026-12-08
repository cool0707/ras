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

use std::collections::{HashMap, HashSet};
use std::sync::{Arc, Mutex, RwLock};

use gridcraft_calc::{UserArg, UserCall, UserFunctions};
use gridcraft_core::{Array, CellError, CellRef, Value};
use serde_json::{Value as Json, json};

use super::Book;
use super::Result;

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
}

struct Asked {
    key: String,
    name: String,
    sheet: usize,
    at: CellRef,
    args: Vec<UserArg>,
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
        st.used = true;
        let k = key(call);
        if let Some(v) = st.kept.get(&k) {
            return Some(v.clone());
        }
        if !st
            .asked
            .iter()
            .chain(st.handed.values())
            .any(|a| a.key == k)
        {
            st.asked.push(Asked {
                key: k,
                name: call.name.to_string(),
                sheet: call.sheet,
                at: call.at,
                args: call.args.clone(),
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

    /// Forgets what the volatile calls returned (they are asked for again), and gives their cells.
    fn forget_volatile(&self) -> Vec<(usize, CellRef)> {
        let Ok(mut st) = self.state.lock() else {
            return Vec::new();
        };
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
        if self.manual || !(self.rebuild || !self.pending.is_empty()) {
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
        self.model
            .sheet(si)
            .and_then(|s| s.cell(at))
            .and_then(|c| c.formula.as_ref())
            .and_then(|f| f.expr_arc())
            .is_some_and(|e| calls_one(&e))
    }

    /// Notes whether a formula of the workbook calls the program's functions.
    pub(super) fn udf_scan(&mut self) {
        let Some(u) = &self.udfs else { return };
        let found = self.model.sheets.iter().enumerate().any(|(si, sh)| {
            sh.cells
                .iter()
                .any(|(at, c)| c.formula.is_some() && self.calls_udf(si, at))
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
        {
            let Ok(mut st) = u.state.lock() else {
                return Ok(());
            };
            if st.kept.len() > KEPT {
                st.kept.clear();
            }
            for r in results.as_array().map(Vec::as_slice).unwrap_or_default() {
                let id = r.get(0).and_then(Json::as_u64).unwrap_or(u64::MAX);
                let Some(a) = st.handed.remove(&id) else {
                    continue;
                };
                let v = result_value(r.get(1).unwrap_or(&Json::Null))?;
                st.kept.insert(a.key, v);
                if r.get(2).and_then(Json::as_bool) == Some(true) {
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
            if !self.manual {
                self.recalculate();
            }
            self.calc.cells_changed(&mut self.model, &cells);
        }
        Ok(())
    }
}
