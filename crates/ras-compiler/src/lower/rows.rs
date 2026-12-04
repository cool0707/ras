//! The rows of a 2-D array (`T[][]`, spec §4.5): reading a row (`m[i]`), adding one
//! (`m.push(row)`). A 2-D array is a VBA array of two dimensions, so a row is copied cell by
//! cell, and adding one copies the array (`ReDim Preserve` can only change the columns).

use super::fusion::row_elem;
use super::Lowerer;
use crate::model::*;
use crate::vba::*;

impl<'p> Lowerer<'p> {
    /// `m[i]`: a copy of row `i` of the 2-D array `src` (of type `ty`) in a new temporary.
    /// A row outside the array is error 9, as an element would be.
    pub(crate) fn row_of(&mut self, src: &VExpr, ty: &Type, i: VExpr) -> VExpr {
        let i = match i {
            VExpr::Name(n) => n,
            other => {
                let t = self.temp(&Type::Int);
                self.emit(assign(name(t.clone()), other));
                t
            }
        };
        self.emit(if_then(
            bin(
                "Or",
                bin("<", name(i.clone()), long(0)),
                bin(">=", name(i.clone()), call("RAS_Len", vec![src.clone()])),
            ),
            vec![VStmt::Call {
                target: name("Err").member("Raise"),
                args: vec![long(9)],
            }],
        ));
        let row = VExpr::Name(self.temp(&row_elem(ty)));
        let cols = VExpr::Name(self.temp(&Type::Int));
        self.emit(assign(cols.clone(), call("RAS_Len2", vec![src.clone()])));
        self.copy_row(src, ty, &i, &row, &cols);
        row
    }

    /// Copies the cells `(0..n, 0..w)` of the 2-D array `src` into `dst`.
    fn copy_cells(&mut self, dst: &VExpr, src: &VExpr, inner: &Type, n: VExpr, w: VExpr) {
        let i = self.declare_raw("ras_i", "Long", false);
        let j = self.declare_raw("ras_j", "Long", false);
        let at = vec![name(i.clone()), name(j.clone())];
        let (cell, _) = self.capture(|lw| {
            lw.store(
                &dst.clone().index(at.clone()),
                inner,
                src.clone().index(at.clone()),
                inner,
            )
        });
        self.emit(VStmt::For {
            var: i,
            from: long(0),
            to: n.plus(-1),
            step: None,
            body: vec![VStmt::For {
                var: j,
                from: long(0),
                to: w.plus(-1),
                step: None,
                body: cell,
            }],
        });
    }

    /// `m.push(row)` on the 2-D array `arr` (of type `ty`): the row goes after the last one.
    /// A longer row widens the array, a shorter one leaves its last cells at the zero value
    /// (as a 2-D array built by `map` does); with no column at all nothing is added.
    ///
    /// `caps` is the length and capacity (in rows) of an array a loop pushes to: the array then
    /// grows by doubling, and `trim_rows` cuts it to its length after the loop.
    pub(crate) fn push_row(
        &mut self,
        arr: &VExpr,
        ty: &Type,
        row: VExpr,
        caps: Option<(String, String)>,
    ) {
        let inner = ty.elem().cloned().unwrap_or(Type::Any);
        let row_ty = row_elem(ty);
        let row = self.spill(row, &row_ty);
        let n = VExpr::Name(self.temp(&Type::Int));
        let w = VExpr::Name(self.temp(&Type::Int));
        let k = VExpr::Name(self.temp(&Type::Int));
        let c = VExpr::Name(self.temp(&Type::Int));
        let len = match &caps {
            Some((len, _)) => name(len.clone()),
            None => call("RAS_Len", vec![arr.clone()]),
        };
        self.emit(assign(n.clone(), len));
        self.emit(assign(w.clone(), call("RAS_Len2", vec![arr.clone()])));
        self.emit(assign(k.clone(), call("RAS_Len", vec![row.clone()])));
        self.emit(if_else(
            bin(">", k.clone(), w.clone()),
            vec![assign(c.clone(), k.clone())],
            vec![assign(c.clone(), w.clone())],
        ));
        let t = VExpr::Name(self.temp(ty));
        let (grow, _) = self.capture(|lw| {
            let rows = match &caps {
                Some((_, cap)) => {
                    lw.emit(if_then(
                        bin(">=", n.clone(), name(cap.clone())),
                        vec![assign(
                            name(cap.clone()),
                            bin("+", bin("*", name(cap.clone()), long(2)), long(8)),
                        )],
                    ));
                    name(cap.clone())
                }
                None => n.clone().plus(1),
            };
            lw.emit(VStmt::ReDim {
                preserve: false,
                target: t.clone(),
                dims: vec![(long(0), rows.plus(-1)), (long(0), c.clone().plus(-1))],
            });
            lw.copy_cells(&t, arr, &inner, n.clone(), w.clone());
            lw.emit(assign(arr.clone(), t.clone()));
        });
        let grow = match &caps {
            Some((_, cap)) => vec![if_then(
                bin(
                    "Or",
                    bin(">=", n.clone(), name(cap.clone())),
                    bin(">", k.clone(), w.clone()),
                ),
                grow,
            )],
            None => grow,
        };
        let j = self.declare_raw("ras_j", "Long", false);
        let (cell, _) = self.capture(|lw| {
            lw.store(
                &arr.clone().index(vec![n.clone(), name(j.clone())]),
                &inner,
                row.clone().index(vec![name(j.clone())]),
                &inner,
            )
        });
        let mut body = grow;
        body.push(VStmt::For {
            var: j,
            from: long(0),
            to: k.clone().plus(-1),
            step: None,
            body: cell,
        });
        if let Some((len, _)) = &caps {
            body.push(assign(name(len.clone()), n.clone().plus(1)));
        }
        self.emit(if_then(bin(">", c, long(0)), body));
    }

    /// After a loop that pushed rows to `arr` with doubling capacity: cut it to `len` rows.
    pub(crate) fn trim_rows(&mut self, arr: &VExpr, ty: &Type, len: &str, cap: &str) {
        let inner = ty.elem().cloned().unwrap_or(Type::Any);
        let (clear, _) = self.capture(|lw| lw.clear_array(arr, ty));
        let (cut, _) = self.capture(|lw| {
            let t = VExpr::Name(lw.temp(ty));
            let w = VExpr::Name(lw.temp(&Type::Int));
            lw.emit(assign(w.clone(), call("RAS_Len2", vec![arr.clone()])));
            lw.emit(VStmt::ReDim {
                preserve: false,
                target: t.clone(),
                dims: vec![(long(0), name(len).plus(-1)), (long(0), w.clone().plus(-1))],
            });
            lw.copy_cells(&t, arr, &inner, name(len), w);
            lw.emit(assign(arr.clone(), t));
        });
        self.emit(VStmt::If {
            cond: bin("=", name(len), long(0)),
            then: clear,
            elifs: vec![(bin("<", name(len), name(cap)), cut)],
            els: vec![],
        });
    }
}
