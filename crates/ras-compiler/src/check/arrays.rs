//! Arrays of several dimensions, `ReDim`, and the file I/O statements.

use super::*;

impl Checker<'_> {
    /// `v[i, j]`: the element of a VBA array of several dimensions held in an `any`
    /// (spec §4.6). The subscripts are passed as written (the bounds are the array's own).
    pub(super) fn subscripts_index(
        &mut self,
        e: &Expr,
        ot: &Type,
        index: &Expr,
        subs: &[Expr],
    ) -> Type {
        for x in subs {
            let it = self.value(x, None);
            self.warn_cell_value(x, &it, ras_i18n::tr!("添字に使う", "using it as an index"));
        }
        if let Some(t) = self.info().expr_types.get_mut(index.id as usize) {
            *t = Type::Any;
        }
        match ot {
            Type::Any | Type::Object => Type::Any,
            // The elements of a cell value (a 2-D array) may be error values.
            Type::CellValue => Type::CellValue,
            Type::Error => Type::Error,
            other => {
                let shown = self.show(other);
                let hint = match other {
                    Type::Array(el) if matches!(**el, Type::Array(_)) => {
                        ras_i18n::tr!(
                            "。2 次元配列の要素は `a[r][c]` と書きます",
                            "; write an element of a 2-D array as `a[r][c]`"
                        )
                    }
                    _ => "",
                };
                self.err(
                    e.span,
                    "E0417",
                    ras_i18n::trf!("複数の添字（`v[i, j]`）は `any` の値（VBA の多次元配列）にだけ使えます（`{shown}` には使えません{hint}）", "Multiple indexes (`v[i, j]`) are only allowed on `any` values (VBA multi-dimensional arrays), not on `{shown}`{hint}"),
                );
                Type::Error
            }
        }
    }

    /// `redim(a, lo, hi, …)` / `redimPreserve(a, lo, hi, …)` / `erase(a)`: VBA's `ReDim` /
    /// `ReDim Preserve` / `Erase` on an array held in an `any` variable (spec §4.6).
    pub(super) fn redim_call(&mut self, call: &Expr, intr: Intr, args: &[Expr]) -> Type {
        let name = match intr {
            Intr::Redim => "redim",
            Intr::RedimPreserve => "redimPreserve",
            _ => "erase",
        };
        let Some(target) = args.first() else {
            self.err(
                call.span,
                "E0418",
                ras_i18n::trf!("`{name}` の 1 番目の引数には、`any` の変数（ローカル変数・引数・モジュール変数・クラスのフィールド）を書いてください", "The first argument of `{name}` must be an `any` variable (a local variable, argument, module variable or class field)"),
            );
            return Type::Void;
        };
        let inner = target.peel();
        // (Only a variable is checked as an assignment target: one error for anything else.)
        let t = match &inner.kind {
            ExprKind::Name(_) | ExprKind::Member { .. } | ExprKind::Error => {
                self.lvalue(target, false)
            }
            _ => self.value(target, None),
        };
        let is_var = match &inner.kind {
            ExprKind::Name(_) => matches!(
                self.info().res.get(&inner.id),
                Some(Res::Local(_) | Res::Global(_))
            ),
            ExprKind::Member { .. } => match self.info().res.get(&inner.id).cloned() {
                Some(Res::Field(c, _)) => self.prog.classes[c].kind != ClassKind::Host,
                Some(Res::Global(_)) => true,
                _ => false,
            },
            ExprKind::Error => true,
            _ => false,
        };
        // A typed array (`int[]`, `string[][]`) takes the bounds VBA code gives it too: it is
        // VBA's `Dim a() As Long`. (Its `length`, `push` and `for...of` count from 0: an array
        // with other bounds is read with `lBound` / `uBound`.)
        if t.is_array() {
            let dims = t.dims();
            if !is_var {
                self.err(
                    target.span,
                    "E0418",
                    ras_i18n::trf!("`{name}` の 1 番目の引数には、変数（ローカル変数・引数・モジュール変数・クラスのフィールド）を書いてください", "The first argument of `{name}` must be a variable (a local variable, argument, module variable or class field)"),
                );
            } else if intr != Intr::Erase && args.len() > 1 && (args.len() - 1) != dims * 2 {
                self.err(
                    call.span,
                    "E0418",
                    ras_i18n::trf!("`{}` は {dims} 次元の配列です。添字の範囲を {dims} 次元ぶん（下限と上限の 2 つずつ）書いてください", "`{}` is a {dims}-dimensional array. Give index bounds for all {dims} dimensions (a lower and an upper bound for each).", self.show(&t)),
                );
            }
        } else if !is_var {
            self.err(
                target.span,
                "E0418",
                ras_i18n::trf!("`{name}` の 1 番目の引数には、`any` の変数（ローカル変数・引数・モジュール変数・クラスのフィールド）を書いてください", "The first argument of `{name}` must be an `any` variable (a local variable, argument, module variable or class field)"),
            );
        } else if !matches!(t, Type::Any | Type::Error) {
            self.err(
                target.span,
                "E0418",
                ras_i18n::trf!("`{name}` は `any` の変数（VBA の `Variant` に入れた配列）にだけ使えます（`{}` には使えません）", "`{name}` only works on `any` variables (arrays stored in a VBA `Variant`), not on `{}`", self.show(&t)),
            );
        }
        let bounds = &args[1..];
        if intr == Intr::Erase {
            if !bounds.is_empty() {
                self.arg_count(call, args, 1, 1);
            }
            return Type::Void;
        }
        for i in 0..bounds.len() {
            self.arg(bounds, i, &Type::Int);
        }
        if bounds.is_empty() || bounds.len() % 2 != 0 {
            self.err(
                call.span,
                "E0418",
                ras_i18n::trf!("`{name}` の添字の範囲は、次元ごとに下限と上限の 2 つずつ書いてください（`{name}(a, 1, n)` は `ReDim a(1 To n)`、`{name}(a, 1, rows, 0, cols - 1)` は 2 次元）", "Give the index bounds of `{name}` as a lower and an upper bound for each dimension (`{name}(a, 1, n)` is `ReDim a(1 To n)`; `{name}(a, 1, rows, 0, cols - 1)` is 2-D)"),
            );
        } else if bounds.len() > 120 {
            self.err(
                call.span,
                "E0418",
                ras_i18n::trf!(
                    "`{name}` の次元は 60 までです",
                    "`{name}` supports at most 60 dimensions"
                ),
            );
        }
        Type::Void
    }

    /// The statements of the files opened by number (`fileOpen`, `printLine` …; spec §15.3.2).
    pub(super) fn file_io_call(&mut self, call: &Expr, intr: Intr, args: &[Expr]) -> Type {
        use Intr::*;
        let (min, max) = match intr {
            FileOpen => (3, 6),
            FileClose => (0, usize::MAX),
            FileReset => (0, 0),
            FilePrint | FilePrintLine | FileWrite | FileWriteLine => (1, usize::MAX),
            FileInput => (2, usize::MAX),
            FileLineInput => (1, 1),
            FileInputString | FileWidth | FileRename => (2, 2),
            FileGet | FilePut => (2, 3),
            FileSeek => (1, 2),
            FileLock | FileUnlock => (1, 3),
            _ => (0, usize::MAX),
        };
        if !self.arg_count(call, args, min, max) {
            return match intr {
                FileLineInput | FileInputString => Type::Str,
                FileSeek if args.len() == 1 => Type::Int,
                _ => Type::Void,
            };
        }
        let name = intrinsics::GLOBAL_FNS
            .iter()
            .find(|(_, i)| *i == intr)
            .map_or("", |(n, _)| n);
        match intr {
            FileOpen => {
                self.arg(args, 0, &Type::Int);
                self.arg(args, 1, &Type::Str);
                self.file_const(
                    args,
                    2,
                    "OpenMode",
                    ras_i18n::tr!("モード", "mode"),
                    "forInput / forOutput / forAppend / forBinary / forRandom",
                );
                self.file_const(
                    args,
                    3,
                    "OpenAccess",
                    ras_i18n::tr!("アクセス", "access"),
                    "accessRead / accessWrite / accessReadWrite / accessDefault",
                );
                self.file_const(
                    args,
                    4,
                    "OpenShare",
                    ras_i18n::tr!("ロック", "lock"),
                    "lockShared / lockRead / lockWrite / lockReadWrite / lockDefault",
                );
                self.arg(args, 5, &Type::Int);
                Type::Void
            }
            FileClose | FileLock | FileUnlock | FileWidth | FileLineInput | FileInputString => {
                for i in 0..args.len() {
                    self.arg(args, i, &Type::Int);
                }
                match intr {
                    FileLineInput | FileInputString => Type::Str,
                    _ => Type::Void,
                }
            }
            FileReset => Type::Void,
            FileRename => {
                self.arg(args, 0, &Type::Str);
                self.arg(args, 1, &Type::Str);
                Type::Void
            }
            FileSeek => {
                self.arg(args, 0, &Type::Int);
                if args.len() == 2 {
                    self.arg(args, 1, &Type::Int);
                    Type::Void
                } else {
                    Type::Int
                }
            }
            FilePrint | FilePrintLine | FileWrite | FileWriteLine => {
                self.arg(args, 0, &Type::Int);
                for a in &args[1..] {
                    let t = self.value(a, None);
                    if !self.stringifiable(&t) {
                        self.err(
                            a.span,
                            "E0381",
                            ras_i18n::trf!("`{name}` に `{}` の値は書き込めません（数値・文字列・真偽値・日付を渡してください）", "`{name}` cannot write a `{}` value (pass a number, string, boolean or date)", self.show(&t)),
                        );
                    }
                }
                Type::Void
            }
            FileInput => {
                self.arg(args, 0, &Type::Int);
                for a in &args[1..] {
                    let t = self.value(a, None);
                    if self.stringifiable(&t) {
                        self.byref_arg(
                            a,
                            &t,
                            &t,
                            ras_i18n::tr!("`input` の読み込み先", "the target of `input`"),
                        );
                    } else {
                        self.err(
                            a.span,
                            "E0381",
                            ras_i18n::trf!("`input` で `{}` の変数には読み込めません（数値・文字列・真偽値・日付の変数を渡してください）", "`input` cannot read into a `{}` variable (pass a number, string, boolean or date variable)", self.show(&t)),
                        );
                    }
                }
                Type::Void
            }
            FileGet | FilePut => {
                self.arg(args, 0, &Type::Int);
                let a = &args[1];
                let t = self.value(a, None);
                let elem = match &t {
                    Type::Array(e) => (**e).clone(),
                    other => other.clone(),
                };
                let ok = !matches!(elem, Type::Array(_) | Type::Any | Type::CellValue)
                    && self.stringifiable(&elem)
                    && elem.union_members().is_none()
                    || t.is_error();
                if !ok {
                    self.err(
                        a.span,
                        "E0381",
                        ras_i18n::trf!("`{name}` で `{}` は読み書きできません（数値・文字列・真偽値・日付の変数か、その 1 次元配列を渡してください）", "`{name}` cannot read or write `{}` (pass a number, string, boolean or date variable, or a one-dimensional array of them)", self.show(&t)),
                    );
                } else if intr == FileGet && !t.is_array() {
                    self.byref_arg(
                        a,
                        &t,
                        &t,
                        ras_i18n::tr!("`fileGet` の読み込み先", "the target of `fileGet`"),
                    );
                } else if intr == FileGet {
                    // An array is filled in place (as many elements as it has).
                    self.lvalue_array(a);
                }
                self.arg(args, 2, &Type::Int);
                Type::Void
            }
            _ => Type::Void,
        }
    }

    /// The array `fileGet` fills: a variable, field or element, not an expression.
    pub(super) fn lvalue_array(&mut self, a: &Expr) {
        let inner = a.peel();
        let ok = match &inner.kind {
            ExprKind::Name(_) => matches!(
                self.info().res.get(&inner.id),
                Some(Res::Local(_) | Res::Global(_))
            ),
            ExprKind::Member { .. } => matches!(
                self.info().res.get(&inner.id),
                Some(Res::Field(..) | Res::Dynamic | Res::Global(_))
            ),
            ExprKind::Index { .. } | ExprKind::Error => true,
            _ => false,
        };
        if !ok {
            self.err(
                a.span,
                "E0406",
                ras_i18n::tr!(
                    "`fileGet` の読み込み先にはリテラルや式ではなく変数を渡してください",
                    "Pass a variable, not a literal or an expression, as the target of `fileGet`"
                ),
            );
        }
    }

    /// An argument of `fileOpen` that becomes a keyword of VBA's `Open`: a constant of `FileIO.<enum_name>`.
    pub(super) fn file_const(
        &mut self,
        args: &[Expr],
        i: usize,
        enum_name: &str,
        what: &str,
        names: &str,
    ) {
        let Some(a) = args.get(i) else { return };
        let t = self.value(a, None);
        if t.is_error() {
            return;
        }
        let inner = a.peel();
        let ok = match self.info().res.get(&inner.id).cloned() {
            Some(Res::EnumMember(en, _)) => self.prog.enums[en].name == enum_name,
            _ => false,
        };
        if !ok {
            self.err(
                a.span,
                "E0416",
                ras_i18n::trf!("`fileOpen` の{what}には定数（{names}）を直接書いてください（VBA の `Open` 文のキーワードになるため、変数や式は渡せません）", "Write a constant ({names}) directly as the {what} of `fileOpen` (it becomes a keyword of VBA's `Open` statement, so variables and expressions cannot be passed)"),
            );
        }
    }
}
