//! The built-in functions (`intrinsics.rs`).

use super::*;

impl Checker<'_> {
    pub(super) fn intrinsic_call(
        &mut self,
        call: &Expr,
        intr: Intr,
        recv_expr: Option<&Expr>,
        recv: Option<&Type>,
        args: &[Expr],
        expect: Option<&Type>,
    ) -> Type {
        use Intr::*;
        let _ = expect;
        // The callback methods of a 2-D array take it a row (`T[]`) at a time; `filter` keeps
        // rows, so it gives the same 2-D type.
        let rows = recv.is_some_and(|t| t.dims() == 2) && (intr.row_wise() || intr == ArrPush);
        let elem = match recv.and_then(|t| t.elem().cloned()) {
            Some(t) if rows => Type::array(t),
            Some(t) => t,
            None => Type::Error,
        };
        let recv_ty = recv.cloned();
        let arr = || match &recv_ty {
            Some(t) if rows => t.clone(),
            _ => Type::array(elem.clone()),
        };
        if recv.is_some_and(|t| t.is_array()) && elem.has_struct() {
            // These go through run-time helpers that take the array as a Variant.
            if matches!(
                intr,
                ArrIndexOf | ArrIncludes | ArrJoin | ArrSort | ArrReverse
            ) {
                self.err(call.span, "E0393", ras_i18n::tr!("構造体の配列では `indexOf` / `includes` / `join` / `sort` / `reverse` を使えません。ループか `findIndex` などのコールバック付きメソッドを使ってください", "`indexOf` / `includes` / `join` / `sort` / `reverse` cannot be used on arrays of structs. Use a loop or a method with a callback such as `findIndex`."));
                for a in args {
                    self.expr(a, None);
                }
                return Type::Error;
            }
            if intr.takes_lambda() && args.first().is_some_and(|a| !is_lambda(a)) {
                self.err(args[0].span, "E0393", ras_i18n::tr!("構造体の配列のコールバックには、アロー関数を直接書いてください（変数に入れた関数は使えません）", "Write an arrow function directly as the callback of an array of structs (a function stored in a variable cannot be used)"));
            }
        }
        // Mutating array methods need an assignable receiver.
        if matches!(intr, ArrPush | ArrPop | ArrSort | ArrReverse | ArrClear) {
            if let Some(r) = recv_expr {
                self.mutable_array_receiver(r);
            }
        }
        match intr {
            ArrLength | ArrRows | ArrCols | StrLength | MapSize => Type::Int,
            CollToArray => {
                self.arg_count(call, args, 0, 0);
                arr()
            }
            ArrPush => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &elem);
                }
                Type::Void
            }
            ArrPop => {
                self.arg_count(call, args, 0, 0);
                elem
            }
            ArrMap => {
                if !self.arg_count(call, args, 1, 1) {
                    return Type::Error;
                }
                let r = self.lambda_arg(args, 0, vec![elem, Type::Int], None);
                if r == Type::Void {
                    self.err(
                        args[0].span,
                        "E0370",
                        ras_i18n::tr!(
                            "`map` のコールバックは値を返す必要があります",
                            "The callback of `map` must return a value"
                        ),
                    );
                    return Type::Error;
                }
                // An array a row gives a 2-D array; there are no arrays of more dimensions.
                if r.dims() == 2 {
                    self.err(
                        args[0].span,
                        "E0370",
                        ras_i18n::tr!(
                            "`map` のコールバックは 2 次元配列を返せません（結果が 3 次元になるため）",
                            "The callback of `map` cannot return a 2-D array (the result would have three dimensions)"
                        ),
                    );
                    return Type::Error;
                }
                Type::array(r)
            }
            ArrFilter => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem.clone(), Type::Int], Some(Type::Bool));
                }
                arr()
            }
            ArrForEach => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem, Type::Int], Some(Type::Void));
                }
                Type::Void
            }
            ArrReduce => {
                if !self.arg_count(call, args, 2, 2) {
                    return Type::Error;
                }
                let acc = self.value(&args[1], None);
                let acc = if acc == Type::Null { Type::Any } else { acc };
                self.lambda_arg(
                    args,
                    0,
                    vec![acc.clone(), elem, Type::Int],
                    Some(acc.clone()),
                );
                acc
            }
            ArrSome | ArrEvery => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem, Type::Int], Some(Type::Bool));
                }
                Type::Bool
            }
            ArrFind => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem.clone(), Type::Int], Some(Type::Bool));
                }
                elem
            }
            ArrFindIndex => {
                if self.arg_count(call, args, 1, 1) {
                    self.lambda_arg(args, 0, vec![elem, Type::Int], Some(Type::Bool));
                }
                Type::Int
            }
            ArrIndexOf => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &elem);
                    self.arg(args, 1, &Type::Int);
                }
                Type::Int
            }
            ArrIncludes => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &elem);
                }
                Type::Bool
            }
            ArrJoin => {
                if self.arg_count(call, args, 0, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                if !self.stringifiable(&elem) {
                    self.err(
                        call.span,
                        "E0381",
                        ras_i18n::tr!(
                            "`join` は数値・文字列などの配列にのみ使えます",
                            "`join` only works on arrays of numbers, strings and similar"
                        ),
                    );
                }
                Type::Str
            }
            ArrSlice => {
                if self.arg_count(call, args, 0, 2) {
                    self.arg(args, 0, &Type::Int);
                    self.arg(args, 1, &Type::Int);
                }
                arr()
            }
            ArrStep => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                    if let ExprKind::Int { value, .. } = &args[0].peel().kind {
                        if *value < 1 {
                            self.err(
                                args[0].span,
                                "E0386",
                                ras_i18n::tr!("`step` の間隔は 1 以上にしてください（逆順は `toReversed()`）", "The `step` interval must be 1 or more (for reverse order use `toReversed()`)"),
                            );
                        }
                    }
                }
                arr()
            }
            ArrToReversed => {
                self.arg_count(call, args, 0, 0);
                arr()
            }
            // Rows and columns swapped: the same type as the receiver (`T[][]`).
            ArrTranspose => {
                self.arg_count(call, args, 0, 0);
                Type::array(arr())
            }
            ArrSort => {
                if self.arg_count(call, args, 0, 1) && !args.is_empty() {
                    self.lambda_arg(
                        args,
                        0,
                        vec![elem.clone(), elem.clone()],
                        Some(Type::Double),
                    );
                } else if !self.satisfies(&elem, &Constraint::Comparable) {
                    self.err(call.span, "E0404", ras_i18n::tr!("この配列の要素は大小比較できません。`sort((a, b) => ...)` のように比較関数を渡してください", "The elements of this array cannot be ordered. Pass a comparison function, as in `sort((a, b) => ...)`."));
                }
                Type::Void
            }
            ArrReverse | ArrClear => {
                self.arg_count(call, args, 0, 0);
                Type::Void
            }
            ArrConcat => {
                if self.arg_count(call, args, 1, 1) {
                    let t = self.value(&args[0], Some(&arr()));
                    if t != arr() && !t.is_error() {
                        self.err(
                            args[0].span,
                            "E0301",
                            ras_i18n::tr!(
                                "`concat` には同じ要素型の配列を渡してください",
                                "Pass an array of the same element type to `concat`"
                            ),
                        );
                    }
                }
                arr()
            }
            // `s.trim(chars)`: the characters to remove instead of spaces (spec §15.4.1).
            StrTrim | StrTrimStart | StrTrimEnd => {
                if self.arg_count(call, args, 0, 1) && !args.is_empty() {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Str
            }
            StrUpper | StrLower | StrToString => {
                self.arg_count(call, args, 0, 0);
                Type::Str
            }
            StrSubstring | StrSlice | StrSubstr => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &Type::Int);
                    self.arg(args, 1, &Type::Int);
                }
                Type::Str
            }
            StrIndexOf | StrLastIndexOf => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &Type::Str);
                    self.arg(args, 1, &Type::Int);
                }
                Type::Int
            }
            StrIncludes | StrStartsWith | StrEndsWith => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Bool
            }
            StrPadStart | StrPadEnd => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &Type::Int);
                    self.arg(args, 1, &Type::Str);
                }
                Type::Str
            }
            StrRepeat => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Str
            }
            StrReplace | StrReplaceAll => {
                if self.arg_count(call, args, 2, 2) {
                    self.arg(args, 0, &Type::Str);
                    self.arg(args, 1, &Type::Str);
                }
                Type::Str
            }
            // `s.split(",")` or `s.split(/\s*,\s*/)` (spec §15.4.1).
            StrSplit => {
                if self.arg_count(call, args, 1, 1) {
                    let t = self.value(&args[0], Some(&Type::Str));
                    if !self.prog.is_regexp(&t) {
                        self.coerce(&args[0], &t, &Type::Str);
                    }
                }
                Type::array(Type::Str)
            }
            StrCharAt => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Str
            }
            StrCharCodeAt => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Int
            }
            NumToString | BoolToString | DateToString => {
                self.arg_count(call, args, 0, 0);
                Type::Str
            }
            NumToFixed => {
                if self.arg_count(call, args, 0, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Str
            }
            MapGet | MapHas | MapDelete => {
                let (k, v) = match recv {
                    Some(Type::Map(k, v)) => ((**k).clone(), (**v).clone()),
                    _ => (Type::Error, Type::Error),
                };
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &k);
                }
                match intr {
                    MapGet => v,
                    MapHas => Type::Bool,
                    _ => Type::Void,
                }
            }
            MapSet => {
                let (k, v) = match recv {
                    Some(Type::Map(k, v)) => ((**k).clone(), (**v).clone()),
                    _ => (Type::Error, Type::Error),
                };
                if self.arg_count(call, args, 2, 2) {
                    self.arg(args, 0, &k);
                    self.arg(args, 1, &v);
                }
                Type::Void
            }
            MapKeys | MapValues => {
                self.arg_count(call, args, 0, 0);
                match recv {
                    Some(Type::Map(k, v)) => Type::array(if intr == MapKeys {
                        (**k).clone()
                    } else {
                        (**v).clone()
                    }),
                    _ => Type::Error,
                }
            }
            MapClear => {
                self.arg_count(call, args, 0, 0);
                Type::Void
            }
            MathAbs => {
                if !self.arg_count(call, args, 1, 1) {
                    return Type::Error;
                }
                let t = self.value(&args[0], None);
                if !self.is_numeric(&t) {
                    self.err(
                        args[0].span,
                        "E0387",
                        ras_i18n::tr!("数値が必要です", "Expected a number"),
                    );
                    return Type::Error;
                }
                match t {
                    Type::Byte | Type::Short | Type::Enum(_) => Type::Int,
                    other => other,
                }
            }
            MathFloor | MathCeil | MathTrunc | MathSqrt | MathSin | MathCos | MathTan
            | MathAtan | MathLog | MathExp => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Double);
                }
                Type::Double
            }
            MathRound | MathBankersRound => {
                if self.arg_count(call, args, 1, 2) {
                    self.arg(args, 0, &Type::Double);
                    self.arg(args, 1, &Type::Int);
                }
                Type::Double
            }
            MathPow => {
                if self.arg_count(call, args, 2, 2) {
                    self.arg(args, 0, &Type::Double);
                    self.arg(args, 1, &Type::Double);
                }
                Type::Double
            }
            MathMin | MathMax => {
                if args.len() < 2 {
                    self.err(
                        call.span,
                        "E0402",
                        ras_i18n::tr!(
                            "2 つ以上の引数が必要です",
                            "At least two arguments are required"
                        ),
                    );
                    for a in args {
                        self.expr(a, None);
                    }
                    return Type::Error;
                }
                let mut ty: Option<Type> = None;
                for a in args {
                    let t = self.value(a, None);
                    if !self.is_numeric(&t) && !matches!(t, Type::Date) {
                        self.err(
                            a.span,
                            "E0387",
                            ras_i18n::tr!("数値が必要です", "Expected a number"),
                        );
                        continue;
                    }
                    ty = Some(match ty {
                        None => t,
                        Some(p) => match self.promote(&p, &t) {
                            Some(x) => x,
                            None => {
                                self.err(
                                    a.span,
                                    "E0395",
                                    ras_i18n::tr!("型の混在した比較には明示的な型変換（`as`）が必要です", "A comparison of mixed types needs an explicit conversion (`as`)"),
                                );
                                Type::Error
                            }
                        },
                    });
                }
                ty.unwrap_or(Type::Error)
            }
            MathRandom => {
                self.arg_count(call, args, 0, 0);
                Type::Double
            }
            MathSign => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Double);
                }
                Type::Int
            }
            MathPi => Type::Double,
            ParseInt => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Int
            }
            ParseFloat => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Double
            }
            ToStr => {
                if self.arg_count(call, args, 1, 1) {
                    let t = self.value(&args[0], None);
                    if !self.stringifiable(&t) {
                        self.err(
                            args[0].span,
                            "E0381",
                            ras_i18n::trf!(
                                "`{}` は文字列に変換できません",
                                "`{}` cannot be converted to a string",
                                self.show(&t)
                            ),
                        );
                    }
                }
                Type::Str
            }
            ConsoleLog => {
                for a in args {
                    let t = self.value(a, None);
                    if t.has_struct() {
                        self.err(
                            a.span,
                            "E0301",
                            ras_i18n::trf!(
                                "`{}` はそのまま出力できません。フィールドを個別に渡してください",
                                "`{}` cannot be output as is. Pass the fields one by one.",
                                self.show(&t)
                            ),
                        );
                    }
                }
                Type::Void
            }
            IsNullish => Type::Bool,
            // `dynamicArray()`: what VBA's `Dim a()` declares — an array without elements yet
            // (`isArray` is true, `uBound` raises error 9 until `redim`).
            DynamicArray => {
                self.arg_count(call, args, 0, 0);
                Type::Any
            }
            // `isAllocated(a)`: whether the array has elements to index (false for what
            // `dynamicArray()` gives and after `erase`): the `Not Not a` of VBA code.
            IsAllocated => {
                if self.arg_count(call, args, 1, 1) {
                    self.value(&args[0], None);
                }
                Type::Bool
            }
            // `letValue(x)`: what VBA's `v = x` stores — the default member of an object
            // (`v = ws.Range("A1")` is the value of the cell), `x` itself otherwise. Where the
            // type tells which, the take-over of a workbook's VBA writes that instead.
            LetValue => {
                if !self.arg_count(call, args, 1, 1) {
                    return Type::Any;
                }
                let arg = &args[0];
                let t = self.value(arg, None);
                if let Some(member) = self.default_value_member(&t) {
                    let fixed = format!("{}.{member}", self.source_operand(arg));
                    self.repair(call.span, "letValue", fixed);
                    return Type::Any;
                }
                let object = t.is_object() || t.is_dynamic() || t.union_members().is_some();
                if !object {
                    let fixed = self.source(arg.span);
                    self.repair(call.span, "letValue", fixed);
                    return t;
                }
                Type::Any
            }
            // `like(text, pattern)`: VBA's `text Like pattern` (spec §13.3).
            Like => {
                if self.arg_count(call, args, 2, 2) {
                    self.arg(args, 0, &Type::Str);
                    self.arg(args, 1, &Type::Str);
                }
                Type::Bool
            }
            FastMode => {
                if self.arg_count(call, args, 0, 1) {
                    if let Some(a) = args.first() {
                        match &a.kind {
                            ExprKind::Object(props) => {
                                for p in props {
                                    let known = matches!(p.key.text.as_str(), "screen" | "events" | "calc" | "alerts" | "statusBar" | "cursor" | "interactive");
                                    if !known {
                                        self.err(p.key.span, "E0410", ras_i18n::trf!("`fastMode` に `{}` というオプションはありません（screen / events / calc / alerts / statusBar / cursor / interactive）", "`fastMode` has no option `{}` (screen / events / calc / alerts / statusBar / cursor / interactive)", p.key.text));
                                    }
                                    if !matches!(p.value.kind, ExprKind::Bool(_)) {
                                        self.err(p.value.span, "E0410", ras_i18n::tr!("`fastMode` のオプションには `true` か `false` を直接書いてください", "Write `true` or `false` directly for `fastMode` options"));
                                    }
                                }
                            }
                            _ => self.err(a.span, "E0410", ras_i18n::tr!("`fastMode({ calc: false })` のようにオブジェクトリテラルで指定してください", "Pass an object literal, as in `fastMode({ calc: false })`")),
                        }
                    }
                }
                Type::Int
            }
            SuspendScreen | ResumeScreen | SuspendEvents | ResumeEvents | SuspendCalc
            | ResumeCalc | SuspendAlerts | ResumeAlerts | SuspendAll | ResumeAll | YieldNow => {
                self.arg_count(call, args, 0, 0);
                Type::Void
            }
            VbaEnd => {
                if !self.prog.config.target.vba_run {
                    self.err(call.span, "E0201", ras_i18n::tr!("`vbaEnd()` は、ブックの VBA をそのまま動かすとき（`ras run --vba`）だけ使えます", "`vbaEnd()` is only there when the VBA of a workbook runs as it is (`ras run --vba`)"));
                }
                self.arg_count(call, args, 0, 0);
                Type::Void
            }
            VbaTerminate => {
                if !self.prog.config.target.vba_run {
                    self.err(call.span, "E0201", ras_i18n::tr!("`vbaTerminate()` は、ブックの VBA をそのまま動かすとき（`ras run --vba`）だけ使えます", "`vbaTerminate()` is only there when the VBA of a workbook runs as it is (`ras run --vba`)"));
                }
                if self.arg_count(call, args, 1, 2) {
                    for a in args {
                        self.value(a, None);
                    }
                }
                Type::Any
            }
            Status => {
                if self.arg_count(call, args, 0, 1) {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Void
            }
            RibbonUI => {
                self.arg_count(call, args, 0, 0);
                self.prog
                    .classes
                    .iter()
                    .position(|c| c.name == "IRibbonUI")
                    .map_or(Type::Object, |c| Type::Class(c, Vec::new()))
            }
            Sleep => {
                if self.arg_count(call, args, 1, 1) {
                    self.arg(args, 0, &Type::Int);
                }
                Type::Void
            }
            // `console.time(label = "default")` / `timeLog` / `timeEnd` (spec §15.4.5).
            ConsoleTime | ConsoleTimeLog | ConsoleTimeEnd => {
                if self.arg_count(call, args, 0, 1) && !args.is_empty() {
                    self.arg(args, 0, &Type::Str);
                }
                Type::Void
            }
            WaitUntil => {
                if self.arg_count(call, args, 1, 2) {
                    self.lambda_arg(args, 0, vec![], Some(Type::Bool));
                    self.arg(args, 1, &Type::Int);
                }
                Type::Bool
            }
            PlatformIs64 | PlatformIsVba7 => Type::Bool,
            EventOn => self.event_on(call, recv, args),
            FormShowModal => self.form_show_modal(call, recv, args),
            FormClose => self.form_close(call, recv_expr, recv, args),
            FileOpen | FileClose | FileReset | FilePrint | FilePrintLine | FileWrite
            | FileWriteLine | FileInput | FileLineInput | FileInputString | FileGet | FilePut
            | FileSeek | FileLock | FileUnlock | FileWidth | FileRename => {
                self.file_io_call(call, intr, args)
            }
            Redim | RedimPreserve | Erase => self.redim_call(call, intr, args),
            // Cell values may be error values (spec §2.6.6).
            RangeToArray | SheetUsedTable => {
                self.arg_count(call, args, 0, 0);
                Type::array(Type::array(Type::CellValue))
            }
            RangeToColumn | RangeToRow => {
                self.arg_count(call, args, 0, 0);
                Type::array(Type::CellValue)
            }
            // `range.extend(up, down, left, right)`: the rows and columns added on each side
            // (spec §9.4). Omitted (`undefined`) arguments are 0.
            SheetRange => recv.cloned().unwrap_or(Type::Error),
            // `range.lastCell`: the bottom-right cell (spec §9.4.3).
            RangeLastCell => recv.cloned().unwrap_or(Type::Error),
            RangeExtend => {
                if self.arg_count(call, args, 0, 4) {
                    for a in args {
                        if !matches!(a.kind, ExprKind::Undefined) {
                            self.arg(std::slice::from_ref(a), 0, &Type::Int);
                        }
                    }
                }
                recv.cloned().unwrap_or(Type::Error)
            }
            RangeFromArray => {
                if self.arg_count(call, args, 1, 1) {
                    let t = self.value(&args[0], None);
                    if !matches!(
                        t,
                        Type::Array(_) | Type::Any | Type::CellValue | Type::Error
                    ) {
                        self.err(
                            args[0].span,
                            "E0301",
                            ras_i18n::tr!(
                                "`fromArray` には配列を渡してください",
                                "Pass an array to `fromArray`"
                            ),
                        );
                    }
                }
                Type::Void
            }
            ExcelMatch => {
                if self.arg_count(call, args, 2, 3) {
                    self.value(&args[0], None);
                    self.value(&args[1], None);
                    self.arg(args, 2, &Type::Int);
                }
                Type::Any
            }
            // `Excel.errorToNull(v)`: the value with error values (#N/A ...) as null (spec §13.3).
            ExcelErrorToNull => {
                if !self.arg_count(call, args, 1, 1) {
                    return Type::Any;
                }
                match self.value(&args[0], None) {
                    Type::Null | Type::Error => Type::Any,
                    t => t.without_cell_errors(),
                }
            }
        }
    }

    /// `a[r]` (or `a[^r]`) of a 2-D array: a copy of the row (spec §4.5).
    pub(super) fn is_row_of_2d(&mut self, e: &Expr) -> bool {
        match &e.peel().kind {
            ExprKind::Index { object, index } => {
                !matches!(index.kind, ExprKind::Range { .. } | ExprKind::Subscripts(_))
                    && self.info().ty(object.id).dims() == 2
            }
            _ => false,
        }
    }

    pub(super) fn mutable_array_receiver(&mut self, recv: &Expr) {
        let inner = recv.peel();
        if self.is_row_of_2d(inner) {
            self.err(recv.span, "E0321", ras_i18n::tr!("2次元配列の行（`a[行]`）は写しなので、`push` などのメソッドで書き換えても元の配列は変わりません。`a[行][列]` に要素ごとに代入してください", "A row of a 2-D array (`a[row]`) is a copy, so modifying it with a method such as `push` does not change the array. Assign to the elements with `a[row][column]`."));
            return;
        }
        if let ExprKind::Name(id) = &inner.kind {
            if let Some((l, crossed)) = self.lookup_local(&id.text) {
                if !crossed.is_empty() {
                    self.err(
                        recv.span,
                        "E0322",
                        ras_i18n::trf!(
                            "アロー関数の中から外側の配列 `{}` は書き換えられません",
                            "The outer array `{}` cannot be modified from inside an arrow function",
                            id.text
                        ),
                    );
                }
                let _ = l;
            }
            if let Some(Res::Global(v)) = self.info().res.get(&inner.id).cloned() {
                self.prog.vars[v].reassigned = true;
            }
        } else if !matches!(
            inner.kind,
            ExprKind::Member { .. } | ExprKind::This | ExprKind::Index { .. } | ExprKind::Error
        ) {
            self.err(
                recv.span,
                "E0325",
                ras_i18n::tr!(
                    "配列を書き換えるメソッドは、変数かフィールドに対して呼んでください",
                    "Call methods that modify an array on a variable or a field"
                ),
            );
        }
    }

    // ------------------------------------------------------------------ lints (spec §6)
}
