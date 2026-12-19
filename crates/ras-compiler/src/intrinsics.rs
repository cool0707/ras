//! Built-in members and functions implemented directly by the compiler
//! (array / string / Map methods, `Math`, application-state API …).

use crate::model::{ClassKind, Program, Type};

use Intr::*;

macro_rules! intrinsics {
    ($($name:ident),* $(,)?) => {
        #[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
        pub enum Intr { $($name),* }
    };
}

intrinsics! {
    // arrays
    ArrLength, ArrRows, ArrCols, ArrTranspose, ArrPush, ArrPop, ArrMap, ArrFilter, ArrForEach, ArrReduce, ArrSome, ArrEvery,
    ArrFind, ArrFindIndex, ArrIndexOf, ArrIncludes, ArrJoin, ArrSlice, ArrStep, ArrToReversed, ArrSort, ArrReverse, ArrConcat, ArrClear,
    // host collections (spec §4.4)
    CollToArray,
    // strings
    StrLength, StrTrim, StrTrimStart, StrTrimEnd, StrUpper, StrLower, StrSubstring, StrSubstr, StrSlice,
    StrIndexOf, StrLastIndexOf, StrIncludes, StrStartsWith, StrEndsWith, StrPadStart, StrPadEnd, StrRepeat,
    StrReplace, StrReplaceAll, StrSplit, StrCharAt, StrCharCodeAt, StrToString,
    // numbers / any
    NumToString, NumToFixed, BoolToString, DateToString,
    // Map<K, V>
    MapGet, MapSet, MapHas, MapDelete, MapSize, MapKeys, MapValues, MapClear,
    // Math
    MathAbs, MathFloor, MathCeil, MathRound, MathBankersRound, MathTrunc, MathSqrt, MathPow, MathMin, MathMax,
    MathSin, MathCos, MathTan, MathAtan, MathLog, MathExp, MathRandom, MathSign, MathPi,
    // conversion / misc globals
    ParseInt, ParseFloat, ToStr, ConsoleLog, ConsoleTime, ConsoleTimeLog, ConsoleTimeEnd, IsNullish, Like, LetValue, DynamicArray, IsAllocated,
    // application state (spec §10)
    FastMode, SuspendScreen, ResumeScreen, SuspendEvents, ResumeEvents, SuspendCalc, ResumeCalc,
    SuspendAlerts, ResumeAlerts, SuspendAll, ResumeAll, Status, Sleep, WaitUntil, YieldNow,
    // VBA's `End`, in the VBA of a workbook run as it is (`target.vba-run`, spec §14.10.12)
    VbaEnd, VbaTerminate,
    // the ribbon of the workbook (spec §12.5)
    RibbonUI,
    // platform
    PlatformIs64, PlatformIsVba7,
    // Range helpers (spec §9.4)
    FormShowModal, FormClose, RangeToArray, RangeFromArray, RangeToColumn, RangeToRow, RangeExtend, RangeLastCell, SheetRange, SheetUsedTable, ExcelMatch,
    ExcelErrorToNull,
    // event handlers attached at run time (spec §12.2.3)
    EventOn,
    // statements of the files opened by number (spec §15.3.2)
    FileOpen, FileClose, FileReset, FilePrint, FilePrintLine, FileWrite, FileWriteLine, FileInput,
    FileLineInput, FileInputString, FileGet, FilePut, FileSeek, FileLock, FileUnlock, FileWidth,
    FileRename,
    // VBA arrays held in an `any` (spec §4.6)
    Redim, RedimPreserve, Erase,
}

/// The members of one receiver: the name each is written with, and what it is. The checker
/// looks a name up in it ([`member`]) and completion lists its names ([`names`]), so a name
/// the checker takes is one completion offers.
pub type Members = &'static [(&'static str, Intr)];

/// The member `name` of `table`.
pub fn member(table: Members, name: &str) -> Option<Intr> {
    table.iter().find(|(n, _)| *n == name).map(|&(_, i)| i)
}

/// The names of `table`, in its order.
pub fn names(table: Members) -> impl Iterator<Item = &'static str> {
    table.iter().map(|&(n, _)| n)
}

/// The members of an array of one dimension.
pub const ARRAY_MEMBERS: Members = &[
    ("length", ArrLength),
    ("push", ArrPush),
    ("pop", ArrPop),
    ("map", ArrMap),
    ("filter", ArrFilter),
    ("forEach", ArrForEach),
    ("reduce", ArrReduce),
    ("some", ArrSome),
    ("every", ArrEvery),
    ("find", ArrFind),
    ("findIndex", ArrFindIndex),
    ("indexOf", ArrIndexOf),
    ("includes", ArrIncludes),
    ("join", ArrJoin),
    ("slice", ArrSlice),
    ("step", ArrStep),
    ("toReversed", ArrToReversed),
    ("sort", ArrSort),
    ("reverse", ArrReverse),
    ("concat", ArrConcat),
    ("clear", ArrClear),
];

/// The members of an array of two dimensions (spec §4.5).
pub const ARRAY2_MEMBERS: Members = &[
    ("length", ArrRows),
    ("rows", ArrRows),
    ("cols", ArrCols),
    ("transpose", ArrTranspose),
    // Adds a row.
    ("push", ArrPush),
    // A row at a time.
    ("map", ArrMap),
    ("filter", ArrFilter),
    ("forEach", ArrForEach),
    ("reduce", ArrReduce),
    ("some", ArrSome),
    ("every", ArrEvery),
    ("find", ArrFind),
    ("findIndex", ArrFindIndex),
];

pub fn array_member(name: &str, dims: usize) -> Option<Intr> {
    member(array_members(dims), name)
}

/// The members of an array of `dims` dimensions.
pub fn array_members(dims: usize) -> Members {
    if dims == 2 {
        ARRAY2_MEMBERS
    } else {
        ARRAY_MEMBERS
    }
}

/// Array-style members of a host collection (`worksheets.filter(...)`, spec §4.4).
/// The collection is enumerated once, in order; the result of `map` / `filter` is an array.
pub const COLLECTION_MEMBERS: Members = &[
    ("map", ArrMap),
    ("filter", ArrFilter),
    ("forEach", ArrForEach),
    ("reduce", ArrReduce),
    ("some", ArrSome),
    ("every", ArrEvery),
    ("find", ArrFind),
    ("findIndex", ArrFindIndex),
    ("toArray", CollToArray),
];

pub fn collection_member(name: &str) -> Option<Intr> {
    member(COLLECTION_MEMBERS, name)
}

/// The members of a string (`trimLeft`, `padLeft` …: the other spellings of the same).
pub const STRING_MEMBERS: Members = &[
    ("length", StrLength),
    ("trim", StrTrim),
    ("trimStart", StrTrimStart),
    ("trimLeft", StrTrimStart),
    ("trimEnd", StrTrimEnd),
    ("trimRight", StrTrimEnd),
    ("toUpperCase", StrUpper),
    ("toLowerCase", StrLower),
    ("substring", StrSubstring),
    ("substr", StrSubstr),
    ("slice", StrSlice),
    ("indexOf", StrIndexOf),
    ("lastIndexOf", StrLastIndexOf),
    ("includes", StrIncludes),
    ("startsWith", StrStartsWith),
    ("endsWith", StrEndsWith),
    ("padStart", StrPadStart),
    ("padEnd", StrPadEnd),
    ("padLeft", StrPadStart),
    ("padRight", StrPadEnd),
    ("repeat", StrRepeat),
    ("replace", StrReplace),
    ("replaceAll", StrReplaceAll),
    ("split", StrSplit),
    ("charAt", StrCharAt),
    ("charCodeAt", StrCharCodeAt),
    ("toString", StrToString),
];

pub fn string_member(name: &str) -> Option<Intr> {
    member(STRING_MEMBERS, name)
}

/// The members of a number.
pub const NUMBER_MEMBERS: Members = &[("toString", NumToString), ("toFixed", NumToFixed)];

/// The members of a `bool`.
pub const BOOL_MEMBERS: Members = &[("toString", BoolToString)];

/// The members of a `date`.
pub const DATE_MEMBERS: Members = &[("toString", DateToString)];

/// The members of a `Map<K, V>`.
pub const MAP_MEMBERS: Members = &[
    ("get", MapGet),
    ("set", MapSet),
    ("has", MapHas),
    ("delete", MapDelete),
    ("size", MapSize),
    ("keys", MapKeys),
    ("values", MapValues),
    ("clear", MapClear),
];

pub fn map_member(name: &str) -> Option<Intr> {
    member(MAP_MEMBERS, name)
}

/// The members of `Math`.
pub const MATH_MEMBERS: Members = &[
    ("abs", MathAbs),
    ("floor", MathFloor),
    ("ceil", MathCeil),
    ("round", MathRound),
    ("bankersRound", MathBankersRound),
    ("trunc", MathTrunc),
    ("sqrt", MathSqrt),
    ("pow", MathPow),
    ("min", MathMin),
    ("max", MathMax),
    ("sin", MathSin),
    ("cos", MathCos),
    ("tan", MathTan),
    ("atan", MathAtan),
    ("log", MathLog),
    ("exp", MathExp),
    ("random", MathRandom),
    ("sign", MathSign),
    ("PI", MathPi),
];

/// The members of `console` (`debug` … `error`: the same as `log`).
pub const CONSOLE_MEMBERS: Members = &[
    ("log", ConsoleLog),
    ("debug", ConsoleLog),
    ("info", ConsoleLog),
    ("warn", ConsoleLog),
    ("error", ConsoleLog),
    // `console.time(label)` … (spec §15.4.5)
    ("time", ConsoleTime),
    ("timeLog", ConsoleTimeLog),
    ("timeEnd", ConsoleTimeEnd),
];

/// The members of `Platform`.
pub const PLATFORM_MEMBERS: Members = &[("is64bit", PlatformIs64), ("isVBA7", PlatformIsVba7)];

/// Built-in global functions (resolved after user and host names).
pub const GLOBAL_FNS: Members = &[
    ("parseInt", ParseInt),
    ("parseFloat", ParseFloat),
    ("like", Like),
    ("letValue", LetValue),
    ("dynamicArray", DynamicArray),
    ("isAllocated", IsAllocated),
    ("fastMode", FastMode),
    ("suspendScreen", SuspendScreen),
    ("resumeScreen", ResumeScreen),
    ("suspendEvents", SuspendEvents),
    ("resumeEvents", ResumeEvents),
    ("suspendCalc", SuspendCalc),
    ("resumeCalc", ResumeCalc),
    ("suspendAlerts", SuspendAlerts),
    ("resumeAlerts", ResumeAlerts),
    ("suspendAll", SuspendAll),
    ("resumeAll", ResumeAll),
    ("status", Status),
    ("sleep", Sleep),
    ("waitUntil", WaitUntil),
    ("yieldNow", YieldNow),
    ("vbaEnd", VbaEnd),
    ("vbaTerminate", VbaTerminate),
    ("ribbonUI", RibbonUI),
    ("fileOpen", FileOpen),
    ("fileClose", FileClose),
    ("reset", FileReset),
    ("print", FilePrint),
    ("printLine", FilePrintLine),
    ("write", FileWrite),
    ("writeLine", FileWriteLine),
    ("input", FileInput),
    ("lineInput", FileLineInput),
    ("inputString", FileInputString),
    ("fileGet", FileGet),
    ("filePut", FilePut),
    ("seek", FileSeek),
    ("lock", FileLock),
    ("unlock", FileUnlock),
    ("fileWidth", FileWidth),
    ("rename", FileRename),
    ("redim", Redim),
    ("redimPreserve", RedimPreserve),
    ("erase", Erase),
];

pub fn global_fn(name: &str) -> Option<Intr> {
    member(GLOBAL_FNS, name)
}

/// Built-in namespaces usable as `Name.member`.
pub const BUILTIN_NAMESPACES: &[&str] = &["Math", "console", "Platform"];

/// The members of the built-in namespace `ns`.
pub fn builtin_ns_members(ns: &str) -> Members {
    match ns {
        "Math" => MATH_MEMBERS,
        "console" => CONSOLE_MEMBERS,
        "Platform" => PLATFORM_MEMBERS,
        _ => &[],
    }
}

pub fn builtin_ns_member(ns: &str, name: &str) -> Option<Intr> {
    member(builtin_ns_members(ns), name)
}

/// `on` and its DOM spelling: they attach an event handler at run time (spec §12.2.3).
pub const EVENT_MEMBERS: &[&str] = &["on", "addEventListener"];

/// The parameters of `Excel.Range.extend(up, down, left, right)` (spec §9.4): all optional.
pub const RANGE_EXTEND_PARAMS: &[&str] = &["up", "down", "left", "right"];

/// Members the compiler adds to `Excel.Range` (spec §9.4).
pub const RANGE_MEMBERS: Members = &[
    ("toArray", RangeToArray),
    ("fromArray", RangeFromArray),
    ("toColumn", RangeToColumn),
    ("toRow", RangeToRow),
    ("extend", RangeExtend),
    ("lastCell", RangeLastCell),
];

/// Members the compiler adds to `Excel.Worksheet`.
pub const WORKSHEET_MEMBERS: Members = &[("usedTable", SheetUsedTable)];

/// Members the compiler adds to the class `class` of the namespace `Excel`.
pub fn excel_members(class: &str) -> Members {
    match class {
        "Range" => RANGE_MEMBERS,
        "Worksheet" => WORKSHEET_MEMBERS,
        _ => &[],
    }
}

/// Members the compiler adds to host types (`Excel.Range.toArray()` …).
pub fn host_member(prog: &Program, recv: &Type, name: &str) -> Option<Intr> {
    let Type::Class(id, _) = recv else {
        return None;
    };
    let c = &prog.classes[*id];
    if c.kind != ClassKind::Host {
        return None;
    }
    // `target.on("Click", handler)` on any host object (spec §12.2.3); whether the object
    // has events is the checker's business.
    if EVENT_MEMBERS.contains(&name) {
        return Some(Intr::EventOn);
    }
    // `form.showModal()` and `this.close(value)` of a user form (spec §14.11.9).
    if prog.form_module_of(*id).is_some() {
        match name {
            "showModal" => return Some(Intr::FormShowModal),
            "close" => return Some(Intr::FormClose),
            _ => {}
        }
    }
    if c.namespace.as_deref() != Some("Excel") {
        return None;
    }
    member(excel_members(&c.name), name)
}

impl Intr {
    /// The statements of the files opened by number (`Open`, `Print #` …; spec §15.3.2).
    pub fn is_file_io(self) -> bool {
        matches!(
            self,
            FileOpen
                | FileClose
                | FileReset
                | FilePrint
                | FilePrintLine
                | FileWrite
                | FileWriteLine
                | FileInput
                | FileLineInput
                | FileInputString
                | FileGet
                | FilePut
                | FileSeek
                | FileLock
                | FileUnlock
                | FileWidth
                | FileRename
        )
    }

    /// True for members read without a call (`arr.length`, `Math.PI`).
    pub fn is_property(self) -> bool {
        matches!(
            self,
            ArrLength
                | ArrRows
                | ArrCols
                | StrLength
                | MapSize
                | MathPi
                | PlatformIs64
                | PlatformIsVba7
                | RangeLastCell
        )
    }

    /// Array methods whose callback can be fused into a loop (spec §4.1).
    pub fn takes_lambda(self) -> bool {
        matches!(
            self,
            ArrMap
                | ArrFilter
                | ArrForEach
                | ArrReduce
                | ArrSome
                | ArrEvery
                | ArrFind
                | ArrFindIndex
                | ArrSort
        )
    }

    /// The callback methods a 2-D array also has: they take it a row (`T[]`) at a time.
    pub fn row_wise(self) -> bool {
        matches!(
            self,
            ArrMap
                | ArrFilter
                | ArrForEach
                | ArrReduce
                | ArrSome
                | ArrEvery
                | ArrFind
                | ArrFindIndex
        )
    }
}
