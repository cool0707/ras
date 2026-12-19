//! The syntax tree of the VBA parsed.

#[derive(Clone, Debug)]
pub(super) enum Expr {
    Num(String, bool),
    Str(String),
    Date(String),
    Bool(bool),
    Nothing,
    Empty,
    Null,
    Me,
    Ident(String, Option<char>),
    /// `obj.name`; `None` is the object of the enclosing `With`.
    Member(Option<Box<Expr>>, String),
    Call(Box<Expr>, Vec<Arg>),
    Unary(&'static str, Box<Expr>),
    Binary(String, Box<Expr>, Box<Expr>),
    Paren(Box<Expr>),
    New(String),
    /// `TypeOf x Is T`
    TypeOf(Box<Expr>, TypeName),
    /// `[A1:B3]` / `[SUM(A1:A3)]`: the shorthand of `Evaluate` (`` fx`A1:B3` ``, spec §2.7).
    Formula(String),
}

#[derive(Clone, Debug)]
pub(super) struct Arg {
    pub(super) name: Option<String>,
    pub(super) value: Option<Expr>,
}

#[derive(Clone, Debug)]
pub(super) struct TypeName {
    pub(super) name: String,
    /// `As New T`
    pub(super) new: bool,
}

#[derive(Clone, Debug)]
pub(super) struct VarDecl {
    pub(super) name: String,
    pub(super) suffix: Option<char>,
    pub(super) ty: Option<TypeName>,
    /// Declared with parentheses: an array; the bounds `(lower, upper)` of each dimension
    /// (empty for a dynamic array).
    pub(super) dims: Option<Vec<(Option<Expr>, Expr)>>,
    /// `Const` value.
    pub(super) value: Option<Expr>,
}

#[derive(Clone, Debug)]
pub(super) enum CaseItem {
    Value(Expr),
    Range(Expr, Expr),
    Is(String, Expr),
}

#[derive(Clone, Debug)]
pub(super) enum StmtKind {
    Dim {
        vars: Vec<VarDecl>,
        is_static: bool,
    },
    Const(Vec<VarDecl>),
    Assign {
        target: Expr,
        value: Expr,
        /// `Set target = value`: the object itself, not its default member.
        set: bool,
    },
    Call(Expr),
    If {
        arms: Vec<(Expr, Vec<Stmt>)>,
        els: Option<Vec<Stmt>>,
    },
    Select {
        subject: Expr,
        cases: Vec<(Vec<CaseItem>, Vec<Stmt>)>,
        els: Option<Vec<Stmt>>,
    },
    For {
        var: Expr,
        from: Expr,
        to: Expr,
        step: Option<Expr>,
        body: Vec<Stmt>,
    },
    ForEach {
        var: String,
        coll: Expr,
        body: Vec<Stmt>,
    },
    /// `Do [While|Until c] … Loop [While|Until c]`; the bool is "Until".
    Do {
        pre: Option<(bool, Expr)>,
        post: Option<(bool, Expr)>,
        body: Vec<Stmt>,
    },
    With {
        obj: Expr,
        body: Vec<Stmt>,
    },
    Exit(String),
    GoTo(String),
    /// `break to<Label>;`: what `jumps` makes of a `GoTo` to a label further down.
    Break(String),
    /// `continue again<Label>;` (what `jumps` makes of a `GoTo` to a label further up), or
    /// `continue;` of the loop around (a `GoTo` to the label that ends its body).
    Continue(Option<String>),
    GoSub(String),
    Return,
    /// `Resume`, `Resume Next`, `Resume label`.
    Resume(Resume),
    /// `On n GoTo a, b` / `On n GoSub a, b`.
    OnGoTo {
        subject: Expr,
        labels: Vec<String>,
        gosub: bool,
    },
    /// `Stop`: a pause under the debugger.
    Stop,
    /// `ReDim [Preserve] a(1 To n), b(m)`: each array and its bounds.
    ReDim {
        preserve: bool,
        vars: Vec<(Expr, Vec<(Option<Expr>, Expr)>)>,
    },
    Erase(Vec<Expr>),
    OnErrorResumeNext,
    OnErrorGoTo0,
    OnErrorGoTo(String),
    /// `On Error GoTo -1`: the handler running is over.
    OnErrorReset,
    Label(String),
    /// A statement of the files opened by number (`Open`, `Print #` …): the RAS function and
    /// its arguments; with `result`, `result = func(args)` (`Line Input #`).
    File {
        func: &'static str,
        args: Vec<FileArg>,
        result: Option<Expr>,
    },
    /// `Debug.Print` when the VBA is run as it is (`convert_running`): its items, and whether
    /// it ends the line (no `;` or `,` after its last item).
    DebugPrint {
        items: Vec<PrintItem>,
        newline: bool,
    },
    /// A statement without RAS counterpart: the reason.
    Todo(String),
    /// Only a comment.
    Nothing,
}

#[derive(Clone, Debug, PartialEq)]
pub(super) enum Resume {
    Same,
    Next,
    Label(String),
}

/// An item of `Debug.Print` (`;` between items writes nothing).
#[derive(Clone, Debug)]
pub(super) enum PrintItem {
    Value(Expr),
    /// `Spc(n)`.
    Spc(Expr),
    /// `Tab(n)`; `Tab` alone, like `,`, goes to the next column of 14 characters.
    Tab(Option<Expr>),
    /// `,`.
    Zone,
}

#[derive(Clone, Debug)]
pub(super) enum FileArg {
    Value(Expr),
    /// A variable the statement assigns (`Input #1, a`).
    Target(Expr),
    /// A word written as is (`forOutput`).
    Word(&'static str),
}

#[derive(Clone, Debug)]
pub(super) struct Stmt {
    pub(super) kind: StmtKind,
    /// Index of the line the statement starts on.
    pub(super) line: usize,
    /// Comment at the end of the line (the last statement of a line carries it).
    pub(super) comment: Option<String>,
    pub(super) blank_before: bool,
}

#[derive(Clone, Debug)]
pub(super) struct Param {
    pub(super) name: String,
    pub(super) suffix: Option<char>,
    pub(super) byval: Option<bool>,
    pub(super) optional: bool,
    pub(super) paramarray: bool,
    pub(super) ty: Option<TypeName>,
    pub(super) array: bool,
    pub(super) default: Option<Expr>,
}

#[derive(Clone, Debug)]
pub(super) struct Proc {
    /// `Sub`, `Function`, `Get`, `Let`, `Set`.
    pub(super) kind: String,
    /// `Public`, `Private`, `Friend` or none.
    pub(super) vis: Option<String>,
    pub(super) is_static: bool,
    pub(super) name: String,
    pub(super) suffix: Option<char>,
    pub(super) params: Vec<Param>,
    pub(super) ret: Option<TypeName>,
    pub(super) ret_array: bool,
    pub(super) body: Vec<Stmt>,
    pub(super) line: usize,
    /// Index of its last line (`End Sub`).
    pub(super) end: usize,
}

#[derive(Clone, Debug)]
pub(super) enum Item {
    Stmt(Stmt),
    Proc(Proc),
    Enum {
        name: String,
        public: bool,
        members: Vec<(String, Option<Expr>, Option<String>)>,
        line: usize,
    },
    /// A `Declare` statement, and its signature when it could be read.
    Declare {
        line: usize,
        signature: Option<Proc>,
    },
    /// `Public Event Changed(ByVal Index As Long)` of a class.
    Event(Proc),
    /// `[Public|Private] Type Name … End Type` (lines `from` to `to`): its fields, each with
    /// the comment at the end of its line.
    Type {
        name: String,
        public: bool,
        fields: Vec<(VarDecl, Option<String>)>,
        from: usize,
        to: usize,
    },
    /// Lines kept as a TODO (from, to inclusive), with the reason.
    Todo {
        from: usize,
        to: usize,
        reason: String,
    },
}
