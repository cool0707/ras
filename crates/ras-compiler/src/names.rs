//! VBA identifier rules: reserved words, built-in names and sanitising (spec §13.6).

/// VBA keywords and statements that can never be used as identifiers.
/// `Circle`, `PSet` and `Scale` (graphics methods with their own syntax) and `Local` are a
/// syntax error as a type or variable name in Excel's VBA, although the language reference does
/// not list them. `Line` is too: a statement that starts with `line(…) = …` is read as the
/// graphics statement `Line (x, y)-(x2, y2)` (syntax error in Excel 2021).
const RESERVED: &[&str] = &[
    "addressof",
    "and",
    "any",
    "as",
    "attribute",
    "boolean",
    "byref",
    "byte",
    "byval",
    "call",
    "case",
    "cbool",
    "cbyte",
    "ccur",
    "cdate",
    "cdbl",
    "cdec",
    "cint",
    "circle",
    "clng",
    "clnglng",
    "clngptr",
    "close",
    "const",
    "csng",
    "cstr",
    "currency",
    "cvar",
    "cverr",
    "date",
    "debug",
    "decimal",
    "declare",
    "defbool",
    "defbyte",
    "defcur",
    "defdate",
    "defdbl",
    "defint",
    "deflng",
    "defobj",
    "defsng",
    "defstr",
    "defvar",
    "dim",
    "do",
    "doevents",
    "double",
    "each",
    "else",
    "elseif",
    "empty",
    "end",
    "endif",
    "enum",
    "eqv",
    "erase",
    "error",
    "event",
    "exit",
    "false",
    "for",
    "friend",
    "function",
    "get",
    "global",
    "gosub",
    "goto",
    "if",
    "imp",
    "implements",
    "in",
    "input",
    "integer",
    "is",
    "lbound",
    "len",
    "let",
    "like",
    "line",
    "local",
    "lock",
    "long",
    "longlong",
    "longptr",
    "loop",
    "lset",
    "me",
    "mid",
    "mod",
    "new",
    "next",
    "not",
    "nothing",
    "null",
    "object",
    "on",
    "open",
    "option",
    "optional",
    "or",
    "paramarray",
    "preserve",
    "print",
    "private",
    "property",
    "pset",
    "ptrsafe",
    "public",
    "put",
    "raiseevent",
    "redim",
    "rem",
    "resume",
    "return",
    "rset",
    "scale",
    "seek",
    "select",
    "set",
    "shared",
    "single",
    "spc",
    "static",
    "stop",
    "string",
    "sub",
    "tab",
    "then",
    "to",
    "true",
    "type",
    "typeof",
    "ubound",
    "unlock",
    "until",
    "variant",
    "wend",
    "while",
    "with",
    "withevents",
    "write",
    "xor",
];

/// Built-in functions, objects and common member names. Using them as user
/// identifiers either shadows the built-in or makes the VBE rewrite the
/// casing of every member access, so they are renamed (`value` → `value_`).
const BUILTIN: &[&str] = &[
    "abs",
    "array",
    "asc",
    "ascw",
    "atn",
    "chr",
    "chrw",
    "cos",
    "curdir",
    "day",
    "dir",
    "environ",
    "eof",
    "erl",
    "err",
    "exp",
    "fix",
    "format",
    "hex",
    "hour",
    "iif",
    "instr",
    "instrrev",
    "int",
    "isarray",
    "isdate",
    "isempty",
    "iserror",
    "ismissing",
    "isnull",
    "isnumeric",
    "isobject",
    "join",
    "lcase",
    "left",
    "log",
    "ltrim",
    "minute",
    "month",
    "msgbox",
    "inputbox",
    "name",
    "now",
    "oct",
    "replace",
    "right",
    "rnd",
    "round",
    "rtrim",
    "second",
    "sgn",
    "shell",
    "sin",
    "space",
    "split",
    "sqr",
    "str",
    "strcomp",
    "strconv",
    "tan",
    "time",
    "timer",
    "trim",
    "typename",
    "ucase",
    "val",
    "vartype",
    "weekday",
    "year",
    "application",
    "range",
    "cells",
    "rows",
    "columns",
    "sheets",
    "worksheets",
    "workbooks",
    "activesheet",
    "activeworkbook",
    "activecell",
    "thisworkbook",
    "selection",
    "worksheetfunction",
    "value",
    "value2",
    "count",
    "item",
    "index",
    "row",
    "column",
    "text",
    "formula",
    "address",
    "font",
    "interior",
    "width",
    "height",
    "visible",
    "caption",
    "parent",
    "offset",
    "resize",
    "areas",
    "collection",
    "dictionary",
    "evaluate",
    "run",
    "union",
    "intersect",
    "calculate",
    "delete",
    "insert",
    "copy",
    "paste",
    "find",
    "sort",
    "clear",
    "add",
    "remove",
    "exists",
    "keys",
    "items",
    "quit",
    "wait",
    "version",
    "path",
    "cursor",
    "names",
    "windows",
    "charts",
    "shapes",
    "hyperlinks",
    "comments",
    "top",
    "color",
    "size",
    "bold",
    "italic",
    "number",
    "source",
    "description",
    "error",
    "raise",
    "print",
    "assert",
    "kill",
    "mkdir",
    "rmdir",
    "filecopy",
    "filelen",
    "freefile",
    "beep",
    "command",
    "choose",
    "switch",
    "partition",
    "rgb",
    "qbcolor",
    "strptr",
    "objptr",
    "varptr",
    "main",
];

/// Members of `IUnknown` / `IDispatch`. A class module that declares one of them does not
/// compile ("このメンバー識別子は既にオブジェクト モジュールの中に存在しています"), and with Excel
/// opening the book without a prompt the procedures that use the class just cannot be run.
const DISPATCH_MEMBERS: &[&str] = &[
    "addref",
    "getidsofnames",
    "gettypeinfo",
    "gettypeinfocount",
    "invoke",
    "queryinterface",
    "release",
];

/// RAS keywords: a host global whose camelCase form is one of them keeps its VBA spelling (`Switch`).
const RAS_KEYWORDS: &[&str] = &[
    "let",
    "const",
    "function",
    "return",
    "if",
    "else",
    "for",
    "while",
    "do",
    "break",
    "continue",
    "switch",
    "case",
    "default",
    "try",
    "catch",
    "finally",
    "throw",
    "new",
    "class",
    "extends",
    "interface",
    "enum",
    "import",
    "export",
    "this",
    "super",
    "null",
    "undefined",
    "true",
    "false",
    "void",
    "typeof",
    "instanceof",
    "in",
    "var",
    "debugger",
    "byref",
    "byval",
    "inline",
    "noinline",
    "resume",
];

pub fn is_ras_keyword(name: &str) -> bool {
    RAS_KEYWORDS.contains(&name)
}

/// The JavaScript-style (camelCase) spelling of a host member or global, which the type
/// libraries spell in PascalCase: `Value` → `value`, `ScreenUpdating` → `screenUpdating`.
/// A leading run of capitals is one word, up to the capital that starts the next word:
/// `VBProject` → `vbProject`, `RGB` → `rgb`, `UBound` → `uBound`, `FormulaR1C1` → `formulaR1C1`.
/// Names that do not start with a capital letter (`xlUp`, `_NewEnum`) are returned unchanged.
pub fn js_name(host: &str) -> String {
    let chars: Vec<char> = host.chars().collect();
    let run = chars.iter().take_while(|c| c.is_ascii_uppercase()).count();
    if run == 0 {
        return host.to_string();
    }
    // `VBProject`: the last capital of the run belongs to the next word when a lowercase letter follows.
    let lower = if run > 1 && chars.get(run).is_some_and(|c| c.is_ascii_lowercase()) {
        run - 1
    } else {
        run
    };
    chars
        .iter()
        .enumerate()
        .map(|(i, c)| {
            if i < lower {
                c.to_ascii_lowercase()
            } else {
                *c
            }
        })
        .collect()
}

pub fn is_reserved(name: &str) -> bool {
    RESERVED
        .binary_search(&name.to_ascii_lowercase().as_str())
        .is_ok()
}

/// Hidden members of `Worksheet` / `Workbook` (Excel 5 events and drawing collections) that the
/// bundled type definitions leave out: a procedure of the sheet's (the workbook's) module of
/// such a name does not compile.
pub fn is_hidden_document_member(name: &str, workbook: bool) -> bool {
    const WORKBOOK: &[&str] = &["onsave", "onsheetactivate", "onsheetdeactivate"];
    const WORKSHEET: &[&str] = &[
        "arcs",
        "buttons",
        "checkboxes",
        "dialogframes",
        "drawingobjects",
        "drawings",
        "dropdowns",
        "editboxes",
        "groupboxes",
        "groupobjects",
        "labels",
        "lines",
        "listboxes",
        "oncalculate",
        "ondata",
        "ondoubleclick",
        "onentry",
        "onsheetactivate",
        "onsheetdeactivate",
        "optionbuttons",
        "ovals",
        "pictures",
        "rectangles",
        "scrollbars",
        "spinners",
        "textboxes",
    ];
    let lower = name.to_ascii_lowercase();
    if workbook { WORKBOOK } else { WORKSHEET }.contains(&lower.as_str())
}

/// The members of Excel's `_Worksheet` (Excel 2021's type library, without the restricted ones), lowercase and sorted.
const WORKSHEET_MEMBERS: &[&str] = &[
    "__printout",
    "__saveas",
    "_autofilter",
    "_checkspelling",
    "_codename",
    "_displayrighttoleft",
    "_evaluate",
    "_exportasfixedformat",
    "_pastespecial",
    "_printout",
    "_protect",
    "_saveas",
    "_sort",
    "activate",
    "application",
    "arcs",
    "autofilter",
    "autofiltermode",
    "buttons",
    "calculate",
    "cells",
    "chartobjects",
    "checkboxes",
    "checkspelling",
    "circleinvalid",
    "circularreference",
    "cleararrows",
    "clearcircles",
    "codename",
    "columns",
    "comments",
    "commentsthreaded",
    "consolidationfunction",
    "consolidationoptions",
    "consolidationsources",
    "copy",
    "creator",
    "customproperties",
    "delete",
    "displayautomaticpagebreaks",
    "displaypagebreaks",
    "displayrighttoleft",
    "drawingobjects",
    "drawings",
    "dropdowns",
    "enableautofilter",
    "enablecalculation",
    "enableformatconditionscalculation",
    "enableoutlining",
    "enablepivottable",
    "enableselection",
    "evaluate",
    "exportasfixedformat",
    "filtermode",
    "groupboxes",
    "groupobjects",
    "hpagebreaks",
    "hyperlinks",
    "index",
    "labels",
    "lines",
    "listboxes",
    "listobjects",
    "mailenvelope",
    "move",
    "name",
    "namedsheetviews",
    "names",
    "next",
    "oleobjects",
    "oncalculate",
    "ondata",
    "ondoubleclick",
    "onentry",
    "onsheetactivate",
    "onsheetdeactivate",
    "optionbuttons",
    "outline",
    "ovals",
    "pagesetup",
    "parent",
    "paste",
    "pastespecial",
    "pictures",
    "pivottables",
    "pivottablewizard",
    "previous",
    "printedcommentpages",
    "printout",
    "printpreview",
    "protect",
    "protectcontents",
    "protectdrawingobjects",
    "protection",
    "protectionmode",
    "protectscenarios",
    "querytables",
    "range",
    "rectangles",
    "resetallpagebreaks",
    "rows",
    "saveas",
    "scenarios",
    "scripts",
    "scrollarea",
    "scrollbars",
    "select",
    "setbackgroundpicture",
    "shapes",
    "showalldata",
    "showdataform",
    "smarttags",
    "sort",
    "spinners",
    "standardheight",
    "standardwidth",
    "tab",
    "textboxes",
    "transitionexpeval",
    "transitionformentry",
    "type",
    "unprotect",
    "usedrange",
    "visible",
    "vpagebreaks",
    "xmldataquery",
    "xmlmapquery",
];

/// The members of Excel's `_Workbook` (as above).
const WORKBOOK_MEMBERS: &[&str] = &[
    "__printout",
    "__saveas",
    "_codename",
    "_exportasfixedformat",
    "_printout",
    "_protect",
    "_protectsharing",
    "_readonlyrecommended",
    "_saveas",
    "acceptallchanges",
    "acceptlabelsinformulas",
    "accuracyversion",
    "activate",
    "activechart",
    "activesheet",
    "activeslicer",
    "addtofavorites",
    "application",
    "applytheme",
    "author",
    "autosaveon",
    "autoupdatefrequency",
    "autoupdatesavechanges",
    "breaklink",
    "builtindocumentproperties",
    "calculationversion",
    "cancheckin",
    "casesensitive",
    "changefileaccess",
    "changehistoryduration",
    "changelink",
    "chartdatapointtrack",
    "charts",
    "checkcompatibility",
    "checkin",
    "checkinwithversion",
    "close",
    "codename",
    "colors",
    "commandbars",
    "comments",
    "compatibilityversion",
    "conflictresolution",
    "connections",
    "connectionsdisabled",
    "container",
    "contenttypeproperties",
    "convertcomments",
    "createbackup",
    "createforecastsheet",
    "creator",
    "customdocumentproperties",
    "customviews",
    "customxmlparts",
    "date1904",
    "defaultpivottablestyle",
    "defaultslicerstyle",
    "defaulttablestyle",
    "defaulttimelinestyle",
    "deletenumberformat",
    "dialogsheets",
    "displaydrawingobjects",
    "displayinkcomments",
    "documentinspectors",
    "documentlibraryversions",
    "donotpromptforconvert",
    "dummy16",
    "dummy17",
    "dummy26",
    "dummy27",
    "enableautorecover",
    "enableconnections",
    "encryptionprovider",
    "endreview",
    "envelopevisible",
    "excel4intlmacrosheets",
    "excel4macrosheets",
    "excel8compatibilitymode",
    "exclusiveaccess",
    "exportasfixedformat",
    "externalcodeservicetimeout",
    "fileformat",
    "final",
    "followhyperlink",
    "forcefullcalculation",
    "forwardmailer",
    "fullname",
    "fullnameurlencoded",
    "getworkflowtasks",
    "getworkflowtemplates",
    "hasmailer",
    "haspassword",
    "hasroutingslip",
    "hasvbproject",
    "highlightchangesonscreen",
    "highlightchangesoptions",
    "htmlproject",
    "iconsets",
    "inactivelistbordervisible",
    "isaddin",
    "isinplace",
    "keepchangehistory",
    "keywords",
    "linkinfo",
    "linksources",
    "listchangesonnewsheet",
    "lockserverfile",
    "lookupindocs",
    "mailer",
    "mergeworkbook",
    "model",
    "modules",
    "multiuserediting",
    "name",
    "names",
    "newwindow",
    "onsave",
    "onsheetactivate",
    "onsheetdeactivate",
    "openlinks",
    "parent",
    "password",
    "passwordencryptionalgorithm",
    "passwordencryptionfileproperties",
    "passwordencryptionkeylength",
    "passwordencryptionprovider",
    "path",
    "permission",
    "personalviewlistsettings",
    "personalviewprintsettings",
    "pivotcaches",
    "pivottables",
    "pivottablewizard",
    "post",
    "precisionasdisplayed",
    "printout",
    "printpreview",
    "protect",
    "protectsharing",
    "protectstructure",
    "protectwindows",
    "publishobjects",
    "publishtodocs",
    "publishtopbi",
    "purgechangehistorynow",
    "queries",
    "readonly",
    "readonlyrecommended",
    "rechecksmarttags",
    "refreshall",
    "rejectallchanges",
    "reloadas",
    "removedocumentinformation",
    "removepersonalinformation",
    "removeuser",
    "reply",
    "replyall",
    "replywithchanges",
    "research",
    "resetcolors",
    "revisionnumber",
    "route",
    "routed",
    "routingslip",
    "runautomacros",
    "save",
    "saveas",
    "saveasxmldata",
    "savecopyas",
    "saved",
    "savelinkvalues",
    "sblt",
    "sendfaxoverinternet",
    "sendforreview",
    "sendmail",
    "sendmailer",
    "sensitivitylabel",
    "serverpolicy",
    "serverviewableitems",
    "setlinkondata",
    "setpasswordencryptionoptions",
    "sharedworkspace",
    "sheets",
    "showconflicthistory",
    "showpivotchartactivefields",
    "showpivottablefieldlist",
    "signatures",
    "slicercaches",
    "smartdocument",
    "smarttagoptions",
    "styles",
    "subject",
    "sync",
    "tablestyles",
    "templateremoveextdata",
    "theme",
    "title",
    "toggleformsdesign",
    "unprotect",
    "unprotectsharing",
    "updatefromfile",
    "updatelink",
    "updatelinks",
    "updateremotereferences",
    "usercontrol",
    "userstatus",
    "usewholecellcriteria",
    "usewildcards",
    "vbasigned",
    "vbproject",
    "weboptions",
    "webpagepreview",
    "windows",
    "workidentity",
    "worksheets",
    "writepassword",
    "writereserved",
    "writereservedby",
    "xmlimport",
    "xmlimportxml",
    "xmlmaps",
    "xmlnamespaces",
];

/// The members of a user form: MSForms' `_UserForm` and those VBA adds (`Show`, `Left`, `Tag`…).
const USERFORM_MEMBERS: &[&str] = &[
    "activecontrol",
    "backcolor",
    "bordercolor",
    "borderstyle",
    "canpaste",
    "canredo",
    "canundo",
    "caption",
    "controls",
    "copy",
    "cut",
    "cycle",
    "drawbuffer",
    "enabled",
    "font",
    "forecolor",
    "height",
    "helpcontextid",
    "hide",
    "insideheight",
    "insidewidth",
    "keepscrollbarsvisible",
    "left",
    "mouseicon",
    "mousepointer",
    "move",
    "name",
    "paste",
    "picture",
    "picturealignment",
    "picturesizemode",
    "picturetiling",
    "printform",
    "redoaction",
    "repaint",
    "righttoleft",
    "scroll",
    "scrollbars",
    "scrollheight",
    "scrollleft",
    "scrolltop",
    "scrollwidth",
    "setdefaulttaborder",
    "show",
    "specialeffect",
    "startupposition",
    "tag",
    "top",
    "undoaction",
    "verticalscrollbarside",
    "visible",
    "whatsthisbutton",
    "whatsthishelp",
    "width",
    "zoom",
];

/// Whether `name` is a member of the object whose code a document module is (a sheet's, the
/// workbook's, a form's), as Excel knows it: in that module VBA reads the name as `Me.<name>`,
/// so a standard module of the name cannot be named there (`Shapes.f` is `Me.Shapes.f`).
pub fn is_document_member(name: &str, kind: crate::model::ObjectKind) -> bool {
    use crate::model::ObjectKind;
    let lower = name.to_ascii_lowercase();
    let list = match kind {
        ObjectKind::Sheet => WORKSHEET_MEMBERS,
        ObjectKind::Workbook => WORKBOOK_MEMBERS,
        ObjectKind::Form => USERFORM_MEMBERS,
    };
    list.binary_search(&lower.as_str()).is_ok()
        || (kind != ObjectKind::Form
            && is_hidden_document_member(&lower, kind == ObjectKind::Workbook))
}

pub fn is_builtin(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    BUILTIN.contains(&lower.as_str())
}

/// Makes a syntactically valid VBA identifier (no leading `_` / digit, no `$`, at most 255 characters).
pub fn valid_ident(name: &str) -> String {
    let mut out: String = name
        .chars()
        .map(|c| if c == '$' { '_' } else { c })
        .collect();
    if out.is_empty() {
        out.push_str("ras_v");
    }
    let first = out.chars().next().unwrap();
    if first == '_' || first.is_ascii_digit() {
        out.insert(0, 'u');
    }
    if out.chars().count() > 200 {
        out = out.chars().take(200).collect();
    }
    out
}

/// Identifier for a procedure / member / module-level name.
/// Reserved words and `IDispatch` member names get a trailing underscore; casing is kept.
pub fn member_ident(name: &str) -> String {
    let base = valid_ident(name);
    if is_reserved(&base) || DISPATCH_MEMBERS.contains(&base.to_ascii_lowercase().as_str()) {
        format!("{base}_")
    } else {
        base
    }
}

/// Functions and statements of the VBA library that are not reserved words. A module-level
/// procedure or variable of such a name hides the library's for the whole project (in its own
/// module when private): `Left$(s, 1)` in `RAS_Runtime` then does not compile ("型宣言文字と
/// 宣言されたデータ型が一致しません"), and Excel stops in the VBA editor when a macro is run.
const VBA_GLOBALS: &[&str] = &[
    "abs",
    "appactivate",
    "array",
    "asc",
    "ascb",
    "ascw",
    "atn",
    "beep",
    "callbyname",
    "chdir",
    "chdrive",
    "choose",
    "chr",
    "chrb",
    "chrw",
    "command",
    "cos",
    "createobject",
    "curdir",
    "dateadd",
    "datediff",
    "datepart",
    "dateserial",
    "datevalue",
    "day",
    "ddb",
    "deletesetting",
    "dir",
    "environ",
    "eof",
    "erl",
    "err",
    "exp",
    "fileattr",
    "filecopy",
    "filedatetime",
    "filelen",
    "filter",
    "fix",
    "format",
    "formatcurrency",
    "formatdatetime",
    "formatnumber",
    "formatpercent",
    "freefile",
    "fv",
    "getallsettings",
    "getattr",
    "getobject",
    "getsetting",
    "hex",
    "hour",
    "iif",
    "imestatus",
    "inputbox",
    "instr",
    "instrb",
    "instrrev",
    "int",
    "ipmt",
    "irr",
    "isarray",
    "isdate",
    "isempty",
    "iserror",
    "ismissing",
    "isnull",
    "isnumeric",
    "isobject",
    "join",
    "kill",
    "lcase",
    "left",
    "leftb",
    "lenb",
    "load",
    "loc",
    "lof",
    "log",
    "ltrim",
    "midb",
    "minute",
    "mirr",
    "mkdir",
    "month",
    "monthname",
    "msgbox",
    "name",
    "now",
    "nper",
    "npv",
    "objptr",
    "oct",
    "partition",
    "pmt",
    "ppmt",
    "pv",
    "qbcolor",
    "randomize",
    "rate",
    "replace",
    "reset",
    "rgb",
    "right",
    "rightb",
    "rmdir",
    "rnd",
    "round",
    "rtrim",
    "savesetting",
    "second",
    "sendkeys",
    "setattr",
    "sgn",
    "shell",
    "sin",
    "sln",
    "space",
    "split",
    "sqr",
    "str",
    "strcomp",
    "strconv",
    "strptr",
    "strreverse",
    "switch",
    "syd",
    "tan",
    "time",
    "timer",
    "timeserial",
    "timevalue",
    "trim",
    "typename",
    "ucase",
    "unload",
    "val",
    "varptr",
    "vartype",
    "weekday",
    "weekdayname",
    "year",
];

/// Identifier for a module-level procedure or variable: as `member_ident`, and a name of the
/// VBA library gets a trailing underscore too (`left` → `left_`), so that it hides nothing. So does
/// a name that starts with `RAS_` (`RAS_Len` → `RAS_Len_`): the runtime's public procedures have
/// such names, and a second public `RAS_Len` makes every call of it ambiguous (a compile error).
pub fn module_ident(name: &str) -> String {
    let base = library_ident(name);
    if base.to_ascii_lowercase().starts_with("ras_") {
        format!("{base}_")
    } else {
        base
    }
}

/// Whether `name` is a function or statement of the VBA library that is not a reserved word
/// (`Format`, `Left`).
pub fn is_vba_global(name: &str) -> bool {
    VBA_GLOBALS.contains(&name.to_ascii_lowercase().as_str())
}

/// `module_ident` without the rule for `RAS_`: for the names that the runtime and the bundled
/// libraries give their own procedures (`RAS_CsvParse`).
pub fn library_ident(name: &str) -> String {
    let base = member_ident(name);
    if VBA_GLOBALS.contains(&base.to_ascii_lowercase().as_str()) {
        format!("{base}_")
    } else {
        base
    }
}

/// Identifier for a local variable: reserved words and built-in names are both avoided.
pub fn local_ident(name: &str) -> String {
    let base = valid_ident(name);
    if is_reserved(&base) || (is_builtin(&base) && base != "main") {
        format!("{base}_")
    } else {
        base
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn document_members_are_sorted() {
        for list in [WORKSHEET_MEMBERS, WORKBOOK_MEMBERS, USERFORM_MEMBERS] {
            assert!(list.windows(2).all(|w| w[0] < w[1]));
        }
        use crate::model::ObjectKind;
        assert!(is_document_member("Shapes", ObjectKind::Sheet));
        assert!(is_document_member("Styles", ObjectKind::Workbook));
        assert!(is_document_member("Controls", ObjectKind::Form));
        assert!(is_document_member("Buttons", ObjectKind::Sheet));
        assert!(!is_document_member("Geom", ObjectKind::Sheet));
    }

    #[test]
    fn reserved_is_sorted() {
        let mut sorted = RESERVED.to_vec();
        sorted.sort_unstable();
        assert_eq!(
            sorted, RESERVED,
            "RESERVED must stay sorted for binary search"
        );
        // `line(i) = x` is the graphics statement Line in VBA
        assert!(is_reserved("Line"));
    }

    #[test]
    fn js_names() {
        for (host, js) in [
            ("Value", "value"),
            ("ScreenUpdating", "screenUpdating"),
            ("VBProject", "vbProject"),
            ("RGB", "rgb"),
            ("UBound", "uBound"),
            ("CStr", "cStr"),
            ("FormulaR1C1", "formulaR1C1"),
            ("OLEObjects", "oleObjects"),
            ("ID", "id"),
            ("A1", "a1"),
            ("xlUp", "xlUp"),
            ("_NewEnum", "_NewEnum"),
            ("message", "message"),
        ] {
            assert_eq!(js_name(host), js, "{host}");
        }
    }

    #[test]
    fn renames() {
        assert_eq!(local_ident("value"), "value_");
        assert_eq!(local_ident("Date"), "Date_");
        assert_eq!(local_ident("total"), "total");
        assert_eq!(local_ident("_"), "u_");
        assert_eq!(local_ident("$x"), "u_x");
        assert_eq!(member_ident("count"), "count");
        assert_eq!(member_ident("type"), "type_");
        assert_eq!(member_ident("Circle"), "Circle_");
        // A syntax error in Excel's VBA, although the language reference does not list it.
        assert_eq!(local_ident("local"), "local_");
        assert_eq!(member_ident("release"), "release_");
        assert_eq!(local_ident("release"), "release");
        assert_eq!(member_ident("isBlank"), "isBlank");
        assert_eq!(module_ident("left"), "left_");
        assert_eq!(module_ident("Trim"), "Trim_");
        assert_eq!(module_ident("type"), "type_");
        assert_eq!(module_ident("run"), "run");
    }
}
