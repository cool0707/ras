//! The calls of `ras test --excel` into the project's VBA (spec §14.12.7).
//!
//! A test that calls an exported function of a module runs that function as VBA in the workbook
//! instead of as JavaScript that drives Excel over COM, one call per cell (about 20 times slower).
//! With [`crate::BuildOptions::test_bridge`] the build has the module `RAS_TestBridge`: one
//! procedure for each function whose parameters and result can be passed through
//! `Application.Run` (numbers, strings, dates, `boolean`, enums, `any` and Excel's objects). The
//! procedure starts the project as a macro does, calls the function with as many arguments as
//! were given and returns `Array(0, result)`, or `Array(1, number, source, description, file,
//! line)` for an error, with the place in the `.ras` file the error came from when a handler of
//! the function recorded it. [`calls`] tells the run time (`ras-runtime.js`, `bridgeTestCalls`)
//! what it can call there.

use crate::emit::OutputFile;
use crate::model::*;
use crate::vba::VModuleKind;

pub const MODULE_NAME: &str = "RAS_TestBridge";

/// `Application.Run` passes up to 30 arguments: the count and 29 of the function.
const MAX_ARGS: usize = 29;

#[derive(Clone, Copy, PartialEq)]
enum Pass {
    Value,
    Object,
    Variant,
}

fn pass(prog: &Program, ty: &Type) -> Option<Pass> {
    match ty {
        Type::Byte
        | Type::Short
        | Type::Int
        | Type::Float
        | Type::Double
        | Type::Currency
        | Type::Date
        | Type::Str
        | Type::Bool
        | Type::Enum(_) => Some(Pass::Value),
        Type::Any | Type::CellValue => Some(Pass::Variant),
        Type::Class(c, _)
            if prog.classes[*c].kind == ClassKind::Host
                && prog.classes[*c].namespace.as_deref() == Some("Excel") =>
        {
            Some(Pass::Object)
        }
        _ => None,
    }
}

/// A function the bridge calls.
struct Entry<'a> {
    module: &'a ModuleData,
    def: &'a FnDef,
    /// `None` for a function without a result.
    result: Option<Pass>,
    /// The procedure of the bridge: `RASTB_<n>`.
    name: String,
}

/// The exported functions of the modules of `prog` that the bridge can call, in order, among
/// those `files` (the modules written into the workbook) define.
fn plan<'a>(prog: &'a Program, files: &[OutputFile]) -> Vec<Entry<'a>> {
    let mut out = Vec::new();
    for md in &prog.modules {
        if md.kind != ModuleKind::User || md.is_test() || md.form.is_some() {
            continue;
        }
        let Some(file) = files
            .iter()
            .find(|f| f.kind == VModuleKind::Standard && f.name.eq_ignore_ascii_case(&md.vba_name))
        else {
            continue;
        };
        for &f in &md.fns {
            let d = &prog.fns[f];
            if d.kind != FnKind::Free
                || !d.exported
                || d.accessor.is_some()
                || d.is_extension
                || d.is_generic()
                || !d.attrs.on_events.is_empty()
                || d.params.len() > MAX_ARGS
                || d.decl.as_ref().is_none_or(|x| x.body.is_none())
            {
                continue;
            }
            if !d.params.iter().all(|p| {
                p.mode != ras_syntax::ast::PassMode::ByRef && !p.rest && pass(prog, &p.ty).is_some()
            }) {
                continue;
            }
            let ret = d.ret_ty();
            let result = if ret == Type::Void {
                None
            } else {
                match pass(prog, &ret) {
                    Some(p) => Some(p),
                    None => continue,
                }
            };
            // (Left out of the VBA, an inline function that nothing calls, say.)
            let keyword = if result.is_some() { "Function" } else { "Sub" };
            if !file
                .code
                .contains(&format!("Public {keyword} {}(", d.proc_ident()))
            {
                continue;
            }
            out.push(Entry {
                module: md,
                def: d,
                result,
                name: format!("RASTB_{}", out.len() + 1),
            });
        }
    }
    out
}

/// The code of the module `RAS_TestBridge` (without the `Attribute VB_Name` line); `None` when
/// there is nothing it could call.
pub fn module_code(prog: &Program, files: &[OutputFile]) -> Option<String> {
    let entries = plan(prog, files);
    if entries.is_empty() {
        return None;
    }
    let mut code = String::from(
        "Option Explicit\r\n\r\n' The calls of `ras test --excel` into the project (written into its copy of the workbook only).\r\n",
    );
    for e in &entries {
        code.push_str(&procedure(e));
    }
    Some(code)
}

/// What the run time needs to call the bridge: `{ "functions": [{ "module", "name", "macro",
/// "min", "max" }], "modules": [...] }`. `module` is the JavaScript file of the module
/// (`./MainModule.js`), `name` the exported function, `macro` the procedure of the bridge;
/// `modules` are the files of all the modules of the project (what a test file may use only
/// through the bridge). `None` when the bridge calls nothing.
pub fn calls(prog: &Program, files: &[OutputFile]) -> Option<serde_json::Value> {
    let entries = plan(prog, files);
    // The test files that run as VBA (`crate::testvba`): file → `Module.Main`; the others: why not.
    let mut vba_tests = serde_json::Map::new();
    let mut vba_reasons = serde_json::Map::new();
    for (m, md) in prog.modules.iter().enumerate() {
        if !prog.is_test_file(m) {
            continue;
        }
        match crate::testvba::unsupported(prog, m) {
            None => {
                vba_tests.insert(md.rel_path.clone(), format!("{}.Main", md.vba_name).into());
            }
            Some(why) => {
                vba_reasons.insert(md.rel_path.clone(), why.into());
            }
        }
    }
    if entries.is_empty() && vba_tests.is_empty() {
        return None;
    }
    let functions: Vec<serde_json::Value> = entries
        .iter()
        .map(|e| {
            serde_json::json!({
                "module": format!("./{}.js", crate::js::js_key(e.module)),
                "name": crate::js::fn_js_name(e.def),
                "macro": e.name,
                "min": e.def.required_params(),
                "max": e.def.params.len(),
            })
        })
        .collect();
    let modules: Vec<String> = prog
        .modules
        .iter()
        .filter(|m| m.kind == ModuleKind::User && !m.is_test())
        .map(|m| format!("./{}.js", crate::js::js_key(m)))
        .collect();
    Some(
        serde_json::json!({ "functions": functions, "modules": modules, "vbaTests": vba_tests, "vbaReasons": vba_reasons }),
    )
}

/// `Public Function RASTB_<n>(n, a1, …)`: calls the function with the first `n` arguments.
fn procedure(e: &Entry) -> String {
    let d = e.def;
    let name = &e.name;
    let target = format!("{}.{}", e.module.vba_name, d.proc_ident());
    let mut s = String::new();
    let params: String = (1..=d.params.len())
        .map(|i| format!(", Optional ByVal a{i} As Variant"))
        .collect();
    s.push_str(&format!(
        "\r\nPublic Function {name}(ByVal n As Long{params}) As Variant\r\n"
    ));
    s.push_str("    Dim r(0 To 1) As Variant\r\n");
    s.push_str("    Dim e As Object\r\n");
    s.push_str("    On Error GoTo RAS_Failed\r\n");
    // The project's initialisation, as for a macro (spec §12.3, §12.4).
    s.push_str(&format!("    RAS_Enter \"{target}\", 1&\r\n"));
    s.push_str("    Select Case n\r\n");
    for n in d.required_params()..=d.params.len() {
        let args = (1..=n)
            .map(|i| format!("a{i}"))
            .collect::<Vec<_>>()
            .join(", ");
        let call = format!("{target}({args})");
        let line = match e.result {
            None => format!("Call {call}"),
            Some(Pass::Value) => format!("r(1) = {call}"),
            Some(Pass::Object) => format!("Set r(1) = {call}"),
            Some(Pass::Variant) => format!("RAS_Assign r(1), {call}"),
        };
        s.push_str(&format!("    Case {n}\r\n        {line}\r\n"));
    }
    s.push_str("    End Select\r\n");
    s.push_str("    r(0) = 0&\r\n");
    s.push_str("    RAS_Leave\r\n");
    s.push_str(&format!("    {name} = r\r\n"));
    s.push_str("    Exit Function\r\n");
    s.push_str("RAS_Failed:\r\n");
    // (An error the function's own handlers recorded keeps the place it came from.)
    s.push_str("    RAS_ErrCapture Err.Number, Err.Source, Err.Description, Erl, \"\"\r\n");
    s.push_str("    Set e = RAS_CaughtError()\r\n");
    s.push_str("    RAS_Leave\r\n");
    s.push_str(&format!(
        "    {name} = Array(1&, e.code, e.source, e.description, e.rasFile, e.rasLine)\r\n"
    ));
    s.push_str("End Function\r\n");
    s
}
