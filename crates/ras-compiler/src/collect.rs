//! Declaration collection: parses every source file, allocates definitions,
//! resolves imports and signatures. Function bodies are checked in `check.rs`.

use std::collections::HashMap;
use std::path::PathBuf;
use std::rc::Rc;

use ras_syntax::ast::{self, ExprKind, InlineMode, Item, PassMode, Span, TypeRef, Visibility};

use crate::config::{Config, Context};
use crate::diag::{Diagnostic, Severity};
use crate::model::*;

#[derive(Clone)]
pub struct SourceInput {
    pub path: PathBuf,
    pub rel_path: String,
    /// Import key (`strutil`, `sub/util`, `win32`).
    pub key: String,
    pub kind: ModuleKind,
    pub text: String,
}

/// Converts a file stem to a VBA module name (`str_util` → `StrUtil`, `report` → `Report`).
/// The bounds of an array field of fixed size, from `@bounds lower upper [lower upper …]` in its
/// doc comment (what VBA's `ax(0 To 3)` of a `Type` becomes).
pub fn field_bounds(doc: Option<&str>) -> Option<Vec<(i64, i64)>> {
    let doc = doc?;
    let at = doc.find("@bounds")?;
    let numbers: Vec<i64> = doc[at + "@bounds".len()..]
        .split_whitespace()
        .map_while(|w| w.parse::<i64>().ok())
        .collect();
    if numbers.is_empty() || numbers.len() % 2 != 0 {
        return None;
    }
    Some(numbers.chunks(2).map(|c| (c[0], c[1])).collect())
}

pub fn vba_module_name(key: &str) -> String {
    let stem = key.rsplit('/').next().unwrap_or(key);
    let mut out = String::new();
    let mut upper = true;
    for c in stem.chars() {
        if c == '_' || c == '-' || c == '.' || c == ' ' {
            upper = true;
            continue;
        }
        if upper {
            out.extend(c.to_uppercase());
            upper = false;
        } else {
            out.push(c);
        }
    }
    if out.is_empty() || out.chars().next().is_some_and(|c| c.is_ascii_digit()) {
        out.insert_str(0, "Mod");
    }
    let out: String = out.chars().take(31).collect();
    // `circle.ras` must not become a module named `Circle` (a syntax error wherever it is referenced).
    if crate::names::is_reserved(&out) {
        format!("{out}_")
    } else {
        out
    }
}

/// Evaluates a constant integer expression (enum values, array sizes).
pub fn const_int(e: &ast::Expr) -> Option<i128> {
    match &e.kind {
        ExprKind::Int { value, .. } => Some(*value),
        ExprKind::Paren(inner) => const_int(inner),
        ExprKind::Unary {
            op: ast::UnaryOp::Neg,
            operand,
        } => const_int(operand).map(|v| -v),
        ExprKind::Unary {
            op: ast::UnaryOp::Plus,
            operand,
        } => const_int(operand),
        ExprKind::Unary {
            op: ast::UnaryOp::BitNot,
            operand,
        } => const_int(operand).map(|v| !v),
        ExprKind::Binary { op, lhs, rhs } => {
            let (a, b) = (const_int(lhs)?, const_int(rhs)?);
            match op {
                ast::BinaryOp::Add => a.checked_add(b),
                ast::BinaryOp::Sub => a.checked_sub(b),
                ast::BinaryOp::Mul => a.checked_mul(b),
                ast::BinaryOp::Div if b != 0 => Some(a / b),
                ast::BinaryOp::Rem if b != 0 => Some(a % b),
                ast::BinaryOp::BitOr => Some(a | b),
                ast::BinaryOp::BitAnd => Some(a & b),
                ast::BinaryOp::BitXor => Some(a ^ b),
                ast::BinaryOp::Shl if (0..64).contains(&b) => Some(a << b),
                ast::BinaryOp::Shr if (0..64).contains(&b) => Some(a >> b),
                _ => None,
            }
        }
        _ => None,
    }
}

struct Collector {
    prog: Program,
    fn_decls: Vec<(FnId, Option<ClassId>)>,
    class_decls: Vec<(ClassId, ClassAst)>,
    var_decls: Vec<(VarId, Rc<ast::VarDecl>)>,
    struct_decls: Vec<(StructId, Rc<ast::StructDecl>)>,
    alias_decls: Vec<(ModuleId, Rc<ast::TypeAlias>)>,
    /// Namespace currently being declared, and the namespace of each function / variable.
    cur_ns: Option<String>,
    fn_ns: HashMap<FnId, String>,
    var_ns: HashMap<VarId, String>,
}

enum ClassAst {
    Class(Rc<ast::ClassDecl>),
    Interface(Rc<ast::InterfaceDecl>),
}

/// Where a top-level name of a module is registered.
#[derive(Clone)]
enum Target {
    /// Module scope (user / std modules).
    Module(ModuleId),
    /// Global scope (top level of a `.d.ras` file).
    Global,
    /// Host namespace (`declare namespace Excel { ... }`).
    Namespace(String),
}

pub fn collect(inputs: Vec<SourceInput>, config: Config, context: Context) -> Program {
    let mut c = Collector {
        prog: Program {
            config,
            context,
            ..Default::default()
        },
        fn_decls: Vec::new(),
        class_decls: Vec::new(),
        var_decls: Vec::new(),
        struct_decls: Vec::new(),
        alias_decls: Vec::new(),
        cur_ns: None,
        fn_ns: HashMap::new(),
        var_ns: HashMap::new(),
    };
    for input in inputs {
        c.add_module(input);
    }
    c.check_module_names();
    for m in 0..c.prog.modules.len() {
        c.declare_module_items(m);
    }
    // The files of sheets come first: their code names get the type with the file's members.
    c.add_forms();
    c.add_sheet_code_names();
    c.add_module_names();
    // After the names are in scope: the code refers to `Borders`, the VBA to `Borders_`.
    c.rename_modules_hiding_host_names();
    for m in 0..c.prog.modules.len() {
        c.resolve_imports(m);
    }
    // The extension methods of the bundled libraries (spec §3.2.4).
    for m in 0..c.prog.modules.len() {
        let md = &c.prog.modules[m];
        if md.kind != ModuleKind::Std || !bundled_lib(&md.key).is_some_and(|l| l.2) {
            continue;
        }
        let mut exts: Vec<FnId> = md
            .fns
            .iter()
            .copied()
            .filter(|&f| c.prog.fns[f].is_extension && c.prog.fns[f].exported)
            .collect();
        c.prog.bundled_ext.append(&mut exts);
    }
    // The API of tests, where the module does not declare or import the name itself.
    for m in 0..c.prog.modules.len() {
        if c.prog.modules[m].is_test() {
            for (name, sym) in c.prog.test_globals.clone() {
                c.prog.modules[m].scope.entry(name).or_insert(sym);
            }
        }
    }
    c.resolve_signatures();
    c.add_form_vars();
    c.check_document_names();
    c.prog.cur_namespace = None;
    for m in 0..c.prog.modules.len() {
        if !c.is_bundled_typedef(m) {
            continue;
        }
        for &cid in &c.prog.modules[m].classes.clone() {
            let def = &c.prog.classes[cid];
            let mut spelled: Vec<String> = def
                .fields
                .iter()
                .map(|f| f.vba_name().to_string())
                .collect();
            spelled.extend(
                def.methods
                    .iter()
                    .map(|&f| c.prog.fns[f].vba_name().to_string()),
            );
            for s in spelled {
                c.prog
                    .host_member_spelling
                    .entry(s.to_lowercase())
                    .or_insert(s);
            }
        }
    }
    c.prog
}

impl Collector {
    fn err(
        &mut self,
        module: ModuleId,
        span: Span,
        code: &'static str,
        message: impl Into<String>,
    ) {
        self.prog.diagnostics.push(Diagnostic {
            severity: Severity::Error,
            code,
            message: message.into(),
            module: Some(module),
            span,
        });
    }

    fn warn(
        &mut self,
        module: ModuleId,
        span: Span,
        code: &'static str,
        message: impl Into<String>,
    ) {
        self.prog.diagnostics.push(Diagnostic {
            severity: Severity::Warning,
            code,
            message: message.into(),
            module: Some(module),
            span,
        });
    }

    fn add_module(&mut self, input: SourceInput) {
        let id = self.prog.modules.len();
        let parse = ras_syntax::parse(&input.text);
        for e in &parse.errors {
            self.prog.diagnostics.push(Diagnostic {
                severity: Severity::Error,
                code: "E0001",
                message: e.message.clone(),
                module: Some(id),
                span: e.range,
            });
        }
        let line_starts = line_starts(&input.text);
        let mut info = TypeInfo::default();
        info.expr_types = vec![Type::Error; parse.ast.expr_count as usize];
        // A form's code-behind is the form's code module: its VBA name is the form's name.
        // The file of a sheet (of `ThisWorkbook`) is that document module (spec §12.2).
        let form = match (
            input.key.strip_prefix(FORM_KEY_PREFIX),
            input.key.strip_prefix(OBJECT_KEY_PREFIX),
        ) {
            (Some(name), _) if input.kind == ModuleKind::User => Some((
                name.to_string(),
                FormModule {
                    kind: ObjectKind::Form,
                    decl: self
                        .prog
                        .context
                        .forms
                        .iter()
                        .find(|f| f.name.eq_ignore_ascii_case(name))
                        .cloned(),
                    class: None,
                    ctor: None,
                    result: None,
                    modal: false,
                },
            )),
            (_, Some(name)) if input.kind == ModuleKind::User => {
                let cfg = &self.prog.context;
                let (kind, code_name) = if name.eq_ignore_ascii_case("ThisWorkbook") {
                    (ObjectKind::Workbook, "ThisWorkbook".to_string())
                } else {
                    // The code name as the workbook spells it.
                    (
                        ObjectKind::Sheet,
                        cfg.sheet_code_names
                            .iter()
                            .find(|n| n.to_lowercase() == name.to_lowercase())
                            .cloned()
                            .unwrap_or_else(|| name.to_string()),
                    )
                };
                let controls = cfg
                    .sheet_controls
                    .iter()
                    .find(|d| d.name.to_lowercase() == code_name.to_lowercase())
                    .map(|d| d.controls.clone())
                    .unwrap_or_default();
                Some((
                    code_name.clone(),
                    FormModule {
                        kind,
                        decl: Some(crate::config::FormDecl {
                            name: code_name,
                            controls,
                            resizable: false,
                        }),
                        class: None,
                        ctor: None,
                        result: None,
                        modal: false,
                    },
                ))
            }
            _ => None,
        };
        let vba_name = match &form {
            Some((name, f)) => f
                .decl
                .as_ref()
                .map(|d| d.name.clone())
                .unwrap_or_else(|| name.clone()),
            // A test module is no VBA module: its name only tells the modules apart at run time.
            None if input.kind == ModuleKind::User && input.key.starts_with(TEST_KEY_PREFIX) => {
                format!(
                    "T_{}",
                    input.key[TEST_KEY_PREFIX.len()..]
                        .chars()
                        .map(|c| if c.is_alphanumeric() { c } else { '_' })
                        .collect::<String>()
                )
            }
            // The bundled library would take a name a project may well use for its own module.
            None if input.kind == ModuleKind::Std && input.key == VALIDATION_MODULE => {
                "RAS_Validation".to_string()
            }
            None if input.kind == ModuleKind::Std && input.key == DIALOG_MODULE => {
                "RAS_Dialogs".to_string()
            }
            None if input.kind == ModuleKind::Std && bundled_lib(&input.key).is_some() => {
                bundled_lib(&input.key)
                    .map(|l| l.1.to_string())
                    .unwrap_or_default()
            }
            None if input.kind == ModuleKind::Std
                && COMPOSITES.iter().any(|c| c.module == input.key) =>
            {
                COMPOSITES
                    .iter()
                    .find(|c| c.module == input.key)
                    .map(|c| c.vba_module.to_string())
                    .unwrap_or_default()
            }
            None => {
                // `Equipment.ras` that declares `class Equipment`: the class module takes the
                // name, the standard module of the file is `Equipment_`.
                let name = vba_module_name(&input.key);
                let lower = name.to_lowercase();
                let declares_class = parse.ast.items.iter().any(|item| {
                    matches!(item, ast::Item::Class(c) if c.name.text.to_lowercase() == lower)
                });
                if declares_class && input.kind == ModuleKind::User {
                    format!("{name}_")
                } else {
                    name
                }
            }
        };
        self.prog.modules.push(ModuleData {
            id,
            path: input.path,
            rel_path: input.rel_path,
            vba_name,
            key: input.key,
            kind: input.kind,
            text: Rc::from(input.text),
            ast: Rc::new(parse.ast),
            scope: HashMap::new(),
            exports: HashMap::new(),
            ext_methods: Vec::new(),
            info,
            main_fn: None,
            init_fn: None,
            fns: Vec::new(),
            classes: Vec::new(),
            enums: Vec::new(),
            structs: Vec::new(),
            vars: Vec::new(),
            imports: Vec::new(),
            raw_vba: Vec::new(),
            line_starts,
            form: form.map(|f| f.1),
        });
    }

    /// A standard module named like a type of Excel, Office or VBA (`Borders.ras`, `Shapes.ras`)
    /// or a function of VBA (`Format.ras`) hides it in the whole project: `Dim b As Borders` and
    /// `Format$(…)` in the runtime then do not compile. Such a module gets a `_` (`Borders_`), as
    /// a reserved word does.
    fn rename_modules_hiding_host_names(&mut self) {
        let mut hidden: std::collections::HashSet<String> = std::collections::HashSet::new();
        for def in &self.prog.classes {
            if def.kind == ClassKind::Host
                && matches!(
                    def.namespace.as_deref(),
                    None | Some("Excel" | "VBA" | "Office")
                )
            {
                hidden.insert(def.name.to_lowercase());
            }
        }
        for def in &self.prog.enums {
            if def.host && !def.late_bound {
                hidden.insert(def.name.to_lowercase());
            }
        }
        for m in 0..self.prog.modules.len() {
            let md = &self.prog.modules[m];
            if md.kind != ModuleKind::User || md.form.is_some() || md.is_test() {
                continue;
            }
            let lower = md.vba_name.to_lowercase();
            if hidden.contains(&lower) || crate::names::is_vba_global(&lower) {
                self.prog.modules[m].vba_name.push('_');
            }
        }
    }

    fn check_module_names(&mut self) {
        let mut seen: HashMap<String, ModuleId> = HashMap::new();
        for m in 0..self.prog.modules.len() {
            if self.prog.modules[m].kind == ModuleKind::TypeDef {
                continue;
            }
            let lower = self.prog.modules[m].vba_name.to_lowercase();
            // A standard module cannot have the name of a sheet or of the workbook: their code
            // is written in `objects/` (spec §12.1.1).
            if self.prog.modules[m].form.is_none()
                && self.prog.modules[m].kind == ModuleKind::User
                && !self.prog.modules[m].is_test()
            {
                let sheet = self
                    .prog
                    .context
                    .sheet_code_names
                    .iter()
                    .find(|n| n.to_lowercase() == lower)
                    .cloned();
                let document = if lower == "thisworkbook" {
                    Some("ThisWorkbook".to_string())
                } else {
                    sheet
                };
                if let Some(doc) = document {
                    let name = &self.prog.modules[m].vba_name;
                    let msg = if ras_i18n::is_ja() {
                        format!(
                            "VBA モジュール名 `{}` が{}と重複します。{}のコードは `objects/{doc}.ras` に書きます（`src/` のファイルは標準モジュールになります）",
                            name,
                            if doc == "ThisWorkbook" { "ブックのモジュール `ThisWorkbook` ".to_string() } else { format!("シートのコード名 `{doc}` ") },
                            if doc == "ThisWorkbook" { "ブック" } else { "シート" }
                        )
                    } else {
                        format!(
                            "The VBA module name `{}` collides with {}. The code of the {} goes in `objects/{doc}.ras` (files in `src/` become standard modules)",
                            name,
                            if doc == "ThisWorkbook" { "the workbook module `ThisWorkbook`".to_string() } else { format!("the sheet code name `{doc}`") },
                            if doc == "ThisWorkbook" { "workbook" } else { "sheet" }
                        )
                    };
                    self.err(m, Span::default(), "E0102", msg);
                    continue;
                }
            }
            if let Some(&other) = seen.get(&lower) {
                let msg = ras_i18n::trf!(
                    "VBA モジュール名 `{}` が `{}` と重複します（VBA のモジュール名は大文字小文字を区別せず、プロジェクト内で一意である必要があります）",
                    "The VBA module name `{}` collides with `{}` (VBA module names are case-insensitive and must be unique within the project)",
                    self.prog.modules[m].vba_name, self.prog.modules[other].rel_path
                );
                self.err(m, Span::default(), "E0102", msg);
            } else {
                seen.insert(lower, m);
            }
        }
    }

    fn register(
        &mut self,
        module: ModuleId,
        target: &Target,
        name: &ast::Ident,
        sym: Sym,
        exported: bool,
    ) {
        if name.text.is_empty() {
            return;
        }
        let previous = match target {
            Target::Module(m) => {
                let md = &mut self.prog.modules[*m];
                let previous = md.scope.insert(name.text.clone(), sym.clone());
                if exported {
                    md.exports.insert(name.text.clone(), sym);
                }
                previous
            }
            Target::Global if self.prog.modules[module].key == TEST_DEFS_MODULE => {
                self.prog.test_globals.insert(name.text.clone(), sym)
            }
            Target::Global => self.prog.globals.insert(name.text.clone(), sym),
            Target::Namespace(ns) => self
                .prog
                .namespaces
                .entry(ns.clone())
                .or_default()
                .insert(name.text.clone(), sym),
        };
        if let Some(previous) = previous {
            // Where it was declared first.
            if let Some((at_module, at)) = self.prog.sym_location(&previous) {
                self.prog.related.push(crate::diag::Related {
                    module,
                    start: u32::from(name.span.start()),
                    code: "E0101",
                    at_module,
                    at,
                    message: ras_i18n::trf!(
                        "`{}` の最初の宣言",
                        "the first declaration of `{}`",
                        name.text
                    ),
                });
            }
            self.err(
                module,
                name.span,
                "E0101",
                ras_i18n::trf!(
                    "`{}` は既に宣言されています",
                    "`{}` is already declared",
                    name.text
                ),
            );
        }
    }

    /// Registers a module-level accessor: the getter and the setter of a property share its
    /// name, which stands for the one declared first (`Program::accessor_pair` finds the other).
    fn register_accessor(
        &mut self,
        m: ModuleId,
        target: &Target,
        name: &ast::Ident,
        id: FnId,
        exported: bool,
    ) {
        let kind = self.prog.fns[id].accessor;
        let other = match self.prog.modules[m].scope.get(&name.text) {
            Some(Sym::Fn(g)) => Some(*g),
            _ => None,
        };
        let pairs = other.is_some_and(|g| {
            let o = &self.prog.fns[g];
            o.module == m && o.accessor.is_some() && o.accessor != kind
        });
        let twice = self.prog.modules[m].fns.iter().any(|&g| {
            let o = &self.prog.fns[g];
            g != id && o.name == name.text && o.accessor == kind
        });
        if !pairs || twice {
            self.register(m, target, name, Sym::Fn(id), exported);
            return;
        }
        // Exported alone (`get` private, `export set`): the name is exported with this one.
        if exported {
            self.prog.modules[m]
                .exports
                .entry(name.text.clone())
                .or_insert(Sym::Fn(id));
        }
    }

    /// What a form's code-behind cannot contain: it is the code module of the form (an object
    /// module), not a standard module (spec §14.11.2). The same holds for the file of a sheet or
    /// of `ThisWorkbook` (spec §12.2).
    fn check_form_items(&mut self, m: ModuleId, kind: ObjectKind) {
        let ast = self.prog.modules[m].ast.clone();
        for item in &ast.items {
            let (span, what) = match item {
                Item::Stmt(s) if !matches!(s.kind, ast::StmtKind::Empty | ast::StmtKind::Error) => {
                    (
                        s.span,
                        ras_i18n::tr!("トップレベルの文", "top-level statements"),
                    )
                }
                Item::Class(c) => (c.name.span, ras_i18n::tr!("クラス", "classes")),
                Item::Interface(i) => {
                    (i.name.span, ras_i18n::tr!("インターフェイス", "interfaces"))
                }
                Item::Struct(s) => (s.name.span, ras_i18n::tr!("構造体", "structs")),
                Item::DeclareModule(d) => (d.span, "`declare module`"),
                // A form's `export let` is a `Public` variable of the form (see `add_form_vars`).
                Item::Var(v)
                    if v.exported && kind == ObjectKind::Form && v.kind == ast::VarKind::Let =>
                {
                    continue
                }
                Item::Var(v) if v.exported && kind == ObjectKind::Form => (
                    v.name.span,
                    ras_i18n::tr!("`export` した定数", "exported constants"),
                ),
                Item::Var(v) if v.exported => (
                    v.name.span,
                    ras_i18n::tr!("`export` した変数", "exported variables"),
                ),
                Item::Enum(e) if e.exported => (
                    e.name.span,
                    ras_i18n::tr!("`export` した列挙型", "exported enums"),
                ),
                Item::TypeAlias(a) if a.exported => (
                    a.name.span,
                    ras_i18n::tr!("`export` した型エイリアス", "exported type aliases"),
                ),
                _ => continue,
            };
            if kind == ObjectKind::Form {
                self.err(m, span, "E0630", ras_i18n::trf!("フォームのコードビハインドには{what}を書けません（関数・変数・定数・列挙型だけを書けます。共有するものは src/ のモジュールに置いてください）", "A form's code-behind cannot contain {what} (only functions, variables, constants and enums are allowed; put shared code in a module under src/)"));
            } else {
                let file = if kind == ObjectKind::Workbook {
                    ras_i18n::tr!("`ThisWorkbook` のファイル", "The `ThisWorkbook` file")
                } else {
                    ras_i18n::tr!("シートのファイル", "A sheet's file")
                };
                self.err(m, span, "E0650", ras_i18n::trf!("{file}には{what}を書けません（VBA のドキュメントモジュールに置けないためです。関数・変数・定数・列挙型だけを書けます。共有するものは src/ のモジュールに置いてください）", "{file} cannot contain {what}, because a VBA document module cannot hold them. Only functions, variables, constants and enums are allowed; put shared code in a module under src/"));
            }
        }
    }

    /// `export let` of a form's code-behind: a `Public` variable of the form's module, which
    /// other modules read and write as a member of the form (`frmWork.cancelled`, `f.cancelled`;
    /// spec §14.11.2). The member is a field of the form's type; a type left to be inferred
    /// (`Void`) is filled in by the checker.
    fn add_form_vars(&mut self) {
        for m in 0..self.prog.modules.len() {
            let Some(class) = self.prog.modules[m]
                .form
                .as_ref()
                .filter(|f| f.kind == ObjectKind::Form)
                .and_then(|f| f.class)
            else {
                continue;
            };
            for v in self.prog.modules[m].vars.clone() {
                let d = self.prog.vars[v].clone();
                if !d.exported || d.declared || d.is_const {
                    continue;
                }
                let taken = self.prog.classes[class]
                    .fields
                    .iter()
                    .any(|f| f.name.eq_ignore_ascii_case(&d.name))
                    || self.prog.classes[class]
                        .methods
                        .iter()
                        .any(|&f| self.prog.fns[f].name.eq_ignore_ascii_case(&d.name));
                if taken {
                    self.err(m, d.name_span, "E0101", ras_i18n::trf!("`{}` はフォームのコントロールか公開する関数と同じ名前です（`export` する変数には別の名前を付けてください）", "`{}` has the same name as a control of the form or a public function (give the exported variable another name)", d.name));
                    continue;
                }
                // Written from outside the module, which the checker of this module does not see.
                self.prog.vars[v].reassigned = true;
                let ident = crate::names::module_ident(&d.name);
                self.prog.classes[class].fields.push(FieldDef {
                    host_name: (ident != d.name).then_some(ident),
                    name: d.name,
                    ty: d.ty,
                    vis: Visibility::Public,
                    is_static: false,
                    readonly: false,
                    init: None,
                    doc: d.doc,
                    span: d.name_span,
                });
            }
        }
    }

    /// The type of `this` in a form's code-behind: a host class named like the form whose fields
    /// are the controls, extending `MSForms.UserForm`. The form's default instance is a global
    /// of that type, so other modules can write `frmInput.show()`.
    fn add_forms(&mut self) {
        let msforms = self
            .prog
            .namespaces
            .get("MSForms")
            .cloned()
            .unwrap_or_default();
        let host = |name: &str| match msforms.get(name) {
            Some(Sym::Class(c)) => Some(*c),
            _ => None,
        };
        let excel = self
            .prog
            .namespaces
            .get("Excel")
            .cloned()
            .unwrap_or_default();
        for m in 0..self.prog.modules.len() {
            let Some(form) = self.prog.modules[m].form.clone() else {
                continue;
            };
            self.check_form_items(m, form.kind);
            if form.kind != ObjectKind::Form {
                self.add_document(m, &form, &excel, &msforms);
                continue;
            }
            let Some(decl) = form.decl else {
                let msg = ras_i18n::trf!("フォーム `{}` のデザイン（forms/{}.form.json）が見つかりません。`ras form new` で作るか、ブックから `ras form pull` で取り出してください", "The design of the form `{}` (forms/{}.form.json) was not found. Create it with `ras form new` or extract it from the workbook with `ras form pull`.", self.prog.modules[m].vba_name, self.prog.modules[m].vba_name);
                self.err(m, Span::default(), "E0631", msg);
                continue;
            };
            let ident = ast::Ident {
                text: decl.name.clone(),
                span: Span::default(),
            };
            let id = self.alloc_class(
                m,
                &ident,
                ClassKind::Host,
                true,
                Some(ras_i18n::trf!(
                    "ユーザーフォーム `{}`（forms/{}.form.json）。",
                    "The user form `{}` (forms/{}.form.json).",
                    decl.name,
                    decl.name
                )),
                &Target::Global,
            );
            // `alloc_class` lists the class under the module; it is not emitted (a host class).
            self.prog.classes[id].extends = host("UserForm")
                .map(|c| Type::Class(c, Vec::new()))
                .into_iter()
                .collect();
            let mut fields = Vec::new();
            for control in &decl.controls {
                let ty = match control.control_type.as_str() {
                    t if t.eq_ignore_ascii_case("Control") || t.is_empty() => Type::Object,
                    // Labels on the form, operated through the bundled class (spec §14.11.13).
                    t if composite(t).is_some() => match composite_class(&self.prog, t) {
                        Some(c) => Type::Class(c, Vec::new()),
                        None => Type::Object,
                    },
                    t => match msforms.iter().find(|(k, _)| k.eq_ignore_ascii_case(t)) {
                        Some((_, Sym::Class(c))) => Type::Class(*c, Vec::new()),
                        _ => Type::Object,
                    },
                };
                if fields
                    .iter()
                    .any(|f: &FieldDef| f.name.eq_ignore_ascii_case(&control.name))
                {
                    continue;
                }
                fields.push(FieldDef {
                    name: control.name.clone(),
                    host_name: None,
                    ty,
                    vis: Visibility::Public,
                    is_static: false,
                    readonly: true,
                    init: None,
                    doc: Some(ras_i18n::trf!(
                        "{}（{}）",
                        "{} ({})",
                        control.control_type,
                        control.name
                    )),
                    span: Span::default(),
                });
            }
            self.prog.classes[id].fields = fields;
            // Public functions of the code-behind are members of the form.
            let exported: Vec<FnId> = self.prog.modules[m]
                .fns
                .iter()
                .copied()
                .filter(|&f| {
                    self.prog.fns[f].exported
                        && matches!(
                            self.prog.fns[f].kind,
                            FnKind::Free | FnKind::Host { class: None }
                        )
                })
                .collect();
            self.prog.classes[id].methods = exported;
            // `function constructor(...)`: the arguments of `new frmInput(...)` (spec §14.11.9).
            let ctor = self.prog.modules[m].fns.iter().copied().find(|&f| {
                let d = &self.prog.fns[f];
                d.name == "constructor" && matches!(d.kind, FnKind::Free) && !d.is_extension
            });
            if let Some(f) = ctor {
                let d = self.prog.fns[f].clone();
                let span = d.name_span;
                if d.exported {
                    self.err(m, span, "E0633", ras_i18n::tr!("フォームの `constructor` は `export` せずに書いてください（`new フォーム名(...)` で呼ばれます）", "Do not `export` a form's `constructor` (it is called by `new FormName(...)`)"));
                }
                if !d.type_params.is_empty() {
                    self.err(
                        m,
                        span,
                        "E0633",
                        ras_i18n::tr!(
                            "フォームの `constructor` に型パラメーターは付けられません",
                            "A form's `constructor` cannot have type parameters"
                        ),
                    );
                }
                if d.decl.as_ref().is_some_and(|x| x.ret.is_some()) {
                    self.err(
                        m,
                        span,
                        "E0633",
                        ras_i18n::tr!(
                            "フォームの `constructor` に戻り値の型は書けません",
                            "A form's `constructor` cannot have a return type"
                        ),
                    );
                }
            }
            if let Some(f) = self.prog.modules[m].form.as_mut() {
                f.class = Some(id);
                f.ctor = ctor;
            }
            // The default instance, visible everywhere by the form's name.
            let var = self.prog.vars.len();
            self.prog.vars.push(VarDef {
                id: var,
                module: m,
                name: decl.name.clone(),
                host_name: None,
                ty: Type::Class(id, Vec::new()),
                is_const: true,
                exported: false,
                declared: true,
                init: None,
                const_value: None,
                doc: Some(ras_i18n::trf!(
                    "ユーザーフォーム `{}` の既定のインスタンス。",
                    "The default instance of the user form `{}`.",
                    decl.name
                )),
                name_span: Span::default(),
                used_outside_main: false,
                reassigned: false,
            });
            if self.prog.globals.contains_key(&decl.name) {
                let msg = ras_i18n::trf!(
                    "フォーム名 `{}` は既に宣言されている名前と重複します",
                    "The form name `{}` collides with a name already declared",
                    decl.name
                );
                self.err(m, Span::default(), "E0101", msg);
            } else {
                self.prog.globals.insert(decl.name.clone(), Sym::Var(var));
            }
        }
    }

    /// The type of `this` in the file of a sheet or of `ThisWorkbook` (spec §12.2): a host class
    /// extending `Excel.Worksheet` (`Excel.Workbook`) whose fields are the ActiveX controls on the
    /// sheet (spec §12.2.1) and whose methods are the file's `export function`s. The sheet's code
    /// name (`thisWorkbook`) is a global of that type, so other modules can write
    /// `Sheet1.clearInput()`.
    fn add_document(
        &mut self,
        m: ModuleId,
        form: &FormModule,
        excel: &HashMap<String, Sym>,
        msforms: &HashMap<String, Sym>,
    ) {
        let Some(decl) = form.decl.clone() else {
            return;
        };
        let workbook = form.kind == ObjectKind::Workbook;
        if !workbook {
            let known = &self.prog.context.sheet_code_names;
            if !known.is_empty()
                && !known
                    .iter()
                    .any(|n| n.to_lowercase() == decl.name.to_lowercase())
            {
                let msg = ras_i18n::trf!(
                    "`{}`: ブックにコード名 `{}` のワークシートがありません。コード名は、シートの見出しの名前ではなく、VBE のプロジェクトに表示される名前です（ブックのシート: {}）。シートのコード名を変えたときは、ファイル名も変えてください",
                    "`{}`: the workbook has no worksheet with the code name `{}`. The code name is the name shown in the VBE project, not the name on the sheet tab (sheets in the workbook: {}). When you change a sheet's code name, rename the file too.",
                    self.prog.modules[m].rel_path,
                    decl.name,
                    known.join(", ")
                );
                self.err(m, Span::default(), "E0610", msg);
            }
        }
        let base = match excel.get(if workbook { "Workbook" } else { "Worksheet" }) {
            Some(Sym::Class(c)) => Some(*c),
            _ => None,
        };
        let doc = if workbook {
            ras_i18n::tr!(
                "ブックのモジュール（objects/ThisWorkbook.ras）。",
                "The workbook module (objects/ThisWorkbook.ras).",
            )
            .to_string()
        } else {
            ras_i18n::trf!(
                "シート `{}` のモジュール（objects/{}.ras）。",
                "The module of the sheet `{}` (objects/{}.ras).",
                decl.name,
                decl.name
            )
        };
        let ident = ast::Ident {
            text: decl.name.clone(),
            span: Span::default(),
        };
        let id = self.alloc_class(
            m,
            &ident,
            ClassKind::Host,
            true,
            Some(doc.clone()),
            &Target::Global,
        );
        self.prog.classes[id].extends = base
            .map(|c| Type::Class(c, Vec::new()))
            .into_iter()
            .collect();
        let mut fields: Vec<FieldDef> = Vec::new();
        for control in &decl.controls {
            let ty = match msforms
                .iter()
                .find(|(k, _)| k.eq_ignore_ascii_case(&control.control_type))
            {
                Some((_, Sym::Class(c))) => Type::Class(*c, Vec::new()),
                _ => Type::Object,
            };
            if fields
                .iter()
                .any(|f| f.name.eq_ignore_ascii_case(&control.name))
            {
                continue;
            }
            fields.push(FieldDef {
                name: control.name.clone(),
                host_name: None,
                ty,
                vis: Visibility::Public,
                is_static: false,
                readonly: true,
                init: None,
                doc: Some(ras_i18n::trf!(
                    "シートの上のコントロール {}（{}）",
                    "The control {} on the sheet ({})",
                    control.name,
                    if control.control_type.is_empty() {
                        "ActiveX"
                    } else {
                        control.control_type.as_str()
                    }
                )),
                span: Span::default(),
            });
        }
        self.prog.classes[id].fields = fields;
        let exported: Vec<FnId> = self.prog.modules[m]
            .fns
            .iter()
            .copied()
            .filter(|&f| {
                // (A `declare function` of the file is a procedure of a `vba` block, spec §14.7.4.)
                self.prog.fns[f].exported
                    && matches!(
                        self.prog.fns[f].kind,
                        FnKind::Free | FnKind::Host { class: None }
                    )
            })
            .collect();
        self.prog.classes[id].methods = exported;
        if let Some(f) = self.prog.modules[m].form.as_mut() {
            f.class = Some(id);
        }
        // The global the sheet (workbook) is referred to by gets the type with these members.
        let global = if workbook {
            "thisWorkbook".to_string()
        } else {
            decl.name.clone()
        };
        match self.prog.globals.get(&global).cloned() {
            Some(Sym::Var(v)) => self.prog.vars[v].ty = Type::Class(id, Vec::new()),
            Some(_) => {
                let msg = ras_i18n::trf!(
                    "シートのコード名 `{}` は既に宣言されている名前と重複します",
                    "The sheet code name `{}` collides with a name already declared",
                    decl.name
                );
                self.err(m, Span::default(), "E0101", msg);
            }
            None => {
                let var = self.prog.vars.len();
                self.prog.vars.push(VarDef {
                    id: var,
                    module: m,
                    name: global.clone(),
                    host_name: if workbook {
                        Some("ThisWorkbook".into())
                    } else {
                        None
                    },
                    ty: Type::Class(id, Vec::new()),
                    is_const: true,
                    exported: false,
                    declared: true,
                    init: None,
                    const_value: None,
                    doc: Some(doc),
                    name_span: Span::default(),
                    used_outside_main: false,
                    reassigned: false,
                });
                self.prog.globals.insert(global, Sym::Var(var));
            }
        }
    }

    /// Functions and variables of a sheet's (the workbook's) file named like a member of the
    /// sheet (workbook) or a control on it: `Sheet1.name` would be either (spec §12.2, `E0651`).
    fn check_document_names(&mut self) {
        for m in 0..self.prog.modules.len() {
            let Some(doc) = self.prog.modules[m].document().cloned() else {
                continue;
            };
            let Some(class) = doc.class else { continue };
            // The global keeps the type with the file's members, whatever its declaration says
            // (`declare const ThisWorkbook: Excel.Workbook`).
            let global = if doc.kind == ObjectKind::Workbook {
                "thisWorkbook".to_string()
            } else {
                self.prog.modules[m].vba_name.clone()
            };
            if let Some(Sym::Var(v)) = self.prog.globals.get(&global).cloned() {
                self.prog.vars[v].ty = Type::Class(class, Vec::new());
            }
            // Members of the sheet: those of `Excel.Worksheet` and what it extends, and the controls.
            let mut members: HashMap<String, String> = HashMap::new();
            let mut pending: Vec<ClassId> = self.prog.classes[class]
                .extends
                .iter()
                .filter_map(|t| {
                    if let Type::Class(c, _) = t {
                        Some(*c)
                    } else {
                        None
                    }
                })
                .collect();
            let mut seen: Vec<ClassId> = Vec::new();
            while let Some(c) = pending.pop() {
                if seen.contains(&c) {
                    continue;
                }
                seen.push(c);
                let def = &self.prog.classes[c];
                for f in &def.fields {
                    members
                        .entry(f.name.to_lowercase())
                        .or_insert_with(|| f.name.clone());
                }
                for &f in &def.methods {
                    let name = &self.prog.fns[f].name;
                    members
                        .entry(name.to_lowercase())
                        .or_insert_with(|| name.clone());
                }
                pending.extend(def.extends.iter().filter_map(|t| {
                    if let Type::Class(c, _) = t {
                        Some(*c)
                    } else {
                        None
                    }
                }));
            }
            for f in &self.prog.classes[class].fields {
                members
                    .entry(f.name.to_lowercase())
                    .or_insert_with(|| f.name.clone());
            }
            let what = if doc.kind == ObjectKind::Workbook {
                ras_i18n::tr!("ブック", "workbook")
            } else {
                ras_i18n::tr!("シート", "sheet")
            };
            let mut bad: Vec<(Span, String, String)> = Vec::new();
            for &f in &self.prog.modules[m].fns {
                let d = &self.prog.fns[f];
                if matches!(d.kind, FnKind::Free) {
                    if let Some(member) = members.get(&d.name.to_lowercase()) {
                        bad.push((d.name_span, d.name.clone(), member.clone()));
                    }
                }
            }
            for &v in &self.prog.modules[m].vars {
                let d = &self.prog.vars[v];
                if d.module == m && d.name_span != Span::default() {
                    if let Some(member) = members.get(&d.name.to_lowercase()) {
                        bad.push((d.name_span, d.name.clone(), member.clone()));
                    }
                }
            }
            for (span, name, member) in bad {
                self.err(m, span, "E0651", ras_i18n::trf!("`{name}` は{what}のメンバー `{member}` と同じ名前です。別の名前にしてください（`{}.{member}` や `this.{member}` がどちらを指すか決まらなくなります）", "`{name}` has the same name as the {what} member `{member}`. Use a different name (otherwise it is ambiguous what `{}.{member}` and `this.{member}` refer to)", doc.decl.as_ref().map(|d| d.name.as_str()).unwrap_or("this")));
            }
        }
    }

    fn declare_module_items(&mut self, m: ModuleId) {
        let ast = self.prog.modules[m].ast.clone();
        let is_typedef = self.prog.modules[m].kind == ModuleKind::TypeDef;
        // The names of a module of `vba/` are imported, not global (spec §14.7).
        let vba_module = self.prog.modules[m]
            .key
            .strip_prefix("vba:")
            .map(str::to_string);
        let target = if is_typedef && vba_module.is_none() {
            Target::Global
        } else {
            Target::Module(m)
        };
        let mut main_stmts: Vec<ast::Stmt> = Vec::new();
        let mut has_exec = false;
        for item in &ast.items {
            match item {
                Item::Stmt(s) => {
                    if !matches!(s.kind, ast::StmtKind::Empty | ast::StmtKind::Error) {
                        has_exec = true;
                    }
                    main_stmts.push(s.clone());
                }
                Item::Var(v) => {
                    self.declare_var(m, &target, v, is_typedef);
                    if !is_typedef {
                        main_stmts.push(ast::Stmt {
                            kind: ast::StmtKind::Var(v.clone()),
                            span: v.span,
                        });
                    }
                }
                other => self.declare_item(m, &target, other, is_typedef),
            }
        }
        // Their procedures, constants and variables are called through the module
        // (`Module1.Foo`): another module of the workbook may have a procedure of the same name.
        if let Some(module) = &vba_module {
            for f in self.prog.modules[m].fns.clone() {
                let d = &mut self.prog.fns[f];
                d.host_name = Some(format!("{module}.{}", crate::vba2ras::vba_name_of(&d.name)));
            }
            for v in 0..self.prog.vars.len() {
                let d = &mut self.prog.vars[v];
                if d.module == m {
                    d.host_name =
                        Some(format!("{module}.{}", crate::vba2ras::vba_name_of(&d.name)));
                }
            }
        }
        let has_decls = ast.items.iter().any(|i| {
            matches!(
                i,
                Item::Fn(_) | Item::Accessor(_) | Item::Class(_) | Item::Interface(_)
            )
        });
        let only_vars = !has_decls
            && ast
                .items
                .iter()
                .any(|i| matches!(i, Item::Var(v) if v.init.is_some() && !v.declared))
            && !ast
                .items
                .iter()
                .any(|i| matches!(i, Item::Var(v) if v.exported));
        let is_form = self.prog.modules[m].form.is_some();
        if (has_exec || (only_vars && !is_form)) && !is_typedef && !is_form {
            // Script style: top-level statements become `Public Sub Main()`.
            let span = main_stmts.first().map(|s| s.span).unwrap_or_default();
            let decl = ast::FnDecl {
                decorators: Vec::new(),
                doc: None,
                exported: true,
                declared: false,
                inline: InlineMode::Default,
                name: ast::Ident {
                    text: "Main".into(),
                    span: Span::empty(span.start()),
                },
                type_params: Vec::new(),
                params: Vec::new(),
                ret: None,
                body: Some(ast::Block {
                    stmts: main_stmts,
                    span,
                }),
                span,
            };
            let name = decl.name.clone();
            let id = self.alloc_fn(m, Rc::new(decl), FnKind::Main, None, Visibility::Public);
            self.prog.fns[id].ret = Some(Type::Void);
            self.prog.modules[m].main_fn = Some(id);
            if self.prog.modules[m].scope.contains_key("Main") {
                self.err(m, span, "E0103", ras_i18n::tr!("トップレベルの文は `Main` という Sub にまとめられますが、`Main` は既に宣言されています", "Top-level statements are gathered into a Sub named `Main`, but `Main` is already declared"));
            } else {
                self.register(m, &target, &name, Sym::Fn(id), true);
            }
        } else if !is_typedef
            && main_stmts.iter().any(
                |s| matches!(&s.kind, ast::StmtKind::Var(v) if v.init.is_some() && !v.declared),
            )
        {
            // Top-level variables with initializers: run them once from the module initializer.
            let span = main_stmts.first().map(|s| s.span).unwrap_or_default();
            let decl = ast::FnDecl {
                decorators: Vec::new(),
                doc: None,
                exported: false,
                declared: false,
                inline: InlineMode::NoInline,
                name: ast::Ident {
                    text: "RAS_ModInit".into(),
                    span: Span::empty(span.start()),
                },
                type_params: Vec::new(),
                params: Vec::new(),
                ret: None,
                body: Some(ast::Block {
                    stmts: main_stmts,
                    span,
                }),
                span,
            };
            let id = self.alloc_fn(m, Rc::new(decl), FnKind::ModInit, None, Visibility::Public);
            self.prog.fns[id].ret = Some(Type::Void);
            self.prog.modules[m].init_fn = Some(id);
        }
    }

    /// The bundled type definitions are written with the type libraries' spelling (`Cells`).
    fn is_bundled_typedef(&self, m: ModuleId) -> bool {
        let md = &self.prog.modules[m];
        md.kind == ModuleKind::TypeDef && md.rel_path.starts_with("<stdlib>/")
    }

    /// RAS name of a host member / global declared as `name` in module `m`, and the
    /// type-library spelling to emit when the two differ (spec §15.3.1).
    fn host_names(&self, m: ModuleId, name: &str, global: bool) -> (String, Option<String>) {
        if !self.is_bundled_typedef(m) {
            return (name.to_string(), None);
        }
        let js = crate::names::js_name(name);
        // A global cannot be spelled like a keyword (`Switch`); a member can (`range.delete()`).
        if js == name || (global && crate::names::is_ras_keyword(&js)) {
            return (name.to_string(), None);
        }
        (js, Some(name.to_string()))
    }

    /// `name` as it is registered in a scope: with the RAS spelling.
    fn host_ident(&mut self, m: ModuleId, target: &Target, name: &ast::Ident) -> ast::Ident {
        let (js, _) = self.host_names(m, &name.text, true);
        if matches!(target, Target::Global)
            && self.is_bundled_typedef(m)
            && self.prog.modules[m].key != TEST_DEFS_MODULE
        {
            self.prog
                .host_global_names
                .insert(name.text.to_lowercase(), js.clone());
        }
        ast::Ident {
            text: js,
            span: name.span,
        }
    }

    fn alloc_fn(
        &mut self,
        m: ModuleId,
        decl: Rc<ast::FnDecl>,
        kind: FnKind,
        class: Option<ClassId>,
        vis: Visibility,
    ) -> FnId {
        let id = self.prog.fns.len();
        let (name, host_name) = match kind {
            FnKind::Host { class } => self.host_names(m, &decl.name.text, class.is_none()),
            // A function of a bundled library: `RAS_FindAll` (BUNDLED_LIBS).
            FnKind::Free
                if self.prog.modules[m].kind == ModuleKind::Std
                    && bundled_lib(&self.prog.modules[m].key).is_some() =>
            {
                let n = &decl.name.text;
                let mut cs = n.chars();
                let up: String = cs
                    .next()
                    .map(|c| c.to_uppercase().chain(cs).collect())
                    .unwrap_or_default();
                let prefix = bundled_lib(&self.prog.modules[m].key).map_or("", |l| l.3);
                (n.clone(), Some(format!("RAS_{prefix}{up}")))
            }
            // A procedure of a sheet's or the workbook's module named like a hidden member of
            // the object ("このメンバー識別子は既にオブジェクト モジュールの中に存在しています").
            FnKind::Free
                if self.prog.modules[m].form.as_ref().is_some_and(|f| {
                    crate::names::is_hidden_document_member(
                        &decl.name.text,
                        f.kind == ObjectKind::Workbook,
                    ) && f.kind != ObjectKind::Form
                }) =>
            {
                let n = &decl.name.text;
                (n.clone(), Some(format!("{n}_")))
            }
            _ => (decl.name.text.clone(), None),
        };
        self.prog.fns.push(FnDef {
            id,
            module: m,
            name,
            host_name,
            kind,
            exported: decl.exported,
            vis,
            inline: decl.inline,
            type_params: Vec::new(),
            params: Vec::new(),
            accessor: None,
            is_extension: decl.params.first().is_some_and(|p| p.is_this),
            ret: None,
            attrs: FnAttrs::default(),
            doc: decl.doc.clone(),
            name_span: decl.name.span,
            decl: Some(decl),
            locals: Vec::new(),
            calls: Vec::new(),
            var_refs: Vec::new(),
            checked: false,
            has_loops: false,
            inline_blockers: Vec::new(),
            cost: 0,
        });
        self.prog.modules[m].fns.push(id);
        self.fn_decls.push((id, class));
        if let Some(ns) = &self.cur_ns {
            self.fn_ns.insert(id, ns.clone());
        }
        id
    }

    fn declare_var(&mut self, m: ModuleId, target: &Target, v: &ast::VarDecl, is_typedef: bool) {
        let id = self.prog.vars.len();
        let (name, host_name) = if v.declared || is_typedef {
            self.host_names(m, &v.name.text, true)
        } else {
            (v.name.text.clone(), None)
        };
        self.prog.vars.push(VarDef {
            id,
            module: m,
            name,
            host_name,
            ty: Type::Error,
            is_const: v.kind == ast::VarKind::Const,
            exported: v.exported,
            declared: v.declared || is_typedef,
            init: v.init.clone().map(Rc::new),
            const_value: None,
            doc: v.doc.clone(),
            name_span: v.name.span,
            used_outside_main: false,
            reassigned: false,
        });
        self.prog.modules[m].vars.push(id);
        self.var_decls.push((id, Rc::new(v.clone())));
        if let Some(ns) = &self.cur_ns {
            self.var_ns.insert(id, ns.clone());
        }
        if v.kind == ast::VarKind::Using {
            self.err(
                m,
                v.span,
                "E0104",
                ras_i18n::tr!(
                    "`using` は関数の中でのみ使えます",
                    "`using` is only allowed inside a function"
                ),
            );
        }
        let reg_name = self.host_ident(m, target, &v.name);
        self.register(m, target, &reg_name, Sym::Var(id), v.exported);
    }

    fn declare_item(&mut self, m: ModuleId, target: &Target, item: &Item, is_typedef: bool) {
        let type_name = match item {
            Item::Class(c) => Some(&c.name),
            Item::Struct(s) => Some(&s.name),
            Item::Enum(e) => Some(&e.name),
            Item::TypeAlias(a) => Some(&a.name),
            _ => None,
        };
        // A type named like a built-in one could not be written: the built-in one wins.
        if let Some(n) = type_name.filter(|n| is_builtin_type_name(&n.text)) {
            if !matches!(target, Target::Namespace(_)) {
                self.err(
                    m,
                    n.span,
                    "E0110",
                    ras_i18n::trf!(
                        "`{}` は組み込みの型の名前なので、型の名前には使えません",
                        "`{}` is the name of a built-in type and cannot name a type",
                        n.text
                    ),
                );
            }
        }
        match item {
            Item::Fn(f) => {
                let kind = if is_typedef || f.declared {
                    FnKind::Host { class: None }
                } else {
                    FnKind::Free
                };
                if f.body.is_none() && !(is_typedef || f.declared) {
                    self.err(
                        m,
                        f.name.span,
                        "E0105",
                        ras_i18n::tr!("関数の本体がありません", "The function has no body"),
                    );
                }
                let id = self.alloc_fn(m, Rc::new(f.clone()), kind, None, Visibility::Public);
                let reg_name = self.host_ident(m, target, &f.name);
                self.register(m, target, &reg_name, Sym::Fn(id), f.exported);
            }
            Item::Accessor(a) => {
                let f = &a.func;
                // A property of a type definition is `name: T`; one with parameters `name(i): T`.
                if is_typedef || !matches!(target, Target::Module(_)) {
                    self.err(m, f.name.span, "E0155", ras_i18n::tr!("型定義にアクセサー（`get` / `set`）は書けません（プロパティは `name: T`、引数のあるプロパティは `name(index: K): T` と書きます）", "Type definitions cannot contain accessors (`get` / `set`); write a property as `name: T`, and a property with arguments as `name(index: K): T`"));
                    return;
                }
                if f.body.is_none() {
                    self.err(
                        m,
                        f.name.span,
                        "E0105",
                        ras_i18n::tr!("アクセサーの本体がありません", "The accessor has no body"),
                    );
                }
                let id = self.alloc_fn(
                    m,
                    Rc::new(f.clone()),
                    FnKind::Free,
                    None,
                    Visibility::Public,
                );
                self.prog.fns[id].accessor = Some(a.kind);
                self.register_accessor(m, target, &f.name, id, f.exported);
            }
            Item::Class(c) => {
                let id = self.alloc_class(
                    m,
                    &c.name,
                    if is_typedef || c.declared {
                        ClassKind::Host
                    } else {
                        ClassKind::Class
                    },
                    c.exported,
                    c.doc.clone(),
                    target,
                );
                self.prog.classes[id].predeclared =
                    c.decorators.iter().any(|d| d.name.text == "predeclared");
                for d in &c.decorators {
                    if d.name.text != "predeclared" {
                        self.warn(
                            m,
                            d.span,
                            "W0110",
                            ras_i18n::trf!(
                                "不明なクラスデコレータ `@{}` は無視されます",
                                "Unknown class decorator `@{}` is ignored",
                                d.name.text
                            ),
                        );
                    }
                }
                for member in &c.members {
                    match member {
                        ast::ClassMember::Method(md) => {
                            let kind = FnKind::Method {
                                class: id,
                                is_static: md.is_static,
                            };
                            let f =
                                self.alloc_fn(m, Rc::new(md.func.clone()), kind, Some(id), md.vis);
                            self.prog.fns[f].attrs.event = md.is_event;
                            self.prog.classes[id].methods.push(f);
                        }
                        ast::ClassMember::Ctor(f) => {
                            let fid = self.alloc_fn(
                                m,
                                Rc::new(f.clone()),
                                FnKind::Ctor { class: id },
                                Some(id),
                                Visibility::Public,
                            );
                            if self.prog.classes[id].ctor.is_some() {
                                self.err(
                                    m,
                                    f.name.span,
                                    "E0106",
                                    ras_i18n::tr!(
                                        "コンストラクタは 1 つだけ宣言できます",
                                        "Only one constructor can be declared"
                                    ),
                                );
                            }
                            self.prog.classes[id].ctor = Some(fid);
                        }
                        ast::ClassMember::Accessor(a) => {
                            let kind = match a.kind {
                                ast::AccessorKind::Get => FnKind::Getter {
                                    class: id,
                                    is_static: a.is_static,
                                },
                                ast::AccessorKind::Set => FnKind::Setter {
                                    class: id,
                                    is_static: a.is_static,
                                },
                            };
                            let f =
                                self.alloc_fn(m, Rc::new(a.func.clone()), kind, Some(id), a.vis);
                            self.prog.classes[id].methods.push(f);
                        }
                        ast::ClassMember::Field(_) => {}
                    }
                }
                self.class_decls
                    .push((id, ClassAst::Class(Rc::new(c.clone()))));
                self.register(m, target, &c.name, Sym::Class(id), c.exported);
            }
            Item::Interface(i) => {
                let host = is_typedef || i.declared;
                let id = self.alloc_class(
                    m,
                    &i.name,
                    if host {
                        ClassKind::Host
                    } else {
                        ClassKind::Interface
                    },
                    i.exported,
                    i.doc.clone(),
                    target,
                );
                for member in &i.members {
                    match member {
                        ast::InterfaceMember::Method(f) => {
                            let kind = if host {
                                FnKind::Host { class: Some(id) }
                            } else {
                                FnKind::Abstract { class: id }
                            };
                            let fid = self.alloc_fn(
                                m,
                                Rc::new(f.clone()),
                                kind,
                                Some(id),
                                Visibility::Public,
                            );
                            if f.name.text.is_empty() {
                                self.prog.classes[id].call_sig = Some(fid);
                            } else {
                                self.prog.classes[id].methods.push(fid);
                            }
                        }
                        ast::InterfaceMember::Index { param, ty, span } => {
                            // `[index: K]: V` is sugar for the call signature `(index: K): V`.
                            let decl = ast::FnDecl {
                                decorators: Vec::new(),
                                doc: None,
                                exported: false,
                                declared: true,
                                inline: InlineMode::Default,
                                name: ast::Ident {
                                    text: String::new(),
                                    span: *span,
                                },
                                type_params: Vec::new(),
                                params: vec![param.clone()],
                                ret: Some(ty.clone()),
                                body: None,
                                span: *span,
                            };
                            let kind = if host {
                                FnKind::Host { class: Some(id) }
                            } else {
                                FnKind::Abstract { class: id }
                            };
                            let fid =
                                self.alloc_fn(m, Rc::new(decl), kind, Some(id), Visibility::Public);
                            self.prog.classes[id].call_sig = Some(fid);
                        }
                        ast::InterfaceMember::Prop(_) => {}
                    }
                }
                self.class_decls
                    .push((id, ClassAst::Interface(Rc::new(i.clone()))));
                self.register(m, target, &i.name, Sym::Class(id), i.exported);
            }
            Item::Enum(e) => {
                let id = self.prog.enums.len();
                let host = is_typedef || e.declared;
                let mut members = Vec::new();
                let mut next: i64 = 0;
                for mem in &e.members {
                    let value = match &mem.value {
                        Some(expr) => match const_int(expr).and_then(|v| i64::try_from(v).ok()) {
                            Some(v) if i32::try_from(v).is_ok() => v,
                            Some(_) => {
                                self.err(
                                    m,
                                    expr.span,
                                    "E0107",
                                    ras_i18n::tr!(
                                        "列挙値は int（32bit）の範囲に収まる必要があります",
                                        "An enum value must fit in an int (32-bit)"
                                    ),
                                );
                                0
                            }
                            None => {
                                self.err(
                                    m,
                                    expr.span,
                                    "E0107",
                                    ras_i18n::tr!(
                                        "列挙値は整数の定数式である必要があります",
                                        "An enum value must be an integer constant expression"
                                    ),
                                );
                                next
                            }
                        },
                        None => next,
                    };
                    next = value.wrapping_add(1);
                    members.push(EnumMemberDef {
                        name: mem.name.text.clone(),
                        value,
                        doc: mem.doc.clone(),
                        span: mem.name.span,
                    });
                }
                self.prog.enums.push(EnumDef {
                    id,
                    module: m,
                    name: e.name.text.clone(),
                    host,
                    late_bound: host && matches!(target, Target::Namespace(ns) if !crate::model::referenced_namespace(Some(ns.as_str()))),
                    exported: e.exported,
                    members,
                    doc: e.doc.clone(),
                    name_span: e.name.span,
                });
                self.prog.modules[m].enums.push(id);
                self.register(m, target, &e.name, Sym::Enum(id), e.exported);
                if host {
                    // Host enum constants are visible by bare name, as in VBA (`xlUp`).
                    for (i, mem) in e.members.iter().enumerate() {
                        if self
                            .prog
                            .globals
                            .insert(mem.name.text.clone(), Sym::EnumMember(id, i))
                            .is_some()
                        {
                            self.err(
                                m,
                                mem.name.span,
                                "E0101",
                                ras_i18n::trf!(
                                    "`{}` は既に宣言されています",
                                    "`{}` is already declared",
                                    mem.name.text
                                ),
                            );
                        }
                    }
                }
            }
            Item::Struct(s) => {
                let id = self.prog.structs.len();
                self.prog.structs.push(StructDef {
                    id,
                    module: m,
                    name: s.name.text.clone(),
                    kind: StructKind::Named,
                    fields: Vec::new(),
                    optional: s.fields.iter().map(|f| f.optional).collect(),
                    bounds: s
                        .fields
                        .iter()
                        .map(|f| field_bounds(f.doc.as_deref()))
                        .collect(),
                    doc: s.doc.clone(),
                    name_span: s.name.span,
                });
                self.prog.modules[m].structs.push(id);
                self.struct_decls.push((id, Rc::new(s.clone())));
                self.register(m, target, &s.name, Sym::Struct(id), s.exported);
            }
            Item::TypeAlias(a) => {
                if !a.type_params.is_empty() {
                    self.err(
                        m,
                        a.name.span,
                        "E0108",
                        ras_i18n::tr!(
                            "ジェネリックな型エイリアスには対応していません",
                            "Generic type aliases are not supported"
                        ),
                    );
                }
                self.register(m, target, &a.name, Sym::Alias(Type::Error), a.exported);
                self.alias_decls.push((m, Rc::new(a.clone())));
            }
            Item::DeclareModule(d) => {
                for f in &d.functions {
                    let alias = f
                        .decorators
                        .iter()
                        .find(|x| x.name.text == "alias")
                        .and_then(|x| match x.args.first().map(|a| &a.kind) {
                            Some(ExprKind::Str(s)) => Some(s.clone()),
                            _ => None,
                        });
                    let id = self.alloc_fn(
                        m,
                        Rc::new(f.clone()),
                        FnKind::Declare {
                            lib: d.lib.clone(),
                            alias,
                        },
                        None,
                        Visibility::Public,
                    );
                    self.register(m, target, &f.name, Sym::Fn(id), f.exported);
                }
            }
            Item::Namespace(ns) => {
                if !is_typedef {
                    self.err(
                        m,
                        ns.name.span,
                        "E0109",
                        ras_i18n::tr!(
                            "`namespace` は型定義ファイル（.d.ras）でのみ使えます",
                            "`namespace` is only allowed in type definition files (.d.ras)"
                        ),
                    );
                    return;
                }
                let inner = Target::Namespace(ns.name.text.clone());
                self.prog
                    .namespaces
                    .entry(ns.name.text.clone())
                    .or_default();
                let saved = self.cur_ns.replace(ns.name.text.clone());
                for it in &ns.items {
                    match it {
                        Item::Var(v) => self.declare_var(m, &inner, v, true),
                        Item::Stmt(_) | Item::Import(_) => {}
                        other => self.declare_item(m, &inner, other, true),
                    }
                }
                self.cur_ns = saved;
            }
            Item::Import(_) | Item::Var(_) | Item::Stmt(_) => {}
            // VBA written into the module as it is (spec §14.7.4).
            Item::RawVba(raw) => {
                if is_typedef {
                    self.err(
                        m,
                        raw.span,
                        "E0109",
                        ras_i18n::tr!(
                            "`vba` のブロックは型定義ファイル（.d.ras）には書けません",
                            "`vba` blocks are not allowed in type definition files (.d.ras)"
                        ),
                    );
                } else if raw.text.contains('`') {
                    self.err(
                        m,
                        raw.span,
                        "E0109",
                        ras_i18n::tr!(
                            "`vba` のブロックに `` ` `` は書けません",
                            "A `vba` block cannot contain `` ` ``"
                        ),
                    );
                } else {
                    self.prog.modules[m].raw_vba.push(raw.text.clone());
                }
            }
        }
    }

    fn alloc_class(
        &mut self,
        m: ModuleId,
        name: &ast::Ident,
        kind: ClassKind,
        exported: bool,
        doc: Option<String>,
        target: &Target,
    ) -> ClassId {
        let id = self.prog.classes.len();
        self.prog.classes.push(ClassDef {
            id,
            module: m,
            name: name.text.clone(),
            kind,
            namespace: match target {
                Target::Namespace(ns) => Some(ns.clone()),
                _ => None,
            },
            exported,
            type_params: Vec::new(),
            extends: Vec::new(),
            implements: Vec::new(),
            fields: Vec::new(),
            methods: Vec::new(),
            ctor: None,
            call_sig: None,
            predeclared: false,
            doc,
            name_span: name.span,
        });
        self.prog.modules[m].classes.push(id);
        id
    }

    fn add_sheet_code_names(&mut self) {
        let Some(Sym::Class(ws)) = self
            .prog
            .namespaces
            .get("Excel")
            .and_then(|ns| ns.get("Worksheet"))
            .cloned()
        else {
            return;
        };
        let module = self.prog.classes[ws].module;
        for name in self.prog.context.sheet_code_names.clone() {
            if self.prog.globals.contains_key(&name) {
                continue;
            }
            let id = self.prog.vars.len();
            self.prog.vars.push(VarDef {
                id,
                module,
                name: name.clone(),
                host_name: None,
                ty: Type::Class(ws, Vec::new()),
                is_const: true,
                exported: false,
                declared: true,
                init: None,
                const_value: None,
                doc: Some(
                    ras_i18n::tr!(
                        "ブックのシート（コード名）。",
                        "A sheet of the workbook (code name)."
                    )
                    .into(),
                ),
                name_span: Span::default(),
                used_outside_main: false,
                reassigned: false,
            });
            self.prog.globals.insert(name, Sym::Var(id));
        }
    }

    /// The standard modules of `src/` are globals, like the code names of sheets: another
    /// module calls `Main.hoge()` without `import` (spec §12.1.2). Their extension methods are
    /// in scope only where the module is imported.
    fn add_module_names(&mut self) {
        for m in 0..self.prog.modules.len() {
            let md = &self.prog.modules[m];
            if md.kind != ModuleKind::User || md.form.is_some() || md.is_test() {
                continue;
            }
            let name = md.vba_name.clone();
            self.prog.globals.entry(name).or_insert(Sym::Module(m));
        }
    }

    fn resolve_imports(&mut self, m: ModuleId) {
        if self.prog.modules[m].kind == ModuleKind::TypeDef {
            return;
        }
        let ast = self.prog.modules[m].ast.clone();
        // Extension methods declared in the module itself are always in scope.
        let own: Vec<FnId> = self.prog.modules[m]
            .fns
            .iter()
            .copied()
            .filter(|&f| self.prog.fns[f].is_extension)
            .collect();
        self.prog.modules[m].ext_methods.extend(own);
        for item in &ast.items {
            let Item::Import(imp) = item else { continue };
            let target = if let Some(rest) = imp.source.strip_prefix("vba:") {
                let Some(t) = vba_module(&self.prog, rest) else {
                    self.err(
                        m,
                        imp.source_span,
                        "E0120",
                        ras_i18n::trf!("vba/{rest}.bas（RAS で管理していない VBA の標準モジュール）が見つかりません。`ras unpack` か `ras sync --pull` でブックから取り出せます", "vba/{rest}.bas (a standard module of VBA not managed by RAS) not found. `ras unpack` or `ras sync --pull` extracts it from the workbook"),
                    );
                    continue;
                };
                Some(t)
            } else {
                import_target(&self.prog, m, &imp.source)
            };
            let Some(t) = target else {
                let test_side = if imp.source.starts_with('.') {
                    import_by_path(&self.prog, m, &imp.source)
                } else {
                    import_by_root(&self.prog, &imp.source)
                };
                if test_side.is_some_and(|t| self.prog.modules[t].is_test()) {
                    self.err(m, imp.source_span, "E0701", ras_i18n::trf!("`{}` はテスト側のファイルです。`src/` / `forms/` のモジュールからテストのファイルは `import` できません", "`{}` is a test file. Modules in `src/` / `forms/` cannot `import` test files.", imp.source));
                } else {
                    self.err(
                        m,
                        imp.source_span,
                        "E0121",
                        match import_by_root(&self.prog, &format!("src/{}", imp.source)) {
                            Some(t) if !imp.source.starts_with('.') => ras_i18n::trf!(
                                "モジュール `{}` が見つかりません。`import` のパスはプロジェクトのフォルダーから書きます（`\"{}\"`）",
                                "Module `{}` not found. Write `import` paths from the project folder (`\"{}\"`)",
                                imp.source,
                                root_import_path(&self.prog, t)
                            ),
                            _ => ras_i18n::trf!("モジュール `{}` が見つかりません", "Module `{}` not found", imp.source),
                        },
                    );
                }
                continue;
            };
            // The files of sheets and of the workbook are called by their code names; a form's
            // code-behind is imported only by the tests (spec §12.2, §14.12).
            if let Some(form) = &self.prog.modules[t].form {
                let name = self.prog.modules[t].vba_name.clone();
                let msg = match form.kind {
                    ObjectKind::Form if self.prog.modules[m].is_test() => None,
                    ObjectKind::Form => Some(ras_i18n::trf!("フォームのファイルは `import` できません。`{name}.show()` のようにフォームの名前で使います", "Form files cannot be imported. Use the form by its name, as in `{name}.show()`.")),
                    _ => Some(ras_i18n::trf!("シート・`ThisWorkbook` のファイルは `import` できません。`export function` は `{name}.foo()` のようにコード名で呼びます", "Sheet and `ThisWorkbook` files cannot be imported. Call an `export function` through the code name, as in `{name}.foo()`.")),
                };
                if let Some(msg) = msg {
                    self.err(m, imp.source_span, "E0124", msg);
                    continue;
                }
            }
            // `import "validation";` (`import {} from …`) brings in no name: RAS modules run no
            // code when imported, so it does nothing (spec §12.1.3).
            if imp.namespace.is_none() && imp.names.is_empty() {
                let path = root_import_path(&self.prog, t);
                let md = &self.prog.modules[t];
                // The test side is no global: it is imported like a library.
                let msg = if md.kind == ModuleKind::Std || md.is_test() {
                    let alias = path.rsplit('/').next().unwrap_or(&path).to_string();
                    ras_i18n::trf!("この `import` は何も取り込みません。`import * as {alias} from \"{path}\"` か `import {{ … }} from \"{path}\"` と書きます", "This `import` imports nothing. Write `import * as {alias} from \"{path}\"` or `import {{ … }} from \"{path}\"`.")
                } else {
                    ras_i18n::trf!("この `import` は何も取り込みません。`src/` のモジュールは `import` なしで `{}.foo()` のようにモジュール名で呼べます（名前を取り込むときは `import {{ … }} from \"{path}\"`）", "This `import` imports nothing. Modules in `src/` can be called by the module name without `import`, as in `{}.foo()` (to import names, write `import {{ … }} from \"{path}\"`).", md.vba_name)
                };
                self.warn(m, imp.span, "W0122", msg);
            }
            if imp.source.starts_with('.') {
                let path = root_import_path(&self.prog, t);
                self.warn(
                    m,
                    imp.source_span,
                    "W0121",
                    ras_i18n::trf!("`import` のパスは、プロジェクトのフォルダーからのパスで書きます（`\"{path}\"`）。相対パスは廃止しました", "Write `import` paths from the project folder (`\"{path}\"`). Relative paths are no longer supported."),
                );
                self.prog.fixes.push(crate::diag::Fix {
                    module: m,
                    span: imp.source_span,
                    replacement: format!("\"{path}\""),
                    code: "W0121",
                });
            }
            if t == m {
                self.err(
                    m,
                    imp.source_span,
                    "E0122",
                    ras_i18n::tr!(
                        "自分自身はインポートできません",
                        "A module cannot import itself"
                    ),
                );
                continue;
            }
            if !self.prog.modules[m].imports.contains(&t) {
                self.prog.modules[m].imports.push(t);
            }
            if let Some(ns) = &imp.namespace {
                let exts: Vec<FnId> = self.prog.modules[t]
                    .exports
                    .values()
                    .filter_map(|s| match s {
                        Sym::Fn(f) if self.prog.fns[*f].is_extension => Some(*f),
                        _ => None,
                    })
                    .collect();
                for f in exts {
                    if !self.prog.modules[m].ext_methods.contains(&f) {
                        self.prog.modules[m].ext_methods.push(f);
                    }
                }
                self.register(m, &Target::Module(m), ns, Sym::Module(t), false);
            }
            for n in &imp.names {
                match self.prog.modules[t].exports.get(&n.name.text).cloned() {
                    Some(sym) => {
                        if let Sym::Fn(f) = &sym {
                            if self.prog.fns[*f].is_extension
                                && !self.prog.modules[m].ext_methods.contains(f)
                            {
                                self.prog.modules[m].ext_methods.push(*f);
                            }
                        }
                        let local = n.alias.as_ref().unwrap_or(&n.name);
                        self.register(m, &Target::Module(m), local, sym, false);
                    }
                    None => {
                        let hint = if self.prog.modules[t].scope.contains_key(&n.name.text) {
                            ras_i18n::tr!("（`export` されていません）", " (it is not exported)")
                        } else {
                            ""
                        };
                        self.err(
                            m,
                            n.name.span,
                            "E0123",
                            ras_i18n::trf!(
                                "モジュール `{}` に `{}` はありません{hint}",
                                "Module `{}` has no `{}`{hint}",
                                imp.source,
                                n.name.text
                            ),
                        );
                    }
                }
            }
        }
    }

    // ------------------------------------------------------------------ signatures

    fn resolve_signatures(&mut self) {
        // The number of type parameters of every class is known before any type is resolved,
        // so that a declaration can refer to a generic type declared after it.
        for (id, ast) in &self.class_decls {
            let tps = match ast {
                ClassAst::Class(c) => &c.type_params,
                ClassAst::Interface(i) => &i.type_params,
            };
            self.prog.classes[*id].type_params = tps
                .iter()
                .map(|tp| TypeParamDef {
                    name: tp.name.text.clone(),
                    constraint: Constraint::None,
                    default: None,
                })
                .collect();
        }
        // Then the defaults of their type parameters (`interface Sheets<T = Worksheet | Chart>`),
        // so that a type written without arguments gets them wherever it is declared.
        let decls: Vec<(ClassId, Vec<ast::TypeParam>)> = self
            .class_decls
            .iter()
            .map(|(id, ast)| {
                (
                    *id,
                    match ast {
                        ClassAst::Class(c) => c.type_params.clone(),
                        ClassAst::Interface(i) => i.type_params.clone(),
                    },
                )
            })
            .filter(|(_, tps)| tps.iter().any(|tp| tp.default.is_some()))
            .collect();
        for (id, tps) in decls {
            let m = self.prog.classes[id].module;
            self.prog.cur_namespace = self.prog.classes[id].namespace.clone();
            let mut seen_default = false;
            for (i, tp) in tps.iter().enumerate() {
                match &tp.default {
                    Some(t) => {
                        seen_default = true;
                        let scope = self.prog.classes[id].type_params[..i].to_vec();
                        let ty = resolve_type(&mut self.prog, m, &scope, t);
                        self.prog.classes[id].type_params[i].default = Some(ty);
                    }
                    None if seen_default => {
                        self.err(m, tp.name.span, "E0171", ras_i18n::trf!("既定の型引数を持つ型パラメータの後の `{}` にも既定の型引数が必要です", "`{}` follows a type parameter with a default, so it needs a default type argument too", tp.name.text));
                    }
                    None => {}
                }
            }
            self.prog.cur_namespace = None;
        }
        // Aliases first (in declaration order), then everything else.
        for (m, a) in std::mem::take(&mut self.alias_decls) {
            let ty = resolve_type(&mut self.prog, m, &[], &a.ty);
            let md = &mut self.prog.modules[m];
            md.scope.insert(a.name.text.clone(), Sym::Alias(ty.clone()));
            if a.exported {
                md.exports.insert(a.name.text.clone(), Sym::Alias(ty));
            }
        }
        // Re-bind imported aliases (they were copied before being resolved).
        for m in 0..self.prog.modules.len() {
            let ast = self.prog.modules[m].ast.clone();
            for item in &ast.items {
                let Item::Import(imp) = item else { continue };
                for n in &imp.names {
                    let local = n.alias.as_ref().unwrap_or(&n.name).text.clone();
                    if let Some(Sym::Alias(_)) = self.prog.modules[m].scope.get(&local) {
                        let resolved =
                            self.prog.modules[m].imports.iter().find_map(|&t| {
                                match self.prog.modules[t].exports.get(&n.name.text) {
                                    Some(Sym::Alias(ty)) => Some(ty.clone()),
                                    _ => None,
                                }
                            });
                        if let Some(ty) = resolved {
                            self.prog.modules[m].scope.insert(local, Sym::Alias(ty));
                        }
                    }
                }
            }
        }
        for (id, ast) in std::mem::take(&mut self.class_decls) {
            self.resolve_class(id, &ast);
        }
        for (id, decl) in std::mem::take(&mut self.struct_decls) {
            let m = self.prog.structs[id].module;
            let mut fields = Vec::new();
            for f in &decl.fields {
                let ty = match &f.ty {
                    Some(t) => resolve_type(&mut self.prog, m, &[], t),
                    None => {
                        self.err(
                            m,
                            f.span,
                            "E0130",
                            ras_i18n::tr!(
                                "構造体のフィールドには型注釈が必要です",
                                "A struct field needs a type annotation"
                            ),
                        );
                        Type::Error
                    }
                };
                fields.push((f.name.text.clone(), ty));
            }
            self.prog.structs[id].fields = fields;
        }
        for (id, class) in std::mem::take(&mut self.fn_decls) {
            self.resolve_fn(id, class);
        }
        self.prog.cur_namespace = None;
        for (id, decl) in std::mem::take(&mut self.var_decls) {
            let m = self.prog.vars[id].module;
            self.prog.cur_namespace = self.var_ns.get(&id).cloned();
            if let Some(t) = &decl.ty {
                self.prog.vars[id].ty = resolve_type(&mut self.prog, m, &[], t);
            } else if self.prog.vars[id].declared {
                self.err(
                    m,
                    decl.name.span,
                    "E0131",
                    ras_i18n::tr!(
                        "`declare` された変数には型注釈が必要です",
                        "A `declare`d variable needs a type annotation"
                    ),
                );
            } else if decl.init.is_none() {
                self.err(
                    m,
                    decl.name.span,
                    "E0132",
                    ras_i18n::tr!(
                        "型注釈か初期化式が必要です",
                        "A type annotation or an initializer is required"
                    ),
                );
            } else {
                // Inferred from the initializer by the checker.
                self.prog.vars[id].ty = Type::Void;
            }
            if decl.kind == ast::VarKind::Const
                && decl.init.is_none()
                && !self.prog.vars[id].declared
            {
                self.err(
                    m,
                    decl.name.span,
                    "E0133",
                    ras_i18n::tr!(
                        "`const` には初期化式が必要です",
                        "`const` requires an initializer"
                    ),
                );
            }
        }
    }

    /// The type parameters of a class or interface, keeping the defaults resolved beforehand.
    fn class_type_params(
        &mut self,
        id: ClassId,
        m: ModuleId,
        tps: &[ast::TypeParam],
    ) -> Vec<TypeParamDef> {
        let mut out = self.type_params(m, &[], tps);
        for (i, p) in out.iter_mut().enumerate() {
            p.default = self.prog.classes[id]
                .type_params
                .get(i)
                .and_then(|d| d.default.clone());
        }
        self.prog.classes[id].type_params = out.clone();
        out
    }

    fn type_params(
        &mut self,
        m: ModuleId,
        outer: &[TypeParamDef],
        tps: &[ast::TypeParam],
    ) -> Vec<TypeParamDef> {
        let mut out: Vec<TypeParamDef> = Vec::new();
        for tp in tps {
            let constraint = match &tp.constraint {
                None => Constraint::None,
                Some(TypeRef::Named { path, args, .. }) if path.len() == 1 && args.is_empty() => {
                    match path[0].text.as_str() {
                        "Comparable" => Constraint::Comparable,
                        "Numeric" => Constraint::Numeric,
                        "ObjectType" => Constraint::ObjectType,
                        _ => {
                            let scope: Vec<TypeParamDef> =
                                outer.iter().chain(out.iter()).cloned().collect();
                            Constraint::Type(resolve_type(
                                &mut self.prog,
                                m,
                                &scope,
                                tp.constraint.as_ref().unwrap(),
                            ))
                        }
                    }
                }
                Some(t) => {
                    let scope: Vec<TypeParamDef> =
                        outer.iter().chain(out.iter()).cloned().collect();
                    Constraint::Type(resolve_type(&mut self.prog, m, &scope, t))
                }
            };
            if outer
                .iter()
                .chain(out.iter())
                .any(|p| p.name == tp.name.text)
            {
                self.err(
                    m,
                    tp.name.span,
                    "E0101",
                    ras_i18n::trf!(
                        "型パラメータ `{}` は既に宣言されています",
                        "The type parameter `{}` is already declared",
                        tp.name.text
                    ),
                );
            }
            out.push(TypeParamDef {
                name: tp.name.text.clone(),
                constraint,
                default: None,
            });
        }
        out
    }

    fn resolve_class(&mut self, id: ClassId, ast: &ClassAst) {
        let m = self.prog.classes[id].module;
        self.prog.cur_namespace = self.prog.classes[id].namespace.clone();
        match ast {
            ClassAst::Class(c) => {
                let tps = self.class_type_params(id, m, &c.type_params);
                if let Some(ext) = &c.extends {
                    self.err(m, ext.span(), "E0140", ras_i18n::tr!("クラスの継承（`extends`）にはまだ対応していません。インターフェイス（`implements`）か委譲を使ってください", "Class inheritance (`extends`) is not supported yet. Use an interface (`implements`) or delegation."));
                }
                let mut implements = Vec::new();
                for t in &c.implements {
                    let ty = resolve_type(&mut self.prog, m, &tps, t);
                    match &ty {
                        Type::Class(i, _) if self.prog.classes[*i].kind != ClassKind::Class => {
                            implements.push(ty)
                        }
                        Type::Error => {}
                        _ => self.err(
                            m,
                            t.span(),
                            "E0141",
                            ras_i18n::tr!(
                                "`implements` にはインターフェイスを指定してください",
                                "`implements` takes an interface"
                            ),
                        ),
                    }
                }
                self.prog.classes[id].implements = implements;
                let mut fields = Vec::new();
                for member in &c.members {
                    let ast::ClassMember::Field(f) = member else {
                        continue;
                    };
                    let ty = match &f.ty {
                        Some(t) => resolve_type(&mut self.prog, m, &tps, t),
                        // Inferred from the initializer by the checker.
                        None if f.init.is_some() => Type::Void,
                        None => {
                            self.err(
                                m,
                                f.name.span,
                                "E0132",
                                ras_i18n::tr!(
                                    "型注釈か初期化式が必要です",
                                    "A type annotation or an initializer is required"
                                ),
                            );
                            Type::Error
                        }
                    };
                    if fields.iter().any(|x: &FieldDef| x.name == f.name.text) {
                        self.err(
                            m,
                            f.name.span,
                            "E0101",
                            ras_i18n::trf!(
                                "`{}` は既に宣言されています",
                                "`{}` is already declared",
                                f.name.text
                            ),
                        );
                    }
                    fields.push(FieldDef {
                        name: f.name.text.clone(),
                        host_name: None,
                        ty,
                        vis: f.vis,
                        is_static: f.is_static,
                        readonly: f.readonly,
                        init: f.init.clone().map(Rc::new),
                        doc: f.doc.clone(),
                        span: f.name.span,
                    });
                }
                self.prog.classes[id].fields = fields;
            }
            ClassAst::Interface(i) => {
                let tps = self.class_type_params(id, m, &i.type_params);
                let mut extends = Vec::new();
                for t in &i.extends {
                    let ty = resolve_type(&mut self.prog, m, &tps, t);
                    if matches!(ty, Type::Class(..)) {
                        extends.push(ty);
                    }
                }
                self.prog.classes[id].extends = extends;
                let mut fields = Vec::new();
                for member in &i.members {
                    let ast::InterfaceMember::Prop(p) = member else {
                        continue;
                    };
                    let ty = match &p.ty {
                        Some(t) => resolve_type(&mut self.prog, m, &tps, t),
                        None => Type::Any,
                    };
                    let (name, host_name) = self.host_names(m, &p.name.text, false);
                    fields.push(FieldDef {
                        name,
                        host_name,
                        ty,
                        vis: Visibility::Public,
                        is_static: false,
                        readonly: p.readonly,
                        init: None,
                        doc: p.doc.clone(),
                        span: p.name.span,
                    });
                }
                self.prog.classes[id].fields = fields;
            }
        }
    }

    fn resolve_fn(&mut self, id: FnId, class: Option<ClassId>) {
        let m = self.prog.fns[id].module;
        self.prog.cur_namespace = self.fn_ns.get(&id).cloned();
        let decl = self.prog.fns[id].decl.clone().unwrap();
        let outer: Vec<TypeParamDef> = class
            .map(|c| self.prog.classes[c].type_params.clone())
            .unwrap_or_default();
        let own = self.type_params(m, &outer, &decl.type_params);
        for tp in decl.type_params.iter().filter(|tp| tp.default.is_some()) {
            self.err(m, tp.name.span, "E0171", ras_i18n::tr!("既定の型引数はクラスとインターフェイスの型パラメータにだけ書けます（関数の型引数は引数の型から推論されます）", "Default type arguments are only allowed on type parameters of classes and interfaces (a function's type arguments are inferred from its argument types)"));
        }
        let scope: Vec<TypeParamDef> = outer.iter().chain(own.iter()).cloned().collect();
        let kind = self.prog.fns[id].kind.clone();
        let is_host = matches!(kind, FnKind::Host { .. } | FnKind::Declare { .. });
        let mut params = Vec::new();
        let mut locals = Vec::new();
        for (i, p) in decl.params.iter().enumerate() {
            let ty = match &p.ty {
                Some(t) => resolve_type(&mut self.prog, m, &scope, t),
                None if is_host => Type::Any,
                None => {
                    self.err(
                        m,
                        p.name.span,
                        "E0150",
                        ras_i18n::trf!(
                            "引数 `{}` には型注釈が必要です",
                            "The argument `{}` needs a type annotation",
                            p.name.text
                        ),
                    );
                    Type::Error
                }
            };
            if p.is_this && i != 0 {
                self.err(
                    m,
                    p.name.span,
                    "E0151",
                    ras_i18n::tr!(
                        "`this` は第1引数にのみ書けます",
                        "`this` is only allowed as the first argument"
                    ),
                );
            }
            if p.is_this && class.is_some() {
                self.err(
                    m,
                    p.name.span,
                    "E0151",
                    ras_i18n::tr!(
                        "クラスのメソッドには `this` 引数を書けません",
                        "A class method cannot have a `this` argument"
                    ),
                );
            }
            if p.rest {
                // spec §3.5: `...rest: any[]`, the last parameter of a function, method or constructor.
                let allowed = matches!(
                    kind,
                    FnKind::Free
                        | FnKind::Method { .. }
                        | FnKind::Ctor { .. }
                        | FnKind::Host { .. }
                );
                let problem = if !allowed {
                    Some(ras_i18n::tr!("可変長引数（`...`）は、関数・クラスのメソッド・コンストラクタにだけ書けます", "Rest arguments (`...`) are only allowed on functions, class methods and constructors"))
                } else if i + 1 != decl.params.len() {
                    Some(ras_i18n::tr!(
                        "可変長引数（`...`）は最後の引数にだけ書けます",
                        "A rest argument (`...`) must be the last argument"
                    ))
                } else if p.is_this {
                    Some(ras_i18n::tr!(
                        "`this` 引数は可変長引数（`...`）にできません",
                        "The `this` argument cannot be a rest argument (`...`)"
                    ))
                } else if p.mode == PassMode::ByRef {
                    Some(ras_i18n::tr!(
                        "可変長引数（`...`）に `byref` は付けられません",
                        "A rest argument (`...`) cannot be `byref`"
                    ))
                } else if p.optional || p.default.is_some() {
                    Some(ras_i18n::tr!("可変長引数（`...`）に `?` や既定値は書けません（渡されなければ空の配列になります）", "A rest argument (`...`) cannot have `?` or a default value (it is an empty array when nothing is passed)"))
                } else if !is_host && ty != Type::Array(Box::new(Type::Any)) && !ty.is_error() {
                    Some(ras_i18n::tr!(
                        "可変長引数（`...`）の型は `any[]` にしてください",
                        "The type of a rest argument (`...`) must be `any[]`"
                    ))
                } else {
                    None
                };
                if let Some(msg) = problem {
                    self.err(m, p.span, "E0152", msg);
                }
            }
            // VBA can only pass arrays by reference (spec §2.4 example).
            let byref = p.mode == PassMode::ByRef;
            locals.push(LocalDef {
                name: p.name.text.clone(),
                ty: ty.clone(),
                kind: if p.is_this {
                    LocalKind::This
                } else {
                    LocalKind::Param
                },
                byref,
                reassigned: false,
                captured: false,
                span: p.name.span,
                used: false,
            });
            params.push(ParamDef {
                name: p.name.text.clone(),
                ty,
                mode: p.mode,
                optional: p.optional,
                default: p.default.clone().map(Rc::new),
                rest: p.rest,
                span: p.name.span,
                local: i,
            });
        }
        // An event of a class (spec §12.2.2): what VBA's `Event` statement can declare.
        let is_event = self.prog.fns[id].attrs.event;
        if is_event {
            let problem = if decl.body.is_some() {
                Some(ras_i18n::tr!("本体は書けません（`event Changed(index: int);` のように宣言だけを書きます）", "cannot have a body (write only the declaration, as in `event Changed(index: int);`)"))
            } else if matches!(
                kind,
                FnKind::Method {
                    is_static: true,
                    ..
                }
            ) {
                Some(ras_i18n::tr!(
                    "`static` にはできません",
                    "Cannot be `static`"
                ))
            } else if !own.is_empty() || !outer.is_empty() {
                Some(ras_i18n::tr!(
                    "ジェネリックにはできません（ジェネリック クラスにも書けません）",
                    "cannot be generic (nor be declared in a generic class)"
                ))
            } else if decl
                .ret
                .as_ref()
                .is_some_and(|t| resolve_type(&mut self.prog, m, &scope, t) != Type::Void)
            {
                Some(ras_i18n::tr!(
                    "戻り値は書けません",
                    "cannot have a return value"
                ))
            } else if params
                .iter()
                .any(|p| p.optional || p.default.is_some() || p.rest)
            {
                Some(ras_i18n::tr!(
                    "省略可能な引数や可変長引数は書けません",
                    "cannot have optional or rest arguments"
                ))
            } else if self.prog.fns[id].vis != Visibility::Public {
                Some(ras_i18n::tr!("`private`・`protected` にはできません（受け取る側から見えるように、イベントは公開されます）", "Cannot be `private` or `protected` (events are public so that their handlers can see them)"))
            } else {
                None
            };
            if let Some(p) = problem {
                self.err(
                    m,
                    decl.name.span,
                    "E0619",
                    ras_i18n::trf!("イベント `{}`: {p}", "Event `{}` {p}", decl.name.text),
                );
            }
        }
        // (The value of a setter comes last, after the optional parameters of the property.)
        let is_setter = self.prog.fns[id].is_setter();
        let value_param = if is_setter {
            params.len().checked_sub(1)
        } else {
            None
        };
        let mut seen_optional = false;
        for (i, (p, a)) in params.iter().zip(decl.params.iter()).enumerate() {
            let opt = p.optional || p.default.is_some();
            if seen_optional && !opt && !p.rest && Some(i) != value_param {
                self.err(
                    m,
                    a.name.span,
                    "E0153",
                    ras_i18n::tr!(
                        "省略可能な引数の後に必須の引数は置けません",
                        "A required argument cannot follow an optional argument"
                    ),
                );
            }
            seen_optional |= opt;
            // (VBA's `Optional ByRef` run as it is: the omitted argument is a cell of its own.)
            if opt && p.mode == PassMode::ByRef && !is_host && !self.prog.config.target.vba_run {
                self.err(
                    m,
                    a.name.span,
                    "E0154",
                    ras_i18n::tr!(
                        "`byref` 引数は省略可能にできません",
                        "A `byref` argument cannot be optional"
                    ),
                );
            }
        }
        let ret = match (&decl.ret, &kind) {
            (Some(t), _) => Some(resolve_type(&mut self.prog, m, &scope, t)),
            (
                None,
                FnKind::Ctor { .. } | FnKind::Setter { .. } | FnKind::Main | FnKind::ModInit,
            ) => Some(Type::Void),
            (None, FnKind::Host { .. } | FnKind::Declare { .. } | FnKind::Abstract { .. }) => {
                Some(Type::Void)
            }
            (None, _) if is_setter || is_event => Some(Type::Void),
            // Inferred from the body.
            (None, _) => None,
        };
        let mut attrs = self.fn_attrs(m, &decl, &kind);
        if self.prog.modules[m].document().is_some()
            && matches!(kind, FnKind::Free | FnKind::ModInit)
        {
            attrs.doc_member = true;
            let bad = [
                ("init", attrs.init),
                ("udf", attrs.udf),
                ("ribbon", attrs.ribbon),
            ];
            for (name, set) in bad {
                if set {
                    self.err(m, decl.name.span, "E0650", ras_i18n::trf!("シート・`ThisWorkbook` のファイルの関数に `@{name}` は付けられません（標準モジュールに置かなければ働きません。src/ のモジュールに置いてください）", "Functions in sheet and `ThisWorkbook` files cannot have `@{name}` (it only works in a standard module; put the function in a module under src/)"));
                }
            }
            if decl.params.first().is_some_and(|p| p.is_this) {
                self.err(m, decl.name.span, "E0650", ras_i18n::tr!("シート・`ThisWorkbook` のファイルでは拡張メソッドを宣言できません（src/ のモジュールに置いてください）", "Extension methods cannot be declared in sheet and `ThisWorkbook` files (put them in a module under src/)"));
            }
        } else if self.prog.modules[m].form.is_some()
            && matches!(kind, FnKind::Free | FnKind::ModInit)
        {
            attrs.form_member = true;
            let bad = [
                ("macro", attrs.macro_entry),
                ("init", attrs.init),
                ("udf", attrs.udf),
                ("ribbon", attrs.ribbon),
            ];
            for (name, set) in bad {
                if set {
                    self.err(m, decl.name.span, "E0632", ras_i18n::trf!("フォームのコードビハインドの関数に `@{name}` は付けられません（src/ のモジュールに置いてください）", "Functions in a form's code-behind cannot have `@{name}` (put the function in a module under src/)"));
                }
            }
            if decl.params.first().is_some_and(|p| p.is_this) {
                self.err(m, decl.name.span, "E0632", ras_i18n::tr!("フォームのコードビハインドでは拡張メソッドを宣言できません（src/ のモジュールに置いてください）", "Extension methods cannot be declared in a form's code-behind (put them in a module under src/)"));
            }
        }
        let f = &mut self.prog.fns[id];
        f.type_params = own;
        f.params = params;
        f.locals = locals;
        f.ret = ret;
        f.attrs = attrs;
        f.attrs.event = is_event;
        if f.accessor_kind().is_some() {
            // Never expanded at the call site: `x.name(i) = v` has to stay a property.
            f.inline = InlineMode::NoInline;
            self.check_accessor_decl(m, &decl, is_setter);
        }
    }

    /// The shape of an accessor (spec §3.6): a getter returns a value; a setter takes the
    /// assigned value as its last parameter, after those of the getter.
    fn check_accessor_decl(&mut self, m: ModuleId, decl: &ast::FnDecl, setter: bool) {
        let span = decl.name.span;
        if !decl.type_params.is_empty() {
            self.err(
                m,
                span,
                "E0155",
                ras_i18n::tr!(
                    "アクセサーに型パラメーターは付けられません",
                    "An accessor cannot have type parameters"
                ),
            );
        }
        if decl.params.first().is_some_and(|p| p.is_this) {
            self.err(
                m,
                span,
                "E0155",
                ras_i18n::tr!(
                    "アクセサーは拡張メソッドにできません",
                    "An accessor cannot be an extension method"
                ),
            );
        }
        if decl.params.iter().any(|p| p.mode == PassMode::ByRef) {
            self.err(
                m,
                span,
                "E0155",
                ras_i18n::tr!(
                    "アクセサーの引数に `byref` は付けられません",
                    "An accessor's arguments cannot be `byref`"
                ),
            );
        }
        for d in &decl.decorators {
            if matches!(
                d.name.text.as_str(),
                "macro" | "on" | "init" | "udf" | "ribbon"
            ) {
                self.err(
                    m,
                    d.span,
                    "E0155",
                    ras_i18n::trf!(
                        "アクセサーに `@{}` は付けられません（関数に付けてください）",
                        "An accessor cannot have `@{}` (put it on a function)",
                        d.name.text
                    ),
                );
            }
        }
        if !setter {
            return;
        }
        match decl.params.last() {
            None => self.err(m, span, "E0155", ras_i18n::tr!("setter には、代入された値を受け取る引数が必要です（`set name(value: T)`。引数のあるプロパティでは最後の引数が値です）", "A setter needs an argument that receives the assigned value (`set name(value: T)`; for a property with arguments, the last argument is the value)")),
            Some(p) if p.optional || p.default.is_some() => self.err(
                m,
                p.name.span,
                "E0155",
                ras_i18n::tr!("setter の最後の引数（代入された値）は省略可能にできません", "The last argument of a setter (the assigned value) cannot be optional"),
            ),
            Some(_) => {}
        }
        if decl.ret.is_some() {
            self.err(
                m,
                span,
                "E0155",
                ras_i18n::tr!(
                    "setter に戻り値の型は書けません",
                    "A setter cannot have a return type"
                ),
            );
        }
    }

    fn fn_attrs(&mut self, m: ModuleId, decl: &ast::FnDecl, kind: &FnKind) -> FnAttrs {
        let mut a = FnAttrs::default();
        for d in &decl.decorators {
            let str_arg = |i: usize| match d.args.get(i).map(|e| &e.peel().kind) {
                Some(ExprKind::Str(s)) => Some(s.clone()),
                Some(ExprKind::Name(n)) => Some(n.text.clone()),
                _ => None,
            };
            match d.name.text.as_str() {
                "macro" => a.macro_entry = true,
                "init" => a.init = true,
                "udf" => a.udf = true,
                "fast" => a.fast = true,
                "silent" => a.silent = true,
                "reentrant" => a.reentrant = true,
                "nocancel" => a.nocancel = true,
                "nodoevents" => a.nodoevents = true,
                "doevents" => a.doevents = true,
                "ribbon" => a.ribbon = true,
                "alias" => {
                    if !matches!(kind, FnKind::Declare { .. }) {
                        self.err(
                            m,
                            d.span,
                            "E0160",
                            ras_i18n::tr!(
                                "`@alias` は `declare module` 内の関数にのみ使えます",
                                "`@alias` is only allowed on functions inside `declare module`"
                            ),
                        );
                    }
                }
                "onError" => match str_arg(0) {
                    Some(s) => a.on_error = Some(s),
                    None => self.err(
                        m,
                        d.span,
                        "E0160",
                        ras_i18n::tr!(
                            "`@onError(handler)` にはハンドラ関数名を指定してください",
                            "`@onError(handler)` takes the name of a handler function"
                        ),
                    ),
                },
                "fallback" => match str_arg(0) {
                    Some(s) => a.fallback = Some(s),
                    None => self.err(
                        m,
                        d.span,
                        "E0160",
                        ras_i18n::tr!(
                            "`@fallback(fn)` には代替関数名を指定してください",
                            "`@fallback(fn)` takes the name of a fallback function"
                        ),
                    ),
                },
                "on" => {
                    let Some(spec) = str_arg(0) else {
                        self.err(
                            m,
                            d.span,
                            "E0161",
                            ras_i18n::tr!(
                                "`@on(\"対象.イベント\")` の形式で指定してください",
                                "Write it as `@on(\"Target.Event\")`"
                            ),
                        );
                        continue;
                    };
                    let Some((target, event)) = spec.split_once('.') else {
                        self.err(m, d.span, "E0161", ras_i18n::trf!("`@on(\"{spec}\")`: `対象.イベント`（例: `Workbook.Open`, `Worksheet.Change`）の形式で指定してください", "`@on(\"{spec}\")`: write it as `Target.Event` (for example `Workbook.Open`, `Worksheet.Change`)"));
                        continue;
                    };
                    let mut reentrant = false;
                    if let Some(ExprKind::Object(props)) = d.args.get(1).map(|e| &e.kind) {
                        for p in props {
                            match (p.key.text.as_str(), &p.value.kind) {
                                ("reentrant", ExprKind::Bool(b)) => reentrant = *b,
                                _ => self.warn(
                                    m,
                                    p.key.span,
                                    "W0110",
                                    ras_i18n::trf!(
                                        "`@on` の不明なオプション `{}` は無視されます",
                                        "Unknown `@on` option `{}` is ignored",
                                        p.key.text
                                    ),
                                ),
                            }
                        }
                    }
                    a.on_events.push(OnEvent {
                        target: target.to_string(),
                        event: event.to_string(),
                        reentrant,
                        span: d.span,
                    });
                }
                other => self.warn(
                    m,
                    d.span,
                    "W0110",
                    ras_i18n::trf!(
                        "不明なデコレータ `@{other}` は無視されます",
                        "Unknown decorator `@{other}` is ignored"
                    ),
                ),
            }
        }
        if a.ribbon {
            // A ribbon callback (spec §12.5): Excel calls it by name with the arguments of the
            // callback's signature, and takes a value through its last `ByRef` argument.
            let other = [
                ("macro", a.macro_entry),
                ("on", !a.on_events.is_empty()),
                ("init", a.init),
                ("udf", a.udf),
            ];
            for (name, set) in other {
                if set {
                    self.err(
                        m,
                        decl.name.span,
                        "E0163",
                        ras_i18n::trf!(
                            "`@ribbon` と `@{name}` は一緒に付けられません",
                            "`@ribbon` and `@{name}` cannot be used together"
                        ),
                    );
                }
            }
            if !decl.type_params.is_empty() {
                self.err(
                    m,
                    decl.name.span,
                    "E0163",
                    ras_i18n::tr!(
                        "ジェネリック関数はリボンのコールバック（`@ribbon`）にできません",
                        "A generic function cannot be a ribbon callback (`@ribbon`)"
                    ),
                );
            }
            for p in &decl.params {
                if p.is_this || p.rest || p.mode == PassMode::ByRef {
                    self.err(m, p.name.span, "E0163", ras_i18n::tr!("リボンのコールバック（`@ribbon`）の引数に `byref`・`...`・`this` は使えません（値を返すコールバックは、戻り値で返します）", "The arguments of a ribbon callback (`@ribbon`) cannot be `byref`, `...` or `this` (a callback that gives a value returns it)"));
                }
            }
        }
        if (a.macro_entry || !a.on_events.is_empty() || a.init) && !decl.type_params.is_empty() {
            self.err(m, decl.name.span, "E0162", ras_i18n::tr!("ジェネリック関数はマクロ入口・`@on`・`@init` の対象にできません。具体型の関数で包んでください", "A generic function cannot be a macro entry point or the target of `@on` / `@init`. Wrap it in a function with concrete types."));
        }
        a
    }
}

/// Resolves a syntactic type to a semantic type, reporting errors.
pub fn resolve_type(
    prog: &mut Program,
    m: ModuleId,
    type_params: &[TypeParamDef],
    t: &TypeRef,
) -> Type {
    let mut errors: Vec<(Span, String)> = Vec::new();
    let ty = resolve_type_inner(prog, m, type_params, t, &mut errors);
    for (span, message) in errors {
        prog.diagnostics.push(Diagnostic {
            severity: Severity::Error,
            code: "E0170",
            message,
            module: Some(m),
            span,
        });
    }
    ty
}

fn primitive(name: &str) -> Option<Type> {
    Some(match name {
        "byte" => Type::Byte,
        "short" => Type::Short,
        "int" => Type::Int,
        "long" => Type::Long,
        "float" => Type::Float,
        "double" => Type::Double,
        "currency" => Type::Currency,
        "decimal" => Type::Decimal,
        "ptr" => Type::Ptr,
        "date" => Type::Date,
        "string" => Type::Str,
        "boolean" => Type::Bool,
        "any" => Type::Any,
        "cellValue" => Type::CellValue,
        "object" => Type::Object,
        "void" => Type::Void,
        "wstr" => Type::WStr,
        "astr" => Type::AStr,
        "null" | "undefined" => Type::Null,
        _ => return None,
    })
}

/// Names a type annotation or a `new` resolves without a declaration (besides [`PRIMITIVE_NAMES`]).
pub const BUILTIN_TYPE_NAMES: &[&str] = &[
    "Array",
    "Map",
    "Error",
    "Comparable",
    "Numeric",
    "ObjectType",
    "null",
    "undefined",
    "wstr",
    "astr",
    "number",
];

/// A name no declared type can have: a primitive or a built-in type.
pub fn is_builtin_type_name(name: &str) -> bool {
    PRIMITIVE_NAMES.contains(&name) || BUILTIN_TYPE_NAMES.contains(&name)
}

pub const PRIMITIVE_NAMES: &[&str] = &[
    "byte",
    "short",
    "int",
    "long",
    "float",
    "double",
    "currency",
    "decimal",
    "ptr",
    "date",
    "string",
    "boolean",
    "any",
    "cellValue",
    "object",
    "void",
];

/// The declaration a type name `path` (written in module `m`) names, with the module whose
/// scope holds it, before primitives, type parameters and built-in types are ruled out.
pub(crate) fn type_sym(
    prog: &Program,
    m: ModuleId,
    path: &[ast::Ident],
) -> Option<(ModuleId, Sym)> {
    match path {
        [one] => {
            let name = one.text.as_str();
            let in_ns = prog
                .cur_namespace
                .as_ref()
                .and_then(|ns| prog.namespaces.get(ns))
                .and_then(|n| n.get(name))
                .filter(|s| {
                    matches!(
                        s,
                        Sym::Class(_) | Sym::Enum(_) | Sym::Struct(_) | Sym::Alias(_)
                    )
                });
            in_ns
                .or_else(|| prog.modules[m].scope.get(name))
                .or_else(|| prog.globals.get(name))
                .map(|s| (m, s.clone()))
        }
        [ns, name] => match prog.modules[m].scope.get(&ns.text) {
            Some(Sym::Module(t)) => prog.modules[*t]
                .exports
                .get(&name.text)
                .map(|s| (*t, s.clone())),
            _ => prog
                .namespaces
                .get(&ns.text)
                .and_then(|n| n.get(&name.text))
                .map(|s| (m, s.clone())),
        },
        _ => None,
    }
}

fn resolve_type_inner(
    prog: &mut Program,
    m: ModuleId,
    tps: &[TypeParamDef],
    t: &TypeRef,
    errors: &mut Vec<(Span, String)>,
) -> Type {
    match t {
        TypeRef::Error { .. } => Type::Error,
        TypeRef::Array { elem, span } => {
            let inner = resolve_type_inner(prog, m, tps, elem, errors);
            if inner.is_array() && inner.has_struct() {
                errors.push((
                    *span,
                    ras_i18n::tr!("構造体の 2 次元配列には対応していません。1 次元配列（`T[]`）を使ってください", "Two-dimensional arrays of structs are not supported. Use a one-dimensional array (`T[]`).")
                        .into(),
                ));
                return Type::Error;
            }
            Type::Array(Box::new(inner))
        }
        TypeRef::Tuple { elems, span } => {
            let tys: Vec<Type> = elems
                .iter()
                .map(|e| resolve_type_inner(prog, m, tps, e, errors))
                .collect();
            if tys.len() < 2 {
                errors.push((
                    *span,
                    ras_i18n::tr!(
                        "タプル型には 2 つ以上の要素が必要です（`[int, string]`）",
                        "A tuple type needs at least two elements (`[int, string]`)"
                    )
                    .into(),
                ));
                return Type::Error;
            }
            anon_struct(
                prog,
                m,
                StructKind::Tuple,
                tys.into_iter()
                    .enumerate()
                    .map(|(i, t)| (format!("item{i}"), t, false))
                    .collect(),
                *span,
                errors,
            )
        }
        TypeRef::Object { fields, span } => {
            let mut out: Vec<(String, Type, bool)> = Vec::new();
            for f in fields {
                let ty = match &f.ty {
                    Some(t) => resolve_type_inner(prog, m, tps, t, errors),
                    None => {
                        errors.push((
                            f.span,
                            ras_i18n::tr!(
                                "フィールドには型注釈が必要です",
                                "A field needs a type annotation"
                            )
                            .into(),
                        ));
                        Type::Error
                    }
                };
                if out.iter().any(|o| o.0.eq_ignore_ascii_case(&f.name.text)) {
                    errors.push((
                        f.name.span,
                        ras_i18n::trf!(
                            "フィールド `{}` が重複しています",
                            "Duplicate field `{}`",
                            f.name.text
                        ),
                    ));
                    continue;
                }
                out.push((f.name.text.clone(), ty, f.optional));
            }
            if out.is_empty() {
                errors.push((
                    *span,
                    ras_i18n::tr!(
                        "フィールドのないオブジェクト型は使えません",
                        "An object type without fields is not allowed"
                    )
                    .into(),
                ));
                return Type::Error;
            }
            anon_struct(prog, m, StructKind::Object, out, *span, errors)
        }
        TypeRef::Nullable { inner, span } => {
            let ty = resolve_type_inner(prog, m, tps, inner, errors);
            if !(ty.is_object()
                || matches!(
                    ty,
                    Type::Any | Type::CellValue | Type::Error | Type::Param(_)
                ))
            {
                errors.push((*span, ras_i18n::trf!("`{} | null` は使えません。`null` を持てるのはオブジェクト型と `any` のみです", "`{} | null` is not allowed. Only object types and `any` can hold `null`.", prog.show(&ty))));
            }
            ty
        }
        TypeRef::Union {
            elems,
            nullable,
            span,
        } => {
            let mut members = Vec::new();
            for el in elems {
                let ty = resolve_type_inner(prog, m, tps, el, errors);
                let shown = prog.show(&ty);
                let bad = match &ty {
                    Type::Void => Some(ras_i18n::tr!("`void` はユニオン型に含められません", "`void` cannot be part of a union type").to_string()),
                    Type::Ns(_) => Some(ras_i18n::trf!("`{shown}` は型ではありません", "`{shown}` is not a type")),
                    Type::Param(_) => Some(ras_i18n::trf!("型パラメータ `{shown}` はユニオン型に含められません", "The type parameter `{shown}` cannot be part of a union type")),
                    Type::WStr | Type::AStr => Some(ras_i18n::trf!("`{shown}` は `declare` の引数にだけ使えます", "`{shown}` is only allowed for arguments of `declare`")),
                    t if t.has_struct() => Some(ras_i18n::trf!("構造体 `{shown}` はユニオン型に含められません（ユニオン型の値は Variant / Object に格納されます）", "The struct `{shown}` cannot be part of a union type (union values are stored in a Variant / Object)")),
                    _ => None,
                };
                if let Some(msg) = bad {
                    errors.push((el.span(), msg));
                    return Type::Error;
                }
                members.push(ty);
            }
            let ty = Type::union(members);
            if *nullable && !(ty.is_object() || ty.is_mixed_union() || ty.is_any() || ty.is_error())
            {
                errors.push((*span, ras_i18n::trf!("`{} | null` は使えません。`null` を持てるのはオブジェクト型を含む型と `any` のみです", "`{} | null` is not allowed. Only types that include an object type, and `any`, can hold `null`.", prog.show(&ty))));
            }
            ty
        }
        TypeRef::Fn { params, ret, .. } => {
            let ps = params
                .iter()
                .map(|p| match &p.ty {
                    Some(t) => resolve_type_inner(prog, m, tps, t, errors),
                    None => {
                        errors.push((
                            p.span,
                            ras_i18n::tr!(
                                "関数型の引数には型注釈が必要です",
                                "The arguments of a function type need type annotations"
                            )
                            .into(),
                        ));
                        Type::Error
                    }
                })
                .collect();
            let ret = resolve_type_inner(prog, m, tps, ret, errors);
            Type::Func(Box::new(FuncType { params: ps, ret }))
        }
        TypeRef::Named { path, args, span } => {
            let mut resolved: Vec<Type> = args
                .iter()
                .map(|a| resolve_type_inner(prog, m, tps, a, errors))
                .collect();
            if path.len() == 1 {
                let name = path[0].text.as_str();
                if let Some(p) = primitive(name) {
                    if !resolved.is_empty() {
                        errors.push((
                            *span,
                            ras_i18n::trf!(
                                "`{name}` は型引数を取りません",
                                "`{name}` takes no type arguments"
                            ),
                        ));
                    }
                    return p;
                }
                if tps.iter().any(|p| p.name == name) {
                    return Type::Param(name.to_string());
                }
                match name {
                    "number" => {
                        errors.push((
                            *span,
                            ras_i18n::tr!(
                                "`number` 型はありません。`int` または `double` を使ってください",
                                "There is no `number` type. Use `int` or `double`."
                            )
                            .into(),
                        ));
                        return Type::Error;
                    }
                    "Array" => {
                        if resolved.len() != 1 {
                            errors.push((
                                *span,
                                ras_i18n::tr!(
                                    "`Array<T>` の型引数は 1 つです",
                                    "`Array<T>` takes one type argument"
                                )
                                .into(),
                            ));
                            return Type::Error;
                        }
                        return Type::Array(Box::new(resolved[0].clone()));
                    }
                    "Map" => {
                        if resolved.len() != 2 {
                            errors.push((
                                *span,
                                ras_i18n::tr!(
                                    "`Map<K, V>` の型引数は 2 つです",
                                    "`Map<K, V>` takes two type arguments"
                                )
                                .into(),
                            ));
                            return Type::Error;
                        }
                        if resolved[1].is_array() && resolved[1].has_struct() {
                            errors.push((
                                *span,
                                ras_i18n::tr!(
                                    "構造体の配列は `Map` の値にできません",
                                    "An array of structs cannot be a `Map` value"
                                )
                                .into(),
                            ));
                            return Type::Error;
                        }
                        // Structs cannot live in a Dictionary (a Variant): such a map is a generated
                        // class that keeps the values in a struct array and maps keys to indices.
                        if let (Type::Struct(_), Some(c)) = (&resolved[1], struct_map_class(prog)) {
                            return Type::Class(c, resolved);
                        }
                        return Type::Map(
                            Box::new(resolved[0].clone()),
                            Box::new(resolved[1].clone()),
                        );
                    }
                    "Comparable" | "Numeric" | "ObjectType" => {
                        errors.push((*span, ras_i18n::trf!("`{name}` は型パラメータの制約（`T extends {name}`）としてのみ使えます", "`{name}` can only be used as a type parameter constraint (`T extends {name}`)")));
                        return Type::Error;
                    }
                    _ => {}
                }
            }
            let sym = type_sym(prog, m, path).map(|(_, s)| s);
            let display = path
                .iter()
                .map(|p| p.text.as_str())
                .collect::<Vec<_>>()
                .join(".");
            match sym {
                Some(Sym::Class(c)) => {
                    let expected = prog.classes[c].type_params.len();
                    // Omitted trailing type arguments take their defaults (`interface Sheets<T = Worksheet | Chart>`).
                    if resolved.len() < expected {
                        let defaults: Vec<Option<Type>> = prog.classes[c].type_params
                            [resolved.len()..]
                            .iter()
                            .map(|p| p.default.clone())
                            .collect();
                        if defaults.iter().all(|d| d.is_some()) {
                            resolved.extend(defaults.into_iter().flatten());
                        }
                    }
                    // A host collection without its element type (`Excel.Sheets`) holds objects.
                    if resolved.is_empty() && prog.classes[c].kind == ClassKind::Host {
                        resolved = vec![Type::Object; expected];
                    }
                    if resolved.len() != expected {
                        errors.push((
                            *span,
                            ras_i18n::trf!(
                                "`{display}` の型引数は {expected} 個です（{} 個指定されています）",
                                "`{display}` takes {expected} type arguments ({} given)",
                                resolved.len()
                            ),
                        ));
                        return Type::Error;
                    }
                    Type::Class(c, resolved)
                }
                Some(Sym::Enum(e)) => Type::Enum(e),
                Some(Sym::Struct(s)) => Type::Struct(s),
                Some(Sym::Alias(t)) => t,
                // A user form's name is its default instance and its type (spec §14.11.9).
                Some(Sym::Var(v)) if matches!(&prog.vars[v].ty, Type::Class(c, _) if prog.form_module_of(*c).is_some() && prog.vars[v].declared) => {
                    prog.vars[v].ty.clone()
                }
                Some(_) => {
                    errors.push((
                        *span,
                        ras_i18n::trf!(
                            "`{display}` は型ではありません",
                            "`{display}` is not a type"
                        ),
                    ));
                    Type::Error
                }
                None => {
                    errors.push((
                        *span,
                        ras_i18n::trf!(
                            "型 `{display}` が見つかりません",
                            "Type `{display}` not found"
                        ),
                    ));
                    Type::Error
                }
            }
        }
    }
}

/// The module an `import ... from "<source>"` in module `m` names: a project module for a
/// relative path (`./util`, `../lib/str`), a bundled library module otherwise.
/// The module an `import` names (spec §15.4): a path from the project root (`src/main`,
/// `test/helper`), or the name of a bundled library (`validation`). The test side is only
/// visible from the test side. A relative path (`./util`, deprecated) is also resolved.
pub fn import_target(prog: &Program, m: ModuleId, source: &str) -> Option<ModuleId> {
    if let Some(name) = source.strip_prefix("vba:") {
        return vba_module(prog, name);
    }
    let t = if source.starts_with('.') {
        relative_import_target(prog, m, source)
    } else if let Some(t) = import_by_root(prog, source) {
        Some(t)
    } else {
        return prog
            .modules
            .iter()
            .position(|x| x.kind == ModuleKind::Std && x.key == source);
    }?;
    (prog.modules[m].is_test() || !prog.modules[t].is_test()).then_some(t)
}

/// The type definitions of the standard module `vba/<name>.bas` (`import … from "vba:<name>"`,
/// spec §14.7). The name is compared without regard to case, as VBA does.
pub fn vba_module(prog: &Program, name: &str) -> Option<ModuleId> {
    prog.modules.iter().position(|x| {
        x.kind == ModuleKind::TypeDef
            && x.key
                .strip_prefix("vba:")
                .is_some_and(|k| k.eq_ignore_ascii_case(name))
    })
}

/// A user module by its path from the project root, without `.ras` (`src/util/str`).
pub fn import_by_root(prog: &Program, source: &str) -> Option<ModuleId> {
    let path = source.strip_suffix(".ras").unwrap_or(source);
    if path.is_empty() || !path.contains('/') {
        return None;
    }
    prog.modules.iter().position(|x| {
        x.kind == ModuleKind::User && x.project_path().strip_suffix(".ras") == Some(path)
    })
}

/// A relative import (deprecated, `W0121`): from the file itself (`../src/main` in
/// `objects/Sheet1.ras`), or else as if the file were in `src/` (`./util` from a form).
fn relative_import_target(prog: &Program, m: ModuleId, source: &str) -> Option<ModuleId> {
    if let Some(t) = import_by_path(prog, m, source) {
        return Some(t);
    }
    if prog.modules[m].is_test() {
        return None;
    }
    let base = prog.modules[m]
        .key
        .rsplit_once('/')
        .map(|(d, _)| d.to_string())
        .unwrap_or_default();
    let mut parts: Vec<&str> = if base.is_empty() {
        Vec::new()
    } else {
        base.split('/').collect()
    };
    for seg in source.split('/') {
        match seg {
            "." | "" => {}
            ".." => {
                parts.pop();
            }
            s => parts.push(s),
        }
    }
    let key = parts.join("/");
    let key = key.strip_suffix(".ras").unwrap_or(&key);
    prog.modules
        .iter()
        .position(|x| x.kind == ModuleKind::User && x.key == key && !x.is_test())
}

/// How an `import` names module `t`: its path from the project root, without `.ras`.
pub fn root_import_path(prog: &Program, t: ModuleId) -> String {
    let md = &prog.modules[t];
    if md.kind == ModuleKind::Std {
        return md.key.clone();
    }
    let path = md.project_path();
    path.strip_suffix(".ras").unwrap_or(&path).to_string()
}

/// A path relative to the importing file (`./helper`, `../src/report`).
fn import_by_path(prog: &Program, m: ModuleId, source: &str) -> Option<ModuleId> {
    let from = prog.modules[m].project_path();
    let mut parts: Vec<&str> = from
        .rsplit_once('/')
        .map(|(d, _)| d.split('/').collect())
        .unwrap_or_default();
    for seg in source.split('/') {
        match seg {
            "." | "" => {}
            ".." => {
                parts.pop()?;
            }
            s => parts.push(s),
        }
    }
    let path = parts.join("/");
    let path = path.strip_suffix(".ras").unwrap_or(&path);
    prog.modules.iter().position(|x| {
        x.kind == ModuleKind::User && x.project_path().strip_suffix(".ras") == Some(path)
    })
}

/// The bundled class that implements `Map<K, V>` for struct values.
pub fn struct_map_class(prog: &Program) -> Option<ClassId> {
    let m = prog.module_by_key(STRUCT_MAP_MODULE)?;
    match prog.modules[m].exports.get("RAS_StructMap") {
        Some(Sym::Class(c)) => Some(*c),
        _ => None,
    }
}

pub const STRUCT_MAP_MODULE: &str = "ras_collections";

/// The bundled libraries written in RAS whose functions are emitted as `RAS_<Prefix><Name>` (the
/// name a project would not use, and no member of Excel that VBA would re-case): key → VBA module,
/// `implicit`, prefix. `implicit`: their exported extension methods are in scope in every module
/// (spec §3.2.4); the others are imported by key (`import * as path from "path"`). The prefix keeps
/// apart the public functions of the same name in two libraries (`csv.parse` is `RAS_CsvParse`,
/// `json.parse` is `RAS_JsonParse`), and from the procedures of the run time (`path.join` is
/// `RAS_PathJoin`: `RAS_Join` joins an array). Two public procedures of the same name in two
/// standard modules make every unqualified call of that name a compile error in Excel ("名前が適切
/// ではありません"), found only when the whole project is compiled.
pub const BUNDLED_LIBS: &[(&str, &str, bool, &str)] = &[
    ("ras_book", "RAS_Book", true, ""),
    ("ras_sheet", "RAS_Sheet", true, ""),
    ("ras_range", "RAS_Range", true, ""),
    ("ras_text", "RAS_Text", true, ""),
    ("ras_array", "RAS_Array", true, ""),
    ("path", "RAS_Path", false, "Path"),
    ("fs", "RAS_Fs", false, ""),
    ("csv", "RAS_Csv", false, "Csv"),
    ("json", "RAS_Json", false, "Json"),
    ("xml", "RAS_Xml", false, "Xml"),
];

/// The VBA module of a bundled library, by key.
pub fn bundled_lib(key: &str) -> Option<&'static (&'static str, &'static str, bool, &'static str)> {
    BUNDLED_LIBS.iter().find(|l| l.0 == key)
}

/// The bundled form validation library (spec §14.11.12): `import { z, FormValidator } from "validation"`.
pub const VALIDATION_MODULE: &str = "validation";

/// The bundled library of dialogs built in code (spec §14.11.15): `import { Dialog } from "dialog"`.
pub const DIALOG_MODULE: &str = "dialog";
/// The empty form the dialogs fill with controls at run time.
pub const DIALOG_FORM: &str = "RAS_Dialog";

/// A control of a form that RAS composes of MSForms controls (spec §14.11.13, §14.11.14): the
/// form holds an object of a bundled class under the control's name.
pub struct Composite {
    /// FormSpec type (`ProgressBar`).
    pub control_type: &'static str,
    /// Key of the bundled module with the class, and the VBA name of that module.
    pub module: &'static str,
    pub vba_module: &'static str,
    /// The class (exported by the module).
    pub class: &'static str,
    /// The part whose events `@on("<name>.<event>")` receives: (suffix, MSForms type).
    pub events: Option<(&'static str, &'static str)>,
    /// Events of parts passed to the object: (suffix, MSForms type, event, method).
    pub hooks: &'static [(&'static str, &'static str, &'static str, &'static str)],
}

/// The composed controls.
pub const COMPOSITES: &[Composite] = &[
    Composite {
        control_type: "ProgressBar",
        module: "progressbar",
        vba_module: "RAS_ProgressBar",
        class: "ProgressBar",
        events: None,
        hooks: &[],
    },
    Composite {
        control_type: "FilePicker",
        module: "filepicker",
        vba_module: "RAS_FilePicker",
        class: "FilePicker",
        events: Some(("_Text", "TextBox")),
        hooks: &[
            ("_Button", "CommandButton", "Click", "RAS_Click"),
            ("_Text", "TextBox", "Exit", "RAS_Exit"),
        ],
    },
];

/// The composed control of FormSpec type `control_type`.
pub fn composite(control_type: &str) -> Option<&'static Composite> {
    COMPOSITES
        .iter()
        .find(|c| c.control_type.eq_ignore_ascii_case(control_type.trim()))
}

/// The bundled class of a composed control type.
pub fn composite_class(prog: &Program, control_type: &str) -> Option<ClassId> {
    let c = composite(control_type)?;
    let m = prog.module_by_key(c.module)?;
    match prog.modules[m].exports.get(c.class) {
        Some(Sym::Class(id)) => Some(*id),
        _ => None,
    }
}

/// The bundled type definitions of the test API (`describe`, `expect`, ...; spec §14.12.4).
pub const TEST_DEFS_MODULE: &str = "test.d";

/// Import-key prefix of the test files and their helper modules (`test/a.test.ras` has the
/// key `@test/test/a.test`): they are apart from the modules built into the workbook.
pub const TEST_KEY_PREFIX: &str = "@test/";

/// Import-key prefix of a form's code-behind (`forms/<Name>.ras` has the key `<forms>/<Name>`).
/// It cannot be spelled by a relative import, so a code-behind is never imported.
pub const FORM_KEY_PREFIX: &str = "<forms>/";

/// Import-key prefix of the file of a sheet or of `ThisWorkbook` (`objects/<CodeName>.ras` has
/// the key `<objects>/<CodeName>`, spec §12.2).
pub const OBJECT_KEY_PREFIX: &str = "<objects>/";

fn anon_struct(
    prog: &mut Program,
    m: ModuleId,
    kind: StructKind,
    fields: Vec<(String, Type, bool)>,
    span: Span,
    errors: &mut Vec<(Span, String)>,
) -> Type {
    if fields.iter().any(|f| f.1.is_error()) {
        return Type::Error;
    }
    if fields.iter().any(|f| f.1.contains_param()) {
        errors.push((span, ras_i18n::tr!("型パラメータを含むタプル・オブジェクト型は使えません。`struct` を宣言するか、具体的な型で書いてください", "Tuple and object types containing type parameters are not allowed. Declare a `struct` or use concrete types.").into()));
        return Type::Error;
    }
    if let Some(bad) = fields
        .iter()
        .find(|f| matches!(f.1, Type::Void | Type::Null | Type::Ns(_)))
    {
        errors.push((
            span,
            ras_i18n::trf!(
                "`{}` はフィールドの型にできません",
                "`{}` cannot be the type of a field",
                prog.show(&bad.1)
            ),
        ));
        return Type::Error;
    }
    Type::Struct(prog.intern_struct(m, kind, fields))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn module_names() {
        assert_eq!(vba_module_name("strutil"), "Strutil");
        assert_eq!(vba_module_name("str_util"), "StrUtil");
        assert_eq!(vba_module_name("sub/excel-util"), "ExcelUtil");
        assert_eq!(vba_module_name("StrUtil"), "StrUtil");
        assert_eq!(vba_module_name("1st"), "Mod1st");
    }
}
