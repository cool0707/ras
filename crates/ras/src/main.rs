//! `ras` — the RAS toolchain in a single binary (spec §7.3).

use std::collections::{HashMap, HashSet};
use std::path::{Path, PathBuf};
use std::process::ExitCode;

use clap::{Parser, Subcommand};
use ras_i18n::{tr, trf};

mod book;
mod book_new;
mod doc;
mod excel;
mod forms;
mod help_en;
mod project;
mod ribbon;
mod run;
mod sheet;
mod test;
mod typegen;
mod typelib;
mod unmanaged;
mod web;
use ras_compiler::vba::VModuleKind;
use ras_compiler::{BuildOptions, BuildOutput, Config, Diagnostic, ModuleKind, Program, Severity};

#[derive(Parser)]
#[command(
    name = "ras",
    version,
    about = "RAS: TypeScript ライクな構文から VBA へトランスパイルする Better VBA"
)]
struct Cli {
    /// プロジェクトのルート（ras.toml のあるディレクトリ）。省略時はカレントディレクトリから上へ探す
    #[arg(long, global = true, value_name = "DIR")]
    project: Option<PathBuf>,
    /// 診断（エラー・警告）の出力形式。json は 1 行 1 件の JSON（コード・重大度・メッセージ・範囲・修正内容）を標準出力に出す
    #[arg(long, global = true, value_enum, default_value_t = MessageFormat::Human, value_name = "FORMAT")]
    message_format: MessageFormat,
    #[command(subcommand)]
    command: Command,
}

#[derive(clap::ValueEnum, Clone, Copy, PartialEq, Eq)]
enum MessageFormat {
    Human,
    Json,
}

/// `--message-format json`: diagnostics are written as JSON Lines.
static JSON_MESSAGES: std::sync::atomic::AtomicBool = std::sync::atomic::AtomicBool::new(false);

#[derive(Subcommand)]
enum Command {
    /// ras.toml と雛形を生成する
    Init {
        /// 作成先ディレクトリ
        #[arg(default_value = ".")]
        dir: PathBuf,
        /// 空のマクロ有効ブックも作成する（例: --workbook Book.xlsm）
        #[arg(long, value_name = "FILE")]
        workbook: Option<String>,
    },
    /// 型チェック・リントのみ行う
    Check {
        /// 機械的に直せる警告（Excel / VBA のメンバー名の大文字小文字など）をソースに書き戻す
        #[arg(long)]
        fix: bool,
        /// stand-in: RAS 上の実行（ras run・ras test・Excel を使わないデバッグ実行）の Excel 互換レイヤーで使えないものも警告する
        #[arg(long, value_enum, value_name = "TARGET")]
        target: Option<CheckTarget>,
    },
    /// VBA ファイルを build/ に出力する（--target js でデバッグ実行用のファイルを build/debug/ に出力する）
    Build {
        #[command(flatten)]
        build: BuildArgs,
        /// 出力形式（vba: VBA モジュール / js: デバッグ実行用のファイルとソースマップ）
        #[arg(long, value_enum, default_value_t = Target::Vba)]
        target: Target,
    },
    /// 変更を監視して再ビルドする（ブックが Excel で開いていればライブ同期、閉じていればオフライン書き込みを行う）
    Watch(BuildArgs),
    /// Excel を起動せず、ブックファイル内の VBA プロジェクトを直接書き換える
    Pack {
        /// 対象ブック（省略時は ras.toml の project.workbook）
        book: Option<PathBuf>,
        #[command(flatten)]
        build: BuildArgs,
        /// .xlsx を .xlsm に変換して出力する（元ファイルは書き換えない）
        #[arg(long)]
        convert: bool,
        /// 出力先（省略時は対象ブックを置き換える）
        #[arg(long, value_name = "FILE")]
        output: Option<PathBuf>,
        /// VBE 上で編集された RAS 管理モジュール（ドリフト）を上書きする
        #[arg(long)]
        overwrite: bool,
        /// 画面に表示しない Excel を起動して、その Excel から書き込む（Windows のみ。ブックのマクロは実行しない）
        #[arg(long)]
        via_excel: bool,
        /// RAS on web で動かせるよう、テスト以外のソースをブックに埋め込む（ras.toml の pack.web = true と同じ）
        #[arg(long, conflicts_with = "no_web")]
        web: bool,
        /// ras.toml の pack.web = true を打ち消し、埋め込まれたソースを取り除く
        #[arg(long)]
        no_web: bool,
    },
    /// Excel を起動せず、ブックファイルから VBA ソースを vba/ に取り出す
    Unpack {
        /// 対象ブック（省略時は ras.toml の project.workbook）
        book: Option<PathBuf>,
        /// VBA の代わりに、ras pack --web で埋め込んだソースをプロジェクトとして取り出す
        #[arg(long)]
        web: bool,
        /// --web の取り出し先のフォルダー（省略時はブックと同じフォルダーの <ブック名>/）
        #[arg(long, value_name = "DIR", requires = "web")]
        out: Option<PathBuf>,
    },
    /// ソースを整形する
    Fmt {
        /// 対象ファイル（省略時は src/ 以下のすべての .ras）
        files: Vec<PathBuf>,
        /// 書き換えず、整形が必要なファイルがあれば失敗する
        #[arg(long)]
        check: bool,
    },
    /// ユーザーフォーム（forms/<Name>.form.json と forms/<Name>.ras）を扱う
    Form {
        #[command(subcommand)]
        action: FormCommand,
    },
    /// 関数を Excel を使わずに RAS 上で実行し、出力・エラー・変更されたセルを表示する
    Run(run::RunArgs),
    /// 構文と Excel の操作の早見表（TypeScript との違い、型、関数、エラー処理、テスト、コマンド）を表示する
    Cheatsheet,
    /// エラー・警告のコード（E0301 など）の説明、典型的な原因、直し方を表示する
    Explain {
        /// コード（省略するとコードの一覧）
        code: Option<String>,
    },
    /// 型定義の API（シグネチャ・説明・VBA での名前・Excel 互換レイヤーで使えるか）を表示する
    Doc(doc::DocArgs),
    /// テスト（test/**/*.test.ras）を Excel を使わずに RAS 上で実行する
    Test(test::TestArgs),
    /// ブックの中身をテキストで見る・比べる（Excel は不要）
    Book {
        #[command(subcommand)]
        action: book::BookCommand,
    },
    /// プロジェクトの名前の変更（ras.toml・ブック・フォルダー）
    Project {
        #[command(subcommand)]
        action: project::ProjectCommand,
    },
    /// シートの追加・複製・削除・名前の変更を、ブックと objects/ のファイルに一緒に行う
    ///
    /// プロジェクトのブックのシートはこのコマンドで変える。ras book edit --op の sheet はブックだけを変えるので、objects/ にファイルの無いブック（テスト用のブックなど）に使う
    Sheet {
        #[command(subcommand)]
        action: sheet::SheetCommand,
    },
    /// Excel を起動してプロジェクトの関数を実行する・VBA をコンパイルする（ブックのコピーで行う。Windows のみ）
    Excel {
        #[command(subcommand)]
        action: excel::ExcelCommand,
    },
    /// LSP サーバとして起動する（VS Code 拡張から呼ばれる）
    Lsp {
        #[arg(long)]
        stdio: bool,
    },
    /// Excel で開いているブックの VBA プロジェクトへ、モジュールとユーザーフォームを 1 回だけ反映する（ライブ同期。Windows のみ）
    Sync {
        #[command(flatten)]
        build: BuildArgs,
        /// VBE 上で編集された RAS 管理モジュール（ドリフト）と、同名の手書きモジュール・VBE で作ったフォームを上書きする
        #[arg(long)]
        overwrite: bool,
        /// ブックの手書きの VBA を vba/ に取り込む（Excel → ローカル。保存されたブックのファイルを読む）
        #[arg(long)]
        pull: bool,
    },
    /// Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にする（ライブ同期に必要。Windows のみ）
    Setup {
        /// 確認せずに設定する
        #[arg(short, long)]
        yes: bool,
        /// 今の設定を表示するだけで、変えない
        #[arg(long, conflicts_with = "disable")]
        check: bool,
        /// 設定を無効に戻す
        #[arg(long)]
        disable: bool,
    },
    /// COM タイプライブラリ（.tlb、またはタイプライブラリを持つ .dll / .olb / .ocx / .exe）から型定義（.d.ras）を生成する
    Typegen {
        /// タイプライブラリのファイル
        typelib: PathBuf,
        /// 書き込むファイル（既定: プロジェクトの types/<ライブラリ名>.d.ras）
        #[arg(short, long)]
        output: Option<PathBuf>,
        /// ファイルに書かず、標準出力に出す
        #[arg(long, conflicts_with = "output")]
        stdout: bool,
    },
}

#[derive(Subcommand)]
enum FormCommand {
    /// 新しいユーザーフォームの雛形（forms/<Name>.form.json とコードビハインド forms/<Name>.ras）を作る
    New {
        /// フォーム名（VBA の識別子）
        name: String,
    },
    /// forms/ のユーザーフォームを検査する（ブックへの書き込みと同じ生成まで行う）
    Check,
    /// ブックにあるユーザーフォームを forms/ に取り出す（デザイン・コード・Image の画像）
    Pull {
        /// 取り出すフォーム名（省略時はブックのすべてのフォーム）
        names: Vec<String>,
        /// 対象ブック（省略時は ras.toml の project.workbook）
        #[arg(long, value_name = "FILE")]
        book: Option<PathBuf>,
        /// forms/ に既にあるファイルを置き換える
        #[arg(long)]
        force: bool,
    },
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum CheckTarget {
    /// The VBA that runs in Excel (the default).
    Excel,
    /// The Excel stand-in of the runs on RAS (`ras run`, `ras test`, debugging without Excel).
    StandIn,
}

// Written by hand for the help of the values in the display language.
impl clap::ValueEnum for CheckTarget {
    fn value_variants<'a>() -> &'a [Self] {
        &[CheckTarget::Excel, CheckTarget::StandIn]
    }

    fn to_possible_value(&self) -> Option<clap::builder::PossibleValue> {
        Some(match self {
            CheckTarget::Excel => clap::builder::PossibleValue::new("excel").help(tr!(
                "Excel で動かす VBA（既定）",
                "The VBA that runs in Excel (the default)"
            )),
            CheckTarget::StandIn => clap::builder::PossibleValue::new("stand-in").help(tr!(
                "RAS 上の実行（ras run・ras test・Excel を使わないデバッグ実行）の Excel 互換レイヤー",
                "The Excel stand-in of the runs on RAS (ras run, ras test, debugging without Excel)"
            )),
        })
    }
}

#[derive(clap::ValueEnum, Clone, Copy, PartialEq, Eq)]
enum Target {
    Vba,
    Js,
}

#[derive(clap::Args, Clone, Default)]
struct BuildArgs {
    /// 最適化レベル既定 2、行番号（Erl）なしでビルドする
    #[arg(long)]
    release: bool,
    /// 最適化レベル（0: 展開なし / 1: ループ内自動展開 / 2: 積極的）
    #[arg(short = 'O', value_name = "LEVEL")]
    opt: Option<u8>,
    /// 生成 VBA に行番号を付ける / 付けない（既定は ras.toml の build.erl）
    #[arg(long, value_name = "BOOL")]
    erl: Option<bool>,
}

fn main() -> ExitCode {
    ras_i18n::init();
    use clap::{CommandFactory, FromArgMatches};
    let matches = help_en::localize(Cli::command()).get_matches();
    let cli = Cli::from_arg_matches(&matches).unwrap_or_else(|e| e.exit());
    JSON_MESSAGES.store(
        cli.message_format == MessageFormat::Json,
        std::sync::atomic::Ordering::Relaxed,
    );
    match run(cli) {
        Ok(code) => code,
        Err(msg) => {
            eprintln!("error: {msg}");
            ExitCode::from(2)
        }
    }
}

/// "N errors" after the diagnostics.
fn errors_found(n: usize) -> String {
    trf!("{n} 件のエラーがあります", "{n} error(s)")
}

fn no_book_in_config() -> &'static str {
    tr!(
        "対象ブックを指定してください（ras.toml の project.workbook が未設定です）",
        "Specify the workbook (project.workbook is not set in ras.toml)"
    )
}

fn find_root(explicit: Option<&Path>) -> Result<PathBuf, String> {
    if let Some(p) = explicit {
        // Absolute: the commands that run a program in the project's folder (`ras run`,
        // `ras test`) give it paths of the project too, which a relative one would get wrong.
        return std::path::absolute(p).map_err(|e| format!("{}: {e}", p.display()));
    }
    let cwd = std::env::current_dir().map_err(|e| e.to_string())?;
    let mut dir: &Path = &cwd;
    loop {
        if dir.join("ras.toml").is_file() {
            return Ok(dir.to_path_buf());
        }
        match dir.parent() {
            Some(p) => dir = p,
            None => return Err(tr!("ras.toml が見つかりません。`ras init` でプロジェクトを作成するか、--project で指定してください", "ras.toml not found. Create a project with `ras init`, or specify it with --project").into()),
        }
    }
}

fn workbook_path(root: &Path, cfg: &Config, explicit: Option<&Path>) -> Option<PathBuf> {
    let p = explicit
        .map(Path::to_path_buf)
        .or_else(|| cfg.project.workbook.as_ref().map(PathBuf::from))?;
    Some(if p.is_absolute() { p } else { root.join(p) })
}

/// Loads and analyses the project. Sheet code names come from the workbook when it can be read.
/// `book` is a path already resolved with [`workbook_path`]; without it the project's workbook is used.
fn analyze(root: &Path, args: &BuildArgs, book: Option<&Path>) -> Result<Program, String> {
    analyze_project(root, args, book, false)
}

/// The project with its tests (spec §14.12.2): what `ras check` and `ras test` look at.
fn analyze_with_tests(root: &Path) -> Result<Program, String> {
    analyze_project(root, &BuildArgs::default(), None, true)
}

fn analyze_project(
    root: &Path,
    args: &BuildArgs,
    book: Option<&Path>,
    tests: bool,
) -> Result<Program, String> {
    let ras_sync::Loaded {
        mut project,
        unread_workbook,
    } = ras_sync::load_project(root, book, tests)?;
    if let Some(level) = args.opt {
        project.config.build.opt_level = level;
    } else if args.release {
        project.config.build.opt_level = project.config.build.opt_level.max(2);
    }
    if let Some((book, e)) = unread_workbook {
        eprintln!(
            "warning: {}",
            trf!(
                "{} のシート名を読み取れませんでした: {e}",
                "could not read the sheet names of {}: {e}",
                book.display()
            )
        );
    }
    Ok(project.analyze())
}

/// Writes the mechanical corrections of `prog` back to the user's source files. Returns how many were applied.
fn apply_fixes(prog: &Program) -> Result<usize, String> {
    let mut count = 0;
    for md in prog.modules.iter().filter(|m| m.kind == ModuleKind::User) {
        let fixes: Vec<&ras_compiler::Fix> =
            prog.fixes.iter().filter(|f| f.module == md.id).collect();
        if fixes.is_empty() {
            continue;
        }
        let fixed = ras_compiler::apply_fixes(&md.text, &fixes);
        if fixed == *md.text {
            continue;
        }
        // The same place can be reported more than once (a generic function checked per instantiation).
        let mut places: Vec<u32> = fixes.iter().map(|f| u32::from(f.span.start())).collect();
        places.sort_unstable();
        places.dedup();
        count += places.len();
        // `load_project` drops a byte-order mark: keep the one the file has.
        let had_bom = std::fs::read(&md.path).is_ok_and(|b| b.starts_with(&[0xEF, 0xBB, 0xBF]));
        let out = if had_bom {
            format!("\u{feff}{fixed}")
        } else {
            fixed
        };
        std::fs::write(&md.path, out).map_err(|e| format!("{}: {e}", md.path.display()))?;
    }
    Ok(count)
}

/// Prints diagnostics (with the offending source line) and returns the number of errors.
fn report(prog: &Program, diags: &[Diagnostic], show_hints: bool) -> usize {
    let mut items: Vec<&Diagnostic> = diags
        .iter()
        .filter(|d| show_hints || d.severity <= Severity::Warning)
        .filter(|d| prog.shows(d))
        .collect();
    items.sort_by_key(|d| (d.module, u32::from(d.span.start())));
    if JSON_MESSAGES.load(std::sync::atomic::Ordering::Relaxed) {
        for d in &items {
            println!("{}", diagnostic_json(prog, d));
        }
        return items.iter().filter(|d| d.is_error()).count();
    }
    for d in &items {
        let sev = match d.severity {
            Severity::Error => "error",
            Severity::Warning => "warning",
            Severity::Info => "info",
            Severity::Hint => "hint",
        };
        eprintln!("{sev}[{}]: {}", d.code, d.message);
        if let Some(m) = d.module {
            let md = &prog.modules[m];
            let start = u32::from(d.span.start());
            let (line, col) = md.line_col_utf16(start);
            eprintln!("  --> {}:{}:{}", md.rel_path, line + 1, col + 1);
            let ls = md.line_starts[line as usize] as usize;
            let le = md.text[ls..].find('\n').map_or(md.text.len(), |i| ls + i);
            let src = md.text[ls..le].trim_end_matches('\r');
            let prefix: String = md.text[ls..(start as usize).min(le)]
                .chars()
                .map(|c| if c == '\t' { '\t' } else { ' ' })
                .collect();
            let width = md.text[(start as usize).min(le)
                ..(u32::from(d.span.end()) as usize).clamp(start as usize, le)]
                .chars()
                .count()
                .max(1);
            eprintln!(
                "   |\n{:>3}| {src}\n   | {prefix}{}",
                line + 1,
                "^".repeat(width)
            );
            for r in related_of(prog, d) {
                let at = &prog.modules[r.at_module];
                let (l, c) = at.line_col_utf16(u32::from(r.at.start()));
                eprintln!("   = {}: {}:{}:{}", r.message, at.rel_path, l + 1, c + 1);
            }
        }
        eprintln!();
    }
    let errors = items.iter().filter(|d| d.is_error()).count();
    static HINTED: std::sync::Once = std::sync::Once::new();
    if errors > 0 {
        HINTED.call_once(|| {
            let code = items
                .iter()
                .find(|d| d.is_error())
                .map(|d| d.code)
                .unwrap_or("E0301");
            eprintln!(
                "{}",
                trf!(
                    "（エラーの説明と直し方: ras explain <コード>。例: ras explain {code}）",
                    "(For what an error means and how to fix it: ras explain <code>, e.g. ras explain {code})"
                )
            )
        });
    }
    errors
}

/// A diagnostic as `--message-format json` writes it: lines and columns are 1-based, columns
/// in UTF-16 code units (as editors count them); `fixes` are the edits `ras check --fix` makes.
/// The places related to diagnostic `d` (spec §14.15).
fn related_of<'a>(
    prog: &'a Program,
    d: &'a Diagnostic,
) -> impl Iterator<Item = &'a ras_compiler::Related> {
    prog.related.iter().filter(move |r| {
        Some(r.module) == d.module && r.start == u32::from(d.span.start()) && r.code == d.code
    })
}

fn diagnostic_json(prog: &Program, d: &Diagnostic) -> serde_json::Value {
    use serde_json::json;
    let severity = match d.severity {
        Severity::Error => "error",
        Severity::Warning => "warning",
        Severity::Info => "info",
        Severity::Hint => "hint",
    };
    let mut out =
        json!({ "type": "diagnostic", "code": d.code, "severity": severity, "message": d.message });
    let range = |m: usize, span: ras_syntax::ast::Span| {
        let md = &prog.modules[m];
        let (l1, c1) = md.line_col_utf16(u32::from(span.start()));
        let (l2, c2) = md.line_col_utf16(u32::from(span.end()));
        json!({ "start": { "line": l1 + 1, "column": c1 + 1 }, "end": { "line": l2 + 1, "column": c2 + 1 } })
    };
    if let Some(m) = d.module {
        out["file"] = json!(prog.modules[m].rel_path);
        out["range"] = range(m, d.span);
        // The corrections of this diagnostic: those of its code inside its range.
        let fixes: Vec<serde_json::Value> = prog
            .fixes
            .iter()
            .filter(|f| f.module == m && f.code == d.code && f.span.start() >= d.span.start() && f.span.end() <= d.span.end())
            .map(|f| json!({ "file": prog.modules[m].rel_path, "range": range(m, f.span), "newText": f.replacement }))
            .collect();
        if !fixes.is_empty() {
            out["fixes"] = json!(fixes);
        }
        let related: Vec<serde_json::Value> = related_of(prog, d)
            .map(|r| json!({ "file": prog.modules[r.at_module].rel_path, "range": range(r.at_module, r.at), "message": r.message }))
            .collect();
        if !related.is_empty() {
            out["related"] = json!(related);
        }
    }
    if ras_explain::find(d.code).is_some() {
        out["explain"] = json!(format!("ras explain {}", d.code));
    }
    out
}

/// Compiles the project; `None` when there were errors.
fn compile(
    root: &Path,
    args: &BuildArgs,
    book: Option<&Path>,
) -> Result<Option<(Program, BuildOutput)>, String> {
    compile_with(root, args, book, false, false)
}

/// `no_attributes`: for code that goes through `CodeModule.AddFromString`, which rejects `Attribute` lines (spec §16.1.3).
/// `test_bridge`: with the module through which `ras test --excel` calls the project (spec §14.12.7).
fn compile_with(
    root: &Path,
    args: &BuildArgs,
    book: Option<&Path>,
    no_attributes: bool,
    test_bridge: bool,
) -> Result<Option<(Program, BuildOutput)>, String> {
    // The copy of `ras test --excel` also has the test files that run as VBA (spec §14.12.7).
    let prog = analyze_project(root, args, book, test_bridge)?;
    let errors = report(&prog, &prog.diagnostics, false);
    if errors > 0 {
        eprintln!("{}", errors_found(errors));
        return Ok(None);
    }
    let out = ras_compiler::build(
        &prog,
        &BuildOptions {
            release: args.release,
            erl: args.erl,
            no_attributes,
            test_bridge,
        },
    );
    let errors = report(&prog, &out.diagnostics, false);
    if errors > 0 {
        eprintln!("{}", errors_found(errors));
        return Ok(None);
    }
    Ok(Some((prog, out)))
}

/// Writes the build products to `build/`, removing generated files of modules that no longer exist.
fn write_build(root: &Path, prog: &Program, out: &BuildOutput) -> Result<PathBuf, String> {
    let dir = root.join("build");
    std::fs::create_dir_all(&dir).map_err(|e| format!("{}: {e}", dir.display()))?;
    let mut keep: HashSet<String> = HashSet::new();
    for f in out.files.iter().filter(|f| f.kind != VModuleKind::Form) {
        // Module files are stored in the target code page, as the VBE expects (spec §13.7).
        let path = dir.join(&f.file_name);
        std::fs::write(
            &path,
            ras_compiler::emit::encode(&f.full_text, prog.config.target.codepage),
        )
        .map_err(|e| format!("{}: {e}", path.display()))?;
        keep.insert(f.file_name.clone());
        let map = format!("{}.rasmap", f.name);
        std::fs::write(dir.join(&map), f.rasmap()).map_err(|e| e.to_string())?;
        keep.insert(map);
    }
    if let Ok(entries) = std::fs::read_dir(&dir) {
        for e in entries.flatten() {
            let name = e.file_name().to_string_lossy().to_string();
            let generated = [".bas", ".cls", ".doccls", ".rasmap"]
                .iter()
                .any(|ext| name.ends_with(ext));
            if generated && !keep.contains(&name) {
                let _ = std::fs::remove_file(e.path());
            }
        }
    }
    Ok(dir)
}

fn cmd_build(root: &Path, args: &BuildArgs) -> Result<ExitCode, String> {
    let Some((prog, out)) = compile(root, args, None)? else {
        return Ok(ExitCode::from(1));
    };
    if load_forms(root, prog.config.target.codepage, &out)?.is_none() {
        return Ok(ExitCode::from(1));
    }
    let dir = write_build(root, &prog, &out)?;
    let modules = out
        .files
        .iter()
        .filter(|f| f.kind != VModuleKind::Form)
        .count();
    println!(
        "{}",
        trf!(
            "{modules} 個のモジュールを {} に出力しました",
            "Wrote {modules} modules to {}",
            dir.display()
        )
    );
    Ok(ExitCode::SUCCESS)
}

/// `ras build --target js`: the debug build (spec §14.10). Runs the program as written,
/// so the optimisation options of the VBA build do not apply.
fn cmd_build_js(root: &Path, args: &BuildArgs) -> Result<ExitCode, String> {
    let Some(out) = build_debug(root, args)? else {
        return Ok(ExitCode::from(1));
    };
    let dir = root.join("build").join("debug");
    let entries = if out.entries.is_empty() {
        tr!("なし", "none").to_string()
    } else {
        out.entries.join(", ")
    };
    println!(
        "{}",
        trf!(
            "デバッグ実行用のファイルを {} に出力しました（実行できる関数: {entries}）",
            "Wrote the debug build to {} (functions that can be run: {entries})",
            dir.display()
        )
    );
    Ok(ExitCode::SUCCESS)
}

/// Writes the debug build into build/debug/; `None` (after printing the problems) when the
/// program has errors.
fn build_debug(root: &Path, args: &BuildArgs) -> Result<Option<ras_compiler::JsOutput>, String> {
    let prog = analyze(root, args, None)?;
    let errors = report(&prog, &prog.diagnostics, false);
    if errors > 0 {
        eprintln!("{}", errors_found(errors));
        return Ok(None);
    }
    let out = ras_compiler::build_js(&prog, "../../");
    let errors = report(&prog, &out.diagnostics, false);
    if errors > 0 {
        eprintln!("{}", errors_found(errors));
        return Ok(None);
    }
    run::write_js(&root.join("build").join("debug"), &out.files)?;
    Ok(Some(out))
}

/// `ras run`: builds the debug build and runs an entry point of it under Node, on the
/// stand-in for Excel.
fn cmd_run(root: &Path, args: &run::RunArgs) -> Result<ExitCode, String> {
    let Some(out) = build_debug(root, &BuildArgs::default())? else {
        return Ok(ExitCode::from(2));
    };
    run::run(root, &out, args)
}

/// `ras run --vba <book>`: converts the VBA of a workbook to a RAS project in memory
/// (`ras_form::vbarun`, spec §14.10.12), writes it to a folder with a copy of the workbook, and
/// runs it there as `ras run` runs a project. What cannot run is listed first.
fn cmd_run_vba(args: &run::RunArgs) -> Result<ExitCode, String> {
    let Some(book) = &args.vba else {
        return Ok(ExitCode::from(2));
    };
    let book = std::path::absolute(book).map_err(|e| format!("{}: {e}", book.display()))?;
    let bytes = std::fs::read(&book).map_err(|e| format!("{}: {e}", book.display()))?;
    let file_name = book
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_default();
    let converted = ras_form::vbarun::convert_bytes(&bytes, &file_name)
        .map_err(|e| format!("{}: {e}", book.display()))?;
    for line in converted.messages() {
        eprintln!("{line}");
    }
    let dir = match &args.vba_dir {
        Some(dir) => std::path::absolute(dir).map_err(|e| format!("{}: {e}", dir.display()))?,
        None => {
            use std::hash::{Hash, Hasher};
            let mut hasher = std::collections::hash_map::DefaultHasher::new();
            book.hash(&mut hasher);
            let stem = book
                .file_stem()
                .map(|n| n.to_string_lossy().to_string())
                .unwrap_or_default();
            std::env::temp_dir()
                .join("ras-vba")
                .join(format!("{stem}-{:08x}", hasher.finish() as u32))
        }
    };
    // What an earlier conversion left is not part of this one.
    for sub in ["src", ras_compiler::OBJECTS_DIR, "forms"] {
        let sub = dir.join(sub);
        if sub.is_dir() {
            std::fs::remove_dir_all(&sub).map_err(|e| format!("{}: {e}", sub.display()))?;
        }
    }
    for file in &converted.files {
        let path = dir.join(&file.path);
        if let Some(parent) = path.parent() {
            std::fs::create_dir_all(parent).map_err(|e| format!("{}: {e}", parent.display()))?;
        }
        std::fs::write(&path, &file.text).map_err(|e| format!("{}: {e}", path.display()))?;
    }
    let copy = dir.join(&file_name);
    std::fs::write(&copy, &bytes).map_err(|e| format!("{}: {e}", copy.display()))?;
    eprintln!(
        "{}",
        trf!(
            "変換したプロジェクト: {}",
            "The converted project: {}",
            dir.display()
        )
    );
    if !converted.errors.is_empty() {
        return Ok(ExitCode::from(2));
    }
    cmd_run(&dir, args)
}

/// Loads, validates and generates the forms of `forms/` with the code compiled from their
/// `.ras` code-behinds; `None` (after printing the problems) when there are errors.
fn load_forms(
    root: &Path,
    codepage: u16,
    out: &BuildOutput,
) -> Result<Option<Vec<ras_ovba::UserForm>>, String> {
    let (_, built) = forms::build(root, codepage, &forms::compiled_code(&out.files))?;
    let errors = forms::report(&built);
    if errors > 0 {
        eprintln!(
            "{}",
            trf!(
                "ユーザーフォームに {errors} 件のエラーがあります",
                "{errors} error(s) in the user forms"
            )
        );
        return Ok(None);
    }
    Ok(Some(built.forms))
}

struct PackArgs<'a> {
    book: Option<&'a Path>,
    convert: bool,
    output: Option<&'a Path>,
    overwrite: bool,
    /// Without the line about what was written (`ras excel` reports itself).
    quiet: bool,
    /// `ras test --excel`: also write the module through which the tests call the project's VBA
    /// (`ras_compiler::testbridge`), and what it calls into `ras-test-bridge.json` next to `output`.
    test_bridge: bool,
    /// `--web` (`Some(true)`) / `--no-web` (`Some(false)`); `None`: `[pack] web`. `ras test
    /// --excel`'s copy keeps what the workbook has (`keep_web`).
    web: Option<bool>,
    keep_web: bool,
}

/// `ras test --excel`: writes what the tests can call through the module `RAS_TestBridge`
/// next to the copy of the workbook (spec §14.12.7); nothing when it calls nothing.
fn write_test_bridge(
    prog: &ras_compiler::Program,
    files: &[ras_compiler::OutputFile],
    output: Option<&Path>,
) -> Result<(), String> {
    let Some(dir) = output.and_then(Path::parent) else {
        return Ok(());
    };
    let json = dir.join(TEST_BRIDGE_FILE);
    let _ = std::fs::remove_file(&json);
    match ras_compiler::testbridge::calls(prog, files) {
        Some(calls) => {
            std::fs::write(&json, calls.to_string()).map_err(|e| format!("{}: {e}", json.display()))
        }
        None => Ok(()),
    }
}

/// What `write_test_bridge` writes next to the copy of the workbook.
pub(crate) const TEST_BRIDGE_FILE: &str = "ras-test-bridge.json";

/// What stops `ras pack`, with the hints of the offline write.
fn pack_plan_error(book: &Path, e: ras_sync::plan::PlanError) -> String {
    use ras_sync::plan::PlanError;
    match e {
        PlanError::HandWritten(names) => trf!(
            "ブックには RAS が生成したものではない同名のモジュールがあります: {}\n  このまま書き込むと手書きのコードが失われます。`ras unpack` で vba/ に取り出してモジュール名を変えるか、RAS 側のファイル名を変えてください。置き換えてよい場合は --overwrite を付けてください",
            "The workbook has modules of the same name that RAS did not generate: {}\n  Writing now would lose the hand-written code. Extract them into vba/ with `ras unpack` and rename the modules, or rename the RAS files. To replace them, add --overwrite",
            names.join(", ")
        ),
        PlanError::HandMadeForms(names) => trf!(
            "ブックには forms/ から生成したものではない同名のユーザーフォームがあります: {}\n  このまま書き込むと VBE で作ったフォームとそのコードが失われます。フォーム名を変えるか、`ras form pull` で forms/ に取り出してください。置き換えてよい場合は --overwrite を付けてください",
            "The workbook has user forms of the same name that were not generated from forms/: {}\n  Writing now would lose the forms made in the VBE and their code. Rename the forms, or extract them into forms/ with `ras form pull`. To replace them, add --overwrite",
            names.join(", ")
        ),
        e => format!("{}: {e}", book.display()),
    }
}

fn cmd_pack(root: &Path, args: &BuildArgs, p: &PackArgs) -> Result<ExitCode, String> {
    let cfg = ras_compiler::load_config(root)?;
    let Some(book) = workbook_path(root, &cfg, p.book) else {
        return Err(tr!("対象ブックが指定されていません。`ras pack <book>` か ras.toml の project.workbook で指定してください", "No workbook specified. Specify it with `ras pack <book>` or project.workbook in ras.toml").into());
    };
    if !book.is_file() {
        return Err(trf!(
            "{} が見つかりません（`ras init --workbook` で空のブックを作成できます）",
            "{} not found (`ras init --workbook` creates an empty workbook)",
            book.display()
        ));
    }
    // The hand-written VBA of the workbook is taken over into the project first (spec §14.7.1).
    // The sheets without a file get one (spec §14.7.2).
    let prepared = if (cfg.sync.pull_unmanaged || cfg.sync.sheet_files)
        && p.output.is_none()
        && !is_open_in_excel(&book)
    {
        take_over_offline(root, &book, cfg.target.codepage, &cfg.sync)?
    } else {
        ras_sync::Prepared::default()
    };
    report_take_over(&prepared);
    let Some((prog, mut out)) = compile_with(root, args, Some(&book), false, p.test_bridge)? else {
        return Ok(ExitCode::from(1));
    };
    // The bridge goes into the copy of `ras test --excel` only, not into `build/`.
    let bridge = out
        .files
        .iter()
        .position(|f| f.name == ras_compiler::testbridge::MODULE_NAME)
        .map(|i| out.files.remove(i));
    if p.test_bridge {
        // The copy of the tests has the test files too: `build/` stays what `ras pack` writes.
        write_test_bridge(&prog, &out.files, p.output)?;
    } else {
        write_build(root, &prog, &out)?;
    }
    out.files.extend(bridge);
    let Some(user_forms) = load_forms(root, prog.config.target.codepage, &out)? else {
        return Ok(ExitCode::from(1));
    };
    let opts = ras_sync::options(root, &prepared, p.overwrite);
    let pending = |name: &str| {
        opts.pending
            .iter()
            .any(|(c, g)| ras_sync::plan::same_name(c, name) || ras_sync::plan::same_name(g, name))
    };
    let adopted = |name: &str| {
        opts.adopt
            .iter()
            .any(|n| ras_sync::plan::same_name(n, name))
    };
    let existing = ras_ovba::unpack(&book).map_err(|e| format!("{}: {e}", book.display()))?;
    // A workbook open in Excel is not written to, whatever else is wrong (spec §14.9.3).
    let locked = || {
        trf!(
            "{} は Excel で開かれているため、オフライン書き込みはできません。開いたまま反映するには `ras sync` を使ってください（Windows のみ）。または、ブックを閉じてから再実行してください{}",
            "{} is open in Excel, so it cannot be written offline. Use `ras sync` to update it while it is open (Windows only), or close the workbook and run again{}",
            book.display(),
            stale_owner_hint(&book)
        )
    };
    if is_open_in_excel(&book) {
        return Err(locked());
    }
    // What changes, as the live sync decides it (spec §14.6, §14.7); generated modules edited
    // in the VBE stop the write.
    let plan = ras_sync::plan::plan(
        &ras_sync::plan::Book::of_file(&existing),
        &out.files,
        &user_forms,
        &opts,
    )
    .map_err(|e| pack_plan_error(&book, e))?;
    for foreign in &plan.report.foreign {
        eprintln!("warning: {}", foreign.warning("ras pack"));
    }
    if !plan.report.drifted.is_empty() && !p.overwrite {
        return Err(trf!(
            "次の RAS 管理モジュールが VBE 上で編集されています（ドリフト）: {}\n  RAS の出力で上書きするには --overwrite を付けてください。VBE 側の内容は `ras unpack` で build/drift/ に保存できます",
            "These RAS-managed modules were edited in the VBE (drift): {}\n  To overwrite them with the RAS output, add --overwrite. `ras unpack` saves the VBE version into build/drift/",
            plan.report.drifted.join(", ")
        ));
    }
    let parts = plan.pack_parts();
    // The code the workbook holds after the write, for the sources for RAS on web.
    let generated: Vec<(String, String)> = parts
        .generated_code()
        .map(|(n, c)| (n.to_string(), c.to_string()))
        .collect();
    let ras_sync::plan::PackParts {
        mut modules,
        document_code,
        remove_modules,
        forms,
        ..
    } = parts;
    // With `pull-unmanaged = false`, the hand-written modules of `vba/` are written back
    // (spec §14.7, §14.9.2).
    let write_back = if cfg.sync.pull_unmanaged {
        unmanaged::WriteBack::default()
    } else {
        let written = ras_sync::written_modules(root);
        let is_ras = |name: &str| {
            out.files.iter().any(|f| f.name.eq_ignore_ascii_case(name))
                || adopted(name)
                || written.iter().any(|w| w.eq_ignore_ascii_case(name))
        };
        unmanaged::write_back(root, existing.project.as_ref(), &is_ras, p.overwrite)?
    };
    modules.extend(write_back.modules.iter().cloned());
    let custom_ui = ribbon::load(root, &prog)?;
    // The sources for RAS on web, with the hashes of the modules written now (spec §14.9.7).
    let web = if p.keep_web {
        ras_ovba::WebChange::Keep
    } else if web::wanted(p.web, &cfg) {
        // (With the hand-written modules of `vba/` written back: they have no hash.)
        let written = generated
            .iter()
            .map(|(n, c)| (n.as_str(), c.as_str()))
            .chain(
                write_back
                    .modules
                    .iter()
                    .map(|m| (m.name.as_str(), m.source.as_str())),
            );
        web::embedding(root, &book, &prog, written)?
    } else {
        ras_ovba::WebChange::Remove
    };
    let req = ras_ovba::PackRequest {
        book: book.clone(),
        output: p.output.map(Path::to_path_buf),
        convert: p.convert,
        codepage: prog.config.target.codepage,
        project_name: None,
        modules,
        document_code,
        remove_modules,
        rename_modules: Vec::new(),
        prune_documents: false,
        forms,
        custom_ui,
        web,
        backup_dir: Some(root.join("build").join("backup")),
        backup_generations: prog.config.pack.backup_generations,
    };
    match ras_ovba::pack(&req) {
        Ok(rep) => {
            ras_form::import::finish(&prepared)?;
            // What was written, to tell later what was added in the VBE (spec §14.7.3).
            if p.output.is_none() {
                let not_written: Vec<String> = out.files.iter().filter(|f| pending(&f.name)).map(|f| f.name.clone()).collect();
                ras_sync::save_written(root, &out.files, &not_written)?;
                write_back.finish(root)?;
            }
            for w in write_back.warnings() {
                eprintln!("warning: {w}");
            }
            for w in &rep.warnings {
                eprintln!("warning: {w}");
            }
            if !p.quiet { println!(
                "{}",
                trf!(
                "{} に書き込みました（作成 {} / 更新 {} / 削除 {} / 変更なし {}）",
                "Wrote {} (created {} / updated {} / removed {} / unchanged {})",
                rep.output.display(),
                rep.created.len(),
                rep.updated.len(),
                rep.removed.len(),
                rep.unchanged.len()
                )
            ); }
            if rep.custom_ui_written && !p.quiet {
                println!("{}", trf!("{} をブックのリボンに書き込みました", "Wrote {} into the ribbon of the workbook", ribbon::FILE));
            }
            web::tell(rep.web, p.quiet);
            Ok(ExitCode::SUCCESS)
        }
        Err(ras_ovba::OvbaError::Locked) => Err(locked()),
        Err(ras_ovba::OvbaError::DuplicateProcedure { module, procedure }) => Err(trf!(
            "{}: ドキュメントモジュール `{module}` には手書きの `{procedure}` があり、RAS が生成するプロシージャと名前が重なります（このまま書き込むと、ブックを開いたときに VBE が「名前が適切ではありません」のコンパイル エラーを出します）\n  手書き側の処理を RAS の `@on` ハンドラへ移すか、手書きのプロシージャを削除してください",
            "{}: the document module `{module}` has a hand-written `{procedure}` whose name clashes with a procedure RAS generates (written as it is, the VBE would report an \"Ambiguous name detected\" compile error when the workbook is opened)\n  Move the hand-written code into a RAS `@on` handler, or delete the hand-written procedure",
            book.display()
        )),
        Err(e) => Err(format!("{}: {e}", book.display())),
    }
}

/// `ras sync`: writes the generated VBA into the workbook that is open in Excel (spec §14.1–14.8).
///
/// `Ok(None)` when no Excel has the workbook open, or on a platform without Excel: the caller decides what to do then.
fn live_sync(root: &Path, args: &BuildArgs, overwrite: bool) -> Result<Option<ExitCode>, String> {
    let cfg = ras_compiler::load_config(root)?;
    let Some(book) = workbook_path(root, &cfg, None) else {
        return Err(tr!(
            "同期先のブックが指定されていません。ras.toml の project.workbook で指定してください",
            "No workbook to sync with. Specify it with project.workbook in ras.toml"
        )
        .into());
    };
    let mut session = ras_sync::Session::new(&book);
    match session.connect() {
        Ok(()) => {}
        Err(ras_sync::SyncError::NotOpen(_) | ras_sync::SyncError::Unsupported) => return Ok(None),
        Err(e) => return Err(e.to_string()),
    }
    let synced = sync_session(
        root,
        args,
        overwrite,
        &cfg,
        &book,
        &mut session,
        &SyncHow::Live,
    )?;
    Ok(Some(synced.code))
}

/// Who drives [`sync_session`].
enum SyncHow {
    /// `ras sync` (and `ras watch`): the workbook open in Excel.
    Live,
    /// `ras pack --via-excel`: a hidden Excel; `record` = the workbook itself is saved (no `--output`).
    ViaExcel { record: bool },
}

/// What [`sync_session`] did.
struct Synced {
    code: ExitCode,
    /// The program, when it compiled.
    prog: Option<Program>,
}

/// Takes over the workbook's hand-written VBA, compiles the project and writes it into the
/// workbook of `session` (spec §14.6, §14.7).
fn sync_session(
    root: &Path,
    args: &BuildArgs,
    overwrite: bool,
    cfg: &Config,
    book: &Path,
    session: &mut ras_sync::Session,
    how: &SyncHow,
) -> Result<Synced, String> {
    let command = match how {
        SyncHow::Live => "ras sync",
        SyncHow::ViaExcel { .. } => "ras pack --via-excel",
    };
    let failed = Synced {
        code: ExitCode::from(1),
        prog: None,
    };
    // The hand-written VBA of the workbook is taken over into the project first (spec §14.7.1),
    // and the sheets without a file get one (spec §14.7.2).
    let prepared = if cfg.sync.pull_unmanaged || cfg.sync.sheet_files {
        session
            .take_over(root, cfg.target.codepage, &cfg.sync)
            .map_err(|e| e.to_string())?
    } else {
        ras_sync::Prepared::default()
    };
    report_take_over(&prepared);
    let Some((prog, out)) = compile_with(root, args, Some(book), true, false)? else {
        return Ok(failed);
    };
    write_build(root, &prog, &out)?;
    let codepage = prog.config.target.codepage;
    let Some(user_forms) = load_forms(root, codepage, &out)? else {
        return Ok(failed);
    };
    let rep = session
        .apply(
            &out.files,
            ras_sync::Forms {
                forms: &user_forms,
                codepage,
            },
            &ras_sync::options(root, &prepared, overwrite),
        )
        .map_err(|e| e.to_string())?;
    ras_form::import::finish(&prepared)?;
    // What was written, to tell later what was added in the VBE (spec §14.7.3).
    let mut not_written = rep.drifted.clone();
    not_written.extend(rep.pending.iter().cloned());
    not_written.extend(prepared.pending.iter().map(|p| p.generated.clone()));
    if !matches!(how, SyncHow::ViaExcel { record: false }) {
        ras_sync::save_written(root, &out.files, &not_written)?;
    }
    // The sources for RAS on web (spec §14.9.7). `ras pack --via-excel` writes them into the
    // saved file afterwards, with the ribbon.
    if matches!(how, SyncHow::Live) {
        let change = if cfg.pack.web {
            let written = out.files.iter().map(|f| (f.name.as_str(), f.code.as_str()));
            web::embedding(root, book, &prog, written)?
        } else {
            ras_ovba::WebChange::Remove
        };
        match session.set_web(&change) {
            Ok(outcome) => web::tell(outcome, false),
            Err(e) => eprintln!(
                "warning: {}",
                trf!(
                    "RAS on web 用のソースをブックに書き込めませんでした: {e}",
                    "Could not write the sources for RAS on web into the workbook: {e}"
                )
            ),
        }
    }
    for foreign in &rep.foreign {
        eprintln!("warning: {}", foreign.warning(command));
    }
    println!(
        "{}",
        trf!(
            "{} に同期しました（{}）",
            "Synced {} ({})",
            book.display(),
            rep.summary()
        )
    );
    if rep.drifted.is_empty() {
        return Ok(Synced {
            code: ExitCode::SUCCESS,
            prog: Some(prog),
        });
    }
    eprintln!(
        "warning: {}",
        trf!(
            "次の RAS 管理モジュールは VBE 上で編集されているため、上書きしていません（ドリフト）: {}\n  RAS の出力で上書きするには `{command} --overwrite` を実行してください",
            "these RAS-managed modules were edited in the VBE and were not overwritten (drift): {}\n  To overwrite them with the RAS output, run `{command} --overwrite`",
            rep.drifted.join(", ")
        )
    );
    Ok(Synced {
        code: ExitCode::from(1),
        prog: Some(prog),
    })
}

/// `ras pack --via-excel`: writes the project into the workbook through a new Excel that is not
/// shown, as the live sync writes into an open workbook (spec §14.9). The ribbon is written into
/// the saved file afterwards, offline.
fn pack_via_excel(root: &Path, args: &BuildArgs, p: &PackArgs) -> Result<ExitCode, String> {
    let cfg = ras_compiler::load_config(root)?;
    let Some(book) = workbook_path(root, &cfg, p.book) else {
        return Err(tr!("対象ブックが指定されていません。`ras pack <book>` か ras.toml の project.workbook で指定してください", "No workbook specified. Specify it with `ras pack <book>` or project.workbook in ras.toml").into());
    };
    if !book.is_file() {
        return Err(trf!("{} が見つかりません", "{} not found", book.display()));
    }
    if p.convert {
        return Err(tr!("--via-excel と --convert は一緒に使えません。.xlsx を変換するときは --via-excel を付けずに実行してください", "--via-excel cannot be used with --convert. To convert a .xlsx, run without --via-excel").into());
    }
    if is_open_in_excel(&book) {
        return Err(trf!(
            "{} は Excel で開かれています。開いているブックへは `ras sync` で反映してください",
            "{} is open in Excel. Use `ras sync` to update an open workbook",
            book.display()
        ));
    }
    let mut session = ras_sync::Session::new(&book);
    match session.open_hidden() {
        Ok(()) => {}
        Err(ras_sync::SyncError::Unsupported) => {
            return Err(tr!("--via-excel は Windows（Excel のインストールされた環境）でだけ使えます。--via-excel を付けなければ、Excel を使わずに書き込めます", "--via-excel works only on Windows with Excel installed. Without --via-excel, ras pack writes without Excel").into());
        }
        Err(e) => return Err(e.to_string()),
    }
    let how = SyncHow::ViaExcel {
        record: p.output.is_none(),
    };
    let synced = sync_session(root, args, p.overwrite, &cfg, &book, &mut session, &how);
    // The workbook is saved only when something was written; Excel quits in any case.
    let save = matches!(&synced, Ok(s) if s.prog.is_some());
    let closed = session.close_hidden(save, p.output);
    let synced = synced?;
    closed.map_err(|e| e.to_string())?;
    let target = p.output.map(Path::to_path_buf).unwrap_or(book);
    if let Some(prog) = &synced.prog {
        let custom_ui = ribbon::load(root, prog)?;
        // The sources for RAS on web, with the hashes of the modules Excel saved (spec §14.9.7).
        let web = if web::wanted(p.web, &cfg) {
            let saved =
                ras_ovba::unpack(&target).map_err(|e| format!("{}: {e}", target.display()))?;
            let modules: Vec<(&str, &str)> = saved
                .project
                .iter()
                .flat_map(|p| &p.modules)
                .map(|m| (m.name.as_str(), m.source.as_str()))
                .collect();
            web::embedding(root, &target, prog, modules)?
        } else {
            ras_ovba::WebChange::Remove
        };
        if custom_ui.is_some() || web != ras_ovba::WebChange::Keep {
            let req = ras_ovba::PackRequest {
                book: target.clone(),
                codepage: prog.config.target.codepage,
                custom_ui,
                web,
                ..Default::default()
            };
            let rep = ras_ovba::pack(&req).map_err(|e| format!("{}: {e}", target.display()))?;
            web::tell(rep.web, p.quiet);
            if rep.custom_ui_written && !p.quiet {
                println!(
                    "{}",
                    trf!(
                        "{} をブックのリボンに書き込みました",
                        "Wrote {} into the ribbon of the workbook",
                        ribbon::FILE
                    )
                );
            }
        }
    }
    if save && !p.quiet {
        println!(
            "{}",
            trf!(
                "{} を保存しました（Excel 経由）",
                "Saved {} (through Excel)",
                target.display()
            )
        );
    }
    Ok(synced.code)
}

fn cmd_sync(root: &Path, args: &BuildArgs, overwrite: bool) -> Result<ExitCode, String> {
    match live_sync(root, args, overwrite)? {
        Some(code) => Ok(code),
        None if cfg!(windows) => Err(tr!("ブックが Excel で開かれていません。Excel で開いてから再実行するか、`ras pack` でファイルへ直接書き込んでください", "The workbook is not open in Excel. Open it in Excel and run again, or write to the file directly with `ras pack`").into()),
        None => Err(trf!("{}。`ras pack` でファイルへ直接書き込めます", "{}. `ras pack` writes to the file directly", ras_sync::SyncError::Unsupported)),
    }
}

/// Takes over the hand-written VBA of the workbook file `book` into the project (spec §14.7.1)
/// and creates the files of the sheets that have none (spec §14.7.2), as the live sync does
/// with the open workbook.
fn take_over_offline(
    root: &Path,
    book: &Path,
    codepage: u16,
    sync: &ras_compiler::SyncCfg,
) -> Result<ras_sync::Prepared, String> {
    let at = |e: ras_ovba::OvbaError| format!("{}: {e}", book.display());
    let unpacked = ras_ovba::unpack(book).map_err(at)?;
    let modules: Vec<ras_form::import::BookModule> = unpacked
        .project
        .iter()
        .flat_map(|project| &project.modules)
        .map(|m| ras_form::import::BookModule {
            name: m.name.clone(),
            kind: m.kind,
            code: m.source.clone(),
        })
        .collect();
    let mut forms: Option<Vec<ras_ovba::UserForm>> = None;
    let mut form = |name: &str| -> Result<ras_ovba::UserForm, String> {
        if forms.is_none() {
            forms = Some(ras_ovba::unpack_user_forms(book).map_err(at)?);
        }
        forms
            .iter()
            .flatten()
            .find(|f| f.name.eq_ignore_ascii_case(name))
            .cloned()
            .ok_or_else(|| {
                trf!(
                    "{} にフォーム `{name}` のデザイナがありません",
                    "{} has no designer for the form `{name}`",
                    book.display()
                )
            })
    };
    let sheet_controls = ras_sync::sheet_controls(book).unwrap_or_default();
    let mut written = ras_sync::Written::new(root);
    let mut written = |name: &str| written.code(name);
    let mut prepared = ras_sync::Prepared::default();
    if sync.pull_unmanaged && unpacked.project.is_some() {
        let mut taken = ras_form::import::Book {
            modules: &modules,
            workbook_code_name: &unpacked.code_names.workbook,
            sheet_controls: &sheet_controls,
            form: &mut form,
            written: &mut written,
        };
        prepared = ras_form::import::prepare(root, &mut taken, codepage)?;
        ras_sync::repair_imported(root, &mut prepared, Some(book))?;
    }
    if sync.sheet_files {
        let sheets: Vec<ras_form::import::Sheet> = ras_ovba::workbook_sheets(book)
            .map_err(at)?
            .into_iter()
            .filter(|s| s.worksheet)
            .map(|s| ras_form::import::Sheet {
                code_name: s.code_name,
                name: s.name,
            })
            .collect();
        // A copied sheet gets a copy of its source's file: the modules tell which it is.
        let none = Vec::new();
        let mut taken = ras_form::import::Book {
            modules: if sync.pull_unmanaged { &modules } else { &none },
            workbook_code_name: &unpacked.code_names.workbook,
            sheet_controls: &sheet_controls,
            form: &mut form,
            written: &mut written,
        };
        ras_form::import::sheet_files(root, &sheets, &mut taken, &mut prepared)?;
    }
    // Code added in the VBE that does not compile as RAS goes back out of the file (spec §14.7.3).
    ras_sync::settle_appended(root, &mut prepared)?;
    Ok(prepared)
}

/// Prints what was taken over from the workbook and what waits for the user.
fn report_take_over(prepared: &ras_sync::Prepared) {
    for line in prepared.messages() {
        eprintln!("{line}");
    }
}

/// Whether Excel has the workbook open (its owner file `~$Book.xlsm` exists).
fn is_open_in_excel(book: &Path) -> bool {
    book.file_name()
        .and_then(|n| n.to_str())
        .is_some_and(|n| book.with_file_name(format!("~${n}")).exists())
}

/// Excel leaves its owner file (`~$Book.xlsm`) behind when it crashes; the workbook then looks open for ever.
fn stale_owner_hint(book: &Path) -> String {
    let owner = book
        .file_name()
        .and_then(|n| n.to_str())
        .map(|n| book.with_file_name(format!("~${n}")));
    match owner {
        Some(owner) if owner.exists() => trf!("\n  Excel で開いていないのにこのエラーになる場合は、Excel の異常終了で残った {} を削除してください", "\n  If you get this error although the workbook is not open in Excel, delete {}, left behind when Excel crashed", owner.display()),
        _ => String::new(),
    }
}

/// `ras sync --pull`: takes the hand-written modules of the workbook file into `vba/`, keeping
/// what changed only there (spec §14.7).
fn cmd_pull(root: &Path, overwrite: bool) -> Result<ExitCode, String> {
    let cfg = ras_compiler::load_config(root)?;
    let Some(book) = workbook_path(root, &cfg, None) else {
        return Err(tr!(
            "対象ブックが指定されていません。ras.toml の project.workbook で指定してください",
            "No workbook specified. Specify it with project.workbook in ras.toml"
        )
        .into());
    };
    if is_open_in_excel(&book) {
        eprintln!("warning: {}", trf!("{} は Excel で開かれています。保存されている内容を読みます（保存していない変更は入りません）", "{} is open in Excel; its saved contents are read (changes not saved are not included)", book.display()));
    }
    let unpacked = ras_ovba::unpack(&book).map_err(|e| format!("{}: {e}", book.display()))?;
    let Some(project) = unpacked.project else {
        println!(
            "{}",
            trf!(
                "{} に VBA プロジェクトはありません",
                "{} has no VBA project",
                book.display()
            )
        );
        return Ok(ExitCode::SUCCESS);
    };
    let rep = unmanaged::extract(root, &project, unmanaged::Extract::Pull { overwrite })?;
    println!("{}", trf!("非管理モジュール {} 個を {} に取り込みました（vba/ 側だけの変更を残したもの {} 個、RAS 管理 {} 個、ドリフト {} 個）", "Took {} unmanaged modules into {} ({} kept with changes only in vba/, {} managed by RAS, {} drifted)", rep.written, unmanaged::dir(root).display(), rep.kept.len(), rep.managed, rep.drifted));
    Ok(ExitCode::SUCCESS)
}

fn cmd_unpack(root: &Path, book: Option<&Path>) -> Result<ExitCode, String> {
    let cfg = ras_compiler::load_config(root)?;
    let Some(book) = workbook_path(root, &cfg, book) else {
        return Err(tr!("対象ブックが指定されていません", "No workbook specified").into());
    };
    let unpacked = ras_ovba::unpack(&book).map_err(|e| format!("{}: {e}", book.display()))?;
    ribbon::unpack(root, &book)?;
    let Some(project) = unpacked.project else {
        println!(
            "{}",
            trf!(
                "{} に VBA プロジェクトはありません",
                "{} has no VBA project",
                book.display()
            )
        );
        return Ok(ExitCode::SUCCESS);
    };
    for name in &project.stomped_modules {
        eprintln!("warning: {}", trf!("モジュール `{name}` はソースと P-code が一致しません（VBA stomping の疑い）。ソース側を正として取り出します", "the source and the P-code of module `{name}` do not match (possible VBA stomping); the source is extracted"));
    }
    let vba_dir = unmanaged::dir(root);
    let unmanaged::Extracted {
        written,
        managed,
        drifted,
        ..
    } = unmanaged::extract(root, &project, unmanaged::Extract::Replace)?;
    println!("{}", trf!("非管理モジュール {written} 個を {} に取り出しました（RAS 管理 {managed} 個、ドリフト {drifted} 個）", "Extracted {written} unmanaged modules to {} ({managed} managed by RAS, {drifted} drifted)", vba_dir.display()));
    Ok(ExitCode::SUCCESS)
}

const AGENTS_TEMPLATE: &str = include_str!("../templates/AGENTS.md");
const AGENTS_TEMPLATE_EN: &str = include_str!("../templates/AGENTS.en.md");
const CHEATSHEET: &str = include_str!("../../../docs/cheatsheet.md");
const CHEATSHEET_EN: &str = include_str!("../../../docs/en/cheatsheet.md");

/// The language of this PC's user interface (`ja-JP`, `en-US`, ...; empty when unknown): on
/// Windows its display language, elsewhere `LC_ALL` / `LC_MESSAGES` / `LANG`.
fn system_language() -> String {
    #[cfg(windows)]
    {
        #[link(name = "kernel32")]
        extern "system" {
            fn GetUserDefaultUILanguage() -> u16;
        }
        // SAFETY: no arguments; returns the language identifier of the user's UI language.
        let id = unsafe { GetUserDefaultUILanguage() };
        let (primary, sub) = (id & 0x3FF, id >> 10);
        match primary {
            0x11 => "ja-JP",
            0x12 => "ko-KR",
            0x04 if sub == 0x01 || sub == 0x03 || sub == 0x05 => "zh-TW",
            0x04 => "zh-CN",
            0x09 => "en-US",
            _ => "",
        }
        .to_string()
    }
    #[cfg(not(windows))]
    {
        ["LC_ALL", "LC_MESSAGES", "LANG"]
            .iter()
            .filter_map(|k| std::env::var(k).ok())
            .find(|v| !v.is_empty() && v != "C" && v != "POSIX")
            .map(|v| v.split('.').next().unwrap_or("").replace('_', "-"))
            .unwrap_or_default()
    }
}

fn cmd_init(dir: &Path, workbook: Option<&str>) -> Result<ExitCode, String> {
    let toml_path = dir.join("ras.toml");
    if toml_path.exists() {
        return Err(trf!(
            "{} は既に存在します",
            "{} already exists",
            toml_path.display()
        ));
    }
    std::fs::create_dir_all(dir.join("src")).map_err(|e| e.to_string())?;
    let name: String = dir
        .canonicalize()
        .ok()
        .and_then(|p| p.file_name().map(|n| n.to_string_lossy().to_string()))
        .unwrap_or_else(|| "RASProject".into())
        .chars()
        .filter(|c| c.is_alphanumeric() || *c == '_')
        .collect();
    let name = if name.is_empty() {
        "RASProject".to_string()
    } else {
        name
    };
    // A project made in English targets the Western code page (its strings and the text of
    // the bundled libraries are then English too); in Japanese, the Japanese one.
    let wb_line = match workbook {
        Some(w) => format!("workbook = \"{w}\""),
        None => tr!(
            "# workbook = \"Book.xlsm\"    # `ras pack` / 同期の対象ブック",
            "# workbook = \"Book.xlsm\"    # the workbook of `ras pack` / the sync"
        )
        .to_string(),
    };
    let toml = if ras_i18n::is_ja() {
        format!(
            "[project]\nname = \"{name}\"\n{wb_line}\n\n[target]\nhost = \"excel\"\nvba6 = true             # VBA6（32bit Office 2007 以前）用の Declare も出力\ncodepage = 932\n\n[build]\nopt-level = 1           # 0: 展開なし / 1: ループ内自動展開 / 2: 積極的\nerl = true              # 行番号付与（エラー位置を RAS のソース行で表示）\n\n[pack]\nbackup-generations = 5\n\n[doEvents]\nenabled = true\ninterval-ms = 100\nloop-threshold = 10000\n"
        )
    } else {
        format!(
            "[project]\nname = \"{name}\"\n{wb_line}\n\n[target]\nhost = \"excel\"\nvba6 = true             # also emit the Declare statements for VBA6 (32-bit Office 2007 and earlier)\ncodepage = 1252\n\n[build]\nopt-level = 1           # 0: no inlining / 1: automatic inlining in loops / 2: aggressive\nerl = true              # line numbers (run-time errors show the line of the RAS source)\n\n[pack]\nbackup-generations = 5\n\n[doEvents]\nenabled = true\ninterval-ms = 100\nloop-threshold = 10000\n"
        )
    };
    std::fs::write(&toml_path, toml).map_err(|e| e.to_string())?;
    let main = tr!(
        "/**\n * サンプルのマクロ。Excel の「マクロ」ダイアログから `hello` を実行できる。\n */\nexport function hello() {\n    const names = [\"RAS\", \"VBA\"];\n    const greeting = names.map(n => `Hello, ${n}!`).join(\"\\n\");\n    msgBox(greeting);\n}\n",
        "/**\n * A sample macro. Run `hello` from the Macros dialog of Excel.\n */\nexport function hello() {\n    const names = [\"RAS\", \"VBA\"];\n    const greeting = names.map(n => `Hello, ${n}!`).join(\"\\n\");\n    msgBox(greeting);\n}\n"
    );
    let main_path = dir.join("src").join("main.ras");
    if !main_path.exists() {
        std::fs::write(&main_path, main).map_err(|e| e.to_string())?;
    }
    // What an AI agent working in the project reads first (the work flow, the rules, what cannot be used).
    let agents = dir.join("AGENTS.md");
    if !agents.exists() {
        std::fs::write(
            &agents,
            if ras_i18n::is_ja() {
                AGENTS_TEMPLATE
            } else {
                AGENTS_TEMPLATE_EN
            },
        )
        .map_err(|e| e.to_string())?;
    }
    let gitignore = dir.join(".gitignore");
    if !gitignore.exists() {
        std::fs::write(&gitignore, "/build/\n~$*\n").map_err(|e| e.to_string())?;
    }
    if let Some(w) = workbook {
        let path = dir.join(w);
        if path.exists() {
            eprintln!(
                "warning: {}",
                trf!(
                    "{} は既に存在するため作成しません",
                    "{} already exists; not created",
                    path.display()
                )
            );
        } else {
            let kind = if w.to_lowercase().ends_with(".xlam") {
                ras_ovba::BookKind::Xlam
            } else {
                ras_ovba::BookKind::Xlsm
            };
            // In the font Excel gives a new workbook in the language of this PC (游ゴシック in
            // Japanese): the column widths are measured with it. A project made in English
            // targets the Western code page: its workbook gets the English default even on a
            // Japanese PC.
            let system = system_language();
            let language = if ras_i18n::is_ja() {
                "ja-JP"
            } else if system.to_ascii_lowercase().starts_with("ja") {
                "en-US"
            } else {
                system.as_str()
            };
            let font = ras_ovba::DefaultFont::for_language(language);
            std::fs::write(
                &path,
                ras_ovba::create_workbook_with_font(kind, &["Sheet1"], &font),
            )
            .map_err(|e| e.to_string())?;
        }
    }
    println!(
        "{}",
        trf!(
            "{} を作成しました。`ras build` で VBA を生成できます",
            "Created {}. `ras build` generates the VBA",
            toml_path.display()
        )
    );
    Ok(ExitCode::SUCCESS)
}

fn cmd_fmt(root: Option<&Path>, files: &[PathBuf], check: bool) -> Result<ExitCode, String> {
    let mut targets: Vec<PathBuf> = files.to_vec();
    if targets.is_empty() {
        let root = find_root(root)?;
        let sources = ras_compiler::load_project(&root)?.sources;
        targets = sources
            .into_iter()
            .filter(|s| s.kind == ModuleKind::User)
            .map(|s| s.path)
            .collect();
    }
    let (mut changed, mut failed) = (0, 0);
    for path in &targets {
        let text = std::fs::read_to_string(path).map_err(|e| format!("{}: {e}", path.display()))?;
        match ras_syntax::format(&text) {
            None => {
                eprintln!(
                    "{}: {}",
                    path.display(),
                    tr!(
                        "構文エラーがあるため整形しません",
                        "not formatted: it has syntax errors"
                    )
                );
                failed += 1;
            }
            Some(f) if f != text => {
                changed += 1;
                if check {
                    println!(
                        "{}: {}",
                        path.display(),
                        tr!("整形が必要です", "needs formatting")
                    );
                } else {
                    std::fs::write(path, f).map_err(|e| format!("{}: {e}", path.display()))?;
                    println!("{}: {}", path.display(), tr!("整形しました", "formatted"));
                }
            }
            Some(_) => {}
        }
    }
    Ok(if failed > 0 || (check && changed > 0) {
        ExitCode::from(1)
    } else {
        ExitCode::SUCCESS
    })
}

/// The folders of `[[shared]]` in `ras.toml` (spec §15.2.1), which `--watch` watches too.
fn shared_dirs(root: &Path) -> Vec<PathBuf> {
    ras_compiler::load_config(root)
        .ok()
        .map(|config| {
            ras_compiler::shared_dirs(root, &config)
                .into_iter()
                .map(|(dir, _)| dir)
                .collect()
        })
        .unwrap_or_default()
}

/// What `--watch` watches: the folders `ras_compiler::load_project` reads (`objects/` and the
/// modules of `vba/` a source imports among them), `ras.toml`, the folders of `[[shared]]`,
/// and for `ras test --watch` the tests.
pub(crate) fn watched_paths(root: &Path, tests: bool) -> Vec<PathBuf> {
    ["src", "types", "forms", "objects", "vba", "ras.toml"]
        .into_iter()
        .chain(tests.then_some("test"))
        .map(|sub| root.join(sub))
        .chain(shared_dirs(root))
        .collect()
}

fn cmd_watch(root: &Path, args: &BuildArgs) -> Result<ExitCode, String> {
    use notify::{RecursiveMode, Watcher};
    let (tx, rx) = std::sync::mpsc::channel();
    let mut watcher = notify::recommended_watcher(move |res: notify::Result<notify::Event>| {
        if let Ok(ev) = res {
            let _ = tx.send(ev);
        }
    })
    .map_err(|e| e.to_string())?;
    for p in watched_paths(root, false) {
        if p.exists() {
            watcher
                .watch(&p, RecursiveMode::Recursive)
                .map_err(|e| e.to_string())?;
        }
    }
    let rebuild = || {
        let cfg = match ras_compiler::load_config(root) {
            Ok(x) => x,
            Err(e) => return eprintln!("error: {e}"),
        };
        let has_book = workbook_path(root, &cfg, None).is_some_and(|b| b.is_file());
        let result = if has_book && cfg.sync.enabled {
            // Open in Excel: live sync. Closed: the file is updated directly (spec §14.9).
            match live_sync(root, args, false) {
                Ok(Some(code)) => Ok(code),
                Ok(None) => cmd_pack(
                    root,
                    args,
                    &PackArgs {
                        book: None,
                        convert: false,
                        output: None,
                        overwrite: false,
                        quiet: false,
                        test_bridge: false,
                        web: None,
                        keep_web: false,
                    },
                ),
                Err(e) => Err(e),
            }
        } else {
            cmd_build(root, args)
        };
        if let Err(e) = result {
            eprintln!("error: {e}");
        }
    };
    rebuild();
    println!(
        "{}",
        tr!(
            "変更を監視しています（Ctrl+C で終了）",
            "Watching for changes (Ctrl+C to stop)"
        )
    );
    while let Ok(first) = rx.recv() {
        // Debounce: editors write files in several steps.
        let mut relevant = is_source_event(&first);
        let deadline = std::time::Instant::now() + std::time::Duration::from_millis(150);
        while let Ok(ev) =
            rx.recv_timeout(deadline.saturating_duration_since(std::time::Instant::now()))
        {
            relevant |= is_source_event(&ev);
        }
        if relevant {
            rebuild();
        }
    }
    Ok(ExitCode::SUCCESS)
}

fn is_source_event(ev: &notify::Event) -> bool {
    !matches!(ev.kind, notify::EventKind::Access(_))
        && ev.paths.iter().any(|p| {
            p.extension().is_some_and(|e| {
                [
                    "ras", "toml", "json", "bas", "cls", "bmp", "jpg", "jpeg", "png", "gif",
                    "webp", "tif", "tiff", "ico",
                ]
                .iter()
                .any(|known| e.eq_ignore_ascii_case(known))
            })
        })
}

/// `ras setup`: turns on "Trust access to the VBA project object model" for each version of
/// Excel of the user (the registry value `AccessVBOM`), after asking (spec §14.2).
fn cmd_setup(yes: bool, check: bool, disable: bool) -> Result<ExitCode, String> {
    use std::io::{BufRead, IsTerminal, Write};
    let settings = match ras_sync::setup::vbom_settings() {
        Ok(s) => s,
        Err(ras_sync::SyncError::Unsupported) => {
            return Err(tr!("ras setup は Windows 用です（Excel の設定を変えます）。この環境では、Excel を使わない `ras pack` でブックに書き込めます", "ras setup is for Windows (it changes a setting of Excel). Here, `ras pack` writes into the workbook without Excel").into());
        }
        Err(e) => return Err(e.to_string()),
    };
    if settings.is_empty() {
        return Err(tr!("この Windows ユーザーの Excel の設定が見つかりません。Excel を一度起動してから、もう一度実行してください", "No Excel settings were found for this Windows user. Start Excel once, then run this again").into());
    }
    let state = |on: bool| {
        if on {
            tr!("有効", "on")
        } else {
            tr!("無効", "off")
        }
    };
    for s in &settings {
        let policy = match s.policy {
            Some(v) => trf!(
                "（ポリシーで{}に固定）",
                " (fixed {} by policy)",
                state(v != 0)
            ),
            None => String::new(),
        };
        println!("Excel {}: {}{policy}", s.version, state(s.trusted()));
    }
    if check {
        return Ok(if settings.iter().any(|s| s.trusted()) {
            ExitCode::SUCCESS
        } else {
            ExitCode::from(1)
        });
    }
    let on = !disable;
    let targets: Vec<&ras_sync::setup::VbomSetting> = settings
        .iter()
        .filter(|s| s.user.is_some_and(|v| v != 0) != on)
        .collect();
    if targets.is_empty() {
        println!(
            "{}",
            trf!(
                "変更はありません（すでに{}です）",
                "Nothing to change (already {})",
                state(on)
            )
        );
    } else {
        println!(
            "{}",
            trf!(
                "「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を{}にします。次のレジストリ値（DWORD）を {} にします:",
                "This turns {} \"Trust access to the VBA project object model\". It sets these registry values (DWORD) to {}:",
                state(on),
                u32::from(on)
            )
        );
        for s in &targets {
            println!(
                "  HKEY_CURRENT_USER\\{}\\AccessVBOM",
                ras_sync::setup::key_path(&s.version)
            );
        }
        if on {
            println!("{}", tr!("  有効にすると、このユーザーが実行するプログラムはブックの VBA を読み書きできます（ras の同期に必要です）。", "  When it is on, programs this user runs can read and write the VBA of workbooks (the sync of ras needs this)."));
        }
        if !yes {
            if !std::io::stdin().is_terminal() {
                return Err(tr!("確認できないため設定しませんでした。設定してよい場合は --yes を付けてください", "Nothing was changed because there is no one to confirm. Add --yes to change it").into());
            }
            print!("{}", tr!("続けますか？ [y/N] ", "Continue? [y/N] "));
            let _ = std::io::stdout().flush();
            let mut answer = String::new();
            let _ = std::io::stdin().lock().read_line(&mut answer);
            if !matches!(answer.trim().to_ascii_lowercase().as_str(), "y" | "yes") {
                println!("{}", tr!("何も変えませんでした", "Nothing was changed"));
                return Ok(ExitCode::from(1));
            }
        }
        for s in &targets {
            ras_sync::setup::set_vbom(&s.version, on).map_err(|e| e.to_string())?;
        }
        println!(
            "{}",
            tr!(
                "設定しました。開いている Excel は、終了して起動し直すと新しい設定になります",
                "Done. An Excel that is running takes the new setting when it is restarted"
            )
        );
    }
    if let Some(s) = settings
        .iter()
        .find(|s| s.policy.is_some_and(|v| (v != 0) != on))
    {
        eprintln!("warning: {}", trf!("Excel {} では、組織のポリシーがこの設定を{}に固定しているので、ここでの設定は効きません。管理者に相談してください", "In Excel {}, a policy of your organization fixes this setting {}, so the setting made here has no effect. Ask your administrator", s.version, state(!on)));
    }
    Ok(ExitCode::SUCCESS)
}

fn run(cli: Cli) -> Result<ExitCode, String> {
    let project = cli.project.as_deref();
    match &cli.command {
        Command::Init { dir, workbook } => cmd_init(dir, workbook.as_deref()),
        Command::Check { fix, target } => {
            let root = find_root(project)?;
            // The tests are checked too (spec §14.12.1); they are no part of what is built.
            let mut prog = analyze_with_tests(&root)?;
            if *fix {
                let fixed = apply_fixes(&prog)?;
                if fixed > 0 {
                    println!("{}", trf!("{fixed} 箇所を修正しました", "Fixed {fixed} place(s)"));
                    prog = analyze_with_tests(&root)?;
                }
            }
            let mut errors = report(&prog, &prog.diagnostics, true);
            if *target == Some(CheckTarget::StandIn) || (target.is_none() && prog.config.lint.stand_in) {
                report(&prog, &ras_compiler::standin::check(&prog), true);
            }
            // Code generation can report further problems (size limits, unsupported constructs).
            let mut compiled = HashMap::new();
            if errors == 0 {
                if prog.modules.iter().any(|m| m.is_test()) {
                    prog = analyze(&root, &BuildArgs::default(), None)?;
                }
                let out = ras_compiler::build(&prog, &BuildOptions::default());
                errors += report(&prog, &out.diagnostics, true);
                compiled = forms::compiled_code(&out.files);
            }
            errors += forms::report(&forms::build(&root, prog.config.target.codepage, &compiled)?.1);
            if errors > 0 {
                eprintln!("{}", errors_found(errors));
                return Ok(ExitCode::from(1));
            }
            println!("{}", tr!("問題は見つかりませんでした", "No problems found"));
            Ok(ExitCode::SUCCESS)
        }
        Command::Build { build, target: Target::Vba } => cmd_build(&find_root(project)?, build),
        Command::Build { build, target: Target::Js } => cmd_build_js(&find_root(project)?, build),
        Command::Watch(args) => cmd_watch(&find_root(project)?, args),
        Command::Pack { book, build, convert, output, overwrite, via_excel, web: with_web, no_web } => {
            let args = PackArgs { book: book.as_deref(), convert: *convert, output: output.as_deref(), overwrite: *overwrite, quiet: false, test_bridge: false, web: web::flag(*with_web, *no_web), keep_web: false };
            if *via_excel {
                return pack_via_excel(&find_root(project)?, build, &args);
            }
            cmd_pack(&find_root(project)?, build, &args)
        }
        Command::Unpack { book, web: true, out } => {
            let book = match book {
                Some(b) => b.clone(),
                None => {
                    let root = find_root(project)?;
                    let cfg = ras_compiler::load_config(&root)?;
                    workbook_path(&root, &cfg, None).ok_or_else(|| tr!("対象ブックが指定されていません", "No workbook specified").to_string())?
                }
            };
            let out = out.clone().unwrap_or_else(|| book.with_extension(""));
            web::unpack(&book, &out)
        }
        Command::Unpack { book, .. } => cmd_unpack(&find_root(project)?, book.as_deref()),
        Command::Fmt { files, check } => cmd_fmt(project, files, *check),
        Command::Form { action: FormCommand::New { name } } => {
            let root = find_root(project)?;
            let (spec, code) = forms::new_form(&root, name)?;
            println!("{}", trf!("{} と {} を作成しました", "Created {} and {}", spec.display(), code.display()));
            Ok(ExitCode::SUCCESS)
        }
        Command::Form { action: FormCommand::Pull { names, book, force } } => {
            let root = find_root(project)?;
            let cfg = ras_compiler::load_config(&root)?;
            let Some(book) = workbook_path(&root, &cfg, book.as_deref()) else {
                return Err(tr!("対象ブックが指定されていません。`ras form pull --book <book>` か ras.toml の project.workbook で指定してください", "No workbook specified. Specify it with `ras form pull --book <book>` or project.workbook in ras.toml").into());
            };
            forms::pull(&root, &book, names, *force)
        }
        Command::Form { action: FormCommand::Check } => {
            let root = find_root(project)?;
            // The code-behinds are RAS: the project is compiled to get the code of the forms.
            let Some((prog, out)) = compile(&root, &BuildArgs::default(), None)? else { return Ok(ExitCode::from(1)) };
            let (count, built) = forms::build(&root, prog.config.target.codepage, &forms::compiled_code(&out.files))?;
            let errors = forms::report(&built);
            if errors > 0 {
                eprintln!("{}", errors_found(errors));
                return Ok(ExitCode::from(1));
            }
            println!("{}", trf!("ユーザーフォーム {count} 個に問題は見つかりませんでした", "No problems found in {count} user form(s)"));
            Ok(ExitCode::SUCCESS)
        }
        Command::Cheatsheet => {
            print!("{}", if ras_i18n::is_ja() { CHEATSHEET } else { CHEATSHEET_EN });
            Ok(ExitCode::SUCCESS)
        }
        Command::Explain { code: None } => {
            print!("{}", ras_explain::list());
            Ok(ExitCode::SUCCESS)
        }
        Command::Explain { code: Some(code) } => match ras_explain::find(code) {
            Some(entry) => {
                print!("{}", ras_explain::text(entry));
                Ok(ExitCode::SUCCESS)
            }
            None => Err(trf!("`{code}` という診断のコードはありません（`ras explain` でコードの一覧を表示します）", "There is no diagnostic code `{code}` (`ras explain` lists the codes)")),
        },
        Command::Doc(args) => doc::cmd(find_root(project).ok().as_deref(), args),
        Command::Run(args) if args.vba.is_some() => cmd_run_vba(args),
        Command::Run(args) => cmd_run(&find_root(project)?, args),
        Command::Excel { action } => excel::cmd(&find_root(project)?, action),
        Command::Test(args) => test::cmd(&find_root(project)?, args),
        Command::Book { action: book::BookCommand::Dump { file, sheet, range, format, formats, styles, max_rows, max_cols, all } } => {
            let file = match file {
                Some(f) => f.clone(),
                None => {
                    let root = find_root(project)?;
                    let cfg = ras_compiler::load_config(&root)?;
                    workbook_path(&root, &cfg, None).ok_or(no_book_in_config())?
                }
            };
            book::dump(&file, sheet, range.as_deref(), *format, *formats, *styles, if *all { None } else { Some((*max_rows, *max_cols)) })
        }
        Command::Book { action: book::BookCommand::Grep { pattern, file, sheet, look_in, match_case, whole, hidden, format } } => {
            let file = match file {
                Some(f) => f.clone(),
                None => {
                    let root = find_root(project)?;
                    let cfg = ras_compiler::load_config(&root)?;
                    workbook_path(&root, &cfg, None).ok_or(no_book_in_config())?
                }
            };
            book::grep(&file, &book::GrepArgs { pattern, sheets: sheet, look_in: *look_in, match_case: *match_case, whole: *whole, hidden: *hidden, format: *format })
        }
        Command::Book { action: book::BookCommand::View { file, diff, output, stdout, open, all, title, drawings, sheet, editable, run, controls, diff_rows } } => {
            // The project, when there is one: its workbook, and build/view/ for the page.
            let root = find_root(project).ok();
            let file = match (file, &root) {
                (Some(f), _) => f.clone(),
                (None, Some(root)) => {
                    let cfg = ras_compiler::load_config(root)?;
                    workbook_path(root, &cfg, None).ok_or(no_book_in_config())?
                }
                (None, None) => return Err(tr!("対象ブックを指定してください", "Specify the workbook").into()),
            };
            if *stdout {
                let page = book::view_page(&file, diff.as_deref(), *all, title.as_deref(), drawings.as_deref(), sheet.as_deref(), *editable, *run, controls.as_deref())?;
                print!("{}", if *diff_rows { book::rows_first(page) } else { page });
                return Ok(ExitCode::SUCCESS);
            }
            let dir = root.unwrap_or_else(|| PathBuf::from(".")).join("build").join("view");
            let page = book::write_view(&file, diff.as_deref(), *all, output.as_deref(), &dir, drawings.as_deref(), sheet.as_deref(), *diff_rows)?;
            println!("{}", trf!("{} を作成しました（ブラウザーで開くと、シートをグリッドで見られます）", "Created {} (open it in a browser to see the sheets as a grid)", page.display()));
            if *open {
                book::open_in_browser(&page)?;
            }
            Ok(ExitCode::SUCCESS)
        }
        Command::Book { action: book::BookCommand::Edit { file, sheet, set, clear, insert, delete, shift, op, ops_file, output, view, editable, all } } => {
            // The project, when there is one: its workbook, and build/backup/ for the copy of the file as it was.
            let root = find_root(project).ok();
            let config = match &root {
                Some(root) => Some(ras_compiler::load_config(root)?),
                None => None,
            };
            let file = match (file, &root, &config) {
                (Some(f), _, _) => f.clone(),
                (None, Some(root), Some(cfg)) => workbook_path(root, cfg, None).ok_or(no_book_in_config())?,
                _ => return Err(tr!("対象ブックを指定してください", "Specify the workbook").into()),
            };
            let backup_dir = root.as_ref().map(|r| r.join("build").join("backup"));
            let backup = match (&backup_dir, &config) {
                (Some(dir), Some(cfg)) => Some((dir.as_path(), cfg.pack.backup_generations)),
                _ => None,
            };
            let same = |a: &std::path::Path, b: &std::path::Path| matches!((a.canonicalize(), b.canonicalize()), (Ok(a), Ok(b)) if a == b);
            let project_book = match (&root, &config) {
                (Some(root), Some(cfg)) => workbook_path(root, cfg, None).is_some_and(|b| same(&b, &file)),
                _ => false,
            };
            let args = book::EditArgs { sheet: sheet.as_deref(), set, clear, insert, delete, shift: shift.as_deref(), op, ops_file: ops_file.as_deref(), project_book };
            let written = match book::edit(&file, &args, output.as_deref(), backup) {
                Ok(path) => path,
                Err(Ok(message)) => {
                    eprintln!("error: {message}");
                    return Ok(ExitCode::from(1));
                }
                Err(Err(message)) => return Err(message),
            };
            if *view {
                print!("{}", book::view_page(&written, None, *all, None, None, sheet.as_deref(), *editable, false, None)?);
            } else {
                println!("{}", trf!("{} を書き換えました", "Updated {}", written.display()));
            }
            Ok(ExitCode::SUCCESS)
        }
        Command::Book { action: book::BookCommand::New { output, sheet, template, no_template, force } } => {
            if output.exists() && !*force {
                return Err(trf!("{} は既にあります（--force で置き換えます）", "{} already exists (--force replaces it)", output.display()));
            }
            let sheets = sheet.iter().map(|s| book_new::parse_sheet(s)).collect::<Result<Vec<_>, _>>()?;
            let template = if *no_template {
                None
            } else {
                match template {
                    Some(t) => Some(t.clone()),
                    None => find_root(project).ok().and_then(|root| {
                        let cfg = ras_compiler::load_config(&root).ok()?;
                        workbook_path(&root, &cfg, None).filter(|b| b.is_file())
                    }),
                }
            };
            let template_sheets = match &template {
                Some(t) => book_new::template_sheets(t)?,
                None => Vec::new(),
            };
            let cwd = std::env::current_dir().map_err(|e| e.to_string())?;
            for line in book_new::make(output, &template_sheets, &sheets, &cwd)? {
                println!("{line}");
            }
            println!("{}", trf!("{} を作成しました", "Created {}", output.display()));
            Ok(ExitCode::SUCCESS)
        }
        Command::Book { action: book::BookCommand::Replay { recording, file, output, check } } => {
            let root = find_root(project).ok();
            let config = match &root {
                Some(root) => Some(ras_compiler::load_config(root)?),
                None => None,
            };
            // The workbook the recording names, beside it; else the project's.
            let named = std::fs::read_to_string(recording)
                .ok()
                .and_then(|t| ras_workbook::patch::record::parse(&t).ok())
                .and_then(|r| r.workbook)
                .map(|name| recording.parent().unwrap_or(std::path::Path::new(".")).join(name))
                .filter(|p| p.is_file());
            let file = match (file, named, &root, &config) {
                (Some(f), _, _, _) => f.clone(),
                (None, Some(f), _, _) => f,
                (None, None, Some(root), Some(cfg)) => workbook_path(root, cfg, None).ok_or(no_book_in_config())?,
                _ => return Err(tr!("対象ブックを指定してください", "Specify the workbook").into()),
            };
            let output = match (output, *check) {
                (Some(o), _) => Some(o.clone()),
                (None, true) => None,
                (None, false) => {
                    let dir = root.as_ref().map_or_else(|| std::path::PathBuf::from("build"), |r| r.join("build")).join("replay");
                    Some(dir.join(file.file_name().unwrap_or_default()))
                }
            };
            Ok(book::replay_cmd(recording, &file, output.as_deref(), *check)?)
        }
        Command::Book { action: book::BookCommand::Samples { recipe, check, only } } => book::samples_cmd(recipe, *check, only),
        Command::Book { action: book::BookCommand::Eval { file, sheet, at } } => {
            book::eval_cmd(file, sheet, at)?;
            Ok(ExitCode::SUCCESS)
        }
        Command::Book { action: book::BookCommand::Diff { before, after, format, output, max_cells, all, styles } } => book::diff_cmd(before, after, *format, output.as_deref(), *max_cells, *all, *styles),
        Command::Sheet { action } => sheet::run(&find_root(project)?, action),
        Command::Project { action } => project::run(&find_root(project)?, action),
        Command::Lsp { .. } => {
            ras_lsp::run_stdio().map_err(|e| e.to_string())?;
            Ok(ExitCode::SUCCESS)
        }
        Command::Sync { overwrite, pull: true, .. } => cmd_pull(&find_root(project)?, *overwrite),
        Command::Sync { build, overwrite, pull: false } => cmd_sync(&find_root(project)?, build, *overwrite),
        Command::Setup { yes, check, disable } => cmd_setup(*yes, *check, *disable),
        Command::Typegen { typelib, output, stdout } => cmd_typegen(project, typelib, output.as_deref(), *stdout),
    }
}

/// `ras typegen` (spec §15.3): the type definitions of a COM type library.
/// What the bundled type definitions and the project's `types/*.d.ras` other than `output`
/// declare: enum members, and the types of the namespace `lib`.
fn declared_names(root: Option<&Path>, output: &Path, lib: &str) -> typegen::Declared {
    let mut sources = Vec::new();
    if let Some(dir) = root.map(|r| r.join("types")) {
        let same = |p: &Path| std::fs::canonicalize(p).ok() == std::fs::canonicalize(output).ok();
        for entry in std::fs::read_dir(&dir).into_iter().flatten().flatten() {
            let path = entry.path();
            let name = path
                .file_name()
                .map(|n| n.to_string_lossy().into_owned())
                .unwrap_or_default();
            if !name.ends_with(".d.ras") || same(&path) {
                continue;
            }
            if let Ok(text) = std::fs::read_to_string(&path) {
                sources.push(ras_compiler::SourceInput {
                    rel_path: format!("types/{name}"),
                    key: format!("types/{}", name.trim_end_matches(".ras")),
                    path,
                    kind: ras_compiler::ModuleKind::TypeDef,
                    text,
                });
            }
        }
    }
    let prog = ras_compiler::analyze(
        sources,
        ras_compiler::Config::default(),
        ras_compiler::Context::default(),
    );
    let mut declared = typegen::Declared::default();
    for e in &prog.enums {
        let md = &prog.modules[e.module];
        if md.kind != ras_compiler::ModuleKind::TypeDef {
            continue;
        }
        let at = if md.rel_path.starts_with("<stdlib>") {
            e.name.clone()
        } else {
            format!("{} ({})", e.name, md.rel_path)
        };
        for m in &e.members {
            declared
                .members
                .entry(m.name.to_lowercase())
                .or_insert_with(|| at.clone());
        }
    }
    if let Some((_, types)) = prog
        .namespaces
        .iter()
        .find(|(ns, _)| ns.eq_ignore_ascii_case(lib))
    {
        declared.types = types.keys().map(|n| n.to_lowercase()).collect();
    }
    declared
}

fn cmd_typegen(
    project: Option<&Path>,
    typelib: &Path,
    output: Option<&Path>,
    stdout: bool,
) -> Result<ExitCode, String> {
    let bytes = std::fs::read(typelib).map_err(|e| format!("{}: {e}", typelib.display()))?;
    let lib = typelib::read(&bytes).map_err(|e| format!("{}: {e}", typelib.display()))?;
    let file_name = typelib
        .file_name()
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_default();
    let root = find_root(project).ok();
    let path = match output {
        Some(p) => p.to_path_buf(),
        None => root
            .clone()
            .unwrap_or_else(|| PathBuf::from("."))
            .join("types")
            .join(format!("{}.d.ras", lib.name)),
    };
    let declared = declared_names(root.as_deref(), &path, &lib.name);
    let text = typegen::generate(&lib, &file_name, &declared);
    if stdout {
        print!("{text}");
        return Ok(ExitCode::SUCCESS);
    }
    if let Some(dir) = path.parent().filter(|d| !d.as_os_str().is_empty()) {
        std::fs::create_dir_all(dir).map_err(|e| format!("{}: {e}", dir.display()))?;
    }
    std::fs::write(&path, text).map_err(|e| format!("{}: {e}", path.display()))?;
    let count = lib.types.len();
    println!(
        "{}",
        trf!(
            "{} の型定義（{count} 個の型）を {} に書き込みました",
            "Wrote the type definitions of {} ({count} types) to {}",
            lib.name,
            path.display()
        )
    );
    Ok(ExitCode::SUCCESS)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `--watch` watches every folder the project is read from.
    #[test]
    fn watch_covers_the_folders_of_the_project() {
        let root = Path::new("project");
        let names = |tests: bool| -> Vec<String> {
            watched_paths(root, tests)
                .iter()
                .map(|p| p.strip_prefix(root).unwrap().display().to_string())
                .collect()
        };
        let build = names(false);
        for dir in ["src", "types", "forms", "objects", "vba", "ras.toml"] {
            assert!(build.iter().any(|n| n == dir), "{dir}: {build:?}");
        }
        assert!(!build.iter().any(|n| n == "test"), "{build:?}");
        assert!(names(true).iter().any(|n| n == "test"));
    }
}
