//! `ras book`: a workbook's contents as text (`dump`, `diff`), as a grid (`view`), and edits of
//! its cells written into the file (`edit`), without Excel.

use std::path::{Path, PathBuf};
use std::process::ExitCode;

use ras_i18n::{tr, trf};
use ras_workbook::book::Book;
use ras_workbook::{diff, dump, patch, view, RangeRef};

#[derive(clap::ValueEnum, Clone, Copy, PartialEq, Eq)]
pub enum DumpFormat {
    Text,
    Json,
    Csv,
    Markdown,
}

#[derive(clap::ValueEnum, Clone, Copy, PartialEq, Eq)]
pub enum DiffFormat {
    Text,
    Json,
}

/// `ras book diff --format`.
#[derive(clap::ValueEnum, Clone, Copy, PartialEq, Eq)]
pub enum DiffOutput {
    Text,
    Json,
    Csv,
    Markdown,
    Html,
}

/// `ras book grep --look-in`.
#[derive(clap::ValueEnum, Clone, Copy, PartialEq, Eq)]
pub enum LookIn {
    Formulas,
    Values,
    Notes,
}

#[derive(clap::Subcommand)]
pub enum BookCommand {
    /// ブックの中身をテキストで出力する（シートの指定がなければ、シートの一覧・使用範囲・数式・名前・テーブル。ハイパーリンク・図形とコントロール・ウィンドウ枠の固定・シートの保護・外部リンクも）
    Dump {
        /// 対象ブック（省略時は ras.toml の project.workbook）
        file: Option<PathBuf>,
        /// セルを出力するシート（シート名・コード名・1 から始まる番号。複数指定できる）
        #[arg(long, value_name = "SHEET")]
        sheet: Vec<String>,
        /// 出力する範囲（例: A1:F20、Sheet1!A1:F20）。省略時はシートの使用範囲
        #[arg(long, value_name = "A1:B2")]
        range: Option<String>,
        /// 出力形式
        #[arg(long, value_enum, default_value_t = DumpFormat::Text)]
        format: DumpFormat,
        /// 表示形式とセルの表示（Text）も出力する
        #[arg(long)]
        formats: bool,
        /// 書式（フォント・塗りつぶし・罫線）が既定と違うセルを、同じ書式のセルをまとめて出力する（--sheet を指定したとき。csv 形式以外）
        #[arg(long)]
        styles: bool,
        /// 出力する行数の上限
        #[arg(long, value_name = "N", default_value_t = 200)]
        max_rows: u32,
        /// 出力する列数の上限
        #[arg(long, value_name = "N", default_value_t = 50)]
        max_cols: u32,
        /// 行数・列数の上限を付けずに出力する
        #[arg(long)]
        all: bool,
    },
    /// ブックの全シートのセルを検索し、見つかったセルと内容を出力する（シートプレビューの検索と同じ。* は任意の文字列、? は 1 文字、~ は次の文字そのもの）。見つからなければ終了コード 1
    Grep {
        /// 検索する文字列
        pattern: String,
        /// 対象ブック（省略時は ras.toml の project.workbook）
        file: Option<PathBuf>,
        /// 検索するシート（シート名・コード名・1 から始まる番号。複数指定できる。省略時は表示されているすべてのシート）
        #[arg(long, value_name = "SHEET")]
        sheet: Vec<String>,
        /// 検索対象（formulas: 数式・入力した値、values: セルの表示、notes: メモ）
        #[arg(long, value_enum, default_value_t = LookIn::Formulas)]
        look_in: LookIn,
        /// 大文字と小文字を区別する
        #[arg(long)]
        match_case: bool,
        /// セルの内容全体が一致するものだけを検索する
        #[arg(long)]
        whole: bool,
        /// 非表示のシートも検索する
        #[arg(long)]
        hidden: bool,
        /// 出力形式
        #[arg(long, value_enum, default_value_t = DiffFormat::Text)]
        format: DiffFormat,
    },
    /// ブックを Excel のようなグリッドで表示する HTML を作る（値・数式・主な書式・結合セル・フィルター・図形・画像・グラフ・コントロール。--diff で変更されたセルを強調）
    View {
        /// 対象ブック（省略時は ras.toml の project.workbook）
        file: Option<PathBuf>,
        /// このブックからの変更を強調して表示する（例: 実行前のブック）
        #[arg(long, value_name = "BEFORE")]
        diff: Option<PathBuf>,
        /// 出力する HTML ファイル（省略時は build/view/<ブック名>.html）
        #[arg(short, long, value_name = "FILE")]
        output: Option<PathBuf>,
        /// HTML をファイルに書かず、標準出力に出す
        #[arg(long)]
        stdout: bool,
        /// 作った HTML を既定のブラウザーで開く
        #[arg(long)]
        open: bool,
        /// 行数・列数の上限（500 行 × 100 列）を付けずに表示する
        #[arg(long)]
        all: bool,
        /// 表示するブックの名前（省略時はファイル名）
        #[arg(long, value_name = "NAME")]
        title: Option<String>,
        /// 使われない（以前の版との互換のため受け付ける。図形・画像・コントロールは表示するブックのモデルから読む）
        #[arg(long, value_name = "BOOK", hide = true)]
        drawings: Option<PathBuf>,
        /// 最初に表示するシート（コード名かシート名。両方に当たるときはコード名。例: Sheet1）
        #[arg(long, value_name = "SHEET")]
        sheet: Option<String>,
        /// エディタのパネルで、セルの編集を受け付けるページにする（編集は `ras book edit` が行う）
        #[arg(long, hide = true)]
        editable: bool,
        /// --editable のページを実行モード（操作でプログラムのイベントを起こす）で開く
        #[arg(long, hide = true, requires = "editable")]
        run: bool,
        /// コントロールの状態（実行モードでプログラムが変えたもの。シート名ごとの JSON のファイル）
        #[arg(long, hide = true, value_name = "FILE")]
        controls: Option<PathBuf>,
        /// --diff の差分を、グリッドではなく行ごと（GitHub の差分のような表示）で開く
        #[arg(long, requires = "diff")]
        diff_rows: bool,
    },
    /// ブックのセルを Excel と同じように編集して、ファイルに書き込む（入力・クリア・コピーと移動・セルと行と列の挿入と削除）
    ///
    /// 入力・クリア・挿入・削除はフラグ（--set / --clear / --insert / --delete）でも --op の JSON でも指定できる。ほかの編集（書式・列の幅と行の高さ・自動調整の fit・並べ替え・フィルター・図形など）は --op で指定する。フラグの編集が先、--op が後で、まとめて 1 回で書き込む。プロジェクトのブックのシートの追加・複製・削除・名前の変更は、objects/ のファイルも一緒に変える ras sheet で行う（--op の sheet はブックだけを変える。テスト用のブックなど、objects/ にファイルの無いブックに使う）
    Edit {
        /// 対象ブック（省略時は ras.toml の project.workbook）
        file: Option<PathBuf>,
        /// 編集するシート（コード名・シート名・1 から始まる番号）。編集がシートを指定していないときに使う
        #[arg(long, value_name = "SHEET")]
        sheet: Option<String>,
        /// セルに入力する（例: --set B2=100、--set "C2==B2*2"、--set "A1:A5=x"）。複数指定できる
        #[arg(long, value_name = "RANGE=TEXT")]
        set: Vec<String>,
        /// セルの数式と値をクリアする（例: --clear A1:C3）。複数指定できる
        #[arg(long, value_name = "RANGE")]
        clear: Vec<String>,
        /// 行・列・セルを挿入する（例: --insert 3:4、--insert B:C、--insert B2:C3）。セルは --shift で動かす向きを指定する
        #[arg(long, value_name = "RANGE")]
        insert: Vec<String>,
        /// 行・列・セルを削除する（例: --delete 3:4、--delete B:C、--delete B2:C3）
        #[arg(long, value_name = "RANGE")]
        delete: Vec<String>,
        /// セルの挿入・削除で、ほかのセルを動かす向き（挿入: down / right、削除: up / left。既定は上下）
        #[arg(long, value_name = "DIR")]
        shift: Option<String>,
        /// 編集を JSON で指定する（1 つの編集か、その配列。例: '{"op":"copy","from":"A1:B2","to":"D1"}'、'{"op":"fit","range":"A:C"}'）。複数指定できる
        #[arg(long, value_name = "JSON")]
        op: Vec<String>,
        /// 編集の JSON を読むファイル（`-` で標準入力）
        #[arg(long, value_name = "FILE")]
        ops_file: Option<PathBuf>,
        /// 書き換えたブックを別のファイルに書く（元のブックは変えない）
        #[arg(short, long, value_name = "FILE")]
        output: Option<PathBuf>,
        /// 書き換えた後のブックのグリッド（`ras book view --stdout` と同じ HTML）を標準出力に出す
        #[arg(long)]
        view: bool,
        /// --view の HTML を、セルの編集を受け付けるページにする
        #[arg(long, hide = true)]
        editable: bool,
        /// --view の HTML で、行数・列数の上限を付けずに表示する
        #[arg(long)]
        all: bool,
    },
    /// 数式の部分（標準入力の JSON の数式の配列）を、セルにあるものとして計算して JSON で出力する（エディターのシートプレビューの数式バーのデバッグ用）
    #[command(hide = true)]
    Eval {
        /// 数式のあるブック
        file: PathBuf,
        /// 数式のあるシートの名前
        #[arg(long)]
        sheet: String,
        /// 数式のあるセル（例: C1）
        #[arg(long)]
        at: String,
    },
    /// 記録した編集（*.edits.jsonl。RAS on web の「編集の記録」）を、ブックに記録の順に行い直す（元に戻す・やり直しも。マクロが変えたところでは、記録したブックに替え、マクロが変えたものを出力する）。--check で、各手順の後のブックが、その編集をファイルに行ったブックと同じかを確かめる
    Replay {
        /// 編集の記録（1 行に 1 手順の JSON Lines。{"edit": 編集}・{"undo": true}・{"redo": true}・マクロが変えたブックの {"book": ...}）
        recording: PathBuf,
        /// 対象ブック（省略時は記録の workbook を記録のフォルダーから探し、なければ ras.toml の project.workbook）
        file: Option<PathBuf>,
        /// 行い直した後のブックを書くファイル（省略時は build/replay/ にブックの名前で。--check だけのときは書かない）
        #[arg(short, long, value_name = "FILE")]
        output: Option<PathBuf>,
        /// 各手順の後のブックを、その時点の編集をファイルに順に行ったブックと比べ、違いを出力する（違いがあれば終了コード 1）
        #[arg(long)]
        check: bool,
    },
    /// レシピ（JSON）に従って、元のブックを書き換えたサンプルのブックをまとめて作る（テストの入力を作るため。Excel は不要）
    Samples {
        /// レシピのファイル（`source` と `samples`。パスはレシピのフォルダー基準）
        recipe: PathBuf,
        /// 作り直さずに、サンプルのファイルがレシピどおりかを確かめる（違えば終了コード 1）
        #[arg(long)]
        check: bool,
        /// 作るサンプル（出力のファイル名。複数指定できる。省略時はすべて）
        #[arg(long, value_name = "FILE")]
        only: Vec<String>,
    },
    /// CSV・JSON から新しいブックを作る（シートの名前とコード名はプロジェクトのブックに合わせる。テスト・デバッグの入力のため。Excel は不要）
    New {
        /// 作るブック（.xlsx / .xlsm）
        output: PathBuf,
        /// シートとその中身（例: --sheet 売上=data/sales.csv、--sheet Sheet2=data/master.json。シート名かコード名。ファイルを省くと空のシート）
        #[arg(long, value_name = "SHEET=FILE")]
        sheet: Vec<String>,
        /// シートの構成を合わせるブック（省略時は ras.toml の project.workbook。--no-template で合わせない）
        #[arg(long, value_name = "FILE")]
        template: Option<PathBuf>,
        /// プロジェクトのブックのシートを使わず、--sheet のシートだけで作る
        #[arg(long)]
        no_template: bool,
        /// 既にあるファイルを置き換える
        #[arg(long)]
        force: bool,
    },
    /// 2 つのブックのセル（値・数式・表示形式。--styles で書式も）と構造（シート、行・列の挿入と削除の推定）、ハイパーリンク・図形とコントロール・表示・シートの保護・外部リンクの差分を出力する
    Diff {
        before: PathBuf,
        after: PathBuf,
        /// 出力形式（csv: 1 行に 1 件の変更、markdown: シートごとの表、html: AFTER のグリッドに変更を強調したページ。ras book view --diff と同じ）
        #[arg(long, value_enum)]
        format: Option<DiffOutput>,
        /// 書き出すファイル（省略時は標準出力。拡張子が .csv / .json / .md / .html で --format が無ければ、その形式。csv のファイルは Excel で開けるように BOM 付き）
        #[arg(short, long, value_name = "FILE")]
        output: Option<PathBuf>,
        /// text・markdown 形式で出力するセルの数の上限
        #[arg(long, value_name = "N", default_value_t = 200)]
        max_cells: usize,
        /// 行数・列数の上限を付けずに出力する（text・markdown ではセルの数、html では 500 行 × 100 列の表示）
        #[arg(long)]
        all: bool,
        /// セルの書式（フォント・塗りつぶし・罫線）の違いも出力する
        #[arg(long)]
        styles: bool,
    },
}

pub fn open(path: &Path) -> Result<Book, String> {
    open_as(path, true)
}

/// `open`, or (`volatile` false) with the values of RAND, NOW and the like as the file has them
/// (`Book::open_saved`).
fn open_as(path: &Path, volatile: bool) -> Result<Book, String> {
    if !path.is_file() {
        return Err(trf!("{} が見つかりません", "{} not found", path.display()));
    }
    let ext = path
        .extension()
        .map(|e| e.to_string_lossy().to_lowercase())
        .unwrap_or_default();
    if matches!(ext.as_str(), "xls" | "xlsb") {
        return Err(trf!("{}: .{ext} は読み取れません（.xlsx / .xlsm / .xltx / .xltm / .xlam に保存し直してください）", "{}: .{ext} cannot be read (save it again as .xlsx / .xlsm / .xltx / .xltm / .xlam)", path.display()));
    }
    if volatile {
        Book::open(path)
    } else {
        Book::open_saved(path)
    }
}

/// `ras book eval`: the values of the formulas read from the standard input (a JSON array of
/// texts) as if they were in the cell `at` of `sheet`, as JSON (`formula_debug::values`).
pub fn eval_cmd(file: &Path, sheet: &str, at: &str) -> Result<(), String> {
    let mut input = String::new();
    std::io::Read::read_to_string(&mut std::io::stdin(), &mut input).map_err(|e| e.to_string())?;
    let exprs: Vec<String> = serde_json::from_str(&input).map_err(|e| {
        trf!(
            "数式の JSON を読み取れません: {e}",
            "Cannot read the JSON of the formulas: {e}"
        )
    })?;
    let mut book = open(file)?;
    let out = ras_workbook::formula_debug::values(&mut book, sheet, at, &exprs)?;
    println!("{out}");
    Ok(())
}

/// The bytes of a workbook file and its folder (for `ras book dump` and `diff` to read its
/// hyperlinks, objects, windows, protection and external links).
fn file_of(path: &Path) -> Result<(Vec<u8>, String), String> {
    let bytes = std::fs::read(path).map_err(|e| {
        trf!(
            "{} を読めません（{e}）",
            "Cannot read {} ({e})",
            path.display()
        )
    })?;
    let dir = std::path::absolute(path)
        .ok()
        .and_then(|p| p.parent().map(|d| d.to_string_lossy().to_string()))
        .unwrap_or_default();
    Ok((bytes, dir))
}

/// Splits `Sheet1!A1:B2` / `'My sheet'!A1` into the sheet and the range.
fn split_range(text: &str) -> (Option<String>, &str) {
    match text.rsplit_once('!') {
        Some((sheet, range)) => {
            let sheet = sheet.trim();
            let sheet = sheet
                .strip_prefix('\'')
                .and_then(|s| s.strip_suffix('\''))
                .map(|s| s.replace("''", "'"))
                .unwrap_or_else(|| sheet.to_string());
            (Some(sheet), range)
        }
        None => (None, text),
    }
}

pub fn dump(
    file: &Path,
    sheets: &[String],
    range: Option<&str>,
    format: DumpFormat,
    formats: bool,
    styles: bool,
    limits: Option<(u32, u32)>,
) -> Result<ExitCode, String> {
    if styles && matches!(format, DumpFormat::Csv) {
        return Err(tr!(
            "--styles は csv 形式では使えません（text・json・markdown 形式で使えます）",
            "--styles cannot be used with the csv format (use text, json or markdown)"
        )
        .into());
    }
    let mut book = open(file)?;
    let name = file
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_default();
    let opts = dump::Options {
        format: match format {
            DumpFormat::Text => dump::Format::Text,
            DumpFormat::Json => dump::Format::Json,
            DumpFormat::Csv => dump::Format::Csv,
            DumpFormat::Markdown => dump::Format::Markdown,
        },
        formats,
        styles,
        max_rows: limits.map(|l| l.0),
        max_cols: limits.map(|l| l.1),
        file: Some(std::sync::Arc::new(file_of(file)?)),
    };
    let mut sheets: Vec<String> = sheets.to_vec();
    let mut area = None;
    if let Some(text) = range {
        let (sheet, r) = split_range(text);
        if let Some(s) = sheet {
            sheets = vec![s];
        }
        area = Some(RangeRef::parse(&r.replace('$', "")).ok_or_else(|| {
            trf!(
                "範囲 `{r}` を読み取れません（A1:F20 のように指定してください）",
                "cannot read the range `{r}` (write it like A1:F20)"
            )
        })?);
        if sheets.is_empty() {
            return Err(tr!("--range には --sheet でシートを指定するか、Sheet1!A1:F20 のようにシート名を付けてください", "--range needs a sheet: give it with --sheet, or prefix the sheet name, like Sheet1!A1:F20").into());
        }
    }
    if sheets.is_empty() {
        if matches!(format, DumpFormat::Csv) {
            return Err(tr!(
                "csv 形式は --sheet でシートを指定したときに使えます",
                "the csv format needs a sheet given with --sheet"
            )
            .into());
        }
        print!("{}", dump::outline(&mut book, &name, &opts)?);
        return Ok(ExitCode::SUCCESS);
    }
    let mut parts = Vec::new();
    for key in &sheets {
        let si = book.find_sheet(key).ok_or_else(|| {
            let all: Vec<String> = (0..book.sheet_count())
                .filter_map(|i| book.sheet_name(i).map(str::to_string))
                .collect();
            trf!(
                "シート `{key}` が見つかりません（シート: {}）",
                "sheet `{key}` not found (sheets: {})",
                all.join(", ")
            )
        })?;
        parts.push(dump::sheet(&mut book, &name, si, area, &opts)?);
    }
    match format {
        // Several sheets: one JSON document.
        DumpFormat::Json if parts.len() > 1 => {
            let list: Vec<serde_json::Value> = parts
                .iter()
                .filter_map(|p| serde_json::from_str(p).ok())
                .collect();
            println!(
                "{}",
                serde_json::to_string_pretty(&list).unwrap_or_default()
            );
        }
        _ => print!("{}", parts.join("\n")),
    }
    Ok(ExitCode::SUCCESS)
}

/// The arguments of `ras book grep`, after the workbook.
pub struct GrepArgs<'a> {
    pub pattern: &'a str,
    pub sheets: &'a [String],
    pub look_in: LookIn,
    pub match_case: bool,
    pub whole: bool,
    pub hidden: bool,
    pub format: DiffFormat,
}

/// `ras book grep`: the cells of the workbook that match, sheet by sheet and by rows.
pub fn grep(file: &Path, args: &GrepArgs) -> Result<ExitCode, String> {
    use ras_workbook::book::search::{LookIn as In, Search};
    let mut book = open(file)?;
    let what = Search {
        what: args.pattern.to_string(),
        look_in: match args.look_in {
            LookIn::Formulas => In::Formulas,
            LookIn::Values => In::Values,
            LookIn::Notes => In::Notes,
        },
        match_case: args.match_case,
        whole: args.whole,
    };
    let sheets: Vec<usize> = if args.sheets.is_empty() {
        (0..book.sheet_count())
            .filter(|&si| args.hidden || book.visible(si) == -1)
            .collect()
    } else {
        let mut out = Vec::new();
        for key in args.sheets {
            out.push(book.find_sheet(key).ok_or_else(|| {
                let all: Vec<String> = (0..book.sheet_count())
                    .filter_map(|i| book.sheet_name(i).map(str::to_string))
                    .collect();
                trf!(
                    "シート `{key}` が見つかりません（シート: {}）",
                    "sheet `{key}` not found (sheets: {})",
                    all.join(", ")
                )
            })?);
        }
        out
    };
    let mut found = Vec::new();
    for si in sheets {
        let name = book.sheet_name(si).unwrap_or_default().to_string();
        let code = book.code_name(si);
        for f in book.search(si, &what)? {
            found.push((name.clone(), code.clone(), f));
        }
    }
    match args.format {
        DiffFormat::Json => {
            let list: Vec<serde_json::Value> = found
                .iter()
                .map(|(sheet, code, f)| {
                    serde_json::json!({ "sheet": sheet, "codeName": code, "address": f.at.a1(),
                        "row": f.at.row + 1, "column": f.at.col + 1, "text": f.text })
                })
                .collect();
            println!(
                "{}",
                serde_json::to_string_pretty(
                    &serde_json::json!({ "file": file.to_string_lossy(), "found": list })
                )
                .unwrap_or_default()
            );
        }
        DiffFormat::Text => {
            for (sheet, _, f) in &found {
                println!("{}!{}\t{}", sheet_ref(sheet), f.at.a1(), one_line(&f.text));
            }
            let sheets: std::collections::HashSet<&String> =
                found.iter().map(|(s, _, _)| s).collect();
            if found.is_empty() {
                eprintln!(
                    "{}",
                    trf!(
                        "「{}」は見つかりませんでした",
                        "\"{}\" was not found",
                        args.pattern
                    )
                );
            } else {
                eprintln!(
                    "{}",
                    trf!(
                        "{} 件（{} シート）",
                        "{} found ({} sheets)",
                        found.len(),
                        sheets.len()
                    )
                );
            }
        }
    }
    Ok(if found.is_empty() {
        ExitCode::from(1)
    } else {
        ExitCode::SUCCESS
    })
}

/// A sheet's name as a reference writes it: `'売上 2026'!` when it needs quotes.
fn sheet_ref(name: &str) -> String {
    let plain = name
        .chars()
        .all(|c| c.is_alphanumeric() || c == '_' || c == '.')
        && !name.starts_with(|c: char| c.is_ascii_digit());
    if plain {
        name.to_string()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

/// The text of a cell on one line (line breaks in a cell as `\n`).
fn one_line(text: &str) -> String {
    text.replace('\r', "").replace('\n', "\\n")
}

/// The differences between two workbook files.
pub fn compare(before: &Path, after: &Path) -> Result<diff::Diff, String> {
    compare_with(before, after, &diff::Options::default())
}

/// `compare`, with what `opts` adds (the formats of the cells).
pub fn compare_with(
    before: &Path,
    after: &Path,
    opts: &diff::Options,
) -> Result<diff::Diff, String> {
    let mut a = open(before)?;
    let mut b = open(after)?;
    diff::diff_with(&mut a, &mut b, opts)
}

/// The format a file named `output` asks for: by its extension.
fn diff_output_of(output: &Path) -> Option<DiffOutput> {
    let ext = output.extension()?.to_string_lossy().to_lowercase();
    Some(match ext.as_str() {
        "csv" => DiffOutput::Csv,
        "json" => DiffOutput::Json,
        "md" | "markdown" => DiffOutput::Markdown,
        "html" | "htm" => DiffOutput::Html,
        "txt" => DiffOutput::Text,
        _ => return None,
    })
}

/// The name of a file as shown.
fn file_name(p: &Path) -> String {
    p.file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_else(|| p.display().to_string())
}

/// `ras book diff`: what differs between two workbooks, printed or written into `output`.
/// Exit code 0 when the workbooks are the same, 1 when they differ.
#[allow(clippy::too_many_arguments)]
pub fn diff_cmd(
    before: &Path,
    after: &Path,
    format: Option<DiffOutput>,
    output: Option<&Path>,
    max_cells: usize,
    all: bool,
    styles: bool,
) -> Result<ExitCode, String> {
    let format = format
        .or_else(|| output.and_then(diff_output_of))
        .unwrap_or(DiffOutput::Text);
    let max_cells = if all { usize::MAX } else { max_cells };
    let (mut a, mut b) = (open(before)?, open(after)?);
    let (fa, fb) = (file_of(before)?, file_of(after)?);
    let d = diff::diff_files(
        diff::Opened {
            book: &mut a,
            bytes: &fa.0,
            dir: &fa.1,
        },
        diff::Opened {
            book: &mut b,
            bytes: &fb.0,
            dir: &fb.1,
        },
        &diff::Options { styles },
    )?;
    let title = format!("{} → {}", file_name(before), file_name(after));
    let text = match format {
        DiffOutput::Text => diff::text(&d, max_cells),
        DiffOutput::Json => format!(
            "{}\n",
            serde_json::to_string_pretty(&diff::to_json(&d)).unwrap_or_default()
        ),
        DiffOutput::Csv => diff::csv(&d),
        DiffOutput::Markdown => diff::markdown(&d, &title, max_cells),
        // (The page of `ras book view AFTER --diff BEFORE`.)
        DiffOutput::Html => rows_first(view_page(
            after,
            Some(before),
            all,
            None,
            None,
            None,
            false,
            false,
            None,
        )?),
    };
    match output {
        Some(out) => {
            // (A CSV with a BOM: Excel reads it as UTF-8.)
            let bom = if format == DiffOutput::Csv {
                "\u{feff}"
            } else {
                ""
            };
            if let Some(dir) = out.parent().filter(|d| !d.as_os_str().is_empty()) {
                std::fs::create_dir_all(dir).map_err(|e| format!("{}: {e}", dir.display()))?;
            }
            std::fs::write(out, format!("{bom}{text}")).map_err(|e| {
                trf!(
                    "{} に書き込めません（{e}）",
                    "Cannot write {} ({e})",
                    out.display()
                )
            })?;
            eprintln!(
                "{}",
                if d.is_empty() {
                    trf!("差分はありません: {}", "No differences: {}", out.display())
                } else {
                    trf!(
                        "差分 {} 件を書き出しました: {}",
                        "Wrote {} differences: {}",
                        d.total(),
                        out.display()
                    )
                }
            );
        }
        None => print!("{text}"),
    }
    Ok(if d.is_empty() {
        ExitCode::SUCCESS
    } else {
        ExitCode::from(1)
    })
}

/// The page that draws `file` as a grid, with what differs from `before` marked. The objects of
/// the sheets' drawings (shapes, pictures, controls) are read from the workbook's model, as
/// everything else (`drawings`, the file they were read from before, is no longer used). `sheet`
/// (a sheet's name or code name) is the sheet shown first. `run`: the editable page is in the run mode of the
/// editor's panel (what is done there raises the program's events).
#[allow(clippy::too_many_arguments)]
pub fn view_page(
    file: &Path,
    before: Option<&Path>,
    all: bool,
    title: Option<&str>,
    drawings: Option<&Path>,
    sheet: Option<&str>,
    editable: bool,
    run: bool,
    controls: Option<&Path>,
) -> Result<String, String> {
    // The page that edits the workbook shows its volatile formulas (RAND, NOW) as the file has
    // them: they change when cells are edited (the edit calculates them, as Excel does), not
    // each time the page is drawn again (after a shape is changed, as in Excel).
    let mut book = open_as(file, !editable)?;
    let focus = match sheet {
        Some(wanted) => Some(sheet_named(&book, wanted).ok_or_else(|| {
            trf!(
                "{}: シート `{wanted}` がありません",
                "{}: no sheet `{wanted}`",
                file.display()
            )
        })?),
        None => None,
    };
    let name = title.map(str::to_string).unwrap_or_else(|| {
        file.file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_default()
    });
    let changes = match before {
        // (Compared with a snapshot of itself, it is "the last time".)
        Some(b) => Some((
            if title.is_some() {
                tr!("前回", "last time").to_string()
            } else {
                b.file_name()
                    .map(|n| n.to_string_lossy().to_string())
                    .unwrap_or_default()
            },
            diff::diff(&mut open(b)?, &mut book)?,
        )),
        None => None,
    };
    let limits = if all {
        None
    } else {
        Some((ras_workbook::book::VIEW_ROWS, ras_workbook::book::VIEW_COLS))
    };
    let _ = drawings;
    let controls: Option<serde_json::Value> = match controls {
        Some(f) => Some(
            std::fs::read_to_string(f)
                .map_err(|e| format!("{}: {e}", f.display()))
                .and_then(|t| {
                    serde_json::from_str(&t).map_err(|e| format!("{}: {e}", f.display()))
                })?,
        ),
        None => None,
    };
    let mut data = view::data_with(
        &mut book,
        &name,
        limits,
        changes.as_ref().map(|(n, d)| (n.as_str(), d)),
        controls.as_ref(),
    )?;
    if let Some(focus) = focus {
        data["active"] = focus.into();
        data["focus"] = true.into();
    }
    if editable {
        data["editable"] = true.into();
        // For the completion of formulas typed into the cells.
        view::put_functions(&mut data);
        // For the menu and the dialogs of conditional formats.
        data["iconSets"] = view::icon_sets();
        if run {
            data["run"] = true.into();
        }
    }
    Ok(view::page(&data))
}

/// The name of the sheet whose code name or name is `wanted` (the code name first, as the
/// editor asks by code name: `Sheet1` is the sheet of `objects/Sheet1.ras` even when another sheet
/// is named "Sheet1"; case does not matter).
fn sheet_named(book: &Book, wanted: &str) -> Option<String> {
    let count = book.sheet_count();
    let by_code = (0..count).find(|&si| {
        book.code_name(si)
            .is_some_and(|c| c.eq_ignore_ascii_case(wanted))
    });
    let si = by_code.or_else(|| {
        (0..count).find(|&si| {
            book.sheet_name(si)
                .is_some_and(|n| n.eq_ignore_ascii_case(wanted))
        })
    })?;
    book.sheet_name(si).map(str::to_string)
}

/// The page of a workbook compared with another, opened at the differences row by row (as
/// GitHub shows a diff) rather than at the grid.
pub fn rows_first(page: String) -> String {
    page.replacen(
        "<script id=\"ras-data\" ",
        "<script>window.RAS_DIFF_VIEW = \"rows\";</script>\n<script id=\"ras-data\" ",
        1,
    )
}

/// Writes the page for `file` into `dir` (`<name>.html`); returns its path. `rows`: opened at
/// the differences row by row ([`rows_first`]).
#[allow(clippy::too_many_arguments)]
pub fn write_view(
    file: &Path,
    before: Option<&Path>,
    all: bool,
    output: Option<&Path>,
    dir: &Path,
    drawings: Option<&Path>,
    sheet: Option<&str>,
    rows: bool,
) -> Result<PathBuf, String> {
    let page = view_page(file, before, all, None, drawings, sheet, false, false, None)?;
    let page = if rows { rows_first(page) } else { page };
    let target = match output {
        Some(o) => o.to_path_buf(),
        None => dir.join(format!(
            "{}.html",
            file.file_stem()
                .map(|n| n.to_string_lossy().to_string())
                .unwrap_or_else(|| "book".into())
        )),
    };
    if let Some(parent) = target.parent().filter(|p| !p.as_os_str().is_empty()) {
        std::fs::create_dir_all(parent).map_err(|e| format!("{}: {e}", parent.display()))?;
    }
    std::fs::write(&target, page).map_err(|e| format!("{}: {e}", target.display()))?;
    Ok(target)
}

/// What `ras book edit` is asked to do.
pub struct EditArgs<'a> {
    pub sheet: Option<&'a str>,
    pub set: &'a [String],
    pub clear: &'a [String],
    pub insert: &'a [String],
    pub delete: &'a [String],
    pub shift: Option<&'a str>,
    pub op: &'a [String],
    pub ops_file: Option<&'a Path>,
    /// The workbook is the project's: its sheets have files in `objects/`.
    pub project_book: bool,
}

/// The edits of the command line as JSON, in the order: `--set`, `--clear`, `--insert`,
/// `--delete`, then those written as JSON.
fn edit_values(args: &EditArgs) -> Result<Vec<serde_json::Value>, String> {
    use serde_json::json;
    let mut list: Vec<serde_json::Value> = Vec::new();
    for entry in args.set {
        let (range, text) = entry.split_once('=').ok_or_else(|| {
            trf!(
                "--set `{entry}`: `B2=100` のように、範囲と入力する内容を `=` で区切ってください",
                "--set `{entry}`: separate the range and what to enter with `=`, like `B2=100`"
            )
        })?;
        list.push(json!({ "op": "set", "range": range.trim(), "text": text }));
    }
    for range in args.clear {
        list.push(json!({ "op": "clear", "range": range }));
    }
    for (kind, ranges) in [("insert", args.insert), ("delete", args.delete)] {
        for range in ranges {
            let mut op = json!({ "op": kind, "range": range });
            if let Some(shift) = args.shift {
                op["shift"] = shift.into();
            }
            list.push(op);
        }
    }
    let mut texts: Vec<String> = args.op.to_vec();
    if let Some(file) = args.ops_file {
        texts.push(if file.as_os_str() == "-" {
            let mut text = String::new();
            std::io::Read::read_to_string(&mut std::io::stdin(), &mut text).map_err(|e| {
                trf!(
                    "標準入力を読めません: {e}",
                    "cannot read the standard input: {e}"
                )
            })?;
            text
        } else {
            std::fs::read_to_string(file).map_err(|e| format!("{}: {e}", file.display()))?
        });
    }
    for text in texts {
        let value: serde_json::Value = serde_json::from_str(&text).map_err(|e| {
            trf!(
                "編集の JSON を読み取れません: {e}",
                "cannot read the JSON of the edits: {e}"
            )
        })?;
        match value {
            serde_json::Value::Array(items) => list.extend(items),
            other => list.push(other),
        }
    }
    if list.is_empty() {
        return Err(tr!(
            "編集が指定されていません（--set / --clear / --insert / --delete / --op / --ops-file）",
            "no edits given (--set / --clear / --insert / --delete / --op / --ops-file)"
        )
        .into());
    }
    Ok(list)
}

/// `ras book edit`: makes the edits in the workbook file and writes it (to `output`, or over the
/// file itself with a copy of the previous one in `backup`). Returns the path written.
///
/// Errors: `Err(Err(..))` when the workbook cannot be read at all, `Err(Ok(..))` when the edit
/// cannot be made (what is asked is refused, the workbook is open in Excel); nothing is written.
pub fn edit(
    file: &Path,
    args: &EditArgs,
    output: Option<&Path>,
    backup: Option<(&Path, usize)>,
) -> Result<PathBuf, Result<String, String>> {
    // The first sheet is the one of edits that name none: read only when no sheet is given (it
    // takes as long as the edit's own reading of a large workbook).
    let first = match args.sheet {
        Some(_) => None,
        None => open(file).map_err(Err)?.sheet_name(0).map(str::to_string),
    };
    edit_file(file, args, first, output, backup).map_err(Ok)
}

fn edit_file(
    file: &Path,
    args: &EditArgs,
    first: Option<String>,
    output: Option<&Path>,
    backup: Option<(&Path, usize)>,
) -> Result<PathBuf, String> {
    // Without a sheet named, the edits are of the first one.
    let mut edit_args = EditArgs { ..*args };
    let sheet = args.sheet.map(str::to_string).or(first);
    edit_args.sheet = sheet.as_deref();
    let values = edit_values(&edit_args)?;
    let mut ops = patch::parse_ops(&serde_json::Value::Array(values), edit_args.sheet)?;
    if args.project_book && ops.iter().any(|o| matches!(o, patch::Op::Sheet { .. })) {
        eprintln!(
            "{}",
            tr!(
                "warning: --op の sheet は objects/ のファイルを変えません。プロジェクトのブックのシートの追加・複製・削除・名前の変更は `ras sheet` で行ってください",
                "warning: the sheet edit of --op leaves the files of objects/ as they are. Add, copy, remove and rename the sheets of the project's workbook with `ras sheet`"
            )
        );
    }
    // The links to other workbooks are from the folder of the workbook.
    patch::in_folder(&mut ops, file.parent().unwrap_or(Path::new(".")));
    let locked = || {
        trf!(
            "{} は Excel で開かれているため、ファイルを書き換えられません（Excel でブックを閉じてから行ってください）",
            "{} is open in Excel, so the file cannot be changed (close the workbook in Excel first)",
            file.display()
        )
    };
    let bytes = std::fs::read(file).map_err(|e| format!("{}: {e}", file.display()))?;
    // (Made on umya-spreadsheet's model and written by it.)
    let new = patch::apply(&bytes, &ops)?;
    if let Some(output) = output {
        if let Some(parent) = output.parent().filter(|p| !p.as_os_str().is_empty()) {
            std::fs::create_dir_all(parent).map_err(|e| format!("{}: {e}", parent.display()))?;
        }
        std::fs::write(output, new).map_err(|e| format!("{}: {e}", output.display()))?;
        return Ok(output.to_path_buf());
    }
    if new == bytes {
        return Ok(file.to_path_buf());
    }
    ras_ovba::replace_workbook(file, &new, backup.map(|b| b.0), backup.map_or(0, |b| b.1))
        .map_err(|e| match e {
            ras_ovba::OvbaError::Locked => locked(),
            other => format!("{}: {other}", file.display()),
        })?;
    Ok(file.to_path_buf())
}

/// The edits of one sample of a recipe. Besides the edits of `ras book edit --op`, an item may be
/// `{"sheet": S, "set": {"A1": "text", ...}}` (cells to enter) or `{"sheet": S, "clear": [ranges]}`.
fn sample_ops(items: &serde_json::Value, first: Option<&str>) -> Result<Vec<patch::Op>, String> {
    use serde_json::{json, Value as Json};
    let list: Vec<&Json> = match items {
        Json::Array(a) => a.iter().collect(),
        other => vec![other],
    };
    let mut ops: Vec<Json> = Vec::new();
    for item in list {
        if item.get("op").is_some() {
            ops.push(item.clone());
            continue;
        }
        let sheet = item.get("sheet").cloned().unwrap_or(Json::Null);
        let mut known = false;
        if let Some(cells) = item.get("set").and_then(Json::as_object) {
            known = true;
            for (range, text) in cells {
                let text = match text {
                    Json::String(t) => t.clone(),
                    Json::Null => String::new(),
                    other => other.to_string(),
                };
                ops.push(json!({ "op": "set", "sheet": sheet, "range": range, "text": text }));
            }
        }
        if let Some(ranges) = item.get("clear").and_then(Json::as_array) {
            known = true;
            for range in ranges {
                ops.push(json!({ "op": "clear", "sheet": sheet, "range": range }));
            }
        }
        if !known {
            return Err(trf!(
                "レシピの編集 {item} には `op`、`set`、`clear` のどれかが要ります",
                "The edit {item} of the recipe needs `op`, `set` or `clear`"
            ));
        }
    }
    // A `sheet` of null: the one `parse_ops` falls back on.
    for op in &mut ops {
        if op.get("sheet").is_some_and(Json::is_null) {
            op.as_object_mut().map(|o| o.remove("sheet"));
        }
    }
    patch::parse_ops(&Json::Array(ops), first).map_err(|e| e.to_string())
}

/// `ras book samples`: the workbooks a recipe makes from its source (spec §14.14).
pub fn samples_cmd(recipe: &Path, check: bool, only: &[String]) -> Result<ExitCode, String> {
    use serde_json::Value as Json;
    let text = std::fs::read_to_string(recipe).map_err(|e| format!("{}: {e}", recipe.display()))?;
    let json: Json =
        serde_json::from_str(&text).map_err(|e| format!("{}: {e}", recipe.display()))?;
    let dir = recipe.parent().unwrap_or(Path::new("."));
    let source = json["source"].as_str().ok_or_else(|| {
        trf!(
            "{}: `source`（元のブック）がありません",
            "{}: `source` (the workbook to start from) is missing",
            recipe.display()
        )
    })?;
    let source = dir.join(source);
    let bytes = std::fs::read(&source).map_err(|e| format!("{}: {e}", source.display()))?;
    let first = open(&source)?.sheet_name(0).map(str::to_string);
    let samples = json["samples"].as_array().ok_or_else(|| {
        trf!(
            "{}: `samples`（作るブックの配列）がありません",
            "{}: `samples` (the array of workbooks to make) is missing",
            recipe.display()
        )
    })?;
    let mut stale = 0;
    let mut made = 0;
    for sample in samples {
        let name = sample["output"].as_str().ok_or_else(|| {
            trf!(
                "{}: サンプルに `output`（作るファイル）がありません",
                "{}: a sample has no `output` (the file to make)",
                recipe.display()
            )
        })?;
        if !only.is_empty() && !only.iter().any(|o| o == name) {
            continue;
        }
        let output = dir.join(name);
        let mut ops =
            sample_ops(&sample["edits"], first.as_deref()).map_err(|e| format!("{name}: {e}"))?;
        patch::in_folder(&mut ops, source.parent().unwrap_or(dir));
        let new = patch::apply(&bytes, &ops).map_err(|e| format!("{name}: {e}"))?;
        if check {
            let fresh = std::env::temp_dir().join(format!(
                "ras-sample-{}-{}",
                std::process::id(),
                output.file_name().unwrap_or_default().to_string_lossy()
            ));
            std::fs::write(&fresh, &new).map_err(|e| format!("{}: {e}", fresh.display()))?;
            let same = output.is_file() && compare(&output, &fresh).map(|d| d.is_empty())?;
            let _ = std::fs::remove_file(&fresh);
            if same {
                println!(
                    "{}",
                    trf!("{}: レシピどおり", "{}: as the recipe makes it", name)
                );
            } else {
                stale += 1;
                println!(
                    "{}",
                    trf!(
                        "{}: レシピと違います（ras book samples で作り直してください）",
                        "{}: differs from the recipe (make it again with ras book samples)",
                        name
                    )
                );
            }
            continue;
        }
        std::fs::write(&output, new).map_err(|e| format!("{}: {e}", output.display()))?;
        made += 1;
        println!(
            "{}",
            trf!(
                "{} を作りました（編集 {} 件）",
                "Made {} ({} edits)",
                output.display(),
                ops.len()
            )
        );
    }
    if !check && made == 0 {
        return Err(tr!(
            "作るサンプルがありません（--only の名前を確かめてください）",
            "No sample to make (check the names given to --only)"
        )
        .into());
    }
    Ok(if stale > 0 {
        ExitCode::from(1)
    } else {
        ExitCode::SUCCESS
    })
}

/// Opens a file with the program the system has for it (a page: the browser).
pub fn open_in_browser(path: &Path) -> Result<(), String> {
    let mut cmd = if cfg!(windows) {
        let mut c = std::process::Command::new("cmd");
        c.args(["/c", "start", ""]);
        c
    } else if cfg!(target_os = "macos") {
        std::process::Command::new("open")
    } else {
        std::process::Command::new("xdg-open")
    };
    cmd.arg(path)
        .stdin(std::process::Stdio::null())
        .stdout(std::process::Stdio::null())
        .stderr(std::process::Stdio::null());
    cmd.spawn().map(|_| ()).map_err(|e| {
        trf!(
            "{} を開けませんでした: {e}",
            "could not open {}: {e}",
            path.display()
        )
    })
}

/// `ras book replay`: plays the steps of the recording `recording` again on the workbook `file`
/// (as the page made them, RAS ROADMAP #77): written to `output`; what the macros changed told
/// at each of their steps; checked (`check`), what any step left different from the file its
/// edits give is told (exit code 1).
pub fn replay_cmd(
    recording: &Path,
    file: &Path,
    output: Option<&Path>,
    check: bool,
) -> Result<ExitCode, String> {
    let text =
        std::fs::read_to_string(recording).map_err(|e| format!("{}: {e}", recording.display()))?;
    let rec = patch::record::parse(&text).map_err(|e| format!("{}: {e}", recording.display()))?;
    if rec.macros {
        eprintln!(
            "{}",
            tr!(
                "warning: 記録の間にマクロが動いています。マクロが変えたものは記録にないため、記録したときと同じブックにならないことがあります（この RAS の RAS on web で記録し直すと、マクロが変えたものも記録されます）",
                "warning: the macros ran while the edits were recorded. What they changed is not in the recording, so the workbook may not come out as it was (recorded again on RAS on web of this RAS, what the macros change is recorded too)"
            )
        );
    }
    let bytes = std::fs::read(file).map_err(|e| format!("{}: {e}", file.display()))?;
    let out = patch::record::replay(&bytes, &rec, check)
        .map_err(|e| format!("{}: {e}", recording.display()))?;
    if let Some(output) = output {
        if let Some(parent) = output.parent().filter(|p| !p.as_os_str().is_empty()) {
            std::fs::create_dir_all(parent).map_err(|e| format!("{}: {e}", parent.display()))?;
        }
        std::fs::write(output, &out.bytes).map_err(|e| format!("{}: {e}", output.display()))?;
        println!(
            "{}",
            trf!(
                "{} 手順を行い直して {} に書きました",
                "Played {} steps again and wrote {}",
                rec.steps.len(),
                output.display()
            )
        );
    } else {
        println!(
            "{}",
            trf!(
                "{} 手順を行い直しました",
                "Played {} steps again",
                rec.steps.len()
            )
        );
    }
    // What the macros changed, as the playground tells what a run changed.
    for d in &out.macros {
        println!(
            "{}",
            trf!(
                "手順 {}（{} 行目）: マクロが変えたもの（行い直したブック → マクロの後）:",
                "Step {} (line {}): what the macros changed (the workbook played again → after the macros):",
                d.step,
                d.line
            )
        );
        for line in d.text.lines() {
            println!("  {line}");
        }
    }
    if !check {
        return Ok(ExitCode::SUCCESS);
    }
    for d in &out.differences {
        println!(
            "{}",
            trf!(
                "手順 {}（{} 行目）の後のブックが、編集をファイルに行ったものと違います（ファイルに行ったもの → 行い直したもの）:",
                "After step {} (line {}), the workbook differs from the one the edits made on the file give (made on the file → played again):",
                d.step,
                d.line
            )
        );
        for line in d.text.lines() {
            println!("  {line}");
        }
    }
    if out.differences.is_empty() {
        println!(
            "{}",
            tr!(
                "どの手順の後も、編集をファイルに行ったブックと同じです",
                "After every step, the workbook is the one the edits made on the file give"
            )
        );
        Ok(ExitCode::SUCCESS)
    } else {
        Ok(ExitCode::from(1))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_sheet_is_found_by_its_code_name_first() {
        // "集計" has the code name Sheet1; the sheet named "Sheet1" has Sheet2.
        let mut book = Book::new_book();
        book.rename_sheet(0, "集計").unwrap();
        book.add_sheet(1, Some("Sheet1")).unwrap();
        assert_eq!(book.code_name(1).as_deref(), Some("Sheet2"));
        assert_eq!(sheet_named(&book, "sheet1").as_deref(), Some("集計"));
        assert_eq!(sheet_named(&book, "Sheet2").as_deref(), Some("Sheet1"));
        assert_eq!(sheet_named(&book, "集計").as_deref(), Some("集計"));
        assert_eq!(sheet_named(&book, "Sheet9"), None);
    }

    #[test]
    fn edits_of_objects_are_made_on_the_model() {
        let bytes = Book::new_book().to_bytes().unwrap();
        let ops = |edits: serde_json::Value| patch::parse_ops(&edits, Some("Sheet1")).unwrap();
        let shape = serde_json::json!({ "op": "shape", "shape": "rect", "name": "四角", "at": "B2", "width": 100, "height": 40 });
        let moved = serde_json::json!({ "op": "object", "sheet": "Sheet1", "id": 2, "at": "C3" });
        let made = patch::apply(&bytes, &ops(serde_json::json!([shape, moved]))).unwrap();
        let state = Book::open_bytes(&made).unwrap().shapes_state(0);
        let shape = state
            .as_array()
            .unwrap()
            .iter()
            .find(|o| o["kind"] == "shape")
            .unwrap();
        assert_eq!(shape["name"], "四角", "{state}");
        // (Moved to C3: column and row from 0.)
        assert_eq!(shape["from"], serde_json::json!([2, 2]), "{state}");
        // An object the sheet does not have: refused.
        let nothing = serde_json::json!({ "op": "object", "id": 99, "at": "C3" });
        assert!(patch::apply(&bytes, &ops(nothing)).is_err());
    }
}
